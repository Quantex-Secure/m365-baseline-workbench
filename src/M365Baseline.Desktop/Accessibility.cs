using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using Microsoft.Win32;

namespace M365Baseline.Desktop;

/// <summary>
/// Follows the Windows contrast themes. While one is on, the app's palette is replaced with the theme's own colours
/// and the controls use the high-contrast control styles. Otherwise nothing is touched.
/// </summary>
public static class ContrastPalette
{
    private const string Light = "Fluent.Light.xaml", Contrast = "Fluent.HC.xaml";

    /// <summary>Each palette brush in Theme.xaml and the system colour that stands in for it.</summary>
    private static readonly (string Key, ResourceKey System)[] Map =
    [
        ("AppBackground", SystemColors.WindowBrushKey), ("CardBackground", SystemColors.WindowBrushKey), ("CardStroke", SystemColors.WindowTextBrushKey),
        ("Ink", SystemColors.WindowTextBrushKey), ("InkSoft", SystemColors.WindowTextBrushKey),
        ("Accent", SystemColors.HotTrackBrushKey), ("AccentText", SystemColors.WindowBrushKey),
        ("ButtonFill", SystemColors.ControlBrushKey), ("ButtonText", SystemColors.ControlTextBrushKey), ("ControlStroke", SystemColors.ControlTextBrushKey),
        ("GridLine", SystemColors.WindowTextBrushKey), ("NeutralFill", SystemColors.WindowBrushKey), ("SubtleFill", SystemColors.WindowBrushKey),
        ("SidebarBackground", SystemColors.WindowBrushKey), ("SidebarHover", SystemColors.WindowBrushKey),
        ("SidebarSelected", SystemColors.HighlightBrushKey), ("SidebarSelectedText", SystemColors.HighlightTextBrushKey), ("SidebarMark", SystemColors.HighlightTextBrushKey),
        ("SidebarText", SystemColors.WindowTextBrushKey), ("SidebarStrong", SystemColors.WindowTextBrushKey), ("SidebarMuted", SystemColors.WindowTextBrushKey),
        ("SidebarDivider", SystemColors.WindowTextBrushKey), ("SidebarFocus", SystemColors.WindowTextBrushKey), ("SignedInDot", SystemColors.HotTrackBrushKey),
        ("InfoFill", SystemColors.WindowBrushKey), ("InfoStroke", SystemColors.WindowTextBrushKey),
        ("SuccessFill", SystemColors.WindowBrushKey), ("SuccessStroke", SystemColors.WindowTextBrushKey), ("SuccessEdge", SystemColors.WindowTextBrushKey),
        ("WarningFill", SystemColors.WindowBrushKey), ("WarningStroke", SystemColors.WindowTextBrushKey), ("WarningEdge", SystemColors.WindowTextBrushKey),
        ("ErrorFill", SystemColors.WindowBrushKey), ("ErrorStroke", SystemColors.WindowTextBrushKey), ("ErrorEdge", SystemColors.WindowTextBrushKey)
    ];

    private static Dictionary<string, object>? normal;

    public static bool Active { get; private set; }

    /// <summary>The palette brushes a contrast theme replaces.</summary>
    public static IEnumerable<string> Keys => Map.Select(m => m.Key);

    /// <summary>Switches to or from the contrast theme's colours. Calling it again while on picks up a changed theme.</summary>
    public static void Apply(bool highContrast)
    {
        if (Application.Current is not { } app || (!highContrast && !Active)) return;
        normal ??= Map.ToDictionary(m => m.Key, m => app.FindResource(m.Key));
        Swap(app.Resources, highContrast ? Light : Contrast, highContrast ? Contrast : Light);
        foreach (var (key, system) in Map)
            app.Resources[key] = highContrast && app.TryFindResource(system) is SolidColorBrush brush ? Frozen(brush.Color) : normal[key];
        Active = highContrast;
    }

    private static SolidColorBrush Frozen(Color color)
    {
        var brush = new SolidColorBrush(color);
        brush.Freeze();
        return brush;
    }

    private static bool Swap(ResourceDictionary dictionary, string from, string to)
    {
        for (var i = 0; i < dictionary.MergedDictionaries.Count; i++)
        {
            var merged = dictionary.MergedDictionaries[i];
            if (merged.Source?.OriginalString is { } source && source.EndsWith(from, StringComparison.OrdinalIgnoreCase))
            {
                dictionary.MergedDictionaries[i] = new ResourceDictionary { Source = new Uri(source[..^from.Length] + to, UriKind.Absolute) };
                return true;
            }
            if (Swap(merged, from, to)) return true;
        }
        return false;
    }
}

/// <summary>Names a table cell by its text, and an empty one "Empty".</summary>
public sealed class CellNameConverter : IValueConverter
{
    public object Convert(object? value, Type targetType, object? parameter, CultureInfo culture) => value is string { Length: > 0 } text && !string.IsNullOrWhiteSpace(text) ? text : "Empty";

    public object ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture) => Binding.DoNothing;
}

/// <summary>The Windows "Text size" accessibility setting, which WPF does not apply by itself.</summary>
public static class TextScale
{
    public const double Largest = 2.25;

    /// <summary>1 for normal text, up to 2.25.</summary>
    public static double FromWindows
    {
        get
        {
            try { return Clamp(Convert.ToDouble(Registry.GetValue(@"HKEY_CURRENT_USER\Software\Microsoft\Accessibility", "TextScaleFactor", 100) ?? 100) / 100); }
            catch (Exception ex) when (ex is System.Security.SecurityException or IOException or InvalidCastException or FormatException or OverflowException) { return 1; }
        }
    }

    public static double Clamp(double scale) => double.IsFinite(scale) ? Math.Clamp(scale, 1, Largest) : 1;
}

/// <summary>Tells assistive technology when text on screen changes by itself.</summary>
public static class Live
{
    /// <summary>Announces every change to the text, politely.</summary>
    public static void Follow(TextBlock text)
    {
        AutomationProperties.SetLiveSetting(text, AutomationLiveSetting.Polite);
        DependencyPropertyDescriptor.FromProperty(TextBlock.TextProperty, typeof(TextBlock)).AddValueChanged(text, (_, _) => Announce(text));
    }

    /// <summary>
    /// Raised once layout has run, so text just made visible is on screen when it is read. The peer is created if there
    /// is none yet: an element that was collapsed has none, and without one nothing would be announced.
    /// </summary>
    public static void Announce(UIElement element) => element.Dispatcher.BeginInvoke(DispatcherPriority.Loaded, () =>
    {
        if (element.IsVisible) UIElementAutomationPeer.CreatePeerForElement(element)?.RaiseAutomationEvent(AutomationEvents.LiveRegionChanged);
    });
}

/// <summary>
/// Keeps keyboard focus useful while work runs. The button that started the work is disabled, which would drop
/// focus, so focus goes to Cancel and comes back when the work ends.
/// </summary>
public readonly struct WorkFocus
{
    private readonly UIElement? cancel;
    private readonly IInputElement? origin;

    private WorkFocus(UIElement cancel, IInputElement? origin) => (this.cancel, this.origin) = (cancel, origin);

    /// <param name="updateButtons">Disables what cannot be used while the work runs and enables Cancel.</param>
    public static WorkFocus Begin(UIElement page, UIElement cancel, Action updateButtons)
    {
        var origin = page.IsKeyboardFocusWithin ? Keyboard.FocusedElement : null;
        updateButtons();
        if (origin is not null) cancel.Focus();
        return new(cancel, origin);
    }

    /// <param name="updateButtons">Enables the page again and disables Cancel.</param>
    /// <param name="fallback">Takes focus if the control that started the work cannot.</param>
    public void End(Action updateButtons, UIElement fallback)
    {
        var held = cancel is { IsKeyboardFocused: true }; // false if the person moved on, and then focus is left where they put it
        updateButtons();
        if (!held) return;
        if (origin is UIElement { IsEnabled: true, IsVisible: true } start) start.Focus(); else fallback.Focus();
    }
}

/// <summary>
/// For a button that disables itself by what it does, such as Sign out. Taken before the work; <see cref="Settle"/>
/// afterwards moves focus on if the button had it and can no longer keep it, instead of letting it drop.
/// </summary>
public readonly struct FocusHandOff
{
    private readonly UIElement? button;
    private readonly bool had;

    public FocusHandOff(UIElement button) => (this.button, had) = (button, button.IsKeyboardFocused);

    /// <param name="next">Tried in order; the first that is enabled and visible takes focus.</param>
    public void Settle(params UIElement[] next)
    {
        if (button is null || !had || button is { IsEnabled: true, IsVisible: true }) return;
        // Still on the button, or already dropped to something around it. Anywhere else, the person put it there.
        if (Keyboard.FocusedElement is DependencyObject now && now != button && !(now is Visual around && around.IsAncestorOf(button))) return;
        next.FirstOrDefault(e => e is { IsEnabled: true, IsVisible: true, Focusable: true })?.Focus();
    }
}

/// <summary>Checks typed-in IDs one field at a time, so a mistake is named and focus lands on it.</summary>
public static class Fields
{
    /// <summary>False when the field does not hold a GUID. The status then says which field, and focus moves to it.</summary>
    public static bool IsId(TextBox field, string label, TextBlock status)
    {
        if (Guid.TryParse(field.Text.Trim(), out var id) && id != Guid.Empty) return true;
        Reject(field, status, $"Enter the {label}: 32 letters and digits in five groups, copied from the app registration's Overview page.");
        return false;
    }

    public static void Reject(TextBox field, TextBlock status, string message)
    {
        var repeated = status.Text == message;
        status.Text = message;
        // Assertive, so moving focus to the field does not talk over it. It keeps the warning colours.
        AutomationProperties.SetLiveSetting(status, AutomationLiveSetting.Assertive);
        if (repeated) Live.Announce(status); // the same mistake again leaves the text unchanged, so nothing else announces it
        field.Focus();
        field.SelectAll();
    }
}
