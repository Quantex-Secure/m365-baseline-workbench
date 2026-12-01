using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace M365Baseline.Desktop;

/// <summary>
/// Turns a page's status text into a coloured banner. The pages only set the text; the banner works out from the
/// wording whether it is an error, a warning, a success or plain information, and hides itself when empty.
/// </summary>
public static class Banners
{
    private static readonly string[] ErrorWords = ["failed", "could not", "was not saved", "did not complete", "not valid"];
    private static readonly string[] WarningWords = ["INCOMPLETE", "canceled", "not signed in", "Sign in on the Connection page", "no longer exists", "NOTE:", "not installed", "signed out", "Signed out"];
    private static readonly string[] SuccessWords = ["Backup complete", "Restore complete", "Signed in as", "Signed in to the target", "Connection saved", "is installed"];

    public static void Attach(Border banner, TextBlock text)
    {
        // The optional Mystery mode line sits above the real message and never changes it.
        var flavor = new TextBlock { FontStyle = FontStyles.Italic, FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 0, 0, 3), Visibility = Visibility.Collapsed };
        banner.Child = null;
        var stack = new StackPanel();
        stack.Children.Add(flavor);
        stack.Children.Add(text);
        banner.Child = stack;

        void Update()
        {
            var message = text.Text ?? "";
            banner.Visibility = message.Length == 0 ? Visibility.Collapsed : Visibility.Visible;
            var kind = Kind(message);
            banner.Background = Brush(kind + "Fill");
            banner.BorderBrush = Brush(kind + "Stroke");
            flavor.Foreground = Brush(kind + "Stroke");
            flavor.Text = Mystery.Flavor(kind, message) ?? "";
            flavor.Visibility = flavor.Text.Length == 0 ? Visibility.Collapsed : Visibility.Visible;
        }
        DependencyPropertyDescriptor.FromProperty(TextBlock.TextProperty, typeof(TextBlock)).AddValueChanged(text, (_, _) => Update());
        Mystery.Changed += Update; // pages live as long as the window, so this subscription is never removed
        Update();
    }

    /// <summary>Error, Warning, Success or Info. Errors win over warnings, which win over successes.</summary>
    public static string Kind(string message) =>
        ErrorWords.Any(w => message.Contains(w, StringComparison.OrdinalIgnoreCase)) ? "Error"
        : WarningWords.Any(w => message.Contains(w, StringComparison.Ordinal)) ? "Warning"
        : SuccessWords.Any(w => message.Contains(w, StringComparison.Ordinal)) ? "Success"
        : "Info";

    private static Brush Brush(string key) => Application.Current?.TryFindResource(key) as Brush ?? Brushes.Transparent;
}
