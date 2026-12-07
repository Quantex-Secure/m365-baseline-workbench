using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using M365Baseline.Core;

namespace M365Baseline.Desktop;

/// <summary>
/// Tick list of the parts of Microsoft 365, grouped by workload. Shared by the Read and Back up pages.
/// Parts the tenant is not licensed for are hidden unless the user asks to see them.
/// </summary>
public sealed class SectionPicker : UserControl
{
    private readonly List<(TextBlock Header, List<CheckBox> Choices)> groups = [];
    private readonly CheckBox showUnlicensed = new() { Content = "Show the parts that are not available to me", Margin = new Thickness(0, 0, 0, 6), Visibility = Visibility.Collapsed };
    private readonly TextBlock hiddenNote = new() { TextWrapping = TextWrapping.Wrap, FontSize = 12, Margin = new Thickness(0, 0, 8, 4), Visibility = Visibility.Collapsed };
    private const string Unavailable = " (not available)";
    private TenantCapabilities capabilities = TenantCapabilities.Unknown();

    public SectionPicker()
    {
        var list = new StackPanel();
        hiddenNote.SetResourceReference(TextBlock.ForegroundProperty, "InkSoft");
        Live.Follow(hiddenNote);
        foreach (var workload in BackupCatalog.Sections.GroupBy(s => s.Workload))
        {
            var header = new TextBlock { Text = workload.Key.ToUpperInvariant(), FontSize = 11, FontWeight = FontWeights.Bold, Margin = new Thickness(0, 12, 0, 4) };
            header.SetResourceReference(TextBlock.ForegroundProperty, "Accent");
            AutomationProperties.SetName(header, workload.Key); // read as a word, not letter by letter
            AutomationProperties.SetHeadingLevel(header, AutomationHeadingLevel.Level3);
            list.Children.Add(header);
            var choices = new List<CheckBox>();
            foreach (var section in workload)
            {
                var text = new StackPanel();
                text.Children.Add(new TextBlock { Text = section.Title, FontWeight = FontWeights.SemiBold });
                var description = new TextBlock { Text = section.Description, TextWrapping = TextWrapping.Wrap, FontSize = 12, Width = 310, LineHeight = 17 };
                description.SetResourceReference(TextBlock.ForegroundProperty, "InkSoft");
                text.Children.Add(description);
                var choice = new CheckBox { Content = text, Tag = section, Margin = new Thickness(0, 0, 0, 2), VerticalContentAlignment = VerticalAlignment.Top, Padding = new Thickness(8, 6, 0, 6) };
                choice.Checked += (_, _) => SelectionChanged?.Invoke(); choice.Unchecked += (_, _) => SelectionChanged?.Invoke();
                choices.Add(choice); list.Children.Add(choice);
            }
            groups.Add((header, choices));
        }
        var all = new Button { Content = "Select all", Padding = new Thickness(10, 5, 10, 5) };
        var none = new Button { Content = "Clear", Padding = new Thickness(10, 5, 10, 5) };
        all.Click += (_, _) => { foreach (var choice in Choices) choice.IsChecked = choice.Visibility == Visibility.Visible; };
        none.Click += (_, _) => Select();
        showUnlicensed.Checked += (_, _) => Refresh(); showUnlicensed.Unchecked += (_, _) => Refresh();
        var top = new StackPanel();
        var buttons = new WrapPanel(); buttons.Children.Add(all); buttons.Children.Add(none);
        top.Children.Add(buttons); top.Children.Add(hiddenNote); top.Children.Add(showUnlicensed);
        var root = new DockPanel();
        DockPanel.SetDock(top, Dock.Top); root.Children.Add(top);
        root.Children.Add(new ScrollViewer { Content = list, VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Focusable = false });
        Content = root;
    }

    public event Action? SelectionChanged;

    private IEnumerable<CheckBox> Choices => groups.SelectMany(g => g.Choices);

    public IReadOnlyList<BackupSection> Selected => Choices.Where(c => c.IsChecked == true).Select(c => (BackupSection)c.Tag).ToArray();

    /// <summary>The parts currently offered, by ID.</summary>
    public IReadOnlyList<string> Offered => Choices.Where(c => c.Visibility == Visibility.Visible).Select(c => ((BackupSection)c.Tag).Id).ToArray();

    public void Select(params string[] sectionIds)
    {
        foreach (var choice in Choices) choice.IsChecked = sectionIds.Contains(((BackupSection)choice.Tag).Id);
    }

    /// <summary>Offers only the parts the tenant can read. Call when the connection changes.</summary>
    public void Apply(TenantCapabilities tenant)
    {
        capabilities = tenant;
        Refresh();
    }

    private void Refresh()
    {
        var hidden = 0;
        foreach (var (header, choices) in groups)
        {
            foreach (var choice in choices)
            {
                var section = (BackupSection)choice.Tag;
                var licensed = capabilities.Allows(section);
                // Say why, on hover and to screen readers, so someone who expected to see a part knows which role or license is missing.
                var reason = licensed ? null : "Not available: " + (section.UsesScript ? capabilities.WhyNot(section) : capabilities.WhyNot(section, section.Sources[0])) + ".";
                choice.ToolTip = reason;
                // The panel inside a choice gives it no name of its own, so the title is its name and the rest its help text.
                var title = section.Title + (licensed ? "" : Unavailable);
                ((TextBlock)((StackPanel)choice.Content).Children[0]).Text = title;
                AutomationProperties.SetName(choice, title);
                AutomationProperties.SetHelpText(choice, reason is null ? section.Description : section.Description + " " + reason);
                var show = licensed || showUnlicensed.IsChecked == true;
                if (!licensed) hidden++;
                if (!show) choice.IsChecked = false; // a hidden part must never stay ticked
                choice.Visibility = show ? Visibility.Visible : Visibility.Collapsed;
            }
            header.Visibility = choices.Any(c => c.Visibility == Visibility.Visible) ? Visibility.Visible : Visibility.Collapsed;
        }
        hiddenNote.Text = hidden == 0 ? "" : $"{hidden} part(s) are not offered: the tenant has no license for them, or your account has no role that can read them.";
        hiddenNote.Visibility = showUnlicensed.Visibility = hidden == 0 ? Visibility.Collapsed : Visibility.Visible;
        SelectionChanged?.Invoke();
    }
}
