using System.ComponentModel;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;

namespace M365Baseline.Desktop;

/// <summary>
/// Turns a page's status text into a coloured banner. The pages only set the text; the banner works out from the
/// wording whether it is an error, a warning, a success or plain information, and hides itself when empty.
/// Each new message is announced to screen readers, errors ahead of anything else being read.
/// </summary>
public static class Banners
{
    private static readonly string[] ErrorWords = ["failed", "could not", "was not saved", "did not complete", "not valid"];
    private static readonly string[] WarningWords = ["INCOMPLETE", "canceled", "not signed in", "Sign in on the Connection page", "no longer exists", "NOTE:", "not installed", "signed out", "Signed out", "Enter the "];
    private static readonly string[] SuccessWords = ["Backup complete", "Restore complete", "Signed in as", "Signed in to the target", "Connection saved", "is installed"];

    public static void Attach(Border banner, TextBlock text)
    {
        void Update()
        {
            var message = text.Text ?? "";
            banner.Visibility = message.Length == 0 ? Visibility.Collapsed : Visibility.Visible;
            var kind = Kind(message);
            Colour(banner, kind);
            AutomationProperties.SetLiveSetting(text, kind == "Error" ? AutomationLiveSetting.Assertive : AutomationLiveSetting.Polite);
            if (message.Length > 0) Live.Announce(text);
        }
        DependencyPropertyDescriptor.FromProperty(TextBlock.TextProperty, typeof(TextBlock)).AddValueChanged(text, (_, _) => Update());
        Update();
    }

    /// <summary>Colours a banner for a kind of message. The colours follow the palette, including a Windows contrast theme.</summary>
    public static void Colour(Border banner, string kind)
    {
        banner.SetResourceReference(Border.BackgroundProperty, kind + "Fill");
        banner.SetResourceReference(Border.BorderBrushProperty, kind + "Stroke");
    }

    /// <summary>Error, Warning, Success or Info. Errors win over warnings, which win over successes.</summary>
    public static string Kind(string message) =>
        ErrorWords.Any(w => message.Contains(w, StringComparison.OrdinalIgnoreCase)) ? "Error"
        : WarningWords.Any(w => message.Contains(w, StringComparison.Ordinal)) ? "Warning"
        : SuccessWords.Any(w => message.Contains(w, StringComparison.Ordinal)) ? "Success"
        : "Info";
}
