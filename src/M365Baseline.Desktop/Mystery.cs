using System.Text.RegularExpressions;

namespace M365Baseline.Desktop;

/// <summary>
/// Hidden "Mystery mode": click the app logo five times to switch it. It adds one playful line above each
/// status message and changes nothing else. The messages themselves, the log and every backup stay exactly
/// as they are, so it is safe to leave on.
/// </summary>
public static class Mystery
{
    public const int ClicksToToggle = 5;
    public const string TaglineOff = "Read, back up and compare to SCuBA";
    public const string TaglineOn = "Mystery mode on. Snacks not included.";

    public static bool Enabled { get; private set; }
    public static event Action? Changed;

    public static void Set(bool enabled)
    {
        if (Enabled == enabled) return;
        Enabled = enabled;
        Changed?.Invoke();
    }

    /// <summary>The extra line for a status message of the given kind, or null when the mode is off or the message is empty.</summary>
    public static string? Flavor(string kind, string message)
    {
        if (!Enabled || message.Length == 0) return null;
        if (Regex.Match(message, @"(\d+) fail\b") is { Success: true } result)
            return result.Groups[1].Value == "0" ? "No monsters here. Just a well-configured tenant." : $"{result.Groups[1].Value} culprit(s) unmasked.";
        if (message.Contains("Skipped, not available", StringComparison.Ordinal) && kind is "Info" or "Success")
            return "A few doors were locked. Probably no snacks behind them anyway.";
        return kind switch
        {
            "Error" => "Ruh-roh!",
            "Warning" when message.Contains("Sign in", StringComparison.Ordinal) => "No clues without a sign-in.",
            "Warning" => "Zoinks!",
            "Success" => "Jinkies! Another mystery solved.",
            _ when message.Contains('…') => "Let's split up and look for clues.",
            _ => null
        };
    }
}
