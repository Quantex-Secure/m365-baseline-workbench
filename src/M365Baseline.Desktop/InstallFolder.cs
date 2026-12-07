using System.IO;
using M365Baseline.Core;

namespace M365Baseline.Desktop;

/// <summary>
/// Checks who owns and who can change the folder the app runs from and everything in it. The app starts the
/// PowerShell scripts there with an administrator's sign-in, so a file that someone else can change would let them
/// run code as that administrator. The installer restricts the folder; this catches one changed afterwards.
/// </summary>
public static class InstallFolder
{
    private const int Examples = 8;

    /// <summary>One thing found: what is wrong, and with which file or folder (relative to the install folder).</summary>
    public sealed record Problem(string Issue, string Item);

    /// <summary>Everything found in the folder and below it. Empty when only administrators own and can change all of it.</summary>
    public static IReadOnlyList<Problem> Check(string folder)
    {
        // The same few accounts own and can change most files, and looking a name up can mean asking a domain controller.
        var names = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        return Check(folder, FolderFactsReader.Read, sid => names.TryGetValue(sid, out var known) ? known : names[sid] = FolderFactsReader.Name(sid));
    }

    public static IReadOnlyList<Problem> Check(string folder, Func<string, FolderFacts> read, Func<string, string> name)
    {
        var root = Path.TrimEndingDirectorySeparator(Path.GetFullPath(folder));
        var problems = new List<Problem>();
        var pending = new Stack<string>([root]);
        while (pending.Count > 0)
        {
            var path = pending.Pop();
            var item = Path.GetRelativePath(root, path);
            FolderFacts facts;
            // Permissions that cannot be read are not evidence that nobody can change the file.
            try { facts = read(path); }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or InvalidOperationException or ArgumentException)
            {
                problems.Add(new("its permissions could not be read", item));
                continue;
            }
            problems.AddRange(FolderSafety.ChangeProblems(facts, name).Select(issue => new Problem(issue, item)));
            if (facts.IsLink) { problems.Add(new("it is a link to another location", item)); continue; }
            if (facts.IsDirectory) Children(path, item, pending, problems);
        }
        return problems;
    }

    private static void Children(string path, string item, Stack<string> pending, List<Problem> problems)
    {
        try { foreach (var child in Directory.EnumerateFileSystemEntries(path)) pending.Push(child); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { problems.Add(new("its contents could not be listed", item)); }
    }

    /// <summary>One line per kind of problem, with how many files and folders have it and a few of them.</summary>
    public static IReadOnlyList<string> Summary(IReadOnlyList<Problem> problems) =>
        problems.GroupBy(p => p.Issue, StringComparer.OrdinalIgnoreCase)
            .Select(g => $"{g.Key}: {string.Join(", ", g.Select(p => p.Item).Order(StringComparer.OrdinalIgnoreCase).Take(Examples))}" + (g.Count() > Examples ? $" and {g.Count() - Examples} more" : ""))
            .ToArray();

    public static string Warning(string folder, IReadOnlyList<Problem> problems) =>
        $"The folder this app is installed in, or something in it, is not limited to administrators.\n\n{folder}\n\n" +
        string.Join("\n", Summary(problems).Take(Examples).Select(line => "• " + line)) + "\n\n" +
        "(\".\" is the folder itself.) Anyone who owns or can change these could replace the app's scripts, which run with your sign-in. " +
        "Ask an administrator to reinstall the app, or to limit this folder and everything in it to administrators, before you sign in.";
}
