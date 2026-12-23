using System.Diagnostics;
using System.Text.RegularExpressions;

namespace PstMbox.Mbox;

public sealed record ThunderbirdProfile(string Name, string Path)
{
    /// <summary>Directory of the "Local Folders" account, honoring a custom location.</summary>
    public string LocalFolders
    {
        get
        {
            try
            {
                var prefs = System.IO.Path.Combine(Path, "prefs.js");
                if (File.Exists(prefs))
                {
                    var text = File.ReadAllText(prefs);
                    var server = Regex.Match(text, @"user_pref\(""mail\.server\.(server\d+)\.type"", ""none""\)");
                    if (server.Success)
                    {
                        var dir = Regex.Match(text, $@"user_pref\(""mail\.server\.{server.Groups[1].Value}\.directory"", ""((?:\\.|[^""\\])*)""\)");
                        if (dir.Success && Regex.Unescape(dir.Groups[1].Value) is var d && Directory.Exists(d)) return d;
                    }
                }
            }
            catch (Exception e) when (e is IOException or UnauthorizedAccessException or ArgumentException) { }
            return System.IO.Path.Combine(Path, "Mail", "Local Folders");
        }
    }

    /// <summary>Accounts with mail on disk.</summary>
    public IEnumerable<(string Name, string Path)> Accounts() =>
        new[] { "Mail", "ImapMail" }.Select(d => System.IO.Path.Combine(Path, d)).Where(Directory.Exists).SelectMany(Directory.EnumerateDirectories)
            .Select(d => (System.IO.Path.GetFileName(d) is "Local Folders" ? "Pastas locais" : System.IO.Path.GetFileName(d), d));

    public static bool IsRunning
    {
        get
        {
            var p = Process.GetProcessesByName("thunderbird");
            foreach (var x in p) x.Dispose();
            return p.Length > 0;
        }
    }

    public static List<ThunderbirdProfile> Find()
    {
        var roots = new List<string> { System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "Thunderbird") };
        try
        {
            var packages = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Packages");
            if (Directory.Exists(packages)) roots.AddRange(Directory.EnumerateDirectories(packages, "*Thunderbird*").Select(d => System.IO.Path.Combine(d, "LocalCache", "Roaming", "Thunderbird")));
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException) { }

        return Find(roots);
    }

    internal static List<ThunderbirdProfile> Find(IEnumerable<string> roots)
    {
        var found = new List<ThunderbirdProfile>();
        foreach (var root in roots)
        {
            var ini = System.IO.Path.Combine(root, "profiles.ini");
            if (!File.Exists(ini)) continue;
            foreach (var section in Regex.Split(File.ReadAllText(ini), @"^(?=\[)", RegexOptions.Multiline).Where(s => s.StartsWith("[Profile")))
            {
                string? Get(string k) => Regex.Match(section, $@"^{k}=(.*?)\r?$", RegexOptions.Multiline) is { Success: true } m ? m.Groups[1].Value : null;
                if (Get("Path") is not { } p) continue;
                var full = Get("IsRelative") == "0" ? p : System.IO.Path.Combine(root, p.Replace('/', '\\'));
                if (Directory.Exists(full)) found.Add(new(Get("Name") ?? p, full));
            }
        }
        return found;
    }
}
