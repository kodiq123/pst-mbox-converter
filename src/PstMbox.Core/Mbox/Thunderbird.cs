using System.Diagnostics;
using System.Text.RegularExpressions;

namespace PstMbox.Mbox;

public sealed partial record ThunderbirdProfile(string Name, string Path)
{
    /// <summary>Directory of the "Local Folders" account, honoring a custom location.</summary>
    public string LocalFolders => Servers().FirstOrDefault(s => s.Type == "none").Path ?? System.IO.Path.Combine(Path, "Mail", "Local Folders");

    /// <summary>Accounts with mail on disk, by the name shown in Thunderbird.</summary>
    public IEnumerable<(string Name, string Path)> Accounts()
    {
        var known = Servers().Where(s => s.Type != "nntp").Select(s => (s.Type == "none" ? "Pastas locais" : s.Name, s.Path)).ToList();
        var unlisted = new[] { "Mail", "ImapMail" }.Select(d => System.IO.Path.Combine(Path, d)).Where(Directory.Exists).SelectMany(Directory.EnumerateDirectories)
            .Where(d => !known.Any(k => k.Path.Equals(d, StringComparison.OrdinalIgnoreCase)))
            .Select(d => (System.IO.Path.GetFileName(d) is "Local Folders" ? "Pastas locais" : System.IO.Path.GetFileName(d), d));
        return known.Concat(unlisted);
    }

    [GeneratedRegex(@"user_pref\(""mail\.server\.(server\d+)\.(type|name|directory|directory-rel)"", ""((?:\\.|[^""\\])*)""\)")]
    private static partial Regex ServerPref();

    /// <summary>Mail servers declared in prefs.js whose directory exists.</summary>
    List<(string Type, string Name, string Path)> Servers()
    {
        var found = new List<(string, string, string)>();
        string text;
        try { text = File.ReadAllText(System.IO.Path.Combine(Path, "prefs.js")); }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException) { return found; }
        foreach (var server in ServerPref().Matches(text).GroupBy(m => m.Groups[1].Value))
        {
            string? Get(string key) => server.LastOrDefault(m => m.Groups[2].Value == key)?.Groups[3].Value.Replace("\\\\", "\\").Replace("\\\"", "\"");
            // The relative form stays right when the profile is copied from another computer.
            const string profile = "[ProfD]";
            string?[] places = [Get("directory-rel") is { } r && r.StartsWith(profile, StringComparison.Ordinal) ? System.IO.Path.GetFullPath(System.IO.Path.Combine(Path, r[profile.Length..])) : null, Get("directory")];
            if (places.FirstOrDefault(d => d != null && Directory.Exists(d)) is { } dir && !found.Any(x => x.Item3.Equals(dir, StringComparison.OrdinalIgnoreCase)))
                found.Add((Get("type") ?? "", Get("name") ?? System.IO.Path.GetFileName(dir), dir));
        }
        return found;
    }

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
            foreach (var section in Regex.Split(File.ReadAllText(ini), @"^(?=\[)", RegexOptions.Multiline).Where(s => s.StartsWith("[Profile", StringComparison.Ordinal)))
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
