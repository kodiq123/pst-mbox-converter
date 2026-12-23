using System.Text;
using System.Text.RegularExpressions;

namespace PstMbox.Mbox;

/// <summary>A folder found in a Thunderbird-style directory.</summary>
public sealed class MailFolder
{
    public required string Name { get; set; }
    /// <summary>The mbox file, when there is one.</summary>
    public string? File { get; init; }
    /// <summary>Single-message files (maildir or a folder of .eml).</summary>
    public List<string> MessageFiles { get; } = [];
    public List<MailFolder> Children { get; } = [];
    public long Size { get; init; }
    public string? ContainerClass { get; set; }
    public bool IsExportRoot { get; init; }

    public IEnumerable<MailFolder> SelfAndDescendants() => Children.SelectMany(c => c.SelfAndDescendants()).Prepend(this);
}

/// <summary>Remembers exact folder names and types, since file names cannot hold every character.</summary>
public sealed class Manifest
{
    public sealed record Entry(string Name, string? Class, bool Root = false);
    public int Version { get; set; } = 1;
    public Dictionary<string, Entry> Folders { get; set; } = [];

    // Thunderbird ignores files that start with a dot.
    public static string PathFor(string dir, string name) => Path.Combine(dir, $".pstmbox-{name}.json");

    public void Save(string path) => File.WriteAllText(path, System.Text.Json.JsonSerializer.Serialize(this));

    /// <summary>Merges every manifest found in a directory.</summary>
    public static Manifest? Load(string dir)
    {
        Manifest? all = null;
        foreach (var f in Directory.EnumerateFiles(dir, ".pstmbox-*.json"))
        {
            try
            {
                if (System.Text.Json.JsonSerializer.Deserialize<Manifest>(File.ReadAllText(f)) is not { } m) continue;
                all ??= new();
                foreach (var (k, v) in m.Folders) all.Folders[k] = v;
            }
            catch (Exception e) when (e is System.Text.Json.JsonException or IOException or UnauthorizedAccessException) { }
        }
        return all;
    }
}

/// <summary>Maps folder names to file names Thunderbird accepts, and reads directory trees back.</summary>
public static partial class MailTree
{
    // Full-width look-alikes keep the name readable; the exact original goes in the manifest.
    const string Forbidden = "<>:\"/\\|?*", Wide = "＜＞：＂／＼｜？＊";
    static readonly string[] IgnoredSuffixes = [".msf", ".sbd", ".dat", ".log", ".html", ".js", ".json", ".toc", ".lock", ".mozmsgs", ".wdseml", ".sqlite", ".txt", ".vcf", ".ics", ".csv", ".ini", ".bak"];
    static readonly string[] IgnoredNames = ["popstate.dat", "sort.dat", "mailfilt.log", "filters.js", "msgfilterrules.dat"];

    public static string FileName(string folder)
    {
        var sb = new StringBuilder();
        foreach (char c in folder.Trim())
        {
            int i = Forbidden.IndexOf(c);
            sb.Append(i >= 0 ? Wide[i] : char.IsControl(c) ? '_' : c);
        }
        if (sb.Length == 0) sb.Append("Sem nome");
        if (sb[0] == '.') sb[0] = '．';
        if (sb[0] == '#') sb[0] = '＃';
        if (sb[^1] == '~') sb[^1] = '～';
        if (sb[^1] == '.') sb[^1] = '．';
        var name = sb.ToString();
        int dot = name.LastIndexOf('.');
        if (dot > 0 && (IgnoredSuffixes.Contains(name[dot..], StringComparer.OrdinalIgnoreCase) || name[dot..].Equals(".mbox", StringComparison.OrdinalIgnoreCase))) name = name[..dot] + "．" + name[(dot + 1)..];
        if (Reserved().IsMatch(name)) name = "_" + name;
        if (name.Length > 100) name = name[..(char.IsHighSurrogate(name[99]) ? 99 : 100)].TrimEnd() + "…";
        return name;
    }

    [GeneratedRegex(@"^(con|prn|aux|nul|com\d|lpt\d)(\.|$)", RegexOptions.IgnoreCase)]
    private static partial Regex Reserved();

    /// <summary>Makes a name unique among siblings (file systems and Outlook ignore case).</summary>
    public static string Unique(string name, ISet<string> taken)
    {
        var candidate = name;
        for (int i = 2; !taken.Add(candidate); i++) candidate = $"{name} ({i})";
        return candidate;
    }

    /// <summary>Reads a mail directory, a single mbox file, or any directory that contains them.</summary>
    public static MailFolder Scan(string path)
    {
        if (File.Exists(path))
        {
            if (!MboxReader.LooksLikeMbox(path)) throw new InvalidDataException("O arquivo escolhido não é um MBOX (não começa com \"From \").");
            var root = new MailFolder { Name = "" };
            var dir = Path.GetDirectoryName(Path.GetFullPath(path))!;
            root.Children.Add(FromFile(path, dir, Manifest.Load(dir)));
            return Unwrap(root);
        }
        if (!Directory.Exists(path)) throw new DirectoryNotFoundException($"Não encontrei \"{path}\".");
        var result = new MailFolder { Name = "" };
        path = Path.GetFullPath(path);
        Fill(result, path, path, Manifest.Load(path), 0);
        return Unwrap(result);
    }

    /// <summary>Our exports wrap everything in one folder named after the PST; importing them back should not add a level.</summary>
    static MailFolder Unwrap(MailFolder root) => root.Children is [{ IsExportRoot: true, Size: 0 } only] ? only : root;

    static string Relative(string root, string path) => Path.GetRelativePath(root, path).Replace('\\', '/');

    static MailFolder FromFile(string file, string root, Manifest? manifest)
    {
        var name = Path.GetFileName(file);
        var known = manifest?.Folders.GetValueOrDefault(Relative(root, file));
        if (known != null) name = known.Name;
        else
        {
            foreach (var ext in (string[])[".mbox", ".mbx"])
                if (name.EndsWith(ext, StringComparison.OrdinalIgnoreCase) && name.Length > ext.Length) name = name[..^ext.Length];
            if (HashedName().IsMatch(name)) name = PrettyName(file + ".msf") ?? name;
        }
        var folder = new MailFolder { Name = name, File = file, Size = new FileInfo(file).Length, ContainerClass = known?.Class, IsExportRoot = known?.Root == true };
        if (Directory.Exists(file + ".sbd")) Fill(folder, file + ".sbd", root, manifest, 1);
        return folder;
    }

    static void Fill(MailFolder folder, string dir, string root, Manifest? manifest, int depth)
    {
        if (depth > 64) return;
        var files = Directory.EnumerateFiles(dir).OrderBy(f => f, StringComparer.CurrentCultureIgnoreCase).ToList();
        var names = files.Select(f => Path.GetFileName(f)!).ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var f in files)
        {
            var n = Path.GetFileName(f);
            if (n.EndsWith(".eml", StringComparison.OrdinalIgnoreCase)) { folder.MessageFiles.Add(f); continue; }
            if (n[0] is '.' or '#' || n[^1] == '~' || IgnoredNames.Contains(n, StringComparer.OrdinalIgnoreCase)) continue;
            if (IgnoredSuffixes.Contains(Path.GetExtension(n), StringComparer.OrdinalIgnoreCase) && !names.Contains(n + ".msf")) continue;
            bool companion = names.Contains(n + ".msf") || Directory.Exists(f + ".sbd");
            // An empty file is an empty folder when anything around it says "mail"; elsewhere it could be any file.
            companion |= dir.EndsWith(".sbd", StringComparison.OrdinalIgnoreCase) || manifest?.Folders.ContainsKey(Relative(root, f)) == true || Path.GetExtension(n) == "";
            if (MboxReader.LooksLikeMbox(f) && (companion || new FileInfo(f).Length > 0)) folder.Children.Add(FromFile(f, root, manifest));
        }
        foreach (var d in Directory.EnumerateDirectories(dir).OrderBy(f => f, StringComparer.CurrentCultureIgnoreCase))
        {
            var n = Path.GetFileName(d);
            if (n[0] == '.' || n.EndsWith(".mozmsgs", StringComparison.OrdinalIgnoreCase)) continue;
            if (n.EndsWith(".sbd", StringComparison.OrdinalIgnoreCase))
            {
                if (names.Contains(n[..^4]) && folder.Children.Any(c => c.File != null && Path.GetFileName(c.File).Equals(n[..^4], StringComparison.OrdinalIgnoreCase))) continue;
                n = n[..^4]; // subfolders whose parent file is gone
            }
            var child = new MailFolder { Name = n };
            if (Directory.Exists(Path.Combine(d, "cur")))
            {
                foreach (var part in (string[])["cur", "new"])
                    if (Directory.Exists(Path.Combine(d, part))) child.MessageFiles.AddRange(Directory.EnumerateFiles(Path.Combine(d, part)).Order(StringComparer.Ordinal));
                if (Directory.Exists(d + ".sbd")) Fill(child, d + ".sbd", root, manifest, depth + 1);
                folder.Children.Add(child);
                continue;
            }
            if (Path.GetFileName(d).EndsWith(".sbd", StringComparison.OrdinalIgnoreCase) && Directory.Exists(Path.Combine(dir, n, "cur"))) continue;
            Fill(child, d, root, manifest, depth + 1);
            if (child.Children.Count > 0 || child.MessageFiles.Count > 0) folder.Children.Add(child);
        }
    }

    [GeneratedRegex("[0-9a-f]{8}$")]
    private static partial Regex HashedName();

    /// <summary>Thunderbird hashes some names on disk and keeps the readable one in the .msf index (Mork format).</summary>
    static string? PrettyName(string msf)
    {
        try
        {
            if (!File.Exists(msf) || new FileInfo(msf).Length > 200_000_000) return null;
            var text = File.ReadAllText(msf, Encoding.Latin1);
            var key = Regex.Match(text, @"\(([0-9A-Fa-f]+)=(folderName|mailboxName)\)");
            if (!key.Success) return null;
            var use = Regex.Matches(text, $@"\(\^{key.Groups[1].Value}(\^([0-9A-Fa-f]+)|=((?:\\.|[^)\\])*))\)").LastOrDefault();
            if (use == null) return null;
            var value = use.Groups[3].Success ? use.Groups[3].Value
                : Regex.Matches(text, $@"[<(\s]\(?{use.Groups[2].Value}=((?:\\.|[^)\\])*)\)").LastOrDefault()?.Groups[1].Value;
            if (string.IsNullOrEmpty(value)) return null;
            var bytes = new List<byte>();
            for (int i = 0; i < value.Length; i++)
            {
                if (value[i] == '\\' && i + 1 < value.Length) { if (value[++i] is not ('\r' or '\n')) bytes.Add((byte)value[i]); }
                else if (value[i] == '$' && i + 2 < value.Length && byte.TryParse(value.AsSpan(i + 1, 2), System.Globalization.NumberStyles.HexNumber, null, out var b)) { bytes.Add(b); i += 2; }
                else bytes.Add((byte)value[i]);
            }
            return Encoding.UTF8.GetString([.. bytes]);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException) { return null; }
    }
}
