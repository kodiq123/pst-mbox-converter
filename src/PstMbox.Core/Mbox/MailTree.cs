using System.Text;
using System.Text.RegularExpressions;

namespace PstMbox.Mbox;

/// <summary>A folder found in a Thunderbird-style directory.</summary>
public sealed class MailFolder
{
    public required string Name { get; set; }
    /// <summary>The mbox file, when there is one.</summary>
    public string? File { get; init; }
    /// <summary>Thunderbird's index of the folder.</summary>
    public string? Index { get; init; }
    /// <summary>Messages of an IMAP folder that has an index but no mbox, because it was never downloaded.</summary>
    public int OnServerOnly { get; init; }
    /// <summary>Single-message files (maildir or a folder of .eml).</summary>
    public List<string> MessageFiles { get; } = [];
    public List<MailFolder> Children { get; } = [];
    public long Size { get; init; }
    public string? ContainerClass { get; set; }
    /// <summary>Description typed in the folder properties of Outlook.</summary>
    public string? Comment { get; init; }
    public bool IsExportRoot { get; init; }

    public IEnumerable<MailFolder> SelfAndDescendants() => Children.SelectMany(c => c.SelfAndDescendants()).Prepend(this);
}

/// <summary>Remembers exact folder names and types, since file names cannot hold every character.</summary>
public sealed class Manifest
{
    public sealed record Entry(string Name, string? Class, bool Root = false, string? Comment = null);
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
            root.Children.Add(FromStore(path, dir, Manifest.Load(dir), 0));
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

    /// <summary>One folder with everything below it.</summary>
    /// <param name="path">Mbox file or maildir directory. Neither exists when an IMAP folder was never downloaded and has only an index.</param>
    static MailFolder FromStore(string path, string root, Manifest? manifest, int depth, FolderIndex? onlyIndex = null)
    {
        var name = Path.GetFileName(path);
        var known = manifest?.Folders.GetValueOrDefault(Relative(root, path));
        if (known != null) name = known.Name;
        else
        {
            foreach (var ext in (string[])[".mbox", ".mbx"])
                if (name.EndsWith(ext, StringComparison.OrdinalIgnoreCase) && name.Length > ext.Length) name = name[..^ext.Length];
            name = HashedName().IsMatch(name) && (onlyIndex ?? FolderIndex.Load(path + ".msf"))?.NameOf(name) is { } shown ? shown : ModifiedUtf7.Decode(name);
        }
        bool mbox = File.Exists(path);
        var folder = new MailFolder
        {
            Name = name, File = mbox ? path : null, Size = mbox ? new FileInfo(path).Length : 0,
            Index = File.Exists(path + ".msf") ? path + ".msf" : null, OnServerOnly = onlyIndex?.Missing ?? 0,
            ContainerClass = known?.Class, Comment = known?.Comment, IsExportRoot = known?.Root == true
        };
        foreach (var part in (string[])["cur", "new"])
            if (Directory.Exists(Path.Combine(path, part))) folder.MessageFiles.AddRange(Directory.EnumerateFiles(Path.Combine(path, part)).Order(StringComparer.Ordinal));
        if (Directory.Exists(path + ".sbd")) Fill(folder, path + ".sbd", root, manifest, depth + 1);
        return folder;
    }

    static void Fill(MailFolder folder, string dir, string root, Manifest? manifest, int depth)
    {
        if (depth > 64) return;
        var files = Directory.EnumerateFiles(dir).OrderBy(f => f, StringComparer.CurrentCultureIgnoreCase).ToList();
        var names = files.Select(f => Path.GetFileName(f)!).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var done = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        void Add(string path, FolderIndex? onlyIndex = null) { done.Add(Path.GetFileName(path)); folder.Children.Add(FromStore(path, root, manifest, depth, onlyIndex)); }
        foreach (var f in files)
        {
            var n = Path.GetFileName(f);
            if (n.EndsWith(".eml", StringComparison.OrdinalIgnoreCase)) { folder.MessageFiles.Add(f); continue; }
            if (n[0] is '.' or '#' || n[^1] == '~' || IgnoredNames.Contains(n, StringComparer.OrdinalIgnoreCase)) continue;
            if (n.EndsWith(".msf", StringComparison.OrdinalIgnoreCase) && !names.Contains(n[..^4]) && !Directory.Exists(f[..^4]) && FolderIndex.Load(f) is { IsImap: true } index) { Add(f[..^4], index); continue; }
            if (IgnoredSuffixes.Contains(Path.GetExtension(n), StringComparer.OrdinalIgnoreCase) && !names.Contains(n + ".msf")) continue;
            bool companion = names.Contains(n + ".msf") || Directory.Exists(f + ".sbd");
            // An empty file is an empty folder when anything around it says "mail"; elsewhere it could be any file.
            companion |= dir.EndsWith(".sbd", StringComparison.OrdinalIgnoreCase) || manifest?.Folders.ContainsKey(Relative(root, f)) == true || Path.GetExtension(n) == "";
            if (MboxReader.LooksLikeMbox(f) && (companion || new FileInfo(f).Length > 0)) Add(f);
        }
        // "Name" comes before "Name.sbd", so a folder is always handled together with its subfolders.
        foreach (var d in Directory.EnumerateDirectories(dir).OrderBy(f => f, StringComparer.OrdinalIgnoreCase))
        {
            var n = Path.GetFileName(d);
            if (n[0] == '.' || n.EndsWith(".mozmsgs", StringComparison.OrdinalIgnoreCase)) continue;
            if (Directory.Exists(Path.Combine(d, "cur"))) { Add(d); continue; }
            if (n.EndsWith(".sbd", StringComparison.OrdinalIgnoreCase))
            {
                n = n[..^4];
                if (done.Contains(n)) continue; // otherwise, subfolders whose parent is gone
            }
            var child = new MailFolder { Name = ModifiedUtf7.Decode(n) };
            Fill(child, d, root, manifest, depth + 1);
            if (child.Children.Count > 0 || child.MessageFiles.Count > 0) folder.Children.Add(child);
        }
    }

    /// <summary>Thunderbird replaces characters the disk does not allow with a hash and keeps the readable name in the index.</summary>
    [GeneratedRegex("[0-9a-f]{8}$")]
    private static partial Regex HashedName();
}
