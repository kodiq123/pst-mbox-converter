using System.Text;
using PstMbox.Mapi;
using PstMbox.Mbox;
using PstMbox.Mime;
using PstMbox.Pst;

namespace PstMbox.Conversion;

/// <summary>Exports a PST/OST as a Thunderbird folder tree.</summary>
public sealed class PstToMbox(ConversionOptions options, IProgress<Progress>? progress = null)
{
    readonly MapiToMime _mime = new(options.KeepOutlookProps);
    readonly ConversionReport _report = new() { Title = "PST/OST → MBOX (Thunderbird)" };
    readonly Manifest _manifest = new();
    readonly HashSet<string> _pimNames = new(StringComparer.OrdinalIgnoreCase);
    PstReader _reader = null!;
    CancellationToken _cancel;
    string _staging = "";
    int _done, _total;

    /// <param name="selected">Folder ids to export, or null for all.</param>
    /// <param name="includeOutside">Also export folders Outlook does not show (recoverable items, contact caches...), whatever was selected.</param>
    public ConversionReport Run(PstReader reader, string outputDirectory, IReadOnlySet<uint>? selected = null, bool includeOutside = false, CancellationToken cancel = default)
    {
        _reader = reader;
        _cancel = cancel;
        Directory.CreateDirectory(outputDirectory);
        var taken = Directory.EnumerateFileSystemEntries(outputDirectory).Select(p => Path.GetFileName(p)!).Select(n => n.EndsWith(".sbd", StringComparison.OrdinalIgnoreCase) ? n[..^4] : n).ToHashSet(StringComparer.OrdinalIgnoreCase);
        string name = MailTree.Unique(MailTree.FileName(Path.GetFileNameWithoutExtension(reader.Path)), taken);
        string staging = _staging = Path.Combine(outputDirectory, ".pstmbox-tmp-" + Guid.NewGuid().ToString("N")[..8]);
        string reports = options.ReportDirectory ?? outputDirectory;
        _report.Source = reader.Path;
        _report.Output = Path.Combine(outputDirectory, name);

        var root = reader.Root;
        var extra = new PstFolder { Id = 0, Name = "Pastas ocultas" };
        if (includeOutside)
            foreach (var f in reader.Outside)
            {
                var copy = new PstFolder { Id = f.Id, Name = f.Name, ContainerClass = f.ContainerClass };
                copy.Messages.AddRange(f.Messages);
                extra.Children.Add(copy);
            }
        else if (reader.Outside.Count > 0)
            _report.Add(Severity.Info, $"Pastas internas que o Outlook não mostra ({string.Join(", ", reader.Outside.Select(f => f.Name).Distinct().Take(8))}) não foram exportadas: {Words.Count(reader.Outside.Sum(f => f.Messages.Count), "item", "itens")}. Marque \"Incluir pastas ocultas\" para incluí-las.");

        bool Wanted(PstFolder f) => selected == null || selected.Contains(f.Id) || f == extra || extra.Children.Contains(f);
        _total = root.SelfAndDescendants().Concat(extra.SelfAndDescendants()).Where(Wanted).Sum(f => f.Messages.Count);
        try
        {
            Directory.CreateDirectory(staging);
            _manifest.Folders[name] = new(name, null, true);
            Export(root, staging, name, "", Wanted, reports, extra.Children.Count > 0 ? extra : null);

            foreach (var w in reader.Warnings.Distinct()) _report.Add(Severity.Warning, w);
            _cancel.ThrowIfCancellationRequested();
            // Everything is complete: publish it with renames, which cannot leave half a mailbox behind.
            if (Directory.Exists(Path.Combine(staging, name + ".sbd"))) Directory.Move(Path.Combine(staging, name + ".sbd"), Path.Combine(outputDirectory, name + ".sbd"));
            File.Move(Path.Combine(staging, name), Path.Combine(outputDirectory, name));
            _manifest.Save(Manifest.PathFor(outputDirectory, name));
        }
        finally
        {
            if (Directory.Exists(staging)) Directory.Delete(staging, true);
        }
        _report.Save(reports, name);
        return _report;
    }

    void Export(PstFolder folder, string dir, string fileName, string displayPath, Func<PstFolder, bool> wanted, string reports, PstFolder? extra)
    {
        var file = Path.Combine(dir, fileName);
        var children = folder.Children.Where(c => c.SelfAndDescendants().Any(wanted)).ToList();
        if (extra != null) children.Add(extra);
        using (var stream = new FileStream(file, FileMode.CreateNew, FileAccess.Write, FileShare.None, 1 << 20))
        using (var mbox = new MboxWriter(stream))
            if (wanted(folder)) ExportMessages(folder, mbox, displayPath == "" ? "(raiz)" : displayPath, reports);

        if (wanted(folder) && options.Verify && folder.Messages.Count > 0)
        {
            progress?.Report(new("Conferindo", displayPath, _done, _total));
            var result = _report.Folders[^1];
            result.Verified = 0;
            foreach (var _ in MboxReader.Read(file)) { _cancel.ThrowIfCancellationRequested(); result.Verified++; }
            if (result.Verified != result.Converted) _report.Add(Severity.Error, $"{displayPath}: gravados {result.Converted}, relidos {result.Verified}.");
        }

        if (children.Count == 0) return;
        var sub = file + ".sbd";
        Directory.CreateDirectory(sub);
        var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var c in children)
        {
            var childFile = MailTree.Unique(MailTree.FileName(c.Name), taken);
            var key = Path.GetRelativePath(_staging, Path.Combine(sub, childFile)).Replace('\\', '/');
            _manifest.Folders[key] = new(c.Name, c.ContainerClass is "" ? null : c.ContainerClass, Comment: c.Props.GetString(P.Comment) is { Length: > 0 } comment ? comment : null);
            Export(c, sub, childFile, displayPath == "" ? c.Name : displayPath + " / " + c.Name, wanted, reports, null);
        }
    }

    void ExportMessages(PstFolder folder, MboxWriter mbox, string path, string reports)
    {
        var result = new FolderResult { Path = path, Source = folder.Messages.Count };
        _report.Folders.Add(result);
        if (folder.Recovered > 0) result.Note = Words.Count(folder.Recovered, "item fora do índice da pasta foi recuperado. ", "itens fora do índice da pasta foram recuperados. ");
        if (folder.Hidden > 0) result.Note += Words.Count(folder.Hidden, "item de configuração do Outlook não se aplica ao MBOX.", "itens de configuração do Outlook não se aplicam ao MBOX.");
        var contacts = new StringBuilder();
        var calendar = new StringBuilder();
        int headersOnly = 0;
        foreach (var id in folder.Messages)
        {
            _cancel.ThrowIfCancellationRequested();
            if (_done % 25 == 0) progress?.Report(new("Convertendo", path, _done, _total));
            _done++;
            string subject = "";
            try
            {
                var m = _reader.ReadMessage(id);
                subject = m.Subject;
                foreach (var w in m.Warnings) _report.Add(Severity.Warning, $"{path} — \"{subject}\": {w}");
                if (((m.Props.GetInt(P.MessageStatus) ?? 0) & 0x1000) != 0) headersOnly++;
                using var spool = (m.Props.GetInt(P.MessageSize) ?? 0) > 100_000_000
                    ? new FileStream(Path.Combine(Path.GetTempPath(), Path.GetRandomFileName()), FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None, 1 << 20, FileOptions.DeleteOnClose)
                    : (Stream)new MemoryStream();
                _mime.Write(m, spool);
                spool.Position = 0;
                mbox.Add(m.Props.GetTime(P.DeliveryTime) ?? m.Props.GetTime(P.ClientSubmitTime) ?? m.Props.GetTime(P.CreationTime), Flags(m), m.Props.GetStrings(PropName.Keywords).Select(MimeToMapi.TagKey), s => spool.CopyTo(s));
                result.Converted++;
                if (options.ExportContactsAndCalendar)
                {
                    if (Pim.IsContact(m.Class)) contacts.Append(Pim.Contact(m));
                    else if (m.Class.StartsWith("IPM.Appointment", StringComparison.OrdinalIgnoreCase)) calendar.Append(Pim.Event(m));
                    else if (Pim.IsTask(m.Class)) calendar.Append(Pim.Todo(m));
                }
            }
            catch (Exception e) when (e is PstException or FormatException or ArgumentException or InvalidOperationException or OverflowException or NotSupportedException or IndexOutOfRangeException or EndOfStreamException)
            {
                _report.Add(Severity.Error, $"{path} — item 0x{id:X} \"{subject}\" não convertido: {e.Message}");
            }
        }
        _report.OnServerOnly += headersOnly;
        if (headersOnly > 0) _report.Add(Severity.Warning, $"{path}: {Words.Count(headersOnly, "mensagem tinha", "mensagens tinham")} só o cabeçalho baixado do servidor; o corpo nunca esteve neste arquivo.");
        SavePim(reports, path, ".vcf", contacts.ToString());
        if (calendar.Length > 0) SavePim(reports, path, ".ics", Pim.Calendar(calendar.ToString()));
    }

    void SavePim(string reports, string path, string ext, string content)
    {
        if (content.Length == 0) return;
        var dir = Path.Combine(reports, Path.GetFileName(_report.Output) + " - contatos e agenda");
        Directory.CreateDirectory(dir);
        var file = Path.Combine(dir, MailTree.Unique(MailTree.FileName(path.Replace(" / ", " - ")) + ext, _pimNames));
        File.WriteAllText(file, content, new UTF8Encoding(false));
        _report.Add(Severity.Info, $"{path}: também salvo em \"{file}\" para importar no catálogo ou na agenda do Thunderbird.");
    }

    static MozFlags Flags(MapiMessage m)
    {
        var p = m.Props;
        var f = MozFlags.None;
        if (((p.GetInt(P.MessageFlags) ?? 1) & 1) != 0) f |= MozFlags.Read;
        int verb = p.GetInt(P.LastVerb) ?? 0, icon = p.GetInt(P.IconIndex) ?? 0;
        if (verb is 102 or 103 || icon == 0x105) f |= MozFlags.Replied;
        if (verb == 104 || icon == 0x106) f |= MozFlags.Forwarded;
        if (p.GetInt(P.FlagStatus) == 2) f |= MozFlags.Starred;
        if (m.Attachments.Any(a => a.Props.GetBool(P.AttachHidden) != true)) f |= MozFlags.Attachment;
        return f;
    }
}
