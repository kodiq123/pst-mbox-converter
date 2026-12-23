using System.Globalization;
using PstMbox.Mapi;
using PstMbox.Mbox;
using PstMbox.Mime;
using PstMbox.Pst;

namespace PstMbox.Conversion;

/// <summary>Builds a PST from a Thunderbird folder tree or loose mbox files.</summary>
public sealed class MboxToPst(ConversionOptions options, IProgress<Progress>? progress = null)
{
    static readonly HashSet<string> TrashNames = new(StringComparer.OrdinalIgnoreCase) { "Trash", "Lixeira", "Lixo", "Deleted Items", "Deleted", "Itens Excluídos", "Itens excluídos", "Papelera", "Elementos eliminados" };
    static readonly HashSet<string> InboxNames = new(StringComparer.OrdinalIgnoreCase) { "Inbox", "Caixa de Entrada", "Entrada", "Bandeja de entrada" };

    readonly ConversionReport _report = new() { Title = "MBOX (Thunderbird) → PST" };
    CancellationToken _cancel;
    int _done;
    long _bytesDone, _bytesTotal;

    /// <param name="selected">Folders to import, or null for all.</param>
    public ConversionReport Run(MailFolder tree, string source, string pstPath, string displayName, IReadOnlySet<MailFolder>? selected = null, CancellationToken cancel = default)
    {
        _cancel = cancel;
        pstPath = Path.GetFullPath(pstPath);
        if (File.Exists(pstPath)) throw new IOException($"\"{pstPath}\" já existe. Escolha outro nome; o programa nunca sobrescreve uma caixa.");
        Directory.CreateDirectory(Path.GetDirectoryName(pstPath)!);
        string partial = pstPath + ".partial";
        if (File.Exists(partial)) File.Delete(partial);
        _report.Source = source;
        _report.Output = pstPath;
        bool Wanted(MailFolder f) => selected == null || selected.Contains(f);
        _bytesTotal = Math.Max(1, tree.SelfAndDescendants().Where(Wanted).Sum(f => f.Size + f.MessageFiles.Sum(x => new FileInfo(x).Length)));

        var trash = tree.Children.FirstOrDefault(c => TrashNames.Contains(c.Name));
        var written = new List<(PstWriter.Folder Folder, FolderResult Result)>();
        try
        {
            using (var pst = new PstWriter(partial, displayName, trash?.Name ?? "Itens Excluídos"))
            {
                var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { pst.DeletedItems.Name };
                if (tree.File != null || tree.MessageFiles.Count > 0)
                {
                    if (Wanted(tree) && (tree.Size > 0 || tree.MessageFiles.Count > 0)) Import(tree, pst, pst.Top, "(raiz)", written);
                }
                foreach (var c in tree.Children) Walk(c, pst, pst.Top, names, "", c == trash ? pst.DeletedItems : null, Wanted, written);
                _cancel.ThrowIfCancellationRequested();
                progress?.Report(new("Gravando índices", "", _done, _done));
                pst.Complete();
                if (pst.Length > PstWriter.OutlookDefaultLimit)
                    _report.Add(Severity.Warning, "O PST passou de 50 GB, limite padrão do Outlook. Para abri-lo, aumente MaxLargeFileSize no Registro ou converta as pastas em mais de um arquivo.");
            }
            if (options.Verify) Verify(partial, written);
            _cancel.ThrowIfCancellationRequested();
            File.Move(partial, pstPath);
        }
        catch
        {
            if (File.Exists(partial)) File.Delete(partial);
            throw;
        }
        _report.Save(options.ReportDirectory ?? Path.GetDirectoryName(pstPath)!, Path.GetFileNameWithoutExtension(pstPath));
        return _report;
    }

    void Walk(MailFolder f, PstWriter pst, PstWriter.Folder parent, HashSet<string> siblings, string path, PstWriter.Folder? existing, Func<MailFolder, bool> wanted, List<(PstWriter.Folder, FolderResult)> written)
    {
        if (!f.SelfAndDescendants().Any(wanted)) return;
        // "IPF.Imap" comes from the OST of an IMAP account; in a PST, Outlook treats such folders as broken.
        var target = existing ?? pst.AddFolder(parent, MailTree.Unique(f.Name, siblings), f.ContainerClass is null or "IPF.Imap" ? "IPF.Note" : f.ContainerClass, f.Comment);
        if (existing != null && !string.IsNullOrEmpty(f.Comment)) existing.Props.Set(P.Comment, f.Comment);
        path = path == "" ? f.Name : path + " / " + f.Name;
        if (parent == pst.Top && pst.Inbox == null && InboxNames.Contains(f.Name)) pst.Inbox = target;
        if (wanted(f)) Import(f, pst, target, path, written);
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var c in f.Children) Walk(c, pst, target, names, path, null, wanted, written);
    }

    void Import(MailFolder f, PstWriter pst, PstWriter.Folder target, string path, List<(PstWriter.Folder, FolderResult)> written)
    {
        var result = new FolderResult { Path = path };
        _report.Folders.Add(result);
        written.Add((target, result));
        int deleted = 0;
        long basis = _bytesDone;
        var index = f.Index == null ? null : FolderIndex.Load(f.Index, f.File);
        void Add(byte[] raw, DateTime? fallback, FolderIndex.Message? state)
        {
            _cancel.ThrowIfCancellationRequested();
            if (_done++ % 25 == 0) progress?.Report(new("Convertendo", path, (int)(_bytesDone * 1000 / _bytesTotal), 1000));
            if (!options.IncludeDeleted && state == null && MimeToMapi.ReadFlags(raw).HasFlag(MozFlags.Expunged)) { deleted++; return; }
            result.Source++;
            string subject = "";
            try
            {
                var m = MimeToMapi.Convert(raw, fallback, state: state);
                subject = m.Subject;
                foreach (var w in m.Warnings) _report.Add(Severity.Warning, $"{path} — \"{subject}\": {w}");
                pst.AddMessage(target, m);
                result.Converted++;
            }
            catch (Exception e) when (e is PstException or FormatException or ArgumentException or InvalidOperationException or OverflowException or NotSupportedException)
            {
                _report.Add(Severity.Error, $"{path} — mensagem {result.Source} \"{subject}\" não convertida: {e.Message}");
            }
        }
        if (f.File != null)
        {
            var leftovers = new HashSet<long>();
            foreach (var (at, raw) in MboxReader.Read(f.File, at => _bytesDone = basis + at))
            {
                var state = index?.Find(at.ToString(CultureInfo.InvariantCulture), MimeToMapi.MessageId(raw));
                if (state == null && !options.IncludeDeleted && index?.IsLeftover(at) == true) leftovers.Add(at);
                else Add(raw, null, state);
            }
            if (leftovers.Count == 0 || !index!.Contradicted) deleted += leftovers.Count;
            else
            {
                _report.Add(Severity.Warning, $"{path}: o índice do Thunderbird não confere com o arquivo, então nada foi descartado. {Words.Count(leftovers.Count, "mensagem que ele não lista também foi incluída", "mensagens que ele não lista também foram incluídas")}; pode haver repetidas ou já excluídas.");
                foreach (var (at, raw) in MboxReader.Read(f.File)) if (leftovers.Contains(at)) Add(raw, null, null);
            }
            _bytesDone = basis + f.Size;
        }
        foreach (var file in f.MessageFiles)
        {
            var raw = File.ReadAllBytes(file);
            Add(raw, File.GetLastWriteTimeUtc(file), index?.Find(Path.GetFileName(file), MimeToMapi.MessageId(raw)));
            _bytesDone += raw.Length;
        }
        if (index?.Missing is > 0 and var away)
        {
            if (index.IsImap) _report.OnServerOnly += away;
            _report.Add(Severity.Warning, index.IsImap
                ? $"{path}: {Words.Count(away, "mensagem aparece no Thunderbird, mas está", "mensagens aparecem no Thunderbird, mas estão")} só no servidor. Para incluir tudo, baixe a pasta (Propriedades da pasta > Sincronização > Baixar agora), feche o Thunderbird e converta de novo."
                : $"{path}: {Words.Count(away, "mensagem listada pelo Thunderbird não tem", "mensagens listadas pelo Thunderbird não têm")} mais arquivo no disco.");
        }
        if (deleted > 0) result.Note = Words.Count(deleted, "mensagem já excluída no Thunderbird (pasta não compactada) foi ignorada.", "mensagens já excluídas no Thunderbird (pasta não compactada) foram ignoradas.");
    }

    void Verify(string path, List<(PstWriter.Folder Folder, FolderResult Result)> written)
    {
        using var reader = new PstReader(path);
        var folders = reader.Root.SelfAndDescendants().ToDictionary(f => f.Id);
        int total = written.Sum(w => w.Result.Converted), done = 0;
        foreach (var (folder, result) in written)
        {
            result.Verified = 0;
            foreach (var id in folders[folder.Nid].Messages)
            {
                _cancel.ThrowIfCancellationRequested();
                if (done++ % 50 == 0) progress?.Report(new("Conferindo", result.Path, done, total));
                var m = reader.ReadMessage(id);
                if (m.Warnings.Count == 0) result.Verified++;
                else _report.Add(Severity.Error, $"{result.Path} — \"{m.Subject}\": {m.Warnings[0]}");
            }
        }
        foreach (var w in reader.Warnings) _report.Add(Severity.Error, "Conferência do PST: " + w);
    }
}
