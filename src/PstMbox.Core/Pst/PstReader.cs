using System.Text;
using PstMbox.Mapi;
using static PstMbox.Pst.NdbFile;

namespace PstMbox.Pst;

public sealed class PstFolder
{
    public required uint Id { get; init; }
    public required string Name { get; init; }
    public string ContainerClass { get; init; } = "";
    public PropBag Props { get; init; } = new();
    public List<PstFolder> Children { get; } = [];
    public List<uint> Messages { get; } = [];
    /// <summary>Items present in the file but missing from the folder's own list; they are recovered.</summary>
    public int Recovered { get; internal set; }
    /// <summary>Hidden configuration items (views, rules); never shown by mail programs.</summary>
    public int Hidden { get; internal set; }
    public bool IsWastebasket { get; internal set; }

    public IEnumerable<PstFolder> SelfAndDescendants() => Children.SelectMany(c => c.SelfAndDescendants()).Prepend(this);
}

/// <summary>Read-only access to a PST or OST file. The file is never modified.</summary>
public sealed class PstReader : IDisposable
{
    readonly NdbFile _ndb;
    readonly NameMap _names;
    readonly LtpReader _ltp;
    Encoding _ansi;

    static PstReader() => Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

    public string Path { get; }
    public PstFormat Format => _ndb.Format;
    public string DisplayName { get; } = "";
    /// <summary>Folder the user sees as the top of the mailbox.</summary>
    public PstFolder Root { get; }
    /// <summary>Folders outside the visible mailbox (search, sync state, recoverable items) that still hold messages.</summary>
    public List<PstFolder> Outside { get; } = [];
    public IReadOnlyList<string> Warnings => _ndb.Warnings;
    internal NdbFile Ndb => _ndb;
    internal LtpReader Ltp => _ltp;

    public PstReader(string path)
    {
        Path = path;
        _ansi = Encoding.GetEncoding(System.Globalization.CultureInfo.CurrentCulture.TextInfo.ANSICodePage is var cp and > 0 ? cp : 1252);
        _ndb = new NdbFile(path);
        try
        {
            _names = NameMap.Load(_ndb);
            _ltp = new LtpReader(_ndb, _names.Find, () => _ansi);
            var store = ReadStore();
            DisplayName = store.GetString(P.DisplayName) ?? "";
            Root = BuildFolders(store);
        }
        catch { _ndb.Dispose(); throw; }
    }

    PropBag ReadStore()
    {
        if (!_ndb.Nodes.TryGetValue(Nid.MessageStore, out var n)) return new();
        try { return _ltp.ReadProps(new Heap(_ndb, n), _ndb.Warnings); }
        catch (Exception ex) when (PstException.IsDamage(ex)) { _ndb.Warnings.Add("Propriedades da caixa ilegíveis: " + ex.Message); return new(); }
    }

    static uint EntryNid(byte[]? entryId) => entryId is { Length: >= 24 } ? U32(entryId, 20) : 0;

    PstFolder BuildFolders(PropBag store)
    {
        uint trash = EntryNid(store.GetBinary(P.IpmWastebasket));
        var folders = new Dictionary<uint, PstFolder>();
        var parents = new Dictionary<uint, uint>();
        var messages = new Dictionary<uint, List<uint>>();
        var hidden = new Dictionary<uint, int>();
        foreach (var n in _ndb.Nodes.Values.OrderBy(n => n.Nid))
        {
            switch (Nid.Type(n.Nid))
            {
                case Nid.TypeFolder:
                    var bag = new PropBag();
                    try { bag = _ltp.ReadProps(new Heap(_ndb, n), _ndb.Warnings); }
                    catch (Exception ex) when (PstException.IsDamage(ex)) { _ndb.Warnings.Add($"Pasta 0x{n.Nid:X} com propriedades ilegíveis: {ex.Message}"); }
                    folders[n.Nid] = new PstFolder
                    {
                        Id = n.Nid,
                        Name = bag.GetString(P.DisplayName) is { Length: > 0 } s ? s : n.Nid == Nid.RootFolder ? "" : $"Pasta {n.Nid:X}",
                        ContainerClass = bag.GetString(P.ContainerClass) ?? "",
                        Props = bag,
                        IsWastebasket = n.Nid == trash
                    };
                    parents[n.Nid] = n.Parent;
                    break;
                case Nid.TypeMessage:
                    if (!messages.TryGetValue(n.Parent, out var list)) messages[n.Parent] = list = [];
                    list.Add(n.Nid);
                    break;
                case Nid.TypeAssocMessage:
                    hidden[n.Parent] = hidden.GetValueOrDefault(n.Parent) + 1;
                    break;
            }
        }

        var orphans = new List<PstFolder>();
        foreach (var (id, f) in folders)
        {
            uint p = parents[id];
            f.Hidden = hidden.GetValueOrDefault(id);
            if (messages.Remove(id, out var own)) Assign(f, own);
            if (id == Nid.RootFolder) continue;
            if (p != id && folders.TryGetValue(p, out var parent)) parent.Children.Add(f);
            else orphans.Add(f);
        }
        foreach (var f in folders.Values) SortByTable(f);

        var top = folders.GetValueOrDefault(Nid.RootFolder);
        var root = folders.GetValueOrDefault(EntryNid(store.GetBinary(P.IpmSubtree)));
        if (root == null || root == top)
            root = top?.Children.FirstOrDefault(c => c.Name is "IPM_SUBTREE" or "Top of Personal Folders" or "Top of Outlook data file")
                ?? top?.SelfAndDescendants().FirstOrDefault(c => c.Name == "IPM_SUBTREE") ?? top;
        root ??= new PstFolder { Id = 0, Name = "" };

        // Messages whose folder is gone are lost for Outlook, but still in the file.
        if (messages.Count > 0)
        {
            var rescue = new PstFolder { Id = 0, Name = "Itens recuperados" };
            foreach (var ids in messages.Values) rescue.Messages.AddRange(ids);
            rescue.Recovered = rescue.Messages.Count;
            root.Children.Add(rescue);
        }
        root.Children.AddRange(orphans.Where(o => o != root));
        if (top != null && top != root)
        {
            var inside = root.SelfAndDescendants().ToHashSet();
            Outside.AddRange(top.SelfAndDescendants().Where(f => !inside.Contains(f) && f.Messages.Count > 0));
        }
        return root;
    }

    void Assign(PstFolder f, List<uint> ids)
    {
        HashSet<uint>? listed = null;
        try
        {
            if (_ndb.Nodes.TryGetValue(Nid.WithType(f.Id, Nid.TypeContents), out var t)) listed = [.. _ltp.RowIds(t)];
        }
        catch (Exception ex) when (PstException.IsDamage(ex)) { _ndb.Warnings.Add($"Índice da pasta \"{f.Name}\" ilegível ({ex.Message}); os itens foram localizados diretamente."); }
        f.Messages.AddRange(ids);
        if (listed != null) f.Recovered = ids.Count(i => !listed.Contains(i));
    }

    /// <summary>Keeps the folder order stored in the file.</summary>
    void SortByTable(PstFolder f)
    {
        if (f.Children.Count < 2 || !_ndb.Nodes.TryGetValue(Nid.WithType(f.Id, Nid.TypeHierarchy), out var t)) return;
        try
        {
            var order = _ltp.RowIds(t).Select((id, i) => (id, i)).ToDictionary(x => x.id, x => x.i);
            var sorted = f.Children.OrderBy(c => order.GetValueOrDefault(c.Id, int.MaxValue)).ToList();
            f.Children.Clear();
            f.Children.AddRange(sorted);
        }
        catch (Exception ex) when (PstException.IsDamage(ex)) { /* order is cosmetic */ }
    }

    public MapiMessage ReadMessage(uint id)
    {
        if (!_ndb.Nodes.TryGetValue(id, out var node)) throw new PstException($"Item 0x{id:X} inexistente.");
        try { return ReadMessage(node, 0); }
        catch (Exception ex) when (ex is not PstException && PstException.IsDamage(ex)) { throw new PstException("O item está danificado.", ex); }
    }

    MapiMessage ReadMessage(NodeRef node, int depth)
    {
        if (depth > 32) throw new PstException("Mensagens anexadas aninhadas além do limite.");
        var m = new MapiMessage();
        Dictionary<uint, NodeRef> subs;
        try { subs = _ndb.SubNodes(node.SubBid); }
        catch (Exception ex) when (PstException.IsDamage(ex)) { subs = []; m.Warnings.Add("Destinatários/anexos ilegíveis: " + ex.Message); }
        var heap = new Heap(_ndb, node, subs);
        var outer = _ansi;
        if (Format == PstFormat.Ansi) _ansi = MessageEncoding(heap) ?? _ansi;
        try { return FillMessage(m, heap, subs, depth); }
        finally { _ansi = outer; }
    }

    static Encoding? MessageEncoding(Heap heap)
    {
        foreach (var r in heap.Records(heap.UserRoot))
            if (U16(r, 0) == P.MessageCodepage && U16(r, 2) == PT.Long)
                try { return Encoding.GetEncoding((int)U32(r, 4)); }
                catch (Exception e) when (e is ArgumentException or NotSupportedException) { return null; }
        return null;
    }

    MapiMessage FillMessage(MapiMessage m, Heap heap, Dictionary<uint, NodeRef> subs, int depth)
    {
        foreach (var (k, v) in _ltp.ReadProps(heap, m.Warnings).Items) m.Props.Items[k] = v;

        foreach (var t in subs.Values.Where(s => Nid.Type(s.Nid) == 0x12))
        {
            try { m.Recipients.AddRange(_ltp.ReadTable(t).OrderBy(r => r.RowId).Select(r => r.Props)); }
            catch (Exception ex) when (PstException.IsDamage(ex)) { m.Warnings.Add("Lista de destinatários ilegível: " + ex.Message); }
        }
        foreach (var a in subs.Values.Where(s => Nid.Type(s.Nid) == Nid.TypeAttachment).OrderBy(s => s.Nid))
        {
            try { m.Attachments.Add(ReadAttachment(a, m.Warnings, depth)); }
            catch (Exception ex) when (PstException.IsDamage(ex)) { m.Warnings.Add("Anexo ilegível: " + ex.Message); }
        }
        return m;
    }

    MapiAttachment ReadAttachment(NodeRef node, List<string> warnings, int depth)
    {
        var lazy = new Dictionary<ushort, (ushort Type, uint Hnid)> { [P.AttachData] = default };
        var heap = new Heap(_ndb, node);
        var a = new MapiAttachment();
        foreach (var (k, v) in _ltp.ReadProps(heap, warnings, lazy).Items) a.Props.Items[k] = v;
        var (type, hnid) = lazy[P.AttachData];
        if (type == PT.Object)
        {
            var d = heap.Item(hnid);
            uint sub = d.Length >= 4 ? U32(d, 0) : 0;
            if (!heap.Subs.TryGetValue(sub, out var target)) throw new PstException("conteúdo do anexo ausente.");
            if (a.Props.GetInt(P.AttachMethod) == 5)
            {
                a.Embedded = ReadMessage(target, depth + 1);
                warnings.AddRange(a.Embedded.Warnings);
            }
            else { a.IsOle = true; a.Open = () => _ndb.OpenData(target.DataBid); }
        }
        else if (type == PT.Binary)
        {
            if (hnid == 0) a.Open = () => new MemoryStream([]);
            else if ((hnid & 0x1F) == 0) { var data = heap.Value(hnid); a.Open = () => new MemoryStream(data, false); }
            else if (heap.Subs.TryGetValue(hnid, out var target))
            {
                using (_ndb.OpenData(target.DataBid)) { } // fail now, not halfway through writing
                a.Open = () => _ndb.OpenData(target.DataBid);
            }
            else throw new PstException("conteúdo do anexo ausente.");
        }
        return a;
    }

    public void Dispose() => _ndb.Dispose();
}
