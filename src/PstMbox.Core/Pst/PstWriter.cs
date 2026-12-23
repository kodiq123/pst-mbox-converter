using System.Buffers.Binary;
using System.Text;
using PstMbox.Mapi;

namespace PstMbox.Pst;

/// <summary>Creates a new Unicode PST (Outlook 2003 and later) without needing Outlook.</summary>
public sealed class PstWriter : IDisposable
{
    /// <summary>Outlook refuses larger files unless a registry policy raises the limit.</summary>
    public const long OutlookDefaultLimit = 50L * 1024 * 1024 * 1024;

    public sealed class Folder
    {
        internal uint Nid;
        internal uint Parent;
        internal PropBag Props = new();
        internal List<Folder> Children = [];
        internal LtpWriter.TableBuilder? Contents;
        internal int Count, Unread;
        public string Name { get; internal set; } = "";
    }

    static readonly (ushort, ushort)[] HierarchyColumns =
        [(0x0E30, 0x102), (0x0E33, 0x14), (0x0E34, 0x102), (0x0E38, 3), (0x3001, 0x1F), (0x3602, 3), (0x3603, 3), (0x360A, 0xB), (0x3613, 0x1F), (0x6635, 3), (0x6636, 3)];
    static readonly (ushort, ushort)[] ContentsColumns =
        [(0x0017, 3), (0x001A, 0x1F), (0x0036, 3), (0x0037, 0x1F), (0x0039, 0x40), (0x0042, 0x1F), (0x0057, 0xB), (0x0058, 0xB), (0x0070, 0x1F), (0x0071, 0x102),
         (0x0E03, 0x1F), (0x0E04, 0x1F), (0x0E06, 0x40), (0x0E07, 3), (0x0E08, 3), (0x0E17, 3), (0x0E30, 0x102), (0x0E33, 0x14), (0x0E34, 0x102), (0x0E38, 3),
         (0x0E3C, 0x102), (0x0E3D, 0x102), (0x1097, 3), (0x3008, 0x40), (0x3013, 0x102), (0x65C6, 3)];
    static readonly (ushort, ushort)[] AssocColumns =
        [(0x001A, 0x1F), (0x0E07, 3), (0x0E17, 3), (0x3001, 0x1F), (0x6800, 0x1F), (0x6803, 0xB), (0x6805, 0x1003), (0x682F, 0x1F), (0x7003, 3), (0x7004, 0x102), (0x7005, 0x102), (0x7006, 0x1F), (0x7007, 3)];
    static readonly (ushort, ushort)[] SearchColumns =
        [(0x0017, 3), (0x001A, 0x1F), (0x0036, 3), (0x0037, 0x1F), (0x0042, 0x1F), (0x0057, 0xB), (0x0058, 0xB), (0x0E03, 0x1F), (0x0E04, 0x1F), (0x0E05, 0x1F), (0x0E06, 0x40),
         (0x0E07, 3), (0x0E08, 3), (0x0E17, 3), (0x0E2A, 0xB), (0x3008, 0x40), (0x67F1, 3)];
    static readonly (ushort, ushort)[] RecipientColumns =
        [(0x0C15, 3), (0x0E0F, 0xB), (0x0FF9, 0x102), (0x0FFE, 3), (0x0FFF, 0x102), (0x3001, 0x1F), (0x3002, 0x1F), (0x3003, 0x1F), (0x300B, 0x102), (0x3900, 3), (0x39FF, 0x1F), (0x3A40, 0xB)];
    static readonly (ushort, ushort)[] AttachmentColumns = [(0x0E20, 3), (0x3704, 0x1F), (0x3705, 3), (0x370B, 3)];

    readonly NdbWriter _ndb;
    readonly LtpWriter _ltp;
    readonly Dictionary<PropName, ushort> _names = [];
    readonly Guid _uid = Guid.NewGuid();
    readonly string _displayName;
    readonly Folder _root, _search, _views, _commonViews;
    uint _nextFolder = 0x401, _nextMessage = 0x10001;

    /// <summary>Top of the visible mailbox.</summary>
    public Folder Top { get; }
    public Folder DeletedItems { get; }
    public long Length => _ndb.Length;

    public PstWriter(string path, string displayName, string deletedItemsName = "Itens Excluídos")
    {
        _displayName = displayName;
        _ndb = new NdbWriter(path);
        _ltp = new LtpWriter(_ndb, NameId);
        _root = new Folder { Nid = Nid.RootFolder, Parent = Nid.RootFolder };
        Top = AddFolder(_root, "Top of Personal Folders", null);
        _search = AddFolder(_root, "Search Root", null);
        DeletedItems = AddFolder(Top, deletedItemsName);
        _views = AddFolder(_root, "IPM_VIEWS", null);
        _commonViews = AddFolder(_root, "IPM_COMMON_VIEWS", null);
    }

    /// <summary>Folder that Outlook treats as the inbox of this file.</summary>
    public Folder? Inbox { get; set; }
    uint InboxNid => (Inbox ?? Top).Nid;

    ushort NameId(PropName name)
    {
        if (_names.TryGetValue(name, out var id)) return id;
        if (_names.Count >= 0x7FFE) throw new PstException("Limite de propriedades nomeadas do PST atingido.");
        return _names[name] = (ushort)(0x8000 + _names.Count);
    }

    public Folder AddFolder(Folder parent, string name, string? containerClass = "IPF.Note", string? comment = null)
    {
        var f = new Folder { Nid = _nextFolder++ << 5 | Nid.TypeFolder, Parent = parent.Nid, Name = name };
        if (!string.IsNullOrEmpty(containerClass)) f.Props.Set(P.ContainerClass, containerClass);
        if (!string.IsNullOrEmpty(comment)) f.Props.Set(P.Comment, comment);
        parent.Children.Add(f);
        return f;
    }

    public void AddMessage(Folder folder, MapiMessage message)
    {
        var (data, sub, _) = WriteMessage(message, 0);
        uint nid = _nextMessage++ << 5 | Nid.TypeMessage;
        _ndb.AddNode(new(nid, data, sub, folder.Nid));
        folder.Contents ??= _ltp.NewTable(ContentsColumns);
        folder.Contents.AddRow(nid, message.Props);
        folder.Count++;
        if (((message.Props.GetInt(P.MessageFlags) ?? 0) & 1) == 0) folder.Unread++;
    }

    (ulong Data, ulong Sub, int Size) WriteMessage(MapiMessage m, int depth)
    {
        if (depth > 32) throw new PstException("Mensagens anexadas aninhadas além do limite.");
        var subs = new LtpWriter.SubNodes();
        long start = _ndb.DataWritten;

        var columns = m.Recipients.SelectMany(r => r.Items).Where(i => i.Key.Name == null).Select(i => (i.Key.Id, i.Value.Type)).Concat(RecipientColumns).Distinct();
        var recipients = _ltp.NewTable(columns);
        uint row = 1; // zero is not a valid row id
        foreach (var r in m.Recipients) recipients.AddRow(row++, r);
        var (rd, rs) = recipients.Write();
        subs.List.Add(new(Nid.RecipientTable, rd, rs, 0));

        if (m.Attachments.Count > 0)
        {
            var table = _ltp.NewTable(AttachmentColumns);
            uint n = 0x401;
            foreach (var a in m.Attachments)
            {
                uint nid = n++ << 5 | Nid.TypeAttachment;
                var asubs = new LtpWriter.SubNodes();
                var refs = new List<(ushort, ushort, uint, uint)>();
                long length = 0;
                if (a.Embedded != null)
                {
                    var (ed, es, esize) = WriteMessage(a.Embedded, depth + 1);
                    length = esize;
                    refs.Add((P.AttachData, PT.Object, asubs.Add(ed, es, Nid.TypeMessage), (uint)esize));
                }
                else if (a.Open != null)
                {
                    using var s = a.Open();
                    var (bid, len) = _ndb.WriteData(s);
                    length = len;
                    if (len == 0) a.Props.Set(P.AttachData, Array.Empty<byte>());
                    else if (a.IsOle) refs.Add((P.AttachData, PT.Object, asubs.Add(bid, 0, Nid.TypeStorage), (uint)len));
                    else refs.Add((P.AttachData, PT.Binary, asubs.Add(bid), 0));
                }
                if (!a.Props.Has(P.AttachMethod)) a.Props.Set(P.AttachMethod, a.Embedded != null ? 5 : a.IsOle ? 6 : 1);
                if (!a.Props.Has(P.RenderingPosition)) a.Props.Set(P.RenderingPosition, -1);
                // Same arithmetic as Outlook: the bytes of every property, this one included, with booleans taking one.
                a.Props.Set(P.AttachSize, 0);
                length += a.Props.Items.Where(i => i.Key != P.AttachData).Sum(i => i.Value.Type == PT.Boolean ? 1L : i.Value.Data.Length);
                a.Props.Set(P.AttachSize, (int)Math.Min(int.MaxValue, length));
                ulong data = _ltp.WriteProps(a.Props, asubs, refs);
                subs.List.Add(new(nid, data, _ndb.WriteSubNodes(asubs.List), 0));
                table.AddRow(nid, a.Props);
            }
            var (td, ts) = table.Write();
            subs.List.Add(new(Nid.AttachmentTable, td, ts, 0));
        }

        var p = m.Props;
        if (!p.Has(P.MessageClass)) p.Set(P.MessageClass, "IPM.Note");
        int flags = p.GetInt(P.MessageFlags) ?? 0;
        p.Set(P.MessageFlags, m.Attachments.Count > 0 ? flags | 0x10 : flags & ~0x10);
        p.Set(P.MessageSize, 0); // replaced by WriteProps
        if (!p.Has(P.MessageStatus)) p.Set(P.MessageStatus, 0);
        var now = DateTime.UtcNow;
        if (!p.Has(P.CreationTime)) p.Set(P.CreationTime, now);
        if (!p.Has(P.LastModified)) p.Set(P.LastModified, now);
        if (!p.Has(P.SearchKey)) p.Set(P.SearchKey, Guid.NewGuid().ToByteArray());
        SetDisplay(m, P.DisplayTo, 1);
        SetDisplay(m, P.DisplayCc, 2);
        SetDisplay(m, P.DisplayBcc, 3);
        ulong main = _ltp.WriteProps(p, subs, null, start);
        return (main, _ndb.WriteSubNodes(subs.List), p.GetInt(P.MessageSize)!.Value);
    }

    static void SetDisplay(MapiMessage m, int id, int type)
    {
        if (!m.Props.Has(id))
            m.Props.Set(id, string.Join("; ", m.Recipients.Where(r => (r.GetInt(P.RecipientType) & 0xF) == type).Select(r => r.GetString(P.DisplayName) ?? r.GetString(P.EmailAddress))));
    }

    byte[] EntryId(uint nid)
    {
        var e = new byte[24];
        _uid.ToByteArray().CopyTo(e, 4);
        BinaryPrimitives.WriteUInt32LittleEndian(e.AsSpan(20), nid);
        return e;
    }

    void WriteTable(uint nid, LtpWriter.TableBuilder table)
    {
        var (d, s) = table.Write();
        _ndb.AddNode(new(nid, d, s, 0));
    }

    void WriteNode(uint nid, PropBag bag, uint parent = 0)
    {
        var subs = new LtpWriter.SubNodes();
        ulong d = _ltp.WriteProps(bag, subs);
        _ndb.AddNode(new(nid, d, _ndb.WriteSubNodes(subs.List), parent));
    }

    static void Describe(PropBag b, string name, int count, int unread, bool subfolders)
    {
        b.Set(P.DisplayName, name);
        b.Set(P.ContentCount, count);
        b.Set(P.UnreadCount, unread);
        b.Set(P.Subfolders, subfolders);
    }

    void WriteFolder(Folder f, PropBag? extraRow = null, uint extraNid = 0)
    {
        Describe(f.Props, f.Name, f.Count, f.Unread, f.Children.Count > 0);
        WriteNode(f.Nid, f.Props, f.Parent);
        var h = _ltp.NewTable(HierarchyColumns);
        foreach (var c in f.Children)
        {
            WriteFolder(c);
            h.AddRow(c.Nid, c.Props);
        }
        if (extraRow != null) h.AddRow(extraNid, extraRow);
        WriteTable(Nid.WithType(f.Nid, Nid.TypeHierarchy), h);
        WriteTable(Nid.WithType(f.Nid, Nid.TypeContents), f.Contents ?? _ltp.NewTable(ContentsColumns));
        WriteTable(Nid.WithType(f.Nid, Nid.TypeAssocContents), _ltp.NewTable(AssocColumns));
        f.Contents = null;
    }

    public void Complete()
    {
        // The SPAM search folder is part of every PST ([MS-PST] 2.7.3.4.4).
        const uint spam = 0x2223;
        var spamProps = new PropBag();
        Describe(spamProps, "SPAM Search Folder 2", 0, 0, false);
        WriteNode(spam, spamProps, Nid.RootFolder);
        _ndb.AddNode(new(Nid.WithType(spam, 6), 0, 0, 0)); // update queue
        var criteria = new PropBag();
        criteria.Set(0x660B, 0);
        WriteNode(Nid.WithType(spam, 7), criteria);
        WriteTable(Nid.WithType(spam, 0x10), _ltp.NewTable(SearchColumns));
        WriteFolder(_root, spamProps, spam);

        var store = new PropBag();
        byte[] history = [1, 0, 0, 0, .. Guid.NewGuid().ToByteArray(), 1, 0, 0, 0];
        store.Set(0x0E34, history);
        store.Set(0x0E38, 0);
        store.Set(P.RecordKey, _uid.ToByteArray());
        store.Set(P.DisplayName, _displayName);
        store.Set(P.IpmSubtree, EntryId(Top.Nid));
        store.Set(P.IpmWastebasket, EntryId(DeletedItems.Nid));
        store.Set(P.Finder, EntryId(_search.Nid));
        store.Set(0x35E5, EntryId(_views.Nid));
        store.Set(0x35E6, EntryId(_commonViews.Nid));
        store.Set(0x35DF, 0xE9);
        store.Set(0x67FF, 0);    // no password
        WriteNode(Nid.MessageStore, store);

        WriteTable(0x60D, _ltp.NewTable(HierarchyColumns));
        WriteTable(0x60E, _ltp.NewTable(ContentsColumns));
        WriteTable(0x60F, _ltp.NewTable(AssocColumns));
        WriteTable(0x610, _ltp.NewTable(SearchColumns));
        WriteTable(Nid.AttachmentTable, _ltp.NewTable(AttachmentColumns));
        WriteTable(Nid.RecipientTable, _ltp.NewTable(RecipientColumns));
        // Auxiliary tables Outlook itself puts in every new file.
        // The receive-folder table must be populated or the store does not open.
        var receive = _ltp.NewTable([(0x001A, 0x1F), (0x6605, 3)]);
        uint row = 1;
        foreach (var (cls, target) in new[] { ("", InboxNid), ("IPM", InboxNid), ("REPORT.IPM", InboxNid), ("IPC", Nid.RootFolder) })
        {
            var r = new PropBag();
            r.Set(P.MessageClass, cls);
            r.Set(0x6605, (int)target);
            receive.AddRow(row++, r);
        }
        WriteTable(0x62B, receive);
        WriteTable(0x64C, _ltp.NewTable([(0x0039, 0x40), (0x0E10, 3), (0x0E14, 3)]));
        WriteTable(0x6B6, _ltp.NewTable([(0x0E33, 0x14), (0x0E37, 0x102), (0x0E38, 3)]));
        WriteTable(0x6D7, _ltp.NewTable([(0x001A, 0x1F), (0x0E30, 0x102), (0x0E31, 0x102), (0x0E33, 0x14), (0x0E34, 0x102), (0x0E38, 3), (0x0E3E, 0x102)]));
        WriteTable(0x6F8, _ltp.NewTable([(0x0E33, 0x14), (0x3007, 0x40)]));
        // Undocumented, but Outlook refuses to open a store without this (empty) 16-byte-key index.
        // The heap root is a pointer to the tree, not the tree itself; the repair tool gives up otherwise.
        var index = new HeapBuilder(0x9C);
        uint pointer = index.Add(new byte[4]);
        byte[] tree = new byte[4];
        BinaryPrimitives.WriteUInt32LittleEndian(tree, index.Add(LtpWriter.TreeHeader(16, 4, 0, 0)));
        index.Replace(pointer, tree);
        _ndb.AddNode(new(0xC01, _ndb.WriteBlocks(index.Build(pointer)), 0, 0));
        _ndb.AddNode(new(0x261, 0, 0, 0)); // search domain
        _ndb.AddNode(new(0x1E1, 0, 0, 0)); // search management queue
        _ndb.AddNode(new(0x201, 0, 0, 0)); // search activity list
        // Undocumented as well: a queue whose only entry registers the search folder.
        byte[] entry = new byte[20];
        entry[2] = 9;
        BinaryPrimitives.WriteUInt32LittleEndian(entry.AsSpan(4), spam);
        _ndb.AddNode(new(0xEC1, _ndb.WriteBlocks([entry]), 0, 0));
        WriteNames();

        _ndb.Complete();
    }

    void WriteNames()
    {
        var guids = new List<Guid>();
        var entries = new MemoryStream();
        var strings = new MemoryStream();
        var buckets = new SortedDictionary<int, MemoryStream>();
        Span<byte> e = stackalloc byte[8], len = stackalloc byte[4];
        foreach (var (name, id) in _names.OrderBy(n => n.Value))
        {
            int g = name.Set == Guid.Empty ? 0 : name.Set == PropSets.Mapi ? 1 : name.Set == PropSets.PublicStrings ? 2 : guids.IndexOf(name.Set) + 3;
            if (g == 2 && name.Set != PropSets.PublicStrings) { guids.Add(name.Set); g = guids.Count + 2; }
            uint value = name.Lid, hash = name.Lid;
            if (name.Name != null)
            {
                var text = Encoding.Unicode.GetBytes(name.Name);
                value = (uint)strings.Length;
                hash = NdbCrypt.Crc(text);
                BinaryPrimitives.WriteInt32LittleEndian(len, text.Length);
                strings.Write(len);
                strings.Write(text);
                while (strings.Length % 4 != 0) strings.WriteByte(0);
            }
            BinaryPrimitives.WriteUInt16LittleEndian(e[4..], (ushort)(g << 1 | (name.Name != null ? 1 : 0)));
            BinaryPrimitives.WriteUInt16LittleEndian(e[6..], (ushort)(id - 0x8000));
            BinaryPrimitives.WriteUInt32LittleEndian(e, value);
            entries.Write(e);
            BinaryPrimitives.WriteUInt32LittleEndian(e, hash);
            int bucket = (int)((hash ^ BinaryPrimitives.ReadUInt16LittleEndian(e[4..])) % 251);
            if (!buckets.TryGetValue(bucket, out var b)) buckets[bucket] = b = new();
            b.Write(e);
        }
        var bag = new PropBag();
        bag.Set(1, 251);
        bag.Set(2, guids.SelectMany(g => g.ToByteArray()).ToArray());
        bag.Set(3, entries.ToArray());
        bag.Set(4, strings.ToArray());
        foreach (var (i, b) in buckets) bag.Set(0x1000 + i, b.ToArray());
        WriteNode(Nid.NameMap, bag);
    }

    public void Dispose()
    {
        _ndb.Dispose();
    }
}
