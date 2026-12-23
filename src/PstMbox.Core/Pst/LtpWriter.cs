using System.Buffers.Binary;
using PstMbox.Mapi;

namespace PstMbox.Pst;

/// <summary>Builds the pages of a Heap-on-Node.</summary>
internal sealed class HeapBuilder(byte clientSig)
{
    public const int MaxItem = 3580;

    sealed class Page
    {
        public readonly byte[] Data = new byte[NdbWriter.MaxBlock];
        public readonly List<ushort> Offsets = [];
        public int End;
    }

    readonly List<Page> _pages = [];

    static int HeaderSize(int page) => page == 0 ? 12 : page % 128 == 8 ? 66 : 2;

    static int Free(Page p) => NdbWriter.MaxBlock - ((p.End + 1) & ~1) - (4 + (p.Offsets.Count + 1) * 2);

    public uint Add(ReadOnlySpan<byte> data)
    {
        if (data.Length == 0) return 0;
        if (data.Length > MaxItem) throw new ArgumentException("heap item too large");
        if (_pages.Count == 0 || Free(_pages[^1]) < data.Length + 3 || _pages[^1].Offsets.Count >= 2000)
        {
            if (_pages.Count > ushort.MaxValue) throw new PstException("Pasta com itens demais para uma única tabela PST.");
            _pages.Add(new Page { End = HeaderSize(_pages.Count) });
        }
        var p = _pages[^1];
        p.Offsets.Add((ushort)p.End);
        data.CopyTo(p.Data.AsSpan(p.End));
        p.End += data.Length;
        return (uint)(p.Offsets.Count << 5 | (_pages.Count - 1) << 16);
    }

    /// <summary>Overwrites all or part of an item added earlier.</summary>
    public void Replace(uint hid, ReadOnlySpan<byte> data, int offset = 0)
    {
        var p = _pages[(int)(hid >> 16)];
        data.CopyTo(p.Data.AsSpan(p.Offsets[(int)(hid >> 5 & 0x7FF) - 1] + offset));
    }

    /// <summary>Adds a sorted B-tree and returns the item of its root and the number of index levels.</summary>
    public (uint Root, byte Levels) AddTree(List<byte[]> records, int keySize, List<uint>? leafIds = null)
    {
        if (records.Count == 0) return (0, 0);
        byte levels = 0;
        var level = Leaves(records);
        leafIds?.AddRange(level.Select(l => l.Hid));
        while (level.Count > 1)
        {
            levels++;
            level = Leaves(level.ConvertAll(l =>
            {
                var r = new byte[keySize + 4];
                l.Key.AsSpan(0, keySize).CopyTo(r);
                BinaryPrimitives.WriteUInt32LittleEndian(r.AsSpan(keySize), l.Hid);
                return r;
            }));
        }
        return (level[0].Hid, levels);

        List<(byte[] Key, uint Hid)> Leaves(List<byte[]> items)
        {
            var result = new List<(byte[], uint)>();
            int size = items[0].Length;
            foreach (var chunk in items.Chunk(MaxItem / size))
            {
                var data = new byte[chunk.Length * size];
                for (int i = 0; i < chunk.Length; i++) chunk[i].CopyTo(data, i * size);
                result.Add((chunk[0], Add(data)));
            }
            return result;
        }
    }

    static int FillLevel(int free) => free switch
    {
        >= 3584 => 0, >= 2560 => 1, >= 2048 => 2, >= 1792 => 3, >= 1536 => 4, >= 1280 => 5, >= 1024 => 6, >= 768 => 7,
        >= 512 => 8, >= 256 => 9, >= 128 => 10, >= 64 => 11, >= 32 => 12, >= 16 => 13, >= 8 => 14, _ => 15
    };

    public List<byte[]> Build(uint userRoot)
    {
        var result = new List<byte[]>(_pages.Count);
        for (int i = 0; i < _pages.Count; i++)
        {
            var p = _pages[i];
            int map = (p.End + 1) & ~1;
            var d = p.Data;
            BinaryPrimitives.WriteUInt16LittleEndian(d, (ushort)map);
            if (i == 0)
            {
                d[2] = 0xEC;
                d[3] = clientSig;
                BinaryPrimitives.WriteUInt32LittleEndian(d.AsSpan(4), userRoot);
                Fill(d.AsSpan(8, 4), 0);
            }
            else if (HeaderSize(i) == 66) Fill(d.AsSpan(2, 64), i);
            BinaryPrimitives.WriteUInt16LittleEndian(d.AsSpan(map), (ushort)p.Offsets.Count);
            for (int k = 0; k < p.Offsets.Count; k++) BinaryPrimitives.WriteUInt16LittleEndian(d.AsSpan(map + 4 + k * 2), p.Offsets[k]);
            int end = map + 4 + p.Offsets.Count * 2;
            BinaryPrimitives.WriteUInt16LittleEndian(d.AsSpan(end), (ushort)p.End);
            // Blocks of a data tree must be full, except the last one.
            result.Add(i == _pages.Count - 1 ? d[..(end + 2)] : d);
        }
        return result;

        void Fill(Span<byte> target, int first)
        {
            for (int k = 0; k < target.Length * 2 && first + k < _pages.Count; k++)
                target[k / 2] |= (byte)(FillLevel(Free(_pages[first + k])) << (k % 2 * 4));
        }
    }
}

/// <summary>Serializes property contexts and tables through a <see cref="NdbWriter"/>.</summary>
internal sealed class LtpWriter(NdbWriter ndb, Func<PropName, ushort> nameId)
{
    /// <summary>Gives out subnode ids for values that do not fit in the heap.</summary>
    public sealed class SubNodes
    {
        uint _next = 0x401;
        public List<NodeRef> List { get; } = [];
        public uint Add(ulong data, ulong sub = 0, int type = Nid.TypeLtp)
        {
            uint nid = _next++ << 5 | (uint)type;
            List.Add(new(nid, data, sub, 0));
            return nid;
        }
    }

    uint Store(HeapBuilder heap, SubNodes subs, byte[] data) =>
        data.Length <= HeapBuilder.MaxItem ? heap.Add(data) : subs.Add(ndb.WriteData(data));

    /// <summary>Writes a property context; <paramref name="refs"/> are values already stored in subnodes.</summary>
    /// <param name="messageStart">For a message, the value of <see cref="NdbWriter.DataWritten"/> before anything of it was
    /// written. PidTagMessageSize must be the exact number of data bytes, this context included.</param>
    public ulong WriteProps(PropBag bag, SubNodes subs, IEnumerable<(ushort Id, ushort Type, uint Nid, uint ObjectSize)>? refs = null, long? messageStart = null)
    {
        var heap = new HeapBuilder(0xBC);
        uint header = heap.Add(new byte[8]);
        var records = new SortedDictionary<ushort, byte[]>();
        foreach (var (key, value) in bag.Items)
        {
            ushort id = key.Name != null ? nameId(key.Name) : key.Id;
            var raw = new byte[4];
            int size = PT.FixedSize(value.Type);
            if (size is > 0 and <= 4) value.Data.AsSpan(0, Math.Min(4, value.Data.Length)).CopyTo(raw);
            else BinaryPrimitives.WriteUInt32LittleEndian(raw, Store(heap, subs, value.Data));
            records[id] = Record(id, value.Type, raw);
        }
        foreach (var r in refs ?? [])
        {
            var raw = new byte[4];
            uint v = r.Nid;
            if (r.Type == PT.Object)
            {
                var o = new byte[8];
                BinaryPrimitives.WriteUInt32LittleEndian(o, r.Nid);
                BinaryPrimitives.WriteUInt32LittleEndian(o.AsSpan(4), r.ObjectSize);
                v = heap.Add(o);
            }
            BinaryPrimitives.WriteUInt32LittleEndian(raw, v);
            records[r.Id] = Record(r.Id, r.Type, raw);
        }
        var leaves = new List<uint>();
        var (root, levels) = heap.AddTree([.. records.Values], 2, leaves);
        heap.Replace(header, TreeHeader(2, 6, levels, root));
        if (messageStart is { } start)
        {
            int size = (int)Math.Min(int.MaxValue, ndb.DataWritten - start + heap.Build(header).Sum(b => (long)b.Length));
            bag.Set(P.MessageSize, size);
            var raw = new byte[4];
            BinaryPrimitives.WriteInt32LittleEndian(raw, size);
            int at = records.Keys.TakeWhile(k => k != P.MessageSize).Count(), perLeaf = HeapBuilder.MaxItem / 8;
            heap.Replace(leaves[at / perLeaf], raw, at % perLeaf * 8 + 4);
        }
        return ndb.WriteBlocks(heap.Build(header));
    }

    static byte[] Record(ushort id, ushort type, byte[] raw)
    {
        var r = new byte[8];
        BinaryPrimitives.WriteUInt16LittleEndian(r, id);
        BinaryPrimitives.WriteUInt16LittleEndian(r.AsSpan(2), type);
        raw.CopyTo(r, 4);
        return r;
    }

    public static byte[] TreeHeader(byte key, byte entry, byte levels, uint root)
    {
        var h = new byte[] { 0xB5, key, entry, levels, 0, 0, 0, 0 };
        BinaryPrimitives.WriteUInt32LittleEndian(h.AsSpan(4), root);
        return h;
    }

    public TableBuilder NewTable(IEnumerable<(ushort Id, ushort Type)> columns) => new(this, columns);

    /// <summary>Accumulates the rows of a table context.</summary>
    internal sealed class TableBuilder
    {
        readonly record struct Column(ushort Id, ushort Type, int Offset, int Size, int Bit);

        readonly LtpWriter _ltp;
        readonly List<Column> _cols = [];
        readonly HeapBuilder _heap = new(0x7C);
        readonly SubNodes _subs = new();
        readonly List<byte[]> _blocks = [];
        readonly List<(uint Id, uint Index)> _index = [];
        readonly uint _infoHid, _treeHid;
        readonly int _end4, _end2, _end1, _rowSize;
        int _inBlock;
        uint _version = 1;

        public TableBuilder(LtpWriter ltp, IEnumerable<(ushort Id, ushort Type)> columns)
        {
            _ltp = ltp;
            var all = columns.Append(((ushort)P.LtpRowId, PT.Long)).Append(((ushort)P.LtpRowVer, PT.Long)).Distinct()
                .OrderBy(c => (uint)c.Item1 << 16 | c.Item2).ToList();
            static int Width(ushort type) => type == PT.Boolean ? 1 : PT.FixedSize(type) is > 0 and <= 8 and var s ? s : 4;
            var offsets = new Dictionary<(ushort, ushort), int> { [(P.LtpRowId, PT.Long)] = 0, [(P.LtpRowVer, PT.Long)] = 4 };
            int at = 8;
            foreach (int w in (int[])[8, 4, 2, 1])
            {
                foreach (var c in all)
                    if (Width(c.Item2) == w && offsets.TryAdd(c, at)) at += w;
                if (w == 4) _end4 = at;
                else if (w == 2) _end2 = at;
                else if (w == 1) _end1 = at;
            }
            _rowSize = _end1 + (all.Count + 7) / 8;
            int bit = 2;
            foreach (var c in all)
                _cols.Add(new(c.Item1, c.Item2, offsets[c], Width(c.Item2), c.Item1 == P.LtpRowId ? 0 : c.Item1 == P.LtpRowVer ? 1 : bit++));
            _infoHid = _heap.Add(new byte[22 + _cols.Count * 8]);
            _treeHid = _heap.Add(new byte[8]);
        }

        public int Count => _index.Count;

        public void AddRow(uint rowId, PropBag bag)
        {
            int perBlock = NdbWriter.MaxBlock / _rowSize;
            if (_blocks.Count == 0 || _inBlock == perBlock) { _blocks.Add(new byte[NdbWriter.MaxBlock]); _inBlock = 0; }
            var row = _blocks[^1].AsSpan(_inBlock++ * _rowSize, _rowSize);
            foreach (var c in _cols)
            {
                if (c.Bit == 0) BinaryPrimitives.WriteUInt32LittleEndian(row, rowId);
                else if (c.Bit == 1) BinaryPrimitives.WriteUInt32LittleEndian(row[4..], _version++);
                else
                {
                    if (!bag.Items.TryGetValue(c.Id, out var v) || v.Type != c.Type) continue;
                    var cell = row.Slice(c.Offset, c.Size);
                    if (PT.FixedSize(c.Type) is > 0 and <= 8) v.Data.AsSpan(0, Math.Min(c.Size, v.Data.Length)).CopyTo(cell);
                    else BinaryPrimitives.WriteUInt32LittleEndian(cell, _ltp.Store(_heap, _subs, v.Data));
                }
                row[_end1 + c.Bit / 8] |= (byte)(0x80 >> (c.Bit % 8));
            }
            _index.Add((rowId, (uint)_index.Count));
        }

        public (ulong Data, ulong Sub) Write()
        {
            _index.Sort((a, b) => a.Id.CompareTo(b.Id));
            var (root, levels) = _heap.AddTree(_index.ConvertAll(r =>
            {
                var b = new byte[8];
                BinaryPrimitives.WriteUInt32LittleEndian(b, r.Id);
                BinaryPrimitives.WriteUInt32LittleEndian(b.AsSpan(4), r.Index);
                return b;
            }), 4);
            _heap.Replace(_treeHid, TreeHeader(4, 4, levels, root));

            uint rows = 0;
            if (_blocks.Count > 0)
            {
                _blocks[^1] = _blocks[^1][..(_inBlock * _rowSize)];
                rows = _blocks.Count == 1 && _blocks[0].Length <= HeapBuilder.MaxItem ? _heap.Add(_blocks[0]) : _subs.Add(_ltp.Ndb.WriteBlocks(_blocks));
            }
            var info = new byte[22 + _cols.Count * 8];
            info[0] = 0x7C;
            info[1] = (byte)_cols.Count;
            BinaryPrimitives.WriteUInt16LittleEndian(info.AsSpan(2), (ushort)_end4);
            BinaryPrimitives.WriteUInt16LittleEndian(info.AsSpan(4), (ushort)_end2);
            BinaryPrimitives.WriteUInt16LittleEndian(info.AsSpan(6), (ushort)_end1);
            BinaryPrimitives.WriteUInt16LittleEndian(info.AsSpan(8), (ushort)_rowSize);
            BinaryPrimitives.WriteUInt32LittleEndian(info.AsSpan(10), _treeHid);
            BinaryPrimitives.WriteUInt32LittleEndian(info.AsSpan(14), rows);
            for (int i = 0; i < _cols.Count; i++)
            {
                var c = info.AsSpan(22 + i * 8);
                BinaryPrimitives.WriteUInt16LittleEndian(c, _cols[i].Type);
                BinaryPrimitives.WriteUInt16LittleEndian(c[2..], _cols[i].Id);
                BinaryPrimitives.WriteUInt16LittleEndian(c[4..], (ushort)_cols[i].Offset);
                c[6] = (byte)_cols[i].Size;
                c[7] = (byte)_cols[i].Bit;
            }
            _heap.Replace(_infoHid, info);
            return (_ltp.Ndb.WriteBlocks(_heap.Build(_infoHid)), _ltp.Ndb.WriteSubNodes(_subs.List));
        }
    }

    NdbWriter Ndb => ndb;
}
