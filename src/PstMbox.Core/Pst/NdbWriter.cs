using System.Buffers.Binary;

namespace PstMbox.Pst;

/// <summary>
/// Writes the node/block layer of a Unicode PST strictly front to back. Space is handed out in 253,952-byte
/// regions, each starting with its allocation map, so every region is complete when it reaches the disk.
/// </summary>
internal sealed class NdbWriter : IDisposable
{
    const int RegionSize = 496 * 8 * 64, FirstRegion = 0x4400, PageSize = 512;
    public const int MaxBlock = 8176;
    const int MaxXEntries = (MaxBlock - 8) / 8, MaxSlEntries = (MaxBlock - 8) / 24, MaxSiEntries = (MaxBlock - 8) / 16;

    readonly FileStream _file;
    readonly byte[] _region = new byte[RegionSize];
    readonly byte[] _used = new byte[496];
    readonly List<(ulong Bid, long Ib, ushort Size)> _blocks = [];
    readonly List<NodeRef> _nodes = [];
    readonly List<ushort> _freeSlots = [];
    int _index = -1, _pos;
    ulong _nextBid = 4, _nextPage = 1;

    public NdbWriter(string path)
    {
        _file = new FileStream(path, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None, 1 << 16);
        _file.SetLength(FirstRegion);
        _file.Position = FirstRegion;
        NextRegion();
    }

    public long Length => FirstRegion + (long)(_index + 1) * RegionSize;

    static void W16(Span<byte> b, int o, int v) => BinaryPrimitives.WriteUInt16LittleEndian(b[o..], (ushort)v);
    static void W32(Span<byte> b, int o, uint v) => BinaryPrimitives.WriteUInt32LittleEndian(b[o..], v);
    static void W64(Span<byte> b, int o, ulong v) => BinaryPrimitives.WriteUInt64LittleEndian(b[o..], v);

    long RegionStart => FirstRegion + (long)_index * RegionSize;

    static void Trailer(Span<byte> page, byte type, long ib, ulong bid, bool sign)
    {
        page[496] = page[497] = type;
        W16(page, 498, sign ? NdbCrypt.Signature((ulong)ib, bid) : 0);
        W32(page, 500, NdbCrypt.Crc(page[..496]));
        W64(page, 504, bid);
    }

    void NextRegion()
    {
        if (_index >= 0) FlushRegion();
        _index++;
        Array.Clear(_region);
        Array.Clear(_used);
        _pos = 0;
        Mark(0, PageSize); // the allocation map itself, filled in by FlushRegion
        _pos = PageSize;
        if (_index % 8 == 0) MapPage(0x83);
        if (_index >= 128 && (_index - 128) % 496 == 0) MapPage(0x82);
        if (_index >= 8192 && (_index - 8192) % (496 * 64) == 0) MapPage(0x85);
    }

    void MapPage(byte type)
    {
        var p = _region.AsSpan(_pos, PageSize);
        p[..496].Fill(0xFF);
        long ib = RegionStart + _pos;
        Trailer(p, type, ib, (ulong)ib, false);
        Mark(_pos, PageSize);
        _pos += PageSize;
    }

    void Mark(int at, int size)
    {
        for (int s = at / 64; s < (at + size) / 64; s++) _used[s / 8] |= (byte)(0x80 >> (s % 8));
    }

    void FlushRegion()
    {
        var p = _region.AsSpan(0, PageSize);
        _used.CopyTo(p);
        Trailer(p, 0x84, RegionStart, (ulong)RegionStart, false);
        int used = 0;
        foreach (var b in _used) used += System.Numerics.BitOperations.PopCount(b);
        _freeSlots.Add((ushort)(496 * 8 - used));
        _file.Write(_region);
    }

    (long Ib, Memory<byte> Space) Allocate(int size, int align)
    {
        int at = (_pos + align - 1) / align * align;
        if (at + size > RegionSize) { NextRegion(); at = _pos; }
        Mark(at, size);
        _pos = at + size;
        return (RegionStart + at, _region.AsMemory(at, size));
    }

    /// <summary>Bytes of data stored so far, without padding, trailers or internal blocks.</summary>
    public long DataWritten { get; private set; }

    public ulong WriteBlock(ReadOnlySpan<byte> data, bool isInternal = false)
    {
        if (data.Length > MaxBlock) throw new ArgumentException("block too large");
        ulong bid = _nextBid | (isInternal ? 2u : 0u);
        _nextBid += 4;
        var (ib, mem) = Allocate((data.Length + 16 + 63) / 64 * 64, 64);
        var s = mem.Span;
        data.CopyTo(s);
        if (!isInternal) NdbCrypt.Encode(s[..data.Length]);
        var t = s[^16..];
        W16(t, 0, data.Length);
        W16(t, 2, NdbCrypt.Signature((ulong)ib, bid));
        W32(t, 4, NdbCrypt.Crc(s[..data.Length]));
        W64(t, 8, bid);
        _blocks.Add((bid, ib, (ushort)data.Length));
        if (!isInternal) DataWritten += data.Length;
        return bid;
    }

    /// <summary>Stores data of any length, splitting it into a data tree when needed. Returns 0 for empty data.</summary>
    public (ulong Bid, long Length) WriteData(Stream source)
    {
        var bids = new List<ulong>();
        var buffer = new byte[MaxBlock];
        long total = 0;
        while (true)
        {
            int n = source.ReadAtLeast(buffer, MaxBlock, false);
            if (n > 0) { bids.Add(WriteBlock(buffer.AsSpan(0, n))); total += n; }
            if (n < MaxBlock) break;
            if (total > int.MaxValue) throw new PstException("Anexo maior que 2 GB não é suportado pelo formato PST.");
        }
        return (DataTree(bids, total), total);
    }

    public ulong WriteData(ReadOnlyMemory<byte> data)
    {
        var bids = new List<ulong>();
        for (int o = 0; o < data.Length; o += MaxBlock) bids.Add(WriteBlock(data.Span.Slice(o, Math.Min(MaxBlock, data.Length - o))));
        return DataTree(bids, data.Length);
    }

    /// <summary>Writes blocks whose boundaries matter (heaps and table rows). All but the last must be full.</summary>
    public ulong WriteBlocks(IReadOnlyList<byte[]> blocks)
    {
        var bids = new List<ulong>(blocks.Count);
        long total = 0;
        foreach (var b in blocks) { bids.Add(WriteBlock(b)); total += b.Length; }
        return DataTree(bids, total);
    }

    ulong DataTree(List<ulong> bids, long total)
    {
        if (bids.Count == 0) return 0;
        if (bids.Count == 1) return bids[0];
        if (bids.Count <= MaxXEntries) return XBlock(1, bids, total);
        var upper = new List<ulong>();
        long left = total;
        foreach (var chunk in bids.Chunk(MaxXEntries))
        {
            long size = Math.Min(left, (long)MaxXEntries * MaxBlock);
            upper.Add(XBlock(1, chunk, size));
            left -= size;
        }
        if (upper.Count > MaxXEntries) throw new PstException("Conteúdo grande demais para o formato PST.");
        return XBlock(2, upper, total);
    }

    ulong XBlock(byte level, IReadOnlyList<ulong> bids, long total)
    {
        var b = new byte[8 + bids.Count * 8];
        b[0] = 1;
        b[1] = level;
        W16(b, 2, bids.Count);
        W32(b, 4, (uint)total);
        for (int i = 0; i < bids.Count; i++) W64(b, 8 + i * 8, bids[i]);
        return WriteBlock(b, true);
    }

    public ulong WriteSubNodes(List<NodeRef> subs)
    {
        if (subs.Count == 0) return 0;
        subs.Sort((a, b) => a.Nid.CompareTo(b.Nid));
        foreach (var s in subs) Mark(s.Nid);
        var leaves = new List<(uint Nid, ulong Bid)>();
        foreach (var chunk in subs.Chunk(MaxSlEntries))
        {
            var b = new byte[8 + chunk.Length * 24];
            b[0] = 2;
            W16(b, 2, chunk.Length);
            for (int i = 0; i < chunk.Length; i++)
            {
                W64(b, 8 + i * 24, chunk[i].Nid);
                W64(b, 16 + i * 24, chunk[i].DataBid);
                W64(b, 24 + i * 24, chunk[i].SubBid);
            }
            leaves.Add((chunk[0].Nid, WriteBlock(b, true)));
        }
        if (leaves.Count == 1) return leaves[0].Bid;
        if (leaves.Count > MaxSiEntries) throw new PstException("Mensagem com anexos demais para o formato PST.");
        var si = new byte[8 + leaves.Count * 16];
        si[0] = 2;
        si[1] = 1;
        W16(si, 2, leaves.Count);
        for (int i = 0; i < leaves.Count; i++) { W64(si, 8 + i * 16, leaves[i].Nid); W64(si, 16 + i * 16, leaves[i].Bid); }
        return WriteBlock(si, true);
    }

    public void AddNode(NodeRef node)
    {
        Mark(node.Nid);
        _nodes.Add(node);
    }

    // Highest index used by each node type; Outlook allocates new identifiers above these.
    readonly uint[] _highWater = InitialMarks();

    static uint[] InitialMarks()
    {
        var m = new uint[32];
        Array.Fill(m, 0x400u);
        m[Nid.TypeSearchFolder] = 0x4000;
        m[Nid.TypeMessage] = 0x10000;
        m[Nid.TypeAssocMessage] = 0x8000;
        return m;
    }

    void Mark(uint nid) => _highWater[nid & 31] = Math.Max(_highWater[nid & 31], nid >> 5);

    (ulong Bid, long Ib) WriteTree<T>(byte type, IReadOnlyList<T> leaves, int leafSize, Func<T, ulong> key, Action<T, Memory<byte>> put)
    {
        var level = new List<(ulong Key, ulong Bid, long Ib)>();
        int max = 488 / leafSize;
        for (int i = 0; i < leaves.Count; i += max)
        {
            int n = Math.Min(max, leaves.Count - i), start = i;
            level.Add(Page(type, 0, n, leafSize, max, key(leaves[i]), (k, m) => put(leaves[start + k], m)));
        }
        for (byte depth = 1; level.Count > 1; depth++)
        {
            var below = level;
            level = [];
            for (int i = 0; i < below.Count; i += 20)
            {
                int n = Math.Min(20, below.Count - i), start = i;
                level.Add(Page(type, depth, n, 24, 20, below[i].Key, (k, m) =>
                {
                    var c = below[start + k];
                    W64(m.Span, 0, c.Key);
                    W64(m.Span, 8, c.Bid);
                    W64(m.Span, 16, (ulong)c.Ib);
                }));
            }
        }
        return (level[0].Bid, level[0].Ib);
    }

    (ulong Key, ulong Bid, long Ib) Page(byte type, byte level, int count, int entry, int max, ulong key, Action<int, Memory<byte>> put)
    {
        var (ib, mem) = Allocate(PageSize, PageSize);
        for (int i = 0; i < count; i++) put(i, mem.Slice(i * entry, entry));
        var s = mem.Span;
        s[488] = (byte)count;
        s[489] = (byte)max;
        s[490] = (byte)entry;
        s[491] = level;
        ulong bid = _nextPage++;
        Trailer(s, type, ib, bid, true);
        return (key, bid, ib);
    }

    /// <summary>Writes both indexes and the header. The file is invalid until this returns.</summary>
    public void Complete()
    {
        _nodes.Sort((a, b) => a.Nid.CompareTo(b.Nid));
        var nbt = WriteTree<NodeRef>(0x81, _nodes, 32, n => n.Nid, (n, m) =>
        {
            W64(m.Span, 0, n.Nid);
            W64(m.Span, 8, n.DataBid);
            W64(m.Span, 16, n.SubBid);
            W32(m.Span, 24, n.Parent);
        });
        var bbt = WriteTree(0x80, _blocks, 24, b => b.Bid, (b, m) =>
        {
            W64(m.Span, 0, b.Bid);
            W64(m.Span, 8, (ulong)b.Ib);
            W16(m.Span, 16, b.Size);
            W16(m.Span, 18, 2);
        });
        FlushRegion();
        _file.Flush();

        long eof = Length, lastMap = RegionStart;
        var top = new byte[FirstRegion];
        var h = top.AsSpan(0, 564);
        BinaryPrimitives.WriteUInt32BigEndian(h, 0x2142444E);
        h[8] = 0x53; h[9] = 0x4D;
        W16(h, 10, 23);
        W16(h, 12, 19);
        h[14] = h[15] = 1;
        W64(h, 32, _nextPage + 1);
        W32(h, 40, 1);
        for (int i = 0; i < 32; i++) W32(h, 44 + i * 4, _highWater[i]);
        W64(h, 184, (ulong)eof);
        W64(h, 192, (ulong)lastMap);
        W64(h, 200, (ulong)_freeSlots.Sum(f => (long)f * 64));
        W64(h, 216, nbt.Bid);
        W64(h, 224, (ulong)nbt.Ib);
        W64(h, 232, bbt.Bid);
        W64(h, 240, (ulong)bbt.Ib);
        h[248] = 2;
        h[256..512].Fill(0xFF);
        h[512] = 0x80;
        h[513] = 1;
        W64(h, 516, _nextBid);
        W32(h, 4, NdbCrypt.Crc(h.Slice(8, 471)));
        W32(h, 524, NdbCrypt.Crc(h.Slice(8, 516)));

        // Density list: the emptiest maps first, at most 119 entries.
        var d = top.AsSpan(0x4200, PageSize);
        var best = _freeSlots.Select((f, i) => (Free: f, Index: i)).Where(x => x.Free > 0).OrderByDescending(x => x.Free).ThenBy(x => x.Index).Take(119).ToList();
        d[0] = 1;
        d[1] = (byte)best.Count;
        W32(d, 4, (uint)_index);
        for (int i = 0; i < best.Count; i++) W32(d, 8 + i * 4, (uint)best[i].Index | (uint)best[i].Free << 20);
        Trailer(d, 0x86, 0x4200, _nextPage, true);

        _file.Position = 0;
        _file.Write(top);
        _file.Flush(true);
    }

    public void Dispose() => _file.Dispose();
}
