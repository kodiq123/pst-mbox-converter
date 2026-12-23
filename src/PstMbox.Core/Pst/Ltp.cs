using System.Buffers.Binary;
using System.Text;
using PstMbox.Mapi;
using static PstMbox.Pst.NdbFile;

namespace PstMbox.Pst;

/// <summary>Heap-on-Node: small allocations spread over the blocks of one node.</summary>
internal sealed class Heap
{
    readonly NdbFile _ndb;
    readonly List<ulong> _bids;
    readonly byte[]?[] _blocks;
    public byte ClientSig { get; }
    public uint UserRoot { get; }
    public Dictionary<uint, NodeRef> Subs { get; }

    public Heap(NdbFile ndb, NodeRef node, Dictionary<uint, NodeRef>? subs = null)
    {
        _ndb = ndb;
        _bids = ndb.DataBlocks(node.DataBid);
        _blocks = new byte[_bids.Count][];
        Subs = subs ?? ndb.SubNodes(node.SubBid);
        if (_bids.Count == 0) throw new PstException($"Nó 0x{node.Nid:X} vazio.");
        var first = Block(0);
        if (first.Length < 12 || first[2] != 0xEC) throw new PstException($"Nó 0x{node.Nid:X} com cabeçalho inválido.");
        ClientSig = first[3];
        UserRoot = U32(first, 4);
    }

    byte[] Block(int i) => _blocks[i] ??= _ndb.ReadBlock(_bids[i]);

    public ReadOnlySpan<byte> Item(uint hid)
    {
        if (hid == 0) return default;
        int index, block;
        if (_ndb.Format == PstFormat.Unicode4K) { index = (int)(hid >> 5) & 0x3FFF; block = (int)(hid >> 19); }
        else { index = (int)(hid >> 5) & 0x7FF; block = (int)(hid >> 16); }
        if (block >= _bids.Count) throw new PstException("Referência de heap inválida.");
        var b = Block(block);
        int map = U16(b, 0);
        if (map + 4 > b.Length || index < 1 || index > U16(b, map) || map + 4 + index * 2 + 2 > b.Length) throw new PstException("Referência de heap inválida.");
        int start = U16(b, map + 2 + index * 2), end = U16(b, map + 4 + index * 2);
        if (end < start || end > b.Length) throw new PstException("Alocação de heap inválida.");
        return b.AsSpan(start, end - start);
    }

    /// <summary>Value stored either in the heap or in a subnode.</summary>
    public byte[] Value(uint hnid)
    {
        if (hnid == 0) return [];
        if ((hnid & 0x1F) == 0) return Item(hnid).ToArray();
        if (!Subs.TryGetValue(hnid, out var n)) throw new PstException($"Subnó 0x{hnid:X} ausente.");
        return _ndb.ReadData(n.DataBid);
    }

    public IEnumerable<byte[]> Records(uint headerHid)
    {
        var h = Item(headerHid).ToArray();
        if (h.Length < 8 || h[0] != 0xB5) throw new PstException("Índice de propriedades inválido.");
        return Walk(U32(h, 4), h[3], h[1], h[1] + h[2]);
    }

    IEnumerable<byte[]> Walk(uint hid, int level, int keySize, int recordSize)
    {
        if (hid == 0) yield break;
        var data = Item(hid).ToArray();
        int size = level > 0 ? keySize + 4 : recordSize;
        for (int o = 0; o + size <= data.Length; o += size)
        {
            if (level == 0) yield return data[o..(o + size)];
            else foreach (var r in Walk(U32(data, o + keySize), level - 1, keySize, recordSize)) yield return r;
        }
    }
}

/// <summary>Turns property contexts and tables into <see cref="PropBag"/>s.</summary>
internal sealed class LtpReader(NdbFile ndb, Func<ushort, PropName?> names, Func<Encoding> ansi)
{
    /// <summary>Reads a property context. Ids listed in <paramref name="lazy"/> are not loaded; their raw HNID is returned instead.</summary>
    public PropBag ReadProps(Heap heap, List<string>? warnings, Dictionary<ushort, (ushort Type, uint Hnid)>? lazy = null)
    {
        if (heap.ClientSig != 0xBC) throw new PstException("O nó não contém propriedades.");
        var bag = new PropBag();
        foreach (var r in heap.Records(heap.UserRoot))
        {
            ushort id = U16(r, 0), type = U16(r, 2);
            uint raw = U32(r, 4);
            if (lazy != null && lazy.ContainsKey(id)) { lazy[id] = (type, raw); continue; }
            try
            {
                int size = PT.FixedSize(type);
                byte[] data = size is > 0 and <= 4 ? r[4..(4 + size)] : heap.Value(raw);
                Add(bag, id, type, data);
            }
            catch (Exception ex) when (PstException.IsDamage(ex))
            {
                warnings?.Add($"Propriedade 0x{id:X4} ilegível: {ex.Message}");
            }
        }
        return bag;
    }

    void Add(PropBag bag, ushort id, ushort type, byte[] data)
    {
        PropKey key = id;
        if (id >= 0x8000)
        {
            var n = names(id);
            if (n == null) return;
            key = n;
        }
        // Files of Outlook 97-2002 store HTML as an 8-bit string, but in the code page of the message (PidTagInternetCodepage).
        if (type == PT.String8 && id == P.Html) { type = PT.Binary; data = data.AsSpan().TrimEnd((byte)0).ToArray(); }
        else if (type == PT.String8) { type = PT.Unicode; data = Encoding.Unicode.GetBytes(ansi().GetString(data).TrimEnd('\0')); }
        else if (type == (PT.String8 | PT.MvFlag))
        {
            type = PT.MvUnicode;
            data = PropBag.JoinMulti(PropBag.SplitMulti(data).ConvertAll(b => Encoding.Unicode.GetBytes(ansi().GetString(b).TrimEnd('\0'))));
        }
        bag.Items[key] = new(type, data);
    }

    /// <summary>Reads every row of a table context, keyed by row id.</summary>
    public List<(uint RowId, PropBag Props)> ReadTable(NodeRef node)
    {
        var heap = new Heap(ndb, node);
        if (heap.ClientSig != 0x7C) throw new PstException("O nó não contém uma tabela.");
        var info = heap.Item(heap.UserRoot).ToArray();
        int cols = info[1], bitmapAt = U16(info, 6), rowSize = U16(info, 8);
        uint rowsRef = U32(info, 14);
        var rows = new List<(uint, PropBag)>();
        if (rowsRef == 0 || rowSize == 0) return rows;

        List<byte[]> blocks;
        if ((rowsRef & 0x1F) == 0) blocks = [heap.Item(rowsRef).ToArray()];
        else if (heap.Subs.TryGetValue(rowsRef, out var sub)) blocks = ndb.DataBlocks(sub.DataBid).ConvertAll(ndb.ReadBlock);
        else throw new PstException("Linhas da tabela ausentes.");
        int perBlock = ndb.BlockPayload / rowSize;

        foreach (var rec in heap.Records(U32(info, 10)))
        {
            int index = rec.Length >= 8 ? (int)U32(rec, 4) : U16(rec, 4);
            int b = index / perBlock, o = index % perBlock * rowSize;
            if (b >= blocks.Count || o + rowSize > blocks[b].Length) continue;
            var row = blocks[b];
            var bag = new PropBag();
            for (int c = 0; c < cols; c++)
            {
                int d = 22 + c * 8;
                ushort type = U16(info, d), id = U16(info, d + 2);
                int at = U16(info, d + 4), size = info[d + 6], bit = info[d + 7];
                if ((row[o + bitmapAt + bit / 8] & (0x80 >> (bit % 8))) == 0) continue;
                try
                {
                    var cell = row[(o + at)..(o + at + size)];
                    int f = PT.FixedSize(type);
                    if (type == PT.Boolean) cell = [cell[0], 0];
                    Add(bag, id, type, f is > 0 and <= 8 ? cell : heap.Value(U32(cell, 0)));
                }
                catch (Exception ex) when (PstException.IsDamage(ex)) { /* one bad cell must not drop the row */ }
            }
            rows.Add((U32(rec, 0), bag));
        }
        return rows;
    }

    /// <summary>Only the row ids of a table; cheap even for very large folders.</summary>
    public List<uint> RowIds(NodeRef node)
    {
        var heap = new Heap(ndb, node);
        if (heap.ClientSig != 0x7C) throw new PstException("O nó não contém uma tabela.");
        return [.. heap.Records(U32(heap.Item(heap.UserRoot), 10)).Select(r => U32(r, 0))];
    }
}

/// <summary>Named property map (NID 0x61).</summary>
internal sealed class NameMap
{
    readonly Dictionary<ushort, PropName> _byId = [];

    public PropName? Find(ushort id) => _byId.GetValueOrDefault(id);

    public static NameMap Load(NdbFile ndb)
    {
        var map = new NameMap();
        if (!ndb.Nodes.TryGetValue(Nid.NameMap, out var node)) return map;
        var bag = new LtpReader(ndb, _ => null, () => Encoding.Latin1).ReadProps(new Heap(ndb, node), ndb.Warnings);
        byte[] guids = bag.GetBinary(2) ?? [], entries = bag.GetBinary(3) ?? [], strings = bag.GetBinary(4) ?? [];
        for (int o = 0; o + 8 <= entries.Length; o += 8)
        {
            uint value = U32(entries, o);
            int w = U16(entries, o + 4), g = w >> 1;
            ushort id = (ushort)(0x8000 + U16(entries, o + 6));
            Guid set = g switch
            {
                0 => Guid.Empty,
                1 => PropSets.Mapi,
                2 => PropSets.PublicStrings,
                _ => (g - 3) * 16 + 16 <= guids.Length ? new Guid(guids.AsSpan((g - 3) * 16, 16)) : Guid.Empty
            };
            if ((w & 1) == 0) map._byId[id] = new(set, value, null);
            else if (value + 4 <= strings.Length)
            {
                int len = (int)Math.Min(U32(strings, (int)value), strings.Length - value - 4);
                map._byId[id] = new(set, 0, Encoding.Unicode.GetString(strings, (int)value + 4, len));
            }
        }
        return map;
    }
}
