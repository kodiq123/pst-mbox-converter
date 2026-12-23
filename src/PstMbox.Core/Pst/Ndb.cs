using System.Buffers.Binary;
using System.IO.Compression;
using Microsoft.Win32.SafeHandles;

namespace PstMbox.Pst;

public enum PstFormat { Ansi, Unicode, Unicode4K }

/// <summary>The file is not a readable PST/OST or a structure inside it is damaged.</summary>
public sealed class PstException(string message, Exception? inner = null) : Exception(message, inner)
{
    /// <summary>Errors that a corrupt structure can cause while being parsed; anything else is a bug and must surface.</summary>
    internal static bool IsDamage(Exception e) => e is PstException or IndexOutOfRangeException or ArgumentException or OverflowException;
}

internal readonly record struct NodeRef(uint Nid, ulong DataBid, ulong SubBid, uint Parent);
internal readonly record struct BlockRef(ulong Bid, long Offset, int Stored, int Size);

internal static class Nid
{
    public const uint MessageStore = 0x21, NameMap = 0x61, RootFolder = 0x122;
    public const uint AttachmentTable = 0x671, RecipientTable = 0x692;
    public const int TypeFolder = 2, TypeSearchFolder = 3, TypeMessage = 4, TypeAttachment = 5, TypeAssocMessage = 8,
        TypeHierarchy = 0xD, TypeContents = 0xE, TypeAssocContents = 0xF, TypeLtp = 0x1F;
    /// <summary>Undocumented: Outlook only opens an OLE object whose storage sits in a node of this type.</summary>
    public const int TypeStorage = 9;
    public static int Type(uint nid) => (int)(nid & 0x1F);
    public static uint WithType(uint nid, int type) => (nid & ~0x1Fu) | (uint)type;
}

internal static class NdbCrypt
{
    static readonly uint[][] CrcTables = BuildCrc();

    static uint[][] BuildCrc()
    {
        var t = new uint[8][];
        t[0] = new uint[256];
        for (uint i = 0; i < 256; i++)
        {
            uint c = i;
            for (int k = 0; k < 8; k++) c = (c & 1) != 0 ? 0xEDB88320 ^ (c >> 1) : c >> 1;
            t[0][i] = c;
        }
        for (int k = 1; k < 8; k++) t[k] = Array.ConvertAll(t[k - 1], c => t[0][(byte)c] ^ (c >> 8));
        return t;
    }

    /// <summary>CRC-32 as used by PST: zero seed and no final inversion. Takes eight bytes at a time.</summary>
    public static uint Crc(ReadOnlySpan<byte> data)
    {
        uint[] t0 = CrcTables[0], t1 = CrcTables[1], t2 = CrcTables[2], t3 = CrcTables[3], t4 = CrcTables[4], t5 = CrcTables[5], t6 = CrcTables[6], t7 = CrcTables[7];
        uint c = 0;
        for (; data.Length >= 8; data = data[8..])
        {
            uint a = BinaryPrimitives.ReadUInt32LittleEndian(data) ^ c, b = BinaryPrimitives.ReadUInt32LittleEndian(data[4..]);
            c = t7[(byte)a] ^ t6[(byte)(a >> 8)] ^ t5[(byte)(a >> 16)] ^ t4[a >> 24] ^ t3[(byte)b] ^ t2[(byte)(b >> 8)] ^ t1[(byte)(b >> 16)] ^ t0[b >> 24];
        }
        foreach (var x in data) c = t0[(byte)(c ^ x)] ^ (c >> 8);
        return c;
    }

    public static ushort Signature(ulong ib, ulong bid)
    {
        uint x = (uint)(ib ^ bid);
        return (ushort)((x >> 16) ^ (x & 0xFFFF));
    }

    public static void Encode(Span<byte> data)
    {
        for (int i = 0; i < data.Length; i++) data[i] = CryptTables.R[data[i]];
    }

    public static void Decode(Span<byte> data, int method, ulong bid)
    {
        if (method == 1)
        {
            for (int i = 0; i < data.Length; i++) data[i] = CryptTables.I[data[i]];
        }
        else if (method == 2)
        {
            uint key = (uint)bid;
            ushort w = (ushort)(key ^ (key >> 16));
            for (int i = 0; i < data.Length; i++, w++)
            {
                byte lo = (byte)w, hi = (byte)(w >> 8);
                byte b = CryptTables.R[(byte)(data[i] + lo)];
                b = CryptTables.S[(byte)(b + hi)];
                data[i] = (byte)(CryptTables.I[(byte)(b - hi)] - lo);
            }
        }
    }
}

/// <summary>Node Database layer: resolves nodes and blocks of ANSI, Unicode and 4K-page (OST 2013+) files.</summary>
internal sealed class NdbFile : IDisposable
{
    readonly SafeFileHandle _file;
    readonly Dictionary<long, byte[]> _pages = [];
    readonly Lock _gate = new();
    readonly long _bbtRoot;
    readonly int _crypt;

    public PstFormat Format { get; }
    public long FileLength { get; }
    public Dictionary<uint, NodeRef> Nodes { get; } = [];
    public List<string> Warnings { get; } = [];

    int PageSize => Format == PstFormat.Unicode4K ? 4096 : 512;
    int EntryArea => Format switch { PstFormat.Unicode4K => 4056, PstFormat.Unicode => 488, _ => 496 };
    bool Wide => Format != PstFormat.Ansi;
    public int BlockPayload => Format switch { PstFormat.Unicode4K => 65512, PstFormat.Unicode => 8176, _ => 8180 };

    public NdbFile(string path)
    {
        try
        {
            _file = File.OpenHandle(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, FileOptions.RandomAccess);
        }
        catch (IOException ex) when ((ex.HResult & 0xFFFF) is 32 or 33)
        {
            throw new PstException("O arquivo está em uso por outro programa. Feche o Outlook e tente novamente.", ex);
        }
        try
        {
            FileLength = RandomAccess.GetLength(_file);
            var h = new byte[564];
            if (FileLength < h.Length || RandomAccess.Read(_file, h, 0) < h.Length || BinaryPrimitives.ReadUInt32BigEndian(h) != 0x2142444E)
                throw new PstException("O arquivo não é um PST/OST válido (assinatura ausente).");
            int ver = U16(h, 10);
            Format = ver switch
            {
                14 or 15 => PstFormat.Ansi,
                36 or 37 => PstFormat.Unicode4K,
                >= 21 => PstFormat.Unicode,
                _ => throw new PstException($"Versão de PST/OST não suportada ({ver}).")
            };
            _crypt = Wide ? h[513] : h[461];
            if (_crypt == 0x10)
                throw new PstException("O arquivo está protegido pelo Windows Information Protection e não pode ser lido fora da organização de origem.");
            if (_crypt > 2) throw new PstException($"Codificação de PST desconhecida ({_crypt}).");
            long nbt = Wide ? (long)U64(h, 224) : U32(h, 188);
            _bbtRoot = Wide ? (long)U64(h, 240) : U32(h, 196);
            LoadNodes(nbt, 0);
            _pages.Clear();
            if (Nodes.Count == 0) throw new PstException("O índice do arquivo está vazio ou danificado. Execute o SCANPST e tente novamente.");
        }
        catch { _file.Dispose(); throw; }
    }

    public static ushort U16(ReadOnlySpan<byte> b, int o) => BinaryPrimitives.ReadUInt16LittleEndian(b[o..]);
    public static uint U32(ReadOnlySpan<byte> b, int o) => BinaryPrimitives.ReadUInt32LittleEndian(b[o..]);
    public static ulong U64(ReadOnlySpan<byte> b, int o) => BinaryPrimitives.ReadUInt64LittleEndian(b[o..]);

    ulong Word(ReadOnlySpan<byte> b, int o) => Wide ? U64(b, o) : U32(b, o);

    byte[] ReadPage(long offset)
    {
        lock (_gate)
        {
            if (_pages.TryGetValue(offset, out var hit)) return hit;
        }
        var p = new byte[PageSize];
        if (offset <= 0 || offset + PageSize > FileLength) throw new PstException($"Página fora do arquivo (posição {offset}).");
        ReadExact(p, offset);
        int trailer = Format switch { PstFormat.Unicode4K => 4072, PstFormat.Unicode => 496, _ => 500 };
        if (p[trailer] is not (0x80 or 0x81) || p[trailer] != p[trailer + 1]) throw new PstException($"Página de índice danificada (posição {offset}).");
        lock (_gate)
        {
            if (_pages.Count > 8192) _pages.Clear();
            _pages[offset] = p;
        }
        return p;
    }

    // An item is many small blocks that usually sit close together: windows save most of the trips to the disk.
    const int WindowBits = 16, WindowSize = 1 << WindowBits;
    readonly (long Index, byte[]? Data)[] _windows = new (long, byte[]?)[32];
    readonly Lock _windowGate = new();

    void ReadExact(Span<byte> buffer, long offset)
    {
        if (offset < 0 || offset > FileLength - buffer.Length) throw new PstException("Fim de arquivo inesperado: o PST/OST está truncado ou danificado.");
        lock (_windowGate)
        {
            while (buffer.Length > 0 && Window(offset >> WindowBits) is { } window)
            {
                int at = (int)(offset & (WindowSize - 1)), n = Math.Min(buffer.Length, WindowSize - at);
                window.AsSpan(at, n).CopyTo(buffer);
                buffer = buffer[n..];
                offset += n;
            }
        }
        if (buffer.Length > 0) ReadFile(buffer, offset);
    }

    /// <summary>Null when the window cannot be read whole; a bad sector must only cost the blocks that sit on it.</summary>
    byte[]? Window(long index)
    {
        ref var slot = ref _windows[index % _windows.Length];
        if (slot.Data != null && slot.Index == index) return slot.Data;
        var data = slot.Data ?? new byte[WindowSize];
        slot = default;
        try { ReadFile(data.AsSpan(0, (int)Math.Min(WindowSize, FileLength - (index << WindowBits))), index << WindowBits); }
        catch (Exception e) when (e is IOException or PstException) { return null; }
        slot = (index, data);
        return data;
    }

    void ReadFile(Span<byte> buffer, long offset)
    {
        while (buffer.Length > 0)
        {
            int n = RandomAccess.Read(_file, buffer, offset);
            if (n == 0) throw new PstException("Fim de arquivo inesperado: o PST/OST está truncado.");
            buffer = buffer[n..];
            offset += n;
        }
    }

    (int Count, int EntrySize, int Level) PageInfo(byte[] p)
    {
        int a = EntryArea;
        var info = Format == PstFormat.Unicode4K ? (U16(p, a), (int)p[a + 4], (int)p[a + 5]) : (p[a], (int)p[a + 2], (int)p[a + 3]);
        if (info.Item2 == 0 || info.Item1 * info.Item2 > a) throw new PstException("Página de índice danificada.");
        return info;
    }

    void LoadNodes(long offset, int depth)
    {
        if (depth > 12) throw new PstException("Índice de nós corrompido (profundidade inválida).");
        byte[] p;
        (int Count, int EntrySize, int Level) info;
        try { p = ReadPage(offset); info = PageInfo(p); }
        catch (PstException ex) when (depth > 0)
        {
            // Keep going: the remaining branches may still be intact.
            Warnings.Add("Parte do índice de itens está ilegível: " + ex.Message);
            return;
        }
        for (int i = 0; i < info.Count; i++)
        {
            int o = i * info.EntrySize;
            if (info.Level > 0) LoadNodes((long)(Wide ? U64(p, o + 16) : U32(p, o + 8)), depth + 1);
            else
            {
                var n = Wide ? new NodeRef(U32(p, o), U64(p, o + 8), U64(p, o + 16), U32(p, o + 24))
                             : new NodeRef(U32(p, o), U32(p, o + 4), U32(p, o + 8), U32(p, o + 12));
                Nodes[n.Nid] = n;
            }
        }
    }

    public BlockRef FindBlock(ulong bid)
    {
        bid &= ~1ul;
        long offset = _bbtRoot;
        for (int depth = 0; depth < 12; depth++)
        {
            var p = ReadPage(offset);
            var (count, size, level) = PageInfo(p);
            int lo = 0, hi = count - 1, found = -1;
            while (lo <= hi)
            {
                int mid = (lo + hi) / 2;
                if ((Word(p, mid * size) & ~1ul) <= bid) { found = mid; lo = mid + 1; }
                else hi = mid - 1;
            }
            if (found < 0) break;
            int o = found * size;
            if (level > 0) { offset = (long)(Wide ? U64(p, o + 16) : U32(p, o + 8)); continue; }
            if ((Word(p, o) & ~1ul) != bid) break;
            if (!Wide) { int cb = U16(p, o + 8); return new(bid, U32(p, o + 4), cb, cb); }
            int stored = U16(p, o + 16);
            return new(bid, (long)U64(p, o + 8), stored, Format == PstFormat.Unicode4K ? U16(p, o + 18) : stored);
        }
        throw new PstException($"Bloco 0x{bid:X} não encontrado: o arquivo está danificado.");
    }

    public byte[] ReadBlock(ulong bid)
    {
        var r = FindBlock(bid);
        var data = new byte[r.Stored];
        ReadExact(data, r.Offset);
        VerifyCrc(r, data);
        if (Format == PstFormat.Unicode4K && r.Size != r.Stored)
        {
            var inflated = new byte[r.Size];
            try
            {
                using var z = new ZLibStream(new MemoryStream(data), CompressionMode.Decompress);
                z.ReadExactly(inflated);
            }
            catch (Exception ex) when (ex is InvalidDataException or EndOfStreamException)
            {
                throw new PstException($"Bloco 0x{bid:X} compactado está danificado.", ex);
            }
            data = inflated;
        }
        if ((bid & 2) == 0) NdbCrypt.Decode(data, _crypt, r.Bid);
        return data;
    }

    void VerifyCrc(BlockRef r, byte[] data)
    {
        int trailer = Format switch { PstFormat.Unicode4K => 24, PstFormat.Unicode => 16, _ => 12 };
        int align = Format == PstFormat.Unicode4K ? 512 : 64;
        long end = r.Offset + (r.Stored + trailer + align - 1) / align * align;
        if (end > FileLength) return;
        Span<byte> t = stackalloc byte[trailer];
        ReadExact(t, end - trailer);
        uint crc = U32(t, Wide ? 4 : 8);
        if (U16(t, 0) == r.Stored && crc != NdbCrypt.Crc(data))
            lock (_gate)
                if (Warnings.Count < 1000) Warnings.Add($"Bloco 0x{r.Bid:X} com soma de verificação incorreta; o conteúdo foi lido mesmo assim.");
    }

    /// <summary>Lists the leaf data blocks of a node, in order.</summary>
    public List<ulong> DataBlocks(ulong bid)
    {
        var result = new List<ulong>();
        if (bid != 0) Expand(bid, result, 0);
        return result;
    }

    void Expand(ulong bid, List<ulong> result, int depth)
    {
        if ((bid & 2) == 0) { result.Add(bid); return; }
        var b = ReadBlock(bid);
        if (depth > 3 || b.Length < 8 || b[0] != 1) throw new PstException($"Árvore de dados 0x{bid:X} danificada.");
        int count = U16(b, 2), size = Wide ? 8 : 4;
        if (8 + count * size > b.Length) throw new PstException($"Árvore de dados 0x{bid:X} danificada.");
        for (int i = 0; i < count; i++) Expand(Word(b, 8 + i * size), result, depth + 1);
    }

    public Dictionary<uint, NodeRef> SubNodes(ulong bid)
    {
        var result = new Dictionary<uint, NodeRef>();
        if (bid != 0) LoadSub(bid, result, 0);
        return result;
    }

    void LoadSub(ulong bid, Dictionary<uint, NodeRef> result, int depth)
    {
        var b = ReadBlock(bid);
        if (depth > 6 || b.Length < 4 || b[0] != 2) throw new PstException($"Subnós 0x{bid:X} danificados.");
        int level = b[1], count = U16(b, 2), head = Wide ? 8 : 4;
        int size = (Wide ? 8 : 4) * (level > 0 ? 2 : 3);
        if (head + count * size > b.Length) throw new PstException($"Subnós 0x{bid:X} danificados.");
        for (int i = 0; i < count; i++)
        {
            int o = head + i * size;
            if (level > 0) LoadSub(Wide ? U64(b, o + 8) : U32(b, o + 4), result, depth + 1);
            else
            {
                var n = Wide ? new NodeRef(U32(b, o), U64(b, o + 8), U64(b, o + 16), 0) : new NodeRef(U32(b, o), U32(b, o + 4), U32(b, o + 8), 0);
                result[n.Nid] = n;
            }
        }
    }

    public Stream OpenData(ulong bid) => new BlockStream(this, DataBlocks(bid));

    public byte[] ReadData(ulong bid)
    {
        if (bid == 0) return [];
        if ((bid & 2) == 0) return ReadBlock(bid);
        using var s = OpenData(bid);
        var all = new byte[s.Length];
        s.ReadExactly(all);
        return all;
    }

    public void Dispose() => _file.Dispose();

    /// <summary>Seekable view over the blocks of a node, so large attachments never have to fit in memory.</summary>
    sealed class BlockStream : Stream
    {
        readonly NdbFile _ndb;
        readonly List<ulong> _blocks;
        readonly long[] _starts;
        byte[]? _current;
        int _currentIndex = -1;

        public BlockStream(NdbFile ndb, List<ulong> blocks)
        {
            _ndb = ndb;
            _blocks = blocks;
            _starts = new long[blocks.Count + 1];
            for (int i = 0; i < blocks.Count; i++) _starts[i + 1] = _starts[i] + ndb.FindBlock(blocks[i]).Size;
        }

        public override bool CanRead => true;
        public override bool CanSeek => true;
        public override bool CanWrite => false;
        public override long Length => _starts[^1];
        public override long Position { get; set; }

        public override int Read(byte[] buffer, int offset, int count) => Read(buffer.AsSpan(offset, count));

        public override int Read(Span<byte> buffer)
        {
            if (Position >= Length || buffer.Length == 0) return 0;
            int i = Array.BinarySearch(_starts, Position);
            if (i < 0) i = ~i - 1;
            while (_starts[i + 1] == Position) i++; // skip empty blocks
            if (i != _currentIndex) { _current = _ndb.ReadBlock(_blocks[i]); _currentIndex = i; }
            int at = (int)(Position - _starts[i]);
            int n = Math.Min(buffer.Length, _current!.Length - at);
            _current.AsSpan(at, n).CopyTo(buffer);
            Position += n;
            return n;
        }

        public override long Seek(long offset, SeekOrigin origin) => Position = origin switch
        {
            SeekOrigin.Begin => offset,
            SeekOrigin.Current => Position + offset,
            _ => Length + offset
        };
        public override void Flush() { }
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
