using System.Globalization;
using System.Text;

namespace PstMbox.Mbox;

/// <summary>Thunderbird flags kept in X-Mozilla-Status and X-Mozilla-Status2.</summary>
[Flags]
public enum MozFlags : uint
{
    None = 0, Read = 1, Replied = 2, Starred = 4, Expunged = 8, Offline = 0x80, Forwarded = 0x1000, New = 0x10000, Attachment = 0x10000000
}

/// <summary>Writes messages in the mbox variant used by Thunderbird (mboxrd quoting, CRLF, status headers).</summary>
public sealed class MboxWriter(Stream output) : IDisposable
{
    public int Count { get; private set; }

    public void Add(DateTime? date, MozFlags flags, IEnumerable<string> tags, Action<Stream> write)
    {
        var d = (date ?? DateTime.UnixEpoch).ToLocalTime();
        var sb = new StringBuilder("From - ").Append(d.ToString("ddd MMM dd HH:mm:ss yyyy", CultureInfo.InvariantCulture)).Append("\r\n");
        sb.Append($"X-Mozilla-Status: {(uint)flags & 0xFFFF:x4}\r\nX-Mozilla-Status2: {(uint)flags & 0xFFFF0000:x8}\r\n");
        // Thunderbird edits tags in place and needs the padding.
        sb.Append("X-Mozilla-Keys: ").Append(string.Join(' ', tags).PadRight(80)).Append("\r\n");
        output.Write(Encoding.UTF8.GetBytes(sb.ToString()));
        using (var q = new QuoteStream(output))
        {
            write(q);
            q.Finish();
        }
        Count++;
    }

    public void Dispose() => output.Dispose();

    /// <summary>Normalizes line breaks to CRLF and quotes lines that would look like a message separator.</summary>
    sealed class QuoteStream(Stream inner) : Stream
    {
        static readonly byte[] Marker = "From "u8.ToArray();
        readonly List<byte> _start = [];
        readonly byte[] _buffer = new byte[1 << 16];
        int _n;
        bool _probing = true, _cr, _lineEmpty = true;

        void Put(byte b)
        {
            if (_n == _buffer.Length) Drain();
            _buffer[_n++] = b;
        }

        void Put(ReadOnlySpan<byte> data)
        {
            if (data.Length > _buffer.Length - _n) Drain();
            if (data.Length > _buffer.Length) { inner.Write(data); return; }
            data.CopyTo(_buffer.AsSpan(_n));
            _n += data.Length;
        }

        void Drain() { inner.Write(_buffer, 0, _n); _n = 0; }

        void Release()
        {
            foreach (var b in _start) Put(b);
            _start.Clear();
            _probing = false;
        }

        void EndLine()
        {
            Release();
            Put((byte)'\r');
            Put((byte)'\n');
            _probing = true;
            _lineEmpty = true;
        }

        public override void Write(ReadOnlySpan<byte> data)
        {
            while (data.Length > 0)
            {
                byte b = data[0];
                if (_cr)
                {
                    _cr = false;
                    EndLine();
                    if (b == '\n') { data = data[1..]; continue; }
                }
                if (b == '\r') { _cr = true; data = data[1..]; continue; }
                if (b == '\n') { EndLine(); data = data[1..]; continue; }
                _lineEmpty = false;
                if (_start.Count == 0 && b is not ((byte)'F' or (byte)'>')) _probing = false;
                if (!_probing)
                {
                    // Nothing left to decide about this line: copy the rest of it at once.
                    int end = data.IndexOfAny((byte)'\r', (byte)'\n');
                    if (end < 0) end = data.Length;
                    Put(data[..end]);
                    data = data[end..];
                    continue;
                }
                data = data[1..];
                _start.Add(b);
                int quotes = 0;
                while (quotes < _start.Count && _start[quotes] == '>') quotes++;
                int matched = _start.Count - quotes;
                if (matched > 0 && _start[^1] != Marker[matched - 1]) Release();
                else if (matched == Marker.Length) { Put((byte)'>'); Release(); }
                else if (quotes > 1000) Release();
            }
        }

        public void Finish()
        {
            if (_cr) { _cr = false; EndLine(); }
            if (!_lineEmpty) EndLine();
            EndLine(); // blank line before the next separator
            Drain();
        }

        public override void Write(byte[] buffer, int offset, int count) => Write(buffer.AsSpan(offset, count));
        public override void WriteByte(byte value) => Write([value]);
        public override void Flush() { }
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
    }
}

/// <summary>Streams the messages of an mbox file, undoing "From " quoting.</summary>
public static class MboxReader
{
    public static bool LooksLikeMbox(string path)
    {
        try
        {
            using var f = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            if (f.Length == 0) return true;
            Span<byte> head = stackalloc byte[256];
            int n = f.ReadAtLeast(head, head.Length, false);
            var h = head[..n];
            if (h.StartsWith("\uFEFF"u8)) h = h[3..];
            return h.TrimStart("\r\n"u8).StartsWith("From "u8);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException) { return false; }
    }

    /// <summary>Each message with the position of its separator line.</summary>
    /// <param name="progress">Receives the byte position in the file.</param>
    public static IEnumerable<(long Position, byte[] Raw)> Read(string path, Action<long>? progress = null)
    {
        using var f = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 1 << 20, FileOptions.SequentialScan);
        var lines = new LineReader(f);
        var current = new MemoryStream();
        bool inMessage = false, blankBefore = true;
        long start = 0, at = 0;
        byte[]? line = lines.Next();
        if (line != null && line.AsSpan().StartsWith("\uFEFF"u8)) line = line[3..];
        while (line != null)
        {
            long nextAt = lines.Position;
            var next = lines.Next();
            if (IsSeparator(line, blankBefore || !inMessage, next))
            {
                if (inMessage) { yield return (start, Take(current)); current = new MemoryStream(); }
                inMessage = true;
                start = at;
                blankBefore = false;
                progress?.Invoke(f.Position);
            }
            else
            {
                if (!inMessage && !IsBlank(line)) inMessage = true; // text before the first separator is kept as a message
                if (inMessage)
                {
                    if (current.Length + line.Length > Array.MaxLength) throw new IOException($"Mensagem maior que 2 GB em {Path.GetFileName(path)}.");
                    int q = 0;
                    while (q < line.Length && line[q] == '>') q++;
                    int skip = q > 0 && line.AsSpan(q).StartsWith("From "u8) ? 1 : 0;
                    current.Write(line, skip, line.Length - skip);
                }
                blankBefore = IsBlank(line);
            }
            line = next;
            at = nextAt;
        }
        if (inMessage && current.Length > 0) yield return (start, Take(current));
    }

    /// <summary>Drops the blank line that belongs to the mbox format, not to the message.</summary>
    static byte[] Take(MemoryStream ms)
    {
        var d = ms.GetBuffer().AsSpan(0, (int)ms.Length);
        if (d.EndsWith("\r\n\r\n"u8)) d = d[..^2];
        else if (d.EndsWith("\n\n"u8)) d = d[..^1];
        return d.ToArray();
    }

    static bool IsBlank(ReadOnlySpan<byte> l) => l.TrimEnd("\r\n"u8).Length == 0;

    static bool IsSeparator(ReadOnlySpan<byte> line, bool afterBlank, ReadOnlySpan<byte> next)
    {
        if (!line.StartsWith("From "u8)) return false;
        var rest = Encoding.Latin1.GetString(line[5..]).Trim();
        bool dated = false;
        // "sender Mon Jan  1 00:00:00 2024", with or without a zone
        for (int i = rest.IndexOf(':'); i > 0; i = rest.IndexOf(':', i + 1))
            if (i + 2 < rest.Length && char.IsAsciiDigit(rest[i - 1]) && char.IsAsciiDigit(rest[i + 1]) && char.IsAsciiDigit(rest[i + 2])) { dated = true; break; }
        if (!dated && !(afterBlank && (rest == "" || rest == "-" || rest.StartsWith("- ", StringComparison.Ordinal)))) return false;
        // Whatever follows must be a header, or the end of the file / an empty message.
        if (next.Length == 0) return true;
        if (IsBlank(next)) return afterBlank;
        if (next.StartsWith(">From "u8) || next.StartsWith("From "u8)) return afterBlank;
        int c = next.IndexOf((byte)':');
        if (c <= 0) return false;
        foreach (var b in next[..c]) if (b is <= 32 or >= 127) return false;
        return true;
    }

    sealed class LineReader(Stream s)
    {
        readonly byte[] _buf = new byte[1 << 18];
        int _at, _len;

        /// <summary>Position after the last line returned.</summary>
        public long Position { get; private set; }

        public byte[]? Next()
        {
            var line = Read();
            Position += line?.Length ?? 0;
            return line;
        }

        byte[]? Read()
        {
            MemoryStream? spill = null;
            while (true)
            {
                if (_at == _len)
                {
                    _len = s.Read(_buf);
                    _at = 0;
                    if (_len == 0) return spill?.ToArray();
                }
                int i = _buf.AsSpan(_at, _len - _at).IndexOf((byte)'\n');
                if (i >= 0)
                {
                    int start = _at;
                    _at += i + 1;
                    if (spill == null) return _buf[start.._at];
                    spill.Write(_buf, start, i + 1);
                    return spill.ToArray();
                }
                (spill ??= new()).Write(_buf, _at, _len - _at);
                _at = _len;
            }
        }
    }
}
