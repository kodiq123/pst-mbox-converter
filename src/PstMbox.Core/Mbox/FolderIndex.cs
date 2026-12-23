using System.Globalization;
using System.Text;

namespace PstMbox.Mbox;

/// <summary>
/// The .msf index Thunderbird keeps beside each folder (Mork format). It holds the readable folder name and the state of
/// every message. For IMAP accounts nothing else on disk tells which messages were read, starred, tagged or deleted.
/// </summary>
public sealed class FolderIndex
{
    public sealed class Message
    {
        public MozFlags Flags { get; internal set; }
        public string Keys { get; internal set; } = "";
        internal string? Id, Token;
        /// <summary>Found: seen where the index says. OtherId: with another Message-ID. OtherPlace: a copy was seen elsewhere.</summary>
        internal bool Found, OtherId, OtherPlace;
        /// <summary>The index says the message is on this computer.</summary>
        internal bool Stored => Token != null || Flags.HasFlag(MozFlags.Offline);
    }

    const string Messages = "ns:msg:db:row:scope:msgs:all", Info = "ns:msg:db:row:scope:dbfolderinfo:all";

    readonly Dictionary<uint, Message> _rows = [];
    readonly HashSet<uint> _listed = [];
    readonly Dictionary<string, string> _info = [];
    readonly Dictionary<string, Message> _byToken = [], _byId = [];
    bool _complete, _tokens, _mbox;
    long _last = -1;

    /// <summary>Folder name as shown by Thunderbird, given the one on disk, which ends in eight characters of hash.</summary>
    public string? NameOf(string disk)
    {
        // Thunderbird sometimes replaces the readable name of an IMAP folder with the one on disk, but "Parent/Name" on the server is always right.
        string online = _info.GetValueOrDefault("onlineName", ""), start = disk[..^8];
        if (start == "" && online != "") return ModifiedUtf7.Decode(online[(online.LastIndexOf('/') + 1)..]); // the first character was not allowed
        for (int at = online.Length; at > 0 && (at = online.LastIndexOf(start, at - 1, StringComparison.Ordinal)) >= 0;)
            if (at == 0 || online[at - 1] is '/' or '.' or '\\') return ModifiedUtf7.Decode(online[at..]);
        return _info.GetValueOrDefault("folderName") is { Length: > 0 } s ? s : null;
    }
    /// <summary>The index of the account itself has the same column, but empty.</summary>
    public bool IsImap => _info.GetValueOrDefault("onlineName") is { Length: > 0 };

    /// <summary>Messages Thunderbird lists that were not found on disk: they exist only on the server.</summary>
    public int Missing => Listed.Count(m => !m.Found && (!_mbox || !m.Stored));

    IEnumerable<Message> Listed => _listed.Where(_rows.ContainsKey).Select(id => _rows[id]);

    /// <summary>Loads an index, or returns null when there is none, it is damaged, or it does not describe the given mbox.</summary>
    public static FolderIndex? Load(string msf, string? mbox = null)
    {
        try
        {
            if (!File.Exists(msf)) return null;
            byte[] data;
            using (var f = Open(msf))
            {
                if (f.Length > Array.MaxLength) return null;
                data = new byte[f.Length];
                f.ReadExactly(data);
            }
            var x = new FolderIndex();
            new Parser(data, x).Run();
            return x.Prepare(mbox) ? x : null;
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or FormatException or IndexOutOfRangeException or ArgumentException) { return null; }
    }

    // Thunderbird may be running.
    static FileStream Open(string path) => new(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);

    long Number(string column) => long.TryParse(_info.GetValueOrDefault(column), NumberStyles.HexNumber, null, out var v) ? v : -1;

    bool Prepare(string? mbox)
    {
        foreach (var m in Listed)
        {
            if (m.Token != null) _byToken.TryAdd(m.Token, m);
            if (m.Id != null) _byId.TryAdd(m.Id, m);
        }
        _complete = _listed.Count > 0 && _listed.Count == Number("numMsgs") && _listed.All(id => _rows.TryGetValue(id, out var m) && m.Id != null);
        if (mbox == null) return true;
        _mbox = true;
        using var f = Open(mbox);
        // Thunderbird itself discards the index of a local folder when the sizes differ.
        if (!IsImap && Number("folderSize") != f.Length) return false;
        var places = _byToken.Keys.Select(t => long.TryParse(t, out var at) ? at : -1).ToList();
        var head = new byte[5];
        _tokens = places.Count > 0 && places.Take(50).All(at =>
        {
            if (at < 0 || at + head.Length > f.Length) return false;
            f.Position = at;
            f.ReadExactly(head);
            return head.AsSpan().SequenceEqual("From "u8);
        });
        if (_tokens) _last = places.Max();
        return true;
    }

    /// <summary>State of a message, or null when the index does not list it (or lists a newer copy of it).</summary>
    /// <param name="token">Position in the mbox, or file name in a maildir.</param>
    public Message? Find(string token, string? messageId)
    {
        var named = messageId == null ? null : _byId.GetValueOrDefault(messageId);
        if (_byToken.TryGetValue(token, out var m)) m.OtherId = messageId != null && m.Id != messageId;
        else m = named;
        if (named != null && named != m) named.OtherPlace = true;
        if (m != null && _tokens && m.Token != null && m.Token != token)
        {
            m.OtherPlace = true;
            return null;
        }
        if (m != null) m.Found = true;
        return m;
    }

    /// <summary>
    /// True for what looks like the remains of a deleted message, which stay in the mbox until the folder is compacted.
    /// Anything after the last known message may be newer than the index, so it is never taken for remains.
    /// </summary>
    public bool IsLeftover(long position) => _tokens && position < _last;

    /// <summary>After the whole mbox was read: true when the index is wrong about it, so it cannot tell what was deleted.</summary>
    public bool Contradicted => !_complete || Listed.Any(m => m.Stored && !m.Found || m.OtherId && m.OtherPlace);

    /// <summary>Just enough Mork: dictionaries of texts, tables of rows, rows of cells, and transactions.</summary>
    sealed class Parser(byte[] d, FolderIndex x)
    {
        int _i;
        readonly Dictionary<uint, string> _columns = [];
        readonly Dictionary<uint, (int At, int Length)> _texts = [];

        public void Run()
        {
            if (!d.AsSpan().StartsWith("// <!-- <mdb:mork:z"u8)) throw new FormatException("Not a Mork file.");
            while (_i < d.Length)
                switch (d[_i++])
                {
                    case (byte)'/': SkipLine(); break;
                    case (byte)'<': Dictionary(); break;
                    case (byte)'{': Table(); break;
                    case (byte)'[': Row(""); break;
                    case (byte)'@': Transaction(); break;
                }
        }

        void SkipLine() { while (_i < d.Length && d[_i] != '\n') _i++; }
        void SkipSpace() { while (d[_i] is (byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n') _i++; }

        /// <summary>"@$${1{@" opens a transaction, "@$$}1}@" commits it and "@$$}~~}@" discards it.</summary>
        void Transaction()
        {
            var rest = d.AsSpan(_i);
            if (!rest.StartsWith("$${"u8)) { _i += After(rest, "}@"u8, 0); return; }
            int end = rest.IndexOf("@$$}"u8);
            if (end < 0) _i = d.Length; // interrupted while being written
            else _i += rest[end + 4] == '~' ? After(rest, "}@"u8, end + 4) : After(rest, "{@"u8, 0);
        }

        static int After(ReadOnlySpan<byte> s, ReadOnlySpan<byte> mark, int from) => s[from..].IndexOf(mark) is >= 0 and var i ? from + i + mark.Length : throw new FormatException();

        void Dictionary()
        {
            bool columns = false;
            while (true)
                switch (d[_i++])
                {
                    case (byte)'>': return;
                    case (byte)'/': SkipLine(); break;
                    case (byte)'<':
                        int start = _i;
                        while (d[_i++] != '>') { }
                        columns = d.AsSpan(start, _i - start).IndexOf("(a=c)"u8) >= 0;
                        break;
                    case (byte)'(':
                        uint id = Hex();
                        SkipSpace();
                        bool defined = d[_i] == '=';
                        if (defined) _i++;
                        var text = Value();
                        if (!defined) break;
                        if (columns) _columns[id] = Text(text);
                        else _texts[id] = text;
                        break;
                }
        }

        void Table()
        {
            bool clear = Minus();
            var (table, scope) = Identity("");
            bool main = table == 1 && scope == Messages, cut = false;
            if (clear && main) x._listed.Clear();
            while (true)
            {
                byte c = d[_i++];
                if (c == '}') return;
                if (c == '-') cut = true;
                else if (c == '{') Skip((byte)'}');
                else if (c == '<') Dictionary();
                else if (c == '(') Value();
                else if (c == '!') Hex(); // position of a moved row
                else if (c == '[' || char.IsAsciiHexDigit((char)c))
                {
                    uint row;
                    if (c == '[') row = Row(scope);
                    else { _i--; row = Identity(scope).Id; }
                    if (main && !cut) x._listed.Add(row);
                    else if (main) x._listed.Remove(row);
                    cut = false;
                }
            }
        }

        uint Row(string scope)
        {
            bool clear = Minus(), cut = false;
            (uint id, scope) = Identity(scope);
            if (clear && scope == Messages) x._rows.Remove(id);
            else if (clear && scope == Info) x._info.Clear();
            while (true)
                switch (d[_i++])
                {
                    case (byte)']': return id;
                    case (byte)'-': cut = true; break;
                    case (byte)'[': Skip((byte)']'); break;
                    case (byte)'(': Cell(id, scope, cut); cut = false; break;
                }
        }

        void Cell(uint row, string scope, bool cut)
        {
            string column = "";
            if (d[_i] == '^') { _i++; column = _columns.GetValueOrDefault(Hex(), ""); }
            while (d[_i] is not ((byte)'^' or (byte)'=' or (byte)')')) _i++;
            (int, int) text = default;
            if (d[_i] == '^') { _i++; text = _texts.GetValueOrDefault(Hex()); Value(); }
            else { if (d[_i] == '=') _i++; text = Value(); }

            if (scope == Info)
            {
                if (column is "folderName" or "onlineName" or "numMsgs" or "folderSize") x._info[column] = cut ? "" : Text(text);
            }
            else if (scope == Messages && column is "flags" or "keywords" or "message-id" or "storeToken")
            {
                if (!x._rows.TryGetValue(row, out var m)) x._rows[row] = m = new();
                var s = cut ? "" : Text(text);
                switch (column)
                {
                    case "flags": m.Flags = uint.TryParse(s, NumberStyles.HexNumber, null, out var v) ? (MozFlags)v : 0; break;
                    case "keywords": m.Keys = s; break;
                    case "message-id": m.Id = s.Length > 0 ? s : null; break;
                    default: m.Token = s.Length > 0 ? s : null; break;
                }
            }
        }

        bool Minus()
        {
            SkipSpace();
            if (d[_i] != '-') return false;
            _i++;
            return true;
        }

        uint Hex()
        {
            uint v = 0;
            for (int digit; (digit = "0123456789ABCDEF".IndexOf((char)(d[_i] is >= (byte)'a' and <= (byte)'f' ? d[_i] - 32 : d[_i]))) >= 0; _i++) v = v << 4 | (uint)digit;
            return v;
        }

        /// <summary>"id", "id:name" or "id:^column".</summary>
        (uint Id, string Scope) Identity(string scope)
        {
            SkipSpace();
            uint id = Hex();
            if (d[_i] != ':') return (id, scope);
            if (d[++_i] == '^') { _i++; return (id, _columns.GetValueOrDefault(Hex(), "")); }
            int at = _i;
            while (char.IsAsciiLetterOrDigit((char)d[_i])) _i++;
            return (id, Encoding.ASCII.GetString(d, at, _i - at));
        }

        /// <summary>Skips a group of attributes.</summary>
        void Skip(byte close)
        {
            while (d[_i] != close) if (d[_i++] == '(') Value();
            _i++;
        }

        /// <summary>Position of the text up to the closing parenthesis, which is consumed.</summary>
        (int At, int Length) Value()
        {
            int at = _i;
            while (d[_i] != ')') _i += d[_i] == '\\' ? 2 : 1;
            return (at, _i++ - at);
        }

        /// <summary>Undoes "\)" and "$C3" escapes and joins continued lines.</summary>
        string Text((int At, int Length) text)
        {
            var s = d.AsSpan(text.At, text.Length);
            if (s.IndexOfAny((byte)'\\', (byte)'$') < 0) return Encoding.UTF8.GetString(s);
            var o = new List<byte>(s.Length);
            for (int i = 0; i < s.Length; i++)
            {
                if (s[i] == '\\' && i + 1 < s.Length)
                {
                    if (s[++i] == '\r' && i + 1 < s.Length && s[i + 1] == '\n') i++;
                    if (s[i] is not ((byte)'\r' or (byte)'\n')) o.Add(s[i]);
                }
                else if (s[i] == '$' && i + 2 < s.Length && byte.TryParse(s.Slice(i + 1, 2), NumberStyles.HexNumber, null, out var b)) { o.Add(b); i += 2; }
                else o.Add(s[i]);
            }
            return Encoding.UTF8.GetString([.. o]);
        }
    }
}
