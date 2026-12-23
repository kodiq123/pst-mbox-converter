using System.Buffers.Binary;
using System.Text;

namespace PstMbox.Mime;

/// <summary>Compressed RTF ([MS-OXRTFCP]) and HTML-in-RTF ([MS-OXRTFEX]).</summary>
public static class Rtf
{
    const string Preset = "{\\rtf1\\ansi\\mac\\deff0\\deftab720{\\fonttbl;}{\\f0\\fnil \\froman \\fswiss \\fmodern \\fscript \\fdecor MS Sans SerifSymbolArialTimes New RomanCourier{\\colortbl\\red0\\green0\\blue0\r\n\\par \\pard\\plain\\f0\\fs20\\b\\i\\u\\tab\\tx";

    /// <summary>Returns the plain RTF bytes, or null when the data is not valid compressed RTF.</summary>
    public static byte[]? Decompress(byte[] src)
    {
        if (src.Length < 16) return null;
        int rawSize = BinaryPrimitives.ReadInt32LittleEndian(src.AsSpan(4));
        uint magic = BinaryPrimitives.ReadUInt32LittleEndian(src.AsSpan(8));
        if (magic == 0x414C454D) return src[16..(int)Math.Min(src.Length, 16L + Math.Max(0, rawSize))];
        if (magic != 0x75465A4C) return null;
        var dict = new byte[4096];
        Encoding.ASCII.GetBytes(Preset).CopyTo(dict, 0);
        int write = Preset.Length, at = 16;
        var output = new MemoryStream(Math.Clamp(rawSize, 0, src.Length * 20));
        while (at < src.Length)
        {
            int control = src[at++];
            for (int bit = 0; bit < 8 && at < src.Length; bit++)
            {
                if ((control >> bit & 1) == 0)
                {
                    Emit(src[at++]);
                    continue;
                }
                if (at + 1 >= src.Length) return output.ToArray();
                int token = src[at] << 8 | src[at + 1];
                at += 2;
                int offset = token >> 4, length = (token & 15) + 2;
                if (offset == write) return output.ToArray();
                for (int i = 0; i < length; i++) Emit(dict[(offset + i) & 4095]);
            }
        }
        return output.ToArray();

        void Emit(byte b)
        {
            output.WriteByte(b);
            dict[write] = b;
            write = (write + 1) & 4095;
        }
    }

    /// <summary>Wraps RTF in the uncompressed container, which every MAPI client accepts.</summary>
    public static byte[] Wrap(byte[] rtf)
    {
        var d = new byte[rtf.Length + 16];
        BinaryPrimitives.WriteInt32LittleEndian(d, rtf.Length + 12);
        BinaryPrimitives.WriteInt32LittleEndian(d.AsSpan(4), rtf.Length);
        BinaryPrimitives.WriteUInt32LittleEndian(d.AsSpan(8), 0x414C454D);
        rtf.CopyTo(d, 16);
        return d;
    }

    public enum Source { Rtf, Html, Text }

    public static Source Kind(byte[] rtf)
    {
        var head = Encoding.ASCII.GetString(rtf, 0, Math.Min(rtf.Length, 1024));
        return head.Contains("\\fromhtml") ? Source.Html : head.Contains("\\fromtext") ? Source.Text : Source.Rtf;
    }

    static int CharsetToCodePage(int cs, int ansi) => cs switch
    {
        128 => 932, 129 => 949, 134 => 936, 136 => 950, 161 => 1253, 162 => 1254, 163 => 1258, 177 => 1255, 178 => 1256, 186 => 1257, 204 => 1251, 222 => 874, 238 => 1250, _ => ansi
    };

    static Encoding Enc(int cp)
    {
        try { return Encoding.GetEncoding(cp); }
        catch (Exception e) when (e is ArgumentException or NotSupportedException) { return Encoding.GetEncoding(1252); }
    }

    struct State { public bool Skip, HtmlTag, HtmlRtf, Fonts; public int Font, Uc; }

    /// <summary>Recovers the original HTML (or text) that Outlook embedded in RTF.</summary>
    public static string Extract(byte[] rtf)
    {
        var sb = new StringBuilder(rtf.Length);
        var pending = new List<byte>();
        var fonts = new Dictionary<int, int>();
        var stack = new Stack<State>();
        var st = new State { Uc = 1, Font = -1 };
        int ansi = 1252, i = 0, skipChars = 0, defaultFont = -1;
        bool starred = false;

        bool Visible() => !st.Skip && !st.Fonts && (st.HtmlTag || !st.HtmlRtf);
        void Flush()
        {
            if (pending.Count == 0) return;
            int f = st.Font >= 0 ? st.Font : defaultFont;
            sb.Append(Enc(fonts.GetValueOrDefault(f, ansi)).GetString([.. pending]));
            pending.Clear();
        }
        void Text(string s) { Flush(); if (Visible()) sb.Append(s); }
        void Byte(byte b)
        {
            if (skipChars > 0) { skipChars--; return; }
            if (Visible()) pending.Add(b);
        }

        while (i < rtf.Length)
        {
            char c = (char)rtf[i];
            if (c == '{') { Flush(); stack.Push(st); starred = false; skipChars = 0; i++; continue; }
            if (c == '}') { Flush(); if (stack.Count > 0) st = stack.Pop(); starred = false; skipChars = 0; i++; continue; }
            if (c is '\r' or '\n') { i++; continue; }
            if (c != '\\') { Byte(rtf[i++]); continue; }
            if (++i >= rtf.Length) break;
            c = (char)rtf[i];
            if (!char.IsAsciiLetter(c))
            {
                i++;
                switch (c)
                {
                    case '\'':
                        if (i + 1 < rtf.Length && byte.TryParse([(char)rtf[i], (char)rtf[i + 1]], System.Globalization.NumberStyles.HexNumber, null, out var hex)) Byte(hex);
                        i += 2;
                        break;
                    case '*': starred = true; break;
                    case '~': Text("&nbsp;"); break;
                    case '_': Text("&shy;"); break;
                    case '\\' or '{' or '}': Byte((byte)c); break;
                    case '\r' or '\n': Text("\r\n"); break;
                }
                continue;
            }
            int start = i;
            while (i < rtf.Length && char.IsAsciiLetter((char)rtf[i])) i++;
            var word = Encoding.ASCII.GetString(rtf, start, i - start);
            int num = 0;
            bool hasNum = false, neg = false;
            if (i + 1 < rtf.Length && rtf[i] == '-' && char.IsAsciiDigit((char)rtf[i + 1])) { neg = true; i++; }
            while (i < rtf.Length && char.IsAsciiDigit((char)rtf[i])) { num = unchecked(num * 10 + rtf[i++] - '0'); hasNum = true; }
            if (neg) num = -num;
            if (i < rtf.Length && rtf[i] == ' ') i++;

            switch (word)
            {
                case "htmltag" when starred: Flush(); st.HtmlTag = true; st.HtmlRtf = false; break;
                case "htmlrtf": Flush(); st.HtmlRtf = !hasNum || num != 0; break;
                case "fonttbl": st.Fonts = true; break;
                case "colortbl" or "stylesheet" or "info" or "pntext" or "pict" or "object" or "generator" or "listtable" or "themedata" or "mhtmltag": st.Skip = true; break;
                case "ansicpg": if (hasNum && num > 0) ansi = num; break;
                case "deff": defaultFont = num; break;
                case "f": Flush(); st.Font = num; break;
                case "fcharset": if (st.Fonts) fonts[st.Font] = CharsetToCodePage(num, ansi); break;
                case "plain": Flush(); st.Font = -1; break;
                case "uc": st.Uc = num; break;
                case "bin": i = (int)Math.Min(rtf.Length, (long)i + Math.Max(0, num)); break;
                case "u": Text(((char)(ushort)num).ToString()); skipChars = st.Uc; break;
                case "par" or "line": Text("\r\n"); break;
                case "tab": Text("\t"); break;
                case "lquote": Text("\u2018"); break;
                case "rquote": Text("\u2019"); break;
                case "ldblquote": Text("\u201C"); break;
                case "rdblquote": Text("\u201D"); break;
                case "bullet": Text("\u2022"); break;
                case "endash": Text("\u2013"); break;
                case "emdash": Text("\u2014"); break;
                default: if (starred) st.Skip = true; break;
            }
            starred = false;
        }
        Flush();
        return sb.ToString();
    }
}
