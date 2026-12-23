using System.Text;

namespace PstMbox.Mbox;

/// <summary>Encoding of IMAP folder names (RFC 3501, 5.1.3). Thunderbird also uses it for tag keys.</summary>
public static class ModifiedUtf7
{
    public static string Encode(string s)
    {
        var sb = new StringBuilder();
        for (int i = 0; i < s.Length;)
        {
            if (s[i] is >= ' ' and <= '~') { sb.Append(s[i] == '&' ? "&-" : s[i].ToString()); i++; continue; }
            int j = i;
            while (j < s.Length && s[j] is < ' ' or > '~') { j++; if (j >= s.Length) break; }
            sb.Append('&').Append(Convert.ToBase64String(Encoding.BigEndianUnicode.GetBytes(s[i..j])).TrimEnd('=').Replace('/', ',')).Append('-');
            i = j;
        }
        return sb.ToString();
    }

    /// <summary>Returns the text unchanged unless it is exactly what <see cref="Encode"/> produces, so "P&amp;D" stays as it is.</summary>
    public static string Decode(string s)
    {
        if (!s.Contains('&')) return s;
        var sb = new StringBuilder();
        for (int i = 0; i < s.Length; i++)
        {
            if (s[i] != '&') { sb.Append(s[i]); continue; }
            int end = s.IndexOf('-', i);
            if (end < 0) return s;
            var b64 = s[(i + 1)..end].Replace(',', '/');
            if (b64.Length == 0) sb.Append('&');
            else
                try { sb.Append(Encoding.BigEndianUnicode.GetString(Convert.FromBase64String(b64.PadRight((b64.Length + 3) / 4 * 4, '=')))); }
                catch (FormatException) { return s; }
            i = end;
        }
        var text = sb.ToString();
        return Encode(text) == s ? text : s;
    }
}
