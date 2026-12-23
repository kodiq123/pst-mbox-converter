using System.Buffers.Binary;
using System.Text;
using MimeKit;
using MimeKit.Utils;
using PstMbox.Mapi;
using PstMbox.Mbox;

namespace PstMbox.Mime;

/// <summary>Turns a raw Internet message into an Outlook item.</summary>
public static class MimeToMapi
{
    static readonly ParserOptions Options = new() { CharsetEncoding = Encoding.UTF8, AddressParserComplianceMode = RfcComplianceMode.Loose, ParameterComplianceMode = RfcComplianceMode.Loose, Rfc2047ComplianceMode = RfcComplianceMode.Loose, MaxMimeDepth = 256 };

    static MimeToMapi() => Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

    public static MozFlags ReadFlags(byte[] raw)
    {
        uint flags = 0;
        foreach (var line in HeaderLines(raw))
        {
            if (line.StartsWith("X-Mozilla-Status:", StringComparison.OrdinalIgnoreCase)) flags |= Hex(line[17..]) & 0xFFFF;
            else if (line.StartsWith("X-Mozilla-Status2:", StringComparison.OrdinalIgnoreCase)) flags |= Hex(line[18..]) & 0xFFFF0000;
        }
        return (MozFlags)flags;
        static uint Hex(string s) => uint.TryParse(s.Trim(), System.Globalization.NumberStyles.HexNumber, null, out var v) ? v : 0;
    }

    /// <summary>End of the header block (position of the body).</summary>
    static int BodyStart(ReadOnlySpan<byte> raw)
    {
        int at = 0;
        while (at < raw.Length)
        {
            int n = raw[at..].IndexOf((byte)'\n');
            int end = n < 0 ? raw.Length : at + n + 1;
            if (raw[at..end].TrimEnd("\r\n"u8).Length == 0) return end;
            at = end;
        }
        return raw.Length;
    }

    static string HeaderText(byte[] raw)
    {
        var head = raw.AsSpan(0, BodyStart(raw));
        return System.Text.Unicode.Utf8.IsValid(head) ? Encoding.UTF8.GetString(head) : Encoding.GetEncoding(1252).GetString(head);
    }

    static List<string> HeaderLines(byte[] raw)
    {
        var lines = new List<string>();
        foreach (var l in HeaderText(raw).Split('\n'))
        {
            var s = l.TrimEnd('\r');
            if (s.Length == 0) continue;
            if (s[0] is ' ' or '\t' && lines.Count > 0) lines[^1] += "\r\n" + s;
            else lines.Add(s);
        }
        return lines;
    }

    public static MapiMessage Convert(byte[] raw, DateTime? fallbackDate = null, bool nested = false)
    {
        MimeMessage mime;
        try { mime = MimeMessage.Load(Options, new MemoryStream(raw, false)); }
        catch (Exception e) when (e is FormatException or IOException or ArgumentException) { return Unparsable(raw, e.Message); }
        try { return Build(raw, mime, fallbackDate, !nested); }
        catch (Exception e) when (e is FormatException or ArgumentException or InvalidOperationException or NotSupportedException) { return Unparsable(raw, e.Message); }
    }

    /// <summary>Last resort: nothing is dropped, the untouched source goes in as an attachment.</summary>
    static MapiMessage Unparsable(byte[] raw, string why)
    {
        var m = new MapiMessage();
        m.Props.Set(P.MessageClass, "IPM.Note");
        m.Props.Set(P.Subject, "(mensagem malformada)");
        m.Props.Set(P.Body, "Esta mensagem não pôde ser interpretada. O original completo está no anexo.\r\nMotivo: " + why);
        m.Props.Set(P.MessageFlags, 1);
        m.Attachments.Add(File("original.eml", "application/octet-stream", raw));
        m.Warnings.Add("Mensagem malformada mantida como anexo: " + why);
        return m;
    }

    static MapiAttachment File(string name, string mime, byte[] data)
    {
        var a = new MapiAttachment { Open = () => new MemoryStream(data, false) };
        Describe(a, name, mime);
        return a;
    }

    static void Describe(MapiAttachment a, string name, string? mime)
    {
        a.Props.Set(P.AttachMethod, 1);
        a.Props.Set(P.RenderingPosition, -1);
        a.Props.Set(P.AttachLongName, name);
        a.Props.Set(P.AttachFileName, ShortName(name));
        a.Props.Set(P.DisplayName, name);
        if (Path.GetExtension(name) is { Length: > 1 } ext) a.Props.Set(P.AttachExt, ext);
        a.Props.Set(P.AttachMime, mime);
    }

    static string ShortName(string name)
    {
        string stem = Path.GetFileNameWithoutExtension(name), ext = Path.GetExtension(name);
        return stem.Length <= 8 && ext.Length <= 4 ? name : (stem.Length > 6 ? stem[..6] + "~1" : stem) + (ext.Length > 4 ? ext[..4] : ext);
    }

    static MapiMessage Build(byte[] raw, MimeMessage mime, DateTime? fallbackDate, bool top)
    {
        var m = new MapiMessage();
        var p = m.Props;
        var lines = HeaderLines(raw);
        string? Own(string name) => lines.FirstOrDefault(l => l.StartsWith(name + ":", StringComparison.OrdinalIgnoreCase))?[(name.Length + 1)..];

        p.Set(P.MessageClass, "IPM.Note");
        var kept = lines.Where(l => !l.StartsWith("X-Mozilla-", StringComparison.OrdinalIgnoreCase) && !l.StartsWith("X-PstMbox-", StringComparison.OrdinalIgnoreCase) && !l.StartsWith(">From ") && !l.StartsWith("From ")).ToList();
        if (kept.Count > 0) p.Set(P.TransportHeaders, string.Join("\r\n", kept) + "\r\n\r\n");

        var subject = mime.Subject ?? "";
        int prefix = PrefixLength(subject);
        p.Set(P.Subject, prefix > 0 ? "\x01" + (char)(prefix + 1) + subject : subject);
        p.Set(P.ConversationTopic, subject[prefix..]);

        var from = mime.From.Mailboxes.FirstOrDefault() ?? mime.Sender;
        var sender = mime.Sender ?? from;
        if (from != null) SetPerson(p, from, P.SentRepName, P.SentRepAddrType, P.SentRepEmail, P.SentRepEntryId, P.SentRepSearchKey, P.SentRepSmtp);
        else if (mime.Headers[HeaderId.From] is { Length: > 0 } text) { p.Set(P.SentRepName, text); p.Set(P.SenderName, text); }
        if (sender != null) SetPerson(p, sender, P.SenderName, P.SenderAddrType, P.SenderEmail, P.SenderEntryId, P.SenderSearchKey, P.SenderSmtp);
        if (mime.ReplyTo.Mailboxes.Any())
        {
            p.Set(P.ReplyRecipNames, string.Join("; ", mime.ReplyTo.Mailboxes.Select(Label)));
            p.Set(0x004F, FlatEntryList(mime.ReplyTo.Mailboxes.Select(b => OneOff(Label(b), b.Address))));
        }

        foreach (var (list, type) in new[] { (mime.To, 1), (mime.Cc, 2), (mime.Bcc, 3) })
            foreach (var box in list.Mailboxes) m.Recipients.Add(Recipient(box, type));

        DateTime? date = mime.Headers.Contains(HeaderId.Date) && mime.Date.Year > 1601 ? mime.Date.UtcDateTime : null;
        DateTime? received = null;
        if (mime.Headers[HeaderId.Received] is { } hop && hop.LastIndexOf(';') is >= 0 and var semi && DateUtils.TryParse(hop[(semi + 1)..].Trim(), out var hopDate) && hopDate.Year > 1970) received = hopDate.UtcDateTime;
        var when = received ?? date ?? fallbackDate;
        if ((date ?? when) is { } submit) p.Set(P.ClientSubmitTime, submit);
        if (when is { } delivered)
        {
            p.Set(P.DeliveryTime, delivered);
            p.Set(P.CreationTime, delivered);
            p.Set(P.LastModified, delivered);
        }

        p.Set(P.InternetMessageId, Trim(mime.Headers[HeaderId.MessageId]));
        p.Set(P.InReplyTo, Trim(mime.Headers[HeaderId.InReplyTo]));
        p.Set(P.References, Trim(mime.Headers[HeaderId.References]));
        int importance = mime.Importance switch { MessageImportance.High => 2, MessageImportance.Low => 0, _ => mime.XPriority switch { XMessagePriority.Highest or XMessagePriority.High => 2, XMessagePriority.Low or XMessagePriority.Lowest => 0, _ => 1 } };
        p.Set(P.Importance, importance);
        p.Set(P.Priority, importance - 1);
        p.Set(P.Sensitivity, mime.Headers["Sensitivity"]?.Trim().ToLowerInvariant() switch { "personal" => 1, "private" => 2, "company-confidential" => 3, _ => 0 });
        if (mime.Headers.Contains(HeaderId.DispositionNotificationTo)) p.Set(P.ReadReceipt, true);

        if (mime.Body != null) FillBody(m, raw, mime);

        var flags = ReadFlags(raw);
        ApplyProps(m, Own(PropBlob.Header), Own(PropBlob.RecipientHeader));
        ApplyFlags(m, flags, Own("X-Mozilla-Keys"), mime.Headers["Keywords"], Own("X-Mozilla-Status") != null, !top || Own("Status")?.Contains('R') == true);
        return m;
    }

    static string? Trim(string? s) => string.IsNullOrWhiteSpace(s) ? null : string.Join(" ", s.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));

    /// <summary>One to three letters followed by a colon ([MS-PST] 2.5.3.1.1.2).</summary>
    static int PrefixLength(string s)
    {
        int c = s.IndexOf(':');
        if (c is < 1 or > 3 || s.AsSpan(0, c).ContainsAnyInRange('0', '9') || s.AsSpan(0, c).Contains(' ')) return 0;
        int end = c + 1;
        while (end < s.Length && s[end] == ' ') end++;
        return end;
    }

    static string Label(MailboxAddress b) => string.IsNullOrWhiteSpace(b.Name) ? b.Address : b.Name;

    static void SetPerson(PropBag p, MailboxAddress b, int name, int type, int email, int entry, int search, int smtp)
    {
        p.Set(name, Label(b));
        p.Set(type, "SMTP");
        p.Set(email, b.Address);
        p.Set(smtp, b.Address);
        p.Set(entry, OneOff(Label(b), b.Address));
        p.Set(search, SearchKey(b.Address));
    }

    static byte[] SearchKey(string address) => [.. Encoding.ASCII.GetBytes("SMTP:" + address.ToUpperInvariant()), 0];

    static PropBag Recipient(MailboxAddress b, int type)
    {
        var r = new PropBag();
        var name = Label(b);
        r.Set(P.RecipientType, type);
        r.Set(0x0E0F, false);
        r.Set(P.ObjectType, 6);
        r.Set(P.DisplayType, 0);
        r.Set(P.DisplayName, name);
        r.Set(P.AddrType, "SMTP");
        r.Set(P.EmailAddress, b.Address);
        r.Set(P.SmtpAddress, b.Address);
        r.Set(0x39FF, name);
        r.Set(0x5FF6, name);
        r.Set(P.EntryId, OneOff(name, b.Address));
        r.Set(P.SearchKey, SearchKey(b.Address));
        r.Set(P.SendRichInfo, false);
        r.Set(0x5FFD, 1);
        return r;
    }

    /// <summary>One-off entry id ([MS-OXCDATA] 2.2.5.1): an address that is not in any address book.</summary>
    static byte[] OneOff(string name, string address)
    {
        var ms = new MemoryStream();
        ms.Write([0, 0, 0, 0, 0x81, 0x2B, 0x1F, 0xA4, 0xBE, 0xA3, 0x10, 0x19, 0x9D, 0x6E, 0x00, 0xDD, 0x01, 0x0F, 0x54, 0x02, 0, 0, 0x01, 0x90]);
        foreach (var s in (string[])[name, "SMTP", address]) ms.Write(Encoding.Unicode.GetBytes(s + "\0"));
        return ms.ToArray();
    }

    static byte[] FlatEntryList(IEnumerable<byte[]> ids)
    {
        var body = new MemoryStream();
        int n = 0;
        Span<byte> len = stackalloc byte[4];
        foreach (var id in ids)
        {
            BinaryPrimitives.WriteInt32LittleEndian(len, id.Length);
            body.Write(len);
            body.Write(id);
            while (body.Length % 4 != 0) body.WriteByte(0);
            n++;
        }
        var all = new byte[8 + body.Length];
        BinaryPrimitives.WriteInt32LittleEndian(all, n);
        BinaryPrimitives.WriteInt32LittleEndian(all.AsSpan(4), (int)body.Length);
        body.ToArray().CopyTo(all, 8);
        return all;
    }

    // ---- flags, tags and Outlook-only data ----

    static void ApplyProps(MapiMessage m, string? props, string? people)
    {
        if (PropBlob.Decode(props) is { } bag)
            foreach (var (k, v) in bag.Items) m.Props.Items[k] = v;
        // Only trust the stored list while it still describes the same people.
        if (PropBlob.DecodeList(people) is { } list && (m.Recipients.Count == 0 || list.Count == m.Recipients.Count))
        {
            m.Recipients.Clear();
            m.Recipients.AddRange(list);
            foreach (var r in list)
                if (!r.Has(P.EntryId) && r.GetString(P.EmailAddress) is { } mail && r.GetString(P.AddrType) == "SMTP") r.Set(P.EntryId, OneOff(r.GetString(P.DisplayName) ?? mail, mail));
        }
    }

    static readonly Dictionary<string, string> DefaultTags = new() { ["$label1"] = "Importante", ["$label2"] = "Trabalho", ["$label3"] = "Pessoal", ["$label4"] = "Tarefa", ["$label5"] = "Adiar" };

    /// <summary>Tag key derived the way Thunderbird derives it from a tag name.</summary>
    public static string TagKey(string category)
    {
        foreach (var (k, v) in DefaultTags) if (v.Equals(category, StringComparison.OrdinalIgnoreCase)) return k;
        var key = string.Concat(category.Trim().ToLowerInvariant().Select(c => " ()/{%*<>\\\"".Contains(c) ? '_' : c));
        return key.Any(c => c > 126) ? ModifiedUtf7(key) : key;
    }

    static string ModifiedUtf7(string s)
    {
        var sb = new StringBuilder();
        for (int i = 0; i < s.Length;)
        {
            if (s[i] is >= ' ' and <= '~') { sb.Append(s[i] == '&' ? "&-" : s[i].ToString()); i++; continue; }
            int j = i;
            while (j < s.Length && s[j] is < ' ' or > '~') { j++; if (j >= s.Length) break; }
            sb.Append('&').Append(System.Convert.ToBase64String(Encoding.BigEndianUnicode.GetBytes(s[i..j])).TrimEnd('=').Replace('/', ',')).Append('-');
            i = j;
        }
        return sb.ToString();
    }

    static string FromModifiedUtf7(string s)
    {
        var sb = new StringBuilder();
        for (int i = 0; i < s.Length; i++)
        {
            int end = s[i] == '&' ? s.IndexOf('-', i) : -1;
            if (end < 0) { sb.Append(s[i]); continue; }
            if (end == i + 1) sb.Append('&');
            else
            {
                var b64 = s[(i + 1)..end].Replace(',', '/');
                try { sb.Append(Encoding.BigEndianUnicode.GetString(System.Convert.FromBase64String(b64.PadRight((b64.Length + 3) / 4 * 4, '=')))); }
                catch (FormatException) { return s; }
            }
            i = end;
        }
        return sb.ToString();
    }

    static void ApplyFlags(MapiMessage m, MozFlags flags, string? keys, string? keywords, bool fromMozilla, bool defaultRead)
    {
        var p = m.Props;
        int f = p.GetInt(P.MessageFlags) ?? 0;
        bool read = fromMozilla ? flags.HasFlag(MozFlags.Read) : defaultRead || (f & 1) != 0;
        f = read ? f | 1 : f & ~1;
        p.Set(P.MessageFlags, f);

        int verb = p.GetInt(P.LastVerb) ?? 0;
        if (flags.HasFlag(MozFlags.Replied) && verb is not (102 or 103)) { p.Set(P.LastVerb, 102); p.Set(P.IconIndex, 0x105); }
        else if (flags.HasFlag(MozFlags.Forwarded) && verb == 0) { p.Set(P.LastVerb, 104); p.Set(P.IconIndex, 0x106); }

        bool starred = flags.HasFlag(MozFlags.Starred), flagged = p.GetInt(P.FlagStatus) == 2;
        if (starred && !flagged) { p.Set(P.FlagStatus, 2); p.Set(P.FollowupIcon, 6); p.Set(P.TodoItemFlags, 1); }
        else if (!starred && flagged && fromMozilla) { p.Remove(P.FlagStatus); p.Remove(P.FollowupIcon); p.Remove(P.TodoItemFlags); }

        var stored = p.GetStrings(PropName.Keywords);
        var tags = (keys ?? "").Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)
            .Where(t => !t.Equals("nonjunk", StringComparison.OrdinalIgnoreCase) && !t.Equals("junk", StringComparison.OrdinalIgnoreCase) && !t.StartsWith("$forwarded", StringComparison.OrdinalIgnoreCase) && !t.StartsWith("$mdnsent", StringComparison.OrdinalIgnoreCase) && !t.StartsWith("$has", StringComparison.OrdinalIgnoreCase)).ToList();
        if (stored.Count == 0 && !string.IsNullOrWhiteSpace(keywords)) stored = [.. keywords.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)];
        var names = keys == null ? stored : [.. tags.Select(t => stored.FirstOrDefault(s => TagKey(s) == t) ?? DefaultTags.GetValueOrDefault(t) ?? FromModifiedUtf7(t)).Distinct()];
        if (names.Count > 0) p.Set(PropName.Keywords, names);
        else p.Remove(PropName.Keywords);
    }

    // ---- body and attachments ----

    sealed class BodyParts
    {
        public MimePart? Plain, Html;
        public readonly List<MimeEntity> Rest = [];
    }

    static void FillBody(MapiMessage m, byte[] raw, MimeMessage mime)
    {
        var p = m.Props;
        var root = mime.Body!;
        string? protocol = root.ContentType.Parameters["protocol"], type = root.ContentType.Parameters["smime-type"];
        if (root is Multipart && root.ContentType.IsMimeType("multipart", "signed") && protocol?.Contains("pkcs7-signature", StringComparison.OrdinalIgnoreCase) == true)
        {
            // Outlook expects the whole signed entity, byte for byte, in one attachment.
            p.Set(P.MessageClass, "IPM.Note.SMIME.MultipartSigned");
            var head = Encoding.UTF8.GetBytes(string.Concat(HeaderLines(raw).Where(l => l.StartsWith("Content-", StringComparison.OrdinalIgnoreCase)).Select(l => l + "\r\n")) + "\r\n");
            m.Attachments.Add(File("smime.p7m", "multipart/signed", [.. head, .. raw.AsSpan(BodyStart(raw))]));
            return;
        }
        if (root is MimePart opaque && (root.ContentType.IsMimeType("application", "pkcs7-mime") || root.ContentType.IsMimeType("application", "x-pkcs7-mime")))
        {
            p.Set(P.MessageClass, "IPM.Note.SMIME");
            m.Attachments.Add(File("smime.p7m", "application/pkcs7-mime" + (type != null ? "; smime-type=" + type : ""), Content(opaque)));
            return;
        }

        var parts = new BodyParts();
        Collect(root, parts, false);
        if (parts.Plain != null) p.Set(P.Body, Decode(parts.Plain).Text);
        if (parts.Html != null)
        {
            var bytes = Content(parts.Html);
            var (text, page) = Decode(parts.Html);
            if (page == 0) { bytes = Encoding.UTF8.GetBytes(text); page = 65001; }
            p.Set(P.Html, bytes);
            p.Set(P.InternetCpid, page);
            p.Set(P.NativeBody, 3);
            if (parts.Plain == null) p.Set(P.Body, HtmlToText(text));
        }
        else
        {
            p.Set(P.InternetCpid, 65001);
            if (parts.Plain != null) p.Set(P.NativeBody, 1);
        }
        string html = parts.Html != null ? Encoding.Latin1.GetString(Content(parts.Html)) : "";
        int unnamed = 0;
        foreach (var e in parts.Rest)
        {
            switch (e.Headers[PropBlob.PartHeader]?.Trim())
            {
                case "derived": continue; // rebuilt from the Outlook properties
                case "headers": p.Set(P.TransportHeaders, Encoding.UTF8.GetString(Content((MimePart)e))); continue;
                case "outlook-props":
                    var both = Encoding.ASCII.GetString(Content((MimePart)e)).Split("\r\n");
                    ApplyProps(m, both[0], both.ElementAtOrDefault(1));
                    continue;
                case "rtf":
                    p.Set(P.RtfCompressed, Rtf.Wrap(Content((MimePart)e)));
                    p.Remove(P.Html);
                    p.Set(P.NativeBody, 2);
                    continue;
            }
            var a = Attachment(e, ref unnamed, m.Warnings);
            if (a.Props.GetString(P.AttachContentId) is { } cid && html.Contains("cid:" + cid, StringComparison.OrdinalIgnoreCase))
            {
                a.Props.Set(P.AttachFlags, 4); // rendered inside the body
                a.Props.Set(P.AttachHidden, true);
            }
            m.Attachments.Add(a);
        }
        // Lets Outlook hide the paperclip when every attachment is an inline image.
        if (m.Attachments.Count > 0 && m.Attachments.All(a => a.Props.GetBool(P.AttachHidden) == true)) p.Set((PropSets.Common, 0x8514), true);
    }

    static bool IsAttachment(MimeEntity e) => e.ContentDisposition?.IsAttachment == true || !string.IsNullOrEmpty(e.ContentDisposition?.FileName) || !string.IsNullOrEmpty(e.ContentType.Name);

    static void Collect(MimeEntity e, BodyParts parts, bool nested)
    {
        if (e is Multipart mp)
        {
            if (e.ContentType.IsMimeType("multipart", "alternative") || mp is MultipartAlternative)
            {
                foreach (var c in mp) Collect(c, parts, true);
                return;
            }
            foreach (var c in mp) Collect(c, parts, nested);
            return;
        }
        if (e is MimePart part && !IsAttachment(e))
        {
            if (parts.Plain == null && (e.ContentType.IsMimeType("text", "plain") || e.Headers[HeaderId.ContentType] == null) && (parts.Html == null || nested)) { parts.Plain = part; return; }
            if (parts.Html == null && e.ContentType.IsMimeType("text", "html") && (parts.Plain == null || nested)) { parts.Html = part; return; }
        }
        parts.Rest.Add(e);
    }

    static byte[] Content(MimePart part)
    {
        var ms = new MemoryStream();
        part.Content?.DecodeTo(ms);
        return ms.ToArray();
    }

    static Encoding Named(string name)
    {
        name = name.ToLowerInvariant();
        if (name is "utf8" or "unicode-1-1-utf-8") return Encoding.UTF8;
        if (name.StartsWith("cp") && int.TryParse(name.AsSpan(2).TrimStart('-'), out int cp)) return Encoding.GetEncoding(cp);
        if (name.StartsWith("iso8859")) name = "iso-8859" + name[7..];
        if (name == "iso-8859-8-i") name = "iso-8859-8";
        return Encoding.GetEncoding(name);
    }

    /// <summary>Text of a part and its code page, or page 0 when the bytes had to be reinterpreted.</summary>
    static (string Text, int Page) Decode(MimePart part)
    {
        var data = Content(part);
        var charset = part.ContentType.Charset?.Trim('"', ' ', '\'');
        try
        {
            if (!string.IsNullOrEmpty(charset))
            {
                var enc = Named(charset);
                var strict = Encoding.GetEncoding(enc.CodePage, EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback);
                return (strict.GetString(data), enc.CodePage);
            }
        }
        catch (Exception e) when (e is ArgumentException or NotSupportedException) { } // wrong or unknown label (DecoderFallbackException included)
        if (System.Text.Unicode.Utf8.IsValid(data)) return (Encoding.UTF8.GetString(data), charset is null or "" && !data.AsSpan().ContainsAnyInRange((byte)0x80, (byte)0xFF) ? 65001 : 0);
        return (Encoding.GetEncoding(1252).GetString(data), 0);
    }

    static string HtmlToText(string html)
    {
        var sb = new StringBuilder();
        var t = new MimeKit.Text.HtmlTokenizer(new StringReader(html));
        int hidden = 0;
        while (t.ReadNextToken(out var token))
        {
            if (token is MimeKit.Text.HtmlTagToken tag)
            {
                if (tag.Name is "style" or "script" or "title" && !tag.IsEmptyElement) hidden = Math.Max(0, hidden + (tag.IsEndTag ? -1 : 1));
                else if (tag.Name is "br" || tag.IsEndTag && tag.Name is "p" or "div" or "tr" or "li" or "h1" or "h2" or "h3") sb.Append("\r\n");
                else if (tag.IsEndTag && tag.Name is "td" or "th") sb.Append('\t');
            }
            else if (hidden == 0 && token.Kind == MimeKit.Text.HtmlTokenKind.Data)
                sb.Append(System.Text.RegularExpressions.Regex.Replace(((MimeKit.Text.HtmlDataToken)token).Data, @"[ \t\r\n]+", " "));
        }
        return System.Text.RegularExpressions.Regex.Replace(sb.ToString().Replace('\u00A0', ' '), @"(\r\n *){3,}", "\r\n\r\n").Trim();
    }

    static MapiAttachment Attachment(MimeEntity e, ref int unnamed, List<string> warnings)
    {
        string name = e.ContentDisposition?.FileName ?? e.ContentType.Name ?? "";
        name = name.Replace('\0', ' ').Split('/', '\\')[^1].Trim();
        var a = new MapiAttachment();
        // Our own writer stores messages as an opaque part, so accept both shapes.
        byte[]? message = null;
        if (e is MessagePart { Message: not null } mp)
        {
            var ms = new MemoryStream();
            mp.Message.WriteTo(ms);
            message = ms.ToArray();
        }
        if (message != null)
        {
            a.Embedded = Convert(message, null, true);
            warnings.AddRange(a.Embedded.Warnings);
            a.Props.Set(P.AttachMethod, 5);
            a.Props.Set(P.RenderingPosition, -1);
            a.Props.Set(P.DisplayName, a.Embedded.Subject != "" ? a.Embedded.Subject : name != "" ? name : "Mensagem");
            a.Props.Set(P.AttachMime, "message/rfc822");
        }
        else
        {
            byte[] data;
            if (e is MimePart part) data = Content(part);
            else { var ms = new MemoryStream(); e.WriteTo(ms, true); data = ms.ToArray(); }
            if (name == "") name = $"anexo{(++unnamed == 1 ? "" : unnamed)}{(MimeTypes.TryGetExtension(e.ContentType.MimeType, out var ext) ? ext : ".bin")}";
            a.Open = () => new MemoryStream(data, false);
            Describe(a, name, e.ContentType.MimeType);
            a.IsOle = e.Headers[PropBlob.PartHeader]?.Trim() == "ole";
            if (a.IsOle) a.Props.Set(P.AttachMethod, 6);
        }
        a.Props.Set(P.AttachContentId, e.ContentId);
        a.Props.Set(P.AttachContentLocation, e.ContentLocation?.OriginalString);
        if (e.ContentDisposition?.CreationDate is { } c && c.Year > 1601) a.Props.Set(P.CreationTime, c.UtcDateTime);
        if (e.ContentDisposition?.ModificationDate is { } w && w.Year > 1601) a.Props.Set(P.LastModified, w.UtcDateTime);
        if (PropBlob.Decode(e.Headers[PropBlob.Header]) is { } bag)
            foreach (var (k, v) in bag.Items)
                if (k.Name != null || k.Id != P.AttachMethod) a.Props.Items[k] = v;
        return a;
    }
}
