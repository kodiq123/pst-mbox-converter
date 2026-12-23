using System.Globalization;
using System.Text;
using MimeKit;
using MimeKit.Utils;
using PstMbox.Mapi;

namespace PstMbox.Mime;

/// <summary>Renders an Outlook item as an Internet message.</summary>
public sealed class MapiToMime(bool keepOutlookProps)
{
    const int MaxHeaderBlob = 32 * 1024;

    static readonly FormatOptions Format = CreateFormat();
    static FormatOptions CreateFormat()
    {
        var f = FormatOptions.Default.Clone();
        f.NewLineFormat = NewLineFormat.Dos;
        return f;
    }

    /// <summary>Headers rebuilt with the new MIME structure, or private to this program and Thunderbird.</summary>
    static readonly HashSet<string> Rebuilt = new(StringComparer.OrdinalIgnoreCase)
    {
        "Content-Type", "Content-Transfer-Encoding", "Content-Disposition", "Content-ID", "Content-Location", "Content-Description", "Content-Language", "Content-Class", "MIME-Version",
        "X-Mozilla-Status", "X-Mozilla-Status2", "X-Mozilla-Keys", PropBlob.Header, PropBlob.RecipientHeader, PropBlob.PartHeader
    };

    public void Write(MapiMessage m, Stream output)
    {
        var headers = Headers(m, out bool damagedHeaders);
        string cls = m.Class;
        string? bigBlob = null;
        if (keepOutlookProps)
        {
            string blob = PropBlob.Encode(m.Props), people = m.Recipients.Count > 0 ? PropBlob.Encode(m.Recipients, PropBlob.Addressees(headers.Select(h => h.Name + ":" + h.Value))) : "";
            if (blob.Length + people.Length <= MaxHeaderBlob || IsSmime(m))
            {
                headers.Add((PropBlob.Header, Fold(blob)));
                if (people != "") headers.Add((PropBlob.RecipientHeader, Fold(people)));
            }
            else bigBlob = blob + "\r\n" + people;
        }

        foreach (var (name, value) in headers)
        {
            output.Write(Encoding.UTF8.GetBytes(name + ":" + (value.StartsWith(' ') || value.StartsWith('\t') || value.StartsWith("\r\n", StringComparison.Ordinal) ? "" : " ") + value + "\r\n"));
        }
        output.Write("MIME-Version: 1.0\r\n"u8);

        // The single attachment of a clear-signed message is the original MIME body; copying it keeps the signature valid.
        if (IsSmime(m) && WriteSmime(m, output)) return;

        var entity = Body(m, cls);
        var extras = new List<MimeEntity>();
        if (bigBlob != null) extras.Add(Private("outlook-props", "outlook-props.txt", Encoding.ASCII.GetBytes(bigBlob)));
        if (damagedHeaders) extras.Add(Private("headers", "cabecalhos-originais.txt", Encoding.UTF8.GetBytes(m.Props.GetString(P.TransportHeaders)!)));
        if (extras.Count > 0)
        {
            var mixed = entity as Multipart;
            if (mixed?.ContentType.MediaSubtype != "mixed") mixed = new Multipart("mixed") { entity };
            foreach (var e in extras) mixed!.Add(e);
            entity = mixed!;
        }
        entity.WriteTo(Format, output);
    }

    static MimePart Private(string kind, string name, byte[] data)
    {
        var part = new MimePart("application", "x-pstmbox") { Content = new MimeContent(new MemoryStream(data)), ContentTransferEncoding = ContentEncoding.Base64, ContentDisposition = new("attachment") { FileName = name } };
        part.Headers.Add(PropBlob.PartHeader, kind);
        return part;
    }

    static string Fold(string s)
    {
        var sb = new StringBuilder(s.Length + s.Length / 24);
        for (int i = 0; i < s.Length; i += 74) sb.Append(i == 0 ? "" : "\r\n ").Append(s, i, Math.Min(74, s.Length - i));
        return sb.ToString();
    }

    // ---- headers ----

    static List<(string Name, string Value)> Headers(MapiMessage m, out bool damaged)
    {
        var p = m.Props;
        damaged = false;
        var list = new List<(string Name, string Value)>();
        if (p.GetString(P.TransportHeaders) is { Length: > 0 } raw)
        {
            foreach (var line in raw.Split('\n'))
            {
                var l = line.TrimEnd('\r', '\0');
                if (l.Length > 0 && l[0] is ' ' or '\t' && list.Count > 0)
                {
                    // A fold made only of blanks would end the header block for some readers.
                    if (!string.IsNullOrWhiteSpace(l)) list[^1] = (list[^1].Name, list[^1].Value + "\r\n" + l);
                    continue;
                }
                int c = l.IndexOf(':');
                if (c > 0 && l.AsSpan(0, c).TrimEnd() is var name && name.IndexOfAnyExceptInRange('!', '~') < 0) list.Add((name.ToString(), l[(c + 1)..]));
                else if (!string.IsNullOrWhiteSpace(l) && !l.StartsWith("Microsoft Mail Internet Headers", StringComparison.OrdinalIgnoreCase)) damaged = true;
            }
            list.RemoveAll(h => Rebuilt.Contains(h.Name));
        }
        bool Missing(string n) => !list.Any(h => h.Name.Equals(n, StringComparison.OrdinalIgnoreCase));
        void Add(HeaderId id, string? value)
        {
            if (!string.IsNullOrWhiteSpace(value) && Missing(id.ToHeaderName())) list.Add((id.ToHeaderName(), new Header(Encoding.UTF8, id, OneLine(value)).RawValueText()));
        }
        void People(HeaderId id, IEnumerable<string> people)
        {
            var text = string.Join(",\r\n ", people);
            if (text.Length > 0 && Missing(id.ToHeaderName())) list.Add((id.ToHeaderName(), text));
        }

        var from = Mailbox(p.GetString(P.SentRepName) ?? p.GetString(P.SenderName), p.GetString(P.SentRepSmtp), p.GetString(P.SentRepEmail), p.GetString(P.SenderSmtp), p.GetString(P.SenderEmail));
        var sender = Mailbox(p.GetString(P.SenderName), p.GetString(P.SenderSmtp), p.GetString(P.SenderEmail));
        if (from != null) People(HeaderId.From, [from]);
        else if (sender != null) People(HeaderId.From, [sender]);
        bool sent = p.GetString(P.SenderEmail) is { Length: > 0 } se && p.GetString(P.SentRepEmail) is { Length: > 0 } re && !se.Equals(re, StringComparison.OrdinalIgnoreCase);
        if (sent && sender != null) People(HeaderId.Sender, [sender]);
        foreach (var (type, id) in new[] { (1, HeaderId.To), (2, HeaderId.Cc), (3, HeaderId.Bcc) })
            People(id, m.Recipients.Where(r => ((r.GetInt(P.RecipientType) ?? 1) & 0xF) == type)
                .Select(r => Mailbox(r.GetString(P.DisplayName), r.GetString(P.SmtpAddress), r.GetString(P.EmailAddress))).OfType<string>());
        Add(HeaderId.Subject, m.Subject);
        if (Missing("Date") && (p.GetTime(P.ClientSubmitTime) ?? p.GetTime(P.DeliveryTime) ?? p.GetTime(P.CreationTime) ?? p.GetTime(P.LastModified)) is { } date)
            list.Add(("Date", DateUtils.FormatDate(new DateTimeOffset(date).ToLocalTime())));
        void Raw(string name, string? value) { if (!string.IsNullOrWhiteSpace(value) && Missing(name)) list.Add((name, OneLine(value))); }
        Raw("Message-ID", p.GetString(P.InternetMessageId));
        Raw("In-Reply-To", p.GetString(P.InReplyTo));
        Raw("References", p.GetString(P.References));
        if (p.GetInt(P.Importance) is int imp && imp != 1)
        {
            Raw("Importance", imp == 2 ? "high" : "low");
            Raw("X-Priority", imp == 2 ? "1 (Highest)" : "5 (Lowest)");
        }
        if (p.GetInt(P.Sensitivity) is >= 1 and <= 3 and int s) Raw("Sensitivity", s switch { 1 => "Personal", 2 => "Private", _ => "Company-Confidential" });
        if (p.GetBool(P.ReadReceipt) == true) Raw("Disposition-Notification-To", from ?? sender);
        var categories = p.GetStrings(PropName.Keywords);
        if (categories.Count > 0) Add(HeaderId.Keywords, string.Join(", ", categories));
        return list;
    }

    static string OneLine(string s) => string.Join(" ", s.Split(['\r', '\n', '\0'], StringSplitOptions.RemoveEmptyEntries)).Trim();

    static string? Mailbox(string? name, params string?[] addresses)
    {
        string? address = addresses.FirstOrDefault(a => a != null && a.Contains('@') && !a.StartsWith('/')) ?? addresses.FirstOrDefault(a => !string.IsNullOrWhiteSpace(a));
        name = OneLine(name ?? "");
        if (string.IsNullOrWhiteSpace(address))
        {
            if (name == "") return null;
            address = name.Contains('@') ? name : "";
        }
        address = OneLine(address);
        if (!address.Contains('@')) // Exchange legacy address: encode it the way Exchange itself does.
            address = (address == "" ? "unknown" : "IMCEAEX-" + string.Concat(address.Select(c => char.IsAsciiLetterOrDigit(c) ? c.ToString() : c == '/' ? "_" : $"+{(int)c:X2}"))) + "@exchange.invalid";
        MailboxAddress box;
        try { box = new MailboxAddress(name, address); }
        catch (ParseException) { box = new MailboxAddress(name == "" ? address : $"{name} ({address})", "invalid-address@exchange.invalid"); }
        var list = new InternetAddressList { box };
        return list.ToString(Format, true).Replace("\r\n", "\n").Replace("\n", "");
    }

    // ---- S/MIME ----

    static bool IsSmime(MapiMessage m) => m.Class.StartsWith("IPM.Note.SMIME", StringComparison.OrdinalIgnoreCase) && m.Attachments.Count == 1 && m.Attachments[0].Open != null;

    static bool WriteSmime(MapiMessage m, Stream output)
    {
        using var s = m.Attachments[0].Open!();
        if (m.Class.Contains("MultipartSigned", StringComparison.OrdinalIgnoreCase))
        {
            var head = new byte[Math.Min(4096, s.Length)];
            s.ReadExactly(head);
            s.Position = 0;
            if (!Encoding.ASCII.GetString(head).Contains("Content-Type:", StringComparison.OrdinalIgnoreCase)) return false;
            s.CopyTo(output);
            return true;
        }
        var mime = m.Attachments[0].Props.GetString(P.AttachMime);
        var part = new MimePart(mime is { Length: > 0 } && ContentType.TryParse(mime, out var ct) ? ct : new ContentType("application", "pkcs7-mime"))
        {
            Content = new MimeContent(s),
            ContentTransferEncoding = ContentEncoding.Base64,
            ContentDisposition = new("attachment") { FileName = "smime.p7m" }
        };
        part.ContentType.Name ??= "smime.p7m";
        part.WriteTo(Format, output);
        return true;
    }

    // ---- body ----

    static string Charset(int cp, byte[] data)
    {
        if (cp == 20127 && data.AsSpan().IndexOfAnyInRange((byte)0x80, (byte)0xFF) >= 0) cp = 1252;
        try
        {
            if (cp > 0) return Encoding.GetEncoding(cp).WebName;
        }
        catch (Exception e) when (e is ArgumentException or NotSupportedException) { }
        return System.Text.Unicode.Utf8.IsValid(data) ? "utf-8" : "windows-1252";
    }

    static MimePart Text(string subtype, byte[] data, string charset)
    {
        var part = new MimePart("text", subtype) { Content = new MimeContent(new MemoryStream(data)) };
        part.ContentType.Charset = charset;
        // Base64 where a transport would otherwise touch the content: "From " lines (mbox) and unusual line breaks.
        bool fragile = data.AsSpan().IndexOf("\nFrom "u8) >= 0 || data.AsSpan().StartsWith("From "u8) || HasLoneBreak(data);
        if (fragile) part.ContentTransferEncoding = ContentEncoding.Base64;
        else
        {
            part.Prepare(EncodingConstraint.SevenBit);
            // A 7bit body always gains a final line break; quoted-printable can say there was none.
            if (part.ContentTransferEncoding is not ContentEncoding.Base64 && !data.AsSpan().EndsWith("\r\n"u8)) part.ContentTransferEncoding = ContentEncoding.QuotedPrintable;
        }
        return part;
    }

    static bool HasLoneBreak(ReadOnlySpan<byte> d)
    {
        for (int i = 0; i < d.Length; i++)
        {
            if (d[i] == '\r') { if (i + 1 >= d.Length || d[i + 1] != '\n') return true; i++; }
            else if (d[i] == '\n' || d[i] == 0) return true;
        }
        return false;
    }

    static MimePart Text(string subtype, string text) => Text(subtype, Encoding.UTF8.GetBytes(text), "utf-8");

    MimeEntity Body(MapiMessage m, string cls)
    {
        var p = m.Props;
        string? plain = p.GetString(P.Body);
        MimePart? html = null;
        byte[]? htmlBytes = p.GetBinary(P.Html);
        byte[]? rtf = null;
        if (htmlBytes is { Length: > 0 })
        {
            int cp = p.GetInt(P.InternetCpid) ?? 0;
            if (cp is 1200 or 1201) { htmlBytes = Encoding.Convert(Encoding.GetEncoding(cp), Encoding.UTF8, htmlBytes); cp = 65001; }
            html = Text("html", htmlBytes, Charset(cp, htmlBytes));
        }
        else if (p.GetString(P.Html) is { Length: > 0 } hs) html = Text("html", hs);
        else if (p.GetBinary(P.RtfCompressed) is { Length: > 16 } packed && Rtf.Decompress(packed) is { Length: > 0 } raw)
        {
            switch (Rtf.Kind(raw))
            {
                case Rtf.Source.Html: html = Text("html", Rtf.Extract(raw)); break;
                case Rtf.Source.Text: plain ??= Rtf.Extract(raw); break;
                default:
                    rtf = raw;
                    if (RtfToHtml(raw) is { } converted) html = Text("html", converted);
                    plain ??= Rtf.Extract(raw);
                    break;
            }
        }

        string? calendar = Pim.IsAppointment(cls) && Pim.Event(m) is { } ev ? Pim.Calendar(ev, cls.Contains("Request", StringComparison.OrdinalIgnoreCase) ? "REQUEST" : cls.Contains("Canceled", StringComparison.OrdinalIgnoreCase) ? "CANCEL" : cls.Contains("Resp", StringComparison.OrdinalIgnoreCase) ? "REPLY" : "PUBLISH")
            : Pim.IsTask(cls) ? Pim.Calendar(Pim.Todo(m), "PUBLISH") : null;

        var inline = new List<MimeEntity>();
        var attached = new List<MimeEntity>();
        string htmlText = html?.Content?.Stream is MemoryStream hm ? Encoding.Latin1.GetString(hm.ToArray()) : "";
        foreach (var a in m.Attachments)
        {
            var e = Attachment(a);
            string? cid = a.Props.GetString(P.AttachContentId)?.Trim('<', '>', ' ');
            if (!string.IsNullOrEmpty(cid) && e is MimePart mp)
            {
                try { mp.ContentId = cid; } catch (ArgumentException) { cid = null; }
                if (cid != null && (htmlText.Contains("cid:" + cid, StringComparison.OrdinalIgnoreCase) || htmlText.Contains("cid:" + Uri.EscapeDataString(cid), StringComparison.OrdinalIgnoreCase)))
                {
                    if (mp.ContentDisposition != null) mp.ContentDisposition.Disposition = "inline";
                    inline.Add(mp);
                    continue;
                }
            }
            attached.Add(e);
        }

        MimeEntity? rich = html;
        if (html != null && inline.Count > 0)
        {
            var related = new MultipartRelated { Root = html };
            foreach (var e in inline) related.Add(e);
            rich = related;
        }
        var views = new List<MimeEntity>();
        if (!string.IsNullOrEmpty(plain) || rich == null) views.Add(Text("plain", plain ?? ""));
        if (rich != null) views.Add(rich);
        if (calendar != null)
        {
            var part = Text("calendar", calendar);
            part.ContentType.Parameters["method"] = calendar.Split("METHOD:")[1].Split('\r')[0];
            part.Headers.Add(PropBlob.PartHeader, "derived");
            views.Add(part);
        }
        MimeEntity body = views[0];
        if (views.Count > 1)
        {
            var alternative = new MultipartAlternative();
            foreach (var v in views) alternative.Add(v);
            body = alternative;
        }
        if (rtf != null)
        {
            var part = new MimePart("application", "rtf") { Content = new MimeContent(new MemoryStream(rtf)), ContentTransferEncoding = ContentEncoding.Base64, ContentDisposition = new("attachment") { FileName = "mensagem-original.rtf" } };
            part.Headers.Add(PropBlob.PartHeader, "rtf");
            attached.Add(part);
        }
        if (Pim.IsContact(cls))
        {
            var part = Text("vcard", Pim.Contact(m));
            part.ContentDisposition = new("attachment") { FileName = SafeName(m.Subject, "contato") + ".vcf" };
            part.Headers.Add(PropBlob.PartHeader, "derived");
            attached.Add(part);
        }
        if (attached.Count == 0) return body;
        var mixed = new Multipart("mixed") { body };
        foreach (var e in attached) mixed.Add(e);
        return mixed;
    }

    static string SafeName(string s, string fallback)
    {
        s = string.Concat(s.Where(c => !char.IsControl(c) && !Path.GetInvalidFileNameChars().Contains(c))).Trim();
        return s == "" ? fallback : s.Length > 80 ? s[..80] : s;
    }

    static string? RtfToHtml(byte[] rtf)
    {
        try { return "<html><head><meta charset=\"utf-8\"></head><body>" + RtfPipe.Rtf.ToHtml(new RtfPipe.RtfSource(new StringReader(Encoding.Latin1.GetString(rtf)))) + "</body></html>"; }
        catch (Exception e) when (e is not OutOfMemoryException) { return null; } // third-party parser: the original RTF is attached anyway
    }

    MimeEntity Attachment(MapiAttachment a)
    {
        var p = a.Props;
        int method = p.GetInt(P.AttachMethod) ?? 1;
        string name = p.GetString(P.AttachLongName) is { Length: > 0 } l ? l : p.GetString(P.AttachFileName) is { Length: > 0 } s ? s : p.GetString(P.DisplayName) is { Length: > 0 } d ? d : "";
        MimePart part;
        if (a.Embedded != null)
        {
            var ms = new MemoryStream();
            Write(a.Embedded, ms);
            ms.Position = 0;
            // Written through MimePart so the nested message is copied byte for byte.
            part = new MimePart("message", "rfc822") { Content = new MimeContent(ms), ContentTransferEncoding = ContentEncoding.EightBit };
            name = SafeName(a.Embedded.Subject != "" ? a.Embedded.Subject : name, "mensagem") + ".eml";
        }
        else if (a.Open != null)
        {
            var mime = p.GetString(P.AttachMime);
            ContentType type = mime is { Length: > 0 } && ContentType.TryParse(mime, out var ct) && !ct.IsMimeType("message", "rfc822") && !ct.IsMimeType("multipart", "*") ? ct
                : ContentType.Parse(a.IsOle ? "application/x-ole-storage" : MimeTypes.GetMimeType(name == "" ? "x.bin" : name));
            type.Parameters.Remove("name");
            part = new MimePart(type) { Content = new MimeContent(a.Open()), ContentTransferEncoding = ContentEncoding.Base64 };
            if (a.IsOle && !Path.HasExtension(name)) name = SafeName(name, "objeto") + ".ole";
        }
        else
        {
            // Link to a file or cloud document: there is no content, keep the address.
            string target = p.GetString(P.AttachLongPath) ?? p.GetString(P.AttachPath) ?? "";
            part = Text("plain", $"Este anexo é um link, o conteúdo não estava na caixa de correio.\r\nNome: {name}\r\nEndereço: {target}\r\n");
            name = SafeName(name, "link") + ".txt";
        }
        if (name == "") name = "anexo" + (MimeTypes.TryGetExtension(part.ContentType.MimeType, out var ext) ? ext : ".bin");
        part.ContentDisposition = new("attachment") { FileName = name };
        if (part.ContentType.MediaType != "message") part.ContentType.Name = name;
        if (p.GetTime(P.CreationTime) is { } c) part.ContentDisposition.CreationDate = c;
        if (p.GetTime(P.LastModified) is { } w) part.ContentDisposition.ModificationDate = w;
        if (p.GetString(P.AttachContentLocation) is { Length: > 0 } loc && Uri.TryCreate(loc, UriKind.RelativeOrAbsolute, out var uri)) part.ContentLocation = uri;
        if (keepOutlookProps) part.Headers.Add(new Header(Encoding.ASCII, PropBlob.Header, "x").WithRaw(" " + Fold(PropBlob.Encode(p)) + "\r\n"));
        if (method == 6 || a.IsOle) part.Headers.Add(PropBlob.PartHeader, "ole");
        return part;
    }
}

static class HeaderExtensions
{
    /// <summary>Encoded header value without the trailing line break.</summary>
    public static string RawValueText(this Header h) => Encoding.ASCII.GetString(h.RawValue).TrimEnd('\r', '\n').Replace("\r\n", "\n").Replace("\n", "\r\n").TrimStart(' ');

    public static Header WithRaw(this Header h, string raw)
    {
        h.SetRawValue(Encoding.ASCII.GetBytes(raw));
        return h;
    }
}
