using System.Text;
using System.Text.RegularExpressions;
using MimeKit;
using PstMbox.Conversion;
using PstMbox.Mapi;
using PstMbox.Mbox;
using PstMbox.Mime;
using PstMbox.Pst;

namespace PstMbox.Tests;

public class ConversionTests : TempTest
{
    [Theory]
    [InlineData("simples\r\n")]
    [InlineData("sem quebra final")]
    [InlineData("From início\r\n>From citado\r\n\r\nFrom - outra\r\nTeste: x\r\n")]
    [InlineData("çãé € 日本 😀\r\n\r\n\r\n")]
    [InlineData("só\nLF\ne\rCR")]
    [InlineData(".\r\n..\r\n   espaços no fim   \r\n\t\r\n")]
    [InlineData("")]
    public void Plain_body_is_identical_after_round_trip(string body)
    {
        var got = RoundTrip(Mail("Assunto", body), out _);
        Assert.Equal(body, got.Props.GetString(P.Body) ?? "");
    }

    [Fact]
    public void Html_attachments_and_nested_message_round_trip()
    {
        var html = Encoding.GetEncoding(1252).GetBytes("<html><body>Olá <b>ção</b> <img src=\"cid:img@x\"></body></html>");
        var inner = Mail("Interna", "dentro");
        inner.Attachments.Add(File("i.txt", Noise(999)));
        inner.Recipients.Add(To("X", "x@example.com"));
        var m = Mail("RE: Relatório – 日本");
        m.Props.Set(P.Html, html);
        m.Props.Set(P.InternetCpid, 1252);
        m.Recipients.AddRange([To("Maria, \"a\" <b>", "maria@example.com"), To("Zé", "ze@example.com", 2), To("Oculto", "bcc@example.com", 3)]);
        m.Attachments.AddRange([File("foto.png", Noise(300), "img@x"), File("relatório ç; final.pdf", Noise(100_000))]);
        var nested = new MapiAttachment { Embedded = inner };
        nested.Props.Set(P.AttachMethod, 5);
        m.Attachments.Add(nested);

        var got = RoundTrip(m, out _);
        Assert.Equal("RE: Relatório – 日本", got.Subject);
        Assert.Equal(html, got.Props.GetBinary(P.Html));
        Assert.Equal(1252, got.Props.GetInt(P.InternetCpid));
        Assert.Equal([("Maria, \"a\" <b>", "maria@example.com", 1), ("Zé", "ze@example.com", 2), ("Oculto", "bcc@example.com", 3)],
            got.Recipients.Select(r => (r.GetString(P.DisplayName)!, r.GetString(P.EmailAddress)!, r.GetInt(P.RecipientType)!.Value)));
        var files = got.Attachments.Where(a => a.Open != null).ToDictionary(a => a.Props.GetString(P.AttachLongName)!);
        Assert.Equal(Noise(300), Bytes(files["foto.png"]));
        Assert.Equal("img@x", files["foto.png"].Props.GetString(P.AttachContentId));
        Assert.Equal(Noise(100_000), Bytes(files["relatório ç; final.pdf"]));
        var e = got.Attachments.Single(a => a.Embedded != null).Embedded!;
        Assert.Equal("Interna", e.Subject);
        Assert.Equal("dentro", e.Props.GetString(P.Body));
        Assert.Equal(Noise(999), Bytes(e.Attachments.Single()));
    }

    [Fact]
    public void Folders_names_order_and_empties_are_kept()
    {
        string[] names = ["Caixa de Entrada", "A/B: \"c\" <d>|e?*\\", "CON", ".oculta", "#tag", "fim~", "ponto.", "x.msf", "y.sbd", "dados.dat", "conta.mbox", "IGUAL", "igual ", "日本", "Vazia", new string('n', 180)];
        using (var w = new PstWriter(At("p.pst"), "P", "Itens Excluídos"))
        {
            foreach (var n in names)
            {
                var f = w.AddFolder(w.Top, n);
                if (n == "Vazia") continue;
                w.AddMessage(f, Mail("em " + n));
                w.AddMessage(w.AddFolder(f, "Sub"), Mail("sub de " + n));
            }
            w.AddMessage(w.DeletedItems, Mail("lixo"));
            w.Complete();
        }
        var a = Export(At("p.pst"), "out");
        Assert.True(a.Success);
        var b = Import("out", "q.pst");
        Assert.True(b.Success);
        Assert.Equal(a.Converted, b.Converted);
        using var r = new PstReader(At("q.pst"));
        var top = r.Root.Children.ToDictionary(f => f.Name);
        Assert.Equal(names.Append("Itens Excluídos").Order(StringComparer.Ordinal), top.Keys.Order(StringComparer.Ordinal));
        foreach (var n in names.Where(n => n != "Vazia"))
        {
            Assert.Equal("em " + n, r.ReadMessage(top[n].Messages.Single()).Subject);
            Assert.Equal("sub de " + n, r.ReadMessage(top[n].Children.Single().Messages.Single()).Subject);
        }
        Assert.Equal(Trash(r), top["Itens Excluídos"].Id);
        Assert.Single(top["Itens Excluídos"].Messages);
    }

    [Fact]
    public void Flags_tags_and_outlook_properties_round_trip()
    {
        var m = Mail("estado");
        m.Props.Set(P.MessageFlags, 0);
        m.Props.Set(P.LastVerb, 103);
        m.Props.Set(P.FlagStatus, 2);
        m.Props.Set(P.Importance, 2);
        m.Props.Set(PropName.Keywords, ["Categoria Vermelha", "Ação"]);
        m.Props.Set((PropSets.Common, 0x8530), "Acompanhar");
        var got = RoundTrip(m, out var mbox).Props;
        Assert.Contains("X-Mozilla-Status: 0006", mbox); // replied + starred, unread
        Assert.Contains("X-Mozilla-Keys: categoria_vermelha ", mbox);
        Assert.Equal(0, got.GetInt(P.MessageFlags) & 1);
        Assert.Equal(103, got.GetInt(P.LastVerb));
        Assert.Equal(2, got.GetInt(P.FlagStatus));
        Assert.Equal(2, got.GetInt(P.Importance));
        Assert.Equal(["Categoria Vermelha", "Ação"], got.GetStrings(PropName.Keywords));
        Assert.Equal("Acompanhar", got.GetString((PropSets.Common, 0x8530)));
    }

    [Fact]
    public void Original_headers_are_preserved()
    {
        var headers = "Received: from a (a [1.2.3.4])\r\n\tby b; Tue, 5 Mar 2024 11:30:00 -0300\r\nDKIM-Signature: v=1; a=rsa-sha256;\r\n b=abc\r\nFrom: \"J\" <joao@example.com>\r\nSubject: x\r\nX-Custom: ação\r\nMessage-ID: <1@x>\r\nContent-Type: text/plain\r\n\r\n";
        var m = Mail("x");
        m.Props.Set(P.TransportHeaders, headers);
        var got = RoundTrip(m, out var mbox);
        foreach (var h in new[] { "Received: from a (a [1.2.3.4])\r\n\tby b; Tue, 5 Mar 2024 11:30:00 -0300", "DKIM-Signature: v=1; a=rsa-sha256;\r\n b=abc", "X-Custom: ação" })
        {
            Assert.Contains(h, mbox);
            Assert.Contains(h, got.Props.GetString(P.TransportHeaders));
        }
        Assert.Single(System.Text.RegularExpressions.Regex.Matches(mbox, "(?m)^Subject:"));
        Assert.DoesNotContain("X-PstMbox", got.Props.GetString(P.TransportHeaders));
    }

    [Fact]
    public void Exchange_recipients_keep_their_address_book_entry()
    {
        const string dn = "/o=Empresa/ou=Grupo/cn=Recipients/cn=ana";
        byte[] entry = [0, 0, 0, 0, 0xDC, 0xA7, 0x40, 0xC8, 0xC0, 0x42, 0x10, 0x1A, 0xB4, 0xB9, 0x08, 0x00, 0x2B, 0x2F, 0xE1, 0x82, 1, 0, 0, 0, 0, 0, 0, 0, .. Encoding.ASCII.GetBytes(dn), 0];
        var m = Mail("interno");
        foreach (var smtp in (string?[])["ana@example.com", null])
        {
            var r = To("Ana", dn);
            r.Set(P.AddrType, "EX");
            r.Set(P.EntryId, entry);
            r.Set(P.RecordKey, entry);
            r.Set(P.SmtpAddress, smtp);
            m.Recipients.Add(r);
        }
        var back = RoundTrip(m, out var mbox);
        Assert.Contains("Ana <ana@example.com>", mbox);
        Assert.Contains("<IMCEAEX-_o+3DEmpresa_ou+3DGrupo_cn+3DRecipients_cn+3Dana@exchange.invalid>", mbox);
        Assert.All(back.Recipients, r => Assert.Equal((dn, "EX"), (r.GetString(P.EmailAddress), r.GetString(P.AddrType))));
        Assert.All(back.Recipients, r => Assert.Equal(entry, r.GetBinary(P.EntryId)));
        Assert.All(back.Recipients, r => Assert.Equal(entry, r.GetBinary(P.RecordKey)));
    }

    [Fact]
    public void Recipients_do_not_depend_on_how_the_header_is_understood()
    {
        // Seen in a real file: the address header is broken and the recipient table does not match it.
        var m = Mail("quebrado");
        m.Props.Set(P.TransportHeaders, "From: Ana <ana@example.com>\r\nTo: Watson, Kimberly\r\n\t</O=EMPRESA/CN=Kwatson>\r\nSubject: quebrado\r\n\r\n");
        foreach (var name in (string[])["Watson", "Kimberly", "Outro"]) m.Recipients.Add(To(name, name.ToLowerInvariant() + "@example.com"));
        Assert.Equal(["Watson", "Kimberly", "Outro"], RoundTrip(m, out var mbox).Recipients.Select(r => r.GetString(P.DisplayName)!));

        // Refolded by another program: still the same people. Addressed to somebody else: not anymore.
        string raw = mbox[(mbox.IndexOf('\n') + 1)..];
        Assert.Equal(3, MimeToMapi.Convert(Encoding.UTF8.GetBytes(raw.Replace("Watson, Kimberly\r\n\t<", "Watson,\r\n Kimberly <"))).Recipients.Count);
        Assert.Equal("Rui", Assert.Single(MimeToMapi.Convert(Encoding.UTF8.GetBytes(raw.Replace("To: Watson, Kimberly\r\n\t</O=EMPRESA/CN=Kwatson>", "To: Rui <rui@example.com>"))).Recipients).GetString(P.DisplayName));
    }

    [Fact]
    public void Contact_and_appointment_round_trip_and_export()
    {
        var c = Mail("Ana Silva", "nota", "IPM.Contact");
        c.Props.Set(P.DisplayName, "Ana Silva");
        c.Props.Set(0x3A11, "Silva");
        c.Props.Set(0x3A06, "Ana");
        c.Props.Set(0x3A1C, "+55 15 99999-0000");
        c.Props.Set((PropSets.Address, 0x8083), "ana@example.com");
        var ap = Mail("Reunião; às 10", "pauta", "IPM.Appointment");
        ap.Props.Set((PropSets.Appointment, 0x820D), When);
        ap.Props.Set((PropSets.Appointment, 0x820E), When.AddHours(1));
        ap.Props.Set((PropSets.Appointment, 0x8208), "Sala 2");
        ap.Props.Set((PropSets.Appointment, 0x8216), WeeklyRecurrence());
        var report = Export(WritePst("pim.pst", ("Contatos", c), ("Agenda", ap)), "out");
        Assert.True(report.Success);
        var dir = Path.Combine(At("out"), "pim - contatos e agenda");
        var vcf = System.IO.File.ReadAllText(Path.Combine(dir, "Contatos.vcf"));
        Assert.Contains("N:Silva;Ana;;;\r\n", vcf);
        Assert.Contains("EMAIL;TYPE=INTERNET,PREF:ana@example.com\r\n", vcf);
        Assert.Contains("TEL;TYPE=CELL,VOICE:+55 15 99999-0000\r\n", vcf);
        var ics = System.IO.File.ReadAllText(Path.Combine(dir, "Agenda.ics"));
        Assert.Contains("SUMMARY:Reunião\\; às 10\r\n", ics);
        Assert.Contains("RRULE:FREQ=WEEKLY;INTERVAL=2;BYDAY=MO,WE;COUNT=5\r\n", ics);
        Assert.Contains("DTSTART:20240304T100000\r\n", ics);
        Assert.Contains("EXDATE:20240306T100000\r\n", ics);

        Assert.True(Import("out", "volta.pst").Success);
        using var r = new PstReader(At("volta.pst"));
        var got = r.ReadMessage(r.Root.SelfAndDescendants().Single(f => f.Name == "Contatos").Messages.Single());
        Assert.Equal("IPM.Contact", got.Class);
        Assert.Equal("ana@example.com", got.Props.GetString((PropSets.Address, 0x8083)));
        Assert.Empty(got.Attachments); // the generated .vcf is not turned into an attachment
        got = r.ReadMessage(r.Root.SelfAndDescendants().Single(f => f.Name == "Agenda").Messages.Single());
        Assert.Equal(When, got.Props.GetTime((PropSets.Appointment, 0x820D)));
        Assert.Equal(WeeklyRecurrence(), got.Props.GetBinary((PropSets.Appointment, 0x8216)));
    }

    static byte[] WeeklyRecurrence()
    {
        static uint Min(DateTime d) => (uint)(d - new DateTime(1601, 1, 1)).TotalMinutes;
        var ms = new MemoryStream();
        var w = new BinaryWriter(ms);
        foreach (ushort v in new ushort[] { 0x3004, 0x3004, 0x200B, 1, 0 }) w.Write(v);
        foreach (uint v in new uint[] { 0, 2, 0, 0b0001010, 0x2022, 5, 0, 1, Min(new(2024, 3, 6)), 0, Min(new(2024, 3, 4)), Min(new(2024, 5, 1)), 0x3006, 0x3009, 600, 660 }) w.Write(v);
        w.Write((ushort)0);
        w.Write(0u);
        return ms.ToArray();
    }

    [Fact]
    public void Clear_signed_smime_keeps_signed_bytes()
    {
        const string body = "This is a signed message\r\n\r\n--b1\r\nContent-Type: text/plain; charset=utf-8\r\n\r\nassinado  \r\ncom espaços\r\n--b1\r\nContent-Type: application/pkcs7-signature; name=smime.p7s\r\nContent-Transfer-Encoding: base64\r\n\r\nAAEC\r\n--b1--\r\n";
        const string type = "Content-Type: multipart/signed; protocol=\"application/pkcs7-signature\"; micalg=sha256; boundary=b1\r\n";
        var m = ImportOne("From - Tue Mar 05 11:30:00 2024\r\nX-Mozilla-Status: 0001\r\nFrom: a@example.com\r\nSubject: s\r\nMIME-Version: 1.0\r\n" + type + "\r\n" + body + "\r\n");
        Assert.Equal("IPM.Note.SMIME.MultipartSigned", m.Class);
        Assert.Equal(type + "\r\n" + body, Encoding.UTF8.GetString(Bytes(m.Attachments.Single())));
        Assert.True(Export(At("x.pst"), "out").Success);
        Assert.Contains(type + "\r\n" + body, System.IO.File.ReadAllText(Path.Combine(At("out"), "x.sbd", "Inbox")));
    }

    [Fact]
    public void Encapsulated_html_is_recovered_from_rtf()
    {
        var rtf = "{\\rtf1\\ansi\\ansicpg1252\\fromhtml1 \\deff0{\\fonttbl{\\f0\\fswiss Arial;}{\\f1\\fcharset204 Arial;}}{\\*\\htmltag19 <html>}{\\*\\htmltag64 <p>}\\htmlrtf {\\htmlrtf0 Ol\\'e1 \\{x\\} \\u8364?{\\f1 \\'cf}{\\*\\htmltag72 </p>}\\htmlrtf }\\htmlrtf0 {\\*\\htmltag27 </html>}}";
        var m = Mail("rtf", null);
        m.Props.Set(P.RtfCompressed, Rtf.Wrap(Encoding.Latin1.GetBytes(rtf)));
        var got = RoundTrip(m, out _);
        Assert.Equal("<html><p>Olá {x} €П</p></html>", Encoding.UTF8.GetString(got.Props.GetBinary(P.Html)!));
    }

    [Fact]
    public void Real_rtf_is_kept_and_rendered()
    {
        var rtf = Encoding.ASCII.GetBytes("{\\rtf1\\ansi{\\fonttbl{\\f0 Arial;}}\\f0 Texto \\b forte\\b0\\par}");
        var m = Mail("rtf", null);
        m.Props.Set(P.RtfCompressed, Rtf.Wrap(rtf));
        var got = RoundTrip(m, out var mbox);
        Assert.Contains("Content-Type: text/html", mbox);
        Assert.Equal(rtf, Rtf.Decompress(got.Props.GetBinary(P.RtfCompressed)!));
        Assert.Empty(got.Attachments);
    }

    [Fact]
    public void Decompresses_the_documented_lzfu_samples()
    {
        // [MS-OXRTFCP] 3.1 and 3.2
        Assert.Equal("{\\rtf1\\ansi\\ansicpg1252\\pard hello world}\r\n", Encoding.ASCII.GetString(Rtf.Decompress(System.Convert.FromHexString("2d0000002b0000004c5a4675f1c5c7a703000a007263706731323542320af32068656c090020627705b06c647d0a800fa0"))!));
        Assert.Equal("{\\rtf1 WXYZWXYZWXYZWXYZWXYZ}", Encoding.ASCII.GetString(Rtf.Decompress(System.Convert.FromHexString("1a0000001c0000004c5a4675e2d44b51410004205758595a0d6e7d010eb0"))!));
    }

    [Fact]
    public void Separator_quoting_does_not_depend_on_how_the_text_arrives()
    {
        string[] pieces = ["From ", ">From ", ">", "F", "Fro", "m ", " ", "a", "\r\n", "\r", "\n", new string('x', 70_000)];
        for (int seed = 0; seed < 300; seed++)
        {
            var rnd = new Random(seed);
            var text = string.Concat(Enumerable.Range(0, rnd.Next(60)).Select(_ => pieces[rnd.Next(rnd.Next(20) == 0 ? 12 : 11)]));
            var output = new MemoryStream();
            using (var w = new MboxWriter(output))
                w.Add(When, MozFlags.None, [], s =>
                {
                    var data = Encoding.ASCII.GetBytes(text).AsSpan();
                    while (data.Length > 0)
                    {
                        int n = Math.Min(data.Length, rnd.Next(4) == 0 ? rnd.Next(1, 100_000) : rnd.Next(1, 9));
                        s.Write(data[..n]);
                        data = data[n..];
                    }
                });
            var lines = Regex.Split(text, "\r\n|\r|\n");
            if (lines[^1] == "") lines = lines[..^1];
            var expected = string.Concat(lines.Select(l => (Regex.IsMatch(l, "^>*From ") ? ">" : "") + l + "\r\n")) + "\r\n";
            Assert.Equal(expected, Encoding.ASCII.GetString(output.ToArray()).Split("\r\n", 5)[4]);
        }
    }

    [Fact]
    public void Mbox_with_every_separator_style()
    {
        Mbox("in/Inbox", """
            From - Tue Mar 05 11:30:00 2024
            X-Mozilla-Status: 0001
            Subject: um

            corpo
            From aqui não é separador
            >From quoted

            From alguém sem data

            From: isto é texto
            From 
            X-Mozilla-Status: 0000
            Subject: dois

            corpo 2

            From fulano@example.com Tue Mar  5 11:30:00 2024 -0300
            Subject: tres

            corpo 3

            From - Tue Mar 05 11:30:00 2024
            X-Mozilla-Status: 0009
            Subject: excluida

            apagada
            """.Replace("From: isto é texto\r\nFrom ", "From: isto é texto\r\n\r\nFrom ").Replace("From: isto é texto\nFrom ", "From: isto é texto\n\nFrom "));
        var report = Import("in", "a.pst");
        Assert.True(report.Success);
        Assert.Contains("1 mensagem já excluída no", report.Folders.Single().Note);
        using var r = new PstReader(At("a.pst"));
        var ms = r.Root.SelfAndDescendants().Single(f => f.Name == "Inbox").Messages.ConvertAll(r.ReadMessage);
        Assert.Equal(["um", "dois", "tres"], ms.Select(m => m.Subject));
        Assert.Equal([1, 0, 0], ms.Select(m => m.Props.GetInt(P.MessageFlags)!.Value & 1));
        Assert.Contains("From aqui não é separador\r\nFrom quoted\r\n\r\nFrom alguém sem data\r\n\r\nFrom: isto é texto", ms[0].Props.GetString(P.Body));
        Assert.Equal(4, Import("in", "b.pst", new() { IncludeDeleted = true }).Converted);
    }

    [Theory]
    [InlineData("Content-Type: text/plain; charset=utf-8", "\xE7\xE3o")] // wrong label: really latin
    [InlineData("Content-Type: text/plain; charset=nao-existe", "\xE7\xE3o")]
    [InlineData("Content-Type: text/plain; charset=iso-8859-1", "\xE7\xE3o")]
    [InlineData("X-Nada: 1", "\xE7\xE3o")]
    public void Wrongly_labelled_text_is_not_lost(string header, string latin)
    {
        Directory.CreateDirectory(At("in"));
        System.IO.File.WriteAllBytes(At("in/Inbox"), Encoding.Latin1.GetBytes($"From - Tue Mar 05 11:30:00 2024\r\nSubject: c\r\n{header}\r\n\r\n{latin}\r\n"));
        Assert.True(Import("in", "c.pst").Success);
        using var r = new PstReader(At("c.pst"));
        Assert.Equal("ção", r.ReadMessage(r.Root.SelfAndDescendants().Single(f => f.Name == "Inbox").Messages.Single()).Props.GetString(P.Body)!.TrimEnd());
    }

    [Fact]
    public void Extra_text_parts_become_attachments()
    {
        var m = ImportOne("From - Tue Mar 05 11:30:00 2024\r\nSubject: partes\r\nMIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=b\r\n\r\n--b\r\nContent-Type: text/plain\r\n\r\nprincipal\r\n--b\r\nContent-Type: text/plain\r\n\r\nrodape\r\n--b\r\nContent-Type: text/calendar\r\n\r\nBEGIN:VCALENDAR\r\n--b--\r\n");
        Assert.Equal("principal", m.Props.GetString(P.Body));
        Assert.Equal(["rodape", "BEGIN:VCALENDAR"], m.Attachments.Select(a => Encoding.ASCII.GetString(Bytes(a))));
    }

    [Fact]
    public void Forged_private_header_cannot_restore_remote_paths()
    {
        var evil = new PropBag();
        evil.Set((PropSets.Common, 0x851F), "\\\\atacante\\share\\som.wav");
        evil.Set((PropSets.Common, 0x851C), true);
        evil.Set(P.AttachLongPath, "\\\\atacante\\x");
        evil.Set((PropSets.Common, 0x8530), "ok");
        var bag = PropBlob.Decode(PropBlob.Encode(evil))!;
        Assert.Equal("ok", Assert.Single(bag.Items).Value.Data is var d ? Encoding.Unicode.GetString(d) : "");
        foreach (var junk in new[] { "", "!!!", "AAAA", System.Convert.ToBase64String(Noise(500)) }) Assert.Null(PropBlob.Decode(junk));
    }

    [Fact]
    public void Output_is_valid_mime_and_plain_ascii_safe()
    {
        var m = Mail("Olá");
        m.Attachments.Add(File("a.bin", Noise(5000)));
        m.Recipients.Add(To("Exchange", "/O=ORG/OU=GRUPO/CN=RECIPIENTS/CN=FULANO"));
        using var r = new PstReader(WritePst("v.pst", ("P", m)));
        var ms = new MemoryStream();
        new MapiToMime(false).Write(r.ReadMessage(r.Root.SelfAndDescendants().Single(f => f.Name == "P").Messages.Single()), ms);
        ms.Position = 0;
        var mime = MimeMessage.Load(ms);
        Assert.Equal("Olá", mime.Subject);
        Assert.Equal(When.AddSeconds(-7), mime.Date.UtcDateTime);
        Assert.Contains("@exchange.invalid", mime.To.Mailboxes.Single().Address);
        Assert.Equal("Exchange", mime.To.Mailboxes.Single().Name);
        Assert.Single(mime.Attachments);
        Assert.DoesNotContain(mime.Headers, h => h.Field.StartsWith("X-PstMbox"));
    }

    [Fact]
    public void Never_overwrites_and_leaves_nothing_behind_when_cancelled()
    {
        var pst = WritePst("c.pst", [.. Enumerable.Range(0, 50).Select(i => ("P", Mail("m" + i)))]);
        Assert.Equal(At("out") + Path.DirectorySeparatorChar + "c", Export(pst, "out").Output);
        Assert.EndsWith("c (2)", Export(pst, "out").Output);
        Assert.Throws<IOException>(() => Import("out", "c.pst"));
        using var cancelled = new CancellationTokenSource();
        cancelled.Cancel();
        using var r = new PstReader(pst);
        Assert.Throws<OperationCanceledException>(() => new PstToMbox(new()).Run(r, At("vazio"), cancel: cancelled.Token));
        Assert.Empty(Directory.EnumerateFileSystemEntries(At("vazio")));
        Assert.Throws<OperationCanceledException>(() => new MboxToPst(new()).Run(MailTree.Scan(At("out")), "", At("n.pst"), "n", cancel: cancelled.Token));
        Assert.False(System.IO.File.Exists(At("n.pst")) || System.IO.File.Exists(At("n.pst.partial")));
    }

    [Fact]
    public void Only_selected_folders_are_exported()
    {
        var pst = WritePst("s.pst", ("A", Mail("a")), ("B|C", Mail("c")), ("B", Mail("b")));
        using var r = new PstReader(pst);
        var c = r.Root.SelfAndDescendants().Single(f => f.Name == "C");
        var report = new PstToMbox(new()).Run(r, At("out"), new HashSet<uint> { c.Id });
        Assert.Equal(1, report.Converted);
        Assert.False(System.IO.File.Exists(Path.Combine(At("out"), "s.sbd", "A")));
        Assert.Equal(0, new FileInfo(Path.Combine(At("out"), "s.sbd", "B")).Length);
        Assert.True(new FileInfo(Path.Combine(At("out"), "s.sbd", "B.sbd", "C")).Length > 0);
    }

    /// <summary>The samples were written by Microsoft's own PST provider and hold every kind of item.</summary>
    [Theory]
    [InlineData("provider-unicode.pst", PstFormat.Unicode)]
    [InlineData("provider-ansi.pst", PstFormat.Ansi)] // Outlook 97 to 2002
    public void Genuine_items_of_every_kind_keep_all_their_properties(string sample, PstFormat format)
    {
        using (var r = new PstReader(Sample(sample))) { Assert.Equal(format, r.Format); Assert.Empty(r.Warnings); }
        Assert.True(Export(At(sample), "out").Success);
        Assert.True(Import("out", "back.pst").Success);
        Dictionary<string, PropBag> before = Everything(At(sample)), after = Everything(At("back.pst"));
        int[] computed = [P.MessageSize, P.AttachSize, P.LtpRowId, P.LtpRowVer, 0x6635, 0x6636]; // sizes, row numbers and hidden item counts of each file
        var changed = from item in before
                      from p in item.Value.Items
                      where p.Key.Name != null || !computed.Contains(p.Key.Id)
                      where !(after.TryGetValue(item.Key, out var x) && x.Items.TryGetValue(p.Key, out var v) && v.Type == p.Value.Type && v.Data.AsSpan().SequenceEqual(p.Value.Data))
                      select $"{p.Key.Name?.Lid ?? p.Key.Id:X4} {item.Key}";
        Assert.Equal(
        [
            "1009 /Correio/RTF com HTML dentro#0", // replaced by the HTML it carried
            "3001 /", // name of the invisible top folder
            "3705 /Correio/Anexos especiais#0 > attachment 1", // a link: becomes a text file with the address
            "370D /Correio/Anexos especiais#0 > attachment 1",
            "851C /Correio/RE: Propriedades#0", // reminder sound (CVE-2023-23397)
            "851F /Correio/RE: Propriedades#0"
        ], changed.Order(StringComparer.Ordinal));

        // Outlook only opens an OLE object whose storage sits in this kind of node.
        using var back = new PstReader(At("back.pst"));
        Assert.Contains(back.Ndb.Nodes.Values, Storage);
        bool Storage(NodeRef n) => Nid.Type(n.Nid) == Nid.TypeStorage || back.Ndb.SubNodes(n.SubBid).Values.Any(Storage);
    }

    static Dictionary<string, PropBag> Everything(string pst)
    {
        using var r = new PstReader(pst);
        var all = new Dictionary<string, PropBag>();
        Folder(r.Root, "");
        return all;

        void Folder(PstFolder f, string at)
        {
            all[at + "/"] = f.Props;
            foreach (var same in f.Messages.Select(r.ReadMessage).GroupBy(m => m.Subject))
                foreach (var (i, m) in same.Index()) Item(m, $"{at}/{same.Key}#{i}");
            foreach (var c in f.Children) Folder(c, at + "/" + c.Name);
        }

        void Item(MapiMessage m, string at)
        {
            all[at] = m.Props;
            foreach (var (i, x) in m.Recipients.Index()) all[$"{at} > recipient {i}"] = x;
            foreach (var (i, x) in m.Attachments.Index())
            {
                all[$"{at} > attachment {i}"] = x.Props;
                if (x.Open != null) x.Props.Set(P.AttachData, Bytes(x));
                if (x.Embedded != null) Item(x.Embedded, $"{at} > message {i}");
            }
        }
    }
}
