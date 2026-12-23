using System.IO.Compression;
using System.Text;
using PstMbox.Conversion;
using PstMbox.Mapi;
using PstMbox.Mbox;
using PstMbox.Pst;

namespace PstMbox.Tests;

/// <summary>Folders written by a real Thunderbird 162: an IMAP account and local folders, each as mbox and as maildir.</summary>
public class ThunderbirdTests : TempTest
{
    readonly string _imap, _local, _maildir;

    public ThunderbirdTests()
    {
        ZipFile.ExtractToDirectory(Path.Combine(AppContext.BaseDirectory, "fixtures", "thunderbird.zip"), At("tb"));
        _imap = Path.Combine(At("tb"), "ImapMail", "127.0.0.1");
        _local = Path.Combine(At("tb"), "Mail", "Local Folders");
        _maildir = Path.Combine(At("tb"), "Maildir");
    }

    ConversionReport Convert(string from, string to, ConversionOptions? o = null) => new MboxToPst(o ?? new()).Run(MailTree.Scan(from), from, At(to), "Correio");

    /// <summary>One line per folder: "path: subject flags [tags]; ...".</summary>
    string[] Contents(string pst)
    {
        using var r = new PstReader(At(pst));
        var lines = new List<string>();
        void Go(PstFolder f, string path)
        {
            if (path != "") lines.Add($"{path}: {string.Join("; ", f.Messages.Select(id => Line(r.ReadMessage(id))))}");
            foreach (var c in f.Children) Go(c, path + "/" + c.Name);
        }
        Go(r.Root, "");
        return [.. lines.Order(StringComparer.Ordinal)];

        static string Line(MapiMessage m)
        {
            var p = m.Props;
            var tags = p.GetStrings(PropName.Keywords);
            return m.Subject + ((p.GetInt(P.MessageFlags) & 1) == 0 ? " unread" : "") + (p.GetInt(P.FlagStatus) == 2 ? " star" : "")
                + p.GetInt(P.LastVerb) switch { 102 => " replied", 104 => " forwarded", _ => "" } + (tags.Count > 0 ? $" [{string.Join(", ", tags)}]" : "");
        }
    }

    [Fact]
    public void Imap_account_looks_like_it_does_in_Thunderbird()
    {
        // The mbox says every message is read, still holds the deleted ones and, because the index was once rebuilt, has two copies of the inbox.
        Assert.Equal(18, MboxReader.Read(Path.Combine(_imap, "INBOX")).Count());
        var report = Convert(_imap, "imap.pst");
        Assert.True(report.Success);
        Assert.Equal(2, report.OnServerOnly); // "Nota" was never downloaded
        Assert.Contains(report.Issues, i => i.Text.Contains("Nota: ação? P&D: 2 mensagens"));
        Assert.Equal(
        [
            "/Clientes/Nota: ação? P&D: ",
            "/Clientes/Vazia: ",
            "/Clientes: Cliente",
            "/INBOX: Lida star; Nao lida unread [Trabalho]; Com estrela star; Respondida replied; Encaminhada forwarded; Etiquetada [Importante, projeto]; Linha From; Lida depois",
            "/Itens Enviados: Enviada",
            "/Itens Excluídos: No lixo; Apagada depois",
            "/Lixo Eletrônico: Spam unread"
        ], Contents("imap.pst"));

        Assert.Equal("127.0.0.1", Assert.Single(MailTree.Scan(Path.GetDirectoryName(_imap)!).Children).Name);
        Assert.Equal(report.Converted + 11, Convert(_imap, "all.pst", new() { IncludeDeleted = true }).Converted);
    }

    [Fact]
    public void Imap_folder_name_survives_when_Thunderbird_overwrites_it()
    {
        // Seen in a profile copied to another directory: B0 is the "folderName" column.
        var msf = Path.Combine(_imap, "Clientes.sbd", "Notab403a6c1.msf");
        System.IO.File.AppendAllText(msf, "@$${B{@\n<(99=Notab403a6c1)>[1:^9F(^B0^99)]\n@$$}B}@\n");
        System.IO.File.Copy(msf, Path.Combine(_imap, "b403a6c1.msf")); // nothing but a hash
        Assert.Equal(2, MailTree.Scan(_imap).SelfAndDescendants().Count(f => f.Name == "Nota: ação? P&D" && f.OnServerOnly == 2));
    }

    [Fact]
    public void Local_folders_keep_names_flags_and_tags()
    {
        Assert.True(Convert(_local, "local.pst").Success);
        Assert.Equal(
        [
            "/Correio: Item 1; Item 2; Item 3; Item 4; Item 5; Item 6; Item 7; Item 8",
            "/Projetos: ação/2026?/Sub.pasta #1 日本: Item 1; Item 2; Item 3; Item 4; Item 5; Item 6",
            "/Projetos: ação/2026?: Item 1 unread; Item 2 star [Importante, projeto]; Item 3 star; Item 4 [Importante, projeto]; Item 5 replied; Item 6 forwarded; Item 8",
            "/Trash: ",
            "/Unsent Messages: ",
            "/Vazia: "
        ], Contents("local.pst"));
    }

    [Fact]
    public void Maildir_accounts_look_the_same()
    {
        var report = Convert(Path.Combine(_maildir, "Imap"), "imap.pst");
        Assert.True(report.Success);
        Assert.Equal(0, report.OnServerOnly);
        Assert.Equal(
        [
            "/Clientes/Nota: ação? P&D: Nota unread; Nota 2",
            "/Clientes/Vazia: ",
            "/Clientes: Cliente",
            "/INBOX: Lida star; Nao lida unread [Trabalho]; Com estrela star; Respondida replied; Encaminhada forwarded; Etiquetada [Importante, projeto]; Linha From; Lida depois",
            "/Itens Enviados: Enviada",
            "/Itens Excluídos: No lixo; Apagada depois",
            "/Lixo Eletrônico: Spam unread"
        ], Contents("imap.pst"));

        var local = Path.Combine(_maildir, "Local");
        Assert.Empty(Convert(local, "local.pst").Issues);
        Assert.Equal(
        [
            "/Projetos: ação/2026?/Sub.pasta #1 日本: Item 1; Item 2; Item 4; Item 5; Item 6",
            "/Projetos: ação/2026?: Item 1 unread; Item 2 star [Importante, projeto]; Item 3 star; Item 4 [Importante, projeto]; Item 5 replied; Item 6 forwarded; Item 8",
            "/Trash: Item 3",
            "/Unsent Messages: ",
            "/Vazia: "
        ], Contents("local.pst"));

        // A file that is gone from the disk was never "only on the server" in a local folder.
        System.IO.File.Delete(Directory.GetFiles(Path.Combine(local, "Trash", "cur")).Single());
        report = Convert(local, "gone.pst");
        Assert.Equal(0, report.OnServerOnly);
        Assert.Equal("Trash: 1 mensagem listada pelo Thunderbird não tem mais arquivo no disco.", Assert.Single(report.Issues).Text);
    }

    [Fact]
    public void Messages_newer_than_the_index_are_never_taken_for_deleted()
    {
        const string fresh = "From - Wed Dec 23 14:00:00 2026\r\nX-Mozilla-Status: 0000\r\nX-Mozilla-Status2: 00000000\r\nSubject: Nova\r\nMessage-ID: <nova@example.com>\r\n\r\nx\r\n\r\n";
        System.IO.File.AppendAllText(Path.Combine(_imap, "INBOX"), fresh);
        System.IO.File.AppendAllText(Path.Combine(_local, "Correio"), fresh);
        Convert(_imap, "i.pst");
        Convert(_local, "l.pst");
        Assert.EndsWith("Lida depois; Nova unread", Contents("i.pst").Single(l => l.StartsWith("/INBOX")));
        Assert.EndsWith("Item 8; Nova unread", Contents("l.pst").Single(l => l.StartsWith("/Correio")));
    }

    [Fact]
    public void A_damaged_index_never_hides_messages()
    {
        string mbox = Path.Combine(_imap, "INBOX"), msf = mbox + ".msf";
        var good = System.IO.File.ReadAllBytes(msf);
        var rnd = new Random(5);
        for (int i = 0; i < 150; i++)
        {
            var bad = i % 5 == 0 ? good[..rnd.Next(good.Length)] : (byte[])good.Clone();
            if (i % 5 != 0) for (int k = 0; k < 4; k++) bad[rnd.Next(bad.Length)] = (byte)rnd.Next(32, 127);
            System.IO.File.WriteAllBytes(msf, bad);
            Assert.True(Convert(mbox, $"{i}.pst", new() { Verify = false }).Success);
            using var r = new PstReader(At($"{i}.pst"));
            var ids = r.Root.SelfAndDescendants().SelectMany(f => f.Messages).Select(id => r.ReadMessage(id).Props.GetString(P.InternetMessageId)).ToHashSet();
            foreach (var n in (int[])[1, 2, 3, 4, 5, 6, 8, 9]) Assert.True(ids.Contains($"<imap{n}@example.com>"), $"round {i}, message {n}");
        }
    }

    [Theory]
    [InlineData("Itens Exclu&AO0-dos", "Itens Excluídos")]
    [InlineData("~peter/mail/&U,BTFw-/&ZeVnLIqe-", "~peter/mail/台北/日本語")] // RFC 3501
    [InlineData("Nota P&-D", "Nota P&D")]
    [InlineData("P&D", "P&D")]
    [InlineData("A&B-C", "A&B-C")]
    [InlineData("Vendas&Compras-2024", "Vendas&Compras-2024")]
    public void Decodes_imap_folder_names(string disk, string shown) => Assert.Equal(shown, ModifiedUtf7.Decode(disk));

    [Fact]
    public void Finds_profiles_accounts_and_moved_local_folders()
    {
        var root = At("roaming");
        var profile = Directory.CreateDirectory(Path.Combine(root, "Profiles", "abc.default-release")).FullName;
        var moved = Directory.CreateDirectory(Path.Combine(root, "Correio á")).FullName;
        System.IO.File.WriteAllText(Path.Combine(root, "profiles.ini"), "[Install1]\r\nDefault=x\r\n\r\n[Profile0]\r\nName=padrão\r\nIsRelative=1\r\nPath=Profiles/abc.default-release\r\n\r\n[Profile1]\r\nName=gone\r\nIsRelative=1\r\nPath=Profiles/none\r\n");
        var p = Assert.Single(ThunderbirdProfile.Find([root]));
        Assert.Equal("padrão", p.Name);
        Assert.Equal(Path.Combine(profile, "Mail", "Local Folders"), p.LocalFolders);
        Assert.Empty(p.Accounts());

        var gmail = Directory.CreateDirectory(Path.Combine(profile, "ImapMail", "imap.gmail.com")).FullName;
        var old = Directory.CreateDirectory(Path.Combine(profile, "Mail", "pop.example.com")).FullName;
        System.IO.File.WriteAllText(Path.Combine(profile, "prefs.js"), $"""
            user_pref("mail.server.server1.directory", "C:\\Outro computador\\imap.gmail.com");
            user_pref("mail.server.server1.directory-rel", "[ProfD]ImapMail/imap.gmail.com");
            user_pref("mail.server.server1.name", "ana@example.com");
            user_pref("mail.server.server1.type", "imap");
            user_pref("mail.server.server2.directory", "{moved.Replace("\\", "\\\\")}");
            user_pref("mail.server.server2.name", "Local Folders");
            user_pref("mail.server.server2.type", "none");
            """);
        Assert.Equal(moved, p.LocalFolders);
        Assert.Equal([("ana@example.com", gmail), ("Pastas locais", moved), ("pop.example.com", old)], p.Accounts());
    }
}
