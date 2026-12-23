using System.Buffers.Binary;
using System.IO.Compression;
using PstMbox.Conversion;
using PstMbox.Mapi;
using PstMbox.Pst;

namespace PstMbox.Tests;

public class PstTests : TempTest
{
    // Each of these was reported by Microsoft's Inbox Repair Tool (SCANPST) in an early version.
    [Fact]
    public void Written_file_satisfies_the_inbox_repair_tool()
    {
        var m = Mail("Assunto", "corpo");
        m.Attachments.Add(new MapiAttachment { Open = () => new MemoryStream(new byte[10_000]) });
        m.Attachments[0].Props.Set(P.AttachLongName, "a.bin");
        m.Attachments[0].Props.Set(P.AttachHidden, true);
        using var r = new PstReader(WritePst("scan.pst", ("Pasta", m)));
        var ndb = r.Ndb;
        long Stored(ulong bid) => bid == 0 ? 0 : ndb.DataBlocks(bid).Sum(b => (long)ndb.ReadBlock(b).Length);
        long Tree(NodeRef n) => Stored(n.DataBid) + ndb.SubNodes(n.SubBid).Values.Sum(Tree);

        // Size properties are exact.
        var node = ndb.Nodes.Values.Single(n => Nid.Type(n.Nid) == Nid.TypeMessage);
        var read = r.ReadMessage(node.Nid);
        Assert.Equal(Tree(node), (long)read.Props.GetInt(P.MessageSize)!.Value);
        var a = read.Attachments.Single();
        Assert.Equal(10_000 + a.Props.Items.Where(i => i.Key != P.AttachData).Sum(i => i.Value.Type == PT.Boolean ? 1 : i.Value.Data.Length), a.Props.GetInt(P.AttachSize));

        // Row identifiers are never zero.
        var recipients = ndb.SubNodes(node.SubBid).Values.Single(n => n.Nid == Nid.RecipientTable);
        Assert.DoesNotContain(0u, new LtpReader(ndb, _ => null, () => System.Text.Encoding.Latin1).RowIds(recipients));

        // The heap of node 0xC01 starts at a pointer to the tree.
        var c01 = ndb.ReadBlock(ndb.DataBlocks(ndb.Nodes[0xC01].DataBid)[0]);
        Assert.Equal(0x40u, BitConverter.ToUInt32(c01, 12));
        Assert.Equal(0xB5, c01[16]);
        Assert.Equal(0x2223u, BitConverter.ToUInt32(ndb.ReadBlock(ndb.DataBlocks(ndb.Nodes[0xEC1].DataBid)[0]), 4));

        // The header knows the highest identifier of every type.
        var header = new byte[172];
        using (var s = new FileStream(r.Path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite)) s.ReadExactly(header);
        foreach (var g in ndb.Nodes.Keys.Concat(ndb.SubNodes(node.SubBid).Keys).GroupBy(n => n & 31))
            Assert.True(BitConverter.ToUInt32(header, 44 + (int)g.Key * 4) >= g.Max(n => n >> 5), $"type {g.Key}");
    }

    [Fact]
    public void Reads_a_file_created_by_Outlook()
    {
        using var r = new PstReader(Sample("outlook.pst"));
        Assert.Empty(r.Warnings);
        Assert.Equal(PstFormat.Unicode, r.Format);
        var all = r.Root.SelfAndDescendants().ToList();
        Assert.Equal("Deleted Items", all.Single(f => f.Id == Trash(r)).Name);
        var inbox = all.Single(f => f.Name == "Caixa de Entrada");
        var m = r.ReadMessage(inbox.Messages.Single());
        Assert.Equal("RE: Olá, acentuação €uro 日本", m.Subject);
        Assert.Equal([1, 2, 3], m.Recipients.Select(x => x.GetInt(P.RecipientType)!.Value));
        Assert.Equal(30, all.Single(f => f.Name == "Clientes / Ação: \"2024\"").Messages.Count);
        var deep = r.ReadMessage(all.Single(f => f.Name == "Nível 3").Messages.Single());
        Assert.Equal(3, deep.Attachments.Count);
        Assert.Equal(Noise(60_000, 60_000), Bytes(deep.Attachments[1]));
        Assert.Equal("Mensagem interna", deep.Attachments[2].Embedded!.Subject);
        Assert.Equal(Noise(5000, 5000), Bytes(deep.Attachments[2].Embedded!.Attachments[0]));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(3580)]
    [InlineData(3581)]
    [InlineData(8176)]
    [InlineData(8177)]
    [InlineData(1021 * 8176)]
    [InlineData(1021 * 8176 + 1)] // needs a second-level data tree
    public void Attachment_sizes_at_format_boundaries(int size)
    {
        var data = Noise(size);
        var m = Mail("x");
        m.Attachments.Add(File("a.bin", data));
        using var r = new PstReader(WritePst("a.pst", ("P", m)));
        Assert.Equal(data, Bytes(r.ReadMessage(r.Root.SelfAndDescendants().Single(f => f.Name == "P").Messages.Single()).Attachments.Single()));
        Assert.Empty(r.Warnings);
    }

    [Fact]
    public void Large_folder_keeps_every_item_and_its_table()
    {
        const int n = 12_000;
        var items = Enumerable.Range(0, n).Select(i => ("Grande", Mail("Assunto " + i, "corpo " + i))).ToArray();
        using var r = new PstReader(WritePst("g.pst", items));
        var f = r.Root.SelfAndDescendants().Single(x => x.Name == "Grande");
        Assert.Equal(n, f.Messages.Count);
        Assert.Equal(0, f.Recovered); // all listed in the contents table
        Assert.Equal(n, f.Props.GetInt(P.ContentCount));
        var rows = r.Ltp.ReadTable(r.Ndb.Nodes[Nid.WithType(f.Id, Nid.TypeContents)]);
        Assert.Equal(Enumerable.Range(0, n).Select(i => "Assunto " + i), rows.OrderBy(x => x.RowId).Select(x => x.Props.GetString(P.Subject)));
        for (int i = 0; i < n; i += 997) Assert.Equal("corpo " + i, r.ReadMessage(f.Messages[i]).Props.GetString(P.Body));
    }

    [Fact]
    public void Many_attachments_use_a_two_level_subnode_tree()
    {
        var m = Mail("muitos");
        for (int i = 0; i < 900; i++) m.Attachments.Add(File($"{i}.txt", BitConverter.GetBytes(i)));
        using var r = new PstReader(WritePst("m.pst", ("P", m)));
        var got = r.ReadMessage(r.Root.SelfAndDescendants().Single(f => f.Name == "P").Messages.Single());
        Assert.Equal(Enumerable.Range(0, 900), got.Attachments.Select(a => BitConverter.ToInt32(Bytes(a))));
    }

    [Fact]
    public void Named_properties_survive()
    {
        var m = Mail("n");
        m.Props.Set(PropName.Keywords, ["Azul", "Vermelho é"]);
        m.Props.Set((PropSets.Appointment, 0x8208), "Sala 1");
        m.Props.Set(new PropName(new Guid("11111111-2222-3333-4444-555555555555"), 0, "Próprio"), 42);
        using var r = new PstReader(WritePst("n.pst", ("P", m)));
        var got = r.ReadMessage(r.Root.SelfAndDescendants().Single(f => f.Name == "P").Messages.Single()).Props;
        Assert.Equal(["Azul", "Vermelho é"], got.GetStrings(PropName.Keywords));
        Assert.Equal("Sala 1", got.GetString((PropSets.Appointment, 0x8208)));
        Assert.Equal(42, got.GetInt(new PropName(new Guid("11111111-2222-3333-4444-555555555555"), 0, "Próprio")));
    }

    [Fact]
    public void Map_pages_are_where_the_format_requires()
    {
        var m = Mail("grande");
        for (int i = 0; i < 5; i++) m.Attachments.Add(File("b" + i, Noise(8_000_000, i))); // beyond region 128, where the first FMap page lives
        var b = System.IO.File.ReadAllBytes(WritePst("map.pst", ("P", m)));
        const int region = 253952;
        Assert.Equal(0, (b.Length - 0x4400) % region);
        Assert.Equal(b.Length, BinaryPrimitives.ReadInt64LittleEndian(b.AsSpan(184)));
        long free = 0;
        for (int i = 0; 0x4400 + i * region < b.Length; i++)
        {
            int at = 0x4400 + i * region;
            Check(at, 0x84);
            free += Enumerable.Range(0, 496).Sum(k => 8 - System.Numerics.BitOperations.PopCount(b[at + k])) * 64L;
            if (i % 8 == 0) Check(at + 512, 0x83);
            if (i == 128) Check(at + 1024, 0x82);
        }
        Assert.True(b.Length > 0x4400 + 129 * region);
        Assert.Equal(free, BinaryPrimitives.ReadInt64LittleEndian(b.AsSpan(200)));

        void Check(int at, byte type)
        {
            Assert.Equal(type, b[at + 496]);
            Assert.Equal(at, BinaryPrimitives.ReadInt64LittleEndian(b.AsSpan(at + 504)));
            Assert.Equal(NdbCrypt.Crc(b.AsSpan(at, 496)), BinaryPrimitives.ReadUInt32LittleEndian(b.AsSpan(at + 500)));
        }
    }

    [Fact]
    public void Fast_checksum_follows_the_definition()
    {
        for (int n = 0; n < 70; n++)
        {
            var d = Noise(n, n);
            uint c = 0;
            foreach (var b in d)
            {
                c ^= b;
                for (int k = 0; k < 8; k++) c = (c & 1) != 0 ? 0xEDB88320 ^ (c >> 1) : c >> 1;
            }
            Assert.Equal(c, NdbCrypt.Crc(d));
        }
    }

    [Fact]
    public void Rejects_files_that_are_not_pst()
    {
        System.IO.File.WriteAllBytes(At("x.pst"), Noise(5000));
        Assert.Throws<PstException>(() => new PstReader(At("x.pst")));
        System.IO.File.WriteAllBytes(At("y.pst"), []);
        Assert.Throws<PstException>(() => new PstReader(At("y.pst")));
    }

    [Fact]
    public void Truncated_file_never_crashes_with_an_unexpected_error()
    {
        var good = System.IO.File.ReadAllBytes(WritePst("t.pst", [.. Enumerable.Range(0, 200).Select(i => ("P", Mail("m" + i)))]));
        foreach (var cut in new[] { 600, 0x4400, good.Length / 3, good.Length / 2 })
        {
            System.IO.File.WriteAllBytes(At("cut.pst"), good[..cut]);
            Assert.Throws<PstException>(() => new PstReader(At("cut.pst")));
        }
    }

    [Fact]
    public void Random_damage_loses_only_what_was_hit()
    {
        var pst = WritePst("d.pst", [.. Enumerable.Range(0, 400).Select(i => ("P", Mail("m" + i, "corpo " + i)))]);
        var good = System.IO.File.ReadAllBytes(pst);
        var rnd = new Random(7);
        int readable = 0;
        for (int round = 0; round < 40; round++)
        {
            var bad = (byte[])good.Clone();
            for (int k = 0; k < 20; k++) bad[rnd.Next(0x4800, bad.Length)] ^= (byte)rnd.Next(1, 256);
            System.IO.File.WriteAllBytes(At("bad.pst"), bad);
            try
            {
                using var r = new PstReader(At("bad.pst"));
                foreach (var f in r.Root.SelfAndDescendants())
                    foreach (var id in f.Messages)
                        try { r.ReadMessage(id); readable++; } catch (PstException) { }
            }
            catch (PstException) { }
        }
        Assert.True(readable > 40 * 400 * 0.8, $"{readable}");
    }

    [Fact]
    public void Reads_4K_page_files_with_compressed_blocks()
    {
        // OST 2013+ layout, re-encoded from a file made by our own writer.
        var m = Mail("ost 4k", new string('a', 30_000));
        m.Attachments.Add(File("z.bin", Noise(200_000)));
        var source = WritePst("u.pst", ("P", m), ("P", Mail("outra")));
        Ost4K.Convert(source, At("k.ost"));
        using var r = new PstReader(At("k.ost"));
        Assert.Equal(PstFormat.Unicode4K, r.Format);
        Assert.Empty(r.Warnings);
        var f = r.Root.SelfAndDescendants().Single(x => x.Name == "P");
        Assert.Equal(2, f.Messages.Count);
        var got = r.ReadMessage(f.Messages[0]);
        Assert.Equal(new string('a', 30_000), got.Props.GetString(P.Body));
        Assert.Equal(Noise(200_000), Bytes(got.Attachments.Single()));
    }

    [Fact]
    public void Finds_in_an_OST_what_Outlook_shows()
    {
        // The folders and names of a genuine file of Outlook 2016.
        using (var w = new PstWriter(At("o.pst"), ""))
        {
            void Put(PstWriter.Folder at, string name, bool hidden = false, params string[] inside)
            {
                var f = w.AddFolder(at, name, "IPF.Imap");
                if (hidden) f.Props.Set(P.AttrHidden, true);
                w.AddMessage(f, Mail("em " + name));
                foreach (var n in inside) Put(f, n);
            }
            w.Top.Name = "Root";
            Put(w.AddFolder(w.AddFolder(w.Top, "Root - Public"), "IPM_SUBTREE"), "Avisos");
            var box = w.AddFolder(w.Top, "Root - Mailbox");
            Put(box, "Drizzle");
            Put(w.AddFolder(box, "Shared Data"), "Equipe");
            var top = w.AddFolder(box, "IPM_SUBTREE");
            Put(top, "Inbox", false, "Projetos");
            Put(top, "Recipient Cache", true, "Dentro");
            w.Complete();
        }
        Ost4K.Convert(At("o.pst"), At("o.ost"));

        using (var r = new PstReader(At("o.ost")))
        {
            Assert.Equal(["IPM_SUBTREE", "Inbox", "Projetos", "Pastas públicas", "Avisos", "Caixas compartilhadas", "Equipe"], r.Root.SelfAndDescendants().Select(f => f.Name));
            Assert.Equal(["Recipient Cache", "Dentro", "Drizzle"], r.Outside.Select(f => f.Name));
            Assert.Equal("o", r.DisplayName); // the file name

            // The window passes the folders ticked in its tree, where the hidden ones do not appear.
            var ticked = r.Root.SelfAndDescendants().Where(f => f.Name != "Avisos").Select(f => f.Id).ToHashSet();
            var report = new PstToMbox(new()).Run(r, At("all"), ticked, true);
            Assert.Equal(["Inbox", "Inbox / Projetos", "Caixas compartilhadas / Equipe", "Pastas ocultas / Recipient Cache", "Pastas ocultas / Dentro", "Pastas ocultas / Drizzle"], report.Folders.Where(f => f.Converted > 0).Select(f => f.Path));
        }
        var visible = Export(At("o.ost"), "out");
        Assert.Equal(4, visible.Converted);
        Assert.Contains("Recipient Cache, Dentro, Drizzle", Assert.Single(visible.Issues).Text);

        Assert.True(Import("out", "back.pst").Success);
        using var back = new PstReader(At("back.pst"));
        Assert.All(back.Root.SelfAndDescendants().Skip(1), f => Assert.Equal("IPF.Note", f.ContainerClass)); // IPF.Imap only works in IMAP accounts
    }
}

/// <summary>Rewrites the node layer of a small Unicode PST with 4096-byte pages and zlib blocks.</summary>
static class Ost4K
{
    public static void Convert(string from, string to)
    {
        using var r = new PstReader(from);
        var ndb = r.Ndb;
        var file = new MemoryStream();
        file.Write(new byte[0x5000]);
        var blocks = new SortedDictionary<ulong, (long Ib, int Stored, int Size)>();

        void Block(ulong bid)
        {
            if (bid == 0 || blocks.ContainsKey(bid)) return;
            var data = ndb.ReadBlock(bid);
            if ((bid & 2) != 0)
            {
                bool sub = data[0] == 2, inner = data[1] > 0;
                int size = sub ? inner ? 16 : 24 : 8, count = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(2));
                for (int i = 0; i < count; i++)
                {
                    Block(BinaryPrimitives.ReadUInt64LittleEndian(data.AsSpan(8 + i * size + (sub ? 8 : 0))));
                    if (sub && !inner) Block(BinaryPrimitives.ReadUInt64LittleEndian(data.AsSpan(8 + i * size + 16)));
                }
            }
            else
            {
                // Like the genuine ones, it does not say which folder is the top: PidTagIpmSubTreeEntryId becomes another property.
                if (data.AsSpan().IndexOf((ReadOnlySpan<byte>)[0xE0, 0x35, 0x02, 0x01]) is >= 0 and var at) data[at]++;
                NdbCrypt.Encode(data);
            }
            var packed = new MemoryStream();
            using (var z = new ZLibStream(packed, CompressionLevel.Optimal, true)) z.Write(data);
            var stored = packed.Length < data.Length ? packed.ToArray() : data;
            var raw = new byte[(stored.Length + 24 + 511) / 512 * 512];
            stored.CopyTo(raw, 0);
            var t = raw.AsSpan(raw.Length - 24);
            BinaryPrimitives.WriteUInt16LittleEndian(t, (ushort)stored.Length);
            BinaryPrimitives.WriteUInt32LittleEndian(t[4..], NdbCrypt.Crc(stored));
            BinaryPrimitives.WriteUInt64LittleEndian(t[8..], bid);
            BinaryPrimitives.WriteUInt16LittleEndian(t[18..], (ushort)data.Length);
            blocks[bid] = (file.Position, stored.Length, data.Length);
            file.Write(raw);
        }


        foreach (var n in ndb.Nodes.Values) { Block(n.DataBid); Block(n.SubBid); }

        long Tree(byte type, List<(ulong Key, byte[] Entry)> entries, int size)
        {
            for (byte level = 0; ; level++, size = 24)
            {
                var up = new List<(ulong, byte[])>();
                long at = 0;
                foreach (var chunk in entries.Chunk(4056 / size))
                {
                    while (file.Position % 4096 != 0) file.WriteByte(0);
                    at = file.Position;
                    var p = new byte[4096];
                    for (int i = 0; i < chunk.Length; i++) chunk[i].Entry.CopyTo(p, i * size);
                    BinaryPrimitives.WriteUInt16LittleEndian(p.AsSpan(4056), (ushort)chunk.Length);
                    p[4060] = (byte)size;
                    p[4061] = level;
                    p[4072] = p[4073] = type;
                    file.Write(p);
                    var e = new byte[24];
                    BinaryPrimitives.WriteUInt64LittleEndian(e, chunk[0].Key);
                    BinaryPrimitives.WriteInt64LittleEndian(e.AsSpan(16), at);
                    up.Add((chunk[0].Key, e));
                }
                if (up.Count == 1) return at;
                entries = up;
            }
        }

        var nodes = ndb.Nodes.Values.OrderBy(n => n.Nid).Select(n =>
        {
            var e = new byte[32];
            BinaryPrimitives.WriteUInt64LittleEndian(e, n.Nid);
            BinaryPrimitives.WriteUInt64LittleEndian(e.AsSpan(8), n.DataBid);
            BinaryPrimitives.WriteUInt64LittleEndian(e.AsSpan(16), n.SubBid);
            BinaryPrimitives.WriteUInt32LittleEndian(e.AsSpan(24), n.Parent);
            return ((ulong)n.Nid, e);
        }).ToList();
        var refs = blocks.Select(b =>
        {
            var e = new byte[24];
            BinaryPrimitives.WriteUInt64LittleEndian(e, b.Key);
            BinaryPrimitives.WriteInt64LittleEndian(e.AsSpan(8), b.Value.Ib);
            BinaryPrimitives.WriteUInt16LittleEndian(e.AsSpan(16), (ushort)b.Value.Stored);
            BinaryPrimitives.WriteUInt16LittleEndian(e.AsSpan(18), (ushort)b.Value.Size);
            return (b.Key, e);
        }).ToList();
        long nbt = Tree(0x81, nodes, 32), bbt = Tree(0x80, refs, 24);
        var h = new byte[564];
        BinaryPrimitives.WriteUInt32BigEndian(h, 0x2142444E);
        BinaryPrimitives.WriteUInt16LittleEndian(h.AsSpan(10), 36);
        BinaryPrimitives.WriteInt64LittleEndian(h.AsSpan(224), nbt);
        BinaryPrimitives.WriteInt64LittleEndian(h.AsSpan(240), bbt);
        h[512] = 0x80;
        h[513] = 1;
        file.Position = 0;
        file.Write(h);
        System.IO.File.WriteAllBytes(to, file.ToArray());
    }
}
