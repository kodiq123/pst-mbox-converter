using System.IO.Compression;
using System.Text;
using PstMbox.Conversion;
using PstMbox.Mapi;
using PstMbox.Mbox;
using PstMbox.Pst;

namespace PstMbox.Tests;

/// <summary>Temporary directory deleted after each test.</summary>
public abstract class TempTest : IDisposable
{
    protected string Dir { get; } = Directory.CreateTempSubdirectory("pstmbox-test-").FullName;
    protected string At(string name) => Path.Combine(Dir, name);
    public void Dispose() { Directory.Delete(Dir, true); GC.SuppressFinalize(this); }

    protected static readonly DateTime When = new(2024, 3, 5, 14, 30, 0, DateTimeKind.Utc);

    protected static byte[] Noise(int n, int seed = 1) { var b = new byte[n]; new Random(seed).NextBytes(b); return b; }

    protected static MapiMessage Mail(string subject, string? body = "texto\r\n", string cls = "IPM.Note")
    {
        var m = new MapiMessage();
        var p = m.Props;
        p.Set(P.MessageClass, cls);
        p.Set(P.Subject, subject);
        p.Set(P.Body, body);
        p.Set(P.SenderName, "João Ção");
        p.Set(P.SenderAddrType, "SMTP");
        p.Set(P.SenderEmail, "joao@example.com");
        p.Set(P.SentRepName, "João Ção");
        p.Set(P.SentRepAddrType, "SMTP");
        p.Set(P.SentRepEmail, "joao@example.com");
        p.Set(P.DeliveryTime, When);
        p.Set(P.ClientSubmitTime, When.AddSeconds(-7));
        p.Set(P.MessageFlags, 1);
        return m;
    }

    protected static PropBag To(string name, string mail, int type = 1)
    {
        var r = new PropBag();
        r.Set(P.RecipientType, type);
        r.Set(P.DisplayName, name);
        r.Set(P.AddrType, "SMTP");
        r.Set(P.EmailAddress, mail);
        return r;
    }

    protected static MapiAttachment File(string name, byte[] data, string? cid = null)
    {
        var a = new MapiAttachment { Open = () => new MemoryStream(data) };
        a.Props.Set(P.AttachMethod, 1);
        a.Props.Set(P.AttachLongName, name);
        a.Props.Set(P.AttachContentId, cid);
        return a;
    }

    protected static byte[] Bytes(MapiAttachment a)
    {
        using var s = a.Open!();
        var ms = new MemoryStream();
        s.CopyTo(ms);
        return ms.ToArray();
    }

    /// <summary>Folder the file declares as its trash.</summary>
    protected static uint Trash(PstReader r) => NdbFile.U32(r.Ltp.ReadProps(new Heap(r.Ndb, r.Ndb.Nodes[Nid.MessageStore]), []).GetBinary(P.IpmWastebasket)!, 20);

    /// <summary>Unpacks one of the genuine files in the fixtures folder.</summary>
    protected string Sample(string name)
    {
        using var gz = new GZipStream(System.IO.File.OpenRead(Path.Combine(AppContext.BaseDirectory, "fixtures", name + ".gz")), CompressionMode.Decompress);
        using var f = System.IO.File.Create(At(name));
        gz.CopyTo(f);
        return At(name);
    }

    protected string WritePst(string name, params (string Folder, MapiMessage Message)[] items)
    {
        var path = At(name);
        using var w = new PstWriter(path, "Teste");
        var folders = new Dictionary<string, PstWriter.Folder>();
        foreach (var (folder, m) in items)
        {
            var at = w.Top;
            string key = "";
            foreach (var part in folder.Split('|'))
            {
                key += "|" + part;
                if (!folders.TryGetValue(key, out var f)) folders[key] = f = w.AddFolder(at, part);
                at = f;
            }
            w.AddMessage(at, m);
        }
        w.Complete();
        return path;
    }

    protected ConversionReport Export(string pst, string outDir, ConversionOptions? o = null)
    {
        using var r = new PstReader(pst);
        return new PstToMbox(o ?? new()).Run(r, At(outDir));
    }

    protected ConversionReport Import(string from, string pst, ConversionOptions? o = null) =>
        new MboxToPst(o ?? new()).Run(MailTree.Scan(At(from)), At(from), At(pst), "Volta");

    /// <summary>PST → MBOX → PST for one item.</summary>
    protected MapiMessage RoundTrip(MapiMessage m, out string mbox, ConversionOptions? o = null)
    {
        var pst = WritePst("ida.pst", ("Pasta", m));
        Assert.True(Export(pst, "out", o).Success);
        mbox = System.IO.File.ReadAllText(Path.Combine(At("out"), "ida.sbd", "Pasta"), Encoding.UTF8);
        Assert.True(Import("out", "volta.pst").Success);
        using var r = new PstReader(At("volta.pst"));
        var folder = r.Root.SelfAndDescendants().Single(f => f.Name == "Pasta");
        var result = r.ReadMessage(Assert.Single(folder.Messages));
        foreach (var a in result.Attachments.Concat(result.Attachments.Where(a => a.Embedded != null).SelectMany(a => a.Embedded!.Attachments)).Where(a => a.Open != null))
        {
            var data = Bytes(a);
            a.Open = () => new MemoryStream(data);
        }
        return result;
    }

    protected string Mbox(string name, string content)
    {
        var path = At(name);
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        System.IO.File.WriteAllText(path, content.ReplaceLineEndings("\r\n"), new UTF8Encoding(false));
        return path;
    }

    protected MapiMessage ImportOne(string raw)
    {
        Mbox("in/Inbox", raw);
        Assert.True(Import("in", "x.pst").Success);
        using var r = new PstReader(At("x.pst"));
        var m = r.ReadMessage(r.Root.SelfAndDescendants().Single(f => f.Name == "Inbox").Messages.Single());
        foreach (var a in m.Attachments.Where(a => a.Open != null)) { var d = Bytes(a); a.Open = () => new MemoryStream(d); }
        return m;
    }
}
