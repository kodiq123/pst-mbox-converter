using System.IO.Compression;
using System.Text;
using PstMbox.Mapi;

namespace PstMbox.Mime;

/// <summary>
/// Carries Outlook-only properties (categories, reminders, contact and calendar fields...) inside a message header,
/// so a PST → MBOX → PST round trip gives them back.
/// </summary>
public static class PropBlob
{
    public const string Header = "X-PstMbox-Props", RecipientHeader = "X-PstMbox-Recipients", PartHeader = "X-PstMbox-Part";
    const int MaxInflated = 64 * 1024 * 1024;

    static readonly HashSet<ushort> Skip =
    [
        P.Body, P.Html, P.RtfCompressed, P.TransportHeaders, P.MessageSize, P.DisplayTo, P.DisplayCc, P.DisplayBcc, P.HasAttach, P.AttachData, P.AttachSize,
        P.RecordKey, P.EntryId, 0x0E1D, 0x0E20, 0x0E21, 0x0E30, 0x0E33, 0x0E34, 0x0E38, 0x0E3C, 0x0E3D, 0x0FF8, 0x0E09, 0x3FD9, 0x67F0, 0x67F1, P.LtpRowId, P.LtpRowVer, 0x300B
    ];

    /// <summary>
    /// A received message can carry a forged header. Properties that make Outlook fetch remote files are never restored
    /// (reminder sound: CVE-2023-23397; attachments by reference).
    /// </summary>
    static bool Dangerous(PropKey k) =>
        k.Id is P.AttachPath or P.AttachLongPath or 0x370A or 0x370F ||
        k.Name is { Name: null } n && n.Set == PropSets.Common && n.Lid is 0x851C or 0x851E or 0x851F;

    public static string Encode(PropBag bag, Func<PropKey, bool>? except = null)
    {
        var ms = new MemoryStream();
        using (var z = new ZLibStream(ms, CompressionLevel.SmallestSize, true))
        using (var w = new BinaryWriter(z)) Write(w, bag, except);
        return Convert.ToBase64String(ms.GetBuffer(), 0, (int)ms.Length);
    }

    public static string Encode(IReadOnlyList<PropBag> bags)
    {
        var ms = new MemoryStream();
        using (var z = new ZLibStream(ms, CompressionLevel.SmallestSize, true))
        using (var w = new BinaryWriter(z))
        {
            w.Write7BitEncodedInt(bags.Count);
            foreach (var b in bags) Write(w, b, null);
        }
        return Convert.ToBase64String(ms.GetBuffer(), 0, (int)ms.Length);
    }

    static void Write(BinaryWriter w, PropBag bag, Func<PropKey, bool>? except)
    {
        var items = bag.Items.Where(i => (i.Key.Name != null || !Skip.Contains(i.Key.Id)) && except?.Invoke(i.Key) != true).ToList();
        w.Write7BitEncodedInt(items.Count);
        foreach (var (k, v) in items)
        {
            w.Write(k.Id);
            if (k.Name != null)
            {
                w.Write(k.Name.Set.ToByteArray());
                w.Write(k.Name.Lid);
                w.Write(k.Name.Name ?? "");
            }
            w.Write(v.Type);
            w.Write7BitEncodedInt(v.Data.Length);
            w.Write(v.Data);
        }
    }

    static BinaryReader? Open(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return null;
        try
        {
            using var z = new ZLibStream(new MemoryStream(Convert.FromBase64String(string.Concat(text.Where(c => !char.IsWhiteSpace(c))))), CompressionMode.Decompress);
            var ms = new MemoryStream();
            var buffer = new byte[65536];
            for (int n; (n = z.Read(buffer)) > 0;)
            {
                ms.Write(buffer, 0, n);
                if (ms.Length > MaxInflated) return null;
            }
            ms.Position = 0;
            return new BinaryReader(ms, Encoding.UTF8);
        }
        catch (Exception e) when (e is FormatException or InvalidDataException or IOException) { return null; }
    }

    static bool Read(BinaryReader r, PropBag target)
    {
        int n = r.Read7BitEncodedInt();
        for (int i = 0; i < n; i++)
        {
            ushort id = r.ReadUInt16();
            PropKey key = id;
            if (id == 0)
            {
                var set = new Guid(r.ReadBytes(16));
                uint lid = r.ReadUInt32();
                var name = r.ReadString();
                key = new PropName(set, lid, name.Length == 0 ? null : name);
            }
            else if (id >= 0x8000) return false;
            ushort type = r.ReadUInt16();
            int len = r.Read7BitEncodedInt();
            if (len < 0 || len > r.BaseStream.Length - r.BaseStream.Position) return false;
            var data = r.ReadBytes(len);
            int size = PT.FixedSize(type);
            if (size > 0 && data.Length != size) return false;
            if (Dangerous(key) || key.Name == null && Skip.Contains(id)) continue;
            target.Items[key] = new(type, data);
        }
        return true;
    }

    public static PropBag? Decode(string? text)
    {
        using var r = Open(text);
        if (r == null) return null;
        var bag = new PropBag();
        try { return Read(r, bag) ? bag : null; }
        catch (Exception e) when (e is IOException or FormatException or ArgumentException) { return null; }
    }

    public static List<PropBag>? DecodeList(string? text)
    {
        using var r = Open(text);
        if (r == null) return null;
        try
        {
            var list = new List<PropBag>();
            int n = r.Read7BitEncodedInt();
            for (int i = 0; i < n; i++)
            {
                var b = new PropBag();
                if (!Read(r, b)) return null;
                list.Add(b);
            }
            return list;
        }
        catch (Exception e) when (e is IOException or FormatException or ArgumentException) { return null; }
    }
}
