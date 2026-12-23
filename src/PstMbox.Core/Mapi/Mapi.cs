using System.Buffers.Binary;
using System.Text;

namespace PstMbox.Mapi;

/// <summary>MAPI property types ([MS-OXCDATA] 2.11.1).</summary>
public static class PT
{
    public const ushort I2 = 2, Long = 3, R4 = 4, Double = 5, Currency = 6, AppTime = 7, Error = 0xA, Boolean = 0xB, Object = 0xD,
        I8 = 0x14, String8 = 0x1E, Unicode = 0x1F, SysTime = 0x40, Clsid = 0x48, Binary = 0x102, MvFlag = 0x1000, MvUnicode = 0x101F, MvBinary = 0x1102;

    /// <summary>Size of fixed-width types, or 0 for variable-width ones.</summary>
    public static int FixedSize(ushort type) => type switch
    {
        I2 or Boolean => 2,
        Long or R4 or Error => 4,
        Double or Currency or AppTime or I8 or SysTime => 8,
        Clsid => 16,
        _ => 0
    };
}

public static class PropSets
{
    public static readonly Guid Mapi = new("00020328-0000-0000-C000-000000000046");
    public static readonly Guid PublicStrings = new("00020329-0000-0000-C000-000000000046");
    public static readonly Guid Common = new("00062008-0000-0000-C000-000000000046");
    public static readonly Guid Appointment = new("00062002-0000-0000-C000-000000000046");
    public static readonly Guid Task = new("00062003-0000-0000-C000-000000000046");
    public static readonly Guid Address = new("00062004-0000-0000-C000-000000000046");
    public static readonly Guid Meeting = new("6ED8DA90-450B-101B-98DA-00AA003F1305");
}

/// <summary>Identity of a named property: a numeric id or a string inside a property set.</summary>
public sealed record PropName(Guid Set, uint Lid, string? Name)
{
    public static readonly PropName Keywords = new(PropSets.PublicStrings, 0, "Keywords");
}

/// <summary>Key of a property. Standard properties use <see cref="Id"/>, named ones <see cref="Name"/> (their id is file specific).</summary>
public readonly record struct PropKey(ushort Id, PropName? Name)
{
    public static implicit operator PropKey(int id) => new((ushort)id, null);
    public static implicit operator PropKey(PropName name) => new(0, name);
    public static implicit operator PropKey((Guid Set, int Lid) n) => new(0, new PropName(n.Set, (uint)n.Lid, null));
}

/// <summary>A value kept in its on-disk little-endian form, so it can be copied between files untouched.</summary>
public readonly record struct PropValue(ushort Type, byte[] Data);

/// <summary>Property ids used by the converters.</summary>
public static class P
{
    public const int Importance = 0x0017, MessageClass = 0x001A, ReadReceipt = 0x0029, Sensitivity = 0x0036, Subject = 0x0037, ClientSubmitTime = 0x0039,
        SentRepSearchKey = 0x003B, SentRepEntryId = 0x0041, SentRepName = 0x0042, ReplyRecipNames = 0x0050, SentRepAddrType = 0x0064, SentRepEmail = 0x0065, ConversationTopic = 0x0070, ConversationIndex = 0x0071,
        TransportHeaders = 0x007D, SenderEntryId = 0x0C19, SenderName = 0x0C1A, SenderSearchKey = 0x0C1D, SenderAddrType = 0x0C1E, SenderEmail = 0x0C1F,
        RecipientType = 0x0C15, DisplayBcc = 0x0E02, DisplayCc = 0x0E03, DisplayTo = 0x0E04, DeliveryTime = 0x0E06, MessageFlags = 0x0E07, MessageSize = 0x0E08, MessageStatus = 0x0E17,
        HasAttach = 0x0E1B, AttachSize = 0x0E20, InternetArticle = 0x0E23, TodoItemFlags = 0x0E2B, Priority = 0x0026, RecordKey = 0x0FF9, ObjectType = 0x0FFE, EntryId = 0x0FFF,
        Body = 0x1000, RtfCompressed = 0x1009, Html = 0x1013, NativeBody = 0x1016, InternetMessageId = 0x1035, References = 0x1039, InReplyTo = 0x1042,
        IconIndex = 0x1080, LastVerb = 0x1081, LastVerbTime = 0x1082, FlagStatus = 0x1090, FlagCompleteTime = 0x1091, FollowupIcon = 0x1095,
        DisplayName = 0x3001, AddrType = 0x3002, EmailAddress = 0x3003, CreationTime = 0x3007, LastModified = 0x3008, SearchKey = 0x300B,
        ContentCount = 0x3602, UnreadCount = 0x3603, Subfolders = 0x360A, ContainerClass = 0x3613, Comment = 0x3004, AttrHidden = 0x10F4,
        IpmSubtree = 0x35E0, IpmWastebasket = 0x35E3, Finder = 0x35E7,
        AttachData = 0x3701, AttachExt = 0x3703, AttachFileName = 0x3704, AttachMethod = 0x3705, AttachLongName = 0x3707, AttachPath = 0x3708, RenderingPosition = 0x370B, AttachLongPath = 0x370D,
        AttachMime = 0x370E, AttachContentId = 0x3712, AttachContentLocation = 0x3713, AttachFlags = 0x3714, AttachHidden = 0x7FFE,
        DisplayType = 0x3900, SmtpAddress = 0x39FE, SendRichInfo = 0x3A40, InternetCpid = 0x3FDE, MessageCodepage = 0x3FFD, SenderSmtp = 0x5D01, SentRepSmtp = 0x5D02,
        LtpRowId = 0x67F2, LtpRowVer = 0x67F3;
}

/// <summary>Bag of properties with typed accessors.</summary>
public sealed class PropBag
{
    public Dictionary<PropKey, PropValue> Items { get; } = new(32);

    public bool Has(PropKey key) => Items.ContainsKey(key);
    public void Remove(PropKey key) => Items.Remove(key);

    public string? GetString(PropKey key) => Items.TryGetValue(key, out var v) && v.Type == PT.Unicode ? Encoding.Unicode.GetString(v.Data).TrimEnd('\0') : null;
    public byte[]? GetBinary(PropKey key) => Items.TryGetValue(key, out var v) && v.Type == PT.Binary ? v.Data : null;
    public bool? GetBool(PropKey key) => Items.TryGetValue(key, out var v) && v.Type == PT.Boolean && v.Data.Length > 0 ? v.Data[0] != 0 : null;

    public int? GetInt(PropKey key) => !Items.TryGetValue(key, out var v) ? null : v.Type switch
    {
        PT.Long or PT.Error when v.Data.Length >= 4 => BinaryPrimitives.ReadInt32LittleEndian(v.Data),
        PT.I2 when v.Data.Length >= 2 => BinaryPrimitives.ReadInt16LittleEndian(v.Data),
        _ => null
    };

    public double? GetDouble(PropKey key) => Items.TryGetValue(key, out var v) && v.Type == PT.Double && v.Data.Length == 8 ? BinaryPrimitives.ReadDoubleLittleEndian(v.Data) : null;

    public DateTime? GetTime(PropKey key)
    {
        if (!Items.TryGetValue(key, out var v) || v.Type != PT.SysTime || v.Data.Length < 8) return null;
        long ft = BinaryPrimitives.ReadInt64LittleEndian(v.Data);
        // Outlook stores "none" as 4501-01-01, and zero is not a date either.
        if (ft <= 0 || ft >= new DateTime(4500, 1, 1).ToFileTimeUtc()) return null;
        return DateTime.FromFileTimeUtc(ft);
    }

    public List<byte[]> GetMulti(PropKey key)
    {
        var list = new List<byte[]>();
        if (!Items.TryGetValue(key, out var v) || (v.Type != PT.MvUnicode && v.Type != PT.MvBinary) || v.Data.Length < 4) return list;
        return SplitMulti(v.Data);
    }

    public static List<byte[]> SplitMulti(byte[] d)
    {
        var list = new List<byte[]>();
        if (d.Length < 4) return list;
        int n = BinaryPrimitives.ReadInt32LittleEndian(d);
        if (n < 0 || n > (d.Length - 4) / 4) return list;
        for (int i = 0; i < n; i++)
        {
            int a = BinaryPrimitives.ReadInt32LittleEndian(d.AsSpan(4 + i * 4));
            int b = i + 1 < n ? BinaryPrimitives.ReadInt32LittleEndian(d.AsSpan(8 + i * 4)) : d.Length;
            if (a < 0 || b < a || b > d.Length) break;
            list.Add(d[a..b]);
        }
        return list;
    }

    public static byte[] JoinMulti(IReadOnlyList<byte[]> items)
    {
        var d = new byte[4 + items.Count * 4 + items.Sum(i => i.Length)];
        BinaryPrimitives.WriteInt32LittleEndian(d, items.Count);
        int at = 4 + items.Count * 4;
        for (int i = 0; i < items.Count; i++)
        {
            BinaryPrimitives.WriteInt32LittleEndian(d.AsSpan(4 + i * 4), at);
            items[i].CopyTo(d, at);
            at += items[i].Length;
        }
        return d;
    }

    public List<string> GetStrings(PropKey key) => GetMulti(key).ConvertAll(b => Encoding.Unicode.GetString(b).TrimEnd('\0'));

    public void Set(PropKey key, string? value) { if (value != null) Items[key] = new(PT.Unicode, Encoding.Unicode.GetBytes(value)); }
    public void Set(PropKey key, byte[] value) => Items[key] = new(PT.Binary, value);
    public void Set(PropKey key, bool value) => Items[key] = new(PT.Boolean, [value ? (byte)1 : (byte)0, 0]);
    public void Set(PropKey key, int value) { var b = new byte[4]; BinaryPrimitives.WriteInt32LittleEndian(b, value); Items[key] = new(PT.Long, b); }
    public void Set(PropKey key, IEnumerable<string> values) => Items[key] = new(PT.MvUnicode, JoinMulti([.. values.Select(Encoding.Unicode.GetBytes)]));

    public void Set(PropKey key, DateTime utc)
    {
        var b = new byte[8];
        var min = new DateTime(1601, 1, 2, 0, 0, 0, DateTimeKind.Utc);
        BinaryPrimitives.WriteInt64LittleEndian(b, (utc < min ? min : utc).ToFileTimeUtc());
        Items[key] = new(PT.SysTime, b);
    }
}

public sealed class MapiAttachment
{
    public PropBag Props { get; } = new();
    /// <summary>Opens the content; null when the attachment has no data (e.g. links) or is a message.</summary>
    public Func<Stream>? Open { get; set; }
    /// <summary>True when the content is an OLE storage (PtypObject) instead of a plain file.</summary>
    public bool IsOle { get; set; }
    public MapiMessage? Embedded { get; set; }
}

public sealed class MapiMessage
{
    public PropBag Props { get; } = new();
    public List<PropBag> Recipients { get; } = [];
    public List<MapiAttachment> Attachments { get; } = [];
    /// <summary>Problems found while reading, shown in the report.</summary>
    public List<string> Warnings { get; } = [];
    public string Class => Props.GetString(P.MessageClass) ?? "IPM.Note";

    /// <summary>Subject without the control characters Outlook uses to mark the prefix length.</summary>
    public string Subject => CleanSubject(Props.GetString(P.Subject));

    public static string CleanSubject(string? s) => s is { Length: >= 2 } && s[0] == '\x01' ? s[2..] : s ?? "";
}
