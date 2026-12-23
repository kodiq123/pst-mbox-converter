using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using PstMbox.Mapi;

namespace PstMbox.Mime;

/// <summary>Standard iCalendar and vCard renderings of Outlook calendar, task and contact items.</summary>
public static class Pim
{
    static readonly (Guid, int) Start = (PropSets.Appointment, 0x820D), End = (PropSets.Appointment, 0x820E), Location = (PropSets.Appointment, 0x8208),
        AllDay = (PropSets.Appointment, 0x8215), Recur = (PropSets.Appointment, 0x8216), Busy = (PropSets.Appointment, 0x8205),
        GlobalId = (PropSets.Meeting, 0x03), Sequence = (PropSets.Appointment, 0x8201),
        ReminderSet = (PropSets.Common, 0x8503), ReminderMinutes = (PropSets.Common, 0x8501),
        TaskStart = (PropSets.Task, 0x8104), TaskDue = (PropSets.Task, 0x8105), TaskStatus = (PropSets.Task, 0x8101), TaskPercent = (PropSets.Task, 0x8102), TaskDone = (PropSets.Task, 0x810F);

    public static bool IsAppointment(string cls) => Is(cls, "IPM.Appointment") || Is(cls, "IPM.Schedule.Meeting");
    public static bool IsTask(string cls) => Is(cls, "IPM.Task");
    public static bool IsContact(string cls) => Is(cls, "IPM.Contact");
    static bool Is(string cls, string prefix) => cls.StartsWith(prefix, StringComparison.OrdinalIgnoreCase);

    static string Esc(string s) => s.Replace("\\", "\\\\").Replace(";", "\\;").Replace(",", "\\,").Replace("\r\n", "\\n").Replace("\n", "\\n").Replace("\r", "");

    static void Line(StringBuilder sb, string name, string? value)
    {
        if (string.IsNullOrEmpty(value)) return;
        // Fold at 75 octets without splitting a character.
        int octets = 0;
        foreach (var r in (name + ":" + value).EnumerateRunes())
        {
            if (octets + r.Utf8SequenceLength > 73) { sb.Append("\r\n "); octets = 1; }
            sb.Append(r.ToString());
            octets += r.Utf8SequenceLength;
        }
        sb.Append("\r\n");
    }

    static string Utc(DateTime t) => t.ToString("yyyyMMdd'T'HHmmss'Z'", CultureInfo.InvariantCulture);
    static string Day(DateTime t) => t.ToString("yyyyMMdd", CultureInfo.InvariantCulture);
    static string Floating(DateTime t) => t.ToString("yyyyMMdd'T'HHmmss", CultureInfo.InvariantCulture);

    public static string Calendar(string components, string? method = null) =>
        "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//PST MBOX Converter//PT-BR\r\n" + (method == null ? "" : $"METHOD:{method}\r\n") + components + "END:VCALENDAR\r\n";

    static string Uid(MapiMessage m, PropKey key)
    {
        var id = m.Props.GetBinary(key) ?? m.Props.GetBinary(P.SearchKey);
        return id != null ? Convert.ToHexString(id) : Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(Encoding.UTF8.GetBytes(m.Subject + m.Props.GetTime(P.CreationTime)?.Ticks)))[..32];
    }

    static void Common(StringBuilder sb, MapiMessage m)
    {
        Line(sb, "SUMMARY", Esc(m.Subject));
        Line(sb, "DESCRIPTION", Esc((m.Props.GetString(P.Body) ?? "").TrimEnd()));
        Line(sb, "CATEGORIES", string.Join(",", m.Props.GetStrings(PropName.Keywords).Select(Esc)));
        if (m.Props.GetInt(P.Sensitivity) is 1 or 2) Line(sb, "CLASS", "PRIVATE");
        if (m.Props.GetInt(P.Sensitivity) == 3) Line(sb, "CLASS", "CONFIDENTIAL");
        if (m.Props.GetInt(P.Importance) is int imp && imp != 1) Line(sb, "PRIORITY", imp == 2 ? "1" : "9");
    }

    static string Param(string s) => "\"" + s.Replace("\"", "'").Replace("\r", "").Replace("\n", " ") + "\"";

    /// <summary>VEVENT for appointments and meetings, or null when the item has no start time.</summary>
    public static string? Event(MapiMessage m)
    {
        var p = m.Props;
        var start = p.GetTime(Start) ?? p.GetTime(0x0060);
        if (start == null) return null;
        var end = p.GetTime(End) ?? p.GetTime(0x0061) ?? start;
        bool allDay = p.GetBool(AllDay) == true;
        var recurrence = p.GetBinary(Recur) is { Length: > 22 } blob ? Recurrence.Parse(blob) : null;
        string uid = Uid(m, GlobalId);

        var sb = new StringBuilder("BEGIN:VEVENT\r\n");
        Line(sb, "UID", uid);
        Line(sb, "DTSTAMP", Utc(p.GetTime(P.LastModified) ?? start.Value));
        void Times(DateTime s, DateTime e, bool local)
        {
            if (allDay)
            {
                var (ls, le) = local ? (s, e) : (s.ToLocalTime(), e.ToLocalTime());
                Line(sb, "DTSTART;VALUE=DATE", Day(ls));
                Line(sb, "DTEND;VALUE=DATE", Day(le.Date <= ls.Date ? ls.AddDays(1) : le));
            }
            else
            {
                Line(sb, "DTSTART", local ? Floating(s) : Utc(s));
                Line(sb, "DTEND", local ? Floating(e) : Utc(e));
            }
        }
        // Recurring series are stored in wall-clock time; keep them so, or daylight saving would shift them.
        if (recurrence != null) Times(recurrence.First, recurrence.First + (end.Value - start.Value), true);
        else Times(start.Value, end.Value, false);
        Common(sb, m);
        Line(sb, "LOCATION", Esc(p.GetString(Location) ?? ""));
        Line(sb, "TRANSP", p.GetInt(Busy) == 0 ? "TRANSPARENT" : "OPAQUE");
        if (p.GetInt(Sequence) is int seq) Line(sb, "SEQUENCE", seq.ToString());
        if (recurrence != null)
        {
            Line(sb, "RRULE", recurrence.Rule);
            foreach (var d in recurrence.Deleted) Line(sb, allDay ? "EXDATE;VALUE=DATE" : "EXDATE", allDay ? Day(d) : Floating(d + recurrence.First.TimeOfDay));
        }
        if (m.Recipients.Count > 0)
        {
            var mail = Address(p.GetString(P.SentRepSmtp), p.GetString(P.SentRepEmail));
            if (mail != null) Line(sb, "ORGANIZER;CN=" + Param(p.GetString(P.SentRepName) ?? mail), "mailto:" + mail);
            foreach (var r in m.Recipients)
            {
                var a = Address(r.GetString(P.SmtpAddress), r.GetString(P.EmailAddress));
                if (a == null) continue;
                string status = r.GetInt(0x5FFF) switch { 2 => "TENTATIVE", 3 => "ACCEPTED", 4 => "DECLINED", _ => "NEEDS-ACTION" };
                string role = r.GetInt(P.RecipientType) switch { 2 => "OPT-PARTICIPANT", 3 => "NON-PARTICIPANT", _ => "REQ-PARTICIPANT" };
                Line(sb, $"ATTENDEE;ROLE={role};PARTSTAT={status};CN={Param(r.GetString(P.DisplayName) ?? a)}", "mailto:" + a);
            }
        }
        if (p.GetBool(ReminderSet) == true)
            sb.Append($"BEGIN:VALARM\r\nACTION:DISPLAY\r\nDESCRIPTION:Lembrete\r\nTRIGGER:-PT{Math.Clamp(p.GetInt(ReminderMinutes) ?? 15, 0, 100000)}M\r\nEND:VALARM\r\n");
        sb.Append("END:VEVENT\r\n");

        foreach (var x in recurrence?.Changed ?? [])
        {
            sb.Append("BEGIN:VEVENT\r\n");
            Line(sb, "UID", uid);
            Line(sb, "DTSTAMP", Utc(p.GetTime(P.LastModified) ?? start.Value));
            Line(sb, allDay ? "RECURRENCE-ID;VALUE=DATE" : "RECURRENCE-ID", allDay ? Day(x.Original) : Floating(x.Original));
            Times(x.Start, x.End, true);
            Line(sb, "SUMMARY", Esc(x.Subject ?? m.Subject));
            Line(sb, "LOCATION", Esc(x.Location ?? p.GetString(Location) ?? ""));
            sb.Append("END:VEVENT\r\n");
        }
        return sb.ToString();
    }

    public static string Todo(MapiMessage m)
    {
        var p = m.Props;
        var sb = new StringBuilder("BEGIN:VTODO\r\n");
        Line(sb, "UID", Uid(m, P.SearchKey));
        Line(sb, "DTSTAMP", Utc(p.GetTime(P.LastModified) ?? DateTime.UnixEpoch));
        Common(sb, m);
        // Task dates are calendar days stored as midnight UTC.
        if (p.GetTime(TaskStart) is { } s) Line(sb, "DTSTART;VALUE=DATE", Day(s));
        if (p.GetTime(TaskDue) is { } d) Line(sb, "DUE;VALUE=DATE", Day(d));
        int status = p.GetInt(TaskStatus) ?? 0;
        Line(sb, "STATUS", status switch { 1 => "IN-PROCESS", 2 => "COMPLETED", 4 => "CANCELLED", _ => "NEEDS-ACTION" });
        if (p.GetDouble(TaskPercent) is double pct && pct is >= 0 and <= 1) Line(sb, "PERCENT-COMPLETE", ((int)Math.Round(pct * 100)).ToString());
        if (status == 2 && p.GetTime(TaskDone) is { } done) Line(sb, "COMPLETED", Utc(done));
        sb.Append("END:VTODO\r\n");
        return sb.ToString();
    }

    static string? Address(params string?[] candidates) => candidates.FirstOrDefault(a => a != null && a.Contains('@') && !a.StartsWith('/'));

    public static string Contact(MapiMessage m)
    {
        var p = m.Props;
        string S(int id) => p.GetString(id) ?? "";
        string N(int lid) => p.GetString((PropSets.Address, lid)) ?? "";
        var sb = new StringBuilder("BEGIN:VCARD\r\nVERSION:3.0\r\nPRODID:-//PST MBOX Converter//PT-BR\r\n");
        string company = S(0x3A16), name = S(P.DisplayName);
        if (name == "") name = m.Subject != "" ? m.Subject : company != "" ? company : "(sem nome)";
        Line(sb, "FN", Esc(name));
        Line(sb, "N", string.Join(";", new[] { S(0x3A11), S(0x3A06), S(0x3A44), S(0x3A45), S(0x3A05) }.Select(Esc)));
        if (company != "" || S(0x3A18) != "") Line(sb, "ORG", Esc(company) + (S(0x3A18) != "" ? ";" + Esc(S(0x3A18)) : ""));
        Line(sb, "TITLE", Esc(S(0x3A17)));
        Line(sb, "ROLE", Esc(S(0x3A46)));
        Line(sb, "NICKNAME", Esc(S(0x3A4F)));
        foreach (int b in new[] { 0x8083, 0x8093, 0x80A3 })
        {
            string mail = N(b);
            // Exchange contacts keep the SMTP address in the "original display name".
            if (!mail.Contains('@') || mail.StartsWith('/')) mail = N(b + 1).Contains('@') ? N(b + 1) : mail;
            Line(sb, b == 0x8083 ? "EMAIL;TYPE=INTERNET,PREF" : "EMAIL;TYPE=INTERNET", Esc(mail));
        }
        foreach (var (id, type) in new (int, string)[]
        {
            (0x3A08, "WORK,VOICE"), (0x3A1B, "WORK,VOICE"), (0x3A09, "HOME,VOICE"), (0x3A2F, "HOME,VOICE"), (0x3A1C, "CELL,VOICE"), (0x3A1F, "VOICE"),
            (0x3A24, "WORK,FAX"), (0x3A25, "HOME,FAX"), (0x3A21, "PAGER"), (0x3A1E, "CAR"), (0x3A1A, "PREF"), (0x3A2E, "VOICE"), (0x3A02, "VOICE")
        }) Line(sb, "TEL;TYPE=" + type, Esc(S(id)));
        void Adr(string type, params string[] parts)
        {
            if (parts.Any(x => x != "")) Line(sb, "ADR;TYPE=" + type, ";;" + string.Join(";", parts.Select(Esc)));
        }
        Adr("WORK", N(0x8045), N(0x8046), N(0x8047), N(0x8048), N(0x8049));
        Adr("HOME", S(0x3A5D), S(0x3A59), S(0x3A5C), S(0x3A5B), S(0x3A5A));
        Adr("POSTAL", S(0x3A63), S(0x3A5F), S(0x3A62), S(0x3A61), S(0x3A60));
        Line(sb, "URL;TYPE=WORK", Esc(S(0x3A51)));
        Line(sb, "URL;TYPE=HOME", Esc(S(0x3A50)));
        Line(sb, "IMPP", N(0x8062) != "" ? "x-apple:" + Esc(N(0x8062)) : null);
        if (p.GetTime(0x3A42) is { } bday) Line(sb, "BDAY", bday.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));
        if (p.GetTime(0x3A41) is { } anniversary) Line(sb, "X-ANNIVERSARY", anniversary.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));
        Line(sb, "X-SPOUSE", Esc(S(0x3A48)));
        Line(sb, "X-MANAGER", Esc(S(0x3A4E)));
        Line(sb, "X-ASSISTANT", Esc(S(0x3A30)));
        Line(sb, "NOTE", Esc((p.GetString(P.Body) ?? "").TrimEnd()));
        Line(sb, "CATEGORIES", string.Join(",", p.GetStrings(PropName.Keywords).Select(Esc)));
        foreach (var a in m.Attachments.Where(a => a.Open != null && string.Equals(a.Props.GetString(P.AttachLongName), "ContactPicture.jpg", StringComparison.OrdinalIgnoreCase)).Take(1))
        {
            using var s = a.Open!();
            var ms = new MemoryStream();
            s.CopyTo(ms);
            Line(sb, "PHOTO;ENCODING=b;TYPE=JPEG", Convert.ToBase64String(ms.GetBuffer(), 0, (int)ms.Length));
        }
        Line(sb, "REV", p.GetTime(P.LastModified) is { } rev ? Utc(rev) : null);
        return sb.Append("END:VCARD\r\n").ToString();
    }

    /// <summary>AppointmentRecurrencePattern ([MS-OXOCAL] 2.2.1.44).</summary>
    sealed class Recurrence
    {
        public DateTime First;
        public string Rule = "";
        public readonly List<DateTime> Deleted = [];
        public readonly List<(DateTime Original, DateTime Start, DateTime End, string? Subject, string? Location)> Changed = [];

        static DateTime Minutes(uint m) => new DateTime(1601, 1, 1).AddMinutes(m);

        public static Recurrence? Parse(byte[] b)
        {
            try
            {
                int o = 4;
                int I2() { o += 2; return BinaryPrimitives.ReadUInt16LittleEndian(b.AsSpan(o - 2)); }
                uint I4() { o += 4; return BinaryPrimitives.ReadUInt32LittleEndian(b.AsSpan(o - 4)); }
                int frequency = I2(), pattern = I2();
                I2(); // calendar type
                I4(); // first date-time
                uint period = Math.Max(1, I4());
                I4(); // sliding flag
                static string Days(uint mask) => string.Join(",", new[] { "SU", "MO", "TU", "WE", "TH", "FR", "SA" }.Where((_, i) => (mask >> i & 1) != 0));
                string rule;
                uint a = 0, n = 0;
                switch (pattern)
                {
                    case 0: rule = $"FREQ=DAILY;INTERVAL={Math.Max(1, period / 1440)}"; break;
                    case 1: a = I4(); rule = $"FREQ=WEEKLY;INTERVAL={period};BYDAY={Days(a)}"; break;
                    case 2 or 4: a = I4(); rule = Monthly(period) + ";BYMONTHDAY=" + (a >= 31 || pattern == 4 ? -1 : (int)a); break;
                    case 3: a = I4(); n = I4(); rule = Monthly(period) + $";BYDAY={Days(a)};BYSETPOS={(n >= 5 ? -1 : (int)n)}"; break;
                    default: return null;
                }
                bool yearly = frequency == 0x200D;
                string Monthly(uint p) => frequency == 0x200D ? $"FREQ=YEARLY;INTERVAL={Math.Max(1, p / 12)}" : $"FREQ=MONTHLY;INTERVAL={p}";
                uint endType = I4(), count = I4();
                I4(); // first day of week
                var deleted = new List<DateTime>();
                uint k = I4();
                for (uint i = 0; i < k; i++) deleted.Add(Minutes(I4()));
                k = I4();
                for (uint i = 0; i < k; i++) I4(); // modified days, repeated below
                var startDate = Minutes(I4());
                var endDate = Minutes(I4());
                if (yearly) rule += ";BYMONTH=" + startDate.Month;
                I4(); I4(); // reader and writer versions
                uint startOffset = I4();
                I4(); // end offset
                var r = new Recurrence { First = startDate.AddMinutes(startOffset) };
                if (endType == 0x2022) rule += ";COUNT=" + count;
                else if (endType == 0x2021) rule += ";UNTIL=" + Floating(endDate.Date.AddMinutes(startOffset));
                r.Rule = rule;
                int changes = I2();
                for (int i = 0; i < changes; i++)
                {
                    DateTime s = Minutes(I4()), e = Minutes(I4()), original = Minutes(I4());
                    int f = I2();
                    string? subject = null, location = null;
                    string Str() { I2(); int len = I2(); o += len; return Encoding.GetEncoding(1252).GetString(b, o - len, len); }
                    if ((f & 1) != 0) subject = Str();
                    if ((f & 2) != 0) I4();
                    if ((f & 4) != 0) I4();
                    if ((f & 8) != 0) I4();
                    if ((f & 0x10) != 0) location = Str();
                    if ((f & 0x20) != 0) I4();
                    if ((f & 0x40) != 0) I4();
                    if ((f & 0x80) != 0) I4();
                    if ((f & 0x100) != 0) I4();
                    r.Changed.Add((original, s, e, subject, location));
                }
                // A changed occurrence is also listed as deleted.
                r.Deleted.AddRange(deleted.Where(d => !r.Changed.Any(c => c.Original.Date == d.Date)));
                return r;
            }
            catch (ArgumentOutOfRangeException) { return null; }
        }
    }
}
