using System.Net;
using System.Text;

namespace PstMbox.Conversion;

public sealed record Progress(string Stage, string Folder, int Done, int Total);

public sealed class ConversionOptions
{
    /// <summary>Keep Outlook-only properties in private headers, so converting back restores them.</summary>
    public bool KeepOutlookProps { get; init; } = true;
    /// <summary>Also produce .vcf and .ics files Thunderbird can import.</summary>
    public bool ExportContactsAndCalendar { get; init; } = true;
    /// <summary>Include messages deleted in Thunderbird but still physically in the mbox.</summary>
    public bool IncludeDeleted { get; init; }
    /// <summary>Reopen the result and compare counts.</summary>
    public bool Verify { get; init; } = true;
    /// <summary>Where report and .vcf/.ics files go; the output directory when null.</summary>
    public string? ReportDirectory { get; init; }
}

public sealed class FolderResult
{
    public required string Path { get; init; }
    public int Source { get; set; }
    public int Converted { get; set; }
    public int Verified { get; set; } = -1;
    public string Note { get; set; } = "";
}

public enum Severity { Info, Warning, Error }

public sealed class ConversionReport
{
    const int MaxIssues = 5000;

    public string Title { get; set; } = "";
    public string Source { get; set; } = "";
    public string Output { get; set; } = "";
    public string? ReportFile { get; private set; }
    public DateTime Started { get; } = DateTime.Now;
    public TimeSpan Elapsed { get; private set; }
    public List<FolderResult> Folders { get; } = [];
    public List<(Severity Level, string Text)> Issues { get; } = [];
    public int SuppressedIssues { get; private set; }

    public int SourceCount => Folders.Sum(f => f.Source);
    public int Converted => Folders.Sum(f => f.Converted);
    public int Failed => SourceCount - Converted;
    public bool VerificationFailed => Folders.Any(f => f.Verified >= 0 && f.Verified != f.Converted);
    public bool Success => Failed == 0 && !VerificationFailed;

    internal void Add(Severity level, string text)
    {
        if (Issues.Count < MaxIssues) Issues.Add((level, text));
        else SuppressedIssues++;
    }

    internal void Save(string directory, string name)
    {
        Elapsed = DateTime.Now - Started;
        static string E(object? s) => WebUtility.HtmlEncode(s?.ToString() ?? "");
        var sb = new StringBuilder();
        sb.Append($$"""
            <!doctype html><html lang="pt-BR"><meta charset="utf-8"><title>Relatório de conversão</title>
            <style>body{font:15px/1.5 "Segoe UI",sans-serif;margin:40px auto;max-width:960px;padding:0 20px;color:#1c2430}h1{font-size:24px;margin:0}h2{font-size:17px;margin-top:32px}
            table{border-collapse:collapse;width:100%}td,th{padding:6px 10px;border-bottom:1px solid #dde2e8;text-align:left}td.n,th.n{text-align:right;font-variant-numeric:tabular-nums}
            .status{padding:12px 16px;margin:20px 0;border-left:4px solid {{(Success ? "#1a7f4b" : "#b42318")}};background:{{(Success ? "#eef8f2" : "#fdf0ee")}}}.bad{color:#b42318;font-weight:600}p.meta{color:#5a6675;overflow-wrap:anywhere}</style>
            <h1>{{E(Title)}}</h1><p class="meta">Origem: {{E(Source)}}<br>Destino: {{E(Output)}}<br>Início: {{E(Started.ToString("dd/MM/yyyy HH:mm:ss"))}} · Duração: {{E(Elapsed.ToString(@"hh\:mm\:ss"))}}</p>
            <div class="status"><strong>{{(Success ? "Conversão concluída sem perdas." : "Conversão concluída com pendências.")}}</strong> {{Converted}} de {{SourceCount}} itens convertidos{{(Failed > 0 ? $", {Failed} não convertidos" : "")}}.</div>
            <h2>Pastas</h2><table><tr><th>Pasta<th class="n">Na origem<th class="n">Convertidos<th class="n">Conferidos<th>Observação
            """);
        foreach (var f in Folders)
        {
            bool bad = f.Source != f.Converted || f.Verified >= 0 && f.Verified != f.Converted;
            sb.Append($"<tr{(bad ? " class=\"bad\"" : "")}><td>{E(f.Path)}<td class=\"n\">{f.Source}<td class=\"n\">{f.Converted}<td class=\"n\">{(f.Verified < 0 ? "—" : f.Verified)}<td>{E(f.Note)}");
        }
        sb.Append("</table>");
        if (Issues.Count > 0)
        {
            sb.Append("<h2>Ocorrências</h2><table>");
            foreach (var (level, text) in Issues)
                sb.Append($"<tr{(level == Severity.Error ? " class=\"bad\"" : "")}><td>{(level switch { Severity.Error => "Erro", Severity.Warning => "Aviso", _ => "Informação" })}<td>{E(text)}");
            sb.Append("</table>");
            if (SuppressedIssues > 0) sb.Append($"<p>Mais {SuppressedIssues} ocorrências não listadas.</p>");
        }
        sb.Append("</html>");
        Directory.CreateDirectory(directory);
        ReportFile = Path.Combine(directory, $"{name} - relatório {Started:yyyy-MM-dd HH.mm.ss}.html");
        File.WriteAllText(ReportFile, sb.ToString(), new UTF8Encoding(false));
    }
}
