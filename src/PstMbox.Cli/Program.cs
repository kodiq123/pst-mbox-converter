using System.Text;
using PstMbox.Conversion;
using PstMbox.Mbox;
using PstMbox.Pst;

Console.OutputEncoding = Encoding.UTF8;
const string Help = """
    PST MBOX Converter

    Uso:
      pstmbox info     <arquivo.pst|.ost>
      pstmbox pst2mbox <arquivo.pst|.ost> <pasta de destino> [opções]
      pstmbox mbox2pst <pasta ou arquivo mbox> <destino.pst> [opções]

    Opções:
      --sem-propriedades   pst2mbox: não guarda as propriedades exclusivas do Outlook nas mensagens
      --sem-conferencia    não relê o resultado para conferir as contagens
      --pastas-ocultas     pst2mbox: inclui pastas internas que o Outlook não mostra
      --excluidas          mbox2pst: inclui mensagens excluídas ainda não compactadas

    Código de saída: 0 sem perdas, 1 com pendências (veja o relatório), 2 erro.
    """;

var flags = args.Where(a => a.StartsWith("--", StringComparison.Ordinal)).ToHashSet();
var pos = args.Where(a => !a.StartsWith("--", StringComparison.Ordinal)).ToArray();
var unknown = flags.Except(["--sem-propriedades", "--sem-conferencia", "--pastas-ocultas", "--excluidas", "--help"]).ToList();
if (pos.Length == 0 || flags.Contains("--help")) { Console.WriteLine(Help); return pos.Length == 0 && flags.Count == 0 ? 2 : 0; }
if (unknown.Count > 0) { Console.Error.WriteLine("Opção desconhecida: " + string.Join(", ", unknown)); return 2; }

using var cancel = new CancellationTokenSource();
Console.CancelKeyPress += (_, e) => { e.Cancel = true; cancel.Cancel(); };
var options = new ConversionOptions
{
    KeepOutlookProps = !flags.Contains("--sem-propriedades"),
    Verify = !flags.Contains("--sem-conferencia"),
    IncludeDeleted = flags.Contains("--excluidas")
};
var progress = new ConsoleProgress();
try
{
    switch (pos[0], pos.Length)
    {
        case ("info", 2):
            using (var r = new PstReader(pos[1]))
            {
                Console.WriteLine($"{pos[1]}\nFormato: {r.Format}\n");
                Print(r.Root, 0, r.DisplayName);
                foreach (var f in r.Outside) Console.WriteLine($"(oculta) {f.Name}: {f.Messages.Count}");
                foreach (var w in r.Warnings) Console.WriteLine("Aviso: " + w);
            }
            return 0;
        case ("pst2mbox", 3):
            using (var r = new PstReader(pos[1]))
                return Finish(new PstToMbox(options, progress).Run(r, pos[2], null, flags.Contains("--pastas-ocultas"), cancel.Token));
        case ("mbox2pst", 3):
            return Finish(new MboxToPst(options, progress).Run(MailTree.Scan(pos[1]), pos[1], pos[2], Path.GetFileNameWithoutExtension(pos[2]), null, cancel.Token));
        default:
            Console.Error.WriteLine(Help);
            return 2;
    }
}
catch (OperationCanceledException) { Console.Error.WriteLine("\nCancelado. Nenhum arquivo incompleto foi deixado no destino."); return 2; }
catch (Exception e) when (e is PstException or IOException or UnauthorizedAccessException or InvalidDataException) { Console.Error.WriteLine("\nErro: " + e.Message); return 2; }

static void Print(PstFolder f, int depth, string name)
{
    Console.WriteLine($"{new string(' ', depth * 2)}{name}  {f.Messages.Count}");
    foreach (var c in f.Children) Print(c, depth + 1, c.Name);
}

static int Finish(ConversionReport r)
{
    if (!Console.IsOutputRedirected) Console.Write("\r" + new string(' ', 78) + "\r");
    foreach (var (level, text) in r.Issues.Where(i => i.Level != Severity.Info).Take(20)) Console.WriteLine($"{(level == Severity.Error ? "Erro" : "Aviso")}: {text}");
    Console.WriteLine($"{r.Converted:N0} de {Words.Count(r.SourceCount, "item convertido", "itens convertidos")} em {Words.Duration(r.Elapsed)}.\nDestino: {r.Output}\nRelatório: {r.ReportFile}");
    return r.Success ? 0 : 1;
}

/// <summary>Reports synchronously: Progress&lt;T&gt; would print out of order in a console.</summary>
sealed class ConsoleProgress : IProgress<Progress>
{
    public void Report(Progress p)
    {
        if (Console.IsOutputRedirected) return;
        var text = $"{p.Stage} {(p.Total > 0 ? p.Done * 100L / p.Total : 0),3}%  {p.Folder}";
        Console.Write("\r" + (text.Length > 78 ? text[..78] : text.PadRight(78)));
    }
}
