using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Shell;
using Microsoft.Win32;
using PstMbox.Conversion;
using PstMbox.Mbox;
using PstMbox.Pst;
using static PstMbox.Conversion.Words;

namespace PstMbox.App;

public partial class MainWindow : Window
{
    string? _source, _suggested;
    string _displayName = "";
    FolderNode? _root;
    ConversionReport? _report;
    CancellationTokenSource? _cancel;
    bool _loading;

    public MainWindow()
    {
        InitializeComponent();
        TaskbarItemInfo = new TaskbarItemInfo();
        var profiles = ThunderbirdProfile.Find();
        Profiles.ItemsSource = profiles;
        Profiles.SelectedIndex = profiles.Count > 0 ? 0 : -1;
        TargetThunderbird.IsEnabled = PickProfile.IsEnabled = profiles.Count > 0;
        if (profiles.Count == 0) TargetThunderbird.ToolTip = "Nenhum perfil do Thunderbird foi encontrado neste computador.";
        FolderNode.Changed += UpdateReady;
        ResetSource();
        // "Open with" and shortcuts pass the file as an argument.
        Loaded += async (_, _) =>
        {
            if (Environment.GetCommandLineArgs().Skip(1).FirstOrDefault() is { } path && (File.Exists(path) || Directory.Exists(path))) await Open(path);
        };
    }

    bool OutlookSource => ToMbox.IsChecked == true;
    bool IntoThunderbird => OutlookSource && TargetThunderbird.IsChecked == true;
    bool Busy => _cancel != null || _loading;

    static bool IsOutlookFile(string path) => Path.GetExtension(path).ToLowerInvariant() is ".pst" or ".ost";

    void OnDirection(object sender, RoutedEventArgs e) { if (IsInitialized) ResetSource(); }

    void ResetSource()
    {
        _source = _suggested = null;
        _root = null;
        SourceBox.Text = TargetBox.Text = "";
        Tree.ItemsSource = null;
        Tree.Visibility = Visibility.Collapsed;
        TreeHint.Visibility = Visibility.Visible;
        ResultPanel.Visibility = Visibility.Collapsed;
        SourceTitle.Text = OutlookSource ? "Arquivo do Outlook" : "Correio do Thunderbird";
        TreeHint.Text = OutlookSource
            ? "Escolha um arquivo .pst ou .ost, ou arraste-o para esta janela. O original é aberto somente para leitura."
            : "Escolha uma conta do Thunderbird, uma pasta com arquivos MBOX ou um único arquivo MBOX. Os originais são abertos somente para leitura.";
        var outlook = OutlookSource ? Visibility.Visible : Visibility.Collapsed;
        var thunderbird = OutlookSource ? Visibility.Collapsed : Visibility.Visible;
        MboxTarget.Visibility = KeepProps.Visibility = ExportPim.Visibility = Hidden.Visibility = outlook;
        PickFolder.Visibility = PickProfile.Visibility = Deleted.Visibility = thunderbird;
        ShowTarget();
        Status.Text = "";
        UpdateReady();
    }

    void OnTargetKind(object sender, RoutedEventArgs e) { if (IsInitialized) { ShowTarget(); UpdateReady(); } }

    void ShowTarget()
    {
        Profiles.Visibility = IntoThunderbird ? Visibility.Visible : Visibility.Collapsed;
        PathTarget.Visibility = IntoThunderbird ? Visibility.Collapsed : Visibility.Visible;
    }

    void OnTargetText(object sender, TextChangedEventArgs e) => UpdateReady();

    void UpdateReady()
    {
        if (Go == null || Status == null) return;
        int folders = _root?.All().Count(n => n.Checked && n.Name != "") ?? 0;
        Go.IsEnabled = !Busy && folders > 0 && (IntoThunderbird ? Profiles.SelectedItem != null : TargetBox.Text.Trim() != "");
        if (_root != null && !Busy) Status.Text = folders == 0 ? "Nenhuma pasta selecionada" : Count(folders, "pasta selecionada", "pastas selecionadas");
    }

    async void OnPickSourceFile(object sender, RoutedEventArgs e)
    {
        var d = new OpenFileDialog { Title = "Escolher arquivo", Filter = OutlookSource ? "Arquivos do Outlook (*.pst;*.ost)|*.pst;*.ost|Todos os arquivos|*.*" : "Todos os arquivos|*.*|MBOX (*.mbox;*.mbx)|*.mbox;*.mbx" };
        if (d.ShowDialog(this) == true) await Load(d.FileName);
    }

    async void OnPickSourceFolder(object sender, RoutedEventArgs e)
    {
        var d = new OpenFolderDialog { Title = "Escolher a pasta com os arquivos MBOX" };
        if (d.ShowDialog(this) == true) await Load(d.FolderName);
    }

    void OnPickProfile(object sender, RoutedEventArgs e)
    {
        var menu = new ContextMenu { PlacementTarget = PickProfile, Placement = System.Windows.Controls.Primitives.PlacementMode.Bottom };
        foreach (var p in Profiles.Items.Cast<ThunderbirdProfile>())
            foreach (var (name, path) in p.Accounts())
            {
                // Underscores would otherwise turn into access keys.
                var item = new MenuItem { Header = $"{name}  ({p.Name})".Replace("_", "__") };
                item.Click += async (_, _) => await Load(path, name);
                menu.Items.Add(item);
            }
        if (menu.Items.Count == 0) menu.Items.Add(new MenuItem { Header = "Nenhuma conta com mensagens no disco", IsEnabled = false });
        menu.IsOpen = true;
    }

    void OnDragOver(object sender, DragEventArgs e)
    {
        e.Effects = !Busy && e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;
        e.Handled = true;
    }

    async void OnDrop(object sender, DragEventArgs e)
    {
        if (!Busy && e.Data.GetData(DataFormats.FileDrop) is string[] { Length: > 0 } files) await Open(files[0]);
    }

    /// <summary>Picks the direction from what was given.</summary>
    async Task Open(string path)
    {
        (File.Exists(path) && IsOutlookFile(path) ? ToMbox : ToPst).IsChecked = true;
        await Load(path);
    }

    async Task Load(string path, string? account = null)
    {
        bool outlook = OutlookSource;
        ResetSource();
        SourceBox.Text = path;
        SetBusy(loading: true);
        Status.Text = "Lendo as pastas";
        Bar.IsIndeterminate = true;
        try
        {
            var (root, name) = await Task.Run(() => outlook ? ReadPst(path) : ReadMbox(path));
            if (root.All().Skip(1).FirstOrDefault() == null) throw new InvalidDataException(outlook ? "O arquivo não contém pastas." : "Não encontrei arquivos MBOX nesse local.");
            _root = root;
            _source = path;
            _displayName = name = account ?? name;
            Tree.ItemsSource = root.Name == "" ? root.Children : new[] { root };
            Tree.Visibility = Visibility.Visible;
            TreeHint.Visibility = Visibility.Collapsed;
            var documents = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            _suggested = outlook ? Path.Combine(documents, "Correio convertido") : Path.Combine(documents, MailTree.FileName(name) + ".pst");
            TargetBox.Text = _suggested;
        }
        catch (Exception e) when (e is PstException or IOException or UnauthorizedAccessException or InvalidDataException)
        {
            SourceBox.Text = "";
            TreeHint.Text = e is IOException && (e.HResult & 0xFFFF) is 32 or 33
                ? "O arquivo está em uso. Feche o Outlook e tente de novo."
                : "Não foi possível abrir: " + e.Message;
            Status.Text = "";
        }
        finally
        {
            Bar.IsIndeterminate = false;
            SetBusy(loading: false);
        }
    }

    static (FolderNode, string) ReadPst(string path)
    {
        using var reader = new PstReader(path);
        FolderNode Node(PstFolder f, FolderNode? parent)
        {
            var n = new FolderNode(parent == null ? reader.DisplayName : f.Name, Count(f.Messages.Count, "item", "itens"), f.Id, parent);
            foreach (var c in f.Children) n.Children.Add(Node(c, n));
            return n;
        }
        return (Node(reader.Root, null), reader.DisplayName);
    }

    static (FolderNode, string) ReadMbox(string path)
    {
        FolderNode Node(MailFolder f, FolderNode? parent)
        {
            var n = new FolderNode(f.Name, f.MessageFiles.Count > 0 ? Count(f.MessageFiles.Count, "mensagem", "mensagens")
                : f.OnServerOnly > 0 ? Count(f.OnServerOnly, "mensagem só no servidor", "mensagens só no servidor")
                : f.File == null ? "" : Size(f.Size), f, parent);
            foreach (var c in f.Children) n.Children.Add(Node(c, n));
            return n;
        }
        var name = Path.GetFileName(Path.TrimEndingDirectorySeparator(path));
        var tree = MailTree.Scan(path);
        return (Node(tree, null), tree.Name != "" ? tree.Name : name == "Local Folders" ? "Pastas locais" : Path.GetFileNameWithoutExtension(name));
    }

    static string Size(long bytes) => bytes switch
    {
        0 => "vazia",
        < 1 << 20 => $"{Math.Max(1, bytes >> 10):N0} KB",
        < 1 << 30 => $"{bytes / 1048576.0:N1} MB",
        _ => $"{bytes / 1073741824.0:N1} GB"
    };

    void OnPickTarget(object sender, RoutedEventArgs e)
    {
        if (OutlookSource)
        {
            var d = new OpenFolderDialog { Title = "Escolher a pasta de destino" };
            if (d.ShowDialog(this) == true) TargetBox.Text = d.FolderName;
            return;
        }
        var s = new SaveFileDialog { Title = "Salvar arquivo do Outlook", Filter = "Arquivo do Outlook (*.pst)|*.pst", DefaultExt = ".pst", FileName = Path.GetFileName(_suggested ?? "Correio.pst"), OverwritePrompt = false };
        if (s.ShowDialog(this) == true) TargetBox.Text = s.FileName;
    }

    void SetBusy(bool loading)
    {
        _loading = loading;
        DirectionPanel.IsEnabled = SourcePanel.IsEnabled = Tree.IsEnabled = TargetPanel.IsEnabled = !Busy;
        Bar.Visibility = Busy ? Visibility.Visible : Visibility.Hidden;
        Cancel.Visibility = _cancel != null ? Visibility.Visible : Visibility.Collapsed;
        Cancel.IsEnabled = true;
        TaskbarItemInfo.ProgressState = _cancel != null ? TaskbarItemProgressState.Normal : TaskbarItemProgressState.None;
        UpdateReady();
    }

    void Warn(string text) => MessageBox.Show(this, text, Title, MessageBoxButton.OK, MessageBoxImage.Warning);

    async void OnConvert(object sender, RoutedEventArgs e)
    {
        if (_source is not { } source || _root is not { } root || Busy) return;
        bool outlook = OutlookSource;
        string target;
        if (IntoThunderbird)
        {
            if (ThunderbirdProfile.IsRunning) { Warn("Feche o Thunderbird antes de continuar. Com ele aberto, as pastas novas podem não ser reconhecidas."); return; }
            target = ((ThunderbirdProfile)Profiles.SelectedItem).LocalFolders;
        }
        else
        {
            target = TargetBox.Text.Trim();
            if (!Path.IsPathFullyQualified(target)) { Warn("Informe o caminho completo do destino."); return; }
            if (!outlook)
            {
                if (!target.EndsWith(".pst", StringComparison.OrdinalIgnoreCase)) TargetBox.Text = target += ".pst";
                if (File.Exists(target)) { Warn("Já existe um arquivo com esse nome. Escolha outro nome para não perder o conteúdo atual."); return; }
                if (root.All().Any(n => ((MailFolder)n.Source).Index != null) && ThunderbirdProfile.IsRunning
                    && MessageBox.Show(this, "O Thunderbird está aberto. O que foi lido, marcado ou excluído há pouco pode ainda não estar gravado no disco e ficar diferente no Outlook.\n\nO ideal é fechá-lo antes. Converter mesmo assim?", Title, MessageBoxButton.YesNo, MessageBoxImage.Warning, MessageBoxResult.No) != MessageBoxResult.Yes) return;
            }
        }

        var reports = IntoThunderbird ? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "PST MBOX Converter") : null;
        var options = new ConversionOptions
        {
            KeepOutlookProps = KeepProps.IsChecked == true, ExportContactsAndCalendar = ExportPim.IsChecked == true,
            IncludeDeleted = Deleted.IsChecked == true, Verify = Verify.IsChecked == true, ReportDirectory = reports
        };
        bool hidden = Hidden.IsChecked == true;
        var chosen = root.All().Where(n => n.Checked).Select(n => n.Source).ToList();
        var name = _displayName;

        ResultPanel.Visibility = Visibility.Collapsed;
        _cancel = new CancellationTokenSource();
        var token = _cancel.Token;
        SetBusy(loading: false);
        Bar.Value = 0;
        using var progress = new ThrottledProgress(Dispatcher, Show);
        try
        {
            _report = await Task.Run(() =>
            {
                if (!outlook) return new MboxToPst(options, progress).Run((MailFolder)root.Source, source, target, name, chosen.Cast<MailFolder>().ToHashSet(), token);
                using var reader = new PstReader(source);
                return new PstToMbox(options, progress).Run(reader, target, chosen.Cast<uint>().ToHashSet(), hidden, token);
            });
            progress.Dispose();
            ShowResult(_report);
        }
        catch (OperationCanceledException)
        {
            progress.Dispose();
            ShowMessage("Conversão cancelada", "Nenhum arquivo incompleto foi deixado no destino.");
        }
        catch (Exception x) when (x is PstException or IOException or UnauthorizedAccessException or InvalidDataException)
        {
            progress.Dispose();
            ShowMessage("A conversão não foi concluída", x.Message);
        }
        finally
        {
            _cancel.Dispose();
            _cancel = null;
            SetBusy(loading: false);
        }
    }

    void Show(Progress p)
    {
        double f = p.Total > 0 ? (double)p.Done / p.Total : 0;
        Bar.Value = f * 100;
        TaskbarItemInfo.ProgressValue = f;
        Status.Text = p.Total > 0 ? $"{p.Stage}: {p.Folder} ({f:P0})" : $"{p.Stage}: {p.Folder}";
    }

    void ShowResult(ConversionReport r)
    {
        int warnings = r.Issues.Count(i => i.Level != Severity.Info) + r.SuppressedIssues;
        var text = $"{r.Converted:N0} de {Count(r.SourceCount, "item convertido", "itens convertidos")} em {Duration(r.Elapsed)}.";
        if (r.Folders.Any(f => f.Verified >= 0) && !r.VerificationFailed) text += " As contagens foram conferidas no arquivo gerado.";
        if (warnings > 0) text += $" {Count(warnings, "ocorrência está descrita", "ocorrências estão descritas")} no relatório.";
        ShowMessage(r.Headline, text);
        OpenReport.Visibility = r.ReportFile != null ? Visibility.Visible : Visibility.Collapsed;
        OpenTarget.Visibility = Visibility.Visible;
    }

    void ShowMessage(string title, string text)
    {
        ResultTitle.Text = title;
        ResultText.Text = text;
        OpenReport.Visibility = OpenTarget.Visibility = Visibility.Collapsed;
        ResultPanel.Visibility = Visibility.Visible;
    }

    void OnCancel(object sender, RoutedEventArgs e)
    {
        Cancel.IsEnabled = false;
        Status.Text = "Cancelando";
        _cancel?.Cancel();
    }

    void OnOpenReport(object sender, RoutedEventArgs e)
    {
        if (_report?.ReportFile is { } f && File.Exists(f)) Process.Start(new ProcessStartInfo(f) { UseShellExecute = true })?.Dispose();
    }

    void OnOpenTarget(object sender, RoutedEventArgs e)
    {
        if (_report?.Output is not { } o) return;
        Process.Start("explorer.exe", File.Exists(o) ? $"/select,\"{o}\"" : $"\"{o}\"")?.Dispose();
    }

    protected override void OnClosing(CancelEventArgs e)
    {
        base.OnClosing(e);
        if (_cancel == null) return;
        e.Cancel = true;
        if (MessageBox.Show(this, "Há uma conversão em andamento. Deseja cancelá-la?", Title, MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes) _cancel?.Cancel();
    }

    /// <summary>Keeps only the latest report and shows it ten times a second.</summary>
    sealed class ThrottledProgress : IProgress<Progress>, IDisposable
    {
        readonly System.Windows.Threading.DispatcherTimer _timer;
        readonly Action<Progress> _show;
        Progress? _last;

        public ThrottledProgress(System.Windows.Threading.Dispatcher dispatcher, Action<Progress> show)
        {
            _show = show;
            _timer = new(TimeSpan.FromMilliseconds(100), System.Windows.Threading.DispatcherPriority.Normal, (_, _) => Flush(), dispatcher);
        }

        void Flush() { if (Interlocked.Exchange(ref _last, null) is { } p) _show(p); }
        public void Report(Progress p) => Interlocked.Exchange(ref _last, p);
        public void Dispose() => _timer.Stop();
    }
}
