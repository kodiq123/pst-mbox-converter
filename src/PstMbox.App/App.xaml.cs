using System.IO;
using System.Windows;

namespace PstMbox.App;

public partial class App : Application
{
    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);
        DispatcherUnhandledException += (_, x) =>
        {
            var log = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "PST MBOX Converter", "erro.log");
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(log)!);
                File.AppendAllText(log, $"{DateTime.Now:O}\n{x.Exception}\n\n");
            }
            catch (IOException) { }
            MessageBox.Show($"Ocorreu um erro inesperado: {x.Exception.Message}\n\nDetalhes em {log}", "PST MBOX Converter", MessageBoxButton.OK, MessageBoxImage.Error);
            x.Handled = true;
        };
    }
}
