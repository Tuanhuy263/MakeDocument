using System.Windows;
using System.Windows.Media;
using Wpf.Ui.Controls;

namespace DocConverter.App;

public partial class MainWindow : FluentWindow
{
    readonly MainViewModel _vm = new(App.Settings);

    public MainWindow()
    {
        Resources.Add("FilesCount", new FilesCountConverter());
        DataContext = _vm;
        InitializeComponent();

        // Files passed on the command line (e.g. "Open with") are added automatically.
        var args = Environment.GetCommandLineArgs().Skip(1).Where(System.IO.File.Exists).ToList();
        if (args.Count > 0)
        {
            var pdf = args.All(a => a.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase));
            var mode = _vm.Modes.First(m => m.Kind == (pdf ? DocConverter.Core.Models.ConversionKind.PdfToWord
                                                           : DocConverter.Core.Models.ConversionKind.WordToPdf));
            _vm.SelectModeCommand.Execute(mode);
            _vm.AddFiles(args);
        }
    }

    void DropZone_DragEnter(object s, DragEventArgs e) =>
        DropZone.Background = (Brush)FindResource("ControlFillColorSecondaryBrush");

    void DropZone_DragLeave(object s, DragEventArgs e) =>
        DropZone.Background = (Brush)FindResource("CardBackgroundFillColorDefaultBrush");

    void DropZone_Drop(object s, DragEventArgs e)
    {
        DropZone_DragLeave(s, e);
        if (_vm.IsBusy) return;
        if (e.Data.GetData(DataFormats.FileDrop) is string[] files) _vm.AddFiles(files);
    }
}

public sealed class FilesCountConverter : System.Windows.Data.IMultiValueConverter
{
    public object Convert(object[] values, Type t, object? p, System.Globalization.CultureInfo c) =>
        values.Length > 0 && values[0] is int n ? Loc.T("files_count", n) : "";
    public object[] ConvertBack(object v, Type[] t, object? p, System.Globalization.CultureInfo c) => throw new NotSupportedException();
}
