using System.Collections.ObjectModel;
using System.Diagnostics;
using System.IO;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using DocConverter.Core;
using DocConverter.Core.Converters;
using DocConverter.Core.Models;

namespace DocConverter.App;

public partial class ModeItem : ObservableObject
{
    public ConversionKind Kind { get; init; }
    public string TitleKey { get; init; } = "";
    public string DescKey { get; init; } = "";
    public string From { get; init; } = "";
    public string To { get; init; } = "";
    public string FromBrush { get; init; } = "#2B579A";
    public string ToBrush { get; init; } = "#D9381E";
    [ObservableProperty] private bool _isSelected;
}

public partial class TemplateItem : ObservableObject
{
    public SlideTemplate Template { get; init; } = SlideTemplate.All[0];
    public string Id => Template.Id;
    public string NameKey => "tpl_" + Template.Id;
    public string Background => "#" + Template.TitleSlideBg;
    public string Accent => "#" + Template.Accent;
    public string Paper => "#" + Template.Background;
    public string Line => "#" + Template.TitleColor;
    [ObservableProperty] private bool _isSelected;
}

public enum FileState { Ready, Converting, Done, Failed, Invalid }

public partial class FileItem : ObservableObject
{
    public string Path { get; init; } = "";
    public string Name => System.IO.Path.GetFileName(Path);
    public string Size { get; init; } = "";

    [ObservableProperty, NotifyPropertyChangedFor(nameof(StatusText), nameof(IsDone), nameof(IsFailed), nameof(IsBusy))]
    private FileState _state = FileState.Ready;
    [ObservableProperty] private int _progress;
    [ObservableProperty] private string? _outputPath;
    [ObservableProperty, NotifyPropertyChangedFor(nameof(HasDetails))] private string? _details;
    [ObservableProperty, NotifyPropertyChangedFor(nameof(StatusText))] private string _resultInfo = "";

    public bool HasDetails => !string.IsNullOrWhiteSpace(Details);
    public bool IsDone => State == FileState.Done;
    public bool IsFailed => State is FileState.Failed or FileState.Invalid;
    public bool IsBusy => State == FileState.Converting;

    public string StatusText => State switch
    {
        FileState.Ready => Loc.T("status_ready"),
        FileState.Converting => Loc.T("status_converting"),
        FileState.Done => Loc.T("status_done") + (ResultInfo.Length > 0 ? " · " + ResultInfo : ""),
        _ => Loc.T("status_failed")
    };

    public void RefreshText() => OnPropertyChanged(nameof(StatusText));
}

public partial class MainViewModel : ObservableObject
{
    public ObservableCollection<ModeItem> Modes { get; } = new()
    {
        new() { Kind = ConversionKind.WordToPdf, TitleKey = "mode_w2p", DescKey = "desc_w2p", From = "W", To = "PDF", FromBrush = "#2B579A", ToBrush = "#D9381E" },
        new() { Kind = ConversionKind.PdfToWord, TitleKey = "mode_p2w", DescKey = "desc_p2w", From = "PDF", To = "W", FromBrush = "#D9381E", ToBrush = "#2B579A" },
        new() { Kind = ConversionKind.WordToSlides, TitleKey = "mode_w2s", DescKey = "desc_w2s", From = "W", To = "P", FromBrush = "#2B579A", ToBrush = "#C43E1C" },
        new() { Kind = ConversionKind.PdfToSlides, TitleKey = "mode_p2s", DescKey = "desc_p2s", From = "PDF", To = "P", FromBrush = "#D9381E", ToBrush = "#C43E1C" },
    };
    public ObservableCollection<TemplateItem> Templates { get; } =
        new(SlideTemplate.All.Select(t => new TemplateItem { Template = t }));
    public ObservableCollection<FileItem> Files { get; } = new();
    public IReadOnlyList<LanguageItem> Languages => Loc.Languages;

    readonly AppSettings _settings;

    [ObservableProperty, NotifyPropertyChangedFor(nameof(IsSlideMode), nameof(IsPdfSlideMode), nameof(DropKey), nameof(HeaderTitleKey), nameof(HeaderDescKey))]
    private ModeItem _selected;
    [ObservableProperty, NotifyPropertyChangedFor(nameof(OutputDirDisplay), nameof(HasCustomOutput))] private string _outputDir = "";
    [ObservableProperty, NotifyCanExecuteChangedFor(nameof(ConvertCommand), nameof(CancelCommand))] private bool _isBusy;
    [ObservableProperty] private string _message = "";
    [ObservableProperty] private bool _pdfAsImages;
    [ObservableProperty] private LanguageItem _language;
    [ObservableProperty] private bool _isDark;
    [ObservableProperty] private string _templateId = "corporate";

    CancellationTokenSource? _cts;

    public MainViewModel(AppSettings settings)
    {
        _settings = settings;
        _selected = Modes[0]; _selected.IsSelected = true;
        _language = Loc.Languages.FirstOrDefault(l => l.Code == (settings.Language ?? DetectLanguage())) ?? Loc.Languages[0];
        Loc.Instance.Language = _language.Code;
        _isDark = settings.Dark;
        _outputDir = settings.OutputDir;
        _pdfAsImages = settings.PdfAsImages;
        _templateId = settings.TemplateId;
        foreach (var t in Templates) t.IsSelected = t.Id == _templateId;
    }

    static string DetectLanguage() =>
        System.Globalization.CultureInfo.CurrentUICulture.TwoLetterISOLanguageName switch
        { "vi" => "vi", "ja" => "ja", "fr" => "fr", _ => "en" };

    public bool IsSlideMode => Selected.Kind is ConversionKind.WordToSlides or ConversionKind.PdfToSlides;
    public bool IsPdfSlideMode => Selected.Kind == ConversionKind.PdfToSlides;
    public string DropKey => IsPdfInput ? "drop_pdf" : "drop_word";
    public string HeaderTitleKey => Selected.TitleKey;
    public string HeaderDescKey => Selected.DescKey;
    public bool HasCustomOutput => !string.IsNullOrWhiteSpace(OutputDir);
    public string OutputDirDisplay => HasCustomOutput ? OutputDir : Loc.T("same_as_source");
    bool IsPdfInput => Selected.Kind is ConversionKind.PdfToWord or ConversionKind.PdfToSlides;
    public string[] Extensions => IsPdfInput ? new[] { ".pdf" } : new[] { ".docx" };

    partial void OnLanguageChanged(LanguageItem value)
    {
        Loc.Instance.Language = value.Code;
        OnPropertyChanged(nameof(OutputDirDisplay));
        foreach (var f in Files) f.RefreshText();
        _settings.Language = value.Code; _settings.Save();
    }
    partial void OnIsDarkChanged(bool value)
    {
        Wpf.Ui.Appearance.ApplicationThemeManager.Apply(
            value ? Wpf.Ui.Appearance.ApplicationTheme.Dark : Wpf.Ui.Appearance.ApplicationTheme.Light);
        _settings.Dark = value; _settings.Save();
    }
    partial void OnTemplateIdChanged(string value) { _settings.TemplateId = value; _settings.Save(); }
    partial void OnPdfAsImagesChanged(bool value) { _settings.PdfAsImages = value; _settings.Save(); }
    partial void OnOutputDirChanged(string value) { _settings.OutputDir = value; _settings.Save(); }

    [RelayCommand]
    void SelectMode(ModeItem m)
    {
        if (IsBusy || m == Selected) return;
        foreach (var x in Modes) x.IsSelected = false;
        m.IsSelected = true; Selected = m;
        Files.Clear(); Message = "";
    }

    [RelayCommand]
    void SelectTemplate(TemplateItem t)
    {
        foreach (var x in Templates) x.IsSelected = false;
        t.IsSelected = true; TemplateId = t.Id;
    }

    public void AddFiles(IEnumerable<string> paths)
    {
        foreach (var p in paths)
        {
            if (Files.Any(f => f.Path == p)) continue;
            var err = FileValidator.Validate(p, Extensions);
            long len = 0; try { len = new FileInfo(p).Length; } catch { }
            var item = new FileItem { Path = p, Size = FormatSize(len), State = err == null ? FileState.Ready : FileState.Invalid };
            if (err != null) item.Details = LocalizeError(err);
            Files.Add(item);
        }
        Message = "";
    }

    static string FormatSize(long b) => b switch
    {
        < 1024 => $"{b} B", < 1024 * 1024 => $"{b / 1024.0:0.#} KB", _ => $"{b / 1024.0 / 1024:0.#} MB"
    };

    string LocalizeError(string e)
    {
        if (e.StartsWith("File not found")) return Loc.T("err_notfound");
        if (e.StartsWith("File is empty")) return Loc.T("err_empty");
        if (e.StartsWith("Unsupported")) return Loc.T("err_unsupported", string.Join(", ", Extensions));
        return e;
    }

    [RelayCommand] void Clear() { if (!IsBusy) { Files.Clear(); Message = ""; } }
    [RelayCommand] void Remove(FileItem f) { if (!IsBusy) Files.Remove(f); }
    [RelayCommand] void ResetOutput() => OutputDir = "";

    [RelayCommand(CanExecute = nameof(CanConvert))]
    async Task ConvertAsync()
    {
        var conv = ConverterFactory.Create(Selected.Kind);
        if (conv == null) return;
        IsBusy = true; _cts = new CancellationTokenSource(); Message = "";
        var opts = new ConversionOptions { TemplateId = TemplateId, Language = Language.Code, PdfPagesAsImages = PdfAsImages };
        int ok = 0, fail = 0;
        var unit = Selected.Kind is ConversionKind.WordToSlides or ConversionKind.PdfToSlides ? "unit_slides" : "unit_pages";
        foreach (var f in Files.Where(f => f.State != FileState.Invalid && f.State != FileState.Done).ToList())
        {
            f.State = FileState.Converting; f.Details = null; f.Progress = 0;
            var prog = new Progress<int>(v => f.Progress = v);
            var dir = string.IsNullOrWhiteSpace(OutputDir) ? Path.GetDirectoryName(f.Path)! : OutputDir;
            var r = await conv.ConvertAsync(f.Path, dir, opts, prog, _cts.Token);
            if (r.Success)
            {
                ok++; f.OutputPath = r.OutputPath; f.Progress = 100;
                var engine = r.Engine == "Microsoft Word" ? Loc.T("engine_word") : r.Engine != null ? Loc.T("engine_builtin") : "";
                f.ResultInfo = Loc.T(unit, r.Count) + (engine.Length > 0 ? " · " + engine : "");
                f.State = FileState.Done;
                if (r.Warnings.Count > 0) f.Details = string.Join(" ", r.Warnings.Distinct());
            }
            else
            {
                fail++; f.Progress = 0; f.State = FileState.Failed;
                f.Details = r.Error == "Cancelled." ? Loc.T("status_cancelled") : r.Error;
            }
            if (_cts.IsCancellationRequested) break;
        }
        Message = Loc.T("summary", ok, fail);
        IsBusy = false;
    }
    bool CanConvert() => !IsBusy;

    [RelayCommand(CanExecute = nameof(IsBusy))] void Cancel() => _cts?.Cancel();

    [RelayCommand]
    void OpenFile(FileItem f)
    {
        if (f.OutputPath != null && File.Exists(f.OutputPath))
            Process.Start(new ProcessStartInfo(f.OutputPath) { UseShellExecute = true });
    }

    [RelayCommand]
    void OpenFolder(FileItem f)
    {
        if (f.OutputPath != null && File.Exists(f.OutputPath))
            Process.Start("explorer.exe", $"/select,\"{f.OutputPath}\"");
    }

    [RelayCommand]
    void BrowseOutput()
    {
        var d = new Microsoft.Win32.OpenFolderDialog { Title = Loc.T("output_folder") };
        if (d.ShowDialog() == true) OutputDir = d.FolderName;
    }

    [RelayCommand]
    void BrowseFiles()
    {
        var filter = IsPdfInput ? "PDF|*.pdf" : "Word|*.docx";
        var d = new Microsoft.Win32.OpenFileDialog { Filter = filter, Multiselect = true };
        if (d.ShowDialog() == true) AddFiles(d.FileNames);
    }
}
