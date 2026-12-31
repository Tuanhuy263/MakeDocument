using System.ComponentModel;
using System.Windows.Data;
using System.Windows.Markup;

namespace DocConverter.App;

public sealed record LanguageItem(string Code, string Name);

/// <summary>Runtime localization (en / vi / ja / fr). XAML binds with {local:Tr key}.</summary>
public sealed class Loc : INotifyPropertyChanged
{
    public static Loc Instance { get; } = new();
    public static IReadOnlyList<LanguageItem> Languages { get; } = new[]
    {
        new LanguageItem("en", "English"), new LanguageItem("vi", "Tiếng Việt"),
        new LanguageItem("ja", "日本語"), new LanguageItem("fr", "Français"),
    };
    static readonly string[] Codes = { "en", "vi", "ja", "fr" };

    string _lang = "en";
    public string Language
    {
        get => _lang;
        set
        {
            if (!Codes.Contains(value) || value == _lang) return;
            _lang = value;
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs("Item[]"));
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(Language)));
        }
    }

    public string this[string key] => Get(key);
    public static string T(string key, params object[] args)
    {
        var s = Instance.Get(key);
        return args.Length == 0 ? s : string.Format(s, args);
    }

    string Get(string key) =>
        Strings.TryGetValue(key, out var v) ? v[Array.IndexOf(Codes, _lang)] : key;

    public event PropertyChangedEventHandler? PropertyChanged;

    static string[] S(string en, string vi, string ja, string fr) => new[] { en, vi, ja, fr };

    static readonly Dictionary<string, string[]> Strings = new()
    {
        ["app_tagline"] = S("Word · PDF · Slides", "Word · PDF · Slide", "Word · PDF · スライド", "Word · PDF · Diapositives"),
        ["nav_convert"] = S("CONVERT", "CHUYỂN ĐỔI", "変換", "CONVERSION"),
        ["mode_w2p"] = S("Word → PDF", "Word → PDF", "Word → PDF", "Word → PDF"),
        ["mode_p2w"] = S("PDF → Word", "PDF → Word", "PDF → Word", "PDF → Word"),
        ["mode_w2s"] = S("Word → Slides", "Word → Slide", "Word → スライド", "Word → Diapositives"),
        ["mode_p2s"] = S("PDF → Slides", "PDF → Slide", "PDF → スライド", "PDF → Diapositives"),
        ["desc_w2p"] = S("Turn Word documents into PDF files that keep their formatting.",
                         "Chuyển tài liệu Word thành PDF và giữ nguyên định dạng.",
                         "Word文書を書式そのままでPDFに変換します。",
                         "Convertissez vos documents Word en PDF en conservant leur mise en forme."),
        ["desc_p2w"] = S("Turn PDF files into editable Word documents.",
                         "Chuyển tệp PDF thành tài liệu Word có thể chỉnh sửa.",
                         "PDFファイルを編集可能なWord文書に変換します。",
                         "Convertissez vos fichiers PDF en documents Word modifiables."),
        ["desc_w2s"] = S("Turn Word documents into ready-to-present slides.",
                         "Chuyển tài liệu Word thành bài thuyết trình sẵn sàng trình chiếu.",
                         "Word文書をそのまま発表できるスライドに変換します。",
                         "Transformez vos documents Word en diapositives prêtes à présenter."),
        ["desc_p2s"] = S("Turn PDF files into slide decks.",
                         "Chuyển tệp PDF thành bộ slide thuyết trình.",
                         "PDFファイルをスライド資料に変換します。",
                         "Transformez vos fichiers PDF en présentations."),
        ["drop_word"] = S("Drop Word (.docx) files here", "Kéo thả tệp Word (.docx) vào đây", "Word (.docx) ファイルをここにドロップ", "Déposez vos fichiers Word (.docx) ici"),
        ["drop_pdf"] = S("Drop PDF files here", "Kéo thả tệp PDF vào đây", "PDF ファイルをここにドロップ", "Déposez vos fichiers PDF ici"),
        ["or"] = S("or", "hoặc", "または", "ou"),
        ["browse"] = S("Browse files…", "Chọn tệp…", "ファイルを選択…", "Parcourir…"),
        ["add_more"] = S("Add files", "Thêm tệp", "ファイルを追加", "Ajouter des fichiers"),
        ["files_count"] = S("{0} file(s)", "{0} tệp", "{0} 件のファイル", "{0} fichier(s)"),
        ["output_folder"] = S("Output folder", "Thư mục lưu", "出力フォルダー", "Dossier de sortie"),
        ["same_as_source"] = S("Same as source file", "Cùng thư mục với tệp gốc", "元ファイルと同じ場所", "Identique au fichier source"),
        ["change"] = S("Change…", "Thay đổi…", "変更…", "Modifier…"),
        ["reset"] = S("Reset", "Đặt lại", "リセット", "Réinitialiser"),
        ["clear"] = S("Clear all", "Xóa tất cả", "すべてクリア", "Tout effacer"),
        ["cancel"] = S("Cancel", "Hủy", "キャンセル", "Annuler"),
        ["convert"] = S("Convert", "Chuyển đổi", "変換", "Convertir"),
        ["open"] = S("Open", "Mở tệp", "開く", "Ouvrir"),
        ["show_folder"] = S("Show in folder", "Mở thư mục chứa tệp", "フォルダーで表示", "Afficher dans le dossier"),
        ["remove"] = S("Remove", "Xóa khỏi danh sách", "一覧から削除", "Retirer de la liste"),
        ["status_ready"] = S("Ready", "Sẵn sàng", "準備完了", "Prêt"),
        ["status_converting"] = S("Converting…", "Đang chuyển đổi…", "変換中…", "Conversion en cours…"),
        ["status_done"] = S("Done", "Hoàn tất", "完了", "Terminé"),
        ["status_failed"] = S("Failed", "Thất bại", "失敗", "Échec"),
        ["status_cancelled"] = S("Cancelled", "Đã hủy", "キャンセルしました", "Annulé"),
        ["unit_pages"] = S("{0} pages", "{0} trang", "{0} ページ", "{0} pages"),
        ["unit_slides"] = S("{0} slides", "{0} slide", "{0} スライド", "{0} diapositives"),
        ["engine_word"] = S("Microsoft Word", "Microsoft Word", "Microsoft Word", "Microsoft Word"),
        ["engine_builtin"] = S("Built-in engine", "Bộ chuyển đổi tích hợp", "内蔵エンジン", "Moteur intégré"),
        ["summary"] = S("{0} converted, {1} failed.", "Đã chuyển đổi {0}, thất bại {1}.", "{0} 件成功、{1} 件失敗。", "{0} converti(s), {1} échec(s)."),
        ["template"] = S("Slide template", "Mẫu slide", "スライドのテンプレート", "Modèle de diapositives"),
        ["template_hint"] = S("Pick a look for your slides.", "Chọn giao diện cho slide của bạn.", "スライドのデザインを選択してください。", "Choisissez l'apparence de vos diapositives."),
        ["pdf_images"] = S("Use page images instead of editable text", "Dùng ảnh từng trang thay vì văn bản chỉnh sửa được",
                           "編集可能なテキストの代わりにページ画像を使用", "Utiliser des images de page au lieu de texte modifiable"),
        ["pdf_images_hint"] = S("Keeps the exact PDF look, but slide text can't be edited.",
                                "Giữ nguyên giao diện PDF, nhưng không sửa được chữ trên slide.",
                                "PDFの見た目をそのまま保持しますが、スライドの文字は編集できません。",
                                "Conserve l'aspect exact du PDF, mais le texte n'est pas modifiable."),
        ["language"] = S("Language", "Ngôn ngữ", "言語", "Langue"),
        ["dark_mode"] = S("Dark mode", "Chế độ tối", "ダークモード", "Mode sombre"),
        ["local_note"] = S("Files are converted on this computer and never uploaded.",
                           "Tệp được chuyển đổi ngay trên máy của bạn và không được tải lên đâu cả.",
                           "ファイルはこのコンピューター上で変換され、アップロードされません。",
                           "Les fichiers sont convertis sur cet ordinateur et ne sont jamais envoyés."),
        ["tpl_corporate"] = S("Corporate Blue", "Xanh doanh nghiệp", "コーポレートブルー", "Bleu entreprise"),
        ["tpl_dark"] = S("Modern Dark", "Tối hiện đại", "モダンダーク", "Sombre moderne"),
        ["tpl_minimal"] = S("Minimal", "Tối giản", "ミニマル", "Minimaliste"),
        ["tpl_emerald"] = S("Emerald", "Ngọc lục bảo", "エメラルド", "Émeraude"),
        ["tpl_sunset"] = S("Sunset", "Hoàng hôn", "サンセット", "Coucher de soleil"),
        ["err_notfound"] = S("File not found.", "Không tìm thấy tệp.", "ファイルが見つかりません。", "Fichier introuvable."),
        ["err_unsupported"] = S("Unsupported format. Supported: {0}", "Định dạng không được hỗ trợ. Hỗ trợ: {0}", "未対応の形式です。対応形式: {0}", "Format non pris en charge. Formats acceptés : {0}"),
        ["err_empty"] = S("File is empty.", "Tệp trống.", "ファイルが空です。", "Le fichier est vide."),
        ["tip_close"] = S("Close", "Đóng", "閉じる", "Fermer"),
    };
}

public sealed class TrExtension : MarkupExtension
{
    public TrExtension() { }
    public TrExtension(string key) => Key = key;

    [ConstructorArgument("key")]
    public string Key { get; set; } = "";

    public override object ProvideValue(IServiceProvider serviceProvider) =>
        new Binding($"[{Key}]") { Source = Loc.Instance, Mode = BindingMode.OneWay }.ProvideValue(serviceProvider);
}
