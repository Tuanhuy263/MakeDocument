namespace DocConverter.Core;

/// <summary>Texts the converter itself puts on generated slides, per language (en, vi, ja, fr).</summary>
public static class SlideStrings
{
    static readonly Dictionary<string, string[]> Data = new()
    {
        //               en                       vi                          ja                    fr
        ["agenda"]   = new[] { "Agenda",           "Nội dung chính",           "アジェンダ",          "Sommaire" },
        ["qa"]       = new[] { "Q&A",              "Hỏi & Đáp",                "質疑応答",            "Questions-réponses" },
        ["qa_sub"]   = new[] { "Questions and discussion", "Câu hỏi và thảo luận", "ご質問・ディスカッション", "Questions et discussion" },
        ["cont"]     = new[] { "(cont.)",          "(tiếp)",                   "（続き）",            "(suite)" },
        ["page"]     = new[] { "Page {0}",         "Trang {0}",                "{0} ページ",          "Page {0}" },
        ["overview"] = new[] { "Overview",         "Tổng quan",                "概要",                "Aperçu" },
        ["source"]   = new[] { "Source: page {0} of {1}", "Nguồn: trang {0}/{1}", "出典: {0} / {1} ページ", "Source : page {0} sur {1}" },
        ["trunc"]    = new[] { "Table truncated to 8 rows on slide.", "Bảng được rút gọn còn 8 dòng trên slide.", "表はスライド上で8行に省略されています。", "Tableau tronqué à 8 lignes sur la diapositive." },
    };

    static int Index(string? lang) => (lang ?? "en").ToLowerInvariant() switch { "vi" => 1, "ja" => 2, "fr" => 3, _ => 0 };

    public static string Get(string? lang, string key, params object[] args)
    {
        var s = Data[key][Index(lang)];
        return args.Length == 0 ? s : string.Format(s, args);
    }
}
