namespace DocConverter.Core.Models;

public enum ConversionKind { WordToPdf, PdfToWord, WordToSlides, PdfToSlides }

public sealed class ConversionOptions
{
    /// <summary>PDF to Slides: render each PDF page as a slide image.</summary>
    public bool PdfPagesAsImages { get; set; } = false;
    /// <summary>Slide template id (see SlideTemplate.All).</summary>
    public string TemplateId { get; set; } = "corporate";
    /// <summary>Language code for text added to slides (en, vi, ja, fr).</summary>
    public string Language { get; set; } = "en";
    /// <summary>Word to PDF: use Microsoft Word (if installed) for exact formatting.</summary>
    public bool UseWord { get; set; } = true;
}

public sealed class ConversionResult
{
    public bool Success { get; init; }
    public string? OutputPath { get; init; }
    public int Count { get; init; }
    public string? Error { get; init; }
    public string? Engine { get; init; }
    public List<string> Warnings { get; init; } = new();

    public static ConversionResult Fail(string error) => new() { Success = false, Error = error };
}

public enum RunField { None, Page, NumPages }
public enum ParaAlign { Left, Center, Right, Justify }

public sealed record TextRun(string Text, bool Bold = false, bool Italic = false, double? Size = null,
    bool Underline = false, bool Strike = false, string? Color = null, string? Font = null, RunField Field = RunField.None);

public abstract record Block;

public sealed record ParagraphBlock(IReadOnlyList<TextRun> Runs, bool IsListItem) : Block
{
    public string Text => string.Concat(Runs.Select(r => r.Text));
    public ParaAlign Align { get; init; }
    public double SpaceBefore { get; init; }
    public double SpaceAfter { get; init; }
    public double LeftIndent { get; init; }
    public double RightIndent { get; init; }
    public double Hanging { get; init; }
    public double? LineSpacing { get; init; }
    public string? Marker { get; init; }
}

public sealed record HeadingBlock(int Level, string Text) : Block
{
    public ParagraphBlock? Formatted { get; init; }
}

public sealed record CellModel(IReadOnlyList<Block> Content, string? Fill, int Row, int Col, int ColSpan, int RowSpan);
public sealed record TableModel(IReadOnlyList<double> ColWidths, IReadOnlyList<CellModel> Cells, bool Borders, string BorderColor, double BorderWidth);

public sealed record TableBlock(IReadOnlyList<IReadOnlyList<string>> Rows) : Block
{
    public TableModel? Layout { get; init; }
}

public sealed record ImageBlock(byte[] Data) : Block
{
    public double? WidthPt { get; init; }
    public double? HeightPt { get; init; }
    public ParaAlign Align { get; init; }
}

public sealed record PageBreakBlock : Block;

public sealed record PageInfo(double Width, double Height, double Top, double Bottom, double Left, double Right,
    double HeaderDistance, double FooterDistance)
{
    public static PageInfo A4 { get; } = new(595.3, 841.9, 56.7, 56.7, 56.7, 56.7, 35.4, 35.4);
}

public sealed class DocModel
{
    public string Title { get; set; } = "";
    public List<Block> Blocks { get; } = new();
    public List<string> Warnings { get; } = new();
    public PageInfo Page { get; set; } = PageInfo.A4;
    public List<Block> Header { get; } = new();
    public List<Block> Footer { get; } = new();
    public string? DefaultFont { get; set; }
    public double DefaultSize { get; set; } = 11;
}
