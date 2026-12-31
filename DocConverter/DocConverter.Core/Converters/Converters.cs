using DocConverter.Core.Models;
using DocConverter.Core.Readers;
using DocConverter.Core.Writers;
using PDFtoImage;
using SkiaSharp;

namespace DocConverter.Core.Converters;

public interface IConverter
{
    ConversionKind Kind { get; }
    string[] InputExtensions { get; }
    Task<ConversionResult> ConvertAsync(string input, string outputDir, ConversionOptions options,
        IProgress<int>? progress, CancellationToken ct);
}

public static class ConverterFactory
{
    public static IReadOnlyList<ConversionKind> Supported { get; } =
        new[] { ConversionKind.WordToPdf, ConversionKind.PdfToWord, ConversionKind.WordToSlides, ConversionKind.PdfToSlides };

    public static IConverter? Create(ConversionKind kind) => kind switch
    {
        ConversionKind.WordToPdf => new WordToPdfConverter(),
        ConversionKind.PdfToWord => new PdfToWordConverter(),
        ConversionKind.WordToSlides => new WordToSlidesConverter(),
        ConversionKind.PdfToSlides => new PdfToSlidesConverter(),
        _ => null
    };
}

abstract class ConverterBase : IConverter
{
    public abstract ConversionKind Kind { get; }
    public abstract string[] InputExtensions { get; }
    protected abstract string OutExt { get; }
    protected abstract ConversionResult Run(string input, string outPath, ConversionOptions o, IProgress<int>? p, CancellationToken ct);

    public Task<ConversionResult> ConvertAsync(string input, string outputDir, ConversionOptions options,
        IProgress<int>? progress, CancellationToken ct) => Task.Run(() =>
    {
        var err = FileValidator.Validate(input, InputExtensions);
        if (err != null) return ConversionResult.Fail(err);
        string? outPath = null;
        try
        {
            outPath = FileValidator.UniqueOutputPath(outputDir, Path.GetFileNameWithoutExtension(input), OutExt);
            progress?.Report(5);
            var r = Run(input, outPath, options, progress, ct);
            if (!r.Success) { TryDelete(outPath); return r; }
            if (!File.Exists(outPath) || new FileInfo(outPath).Length == 0 || r.Count <= 0)
            { TryDelete(outPath); return ConversionResult.Fail("Conversion produced an empty output."); }
            progress?.Report(100);
            return r;
        }
        catch (OperationCanceledException) { TryDelete(outPath); return ConversionResult.Fail("Cancelled."); }
        catch (Exception ex) { TryDelete(outPath); return ConversionResult.Fail($"{ex.GetType().Name}: {ex.Message}"); }
    }, ct);

    static void TryDelete(string? p) { try { if (p != null && File.Exists(p)) File.Delete(p); } catch { } }
}

sealed class WordToPdfConverter : ConverterBase
{
    public override ConversionKind Kind => ConversionKind.WordToPdf;
    public override string[] InputExtensions => new[] { ".docx" };
    protected override string OutExt => ".pdf";
    protected override ConversionResult Run(string input, string outPath, ConversionOptions o, IProgress<int>? p, CancellationToken ct)
    {
        var warnings = new List<string>();
        if (o.UseWord && WordExporter.IsAvailable())
        {
            var err = WordExporter.Export(input, outPath, ct);
            if (err == null && File.Exists(outPath) && new FileInfo(outPath).Length > 0)
                return new ConversionResult { Success = true, OutputPath = outPath, Count = PdfInfo.PageCount(outPath), Engine = "Microsoft Word", Warnings = warnings };
            warnings.Add($"{err ?? "Word produced no output."} Used the built-in converter instead (formatting is approximate).");
            try { if (File.Exists(outPath)) File.Delete(outPath); } catch { }
        }
        else if (o.UseWord)
            warnings.Add("Microsoft Word not found. Used the built-in converter (formatting is approximate).");

        var model = DocxReader.Read(input);
        p?.Report(30); ct.ThrowIfCancellationRequested();
        PdfWriter.Write(model, outPath);
        var pages = PdfInfo.PageCount(outPath);
        warnings.AddRange(model.Warnings);
        return new ConversionResult { Success = true, OutputPath = outPath, Count = pages, Engine = "Built-in", Warnings = warnings };
    }
}

static class PdfInfo
{
    public static int PageCount(string path)
    {
        using var fs = File.OpenRead(path);
        return Conversion.GetPageCount(fs);
    }
}

static class SlideBuilder
{
    public static ConversionResult Build(DocModel model, string input, string outPath, ConversionOptions o,
        IProgress<int>? p, CancellationToken ct)
    {
        var lang = o.Language;
        var w = new PptxWriter(SlideTemplate.Get(o.TemplateId), lang);
        var title = model.Title;
        var firstH = model.Blocks.OfType<HeadingBlock>().FirstOrDefault();
        if (firstH != null && firstH.Level == 1 && model.Blocks.IndexOf(firstH) == 0) { title = firstH.Text; model.Blocks.RemoveAt(0); }
        w.AddTitle(title, Path.GetFileName(input));

        var sections = new List<(string title, List<Block> body)>();
        string cur = SlideStrings.Get(lang, "overview"); var body = new List<Block>();
        foreach (var b in model.Blocks)
        {
            if (b is HeadingBlock h && h.Level <= 2)
            {
                if (body.Count > 0) sections.Add((cur, body));
                cur = h.Text; body = new();
            }
            else if (b is PageBreakBlock) continue;
            else body.Add(b is HeadingBlock h3 ? new ParagraphBlock(new[] { new TextRun(h3.Text, true) }, true) : b);
        }
        if (body.Count > 0 || sections.Count == 0) sections.Add((cur, body));
        var nonEmpty = sections.Where(s => s.body.Any(HasContent)).ToList();
        if (nonEmpty.Count > 0) sections = nonEmpty;

        if (sections.Count > 1)
            w.AddBullets(SlideStrings.Get(lang, "agenda"), sections.Select(s => s.title).Take(6), size: 26);

        for (var i = 0; i < sections.Count; i++)
        {
            ct.ThrowIfCancellationRequested();
            Emit(w, sections[i].title, sections[i].body, model, lang);
            p?.Report(10 + 80 * (i + 1) / sections.Count);
        }
        w.AddClosing(SlideStrings.Get(lang, "qa"), SlideStrings.Get(lang, "qa_sub"));
        w.Save(outPath);
        return new ConversionResult { Success = true, OutputPath = outPath, Count = w.Count, Warnings = model.Warnings };
    }

    static void Emit(PptxWriter w, string title, List<Block> body, DocModel model, string lang)
    {
        var cont = SlideStrings.Get(lang, "cont");
        var texts = new List<string>();
        var part = 1;
        string T() => part++ == 1 ? title : $"{title} {cont}";
        void Flush()
        {
            if (texts.Count == 0) return;
            for (var i = 0; i < texts.Count; i += 5)
            {
                var chunk = texts.Skip(i).Take(5).ToList();
                w.AddBullets(T(), chunk.Select(Short), string.Join("\n\n", chunk));
            }
            texts.Clear();
        }
        foreach (var b in body)
        {
            switch (b)
            {
                case ParagraphBlock pb:
                    var txt = Clean(pb.Text);
                    if (!IsNoise(txt)) texts.Add(txt);
                    break;
                case TableBlock tb when HasContent(tb):
                    Flush(); w.AddTable(T(), tb.Rows.Take(8).ToList(), tb.Rows.Count > 8 ? SlideStrings.Get(lang, "trunc") : ""); break;
                case ImageBlock ib:
                    Flush(); if (!w.AddImageSlide(T(), ib.Data)) model.Warnings.Add("An image could not be converted."); break;
            }
        }
        Flush();
    }

    static string Clean(string s) => s.Replace("\u200B", "").Replace("\u00A0", " ").Trim();

    // Table-of-contents lines, bare page numbers and ASCII/box-drawing trees are not slide content.
    static bool IsNoise(string t)
    {
        if (t.Length == 0) return true;
        if (t.All(c => char.IsDigit(c) || char.IsWhiteSpace(c))) return true;               // page number
        if (System.Text.RegularExpressions.Regex.IsMatch(t, @"\.{4,}|…{2,}|(\. ){4,}")) return true; // dot leaders
        var tree = t.Count(c => c is '│' or '├' or '└' or '─' or '┌' or '┐' or '┘' or '┬' or '┴' or '┼');
        return tree >= 2 && tree * 4 >= t.Length / 2;                                         // directory tree / box art
    }

    static bool HasContent(Block b) => b switch
    {
        ParagraphBlock p => !IsNoise(Clean(p.Text)),
        TableBlock t => t.Rows.Any(r => r.Any(c => Clean(c).Length > 0)),
        ImageBlock => true,
        _ => false
    };

    // Keep bullet text short; full text goes to speaker notes. Handles CJK (no spaces) too.
    static string Short(string s)
    {
        var first = s.Split(new[] { ". ", "! ", "? ", "。", "！", "？" }, StringSplitOptions.None)[0].Trim();
        if (first.Length == 0) first = s.Trim();
        var words = first.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        if (words.Length > 14) return string.Join(' ', words.Take(14)) + "…";
        return first.Length > 90 ? first[..90] + "…" : first;
    }
}

sealed class WordToSlidesConverter : ConverterBase
{
    public override ConversionKind Kind => ConversionKind.WordToSlides;
    public override string[] InputExtensions => new[] { ".docx" };
    protected override string OutExt => ".pptx";

    protected override ConversionResult Run(string input, string outPath, ConversionOptions o, IProgress<int>? p, CancellationToken ct) =>
        SlideBuilder.Build(DocxReader.Read(input), input, outPath, o, p, ct);
}

sealed class PdfToSlidesConverter : ConverterBase
{
    public override ConversionKind Kind => ConversionKind.PdfToSlides;
    public override string[] InputExtensions => new[] { ".pdf" };
    protected override string OutExt => ".pptx";

    protected override ConversionResult Run(string input, string outPath, ConversionOptions o, IProgress<int>? p, CancellationToken ct)
    {
        if (!o.PdfPagesAsImages)
        {
            var model = PdfTextReader.Read(input, ct, stripRepeating: true);
            if (model.Blocks.Any(b => b is HeadingBlock or ParagraphBlock))
            {
                // Page-level formatting is not meaningful on slides; the template provides styling.
                return SlideBuilder.Build(model, input, outPath, o, p, ct);
            }
            // Scanned / image-only PDF: fall back to page images.
        }
        var bytes = File.ReadAllBytes(input);
        var pages = Conversion.GetPageCount(bytes);
        var w = new PptxWriter(SlideTemplate.Get(o.TemplateId), o.Language);
        for (var i = 0; i < pages; i++)
        {
            ct.ThrowIfCancellationRequested();
            using var bmp = Conversion.ToImage(bytes, i, options: new RenderOptions(Dpi: 150));
            using var img = SKImage.FromBitmap(bmp);
            w.AddFullImage(img.Encode(SKEncodedImageFormat.Png, 100).ToArray(), SlideStrings.Get(o.Language, "source", i + 1, pages));
            p?.Report(5 + 90 * (i + 1) / pages);
        }
        w.Save(outPath);
        return new ConversionResult
        {
            Success = true, OutputPath = outPath, Count = w.Count,
            Warnings = { "Each PDF page is inserted as an image; slide text is not editable." }
        };
    }
}

sealed class PdfToWordConverter : ConverterBase
{
    public override ConversionKind Kind => ConversionKind.PdfToWord;
    public override string[] InputExtensions => new[] { ".pdf" };
    protected override string OutExt => ".docx";
    protected override ConversionResult Run(string input, string outPath, ConversionOptions o, IProgress<int>? p, CancellationToken ct)
    {
        var warnings = new List<string>();
        if (o.UseWord && WordExporter.IsAvailable())
        {
            var err = WordPdfImporter.Convert(input, outPath, ct);
            if (err == null && File.Exists(outPath) && new FileInfo(outPath).Length > 0)
                return new ConversionResult { Success = true, OutputPath = outPath, Count = PdfInfo.PageCount(input), Engine = "Microsoft Word", Warnings = warnings };
            warnings.Add($"{err ?? "Word produced no output."} Used the built-in converter instead (formatting is approximate).");
            try { if (File.Exists(outPath)) File.Delete(outPath); } catch { }
        }
        else if (o.UseWord)
            warnings.Add("Microsoft Word not found. Used the built-in converter (formatting is approximate).");

        var model = PdfTextReader.Read(input, ct);
        p?.Report(60);
        if (model.Blocks.Count(b => b is not PageBreakBlock) == 0)
            return ConversionResult.Fail(model.Warnings.FirstOrDefault() ?? "No text found in PDF.");
        DocxWriter.Write(model, outPath);
        warnings.AddRange(model.Warnings);
        return new ConversionResult
        {
            Success = true, OutputPath = outPath, Engine = "Built-in", Warnings = warnings,
            Count = Math.Max(1, model.Blocks.Count(b => b is PageBreakBlock) + 1)
        };
    }

    static int WordPageCount(string docx)
    {
        try
        {
            using var d = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(docx, false);
            return Math.Max(1, d.MainDocumentPart?.Document?.Body?.ChildElements.Count ?? 1);
        }
        catch { return 1; }
    }
}
