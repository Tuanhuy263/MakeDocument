using DocConverter.Core.Models;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;

namespace DocConverter.Core.Readers;

public static class PdfTextReader
{
    sealed record Line(double Top, double Bottom, double Left, double Right, List<TextRun> Runs, double Size, bool Bold, string Text);

    public static DocModel Read(string path, CancellationToken ct = default, bool stripRepeating = false)
    {
        var model = new DocModel { Title = Path.GetFileNameWithoutExtension(path) };
        using var pdf = PdfDocument.Open(path);
        var allSizes = new List<double>();
        var pageLines = new List<(Page page, List<Line> lines)>();

        foreach (var page in pdf.GetPages())
        {
            ct.ThrowIfCancellationRequested();
            var lines = new List<Line>();
            var words = page.GetWords().Where(w => !string.IsNullOrWhiteSpace(w.Text) && w.Letters.Count > 0).ToList();
            // group words into lines by baseline
            var groups = new List<List<Word>>();
            foreach (var w in words.OrderByDescending(w => w.BoundingBox.Bottom).ThenBy(w => w.BoundingBox.Left))
            {
                var g = groups.LastOrDefault();
                var sz = w.Letters.Average(l => l.PointSize);
                if (g != null && Math.Abs(g[0].BoundingBox.Bottom - w.BoundingBox.Bottom) < Math.Max(2.5, sz * 0.35)) g.Add(w);
                else groups.Add(new List<Word> { w });
            }
            foreach (var g in groups)
            {
                var ws = g.OrderBy(w => w.BoundingBox.Left).ToList();
                var runs = new List<TextRun>();
                double prevRight = double.NaN;
                foreach (var w in ws)
                {
                    var first = w.Letters[0];
                    var (fam, b, i) = FontInfo(first.FontName);
                    var size = Math.Round(w.Letters.Average(l => l.PointSize) * 2) / 2;
                    var col = ColorOf(first);
                    var text = w.Text;
                    if (!double.IsNaN(prevRight)) text = " " + text;
                    prevRight = w.BoundingBox.Right;
                    var run = new TextRun(text, b, i, size, false, false, col, fam);
                    if (runs.Count > 0 && Same(runs[^1], run)) runs[^1] = runs[^1] with { Text = runs[^1].Text + run.Text };
                    else runs.Add(run);
                }
                var plain = string.Concat(runs.Select(r => r.Text));
                var avg = runs.Sum(r => (r.Size ?? 11) * r.Text.Length) / Math.Max(1, plain.Length);
                var bold = runs.All(r => r.Bold);
                lines.Add(new Line(ws.Max(w => w.BoundingBox.Top), ws.Min(w => w.BoundingBox.Bottom),
                    ws[0].BoundingBox.Left, ws[^1].BoundingBox.Right, runs, avg, bold, plain));
                allSizes.Add(avg);
            }
            pageLines.Add((page, lines));
        }

        if (stripRepeating && pageLines.Count >= 3)
        {
            // Remove running headers/footers/page numbers: lines in the top/bottom margin that repeat on many pages.
            static string Norm(string t) => System.Text.RegularExpressions.Regex.Replace(t, @"\d+", "#").Trim();
            static bool InMargin(Line l, double h) => l.Top > h * 0.92 || l.Bottom < h * 0.08;
            var repeating = pageLines
                .SelectMany(pl => pl.lines.Where(l => InMargin(l, pl.page.Height)).Select(l => Norm(l.Text)).Distinct())
                .GroupBy(x => x)
                .Where(g => g.Count() >= Math.Max(3, pageLines.Count * 0.3))
                .Select(g => g.Key).ToHashSet();
            pageLines = pageLines
                .Select(pl => (pl.page, pl.lines.Where(l => !(InMargin(l, pl.page.Height) && repeating.Contains(Norm(l.Text)))).ToList()))
                .ToList();
        }

        var first0 = pageLines.FirstOrDefault().page;
        if (first0 != null)
            model.Page = new PageInfo(first0.Width, first0.Height, 56.7, 56.7, 56.7, 56.7, 35.4, 35.4);

        if (allSizes.Count == 0)
        {
            model.Warnings.Add("No text found. The PDF may be scanned (image only); OCR is not supported.");
            return model;
        }
        var body = allSizes.GroupBy(s => Math.Round(s)).OrderByDescending(g => g.Count()).First().Key;
        model.DefaultSize = body;

        var firstPage = true;
        foreach (var (page, lines) in pageLines)
        {
            ct.ThrowIfCancellationRequested();
            if (!firstPage) model.Blocks.Add(new PageBreakBlock());
            firstPage = false;
            if (lines.Count == 0 && !page.GetImages().Any()) continue;

            var minLeft = lines.Count > 0 ? lines.Min(l => l.Left) : 0;
            var maxRight = lines.Count > 0 ? lines.Max(l => l.Right) : page.Width;
            var items = new List<(double top, double bottom, Block block)>();

            // images
            foreach (var img in page.GetImages())
            {
                try
                {
                    if (img.TryGetPng(out var png) && png != null && png.Length > 0)
                        items.Add((img.Bounds.Top, img.Bounds.Bottom, new ImageBlock(png)
                        {
                            WidthPt = Math.Max(10, img.Bounds.Width), HeightPt = Math.Max(10, img.Bounds.Height),
                            Align = ParaAlign.Left
                        }));
                }
                catch { model.Warnings.Add("An image could not be extracted."); }
            }

            // paragraphs
            var cur = new List<Line>();
            void Flush()
            {
                if (cur.Count == 0) return;
                var runs = new List<TextRun>();
                for (var k = 0; k < cur.Count; k++)
                {
                    foreach (var r in cur[k].Runs)
                    {
                        var rr = r;
                        if (k > 0 && runs.Count > 0 && rr == cur[k].Runs[0]) rr = rr with { Text = " " + rr.Text.TrimStart() };
                        if (runs.Count > 0 && Same(runs[^1], rr)) runs[^1] = runs[^1] with { Text = runs[^1].Text + rr.Text };
                        else runs.Add(rr);
                    }
                }
                var f = cur[0];
                var text = string.Concat(runs.Select(r => r.Text)).Trim();
                var bullet = text.StartsWith("•") || text.StartsWith("▪") || text.StartsWith("●") || text.StartsWith("- ");
                if (bullet && runs.Count > 0)
                {
                    var t0 = runs[0].Text.TrimStart(' ', '•', '▪', '●', '-');
                    runs[0] = runs[0] with { Text = t0.TrimStart() };
                }
                var lastLine = cur[^1];
                var centerOff = Math.Abs((f.Left + lastLine.Right) / 2 - (minLeft + maxRight) / 2);
                var widest = cur.Max(l => l.Right - l.Left);
                var align = ParaAlign.Left;
                if (cur.Count <= 3 && centerOff < 12 && f.Left - minLeft > 20) align = ParaAlign.Center;
                else if (cur.Count <= 2 && maxRight - lastLine.Right < 6 && f.Left - minLeft > 60) align = ParaAlign.Right;
                else if (cur.Count > 2 && (maxRight - cur[0].Right) < 4 && (maxRight - cur[1].Right) < 4) align = ParaAlign.Justify;
                var pb = new ParagraphBlock(runs, bullet)
                {
                    Align = align,
                    LeftIndent = align == ParaAlign.Left || align == ParaAlign.Justify ? Math.Max(0, f.Left - minLeft) : 0,
                    SpaceAfter = 0,
                    Marker = bullet ? "•" : null,
                    Hanging = bullet ? 14 : 0
                };
                var level = f.Size >= body * 1.6 ? 1 : f.Size >= body * 1.3 ? 2 : (f.Size > body * 1.1 && f.Bold && text.Length < 80) ? 3 : 0;
                items.Add((f.Top, cur[^1].Bottom, level > 0 ? new HeadingBlock(level, text) { Formatted = pb } : pb));
                cur.Clear();
            }
            for (var k = 0; k < lines.Count; k++)
            {
                var l = lines[k];
                if (cur.Count > 0)
                {
                    var prev = cur[^1];
                    var gap = prev.Bottom - l.Top; // positive = whitespace between lines
                    var lineH = Math.Max(prev.Size, l.Size);
                    var sizeChange = Math.Abs(prev.Size - l.Size) > 1.0 || prev.Bold != l.Bold && (l.Bold || prev.Bold) && prev.Text.Length < 80;
                    var bulletStart = l.Text.StartsWith("•") || l.Text.StartsWith("▪") || l.Text.StartsWith("●");
                    var indentChange = Math.Abs(l.Left - prev.Left) > lineH * 2 && prev.Right < maxRight - lineH * 3;
                    var prevShort = prev.Right < maxRight - lineH * 4 && (prev.Right - prev.Left) < (maxRight - minLeft) * 0.7;
                    if (gap > lineH * 0.6 || sizeChange || bulletStart || indentChange || prevShort) Flush();
                }
                cur.Add(l);
            }
            Flush();

            // Convert vertical gaps between blocks (and from the top margin) into paragraph spacing.
            var prevBottom = page.Height - 56.7;
            foreach (var it in items.OrderByDescending(i => i.top))
            {
                var gap = Math.Clamp(prevBottom - it.top, 0, page.Height * 0.8);
                var blk = it.block;
                if (gap > 1)
                {
                    if (blk is HeadingBlock { Formatted: { } fp } hb) blk = hb with { Formatted = fp with { SpaceBefore = gap } };
                    else if (blk is ParagraphBlock pp) blk = pp with { SpaceBefore = gap };
                }
                model.Blocks.Add(blk);
                prevBottom = it.bottom;
            }
        }

        if (model.Blocks.Count(b => b is not PageBreakBlock) == 0)
            model.Warnings.Add("No text found. The PDF may be scanned (image only); OCR is not supported.");
        model.Warnings.Add("Built-in converter: complex layouts (columns, tables) are approximated.");
        return model;
    }

    static bool Same(TextRun a, TextRun b) =>
        a.Bold == b.Bold && a.Italic == b.Italic && a.Size == b.Size && a.Color == b.Color && a.Font == b.Font;

    static string? ColorOf(UglyToad.PdfPig.Content.Letter l)
    {
        try
        {
            var (r, g, b) = l.Color.ToRGBValues();
            string H(double v) => ((int)Math.Round(Math.Clamp(v, 0, 1) * 255)).ToString("X2");
            var hex = H(r) + H(g) + H(b);
            return hex == "000000" ? null : hex;
        }
        catch { return null; }
    }

    static (string family, bool bold, bool italic) FontInfo(string? name)
    {
        name ??= "";
        var plus = name.IndexOf('+');
        if (plus == 6) name = name[7..];
        var bold = name.Contains("Bold", StringComparison.OrdinalIgnoreCase) || name.Contains("Black", StringComparison.OrdinalIgnoreCase) || name.Contains("Heavy", StringComparison.OrdinalIgnoreCase);
        var italic = name.Contains("Italic", StringComparison.OrdinalIgnoreCase) || name.Contains("Oblique", StringComparison.OrdinalIgnoreCase);
        var fam = name.Split('-', ',')[0];
        // CamelCase -> spaced ("TimesNewRoman" -> "Times New Roman")
        fam = System.Text.RegularExpressions.Regex.Replace(fam, "(?<=[a-z])(?=[A-Z])", " ");
        fam = fam.Replace("PS MT", "").Replace(" PSMT", "").Replace("MT", "").Trim();
        if (fam.Length == 0) fam = "Calibri";
        return (fam, bold, italic);
    }
}
