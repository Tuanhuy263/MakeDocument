using DocConverter.Core.Models;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;

namespace DocConverter.Core.Writers;

public static class PdfWriter
{
    public static void Write(DocModel model, string outPath)
    {
        QuestPDF.Settings.License = LicenseType.Community;
        QuestPDF.Settings.UseSystemFonts = true;
        QuestPDF.Settings.ThrowOnMissingFontFamilies = false;
        var pg = model.Page;
        var font = model.DefaultFont ?? "Calibri";

        Document.Create(doc => doc.Page(page =>
        {
            page.Size((float)pg.Width, (float)pg.Height, Unit.Point);
            page.MarginTop((float)pg.Top, Unit.Point);
            page.MarginBottom((float)pg.Bottom, Unit.Point);
            page.MarginLeft((float)pg.Left, Unit.Point);
            page.MarginRight((float)pg.Right, Unit.Point);
            page.DefaultTextStyle(t => t.FontSize((float)model.DefaultSize).FontFamily(font));

            if (model.Header.Count > 0)
                page.Header().Column(c => { foreach (var b in model.Header) Render(c.Item(), b, model, font); });
            page.Content().Column(col =>
            {
                foreach (var b in model.Blocks)
                {
                    if (b is PageBreakBlock) { col.Item().PageBreak(); continue; }
                    Render(col.Item(), b, model, font);
                }
            });
            if (model.Footer.Count > 0)
                page.Footer().Column(c => { foreach (var b in model.Footer) Render(c.Item(), b, model, font); });
        })).GeneratePdf(outPath);
    }

    static void Render(IContainer item, Block b, DocModel model, string font)
    {
        switch (b)
        {
            case HeadingBlock h:
                Para(item, h.Formatted ?? new ParagraphBlock(new[] { new TextRun(h.Text, true, Size: h.Level switch { 1 => 22, 2 => 17, _ => 14 }) }, false), font);
                break;
            case ParagraphBlock p: Para(item, p, font); break;
            case TableBlock tb: RenderTable(item, tb, model, font); break;
            case ImageBlock img:
                try
                {
                    var c = Aligned(item, img.Align);
                    if (img.WidthPt is { } w && img.HeightPt is { } h2) c.Width((float)w).Height((float)h2).Image(img.Data).FitArea();
                    else c.MaxHeight(350).Image(img.Data).FitArea();
                }
                catch { model.Warnings.Add("An image could not be rendered."); }
                break;
        }
    }

    static IContainer Aligned(IContainer c, ParaAlign a) => a switch
    {
        ParaAlign.Center => c.AlignCenter(), ParaAlign.Right => c.AlignRight(), _ => c.AlignLeft()
    };

    static void Para(IContainer item, ParagraphBlock p, string font)
    {
        var c = item.PaddingTop((float)p.SpaceBefore).PaddingBottom((float)p.SpaceAfter);
        c = c.PaddingLeft((float)Math.Max(0, p.LeftIndent)).PaddingRight((float)Math.Max(0, p.RightIndent));
        var hang = (float)Math.Max(0, p.Hanging);
        var firstLine = p.Hanging < 0 ? (float)-p.Hanging : 0;

        void Text(TextDescriptor t)
        {
            switch (p.Align)
            {
                case ParaAlign.Center: t.AlignCenter(); break;
                case ParaAlign.Right: t.AlignRight(); break;
                case ParaAlign.Justify: t.Justify(); break;
                default: t.AlignLeft(); break;
            }
            if (firstLine > 0) t.ParagraphFirstLineIndentation(firstLine);
            foreach (var r in p.Runs)
            {
                if (r.Field == RunField.Page) { Style(t.CurrentPageNumber(), r, font, p.LineSpacing); continue; }
                if (r.Field == RunField.NumPages) { Style(t.TotalPages(), r, font, p.LineSpacing); continue; }
                Style(t.Span(r.Text), r, font, p.LineSpacing);
            }
        }

        if (p.Marker != null)
            c.Row(row =>
            {
                row.ConstantItem(hang > 0 ? hang : 18).Text(p.Marker).FontFamily(p.Runs.FirstOrDefault()?.Font ?? font);
                row.RelativeItem().Text(Text);
            });
        else c.Text(Text);
    }

    static void Style(TextSpanDescriptor s, TextRun r, string font, double? line = null)
    {
        s.FontFamily(r.Font ?? font);
        if (line is { } lh) s.LineHeight((float)lh);
        if (r.Bold) s.Bold();
        if (r.Italic) s.Italic();
        if (r.Underline) s.Underline();
        if (r.Strike) s.Strikethrough();
        if (r.Size is { } sz) s.FontSize((float)sz);
        if (r.Color is { Length: 6 } col) s.FontColor("#" + col);
    }

    static void RenderTable(IContainer item, TableBlock tb, DocModel model, string font)
    {
        var lay = tb.Layout;
        if (lay == null || lay.Cells.Count == 0) return;
        var colW = lay.ColWidths;
        item.Table(table =>
        {
            table.ColumnsDefinition(c => { foreach (var w in colW) c.ConstantColumn((float)w); });
            foreach (var cell in lay.Cells)
            {
                var span = Math.Min(cell.ColSpan, colW.Count - cell.Col);
                var t = table.Cell().Row((uint)(cell.Row + 1)).Column((uint)(cell.Col + 1))
                    .RowSpan((uint)cell.RowSpan).ColumnSpan((uint)Math.Max(1, span));
                IContainer c = t;
                if (lay.Borders) c = c.Border((float)lay.BorderWidth).BorderColor("#" + lay.BorderColor);
                if (cell.Fill is { Length: 6 } f) c = c.Background("#" + f);
                c = c.PaddingHorizontal(5.4f).PaddingVertical(1.5f);
                c.Column(col => { foreach (var b in cell.Content) Render(col.Item(), b, model, font); });
            }
        });
    }
}
