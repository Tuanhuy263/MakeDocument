using DocConverter.Core.Models;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;

namespace DocConverter.Core.Writers;

public static class DocxWriter
{
    public static void Write(DocModel model, string outPath)
    {
        using var doc = WordprocessingDocument.Create(outPath, WordprocessingDocumentType.Document);
        var main = doc.AddMainDocumentPart();
        main.Document = new Document(new Body());
        var body = main.Document.Body!;
        uint imgId = 1;
        var pg = model.Page;

        foreach (var b in model.Blocks)
        {
            switch (b)
            {
                case HeadingBlock h:
                    body.Append(Para(h.Formatted ?? new ParagraphBlock(new[] { new TextRun(h.Text, true, Size: h.Level switch { 1 => 20, 2 => 16, _ => 13 }) }, false), h.Level));
                    break;
                case ParagraphBlock p: body.Append(Para(p, 0)); break;
                case PageBreakBlock: body.Append(new Paragraph(new Run(new Break { Type = BreakValues.Page }))); break;
                case ImageBlock img: body.Append(Image(main, img, ref imgId, pg)); break;
            }
        }
        body.Append(new SectionProperties(
            new PageSize { Width = (uint)(pg.Width * 20), Height = (uint)(pg.Height * 20) },
            new PageMargin { Top = (int)(pg.Top * 20), Bottom = (int)(pg.Bottom * 20), Left = (uint)(pg.Left * 20), Right = (uint)(pg.Right * 20), Header = 708, Footer = 708 }));
        main.Document.Save();
    }

    static Paragraph Para(ParagraphBlock p, int heading)
    {
        var pp = new ParagraphProperties();
        if (heading > 0) pp.Append(new OutlineLevel { Val = heading - 1 });
        pp.Append(new SpacingBetweenLines
        {
            Before = ((int)(p.SpaceBefore * 20)).ToString(),
            After = ((int)(p.SpaceAfter * 20)).ToString()
        });
        if (p.LeftIndent > 0 || p.Hanging != 0 || p.Marker != null)
            pp.Append(new Indentation { Left = ((int)((p.LeftIndent + (p.Marker != null ? p.Hanging : 0)) * 20)).ToString(), Hanging = p.Marker != null ? ((int)(p.Hanging * 20)).ToString() : null });
        pp.Append(new Justification
        {
            Val = p.Align switch { ParaAlign.Center => JustificationValues.Center, ParaAlign.Right => JustificationValues.Right, ParaAlign.Justify => JustificationValues.Both, _ => JustificationValues.Left }
        });
        var para = new Paragraph(pp);
        if (p.Marker != null) para.Append(new Run(new Text(p.Marker), new TabChar()));
        foreach (var r in p.Runs)
        {
            var rp = new RunProperties();
            if (r.Font != null) rp.Append(new RunFonts { Ascii = r.Font, HighAnsi = r.Font, ComplexScript = r.Font });
            if (r.Bold) rp.Append(new Bold());
            if (r.Italic) rp.Append(new Italic());
            if (r.Strike) rp.Append(new Strike());
            if (r.Color is { Length: 6 }) rp.Append(new Color { Val = r.Color });
            if (r.Size is { } sz) rp.Append(new FontSize { Val = ((int)Math.Round(sz * 2)).ToString() });
            if (r.Underline) rp.Append(new Underline { Val = UnderlineValues.Single });
            para.Append(new Run(rp, new Text(r.Text) { Space = SpaceProcessingModeValues.Preserve }));
        }
        return para;
    }

    static Paragraph Image(MainDocumentPart main, ImageBlock img, ref uint id, PageInfo pg)
    {
        var part = main.AddImagePart(ImagePartType.Png);
        using (var ms = new MemoryStream(img.Data)) part.FeedData(ms);
        var rid = main.GetIdOfPart(part);
        var maxW = pg.Width - pg.Left - pg.Right;
        double w = img.WidthPt ?? 300, h = img.HeightPt ?? 200;
        if (w > maxW) { h *= maxW / w; w = maxW; }
        long cx = (long)(w * 12700), cy = (long)(h * 12700);
        var n = id++;
        var drawing = new Drawing(new DW.Inline(
            new DW.Extent { Cx = cx, Cy = cy },
            new DW.DocProperties { Id = n, Name = $"Picture {n}" },
            new A.Graphic(new A.GraphicData(new PIC.Picture(
                new PIC.NonVisualPictureProperties(new PIC.NonVisualDrawingProperties { Id = 0, Name = $"img{n}.png" }, new PIC.NonVisualPictureDrawingProperties()),
                new PIC.BlipFill(new A.Blip { Embed = rid }, new A.Stretch(new A.FillRectangle())),
                new PIC.ShapeProperties(new A.Transform2D(new A.Offset { X = 0, Y = 0 }, new A.Extents { Cx = cx, Cy = cy }),
                    new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle})))
            { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }))
        { DistanceFromTop = 0U, DistanceFromBottom = 0U, DistanceFromLeft = 0U, DistanceFromRight = 0U });
        return new Paragraph(new ParagraphProperties(new SpacingBetweenLines { After = "120" }), new Run(drawing));
    }
}
