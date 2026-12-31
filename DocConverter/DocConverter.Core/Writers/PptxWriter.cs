using System.IO.Compression;
using System.Security;
using System.Text;
using DocConverter.Core.Models;
using SkiaSharp;

namespace DocConverter.Core.Writers;

/// <summary>Minimal, dependency-free .pptx writer (16:9) with speaker notes.</summary>
public sealed class PptxWriter
{
    const long W = 12192000, H = 6858000;
    readonly SlideTemplate _t;
    string Navy => _t.TitleColor;
    string Accent => _t.Accent;
    string Text => _t.BodyColor;
    string Light => _t.Zebra;
    public PptxWriter(SlideTemplate? template = null, string language = "en") { _t = template ?? SlideTemplate.All[0]; _lang = language; }
    readonly string _lang;
    string Lang => _lang switch { "vi" => "vi-VN", "ja" => "ja-JP", "fr" => "fr-FR", _ => "en-US" };
    string Ea => _lang == "ja" ? "<a:ea typeface=\"Yu Gothic\"/>" : "";
    string Font => _t.Font;

    sealed class Slide
    {
        public StringBuilder Shapes = new();
        public List<(string rid, byte[] png)> Images = new();
        public string Notes = "";
        public string? Background;
        public int NextId = 2;
    }

    readonly List<Slide> _slides = new();
    public int Count => _slides.Count;

    static string E(string s) => SecurityElement.Escape(s) ?? "";

    // ---------- shape helpers ----------
    void Rect(Slide s, long x, long y, long w, long h, string fill) =>
        s.Shapes.Append($"<p:sp><p:nvSpPr><p:cNvPr id=\"{s.NextId++}\" name=\"Rect\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x=\"{x}\" y=\"{y}\"/><a:ext cx=\"{w}\" cy=\"{h}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val=\"{fill}\"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>");

    void TextBox(Slide s, long x, long y, long w, long h, IEnumerable<string> paras, int size, string color,
        bool bold = false, bool bullets = false, string algn = "l", string anchor = "t")
    {
        var sb = new StringBuilder();
        foreach (var p in paras)
        {
            var ppr = bullets
                ? $"<a:pPr marL=\"342900\" indent=\"-342900\" algn=\"{algn}\"><a:spcBef><a:spcPts val=\"900\"/></a:spcBef><a:buClr><a:srgbClr val=\"{Accent}\"/></a:buClr><a:buFont typeface=\"Arial\"/><a:buChar char=\"•\"/></a:pPr>"
                : $"<a:pPr algn=\"{algn}\"><a:buNone/></a:pPr>";
            sb.Append($"<a:p>{ppr}<a:r><a:rPr lang=\"{Lang}\" sz=\"{size * 100}\" b=\"{(bold ? 1 : 0)}\" dirty=\"0\"><a:solidFill><a:srgbClr val=\"{color}\"/></a:solidFill><a:latin typeface=\"{Font}\"/>{Ea}</a:rPr><a:t>{E(p)}</a:t></a:r></a:p>");
        }
        s.Shapes.Append($"<p:sp><p:nvSpPr><p:cNvPr id=\"{s.NextId++}\" name=\"Text\"/><p:cNvSpPr txBox=\"1\"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x=\"{x}\" y=\"{y}\"/><a:ext cx=\"{w}\" cy=\"{h}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap=\"square\" lIns=\"0\" rIns=\"0\" anchor=\"{anchor}\"><a:normAutofit/></a:bodyPr><a:lstStyle/>{sb}</p:txBody></p:sp>");
    }

    static bool Picture(Slide s, byte[] data, long x, long y, long maxW, long maxH)
    {
        try
        {
            using var bmp = SKBitmap.Decode(data);
            if (bmp == null) return false;
            using var img = SKImage.FromBitmap(bmp);
            var png = img.Encode(SKEncodedImageFormat.Png, 100).ToArray();
            var scale = Math.Min((double)maxW / bmp.Width, (double)maxH / bmp.Height);
            long w = (long)(bmp.Width * scale), h = (long)(bmp.Height * scale);
            var rid = $"rId{s.Images.Count + 2}";
            s.Images.Add((rid, png));
            x += (maxW - w) / 2; y += (maxH - h) / 2;
            s.Shapes.Append($"<p:pic><p:nvPicPr><p:cNvPr id=\"{s.NextId++}\" name=\"Picture\"/><p:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed=\"{rid}\"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x=\"{x}\" y=\"{y}\"/><a:ext cx=\"{w}\" cy=\"{h}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr></p:pic>");
            return true;
        }
        catch { return false; }
    }

    void Table(Slide s, IReadOnlyList<IReadOnlyList<string>> rows, long x, long y, long w)
    {
        var cols = rows.Max(r => r.Count);
        var cw = w / cols;
        const long rh = 400000;
        var sb = new StringBuilder();
        sb.Append($"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=\"{s.NextId++}\" name=\"Table\"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp=\"1\"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x=\"{x}\" y=\"{y}\"/><a:ext cx=\"{cw * cols}\" cy=\"{rh * rows.Count}\"/></p:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/table\"><a:tbl><a:tblPr firstRow=\"1\"/><a:tblGrid>");
        for (var i = 0; i < cols; i++) sb.Append($"<a:gridCol w=\"{cw}\"/>");
        sb.Append("</a:tblGrid>");
        for (var r = 0; r < rows.Count; r++)
        {
            sb.Append($"<a:tr h=\"{rh}\">");
            for (var c = 0; c < cols; c++)
            {
                var t = c < rows[r].Count ? rows[r][c] : "";
                var fill = r == 0 ? _t.TableHeaderBg : (r % 2 == 0 ? _t.Zebra : _t.Background);
                var color = r == 0 ? _t.TableHeaderText : Text;
                sb.Append($"<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang=\"en-US\" sz=\"1400\" b=\"{(r == 0 ? 1 : 0)}\"><a:solidFill><a:srgbClr val=\"{color}\"/></a:solidFill><a:latin typeface=\"{Font}\"/></a:rPr><a:t>{E(t)}</a:t></a:r></a:p></a:txBody><a:tcPr><a:lnB w=\"6350\"><a:solidFill><a:srgbClr val=\"D0D5DD\"/></a:solidFill></a:lnB><a:solidFill><a:srgbClr val=\"{fill}\"/></a:solidFill></a:tcPr></a:tc>");
            }
            sb.Append("</a:tr>");
        }
        sb.Append("</a:tbl></a:graphicData></a:graphic></p:graphicFrame>");
        s.Shapes.Append(sb);
    }

    // Left edge of content / title text depends on the layout.
    long ContentX => _t.Layout == SlideLayout.SideBar ? 900000 : 600000;
    long ContentW => W - ContentX - 600000;

    void Header(Slide s, string title)
    {
        s.Background = _t.Background;
        switch (_t.Layout)
        {
            case SlideLayout.SideBar:
                Rect(s, 0, 0, 220000, H, Accent);
                TextBox(s, ContentX, 330000, ContentW, 850000, new[] { title }, title.Length > 50 ? 26 : 32, Navy, bold: true, anchor: "ctr");
                Rect(s, ContentX, 1230000, 900000, 40000, Accent);
                break;
            case SlideLayout.Minimal:
                TextBox(s, ContentX, 330000, ContentW, 850000, new[] { title }, title.Length > 50 ? 26 : 32, Navy, bold: true, anchor: "ctr");
                Rect(s, ContentX, 1230000, W - 1200000, 12700, Navy);
                break;
            default:
                Rect(s, 0, 0, W, 160000, Accent);
                TextBox(s, ContentX, 350000, ContentW, 800000, new[] { title }, title.Length > 50 ? 28 : 34, Navy, bold: true, anchor: "ctr");
                Rect(s, ContentX, 1180000, 1200000, 50000, Accent);
                break;
        }
    }

    void Footer(Slide s, int n)
    {
        TextBox(s, W - 1500000, H - 420000, 900000, 300000, new[] { n.ToString() }, 11, Text, algn: "r");
    }

    // ---------- public slide API ----------
    public void AddTitle(string title, string subtitle, string notes = "")
    {
        var s = new Slide { Background = _t.TitleSlideBg, Notes = notes };
        var dark = _t.TitleSlideBg != _t.Background;
        switch (_t.Layout)
        {
            case SlideLayout.SideBar:
                Rect(s, 0, 0, 380000, H, Accent);
                TextBox(s, 1100000, 1900000, W - 2000000, 1600000, new[] { title }, 44, _t.TitleSlideText, bold: true, anchor: "b");
                Rect(s, 1100000, 3650000, 1500000, 60000, Accent);
                TextBox(s, 1100000, 3850000, W - 2000000, 700000, new[] { subtitle }, 20, _t.TitleSlideSub);
                break;
            case SlideLayout.Minimal:
                TextBox(s, 900000, 2100000, W - 1800000, 1500000, new[] { title }, 46, _t.TitleSlideText, bold: true, anchor: "b");
                Rect(s, 900000, 3750000, W - 1800000, 12700, _t.TitleSlideText);
                TextBox(s, 900000, 3950000, W - 1800000, 700000, new[] { subtitle }, 18, _t.TitleSlideSub);
                break;
            default:
                Rect(s, 0, H - 200000, W, 200000, Accent);
                TextBox(s, 900000, 2000000, W - 1800000, 1500000, new[] { title }, 44, _t.TitleSlideText, bold: true, anchor: "b");
                Rect(s, 900000, 3650000, 1500000, 60000, Accent);
                TextBox(s, 900000, 3850000, W - 1800000, 700000, new[] { subtitle }, 20, _t.TitleSlideSub);
                break;
        }
        _ = dark;
        _slides.Add(s);
    }

    public void AddBullets(string title, IEnumerable<string> bullets, string notes = "", int size = 24)
    {
        var s = new Slide { Notes = notes };
        Header(s, title);
        TextBox(s, ContentX, 1500000, ContentW, H - 2100000, bullets, size, Text, bullets: true);
        Footer(s, _slides.Count + 1);
        _slides.Add(s);
    }

    public bool AddImageSlide(string title, byte[] data, string notes = "")
    {
        var s = new Slide { Notes = notes };
        Header(s, title);
        if (!Picture(s, data, ContentX, 1450000, ContentW, H - 1900000)) return false;
        Footer(s, _slides.Count + 1);
        _slides.Add(s);
        return true;
    }

    public void AddTable(string title, IReadOnlyList<IReadOnlyList<string>> rows, string notes = "")
    {
        var s = new Slide { Notes = notes };
        Header(s, title);
        Table(s, rows, ContentX, 1500000, ContentW);
        Footer(s, _slides.Count + 1);
        _slides.Add(s);
    }

    public void AddFullImage(byte[] data, string notes = "")
    {
        var s = new Slide { Notes = notes, Background = "FFFFFF" };
        if (Picture(s, data, 0, 0, W, H)) _slides.Add(s);
    }

    public void AddClosing(string title, string subtitle)
    {
        var s = new Slide { Background = _t.TitleSlideBg };
        if (_t.Layout == SlideLayout.SideBar) Rect(s, 0, 0, 380000, H, Accent);
        else if (_t.Layout == SlideLayout.TopBar) Rect(s, 0, H - 200000, W, 200000, Accent);
        TextBox(s, 900000, 2400000, W - 1800000, 1200000, new[] { title }, 54, _t.TitleSlideText, bold: true, algn: "ctr", anchor: "ctr");
        if (_t.Layout == SlideLayout.Minimal) Rect(s, W / 2 - 600000, 3650000, 1200000, 12700, _t.TitleSlideText);
        TextBox(s, 900000, 3750000, W - 1800000, 600000, new[] { subtitle }, 20, _t.TitleSlideSub, algn: "ctr");
        _slides.Add(s);
    }

    // ---------- packaging ----------
    const string NsA = "http://schemas.openxmlformats.org/drawingml/2006/main";
    const string NsP = "http://schemas.openxmlformats.org/presentationml/2006/main";
    const string NsR = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const string RelBase = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    const string Decl = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";

    public void Save(string path)
    {
        using var fs = new FileStream(path, FileMode.Create);
        using var zip = new ZipArchive(fs, ZipArchiveMode.Create);
        void Put(string name, string content)
        {
            var e = zip.CreateEntry(name, CompressionLevel.Optimal);
            using var w = new StreamWriter(e.Open(), new UTF8Encoding(false));
            w.Write(content);
        }
        void PutBin(string name, byte[] data)
        {
            var e = zip.CreateEntry(name, CompressionLevel.Optimal);
            using var st = e.Open(); st.Write(data);
        }
        string Rels(params (string id, string type, string target)[] rels) =>
            Decl + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
            string.Concat(rels.Select(r => $"<Relationship Id=\"{r.id}\" Type=\"{RelBase}{r.type}\" Target=\"{r.target}\"/>")) +
            "</Relationships>";

        var n = _slides.Count;
        var ct = new StringBuilder(Decl + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Default Extension=\"png\" ContentType=\"image/png\"/>");
        ct.Append("<Override PartName=\"/ppt/presentation.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml\"/>");
        ct.Append("<Override PartName=\"/ppt/slideMasters/slideMaster1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml\"/>");
        ct.Append("<Override PartName=\"/ppt/slideLayouts/slideLayout1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml\"/>");
        ct.Append("<Override PartName=\"/ppt/notesMasters/notesMaster1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml\"/>");
        ct.Append("<Override PartName=\"/ppt/theme/theme1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.theme+xml\"/>");
        ct.Append("<Override PartName=\"/ppt/theme/theme2.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.theme+xml\"/>");
        for (var i = 1; i <= n; i++)
        {
            ct.Append($"<Override PartName=\"/ppt/slides/slide{i}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.slide+xml\"/>");
            ct.Append($"<Override PartName=\"/ppt/notesSlides/notesSlide{i}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml\"/>");
        }
        ct.Append("</Types>");
        Put("[Content_Types].xml", ct.ToString());
        Put("_rels/.rels", Rels(("rId1", "officeDocument", "ppt/presentation.xml")));

        var sldIds = string.Concat(Enumerable.Range(1, n).Select(i => $"<p:sldId id=\"{255 + i}\" r:id=\"rId{i + 3}\"/>"));
        Put("ppt/presentation.xml", Decl + $"<p:presentation xmlns:a=\"{NsA}\" xmlns:r=\"{NsR}\" xmlns:p=\"{NsP}\"><p:sldMasterIdLst><p:sldMasterId id=\"2147483648\" r:id=\"rId1\"/></p:sldMasterIdLst><p:notesMasterIdLst><p:notesMasterId r:id=\"rId2\"/></p:notesMasterIdLst><p:sldIdLst>{sldIds}</p:sldIdLst><p:sldSz cx=\"{W}\" cy=\"{H}\"/><p:notesSz cx=\"6858000\" cy=\"9144000\"/></p:presentation>");
        var prels = new List<(string, string, string)> { ("rId1", "slideMaster", "slideMasters/slideMaster1.xml"), ("rId2", "notesMaster", "notesMasters/notesMaster1.xml"), ("rId3", "theme", "theme/theme1.xml") };
        for (var i = 1; i <= n; i++) prels.Add(($"rId{i + 3}", "slide", $"slides/slide{i}.xml"));
        Put("ppt/_rels/presentation.xml.rels", Rels(prels.ToArray()));

        Put("ppt/slideMasters/slideMaster1.xml", Decl + $"<p:sldMaster xmlns:a=\"{NsA}\" xmlns:r=\"{NsR}\" xmlns:p=\"{NsP}\"><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val=\"FFFFFF\"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMap bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\" accent4=\"accent4\" accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"/><p:sldLayoutIdLst><p:sldLayoutId id=\"2147483649\" r:id=\"rId1\"/></p:sldLayoutIdLst></p:sldMaster>");
        Put("ppt/slideMasters/_rels/slideMaster1.xml.rels", Rels(("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"), ("rId2", "theme", "../theme/theme1.xml")));
        Put("ppt/slideLayouts/slideLayout1.xml", Decl + $"<p:sldLayout xmlns:a=\"{NsA}\" xmlns:r=\"{NsR}\" xmlns:p=\"{NsP}\" type=\"blank\" preserve=\"1\"><p:cSld name=\"Blank\"><p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>");
        Put("ppt/slideLayouts/_rels/slideLayout1.xml.rels", Rels(("rId1", "slideMaster", "../slideMasters/slideMaster1.xml")));
        Put("ppt/notesMasters/notesMaster1.xml", Decl + $"<p:notesMaster xmlns:a=\"{NsA}\" xmlns:r=\"{NsR}\" xmlns:p=\"{NsP}\"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMap bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\" accent4=\"accent4\" accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"/></p:notesMaster>");
        Put("ppt/notesMasters/_rels/notesMaster1.xml.rels", Rels(("rId1", "theme", "../theme/theme2.xml")));
        Put("ppt/theme/theme1.xml", Theme());
        Put("ppt/theme/theme2.xml", Theme());

        var imgNo = 0;
        for (var i = 1; i <= n; i++)
        {
            var s = _slides[i - 1];
            var bg = s.Background != null ? $"<p:bg><p:bgPr><a:solidFill><a:srgbClr val=\"{s.Background}\"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>" : "";
            Put($"ppt/slides/slide{i}.xml", Decl + $"<p:sld xmlns:a=\"{NsA}\" xmlns:r=\"{NsR}\" xmlns:p=\"{NsP}\"><p:cSld>{bg}<p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{s.Shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>");
            var rl = new List<(string, string, string)> { ("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml") };
            foreach (var (rid, png) in s.Images)
            {
                imgNo++;
                PutBin($"ppt/media/image{imgNo}.png", png);
                rl.Add((rid, "image", $"../media/image{imgNo}.png"));
            }
            rl.Add(($"rId{s.Images.Count + 2}", "notesSlide", $"../notesSlides/notesSlide{i}.xml"));
            Put($"ppt/slides/_rels/slide{i}.xml.rels", Rels(rl.ToArray()));

            var notes = string.IsNullOrWhiteSpace(s.Notes) ? "" : string.Concat(s.Notes.Split('\n').Select(l => $"<a:p><a:r><a:rPr lang=\"en-US\"/><a:t>{E(l)}</a:t></a:r></a:p>"));
            if (notes == "") notes = "<a:p><a:endParaRPr lang=\"en-US\"/></a:p>";
            Put($"ppt/notesSlides/notesSlide{i}.xml", Decl + $"<p:notes xmlns:a=\"{NsA}\" xmlns:r=\"{NsR}\" xmlns:p=\"{NsP}\"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"Notes\"/><p:cNvSpPr><a:spLocks noGrp=\"1\"/></p:cNvSpPr><p:nvPr><p:ph type=\"body\" idx=\"1\"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>{notes}</p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>");
            Put($"ppt/notesSlides/_rels/notesSlide{i}.xml.rels", Rels(("rId1", "notesMaster", "../notesMasters/notesMaster1.xml"), ("rId2", "slide", $"../slides/slide{i}.xml")));
        }
    }

    string Theme() => Decl + $"<a:theme xmlns:a=\"{NsA}\" name=\"DocConverter\"><a:themeElements><a:clrScheme name=\"DC\"><a:dk1><a:srgbClr val=\"{Text}\"/></a:dk1><a:lt1><a:srgbClr val=\"FFFFFF\"/></a:lt1><a:dk2><a:srgbClr val=\"{Navy}\"/></a:dk2><a:lt2><a:srgbClr val=\"{Light}\"/></a:lt2><a:accent1><a:srgbClr val=\"{Accent}\"/></a:accent1><a:accent2><a:srgbClr val=\"1ABC9C\"/></a:accent2><a:accent3><a:srgbClr val=\"F39C12\"/></a:accent3><a:accent4><a:srgbClr val=\"E74C3C\"/></a:accent4><a:accent5><a:srgbClr val=\"8E44AD\"/></a:accent5><a:accent6><a:srgbClr val=\"7F8C8D\"/></a:accent6><a:hlink><a:srgbClr val=\"{Accent}\"/></a:hlink><a:folHlink><a:srgbClr val=\"8E44AD\"/></a:folHlink></a:clrScheme><a:fontScheme name=\"DC\"><a:majorFont><a:latin typeface=\"{Font}\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:majorFont><a:minorFont><a:latin typeface=\"{Font}\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:minorFont></a:fontScheme><a:fmtScheme name=\"DC\"><a:fillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w=\"6350\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln><a:ln w=\"12700\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln><a:ln w=\"19050\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>";
}
