using System.Globalization;
using DocConverter.Core.Models;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;

namespace DocConverter.Core.Readers;

public static class DocxReader
{
    const double Emu = 12700.0;   // EMU per point
    const double Twip = 20.0;     // twips per point

    sealed class Ctx
    {
        public MainDocumentPart Main = null!;
        public Dictionary<string, Style> Styles = new();
        public RunProperties? DefRun;
        public ParagraphProperties? DefPara;
        public Dictionary<(int num, int lvl), (string fmt, string text)> Numbering = new();
        public Dictionary<(int num, int lvl), (double left, double hang)> NumIndent = new();
        public Dictionary<int, int> Counters = new();
        public DocModel Model = null!;
        public OpenXmlPart Part = null!;
    }

    public static DocModel Read(string path)
    {
        var model = new DocModel { Title = Path.GetFileNameWithoutExtension(path) };
        using var doc = WordprocessingDocument.Open(path, false);
        var main = doc.MainDocumentPart ?? throw new InvalidDataException("Document has no body.");
        var body = main.Document?.Body ?? throw new InvalidDataException("Document has no body.");
        var cx = new Ctx { Main = main, Model = model, Part = main };

        if (main.StyleDefinitionsPart?.Styles is { } st)
        {
            foreach (var s in st.Elements<Style>()) if (s.StyleId?.Value is { } id) cx.Styles[id] = s;
            cx.DefRun = st.DocDefaults?.RunPropertiesDefault?.RunPropertiesBaseStyle != null
                ? new RunProperties(st.DocDefaults.RunPropertiesDefault.RunPropertiesBaseStyle.OuterXml) : null;
            cx.DefPara = st.DocDefaults?.ParagraphPropertiesDefault?.ParagraphPropertiesBaseStyle != null
                ? new ParagraphProperties(st.DocDefaults.ParagraphPropertiesDefault.ParagraphPropertiesBaseStyle.OuterXml) : null;
        }
        LoadNumbering(main, cx);

        var defRun = Resolve(cx, null, null, null);
        model.DefaultFont = defRun.font;
        model.DefaultSize = defRun.size ?? 11;

        ReadBlocks(body.ChildElements, cx, model.Blocks);

        var sect = body.Elements<SectionProperties>().LastOrDefault()
                   ?? body.Descendants<SectionProperties>().LastOrDefault();
        if (sect != null) ReadSection(sect, main, cx, model);

        if (body.Descendants<SdtBlock>().Any() || body.Descendants<Picture>().Any()
            || body.Descendants<TextBoxContent>().Any())
            model.Warnings.Add("Some embedded objects (text boxes / content controls / legacy pictures) may not be converted.");
        return model;
    }

    // ---------- sections ----------
    static void ReadSection(SectionProperties sect, MainDocumentPart main, Ctx cx, DocModel model)
    {
        var sz = sect.GetFirstChild<PageSize>();
        var mg = sect.GetFirstChild<PageMargin>();
        double W = (sz?.Width?.Value ?? 11906) / Twip, H = (sz?.Height?.Value ?? 16838) / Twip;
        if (sz?.Orient?.Value == PageOrientationValues.Landscape && W < H) (W, H) = (H, W);
        double Tw(int? v, double d) => (v ?? d) / Twip;
        model.Page = new PageInfo(W, H,
            Tw(mg?.Top?.Value, 1134), Tw(mg?.Bottom?.Value, 1134),
            Tw((int?)(mg?.Left?.Value), 1134), Tw((int?)(mg?.Right?.Value), 1134),
            Tw((int?)(mg?.Header?.Value), 708), Tw((int?)(mg?.Footer?.Value), 708));

        var hRef = sect.Elements<HeaderReference>().FirstOrDefault(r => r.Type?.Value == HeaderFooterValues.Default);
        if (hRef?.Id?.Value is { } hid && main.GetPartById(hid) is HeaderPart hp)
        { cx.Part = hp; ReadBlocks(hp.Header.ChildElements, cx, model.Header); }
        var fRef = sect.Elements<FooterReference>().FirstOrDefault(r => r.Type?.Value == HeaderFooterValues.Default);
        if (fRef?.Id?.Value is { } fid && main.GetPartById(fid) is FooterPart fp)
        { cx.Part = fp; ReadBlocks(fp.Footer.ChildElements, cx, model.Footer); }
        cx.Part = main;
    }

    // ---------- blocks ----------
    static void ReadBlocks(IEnumerable<OpenXmlElement> elements, Ctx cx, List<Block> into)
    {
        foreach (var el in elements)
        {
            switch (el)
            {
                case Paragraph p: ReadParagraph(p, cx, into); break;
                case Table t: into.Add(ReadTable(t, cx)); break;
                case SdtBlock sdt when sdt.SdtContentBlock != null: ReadBlocks(sdt.SdtContentBlock.ChildElements, cx, into); break;
            }
        }
    }

    static void ReadParagraph(Paragraph p, Ctx cx, List<Block> into)
    {
        // Images (inline and anchored)
        foreach (var drawing in p.Descendants<Drawing>())
        {
            var blip = drawing.Descendants<A.Blip>().FirstOrDefault();
            var id = blip?.Embed?.Value;
            if (id == null) continue;
            try
            {
                if (cx.Part.GetPartById(id) is ImagePart ip)
                {
                    using var s = ip.GetStream();
                    using var ms = new MemoryStream();
                    s.CopyTo(ms);
                    var ext = drawing.Descendants<DW.Extent>().FirstOrDefault();
                    into.Add(new ImageBlock(ms.ToArray())
                    {
                        WidthPt = ext?.Cx?.Value is { } cw ? cw / Emu : null,
                        HeightPt = ext?.Cy?.Value is { } ch ? ch / Emu : null,
                        Align = Align(p.ParagraphProperties?.Justification?.Val?.Value)
                    });
                }
            }
            catch { cx.Model.Warnings.Add("An image could not be read."); }
        }

        var ppr = p.ParagraphProperties;
        var styleId = ppr?.ParagraphStyleId?.Val?.Value;
        var pf = ResolvePara(cx, styleId, ppr);

        // Build runs in document order (handles complex fields; cached field results are skipped)
        var runs = new List<TextRun>();
        var fstate = 0; // 0 none, 1 collecting instruction, 2 skipping cached result
        var instr = new System.Text.StringBuilder();
        var fkind = RunField.None;
        foreach (var r in p.Descendants<Run>())
        {
            if (r.Ancestors<DeletedRun>().Any()) continue;
            var rf = Resolve(cx, styleId, r.RunProperties, r.RunProperties?.RunStyle?.Val?.Value);
            var text = new System.Text.StringBuilder();
            void Emit()
            {
                if (text.Length == 0) return;
                runs.Add(ToRun(text.ToString(), rf, RunField.None));
                text.Clear();
            }
            foreach (var c in r.ChildElements)
            {
                switch (c)
                {
                    case FieldChar fc:
                        var ft = fc.FieldCharType?.Value;
                        if (ft == FieldCharValues.Begin) { Emit(); fstate = 1; instr.Clear(); fkind = RunField.None; }
                        else if (ft == FieldCharValues.Separate && fstate == 1)
                        {
                            var s = instr.ToString().Trim().ToUpperInvariant();
                            fkind = s.StartsWith("PAGE") ? RunField.Page : s.StartsWith("NUMPAGES") ? RunField.NumPages : RunField.None;
                            if (fkind != RunField.None) runs.Add(ToRun("#", rf, fkind));
                            fstate = fkind != RunField.None ? 2 : 0; // keep cached text of unknown fields
                        }
                        else if (ft == FieldCharValues.End) { fstate = 0; }
                        break;
                    case FieldCode code when fstate == 1: instr.Append(code.Text); break;
                    case Text t when fstate != 2 && fstate != 1: text.Append(t.Text); break;
                    case TabChar when fstate == 0: text.Append('\t'); break;
                    case Break b when b.Type?.Value == BreakValues.Page && fstate == 0:
                        Emit(); into.Add(new PageBreakBlock()); break;
                    case Break when fstate == 0: text.Append('\n'); break;
                }
            }
            Emit();
        }
        foreach (var f in p.Elements<SimpleField>())
        {
            var ins = f.Instruction?.Value?.Trim().ToUpperInvariant() ?? "";
            var kind = ins.StartsWith("PAGE") ? RunField.Page : ins.StartsWith("NUMPAGES") ? RunField.NumPages : RunField.None;
            if (kind != RunField.None) runs.Add(new TextRun("#", Field: kind, Size: pf.run.size, Font: pf.run.font));
            else foreach (var r in f.Descendants<Run>()) runs.Add(ToRun(r.InnerText, Resolve(cx, styleId, r.RunProperties, null), RunField.None));
        }

        var plain = string.Concat(runs.Select(r => r.Text));
        var (marker, numLeft, numHang) = Number(cx, ppr, styleId);

        // Headings
        var level = HeadingLevel(cx, styleId);
        if (level > 0 && !string.IsNullOrWhiteSpace(plain))
        {
            var fmt = new ParagraphBlock(runs, false)
            {
                Align = pf.align, SpaceBefore = pf.before, SpaceAfter = pf.after, LeftIndent = pf.left,
                RightIndent = pf.right, Hanging = pf.hanging, LineSpacing = pf.line, Marker = marker
            };
            into.Add(new HeadingBlock(level, plain.Trim()) { Formatted = fmt });
            return;
        }

        if (runs.Count == 0)
        {
            // Empty paragraph still occupies vertical space in Word.
            if (!p.Descendants<Drawing>().Any() && !p.Descendants<Break>().Any())
                into.Add(new ParagraphBlock(new[] { new TextRun(" ", Size: pf.run.size, Font: pf.run.font) }, false)
                { SpaceBefore = pf.before, SpaceAfter = pf.after, LineSpacing = pf.line });
            return;
        }

        into.Add(new ParagraphBlock(runs, marker != null)
        {
            Align = pf.align, SpaceBefore = pf.before, SpaceAfter = pf.after,
            LeftIndent = marker != null && pf.left == 0 ? numLeft : pf.left,
            RightIndent = pf.right,
            Hanging = marker != null && pf.hanging == 0 ? numHang : pf.hanging,
            LineSpacing = pf.line, Marker = marker
        });
    }

    static TextRun ToRun(string text, (bool bold, bool italic, double? size, bool ul, bool strike, string? color, string? font) f, RunField field) =>
        new(text, f.bold, f.italic, f.size, f.ul, f.strike, f.color, f.font, field);

    // ---------- tables ----------
    static TableBlock ReadTable(Table t, Ctx cx)
    {
        var grid = t.GetFirstChild<TableGrid>()?.Elements<GridColumn>().Select(g => (g.Width?.Value is { } w ? double.Parse(w, CultureInfo.InvariantCulture) : 2000) / Twip).ToList()
                   ?? new List<double>();
        var cells = new List<CellModel>();
        var simple = new List<IReadOnlyList<string>>();
        var vmerge = new Dictionary<int, int>(); // col -> index in cells of the restarting cell
        var row = 0;
        foreach (var tr in t.Elements<TableRow>())
        {
            var col = 0; var texts = new List<string>();
            foreach (var tc in tr.Elements<DocumentFormat.OpenXml.Wordprocessing.TableCell>())
            {
                var tcp = tc.TableCellProperties;
                var span = tcp?.GridSpan?.Val?.Value ?? 1;
                var vm = tcp?.VerticalMerge;
                texts.Add(tc.InnerText);
                if (vm != null && (vm.Val == null || vm.Val.Value == MergedCellValues.Continue))
                {
                    if (vmerge.TryGetValue(col, out var ci)) cells[ci] = cells[ci] with { RowSpan = cells[ci].RowSpan + 1 };
                    col += span; continue;
                }
                var content = new List<Block>();
                ReadBlocks(tc.ChildElements, cx, content);
                var fill = tcp?.Shading?.Fill?.Value;
                if (fill == "auto") fill = null;
                cells.Add(new CellModel(content, fill, row, col, span, 1));
                if (vm != null) vmerge[col] = cells.Count - 1; else vmerge.Remove(col);
                col += span;
            }
            simple.Add(texts);
            row++;
        }
        if (grid.Count == 0)
        {
            var n = cells.Count == 0 ? 1 : cells.Max(c => c.Col + c.ColSpan);
            grid = Enumerable.Repeat(400.0 / n, n).ToList();
        }
        var bdr = t.GetFirstChild<TableProperties>()?.TableBorders;
        var has = bdr?.TopBorder?.Val?.Value is { } v && v != BorderValues.None && v != BorderValues.Nil
                  || bdr?.InsideHorizontalBorder?.Val?.Value is { } v2 && v2 != BorderValues.None && v2 != BorderValues.Nil;
        var styleName = t.GetFirstChild<TableProperties>()?.TableStyle?.Val?.Value;
        if (!has && styleName != null && styleName.Contains("Grid", StringComparison.OrdinalIgnoreCase)) has = true;
        var color = bdr?.TopBorder?.Color?.Value is { } c && c != "auto" ? c : "000000";
        var bw = bdr?.TopBorder?.Size?.Value is { } sz ? sz / 8.0 : 0.5;
        return new TableBlock(simple) { Layout = new TableModel(grid, cells, has, color, bw) };
    }

    // ---------- numbering ----------
    static void LoadNumbering(MainDocumentPart main, Ctx cx)
    {
        var num = main.NumberingDefinitionsPart?.Numbering;
        if (num == null) return;
        var abs = num.Elements<AbstractNum>().ToDictionary(a => a.AbstractNumberId!.Value);
        foreach (var n in num.Elements<NumberingInstance>())
        {
            if (n.NumberID?.Value is not { } nid || n.AbstractNumId?.Val?.Value is not { } aid || !abs.TryGetValue(aid, out var a)) continue;
            foreach (var l in a.Elements<Level>())
            {
                var lvl = l.LevelIndex?.Value ?? 0;
                cx.Numbering[(nid, lvl)] = (l.NumberingFormat?.Val?.InnerText ?? "decimal", l.LevelText?.Val?.Value ?? "•");
                var pp = l.PreviousParagraphProperties?.Indentation;
                if (pp != null) cx.NumIndent[(nid, lvl)] = ((int.TryParse(pp.Left?.Value, out var le) ? le : 720) / Twip,
                                                            (int.TryParse(pp.Hanging?.Value, out var h) ? h : 360) / Twip);
            }
        }
    }

    static (string? marker, double left, double hang) Number(Ctx cx, ParagraphProperties? ppr, string? styleId)
    {
        var np = ppr?.NumberingProperties;
        if (np == null && styleId != null && cx.Styles.TryGetValue(styleId, out var st))
            np = st.StyleParagraphProperties?.NumberingProperties;
        var nid = np?.NumberingId?.Val?.Value;
        if (nid is null or 0) return (null, 0, 0);
        var lvl = np!.NumberingLevelReference?.Val?.Value ?? 0;
        if (!cx.Numbering.TryGetValue((nid.Value, lvl), out var def)) return ("•", 18, 18);
        var (left, hang) = cx.NumIndent.TryGetValue((nid.Value, lvl), out var ind) ? ind : (36.0 * (lvl + 1), 18.0);
        if (def.fmt == "bullet") return ("•", left, hang);
        var key = nid.Value * 100 + lvl;
        cx.Counters[key] = cx.Counters.GetValueOrDefault(key) + 1;
        for (var d = lvl + 1; d < 9; d++) cx.Counters.Remove(nid.Value * 100 + d);
        var text = def.text;
        for (var i = 0; i <= lvl; i++)
        {
            var c = cx.Counters.GetValueOrDefault(nid.Value * 100 + i, 1);
            text = text.Replace($"%{i + 1}", Fmt(def.fmt, c));
        }
        return (text, left, hang);
    }

    static string Fmt(string fmt, int n) => fmt switch
    {
        "lowerLetter" => ((char)('a' + (n - 1) % 26)).ToString(),
        "upperLetter" => ((char)('A' + (n - 1) % 26)).ToString(),
        "lowerRoman" => Roman(n).ToLowerInvariant(),
        "upperRoman" => Roman(n),
        _ => n.ToString()
    };

    static string Roman(int n)
    {
        var v = new[] { 1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1 };
        var s = new[] { "M", "CM", "D", "CD", "C", "XC", "L", "XL", "X", "IX", "V", "IV", "I" };
        var r = new System.Text.StringBuilder();
        for (var i = 0; i < v.Length; i++) while (n >= v[i]) { r.Append(s[i]); n -= v[i]; }
        return r.ToString();
    }

    // ---------- style resolution ----------
    static IEnumerable<Style> Chain(Ctx cx, string? id)
    {
        var seen = new HashSet<string>();
        while (id != null && cx.Styles.TryGetValue(id, out var s) && seen.Add(id))
        {
            yield return s;
            id = s.BasedOn?.Val?.Value;
        }
    }

    static (bool bold, bool italic, double? size, bool ul, bool strike, string? color, string? font) Resolve(
        Ctx cx, string? paraStyle, RunProperties? direct, string? runStyle)
    {
        bool bold = false, italic = false, ul = false, strike = false; double? size = null; string? color = null, font = null;
        void Apply(OpenXmlElement? rp)
        {
            if (rp == null) return;
            if (rp.GetFirstChild<Bold>() is { } b) bold = b.Val?.Value ?? true;
            if (rp.GetFirstChild<Italic>() is { } i) italic = i.Val?.Value ?? true;
            if (rp.GetFirstChild<Strike>() is { } s) strike = s.Val?.Value ?? true;
            if (rp.GetFirstChild<Underline>() is { } u) ul = u.Val?.Value != UnderlineValues.None;
            if (rp.GetFirstChild<FontSize>()?.Val?.Value is { } fs && double.TryParse(fs, CultureInfo.InvariantCulture, out var h)) size = h / 2;
            if (rp.GetFirstChild<Color>()?.Val?.Value is { } c && c != "auto") color = c;
            if (rp.GetFirstChild<RunFonts>() is { } f) font = f.Ascii?.Value ?? f.HighAnsi?.Value ?? font;
        }
        Apply(cx.DefRun);
        foreach (var s in Chain(cx, paraStyle).Reverse()) Apply(s.StyleRunProperties);
        foreach (var s in Chain(cx, runStyle).Reverse()) Apply(s.StyleRunProperties);
        Apply(direct);
        return (bold, italic, size, ul, strike, color, font);
    }

    static (ParaAlign align, double before, double after, double left, double right, double hanging, double? line,
        (bool bold, bool italic, double? size, bool ul, bool strike, string? color, string? font) run) ResolvePara(Ctx cx, string? styleId, ParagraphProperties? direct)
    {
        var align = ParaAlign.Left; double before = 0, after = 0, left = 0, right = 0, hang = 0; double? line = null;
        void Apply(OpenXmlElement? pp)
        {
            if (pp == null) return;
            if (pp.GetFirstChild<Justification>()?.Val?.Value is { } j) align = Align(j);
            if (pp.GetFirstChild<SpacingBetweenLines>() is { } sp)
            {
                if (int.TryParse(sp.Before?.Value, out var b)) before = b / Twip;
                if (int.TryParse(sp.After?.Value, out var a)) after = a / Twip;
                if (int.TryParse(sp.Line?.Value, out var l) && (sp.LineRule == null || sp.LineRule.Value == LineSpacingRuleValues.Auto)) line = l / 240.0;
            }
            if (pp.GetFirstChild<Indentation>() is { } ind)
            {
                if (int.TryParse(ind.Left?.Value ?? ind.Start?.Value, out var lf)) left = lf / Twip;
                if (int.TryParse(ind.Right?.Value ?? ind.End?.Value, out var rt)) right = rt / Twip;
                if (int.TryParse(ind.Hanging?.Value, out var hg)) hang = hg / Twip;
                else if (int.TryParse(ind.FirstLine?.Value, out var fl)) hang = -fl / Twip;
            }
        }
        Apply(cx.DefPara);
        foreach (var s in Chain(cx, styleId ?? DefaultParaStyle(cx)).Reverse()) Apply(s.StyleParagraphProperties);
        Apply(direct);
        return (align, before, after, left, right, hang, line, Resolve(cx, styleId ?? DefaultParaStyle(cx), null, null));
    }

    static string? DefaultParaStyle(Ctx cx) =>
        cx.Styles.Values.FirstOrDefault(s => s.Type?.Value == StyleValues.Paragraph && (s.Default?.Value ?? false))?.StyleId?.Value;

    static ParaAlign Align(JustificationValues? j) =>
        j == null ? ParaAlign.Left
        : j == JustificationValues.Center ? ParaAlign.Center
        : j == JustificationValues.Right ? ParaAlign.Right
        : j == JustificationValues.Both ? ParaAlign.Justify : ParaAlign.Left;

    static int HeadingLevel(Ctx cx, string? id)
    {
        foreach (var s in Chain(cx, id))
        {
            var name = (s.StyleName?.Val?.Value ?? s.StyleId?.Value ?? "").Replace(" ", "");
            if (name.Equals("Title", StringComparison.OrdinalIgnoreCase)) return 1;
            if (name.StartsWith("heading", StringComparison.OrdinalIgnoreCase) && int.TryParse(name.AsSpan(7), out var lvl))
                return Math.Clamp(lvl, 1, 3);
        }
        return 0;
    }
}
