using System.Runtime.InteropServices;

namespace DocConverter.Core.Writers;

/// <summary>Exact Word-to-PDF export through Microsoft Word (late-bound COM). Windows only.</summary>
public static class WordExporter
{
    public static bool IsAvailable()
    {
        if (!OperatingSystem.IsWindows()) return false;
        return Type.GetTypeFromProgID("Word.Application") != null;
    }

    /// <summary>Returns null on success, otherwise an error message.</summary>
    public static string? Export(string input, string outPdf, CancellationToken ct)
    {
        var t = Type.GetTypeFromProgID("Word.Application");
        if (t == null) return "Microsoft Word is not installed.";
        object? app = null, doc = null;
        try
        {
            app = Activator.CreateInstance(t)!;
            t.InvokeMember("Visible", System.Reflection.BindingFlags.SetProperty, null, app, new object[] { false });
            t.InvokeMember("DisplayAlerts", System.Reflection.BindingFlags.SetProperty, null, app, new object[] { 0 });
            var docs = t.InvokeMember("Documents", System.Reflection.BindingFlags.GetProperty, null, app, null)!;
            // Open(FileName, ConfirmConversions, ReadOnly, AddToRecentFiles)
            doc = docs.GetType().InvokeMember("Open", System.Reflection.BindingFlags.InvokeMethod, null, docs,
                new object[] { input, false, true, false })!;
            ct.ThrowIfCancellationRequested();
            // ExportAsFixedFormat(OutputFileName, ExportFormat=17 (PDF), OpenAfterExport=false,
            //   OptimizeFor=0 (print), Range=0, From, To, Item=0, IncludeDocProps=true, KeepIRM=true,
            //   CreateBookmarks=1 (headings), DocStructureTags=true, BitmapMissingFonts=true)
            doc.GetType().InvokeMember("ExportAsFixedFormat", System.Reflection.BindingFlags.InvokeMethod, null, doc,
                new object[] { outPdf, 17, false, 0, 0, 1, 1, 0, true, true, 1, true, true });
            return null;
        }
        catch (OperationCanceledException) { throw; }
        catch (Exception ex)
        {
            var e = ex is System.Reflection.TargetInvocationException { InnerException: { } ie } ? ie : ex;
            return "Microsoft Word could not export the file: " + e.Message;
        }
        finally
        {
            try { if (doc != null) { doc.GetType().InvokeMember("Close", System.Reflection.BindingFlags.InvokeMethod, null, doc, new object[] { 0 }); Marshal.ReleaseComObject(doc); } } catch { }
            try { if (app != null) { t.InvokeMember("Quit", System.Reflection.BindingFlags.InvokeMethod, null, app, new object[] { 0 }); Marshal.ReleaseComObject(app); } } catch { }
        }
    }
}

/// <summary>PDF-to-Word through Microsoft Word's PDF Reflow (Word 2013+). Windows only.</summary>
public static class WordPdfImporter
{
    /// <summary>Returns null on success, otherwise an error message.</summary>
    public static string? Convert(string inputPdf, string outDocx, CancellationToken ct)
    {
        var t = Type.GetTypeFromProgID("Word.Application");
        if (t == null) return "Microsoft Word is not installed.";
        object? app = null, doc = null;
        var step = "Open";
        var bf = System.Reflection.BindingFlags.InvokeMethod;
        try
        {
            app = Activator.CreateInstance(t)!;
            t.InvokeMember("Visible", System.Reflection.BindingFlags.SetProperty, null, app, new object[] { false });
            t.InvokeMember("DisplayAlerts", System.Reflection.BindingFlags.SetProperty, null, app, new object[] { 0 });
            var docs = t.InvokeMember("Documents", System.Reflection.BindingFlags.GetProperty, null, app, null)!;
            // Open(FileName, ConfirmConversions=false, ReadOnly=true, AddToRecentFiles=false);
            // with ConfirmConversions=false, Word converts PDFs without asking.
            doc = docs.GetType().InvokeMember("Open", bf, null, docs, new object[] { inputPdf, false, true, false })!;
            ct.ThrowIfCancellationRequested();
            // SaveAs2(FileName, FileFormat=16 (wdFormatXMLDocument / .docx))
            step = "SaveAs2";
            doc.GetType().InvokeMember("SaveAs2", bf, null, doc, new object[] { outDocx, 16 });
            return null;
        }
        catch (OperationCanceledException) { throw; }
        catch (Exception ex)
        {
            var e = ex is System.Reflection.TargetInvocationException { InnerException: { } ie } ? ie : ex;
            return $"Microsoft Word could not convert the PDF ({step}): " + e.Message;
        }
        finally
        {
            try { if (doc != null) { doc.GetType().InvokeMember("Close", bf, null, doc, new object[] { 0 }); Marshal.ReleaseComObject(doc); } } catch { }
            try { if (app != null) { t.InvokeMember("Quit", bf, null, app, new object[] { 0 }); Marshal.ReleaseComObject(app); } } catch { }
        }
    }
}
