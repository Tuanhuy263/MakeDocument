using System.IO;
using System.Text.Json;

namespace DocConverter.App;

public sealed class AppSettings
{
    public string? Language { get; set; }
    public bool Dark { get; set; }
    public string TemplateId { get; set; } = "corporate";
    public string OutputDir { get; set; } = "";
    public bool PdfAsImages { get; set; }

    static string FilePath => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "DocConverter", "settings.json");

    public static AppSettings Load()
    {
        try { if (File.Exists(FilePath)) return JsonSerializer.Deserialize<AppSettings>(File.ReadAllText(FilePath)) ?? new(); }
        catch { }
        return new();
    }

    public void Save()
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(FilePath)!);
            File.WriteAllText(FilePath, JsonSerializer.Serialize(this, new JsonSerializerOptions { WriteIndented = true }));
        }
        catch { }
    }
}
