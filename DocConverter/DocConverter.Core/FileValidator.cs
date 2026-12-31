namespace DocConverter.Core;

public static class FileValidator
{
    public static string? Validate(string path, params string[] extensions)
    {
        if (!File.Exists(path)) return "File not found.";
        var ext = Path.GetExtension(path).ToLowerInvariant();
        if (!extensions.Contains(ext))
            return $"Unsupported format '{ext}'. Supported: {string.Join(", ", extensions)}.";
        if (new FileInfo(path).Length == 0) return "File is empty.";
        return null;
    }

    public static string UniqueOutputPath(string dir, string baseName, string ext)
    {
        Directory.CreateDirectory(dir);
        var p = Path.Combine(dir, baseName + ext);
        for (var i = 2; File.Exists(p); i++) p = Path.Combine(dir, $"{baseName} ({i}){ext}");
        return p;
    }
}
