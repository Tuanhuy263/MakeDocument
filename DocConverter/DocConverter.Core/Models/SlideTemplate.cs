namespace DocConverter.Core.Models;

public enum SlideLayout { TopBar, SideBar, Minimal }

/// <summary>Colour/font theme used when generating slides. All colours are RRGGBB hex.</summary>
public sealed record SlideTemplate(
    string Id, string Name,
    string Background, string TitleColor, string BodyColor, string Accent,
    string TitleSlideBg, string TitleSlideText, string TitleSlideSub,
    string TableHeaderBg, string TableHeaderText, string Zebra,
    string Font, SlideLayout Layout)
{
    public static IReadOnlyList<SlideTemplate> All { get; } = new[]
    {
        new SlideTemplate("corporate", "Corporate Blue", "FFFFFF", "1F2A44", "2D3436", "2E86DE",
            "1F2A44", "FFFFFF", "C8D3E6", "1F2A44", "FFFFFF", "F5F7FA", "Calibri", SlideLayout.TopBar),
        new SlideTemplate("dark", "Modern Dark", "111827", "F9FAFB", "D1D5DB", "22D3EE",
            "0B1220", "FFFFFF", "9CA3AF", "22D3EE", "0B1220", "1F2937", "Segoe UI", SlideLayout.SideBar),
        new SlideTemplate("minimal", "Minimal", "FFFFFF", "111111", "374151", "111111",
            "FFFFFF", "111111", "6B7280", "111111", "FFFFFF", "F3F4F6", "Arial", SlideLayout.Minimal),
        new SlideTemplate("emerald", "Emerald", "FFFFFF", "064E3B", "1F2937", "10B981",
            "064E3B", "FFFFFF", "A7F3D0", "065F46", "FFFFFF", "ECFDF5", "Calibri", SlideLayout.SideBar),
        new SlideTemplate("sunset", "Sunset", "FFF7ED", "7C2D12", "3B2A20", "F97316",
            "7C2D12", "FFFFFF", "FED7AA", "9A3412", "FFFFFF", "FFEDD5", "Georgia", SlideLayout.TopBar),
    };

    public static SlideTemplate Get(string? id) =>
        All.FirstOrDefault(t => t.Id.Equals(id, StringComparison.OrdinalIgnoreCase)) ?? All[0];
}
