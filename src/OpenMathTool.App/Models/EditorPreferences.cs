namespace OpenMathTool.App.Models;

public sealed class StyleDefinition
{
    public required string Name { get; init; }
    public string FontFamily { get; set; } = "Cambria Math";
    public bool IsBold { get; set; }
    public bool IsItalic { get; set; }
}

public sealed class EditorPreferences
{
    public List<StyleDefinition> StyleDefinitions { get; } =
    [
        new() { Name = "Primary / Text", FontFamily = "Segoe UI", IsBold = false, IsItalic = false },
        new() { Name = "Function", FontFamily = "Cambria Math", IsBold = false, IsItalic = false },
        new() { Name = "Variable", FontFamily = "Cambria Math", IsBold = false, IsItalic = true },
        new() { Name = "L.C. Greek", FontFamily = "Cambria Math", IsBold = false, IsItalic = true },
        new() { Name = "U.C. Greek", FontFamily = "Cambria Math", IsBold = false, IsItalic = false },
        new() { Name = "Symbol", FontFamily = "Cambria Math", IsBold = false, IsItalic = false },
        new() { Name = "Matrix-Vector", FontFamily = "Cambria Math", IsBold = true, IsItalic = false },
        new() { Name = "Number", FontFamily = "Cambria Math", IsBold = false, IsItalic = false },
        new() { Name = "User 1", FontFamily = "Kalpurush", IsBold = false, IsItalic = false },
        new() { Name = "User 2", FontFamily = "Nirmala UI", IsBold = false, IsItalic = false },
    ];

    public double FullSizePt { get; set; } = 12.0;
    public double SubscriptPercent { get; set; } = 58.0;
    public double SubSubscriptPercent { get; set; } = 42.0;
    public double SymbolPercent { get; set; } = 150.0;
    public double SubSymbolPercent { get; set; } = 100.0;
    public double User1Percent { get; set; } = 75.0;
    public double User2Percent { get; set; } = 125.0;

    public string CutCopyFormat { get; set; } = "OMML (Word Equation)";
    public bool ShowToolbarLabels { get; set; } = true;
    public bool ShowPlaceholders { get; set; } = true;
    public string DefaultWordFormat { get; set; } = "OMML";
}
