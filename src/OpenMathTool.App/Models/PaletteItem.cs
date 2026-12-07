using System.Windows.Input;

namespace OpenMathTool.App.Models;

public sealed class PaletteItem
{
    public required string Glyph { get; init; }
    public required string Label { get; init; }
    public required string ActionId { get; init; }
    public string? Tooltip { get; init; }
    public ICommand? Command { get; set; }
}

public sealed class PaletteGroup
{
    public required string Title { get; init; }
    public required IReadOnlyList<PaletteItem> Items { get; init; }
}
