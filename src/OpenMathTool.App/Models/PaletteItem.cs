using System.Windows.Input;

namespace OpenMathTool.App.Models;

public sealed class PaletteItem
{
    public required string Glyph { get; init; }
    public required string Label { get; init; }
    public required string ActionId { get; init; }
    public string? Tooltip { get; init; }
    public string Keywords { get; init; } = string.Empty;
    public string Category { get; init; } = string.Empty;
    public ICommand? Command { get; set; }
}

public sealed class PaletteGroup
{
    public required string Title { get; init; }
    public required IReadOnlyList<PaletteItem> Items { get; init; }
}

public sealed class RibbonTabModel
{
    public required string Id { get; init; }
    public required string Label { get; init; }
    public required IReadOnlyList<PaletteGroup> Groups { get; init; }
}

public sealed class ExampleEquation
{
    public required string Name { get; init; }
    public required string Latex { get; init; }
    public bool HasBanglaText { get; init; }
}
