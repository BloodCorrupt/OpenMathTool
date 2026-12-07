using Avalonia;
using Avalonia.Controls;
using Avalonia.Layout;
using Avalonia.Media;
using OpenMathTool.App.Models;

namespace OpenMathTool.App.Views;

public sealed class FontPickerDialog : Window
{
    public string? SelectedFont { get; private set; }
    public bool IsBold { get; private set; }
    public bool IsItalic { get; private set; }

    public FontPickerDialog(string? initialFont = null, bool initialBold = false, bool initialItalic = false)
    {
        Title = "Other Font";
        Width = 460;
        Height = 440;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;

        var fonts = FontManager.Current.SystemFonts
            .Select(f => f.Name)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .OrderBy(n => n, StringComparer.OrdinalIgnoreCase)
            .ToList();

        var searchBox = new TextBox { Watermark = "Search fonts (e.g. Kalpurush, Nikosh, Cambria)..." };
        var listBox = new ListBox { ItemsSource = fonts, Height = 210 };
        if (!string.IsNullOrWhiteSpace(initialFont))
            listBox.SelectedItem = fonts.FirstOrDefault(f => string.Equals(f, initialFont, StringComparison.OrdinalIgnoreCase));
        listBox.SelectedItem ??= fonts.FirstOrDefault();

        var boldCheck = new CheckBox { Content = "Bold", IsChecked = initialBold };
        var italicCheck = new CheckBox { Content = "Italic", IsChecked = initialItalic };
        var previewText = new TextBlock
        {
            Text = "Preview: f(x) = বাংলা টেক্সট abc 123",
            FontSize = 20,
            HorizontalAlignment = HorizontalAlignment.Center,
            VerticalAlignment = VerticalAlignment.Center
        };

        void UpdatePreview()
        {
            var fname = listBox.SelectedItem as string ?? "Segoe UI";
            previewText.FontFamily = new FontFamily(fname);
            previewText.FontWeight = boldCheck.IsChecked == true ? FontWeight.Bold : FontWeight.Normal;
            previewText.FontStyle = italicCheck.IsChecked == true ? FontStyle.Italic : FontStyle.Normal;
        }

        searchBox.TextChanged += (_, _) =>
        {
            var q = searchBox.Text?.Trim() ?? string.Empty;
            listBox.ItemsSource = string.IsNullOrEmpty(q)
                ? fonts
                : fonts.Where(f => f.Contains(q, StringComparison.OrdinalIgnoreCase)).ToList();
        };
        listBox.SelectionChanged += (_, _) => UpdatePreview();
        boldCheck.IsCheckedChanged += (_, _) => UpdatePreview();
        italicCheck.IsCheckedChanged += (_, _) => UpdatePreview();
        UpdatePreview();

        var okBtn = new Button { Content = "Apply Font", IsDefault = true };
        var cancelBtn = new Button { Content = "Cancel", IsCancel = true };
        okBtn.Click += (_, _) =>
        {
            SelectedFont = listBox.SelectedItem as string;
            IsBold = boldCheck.IsChecked == true;
            IsItalic = italicCheck.IsChecked == true;
            Close(true);
        };
        cancelBtn.Click += (_, _) => Close(false);

        Content = new StackPanel
        {
            Margin = new Thickness(14),
            Spacing = 10,
            Children =
            {
                searchBox,
                listBox,
                new StackPanel
                {
                    Orientation = Orientation.Horizontal,
                    Spacing = 16,
                    Children = { boldCheck, italicCheck }
                },
                new Border
                {
                    BorderThickness = new Thickness(1),
                    BorderBrush = Brushes.Gray,
                    CornerRadius = new CornerRadius(4),
                    Height = 56,
                    Child = previewText
                },
                new StackPanel
                {
                    Orientation = Orientation.Horizontal,
                    HorizontalAlignment = HorizontalAlignment.Right,
                    Spacing = 8,
                    Children = { cancelBtn, okBtn }
                }
            }
        };
    }
}

public sealed class DefineStylesDialog : Window
{
    public DefineStylesDialog(EditorPreferences prefs)
    {
        Title = "Define Styles";
        Width = 540;
        Height = 460;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;

        var systemFonts = FontManager.Current.SystemFonts
            .Select(f => f.Name)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .OrderBy(n => n, StringComparer.OrdinalIgnoreCase)
            .ToList();

        var gridPanel = new StackPanel { Spacing = 6 };
        var bindings = new List<(StyleDefinition Def, ComboBox FontBox, CheckBox BoldBox, CheckBox ItalicBox)>();

        foreach (var def in prefs.StyleDefinitions)
        {
            var fontBox = new ComboBox
            {
                ItemsSource = systemFonts,
                SelectedItem = systemFonts.FirstOrDefault(f => string.Equals(f, def.FontFamily, StringComparison.OrdinalIgnoreCase)) ?? def.FontFamily,
                Width = 220
            };
            var boldBox = new CheckBox { Content = "Bold", IsChecked = def.IsBold };
            var italicBox = new CheckBox { Content = "Italic", IsChecked = def.IsItalic };
            bindings.Add((def, fontBox, boldBox, italicBox));

            var row = new Grid
            {
                ColumnDefinitions = new ColumnDefinitions("130,230,70,70"),
                Children =
                {
                    new TextBlock { Text = def.Name, VerticalAlignment = VerticalAlignment.Center },
                }
            };
            Grid.SetColumn(fontBox, 1);
            Grid.SetColumn(boldBox, 2);
            Grid.SetColumn(italicBox, 3);
            row.Children.Add(fontBox);
            row.Children.Add(boldBox);
            row.Children.Add(italicBox);
            gridPanel.Children.Add(row);
        }

        var okBtn = new Button { Content = "OK", IsDefault = true };
        var cancelBtn = new Button { Content = "Cancel", IsCancel = true };
        okBtn.Click += (_, _) =>
        {
            foreach (var (def, fontBox, boldBox, italicBox) in bindings)
            {
                if (fontBox.SelectedItem is string fname)
                    def.FontFamily = fname;
                def.IsBold = boldBox.IsChecked == true;
                def.IsItalic = italicBox.IsChecked == true;
            }
            Close(true);
        };
        cancelBtn.Click += (_, _) => Close(false);

        Content = new DockPanel
        {
            Margin = new Thickness(14),
            LastChildFill = true,
            Children =
            {
                CreateFooter(cancelBtn, okBtn),
                new ScrollViewer { Content = gridPanel }
            }
        };
    }

    private static Control CreateFooter(Button cancelBtn, Button okBtn)
    {
        var panel = new StackPanel
        {
            Orientation = Orientation.Horizontal,
            HorizontalAlignment = HorizontalAlignment.Right,
            Spacing = 8,
            Margin = new Thickness(0, 12, 0, 0),
            Children = { cancelBtn, okBtn }
        };
        DockPanel.SetDock(panel, Dock.Bottom);
        return panel;
    }
}

public sealed class DefineSizesDialog : Window
{
    public DefineSizesDialog(EditorPreferences prefs)
    {
        Title = "Define Sizes";
        Width = 360;
        Height = 360;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;

        var fullBox = new TextBox { Text = prefs.FullSizePt.ToString("0.##"), Width = 90 };
        var subBox = new TextBox { Text = prefs.SubscriptPercent.ToString("0.##"), Width = 90 };
        var sub2Box = new TextBox { Text = prefs.SubSubscriptPercent.ToString("0.##"), Width = 90 };
        var symBox = new TextBox { Text = prefs.SymbolPercent.ToString("0.##"), Width = 90 };
        var subSymBox = new TextBox { Text = prefs.SubSymbolPercent.ToString("0.##"), Width = 90 };
        var u1Box = new TextBox { Text = prefs.User1Percent.ToString("0.##"), Width = 90 };
        var u2Box = new TextBox { Text = prefs.User2Percent.ToString("0.##"), Width = 90 };

        var rows = new StackPanel
        {
            Spacing = 8,
            Children =
            {
                MakeRow("Full (pt):", fullBox),
                MakeRow("Subscript (%):", subBox),
                MakeRow("Sub-Subscript (%):", sub2Box),
                MakeRow("Symbol (%):", symBox),
                MakeRow("Sub-Symbol (%):", subSymBox),
                MakeRow("User 1 (%):", u1Box),
                MakeRow("User 2 (%):", u2Box),
            }
        };

        var okBtn = new Button { Content = "OK", IsDefault = true };
        var cancelBtn = new Button { Content = "Cancel", IsCancel = true };
        okBtn.Click += (_, _) =>
        {
            if (double.TryParse(fullBox.Text, out var v)) prefs.FullSizePt = Math.Clamp(v, 4, 144);
            if (double.TryParse(subBox.Text, out v)) prefs.SubscriptPercent = Math.Clamp(v, 10, 200);
            if (double.TryParse(sub2Box.Text, out v)) prefs.SubSubscriptPercent = Math.Clamp(v, 10, 200);
            if (double.TryParse(symBox.Text, out v)) prefs.SymbolPercent = Math.Clamp(v, 10, 300);
            if (double.TryParse(subSymBox.Text, out v)) prefs.SubSymbolPercent = Math.Clamp(v, 10, 300);
            if (double.TryParse(u1Box.Text, out v)) prefs.User1Percent = Math.Clamp(v, 10, 300);
            if (double.TryParse(u2Box.Text, out v)) prefs.User2Percent = Math.Clamp(v, 10, 300);
            Close(true);
        };
        cancelBtn.Click += (_, _) => Close(false);

        var footer = new StackPanel
        {
            Orientation = Orientation.Horizontal,
            HorizontalAlignment = HorizontalAlignment.Right,
            Spacing = 8,
            Margin = new Thickness(0, 12, 0, 0),
            Children = { cancelBtn, okBtn }
        };
        DockPanel.SetDock(footer, Dock.Bottom);

        Content = new DockPanel
        {
            Margin = new Thickness(14),
            Children = { footer, rows }
        };
    }

    private static Control MakeRow(string label, Control input)
    {
        var grid = new Grid { ColumnDefinitions = new ColumnDefinitions("*,Auto") };
        grid.Children.Add(new TextBlock { Text = label, VerticalAlignment = VerticalAlignment.Center });
        Grid.SetColumn(input, 1);
        grid.Children.Add(input);
        return grid;
    }
}

public sealed class InsertSymbolDialog : Window
{
    public string? SelectedSymbol { get; private set; }

    public InsertSymbolDialog()
    {
        Title = "Insert Symbol";
        Width = 420;
        Height = 360;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;

        string[] symbols =
        [
            "α", "β", "γ", "δ", "ε", "ζ", "η", "θ", "ι", "κ", "λ", "μ",
            "ν", "ξ", "π", "ρ", "σ", "τ", "υ", "φ", "χ", "ψ", "ω", "ϑ",
            "Γ", "Δ", "Θ", "Λ", "Ξ", "Π", "Σ", "Φ", "Ψ", "Ω", "±", "∓",
            "×", "÷", "·", "∗", "∘", "⊕", "⊗", "≤", "≥", "≠", "≈", "≡",
            "∝", "≪", "≫", "→", "←", "↔", "⇒", "⇐", "⇔", "↦", "∈", "∉",
            "⊂", "⊆", "∪", "∩", "∅", "∀", "∃", "¬", "∧", "∨", "∞", "∂",
            "∇", "∫", "∬", "∮", "∑", "∏", "√", "∠", "⊥", "∥", "∴", "∵"
        ];

        var wrap = new WrapPanel { ItemWidth = 42, ItemHeight = 38 };
        foreach (var sym in symbols)
        {
            var btn = new Button
            {
                Content = sym,
                FontFamily = new FontFamily("Cambria Math, Segoe UI Symbol"),
                FontSize = 18,
                Margin = new Thickness(2),
                HorizontalContentAlignment = HorizontalAlignment.Center,
                VerticalContentAlignment = VerticalAlignment.Center
            };
            btn.Click += (_, _) =>
            {
                SelectedSymbol = sym;
                Close(true);
            };
            wrap.Children.Add(btn);
        }

        var customBox = new TextBox { Watermark = "Or type/paste any Unicode symbol or Bangla char...", Width = 280 };
        var insertBtn = new Button { Content = "Insert", IsDefault = true };
        insertBtn.Click += (_, _) =>
        {
            if (!string.IsNullOrEmpty(customBox.Text))
            {
                SelectedSymbol = customBox.Text;
                Close(true);
            }
        };

        var bottomBar = new StackPanel
        {
            Orientation = Orientation.Horizontal,
            Spacing = 8,
            Margin = new Thickness(0, 10, 0, 0),
            Children = { customBox, insertBtn }
        };
        DockPanel.SetDock(bottomBar, Dock.Bottom);

        Content = new DockPanel
        {
            Margin = new Thickness(12),
            Children =
            {
                bottomBar,
                new ScrollViewer { Content = wrap }
            }
        };
    }
}

public sealed class PreferencesDialog : Window
{
    public PreferencesDialog(EditorPreferences prefs, string section)
    {
        Title = section;
        Width = 420;
        Height = 280;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;

        var formatBox = new ComboBox
        {
            ItemsSource = new[] { "OMML (Word Equation)", "MathML 3.0", "LaTeX", "SVG (Embedded MTEF)" },
            SelectedItem = prefs.CutCopyFormat,
            Width = 220
        };
        var placeholdersCheck = new CheckBox { Content = "Show empty slot placeholders", IsChecked = prefs.ShowPlaceholders };
        var labelsCheck = new CheckBox { Content = "Show ribbon button labels", IsChecked = prefs.ShowToolbarLabels };

        var okBtn = new Button { Content = "OK", IsDefault = true };
        var cancelBtn = new Button { Content = "Cancel", IsCancel = true };
        okBtn.Click += (_, _) =>
        {
            if (formatBox.SelectedItem is string f) prefs.CutCopyFormat = f;
            prefs.ShowPlaceholders = placeholdersCheck.IsChecked == true;
            prefs.ShowToolbarLabels = labelsCheck.IsChecked == true;
            Close(true);
        };
        cancelBtn.Click += (_, _) => Close(false);

        Content = new StackPanel
        {
            Margin = new Thickness(14),
            Spacing = 12,
            Children =
            {
                new TextBlock { Text = section, FontWeight = FontWeight.Bold, FontSize = 14 },
                new StackPanel
                {
                    Orientation = Orientation.Horizontal,
                    Spacing = 8,
                    Children =
                    {
                        new TextBlock { Text = "Clipboard Format:", VerticalAlignment = VerticalAlignment.Center },
                        formatBox
                    }
                },
                placeholdersCheck,
                labelsCheck,
                new StackPanel
                {
                    Orientation = Orientation.Horizontal,
                    HorizontalAlignment = HorizontalAlignment.Right,
                    Spacing = 8,
                    Margin = new Thickness(0, 16, 0, 0),
                    Children = { cancelBtn, okBtn }
                }
            }
        };
    }
}
