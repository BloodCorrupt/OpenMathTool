using System.Drawing;
using System.Windows.Forms;

namespace OpenMathTool.WordAddin;

/// <summary>
/// Quick MathType-style Symbol Picker dialog.
/// </summary>
public sealed class SymbolPickerForm : Form
{
    private static readonly (string Category, string[] Symbols)[] Categories =
    [
        ("Greek", ["α", "β", "γ", "δ", "ε", "ζ", "η", "θ", "λ", "μ", "ν", "ξ", "π", "ρ", "σ", "τ", "φ", "χ", "ψ", "ω", "Γ", "Δ", "Θ", "Λ", "Ξ", "Π", "Σ", "Φ", "Ψ", "Ω"]),
        ("Operators", ["±", "∓", "×", "÷", "·", "∘", "∗", "⊕", "⊗", "∑", "∏", "∫", "∬", "∮", "∂", "∇", "√", "∞"]),
        ("Relations", ["=", "≠", "≈", "≡", "≅", "∼", "<", ">", "≤", "≥", "≪", "≫", "∝", "⊥", "∥"]),
        ("Arrows", ["←", "→", "↑", "↓", "↔", "⇐", "⇒", "⇔", "↦", "⟶", "⟹", "⟺"]),
        ("Sets & Logic", ["∈", "∉", "⊂", "⊆", "⊃", "⊇", "∪", "∩", "∅", "∀", "∃", "∄", "¬", "∧", "∨", "∴", "∵", "ℝ", "ℂ", "ℕ", "ℤ", "ℚ"])
    ];

    public string? SelectedSymbol { get; private set; }

    public SymbolPickerForm()
    {
        Text = "Open Math Tool — Insert Symbol";
        ClientSize = new Size(430, 310);
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        StartPosition = FormStartPosition.CenterScreen;
        Font = new Font("Segoe UI", 9.5f);

        var tabs = new TabControl { Dock = DockStyle.Fill };
        foreach (var (category, symbols) in Categories)
        {
            var page = new TabPage(category);
            var panel = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true,
                Padding = new Padding(8)
            };

            foreach (string sym in symbols)
            {
                string captured = sym;
                var btn = new Button
                {
                    Text = sym,
                    Size = new Size(44, 40),
                    Font = new Font("Cambria Math", 14f),
                    Margin = new Padding(3)
                };
                btn.Click += (_, _) =>
                {
                    SelectedSymbol = captured;
                    DialogResult = DialogResult.OK;
                    Close();
                };
                panel.Controls.Add(btn);
            }

            page.Controls.Add(panel);
            tabs.TabPages.Add(page);
        }

        Controls.Add(tabs);
    }
}

/// <summary>
/// Dialog for configuring Chapters &amp; Sections equation numbering.
/// </summary>
public sealed class ChaptersSectionsForm : Form
{
    private readonly NumericUpDown _numChapter;
    private readonly NumericUpDown _numSection;
    private readonly NumericUpDown _numNext;
    private readonly CheckBox _chkChapter;
    private readonly CheckBox _chkSection;

    public ChaptersSectionsForm(EquationNumberingOptions options)
    {
        Text = "Chapters & Sections";
        ClientSize = new Size(340, 230);
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        StartPosition = FormStartPosition.CenterScreen;
        Font = new Font("Segoe UI", 9.5f);

        _chkChapter = new CheckBox { Text = "Include Chapter Number", Location = new Point(16, 18), AutoSize = true, Checked = options.IncludeChapter };
        _numChapter = new NumericUpDown { Location = new Point(220, 16), Width = 96, Minimum = 1, Maximum = 999, Value = options.ChapterNumber };

        _chkSection = new CheckBox { Text = "Include Section Number", Location = new Point(16, 54), AutoSize = true, Checked = options.IncludeSection };
        _numSection = new NumericUpDown { Location = new Point(220, 52), Width = 96, Minimum = 1, Maximum = 999, Value = options.SectionNumber };

        var lblNext = new Label { Text = "Next Equation Number:", Location = new Point(16, 94), AutoSize = true };
        _numNext = new NumericUpDown { Location = new Point(220, 90), Width = 96, Minimum = 1, Maximum = 9999, Value = options.NextEquationNumber };

        var btnOk = new Button { Text = "OK", Location = new Point(150, 180), Size = new Size(80, 30), DialogResult = DialogResult.OK };
        var btnCancel = new Button { Text = "Cancel", Location = new Point(238, 180), Size = new Size(80, 30), DialogResult = DialogResult.Cancel };

        btnOk.Click += (_, _) =>
        {
            options.IncludeChapter = _chkChapter.Checked;
            options.ChapterNumber = (int)_numChapter.Value;
            options.IncludeSection = _chkSection.Checked;
            options.SectionNumber = (int)_numSection.Value;
            options.NextEquationNumber = (int)_numNext.Value;
        };

        Controls.AddRange([_chkChapter, _numChapter, _chkSection, _numSection, lblNext, _numNext, btnOk, btnCancel]);
        AcceptButton = btnOk;
        CancelButton = btnCancel;
    }
}

/// <summary>
/// Dialog for configuring default Equation Preferences (font family &amp; size).
/// </summary>
public sealed class EquationPreferencesForm : Form
{
    private readonly ComboBox _cmbFont;
    private readonly NumericUpDown _numSize;

    public EquationPreferencesForm(EquationNumberingOptions options)
    {
        Text = "Equation Preferences";
        ClientSize = new Size(360, 170);
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        StartPosition = FormStartPosition.CenterScreen;
        Font = new Font("Segoe UI", 9.5f);

        var lblFont = new Label { Text = "Default Equation Font:", Location = new Point(16, 22), AutoSize = true };
        _cmbFont = new ComboBox { Location = new Point(170, 18), Width = 170, DropDownStyle = ComboBoxStyle.DropDown };
        foreach (var ff in FontFamily.Families)
            _cmbFont.Items.Add(ff.Name);
        _cmbFont.Text = options.DefaultFontFamily;

        var lblSize = new Label { Text = "Default Size (pt):", Location = new Point(16, 62), AutoSize = true };
        _numSize = new NumericUpDown
        {
            Location = new Point(170, 58),
            Width = 96,
            Minimum = 6,
            Maximum = 72,
            DecimalPlaces = 1,
            Value = (decimal)options.DefaultFontSizePt
        };

        var btnOk = new Button { Text = "OK", Location = new Point(170, 120), Size = new Size(80, 30), DialogResult = DialogResult.OK };
        var btnCancel = new Button { Text = "Cancel", Location = new Point(260, 120), Size = new Size(80, 30), DialogResult = DialogResult.Cancel };

        btnOk.Click += (_, _) =>
        {
            if (!string.IsNullOrWhiteSpace(_cmbFont.Text))
                options.DefaultFontFamily = _cmbFont.Text.Trim();
            options.DefaultFontSizePt = (double)_numSize.Value;
        };

        Controls.AddRange([lblFont, _cmbFont, lblSize, _numSize, btnOk, btnCancel]);
        AcceptButton = btnOk;
        CancelButton = btnCancel;
    }
}
