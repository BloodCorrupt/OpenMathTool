using System.Collections.ObjectModel;
using System.IO;
using Avalonia.Media.Imaging;
using OpenMathTool.App.Models;
using OpenMathTool.App.Services;

namespace OpenMathTool.App.ViewModels;

public sealed partial class MainWindowViewModel
{
    private RibbonTabModel? _activeStudioTab;
    private string _searchQuery = string.Empty;
    private bool _isPreviewPanelVisible = true;
    private bool _isDisplayPreview;
    private bool _showBaselineGuides;
    private double _previewFontSizePt = 12.0;
    private Bitmap? _wordPreviewImage;
    private double _wordPreviewDisplayWidth;
    private double _wordPreviewDisplayHeight;
    private string _wordDimensionsLabel = "0 × 0 pt · 12 pt type";

    public ObservableCollection<RibbonTabModel> StudioTabs { get; } = [];
    public ObservableCollection<ExampleEquation> Examples { get; } = [];
    public ObservableCollection<PaletteItem> SearchResults { get; } = [];

    public RibbonTabModel? ActiveStudioTab
    {
        get => _activeStudioTab;
        set => SetProperty(ref _activeStudioTab, value);
    }

    public string SearchQuery
    {
        get => _searchQuery;
        set
        {
            if (SetProperty(ref _searchQuery, value))
            {
                RefreshSearchResults();
                OnPropertyChanged(nameof(IsSearchActive));
                OnPropertyChanged(nameof(SearchMatchHeader));
            }
        }
    }

    public bool IsSearchActive => !string.IsNullOrWhiteSpace(SearchQuery);
    public string SearchMatchHeader => $"{SearchResults.Count} {(SearchResults.Count == 1 ? "MATCH" : "MATCHES")}";

    public bool IsPreviewPanelVisible
    {
        get => _isPreviewPanelVisible;
        set => SetProperty(ref _isPreviewPanelVisible, value);
    }

    public bool IsDisplayPreview
    {
        get => _isDisplayPreview;
        set
        {
            if (SetProperty(ref _isDisplayPreview, value))
            {
                OnPropertyChanged(nameof(IsInlinePreview));
            }
        }
    }

    public bool IsInlinePreview => !IsDisplayPreview;

    public bool ShowBaselineGuides
    {
        get => _showBaselineGuides;
        set => SetProperty(ref _showBaselineGuides, value);
    }

    public double PreviewFontSizePt
    {
        get => _previewFontSizePt;
        set
        {
            if (SetProperty(ref _previewFontSizePt, value))
            {
                OnPropertyChanged(nameof(HeaderSizeLabel));
                OnPropertyChanged(nameof(WordPageFontLabel));
                UpdateWordPreview();
            }
        }
    }

    public Bitmap? WordPreviewImage
    {
        get => _wordPreviewImage;
        set => SetProperty(ref _wordPreviewImage, value);
    }

    public double WordPreviewDisplayWidth
    {
        get => _wordPreviewDisplayWidth;
        set => SetProperty(ref _wordPreviewDisplayWidth, value);
    }

    public double WordPreviewDisplayHeight
    {
        get => _wordPreviewDisplayHeight;
        set => SetProperty(ref _wordPreviewDisplayHeight, value);
    }

    public string WordDimensionsLabel
    {
        get => _wordDimensionsLabel;
        set => SetProperty(ref _wordDimensionsLabel, value);
    }

    public string ActiveFontDisplayName => string.IsNullOrWhiteSpace(CurrentFontFamily) ? "Times New Roman" : CurrentFontFamily;
    public string HeaderSizeLabel => $"{PreviewFontSizePt:0} pt · Word";
    public string WordPageFontLabel => $"{ActiveFontDisplayName} · {PreviewFontSizePt:0} pt";
    public string ZoomPercentLabel => $"{Math.Round(CanvasFontSize / 20.0 * 100)}%";
    public string DocumentTitleText => string.IsNullOrWhiteSpace(CurrentFilePath)
        ? "Untitled equation"
        : Path.GetFileName(CurrentFilePath);
    public string PrimaryActionLabel => IsIpcEditMode ? "Save & Return to Word" : "Copy for Word";

    private void InitializeStudio()
    {
        BuildStudioTabs();
        BuildExamples();
        ActiveStudioTab = StudioTabs.FirstOrDefault();
    }

    public void SelectStudioTab(string tabId)
    {
        var tab = StudioTabs.FirstOrDefault(t => string.Equals(t.Id, tabId, StringComparison.OrdinalIgnoreCase));
        if (tab is not null)
            ActiveStudioTab = tab;
    }

    public void LoadExample(ExampleEquation example)
    {
        PushUndoSnapshot();
        var loaded = _engine.FromLatex(example.Latex);
        RootNode = loaded;
        ActiveRow = loaded;
        CursorIndex = loaded.Children.Count;
        SelectionAnchor = null;
        NotifyCanvasEdited();
        CanvasRefreshRequested?.Invoke(this, EventArgs.Empty);
        StatusMessage = $"Loaded example: {example.Name}";
    }

    public void UpdateWordPreview()
    {
        try
        {
            var rendered = EquationBitmapRenderer.Render(
                ToCorePreviewNode(),
                PreviewFontSizePt);
            using var ms = new MemoryStream(rendered.PngBytes);
            var old = _wordPreviewImage;
            WordPreviewImage = new Bitmap(ms);
            old?.Dispose();
            WordPreviewDisplayWidth = rendered.WidthPt * (96.0 / 72.0);
            WordPreviewDisplayHeight = rendered.HeightPt * (96.0 / 72.0);
            WordDimensionsLabel = $"{rendered.WidthPt:0.00} × {rendered.HeightPt:0.00} pt · {PreviewFontSizePt:0} pt type";
        }
        catch
        {
            WordDimensionsLabel = $"{PreviewFontSizePt:0} pt type";
        }

        OnPropertyChanged(nameof(ActiveFontDisplayName));
        OnPropertyChanged(nameof(WordPageFontLabel));
        OnPropertyChanged(nameof(DocumentTitleText));
    }

    private OpenMathTool.Core.Ast.MathNode ToCorePreviewNode()
    {
        var omml = _engine.ToOmml(RootNode);
        return OpenMathTool.Core.Converters.OmmlConverter.FromOmml(omml);
    }

    private void RefreshSearchResults()
    {
        SearchResults.Clear();
        var q = SearchQuery.Trim();
        if (string.IsNullOrEmpty(q))
            return;

        foreach (var tab in StudioTabs)
        {
            foreach (var group in tab.Groups)
            {
                foreach (var it in group.Items)
                {
                    if (it.Label.Contains(q, StringComparison.OrdinalIgnoreCase) ||
                        it.Keywords.Contains(q, StringComparison.OrdinalIgnoreCase) ||
                        it.Glyph.Contains(q, StringComparison.OrdinalIgnoreCase))
                    {
                        SearchResults.Add(it);
                        if (SearchResults.Count >= 18)
                            return;
                    }
                }
            }
        }
    }

    private PaletteItem StudioItem(string glyph, string label, string actionId, string category, string keywords = "")
        => new()
        {
            Glyph = glyph,
            Label = label,
            ActionId = actionId,
            Tooltip = $"{label} ({category})",
            Category = category,
            Keywords = keywords,
            Command = InsertActionCommand
        };

    private void BuildStudioTabs()
    {
        StudioTabs.Clear();

        // 1. Home
        StudioTabs.Add(new RibbonTabModel
        {
            Id = "home",
            Label = "Home",
            Groups =
            [
                new PaletteGroup
                {
                    Title = "FRACTIONS",
                    Items =
                    [
                        StudioItem("a/b", "Fraction", "frac", "Home", "fraction over divide stacked"),
                        StudioItem("A/B", "Display fraction", "frac", "Home", "fraction display large"),
                        StudioItem("a⁄b", "Slash fraction", "sym:/", "Home", "slash fraction inline"),
                    ]
                },
                new PaletteGroup
                {
                    Title = "SCRIPTS",
                    Items =
                    [
                        StudioItem("x²", "Superscript", "sup", "Home", "superscript power exponent"),
                        StudioItem("x₁", "Subscript", "sub", "Home", "subscript index"),
                        StudioItem("x₁²", "Sub & Superscript", "subsup", "Home", "subscript superscript both"),
                    ]
                },
                new PaletteGroup
                {
                    Title = "ROOTS",
                    Items =
                    [
                        StudioItem("√x", "Square root", "sqrt", "Home", "root square radical"),
                        StudioItem("ⁿ√x", "Nth root", "nthroot", "Home", "root nth radical"),
                    ]
                },
                new PaletteGroup
                {
                    Title = "DELIMITERS",
                    Items =
                    [
                        StudioItem("(x)", "Parentheses", "parens", "Home", "parentheses brackets round"),
                        StudioItem("[x]", "Square brackets", "brackets", "Home", "brackets square"),
                        StudioItem("{x}", "Braces", "braces", "Home", "braces curly"),
                        StudioItem("|x|", "Absolute value", "abs", "Home", "absolute value bars"),
                        StudioItem("‖x‖", "Norm", "norm", "Home", "norm double bars"),
                        StudioItem("⟨x⟩", "Angle brackets", "angle", "Home", "angle brackets inner product"),
                    ]
                },
                new PaletteGroup
                {
                    Title = "CALCULUS",
                    Items =
                    [
                        StudioItem("∫ₐᵇ", "Definite integral", "int_lim", "Home", "integral definite calculus"),
                        StudioItem("∬", "Double integral", "iint", "Home", "integral double area"),
                        StudioItem("∑", "Summation", "sum", "Home", "sum summation series"),
                        StudioItem("∏", "Product", "prod", "Home", "product series"),
                    ]
                },
                new PaletteGroup
                {
                    Title = "MATRICES",
                    Items =
                    [
                        StudioItem("[::]", "2×2 matrix", "mat2x2", "Home", "matrix two by two"),
                        StudioItem("[3×3]", "3×3 matrix", "mat3x3", "Home", "matrix three by three"),
                    ]
                },
                new PaletteGroup
                {
                    Title = "ACCENTS",
                    Items =
                    [
                        StudioItem("x̂", "Hat", "hat", "Home", "hat circumflex accent"),
                        StudioItem("x̄", "Bar", "bar", "Home", "bar overline accent"),
                        StudioItem("x⃗", "Vector", "vec", "Home", "vector arrow accent"),
                    ]
                }
            ]
        });

        // 2. Algebra
        StudioTabs.Add(new RibbonTabModel
        {
            Id = "algebra",
            Label = "Algebra",
            Groups =
            [
                new PaletteGroup
                {
                    Title = "FRACTIONS",
                    Items =
                    [
                        StudioItem("a/b", "Fraction", "frac", "Algebra", "fraction divide"),
                        StudioItem("x²", "Power", "sup", "Algebra", "exponent power"),
                        StudioItem("x₁", "Subscript", "sub", "Algebra", "index subscript"),
                        StudioItem("√x", "Square root", "sqrt", "Algebra", "square root"),
                        StudioItem("ⁿ√x", "Nth root", "nthroot", "Algebra", "nth root"),
                    ]
                },
                new PaletteGroup
                {
                    Title = "FUNCTIONS",
                    Items =
                    [
                        StudioItem("sin", "Sine", "sym:sin", "Algebra", "sine trig"),
                        StudioItem("cos", "Cosine", "sym:cos", "Algebra", "cosine trig"),
                        StudioItem("tan", "Tangent", "sym:tan", "Algebra", "tangent trig"),
                        StudioItem("log", "Logarithm", "sym:log", "Algebra", "logarithm"),
                        StudioItem("ln", "Natural log", "sym:ln", "Algebra", "natural log"),
                        StudioItem("lim", "Limit", "sym:lim", "Algebra", "limit"),
                    ]
                },
                new PaletteGroup
                {
                    Title = "RELATIONS",
                    Items =
                    [
                        StudioItem("=", "Equals", "sym:=", "Algebra", "equals"),
                        StudioItem("≠", "Not equal", "sym:≠", "Algebra", "not equal"),
                        StudioItem("≤", "Less or equal", "sym:≤", "Algebra", "less equal"),
                        StudioItem("≥", "Greater or equal", "sym:≥", "Algebra", "greater equal"),
                        StudioItem("≈", "Approximately", "sym:≈", "Algebra", "approx"),
                        StudioItem("±", "Plus-minus", "sym:±", "Algebra", "plus minus"),
                    ]
                }
            ]
        });

        // 3. Calculus
        StudioTabs.Add(new RibbonTabModel
        {
            Id = "calculus",
            Label = "Calculus",
            Groups =
            [
                new PaletteGroup
                {
                    Title = "INTEGRALS",
                    Items =
                    [
                        StudioItem("∫", "Integral", "int", "Calculus", "integral indefinite"),
                        StudioItem("∫ₐᵇ", "Definite integral", "int_lim", "Calculus", "integral definite"),
                        StudioItem("∬", "Double integral", "iint", "Calculus", "double integral"),
                        StudioItem("∮", "Contour integral", "oint", "Calculus", "contour integral"),
                    ]
                },
                new PaletteGroup
                {
                    Title = "SUMS & PRODUCTS",
                    Items =
                    [
                        StudioItem("∑", "Summation", "sum", "Calculus", "summation sigma"),
                        StudioItem("∏", "Product", "prod", "Calculus", "product pi"),
                    ]
                },
                new PaletteGroup
                {
                    Title = "DIFFERENTIALS",
                    Items =
                    [
                        StudioItem("∂", "Partial", "sym:∂", "Calculus", "partial derivative"),
                        StudioItem("∇", "Nabla / Del", "sym:∇", "Calculus", "nabla gradient"),
                        StudioItem("∞", "Infinity", "sym:∞", "Calculus", "infinity"),
                        StudioItem("→", "Approaches", "sym:→", "Calculus", "arrow approaches limit"),
                    ]
                }
            ]
        });

        // 4. Matrices
        StudioTabs.Add(new RibbonTabModel
        {
            Id = "matrices",
            Label = "Matrices",
            Groups =
            [
                new PaletteGroup
                {
                    Title = "MATRICES",
                    Items =
                    [
                        StudioItem("[2×2]", "2×2 matrix", "mat2x2", "Matrices", "matrix 2x2"),
                        StudioItem("[3×3]", "3×3 matrix", "mat3x3", "Matrices", "matrix 3x3"),
                        StudioItem("[2×1]", "2×1 vector", "mat2x1", "Matrices", "column vector"),
                        StudioItem("[1×2]", "1×2 row", "mat1x2", "Matrices", "row vector"),
                    ]
                },
                new PaletteGroup
                {
                    Title = "DELIMITERS",
                    Items =
                    [
                        StudioItem("(x)", "Parentheses", "parens", "Matrices", "parens"),
                        StudioItem("[x]", "Brackets", "brackets", "Matrices", "brackets"),
                        StudioItem("{x}", "Braces", "braces", "Matrices", "braces"),
                        StudioItem("|x|", "Determinant bars", "abs", "Matrices", "determinant"),
                        StudioItem("‖x‖", "Norm bars", "norm", "Matrices", "norm"),
                    ]
                }
            ]
        });

        // 5. Symbols
        StudioTabs.Add(new RibbonTabModel
        {
            Id = "symbols",
            Label = "Symbols",
            Groups =
            [
                new PaletteGroup
                {
                    Title = "OPERATORS",
                    Items =
                    [
                        StudioItem("±", "Plus-minus", "sym:±", "Symbols", "plus minus"),
                        StudioItem("∓", "Minus-plus", "sym:∓", "Symbols", "minus plus"),
                        StudioItem("×", "Multiply", "sym:×", "Symbols", "times multiply"),
                        StudioItem("÷", "Divide", "sym:÷", "Symbols", "divide"),
                        StudioItem("·", "Dot", "sym:·", "Symbols", "dot multiply"),
                        StudioItem("∘", "Compose", "sym:∘", "Symbols", "composition"),
                        StudioItem("⊗", "Tensor", "sym:⊗", "Symbols", "tensor product"),
                        StudioItem("⊕", "Direct sum", "sym:⊕", "Symbols", "direct sum"),
                    ]
                },
                new PaletteGroup
                {
                    Title = "RELATIONS & SETS",
                    Items =
                    [
                        StudioItem("≠", "Not equal", "sym:≠", "Symbols", "not equal"),
                        StudioItem("≈", "Approx", "sym:≈", "Symbols", "approx"),
                        StudioItem("≡", "Identical", "sym:≡", "Symbols", "congruent"),
                        StudioItem("≤", "Less or equal", "sym:≤", "Symbols", "less equal"),
                        StudioItem("≥", "Greater or equal", "sym:≥", "Symbols", "greater equal"),
                        StudioItem("∈", "Element of", "sym:∈", "Symbols", "element in"),
                        StudioItem("∉", "Not in", "sym:∉", "Symbols", "not element"),
                        StudioItem("⊂", "Subset", "sym:⊂", "Symbols", "subset"),
                        StudioItem("∪", "Union", "sym:∪", "Symbols", "union"),
                        StudioItem("∩", "Intersection", "sym:∩", "Symbols", "intersection"),
                    ]
                },
                new PaletteGroup
                {
                    Title = "ARROWS & LOGIC",
                    Items =
                    [
                        StudioItem("→", "Right arrow", "sym:→", "Symbols", "right arrow"),
                        StudioItem("←", "Left arrow", "sym:←", "Symbols", "left arrow"),
                        StudioItem("⇒", "Implies", "sym:⇒", "Symbols", "implies"),
                        StudioItem("⇔", "Iff", "sym:⇔", "Symbols", "iff"),
                        StudioItem("∀", "For all", "sym:∀", "Symbols", "forall"),
                        StudioItem("∃", "Exists", "sym:∃", "Symbols", "exists"),
                    ]
                }
            ]
        });

        // 6. Greek
        StudioTabs.Add(new RibbonTabModel
        {
            Id = "greek",
            Label = "Greek",
            Groups =
            [
                new PaletteGroup
                {
                    Title = "LOWERCASE GREEK",
                    Items =
                    [
                        StudioItem("α", "Alpha", "sym:α", "Greek", "alpha"),
                        StudioItem("β", "Beta", "sym:β", "Greek", "beta"),
                        StudioItem("γ", "Gamma", "sym:γ", "Greek", "gamma"),
                        StudioItem("δ", "Delta", "sym:δ", "Greek", "delta"),
                        StudioItem("ε", "Epsilon", "sym:ε", "Greek", "epsilon"),
                        StudioItem("θ", "Theta", "sym:θ", "Greek", "theta"),
                        StudioItem("λ", "Lambda", "sym:λ", "Greek", "lambda"),
                        StudioItem("μ", "Mu", "sym:μ", "Greek", "mu"),
                        StudioItem("π", "Pi", "sym:π", "Greek", "pi"),
                        StudioItem("ρ", "Rho", "sym:ρ", "Greek", "rho"),
                        StudioItem("σ", "Sigma", "sym:σ", "Greek", "sigma"),
                        StudioItem("φ", "Phi", "sym:φ", "Greek", "phi"),
                        StudioItem("ω", "Omega", "sym:ω", "Greek", "omega"),
                    ]
                },
                new PaletteGroup
                {
                    Title = "UPPERCASE GREEK",
                    Items =
                    [
                        StudioItem("Γ", "Gamma", "sym:Γ", "Greek", "Gamma"),
                        StudioItem("Δ", "Delta", "sym:Δ", "Greek", "Delta"),
                        StudioItem("Θ", "Theta", "sym:Θ", "Greek", "Theta"),
                        StudioItem("Λ", "Lambda", "sym:Λ", "Greek", "Lambda"),
                        StudioItem("Σ", "Sigma", "sym:Σ", "Greek", "Sigma"),
                        StudioItem("Φ", "Phi", "sym:Φ", "Greek", "Phi"),
                        StudioItem("Ψ", "Psi", "sym:Ψ", "Greek", "Psi"),
                        StudioItem("Ω", "Omega", "sym:Ω", "Greek", "Omega"),
                    ]
                }
            ]
        });

        // 7. Accents
        StudioTabs.Add(new RibbonTabModel
        {
            Id = "accents",
            Label = "Accents",
            Groups =
            [
                new PaletteGroup
                {
                    Title = "ACCENTS",
                    Items =
                    [
                        StudioItem("x̂", "Hat", "hat", "Accents", "hat circumflex"),
                        StudioItem("x̄", "Bar / Overline", "bar", "Accents", "bar overline"),
                        StudioItem("x⃗", "Vector", "vec", "Accents", "vector arrow"),
                        StudioItem("x̃", "Tilde", "tilde", "Accents", "tilde"),
                        StudioItem("ẋ", "Dot", "dot", "Accents", "dot"),
                        StudioItem("ẍ", "Double dot", "ddot", "Accents", "double dot"),
                        StudioItem("x̲", "Underline", "underline", "Accents", "underline"),
                    ]
                }
            ]
        });
    }

    private void BuildExamples()
    {
        Examples.Clear();
        Examples.Add(new ExampleEquation { Name = "Quadratic formula", Latex = @"x=\frac{-b\pm\sqrt{b^2-4ac}}{2a}" });
        Examples.Add(new ExampleEquation { Name = "Bangla formula skeleton", Latex = @"\text{দ্বিঘাত সূত্র: }x=\frac{-b\pm\sqrt{b^2-4ac}}{2a}", HasBanglaText = true });
        Examples.Add(new ExampleEquation { Name = "Gaussian integral", Latex = @"\int_{-\infty}^{\infty} e^{-x^2}\,dx=\sqrt{\pi}" });
        Examples.Add(new ExampleEquation { Name = "Euler's identity", Latex = @"e^{i\pi}+1=0" });
        Examples.Add(new ExampleEquation { Name = "Matrix determinant", Latex = @"\det\begin{pmatrix}a&b\\c&d\end{pmatrix}=ad-bc" });
        Examples.Add(new ExampleEquation { Name = "Pythagorean theorem", Latex = @"a^2+b^2=c^2" });
    }
}
