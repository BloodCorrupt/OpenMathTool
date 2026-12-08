using System.Collections.ObjectModel;
using Avalonia;
using Avalonia.Styling;
using OpenMathTool.App.Models;
using OpenMathTool.App.Services;

namespace OpenMathTool.App.ViewModels;

public sealed partial class MainWindowViewModel : ObservableObject
{
    private readonly IMathEngineService _engine;
    private readonly UndoRedoManager _undoRedo = new();
    private readonly CliOptions _cliOptions;

    private RowNode _rootNode;
    private RowNode _activeRow;
    private int _cursorIndex;
    private int? _selectionAnchor;
    private EditorStyleKind _currentStyle = EditorStyleKind.Math;
    private EditorSizeKind _currentSize = EditorSizeKind.Full;
    private string? _currentFontFamily;
    private double? _currentFontSizePt;
    private bool _isCodePaneVisible = true;
    private double _canvasFontSize = 30.0;
    private bool _isDarkTheme;
    private int _selectedRibbonTabIndex;
    private int _selectedSymbolSubTabIndex;
    private int _selectedStructureSubTabIndex;
    private int _selectedCodeTabIndex;
    private string _codeEditorText = string.Empty;
    private string _statusMessage = "Ready";
    private bool _suppressCodeSync;
    private string? _currentFilePath;

    public MainWindowViewModel(IMathEngineService engine, CliOptions cliOptions)
    {
        _engine = engine;
        _cliOptions = cliOptions;

        if (!string.IsNullOrWhiteSpace(cliOptions.EditFile) && File.Exists(cliOptions.EditFile))
        {
            _rootNode = _engine.LoadFile(cliOptions.EditFile);
            _currentFilePath = cliOptions.EditFile;
            _statusMessage = $"Editing {Path.GetFileName(cliOptions.EditFile)} ({cliOptions.Format.ToUpperInvariant()})";
        }
        else
        {
            _rootNode = new RowNode();
            _statusMessage = cliOptions.IsIpcEditMode
                ? "New Word Equation — click Save & Return to Word"
                : "Ready";
        }

        _activeRow = _rootNode;
        _cursorIndex = _rootNode.Children.Count;

        UndoCommand = new RelayCommand(Undo, () => _undoRedo.CanUndo);
        RedoCommand = new RelayCommand(Redo, () => _undoRedo.CanRedo);
        ClearCommand = new RelayCommand(ClearEquation);
        InsertSampleCommand = new RelayCommand(LoadSampleFormula);
        ToggleThemeCommand = new RelayCommand(ToggleTheme);
        ZoomInCommand = new RelayCommand(() => CanvasFontSize = Math.Min(64, CanvasFontSize + 4));
        ZoomOutCommand = new RelayCommand(() => CanvasFontSize = Math.Max(16, CanvasFontSize - 4));
        InsertActionCommand = new RelayCommand(p => { if (p is string id) ExecuteInsertAction(id); });
        ApplyCodeCommand = new RelayCommand(ApplyCodeFromPane);

        BuildQuickAccessPalette();
        BuildRibbonPalettes();
        InitializeStudio();
        SyncCodeFromAst();
        UpdateWordPreview();
    }

    public event EventHandler? CanvasRefreshRequested;
    public event EventHandler<string>? ClipboardCopyRequested;

    public CliOptions CliOptions => _cliOptions;
    public bool IsIpcEditMode => _cliOptions.IsIpcEditMode;
    public string IpcBannerText => $"Word Equation Edit Mode — Target: {_cliOptions.Format.ToUpperInvariant()}";

    public RowNode RootNode
    {
        get => _rootNode;
        set => SetProperty(ref _rootNode, value);
    }

    public RowNode ActiveRow
    {
        get => _activeRow;
        set => SetProperty(ref _activeRow, value);
    }

    public int CursorIndex
    {
        get => _cursorIndex;
        set => SetProperty(ref _cursorIndex, value);
    }

    public EditorPreferences Preferences { get; } = new();

    public int? SelectionAnchor
    {
        get => _selectionAnchor;
        set => SetProperty(ref _selectionAnchor, value);
    }

    public EditorStyleKind CurrentStyle
    {
        get => _currentStyle;
        set
        {
            if (SetProperty(ref _currentStyle, value))
                OnPropertyChanged(nameof(StyleStatusLabel));
        }
    }

    public EditorSizeKind CurrentSize
    {
        get => _currentSize;
        set => SetProperty(ref _currentSize, value);
    }

    public string? CurrentFontFamily
    {
        get => _currentFontFamily;
        set
        {
            if (SetProperty(ref _currentFontFamily, value))
                OnPropertyChanged(nameof(StyleStatusLabel));
        }
    }

    public double? CurrentFontSizePt
    {
        get => _currentFontSizePt;
        set => SetProperty(ref _currentFontSizePt, value);
    }

    public bool IsCodePaneVisible
    {
        get => _isCodePaneVisible;
        set => SetProperty(ref _isCodePaneVisible, value);
    }

    public string StyleStatusLabel => string.IsNullOrWhiteSpace(CurrentFontFamily)
        ? $"Style: {CurrentStyle}"
        : $"Style: {CurrentStyle} ({CurrentFontFamily})";

    public double CanvasFontSize
    {
        get => _canvasFontSize;
        set
        {
            if (SetProperty(ref _canvasFontSize, value))
                OnPropertyChanged(nameof(ZoomPercentLabel));
        }
    }

    public bool IsDarkTheme
    {
        get => _isDarkTheme;
        set
        {
            if (SetProperty(ref _isDarkTheme, value))
            {
                if (Application.Current is not null)
                    Application.Current.RequestedThemeVariant = value ? ThemeVariant.Dark : ThemeVariant.Light;
                OnPropertyChanged(nameof(ThemeButtonLabel));
            }
        }
    }

    public string ThemeButtonLabel => IsDarkTheme ? "☀ Light" : "🌙 Dark";

    public int SelectedRibbonTabIndex
    {
        get => _selectedRibbonTabIndex;
        set => SetProperty(ref _selectedRibbonTabIndex, value);
    }

    public int SelectedSymbolSubTabIndex
    {
        get => _selectedSymbolSubTabIndex;
        set
        {
            if (SetProperty(ref _selectedSymbolSubTabIndex, value))
                RefreshActiveSymbolItems();
        }
    }

    public int SelectedStructureSubTabIndex
    {
        get => _selectedStructureSubTabIndex;
        set
        {
            if (SetProperty(ref _selectedStructureSubTabIndex, value))
                RefreshActiveStructureItems();
        }
    }

    public int SelectedCodeTabIndex
    {
        get => _selectedCodeTabIndex;
        set
        {
            if (SetProperty(ref _selectedCodeTabIndex, value))
                SyncCodeFromAst();
        }
    }

    public string CodeEditorText
    {
        get => _codeEditorText;
        set => SetProperty(ref _codeEditorText, value);
    }

    public string StatusMessage
    {
        get => _statusMessage;
        set => SetProperty(ref _statusMessage, value);
    }

    public string? CurrentFilePath
    {
        get => _currentFilePath;
        set => SetProperty(ref _currentFilePath, value);
    }

    public ObservableCollection<PaletteItem> QuickAccessItems { get; } = [];
    public ObservableCollection<PaletteItem> CommonItems { get; } = [];
    public ObservableCollection<PaletteItem> ActiveSymbolItems { get; } = [];
    public ObservableCollection<PaletteItem> ActiveStructureItems { get; } = [];
    public ObservableCollection<PaletteItem> StyleItems { get; } = [];

    public RelayCommand UndoCommand { get; }
    public RelayCommand RedoCommand { get; }
    public RelayCommand ClearCommand { get; }
    public RelayCommand InsertSampleCommand { get; }
    public RelayCommand ToggleThemeCommand { get; }
    public RelayCommand ZoomInCommand { get; }
    public RelayCommand ZoomOutCommand { get; }
    public RelayCommand InsertActionCommand { get; }
    public RelayCommand ApplyCodeCommand { get; }

    public void NotifyCanvasEdited()
    {
        SyncCodeFromAst();
        UpdateWordPreview();
        UndoCommand.RaiseCanExecuteChanged();
        RedoCommand.RaiseCanExecuteChanged();
    }

    public void PushUndoSnapshot()
    {
        _undoRedo.PushSnapshot(RootNode, ActiveRow, CursorIndex);
        UndoCommand.RaiseCanExecuteChanged();
        RedoCommand.RaiseCanExecuteChanged();
    }

    public void Undo()
    {
        var snap = _undoRedo.Undo(RootNode, ActiveRow, CursorIndex);
        if (snap is null) return;
        RestoreSnapshot(snap);
        StatusMessage = "Undo";
    }

    public void Redo()
    {
        var snap = _undoRedo.Redo(RootNode, ActiveRow, CursorIndex);
        if (snap is null) return;
        RestoreSnapshot(snap);
        StatusMessage = "Redo";
    }

    private void RestoreSnapshot(EditorSnapshot snap)
    {
        RootNode = snap.Root;
        ActiveRow = UndoRedoManager.ResolvePath(RootNode, snap.ActiveRowPath);
        CursorIndex = Math.Clamp(snap.CursorIndex, 0, ActiveRow.Children.Count);
        SyncCodeFromAst();
        UndoCommand.RaiseCanExecuteChanged();
        RedoCommand.RaiseCanExecuteChanged();
        CanvasRefreshRequested?.Invoke(this, EventArgs.Empty);
    }

    private void ClearEquation()
    {
        PushUndoSnapshot();
        RootNode = new RowNode();
        ActiveRow = RootNode;
        CursorIndex = 0;
        SyncCodeFromAst();
        CanvasRefreshRequested?.Invoke(this, EventArgs.Empty);
        StatusMessage = "Cleared canvas";
    }

    private void ToggleTheme() => IsDarkTheme = !IsDarkTheme;

    public void ApplyCodeFromPane()
    {
        if (_suppressCodeSync) return;
        PushUndoSnapshot();
        try
        {
            var parsed = SelectedCodeTabIndex switch
            {
                0 => _engine.FromLatex(CodeEditorText),
                1 => _engine.FromMathMl(CodeEditorText),
                2 => _engine.FromOmml(CodeEditorText),
                _ => _engine.FromLatex(CodeEditorText)
            };
            RootNode = parsed;
            ActiveRow = RootNode;
            CursorIndex = RootNode.Children.Count;
            CanvasRefreshRequested?.Invoke(this, EventArgs.Empty);
            StatusMessage = "Applied code to visual canvas";
        }
        catch (Exception ex)
        {
            StatusMessage = $"Parse error: {ex.Message}";
        }
    }

    private void SyncCodeFromAst()
    {
        _suppressCodeSync = true;
        try
        {
            CodeEditorText = SelectedCodeTabIndex switch
            {
                0 => _engine.ToLatex(RootNode),
                1 => _engine.ToMathMl(RootNode),
                2 => _engine.ToOmml(RootNode),
                _ => _engine.ToLatex(RootNode)
            };
        }
        finally
        {
            _suppressCodeSync = false;
        }
    }

    public string ExportAs(string format) => format.ToLowerInvariant() switch
    {
        "latex" or "tex" => _engine.ToLatex(RootNode),
        "mathml" or "mml" => _engine.ToMathMl(RootNode),
        "omml" => _engine.ToOmml(RootNode),
        "svg" => _engine.ToSvg(RootNode, IsDarkTheme),
        "mtef" => Convert.ToBase64String(_engine.ToMtef(RootNode)),
        _ => _engine.ToLatex(RootNode)
    };

    public void CopyFormat(string format)
    {
        var text = ExportAs(format);
        ClipboardCopyRequested?.Invoke(this, text);
        StatusMessage = $"Copied {format.ToUpperInvariant()} to clipboard";
    }

    public void LoadFromFile(string path)
    {
        PushUndoSnapshot();
        RootNode = _engine.LoadFile(path);
        ActiveRow = RootNode;
        CursorIndex = RootNode.Children.Count;
        CurrentFilePath = path;
        SyncCodeFromAst();
        CanvasRefreshRequested?.Invoke(this, EventArgs.Empty);
        StatusMessage = $"Opened {Path.GetFileName(path)}";
    }

    public void SaveToFile(string path, string? formatOverride = null)
    {
        _engine.SaveFile(path, RootNode, formatOverride);
        CurrentFilePath = path;
        StatusMessage = $"Saved {Path.GetFileName(path)}";
    }

    public void ApplyStyleToSelection(EditorStyleKind style, string? fontFamily = null, bool? isBold = null, bool? isItalic = null)
    {
        PushUndoSnapshot();
        CurrentStyle = style;
        if (fontFamily is not null)
            CurrentFontFamily = fontFamily;

        var range = GetSelectionRange();
        if (range is var (start, end))
        {
            if (style == EditorStyleKind.Text)
            {
                // Merge selected tokens into a single space-preserving Text token if all are tokens
                var slice = ActiveRow.Children.GetRange(start, end - start);
                if (slice.All(n => n is TokenNode))
                {
                    var combined = string.Concat(slice.Cast<TokenNode>().Select(t => t.Text));
                    ActiveRow.Children.RemoveRange(start, end - start);
                    ActiveRow.InsertAt(start, new TokenNode(
                        combined,
                        TokenKind.Text,
                        fontFamily ?? CurrentFontFamily,
                        EditorStyleKind.Text,
                        CurrentSize,
                        CurrentFontSizePt,
                        isBold,
                        isItalic));
                    SelectionAnchor = start;
                    CursorIndex = start + 1;
                }
                else
                {
                    foreach (var n in slice)
                    {
                        ApplyToSubtree(n, t =>
                        {
                            t.Kind = TokenKind.Text;
                            t.Style = EditorStyleKind.Text;
                            if (fontFamily is not null) t.FontFamily = fontFamily;
                            if (isBold is not null) t.IsBold = isBold;
                            if (isItalic is not null) t.IsItalic = isItalic;
                        });
                    }
                }
            }
            else
            {
                for (int i = start; i < end; i++)
                {
                    ApplyToSubtree(ActiveRow.Children[i], t =>
                    {
                        t.Style = style;
                        t.Kind = style switch
                        {
                            EditorStyleKind.Function => TokenKind.Function,
                            EditorStyleKind.GreekSymbol => TokenKind.Symbol,
                            EditorStyleKind.Variable => TokenKind.Identifier,
                            _ => t.Kind == TokenKind.Text ? TokenKind.Identifier : t.Kind
                        };
                        if (fontFamily is not null) t.FontFamily = fontFamily;
                        if (isBold is not null) t.IsBold = isBold;
                        if (isItalic is not null) t.IsItalic = isItalic;
                    });
                }
            }

            SyncCodeFromAst();
            UpdateWordPreview();
            CanvasRefreshRequested?.Invoke(this, EventArgs.Empty);
        }
        else if (fontFamily is not null)
        {
            UpdateWordPreview();
        }

        StatusMessage = $"Style: {style}" + (fontFamily is not null ? $" ({fontFamily})" : string.Empty);
    }

    public void ApplySizeToSelection(EditorSizeKind size, double? fontSizePt = null)
    {
        PushUndoSnapshot();
        CurrentSize = size;
        CurrentFontSizePt = fontSizePt;

        if (GetSelectionRange() is var (start, end))
        {
            for (int i = start; i < end; i++)
            {
                ApplyToSubtree(ActiveRow.Children[i], t =>
                {
                    t.Size = size;
                    t.FontSizePt = fontSizePt;
                });
            }
            SyncCodeFromAst();
            UpdateWordPreview();
            CanvasRefreshRequested?.Invoke(this, EventArgs.Empty);
        }

        StatusMessage = fontSizePt is > 0 ? $"Size: {fontSizePt:0.#}pt" : $"Size: {size}";
    }

    private static void ApplyToSubtree(EditorMathNode node, Action<TokenNode> apply)
    {
        switch (node)
        {
            case TokenNode t:
                apply(t);
                break;
            case RowNode r:
                foreach (var c in r.Children)
                    ApplyToSubtree(c, apply);
                break;
            case FractionNode f:
                ApplyToSubtree(f.Numerator, apply);
                ApplyToSubtree(f.Denominator, apply);
                break;
            case RadicalNode rad:
                ApplyToSubtree(rad.Radicand, apply);
                if (rad.Index is not null) ApplyToSubtree(rad.Index, apply);
                break;
            case ScriptNode sc:
                ApplyToSubtree(sc.Base, apply);
                if (sc.Subscript is not null) ApplyToSubtree(sc.Subscript, apply);
                if (sc.Superscript is not null) ApplyToSubtree(sc.Superscript, apply);
                break;
            case LargeOpNode op:
                if (op.LowerLimit is not null) ApplyToSubtree(op.LowerLimit, apply);
                if (op.UpperLimit is not null) ApplyToSubtree(op.UpperLimit, apply);
                if (op.Body is not null) ApplyToSubtree(op.Body, apply);
                break;
            case FenceNode fn:
                ApplyToSubtree(fn.Content, apply);
                break;
            case MatrixNode mat:
                foreach (var cell in mat.Cells)
                    ApplyToSubtree(cell, apply);
                break;
            case AccentNode acc:
                ApplyToSubtree(acc.Base, apply);
                break;
        }
    }

    public void AdjustSelectionSize(double deltaPt)
    {
        double next = Math.Clamp((CurrentFontSizePt ?? Preferences.FullSizePt) + deltaPt, 6, 96);
        ApplySizeToSelection(EditorSizeKind.Custom, next);
    }

    public void ResetSelectionSize() => ApplySizeToSelection(EditorSizeKind.Full, null);

    public void SelectAllInActiveRow()
    {
        SelectionAnchor = 0;
        CursorIndex = ActiveRow.Children.Count;
        CanvasRefreshRequested?.Invoke(this, EventArgs.Empty);
    }

    public void CutSelection()
    {
        var range = GetSelectionRange();
        if (range is not var (start, end)) return;
        CopySelection();
        PushUndoSnapshot();
        ActiveRow.Children.RemoveRange(start, end - start);
        CursorIndex = start;
        SelectionAnchor = null;
        SyncCodeFromAst();
        CanvasRefreshRequested?.Invoke(this, EventArgs.Empty);
    }

    public void CopySelection()
    {
        var range = GetSelectionRange();
        if (range is var (start, end))
        {
            var temp = new RowNode();
            for (int i = start; i < end; i++)
                temp.AddChild(ActiveRow.Children[i].Clone());
            ClipboardCopyRequested?.Invoke(this, _engine.ToLatex(temp));
            StatusMessage = "Copied selection";
        }
        else
        {
            CopyFormat("omml");
        }
    }

    public void PasteText(string text)
    {
        if (string.IsNullOrEmpty(text)) return;
        PushUndoSnapshot();
        var row = ActiveRow ?? RootNode;
        int idx = Math.Clamp(CursorIndex, 0, row.Children.Count);
        if (CurrentStyle == EditorStyleKind.Text)
        {
            row.InsertAt(idx, new TokenNode(text, TokenKind.Text, CurrentFontFamily, EditorStyleKind.Text, CurrentSize, CurrentFontSizePt));
            CursorIndex = idx + 1;
        }
        else
        {
            var parsed = _engine.FromLatex(text);
            foreach (var c in parsed.Children)
            {
                row.InsertAt(idx, c);
                idx++;
            }
            CursorIndex = idx;
        }
        SelectionAnchor = null;
        SyncCodeFromAst();
        CanvasRefreshRequested?.Invoke(this, EventArgs.Empty);
    }

    public void InsertSymbol(string symbol)
    {
        PushUndoSnapshot();
        var row = ActiveRow ?? RootNode;
        int idx = Math.Clamp(CursorIndex, 0, row.Children.Count);
        row.InsertAt(idx, new TokenNode(symbol, TokenKind.Symbol, CurrentFontFamily, CurrentStyle, CurrentSize, CurrentFontSizePt));
        CursorIndex = idx + 1;
        SelectionAnchor = null;
        SyncCodeFromAst();
        CanvasRefreshRequested?.Invoke(this, EventArgs.Empty);
    }

    private (int Start, int End)? GetSelectionRange()
    {
        if (SelectionAnchor is not int anchor || anchor == CursorIndex)
            return null;
        int s = Math.Clamp(Math.Min(anchor, CursorIndex), 0, ActiveRow.Children.Count);
        int e = Math.Clamp(Math.Max(anchor, CursorIndex), 0, ActiveRow.Children.Count);
        return s < e ? (s, e) : null;
    }

    public void ExecuteInsertAction(string actionId)
    {
        PushUndoSnapshot();
        var row = ActiveRow ?? RootNode;
        int idx = Math.Clamp(CursorIndex, 0, row.Children.Count);

        switch (actionId)
        {
            case "frac":
            {
                var f = new FractionNode(false);
                row.InsertAt(idx, f);
                ActiveRow = f.Numerator;
                CursorIndex = 0;
                break;
            }
            case "frac_bevel":
            {
                var f = new FractionNode(true);
                row.InsertAt(idx, f);
                ActiveRow = f.Numerator;
                CursorIndex = 0;
                break;
            }
            case "sqrt":
            {
                var r = new RadicalNode(false);
                row.InsertAt(idx, r);
                ActiveRow = r.Radicand;
                CursorIndex = 0;
                break;
            }
            case "nroot":
            case "nthroot":
            {
                var r = new RadicalNode(true);
                row.InsertAt(idx, r);
                ActiveRow = r.Index ?? r.Radicand;
                CursorIndex = 0;
                break;
            }
            case "sup":
            {
                var s = new ScriptNode(false, true);
                if (idx > 0)
                {
                    var prev = row.Children[idx - 1];
                    row.Children.RemoveAt(idx - 1);
                    s.Base.AddChild(prev);
                    row.InsertAt(idx - 1, s);
                    ActiveRow = s.Superscript!;
                }
                else
                {
                    row.InsertAt(idx, s);
                    ActiveRow = s.Base;
                }
                CursorIndex = 0;
                break;
            }
            case "sub":
            {
                var s = new ScriptNode(true, false);
                if (idx > 0)
                {
                    var prev = row.Children[idx - 1];
                    row.Children.RemoveAt(idx - 1);
                    s.Base.AddChild(prev);
                    row.InsertAt(idx - 1, s);
                    ActiveRow = s.Subscript!;
                }
                else
                {
                    row.InsertAt(idx, s);
                    ActiveRow = s.Base;
                }
                CursorIndex = 0;
                break;
            }
            case "subsup":
            {
                var s = new ScriptNode(true, true);
                row.InsertAt(idx, s);
                ActiveRow = s.Base;
                CursorIndex = 0;
                break;
            }
            case "int":
            {
                var op = new LargeOpNode("∫", false, false);
                row.InsertAt(idx, op);
                ActiveRow = op.Body;
                CursorIndex = 0;
                break;
            }
            case "int_lim":
            {
                var op = new LargeOpNode("∫", true, true);
                row.InsertAt(idx, op);
                ActiveRow = op.LowerLimit!;
                CursorIndex = 0;
                break;
            }
            case "iint":
            {
                var op = new LargeOpNode("∬", true, false);
                row.InsertAt(idx, op);
                ActiveRow = op.LowerLimit!;
                CursorIndex = 0;
                break;
            }
            case "oint":
            {
                var op = new LargeOpNode("∮", true, false);
                row.InsertAt(idx, op);
                ActiveRow = op.LowerLimit!;
                CursorIndex = 0;
                break;
            }
            case "sum":
            {
                var op = new LargeOpNode("∑", true, true);
                row.InsertAt(idx, op);
                ActiveRow = op.LowerLimit!;
                CursorIndex = 0;
                break;
            }
            case "prod":
            {
                var op = new LargeOpNode("∏", true, true);
                row.InsertAt(idx, op);
                ActiveRow = op.LowerLimit!;
                CursorIndex = 0;
                break;
            }
            case "parens":
                InsertFence(row, idx, "(", ")");
                break;
            case "brackets":
                InsertFence(row, idx, "[", "]");
                break;
            case "braces":
                InsertFence(row, idx, "{", "}");
                break;
            case "abs":
                InsertFence(row, idx, "|", "|");
                break;
            case "norm":
                InsertFence(row, idx, "‖", "‖");
                break;
            case "angle":
                InsertFence(row, idx, "⟨", "⟩");
                break;
            case "mat2x2":
                InsertMatrix(row, idx, 2, 2);
                break;
            case "mat3x3":
                InsertMatrix(row, idx, 3, 3);
                break;
            case "mat2x1":
                InsertMatrix(row, idx, 2, 1);
                break;
            case "mat1x2":
                InsertMatrix(row, idx, 1, 2);
                break;
            case "hat":
                InsertAccent(row, idx, "^", false);
                break;
            case "bar":
                InsertAccent(row, idx, "¯", false);
                break;
            case "vec":
                InsertAccent(row, idx, "→", false);
                break;
            case "dot":
                InsertAccent(row, idx, "˙", false);
                break;
            case "ddot":
                InsertAccent(row, idx, "¨", false);
                break;
            case "tilde":
                InsertAccent(row, idx, "˜", false);
                break;
            case "underline":
                InsertAccent(row, idx, "¯", true);
                break;
            default:
                if (actionId.StartsWith("sym:", StringComparison.Ordinal))
                {
                    var sym = actionId[4..];
                    row.InsertAt(idx, new TokenNode(sym, TokenKind.Symbol));
                    CursorIndex = idx + 1;
                }
                else if (actionId.StartsWith("fn:", StringComparison.Ordinal))
                {
                    var fn = actionId[3..];
                    row.InsertAt(idx, new TokenNode(fn, TokenKind.Function));
                    CursorIndex = idx + 1;
                }
                else if (actionId.StartsWith("style:", StringComparison.Ordinal))
                {
                    var st = actionId[6..];
                    StatusMessage = $"Style preset: {st}";
                }
                break;
        }

        SyncCodeFromAst();
        UndoCommand.RaiseCanExecuteChanged();
        RedoCommand.RaiseCanExecuteChanged();
        CanvasRefreshRequested?.Invoke(this, EventArgs.Empty);
    }

    private void InsertFence(RowNode row, int idx, string open, string close)
    {
        var f = new FenceNode(open, close);
        row.InsertAt(idx, f);
        ActiveRow = f.Content;
        CursorIndex = 0;
    }

    private void InsertMatrix(RowNode row, int idx, int r, int c)
    {
        var m = new MatrixNode(r, c, "(", ")");
        row.InsertAt(idx, m);
        ActiveRow = m.GetCell(0, 0);
        CursorIndex = 0;
    }

    private void InsertAccent(RowNode row, int idx, string accent, bool isUnder)
    {
        var a = new AccentNode(accent, isUnder);
        row.InsertAt(idx, a);
        ActiveRow = a.Base;
        CursorIndex = 0;
    }

    private PaletteItem Item(string glyph, string label, string actionId, string? tooltip = null)
        => new() { Glyph = glyph, Label = label, ActionId = actionId, Tooltip = tooltip ?? label, Command = InsertActionCommand };

    private void BuildQuickAccessPalette()
    {
        QuickAccessItems.Clear();
        var items = new[]
        {
            Item("a/b", "Frac", "frac", "Fraction (/)"),
            Item("√x", "Sqrt", "sqrt", "Square Root"),
            Item("ⁿ√x", "Root", "nroot", "Nth Root"),
            Item("xⁿ", "Sup", "sup", "Superscript (^)"),
            Item("xₙ", "Sub", "sub", "Subscript (_)"),
            Item("∫", "Int", "int_lim", "Definite Integral"),
            Item("∑", "Sum", "sum", "Summation"),
            Item("∏", "Prod", "prod", "Product"),
            Item("(□)", "Paren", "parens", "Parentheses"),
            Item("[::]", "2×2", "mat2x2", "2×2 Matrix"),
            Item("x⃗", "Vec", "vec", "Vector Accent"),
            Item("±", "±", "sym:±", "Plus-Minus"),
            Item("×", "×", "sym:×", "Multiply"),
            Item("÷", "÷", "sym:÷", "Divide"),
            Item("≤", "≤", "sym:≤", "Less or Equal"),
            Item("≥", "≥", "sym:≥", "Greater or Equal"),
            Item("≠", "≠", "sym:≠", "Not Equal"),
            Item("≈", "≈", "sym:≈", "Approximately"),
            Item("∞", "∞", "sym:∞", "Infinity"),
            Item("→", "→", "sym:→", "Right Arrow"),
            Item("α", "α", "sym:α", "Alpha"),
            Item("β", "β", "sym:β", "Beta"),
            Item("θ", "θ", "sym:θ", "Theta"),
            Item("π", "π", "sym:π", "Pi"),
            Item("Σ", "Σ", "sym:Σ", "Sigma"),
            Item("Ω", "Ω", "sym:Ω", "Omega"),
        };
        foreach (var it in items) QuickAccessItems.Add(it);
    }

    private void BuildRibbonPalettes()
    {
        CommonItems.Clear();
        foreach (var it in new[]
        {
            Item("a/b", "Fraction", "frac"),
            Item("√□", "Square Root", "sqrt"),
            Item("xⁿ", "Superscript", "sup"),
            Item("xₙ", "Subscript", "sub"),
            Item("∫", "Integral", "int_lim"),
            Item("∑", "Sum", "sum"),
            Item("(□)", "Parens", "parens"),
            Item("[::]", "2×2 Matrix", "mat2x2"),
            Item("sin", "sin", "fn:sin"),
            Item("cos", "cos", "fn:cos"),
            Item("tan", "tan", "fn:tan"),
            Item("log", "log", "fn:log"),
            Item("ln", "ln", "fn:ln"),
            Item("lim", "lim", "fn:lim"),
            Item("∂", "Partial", "sym:∂"),
            Item("∇", "Nabla", "sym:∇"),
            Item("∞", "Infinity", "sym:∞"),
            Item("π", "Pi", "sym:π"),
        }) CommonItems.Add(it);

        StyleItems.Clear();
        foreach (var it in new[]
        {
            Item("Math", "Math Italic", "style:math"),
            Item("Text", "Plain Text", "style:text"),
            Item("fn", "Function", "style:function"),
            Item("12pt", "Small", "style:small"),
            Item("18pt", "Normal", "style:normal"),
            Item("28pt", "Display", "style:display"),
        }) StyleItems.Add(it);

        RefreshActiveSymbolItems();
        RefreshActiveStructureItems();
    }

    private void RefreshActiveSymbolItems()
    {
        ActiveSymbolItems.Clear();
        IEnumerable<PaletteItem> list = SelectedSymbolSubTabIndex switch
        {
            0 => new[] // Greek
            {
                Item("α", "alpha", "sym:α"), Item("β", "beta", "sym:β"), Item("γ", "gamma", "sym:γ"),
                Item("δ", "delta", "sym:δ"), Item("ε", "epsilon", "sym:ε"), Item("ζ", "zeta", "sym:ζ"),
                Item("η", "eta", "sym:η"), Item("θ", "theta", "sym:θ"), Item("λ", "lambda", "sym:λ"),
                Item("μ", "mu", "sym:μ"), Item("ν", "nu", "sym:ν"), Item("ξ", "xi", "sym:ξ"),
                Item("π", "pi", "sym:π"), Item("ρ", "rho", "sym:ρ"), Item("σ", "sigma", "sym:σ"),
                Item("τ", "tau", "sym:τ"), Item("φ", "phi", "sym:φ"), Item("χ", "chi", "sym:χ"),
                Item("ψ", "psi", "sym:ψ"), Item("ω", "omega", "sym:ω"),
                Item("Γ", "Gamma", "sym:Γ"), Item("Δ", "Delta", "sym:Δ"), Item("Θ", "Theta", "sym:Θ"),
                Item("Λ", "Lambda", "sym:Λ"), Item("Σ", "Sigma", "sym:Σ"), Item("Φ", "Phi", "sym:Φ"),
                Item("Ψ", "Psi", "sym:Ψ"), Item("Ω", "Omega", "sym:Ω"),
            },
            1 => new[] // Operators
            {
                Item("+", "+", "sym:+"), Item("−", "-", "sym:-"), Item("±", "±", "sym:±"),
                Item("∓", "∓", "sym:∓"), Item("×", "×", "sym:×"), Item("÷", "÷", "sym:÷"),
                Item("·", "cdot", "sym:·"), Item("∗", "ast", "sym:∗"), Item("∘", "circ", "sym:∘"),
                Item("⊕", "oplus", "sym:⊕"), Item("⊗", "otimes", "sym:⊗"), Item("∂", "partial", "sym:∂"),
                Item("∇", "nabla", "sym:∇"),
            },
            2 => new[] // Relations
            {
                Item("=", "=", "sym:="), Item("≠", "neq", "sym:≠"), Item("<", "<", "sym:<"),
                Item(">", ">", "sym:>"), Item("≤", "leq", "sym:≤"), Item("≥", "geq", "sym:≥"),
                Item("≈", "approx", "sym:≈"), Item("≡", "equiv", "sym:≡"), Item("∝", "propto", "sym:∝"),
                Item("≪", "ll", "sym:≪"), Item("≫", "gg", "sym:≫"),
            },
            3 => new[] // Arrows
            {
                Item("→", "right", "sym:→"), Item("←", "left", "sym:←"), Item("↔", "both", "sym:↔"),
                Item("⇒", "Right", "sym:⇒"), Item("⇐", "Left", "sym:⇐"), Item("⇔", "Iff", "sym:⇔"),
                Item("↦", "mapsto", "sym:↦"),
            },
            4 => new[] // Sets
            {
                Item("∈", "in", "sym:∈"), Item("∉", "notin", "sym:∉"), Item("⊂", "subset", "sym:⊂"),
                Item("⊆", "subseteq", "sym:⊆"), Item("∪", "cup", "sym:∪"), Item("∩", "cap", "sym:∩"),
                Item("∅", "empty", "sym:∅"), Item("∞", "infty", "sym:∞"),
            },
            _ => new[] // Logic
            {
                Item("∀", "forall", "sym:∀"), Item("∃", "exists", "sym:∃"), Item("¬", "neg", "sym:¬"),
                Item("∧", "and", "sym:∧"), Item("∨", "or", "sym:∨"), Item("⇒", "implies", "sym:⇒"),
                Item("⇔", "iff", "sym:⇔"),
            }
        };

        foreach (var it in list) ActiveSymbolItems.Add(it);
    }

    private void RefreshActiveStructureItems()
    {
        ActiveStructureItems.Clear();
        IEnumerable<PaletteItem> list = SelectedStructureSubTabIndex switch
        {
            0 => new[] // Fractions
            {
                Item("a/b", "Stacked", "frac"),
                Item("a⁄b", "Bevelled", "frac_bevel"),
            },
            1 => new[] // Radicals
            {
                Item("√x", "Square Root", "sqrt"),
                Item("ⁿ√x", "Nth Root", "nroot"),
            },
            2 => new[] // Scripts
            {
                Item("xⁿ", "Superscript", "sup"),
                Item("xₙ", "Subscript", "sub"),
                Item("xₙⁿ", "Sub+Sup", "subsup"),
            },
            3 => new[] // Integrals
            {
                Item("∫", "Indefinite", "int"),
                Item("∫ₐᵇ", "Definite", "int_lim"),
                Item("∬", "Double", "iint"),
                Item("∮", "Contour", "oint"),
            },
            4 => new[] // Sums/Products
            {
                Item("∑", "Summation", "sum"),
                Item("∏", "Product", "prod"),
            },
            5 => new[] // Brackets/Fences
            {
                Item("(□)", "Parens", "parens"),
                Item("[□]", "Brackets", "brackets"),
                Item("{□}", "Braces", "braces"),
                Item("|□|", "Abs", "abs"),
                Item("‖□‖", "Norm", "norm"),
                Item("⟨□⟩", "Angle", "angle"),
            },
            6 => new[] // Matrices
            {
                Item("[2×2]", "2×2 Matrix", "mat2x2"),
                Item("[3×3]", "3×3 Matrix", "mat3x3"),
                Item("[2×1]", "2×1 Vector", "mat2x1"),
                Item("[1×2]", "1×2 Row", "mat1x2"),
            },
            _ => new[] // Accents
            {
                Item("x̂", "Hat", "hat"),
                Item("x̄", "Overline", "bar"),
                Item("x⃗", "Vector", "vec"),
                Item("ẋ", "Dot", "dot"),
                Item("ẍ", "Double Dot", "ddot"),
                Item("x̃", "Tilde", "tilde"),
                Item("x̲", "Underline", "underline"),
            }
        };

        foreach (var it in list) ActiveStructureItems.Add(it);
    }

    public void LoadSampleFormula()
    {
        PushUndoSnapshot();
        var sample = CreateQuadraticDemo();
        RootNode = sample;
        ActiveRow = sample;
        CursorIndex = sample.Children.Count;
        SelectionAnchor = null;
        NotifyCanvasEdited();
        CanvasRefreshRequested?.Invoke(this, EventArgs.Empty);
        StatusMessage = "Loaded sample formula";
    }

    private static RowNode CreateQuadraticDemo()
    {
        var root = new RowNode();
        root.AddChild(new TokenNode("x", TokenKind.Identifier));
        root.AddChild(new TokenNode("=", TokenKind.Operator));

        var frac = new FractionNode();
        frac.Numerator.AddChild(new TokenNode("-", TokenKind.Operator));
        frac.Numerator.AddChild(new TokenNode("b", TokenKind.Identifier));
        frac.Numerator.AddChild(new TokenNode("±", TokenKind.Operator));

        var rad = new RadicalNode();
        var b2 = new ScriptNode(false, true);
        b2.Base.AddChild(new TokenNode("b", TokenKind.Identifier));
        b2.Superscript!.AddChild(new TokenNode("2", TokenKind.Number));
        rad.Radicand.AddChild(b2);
        rad.Radicand.AddChild(new TokenNode("-", TokenKind.Operator));
        rad.Radicand.AddChild(new TokenNode("4", TokenKind.Number));
        rad.Radicand.AddChild(new TokenNode("a", TokenKind.Identifier));
        rad.Radicand.AddChild(new TokenNode("c", TokenKind.Identifier));
        frac.Numerator.AddChild(rad);

        frac.Denominator.AddChild(new TokenNode("2", TokenKind.Number));
        frac.Denominator.AddChild(new TokenNode("a", TokenKind.Identifier));

        root.AddChild(frac);
        return root;
    }
}
