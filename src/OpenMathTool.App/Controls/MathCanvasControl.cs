using System.Globalization;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Media;
using Avalonia.Threading;
using OpenMathTool.App.Models;

namespace OpenMathTool.App.Controls;

public sealed class MathCanvasControl : Control
{
    public static readonly StyledProperty<RowNode?> RootNodeProperty =
        AvaloniaProperty.Register<MathCanvasControl, RowNode?>(nameof(RootNode));

    public static readonly StyledProperty<RowNode?> ActiveRowProperty =
        AvaloniaProperty.Register<MathCanvasControl, RowNode?>(nameof(ActiveRow));

    public static readonly StyledProperty<int> CursorIndexProperty =
        AvaloniaProperty.Register<MathCanvasControl, int>(nameof(CursorIndex));

    public static readonly StyledProperty<int?> SelectionAnchorProperty =
        AvaloniaProperty.Register<MathCanvasControl, int?>(nameof(SelectionAnchor));

    public static readonly StyledProperty<EditorStyleKind> CurrentStyleProperty =
        AvaloniaProperty.Register<MathCanvasControl, EditorStyleKind>(nameof(CurrentStyle), EditorStyleKind.Math);

    public static readonly StyledProperty<EditorSizeKind> CurrentSizeProperty =
        AvaloniaProperty.Register<MathCanvasControl, EditorSizeKind>(nameof(CurrentSize), EditorSizeKind.Full);

    public static readonly StyledProperty<string?> CurrentFontFamilyProperty =
        AvaloniaProperty.Register<MathCanvasControl, string?>(nameof(CurrentFontFamily));

    public static readonly StyledProperty<double?> CurrentFontSizePtProperty =
        AvaloniaProperty.Register<MathCanvasControl, double?>(nameof(CurrentFontSizePt));

    public static readonly StyledProperty<double> BaseFontSizeProperty =
        AvaloniaProperty.Register<MathCanvasControl, double>(nameof(BaseFontSize), 28.0);

    public static readonly StyledProperty<IBrush?> ForegroundProperty =
        AvaloniaProperty.Register<MathCanvasControl, IBrush?>(nameof(Foreground), Brushes.Black);

    public static readonly StyledProperty<bool> ShowPlaceholdersProperty =
        AvaloniaProperty.Register<MathCanvasControl, bool>(nameof(ShowPlaceholders), true);

    public event EventHandler? EquationEdited;
    public event EventHandler<(RowNode Row, int Index)>? CursorMoved;
    public event EventHandler<string>? SpecialKeyAction;

    private sealed record LayoutBox(
        EditorMathNode Node,
        Rect Bounds,
        double BaselineY,
        List<LayoutBox> Children,
        List<(int Index, double X)>? CaretPositions = null);

    private LayoutBox? _lastLayout;
    private bool _caretVisible = true;
    private bool _isDragging;
    private int _tokenCharOffset;
    private readonly DispatcherTimer _caretTimer;
    private static readonly Typeface MathTypeface = new("Times New Roman");
    private static readonly Typeface MathItalicTypeface = new("Times New Roman", FontStyle.Italic);
    private static readonly Typeface MathBoldTypeface = new("Times New Roman", FontStyle.Normal, FontWeight.Bold);
    private static readonly Typeface SymbolTypeface = new("Cambria Math");
    private static readonly IBrush SelectionBrush = new SolidColorBrush(Color.FromArgb(75, 0, 120, 215));

    static MathCanvasControl()
    {
        AffectsRender<MathCanvasControl>(
            RootNodeProperty, ActiveRowProperty, CursorIndexProperty, SelectionAnchorProperty,
            BaseFontSizeProperty, ForegroundProperty, ShowPlaceholdersProperty);
        AffectsMeasure<MathCanvasControl>(RootNodeProperty, BaseFontSizeProperty);
    }

    public MathCanvasControl()
    {
        Focusable = true;
        Cursor = new Cursor(StandardCursorType.Ibeam);

        _caretTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(530) };
        _caretTimer.Tick += (_, _) =>
        {
            if (IsFocused)
            {
                _caretVisible = !_caretVisible;
                InvalidateVisual();
            }
        };
    }

    public RowNode? RootNode
    {
        get => GetValue(RootNodeProperty);
        set => SetValue(RootNodeProperty, value);
    }

    public RowNode? ActiveRow
    {
        get => GetValue(ActiveRowProperty);
        set => SetValue(ActiveRowProperty, value);
    }

    public int CursorIndex
    {
        get => GetValue(CursorIndexProperty);
        set => SetValue(CursorIndexProperty, value);
    }

    public int? SelectionAnchor
    {
        get => GetValue(SelectionAnchorProperty);
        set => SetValue(SelectionAnchorProperty, value);
    }

    public EditorStyleKind CurrentStyle
    {
        get => GetValue(CurrentStyleProperty);
        set => SetValue(CurrentStyleProperty, value);
    }

    public EditorSizeKind CurrentSize
    {
        get => GetValue(CurrentSizeProperty);
        set => SetValue(CurrentSizeProperty, value);
    }

    public string? CurrentFontFamily
    {
        get => GetValue(CurrentFontFamilyProperty);
        set => SetValue(CurrentFontFamilyProperty, value);
    }

    public double? CurrentFontSizePt
    {
        get => GetValue(CurrentFontSizePtProperty);
        set => SetValue(CurrentFontSizePtProperty, value);
    }

    public double BaseFontSize
    {
        get => GetValue(BaseFontSizeProperty);
        set => SetValue(BaseFontSizeProperty, value);
    }

    public IBrush? Foreground
    {
        get => GetValue(ForegroundProperty);
        set => SetValue(ForegroundProperty, value);
    }

    public bool ShowPlaceholders
    {
        get => GetValue(ShowPlaceholdersProperty);
        set => SetValue(ShowPlaceholdersProperty, value);
    }

    public (int Start, int End)? GetSelectionRange()
    {
        if (ActiveRow is null || SelectionAnchor is not int anchor || anchor == CursorIndex)
            return null;
        int start = Math.Clamp(Math.Min(anchor, CursorIndex), 0, ActiveRow.Children.Count);
        int end = Math.Clamp(Math.Max(anchor, CursorIndex), 0, ActiveRow.Children.Count);
        return start < end ? (start, end) : null;
    }

    protected override void OnGotFocus(GotFocusEventArgs e)
    {
        base.OnGotFocus(e);
        _caretVisible = true;
        _caretTimer.Start();
        InvalidateVisual();
    }

    protected override void OnLostFocus(RoutedEventArgs e)
    {
        base.OnLostFocus(e);
        _caretTimer.Stop();
        _caretVisible = true;
        InvalidateVisual();
    }

    protected override Size MeasureOverride(Size availableSize)
    {
        if (RootNode is null)
            return new Size(200, 80);

        var measured = MeasureNode(RootNode, BaseFontSize);
        return new Size(Math.Max(240, measured.Width + 48), Math.Max(100, measured.Height + 48));
    }

    public override void Render(DrawingContext context)
    {
        base.Render(context);
        context.FillRectangle(Brushes.Transparent, new Rect(Bounds.Size));

        if (RootNode is null)
            return;

        var fg = Foreground ?? Brushes.Black;
        var measured = MeasureNode(RootNode, BaseFontSize);
        double startX = Math.Max(24, (Bounds.Width - measured.Width) / 2.0);
        double startY = Math.Max(24, (Bounds.Height - measured.Height) / 2.0);

        _lastLayout = ArrangeNode(RootNode, startX, startY, BaseFontSize);
        DrawLayout(context, _lastLayout, fg);
    }

    protected override void OnPointerPressed(PointerPressedEventArgs e)
    {
        base.OnPointerPressed(e);
        Focus();

        if (_lastLayout is null)
            return;

        var pt = e.GetPosition(this);
        if (HitTestRow(_lastLayout, pt, out var hitRow, out int hitIndex, out int hitCharOffset))
        {
            if (e.KeyModifiers.HasFlag(KeyModifiers.Shift) && ReferenceEquals(hitRow, ActiveRow))
            {
                SelectionAnchor ??= CursorIndex;
            }
            else
            {
                SelectionAnchor = hitIndex;
            }

            ActiveRow = hitRow;
            CursorIndex = hitIndex;
            _tokenCharOffset = hitCharOffset;
            _isDragging = true;
            _caretVisible = true;
            CursorMoved?.Invoke(this, (hitRow, hitIndex));
            InvalidateVisual();
        }
    }

    protected override void OnPointerMoved(PointerEventArgs e)
    {
        base.OnPointerMoved(e);
        if (!_isDragging || _lastLayout is null || ActiveRow is null)
            return;

        var pt = e.GetPosition(this);
        if (HitTestRow(_lastLayout, pt, out var hitRow, out int hitIndex, out _) && ReferenceEquals(hitRow, ActiveRow))
        {
            if (hitIndex != CursorIndex)
            {
                _tokenCharOffset = 0;
                CursorIndex = hitIndex;
                CursorMoved?.Invoke(this, (ActiveRow, hitIndex));
                InvalidateVisual();
            }
        }
    }

    protected override void OnPointerReleased(PointerReleasedEventArgs e)
    {
        base.OnPointerReleased(e);
        _isDragging = false;
        if (SelectionAnchor == CursorIndex)
            SelectionAnchor = null;
    }

    protected override void OnTextInput(TextInputEventArgs e)
    {
        base.OnTextInput(e);
        if (string.IsNullOrEmpty(e.Text) || RootNode is null)
            return;

        var row = ActiveRow ?? RootNode;
        DeleteSelectionIfAny(row);
        int idx = Math.Clamp(CursorIndex, 0, row.Children.Count);

        bool inTextMode = CurrentStyle == EditorStyleKind.Text;

        foreach (char ch in e.Text)
        {
            if (char.IsControl(ch))
                continue;

            if (!inTextMode)
            {
                if (ch == '^') { SpecialKeyAction?.Invoke(this, "sup"); return; }
                if (ch == '_') { SpecialKeyAction?.Invoke(this, "sub"); return; }
                if (ch == '/') { SpecialKeyAction?.Invoke(this, "frac"); return; }
            }

            // Preserve spaces verbatim in Text mode (or inside an existing Text/Indic token); in Math mode, ignore bare space
            bool prevIsTextOrIndic = idx > 0 && row.Children[idx - 1] is TokenNode pt &&
                (pt.Kind == TokenKind.Text || pt.Text.Any(IsComplexScriptOrCombining));
            bool inMiddleOfToken = _tokenCharOffset > 0 && idx < row.Children.Count &&
                row.Children[idx] is TokenNode midTok && _tokenCharOffset < midTok.Text.Length;

            if (ch == ' ' && !inTextMode && !prevIsTextOrIndic && !inMiddleOfToken)
                continue;

            if (inMiddleOfToken && idx < row.Children.Count && row.Children[idx] is TokenNode targetMidTok)
            {
                targetMidTok.Text = targetMidTok.Text.Insert(_tokenCharOffset, ch.ToString());
                _tokenCharOffset++;
                if (_tokenCharOffset >= targetMidTok.Text.Length)
                {
                    idx++;
                    _tokenCharOffset = 0;
                }
                continue;
            }

            bool shouldCoalesce = inTextMode || IsComplexScriptOrCombining(ch) || prevIsTextOrIndic;

            if (shouldCoalesce && idx > 0 && row.Children[idx - 1] is TokenNode prevTok &&
                prevTok.Size == CurrentSize &&
                (prevTok.FontFamily == CurrentFontFamily || (string.IsNullOrEmpty(prevTok.FontFamily) && string.IsNullOrEmpty(CurrentFontFamily))) &&
                (prevTok.Kind == TokenKind.Text || IsComplexScriptOrCombining(ch) || prevTok.Text.Any(IsComplexScriptOrCombining)))
            {
                if (inTextMode || IsComplexScriptOrCombining(ch))
                {
                    prevTok.Kind = TokenKind.Text;
                    prevTok.Style = EditorStyleKind.Text;
                }
                prevTok.Text += ch;
                continue;
            }

            var kind = CurrentStyle switch
            {
                EditorStyleKind.Text => TokenKind.Text,
                EditorStyleKind.Function => TokenKind.Function,
                EditorStyleKind.Variable => TokenKind.Identifier,
                EditorStyleKind.GreekSymbol => TokenKind.Symbol,
                _ => IsComplexScriptOrCombining(ch) ? TokenKind.Text
                    : char.IsDigit(ch) ? TokenKind.Number
                    : char.IsLetter(ch) ? TokenKind.Identifier
                    : TokenKind.Operator
            };

            row.InsertAt(idx, new TokenNode(
                ch.ToString(),
                kind,
                CurrentFontFamily,
                kind == TokenKind.Text ? EditorStyleKind.Text : CurrentStyle,
                CurrentSize,
                CurrentFontSizePt));
            idx++;
        }

        CursorIndex = idx;
        SelectionAnchor = null;
        _caretVisible = true;
        EquationEdited?.Invoke(this, EventArgs.Empty);
        InvalidateMeasure();
        InvalidateVisual();
        e.Handled = true;
    }

    protected override void OnKeyDown(KeyEventArgs e)
    {
        base.OnKeyDown(e);
        if (RootNode is null)
            return;

        var row = ActiveRow ?? RootNode;
        int idx = Math.Clamp(CursorIndex, 0, row.Children.Count);
        bool shift = e.KeyModifiers.HasFlag(KeyModifiers.Shift);
        bool ctrl = e.KeyModifiers.HasFlag(KeyModifiers.Control);
        bool alt = e.KeyModifiers.HasFlag(KeyModifiers.Alt);

        if (ctrl && !alt)
        {
            if (shift && e.Key == Key.E) { SpecialKeyAction?.Invoke(this, "style:text"); e.Handled = true; return; }
            if (shift && e.Key == Key.F) { SpecialKeyAction?.Invoke(this, "style:function"); e.Handled = true; return; }
            if (shift && e.Key == Key.V) { SpecialKeyAction?.Invoke(this, "style:variable"); e.Handled = true; return; }
            if (shift && e.Key == Key.G) { SpecialKeyAction?.Invoke(this, "style:greek"); e.Handled = true; return; }
            if (shift && e.Key == Key.B) { SpecialKeyAction?.Invoke(this, "style:matrix"); e.Handled = true; return; }
            if (shift && e.Key == Key.U) { SpecialKeyAction?.Invoke(this, "style:user1"); e.Handled = true; return; }
            if (e.Key == Key.OemPlus) { SpecialKeyAction?.Invoke(this, "style:math"); e.Handled = true; return; }
            if (e.Key == Key.Z) { SpecialKeyAction?.Invoke(this, "undo"); e.Handled = true; return; }
            if (e.Key == Key.Y) { SpecialKeyAction?.Invoke(this, "redo"); e.Handled = true; return; }
            if (e.Key == Key.X) { SpecialKeyAction?.Invoke(this, "cut"); e.Handled = true; return; }
            if (e.Key == Key.C) { SpecialKeyAction?.Invoke(this, "copy"); e.Handled = true; return; }
            if (e.Key == Key.V && !shift) { SpecialKeyAction?.Invoke(this, "paste"); e.Handled = true; return; }
            if (e.Key == Key.A)
            {
                SelectionAnchor = 0;
                CursorIndex = row.Children.Count;
                InvalidateVisual();
                e.Handled = true;
                return;
            }
        }
        else if (ctrl && alt && shift && e.Key == Key.U)
        {
            SpecialKeyAction?.Invoke(this, "style:user2");
            e.Handled = true;
            return;
        }

        switch (e.Key)
        {
            case Key.Left:
                if (shift)
                {
                    SelectionAnchor ??= idx;
                    CursorIndex = Math.Max(0, idx - 1);
                }
                else
                {
                    SelectionAnchor = null;
                    if (_tokenCharOffset > 0)
                    {
                        _tokenCharOffset--;
                    }
                    else if (idx > 0)
                    {
                        var prev = row.Children[idx - 1];
                        var childRows = prev.GetChildRows().ToList();
                        if (childRows.Count > 0)
                        {
                            var lastChild = childRows[^1];
                            ActiveRow = lastChild;
                            CursorIndex = lastChild.Children.Count;
                            _tokenCharOffset = 0;
                        }
                        else if (prev is TokenNode prevTok && prevTok.Text.Length > 1)
                        {
                            CursorIndex = idx - 1;
                            _tokenCharOffset = prevTok.Text.Length - 1;
                        }
                        else
                        {
                            CursorIndex = idx - 1;
                        }
                    }
                    else
                    {
                        _tokenCharOffset = 0;
                        MoveOutLeft(row);
                    }
                }
                _caretVisible = true;
                CursorMoved?.Invoke(this, (ActiveRow ?? RootNode, CursorIndex));
                InvalidateVisual();
                e.Handled = true;
                break;

            case Key.Right:
                if (shift)
                {
                    SelectionAnchor ??= idx;
                    CursorIndex = Math.Min(row.Children.Count, idx + 1);
                }
                else
                {
                    SelectionAnchor = null;
                    if (_tokenCharOffset > 0 && idx < row.Children.Count && row.Children[idx] is TokenNode curTok)
                    {
                        _tokenCharOffset++;
                        if (_tokenCharOffset >= curTok.Text.Length)
                        {
                            CursorIndex = idx + 1;
                            _tokenCharOffset = 0;
                        }
                    }
                    else if (idx < row.Children.Count)
                    {
                        var next = row.Children[idx];
                        var childRows = next.GetChildRows().ToList();
                        if (childRows.Count > 0)
                        {
                            ActiveRow = childRows[0];
                            CursorIndex = 0;
                            _tokenCharOffset = 0;
                        }
                        else if (next is TokenNode nextTok && nextTok.Text.Length > 1)
                        {
                            _tokenCharOffset = 1;
                        }
                        else
                        {
                            CursorIndex = idx + 1;
                        }
                    }
                    else
                    {
                        _tokenCharOffset = 0;
                        MoveOutRight(row);
                    }
                }
                _caretVisible = true;
                CursorMoved?.Invoke(this, (ActiveRow ?? RootNode, CursorIndex));
                InvalidateVisual();
                e.Handled = true;
                break;

            case Key.Tab:
                SelectionAnchor = null;
                MoveToNextSlot(row, shift);
                _caretVisible = true;
                CursorMoved?.Invoke(this, (ActiveRow ?? RootNode, CursorIndex));
                InvalidateVisual();
                e.Handled = true;
                break;

            case Key.Back:
                if (DeleteSelectionIfAny(row))
                {
                    _tokenCharOffset = 0;
                    EquationEdited?.Invoke(this, EventArgs.Empty);
                    InvalidateMeasure();
                    InvalidateVisual();
                }
                else if (_tokenCharOffset > 0 && idx < row.Children.Count && row.Children[idx] is TokenNode midBackTok)
                {
                    midBackTok.Text = midBackTok.Text.Remove(_tokenCharOffset - 1, 1);
                    _tokenCharOffset--;
                    if (midBackTok.Text.Length == 0)
                    {
                        row.Children.RemoveAt(idx);
                        _tokenCharOffset = 0;
                    }
                    EquationEdited?.Invoke(this, EventArgs.Empty);
                    InvalidateMeasure();
                    InvalidateVisual();
                }
                else if (idx > 0)
                {
                    if (row.Children[idx - 1] is TokenNode prevTok && prevTok.Text.Length > 1)
                    {
                        prevTok.Text = prevTok.Text[..^1];
                    }
                    else
                    {
                        row.Children.RemoveAt(idx - 1);
                        CursorIndex = idx - 1;
                    }
                    EquationEdited?.Invoke(this, EventArgs.Empty);
                    InvalidateMeasure();
                    InvalidateVisual();
                }
                else if (row.Parent is not null && row.Children.Count == 0)
                {
                    MoveOutLeft(row);
                    InvalidateVisual();
                }
                e.Handled = true;
                break;

            case Key.Delete:
                if (DeleteSelectionIfAny(row))
                {
                    _tokenCharOffset = 0;
                    EquationEdited?.Invoke(this, EventArgs.Empty);
                    InvalidateMeasure();
                    InvalidateVisual();
                }
                else if (_tokenCharOffset > 0 && idx < row.Children.Count && row.Children[idx] is TokenNode midDelTok && _tokenCharOffset < midDelTok.Text.Length)
                {
                    midDelTok.Text = midDelTok.Text.Remove(_tokenCharOffset, 1);
                    if (_tokenCharOffset >= midDelTok.Text.Length)
                    {
                        CursorIndex = idx + 1;
                        _tokenCharOffset = 0;
                    }
                    EquationEdited?.Invoke(this, EventArgs.Empty);
                    InvalidateMeasure();
                    InvalidateVisual();
                }
                else if (idx < row.Children.Count)
                {
                    if (row.Children[idx] is TokenNode delTok && delTok.Text.Length > 1)
                        delTok.Text = delTok.Text[1..];
                    else
                        row.Children.RemoveAt(idx);
                    EquationEdited?.Invoke(this, EventArgs.Empty);
                    InvalidateMeasure();
                    InvalidateVisual();
                }
                e.Handled = true;
                break;

            case Key.Home:
                if (shift) SelectionAnchor ??= idx; else SelectionAnchor = null;
                _tokenCharOffset = 0;
                CursorIndex = 0;
                InvalidateVisual();
                e.Handled = true;
                break;

            case Key.End:
                if (shift) SelectionAnchor ??= idx; else SelectionAnchor = null;
                _tokenCharOffset = 0;
                CursorIndex = row.Children.Count;
                InvalidateVisual();
                e.Handled = true;
                break;
        }
    }

    private bool DeleteSelectionIfAny(RowNode row)
    {
        var range = GetSelectionRange();
        if (range is not var (start, end))
            return false;

        row.Children.RemoveRange(start, end - start);
        CursorIndex = start;
        SelectionAnchor = null;
        return true;
    }

    private void MoveOutLeft(RowNode row)
    {
        if (row.Parent is null) return;
        var parentNode = row.Parent;
        var siblings = parentNode.GetChildRows().ToList();
        int myIdx = siblings.IndexOf(row);
        if (myIdx > 0)
        {
            var prevRow = siblings[myIdx - 1];
            ActiveRow = prevRow;
            CursorIndex = prevRow.Children.Count;
            return;
        }
        if (parentNode.Parent is RowNode grandParent)
        {
            int nodeIdx = grandParent.Children.IndexOf(parentNode);
            ActiveRow = grandParent;
            CursorIndex = Math.Max(0, nodeIdx);
        }
    }

    private void MoveOutRight(RowNode row)
    {
        if (row.Parent is null) return;
        var parentNode = row.Parent;
        var siblings = parentNode.GetChildRows().ToList();
        int myIdx = siblings.IndexOf(row);
        if (myIdx >= 0 && myIdx + 1 < siblings.Count)
        {
            ActiveRow = siblings[myIdx + 1];
            CursorIndex = 0;
            return;
        }
        if (parentNode.Parent is RowNode grandParent)
        {
            int nodeIdx = grandParent.Children.IndexOf(parentNode);
            ActiveRow = grandParent;
            CursorIndex = Math.Min(grandParent.Children.Count, nodeIdx + 1);
        }
    }

    private void MoveToNextSlot(RowNode currentRow, bool reverse)
    {
        if (RootNode is null) return;
        var allRows = new List<RowNode> { RootNode };
        CollectRows(RootNode, allRows);
        int idx = allRows.IndexOf(currentRow);
        if (idx < 0) return;
        int nextIdx = reverse
            ? (idx - 1 + allRows.Count) % allRows.Count
            : (idx + 1) % allRows.Count;
        ActiveRow = allRows[nextIdx];
        CursorIndex = ActiveRow.Children.Count;
    }

    private static void CollectRows(RowNode row, List<RowNode> list)
    {
        foreach (var child in row.Children)
        {
            foreach (var r in child.GetChildRows())
            {
                list.Add(r);
                CollectRows(r, list);
            }
        }
    }

    private sealed record MeasuredSize(double Width, double Height, double Baseline);

    private double EffectiveTokenFontSize(TokenNode tok, double baseFontSize)
    {
        if (tok.FontSizePt is > 0)
            return baseFontSize * (tok.FontSizePt.Value / 12.0);
        return tok.Size switch
        {
            EditorSizeKind.Subscript => baseFontSize * 0.65,
            EditorSizeKind.SubSubscript => baseFontSize * 0.48,
            EditorSizeKind.Symbol => baseFontSize * 1.35,
            EditorSizeKind.SubSymbol => baseFontSize * 0.95,
            EditorSizeKind.User1 => baseFontSize * 0.78,
            EditorSizeKind.User2 => baseFontSize * 1.15,
            _ => baseFontSize
        };
    }

    private MeasuredSize MeasureNode(EditorMathNode node, double fontSize)
    {
        switch (node)
        {
            case RowNode row:
            {
                if (row.Children.Count == 0)
                {
                    double w = fontSize * 0.65;
                    double h = fontSize * 1.25;
                    return new MeasuredSize(w, h, h * 0.78);
                }

                double totalW = 0;
                double maxAscent = 0;
                double maxDescent = 0;
                for (int i = 0; i < row.Children.Count; i++)
                {
                    var m = MeasureNode(row.Children[i], fontSize);
                    double gap = i > 0 ? GetSiblingGap(row.Children[i - 1], row.Children[i], fontSize) : 0;
                    totalW += m.Width + gap;
                    maxAscent = Math.Max(maxAscent, m.Baseline);
                    maxDescent = Math.Max(maxDescent, m.Height - m.Baseline);
                }
                return new MeasuredSize(totalW, maxAscent + maxDescent, maxAscent);
            }

            case TokenNode tok:
            {
                double effSize = EffectiveTokenFontSize(tok, fontSize);
                var ft = CreateFormattedText(tok, effSize, Brushes.Black);
                double w = Math.Max(ft.WidthIncludingTrailingWhitespace, tok.Text == " " ? effSize * 0.32 : 1);
                double pad = tok.Kind == TokenKind.Operator ? effSize * 0.14 : (tok.Kind == TokenKind.Text ? effSize * 0.08 : 1);
                return new MeasuredSize(w + pad * 2, ft.Height, ft.Baseline);
            }

            case FractionNode frac:
            {
                double subSize = fontSize * 0.95;
                var num = MeasureNode(frac.Numerator, subSize);
                var den = MeasureNode(frac.Denominator, subSize);
                double w = Math.Max(num.Width, den.Width) + fontSize * 0.30;
                double gap = fontSize * 0.16;
                double h = num.Height + gap + den.Height;
                double baseline = num.Height + gap * 0.5 + fontSize * 0.28;
                return new MeasuredSize(w, h, baseline);
            }

            case RadicalNode rad:
            {
                var body = MeasureNode(rad.Radicand, fontSize);
                double idxSize = Math.Max(10, fontSize * 0.58);
                var idxM = rad.Index is not null ? MeasureNode(rad.Index, idxSize) : null;
                double hookW = fontSize * 0.70;
                double idxW = idxM is not null ? Math.Max(0, idxM.Width - hookW * 0.25) : 0;
                double topPad = Math.Max(fontSize * 0.18, idxM is not null ? idxM.Height * 0.35 : 0);
                double w = idxW + hookW + body.Width + fontSize * 0.18;
                return new MeasuredSize(w, body.Height + topPad, body.Baseline + topPad);
            }

            case ScriptNode scr:
            {
                var baseM = MeasureNode(scr.Base, fontSize);
                double subSize = fontSize * 0.62;
                var supM = scr.Superscript is not null ? MeasureNode(scr.Superscript, subSize) : new MeasuredSize(0, 0, 0);
                var subM = scr.Subscript is not null ? MeasureNode(scr.Subscript, subSize) : new MeasuredSize(0, 0, 0);
                double rightW = Math.Max(supM.Width, subM.Width);
                double supLift = scr.Superscript is not null ? supM.Height * 0.28 : 0;
                double subDrop = scr.Subscript is not null ? subM.Height * 0.28 : 0;
                return new MeasuredSize(baseM.Width + rightW + 1, baseM.Height + supLift + subDrop, baseM.Baseline + supLift);
            }

            case LargeOpNode op:
            {
                double opFont = fontSize * 1.55;
                var opFt = CreateFormattedText(op.OperatorSymbol, opFont, TokenKind.Operator, Brushes.Black);
                double limSize = fontSize * 0.62;
                var upM = op.UpperLimit is not null ? MeasureNode(op.UpperLimit, limSize) : new MeasuredSize(0, 0, 0);
                var loM = op.LowerLimit is not null ? MeasureNode(op.LowerLimit, limSize) : new MeasuredSize(0, 0, 0);
                bool hasBody = op.Body.Children.Count > 0 || !HasFollowingSibling(op);
                var bodyM = hasBody ? MeasureNode(op.Body, fontSize) : new MeasuredSize(0, 0, 0);

                double opColW = Math.Max(opFt.Width, Math.Max(upM.Width, loM.Width));
                double opColH = opFt.Height + (op.UpperLimit is not null ? upM.Height : 0) + (op.LowerLimit is not null ? loM.Height : 0);
                double opBaseline = (op.UpperLimit is not null ? upM.Height : 0) + opFt.Baseline;

                double maxAsc = Math.Max(opBaseline, bodyM.Baseline);
                double maxDesc = Math.Max(opColH - opBaseline, bodyM.Height - bodyM.Baseline);
                double bodyGap = hasBody ? fontSize * 0.2 : fontSize * 0.12;
                return new MeasuredSize(opColW + bodyGap + bodyM.Width, maxAsc + maxDesc, maxAsc);
            }

            case FenceNode fn:
            {
                var inner = MeasureNode(fn.Content, fontSize);
                double delimW = Math.Max(fontSize * 0.62, Math.Min(fontSize * 0.95, inner.Height * 0.26));
                double innerPad = fontSize * 0.28;
                return new MeasuredSize(delimW * 2 + inner.Width + innerPad * 2, inner.Height + 6, inner.Baseline + 3);
            }

            case MatrixNode mat:
            {
                double cellSize = fontSize;
                double[] colW = new double[mat.Columns];
                double[] rowH = new double[mat.Rows];
                for (int r = 0; r < mat.Rows; r++)
                {
                    for (int c = 0; c < mat.Columns; c++)
                    {
                        var m = MeasureNode(mat.GetCell(r, c), cellSize);
                        colW[c] = Math.Max(colW[c], m.Width);
                        rowH[r] = Math.Max(rowH[r], m.Height);
                    }
                }
                double colGap = fontSize * 1.15;
                double rowGap = fontSize * 0.58;
                double innerW = colW.Sum() + Math.Max(0, mat.Columns - 1) * colGap;
                double innerH = rowH.Sum() + Math.Max(0, mat.Rows - 1) * rowGap;
                double delimW = fontSize * 0.62;
                return new MeasuredSize(delimW * 2 + innerW + 14, innerH + 10, innerH * 0.5 + fontSize * 0.25);
            }

            case AccentNode acc:
            {
                var baseM = MeasureNode(acc.Base, fontSize);
                double accH = fontSize * 0.35;
                return new MeasuredSize(Math.Max(baseM.Width, fontSize * 0.6), baseM.Height + accH,
                    acc.IsUnder ? baseM.Baseline : baseM.Baseline + accH);
            }

            default:
                return new MeasuredSize(fontSize, fontSize, fontSize * 0.8);
        }
    }

    private static double GetSiblingGap(EditorMathNode prev, EditorMathNode next, double fontSize)
    {
        if (prev is TokenNode { Kind: TokenKind.Text } && next is TokenNode { Kind: TokenKind.Text })
            return 0;

        if (prev is TokenNode { Kind: TokenKind.Operator, Text: "-" or "+" or "\u2212" } op &&
            op.Parent is RowNode parentRow &&
            parentRow.Children.IndexOf(op) == 0)
            return 0;

        if (prev is TokenNode { Kind: TokenKind.Function } && next is FenceNode or MatrixNode)
            return fontSize * 0.14;

        if (prev is TokenNode { Kind: TokenKind.Operator or TokenKind.Symbol } ||
            next is TokenNode { Kind: TokenKind.Operator or TokenKind.Symbol })
            return fontSize * 0.16;

        if (prev is FenceNode)
            return fontSize * 0.14;

        return 0;
    }

    private LayoutBox ArrangeNode(EditorMathNode node, double x, double y, double fontSize)
    {
        var m = MeasureNode(node, fontSize);
        var children = new List<LayoutBox>();

        switch (node)
        {
            case RowNode row:
            {
                var caretPositions = new List<(int, double)>();
                double cx = x;
                caretPositions.Add((0, cx));

                for (int i = 0; i < row.Children.Count; i++)
                {
                    var child = row.Children[i];
                    var cm = MeasureNode(child, fontSize);
                    double cy = y + (m.Baseline - cm.Baseline);
                    var box = ArrangeNode(child, cx, cy, fontSize);
                    children.Add(box);
                    cx += cm.Width;
                    caretPositions.Add((i + 1, cx));
                    if (i + 1 < row.Children.Count)
                        cx += GetSiblingGap(child, row.Children[i + 1], fontSize);
                }
                return new LayoutBox(row, new Rect(x, y, m.Width, m.Height), y + m.Baseline, children, caretPositions);
            }

            case FractionNode frac:
            {
                double subSize = fontSize * 0.95;
                var numM = MeasureNode(frac.Numerator, subSize);
                var denM = MeasureNode(frac.Denominator, subSize);
                double numX = x + (m.Width - numM.Width) / 2.0;
                double denX = x + (m.Width - denM.Width) / 2.0;
                double denY = y + numM.Height + fontSize * 0.16;
                children.Add(ArrangeNode(frac.Numerator, numX, y, subSize));
                children.Add(ArrangeNode(frac.Denominator, denX, denY, subSize));
                return new LayoutBox(frac, new Rect(x, y, m.Width, m.Height), y + m.Baseline, children);
            }

            case RadicalNode rad:
            {
                double idxSize = Math.Max(10, fontSize * 0.58);
                var idxM = rad.Index is not null ? MeasureNode(rad.Index, idxSize) : null;
                double hookW = fontSize * 0.70;
                double idxW = idxM is not null ? Math.Max(0, idxM.Width - hookW * 0.25) : 0;
                double topPad = Math.Max(fontSize * 0.18, idxM is not null ? idxM.Height * 0.35 : 0);
                if (rad.Index is not null && idxM is not null)
                {
                    double topY = y + topPad - fontSize * 0.11;
                    double idxY = Math.Max(y, topY - idxM.Height * 0.28);
                    children.Add(ArrangeNode(rad.Index, x, idxY, idxSize));
                }
                children.Add(ArrangeNode(rad.Radicand, x + idxW + hookW + fontSize * 0.06, y + topPad, fontSize));
                return new LayoutBox(rad, new Rect(x, y, m.Width, m.Height), y + m.Baseline, children);
            }

            case ScriptNode scr:
            {
                var baseM = MeasureNode(scr.Base, fontSize);
                double subSize = fontSize * 0.62;
                double baseY = y + (m.Baseline - baseM.Baseline);
                children.Add(ArrangeNode(scr.Base, x, baseY, fontSize));
                double rx = x + baseM.Width + 1;
                if (scr.Superscript is not null)
                    children.Add(ArrangeNode(scr.Superscript, rx, y, subSize));
                if (scr.Subscript is not null)
                {
                    var subM = MeasureNode(scr.Subscript, subSize);
                    children.Add(ArrangeNode(scr.Subscript, rx, y + m.Height - subM.Height, subSize));
                }
                return new LayoutBox(scr, new Rect(x, y, m.Width, m.Height), y + m.Baseline, children);
            }

            case LargeOpNode op:
            {
                double opFont = fontSize * 1.55;
                var opFt = CreateFormattedText(op.OperatorSymbol, opFont, TokenKind.Operator, Brushes.Black);
                double limSize = fontSize * 0.62;
                var upM = op.UpperLimit is not null ? MeasureNode(op.UpperLimit, limSize) : new MeasuredSize(0, 0, 0);
                var loM = op.LowerLimit is not null ? MeasureNode(op.LowerLimit, limSize) : new MeasuredSize(0, 0, 0);
                bool hasBody = op.Body.Children.Count > 0 || !HasFollowingSibling(op);
                var bodyM = hasBody ? MeasureNode(op.Body, fontSize) : new MeasuredSize(0, 0, 0);
                double opColW = Math.Max(opFt.Width, Math.Max(upM.Width, loM.Width));

                double opTop = y + (m.Baseline - ((op.UpperLimit is not null ? upM.Height : 0) + opFt.Baseline));
                if (op.UpperLimit is not null)
                    children.Add(ArrangeNode(op.UpperLimit, x + (opColW - upM.Width) / 2.0, opTop, limSize));
                if (op.LowerLimit is not null)
                    children.Add(ArrangeNode(op.LowerLimit, x + (opColW - loM.Width) / 2.0,
                        opTop + (op.UpperLimit is not null ? upM.Height : 0) + opFt.Height, limSize));

                if (hasBody)
                    children.Add(ArrangeNode(op.Body, x + opColW + fontSize * 0.2, y + (m.Baseline - bodyM.Baseline), fontSize));
                return new LayoutBox(op, new Rect(x, y, m.Width, m.Height), y + m.Baseline, children);
            }

            case FenceNode fn:
            {
                var innerM = MeasureNode(fn.Content, fontSize);
                double delimW = Math.Max(fontSize * 0.62, Math.Min(fontSize * 0.95, innerM.Height * 0.26));
                double innerPad = fontSize * 0.28;
                children.Add(ArrangeNode(fn.Content, x + delimW + innerPad, y + 3, fontSize));
                return new LayoutBox(fn, new Rect(x, y, m.Width, m.Height), y + m.Baseline, children);
            }

            case MatrixNode mat:
            {
                double cellSize = fontSize;
                double[] colW = new double[mat.Columns];
                double[] rowH = new double[mat.Rows];
                for (int r = 0; r < mat.Rows; r++)
                {
                    for (int c = 0; c < mat.Columns; c++)
                    {
                        var cm = MeasureNode(mat.GetCell(r, c), cellSize);
                        colW[c] = Math.Max(colW[c], cm.Width);
                        rowH[r] = Math.Max(rowH[r], cm.Height);
                    }
                }
                double colGap = fontSize * 1.15;
                double rowGap = fontSize * 0.58;
                double delimW = fontSize * 0.62;
                double cy = y + 5;
                for (int r = 0; r < mat.Rows; r++)
                {
                    double cx = x + delimW + 7;
                    for (int c = 0; c < mat.Columns; c++)
                    {
                        var cell = mat.GetCell(r, c);
                        var cm = MeasureNode(cell, cellSize);
                        children.Add(ArrangeNode(cell, cx + (colW[c] - cm.Width) / 2.0, cy + (rowH[r] - cm.Height) / 2.0, cellSize));
                        cx += colW[c] + colGap;
                    }
                    cy += rowH[r] + rowGap;
                }
                return new LayoutBox(mat, new Rect(x, y, m.Width, m.Height), y + m.Baseline, children);
            }

            case AccentNode acc:
            {
                double accH = fontSize * 0.35;
                double baseY = acc.IsUnder ? y : y + accH;
                children.Add(ArrangeNode(acc.Base, x, baseY, fontSize));
                return new LayoutBox(acc, new Rect(x, y, m.Width, m.Height), y + m.Baseline, children);
            }

            default:
                return new LayoutBox(node, new Rect(x, y, m.Width, m.Height), y + m.Baseline, children);
        }
    }

    private void DrawLayout(DrawingContext ctx, LayoutBox box, IBrush fg)
    {
        var pen = new Pen(fg, 1.5);

        switch (box.Node)
        {
            case RowNode row:
            {
                if (ReferenceEquals(row, ActiveRow) && GetSelectionRange() is var (selStart, selEnd) && box.CaretPositions is not null)
                {
                    double x1 = box.CaretPositions[Math.Clamp(selStart, 0, box.CaretPositions.Count - 1)].X;
                    double x2 = box.CaretPositions[Math.Clamp(selEnd, 0, box.CaretPositions.Count - 1)].X;
                    if (x2 > x1)
                        ctx.FillRectangle(SelectionBrush, new Rect(x1, box.Bounds.Y, x2 - x1, box.Bounds.Height));
                }

                if (row.Children.Count == 0 && ShowPlaceholders)
                {
                    var dashPen = new Pen(Brushes.Gray, 1.0, new DashStyle([3, 2], 0));
                    ctx.DrawRectangle(null, dashPen, box.Bounds.Deflate(2));
                }
                foreach (var child in box.Children)
                    DrawLayout(ctx, child, fg);

                if (ReferenceEquals(row, ActiveRow) && _caretVisible && box.CaretPositions is not null)
                {
                    int cIdx = Math.Clamp(CursorIndex, 0, box.CaretPositions.Count - 1);
                    double caretX = row.Children.Count == 0
                        ? box.Bounds.X + box.Bounds.Width / 2.0
                        : box.CaretPositions[cIdx].X;

                    if (_tokenCharOffset > 0 && cIdx < row.Children.Count && cIdx < box.Children.Count &&
                        row.Children[cIdx] is TokenNode caretTok && _tokenCharOffset < caretTok.Text.Length)
                    {
                        var childBox = box.Children[cIdx];
                        double fs = EffectiveTokenFontSize(caretTok, BaseFontSize * EstimateScale(childBox));
                        var prefixTok = new TokenNode(
                            caretTok.Text[.._tokenCharOffset],
                            caretTok.Kind,
                            caretTok.FontFamily,
                            caretTok.Style,
                            caretTok.Size,
                            caretTok.FontSizePt,
                            caretTok.IsBold,
                            caretTok.IsItalic);
                        var prefixFt = CreateFormattedText(prefixTok, fs, fg);
                        double tokDrawX = caretTok.Kind == TokenKind.Text ? childBox.Bounds.X + fs * 0.08 : childBox.Bounds.X;
                        caretX = tokDrawX + prefixFt.WidthIncludingTrailingWhitespace;
                    }

                    var caretPen = new Pen(new SolidColorBrush(Color.FromRgb(0, 120, 215)), 2.0);
                    ctx.DrawLine(caretPen,
                        new Point(caretX, box.Bounds.Y + 2),
                        new Point(caretX, box.Bounds.Bottom - 2));
                }
                break;
            }

            case TokenNode tok:
            {
                double fs = EffectiveTokenFontSize(tok, BaseFontSize * EstimateScale(box));
                var ft = CreateFormattedText(tok, fs, fg);
                double drawX = tok.Kind == TokenKind.Text
                    ? box.Bounds.X + fs * 0.08
                    : box.Bounds.X + (box.Bounds.Width - ft.Width) / 2.0;
                double drawY = box.BaselineY - ft.Baseline;
                ctx.DrawText(ft, new Point(drawX, drawY));
                break;
            }

            case FractionNode:
            {
                DrawLayout(ctx, box.Children[0], fg);
                DrawLayout(ctx, box.Children[1], fg);
                double lineY = (box.Children[0].Bounds.Bottom + box.Children[1].Bounds.Top) / 2.0;
                ctx.DrawLine(pen, new Point(box.Bounds.X + 2, lineY), new Point(box.Bounds.Right - 2, lineY));
                break;
            }

            case RadicalNode rad:
            {
                var bodyBox = box.Children[^1];
                if (rad.Index is not null && box.Children.Count > 1)
                    DrawLayout(ctx, box.Children[0], fg);
                DrawLayout(ctx, bodyBox, fg);

                double fontSize = BaseFontSize * EstimateScale(box);
                double hookW = fontSize * 0.70;
                double topX = bodyBox.Bounds.X - fontSize * 0.06;
                double leftX = topX - hookW;
                double kneeX = leftX + hookW * 0.45;
                double topY = bodyBox.Bounds.Top - fontSize * 0.11;
                double botY = bodyBox.Bounds.Bottom;
                double midY = (topY + botY) * 0.55;
                var geo = new StreamGeometry();
                using (var g = geo.Open())
                {
                    g.BeginFigure(new Point(leftX, midY), false);
                    g.LineTo(new Point(kneeX, botY - 2));
                    g.LineTo(new Point(topX, topY));
                    g.LineTo(new Point(bodyBox.Bounds.Right + fontSize * 0.12, topY));
                }
                ctx.DrawGeometry(null, pen, geo);
                break;
            }

            case ScriptNode:
                foreach (var child in box.Children)
                    DrawLayout(ctx, child, fg);
                break;

            case LargeOpNode op:
            {
                double opFont = BaseFontSize * 1.55;
                var opFt = CreateFormattedText(op.OperatorSymbol, opFont, TokenKind.Operator, fg);
                bool hasBody = op.Body.Children.Count > 0 || !HasFollowingSibling(op);
                double opX = box.Bounds.X + 2;
                if (hasBody && box.Children.Count > 0)
                {
                    var bodyBox = box.Children[^1];
                    opX = box.Bounds.X + Math.Max(0, (bodyBox.Bounds.X - box.Bounds.X - opFt.Width - 6) / 2.0);
                }
                else
                {
                    opX = box.Bounds.X + Math.Max(0, (box.Bounds.Width - opFt.Width) / 2.0);
                }
                double opY = box.BaselineY - opFt.Baseline;
                ctx.DrawText(opFt, new Point(opX, opY));
                foreach (var child in box.Children)
                    DrawLayout(ctx, child, fg);
                break;
            }

            case FenceNode fn:
            {
                var innerBox = box.Children[0];
                DrawLayout(ctx, innerBox, fg);
                double leftW = Math.Max(8, innerBox.Bounds.X - box.Bounds.X - 3);
                double rightX = innerBox.Bounds.Right + 3;
                double rightW = Math.Max(8, box.Bounds.Right - rightX);
                DrawStretchyDelimiter(ctx, fn.OpenDelimiter, box.Bounds.X + 1, leftW - 2, box.Bounds.Top, box.Bounds.Height, pen, fg);
                DrawStretchyDelimiter(ctx, fn.CloseDelimiter, rightX + 1, rightW - 2, box.Bounds.Top, box.Bounds.Height, pen, fg);
                break;
            }

            case MatrixNode mat:
            {
                foreach (var child in box.Children)
                    DrawLayout(ctx, child, fg);
                DrawStretchyDelimiter(ctx, mat.OpenDelimiter, box.Bounds.X + 1, 10, box.Bounds.Top, box.Bounds.Height, pen, fg);
                DrawStretchyDelimiter(ctx, mat.CloseDelimiter, box.Bounds.Right - 11, 10, box.Bounds.Top, box.Bounds.Height, pen, fg);
                break;
            }

            case AccentNode acc:
            {
                var baseBox = box.Children[0];
                DrawLayout(ctx, baseBox, fg);
                double yPos = acc.IsUnder ? baseBox.Bounds.Bottom + 3 : baseBox.Bounds.Top - 4;
                if (acc.AccentChar == "¯")
                {
                    ctx.DrawLine(pen, new Point(baseBox.Bounds.X, yPos), new Point(baseBox.Bounds.Right, yPos));
                }
                else
                {
                    var ft = CreateFormattedText(acc.AccentChar, BaseFontSize * 0.7, TokenKind.Operator, fg);
                    ctx.DrawText(ft, new Point(baseBox.Bounds.Center.X - ft.Width / 2.0, yPos - ft.Height * 0.6));
                }
                break;
            }
        }
    }

    private static void DrawStretchyDelimiter(DrawingContext ctx, string delim, double x, double width, double top, double height, Pen pen, IBrush fg)
    {
        if (delim is "|" or "‖")
        {
            double cx = x + width * 0.5;
            ctx.DrawLine(pen, new Point(cx, top + 2), new Point(cx, top + height - 2));
            if (delim == "‖")
                ctx.DrawLine(pen, new Point(cx + 4, top + 2), new Point(cx + 4, top + height - 2));
            return;
        }

        if (delim is "[" or "]")
        {
            double dir = delim == "[" ? Math.Min(6, width * 0.6) : -Math.Min(6, width * 0.6);
            double vx = delim == "[" ? x + 2 : x + width - 2;
            var geo = new StreamGeometry();
            using (var g = geo.Open())
            {
                g.BeginFigure(new Point(vx + dir, top + 2), false);
                g.LineTo(new Point(vx, top + 2));
                g.LineTo(new Point(vx, top + height - 2));
                g.LineTo(new Point(vx + dir, top + height - 2));
            }
            ctx.DrawGeometry(null, pen, geo);
            return;
        }

        if (delim is "(" or ")")
        {
            double yTop = top + 2;
            double yBot = top + height - 2;
            double span = Math.Max(6, yBot - yTop);
            double bellyThick = Math.Max(1.6, Math.Min(3.4, span * 0.045));
            double tipOffset = Math.Max(0.35, bellyThick * 0.20);
            double lx = x + 1;
            double rx = x + Math.Max(6, width) - 1;
            double curveW = Math.Max(4, rx - lx);

            var geo = new StreamGeometry();
            using (var g = geo.Open())
            {
                if (delim == "(")
                {
                    double outerCtrlX = lx - curveW / 3.0;
                    double innerCtrlX = outerCtrlX + bellyThick * 1.3333;
                    g.BeginFigure(new Point(rx, yTop), true);
                    g.CubicBezierTo(new Point(outerCtrlX, yTop + span * 0.08), new Point(outerCtrlX, yBot - span * 0.08), new Point(rx, yBot));
                    g.LineTo(new Point(rx, yBot - tipOffset));
                    g.CubicBezierTo(new Point(innerCtrlX, yBot - span * 0.14), new Point(innerCtrlX, yTop + span * 0.14), new Point(rx, yTop + tipOffset));
                    g.EndFigure(true);
                }
                else
                {
                    double outerCtrlX = rx + curveW / 3.0;
                    double innerCtrlX = outerCtrlX - bellyThick * 1.3333;
                    g.BeginFigure(new Point(lx, yTop), true);
                    g.CubicBezierTo(new Point(outerCtrlX, yTop + span * 0.08), new Point(outerCtrlX, yBot - span * 0.08), new Point(lx, yBot));
                    g.LineTo(new Point(lx, yBot - tipOffset));
                    g.CubicBezierTo(new Point(innerCtrlX, yBot - span * 0.14), new Point(innerCtrlX, yTop + span * 0.14), new Point(lx, yTop + tipOffset));
                    g.EndFigure(true);
                }
            }
            ctx.DrawGeometry(fg, null, geo);
            return;
        }

        var ft = CreateFormattedText(delim, Math.Max(18, height * 0.85), TokenKind.Operator, fg);
        ctx.DrawText(ft, new Point(x, top + (height - ft.Height) / 2.0));
    }

    private static bool HasFollowingSibling(EditorMathNode node)
    {
        if (node.Parent is not RowNode parent)
            return false;
        int idx = parent.Children.IndexOf(node);
        return idx >= 0 && idx < parent.Children.Count - 1;
    }

    private double EstimateScale(LayoutBox box)
    {
        double scale = 1.0;
        var prev = box.Node;
        var curr = box.Node.Parent;
        while (curr is not null)
        {
            if (curr is FractionNode) scale *= 0.95;
            else if (curr is ScriptNode s && !ReferenceEquals(s.Base, prev)) scale *= 0.62;
            else if (curr is RadicalNode rad && ReferenceEquals(rad.Index, prev)) scale *= 0.58;
            prev = curr;
            curr = curr.Parent;
        }
        return Math.Max(0.45, scale);
    }

    private static bool IsComplexScriptOrCombining(char ch)
    {
        if (ch is >= '\u0900' and <= '\u0DFF')
            return true;

        return CharUnicodeInfo.GetUnicodeCategory(ch) is
            UnicodeCategory.NonSpacingMark or
            UnicodeCategory.SpacingCombiningMark or
            UnicodeCategory.EnclosingMark;
    }

    private static FormattedText CreateFormattedText(TokenNode tok, double fontSize, IBrush brush)
    {
        var fontStyle = tok.IsItalic switch
        {
            true => FontStyle.Italic,
            false => FontStyle.Normal,
            null => tok.Style switch
            {
                EditorStyleKind.Variable or EditorStyleKind.GreekSymbol => FontStyle.Italic,
                EditorStyleKind.Math when tok.Kind == TokenKind.Identifier => FontStyle.Italic,
                _ => FontStyle.Normal
            }
        };

        var fontWeight = tok.IsBold switch
        {
            true => FontWeight.Bold,
            false => FontWeight.Normal,
            null => tok.Style == EditorStyleKind.VectorMatrix
                ? FontWeight.Bold
                : FontWeight.Normal
        };

        string resolvedFont;
        if (!string.IsNullOrWhiteSpace(tok.FontFamily))
        {
            resolvedFont = tok.FontFamily;
        }
        else if (tok.Text.Any(c => c is >= '\u0980' and <= '\u09FF'))
        {
            resolvedFont = "Nirmala UI";
        }
        else if (tok.Kind == TokenKind.Text)
        {
            resolvedFont = "Times New Roman";
        }
        else if (tok.Kind == TokenKind.Operator || tok.Text.Any(c => c is >= '\u2190' and <= '\u2BFF'))
        {
            resolvedFont = "Cambria Math";
        }
        else
        {
            resolvedFont = "Times New Roman";
        }

        string displayText = tok.Kind == TokenKind.Operator && tok.Text == "-"
            ? "\u2212"
            : tok.Text;

        var typeface = new Typeface(resolvedFont, fontStyle, fontWeight);

        return new FormattedText(displayText, CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, typeface, fontSize, brush);
    }

    private static FormattedText CreateFormattedText(string text, double fontSize, TokenKind kind, IBrush brush)
    {
        var typeface = (kind == TokenKind.Operator || text.Any(c => c is >= '\u2190' and <= '\u2BFF'))
            ? SymbolTypeface
            : kind switch
            {
                TokenKind.Identifier => MathItalicTypeface,
                TokenKind.Function => MathTypeface,
                _ => MathTypeface
            };
        string displayText = kind == TokenKind.Operator && text == "-" ? "\u2212" : text;
        return new FormattedText(displayText, CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, typeface, fontSize, brush);
    }

    private bool HitTestRow(LayoutBox box, Point pt, out RowNode row, out int index, out int charOffset)
    {
        foreach (var child in box.Children)
        {
            if (child.Bounds.Contains(pt) && HitTestRow(child, pt, out row, out index, out charOffset))
                return true;
        }

        if (box.Node is RowNode r && box.Bounds.Inflate(8).Contains(pt))
        {
            row = r;
            index = r.Children.Count;
            charOffset = 0;

            for (int i = 0; i < r.Children.Count && i < box.Children.Count; i++)
            {
                if (r.Children[i] is TokenNode tok && tok.Text.Length > 1 && box.Children[i].Bounds.Contains(pt))
                {
                    var childBox = box.Children[i];
                    double fs = EffectiveTokenFontSize(tok, BaseFontSize * EstimateScale(childBox));
                    double bestDist = double.MaxValue;
                    int bestChar = 0;
                    for (int k = 0; k <= tok.Text.Length; k++)
                    {
                        var prefixTok = new TokenNode(
                            tok.Text[..k],
                            tok.Kind,
                            tok.FontFamily,
                            tok.Style,
                            tok.Size,
                            tok.FontSizePt,
                            tok.IsBold,
                            tok.IsItalic);
                        double w = k == 0 ? 0 : CreateFormattedText(prefixTok, fs, Brushes.Black).WidthIncludingTrailingWhitespace;
                        double d = Math.Abs(pt.X - (childBox.Bounds.X + w));
                        if (d < bestDist)
                        {
                            bestDist = d;
                            bestChar = k;
                        }
                    }

                    if (bestChar >= tok.Text.Length)
                    {
                        index = i + 1;
                        charOffset = 0;
                    }
                    else
                    {
                        index = i;
                        charOffset = bestChar;
                    }
                    return true;
                }
            }

            if (box.CaretPositions is not null && box.CaretPositions.Count > 0)
            {
                double bestDist = double.MaxValue;
                foreach (var (idx, cx) in box.CaretPositions)
                {
                    double d = Math.Abs(pt.X - cx);
                    if (d < bestDist)
                    {
                        bestDist = d;
                        index = idx;
                    }
                }
            }
            return true;
        }

        row = null!;
        index = 0;
        charOffset = 0;
        return false;
    }
}
