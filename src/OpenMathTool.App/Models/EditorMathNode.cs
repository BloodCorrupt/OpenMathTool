namespace OpenMathTool.App.Models;

public enum TokenKind
{
    Identifier,
    Number,
    Operator,
    Symbol,
    Text,
    Function
}

public enum EditorStyleKind
{
    Math,
    Text,
    Function,
    Variable,
    GreekSymbol,
    VectorMatrix,
    User1,
    User2,
    Other
}

public enum EditorSizeKind
{
    Full,
    Subscript,
    SubSubscript,
    Symbol,
    SubSymbol,
    User1,
    User2,
    Custom
}

public abstract class EditorMathNode
{
    public EditorMathNode? Parent { get; set; }

    public abstract IEnumerable<RowNode> GetChildRows();
    public abstract EditorMathNode Clone(EditorMathNode? parent = null);
}

public sealed class RowNode : EditorMathNode
{
    public List<EditorMathNode> Children { get; } = [];

    public override IEnumerable<RowNode> GetChildRows()
    {
        foreach (var child in Children)
        {
            if (child is RowNode r)
            {
                yield return r;
            }
            else
            {
                foreach (var sub in child.GetChildRows())
                    yield return sub;
            }
        }
    }

    public void InsertAt(int index, EditorMathNode node)
    {
        index = Math.Clamp(index, 0, Children.Count);
        node.Parent = this;
        Children.Insert(index, node);
    }

    public void AddChild(EditorMathNode node)
    {
        node.Parent = this;
        Children.Add(node);
    }

    public override EditorMathNode Clone(EditorMathNode? parent = null)
    {
        var copy = new RowNode { Parent = parent };
        foreach (var child in Children)
            copy.Children.Add(child.Clone(copy));
        return copy;
    }
}

public sealed class TokenNode : EditorMathNode
{
    public TokenNode(
        string text,
        TokenKind kind = TokenKind.Identifier,
        string? fontFamily = null,
        EditorStyleKind style = EditorStyleKind.Math,
        EditorSizeKind size = EditorSizeKind.Full,
        double? fontSizePt = null,
        bool? isBold = null,
        bool? isItalic = null)
    {
        Text = text;
        Kind = kind;
        FontFamily = fontFamily;
        Style = style;
        Size = size;
        FontSizePt = fontSizePt;
        IsBold = isBold;
        IsItalic = isItalic;
    }

    public string Text { get; set; }
    public TokenKind Kind { get; set; }
    public string? FontFamily { get; set; }
    public EditorStyleKind Style { get; set; }
    public EditorSizeKind Size { get; set; }
    public double? FontSizePt { get; set; }
    public bool? IsBold { get; set; }
    public bool? IsItalic { get; set; }

    public override IEnumerable<RowNode> GetChildRows() => [];

    public override EditorMathNode Clone(EditorMathNode? parent = null)
        => new TokenNode(Text, Kind, FontFamily, Style, Size, FontSizePt, IsBold, IsItalic) { Parent = parent };
}

public sealed class FractionNode : EditorMathNode
{
    public FractionNode(bool isBevelled = false)
    {
        IsBevelled = isBevelled;
        Numerator = new RowNode { Parent = this };
        Denominator = new RowNode { Parent = this };
    }

    public RowNode Numerator { get; private set; }
    public RowNode Denominator { get; private set; }
    public bool IsBevelled { get; set; }

    public override IEnumerable<RowNode> GetChildRows()
    {
        yield return Numerator;
        yield return Denominator;
    }

    public override EditorMathNode Clone(EditorMathNode? parent = null)
    {
        var copy = new FractionNode(IsBevelled) { Parent = parent };
        copy.Numerator = (RowNode)Numerator.Clone(copy);
        copy.Denominator = (RowNode)Denominator.Clone(copy);
        return copy;
    }
}

public sealed class RadicalNode : EditorMathNode
{
    public RadicalNode(bool hasIndex = false)
    {
        Radicand = new RowNode { Parent = this };
        if (hasIndex)
            Index = new RowNode { Parent = this };
    }

    public RowNode Radicand { get; private set; }
    public RowNode? Index { get; private set; }

    public override IEnumerable<RowNode> GetChildRows()
    {
        if (Index is not null)
            yield return Index;
        yield return Radicand;
    }

    public override EditorMathNode Clone(EditorMathNode? parent = null)
    {
        var copy = new RadicalNode(Index is not null) { Parent = parent };
        copy.Radicand = (RowNode)Radicand.Clone(copy);
        if (Index is not null)
            copy.Index = (RowNode)Index.Clone(copy);
        return copy;
    }
}

public sealed class ScriptNode : EditorMathNode
{
    public ScriptNode(bool hasSubscript, bool hasSuperscript)
    {
        Base = new RowNode { Parent = this };
        if (hasSubscript)
            Subscript = new RowNode { Parent = this };
        if (hasSuperscript)
            Superscript = new RowNode { Parent = this };
    }

    public RowNode Base { get; private set; }
    public RowNode? Subscript { get; private set; }
    public RowNode? Superscript { get; private set; }

    public override IEnumerable<RowNode> GetChildRows()
    {
        yield return Base;
        if (Superscript is not null)
            yield return Superscript;
        if (Subscript is not null)
            yield return Subscript;
    }

    public override EditorMathNode Clone(EditorMathNode? parent = null)
    {
        var copy = new ScriptNode(Subscript is not null, Superscript is not null) { Parent = parent };
        copy.Base = (RowNode)Base.Clone(copy);
        if (Subscript is not null)
            copy.Subscript = (RowNode)Subscript.Clone(copy);
        if (Superscript is not null)
            copy.Superscript = (RowNode)Superscript.Clone(copy);
        return copy;
    }
}

public sealed class LargeOpNode : EditorMathNode
{
    public LargeOpNode(string operatorSymbol, bool hasLowerLimit, bool hasUpperLimit)
    {
        OperatorSymbol = operatorSymbol;
        if (hasLowerLimit)
            LowerLimit = new RowNode { Parent = this };
        if (hasUpperLimit)
            UpperLimit = new RowNode { Parent = this };
        Body = new RowNode { Parent = this };
    }

    public string OperatorSymbol { get; set; }
    public RowNode? LowerLimit { get; private set; }
    public RowNode? UpperLimit { get; private set; }
    public RowNode Body { get; private set; }

    public override IEnumerable<RowNode> GetChildRows()
    {
        if (UpperLimit is not null)
            yield return UpperLimit;
        if (LowerLimit is not null)
            yield return LowerLimit;
        yield return Body;
    }

    public override EditorMathNode Clone(EditorMathNode? parent = null)
    {
        var copy = new LargeOpNode(OperatorSymbol, LowerLimit is not null, UpperLimit is not null) { Parent = parent };
        if (LowerLimit is not null)
            copy.LowerLimit = (RowNode)LowerLimit.Clone(copy);
        if (UpperLimit is not null)
            copy.UpperLimit = (RowNode)UpperLimit.Clone(copy);
        copy.Body = (RowNode)Body.Clone(copy);
        return copy;
    }
}

public sealed class FenceNode : EditorMathNode
{
    public FenceNode(string openDelimiter = "(", string closeDelimiter = ")")
    {
        OpenDelimiter = openDelimiter;
        CloseDelimiter = closeDelimiter;
        Content = new RowNode { Parent = this };
    }

    public string OpenDelimiter { get; set; }
    public string CloseDelimiter { get; set; }
    public RowNode Content { get; private set; }

    public override IEnumerable<RowNode> GetChildRows()
    {
        yield return Content;
    }

    public override EditorMathNode Clone(EditorMathNode? parent = null)
    {
        var copy = new FenceNode(OpenDelimiter, CloseDelimiter) { Parent = parent };
        copy.Content = (RowNode)Content.Clone(copy);
        return copy;
    }
}

public sealed class MatrixNode : EditorMathNode
{
    public MatrixNode(int rows, int columns, string openDelimiter = "(", string closeDelimiter = ")")
    {
        Rows = Math.Max(1, rows);
        Columns = Math.Max(1, columns);
        OpenDelimiter = openDelimiter;
        CloseDelimiter = closeDelimiter;
        Cells = new List<RowNode>(Rows * Columns);
        for (int i = 0; i < Rows * Columns; i++)
            Cells.Add(new RowNode { Parent = this });
    }

    public int Rows { get; set; }
    public int Columns { get; set; }
    public string OpenDelimiter { get; set; }
    public string CloseDelimiter { get; set; }
    public List<RowNode> Cells { get; }

    public RowNode GetCell(int r, int c) => Cells[r * Columns + c];

    public override IEnumerable<RowNode> GetChildRows() => Cells;

    public override EditorMathNode Clone(EditorMathNode? parent = null)
    {
        var copy = new MatrixNode(Rows, Columns, OpenDelimiter, CloseDelimiter) { Parent = parent };
        for (int i = 0; i < Cells.Count; i++)
            copy.Cells[i] = (RowNode)Cells[i].Clone(copy);
        return copy;
    }
}

public sealed class AccentNode : EditorMathNode
{
    public AccentNode(string accentChar, bool isUnder = false)
    {
        AccentChar = accentChar;
        IsUnder = isUnder;
        Base = new RowNode { Parent = this };
    }

    public string AccentChar { get; set; }
    public bool IsUnder { get; set; }
    public RowNode Base { get; private set; }

    public override IEnumerable<RowNode> GetChildRows()
    {
        yield return Base;
    }

    public override EditorMathNode Clone(EditorMathNode? parent = null)
    {
        var copy = new AccentNode(AccentChar, IsUnder) { Parent = parent };
        copy.Base = (RowNode)Base.Clone(copy);
        return copy;
    }
}
