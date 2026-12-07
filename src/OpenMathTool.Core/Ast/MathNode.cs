namespace OpenMathTool.Core.Ast;

/// <summary>
/// Typography variant for math identifiers.
/// </summary>
public enum MathVariant
{
    Normal,
    Italic,
    Bold,
    BoldItalic,
    Script,
    Fraktur,
    DoubleStruck,
    SansSerif,
    Monospace
}

/// <summary>
/// Kind of large n-ary operator.
/// </summary>
public enum LargeOpKind
{
    Sum,
    Product,
    Coproduct,
    Integral,
    DoubleIntegral,
    TripleIntegral,
    ContourIntegral,
    Union,
    Intersection,
    Limit,
    Custom
}

/// <summary>
/// Operator syntactic form.
/// </summary>
public enum OperatorForm
{
    Infix,
    Prefix,
    Postfix
}

/// <summary>
/// Horizontal alignment for matrix columns.
/// </summary>
public enum MatrixAlignment
{
    Center,
    Left,
    Right
}

/// <summary>
/// Kind of accent, overline, underline, or over/under embellishment.
/// </summary>
public enum AccentKind
{
    Hat,
    Tilde,
    Bar,
    Overline,
    Underline,
    Vec,
    Dot,
    DoubleDot,
    TripleDot,
    OverBrace,
    UnderBrace,
    OverArrow,
    UnderArrow,
    OverCustom,
    UnderCustom
}

/// <summary>
/// Spacing width kinds.
/// </summary>
public enum SpaceKind
{
    NegativeThin,
    Thin,
    Medium,
    Thick,
    Quad,
    DoubleQuad
}

/// <summary>
/// MathType 1:1 style classification for runs and characters.
/// </summary>
public enum MathStyleKind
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

/// <summary>
/// MathType 1:1 size classification for runs and characters.
/// </summary>
public enum MathSizeKind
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

/// <summary>
/// Base class for all nodes in the unified OpenMathTool Math AST.
/// </summary>
public abstract record MathNode
{
    /// <summary>
    /// Creates a row node from the given children.
    /// </summary>
    public static MathRowNode Row(params MathNode[] children) => new(children);

    /// <summary>
    /// Creates a fraction node.
    /// </summary>
    public static MathFractionNode Fraction(MathNode numerator, MathNode denominator, bool isBeveled = false, bool hasBar = true)
        => new(numerator, denominator, isBeveled, hasBar);

    /// <summary>
    /// Creates a radical (square root or n-th root) node.
    /// </summary>
    public static MathRadicalNode Radical(MathNode radicand, MathNode? index = null)
        => new(radicand, index);

    /// <summary>
    /// Creates a subscript node.
    /// </summary>
    public static MathScriptNode Sub(MathNode @base, MathNode subscript)
        => new(@base, Subscript: subscript);

    /// <summary>
    /// Creates a superscript node.
    /// </summary>
    public static MathScriptNode Sup(MathNode @base, MathNode superscript)
        => new(@base, Superscript: superscript);

    /// <summary>
    /// Creates a combined subscript/superscript node.
    /// </summary>
    public static MathScriptNode SubSup(MathNode @base, MathNode subscript, MathNode superscript)
        => new(@base, Subscript: subscript, Superscript: superscript);

    /// <summary>
    /// Creates an identifier node.
    /// </summary>
    public static MathIdentifierNode Id(string text, MathVariant variant = MathVariant.Italic)
        => new(text, variant);

    /// <summary>
    /// Creates a number node.
    /// </summary>
    public static MathNumberNode Num(string text) => new(text);

    /// <summary>
    /// Creates an operator node.
    /// </summary>
    public static MathOperatorNode Op(string text, OperatorForm form = OperatorForm.Infix)
        => new(text, form);

    /// <summary>
    /// Creates a plain text node.
    /// </summary>
    public static MathTextNode PlainText(
        string text,
        bool isBold = false,
        bool isItalic = false,
        string? fontFamily = null,
        MathStyleKind style = MathStyleKind.Text,
        MathSizeKind size = MathSizeKind.Full,
        double? fontSizePt = null)
        => new(text, isBold, isItalic, fontFamily, style, size, fontSizePt);

    /// <summary>
    /// Creates a fenced/delimited expression node.
    /// </summary>
    public static MathFenceNode Fence(MathNode content, string open = "(", string close = ")")
        => new(content, open, close);
}

/// <summary>
/// A horizontal sequence of math nodes (also serves as the root equation container or slot).
/// </summary>
public sealed record MathRowNode(IReadOnlyList<MathNode> Children) : MathNode
{
    public MathRowNode() : this(Array.Empty<MathNode>()) { }

    public bool Equals(MathRowNode? other)
        => other is not null && Children.SequenceEqual(other.Children);

    public override int GetHashCode()
    {
        var hash = new HashCode();
        foreach (var child in Children)
            hash.Add(child);
        return hash.ToHashCode();
    }
}

/// <summary>
/// A fraction or binomial (when HasBar is false).
/// </summary>
public sealed record MathFractionNode(
    MathNode Numerator,
    MathNode Denominator,
    bool IsBeveled = false,
    bool HasBar = true) : MathNode;

/// <summary>
/// A square root (Index is null) or n-th root.
/// </summary>
public sealed record MathRadicalNode(
    MathNode Radicand,
    MathNode? Index = null) : MathNode;

/// <summary>
/// A subscript, superscript, or combined sub-superscript expression.
/// </summary>
public sealed record MathScriptNode(
    MathNode Base,
    MathNode? Subscript = null,
    MathNode? Superscript = null,
    bool IsPreScript = false) : MathNode;

/// <summary>
/// A large n-ary operator such as integral, sum, product, or union with optional limits and body.
/// </summary>
public sealed record MathLargeOpNode(
    LargeOpKind Kind,
    string OperatorSymbol,
    MathNode? LowerLimit = null,
    MathNode? UpperLimit = null,
    MathNode? Body = null,
    bool LimitsAboveBelow = false) : MathNode
{
    public static string DefaultSymbol(LargeOpKind kind) => kind switch
    {
        LargeOpKind.Sum => "\u2211",
        LargeOpKind.Product => "\u220F",
        LargeOpKind.Coproduct => "\u2210",
        LargeOpKind.Integral => "\u222B",
        LargeOpKind.DoubleIntegral => "\u222C",
        LargeOpKind.TripleIntegral => "\u222D",
        LargeOpKind.ContourIntegral => "\u222E",
        LargeOpKind.Union => "\u22C3",
        LargeOpKind.Intersection => "\u22C2",
        LargeOpKind.Limit => "lim",
        _ => "\u2211"
    };
}

/// <summary>
/// A 2D matrix or array of math cells.
/// </summary>
public sealed record MathMatrixNode(
    IReadOnlyList<IReadOnlyList<MathNode>> Rows,
    MatrixAlignment Alignment = MatrixAlignment.Center) : MathNode
{
    public int RowCount => Rows.Count;
    public int ColumnCount => Rows.Count > 0 ? Rows.Max(r => r.Count) : 0;

    public bool Equals(MathMatrixNode? other)
    {
        if (other is null || Alignment != other.Alignment || Rows.Count != other.Rows.Count)
            return false;
        for (int i = 0; i < Rows.Count; i++)
        {
            if (!Rows[i].SequenceEqual(other.Rows[i]))
                return false;
        }
        return true;
    }

    public override int GetHashCode()
    {
        var hash = new HashCode();
        hash.Add(Alignment);
        foreach (var row in Rows)
            foreach (var cell in row)
                hash.Add(cell);
        return hash.ToHashCode();
    }
}

/// <summary>
/// A delimited (fenced) expression such as parentheses, brackets, braces, or absolute value bars.
/// </summary>
public sealed record MathFenceNode(
    MathNode Content,
    string OpenDelimiter = "(",
    string CloseDelimiter = ")",
    IReadOnlyList<string>? Separators = null) : MathNode
{
    public bool Equals(MathFenceNode? other)
    {
        if (other is null) return false;
        if (!Equals(Content, other.Content) || OpenDelimiter != other.OpenDelimiter || CloseDelimiter != other.CloseDelimiter)
            return false;
        if (Separators is null && other.Separators is null) return true;
        if (Separators is null || other.Separators is null) return false;
        return Separators.SequenceEqual(other.Separators);
    }

    public override int GetHashCode()
    {
        var hash = new HashCode();
        hash.Add(Content);
        hash.Add(OpenDelimiter);
        hash.Add(CloseDelimiter);
        if (Separators is not null)
            foreach (var s in Separators)
                hash.Add(s);
        return hash.ToHashCode();
    }
}

/// <summary>
/// An accented, overlined, underlined, or over/under-labeled expression.
/// </summary>
public sealed record MathAccentNode(
    MathNode Base,
    AccentKind Kind,
    string? Symbol = null,
    MathNode? Label = null) : MathNode;

/// <summary>
/// A mathematical identifier (variable or function name).
/// </summary>
public sealed record MathIdentifierNode(
    string Text,
    MathVariant Variant = MathVariant.Italic,
    string? FontFamily = null,
    MathStyleKind? Style = null,
    MathSizeKind Size = MathSizeKind.Full,
    double? FontSizePt = null) : MathNode;

/// <summary>
/// A numeric literal.
/// </summary>
public sealed record MathNumberNode(
    string Text,
    string? FontFamily = null,
    MathStyleKind? Style = null,
    MathSizeKind Size = MathSizeKind.Full,
    double? FontSizePt = null) : MathNode;

/// <summary>
/// A mathematical operator or relation symbol.
/// </summary>
public sealed record MathOperatorNode(
    string Text,
    OperatorForm Form = OperatorForm.Infix,
    string? FontFamily = null,
    MathStyleKind? Style = null,
    MathSizeKind Size = MathSizeKind.Full,
    double? FontSizePt = null) : MathNode;

/// <summary>
/// Plain text inside a math expression.
/// </summary>
public sealed record MathTextNode(
    string Text,
    bool IsBold = false,
    bool IsItalic = false,
    string? FontFamily = null,
    MathStyleKind Style = MathStyleKind.Text,
    MathSizeKind Size = MathSizeKind.Full,
    double? FontSizePt = null) : MathNode;

/// <summary>
/// Explicit horizontal whitespace in math mode.
/// </summary>
public sealed record MathSpaceNode(SpaceKind Kind = SpaceKind.Medium) : MathNode;
