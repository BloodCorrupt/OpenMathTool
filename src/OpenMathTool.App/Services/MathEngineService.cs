using System.Text;
using System.Xml.Linq;
using OpenMathTool.App.Models;
using OpenMathTool.Core.Ast;
using OpenMathTool.Core.Converters;
using OpenMathTool.Core.Mtef;

namespace OpenMathTool.App.Services;

public sealed class MathEngineService : IMathEngineService
{
    public string ToLatex(RowNode root)
        => LatexConverter.ToLatex(ToCoreNode(root));

    public RowNode FromLatex(string latex)
        => ToEditorRow(LatexConverter.FromLatex(latex ?? string.Empty));

    public string ToMathMl(RowNode root)
        => MathMlConverter.ToMathMl(ToCoreNode(root));

    public RowNode FromMathMl(string mathMl)
        => ToEditorRow(MathMlConverter.FromMathMl(mathMl ?? string.Empty));

    public string ToOmml(RowNode root)
        => OmmlConverter.ToOmml(ToCoreNode(root));

    public RowNode FromOmml(string omml)
        => ToEditorRow(OmmlConverter.FromOmml(omml ?? string.Empty));

    public string ToSvg(RowNode root, bool darkTheme = false)
    {
        var color = darkTheme ? "#F3F4F6" : "#111827";
        return SvgMathConverter.ToSvg(ToCoreNode(root), embedMetadata: true, color: color);
    }

    public RowNode FromSvg(string svg)
        => ToEditorRow(SvgMathConverter.FromSvg(svg ?? string.Empty));

    public byte[] ToMtef(RowNode root)
        => MtefConverter.ToBytes(ToCoreNode(root), includeOleHeader: true);

    public RowNode FromMtef(byte[] mtefBytes)
    {
        if (mtefBytes is null || mtefBytes.Length == 0)
            return new RowNode();

        if (OleCompoundFileReader.IsOleCompoundFile(mtefBytes))
        {
            var nativeBytes = OleCompoundFileReader.TryExtractEquationNative(mtefBytes);
            if (nativeBytes is not null)
                return ToEditorRow(MtefConverter.FromBytes(nativeBytes));
        }

        return ToEditorRow(MtefConverter.FromBytes(mtefBytes));
    }

    public RowNode LoadFile(string path)
    {
        var ext = Path.GetExtension(path).ToLowerInvariant();
        if (ext is ".mtef" or ".bin")
            return FromMtef(File.ReadAllBytes(path));

        var content = File.ReadAllText(path, Encoding.UTF8);
        if (ext == ".xml" && (content.Contains("oMath", StringComparison.Ordinal) || content.Contains("pkg:package", StringComparison.Ordinal)))
        {
            var detected = TryLoadWordOpenXml(content);
            if (detected is not null)
                return detected;
        }

        return ext switch
        {
            ".mml" or ".mathml" => FromMathMl(content),
            ".omml" or ".xml" => content.Contains("<math", StringComparison.OrdinalIgnoreCase)
                ? FromMathMl(content)
                : FromOmml(content),
            ".svg" => FromSvg(content),
            ".tex" => FromLatex(content),
            ".omtx" => LoadOmtx(content),
            _ => FromLatex(content)
        };
    }

    private RowNode? TryLoadWordOpenXml(string xml)
    {
        try
        {
            var doc = XDocument.Parse(xml);
            var omath = doc.Descendants().FirstOrDefault(e => e.Name.LocalName == "oMath");
            if (omath is not null)
                return FromOmml(omath.ToString(SaveOptions.None));

            // Check for embedded MathType OLE binaryData in WordOpenXML FlatOPC
            foreach (var bin in doc.Descendants().Where(e => e.Name.LocalName == "binaryData"))
            {
                var partName = bin.Parent?.Attributes().FirstOrDefault(a => a.Name.LocalName == "name")?.Value ?? string.Empty;
                if (partName.EndsWith(".bin", StringComparison.OrdinalIgnoreCase))
                {
                    var raw = Convert.FromBase64String(bin.Value);
                    var mtef = OpenMathTool.Core.Mtef.OleCompoundFileReader.IsOleCompoundFile(raw)
                        ? OpenMathTool.Core.Mtef.OleCompoundFileReader.TryExtractEquationNative(raw)
                        : raw;
                    if (mtef is not null)
                        return FromMtef(mtef);
                }
                else if (partName.EndsWith(".svg", StringComparison.OrdinalIgnoreCase))
                {
                    var svg = Encoding.UTF8.GetString(Convert.FromBase64String(bin.Value));
                    return FromSvg(svg);
                }
            }
        }
        catch { }
        return null;
    }

    public void SaveFile(string path, RowNode root, string? formatOverride = null)
    {
        var format = (formatOverride ?? Path.GetExtension(path).TrimStart('.')).ToLowerInvariant();
        if (format == "mtef")
        {
            File.WriteAllBytes(path, ToMtef(root));
            return;
        }

        var content = format switch
        {
            "omml" => ToOmml(root),
            "wordxml" => WordCliRunner.WrapOmmlInWordDocument(XElement.Parse(ToOmml(root))),
            "wordxml-display" => WordCliRunner.WrapOmmlInWordDocument(XElement.Parse(ToOmml(root)), isDisplay: true),
            "mathtype-ole" => WordCliRunner.WrapMathTypeOleInWordDocument(ToCoreNode(root)),
            "mathtype-ole-display" => WordCliRunner.WrapMathTypeOleInWordDocument(ToCoreNode(root), isDisplay: true),
            "mml" or "mathml" => ToMathMl(root),
            "svg" => ToSvg(root),
            "tex" or "latex" => ToLatex(root),
            "omtx" => SaveOmtx(root),
            _ => ToOmml(root)
        };
        File.WriteAllText(path, content, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
    }

    private RowNode LoadOmtx(string content)
    {
        try
        {
            var doc = XDocument.Parse(content);
            var math = doc.Root?.Descendants().FirstOrDefault(e => e.Name.LocalName == "math");
            if (math is not null)
                return FromMathMl(math.ToString(SaveOptions.None));
            var latex = doc.Root?.Element("latex")?.Value;
            if (!string.IsNullOrWhiteSpace(latex))
                return FromLatex(latex);
        }
        catch { }
        return new RowNode();
    }

    private string SaveOmtx(RowNode root)
    {
        var doc = new XElement("openmathtool",
            new XAttribute("version", "1.0"),
            new XElement("latex", ToLatex(root)),
            XElement.Parse(ToMathMl(root)),
            XElement.Parse(ToOmml(root)));
        return doc.ToString(SaveOptions.None);
    }

    private static MathNode ToCoreNode(EditorMathNode node) => node switch
    {
        RowNode r => new MathRowNode(r.Children.Select(ToCoreNode).ToArray()),
        TokenNode t => t.Kind switch
        {
            TokenKind.Number => new MathNumberNode(t.Text, t.FontFamily, MapStyle(t.Style), MapSize(t.Size), t.FontSizePt),
            TokenKind.Operator => new MathOperatorNode(t.Text, OperatorForm.Infix, t.FontFamily, MapStyle(t.Style), MapSize(t.Size), t.FontSizePt),
            TokenKind.Text => new MathTextNode(t.Text, t.IsBold ?? false, t.IsItalic ?? false, t.FontFamily, MapStyle(t.Style), MapSize(t.Size), t.FontSizePt),
            TokenKind.Function => new MathIdentifierNode(t.Text, MathVariant.Normal, t.FontFamily, MapStyle(t.Style), MapSize(t.Size), t.FontSizePt),
            TokenKind.Symbol => new MathOperatorNode(t.Text, OperatorForm.Infix, t.FontFamily, MapStyle(t.Style), MapSize(t.Size), t.FontSizePt),
            _ => new MathIdentifierNode(t.Text, MathVariant.Italic, t.FontFamily, MapStyle(t.Style), MapSize(t.Size), t.FontSizePt)
        },
        FractionNode f => new MathFractionNode(ToCoreNode(f.Numerator), ToCoreNode(f.Denominator), f.IsBevelled),
        RadicalNode rad => new MathRadicalNode(ToCoreNode(rad.Radicand), rad.Index is not null ? ToCoreNode(rad.Index) : null),
        ScriptNode s => new MathScriptNode(
            ToCoreNode(s.Base),
            s.Subscript is not null ? ToCoreNode(s.Subscript) : null,
            s.Superscript is not null ? ToCoreNode(s.Superscript) : null),
        LargeOpNode op => new MathLargeOpNode(
            MapLargeOpKind(op.OperatorSymbol),
            op.OperatorSymbol,
            op.LowerLimit is not null ? ToCoreNode(op.LowerLimit) : null,
            op.UpperLimit is not null ? ToCoreNode(op.UpperLimit) : null,
            op.Body.Children.Count > 0 ? ToCoreNode(op.Body) : null),
        FenceNode fn => new MathFenceNode(ToCoreNode(fn.Content), fn.OpenDelimiter, fn.CloseDelimiter),
        MatrixNode mat => BuildCoreMatrix(mat),
        AccentNode acc => new MathAccentNode(ToCoreNode(acc.Base), MapAccentKind(acc.AccentChar, acc.IsUnder), acc.AccentChar),
        _ => new MathRowNode()
    };

    private static MathNode BuildCoreMatrix(MatrixNode mat)
    {
        var rows = new List<IReadOnlyList<MathNode>>(mat.Rows);
        for (int r = 0; r < mat.Rows; r++)
        {
            var cols = new List<MathNode>(mat.Columns);
            for (int c = 0; c < mat.Columns; c++)
                cols.Add(ToCoreNode(mat.GetCell(r, c)));
            rows.Add(cols);
        }
        var coreMat = new MathMatrixNode(rows);
        if (!string.IsNullOrEmpty(mat.OpenDelimiter) || !string.IsNullOrEmpty(mat.CloseDelimiter))
            return new MathFenceNode(coreMat, mat.OpenDelimiter, mat.CloseDelimiter);
        return coreMat;
    }

    private static LargeOpKind MapLargeOpKind(string symbol) => symbol switch
    {
        "∑" => LargeOpKind.Sum,
        "∏" => LargeOpKind.Product,
        "∫" => LargeOpKind.Integral,
        "∬" => LargeOpKind.DoubleIntegral,
        "∮" => LargeOpKind.ContourIntegral,
        "⋃" => LargeOpKind.Union,
        "⋂" => LargeOpKind.Intersection,
        "lim" => LargeOpKind.Limit,
        _ => LargeOpKind.Custom
    };

    private static AccentKind MapAccentKind(string accent, bool isUnder) => accent switch
    {
        "^" => AccentKind.Hat,
        "˜" => AccentKind.Tilde,
        "¯" => isUnder ? AccentKind.Underline : AccentKind.Overline,
        "→" => isUnder ? AccentKind.UnderArrow : AccentKind.Vec,
        "˙" => AccentKind.Dot,
        "¨" => AccentKind.DoubleDot,
        _ => isUnder ? AccentKind.UnderCustom : AccentKind.OverCustom
    };

    private static RowNode ToEditorRow(MathNode node)
    {
        if (node is MathRowNode r)
        {
            var row = new RowNode();
            foreach (var child in r.Children)
                row.AddChild(ToEditorNode(child));
            return row;
        }
        var wrapper = new RowNode();
        wrapper.AddChild(ToEditorNode(node));
        return wrapper;
    }

    private static EditorMathNode ToEditorNode(MathNode node) => node switch
    {
        MathRowNode r => ToEditorRow(r),
        MathIdentifierNode id => new TokenNode(id.Text, id.Variant == MathVariant.Normal ? TokenKind.Function : TokenKind.Identifier, id.FontFamily, MapEditorStyle(id.Style ?? MathStyleKind.Math), MapEditorSize(id.Size), id.FontSizePt),
        MathNumberNode num => new TokenNode(num.Text, TokenKind.Number, num.FontFamily, MapEditorStyle(num.Style ?? MathStyleKind.Math), MapEditorSize(num.Size), num.FontSizePt),
        MathOperatorNode op => new TokenNode(op.Text, TokenKind.Operator, op.FontFamily, MapEditorStyle(op.Style ?? MathStyleKind.Math), MapEditorSize(op.Size), op.FontSizePt),
        MathTextNode txt => new TokenNode(txt.Text, TokenKind.Text, txt.FontFamily, MapEditorStyle(txt.Style), MapEditorSize(txt.Size), txt.FontSizePt, txt.IsBold, txt.IsItalic),
        MathSpaceNode => new TokenNode(" ", TokenKind.Text),
        MathFractionNode f => CreateFraction(f),
        MathRadicalNode rad => CreateRadical(rad),
        MathScriptNode s => CreateScript(s),
        MathLargeOpNode op => CreateLargeOp(op),
        MathFenceNode fn when fn.Content is MathMatrixNode mat => CreateMatrix(mat, fn.OpenDelimiter, fn.CloseDelimiter),
        MathFenceNode fn => CreateFence(fn),
        MathMatrixNode mat => CreateMatrix(mat, "(", ")"),
        MathAccentNode acc => CreateAccent(acc),
        _ => new TokenNode(string.Empty, TokenKind.Text)
    };

    private static FractionNode CreateFraction(MathFractionNode f)
    {
        var node = new FractionNode(f.IsBeveled);
        CopyInto(ToEditorNode(f.Numerator), node.Numerator);
        CopyInto(ToEditorNode(f.Denominator), node.Denominator);
        return node;
    }

    private static RadicalNode CreateRadical(MathRadicalNode rad)
    {
        var node = new RadicalNode(rad.Index is not null);
        if (rad.Index is not null && node.Index is not null)
            CopyInto(ToEditorNode(rad.Index), node.Index);
        CopyInto(ToEditorNode(rad.Radicand), node.Radicand);
        return node;
    }

    private static ScriptNode CreateScript(MathScriptNode s)
    {
        var node = new ScriptNode(s.Subscript is not null, s.Superscript is not null);
        CopyInto(ToEditorNode(s.Base), node.Base);
        if (s.Subscript is not null && node.Subscript is not null)
            CopyInto(ToEditorNode(s.Subscript), node.Subscript);
        if (s.Superscript is not null && node.Superscript is not null)
            CopyInto(ToEditorNode(s.Superscript), node.Superscript);
        return node;
    }

    private static LargeOpNode CreateLargeOp(MathLargeOpNode op)
    {
        var node = new LargeOpNode(op.OperatorSymbol, op.LowerLimit is not null, op.UpperLimit is not null);
        if (op.LowerLimit is not null && node.LowerLimit is not null)
            CopyInto(ToEditorNode(op.LowerLimit), node.LowerLimit);
        if (op.UpperLimit is not null && node.UpperLimit is not null)
            CopyInto(ToEditorNode(op.UpperLimit), node.UpperLimit);
        if (op.Body is not null)
            CopyInto(ToEditorNode(op.Body), node.Body);
        return node;
    }

    private static FenceNode CreateFence(MathFenceNode fn)
    {
        var node = new FenceNode(fn.OpenDelimiter, fn.CloseDelimiter);
        CopyInto(ToEditorNode(fn.Content), node.Content);
        return node;
    }

    private static MatrixNode CreateMatrix(MathMatrixNode mat, string open, string close)
    {
        var node = new MatrixNode(mat.RowCount, mat.ColumnCount, open, close);
        for (int r = 0; r < mat.RowCount; r++)
        {
            for (int c = 0; c < mat.Rows[r].Count; c++)
                CopyInto(ToEditorNode(mat.Rows[r][c]), node.GetCell(r, c));
        }
        return node;
    }

    private static AccentNode CreateAccent(MathAccentNode acc)
    {
        var isUnder = acc.Kind is AccentKind.Underline or AccentKind.UnderBrace or AccentKind.UnderArrow or AccentKind.UnderCustom;
        var ch = acc.Symbol ?? acc.Kind switch
        {
            AccentKind.Hat => "^",
            AccentKind.Tilde => "˜",
            AccentKind.Bar or AccentKind.Overline or AccentKind.Underline => "¯",
            AccentKind.Vec or AccentKind.OverArrow or AccentKind.UnderArrow => "→",
            AccentKind.Dot => "˙",
            AccentKind.DoubleDot => "¨",
            _ => "^"
        };
        var node = new AccentNode(ch, isUnder);
        CopyInto(ToEditorNode(acc.Base), node.Base);
        return node;
    }

    private static MathStyleKind MapStyle(EditorStyleKind s) => s switch
    {
        EditorStyleKind.Math => MathStyleKind.Math,
        EditorStyleKind.Text => MathStyleKind.Text,
        EditorStyleKind.Function => MathStyleKind.Function,
        EditorStyleKind.Variable => MathStyleKind.Variable,
        EditorStyleKind.GreekSymbol => MathStyleKind.GreekSymbol,
        EditorStyleKind.VectorMatrix => MathStyleKind.VectorMatrix,
        EditorStyleKind.User1 => MathStyleKind.User1,
        EditorStyleKind.User2 => MathStyleKind.User2,
        _ => MathStyleKind.Other
    };

    private static EditorStyleKind MapEditorStyle(MathStyleKind s) => s switch
    {
        MathStyleKind.Math => EditorStyleKind.Math,
        MathStyleKind.Text => EditorStyleKind.Text,
        MathStyleKind.Function => EditorStyleKind.Function,
        MathStyleKind.Variable => EditorStyleKind.Variable,
        MathStyleKind.GreekSymbol => EditorStyleKind.GreekSymbol,
        MathStyleKind.VectorMatrix => EditorStyleKind.VectorMatrix,
        MathStyleKind.User1 => EditorStyleKind.User1,
        MathStyleKind.User2 => EditorStyleKind.User2,
        _ => EditorStyleKind.Other
    };

    private static MathSizeKind MapSize(EditorSizeKind s) => s switch
    {
        EditorSizeKind.Full => MathSizeKind.Full,
        EditorSizeKind.Subscript => MathSizeKind.Subscript,
        EditorSizeKind.SubSubscript => MathSizeKind.SubSubscript,
        EditorSizeKind.Symbol => MathSizeKind.Symbol,
        EditorSizeKind.SubSymbol => MathSizeKind.SubSymbol,
        EditorSizeKind.User1 => MathSizeKind.User1,
        EditorSizeKind.User2 => MathSizeKind.User2,
        _ => MathSizeKind.Custom
    };

    private static EditorSizeKind MapEditorSize(MathSizeKind s) => s switch
    {
        MathSizeKind.Full => EditorSizeKind.Full,
        MathSizeKind.Subscript => EditorSizeKind.Subscript,
        MathSizeKind.SubSubscript => EditorSizeKind.SubSubscript,
        MathSizeKind.Symbol => EditorSizeKind.Symbol,
        MathSizeKind.SubSymbol => EditorSizeKind.SubSymbol,
        MathSizeKind.User1 => EditorSizeKind.User1,
        MathSizeKind.User2 => EditorSizeKind.User2,
        _ => EditorSizeKind.Custom
    };

    private static void CopyInto(EditorMathNode source, RowNode target)
    {
        if (source is RowNode r)
        {
            foreach (var c in r.Children)
                target.AddChild(c);
        }
        else
        {
            target.AddChild(source);
        }
    }
}
