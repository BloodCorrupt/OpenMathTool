using OpenMathTool.Core.Ast;
using OpenMathTool.Core.Converters;
using Xunit;

namespace OpenMathTool.Core.Tests;

public class ConverterRoundTripTests
{
    [Fact]
    public void Latex_ToAst_ToMathMl_ToAst_RoundTrip()
    {
        string latex = @"\frac{-b \pm \sqrt{b^{2} - 4ac}}{2a}";
        var ast1 = LatexConverter.FromLatex(latex);
        string mathMl = MathMlConverter.ToMathMl(ast1);
        var ast2 = MathMlConverter.FromMathMl(mathMl);

        Assert.Equal(ast1, ast2);
        Assert.Contains("mfrac", mathMl);
        Assert.Contains("msqrt", mathMl);
    }

    [Fact]
    public void MathMl_ToAst_ToLatex_ToAst_RoundTrip()
    {
        var original = MathNode.Row(
            new MathLargeOpNode(
                LargeOpKind.Integral,
                "\u222B",
                LowerLimit: MathNode.Num("0"),
                UpperLimit: MathNode.Id("\u221E")),
            MathNode.Sup(MathNode.Id("e"), MathNode.Row(MathNode.Op("-"), MathNode.Id("x"))),
            MathNode.Id("d"),
            MathNode.Id("x"));

        string latex = LatexConverter.ToLatex(original);
        var fromLatex = LatexConverter.FromLatex(latex);
        string mml = MathMlConverter.ToMathMl(fromLatex);
        var fromMml = MathMlConverter.FromMathMl(mml);

        Assert.Equal(fromLatex, fromMml);
        Assert.Contains(@"\int", latex);
    }

    [Fact]
    public void Omml_AllStructures_RoundTrip()
    {
        var ast = MathNode.Row(
            MathNode.Radical(MathNode.Id("x"), MathNode.Num("3")),
            MathNode.Op("+"),
            MathNode.Fraction(MathNode.Num("5"), MathNode.Num("2"), isBeveled: false, hasBar: false),
            MathNode.Op("+"),
            new MathAccentNode(MathNode.Id("v"), AccentKind.Vec),
            MathNode.Op("+"),
            new MathAccentNode(MathNode.Row(MathNode.Id("a"), MathNode.Op("+"), MathNode.Id("b")), AccentKind.Overline),
            MathNode.Op("+"),
            MathNode.PlainText("units"));

        string omml = OmmlConverter.ToOmml(ast, wrapInPara: true);
        Assert.Contains("m:oMathPara", omml);
        Assert.Contains("m:oMath", omml);

        var parsed = OmmlConverter.FromOmml(omml);
        Assert.Equal(ast, parsed);
    }

    [Fact]
    public void Latex_MatrixAndFence_RoundTrip()
    {
        string latex = @"\begin{pmatrix} 1 & 2 \\ 3 & 4 \end{pmatrix}";
        var ast = LatexConverter.FromLatex(latex);

        var fence = Assert.IsType<MathFenceNode>(ast);
        Assert.Equal("(", fence.OpenDelimiter);
        Assert.Equal(")", fence.CloseDelimiter);
        var mat = Assert.IsType<MathMatrixNode>(fence.Content);
        Assert.Equal(2, mat.RowCount);
        Assert.Equal(2, mat.ColumnCount);

        string omml = OmmlConverter.ToOmml(ast);
        var fromOmml = OmmlConverter.FromOmml(omml);
        Assert.Equal(ast, fromOmml);
    }

    [Fact]
    public void BanglaText_WithSpacesAndCustomFont_RoundTripsThroughOmmlAndSvg()
    {
        var bangla = new MathTextNode(
            "  বেগ = দূরত্ব / সময়  ",
            IsBold: true,
            IsItalic: false,
            FontFamily: "Kalpurush",
            Style: MathStyleKind.Text,
            Size: MathSizeKind.Full,
            FontSizePt: 14.0);

        var ast = MathNode.Row(
            bangla,
            MathNode.Op("="),
            MathNode.Fraction(
                new MathTextNode("সরণ", FontFamily: "Kalpurush"),
                new MathTextNode("সময়", FontFamily: "Kalpurush")));

        // OMML round-trip
        string omml = OmmlConverter.ToOmml(ast);
        Assert.Contains("xml:space=\"preserve\"", omml);
        Assert.Contains("Kalpurush", omml);
        Assert.Contains("w:sz w:val=\"28\"", omml);

        var fromOmml = OmmlConverter.FromOmml(omml);
        Assert.Equal(ast, fromOmml);

        // SVG round-trip
        string svg = SvgMathConverter.ToSvg(ast, embedMetadata: true);
        Assert.Contains("font-family=\"Kalpurush\"", svg);
        Assert.Contains("xml:space=\"preserve\"", svg);

        var fromSvg = SvgMathConverter.FromSvg(svg);
        Assert.Equal(ast, fromSvg);
    }
}
