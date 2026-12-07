using System.IO.Compression;
using System.Text;
using OpenMathTool.Core.Ast;
using OpenMathTool.Core.Converters;
using OpenMathTool.Core.Detection;
using Xunit;

namespace OpenMathTool.Core.Tests;

public class SvgAndDetectorTests
{
    [Fact]
    public void SvgMathConverter_EmbedAndExtract_RoundTrip()
    {
        var ast = MathNode.Row(
            MathNode.Id("E"),
            MathNode.Op("="),
            MathNode.Id("m"),
            MathNode.Sup(MathNode.Id("c"), MathNode.Num("2")));

        string svg = SvgMathConverter.ToSvg(ast, embedMetadata: true);

        Assert.True(SvgMathConverter.IsMathTypeSvg(svg));
        Assert.Contains("data-mtef=", svg);
        Assert.Contains("http://www.w3.org/1998/Math/MathML", svg);
        Assert.True(SvgMathConverter.TryExtractMtef(svg, out var mtefBytes));
        Assert.NotNull(mtefBytes);

        var extracted = SvgMathConverter.FromSvg(svg);
        Assert.Equal(ast, extracted);
    }

    [Fact]
    public void SvgMathConverter_FallbackToMathMlMetadata_WhenNoMtef()
    {
        var ast = MathNode.Fraction(MathNode.Id("a"), MathNode.Id("b"));
        string mml = MathMlConverter.ToMathMl(ast);
        string svg = $"<svg xmlns=\"http://www.w3.org/2000/svg\"><metadata>{mml}</metadata></svg>";

        Assert.True(SvgMathConverter.IsMathTypeSvg(svg));
        Assert.False(SvgMathConverter.TryExtractMtef(svg, out _));
        Assert.Equal(ast, SvgMathConverter.FromSvg(svg));
    }

    [Fact]
    public void EquationDetector_ScanDocx_FindsOmmlOleAndSvg()
    {
        var ommlAst = MathNode.Fraction(MathNode.Id("x"), MathNode.Num("2"));
        var oleAst = MathNode.Radical(MathNode.Id("y"));
        var svgAst = MathNode.Sup(MathNode.Id("z"), MathNode.Num("3"));

        string docXml = $@"<?xml version=""1.0"" encoding=""UTF-8""?>
<w:document xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main""
            xmlns:m=""http://schemas.openxmlformats.org/officeDocument/2006/math"">
  <w:body>
    <w:p>{OmmlConverter.ToOmml(ommlAst)}</w:p>
  </w:body>
</w:document>";

        byte[] oleBin = MtefTests.BuildMinimalOle2File("Equation Native", MtefConverter.ToBytes(oleAst));
        string svgText = SvgMathConverter.ToSvg(svgAst, embedMetadata: true);

        using var ms = new MemoryStream();
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            WriteZipText(zip, "word/document.xml", docXml);
            WriteZipBytes(zip, "word/embeddings/oleObject1.bin", oleBin);
            WriteZipText(zip, "word/media/image1.svg", svgText);
        }

        ms.Position = 0;
        var detected = EquationDetector.ScanDocx(ms);

        Assert.Equal(3, detected.Count);
        Assert.Contains(detected, d => d.Kind == DetectedEquationKind.WordOmml && Equals(d.Ast, ommlAst));
        Assert.Contains(detected, d => d.Kind == DetectedEquationKind.MathTypeOle && Equals(d.Ast, oleAst));
        Assert.Contains(detected, d => d.Kind == DetectedEquationKind.EmbeddedSvgMathType && Equals(d.Ast, svgAst));
    }

    [Fact]
    public void EquationDetector_ProgIdCheck_MatchesMathType()
    {
        Assert.True(EquationDetector.IsMathTypeOleProgId("Equation.DSMT4"));
        Assert.True(EquationDetector.IsMathTypeOleProgId("Equation.3"));
        Assert.False(EquationDetector.IsMathTypeOleProgId("Excel.Sheet.12"));
    }

    private static void WriteZipText(ZipArchive zip, string path, string content)
    {
        var entry = zip.CreateEntry(path);
        using var s = entry.Open();
        using var w = new StreamWriter(s, Encoding.UTF8);
        w.Write(content);
    }

    private static void WriteZipBytes(ZipArchive zip, string path, byte[] data)
    {
        var entry = zip.CreateEntry(path);
        using var s = entry.Open();
        s.Write(data, 0, data.Length);
    }
}
