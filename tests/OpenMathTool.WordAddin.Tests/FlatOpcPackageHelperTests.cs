using System.IO.Compression;
using System.Text;
using Xunit;

namespace OpenMathTool.WordAddin.Tests;

public sealed class FlatOpcPackageHelperTests
{
    private const string SampleOmml =
        "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\">" +
        "<m:r><m:t>x+y</m:t></m:r></m:oMath>";

    private const string SampleMathTypeSvg =
        """<svg xmlns="http://www.w3.org/2000/svg" data-mtef="AQID"><metadata><math xmlns="http://www.w3.org/1998/Math/MathML"><mi>x</mi></math></metadata><text>x</text></svg>""";

    private const string PlainSvg =
        """<svg xmlns="http://www.w3.org/2000/svg"><circle cx="10" cy="10" r="5"/></svg>""";

    [Theory]
    [InlineData("Equation.DSMT4", true)]
    [InlineData("Equation.3", true)]
    [InlineData("Equation.2", true)]
    [InlineData("equation.dsmt4", true)]
    [InlineData("Excel.Sheet.12", false)]
    [InlineData(null, false)]
    [InlineData("", false)]
    public void IsMathTypeProgId_DetectsExpectedProgIds(string? progId, bool expected)
    {
        Assert.Equal(expected, FlatOpcPackageHelper.IsMathTypeProgId(progId));
    }

    [Fact]
    public void IsEmbeddedMathTypeSvg_DistinguishesMathTypeSvgFromPlainSvg()
    {
        Assert.True(FlatOpcPackageHelper.IsEmbeddedMathTypeSvg(SampleMathTypeSvg));
        Assert.False(FlatOpcPackageHelper.IsEmbeddedMathTypeSvg(PlainSvg));
        Assert.False(FlatOpcPackageHelper.IsEmbeddedMathTypeSvg(null));
    }

    [Fact]
    public void WrapOmmlForInsertXml_And_ExtractOmmlElements_RoundTrips()
    {
        string wrapped = FlatOpcPackageHelper.WrapOmmlForInsertXml(SampleOmml);
        var extracted = FlatOpcPackageHelper.ExtractOmmlElements(wrapped);

        Assert.Single(extracted);
        Assert.Contains("x+y", extracted[0]);
    }

    [Fact]
    public void ExtractPositionPoints_ParsesHalfPointsToPoints()
    {
        const string xml = """<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:rPr><w:position w:val="-29"/></w:rPr></w:r></w:p></w:body></w:document>""";
        Assert.Equal(-14.5f, FlatOpcPackageHelper.ExtractPositionPoints(xml));
        Assert.Null(FlatOpcPackageHelper.ExtractPositionPoints(SampleOmml));
    }

    [Fact]
    public void ScanFlatOpc_DetectsOmml_MathTypeOle_And_SvgMathType()
    {
        byte[] mtefPayload = [0x1C, 0x00, 0x05, 0x01, 0x02, 0x03, 0x04];
        byte[] oleBytes = OleCompoundFileReaderTests.BuildMinimalCfb("Equation Native", mtefPayload);
        string oleB64 = Convert.ToBase64String(oleBytes);
        string svgB64 = Convert.ToBase64String(Encoding.UTF8.GetBytes(SampleMathTypeSvg));
        string plainSvgB64 = Convert.ToBase64String(Encoding.UTF8.GetBytes(PlainSvg));

        string flatOpc = $"""
            <pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
              <pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">
                <pkg:xmlData>
                  <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                    <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="embeddings/oleObject1.bin"/>
                    <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.svg"/>
                    <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image2.svg"/>
                  </Relationships>
                </pkg:xmlData>
              </pkg:part>
              <pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
                <pkg:xmlData>
                  <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                              xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
                              xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                              xmlns:o="urn:schemas-microsoft-com:office:office"
                              xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                    <w:body>
                      <w:p>{SampleOmml}</w:p>
                      <w:p><w:r><w:object><o:OLEObject Type="Embed" ProgID="Equation.DSMT4" r:id="rId1"/></w:object></w:r></w:p>
                      <w:p><w:r><w:drawing><a:blip r:embed="rId2"/></w:drawing></w:r></w:p>
                      <w:p><w:r><w:drawing><a:blip r:embed="rId3"/></w:drawing></w:r></w:p>
                    </w:body>
                  </w:document>
                </pkg:xmlData>
              </pkg:part>
              <pkg:part pkg:name="/word/embeddings/oleObject1.bin" pkg:contentType="application/vnd.openxmlformats-officedocument.oleObject">
                <pkg:binaryData>{oleB64}</pkg:binaryData>
              </pkg:part>
              <pkg:part pkg:name="/word/media/image1.svg" pkg:contentType="image/svg+xml">
                <pkg:binaryData>{svgB64}</pkg:binaryData>
              </pkg:part>
              <pkg:part pkg:name="/word/media/image2.svg" pkg:contentType="image/svg+xml">
                <pkg:binaryData>{plainSvgB64}</pkg:binaryData>
              </pkg:part>
            </pkg:package>
            """;

        var detected = FlatOpcPackageHelper.ScanFlatOpc(flatOpc);

        Assert.Equal(3, detected.Count);

        var omml = Assert.Single(detected, d => d.Kind == EquationKind.WordOmml);
        Assert.Contains("x+y", omml.OmmlXml);

        var ole = Assert.Single(detected, d => d.Kind == EquationKind.MathTypeOle);
        Assert.Equal(mtefPayload, ole.MtefBytes);
        Assert.Equal("/word/embeddings/oleObject1.bin", ole.PartName);

        var svg = Assert.Single(detected, d => d.Kind == EquationKind.SvgMathType);
        Assert.Contains("data-mtef", svg.SvgContent);
        Assert.Equal("/word/media/image1.svg", svg.PartName);
    }

    [Fact]
    public void ScanDocx_DetectsAllEquationTypesInZipPackage()
    {
        byte[] mtefPayload = [0x1C, 0x00, 0xAA, 0xBB, 0xCC];
        byte[] oleBytes = OleCompoundFileReaderTests.BuildMinimalCfb("Equation Native", mtefPayload);

        using var ms = new MemoryStream();
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            WriteZipEntry(zip, "word/_rels/document.xml.rels", """
                <?xml version="1.0" encoding="utf-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="embeddings/oleObject1.bin"/>
                  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.svg"/>
                </Relationships>
                """);

            WriteZipEntry(zip, "word/document.xml", $"""
                <?xml version="1.0" encoding="utf-8"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                            xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
                            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                            xmlns:o="urn:schemas-microsoft-com:office:office"
                            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <w:body>
                    <w:p>{SampleOmml}</w:p>
                    <w:p><w:r><w:object><o:OLEObject Type="Embed" ProgID="Equation.3" r:id="rId1"/></w:object></w:r></w:p>
                    <w:p><w:r><w:drawing><a:blip r:embed="rId2"/></w:drawing></w:r></w:p>
                  </w:body>
                </w:document>
                """);

            WriteZipBytes(zip, "word/embeddings/oleObject1.bin", oleBytes);
            WriteZipEntry(zip, "word/media/image1.svg", SampleMathTypeSvg);
        }

        ms.Position = 0;
        var detected = FlatOpcPackageHelper.ScanDocx(ms);

        Assert.Equal(3, detected.Count);
        Assert.Single(detected, d => d.Kind == EquationKind.WordOmml);
        var ole = Assert.Single(detected, d => d.Kind == EquationKind.MathTypeOle);
        Assert.Equal(mtefPayload, ole.MtefBytes);
        Assert.Single(detected, d => d.Kind == EquationKind.SvgMathType);
    }

    private static void WriteZipEntry(ZipArchive zip, string path, string content)
    {
        var entry = zip.CreateEntry(path);
        using var writer = new StreamWriter(entry.Open(), Encoding.UTF8);
        writer.Write(content);
    }

    private static void WriteZipBytes(ZipArchive zip, string path, byte[] bytes)
    {
        var entry = zip.CreateEntry(path);
        using var s = entry.Open();
        s.Write(bytes, 0, bytes.Length);
    }
}
