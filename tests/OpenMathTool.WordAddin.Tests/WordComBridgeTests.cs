using System.Text;
using Xunit;

namespace OpenMathTool.WordAddin.Tests;

public sealed class WordComBridgeTests
{
    private const string SampleOmml =
        "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\">" +
        "<m:r><m:t>a+b</m:t></m:r></m:oMath>";

    private const string SampleSvg =
        """<svg xmlns="http://www.w3.org/2000/svg" data-mtef="AQID"><text>a+b</text></svg>""";

    [Fact]
    public void Scan_WholeDocumentVsSelectedSection_ReturnsScopedCounts()
    {
        byte[] mtefPayload = [0x1C, 0x00, 0x05, 0x01];
        string wholeDocXml = BuildFlatOpc(includeOmml: true, includeOle: true, mtefPayload: mtefPayload, includeSvg: true);
        string selectedSectionXml = BuildFlatOpc(includeOmml: false, includeOle: true, mtefPayload: mtefPayload, includeSvg: false);

        var app = new FakeWordApp(wholeDocXml, selectedSectionXml);
        var bridge = new WordComBridge(app, new StubConverter());

        Assert.True(bridge.HasActiveDocument);

        var wholeSummary = bridge.Scan(ScanScope.WholeDocument);
        Assert.Equal(1, wholeSummary.WordOmmlCount);
        Assert.Equal(1, wholeSummary.MathTypeOleCount);
        Assert.Equal(1, wholeSummary.SvgMathTypeCount);
        Assert.Equal(3, wholeSummary.Total);

        var selSummary = bridge.Scan(ScanScope.SelectedSection);
        Assert.Equal(0, selSummary.WordOmmlCount);
        Assert.Equal(1, selSummary.MathTypeOleCount);
        Assert.Equal(0, selSummary.SvgMathTypeCount);
        Assert.Equal(1, selSummary.Total);
    }

    [Fact]
    public void ConvertEquations_MathTypeToOmml_ConvertsOleAndSvgInPlace()
    {
        byte[] mtefPayload = [0x1C, 0x00, 0x05, 0x01];
        string oleFlatOpc = BuildFlatOpc(includeOmml: false, includeOle: true, mtefPayload: mtefPayload, includeSvg: false);
        string svgFlatOpc = BuildFlatOpc(includeOmml: false, includeOle: false, mtefPayload: [], includeSvg: true);

        var app = new FakeWordApp(oleFlatOpc, oleFlatOpc);
        app.ActiveDocument.Content.InlineShapes.Add(new FakeInlineShape(1, "Equation.DSMT4", oleFlatOpc));
        app.ActiveDocument.Content.InlineShapes.Add(new FakeInlineShape(3, null, svgFlatOpc));

        var converter = new StubConverter();
        var bridge = new WordComBridge(app, converter);

        int converted = bridge.ConvertEquations(
            ScanScope.WholeDocument,
            ConversionDirection.MathTypeToOmml,
            includeOle: true,
            includeSvg: true,
            includeOmml: false);

        Assert.Equal(2, converted);
        Assert.Equal(1, converter.MtefToOmmlCalls);
        Assert.Equal(1, converter.SvgToOmmlCalls);
        Assert.All(app.ActiveDocument.Content.InlineShapes.Items, s => Assert.NotNull(s.Range.LastInsertedXml));
    }

    [Fact]
    public void ConvertEquations_OmmlToMathTypeSvg_ConvertsOmmlInPlace()
    {
        string ommlFlatOpc = BuildFlatOpc(includeOmml: true, includeOle: false, mtefPayload: [], includeSvg: false);

        var app = new FakeWordApp(ommlFlatOpc, ommlFlatOpc);
        app.ActiveDocument.Content.OMaths.Add(new FakeOMath(ommlFlatOpc));

        var converter = new StubConverter();
        var bridge = new WordComBridge(app, converter);

        int converted = bridge.ConvertEquations(
            ScanScope.WholeDocument,
            ConversionDirection.OmmlToMathTypeSvg,
            includeOle: false,
            includeSvg: false,
            includeOmml: true);

        Assert.Equal(1, converted);
        Assert.Equal(1, converter.OmmlToSvgCalls);
        Assert.True(app.ActiveDocument.Content.OMaths.Items[0].Range.Deleted);
        Assert.Single(app.ActiveDocument.Content.OMaths.Items[0].Range.InlineShapes.AddedPictures);
    }

    [Fact]
    public void ToggleTex_ConvertsDollarLatexToOmml_AndBack()
    {
        string emptyDoc = BuildFlatOpc(includeOmml: false, includeOle: false, mtefPayload: [], includeSvg: false);
        var app = new FakeWordApp(emptyDoc, emptyDoc);
        app.Selection.Range.Text = "$x^2 + 1$";

        var converter = new StubConverter();
        var bridge = new WordComBridge(app, converter);

        bool ok = bridge.ToggleTex(out string msg);
        Assert.True(ok);
        Assert.Contains("TeX to Word OMML", msg);
        Assert.NotNull(app.Selection.Range.LastInsertedXml);
    }

    [Fact]
    public void EquationNumberingOptions_FormatsAndIncrements()
    {
        var opts = new EquationNumberingOptions { ChapterNumber = 2, IncludeChapter = true, NextEquationNumber = 1 };
        Assert.Equal("(2.1)", opts.FormatNextNumber());
        Assert.Equal("(2.2)", opts.FormatNextNumber());

        opts.IncludeSection = true;
        opts.SectionNumber = 3;
        Assert.Equal("(2.3.3)", opts.FormatNextNumber());
    }

    [Fact]
    public void Scan_WholeDocument_TraversesStoryRangesAndNextStoryRangeChain()
    {
        string mainXml = BuildFlatOpc(includeOmml: true, includeOle: false, mtefPayload: [], includeSvg: false);
        string headerXml = BuildFlatOpc(includeOmml: true, includeOle: false, mtefPayload: [], includeSvg: false);
        string selectionXml = BuildFlatOpc(includeOmml: false, includeOle: false, mtefPayload: [], includeSvg: false);

        var app = new FakeWordApp(mainXml, selectionXml);
        var headerStory = new FakeRange(headerXml);
        app.ActiveDocument.Content.NextStoryRange = headerStory;
        app.ActiveDocument.StoryRanges = [app.ActiveDocument.Content];

        var bridge = new WordComBridge(app, new StubConverter());

        var wholeSummary = bridge.Scan(ScanScope.WholeDocument);
        Assert.Equal(2, wholeSummary.WordOmmlCount);

        var selSummary = bridge.Scan(ScanScope.SelectedSection);
        Assert.Equal(0, selSummary.WordOmmlCount);
    }

    [Fact]
    public void ConvertEquations_OmmlToMathTypeOle_ConvertsInReverseOrderAcrossStories()
    {
        string ommlFlatOpc = BuildFlatOpc(includeOmml: true, includeOle: false, mtefPayload: [], includeSvg: false);
        var app = new FakeWordApp(ommlFlatOpc, ommlFlatOpc);
        var eq1 = new FakeOMath(ommlFlatOpc);
        var eq2 = new FakeOMath(ommlFlatOpc);
        app.ActiveDocument.Content.OMaths.Add(eq1);
        app.ActiveDocument.Content.OMaths.Add(eq2);

        var headerStory = new FakeRange(ommlFlatOpc);
        var headerEq = new FakeOMath(ommlFlatOpc);
        headerStory.OMaths.Add(headerEq);
        app.ActiveDocument.Content.NextStoryRange = headerStory;
        app.ActiveDocument.StoryRanges = [app.ActiveDocument.Content];

        var converter = new StubConverter();
        var bridge = new WordComBridge(app, converter);

        int converted = bridge.ConvertEquations(
            ScanScope.WholeDocument,
            ConversionDirection.OmmlToMathTypeOle,
            includeOle: false,
            includeSvg: false,
            includeOmml: true);

        Assert.Equal(3, converted);
        Assert.Equal(3, converter.OmmlToMathTypeOleCalls);
        Assert.NotNull(eq1.Range.LastInsertedXml);
        Assert.NotNull(eq2.Range.LastInsertedXml);
        Assert.NotNull(headerEq.Range.LastInsertedXml);
    }

    [Fact]
    public void ConvertEquations_PreservesParagraphFormat_AndReportsProgress()
    {
        string ommlFlatOpc = BuildFlatOpc(includeOmml: true, includeOle: false, mtefPayload: [], includeSvg: false);
        var app = new FakeWordApp(ommlFlatOpc, ommlFlatOpc);
        var eq1 = new FakeOMath(ommlFlatOpc);
        eq1.Range.ParagraphFormat.Alignment = 0; // wdAlignParagraphLeft
        eq1.Range.ParagraphFormat.LeftIndent = 18.0f;
        eq1.Range.ParagraphFormat.FirstLineIndent = -9.0f;
        eq1.Range.ResetAlignmentOnInsertXml = true;

        var eq2 = new FakeOMath(ommlFlatOpc);
        app.ActiveDocument.Content.OMaths.Add(eq1);
        app.ActiveDocument.Content.OMaths.Add(eq2);

        var bridge = new WordComBridge(app, new StubConverter());
        var updates = new List<(int Current, int Total)>();

        int converted = bridge.ConvertEquations(
            ScanScope.WholeDocument,
            ConversionDirection.OmmlToMathTypeOle,
            includeOle: false,
            includeSvg: false,
            includeOmml: true,
            progressCallback: (c, t) => updates.Add((c, t)));

        Assert.Equal(2, converted);
        Assert.Equal(0, eq1.Range.ParagraphFormat.Alignment);
        Assert.Equal(18.0f, eq1.Range.ParagraphFormat.LeftIndent);
        Assert.Equal(-9.0f, eq1.Range.ParagraphFormat.FirstLineIndent);
        Assert.Equal(-14.5f, eq1.Range.Font.Position);
        Assert.Equal([(1, 2), (2, 2)], updates);
    }

    [Fact]
    public void RibbonImageProvider_ReturnsPictureDisp_ForRibbonIds()
    {
        object? pic = RibbonImageProvider.GetPictureDispForControl("InsertInlineBtn");
        Assert.NotNull(pic);
    }

    private static string BuildFlatOpc(bool includeOmml, bool includeOle, byte[] mtefPayload, bool includeSvg)
    {
        var sb = new StringBuilder();
        sb.Append("""<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">""");
        sb.Append("""<pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/xml"><pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">""");
        if (includeOle)
            sb.Append("""<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="embeddings/oleObject1.bin"/>""");
        if (includeSvg)
            sb.Append("""<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.svg"/>""");
        sb.Append("</Relationships></pkg:xmlData></pkg:part>");

        sb.Append("""<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/xml"><pkg:xmlData>""");
        sb.Append("""<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><w:body>""");
        if (includeOmml)
            sb.Append($"<w:p>{SampleOmml}</w:p>");
        if (includeOle)
            sb.Append("""<w:p><w:r><w:object><o:OLEObject Type="Embed" ProgID="Equation.DSMT4" r:id="rId1"/></w:object></w:r></w:p>""");
        if (includeSvg)
            sb.Append("""<w:p><w:r><w:drawing><a:blip r:embed="rId2"/></w:drawing></w:r></w:p>""");
        sb.Append("</w:body></w:document></pkg:xmlData></pkg:part>");

        if (includeOle)
        {
            string oleB64 = Convert.ToBase64String(OleCompoundFileReaderTests.BuildMinimalCfb("Equation Native", mtefPayload));
            sb.Append($"<pkg:part pkg:name=\"/word/embeddings/oleObject1.bin\" pkg:contentType=\"application/octet-stream\"><pkg:binaryData>{oleB64}</pkg:binaryData></pkg:part>");
        }
        if (includeSvg)
        {
            string svgB64 = Convert.ToBase64String(Encoding.UTF8.GetBytes(SampleSvg));
            sb.Append($"<pkg:part pkg:name=\"/word/media/image1.svg\" pkg:contentType=\"image/svg+xml\"><pkg:binaryData>{svgB64}</pkg:binaryData></pkg:part>");
        }

        sb.Append("</pkg:package>");
        return sb.ToString();
    }

    private sealed class StubConverter : IEquationConverter
    {
        public int MtefToOmmlCalls { get; private set; }
        public int SvgToOmmlCalls { get; private set; }
        public int OmmlToSvgCalls { get; private set; }
        public int OmmlToMathTypeOleCalls { get; private set; }

        public string ConvertMtefBytesToOmml(byte[] mtefBytes)
        {
            MtefToOmmlCalls++;
            return SampleOmml;
        }

        public string ConvertSvgToOmml(string svgContent)
        {
            SvgToOmmlCalls++;
            return SampleOmml;
        }

        public string ConvertOmmlToSvg(string ommlXml)
        {
            OmmlToSvgCalls++;
            return SampleSvg;
        }

        public byte[] ConvertOmmlToMtefBytes(string ommlXml) => [0x1C, 0x00];
        public string ConvertLatexToOmml(string latex) => SampleOmml;
        public string ConvertOmmlToLatex(string ommlXml) => "a+b";
        public string ConvertOmmlToMathMl(string ommlXml) => "<math><mi>a</mi><mo>+</mo><mi>b</mi></math>";
        public string ConvertOmmlToMathTypeOleFlatOpc(string ommlOrFlatOpcXml)
        {
            OmmlToMathTypeOleCalls++;
            return """<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"><pkg:part pkg:name="/word/document.xml" pkg:contentType="application/xml"><pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:rPr><w:position w:val="-29"/></w:rPr></w:r></w:p></w:body></w:document></pkg:xmlData></pkg:part></pkg:package>""";
        }
    }

    public sealed class FakeWordApp
    {
        public FakeDocuments Documents { get; } = new();
        public FakeDocument ActiveDocument { get; }
        public FakeSelection Selection { get; }

        public FakeWordApp(string wholeDocXml, string selectionXml)
        {
            ActiveDocument = new FakeDocument(wholeDocXml);
            Selection = new FakeSelection(selectionXml);
        }
    }

    public sealed class FakeDocuments
    {
        public int Count => 1;
    }

    public sealed class FakeDocument(string xml)
    {
        public FakeRange Content { get; } = new(xml);
        public List<FakeRange>? StoryRanges { get; set; }
    }

    public sealed class FakeSelection(string xml)
    {
        public FakeRange Range { get; } = new(xml);
    }

    public sealed class FakeRange(string xml)
    {
        public string WordOpenXML { get; } = xml;
        public FakeOMaths OMaths { get; } = new();
        public FakeInlineShapes InlineShapes { get; } = new();
        public FakeParagraphFormat ParagraphFormat { get; } = new();
        public FakeFont Font { get; } = new();
        public FakeRange? NextStoryRange { get; set; }
        public string? LastInsertedXml { get; private set; }
        public string? Text { get; set; }
        public bool Deleted { get; private set; }
        public bool ResetAlignmentOnInsertXml { get; set; }

        public void InsertXML(string xml)
        {
            LastInsertedXml = xml;
            if (ResetAlignmentOnInsertXml)
            {
                ParagraphFormat.Alignment = 1; // Simulate InsertXML overwriting alignment
                ParagraphFormat.LeftIndent = 0f;
                ParagraphFormat.FirstLineIndent = 0f;
            }
        }

        public void Delete() => Deleted = true;
    }

    public sealed class FakeParagraphFormat
    {
        public int Alignment { get; set; }
        public float LeftIndent { get; set; }
        public float FirstLineIndent { get; set; }
    }

    public sealed class FakeFont
    {
        public float Position { get; set; }
    }

    public sealed class FakeOMaths
    {
        public List<FakeOMath> Items { get; } = [];
        public int Count => Items.Count;
        public void Add(FakeOMath item) => Items.Add(item);
        public FakeOMath Item(int index) => Items[index - 1];
    }

    public sealed class FakeOMath(string xml)
    {
        public FakeRange Range { get; } = new(xml);
    }

    public sealed class FakeInlineShapes
    {
        public List<FakeInlineShape> Items { get; } = [];
        public List<string> AddedPictures { get; } = [];
        public int Count => Items.Count;
        public void Add(FakeInlineShape item) => Items.Add(item);
        public FakeInlineShape Item(int index) => Items[index - 1];
        public void AddPicture(string fileName, bool linkToFile, bool saveWithDocument) => AddedPictures.Add(fileName);
    }

    public sealed class FakeInlineShape(int type, string? progId, string xml)
    {
        public int Type { get; } = type;
        public FakeOleFormat OLEFormat { get; } = new(progId);
        public FakeRange Range { get; } = new(xml);
    }

    public sealed class FakeOleFormat(string? progId)
    {
        public string? ProgID { get; } = progId;
    }
}
