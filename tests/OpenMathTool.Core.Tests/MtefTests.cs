using System.Buffers.Binary;
using System.Text;
using OpenMathTool.Core.Ast;
using OpenMathTool.Core.Converters;
using OpenMathTool.Core.Mtef;
using Xunit;

namespace OpenMathTool.Core.Tests;

public class MtefTests
{
    [Fact]
    public void MtefBinary_OleHeaderAndV5RoundTrip_PreservesAst()
    {
        var ast = MathNode.Row(
            MathNode.Id("x"),
            MathNode.Op("="),
            MathNode.Fraction(
                MathNode.Row(MathNode.Op("-"), MathNode.Id("b"), MathNode.Op("\u00B1"), MathNode.Radical(
                    MathNode.Row(MathNode.Sup(MathNode.Id("b"), MathNode.Num("2")), MathNode.Op("-"), MathNode.Num("4"), MathNode.Id("a"), MathNode.Id("c")))),
                MathNode.Row(MathNode.Num("2"), MathNode.Id("a"))));

        byte[] bytes = MtefConverter.ToBytes(ast, includeOleHeader: true);
        Assert.True(bytes.Length > EqnOleFileHeader.ByteSize);
        Assert.Equal(EqnOleFileHeader.ByteSize, BinaryPrimitives.ReadUInt16LittleEndian(bytes));

        var parsedStream = MtefReader.Read(bytes);
        Assert.NotNull(parsedStream.OleHeader);
        Assert.Equal(5, parsedStream.Header.Version);
        Assert.Equal("DSMT7", parsedStream.Header.ApplicationKey);
        Assert.Contains(parsedStream.Records, r => r is MtefRawRecord { Tag: (byte)MtefRecordType.EqnPrefs });
        Assert.Contains(parsedStream.Records, r => r is MtefSimpleRecord { RecordType: MtefRecordType.Full });

        var roundTripped = MtefConverter.FromMtef(parsedStream);
        Assert.Equal(ast, roundTripped);
    }

    [Fact]
    public void MtefV3_BitPackedStream_ParsesFractionCorrectly()
    {
        // Construct a minimal MTEF v3 stream:
        // Header (5 bytes): ver=3, platform=1, product=1, prodVer=3, prodSubVer=0
        // LINE (opts=0, tag=1 -> 0x01)
        //   TMPL (opts=0, tag=3 -> 0x03), selector=11 (fraction), variation=0, tmplOpts=0
        //     LINE (0x01) -> CHAR (opts=0, tag=2 -> 0x02), tf=3 (var), mtcode='a' -> END(0)
        //     LINE (0x01) -> CHAR (opts=0, tag=2 -> 0x02), tf=3 (var), mtcode='b' -> END(0)
        //   END(0) (ends TMPL)
        // END(0) (ends LINE)
        // END(0) (ends stream)
        byte[] v3 =
        [
            3, 1, 1, 3, 0,
            0x01,
                0x03, 11, 0, 0,
                    0x01, 0x02, 3, (byte)'a', 0x00, 0x00,
                    0x01, 0x02, 3, (byte)'b', 0x00, 0x00,
                0x00,
            0x00,
            0x00
        ];

        var stream = MtefReader.Read(v3);
        Assert.Null(stream.OleHeader);
        Assert.Equal(3, stream.Header.Version);

        var ast = MtefConverter.FromMtef(stream);
        Assert.Equal(MathNode.Fraction(MathNode.Id("a"), MathNode.Id("b")), ast);
    }

    [Fact]
    public void Mtef_ComplexNodes_RoundTripThroughOmml()
    {
        var ast = MathNode.Row(
            new MathLargeOpNode(
                LargeOpKind.Sum,
                "\u2211",
                LowerLimit: MathNode.Row(MathNode.Id("i"), MathNode.Op("="), MathNode.Num("1")),
                UpperLimit: MathNode.Id("n"),
                Body: MathNode.SubSup(MathNode.Id("x"), MathNode.Id("i"), MathNode.Num("2")),
                LimitsAboveBelow: true),
            MathNode.Op("+"),
            MathNode.Fence(
                new MathMatrixNode(
                    [
                        [MathNode.Num("1"), MathNode.Num("0")],
                        [MathNode.Num("0"), MathNode.Num("1")]
                    ]),
                "[", "]"));

        byte[] mtefBytes = MtefConverter.ToBytes(ast);
        var mtefStream = MtefReader.Read(mtefBytes);
        var line = Assert.IsType<MtefLineRecord>(mtefStream.Records.OfType<MtefLineRecord>().Single());
        var fenceTmpl = Assert.Single(line.Children.OfType<MtefTmplRecord>(), t => t.Selector == 3);
        Assert.Equal((ushort)0x0003, fenceTmpl.Variation);
        Assert.All(fenceTmpl.Slots.OfType<MtefCharRecord>(), ch => Assert.Equal(22, ch.Typeface));

        var fromMtef = MtefConverter.FromBytes(mtefBytes);
        string omml = OmmlConverter.ToOmml(fromMtef);
        var fromOmml = OmmlConverter.FromOmml(omml);

        Assert.Equal(ast, fromOmml);
    }

    [Fact]
    public void OleCompoundFile_ExtractsEquationNativeStream()
    {
        var ast = MathNode.Fraction(MathNode.Id("a"), MathNode.Id("b"));
        byte[] eqNative = MtefConverter.ToBytes(ast, includeOleHeader: true);

        byte[] oleFile = BuildMinimalOle2File("Equation Native", eqNative);
        Assert.True(OleCompoundFileReader.IsOleCompoundFile(oleFile));

        var extracted = MtefConverter.FromBytes(oleFile);
        Assert.Equal(ast, extracted);
    }

    [Fact]
    public void OleCompoundFileWriter_WritesMathTypeStreamsAndCompObj()
    {
        if (!OperatingSystem.IsWindows())
            return;

        var ast = MathNode.Fraction(MathNode.Id("a"), MathNode.Id("b"));
        byte[] eqNative = MtefConverter.ToBytes(ast, includeOleHeader: true);
        byte[] oleBytes = OleCompoundFileWriter.CreateMathTypeOleBytes(eqNative);

        Assert.True(OleCompoundFileReader.IsOleCompoundFile(oleBytes));
        Assert.Equal(ast, MtefConverter.FromBytes(oleBytes));

        byte[]? compObj = OleCompoundFileReader.TryExtractStream(oleBytes, "\u0001CompObj");
        Assert.NotNull(compObj);
        string compObjAscii = Encoding.ASCII.GetString(compObj);
        Assert.Contains("MathType 7.0 Equation", compObjAscii);
        Assert.Contains("MathType EF", compObjAscii);
        Assert.Contains("Equation.DSMT4", compObjAscii);

        byte[]? oleStream = OleCompoundFileReader.TryExtractStream(oleBytes, "\u0001Ole");
        Assert.NotNull(oleStream);
        Assert.True(oleStream.Length >= 8);
        Assert.Equal(0x08, oleStream[4]);

        byte[]? objInfo = OleCompoundFileReader.TryExtractStream(oleBytes, "\u0003ObjInfo");
        Assert.NotNull(objInfo);
        Assert.Equal([0x00, 0x00, 0x03, 0x00, 0x04, 0x00], objInfo);
    }

    [Fact]
    public void Mtef_Operators_NormalizeMinusAndEncodeSymbolFontPositions()
    {
        var ast = MathNode.Row(
            MathNode.Id("a"),
            MathNode.Op("\u2212"),
            MathNode.Id("b"),
            MathNode.Op("\u00B1"),
            MathNode.Id("c"),
            MathNode.Op("\u2264"),
            MathNode.Num("0"));

        byte[] bytes = MtefConverter.ToBytes(ast);
        var stream = MtefReader.Read(bytes);
        var line = Assert.Single(stream.Records.OfType<MtefLineRecord>());
        var chars = line.Children.OfType<MtefCharRecord>().ToList();

        Assert.Contains(chars, c => c.MtCode == '\u2212' && c.FontPosition == 0x2D && (c.Options & 0x04) != 0);
        Assert.Contains(chars, c => c.MtCode == '\u00B1' && c.FontPosition == 0xB1 && (c.Options & 0x04) != 0);
        Assert.Contains(chars, c => c.MtCode == '\u2264' && c.FontPosition == 0xA3 && (c.Options & 0x04) != 0);

        var roundTripped = MtefConverter.FromBytes(bytes);
        Assert.Equal(ast, roundTripped);
    }

    [Fact]
    public void Omml_AlwaysEmitsCambriaMathRFonts_ByDefault()
    {
        var ast = MathNode.Row(MathNode.Id("x"), MathNode.Op("+"), MathNode.Num("1"));
        string omml = OmmlConverter.ToOmml(ast);
        Assert.Contains("w:rFonts w:ascii=\"Cambria Math\" w:hAnsi=\"Cambria Math\" w:cs=\"Cambria Math\"", omml);
        Assert.Equal(ast, OmmlConverter.FromOmml(omml));
    }

    [Fact]
    public void FontPinning_Omml_ToMtef_ToOmml_PreservesCustomFonts()
    {
        string inputOmml = """
            <m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
                     xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <m:r>
                <w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/></w:rPr>
                <m:t>a</m:t>
              </m:r>
              <m:r>
                <w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" w:cs="Cambria Math"/></w:rPr>
                <m:t>+</m:t>
              </m:r>
              <m:r>
                <w:rPr><w:rFonts w:ascii="Nirmala UI" w:hAnsi="Nirmala UI" w:cs="Nirmala UI"/></w:rPr>
                <m:t>b</m:t>
              </m:r>
            </m:oMath>
            """;

        var ast = OmmlConverter.FromOmml(inputOmml);
        byte[] mtefBytes = MtefConverter.ToBytes(ast);
        var stream = MtefReader.Read(mtefBytes);

        var fontDefs = stream.Records.OfType<MtefFontDefRecord>().ToList();
        Assert.Contains(fontDefs, f => f.Name == "Calibri");
        Assert.Contains(fontDefs, f => f.Name == "Nirmala UI");

        var line = Assert.Single(stream.Records.OfType<MtefLineRecord>());
        var chars = line.Children.OfType<MtefCharRecord>().ToList();
        Assert.Contains(chars, c => c.MtCode == 'a' && c.Typeface < 0);
        Assert.Contains(chars, c => c.MtCode == 'b' && c.Typeface < 0);
        Assert.Contains(chars, c => c.MtCode == '+' && c.Typeface > 0);

        var roundTrippedAst = MtefConverter.FromBytes(mtefBytes);
        string outputOmml = OmmlConverter.ToOmml(roundTrippedAst);
        Assert.Contains("w:ascii=\"Calibri\"", outputOmml);
        Assert.Contains("w:ascii=\"Nirmala UI\"", outputOmml);
        Assert.Contains("w:ascii=\"Cambria Math\"", outputOmml);
        Assert.Equal(ast, roundTrippedAst);
    }

    [Fact]
    public void Omml_ParseRun_IgnoresComplexScriptFallbackOnLatinMath()
    {
        string omml = """
            <m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
                     xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <m:r>
                <w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" w:cs="Arial"/></w:rPr>
                <m:t>x</m:t>
              </m:r>
              <m:r>
                <w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" w:cs="SolaimanLipi"/></w:rPr>
                <m:t>ফবঃ</m:t>
              </m:r>
            </m:oMath>
            """;

        var row = Assert.IsType<MathRowNode>(OmmlConverter.FromOmml(omml));
        var latin = Assert.IsType<MathIdentifierNode>(row.Children[0]);
        var bangla = Assert.IsType<MathIdentifierNode>(row.Children[1]);

        Assert.Null(latin.FontFamily);
        Assert.Equal("SolaimanLipi", bangla.FontFamily);
    }

    [Fact]
    public void FontPinning_MixedBanglaSutonnyAndEnglish_RoundTripsWithoutPollution()
    {
        string omml = """
            <m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
                     xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <m:r>
                <w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" w:cs="SolaimanLipi"/></w:rPr>
                <m:t>ফবঃ</m:t>
              </m:r>
              <m:r>
                <w:rPr><w:rFonts w:ascii="SutonnyMJ" w:hAnsi="SutonnyMJ" w:cs="Calibri"/></w:rPr>
                <m:t>det</m:t>
              </m:r>
              <m:r>
                <w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" w:cs="Calibri"/></w:rPr>
                <m:t>a</m:t>
              </m:r>
              <m:r>
                <w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" w:cs="Calibri"/></w:rPr>
                <m:t>=</m:t>
              </m:r>
              <m:r>
                <w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" w:cs="Calibri"/></w:rPr>
                <m:t>b</m:t>
              </m:r>
            </m:oMath>
            """;

        var ast = OmmlConverter.FromOmml(omml);
        byte[] mtef = MtefConverter.ToBytes(ast);
        var roundTripped = MtefConverter.FromBytes(mtef);
        string outOmml = OmmlConverter.ToOmml(roundTripped);

        Assert.Contains("w:ascii=\"SolaimanLipi\"", outOmml);
        Assert.Contains("w:ascii=\"SutonnyMJ\"", outOmml);
        Assert.Contains("w:ascii=\"Cambria Math\"", outOmml);
        Assert.DoesNotContain("Calibri", outOmml);
    }

    internal static byte[] BuildMinimalOle2File(string streamName, byte[] payload)
    {
        // 512-byte sectors:
        // Header (512 bytes)
        // Sector 0: FAT
        // Sector 1: Directory (Root Entry + stream entry)
        // Sector 2..N: Stream data (padded to 512-byte sectors, >= 4096 cutoff bypassed by using 512-byte sectors and setting cutoff=0)
        int dataSectors = Math.Max(1, (payload.Length + 511) / 512);
        int totalSectors = 2 + dataSectors;
        byte[] img = new byte[(1 + totalSectors) * 512];

        // Header magic
        byte[] magic = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
        magic.CopyTo(img, 0);
        BinaryPrimitives.WriteUInt16LittleEndian(img.AsSpan(24), 0x003E); // minor ver
        BinaryPrimitives.WriteUInt16LittleEndian(img.AsSpan(26), 0x0003); // major ver 3
        BinaryPrimitives.WriteUInt16LittleEndian(img.AsSpan(28), 0xFFFE); // little endian
        BinaryPrimitives.WriteUInt16LittleEndian(img.AsSpan(30), 9);      // sector shift = 512
        BinaryPrimitives.WriteUInt16LittleEndian(img.AsSpan(32), 6);      // mini sector shift = 64
        BinaryPrimitives.WriteUInt32LittleEndian(img.AsSpan(44), 1);      // 1 FAT sector
        BinaryPrimitives.WriteUInt32LittleEndian(img.AsSpan(48), 1);      // first dir sector = 1
        BinaryPrimitives.WriteUInt32LittleEndian(img.AsSpan(56), 0);      // mini cutoff = 0 (always regular FAT)
        BinaryPrimitives.WriteUInt32LittleEndian(img.AsSpan(60), 0xFFFFFFFE); // no minifat
        BinaryPrimitives.WriteUInt32LittleEndian(img.AsSpan(68), 0xFFFFFFFE); // no difat
        for (int i = 0; i < 109; i++)
            BinaryPrimitives.WriteUInt32LittleEndian(img.AsSpan(76 + i * 4), i == 0 ? 0u : 0xFFFFFFFF);

        // Sector 0: FAT
        var fat = img.AsSpan(512, 512);
        fat.Fill(0xFF);
        BinaryPrimitives.WriteUInt32LittleEndian(fat[0..4], 0xFFFFFFFD); // FATSECT
        BinaryPrimitives.WriteUInt32LittleEndian(fat[4..8], 0xFFFFFFFE); // Dir end
        for (int s = 0; s < dataSectors; s++)
        {
            uint next = s + 1 < dataSectors ? (uint)(2 + s + 1) : 0xFFFFFFFE;
            BinaryPrimitives.WriteUInt32LittleEndian(fat[((2 + s) * 4)..], next);
        }

        // Sector 1: Directory
        var dir = img.AsSpan(512 * 2, 512);
        WriteDirEntry(dir[0..128], "Root Entry", 5, 0xFFFFFFFE, 0);
        WriteDirEntry(dir[128..256], streamName, 2, 2, (uint)payload.Length);

        // Sector 2..: Payload
        payload.CopyTo(img, 512 * 3);
        return img;
    }

    [Fact]
    public void SutonnyMJ_Operators_UseSymbolInsteadOfBanglaFont_AndDigitsStayPinned()
    {
        const string omml = """
            <m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
                     xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <m:r><w:rPr><w:rFonts w:ascii="SutonnyMJ" w:hAnsi="SutonnyMJ"/></w:rPr><m:t>16+8-3</m:t></m:r>
              <m:r><w:rPr><w:rFonts w:ascii="SutonnyMJ" w:hAnsi="SutonnyMJ"/></w:rPr><m:t>1×2×2640</m:t></m:r>
              <m:r><w:rPr><w:rFonts w:ascii="SutonnyMJ" w:hAnsi="SutonnyMJ"/></w:rPr><m:t>÷</m:t></m:r>
            </m:oMath>
            """;

        var ast = OmmlConverter.FromOmml(omml);
        var stream = MtefConverter.ToMtef(ast);
        var chars = new List<MtefCharRecord>();
        void Walk(IEnumerable<MtefRecord> recs)
        {
            foreach (var r in recs)
            {
                if (r is MtefCharRecord c) chars.Add(c);
                else if (r is MtefLineRecord l) Walk(l.Children);
            }
        }
        Walk(stream.Records);

        // Digits ('1','6','8','3','1','2','2','6','4','0') must be pinned to SutonnyMJ (negative typeface),
        // while operators ('+','-','×','×','÷') must use TfSymbol (6) with Symbol 8-bit FontPosition.
        var sutonnyDigits = chars.Where(c => c.Typeface < 0).Select(c => (char)(c.MtCode ?? 0)).ToArray();
        Assert.Equal(['1', '6', '8', '3', '1', '2', '2', '6', '4', '0'], sutonnyDigits);

        var opChars = chars.Where(c => c.Typeface == 6).ToList();
        Assert.Equal(5, opChars.Count);
        Assert.Equal(2, opChars.Count(c => c.MtCode == '\u00D7' && c.FontPosition == 0xB4));
        Assert.Contains(opChars, c => c.MtCode == '\u00F7' && c.FontPosition == 0xB8);
    }

    [Fact]
    public void SutonnyMJ_WordsContainingBijoyGlyphs_PreserveSutonnyFontInsteadOfOperators()
    {
        const string omml = """
            <m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
                     xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <m:r><w:rPr><w:rFonts w:ascii="SutonnyMJ" w:hAnsi="SutonnyMJ"/></w:rPr><m:t>hy×‡ÿÎ</m:t></m:r>
              <m:r><w:rPr><w:rFonts w:ascii="SutonnyMJ" w:hAnsi="SutonnyMJ"/></w:rPr><m:t>‡bv÷K</m:t></m:r>
            </m:oMath>
            """;

        var ast = OmmlConverter.FromOmml(omml);
        var stream = MtefConverter.ToMtef(ast);
        var chars = new List<MtefCharRecord>();
        void Walk(IEnumerable<MtefRecord> recs)
        {
            foreach (var r in recs)
            {
                if (r is MtefCharRecord c) chars.Add(c);
                else if (r is MtefLineRecord l) Walk(l.Children);
            }
        }
        Walk(stream.Records);

        // Every character in hy×‡ÿÎ and ‡bv÷K must stay pinned to SutonnyMJ (negative typeface), zero TfSymbol (6).
        Assert.All(chars, c => Assert.True(c.Typeface < 0));
        Assert.DoesNotContain(chars, c => c.Typeface == 6);
    }

    [Fact]
    public void SutonnyMJ_DoubledMultiplyInWordExpr_SplitsSecondAsOperator()
    {
        const string omml = """
            <m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
                     xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <m:r><w:rPr><w:rFonts w:ascii="SutonnyMJ" w:hAnsi="SutonnyMJ"/></w:rPr><m:t>hy××÷K</m:t></m:r>
            </m:oMath>
            """;

        var ast = OmmlConverter.FromOmml(omml);
        var stream = MtefConverter.ToMtef(ast);
        var chars = new List<MtefCharRecord>();
        void Walk(IEnumerable<MtefRecord> recs)
        {
            foreach (var r in recs)
            {
                if (r is MtefCharRecord c) chars.Add(c);
                else if (r is MtefLineRecord l) Walk(l.Children);
            }
        }
        Walk(stream.Records);

        // hy× (3 chars) and ÷K (2 chars) stay pinned to SutonnyMJ; middle × is TfSymbol (6).
        Assert.Equal(5, chars.Count(c => c.Typeface < 0));
        var sym = Assert.Single(chars, c => c.Typeface == 6);
        Assert.Equal('\u00D7', sym.MtCode);
    }

    private static void WriteDirEntry(Span<byte> entry, string name, byte type, uint startSect, uint size)
    {
        byte[] nameBytes = Encoding.Unicode.GetBytes(name + "\0");
        nameBytes.CopyTo(entry);
        BinaryPrimitives.WriteUInt16LittleEndian(entry[64..66], (ushort)nameBytes.Length);
        entry[66] = type;
        BinaryPrimitives.WriteUInt32LittleEndian(entry[116..120], startSect);
        BinaryPrimitives.WriteUInt32LittleEndian(entry[120..124], size);
    }
}
