using System.Globalization;
using System.IO;
using System.Text;
using System.Xml.Linq;
using OpenMathTool.Core.Ast;
using OpenMathTool.Core.Converters;
using OpenMathTool.Core.Detection;
using OpenMathTool.Core.Mtef;

namespace OpenMathTool.App.Services;

/// <summary>
/// Fast headless CLI dispatcher invoked by OpenMathTool.dotm VBA macros in Word 2007-365.
/// Runs before Avalonia UI initializes so Word actions complete in tens of milliseconds.
/// </summary>
public static class WordCliRunner
{
    private static readonly XNamespace WordNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace MathNs = "http://schemas.openxmlformats.org/officeDocument/2006/math";
    private static readonly XNamespace PkgNs = "http://schemas.microsoft.com/office/2006/xmlPackage";

    public static int Run(string[] args)
    {
        if (args.Length == 0)
            return 1;

        int cmdIdx = string.Equals(args[0], "--cli", StringComparison.OrdinalIgnoreCase) ? 1 : 0;
        if (cmdIdx >= args.Length)
            return 1;

        var command = args[cmdIdx].ToLowerInvariant();
        string? inPath = null;
        string? outPath = null;
        string mode = "mtef2omml";
        bool display = false;

        var positional = new List<string>();
        for (int i = cmdIdx + 1; i < args.Length; i++)
        {
            switch (args[i].ToLowerInvariant())
            {
                case "--in" when i + 1 < args.Length:
                    inPath = args[++i];
                    break;
                case "--out" when i + 1 < args.Length:
                    outPath = args[++i];
                    break;
                case "--mode" when i + 1 < args.Length:
                    mode = args[++i].ToLowerInvariant();
                    break;
                case "--display":
                    display = true;
                    break;
                default:
                    positional.Add(args[i]);
                    break;
            }
        }

        // Support positional args:
        //   convert-xml <mode> <inPath> <outPath>
        //   <cmd> <inPath> <outPath>
        if (command == "convert-xml" && positional.Count >= 3 && inPath is null && outPath is null)
        {
            mode = positional[0].ToLowerInvariant();
            inPath = positional[1];
            outPath = positional[2];
        }
        else if (positional.Count >= 2 && inPath is null && outPath is null)
        {
            inPath = positional[0];
            outPath = positional[1];
        }

        if (string.IsNullOrWhiteSpace(inPath) || !File.Exists(inPath) || string.IsNullOrWhiteSpace(outPath))
            return 2;

        try
        {
            switch (command)
            {
                case "latex2omml":
                {
                    var raw = File.ReadAllText(inPath, Encoding.UTF8).Trim();
                    bool isDisplay = display || (raw.StartsWith("$$", StringComparison.Ordinal) && raw.EndsWith("$$", StringComparison.Ordinal));
                    var latex = raw.Trim('$').Trim();
                    var ast = LatexConverter.FromLatex(latex);
                    var omath = OmmlConverter.ToOmmlElement(ast);
                    var wordXml = WrapOmmlInWordDocument(omath, isDisplay);
                    WriteAtomicUtf8(outPath, wordXml);
                    return 0;
                }

                case "omml2latex":
                {
                    var xml = File.ReadAllText(inPath, Encoding.UTF8);
                    var doc = XDocument.Parse(xml);
                    var omath = doc.Descendants().FirstOrDefault(e => e.Name.LocalName == "oMath");
                    if (omath is null)
                        return 3;

                    var ast = OmmlConverter.FromOmmlElement(omath);
                    var latex = LatexConverter.ToLatex(ast);
                    bool isPara = omath.Parent?.Name.LocalName == "oMathPara";
                    var wrapped = isPara ? $"$${latex}$$" : $"${latex}$";
                    WriteAtomicUtf8(outPath, wrapped);
                    return 0;
                }

                case "convert-xml":
                {
                    var xml = File.ReadAllText(inPath, Encoding.UTF8);
                    var converted = ConvertWordOpenXml(xml, mode, out int count);
                    WriteAtomicUtf8(outPath, converted);
                    return count > 0 ? 0 : 0;
                }

                default:
                    return 4;
            }
        }
        catch
        {
            return 10;
        }
    }

    private static void WriteAtomicUtf8(string outPath, string content)
    {
        var tmpOut = outPath + ".tmp";
        File.WriteAllText(tmpOut, content, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
        File.Move(tmpOut, outPath, overwrite: true);
    }

    public static string WrapMathTypeOleInWordDocument(
        MathNode ast,
        bool isDisplay = false,
        string? prefixPlainText = null,
        string? suffixPlainText = null)
    {
        var eqNativeBytes = MtefConverter.ToBytes(ast, includeOleHeader: true);
        var oleBytes = OleCompoundFileWriter.CreateMathTypeOleBytes(eqNativeBytes);
        var preview = EquationBitmapRenderer.RenderWmf(ast);

        string wPt = preview.WidthPt.ToString("0.##", CultureInfo.InvariantCulture);
        string hPt = preview.HeightPt.ToString("0.##", CultureInfo.InvariantCulture);
        int dxa = Math.Max(200, (int)Math.Round(preview.WidthPt * 20.0));
        int dya = Math.Max(200, (int)Math.Round(preview.HeightPt * 20.0));
        string shapeId = $"_x0000_i{Random.Shared.Next(1025, 9999)}";
        string objId = $"_{Random.Shared.Next(100000, 999999)}";

        XNamespace relNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        XNamespace rNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        XNamespace vNs = "urn:schemas-microsoft-com:vml";
        XNamespace oNs = "urn:schemas-microsoft-com:office:office";

        var shapeType = new XElement(vNs + "shapetype",
            new XAttribute("id", "_x0000_t75"),
            new XAttribute("coordsize", "21600,21600"),
            new XAttribute(oNs + "spt", "75"),
            new XAttribute(oNs + "preferrelative", "t"),
            new XAttribute("path", "m@4@5l@4@11@9@11@9@5xe"),
            new XAttribute("filled", "f"),
            new XAttribute("stroked", "f"),
            new XElement(vNs + "stroke", new XAttribute("joinstyle", "miter")),
            new XElement(vNs + "formulas",
                new XElement(vNs + "f", new XAttribute("eqn", "if lineDrawn pixelLineWidth 0")),
                new XElement(vNs + "f", new XAttribute("eqn", "sum @0 1 0")),
                new XElement(vNs + "f", new XAttribute("eqn", "sum 0 0 @1")),
                new XElement(vNs + "f", new XAttribute("eqn", "prod @2 1 2")),
                new XElement(vNs + "f", new XAttribute("eqn", "prod @3 21600 pixelWidth")),
                new XElement(vNs + "f", new XAttribute("eqn", "prod @3 21600 pixelHeight")),
                new XElement(vNs + "f", new XAttribute("eqn", "sum @0 0 1")),
                new XElement(vNs + "f", new XAttribute("eqn", "prod @6 1 2")),
                new XElement(vNs + "f", new XAttribute("eqn", "prod @7 21600 pixelWidth")),
                new XElement(vNs + "f", new XAttribute("eqn", "sum @8 21600 0")),
                new XElement(vNs + "f", new XAttribute("eqn", "prod @7 21600 pixelHeight")),
                new XElement(vNs + "f", new XAttribute("eqn", "sum @10 21600 0"))),
            new XElement(vNs + "path",
                new XAttribute(oNs + "extrusionok", "f"),
                new XAttribute("gradientshapeok", "t"),
                new XAttribute(oNs + "connecttype", "rect")),
            new XElement(oNs + "lock",
                new XAttribute(vNs + "ext", "edit"),
                new XAttribute("aspectratio", "t")));

        XElement? runRPr = null;
        if (!isDisplay && (preview.DescentPt > 0 || preview.HeightPt > 16.0))
        {
            double descent = preview.DescentPt > 0 ? preview.DescentPt : preview.HeightPt * 0.35;
            int posHalfPts = Math.Clamp(-(int)Math.Round(descent * 2.0), -40, 0);
            if (posHalfPts < 0)
            {
                runRPr = new XElement(WordNs + "rPr",
                    new XElement(WordNs + "position", new XAttribute(WordNs + "val", posHalfPts)));
            }
        }

        var oleRun = new XElement(WordNs + "r",
            runRPr,
            new XElement(WordNs + "object",
                new XAttribute(WordNs + "dxaOrig", dxa),
                new XAttribute(WordNs + "dyaOrig", dya),
                shapeType,
                new XElement(vNs + "shape",
                    new XAttribute("id", shapeId),
                    new XAttribute("type", "#_x0000_t75"),
                    new XAttribute("style", $"width:{wPt}pt;height:{hPt}pt"),
                    new XAttribute(oNs + "ole", ""),
                    new XElement(vNs + "imagedata",
                        new XAttribute(rNs + "id", "rId10"),
                        new XAttribute(oNs + "title", ""))),
                new XElement(oNs + "OLEObject",
                    new XAttribute("Type", "Embed"),
                    new XAttribute("ProgID", "Equation.DSMT4"),
                    new XAttribute("ShapeID", shapeId),
                    new XAttribute("DrawAspect", "Content"),
                    new XAttribute("ObjectID", objId),
                    new XAttribute(rNs + "id", "rId11"))));

        static XElement? CreatePlainTextRun(string? text)
        {
            if (string.IsNullOrEmpty(text))
                return null;
            return new XElement(WordNs + "r",
                new XElement(WordNs + "t",
                    new XAttribute(XNamespace.Xmlns + "space", "preserve"),
                    text));
        }

        var p = new XElement(WordNs + "p",
            isDisplay
                ? new XElement(WordNs + "pPr", new XElement(WordNs + "jc", new XAttribute(WordNs + "val", "center")))
                : null,
            CreatePlainTextRun(prefixPlainText),
            oleRun,
            CreatePlainTextRun(suffixPlainText));

        var doc = new XDocument(
            new XDeclaration("1.0", "UTF-8", "yes"),
            new XProcessingInstruction("mso-application", "progid=\"Word.Document\""),
            new XElement(PkgNs + "package",
                new XAttribute(XNamespace.Xmlns + "pkg", PkgNs.NamespaceName),
                new XElement(PkgNs + "part",
                    new XAttribute(PkgNs + "name", "/_rels/.rels"),
                    new XAttribute(PkgNs + "contentType", "application/vnd.openxmlformats-package.relationships+xml"),
                    new XAttribute(PkgNs + "padding", "512"),
                    new XElement(PkgNs + "xmlData",
                        new XElement(relNs + "Relationships",
                            new XElement(relNs + "Relationship",
                                new XAttribute("Id", "rId1"),
                                new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"),
                                new XAttribute("Target", "word/document.xml"))))),
                new XElement(PkgNs + "part",
                    new XAttribute(PkgNs + "name", "/word/_rels/document.xml.rels"),
                    new XAttribute(PkgNs + "contentType", "application/vnd.openxmlformats-package.relationships+xml"),
                    new XAttribute(PkgNs + "padding", "256"),
                    new XElement(PkgNs + "xmlData",
                        new XElement(relNs + "Relationships",
                            new XElement(relNs + "Relationship",
                                new XAttribute("Id", "rId10"),
                                new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"),
                                new XAttribute("Target", "media/image1.wmf")),
                            new XElement(relNs + "Relationship",
                                new XAttribute("Id", "rId11"),
                                new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject"),
                                new XAttribute("Target", "embeddings/oleObject1.bin"))))),
                new XElement(PkgNs + "part",
                    new XAttribute(PkgNs + "name", "/word/document.xml"),
                    new XAttribute(PkgNs + "contentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"),
                    new XElement(PkgNs + "xmlData",
                        new XElement(WordNs + "document",
                            new XAttribute(XNamespace.Xmlns + "w", WordNs.NamespaceName),
                            new XAttribute(XNamespace.Xmlns + "r", rNs.NamespaceName),
                            new XAttribute(XNamespace.Xmlns + "v", vNs.NamespaceName),
                            new XAttribute(XNamespace.Xmlns + "o", oNs.NamespaceName),
                            new XElement(WordNs + "body", p)))),
                new XElement(PkgNs + "part",
                    new XAttribute(PkgNs + "name", "/word/media/image1.wmf"),
                    new XAttribute(PkgNs + "contentType", "image/x-wmf"),
                    new XAttribute(PkgNs + "compression", "store"),
                    new XElement(PkgNs + "binaryData", Convert.ToBase64String(preview.WmfBytes))),
                new XElement(PkgNs + "part",
                    new XAttribute(PkgNs + "name", "/word/embeddings/oleObject1.bin"),
                    new XAttribute(PkgNs + "contentType", "application/vnd.openxmlformats-officedocument.oleObject"),
                    new XElement(PkgNs + "binaryData", Convert.ToBase64String(oleBytes)))));

        return doc.ToString(SaveOptions.DisableFormatting);
    }

    public static string WrapOmmlInWordDocument(XElement omath, bool isDisplay = false)
    {
        XNamespace relNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        XElement mathContainer = isDisplay
            ? new XElement(MathNs + "oMathPara", omath)
            : omath;

        var p = new XElement(WordNs + "p",
            isDisplay
                ? new XElement(WordNs + "pPr", new XElement(WordNs + "jc", new XAttribute(WordNs + "val", "center")))
                : null,
            mathContainer);

        var doc = new XDocument(
            new XDeclaration("1.0", "UTF-8", "yes"),
            new XProcessingInstruction("mso-application", "progid=\"Word.Document\""),
            new XElement(PkgNs + "package",
                new XAttribute(XNamespace.Xmlns + "pkg", PkgNs.NamespaceName),
                new XElement(PkgNs + "part",
                    new XAttribute(PkgNs + "name", "/_rels/.rels"),
                    new XAttribute(PkgNs + "contentType", "application/vnd.openxmlformats-package.relationships+xml"),
                    new XAttribute(PkgNs + "padding", "512"),
                    new XElement(PkgNs + "xmlData",
                        new XElement(relNs + "Relationships",
                            new XElement(relNs + "Relationship",
                                new XAttribute("Id", "rId1"),
                                new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"),
                                new XAttribute("Target", "word/document.xml"))))),
                new XElement(PkgNs + "part",
                    new XAttribute(PkgNs + "name", "/word/document.xml"),
                    new XAttribute(PkgNs + "contentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"),
                    new XElement(PkgNs + "xmlData",
                        new XElement(WordNs + "document",
                            new XAttribute(XNamespace.Xmlns + "w", WordNs.NamespaceName),
                            new XAttribute(XNamespace.Xmlns + "m", MathNs.NamespaceName),
                            new XElement(WordNs + "body", p))))));

        return doc.ToString(SaveOptions.DisableFormatting);
    }

    public static string ConvertWordOpenXml(string xml, string mode, out int convertedCount)
    {
        convertedCount = 0;
        var doc = XDocument.Parse(xml, LoadOptions.PreserveWhitespace);

        if (mode is "omml2mtef" or "omml-to-mathtype" or "omml2mathtype")
        {
            var omath = doc.Descendants().FirstOrDefault(e => e.Name.LocalName == "oMath");
            if (omath is null)
                return xml;

            var p = omath.Ancestors().FirstOrDefault(a => a.Name.LocalName == "p");
            var wJc = p?.Elements().FirstOrDefault(e => e.Name.LocalName == "pPr")
                ?.Elements().FirstOrDefault(e => e.Name.LocalName == "jc")
                ?.Attributes().FirstOrDefault(a => a.Name.LocalName == "val")?.Value;
            var mJc = omath.Parent?.Name.LocalName == "oMathPara"
                ? omath.Parent.Elements().FirstOrDefault(e => e.Name.LocalName == "oMathParaPr")
                    ?.Elements().FirstOrDefault(e => e.Name.LocalName == "jc")
                    ?.Attributes().FirstOrDefault(a => a.Name.LocalName == "val")?.Value
                : null;
            bool isDisplay = string.Equals(wJc, "center", StringComparison.OrdinalIgnoreCase)
                          || string.Equals(mJc, "center", StringComparison.OrdinalIgnoreCase);

            var ast = OmmlConverter.FromOmmlElement(omath);
            convertedCount = 1;
            var (prefixText, cleanAst, suffixText) = ExtractExcludedThereforeBecause(ast);
            if (cleanAst is null)
            {
                string plain = string.Concat(prefixText, suffixText);
                return WrapPlainTextInWordDocument(string.IsNullOrEmpty(plain) ? " " : plain, isDisplay);
            }
            return WrapMathTypeOleInWordDocument(cleanAst, isDisplay, prefixText, suffixText);
        }

        if (mode == "omml2svg")
        {
            return doc.ToString(SaveOptions.DisableFormatting);
        }

        // Default: mtef2omml (convert MathType OLE objects in FlatOPC / WordOpenXML to native <m:oMath>)
        var partsByName = doc.Descendants(PkgNs + "part")
            .Where(p => p.Attribute(PkgNs + "name") is not null)
            .ToDictionary(p => p.Attribute(PkgNs + "name")!.Value, p => p, StringComparer.OrdinalIgnoreCase);

        var relsMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var relPart in partsByName.Values.Where(p => p.Attribute(PkgNs + "name")!.Value.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)))
        {
            foreach (var rel in relPart.Descendants().Where(e => e.Name.LocalName == "Relationship"))
            {
                var id = rel.Attribute("Id")?.Value;
                var target = rel.Attribute("Target")?.Value;
                if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(target))
                {
                    var normalized = target.StartsWith('/') ? target : "/word/" + target.TrimStart('.', '/');
                    relsMap[id] = normalized;
                }
            }
        }

        var oleObjects = doc.Descendants()
            .Where(e => e.Name.LocalName == "OLEObject" && EquationDetector.IsMathTypeOleProgId(e.Attribute("ProgID")?.Value))
            .ToList();

        foreach (var ole in oleObjects)
        {
            var rId = ole.Attributes().FirstOrDefault(a => a.Name.LocalName == "id")?.Value;
            if (rId is null || !relsMap.TryGetValue(rId, out var partName) || !partsByName.TryGetValue(partName, out var binPart))
                continue;

            var b64 = binPart.Element(PkgNs + "binaryData")?.Value;
            if (string.IsNullOrWhiteSpace(b64))
                continue;

            var rawBytes = Convert.FromBase64String(b64);
            var mtefBytes = OleCompoundFileReader.IsOleCompoundFile(rawBytes)
                ? OleCompoundFileReader.TryExtractEquationNative(rawBytes)
                : rawBytes;
            if (mtefBytes is null)
                continue;

            var ast = MtefConverter.FromBytes(mtefBytes);
            var omath = OmmlConverter.ToOmmlElement(ast);

            var run = ole.Ancestors().FirstOrDefault(a => a.Name.LocalName == "r");
            if (run is not null)
            {
                run.ReplaceWith(omath);
                convertedCount++;
            }
        }

        return doc.ToString(SaveOptions.DisableFormatting);
    }

    private static string WrapPlainTextInWordDocument(string text, bool isDisplay)
    {
        XNamespace relNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        var p = new XElement(WordNs + "p",
            isDisplay
                ? new XElement(WordNs + "pPr", new XElement(WordNs + "jc", new XAttribute(WordNs + "val", "center")))
                : null,
            new XElement(WordNs + "r",
                new XElement(WordNs + "t",
                    new XAttribute(XNamespace.Xmlns + "space", "preserve"),
                    text)));

        var doc = new XDocument(
            new XDeclaration("1.0", "UTF-8", "yes"),
            new XProcessingInstruction("mso-application", "progid=\"Word.Document\""),
            new XElement(PkgNs + "package",
                new XAttribute(XNamespace.Xmlns + "pkg", PkgNs.NamespaceName),
                new XElement(PkgNs + "part",
                    new XAttribute(PkgNs + "name", "/_rels/.rels"),
                    new XAttribute(PkgNs + "contentType", "application/vnd.openxmlformats-package.relationships+xml"),
                    new XAttribute(PkgNs + "padding", "512"),
                    new XElement(PkgNs + "xmlData",
                        new XElement(relNs + "Relationships",
                            new XElement(relNs + "Relationship",
                                new XAttribute("Id", "rId1"),
                                new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"),
                                new XAttribute("Target", "word/document.xml"))))),
                new XElement(PkgNs + "part",
                    new XAttribute(PkgNs + "name", "/word/document.xml"),
                    new XAttribute(PkgNs + "contentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"),
                    new XElement(PkgNs + "xmlData",
                        new XElement(WordNs + "document",
                            new XAttribute(XNamespace.Xmlns + "w", WordNs.NamespaceName),
                            new XElement(WordNs + "body", p))))));

        return doc.ToString(SaveOptions.DisableFormatting);
    }

    private static (string? PrefixText, MathNode? CleanAst, string? SuffixText) ExtractExcludedThereforeBecause(MathNode ast)
    {
        static bool IsExcludedChar(char c) => c is '\u2234' or '\u2235'; // ∴ or ∵

        static string? GetRunText(MathNode n) => n switch
        {
            MathIdentifierNode id => id.Text,
            MathOperatorNode op => op.Text,
            MathTextNode txt => txt.Text,
            MathSpaceNode => " ",
            _ => null
        };

        static MathNode RebuildRunText(MathNode n, string newText) => n switch
        {
            MathIdentifierNode id => id with { Text = newText },
            MathOperatorNode op => op with { Text = newText },
            MathTextNode txt => txt with { Text = newText },
            _ => n
        };

        var items = ast is MathRowNode row
            ? row.Children.ToList()
            : [ast];

        var prefixSb = new StringBuilder();
        while (items.Count > 0)
        {
            string? t = GetRunText(items[0]);
            if (t is null) break;

            int idx = 0;
            while (idx < t.Length && (IsExcludedChar(t[idx]) || (prefixSb.Length > 0 && char.IsWhiteSpace(t[idx]))))
                idx++;
            if (idx == 0 && t.Length > 0 && char.IsWhiteSpace(t[0]))
            {
                // Leading whitespace before ∴/∵
                int ws = 0;
                while (ws < t.Length && char.IsWhiteSpace(t[ws])) ws++;
                if (ws < t.Length && IsExcludedChar(t[ws]))
                {
                    idx = ws;
                    while (idx < t.Length && (IsExcludedChar(t[idx]) || char.IsWhiteSpace(t[idx])))
                        idx++;
                }
            }

            if (idx == 0) break;
            prefixSb.Append(t[..idx]);
            if (idx == t.Length)
                items.RemoveAt(0);
            else
            {
                items[0] = RebuildRunText(items[0], t[idx..]);
                break;
            }
        }

        var suffixSb = new StringBuilder();
        while (items.Count > 0)
        {
            string? t = GetRunText(items[^1]);
            if (t is null) break;

            int idx = t.Length;
            while (idx > 0 && (IsExcludedChar(t[idx - 1]) || (suffixSb.Length > 0 && char.IsWhiteSpace(t[idx - 1]))))
                idx--;
            if (idx == t.Length && t.Length > 0 && char.IsWhiteSpace(t[^1]))
            {
                int ws = t.Length;
                while (ws > 0 && char.IsWhiteSpace(t[ws - 1])) ws--;
                if (ws > 0 && IsExcludedChar(t[ws - 1]))
                {
                    idx = ws;
                    while (idx > 0 && (IsExcludedChar(t[idx - 1]) || char.IsWhiteSpace(t[idx - 1])))
                        idx--;
                }
            }

            if (idx == t.Length) break;
            suffixSb.Insert(0, t[idx..]);
            if (idx == 0)
                items.RemoveAt(items.Count - 1);
            else
            {
                items[^1] = RebuildRunText(items[^1], t[..idx]);
                break;
            }
        }

        string? prefix = prefixSb.Length > 0 ? prefixSb.ToString() : null;
        string? suffix = suffixSb.Length > 0 ? suffixSb.ToString() : null;
        MathNode? cleanAst = items.Count switch
        {
            0 => null,
            1 => items[0],
            _ => new MathRowNode(items)
        };

        return (prefix, cleanAst, suffix);
    }
}
