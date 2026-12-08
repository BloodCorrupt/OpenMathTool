using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using OpenMathTool.Core.Ast;
using OpenMathTool.Core.Converters;
using OpenMathTool.Core.Mtef;

namespace OpenMathTool.Core.Detection;

/// <summary>
/// Kind of equation detected in a document, selection, or stream.
/// </summary>
public enum DetectedEquationKind
{
    WordOmml,
    MathTypeOle,
    EmbeddedSvgMathType
}

/// <summary>
/// Represents an equation discovered by <see cref="EquationDetector"/>.
/// </summary>
public sealed record DetectedEquation(
    DetectedEquationKind Kind,
    string Location,
    MathNode Ast,
    string? RawText = null,
    byte[]? RawBytes = null);

/// <summary>
/// Scans OpenXML (<c>.docx</c> packages, <c>WordOpenXML</c> selection XML), SVG files, and OLE streams
/// to detect Word OMML, MathType OLE (<c>Equation.DSMT4</c>/<c>Equation Native</c>), and Embedded SVG-MathType equations.
/// </summary>
public static class EquationDetector
{
    public static IReadOnlyList<DetectedEquation> ScanDocx(string docxPath)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(docxPath);
        using var fs = new FileStream(docxPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        return ScanDocx(fs);
    }

    public static IReadOnlyList<DetectedEquation> ScanDocx(Stream docxStream)
    {
        ArgumentNullException.ThrowIfNull(docxStream);
        using var archive = new ZipArchive(docxStream, ZipArchiveMode.Read, leaveOpen: true);
        var results = new List<DetectedEquation>();

        // 1. Scan XML parts (document.xml, headers, footers, footnotes, endnotes)
        foreach (var entry in archive.Entries)
        {
            if (entry.FullName.StartsWith("word/", StringComparison.OrdinalIgnoreCase) &&
                entry.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) &&
                !entry.FullName.Contains("_rels/", StringComparison.OrdinalIgnoreCase))
            {
                using var s = entry.Open();
                using var reader = new StreamReader(s, Encoding.UTF8);
                string xml = reader.ReadToEnd();
                results.AddRange(ScanOpenXml(xml, entry.FullName));
            }
        }

        // 2. Scan OLE embeddings (word/embeddings/*.bin)
        foreach (var entry in archive.Entries)
        {
            if (entry.FullName.StartsWith("word/embeddings/", StringComparison.OrdinalIgnoreCase) &&
                entry.FullName.EndsWith(".bin", StringComparison.OrdinalIgnoreCase))
            {
                using var s = entry.Open();
                using var ms = new MemoryStream();
                s.CopyTo(ms);
                byte[] bytes = ms.ToArray();

                var detected = TryDetectOleBytes(bytes, entry.FullName);
                if (detected is not null)
                    results.Add(detected);
            }
        }

        // 3. Scan embedded SVGs (word/media/*.svg)
        foreach (var entry in archive.Entries)
        {
            if (entry.FullName.StartsWith("word/media/", StringComparison.OrdinalIgnoreCase) &&
                entry.FullName.EndsWith(".svg", StringComparison.OrdinalIgnoreCase))
            {
                using var s = entry.Open();
                using var reader = new StreamReader(s, Encoding.UTF8);
                string svg = reader.ReadToEnd();
                if (SvgMathConverter.IsMathTypeSvg(svg))
                {
                    results.Add(new DetectedEquation(
                        DetectedEquationKind.EmbeddedSvgMathType,
                        entry.FullName,
                        SvgMathConverter.FromSvg(svg),
                        RawText: svg));
                }
            }
        }

        return results;
    }

    public static IReadOnlyList<DetectedEquation> ScanOpenXml(string xmlContent, string sourceName = "selection.xml")
    {
        if (string.IsNullOrWhiteSpace(xmlContent))
            return Array.Empty<DetectedEquation>();

        var results = new List<DetectedEquation>();
        var doc = XDocument.Parse(xmlContent);
        if (doc.Root is null)
            return results;

        int omathIndex = 0;
        foreach (var oMath in doc.Descendants().Where(e => e.Name.LocalName == "oMath"))
        {
            // Skip if nested inside another oMath
            if (oMath.Ancestors().Any(a => a.Name.LocalName == "oMath"))
                continue;

            results.Add(new DetectedEquation(
                DetectedEquationKind.WordOmml,
                $"{sourceName}#oMath[{omathIndex++}]",
                OmmlConverter.FromOmmlElement(oMath),
                RawText: oMath.ToString(SaveOptions.DisableFormatting)));
        }

        // Also detect inline SVG if present directly in XML
        int svgIndex = 0;
        foreach (var svgEl in doc.Descendants().Where(e => e.Name.LocalName == "svg"))
        {
            string svgText = svgEl.ToString(SaveOptions.DisableFormatting);
            if (SvgMathConverter.IsMathTypeSvg(svgText))
            {
                results.Add(new DetectedEquation(
                    DetectedEquationKind.EmbeddedSvgMathType,
                    $"{sourceName}#svg[{svgIndex++}]",
                    SvgMathConverter.FromSvg(svgText),
                    RawText: svgText));
            }
        }

        return results;
    }

    public static bool IsMathTypeOleProgId(string? progId)
    {
        if (string.IsNullOrWhiteSpace(progId))
            return false;
        return progId.StartsWith("Equation.DSMT", StringComparison.OrdinalIgnoreCase)
            || progId.Equals("Equation.3", StringComparison.OrdinalIgnoreCase)
            || progId.Equals("Equation.2", StringComparison.OrdinalIgnoreCase)
            || progId.Equals("Equation", StringComparison.OrdinalIgnoreCase);
    }

    public static DetectedEquation? TryDetectOleBytes(byte[] bytes, string location = "Equation Native")
    {
        if (bytes is null || bytes.Length < 6)
            return null;

        byte[]? mtefPayload = OleCompoundFileReader.IsOleCompoundFile(bytes)
            ? OleCompoundFileReader.TryExtractEquationNative(bytes)
            : bytes;

        if (mtefPayload is null || mtefPayload.Length < 6)
            return null;

        try
        {
            var ast = MtefConverter.FromBytes(mtefPayload);
            return new DetectedEquation(
                DetectedEquationKind.MathTypeOle,
                location,
                ast,
                RawBytes: mtefPayload);
        }
        catch
        {
            return null;
        }
    }

    public static DetectedEquation? DetectFromStream(Stream stream, string location = "stream")
    {
        ArgumentNullException.ThrowIfNull(stream);
        using var ms = new MemoryStream();
        stream.CopyTo(ms);
        byte[] bytes = ms.ToArray();

        // Check ZIP (.docx)
        if (bytes.Length >= 4 && bytes[0] == 0x50 && bytes[1] == 0x4B)
        {
            ms.Position = 0;
            return ScanDocx(ms).FirstOrDefault();
        }

        // Check OLE2 or raw MTEF
        var ole = TryDetectOleBytes(bytes, location);
        if (ole is not null)
            return ole;

        // Check UTF-8 XML / SVG
        string text = Encoding.UTF8.GetString(bytes).TrimStart('\uFEFF', ' ', '\t', '\r', '\n');
        if (text.StartsWith('<'))
        {
            if (text.Contains("<svg", StringComparison.OrdinalIgnoreCase) && SvgMathConverter.IsMathTypeSvg(text))
            {
                return new DetectedEquation(
                    DetectedEquationKind.EmbeddedSvgMathType,
                    location,
                    SvgMathConverter.FromSvg(text),
                    RawText: text);
            }
            return ScanOpenXml(text, location).FirstOrDefault();
        }

        return null;
    }
}
