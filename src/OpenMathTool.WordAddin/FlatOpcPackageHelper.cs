using System.IO.Compression;
using System.Xml.Linq;

namespace OpenMathTool.WordAddin;

/// <summary>
/// Kinds of equations detected in Word documents or selections.
/// </summary>
public enum EquationKind
{
    WordOmml,
    MathTypeOle,
    SvgMathType
}

/// <summary>
/// Represents an equation detected in a Word document, selection, Flat OPC XML, or .docx package.
/// </summary>
public sealed record DetectedEquation(
    EquationKind Kind,
    string LocationDescription,
    string? OmmlXml = null,
    byte[]? MtefBytes = null,
    string? SvgContent = null,
    string? PartName = null,
    string? RelationshipId = null);

/// <summary>
/// Pure C# helper for inspecting and constructing WordprocessingML, Flat OPC XML, and .docx packages.
/// Works identically across Word 2007-365 without PIAs.
/// </summary>
public static class FlatOpcPackageHelper
{
    public static readonly XNamespace PkgNs = "http://schemas.microsoft.com/office/2006/xmlPackage";
    public static readonly XNamespace WNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    public static readonly XNamespace MNs = "http://schemas.openxmlformats.org/officeDocument/2006/math";
    public static readonly XNamespace RNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    public static readonly XNamespace ONs = "urn:schemas-microsoft-com:office:office";
    public static readonly XNamespace ANs = "http://schemas.openxmlformats.org/drawingml/2006/main";
    public static readonly XNamespace RelNs = "http://schemas.openxmlformats.org/package/2006/relationships";

    /// <summary>
    /// Checks whether a COM OLE ProgID corresponds to a MathType / Microsoft Equation 3.0 object.
    /// </summary>
    public static bool IsMathTypeProgId(string? progId)
    {
        if (string.IsNullOrWhiteSpace(progId))
            return false;

        return progId.Equals("Equation.DSMT4", StringComparison.OrdinalIgnoreCase)
            || progId.Equals("Equation.3", StringComparison.OrdinalIgnoreCase)
            || progId.StartsWith("Equation.", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Checks whether an SVG string contains embedded MathType/MTEF or MathML metadata.
    /// </summary>
    public static bool IsEmbeddedMathTypeSvg(string? svgContent)
    {
        if (string.IsNullOrWhiteSpace(svgContent))
            return false;

        return svgContent.Contains("data-mtef", StringComparison.OrdinalIgnoreCase)
            || svgContent.Contains("openmathtool", StringComparison.OrdinalIgnoreCase)
            || svgContent.Contains("http://www.w3.org/1998/Math/MathML", StringComparison.OrdinalIgnoreCase)
            || (svgContent.Contains("<metadata", StringComparison.OrdinalIgnoreCase)
                && (svgContent.Contains("mtef", StringComparison.OrdinalIgnoreCase)
                    || svgContent.Contains("<math", StringComparison.OrdinalIgnoreCase)));
    }

    /// <summary>
    /// Extracts the WordprocessingML &lt;w:position w:val="..."/&gt; baseline offset in points (half-points / 2),
    /// or returns null if not present.
    /// </summary>
    public static float? ExtractPositionPoints(string? xml)
    {
        if (string.IsNullOrWhiteSpace(xml))
            return null;

        try
        {
            var doc = XDocument.Parse(xml);
            var posElem = doc.Descendants(WNs + "position").FirstOrDefault();
            string? valStr = posElem?.Attribute(WNs + "val")?.Value
                ?? posElem?.Attribute("val")?.Value;

            if (int.TryParse(valStr, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int halfPts)
                && halfPts != 0)
            {
                return halfPts / 2f;
            }
        }
        catch
        {
            // Fall back to string scan if fragment is partial XML
            const string marker = "w:position w:val=\"";
            int idx = xml.IndexOf(marker, StringComparison.OrdinalIgnoreCase);
            if (idx >= 0)
            {
                int start = idx + marker.Length;
                int end = xml.IndexOf('"', start);
                if (end > start && int.TryParse(xml.AsSpan(start, end - start), out int halfPts) && halfPts != 0)
                    return halfPts / 2f;
            }
        }

        return null;
    }

    /// <summary>
    /// Wraps an OMML element (&lt;m:oMath&gt; or &lt;m:oMathPara&gt;) in a WordprocessingML document
    /// suitable for Word's Range.InsertXML(...).
    /// </summary>
    public static string WrapOmmlForInsertXml(string ommlXml)
    {
        var trimmed = ommlXml.Trim();
        if (trimmed.StartsWith("<pkg:package", StringComparison.OrdinalIgnoreCase)
            || trimmed.StartsWith("<w:document", StringComparison.OrdinalIgnoreCase))
        {
            return trimmed;
        }

        XElement mathElement;
        try
        {
            mathElement = XElement.Parse(trimmed);
        }
        catch
        {
            // Ensure default m namespace if caller omitted xmlns:m
            mathElement = XElement.Parse($"<m:oMath xmlns:m=\"{MNs.NamespaceName}\">{trimmed}</m:oMath>");
        }

        // Ensure m namespace declaration is present
        if (mathElement.Name.Namespace == XNamespace.None)
        {
            mathElement = EnsureNamespace(mathElement, MNs);
        }

        var doc = new XDocument(
            new XElement(WNs + "document",
                new XAttribute(XNamespace.Xmlns + "w", WNs.NamespaceName),
                new XAttribute(XNamespace.Xmlns + "m", MNs.NamespaceName),
                new XElement(WNs + "body",
                    new XElement(WNs + "p", mathElement))));

        return doc.ToString(SaveOptions.DisableFormatting);
    }

    /// <summary>
    /// Extracts all &lt;m:oMath&gt; (or &lt;m:oMathPara&gt;) XML strings from Flat OPC XML or WordprocessingML.
    /// </summary>
    public static IReadOnlyList<string> ExtractOmmlElements(string xml)
    {
        if (string.IsNullOrWhiteSpace(xml))
            return [];

        var doc = XDocument.Parse(xml);
        var results = new List<string>();

        // If it's Flat OPC, inspect /word/document.xml part; otherwise inspect the root directly.
        var docRoot = GetWordDocumentRoot(doc);
        if (docRoot is null)
            return [];

        foreach (var oMath in docRoot.Descendants(MNs + "oMath"))
        {
            results.Add(oMath.ToString(SaveOptions.DisableFormatting));
        }

        return results;
    }

    /// <summary>
    /// Scans a Word Flat OPC XML string (from Range.WordOpenXML or Document.WordOpenXML)
    /// and detects Word OMML equations, MathType OLE objects, and embedded SVG-MathType images.
    /// </summary>
    public static IReadOnlyList<DetectedEquation> ScanFlatOpc(string flatOpcXml)
    {
        if (string.IsNullOrWhiteSpace(flatOpcXml))
            return [];

        var doc = XDocument.Parse(flatOpcXml);
        var parts = new Dictionary<string, XElement>(StringComparer.OrdinalIgnoreCase);

        if (doc.Root?.Name == PkgNs + "package")
        {
            foreach (var part in doc.Root.Elements(PkgNs + "part"))
            {
                string? name = part.Attribute(PkgNs + "name")?.Value;
                if (!string.IsNullOrEmpty(name))
                    parts[name] = part;
            }
        }

        // Build relationship map from /word/_rels/document.xml.rels
        var relTargets = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (parts.TryGetValue("/word/_rels/document.xml.rels", out var relsPart))
        {
            var relsXml = relsPart.Element(PkgNs + "xmlData")?.Elements().FirstOrDefault();
            if (relsXml is not null)
            {
                foreach (var rel in relsXml.Elements(RelNs + "Relationship"))
                {
                    string? id = rel.Attribute("Id")?.Value;
                    string? target = rel.Attribute("Target")?.Value;
                    if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(target))
                        relTargets[id] = NormalizeWordPartPath(target);
                }
            }
        }

        var docRoot = GetWordDocumentRoot(doc);
        if (docRoot is null)
            return [];

        return ScanDocumentXml(docRoot, relTargets, partPath =>
        {
            if (parts.TryGetValue(partPath, out var part))
            {
                string? b64 = part.Element(PkgNs + "binaryData")?.Value;
                if (!string.IsNullOrWhiteSpace(b64))
                    return Convert.FromBase64String(b64);

                var xmlData = part.Element(PkgNs + "xmlData")?.Elements().FirstOrDefault();
                if (xmlData is not null)
                    return System.Text.Encoding.UTF8.GetBytes(xmlData.ToString(SaveOptions.DisableFormatting));
            }
            return null;
        });
    }

    /// <summary>
    /// Scans a .docx ZIP stream and detects Word OMML, MathType OLE, and embedded SVG-MathType equations.
    /// </summary>
    public static IReadOnlyList<DetectedEquation> ScanDocx(Stream docxStream)
    {
        using var archive = new ZipArchive(docxStream, ZipArchiveMode.Read, leaveOpen: true);
        var documentEntry = archive.GetEntry("word/document.xml");
        if (documentEntry is null)
            return [];

        XElement docRoot;
        using (var s = documentEntry.Open())
        {
            docRoot = XDocument.Load(s).Root!;
        }

        var relTargets = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var relsEntry = archive.GetEntry("word/_rels/document.xml.rels");
        if (relsEntry is not null)
        {
            using var s = relsEntry.Open();
            var relsDoc = XDocument.Load(s);
            foreach (var rel in relsDoc.Descendants(RelNs + "Relationship"))
            {
                string? id = rel.Attribute("Id")?.Value;
                string? target = rel.Attribute("Target")?.Value;
                if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(target))
                    relTargets[id] = NormalizeWordPartPath(target);
            }
        }

        return ScanDocumentXml(docRoot, relTargets, partPath =>
        {
            string entryPath = partPath.TrimStart('/');
            var entry = archive.GetEntry(entryPath);
            if (entry is null)
                return null;
            using var es = entry.Open();
            using var ms = new MemoryStream();
            es.CopyTo(ms);
            return ms.ToArray();
        });
    }

    private static IReadOnlyList<DetectedEquation> ScanDocumentXml(
        XElement docRoot,
        Dictionary<string, string> relTargets,
        Func<string, byte[]?> readPartBytes)
    {
        var results = new List<DetectedEquation>();
        int ommlIndex = 0;
        int oleIndex = 0;
        int svgIndex = 0;

        // 1. Word OMML equations
        foreach (var oMath in docRoot.Descendants(MNs + "oMath"))
        {
            ommlIndex++;
            results.Add(new DetectedEquation(
                EquationKind.WordOmml,
                $"Word OMML #{ommlIndex}",
                OmmlXml: oMath.ToString(SaveOptions.DisableFormatting)));
        }

        // 2. MathType OLE objects (<o:OLEObject ProgID="Equation.DSMT4" r:id="rId..."/>)
        foreach (var oleObj in docRoot.Descendants(ONs + "OLEObject"))
        {
            string? progId = oleObj.Attribute("ProgID")?.Value;
            if (!IsMathTypeProgId(progId))
                continue;

            string? rId = oleObj.Attribute(RNs + "id")?.Value;
            string? partPath = rId is not null && relTargets.TryGetValue(rId, out var p) ? p : null;
            byte[]? mtefBytes = null;

            if (partPath is not null)
            {
                byte[]? oleBin = readPartBytes(partPath);
                if (oleBin is not null)
                {
                    mtefBytes = OleCompoundFileReader.TryExtractStream(oleBin, "Equation Native")
                        ?? OleCompoundFileReader.TryExtractStream(oleBin, "EquationNative")
                        ?? OleCompoundFileReader.TryExtractStream(oleBin, "Equation");
                }
            }

            oleIndex++;
            results.Add(new DetectedEquation(
                EquationKind.MathTypeOle,
                $"MathType OLE #{oleIndex} ({progId})",
                MtefBytes: mtefBytes,
                PartName: partPath,
                RelationshipId: rId));
        }

        // 3. Embedded SVG-MathType images (<a:blip r:embed="rId..."/> or <asvg:svgBlip r:embed="rId..."/>)
        var seenRelIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var elem in docRoot.Descendants())
        {
            if (elem.Name.LocalName is not ("blip" or "svgBlip"))
                continue;

            string? rId = elem.Attribute(RNs + "embed")?.Value;
            if (string.IsNullOrEmpty(rId) || !seenRelIds.Add(rId))
                continue;

            if (!relTargets.TryGetValue(rId, out var partPath))
                continue;

            if (!partPath.EndsWith(".svg", StringComparison.OrdinalIgnoreCase))
                continue;

            byte[]? svgBytes = readPartBytes(partPath);
            if (svgBytes is null)
                continue;

            string svgText = System.Text.Encoding.UTF8.GetString(svgBytes);
            if (!IsEmbeddedMathTypeSvg(svgText))
                continue;

            svgIndex++;
            results.Add(new DetectedEquation(
                EquationKind.SvgMathType,
                $"Embedded SVG-MathType #{svgIndex} ({Path.GetFileName(partPath)})",
                SvgContent: svgText,
                PartName: partPath,
                RelationshipId: rId));
        }

        return results;
    }

    private static XElement? GetWordDocumentRoot(XDocument doc)
    {
        if (doc.Root is null)
            return null;

        if (doc.Root.Name == PkgNs + "package")
        {
            var docPart = doc.Root.Elements(PkgNs + "part")
                .FirstOrDefault(p => string.Equals(p.Attribute(PkgNs + "name")?.Value, "/word/document.xml", StringComparison.OrdinalIgnoreCase));
            return docPart?.Element(PkgNs + "xmlData")?.Elements().FirstOrDefault();
        }

        return doc.Root;
    }

    private static string NormalizeWordPartPath(string target)
    {
        string normalized = target.Replace('\\', '/');
        if (normalized.StartsWith('/'))
            return normalized;
        if (normalized.StartsWith("word/", StringComparison.OrdinalIgnoreCase))
            return "/" + normalized;
        return "/word/" + normalized.TrimStart('.', '/');
    }

    private static XElement EnsureNamespace(XElement element, XNamespace ns)
    {
        var copy = new XElement(ns + element.Name.LocalName,
            element.Attributes().Where(a => !a.IsNamespaceDeclaration),
            element.Nodes().Select(n => n is XElement child ? EnsureNamespace(child, ns) : n));
        return copy;
    }
}
