using System.Globalization;
using System.Text;
using System.Xml.Linq;
using OpenMathTool.Core.Ast;

namespace OpenMathTool.Core.Converters;

/// <summary>
/// Renders <see cref="MathNode"/> to clean SVG and embeds/extracts MTEF, MathML, and LaTeX metadata
/// for lossless round-trip detection.
/// </summary>
public static class SvgMathConverter
{
    public static readonly XNamespace SvgNs = "http://www.w3.org/2000/svg";
    public static readonly XNamespace OmtNs = "https://openmathtool.org/ns/1.0";

    private const double BaseFontSize = 20.0;
    private const double Padding = 8.0;

    public static string ToSvg(MathNode node, bool embedMetadata = true, string color = "#000000")
    {
        var box = Measure(node, BaseFontSize);
        double width = Math.Max(20, box.Width + Padding * 2);
        double height = Math.Max(24, box.Height + Padding * 2);

        var svg = new XElement(SvgNs + "svg",
            new XAttribute("xmlns", SvgNs.NamespaceName),
            new XAttribute("width", Fmt(width)),
            new XAttribute("height", Fmt(height)),
            new XAttribute("viewBox", $"0 0 {Fmt(width)} {Fmt(height)}"),
            new XAttribute("role", "math"));

        if (embedMetadata)
        {
            byte[] mtefBytes = MtefConverter.ToBytes(node, includeOleHeader: true);
            string mtefB64 = Convert.ToBase64String(mtefBytes);
            string latex = LatexConverter.ToLatex(node);

            svg.SetAttributeValue("data-mtef", mtefB64);
            svg.SetAttributeValue("data-latex", latex);
            svg.SetAttributeValue("data-generator", "OpenMathTool");

            var metadata = new XElement(SvgNs + "metadata",
                MathMlConverter.ToMathMlElement(node, includeNamespace: true),
                OmmlConverter.ToOmmlElement(node),
                new XElement(OmtNs + "mtef", new XAttribute("encoding", "base64"), mtefB64));
            svg.Add(metadata);
        }

        var g = new XElement(SvgNs + "g",
            new XAttribute("fill", color),
            new XAttribute("stroke", color),
            new XAttribute("font-family", "Cambria Math, Latin Modern Math, Times New Roman, serif"));

        Render(box, Padding, Padding + box.Ascent, g);
        svg.Add(g);

        return svg.ToString(SaveOptions.DisableFormatting);
    }

    public static bool IsMathTypeSvg(string svgContent)
    {
        if (string.IsNullOrWhiteSpace(svgContent))
            return false;
        return svgContent.Contains("data-mtef", StringComparison.OrdinalIgnoreCase)
            || svgContent.Contains("http://www.w3.org/1998/Math/MathML", StringComparison.OrdinalIgnoreCase)
            || svgContent.Contains("https://openmathtool.org/ns/1.0", StringComparison.OrdinalIgnoreCase);
    }

    public static bool TryExtractMtef(string svgContent, out byte[]? mtefBytes)
    {
        mtefBytes = null;
        if (string.IsNullOrWhiteSpace(svgContent))
            return false;

        try
        {
            var doc = XDocument.Parse(svgContent);
            var root = doc.Root;
            if (root is null) return false;

            string? b64 = root.Attribute("data-mtef")?.Value;
            if (string.IsNullOrWhiteSpace(b64))
            {
                b64 = root.Descendants()
                    .FirstOrDefault(e => e.Name.LocalName == "mtef")
                    ?.Value;
            }

            if (!string.IsNullOrWhiteSpace(b64))
            {
                mtefBytes = Convert.FromBase64String(b64.Trim());
                return true;
            }
        }
        catch
        {
            // Ignore malformed SVG
        }
        return false;
    }

    public static MathNode FromSvg(string svgContent)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(svgContent);

        var doc = XDocument.Parse(svgContent);
        var root = doc.Root ?? throw new InvalidOperationException("Empty SVG document.");

        if (root.Attribute("data-generator")?.Value == "OpenMathTool")
        {
            var ommlEl = root.Descendants().FirstOrDefault(e => e.Name.LocalName == "oMath");
            if (ommlEl is not null)
                return OmmlConverter.FromOmmlElement(ommlEl);
        }

        if (TryExtractMtef(svgContent, out var mtefBytes) && mtefBytes is not null)
            return MtefConverter.FromBytes(mtefBytes);

        var mathEl = root.Descendants().FirstOrDefault(e => e.Name.LocalName == "math");
        if (mathEl is not null)
            return MathMlConverter.FromMathMlElement(mathEl);

        string? latex = root.Attribute("data-latex")?.Value;
        if (!string.IsNullOrWhiteSpace(latex))
            return LatexConverter.FromLatex(latex);

        throw new InvalidOperationException("SVG does not contain embedded MTEF, MathML, or LaTeX metadata.");
    }

    private sealed record LayoutBox(
        MathNode Node,
        double Width,
        double Ascent,
        double Descent,
        double FontSize,
        List<LayoutBox> Children)
    {
        public double Height => Ascent + Descent;
    }

    private static LayoutBox Measure(MathNode node, double fontSize)
    {
        switch (node)
        {
            case MathRowNode row:
            {
                var kids = row.Children.Select(c => Measure(c, fontSize)).ToList();
                if (kids.Count == 0)
                    return new LayoutBox(node, fontSize * 0.4, fontSize * 0.75, fontSize * 0.25, fontSize, kids);

                double w = kids.Sum(k => k.Width) + Math.Max(0, kids.Count - 1) * (fontSize * 0.12);
                double asc = kids.Max(k => k.Ascent);
                double desc = kids.Max(k => k.Descent);
                return new LayoutBox(node, w, asc, desc, fontSize, kids);
            }

            case MathFractionNode frac:
            {
                double subSize = fontSize * 0.82;
                var num = Measure(frac.Numerator, subSize);
                var den = Measure(frac.Denominator, subSize);
                double w = Math.Max(num.Width, den.Width) + fontSize * 0.4;
                double gap = fontSize * 0.18;
                double asc = num.Height + gap + fontSize * 0.25;
                double desc = den.Height + gap - fontSize * 0.25;
                return new LayoutBox(node, w, asc, Math.Max(desc, fontSize * 0.3), fontSize, [num, den]);
            }

            case MathRadicalNode rad:
            {
                var body = Measure(rad.Radicand, fontSize);
                var kids = new List<LayoutBox> { body };
                double idxW = 0;
                if (rad.Index is not null)
                {
                    var idx = Measure(rad.Index, fontSize * 0.6);
                    kids.Add(idx);
                    idxW = idx.Width;
                }
                double hookW = Math.Max(fontSize * 0.65, idxW + fontSize * 0.3);
                return new LayoutBox(node, hookW + body.Width + fontSize * 0.2, body.Ascent + fontSize * 0.25, body.Descent + fontSize * 0.1, fontSize, kids);
            }

            case MathScriptNode script:
            {
                var baseBox = Measure(script.Base, fontSize);
                double sSize = fontSize * 0.7;
                var kids = new List<LayoutBox> { baseBox };
                double subW = 0, supW = 0, asc = baseBox.Ascent, desc = baseBox.Descent;

                if (script.Subscript is not null)
                {
                    var sub = Measure(script.Subscript, sSize);
                    kids.Add(sub);
                    subW = sub.Width;
                    desc = Math.Max(desc, baseBox.Descent + sub.Height * 0.55);
                }
                if (script.Superscript is not null)
                {
                    var sup = Measure(script.Superscript, sSize);
                    kids.Add(sup);
                    supW = sup.Width;
                    asc = Math.Max(asc, baseBox.Ascent + sup.Height * 0.55);
                }

                return new LayoutBox(node, baseBox.Width + Math.Max(subW, supW) + fontSize * 0.08, asc, desc, fontSize, kids);
            }

            case MathLargeOpNode op:
            {
                double symSize = fontSize * 1.4;
                string sym = string.IsNullOrEmpty(op.OperatorSymbol) ? MathLargeOpNode.DefaultSymbol(op.Kind) : op.OperatorSymbol;
                double symW = Math.Max(symSize * 0.7, sym.Length * symSize * 0.55);
                var kids = new List<LayoutBox>();
                double limW = 0, asc = symSize * 0.75, desc = symSize * 0.35;

                if (op.LowerLimit is not null)
                {
                    var low = Measure(op.LowerLimit, fontSize * 0.68);
                    kids.Add(low);
                    limW = Math.Max(limW, low.Width);
                    desc += low.Height * 0.9;
                }
                if (op.UpperLimit is not null)
                {
                    var up = Measure(op.UpperLimit, fontSize * 0.68);
                    kids.Add(up);
                    limW = Math.Max(limW, up.Width);
                    asc += up.Height * 0.9;
                }
                double bodyW = 0;
                if (op.Body is not null)
                {
                    var body = Measure(op.Body, fontSize);
                    kids.Add(body);
                    bodyW = body.Width + fontSize * 0.25;
                    asc = Math.Max(asc, body.Ascent);
                    desc = Math.Max(desc, body.Descent);
                }
                return new LayoutBox(node, Math.Max(symW, limW) + bodyW, asc, desc, fontSize, kids);
            }

            case MathMatrixNode mat:
            {
                var cellBoxes = new List<LayoutBox>();
                int cols = mat.ColumnCount;
                double[] colWidths = new double[cols];
                double totalH = 0;

                foreach (var row in mat.Rows)
                {
                    double rowH = fontSize * 1.1;
                    for (int c = 0; c < row.Count; c++)
                    {
                        var cb = Measure(row[c], fontSize * 0.9);
                        cellBoxes.Add(cb);
                        colWidths[c] = Math.Max(colWidths[c], cb.Width);
                        rowH = Math.Max(rowH, cb.Height + fontSize * 0.2);
                    }
                    totalH += rowH;
                }
                double totalW = colWidths.Sum() + Math.Max(0, cols - 1) * fontSize * 0.6 + fontSize * 0.4;
                return new LayoutBox(node, totalW, totalH * 0.55, totalH * 0.45, fontSize, cellBoxes);
            }

            case MathFenceNode fence:
            {
                var inner = Measure(fence.Content, fontSize);
                double delW = fontSize * 0.45;
                return new LayoutBox(node, inner.Width + delW * 2, inner.Ascent + fontSize * 0.1, inner.Descent + fontSize * 0.1, fontSize, [inner]);
            }

            case MathAccentNode acc:
            {
                var baseBox = Measure(acc.Base, fontSize);
                var kids = new List<LayoutBox> { baseBox };
                double extraAsc = fontSize * 0.35;
                double extraDesc = 0;
                if (acc.Kind is AccentKind.Underline or AccentKind.UnderBrace or AccentKind.UnderArrow or AccentKind.UnderCustom)
                {
                    extraAsc = 0;
                    extraDesc = fontSize * 0.35;
                }
                if (acc.Label is not null)
                {
                    var lbl = Measure(acc.Label, fontSize * 0.65);
                    kids.Add(lbl);
                    if (extraDesc > 0) extraDesc += lbl.Height;
                    else extraAsc += lbl.Height;
                }
                return new LayoutBox(node, baseBox.Width, baseBox.Ascent + extraAsc, baseBox.Descent + extraDesc, fontSize, kids);
            }

            case MathSpaceNode sp:
            {
                double w = sp.Kind switch
                {
                    SpaceKind.NegativeThin => 0,
                    SpaceKind.Thin => fontSize * 0.2,
                    SpaceKind.Thick => fontSize * 0.45,
                    SpaceKind.Quad => fontSize,
                    SpaceKind.DoubleQuad => fontSize * 2,
                    _ => fontSize * 0.3
                };
                return new LayoutBox(node, w, fontSize * 0.75, fontSize * 0.25, fontSize, []);
            }

            default:
            {
                string txt = GetLeafText(node);
                double effSize = GetEffectiveFontSize(node, fontSize);
                double w = Math.Max(effSize * 0.4, txt.Length * effSize * 0.56);
                return new LayoutBox(node, w, effSize * 0.78, effSize * 0.24, effSize, []);
            }
        }
    }

    private static void Render(LayoutBox box, double x, double baselineY, XElement g)
    {
        switch (box.Node)
        {
            case MathRowNode:
            {
                double cx = x;
                foreach (var kid in box.Children)
                {
                    Render(kid, cx, baselineY, g);
                    cx += kid.Width + box.FontSize * 0.12;
                }
                break;
            }

            case MathFractionNode frac:
            {
                var num = box.Children[0];
                var den = box.Children[1];
                double barY = baselineY - box.FontSize * 0.28;
                double numX = x + (box.Width - num.Width) / 2;
                double denX = x + (box.Width - den.Width) / 2;
                Render(num, numX, barY - box.FontSize * 0.18 - num.Descent, g);
                Render(den, denX, barY + box.FontSize * 0.18 + den.Ascent, g);
                if (frac.HasBar)
                {
                    g.Add(new XElement(SvgNs + "line",
                        new XAttribute("x1", Fmt(x + 2)),
                        new XAttribute("y1", Fmt(barY)),
                        new XAttribute("x2", Fmt(x + box.Width - 2)),
                        new XAttribute("y2", Fmt(barY)),
                        new XAttribute("stroke-width", "1.4")));
                }
                break;
            }

            case MathRadicalNode:
            {
                var body = box.Children[0];
                double hookW = box.Width - body.Width - box.FontSize * 0.2;
                double topY = baselineY - body.Ascent - box.FontSize * 0.15;
                double botY = baselineY + body.Descent;
                double midY = baselineY - body.Ascent * 0.2;

                if (box.Children.Count > 1)
                    Render(box.Children[1], x, midY - box.FontSize * 0.2, g);

                string path = $"M {Fmt(x + hookW * 0.15)},{Fmt(midY)} L {Fmt(x + hookW * 0.45)},{Fmt(botY)} L {Fmt(x + hookW * 0.9)},{Fmt(topY)} L {Fmt(x + box.Width)},{Fmt(topY)}";
                g.Add(new XElement(SvgNs + "path",
                    new XAttribute("d", path),
                    new XAttribute("fill", "none"),
                    new XAttribute("stroke-width", "1.4")));
                Render(body, x + hookW, baselineY, g);
                break;
            }

            case MathScriptNode script:
            {
                var baseBox = box.Children[0];
                Render(baseBox, x, baselineY, g);
                int idx = 1;
                double sx = x + baseBox.Width + box.FontSize * 0.06;
                if (script.Subscript is not null)
                    Render(box.Children[idx++], sx, baselineY + box.FontSize * 0.32, g);
                if (script.Superscript is not null)
                    Render(box.Children[idx], sx, baselineY - baseBox.Ascent * 0.55, g);
                break;
            }

            case MathLargeOpNode op:
            {
                string sym = string.IsNullOrEmpty(op.OperatorSymbol) ? MathLargeOpNode.DefaultSymbol(op.Kind) : op.OperatorSymbol;
                double symSize = box.FontSize * 1.4;
                double symW = Math.Max(symSize * 0.7, sym.Length * symSize * 0.55);
                g.Add(CreateTextElement(sym, x, baselineY + symSize * 0.1, symSize, isItalic: false));

                int idx = 0;
                double cx = x + symW / 2;
                if (op.LowerLimit is not null)
                {
                    var low = box.Children[idx++];
                    Render(low, cx - low.Width / 2, baselineY + symSize * 0.4 + low.Ascent, g);
                }
                if (op.UpperLimit is not null)
                {
                    var up = box.Children[idx++];
                    Render(up, cx - up.Width / 2, baselineY - symSize * 0.7 - up.Descent, g);
                }
                if (op.Body is not null)
                {
                    var body = box.Children[idx];
                    Render(body, x + symW + box.FontSize * 0.25, baselineY, g);
                }
                break;
            }

            case MathMatrixNode mat:
            {
                int cols = mat.ColumnCount;
                double[] colWidths = new double[cols];
                int k = 0;
                foreach (var row in mat.Rows)
                    for (int c = 0; c < row.Count; c++)
                        colWidths[c] = Math.Max(colWidths[c], box.Children[k++].Width);

                double cy = baselineY - box.Ascent + box.FontSize;
                k = 0;
                foreach (var row in mat.Rows)
                {
                    double cx = x + box.FontSize * 0.2;
                    double rowH = box.FontSize * 1.1;
                    for (int c = 0; c < row.Count; c++)
                    {
                        var cb = box.Children[k++];
                        Render(cb, cx + (colWidths[c] - cb.Width) / 2, cy, g);
                        cx += colWidths[c] + box.FontSize * 0.6;
                        rowH = Math.Max(rowH, cb.Height + box.FontSize * 0.2);
                    }
                    cy += rowH;
                }
                break;
            }

            case MathFenceNode fence:
            {
                var inner = box.Children[0];
                double delW = box.FontSize * 0.45;
                g.Add(CreateTextElement(fence.OpenDelimiter, x, baselineY, box.FontSize * 1.15, isItalic: false));
                Render(inner, x + delW, baselineY, g);
                g.Add(CreateTextElement(fence.CloseDelimiter, x + delW + inner.Width, baselineY, box.FontSize * 1.15, isItalic: false));
                break;
            }

            case MathAccentNode acc:
            {
                var baseBox = box.Children[0];
                Render(baseBox, x, baselineY, g);
                bool isUnder = acc.Kind is AccentKind.Underline or AccentKind.UnderBrace or AccentKind.UnderArrow or AccentKind.UnderCustom;
                if (acc.Kind is AccentKind.Overline or AccentKind.Underline)
                {
                    double y = isUnder ? baselineY + baseBox.Descent + 2 : baselineY - baseBox.Ascent - 2;
                    g.Add(new XElement(SvgNs + "line",
                        new XAttribute("x1", Fmt(x)),
                        new XAttribute("y1", Fmt(y)),
                        new XAttribute("x2", Fmt(x + baseBox.Width)),
                        new XAttribute("y2", Fmt(y)),
                        new XAttribute("stroke-width", "1.3")));
                }
                else
                {
                    string sym = acc.Symbol ?? acc.Kind switch
                    {
                        AccentKind.Hat => "^",
                        AccentKind.Tilde => "~",
                        AccentKind.Vec or AccentKind.OverArrow => "\u2192",
                        AccentKind.Dot => "\u02D9",
                        AccentKind.DoubleDot => "\u00A8",
                        _ => "\u00AF"
                    };
                    double y = isUnder ? baselineY + baseBox.Descent + box.FontSize * 0.3 : baselineY - baseBox.Ascent - 2;
                    g.Add(CreateTextElement(sym, x + baseBox.Width * 0.25, y, box.FontSize * 0.85, isItalic: false));
                }
                break;
            }

            case MathSpaceNode:
                break;

            default:
            {
                bool isItalic = box.Node is MathIdentifierNode id && id.Variant is MathVariant.Italic or MathVariant.BoldItalic
                                || box.Node is MathTextNode { IsItalic: true };
                bool isBold = box.Node is MathIdentifierNode idb && idb.Variant is MathVariant.Bold or MathVariant.BoldItalic
                              || box.Node is MathTextNode { IsBold: true };
                string? fontFamily = GetFontFamily(box.Node);
                g.Add(CreateTextElement(GetLeafText(box.Node), x, baselineY, box.FontSize, isItalic, isBold, fontFamily, preserveSpaces: box.Node is MathTextNode));
                break;
            }
        }
    }

    private static XElement CreateTextElement(
        string text,
        double x,
        double y,
        double fontSize,
        bool isItalic,
        bool isBold = false,
        string? fontFamily = null,
        bool preserveSpaces = false)
    {
        var el = new XElement(SvgNs + "text",
            new XAttribute("x", Fmt(x)),
            new XAttribute("y", Fmt(y)),
            new XAttribute("font-size", Fmt(fontSize)),
            new XAttribute("stroke", "none"),
            text);
        if (preserveSpaces || (text.Length > 0 && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[^1]) || text.Contains("  ", StringComparison.Ordinal))))
            el.SetAttributeValue(XNamespace.Xml + "space", "preserve");
        if (!string.IsNullOrWhiteSpace(fontFamily))
            el.SetAttributeValue("font-family", fontFamily);
        if (isItalic)
            el.SetAttributeValue("font-style", "italic");
        if (isBold)
            el.SetAttributeValue("font-weight", "bold");
        return el;
    }

    private static double GetEffectiveFontSize(MathNode node, double baseSize)
    {
        double? pt = node switch
        {
            MathTextNode t => t.FontSizePt,
            MathIdentifierNode i => i.FontSizePt,
            MathNumberNode n => n.FontSizePt,
            MathOperatorNode o => o.FontSizePt,
            _ => null
        };
        if (pt.HasValue && pt.Value > 0)
            return pt.Value * (BaseFontSize / 12.0);

        var size = node switch
        {
            MathTextNode t => t.Size,
            MathIdentifierNode i => i.Size,
            MathNumberNode n => n.Size,
            MathOperatorNode o => o.Size,
            _ => MathSizeKind.Full
        };
        return size switch
        {
            MathSizeKind.Subscript => baseSize * 0.70,
            MathSizeKind.SubSubscript => baseSize * 0.55,
            MathSizeKind.Symbol => baseSize * 1.25,
            MathSizeKind.SubSymbol => baseSize * 0.85,
            _ => baseSize
        };
    }

    private static string? GetFontFamily(MathNode node) => node switch
    {
        MathTextNode t => t.FontFamily,
        MathIdentifierNode i => i.FontFamily,
        MathNumberNode n => n.FontFamily,
        MathOperatorNode o => o.FontFamily,
        _ => null
    };

    private static string GetLeafText(MathNode node) => node switch
    {
        MathIdentifierNode id => id.Text,
        MathNumberNode num => num.Text,
        MathOperatorNode op => op.Text,
        MathTextNode txt => txt.Text,
        _ => ""
    };

    private static string Fmt(double v) => v.ToString("0.##", CultureInfo.InvariantCulture);
}
