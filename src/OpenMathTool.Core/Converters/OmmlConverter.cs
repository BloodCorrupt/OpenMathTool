using System.Xml.Linq;
using OpenMathTool.Core.Ast;

namespace OpenMathTool.Core.Converters;

/// <summary>
/// Bidirectional converter between Microsoft Word OMML (<c>m:oMath</c>) and <see cref="MathNode"/>.
/// </summary>
public static class OmmlConverter
{
    public static readonly XNamespace MathNs = "http://schemas.openxmlformats.org/officeDocument/2006/math";
    public static readonly XNamespace WordNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    private static readonly HashSet<string> KnownOperators =
    [
        "+", "-", "\u2212", "*", "\u00D7", "\u00B7", "/", "\u00F7", "=", "\u2260", "<", ">", "\u2264", "\u2265",
        "\u00B1", "\u2213", "\u2248", "\u2261", "\u221D", "\u2208", "\u2209", "\u2282", "\u2283", "\u2286", "\u2287",
        "\u222A", "\u2229", "\u2192", "\u2190", "\u2194", "\u21D2", "\u21D4", "\u2200", "\u2203", "\u2207", "\u2202",
        ",", ";", ":", "!", "\u221E", "\u22C5", "\u2227", "\u2228", "\u00AC"
    ];

    public static string ToOmml(MathNode node, bool wrapInPara = false, bool indented = false)
    {
        var el = ToOmmlElement(node, wrapInPara);
        return el.ToString(indented ? SaveOptions.None : SaveOptions.DisableFormatting);
    }

    public static XElement ToOmmlElement(MathNode node, bool wrapInPara = false)
    {
        var oMath = new XElement(MathNs + "oMath",
            new XAttribute(XNamespace.Xmlns + "m", MathNs.NamespaceName),
            new XAttribute(XNamespace.Xmlns + "w", WordNs.NamespaceName));

        AppendChildren(oMath, node);

        if (!wrapInPara)
            return oMath;

        return new XElement(MathNs + "oMathPara",
            new XAttribute(XNamespace.Xmlns + "m", MathNs.NamespaceName),
            new XAttribute(XNamespace.Xmlns + "w", WordNs.NamespaceName),
            oMath);
    }

    public static MathNode FromOmml(string ommlXml)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(ommlXml);
        var doc = XDocument.Parse(ommlXml.Trim());
        if (doc.Root is null)
            return new MathRowNode();
        return FromOmmlElement(doc.Root);
    }

    public static MathNode FromOmmlElement(XElement element)
    {
        ArgumentNullException.ThrowIfNull(element);
        var local = element.Name.LocalName;
        if (local == "oMathPara")
        {
            var inner = element.Elements().Where(e => e.Name.LocalName == "oMath").Select(FromOmmlElement).ToArray();
            return inner.Length == 1 ? inner[0] : new MathRowNode(inner);
        }
        if (local is "oMath" or "e" or "num" or "den" or "deg" or "sub" or "sup" or "lim")
        {
            var children = element.Elements()
                .Where(e => !e.Name.LocalName.EndsWith("Pr", StringComparison.Ordinal))
                .Select(ParseOmmlNode)
                .ToArray();
            return children.Length == 1 ? children[0] : new MathRowNode(children);
        }
        return ParseOmmlNode(element);
    }

    private static void AppendChildren(XElement container, MathNode node)
    {
        if (node is MathRowNode row)
        {
            foreach (var child in row.Children)
                container.Add(ConvertNode(child));
        }
        else
        {
            container.Add(ConvertNode(node));
        }
    }

    private static XElement MakeSlot(string localName, MathNode node)
    {
        var slot = new XElement(MathNs + localName);
        AppendChildren(slot, node);
        return slot;
    }

    private static XElement ConvertNode(MathNode node) => node switch
    {
        MathRowNode row => new XElement(MathNs + "e", row.Children.Select(ConvertNode)),

        MathFractionNode frac => CreateFraction(frac),

        MathRadicalNode rad => CreateRadical(rad),

        MathScriptNode script => CreateScript(script),

        MathLargeOpNode op => CreateLargeOp(op),

        MathMatrixNode mat => CreateMatrix(mat),

        MathFenceNode fence => CreateFence(fence),

        MathAccentNode acc => CreateAccent(acc),

        MathIdentifierNode id => CreateRun(id.Text, id.Variant, isPlainText: false, id.FontFamily, id.FontSizePt),

        MathNumberNode num => CreateRun(num.Text, MathVariant.Normal, isPlainText: false, num.FontFamily, num.FontSizePt),

        MathOperatorNode op => CreateRun(op.Text, MathVariant.Normal, isPlainText: false, op.FontFamily, op.FontSizePt),

        MathTextNode txt => CreateTextRun(txt),

        MathSpaceNode sp => CreateRun(SpaceToChars(sp.Kind), MathVariant.Normal, isPlainText: true),

        _ => new XElement(MathNs + "r", new XElement(MathNs + "t", ""))
    };

    private static XElement CreateFraction(MathFractionNode frac)
    {
        var f = new XElement(MathNs + "f");
        if (!frac.HasBar || frac.IsBeveled)
        {
            var typeVal = !frac.HasBar ? "noBar" : "skw";
            f.Add(new XElement(MathNs + "fPr",
                new XElement(MathNs + "type", new XAttribute(MathNs + "val", typeVal))));
        }
        f.Add(MakeSlot("num", frac.Numerator));
        f.Add(MakeSlot("den", frac.Denominator));
        return f;
    }

    private static XElement CreateRadical(MathRadicalNode rad)
    {
        var r = new XElement(MathNs + "rad");
        if (rad.Index is null)
        {
            r.Add(new XElement(MathNs + "radPr",
                new XElement(MathNs + "degHide", new XAttribute(MathNs + "val", "1"))));
            r.Add(new XElement(MathNs + "deg"));
        }
        else
        {
            r.Add(MakeSlot("deg", rad.Index));
        }
        r.Add(MakeSlot("e", rad.Radicand));
        return r;
    }

    private static XElement CreateScript(MathScriptNode script)
    {
        if (script.IsPreScript)
        {
            var pre = new XElement(MathNs + "sPre");
            pre.Add(MakeSlot("sub", script.Subscript ?? new MathRowNode()));
            pre.Add(MakeSlot("sup", script.Superscript ?? new MathRowNode()));
            pre.Add(MakeSlot("e", script.Base));
            return pre;
        }

        if (script.Subscript is not null && script.Superscript is not null)
        {
            return new XElement(MathNs + "sSubSup",
                MakeSlot("e", script.Base),
                MakeSlot("sub", script.Subscript),
                MakeSlot("sup", script.Superscript));
        }

        if (script.Subscript is not null)
        {
            return new XElement(MathNs + "sSub",
                MakeSlot("e", script.Base),
                MakeSlot("sub", script.Subscript));
        }

        if (script.Superscript is not null)
        {
            return new XElement(MathNs + "sSup",
                MakeSlot("e", script.Base),
                MakeSlot("sup", script.Superscript));
        }

        return ConvertNode(script.Base);
    }

    private static XElement CreateLargeOp(MathLargeOpNode op)
    {
        var chr = string.IsNullOrEmpty(op.OperatorSymbol)
            ? MathLargeOpNode.DefaultSymbol(op.Kind)
            : op.OperatorSymbol;

        var limLoc = op.LimitsAboveBelow ? "undOvr" : "subSup";
        var pr = new XElement(MathNs + "naryPr",
            new XElement(MathNs + "chr", new XAttribute(MathNs + "val", chr)),
            new XElement(MathNs + "limLoc", new XAttribute(MathNs + "val", limLoc)));

        if (op.LowerLimit is null)
            pr.Add(new XElement(MathNs + "subHide", new XAttribute(MathNs + "val", "1")));
        if (op.UpperLimit is null)
            pr.Add(new XElement(MathNs + "supHide", new XAttribute(MathNs + "val", "1")));

        var nary = new XElement(MathNs + "nary", pr);
        nary.Add(op.LowerLimit is not null ? MakeSlot("sub", op.LowerLimit) : new XElement(MathNs + "sub"));
        nary.Add(op.UpperLimit is not null ? MakeSlot("sup", op.UpperLimit) : new XElement(MathNs + "sup"));
        nary.Add(op.Body is not null ? MakeSlot("e", op.Body) : new XElement(MathNs + "e"));
        return nary;
    }

    private static XElement CreateMatrix(MathMatrixNode mat)
    {
        var m = new XElement(MathNs + "m");
        var jc = mat.Alignment switch
        {
            MatrixAlignment.Left => "left",
            MatrixAlignment.Right => "right",
            _ => "center"
        };
        if (mat.ColumnCount > 0)
        {
            m.Add(new XElement(MathNs + "mPr",
                new XElement(MathNs + "mcs",
                    new XElement(MathNs + "mc",
                        new XElement(MathNs + "mcPr",
                            new XElement(MathNs + "count", new XAttribute(MathNs + "val", mat.ColumnCount)),
                            new XElement(MathNs + "mcJc", new XAttribute(MathNs + "val", jc)))))));
        }

        foreach (var row in mat.Rows)
        {
            var mr = new XElement(MathNs + "mr");
            foreach (var cell in row)
                mr.Add(MakeSlot("e", cell));
            m.Add(mr);
        }
        return m;
    }

    private static XElement CreateFence(MathFenceNode fence)
    {
        var dPr = new XElement(MathNs + "dPr",
            new XElement(MathNs + "begChr", new XAttribute(MathNs + "val", fence.OpenDelimiter)),
            new XElement(MathNs + "endChr", new XAttribute(MathNs + "val", fence.CloseDelimiter)));

        if (fence.Separators is { Count: > 0 })
            dPr.Add(new XElement(MathNs + "sepChr", new XAttribute(MathNs + "val", fence.Separators[0])));

        return new XElement(MathNs + "d", dPr, MakeSlot("e", fence.Content));
    }

    private static XElement CreateAccent(MathAccentNode acc)
    {
        if (acc.Kind is AccentKind.Overline or AccentKind.Underline)
        {
            var pos = acc.Kind == AccentKind.Underline ? "bot" : "top";
            return new XElement(MathNs + "bar",
                new XElement(MathNs + "barPr",
                    new XElement(MathNs + "pos", new XAttribute(MathNs + "val", pos))),
                MakeSlot("e", acc.Base));
        }

        if (acc.Kind is AccentKind.OverBrace or AccentKind.UnderBrace or AccentKind.OverCustom or AccentKind.UnderCustom)
        {
            var isUnder = acc.Kind is AccentKind.UnderBrace or AccentKind.UnderCustom;
            var tag = isUnder ? "limLow" : "limUpp";
            var limNode = acc.Label ?? new MathOperatorNode(acc.Symbol ?? (isUnder ? "\u23DF" : "\u23DE"));
            return new XElement(MathNs + tag,
                MakeSlot("e", acc.Base),
                MakeSlot("lim", limNode));
        }

        var chr = acc.Kind switch
        {
            AccentKind.Hat => "\u0302",
            AccentKind.Tilde => "\u0303",
            AccentKind.Bar => "\u0304",
            AccentKind.Vec or AccentKind.OverArrow => "\u20D7",
            AccentKind.Dot => "\u0307",
            AccentKind.DoubleDot => "\u0308",
            AccentKind.TripleDot => "\u20DB",
            _ => acc.Symbol ?? "\u0302"
        };

        return new XElement(MathNs + "acc",
            new XElement(MathNs + "accPr",
                new XElement(MathNs + "chr", new XAttribute(MathNs + "val", chr))),
            MakeSlot("e", acc.Base));
    }

    private static XElement CreateRun(
        string text,
        MathVariant variant,
        bool isPlainText,
        string? fontFamily = null,
        double? fontSizePt = null)
    {
        var r = new XElement(MathNs + "r");
        var rPr = new XElement(MathNs + "rPr");
        if (isPlainText)
            rPr.Add(new XElement(MathNs + "nor"));

        var sty = variant switch
        {
            MathVariant.Normal when !isPlainText => "p",
            MathVariant.Normal when isPlainText => "p",
            MathVariant.Bold => "b",
            MathVariant.BoldItalic => "bi",
            MathVariant.Italic when isPlainText => "i",
            _ => null
        };
        if (sty is not null)
            rPr.Add(new XElement(MathNs + "sty", new XAttribute(MathNs + "val", sty)));

        if (rPr.HasElements)
            r.Add(rPr);

        string effectiveFont = string.IsNullOrWhiteSpace(fontFamily) ? "Cambria Math" : fontFamily;
        var wRPr = new XElement(WordNs + "rPr",
            new XElement(WordNs + "rFonts",
                new XAttribute(WordNs + "ascii", effectiveFont),
                new XAttribute(WordNs + "hAnsi", effectiveFont),
                new XAttribute(WordNs + "cs", effectiveFont)));
        if (fontSizePt.HasValue)
        {
            string halfPts = ((int)Math.Round(fontSizePt.Value * 2)).ToString();
            wRPr.Add(new XElement(WordNs + "sz", new XAttribute(WordNs + "val", halfPts)));
            wRPr.Add(new XElement(WordNs + "szCs", new XAttribute(WordNs + "val", halfPts)));
        }
        r.Add(wRPr);

        var t = new XElement(MathNs + "t", text);
        if (isPlainText || (text.Length > 0 && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[^1]) || text.Contains("  ", StringComparison.Ordinal))))
            t.SetAttributeValue(XNamespace.Xml + "space", "preserve");

        r.Add(t);
        return r;
    }

    private static XElement CreateTextRun(MathTextNode txt)
    {
        var variant = (txt.IsBold, txt.IsItalic) switch
        {
            (true, true) => MathVariant.BoldItalic,
            (true, false) => MathVariant.Bold,
            (false, true) => MathVariant.Italic,
            _ => MathVariant.Normal
        };
        return CreateRun(txt.Text, variant, isPlainText: true, txt.FontFamily, txt.FontSizePt);
    }

    private static string SpaceToChars(SpaceKind kind) => kind switch
    {
        SpaceKind.Quad => "\u2001",
        SpaceKind.DoubleQuad => "\u2001\u2001",
        SpaceKind.Thin => "\u2009",
        _ => " "
    };

    private static MathNode ParseOmmlNode(XElement el)
    {
        var local = el.Name.LocalName;
        return local switch
        {
            "f" => ParseFraction(el),
            "rad" => ParseRadical(el),
            "sSub" => ParseScript(el, hasSub: true, hasSup: false, isPre: false),
            "sSup" => ParseScript(el, hasSub: false, hasSup: true, isPre: false),
            "sSubSup" => ParseScript(el, hasSub: true, hasSup: true, isPre: false),
            "sPre" => ParseScript(el, hasSub: true, hasSup: true, isPre: true),
            "nary" => ParseNary(el),
            "m" => ParseMatrix(el),
            "d" => ParseFence(el),
            "acc" => ParseAcc(el),
            "bar" => ParseBar(el),
            "limUpp" => ParseLim(el, isUnder: false),
            "limLow" => ParseLim(el, isUnder: true),
            "r" => ParseRun(el),
            "e" or "oMath" or "oMathPara" => FromOmmlElement(el),
            "box" or "borderBox" or "groupChr" => ParseContainer(el),
            _ => new MathRowNode()
        };
    }

    private static MathNode ParseContainer(XElement el)
    {
        var e = el.Elements().FirstOrDefault(c => c.Name.LocalName == "e");
        return e is not null ? FromOmmlElement(e) : new MathRowNode();
    }

    private static MathFractionNode ParseFraction(XElement el)
    {
        var typeVal = GetPrVal(el, "fPr", "type");
        var hasBar = typeVal != "noBar";
        var beveled = typeVal == "skw";
        var numEl = el.Elements().FirstOrDefault(c => c.Name.LocalName == "num");
        var denEl = el.Elements().FirstOrDefault(c => c.Name.LocalName == "den");
        return new MathFractionNode(
            numEl is not null ? FromOmmlElement(numEl) : new MathRowNode(),
            denEl is not null ? FromOmmlElement(denEl) : new MathRowNode(),
            beveled,
            hasBar);
    }

    private static MathRadicalNode ParseRadical(XElement el)
    {
        var degHide = GetPrVal(el, "radPr", "degHide") == "1";
        var degEl = el.Elements().FirstOrDefault(c => c.Name.LocalName == "deg");
        var eEl = el.Elements().FirstOrDefault(c => c.Name.LocalName == "e");
        MathNode? index = (!degHide && degEl is not null && degEl.HasElements) ? FromOmmlElement(degEl) : null;
        return new MathRadicalNode(eEl is not null ? FromOmmlElement(eEl) : new MathRowNode(), index);
    }

    private static MathScriptNode ParseScript(XElement el, bool hasSub, bool hasSup, bool isPre)
    {
        var eEl = el.Elements().FirstOrDefault(c => c.Name.LocalName == "e");
        var subEl = hasSub ? el.Elements().FirstOrDefault(c => c.Name.LocalName == "sub") : null;
        var supEl = hasSup ? el.Elements().FirstOrDefault(c => c.Name.LocalName == "sup") : null;
        return new MathScriptNode(
            eEl is not null ? FromOmmlElement(eEl) : new MathRowNode(),
            subEl is not null && subEl.HasElements ? FromOmmlElement(subEl) : null,
            supEl is not null && supEl.HasElements ? FromOmmlElement(supEl) : null,
            isPre);
    }

    private static MathLargeOpNode ParseNary(XElement el)
    {
        var chr = GetPrVal(el, "naryPr", "chr") ?? "\u222B";
        var limLoc = GetPrVal(el, "naryPr", "limLoc");
        var subHide = GetPrVal(el, "naryPr", "subHide") == "1";
        var supHide = GetPrVal(el, "naryPr", "supHide") == "1";

        var subEl = el.Elements().FirstOrDefault(c => c.Name.LocalName == "sub");
        var supEl = el.Elements().FirstOrDefault(c => c.Name.LocalName == "sup");
        var eEl = el.Elements().FirstOrDefault(c => c.Name.LocalName == "e");

        var kind = chr switch
        {
            "\u2211" => LargeOpKind.Sum,
            "\u220F" => LargeOpKind.Product,
            "\u2210" => LargeOpKind.Coproduct,
            "\u222B" => LargeOpKind.Integral,
            "\u222C" => LargeOpKind.DoubleIntegral,
            "\u222D" => LargeOpKind.TripleIntegral,
            "\u222E" => LargeOpKind.ContourIntegral,
            "\u22C3" => LargeOpKind.Union,
            "\u22C2" => LargeOpKind.Intersection,
            _ => LargeOpKind.Custom
        };

        var lower = !subHide && subEl is not null && subEl.HasElements ? FromOmmlElement(subEl) : null;
        var upper = !supHide && supEl is not null && supEl.HasElements ? FromOmmlElement(supEl) : null;
        var body = eEl is not null && eEl.HasElements ? FromOmmlElement(eEl) : null;

        return new MathLargeOpNode(kind, chr, lower, upper, body, LimitsAboveBelow: limLoc == "undOvr");
    }

    private static MathMatrixNode ParseMatrix(XElement el)
    {
        var jc = el.Descendants().FirstOrDefault(d => d.Name.LocalName == "mcJc")
            ?.Attributes().FirstOrDefault(a => a.Name.LocalName == "val")?.Value;
        var align = jc switch
        {
            "left" => MatrixAlignment.Left,
            "right" => MatrixAlignment.Right,
            _ => MatrixAlignment.Center
        };

        var rows = new List<IReadOnlyList<MathNode>>();
        foreach (var mr in el.Elements().Where(c => c.Name.LocalName == "mr"))
        {
            var cells = mr.Elements().Where(c => c.Name.LocalName == "e").Select(FromOmmlElement).ToList();
            rows.Add(cells);
        }
        return new MathMatrixNode(rows, align);
    }

    private static MathFenceNode ParseFence(XElement el)
    {
        var open = GetPrVal(el, "dPr", "begChr") ?? "(";
        var close = GetPrVal(el, "dPr", "endChr") ?? ")";
        var sep = GetPrVal(el, "dPr", "sepChr");
        var slots = el.Elements().Where(c => c.Name.LocalName == "e").Select(FromOmmlElement).ToArray();
        var content = slots.Length == 1 ? slots[0] : new MathRowNode(slots);
        return new MathFenceNode(content, open, close, sep is null ? null : [sep]);
    }

    private static MathAccentNode ParseAcc(XElement el)
    {
        var chr = GetPrVal(el, "accPr", "chr") ?? "\u0302";
        var eEl = el.Elements().FirstOrDefault(c => c.Name.LocalName == "e");
        var kind = chr switch
        {
            "^" or "\u02C6" or "\u0302" => AccentKind.Hat,
            "~" or "\u02DC" or "\u0303" => AccentKind.Tilde,
            "\u00AF" or "\u0304" => AccentKind.Bar,
            "\u2192" or "\u20D7" => AccentKind.Vec,
            "\u02D9" or "\u0307" => AccentKind.Dot,
            "\u00A8" or "\u0308" => AccentKind.DoubleDot,
            "\u20DB" => AccentKind.TripleDot,
            _ => AccentKind.OverCustom
        };
        return new MathAccentNode(
            eEl is not null ? FromOmmlElement(eEl) : new MathRowNode(),
            kind,
            kind == AccentKind.OverCustom ? chr : null);
    }

    private static MathAccentNode ParseBar(XElement el)
    {
        var pos = GetPrVal(el, "barPr", "pos");
        var eEl = el.Elements().FirstOrDefault(c => c.Name.LocalName == "e");
        var kind = pos == "bot" ? AccentKind.Underline : AccentKind.Overline;
        return new MathAccentNode(eEl is not null ? FromOmmlElement(eEl) : new MathRowNode(), kind);
    }

    private static MathAccentNode ParseLim(XElement el, bool isUnder)
    {
        var eEl = el.Elements().FirstOrDefault(c => c.Name.LocalName == "e");
        var limEl = el.Elements().FirstOrDefault(c => c.Name.LocalName == "lim");
        var baseNode = eEl is not null ? FromOmmlElement(eEl) : new MathRowNode();
        var limNode = limEl is not null ? FromOmmlElement(limEl) : null;
        return new MathAccentNode(baseNode, isUnder ? AccentKind.UnderCustom : AccentKind.OverCustom, Label: limNode);
    }

    private static MathNode ParseRun(XElement el)
    {
        var text = string.Concat(el.Elements().Where(c => c.Name.LocalName == "t").Select(t => t.Value));
        var mRPr = el.Elements().FirstOrDefault(c => c.Name == MathNs + "rPr")
                   ?? el.Elements().FirstOrDefault(c => c.Name.LocalName == "rPr" && c.Name.Namespace != WordNs);
        var isNor = mRPr?.Elements().Any(c => c.Name.LocalName == "nor") == true;
        var sty = mRPr?.Elements().FirstOrDefault(c => c.Name.LocalName == "sty")
            ?.Attributes().FirstOrDefault(a => a.Name.LocalName == "val")?.Value;

        var wRPr = el.Elements().FirstOrDefault(c => c.Name == WordNs + "rPr");
        var rFonts = wRPr?.Elements().FirstOrDefault(c => c.Name.LocalName == "rFonts");
        string? csFont = rFonts?.Attributes().FirstOrDefault(a => a.Name.LocalName == "cs")?.Value;
        string? asciiFont = rFonts?.Attributes().FirstOrDefault(a => a.Name.LocalName == "ascii")?.Value;
        string? hAnsiFont = rFonts?.Attributes().FirstOrDefault(a => a.Name.LocalName == "hAnsi")?.Value;

        double? fontSizePt = null;
        var szVal = wRPr?.Elements().FirstOrDefault(c => c.Name.LocalName == "sz")
            ?.Attributes().FirstOrDefault(a => a.Name.LocalName == "val")?.Value;
        if (double.TryParse(szVal, out double halfPts) && halfPts > 0)
            fontSizePt = halfPts / 2.0;

        var variant = sty switch
        {
            "p" => MathVariant.Normal,
            "b" => MathVariant.Bold,
            "bi" => MathVariant.BoldItalic,
            _ => MathVariant.Italic
        };

        bool hasComplex = text.Any(IsComplexScriptChar);
        bool hasNonComplex = text.Any(c => !char.IsWhiteSpace(c) && !IsComplexScriptChar(c));

        if (hasComplex && hasNonComplex &&
            !string.Equals(csFont, asciiFont, StringComparison.OrdinalIgnoreCase))
        {
            var chunks = new List<MathNode>();
            int i = 0;
            while (i < text.Length)
            {
                bool chunkComplex = IsComplexScriptChar(text[i]);
                int start = i;
                while (i < text.Length && (char.IsWhiteSpace(text[i]) || IsComplexScriptChar(text[i]) == chunkComplex))
                    i++;
                string part = text[start..i];
                string? partFont = NormalizeDefaultFont(chunkComplex ? csFont ?? hAnsiFont ?? asciiFont : asciiFont ?? hAnsiFont ?? csFont);
                chunks.Add(BuildRunNode(part, isNor, sty, variant, partFont, fontSizePt));
            }
            return chunks.Count == 1 ? chunks[0] : new MathRowNode(chunks);
        }

        string? fontFamily = NormalizeDefaultFont(
            hasComplex
                ? csFont ?? hAnsiFont ?? asciiFont
                : asciiFont ?? hAnsiFont ?? csFont);

        return BuildRunNode(text, isNor, sty, variant, fontFamily, fontSizePt);
    }

    private static bool IsComplexScriptChar(char c) => c is >= '\u0590' and <= '\u0FFF';

    private static string? NormalizeDefaultFont(string? fontFamily)
        => string.Equals(fontFamily, "Cambria Math", StringComparison.OrdinalIgnoreCase) ? null : fontFamily;

    private static bool IsLegacyBanglaAnsiFont(string? fontFamily)
        => !string.IsNullOrWhiteSpace(fontFamily) &&
           (fontFamily.Contains("Sutonny", StringComparison.OrdinalIgnoreCase) ||
            fontFamily.Contains("Bijoy", StringComparison.OrdinalIgnoreCase) ||
            fontFamily.Contains("NikoshBAN", StringComparison.OrdinalIgnoreCase) ||
            fontFamily.Contains("Boishakhi", StringComparison.OrdinalIgnoreCase));

    private static MathNode BuildRunNode(
        string text,
        bool isNor,
        string? sty,
        MathVariant variant,
        string? fontFamily,
        double? fontSizePt)
    {
        if (isNor)
            return new MathTextNode(text, sty is "b" or "bi", sty is "i" or "bi", FontFamily: fontFamily, FontSizePt: fontSizePt);

        if (text.Length > 0 && text.All(c => char.IsDigit(c) || c == '.'))
            return new MathNumberNode(text, FontFamily: fontFamily, FontSizePt: fontSizePt);

        if (KnownOperators.Contains(text))
            return new MathOperatorNode(text, FontFamily: null, FontSizePt: fontSizePt);

        // Split mixed runs (e.g., "16+8-3", "1×2×2640", "hy×+÷K") so math operators use Symbol/Cambria Math.
        // For legacy ANSI Bangla fonts (SutonnyMJ):
        //  - '+', '-', '−', '=' are always math operators (never Bangla letters in SutonnyMJ).
        //  - '×' (0xD7 = দ্ধ), '÷' (0xF7 = স্ট), '±' are operators in pure numeric expressions (1×2×2640)
        //    or when doubled ('××' as in hy××÷K = যুদ্ধ×স্টক, where the second × is the operator).
        bool isLegacyAnsi = IsLegacyBanglaAnsiFont(fontFamily);
        bool isPureNumericExpr = text.All(c => char.IsDigit(c) || c is '.' or '+' or '-' or '\u2212' or '=' or '\u00D7' or '\u00F7' or '\u00B1' || char.IsWhiteSpace(c));
        bool CanSplitAt(int idx)
        {
            char ch = text[idx];
            if (!isLegacyAnsi)
                return KnownOperators.Contains(ch.ToString());
            if (ch is '+' or '-' or '\u2212' or '=')
                return true;
            if (isPureNumericExpr && ch is '\u00D7' or '\u00F7' or '\u00B1')
                return true;
            if (ch == '\u00D7' && idx > 0 && text[idx - 1] == '\u00D7')
                return true;
            return false;
        }

        if (text.Length > 1 && Enumerable.Range(0, text.Length).Any(CanSplitAt))
        {
            var parts = new List<MathNode>();
            int start = 0;
            for (int i = 0; i < text.Length; i++)
            {
                if (!CanSplitAt(i))
                    continue;

                if (i > start)
                {
                    string seg = text[start..i];
                    parts.Add(seg.All(c => char.IsDigit(c) || c == '.')
                        ? new MathNumberNode(seg, FontFamily: fontFamily, FontSizePt: fontSizePt)
                        : new MathIdentifierNode(seg, variant, FontFamily: fontFamily, FontSizePt: fontSizePt));
                }
                parts.Add(new MathOperatorNode(text[i].ToString(), FontFamily: null, FontSizePt: fontSizePt));
                start = i + 1;
            }
            if (start < text.Length)
            {
                string tail = text[start..];
                parts.Add(tail.All(c => char.IsDigit(c) || c == '.')
                    ? new MathNumberNode(tail, FontFamily: fontFamily, FontSizePt: fontSizePt)
                    : new MathIdentifierNode(tail, variant, FontFamily: fontFamily, FontSizePt: fontSizePt));
            }
            return parts.Count == 1 ? parts[0] : new MathRowNode(parts);
        }

        return new MathIdentifierNode(text, variant, FontFamily: fontFamily, FontSizePt: fontSizePt);
    }

    private static string? GetPrVal(XElement el, string prName, string propName)
    {
        var pr = el.Elements().FirstOrDefault(c => c.Name.LocalName == prName);
        var prop = pr?.Elements().FirstOrDefault(c => c.Name.LocalName == propName);
        return prop?.Attributes().FirstOrDefault(a => a.Name.LocalName == "val")?.Value;
    }
}
