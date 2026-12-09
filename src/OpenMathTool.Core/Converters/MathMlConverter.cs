using System.Xml.Linq;
using OpenMathTool.Core.Ast;

namespace OpenMathTool.Core.Converters;

/// <summary>
/// Bidirectional converter between Presentation MathML and the unified <see cref="MathNode"/> AST.
/// </summary>
public static class MathMlConverter
{
    public static readonly XNamespace MathMlNs = "http://www.w3.org/1998/Math/MathML";

    private static readonly Dictionary<string, LargeOpKind> SymbolToLargeOp = new()
    {
        ["\u2211"] = LargeOpKind.Sum,
        ["\u220F"] = LargeOpKind.Product,
        ["\u2210"] = LargeOpKind.Coproduct,
        ["\u222B"] = LargeOpKind.Integral,
        ["\u222C"] = LargeOpKind.DoubleIntegral,
        ["\u222D"] = LargeOpKind.TripleIntegral,
        ["\u222E"] = LargeOpKind.ContourIntegral,
        ["\u22C3"] = LargeOpKind.Union,
        ["\u22C2"] = LargeOpKind.Intersection,
        ["lim"] = LargeOpKind.Limit
    };

    private static readonly Dictionary<string, AccentKind> SymbolToAccent = new()
    {
        ["^"] = AccentKind.Hat,
        ["\u02C6"] = AccentKind.Hat,
        ["\u0302"] = AccentKind.Hat,
        ["~"] = AccentKind.Tilde,
        ["\u02DC"] = AccentKind.Tilde,
        ["\u0303"] = AccentKind.Tilde,
        ["\u00AF"] = AccentKind.Overline,
        ["\u0304"] = AccentKind.Bar,
        ["\u203E"] = AccentKind.Overline,
        ["_"] = AccentKind.Underline,
        ["\u0332"] = AccentKind.Underline,
        ["\u2192"] = AccentKind.Vec,
        ["\u20D7"] = AccentKind.Vec,
        ["\u02D9"] = AccentKind.Dot,
        ["\u0307"] = AccentKind.Dot,
        ["\u00A8"] = AccentKind.DoubleDot,
        ["\u0308"] = AccentKind.DoubleDot,
        ["\u20DB"] = AccentKind.TripleDot,
        ["\u23DE"] = AccentKind.OverBrace,
        ["\u23DF"] = AccentKind.UnderBrace
    };

    public static string ToMathMl(MathNode node, bool includeNamespace = true, bool indented = false)
    {
        var el = ToMathMlElement(node, includeNamespace);
        return el.ToString(indented ? SaveOptions.None : SaveOptions.DisableFormatting);
    }

    public static XElement ToMathMlElement(MathNode node, bool includeNamespace = true)
    {
        XNamespace ns = includeNamespace ? MathMlNs : XNamespace.None;
        var root = new XElement(ns + "math");
        if (node is MathRowNode row)
        {
            foreach (var child in row.Children)
                root.Add(ConvertNode(child, ns));
        }
        else
        {
            root.Add(ConvertNode(node, ns));
        }
        return root;
    }

    public static MathNode FromMathMl(string mathMl)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(mathMl);
        var doc = XDocument.Parse(mathMl.Trim());
        if (doc.Root is null)
            return new MathRowNode();
        return FromMathMlElement(doc.Root);
    }

    public static MathNode FromMathMlElement(XElement element)
    {
        ArgumentNullException.ThrowIfNull(element);
        var localName = element.Name.LocalName;
        if (localName == "math")
        {
            var children = element.Elements().Select(FromMathMlElement).ToArray();
            return children.Length == 1 ? children[0] : new MathRowNode(children);
        }
        return ParseElement(element);
    }

    private static XElement ConvertNode(MathNode node, XNamespace ns) => node switch
    {
        MathRowNode row => new XElement(ns + "mrow", row.Children.Select(c => ConvertNode(c, ns))),

        MathFractionNode frac => CreateFraction(frac, ns),

        MathRadicalNode rad => rad.Index is null
            ? new XElement(ns + "msqrt", WrapIfNotRow(rad.Radicand, ns))
            : new XElement(ns + "mroot", ConvertNode(rad.Radicand, ns), ConvertNode(rad.Index, ns)),

        MathScriptNode script => CreateScript(script, ns),

        MathLargeOpNode op => CreateLargeOp(op, ns),

        MathMatrixNode mat => CreateMatrix(mat, ns),

        MathFenceNode fence => CreateFence(fence, ns),

        MathAccentNode accent => CreateAccent(accent, ns),

        MathIdentifierNode id => CreateIdentifier(id, ns),

        MathNumberNode num => WithFontStyle(new XElement(ns + "mn", num.Text), num.FontFamily),

        MathOperatorNode op => CreateOperator(op, ns),

        MathTextNode txt => CreateText(txt, ns),

        MathSpaceNode sp => new XElement(ns + "mspace", new XAttribute("width", SpaceToWidth(sp.Kind))),

        _ => new XElement(ns + "mrow")
    };

    private static IEnumerable<object> WrapIfNotRow(MathNode node, XNamespace ns)
        => node is MathRowNode row
            ? row.Children.Select(c => (object)ConvertNode(c, ns))
            : [ConvertNode(node, ns)];

    private static XElement CreateFraction(MathFractionNode frac, XNamespace ns)
    {
        var el = new XElement(ns + "mfrac",
            ConvertNode(frac.Numerator, ns),
            ConvertNode(frac.Denominator, ns));
        if (!frac.HasBar)
            el.SetAttributeValue("linethickness", "0");
        if (frac.IsBeveled)
            el.SetAttributeValue("bevelled", "true");
        return el;
    }

    private static XElement CreateScript(MathScriptNode script, XNamespace ns)
    {
        if (script.IsPreScript)
        {
            var mm = new XElement(ns + "mmultiscripts",
                ConvertNode(script.Base, ns),
                new XElement(ns + "mprescripts"),
                script.Subscript is not null ? ConvertNode(script.Subscript, ns) : new XElement(ns + "none"),
                script.Superscript is not null ? ConvertNode(script.Superscript, ns) : new XElement(ns + "none"));
            return mm;
        }

        if (script.Subscript is not null && script.Superscript is not null)
            return new XElement(ns + "msubsup",
                ConvertNode(script.Base, ns),
                ConvertNode(script.Subscript, ns),
                ConvertNode(script.Superscript, ns));

        if (script.Subscript is not null)
            return new XElement(ns + "msub",
                ConvertNode(script.Base, ns),
                ConvertNode(script.Subscript, ns));

        if (script.Superscript is not null)
            return new XElement(ns + "msup",
                ConvertNode(script.Base, ns),
                ConvertNode(script.Superscript, ns));

        return ConvertNode(script.Base, ns);
    }

    private static XElement CreateLargeOp(MathLargeOpNode op, XNamespace ns)
    {
        var sym = string.IsNullOrEmpty(op.OperatorSymbol)
            ? MathLargeOpNode.DefaultSymbol(op.Kind)
            : op.OperatorSymbol;
        var opEl = op.Kind == LargeOpKind.Limit
            ? new XElement(ns + "mo", new XAttribute("movablelimits", "true"), sym)
            : new XElement(ns + "mo", new XAttribute("largeop", "true"), sym);

        XElement head;
        if (op.LowerLimit is not null && op.UpperLimit is not null)
        {
            var tag = op.LimitsAboveBelow ? "munderover" : "msubsup";
            head = new XElement(ns + tag, opEl, ConvertNode(op.LowerLimit, ns), ConvertNode(op.UpperLimit, ns));
        }
        else if (op.LowerLimit is not null)
        {
            var tag = op.LimitsAboveBelow ? "munder" : "msub";
            head = new XElement(ns + tag, opEl, ConvertNode(op.LowerLimit, ns));
        }
        else if (op.UpperLimit is not null)
        {
            var tag = op.LimitsAboveBelow ? "mover" : "msup";
            head = new XElement(ns + tag, opEl, ConvertNode(op.UpperLimit, ns));
        }
        else
        {
            head = opEl;
        }

        if (op.Body is null)
            return head;

        return new XElement(ns + "mrow", head, ConvertNode(op.Body, ns));
    }

    private static XElement CreateMatrix(MathMatrixNode mat, XNamespace ns)
    {
        var align = mat.Alignment switch
        {
            MatrixAlignment.Left => "left",
            MatrixAlignment.Right => "right",
            _ => "center"
        };
        var table = new XElement(ns + "mtable");
        if (mat.Alignment != MatrixAlignment.Center)
            table.SetAttributeValue("columnalign", align);

        foreach (var row in mat.Rows)
        {
            var mtr = new XElement(ns + "mtr");
            foreach (var cell in row)
                mtr.Add(new XElement(ns + "mtd", ConvertNode(cell, ns)));
            table.Add(mtr);
        }
        return table;
    }

    private static XElement CreateFence(MathFenceNode fence, XNamespace ns)
    {
        var row = new XElement(ns + "mrow");
        if (!string.IsNullOrEmpty(fence.OpenDelimiter))
            row.Add(new XElement(ns + "mo", new XAttribute("stretchy", "true"), fence.OpenDelimiter));

        if (fence.Content is MathRowNode innerRow)
        {
            foreach (var c in innerRow.Children)
                row.Add(ConvertNode(c, ns));
        }
        else
        {
            row.Add(ConvertNode(fence.Content, ns));
        }

        if (!string.IsNullOrEmpty(fence.CloseDelimiter))
            row.Add(new XElement(ns + "mo", new XAttribute("stretchy", "true"), fence.CloseDelimiter));

        return row;
    }

    private static XElement CreateAccent(MathAccentNode accent, XNamespace ns)
    {
        var baseEl = ConvertNode(accent.Base, ns);
        var (isUnder, sym) = accent.Kind switch
        {
            AccentKind.Hat => (false, "\u02C6"),
            AccentKind.Tilde => (false, "~"),
            AccentKind.Bar or AccentKind.Overline => (false, "\u00AF"),
            AccentKind.Underline => (true, "_"),
            AccentKind.Vec => (false, "\u2192"),
            AccentKind.Dot => (false, "\u02D9"),
            AccentKind.DoubleDot => (false, "\u00A8"),
            AccentKind.TripleDot => (false, "\u20DB"),
            AccentKind.OverBrace => (false, "\u23DE"),
            AccentKind.UnderBrace => (true, "\u23DF"),
            AccentKind.OverArrow => (false, "\u2192"),
            AccentKind.UnderArrow => (true, "\u2192"),
            AccentKind.UnderCustom => (true, accent.Symbol ?? "_"),
            _ => (false, accent.Symbol ?? "\u00AF")
        };

        var tag = isUnder ? "munder" : "mover";
        var accEl = new XElement(ns + tag,
            baseEl,
            new XElement(ns + "mo", new XAttribute("accent", "true"), sym));

        if (accent.Label is not null)
        {
            var outerTag = isUnder ? "munder" : "mover";
            return new XElement(ns + outerTag, accEl, ConvertNode(accent.Label, ns));
        }
        return accEl;
    }

    private static XElement CreateIdentifier(MathIdentifierNode id, XNamespace ns)
    {
        var el = new XElement(ns + "mi", id.Text);
        var mv = id.Variant switch
        {
            MathVariant.Normal => "normal",
            MathVariant.Bold => "bold",
            MathVariant.BoldItalic => "bold-italic",
            MathVariant.Script => "script",
            MathVariant.Fraktur => "fraktur",
            MathVariant.DoubleStruck => "double-struck",
            MathVariant.SansSerif => "sans-serif",
            MathVariant.Monospace => "monospace",
            _ => null
        };
        if (mv is not null)
            el.SetAttributeValue("mathvariant", mv);
        return WithFontStyle(el, id.FontFamily);
    }

    private static XElement CreateOperator(MathOperatorNode op, XNamespace ns)
    {
        var el = new XElement(ns + "mo", op.Text);
        if (op.Form == OperatorForm.Prefix)
            el.SetAttributeValue("form", "prefix");
        else if (op.Form == OperatorForm.Postfix)
            el.SetAttributeValue("form", "postfix");
        return WithFontStyle(el, op.FontFamily);
    }

    private static XElement CreateText(MathTextNode txt, XNamespace ns)
    {
        var el = new XElement(ns + "mtext", txt.Text);
        if (txt.IsBold && txt.IsItalic)
            el.SetAttributeValue("mathvariant", "bold-italic");
        else if (txt.IsBold)
            el.SetAttributeValue("mathvariant", "bold");
        else if (txt.IsItalic)
            el.SetAttributeValue("mathvariant", "italic");
        return WithFontStyle(el, txt.FontFamily);
    }

    private static XElement WithFontStyle(XElement el, string? fontFamily)
    {
        if (!string.IsNullOrWhiteSpace(fontFamily))
            el.SetAttributeValue("style", $"font-family:{fontFamily}");
        return el;
    }

    private static string? ParseFontStyle(XElement el)
    {
        var style = el.Attribute("style")?.Value;
        if (string.IsNullOrWhiteSpace(style)) return null;
        const string prefix = "font-family:";
        int idx = style.IndexOf(prefix, StringComparison.OrdinalIgnoreCase);
        if (idx < 0) return null;
        string rest = style[(idx + prefix.Length)..];
        int semi = rest.IndexOf(';');
        string font = (semi >= 0 ? rest[..semi] : rest).Trim().Trim('\'', '"');
        return string.IsNullOrWhiteSpace(font) ? null : font;
    }

    private static string SpaceToWidth(SpaceKind kind) => kind switch
    {
        SpaceKind.NegativeThin => "-0.167em",
        SpaceKind.Thin => "0.167em",
        SpaceKind.Medium => "0.222em",
        SpaceKind.Thick => "0.278em",
        SpaceKind.Quad => "1em",
        SpaceKind.DoubleQuad => "2em",
        _ => "0.222em"
    };

    private static MathNode ParseElement(XElement el)
    {
        var name = el.Name.LocalName;
        var children = el.Elements().ToList();

        switch (name)
        {
            case "mrow":
                return ParseRow(children);

            case "mfrac":
            {
                if (children.Count < 2)
                    return ParseRow(children);
                var hasBar = el.Attribute("linethickness")?.Value != "0";
                var beveled = el.Attribute("bevelled")?.Value == "true";
                return new MathFractionNode(ParseElement(children[0]), ParseElement(children[1]), beveled, hasBar);
            }

            case "msqrt":
            {
                var body = children.Count == 1 ? ParseElement(children[0]) : new MathRowNode(children.Select(ParseElement).ToArray());
                return new MathRadicalNode(body);
            }

            case "mroot":
            {
                if (children.Count < 2)
                    return new MathRadicalNode(children.Count == 1 ? ParseElement(children[0]) : new MathRowNode());
                return new MathRadicalNode(ParseElement(children[0]), ParseElement(children[1]));
            }

            case "msub":
                return ParseScript(children, hasSub: true, hasSup: false);

            case "msup":
                return ParseScript(children, hasSub: false, hasSup: true);

            case "msubsup":
                return ParseScript(children, hasSub: true, hasSup: true);

            case "mmultiscripts":
            {
                if (children.Count == 0) return new MathRowNode();
                var baseNode = ParseElement(children[0]);
                var preIdx = children.FindIndex(c => c.Name.LocalName == "mprescripts");
                if (preIdx >= 0 && preIdx + 1 < children.Count)
                {
                    var preSub = children[preIdx + 1].Name.LocalName == "none" ? null : ParseElement(children[preIdx + 1]);
                    var preSup = preIdx + 2 < children.Count && children[preIdx + 2].Name.LocalName != "none"
                        ? ParseElement(children[preIdx + 2]) : null;
                    return new MathScriptNode(baseNode, preSub, preSup, IsPreScript: true);
                }
                return baseNode;
            }

            case "munder":
            case "mover":
            case "munderover":
                return ParseOverUnder(name, children);

            case "mtable":
                return ParseTable(el, children);

            case "mfenced":
            {
                var open = el.Attribute("open")?.Value ?? "(";
                var close = el.Attribute("close")?.Value ?? ")";
                var seps = el.Attribute("separators")?.Value;
                var sepList = string.IsNullOrEmpty(seps) ? null : seps.Select(c => c.ToString()).ToArray();
                var content = children.Count == 1 ? ParseElement(children[0]) : new MathRowNode(children.Select(ParseElement).ToArray());
                return new MathFenceNode(content, open, close, sepList);
            }

            case "mi":
                return new MathIdentifierNode(el.Value, ParseVariant(el.Attribute("mathvariant")?.Value), FontFamily: ParseFontStyle(el));

            case "mn":
                return new MathNumberNode(el.Value, FontFamily: ParseFontStyle(el));

            case "mo":
            {
                var form = el.Attribute("form")?.Value switch
                {
                    "prefix" => OperatorForm.Prefix,
                    "postfix" => OperatorForm.Postfix,
                    _ => OperatorForm.Infix
                };
                return new MathOperatorNode(el.Value, form, FontFamily: ParseFontStyle(el));
            }

            case "mtext":
            {
                var mv = el.Attribute("mathvariant")?.Value;
                return new MathTextNode(el.Value, mv is "bold" or "bold-italic", mv is "italic" or "bold-italic", FontFamily: ParseFontStyle(el));
            }

            case "mspace":
            {
                var w = el.Attribute("width")?.Value ?? "";
                var kind = w switch
                {
                    "-0.167em" => SpaceKind.NegativeThin,
                    "0.167em" => SpaceKind.Thin,
                    "0.278em" => SpaceKind.Thick,
                    "1em" => SpaceKind.Quad,
                    "2em" => SpaceKind.DoubleQuad,
                    _ => SpaceKind.Medium
                };
                return new MathSpaceNode(kind);
            }

            case "mstyle":
            case "mpadded":
            case "mphantom":
                return children.Count == 1 ? ParseElement(children[0]) : new MathRowNode(children.Select(ParseElement).ToArray());

            default:
                return children.Count == 0
                    ? new MathTextNode(el.Value)
                    : new MathRowNode(children.Select(ParseElement).ToArray());
        }
    }

    private static MathNode ParseRow(List<XElement> children)
    {
        if (children.Count == 0)
            return new MathRowNode();

        // Detect fenced mrow: <mo stretchy="true">(</mo> ... <mo stretchy="true">)</mo>
        if (children.Count >= 2 &&
            children[0].Name.LocalName == "mo" &&
            children[^1].Name.LocalName == "mo" &&
            IsDelimiterPair(children[0].Value, children[^1].Value) &&
            (children[0].Attribute("stretchy")?.Value == "true" || children[^1].Attribute("stretchy")?.Value == "true"))
        {
            var inner = children.Skip(1).Take(children.Count - 2).Select(ParseElement).ToArray();
            var content = inner.Length == 1 ? inner[0] : new MathRowNode(inner);
            return new MathFenceNode(content, children[0].Value, children[^1].Value);
        }

        // Detect large operator followed by body: <mrow><msubsup><mo>∫</mo>...</msubsup><body></mrow>
        var parsed = children.Select(ParseElement).ToArray();
        return parsed.Length == 1 ? parsed[0] : new MathRowNode(parsed);
    }

    private static bool IsDelimiterPair(string open, string close) => (open, close) switch
    {
        ("(", ")") or ("[", "]") or ("{", "}") or ("|", "|") or ("\u2016", "\u2016")
            or ("\u2308", "\u2309") or ("\u230A", "\u230B") or ("\u27E8", "\u27E9") or ("<", ">") => true,
        _ => false
    };

    private static MathNode ParseScript(List<XElement> children, bool hasSub, bool hasSup)
    {
        if (children.Count == 0) return new MathRowNode();
        var baseNode = ParseElement(children[0]);

        if (baseNode is MathOperatorNode opNode && SymbolToLargeOp.TryGetValue(opNode.Text, out var largeKind))
        {
            var lower = hasSub && children.Count > 1 ? ParseElement(children[1]) : null;
            var upper = hasSup
                ? (hasSub ? (children.Count > 2 ? ParseElement(children[2]) : null) : (children.Count > 1 ? ParseElement(children[1]) : null))
                : null;
            return new MathLargeOpNode(largeKind, opNode.Text, lower, upper, LimitsAboveBelow: false);
        }

        var sub = hasSub && children.Count > 1 ? ParseElement(children[1]) : null;
        var sup = hasSup
            ? (hasSub ? (children.Count > 2 ? ParseElement(children[2]) : null) : (children.Count > 1 ? ParseElement(children[1]) : null))
            : null;
        return new MathScriptNode(baseNode, sub, sup);
    }

    private static MathNode ParseOverUnder(string tag, List<XElement> children)
    {
        if (children.Count < 2)
            return children.Count == 1 ? ParseElement(children[0]) : new MathRowNode();

        var first = ParseElement(children[0]);

        // Large operator with limits above/below
        if (first is MathOperatorNode opNode && SymbolToLargeOp.TryGetValue(opNode.Text, out var largeKind))
        {
            if (tag == "munderover" && children.Count >= 3)
                return new MathLargeOpNode(largeKind, opNode.Text, ParseElement(children[1]), ParseElement(children[2]), LimitsAboveBelow: true);
            if (tag == "munder")
                return new MathLargeOpNode(largeKind, opNode.Text, LowerLimit: ParseElement(children[1]), LimitsAboveBelow: true);
            if (tag == "mover")
                return new MathLargeOpNode(largeKind, opNode.Text, UpperLimit: ParseElement(children[1]), LimitsAboveBelow: true);
        }

        // Accent / over / under
        var secondText = children[1].Value;
        if (SymbolToAccent.TryGetValue(secondText, out var accKind))
        {
            if (tag == "munder" && accKind == AccentKind.OverBrace)
                accKind = AccentKind.UnderBrace;
            return new MathAccentNode(first, accKind, secondText);
        }

        // Nested labeled brace: <mover><mover>base<mo>⏞</mo></mover><mrow>label</mrow></mover>
        if (first is MathAccentNode innerAcc && innerAcc.Label is null)
        {
            return innerAcc with { Label = ParseElement(children[1]) };
        }

        var customKind = tag == "munder" ? AccentKind.UnderCustom : AccentKind.OverCustom;
        return new MathAccentNode(first, customKind, secondText, ParseElement(children[1]));
    }

    private static MathMatrixNode ParseTable(XElement el, List<XElement> children)
    {
        var align = el.Attribute("columnalign")?.Value switch
        {
            "left" => MatrixAlignment.Left,
            "right" => MatrixAlignment.Right,
            _ => MatrixAlignment.Center
        };
        var rows = new List<IReadOnlyList<MathNode>>();
        foreach (var mtr in children.Where(c => c.Name.LocalName == "mtr"))
        {
            var cells = new List<MathNode>();
            foreach (var mtd in mtr.Elements().Where(c => c.Name.LocalName == "mtd"))
            {
                var mtdChildren = mtd.Elements().ToList();
                cells.Add(mtdChildren.Count == 1 ? ParseElement(mtdChildren[0]) : new MathRowNode(mtdChildren.Select(ParseElement).ToArray()));
            }
            rows.Add(cells);
        }
        return new MathMatrixNode(rows, align);
    }

    private static MathVariant ParseVariant(string? mv) => mv switch
    {
        "normal" => MathVariant.Normal,
        "bold" => MathVariant.Bold,
        "bold-italic" => MathVariant.BoldItalic,
        "script" => MathVariant.Script,
        "fraktur" => MathVariant.Fraktur,
        "double-struck" => MathVariant.DoubleStruck,
        "sans-serif" => MathVariant.SansSerif,
        "monospace" => MathVariant.Monospace,
        _ => MathVariant.Italic
    };
}
