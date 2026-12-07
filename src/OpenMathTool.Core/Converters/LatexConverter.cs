using System.Text;
using OpenMathTool.Core.Ast;

namespace OpenMathTool.Core.Converters;

/// <summary>
/// Bidirectional converter between LaTeX math syntax and <see cref="MathNode"/>.
/// </summary>
public static class LatexConverter
{
    private static readonly Dictionary<string, string> CommandToUnicode = new()
    {
        ["alpha"] = "\u03B1", ["beta"] = "\u03B2", ["gamma"] = "\u03B3", ["delta"] = "\u03B4",
        ["epsilon"] = "\u03B5", ["varepsilon"] = "\u03B5", ["zeta"] = "\u03B6", ["eta"] = "\u03B7",
        ["theta"] = "\u03B8", ["vartheta"] = "\u03D1", ["iota"] = "\u03B9", ["kappa"] = "\u03BA",
        ["lambda"] = "\u03BB", ["mu"] = "\u03BC", ["nu"] = "\u03BD", ["xi"] = "\u03BE",
        ["pi"] = "\u03C0", ["rho"] = "\u03C1", ["sigma"] = "\u03C3", ["tau"] = "\u03C4",
        ["upsilon"] = "\u03C5", ["phi"] = "\u03C6", ["varphi"] = "\u03D5", ["chi"] = "\u03C7",
        ["psi"] = "\u03C8", ["omega"] = "\u03C9",
        ["Gamma"] = "\u0393", ["Delta"] = "\u0394", ["Theta"] = "\u0398", ["Lambda"] = "\u039B",
        ["Xi"] = "\u039E", ["Pi"] = "\u03A0", ["Sigma"] = "\u03A3", ["Phi"] = "\u03A6",
        ["Psi"] = "\u03A8", ["Omega"] = "\u03A9",
        ["pm"] = "\u00B1", ["mp"] = "\u2213", ["times"] = "\u00D7", ["div"] = "\u00F7",
        ["cdot"] = "\u22C5", ["ast"] = "*", ["star"] = "\u22C6",
        ["leq"] = "\u2264", ["le"] = "\u2264", ["geq"] = "\u2265", ["ge"] = "\u2265",
        ["neq"] = "\u2260", ["ne"] = "\u2260", ["approx"] = "\u2248", ["equiv"] = "\u2261",
        ["propto"] = "\u221D", ["sim"] = "\u223C",
        ["in"] = "\u2208", ["notin"] = "\u2209", ["subset"] = "\u2282", ["supset"] = "\u2283",
        ["subseteq"] = "\u2286", ["supseteq"] = "\u2287", ["cup"] = "\u222A", ["cap"] = "\u2229",
        ["emptyset"] = "\u2205", ["varnothing"] = "\u2205",
        ["forall"] = "\u2200", ["exists"] = "\u2203", ["neg"] = "\u00AC", ["land"] = "\u2227", ["lor"] = "\u2228",
        ["to"] = "\u2192", ["rightarrow"] = "\u2192", ["leftarrow"] = "\u2190", ["leftrightarrow"] = "\u2194",
        ["Rightarrow"] = "\u21D2", ["Leftarrow"] = "\u21D0", ["Leftrightarrow"] = "\u21D4", ["mapsto"] = "\u21A6",
        ["infty"] = "\u221E", ["partial"] = "\u2202", ["nabla"] = "\u2207", ["dots"] = "\u2026", ["cdots"] = "\u22EF"
    };

    private static readonly Dictionary<string, string> UnicodeToCommand = BuildUnicodeToCommand();

    private static readonly HashSet<string> StandardFunctions =
    [
        "sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan",
        "sinh", "cosh", "tanh", "log", "ln", "exp", "det", "dim", "gcd", "max", "min", "sup", "inf", "arg", "deg"
    ];

    private static Dictionary<string, string> BuildUnicodeToCommand()
    {
        var map = new Dictionary<string, string>();
        foreach (var (cmd, uni) in CommandToUnicode)
        {
            if (!map.ContainsKey(uni) && cmd is not ("le" or "ge" or "ne" or "to" or "varepsilon" or "varphi" or "vartheta" or "varnothing"))
                map[uni] = "\\" + cmd;
        }
        return map;
    }

    public static string ToLatex(MathNode node)
    {
        var sb = new StringBuilder();
        WriteNode(node, sb);
        return sb.ToString();
    }

    public static MathNode FromLatex(string latex)
    {
        ArgumentNullException.ThrowIfNull(latex);
        var trimmed = latex.Trim();
        if (trimmed.StartsWith("$$") && trimmed.EndsWith("$$") && trimmed.Length >= 4)
            trimmed = trimmed[2..^2].Trim();
        else if (trimmed.StartsWith('$') && trimmed.EndsWith('$') && trimmed.Length >= 2)
            trimmed = trimmed[1..^1].Trim();

        var parser = new Parser(trimmed);
        return parser.ParseSequence(stopAt: null);
    }

    private static void WriteNode(MathNode node, StringBuilder sb)
    {
        switch (node)
        {
            case MathRowNode row:
                foreach (var child in row.Children)
                    WriteNode(child, sb);
                break;

            case MathFractionNode frac:
                if (!frac.HasBar)
                {
                    sb.Append(@"\binom{");
                    WriteNode(frac.Numerator, sb);
                    sb.Append("}{");
                    WriteNode(frac.Denominator, sb);
                    sb.Append('}');
                }
                else if (frac.IsBeveled)
                {
                    WriteBracedIfComplex(frac.Numerator, sb);
                    sb.Append('/');
                    WriteBracedIfComplex(frac.Denominator, sb);
                }
                else
                {
                    sb.Append(@"\frac{");
                    WriteNode(frac.Numerator, sb);
                    sb.Append("}{");
                    WriteNode(frac.Denominator, sb);
                    sb.Append('}');
                }
                break;

            case MathRadicalNode rad:
                sb.Append(@"\sqrt");
                if (rad.Index is not null)
                {
                    sb.Append('[');
                    WriteNode(rad.Index, sb);
                    sb.Append(']');
                }
                sb.Append('{');
                WriteNode(rad.Radicand, sb);
                sb.Append('}');
                break;

            case MathScriptNode script:
                if (script.IsPreScript)
                {
                    sb.Append("{}");
                    if (script.Subscript is not null)
                    {
                        sb.Append("_{");
                        WriteNode(script.Subscript, sb);
                        sb.Append('}');
                    }
                    if (script.Superscript is not null)
                    {
                        sb.Append("^{");
                        WriteNode(script.Superscript, sb);
                        sb.Append('}');
                    }
                    WriteBracedIfComplex(script.Base, sb);
                }
                else
                {
                    WriteBracedIfComplex(script.Base, sb);
                    if (script.Subscript is not null)
                    {
                        sb.Append("_{");
                        WriteNode(script.Subscript, sb);
                        sb.Append('}');
                    }
                    if (script.Superscript is not null)
                    {
                        sb.Append("^{");
                        WriteNode(script.Superscript, sb);
                        sb.Append('}');
                    }
                }
                break;

            case MathLargeOpNode op:
                sb.Append(op.Kind switch
                {
                    LargeOpKind.Sum => @"\sum",
                    LargeOpKind.Product => @"\prod",
                    LargeOpKind.Coproduct => @"\coprod",
                    LargeOpKind.Integral => @"\int",
                    LargeOpKind.DoubleIntegral => @"\iint",
                    LargeOpKind.TripleIntegral => @"\iiint",
                    LargeOpKind.ContourIntegral => @"\oint",
                    LargeOpKind.Union => @"\bigcup",
                    LargeOpKind.Intersection => @"\bigcap",
                    LargeOpKind.Limit => @"\lim",
                    _ => op.OperatorSymbol
                });
                if (op.LowerLimit is not null)
                {
                    sb.Append("_{");
                    WriteNode(op.LowerLimit, sb);
                    sb.Append('}');
                }
                if (op.UpperLimit is not null)
                {
                    sb.Append("^{");
                    WriteNode(op.UpperLimit, sb);
                    sb.Append('}');
                }
                if (op.Body is not null)
                {
                    sb.Append(' ');
                    WriteNode(op.Body, sb);
                }
                break;

            case MathMatrixNode mat:
                sb.Append(@"\begin{matrix}");
                for (int r = 0; r < mat.Rows.Count; r++)
                {
                    if (r > 0) sb.Append(@" \\ ");
                    for (int c = 0; c < mat.Rows[r].Count; c++)
                    {
                        if (c > 0) sb.Append(" & ");
                        WriteNode(mat.Rows[r][c], sb);
                    }
                }
                sb.Append(@"\end{matrix}");
                break;

            case MathFenceNode fence:
                sb.Append(@"\left");
                sb.Append(EscapeDelimiter(fence.OpenDelimiter));
                sb.Append(' ');
                WriteNode(fence.Content, sb);
                sb.Append(@" \right");
                sb.Append(EscapeDelimiter(fence.CloseDelimiter));
                break;

            case MathAccentNode acc:
                WriteAccent(acc, sb);
                break;

            case MathIdentifierNode id:
                WriteIdentifier(id, sb);
                break;

            case MathNumberNode num:
                sb.Append(num.Text);
                break;

            case MathOperatorNode opNode:
                if (UnicodeToCommand.TryGetValue(opNode.Text, out var opCmd))
                    sb.Append(opCmd).Append(' ');
                else
                    sb.Append(opNode.Text);
                break;

            case MathTextNode txt:
                sb.Append(@"\text{").Append(txt.Text).Append('}');
                break;

            case MathSpaceNode sp:
                sb.Append(sp.Kind switch
                {
                    SpaceKind.NegativeThin => @"\!",
                    SpaceKind.Thin => @"\,",
                    SpaceKind.Medium => @"\:",
                    SpaceKind.Thick => @"\;",
                    SpaceKind.Quad => @"\quad ",
                    SpaceKind.DoubleQuad => @"\qquad ",
                    _ => @"\:"
                });
                break;
        }
    }

    private static void WriteBracedIfComplex(MathNode node, StringBuilder sb)
    {
        if (node is MathIdentifierNode or MathNumberNode)
        {
            WriteNode(node, sb);
        }
        else
        {
            sb.Append('{');
            WriteNode(node, sb);
            sb.Append('}');
        }
    }

    private static void WriteAccent(MathAccentNode acc, StringBuilder sb)
    {
        if (acc.Kind == AccentKind.OverBrace)
        {
            sb.Append(@"\overbrace{");
            WriteNode(acc.Base, sb);
            sb.Append('}');
            if (acc.Label is not null)
            {
                sb.Append("^{");
                WriteNode(acc.Label, sb);
                sb.Append('}');
            }
            return;
        }
        if (acc.Kind == AccentKind.UnderBrace)
        {
            sb.Append(@"\underbrace{");
            WriteNode(acc.Base, sb);
            sb.Append('}');
            if (acc.Label is not null)
            {
                sb.Append("_{");
                WriteNode(acc.Label, sb);
                sb.Append('}');
            }
            return;
        }

        var cmd = acc.Kind switch
        {
            AccentKind.Hat => @"\hat",
            AccentKind.Tilde => @"\tilde",
            AccentKind.Bar => @"\bar",
            AccentKind.Overline => @"\overline",
            AccentKind.Underline => @"\underline",
            AccentKind.Vec => @"\vec",
            AccentKind.Dot => @"\dot",
            AccentKind.DoubleDot => @"\ddot",
            AccentKind.TripleDot => @"\dddot",
            AccentKind.OverArrow => @"\overrightarrow",
            AccentKind.UnderArrow => @"\underrightarrow",
            _ => @"\overline"
        };
        sb.Append(cmd).Append('{');
        WriteNode(acc.Base, sb);
        sb.Append('}');
    }

    private static void WriteIdentifier(MathIdentifierNode id, StringBuilder sb)
    {
        var inner = UnicodeToCommand.TryGetValue(id.Text, out var cmd) ? cmd : id.Text;
        switch (id.Variant)
        {
            case MathVariant.Normal when StandardFunctions.Contains(id.Text):
                sb.Append('\\').Append(id.Text).Append(' ');
                break;
            case MathVariant.Normal:
                sb.Append(@"\mathrm{").Append(inner).Append('}');
                break;
            case MathVariant.Bold:
                sb.Append(@"\mathbf{").Append(inner).Append('}');
                break;
            case MathVariant.Script:
                sb.Append(@"\mathcal{").Append(inner).Append('}');
                break;
            case MathVariant.Fraktur:
                sb.Append(@"\mathfrak{").Append(inner).Append('}');
                break;
            case MathVariant.DoubleStruck:
                sb.Append(@"\mathbb{").Append(inner).Append('}');
                break;
            case MathVariant.Monospace:
                sb.Append(@"\mathtt{").Append(inner).Append('}');
                break;
            default:
                sb.Append(inner);
                break;
        }
    }

    private static string EscapeDelimiter(string d) => d switch
    {
        "{" => @"\{",
        "}" => @"\}",
        "\u27E8" => @"\langle",
        "\u27E9" => @"\rangle",
        "\u230A" => @"\lfloor",
        "\u230B" => @"\rfloor",
        "\u2308" => @"\lceil",
        "\u2309" => @"\rceil",
        "\u2016" => @"\|",
        "" => ".",
        _ => d
    };

    private sealed class Parser(string input)
    {
        private int _pos;

        private bool AtEnd => _pos >= input.Length;
        private char Peek => AtEnd ? '\0' : input[_pos];

        private void SkipWhitespace()
        {
            while (!AtEnd && char.IsWhiteSpace(input[_pos]))
                _pos++;
        }

        public MathNode ParseSequence(string? stopAt)
        {
            var items = new List<MathNode>();
            while (!AtEnd)
            {
                SkipWhitespace();
                if (AtEnd) break;
                if (stopAt is not null && input.AsSpan(_pos).StartsWith(stopAt, StringComparison.Ordinal))
                    break;
                if ((stopAt is null && Peek == '}') || ((stopAt is null || stopAt == @"\end") && Peek == '&'))
                    break;
                if (Peek == '\\' && input.AsSpan(_pos).StartsWith(@"\\", StringComparison.Ordinal) && stopAt == @"\end")
                    break;

                var atom = ParseAtomWithScripts();
                if (atom is not null)
                    items.Add(atom);
            }

            return items.Count switch
            {
                0 => new MathRowNode(),
                1 => items[0],
                _ => new MathRowNode(items)
            };
        }

        private MathNode? ParseAtomWithScripts()
        {
            var atom = ParseAtom();
            if (atom is null) return null;

            MathNode? sub = null;
            MathNode? sup = null;

            while (true)
            {
                SkipWhitespace();
                if (Peek == '_' && sub is null)
                {
                    _pos++;
                    sub = ParseScriptArg();
                }
                else if (Peek == '^' && sup is null)
                {
                    _pos++;
                    sup = ParseScriptArg();
                }
                else
                {
                    break;
                }
            }

            if (sub is null && sup is null)
                return atom;

            if (atom is MathLargeOpNode largeOp)
                return largeOp with { LowerLimit = sub ?? largeOp.LowerLimit, UpperLimit = sup ?? largeOp.UpperLimit };

            if (atom is MathAccentNode acc && acc.Kind is AccentKind.OverBrace or AccentKind.UnderBrace)
                return acc with { Label = acc.Kind == AccentKind.OverBrace ? sup : sub };

            return new MathScriptNode(atom, sub, sup);
        }

        private MathNode ParseScriptArg()
        {
            SkipWhitespace();
            if (Peek == '{')
                return ParseBracedGroup();
            return ParseAtom() ?? new MathRowNode();
        }

        private MathNode ParseBracedGroup()
        {
            if (Peek != '{')
                return ParseAtom() ?? new MathRowNode();

            _pos++; // '{'
            var node = ParseSequence(stopAt: "}");
            if (Peek == '}')
                _pos++;
            return node;
        }

        private MathNode? ParseAtom()
        {
            SkipWhitespace();
            if (AtEnd) return null;

            char c = Peek;
            if (c == '{')
                return ParseBracedGroup();

            if (c == '\\')
                return ParseCommand();

            if (char.IsDigit(c))
            {
                int start = _pos;
                while (!AtEnd && (char.IsDigit(input[_pos]) || (input[_pos] == '.' && _pos + 1 < input.Length && char.IsDigit(input[_pos + 1]))))
                    _pos++;
                return new MathNumberNode(input[start.._pos]);
            }

            if (char.IsLetter(c))
            {
                _pos++;
                return new MathIdentifierNode(c.ToString());
            }

            _pos++;
            return new MathOperatorNode(c.ToString());
        }

        private MathNode ParseCommand()
        {
            _pos++; // '\'
            if (AtEnd) return new MathTextNode("\\");

            char next = Peek;
            if (!char.IsLetter(next))
            {
                _pos++;
                return next switch
                {
                    ',' => new MathSpaceNode(SpaceKind.Thin),
                    ':' => new MathSpaceNode(SpaceKind.Medium),
                    ';' => new MathSpaceNode(SpaceKind.Thick),
                    '!' => new MathSpaceNode(SpaceKind.NegativeThin),
                    '{' => new MathOperatorNode("{"),
                    '}' => new MathOperatorNode("}"),
                    '|' => new MathOperatorNode("\u2016"),
                    _ => new MathOperatorNode(next.ToString())
                };
            }

            int start = _pos;
            while (!AtEnd && char.IsLetter(input[_pos]))
                _pos++;
            string cmd = input[start.._pos];

            switch (cmd)
            {
                case "frac" or "dfrac" or "tfrac":
                {
                    var num = ParseScriptArg();
                    var den = ParseScriptArg();
                    return new MathFractionNode(num, den);
                }
                case "binom":
                {
                    var num = ParseScriptArg();
                    var den = ParseScriptArg();
                    return new MathFractionNode(num, den, HasBar: false);
                }
                case "sqrt":
                {
                    SkipWhitespace();
                    MathNode? index = null;
                    if (Peek == '[')
                    {
                        _pos++;
                        index = ParseSequence(stopAt: "]");
                        if (Peek == ']') _pos++;
                    }
                    var rad = ParseScriptArg();
                    return new MathRadicalNode(rad, index);
                }
                case "left":
                {
                    var open = ParseDelimiterToken();
                    var content = ParseSequence(stopAt: @"\right");
                    if (input.AsSpan(_pos).StartsWith(@"\right", StringComparison.Ordinal))
                        _pos += 6;
                    var close = ParseDelimiterToken();
                    return new MathFenceNode(content, open, close);
                }
                case "begin":
                    return ParseEnvironment();
                case "text" or "textrm":
                    return new MathTextNode(ReadRawBracedText());
                case "mathrm":
                    return new MathIdentifierNode(ReadRawBracedText(), MathVariant.Normal);
                case "mathbf":
                    return new MathIdentifierNode(ReadRawBracedText(), MathVariant.Bold);
                case "mathcal":
                    return new MathIdentifierNode(ReadRawBracedText(), MathVariant.Script);
                case "mathfrak":
                    return new MathIdentifierNode(ReadRawBracedText(), MathVariant.Fraktur);
                case "mathbb":
                    return new MathIdentifierNode(ReadRawBracedText(), MathVariant.DoubleStruck);
                case "mathtt":
                    return new MathIdentifierNode(ReadRawBracedText(), MathVariant.Monospace);
                case "quad":
                    return new MathSpaceNode(SpaceKind.Quad);
                case "qquad":
                    return new MathSpaceNode(SpaceKind.DoubleQuad);
                case "sum":
                    return new MathLargeOpNode(LargeOpKind.Sum, "\u2211");
                case "prod":
                    return new MathLargeOpNode(LargeOpKind.Product, "\u220F");
                case "coprod":
                    return new MathLargeOpNode(LargeOpKind.Coproduct, "\u2210");
                case "int":
                    return new MathLargeOpNode(LargeOpKind.Integral, "\u222B");
                case "iint":
                    return new MathLargeOpNode(LargeOpKind.DoubleIntegral, "\u222C");
                case "iiint":
                    return new MathLargeOpNode(LargeOpKind.TripleIntegral, "\u222D");
                case "oint":
                    return new MathLargeOpNode(LargeOpKind.ContourIntegral, "\u222E");
                case "bigcup":
                    return new MathLargeOpNode(LargeOpKind.Union, "\u22C3");
                case "bigcap":
                    return new MathLargeOpNode(LargeOpKind.Intersection, "\u22C2");
                case "lim":
                    return new MathLargeOpNode(LargeOpKind.Limit, "lim", LimitsAboveBelow: true);
                case "hat":
                    return new MathAccentNode(ParseScriptArg(), AccentKind.Hat);
                case "tilde":
                    return new MathAccentNode(ParseScriptArg(), AccentKind.Tilde);
                case "bar":
                    return new MathAccentNode(ParseScriptArg(), AccentKind.Bar);
                case "overline":
                    return new MathAccentNode(ParseScriptArg(), AccentKind.Overline);
                case "underline":
                    return new MathAccentNode(ParseScriptArg(), AccentKind.Underline);
                case "vec":
                    return new MathAccentNode(ParseScriptArg(), AccentKind.Vec);
                case "dot":
                    return new MathAccentNode(ParseScriptArg(), AccentKind.Dot);
                case "ddot":
                    return new MathAccentNode(ParseScriptArg(), AccentKind.DoubleDot);
                case "dddot":
                    return new MathAccentNode(ParseScriptArg(), AccentKind.TripleDot);
                case "overbrace":
                    return new MathAccentNode(ParseScriptArg(), AccentKind.OverBrace);
                case "underbrace":
                    return new MathAccentNode(ParseScriptArg(), AccentKind.UnderBrace);
                case "overrightarrow":
                    return new MathAccentNode(ParseScriptArg(), AccentKind.OverArrow);
                case "underrightarrow":
                    return new MathAccentNode(ParseScriptArg(), AccentKind.UnderArrow);
            }

            if (StandardFunctions.Contains(cmd))
                return new MathIdentifierNode(cmd, MathVariant.Normal);

            if (CommandToUnicode.TryGetValue(cmd, out var uni))
            {
                // Greek letters are identifiers; others are operators
                bool isGreek = uni.Length == 1 && uni[0] is >= '\u0391' and <= '\u03D5';
                return isGreek ? new MathIdentifierNode(uni) : new MathOperatorNode(uni);
            }

            return new MathIdentifierNode(cmd, MathVariant.Normal);
        }

        private string ParseDelimiterToken()
        {
            SkipWhitespace();
            if (AtEnd) return "";
            if (Peek == '.') { _pos++; return ""; }
            if (Peek == '\\')
            {
                _pos++;
                if (AtEnd) return "";
                if (!char.IsLetter(Peek))
                    return input[_pos++].ToString();
                int s = _pos;
                while (!AtEnd && char.IsLetter(input[_pos])) _pos++;
                return input[s.._pos] switch
                {
                    "langle" => "\u27E8",
                    "rangle" => "\u27E9",
                    "lfloor" => "\u230A",
                    "rfloor" => "\u230B",
                    "lceil" => "\u2308",
                    "rceil" => "\u2309",
                    _ => ""
                };
            }
            return input[_pos++].ToString();
        }

        private MathNode ParseEnvironment()
        {
            string env = ReadRawBracedText();
            var rows = new List<IReadOnlyList<MathNode>>();
            var currentRow = new List<MathNode>();

            while (!AtEnd)
            {
                if (input.AsSpan(_pos).StartsWith(@"\end", StringComparison.Ordinal))
                {
                    _pos += 4;
                    ReadRawBracedText();
                    break;
                }

                var cell = ParseSequence(stopAt: @"\end");
                currentRow.Add(cell);
                SkipWhitespace();

                if (Peek == '&')
                {
                    _pos++;
                }
                else if (input.AsSpan(_pos).StartsWith(@"\\", StringComparison.Ordinal))
                {
                    _pos += 2;
                    rows.Add(currentRow);
                    currentRow = [];
                }
            }

            if (currentRow.Count > 0)
                rows.Add(currentRow);

            var matrix = new MathMatrixNode(rows);
            return env switch
            {
                "pmatrix" => new MathFenceNode(matrix, "(", ")"),
                "bmatrix" => new MathFenceNode(matrix, "[", "]"),
                "Bmatrix" => new MathFenceNode(matrix, "{", "}"),
                "vmatrix" => new MathFenceNode(matrix, "|", "|"),
                "Vmatrix" => new MathFenceNode(matrix, "\u2016", "\u2016"),
                "cases" => new MathFenceNode(matrix, "{", ""),
                _ => matrix
            };
        }

        private string ReadRawBracedText()
        {
            SkipWhitespace();
            if (Peek != '{') return "";
            _pos++;
            int depth = 1;
            int start = _pos;
            while (!AtEnd && depth > 0)
            {
                if (input[_pos] == '{') depth++;
                else if (input[_pos] == '}') depth--;
                if (depth > 0) _pos++;
            }
            string result = input[start.._pos];
            if (!AtEnd && input[_pos] == '}') _pos++;
            return result;
        }
    }
}
