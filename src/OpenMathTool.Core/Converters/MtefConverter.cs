using OpenMathTool.Core.Ast;
using OpenMathTool.Core.Mtef;

namespace OpenMathTool.Core.Converters;

/// <summary>
/// Bidirectional converter between MathType MTEF binary streams and <see cref="MathNode"/>.
/// </summary>
public static class MtefConverter
{
    // MTEF v5 Template Selectors
    private const byte TmplAngle = 0;
    private const byte TmplParen = 1;
    private const byte TmplBrace = 2;
    private const byte TmplBracket = 3;
    private const byte TmplBar = 4;
    private const byte TmplDoubleBar = 5;
    private const byte TmplFloor = 6;
    private const byte TmplCeiling = 7;
    private const byte TmplRoot = 10;
    private const byte TmplFract = 11;
    private const byte TmplUbar = 12;
    private const byte TmplArrow = 13;
    private const byte TmplInteg = 14;
    private const byte TmplSum = 15;
    private const byte TmplProd = 16;
    private const byte TmplCoprod = 17;
    private const byte TmplUnion = 18;
    private const byte TmplInter = 19;
    private const byte TmplLim = 20;
    private const byte TmplHBrace = 21;
    private const byte TmplSub = 27;
    private const byte TmplSup = 28;
    private const byte TmplSubSup = 29;

    // MTEF Typeface indices (1-based standard MathType styles)
    private const int TfText = 1;
    private const int TfFunction = 2;
    private const int TfVariable = 3;
    private const int TfGreekLc = 4;
    private const int TfGreekUc = 5;
    private const int TfSymbol = 6;
    private const int TfVector = 7;
    private const int TfNumber = 8;
    private const int TfExpand = 22;

    private static readonly HashSet<char> OperatorChars =
    [
        '+', '-', '\u2212', '*', '\u00D7', '\u00B7', '/', '\u00F7', '=', '\u2260', '<', '>',
        '\u2264', '\u2265', '\u00B1', '\u2213', '\u2248', '\u2261', '\u221D', '\u2208', '\u2209',
        '\u2282', '\u2283', '\u2286', '\u2287', '\u222A', '\u2229', '\u2192', '\u2190', '\u2194',
        '\u21D2', '\u21D4', '\u2200', '\u2203', '\u2207', '\u2202', ',', ';', ':', '!', '\u221E', '\u22C5'
    ];

    public static MathNode FromBytes(ReadOnlySpan<byte> data)
    {
        if (OleCompoundFileReader.IsOleCompoundFile(data))
        {
            var native = OleCompoundFileReader.TryExtractEquationNative(data);
            if (native is not null)
                return FromMtef(MtefReader.Read(native));
        }
        return FromMtef(MtefReader.Read(data));
    }

    public static byte[] ToBytes(MathNode node, bool includeOleHeader = true)
        => MtefWriter.Write(ToMtef(node), includeOleHeader);

    public static MathNode FromMtef(MtefStream stream)
    {
        ArgumentNullException.ThrowIfNull(stream);
        return ConvertRecordList(stream.Records);
    }

    // Standard MathType 7.0 EQN_PREFS payload (8 sizes, 33 spaces, 12 styles -> fonts 1..4)
    private static readonly byte[] DefaultEqnPrefsPayload = Convert.FromHexString(
        "08212F458F442F4150F4100F475F4150F21F1E4150F4150F4100F445F425F48F425F4100F4100F435F4100F48F45F42A5F48F48F4100F4100F40F48F417F48F4100F412A5F445F45F45F45F45F410F0C0100010001020202020002000101010001000300040000");

    public static MtefStream ToMtef(MathNode node)
    {
        var header = new MtefHeader(
            Version: 5,
            Platform: 1,       // Windows
            Product: 0,        // MathType
            ProductVersion: 7,
            ProductSubVersion: 8,
            ApplicationKey: "DSMT7",
            EquationOptions: 0);

        var records = new List<MtefRecord>
        {
            new MtefEncodingDefRecord("WinAllBasicCodePages"),
            new MtefFontDefRecord(5, "Times New Roman"),
            new MtefFontDefRecord(3, "Symbol"),
            new MtefFontDefRecord(5, "Courier New"),
            new MtefFontDefRecord(4, "MT Extra"),
            new MtefRawRecord((byte)MtefRecordType.EqnPrefs, DefaultEqnPrefsPayload),
            new MtefSimpleRecord(MtefRecordType.Full),
            ToLineRecord(node)
        };

        return new MtefStream(header, records);
    }

    private static MathNode ConvertRecordList(IReadOnlyList<MtefRecord> records)
    {
        var nodes = new List<MathNode>();

        foreach (var rec in records)
        {
            switch (rec)
            {
                case MtefLineRecord line:
                    var lineNode = ConvertRecordList(line.Children);
                    if (lineNode is MathRowNode r && r.Children.Count == 0)
                        break;
                    nodes.Add(lineNode);
                    break;

                case MtefCharRecord ch:
                    nodes.Add(ConvertChar(ch));
                    break;

                case MtefTmplRecord tmpl:
                    if (TryAttachScriptTemplate(tmpl, nodes))
                        break;
                    nodes.Add(ConvertTmpl(tmpl));
                    break;

                case MtefPileRecord pile:
                    var pileRows = pile.Lines
                        .OfType<MtefLineRecord>()
                        .Select(l => (IReadOnlyList<MathNode>)[ConvertRecordList(l.Children)])
                        .ToList();
                    nodes.Add(new MathMatrixNode(pileRows));
                    break;

                case MtefMatrixRecord mat:
                    nodes.Add(ConvertMatrix(mat));
                    break;
            }
        }

        return nodes.Count switch
        {
            0 => new MathRowNode(),
            1 => nodes[0],
            _ => new MathRowNode(nodes)
        };
    }

    private static bool TryAttachScriptTemplate(MtefTmplRecord tmpl, List<MathNode> nodes)
    {
        if (tmpl.Selector is not (TmplSub or TmplSup or TmplSubSup))
            return false;

        var slots = tmpl.Slots.OfType<MtefLineRecord>().Select(l => ConvertRecordList(l.Children)).ToList();
        if (nodes.Count == 0)
            return false;

        // Standard MTEF: script template follows its base in the parent LINE;
        // slot[0] = sub (for TmplSub/TmplSubSup), slot[1] = sup (for TmplSubSup), or slot[0] = sup (for TmplSup).
        var baseNode = nodes[^1];
        MathNode? sub = null;
        MathNode? sup = null;

        if (tmpl.Selector == TmplSub && slots.Count >= 1)
            sub = slots[0];
        else if (tmpl.Selector == TmplSup && slots.Count >= 1)
            sup = slots[0];
        else if (tmpl.Selector == TmplSubSup)
        {
            sub = slots.Count >= 1 && !IsEmptyNode(slots[0]) ? slots[0] : null;
            sup = slots.Count >= 2 && !IsEmptyNode(slots[1]) ? slots[1] : null;
        }

        nodes[^1] = new MathScriptNode(baseNode, sub, sup);
        return true;
    }

    private static MathNode ConvertChar(MtefCharRecord ch)
    {
        char c = ch.MtCode is > 0 ? (char)ch.MtCode.Value : (char)(ch.FontPosition ?? 0);
        string text = c == '\0' ? "" : c.ToString();

        MathNode node;
        if (text.Length == 1 && char.IsDigit(c))
        {
            node = new MathNumberNode(text);
        }
        else if (text.Length == 1 && OperatorChars.Contains(c))
        {
            node = new MathOperatorNode(text);
        }
        else if (ch.Typeface == TfText)
        {
            node = new MathTextNode(text);
        }
        else
        {
            var variant = ch.Typeface switch
            {
                TfFunction or TfNumber => MathVariant.Normal,
                TfVector => MathVariant.Bold,
                _ => MathVariant.Italic
            };
            node = new MathIdentifierNode(text, variant);
        }

        foreach (var emb in ch.Embellishments)
        {
            var kind = emb.EmbellishmentCode switch
            {
                2 => AccentKind.Dot,
                3 => AccentKind.DoubleDot,
                4 => AccentKind.TripleDot,
                8 => AccentKind.Tilde,
                9 => AccentKind.Hat,
                11 => AccentKind.Vec,
                17 => AccentKind.Overline,
                _ => AccentKind.Hat
            };
            node = new MathAccentNode(node, kind);
        }

        return node;
    }

    private static MathNode ConvertTmpl(MtefTmplRecord tmpl)
    {
        var slots = tmpl.Slots.OfType<MtefLineRecord>().Select(l => ConvertRecordList(l.Children)).ToList();
        MathNode Slot(int idx) => idx < slots.Count ? slots[idx] : new MathRowNode();
        MathNode? OptSlot(int idx) => idx < slots.Count && !IsEmptyNode(slots[idx]) ? slots[idx] : null;

        return tmpl.Selector switch
        {
            TmplAngle => new MathFenceNode(Slot(0), "\u27E8", "\u27E9"),
            TmplParen => new MathFenceNode(Slot(0), "(", ")"),
            TmplBrace => new MathFenceNode(Slot(0), "{", "}"),
            TmplBracket => new MathFenceNode(Slot(0), "[", "]"),
            TmplBar => new MathFenceNode(Slot(0), "|", "|"),
            TmplDoubleBar => new MathFenceNode(Slot(0), "\u2016", "\u2016"),
            TmplFloor => new MathFenceNode(Slot(0), "\u230A", "\u230B"),
            TmplCeiling => new MathFenceNode(Slot(0), "\u2308", "\u2309"),

            TmplRoot => new MathRadicalNode(Slot(0), tmpl.Variation != 0 ? OptSlot(1) : null),

            TmplFract => new MathFractionNode(
                Slot(0),
                Slot(1),
                IsBeveled: (tmpl.Variation & 0x01) != 0,
                HasBar: (tmpl.Variation & 0x02) == 0),

            TmplUbar => new MathAccentNode(Slot(0), (tmpl.Variation & 0x01) != 0 ? AccentKind.Underline : AccentKind.Overline),

            TmplArrow => new MathAccentNode(Slot(0), AccentKind.OverArrow),

            TmplInteg => new MathLargeOpNode(LargeOpKind.Integral, "\u222B", OptSlot(1), OptSlot(2), OptSlot(0)),
            TmplSum => new MathLargeOpNode(LargeOpKind.Sum, "\u2211", OptSlot(1), OptSlot(2), OptSlot(0), LimitsAboveBelow: true),
            TmplProd => new MathLargeOpNode(LargeOpKind.Product, "\u220F", OptSlot(1), OptSlot(2), OptSlot(0), LimitsAboveBelow: true),
            TmplCoprod => new MathLargeOpNode(LargeOpKind.Coproduct, "\u2210", OptSlot(1), OptSlot(2), OptSlot(0), LimitsAboveBelow: true),
            TmplUnion => new MathLargeOpNode(LargeOpKind.Union, "\u22C3", OptSlot(1), OptSlot(2), OptSlot(0), LimitsAboveBelow: true),
            TmplInter => new MathLargeOpNode(LargeOpKind.Intersection, "\u22C2", OptSlot(1), OptSlot(2), OptSlot(0), LimitsAboveBelow: true),
            TmplLim => new MathLargeOpNode(LargeOpKind.Limit, "lim", OptSlot(1), OptSlot(2), OptSlot(0), LimitsAboveBelow: true),

            TmplHBrace => new MathAccentNode(
                Slot(0),
                (tmpl.Variation & 0x01) != 0 ? AccentKind.UnderBrace : AccentKind.OverBrace,
                Label: OptSlot(1)),

            TmplSub => new MathScriptNode(Slot(0), Subscript: OptSlot(1)),
            TmplSup => new MathScriptNode(Slot(0), Superscript: OptSlot(1)),
            TmplSubSup => new MathScriptNode(Slot(0), Subscript: OptSlot(1), Superscript: OptSlot(2)),

            _ => slots.Count == 1 ? slots[0] : new MathRowNode(slots)
        };
    }

    private static MathMatrixNode ConvertMatrix(MtefMatrixRecord mat)
    {
        var slotLines = mat.Cells.OfType<MtefLineRecord>().Select(l => ConvertRecordList(l.Children)).ToList();
        var rows = new List<IReadOnlyList<MathNode>>(mat.Rows);
        int idx = 0;
        for (int r = 0; r < mat.Rows; r++)
        {
            var row = new List<MathNode>(mat.Columns);
            for (int c = 0; c < mat.Columns; c++)
                row.Add(idx < slotLines.Count ? slotLines[idx++] : new MathRowNode());
            rows.Add(row);
        }

        var align = mat.HorizontalJust switch
        {
            0 => MatrixAlignment.Left,
            2 => MatrixAlignment.Right,
            _ => MatrixAlignment.Center
        };
        return new MathMatrixNode(rows, align);
    }

    private static MtefLineRecord ToLineRecord(MathNode? node)
    {
        if (node is null || IsEmptyNode(node))
            return new MtefLineRecord(0x01, 0, 0, null, null, Array.Empty<MtefRecord>());

        var children = new List<MtefRecord>();
        AppendAstNode(node, children);
        return new MtefLineRecord(0x00, 0, 0, null, null, children);
    }

    private static void AppendAstNode(MathNode node, List<MtefRecord> target)
    {
        switch (node)
        {
            case MathRowNode row:
                foreach (var child in row.Children)
                    AppendAstNode(child, target);
                break;

            case MathIdentifierNode id:
                int tf = id.Variant switch
                {
                    MathVariant.Normal => TfFunction,
                    MathVariant.Bold => TfVector,
                    _ => TfVariable
                };
                foreach (char ch in id.Text)
                    target.Add(CreateCharRecord(tf, ch));
                break;

            case MathNumberNode num:
                foreach (char ch in num.Text)
                    target.Add(CreateCharRecord(TfNumber, ch));
                break;

            case MathOperatorNode op:
                foreach (char ch in op.Text)
                    target.Add(CreateOperatorCharRecord(ch));
                break;

            case MathTextNode txt:
                foreach (char ch in txt.Text)
                    target.Add(CreateCharRecord(TfText, ch));
                break;

            case MathSpaceNode:
                target.Add(CreateCharRecord(TfText, ' '));
                break;

            case MathFractionNode frac:
                ushort fracVar = (ushort)((frac.IsBeveled ? 1 : 0) | (!frac.HasBar ? 2 : 0));
                target.Add(new MtefTmplRecord(0, 0, 0, TmplFract, fracVar, 0,
                    [ToLineRecord(frac.Numerator), ToLineRecord(frac.Denominator)]));
                break;

            case MathRadicalNode rad:
                target.Add(new MtefTmplRecord(0, 0, 0, TmplRoot, (ushort)(rad.Index is not null ? 1 : 0), 0,
                    rad.Index is not null
                        ? [ToLineRecord(rad.Radicand), ToLineRecord(rad.Index)]
                        : [ToLineRecord(rad.Radicand)]));
                break;

            case MathScriptNode script:
                AppendAstNode(script.Base, target);
                if (script.Subscript is not null && script.Superscript is not null)
                {
                    target.Add(new MtefTmplRecord(0, 0, 0, TmplSubSup, 0, 0,
                        [ToLineRecord(script.Subscript), ToLineRecord(script.Superscript)]));
                }
                else if (script.Subscript is not null)
                {
                    target.Add(new MtefTmplRecord(0, 0, 0, TmplSub, 0, 0, [ToLineRecord(script.Subscript)]));
                }
                else if (script.Superscript is not null)
                {
                    target.Add(new MtefTmplRecord(0, 0, 0, TmplSup, 0, 0, [ToLineRecord(script.Superscript)]));
                }
                break;

            case MathLargeOpNode op:
                byte sel = op.Kind switch
                {
                    LargeOpKind.Sum => TmplSum,
                    LargeOpKind.Product => TmplProd,
                    LargeOpKind.Coproduct => TmplCoprod,
                    LargeOpKind.Union => TmplUnion,
                    LargeOpKind.Intersection => TmplInter,
                    LargeOpKind.Limit => TmplLim,
                    _ => TmplInteg
                };
                target.Add(new MtefTmplRecord(0, 0, 0, sel, 0, 0,
                    [ToLineRecord(op.Body), ToLineRecord(op.LowerLimit), ToLineRecord(op.UpperLimit)]));
                break;

            case MathFenceNode fence:
                byte fenceSel = fence.OpenDelimiter switch
                {
                    "\u27E8" => TmplAngle,
                    "{" => TmplBrace,
                    "[" => TmplBracket,
                    "|" => TmplBar,
                    "\u2016" => TmplDoubleBar,
                    "\u230A" => TmplFloor,
                    "\u2308" => TmplCeiling,
                    _ => TmplParen
                };
                ushort fenceVar = (ushort)(
                    (!string.IsNullOrEmpty(fence.OpenDelimiter) ? 0x0001 : 0) |
                    (!string.IsNullOrEmpty(fence.CloseDelimiter) ? 0x0002 : 0));
                var fenceSlots = new List<MtefRecord> { ToLineRecord(fence.Content) };
                if (!string.IsNullOrEmpty(fence.OpenDelimiter))
                    fenceSlots.Add(new MtefCharRecord(0, 0, 0, TfExpand, fence.OpenDelimiter[0], null, Array.Empty<MtefEmbellRecord>()));
                if (!string.IsNullOrEmpty(fence.CloseDelimiter))
                    fenceSlots.Add(new MtefCharRecord(0, 0, 0, TfExpand, fence.CloseDelimiter[0], null, Array.Empty<MtefEmbellRecord>()));
                target.Add(new MtefTmplRecord(0, 0, 0, fenceSel, fenceVar, 0, fenceSlots));
                break;

            case MathMatrixNode mat:
                byte rows = (byte)mat.RowCount;
                byte cols = (byte)mat.ColumnCount;
                byte hjust = mat.Alignment switch
                {
                    MatrixAlignment.Left => 0,
                    MatrixAlignment.Right => 2,
                    _ => 1
                };
                var cells = new List<MtefRecord>(rows * cols);
                foreach (var r in mat.Rows)
                    foreach (var cell in r)
                        cells.Add(ToLineRecord(cell));

                target.Add(new MtefMatrixRecord(
                    0, 0, 0,
                    VerticalAlign: 1,
                    HorizontalJust: hjust,
                    VerticalJust: 1,
                    Rows: rows,
                    Columns: cols,
                    RowPartitions: new byte[(rows + 4) / 4],
                    ColumnPartitions: new byte[(cols + 4) / 4],
                    Cells: cells));
                break;

            case MathAccentNode acc:
                if (acc.Kind is AccentKind.OverBrace or AccentKind.UnderBrace)
                {
                    target.Add(new MtefTmplRecord(0, 0, 0, TmplHBrace, (ushort)(acc.Kind == AccentKind.UnderBrace ? 1 : 0), 0,
                        [ToLineRecord(acc.Base), ToLineRecord(acc.Label)]));
                }
                else if (acc.Kind is AccentKind.Overline or AccentKind.Underline)
                {
                    target.Add(new MtefTmplRecord(0, 0, 0, TmplUbar, (ushort)(acc.Kind == AccentKind.Underline ? 1 : 0), 0,
                        [ToLineRecord(acc.Base)]));
                }
                else
                {
                    byte embCode = acc.Kind switch
                    {
                        AccentKind.Dot => 2,
                        AccentKind.DoubleDot => 3,
                        AccentKind.TripleDot => 4,
                        AccentKind.Tilde => 8,
                        AccentKind.Hat => 9,
                        AccentKind.Vec or AccentKind.OverArrow => 11,
                        _ => 9
                    };
                    var temp = new List<MtefRecord>();
                    AppendAstNode(acc.Base, temp);
                    if (temp.Count == 1 && temp[0] is MtefCharRecord baseChar)
                    {
                        var embells = baseChar.Embellishments.Append(new MtefEmbellRecord(0, 0, 0, embCode)).ToArray();
                        target.Add(baseChar with { Embellishments = embells });
                    }
                    else
                    {
                        target.AddRange(temp);
                    }
                }
                break;
        }
    }

    private static MtefCharRecord CreateCharRecord(int typeface, char ch)
    {
        byte? fontPos = ch is >= '\u0020' and <= '\u007E' ? (byte)ch : null;
        byte opts = fontPos.HasValue ? (byte)0x04 : (byte)0x00;
        return new MtefCharRecord(opts, 0, 0, typeface, ch, fontPos, Array.Empty<MtefEmbellRecord>());
    }

    private static MtefCharRecord CreateOperatorCharRecord(char ch)
    {
        byte? fontPos = ch switch
        {
            >= '\u0020' and <= '\u007E' => (byte)ch,
            '\u2212' => 0x2D, // − (Symbol font 0x2D, keeps MtCode 0x2212)
            '\u00B1' => 0xB1, // ±
            '\u00D7' => 0xB4, // ×
            '\u00F7' => 0xB8, // ÷
            '\u2190' => 0xAC, // ←
            '\u2192' => 0xAE, // →
            '\u2194' => 0xAB, // ↔
            '\u21D0' => 0xDC, // ⇐
            '\u21D2' => 0xDE, // ⇒
            '\u21D4' => 0xDB, // ⇔
            '\u221E' => 0xA5, // ∞
            '\u2264' => 0xA3, // ≤
            '\u2265' => 0xB3, // ≥
            '\u2260' => 0xB9, // ≠
            '\u2261' => 0xBA, // ≡
            '\u2248' => 0xBB, // ≈
            '\u2208' => 0xCE, // ∈
            '\u2209' => 0xCF, // ∉
            '\u2282' => 0xCC, // ⊂
            '\u2283' => 0xC9, // ⊃
            '\u2286' => 0xCD, // ⊆
            '\u2287' => 0xCA, // ⊇
            '\u222A' => 0xC8, // ∪
            '\u2229' => 0xC7, // ∩
            '\u2200' => 0x22, // ∀
            '\u2203' => 0x24, // ∃
            '\u2202' => 0xB6, // ∂
            '\u2207' => 0xD1, // ∇
            '\u22C5' => 0xD7, // ⋅
            '\u00AC' => 0xD8, // ¬
            '\u2227' => 0xD9, // ∧
            '\u2228' => 0xDA, // ∨
            _ => null
        };

        byte opts = fontPos.HasValue ? (byte)0x04 : (byte)0x00;
        return new MtefCharRecord(opts, 0, 0, TfSymbol, ch, fontPos, Array.Empty<MtefEmbellRecord>());
    }

    private static bool IsEmptyNode(MathNode node)
        => node is MathRowNode r && r.Children.Count == 0;
}
