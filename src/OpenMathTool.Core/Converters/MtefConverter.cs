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
        var fontDefs = stream.Records.OfType<MtefFontDefRecord>().Select(f => f.Name).ToList();
        return ConvertRecordList(stream.Records, fontDefs);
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

        var baseFonts = new List<string> { "Times New Roman", "Symbol", "Courier New", "MT Extra" };
        var records = new List<MtefRecord>
        {
            new MtefEncodingDefRecord("WinAllBasicCodePages"),
            new MtefFontDefRecord(5, "Times New Roman"),
            new MtefFontDefRecord(3, "Symbol"),
            new MtefFontDefRecord(5, "Courier New"),
            new MtefFontDefRecord(4, "MT Extra")
        };

        var pinnedFonts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        CollectPinnedFonts(node, baseFonts, records, pinnedFonts);

        records.Add(new MtefRawRecord((byte)MtefRecordType.EqnPrefs, DefaultEqnPrefsPayload));
        records.Add(new MtefSimpleRecord(MtefRecordType.Full));
        records.Add(ToLineRecord(node, pinnedFonts));

        return new MtefStream(header, records);
    }

    private static void CollectPinnedFonts(
        MathNode node,
        List<string> baseFonts,
        List<MtefRecord> records,
        Dictionary<string, int> pinnedFonts)
    {
        void RegisterFont(string? fontFamily)
        {
            if (string.IsNullOrWhiteSpace(fontFamily) ||
                string.Equals(fontFamily, "Cambria Math", StringComparison.OrdinalIgnoreCase) ||
                pinnedFonts.ContainsKey(fontFamily))
                return;

            int baseIdx = baseFonts.FindIndex(f => string.Equals(f, fontFamily, StringComparison.OrdinalIgnoreCase));
            if (baseIdx >= 0)
            {
                pinnedFonts[fontFamily] = -(baseIdx + 1);
                return;
            }

            baseFonts.Add(fontFamily);
            records.Add(new MtefFontDefRecord(5, fontFamily));
            pinnedFonts[fontFamily] = -baseFonts.Count;
        }

        switch (node)
        {
            case MathIdentifierNode id:
                RegisterFont(id.FontFamily);
                break;
            case MathNumberNode num:
                RegisterFont(num.FontFamily);
                break;
            case MathOperatorNode op:
                RegisterFont(op.FontFamily);
                break;
            case MathTextNode txt:
                RegisterFont(txt.FontFamily);
                break;
            case MathRowNode row:
                foreach (var c in row.Children) CollectPinnedFonts(c, baseFonts, records, pinnedFonts);
                break;
            case MathFractionNode frac:
                CollectPinnedFonts(frac.Numerator, baseFonts, records, pinnedFonts);
                CollectPinnedFonts(frac.Denominator, baseFonts, records, pinnedFonts);
                break;
            case MathRadicalNode rad:
                CollectPinnedFonts(rad.Radicand, baseFonts, records, pinnedFonts);
                if (rad.Index is not null) CollectPinnedFonts(rad.Index, baseFonts, records, pinnedFonts);
                break;
            case MathScriptNode sc:
                CollectPinnedFonts(sc.Base, baseFonts, records, pinnedFonts);
                if (sc.Subscript is not null) CollectPinnedFonts(sc.Subscript, baseFonts, records, pinnedFonts);
                if (sc.Superscript is not null) CollectPinnedFonts(sc.Superscript, baseFonts, records, pinnedFonts);
                break;
            case MathLargeOpNode lop:
                if (lop.LowerLimit is not null) CollectPinnedFonts(lop.LowerLimit, baseFonts, records, pinnedFonts);
                if (lop.UpperLimit is not null) CollectPinnedFonts(lop.UpperLimit, baseFonts, records, pinnedFonts);
                if (lop.Body is not null) CollectPinnedFonts(lop.Body, baseFonts, records, pinnedFonts);
                break;
            case MathMatrixNode mat:
                foreach (var r in mat.Rows)
                    foreach (var cell in r)
                        CollectPinnedFonts(cell, baseFonts, records, pinnedFonts);
                break;
            case MathFenceNode fence:
                CollectPinnedFonts(fence.Content, baseFonts, records, pinnedFonts);
                break;
            case MathAccentNode acc:
                CollectPinnedFonts(acc.Base, baseFonts, records, pinnedFonts);
                if (acc.Label is not null) CollectPinnedFonts(acc.Label, baseFonts, records, pinnedFonts);
                break;
        }
    }

    private static MathNode ConvertRecordList(IReadOnlyList<MtefRecord> records, IReadOnlyList<string> fontDefs)
    {
        var nodes = new List<MathNode>();

        foreach (var rec in records)
        {
            switch (rec)
            {
                case MtefLineRecord line:
                    var lineNode = ConvertRecordList(line.Children, fontDefs);
                    if (lineNode is MathRowNode r && r.Children.Count == 0)
                        break;
                    nodes.Add(lineNode);
                    break;

                case MtefCharRecord ch:
                    nodes.Add(ConvertChar(ch, fontDefs));
                    break;

                case MtefTmplRecord tmpl:
                    if (TryAttachScriptTemplate(tmpl, nodes, fontDefs))
                        break;
                    nodes.Add(ConvertTmpl(tmpl, fontDefs));
                    break;

                case MtefPileRecord pile:
                    var pileRows = pile.Lines
                        .OfType<MtefLineRecord>()
                        .Select(l => (IReadOnlyList<MathNode>)[ConvertRecordList(l.Children, fontDefs)])
                        .ToList();
                    nodes.Add(new MathMatrixNode(pileRows));
                    break;

                case MtefMatrixRecord mat:
                    nodes.Add(ConvertMatrix(mat, fontDefs));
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

    private static bool TryAttachScriptTemplate(MtefTmplRecord tmpl, List<MathNode> nodes, IReadOnlyList<string> fontDefs)
    {
        if (tmpl.Selector is not (TmplSub or TmplSup or TmplSubSup))
            return false;

        var slots = tmpl.Slots.OfType<MtefLineRecord>().Select(l => ConvertRecordList(l.Children, fontDefs)).ToList();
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

    private static MathNode ConvertChar(MtefCharRecord ch, IReadOnlyList<string> fontDefs)
    {
        char c = ch.MtCode is > 0 ? (char)ch.MtCode.Value : (char)(ch.FontPosition ?? 0);
        string text = c == '\0' ? "" : c.ToString();

        string? fontFamily = null;
        if (ch.Typeface < 0)
        {
            int idx = -ch.Typeface - 1;
            if (idx >= 0 && idx < fontDefs.Count)
                fontFamily = fontDefs[idx];
        }

        MathNode node;
        if (text.Length == 1 && char.IsDigit(c))
        {
            node = new MathNumberNode(text, FontFamily: fontFamily);
        }
        else if (text.Length == 1 && OperatorChars.Contains(c))
        {
            node = new MathOperatorNode(text, FontFamily: fontFamily);
        }
        else if (ch.Typeface == TfText)
        {
            node = new MathTextNode(text, FontFamily: fontFamily);
        }
        else
        {
            var variant = ch.Typeface switch
            {
                TfFunction or TfNumber => MathVariant.Normal,
                TfVector => MathVariant.Bold,
                _ => MathVariant.Italic
            };
            node = new MathIdentifierNode(text, variant, FontFamily: fontFamily);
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

    private static MathNode ConvertTmpl(MtefTmplRecord tmpl, IReadOnlyList<string> fontDefs)
    {
        var slots = tmpl.Slots.OfType<MtefLineRecord>().Select(l => ConvertRecordList(l.Children, fontDefs)).ToList();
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

    private static MathMatrixNode ConvertMatrix(MtefMatrixRecord mat, IReadOnlyList<string> fontDefs)
    {
        var slotLines = mat.Cells.OfType<MtefLineRecord>().Select(l => ConvertRecordList(l.Children, fontDefs)).ToList();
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

    private static MtefLineRecord ToLineRecord(MathNode? node, IReadOnlyDictionary<string, int> pinnedFonts)
    {
        if (node is null || IsEmptyNode(node))
            return new MtefLineRecord(0x01, 0, 0, null, null, Array.Empty<MtefRecord>());

        var children = new List<MtefRecord>();
        AppendAstNode(node, children, pinnedFonts);
        return new MtefLineRecord(0x00, 0, 0, null, null, children);
    }

    private static void AppendAstNode(MathNode node, List<MtefRecord> target, IReadOnlyDictionary<string, int> pinnedFonts)
    {
        switch (node)
        {
            case MathRowNode row:
                foreach (var child in row.Children)
                    AppendAstNode(child, target, pinnedFonts);
                break;

            case MathIdentifierNode id:
                int tf = !string.IsNullOrWhiteSpace(id.FontFamily) && pinnedFonts.TryGetValue(id.FontFamily, out int idPinned)
                    ? idPinned
                    : id.Variant switch
                    {
                        MathVariant.Normal => TfFunction,
                        MathVariant.Bold => TfVector,
                        _ => TfVariable
                    };
                foreach (char ch in id.Text)
                    target.Add(CreateCharRecord(tf, ch));
                break;

            case MathNumberNode num:
                int numTf = !string.IsNullOrWhiteSpace(num.FontFamily) && pinnedFonts.TryGetValue(num.FontFamily, out int numPinned)
                    ? numPinned
                    : TfNumber;
                foreach (char ch in num.Text)
                    target.Add(CreateCharRecord(numTf, ch));
                break;

            case MathOperatorNode op:
                if (!string.IsNullOrWhiteSpace(op.FontFamily) && pinnedFonts.TryGetValue(op.FontFamily, out int opPinned))
                {
                    foreach (char ch in op.Text)
                        target.Add(CreateCharRecord(opPinned, ch));
                }
                else
                {
                    foreach (char ch in op.Text)
                        target.Add(CreateOperatorCharRecord(ch));
                }
                break;

            case MathTextNode txt:
                int txtTf = !string.IsNullOrWhiteSpace(txt.FontFamily) && pinnedFonts.TryGetValue(txt.FontFamily, out int txtPinned)
                    ? txtPinned
                    : TfText;
                foreach (char ch in txt.Text)
                    target.Add(CreateCharRecord(txtTf, ch));
                break;

            case MathSpaceNode:
                target.Add(CreateCharRecord(TfText, ' '));
                break;

            case MathFractionNode frac:
                ushort fracVar = (ushort)((frac.IsBeveled ? 1 : 0) | (!frac.HasBar ? 2 : 0));
                target.Add(new MtefTmplRecord(0, 0, 0, TmplFract, fracVar, 0,
                    [ToLineRecord(frac.Numerator, pinnedFonts), ToLineRecord(frac.Denominator, pinnedFonts)]));
                break;

            case MathRadicalNode rad:
                target.Add(new MtefTmplRecord(0, 0, 0, TmplRoot, (ushort)(rad.Index is not null ? 1 : 0), 0,
                    rad.Index is not null
                        ? [ToLineRecord(rad.Radicand, pinnedFonts), ToLineRecord(rad.Index, pinnedFonts)]
                        : [ToLineRecord(rad.Radicand, pinnedFonts)]));
                break;

            case MathScriptNode script:
                AppendAstNode(script.Base, target, pinnedFonts);
                if (script.Subscript is not null && script.Superscript is not null)
                {
                    target.Add(new MtefTmplRecord(0, 0, 0, TmplSubSup, 0, 0,
                        [ToLineRecord(script.Subscript, pinnedFonts), ToLineRecord(script.Superscript, pinnedFonts)]));
                }
                else if (script.Subscript is not null)
                {
                    target.Add(new MtefTmplRecord(0, 0, 0, TmplSub, 0, 0, [ToLineRecord(script.Subscript, pinnedFonts)]));
                }
                else if (script.Superscript is not null)
                {
                    target.Add(new MtefTmplRecord(0, 0, 0, TmplSup, 0, 0, [ToLineRecord(script.Superscript, pinnedFonts)]));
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
                    [ToLineRecord(op.Body, pinnedFonts), ToLineRecord(op.LowerLimit, pinnedFonts), ToLineRecord(op.UpperLimit, pinnedFonts)]));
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
                var fenceSlots = new List<MtefRecord> { ToLineRecord(fence.Content, pinnedFonts) };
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
                        cells.Add(ToLineRecord(cell, pinnedFonts));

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
                        [ToLineRecord(acc.Base, pinnedFonts), ToLineRecord(acc.Label, pinnedFonts)]));
                }
                else if (acc.Kind is AccentKind.Overline or AccentKind.Underline)
                {
                    target.Add(new MtefTmplRecord(0, 0, 0, TmplUbar, (ushort)(acc.Kind == AccentKind.Underline ? 1 : 0), 0,
                        [ToLineRecord(acc.Base, pinnedFonts)]));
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
                    AppendAstNode(acc.Base, temp, pinnedFonts);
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
