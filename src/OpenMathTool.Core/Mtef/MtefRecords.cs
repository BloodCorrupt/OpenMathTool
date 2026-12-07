namespace OpenMathTool.Core.Mtef;

/// <summary>
/// 28-byte <c>EQNOLEFILEHDR</c> header at the start of an OLE <c>Equation Native</c> stream.
/// </summary>
public sealed record EqnOleFileHeader(
    ushort HeaderSize,
    uint Version,
    ushort ClipboardFormat,
    uint MtefLength,
    uint Reserved1 = 0,
    uint Reserved2 = 0,
    uint Reserved3 = 0,
    uint Reserved4 = 0)
{
    public const int ByteSize = 28;
    public const uint DefaultVersion = 0x00020000;
}

/// <summary>
/// MTEF stream header (v3 or v5).
/// </summary>
public sealed record MtefHeader(
    byte Version,
    byte Platform,
    byte Product,
    byte ProductVersion,
    byte ProductSubVersion,
    string ApplicationKey = "DSMT4",
    byte EquationOptions = 0);

/// <summary>
/// Complete parsed MTEF stream.
/// </summary>
public sealed record MtefStream(
    MtefHeader Header,
    IReadOnlyList<MtefRecord> Records,
    EqnOleFileHeader? OleHeader = null);

public enum MtefRecordType : byte
{
    End = 0,
    Line = 1,
    Char = 2,
    Tmpl = 3,
    Pile = 4,
    Matrix = 5,
    Embell = 6,
    Ruler = 7,
    FontStyleDef = 8,
    Size = 9,
    Full = 10,
    Sub = 11,
    Sub2 = 12,
    Sym = 13,
    SubSym = 14,
    Color = 15,
    ColorDef = 16,
    FontDef = 17,
    EqnPrefs = 18,
    EncodingDef = 19,
    Comment = 102
}

public abstract record MtefRecord(MtefRecordType Type, byte Options = 0);

public sealed record MtefEndRecord() : MtefRecord(MtefRecordType.End);

public sealed record MtefLineRecord(
    byte Options,
    short NudgeDx,
    short NudgeDy,
    ushort? LineSpacing,
    MtefRulerRecord? Ruler,
    IReadOnlyList<MtefRecord> Children) : MtefRecord(MtefRecordType.Line, Options);

public sealed record MtefCharRecord(
    byte Options,
    short NudgeDx,
    short NudgeDy,
    int Typeface,
    ushort? MtCode,
    ushort? FontPosition,
    IReadOnlyList<MtefEmbellRecord> Embellishments) : MtefRecord(MtefRecordType.Char, Options);

public sealed record MtefTmplRecord(
    byte Options,
    short NudgeDx,
    short NudgeDy,
    byte Selector,
    ushort Variation,
    byte TemplateOptions,
    IReadOnlyList<MtefRecord> Slots) : MtefRecord(MtefRecordType.Tmpl, Options);

public sealed record MtefPileRecord(
    byte Options,
    short NudgeDx,
    short NudgeDy,
    byte HorizontalAlign,
    byte VerticalAlign,
    MtefRulerRecord? Ruler,
    IReadOnlyList<MtefRecord> Lines) : MtefRecord(MtefRecordType.Pile, Options);

public sealed record MtefMatrixRecord(
    byte Options,
    short NudgeDx,
    short NudgeDy,
    byte VerticalAlign,
    byte HorizontalJust,
    byte VerticalJust,
    byte Rows,
    byte Columns,
    byte[] RowPartitions,
    byte[] ColumnPartitions,
    IReadOnlyList<MtefRecord> Cells) : MtefRecord(MtefRecordType.Matrix, Options);

public sealed record MtefEmbellRecord(
    byte Options,
    short NudgeDx,
    short NudgeDy,
    byte EmbellishmentCode) : MtefRecord(MtefRecordType.Embell, Options);

public sealed record MtefRulerStop(byte Type, ushort Position);

public sealed record MtefRulerRecord(IReadOnlyList<MtefRulerStop> Stops) : MtefRecord(MtefRecordType.Ruler);

public sealed record MtefFontStyleDefRecord(ushort FontDefIndex, byte Style) : MtefRecord(MtefRecordType.FontStyleDef);

public sealed record MtefFontV3Record(byte Typeface, byte Style, string Name) : MtefRecord(MtefRecordType.FontStyleDef);

public sealed record MtefSizeRecord(byte Selector, byte? LSize = null, ushort? DSize = null) : MtefRecord(MtefRecordType.Size);

public sealed record MtefSimpleRecord(MtefRecordType RecordType) : MtefRecord(RecordType);

public sealed record MtefColorRecord(ushort ColorDefIndex) : MtefRecord(MtefRecordType.Color);

public sealed record MtefColorDefRecord(byte Options, ushort[] Components, string? Name) : MtefRecord(MtefRecordType.ColorDef, Options);

public sealed record MtefFontDefRecord(ushort EncodingIndex, string Name) : MtefRecord(MtefRecordType.FontDef);

public sealed record MtefEncodingDefRecord(string Name) : MtefRecord(MtefRecordType.EncodingDef);

public sealed record MtefRawRecord(byte Tag, byte[] Payload) : MtefRecord((MtefRecordType)Tag);
