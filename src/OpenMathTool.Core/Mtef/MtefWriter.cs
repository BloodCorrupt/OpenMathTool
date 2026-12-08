using System.Buffers.Binary;
using System.Runtime.InteropServices;
using System.Text;

namespace OpenMathTool.Core.Mtef;

/// <summary>
/// Binary writer for MathType MTEF v5 (and v3) streams, with optional 28-byte <c>EQNOLEFILEHDR</c>.
/// </summary>
public sealed class MtefWriter
{
    private const byte OptNudge = 0x08;
    private const byte OptLineNull = 0x01;
    private const byte OptLineRuler = 0x02;
    private const byte OptLineLspace = 0x04;

    private const byte OptCharEmbell = 0x01;
    private const byte OptCharEnc8 = 0x04;
    private const byte OptCharEnc16 = 0x10;
    private const byte OptCharNoMt = 0x20;

    private readonly MemoryStream _ms = new();
    private readonly byte _version;

    private MtefWriter(byte version)
    {
        _version = version;
    }

    public static byte[] Write(MtefStream stream, bool includeOleHeader = true)
    {
        var writer = new MtefWriter(stream.Header.Version);
        writer.WriteHeader(stream.Header);
        foreach (var rec in stream.Records)
            writer.WriteRecord(rec);
        writer.WriteByte((byte)MtefRecordType.End);

        byte[] mtefBytes = writer._ms.ToArray();
        if (!includeOleHeader)
            return mtefBytes;

        byte[] result = new byte[EqnOleFileHeader.ByteSize + mtefBytes.Length];
        ushort defaultCf = OperatingSystem.IsWindows() ? (ushort)RegisterClipboardFormatW("MathType EF") : (ushort)0;
        var hdr = stream.OleHeader ?? new EqnOleFileHeader(
            EqnOleFileHeader.ByteSize,
            EqnOleFileHeader.DefaultVersion,
            ClipboardFormat: defaultCf,
            MtefLength: (uint)mtefBytes.Length);

        var span = result.AsSpan();
        BinaryPrimitives.WriteUInt16LittleEndian(span[0..2], EqnOleFileHeader.ByteSize);
        BinaryPrimitives.WriteUInt32LittleEndian(span[2..6], hdr.Version);
        BinaryPrimitives.WriteUInt16LittleEndian(span[6..8], hdr.ClipboardFormat);
        BinaryPrimitives.WriteUInt32LittleEndian(span[8..12], (uint)mtefBytes.Length);
        BinaryPrimitives.WriteUInt32LittleEndian(span[12..16], hdr.Reserved1);
        BinaryPrimitives.WriteUInt32LittleEndian(span[16..20], hdr.Reserved2);
        BinaryPrimitives.WriteUInt32LittleEndian(span[20..24], hdr.Reserved3);
        BinaryPrimitives.WriteUInt32LittleEndian(span[24..28], hdr.Reserved4);

        mtefBytes.CopyTo(result, EqnOleFileHeader.ByteSize);
        return result;
    }

    private void WriteByte(byte b) => _ms.WriteByte(b);

    private void WriteUInt16(ushort value)
    {
        Span<byte> buf = stackalloc byte[2];
        BinaryPrimitives.WriteUInt16LittleEndian(buf, value);
        _ms.Write(buf);
    }

    private void WriteInt16(short value)
    {
        Span<byte> buf = stackalloc byte[2];
        BinaryPrimitives.WriteInt16LittleEndian(buf, value);
        _ms.Write(buf);
    }

    private void WriteMtUint(ushort value)
    {
        if (value < 0xFF)
        {
            WriteByte((byte)value);
        }
        else
        {
            WriteByte(0xFF);
            WriteUInt16(value);
        }
    }

    private void WriteStringZ(string s)
    {
        if (!string.IsNullOrEmpty(s))
        {
            byte[] bytes = Encoding.Latin1.GetBytes(s);
            _ms.Write(bytes);
        }
        WriteByte(0);
    }

    private void WriteNudge(byte opts, short dx, short dy)
    {
        if ((opts & OptNudge) == 0) return;

        if (dx is >= -127 and <= 127 && dy is >= -127 and <= 127 && !(dx == 0 && dy == 0))
        {
            WriteByte((byte)(dx + 128));
            WriteByte((byte)(dy + 128));
        }
        else
        {
            WriteByte(0x80);
            WriteByte(0x80);
            WriteInt16(dx);
            WriteInt16(dy);
        }
    }

    private void WriteHeader(MtefHeader header)
    {
        WriteByte(header.Version);
        WriteByte(header.Platform);
        WriteByte(header.Product);
        WriteByte(header.ProductVersion);
        WriteByte(header.ProductSubVersion);
        if (header.Version >= 5)
        {
            WriteStringZ(header.ApplicationKey);
            WriteByte(header.EquationOptions);
        }
    }

    private void WriteTag(MtefRecordType type, byte opts, bool hasOptsByte)
    {
        if (_version >= 5)
        {
            WriteByte((byte)type);
            if (hasOptsByte)
                WriteByte(opts);
        }
        else
        {
            WriteByte((byte)(((opts & 0x0F) << 4) | ((byte)type & 0x0F)));
        }
    }

    private void WriteRecord(MtefRecord record)
    {
        switch (record)
        {
            case MtefEndRecord:
                WriteByte((byte)MtefRecordType.End);
                break;

            case MtefLineRecord line:
                byte lineOpts = line.Options;
                if (line.Children.Count == 0) lineOpts |= OptLineNull;
                else lineOpts &= unchecked((byte)~OptLineNull);
                WriteTag(MtefRecordType.Line, lineOpts, true);
                WriteNudge(lineOpts, line.NudgeDx, line.NudgeDy);
                if ((lineOpts & OptLineLspace) != 0)
                    WriteUInt16(line.LineSpacing ?? 0);
                if ((lineOpts & OptLineRuler) != 0 && line.Ruler is not null)
                    WriteRuler(line.Ruler, includeTag: _version >= 5);
                if ((lineOpts & OptLineNull) == 0)
                {
                    foreach (var child in line.Children)
                        WriteRecord(child);
                    WriteByte((byte)MtefRecordType.End);
                }
                break;

            case MtefCharRecord ch:
                byte charOpts = ch.Options;
                if (ch.Embellishments.Count > 0) charOpts |= OptCharEmbell;
                WriteTag(MtefRecordType.Char, charOpts, true);
                WriteNudge(charOpts, ch.NudgeDx, ch.NudgeDy);
                WriteByte(_version >= 5 ? (byte)(ch.Typeface + 128) : unchecked((byte)(sbyte)ch.Typeface));
                if ((charOpts & OptCharNoMt) == 0)
                    WriteUInt16(ch.MtCode ?? 0);
                if ((charOpts & OptCharEnc8) != 0)
                    WriteByte((byte)(ch.FontPosition ?? 0));
                else if ((charOpts & OptCharEnc16) != 0)
                    WriteUInt16(ch.FontPosition ?? 0);
                if ((charOpts & OptCharEmbell) != 0)
                {
                    foreach (var emb in ch.Embellishments)
                        WriteRecord(emb);
                    WriteByte((byte)MtefRecordType.End);
                }
                break;

            case MtefTmplRecord tmpl:
                WriteTag(MtefRecordType.Tmpl, tmpl.Options, true);
                WriteNudge(tmpl.Options, tmpl.NudgeDx, tmpl.NudgeDy);
                WriteByte(tmpl.Selector);
                if (_version >= 5 && tmpl.Variation > 0x7F)
                {
                    WriteByte((byte)((tmpl.Variation & 0x7F) | 0x80));
                    WriteByte((byte)(tmpl.Variation >> 8));
                }
                else
                {
                    WriteByte((byte)tmpl.Variation);
                }
                WriteByte(tmpl.TemplateOptions);
                foreach (var slot in tmpl.Slots)
                    WriteRecord(slot);
                WriteByte((byte)MtefRecordType.End);
                break;

            case MtefPileRecord pile:
                WriteTag(MtefRecordType.Pile, pile.Options, true);
                WriteNudge(pile.Options, pile.NudgeDx, pile.NudgeDy);
                WriteByte(pile.HorizontalAlign);
                WriteByte(pile.VerticalAlign);
                if ((pile.Options & OptLineRuler) != 0 && pile.Ruler is not null)
                    WriteRuler(pile.Ruler, includeTag: _version >= 5);
                foreach (var line in pile.Lines)
                    WriteRecord(line);
                WriteByte((byte)MtefRecordType.End);
                break;

            case MtefMatrixRecord mat:
                WriteTag(MtefRecordType.Matrix, mat.Options, true);
                WriteNudge(mat.Options, mat.NudgeDx, mat.NudgeDy);
                WriteByte(mat.VerticalAlign);
                WriteByte(mat.HorizontalJust);
                WriteByte(mat.VerticalJust);
                WriteByte(mat.Rows);
                WriteByte(mat.Columns);
                _ms.Write(mat.RowPartitions);
                _ms.Write(mat.ColumnPartitions);
                foreach (var cell in mat.Cells)
                    WriteRecord(cell);
                WriteByte((byte)MtefRecordType.End);
                break;

            case MtefEmbellRecord emb:
                WriteTag(MtefRecordType.Embell, emb.Options, true);
                WriteNudge(emb.Options, emb.NudgeDx, emb.NudgeDy);
                WriteByte(emb.EmbellishmentCode);
                break;

            case MtefRulerRecord ruler:
                WriteRuler(ruler, includeTag: true);
                break;

            case MtefFontStyleDefRecord fsd:
                WriteTag(MtefRecordType.FontStyleDef, 0, false);
                WriteMtUint(fsd.FontDefIndex);
                WriteByte(fsd.Style);
                break;

            case MtefFontV3Record fv3:
                WriteTag(MtefRecordType.FontStyleDef, 0, false);
                WriteByte(fv3.Typeface);
                WriteByte(fv3.Style);
                WriteStringZ(fv3.Name);
                break;

            case MtefSizeRecord size:
                WriteTag(MtefRecordType.Size, 0, false);
                WriteByte(size.Selector);
                if (size.Selector == 101)
                    WriteUInt16(size.DSize ?? 0);
                else if (size.Selector == 100)
                {
                    WriteByte(size.LSize ?? 0);
                    WriteUInt16(size.DSize ?? 0);
                }
                break;

            case MtefSimpleRecord simple:
                WriteTag(simple.RecordType, 0, false);
                break;

            case MtefColorRecord color:
                WriteTag(MtefRecordType.Color, 0, false);
                WriteMtUint(color.ColorDefIndex);
                break;

            case MtefColorDefRecord cdef:
                WriteTag(MtefRecordType.ColorDef, cdef.Options, true);
                foreach (var c in cdef.Components)
                    WriteUInt16(c);
                if ((cdef.Options & 0x04) != 0)
                    WriteStringZ(cdef.Name ?? "");
                break;

            case MtefFontDefRecord fdef:
                WriteTag(MtefRecordType.FontDef, 0, false);
                WriteMtUint(fdef.EncodingIndex);
                WriteStringZ(fdef.Name);
                break;

            case MtefEncodingDefRecord edef:
                WriteTag(MtefRecordType.EncodingDef, 0, false);
                WriteStringZ(edef.Name);
                break;

            case MtefRawRecord raw:
                if (raw.Tag == (byte)MtefRecordType.EqnPrefs)
                {
                    WriteTag(MtefRecordType.EqnPrefs, raw.Options, true);
                    _ms.Write(raw.Payload);
                }
                else
                {
                    WriteByte(raw.Tag);
                    if (raw.Tag >= 100)
                    {
                        WriteMtUint((ushort)raw.Payload.Length);
                        _ms.Write(raw.Payload);
                    }
                }
                break;
        }
    }

    private void WriteRuler(MtefRulerRecord ruler, bool includeTag)
    {
        if (includeTag)
            WriteTag(MtefRecordType.Ruler, 0, false);
        WriteByte((byte)ruler.Stops.Count);
        foreach (var stop in ruler.Stops)
        {
            WriteByte(stop.Type);
            WriteUInt16(stop.Position);
        }
    }

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern uint RegisterClipboardFormatW(string lpszFormat);
}
