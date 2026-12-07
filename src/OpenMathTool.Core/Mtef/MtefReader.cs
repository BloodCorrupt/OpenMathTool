using System.Buffers.Binary;
using System.Text;

namespace OpenMathTool.Core.Mtef;

/// <summary>
/// Binary parser for MathType MTEF v3 and v5 streams, including optional 28-byte <c>EQNOLEFILEHDR</c>.
/// </summary>
public sealed class MtefReader
{
    private const byte OptNudge = 0x08;
    private const byte OptLineNull = 0x01;
    private const byte OptLineRuler = 0x02;
    private const byte OptLineLspace = 0x04;

    private const byte OptCharEmbell = 0x01;
    private const byte OptCharEnc8 = 0x04;
    private const byte OptCharEnc16 = 0x10;
    private const byte OptCharNoMt = 0x20;

    private readonly ReadOnlyMemory<byte> _buffer;
    private int _pos;
    private byte _version;

    private MtefReader(ReadOnlyMemory<byte> buffer)
    {
        _buffer = buffer;
    }

    public static MtefStream Read(ReadOnlySpan<byte> data)
    {
        EqnOleFileHeader? oleHeader = null;
        int offset = 0;

        if (data.Length >= EqnOleFileHeader.ByteSize &&
            BinaryPrimitives.ReadUInt16LittleEndian(data) == EqnOleFileHeader.ByteSize)
        {
            oleHeader = new EqnOleFileHeader(
                HeaderSize: BinaryPrimitives.ReadUInt16LittleEndian(data[0..2]),
                Version: BinaryPrimitives.ReadUInt32LittleEndian(data[2..6]),
                ClipboardFormat: BinaryPrimitives.ReadUInt16LittleEndian(data[6..8]),
                MtefLength: BinaryPrimitives.ReadUInt32LittleEndian(data[8..12]),
                Reserved1: BinaryPrimitives.ReadUInt32LittleEndian(data[12..16]),
                Reserved2: BinaryPrimitives.ReadUInt32LittleEndian(data[16..20]),
                Reserved3: BinaryPrimitives.ReadUInt32LittleEndian(data[20..24]),
                Reserved4: BinaryPrimitives.ReadUInt32LittleEndian(data[24..28]));
            offset = EqnOleFileHeader.ByteSize;
        }

        int end = oleHeader is not null && oleHeader.MtefLength > 0 && offset + (int)oleHeader.MtefLength <= data.Length
            ? offset + (int)oleHeader.MtefLength
            : data.Length;

        var reader = new MtefReader(data[offset..end].ToArray());
        var header = reader.ReadHeader();
        var records = reader.ReadRecordList(stopAtEndRecord: false);
        return new MtefStream(header, records, oleHeader);
    }

    public static MtefStream Read(Stream stream)
    {
        using var ms = new MemoryStream();
        stream.CopyTo(ms);
        return Read(ms.ToArray());
    }

    private bool AtEnd => _pos >= _buffer.Length;

    private byte ReadByte()
    {
        if (_pos >= _buffer.Length)
            throw new EndOfStreamException("Unexpected end of MTEF stream.");
        return _buffer.Span[_pos++];
    }

    private ushort ReadUInt16()
    {
        if (_pos + 2 > _buffer.Length)
            throw new EndOfStreamException("Unexpected end of MTEF stream.");
        ushort val = BinaryPrimitives.ReadUInt16LittleEndian(_buffer.Span[_pos..]);
        _pos += 2;
        return val;
    }

    private short ReadInt16()
    {
        if (_pos + 2 > _buffer.Length)
            throw new EndOfStreamException("Unexpected end of MTEF stream.");
        short val = BinaryPrimitives.ReadInt16LittleEndian(_buffer.Span[_pos..]);
        _pos += 2;
        return val;
    }

    private ushort ReadMtUint()
    {
        byte b = ReadByte();
        return b < 0xFF ? b : ReadUInt16();
    }

    private string ReadStringZ()
    {
        int start = _pos;
        var span = _buffer.Span;
        while (_pos < span.Length && span[_pos] != 0)
            _pos++;
        string s = Encoding.Latin1.GetString(span[start.._pos]);
        if (_pos < span.Length && span[_pos] == 0)
            _pos++;
        return s;
    }

    private (short dx, short dy) ReadNudge(byte opts)
    {
        if ((opts & OptNudge) == 0)
            return (0, 0);

        byte bDx = ReadByte();
        byte bDy = ReadByte();
        if (bDx == 0x80 && bDy == 0x80)
            return (ReadInt16(), ReadInt16());

        return ((short)(bDx - 128), (short)(bDy - 128));
    }

    private MtefHeader ReadHeader()
    {
        _version = ReadByte();
        byte platform = ReadByte();
        byte product = ReadByte();
        byte prodVer = ReadByte();
        byte prodSubVer = ReadByte();

        if (_version >= 5)
        {
            string appKey = ReadStringZ();
            byte eqOpts = ReadByte();
            return new MtefHeader(_version, platform, product, prodVer, prodSubVer, appKey, eqOpts);
        }

        return new MtefHeader(_version, platform, product, prodVer, prodSubVer, "", 0);
    }

    private List<MtefRecord> ReadRecordList(bool stopAtEndRecord)
    {
        var list = new List<MtefRecord>();
        while (!AtEnd)
        {
            var rec = ReadNextRecord();
            if (rec is MtefEndRecord)
            {
                if (stopAtEndRecord)
                    break;
                continue;
            }
            list.Add(rec);
        }
        return list;
    }

    private MtefRecord ReadNextRecord()
    {
        byte tagByte = ReadByte();
        byte recType;
        byte opts;

        if (_version >= 5)
        {
            recType = tagByte;
            if (recType >= 100)
            {
                ushort len = ReadMtUint();
                byte[] payload = _pos + len <= _buffer.Length
                    ? _buffer.Span.Slice(_pos, len).ToArray()
                    : _buffer.Span[_pos..].ToArray();
                _pos = Math.Min(_pos + len, _buffer.Length);
                return new MtefRawRecord(recType, payload);
            }

            if (recType == (byte)MtefRecordType.End)
                return new MtefEndRecord();

            opts = HasOptionsByte(recType) ? ReadByte() : (byte)0;
        }
        else
        {
            // MTEF v3 bit-packs (opts:4 | type:4)
            recType = (byte)(tagByte & 0x0F);
            opts = (byte)((tagByte >> 4) & 0x0F);
            if (recType == (byte)MtefRecordType.End)
                return new MtefEndRecord();
        }

        return (MtefRecordType)recType switch
        {
            MtefRecordType.Line => ReadLine(opts),
            MtefRecordType.Char => ReadChar(opts),
            MtefRecordType.Tmpl => ReadTmpl(opts),
            MtefRecordType.Pile => ReadPile(opts),
            MtefRecordType.Matrix => ReadMatrix(opts),
            MtefRecordType.Embell => ReadEmbell(opts),
            MtefRecordType.Ruler => ReadRuler(),
            MtefRecordType.FontStyleDef => _version >= 5
                ? new MtefFontStyleDefRecord(ReadMtUint(), ReadByte())
                : new MtefFontV3Record(ReadByte(), ReadByte(), ReadStringZ()),
            MtefRecordType.Size => ReadSize(),
            MtefRecordType.Full or MtefRecordType.Sub or MtefRecordType.Sub2
                or MtefRecordType.Sym or MtefRecordType.SubSym => new MtefSimpleRecord((MtefRecordType)recType),
            MtefRecordType.Color => new MtefColorRecord(ReadMtUint()),
            MtefRecordType.ColorDef => ReadColorDef(opts),
            MtefRecordType.FontDef => new MtefFontDefRecord(ReadMtUint(), ReadStringZ()),
            MtefRecordType.EqnPrefs => ReadEqnPrefs(opts),
            MtefRecordType.EncodingDef => new MtefEncodingDefRecord(ReadStringZ()),
            _ => new MtefRawRecord(recType, Array.Empty<byte>())
        };
    }

    private static bool HasOptionsByte(byte recType) => (MtefRecordType)recType is
        MtefRecordType.Line or MtefRecordType.Char or MtefRecordType.Tmpl or MtefRecordType.Pile
        or MtefRecordType.Matrix or MtefRecordType.Embell or MtefRecordType.ColorDef or MtefRecordType.EqnPrefs;

    private MtefLineRecord ReadLine(byte opts)
    {
        var (dx, dy) = ReadNudge(opts);
        ushort? lspace = (opts & OptLineLspace) != 0 ? ReadUInt16() : null;
        MtefRulerRecord? ruler = (opts & OptLineRuler) != 0 ? ReadRulerFromRecord() : null;
        var children = (opts & OptLineNull) == 0 ? ReadRecordList(stopAtEndRecord: true) : [];
        return new MtefLineRecord(opts, dx, dy, lspace, ruler, children);
    }

    private MtefCharRecord ReadChar(byte opts)
    {
        var (dx, dy) = ReadNudge(opts);
        int typeface = _version >= 5 ? ReadByte() - 128 : (sbyte)ReadByte();
        ushort? mtCode = (opts & OptCharNoMt) == 0 ? ReadUInt16() : null;
        ushort? fontPos = null;
        if ((opts & OptCharEnc8) != 0)
            fontPos = ReadByte();
        else if ((opts & OptCharEnc16) != 0)
            fontPos = ReadUInt16();

        var embells = new List<MtefEmbellRecord>();
        if ((opts & OptCharEmbell) != 0)
        {
            foreach (var rec in ReadRecordList(stopAtEndRecord: true))
            {
                if (rec is MtefEmbellRecord emb)
                    embells.Add(emb);
            }
        }
        return new MtefCharRecord(opts, dx, dy, typeface, mtCode, fontPos, embells);
    }

    private MtefTmplRecord ReadTmpl(byte opts)
    {
        var (dx, dy) = ReadNudge(opts);
        byte selector = ReadByte();
        ushort variation;
        if (_version >= 5)
        {
            byte b0 = ReadByte();
            variation = (b0 & 0x80) != 0 ? (ushort)((b0 & 0x7F) | (ReadByte() << 8)) : b0;
        }
        else
        {
            variation = ReadByte();
        }
        byte tmplOpts = ReadByte();
        var slots = ReadRecordList(stopAtEndRecord: true);
        return new MtefTmplRecord(opts, dx, dy, selector, variation, tmplOpts, slots);
    }

    private MtefPileRecord ReadPile(byte opts)
    {
        var (dx, dy) = ReadNudge(opts);
        byte halign = ReadByte();
        byte valign = ReadByte();
        MtefRulerRecord? ruler = (opts & OptLineRuler) != 0 ? ReadRulerFromRecord() : null;
        var lines = ReadRecordList(stopAtEndRecord: true);
        return new MtefPileRecord(opts, dx, dy, halign, valign, ruler, lines);
    }

    private MtefMatrixRecord ReadMatrix(byte opts)
    {
        var (dx, dy) = ReadNudge(opts);
        byte valign = ReadByte();
        byte hjust = ReadByte();
        byte vjust = ReadByte();
        byte rows = ReadByte();
        byte cols = ReadByte();

        int rowPartBytes = _version >= 5 ? (rows + 4) / 4 : (rows + 2) / 2;
        int colPartBytes = _version >= 5 ? (cols + 4) / 4 : (cols + 2) / 2;

        byte[] rowParts = new byte[rowPartBytes];
        for (int i = 0; i < rowPartBytes; i++) rowParts[i] = ReadByte();

        byte[] colParts = new byte[colPartBytes];
        for (int i = 0; i < colPartBytes; i++) colParts[i] = ReadByte();

        var cells = ReadRecordList(stopAtEndRecord: true);
        return new MtefMatrixRecord(opts, dx, dy, valign, hjust, vjust, rows, cols, rowParts, colParts, cells);
    }

    private MtefEmbellRecord ReadEmbell(byte opts)
    {
        var (dx, dy) = ReadNudge(opts);
        byte code = ReadByte();
        return new MtefEmbellRecord(opts, dx, dy, code);
    }

    private MtefRulerRecord ReadRulerFromRecord()
    {
        // When embedded as optional RULER in LINE/PILE, MTEF includes the RULER tag byte in v5
        if (_version >= 5 && !AtEnd && _buffer.Span[_pos] == (byte)MtefRecordType.Ruler)
            _pos++;
        return ReadRuler();
    }

    private MtefRulerRecord ReadRuler()
    {
        byte nStops = ReadByte();
        var stops = new List<MtefRulerStop>(nStops);
        for (int i = 0; i < nStops; i++)
            stops.Add(new MtefRulerStop(ReadByte(), ReadUInt16()));
        return new MtefRulerRecord(stops);
    }

    private MtefSizeRecord ReadSize()
    {
        byte sel = ReadByte();
        if (sel == 101)
            return new MtefSizeRecord(sel, null, ReadUInt16());
        if (sel == 100)
            return new MtefSizeRecord(sel, ReadByte(), ReadUInt16());
        return new MtefSizeRecord(sel);
    }

    private MtefColorDefRecord ReadColorDef(byte opts)
    {
        int count = (opts & 0x01) != 0 ? 4 : 3;
        var comps = new ushort[count];
        for (int i = 0; i < count; i++)
            comps[i] = ReadUInt16();
        string? name = (opts & 0x04) != 0 ? ReadStringZ() : null;
        return new MtefColorDefRecord(opts, comps, name);
    }

    private MtefRawRecord ReadEqnPrefs(byte opts)
    {
        int start = _pos;
        // Skip nibble-packed sizes, spaces, and styles safely if present at end of header
        byte sizeCount = ReadByte();
        SkipNibbles(sizeCount);
        byte spaceCount = ReadByte();
        SkipNibbles(spaceCount);
        byte styleCount = ReadByte();
        for (int i = 0; i < styleCount && !AtEnd; i++)
        {
            byte fontIdx = ReadByte();
            if (fontIdx != 0 && !AtEnd)
                _pos++; // style byte
        }
        return new MtefRawRecord((byte)MtefRecordType.EqnPrefs, _buffer.Span[start.._pos].ToArray());
    }

    private void SkipNibbles(int count)
    {
        // Nibble stream ends on 0xF or after count values
        int read = 0;
        while (read < count && !AtEnd)
        {
            byte b = ReadByte();
            byte hi = (byte)(b >> 4);
            byte lo = (byte)(b & 0x0F);
            if (hi == 0x0F) read++;
            if (lo == 0x0F) read++;
        }
    }
}
