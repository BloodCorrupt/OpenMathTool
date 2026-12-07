using System.Buffers.Binary;
using System.Text;

namespace OpenMathTool.Core.Mtef;

/// <summary>
/// Lightweight pure-C# reader for OLE2 Compound Binary Files (<c>.bin</c> embeddings)
/// to extract named streams such as <c>"Equation Native"</c>.
/// </summary>
public static class OleCompoundFileReader
{
    private static readonly byte[] OleMagic = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
    private const uint EndOfChain = 0xFFFFFFFE;
    private const uint FreeSect = 0xFFFFFFFF;

    public static bool IsOleCompoundFile(ReadOnlySpan<byte> data)
        => data.Length >= 512 && data[..8].SequenceEqual(OleMagic);

    public static byte[]? TryExtractStream(ReadOnlySpan<byte> oleData, params string[] streamNames)
    {
        if (!IsOleCompoundFile(oleData))
            return null;

        ushort sectorShift = BinaryPrimitives.ReadUInt16LittleEndian(oleData[30..32]);
        ushort miniSectorShift = BinaryPrimitives.ReadUInt16LittleEndian(oleData[32..34]);
        int sectorSize = 1 << sectorShift;
        int miniSectorSize = 1 << miniSectorShift;

        uint firstDirSector = BinaryPrimitives.ReadUInt32LittleEndian(oleData[48..52]);
        uint miniCutoff = BinaryPrimitives.ReadUInt32LittleEndian(oleData[56..60]);
        uint firstMiniFatSector = BinaryPrimitives.ReadUInt32LittleEndian(oleData[60..64]);

        var fat = BuildFat(oleData, sectorSize);
        var dirBytes = ReadChain(oleData, fat, firstDirSector, sectorSize);

        uint rootMiniStart = EndOfChain;
        uint rootMiniSize = 0;

        for (int off = 0; off + 128 <= dirBytes.Length; off += 128)
        {
            var entry = dirBytes.AsSpan(off, 128);
            byte type = entry[66];
            if (type == 0) continue;

            ushort nameBytes = BinaryPrimitives.ReadUInt16LittleEndian(entry[64..66]);
            int charBytes = Math.Clamp(nameBytes - 2, 0, 62);
            string name = Encoding.Unicode.GetString(entry[..charBytes]);
            uint startSect = BinaryPrimitives.ReadUInt32LittleEndian(entry[116..120]);
            uint size = BinaryPrimitives.ReadUInt32LittleEndian(entry[120..124]);

            if (type == 5) // Root Entry
            {
                rootMiniStart = startSect;
                rootMiniSize = size;
            }
            else if (type == 2 && streamNames.Any(n => string.Equals(n, name, StringComparison.OrdinalIgnoreCase)))
            {
                if (size < miniCutoff && rootMiniStart != EndOfChain && firstMiniFatSector != EndOfChain)
                {
                    var miniFat = BuildMiniFat(oleData, fat, firstMiniFatSector, sectorSize);
                    var miniStream = ReadChain(oleData, fat, rootMiniStart, sectorSize);
                    if (rootMiniSize < miniStream.Length)
                        miniStream = miniStream[..(int)rootMiniSize];
                    var data = ReadMiniChain(miniStream, miniFat, startSect, miniSectorSize);
                    return data.Length > size ? data[..(int)size] : data;
                }
                else
                {
                    var data = ReadChain(oleData, fat, startSect, sectorSize);
                    return data.Length > size ? data[..(int)size] : data;
                }
            }
        }

        return null;
    }

    public static byte[]? TryExtractEquationNative(ReadOnlySpan<byte> oleData)
        => TryExtractStream(oleData, "Equation Native", "EquationNative", "Equation");

    private static List<uint> BuildFat(ReadOnlySpan<byte> data, int sectorSize)
    {
        var fat = new List<uint>();
        for (int i = 0; i < 109; i++)
        {
            uint sect = BinaryPrimitives.ReadUInt32LittleEndian(data[(76 + i * 4)..]);
            if (sect == FreeSect) break;
            int offset = (int)((sect + 1) * sectorSize);
            if (offset + sectorSize > data.Length) break;
            for (int j = 0; j < sectorSize; j += 4)
                fat.Add(BinaryPrimitives.ReadUInt32LittleEndian(data[(offset + j)..]));
        }
        return fat;
    }

    private static List<uint> BuildMiniFat(ReadOnlySpan<byte> data, List<uint> fat, uint startSect, int sectorSize)
    {
        var bytes = ReadChain(data, fat, startSect, sectorSize);
        var miniFat = new List<uint>(bytes.Length / 4);
        for (int i = 0; i + 4 <= bytes.Length; i += 4)
            miniFat.Add(BinaryPrimitives.ReadUInt32LittleEndian(bytes.AsSpan(i, 4)));
        return miniFat;
    }

    private static byte[] ReadChain(ReadOnlySpan<byte> data, List<uint> fat, uint startSect, int sectorSize)
    {
        using var ms = new MemoryStream();
        uint sect = startSect;
        int guard = 0;
        while (sect != EndOfChain && sect != FreeSect && guard++ < 65536)
        {
            int offset = (int)((sect + 1) * sectorSize);
            if (offset + sectorSize > data.Length) break;
            ms.Write(data.Slice(offset, sectorSize));
            sect = sect < fat.Count ? fat[(int)sect] : EndOfChain;
        }
        return ms.ToArray();
    }

    private static byte[] ReadMiniChain(byte[] miniStream, List<uint> miniFat, uint startSect, int miniSectorSize)
    {
        using var ms = new MemoryStream();
        uint sect = startSect;
        int guard = 0;
        while (sect != EndOfChain && sect != FreeSect && guard++ < 65536)
        {
            int offset = (int)(sect * miniSectorSize);
            if (offset + miniSectorSize > miniStream.Length) break;
            ms.Write(miniStream, offset, miniSectorSize);
            sect = sect < miniFat.Count ? miniFat[(int)sect] : EndOfChain;
        }
        return ms.ToArray();
    }
}
