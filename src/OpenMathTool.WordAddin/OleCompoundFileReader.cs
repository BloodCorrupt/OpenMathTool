using System.Buffers.Binary;
using System.Text;

namespace OpenMathTool.WordAddin;

/// <summary>
/// Lightweight pure-C# reader for Microsoft Compound Binary File Format (OLE2 / CFBF)
/// to extract named streams such as "Equation Native" from embedded Word oleObject*.bin files.
/// </summary>
public static class OleCompoundFileReader
{
    private static readonly byte[] CfbSignature = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
    private const uint EndOfChain = 0xFFFFFFFE;
    private const uint FreeSect = 0xFFFFFFFF;

    /// <summary>
    /// Extracts a named stream (case-insensitive) from a CFBF byte array, or returns null if not found.
    /// </summary>
    public static byte[]? TryExtractStream(ReadOnlySpan<byte> data, string streamName)
    {
        if (data.Length < 512 || !data[..8].SequenceEqual(CfbSignature))
            return null;

        ushort sectorShift = BinaryPrimitives.ReadUInt16LittleEndian(data.Slice(0x1E, 2));
        ushort miniSectorShift = BinaryPrimitives.ReadUInt16LittleEndian(data.Slice(0x20, 2));
        int sectorSize = 1 << sectorShift;
        int miniSectorSize = 1 << miniSectorShift;

        if (sectorSize < 512 || sectorSize > 65536 || miniSectorSize < 16 || miniSectorSize > sectorSize)
            return null;

        uint firstDirSector = BinaryPrimitives.ReadUInt32LittleEndian(data.Slice(0x30, 4));
        uint miniStreamCutoff = BinaryPrimitives.ReadUInt32LittleEndian(data.Slice(0x38, 4));
        uint firstMiniFatSector = BinaryPrimitives.ReadUInt32LittleEndian(data.Slice(0x3C, 4));
        uint firstDifatSector = BinaryPrimitives.ReadUInt32LittleEndian(data.Slice(0x44, 4));

        // 1. Collect FAT sector indices from header DIFAT (109 entries) + DIFAT chain
        var fatSectors = new List<uint>();
        for (int i = 0; i < 109; i++)
        {
            uint sect = BinaryPrimitives.ReadUInt32LittleEndian(data.Slice(0x4C + i * 4, 4));
            if (sect == FreeSect || sect == EndOfChain)
                break;
            fatSectors.Add(sect);
        }

        uint difatSect = firstDifatSector;
        int difatGuard = 0;
        while (difatSect < EndOfChain && difatGuard++ < 1024)
        {
            int offset = SectorOffset(difatSect, sectorSize);
            if (offset < 0 || offset + sectorSize > data.Length)
                break;

            int entriesPerSector = (sectorSize / 4) - 1;
            for (int i = 0; i < entriesPerSector; i++)
            {
                uint sect = BinaryPrimitives.ReadUInt32LittleEndian(data.Slice(offset + i * 4, 4));
                if (sect != FreeSect && sect != EndOfChain)
                    fatSectors.Add(sect);
            }

            difatSect = BinaryPrimitives.ReadUInt32LittleEndian(data.Slice(offset + entriesPerSector * 4, 4));
        }

        // 2. Build FAT table
        var fat = new List<uint>(fatSectors.Count * (sectorSize / 4));
        foreach (uint fatSect in fatSectors)
        {
            int offset = SectorOffset(fatSect, sectorSize);
            if (offset < 0 || offset + sectorSize > data.Length)
                break;
            for (int i = 0; i < sectorSize; i += 4)
            {
                fat.Add(BinaryPrimitives.ReadUInt32LittleEndian(data.Slice(offset + i, 4)));
            }
        }

        // 3. Read Directory stream
        byte[] dirBytes = ReadFatStream(data, fat, firstDirSector, sectorSize, long.MaxValue);
        if (dirBytes.Length < 128)
            return null;

        byte[]? miniStream = null;
        List<uint>? miniFat = null;

        // First pass: locate Root Entry (index 0) and target stream
        uint targetStartSector = 0;
        long targetSize = -1;

        int entryCount = dirBytes.Length / 128;
        for (int i = 0; i < entryCount; i++)
        {
            var entry = dirBytes.AsSpan(i * 128, 128);
            byte objType = entry[0x42];
            ushort nameLen = BinaryPrimitives.ReadUInt16LittleEndian(entry.Slice(0x40, 2));
            if (nameLen < 2 || nameLen > 64)
                continue;

            string name = Encoding.Unicode.GetString(entry.Slice(0, nameLen - 2));
            uint startSector = BinaryPrimitives.ReadUInt32LittleEndian(entry.Slice(0x74, 4));
            long streamSize = sectorSize == 512
                ? BinaryPrimitives.ReadUInt32LittleEndian(entry.Slice(0x78, 4))
                : (long)BinaryPrimitives.ReadUInt64LittleEndian(entry.Slice(0x78, 8));

            if (objType == 5) // Root Storage
            {
                if (startSector < EndOfChain && streamSize > 0)
                    miniStream = ReadFatStream(data, fat, startSector, sectorSize, streamSize);
            }
            else if (objType == 2 && string.Equals(name, streamName, StringComparison.OrdinalIgnoreCase))
            {
                targetStartSector = startSector;
                targetSize = streamSize;
                break;
            }
        }

        if (targetSize < 0)
            return null;

        if (targetSize == 0)
            return [];

        if (targetSize < miniStreamCutoff)
        {
            if (miniStream is null || firstMiniFatSector >= EndOfChain)
                return null;

            byte[] miniFatBytes = ReadFatStream(data, fat, firstMiniFatSector, sectorSize, long.MaxValue);
            miniFat = new List<uint>(miniFatBytes.Length / 4);
            for (int i = 0; i + 4 <= miniFatBytes.Length; i += 4)
            {
                miniFat.Add(BinaryPrimitives.ReadUInt32LittleEndian(miniFatBytes.AsSpan(i, 4)));
            }

            return ReadMiniStream(miniStream, miniFat, targetStartSector, miniSectorSize, targetSize);
        }

        return ReadFatStream(data, fat, targetStartSector, sectorSize, targetSize);
    }

    private static int SectorOffset(uint sector, int sectorSize)
    {
        long off = ((long)sector + 1) * sectorSize;
        return off > int.MaxValue ? -1 : (int)off;
    }

    private static byte[] ReadFatStream(ReadOnlySpan<byte> data, List<uint> fat, uint startSector, int sectorSize, long maxBytes)
    {
        using var ms = new MemoryStream();
        uint sect = startSector;
        var visited = new HashSet<uint>();
        long remaining = maxBytes;

        while (sect < EndOfChain && remaining > 0 && visited.Add(sect))
        {
            int offset = SectorOffset(sect, sectorSize);
            if (offset < 0 || offset + sectorSize > data.Length)
                break;

            int toCopy = (int)Math.Min(sectorSize, remaining);
            ms.Write(data.Slice(offset, toCopy));
            remaining -= toCopy;

            if ((int)sect >= fat.Count)
                break;
            sect = fat[(int)sect];
        }

        return ms.ToArray();
    }

    private static byte[] ReadMiniStream(byte[] miniStream, List<uint> miniFat, uint startSector, int miniSectorSize, long size)
    {
        using var ms = new MemoryStream((int)size);
        uint sect = startSector;
        var visited = new HashSet<uint>();
        long remaining = size;

        while (sect < EndOfChain && remaining > 0 && visited.Add(sect))
        {
            long offset = (long)sect * miniSectorSize;
            if (offset < 0 || offset >= miniStream.Length)
                break;

            int toCopy = (int)Math.Min(miniSectorSize, Math.Min(remaining, miniStream.Length - offset));
            ms.Write(miniStream, (int)offset, toCopy);
            remaining -= toCopy;

            if ((int)sect >= miniFat.Count)
                break;
            sect = miniFat[(int)sect];
        }

        return ms.ToArray();
    }
}
