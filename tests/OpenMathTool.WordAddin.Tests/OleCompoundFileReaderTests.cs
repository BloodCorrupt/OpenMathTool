using System.Buffers.Binary;
using System.Text;
using Xunit;

namespace OpenMathTool.WordAddin.Tests;

public sealed class OleCompoundFileReaderTests
{
    [Fact]
    public void TryExtractStream_ReturnsNull_OnInvalidOrEmptyData()
    {
        Assert.Null(OleCompoundFileReader.TryExtractStream([], "Equation Native"));
        Assert.Null(OleCompoundFileReader.TryExtractStream(new byte[512], "Equation Native"));
    }

    [Fact]
    public void TryExtractStream_ExtractsMiniStream_EquationNative()
    {
        byte[] payload = [0x1C, 0x00, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00, 0x05, 0x01, 0x02, 0x03];
        byte[] cfb = BuildMinimalCfb("Equation Native", payload);

        byte[]? extracted = OleCompoundFileReader.TryExtractStream(cfb, "Equation Native");

        Assert.NotNull(extracted);
        Assert.Equal(payload, extracted);
    }

    [Fact]
    public void TryExtractStream_IsCaseInsensitive()
    {
        byte[] payload = [1, 2, 3, 4, 5];
        byte[] cfb = BuildMinimalCfb("Equation Native", payload);

        byte[]? extracted = OleCompoundFileReader.TryExtractStream(cfb, "equation native");

        Assert.NotNull(extracted);
        Assert.Equal(payload, extracted);
    }

    [Fact]
    public void TryExtractStream_ReturnsNull_WhenStreamMissing()
    {
        byte[] cfb = BuildMinimalCfb("Equation Native", [1, 2, 3]);
        Assert.Null(OleCompoundFileReader.TryExtractStream(cfb, "NonExistent"));
    }

    /// <summary>
    /// Builds a valid minimal OLE2 CFBF v3 file (512-byte sectors) with one stream stored in the MiniStream.
    /// Layout:
    ///   Header (512B)
    ///   Sector 0: FAT
    ///   Sector 1: Directory (Root Entry + Stream Entry)
    ///   Sector 2: MiniFAT
    ///   Sector 3: MiniStream data (holding the stream payload)
    /// </summary>
    internal static byte[] BuildMinimalCfb(string streamName, byte[] payload)
    {
        const int sectorSize = 512;
        const uint endOfChain = 0xFFFFFFFE;
        const uint freeSect = 0xFFFFFFFF;
        const uint fatSect = 0xFFFFFFFD;

        byte[] buf = new byte[sectorSize * 5]; // Header + 4 sectors

        // Header signature
        byte[] sig = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
        sig.CopyTo(buf, 0);
        BinaryPrimitives.WriteUInt16LittleEndian(buf.AsSpan(0x18, 2), 0x003E); // MinorVersion
        BinaryPrimitives.WriteUInt16LittleEndian(buf.AsSpan(0x1A, 2), 0x0003); // MajorVersion 3
        BinaryPrimitives.WriteUInt16LittleEndian(buf.AsSpan(0x1C, 2), 0xFFFE); // ByteOrder
        BinaryPrimitives.WriteUInt16LittleEndian(buf.AsSpan(0x1E, 2), 9);      // SectorShift (512)
        BinaryPrimitives.WriteUInt16LittleEndian(buf.AsSpan(0x20, 2), 6);      // MiniSectorShift (64)
        BinaryPrimitives.WriteUInt32LittleEndian(buf.AsSpan(0x2C, 4), 1);      // NumFatSectors
        BinaryPrimitives.WriteUInt32LittleEndian(buf.AsSpan(0x30, 4), 1);      // FirstDirSector
        BinaryPrimitives.WriteUInt32LittleEndian(buf.AsSpan(0x38, 4), 4096);   // MiniStreamCutoff
        BinaryPrimitives.WriteUInt32LittleEndian(buf.AsSpan(0x3C, 4), 2);      // FirstMiniFatSector
        BinaryPrimitives.WriteUInt32LittleEndian(buf.AsSpan(0x40, 4), 1);      // NumMiniFatSectors
        BinaryPrimitives.WriteUInt32LittleEndian(buf.AsSpan(0x44, 4), endOfChain); // FirstDifatSector
        BinaryPrimitives.WriteUInt32LittleEndian(buf.AsSpan(0x4C, 4), 0);      // DIFAT[0] = sector 0
        for (int i = 1; i < 109; i++)
            BinaryPrimitives.WriteUInt32LittleEndian(buf.AsSpan(0x4C + i * 4, 4), freeSect);

        // Sector 0: FAT
        int s0 = sectorSize * 1;
        BinaryPrimitives.WriteUInt32LittleEndian(buf.AsSpan(s0 + 0, 4), fatSect);    // 0 = FAT
        BinaryPrimitives.WriteUInt32LittleEndian(buf.AsSpan(s0 + 4, 4), endOfChain); // 1 = Directory
        BinaryPrimitives.WriteUInt32LittleEndian(buf.AsSpan(s0 + 8, 4), endOfChain); // 2 = MiniFAT
        BinaryPrimitives.WriteUInt32LittleEndian(buf.AsSpan(s0 + 12, 4), endOfChain);// 3 = MiniStream
        for (int i = 16; i < sectorSize; i += 4)
            BinaryPrimitives.WriteUInt32LittleEndian(buf.AsSpan(s0 + i, 4), freeSect);

        // Sector 1: Directory
        int s1 = sectorSize * 2;
        WriteDirEntry(buf.AsSpan(s1, 128), "Root Entry", 5, 3, (uint)payload.Length);
        WriteDirEntry(buf.AsSpan(s1 + 128, 128), streamName, 2, 0, (uint)payload.Length);

        // Sector 2: MiniFAT (single mini-sector chain for payload <= 64B, or chained)
        int s2 = sectorSize * 3;
        int miniSectors = Math.Max(1, (payload.Length + 63) / 64);
        for (int i = 0; i < miniSectors; i++)
        {
            uint next = (i + 1 < miniSectors) ? (uint)(i + 1) : endOfChain;
            BinaryPrimitives.WriteUInt32LittleEndian(buf.AsSpan(s2 + i * 4, 4), next);
        }
        for (int i = miniSectors * 4; i < sectorSize; i += 4)
            BinaryPrimitives.WriteUInt32LittleEndian(buf.AsSpan(s2 + i, 4), freeSect);

        // Sector 3: MiniStream data
        int s3 = sectorSize * 4;
        payload.CopyTo(buf, s3);

        return buf;
    }

    private static void WriteDirEntry(Span<byte> entry, string name, byte objType, uint startSector, uint size)
    {
        byte[] nameBytes = Encoding.Unicode.GetBytes(name + "\0");
        nameBytes.CopyTo(entry);
        BinaryPrimitives.WriteUInt16LittleEndian(entry.Slice(0x40, 2), (ushort)nameBytes.Length);
        entry[0x42] = objType;
        BinaryPrimitives.WriteUInt32LittleEndian(entry.Slice(0x74, 4), startSector);
        BinaryPrimitives.WriteUInt32LittleEndian(entry.Slice(0x78, 4), size);
    }
}
