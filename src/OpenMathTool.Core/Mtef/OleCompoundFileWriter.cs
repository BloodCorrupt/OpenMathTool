using System.Buffers.Binary;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Runtime.Versioning;
using System.Text;

namespace OpenMathTool.Core.Mtef;

/// <summary>
/// Creates a real Windows OLE2 Compound File (.bin) for MathType (ProgID: Equation.DSMT4)
/// containing the "Equation Native" stream (28-byte EQNOLEFILEHDR + MTEF payload).
/// </summary>
public static class OleCompoundFileWriter
{
    public static readonly Guid MathTypeClsid = new("0002CE03-0000-0000-C000-000000000046");

    private const uint StgmCreate = 0x00001000;
    private const uint StgmReadWrite = 0x00000002;
    private const uint StgmShareExclusive = 0x00000010;

    public static byte[] CreateMathTypeOleBytes(byte[] equationNativeBytes)
    {
        if (!OperatingSystem.IsWindows())
            throw new PlatformNotSupportedException("OLE2 compound file creation requires Windows.");

        var tempPath = Path.Combine(Path.GetTempPath(), $"omt_ole_{Guid.NewGuid():N}.bin");
        try
        {
            var clsid = MathTypeClsid;
            int hr = StgCreateDocfile(tempPath, StgmCreate | StgmReadWrite | StgmShareExclusive, 0, out var stg);
            Marshal.ThrowExceptionForHR(hr);

            try
            {
                Marshal.ThrowExceptionForHR(WriteClassStg(stg, ref clsid));

                // Write \u0001CompObj directly (WriteFmtUserTypeStg in a 64-bit process misses 32-bit HKCR\CLSID\{0002CE03-...}\ProgID)
                WriteStreamBytes(stg, "\u0001CompObj", BuildCompObjBytes(clsid, "MathType 7.0 Equation", "MathType EF", "Equation.DSMT4"));

                // Write \u0001Ole stream (20 bytes, flags = 0x08 matching MathType 7.0)
                WriteStreamBytes(stg, "\u0001Ole", [
                    0x01, 0x00, 0x00, 0x02,
                    0x08, 0x00, 0x00, 0x00,
                    0x00, 0x00, 0x00, 0x00,
                    0x00, 0x00, 0x00, 0x00,
                    0x00, 0x00, 0x00, 0x00
                ]);

                // Write \u0003ObjInfo stream (6 bytes matching MathType 7.0)
                WriteStreamBytes(stg, "\u0003ObjInfo", [0x00, 0x00, 0x03, 0x00, 0x01, 0x00]);

                // Write Equation Native stream
                WriteStreamBytes(stg, "Equation Native", equationNativeBytes);

                stg.Commit(0);
            }
            finally
            {
                Marshal.ReleaseComObject(stg);
            }

            return File.ReadAllBytes(tempPath);
        }
        finally
        {
            try
            {
                if (File.Exists(tempPath))
                    File.Delete(tempPath);
            }
            catch { }
        }
    }

    [SupportedOSPlatform("windows")]
    private static void WriteStreamBytes(IStorage stg, string name, byte[] data)
    {
        Marshal.ThrowExceptionForHR(stg.CreateStream(name, StgmCreate | StgmReadWrite | StgmShareExclusive, 0, 0, out var stream));
        try
        {
            stream.Write(data, data.Length, IntPtr.Zero);
            stream.Commit(0);
        }
        finally
        {
            Marshal.ReleaseComObject(stream);
        }
    }

    private static byte[] BuildCompObjBytes(Guid clsid, string userType, string clipboardFormat, string progId)
    {
        using var ms = new MemoryStream();

        void WriteUInt32(uint val)
        {
            Span<byte> u32 = stackalloc byte[4];
            BinaryPrimitives.WriteUInt32LittleEndian(u32, val);
            ms.Write(u32);
        }

        void WriteAnsiZ(string s)
        {
            byte[] bytes = Encoding.ASCII.GetBytes(s + "\0");
            WriteUInt32((uint)bytes.Length);
            ms.Write(bytes);
        }

        // CompObjHeader (28 bytes)
        WriteUInt32(0xFFFE0001);
        WriteUInt32(0x00000A03);
        WriteUInt32(0xFFFFFFFF);
        ms.Write(clsid.ToByteArray());

        // ANSI UserType, ClipboardFormat, ProgId
        WriteAnsiZ(userType);
        WriteAnsiZ(clipboardFormat);
        WriteAnsiZ(progId);

        // Unicode marker + empty Unicode overrides (0 = use ANSI)
        WriteUInt32(0x71B239F4);
        WriteUInt32(0);
        WriteUInt32(0);
        WriteUInt32(0);

        return ms.ToArray();
    }

    [DllImport("ole32.dll", CharSet = CharSet.Unicode)]
    private static extern int StgCreateDocfile(string pwcsName, uint grfMode, uint reserved, out IStorage ppstgOpen);

    [DllImport("ole32.dll")]
    private static extern int WriteClassStg(IStorage pStg, ref Guid rclsid);

    [ComImport]
    [Guid("0000000b-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IStorage
    {
        int CreateStream([MarshalAs(UnmanagedType.LPWStr)] string pwcsName, uint grfMode, uint reserved1, uint reserved2, out IStream ppstm);
        int OpenStream([MarshalAs(UnmanagedType.LPWStr)] string pwcsName, IntPtr reserved1, uint grfMode, uint reserved2, out IStream ppstm);
        int CreateStorage([MarshalAs(UnmanagedType.LPWStr)] string pwcsName, uint grfMode, uint reserved1, uint reserved2, out IStorage ppstg);
        int OpenStorage([MarshalAs(UnmanagedType.LPWStr)] string pwcsName, IStorage pstgPriority, uint grfMode, IntPtr snbExclude, uint reserved, out IStorage ppstg);
        int CopyTo(uint ciidExclude, IntPtr rgiidExclude, IntPtr snbExclude, IStorage pstgDest);
        int MoveElementTo([MarshalAs(UnmanagedType.LPWStr)] string pwcsName, IStorage pstgDest, [MarshalAs(UnmanagedType.LPWStr)] string pwcsNewName, uint grfFlags);
        int Commit(uint grfCommitFlags);
        int Revert();
        int EnumElements(uint reserved1, IntPtr reserved2, uint reserved3, out IntPtr ppenum);
        int DestroyElement([MarshalAs(UnmanagedType.LPWStr)] string pwcsName);
        int RenameElement([MarshalAs(UnmanagedType.LPWStr)] string pwcsOldName, [MarshalAs(UnmanagedType.LPWStr)] string pwcsNewName);
        int SetElementTimes([MarshalAs(UnmanagedType.LPWStr)] string pwcsName, IntPtr pctime, IntPtr patime, IntPtr pmtime);
        int SetClass(ref Guid clsid);
        int SetStateBits(uint grfStateBits, uint grfMask);
        int Stat(out STATSTG pstatstg, uint grfStatFlag);
    }
}
