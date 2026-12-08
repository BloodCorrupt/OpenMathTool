using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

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
                Marshal.ThrowExceptionForHR(WriteFmtUserTypeStg(stg, 0, "MathType 7.0 Equation"));

                // Write standard \x01Ole stream (20 bytes)
                Marshal.ThrowExceptionForHR(stg.CreateStream("\x01Ole", StgmCreate | StgmReadWrite | StgmShareExclusive, 0, 0, out var oleStream));
                try
                {
                    byte[] oleHeader = [
                        0x01, 0x00, 0x00, 0x02,
                        0x00, 0x00, 0x00, 0x00,
                        0x00, 0x00, 0x00, 0x00,
                        0x00, 0x00, 0x00, 0x00,
                        0x00, 0x00, 0x00, 0x00
                    ];
                    oleStream.Write(oleHeader, oleHeader.Length, IntPtr.Zero);
                    oleStream.Commit(0);
                }
                finally
                {
                    Marshal.ReleaseComObject(oleStream);
                }

                Marshal.ThrowExceptionForHR(stg.CreateStream("Equation Native", StgmCreate | StgmReadWrite | StgmShareExclusive, 0, 0, out var stream));
                try
                {
                    stream.Write(equationNativeBytes, equationNativeBytes.Length, IntPtr.Zero);
                    stream.Commit(0);
                }
                finally
                {
                    Marshal.ReleaseComObject(stream);
                }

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

    [DllImport("ole32.dll", CharSet = CharSet.Unicode)]
    private static extern int StgCreateDocfile(string pwcsName, uint grfMode, uint reserved, out IStorage ppstgOpen);

    [DllImport("ole32.dll")]
    private static extern int WriteClassStg(IStorage pStg, ref Guid rclsid);

    [DllImport("ole32.dll", CharSet = CharSet.Unicode)]
    private static extern int WriteFmtUserTypeStg(IStorage pStg, ushort cf, string lpszUserType);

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
