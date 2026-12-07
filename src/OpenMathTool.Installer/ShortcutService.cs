using System.IO;
using System.Runtime.InteropServices;
using System.Text;

namespace OpenMathTool.Installer;

public interface IShortcutService
{
    void CreateShortcut(string shortcutPath, string targetPath, string workingDirectory, string description, string? iconPath = null);
    void DeleteShortcut(string shortcutPath);
}

/// <summary>
/// Creates and removes Windows .lnk shortcuts using pure C# COM interop (IShellLinkW + IPersistFile).
/// No WScript.Shell or PowerShell is used.
/// </summary>
public sealed class ShellLinkShortcutService : IShortcutService
{
    private static readonly Guid ClsidShellLink = new("00021401-0000-0000-C000-000000000046");

    public void CreateShortcut(
        string shortcutPath,
        string targetPath,
        string workingDirectory,
        string description,
        string? iconPath = null)
    {
        var directory = Path.GetDirectoryName(shortcutPath);
        if (!string.IsNullOrEmpty(directory))
        {
            Directory.CreateDirectory(directory);
        }

        var shellLinkType = Type.GetTypeFromCLSID(ClsidShellLink, throwOnError: true)!;
        var instance = Activator.CreateInstance(shellLinkType)
            ?? throw new InvalidOperationException("Failed to instantiate ShellLink COM object.");

        try
        {
            var link = (IShellLinkW)instance;
            link.SetPath(targetPath);
            link.SetWorkingDirectory(workingDirectory);
            link.SetDescription(description);
            link.SetIconLocation(iconPath ?? targetPath, 0);

            var persistFile = (IPersistFile)instance;
            persistFile.Save(shortcutPath, true);
        }
        finally
        {
            if (Marshal.IsComObject(instance))
            {
                Marshal.ReleaseComObject(instance);
            }
        }
    }

    public void DeleteShortcut(string shortcutPath)
    {
        if (File.Exists(shortcutPath))
        {
            File.Delete(shortcutPath);
        }
    }

    [ComImport]
    [Guid("000214F9-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IShellLinkW
    {
        void GetPath([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder pszFile, int cch, IntPtr pfd, uint fFlags);
        void GetIDList(out IntPtr ppidl);
        void SetIDList(IntPtr pidl);
        void GetDescription([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder pszName, int cch);
        void SetDescription([MarshalAs(UnmanagedType.LPWStr)] string pszName);
        void GetWorkingDirectory([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder pszDir, int cch);
        void SetWorkingDirectory([MarshalAs(UnmanagedType.LPWStr)] string pszDir);
        void GetArguments([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder pszArgs, int cch);
        void SetArguments([MarshalAs(UnmanagedType.LPWStr)] string pszArgs);
        void GetHotkey(out short pwHotkey);
        void SetHotkey(short wHotkey);
        void GetShowCmd(out int piShowCmd);
        void SetShowCmd(int iShowCmd);
        void GetIconLocation([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder pszIconPath, int cch, out int piIcon);
        void SetIconLocation([MarshalAs(UnmanagedType.LPWStr)] string pszIconPath, int iIcon);
        void SetRelativePath([MarshalAs(UnmanagedType.LPWStr)] string pszPathRel, uint dwReserved);
        void Resolve(IntPtr hwnd, uint fFlags);
        void SetPath([MarshalAs(UnmanagedType.LPWStr)] string pszFile);
    }

    [ComImport]
    [Guid("0000010b-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IPersistFile
    {
        void GetClassID(out Guid pClassID);
        [PreserveSig]
        int IsDirty();
        void Load([MarshalAs(UnmanagedType.LPWStr)] string pszFileName, uint dwMode);
        void Save([MarshalAs(UnmanagedType.LPWStr)] string pszFileName, [MarshalAs(UnmanagedType.Bool)] bool fRemember);
        void SaveCompleted([MarshalAs(UnmanagedType.LPWStr)] string pszFileName);
        void GetCurFile([MarshalAs(UnmanagedType.LPWStr)] out string ppszFileName);
    }
}

public sealed class DryRunShortcutService : IShortcutService
{
    private readonly List<string> _operations = [];

    public IReadOnlyList<string> Operations => _operations;

    public void CreateShortcut(string shortcutPath, string targetPath, string workingDirectory, string description, string? iconPath = null)
    {
        _operations.Add($"CREATE SHORTCUT \"{shortcutPath}\" -> \"{targetPath}\"");
    }

    public void DeleteShortcut(string shortcutPath)
    {
        _operations.Add($"DELETE SHORTCUT \"{shortcutPath}\"");
    }
}
