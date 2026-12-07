using Microsoft.Win32;

namespace OpenMathTool.Installer;

public interface IRegistryService
{
    void SetStringValue(string subKeyPath, string? valueName, string value, RegistryView view = RegistryView.Default);
    void SetDwordValue(string subKeyPath, string valueName, int value, RegistryView view = RegistryView.Default);
    string? GetStringValue(string subKeyPath, string? valueName, RegistryView view = RegistryView.Default);
    bool SubKeyExists(string subKeyPath, RegistryView view = RegistryView.Default);
    void DeleteSubKeyTree(string subKeyPath, RegistryView view = RegistryView.Default);
}

/// <summary>
/// Pure C# Windows Registry service operating under HKCU (no regasm or PowerShell).
/// Supports RegistryView.Registry32 / Registry64 for dual 32-bit/64-bit COM registration
/// and an optional subkey prefix for isolated integration testing.
/// </summary>
public sealed class WindowsRegistryService : IRegistryService
{
    private readonly string _keyPrefix;

    public WindowsRegistryService(string keyPrefix = "")
    {
        _keyPrefix = keyPrefix.Trim('\\');
    }

    private string ResolvePath(string subKeyPath)
    {
        var normalized = subKeyPath.Trim('\\');
        return string.IsNullOrEmpty(_keyPrefix)
            ? normalized
            : $"{_keyPrefix}\\{normalized}";
    }

    private static RegistryKey OpenBase(RegistryView view) =>
        RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view);

    public void SetStringValue(string subKeyPath, string? valueName, string value, RegistryView view = RegistryView.Default)
    {
        using var baseKey = OpenBase(view);
        using var key = baseKey.CreateSubKey(ResolvePath(subKeyPath), writable: true)
            ?? throw new InvalidOperationException($"Failed to create registry key HKCU ({view})\\{ResolvePath(subKeyPath)}");
        key.SetValue(valueName ?? string.Empty, value, RegistryValueKind.String);
    }

    public void SetDwordValue(string subKeyPath, string valueName, int value, RegistryView view = RegistryView.Default)
    {
        using var baseKey = OpenBase(view);
        using var key = baseKey.CreateSubKey(ResolvePath(subKeyPath), writable: true)
            ?? throw new InvalidOperationException($"Failed to create registry key HKCU ({view})\\{ResolvePath(subKeyPath)}");
        key.SetValue(valueName, value, RegistryValueKind.DWord);
    }

    public string? GetStringValue(string subKeyPath, string? valueName, RegistryView view = RegistryView.Default)
    {
        using var baseKey = OpenBase(view);
        using var key = baseKey.OpenSubKey(ResolvePath(subKeyPath), writable: false);
        return key?.GetValue(valueName ?? string.Empty) as string;
    }

    public bool SubKeyExists(string subKeyPath, RegistryView view = RegistryView.Default)
    {
        using var baseKey = OpenBase(view);
        using var key = baseKey.OpenSubKey(ResolvePath(subKeyPath), writable: false);
        return key is not null;
    }

    public void DeleteSubKeyTree(string subKeyPath, RegistryView view = RegistryView.Default)
    {
        using var baseKey = OpenBase(view);
        baseKey.DeleteSubKeyTree(ResolvePath(subKeyPath), throwOnMissingSubKey: false);
    }
}

public sealed class DryRunRegistryService : IRegistryService
{
    private readonly List<string> _operations = [];

    public IReadOnlyList<string> Operations => _operations;

    public void SetStringValue(string subKeyPath, string? valueName, string value, RegistryView view = RegistryView.Default)
    {
        var name = string.IsNullOrEmpty(valueName) ? "(Default)" : valueName;
        _operations.Add($"SET REG_SZ HKCU({view})\\{subKeyPath} [{name}] = \"{value}\"");
    }

    public void SetDwordValue(string subKeyPath, string valueName, int value, RegistryView view = RegistryView.Default)
    {
        _operations.Add($"SET REG_DWORD HKCU({view})\\{subKeyPath} [{valueName}] = {value}");
    }

    public string? GetStringValue(string subKeyPath, string? valueName, RegistryView view = RegistryView.Default) => null;

    public bool SubKeyExists(string subKeyPath, RegistryView view = RegistryView.Default) => false;

    public void DeleteSubKeyTree(string subKeyPath, RegistryView view = RegistryView.Default)
    {
        _operations.Add($"DELETE HKCU({view})\\{subKeyPath}");
    }
}
