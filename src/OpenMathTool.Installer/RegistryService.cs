using Microsoft.Win32;

namespace OpenMathTool.Installer;

public interface IRegistryService
{
    void SetStringValue(string subKeyPath, string? valueName, string value);
    void SetDwordValue(string subKeyPath, string valueName, int value);
    string? GetStringValue(string subKeyPath, string? valueName);
    bool SubKeyExists(string subKeyPath);
    void DeleteSubKeyTree(string subKeyPath);
}

/// <summary>
/// Pure C# Windows Registry service operating under HKCU (no regasm or PowerShell).
/// Supports an optional subkey prefix for isolated integration testing.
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

    public void SetStringValue(string subKeyPath, string? valueName, string value)
    {
        using var key = Registry.CurrentUser.CreateSubKey(ResolvePath(subKeyPath), writable: true)
            ?? throw new InvalidOperationException($"Failed to create registry key HKCU\\{ResolvePath(subKeyPath)}");
        key.SetValue(valueName ?? string.Empty, value, RegistryValueKind.String);
    }

    public void SetDwordValue(string subKeyPath, string valueName, int value)
    {
        using var key = Registry.CurrentUser.CreateSubKey(ResolvePath(subKeyPath), writable: true)
            ?? throw new InvalidOperationException($"Failed to create registry key HKCU\\{ResolvePath(subKeyPath)}");
        key.SetValue(valueName, value, RegistryValueKind.DWord);
    }

    public string? GetStringValue(string subKeyPath, string? valueName)
    {
        using var key = Registry.CurrentUser.OpenSubKey(ResolvePath(subKeyPath), writable: false);
        return key?.GetValue(valueName ?? string.Empty) as string;
    }

    public bool SubKeyExists(string subKeyPath)
    {
        using var key = Registry.CurrentUser.OpenSubKey(ResolvePath(subKeyPath), writable: false);
        return key is not null;
    }

    public void DeleteSubKeyTree(string subKeyPath)
    {
        Registry.CurrentUser.DeleteSubKeyTree(ResolvePath(subKeyPath), throwOnMissingSubKey: false);
    }
}

public sealed class DryRunRegistryService : IRegistryService
{
    private readonly List<string> _operations = [];

    public IReadOnlyList<string> Operations => _operations;

    public void SetStringValue(string subKeyPath, string? valueName, string value)
    {
        var name = string.IsNullOrEmpty(valueName) ? "(Default)" : valueName;
        _operations.Add($"SET REG_SZ HKCU\\{subKeyPath} [{name}] = \"{value}\"");
    }

    public void SetDwordValue(string subKeyPath, string valueName, int value)
    {
        _operations.Add($"SET REG_DWORD HKCU\\{subKeyPath} [{valueName}] = {value}");
    }

    public string? GetStringValue(string subKeyPath, string? valueName) => null;

    public bool SubKeyExists(string subKeyPath) => false;

    public void DeleteSubKeyTree(string subKeyPath)
    {
        _operations.Add($"DELETE HKCU\\{subKeyPath}");
    }
}
