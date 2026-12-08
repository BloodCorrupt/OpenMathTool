using Microsoft.Win32;

namespace OpenMathTool.WordAddin;

/// <summary>
/// Persists the HKCU\Software\OpenMathTool\PreferOpenMathToolOnDoubleClick flag
/// shared between the Word COM Add-in and the Word template VBA macros.
/// </summary>
public static class DoubleClickPreferenceStore
{
    public const string DefaultSubKeyPath = @"Software\OpenMathTool";
    public const string ValueName = "PreferOpenMathToolOnDoubleClick";

    public static bool GetPreferOpenMathTool(string subKeyPath = DefaultSubKeyPath)
    {
        try
        {
            using var key = Registry.CurrentUser.OpenSubKey(subKeyPath, writable: false);
            object? value = key?.GetValue(ValueName);
            return value is not null && Convert.ToInt32(value) != 0;
        }
        catch
        {
            return false;
        }
    }

    public static void SetPreferOpenMathTool(bool preferOpenMathTool, string subKeyPath = DefaultSubKeyPath)
    {
        using var key = Registry.CurrentUser.CreateSubKey(subKeyPath, writable: true);
        key?.SetValue(ValueName, preferOpenMathTool ? 1 : 0, RegistryValueKind.DWord);
    }
}
