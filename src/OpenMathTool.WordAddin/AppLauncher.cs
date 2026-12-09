using System.Diagnostics;
using System.Reflection;
using Microsoft.Win32;

namespace OpenMathTool.WordAddin;

/// <summary>
/// Locates and launches OpenMathTool.App.exe for creating or editing equations.
/// </summary>
public static class AppLauncher
{
    /// <summary>
    /// Searches common installation and build locations for OpenMathTool.App.exe.
    /// </summary>
    public static string? FindAppExecutable()
    {
        var candidates = new List<string>();

        string? addinDir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
        if (!string.IsNullOrEmpty(addinDir))
        {
            candidates.Add(Path.Combine(addinDir, "OpenMathTool.App.exe"));
            candidates.Add(Path.GetFullPath(Path.Combine(addinDir, "..", "App", "OpenMathTool.App.exe")));
            candidates.Add(Path.GetFullPath(Path.Combine(addinDir, "..", "..", "App", "OpenMathTool.App.exe")));
            candidates.Add(Path.GetFullPath(Path.Combine(addinDir, "..", "OpenMathTool.App.exe")));
            // Development build layout: src/OpenMathTool.WordAddin/bin/Debug|Release/net10.0-windows -> src/OpenMathTool.App/bin/...
            candidates.Add(Path.GetFullPath(Path.Combine(addinDir, "..", "..", "..", "..", "OpenMathTool.App", "bin", "Release", "net10.0-windows", "OpenMathTool.App.exe")));
            candidates.Add(Path.GetFullPath(Path.Combine(addinDir, "..", "..", "..", "..", "OpenMathTool.App", "bin", "Debug", "net10.0-windows", "OpenMathTool.App.exe")));
            candidates.Add(Path.GetFullPath(Path.Combine(addinDir, "..", "..", "..", "..", "OpenMathTool.App", "bin", "Release", "net10.0", "OpenMathTool.App.exe")));
            candidates.Add(Path.GetFullPath(Path.Combine(addinDir, "..", "..", "..", "..", "OpenMathTool.App", "bin", "Debug", "net10.0", "OpenMathTool.App.exe")));
        }

        string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        if (!string.IsNullOrEmpty(localAppData))
        {
            candidates.Add(Path.Combine(localAppData, "Programs", "OpenMathTool", "App", "OpenMathTool.App.exe"));
            candidates.Add(Path.Combine(localAppData, "Programs", "OpenMathTool", "OpenMathTool.App.exe"));
        }

        try
        {
            using var key = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Uninstall\OpenMathTool", writable: false);
            if (key?.GetValue("InstallLocation") is string instDir && !string.IsNullOrWhiteSpace(instDir))
            {
                candidates.Add(Path.Combine(instDir, "App", "OpenMathTool.App.exe"));
                candidates.Add(Path.Combine(instDir, "OpenMathTool.App.exe"));
            }
        }
        catch
        {
            // Ignore registry lookup errors
        }

        string programFiles = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
        if (!string.IsNullOrEmpty(programFiles))
        {
            candidates.Add(Path.Combine(programFiles, "OpenMathTool", "App", "OpenMathTool.App.exe"));
            candidates.Add(Path.Combine(programFiles, "OpenMathTool", "OpenMathTool.App.exe"));
        }

        return candidates.FirstOrDefault(File.Exists);
    }

    /// <summary>
    /// Launches OpenMathTool.App.exe to create a new equation and returns the output content,
    /// or null if the user cancelled or the executable was not found.
    /// </summary>
    public static string? LaunchForNewEquation(string format = "omml", string? exePath = null)
    {
        exePath ??= FindAppExecutable();
        if (exePath is null || !File.Exists(exePath))
            throw new FileNotFoundException("Could not locate OpenMathTool.App.exe.");

        string tempOut = Path.Combine(Path.GetTempPath(), $"omt_new_{Guid.NewGuid():N}.{GetExtensionForFormat(format)}");
        try
        {
            var psi = new ProcessStartInfo
            {
                FileName = exePath,
                Arguments = $"--out-file \"{tempOut}\" --format {format}",
                UseShellExecute = false
            };

            using var process = Process.Start(psi);
            process?.WaitForExit();

            if (process?.ExitCode == 0 && File.Exists(tempOut))
            {
                string result = File.ReadAllText(tempOut);
                return string.IsNullOrWhiteSpace(result) ? null : result;
            }

            return null;
        }
        finally
        {
            TryDeleteFile(tempOut);
        }
    }

    /// <summary>
    /// Launches OpenMathTool.App.exe to edit an existing equation file and returns the updated content,
    /// or null if the user cancelled.
    /// </summary>
    public static string? LaunchForEdit(string inputContent, string inputExtension, string outputFormat = "omml", string? exePath = null)
    {
        exePath ??= FindAppExecutable();
        if (exePath is null || !File.Exists(exePath))
            throw new FileNotFoundException("Could not locate OpenMathTool.App.exe.");

        string id = Guid.NewGuid().ToString("N");
        string tempIn = Path.Combine(Path.GetTempPath(), $"omt_in_{id}.{inputExtension.TrimStart('.')}");
        string tempOut = Path.Combine(Path.GetTempPath(), $"omt_out_{id}.{GetExtensionForFormat(outputFormat)}");

        try
        {
            File.WriteAllText(tempIn, inputContent);
            return RunEditProcess(exePath, tempIn, tempOut, outputFormat);
        }
        finally
        {
            TryDeleteFile(tempIn);
            TryDeleteFile(tempOut);
        }
    }

    /// <summary>
    /// Launches OpenMathTool.App.exe to edit binary MTEF equation bytes and returns the updated content,
    /// or null if the user cancelled.
    /// </summary>
    public static string? LaunchForEditBytes(byte[] inputBytes, string inputExtension, string outputFormat = "omml", string? exePath = null)
    {
        exePath ??= FindAppExecutable();
        if (exePath is null || !File.Exists(exePath))
            throw new FileNotFoundException("Could not locate OpenMathTool.App.exe.");

        string id = Guid.NewGuid().ToString("N");
        string tempIn = Path.Combine(Path.GetTempPath(), $"omt_in_{id}.{inputExtension.TrimStart('.')}");
        string tempOut = Path.Combine(Path.GetTempPath(), $"omt_out_{id}.{GetExtensionForFormat(outputFormat)}");

        try
        {
            File.WriteAllBytes(tempIn, inputBytes);
            return RunEditProcess(exePath, tempIn, tempOut, outputFormat);
        }
        finally
        {
            TryDeleteFile(tempIn);
            TryDeleteFile(tempOut);
        }
    }

    /// <summary>
    /// Runs OpenMathTool.App.exe in headless --cli convert-xml mode and returns the converted XML.
    /// </summary>
    public static string RunCliConvertXml(string mode, string inputXml, string? exePath = null)
    {
        exePath ??= FindAppExecutable();
        if (exePath is null || !File.Exists(exePath))
            throw new FileNotFoundException("Could not locate OpenMathTool.App.exe.");

        string id = Guid.NewGuid().ToString("N");
        string tempIn = Path.Combine(Path.GetTempPath(), $"omt_cli_in_{id}.xml");
        string tempOut = Path.Combine(Path.GetTempPath(), $"omt_cli_out_{id}.xml");

        try
        {
            var utf8NoBom = new System.Text.UTF8Encoding(encoderShouldEmitUTF8Identifier: false);
            File.WriteAllText(tempIn, inputXml, utf8NoBom);

            var psi = new ProcessStartInfo
            {
                FileName = exePath,
                Arguments = $"--cli convert-xml {mode} \"{tempIn}\" \"{tempOut}\"",
                UseShellExecute = false,
                CreateNoWindow = true
            };

            using var process = Process.Start(psi);
            process?.WaitForExit();

            if (process?.ExitCode == 0 && File.Exists(tempOut))
            {
                return File.ReadAllText(tempOut, utf8NoBom);
            }

            throw new InvalidOperationException($"OpenMathTool.App.exe --cli convert-xml {mode} failed with exit code {process?.ExitCode}.");
        }
        finally
        {
            TryDeleteFile(tempIn);
            TryDeleteFile(tempOut);
        }
    }

    private static string? RunEditProcess(string exePath, string tempIn, string tempOut, string outputFormat)
    {
        var psi = new ProcessStartInfo
        {
            FileName = exePath,
            Arguments = $"--edit-file \"{tempIn}\" --out-file \"{tempOut}\" --format {outputFormat}",
            UseShellExecute = false
        };

        using var process = Process.Start(psi);
        process?.WaitForExit();

        if (process?.ExitCode == 0 && File.Exists(tempOut))
        {
            string result = File.ReadAllText(tempOut);
            return string.IsNullOrWhiteSpace(result) ? null : result;
        }

        return null;
    }

    private static string GetExtensionForFormat(string format) => format.ToLowerInvariant() switch
    {
        "omml" => "omml",
        "svg" => "svg",
        "mml" or "mathml" => "mml",
        "mtef" => "mtef",
        _ => "txt"
    };

    private static void TryDeleteFile(string path)
    {
        try
        {
            if (File.Exists(path))
                File.Delete(path);
        }
        catch
        {
            // Ignore cleanup errors for temp files
        }
    }
}
