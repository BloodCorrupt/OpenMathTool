using System.Diagnostics;
using System.IO;

namespace OpenMathTool.Installer;

public sealed record InstallProgress(int Percentage, string Message);

public sealed record InstallResult(
    bool Success,
    string Summary,
    IReadOnlyList<string> Log,
    int FilesCopied = 0,
    int EstimatedSizeKb = 0,
    bool ScheduledSelfDelete = false);

public sealed class InstallerEngine
{
    private readonly IRegistryService _registry;
    private readonly IShortcutService _shortcut;

    public InstallerEngine(IRegistryService registry, IShortcutService shortcut)
    {
        _registry = registry;
        _shortcut = shortcut;
    }

    public static InstallerEngine CreateDefault(bool dryRun, string registryPrefix = "")
    {
        return dryRun
            ? new InstallerEngine(new DryRunRegistryService(), new DryRunShortcutService())
            : new InstallerEngine(new WindowsRegistryService(registryPrefix), new ShellLinkShortcutService());
    }

    public InstallResult Install(InstallerOptions options, IProgress<InstallProgress>? progress = null)
    {
        var log = new List<string>();
        void Report(int pct, string msg)
        {
            log.Add(msg);
            progress?.Report(new InstallProgress(pct, msg));
        }

        try
        {
            var installDir = Path.GetFullPath(options.InstallDirectory);
            var appTargetDir = Path.Combine(installDir, "App");
            var addinTargetDir = Path.Combine(installDir, "WordAddin");
            var addinX86TargetDir = Path.Combine(addinTargetDir, "x86");
            var addinX64TargetDir = Path.Combine(addinTargetDir, "x64");
            var appExePath = Path.Combine(appTargetDir, "OpenMathTool.App.exe");

            Report(5, $"Preparing installation to {installDir}");

            using var payload = PayloadLocator.Locate(options.SourceDirectory);
            if (!options.DryRun && payload.AppDirectory is null && !payload.HasAnyWordAddin)
            {
                return new InstallResult(
                    false,
                    "No OpenMathTool.App or OpenMathTool.WordAddin build artifacts found. Build those projects first or pass --source <dir>.",
                    log);
            }

            long totalBytes = 0;
            int filesCopied = 0;

            if (!options.DryRun)
            {
                Directory.CreateDirectory(installDir);
                Directory.CreateDirectory(appTargetDir);
                Directory.CreateDirectory(addinTargetDir);
            }

            // 1. Copy OpenMathTool.App
            Report(20, "Installing OpenMathTool.App...");
            if (payload.AppDirectory is not null && Directory.Exists(payload.AppDirectory))
            {
                var (count, bytes) = CopyDirectory(payload.AppDirectory, appTargetDir, options.DryRun, log);
                filesCopied += count;
                totalBytes += bytes;
            }
            else
            {
                Report(25, "Warning: OpenMathTool.App payload directory not found; skipping App files.");
            }

            // 2. Copy OpenMathTool.WordAddin (x86, x64, and/or flat fallback including comhost.dll)
            Report(45, "Installing OpenMathTool.WordAddin...");
            bool hasX86 = false;
            bool hasX64 = false;

            if (payload.WordAddinX86Directory is not null && Directory.Exists(payload.WordAddinX86Directory))
            {
                var (count, bytes) = CopyDirectory(payload.WordAddinX86Directory, addinX86TargetDir, options.DryRun, log);
                filesCopied += count;
                totalBytes += bytes;
                hasX86 = true;
            }

            if (payload.WordAddinX64Directory is not null && Directory.Exists(payload.WordAddinX64Directory))
            {
                var (count, bytes) = CopyDirectory(payload.WordAddinX64Directory, addinX64TargetDir, options.DryRun, log);
                filesCopied += count;
                totalBytes += bytes;
                hasX64 = true;
            }

            if (payload.WordAddinDirectory is not null && Directory.Exists(payload.WordAddinDirectory))
            {
                var (count, bytes) = CopyDirectory(
                    payload.WordAddinDirectory,
                    addinTargetDir,
                    options.DryRun,
                    log,
                    excludeSubdirs: ["x86", "x64"]);
                filesCopied += count;
                totalBytes += bytes;
            }

            if (!hasX86 && !hasX64 && payload.WordAddinDirectory is null)
            {
                Report(50, "Warning: OpenMathTool.WordAddin payload directory not found; skipping WordAddin files.");
            }

            var flatComhostPath = Path.Combine(addinTargetDir, "OpenMathTool.WordAddin.comhost.dll");
            var x64ComhostPath = hasX64
                ? Path.Combine(addinX64TargetDir, "OpenMathTool.WordAddin.comhost.dll")
                : flatComhostPath;
            var x86ComhostPath = hasX86
                ? Path.Combine(addinX86TargetDir, "OpenMathTool.WordAddin.comhost.dll")
                : flatComhostPath;

            // 2b. Install OpenMathTool.dotm into Word STARTUP folder (works on Word 2007-365 32/64-bit)
            if (payload.WordTemplatePath is not null && File.Exists(payload.WordTemplatePath))
            {
                Report(55, "Installing OpenMathTool.dotm Word Startup Template...");
                var wordStartupDir = GetWordStartupDirectory();
                var startupDotmPath = Path.Combine(wordStartupDir, "OpenMathTool.dotm");
                var backupTemplateDir = Path.Combine(installDir, "WordTemplate");
                var backupDotmPath = Path.Combine(backupTemplateDir, "OpenMathTool.dotm");

                if (!options.DryRun)
                {
                    Directory.CreateDirectory(wordStartupDir);
                    File.Copy(payload.WordTemplatePath, startupDotmPath, overwrite: true);
                    Directory.CreateDirectory(backupTemplateDir);
                    File.Copy(payload.WordTemplatePath, backupDotmPath, overwrite: true);
                }

                var dotmBytes = new FileInfo(payload.WordTemplatePath).Length;
                filesCopied += 2;
                totalBytes += dotmBytes * 2;
                log.Add($"Installed Word Startup Template -> {startupDotmPath}");
            }

            // 3. Copy Uninstaller / Setup executable into installDir
            Report(60, "Installing uninstaller...");
            var (uninstCount, uninstBytes, uninstallExePath) = CopyInstallerSelf(installDir, options.DryRun, log);
            filesCopied += uninstCount;
            totalBytes += uninstBytes;

            var estimatedSizeKb = Math.Max(1, (int)(totalBytes / 1024));

            // 4. Register Word COM Add-in in HKCU for BOTH 64-bit and 32-bit Word (pure Microsoft.Win32.Registry, zero regasm/PowerShell)
            Report(75, $"Registering Word COM Add-in ({options.AddinGuid}) for x64 and x86...");
            RegisterComAddin(options.AddinGuid, x64ComhostPath, x86ComhostPath);

            // 5. Create Start Menu shortcut via COM IShellLinkW
            Report(88, $"Creating Start Menu shortcut at {options.ShortcutPath}...");
            _shortcut.CreateShortcut(
                shortcutPath: options.ShortcutPath,
                targetPath: appExePath,
                workingDirectory: appTargetDir,
                description: "Open Math Tool Equation Editor",
                iconPath: appExePath);

            // 6. Register Windows Add/Remove Programs Uninstall entry
            Report(95, "Registering Windows Uninstall entry...");
            RegisterUninstallEntry(installDir, appExePath, uninstallExePath, estimatedSizeKb);

            Report(100, options.DryRun
                ? "Dry-run installation completed."
                : $"Installation completed ({filesCopied} files, {estimatedSizeKb} KB).");

            return new InstallResult(true, log[^1], log, filesCopied, estimatedSizeKb);
        }
        catch (Exception ex)
        {
            Report(100, $"Installation failed: {ex.Message}");
            return new InstallResult(false, ex.Message, log);
        }
    }

    public InstallResult Uninstall(InstallerOptions options, IProgress<InstallProgress>? progress = null)
    {
        var log = new List<string>();
        void Report(int pct, string msg)
        {
            log.Add(msg);
            progress?.Report(new InstallProgress(pct, msg));
        }

        try
        {
            var installDir = Path.GetFullPath(options.InstallDirectory);
            Report(15, $"Uninstalling OpenMathTool from {installDir}...");

            // 1. Remove Word COM Add-in & CLSID registry keys (both 64-bit and 32-bit views)
            Report(35, "Removing COM Add-in and Word Add-in registry keys...");
            _registry.DeleteSubKeyTree($@"Software\Classes\CLSID\{options.AddinGuid}", Microsoft.Win32.RegistryView.Registry64);
            _registry.DeleteSubKeyTree($@"Software\Classes\CLSID\{options.AddinGuid}", Microsoft.Win32.RegistryView.Registry32);
            _registry.DeleteSubKeyTree(@"Software\Classes\OpenMathTool.WordAddin");
            _registry.DeleteSubKeyTree(@"Software\Microsoft\Office\Word\Addins\OpenMathTool.WordAddin");

            // 2. Remove Add/Remove Programs entry
            Report(55, "Removing Windows Uninstall registry entry...");
            _registry.DeleteSubKeyTree(@"Software\Microsoft\Windows\CurrentVersion\Uninstall\OpenMathTool");

            // 3. Remove Start Menu shortcut and Word STARTUP template
            Report(70, $"Removing Start Menu shortcut {options.ShortcutPath}...");
            _shortcut.DeleteShortcut(options.ShortcutPath);

            var startupDotmPath = Path.Combine(GetWordStartupDirectory(), "OpenMathTool.dotm");
            if (!options.DryRun && File.Exists(startupDotmPath))
            {
                try
                {
                    File.Delete(startupDotmPath);
                    log.Add($"Removed Word Startup Template {startupDotmPath}");
                }
                catch { }
            }

            // 4. Remove installation directory (with cmd.exe self-delete fallback if running from inside installDir)
            Report(85, $"Removing installation directory {installDir}...");
            var scheduledSelfDelete = false;
            if (!options.DryRun && Directory.Exists(installDir))
            {
                var currentExe = Environment.ProcessPath;
                var runningInsideInstallDir = !string.IsNullOrEmpty(currentExe) &&
                    Path.GetFullPath(currentExe).StartsWith(installDir + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase);

                DeleteDirectoryBestEffort(installDir);

                if (runningInsideInstallDir && Directory.Exists(installDir))
                {
                    ScheduleSelfDeleteViaCmd(installDir);
                    scheduledSelfDelete = true;
                    Report(95, "Scheduled self-cleanup of installation folder via cmd.exe.");
                }
            }

            Report(100, options.DryRun
                ? "Dry-run uninstallation completed."
                : "Open Math Tool has been uninstalled.");

            return new InstallResult(true, log[^1], log, ScheduledSelfDelete: scheduledSelfDelete);
        }
        catch (Exception ex)
        {
            Report(100, $"Uninstallation failed: {ex.Message}");
            return new InstallResult(false, ex.Message, log);
        }
    }

    private static string GetWordStartupDirectory()
    {
        var appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
        return Path.Combine(appData, "Microsoft", "Word", "STARTUP");
    }

    private void RegisterComAddin(string addinGuid, string x64ComhostPath, string x86ComhostPath)
    {
        var inprocKey = $@"Software\Classes\CLSID\{addinGuid}\InprocServer32";

        // 64-bit Word view: HKCU\Software\Classes\CLSID\{GUID}\InprocServer32
        _registry.SetStringValue(inprocKey, null, x64ComhostPath, Microsoft.Win32.RegistryView.Registry64);
        _registry.SetStringValue(inprocKey, "ThreadingModel", "Both", Microsoft.Win32.RegistryView.Registry64);

        // 32-bit Word (e.g. Word 2007 x86 on 64-bit Windows): HKCU\Software\Classes\WOW6432Node\CLSID\{GUID}\InprocServer32
        _registry.SetStringValue(inprocKey, null, x86ComhostPath, Microsoft.Win32.RegistryView.Registry32);
        _registry.SetStringValue(inprocKey, "ThreadingModel", "Both", Microsoft.Win32.RegistryView.Registry32);

        var progIdKey = @"Software\Classes\OpenMathTool.WordAddin\CLSID";
        _registry.SetStringValue(progIdKey, null, addinGuid);

        var wordAddinKey = @"Software\Microsoft\Office\Word\Addins\OpenMathTool.WordAddin";
        _registry.SetStringValue(wordAddinKey, "FriendlyName", InstallerOptions.ProductName);
        _registry.SetStringValue(wordAddinKey, "Description", "Open Math Tool Equation Editor and Converter for Microsoft Word");
        _registry.SetDwordValue(wordAddinKey, "LoadBehavior", 3);
        _registry.SetDwordValue(wordAddinKey, "CommandLineSafe", 1);
    }

    private void RegisterUninstallEntry(string installDir, string appExePath, string uninstallExePath, int estimatedSizeKb)
    {
        const string uninstallKey = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\OpenMathTool";
        var quotedExe = $"\"{uninstallExePath}\"";

        _registry.SetStringValue(uninstallKey, "DisplayName", InstallerOptions.ProductName);
        _registry.SetStringValue(uninstallKey, "DisplayVersion", InstallerOptions.AppVersion);
        _registry.SetStringValue(uninstallKey, "Publisher", InstallerOptions.Publisher);
        _registry.SetStringValue(uninstallKey, "DisplayIcon", $"{appExePath},0");
        _registry.SetStringValue(uninstallKey, "InstallLocation", installDir);
        _registry.SetStringValue(uninstallKey, "UninstallString", $"{quotedExe} --uninstall");
        _registry.SetStringValue(uninstallKey, "QuietUninstallString", $"{quotedExe} --uninstall --silent");
        _registry.SetDwordValue(uninstallKey, "EstimatedSize", estimatedSizeKb);
        _registry.SetDwordValue(uninstallKey, "NoModify", 1);
        _registry.SetDwordValue(uninstallKey, "NoRepair", 1);
    }

    private static (int Count, long Bytes) CopyDirectory(
        string sourceDir,
        string targetDir,
        bool dryRun,
        List<string> log,
        string[]? excludeSubdirs = null)
    {
        int count = 0;
        long bytes = 0;

        foreach (var file in Directory.EnumerateFiles(sourceDir, "*", SearchOption.AllDirectories))
        {
            var rel = Path.GetRelativePath(sourceDir, file);
            if (excludeSubdirs is { Length: > 0 })
            {
                var firstSegment = rel.Split([Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar], 2)[0];
                if (excludeSubdirs.Any(ex => string.Equals(firstSegment, ex, StringComparison.OrdinalIgnoreCase)))
                    continue;
            }

            var dest = Path.Combine(targetDir, rel);
            var info = new FileInfo(file);
            bytes += info.Length;
            count++;

            if (!dryRun)
            {
                Directory.CreateDirectory(Path.GetDirectoryName(dest)!);
                File.Copy(file, dest, overwrite: true);
            }
        }

        log.Add($"Copied {count} files from {sourceDir} -> {targetDir}");
        return (count, bytes);
    }

    private static (int Count, long Bytes, string UninstallExePath) CopyInstallerSelf(string installDir, bool dryRun, List<string> log)
    {
        var currentExe = Environment.ProcessPath;
        var baseDir = AppContext.BaseDirectory;
        var setupExeName = "OpenMathTool-Setup.exe";
        var targetSetupExe = Path.Combine(installDir, setupExeName);

        if (string.IsNullOrEmpty(currentExe) || !File.Exists(currentExe))
        {
            return (0, 0, targetSetupExe);
        }

        // Check if running as framework-dependent apphost (has adjacent .dll) vs single-file publish
        var dllName = Path.GetFileNameWithoutExtension(currentExe) + ".dll";
        var adjacentDll = Path.Combine(baseDir, dllName);
        bool isSingleFile = !File.Exists(adjacentDll);

        int count = 0;
        long bytes = 0;

        if (isSingleFile)
        {
            var targetUninstallExe = Path.Combine(installDir, "OpenMathTool-Uninstall.exe");
            bytes += new FileInfo(currentExe).Length;
            count++;
            if (!dryRun)
            {
                File.Copy(currentExe, targetUninstallExe, overwrite: true);
            }
            log.Add($"Copied standalone uninstaller -> {targetUninstallExe}");
            return (count, bytes, targetUninstallExe);
        }

        // Framework-dependent apphost: copy exe + dll + runtimeconfig.json + deps.json
        var stem = Path.GetFileNameWithoutExtension(currentExe);
        var extensions = new[] { ".exe", ".dll", ".runtimeconfig.json", ".deps.json" };
        foreach (var ext in extensions)
        {
            var src = Path.Combine(baseDir, stem + ext);
            if (!File.Exists(src))
                continue;

            var dest = Path.Combine(installDir, "OpenMathTool-Setup" + ext);
            bytes += new FileInfo(src).Length;
            count++;
            if (!dryRun && !string.Equals(Path.GetFullPath(src), Path.GetFullPath(dest), StringComparison.OrdinalIgnoreCase))
            {
                File.Copy(src, dest, overwrite: true);
            }
        }

        return (count, bytes, targetSetupExe);
    }

    private static void DeleteDirectoryBestEffort(string dir)
    {
        foreach (var file in Directory.EnumerateFiles(dir, "*", SearchOption.AllDirectories))
        {
            try
            {
                File.SetAttributes(file, FileAttributes.Normal);
                File.Delete(file);
            }
            catch
            {
                // Locked file (e.g. currently running uninstaller) will be cleaned by cmd.exe
            }
        }

        try
        {
            Directory.Delete(dir, recursive: true);
        }
        catch
        {
            // Expected if running from inside dir
        }
    }

    private static void ScheduleSelfDeleteViaCmd(string installDir)
    {
        // Pure cmd.exe delayed cleanup (zero PowerShell)
        var cmdArgs = $"/c ping 127.0.0.1 -n 3 > nul & rmdir /s /q \"{installDir}\"";
        Process.Start(new ProcessStartInfo
        {
            FileName = "cmd.exe",
            Arguments = cmdArgs,
            CreateNoWindow = true,
            UseShellExecute = false,
            WindowStyle = ProcessWindowStyle.Hidden
        });
    }
}
