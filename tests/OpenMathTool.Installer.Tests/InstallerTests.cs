using Microsoft.Win32;
using OpenMathTool.Installer;
using Xunit;

namespace OpenMathTool.Installer.Tests;

public sealed class InstallerTests : IDisposable
{
    private readonly string _tempRoot;
    private readonly string _testRegistryPrefix;

    public InstallerTests()
    {
        var id = Guid.NewGuid().ToString("N");
        _tempRoot = Path.Combine(Path.GetTempPath(), $"OpenMathTool_Test_{id}");
        Directory.CreateDirectory(_tempRoot);
        _testRegistryPrefix = $@"Software\OpenMathTool_InstallerTest_{id}";
    }

    public void Dispose()
    {
        Registry.CurrentUser.DeleteSubKeyTree(_testRegistryPrefix, throwOnMissingSubKey: false);
        if (Directory.Exists(_tempRoot))
        {
            try
            {
                Directory.Delete(_tempRoot, recursive: true);
            }
            catch
            {
                // Ignore transient file locks
            }
        }
    }

    [Fact]
    public void ParseArgs_DetectsUninstallFromFlagAndExeName()
    {
        var fromFlag = InstallerOptions.ParseArgs(["--uninstall", "--silent", "--install-dir", @"C:\Custom\OMT"]);
        Assert.Equal(InstallerMode.Uninstall, fromFlag.Mode);
        Assert.True(fromFlag.Silent);
        Assert.Equal(Path.GetFullPath(@"C:\Custom\OMT"), fromFlag.InstallDirectory);

        var fromExe = InstallerOptions.ParseArgs([], @"C:\Apps\OpenMathTool-Uninstall.exe");
        Assert.Equal(InstallerMode.Uninstall, fromExe.Mode);
        Assert.Equal("Open Math Tool.lnk", Path.GetFileName(InstallerOptions.GetDefaultShortcutPath()));
        Assert.Equal("Open Math Tool", InstallerOptions.ProductName);
    }

    [Fact]
    public void InstallAndUninstall_SmokeTest_CreatesAndRemovesFilesShortcutAndRegistry()
    {
        // Arrange fake payload
        var sourceDir = Path.Combine(_tempRoot, "source");
        var appSrc = Path.Combine(sourceDir, "App");
        var addinSrc = Path.Combine(sourceDir, "WordAddin");
        Directory.CreateDirectory(appSrc);
        Directory.CreateDirectory(addinSrc);
        File.WriteAllBytes(Path.Combine(appSrc, "OpenMathTool.App.exe"), new byte[4096]);
        File.WriteAllBytes(Path.Combine(addinSrc, "OpenMathTool.WordAddin.comhost.dll"), new byte[2048]);
        File.WriteAllBytes(Path.Combine(addinSrc, "OpenMathTool.WordAddin.dll"), new byte[1024]);

        var installDir = Path.Combine(_tempRoot, "install");
        var shortcutPath = Path.Combine(_tempRoot, "StartMenu", "OpenMathTool.lnk");
        var guid = "{12345678-1234-1234-1234-1234567890AB}";

        var options = new InstallerOptions
        {
            InstallDirectory = installDir,
            SourceDirectory = sourceDir,
            ShortcutPath = shortcutPath,
            AddinGuid = guid,
            Silent = true
        };

        var registry = new WindowsRegistryService(_testRegistryPrefix);
        var shortcut = new ShellLinkShortcutService();
        var engine = new InstallerEngine(registry, shortcut);

        // Act: Install
        var installResult = engine.Install(options);

        // Assert: Install succeeded
        Assert.True(installResult.Success, installResult.Summary);
        Assert.True(File.Exists(Path.Combine(installDir, "App", "OpenMathTool.App.exe")));
        Assert.True(File.Exists(Path.Combine(installDir, "WordAddin", "OpenMathTool.WordAddin.comhost.dll")));
        Assert.True(File.Exists(shortcutPath));
        Assert.True(new FileInfo(shortcutPath).Length > 0);

        // Verify Registry entries in isolated HKCU test prefix
        var expectedComhost = Path.Combine(installDir, "WordAddin", "OpenMathTool.WordAddin.comhost.dll");
        Assert.Equal(expectedComhost, registry.GetStringValue($@"Software\Classes\CLSID\{guid}\InprocServer32", null));
        Assert.Equal("Both", registry.GetStringValue($@"Software\Classes\CLSID\{guid}\InprocServer32", "ThreadingModel"));
        Assert.Equal(guid, registry.GetStringValue(@"Software\Classes\OpenMathTool.WordAddin\CLSID", null));
        Assert.Equal("Open Math Tool", registry.GetStringValue(@"Software\Microsoft\Office\Word\Addins\OpenMathTool.WordAddin", "FriendlyName"));

        using (var addinKey = Registry.CurrentUser.OpenSubKey($@"{_testRegistryPrefix}\Software\Microsoft\Office\Word\Addins\OpenMathTool.WordAddin"))
        {
            Assert.NotNull(addinKey);
            Assert.Equal(3, addinKey!.GetValue("LoadBehavior"));
        }

        using (var uninstKey = Registry.CurrentUser.OpenSubKey($@"{_testRegistryPrefix}\Software\Microsoft\Windows\CurrentVersion\Uninstall\OpenMathTool"))
        {
            Assert.NotNull(uninstKey);
            Assert.Equal("Open Math Tool", uninstKey!.GetValue("DisplayName"));
            Assert.Equal(InstallerOptions.AppVersion, uninstKey.GetValue("DisplayVersion"));
            Assert.Equal(InstallerOptions.Publisher, uninstKey.GetValue("Publisher"));
            Assert.Equal(installDir, uninstKey.GetValue("InstallLocation"));
            Assert.Equal(1, uninstKey.GetValue("NoModify"));
            Assert.Equal(1, uninstKey.GetValue("NoRepair"));
            Assert.Contains("--uninstall", uninstKey.GetValue("UninstallString") as string);
            Assert.Contains("--silent", uninstKey.GetValue("QuietUninstallString") as string);
        }

        // Act: Uninstall
        options.Mode = InstallerMode.Uninstall;
        var uninstallResult = engine.Uninstall(options);

        // Assert: Clean removal
        Assert.True(uninstallResult.Success, uninstallResult.Summary);
        Assert.False(Directory.Exists(installDir));
        Assert.False(File.Exists(shortcutPath));
        Assert.False(registry.SubKeyExists($@"Software\Classes\CLSID\{guid}"));
        Assert.False(registry.SubKeyExists(@"Software\Classes\OpenMathTool.WordAddin"));
        Assert.False(registry.SubKeyExists(@"Software\Microsoft\Office\Word\Addins\OpenMathTool.WordAddin"));
        Assert.False(registry.SubKeyExists(@"Software\Microsoft\Windows\CurrentVersion\Uninstall\OpenMathTool"));
    }

    [Fact]
    public void DryRun_DoesNotCreateFilesOrRegistryEntries()
    {
        var installDir = Path.Combine(_tempRoot, "dry_install");
        var shortcutPath = Path.Combine(_tempRoot, "dry.lnk");

        var dryReg = new DryRunRegistryService();
        var dryShortcut = new DryRunShortcutService();
        var engine = new InstallerEngine(dryReg, dryShortcut);

        var options = new InstallerOptions
        {
            InstallDirectory = installDir,
            ShortcutPath = shortcutPath,
            DryRun = true,
            Silent = true
        };

        var result = engine.Install(options);

        Assert.True(result.Success, result.Summary);
        Assert.False(Directory.Exists(installDir));
        Assert.False(File.Exists(shortcutPath));
        Assert.NotEmpty(dryReg.Operations);
        Assert.Contains(dryReg.Operations, op => op.Contains("Registry64", StringComparison.Ordinal));
        Assert.Contains(dryReg.Operations, op => op.Contains("Registry32", StringComparison.Ordinal));
        Assert.Single(dryShortcut.Operations);
    }

    [Fact]
    public void InstallAndUninstall_DualArchX86X64_RegistersAndRemovesBothRegistryViews()
    {
        var sourceDir = Path.Combine(_tempRoot, "dual_source");
        var appSrc = Path.Combine(sourceDir, "App");
        var x86Src = Path.Combine(sourceDir, "WordAddin", "x86");
        var x64Src = Path.Combine(sourceDir, "WordAddin", "x64");
        Directory.CreateDirectory(appSrc);
        Directory.CreateDirectory(x86Src);
        Directory.CreateDirectory(x64Src);

        File.WriteAllBytes(Path.Combine(appSrc, "OpenMathTool.App.exe"), new byte[1024]);
        File.WriteAllBytes(Path.Combine(x86Src, "OpenMathTool.WordAddin.comhost.dll"), new byte[1024]);
        File.WriteAllBytes(Path.Combine(x64Src, "OpenMathTool.WordAddin.comhost.dll"), new byte[1024]);

        var installDir = Path.Combine(_tempRoot, "dual_install");
        var shortcutPath = Path.Combine(_tempRoot, "dual.lnk");
        var guid = InstallerOptions.DefaultAddinGuid;

        var spyReg = new SpyRegistryService();
        var engine = new InstallerEngine(spyReg, new DryRunShortcutService());

        var options = new InstallerOptions
        {
            InstallDirectory = installDir,
            SourceDirectory = sourceDir,
            ShortcutPath = shortcutPath,
            AddinGuid = guid,
            Silent = true
        };

        var installResult = engine.Install(options);

        Assert.True(installResult.Success, installResult.Summary);
        var expectedX64 = Path.Combine(installDir, "WordAddin", "x64", "OpenMathTool.WordAddin.comhost.dll");
        var expectedX86 = Path.Combine(installDir, "WordAddin", "x86", "OpenMathTool.WordAddin.comhost.dll");
        Assert.True(File.Exists(expectedX64));
        Assert.True(File.Exists(expectedX86));

        var inprocKey = $@"Software\Classes\CLSID\{guid}\InprocServer32";
        Assert.Equal(expectedX64, spyReg.GetStringValue(inprocKey, null, RegistryView.Registry64));
        Assert.Equal("Both", spyReg.GetStringValue(inprocKey, "ThreadingModel", RegistryView.Registry64));
        Assert.Equal(expectedX86, spyReg.GetStringValue(inprocKey, null, RegistryView.Registry32));
        Assert.Equal("Both", spyReg.GetStringValue(inprocKey, "ThreadingModel", RegistryView.Registry32));
        Assert.Equal(guid, spyReg.GetStringValue(@"Software\Classes\OpenMathTool.WordAddin\CLSID", null));

        options.Mode = InstallerMode.Uninstall;
        var uninstallResult = engine.Uninstall(options);

        Assert.True(uninstallResult.Success, uninstallResult.Summary);
        Assert.False(Directory.Exists(installDir));
        Assert.False(spyReg.SubKeyExists($@"Software\Classes\CLSID\{guid}", RegistryView.Registry64));
        Assert.False(spyReg.SubKeyExists($@"Software\Classes\CLSID\{guid}", RegistryView.Registry32));
        Assert.False(spyReg.SubKeyExists(@"Software\Classes\OpenMathTool.WordAddin"));
        Assert.False(spyReg.SubKeyExists(@"Software\Microsoft\Office\Word\Addins\OpenMathTool.WordAddin"));
        Assert.False(spyReg.SubKeyExists(@"Software\Microsoft\Windows\CurrentVersion\Uninstall\OpenMathTool"));
    }

    private sealed class SpyRegistryService : IRegistryService
    {
        private readonly Dictionary<(RegistryView View, string Key), Dictionary<string, object>> _store = new();

        public void SetStringValue(string subKeyPath, string? valueName, string value, RegistryView view = RegistryView.Default)
        {
            GetOrCreate(view, subKeyPath)[valueName ?? string.Empty] = value;
        }

        public void SetDwordValue(string subKeyPath, string valueName, int value, RegistryView view = RegistryView.Default)
        {
            GetOrCreate(view, subKeyPath)[valueName] = value;
        }

        public string? GetStringValue(string subKeyPath, string? valueName, RegistryView view = RegistryView.Default)
        {
            if (_store.TryGetValue((view, subKeyPath), out var dict) &&
                dict.TryGetValue(valueName ?? string.Empty, out var val))
            {
                return val as string;
            }
            return null;
        }

        public bool SubKeyExists(string subKeyPath, RegistryView view = RegistryView.Default)
        {
            var prefix = subKeyPath + "\\";
            return _store.Keys.Any(k =>
                k.View == view &&
                (string.Equals(k.Key, subKeyPath, StringComparison.OrdinalIgnoreCase) ||
                 k.Key.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)));
        }

        public void DeleteSubKeyTree(string subKeyPath, RegistryView view = RegistryView.Default)
        {
            var prefix = subKeyPath + "\\";
            var toRemove = _store.Keys
                .Where(k => k.View == view &&
                    (string.Equals(k.Key, subKeyPath, StringComparison.OrdinalIgnoreCase) ||
                     k.Key.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)))
                .ToList();
            foreach (var key in toRemove)
            {
                _store.Remove(key);
            }
        }

        private Dictionary<string, object> GetOrCreate(RegistryView view, string subKeyPath)
        {
            var k = (view, subKeyPath);
            if (!_store.TryGetValue(k, out var dict))
            {
                dict = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
                _store[k] = dict;
            }
            return dict;
        }
    }
}
