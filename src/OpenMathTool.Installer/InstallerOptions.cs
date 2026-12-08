using System.IO;

namespace OpenMathTool.Installer;

public enum InstallerMode
{
    Install,
    Uninstall
}

public sealed class InstallerOptions
{
    // Default GUID; kept in sync with OpenMathTool.WordAddin COM class GUID.
    public const string DefaultAddinGuid = "{8F4A2E10-7C3B-4D9A-9E51-2B6C4D8E0F12}";
    public const string AppVersion = "1.0.0";
    public const string Publisher = "Open Math Tool";
    public const string ProductName = "Open Math Tool";

    public InstallerMode Mode { get; set; } = InstallerMode.Install;
    public bool Silent { get; set; }
    public bool DryRun { get; set; }
    public bool ShowHelp { get; set; }
    public string InstallDirectory { get; set; } = GetDefaultInstallDirectory();
    public string? SourceDirectory { get; set; }
    public string AddinGuid { get; set; } = DefaultAddinGuid;
    public string ShortcutPath { get; set; } = GetDefaultShortcutPath();

    public static string GetDefaultInstallDirectory()
    {
        var localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        return Path.Combine(localAppData, "Programs", "OpenMathTool");
    }

    public static string GetDefaultShortcutPath()
    {
        var programs = Environment.GetFolderPath(Environment.SpecialFolder.Programs);
        return Path.Combine(programs, "Open Math Tool.lnk");
    }

    public static string NormalizeGuid(string guid)
    {
        if (!Guid.TryParse(guid, out var parsed))
        {
            throw new ArgumentException($"Invalid Add-in GUID: '{guid}'", nameof(guid));
        }

        return parsed.ToString("B").ToUpperInvariant();
    }

    public static InstallerOptions ParseArgs(string[] args, string? executablePath = null)
    {
        var options = new InstallerOptions();

        var exeName = Path.GetFileNameWithoutExtension(
            executablePath ?? Environment.ProcessPath ?? string.Empty);
        if (exeName.Contains("uninstall", StringComparison.OrdinalIgnoreCase))
        {
            options.Mode = InstallerMode.Uninstall;
        }

        for (var i = 0; i < args.Length; i++)
        {
            var arg = args[i];
            switch (arg.ToLowerInvariant())
            {
                case "--uninstall":
                case "-u":
                case "/uninstall":
                    options.Mode = InstallerMode.Uninstall;
                    break;
                case "--silent":
                case "-s":
                case "/s":
                case "/quiet":
                    options.Silent = true;
                    break;
                case "--dry-run":
                    options.DryRun = true;
                    break;
                case "--help":
                case "-h":
                case "/?":
                    options.ShowHelp = true;
                    break;
                case "--install-dir":
                case "-d":
                    if (i + 1 >= args.Length)
                        throw new ArgumentException("Missing value for --install-dir");
                    options.InstallDirectory = Path.GetFullPath(args[++i]);
                    break;
                case "--source":
                    if (i + 1 >= args.Length)
                        throw new ArgumentException("Missing value for --source");
                    options.SourceDirectory = Path.GetFullPath(args[++i]);
                    break;
                case "--addin-guid":
                    if (i + 1 >= args.Length)
                        throw new ArgumentException("Missing value for --addin-guid");
                    options.AddinGuid = NormalizeGuid(args[++i]);
                    break;
                case "--shortcut-path":
                    if (i + 1 >= args.Length)
                        throw new ArgumentException("Missing value for --shortcut-path");
                    options.ShortcutPath = Path.GetFullPath(args[++i]);
                    break;
            }
        }

        options.AddinGuid = NormalizeGuid(options.AddinGuid);
        return options;
    }

    public static string GetHelpText() =>
        """
        OpenMathTool Installer & Uninstaller

        Usage:
          OpenMathTool-Setup.exe [options]

        Options:
          --uninstall, -u          Uninstall OpenMathTool (also triggered if named *Uninstall.exe)
          --silent, -s             Run without GUI prompts
          --install-dir <path>     Target installation directory (default: %LocalAppData%\Programs\OpenMathTool)
          --source <path>          Source directory containing App/ and WordAddin/ build outputs
          --addin-guid <guid>      Override COM Add-in CLSID GUID
          --shortcut-path <path>   Override Start Menu .lnk path
          --dry-run                Simulate install/uninstall without modifying files or registry
          --help, -h               Show this help text
        """;
}
