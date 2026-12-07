using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace OpenMathTool.Installer;

internal static class Program
{
    [DllImport("kernel32.dll")]
    private static extern bool AttachConsole(int dwProcessId);

    private const int AttachParentProcess = -1;

    [STAThread]
    private static int Main(string[] args)
    {
        InstallerOptions options;
        try
        {
            options = InstallerOptions.ParseArgs(args);
        }
        catch (Exception ex)
        {
            AttachConsole(AttachParentProcess);
            Console.Error.WriteLine($"Argument error: {ex.Message}");
            Console.Error.WriteLine(InstallerOptions.GetHelpText());
            return 1;
        }

        if (options.ShowHelp)
        {
            AttachConsole(AttachParentProcess);
            Console.WriteLine(InstallerOptions.GetHelpText());
            return 0;
        }

        if (options.Silent)
        {
            AttachConsole(AttachParentProcess);
            var engine = InstallerEngine.CreateDefault(options.DryRun);
            var progress = new Progress<InstallProgress>(p => Console.WriteLine($"[{p.Percentage,3}%] {p.Message}"));
            var result = options.Mode == InstallerMode.Uninstall
                ? engine.Uninstall(options, progress)
                : engine.Install(options, progress);

            if (!result.Success)
            {
                Console.Error.WriteLine($"Error: {result.Summary}");
                return 1;
            }

            Console.WriteLine(result.Summary);
            return 0;
        }

        ApplicationConfiguration.Initialize();
        Application.Run(new InstallerForm(options));
        return 0;
    }
}
