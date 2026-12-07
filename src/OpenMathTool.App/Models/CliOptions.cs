namespace OpenMathTool.App.Models;

public sealed class CliOptions
{
    public string? EditFile { get; init; }
    public string? OutFile { get; init; }
    public string Format { get; init; } = "omml";
    public string? ScreenshotPath { get; init; }
    public bool StartBlank { get; init; }
    public bool IsIpcEditMode => !string.IsNullOrWhiteSpace(EditFile) || !string.IsNullOrWhiteSpace(OutFile);

    public static CliOptions Parse(string[] args)
    {
        string? editFile = null;
        string? outFile = null;
        string format = "omml";
        string? screenshotPath = null;
        bool startBlank = false;

        for (int i = 0; i < args.Length; i++)
        {
            switch (args[i].ToLowerInvariant())
            {
                case "--edit-file" when i + 1 < args.Length:
                    editFile = args[++i];
                    break;
                case "--out-file" when i + 1 < args.Length:
                    outFile = args[++i];
                    break;
                case "--format" when i + 1 < args.Length:
                    format = args[++i].ToLowerInvariant();
                    break;
                case "--screenshot" when i + 1 < args.Length:
                    screenshotPath = args[++i];
                    break;
                case "--new":
                    startBlank = true;
                    break;
            }
        }

        return new CliOptions
        {
            EditFile = editFile,
            OutFile = outFile,
            Format = format,
            ScreenshotPath = screenshotPath,
            StartBlank = startBlank
        };
    }
}
