using System.IO;
using System.IO.Compression;
using System.Reflection;

namespace OpenMathTool.Installer;

public sealed record PayloadLocations(
    string? AppDirectory,
    string? WordAddinDirectory,
    string? ExtractedTempRoot = null) : IDisposable
{
    public void Dispose()
    {
        if (!string.IsNullOrEmpty(ExtractedTempRoot) && Directory.Exists(ExtractedTempRoot))
        {
            try
            {
                Directory.Delete(ExtractedTempRoot, recursive: true);
            }
            catch
            {
                // Best-effort cleanup of temp extracted payload
            }
        }
    }
}

public static class PayloadLocator
{
    public static PayloadLocations Locate(string? explicitSourceDir = null)
    {
        // 1. Explicit --source directory
        if (!string.IsNullOrWhiteSpace(explicitSourceDir))
        {
            var resolved = ProbePair(explicitSourceDir);
            if (resolved is not null)
                return resolved;

            throw new DirectoryNotFoundException(
                $"Could not find App and WordAddin payloads in source directory '{explicitSourceDir}'.");
        }

        // 2. Embedded payload.zip resource (if bundled for standalone distribution)
        var embedded = TryExtractEmbeddedPayload();
        if (embedded is not null)
            return embedded;

        // 3. Adjacent App/ and WordAddin/ next to installer executable
        var adjacent = ProbePair(AppContext.BaseDirectory);
        if (adjacent is not null)
            return adjacent;

        // 4. Repository build outputs (walk up from BaseDirectory or CurrentDirectory)
        var repoRoot = FindRepoRoot(AppContext.BaseDirectory) ?? FindRepoRoot(Environment.CurrentDirectory);
        if (repoRoot is not null)
        {
            var appDir = FindBuildOutput(Path.Combine(repoRoot, "src", "OpenMathTool.App", "bin"), "OpenMathTool.App.dll");
            var addinDir = FindBuildOutput(Path.Combine(repoRoot, "src", "OpenMathTool.WordAddin", "bin"), "OpenMathTool.WordAddin.comhost.dll")
                ?? FindBuildOutput(Path.Combine(repoRoot, "src", "OpenMathTool.WordAddin", "bin"), "OpenMathTool.WordAddin.dll");

            if (appDir is not null || addinDir is not null)
            {
                return new PayloadLocations(appDir, addinDir);
            }
        }

        return new PayloadLocations(null, null);
    }

    private static PayloadLocations? ProbePair(string root)
    {
        if (!Directory.Exists(root))
            return null;

        var appSub = Path.Combine(root, "App");
        var addinSub = Path.Combine(root, "WordAddin");
        if (Directory.Exists(appSub) && Directory.Exists(addinSub))
        {
            return new PayloadLocations(appSub, addinSub);
        }

        // Flat directory containing both outputs
        if (File.Exists(Path.Combine(root, "OpenMathTool.App.exe")) ||
            File.Exists(Path.Combine(root, "OpenMathTool.WordAddin.comhost.dll")))
        {
            return new PayloadLocations(root, root);
        }

        return null;
    }

    private static PayloadLocations? TryExtractEmbeddedPayload()
    {
        var assembly = Assembly.GetExecutingAssembly();
        var resourceName = assembly.GetManifestResourceNames()
            .FirstOrDefault(n => n.EndsWith("payload.zip", StringComparison.OrdinalIgnoreCase));
        if (resourceName is null)
            return null;

        using var stream = assembly.GetManifestResourceStream(resourceName);
        if (stream is null)
            return null;

        var tempDir = Path.Combine(Path.GetTempPath(), $"OpenMathTool-Setup-{Guid.NewGuid():N}");
        Directory.CreateDirectory(tempDir);
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read);
        archive.ExtractToDirectory(tempDir, overwriteFiles: true);

        var probed = ProbePair(tempDir);
        return probed is not null
            ? probed with { ExtractedTempRoot = tempDir }
            : new PayloadLocations(tempDir, tempDir, tempDir);
    }

    private static string? FindRepoRoot(string startDir)
    {
        var dir = new DirectoryInfo(startDir);
        while (dir is not null)
        {
            if (Directory.Exists(Path.Combine(dir.FullName, "src")) &&
                (File.Exists(Path.Combine(dir.FullName, ".gitignore")) ||
                 Directory.Exists(Path.Combine(dir.FullName, ".git"))))
            {
                return dir.FullName;
            }
            dir = dir.Parent;
        }
        return null;
    }

    private static string? FindBuildOutput(string binRoot, string markerFile)
    {
        if (!Directory.Exists(binRoot))
            return null;

        // Prefer Release over Debug, and publish/ over regular bin
        foreach (var config in new[] { "Release", "Debug" })
        {
            var configDir = Path.Combine(binRoot, config);
            if (!Directory.Exists(configDir))
                continue;

            var match = Directory.EnumerateFiles(configDir, markerFile, SearchOption.AllDirectories)
                .OrderByDescending(p => p.Contains("publish", StringComparison.OrdinalIgnoreCase))
                .ThenByDescending(File.GetLastWriteTimeUtc)
                .FirstOrDefault();

            if (match is not null)
                return Path.GetDirectoryName(match);
        }

        return null;
    }
}
