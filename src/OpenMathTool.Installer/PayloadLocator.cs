using System.IO;
using System.IO.Compression;
using System.Reflection;

namespace OpenMathTool.Installer;

public sealed record PayloadLocations(
    string? AppDirectory,
    string? WordAddinDirectory,
    string? WordAddinX86Directory = null,
    string? WordAddinX64Directory = null,
    string? WordTemplatePath = null,
    string? ExtractedTempRoot = null) : IDisposable
{
    public bool HasAnyWordAddin =>
        WordAddinDirectory is not null ||
        WordAddinX86Directory is not null ||
        WordAddinX64Directory is not null;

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
            var addinBin = Path.Combine(repoRoot, "src", "OpenMathTool.WordAddin", "bin");

            var addinX86 = FindBuildOutput(addinBin, "OpenMathTool.WordAddin.comhost.dll", "win-x86");
            var addinX64 = FindBuildOutput(addinBin, "OpenMathTool.WordAddin.comhost.dll", "win-x64");
            var addinFlat = (addinX86 is null && addinX64 is null)
                ? (FindBuildOutput(addinBin, "OpenMathTool.WordAddin.comhost.dll")
                    ?? FindBuildOutput(addinBin, "OpenMathTool.WordAddin.dll"))
                : null;

            var templateFile = Path.Combine(repoRoot, "src", "OpenMathTool.WordTemplate", "OpenMathTool.dotm");
            var dotmPath = File.Exists(templateFile) ? templateFile : null;

            if (appDir is not null || addinX86 is not null || addinX64 is not null || addinFlat is not null || dotmPath is not null)
            {
                return new PayloadLocations(appDir, addinFlat, addinX86, addinX64, dotmPath);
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
        if (Directory.Exists(appSub) || Directory.Exists(addinSub))
        {
            var x86Sub = Path.Combine(addinSub, "x86");
            var x64Sub = Path.Combine(addinSub, "x64");
            var hasX86 = Directory.Exists(x86Sub);
            var hasX64 = Directory.Exists(x64Sub);
            var hasFlatAddin = Directory.Exists(addinSub) &&
                Directory.EnumerateFiles(addinSub, "*", SearchOption.TopDirectoryOnly).Any();

            var templateFile = Path.Combine(root, "WordTemplate", "OpenMathTool.dotm");
            var dotmPath = File.Exists(templateFile) ? templateFile : null;

            if (Directory.Exists(appSub) && (hasX86 || hasX64 || Directory.Exists(addinSub) || dotmPath is not null))
            {
                return new PayloadLocations(
                    AppDirectory: appSub,
                    WordAddinDirectory: hasFlatAddin ? addinSub : null,
                    WordAddinX86Directory: hasX86 ? x86Sub : null,
                    WordAddinX64Directory: hasX64 ? x64Sub : null,
                    WordTemplatePath: dotmPath);
            }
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
            : new PayloadLocations(tempDir, tempDir, ExtractedTempRoot: tempDir);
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

    private static string? FindBuildOutput(string binRoot, string markerFile, string? requiredRidSegment = null)
    {
        if (!Directory.Exists(binRoot))
            return null;

        foreach (var config in new[] { "Release", "Debug" })
        {
            var configDir = Path.Combine(binRoot, config);
            if (!Directory.Exists(configDir))
                continue;

            var candidates = Directory.EnumerateFiles(configDir, markerFile, SearchOption.AllDirectories);
            if (!string.IsNullOrEmpty(requiredRidSegment))
            {
                candidates = candidates.Where(p =>
                    p.Contains(Path.DirectorySeparatorChar + requiredRidSegment + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase) ||
                    p.Contains(Path.AltDirectorySeparatorChar + requiredRidSegment + Path.AltDirectorySeparatorChar, StringComparison.OrdinalIgnoreCase));
            }

            var match = candidates
                .OrderByDescending(p => p.Contains("publish", StringComparison.OrdinalIgnoreCase))
                .ThenByDescending(File.GetLastWriteTimeUtc)
                .FirstOrDefault();

            if (match is not null)
                return Path.GetDirectoryName(match);
        }

        return null;
    }
}
