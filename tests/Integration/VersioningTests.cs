using System.Diagnostics;
using System.IO;
using System.Text.RegularExpressions;
using Xunit;

namespace AmbientesHub.Tests.Integration;

/// <summary>
/// Valida a padronização de versionamento SemVer (VERSION), sincronização com o .csproj
/// e a exigência de atualização de VERSION quando há alterações funcionais no working tree.
/// </summary>
public class VersioningTests
{
    private static readonly Regex SemVerRx = new(@"^\d+\.\d+\.\d+$", RegexOptions.Compiled);

    private static string FindRepoRoot()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null)
        {
            if (File.Exists(Path.Combine(dir.FullName, "VERSION")) ||
                Directory.Exists(Path.Combine(dir.FullName, ".git")))
            {
                return dir.FullName;
            }

            dir = dir.Parent;
        }

        throw new DirectoryNotFoundException("Não foi possível localizar a raiz do repositório.");
    }

    [Fact]
    public void VersionFile_Exists_And_Follows_SemVer()
    {
        var root = FindRepoRoot();
        var versionPath = Path.Combine(root, "VERSION");

        Assert.True(File.Exists(versionPath), "Arquivo VERSION não encontrado na raiz do repositório.");

        var version = File.ReadAllText(versionPath).Trim();
        Assert.Matches(SemVerRx, version);
    }

    [Fact]
    public void Csproj_Syncs_Version_With_VersionFile()
    {
        var root = FindRepoRoot();
        var version = File.ReadAllText(Path.Combine(root, "VERSION")).Trim();
        var csprojPath = Path.Combine(root, "AmbientesHub", "AmbientesHub.csproj");

        Assert.True(File.Exists(csprojPath), "Arquivo AmbientesHub.csproj não encontrado.");

        var csprojContent = File.ReadAllText(csprojPath);
        var referencesVersionFile = csprojContent.Contains("<Version>", StringComparison.Ordinal) &&
                                    csprojContent.Contains("VERSION", StringComparison.Ordinal);
        var hasExactVersion = csprojContent.Contains($"<Version>{version}</Version>", StringComparison.Ordinal);

        Assert.True(
            referencesVersionFile || hasExactVersion,
            $"AmbientesHub.csproj deve ler VERSION dinamicamente ou estar sincronizado com '{version}'.");
    }

    [Fact]
    public void FunctionalChanges_In_WorkingTree_Require_VersionBump()
    {
        var root = FindRepoRoot();
        if (!Directory.Exists(Path.Combine(root, ".git")))
        {
            return;
        }

        var status = RunGit(root, "status --porcelain");
        if (string.IsNullOrWhiteSpace(status))
        {
            return;
        }

        var changedFiles = status
            .Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)
            .Select(line => line.Length > 3 ? line[3..].Trim() : string.Empty)
            .Where(path => !string.IsNullOrWhiteSpace(path))
            .ToList();

        var hasFunctionalChanges = changedFiles.Any(path =>
            path.StartsWith("AmbientesHub/", StringComparison.OrdinalIgnoreCase) &&
            (path.EndsWith(".cs", StringComparison.OrdinalIgnoreCase) ||
             path.EndsWith(".xaml", StringComparison.OrdinalIgnoreCase) ||
             path.EndsWith(".csproj", StringComparison.OrdinalIgnoreCase)));

        if (!hasFunctionalChanges)
        {
            return;
        }

        var versionChanged = changedFiles.Any(path =>
            string.Equals(path, "VERSION", StringComparison.OrdinalIgnoreCase));

        Assert.True(
            versionChanged,
            "Alterações funcionais em AmbientesHub/ no working tree exigem atualização correspondente no arquivo VERSION.");
    }

    private static string RunGit(string workingDirectory, string arguments)
    {
        try
        {
            var psi = new ProcessStartInfo("git", arguments)
            {
                WorkingDirectory = workingDirectory,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                UseShellExecute = false,
                CreateNoWindow = true
            };

            using var process = Process.Start(psi);
            if (process is null)
            {
                return string.Empty;
            }

            var output = process.StandardOutput.ReadToEnd();
            process.WaitForExit(5000);
            return process.ExitCode == 0 ? output : string.Empty;
        }
        catch
        {
            return string.Empty;
        }
    }
}
