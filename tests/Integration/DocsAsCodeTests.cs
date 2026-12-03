using System.IO;
using System.Text.RegularExpressions;
using AmbientesHub.Services;
using AmbientesHub.Tests.Helpers;
using Xunit;

namespace AmbientesHub.Tests.Integration;

/// <summary>
/// Barreira automática de governança "Docs as Code":
/// 1. Nenhum arquivo em Docs/ pode ficar órfão (deve estar indexado em Docs/README.md e README.md).
/// 2. Todos os módulos de código (Models, Services, Views, Controls) devem constar no README.md
///    e todos os arquivos de teste (tests/) devem constar em Docs/guias/suite_testes_automatizados.md.
/// 3. Nenhum link Markdown relativo quebrado em README.md, AGENTS.md ou Docs/**/*.md.
/// 4. Todo arquivo .md em Docs/ deve possuir um título # H1 válido.
/// 5. Toda variável de ambiente lida via ConfigService no código deve estar documentada em .env.example.
/// 6. Toda referência &lt;!-- doc-ref: caminho/arquivo::simbolo --&gt; deve apontar para arquivo e símbolo reais.
/// 7. Toda flag CLI (--flag) do executável principal deve estar documentada no README.md.
/// </summary>
public class DocsAsCodeTests
{
    private static readonly Regex FencedCodeBlockRx = new(@"```.*?```", RegexOptions.Singleline | RegexOptions.Compiled);
    private static readonly Regex InlineCodeRx = new(@"`[^`]+`", RegexOptions.Compiled);
    private static readonly Regex MarkdownLinkRx = new(@"!?\[[^\]]*\]\(([^)]+)\)", RegexOptions.Compiled);
    private static readonly Regex H1TitleRx = new(@"^#\s+\S+", RegexOptions.Multiline | RegexOptions.Compiled);
    private static readonly Regex DocRefRx = new(@"<!--\s*doc-ref:\s*([^:\s]+)::([A-Za-z0-9_.\-]+)\s*-->", RegexOptions.Compiled);
    private static readonly Regex ConfigGetRx = new(@"ConfigService\.(?:Get|GetRecommendedDefault)\s*\(\s*""([A-Z][A-Z0-9_]+)""", RegexOptions.Compiled);

    private static IReadOnlyList<string> GetDocsMarkdownFiles()
    {
        return RepoLocator.TrackedFiles()
            .Where(f => f.StartsWith("Docs/", StringComparison.OrdinalIgnoreCase) &&
                        f.EndsWith(".md", StringComparison.OrdinalIgnoreCase))
            .OrderBy(f => f, StringComparer.OrdinalIgnoreCase)
            .ToList();
    }

    private static IReadOnlyList<string> GetAllGovernedMarkdownFiles()
    {
        var files = new List<string> { "README.md", "AGENTS.md" };
        files.AddRange(GetDocsMarkdownFiles());
        return files.Distinct(StringComparer.OrdinalIgnoreCase).ToList();
    }

    [Fact]
    public void AllDocsFiles_AreIndexedInDocsReadmeAndRootReadme()
    {
        string docsReadme = File.ReadAllText(RepoLocator.FullPath("Docs/README.md"));
        string rootReadme = File.ReadAllText(RepoLocator.FullPath("README.md"));

        var orphans = new List<string>();
        foreach (string doc in GetDocsMarkdownFiles())
        {
            if (doc.Equals("Docs/README.md", StringComparison.OrdinalIgnoreCase))
                continue;

            string relFromDocs = doc["Docs/".Length..];
            string fileName = Path.GetFileName(doc);

            if (!docsReadme.Contains(relFromDocs, StringComparison.OrdinalIgnoreCase) &&
                !docsReadme.Contains(fileName, StringComparison.OrdinalIgnoreCase))
            {
                orphans.Add($"{doc} não está indexado em Docs/README.md");
            }

            if (!rootReadme.Contains(doc, StringComparison.OrdinalIgnoreCase) &&
                !rootReadme.Contains(fileName, StringComparison.OrdinalIgnoreCase))
            {
                orphans.Add($"{doc} não está indexado em README.md");
            }
        }

        Assert.True(orphans.Count == 0, "Arquivos órfãos em Docs/:\n" + string.Join("\n", orphans));
    }

    [Fact]
    public void AllCodeModulesAndTestFiles_AreDocumentedInIndexes()
    {
        string rootReadme = File.ReadAllText(RepoLocator.FullPath("README.md"));
        string testsGuide = File.ReadAllText(RepoLocator.FullPath("Docs/guias/suite_testes_automatizados.md"));
        var tracked = RepoLocator.TrackedFiles();

        var missing = new List<string>();

        foreach (string rel in tracked)
        {
            bool isModelOrServiceOrControl =
                (rel.StartsWith("AmbientesHub/Models/", StringComparison.OrdinalIgnoreCase) ||
                 rel.StartsWith("AmbientesHub/Services/", StringComparison.OrdinalIgnoreCase) ||
                 rel.StartsWith("AmbientesHub/Controls/", StringComparison.OrdinalIgnoreCase)) &&
                rel.EndsWith(".cs", StringComparison.OrdinalIgnoreCase);

            bool isView =
                rel.StartsWith("AmbientesHub/Views/", StringComparison.OrdinalIgnoreCase) &&
                rel.EndsWith(".xaml", StringComparison.OrdinalIgnoreCase);

            if (isModelOrServiceOrControl || isView)
            {
                string fileName = Path.GetFileName(rel);
                if (!rootReadme.Contains(fileName, StringComparison.OrdinalIgnoreCase))
                {
                    missing.Add($"{rel} não está listado em README.md");
                }
            }

            if (rel.StartsWith("tests/", StringComparison.OrdinalIgnoreCase) &&
                rel.EndsWith(".cs", StringComparison.OrdinalIgnoreCase))
            {
                string fileName = Path.GetFileName(rel);
                if (!testsGuide.Contains(fileName, StringComparison.OrdinalIgnoreCase))
                {
                    missing.Add($"{rel} não está listado em Docs/guias/suite_testes_automatizados.md");
                }
            }
        }

        Assert.True(missing.Count == 0, "Módulos ou testes não documentados:\n" + string.Join("\n", missing));
    }

    [Fact]
    public void AllGovernedMarkdownFiles_HaveNoBrokenRelativeLinks()
    {
        var broken = new List<string>();
        string[] ignoredPrefixes = ["http://", "https://", "mailto:", "#", "file://"];
        string[] ignoredRuntimeSegments = ["Credenciais/", "logs/", "temp/", "bin/", "obj/"];

        foreach (string mdRel in GetAllGovernedMarkdownFiles())
        {
            string fullPath = RepoLocator.FullPath(mdRel);
            if (!File.Exists(fullPath)) continue;

            string content = File.ReadAllText(fullPath);
            string stripped = InlineCodeRx.Replace(FencedCodeBlockRx.Replace(content, string.Empty), string.Empty);
            string baseDir = Path.GetDirectoryName(fullPath) ?? RepoLocator.Root;

            foreach (Match m in MarkdownLinkRx.Matches(stripped))
            {
                string raw = m.Groups[1].Value.Trim();
                if (string.IsNullOrEmpty(raw) || ignoredPrefixes.Any(p => raw.StartsWith(p, StringComparison.OrdinalIgnoreCase)))
                    continue;

                string target = raw.Split('#')[0].Split('?')[0].Trim();
                if (string.IsNullOrEmpty(target))
                    continue;

                if (ignoredRuntimeSegments.Any(seg => target.Contains(seg, StringComparison.OrdinalIgnoreCase)))
                    continue;

                string resolved = target.StartsWith('/')
                    ? RepoLocator.FullPath(target.TrimStart('/'))
                    : Path.GetFullPath(Path.Combine(baseDir, target.Replace('/', Path.DirectorySeparatorChar)));

                if (!File.Exists(resolved) && !Directory.Exists(resolved))
                {
                    broken.Add($"{mdRel}: link quebrado ({raw})");
                }
            }
        }

        Assert.True(broken.Count == 0, "Links Markdown relativos quebrados:\n" + string.Join("\n", broken));
    }

    [Fact]
    public void AllDocsMarkdownFiles_HaveValidH1Heading()
    {
        var invalid = new List<string>();
        foreach (string doc in GetDocsMarkdownFiles())
        {
            string content = File.ReadAllText(RepoLocator.FullPath(doc));
            if (!H1TitleRx.IsMatch(content))
            {
                invalid.Add($"{doc} não possui título '# H1' válido");
            }
        }

        Assert.True(invalid.Count == 0, "Arquivos Docs/ sem título H1:\n" + string.Join("\n", invalid));
    }

    [Fact]
    public void AllConfigEnvKeysReadInCode_AreDocumentedInEnvExample()
    {
        string envExamplePath = RepoLocator.FullPath(".env.example");
        var definedKeys = File.ReadAllLines(envExamplePath)
            .Select(l => l.Trim())
            .Where(l => !string.IsNullOrEmpty(l) && !l.StartsWith('#') && l.Contains('='))
            .Select(l => l[..l.IndexOf('=')].Trim())
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        var missing = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string rel in RepoLocator.TrackedFiles())
        {
            if (!rel.StartsWith("AmbientesHub/", StringComparison.OrdinalIgnoreCase) ||
                !rel.EndsWith(".cs", StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            string content = File.ReadAllText(RepoLocator.FullPath(rel));
            foreach (Match m in ConfigGetRx.Matches(content))
            {
                string key = m.Groups[1].Value;
                if (!definedKeys.Contains(key))
                {
                    missing.Add($"{key} (lida em {rel})");
                }
            }
        }

        Assert.True(missing.Count == 0, "Variáveis de ambiente ausentes em .env.example:\n" + string.Join("\n", missing.OrderBy(x => x)));
    }

    [Fact]
    public void AllDocRefComments_PointToExistingFilesAndSymbols()
    {
        var failures = new List<string>();
        int totalRefs = 0;

        foreach (string mdRel in GetAllGovernedMarkdownFiles())
        {
            string fullPath = RepoLocator.FullPath(mdRel);
            if (!File.Exists(fullPath)) continue;

            string content = File.ReadAllText(fullPath);
            string stripped = InlineCodeRx.Replace(FencedCodeBlockRx.Replace(content, string.Empty), string.Empty);
            foreach (Match m in DocRefRx.Matches(stripped))
            {
                totalRefs++;
                string targetRel = m.Groups[1].Value.Trim();
                string symbol = m.Groups[2].Value.Trim();
                string targetFull = RepoLocator.FullPath(targetRel);

                if (!File.Exists(targetFull))
                {
                    failures.Add($"{mdRel}: doc-ref aponta para arquivo inexistente '{targetRel}'");
                    continue;
                }

                string code = File.ReadAllText(targetFull);
                if (!SymbolExistsInCode(code, symbol))
                {
                    failures.Add($"{mdRel}: símbolo '{symbol}' não encontrado em '{targetRel}'");
                }
            }
        }

        Assert.True(totalRefs > 0, "Nenhuma referência <!-- doc-ref: arquivo::simbolo --> encontrada em Docs/.");
        Assert.True(failures.Count == 0, "Referências doc-ref inválidas:\n" + string.Join("\n", failures));
    }

    [Fact]
    public void AllMainCliFlags_AreDocumentedInRootReadme()
    {
        string rootReadme = File.ReadAllText(RepoLocator.FullPath("README.md"));
        string jumpFlag = TaskbarJumpListService.JumpArgPrefix.TrimEnd('=');

        Assert.Contains(jumpFlag, rootReadme, StringComparison.OrdinalIgnoreCase);
    }

    private static bool SymbolExistsInCode(string code, string symbol)
    {
        string escaped = Regex.Escape(symbol);
        // Suporta declarações C# (class, struct, record, interface, enum, método, propriedade, constante),
        // Python (def, class), Rust (fn, struct, enum, trait) e Bash/PS1 (function).
        var pattern = new Regex(
            $@"\b(?:class|struct|record|interface|enum|def|fn|trait|function)\s+{escaped}\b" +
            $@"|\b{escaped}\s*(?:<[^>]+>)?\s*\(" +
            $@"|\b(?:const|readonly|static|public|internal|private|protected)\s+[^;\r\n]*\b{escaped}\b",
            RegexOptions.Compiled);

        return pattern.IsMatch(code);
    }
}
