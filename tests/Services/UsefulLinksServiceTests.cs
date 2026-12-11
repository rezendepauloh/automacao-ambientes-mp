using AmbientesHub.Models;
using AmbientesHub.Services;
using Xunit;

namespace AmbientesHub.Tests.Services;

public class UsefulLinksServiceTests
{
    [Fact]
    public void GetLinks_ReturnsAllDefaultLinks_WithValidHttpUrls()
    {
        var service = new UsefulLinksService();
        var links = service.GetLinks();

        Assert.Equal(27, links.Count);
        Assert.Contains(links, l => l.Title == "Sistema Bancada");
        Assert.Equal(4, UsefulLinksService.FilterLinks(links, null, "Microsoft 365").Count);
        Assert.Equal(3, UsefulLinksService.FilterLinks(links, null, "SIMP").Count);
        Assert.Equal(6, UsefulLinksService.FilterLinks(links, null, "Planilhas").Count);
        Assert.Single(UsefulLinksService.FilterLinks(links, null, "Licitações & Contratos"));
        Assert.All(links, link =>
        {
            Assert.False(string.IsNullOrWhiteSpace(link.Title));
            Assert.False(string.IsNullOrWhiteSpace(link.Category));
            Assert.False(string.IsNullOrWhiteSpace(link.Description));
            Assert.False(string.IsNullOrWhiteSpace(link.Icon));
            Assert.True(InputValidator.IsSafeHttpUrl(link.Url), $"URL inválida no catálogo: {link.Url}");
            Assert.False(string.IsNullOrWhiteSpace(link.HostDisplay));
        });
    }

    [Fact]
    public void GetLinks_ContainsAbsoluteSharePointUrlForFaqs()
    {
        var service = new UsefulLinksService();
        var faq = Assert.Single(service.GetLinks(), l => l.Title == "Links para FAQs");

        Assert.Equal("https://ministeriopublicoms.sharepoint.com/sites/dit-manutencao/SitePages/Links-para-FAQs.aspx", faq.Url);
        Assert.Equal("ministeriopublicoms.sharepoint.com", faq.HostDisplay);
    }

    [Fact]
    public void FilterLinks_FiltersByQueryAndCategory()
    {
        var service = new UsefulLinksService();
        var all = service.GetLinks();

        var byQuery = UsefulLinksService.FilterLinks(all, "otrs");
        Assert.Single(byQuery);
        Assert.Equal("Fila Manutenção OTRS", byQuery[0].Title);

        var byCategory = UsefulLinksService.FilterLinks(all, null, "Fornecedores");
        Assert.Equal(2, byCategory.Count);
        Assert.Contains(byCategory, l => l.Title == "Chamado Lettel");
        Assert.Contains(byCategory, l => l.Title == "Chamado Vett");

        var allCategory = UsefulLinksService.FilterLinks(all, "", "Todas");
        Assert.Equal(all.Count, allCategory.Count);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("javascript:alert(1)")]
    [InlineData("file:///C:/Windows/win.ini")]
    [InlineData("cmd.exe /c calc")]
    public void OpenLinkInFirefox_RejectsUnsafeUrls_FailClosed(string? unsafeUrl)
    {
        var service = new UsefulLinksService();

        bool opened = service.OpenLinkInFirefox(unsafeUrl);

        Assert.False(opened);
    }

    [Fact]
    public void UsefulLinkItem_HostDisplay_ExtractsHostCorrectly()
    {
        var item = new UsefulLinkItem(
            "Teste",
            "https://monitoramento.mpms.mp.br/zabbix",
            "Infraestrutura",
            "Descrição",
            "📡");

        Assert.Equal("monitoramento.mpms.mp.br", item.HostDisplay);
    }
}
