using AmbientesHub.Models;

namespace AmbientesHub.Services;

/// <summary>
/// Catálogo e abertura de links úteis operacionais do SharePoint no Firefox.
/// </summary>
public class UsefulLinksService
{
    private readonly BrowserLauncherService _browserLauncher;

    public UsefulLinksService(BrowserLauncherService? browserLauncher = null)
    {
        _browserLauncher = browserLauncher ?? new BrowserLauncherService();
    }

    private static readonly IReadOnlyList<UsefulLinkItem> DefaultLinks =
    [
        new(
            Title: "Plantão STI",
            Url: "https://www.mpms.mp.br/plantao-sti",
            Category: "Plantão & Operação",
            Description: "Escala e informações oficiais do plantão da STI.",
            Icon: "🚨",
            AccentColor: "#f59e0b"),
        new(
            Title: "Fila Manutenção OTRS",
            Url: "https://central.mpms.mp.br/otrs/index.pl?Action=AgentTicketQueue%3bQueueID=11%3bView=Small%3bFilter=Unlocked",
            Category: "Chamados & Suporte",
            Description: "Fila de chamados desbloqueados da Manutenção no OTRS.",
            Icon: "🎫",
            AccentColor: "#38bdf8"),
        new(
            Title: "CitSmart - Fila Nova",
            Url: "https://suporte.mpms.mp.br/inbox/lowcode/form/copilot_novo/default",
            Category: "Chamados & Suporte",
            Description: "Caixa de entrada da nova fila de atendimento CitSmart.",
            Icon: "📥",
            AccentColor: "#38bdf8"),
        new(
            Title: "Planner DIT",
            Url: "https://planner.cloud.microsoft/webui/mytasks/assignedtome/view/grid?tid=e8949d1d-35d8-4fd2-9395-a6b6ee1fc1f5",
            Category: "Gestão & Tarefas",
            Description: "Quadro de tarefas atribuídas no Microsoft Planner da DIT.",
            Icon: "📋",
            AccentColor: "#a78bfa"),
        new(
            Title: "Links para FAQs",
            Url: "https://ministeriopublicoms.sharepoint.com/sites/dit-manutencao/SitePages/Links-para-FAQs.aspx",
            Category: "Conhecimento",
            Description: "Página do SharePoint com índice de FAQs da Manutenção.",
            Icon: "📚",
            AccentColor: "#34d399"),
        new(
            Title: "OXE - Telefones e Ramais",
            Url: "https://10.12.32.30/#/login",
            Category: "Infraestrutura & Rede",
            Description: "Console web da central telefônica Alcatel OXE.",
            Icon: "☎️",
            AccentColor: "#fb7185"),
        new(
            Title: "Monitoramento",
            Url: "https://monitoramento.mpms.mp.br/",
            Category: "Infraestrutura & Rede",
            Description: "Painel Zabbix de monitoramento de links, hosts e ativos.",
            Icon: "📡",
            AccentColor: "#fb7185"),
        new(
            Title: "Sistema OKR",
            Url: "https://apps.powerapps.com/play/e/default-e8949d1d-35d8-4fd2-9395-a6b6ee1fc1f5/a/7f2db99b-61c6-40cf-9499-1f19079385d4?tenantId=e8949d1d-35d8-4fd2-9395-a6b6ee1fc1f5",
            Category: "Gestão & Tarefas",
            Description: "Aplicativo PowerApps de acompanhamento de OKRs.",
            Icon: "🎯",
            AccentColor: "#a78bfa"),
        new(
            Title: "Chamado Lettel",
            Url: "https://qualitor.lettel.com.br/qualitor/loginUsuario.php?cdlingua=",
            Category: "Fornecedores",
            Description: "Portal Qualitor para abertura e acompanhamento de chamados Lettel.",
            Icon: "🛠️",
            AccentColor: "#f97316"),
        new(
            Title: "Chamado Vett",
            Url: "https://portal.vett.com.br/auth/login",
            Category: "Fornecedores",
            Description: "Portal de suporte e chamados técnicos da Vett.",
            Icon: "🔧",
            AccentColor: "#f97316"),
        new(
            Title: "Teams",
            Url: "https://teams.cloud.microsoft/",
            Category: "Microsoft 365",
            Description: "Microsoft Teams web para chat, reuniões e colaboração.",
            Icon: "💬",
            AccentColor: "#818cf8"),
        new(
            Title: "Email",
            Url: "https://outlook.cloud.microsoft/mail/",
            Category: "Microsoft 365",
            Description: "Caixa de entrada do Outlook Web corporativo.",
            Icon: "📧",
            AccentColor: "#818cf8"),
        new(
            Title: "Calendário",
            Url: "https://outlook.cloud.microsoft/calendar/view/month",
            Category: "Microsoft 365",
            Description: "Agenda mensal e compromissos no Outlook Web.",
            Icon: "📅",
            AccentColor: "#818cf8"),
        new(
            Title: "OneDrive",
            Url: "https://ministeriopublicoms-my.sharepoint.com/?source=waffle",
            Category: "Microsoft 365",
            Description: "Armazenamento em nuvem e arquivos pessoais no OneDrive.",
            Icon: "☁️",
            AccentColor: "#818cf8"),
        new(
            Title: "LogMeIn Rescue",
            Url: "https://secure.logmeinrescue.com/Account/Login?_ga=2.162131516.1227641435.1585865074-235172584.1585865074",
            Category: "Chamados & Suporte",
            Description: "Ferramenta de acesso e suporte remoto LogMeIn Rescue.",
            Icon: "🖥️",
            AccentColor: "#38bdf8"),
        new(
            Title: "Portal Nacional de Contratações Públicas",
            Url: "https://pncp.gov.br/app/atas?q=headset&pagina=1",
            Category: "Licitações & Contratos",
            Description: "Consulta de atas, licitações e contratações públicas no PNCP.",
            Icon: "📑",
            AccentColor: "#eab308"),
        new(
            Title: "PaperCut Admin",
            Url: "http://impressora.mpms.mp.br:9191/app",
            Category: "Infraestrutura & Rede",
            Description: "Painel administrativo do servidor de impressão PaperCut.",
            Icon: "🖨️",
            AccentColor: "#fb7185"),
        new(
            Title: "SIMP",
            Url: "http://simp.mpms.mp.br/simp/",
            Category: "SIMP",
            Description: "Sistema Integrado do Ministério Público (SIMP).",
            Icon: "⚖️",
            AccentColor: "#2dd4bf"),
        new(
            Title: "SPO",
            Url: "https://simp.mpms.mp.br/simp/#!spo",
            Category: "SIMP",
            Description: "Módulo SPO integrado ao SIMP.",
            Icon: "📂",
            AccentColor: "#2dd4bf"),
        new(
            Title: "Portal de Serviços MPMS",
            Url: "https://portaldeservicos.mpms.mp.br/portalservicos/servlet/main",
            Category: "SIMP",
            Description: "Portal de Serviços corporativo do MPMS.",
            Icon: "🏛️",
            AccentColor: "#2dd4bf"),
        new(
            Title: "Print Servers.xlsx",
            Url: "https://ministeriopublicoms.sharepoint.com/:x:/s/DIT/ESEwoRADADtLjoJGHxKserwB1GlDtL-Rpb2HUxxeutPIrQ?e=JIHhCg",
            Category: "Planilhas",
            Description: "Planilha de controle de servidores de impressão (Print Servers).",
            Icon: "📊",
            AccentColor: "#22c55e"),
        new(
            Title: "Previsão de Férias-Manutencao.xlsx",
            Url: "https://ministeriopublicoms.sharepoint.com/:x:/r/sites/dit-manutencao/_layouts/15/Doc.aspx?sourcedoc=%7BE197F2AD-7143-4E92-A56B-B049D930E4C5%7D&file=Previs%C3%A3o%20de%20F%C3%A9rias-Manutencao.xlsx&action=default&mobileredirect=true&DefaultItemOpen=1",
            Category: "Planilhas",
            Description: "Planilha de previsão de férias da equipe de Manutenção.",
            Icon: "📊",
            AccentColor: "#22c55e"),
        new(
            Title: "ESCALA PARA O PERIODO DA MANHÃ.xlsx",
            Url: "https://ministeriopublicoms.sharepoint.com/:x:/s/DIT/EdhJA61Nq41LorRyJ0Ld9sYBICxIa2oUTfOvUiunxHLmjw?e=A6grDw",
            Category: "Planilhas",
            Description: "Escala de atendimento para o período da manhã.",
            Icon: "📊",
            AccentColor: "#22c55e"),
        new(
            Title: "Indicação para atuar como fiscal.xlsx",
            Url: "https://ministeriopublicoms.sharepoint.com/:x:/r/sites/dit-manutencao/_layouts/15/Doc.aspx?sourcedoc=%7BC8CABDBE-2C90-43EB-87A8-3A0ADE70265F%7D&file=Indica%C3%A7%C3%A3o%20para%20atuar%20como%20fiscal.xlsx&action=default&mobileredirect=true&wdsle=0",
            Category: "Planilhas",
            Description: "Controle de indicações para atuação como fiscal de contrato.",
            Icon: "📊",
            AccentColor: "#22c55e"),
        new(
            Title: "HDs e Máquinas para doação.xlsx",
            Url: "https://ministeriopublicoms.sharepoint.com/:x:/r/sites/dit-manutencao/_layouts/15/Doc.aspx?sourcedoc=%7B2B772445-90A9-4505-B269-97A99BEF9FA9%7D&file=HDs%20e%20M%C3%A1quinas%20para%20doa%C3%A7%C3%A3o.xlsx&action=default&mobileredirect=true",
            Category: "Planilhas",
            Description: "Inventário de HDs e máquinas separadas para doação.",
            Icon: "📊",
            AccentColor: "#22c55e"),
        new(
            Title: "Planilha de Viagens.xlsx",
            Url: "https://ministeriopublicoms.sharepoint.com/:x:/r/sites/dit-manutencao/_layouts/15/Doc.aspx?sourcedoc=%7B4478A250-9FBA-4894-BF51-4D04E4F16EAF%7D&file=Planilha%20de%20Viagens.xlsx&action=default&mobileredirect=true&wdwpf=c",
            Category: "Planilhas",
            Description: "Registro e planejamento de viagens técnicas da equipe.",
            Icon: "📊",
            AccentColor: "#22c55e")
    ];

    public IReadOnlyList<UsefulLinkItem> GetLinks()
    {
        string bancadaUrl = ConfigService.UrlBancadaLocal;
        if (!InputValidator.IsSafeHttpUrl(bancadaUrl))
        {
            bancadaUrl = ConfigService.GetRecommendedDefault("URL_BANCADA_LOCAL");
        }

        var list = new List<UsefulLinkItem>(DefaultLinks.Count + 1)
        {
            new(
                Title: "Sistema Bancada",
                Url: bancadaUrl,
                Category: "Plantão & Operação",
                Description: "Painel web da Bancada (configurado via URL_BANCADA_LOCAL no .env).",
                Icon: "🐳",
                AccentColor: "#f59e0b")
        };
        list.AddRange(DefaultLinks);
        return list;
    }

    public IReadOnlyList<string> GetCategories() =>
        GetLinks()
            .Select(l => l.Category)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToList();

    public static IReadOnlyList<UsefulLinkItem> FilterLinks(
        IEnumerable<UsefulLinkItem> links,
        string? query,
        string? category = null)
    {
        IEnumerable<UsefulLinkItem> result = links;

        if (!string.IsNullOrWhiteSpace(category) &&
            !category.Equals("Todas", StringComparison.OrdinalIgnoreCase))
        {
            result = result.Where(l => l.Category.Equals(category, StringComparison.OrdinalIgnoreCase));
        }

        if (!string.IsNullOrWhiteSpace(query))
        {
            string q = query.Trim();
            result = result.Where(l =>
                l.Title.Contains(q, StringComparison.OrdinalIgnoreCase) ||
                l.Description.Contains(q, StringComparison.OrdinalIgnoreCase) ||
                l.Category.Contains(q, StringComparison.OrdinalIgnoreCase) ||
                l.Url.Contains(q, StringComparison.OrdinalIgnoreCase));
        }

        return result.ToList();
    }

    /// <summary>
    /// Abre a URL validada no Firefox (nova aba se já estiver aberto).
    /// Retorna false em modo fail-closed se a URL não passar na whitelist HTTP/HTTPS.
    /// </summary>
    public bool OpenLinkInFirefox(string? url)
    {
        if (!InputValidator.IsSafeHttpUrl(url))
        {
            AppLoggerService.Warning(
                $"Tentativa de abrir link útil bloqueada (URL inválida): '{url}'.",
                nameof(UsefulLinksService));
            return false;
        }

        _browserLauncher.OpenUrlsInFirefox([url!]);
        return true;
    }
}
