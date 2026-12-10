namespace AmbientesHub.Models;

/// <summary>
/// Representa um atalho útil do portal SharePoint exibido na aba Links Úteis.
/// </summary>
public sealed record UsefulLinkItem(
    string Title,
    string Url,
    string Category,
    string Description,
    string Icon,
    string AccentColor = "#38bdf8")
{
    /// <summary>
    /// Exibe o host/domínio principal da URL para leitura rápida no card.
    /// </summary>
    public string HostDisplay =>
        Uri.TryCreate(Url, UriKind.Absolute, out var uri) ? uri.Host : Url;
}
