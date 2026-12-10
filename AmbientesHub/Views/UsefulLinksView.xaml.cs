using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using AmbientesHub.Models;
using AmbientesHub.Services;

namespace AmbientesHub.Views;

public partial class UsefulLinksView : UserControl
{
    private readonly UsefulLinksService _service = new();
    private IReadOnlyList<UsefulLinkItem> _allLinks = [];
    private bool _initialized;

    public UsefulLinksView()
    {
        InitializeComponent();
        Loaded += (_, _) => EnsureInitialized();
    }

    public void EnsureInitialized()
    {
        if (_initialized) return;
        _initialized = true;

        _allLinks = _service.GetLinks();

        var categories = new List<string> { "Todas" };
        categories.AddRange(_service.GetCategories());
        CmbCategory.ItemsSource = categories;
        CmbCategory.SelectedIndex = 0;

        ApplyFilter();
    }

    private void ApplyFilter()
    {
        if (!_initialized) return;

        string? query = TxtSearchLinks.Text;
        string? category = CmbCategory.SelectedItem as string;
        var filtered = UsefulLinksService.FilterLinks(_allLinks, query, category);

        ItemsUsefulLinks.ItemsSource = filtered;
        TxtLinksCount.Text = filtered.Count == 1 ? "🔗 1 link" : $"🔗 {filtered.Count} links";
        EmptyStatePanel.Visibility = filtered.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
    }

    private void TxtSearchLinks_TextChanged(object sender, TextChangedEventArgs e)
    {
        ApplyFilter();
    }

    private void CmbCategory_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        ApplyFilter();
    }

    private void LinkCard_MouseLeftButtonUp(object sender, MouseButtonEventArgs e)
    {
        if (sender is FrameworkElement fe && fe.Tag is UsefulLinkItem item)
        {
            _ = Task.Run(() => _service.OpenLinkInFirefox(item.Url));
        }
    }

    private void BtnCopyLink_Click(object sender, RoutedEventArgs e)
    {
        e.Handled = true;
        if (sender is FrameworkElement fe && fe.Tag is UsefulLinkItem item)
        {
            ClipboardHelper.Copy(item.Url);
            AppLoggerService.Info($"URL copiada para a área de transferência: {item.Title}", nameof(UsefulLinksView));
        }
    }
}
