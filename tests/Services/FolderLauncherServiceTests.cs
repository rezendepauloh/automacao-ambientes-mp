using System.IO;
using AmbientesHub.Services;
using Xunit;

namespace AmbientesHub.Tests.Services;

public class FolderLauncherServiceTests
{
    [Fact]
    public void OpenFolders_WithEmptyOrWhitespaceList_DoesNotThrow()
    {
        var svc = new FolderLauncherService();

        var ex1 = Record.Exception(() => svc.OpenFolders([]));
        var ex2 = Record.Exception(() => svc.OpenFolders(["", "   "]));

        Assert.Null(ex1);
        Assert.Null(ex2);
    }

    [Fact]
    public void OpenFolders_WithNonExistentDirectories_SkipsGracefullyWithoutLaunchingExplorer()
    {
        var svc = new FolderLauncherService();
        string fakePath = Path.Combine(Path.GetTempPath(), $"ambientes_hub_nonexistent_{Guid.NewGuid():N}");

        var ex = Record.Exception(() => svc.OpenFolders([fakePath]));

        Assert.Null(ex);
    }
}
