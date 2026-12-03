using AmbientesHub.Services;
using Xunit;

namespace AmbientesHub.Tests.Unit;

public class HardwareMappingsTests
{
    [Theory]
    [InlineData(null, "N/D")]
    [InlineData("", "N/D")]
    [InlineData("   ", "N/D")]
    [InlineData("DELL INC.", "Dell")]
    [InlineData("hewlett-packard", "HP")]
    [InlineData("LENOVO", "Lenovo")]
    [InlineData("acme corp", "Acme Corp")]
    public void GetFriendlyManufacturer_NormalizesKnownAndUnknownNames(string? raw, string expected)
    {
        Assert.Equal(expected, HardwareMappings.GetFriendlyManufacturer(raw));
    }

    [Theory]
    [InlineData(null, "N/D")]
    [InlineData("", "N/D")]
    [InlineData("0x4B", "Kingston")]
    [InlineData("80AD", "Hynix")]
    [InlineData("0x802C", "Micron")]
    [InlineData("0xFFFF", "Desconhecido (0xFFFF)")]
    [InlineData("Corsair Vengeance", "Corsair Vengeance")]
    public void FormatRamManufacturer_ParsesJedecHexOrReturnsOriginal(string? raw, string expected)
    {
        Assert.Equal(expected, HardwareMappings.FormatRamManufacturer(raw));
    }

    [Theory]
    [InlineData(null, "N/D")]
    [InlineData("DEL", "Dell")]
    [InlineData("hwp", "HP")]
    [InlineData("GSM", "LG")]
    [InlineData("XYZ", "XYZ")]
    public void ConvertMonitorManufacturer_MapsKnownCodesOrFallsBack(string? code, string expected)
    {
        Assert.Equal(expected, HardwareMappings.ConvertMonitorManufacturer(code));
    }

    [Fact]
    public void ConvertVideoOutputTech_ReturnsUnknownForUnmappedCode()
    {
        string result = HardwareMappings.ConvertVideoOutputTech(99999);
        Assert.Contains("Desconhecido", result);
        Assert.Contains("99999", result);
    }

    [Theory]
    [InlineData(null, "N/D", "N/D")]
    [InlineData("CT500MX500SSD1", "Crucial", "MX500 SATA 500GB")]
    [InlineData("SAMSUNG MZVLQ256HAJD", "Samsung", "MZVLQ256HAJD")]
    [InlineData("KINGSTON SNV2S500G", "Kingston", "SNV2S500G")]
    [InlineData("ST2000DM008", "Seagate", "ST2000DM008")]
    [InlineData("GENERIC_SSD_128", "Desconhecido", "GENERIC_SSD_128")]
    public void GetParsedDiskInfo_ParsesMappedPrefixAndUnknownModels(string? raw, string expectedBrand, string expectedModel)
    {
        var (fabricante, modelo) = HardwareMappings.GetParsedDiskInfo(raw);
        Assert.Equal(expectedBrand, fabricante);
        Assert.Equal(expectedModel, modelo);
    }

    [Theory]
    [InlineData(null, "")]
    [InlineData("   ", "")]
    [InlineData("20250315", "15/03/2025")]
    [InlineData("2025-03-15T10:00:00Z", "15/03/2025")]
    [InlineData("15/03/2025", "15/03/2025")]
    public void FormatInstallDate_FormatsSupportedPatterns(string? raw, string expected)
    {
        Assert.Equal(expected, HardwareMappings.FormatInstallDate(raw));
    }
}
