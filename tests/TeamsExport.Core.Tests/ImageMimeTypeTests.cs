using TeamsExport.Core.Services;

namespace TeamsExport.Core.Tests;

public sealed class ImageMimeTypeTests
{
    [Theory]
    [InlineData("89504E470D0A1A0A00000000", "image/png")]
    [InlineData("FFD8FF000000000000000000", "image/jpeg")]
    [InlineData("474946383761000000000000", "image/gif")]
    [InlineData("474946383961000000000000", "image/gif")]
    [InlineData("524946460100000057454250", "image/webp")]
    [InlineData("424D00000000000000000000", "image/bmp")]
    [InlineData("524946460100000057415645", null)]
    [InlineData("3C7376673E3C2F7376673E00", null)]
    [InlineData("FFD8FF", null)]
    public void UsesRasterSignaturesOnly(string signature, string? expected) =>
        Assert.Equal(expected, ImageEmbedder.GetMimeType(Convert.FromHexString(signature)));
}
