using TeamsExport.Core.Services;

namespace TeamsExport.Core.Tests;

public sealed class HostedContentUrlTests
{
    [Theory]
    [InlineData("hostedContents/abc/$value", "abc")]
    [InlineData("../hostedContents/abc%2B%2F%3D/$value", "abc+/=")]
    [InlineData("/v1.0/chats/c/messages/m/hostedContents/abc/$value", "abc")]
    [InlineData("https://graph.microsoft.com/beta/chats/another/messages/else/hostedContents/abc/$value?x=y", "abc")]
    [InlineData("https://graph.microsoft.com.attacker.invalid/v1.0/chats/c/messages/m/hostedContents/abc/$value", null)]
    [InlineData("https://attacker.invalid/?next=https://graph.microsoft.com/v1.0/chats/c/messages/m/hostedContents/abc/$value", null)]
    [InlineData("data:image/png;base64,abc", null)]
    [InlineData("hostedContents/%2E%2E/$value", null)]
    [InlineData("hostedContents/abc%3Fbad/$value", null)]
    [InlineData("hostedContents/abc%252Fdef/$value", null)]
    public void ExtractsOnlyValidatedHostedIds(string source, string? expected) =>
        Assert.Equal(expected, ImageEmbedder.GetHostedId(source));
}
