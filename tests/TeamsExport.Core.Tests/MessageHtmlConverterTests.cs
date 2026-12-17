using Microsoft.Graph.Models;
using TeamsExport.Core.Models;
using TeamsExport.Core.Services;

namespace TeamsExport.Core.Tests;

public sealed class MessageHtmlConverterTests
{
    [Fact]
    public async Task EncodesUntrustedMarkupAndLeavesImagesInPlace()
    {
        var calls = new List<(string Message, string HostedId)>();
        var images = new ImageEmbedder(true, (message, id, _) =>
        {
            calls.Add((message, id));
            return Task.FromResult<Stream?>(new MemoryStream(Convert.FromHexString("89504E470D0A1A0A00000000")));
        }, _ => throw new InvalidOperationException("A valid fake image should not warn."));
        var converter = new MessageHtmlConverter(images);
        var html = await converter.ConvertAsync(Message("""
            <p>Hello &lt;script&gt;alert(1)&lt;/script&gt;<br>Next
            <img alt="quoted > attribute" src='../hostedContents/ABC%3D/$value' onerror='alert(2)'>
            after<img src="https://external.invalid/a.png">
            <img title="test src=hostedContents/fake/$value" data-src="hostedContents/fake/$value">
            <script>doNotKeep()</script><!-- <img src="hostedContents/comment/$value"> -->
            </p>
            """), CancellationToken.None);

        Assert.Equal(("trusted-message", "ABC="), Assert.Single(calls));
        Assert.Contains("Hello &lt;script&gt;alert(1)&lt;/script&gt;\nNext", html);
        Assert.Contains("src=\"data:image/png;base64,", html);
        Assert.True(html.IndexOf("<img", StringComparison.Ordinal) < html.IndexOf("after", StringComparison.Ordinal));
        Assert.Contains("not a supported Teams-hosted image", html);
        Assert.DoesNotContain("onerror", html);
        Assert.DoesNotContain("doNotKeep", html);
        Assert.DoesNotContain("https://external.invalid", html);
        Assert.Equal(new ImageCounts(1, 0, 2), images.Counts);
    }

    [Fact]
    public async Task DisabledImagesNeverDownloadAndDeletedContentIsNotExported()
    {
        var images = new ImageEmbedder(false, (_, _, _) => throw new InvalidOperationException(), _ => { });
        var converter = new MessageHtmlConverter(images);
        var message = Message("""<img src="hostedContents/abc/$value">""");
        Assert.Contains("[Image not exported]", await converter.ConvertAsync(message, CancellationToken.None));
        message.DeletedDateTime = DateTimeOffset.UtcNow;
        Assert.Equal("[Deleted message]", await converter.ConvertAsync(message, CancellationToken.None));
        Assert.Equal(new ImageCounts(0, 0, 1), images.Counts);
    }

    [Fact]
    public async Task PreservesEmojiAltTextInPlaceAndEncodesIt()
    {
        var images = new ImageEmbedder(false, (_, _, _) => throw new InvalidOperationException(), _ => { });
        var converter = new MessageHtmlConverter(images);
        var html = await converter.ConvertAsync(Message("""
            <p>Before <emoji alt="&#x1F44D;"></emoji> then <customemoji data-alt="ignored" ALT='&lt;team&gt; > &amp;' onload="discard()" /> after<emoji title="alt='ignored'"></emoji>.</p>
            """), CancellationToken.None);

        Assert.Equal("Before &#128077; then &lt;team&gt; &gt; &amp; after.", html);
    }

    private static ChatMessage Message(string html) => new()
    {
        Id = "trusted-message",
        Body = new ItemBody { ContentType = BodyType.Html, Content = html }
    };
}
