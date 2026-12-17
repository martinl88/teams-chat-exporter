using System.Net;
using System.Text;
using System.Text.Json;
using Microsoft.Graph;
using Microsoft.Graph.Models.ODataErrors;
using Microsoft.Kiota.Abstractions.Authentication;
using TeamsExport.Core.Models;
using TeamsExport.Core.Services;

namespace TeamsExport.Core.Tests;

public sealed class ExportWorkflowTests
{
    [Fact]
    public async Task DateRangeAndLimitApplyAcrossPagesBeforeChronologicalOutput()
    {
        using var handler = new StubHandler((request, page) =>
        {
            Assert.Equal("/v1.0/chats/chat/messages", request.AbsolutePath);
            if (page == 1)
            {
                var query = Uri.UnescapeDataString(request.Query);
                Assert.Contains("$orderby=createdDateTime desc", query.TrimStart('?').Split('&'));
                Assert.Contains("$filter=createdDateTime lt ", query);
                Assert.DoesNotContain(" ge ", query);
                // The test includes an out-of-range item to verify the local date check as well as the query.
                return Page("cursor2", ("above", 6), ("latest", 5));
            }
            Assert.Equal("?cursor=cursor2", request.Query);
            return Page("unused", ("second", 4), ("older", 3));
        });
        using var client = Graph(handler);
        var options = new ExportOptions(Path.GetTempPath(), false, false,
            new DateOnly(2026, 10, 3), new DateOnly(2026, 10, 5), 2);
        var messages = await new MessageFetcher(client).FetchAsync("chat", options, _ => { }, CancellationToken.None);

        Assert.Equal(["second", "latest"], messages.Select(message => message.Id));
        Assert.Equal(2, handler.RequestCount);
    }

    [Fact]
    public async Task RetriesRejectedUpperBoundAndStopsAtLowerBound()
    {
        using var handler = new StubHandler((request, page) =>
        {
            var query = Uri.UnescapeDataString(request.Query);
            if (page == 1)
            {
                Assert.Contains("$filter=", query);
                return Json("""{"error":{"code":"BadRequest","message":"Filter unavailable"}}""", HttpStatusCode.BadRequest);
            }
            Assert.DoesNotContain("$filter=", query);
            return Page("unused", ("above", 6), ("included", 4), ("below", 2));
        });
        using var client = Graph(handler);
        var options = new ExportOptions(Path.GetTempPath(), false, false,
            new DateOnly(2026, 10, 3), new DateOnly(2026, 10, 5));
        var messages = await new MessageFetcher(client).FetchAsync("chat", options, _ => { }, CancellationToken.None);

        Assert.Equal("included", Assert.Single(messages).Id);
        Assert.Equal(2, handler.RequestCount);
    }

    [Fact]
    public async Task UnknownEventPlaceholdersDoNotUseUpTheMessageLimit()
    {
        using var directory = new TemporaryDirectory();
        using var handler = new StubHandler((_, page) => page switch
        {
            1 => Json("""
                {"@odata.nextLink":"https://graph.microsoft.com/v1.0/chats/chat/messages?cursor=next","value":[
                  {"id":"empty-event","messageType":"unknownFutureValue","body":{"contentType":"html","content":"<systemEventMessage/>"}},
                  {"id":"placeholder","messageType":"systemEventMessage","body":{"contentType":"text","content":"[Teams event: UnknownFutureValue]"}},
                  {"id":"chat-event","messageType":"chatEvent","body":{"contentType":"text","content":"[Teams event: UnknownFutureValue]"}},
                  {"id":"literal","messageType":"message","body":{"contentType":"html","content":"<p>[Teams event: UnknownFutureValue]</p>"}}
                ]}
                """),
            2 => Json("""
                {"value":[
                  {"id":"event","messageType":"unknownFutureValue","body":{"contentType":"text","content":"Event with useful details"}},
                  {"id":"message","messageType":"message","body":{"contentType":"text","content":"An ordinary message"}}
                ]}
                """),
            _ => throw new InvalidOperationException("Unexpected request")
        });
        using var client = Graph(handler);
        var result = await new ChatExporter(client).ExportAsync(
            [new ChatInfo("chat", ChatKind.Group, "Test chat", "User", null)],
            new ExportOptions(directory.Path, false, false, MaxMessages: 3));

        Assert.Equal(new ExportResult(1, 0, 0, false), result);
        Assert.Equal(2, handler.RequestCount);
        var html = File.ReadAllText(Assert.Single(Directory.GetFiles(directory.Path, "*.html", SearchOption.AllDirectories)));
        const string placeholder = "[Teams event: UnknownFutureValue]";
        Assert.Contains(placeholder, html);
        Assert.Equal(html.IndexOf(placeholder, StringComparison.Ordinal), html.LastIndexOf(placeholder, StringComparison.Ordinal));
        Assert.Contains("Event with useful details", html);
        Assert.Contains("An ordinary message", html);
        Assert.Contains("<strong>Messages:</strong> 3", html);
    }

    [Theory]
    [InlineData(HttpStatusCode.Forbidden)]
    [InlineData(HttpStatusCode.InternalServerError)]
    [InlineData(null)]
    public async Task MemberLookupFailureKeepsChatWithPartialRoster(HttpStatusCode? status)
    {
        using var handler = new StubHandler((request, _) =>
        {
            if (request.AbsolutePath == "/v1.0/me/chats") return ChatWithExpandedRoster();
            Assert.Equal("/v1.0/chats/chat/members", request.AbsolutePath);
            return status is { } code
                ? Json("""{"error":{"code":"MemberLookupFailed","message":"Roster unavailable"}}""", code)
                : throw new HttpRequestException("Connection lost.");
        });
        using var client = Graph(handler);
        var chat = Assert.Single(await new ChatService(client).ListAsync("me", CancellationToken.None));

        Assert.Equal("chat", chat.Id);
        Assert.Equal("Teammate (partial list)", chat.Participants);
    }

    [Theory]
    [InlineData(HttpStatusCode.Unauthorized, "Unauthorized")]
    [InlineData(HttpStatusCode.Forbidden, "Insufficient_Claims")]
    public async Task MemberLookupAuthenticationFailuresPropagate(HttpStatusCode status, string errorCode)
    {
        using var handler = new StubHandler((_, page) => page == 1 ? ChatWithExpandedRoster()
            : Json($$$"""{"error":{"code":"{{{errorCode}}}","message":"Authentication required"}}""", status));
        using var client = Graph(handler);

        var error = await Assert.ThrowsAsync<ODataError>(() => new ChatService(client).ListAsync("me", CancellationToken.None));
        Assert.Equal(errorCode, error.Error?.Code);
    }

    [Fact]
    public async Task MemberLookupFailurePropagatesWhenCancelled()
    {
        using var cancellation = new CancellationTokenSource();
        var memberError = new ODataError { ResponseStatusCode = 500 };
        using var handler = new StubHandler((_, page) =>
        {
            if (page == 1) return ChatWithExpandedRoster();
            cancellation.Cancel();
            throw memberError;
        });
        using var client = Graph(handler);

        var error = await Assert.ThrowsAsync<ODataError>(() => new ChatService(client).ListAsync("me", cancellation.Token));
        Assert.Same(memberError, error);
    }

    [Fact]
    public async Task MultipleChatsExportIndependentlyWithOfflineImagesAndSafeFilenames()
    {
        using var directory = new TemporaryDirectory();
        using var handler = new StubHandler((request, _) =>
        {
            if (request.AbsolutePath.EndsWith("/$value", StringComparison.Ordinal))
            {
                Assert.StartsWith("/v1.0/chats/group/messages/exported/hostedContents/", request.AbsolutePath);
                Assert.EndsWith("/abc%2Fdef/$value", request.AbsolutePath, StringComparison.OrdinalIgnoreCase);
                return new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = new ByteArrayContent(Convert.FromHexString("89504E470D0A1A0A00000000"))
                };
            }
            if (request.AbsolutePath.Contains("/failure/"))
                return Json("""{"error":{"code":"Forbidden","message":"Not available"}}""", HttpStatusCode.Forbidden);
            var query = Uri.UnescapeDataString(request.Query);
            Assert.Contains("$orderby=createdDateTime desc", query.TrimStart('?').Split('&'));
            Assert.DoesNotContain("$filter", query);
            return Json("""
                {"value":[{"id":"exported","createdDateTime":"2026-10-03T13:00:00Z",
                "body":{"contentType":"html","content":"<p>Archive <img src='https://graph.microsoft.com/v1.0/chats/wrong/messages/wrong/hostedContents/abc%2Fdef/$value'></p>"}}]}
                """);
        });
        using var client = Graph(handler);
        ChatInfo[] chats =
        [
            new("failure", ChatKind.OneOnOne, "Unavailable", "User", null),
            new("group", ChatKind.Group, "Team: <A>", "User <B>", null),
            new("group", ChatKind.Group, "Team: <A>", "User <B>", null)
        ];
        var result = await new ChatExporter(client).ExportAsync(chats,
            new ExportOptions(directory.Path, true, true, new DateOnly(2020, 1, 1), new DateOnly(2020, 1, 2), 1));
        var files = Directory.GetFiles(Path.Combine(directory.Path, "Group"), "*.html");

        Assert.Equal(new ExportResult(2, 0, 1, false), result);
        Assert.Equal(2, files.Length);
        Assert.All(files, file =>
        {
            Assert.StartsWith("Team_ _A__", Path.GetFileName(file));
            var html = File.ReadAllText(file);
            Assert.Contains("Team: &lt;A&gt;", html);
            Assert.Contains("User &lt;B&gt;", html);
            Assert.Contains("Content-Security-Policy", html);
            Assert.Contains("data:image/png;base64,", html);
            Assert.DoesNotContain("graph.microsoft.com", html);
        });
        Assert.Empty(Directory.GetFiles(directory.Path, "*.tmp", SearchOption.AllDirectories));
    }

    [Fact]
    public async Task CancellationDoesNotPublishPartialArchive()
    {
        using var directory = new TemporaryDirectory();
        using var token = new CancellationTokenSource();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            ChatExporter.WriteArchiveAsync(directory.Path, "archive", async writer =>
            {
                await writer.WriteAsync("<html>");
                token.Cancel();
            }, token.Token));
        Assert.Empty(Directory.GetFileSystemEntries(directory.Path));
    }

    private static GraphServiceClient Graph(StubHandler handler) =>
        new(new HttpClient(handler, disposeHandler: false), new AnonymousAuthenticationProvider());

    private static HttpResponseMessage ChatWithExpandedRoster() =>
        Json(JsonSerializer.Serialize(new
        {
            value = new[]
            {
                new { id = "chat", members = Enumerable.Range(0, 25)
                    .Select(index => new { displayName = index == 0 ? "Teammate" : "" }) }
            }
        }));

    private static HttpResponseMessage Page(string? cursor, params (string Id, int Day)[] messages)
    {
        // Keep timestamps in the machine's local time zone so date-range tests match the UI's calendar dates.
        var response = new Dictionary<string, object?>
        {
            ["@odata.nextLink"] = cursor is null ? null : $"https://graph.microsoft.com/v1.0/chats/chat/messages?cursor={cursor}",
            ["value"] = messages.Select(message => new
            {
                id = message.Id,
                createdDateTime = new DateTimeOffset(2026, 10, message.Day, 12, 0, 0, TimeZoneInfo.Local.GetUtcOffset(
                    new DateTime(2026, 10, message.Day, 12, 0, 0))).ToString("O")
            })
        };
        return Json(JsonSerializer.Serialize(response));
    }

    private static HttpResponseMessage Json(string text, HttpStatusCode code = HttpStatusCode.OK) =>
        new(code) { Content = new StringContent(text, Encoding.UTF8, "application/json") };

    private sealed class StubHandler(Func<Uri, int, HttpResponseMessage> response) : HttpMessageHandler
    {
        public int RequestCount { get; private set; }

        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            return Task.FromResult(response(request.RequestUri!, ++RequestCount));
        }
    }

    private sealed class TemporaryDirectory : IDisposable
    {
        public string Path { get; } = Directory.CreateTempSubdirectory("teams-export-test-").FullName;
        public void Dispose() => Directory.Delete(Path, recursive: true);
    }
}
