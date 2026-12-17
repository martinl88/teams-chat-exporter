using System.Globalization;
using Microsoft.Graph;
using Microsoft.Graph.Models;
using Microsoft.Graph.Models.ODataErrors;
using TeamsExport.Core.Models;

namespace TeamsExport.Core.Services;

/// <summary>Pages through chat messages and applies the export's date, placeholder, and count rules.</summary>
/// <param name="graph">The authenticated client used to retrieve message pages.</param>
internal sealed class MessageFetcher(GraphServiceClient graph)
{
    /// <summary>Fetches matching messages, then orders them for chronological archive output.</summary>
    /// <param name="chatId">The opaque Graph ID of the selected chat.</param>
    /// <param name="options">The date range and per-chat message limit.</param>
    /// <param name="onPage">Receives the current count of messages accepted for export.</param>
    /// <param name="cancellationToken">Cancels requests and stops processing the current page.</param>
    /// <returns>Matching messages oldest-first.</returns>
    public async Task<IReadOnlyList<ChatMessage>> FetchAsync(
        string chatId, ExportOptions options, Action<int> onPage, CancellationToken cancellationToken)
    {
        var from = options.ExportAll ? null : options.From;
        var to = options.ExportAll ? null : options.To;
        // "To" is inclusive in the UI, so query Graph up to the start of the next local day.
        var before = to is { } date && date < DateOnly.MaxValue
            ? date.AddDays(1).ToDateTime(TimeOnly.MinValue, DateTimeKind.Local).ToUniversalTime()
            : (DateTime?)null;
        var request = graph.Chats[chatId].Messages;
        var limit = options.Limit;

        async Task<ChatMessageCollectionResponse?> FirstPageAsync(DateTime? upperBound) =>
            await request.GetAsync(config =>
            {
                // The endpoint allows at most 50 messages per page. When filtering by date,
                // use full pages because many returned events may be outside the local range.
                config.QueryParameters.Top = from.HasValue || to.HasValue ? 50 : Math.Min(limit ?? 50, 50);
                // Without "desc", Graph interprets the sort as ascending and rejects it.
                config.QueryParameters.Orderby = ["createdDateTime desc"];
                if (upperBound is { } utc)
                    config.QueryParameters.Filter = $"createdDateTime lt {utc.ToString("O", CultureInfo.InvariantCulture)}";
            }, cancellationToken);

        ChatMessageCollectionResponse? page;
        try
        {
            page = await FirstPageAsync(before);
        }
        catch (ODataError ex) when (before.HasValue && ex.ResponseStatusCode is 400 or 501)
        {
            // Some tenants reject the date filter; local checks below still enforce the range.
            page = await FirstPageAsync(null);
        }

        var messages = new List<ChatMessage>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        while (page is not null)
        {
            foreach (var message in page.Value ?? [])
            {
                cancellationToken.ThrowIfCancellationRequested();
                var day = message.CreatedDateTime is { } created
                    ? DateOnly.FromDateTime(created.LocalDateTime)
                    : (DateOnly?)null;
                // Graph only handles an upper bound for creation time. Stop once
                // its newest-first pages pass the inclusive local From date.
                if (day < from)
                {
                    onPage(messages.Count);
                    return Chronological(messages);
                }
                if (((from.HasValue || to.HasValue) && !day.HasValue) || day > to) continue;
                // Placeholders are removed before applying MaxMessages, so they do not crowd out real messages.
                if (MessageHtmlConverter.ShouldSkip(message, cancellationToken)) continue;
                // A repeated ID should not consume the user's per-chat message limit.
                if (!string.IsNullOrEmpty(message.Id) && !seen.Add(message.Id)) continue;
                messages.Add(message);
                if (messages.Count == limit)
                {
                    onPage(messages.Count);
                    return Chronological(messages);
                }
            }
            onPage(messages.Count);
            // Graph supplies an opaque next link; preserve it instead of reconstructing its query.
            if (string.IsNullOrEmpty(page.OdataNextLink)) break;
            page = await request.WithUrl(page.OdataNextLink).GetAsync(cancellationToken: cancellationToken);
        }

        return Chronological(messages);
    }

    private static List<ChatMessage> Chronological(List<ChatMessage> messages) =>
        messages.OrderBy(m => m.CreatedDateTime).ToList();
}
