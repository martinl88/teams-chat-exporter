using System.Net;
using Microsoft.Graph.Models;
using TeamsExport.Core.Models;
using ChatInfo = TeamsExport.Core.Models.ChatInfo;

namespace TeamsExport.Core.Services;

/// <summary>Streams a self-contained, CSP-protected HTML conversation archive to a writer.</summary>
internal static class HtmlArchiveWriter
{
    /// <summary>Writes metadata, then messages in chronological order without holding the full HTML in memory.</summary>
    public static async Task WriteAsync(
        TextWriter writer, ChatInfo chat, IReadOnlyList<ChatMessage> messages,
        ExportOptions options, ImageEmbedder images, Action<int> onMessage, CancellationToken cancellationToken)
    {
        Task Line(string value) => writer.WriteLineAsync(value.AsMemory(), cancellationToken);
        static string Encode(string text) => WebUtility.HtmlEncode(text);
        var title = Encode(chat.Title);
        var imageNote = options.IncludeImages
            ? "Supported Teams-hosted images are embedded directly in this file. Unavailable images are marked in place."
            : "Images disabled for this export.";

        await Line($$"""
            <!doctype html>
            <html lang="en">
            <head>
            <meta charset="utf-8">
            <meta name="viewport" content="width=device-width, initial-scale=1">
            <meta name="color-scheme" content="light">
            <!-- Archives allow only inline styling and images that this exporter embeds itself. -->
            <meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data:; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'">
            <title>Teams chat - {{title}}</title>
            <style>
            * { box-sizing: border-box; }
            body { margin: 0; background: #f3f4f8; color: #24242c; font: 15px/1.55 'Segoe UI', Arial, sans-serif; }
            main { max-width: 900px; margin: 28px auto; padding: 0 20px; }
            header { background: #fff; border: 1px solid #e0e1e9; border-top: 5px solid #6264a7; border-radius: 12px; padding: 25px 28px; }
            .eyebrow { color: #535596; font-size: 12px; font-weight: 700; letter-spacing: 1.4px; text-transform: uppercase; }
            h1 { margin: 6px 0 14px; font-size: 28px; line-height: 1.25; overflow-wrap: anywhere; }
            .meta { margin: 5px 0; color: #50515d; overflow-wrap: anywhere; }
            .note { margin: 16px 0 0; color: #626371; font-size: 13px; }
            .day { display: flex; align-items: center; gap: 14px; margin: 30px 0 14px; font-size: 13px; font-weight: 650; color: #535596; }
            .day::before, .day::after { content: ''; height: 1px; background: #d7d9e3; flex: 1; }
            .message { background: #fff; border: 1px solid #e0e1e9; border-radius: 10px; padding: 14px 18px; margin: 10px 0; }
            .message-head { display: flex; flex-wrap: wrap; align-items: baseline; gap: 4px 14px; margin-bottom: 5px; }
            .sender { font-weight: 700; color: #353777; overflow-wrap: anywhere; }
            time { color: #626371; font-size: 12px; }
            .message-body { white-space: pre-wrap; overflow-wrap: anywhere; }
            .chat-image { display: block; max-width: 100%; height: auto; margin: 8px 0; border: 1px solid #e0e1e9; border-radius: 6px; }
            .image-note { color: #626371; font-style: italic; }
            .details { color: #626371; font-size: 12px; margin-top: 7px; }
            footer { margin: 25px 0; text-align: center; color: #626371; font-size: 12px; }
            @media (max-width: 500px) { main { padding: 0 12px; margin-top: 12px; } header { padding: 18px; } h1 { font-size: 23px; } }
            @media print { body { background: white; font-size: 10pt; } main { max-width: none; margin: 0; padding: 0; } header, .message { border-radius: 0; } .message { break-inside: avoid; } .day { break-after: avoid; } .chat-image { max-height: 650px; width: auto; object-fit: contain; } }
            </style>
            </head>
            <body>
            <main>
            <header>
            <div class="eyebrow">Microsoft Teams / Chat archive</div>
            <h1>{{title}}</h1>
            <p class="meta"><strong>Participants:</strong> {{Encode(chat.Participants)}}</p>
            <p class="meta"><strong>Chat type:</strong> {{Encode(chat.TypeLabel)}} &nbsp; | &nbsp; <strong>Messages:</strong> {{messages.Count}}</p>
            <p class="meta"><strong>Export:</strong> {{Encode(options.Description)}}</p>
            <p class="meta"><strong>Exported:</strong> {{DateTimeOffset.Now:yyyy-MM-dd HH:mm:ss zzz}}</p>
            <p class="meta"><strong>Time zone:</strong> {{Encode(TimeZoneInfo.Local.DisplayName)}}</p>
            <p class="note">Messages are sorted by creation time. Use Ctrl+F to search or your browser's Print command to save as PDF. Formatting is simplified; file attachments are not downloaded. {{imageNote}}</p>
            </header>
            <section aria-label="Chat messages">
            """);

        // Graph pages arrive newest-first; the fetcher sorts them before they reach this writer.
        var converter = new MessageHtmlConverter(images);
        DateOnly? previousDay = null;
        var index = 0;
        foreach (var message in messages)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var local = message.CreatedDateTime?.ToLocalTime();
            var day = local.HasValue ? DateOnly.FromDateTime(local.Value.DateTime) : (DateOnly?)null;
            if (index == 0 || day != previousDay)
            {
                var dayLabel = local?.ToString("dddd, d MMMM yyyy") ?? "Unknown date";
                await Line($"""<h2 class="day">{Encode(dayLabel)}</h2>""");
                previousDay = day;
            }

            var sender = message.From?.User?.DisplayName ?? message.From?.Application?.DisplayName
                ?? message.From?.Device?.DisplayName ?? "Teams / Unknown sender";
            var time = local?.ToString("HH:mm:ss zzz") ?? "Unknown time";
            var details = new List<string>();
            if (message.Attachments?.Count is > 0 and var count) details.Add($"{count} attachment(s) not included");
            if (message.LastEditedDateTime.HasValue) details.Add("Edited");
            if (message.DeletedDateTime.HasValue) details.Add("Deleted");
            // Body conversion encodes untrusted message text and replaces only our own image placeholders.
            var body = await converter.ConvertAsync(message, cancellationToken);

            await Line($"""
                <article class="message">
                <div class="message-head"><span class="sender">{Encode(sender)}</span><time>{Encode(time)}</time></div>
                <div class="message-body">{body}</div>
                """);
            if (details.Count > 0)
                await Line($"""<div class="details">{Encode(string.Join(" | ", details))}</div>""");
            await Line("</article>");
            onMessage(++index);
        }

        var stats = images.Counts;
        await Line($"""
            </section>
            <footer>End of export &bull; {messages.Count} messages &bull; {stats.Embedded} images embedded &bull; {stats.Failed} failed &bull; {stats.Skipped} skipped</footer>
            </main>
            </body>
            </html>
            """);
    }
}
