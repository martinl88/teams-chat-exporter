using System.Diagnostics;
using System.Globalization;
using Microsoft.Graph;
using TeamsExport.Core.Models;

namespace TeamsExport.Core.Services;

/// <summary>Fetches messages and writes one offline HTML archive for each selected chat.</summary>
/// <param name="graph">The authenticated client used for messages and hosted images.</param>
public sealed class ChatExporter(GraphServiceClient graph)
{
    /// <summary>Exports chats independently, reporting progress and continuing after per-chat errors.</summary>
    /// <param name="chats">The selected conversations to process.</param>
    /// <param name="options">The output folder, image choice, and message filters.</param>
    /// <param name="progress">Optional receiver for status snapshots and log entries.</param>
    /// <param name="cancellationToken">Stops the current work and prevents later chats from starting.</param>
    /// <returns>The number of archives written, chats with no matches, failures, and cancellation state.</returns>
    public async Task<ExportResult> ExportAsync(
        IReadOnlyList<ChatInfo> chats, ExportOptions options,
        IProgress<ExportProgress>? progress = null, CancellationToken cancellationToken = default)
    {
        options.Validate();
        cancellationToken.ThrowIfCancellationRequested();
        var folder = Path.GetFullPath(options.OutputFolder);
        Directory.CreateDirectory(folder);
        var fetcher = new MessageFetcher(graph);
        var stamp = DateTime.Now.ToString("yyyyMMdd_HHmmss", CultureInfo.InvariantCulture);
        int written = 0, empty = 0, failed = 0;
        for (var i = 0; i < chats.Count; i++)
        {
            if (cancellationToken.IsCancellationRequested) break;

            var chat = chats[i];
            var update = new ExportProgress(i + 1, chats.Count, chat.Title, ExportStage.Fetching);
            var timer = Stopwatch.StartNew();
            // Avoid posting one UI update per message; explicit log entries are still reported immediately.
            void Report(string? log = null)
            {
                progress?.Report(update with { Log = log });
                timer.Restart();
            }
            void ReportPeriodically()
            {
                if (timer.ElapsedMilliseconds >= 100) Report();
            }
            // Keep image requests scoped to this chat and message rather than following the HTML src URL.
            var images = new ImageEmbedder(options.IncludeImages,
                (messageId, hostedId, token) => graph.Chats[chat.Id].Messages[messageId]
                    .HostedContents[hostedId].Content.GetAsync(cancellationToken: token),
                warning => Report($"{chat.Title}: {warning}"));

            try
            {
                Report();
                var messages = await fetcher.FetchAsync(chat.Id, options, count =>
                {
                    update = update with { MessagesFetched = count };
                    ReportPeriodically();
                }, cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();

                if (messages.Count == 0)
                {
                    empty++;
                    update = update with { Stage = ExportStage.ChatComplete };
                    Report($"{chat.Title}: no matching messages.");
                    continue;
                }

                update = update with { Stage = ExportStage.Writing, MessagesFetched = messages.Count };
                Report();
                var typeFolder = Path.Combine(folder, chat.Kind.ToString());
                Directory.CreateDirectory(typeFolder);
                var stem = $"{FileNameSanitizer.FromTitle(chat.Title)}_{stamp}";
                var file = await WriteArchiveAsync(typeFolder, stem, async writer =>
                {
                    await HtmlArchiveWriter.WriteAsync(writer, chat, messages, options, images, count =>
                    {
                        update = update with { MessagesProcessed = count, Images = images.Counts };
                        ReportPeriodically();
                    }, cancellationToken);
                }, cancellationToken);

                written++;
                update = update with { Stage = ExportStage.ChatComplete };
                Report($"Saved {messages.Count:N0} messages: {file}");
            }
            catch (Exception) when (cancellationToken.IsCancellationRequested)
            {
                break;
            }
            catch (Exception ex)
            {
                failed++;
                update = update with { Stage = ExportStage.ChatComplete };
                Report($"{chat.Title}: export failed. {GraphErrors.Describe(ex)}");
            }
        }

        return new ExportResult(written, empty, failed, cancellationToken.IsCancellationRequested);
    }

    /// <summary>Publishes an archive atomically and chooses a suffix rather than overwriting an existing file.</summary>
    internal static async Task<string> WriteArchiveAsync(
        string folder, string stem, Func<TextWriter, Task> write, CancellationToken cancellationToken)
    {
        // Write beside the destination, then rename into place so readers never see a partial archive.
        var temporary = Path.Combine(folder, $".teams-export-{Guid.NewGuid():N}.tmp");
        var file = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None, 65536, useAsync: true);
        try
        {
            await using (file)
            await using (var writer = new StreamWriter(file, leaveOpen: true))
            {
                await write(writer);
                await writer.FlushAsync(cancellationToken);
            }

            for (var suffix = 1; ; suffix++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var target = Path.Combine(folder, suffix == 1 ? $"{stem}.html" : $"{stem}_{suffix}.html");
                try
                {
                    File.Move(temporary, target, overwrite: false);
                    return target;
                }
                catch (IOException) when (File.Exists(target)) { }
            }
        }
        finally
        {
            File.Delete(temporary);
        }
    }
}
