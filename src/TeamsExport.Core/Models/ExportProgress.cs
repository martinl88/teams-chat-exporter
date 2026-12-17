namespace TeamsExport.Core.Models;

/// <summary>Identifies the current stage of exporting one chat.</summary>
public enum ExportStage
{
    /// <summary>Graph message pages are being fetched and filtered.</summary>
    Fetching,
    /// <summary>Matching messages are being rendered into the archive.</summary>
    Writing,
    /// <summary>The chat was written, had no matching messages, or failed.</summary>
    ChatComplete
}

/// <summary>A point-in-time progress snapshot published by <see cref="Services.ChatExporter"/>.</summary>
/// <param name="ChatIndex">One-based index of the chat being processed.</param>
/// <param name="ChatCount">Total number of chats selected for this batch.</param>
/// <param name="ChatTitle">Display title of the current chat.</param>
/// <param name="Stage">Whether messages are being fetched, written, or the chat is finished.</param>
/// <param name="MessagesFetched">Number of matching messages selected for the archive so far.</param>
/// <param name="MessagesProcessed">Number of selected messages already rendered into HTML.</param>
/// <param name="Images">Image counts accumulated while rendering this chat.</param>
/// <param name="Log">Optional informational or warning entry to append to the UI log.</param>
public sealed record ExportProgress(
    int ChatIndex, int ChatCount, string ChatTitle, ExportStage Stage,
    int MessagesFetched = 0, int MessagesProcessed = 0, ImageCounts Images = default, string? Log = null);

/// <summary>Counts images embedded in, unavailable for, or intentionally omitted from an archive.</summary>
/// <param name="Embedded">Images successfully downloaded and embedded.</param>
/// <param name="Failed">Supported images whose download or validation failed.</param>
/// <param name="Skipped">Images disabled by the user or not recognized as Teams-hosted.</param>
public readonly record struct ImageCounts(int Embedded, int Failed, int Skipped);

/// <summary>Summarizes the outcome of processing a batch of chats.</summary>
/// <param name="Written">Chats successfully written to HTML files.</param>
/// <param name="Empty">Chats with no messages matching the selected options.</param>
/// <param name="Failed">Chats that encountered an error; other chats may still succeed.</param>
/// <param name="Cancelled">Whether cancellation stopped the batch before all chats ran.</param>
public sealed record ExportResult(int Written, int Empty, int Failed, bool Cancelled);
