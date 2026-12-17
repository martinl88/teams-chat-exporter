using System.Text.RegularExpressions;
using TeamsExport.Core.Models;

namespace TeamsExport.Core.Services;

/// <summary>Downloads and embeds only validated Teams-hosted raster images.</summary>
/// <remarks>HTML content is untrusted: external URLs are never fetched, and image bytes are size-limited and signature-checked.</remarks>
internal sealed partial class ImageEmbedder(
    bool includeImages,
    Func<string, string, CancellationToken, Task<Stream?>> download,
    Action<string> warn)
{
    private const int MaxImageBytes = 32 * 1024 * 1024;
    public ImageCounts Counts { get; private set; }

    /// <summary>Returns a safe image element or an explanatory note, updating the image counters.</summary>
    public async Task<string> RenderAsync(string? source, string? messageId, CancellationToken cancellationToken)
    {
        if (!includeImages)
        {
            Counts = Counts with { Skipped = Counts.Skipped + 1 };
            return Note("Image not exported");
        }

        var hostedId = GetHostedId(source);
        if (hostedId is null || string.IsNullOrEmpty(messageId))
        {
            Counts = Counts with { Skipped = Counts.Skipped + 1 };
            return Note("Image not included: not a supported Teams-hosted image");
        }

        try
        {
            // Only the hosted-content ID comes from message HTML; chat and message IDs come from Graph.
            await using var image = await download(messageId, hostedId, cancellationToken)
                ?? throw new IOException("Graph did not return image content.");
            using var bytes = new MemoryStream();
            var buffer = new byte[81920];
            int read;
            while ((read = await image.ReadAsync(buffer.AsMemory(), cancellationToken)) > 0)
            {
                if (bytes.Length + read > MaxImageBytes)
                    throw new IOException("Image exceeds the 32 MiB embedding limit.");
                bytes.Write(buffer, 0, read);
            }

            // Never trust the response Content-Type: the file signature determines the browser MIME type.
            var data = bytes.GetBuffer().AsSpan(0, (int)bytes.Length);
            var mime = GetMimeType(data) ?? throw new IOException("Unsupported or unrecognized raster image format.");
            var base64 = Convert.ToBase64String(data);
            Counts = Counts with { Embedded = Counts.Embedded + 1 };
            return $"""<img class="chat-image" src="data:{mime};base64,{base64}" alt="Image shared in Teams">""";
        }
        catch (Exception ex) when (!cancellationToken.IsCancellationRequested)
        {
            Counts = Counts with { Failed = Counts.Failed + 1 };
            warn($"Image unavailable in message {messageId}: {GraphErrors.Describe(ex)}");
            return Note("Image unavailable: download failed or format not supported");
        }
    }

    /// <summary>Extracts a single validated hosted-content ID from a supported Teams URL shape.</summary>
    internal static string? GetHostedId(string? source)
    {
        if (source is null) return null;
        var match = HostedReference().Match(source.Trim());
        if (!match.Success) return null;

        var id = Uri.UnescapeDataString(match.Groups["id"].Value);
        return id is not ("." or "..") && HostedId().IsMatch(id) ? id : null;
    }

    /// <summary>Recognizes browser-safe raster formats using file signatures, not file extensions.</summary>
    internal static string? GetMimeType(ReadOnlySpan<byte> bytes)
    {
        if (bytes.Length < 12) return null;
        if (bytes.StartsWith(new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 })) return "image/png";
        if (bytes.StartsWith(new byte[] { 255, 216, 255 })) return "image/jpeg";
        if (bytes.StartsWith("GIF87a"u8) || bytes.StartsWith("GIF89a"u8)) return "image/gif";
        if (bytes.StartsWith("RIFF"u8) && bytes[8..].StartsWith("WEBP"u8)) return "image/webp";
        return bytes.StartsWith("BM"u8) ? "image/bmp" : null;
    }

    private static string Note(string text) => $"""<span class="image-note">[{text}]</span>""";

    [GeneratedRegex("""\A(?:(?:https://graph\.microsoft\.com/(?:v1\.0|beta)/|/(?:v1\.0|beta)/)[^?#]*?/|(?:\.\./)?)hostedContents/(?<id>[^/?#]+)/\$value(?:\?[^#]*)?\z""",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex HostedReference();

    [GeneratedRegex("""\A[A-Za-z0-9_+=/.-]+\z""")]
    private static partial Regex HostedId();
}
