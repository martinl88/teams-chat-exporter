namespace TeamsExport.Core.Models;

/// <summary>Immutable settings for one batch of chat exports.</summary>
/// <param name="OutputFolder">The absolute root folder where type-specific folders are created.</param>
/// <param name="IncludeImages">Whether supported Teams-hosted raster images are embedded.</param>
/// <param name="ExportAll">When true, date and count limits are ignored.</param>
/// <param name="From">Optional inclusive local calendar date for the first message.</param>
/// <param name="To">Optional inclusive local calendar date for the last message.</param>
/// <param name="MaxMessages">Optional maximum number of matching messages per chat; zero means unlimited.</param>
public sealed record ExportOptions(
    string OutputFolder, bool IncludeImages, bool ExportAll,
    DateOnly? From = null, DateOnly? To = null, int? MaxMessages = null)
{
    /// <summary>Gets the effective per-chat limit, treating zero and full-export mode as unlimited.</summary>
    internal int? Limit => ExportAll || MaxMessages is null or 0 ? null : MaxMessages;

    /// <summary>Checks settings before creating folders or making Graph requests.</summary>
    /// <exception cref="ArgumentException">The output path or selected limits are invalid.</exception>
    public void Validate()
    {
        if (!Path.IsPathFullyQualified(OutputFolder) ||
            OutputFolder.IndexOfAny(Path.GetInvalidPathChars()) >= 0)
            throw new ArgumentException("Enter a valid, absolute export folder path.");

        if (!ExportAll && From > To)
            throw new ArgumentException("The From date must be on or before the To date.");

        if (!ExportAll && MaxMessages < 0)
            throw new ArgumentException("The message limit can't be negative.");
    }

    internal string Description
    {
        get
        {
            // This text is written into each archive so its filtering is clear when viewed later.
            var filters = new List<string>();
            if (!ExportAll && From is { } from) filters.Add($"from {from:yyyy-MM-dd}");
            if (!ExportAll && To is { } to) filters.Add($"through {to:yyyy-MM-dd}");
            if (Limit is { } max) filters.Add($"latest {max:N0} messages at most");
            return filters.Count == 0
                ? "Full export (accessible messages)"
                : $"Limited export ({string.Join("; ", filters)})";
        }
    }
}
