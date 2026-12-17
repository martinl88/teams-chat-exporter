using System.Text;

namespace TeamsExport.Core.Services;

/// <summary>Converts a chat title into a safe, portable filename stem.</summary>
internal static class FileNameSanitizer
{
    /// <summary>Replaces invalid characters, trims unsafe suffixes, and handles Windows reserved names.</summary>
    /// <summary>Returns a filename stem that is safe on Windows and does not split Unicode characters.</summary>
    public static string FromTitle(string title)
    {
        const string Invalid = "<>:\"/\\|?*";
        var result = new StringBuilder();
        foreach (var rune in title.EnumerateRunes())
        {
            if (result.Length + rune.Utf16SequenceLength > 80) break;
            if (Rune.IsControl(rune) || rune.IsAscii && Invalid.Contains((char)rune.Value))
                result.Append('_');
            else
                result.Append(rune.ToString());
        }

        var stem = result.ToString().Trim().TrimEnd('.', ' ');
        if (stem.Length == 0) return "Teams conversation";

        // Windows reserves device names even when an extension follows (for example, "CON.txt").
        var firstPart = stem.Split('.', 2)[0].TrimEnd().ToUpperInvariant();
        if (firstPart is "CON" or "PRN" or "AUX" or "NUL" or "CONIN$" or "CONOUT$" ||
            firstPart.Length == 4 && (firstPart.StartsWith("COM", StringComparison.Ordinal) ||
                firstPart.StartsWith("LPT", StringComparison.Ordinal)) && "0123456789\u00b9\u00b2\u00b3".Contains(firstPart[3]))
            return "_" + stem;
        return stem;
    }
}
