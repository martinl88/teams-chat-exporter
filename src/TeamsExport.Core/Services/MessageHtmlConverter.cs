using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Graph.Models;

namespace TeamsExport.Core.Services;

/// <summary>Turns Graph message bodies into safe, readable HTML while preserving supported image positions.</summary>
internal sealed partial class MessageHtmlConverter(ImageEmbedder images)
{
    private const string UnknownEventPlaceholder = "[Teams event: UnknownFutureValue]";

    /// <summary>Identifies the service-generated UnknownFutureValue placeholder without downloading images.</summary>
    internal static bool ShouldSkip(ChatMessage message, CancellationToken cancellationToken)
    {
        var type = message.MessageType;
        if (message.DeletedDateTime.HasValue ||
            type is not (ChatMessageType.UnknownFutureValue or ChatMessageType.SystemEventMessage or ChatMessageType.ChatEvent))
            return false;

        // Use a marker rather than downloading images just to determine whether a placeholder has real content.
        var content = NormalizeBody(message.Body, static _ => "\uFFFC", cancellationToken);
        return content == UnknownEventPlaceholder || (type == ChatMessageType.UnknownFutureValue && content.Length == 0);
    }

    /// <summary>Converts one Graph message to safe HTML, preserving supported images at their original positions.</summary>
    public async Task<string> ConvertAsync(ChatMessage message, CancellationToken cancellationToken)
    {
        if (message.DeletedDateTime.HasValue) return "[Deleted message]";
        var replacements = new List<(string Token, string Attributes)>();
        var content = NormalizeBody(message.Body, attributes =>
        {
            var token = $"TEAMSIMAGE{Guid.NewGuid():N}END";
            replacements.Add((token, attributes));
            return token;
        }, cancellationToken);
        if (content.Length == 0)
            return message.MessageType is { } type && type != ChatMessageType.Message
                ? $"[Teams event: {WebUtility.HtmlEncode(type.ToString())}]"
                : "[No text content]";

        var safe = WebUtility.HtmlEncode(content);
        foreach (var (token, attributes) in replacements)
        {
            var source = WebUtility.HtmlDecode(GetAttribute(attributes, "src"));
            var html = await images.RenderAsync(source, message.Id, cancellationToken);
            safe = safe.Replace(token, html, StringComparison.Ordinal);
        }
        return safe;
    }

    // Keep markup normalization separate from image downloading so placeholder detection stays offline.
    private static string NormalizeBody(ItemBody? body, Func<string, string> image, CancellationToken cancellationToken)
    {
        var content = body?.Content ?? "";
        if (body?.ContentType == BodyType.Html)
        {
            // Replace images with unique placeholders before removing markup so they keep their original position.
            var text = new StringBuilder();
            var offset = 0;
            foreach (Match tag in Markup().Matches(content))
            {
                cancellationToken.ThrowIfCancellationRequested();
                text.Append(content, offset, tag.Index - offset);
                offset = tag.Index + tag.Length;

                if (tag.Groups["image"].Success)
                    text.Append(image(tag.Groups["attrs"].Value));
                else if (tag.Groups["emoji"].Success)
                    text.Append(GetAttribute(tag.Groups["attrs"].Value, "alt"));
                else if (tag.Groups["break"].Success) text.Append('\n');
                else if (tag.Groups["list"].Success) text.Append("- ");
                else if (tag.Groups["cell"].Success) text.Append(" | ");
            }
            text.Append(content, offset, content.Length - offset);
            content = WebUtility.HtmlDecode(text.ToString());
        }

        return content.Replace('\u00A0', ' ').Trim();
    }

    private static string? GetAttribute(string attributes, string name)
    {
        foreach (Match attribute in Attribute().Matches(attributes))
        {
            if (attribute.Groups["name"].Value.Equals(name, StringComparison.OrdinalIgnoreCase))
                return attribute.Groups["value"].Value;
        }
        return null;
    }

    [GeneratedRegex("""<!--(?:.*?-->|.*\z)|<(?<raw>script|style)\b(?:[^>"']|"[^"]*"|'[^']*')*>(?:.*?</\k<raw>\s*>|.*\z)|<(?:(?<image>img)|(?<emoji>emoji|customemoji))(?=\s|/?>)(?<attrs>(?:[^>"']|"[^"]*"|'[^']*')*)>|(?<break><br\s*/?\s*>|</(?:p|div|li|blockquote|h[1-6]|tr)\s*>)|(?<list><li(?=\s|>)(?:[^>"']|"[^"]*"|'[^']*')*>)|(?<cell></(?:td|th)\s*>)|<(?:[^>"']|"[^"]*"|'[^']*')*>""",
        RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.CultureInvariant, 3000)]
    private static partial Regex Markup();

    [GeneratedRegex("""\s+(?<name>[^\s="'<>/]+)(?:\s*=\s*(?:"(?<value>[^"]*)"|'(?<value>[^']*)'|(?<value>[^\s>]+)))?""",
        RegexOptions.CultureInvariant, 1000)]
    private static partial Regex Attribute();
}
