using System.Net;
using Microsoft.Graph;
using Microsoft.Graph.Models;
using Microsoft.Graph.Models.ODataErrors;
using TeamsExport.Core.Models;
using ChatInfo = TeamsExport.Core.Models.ChatInfo;

namespace TeamsExport.Core.Services;

/// <summary>Loads chat metadata and membership using a signed-in Graph client.</summary>
/// <param name="graph">The authenticated client used for all directory requests.</param>
public sealed class ChatService(GraphServiceClient graph)
{
    /// <summary>Gets the signed-in user's Graph ID and a display name for the app header.</summary>
    /// <param name="cancellationToken">Cancels the Graph request.</param>
    /// <returns>The user ID and best available display name.</returns>
    public async Task<(string Id, string Name)> GetAccountAsync(CancellationToken cancellationToken)
    {
        var user = await graph.Me.GetAsync(
            config => config.QueryParameters.Select = ["id", "displayName", "userPrincipalName"],
            cancellationToken);
        return (user?.Id ?? "", user?.DisplayName ?? user?.UserPrincipalName ?? "Microsoft account");
    }

    /// <summary>Lists all chats, resolving member lists when the expanded result may be truncated.</summary>
    /// <param name="userId">The signed-in user's ID, used to build a useful title for untitled chats.</param>
    /// <param name="cancellationToken">Cancels chat and member paging requests.</param>
    /// <returns>Chats with display metadata, in the order returned by Graph.</returns>
    public async Task<IReadOnlyList<ChatInfo>> ListAsync(string userId, CancellationToken cancellationToken)
    {
        var chats = new List<ChatInfo>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        var request = graph.Me.Chats;
        var page = await request.GetAsync(config => config.QueryParameters.Expand = ["members"], cancellationToken);

        while (page is not null)
        {
            foreach (var chat in page.Value ?? [])
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (string.IsNullOrWhiteSpace(chat.Id) || !seen.Add(chat.Id)) continue;

                var members = chat.Members ?? [];
                var partial = false;
                // Graph's expanded members list is capped at 25; use the dedicated paged endpoint at that boundary.
                if (members.Count >= 25)
                {
                    try
                    {
                        members = await ListMembersAsync(chat.Id, cancellationToken);
                    }
                    catch (Exception ex) when (!cancellationToken.IsCancellationRequested && IsMemberLookupFailure(ex))
                    {
                        // Keep the chat visible when only its full member list is inaccessible.
                        partial = true;
                    }
                }

                // Prefer conversation partners over the signed-in user when synthesizing a title for a direct chat.
                var otherNames = FormatNames(members.Where(m => m is not AadUserConversationMember user ||
                    string.IsNullOrEmpty(userId) || !string.Equals(user.UserId, userId, StringComparison.OrdinalIgnoreCase)));
                var names = FormatNames(members);
                var title = !string.IsNullOrWhiteSpace(chat.Topic) ? chat.Topic.Trim()
                    : otherNames.Length > 0 ? otherNames : names.Length > 0 ? names : "Teams conversation";
                var kind = chat.ChatType switch
                {
                    ChatType.OneOnOne => ChatKind.OneOnOne,
                    ChatType.Group => ChatKind.Group,
                    ChatType.Meeting => ChatKind.Meeting,
                    _ => ChatKind.Other
                };
                chats.Add(new ChatInfo(chat.Id, kind, title,
                    names.Length == 0 ? "Not available" : partial ? $"{names} (partial list)" : names,
                    chat.LastUpdatedDateTime));
            }

            if (string.IsNullOrEmpty(page.OdataNextLink)) break;
            page = await request.WithUrl(page.OdataNextLink).GetAsync(cancellationToken: cancellationToken);
        }

        return chats;
    }

    private static bool IsMemberLookupFailure(Exception exception) => exception switch
    {
        // Keep ordinary chat-level access failures partial, but surface invalid credentials or claims challenges.
        ODataError error => error.ResponseStatusCode is not (401 or 407) &&
            error.Error?.Code?.ToUpperInvariant() is not ("INVALIDAUTHENTICATIONTOKEN" or "AUTHENTICATIONERROR"
                or "AUTHENTICATIONFAILED" or "UNAUTHENTICATED" or "INSUFFICIENT_CLAIMS"),
        HttpRequestException error => error.StatusCode is not (HttpStatusCode.Unauthorized or HttpStatusCode.ProxyAuthenticationRequired),
        _ => false
    };

    private async Task<List<ConversationMember>> ListMembersAsync(string chatId, CancellationToken cancellationToken)
    {
        var members = new List<ConversationMember>();
        var request = graph.Chats[chatId].Members;
        var page = await request.GetAsync(cancellationToken: cancellationToken);
        // Follow each next link because large group and meeting rosters can span several responses.
        while (page is not null)
        {
            members.AddRange(page.Value ?? []);
            if (string.IsNullOrEmpty(page.OdataNextLink)) break;
            page = await request.WithUrl(page.OdataNextLink).GetAsync(cancellationToken: cancellationToken);
        }
        return members;
    }

    private static string FormatNames(IEnumerable<ConversationMember> members) =>
        string.Join(", ", members.Select(m => m.DisplayName?.Trim()).Where(name => !string.IsNullOrEmpty(name)));
}
