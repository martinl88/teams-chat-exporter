namespace TeamsExport.Core.Models;

/// <summary>Groups Teams conversations into the categories shown in the app.</summary>
public enum ChatKind
{
    /// <summary>A direct conversation between two people.</summary>
    OneOnOne,
    /// <summary>A multi-person conversation that is not a meeting.</summary>
    Group,
    /// <summary>A meeting conversation.</summary>
    Meeting,
    /// <summary>A chat type not recognized by this version of the exporter.</summary>
    Other
}

/// <summary>The chat metadata needed to display and export one conversation.</summary>
/// <param name="Id">The opaque Microsoft Graph chat ID used for requests.</param>
/// <param name="Kind">The category used to group the chat in the UI and output folder.</param>
/// <param name="Title">The topic, or a participant-based fallback when no topic exists.</param>
/// <param name="Participants">The display names returned for the chat's members.</param>
/// <param name="LastUpdated">The most recent update time Graph returned, if available.</param>
public sealed record ChatInfo(
    string Id, ChatKind Kind, string Title, string Participants, DateTimeOffset? LastUpdated)
{
    /// <summary>Gets the human-readable chat category used in the interface and archive.</summary>
    public string TypeLabel => Kind switch
    {
        ChatKind.OneOnOne => "One-on-one",
        ChatKind.Group => "Group",
        ChatKind.Meeting => "Meeting",
        _ => "Other"
    };
}
