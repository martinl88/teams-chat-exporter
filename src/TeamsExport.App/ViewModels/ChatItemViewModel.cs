using CommunityToolkit.Mvvm.ComponentModel;
using TeamsExport.Core.Models;

namespace TeamsExport.App.ViewModels;

/// <summary>Wraps one chat with the selection state used by the chat list.</summary>
/// <param name="chat">The chat metadata represented by this row.</param>
public sealed partial class ChatItemViewModel(ChatInfo chat) : ObservableObject
{
    /// <summary>Gets the immutable metadata used to display and export this conversation.</summary>
    public ChatInfo Chat { get; } = chat;

    /// <summary>Gets the last Graph update time formatted for the chat list.</summary>
    public string LastUpdated => Chat.LastUpdated?.ToLocalTime().ToString("d MMM yyyy") ?? "";

    [ObservableProperty]
    private bool isSelected;

    internal bool Matches(string query) =>
        Chat.Title.Contains(query, StringComparison.CurrentCultureIgnoreCase) ||
        Chat.Participants.Contains(query, StringComparison.CurrentCultureIgnoreCase);
}
