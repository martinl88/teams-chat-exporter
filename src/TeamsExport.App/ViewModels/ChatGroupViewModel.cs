using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;

namespace TeamsExport.App.ViewModels;

/// <summary>Groups chats by type and keeps the header checkbox in sync with its child chats.</summary>
public sealed partial class ChatGroupViewModel : ObservableObject
{
    private readonly Action selectionChanged;
    private bool batching;

    /// <summary>Creates a group around chats of the same type.</summary>
    /// <param name="chats">The full, unfiltered list; group actions always apply to this list.</param>
    /// <param name="selectionChanged">Called when a child or group selection changes.</param>
    public ChatGroupViewModel(IReadOnlyList<ChatItemViewModel> chats, Action selectionChanged)
    {
        Chats = chats;
        visibleChats = chats;
        Label = chats[0].Chat.TypeLabel;
        this.selectionChanged = selectionChanged;
        foreach (var chat in chats)
        {
            chat.PropertyChanged += (_, args) =>
            {
                if (!batching && args.PropertyName == nameof(ChatItemViewModel.IsSelected))
                    NotifySelectionChanged();
            };
        }
    }

    /// <summary>Gets every chat in this type group, including chats hidden by search.</summary>
    public IReadOnlyList<ChatItemViewModel> Chats { get; }

    /// <summary>Gets the label displayed in the group's expander header.</summary>
    public string Label { get; }

    /// <summary>Gets the select-all checkbox label including the total number of chats.</summary>
    public string SelectLabel => $"Select all ({Chats.Count:N0})";

    /// <summary>Gets true, false, or null when all, none, or some chats are selected.</summary>
    public bool? AllSelected => Chats.All(chat => chat.IsSelected) ? true
        : Chats.Any(chat => chat.IsSelected) ? null : false;

    [ObservableProperty] private IReadOnlyList<ChatItemViewModel> visibleChats;
    [ObservableProperty] private bool isExpanded;

    /// <summary>Changes only the visible rows; the full group remains available to selection actions.</summary>
    internal void Filter(string query) =>
        VisibleChats = query.Length == 0 ? Chats : Chats.Where(chat => chat.Matches(query)).ToArray();

    [RelayCommand]
    private void ToggleAll() => SetSelection(AllSelected != true);

    /// <summary>Sets every chat in the group and notifies the selection owner once.</summary>
    internal void SetSelection(bool selected)
    {
        // Suppress per-chat callbacks while applying a group action, then notify once.
        batching = true;
        foreach (var chat in Chats) chat.IsSelected = selected;
        batching = false;
        NotifySelectionChanged();
    }

    private void NotifySelectionChanged()
    {
        OnPropertyChanged(nameof(AllSelected));
        selectionChanged();
    }
}
