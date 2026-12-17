using System.Collections.ObjectModel;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using Microsoft.Graph;
using TeamsExport.Core.Models;
using TeamsExport.Core.Services;
using GraphClientFactory = TeamsExport.Core.Auth.GraphClientFactory;

namespace TeamsExport.App.ViewModels;

/// <summary>Owns the main window's sign-in, chat selection, export options, and progress state.</summary>
/// <remarks>
/// Observable properties are generated from the private fields below. Keep the unfiltered
/// <c>groups</c> collection separate from <c>VisibleGroups</c>: searching hides rows but
/// must not change the current selection or group-level select-all behavior.
/// </remarks>
/// <param name="browseForFolder">Platform UI callback used to choose an export directory.</param>
/// <param name="launchFolder">Platform UI callback used to open a completed export directory.</param>
public sealed partial class MainWindowViewModel(
    Func<string, Task<string?>> browseForFolder,
    Func<string, Task<bool>> launchFolder) : ObservableObject
{
    private readonly GraphClientFactory auth = new();
    private GraphServiceClient? graph;
    private string userId = "";
    private string? lastExportFolder;
    private CancellationTokenSource? activeOperation;
    private IReadOnlyList<ChatGroupViewModel> groups = [];

    [ObservableProperty] private IReadOnlyList<ChatGroupViewModel> visibleGroups = [];
    [ObservableProperty] private string search = "";
    [ObservableProperty] private string accountLabel = "Not signed in";
    [ObservableProperty] private string status = "Sign in with a Microsoft work or school account to load your chats.";
    [ObservableProperty] private string chatHint = "Sign in to see the chats available to export.";
    [ObservableProperty] private string progressDetail = "No export started";
    [ObservableProperty] private string chatProgress = "0 / 0 chats";
    [ObservableProperty] private double overallPercent;
    [ObservableProperty] private double messagePercent;
    [ObservableProperty] private bool isFetching;
    [ObservableProperty] private int selectedCount;
    [ObservableProperty] private bool isBusy;
    [ObservableProperty] private bool isSignedIn;
    [ObservableProperty] private bool isPickingFolder;
    [ObservableProperty] private bool isExporting;
    [ObservableProperty] private bool isCancelling;
    [ObservableProperty] private bool isLimited;
    [ObservableProperty] private bool includeImages = true;
    [ObservableProperty] private bool openWhenDone;
    [ObservableProperty] private DateTime? from;
    [ObservableProperty] private DateTime? to;
    [ObservableProperty] private decimal? maxMessages;
    [ObservableProperty] private string outputFolder = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "TeamsChatExport");

    /// <summary>Gets recent progress, warning, and result lines shown in the activity panel.</summary>
    public ObservableCollection<string> Log { get; } = [];

    /// <summary>Gets whether settings and chat selection can currently be changed.</summary>
    public bool CanEdit => !IsBusy && !IsPickingFolder;

    /// <summary>Gets whether message-limit controls are editable in the current state.</summary>
    public bool CanEditLimits => IsLimited && CanEdit;

    /// <summary>Gets whether the filtered chat list has no rows to display.</summary>
    public bool HasNoVisibleChats => VisibleGroups.Count == 0;

    /// <summary>Gets the sign-in/sign-out action label for the header.</summary>
    public string AccountAction => IsSignedIn ? "Sign out" : "Sign in";

    /// <summary>Gets the count of selected chats across all groups, including search-hidden chats.</summary>
    public string SelectionLabel => $"{SelectedCount:N0} selected";

    /// <summary>Gets the cancellation button label while a cancellation is pending.</summary>
    public string CancelLabel => IsCancelling ? "Cancelling..." : "Cancel";

    partial void OnSearchChanged(string value) => ApplySearch();
    partial void OnVisibleGroupsChanged(IReadOnlyList<ChatGroupViewModel> value) =>
        OnPropertyChanged(nameof(HasNoVisibleChats));
    partial void OnIsBusyChanged(bool value) => NotifyAvailability();
    partial void OnIsPickingFolderChanged(bool value) => NotifyAvailability();
    partial void OnIsLimitedChanged(bool value) => OnPropertyChanged(nameof(CanEditLimits));
    partial void OnIsCancellingChanged(bool value)
    {
        OnPropertyChanged(nameof(CancelLabel));
        CancelCommand.NotifyCanExecuteChanged();
    }
    partial void OnIsSignedInChanged(bool value)
    {
        OnPropertyChanged(nameof(AccountAction));
        NotifyAvailability();
    }
    partial void OnSelectedCountChanged(int value)
    {
        OnPropertyChanged(nameof(SelectionLabel));
        ExportCommand.NotifyCanExecuteChanged();
    }

    private void NotifyAvailability()
    {
        // RelayCommand does not infer changes to CanEdit/selection, so refresh each command explicitly.
        OnPropertyChanged(nameof(CanEdit));
        OnPropertyChanged(nameof(CanEditLimits));
        AccountCommand.NotifyCanExecuteChanged();
        RefreshCommand.NotifyCanExecuteChanged();
        BrowseCommand.NotifyCanExecuteChanged();
        ExportCommand.NotifyCanExecuteChanged();
        CancelCommand.NotifyCanExecuteChanged();
        OpenFolderCommand.NotifyCanExecuteChanged();
    }

    private bool CanRefresh() => CanEdit && IsSignedIn;
    private bool CanExport() => CanRefresh() && SelectedCount > 0;
    private bool CanCancel() => IsBusy && !IsCancelling;
    private bool CanOpenFolder() => CanEdit && lastExportFolder is not null;

    [RelayCommand(CanExecute = nameof(CanEdit))]
    private async Task AccountAsync()
    {
        if (graph is not null)
        {
            try
            {
                auth.ForgetAccount();
                graph.Dispose();
                graph = null;
                userId = "";
                groups = [];
                Search = "";
                IsSignedIn = false;
                AccountLabel = "Not signed in";
                ChatHint = "Sign in to see the chats available to export.";
                ApplySearch();
                UpdateSelection();
                ResetProgress();
                lastExportFolder = null;
                OpenFolderCommand.NotifyCanExecuteChanged();
                Status = "Signed out of Teams Chat Exporter.";
            }
            catch (Exception ex)
            {
                Status = $"Couldn't sign out: {GraphErrors.Describe(ex)}";
            }
            return;
        }

        using var operation = StartOperation();
        try
        {
            Status = "Waiting for Microsoft sign-in in your browser...";
            var client = await auth.SignInAsync(operation.Token);
            try
            {
                (userId, AccountLabel) = await new ChatService(client).GetAccountAsync(operation.Token);
            }
            catch
            {
                client.Dispose();
                throw;
            }
            graph = client;
            IsSignedIn = true;
            await LoadChatsAsync(operation.Token);
        }
        catch (Exception ex)
        {
            Status = operation.IsCancellationRequested
                ? (IsSignedIn ? "Chat loading cancelled." : "Sign-in cancelled.")
                : $"{(IsSignedIn ? "Couldn't load chats" : "Couldn't sign in")}: {GraphErrors.Describe(ex)}";
            ChatHint = IsSignedIn ? "Refresh chats to try again." : "Sign in to see the chats available to export.";
        }
        finally { FinishOperation(); }
    }

    [RelayCommand(CanExecute = nameof(CanRefresh))]
    private async Task RefreshAsync()
    {
        using var operation = StartOperation();
        try { await LoadChatsAsync(operation.Token); }
        catch (Exception ex)
        {
            Status = operation.IsCancellationRequested ? "Chat refresh cancelled." : $"Couldn't refresh chats: {GraphErrors.Describe(ex)}";
            ChatHint = "Refresh chats to try again.";
        }
        finally { FinishOperation(); }
    }

    private async Task LoadChatsAsync(CancellationToken cancellationToken)
    {
        Status = "Loading chats from Microsoft Graph...";
        if (groups.Count == 0) ChatHint = "Loading chats...";
        // Rebuild display models after refresh without losing the user's selection or expansion state.
        var selection = groups.SelectMany(group => group.Chats).Where(chat => chat.IsSelected)
            .Select(chat => chat.Chat.Id).ToHashSet(StringComparer.Ordinal);
        var expanded = groups.ToDictionary(group => group.Chats[0].Chat.Kind, group => group.IsExpanded);
        var chats = await new ChatService(graph!).ListAsync(userId, cancellationToken);
        groups = chats.GroupBy(chat => chat.Kind).OrderBy(group => group.Key)
            .Select(group => new ChatGroupViewModel(
                group.OrderByDescending(chat => chat.LastUpdated).ThenBy(chat => chat.Title, StringComparer.CurrentCultureIgnoreCase)
                    .Select(chat => new ChatItemViewModel(chat) { IsSelected = selection.Contains(chat.Id) }).ToArray(),
                UpdateSelection)
                { IsExpanded = expanded.GetValueOrDefault(group.Key) })
            .ToArray();
        ApplySearch();
        UpdateSelection();
        Status = chats.Count == 0 ? "No accessible chats found." : $"{chats.Count:N0} chats loaded. Select the conversations to archive.";
    }

    private void ApplySearch()
    {
        var query = Search.Trim();
        foreach (var group in groups) group.Filter(query);
        // Filter the rows only; keep the original groups and their selections intact.
        VisibleGroups = groups.Where(group => group.VisibleChats.Count > 0).ToArray();
        if (IsSignedIn && HasNoVisibleChats)
            ChatHint = groups.Count == 0 ? "No accessible chats found." : "No chats match your search.";
    }

    private void UpdateSelection() =>
        SelectedCount = groups.Sum(group => group.Chats.Count(chat => chat.IsSelected));

    [RelayCommand(CanExecute = nameof(CanEdit))]
    private async Task BrowseAsync()
    {
        IsPickingFolder = true;
        try
        {
            if (await browseForFolder(OutputFolder.Trim()) is { } folder) OutputFolder = folder;
        }
        catch (Exception ex) { Status = $"Couldn't open the folder picker: {ex.Message}"; }
        finally { IsPickingFolder = false; }
    }

    [RelayCommand] private void ClearFrom() => From = null;
    [RelayCommand] private void ClearTo() => To = null;

    [RelayCommand(CanExecute = nameof(CanExport))]
    private async Task ExportAsync()
    {
        var path = OutputFolder.Trim();
        ExportOptions options;
        try
        {
            if (IsLimited && MaxMessages is { } max && max != decimal.Truncate(max))
                throw new ArgumentException("Max messages per chat must be a whole number.");
            options = new ExportOptions(path, IncludeImages, !IsLimited,
                From is { } start ? DateOnly.FromDateTime(start) : null,
                To is { } end ? DateOnly.FromDateTime(end) : null,
                IsLimited ? (int?)MaxMessages : null);
            options.Validate();
        }
        catch (Exception ex) when (ex is ArgumentException or OverflowException)
        {
            Status = ex is OverflowException ? "Max messages per chat is too large." : ex.Message;
            return;
        }

        // Read from all chats, not VisibleGroups, so an active search cannot silently omit selections.
        var selection = groups.SelectMany(group => group.Chats).Where(chat => chat.IsSelected)
            .Select(chat => chat.Chat).ToArray();
        var openOnSuccess = OpenWhenDone;
        using var operation = StartOperation();
        ResetProgress();
        ChatProgress = $"0 / {selection.Length:N0} chats";
        IsExporting = true;
        IsFetching = true;
        Status = "Starting export...";
        lastExportFolder = null;
        var progress = new Progress<ExportProgress>(ReportProgress);
        try
        {
            var exporter = new ChatExporter(graph!);
            var result = await Task.Run(() => exporter.ExportAsync(selection, options, progress, operation.Token));
            if (Directory.Exists(path)) lastExportFolder = path;
            var outcome = result.Cancelled ? "Export cancelled" : result.Failed > 0 ? "Export finished with errors" : "Export complete";
            Status = $"{outcome}: {result.Written:N0} saved, {result.Empty:N0} empty, {result.Failed:N0} failed.";
            AddLog(Status);
            if (result is { Cancelled: false, Failed: 0, Written: > 0 })
            {
                // Clear only after a fully successful batch so failed/partial exports can be retried.
                foreach (var group in groups) group.SetSelection(false);
            }
            if (!result.Cancelled && openOnSuccess && result.Written > 0) await OpenFolderAsync();
        }
        catch (OperationCanceledException) when (operation.IsCancellationRequested)
        {
            Status = "Export cancelled.";
            AddLog(Status);
        }
        catch (Exception ex)
        {
            Status = $"Export couldn't start: {GraphErrors.Describe(ex)}";
            AddLog(Status);
        }
        finally
        {
            IsExporting = false;
            IsFetching = false;
            FinishOperation();
        }
    }

    private void ReportProgress(ExportProgress update)
    {
        // ChatComplete progress is already included in ChatIndex; active stages are still in progress.
        IsFetching = update.Stage == ExportStage.Fetching;
        var complete = update.Stage == ExportStage.ChatComplete;
        var completedChats = update.ChatIndex - (complete ? 0 : 1);
        ChatProgress = $"{completedChats:N0} / {update.ChatCount:N0} chats";
        OverallPercent = 100.0 * completedChats / update.ChatCount;
        MessagePercent = update.MessagesFetched > 0 ? 100.0 * update.MessagesProcessed / update.MessagesFetched : 0;
        ProgressDetail = IsFetching
            ? $"Finding messages in {update.ChatTitle} ({update.MessagesFetched:N0} matched)"
            : $"{update.ChatTitle} | {update.MessagesProcessed:N0}/{update.MessagesFetched:N0} messages"
              + $" | Images: {update.Images.Embedded:N0} embedded, {update.Images.Failed:N0} failed, {update.Images.Skipped:N0} skipped";
        if (!IsCancelling)
            Status = $"Exporting chat {update.ChatIndex:N0} of {update.ChatCount:N0}...";
        if (update.Log is { } line) AddLog(line);
    }

    private void AddLog(string line)
    {
        // Bound the UI collection so a long export cannot accumulate an unbounded log.
        if (Log.Count == 500) Log.RemoveAt(0);
        Log.Add(line);
    }

    private void ResetProgress()
    {
        OverallPercent = MessagePercent = 0;
        ChatProgress = "0 / 0 chats";
        ProgressDetail = "No export started";
        Log.Clear();
    }

    [RelayCommand(CanExecute = nameof(CanCancel))]
    private void Cancel()
    {
        IsCancelling = true;
        Status = IsExporting ? "Cancelling export. Completed archives will be kept." : "Cancelling...";
        activeOperation?.Cancel();
    }

    [RelayCommand(CanExecute = nameof(CanOpenFolder))]
    private async Task OpenFolderAsync()
    {
        var path = lastExportFolder;
        if (path is null) return;
        try
        {
            if (!await launchFolder(path)) AddLog($"Couldn't open export folder: {path}");
        }
        catch (Exception ex) { AddLog($"Couldn't open export folder: {ex.Message}"); }
    }

    private CancellationTokenSource StartOperation()
    {
        activeOperation = new CancellationTokenSource();
        IsBusy = true;
        return activeOperation;
    }

    private void FinishOperation()
    {
        activeOperation = null;
        IsBusy = false;
        IsCancelling = false;
    }

    internal void Close()
    {
        activeOperation?.Cancel();
        graph?.Dispose();
    }
}
