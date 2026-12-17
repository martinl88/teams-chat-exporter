using System.ComponentModel;
using Avalonia.Controls;
using Avalonia.Platform.Storage;
using Avalonia.Threading;
using TeamsExport.App.ViewModels;

namespace TeamsExport.App.Views;

/// <summary>The desktop window and its small set of platform-specific UI integrations.</summary>
public sealed partial class MainWindow : Window
{
    private readonly MainWindowViewModel viewModel;
    private bool closeAfterExport;

    /// <summary>Creates the view model and connects its platform-dependent folder actions.</summary>
    public MainWindow()
    {
        InitializeComponent();
        if ((Screens.ScreenFromWindow(this) ?? Screens.Primary) is { } screen)
        {
            var availableHeight = Math.Max(1, screen.WorkingArea.Height / screen.Scaling - 48);
            MinHeight = Math.Min(MinHeight, availableHeight);
            Height = Math.Min(Height, availableHeight);
        }
        viewModel = new MainWindowViewModel(BrowseForFolderAsync,
            path => Launcher.LaunchDirectoryInfoAsync(new DirectoryInfo(path)));
        DataContext = viewModel;
        viewModel.PropertyChanged += OnViewModelPropertyChanged;
        // Progress can add log entries rapidly; marshal scrolling to Avalonia's UI thread.
        viewModel.Log.CollectionChanged += (_, _) =>
            Dispatcher.UIThread.Post(() =>
            {
                if (viewModel.Log.Count > 0) ActivityLog.ScrollIntoView(viewModel.Log[^1]);
            }, DispatcherPriority.Background);
    }

    /// <summary>Requests cancellation and keeps the window open until the export has cleaned up.</summary>
    protected override void OnClosing(WindowClosingEventArgs e)
    {
        if (viewModel.IsExporting)
        {
            // Let the exporter finish cancellation and close temporary files before closing the window.
            closeAfterExport = true;
            e.Cancel = true;
            if (viewModel.CancelCommand.CanExecute(null)) viewModel.CancelCommand.Execute(null);
        }
        base.OnClosing(e);
    }

    /// <summary>Disposes the Graph client and cancels any remaining operation after the window closes.</summary>
    protected override void OnClosed(EventArgs e)
    {
        closeAfterExport = false;
        viewModel.PropertyChanged -= OnViewModelPropertyChanged;
        viewModel.Close();
        base.OnClosed(e);
    }

    private void OnViewModelPropertyChanged(object? sender, PropertyChangedEventArgs e)
    {
        if (e.PropertyName != nameof(MainWindowViewModel.IsExporting) || viewModel.IsExporting || !closeAfterExport)
            return;

        // Finish the export's cleanup before closing and disposing its Graph client.
        Dispatcher.UIThread.Post(() =>
        {
            if (!closeAfterExport || viewModel.IsExporting) return;
            closeAfterExport = false;
            Close();
        });
    }

    private async Task<string?> BrowseForFolderAsync(string currentFolder)
    {
        // Reuse the current directory as the picker's starting location when it exists.
        var start = Directory.Exists(currentFolder)
            ? await StorageProvider.TryGetFolderFromPathAsync(currentFolder)
            : null;
        var folders = await StorageProvider.OpenFolderPickerAsync(new FolderPickerOpenOptions
        {
            Title = "Choose the Teams export folder",
            AllowMultiple = false,
            SuggestedStartLocation = start
        });
        return folders.FirstOrDefault()?.TryGetLocalPath();
    }
}
