using Avalonia;
using Avalonia.Controls.ApplicationLifetimes;
using Avalonia.Markup.Xaml;
using TeamsExport.App.Views;

namespace TeamsExport.App;

/// <summary>Avalonia application entry point that creates the main desktop window.</summary>
public sealed partial class App : Application
{
    /// <summary>Loads the Fluent theme and application-level resources.</summary>
    public override void Initialize() => AvaloniaXamlLoader.Load(this);

    /// <summary>Creates the primary window once Avalonia has initialized the desktop lifetime.</summary>
    public override void OnFrameworkInitializationCompleted()
    {
        if (ApplicationLifetime is IClassicDesktopStyleApplicationLifetime desktop)
            desktop.MainWindow = new MainWindow();

        base.OnFrameworkInitializationCompleted();
    }
}
