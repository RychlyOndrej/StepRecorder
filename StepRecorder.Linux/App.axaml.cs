using Avalonia;
using Avalonia.Controls.ApplicationLifetimes;
using Avalonia.Markup.Xaml;
using StepRecorder.Helpers;
using StepRecorder.Models;
using StepRecorder.Services;

namespace StepRecorder.Linux;

public partial class App : Application
{
    public override void Initialize() => AvaloniaXamlLoader.Load(this);

    public override void OnFrameworkInitializationCompleted()
    {
        if (ApplicationLifetime is IClassicDesktopStyleApplicationLifetime desktop)
        {
            var settings = SettingsManager.Load();
            L10n.ApplyLanguage(settings.UiLanguage);
            QuestPDF.Settings.License = QuestPDF.Infrastructure.LicenseType.Community;
            desktop.MainWindow = new MainWindow(settings);
        }

        base.OnFrameworkInitializationCompleted();
    }
}
