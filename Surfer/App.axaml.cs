using System;
using System.IO;
using System.Threading.Tasks;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.ApplicationLifetimes;
using Avalonia.Data.Core;
using Avalonia.Data.Core.Plugins;
using Avalonia.Layout;
using Avalonia.Markup.Xaml;
using Avalonia.Media;
using Avalonia.Threading;
using System.Linq;
using Surfer.Services;
using Surfer.ViewModels;
using Surfer.Views;

namespace Surfer;

public partial class App : Application
{
    public override void Initialize()
    {
        AvaloniaXamlLoader.Load(this);
    }

    public override void OnFrameworkInitializationCompleted()
    {
        if (ApplicationLifetime is IClassicDesktopStyleApplicationLifetime desktop)
        {
            DisableAvaloniaDataAnnotationValidation();
            SetDatabaseFolderFromAppBase();
            DatabaseService.LoadDatabaseSettings();
            _ = ConfigService.ReadIniStartupAsync();
            desktop.ShutdownRequested += async (_, e) =>
            {
                AudioPlaybackService.Stop();
                AudioRecordingService.StopRecording();
                BassDeviceService.Shutdown();
                
                // Save cache before shutdown
                try
                {
                    if (desktop.MainWindow?.DataContext is MainViewModel mainVm)
                    {
                        await mainVm.SaveCacheBeforeExitAsync();
                    }
                }
                catch (Exception ex)
                {
                    SoundBrowserErrorLog.ErrorLogWrite("CACHE", $"Failed to save cache on exit: {ex.Message}");
                }
            };
            try
            {
                RunLoginThenProgressThenMain(desktop);
            }
            catch (Exception)
            {
                try
                {
                    desktop.MainWindow = new MainWindow
                    {
                        DataContext = new MainViewModel()
                    };
                    desktop.MainWindow.Show();
                }
                catch
                {
                    // Last resort - app will exit
                }
            }
        }
        else if (ApplicationLifetime is ISingleViewApplicationLifetime singleViewPlatform)
        {
            singleViewPlatform.MainView = new MainView
            {
                DataContext = new MainViewModel()
            };
        }

        base.OnFrameworkInitializationCompleted();
    }

    private static void SetDatabaseFolderFromAppBase()
    {
        var basePath = AppContext.BaseDirectory;

        // Use cached path if available to avoid directory traversal.
        var cachedPath = ConfigService.ReadIni(ConfigService.SurferIniPath, "App", "DatabaseFolderPath", "");
        if (!string.IsNullOrWhiteSpace(cachedPath) && Directory.Exists(cachedPath))
        {
            DatabaseService.SetDatabaseFolder(cachedPath);
            return;
        }
        
        // First, try to find Database folder relative to Surfer project folder
        // Walk up from app base to find Surfer folder, then check for Database subfolder
        for (var dir = Path.GetDirectoryName(basePath); dir != null; dir = Path.GetDirectoryName(dir))
        {
            // Check if we're in the Surfer solution folder structure
            var surferFolder = Path.Combine(dir, "Surfer");
            if (Directory.Exists(surferFolder))
            {
                var candidate = Path.Combine(surferFolder, "Database");
                if (Directory.Exists(candidate))
                {
                    DatabaseService.SetDatabaseFolder(candidate);
                    ConfigService.WriteIni(ConfigService.SurferIniPath, "App", "DatabaseFolderPath", candidate);
                    return;
                }
            }
            
            // Also check for Database at current level (fallback)
            var candidateAtLevel = Path.Combine(dir, "Database");
            if (Directory.Exists(candidateAtLevel))
            {
                DatabaseService.SetDatabaseFolder(candidateAtLevel);
                ConfigService.WriteIni(ConfigService.SurferIniPath, "App", "DatabaseFolderPath", candidateAtLevel);
                return;
            }
        }
    }

    private static void RunLoginThenProgressThenMain(IClassicDesktopStyleApplicationLifetime desktop)
    {
        var loginVm = new LoginViewModel();
        var loginWindow = new LoginWindow
        {
            DataContext = loginVm
        };

        loginVm.LoginCompleted += async (_, _) =>
        {
            if (!loginVm.LoginSucceeded)
            {
                desktop.Shutdown();
                return;
            }

            // Set progress (splash) as MainWindow FIRST, then close login — otherwise closing the main window exits the app
            var splashVm = new SplashScreenViewModel();
            var splash = new SplashScreen
            {
                DataContext = splashVm
            };
            desktop.MainWindow = splash;
            splash.Show();
            splash.Activate();
            loginWindow.Close();

            System.IProgress<DatabaseProgress> progress = new System.Progress<DatabaseProgress>(p =>
            {
                splashVm.StatusMessage = p.Message;
                splashVm.ProgressPercent = p.Percent;
                splashVm.IsIndeterminate = false;
            });

            try
            {
                const int dbPhaseEnd = 25;
                var result = await Task.Run(async () => await DatabaseService.InitializeDatabaseAsync(progress, default, 0, dbPhaseEnd));

                if (!result.Success)
                {
                    SoundBrowserErrorLog.ErrorLogWrite("ERR", "App: Database init failed - " + (result.ErrorMessage ?? "d42Database"));
                    await Dispatcher.UIThread.InvokeAsync(() =>
                    {
                        splash.Close();
                        ShowDatabaseFailedAndShutdown(desktop, result.ErrorMessage ?? "Failed to connect to d42Database.");
                    });
                    return;
                }

                var mainVm = new MainViewModel();

                if (CacheService.CacheExists())
                {
                    // Cache exists: load from cache only and show main window immediately (skip preload screen)
                    await mainVm.LoadFromCacheOnlyAsync();
                    await Dispatcher.UIThread.InvokeAsync(() =>
                    {
                        var mainWindow = new MainWindow { DataContext = mainVm };
                        desktop.MainWindow = mainWindow;
                        mainWindow.Show();
                        mainWindow.Activate();
                        splash.Close();
                    });
                }
                else
                {
                    // No cache: show processing screen and preload from database (do not save empty cache first, so PreloadAllDataAsync loads from DB)
                    progress.Report(new DatabaseProgress(dbPhaseEnd + 1, "Loading..."));
                    await mainVm.PreloadAllDataAsync(progress, progressStart: dbPhaseEnd);
                    await Dispatcher.UIThread.InvokeAsync(() =>
                    {
                        var mainWindow = new MainWindow { DataContext = mainVm };
                        desktop.MainWindow = mainWindow;
                        mainWindow.Show();
                        mainWindow.Activate();
                        splash.Close();
                    });
                }
            }
            catch (Exception)
            {
                Dispatcher.UIThread.Post(() =>
                {
                    try
                    {
                        var mainWindow = new MainWindow { DataContext = new MainViewModel() };
                        desktop.MainWindow = mainWindow;
                        mainWindow.Show();
                        mainWindow.Activate();
                    }
                    catch
                    {
                        desktop.Shutdown();
                    }
                    finally
                    {
                        splash.Close();
                    }
                });
            }
        };

        desktop.MainWindow = loginWindow;
        loginWindow.Show();
        loginWindow.Activate();
    }

    private static void ShowDatabaseFailedAndShutdown(IClassicDesktopStyleApplicationLifetime desktop, string msg)
    {
        var okButton = new Button
        {
            Content = "OK",
            HorizontalAlignment = HorizontalAlignment.Right
        };
        var warningWindow = new Window
        {
            Title = "Database connection failed",
            Width = 450,
            Height = 180,
            WindowStartupLocation = WindowStartupLocation.CenterScreen,
            Content = new StackPanel
            {
                Spacing = 16,
                Margin = new Thickness(24),
                Children =
                {
                    new TextBlock
                    {
                        Text = msg,
                        TextWrapping = TextWrapping.Wrap,
                        Foreground = new SolidColorBrush(Colors.White)
                    },
                    okButton
                }
            },
            Background = new SolidColorBrush(Color.FromArgb(255, 0x2d, 0x2d, 0x30))
        };
        okButton.Click += (_, _) =>
        {
            warningWindow.Close();
            desktop.Shutdown();
        };
        desktop.MainWindow = warningWindow;
        warningWindow.Show();
    }

    private void DisableAvaloniaDataAnnotationValidation()
    {
        // Get an array of plugins to remove
        var dataValidationPluginsToRemove =
            BindingPlugins.DataValidators.OfType<DataAnnotationsValidationPlugin>().ToArray();

        // remove each entry found
        foreach (var plugin in dataValidationPluginsToRemove)
        {
            BindingPlugins.DataValidators.Remove(plugin);
        }
    }
}