using System;
using System.IO;
using System.Threading.Tasks;
using Avalonia;
using Avalonia.Controls.ApplicationLifetimes;
using Avalonia.Data.Core;
using Avalonia.Data.Core.Plugins;
using System.Linq;
using Avalonia.Markup.Xaml;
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
            
            try
            {
                RunSplashThenLoginThenMain(desktop);
            }
            catch (Exception)
            {
                // If splash/login flow fails, show main window directly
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
                    return;
                }
            }
            
            // Also check for Database at current level (fallback)
            var candidateAtLevel = Path.Combine(dir, "Database");
            if (Directory.Exists(candidateAtLevel))
            {
                DatabaseService.SetDatabaseFolder(candidateAtLevel);
                return;
            }
        }
    }

    private static async void RunSplashThenLoginThenMain(IClassicDesktopStyleApplicationLifetime desktop)
    {
        try
        {
            var splashVm = new SplashScreenViewModel();
            var splash = new SplashScreen
            {
                DataContext = splashVm
            };
            desktop.MainWindow = splash;
            splash.Show();

            var progress = new Progress<DatabaseProgress>(p =>
            {
                splashVm.StatusMessage = p.Message;
                splashVm.ProgressPercent = p.Percent;
                splashVm.IsIndeterminate = false;
            });

            var result = await DatabaseService.InitializeDatabaseAsync(progress);

            if (!result.Success)
            {
                desktop.MainWindow = new MainWindow
                {
                    DataContext = new MainViewModel()
                };
                desktop.MainWindow.Show();
                splash.Close();
                return;
            }

            var loginVm = new LoginViewModel();
            var loginWindow = new LoginWindow
            {
                DataContext = loginVm
            };

            loginVm.LoginCompleted += (_, _) =>
            {
                if (loginVm.LoginSucceeded)
                {
                    desktop.MainWindow = new MainWindow
                    {
                        DataContext = new MainViewModel()
                    };
                    desktop.MainWindow.Show();
                    loginWindow.Close();
                }
                else
                {
                    desktop.Shutdown();
                }
            };

            // Set login window as MainWindow BEFORE closing splash to prevent app exit
            desktop.MainWindow = loginWindow;
            loginWindow.Show();
            loginWindow.Activate();
            
            // Close splash after a brief moment to ensure login window is ready
            await Task.Delay(100);
            splash.Close();
        }
        catch (Exception)
        {
            // If something goes wrong, at least show the main window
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
                // If we can't even show main window, the app will exit
            }
        }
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