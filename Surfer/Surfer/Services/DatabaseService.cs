using System;
using System.IO;
using System.Threading;
using System.Threading.Tasks;

namespace Surfer.Services;

public static class DatabaseService
{
    public static string DatabaseFolderPath { get; private set; } = string.Empty;

    public static void SetDatabaseFolder(string path)
    {
        DatabaseFolderPath = path ?? string.Empty;
    }

    public static async Task<DatabaseInitResult> InitializeDatabaseAsync(
        IProgress<DatabaseProgress>? progress = null,
        CancellationToken cancellationToken = default)
    {
        return await Task.Run(async () =>
        {
            try
            {
                // Simulate initialization progress without actually connecting to database
                Report(progress, 0, "Initializing...");
                await Task.Delay(3000, cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();

                Report(progress, 50, "Loading...");
                await Task.Delay(100, cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();

                Report(progress, 100, "Ready.");
                await Task.Delay(50, cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();

                Report(progress, 100, "Ready.");
                return new DatabaseInitResult(true, null);
            }
            catch (OperationCanceledException)
            {
                return new DatabaseInitResult(false, "Cancelled.");
            }
            catch (Exception ex)
            {
                Report(progress, 100, "Error: " + ex.Message);
                return new DatabaseInitResult(false, ex.Message);
            }
        }, cancellationToken);
    }

    private static void Report(IProgress<DatabaseProgress>? progress, int percent, string message)
    {
        progress?.Report(new DatabaseProgress(percent, message));
    }
}

public sealed class DatabaseProgress
{
    public int Percent { get; }
    public string Message { get; }

    public DatabaseProgress(int percent, string message)
    {
        Percent = percent;
        Message = message;
    }
}

public sealed class DatabaseInitResult
{
    public bool Success { get; }
    public string? ErrorMessage { get; }

    public DatabaseInitResult(bool success, string? errorMessage)
    {
        Success = success;
        ErrorMessage = errorMessage;
    }
}
