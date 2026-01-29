using System;
using System.Data;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Data.SqlClient;

namespace Surfer.Services;

public static class DatabaseService
{
    public static string DatabaseFolderPath { get; private set; } = string.Empty;

    // MSSQL credentials
    public const string MssqlServer = "NET42SQL99327001";
    public const string MssqlUser = "SA";
    public const string MssqlPassword = "NET42SQL99327001!";

    public static void SetDatabaseFolder(string path)
    {
        DatabaseFolderPath = path ?? string.Empty;
    }

    /// <summary>
    /// Builds a SQL Server connection string for the given database.
    /// </summary>
    /// <param name="initialCatalog">Database name (e.g. master, d42Database). Use null or empty for default.</param>
    public static string BuildConnectionString(string? initialCatalog = null)
    {
        var builder = new SqlConnectionStringBuilder
        {
            DataSource = MssqlServer,
            UserID = MssqlUser,
            Password = MssqlPassword,
            InitialCatalog = string.IsNullOrWhiteSpace(initialCatalog) ? "master" : initialCatalog,
            Encrypt = false,
            TrustServerCertificate = true,
            ConnectTimeout = 15,
            MultipleActiveResultSets = true
        };
        return builder.ConnectionString;
    }

    /// <summary>
    /// The 6 databases required for the Surfer app (per Database-Configuration-Guide).
    /// </summary>
    private static readonly (string Name, string DisplayName)[] SurferDatabases =
    {
        ("d42Database", "Songs / Metadata"),
        ("d42Structure", "Structures / Permissions"),
        ("d42Commercials", "Commercials"),
        ("d42News", "News"),
        ("d42Playlist", "Playlist"),
        ("d42AirLog", "Air Log")
    };

    public static async Task<DatabaseInitResult> InitializeDatabaseAsync(
        IProgress<DatabaseProgress>? progress = null,
        CancellationToken cancellationToken = default)
    {
        return await Task.Run(async () =>
        {
            try
            {
                Report(progress, 0, "Connecting to SQL Server...");
                cancellationToken.ThrowIfCancellationRequested();

                var total = SurferDatabases.Length;
                var failed = new System.Collections.Generic.List<string>();

                for (var i = 0; i < SurferDatabases.Length; i++)
                {
                    var (dbName, displayName) = SurferDatabases[i];
                    var pct = (int)((i + 1) * 100.0 / total);

                    Report(progress, pct, $"Connecting to {dbName} ({displayName})...");
                    cancellationToken.ThrowIfCancellationRequested();

                    try
                    {
                        var connectionString = BuildConnectionString(dbName);
                        await using (var connection = new SqlConnection(connectionString))
                        {
                            await connection.OpenAsync(cancellationToken);
                            if (connection.State != ConnectionState.Open)
                            {
                                failed.Add($"{dbName}");
                                Report(progress, pct, $"{dbName}: failed to open.");
                                continue;
                            }
                            await using (var cmd = new SqlCommand("SELECT 1", connection))
                            {
                                await cmd.ExecuteScalarAsync(cancellationToken);
                            }
                        }
                        Report(progress, pct, $"{dbName} ({displayName}): OK");
                    }
                    catch (SqlException ex)
                    {
                        failed.Add($"{dbName}: {ex.Message}");
                        Report(progress, pct, $"{dbName}: Error - {ex.Message}");
                    }
                    catch (Exception ex)
                    {
                        failed.Add($"{dbName}: {ex.Message}");
                        Report(progress, pct, $"{dbName}: Error - {ex.Message}");
                    }
                }

                Report(progress, 100, failed.Count == 0
                    ? "All 6 databases connected."
                    : $"{total - failed.Count}/{total} databases OK. Failed: {string.Join("; ", failed)}");

                return new DatabaseInitResult(
                    failed.Count == 0,
                    failed.Count == 0 ? null : string.Join("; ", failed));
            }
            catch (OperationCanceledException)
            {
                return new DatabaseInitResult(false, "Cancelled.");
            }
            catch (SqlException ex)
            {
                Report(progress, 100, "Error: " + ex.Message);
                return new DatabaseInitResult(false, ex.Message);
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
