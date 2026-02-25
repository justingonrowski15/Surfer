using System;
using System.Data;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Data.SqlClient;

namespace Surfer.Services;

public static class DatabaseService
{
    public static string DatabaseFolderPath { get; private set; } = string.Empty;

    // MSSQL credentials - configurable properties with defaults
    private static string _mssqlServer = "localhost";
    private static string _mssqlUser = "SA";
    private static string _mssqlPassword = "NET42SQL99327001!";
    private static int _connectTimeout = 30;

    public static string MssqlServer => _mssqlServer;
    public static string MssqlUser => _mssqlUser;
    public static string MssqlPassword => _mssqlPassword;

    public static void SetDatabaseFolder(string path)
    {
        DatabaseFolderPath = path ?? string.Empty;
    }

    public static void SetMssqlServer(string server)
    {
        _mssqlServer = string.IsNullOrWhiteSpace(server) ? "localhost" : server;
    }

    public static void SetMssqlUser(string user)
    {
        _mssqlUser = string.IsNullOrWhiteSpace(user) ? "SA" : user;
    }

    public static void SetMssqlPassword(string password)
    {
        _mssqlPassword = password ?? "NET42SQL99327001!";
    }

    /// <summary>Load database connection settings from INI file.</summary>
    public static void LoadDatabaseSettings()
    {
        try
        {
            _mssqlServer = ConfigService.ReadIni(ConfigService.SurferIniPath, "Database", "Server", "localhost");
            _mssqlUser = ConfigService.ReadIni(ConfigService.SurferIniPath, "Database", "User", "SA");
            _mssqlPassword = ConfigService.ReadIni(ConfigService.SurferIniPath, "Database", "Password", "NET42SQL99327001!");
            var timeoutStr = ConfigService.ReadIni(ConfigService.SurferIniPath, "Database", "ConnectTimeout", "30");
            _connectTimeout = int.TryParse(timeoutStr, out var t) && t >= 15 && t <= 300 ? t : 30;
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("DATABASE", $"LoadDatabaseSettings: {ex.Message}");
        }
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
            ConnectTimeout = Math.Max(15, Math.Min(300, _connectTimeout)),
            MultipleActiveResultSets = true
        };
        return builder.ConnectionString;
    }

    /// <summary>All 6 databases checked on progress screen. d42Database is required for app to proceed.</summary>
    public static readonly string[] DatabaseNames = { "d42Database", "d42Structure", "d42Commercials", "d42News", "d42Playlist", "d42AirLog" };

    public const string D42DatabaseName = "d42Database";

    /// <param name="progressStart">Start of progress range (0-100). Use with progressEnd to merge with other phases.</param>
    /// <param name="progressEnd">End of progress range (0-100). DB phase fills this range.</param>
    public static async Task<DatabaseInitResult> InitializeDatabaseAsync(
        System.IProgress<DatabaseProgress>? progress = null,
        CancellationToken cancellationToken = default,
        int progressStart = 0,
        int progressEnd = 100)
    {
        try
        {
            var total = DatabaseNames.Length;
            var d42DatabaseFailed = false;
            var d42DatabaseError = (string?)null;
            var range = progressEnd - progressStart;
            var started = 0;
            var completed = 0;

            async Task<(string DbName, bool Success, string? Error)> CheckDatabaseAsync(string dbName)
            {
                var startIndex = Interlocked.Increment(ref started) - 1;
                var startPercent = progressStart + (int)(range * (startIndex / (double)total));
                Report(progress, startPercent, "Connecting to " + dbName + "...");
                cancellationToken.ThrowIfCancellationRequested();

                string? message = null;
                try
                {
                    var connectionString = BuildConnectionString(dbName);
                    await using (var connection = new SqlConnection(connectionString))
                    {
                        await connection.OpenAsync(cancellationToken);
                        if (connection.State != ConnectionState.Open)
                        {
                            message = dbName + ": failed to open.";
                            return (dbName, false, message);
                        }
                        await using (var cmd = new SqlCommand("SELECT 1", connection))
                        {
                            await cmd.ExecuteScalarAsync(cancellationToken);
                        }
                    }
                    message = dbName + " connected.";
                    return (dbName, true, null);
                }
                catch (SqlException ex)
                {
                    message = dbName + ": Error - " + ex.Message;
                    return (dbName, false, ex.Message);
                }
                catch (Exception ex)
                {
                    message = dbName + ": Error - " + ex.Message;
                    return (dbName, false, ex.Message);
                }
                finally
                {
                    var done = Interlocked.Increment(ref completed);
                    var percentDone = progressStart + (int)(range * (done / (double)total));
                    if (!string.IsNullOrEmpty(message))
                        Report(progress, percentDone, message);
                }
            }

            var results = await Task.WhenAll(DatabaseNames.Select(CheckDatabaseAsync));
            foreach (var result in results)
            {
                if (result.DbName == D42DatabaseName && !result.Success)
                {
                    d42DatabaseFailed = true;
                    d42DatabaseError = result.Error ?? result.DbName + ": failed to open.";
                }
            }

            Report(progress, progressEnd, d42DatabaseFailed ? "d42Database failed; other DBs checked." : "All databases checked.");
            if (d42DatabaseFailed)
                return new DatabaseInitResult(false, d42DatabaseError ?? "d42Database failed.");
            return new DatabaseInitResult(true, null);
        }
        catch (OperationCanceledException)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", "DatabaseService InitializeDatabase: Cancelled.");
            Report(progress, progressEnd, "Cancelled.");
            return new DatabaseInitResult(false, "Cancelled.");
        }
        catch (SqlException ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"DatabaseService InitializeDatabase: {ex.Message}");
            Report(progress, progressEnd, "Error: " + ex.Message);
            return new DatabaseInitResult(false, ex.Message);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"DatabaseService InitializeDatabase: {ex.Message}");
            Report(progress, progressEnd, "Error: " + ex.Message);
            return new DatabaseInitResult(false, ex.Message);
        }
    }

    private static void Report(System.IProgress<DatabaseProgress>? progress, int percent, string message)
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
