using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Data.SqlClient;

namespace Surfer.Services;

/// <summary>
/// Core-style permissions (ComUsers_Permissions_Extract). Reads UserPermissions for current user and job.
/// Surfer JobID = 2. Permission value 1 = allowed.
/// </summary>
public static class PermissionsService
{
    public const int SurferJobId = 2;

    private static int _cachedUserId = -1;
    private static int _cachedJobId = -1;
    private static int _cachedPermission = -1;

    /// <summary>Current user ID after login (0 = not logged in or fallback).</summary>
    public static int CurrentUserId => LoginDataGet.CurrentUserId;

    /// <summary>Current login name.</summary>
    public static string CurrentLogin => LoginDataGet.CurrentLogin ?? string.Empty;

    /// <summary>Whether current user has permission for Surfer (JobID=2). Admin bypass and DB permission = 1 both allow.</summary>
    public static bool HasSurferAccess()
    {
        if (LoginDataGet.IsAdminBypass) return true;
        return ReadPermission(CurrentUserId, SurferJobId) == 1;
    }

    /// <summary>Core: JobIDs for permission checks (ComUsers_Permissions_Extract).</summary>
    public const int JobIdPlaylistEditor = 3;
    public const int JobIdMusicScheduler = 6;
    public const int JobIdCommercials = 8;
    public const int JobIdNews = 9;
    public const int JobIdSimpleCLX = 10;
    public const int JobIdMAM = 12;

    /// <summary>Whether current user has access to the given job. Admin bypass or Permission=1 allows.</summary>
    public static bool HasAccessToJob(int jobId)
    {
        if (LoginDataGet.IsAdminBypass) return true;
        return ReadPermission(CurrentUserId, jobId) == 1;
    }

    /// <summary>Read permission for user/job from UserPermissions table. Returns 0 if no access or error.</summary>
    public static int ReadPermission(int userId, int jobId)
    {
        if (userId <= 0) return 0;
        if (_cachedUserId == userId && _cachedJobId == jobId) return _cachedPermission;
        try
        {
            var connStr = DatabaseService.BuildConnectionString(DatabaseService.D42DatabaseName);
            using var conn = new SqlConnection(connStr);
            conn.Open();
            using var cmd = new SqlCommand(
                "SELECT Permission FROM UserPermissions WHERE UserID = @UserID AND JobID = @JobID", conn);
            cmd.Parameters.AddWithValue("@UserID", userId);
            cmd.Parameters.AddWithValue("@JobID", jobId);
            var result = cmd.ExecuteScalar();
            _cachedUserId = userId;
            _cachedJobId = jobId;
            _cachedPermission = result != null && result != DBNull.Value ? Convert.ToInt32(result) : 0;
            return _cachedPermission;
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("PERM", $"ReadPermission: {ex.Message}");
            _cachedPermission = 0;
            return 0;
        }
    }

    /// <summary>Clear permission cache (e.g. after logout).</summary>
    public static void ClearCache()
    {
        _cachedUserId = -1;
        _cachedJobId = -1;
        _cachedPermission = -1;
    }

    /// <summary>Check if user has MAM flag permission (D/S/C/V/R). Admin bypass allows all.</summary>
    public static bool HasMamFlagPermission(string flag)
    {
        if (LoginDataGet.IsAdminBypass) return true;
        if (CurrentUserId <= 0) return false;
        
        try
        {
            var connStr = DatabaseService.BuildConnectionString(DatabaseService.D42DatabaseName);
            using var conn = new SqlConnection(connStr);
            conn.Open();
            // Check if user has MAM access (JobID=12) and the specific flag permission
            // The Command field contains strings like "mam_flag_D", "mam_flag_S", etc.
            using var cmd = new SqlCommand(
                "SELECT COUNT(*) FROM UserPermissions WHERE UserID = @UserID AND JobID = @JobID AND Command LIKE @FlagPattern", conn);
            cmd.Parameters.AddWithValue("@UserID", CurrentUserId);
            cmd.Parameters.AddWithValue("@JobID", JobIdMAM);
            cmd.Parameters.AddWithValue("@FlagPattern", $"%mam_flag_{flag}%");
            var result = cmd.ExecuteScalar();
            return result != null && Convert.ToInt32(result) > 0;
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("PERM", $"HasMamFlagPermission: {ex.Message}");
            return false;
        }
    }

    /// <summary>Get MAM flag permissions as a dictionary. Returns true for each flag the user has access to.</summary>
    public static Dictionary<string, bool> GetMamFlagPermissions()
    {
        var result = new Dictionary<string, bool>
        {
            { "D", false },
            { "S", false },
            { "C", false },
            { "V", false },
            { "R", false }
        };

        if (LoginDataGet.IsAdminBypass)
        {
            // Admin bypass: all flags enabled
            foreach (var key in result.Keys.ToList())
                result[key] = true;
            return result;
        }

        if (CurrentUserId <= 0) return result;

        try
        {
            var connStr = DatabaseService.BuildConnectionString(DatabaseService.D42DatabaseName);
            using var conn = new SqlConnection(connStr);
            conn.Open();
            using var cmd = new SqlCommand(
                "SELECT Command FROM UserPermissions WHERE UserID = @UserID AND JobID = @JobID", conn);
            cmd.Parameters.AddWithValue("@UserID", CurrentUserId);
            cmd.Parameters.AddWithValue("@JobID", JobIdMAM);
            using var reader = cmd.ExecuteReader();
            while (reader.Read())
            {
                if (!reader.IsDBNull(0))
                {
                    var command = reader.GetString(0);
                    if (command.Contains("mam_flag_D")) result["D"] = true;
                    if (command.Contains("mam_flag_S")) result["S"] = true;
                    if (command.Contains("mam_flag_C")) result["C"] = true;
                    if (command.Contains("mam_flag_V")) result["V"] = true;
                    if (command.Contains("mam_flag_R")) result["R"] = true;
                }
            }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("PERM", $"GetMamFlagPermissions: {ex.Message}");
        }

        return result;
    }

    /// <summary>Check if user has MAM tab permission (e.g. mam_00_D, mam_01_D). Admin bypass allows. If user has no mam_XX_* tab permissions (legacy), allow all.</summary>
    public static bool HasMamTabPermission(string code)
    {
        if (LoginDataGet.IsAdminBypass) return true;
        if (CurrentUserId <= 0) return false;
        if (string.IsNullOrWhiteSpace(code)) return false;

        try
        {
            var connStr = DatabaseService.BuildConnectionString(DatabaseService.D42DatabaseName);
            using var conn = new SqlConnection(connStr);
            conn.Open();

            // Load all MAM commands for this user
            using var cmd = new SqlCommand(
                "SELECT Command FROM UserPermissions WHERE UserID = @UserID AND JobID = @JobID", conn);
            cmd.Parameters.AddWithValue("@UserID", CurrentUserId);
            cmd.Parameters.AddWithValue("@JobID", JobIdMAM);
            using var reader = cmd.ExecuteReader();
            var tabCodes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            while (reader.Read())
            {
                if (!reader.IsDBNull(0))
                {
                    var c = reader.GetString(0);
                    if (c.StartsWith("mam_", StringComparison.OrdinalIgnoreCase) && c.Length > 6 && char.IsDigit(c[4]))
                        tabCodes.Add(c);
                }
            }

            // Legacy: no mam_XX_Y tab permissions = allow all
            if (tabCodes.Count == 0) return true;
            return tabCodes.Contains(code);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("PERM", $"HasMamTabPermission: {ex.Message}");
            return true; // fallback allow on error
        }
    }

    /// <summary>Get permission code for MAM tab. SoundType: Song->D, Jingles->S, CLX->C, Voice->V. Tab: BasicData=00, Content=01, SCS=02, Production=03, OnAir=04, Connection=05, Provys=06, Properties=07, Categories=08, Trash=10. CLX uses 07 for BasicData.</summary>
    public static string GetMamTabPermissionCode(string soundType, string tabName)
    {
        var flag = soundType switch { "Song" => "D", "Jingles" => "S", "CLX" => "C", "Voice" => "V", "Commercials" => "R", _ => "D" };
        if (string.Equals(flag, "C", StringComparison.OrdinalIgnoreCase) && string.Equals(tabName, "BasicData", StringComparison.OrdinalIgnoreCase))
            return "mam_07_C";
        if (string.Equals(flag, "C", StringComparison.OrdinalIgnoreCase) && string.Equals(tabName, "Categories", StringComparison.OrdinalIgnoreCase))
            return "mam_08_C";
        var tabNum = tabName switch
        {
            "BasicData" => "00", "Content" => "01", "SCS" => "02", "Production" => "03", "OnAir" => "04",
            "Connection" => "05", "Provys" => "06", "Properties" => "07", "Categories" => "08", "Trash" => "10",
            _ => "00"
        };
        return $"mam_{tabNum}_{flag}";
    }
}
