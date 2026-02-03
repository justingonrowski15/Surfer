using System;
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
}
