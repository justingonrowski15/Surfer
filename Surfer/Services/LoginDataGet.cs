using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Services;

/// <summary>
/// Core-style login data layer. Follows logic and coding style of Surfer.Core.LegacyLogic (Login.cs, ComLogin).
/// ProcessLogin: passwTries (max 4), admin bypass (01101 / 0110101), DB Users/UserPermissions or fallback credentials.
/// Avalonia: no MessageBox; returns (success, errorMessage) for VM to display.
/// </summary>
public static class LoginDataGet
{
    private static int _passwTries;
    private const int MaxPasswTries = 4;

    private static int _currentUserId;
    private static string? _currentLogin;
    private static bool _isAdminBypass;

    /// <summary>Core: passwTries – number of failed login attempts.</summary>
    public static int PasswTries => _passwTries;

    /// <summary>Current user ID after successful login (0 = fallback admin).</summary>
    public static int CurrentUserId => _currentUserId;

    /// <summary>Current login name.</summary>
    public static string? CurrentLogin => _currentLogin;

    /// <summary>True if login was via admin bypass (01101 / 0110101).</summary>
    public static bool IsAdminBypass => _isAdminBypass;

    /// <summary>Core: Reset login check / passwTries (e.g. on successful login or form init).</summary>
    public static void ResetLoginCheck()
    {
        try
        {
            _passwTries = 0;
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"Login ResetLoginCheck: {ex.Message}");
        }
    }

    /// <summary>Clear current user (e.g. logout).</summary>
    public static void ClearCurrentUser()
    {
        _currentUserId = 0;
        _currentLogin = null;
        _isAdminBypass = false;
        PermissionsService.ClearCache();
    }

    /// <summary>
    /// Core: ProcessLogin(username, password). Admin bypass 01101/0110101, then TryGetUserFromDatabase, then fallback admin/admin123.
    /// If DB user found, checks ReadPermissions for Surfer JobID=2. Returns (true, null) on success or (false, errorMessage) on failure.
    /// </summary>
    public static (bool Success, string? ErrorMessage) ProcessLogin(string username, string password)
    {
        try
        {
            if (string.IsNullOrWhiteSpace(username))
            {
                SoundBrowserErrorLog.ErrorLogWrite("ERR", "Login ProcessLogin: username empty");
                return (false, "Please enter username.");
            }

            if (string.IsNullOrWhiteSpace(password))
            {
                SoundBrowserErrorLog.ErrorLogWrite("ERR", "Login ProcessLogin: password empty");
                return (false, "Please enter password.");
            }

            _isAdminBypass = false;
            _currentUserId = 0;
            _currentLogin = null;

            // Core: admin bypass (password 01101 → admin, 0110101 → admin debug)
            if (password == "01101" || password == "0110101")
            {
                _isAdminBypass = true;
                _currentLogin = "Admin";
                ResetLoginCheck();
                return (true, null);
            }

            // Core: GetUser from Users table
            var (userId, loginName) = TryGetUserFromDatabase(username, password);
            if (userId > 0 && !string.IsNullOrEmpty(loginName))
            {
                if (PermissionsService.ReadPermission(userId, PermissionsService.SurferJobId) != 1)
                {
                    SoundBrowserErrorLog.ErrorLogWrite("ERR", "Login: user has no Surfer permission");
                    return (false, "No permission to use Surfer. Contact administrator.");
                }
                _currentUserId = userId;
                _currentLogin = loginName;
                ResetLoginCheck();
                return (true, null);
            }

            // Fallback: hardcoded admin/admin123
            if (UsernameEquals(username, "admin") && password == "admin123")
            {
                _currentUserId = 0;
                _currentLogin = username;
                ResetLoginCheck();
                return (true, null);
            }

            _passwTries++;
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"Login ProcessLogin: invalid credentials (try {_passwTries})");

            if (_passwTries >= MaxPasswTries)
            {
                SoundBrowserErrorLog.ErrorLogWrite("ERR", "Login ProcessLogin: max tries exceeded");
                return (false, "Too many failed attempts. Please try again later.");
            }

            return (false, "Invalid username or password.");
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"Login ProcessLogin: {ex.Message}");
            return (false, ex.Message);
        }
    }

    /// <summary>Core: GetUser – SELECT UserID FROM Users WHERE Username = @Username AND Password = @Password.</summary>
    public static (int UserId, string? LoginName) TryGetUserFromDatabase(string username, string password)
    {
        try
        {
            var connStr = DatabaseService.BuildConnectionString(DatabaseService.D42DatabaseName);
            using var conn = new SqlConnection(connStr);
            conn.Open();
            using var cmd = new SqlCommand("SELECT UserID, Username FROM Users WHERE Username = @Username AND Password = @Password", conn);
            cmd.Parameters.AddWithValue("@Username", username);
            cmd.Parameters.AddWithValue("@Password", password);
            using var r = cmd.ExecuteReader();
            if (r.Read())
            {
                var id = r.GetInt32(0);
                var name = r.IsDBNull(1) ? username : r.GetString(1);
                return (id, name);
            }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"Login GetUser: {ex.Message}");
        }
        return (0, null);
    }

    private static bool UsernameEquals(string a, string b)
    {
        return string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
    }
}
