using System;
using System.Threading;
using System.Threading.Tasks;
using Surfer.ViewModels;

namespace Surfer.Services;

/// <summary>
/// Core-style MAM (Metadata / MAM) dialog data layer. Follows logic and coding style of
/// Surfer.Core.LegacyLogic (DialogMetaData, ComUsers_Permissions_Extract_12_MAM).
/// All public methods use try/catch and ErrorLogWrite; delegates to D42DataService for d42Database access.
/// </summary>
public static class MAMDataGet
{
    /// <summary>
    /// Load all dropdown data for the MAM dialog (categories, style, language, performer, album, publisher, author).
    /// Core: MAM dropdowns / getAngleArray_Main for metadata form.
    /// Returns (data, null) on success or (null, errorMessage) on failure.
    /// </summary>
    public static async Task<(D42DataService.MAMDropdownData? Data, string? ErrorMessage)> LoadAllDropdownDataForMAMAsync(
        string soundType,
        CancellationToken cancellationToken = default)
    {
        try
        {
            var data = await D42DataService.LoadAllDropdownDataForMAMAsync(soundType, cancellationToken).ConfigureAwait(false);
            return (data, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"MAM LoadAllDropdownDataForMAM: {ex.Message}");
            return (null, ex.Message);
        }
    }

    /// <summary>
    /// Load song detail for MAM dialog (one song by id). Core: metadata form load from t42Song/dt42song.
    /// Returns (detail, null) on success or (null, errorMessage) on failure.
    /// </summary>
    public static async Task<(SongDetailDto? Detail, string? ErrorMessage)> LoadSongDetailForMAMAsync(
        long songId,
        CancellationToken cancellationToken = default)
    {
        try
        {
            var detail = await D42DataService.LoadSongDetailAsync(songId, cancellationToken).ConfigureAwait(false);
            return (detail, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"MAM LoadSongDetail: {ex.Message}");
            return (null, ex.Message);
        }
    }

    /// <summary>Core: ComDB_MetaData PerformMetaDataAction("save") – update song metadata (title, shortInfo, year, version).</summary>
    public static async Task<(bool Success, string? ErrorMessage)> SaveSongForMAMAsync(long songId, string title, string shortInfo, string year, string version, CancellationToken cancellationToken = default)
    {
        try
        {
            var (success, error) = await D42DataService.UpdateSongDetailAsync(songId, title ?? "", shortInfo ?? "", year ?? "", version ?? "", cancellationToken).ConfigureAwait(false);
            return (success, error);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"MAM SaveSong: {ex.Message}");
            return (false, ex.Message);
        }
    }

    /// <summary>Form data for new song INSERT. Values from MAM dialog.</summary>
    public sealed record InsertSongFormData(
        string Title,
        string ShortInfo,
        string Year,
        string Version,
        string Performer,
        string Publisher,
        string Author1,
        string Author2,
        string Author3,
        string SongCategory,
        string Language,
        string Origin,
        long MsLength,
        int Volume,
        long Intro1Ms,
        long StartCueMs,
        long EndCueMs,
        long NextCueMs,
        long FadeCueMs,
        long LoopStartMs,
        long LoopEndMs);

    /// <summary>Core: new song INSERT – insert new song row; returns (newId, null) or (0, error).</summary>
    public static async Task<(long NewId, string? ErrorMessage)> InsertSongForMAMAsync(InsertSongFormData form, CancellationToken cancellationToken = default)
    {
        try
        {
            var (newId, error) = await D42DataService.InsertSongAsync(form, cancellationToken).ConfigureAwait(false);
            return (newId, error);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"MAM InsertSong: {ex.Message}");
            return (0, ex.Message);
        }
    }

    /// <summary>Core: recordDelete_Songs – delete song by id after confirm.</summary>
    public static async Task<(bool Success, string? ErrorMessage)> DeleteSongForMAMAsync(long songId, CancellationToken cancellationToken = default)
    {
        try
        {
            var (success, error) = await D42DataService.DeleteSongAsync(songId, cancellationToken).ConfigureAwait(false);
            return (success, error);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"MAM DeleteSong: {ex.Message}");
            return (false, ex.Message);
        }
    }

    /// <summary>Core: Save jingle/CLX metadata (title).</summary>
    public static async Task<(bool Success, string? ErrorMessage)> SaveJingleOrCLXForMAMAsync(long id, string title, CancellationToken cancellationToken = default)
    {
        try
        {
            var (success, error) = await D42DataService.UpdateJingleOrCLXDetailAsync(id, title ?? "", cancellationToken).ConfigureAwait(false);
            return (success, error);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"MAM SaveJingleOrCLX: {ex.Message}");
            return (false, ex.Message);
        }
    }

    /// <summary>Core: Delete jingle/CLX by id.</summary>
    public static async Task<(bool Success, string? ErrorMessage)> DeleteJingleOrCLXForMAMAsync(long id, CancellationToken cancellationToken = default)
    {
        try
        {
            var (success, error) = await D42DataService.DeleteJingleOrCLXAsync(id, cancellationToken).ConfigureAwait(false);
            return (success, error);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"MAM DeleteJingleOrCLX: {ex.Message}");
            return (false, ex.Message);
        }
    }

    /// <summary>Core: Save voice metadata (title).</summary>
    public static async Task<(bool Success, string? ErrorMessage)> SaveVoiceForMAMAsync(long id, string title, CancellationToken cancellationToken = default)
    {
        try
        {
            var (success, error) = await D42DataService.UpdateVoiceDetailAsync(id, title ?? "", cancellationToken).ConfigureAwait(false);
            return (success, error);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"MAM SaveVoice: {ex.Message}");
            return (false, ex.Message);
        }
    }

    /// <summary>Core: Delete voice by id.</summary>
    public static async Task<(bool Success, string? ErrorMessage)> DeleteVoiceForMAMAsync(long id, CancellationToken cancellationToken = default)
    {
        try
        {
            var (success, error) = await D42DataService.DeleteVoiceAsync(id, cancellationToken).ConfigureAwait(false);
            return (success, error);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"MAM DeleteVoice: {ex.Message}");
            return (false, ex.Message);
        }
    }

    #region Core: setPermissionLayout_12_Mam, getFirstAvailableFlagButtonByPermission (placeholders)

    /// <summary>
    /// Core: setPermissionLayout_12_Mam – set MAM flag button permissions (D/S/C/V/R). UI binding in Avalonia; logic placeholder.
    /// </summary>
    public static void SetPermissionLayout_12_Mam(object? searchForm)
    {
        try
        {
            // Core: form.btnFlagButton[0..4].Enabled = GlobalPermissions.PERM_APP_12_mam_flag_* – kihagyva; VM/View bind visibility.
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"MAM SetPermissionLayout_12_Mam: {ex.Message}");
        }
    }

    /// <summary>
    /// Core: getFirstAvailableFlagButtonByPermission – first enabled flag index (0=D, 1=S, 2=C, 3=V, 4=R). Returns -1 if none.
    /// </summary>
    public static int GetFirstAvailableFlagButtonByPermission()
    {
        try
        {
            // Placeholder: when permissions are wired, return first enabled index; else 0 (songs).
            return 0;
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"MAM GetFirstAvailableFlagButtonByPermission: {ex.Message}");
            return -1;
        }
    }

    /// <summary>
    /// Core: getFirstAvailableFieldGroupByFlagIndexAndPermission – field group index by flag button and permissions.
    /// </summary>
    public static int GetFirstAvailableFieldGroupByFlagIndexAndPermission(int buttonIndex)
    {
        try
        {
            switch (buttonIndex)
            {
                case 0: return 0; // songs
                case 1: return 0; // jingles
                case 2: return 7; // CLX
                case 3: return 0; // voice
                case 4: return -1; // R
                default: return -1;
            }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"MAM GetFirstAvailableFieldGroupByFlagIndexAndPermission: {ex.Message}");
            return -1;
        }
    }

    #endregion
}
