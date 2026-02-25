using System;
using System.Collections.Generic;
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

    /// <summary>Form data for existing song UPDATE. Values from MAM dialog.</summary>
    public sealed record UpdateSongFormData(
        string Title,
        string ShortInfo,
        string Year,
        string Version,
        string Performer,
        string Publisher,
        string Author1,
        string SongCategory,
        string Style,
        string Language,
        string Origin,
        string Ages,
        string Mttv,
        string Genre,
        long Intro1Ms,
        long StartCueMs,
        long EndCueMs,
        long NextCueMs,
        long FadeCueMs,
        long LoopStartMs,
        long LoopEndMs,
        int Volume,
        int Bpm,
        long MsLength,
        string? FilterCommand = null,
        int RadioId = 0,
        string? ContentText = null,
        string? ContentDescription = null,
        string? ContentKeywords = null,
        string? ScsFeaturing = null,
        string? ScsFeaturingBiographicalData = null,
        string? ScsFeaturingRole = null,
        string? ScsEditor = null,
        string? ScsEditor2 = null,
        string? ScsCast = null,
        string? RecordingTime = null,
        string? PlaceOfRecording = null,
        string? ModeOfRecording = null,
        string? Digitalizer = null,
        string? ModTime = null,
        string? ModPlace = null,
        string? ModMode = null,
        string? Modifier = null,
        string? Source = null,
        string? Quality = null,
        string? MfnIdentifier = null,
        string? ArchiveRegisteredBy = null,
        string? DataEntryTime = null,
        string? PlaceOfDataEntry = null,
        string? ModeOfDataEntry = null,
        string? RegisteredBy = null,
        string? DataEntryModTime = null,
        string? DataEntryModPlace = null,
        string? DataEntryModMode = null,
        string? DataEntryModifier = null,
        string? LectoredBy = null,
        string? ValidityDate = null,
        string? CopyrightsValidThrough = null,
        string? FirstOnAirDate = null,
        string? FirstOnAirTime = null,
        string? FirstOnAirRadio = null,
        string? LastOnAirDate = null,
        string? LastOnAirTime = null,
        string? LastOnAirRadio = null,
        string? AdditionalOnAirDates = null,
        string? AdditionalOnAirTimes = null,
        string? AdditionalOnAirRadios = null,
        string? ConnectionType = null,
        string? Origins = null,
        string? OriginsTime = null,
        string? Rights = null,
        string? InternalRights = null,
        string? ExternalRights = null,
        string? ProvysId = null,
        string? ProvysAdditionalInfo = null);

    /// <summary>Core: ComDB_MetaData PerformMetaDataAction("save") – update song metadata for existing song.</summary>
    public static async Task<(bool Success, string? ErrorMessage)> SaveSongForMAMAsync(long songId, UpdateSongFormData form, CancellationToken cancellationToken = default)
    {
        try
        {
            var (success, error) = await D42DataService.UpdateSongDetailAsync(songId, form, cancellationToken).ConfigureAwait(false);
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
        string Genre,
        long MsLength,
        int Volume,
        long Intro1Ms,
        long StartCueMs,
        long EndCueMs,
        long NextCueMs,
        long FadeCueMs,
        long LoopStartMs,
        long LoopEndMs,
        string? FilterCommand = null,
        int RadioId = 0);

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

    /// <summary>Core: Save jingle/CLX metadata (title). Jingles use dt42Jingle, CLX use strCLXComp. For CLX, composition fields opener/bedLoop/vish/closer are persisted. For Jingle, md_07_Intro1 (introMs) is persisted when column exists.</summary>
    public static async Task<(bool Success, string? ErrorMessage)> SaveJingleOrCLXForMAMAsync(long id, string title, bool isJingle = true, long jingleIntroMs = 0, string? clxOpener = null, string? clxBedLoop = null, string? clxVish = null, string? clxCloser = null, CancellationToken cancellationToken = default)
    {
        try
        {
            var (success, error) = await D42DataService.UpdateJingleOrCLXDetailAsync(id, title ?? "", isJingle, jingleIntroMs, clxOpener ?? "", clxBedLoop ?? "", clxVish ?? "", clxCloser ?? "", cancellationToken).ConfigureAwait(false);
            return (success, error);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"MAM SaveJingleOrCLX: {ex.Message}");
            return (false, ex.Message);
        }
    }

    /// <summary>Core: Delete jingle/CLX by id. Jingles use dt42Jingle, CLX use strCLXComp.</summary>
    public static async Task<(bool Success, string? ErrorMessage)> DeleteJingleOrCLXForMAMAsync(long id, bool isJingle = true, CancellationToken cancellationToken = default)
    {
        try
        {
            var (success, error) = await D42DataService.DeleteJingleOrCLXAsync(id, isJingle, cancellationToken).ConfigureAwait(false);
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

    #region Core: setPermissionLayout_12_Mam, getFirstAvailableFlagButtonByPermission

    /// <summary>
    /// Core: setPermissionLayout_12_Mam – set MAM flag button permissions (D/S/C/V/R). 
    /// Returns dictionary with flag permissions for UI binding in Avalonia ViewModels.
    /// </summary>
    public static void SetPermissionLayout_12_Mam(object? searchForm)
    {
        try
        {
            // Core: form.btnFlagButton[0..4].Enabled = GlobalPermissions.PERM_APP_12_mam_flag_*
            // In Avalonia, ViewModels bind to permission properties; this method is kept for compatibility.
            // ViewModels should call GetMamFlagPermissions() or check HasMamFlagPermission() directly.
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
            var permissions = PermissionsService.GetMamFlagPermissions();
            
            // Check flags in order: D, S, C, V, R
            if (permissions.TryGetValue("D", out var d) && d) return 0;
            if (permissions.TryGetValue("S", out var s) && s) return 1;
            if (permissions.TryGetValue("C", out var c) && c) return 2;
            if (permissions.TryGetValue("V", out var v) && v) return 3;
            if (permissions.TryGetValue("R", out var r) && r) return 4;
            
            // Fallback: if user has MAM access but no specific flags, default to songs (D)
            if (PermissionsService.HasAccessToJob(PermissionsService.JobIdMAM))
                return 0;
            
            return -1;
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
