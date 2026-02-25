using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Data.SqlClient;
using Surfer.ViewModels;

namespace Surfer.Services;

/// <summary>
/// Core-style Sound Browser data layer. Follows logic and coding style of Surfer.Core.LegacyLogic (modSoundBrowser_DataGet).
/// All public methods use try/catch and ErrorLogWrite; delegates to D42DataService for d42Database access.
/// </summary>
public static class SoundBrowserDataGet
{
    // Core-style public state (lastUpdated_*, QUERY_FastSearch)
    public static long lastUpdated_Offset;
    public static long lastUpdated_UAC;
    public static long lastUpdated_Songs;
    public static long lastUpdated_Jingles;
    public static long lastUpdated_CLX;
    public static long lastUpdated_Voices;
    public static string QUERY_FastSearch = string.Empty;

    // Lookup arrays: id -> title (Core: getAngleArray_Main, getAvailableElementString)
    private static readonly object LookupLock = new();
    private static Dictionary<long, string> _categoryById = new();
    private static Dictionary<long, string> _performerById = new();
    private static Dictionary<long, string> _styleById = new();
    private static Dictionary<long, string> _languageById = new();
    private static Dictionary<long, string> _tempoById = new();
    private static Dictionary<long, string> _authorById = new();
    private static Dictionary<long, string> _publisherById = new();

    private static string ConnectionString => DatabaseService.BuildConnectionString(DatabaseService.D42DatabaseName);

    #region GetSongCategory (Core: GetSongCategory, GetSongCategory_NormalUser / AdminUser)

    /// <summary>
    /// Load song categories for Sound Browser left panel. Core: GetSongCategory.
    /// Returns (list, null) on success or (empty list, errorMessage) on failure.
    /// </summary>
    public static async Task<(IReadOnlyList<CategoryItem> Categories, string? ErrorMessage)> GetSongCategoryAsync(
        CancellationToken cancellationToken = default)
    {
        try
        {
            var (categories, errorMessage) = await D42DataService.LoadCategoriesAsync(cancellationToken).ConfigureAwait(false);
            if (errorMessage != null)
            {
                SoundBrowserErrorLog.ErrorLogWrite("OPT - ERR", $"GetSongCategory: {errorMessage}");
                return (Array.Empty<CategoryItem>(), errorMessage);
            }
            return (categories, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("OPT - ERR", $"GetSongCategory: {ex.Message}");
            return (Array.Empty<CategoryItem>(), ex.Message);
        }
    }

    #endregion

    #region Load songs (Core: fillSoundBrowser, setFlexRecordset_Player with SongFlxQuery)

    /// <summary>
    /// Load songs for Sound Browser list panel, optionally filtered by category and search text.
    /// Core: song list query, QUERY_FastSearch for fast (inline) search.
    /// Returns (list, null) on success or (empty list, errorMessage) on failure.
    /// </summary>
    public static async Task<(IReadOnlyList<SongItem> Songs, string? ErrorMessage)> LoadSongsAsync(
        string? categoryName = null,
        string? searchText = null,
        int? limit = null,
        int? offset = null,
        CancellationToken cancellationToken = default)
    {
        try
        {
            var filter = string.IsNullOrWhiteSpace(categoryName) || string.Equals(categoryName, "All song", StringComparison.OrdinalIgnoreCase)
                ? null
                : categoryName;
            QUERY_FastSearch = searchText ?? string.Empty;
            var (songs, errorMessage) = await D42DataService.LoadSongsAsync(
                categoryName: filter,
                searchText: searchText,
                limit: limit,
                offset: offset,
                cancellationToken: cancellationToken).ConfigureAwait(false);
            if (errorMessage != null)
            {
                SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser LoadSongs: {errorMessage}");
                return (Array.Empty<SongItem>(), errorMessage);
            }
            lastUpdated_Songs = DateTime.UtcNow.Ticks;
            return (songs, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser LoadSongs: {ex.Message}");
            return (Array.Empty<SongItem>(), ex.Message);
        }
    }

    /// <summary>
    /// Core: SongFlxQuery_Player – reference query string for song grid (dt42song columns).
    /// </summary>
    public static string SongFlxQuery_Player()
    {
        try
        {
            return "SELECT md_00_Title AS Előadó, md_00_Title AS Dalcím, md_00_Version AS Verzió, " +
                   "md_01_ShortInfo AS Info, md_00_Title AS Hossz, md_00_Title AS Intro, " +
                   "md_00_Title AS Bpm, md_00_DataID, md_00_Perf1ID, md_00_Perf2ID, " +
                   "md_07_StartCue, md_07_Intro1, md_07_Intro2, md_00_ID, " +
                   "md_07_FadeCue, md_07_NextCue, md_07_EndCue, md_00_MSLength, " +
                   "md_03_RecordDate, md_03_RecordUser, md_03_RecordModifyUser, " +
                   "md_07_PrimCat, md_00_Year, md_00_Language, md_07_NoPlay, md_07_Style, " +
                   "md_07_Tempo, md_07_StartTempo, md_07_EndTempo, md_07_OpeningMode, " +
                   "md_07_ClosingMode, md_07_Fit, md_07_Bpm, md_00_Media, md_00_Publisher, " +
                   "md_00_Author1, md_00_Author2, md_00_Author3, md_00_Volume, " +
                   "md_07_LoopStart, md_07_LoopEnd, md_07_HookStart, md_07_HookEnd, " +
                   "md_07_HighCat, md_03_RecordDate as rd, md_03_RecordModifyDate, " +
                   "md_00_Title AS Lp, md_00_Title AS Te, md_00_Version as fksearch, " +
                   "md_01_Description, md_01_ShortInfo, md_07_PowerIntroID, " +
                   "md_07_PowerIntroPos, md_07_PowerIntroDuck, md_07_PowerIntroTitle, " +
                   "md_00_Perf3ID, md_00_CollabMode, md_00_Version as fkselected, " +
                   "md_00_FirstDay, md_00_LastDay, md_00_DayOfDeletion, md_00_Format, " +
                   "md_00_TitleTranslated, md_00_TitleAlt, md_00_TitleItem, " +
                   "md_00_Title AS fkAuthor, md_00_ExtID, md_00_DataID " +
                   "FROM dt42song WHERE md_00_DataID > 0";
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SongFlxQuery_Player: {ex.Message}");
            return string.Empty;
        }
    }

    #endregion

    #region SetTableArray_* (Core: setTableArray_Category, setTableArray_Performers, etc.)

    public static async Task SetTableArray_CategoryAsync(CancellationToken cancellationToken = default)
    {
        try
        {
            var dict = await LoadIdTitleLookupAsync("tblMDSongCategory", cancellationToken).ConfigureAwait(false);
            lock (LookupLock) { _categoryById = dict; }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser setTableArray_Category: {ex.Message}");
        }
    }

    public static async Task SetTableArray_PerformersAsync(CancellationToken cancellationToken = default)
    {
        try
        {
            var dict = await LoadIdTitleLookupAsync("tblMDPerformer", cancellationToken).ConfigureAwait(false);
            lock (LookupLock) { _performerById = dict; }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser setTableArray_Performers: {ex.Message}");
        }
    }

    public static async Task SetTableArray_StyleAsync(CancellationToken cancellationToken = default)
    {
        try
        {
            var dict = await LoadIdTitleLookupAsync("tblMDSongStyle", cancellationToken).ConfigureAwait(false);
            lock (LookupLock) { _styleById = dict; }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser setTableArray_Style: {ex.Message}");
        }
    }

    public static async Task SetTableArray_LanguageAsync(CancellationToken cancellationToken = default)
    {
        try
        {
            var dict = await LoadIdTitleLookupAsync("tblMDLanguage", cancellationToken).ConfigureAwait(false);
            lock (LookupLock) { _languageById = dict; }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser setTableArray_Language: {ex.Message}");
        }
    }

    public static async Task SetTableArray_TempoAsync(CancellationToken cancellationToken = default)
    {
        try
        {
            var dict = await LoadIdTitleLookupAsync("tblMDSongTempo", cancellationToken).ConfigureAwait(false);
            lock (LookupLock) { _tempoById = dict; }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser setTableArray_Tempo: {ex.Message}");
        }
    }

    public static async Task SetTableArray_AuthorAsync(CancellationToken cancellationToken = default)
    {
        try
        {
            var dict = await LoadIdTitleLookupAsync("tblMDAuthor", cancellationToken).ConfigureAwait(false);
            lock (LookupLock) { _authorById = dict; }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser setTableArray_Author: {ex.Message}");
        }
    }

    public static async Task SetTableArray_PublisherAsync(CancellationToken cancellationToken = default)
    {
        try
        {
            var dict = await LoadIdTitleLookupAsync("tblMDPublisher", cancellationToken).ConfigureAwait(false);
            lock (LookupLock) { _publisherById = dict; }
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser setTableArray_Publisher: {ex.Message}");
        }
    }

    private static async Task<Dictionary<long, string>> LoadIdTitleLookupAsync(string tableName, CancellationToken ct)
    {
        var dict = new Dictionary<long, string>();
        await using var connection = new SqlConnection(ConnectionString);
        await connection.OpenAsync(ct).ConfigureAwait(false);
        var sql = $"SELECT ID, title FROM [{tableName}] ORDER BY title";
        await using var cmd = new SqlCommand(sql, connection);
        await using var reader = await cmd.ExecuteReaderAsync(ct).ConfigureAwait(false);
        var idOrd = reader.GetOrdinal("ID");
        var titleOrd = reader.GetOrdinal("title");
        while (await reader.ReadAsync(ct).ConfigureAwait(false))
        {
            var id = reader.IsDBNull(idOrd) ? 0L : Convert.ToInt64(reader.GetValue(idOrd));
            var title = reader.IsDBNull(titleOrd) ? "" : reader.GetString(titleOrd);
            if (!dict.ContainsKey(id))
                dict[id] = title ?? "";
        }
        return dict;
    }

    #endregion

    #region GetThis* (Core: getThisPerformer, getThisCategory, getThisStyle, etc.)

    public static string GetThisPerformer(long id)
    {
        try
        {
            if (id == 0) return string.Empty;
            lock (LookupLock)
                return _performerById.TryGetValue(id, out var t) ? t : string.Empty;
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser getThisPerformer: {ex.Message}");
            return string.Empty;
        }
    }

    public static string GetThisCategory(int id)
    {
        try
        {
            if (id == 0) return string.Empty;
            lock (LookupLock)
                return _categoryById.TryGetValue(id, out var t) ? t : string.Empty;
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser getThisCategory: {ex.Message}");
            return string.Empty;
        }
    }

    public static string GetThisStyle(int id)
    {
        try
        {
            if (id == 0) return string.Empty;
            lock (LookupLock)
                return _styleById.TryGetValue(id, out var t) ? t : string.Empty;
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser getThisStyle: {ex.Message}");
            return string.Empty;
        }
    }

    public static string GetThisLanguage(int id)
    {
        try
        {
            if (id == 0) return string.Empty;
            lock (LookupLock)
                return _languageById.TryGetValue(id, out var t) ? t : string.Empty;
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser getThisLanguage: {ex.Message}");
            return string.Empty;
        }
    }

    public static string GetThisTempo(int id)
    {
        try
        {
            if (id == 0) return string.Empty;
            lock (LookupLock)
                return _tempoById.TryGetValue(id, out var t) ? t : string.Empty;
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser getThisTempo: {ex.Message}");
            return string.Empty;
        }
    }

    public static string GetThisAuthor(long id)
    {
        try
        {
            if (id == 0) return string.Empty;
            lock (LookupLock)
                return _authorById.TryGetValue(id, out var t) ? t : string.Empty;
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser getThisAuthor: {ex.Message}");
            return string.Empty;
        }
    }

    public static string GetThisPublisher(long id)
    {
        try
        {
            if (id == 0) return string.Empty;
            lock (LookupLock)
                return _publisherById.TryGetValue(id, out var t) ? t : string.Empty;
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser getThisPublisher: {ex.Message}");
            return string.Empty;
        }
    }

    #endregion

    #region Jingles (Core: GetSignalGroups, DataGetSignal, signalFlxQuery)

    /// <summary>
    /// Load jingle categories for Sound Browser left panel. Core: GetSignalGroups_NormalUser / AdminUser.
    /// Returns (list, null) on success or (empty list, errorMessage) on failure.
    /// </summary>
    public static async Task<(IReadOnlyList<JingleCategoryItem> Categories, string? ErrorMessage)> GetJingleCategoriesAsync(
        CancellationToken cancellationToken = default)
    {
        try
        {
            var (categories, errorMessage) = await D42DataService.LoadJingleCategoriesAsync(cancellationToken).ConfigureAwait(false);
            if (errorMessage != null)
            {
                SoundBrowserErrorLog.ErrorLogWrite("OPT - ERR", $"SoundBrowser GetJingleCategories: {errorMessage}");
                return (Array.Empty<JingleCategoryItem>(), errorMessage);
            }
            lastUpdated_Jingles = DateTime.UtcNow.Ticks;
            return (categories, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("OPT - ERR", $"SoundBrowser GetJingleCategories: {ex.Message}");
            return (Array.Empty<JingleCategoryItem>(), ex.Message);
        }
    }

    /// <summary>
    /// Load jingles for list panel, optionally filtered by category. Core: DataGetSignal.
    /// Returns (list, null) on success or (empty list, errorMessage) on failure.
    /// </summary>
    public static async Task<(IReadOnlyList<JingleItem> Jingles, string? ErrorMessage)> LoadJinglesAsync(
        long? categoryId = null,
        int? limit = null,
        int? offset = null,
        CancellationToken cancellationToken = default)
    {
        try
        {
            var (jingles, errorMessage) = await D42DataService.LoadJinglesAsync(categoryId, limit, offset, cancellationToken).ConfigureAwait(false);
            if (errorMessage != null)
            {
                SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser LoadJingles: {errorMessage}");
                return (Array.Empty<JingleItem>(), errorMessage);
            }
            lastUpdated_Jingles = DateTime.UtcNow.Ticks;
            return (jingles, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser LoadJingles: {ex.Message}");
            return (Array.Empty<JingleItem>(), ex.Message);
        }
    }

    /// <summary>
    /// Core: signalFlxQuery – reference query string for jingle/signal grid (dt42Jingle columns).
    /// </summary>
    public static string SignalFlxQuery()
    {
        try
        {
            return "SELECT md_00_Title AS Title, md_00_Title AS Length, md_00_MSLength, md_00_ID, " +
                   "md_07_NextCue, md_07_FadeCue, md_00_Title AS Intro, md_03_RecordDate, md_03_RecordModifyDate, " +
                   "md_03_RecordUser, md_03_RecordModifyUser, md_00_JingleGroup, md_00_FirstDay AS fk2, " +
                   "md_00_LastDay AS fk3, md_00_DayOfDeletion AS fk4, md_07_Intro1, md_00_Volume, " +
                   "md_00_Title AS srch, md_00_Title AS fkselected, md_00_Volume AS fkStartCue, " +
                   "md_00_Volume AS fkEndCue, md_00_Format, md_00_ExtID, md_00_ID " +
                   "FROM dt42Jingle WHERE md_00_ID > 0";
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser SignalFlxQuery: {ex.Message}");
            return string.Empty;
        }
    }

    #endregion

    #region CLX (Core: GetCLXGroups, DataGetCLX, initCLXLength)

    /// <summary>
    /// Load CLX categories for Sound Browser left panel. Core: GetCLXGroups_NormalUser / AdminUser.
    /// Returns (list, null) on success or (empty list, errorMessage) on failure.
    /// </summary>
    public static async Task<(IReadOnlyList<CLXCategoryItem> Categories, string? ErrorMessage)> GetCLXCategoriesAsync(
        CancellationToken cancellationToken = default)
    {
        try
        {
            var (categories, errorMessage) = await D42DataService.LoadCLXCategoriesAsync(cancellationToken).ConfigureAwait(false);
            if (errorMessage != null)
            {
                SoundBrowserErrorLog.ErrorLogWrite("OPT - ERR", $"SoundBrowser GetCLXCategories: {errorMessage}");
                return (Array.Empty<CLXCategoryItem>(), errorMessage);
            }
            lastUpdated_CLX = DateTime.UtcNow.Ticks;
            return (categories, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("OPT - ERR", $"SoundBrowser GetCLXCategories: {ex.Message}");
            return (Array.Empty<CLXCategoryItem>(), ex.Message);
        }
    }

    /// <summary>
    /// Load CLX items for list panel, optionally filtered by category. Core: DataGetCLX.
    /// Returns (list, null) on success or (empty list, errorMessage) on failure.
    /// </summary>
    public static async Task<(IReadOnlyList<CLXItem> Items, string? ErrorMessage)> LoadCLXItemsAsync(
        long? categoryId,
        int? limit = null,
        int? offset = null,
        CancellationToken cancellationToken = default)
    {
        try
        {
            var (items, errorMessage) = await D42DataService.LoadCLXItemsAsync(categoryId, limit, offset, cancellationToken).ConfigureAwait(false);
            if (errorMessage != null)
            {
                SoundBrowserErrorLog.ErrorLogWrite("PLAYER - ERR", $"SoundBrowser LoadCLXItems: {errorMessage}");
                return (Array.Empty<CLXItem>(), errorMessage);
            }
            lastUpdated_CLX = DateTime.UtcNow.Ticks;
            return (items, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("PLAYER - ERR", $"SoundBrowser LoadCLXItems: {ex.Message}");
            return (Array.Empty<CLXItem>(), ex.Message);
        }
    }

    /// <summary>
    /// Core: initCLXLength – compute effective CLX length from begin/end lengths (defNextCLXInTime = 2000 ms).
    /// </summary>
    public static long InitCLXLength(long beginLength, long endLength)
    {
        try
        {
            const long defNextCLXInTime = 2000;
            if (beginLength > 0 && endLength > 0)
                return (beginLength + endLength) - 2 * defNextCLXInTime;
            if (beginLength > 0 && endLength <= 0)
                return beginLength - defNextCLXInTime;
            if (beginLength <= 0 && endLength > 0)
                return endLength - defNextCLXInTime;
            return 0;
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("PLAYER - ERR", $"SoundBrowser InitCLXLength: {ex.Message}");
            return 0;
        }
    }

    #endregion

    #region Voice (Core: GetVoiceGroups, DataGetVoice)

    /// <summary>
    /// Load Voice categories for Sound Browser left panel. Core: GetVoiceGroups_NormalUser / AdminUser.
    /// Returns (list, null) on success or (empty list, errorMessage) on failure.
    /// </summary>
    public static async Task<(IReadOnlyList<VoiceCategoryItem> Categories, string? ErrorMessage)> GetVoiceCategoriesAsync(
        CancellationToken cancellationToken = default)
    {
        try
        {
            var (categories, errorMessage) = await D42DataService.LoadVoiceCategoriesAsync(cancellationToken).ConfigureAwait(false);
            if (errorMessage != null)
            {
                SoundBrowserErrorLog.ErrorLogWrite("OPT - ERR", $"SoundBrowser GetVoiceCategories: {errorMessage}");
                return (Array.Empty<VoiceCategoryItem>(), errorMessage);
            }
            lastUpdated_Voices = DateTime.UtcNow.Ticks;
            return (categories, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("OPT - ERR", $"SoundBrowser GetVoiceCategories: {ex.Message}");
            return (Array.Empty<VoiceCategoryItem>(), ex.Message);
        }
    }

    /// <summary>
    /// Load Voice items for list panel, optionally filtered by category. Core: DataGetVoice.
    /// Returns (list, null) on success or (empty list, errorMessage) on failure.
    /// </summary>
    public static async Task<(IReadOnlyList<VoiceItem> Items, string? ErrorMessage)> LoadVoiceItemsAsync(
        long? categoryId,
        int? limit = null,
        int? offset = null,
        CancellationToken cancellationToken = default)
    {
        try
        {
            var (items, errorMessage) = await D42DataService.LoadVoiceItemsAsync(categoryId, limit, offset, cancellationToken).ConfigureAwait(false);
            if (errorMessage != null)
            {
                SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser LoadVoiceItems: {errorMessage}");
                return (Array.Empty<VoiceItem>(), errorMessage);
            }
            lastUpdated_Voices = DateTime.UtcNow.Ticks;
            return (items, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser LoadVoiceItems: {ex.Message}");
            return (Array.Empty<VoiceItem>(), ex.Message);
        }
    }

    #endregion

    #region Wavs (Core: flxMp3Path, flxMp3, defSoundBrowserPath – file-system only)

    /// <summary>
    /// Load WAV folders for Sound Browser left panel. Core: Sound Browser path / flxMp3Path.
    /// Returns (list, null) on success or (empty list, errorMessage) on failure.
    /// </summary>
    public static async Task<(IReadOnlyList<WavFolderItem> Folders, string? ErrorMessage)> GetWavFoldersAsync(
        CancellationToken cancellationToken = default)
    {
        try
        {
            var (folders, errorMessage) = await WavDataService.LoadFoldersAsync(cancellationToken).ConfigureAwait(false);
            if (errorMessage != null)
            {
                SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser GetWavFolders: {errorMessage}");
                return (Array.Empty<WavFolderItem>(), errorMessage);
            }
            return (folders, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser GetWavFolders: {ex.Message}");
            return (Array.Empty<WavFolderItem>(), ex.Message);
        }
    }

    /// <summary>
    /// Load WAV files in the given folder. Core: flxMp3 fill from path.
    /// Returns (list, null) on success or (empty list, errorMessage) on failure.
    /// </summary>
    public static async Task<(IReadOnlyList<WavItem> Items, string? ErrorMessage)> LoadWavFilesAsync(
        string? folderPath,
        CancellationToken cancellationToken = default)
    {
        try
        {
            var (items, errorMessage) = await WavDataService.LoadWavFilesAsync(folderPath, cancellationToken).ConfigureAwait(false);
            if (errorMessage != null)
            {
                SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser LoadWavFiles: {errorMessage}");
                return (Array.Empty<WavItem>(), errorMessage);
            }
            return (items, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser LoadWavFiles: {ex.Message}");
            return (Array.Empty<WavItem>(), ex.Message);
        }
    }

    /// <summary>
    /// Core: defSoundBrowserPath – initial path for Sound Browser Wav/MP3 tab. WavDataService.WavRootPath is the runtime source.
    /// </summary>
    public static string GetSoundBrowserPath() => WavDataService.WavRootPath;

    #endregion

    #region Info (Core: Playlist info, Empty buffer, SwitchOut command, Internet stream – static list)

    /// <summary>
    /// Core: Info tab options – Playlist info, Empty buffer, SwitchOut command, Internet stream.
    /// Returns the default list of info items for the Sound Browser Info tab.
    /// </summary>
    public static IReadOnlyList<InfoItem> GetInfoItems()
    {
        try
        {
            return new[]
            {
                new InfoItem("PlaylistInfo", "Playlist info"),
                new InfoItem("EmptyBuffer", "Empty buffer"),
                new InfoItem("SwitchOutCommand", "SwitchOut command"),
                new InfoItem("InternetStream", "Internet stream")
            };
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser GetInfoItems: {ex.Message}");
            return Array.Empty<InfoItem>();
        }
    }

    #endregion

    #region Placeholders (Core: GetRadiosToCBO, ImportAll, GetThisCollab, SetArray_sYear, SetArray_BPM)

    public static void GetRadiosToCBO()
    {
        try
        {
            // Core: UI logika (ComboBox) – kihagyva in Avalonia; VM binds to data.
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser getRadiosToCBO: {ex.Message}");
        }
    }

    public static void ImportAll()
    {
        try
        {
            // Core: üres implementáció
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser importAll: {ex.Message}");
        }
    }

    public static string GetThisCollab(string collabCommand, long index)
    {
        try
        {
            if (string.IsNullOrWhiteSpace(collabCommand)) return string.Empty;
            var parts = collabCommand.Split('~');
            if (index >= 0 && index < parts.Length)
                return parts[index].Trim();
            return "/";
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser getThisCollab: {ex.Message}");
            return string.Empty;
        }
    }

    public static void SetArray_sYear()
    {
        try
        {
            // Core: SQL query futtatás – optional; year dropdown can use D42DataService or separate load.
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser setArray_sYear: {ex.Message}");
        }
    }

    public static void SetArray_BPM()
    {
        try
        {
            // Core: BPM tömb inicializálás
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"SoundBrowser setArray_BPM: {ex.Message}");
        }
    }

    #endregion
}
