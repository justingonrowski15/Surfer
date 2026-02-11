using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Data.SqlClient;
using Surfer.ViewModels;

namespace Surfer.Services;

/// <summary>
/// Loads categories and songs from d42Database for the main screen.
/// </summary>
public static class D42DataService
{
    private static string ConnectionString => DatabaseService.BuildConnectionString(DatabaseService.D42DatabaseName);

    #region Schema cache (avoids repeated INFORMATION_SCHEMA queries in LoadSongDetailAsync)

    private static readonly object SchemaLock = new();
    private static SongDetailSchemaInfo? _songDetailSchema;

    private sealed class SongDetailSchemaInfo
    {
        public string TableName { get; }
        public string KeyCol { get; }
        public bool HasModDate { get; }
        public bool HasVersionCol { get; }
        public bool HasShortInfoCol { get; }
        public bool HasTempoCol { get; }
        public bool HasYearCol { get; }
        public bool HasBpmCol { get; }
        public bool HasAuthTable { get; }
        public bool HasPubTable { get; }
        public bool HasStyleTable { get; }
        public bool HasLangTable { get; }
        public bool HasLangShortTitle { get; }
        public bool HasTempoTable { get; }
        public bool HasIntro { get; }
        public bool HasAges { get; }
        public bool HasMttv { get; }
        public bool HasOrigin { get; }

        public SongDetailSchemaInfo(string tableName, string keyCol, bool hasModDate, bool hasVersionCol, bool hasShortInfoCol,
            bool hasTempoCol, bool hasYearCol, bool hasBpmCol, bool hasAuthTable, bool hasPubTable, bool hasStyleTable,
            bool hasLangTable, bool hasLangShortTitle, bool hasTempoTable, bool hasIntro, bool hasAges, bool hasMttv, bool hasOrigin)
        {
            TableName = tableName;
            KeyCol = keyCol;
            HasModDate = hasModDate;
            HasVersionCol = hasVersionCol;
            HasShortInfoCol = hasShortInfoCol;
            HasTempoCol = hasTempoCol;
            HasYearCol = hasYearCol;
            HasBpmCol = hasBpmCol;
            HasAuthTable = hasAuthTable;
            HasPubTable = hasPubTable;
            HasStyleTable = hasStyleTable;
            HasLangTable = hasLangTable;
            HasLangShortTitle = hasLangShortTitle;
            HasTempoTable = hasTempoTable;
            HasIntro = hasIntro;
            HasAges = hasAges;
            HasMttv = hasMttv;
            HasOrigin = hasOrigin;
        }
    }

    #endregion

    #region Dropdown cache (MAM dropdowns loaded once, reused)

    private static readonly object DropdownLock = new();
    private static List<string>? _cachedSongCategoryTitles;
    private static List<string>? _cachedSignalGroupTitles;
    private static List<string>? _cachedStyleTitles;
    private static List<string>? _cachedLanguageTitles;
    private static List<string>? _cachedPerformerTitles;
    private static List<string>? _cachedAlbumTitles;
    private static List<string>? _cachedPublisherTitles;
    private static List<string>? _cachedAuthorTitles;

    /// <summary>Call after saving new lookup data (e.g. new performer) so MAM dropdowns refresh on next open.</summary>
    public static void InvalidateDropdownCache()
    {
        lock (DropdownLock)
        {
            _cachedSongCategoryTitles = null;
            _cachedSignalGroupTitles = null;
            _cachedStyleTitles = null;
            _cachedLanguageTitles = null;
            _cachedPerformerTitles = null;
            _cachedAlbumTitles = null;
            _cachedPublisherTitles = null;
            _cachedAuthorTitles = null;
        }
    }

    /// <summary>All dropdown lists for MAM in one call; uses cache and loads in parallel when cold.</summary>
    public static async Task<MAMDropdownData> LoadAllDropdownDataForMAMAsync(string soundType, CancellationToken ct = default)
    {
        var isSong = string.Equals(soundType, "Song", StringComparison.OrdinalIgnoreCase);
        Task<IReadOnlyList<string>> categoriesTask = isSong
            ? GetCachedSongCategoryTitlesAsync(ct)
            : GetCachedSignalGroupTitlesAsync(ct);
        var styleTask = GetCachedStyleTitlesAsync(ct);
        var langTask = GetCachedLanguageTitlesAsync(ct);
        var performerTask = GetCachedPerformerTitlesAsync(ct);
        var albumTask = GetCachedAlbumTitlesAsync(ct);
        var publisherTask = GetCachedPublisherTitlesAsync(ct);
        var authorTask = GetCachedAuthorTitlesAsync(ct);

        await Task.WhenAll(categoriesTask, styleTask, langTask, performerTask, albumTask, publisherTask, authorTask).ConfigureAwait(false);

        return new MAMDropdownData(
            (await categoriesTask.ConfigureAwait(false)).ToList(),
            (await styleTask.ConfigureAwait(false)).ToList(),
            (await langTask.ConfigureAwait(false)).ToList(),
            (await performerTask.ConfigureAwait(false)).ToList(),
            (await albumTask.ConfigureAwait(false)).ToList(),
            (await publisherTask.ConfigureAwait(false)).ToList(),
            (await authorTask.ConfigureAwait(false)).ToList()
        );
    }

    public sealed record MAMDropdownData(
        IReadOnlyList<string> SongCategoryOrSignalGroupTitles,
        IReadOnlyList<string> StyleTitles,
        IReadOnlyList<string> LanguageTitles,
        IReadOnlyList<string> PerformerTitles,
        IReadOnlyList<string> AlbumTitles,
        IReadOnlyList<string> PublisherTitles,
        IReadOnlyList<string> AuthorTitles
    );

    private static async Task<IReadOnlyList<string>> GetCachedSongCategoryTitlesAsync(CancellationToken ct)
    {
        lock (DropdownLock) { if (_cachedSongCategoryTitles != null) return _cachedSongCategoryTitles; }
        var list = await LoadSongCategoryTitlesAsync(ct).ConfigureAwait(false);
        lock (DropdownLock) { _cachedSongCategoryTitles = list.ToList(); }
        return list;
    }

    private static async Task<IReadOnlyList<string>> GetCachedSignalGroupTitlesAsync(CancellationToken ct)
    {
        lock (DropdownLock) { if (_cachedSignalGroupTitles != null) return _cachedSignalGroupTitles; }
        var list = await LoadSignalGroupTitlesAsync(ct).ConfigureAwait(false);
        lock (DropdownLock) { _cachedSignalGroupTitles = list.ToList(); }
        return list;
    }

    private static async Task<IReadOnlyList<string>> GetCachedStyleTitlesAsync(CancellationToken ct)
    {
        lock (DropdownLock) { if (_cachedStyleTitles != null) return _cachedStyleTitles; }
        var list = await LoadStyleTitlesAsync(ct).ConfigureAwait(false);
        lock (DropdownLock) { _cachedStyleTitles = list.ToList(); }
        return list;
    }

    private static async Task<IReadOnlyList<string>> GetCachedLanguageTitlesAsync(CancellationToken ct)
    {
        lock (DropdownLock) { if (_cachedLanguageTitles != null) return _cachedLanguageTitles; }
        var list = await LoadLanguageTitlesAsync(ct).ConfigureAwait(false);
        lock (DropdownLock) { _cachedLanguageTitles = list.ToList(); }
        return list;
    }

    private static async Task<IReadOnlyList<string>> GetCachedPerformerTitlesAsync(CancellationToken ct)
    {
        lock (DropdownLock) { if (_cachedPerformerTitles != null) return _cachedPerformerTitles; }
        var list = await LoadPerformerTitlesAsync(ct).ConfigureAwait(false);
        lock (DropdownLock) { _cachedPerformerTitles = list.ToList(); }
        return list;
    }

    private static async Task<IReadOnlyList<string>> GetCachedAlbumTitlesAsync(CancellationToken ct)
    {
        lock (DropdownLock) { if (_cachedAlbumTitles != null) return _cachedAlbumTitles; }
        var list = await LoadAlbumTitlesAsync(ct).ConfigureAwait(false);
        lock (DropdownLock) { _cachedAlbumTitles = list.ToList(); }
        return list;
    }

    private static async Task<IReadOnlyList<string>> GetCachedPublisherTitlesAsync(CancellationToken ct)
    {
        lock (DropdownLock) { if (_cachedPublisherTitles != null) return _cachedPublisherTitles; }
        var list = await LoadPublisherTitlesAsync(ct).ConfigureAwait(false);
        lock (DropdownLock) { _cachedPublisherTitles = list.ToList(); }
        return list;
    }

    private static async Task<IReadOnlyList<string>> GetCachedAuthorTitlesAsync(CancellationToken ct)
    {
        lock (DropdownLock) { if (_cachedAuthorTitles != null) return _cachedAuthorTitles; }
        var list = await LoadAuthorTitlesAsync(ct).ConfigureAwait(false);
        lock (DropdownLock) { _cachedAuthorTitles = list.ToList(); }
        return list;
    }

    #endregion

    /// <summary>
    /// Load categories from tblMDSongCategory. Returns (list, null) on success or (empty list, errorMessage) on failure.
    /// </summary>
    public static async Task<(IReadOnlyList<CategoryItem> Categories, string? ErrorMessage)> LoadCategoriesAsync(
        CancellationToken cancellationToken = default)
    {
        var list = new List<CategoryItem>();
        try
        {
            await using var connection = new SqlConnection(ConnectionString);
            await connection.OpenAsync(cancellationToken);
            // Category panel: only title needed
            const string sql = "SELECT title FROM tblMDSongCategory ORDER BY title";
            await using var cmd = new SqlCommand(sql, connection);
            await using var reader = await cmd.ExecuteReaderAsync(cancellationToken);
            var nameOrdinal = reader.GetOrdinal("title");
            while (await reader.ReadAsync(cancellationToken))
            {
                var title = reader.IsDBNull(nameOrdinal) ? "" : reader.GetString(nameOrdinal);
                var display = string.IsNullOrWhiteSpace(title) || string.Equals(title.Trim(), "N/A", StringComparison.OrdinalIgnoreCase)
                    ? "All song"
                    : title;
                list.Add(new CategoryItem(display, false));
            }
            return (list, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService: {ex.Message}");
            return (list, ex.Message);
        }
    }

    /// <summary>
    /// Builds a LIKE-safe search pattern: escapes % and _ for SQL LIKE, wraps in %.
    /// </summary>
    private static string EscapeLikePattern(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return string.Empty;
        var t = text.Trim();
        if (t.Length == 0) return string.Empty;
        var escaped = t.Replace("[", "[[]").Replace("%", "[%]").Replace("_", "[_]");
        return escaped;
    }

    /// <summary>
    /// Load songs for list panel only: id, performer, title, length, lastModified, intro. No detail fields.
    /// </summary>
    public static async Task<(IReadOnlyList<SongItem> Songs, string? ErrorMessage)> LoadSongsAsync(
        string? categoryName = null,
        string? searchText = null,
        int? limit = null,
        int? offset = null,
        CancellationToken cancellationToken = default)
    {
        var list = new List<SongItem>();
        try
        {
            await using var connection = new SqlConnection(ConnectionString);
            await connection.OpenAsync(cancellationToken);

            string tableName = "t42Song";
            var exists = await TableExistsAsync(connection, tableName, cancellationToken);
            if (!exists)
            {
                tableName = "dt42song";
                exists = await TableExistsAsync(connection, tableName, cancellationToken);
            }
            if (!exists)
                return (list, "Table t42Song/dt42song not found in d42Database.");

            // List panel: id, title, length, lastModified, intro, performer, category; optional Loop, Teaser, Bpm for sort
            var keyCol = ColumnExists(connection, tableName, "dataID") ? "dataID" : "ID";
            var hasModDate = ColumnExists(connection, tableName, "md_03_RecordModifyDate");
            var hasLoopStart = ColumnExists(connection, tableName, "md_07_LoopStart");
            var hasHookStart = ColumnExists(connection, tableName, "md_07_HookStart");
            var hasBpm = ColumnExists(connection, tableName, "md_07_Bpm");
            var modSelect = hasModDate ? "s.md_03_RecordModifyDate, " : "CAST(NULL AS DATETIME) AS md_03_RecordModifyDate, ";
            var loopSelect = hasLoopStart ? "s.md_07_LoopStart, " : "CAST(NULL AS NVARCHAR(50)) AS md_07_LoopStart, ";
            var teaserSelect = hasHookStart ? "s.md_07_HookStart, " : "CAST(NULL AS NVARCHAR(50)) AS md_07_HookStart, ";
            var bpmSelect = hasBpm ? "s.md_07_Bpm" : "CAST(NULL AS NVARCHAR(20)) AS md_07_Bpm";

            var sql = $@"SELECT s.[{keyCol}], s.md_00_Title, s.md_00_MSLength, {modSelect} s.md_07_Intro1, {loopSelect} {teaserSelect} {bpmSelect},
                p.title AS PerformerName, cat.title AS CategoryName
                FROM [{tableName}] s
                LEFT JOIN tblMDPerformer p ON s.md_00_Perf1ID = p.ID
                LEFT JOIN tblMDSongCategory cat ON s.md_07_PrimCat = cat.ID";

            var whereClauses = new List<string>();
            if (!string.IsNullOrWhiteSpace(categoryName))
                whereClauses.Add("(cat.title = @categoryName OR cat.shortTitle = @categoryName)");

            var searchPattern = EscapeLikePattern(searchText);
            if (!string.IsNullOrEmpty(searchPattern))
            {
                whereClauses.Add("(s.md_00_Title LIKE @searchPattern OR p.title LIKE @searchPattern)");
            }

            if (whereClauses.Count > 0)
                sql += " WHERE " + string.Join(" AND ", whereClauses);
            sql += " ORDER BY p.title, s.md_00_Title";
            if (limit.HasValue && limit.Value > 0)
                sql += " OFFSET @offset ROWS FETCH NEXT @limit ROWS ONLY";

            await using var cmd = new SqlCommand(sql, connection);
            if (!string.IsNullOrWhiteSpace(categoryName))
                cmd.Parameters.AddWithValue("@categoryName", categoryName);
            if (!string.IsNullOrEmpty(searchPattern))
                cmd.Parameters.AddWithValue("@searchPattern", "%" + searchPattern + "%");
            if (limit.HasValue && limit.Value > 0)
            {
                var offsetValue = offset.GetValueOrDefault(0);
                if (offsetValue < 0) offsetValue = 0;
                cmd.Parameters.AddWithValue("@offset", offsetValue);
                cmd.Parameters.AddWithValue("@limit", limit.Value);
            }

            await using var reader = await cmd.ExecuteReaderAsync(cancellationToken);
            var idOrd = reader.GetOrdinal(keyCol);
            var titleOrd = reader.GetOrdinal("md_00_Title");
            var lenOrd = reader.GetOrdinal("md_00_MSLength");
            var modDateOrd = reader.GetOrdinal("md_03_RecordModifyDate");
            var introOrd = reader.GetOrdinal("md_07_Intro1");
            var loopOrd = reader.GetOrdinal("md_07_LoopStart");
            var teaserOrd = reader.GetOrdinal("md_07_HookStart");
            var bpmOrd = reader.GetOrdinal("md_07_Bpm");
            var perfOrd = reader.GetOrdinal("PerformerName");

            while (await reader.ReadAsync(cancellationToken))
            {
                var id = GetInt64(reader, idOrd);
                var title = GetString(reader, titleOrd);
                var performer = GetString(reader, perfOrd);
                var lengthMs = GetInt64(reader, lenOrd);
                var lengthStr = lengthMs > 0 ? FormatMs(lengthMs) : "--:--";
                var lastModified = FormatRecordModifyDate(reader, modDateOrd);
                var intro = FormatIntro(GetString(reader, introOrd));
                var loop = GetString(reader, loopOrd);
                var teaser = GetString(reader, teaserOrd);
                var bpm = reader.IsDBNull(bpmOrd) ? "" : reader.GetValue(bpmOrd)?.ToString() ?? "";

                list.Add(new SongItem(id, performer, title, lengthStr, lengthMs, lastModified, intro, loop, teaser, bpm));
            }
            return (list, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService: {ex.Message}");
            return (list, ex.Message);
        }
    }

    /// <summary>
    /// Load jingle categories for left panel: "Total" plus groups from tblMDSignalGroups or distinct md_00_JingleGroup from dt42Jingle.
    /// Returns (list, null) on success or (empty list, errorMessage) on failure.
    /// </summary>
    public static async Task<(IReadOnlyList<JingleCategoryItem> Categories, string? ErrorMessage)> LoadJingleCategoriesAsync(
        CancellationToken cancellationToken = default)
    {
        var list = new List<JingleCategoryItem>();
        try
        {
            await using var connection = new SqlConnection(ConnectionString);
            await connection.OpenAsync(cancellationToken);

            var jingleTable = await TableExistsAsync(connection, "dt42Jingle", cancellationToken)
                ? "dt42Jingle"
                : (await TableExistsAsync(connection, "t42Jingle", cancellationToken) ? "t42Jingle" : null);
            if (jingleTable == null)
                return (list, "Table dt42Jingle/t42Jingle not found in d42Database.");

            list.Add(new JingleCategoryItem(null, "Total"));

            var hasSignalGroups = await TableExistsAsync(connection, "tblMDSignalGroups", cancellationToken);
            if (hasSignalGroups && ColumnExists(connection, "tblMDSignalGroups", "ID") && ColumnExists(connection, "tblMDSignalGroups", "title"))
            {
                const string sql = "SELECT ID, title FROM tblMDSignalGroups ORDER BY title";
                await using var cmd = new SqlCommand(sql, connection);
                await using var reader = await cmd.ExecuteReaderAsync(cancellationToken);
                var idOrd = reader.GetOrdinal("ID");
                var titleOrd = reader.GetOrdinal("title");
                while (await reader.ReadAsync(cancellationToken))
                {
                    var id = GetInt64(reader, idOrd);
                    var title = GetString(reader, titleOrd);
                    if (string.IsNullOrWhiteSpace(title)) continue;
                    list.Add(new JingleCategoryItem(id, title));
                }
                return (list, null);
            }

            var hasGroupCol = ColumnExists(connection, jingleTable, "md_00_JingleGroup");
            if (hasGroupCol)
            {
                var sqlDistinct = $"SELECT DISTINCT md_00_JingleGroup FROM [{jingleTable}] WHERE md_00_JingleGroup IS NOT NULL ORDER BY md_00_JingleGroup";
                await using var cmd2 = new SqlCommand(sqlDistinct, connection);
                await using var reader2 = await cmd2.ExecuteReaderAsync(cancellationToken);
                var ord = reader2.GetOrdinal("md_00_JingleGroup");
                while (await reader2.ReadAsync(cancellationToken))
                {
                    var gid = GetInt64(reader2, ord);
                    if (gid == 0) continue;
                    list.Add(new JingleCategoryItem(gid, "Group " + gid));
                }
            }
            return (list, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService: {ex.Message}");
            return (list, ex.Message);
        }
    }

    /// <summary>
    /// Load jingles for list panel: id, title, length, lastModified, intro. Optional filter by category (group id).
    /// </summary>
    public static async Task<(IReadOnlyList<JingleItem> Jingles, string? ErrorMessage)> LoadJinglesAsync(
        long? categoryId = null,
        CancellationToken cancellationToken = default)
    {
        var list = new List<JingleItem>();
        try
        {
            await using var connection = new SqlConnection(ConnectionString);
            await connection.OpenAsync(cancellationToken);

            string tableName = "dt42Jingle";
            var exists = await TableExistsAsync(connection, tableName, cancellationToken);
            if (!exists)
            {
                tableName = "t42Jingle";
                exists = await TableExistsAsync(connection, tableName, cancellationToken);
            }
            if (!exists)
                return (list, "Table dt42Jingle/t42Jingle not found in d42Database.");

            var keyCol = ColumnExists(connection, tableName, "dataID") ? "dataID" : "ID";
            var hasModDate = ColumnExists(connection, tableName, "md_03_RecordModifyDate");
            var hasIntro = ColumnExists(connection, tableName, "md_07_Intro1");
            var hasGroup = ColumnExists(connection, tableName, "md_00_JingleGroup");
            var modSelect = hasModDate ? "s.md_03_RecordModifyDate, " : "CAST(NULL AS DATETIME) AS md_03_RecordModifyDate, ";
            var introSelect = hasIntro ? "s.md_07_Intro1" : "CAST(NULL AS NVARCHAR(50)) AS md_07_Intro1";

            var sql = $@"SELECT s.[{keyCol}], s.md_00_Title, s.md_00_MSLength, {modSelect} {introSelect}
                FROM [{tableName}] s";
            if (categoryId.HasValue && hasGroup)
                sql += " WHERE s.md_00_JingleGroup = @categoryId";
            sql += " ORDER BY s.md_00_Title";

            await using var cmd = new SqlCommand(sql, connection);
            if (categoryId.HasValue && hasGroup)
                cmd.Parameters.AddWithValue("@categoryId", categoryId.Value);

            await using var reader = await cmd.ExecuteReaderAsync(cancellationToken);
            var idOrd = reader.GetOrdinal(keyCol);
            var titleOrd = reader.GetOrdinal("md_00_Title");
            var lenOrd = reader.GetOrdinal("md_00_MSLength");
            var modDateOrd = reader.GetOrdinal("md_03_RecordModifyDate");
            var introOrd = reader.GetOrdinal("md_07_Intro1");

            while (await reader.ReadAsync(cancellationToken))
            {
                var id = GetInt64(reader, idOrd);
                var title = GetString(reader, titleOrd);
                var lengthMs = GetInt64(reader, lenOrd);
                var lengthStr = lengthMs > 0 ? FormatMs(lengthMs) : "--:--";
                var lastModified = FormatRecordModifyDate(reader, modDateOrd);
                var intro = FormatIntro(GetString(reader, introOrd));
                if (string.IsNullOrWhiteSpace(intro) || intro == "--") intro = "0:00";
                list.Add(new JingleItem(id, title, lengthStr, lengthMs, lastModified, intro));
            }
            return (list, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService: {ex.Message}");
            return (list, ex.Message);
        }
    }

    /// <summary>Special category id: All stations. When loading CLX items, no filter by group.</summary>
    public const long CLXCategoryAllStations = -2;

    /// <summary>Special category id: All CLX. When loading CLX items, no filter by group.</summary>
    public const long CLXCategoryAllCLX = -1;

    /// <summary>
    /// Load CLX categories for left panel: "All stations", "All CLX", then groups from tblMDSignalGroups.
    /// Returns (list, null) on success or (empty list, errorMessage) on failure.
    /// </summary>
    public static async Task<(IReadOnlyList<CLXCategoryItem> Categories, string? ErrorMessage)> LoadCLXCategoriesAsync(
        CancellationToken cancellationToken = default)
    {
        var list = new List<CLXCategoryItem>();
        try
        {
            await using var connection = new SqlConnection(ConnectionString);
            await connection.OpenAsync(cancellationToken);

            list.Add(new CLXCategoryItem(CLXCategoryAllStations, "All stations"));
            list.Add(new CLXCategoryItem(CLXCategoryAllCLX, "All CLX"));

            var hasSignalGroups = await TableExistsAsync(connection, "tblMDSignalGroups", cancellationToken);
            if (hasSignalGroups && ColumnExists(connection, "tblMDSignalGroups", "ID") && ColumnExists(connection, "tblMDSignalGroups", "title"))
            {
                const string sql = "SELECT ID, title FROM tblMDSignalGroups ORDER BY title";
                await using var cmd = new SqlCommand(sql, connection);
                await using var reader = await cmd.ExecuteReaderAsync(cancellationToken);
                var idOrd = reader.GetOrdinal("ID");
                var titleOrd = reader.GetOrdinal("title");
                while (await reader.ReadAsync(cancellationToken))
                {
                    var id = GetInt64(reader, idOrd);
                    var title = GetString(reader, titleOrd);
                    if (string.IsNullOrWhiteSpace(title)) continue;
                    list.Add(new CLXCategoryItem(id, title));
                }
            }
            return (list, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService: {ex.Message}");
            return (list, ex.Message);
        }
    }

    /// <summary>
    /// Load CLX items for list panel: id, title, length, lastModified. Filter by category (group id) when not All stations/All CLX.
    /// Uses dt42Jingle/t42Jingle; when categoryId is AllStations or AllCLX, returns all items.
    /// </summary>
    public static async Task<(IReadOnlyList<CLXItem> Items, string? ErrorMessage)> LoadCLXItemsAsync(
        long? categoryId,
        CancellationToken cancellationToken = default)
    {
        var list = new List<CLXItem>();
        try
        {
            await using var connection = new SqlConnection(ConnectionString);
            await connection.OpenAsync(cancellationToken);

            string tableName = "dt42Jingle";
            var exists = await TableExistsAsync(connection, tableName, cancellationToken);
            if (!exists)
            {
                tableName = "t42Jingle";
                exists = await TableExistsAsync(connection, tableName, cancellationToken);
            }
            if (!exists)
                return (list, "Table dt42Jingle/t42Jingle not found in d42Database.");

            var keyCol = ColumnExists(connection, tableName, "dataID") ? "dataID" : "ID";
            var hasModDate = ColumnExists(connection, tableName, "md_03_RecordModifyDate");
            var hasGroup = ColumnExists(connection, tableName, "md_00_JingleGroup");
            var modSelect = hasModDate ? "s.md_03_RecordModifyDate" : "CAST(NULL AS DATETIME) AS md_03_RecordModifyDate";

            var sql = $@"SELECT s.[{keyCol}], s.md_00_Title, s.md_00_MSLength, {modSelect}
                FROM [{tableName}] s";
            var filterByGroup = categoryId.HasValue && categoryId.Value >= 0 && hasGroup;
            if (filterByGroup)
                sql += " WHERE s.md_00_JingleGroup = @categoryId";
            sql += " ORDER BY s.md_00_Title";

            await using var cmd = new SqlCommand(sql, connection);
            if (filterByGroup)
                cmd.Parameters.AddWithValue("@categoryId", categoryId!.Value);

            await using var reader = await cmd.ExecuteReaderAsync(cancellationToken);
            var idOrd = reader.GetOrdinal(keyCol);
            var titleOrd = reader.GetOrdinal("md_00_Title");
            var lenOrd = reader.GetOrdinal("md_00_MSLength");
            var modDateOrd = reader.GetOrdinal("md_03_RecordModifyDate");

            while (await reader.ReadAsync(cancellationToken))
            {
                var id = GetInt64(reader, idOrd);
                var title = GetString(reader, titleOrd);
                var lengthMs = GetInt64(reader, lenOrd);
                var lengthStr = lengthMs > 0 ? FormatMs(lengthMs) : "--:--";
                var lastModified = FormatRecordModifyDate(reader, modDateOrd);
                list.Add(new CLXItem(id, title, lengthStr, lengthMs, lastModified));
            }
            return (list, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService: {ex.Message}");
            return (list, ex.Message);
        }
    }

    /// <summary>Special category id: All stations. No filter by group.</summary>
    public const long VoiceCategoryAllStations = -2;

    /// <summary>Special category id: All voices. No filter by group.</summary>
    public const long VoiceCategoryAllVoices = -1;

    /// <summary>
    /// Load Voice categories for left panel: "All stations", "All voices", then groups from tblMDSignalGroups.
    /// Returns (list, null) on success or (empty list, errorMessage) on failure.
    /// </summary>
    public static async Task<(IReadOnlyList<VoiceCategoryItem> Categories, string? ErrorMessage)> LoadVoiceCategoriesAsync(
        CancellationToken cancellationToken = default)
    {
        var list = new List<VoiceCategoryItem>();
        try
        {
            await using var connection = new SqlConnection(ConnectionString);
            await connection.OpenAsync(cancellationToken);

            list.Add(new VoiceCategoryItem(VoiceCategoryAllStations, "All stations"));
            list.Add(new VoiceCategoryItem(VoiceCategoryAllVoices, "All voices"));

            var hasSignalGroups = await TableExistsAsync(connection, "tblMDSignalGroups", cancellationToken);
            if (hasSignalGroups && ColumnExists(connection, "tblMDSignalGroups", "ID") && ColumnExists(connection, "tblMDSignalGroups", "title"))
            {
                const string sql = "SELECT ID, title FROM tblMDSignalGroups ORDER BY title";
                await using var cmd = new SqlCommand(sql, connection);
                await using var reader = await cmd.ExecuteReaderAsync(cancellationToken);
                var idOrd = reader.GetOrdinal("ID");
                var titleOrd = reader.GetOrdinal("title");
                while (await reader.ReadAsync(cancellationToken))
                {
                    var id = GetInt64(reader, idOrd);
                    var title = GetString(reader, titleOrd);
                    if (string.IsNullOrWhiteSpace(title)) continue;
                    list.Add(new VoiceCategoryItem(id, title));
                }
            }
            return (list, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService: {ex.Message}");
            return (list, ex.Message);
        }
    }

    /// <summary>
    /// Load Voice items from dt42Voice/t42Voice. Filter by category (group) when not All stations/All voices.
    /// Supports both legacy (Title, MSlength, vGroup, updated) and md_* column names.
    /// </summary>
    public static async Task<(IReadOnlyList<VoiceItem> Items, string? ErrorMessage)> LoadVoiceItemsAsync(
        long? categoryId,
        CancellationToken cancellationToken = default)
    {
        var list = new List<VoiceItem>();
        try
        {
            await using var connection = new SqlConnection(ConnectionString);
            await connection.OpenAsync(cancellationToken);

            string tableName = "dt42Voice";
            var exists = await TableExistsAsync(connection, tableName, cancellationToken);
            if (!exists)
            {
                tableName = "t42Voice";
                exists = await TableExistsAsync(connection, tableName, cancellationToken);
            }
            if (!exists)
                return (list, "Table dt42Voice/t42Voice not found in d42Database.");

            var keyCol = ColumnExists(connection, tableName, "dataID") ? "dataID" : "ID";
            var titleCol = ColumnExists(connection, tableName, "md_00_Title") ? "md_00_Title" : "Title";
            var lenCol = ColumnExists(connection, tableName, "md_00_MSLength") ? "md_00_MSLength" : "MSlength";
            var modCol = ColumnExists(connection, tableName, "md_03_RecordModifyDate") ? "md_03_RecordModifyDate" : (ColumnExists(connection, tableName, "updated") ? "updated" : null);
            var groupCol = ColumnExists(connection, tableName, "md_00_VoiceGroup") ? "md_00_VoiceGroup" : (ColumnExists(connection, tableName, "vGroup") ? "vGroup" : null);

            var modSelect = modCol != null ? $"s.[{modCol}]" : "CAST(NULL AS DATETIME) AS RecordModifyDate";
            var modAlias = modCol != null ? modCol : "RecordModifyDate";

            var sql = $@"SELECT s.[{keyCol}], s.[{titleCol}], s.[{lenCol}], {modSelect}
                FROM [{tableName}] s";
            var filterByGroup = categoryId.HasValue && categoryId.Value >= 0 && groupCol != null;
            if (filterByGroup)
                sql += $" WHERE s.[{groupCol}] = @categoryId";
            sql += $" ORDER BY s.[{titleCol}]";

            await using var cmd = new SqlCommand(sql, connection);
            if (filterByGroup)
                cmd.Parameters.AddWithValue("@categoryId", categoryId!.Value);

            await using var reader = await cmd.ExecuteReaderAsync(cancellationToken);
            var idOrd = reader.GetOrdinal(keyCol);
            var titleOrd = reader.GetOrdinal(titleCol);
            var lenOrd = reader.GetOrdinal(lenCol);
            var modDateOrd = reader.GetOrdinal(modAlias);

            while (await reader.ReadAsync(cancellationToken))
            {
                var id = GetInt64(reader, idOrd);
                var title = GetString(reader, titleOrd);
                var lengthMs = GetInt64(reader, lenOrd);
                var lengthStr = lengthMs > 0 ? FormatMs(lengthMs) : "--:--";
                var lastModified = FormatRecordModifyDate(reader, modDateOrd);
                list.Add(new VoiceItem(id, title, lengthStr, lengthMs, lastModified, "44,1 kHz 16 bit Stereo", "Valid"));
            }
            return (list, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService: {ex.Message}");
            return (list, ex.Message);
        }
    }

    /// <summary>
    /// Load detail for right panel only (one song by id). Returns null on error. Uses cached schema after first call.
    /// </summary>
    public static async Task<SongDetailDto?> LoadSongDetailAsync(long songId, CancellationToken cancellationToken = default)
    {
        try
        {
            SongDetailSchemaInfo? schema = _songDetailSchema;
            if (schema == null)
            {
                await using var connForSchema = new SqlConnection(ConnectionString);
                await connForSchema.OpenAsync(cancellationToken).ConfigureAwait(false);

                string tableName = "t42Song";
                var exists = await TableExistsAsync(connForSchema, tableName, cancellationToken).ConfigureAwait(false);
                if (!exists)
                {
                    tableName = "dt42song";
                    exists = await TableExistsAsync(connForSchema, tableName, cancellationToken).ConfigureAwait(false);
                }
                if (!exists)
                    return null;

                var keyCol = await ColumnExistsAsync(connForSchema, tableName, "dataID", cancellationToken).ConfigureAwait(false) ? "dataID" : "ID";
                var hasModDate = await ColumnExistsAsync(connForSchema, tableName, "md_03_RecordModifyDate", cancellationToken).ConfigureAwait(false);
                var hasVersionCol = await ColumnExistsAsync(connForSchema, tableName, "md_00_Version", cancellationToken).ConfigureAwait(false);
                var hasShortInfoCol = await ColumnExistsAsync(connForSchema, tableName, "md_01_ShortInfo", cancellationToken).ConfigureAwait(false);
                var hasTempoCol = await ColumnExistsAsync(connForSchema, tableName, "md_07_Tempo", cancellationToken).ConfigureAwait(false);
                var hasYearCol = await ColumnExistsAsync(connForSchema, tableName, "md_00_Year", cancellationToken).ConfigureAwait(false);
                var hasBpmCol = await ColumnExistsAsync(connForSchema, tableName, "md_07_Bpm", cancellationToken).ConfigureAwait(false);
                var hasAuthTable = await TableExistsAsync(connForSchema, "tblMDAuthor", cancellationToken).ConfigureAwait(false);
                var hasPubTable = await TableExistsAsync(connForSchema, "tblMDPublisher", cancellationToken).ConfigureAwait(false);
                var hasStyleTable = await TableExistsAsync(connForSchema, "tblMDSongStyle", cancellationToken).ConfigureAwait(false);
                var hasLangTable = await TableExistsAsync(connForSchema, "tblMDLanguage", cancellationToken).ConfigureAwait(false);
                var hasLangShortTitle = hasLangTable && await ColumnExistsAsync(connForSchema, "tblMDLanguage", "shortTitle", cancellationToken).ConfigureAwait(false);
                var hasTempoTable = await TableExistsAsync(connForSchema, "tblMDSongTempo", cancellationToken).ConfigureAwait(false);
                var hasIntro = await ColumnExistsAsync(connForSchema, tableName, "md_07_Intro1", cancellationToken).ConfigureAwait(false);
                var hasAges = await ColumnExistsAsync(connForSchema, tableName, "md_00_M_Ages", cancellationToken).ConfigureAwait(false);
                var hasMttv = await ColumnExistsAsync(connForSchema, tableName, "md_00_M_Mttv", cancellationToken).ConfigureAwait(false);
                var hasOrigin = await ColumnExistsAsync(connForSchema, tableName, "md_00_M_Origin", cancellationToken).ConfigureAwait(false);

                schema = new SongDetailSchemaInfo(tableName, keyCol, hasModDate, hasVersionCol, hasShortInfoCol, hasTempoCol, hasYearCol, hasBpmCol,
                    hasAuthTable, hasPubTable, hasStyleTable, hasLangTable, hasLangShortTitle, hasTempoTable, hasIntro, hasAges, hasMttv, hasOrigin);
                lock (SchemaLock) { _songDetailSchema ??= schema; }
            }

            await using var connection = new SqlConnection(ConnectionString);
            await connection.OpenAsync(cancellationToken).ConfigureAwait(false);

            var s = schema;
            var modSelect = s.HasModDate ? "s.md_03_RecordModifyDate" : "CAST(NULL AS DATETIME) AS md_03_RecordModifyDate";
            var introSelect = s.HasIntro ? "s.md_07_Intro1" : "CAST(NULL AS BIGINT) AS md_07_Intro1";
            var agesSelect = s.HasAges ? "s.md_00_M_Ages" : "CAST(NULL AS INT) AS md_00_M_Ages";
            var mttvSelect = s.HasMttv ? "s.md_00_M_Mttv" : "CAST(NULL AS INT) AS md_00_M_Mttv";
            var originSelect = s.HasOrigin ? "s.md_00_M_Origin" : "CAST(NULL AS INT) AS md_00_M_Origin";
            var versionSelect = s.HasVersionCol ? "s.md_00_Version AS md_00_Version" : "CAST(NULL AS NVARCHAR(100)) AS md_00_Version";
            var shortInfoSelect = s.HasShortInfoCol ? "s.md_01_ShortInfo AS md_01_ShortInfo" : "CAST(NULL AS NVARCHAR(500)) AS md_01_ShortInfo";
            var authSelect = s.HasAuthTable ? "auth.title AS AuthorTitle" : "CAST(s.md_00_Author1 AS NVARCHAR(200)) AS AuthorTitle";
            var authJoin = s.HasAuthTable ? "LEFT JOIN tblMDAuthor auth ON s.md_00_Author1 = auth.ID" : "";
            var pubSelect = s.HasPubTable ? "pub.title AS PublisherTitle" : "CAST(s.md_00_Publisher AS NVARCHAR(200)) AS PublisherTitle";
            var pubJoin = s.HasPubTable ? "LEFT JOIN tblMDPublisher pub ON s.md_00_Publisher = pub.ID" : "";
            var styleSelect = s.HasStyleTable ? "sty.title AS StyleTitle" : "CAST(s.md_07_Style AS NVARCHAR(200)) AS StyleTitle";
            var styleJoin = s.HasStyleTable ? "LEFT JOIN tblMDSongStyle sty ON s.md_07_Style = sty.ID" : "";
            var langSelect = s.HasLangTable
                ? (s.HasLangShortTitle ? "lang.title AS LanguageTitle, lang.shortTitle AS LanguageCode" : "lang.title AS LanguageTitle, CAST(NULL AS NVARCHAR(10)) AS LanguageCode")
                : "CAST(s.md_00_Language AS NVARCHAR(20)) AS LanguageTitle, CAST(NULL AS NVARCHAR(10)) AS LanguageCode";
            var langJoin = s.HasLangTable ? "LEFT JOIN tblMDLanguage lang ON s.md_00_Language = lang.ID" : "";
            var tempoSelect = (s.HasTempoTable && s.HasTempoCol) ? "tempo.title AS TempoTitle" : "CAST(NULL AS NVARCHAR(50)) AS TempoTitle";
            var tempoJoin = (s.HasTempoTable && s.HasTempoCol) ? "LEFT JOIN tblMDSongTempo tempo ON s.md_07_Tempo = tempo.ID" : "";
            var yearSelect = s.HasYearCol ? "s.md_00_Year" : "CAST(NULL AS NVARCHAR(20)) AS md_00_Year";
            var bpmSelect = s.HasBpmCol ? "s.md_07_Bpm" : "CAST(NULL AS NVARCHAR(20)) AS md_07_Bpm";

            var sql = $@"SELECT p.title AS PerformerName, s.md_00_Title, {yearSelect}, {versionSelect}, {shortInfoSelect},
                {authSelect}, {pubSelect}, cat.title AS CategoryName, {styleSelect}, {bpmSelect}, {tempoSelect}, {langSelect}, {modSelect},
                {introSelect}, {agesSelect}, {mttvSelect}, {originSelect}
                FROM [{s.TableName}] s
                LEFT JOIN tblMDPerformer p ON s.md_00_Perf1ID = p.ID
                LEFT JOIN tblMDSongCategory cat ON s.md_07_PrimCat = cat.ID
                {authJoin} {pubJoin} {styleJoin} {langJoin} {tempoJoin}
                WHERE s.[{s.KeyCol}] = @id";

            await using var cmd = new SqlCommand(sql, connection);
            cmd.Parameters.AddWithValue("@id", songId);
            await using var reader = await cmd.ExecuteReaderAsync(cancellationToken).ConfigureAwait(false);
            if (!await reader.ReadAsync(cancellationToken).ConfigureAwait(false))
                return null;

            var performer = GetString(reader, reader.GetOrdinal("PerformerName"));
            var title = GetString(reader, reader.GetOrdinal("md_00_Title"));
            var year = reader.IsDBNull(reader.GetOrdinal("md_00_Year")) ? "" : reader.GetValue(reader.GetOrdinal("md_00_Year"))?.ToString() ?? "";
            var version = GetString(reader, reader.GetOrdinal("md_00_Version"));
            var shortInfo = GetString(reader, reader.GetOrdinal("md_01_ShortInfo"));
            var author = GetString(reader, reader.GetOrdinal("AuthorTitle"));
            var publisher = GetString(reader, reader.GetOrdinal("PublisherTitle"));
            var category = GetString(reader, reader.GetOrdinal("CategoryName"));
            var style = GetString(reader, reader.GetOrdinal("StyleTitle"));
            var bpm = reader.IsDBNull(reader.GetOrdinal("md_07_Bpm")) ? "" : reader.GetValue(reader.GetOrdinal("md_07_Bpm"))?.ToString() ?? "";
            var tempoTitle = GetString(reader, reader.GetOrdinal("TempoTitle"));
            var tempoDisplay = string.IsNullOrWhiteSpace(tempoTitle) ? bpm : tempoTitle;
            var langTitle = GetString(reader, reader.GetOrdinal("LanguageTitle"));
            var langCodeOrd = TryGetOrdinal(reader, "LanguageCode");
            var langCode = langCodeOrd >= 0 ? GetString(reader, langCodeOrd) : "";
            var language = string.IsNullOrWhiteSpace(langTitle) ? "" : string.IsNullOrWhiteSpace(langCode) ? langTitle : langTitle + " - " + langCode;
            var lastModified = FormatRecordModifyDate(reader, reader.GetOrdinal("md_03_RecordModifyDate"));
            var introOrd = reader.GetOrdinal("md_07_Intro1");
            var intro = reader.IsDBNull(introOrd) ? "--" : FormatIntro(reader.GetValue(introOrd)?.ToString() ?? "");
            var agesOrd = reader.GetOrdinal("md_00_M_Ages");
            var ageRating = reader.IsDBNull(agesOrd) ? "" : reader.GetValue(agesOrd)?.ToString() ?? "";
            var mttvOrd = reader.GetOrdinal("md_00_M_Mttv");
            var mttvVal = reader.IsDBNull(mttvOrd) ? "" : reader.GetValue(mttvOrd)?.ToString() ?? "";
            var mttv = mttvVal == "1" ? "Yes" : mttvVal == "0" ? "No" : mttvVal;
            var originOrd = reader.GetOrdinal("md_00_M_Origin");
            var originVal = reader.IsDBNull(originOrd) ? "" : reader.GetValue(originOrd)?.ToString() ?? "";
            var origin = originVal == "1" || string.Equals(originVal, "M", StringComparison.OrdinalIgnoreCase) ? "Magyar" : originVal == "0" || string.Equals(originVal, "K", StringComparison.OrdinalIgnoreCase) ? "Külföldi" : originVal;

            return new SongDetailDto(performer, title, year, version, shortInfo, author, publisher, category, style, tempoDisplay, language, lastModified, intro, ageRating, mttv, origin);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService LoadSongDetail: {ex.Message}");
            return null;
        }
    }

    /// <summary>Core: ComDB_MetaData SaveThisSound / update song. Updates title, shortInfo, year, version where columns exist.</summary>
    public static async Task<(bool Success, string? ErrorMessage)> UpdateSongDetailAsync(long songId, string title, string shortInfo, string year, string version, CancellationToken cancellationToken = default)
    {
        try
        {
            SongDetailSchemaInfo? schema = _songDetailSchema;
            if (schema == null)
            {
                await using var connForSchema = new SqlConnection(ConnectionString);
                await connForSchema.OpenAsync(cancellationToken).ConfigureAwait(false);
                string tableName = "t42Song";
                var exists = await TableExistsAsync(connForSchema, tableName, cancellationToken).ConfigureAwait(false);
                if (!exists) { tableName = "dt42song"; exists = await TableExistsAsync(connForSchema, tableName, cancellationToken).ConfigureAwait(false); }
                if (!exists) return (false, "Song table not found.");
                var keyCol = await ColumnExistsAsync(connForSchema, tableName, "dataID", cancellationToken).ConfigureAwait(false) ? "dataID" : "ID";
                var hasVersionCol = await ColumnExistsAsync(connForSchema, tableName, "md_00_Version", cancellationToken).ConfigureAwait(false);
                var hasShortInfoCol = await ColumnExistsAsync(connForSchema, tableName, "md_01_ShortInfo", cancellationToken).ConfigureAwait(false);
                var hasYearCol = await ColumnExistsAsync(connForSchema, tableName, "md_00_Year", cancellationToken).ConfigureAwait(false);
                schema = new SongDetailSchemaInfo(tableName, keyCol, false, hasVersionCol, hasShortInfoCol, false, hasYearCol, false, false, false, false, false, false, false, false, false, false, false);
                lock (SchemaLock) { _songDetailSchema ??= schema; }
            }
            var parts = new List<string> { "md_00_Title = @Title" };
            if (schema.HasShortInfoCol) parts.Add("md_01_ShortInfo = @ShortInfo");
            if (schema.HasYearCol) parts.Add("md_00_Year = @Year");
            if (schema.HasVersionCol) parts.Add("md_00_Version = @Version");
            var setClause = string.Join(", ", parts);
            var sql = $"UPDATE [{schema.TableName}] SET {setClause} WHERE [{schema.KeyCol}] = @id";
            await using var connection = new SqlConnection(ConnectionString);
            await connection.OpenAsync(cancellationToken).ConfigureAwait(false);
            await using var cmd = new SqlCommand(sql, connection);
            cmd.Parameters.AddWithValue("@id", songId);
            cmd.Parameters.AddWithValue("@Title", (object?)title ?? DBNull.Value);
            cmd.Parameters.AddWithValue("@ShortInfo", (object?)shortInfo ?? DBNull.Value);
            cmd.Parameters.AddWithValue("@Year", (object?)year ?? DBNull.Value);
            cmd.Parameters.AddWithValue("@Version", (object?)version ?? DBNull.Value);
            await cmd.ExecuteNonQueryAsync(cancellationToken).ConfigureAwait(false);
            return (true, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService UpdateSongDetail: {ex.Message}");
            return (false, ex.Message);
        }
    }

    /// <summary>Resolve title to ID for a lookup table. Returns 0 if not found.</summary>
    private static async Task<long> ResolveIdFromTitleAsync(SqlConnection connection, string tableName, string? title, CancellationToken ct)
    {
        if (string.IsNullOrWhiteSpace(title)) return 0;
        try
        {
            var sql = $"SELECT ID FROM [{tableName}] WHERE title = @t";
            await using var cmd = new SqlCommand(sql, connection);
            cmd.Parameters.AddWithValue("@t", title.Trim());
            var o = await cmd.ExecuteScalarAsync(ct).ConfigureAwait(false);
            return o != null && o != DBNull.Value ? Convert.ToInt64(o) : 0L;
        }
        catch { return 0; }
    }

    /// <summary>Core: new song INSERT – insert row using form data; returns new id or 0.</summary>
    public static async Task<(long NewId, string? ErrorMessage)> InsertSongAsync(MAMDataGet.InsertSongFormData form, CancellationToken cancellationToken = default)
    {
        try
        {
            SongDetailSchemaInfo? schema = _songDetailSchema;
            if (schema == null)
            {
                await using var connForSchema = new SqlConnection(ConnectionString);
                await connForSchema.OpenAsync(cancellationToken).ConfigureAwait(false);
                string tableName = "t42Song";
                var exists = await TableExistsAsync(connForSchema, tableName, cancellationToken).ConfigureAwait(false);
                if (!exists) { tableName = "dt42song"; exists = await TableExistsAsync(connForSchema, tableName, cancellationToken).ConfigureAwait(false); }
                if (!exists) return (0, "Song table not found.");
                var keyCol = await ColumnExistsAsync(connForSchema, tableName, "dataID", cancellationToken).ConfigureAwait(false) ? "dataID" : "ID";
                var hasVersionCol = await ColumnExistsAsync(connForSchema, tableName, "md_00_Version", cancellationToken).ConfigureAwait(false);
                var hasShortInfoCol = await ColumnExistsAsync(connForSchema, tableName, "md_01_ShortInfo", cancellationToken).ConfigureAwait(false);
                var hasYearCol = await ColumnExistsAsync(connForSchema, tableName, "md_00_Year", cancellationToken).ConfigureAwait(false);
                schema = new SongDetailSchemaInfo(tableName, keyCol, false, hasVersionCol, hasShortInfoCol, false, hasYearCol, false, false, false, false, false, false, false, false, false, false, false);
                lock (SchemaLock) { _songDetailSchema ??= schema; }
            }
            // dataID is not identity; we must supply it. Include all required cols per Core AddNewSound_Song.
            var nowUnix = DateTimeOffset.UtcNow.ToUnixTimeSeconds();
            var cols = new List<string>
            {
                schema.KeyCol, "md_00_TitleType", "md_00_Perf1ID", "md_00_Perf2ID", "md_00_Perf3ID", "md_00_PerfRole",
                "md_00_Editor1", "md_00_Editor2", "md_00_Language", "md_00_M_Origin", "md_00_Media", "md_00_MSLength",
                "md_00_Volume", "md_00_FirstDay", "md_00_LastDay", "md_00_DayOfDeletion", "md_00_Publisher",
                "md_00_Author1", "md_00_Author2", "md_00_Author3", "md_03_RecordDate", "md_03_RecordModifyDate",
                "md_07_PrimCat", "md_07_Intro1", "md_07_StartCue", "md_07_EndCue", "md_07_NextCue", "md_07_FadeCue",
                "md_07_LoopStart", "md_07_LoopEnd", "md_07_NoPlay", "md_00_Title"
            };
            var vals = new List<string>
            {
                "@NextId", "@TitleType", "@Perf1ID", "@Perf2ID", "@Perf3ID", "@PerfRole",
                "@Editor1", "@Editor2", "@Language", "@MOrigin", "@Media", "@MSLength",
                "@Volume", "@FirstDay", "@LastDay", "@DayOfDeletion", "@Publisher",
                "@Author1", "@Author2", "@Author3", "@RecordDate", "@RecordModifyDate",
                "@PrimCat", "@Intro1", "@StartCue", "@EndCue", "@NextCue", "@FadeCue",
                "@LoopStart", "@LoopEnd", "@NoPlay", "@Title"
            };
            if (schema.HasShortInfoCol) { cols.Add("md_01_ShortInfo"); vals.Add("@ShortInfo"); }
            if (schema.HasYearCol) { cols.Add("md_00_Year"); vals.Add("@Year"); cols.Add("md_00_Month"); vals.Add("@Month"); }
            if (schema.HasVersionCol) { cols.Add("md_00_Version"); vals.Add("@Version"); }
            var colList = string.Join(", ", cols);
            var valList = string.Join(", ", vals);
            var insertSql = $"INSERT INTO [{schema.TableName}] ({colList}) VALUES ({valList})";
            await using var connection = new SqlConnection(ConnectionString);
            // #region agent log
            try { var log1 = System.Text.Json.JsonSerializer.Serialize(new Dictionary<string, object?> { ["location"] = "D42DataService.InsertSongAsync", ["message"] = "About to open connection", ["timestamp"] = DateTimeOffset.UtcNow.ToUnixTimeMilliseconds(), ["hypothesisId"] = "H4" }) + "\n"; System.IO.File.AppendAllText(@"c:\Users\Administrator\Documents\NET\Surfer\.cursor\debug.log", log1); } catch { }
            // #endregion
            await connection.OpenAsync(cancellationToken).ConfigureAwait(false);
            // #region agent log
            try { var log2 = System.Text.Json.JsonSerializer.Serialize(new Dictionary<string, object?> { ["location"] = "D42DataService.InsertSongAsync", ["message"] = "Connection opened, getting next ID", ["timestamp"] = DateTimeOffset.UtcNow.ToUnixTimeMilliseconds(), ["hypothesisId"] = "H4" }) + "\n"; System.IO.File.AppendAllText(@"c:\Users\Administrator\Documents\NET\Surfer\.cursor\debug.log", log2); } catch { }
            // #endregion
            // Get next ID first
            await using var cmdNext = new SqlCommand($"SELECT ISNULL(MAX([{schema.KeyCol}]), 0) + 1 FROM [{schema.TableName}]", connection);
            var nextIdObj = await cmdNext.ExecuteScalarAsync(cancellationToken).ConfigureAwait(false);
            var nextId = nextIdObj != null && nextIdObj != DBNull.Value ? Convert.ToInt64(nextIdObj) : 1L;
            // Resolve form titles to IDs
            var perf1Id = await ResolveIdFromTitleAsync(connection, "tblMDPerformer", form.Performer, cancellationToken).ConfigureAwait(false);
            var pubId = await ResolveIdFromTitleAsync(connection, "tblMDPublisher", form.Publisher, cancellationToken).ConfigureAwait(false);
            var auth1Id = await ResolveIdFromTitleAsync(connection, "tblMDAuthor", form.Author1, cancellationToken).ConfigureAwait(false);
            var auth2Id = await ResolveIdFromTitleAsync(connection, "tblMDAuthor", form.Author2, cancellationToken).ConfigureAwait(false);
            var auth3Id = await ResolveIdFromTitleAsync(connection, "tblMDAuthor", form.Author3, cancellationToken).ConfigureAwait(false);
            var primCatId = await ResolveIdFromTitleAsync(connection, "tblMDSongCategory", form.SongCategory, cancellationToken).ConfigureAwait(false);
            var langId = await ResolveIdFromTitleAsync(connection, "tblMDLanguage", form.Language, cancellationToken).ConfigureAwait(false);
            var mOrigin = form.Origin?.Trim() switch { "Foreign" => 2, "Domestic" => 1, _ => 0 };
            // #region agent log
            try { var log3 = System.Text.Json.JsonSerializer.Serialize(new Dictionary<string, object?> { ["location"] = "D42DataService.InsertSongAsync", ["message"] = "Got next ID", ["data"] = new Dictionary<string, object?> { ["nextId"] = nextId }, ["timestamp"] = DateTimeOffset.UtcNow.ToUnixTimeMilliseconds(), ["hypothesisId"] = "H4" }) + "\n"; System.IO.File.AppendAllText(@"c:\Users\Administrator\Documents\NET\Surfer\.cursor\debug.log", log3); } catch { }
            // #endregion
            await using var cmd = new SqlCommand(insertSql, connection);
            cmd.Parameters.AddWithValue("@NextId", nextId);
            cmd.Parameters.AddWithValue("@TitleType", 0);
            cmd.Parameters.AddWithValue("@Perf1ID", perf1Id);
            cmd.Parameters.AddWithValue("@Perf2ID", 0);
            cmd.Parameters.AddWithValue("@Perf3ID", 0);
            cmd.Parameters.AddWithValue("@PerfRole", 0);
            cmd.Parameters.AddWithValue("@Editor1", 0);
            cmd.Parameters.AddWithValue("@Editor2", 0);
            cmd.Parameters.AddWithValue("@Language", langId);
            cmd.Parameters.AddWithValue("@MOrigin", mOrigin);
            cmd.Parameters.AddWithValue("@Media", 0);
            cmd.Parameters.AddWithValue("@MSLength", form.MsLength);
            cmd.Parameters.AddWithValue("@Volume", form.Volume);
            cmd.Parameters.AddWithValue("@FirstDay", nowUnix);
            cmd.Parameters.AddWithValue("@LastDay", nowUnix);
            cmd.Parameters.AddWithValue("@DayOfDeletion", nowUnix);
            cmd.Parameters.AddWithValue("@Publisher", pubId);
            cmd.Parameters.AddWithValue("@Author1", auth1Id);
            cmd.Parameters.AddWithValue("@Author2", auth2Id);
            cmd.Parameters.AddWithValue("@Author3", auth3Id);
            cmd.Parameters.AddWithValue("@RecordDate", nowUnix);
            cmd.Parameters.AddWithValue("@RecordModifyDate", nowUnix);
            cmd.Parameters.AddWithValue("@PrimCat", primCatId);
            cmd.Parameters.AddWithValue("@Intro1", form.Intro1Ms);
            cmd.Parameters.AddWithValue("@StartCue", form.StartCueMs);
            cmd.Parameters.AddWithValue("@EndCue", form.EndCueMs);
            cmd.Parameters.AddWithValue("@NextCue", form.NextCueMs);
            cmd.Parameters.AddWithValue("@FadeCue", form.FadeCueMs);
            cmd.Parameters.AddWithValue("@LoopStart", form.LoopStartMs);
            cmd.Parameters.AddWithValue("@LoopEnd", form.LoopEndMs);
            cmd.Parameters.AddWithValue("@NoPlay", 0);
            cmd.Parameters.AddWithValue("@Title", (object?)form.Title ?? DBNull.Value);
            cmd.Parameters.AddWithValue("@ShortInfo", (object?)form.ShortInfo ?? DBNull.Value);
            cmd.Parameters.AddWithValue("@Year", (object?)form.Year ?? DBNull.Value);
            cmd.Parameters.AddWithValue("@Month", 0);
            cmd.Parameters.AddWithValue("@Version", (object?)form.Version ?? DBNull.Value);
            // #region agent log
            try { var log4 = System.Text.Json.JsonSerializer.Serialize(new Dictionary<string, object?> { ["location"] = "D42DataService.InsertSongAsync", ["message"] = "About to ExecuteNonQuery", ["timestamp"] = DateTimeOffset.UtcNow.ToUnixTimeMilliseconds(), ["hypothesisId"] = "H4" }) + "\n"; System.IO.File.AppendAllText(@"c:\Users\Administrator\Documents\NET\Surfer\.cursor\debug.log", log4); } catch { }
            // #endregion
            await cmd.ExecuteNonQueryAsync(cancellationToken).ConfigureAwait(false);
            // #region agent log
            try { var log5 = System.Text.Json.JsonSerializer.Serialize(new Dictionary<string, object?> { ["location"] = "D42DataService.InsertSongAsync", ["message"] = "Insert completed", ["data"] = new Dictionary<string, object?> { ["nextId"] = nextId }, ["timestamp"] = DateTimeOffset.UtcNow.ToUnixTimeMilliseconds(), ["hypothesisId"] = "H4" }) + "\n"; System.IO.File.AppendAllText(@"c:\Users\Administrator\Documents\NET\Surfer\.cursor\debug.log", log5); } catch { }
            // #endregion
            return (nextId, nextId > 0 ? null : "Insert did not return id.");
        }
        catch (Exception ex)
        {
            // #region agent log
            try
            {
                var payload = new Dictionary<string, object?>
                {
                    ["location"] = "D42DataService.InsertSongAsync",
                    ["message"] = "Insert threw",
                    ["data"] = new Dictionary<string, object?> { ["error"] = ex.Message, ["type"] = ex.GetType().Name },
                    ["timestamp"] = DateTimeOffset.UtcNow.ToUnixTimeMilliseconds(),
                    ["hypothesisId"] = "H4"
                };
                var line = System.Text.Json.JsonSerializer.Serialize(payload) + "\n";
                System.IO.File.AppendAllText(@"c:\Users\Administrator\Documents\NET\Surfer\.cursor\debug.log", line);
            }
            catch { }
            // #endregion
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService InsertSong: {ex.Message}");
            return (0, ex.Message);
        }
    }

    /// <summary>Core: recordDelete_Songs – hard delete song by id.</summary>
    public static async Task<(bool Success, string? ErrorMessage)> DeleteSongAsync(long songId, CancellationToken cancellationToken = default)
    {
        try
        {
            SongDetailSchemaInfo? schema = _songDetailSchema;
            if (schema == null)
            {
                await using var connForSchema = new SqlConnection(ConnectionString);
                await connForSchema.OpenAsync(cancellationToken).ConfigureAwait(false);
                string tableName = "t42Song";
                var exists = await TableExistsAsync(connForSchema, tableName, cancellationToken).ConfigureAwait(false);
                if (!exists) { tableName = "dt42song"; exists = await TableExistsAsync(connForSchema, tableName, cancellationToken).ConfigureAwait(false); }
                if (!exists) return (false, "Song table not found.");
                var keyCol = await ColumnExistsAsync(connForSchema, tableName, "dataID", cancellationToken).ConfigureAwait(false) ? "dataID" : "ID";
                schema = new SongDetailSchemaInfo(tableName, keyCol, false, false, false, false, false, false, false, false, false, false, false, false, false, false, false, false);
                lock (SchemaLock) { _songDetailSchema ??= schema; }
            }
            var sql = $"DELETE FROM [{schema.TableName}] WHERE [{schema.KeyCol}] = @id";
            await using var connection = new SqlConnection(ConnectionString);
            await connection.OpenAsync(cancellationToken).ConfigureAwait(false);
            await using var cmd = new SqlCommand(sql, connection);
            cmd.Parameters.AddWithValue("@id", songId);
            await cmd.ExecuteNonQueryAsync(cancellationToken).ConfigureAwait(false);
            return (true, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService DeleteSong: {ex.Message}");
            return (false, ex.Message);
        }
    }

    /// <summary>Core: update jingle/CLX (dt42Jingle/t42Jingle) – title only.</summary>
    public static async Task<(bool Success, string? ErrorMessage)> UpdateJingleOrCLXDetailAsync(long id, string title, CancellationToken cancellationToken = default)
    {
        try
        {
            await using var conn = new SqlConnection(ConnectionString);
            await conn.OpenAsync(cancellationToken).ConfigureAwait(false);
            string tableName = await TableExistsAsync(conn, "dt42Jingle", cancellationToken).ConfigureAwait(false) ? "dt42Jingle" : (await TableExistsAsync(conn, "t42Jingle", cancellationToken).ConfigureAwait(false) ? "t42Jingle" : null);
            if (tableName == null) return (false, "Jingle table not found.");
            var keyCol = await ColumnExistsAsync(conn, tableName, "dataID", cancellationToken).ConfigureAwait(false) ? "dataID" : "ID";
            var titleCol = await ColumnExistsAsync(conn, tableName, "md_00_Title", cancellationToken).ConfigureAwait(false) ? "md_00_Title" : "Title";
            var sql = $"UPDATE [{tableName}] SET [{titleCol}] = @Title WHERE [{keyCol}] = @id";
            await using var cmd = new SqlCommand(sql, conn);
            cmd.Parameters.AddWithValue("@id", id);
            cmd.Parameters.AddWithValue("@Title", (object?)title ?? DBNull.Value);
            await cmd.ExecuteNonQueryAsync(cancellationToken).ConfigureAwait(false);
            return (true, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService UpdateJingleOrCLX: {ex.Message}");
            return (false, ex.Message);
        }
    }

    /// <summary>Core: delete jingle/CLX by id (dt42Jingle/t42Jingle).</summary>
    public static async Task<(bool Success, string? ErrorMessage)> DeleteJingleOrCLXAsync(long id, CancellationToken cancellationToken = default)
    {
        try
        {
            await using var conn = new SqlConnection(ConnectionString);
            await conn.OpenAsync(cancellationToken).ConfigureAwait(false);
            string tableName = await TableExistsAsync(conn, "dt42Jingle", cancellationToken).ConfigureAwait(false) ? "dt42Jingle" : (await TableExistsAsync(conn, "t42Jingle", cancellationToken).ConfigureAwait(false) ? "t42Jingle" : null);
            if (tableName == null) return (false, "Jingle table not found.");
            var keyCol = await ColumnExistsAsync(conn, tableName, "dataID", cancellationToken).ConfigureAwait(false) ? "dataID" : "ID";
            var sql = $"DELETE FROM [{tableName}] WHERE [{keyCol}] = @id";
            await using var cmd = new SqlCommand(sql, conn);
            cmd.Parameters.AddWithValue("@id", id);
            await cmd.ExecuteNonQueryAsync(cancellationToken).ConfigureAwait(false);
            return (true, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService DeleteJingleOrCLX: {ex.Message}");
            return (false, ex.Message);
        }
    }

    /// <summary>Core: update voice (dt42Voice/t42Voice) – title only.</summary>
    public static async Task<(bool Success, string? ErrorMessage)> UpdateVoiceDetailAsync(long id, string title, CancellationToken cancellationToken = default)
    {
        try
        {
            await using var conn = new SqlConnection(ConnectionString);
            await conn.OpenAsync(cancellationToken).ConfigureAwait(false);
            string tableName = await TableExistsAsync(conn, "dt42Voice", cancellationToken).ConfigureAwait(false) ? "dt42Voice" : (await TableExistsAsync(conn, "t42Voice", cancellationToken).ConfigureAwait(false) ? "t42Voice" : null);
            if (tableName == null) return (false, "Voice table not found.");
            var keyCol = await ColumnExistsAsync(conn, tableName, "dataID", cancellationToken).ConfigureAwait(false) ? "dataID" : "ID";
            var titleCol = await ColumnExistsAsync(conn, tableName, "md_00_Title", cancellationToken).ConfigureAwait(false) ? "md_00_Title" : "Title";
            var sql = $"UPDATE [{tableName}] SET [{titleCol}] = @Title WHERE [{keyCol}] = @id";
            await using var cmd = new SqlCommand(sql, conn);
            cmd.Parameters.AddWithValue("@id", id);
            cmd.Parameters.AddWithValue("@Title", (object?)title ?? DBNull.Value);
            await cmd.ExecuteNonQueryAsync(cancellationToken).ConfigureAwait(false);
            return (true, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService UpdateVoice: {ex.Message}");
            return (false, ex.Message);
        }
    }

    /// <summary>Core: delete voice by id (dt42Voice/t42Voice).</summary>
    public static async Task<(bool Success, string? ErrorMessage)> DeleteVoiceAsync(long id, CancellationToken cancellationToken = default)
    {
        try
        {
            await using var conn = new SqlConnection(ConnectionString);
            await conn.OpenAsync(cancellationToken).ConfigureAwait(false);
            string tableName = await TableExistsAsync(conn, "dt42Voice", cancellationToken).ConfigureAwait(false) ? "dt42Voice" : (await TableExistsAsync(conn, "t42Voice", cancellationToken).ConfigureAwait(false) ? "t42Voice" : null);
            if (tableName == null) return (false, "Voice table not found.");
            var keyCol = await ColumnExistsAsync(conn, tableName, "dataID", cancellationToken).ConfigureAwait(false) ? "dataID" : "ID";
            var sql = $"DELETE FROM [{tableName}] WHERE [{keyCol}] = @id";
            await using var cmd = new SqlCommand(sql, conn);
            cmd.Parameters.AddWithValue("@id", id);
            await cmd.ExecuteNonQueryAsync(cancellationToken).ConfigureAwait(false);
            return (true, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService DeleteVoice: {ex.Message}");
            return (false, ex.Message);
        }
    }

    private static async Task<bool> TableExistsAsync(SqlConnection connection, string tableName, CancellationToken ct)
    {
        try
        {
            var sql = "SELECT 1 FROM INFORMATION_SCHEMA.TABLES WHERE LOWER(TABLE_NAME) = LOWER(@name)";
            await using var cmd = new SqlCommand(sql, connection);
            cmd.Parameters.AddWithValue("@name", tableName);
            var o = await cmd.ExecuteScalarAsync(ct);
            return o != null;
        }
        catch
        {
            return false;
        }
    }

    private static string GetString(SqlDataReader reader, int ordinal)
    {
        if (reader.IsDBNull(ordinal)) return "";
        var v = reader.GetValue(ordinal);
        return v?.ToString()?.Trim() ?? "";
    }

    private static int TryGetOrdinal(SqlDataReader reader, string name)
    {
        try { return reader.GetOrdinal(name); }
        catch { return -1; }
    }

    private static bool ColumnExists(SqlConnection connection, string tableName, string columnName)
    {
        try
        {
            var sql = "SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE LOWER(TABLE_NAME) = LOWER(@t) AND LOWER(COLUMN_NAME) = LOWER(@c)";
            using var cmd = new SqlCommand(sql, connection);
            cmd.Parameters.AddWithValue("@t", tableName);
            cmd.Parameters.AddWithValue("@c", columnName);
            var o = cmd.ExecuteScalar();
            return o != null;
        }
        catch { return false; }
    }

    private static async Task<bool> ColumnExistsAsync(SqlConnection connection, string tableName, string columnName, CancellationToken ct)
    {
        try
        {
            var sql = "SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE LOWER(TABLE_NAME) = LOWER(@t) AND LOWER(COLUMN_NAME) = LOWER(@c)";
            await using var cmd = new SqlCommand(sql, connection);
            cmd.Parameters.AddWithValue("@t", tableName);
            cmd.Parameters.AddWithValue("@c", columnName);
            var o = await cmd.ExecuteScalarAsync(ct).ConfigureAwait(false);
            return o != null;
        }
        catch { return false; }
    }

    private static string FormatRecordModifyDate(SqlDataReader reader, int ordinal)
    {
        if (ordinal < 0 || reader.IsDBNull(ordinal)) return "";
        var v = reader.GetValue(ordinal);
        if (v == null) return "";
        if (v is DateTime dt) return dt.ToString("yyyy.MM.dd HH:mm:ss");
        if (v is long unix && unix > 0) return FormatUnixDate(unix);
        if (v is int unix32 && unix32 > 0) return FormatUnixDate(unix32);
        return v.ToString()?.Trim() ?? "";
    }

    private static string FormatUnixDate(long unixSeconds)
    {
        try
        {
            var epoch = new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc);
            var dt = epoch.AddSeconds(unixSeconds).ToLocalTime();
            return dt.ToString("yyyy.MM.dd HH:mm:ss");
        }
        catch { return unixSeconds.ToString(); }
    }

    private static long GetInt64(SqlDataReader reader, int ordinal)
    {
        if (reader.IsDBNull(ordinal)) return 0L;
        var v = reader.GetValue(ordinal);
        if (v == null) return 0L;
        try { return Convert.ToInt64(v); }
        catch { return 0L; }
    }

    private static string FormatMs(long ms)
    {
        if (ms <= 0) return "0:00";
        var sec = (int)(ms / 1000);
        var min = sec / 60;
        sec %= 60;
        return $"{min:D1}:{sec:D2}";
    }

    /// <summary>Load titles for dropdown: song categories (from tblMDSongCategory).</summary>
    public static async Task<IReadOnlyList<string>> LoadSongCategoryTitlesAsync(CancellationToken ct = default)
    {
        var (list, _) = await LoadCategoriesAsync(ct);
        return list.Select(c => c.Name).ToList();
    }

    /// <summary>Load titles for dropdown: CLX/Jingle categories (from tblMDSignalGroups).</summary>
    public static async Task<IReadOnlyList<string>> LoadSignalGroupTitlesAsync(CancellationToken ct = default)
    {
        var list = new List<string>();
        try
        {
            await using var conn = new SqlConnection(ConnectionString);
            await conn.OpenAsync(ct);
            if (!await TableExistsAsync(conn, "tblMDSignalGroups", ct)) return list;
            const string sql = "SELECT title FROM tblMDSignalGroups WHERE title IS NOT NULL AND LTRIM(RTRIM(title)) <> '' ORDER BY title";
            await using var cmd = new SqlCommand(sql, conn);
            await using var r = await cmd.ExecuteReaderAsync(ct);
            var ord = r.GetOrdinal("title");
            while (await r.ReadAsync(ct)) list.Add(GetString(r, ord));
            return list;
        }
        catch { return list; }
    }

    /// <summary>Load titles for dropdown: styles (tblMDSongStyle).</summary>
    public static async Task<IReadOnlyList<string>> LoadStyleTitlesAsync(CancellationToken ct = default)
    {
        return await LoadTitlesFromTableAsync("tblMDSongStyle", "title", ct);
    }

    /// <summary>Load titles for dropdown: languages (tblMDLanguage, format: title - shortTitle).</summary>
    public static async Task<IReadOnlyList<string>> LoadLanguageTitlesAsync(CancellationToken ct = default)
    {
        var list = new List<string>();
        try
        {
            await using var conn = new SqlConnection(ConnectionString);
            await conn.OpenAsync(ct);
            if (!await TableExistsAsync(conn, "tblMDLanguage", ct)) return list;
            var hasShort = ColumnExists(conn, "tblMDLanguage", "shortTitle");
            var sel = hasShort ? "title, shortTitle" : "title";
            var sql = $"SELECT {sel} FROM tblMDLanguage ORDER BY title";
            await using var cmd = new SqlCommand(sql, conn);
            await using var r = await cmd.ExecuteReaderAsync(ct);
            var titleOrd = r.GetOrdinal("title");
            var shortOrd = hasShort ? r.GetOrdinal("shortTitle") : -1;
            while (await r.ReadAsync(ct))
            {
                var t = GetString(r, titleOrd);
                var s = shortOrd >= 0 ? GetString(r, shortOrd) : "";
                list.Add(string.IsNullOrWhiteSpace(s) ? t : t + " - " + s);
            }
            return list;
        }
        catch { return list; }
    }

    /// <summary>Load titles for dropdown: performers (tblMDPerformer).</summary>
    public static async Task<IReadOnlyList<string>> LoadPerformerTitlesAsync(CancellationToken ct = default)
    {
        return await LoadTitlesFromTableAsync("tblMDPerformer", "title", ct);
    }

    /// <summary>Load titles for dropdown: publishers (tblMDPublisher).</summary>
    public static async Task<IReadOnlyList<string>> LoadPublisherTitlesAsync(CancellationToken ct = default)
    {
        return await LoadTitlesFromTableAsync("tblMDPublisher", "title", ct);
    }

    /// <summary>Load titles for dropdown: authors (tblMDAuthor).</summary>
    public static async Task<IReadOnlyList<string>> LoadAuthorTitlesAsync(CancellationToken ct = default)
    {
        return await LoadTitlesFromTableAsync("tblMDAuthor", "title", ct);
    }

    /// <summary>Load titles for dropdown: albums. Tries tblMDAlbum, tblMDMedia.</summary>
    public static async Task<IReadOnlyList<string>> LoadAlbumTitlesAsync(CancellationToken ct = default)
    {
        foreach (var (tbl, col) in new[] { ("tblMDAlbum", "title"), ("tblMDMedia", "title") })
        {
            try
            {
                await using var conn = new SqlConnection(ConnectionString);
                await conn.OpenAsync(ct);
                if (await TableExistsAsync(conn, tbl, ct))
                    return await LoadTitlesFromTableAsync(tbl, col, ct);
            }
            catch { /* try next */ }
        }
        return Array.Empty<string>();
    }

    private static async Task<IReadOnlyList<string>> LoadTitlesFromTableAsync(string table, string column, CancellationToken ct)
    {
        var list = new List<string>();
        try
        {
            await using var conn = new SqlConnection(ConnectionString);
            await conn.OpenAsync(ct);
            if (!await TableExistsAsync(conn, table, ct) || !ColumnExists(conn, table, column)) return list;
            var sql = $"SELECT [{column}] FROM [{table}] WHERE [{column}] IS NOT NULL AND LTRIM(RTRIM([{column}])) <> '' ORDER BY [{column}]";
            await using var cmd = new SqlCommand(sql, conn);
            await using var r = await cmd.ExecuteReaderAsync(ct);
            var ord = r.GetOrdinal(column);
            while (await r.ReadAsync(ct)) list.Add(GetString(r, ord));
            return list;
        }
        catch { return list; }
    }

    /// <summary>Formats intro: if numeric (ms), converts to min:sec; otherwise returns as-is (e.g. "00" or preformatted).</summary>
    private static string FormatIntro(string? intro)
    {
        if (string.IsNullOrWhiteSpace(intro)) return "--";
        if (long.TryParse(intro.Trim(), out var ms) && ms >= 0)
            return FormatMs(ms);
        return intro.Trim();
    }
}

/// <summary>Right-panel detail only. Loaded by LoadSongDetailAsync.</summary>
public sealed class SongDetailDto
{
    public string Performer { get; }
    public string Title { get; }
    public string Year { get; }
    public string Version { get; }
    public string ShortInfo { get; }
    public string Author { get; }
    public string Publisher { get; }
    public string Category { get; }
    public string Style { get; }
    public string TempoDisplay { get; }
    public string Language { get; }
    public string LastModified { get; }
    public string Intro { get; }
    public string AgeRating { get; }
    public string Mttv { get; }
    public string Origin { get; }

    public SongDetailDto(string performer, string title, string year, string version, string shortInfo,
        string author, string publisher, string category, string style, string tempoDisplay, string language, string lastModified,
        string intro = "--", string ageRating = "", string mttv = "", string origin = "")
    {
        Performer = performer ?? "";
        Title = title ?? "";
        Year = year ?? "";
        Version = version ?? "";
        ShortInfo = shortInfo ?? "";
        Author = author ?? "";
        Publisher = publisher ?? "";
        Category = category ?? "";
        Style = style ?? "";
        TempoDisplay = tempoDisplay ?? "";
        Language = language ?? "";
        LastModified = lastModified ?? "";
        Intro = intro ?? "--";
        AgeRating = ageRating ?? "";
        Mttv = mttv ?? "";
        Origin = origin ?? "";
    }
}
