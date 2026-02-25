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
    private static string StructureConnectionString => DatabaseService.BuildConnectionString("d42Structure");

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
        public bool HasFileLengthCol { get; }

        public SongDetailSchemaInfo(string tableName, string keyCol, bool hasModDate, bool hasVersionCol, bool hasShortInfoCol,
            bool hasTempoCol, bool hasYearCol, bool hasBpmCol, bool hasAuthTable, bool hasPubTable, bool hasStyleTable,
            bool hasLangTable, bool hasLangShortTitle, bool hasTempoTable, bool hasIntro, bool hasAges, bool hasMttv, bool hasOrigin,
            bool hasFileLengthCol = false)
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
            HasFileLengthCol = hasFileLengthCol;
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
        var radioTask = LoadRadioStationsForMAMAsync(ct);

        await Task.WhenAll(categoriesTask, styleTask, langTask, performerTask, albumTask, publisherTask, authorTask, radioTask).ConfigureAwait(false);

        return new MAMDropdownData(
            (await categoriesTask.ConfigureAwait(false)).ToList(),
            (await styleTask.ConfigureAwait(false)).ToList(),
            (await langTask.ConfigureAwait(false)).ToList(),
            (await performerTask.ConfigureAwait(false)).ToList(),
            (await albumTask.ConfigureAwait(false)).ToList(),
            (await publisherTask.ConfigureAwait(false)).ToList(),
            (await authorTask.ConfigureAwait(false)).ToList(),
            await radioTask.ConfigureAwait(false)
        );
    }

    /// <summary>Radio station (id, title) from d42Structure.strRadios for MAM dropdown. Empty list if table missing.</summary>
    public static async Task<IReadOnlyList<(int Id, string Title)>> LoadRadioStationsForMAMAsync(CancellationToken ct = default)
    {
        try
        {
            var connStr = DatabaseService.BuildConnectionString("d42Structure");
            await using var conn = new SqlConnection(connStr);
            await conn.OpenAsync(ct).ConfigureAwait(false);
            await using var cmd = new SqlCommand("SELECT radioID, title FROM strRadios ORDER BY radioID", conn);
            var list = new List<(int Id, string Title)>();
            await using var r = await cmd.ExecuteReaderAsync(ct).ConfigureAwait(false);
            while (await r.ReadAsync(ct).ConfigureAwait(false))
            {
                var id = r.IsDBNull(0) ? 0 : r.GetInt32(0);
                var title = r.IsDBNull(1) ? "" : r.GetString(1);
                if (!string.IsNullOrWhiteSpace(title))
                    list.Add((id, title.Trim()));
            }
            return list;
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService LoadRadioStations: {ex.Message}");
            return Array.Empty<(int, string)>();
        }
    }

    public sealed record MAMDropdownData(
        IReadOnlyList<string> SongCategoryOrSignalGroupTitles,
        IReadOnlyList<string> StyleTitles,
        IReadOnlyList<string> LanguageTitles,
        IReadOnlyList<string> PerformerTitles,
        IReadOnlyList<string> AlbumTitles,
        IReadOnlyList<string> PublisherTitles,
        IReadOnlyList<string> AuthorTitles,
        IReadOnlyList<(int Id, string Title)> RadioStations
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

    /// <summary>DTO for category row in Metadata Editor Categories tab.</summary>
    public sealed record CategoryRowDto(long Id, string Title, string? ShortTitle = null, int? Color = null, long? MaxFreq = null, long? MaxFreqPerf = null);

    /// <summary>Load category rows from tblMDSongCategory for Metadata Editor Categories tab. Returns (list, null) on success or (empty list, errorMessage) on failure.</summary>
    public static async Task<(IReadOnlyList<CategoryRowDto> Rows, string? ErrorMessage)> LoadSongCategoryRowsAsync(
        CancellationToken cancellationToken = default)
    {
        var list = new List<CategoryRowDto>();
        try
        {
            await using var connection = new SqlConnection(ConnectionString);
            await connection.OpenAsync(cancellationToken);
            if (!await TableExistsAsync(connection, "tblMDSongCategory", cancellationToken))
                return (list, "Table tblMDSongCategory not found.");
            var hasShortTitle = ColumnExists(connection, "tblMDSongCategory", "ShortTitle");
            var hasElse01 = ColumnExists(connection, "tblMDSongCategory", "else01");
            var hasMaxFreq = ColumnExists(connection, "tblMDSongCategory", "maxFreq");
            var hasMaxFreqPerf = ColumnExists(connection, "tblMDSongCategory", "maxFreqPerf");
            var cols = new List<string> { "ID", "title" };
            if (hasShortTitle) cols.Add("ShortTitle");
            if (hasElse01) cols.Add("else01");
            if (hasMaxFreq) cols.Add("maxFreq");
            if (hasMaxFreqPerf) cols.Add("maxFreqPerf");
            var sql = $"SELECT {string.Join(", ", cols)} FROM tblMDSongCategory WHERE ID > 0 ORDER BY title";
            await using var cmd = new SqlCommand(sql, connection);
            await using var reader = await cmd.ExecuteReaderAsync(cancellationToken);
            var idOrd = reader.GetOrdinal("ID");
            var titleOrd = reader.GetOrdinal("title");
            var shortOrd = hasShortTitle ? reader.GetOrdinal("ShortTitle") : -1;
            var colorOrd = hasElse01 ? reader.GetOrdinal("else01") : -1;
            var maxFreqOrd = hasMaxFreq ? reader.GetOrdinal("maxFreq") : -1;
            var maxFreqPerfOrd = hasMaxFreqPerf ? reader.GetOrdinal("maxFreqPerf") : -1;
            while (await reader.ReadAsync(cancellationToken))
            {
                var id = GetInt64(reader, idOrd);
                var title = GetString(reader, titleOrd);
                var shortTitle = shortOrd >= 0 ? GetString(reader, shortOrd) : null;
                int? color = null;
                if (colorOrd >= 0 && !reader.IsDBNull(colorOrd))
                {
                    var v = reader.GetValue(colorOrd);
                    if (v != null && v != DBNull.Value)
                    {
                        try { color = Convert.ToInt32(v); }
                        catch { }
                    }
                }
                long? maxFreq = null;
                if (maxFreqOrd >= 0 && !reader.IsDBNull(maxFreqOrd))
                {
                    try { maxFreq = Convert.ToInt64(reader.GetValue(maxFreqOrd)); }
                    catch { }
                }
                long? maxFreqPerf = null;
                if (maxFreqPerfOrd >= 0 && !reader.IsDBNull(maxFreqPerfOrd))
                {
                    try { maxFreqPerf = Convert.ToInt64(reader.GetValue(maxFreqPerfOrd)); }
                    catch { }
                }
                list.Add(new CategoryRowDto(id, title ?? "", shortTitle, color, maxFreq, maxFreqPerf));
            }
            return (list, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService LoadSongCategoryRows: {ex.Message}");
            return (list, ex.Message);
        }
    }

    /// <summary>Insert a new song category. Returns (newId, null) on success or (0, errorMessage) on failure.</summary>
    public static async Task<(long NewId, string? ErrorMessage)> InsertSongCategoryAsync(string title,
        CancellationToken cancellationToken = default)
    {
        try
        {
            await using var conn = new SqlConnection(ConnectionString);
            await conn.OpenAsync(cancellationToken);
            if (!await TableExistsAsync(conn, "tblMDSongCategory", cancellationToken))
                return (0, "Table tblMDSongCategory not found.");
            var hasShortTitle = ColumnExists(conn, "tblMDSongCategory", "ShortTitle");
            var hasElse01 = ColumnExists(conn, "tblMDSongCategory", "else01");
            var hasMaxFreq = ColumnExists(conn, "tblMDSongCategory", "maxFreq");
            var hasMaxFreqPerf = ColumnExists(conn, "tblMDSongCategory", "maxFreqPerf");
            var hasHourDiff = ColumnExists(conn, "tblMDSongCategory", "hourDiff");
            var hasDeleted = ColumnExists(conn, "tblMDSongCategory", "tDeleted");
            var cols = new List<string> { "title" };
            var vals = new List<string> { "@title" };
            if (hasShortTitle) { cols.Add("ShortTitle"); vals.Add("@shortTitle"); }
            if (hasElse01) { cols.Add("else01"); vals.Add("0"); }
            if (hasMaxFreq) { cols.Add("maxFreq"); vals.Add("3600"); }
            if (hasMaxFreqPerf) { cols.Add("maxFreqPerf"); vals.Add("3600"); }
            if (hasHourDiff) { cols.Add("hourDiff"); vals.Add("3600"); }
            if (hasDeleted) { cols.Add("tDeleted"); vals.Add("0"); }
            var sql = $"INSERT INTO tblMDSongCategory ({string.Join(", ", cols)}) OUTPUT INSERTED.ID VALUES ({string.Join(", ", vals)})";
            await using var cmd = new SqlCommand(sql, conn);
            cmd.Parameters.AddWithValue("@title", (object?)title?.Trim() ?? DBNull.Value);
            if (hasShortTitle) cmd.Parameters.AddWithValue("@shortTitle", (object?)title?.Trim() ?? DBNull.Value);
            var newId = (long)(await cmd.ExecuteScalarAsync(cancellationToken) ?? 0L);
            InvalidateDropdownCache();
            return (newId, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService InsertSongCategory: {ex.Message}");
            return (0, ex.Message);
        }
    }

    /// <summary>Delete a song category by ID. Returns (true, null) on success or (false, errorMessage) on failure.</summary>
    public static async Task<(bool Success, string? ErrorMessage)> DeleteSongCategoryAsync(long id,
        CancellationToken cancellationToken = default)
    {
        try
        {
            await using var conn = new SqlConnection(ConnectionString);
            await conn.OpenAsync(cancellationToken);
            if (!await TableExistsAsync(conn, "tblMDSongCategory", cancellationToken))
                return (false, "Table tblMDSongCategory not found.");
            const string sql = "DELETE FROM tblMDSongCategory WHERE ID = @id";
            await using var cmd = new SqlCommand(sql, conn);
            cmd.Parameters.AddWithValue("@id", id);
            await cmd.ExecuteNonQueryAsync(cancellationToken);
            InvalidateDropdownCache();
            return (true, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService DeleteSongCategory: {ex.Message}");
            return (false, ex.Message);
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
        int? limit = null,
        int? offset = null,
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
            if (limit.HasValue && limit.Value > 0)
                sql += " OFFSET @offset ROWS FETCH NEXT @limit ROWS ONLY";

            await using var cmd = new SqlCommand(sql, connection);
            if (categoryId.HasValue && hasGroup)
                cmd.Parameters.AddWithValue("@categoryId", categoryId.Value);
            if (limit.HasValue && limit.Value > 0)
            {
                cmd.Parameters.AddWithValue("@offset", offset.GetValueOrDefault(0) < 0 ? 0 : offset.GetValueOrDefault(0));
                cmd.Parameters.AddWithValue("@limit", limit.Value);
            }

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
    /// Load CLX categories for left panel: "All stations", "All CLX", then groups from strCLXGroup (d42Structure).
    /// CLX uses strCLXGroup, not tblMDSignalGroups (which is for Jingles). Returns (list, null) on success or (empty list, errorMessage) on failure.
    /// </summary>
    public static async Task<(IReadOnlyList<CLXCategoryItem> Categories, string? ErrorMessage)> LoadCLXCategoriesAsync(
        CancellationToken cancellationToken = default)
    {
        var list = new List<CLXCategoryItem>();
        try
        {
            list.Add(new CLXCategoryItem(CLXCategoryAllStations, "All stations"));
            list.Add(new CLXCategoryItem(CLXCategoryAllCLX, "All CLX"));

            await using var connection = new SqlConnection(StructureConnectionString);
            await connection.OpenAsync(cancellationToken);

            var hasClxGroups = await TableExistsAsync(connection, "strCLXGroup", cancellationToken);
            if (hasClxGroups && ColumnExists(connection, "strCLXGroup", "ID") && ColumnExists(connection, "strCLXGroup", "title"))
            {
                const string sql = "SELECT ID, title FROM strCLXGroup ORDER BY title";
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
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService LoadCLXCategories: {ex.Message}");
            return (list, ex.Message);
        }
    }

    /// <summary>
    /// Load CLX items for list panel: id, title, length. Filter by category (group id) when not All stations/All CLX.
    /// CLX uses strCLXComp (d42Structure), not dt42Jingle. Core: DataGetCLX, clxQuerySurfer.
    /// </summary>
    public static async Task<(IReadOnlyList<CLXItem> Items, string? ErrorMessage)> LoadCLXItemsAsync(
        long? categoryId,
        int? limit = null,
        int? offset = null,
        CancellationToken cancellationToken = default)
    {
        var list = new List<CLXItem>();
        try
        {
            await using var connection = new SqlConnection(StructureConnectionString);
            await connection.OpenAsync(cancellationToken);

            if (!await TableExistsAsync(connection, "strCLXComp", cancellationToken))
                return (list, "Table strCLXComp not found in d42Structure.");

            var hasRefLength = ColumnExists(connection, "strCLXComp", "refLength");
            var hasCompCode = ColumnExists(connection, "strCLXComp", "compCode");
            var lenSelect = hasRefLength ? "s.refLength" : "0";
            var delFilter = hasCompCode ? " AND (s.compCode NOT LIKE '%DEL|%' OR s.compCode IS NULL)" : "";
            var sql = $@"SELECT s.ID, s.title, {lenSelect} AS LengthMs
                FROM [strCLXComp] s
                WHERE s.ID > 0{delFilter}";
            var filterByGroup = categoryId.HasValue && categoryId.Value >= 0;
            if (filterByGroup)
                sql += " AND s.groupID = @categoryId";
            sql += " ORDER BY s.title";
            if (limit.HasValue && limit.Value > 0)
                sql += " OFFSET @offset ROWS FETCH NEXT @limit ROWS ONLY";

            await using var cmd = new SqlCommand(sql, connection);
            if (filterByGroup)
                cmd.Parameters.AddWithValue("@categoryId", categoryId!.Value);
            if (limit.HasValue && limit.Value > 0)
            {
                cmd.Parameters.AddWithValue("@offset", offset.GetValueOrDefault(0) < 0 ? 0 : offset.GetValueOrDefault(0));
                cmd.Parameters.AddWithValue("@limit", limit.Value);
            }

            await using var reader = await cmd.ExecuteReaderAsync(cancellationToken);
            var idOrd = reader.GetOrdinal("ID");
            var titleOrd = reader.GetOrdinal("title");
            var lenOrd = reader.GetOrdinal("LengthMs");

            while (await reader.ReadAsync(cancellationToken))
            {
                var id = GetInt64(reader, idOrd);
                var title = GetString(reader, titleOrd);
                var lengthMs = GetInt64(reader, lenOrd);
                var lengthStr = lengthMs > 0 ? FormatMs(lengthMs) : "--:--";
                list.Add(new CLXItem(id, title, lengthStr, lengthMs, ""));
            }
            return (list, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService LoadCLXItems: {ex.Message}");
            return (list, ex.Message);
        }
    }

    /// <summary>Load CLX composition fields (Opener, BedLoop, Vish, Closer) for right-panel detail. Returns (opener, bedLoop, vish, closer) or empty strings.</summary>
    public static async Task<(string Opener, string BedLoop, string Vish, string Closer)> LoadCLXDetailAsync(long clxId, CancellationToken cancellationToken = default)
    {
        try
        {
            await using var connection = new SqlConnection(StructureConnectionString);
            await connection.OpenAsync(cancellationToken).ConfigureAwait(false);
            if (!await TableExistsAsync(connection, "strCLXComp", cancellationToken).ConfigureAwait(false))
                return ("", "", "", "");

            var hasBeg1 = ColumnExists(connection, "strCLXComp", "beginningTitle1");
            var hasBeg2 = ColumnExists(connection, "strCLXComp", "beginningTitle2");
            var hasUnderlay = ColumnExists(connection, "strCLXComp", "underlayTitle");
            var hasEnd1 = ColumnExists(connection, "strCLXComp", "endingTitle1");
            var hasEnd2 = ColumnExists(connection, "strCLXComp", "endingTitle2");
            var hasBreak = ColumnExists(connection, "strCLXComp", "breakTitle");

            var cols = new List<string> { "ID" };
            if (hasBeg1) cols.Add("beginningTitle1");
            if (hasBeg2) cols.Add("beginningTitle2");
            if (hasUnderlay) cols.Add("underlayTitle");
            if (hasEnd1) cols.Add("endingTitle1");
            if (hasEnd2) cols.Add("endingTitle2");
            if (hasBreak) cols.Add("breakTitle");

            var sql = $"SELECT {string.Join(", ", cols)} FROM [strCLXComp] WHERE ID = @id";
            await using var cmd = new SqlCommand(sql, connection);
            cmd.Parameters.AddWithValue("@id", clxId);
            await using var reader = await cmd.ExecuteReaderAsync(cancellationToken).ConfigureAwait(false);
            if (!await reader.ReadAsync(cancellationToken).ConfigureAwait(false))
                return ("", "", "", "");

            var opener = "";
            if (hasBeg1)
            {
                opener = GetString(reader, reader.GetOrdinal("beginningTitle1")) ?? "";
                if (hasBeg2)
                {
                    var beg2 = GetString(reader, reader.GetOrdinal("beginningTitle2")) ?? "";
                    if (!string.IsNullOrWhiteSpace(beg2))
                        opener = string.IsNullOrWhiteSpace(opener) ? beg2 : opener + " / " + beg2;
                }
            }
            var bedLoop = hasUnderlay ? GetString(reader, reader.GetOrdinal("underlayTitle")) ?? "" : "";
            var vish = hasBreak ? GetString(reader, reader.GetOrdinal("breakTitle")) ?? "" : "";
            var closer = "";
            if (hasEnd1)
            {
                closer = GetString(reader, reader.GetOrdinal("endingTitle1")) ?? "";
                if (hasEnd2)
                {
                    var end2 = GetString(reader, reader.GetOrdinal("endingTitle2")) ?? "";
                    if (!string.IsNullOrWhiteSpace(end2))
                        closer = string.IsNullOrWhiteSpace(closer) ? end2 : closer + " / " + end2;
                }
            }

            return (opener, bedLoop, vish, closer);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService LoadCLXDetail: {ex.Message}");
            return ("", "", "", "");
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
        int? limit = null,
        int? offset = null,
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
            if (limit.HasValue && limit.Value > 0)
                sql += " OFFSET @offset ROWS FETCH NEXT @limit ROWS ONLY";

            await using var cmd = new SqlCommand(sql, connection);
            if (filterByGroup)
                cmd.Parameters.AddWithValue("@categoryId", categoryId!.Value);
            if (limit.HasValue && limit.Value > 0)
            {
                cmd.Parameters.AddWithValue("@offset", offset.GetValueOrDefault(0) < 0 ? 0 : offset.GetValueOrDefault(0));
                cmd.Parameters.AddWithValue("@limit", limit.Value);
            }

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
                var hasFileLengthCol = await ColumnExistsAsync(connForSchema, tableName, "md_00_FileLength", cancellationToken).ConfigureAwait(false);

                schema = new SongDetailSchemaInfo(tableName, keyCol, hasModDate, hasVersionCol, hasShortInfoCol, hasTempoCol, hasYearCol, hasBpmCol,
                    hasAuthTable, hasPubTable, hasStyleTable, hasLangTable, hasLangShortTitle, hasTempoTable, hasIntro, hasAges, hasMttv, hasOrigin, hasFileLengthCol);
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
            var hasFilterCommand = ColumnExists(connection, s.TableName, "md_07_FilterCommand");
            var filterSelect = hasFilterCommand ? "s.md_07_FilterCommand" : "CAST(NULL AS NVARCHAR(200)) AS md_07_FilterCommand";
            var hasRadioId = ColumnExists(connection, s.TableName, "md_00_RadioID");
            var radioSelect = hasRadioId ? "s.md_00_RadioID" : "0 AS md_00_RadioID";
            var hasContentText = ColumnExists(connection, s.TableName, "md_01_Text");
            var hasContentDescription = ColumnExists(connection, s.TableName, "md_01_Description");
            var hasContentKeywords = ColumnExists(connection, s.TableName, "md_01_KeyWords");
            var contentTextSelect = hasContentText ? "s.md_01_Text AS ContentText" : "CAST(NULL AS NVARCHAR(MAX)) AS ContentText";
            var contentDescSelect = hasContentDescription ? "s.md_01_Description AS ContentDescription" : "CAST(NULL AS NVARCHAR(MAX)) AS ContentDescription";
            var contentKwSelect = hasContentKeywords ? "s.md_01_KeyWords AS ContentKeywords" : "CAST(NULL AS NVARCHAR(MAX)) AS ContentKeywords";

            var hasContributor = ColumnExists(connection, s.TableName, "md_02_Contributor");
            var hasContributorRole = ColumnExists(connection, s.TableName, "md_02_ContributorRole");
            var hasContributorData = ColumnExists(connection, s.TableName, "md_02_ContributorData");
            var hasCast = ColumnExists(connection, s.TableName, "md_02_Cast");
            var hasEditor1 = ColumnExists(connection, s.TableName, "md_00_Editor1");
            var hasEditor2 = ColumnExists(connection, s.TableName, "md_00_Editor2");
            var contribTable = await TableExistsAsync(connection, "tblMDContributor", cancellationToken).ConfigureAwait(false);
            var contribSelect = hasContributor && contribTable ? "contrib.title AS ScsFeaturing" : (hasContributor ? "CAST(s.md_02_Contributor AS NVARCHAR(20)) AS ScsFeaturing" : "CAST(NULL AS NVARCHAR(200)) AS ScsFeaturing");
            var contribJoin = hasContributor && contribTable ? "LEFT JOIN tblMDContributor contrib ON s.md_02_Contributor = contrib.ID" : "";
            var contributorRoleSelect = hasContributorRole ? "s.md_02_ContributorRole AS ScsFeaturingRole" : "CAST(NULL AS NVARCHAR(500)) AS ScsFeaturingRole";
            var contributorDataSelect = hasContributorData ? "s.md_02_ContributorData AS ScsFeaturingBiographicalData" : "CAST(NULL AS NVARCHAR(MAX)) AS ScsFeaturingBiographicalData";
            var castSelect = hasCast ? "s.md_02_Cast AS ScsCast" : "CAST(NULL AS NVARCHAR(MAX)) AS ScsCast";
            var editor1Select = hasEditor1 ? "s.md_00_Editor1" : "CAST(NULL AS BIGINT) AS md_00_Editor1";
            var editor2Select = hasEditor2 ? "s.md_00_Editor2" : "CAST(NULL AS BIGINT) AS md_00_Editor2";

            var hasRecordDate = ColumnExists(connection, s.TableName, "md_03_RecordDate");
            var hasRecordComputer = ColumnExists(connection, s.TableName, "md_03_RecordComputer");
            var hasRecordMode = ColumnExists(connection, s.TableName, "md_03_RecordMode");
            var hasRecorderUser = ColumnExists(connection, s.TableName, "md_03_RecorderUser");
            var hasRecordModifyDate = ColumnExists(connection, s.TableName, "md_03_RecordModifyDate");
            var hasRecordModifyComputer = ColumnExists(connection, s.TableName, "md_03_RecordModifyComputer");
            var hasRecordModifyMode = ColumnExists(connection, s.TableName, "md_03_RecordModifyMode");
            var hasRecordModifyUser = ColumnExists(connection, s.TableName, "md_03_RecordModifyUser");
            var hasDataCreationDate = ColumnExists(connection, s.TableName, "md_03_DataCreationDate");
            var hasDataCreationComputer = ColumnExists(connection, s.TableName, "md_03_DataCreationComputer");
            var hasDataCreationMode = ColumnExists(connection, s.TableName, "md_03_DataCreationMode");
            var hasDataCreationUser = ColumnExists(connection, s.TableName, "md_03_DataCreationUser");
            var hasDataModifyDate = ColumnExists(connection, s.TableName, "md_03_DataModifyDate");
            var hasDataModifyComputer = ColumnExists(connection, s.TableName, "md_03_DataModifyComputer");
            var hasDataModifyMode = ColumnExists(connection, s.TableName, "md_03_DataModifyMode");
            var hasDataModifyUser = ColumnExists(connection, s.TableName, "md_03_DataModifyUser");
            var hasSource = ColumnExists(connection, s.TableName, "md_03_Source");
            var hasMfnId = ColumnExists(connection, s.TableName, "md_03_MFNID");
            var hasQuality = ColumnExists(connection, s.TableName, "md_03_Quality");
            var hasArchiveRecorder = ColumnExists(connection, s.TableName, "md_03_ArchiveRecorder");
            var hasReviewer = ColumnExists(connection, s.TableName, "md_03_Reviewer");
            var hasValidityDate = ColumnExists(connection, s.TableName, "md_03_ValidityDate");
            var hasCopyrightExpirationDate = ColumnExists(connection, s.TableName, "md_03_CopyrightExpirationDate");

            var prodRecordDate = hasRecordDate ? "s.md_03_RecordDate AS RecordingTimeUnix" : "CAST(0 AS BIGINT) AS RecordingTimeUnix";
            var prodRecordComputer = hasRecordComputer ? "s.md_03_RecordComputer AS PlaceOfRecording" : "CAST(NULL AS NVARCHAR(200)) AS PlaceOfRecording";
            var prodRecordMode = hasRecordMode ? "s.md_03_RecordMode AS ModeOfRecording" : "CAST(NULL AS NVARCHAR(100)) AS ModeOfRecording";
            var prodRecorderUser = hasRecorderUser ? "s.md_03_RecorderUser" : "CAST(0 AS BIGINT) AS md_03_RecorderUser";
            var prodModDate = hasRecordModifyDate ? "s.md_03_RecordModifyDate AS ModTimeUnix" : "CAST(0 AS BIGINT) AS ModTimeUnix";
            var prodModComputer = hasRecordModifyComputer ? "s.md_03_RecordModifyComputer AS ModPlace" : "CAST(NULL AS NVARCHAR(200)) AS ModPlace";
            var prodModMode = hasRecordModifyMode ? "s.md_03_RecordModifyMode AS ModMode" : "CAST(NULL AS NVARCHAR(100)) AS ModMode";
            var prodModUser = hasRecordModifyUser ? "s.md_03_RecordModifyUser" : "CAST(0 AS BIGINT) AS md_03_RecordModifyUser";
            var prodDataCreateDate = hasDataCreationDate ? "s.md_03_DataCreationDate AS DataEntryTimeUnix" : "CAST(0 AS BIGINT) AS DataEntryTimeUnix";
            var prodDataCreateComputer = hasDataCreationComputer ? "s.md_03_DataCreationComputer AS PlaceOfDataEntry" : "CAST(NULL AS NVARCHAR(200)) AS PlaceOfDataEntry";
            var prodDataCreateMode = hasDataCreationMode ? "s.md_03_DataCreationMode AS ModeOfDataEntry" : "CAST(NULL AS NVARCHAR(100)) AS ModeOfDataEntry";
            var prodDataCreateUser = hasDataCreationUser ? "s.md_03_DataCreationUser" : "CAST(0 AS BIGINT) AS md_03_DataCreationUser";
            var prodDataModDate = hasDataModifyDate ? "s.md_03_DataModifyDate AS DataEntryModTimeUnix" : "CAST(0 AS BIGINT) AS DataEntryModTimeUnix";
            var prodDataModComputer = hasDataModifyComputer ? "s.md_03_DataModifyComputer AS DataEntryModPlace" : "CAST(NULL AS NVARCHAR(200)) AS DataEntryModPlace";
            var prodDataModMode = hasDataModifyMode ? "s.md_03_DataModifyMode AS DataEntryModMode" : "CAST(NULL AS NVARCHAR(100)) AS DataEntryModMode";
            var prodDataModUser = hasDataModifyUser ? "s.md_03_DataModifyUser" : "CAST(0 AS BIGINT) AS md_03_DataModifyUser";
            var prodSource = hasSource ? "s.md_03_Source" : "CAST(0 AS BIGINT) AS md_03_Source";
            var prodMfnId = hasMfnId ? "s.md_03_MFNID AS MfnIdentifier" : "CAST(NULL AS NVARCHAR(100)) AS MfnIdentifier";
            var prodQuality = hasQuality ? "s.md_03_Quality" : "CAST(0 AS BIGINT) AS md_03_Quality";
            var prodArchiveRecorder = hasArchiveRecorder ? "s.md_03_ArchiveRecorder" : "CAST(0 AS BIGINT) AS md_03_ArchiveRecorder";
            var prodReviewer = hasReviewer ? "s.md_03_Reviewer" : "CAST(0 AS BIGINT) AS md_03_Reviewer";
            var prodValidityDate = hasValidityDate ? "s.md_03_ValidityDate AS ValidityDateUnix" : "CAST(0 AS BIGINT) AS ValidityDateUnix";
            var prodCopyrightDate = hasCopyrightExpirationDate ? "s.md_03_CopyrightExpirationDate AS CopyrightsValidThroughUnix" : "CAST(0 AS BIGINT) AS CopyrightsValidThroughUnix";

            var hasOnAirFirstDate = ColumnExists(connection, s.TableName, "md_04_OnAirFirstDate");
            var hasOnAirFirstTime = ColumnExists(connection, s.TableName, "md_04_OnAirFirstTime");
            var hasOnAirFirstRadio = ColumnExists(connection, s.TableName, "md_04_OnAirFirstRadio");
            var hasOnAirLastDate = ColumnExists(connection, s.TableName, "md_04_OnAirLastDate");
            var hasOnAirLastTime = ColumnExists(connection, s.TableName, "md_04_OnAirLastTime");
            var hasOnAirLastRadio = ColumnExists(connection, s.TableName, "md_04_OnAirLastRadio");
            var hasOnAirFurtherDate = ColumnExists(connection, s.TableName, "md_04_OnAirFurtherDate");
            var hasOnAirFurtherTime = ColumnExists(connection, s.TableName, "md_04_OnAirFurtherTime");
            var hasOnAirFurtherRadio = ColumnExists(connection, s.TableName, "md_04_OnAirFurtherRadio");
            var hasContactType = ColumnExists(connection, s.TableName, "md_05_ContactType");
            var hasOriginPlace = ColumnExists(connection, s.TableName, "md_05_OriginPlace");
            var hasOriginTime = ColumnExists(connection, s.TableName, "md_05_OriginTime");
            var hasRights = ColumnExists(connection, s.TableName, "md_05_Rights");
            var hasPermissionInternal = ColumnExists(connection, s.TableName, "md_05_PermissionInternal");
            var hasPermissionExternal = ColumnExists(connection, s.TableName, "md_05_PermissionExternal");
            var hasJobNumber = ColumnExists(connection, s.TableName, "md_06_JobNumber");
            var hasAdditionalInfo = ColumnExists(connection, s.TableName, "md_06_AdditionalInformation");

            var onAirFirstDate = hasOnAirFirstDate ? "s.md_04_OnAirFirstDate AS FirstOnAirDateUnix" : "CAST(0 AS BIGINT) AS FirstOnAirDateUnix";
            var onAirFirstTime = hasOnAirFirstTime ? "s.md_04_OnAirFirstTime AS FirstOnAirTimeRaw" : "CAST(NULL AS NVARCHAR(20)) AS FirstOnAirTimeRaw";
            var onAirFirstRadio = hasOnAirFirstRadio ? "s.md_04_OnAirFirstRadio" : "CAST(0 AS BIGINT) AS md_04_OnAirFirstRadio";
            var onAirLastDate = hasOnAirLastDate ? "s.md_04_OnAirLastDate AS LastOnAirDateUnix" : "CAST(0 AS BIGINT) AS LastOnAirDateUnix";
            var onAirLastTime = hasOnAirLastTime ? "s.md_04_OnAirLastTime AS LastOnAirTimeRaw" : "CAST(NULL AS NVARCHAR(20)) AS LastOnAirTimeRaw";
            var onAirLastRadio = hasOnAirLastRadio ? "s.md_04_OnAirLastRadio" : "CAST(0 AS BIGINT) AS md_04_OnAirLastRadio";
            var onAirFurtherDate = hasOnAirFurtherDate ? "s.md_04_OnAirFurtherDate AS AdditionalOnAirDatesUnix" : "CAST(0 AS BIGINT) AS AdditionalOnAirDatesUnix";
            var onAirFurtherTime = hasOnAirFurtherTime ? "s.md_04_OnAirFurtherTime AS AdditionalOnAirTimesRaw" : "CAST(NULL AS NVARCHAR(100)) AS AdditionalOnAirTimesRaw";
            var onAirFurtherRadio = hasOnAirFurtherRadio ? "s.md_04_OnAirFurtherRadio" : "CAST(0 AS BIGINT) AS md_04_OnAirFurtherRadio";
            var contactType = hasContactType ? "s.md_05_ContactType" : "CAST(0 AS BIGINT) AS md_05_ContactType";
            var originPlace = hasOriginPlace ? "s.md_05_OriginPlace" : "CAST(0 AS BIGINT) AS md_05_OriginPlace";
            var originTime = hasOriginTime ? "s.md_05_OriginTime" : "CAST(0 AS BIGINT) AS md_05_OriginTime";
            var rights = hasRights ? "s.md_05_Rights" : "CAST(0 AS BIGINT) AS md_05_Rights";
            var permInternal = hasPermissionInternal ? "s.md_05_PermissionInternal" : "CAST(0 AS BIGINT) AS md_05_PermissionInternal";
            var permExternal = hasPermissionExternal ? "s.md_05_PermissionExternal" : "CAST(0 AS BIGINT) AS md_05_PermissionExternal";
            var jobNumber = hasJobNumber ? "s.md_06_JobNumber AS ProvysId" : "CAST(NULL AS NVARCHAR(100)) AS ProvysId";
            var additionalInfo = hasAdditionalInfo ? "s.md_06_AdditionalInformation AS ProvysAdditionalInfo" : "CAST(NULL AS NVARCHAR(MAX)) AS ProvysAdditionalInfo";

            var sql = $@"SELECT p.title AS PerformerName, s.md_00_Title, {yearSelect}, {versionSelect}, {shortInfoSelect}, {radioSelect}, {contentTextSelect}, {contentDescSelect}, {contentKwSelect},
                {contribSelect}, {contributorDataSelect}, {contributorRoleSelect}, {castSelect}, {editor1Select}, {editor2Select},
                {prodRecordDate}, {prodRecordComputer}, {prodRecordMode}, {prodRecorderUser}, {prodModDate}, {prodModComputer}, {prodModMode}, {prodModUser},
                {prodDataCreateDate}, {prodDataCreateComputer}, {prodDataCreateMode}, {prodDataCreateUser}, {prodDataModDate}, {prodDataModComputer}, {prodDataModMode}, {prodDataModUser},
                {prodSource}, {prodMfnId}, {prodQuality}, {prodArchiveRecorder}, {prodReviewer}, {prodValidityDate}, {prodCopyrightDate},
                {onAirFirstDate}, {onAirFirstTime}, {onAirFirstRadio}, {onAirLastDate}, {onAirLastTime}, {onAirLastRadio}, {onAirFurtherDate}, {onAirFurtherTime}, {onAirFurtherRadio},
                {contactType}, {originPlace}, {originTime}, {rights}, {permInternal}, {permExternal}, {jobNumber}, {additionalInfo},
                {authSelect}, {pubSelect}, cat.title AS CategoryName, {styleSelect}, {bpmSelect}, {tempoSelect}, {langSelect}, {modSelect},
                {introSelect}, {agesSelect}, {mttvSelect}, {originSelect}, {filterSelect}
                FROM [{s.TableName}] s
                LEFT JOIN tblMDPerformer p ON s.md_00_Perf1ID = p.ID
                LEFT JOIN tblMDSongCategory cat ON s.md_07_PrimCat = cat.ID
                {contribJoin} {authJoin} {pubJoin} {styleJoin} {langJoin} {tempoJoin}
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
            var filterOrd = TryGetOrdinal(reader, "md_07_FilterCommand");
            var filterCommand = filterOrd >= 0 ? (GetString(reader, filterOrd) ?? "") : "";
            var radioOrd = TryGetOrdinal(reader, "md_00_RadioID");
            var radioId = radioOrd >= 0 && !reader.IsDBNull(radioOrd) ? Convert.ToInt32(reader.GetValue(radioOrd) ?? 0) : 0;
            var contentTextOrd = TryGetOrdinal(reader, "ContentText");
            var contentText = contentTextOrd >= 0 ? GetString(reader, contentTextOrd) : "";
            var contentDescOrd = TryGetOrdinal(reader, "ContentDescription");
            var contentDescription = contentDescOrd >= 0 ? GetString(reader, contentDescOrd) : "";
            var contentKwOrd = TryGetOrdinal(reader, "ContentKeywords");
            var contentKeywords = contentKwOrd >= 0 ? GetString(reader, contentKwOrd) : "";

            var scsFeaturingOrd = TryGetOrdinal(reader, "ScsFeaturing");
            var scsFeaturing = scsFeaturingOrd >= 0 ? GetString(reader, scsFeaturingOrd) : "";
            var scsFeaturingBioOrd = TryGetOrdinal(reader, "ScsFeaturingBiographicalData");
            var scsFeaturingBiographicalData = scsFeaturingBioOrd >= 0 ? GetString(reader, scsFeaturingBioOrd) : "";
            var scsFeaturingRoleOrd = TryGetOrdinal(reader, "ScsFeaturingRole");
            var scsFeaturingRole = scsFeaturingRoleOrd >= 0 ? GetString(reader, scsFeaturingRoleOrd) : "";
            var scsCastOrd = TryGetOrdinal(reader, "ScsCast");
            var scsCast = scsCastOrd >= 0 ? GetString(reader, scsCastOrd) : "";
            var editor1Ord = TryGetOrdinal(reader, "md_00_Editor1");
            var editor2Ord = TryGetOrdinal(reader, "md_00_Editor2");
            var editor1Id = editor1Ord >= 0 && !reader.IsDBNull(editor1Ord) ? Convert.ToInt64(reader.GetValue(editor1Ord) ?? 0L) : 0L;
            var editor2Id = editor2Ord >= 0 && !reader.IsDBNull(editor2Ord) ? Convert.ToInt64(reader.GetValue(editor2Ord) ?? 0L) : 0L;
            var (scsEditor, scsEditor2) = await GetUserNamesFromIdsAsync(editor1Id, editor2Id, cancellationToken).ConfigureAwait(false);

            var recDateOrd = TryGetOrdinal(reader, "RecordingTimeUnix");
            var recordingTime = recDateOrd >= 0 && !reader.IsDBNull(recDateOrd) ? FormatUnixDate(GetInt64(reader, recDateOrd)) : "";
            var placeRecOrd = TryGetOrdinal(reader, "PlaceOfRecording");
            var placeOfRecording = placeRecOrd >= 0 ? GetString(reader, placeRecOrd) : "";
            var modeRecOrd = TryGetOrdinal(reader, "ModeOfRecording");
            var modeOfRecording = modeRecOrd >= 0 ? GetString(reader, modeRecOrd) : "";
            var recorderUserOrd = TryGetOrdinal(reader, "md_03_RecorderUser");
            var recorderUserId = recorderUserOrd >= 0 ? GetInt64(reader, recorderUserOrd) : 0L;
            var (digitalizer, _) = await GetUserNamesFromIdsAsync(recorderUserId, 0, cancellationToken).ConfigureAwait(false);
            var modDateOrd = TryGetOrdinal(reader, "ModTimeUnix");
            var modTime = modDateOrd >= 0 && !reader.IsDBNull(modDateOrd) ? FormatUnixDate(GetInt64(reader, modDateOrd)) : "";
            var modPlaceOrd = TryGetOrdinal(reader, "ModPlace");
            var modPlace = modPlaceOrd >= 0 ? GetString(reader, modPlaceOrd) : "";
            var modModeOrd = TryGetOrdinal(reader, "ModMode");
            var modMode = modModeOrd >= 0 ? GetString(reader, modModeOrd) : "";
            var modUserOrd = TryGetOrdinal(reader, "md_03_RecordModifyUser");
            var modUserId = modUserOrd >= 0 ? GetInt64(reader, modUserOrd) : 0L;
            var (modifier, _) = await GetUserNamesFromIdsAsync(modUserId, 0, cancellationToken).ConfigureAwait(false);
            var dataCreateDateOrd = TryGetOrdinal(reader, "DataEntryTimeUnix");
            var dataEntryTime = dataCreateDateOrd >= 0 && !reader.IsDBNull(dataCreateDateOrd) ? FormatUnixDate(GetInt64(reader, dataCreateDateOrd)) : "";
            var dataCreateComputerOrd = TryGetOrdinal(reader, "PlaceOfDataEntry");
            var placeOfDataEntry = dataCreateComputerOrd >= 0 ? GetString(reader, dataCreateComputerOrd) : "";
            var dataCreateModeOrd = TryGetOrdinal(reader, "ModeOfDataEntry");
            var modeOfDataEntry = dataCreateModeOrd >= 0 ? GetString(reader, dataCreateModeOrd) : "";
            var dataCreateUserOrd = TryGetOrdinal(reader, "md_03_DataCreationUser");
            var dataCreateUserId = dataCreateUserOrd >= 0 ? GetInt64(reader, dataCreateUserOrd) : 0L;
            var (registeredBy, _) = await GetUserNamesFromIdsAsync(dataCreateUserId, 0, cancellationToken).ConfigureAwait(false);
            var dataModDateOrd = TryGetOrdinal(reader, "DataEntryModTimeUnix");
            var dataEntryModTime = dataModDateOrd >= 0 && !reader.IsDBNull(dataModDateOrd) ? FormatUnixDate(GetInt64(reader, dataModDateOrd)) : "";
            var dataModComputerOrd = TryGetOrdinal(reader, "DataEntryModPlace");
            var dataEntryModPlace = dataModComputerOrd >= 0 ? GetString(reader, dataModComputerOrd) : "";
            var dataModModeOrd = TryGetOrdinal(reader, "DataEntryModMode");
            var dataEntryModMode = dataModModeOrd >= 0 ? GetString(reader, dataModModeOrd) : "";
            var dataModUserOrd = TryGetOrdinal(reader, "md_03_DataModifyUser");
            var dataModUserId = dataModUserOrd >= 0 ? GetInt64(reader, dataModUserOrd) : 0L;
            var (dataEntryModifier, _) = await GetUserNamesFromIdsAsync(dataModUserId, 0, cancellationToken).ConfigureAwait(false);
            var sourceOrd = TryGetOrdinal(reader, "md_03_Source");
            var source = sourceOrd >= 0 ? GetInt64(reader, sourceOrd).ToString() : "";
            var mfnOrd = TryGetOrdinal(reader, "MfnIdentifier");
            var mfnIdentifier = mfnOrd >= 0 ? GetString(reader, mfnOrd) : "";
            var qualityOrd = TryGetOrdinal(reader, "md_03_Quality");
            var quality = qualityOrd >= 0 ? GetInt64(reader, qualityOrd).ToString() : "";
            var archiveRecOrd = TryGetOrdinal(reader, "md_03_ArchiveRecorder");
            var archiveRecId = archiveRecOrd >= 0 ? GetInt64(reader, archiveRecOrd) : 0L;
            var (archiveRegisteredBy, _) = await GetUserNamesFromIdsAsync(archiveRecId, 0, cancellationToken).ConfigureAwait(false);
            var reviewerOrd = TryGetOrdinal(reader, "md_03_Reviewer");
            var reviewerId = reviewerOrd >= 0 ? GetInt64(reader, reviewerOrd) : 0L;
            var (lectoredBy, _) = await GetUserNamesFromIdsAsync(reviewerId, 0, cancellationToken).ConfigureAwait(false);
            var validityOrd = TryGetOrdinal(reader, "ValidityDateUnix");
            var validityDate = validityOrd >= 0 && !reader.IsDBNull(validityOrd) ? FormatUnixDate(GetInt64(reader, validityOrd)) : "";
            var copyrightOrd = TryGetOrdinal(reader, "CopyrightsValidThroughUnix");
            var copyrightsValidThrough = copyrightOrd >= 0 && !reader.IsDBNull(copyrightOrd) ? FormatUnixDate(GetInt64(reader, copyrightOrd)) : "";

            var firstOnAirDateOrd = TryGetOrdinal(reader, "FirstOnAirDateUnix");
            var firstOnAirDate = firstOnAirDateOrd >= 0 && !reader.IsDBNull(firstOnAirDateOrd) ? FormatUnixDate(GetInt64(reader, firstOnAirDateOrd)) : "";
            var firstOnAirTimeOrd = TryGetOrdinal(reader, "FirstOnAirTimeRaw");
            var firstOnAirTime = firstOnAirTimeOrd >= 0 ? FormatOnAirTime(GetString(reader, firstOnAirTimeOrd)) : "";
            var firstOnAirRadioOrd = TryGetOrdinal(reader, "md_04_OnAirFirstRadio");
            var firstOnAirRadioId = firstOnAirRadioOrd >= 0 ? GetInt64(reader, firstOnAirRadioOrd) : 0L;
            var firstOnAirRadio = await ResolveRadioIdToTitleAsync(firstOnAirRadioId, cancellationToken).ConfigureAwait(false);
            var lastOnAirDateOrd = TryGetOrdinal(reader, "LastOnAirDateUnix");
            var lastOnAirDate = lastOnAirDateOrd >= 0 && !reader.IsDBNull(lastOnAirDateOrd) ? FormatUnixDate(GetInt64(reader, lastOnAirDateOrd)) : "";
            var lastOnAirTimeOrd = TryGetOrdinal(reader, "LastOnAirTimeRaw");
            var lastOnAirTime = lastOnAirTimeOrd >= 0 ? FormatOnAirTime(GetString(reader, lastOnAirTimeOrd)) : "";
            var lastOnAirRadioOrd = TryGetOrdinal(reader, "md_04_OnAirLastRadio");
            var lastOnAirRadioId = lastOnAirRadioOrd >= 0 ? GetInt64(reader, lastOnAirRadioOrd) : 0L;
            var lastOnAirRadio = await ResolveRadioIdToTitleAsync(lastOnAirRadioId, cancellationToken).ConfigureAwait(false);
            var addOnAirDateOrd = TryGetOrdinal(reader, "AdditionalOnAirDatesUnix");
            var additionalOnAirDates = addOnAirDateOrd >= 0 && !reader.IsDBNull(addOnAirDateOrd) ? FormatUnixDate(GetInt64(reader, addOnAirDateOrd)) : "";
            var addOnAirTimeOrd = TryGetOrdinal(reader, "AdditionalOnAirTimesRaw");
            var additionalOnAirTimes = addOnAirTimeOrd >= 0 ? FormatOnAirTime(GetString(reader, addOnAirTimeOrd)) : "";
            var addOnAirRadioOrd = TryGetOrdinal(reader, "md_04_OnAirFurtherRadio");
            var addOnAirRadioId = addOnAirRadioOrd >= 0 ? GetInt64(reader, addOnAirRadioOrd) : 0L;
            var additionalOnAirRadios = await ResolveRadioIdToTitleAsync(addOnAirRadioId, cancellationToken).ConfigureAwait(false);
            var contactTypeOrd = TryGetOrdinal(reader, "md_05_ContactType");
            var contactTypeId = contactTypeOrd >= 0 ? GetInt64(reader, contactTypeOrd) : 0L;
            var connectionType = await ResolveLookupIdToTitleAsync(connection, "tblMDContactType", contactTypeId, cancellationToken).ConfigureAwait(false);
            var originPlaceOrd = TryGetOrdinal(reader, "md_05_OriginPlace");
            var originPlaceId = originPlaceOrd >= 0 ? GetInt64(reader, originPlaceOrd) : 0L;
            var origins = await ResolveLookupIdToTitleAsync(connection, "tblMDOriginPlace", originPlaceId, cancellationToken).ConfigureAwait(false);
            var originTimeOrd = TryGetOrdinal(reader, "md_05_OriginTime");
            var originTimeId = originTimeOrd >= 0 ? GetInt64(reader, originTimeOrd) : 0L;
            var originsTime = await ResolveLookupIdToTitleAsync(connection, "tblMDOriginTime", originTimeId, cancellationToken).ConfigureAwait(false);
            var rightsOrd = TryGetOrdinal(reader, "md_05_Rights");
            var rightsId = rightsOrd >= 0 ? GetInt64(reader, rightsOrd) : 0L;
            var rightsTitle = await ResolveLookupIdToTitleAsync(connection, "tblMDRights", rightsId, cancellationToken).ConfigureAwait(false);
            var permIntOrd = TryGetOrdinal(reader, "md_05_PermissionInternal");
            var permIntId = permIntOrd >= 0 ? GetInt64(reader, permIntOrd) : 0L;
            var internalRights = await ResolveLookupIdToTitleAsync(connection, "tblMDPermissionInternal", permIntId, cancellationToken).ConfigureAwait(false);
            var permExtOrd = TryGetOrdinal(reader, "md_05_PermissionExternal");
            var permExtId = permExtOrd >= 0 ? GetInt64(reader, permExtOrd) : 0L;
            var externalRights = await ResolveLookupIdToTitleAsync(connection, "tblMDPermissionExternal", permExtId, cancellationToken).ConfigureAwait(false);
            var provysIdOrd = TryGetOrdinal(reader, "ProvysId");
            var provysId = provysIdOrd >= 0 ? GetString(reader, provysIdOrd) : "";
            var provysAddInfoOrd = TryGetOrdinal(reader, "ProvysAdditionalInfo");
            var provysAdditionalInfo = provysAddInfoOrd >= 0 ? GetString(reader, provysAddInfoOrd) : "";

            return new SongDetailDto(performer, title, year, version, shortInfo, author, publisher, category, style, tempoDisplay, language, lastModified, intro, ageRating, mttv, origin, filterCommand, radioId, contentText, contentDescription, contentKeywords, scsFeaturing, scsFeaturingBiographicalData, scsFeaturingRole, scsEditor, scsEditor2, scsCast, recordingTime, placeOfRecording, modeOfRecording, digitalizer, modTime, modPlace, modMode, modifier, source, quality, mfnIdentifier, archiveRegisteredBy, dataEntryTime, placeOfDataEntry, modeOfDataEntry, registeredBy, dataEntryModTime, dataEntryModPlace, dataEntryModMode, dataEntryModifier, lectoredBy, validityDate, copyrightsValidThrough, firstOnAirDate, firstOnAirTime, firstOnAirRadio, lastOnAirDate, lastOnAirTime, lastOnAirRadio, additionalOnAirDates, additionalOnAirTimes, additionalOnAirRadios, connectionType, origins, originsTime, rightsTitle, internalRights, externalRights, provysId, provysAdditionalInfo);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService LoadSongDetail: {ex.Message}");
            return null;
        }
    }

    /// <summary>Core: ComDB_MetaData SaveThisSound / update song. Updates common editable MAM fields where columns exist.</summary>
    public static async Task<(bool Success, string? ErrorMessage)> UpdateSongDetailAsync(long songId, MAMDataGet.UpdateSongFormData form, CancellationToken cancellationToken = default)
    {
        try
        {
            static int MapOriginToDb(string? origin)
            {
                if (string.IsNullOrWhiteSpace(origin)) return 0;
                var s = origin.Trim();
                if (string.Equals(s, "Domestic", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(s, "Magyar", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(s, "M", StringComparison.OrdinalIgnoreCase) || s == "1")
                    return 1;
                if (string.Equals(s, "Foreign", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(s, "Külföldi", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(s, "K", StringComparison.OrdinalIgnoreCase) || s == "2" || s == "0")
                    return 2;
                return 0;
            }

            static int MapMttvToDb(string? mttv)
            {
                if (string.IsNullOrWhiteSpace(mttv)) return 0;
                var s = mttv.Trim();
                if (string.Equals(s, "Yes", StringComparison.OrdinalIgnoreCase) || s == "1") return 1;
                if (string.Equals(s, "No", StringComparison.OrdinalIgnoreCase) || s == "0") return 0;
                return int.TryParse(s, out var n) ? n : 0;
            }

            static int MapAgesToDb(string? ages)
            {
                if (string.IsNullOrWhiteSpace(ages)) return 0;
                return int.TryParse(ages.Trim(), out var n) ? n : 0;
            }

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
                var hasFileLengthCol = await ColumnExistsAsync(connForSchema, tableName, "md_00_FileLength", cancellationToken).ConfigureAwait(false);
                schema = new SongDetailSchemaInfo(tableName, keyCol, false, hasVersionCol, hasShortInfoCol, false, hasYearCol, false, false, false, false, false, false, false, false, false, false, hasFileLengthCol);
                lock (SchemaLock) { _songDetailSchema ??= schema; }
            }
            await using var connection = new SqlConnection(ConnectionString);
            await connection.OpenAsync(cancellationToken).ConfigureAwait(false);

            var parts = new List<string> { "md_00_Title = @Title" };
            if (schema.HasShortInfoCol) parts.Add("md_01_ShortInfo = @ShortInfo");
            if (schema.HasYearCol) parts.Add("md_00_Year = @Year");
            if (schema.HasVersionCol) parts.Add("md_00_Version = @Version");

            var hasFilterCommand = ColumnExists(connection, schema.TableName, "md_07_FilterCommand");
            if (hasFilterCommand) parts.Add("md_07_FilterCommand = @FilterCommand");
            var hasRadioId = ColumnExists(connection, schema.TableName, "md_00_RadioID");
            if (hasRadioId) parts.Add("md_00_RadioID = @RadioID");
            var hasPerf1 = ColumnExists(connection, schema.TableName, "md_00_Perf1ID");
            if (hasPerf1) parts.Add("md_00_Perf1ID = @Perf1ID");
            var hasPublisher = ColumnExists(connection, schema.TableName, "md_00_Publisher");
            if (hasPublisher) parts.Add("md_00_Publisher = @PublisherID");
            var hasAuthor1 = ColumnExists(connection, schema.TableName, "md_00_Author1");
            if (hasAuthor1) parts.Add("md_00_Author1 = @Author1ID");
            var hasPrimCat = ColumnExists(connection, schema.TableName, "md_07_PrimCat");
            if (hasPrimCat) parts.Add("md_07_PrimCat = @PrimCatID");
            var hasStyle = ColumnExists(connection, schema.TableName, "md_07_Style");
            if (hasStyle) parts.Add("md_07_Style = @StyleID");
            var hasLanguage = ColumnExists(connection, schema.TableName, "md_00_Language");
            if (hasLanguage) parts.Add("md_00_Language = @LanguageID");
            var hasOrigin = ColumnExists(connection, schema.TableName, "md_00_M_Origin");
            if (hasOrigin) parts.Add("md_00_M_Origin = @MOrigin");
            var hasAges = ColumnExists(connection, schema.TableName, "md_00_M_Ages");
            if (hasAges) parts.Add("md_00_M_Ages = @Ages");
            var hasMttv = ColumnExists(connection, schema.TableName, "md_00_M_Mttv");
            if (hasMttv) parts.Add("md_00_M_Mttv = @Mttv");
            var hasGenre = ColumnExists(connection, schema.TableName, "md_01_Genre");
            if (hasGenre) parts.Add("md_01_Genre = @GenreID");
            var hasContentText = ColumnExists(connection, schema.TableName, "md_01_Text");
            if (hasContentText) parts.Add("md_01_Text = @ContentText");
            var hasContentDescription = ColumnExists(connection, schema.TableName, "md_01_Description");
            if (hasContentDescription) parts.Add("md_01_Description = @ContentDescription");
            var hasContentKeywords = ColumnExists(connection, schema.TableName, "md_01_KeyWords");
            if (hasContentKeywords) parts.Add("md_01_KeyWords = @ContentKeywords");
            var hasContributor = ColumnExists(connection, schema.TableName, "md_02_Contributor");
            if (hasContributor) parts.Add("md_02_Contributor = @ContributorID");
            var hasContributorRole = ColumnExists(connection, schema.TableName, "md_02_ContributorRole");
            if (hasContributorRole) parts.Add("md_02_ContributorRole = @ContributorRole");
            var hasContributorData = ColumnExists(connection, schema.TableName, "md_02_ContributorData");
            if (hasContributorData) parts.Add("md_02_ContributorData = @ContributorData");
            var hasCast = ColumnExists(connection, schema.TableName, "md_02_Cast");
            if (hasCast) parts.Add("md_02_Cast = @Cast");
            var hasEditor1 = ColumnExists(connection, schema.TableName, "md_00_Editor1");
            if (hasEditor1) parts.Add("md_00_Editor1 = @Editor1ID");
            var hasEditor2 = ColumnExists(connection, schema.TableName, "md_00_Editor2");
            if (hasEditor2) parts.Add("md_00_Editor2 = @Editor2ID");
            var hasRecordDate = ColumnExists(connection, schema.TableName, "md_03_RecordDate");
            if (hasRecordDate) parts.Add("md_03_RecordDate = @RecordDate");
            var hasRecordComputer = ColumnExists(connection, schema.TableName, "md_03_RecordComputer");
            if (hasRecordComputer) parts.Add("md_03_RecordComputer = @RecordComputer");
            var hasRecordMode = ColumnExists(connection, schema.TableName, "md_03_RecordMode");
            if (hasRecordMode) parts.Add("md_03_RecordMode = @RecordMode");
            var hasRecorderUser = ColumnExists(connection, schema.TableName, "md_03_RecorderUser");
            if (hasRecorderUser) parts.Add("md_03_RecorderUser = @RecorderUserID");
            var hasRecordModifyDate = ColumnExists(connection, schema.TableName, "md_03_RecordModifyDate");
            if (hasRecordModifyDate) parts.Add("md_03_RecordModifyDate = @RecordModifyDate");
            var hasRecordModifyComputer = ColumnExists(connection, schema.TableName, "md_03_RecordModifyComputer");
            if (hasRecordModifyComputer) parts.Add("md_03_RecordModifyComputer = @RecordModifyComputer");
            var hasRecordModifyMode = ColumnExists(connection, schema.TableName, "md_03_RecordModifyMode");
            if (hasRecordModifyMode) parts.Add("md_03_RecordModifyMode = @RecordModifyMode");
            var hasRecordModifyUser = ColumnExists(connection, schema.TableName, "md_03_RecordModifyUser");
            if (hasRecordModifyUser) parts.Add("md_03_RecordModifyUser = @RecordModifyUserID");
            var hasDataCreationDate = ColumnExists(connection, schema.TableName, "md_03_DataCreationDate");
            if (hasDataCreationDate) parts.Add("md_03_DataCreationDate = @DataCreationDate");
            var hasDataCreationComputer = ColumnExists(connection, schema.TableName, "md_03_DataCreationComputer");
            if (hasDataCreationComputer) parts.Add("md_03_DataCreationComputer = @DataCreationComputer");
            var hasDataCreationMode = ColumnExists(connection, schema.TableName, "md_03_DataCreationMode");
            if (hasDataCreationMode) parts.Add("md_03_DataCreationMode = @DataCreationMode");
            var hasDataCreationUser = ColumnExists(connection, schema.TableName, "md_03_DataCreationUser");
            if (hasDataCreationUser) parts.Add("md_03_DataCreationUser = @DataCreationUserID");
            var hasDataModifyDate = ColumnExists(connection, schema.TableName, "md_03_DataModifyDate");
            if (hasDataModifyDate) parts.Add("md_03_DataModifyDate = @DataModifyDate");
            var hasDataModifyComputer = ColumnExists(connection, schema.TableName, "md_03_DataModifyComputer");
            if (hasDataModifyComputer) parts.Add("md_03_DataModifyComputer = @DataModifyComputer");
            var hasDataModifyMode = ColumnExists(connection, schema.TableName, "md_03_DataModifyMode");
            if (hasDataModifyMode) parts.Add("md_03_DataModifyMode = @DataModifyMode");
            var hasDataModifyUser = ColumnExists(connection, schema.TableName, "md_03_DataModifyUser");
            if (hasDataModifyUser) parts.Add("md_03_DataModifyUser = @DataModifyUserID");
            var hasSource = ColumnExists(connection, schema.TableName, "md_03_Source");
            if (hasSource) parts.Add("md_03_Source = @SourceID");
            var hasMfnId = ColumnExists(connection, schema.TableName, "md_03_MFNID");
            if (hasMfnId) parts.Add("md_03_MFNID = @MfnId");
            var hasQuality = ColumnExists(connection, schema.TableName, "md_03_Quality");
            if (hasQuality) parts.Add("md_03_Quality = @QualityID");
            var hasArchiveRecorder = ColumnExists(connection, schema.TableName, "md_03_ArchiveRecorder");
            if (hasArchiveRecorder) parts.Add("md_03_ArchiveRecorder = @ArchiveRecorderID");
            var hasReviewer = ColumnExists(connection, schema.TableName, "md_03_Reviewer");
            if (hasReviewer) parts.Add("md_03_Reviewer = @ReviewerID");
            var hasValidityDate = ColumnExists(connection, schema.TableName, "md_03_ValidityDate");
            if (hasValidityDate) parts.Add("md_03_ValidityDate = @ValidityDate");
            var hasCopyrightExpirationDate = ColumnExists(connection, schema.TableName, "md_03_CopyrightExpirationDate");
            if (hasCopyrightExpirationDate) parts.Add("md_03_CopyrightExpirationDate = @CopyrightExpirationDate");
            var hasOnAirFirstDate = ColumnExists(connection, schema.TableName, "md_04_OnAirFirstDate");
            if (hasOnAirFirstDate) parts.Add("md_04_OnAirFirstDate = @OnAirFirstDate");
            var hasOnAirFirstTime = ColumnExists(connection, schema.TableName, "md_04_OnAirFirstTime");
            if (hasOnAirFirstTime) parts.Add("md_04_OnAirFirstTime = @OnAirFirstTime");
            var hasOnAirFirstRadio = ColumnExists(connection, schema.TableName, "md_04_OnAirFirstRadio");
            if (hasOnAirFirstRadio) parts.Add("md_04_OnAirFirstRadio = @OnAirFirstRadioID");
            var hasOnAirLastDate = ColumnExists(connection, schema.TableName, "md_04_OnAirLastDate");
            if (hasOnAirLastDate) parts.Add("md_04_OnAirLastDate = @OnAirLastDate");
            var hasOnAirLastTime = ColumnExists(connection, schema.TableName, "md_04_OnAirLastTime");
            if (hasOnAirLastTime) parts.Add("md_04_OnAirLastTime = @OnAirLastTime");
            var hasOnAirLastRadio = ColumnExists(connection, schema.TableName, "md_04_OnAirLastRadio");
            if (hasOnAirLastRadio) parts.Add("md_04_OnAirLastRadio = @OnAirLastRadioID");
            var hasOnAirFurtherDate = ColumnExists(connection, schema.TableName, "md_04_OnAirFurtherDate");
            if (hasOnAirFurtherDate) parts.Add("md_04_OnAirFurtherDate = @OnAirFurtherDate");
            var hasOnAirFurtherTime = ColumnExists(connection, schema.TableName, "md_04_OnAirFurtherTime");
            if (hasOnAirFurtherTime) parts.Add("md_04_OnAirFurtherTime = @OnAirFurtherTime");
            var hasOnAirFurtherRadio = ColumnExists(connection, schema.TableName, "md_04_OnAirFurtherRadio");
            if (hasOnAirFurtherRadio) parts.Add("md_04_OnAirFurtherRadio = @OnAirFurtherRadioID");
            var hasContactType = ColumnExists(connection, schema.TableName, "md_05_ContactType");
            if (hasContactType) parts.Add("md_05_ContactType = @ContactTypeID");
            var hasOriginPlace = ColumnExists(connection, schema.TableName, "md_05_OriginPlace");
            if (hasOriginPlace) parts.Add("md_05_OriginPlace = @OriginPlaceID");
            var hasOriginTime = ColumnExists(connection, schema.TableName, "md_05_OriginTime");
            if (hasOriginTime) parts.Add("md_05_OriginTime = @OriginTimeID");
            var hasRights = ColumnExists(connection, schema.TableName, "md_05_Rights");
            if (hasRights) parts.Add("md_05_Rights = @RightsID");
            var hasPermissionInternal = ColumnExists(connection, schema.TableName, "md_05_PermissionInternal");
            if (hasPermissionInternal) parts.Add("md_05_PermissionInternal = @PermissionInternalID");
            var hasPermissionExternal = ColumnExists(connection, schema.TableName, "md_05_PermissionExternal");
            if (hasPermissionExternal) parts.Add("md_05_PermissionExternal = @PermissionExternalID");
            var hasJobNumber = ColumnExists(connection, schema.TableName, "md_06_JobNumber");
            if (hasJobNumber) parts.Add("md_06_JobNumber = @JobNumber");
            var hasAdditionalInfo = ColumnExists(connection, schema.TableName, "md_06_AdditionalInformation");
            if (hasAdditionalInfo) parts.Add("md_06_AdditionalInformation = @AdditionalInfo");
            var hasIntro = ColumnExists(connection, schema.TableName, "md_07_Intro1");
            if (hasIntro) parts.Add("md_07_Intro1 = @Intro1");
            var hasStartCue = ColumnExists(connection, schema.TableName, "md_07_StartCue");
            if (hasStartCue) parts.Add("md_07_StartCue = @StartCue");
            var hasEndCue = ColumnExists(connection, schema.TableName, "md_07_EndCue");
            if (hasEndCue) parts.Add("md_07_EndCue = @EndCue");
            var hasNextCue = ColumnExists(connection, schema.TableName, "md_07_NextCue");
            if (hasNextCue) parts.Add("md_07_NextCue = @NextCue");
            var hasFadeCue = ColumnExists(connection, schema.TableName, "md_07_FadeCue");
            if (hasFadeCue) parts.Add("md_07_FadeCue = @FadeCue");
            var hasLoopStart = ColumnExists(connection, schema.TableName, "md_07_LoopStart");
            if (hasLoopStart) parts.Add("md_07_LoopStart = @LoopStart");
            var hasLoopEnd = ColumnExists(connection, schema.TableName, "md_07_LoopEnd");
            if (hasLoopEnd) parts.Add("md_07_LoopEnd = @LoopEnd");
            var hasVolume = ColumnExists(connection, schema.TableName, "md_00_Volume");
            if (hasVolume) parts.Add("md_00_Volume = @Volume");
            var hasBpm = ColumnExists(connection, schema.TableName, "md_07_Bpm");
            if (hasBpm) parts.Add("md_07_Bpm = @Bpm");
            var hasMsLength = ColumnExists(connection, schema.TableName, "md_00_MSLength");
            if (hasMsLength) parts.Add("md_00_MSLength = @MSLength");
            var hasFileLength = ColumnExists(connection, schema.TableName, "md_00_FileLength");
            if (hasFileLength) parts.Add("md_00_FileLength = @FileLength");

            var perf1Id = hasPerf1 ? await ResolveIdFromTitleAsync(connection, "tblMDPerformer", form.Performer, cancellationToken).ConfigureAwait(false) : 0L;
            var publisherId = hasPublisher ? await ResolveIdFromTitleAsync(connection, "tblMDPublisher", form.Publisher, cancellationToken).ConfigureAwait(false) : 0L;
            var author1Id = hasAuthor1 ? await ResolveIdFromTitleAsync(connection, "tblMDAuthor", form.Author1, cancellationToken).ConfigureAwait(false) : 0L;
            var primCatId = hasPrimCat ? await ResolveIdFromTitleAsync(connection, "tblMDSongCategory", form.SongCategory, cancellationToken).ConfigureAwait(false) : 0L;
            var styleId = hasStyle ? await ResolveIdFromTitleAsync(connection, "tblMDSongStyle", form.Style, cancellationToken).ConfigureAwait(false) : 0L;
            var languageId = hasLanguage ? await ResolveIdFromTitleAsync(connection, "tblMDLanguage", form.Language, cancellationToken).ConfigureAwait(false) : 0L;
            var genreId = hasGenre ? await ResolveIdFromTitleAsync(connection, "tblMDGenre", form.Genre, cancellationToken).ConfigureAwait(false) : 0L;
            var contributorId = hasContributor ? await ResolveIdFromTitleAsync(connection, "tblMDContributor", form.ScsFeaturing, cancellationToken).ConfigureAwait(false) : 0L;
            var editor1Id = hasEditor1 ? await ResolveUserIdFromNameAsync(form.ScsEditor, cancellationToken).ConfigureAwait(false) : 0L;
            var editor2Id = hasEditor2 ? await ResolveUserIdFromNameAsync(form.ScsEditor2, cancellationToken).ConfigureAwait(false) : 0L;
            var recorderUserId = hasRecorderUser ? await ResolveUserIdFromNameAsync(form.Digitalizer, cancellationToken).ConfigureAwait(false) : 0L;
            var recordModifyUserId = hasRecordModifyUser ? await ResolveUserIdFromNameAsync(form.Modifier, cancellationToken).ConfigureAwait(false) : 0L;
            var dataCreationUserId = hasDataCreationUser ? await ResolveUserIdFromNameAsync(form.RegisteredBy, cancellationToken).ConfigureAwait(false) : 0L;
            var dataModifyUserId = hasDataModifyUser ? await ResolveUserIdFromNameAsync(form.DataEntryModifier, cancellationToken).ConfigureAwait(false) : 0L;
            var archiveRecorderId = hasArchiveRecorder ? await ResolveUserIdFromNameAsync(form.ArchiveRegisteredBy, cancellationToken).ConfigureAwait(false) : 0L;
            var reviewerId = hasReviewer ? await ResolveUserIdFromNameAsync(form.LectoredBy, cancellationToken).ConfigureAwait(false) : 0L;
            long sourceId = 0;
            if (hasSource && long.TryParse(form.Source?.Trim() ?? "", out var sid)) sourceId = sid;
            long qualityId = 0;
            if (hasQuality && long.TryParse(form.Quality?.Trim() ?? "", out var qid)) qualityId = qid;
            var onAirFirstRadioId = hasOnAirFirstRadio ? await ResolveRadioTitleToIdAsync(form.FirstOnAirRadio, cancellationToken).ConfigureAwait(false) : 0;
            var onAirLastRadioId = hasOnAirLastRadio ? await ResolveRadioTitleToIdAsync(form.LastOnAirRadio, cancellationToken).ConfigureAwait(false) : 0;
            var onAirFurtherRadioId = hasOnAirFurtherRadio ? await ResolveRadioTitleToIdAsync(form.AdditionalOnAirRadios, cancellationToken).ConfigureAwait(false) : 0;
            var contactTypeId = hasContactType ? await ResolveIdFromTitleAsync(connection, "tblMDContactType", form.ConnectionType, cancellationToken).ConfigureAwait(false) : 0L;
            var originPlaceId = hasOriginPlace ? await ResolveIdFromTitleAsync(connection, "tblMDOriginPlace", form.Origins, cancellationToken).ConfigureAwait(false) : 0L;
            var originTimeId = hasOriginTime ? await ResolveIdFromTitleAsync(connection, "tblMDOriginTime", form.OriginsTime, cancellationToken).ConfigureAwait(false) : 0L;
            var rightsId = hasRights ? await ResolveIdFromTitleAsync(connection, "tblMDRights", form.Rights, cancellationToken).ConfigureAwait(false) : 0L;
            var permInternalId = hasPermissionInternal ? await ResolveIdFromTitleAsync(connection, "tblMDPermissionInternal", form.InternalRights, cancellationToken).ConfigureAwait(false) : 0L;
            var permExternalId = hasPermissionExternal ? await ResolveIdFromTitleAsync(connection, "tblMDPermissionExternal", form.ExternalRights, cancellationToken).ConfigureAwait(false) : 0L;

            var setClause = string.Join(", ", parts);
            var sql = $"UPDATE [{schema.TableName}] SET {setClause} WHERE [{schema.KeyCol}] = @id";
            await using var cmd = new SqlCommand(sql, connection);
            cmd.Parameters.AddWithValue("@id", songId);
            cmd.Parameters.AddWithValue("@Title", (object?)form.Title ?? DBNull.Value);
            cmd.Parameters.AddWithValue("@ShortInfo", (object?)form.ShortInfo ?? DBNull.Value);
            cmd.Parameters.AddWithValue("@Year", (object?)form.Year ?? DBNull.Value);
            cmd.Parameters.AddWithValue("@Version", (object?)form.Version ?? DBNull.Value);
            if (hasFilterCommand) cmd.Parameters.AddWithValue("@FilterCommand", (object?)form.FilterCommand?.Trim() ?? " ");
            if (hasRadioId) cmd.Parameters.AddWithValue("@RadioID", form.RadioId);
            if (hasPerf1) cmd.Parameters.AddWithValue("@Perf1ID", perf1Id);
            if (hasPublisher) cmd.Parameters.AddWithValue("@PublisherID", publisherId);
            if (hasAuthor1) cmd.Parameters.AddWithValue("@Author1ID", author1Id);
            if (hasPrimCat) cmd.Parameters.AddWithValue("@PrimCatID", primCatId);
            if (hasStyle) cmd.Parameters.AddWithValue("@StyleID", styleId);
            if (hasLanguage) cmd.Parameters.AddWithValue("@LanguageID", languageId);
            if (hasOrigin) cmd.Parameters.AddWithValue("@MOrigin", MapOriginToDb(form.Origin));
            if (hasAges) cmd.Parameters.AddWithValue("@Ages", MapAgesToDb(form.Ages));
            if (hasMttv) cmd.Parameters.AddWithValue("@Mttv", MapMttvToDb(form.Mttv));
            if (hasGenre) cmd.Parameters.AddWithValue("@GenreID", genreId);
            if (hasContentText) cmd.Parameters.AddWithValue("@ContentText", (object?)form.ContentText?.Trim() ?? DBNull.Value);
            if (hasContentDescription) cmd.Parameters.AddWithValue("@ContentDescription", (object?)form.ContentDescription?.Trim() ?? DBNull.Value);
            if (hasContentKeywords) cmd.Parameters.AddWithValue("@ContentKeywords", (object?)form.ContentKeywords?.Trim() ?? DBNull.Value);
            if (hasContributor) cmd.Parameters.AddWithValue("@ContributorID", contributorId > 0 ? contributorId : 0);
            if (hasContributorRole) cmd.Parameters.AddWithValue("@ContributorRole", (object?)form.ScsFeaturingRole?.Trim() ?? DBNull.Value);
            if (hasContributorData) cmd.Parameters.AddWithValue("@ContributorData", (object?)form.ScsFeaturingBiographicalData?.Trim() ?? DBNull.Value);
            if (hasCast) cmd.Parameters.AddWithValue("@Cast", (object?)form.ScsCast?.Trim() ?? DBNull.Value);
            if (hasEditor1) cmd.Parameters.AddWithValue("@Editor1ID", editor1Id);
            if (hasEditor2) cmd.Parameters.AddWithValue("@Editor2ID", editor2Id);
            if (hasRecordDate) cmd.Parameters.AddWithValue("@RecordDate", ParseDisplayDateToUnix(form.RecordingTime));
            if (hasRecordComputer) cmd.Parameters.AddWithValue("@RecordComputer", (object?)form.PlaceOfRecording?.Trim() ?? DBNull.Value);
            if (hasRecordMode) cmd.Parameters.AddWithValue("@RecordMode", (object?)form.ModeOfRecording?.Trim() ?? DBNull.Value);
            if (hasRecorderUser) cmd.Parameters.AddWithValue("@RecorderUserID", recorderUserId);
            if (hasRecordModifyDate) cmd.Parameters.AddWithValue("@RecordModifyDate", ParseDisplayDateToUnix(form.ModTime));
            if (hasRecordModifyComputer) cmd.Parameters.AddWithValue("@RecordModifyComputer", (object?)form.ModPlace?.Trim() ?? DBNull.Value);
            if (hasRecordModifyMode) cmd.Parameters.AddWithValue("@RecordModifyMode", (object?)form.ModMode?.Trim() ?? DBNull.Value);
            if (hasRecordModifyUser) cmd.Parameters.AddWithValue("@RecordModifyUserID", recordModifyUserId);
            if (hasDataCreationDate) cmd.Parameters.AddWithValue("@DataCreationDate", ParseDisplayDateToUnix(form.DataEntryTime));
            if (hasDataCreationComputer) cmd.Parameters.AddWithValue("@DataCreationComputer", (object?)form.PlaceOfDataEntry?.Trim() ?? DBNull.Value);
            if (hasDataCreationMode) cmd.Parameters.AddWithValue("@DataCreationMode", (object?)form.ModeOfDataEntry?.Trim() ?? DBNull.Value);
            if (hasDataCreationUser) cmd.Parameters.AddWithValue("@DataCreationUserID", dataCreationUserId);
            if (hasDataModifyDate) cmd.Parameters.AddWithValue("@DataModifyDate", ParseDisplayDateToUnix(form.DataEntryModTime));
            if (hasDataModifyComputer) cmd.Parameters.AddWithValue("@DataModifyComputer", (object?)form.DataEntryModPlace?.Trim() ?? DBNull.Value);
            if (hasDataModifyMode) cmd.Parameters.AddWithValue("@DataModifyMode", (object?)form.DataEntryModMode?.Trim() ?? DBNull.Value);
            if (hasDataModifyUser) cmd.Parameters.AddWithValue("@DataModifyUserID", dataModifyUserId);
            if (hasSource) cmd.Parameters.AddWithValue("@SourceID", sourceId);
            if (hasMfnId) cmd.Parameters.AddWithValue("@MfnId", (object?)form.MfnIdentifier?.Trim() ?? DBNull.Value);
            if (hasQuality) cmd.Parameters.AddWithValue("@QualityID", qualityId);
            if (hasArchiveRecorder) cmd.Parameters.AddWithValue("@ArchiveRecorderID", archiveRecorderId);
            if (hasReviewer) cmd.Parameters.AddWithValue("@ReviewerID", reviewerId);
            if (hasValidityDate) cmd.Parameters.AddWithValue("@ValidityDate", ParseDisplayDateToUnix(form.ValidityDate));
            if (hasCopyrightExpirationDate) cmd.Parameters.AddWithValue("@CopyrightExpirationDate", ParseDisplayDateToUnix(form.CopyrightsValidThrough));
            if (hasOnAirFirstDate) cmd.Parameters.AddWithValue("@OnAirFirstDate", ParseDisplayDateToUnix(form.FirstOnAirDate));
            if (hasOnAirFirstTime) cmd.Parameters.AddWithValue("@OnAirFirstTime", (object?)ParseOnAirTimeToDb(form.FirstOnAirTime) ?? " ");
            if (hasOnAirFirstRadio) cmd.Parameters.AddWithValue("@OnAirFirstRadioID", onAirFirstRadioId);
            if (hasOnAirLastDate) cmd.Parameters.AddWithValue("@OnAirLastDate", ParseDisplayDateToUnix(form.LastOnAirDate));
            if (hasOnAirLastTime) cmd.Parameters.AddWithValue("@OnAirLastTime", (object?)ParseOnAirTimeToDb(form.LastOnAirTime) ?? " ");
            if (hasOnAirLastRadio) cmd.Parameters.AddWithValue("@OnAirLastRadioID", onAirLastRadioId);
            if (hasOnAirFurtherDate) cmd.Parameters.AddWithValue("@OnAirFurtherDate", ParseDisplayDateToUnix(form.AdditionalOnAirDates));
            if (hasOnAirFurtherTime) cmd.Parameters.AddWithValue("@OnAirFurtherTime", (object?)ParseOnAirTimeToDb(form.AdditionalOnAirTimes) ?? " ");
            if (hasOnAirFurtherRadio) cmd.Parameters.AddWithValue("@OnAirFurtherRadioID", onAirFurtherRadioId);
            if (hasContactType) cmd.Parameters.AddWithValue("@ContactTypeID", contactTypeId);
            if (hasOriginPlace) cmd.Parameters.AddWithValue("@OriginPlaceID", originPlaceId);
            if (hasOriginTime) cmd.Parameters.AddWithValue("@OriginTimeID", originTimeId);
            if (hasRights) cmd.Parameters.AddWithValue("@RightsID", rightsId);
            if (hasPermissionInternal) cmd.Parameters.AddWithValue("@PermissionInternalID", permInternalId);
            if (hasPermissionExternal) cmd.Parameters.AddWithValue("@PermissionExternalID", permExternalId);
            if (hasJobNumber) cmd.Parameters.AddWithValue("@JobNumber", (object?)form.ProvysId?.Trim() ?? DBNull.Value);
            if (hasAdditionalInfo) cmd.Parameters.AddWithValue("@AdditionalInfo", (object?)form.ProvysAdditionalInfo?.Trim() ?? DBNull.Value);
            if (hasIntro) cmd.Parameters.AddWithValue("@Intro1", form.Intro1Ms > 0 ? form.Intro1Ms : 0);
            if (hasStartCue) cmd.Parameters.AddWithValue("@StartCue", form.StartCueMs > 0 ? form.StartCueMs : 0);
            if (hasEndCue) cmd.Parameters.AddWithValue("@EndCue", form.EndCueMs > 0 ? form.EndCueMs : 0);
            if (hasNextCue) cmd.Parameters.AddWithValue("@NextCue", form.NextCueMs > 0 ? form.NextCueMs : 0);
            if (hasFadeCue) cmd.Parameters.AddWithValue("@FadeCue", form.FadeCueMs > 0 ? form.FadeCueMs : 0);
            if (hasLoopStart) cmd.Parameters.AddWithValue("@LoopStart", form.LoopStartMs > 0 ? form.LoopStartMs : 0);
            if (hasLoopEnd) cmd.Parameters.AddWithValue("@LoopEnd", form.LoopEndMs > 0 ? form.LoopEndMs : 0);
            if (hasVolume) cmd.Parameters.AddWithValue("@Volume", form.Volume >= 0 ? form.Volume : 0);
            if (hasBpm) cmd.Parameters.AddWithValue("@Bpm", form.Bpm >= 0 ? form.Bpm : 0);
            if (hasMsLength) cmd.Parameters.AddWithValue("@MSLength", form.MsLength > 0 ? form.MsLength : 0);
            if (hasFileLength) cmd.Parameters.AddWithValue("@FileLength", form.MsLength > 0 ? form.MsLength : 0);
            await cmd.ExecuteNonQueryAsync(cancellationToken).ConfigureAwait(false);
            return (true, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService UpdateSongDetail: {ex.Message}");
            return (false, ex.Message);
        }
    }

    /// <summary>Resolve performer name to ID. Returns 0 if not found. Used for picture storage.</summary>
    public static async Task<long> GetPerformerIdFromTitleAsync(string? performerTitle, CancellationToken cancellationToken = default)
    {
        if (string.IsNullOrWhiteSpace(performerTitle)) return 0;
        try
        {
            await using var conn = new SqlConnection(ConnectionString);
            await conn.OpenAsync(cancellationToken).ConfigureAwait(false);
            return await ResolveIdFromTitleAsync(conn, "tblMDPerformer", performerTitle, cancellationToken).ConfigureAwait(false);
        }
        catch { return 0; }
    }

    /// <summary>Resolve user name (uName) to ID from strUsers (d42Structure). Returns 0 if not found. If input parses as int, returns that as ID.</summary>
    private static async Task<long> ResolveUserIdFromNameAsync(string? name, CancellationToken ct)
    {
        if (string.IsNullOrWhiteSpace(name)) return 0;
        var s = name.Trim();
        if (long.TryParse(s, out var id) && id > 0) return id;
        try
        {
            await using var conn = new SqlConnection(StructureConnectionString);
            await conn.OpenAsync(ct).ConfigureAwait(false);
            await using var cmd = new SqlCommand("SELECT ID FROM strUsers WHERE uName = @n", conn);
            cmd.Parameters.AddWithValue("@n", s);
            var o = await cmd.ExecuteScalarAsync(ct).ConfigureAwait(false);
            return o != null && o != DBNull.Value ? Convert.ToInt64(o) : 0L;
        }
        catch { return 0; }
    }

    /// <summary>Resolve user IDs to display names from strUsers (d42Structure). Returns (name1, name2) or ID as string if not found.</summary>
    private static async Task<(string Name1, string Name2)> GetUserNamesFromIdsAsync(long id1, long id2, CancellationToken ct)
    {
        var n1 = "";
        var n2 = "";
        if (id1 <= 0 && id2 <= 0) return (n1, n2);
        try
        {
            await using var conn = new SqlConnection(StructureConnectionString);
            await conn.OpenAsync(ct).ConfigureAwait(false);
            if (id1 > 0)
            {
                await using var cmd1 = new SqlCommand("SELECT uName FROM strUsers WHERE ID = @id", conn);
                cmd1.Parameters.AddWithValue("@id", id1);
                var o1 = await cmd1.ExecuteScalarAsync(ct).ConfigureAwait(false);
                n1 = o1 != null && o1 != DBNull.Value ? o1.ToString() ?? "" : id1.ToString();
            }
            if (id2 > 0)
            {
                await using var cmd2 = new SqlCommand("SELECT uName FROM strUsers WHERE ID = @id", conn);
                cmd2.Parameters.AddWithValue("@id", id2);
                var o2 = await cmd2.ExecuteScalarAsync(ct).ConfigureAwait(false);
                n2 = o2 != null && o2 != DBNull.Value ? o2.ToString() ?? "" : id2.ToString();
            }
        }
        catch
        {
            if (id1 > 0) n1 = id1.ToString();
            if (id2 > 0) n2 = id2.ToString();
        }
        return (n1, n2);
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
                var hasFileLengthCol = await ColumnExistsAsync(connForSchema, tableName, "md_00_FileLength", cancellationToken).ConfigureAwait(false);
                schema = new SongDetailSchemaInfo(tableName, keyCol, false, hasVersionCol, hasShortInfoCol, false, hasYearCol, false, false, false, false, false, false, false, false, false, false, hasFileLengthCol);
                lock (SchemaLock) { _songDetailSchema ??= schema; }
            }
            // dataID is not identity; we must supply it. Include all required cols per Core AddNewSound_Song.
            var nowUnix = DateTimeOffset.UtcNow.ToUnixTimeSeconds();
            await using var connection = new SqlConnection(ConnectionString);
            await connection.OpenAsync(cancellationToken).ConfigureAwait(false);
            // Get next ID first
            await using var cmdNext = new SqlCommand($"SELECT ISNULL(MAX([{schema.KeyCol}]), 0) + 1 FROM [{schema.TableName}]", connection);
            var nextIdObj = await cmdNext.ExecuteScalarAsync(cancellationToken).ConfigureAwait(false);
            var nextId = nextIdObj != null && nextIdObj != DBNull.Value ? Convert.ToInt64(nextIdObj) : 1L;
            // Check which columns exist before resolving
            var includeFileLength = schema.HasFileLengthCol || await ColumnExistsAsync(connection, schema.TableName, "md_00_FileLength", cancellationToken).ConfigureAwait(false);
            var includeRadioId = await ColumnExistsAsync(connection, schema.TableName, "md_00_RadioID", cancellationToken).ConfigureAwait(false);
            var includeGenre = await ColumnExistsAsync(connection, schema.TableName, "md_01_Genre", cancellationToken).ConfigureAwait(false);
            // Resolve form titles to IDs
            var perf1Id = await ResolveIdFromTitleAsync(connection, "tblMDPerformer", form.Performer, cancellationToken).ConfigureAwait(false);
            var pubId = await ResolveIdFromTitleAsync(connection, "tblMDPublisher", form.Publisher, cancellationToken).ConfigureAwait(false);
            var auth1Id = await ResolveIdFromTitleAsync(connection, "tblMDAuthor", form.Author1, cancellationToken).ConfigureAwait(false);
            var auth2Id = await ResolveIdFromTitleAsync(connection, "tblMDAuthor", form.Author2, cancellationToken).ConfigureAwait(false);
            var auth3Id = await ResolveIdFromTitleAsync(connection, "tblMDAuthor", form.Author3, cancellationToken).ConfigureAwait(false);
            var primCatId = await ResolveIdFromTitleAsync(connection, "tblMDSongCategory", form.SongCategory, cancellationToken).ConfigureAwait(false);
            var langId = await ResolveIdFromTitleAsync(connection, "tblMDLanguage", form.Language, cancellationToken).ConfigureAwait(false);
            var genreId = includeGenre ? await ResolveIdFromTitleAsync(connection, "tblMDGenre", form.Genre, cancellationToken).ConfigureAwait(false) : 0L;
            var mOrigin = form.Origin?.Trim() switch { "Foreign" => 2, "Domestic" => 1, _ => 0 };
            // Re-check remaining optional columns
            var includeNmGroup = await ColumnExistsAsync(connection, schema.TableName, "md_00_nmGroup", cancellationToken).ConfigureAwait(false);
            var includeNmStatus = await ColumnExistsAsync(connection, schema.TableName, "md_00_nmStatus", cancellationToken).ConfigureAwait(false);
            var includeIsTaken = await ColumnExistsAsync(connection, schema.TableName, "md_00_IsTaken", cancellationToken).ConfigureAwait(false);
            var includeHasBeenModified = await ColumnExistsAsync(connection, schema.TableName, "md_00_HasBeenModified", cancellationToken).ConfigureAwait(false);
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
            if (includeFileLength) { cols.Add("md_00_FileLength"); vals.Add("@FileLength"); }
            if (includeRadioId) { cols.Add("md_00_RadioID"); vals.Add("@RadioID"); }
            if (includeNmGroup) { cols.Add("md_00_nmGroup"); vals.Add("@NmGroup"); }
            if (includeNmStatus) { cols.Add("md_00_nmStatus"); vals.Add("@NmStatus"); }
            if (includeIsTaken) { cols.Add("md_00_IsTaken"); vals.Add("@IsTaken"); }
            if (includeHasBeenModified) { cols.Add("md_00_HasBeenModified"); vals.Add("@HasBeenModified"); }
            if (includeGenre) { cols.Add("md_01_Genre"); vals.Add("@Genre"); }
            var includeFilterCommand = ColumnExists(connection, schema.TableName, "md_07_FilterCommand");
            if (includeFilterCommand) { cols.Add("md_07_FilterCommand"); vals.Add("@FilterCommand"); }
            var colList = string.Join(", ", cols);
            var valList = string.Join(", ", vals);
            var insertSql = $"INSERT INTO [{schema.TableName}] ({colList}) VALUES ({valList})";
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
            if (includeFileLength) cmd.Parameters.AddWithValue("@FileLength", form.MsLength);
            if (includeRadioId) cmd.Parameters.AddWithValue("@RadioID", form.RadioId);
            if (includeNmGroup) cmd.Parameters.AddWithValue("@NmGroup", 0); // NewMediaGroup: 0 = default
            if (includeNmStatus) cmd.Parameters.AddWithValue("@NmStatus", 0); // NewMediaStatus: 0 = default
            if (includeIsTaken) cmd.Parameters.AddWithValue("@IsTaken", 0); // IsTaken: 0 = not taken
            if (includeHasBeenModified) cmd.Parameters.AddWithValue("@HasBeenModified", 0); // HasBeenModified: 0 = not modified
            if (includeGenre) cmd.Parameters.AddWithValue("@Genre", genreId > 0 ? genreId : 0); // Genre: 0 = unspecified if empty
            if (includeFilterCommand) cmd.Parameters.AddWithValue("@FilterCommand", (object?)(form.FilterCommand?.Trim() ?? " ") ?? DBNull.Value);
            await cmd.ExecuteNonQueryAsync(cancellationToken).ConfigureAwait(false);
            return (nextId, nextId > 0 ? null : "Insert did not return id.");
        }
        catch (Exception ex)
        {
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
                schema = new SongDetailSchemaInfo(tableName, keyCol, false, false, false, false, false, false, false, false, false, false, false, false, false, false, false, false, false);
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

    /// <summary>Core: update jingle/CLX (dt42Jingle/t42Jingle) – title only. For Jingle, also updates md_07_Intro1 when column exists. For CLX, also updates beginningTitle1, underlayTitle, breakTitle, endingTitle1 when columns exist.</summary>
    public static async Task<(bool Success, string? ErrorMessage)> UpdateJingleOrCLXDetailAsync(long id, string title, bool isJingle = true, long jingleIntroMs = 0, string opener = "", string bedLoop = "", string vish = "", string closer = "", CancellationToken cancellationToken = default)
    {
        try
        {
            if (isJingle)
            {
                await using var conn = new SqlConnection(ConnectionString);
                await conn.OpenAsync(cancellationToken).ConfigureAwait(false);
                string? tableName = await TableExistsAsync(conn, "dt42Jingle", cancellationToken).ConfigureAwait(false) ? "dt42Jingle" : (await TableExistsAsync(conn, "t42Jingle", cancellationToken).ConfigureAwait(false) ? "t42Jingle" : null);
                if (tableName == null) return (false, "Jingle table not found.");
                var keyCol = await ColumnExistsAsync(conn, tableName, "dataID", cancellationToken).ConfigureAwait(false) ? "dataID" : "ID";
                var titleCol = await ColumnExistsAsync(conn, tableName, "md_00_Title", cancellationToken).ConfigureAwait(false) ? "md_00_Title" : "Title";
                var hasIntro = ColumnExists(conn, tableName, "md_07_Intro1");
                var sets = new List<string> { $"[{titleCol}] = @Title" };
                if (hasIntro) sets.Add("[md_07_Intro1] = @Intro1");
                var sql = $"UPDATE [{tableName}] SET {string.Join(", ", sets)} WHERE [{keyCol}] = @id";
                await using var cmd = new SqlCommand(sql, conn);
                cmd.Parameters.AddWithValue("@id", id);
                cmd.Parameters.AddWithValue("@Title", (object?)title ?? DBNull.Value);
                if (hasIntro) cmd.Parameters.AddWithValue("@Intro1", jingleIntroMs);
                await cmd.ExecuteNonQueryAsync(cancellationToken).ConfigureAwait(false);
            }
            else
            {
                await using var conn = new SqlConnection(StructureConnectionString);
                await conn.OpenAsync(cancellationToken).ConfigureAwait(false);
                if (!await TableExistsAsync(conn, "strCLXComp", cancellationToken).ConfigureAwait(false))
                    return (false, "CLX table strCLXComp not found.");
                var hasBeg1 = ColumnExists(conn, "strCLXComp", "beginningTitle1");
                var hasUnderlay = ColumnExists(conn, "strCLXComp", "underlayTitle");
                var hasBreak = ColumnExists(conn, "strCLXComp", "breakTitle");
                var hasEnd1 = ColumnExists(conn, "strCLXComp", "endingTitle1");
                var sets = new List<string> { "[title] = @Title" };
                if (hasBeg1) sets.Add("[beginningTitle1] = @Opener");
                if (hasUnderlay) sets.Add("[underlayTitle] = @BedLoop");
                if (hasBreak) sets.Add("[breakTitle] = @Vish");
                if (hasEnd1) sets.Add("[endingTitle1] = @Closer");
                var sql = $"UPDATE [strCLXComp] SET {string.Join(", ", sets)} WHERE [ID] = @id";
                await using var cmd = new SqlCommand(sql, conn);
                cmd.Parameters.AddWithValue("@id", id);
                cmd.Parameters.AddWithValue("@Title", (object?)title ?? DBNull.Value);
                if (hasBeg1) cmd.Parameters.AddWithValue("@Opener", (object?)opener ?? DBNull.Value);
                if (hasUnderlay) cmd.Parameters.AddWithValue("@BedLoop", (object?)bedLoop ?? DBNull.Value);
                if (hasBreak) cmd.Parameters.AddWithValue("@Vish", (object?)vish ?? DBNull.Value);
                if (hasEnd1) cmd.Parameters.AddWithValue("@Closer", (object?)closer ?? DBNull.Value);
                await cmd.ExecuteNonQueryAsync(cancellationToken).ConfigureAwait(false);
            }
            return (true, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService UpdateJingleOrCLX: {ex.Message}");
            return (false, ex.Message);
        }
    }

    /// <summary>Core: delete jingle (dt42Jingle) or CLX (strCLXComp) by id.</summary>
    public static async Task<(bool Success, string? ErrorMessage)> DeleteJingleOrCLXAsync(long id, bool isJingle = true, CancellationToken cancellationToken = default)
    {
        try
        {
            if (isJingle)
            {
                await using var conn = new SqlConnection(ConnectionString);
                await conn.OpenAsync(cancellationToken).ConfigureAwait(false);
                string? tableName = await TableExistsAsync(conn, "dt42Jingle", cancellationToken).ConfigureAwait(false) ? "dt42Jingle" : (await TableExistsAsync(conn, "t42Jingle", cancellationToken).ConfigureAwait(false) ? "t42Jingle" : null);
                if (tableName == null) return (false, "Jingle table not found.");
                var keyCol = await ColumnExistsAsync(conn, tableName, "dataID", cancellationToken).ConfigureAwait(false) ? "dataID" : "ID";
                var sql = $"DELETE FROM [{tableName}] WHERE [{keyCol}] = @id";
                await using var cmd = new SqlCommand(sql, conn);
                cmd.Parameters.AddWithValue("@id", id);
                await cmd.ExecuteNonQueryAsync(cancellationToken).ConfigureAwait(false);
            }
            else
            {
                await using var conn = new SqlConnection(StructureConnectionString);
                await conn.OpenAsync(cancellationToken).ConfigureAwait(false);
                if (!await TableExistsAsync(conn, "strCLXComp", cancellationToken).ConfigureAwait(false))
                    return (false, "CLX table strCLXComp not found.");
                var hasCompCode = ColumnExists(conn, "strCLXComp", "compCode");
                if (hasCompCode)
                {
                    var sql = "UPDATE [strCLXComp] SET compCode = ISNULL(compCode,'') + '|DEL|' WHERE ID = @id";
                    await using var cmd = new SqlCommand(sql, conn);
                    cmd.Parameters.AddWithValue("@id", id);
                    await cmd.ExecuteNonQueryAsync(cancellationToken).ConfigureAwait(false);
                }
                else
                {
                    var sql = "DELETE FROM [strCLXComp] WHERE ID = @id";
                    await using var cmd = new SqlCommand(sql, conn);
                    cmd.Parameters.AddWithValue("@id", id);
                    await cmd.ExecuteNonQueryAsync(cancellationToken).ConfigureAwait(false);
                }
            }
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
            string? tableName = await TableExistsAsync(conn, "dt42Voice", cancellationToken).ConfigureAwait(false) ? "dt42Voice" : (await TableExistsAsync(conn, "t42Voice", cancellationToken).ConfigureAwait(false) ? "t42Voice" : null);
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

    #region Trash (Archive) management

    /// <summary>DTO for trash row in Metadata Editor Trash tab.</summary>
    public sealed record TrashRowDto(long Id, string IdSong, string Length, string Deleted, string DeletionPlace, string ModeOfDelete, string User, string SoundFlag);

    /// <summary>Load trash rows from archive tables. soundFlag: "D"=Song, "S"=Jingle, "V"=Voice. Returns (list, null) on success.</summary>
    public static async Task<(IReadOnlyList<TrashRowDto> Rows, string? ErrorMessage)> LoadTrashRowsAsync(string soundFlag,
        string? radioFilter = null, bool onlyOwnRadio = false, CancellationToken cancellationToken = default)
    {
        var list = new List<TrashRowDto>();
        try
        {
            await using var conn = new SqlConnection(ConnectionString);
            await conn.OpenAsync(cancellationToken);
            string? archTable = null;
            string keyCol = "dataID";
            if (soundFlag == "D")
            {
                if (await TableExistsAsync(conn, "t42SongArchive", cancellationToken)) archTable = "t42SongArchive";
                else if (await TableExistsAsync(conn, "dt42SongArchive", cancellationToken)) archTable = "dt42SongArchive";
            }
            else if (soundFlag == "S")
            {
                if (await TableExistsAsync(conn, "dt42JingleArchive", cancellationToken)) { archTable = "dt42JingleArchive"; keyCol = "IDarch"; }
                else if (await TableExistsAsync(conn, "t42JingleArchive", cancellationToken)) { archTable = "t42JingleArchive"; keyCol = "IDarch"; }
            }
            else if (soundFlag == "V")
            {
                if (await TableExistsAsync(conn, "dt42VoiceArchive", cancellationToken)) { archTable = "dt42VoiceArchive"; keyCol = "IDarch"; }
                else if (await TableExistsAsync(conn, "t42VoiceArchive", cancellationToken)) { archTable = "t42VoiceArchive"; keyCol = "IDarch"; }
            }
            if (archTable == null) return (list, null);
            var hasValid = ColumnExists(conn, archTable, "valid");
            var hasRadioId = ColumnExists(conn, archTable, "md_00_RadioID");
            var where = hasValid ? " WHERE valid = 1" : "";
            if (hasRadioId && onlyOwnRadio && radioFilter != "All stations" && !string.IsNullOrEmpty(radioFilter))
            {
                var radioId = ResolveRadioIdFromName(radioFilter);
                if (radioId > 0) where += (string.IsNullOrEmpty(where) ? " WHERE " : " AND ") + $" (md_00_RadioID = 0 OR md_00_RadioID = {radioId})";
            }
            var sql = $"SELECT {keyCol}, md_00_MSLength, md_03_RecordModifyDate, md_03_RecordModifyComputer, md_03_RecordModifyMode, md_03_RecordModifyUser " +
                      $"FROM [{archTable}]{where} ORDER BY {keyCol} DESC";
            await using var cmd = new SqlCommand(sql, conn);
            await using var r = await cmd.ExecuteReaderAsync(cancellationToken);
            var idOrd = r.GetOrdinal(keyCol);
            var msOrd = TryGetOrdinal(r, "md_00_MSLength");
            var delOrd = TryGetOrdinal(r, "md_03_RecordModifyDate");
            var placeOrd = TryGetOrdinal(r, "md_03_RecordModifyComputer");
            var modeOrd = TryGetOrdinal(r, "md_03_RecordModifyMode");
            var userOrd = TryGetOrdinal(r, "md_03_RecordModifyUser");
            while (await r.ReadAsync(cancellationToken))
            {
                var id = GetInt64(r, idOrd);
                var len = msOrd >= 0 ? (GetInt64(r, msOrd) > 0 ? FormatMs(GetInt64(r, msOrd)) : "--:--") : "--:--";
                var del = delOrd >= 0 ? FormatRecordModifyDate(r, delOrd) : "";
                var place = placeOrd >= 0 ? GetString(r, placeOrd) : "";
                var mode = modeOrd >= 0 ? GetString(r, modeOrd) : "";
                var user = userOrd >= 0 ? GetString(r, userOrd) : "";
                list.Add(new TrashRowDto(id, id.ToString(), len, del, place, mode, user, soundFlag));
            }
            return (list, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService LoadTrashRows: {ex.Message}");
            return (list, ex.Message);
        }
    }

    private static long ResolveRadioIdFromName(string? name)
    {
        if (string.IsNullOrWhiteSpace(name) || name == "All stations") return 0;
        return name.ToLowerInvariant() switch { "demo 2" => 1, "demo radio" => 2, _ => 0 };
    }

    /// <summary>Permanent delete from archive (remove from trash). soundFlag: D/S/V.</summary>
    public static async Task<(bool Success, string? ErrorMessage)> PermanentDeleteFromTrashAsync(long id, string soundFlag, CancellationToken cancellationToken = default)
    {
        try
        {
            await using var conn = new SqlConnection(ConnectionString);
            await conn.OpenAsync(cancellationToken);
            var (archTable, keyCol) = await ResolveArchiveTableAsync(conn, soundFlag, cancellationToken);
            if (archTable == null) return (false, "Archive table not found.");
            var sql = $"DELETE FROM [{archTable}] WHERE [{keyCol}] = @id";
            await using var cmd = new SqlCommand(sql, conn);
            cmd.Parameters.AddWithValue("@id", id);
            await cmd.ExecuteNonQueryAsync(cancellationToken);
            return (true, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService PermanentDeleteFromTrash: {ex.Message}");
            return (false, ex.Message);
        }
    }

    /// <summary>Restore item from archive back to main table. soundFlag: D/S/V. Uses INSERT SELECT with common columns.</summary>
    public static async Task<(bool Success, string? ErrorMessage)> RestoreFromTrashAsync(long id, string soundFlag, CancellationToken cancellationToken = default)
    {
        try
        {
            await using var conn = new SqlConnection(ConnectionString);
            await conn.OpenAsync(cancellationToken);
            var (archTable, keyCol) = await ResolveArchiveTableAsync(conn, soundFlag, cancellationToken);
            if (archTable == null) return (false, "Archive table not found.");
            string? mainTable = soundFlag switch { "D" => await ResolveSongTableAsync(conn, cancellationToken), "S" => await ResolveJingleTableAsync(conn, cancellationToken), "V" => await ResolveVoiceTableAsync(conn, cancellationToken), _ => null };
            if (mainTable == null) return (false, "Main table not found.");
            var commonCols = await GetCommonColumnsAsync(conn, mainTable, archTable, keyCol, soundFlag, cancellationToken);
            if (commonCols.Count == 0) return (false, "No common columns between main and archive.");
            var colList = string.Join(", ", commonCols.Select(c => $"[{c}]"));
            var sql = $"INSERT INTO [{mainTable}] ({colList}) SELECT {colList} FROM [{archTable}] WHERE [{keyCol}] = @id";
            await using var cmd = new SqlCommand(sql, conn);
            cmd.Parameters.AddWithValue("@id", id);
            await cmd.ExecuteNonQueryAsync(cancellationToken);
            await using var delCmd = new SqlCommand($"DELETE FROM [{archTable}] WHERE [{keyCol}] = @id", conn);
            delCmd.Parameters.AddWithValue("@id", id);
            await delCmd.ExecuteNonQueryAsync(cancellationToken);
            return (true, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService RestoreFromTrash: {ex.Message}");
            return (false, ex.Message);
        }
    }

    /// <summary>Send expired items (DayOfDeletion &lt; today) from main to archive. soundFlag: D/S/V.</summary>
    public static async Task<(int Count, string? ErrorMessage)> SendExpiredToTrashAsync(string soundFlag, CancellationToken cancellationToken = default)
    {
        try
        {
            var todayStart = new DateTimeOffset(DateTime.UtcNow.Date, TimeSpan.Zero).ToUnixTimeSeconds();
            await using var conn = new SqlConnection(ConnectionString);
            await conn.OpenAsync(cancellationToken);
            string? mainTable = soundFlag switch { "D" => await ResolveSongTableAsync(conn, cancellationToken), "S" => await ResolveJingleTableAsync(conn, cancellationToken), "V" => await ResolveVoiceTableAsync(conn, cancellationToken), _ => null };
            if (mainTable == null) return (0, "Main table not found.");
            var (archTable, archKeyCol) = await ResolveArchiveTableAsync(conn, soundFlag, cancellationToken);
            if (archTable == null) return (0, "Archive table not found.");
            var mainKeyCol = soundFlag == "D" && ColumnExists(conn, mainTable, "dataID") ? "dataID" : "ID";
            if (!await ColumnExistsAsync(conn, mainTable, "md_00_DayOfDeletion", cancellationToken))
                return (0, "DayOfDeletion column not found.");
            var selSql = $"SELECT [{mainKeyCol}] FROM [{mainTable}] WHERE md_00_DayOfDeletion > 0 AND md_00_DayOfDeletion < @today";
            await using var selCmd = new SqlCommand(selSql, conn);
            selCmd.Parameters.AddWithValue("@today", todayStart);
            var ids = new List<long>();
            await using (var r = await selCmd.ExecuteReaderAsync(cancellationToken))
            {
                var ord = r.GetOrdinal(mainKeyCol);
                while (await r.ReadAsync(cancellationToken)) ids.Add(GetInt64(r, ord));
            }
            var (archCols, mainSelCols) = await GetSendToTrashColumnMappingAsync(conn, mainTable, archTable, mainKeyCol, soundFlag, cancellationToken);
            if (archCols.Count == 0) return (0, "No common columns between main and archive.");
            var archColList = string.Join(", ", archCols.Select(c => $"[{c}]"));
            var mainColList = string.Join(", ", mainSelCols.Select(c => $"[{c}]"));
            int count = 0;
            foreach (var id in ids)
            {
                var insSql = $"INSERT INTO [{archTable}] ({archColList}) SELECT {mainColList} FROM [{mainTable}] WHERE [{mainKeyCol}] = @id";
                await using var insCmd = new SqlCommand(insSql, conn);
                insCmd.Parameters.AddWithValue("@id", id);
                await insCmd.ExecuteNonQueryAsync(cancellationToken);
                await using var delCmd = new SqlCommand($"DELETE FROM [{mainTable}] WHERE [{mainKeyCol}] = @id", conn);
                delCmd.Parameters.AddWithValue("@id", id);
                await delCmd.ExecuteNonQueryAsync(cancellationToken);
                count++;
            }
            return (count, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"D42DataService SendExpiredToTrash: {ex.Message}");
            return (0, ex.Message);
        }
    }

    private static async Task<List<string>> GetCommonColumnsAsync(SqlConnection conn, string mainTable, string archTable, string keyCol, string soundFlag, CancellationToken ct)
    {
        var mainCols = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var archCols = new List<string>();
        const string sql = "SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE LOWER(TABLE_NAME) = LOWER(@t) ORDER BY ORDINAL_POSITION";
        await using (var cmd = new SqlCommand(sql, conn))
        {
            cmd.Parameters.AddWithValue("@t", mainTable);
            await using var r = await cmd.ExecuteReaderAsync(ct);
            while (await r.ReadAsync(ct)) mainCols.Add(r.GetString(0));
        }
        await using (var cmd2 = new SqlCommand(sql, conn))
        {
            cmd2.Parameters.AddWithValue("@t", archTable);
            await using var r2 = await cmd2.ExecuteReaderAsync(ct);
            while (await r2.ReadAsync(ct)) archCols.Add(r2.GetString(0));
        }
        var result = new List<string>();
        foreach (var c in archCols)
        {
            if (!mainCols.Contains(c)) continue;
            if (string.Equals(c, "IDarch", StringComparison.OrdinalIgnoreCase)) continue;
            result.Add(c);
        }
        return result;
    }

    /// <summary>Returns (archive column list, main select list) for INSERT INTO archive SELECT FROM main. Maps ID->IDarch for Jingle/Voice.</summary>
    private static async Task<(List<string> ArchCols, List<string> MainSelCols)> GetSendToTrashColumnMappingAsync(SqlConnection conn, string mainTable, string archTable, string mainKeyCol, string soundFlag, CancellationToken ct)
    {
        var mainCols = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var archCols = new List<string>();
        const string sql = "SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE LOWER(TABLE_NAME) = LOWER(@t) ORDER BY ORDINAL_POSITION";
        await using (var cmd = new SqlCommand(sql, conn))
        {
            cmd.Parameters.AddWithValue("@t", mainTable);
            await using var r = await cmd.ExecuteReaderAsync(ct);
            while (await r.ReadAsync(ct)) mainCols.Add(r.GetString(0));
        }
        await using (var cmd2 = new SqlCommand(sql, conn))
        {
            cmd2.Parameters.AddWithValue("@t", archTable);
            await using var r2 = await cmd2.ExecuteReaderAsync(ct);
            while (await r2.ReadAsync(ct)) archCols.Add(r2.GetString(0));
        }
        var archList = new List<string>();
        var mainList = new List<string>();
        foreach (var ac in archCols)
        {
            if (string.Equals(ac, "IDarch", StringComparison.OrdinalIgnoreCase))
            {
                if (mainCols.Contains("ID"))
                {
                    archList.Add("IDarch");
                    mainList.Add("ID");
                }
                continue;
            }
            if (mainCols.Contains(ac))
            {
                archList.Add(ac);
                mainList.Add(ac);
            }
        }
        return (archList, mainList);
    }

    private static async Task<(string? ArchTable, string KeyCol)> ResolveArchiveTableAsync(SqlConnection conn, string soundFlag, CancellationToken ct)
    {
        foreach (var (t1, t2) in new[] { ("t42SongArchive", "dt42SongArchive"), ("dt42JingleArchive", "t42JingleArchive"), ("dt42VoiceArchive", "t42VoiceArchive") })
        {
            if (soundFlag == "D" && (await TableExistsAsync(conn, t1, ct) || await TableExistsAsync(conn, t2, ct)))
                return (await TableExistsAsync(conn, t1, ct) ? t1 : t2, "dataID");
            if ((soundFlag == "S" || soundFlag == "V") && (await TableExistsAsync(conn, t1, ct) || await TableExistsAsync(conn, t2, ct)))
                return (await TableExistsAsync(conn, t1, ct) ? t1 : t2, "IDarch");
        }
        return (null, "ID");
    }

    private static async Task<string?> ResolveSongTableAsync(SqlConnection conn, CancellationToken ct) =>
        await TableExistsAsync(conn, "t42Song", ct) ? "t42Song" : (await TableExistsAsync(conn, "dt42song", ct) ? "dt42song" : null);
    private static async Task<string?> ResolveJingleTableAsync(SqlConnection conn, CancellationToken ct) =>
        await TableExistsAsync(conn, "dt42Jingle", ct) ? "dt42Jingle" : (await TableExistsAsync(conn, "t42Jingle", ct) ? "t42Jingle" : null);
    private static async Task<string?> ResolveVoiceTableAsync(SqlConnection conn, CancellationToken ct) =>
        await TableExistsAsync(conn, "dt42Voice", ct) ? "dt42Voice" : (await TableExistsAsync(conn, "t42Voice", ct) ? "t42Voice" : null);

    private static async Task<List<string>> GetArchiveColumnListAsync(SqlConnection conn, string archTable, CancellationToken ct)
    {
        var list = new List<string>();
        await using var cmd = new SqlCommand($"SELECT TOP 1 * FROM [{archTable}]", conn);
        await using var r = await cmd.ExecuteReaderAsync(ct);
        for (var i = 0; i < r.FieldCount; i++)
        {
            var name = r.GetName(i);
            if (!string.Equals(name, "IDarch", StringComparison.OrdinalIgnoreCase))
                list.Add($"[{name}]");
        }
        return list;
    }

    private static async Task<List<string>> GetMainTableColumnListAsync(SqlConnection conn, string mainTable, List<string> archCols, CancellationToken ct)
    {
        var list = new List<string>();
        await using var cmd = new SqlCommand($"SELECT TOP 1 * FROM [{mainTable}]", conn);
        await using var r = await cmd.ExecuteReaderAsync(ct);
        for (var i = 0; i < r.FieldCount; i++)
        {
            var name = "[" + r.GetName(i) + "]";
            if (archCols.Any(a => string.Equals(a.Trim('[', ']'), r.GetName(i), StringComparison.OrdinalIgnoreCase)))
                list.Add(name);
        }
        return list;
    }

    #endregion

    /// <summary>Core: delete voice by id (dt42Voice/t42Voice).</summary>
    public static async Task<(bool Success, string? ErrorMessage)> DeleteVoiceAsync(long id, CancellationToken cancellationToken = default)
    {
        try
        {
            await using var conn = new SqlConnection(ConnectionString);
            await conn.OpenAsync(cancellationToken).ConfigureAwait(false);
            string? tableName = await TableExistsAsync(conn, "dt42Voice", cancellationToken).ConfigureAwait(false) ? "dt42Voice" : (await TableExistsAsync(conn, "t42Voice", cancellationToken).ConfigureAwait(false) ? "t42Voice" : null);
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

    /// <summary>Format OnAir time from DB (HHMMSS or similar) to HH:MM:SS.</summary>
    private static string FormatOnAirTime(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return "";
        var s = raw.Trim();
        if (s.Length >= 6 && s.All(char.IsDigit))
            return $"{s[0]}{s[1]}:{s[2]}{s[3]}:{s[4]}{s[5]}";
        return s.Contains(':') ? s : "";
    }

    /// <summary>Parse display time HH:MM:SS to HHMMSS for DB. Returns empty if invalid.</summary>
    private static string ParseOnAirTimeToDb(string? s)
    {
        if (string.IsNullOrWhiteSpace(s)) return "";
        var m = System.Text.RegularExpressions.Regex.Match(s.Trim(), @"(\d{1,2}):(\d{1,2}):(\d{1,2})");
        if (m.Success) return $"{int.Parse(m.Groups[1].Value):D2}{int.Parse(m.Groups[2].Value):D2}{int.Parse(m.Groups[3].Value):D2}";
        return "";
    }

    /// <summary>Resolve radio title to ID from strRadios (d42Structure). Returns 0 if not found.</summary>
    private static async Task<int> ResolveRadioTitleToIdAsync(string? title, CancellationToken ct)
    {
        if (string.IsNullOrWhiteSpace(title)) return 0;
        if (int.TryParse(title.Trim(), out var id) && id > 0) return id;
        try
        {
            await using var conn = new SqlConnection(StructureConnectionString);
            await conn.OpenAsync(ct).ConfigureAwait(false);
            await using var cmd = new SqlCommand("SELECT radioID FROM strRadios WHERE title = @t", conn);
            cmd.Parameters.AddWithValue("@t", title.Trim());
            var o = await cmd.ExecuteScalarAsync(ct).ConfigureAwait(false);
            return o != null && o != DBNull.Value ? Convert.ToInt32(o) : 0;
        }
        catch { return 0; }
    }

    /// <summary>Resolve radio ID to title from strRadios (d42Structure). Returns ID as string if not found.</summary>
    private static async Task<string> ResolveRadioIdToTitleAsync(long radioId, CancellationToken ct)
    {
        if (radioId <= 0) return "";
        try
        {
            await using var conn = new SqlConnection(StructureConnectionString);
            await conn.OpenAsync(ct).ConfigureAwait(false);
            await using var cmd = new SqlCommand("SELECT title FROM strRadios WHERE radioID = @id", conn);
            cmd.Parameters.AddWithValue("@id", radioId);
            var o = await cmd.ExecuteScalarAsync(ct).ConfigureAwait(false);
            return o != null && o != DBNull.Value ? o.ToString() ?? "" : radioId.ToString();
        }
        catch { return radioId.ToString(); }
    }

    /// <summary>Resolve lookup ID to title. Returns ID as string if table missing or not found.</summary>
    private static async Task<string> ResolveLookupIdToTitleAsync(SqlConnection connection, string tableName, long id, CancellationToken ct)
    {
        if (id <= 0) return "";
        try
        {
            if (!await TableExistsAsync(connection, tableName, ct).ConfigureAwait(false)) return id.ToString();
            var sql = $"SELECT title FROM [{tableName}] WHERE ID = @id";
            await using var cmd = new SqlCommand(sql, connection);
            cmd.Parameters.AddWithValue("@id", id);
            var o = await cmd.ExecuteScalarAsync(ct).ConfigureAwait(false);
            return o != null && o != DBNull.Value ? o.ToString() ?? "" : id.ToString();
        }
        catch { return id.ToString(); }
    }

    /// <summary>Parse display date string (yyyy.MM.dd HH:mm:ss or yyyy-MM-dd) to Unix seconds. Returns 0 if invalid.</summary>
    private static long ParseDisplayDateToUnix(string? s)
    {
        if (string.IsNullOrWhiteSpace(s)) return 0;
        var trimmed = s.Trim();
        if (long.TryParse(trimmed, out var existing) && existing > 0) return existing;
        try
        {
            if (DateTime.TryParse(trimmed, out var dt))
                return (long)(dt.ToUniversalTime() - new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc)).TotalSeconds;
        }
        catch { }
        return 0;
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
    /// <summary>Day filter: 168 chars (24h×7d), "1"=allowed "0"=blocked. Empty/" " = all allowed.</summary>
    public string FilterCommand { get; }
    /// <summary>Radio station ID (md_00_RadioID). 0 = all stations.</summary>
    public int RadioId { get; }
    /// <summary>Content tab: Text/lyrics (md_01_Text).</summary>
    public string ContentText { get; }
    /// <summary>Content tab: Description (md_01_Description).</summary>
    public string ContentDescription { get; }
    /// <summary>Content tab: Keywords (md_01_KeyWords).</summary>
    public string ContentKeywords { get; }
    /// <summary>SCS tab: Featuring/Contributor (md_02_Contributor or tblMDContributor.title).</summary>
    public string ScsFeaturing { get; }
    /// <summary>SCS tab: Featuring biographical data (md_02_ContributorData).</summary>
    public string ScsFeaturingBiographicalData { get; }
    /// <summary>SCS tab: Featuring role (md_02_ContributorRole).</summary>
    public string ScsFeaturingRole { get; }
    /// <summary>SCS tab: Editor 1 (md_00_Editor1 resolved from strUsers).</summary>
    public string ScsEditor { get; }
    /// <summary>SCS tab: Editor 2 (md_00_Editor2 resolved from strUsers).</summary>
    public string ScsEditor2 { get; }
    /// <summary>SCS tab: Cast (md_02_Cast).</summary>
    public string ScsCast { get; }
    /// <summary>Production: Recording time (md_03_RecordDate formatted).</summary>
    public string RecordingTime { get; }
    public string PlaceOfRecording { get; }
    public string ModeOfRecording { get; }
    public string Digitalizer { get; }
    public string ModTime { get; }
    public string ModPlace { get; }
    public string ModMode { get; }
    public string Modifier { get; }
    public string Source { get; }
    public string Quality { get; }
    public string MfnIdentifier { get; }
    public string ArchiveRegisteredBy { get; }
    public string DataEntryTime { get; }
    public string PlaceOfDataEntry { get; }
    public string ModeOfDataEntry { get; }
    public string RegisteredBy { get; }
    public string DataEntryModTime { get; }
    public string DataEntryModPlace { get; }
    public string DataEntryModMode { get; }
    public string DataEntryModifier { get; }
    public string LectoredBy { get; }
    public string ValidityDate { get; }
    public string CopyrightsValidThrough { get; }
    public string FirstOnAirDate { get; }
    public string FirstOnAirTime { get; }
    public string FirstOnAirRadio { get; }
    public string LastOnAirDate { get; }
    public string LastOnAirTime { get; }
    public string LastOnAirRadio { get; }
    public string AdditionalOnAirDates { get; }
    public string AdditionalOnAirTimes { get; }
    public string AdditionalOnAirRadios { get; }
    public string ConnectionType { get; }
    public string Origins { get; }
    public string OriginsTime { get; }
    public string Rights { get; }
    public string InternalRights { get; }
    public string ExternalRights { get; }
    public string ProvysId { get; }
    public string ProvysAdditionalInfo { get; }

    public SongDetailDto(string performer, string title, string year, string version, string shortInfo,
        string author, string publisher, string category, string style, string tempoDisplay, string language, string lastModified,
        string intro = "--", string ageRating = "", string mttv = "", string origin = "", string filterCommand = "", int radioId = 0,
        string contentText = "", string contentDescription = "", string contentKeywords = "",
        string scsFeaturing = "", string scsFeaturingBiographicalData = "", string scsFeaturingRole = "", string scsEditor = "", string scsEditor2 = "", string scsCast = "",
        string recordingTime = "", string placeOfRecording = "", string modeOfRecording = "", string digitalizer = "",
        string modTime = "", string modPlace = "", string modMode = "", string modifier = "",
        string source = "", string quality = "", string mfnIdentifier = "", string archiveRegisteredBy = "",
        string dataEntryTime = "", string placeOfDataEntry = "", string modeOfDataEntry = "", string registeredBy = "",
        string dataEntryModTime = "", string dataEntryModPlace = "", string dataEntryModMode = "", string dataEntryModifier = "",
        string lectoredBy = "", string validityDate = "", string copyrightsValidThrough = "",
        string firstOnAirDate = "", string firstOnAirTime = "", string firstOnAirRadio = "", string lastOnAirDate = "", string lastOnAirTime = "", string lastOnAirRadio = "",
        string additionalOnAirDates = "", string additionalOnAirTimes = "", string additionalOnAirRadios = "",
        string connectionType = "", string origins = "", string originsTime = "", string rights = "", string internalRights = "", string externalRights = "",
        string provysId = "", string provysAdditionalInfo = "")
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
        FilterCommand = filterCommand ?? "";
        RadioId = radioId;
        ContentText = contentText ?? "";
        ContentDescription = contentDescription ?? "";
        ContentKeywords = contentKeywords ?? "";
        ScsFeaturing = scsFeaturing ?? "";
        ScsFeaturingBiographicalData = scsFeaturingBiographicalData ?? "";
        ScsFeaturingRole = scsFeaturingRole ?? "";
        ScsEditor = scsEditor ?? "";
        ScsEditor2 = scsEditor2 ?? "";
        ScsCast = scsCast ?? "";
        RecordingTime = recordingTime ?? "";
        PlaceOfRecording = placeOfRecording ?? "";
        ModeOfRecording = modeOfRecording ?? "";
        Digitalizer = digitalizer ?? "";
        ModTime = modTime ?? "";
        ModPlace = modPlace ?? "";
        ModMode = modMode ?? "";
        Modifier = modifier ?? "";
        Source = source ?? "";
        Quality = quality ?? "";
        MfnIdentifier = mfnIdentifier ?? "";
        ArchiveRegisteredBy = archiveRegisteredBy ?? "";
        DataEntryTime = dataEntryTime ?? "";
        PlaceOfDataEntry = placeOfDataEntry ?? "";
        ModeOfDataEntry = modeOfDataEntry ?? "";
        RegisteredBy = registeredBy ?? "";
        DataEntryModTime = dataEntryModTime ?? "";
        DataEntryModPlace = dataEntryModPlace ?? "";
        DataEntryModMode = dataEntryModMode ?? "";
        DataEntryModifier = dataEntryModifier ?? "";
        LectoredBy = lectoredBy ?? "";
        ValidityDate = validityDate ?? "";
        CopyrightsValidThrough = copyrightsValidThrough ?? "";
        FirstOnAirDate = firstOnAirDate ?? "";
        FirstOnAirTime = firstOnAirTime ?? "";
        FirstOnAirRadio = firstOnAirRadio ?? "";
        LastOnAirDate = lastOnAirDate ?? "";
        LastOnAirTime = lastOnAirTime ?? "";
        LastOnAirRadio = lastOnAirRadio ?? "";
        AdditionalOnAirDates = additionalOnAirDates ?? "";
        AdditionalOnAirTimes = additionalOnAirTimes ?? "";
        AdditionalOnAirRadios = additionalOnAirRadios ?? "";
        ConnectionType = connectionType ?? "";
        Origins = origins ?? "";
        OriginsTime = originsTime ?? "";
        Rights = rights ?? "";
        InternalRights = internalRights ?? "";
        ExternalRights = externalRights ?? "";
        ProvysId = provysId ?? "";
        ProvysAdditionalInfo = provysAdditionalInfo ?? "";
    }
}
