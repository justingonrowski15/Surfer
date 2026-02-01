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
            return (list, ex.Message);
        }
    }

    /// <summary>
    /// Load songs for list panel only: id, performer, title, length, lastModified, intro. No detail fields.
    /// </summary>
    public static async Task<(IReadOnlyList<SongItem> Songs, string? ErrorMessage)> LoadSongsAsync(
        string? categoryName = null,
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
            if (!string.IsNullOrWhiteSpace(categoryName))
                sql += " WHERE cat.title = @categoryName OR cat.shortTitle = @categoryName";
            sql += " ORDER BY p.title, s.md_00_Title";

            await using var cmd = new SqlCommand(sql, connection);
            if (!string.IsNullOrWhiteSpace(categoryName))
            {
                cmd.Parameters.AddWithValue("@categoryName", categoryName);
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
            return (list, ex.Message);
        }
    }

    /// <summary>
    /// Load detail for right panel only (one song by id). Returns null on error.
    /// </summary>
    public static async Task<SongDetailDto?> LoadSongDetailAsync(long songId, CancellationToken cancellationToken = default)
    {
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
                return null;

            var keyCol = ColumnExists(connection, tableName, "dataID") ? "dataID" : "ID";
            var hasModDate = ColumnExists(connection, tableName, "md_03_RecordModifyDate");
            var hasVersionCol = ColumnExists(connection, tableName, "md_00_Version");
            var hasShortInfoCol = ColumnExists(connection, tableName, "md_01_ShortInfo");
            var hasTempoCol = ColumnExists(connection, tableName, "md_07_Tempo");
            var hasYearCol = ColumnExists(connection, tableName, "md_00_Year");
            var hasBpmCol = ColumnExists(connection, tableName, "md_07_Bpm");

            var hasAuthTable = await TableExistsAsync(connection, "tblMDAuthor", cancellationToken);
            var hasPubTable = await TableExistsAsync(connection, "tblMDPublisher", cancellationToken);
            var hasStyleTable = await TableExistsAsync(connection, "tblMDSongStyle", cancellationToken);
            var hasLangTable = await TableExistsAsync(connection, "tblMDLanguage", cancellationToken);
            var hasLangShortTitle = hasLangTable && ColumnExists(connection, "tblMDLanguage", "shortTitle");
            var hasTempoTable = await TableExistsAsync(connection, "tblMDSongTempo", cancellationToken);
            var hasIntro = ColumnExists(connection, tableName, "md_07_Intro1");
            var hasAges = ColumnExists(connection, tableName, "md_00_M_Ages");
            var hasMttv = ColumnExists(connection, tableName, "md_00_M_Mttv");
            var hasOrigin = ColumnExists(connection, tableName, "md_00_M_Origin");

            var modSelect = hasModDate ? "s.md_03_RecordModifyDate" : "CAST(NULL AS DATETIME) AS md_03_RecordModifyDate";
            var introSelect = hasIntro ? "s.md_07_Intro1" : "CAST(NULL AS BIGINT) AS md_07_Intro1";
            var agesSelect = hasAges ? "s.md_00_M_Ages" : "CAST(NULL AS INT) AS md_00_M_Ages";
            var mttvSelect = hasMttv ? "s.md_00_M_Mttv" : "CAST(NULL AS INT) AS md_00_M_Mttv";
            var originSelect = hasOrigin ? "s.md_00_M_Origin" : "CAST(NULL AS INT) AS md_00_M_Origin";
            var versionSelect = hasVersionCol ? "s.md_00_Version AS md_00_Version" : "CAST(NULL AS NVARCHAR(100)) AS md_00_Version";
            var shortInfoSelect = hasShortInfoCol ? "s.md_01_ShortInfo AS md_01_ShortInfo" : "CAST(NULL AS NVARCHAR(500)) AS md_01_ShortInfo";
            var authSelect = hasAuthTable ? "auth.title AS AuthorTitle" : "CAST(s.md_00_Author1 AS NVARCHAR(200)) AS AuthorTitle";
            var authJoin = hasAuthTable ? "LEFT JOIN tblMDAuthor auth ON s.md_00_Author1 = auth.ID" : "";
            var pubSelect = hasPubTable ? "pub.title AS PublisherTitle" : "CAST(s.md_00_Publisher AS NVARCHAR(200)) AS PublisherTitle";
            var pubJoin = hasPubTable ? "LEFT JOIN tblMDPublisher pub ON s.md_00_Publisher = pub.ID" : "";
            var styleSelect = hasStyleTable ? "sty.title AS StyleTitle" : "CAST(s.md_07_Style AS NVARCHAR(200)) AS StyleTitle";
            var styleJoin = hasStyleTable ? "LEFT JOIN tblMDSongStyle sty ON s.md_07_Style = sty.ID" : "";
            var langSelect = hasLangTable
                ? (hasLangShortTitle ? "lang.title AS LanguageTitle, lang.shortTitle AS LanguageCode" : "lang.title AS LanguageTitle, CAST(NULL AS NVARCHAR(10)) AS LanguageCode")
                : "CAST(s.md_00_Language AS NVARCHAR(20)) AS LanguageTitle, CAST(NULL AS NVARCHAR(10)) AS LanguageCode";
            var langJoin = hasLangTable ? "LEFT JOIN tblMDLanguage lang ON s.md_00_Language = lang.ID" : "";
            var tempoSelect = (hasTempoTable && hasTempoCol) ? "tempo.title AS TempoTitle" : "CAST(NULL AS NVARCHAR(50)) AS TempoTitle";
            var tempoJoin = (hasTempoTable && hasTempoCol) ? "LEFT JOIN tblMDSongTempo tempo ON s.md_07_Tempo = tempo.ID" : "";
            var yearSelect = hasYearCol ? "s.md_00_Year" : "CAST(NULL AS NVARCHAR(20)) AS md_00_Year";
            var bpmSelect = hasBpmCol ? "s.md_07_Bpm" : "CAST(NULL AS NVARCHAR(20)) AS md_07_Bpm";

            var sql = $@"SELECT p.title AS PerformerName, s.md_00_Title, {yearSelect}, {versionSelect}, {shortInfoSelect},
                {authSelect}, {pubSelect}, cat.title AS CategoryName, {styleSelect}, {bpmSelect}, {tempoSelect}, {langSelect}, {modSelect},
                {introSelect}, {agesSelect}, {mttvSelect}, {originSelect}
                FROM [{tableName}] s
                LEFT JOIN tblMDPerformer p ON s.md_00_Perf1ID = p.ID
                LEFT JOIN tblMDSongCategory cat ON s.md_07_PrimCat = cat.ID
                {authJoin} {pubJoin} {styleJoin} {langJoin} {tempoJoin}
                WHERE s.[{keyCol}] = @id";

            await using var cmd = new SqlCommand(sql, connection);
            cmd.Parameters.AddWithValue("@id", songId);
            await using var reader = await cmd.ExecuteReaderAsync(cancellationToken);
            if (!await reader.ReadAsync(cancellationToken))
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
        catch
        {
            return null;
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
