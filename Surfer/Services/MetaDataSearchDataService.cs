using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Data.SqlClient;
using Surfer.ViewModels;

namespace Surfer.Services;

/// <summary>
/// Advanced MetaData Search (Core: modComDB_MetaData_SearchForm, Query_MetaDataSearch).
/// Builds SQL filter from criteria and loads songs. Used by MetaDataSearchWindow.
/// </summary>
public static class MetaDataSearchDataService
{
    /// <summary>Id+Title pair for dropdowns. Core: getDataCBO_ID, fillDataCombo_Songs.</summary>
    public sealed record IdTitleItem(long Id, string Title);

    /// <summary>Search criteria for Songs (D flag). Core: Query_MetaDataSearch for ssIndex=0.</summary>
    public sealed class SongSearchCriteria
    {
        public long? CategoryId { get; set; }
        public string? Title { get; set; }
        public string? Version { get; set; }
        public long? PerformerId { get; set; }
        public int? YearFrom { get; set; }
        public int? YearTo { get; set; }
        public bool UseRecordDate { get; set; }
        public DateTime? RecordDateFrom { get; set; }
        public DateTime? RecordDateTo { get; set; }
        public string? ShortInfo { get; set; }

        public bool IsEmpty =>
            !CategoryId.HasValue &&
            string.IsNullOrWhiteSpace(Title) &&
            string.IsNullOrWhiteSpace(Version) &&
            !PerformerId.HasValue &&
            !YearFrom.HasValue &&
            !YearTo.HasValue &&
            (!UseRecordDate || !RecordDateFrom.HasValue || !RecordDateTo.HasValue) &&
            string.IsNullOrWhiteSpace(ShortInfo);
    }

    /// <summary>
    /// Load songs with advanced search criteria. Core: DataGetSong("SEARCHFORM") + metaDatSearchQuery(0).
    /// Returns (list, null) on success or (empty list, errorMessage) on failure.
    /// </summary>
    public static async Task<(IReadOnlyList<SongItem> Songs, string? ErrorMessage)> SearchSongsAsync(
        SongSearchCriteria criteria,
        CancellationToken cancellationToken = default)
    {
        if (criteria == null || criteria.IsEmpty)
            return await SoundBrowserDataGet.LoadSongsAsync(categoryName: null, searchText: null, cancellationToken: cancellationToken).ConfigureAwait(false);

        var list = new List<SongItem>();
        try
        {
            var (andClause, parameters) = BuildSongsSearchQuery(criteria);
            if (string.IsNullOrEmpty(andClause))
                return await SoundBrowserDataGet.LoadSongsAsync(categoryName: null, searchText: null, cancellationToken: cancellationToken).ConfigureAwait(false);

            var connStr = DatabaseService.BuildConnectionString(DatabaseService.D42DatabaseName);
            await using var connection = new SqlConnection(connStr);
            await connection.OpenAsync(cancellationToken);

            string tableName = "t42Song";
            var exists = await TableExistsAsync(connection, tableName, cancellationToken);
            if (!exists)
            {
                tableName = "dt42song";
                exists = await TableExistsAsync(connection, tableName, cancellationToken);
            }
            if (!exists)
                return (list, "Table t42Song/dt42song not found.");

            var keyCol = ColumnExists(connection, tableName, "dataID") ? "dataID" : "ID";
            var hasModDate = ColumnExists(connection, tableName, "md_03_RecordModifyDate");
            var modSelect = hasModDate ? "s.md_03_RecordModifyDate" : "CAST(NULL AS DATETIME) AS md_03_RecordModifyDate";

            var sql = $@"SELECT s.[{keyCol}], s.md_00_Title, s.md_00_MSLength, {modSelect},
                s.md_07_Intro1,
                CAST(NULL AS NVARCHAR(50)) AS md_07_LoopStart,
                CAST(NULL AS NVARCHAR(50)) AS md_07_HookStart,
                CAST(NULL AS NVARCHAR(20)) AS md_07_Bpm,
                p.title AS PerformerName, cat.title AS CategoryName
                FROM [{tableName}] s
                LEFT JOIN tblMDPerformer p ON s.md_00_Perf1ID = p.ID
                LEFT JOIN tblMDSongCategory cat ON s.md_07_PrimCat = cat.ID
                WHERE s.[{keyCol}] > 0 {andClause}
                ORDER BY p.title, s.md_00_Title";

            await using var cmd = new SqlCommand(sql, connection);
            foreach (var p in parameters)
                cmd.Parameters.Add(p);

            await using var reader = await cmd.ExecuteReaderAsync(cancellationToken);
            var idOrd = reader.GetOrdinal(keyCol);
            var titleOrd = reader.GetOrdinal("md_00_Title");
            var lenOrd = reader.GetOrdinal("md_00_MSLength");
            var modDateOrd = reader.GetOrdinal("md_03_RecordModifyDate");
            var introOrd = reader.GetOrdinal("md_07_Intro1");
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

                list.Add(new SongItem(id, performer, title, lengthStr, lengthMs, lastModified, intro, "", "", ""));
            }
            return (list, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"MetaDataSearch SearchSongs: {ex.Message}");
            return (list, ex.Message);
        }
    }

    private static (string AndClause, List<SqlParameter> Parameters) BuildSongsSearchQuery(SongSearchCriteria c)
    {
        var clauses = new List<string>();
        var parameters = new List<SqlParameter>();
        var idx = 0;

        if (c.CategoryId.HasValue && c.CategoryId.Value > 0)
        {
            var p = new SqlParameter($"@cat{idx}", c.CategoryId.Value);
            parameters.Add(p);
            clauses.Add($"s.md_07_PrimCat = @cat{idx}");
            idx++;
        }

        if (!string.IsNullOrWhiteSpace(c.Title))
        {
            var p = new SqlParameter($"@title{idx}", "%" + EscapeLike(c.Title.Trim()) + "%");
            parameters.Add(p);
            clauses.Add($"(s.md_00_Title LIKE @title{idx} OR p.title LIKE @title{idx})");
            idx++;
        }

        if (!string.IsNullOrWhiteSpace(c.Version))
        {
            var p = new SqlParameter($"@ver{idx}", "%" + EscapeLike(c.Version.Trim()) + "%");
            parameters.Add(p);
            clauses.Add($"s.md_00_Version LIKE @ver{idx}");
            idx++;
        }

        if (c.PerformerId.HasValue && c.PerformerId.Value > 0)
        {
            var p = new SqlParameter($"@perf{idx}", c.PerformerId.Value);
            parameters.Add(p);
            clauses.Add($"(s.md_00_Perf1ID = @perf{idx} OR s.md_00_Perf2ID = @perf{idx} OR s.md_00_Perf3ID = @perf{idx})");
            idx++;
        }

        if (c.YearFrom.HasValue)
        {
            var p = new SqlParameter($"@yrFrom{idx}", c.YearFrom.Value);
            parameters.Add(p);
            clauses.Add($"s.md_00_Year >= @yrFrom{idx}");
            idx++;
        }

        if (c.YearTo.HasValue)
        {
            var p = new SqlParameter($"@yrTo{idx}", c.YearTo.Value);
            parameters.Add(p);
            clauses.Add($"s.md_00_Year <= @yrTo{idx}");
            idx++;
        }

        if (c.UseRecordDate && c.RecordDateFrom.HasValue)
        {
            var unix = DateTimeToUnix(c.RecordDateFrom.Value.Date);
            var p = new SqlParameter($"@recFrom{idx}", unix);
            parameters.Add(p);
            clauses.Add($"s.md_03_RecordDate >= @recFrom{idx}");
            idx++;
        }

        if (c.UseRecordDate && c.RecordDateTo.HasValue)
        {
            var unix = DateTimeToUnix(c.RecordDateTo.Value.Date.AddDays(1).AddSeconds(-1));
            var p = new SqlParameter($"@recTo{idx}", unix);
            parameters.Add(p);
            clauses.Add($"s.md_03_RecordDate <= @recTo{idx}");
            idx++;
        }

        if (!string.IsNullOrWhiteSpace(c.ShortInfo))
        {
            var p = new SqlParameter($"@short{idx}", "%" + EscapeLike(c.ShortInfo.Trim()) + "%");
            parameters.Add(p);
            clauses.Add($"s.md_01_ShortInfo LIKE @short{idx}");
        }

        if (clauses.Count == 0)
            return (string.Empty, parameters);

        return (" AND " + string.Join(" AND ", clauses), parameters);
    }

    private static string EscapeLike(string text)
    {
        return text.Replace("[", "[[]").Replace("%", "[%]").Replace("_", "[_]");
    }

    private static long DateTimeToUnix(DateTime dt)
    {
        return (long)(dt.ToUniversalTime() - new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc)).TotalSeconds;
    }

    private static async Task<bool> TableExistsAsync(SqlConnection conn, string tableName, CancellationToken ct)
    {
        try
        {
            await using var cmd = new SqlCommand(
                "SELECT 1 FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_NAME = @t",
                conn);
            cmd.Parameters.AddWithValue("@t", tableName);
            var o = await cmd.ExecuteScalarAsync(ct);
            return o != null;
        }
        catch { return false; }
    }

    private static bool ColumnExists(SqlConnection conn, string tableName, string columnName)
    {
        try
        {
            using var cmd = new SqlCommand(
                "SELECT 1 FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = @t AND COLUMN_NAME = @c",
                conn);
            cmd.Parameters.AddWithValue("@t", tableName);
            cmd.Parameters.AddWithValue("@c", columnName);
            var o = cmd.ExecuteScalar();
            return o != null;
        }
        catch { return false; }
    }

    private static long GetInt64(SqlDataReader reader, int ordinal)
    {
        if (reader.IsDBNull(ordinal)) return 0L;
        var v = reader.GetValue(ordinal);
        if (v == null) return 0L;
        try { return Convert.ToInt64(v); }
        catch { return 0L; }
    }

    private static string GetString(SqlDataReader reader, int ordinal)
    {
        if (ordinal < 0 || reader.IsDBNull(ordinal)) return "";
        return reader.GetValue(ordinal)?.ToString()?.Trim() ?? "";
    }

    private static string FormatMs(long ms)
    {
        if (ms <= 0) return "0:00";
        var sec = (int)(ms / 1000);
        var min = sec / 60;
        sec %= 60;
        return $"{min:D1}:{sec:D2}";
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

    private static string FormatIntro(string? intro)
    {
        if (string.IsNullOrWhiteSpace(intro)) return "--";
        if (long.TryParse(intro.Trim(), out var ms) && ms >= 0)
            return FormatMs(ms);
        return intro.Trim();
    }

    /// <summary>Load song categories (ID, title) for search dropdown. Core: openMainGroups_Search, fillDataCombo cboMetaData_07_MainGroup_Song.</summary>
    public static async Task<IReadOnlyList<IdTitleItem>> LoadSongCategoriesForSearchAsync(CancellationToken ct = default)
    {
        var list = new List<IdTitleItem>();
        try
        {
            var connStr = DatabaseService.BuildConnectionString(DatabaseService.D42DatabaseName);
            await using var conn = new SqlConnection(connStr);
            await conn.OpenAsync(ct);
            if (!await TableExistsAsync(conn, "tblMDSongCategory", ct)) return list;
            const string sql = "SELECT ID, title FROM tblMDSongCategory WHERE ID > 0 ORDER BY title";
            await using var cmd = new SqlCommand(sql, conn);
            await using var r = await cmd.ExecuteReaderAsync(ct);
            var idOrd = r.GetOrdinal("ID");
            var titleOrd = r.GetOrdinal("title");
            while (await r.ReadAsync(ct))
            {
                var id = GetInt64(r, idOrd);
                var title = GetString(r, titleOrd);
                if (string.IsNullOrWhiteSpace(title)) continue;
                list.Add(new IdTitleItem(id, title));
            }
            return list;
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"MetaDataSearch LoadSongCategories: {ex.Message}");
            return list;
        }
    }

    /// <summary>Load performers (ID, title) for search dropdown. Core: fillDataCombo cboMetaData_00_Performer.</summary>
    public static async Task<IReadOnlyList<IdTitleItem>> LoadPerformersForSearchAsync(CancellationToken ct = default)
    {
        var list = new List<IdTitleItem>();
        try
        {
            var connStr = DatabaseService.BuildConnectionString(DatabaseService.D42DatabaseName);
            await using var conn = new SqlConnection(connStr);
            await conn.OpenAsync(ct);
            if (!await TableExistsAsync(conn, "tblMDPerformer", ct)) return list;
            const string sql = "SELECT ID, title FROM tblMDPerformer WHERE title IS NOT NULL AND LTRIM(RTRIM(title)) <> '' ORDER BY title";
            await using var cmd = new SqlCommand(sql, conn);
            await using var r = await cmd.ExecuteReaderAsync(ct);
            var idOrd = r.GetOrdinal("ID");
            var titleOrd = r.GetOrdinal("title");
            while (await r.ReadAsync(ct))
            {
                var id = GetInt64(r, idOrd);
                var title = GetString(r, titleOrd);
                if (string.IsNullOrWhiteSpace(title)) continue;
                list.Add(new IdTitleItem(id, title));
            }
            return list;
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("ERR", $"MetaDataSearch LoadPerformers: {ex.Message}");
            return list;
        }
    }
}
