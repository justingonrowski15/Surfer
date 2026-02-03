using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using Microsoft.Data.SqlClient;

namespace Surfer.Services;

/// <summary>
/// Core-style playlist editor data (Playflex_getPlaylistWhere, playlist grid).
/// Loads playlist rows from d42Playlist when available; provides GetPlaylistWhere-style helpers.
/// </summary>
public static class PlaylistEditorDataService
{
    public const string D42PlaylistDatabaseName = "d42Playlist";

    /// <summary>One row in the playlist grid (Core: flxPlayList columns 0=time, 1=type d/s, 7=item, 14=SYSTEM, 21=length, 28=position, 77=hour).</summary>
    public sealed class PlaylistRow
    {
        public int RowIndex { get; set; }
        public string Time { get; set; } = string.Empty;   // column 0
        public string Type { get; set; } = "d";            // d=song, s=jingle
        public int ItemId { get; set; }                     // column 7
        public string Title { get; set; } = string.Empty;
        public string SystemFlag { get; set; } = string.Empty; // column 14 SYSTEM
        public long Length { get; set; }                    // column 21
        public long Position { get; set; }                  // column 28
        public int Hour { get; set; }                       // column 77
    }

    /// <summary>Load playlist rows for a given date/template. Returns empty list if DB not available or table missing.</summary>
    public static async Task<(IReadOnlyList<PlaylistRow> Rows, string? Error)> LoadPlaylistRowsAsync(string? date = null, string? template = null)
    {
        var rows = new List<PlaylistRow>();
        try
        {
            var connStr = DatabaseService.BuildConnectionString(D42PlaylistDatabaseName);
            await using var conn = new SqlConnection(connStr);
            await conn.OpenAsync();

            var tableName = await GetPlaylistTableNameAsync(conn);
            if (string.IsNullOrEmpty(tableName))
                return (rows, null);

            // Try generic column names; if table has different schema we return empty
            var selectSql = $@"SELECT TOP 1000 ISNULL([Hour],0), ISNULL(Position,0), ISNULL([Length],0), ISNULL([Type],'d'), ISNULL(ItemID,0), ISNULL(Title,'') FROM [{tableName}] ORDER BY [Hour], Position";
            await using var cmd = new SqlCommand(selectSql, conn);
            await using var r = await cmd.ExecuteReaderAsync();
            int rowNum = 0;
            while (await r.ReadAsync())
            {
                rowNum++;
                rows.Add(new PlaylistRow
                {
                    RowIndex = rowNum,
                    Time = r.IsDBNull(0) ? "" : r.GetInt32(0).ToString("00") + ":00",
                    Hour = r.IsDBNull(0) ? 0 : r.GetInt32(0),
                    Position = r.IsDBNull(1) ? 0 : r.GetInt64(1),
                    Length = r.IsDBNull(2) ? 0 : r.GetInt64(2),
                    Type = r.IsDBNull(3) ? "d" : (r.GetString(3).Trim().Length > 0 ? r.GetString(3).Trim().Substring(0, 1) : "d"),
                    ItemId = r.IsDBNull(4) ? 0 : r.GetInt32(4),
                    Title = r.IsDBNull(5) ? "" : r.GetString(5)
                });
            }
            return (rows, null);
        }
        catch (SqlException ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("PLAYLIST", $"LoadPlaylistRows: {ex.Message}");
            return (rows, null);
        }
        catch (Exception ex)
        {
            SoundBrowserErrorLog.ErrorLogWrite("PLAYLIST", $"LoadPlaylistRows: {ex.Message}");
            return (rows, ex.Message);
        }
    }

    private static async Task<string?> GetPlaylistTableNameAsync(SqlConnection conn)
    {
        try
        {
            await using var cmd = new SqlCommand(@"
SELECT TABLE_NAME FROM INFORMATION_SCHEMA.TABLES 
WHERE TABLE_TYPE='BASE TABLE' AND (TABLE_NAME LIKE '%Playlist%' OR TABLE_NAME LIKE '%PlayList%')
ORDER BY TABLE_NAME", conn);
            var name = await cmd.ExecuteScalarAsync();
            return name?.ToString();
        }
        catch
        {
            return null;
        }
    }

    /// <summary>Core: getPlaylistWhere – find row index for next hour boundary. TrimOverflow: exclude rows past current hour.</summary>
    public static int GetPlaylistWhere(IReadOnlyList<PlaylistRow> rows, int rowIndex, int whichHour, bool trimOverflow = false)
    {
        if (rows.Count == 0 || rowIndex < 0) return -1;
        if (rowIndex >= rows.Count) return -1;
        var row = rows[rowIndex];
        if (row.Position + row.Length > 86399000) return -1;
        int nextHour = whichHour + 1;
        if (row.Time.Length >= 2 && SurferOwnFunctions.CheckNumeric(row.Time.Length >= 2 ? row.Time.Substring(0, 2) : "0") > whichHour)
            return trimOverflow ? -1 : FindNextHourRow(rows, whichHour);
        for (int i = rowIndex; i < rows.Count - 1; i++)
        {
            long timeBetween = rows[i + 1].Position - (rows[i].Position + rows[i].Length);
            if (rows[i].Hour == nextHour) return i;
            if (timeBetween > 0) return i + 1;
        }
        return rowIndex < rows.Count - 1 ? rowIndex + 1 : -1;
    }

    private static int FindNextHourRow(IReadOnlyList<PlaylistRow> rows, int whichHour)
    {
        for (int i = 0; i < rows.Count; i++)
            if (rows[i].Hour == whichHour + 1) return i;
        return 0;
    }

    /// <summary>Core: getPositionInTemplate – find row index where Hour=selHour, ItemId=selItem, Type=selFlag (d=song, s=jingle).</summary>
    public static int GetPositionInTemplate(IReadOnlyList<PlaylistRow> rows, string typeFlag, int selHour, int selItem)
    {
        string flag = (typeFlag ?? "d").Trim().ToLowerInvariant();
        if (flag == "o" || flag == "j") flag = flag == "o" ? "d" : "s";
        if (flag != "d" && flag != "s") flag = "d";
        for (int i = 0; i < rows.Count; i++)
        {
            var r = rows[i];
            if (r.Hour != selHour) continue;
            if (r.ItemId != selItem) continue;
            string t = (r.Type ?? "d").Trim().ToLowerInvariant();
            if (t.Length > 0) t = t.Substring(0, 1);
            if (t == flag) return i;
        }
        return -1;
    }
}
