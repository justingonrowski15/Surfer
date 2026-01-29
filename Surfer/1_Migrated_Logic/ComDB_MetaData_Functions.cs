
using System;
using System.Data;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDB_MetaData_Functions
    {
        public const long colorSelectedItem = 0xC0FFC0;
        
        public static string setDatabaseTextField(string inputText, int limitLength)
        {
            try
            {
                string resultText = inputText.Replace("'", "chr(39)");
                resultText = resultText.Replace("|", " ");
                resultText = resultText.Replace(";", " ");
                resultText = resultText.Replace("~", " ");
                resultText = resultText.Replace("+", " ");
                resultText = resultText.Trim();
                
                if (limitLength > 0)
                    resultText = resultText.Substring(0, Math.Min(resultText.Length, limitLength));
                
                if (resultText.Length > 0)
                {
                    return resultText;
                }
                else
                {
                    return " " + resultText;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setDatabaseTextField: {ex.Message}");
                return string.Empty;
            }
        }
        
        public static string setDatabaseTextFieldNews(string inputText, int limitLength)
        {
            try
            {
                string resultText = inputText.Replace("'", "chr(39)");
                resultText = resultText.Replace("|", " ");
                resultText = resultText.Replace("~", " ");
                resultText = resultText.Replace("+", " ");
                resultText = resultText.Trim();
                
                if (limitLength > 0)
                    resultText = resultText.Substring(0, Math.Min(resultText.Length, limitLength));
                
                if (resultText.Length > 0)
                {
                    return resultText;
                }
                else
                {
                    return " " + resultText;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setDatabaseTextFieldNews: {ex.Message}");
                return string.Empty;
            }
        }
        
        public static string setDatabaseTextFieldNews_ExceptPlus(string inputText, int limitLength)
        {
            try
            {
                string resultText = inputText.Replace("'", "chr(39)");
                resultText = resultText.Replace("|", " ");
                resultText = resultText.Replace("~", " ");
                resultText = resultText.Trim();
                
                if (limitLength > 0)
                    resultText = resultText.Substring(0, Math.Min(resultText.Length, limitLength));
                
                if (resultText.Length > 0)
                {
                    return resultText;
                }
                else
                {
                    return " " + resultText;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setDatabaseTextFieldNews_ExceptPlus: {ex.Message}");
                return string.Empty;
            }
        }
        
        public static string setDatabaseTextField_DoNotReplaceSystemChars(string inputText)
        {
            try
            {
                string resultText = inputText.Replace("'", "chr(39)");
                resultText = resultText.Trim();
                
                if (resultText.Length > 0)
                {
                    return resultText;
                }
                else
                {
                    return " " + resultText;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setDatabaseTextField_DoNotReplaceSystemChars: {ex.Message}");
                return string.Empty;
            }
        }
        
        public static string setDatabaseTextFieldSingleLine(string inputText)
        {
            try
            {
                string resultText = inputText.Replace("'", "chr(39)");
                resultText = resultText.Trim();
                resultText = resultText.Replace(Environment.NewLine, "");
                
                if (resultText.Length > 0)
                {
                    return resultText;
                }
                else
                {
                    return " " + resultText;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setDatabaseTextFieldSingleLine: {ex.Message}");
                return string.Empty;
            }
        }
        
        public static string setDatabaseTextFieldSingleLineDisplay(string inputText)
        {
            try
            {
                string resultText = inputText.Replace("chr(39)", "'");
                resultText = resultText.Trim();
                resultText = resultText.Replace(Environment.NewLine, "");
                
                if (resultText.Length > 0)
                {
                    return resultText;
                }
                else
                {
                    return " " + resultText;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setDatabaseTextFieldSingleLineDisplay: {ex.Message}");
                return string.Empty;
            }
        }
        
        public static string setDatabaseTextFieldDisplay(string inputText)
        {
            try
            {
                string resultText = inputText.Replace("chr(39)", "'");
                resultText = resultText.Trim();
                
                if (resultText.Length > 0)
                {
                    return resultText;
                }
                else
                {
                    return " " + resultText;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"setDatabaseTextFieldDisplay: {ex.Message}");
                return string.Empty;
            }
        }
        
        public static string getYesNoValueInverse(int selIntValue)
        {
            try
            {
                if (selIntValue == 0)
                {
                    return sysCaptions_common_expression(10);
                }
                else
                {
                    return sysCaptions_common_expression(11);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"getYesNoValueInverse: {ex.Message}");
                return string.Empty;
            }
        }
        
        public static string showNormalTimeFromUnixTime_OnlyDate(long selUnixTime)
        {
            try
            {
                if (selUnixTime > 0)
                {
                    return UnixToNormal(selUnixTime).ToString("d");
                }
                else
                {
                    return string.Empty;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"showNormalTimeFromUnixTime_OnlyDate: {ex.Message}");
                return string.Empty;
            }
        }
        
        public static string showNormalTimeFromUnixTime_DateAndTime(long selUnixTime)
        {
            try
            {
                if (selUnixTime > 0)
                {
                    return UnixToNormal(selUnixTime).ToString();
                }
                else
                {
                    return string.Empty;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"showNormalTimeFromUnixTime_DateAndTime: {ex.Message}");
                return string.Empty;
            }
        }
        
        public static long getSoundStatusColor(string todayDay, string firstDay, string lastDay, string deleteDay)
        {
            try
            {
                if (string.Compare(todayDay, firstDay) < 0)
                {
                    // sárga: még nem
                    return 0x00FFFF;
                }
                else if (string.Compare(todayDay, firstDay) >= 0 && string.Compare(todayDay, lastDay) <= 0)
                {
                    // fehér: mehet
                    return 0xFF00;
                }
                else
                {
                    if (string.Compare(todayDay, deleteDay) < 0)
                    {
                        // narancs: már nem
                        return 0x80FF;
                    }
                    else
                    {
                        // piros: törölhető
                        return 0x0000FF;
                    }
                }
                
                // fehér:     mehet
                // piros: törölhető
                // sárga: még nem adásba
                // már nem narancs
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"getSoundStatusColor: {ex.Message}");
                return 0;
            }
        }
        
        public static void formatStatusColorVoices(object grid, long selRow, int startCol, int maxCol, string todayDay, long firstDay, long lastDay, long deleteDay, string searched, string selected)
        {
            try
            {
                string firstDayString = UnixToNormal_Day_WithPoint(firstDay);
                string lastDayString = UnixToNormal_Day_WithPoint(lastDay);
                string deleteDayString = UnixToNormal_Day_WithPoint(deleteDay);
                
                long validityColor = getSoundStatusColor(todayDay, firstDayString, lastDayString, deleteDayString);
                
                // Grid manipulation logic would go here - requires MSHFlexGrid replacement
                // Skipped as per RULES: ignore UI controls
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"formatStatusColorVoices: {ex.Message}");
            }
        }
        
        public static void formatStatusColorNonVoices(object grid, long selRow, int startCol, int maxCol, string todayDay, long firstDay, long lastDay, long deleteDay, string searched, string selected)
        {
            try
            {
                string firstDayString = UnixToNormal_Day_WithPoint(firstDay);
                string lastDayString = UnixToNormal_Day_WithPoint(lastDay);
                string deleteDayString = UnixToNormal_Day_WithPoint(deleteDay);
                
                long validityColor = getSoundStatusColor(todayDay, firstDayString, lastDayString, deleteDayString);
                
                // Grid manipulation logic would go here - requires MSHFlexGrid replacement
                // Skipped as per RULES: ignore UI controls
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"formatStatusColorNonVoices: {ex.Message}");
            }
        }
        
        public static void colorSSourceVoicesRecEditor(object selGrid, long prevRow, long nowRow, int startCol, int maxCol)
        {
            try
            {
                string todayDay = DateTime.Now.ToString("yyyy.MM.dd.");
                
                // Grid manipulation logic would go here - requires MSHFlexGrid replacement
                // Skipped as per RULES: ignore UI controls
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"colorSSourceVoicesRecEditor: {ex.Message}");
            }
        }
        
        public static void colorSSourceVoicesPlayer(object selGrid, long prevRow, long nowRow, int startCol, int maxCol)
        {
            try
            {
                string todayDay = DateTime.Now.ToString("yyyy.MM.dd.");
                
                // Grid manipulation logic would go here - requires MSHFlexGrid replacement
                // Skipped as per RULES: ignore UI controls
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"colorSSourceVoicesPlayer: {ex.Message}");
            }
        }
        
        public static void colorSSourceSongsPlayer(object selGrid, long prevRow, long nowRow, int startCol, int maxCol)
        {
            try
            {
                string todayDay = DateTime.Now.ToString("yyyy.MM.dd.");
                
                // Grid manipulation logic would go here - requires MSHFlexGrid replacement
                // Skipped as per RULES: ignore UI controls
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"colorSSourceSongsPlayer: {ex.Message}");
            }
        }
        
        public static void colorSSourceJinglesPlayer(object selGrid, long prevRow, long nowRow, int startCol, int maxCol)
        {
            try
            {
                string todayDay = DateTime.Now.ToString("yyyy.MM.dd.");
                
                // Grid manipulation logic would go here - requires MSHFlexGrid replacement
                // Skipped as per RULES: ignore UI controls
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"colorSSourceJinglesPlayer: {ex.Message}");
            }
        }
        
        public static void colorSSourceCLXPlayer(object selGrid, long prevRow, long nowRow, int startCol, int maxCol)
        {
            try
            {
                string todayDay = DateTime.Now.ToString("yyyy.MM.dd.");
                
                // Grid manipulation logic would go here - requires MSHFlexGrid replacement
                // Skipped as per RULES: ignore UI controls
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"colorSSourceCLXPlayer: {ex.Message}");
            }
        }
        
        public static void colorSSourceVoicesSimpleCLX(object selGrid, long prevRow, long nowRow, int startCol, int maxCol)
        {
            try
            {
                string todayDay = DateTime.Now.ToString("yyyy.MM.dd.");
                
                // Grid manipulation logic would go here - requires MSHFlexGrid replacement
                // Skipped as per RULES: ignore UI controls
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"colorSSourceVoicesSimpleCLX: {ex.Message}");
            }
        }
        
        public static void colorSSourceVoicesPlaylistEditor(object selGrid, long prevRow, long nowRow, int startCol, int maxCol)
        {
            try
            {
                string todayDay = DateTime.Now.ToString("yyyy.MM.dd.");
                
                // Grid manipulation logic would go here - requires MSHFlexGrid replacement
                // Skipped as per RULES: ignore UI controls
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"colorSSourceVoicesPlaylistEditor: {ex.Message}");
            }
        }
        
        public static string UnixToNormal_Day_WithPoint(long dVar)
        {
            try
            {
                int timeZone = 2;
                long unixDate = dVar + 3600 * timeZone;
                DateTime vbDate = new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc).AddSeconds(unixDate);
                return vbDate.ToString("yyyy.MM.dd.");
            }
            catch
            {
                return string.Empty;
            }
        }
        
        private static DateTime UnixToNormal(long unixTime)
        {
            int timeZone = 2;
            long adjusted = unixTime + 3600 * timeZone;
            return new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc).AddSeconds(adjusted);
        }
        
        private static long checkLongNumeric(string value)
        {
            if (long.TryParse(value, out long result))
                return result;
            return 0;
        }
        
        private static string sysCaptions_common_expression(int index)
        {
            return string.Empty;
        }
        
        private static void ErrorLogWrite(string level, string message)
        {
        }
    }
}

