
using System;
using System.Data;
using System.Linq;
using System.Windows.Forms;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public class PlaylistStatisticSoundSelectLogic
    {
        private string soundsInUseString;
        private string[] soundArrayString;
        private long[] soundsInStatistic;
        private string[] soundsInStatisticTitle;
        
        private const string defSoundCommercialID = "ID";
        private const string defSoundCommercialTitle = "Title";
        private const string defSoundCommercialMSLength = "MSLength";
        private const string defSoundTblCommercial = "Commercials";

        public PlaylistStatisticSoundSelectLogic(string soundsInUse)
        {
            soundsInUseString = soundsInUse;
        }

        public void ShowSounds(string connectionString, out long[] selectedSoundIds, out string[] selectedSoundTitles)
        {
            selectedSoundIds = null;
            selectedSoundTitles = null;

            try
            {
                soundArrayString = soundsInUseString.Split('|');

                if (soundArrayString == null || soundArrayString.Length == 0)
                {
                    selectedSoundIds = new long[1];
                    selectedSoundTitles = new string[1];
                    selectedSoundIds[0] = 0;
                    selectedSoundTitles[0] = "";
                    return;
                }

                using (SqlConnection connection = new SqlConnection(connectionString))
                {
                    connection.Open();
                    
                    string query = $"SELECT {defSoundCommercialID}, {defSoundCommercialTitle}, {defSoundCommercialMSLength} FROM {defSoundTblCommercial}";
                    
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        using (SqlDataReader reader = command.ExecuteReader())
                        {
                            DataTable dt = new DataTable();
                            dt.Load(reader);

                            var soundList = new System.Collections.Generic.List<(long id, string title, int length, bool selected)>();

                            for (int i = 0; i < soundArrayString.Length; i++)
                            {
                                long selSoundID = CheckLongNumeric(soundArrayString[i]);
                                
                                if (selSoundID > 0)
                                {
                                    DataRow[] foundRows = dt.Select($"{defSoundCommercialID} = {selSoundID}");
                                    string selSoundString;
                                    int msLength = 0;

                                    if (foundRows.Length > 0)
                                    {
                                        selSoundString = foundRows[0][defSoundCommercialTitle].ToString();
                                        msLength = Convert.ToInt32(foundRows[0][defSoundCommercialMSLength]);
                                    }
                                    else
                                    {
                                        selSoundString = "törölve: " + selSoundID;
                                    }

                                    soundList.Add((selSoundID, selSoundString, msLength, false));
                                }
                            }

                            selectedSoundIds = soundList.Select(s => s.id).ToArray();
                            selectedSoundTitles = soundList.Select(s => s.title).ToArray();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"Ads showSounds: {ex.Message}");
                throw;
            }
        }

        public void ProcessSelectedSounds(bool[] selectedFlags, long[] soundIds, string[] soundTitles, 
            out long[] resultIds, out string[] resultTitles)
        {
            try
            {
                var selectedList = new System.Collections.Generic.List<(long id, string title)>();

                for (int i = 0; i < selectedFlags.Length; i++)
                {
                    if (selectedFlags[i] && i < soundIds.Length && i < soundTitles.Length)
                    {
                        selectedList.Add((soundIds[i], soundTitles[i]));
                    }
                }

                resultIds = selectedList.Select(s => s.id).ToArray();
                resultTitles = selectedList.Select(s => s.title).ToArray();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"OKButton_Click: {ex.Message}");
                throw;
            }
        }

        private long CheckLongNumeric(string value)
        {
            if (long.TryParse(value, out long result))
            {
                return result;
            }
            return 0;
        }

        private int CheckNumeric(string value)
        {
            if (int.TryParse(value, out int result))
            {
                return result;
            }
            return 0;
        }

        private string GetShortTime(double seconds)
        {
            TimeSpan time = TimeSpan.FromSeconds(seconds);
            return $"{(int)time.TotalMinutes:D2}:{time.Seconds:D2}";
        }

        private void ErrorLogWrite(string level, string message)
        {
            // Hibanaplózás implementáció
            System.Diagnostics.Debug.WriteLine($"[{level}] {message}");
        }

        public static string[] SplitSoundsInUse(string soundsInUse)
        {
            if (string.IsNullOrEmpty(soundsInUse))
            {
                return new string[0];
            }
            return soundsInUse.Split('|');
        }

        public static bool ValidateSoundSelection(string[] sounds)
        {
            return sounds != null && sounds.Length > 0;
        }

        public class SoundStatisticItem
        {
            public long SoundID { get; set; }
            public string Title { get; set; }
            public int MSLength { get; set; }
            public bool IsSelected { get; set; }
            public bool IsDeleted { get; set; }

            public string DisplayTime
            {
                get
                {
                    TimeSpan time = TimeSpan.FromMilliseconds(MSLength);
                    return $"{(int)time.TotalMinutes:D2}:{time.Seconds:D2}";
                }
            }
        }
    }
}

