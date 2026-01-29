```csharp
using System;
using System.Data;
using System.Windows.Forms;
using Microsoft.Data.SqlClient;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public static class modComCueEditor_Database
    {
        public static void resizeCueEditor(Form callerForm)
        {
            try
            {
                if (frm42MetaData.pctForm[9].Visible == true)
                {
                    callerForm.Width = frm42MetaData.pctForm[9].ScaleWidth;
                    callerForm.Height = frm42MetaData.pctForm[9].ScaleHeight;
                    callerForm.Location = new System.Drawing.Point(0, 0);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"resizeCueEditor: {ex.Message}");
            }
        }

        public static bool openLoop(long ID, long msLength, string FineName = "")
        {
            try
            {
                string powerIntroFile = "";
                SqlDataReader rs = null;
                string thisIDField = "";
                long correctEndCue = 0;

                if (checkSQLDatabase("songs") == false)
                {
                    return false;
                }

                SqlConnection conn = frm42NETDatabase.conSQLSongs;
                SqlCommand cmd = new SqlCommand();
                cmd.Connection = conn;

                switch (whichCue)
                {
                    case "song":
                        thisIDField = def_00_DataID;
                        cmd.CommandText = $"SELECT * FROM {defTblSong} WHERE {thisIDField} = @ID";
                        cmd.Parameters.AddWithValue("@ID", ID);
                        
                        rs = cmd.ExecuteReader(CommandBehavior.SingleRow);
                        
                        if (!rs.HasRows)
                        {
                            rs.Close();
                            return false;
                        }

                        rs.Read();

                        LOOP_PowerIntroID = Convert.ToInt64(rs[def_07_PowerIntroID]);
                        LOOP_PowerIntroPos = Convert.ToInt64(rs[def_07_PowerIntroPos]);
                        LOOP_PowerIntroDuck = Convert.ToInt64(rs[def_07_PowerIntroDuck]);
                        LOOP_PowerIntroTitle = rs[def_07_PowerIntroTitle]?.ToString() ?? "";

                        if (LOOP_PowerIntroID > 0)
                        {
                            powerIntroFile = GetTotalPath("S", LOOP_PowerIntroID);
                            if (sFileExist(powerIntroFile) == true)
                            {
                                LOOP_PowerIntroMSLength = GetSoundMSLength(powerIntroFile);
                                frm42NetCueEditor.setPowerIntroVisible(true);
                            }
                            else
                            {
                                LOOP_PowerIntroMSLength = 0;
                                frm42NetCueEditor.setPowerIntroVisible(false);
                            }
                        }
                        else
                        {
                            LOOP_PowerIntroMSLength = 0;
                            frm42NetCueEditor.setPowerIntroVisible(false);
                        }

                        LOOP_StartCue = Convert.ToInt64(rs[def_07_StartCue]);
                        LOOP_Intro = Convert.ToInt64(rs[def_07_Intro1]);
                        LOOP_LoopStart = Convert.ToInt64(rs[def_07_LoopStart]);
                        LOOP_LoopEnd = Convert.ToInt64(rs[def_07_LoopEnd]);
                        LOOP_SelStart = Convert.ToInt64(rs[def_07_HookStart]);
                        LOOP_SelEnd = Convert.ToInt64(rs[def_07_HookEnd]);

                        LOOP_File = GetTotalPath("D", ID);
                        LOOP_Title = rs[def_00_Title]?.ToString() ?? "";

                        LOOP_IntVolume = Convert.ToInt32(rs[def_00_Volume]);
                        LOOP_Volume = SetVolume(LOOP_IntVolume);

                        correctEndCue = Convert.ToInt64(rs[def_07_EndCue]);
                        if (correctEndCue < 0) correctEndCue = 0;

                        LOOP_Total = msLength;
                        LOOP_Length = msLength;

                        if (LOOP_Length > 0)
                        {
                            LOOP_TrackEnd = LOOP_Length - correctEndCue;
                        }
                        else
                        {
                            LOOP_TrackEnd = LOOP_Total;
                        }

                        LOOP_Outro = LOOP_TrackEnd - Convert.ToInt64(rs[def_07_NextCue]);
                        LOOP_FadeOutCue = LOOP_TrackEnd - Convert.ToInt64(rs[def_07_FadeCue]);
                        LOOP_FadeOut = LOOP_TrackEnd - LOOP_FadeOutCue;
                        
                        break;

                    case "mp3":
                        LOOP_PowerIntroID = 0;
                        LOOP_PowerIntroMSLength = 0;
                        LOOP_PowerIntroPos = 0;
                        LOOP_PowerIntroDuck = 0;
                        LOOP_PowerIntroTitle = "";

                        frm42NetCueEditor.setPowerIntroVisible(false);

                        LOOP_StartCue = 0;
                        LOOP_Intro = 0;
                        LOOP_LoopStart = 0;
                        LOOP_LoopEnd = 0;
                        LOOP_SelStart = 0;
                        LOOP_SelEnd = 0;

                        LOOP_File = fileName;
                        LOOP_Title = "";

                        LOOP_IntVolume = 0;
                        LOOP_Volume = SetVolume(LOOP_IntVolume);

                        LOOP_Total = msLength;
                        LOOP_Length = LOOP_Total;
                        LOOP_TrackEnd = LOOP_Total;

                        LOOP_Outro = 0;
                        LOOP_FadeOutCue = 0;
                        LOOP_FadeOut = LOOP_TrackEnd - LOOP_FadeOutCue;
                        
                        break;

                    case "signal":
                        thisIDField = def_00_ID;
                        cmd.CommandText = $"SELECT * FROM {defTblJingle} WHERE {thisIDField} = @ID";
                        cmd.Parameters.AddWithValue("@ID", ID);
                        
                        rs = cmd.ExecuteReader(CommandBehavior.SingleRow);
                        
                        if (!rs.HasRows)
                        {
                            rs.Close();
                            return false;
                        }

                        rs.Read();

                        LOOP_PowerIntroID = 0;
                        LOOP_PowerIntroMSLength = 0;
                        LOOP_PowerIntroPos = 0;
                        LOOP_PowerIntroDuck = 0;
                        LOOP_PowerIntroTitle = "";

                        frm42NetCueEditor.setPowerIntroVisible(false);

                        LOOP_StartCue = 0;
                        LOOP_Intro = Convert.ToInt64(rs[def_07_Intro1]);
                        LOOP_LoopStart = 0;
                        LOOP_LoopEnd = 0;
                        LOOP_SelStart = 0;
                        LOOP_SelEnd = 0;

                        LOOP_File = GetTotalPath("S", ID);
                        LOOP_Title = rs[def_00_Title]?.ToString() ?? "";

                        LOOP_IntVolume = Convert.ToInt32(rs[def_00_Volume]);
                        LOOP_Volume = SetVolume(LOOP_IntVolume);

                        LOOP_Total = msLength;
                        LOOP_Length = msLength;

                        if (LOOP_Length > 0)
                        {
                            LOOP_TrackEnd = LOOP_Length;
                        }
                        else
                        {
                            LOOP_TrackEnd = LOOP_Total;
                        }

                        LOOP_Outro = LOOP_TrackEnd - Convert.ToInt64(rs[def_07_NextCue]);
                        LOOP_FadeOutCue = LOOP_TrackEnd - Convert.ToInt64(rs[def_07_FadeCue]);
                        LOOP_FadeOut = LOOP_TrackEnd - LOOP_FadeOutCue;
                        
                        break;

                    case "voice":
                        thisIDField = def_00_ID;
                        cmd.CommandText = $"SELECT * FROM {defTblVoice} WHERE {thisIDField} = @ID";
                        cmd.Parameters.AddWithValue("@ID", ID);
                        
                        rs = cmd.ExecuteReader(CommandBehavior.SingleRow);
                        
                        if (!rs.HasRows)
                        {
                            rs.Close();
                            return false;
                        }

                        rs.Read();

                        LOOP_PowerIntroID = 0;
                        LOOP_PowerIntroMSLength = 0;
                        LOOP_PowerIntroPos = 0;
                        LOOP_PowerIntroDuck = 0;
                        LOOP_PowerIntroTitle = "";

                        frm42NetCueEditor.setPowerIntroVisible(false);

                        LOOP_StartCue = 0;
                        LOOP_Intro = 0;
                        LOOP_LoopStart = 0;
                        LOOP_LoopEnd = 0;
                        LOOP_SelStart = 0;
                        LOOP_SelEnd = 0;

                        LOOP_File = GetTotalPath("V", ID);
                        LOOP_Title = rs[def_00_Title]?.ToString() ?? "";

                        LOOP_IntVolume = Convert.ToInt32(rs[def_00_Volume]);
                        LOOP_Volume = SetVolume(LOOP_IntVolume);

                        LOOP_Total = msLength;
                        LOOP_Length = LOOP_Total;
                        LOOP_TrackEnd = LOOP_Total;

                        LOOP_Outro = LOOP_TrackEnd - 0;
                        LOOP_FadeOutCue = LOOP_TrackEnd - 0;
                        LOOP_FadeOut = LOOP_TrackEnd - 0;
                        
                        break;
                }

                if (rs != null)
                {
                    rs.Close();
                }

                return true;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"openLoop: {ex.Message}");
                CloseConnection("songs", false);
                return false;
            }
        }

        public static void setLoopValuesBackToMetaData_Songs()
        {
            try
            {
                frm42MetaData frm = frm42MetaData.Instance;

                frm.txtMetaData_07_StartCue.Tag = LOOP_StartCue;
                frm.txtMetaData_07_StartCue.Text = GetShortMSTime(LOOP_StartCue / 1000);

                frm.txtMetaData_07_Intro1.Tag = LOOP_Intro;
                frm.txtMetaData_07_Intro1.Text = GetShortMSTime(LOOP_Intro / 1000);

                if (LOOP_TrackEnd <= LOOP_Outro)
                {
                    frm.txtMetaData_07_NextCue.Tag = 1000;
                    frm.txtMetaData_07_NextCue.Text = GetShortMSTime(1000 / 1000);
                }
                else
                {
                    frm.txtMetaData_07_NextCue.Tag = LOOP_TrackEnd - LOOP_Outro;
                    frm.txtMetaData_07_NextCue.Text = GetShortMSTime((LOOP_TrackEnd - LOOP_Outro) / 1000);
                }

                if (LOOP_TrackEnd <= LOOP_FadeOutCue)
                {
                    frm.txtMetaData_07_FadeCue.Tag = 0;
                    frm.txtMetaData_07_FadeCue.Text = GetShortMSTime(1000 / 1000);
                }
                else
                {
                    frm.txtMetaData_07_FadeCue.Tag = LOOP_TrackEnd - LOOP_FadeOutCue;
                    frm.txtMetaData_07_FadeCue.Text = GetShortMSTime((LOOP_TrackEnd - LOOP_FadeOutCue) / 1000);
                }

                frm.txtMetaData_07_LoopStart.Tag = LOOP_LoopStart;
                frm.txtMetaData_07_LoopStart.Text = GetShortMSTime(LOOP_LoopStart / 1000);

                frm.txtMetaData_07_LoopEnd.Tag = LOOP_LoopEnd;
                frm.txtMetaData_07_LoopEnd.Text = GetShortMSTime(LOOP_LoopEnd / 1000);

                frm.txtMetaData_07_HookStart.Tag = LOOP_SelStart;
                frm.txtMetaData_07_HookStart.Text = LOOP_SelStart.ToString();

                frm.txtMetaData_07_HookEnd.Tag = LOOP_SelEnd;
                frm.txtMetaData_07_HookEnd.Text = GetShortMSTime(LOOP_SelEnd / 1000);

                frm.txtMetaData_07_EndCue.Tag = LOOP_Total - LOOP_TrackEnd;
                frm.txtMetaData_07_EndCue.Text = GetShortMSTime((LOOP_Total - LOOP_TrackEnd) / 1000);

                frm.txtMetaData_07_TotalLength.Tag = LOOP_Total;
                frm.txtMetaData_07_TotalLength.Text = GetShortMSTime(LOOP_Total / 1000);

                frm.txtMetaData_07_Volume.Tag = LOOP_IntVolume;
                frm.txtMetaData_07_Volume.Text = LOOP_IntVolume.ToString();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("EDITOR-ERR", $"setLoopValuesBackToMetaData_Songs: {ex.Message}");
            }
        }

        public static void setLoopValuesBackToMetaData_Jingles()
        {
            try
            {
                frm42MetaData frm = frm42MetaData.Instance;

                frm.txtMetaData_07_Intro1.Tag = LOOP_Intro;
                frm.txtMetaData_07_Intro1.Text = GetShortMSTime(LOOP_Intro / 1000);

                if (LOOP_TrackEnd <= LOOP_Outro)
                {
                    frm.txtMetaData_07_NextCue.Tag = 1000;
                    frm.txtMetaData_07_NextCue.Text = GetShortMSTime(1000 / 1000);
                }
                else
                {
                    frm.txtMetaData_07_NextCue.Tag = LOOP_TrackEnd - LOOP_Outro;
                    frm.txtMetaData_07_NextCue.Text = GetShortMSTime((LOOP_TrackEnd - LOOP_Outro) / 1000);
                }

                if (LOOP_TrackEnd <= LOOP_FadeOutCue)
                {
                    frm.txtMetaData_07_FadeCue.Tag = 
