
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComCueEditor_OwnEditor
    {
        public static bool openLoopFromSoundBrowser(long mslength)
        {
            try
            {
                string powerIntroFile;

                GlobalVariables.LOOP_Total = mslength;

                if (GlobalVariables.whichCue == "song")
                {
                    GlobalVariables.LOOP_PowerIntroID = GlobalVariables.ssPowerIntroID;
                    GlobalVariables.LOOP_PowerIntroPos = GlobalVariables.ssPowerIntroPosition;
                    GlobalVariables.LOOP_PowerIntroDuck = GlobalVariables.ssPowerIntroDuck;
                    GlobalVariables.LOOP_PowerIntroTitle = GlobalVariables.ssPowerIntroTitle;

                    if (GlobalVariables.LOOP_PowerIntroID > 0)
                    {
                        powerIntroFile = FileHelpers.GetTotalPath("S", GlobalVariables.LOOP_PowerIntroID);
                        if (FileHelpers.sFileExist(powerIntroFile) == true)
                        {
                            GlobalVariables.LOOP_PowerIntroMSLength = AudioHelpers.GetSoundMSLength(powerIntroFile);
                            UIHelpers.setPowerIntroVisible(true);
                        }
                        else
                        {
                            GlobalVariables.LOOP_PowerIntroMSLength = 0;
                            UIHelpers.setPowerIntroVisible(false);
                        }
                    }
                    else
                    {
                        GlobalVariables.LOOP_PowerIntroMSLength = 0;
                        UIHelpers.setPowerIntroVisible(false);
                    }

                    GlobalVariables.LOOP_StartCue = GlobalVariables.ssStartcue;
                    GlobalVariables.LOOP_Intro = GlobalVariables.ssIntro1;
                    GlobalVariables.LOOP_LoopStart = GlobalVariables.ssLoopStart;
                    GlobalVariables.LOOP_LoopEnd = GlobalVariables.ssLoopEnd;
                    GlobalVariables.LOOP_SelStart = GlobalVariables.ssSelStart;
                    GlobalVariables.LOOP_SelEnd = GlobalVariables.ssSelEnd;

                    GlobalVariables.LOOP_Length = GlobalVariables.ssMSlength;

                    GlobalVariables.LOOP_File = GlobalVariables.ssFileName;
                    GlobalVariables.LOOP_Title = GlobalVariables.ssTitle;

                    GlobalVariables.LOOP_IntVolume = GlobalVariables.ssDtIntVolume;
                    GlobalVariables.LOOP_Volume = GlobalVariables.ssDtVolume;

                    if (GlobalVariables.LOOP_Length > 0)
                    {
                        // existing length
                        GlobalVariables.LOOP_TrackEnd = GlobalVariables.LOOP_Length - GlobalVariables.ssEndCue;
                    }
                    else
                    {
                        // new track
                        GlobalVariables.LOOP_TrackEnd = GlobalVariables.LOOP_Total;
                    }

                    GlobalVariables.LOOP_Outro = GlobalVariables.LOOP_TrackEnd - GlobalVariables.ssNextCue;
                    GlobalVariables.LOOP_FadeOutCue = GlobalVariables.LOOP_TrackEnd - GlobalVariables.ssFadeCue;
                    GlobalVariables.LOOP_FadeOut = GlobalVariables.LOOP_TrackEnd - GlobalVariables.LOOP_FadeOutCue;
                }
                else if (GlobalVariables.whichCue == "signal")
                {
                    GlobalVariables.LOOP_PowerIntroID = 0;
                    GlobalVariables.LOOP_PowerIntroMSLength = 0;
                    GlobalVariables.LOOP_PowerIntroPos = 0;
                    GlobalVariables.LOOP_PowerIntroDuck = 0;
                    GlobalVariables.LOOP_PowerIntroTitle = "";

                    UIHelpers.setPowerIntroVisible(false);

                    GlobalVariables.LOOP_StartCue = 0;
                    GlobalVariables.LOOP_Intro = GlobalVariables.ssignalIntro;
                    GlobalVariables.LOOP_LoopStart = 0;
                    GlobalVariables.LOOP_LoopEnd = 0;
                    GlobalVariables.LOOP_SelStart = 0;
                    GlobalVariables.LOOP_SelEnd = 0;
                    GlobalVariables.LOOP_Length = GlobalVariables.ssignalMSlength;

                    GlobalVariables.LOOP_File = GlobalVariables.ssignalFileName;
                    GlobalVariables.LOOP_Title = GlobalVariables.ssignalTitle;

                    GlobalVariables.LOOP_IntVolume = GlobalVariables.ssignalDtIntVolume;
                    GlobalVariables.LOOP_Volume = GlobalVariables.ssignalDtVolume;

                    if (GlobalVariables.LOOP_Length > 0)
                    {
                        // existing length
                        GlobalVariables.LOOP_TrackEnd = GlobalVariables.LOOP_Length;
                    }
                    else
                    {
                        // new track
                        GlobalVariables.LOOP_TrackEnd = GlobalVariables.LOOP_Total;
                    }

                    GlobalVariables.LOOP_Outro = GlobalVariables.LOOP_TrackEnd - GlobalVariables.ssignalNextCue;
                    GlobalVariables.LOOP_FadeOutCue = GlobalVariables.LOOP_TrackEnd - GlobalVariables.ssignalFadeCue;
                    GlobalVariables.LOOP_FadeOut = GlobalVariables.LOOP_TrackEnd - GlobalVariables.LOOP_FadeOutCue;
                }

                return true;
            }
            catch (Exception ex)
            {
                ErrorHelpers.ErrorLogWrite("EDIT-ERR", $"openLoopFromSoundBrowser: {ex.Message}");
                return false;
            }
        }
    }
}

