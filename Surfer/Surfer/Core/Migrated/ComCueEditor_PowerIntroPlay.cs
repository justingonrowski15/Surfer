
using System;
using Microsoft.Data.SqlClient;
using Un4seen.Bass;

namespace Surfer.Core.LegacyLogic
{
    public static class modComCueEditor_PowerIntroPlay
    {
        public static int powerIntroHandle = 0;

        public static void playPowerIntro(long ID, double startCue)
        {
            try
            {
                string playFile;
                int volume = 0;

                if (Bass.BASS_ChannelIsActive(powerIntroHandle) != BASSActive.BASS_ACTIVE_STOPPED)
                {
                    Bass.BASS_ChannelStop(powerIntroHandle);
                    Bass.BASS_StreamFree(powerIntroHandle);
                    powerIntroHandle = 0;
                }

                playFile = GlobalFunctions.GetTotalPath("S", ID);

                Bass.BASS_SetDevice(GlobalVariables.defSndCrdPFL);
                powerIntroHandle = Bass.BASS_StreamCreateFile(playFile, 0, 0, BASSFlag.BASS_STREAM_AUTOFREE);
                Bass.BASS_ChannelUpdate(powerIntroHandle, 2000);
                Bass.BASS_ChannelSetAttribute(powerIntroHandle, BASSAttribute.BASS_ATTRIB_VOL, GlobalFunctions.SetVolume(volume) / 100f);

                if (startCue > 0)
                {
                    Bass.BASS_ChannelSetPosition(powerIntroHandle, Bass.BASS_ChannelSeconds2Bytes(powerIntroHandle, startCue), BASSMode.BASS_POS_BYTE);
                }

                if (Bass.BASS_ChannelPlay(powerIntroHandle, false) == false)
                {
                    System.Windows.Forms.MessageBox.Show(
                        "A hanganyagot nem sikerül lejátszani, mert nem található!" + Environment.NewLine + playFile,
                        GlobalVariables.defApplicationName,
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Error);
                }
                else
                {
                    frm42NetCueEditor.Instance.powerIntroOn = true;
                }
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("ERR", "playPowerIntro: " + ex.Message);
            }
        }

        public static void offPowerIntro()
        {
            try
            {
                if (Bass.BASS_ChannelIsActive(powerIntroHandle) != BASSActive.BASS_ACTIVE_STOPPED)
                {
                    Bass.BASS_ChannelStop(powerIntroHandle);
                    Bass.BASS_StreamFree(powerIntroHandle);
                    powerIntroHandle = 0;
                }

                frm42NetCueEditor.Instance.powerIntroOn = false;
            }
            catch (Exception ex)
            {
                ErrorHandling.ErrorLogWrite("ERR", "offPowerIntro: " + ex.Message);
            }
        }
    }
}

