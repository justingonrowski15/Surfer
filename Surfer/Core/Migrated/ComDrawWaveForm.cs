
using System;
using System.IO;
using System.Windows.Forms;
using Microsoft.Data.SqlClient;
using Un4seen.Bass;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDrawWaveForm
    {
        public static long WF_WIDTH_ = 0;

        // scan the peaks
        public static void CreateWaveFormPeakFile(string FileName, object pgbar)
        {
            try
            {
                long cpos = 0;
                long[] peak = new long[3];
                long Level = 0;
                long pos = 0;
                long[] wrBuf = null;
                long msLength = 0;
                int drawHandle = 0;
                int iFile = 0;
                string extension = string.Empty;
                string peakFile = string.Empty;
                long sBpp = 0;

                Application.DoEvents();
                
                extension = FileName.Substring(FileName.Length - 4);
                peakFile = FileName.Replace(extension, ".42p");

                // Call BASS_SetDevice(defSndCrdPFL)
                drawHandle = Bass.BASS_StreamCreateFile(FileName, 0, 0, BASSFlag.BASS_STREAM_DECODE);

                msLength = Bass.BASS_ChannelGetLength(drawHandle, BASSMode.BASS_POS_BYTE);

                // larger than 15 mins
                if (msLength > 158768640)
                {
                    Bass.BASS_StreamFree(drawHandle);
                    return;
                }
                else if (msLength <= 0)
                {
                    Bass.BASS_StreamFree(drawHandle);
                    ErrorLogWrite("Common-ERR", "CreateWaveFormPeakFile: none file " + FileName);
                    return;
                }

                Application.DoEvents();

                sBpp = msLength / WF_WIDTH_;

                // pgbar.value = 0
                // pgbar.max = WF_WIDTH_
                // pgbar.min = 0
                // pgbar.Visible = True

                while (pos > -1)
                {
                    Level = Bass.BASS_ChannelGetLevel(drawHandle); // scan peaks
                    pos = Bass.BASS_ChannelGetPosition(drawHandle, BASSMode.BASS_POS_BYTE) / sBpp;
                    Array.Resize(ref wrBuf, (int)pos + 1);

                    if (peak[0] < LoWord(Level))
                    {
                        peak[0] = LoWord(Level); // set left peak
                    }
                    // If (peak(1) < HiWord(Level)) Then peak(1) = HiWord(Level) ' set right peak

                    if (Bass.BASS_ChannelIsActive(drawHandle) == BASSActive.BASS_ACTIVE_STOPPED)
                    {
                        pos = -1; // reached the end
                    }
                    else
                    {
                        pos = Bass.BASS_ChannelGetPosition(drawHandle, BASSMode.BASS_POS_BYTE) / sBpp;
                    }

                    if (pos > cpos)
                    {
                        wrBuf[pos] = peak[0];
                        // If pos < pgbar.max Then pgbar.value = pos
                        if (pos >= WF_WIDTH_)
                        {
                            break; // gone off end of display
                        }
                        cpos = pos;
                        peak[0] = 0;
                        // peak(1) = 0
                    }

                    Application.DoEvents();
                }

                // pgbar.Visible = False

                if (File.Exists(peakFile))
                {
                    removeFileAttr(peakFile);
                    File.Delete(peakFile);
                }

                using (FileStream fs = new FileStream(peakFile, FileMode.Create, FileAccess.Write))
                using (BinaryWriter writer = new BinaryWriter(fs))
                {
                    foreach (long value in wrBuf)
                    {
                        writer.Write(value);
                    }
                }

                Bass.BASS_StreamFree(drawHandle); // free the decoder
            }
            catch (Exception ex)
            {
                ErrorLogWrite("Common-ERR", "CreateWaveFormPeakFile: " + ex.Message + "  " + ex.StackTrace + "  " + FileName);
                // pgbar.Visible = False
                // Call BASS_StreamFree(drawHandle)
            }
        }

        private static long LoWord(long value)
        {
            return value & 0xFFFF;
        }

        private static long HiWord(long value)
        {
            return (value >> 16) & 0xFFFF;
        }

        private static void ErrorLogWrite(string category, string message)
        {
            // Placeholder for error logging implementation
        }

        private static void removeFileAttr(string filePath)
        {
            if (File.Exists(filePath))
            {
                File.SetAttributes(filePath, FileAttributes.Normal);
            }
        }

        private static bool sFileExist(string filePath)
        {
            return File.Exists(filePath);
        }
    }
}

