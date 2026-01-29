
using System;
using System.IO;
using Microsoft.Data.SqlClient;
using Un4seen.Bass;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDrawWaveFormOld
    {
        public static long WF_WIDTH_;

        // scan the peaks
        public static void CreateWaveFormPeakFile(string FileName, object pgbar)
        {
            int cpos = 0;
            int[] peak = new int[3];
            int Level = 0;
            int pos = 0;
            int[] wrBuf = null;
            long msLength = 0;
            int drawHandle = 0;
            string iFile = string.Empty;
            string extension = string.Empty;
            string peakFile = string.Empty;
            long sBpp = 0;

            try
            {
                System.Windows.Forms.Application.DoEvents();
                extension = FileName.Substring(FileName.Length - 4);

                peakFile = FileName.Replace(extension, ".42p");

                // Call BASS_SetDevice(defSndCrdPFL)
                drawHandle = Bass.BASS_StreamCreateFile(FileName, 0, 0, BASSFlag.BASS_STREAM_DECODE);

                msLength = Bass.BASS_ChannelGetLength(drawHandle);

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

                System.Windows.Forms.Application.DoEvents();

                sBpp = msLength / WF_WIDTH_;

                // pgbar business logic would be extracted here if needed
                // pgbar.value = 0;
                // pgbar.max = WF_WIDTH_;
                // pgbar.min = 0;
                // pgbar.Visible = True;

                while (pos > -1)
                {
                    Level = Bass.BASS_ChannelGetLevel(drawHandle); // scan peaks
                    pos = (int)(Bass.BASS_ChannelGetPosition(drawHandle) / sBpp);
                    Array.Resize(ref wrBuf, pos + 1);

                    if (peak[0] < Utils.LowWord32(Level)) peak[0] = Utils.LowWord32(Level); // set left peak

                    if (Bass.BASS_ChannelIsActive(drawHandle) == 0)
                    {
                        pos = -1; // reached the end
                    }
                    else
                    {
                        pos = (int)(Bass.BASS_ChannelGetPosition(drawHandle) / sBpp);
                    }

                    if (pos > cpos)
                    {
                        wrBuf[pos] = peak[0];
                        // if (pos < pgbar.max) pgbar.value = pos;
                        if (pos >= WF_WIDTH_) break; // gone off end of display
                        cpos = pos;
                        peak[0] = 0;
                    }

                    System.Windows.Forms.Application.DoEvents();
                }

                // pgbar.Visible = False;

                if (File.Exists(peakFile))
                {
                    removeFileAttr(peakFile);
                    File.Delete(peakFile);
                }

                using (FileStream fs = new FileStream(peakFile, FileMode.Create, FileAccess.Write))
                using (BinaryWriter bw = new BinaryWriter(fs))
                {
                    foreach (int value in wrBuf)
                    {
                        bw.Write(value);
                    }
                }

                Bass.BASS_StreamFree(drawHandle); // free the decoder
            }
            catch (Exception ex)
            {
                ErrorLogWrite("Common-ERR", $"CreateWaveFormPeakFile: {ex.Message}  {extension} {FileName}");
                // pgbar.Visible = False;
                Bass.BASS_StreamFree(drawHandle);
            }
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
    }

    public static class Utils
    {
        public static int LowWord32(int value)
        {
            return value & 0xFFFF;
        }

        public static int HiWord32(int value)
        {
            return (value >> 16) & 0xFFFF;
        }
    }
}

