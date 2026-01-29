
using System;
using System.IO;
using System.Linq;
using Microsoft.Data.SqlClient;
using Un4seen.Bass;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDrawWaveForm2
    {
        public static long WF_WIDTH_;

        public static void CreateWaveFormPeakFile(string FileName, object pgbar)
        {
            int drawHandle = 0;
            try
            {
                long cpos = 0;
                long[] peak = new long[3];
                long Level = 0;
                long pos = 0;
                long[] wrBuf = null;
                long msLength = 0;
                string iFile = string.Empty;
                string extension = string.Empty;
                string peakFile = string.Empty;
                long sBpp = 0;

                System.Windows.Forms.Application.DoEvents();
                extension = FileName.Substring(FileName.Length - 4);

                peakFile = FileName.Replace(extension, ".42p");

                drawHandle = Bass.BASS_StreamCreateFile(FileName, 0, 0, BASSFlag.BASS_STREAM_DECODE);
                msLength = Bass.BASS_ChannelGetLength(drawHandle);

                // larger than 15 mins
                if (msLength > 158768640)
                {
                    Bass.BASS_StreamFree(drawHandle);
                    return;
                }

                System.Windows.Forms.Application.DoEvents();

                sBpp = msLength / WF_WIDTH_;

                // pgbar.value = 0
                // pgbar.max = WF_WIDTH_
                // pgbar.min = 0
                // pgbar.Visible = True

                do
                {
                    Level = Bass.BASS_ChannelGetLevel(drawHandle); // scan peaks
                    pos = Bass.BASS_ChannelGetPosition(drawHandle) / sBpp;

                    Array.Resize(ref wrBuf, (int)pos + 1);

                    if (peak[0] < Utils.LowWord32(Level))
                        peak[0] = Utils.LowWord32(Level); // set left peak

                    if (Bass.BASS_ChannelIsActive(drawHandle) == 0)
                    {
                        pos = -1; // reached the end
                    }
                    else
                    {
                        pos = Bass.BASS_ChannelGetPosition(drawHandle) / sBpp;
                    }

                    if (pos > cpos)
                    {
                        wrBuf[pos] = peak[0];
                        // If pos < pgbar.max Then pgbar.value = pos
                        if (pos >= WF_WIDTH_)
                            break; // gone off end of display
                        cpos = pos;
                        peak[0] = 0;
                    }

                    System.Windows.Forms.Application.DoEvents();
                }
                while (pos > -1);

                // pgbar.Visible = False

                if (File.Exists(peakFile))
                {
                    File.SetAttributes(peakFile, FileAttributes.Normal);
                    File.Delete(peakFile);
                }

                using (FileStream fs = new FileStream(peakFile, FileMode.Create, FileAccess.Write))
                using (BinaryWriter writer = new BinaryWriter(fs))
                {
                    foreach (long val in wrBuf)
                    {
                        writer.Write(val);
                    }
                }

                Bass.BASS_StreamFree(drawHandle); // free the decoder
            }
            catch (Exception ex)
            {
                ErrorLogWrite("Common-ERR", $"CreateWaveFormPeakFile: {ex.Message}  {FileName}");
                // pgbar.Visible = False
                if (drawHandle != 0)
                {
                    Bass.BASS_StreamFree(drawHandle);
                }
            }
        }

        private static void ErrorLogWrite(string category, string message)
        {
            // Placeholder implementation
        }
    }

    internal static class Utils
    {
        public static int LowWord32(long value)
        {
            return (int)(value & 0xFFFF);
        }
    }
}

