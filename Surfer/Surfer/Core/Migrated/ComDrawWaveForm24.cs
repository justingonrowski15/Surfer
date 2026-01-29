
using System;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDrawWaveForm24
    {
        public static long WF_WIDTH_;

        // scan the peaks
        public static void CreateWaveFormPeakFile(string FileName, object pgbar)
        {
            int iFile = 0;
            long drawHandle = 0;
            
            try
            {
                long cpos = 0;
                long[] peak = new long[3];
                long Level = 0;
                long pos = 0;
                long[] wrBuf = null;
                long msLength = 0;
                string extension = string.Empty;
                string peakFile = string.Empty;
                long sBpp = 0;

                System.Windows.Forms.Application.DoEvents();
                extension = FileName.Substring(FileName.Length - 4);

                peakFile = FileName.Replace(extension, ".42p");

                // Call BASS_SetDevice(defSndCrdPFL)
                drawHandle = BASS_StreamCreateFile(false, FileName, 0, 0, BASS_STREAM_DECODE);

                msLength = BASS_ChannelGetLength(drawHandle, BASS_POS_BYTE);

                // larger than 15 mins
                // If msLength > 158768640 Then
                //     Call BASS_StreamFree(drawHandle)
                //     Exit Sub
                // Else

                if (msLength <= 0)
                {
                    BASS_StreamFree(drawHandle);
                    ErrorLogWrite("Common-ERR", "CreateWaveFormPeakFile: none file " + FileName);
                    return;
                }

                System.Windows.Forms.Application.DoEvents();

                sBpp = msLength / WF_WIDTH_;

                dynamic pgbarDynamic = pgbar;
                pgbarDynamic.value = 0;
                pgbarDynamic.max = WF_WIDTH_;
                pgbarDynamic.min = 0;
                pgbarDynamic.Visible = true;

                while (pos > -1)
                {
                    Level = BASS_ChannelGetLevel(drawHandle); // scan peaks
                    pos = BASS_ChannelGetPosition(drawHandle, BASS_POS_BYTE) / sBpp;
                    Array.Resize(ref wrBuf, (int)pos + 1);

                    if (peak[0] < LoWord(Level))
                        peak[0] = LoWord(Level); // set left peak
                    // If (peak(1) < HiWord(Level)) Then peak(1) = HiWord(Level) ' set right peak

                    if (BASS_ChannelIsActive(drawHandle) == 0)
                    {
                        pos = -1; // reached the end
                    }
                    else
                    {
                        pos = BASS_ChannelGetPosition(drawHandle, BASS_POS_BYTE) / sBpp;
                    }

                    if (pos > cpos)
                    {
                        wrBuf[pos] = peak[0];
                        if (pos < pgbarDynamic.max)
                            pgbarDynamic.value = pos;
                        if (pos >= WF_WIDTH_)
                            break; // gone off end of display
                        cpos = pos;
                        peak[0] = 0;
                        // peak(1) = 0
                    }

                    System.Windows.Forms.Application.DoEvents();
                }

                pgbarDynamic.Visible = false;

                if (sFileExist2(peakFile) == true)
                {
                    removeFileAttr(peakFile);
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

                BASS_StreamFree(drawHandle); // free the decoder
            }
            catch (Exception ex)
            {
                ErrorLogWrite("Common-ERR", $"CreateWaveFormPeakFile: {ex.Message}  {extension} {FileName}");
                dynamic pgbarDynamic = pgbar;
                pgbarDynamic.Visible = false;
                BASS_StreamFree(drawHandle);
            }
        }

        // BASS API interop declarations
        private const int BASS_STREAM_DECODE = 0x200000;
        private const int BASS_POS_BYTE = 0;

        [DllImport("bass.dll", CharSet = CharSet.Unicode)]
        private static extern long BASS_StreamCreateFile(bool mem, string file, long offset, long length, int flags);

        [DllImport("bass.dll")]
        private static extern long BASS_ChannelGetLength(long handle, int mode);

        [DllImport("bass.dll")]
        private static extern long BASS_ChannelGetLevel(long handle);

        [DllImport("bass.dll")]
        private static extern long BASS_ChannelGetPosition(long handle, int mode);

        [DllImport("bass.dll")]
        private static extern int BASS_ChannelIsActive(long handle);

        [DllImport("bass.dll")]
        private static extern bool BASS_StreamFree(long handle);

        private static long LoWord(long value)
        {
            return value & 0xFFFF;
        }

        private static long HiWord(long value)
        {
            return (value >> 16) & 0xFFFF;
        }

        // Placeholder methods - implement these based on your actual logic
        private static void ErrorLogWrite(string category, string message)
        {
            // Implementation needed
        }

        private static bool sFileExist2(string path)
        {
            return File.Exists(path);
        }

        private static void removeFileAttr(string path)
        {
            if (File.Exists(path))
            {
                File.SetAttributes(path, FileAttributes.Normal);
            }
        }
    }
}

