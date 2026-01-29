```csharp
using System;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modFadeEditor_Common_DrawWaveForm
    {
        [DllImport("gdi32.dll")]
        private static extern bool MoveToEx(IntPtr hdc, int x, int y, IntPtr lpPoint);

        [DllImport("gdi32.dll")]
        private static extern bool LineTo(IntPtr hdc, int x, int y);

        private static int[] writeBuf;

        private static int[] PFL1_readBuf;
        private static int[] PFL2_readBuf;
        private static int[] PFL3_readBuf;

        private static int[] PFLSignal_01_ReadBuf;
        private static int[] PFLSignal_02_ReadBuf;
        private static int[] PFLSignal_03_ReadBuf;
        private static int[] PFLSignal_04_ReadBuf;
        private static int[] PFLSignal_05_ReadBuf;
        private static int[] PFLSignal_06_ReadBuf;
        private static int[] PFLSignal_07_ReadBuf;
        private static int[] PFLSignal_08_ReadBuf;
        private static int[] PFLSignal_09_ReadBuf;
        private static int[] PFLSignal_10_ReadBuf;
        private static int[] PFLSignal_11_ReadBuf;
        private static int[] PFLSignal_12_ReadBuf;
        private static int[] PFLSignal_13_ReadBuf;
        private static int[] PFLSignal_14_ReadBuf;
        private static int[] PFLSignal_15_ReadBuf;
        private static int[] PFLSignal_16_ReadBuf;
        private static int[] PFLSignal_17_ReadBuf;
        private static int[] PFLSignal_18_ReadBuf;
        private static int[] PFLSignal_19_ReadBuf;
        private static int[] PFLSignal_20_ReadBuf;
        private static int[] PFLSignal_21_ReadBuf;
        private static int[] PFLSignal_22_ReadBuf;
        private static int[] PFLSignal_23_ReadBuf;
        private static int[] PFLSignal_24_ReadBuf;
        private static int[] PFLSignal_25_ReadBuf;
        private static int[] PFLSignal_26_ReadBuf;
        private static int[] PFLSignal_27_ReadBuf;
        private static int[] PFLSignal_28_ReadBuf;
        private static int[] PFLSignal_29_ReadBuf;
        private static int[] PFLSignal_30_ReadBuf;
        private static int[] PFLSignal_31_ReadBuf;
        private static int[] PFLSignal_32_ReadBuf;
        private static int[] PFLSignal_33_ReadBuf;
        private static int[] PFLSignal_34_ReadBuf;
        private static int[] PFLSignal_35_ReadBuf;
        private static int[] PFLSignal_36_ReadBuf;
        private static int[] PFLSignal_37_ReadBuf;
        private static int[] PFLSignal_38_ReadBuf;
        private static int[] PFLSignal_39_ReadBuf;
        private static int[] PFLSignal_40_ReadBuf;

        private static int[] PFL1CLX_readBuf;
        private static int[] PFL2CLX_readBuf;
        private static int[] PFL3CLX_readBuf;

        private static int[] PFLInfo_readBuf;

        private static int[] bpp = new int[4];
        private static int[] bpp_signal = new int[41];

        public static int chan;
        private static int[] PFL_drawHandle = new int[4];
        private static int[] PFL_drawHandle_Signal = new int[41];
        private static string[] WF_flagItem = new string[4];

        private static double wDividerPFLInfo;

        public static void readBuffArrays()
        {
            try
            {
                Array.Resize(ref PFL1_readBuf, WF_WIDTH_ + 1);
                Array.Resize(ref PFL2_readBuf, WF_WIDTH_ + 1);
                Array.Resize(ref PFL3_readBuf, WF_WIDTH_ + 1);

                PFLSignal_01_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_02_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_03_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_04_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_05_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_06_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_07_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_08_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_09_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_10_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_11_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_12_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_13_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_14_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_15_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_16_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_17_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_18_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_19_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_20_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_21_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_22_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_23_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_24_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_25_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_26_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_27_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_28_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_29_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_30_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_31_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_32_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_33_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_34_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_35_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_36_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_37_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_38_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_39_ReadBuf = new int[WF_WIDTH_ + 1];
                PFLSignal_40_ReadBuf = new int[WF_WIDTH_ + 1];

                Array.Resize(ref PFLInfo_readBuf, WF_WIDTH_ + 1);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", $"readBuffArrays: {ex.Message}");
            }
        }

        public static void redPFL2Readbuf()
        {
            try
            {
                Array.Resize(ref PFL2CLX_readBuf, 2);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", $"redPFL2Readbuf: {ex.Message}");
            }
        }

        public static void setWaveFormFlagItem(int track, string flagItem)
        {
            try
            {
                WF_flagItem[track] = flagItem;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", $"setWaveFormFlagItem: {ex.Message}");
            }
        }

        public static string getWaveFormFlagItem(int track)
        {
            try
            {
                return WF_flagItem[track];
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", $"getWaveFormFlagItem: {ex.Message}");
                return string.Empty;
            }
        }

        public static int setWaveFormColor_Active(string flagItem)
        {
            try
            {
                switch (flagItem)
                {
                    case "D":
                        return 0xFF;
                    case "S":
                        return 0xFFFF00;
                    case "C":
                        return 0xFFFF00;
                    case "R":
                        return 0x80FF;
                    case "M":
                        return 16744448;
                    case "V":
                        return 0x00FF00;
                    case "N":
                        return 0x00FF00;
                    default:
                        return 0;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", $"setWaveFormColor_Active: {ex.Message}");
                return 0;
            }
        }

        public static int setWaveFormColor_nonActive(string flagItem)
        {
            try
            {
                switch (flagItem)
                {
                    case "D":
                        return 0x80;
                    case "S":
                        return 0xC0C0;
                    case "C":
                        return 0xC0C0;
                    case "R":
                        return 0x40C0;
                    case "M":
                        return 0x0000FF;
                    case "V":
                        return 0xC000;
                    case "N":
                        return 0xC000;
                    default:
                        return 0;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", $"setWaveFormColor_nonActive: {ex.Message}");
                return 0;
            }
        }

        public static void readPeekFile(int track, string peakFile)
        {
            try
            {
                byte[] buffer = File.ReadAllBytes(peakFile);
                int[] data = new int[buffer.Length / 4];
                Buffer.BlockCopy(buffer, 0, data, 0, buffer.Length);

                switch (track)
                {
                    case 1:
                        PFL1_readBuf = data;
                        break;
                    case 2:
                        PFL2_readBuf = data;
                        break;
                    case 3:
                        PFL3_readBuf = data;
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", $"readPeekFile: {ex.Message}");
            }
        }

        public static void readPeekFileSignal(int index, string peakFile)
        {
            try
            {
                byte[] buffer = File.ReadAllBytes(peakFile);
                int[] data = new int[buffer.Length / 4];
                Buffer.BlockCopy(buffer, 0, data, 0, buffer.Length);

                switch (index)
                {
                    case 1: PFLSignal_01_ReadBuf = data; break;
                    case 2: PFLSignal_02_ReadBuf = data; break;
                    case 3: PFLSignal_03_ReadBuf = data; break;
                    case 4: PFLSignal_04_ReadBuf = data; break;
                    case 5: PFLSignal_05_ReadBuf = data; break;
                    case 6: PFLSignal_06_ReadBuf = data; break;
                    case 7: PFLSignal_07_ReadBuf = data; break;
                    case 8: PFLSignal_08_ReadBuf = data; break;
                    case 9: PFLSignal_09_ReadBuf = data; break;
                    case 10: PFLSignal_10_ReadBuf = data; break;
                    case 11: PFLSignal_11_ReadBuf = data; break;
                    case 12: PFLSignal_12_ReadBuf = data; break;
                    case 13: PFLSignal_13_ReadBuf = data; break;
                    case 14: PFLSignal_14_ReadBuf = data; break;
                    case 15: PFLSignal_15_ReadBuf = data; break;
                    case 16: PFLSignal_16_ReadBuf = data; break;
                    case 17: PFLSignal_17_ReadBuf = data; break;
                    case 18: PFLSignal_18_ReadBuf = data; break;
                    case 19: PFLSignal_19_ReadBuf = data; break;
                    case 20: PFLSignal_20_ReadBuf = data; break;
                    case 21: PFLSignal_21_ReadBuf = data; break;
                    case 22: PFLSignal_22_ReadBuf = data; break;
                    case 23: PFLSignal_23_ReadBuf = data; break;
                    case 24: PFLSignal_24_ReadBuf = data; break;
                    case 25: PFLSignal_25_ReadBuf = data; break;
                    case 26: PFLSignal_26_ReadBuf = data; break;
                    case 27: PFLSignal_27_ReadBuf = data; break;
                    case 28: PFLSignal_28_ReadBuf = data; break;
                    case 29: PFLSignal_29_ReadBuf = data; break;
                    case 30: PFLSignal_30_ReadBuf = data; break;
                    case 31: PFLSignal_31_ReadBuf = data; break;
                    case 32: PFLSignal_32_ReadBuf = data; break;
                    case 33: PFLSignal_33_ReadBuf = data; break;
                    case 34: PFLSignal_34_ReadBuf
