
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    [StructLayout(LayoutKind.Sequential, Pack = 1)]
    public struct BALANCE_PARAMETERS
    {
        public short nBalancePercentage;
    }

    [StructLayout(LayoutKind.Sequential, Pack = 1)]
    public struct BASSBOOST_PARAMETERS
    {
        public int nSampleRate;
        public short nFrequencyHz;
        public short nBoostdB;
    }

    [StructLayout(LayoutKind.Sequential, Pack = 1)]
    public struct DSP_EDITOR_WINDOW_INFO
    {
        public IntPtr hWnd;
        public byte bIsVisible;
        public int nLeftPosPx;
        public int nTopPosPx;
        public int nWidthPx;
        public int nHeightPx;
    }

    public static class modComMMSCustomDSP
    {
        public const int BUFFERLEN = 1200;
        public static float[,] buffReverb = new float[BUFFERLEN, 2];
        public static int posReverb = 0;
        public static short g_nBalancePercentageInternal = 0;

        public static void ReverbCallback(IntPtr bufferSamples, int bufferSamplesLength, int nUserData)
        {
            float[] buffTemp = new float[bufferSamplesLength / 4];
            Marshal.Copy(bufferSamples, buffTemp, 0, bufferSamplesLength / 4);

            for (int index = 0; index < (bufferSamplesLength / 4) - 1; index += 2)
            {
                float left = buffTemp[index] + (buffReverb[posReverb, 1] / 2);
                float right = buffTemp[index + 1] + (buffReverb[posReverb, 0] / 2);

                buffReverb[posReverb, 0] = left;
                buffTemp[index] = left;
                buffReverb[posReverb, 1] = right;
                buffTemp[index + 1] = right;

                posReverb = posReverb + 1;
                if (posReverb == BUFFERLEN)
                {
                    posReverb = 0;
                }
            }

            Marshal.Copy(buffTemp, 0, bufferSamples, bufferSamplesLength / 4);
        }

        public static void BalanceCallback(IntPtr bufferSamples, int bufferSamplesLength, int nUserData)
        {
            if (g_nBalancePercentageInternal == 0)
            {
                return;
            }

            float[] buffTemp = new float[bufferSamplesLength / 4];
            Marshal.Copy(bufferSamples, buffTemp, 0, bufferSamplesLength / 4);

            int length = bufferSamplesLength;
            int index = 0;
            while (length > 0)
            {
                if (g_nBalancePercentageInternal < 0)
                {
                    buffTemp[index + 1] = buffTemp[index + 1] * (100 + g_nBalancePercentageInternal) / 100;
                }
                else
                {
                    buffTemp[index] = buffTemp[index] * (100 - g_nBalancePercentageInternal) / 100;
                }

                length = length - 8;
                index = index + 2;
            }

            Marshal.Copy(buffTemp, 0, bufferSamples, bufferSamplesLength / 4);
        }
    }
}

