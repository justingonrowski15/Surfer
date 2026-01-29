
using System;
using System.Runtime.InteropServices;
using Microsoft.Data.SqlClient;
using Un4seen.Bass;

namespace Surfer.Core.LegacyLogic
{
    public static class modComBassSynth
    {
        private const double PI = 3.14159265358979;
        private const int TABLESIZE = 2048;
        private static int[] sinetable = new int[TABLESIZE];
        private const int KEYS_ = 20;
        private static object keys;
        private const int MAXVOL = 4000;

        private static int[] vol = new int[KEYS_];
        private static int[] pos = new int[KEYS_];

        private static int synthHandle;
        private static int[] fx = new int[10];
        private static int R;
        private static int buflen;
        private static object fxname;

        public static void playSynth()
        {
            try
            {
                Bass.BASS_StreamFree(synthHandle);

                synthHandle = Bass.BASS_StreamCreate(44100, 2, BASSFlag.BASS_DEFAULT, WriteStream, IntPtr.Zero);

                if (Bass.BASS_ChannelPlay(synthHandle, false))
                {
                }
                else
                {
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", "playSynth: " + ex.Message + " " + ex.StackTrace);
            }
        }

        public static int WriteStream(int handle, IntPtr buffer, int length, IntPtr user)
        {
            try
            {
                int n, S, c;
                double f;
                short[] Buf = new short[length / 2];

                for (n = 0; n < KEYS_; n++)
                {
                    if (vol[n] != 0)
                    {
                        f = Math.Pow(2, ((n + 3) / 12.0)) * TABLESIZE * 440.0 / 44100.0;
                        c = 0;
                        while (c < length / 4 && vol[n] != 0)
                        {
                            S = sinetable[(int)((pos[n] * f)) & (TABLESIZE - 1)] * vol[n] / MAXVOL;
                            pos[n] = pos[n] + 1;
                            S = S + Buf[c * 2];

                            if (S > 32767) S = 32767;
                            if (S < -32768) S = -32768;

                            Buf[c * 2] = (short)S;
                            Buf[c * 2 + 1] = (short)S;
                            if (vol[n] < MAXVOL) vol[n] = vol[n] - 1;
                            c = c + 1;
                        }
                    }
                }

                Marshal.Copy(Buf, 0, buffer, Buf.Length);

                return length;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("PLAYER-ERR", "WriteStream: " + ex.Message + " " + ex.StackTrace);
                return 0;
            }
        }

        private static void ErrorLogWrite(string category, string message)
        {
        }
    }
}

