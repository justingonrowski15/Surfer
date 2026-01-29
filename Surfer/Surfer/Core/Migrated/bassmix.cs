
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    // BASSmix 2.4 C# module
    // Copyright (c) 2005-2008 Un4seen Developments Ltd.
    //
    // See the BASSMIX.CHM file for more detailed documentation

    public static class BASSmix
    {
        // additional BASS_SetConfig option
        public const int BASS_CONFIG_MIXER_FILTER = 0x10600;
        public const int BASS_CONFIG_MIXER_BUFFER = 0x10601;
        public const int BASS_CONFIG_SPLIT_BUFFER = 0x10610;

        // BASS_Mixer_StreamCreate flags
        public const int BASS_MIXER_END = 0x10000;      // end the stream when there are no sources
        public const int BASS_MIXER_NONSTOP = 0x20000;  // don't stall when there are no sources
        public const int BASS_MIXER_RESUME = 0x1000;    // resume stalled immediately upon new/unpaused source

        // source flags
        public const int BASS_MIXER_FILTER = 0x1000;    // resampling filter
        public const int BASS_MIXER_BUFFER = 0x2000;    // buffer data for BASS_Mixer_ChannelGetData/Level
        public const int BASS_MIXER_MATRIX = 0x10000;   // matrix mixing
        public const int BASS_MIXER_PAUSE = 0x20000;    // don't process the source
        public const int BASS_MIXER_DOWNMIX = 0x400000; // downmix to stereo/mono
        public const int BASS_MIXER_NORAMPIN = 0x800000; // don't ramp-in the start

        // envelope types
        public const int BASS_MIXER_ENV_FREQ = 1;
        public const int BASS_MIXER_ENV_VOL = 2;
        public const int BASS_MIXER_ENV_PAN = 3;
        public const int BASS_MIXER_ENV_LOOP = 0x10000; // FLAG: loop

        // additional sync type
        public const int BASS_SYNC_MIXER_ENVELOPE = 0x10200;

        // BASS_CHANNELINFO type
        public const int BASS_CTYPE_STREAM_MIXER = 0x10800;
        public const int BASS_CTYPE_STREAM_SPLIT = 0x10801;

        // envelope node
        [StructLayout(LayoutKind.Sequential)]
        public struct BASS_MIXER_NODE
        {
            public int pos;
            public int poshi;
            public float value;
        }

        [DllImport("bassmix.dll", EntryPoint = "BASS_Mixer_GetVersion")]
        public static extern int BASS_Mixer_GetVersion();

        [DllImport("bassmix.dll", EntryPoint = "BASS_Mixer_StreamCreate")]
        public static extern int BASS_Mixer_StreamCreate(int freq, int chans, int flags);

        [DllImport("bassmix.dll", EntryPoint = "BASS_Mixer_StreamAddChannel")]
        public static extern int BASS_Mixer_StreamAddChannel(int handle, int channel, int flags);

        [DllImport("bassmix.dll", EntryPoint = "BASS_Mixer_StreamAddChannelEx")]
        private static extern int BASS_Mixer_StreamAddChannelEx64(int handle, int channel, int flags, int start, int starthi, int length, int lengthhi);

        [DllImport("bassmix.dll", EntryPoint = "BASS_Mixer_ChannelGetMixer")]
        public static extern int BASS_Mixer_ChannelGetMixer(int handle);

        [DllImport("bassmix.dll", EntryPoint = "BASS_Mixer_ChannelFlags")]
        public static extern int BASS_Mixer_ChannelFlags(int handle, int flags, int mask);

        [DllImport("bassmix.dll", EntryPoint = "BASS_Mixer_ChannelRemove")]
        public static extern int BASS_Mixer_ChannelRemove(int handle);

        [DllImport("bassmix.dll", EntryPoint = "BASS_Mixer_ChannelSetPosition")]
        private static extern int BASS_Mixer_ChannelSetPosition64(int handle, int pos, int poshi, int mode);

        [DllImport("bassmix.dll", EntryPoint = "BASS_Mixer_ChannelGetPosition")]
        public static extern int BASS_Mixer_ChannelGetPosition(int handle, int mode);

        [DllImport("bassmix.dll", EntryPoint = "BASS_Mixer_ChannelGetLevel")]
        public static extern int BASS_Mixer_ChannelGetLevel(int handle);

        [DllImport("bassmix.dll", EntryPoint = "BASS_Mixer_ChannelGetData")]
        public static extern int BASS_Mixer_ChannelGetData(int handle, IntPtr buffer, int length);

        [DllImport("bassmix.dll", EntryPoint = "BASS_Mixer_ChannelGetData")]
        public static extern int BASS_Mixer_ChannelGetData(int handle, byte[] buffer, int length);

        [DllImport("bassmix.dll", EntryPoint = "BASS_Mixer_ChannelGetData")]
        public static extern int BASS_Mixer_ChannelGetData(int handle, float[] buffer, int length);

        [DllImport("bassmix.dll", EntryPoint = "BASS_Mixer_ChannelSetSync")]
        private static extern int BASS_Mixer_ChannelSetSync64(int handle, int type_, int param, int paramhi, int proc, int user);

        [DllImport("bassmix.dll", EntryPoint = "BASS_Mixer_ChannelRemoveSync")]
        public static extern int BASS_Mixer_ChannelRemoveSync(int handle, int sync);

        [DllImport("bassmix.dll", EntryPoint = "BASS_Mixer_ChannelSetMatrix")]
        public static extern int BASS_Mixer_ChannelSetMatrix(int handle, float[] matrix);

        [DllImport("bassmix.dll", EntryPoint = "BASS_Mixer_ChannelGetMatrix")]
        public static extern int BASS_Mixer_ChannelGetMatrix(int handle, float[] matrix);

        [DllImport("bassmix.dll", EntryPoint = "BASS_Mixer_ChannelSetEnvelope")]
        public static extern int BASS_Mixer_ChannelSetEnvelope(int handle, int type_, BASS_MIXER_NODE[] nodes, int count);

        [DllImport("bassmix.dll", EntryPoint = "BASS_Mixer_ChannelSetEnvelopePos")]
        private static extern int BASS_Mixer_ChannelSetEnvelopePos64(int handle, int type_, int pos, int poshi);

        [DllImport("bassmix.dll", EntryPoint = "BASS_Mixer_ChannelGetEnvelopePos")]
        public static extern int BASS_Mixer_ChannelGetEnvelopePos(int handle, int type_, ref float value);

        [DllImport("bassmix.dll", EntryPoint = "BASS_Split_StreamCreate")]
        public static extern int BASS_Split_StreamCreate(int channel, int flags, int[] chanmap);

        [DllImport("bassmix.dll", EntryPoint = "BASS_Split_StreamGetSource")]
        public static extern int BASS_Split_StreamGetSource(int handle);

        [DllImport("bassmix.dll", EntryPoint = "BASS_Split_StreamReset")]
        public static extern int BASS_Split_StreamReset(int handle);

        // 32-bit wrappers for 64-bit BASS functions
        public static int BASS_Mixer_StreamAddChannelEx(int handle, int channel, int flags, int start, int length)
        {
            return BASS_Mixer_StreamAddChannelEx64(handle, channel, flags, start, 0, length, 0);
        }

        public static int BASS_Mixer_ChannelSetPosition(int handle, int pos, int mode)
        {
            return BASS_Mixer_ChannelSetPosition64(handle, pos, 0, mode);
        }

        public static int BASS_Mixer_ChannelSetSync(int handle, int type_, int param, int proc, int user)
        {
            return BASS_Mixer_ChannelSetSync64(handle, type_, param, 0, proc, user);
        }

        public static int BASS_Mixer_ChannelSetEnvelopePos(int handle, int type_, int pos)
        {
            return BASS_Mixer_ChannelSetEnvelopePos64(handle, type_, pos, 0);
        }
    }
}

