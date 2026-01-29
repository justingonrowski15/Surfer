
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    public static class modCom24Flac
    {
        // BASSFLAC 2.4 C# module
        // Copyright (c) 2004-2009 Un4seen Developments Ltd.
        //
        // See the BASSFLAC.CHM file for more detailed documentation

        // BASS_CHANNELINFO type
        public const int BASS_CHANNEL_STREAM_FLAC = 0x10900;
        public const int BASS_CHANNEL_STREAM_FLAC_OGG = 0x10901;

        // Additional tag types
        public const int BASS_TAG_FLAC_CUE = 12; // cuesheet : TAG_FLAC_CUE structure
        public const int BASS_TAG_FLAC_PICTURE = 0x12000; // + index #, picture : TAG_FLAC_PICTURE structure

        [StructLayout(LayoutKind.Sequential)]
        public struct TAG_FLAC_PICTURE
        {
            public int apic;        // ID3v2 "APIC" picture type
            public int mime;        // mime type
            public int desc;        // description
            public int width;
            public int height;
            public int depth;
            public int colors;
            public int length;      // data length
            public int data;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct TAG_FLAC_CUE_TRACK_INDEX
        {
            public int offset;      // index offset relative to track offset (samples)
            public int offsethi;
            public int number;      // index number
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct TAG_FLAC_CUE_TRACK
        {
            public int offset;      // track offset (samples)
            public int offsethi;
            public int number;      // track number
            public int isrc;        // ISRC
            public int flags;
            public int nindexes;    // number of indexes
            public int indexes;     // pointer to the indexes
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct TAG_FLAC_CUE
        {
            public int catalog;     // media catalog number
            public int leadin;      // lead-in (samples)
            public int iscd;        // a CD?
            public int ntracks;     // number of tracks
            public int tracks;      // pointer to the tracks
        }

        // TAG_FLAC_CUE_TRACK flags
        public const int TAG_FLAC_CUE_TRACK_DATA = 1; // data track
        public const int TAG_FLAC_CUE_TRACK_PRE = 2;  // pre-emphasis

        [DllImport("bassflac.dll", EntryPoint = "BASS_FLAC_StreamCreateFile")]
        public static extern int BASS_FLAC_StreamCreateFile64(int mem, IntPtr file, int offset, int offsethigh, int length, int lengthhigh, int flags);

        [DllImport("bassflac.dll")]
        public static extern int BASS_FLAC_StreamCreateURL(string url, int offset, int flags, int proc, int user);

        [DllImport("bassflac.dll")]
        public static extern int BASS_FLAC_StreamCreateFileUser(int system, int flags, int procs, int user);

        // 32-bit wrappers for 64-bit BASS functions
        public static int BASS_FLAC_StreamCreateFile(int mem, int file, int offset, int length, int flags)
        {
            const int BASS_UNICODE = 0x80000000;
            return BASS_FLAC_StreamCreateFile64(mem, new IntPtr(file), offset, 0, length, 0, flags | BASS_UNICODE);
        }
    }
}

