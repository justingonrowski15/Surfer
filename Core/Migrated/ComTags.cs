
using System;
using System.Runtime.InteropServices;

namespace Surfer.Core.LegacyLogic
{
    //////////////////////////////////////////////
    ///Tag related functions, subs, and declarations///
    //////////////////////////////////////////////
    ///Declaration which enables tags.dll
    ///Type designed to hold tag info from songs
    public struct SongTags
    {
        public string strArtist;     //%ARTI
        public string strAlbum;      //%ALBM
        public string strTitle;      //%TITL
        public string strYear;       //%YEAR
        public string strTrack;      //%TRCK
        public string strGenre;      //%GNRE
        public string strComment;    //%CMNT
        public string strFormat;     //Format.. i.e. mp3, ogg, etc
        public string strFrequency;  //I.E. 44000khz, 48000khz, etc
        public string strBitrate;    //I.E. 128k, 192k, etc
        public string strComposer;   //%COMP
        public string strCopyright;  //%COPY
        public string strSubTitle;   //%SUBT
        public string strDiscNr;     //%DISC
    }

    public static class modComTags
    {
        [DllImport("tags.dll", EntryPoint = "TAGS_Read", CallingConvention = CallingConvention.StdCall)]
        private static extern IntPtr Read_tags(int handle, [MarshalAs(UnmanagedType.LPStr)] string fmt);

        [DllImport("tags.dll", EntryPoint = "TAGS_GetLastErrorDesc", CallingConvention = CallingConvention.StdCall)]
        private static extern IntPtr Read_tags_error();

        [DllImport("tags.dll", EntryPoint = "TAGS_GetVersion", CallingConvention = CallingConvention.StdCall)]
        private static extern int Read_tags_version();

        ///Checks for errors which may have occured
        public static string GetTagReadError()
        {
            return string.Empty;
        }

        ///Function Gets tags from specified Bass Stream
        public static SongTags GetTags(int streamHandle)
        {
            try
            {
                SongTags tags = new SongTags();
                tags.strArtist = VBStrFromAnsiPtr(Read_tags(streamHandle, "%ARTI"));
                tags.strAlbum = VBStrFromAnsiPtr(Read_tags(streamHandle, "%ALBM"));
                tags.strTitle = VBStrFromAnsiPtr(Read_tags(streamHandle, "%TITL"));
                tags.strYear = VBStrFromAnsiPtr(Read_tags(streamHandle, "%YEAR"));
                tags.strTrack = VBStrFromAnsiPtr(Read_tags(streamHandle, "%TRCK"));
                tags.strGenre = VBStrFromAnsiPtr(Read_tags(streamHandle, "%GNRE"));
                tags.strComment = VBStrFromAnsiPtr(Read_tags(streamHandle, "%CMNT"));
                tags.strComposer = VBStrFromAnsiPtr(Read_tags(streamHandle, "%COMP"));
                tags.strCopyright = VBStrFromAnsiPtr(Read_tags(streamHandle, "%COPY"));
                tags.strSubTitle = VBStrFromAnsiPtr(Read_tags(streamHandle, "%SUBT"));
                tags.strDiscNr = VBStrFromAnsiPtr(Read_tags(streamHandle, "%DISC"));
                return tags;
            }
            catch
            {
                return new SongTags();
            }
        }

        ///Function Gets tags from specified File (Assumes Bass is present)
        public static SongTags GetTagsFromFile(string pathToFile)
        {
            try
            {
                int streamHold = modCom.BASS_StreamCreateFile(false, pathToFile, 0, 0, 0);
                SongTags tags = new SongTags();
                tags.strArtist = VBStrFromAnsiPtr(Read_tags(streamHold, "%ARTI"));
                tags.strAlbum = VBStrFromAnsiPtr(Read_tags(streamHold, "%ALBM"));
                tags.strTitle = VBStrFromAnsiPtr(Read_tags(streamHold, "%TITL"));
                tags.strYear = VBStrFromAnsiPtr(Read_tags(streamHold, "%YEAR"));
                tags.strTrack = VBStrFromAnsiPtr(Read_tags(streamHold, "%TRCK"));
                tags.strGenre = VBStrFromAnsiPtr(Read_tags(streamHold, "%GNRE"));
                tags.strComment = VBStrFromAnsiPtr(Read_tags(streamHold, "%CMNT"));
                tags.strComposer = VBStrFromAnsiPtr(Read_tags(streamHold, "%COMP"));
                tags.strCopyright = VBStrFromAnsiPtr(Read_tags(streamHold, "%COPY"));
                tags.strSubTitle = VBStrFromAnsiPtr(Read_tags(streamHold, "%SUBT"));
                tags.strDiscNr = VBStrFromAnsiPtr(Read_tags(streamHold, "%DISC"));
                return tags;
            }
            catch
            {
                return new SongTags();
            }
        }

        private static string VBStrFromAnsiPtr(IntPtr ptr)
        {
            if (ptr == IntPtr.Zero)
                return string.Empty;
            return Marshal.PtrToStringAnsi(ptr) ?? string.Empty;
        }
    }
}

