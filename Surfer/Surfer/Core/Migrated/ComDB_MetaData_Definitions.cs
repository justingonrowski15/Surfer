
using System;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDB_MetaData_Definitions
    {
        public static int defUseFormatingTitle;
        public static string defFormatFile_Title;
        public static string defFormatFile_Version;
        public static string defFormatFile_ExtID;

        public static int defDivideCollab;

        public static string defArtistPictureSourcePath;
        public static string defSongPictureSourcePath;
        public static string defVoicePictureSourcePath;

        // export file path
        public static string defSoundExportPath;

        public const long colorSelectedItem = 0xC0FFC0;    // &H8000000F

        public const int defWaveformFormat = WaveformConstants.WAVEFORM_RES_VERY_HIGH;
    }

    public static class WaveformConstants
    {
        public const int WAVEFORM_RES_VERY_HIGH = 4;
    }
}

