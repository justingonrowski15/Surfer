
using System;

namespace Surfer.Core.LegacyLogic
{
    public static class modOwn_Definitions
    {
        public static string selScroll;
        public static string selScrollType;

        public static bool fadeEditorAppLoaded;

        public static bool loadedFromPlayer;
        public static string loadedOnlineModeIs; // online, offlineeditor, onlineeditor
        public static string loadedTopic;

        public static bool defIsAdminMode;

        public static bool doCanExit;

        public static bool programIsLoaded;
        public static bool playerIsLocked;

        public static int defSearchMode;
        public static int defSearchInCategory;

        public static int defPeekShow;
        public static int defDisableDblClick;
        public static int defEnableDeleteMustPlay; // added 20110512

        public static int defSoundBrowserFontSize;

        public static int defJingleCartFontSize;
        public static int defSurferJinglesSndCrd;
        public static int defSurferJinglesPausedMode;

        public static string defSurferJinglesImportInto;
        public static long defSurferJinglesImportCategory_Jingles;
        public static long defSurferJinglesImportCategory_Voices;

        public static int defSoundBuffer;
        public static int defSoundBufferTracks;

        public static int defMainBuffer;
        public static int defMainUpdate;
        public static int defSampleSoftware;
        public static long defSampleRate1;
        public static long defSampleRate2;
        public static long defSampleRate3;
        public static long defSampleRatePFL;

        public static int defApplicationLeft;
        public static int defApplicationTop;
        public static int defApplicationWidth;
        public static int defApplicationHeight;

        public static int defApplicationMaximized;

        // ***********************************************************************************
        // *** FadeEditor
        // ***********************************************************************************
        public static int defSlideSize;

        // ***********************************************************************************
        // *** var duck values
        // ***********************************************************************************
        public static int defDuckIntVolume;
        public static int defDuckNextIntVolume;
        public static int defDuckStart;
        public static int defDuckEnd;

        public static int[] defDropInDuckIntVolume = new int[4];
        public static int[] defDropInDuckNextIntVolume = new int[4];
        public static int[] defDropInDuckStart = new int[4];
        public static int[] defDropInDuckEnd = new int[4];

        public static int defVisibleTracks;
        public static int defVisibleDropIn;
        public static long defFirstTrackLeft; // position of track1 in fraMain

        public static int defPlayerIsWide;

        public static int defDebugmode;

        public static int defCompactJinglesEnabled;
        public static int defCompactSongsEnabled;
        public static long[] defCompactJingleGroup = new long[5]; // added 20101207 for compacting in As fm novi sad
        public static long[] defCompactSongGroup = new long[5];

        public static string defCompactJingleCommand; // added 20101219 for set time interval and folder order like: 0600~1859_3~1~4~3|1900~2359_3~2~4~3
    }
}

