
using System;

namespace Surfer.Core.LegacyLogic
{
    public static class ComPlayerConditions
    {
        public static int thisRadioID;
        public static bool doCanExit;

        public static bool playerIsLoaded; // prevent load login form

        public static bool playerIsInIdleMode;
        public static long idleTime;

        public static bool stoppedFromButton; // don't free devices if stop clicked, only if track stopped from playlist

        public static bool statusIndicatorElse;

        public static bool disableButtonAction;

        public static bool adminOn;

        public static bool playNextShowed;
        public static bool playNextShowedDisabled;

        public static bool sliderDown;
        public static long sliderDiff;

        public static string ErrorString;

        // PFL info
        public static bool[] pflInfoDown = new bool[11];
        public static long[] pflInfo_down_X = new long[11];

        //***********************************************************************************
        //***********************************************************************************
        //** var: simple PFL values
        //***********************************************************************************
        //***********************************************************************************
        public static long SPflHandle;

        public static bool pflOn;
        public static long pflLength;
        public static long pflStartCue;
        public static long pflIntro1;
        public static long pflIntro2;
        public static long pflOutro;

        public static bool RdsTaOn;

        //**************************************************************************************
        //*** common button variables
        //**************************************************************************************
        public static string commonButtonIs;
        public static bool disableExit;
        // playlist read
        public static string readFrom;
        public static string readWhat;

        // playlist save
        public static string saveFrom;

        //***********************************************************************************
        //** var: playlist flexgrid
        //***********************************************************************************

        public static string actList;
        public static long nowID;

        // playlist flexgrid move items
        public static bool ButtonDown;
        public static int rowToMove;
        public static int destRow;

        // Complex flexgrid move items
        public static int clxRowToMove;
        public static bool clxButtonDown;
        public static int clxDestRow;

        // selected scrollable flexGrid
        public static string selScroll;

        // playlist witch Col
        public static int WhichCol;

        // playlist row, that's opened as CLX
        public static int clxRow;

        public static bool clxIsProtected; // added 090717 protect ad block from editing

        // playlist flexgrid topRow Calc
        public static int CurrY;
        public static int CurrRow;

        //***********************************************************************************
        //** var: current conditions
        //***********************************************************************************
        // set tracks clx
        public static int setCLXTo;

        public static int nowPlayedRow;
        public static int nextPlayedRow;

        public static int nowTopRow;
        public static long goBigSmallBottom;

        public static bool playListOverArea; // if txtSongIcon position < playlist or > plalist

        public static bool mixerOn;

        public static bool realTime;
        public static int rowPlace;

        // time of next fix start hour in seconds
        public static long nextFixHourStart;
        public static long nowTimeInSec;
        public static bool nextFixCanStart;

        // progressbar mather: which pb to show login or player
        public static bool update;

        // prevent updating if alredy updates
        public static bool isUpdating;

        // update ads only from local time
        public static bool adsOnlyFromNowTime;

        // playing tracks
        public static bool track1On;
        public static bool track2On;
        public static bool track3On;

        public static bool clx1On;
        public static bool clx2On;
        public static bool clx3On;

        public static int justStarted;

        // is clx playlist open or not
        public static bool clxOn;

        // playlist
        public static int deletedRow;

        public static int noSilenceAtt;
        public static long silenceTime;

        public static long peekNow;
        public static long peekSilenceTime;

        // store progress indication string
        public static string tempIndication;

        // wich time to show
        public static bool[] timeClick = new bool[4];

        public static string fixSettingsOldTime;
    }
}

