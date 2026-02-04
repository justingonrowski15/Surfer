
using System;

namespace Surfer.Core.LegacyLogic
{
    public static class ModComDefinitionsSelector
    {
        // high category As Long
        public static long DefHighCatH1MaxFreq;
        public static long DefHighCatH2MaxFreq;
        public static long DefHighCatH3MaxFreq;
        
        public static long DefHighCatH1MaxFreqPerformer;
        public static long DefHighCatH2MaxFreqPerformer;
        public static long DefHighCatH3MaxFreqPerformer;
        
        public static long DefHighCatH1HourDifference;
        public static long DefHighCatH2HourDifference;
        public static long DefHighCatH3HourDifference;

        public static long DefHighCatH1Color;
        public static long DefHighCatH2Color;
        public static long DefHighCatH3Color;

        public static long DefNonCategoryMaxFreq;            // added 20110204 to ensure, that with category=0 will select items by other conditions
        public static long DefNonCategoryMaxFreqPerformer;
        public static long DefNonCategoryHourDifference;

        public static long DefSecondTryMaxFreq;    //= defNonCategoryMaxFreq  // added 20110224 for second try max freq
        public static long DefSecondTryMaxFreqPerformer;    // = 7200 //2 clock
        public static long DefSecondTryHourDifference;   // = 7200 //2 clock

        // reserve category
        public static long DefReserveCatMaxFreq;
        public static long DefReserveCatMaxFreqPerformer;
        public static long DefReserveCatHourDifference;

        public static long DefReserveCatColor;

        public static long DefReserveMaxFreqPerformer;
        public static long DefReserveHourDifference;

        // default signal group
        public static long DefDefaultSignalGroup;
        public static int DefSignalFreq;

        // selection preference
        public static int DefSelectionPreferenceMode;
        public static int DefSelectionOnNoMatch;
        public static int DefSelectionOnNoMatchForce3rdTry;
        
        // signals
        public static int DefSelectionAutomaticSignals;
        public static int DefSelectionSignalSongFollow;

        // log selection
        public static int DefSelectionIsLogged;
        public static string DefSelectionLoggedCategory;
    }
}

