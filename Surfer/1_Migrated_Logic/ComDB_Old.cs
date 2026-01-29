
using System;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDB_Old
    {
        public static string dbpStructures;
        public static string dbpMain;
        public static string dbpNews;
        public static string dbpCommercials;
        public static string dbpNewMedia;
        public static string dbpErrors;
        public static string dbpAirLog;
        public static string dbpProgram;
        public static string dbpPlayer;
        public static string dbpProfiles;

        // tables to alter to allow null
        // voices:
        //rs(defVoiceValidFrom) = 0
        //rs(defVoiceValidTo) = 0
        
        //rs(defVoiceInterviewPerson) = 0
        //rs(defVoiceNewMediaGroup) = 0

        public static void setDBP()
        {
            try
            {
                dbpStructures = "erutcurts";
                dbpMain = "esabatad";
                dbpNews = "swen";
                dbpCommercials = "slaitremmoc";
                dbpNewMedia = "aidemwen";
                dbpErrors = "srorre";
                dbpAirLog = "golria";
                dbpProgram = "margorp";
                dbpPlayer = "reyalp";
                dbpProfiles = "seliforpoidar";
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "setDBP: " + ex.Message);
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // Placeholder for error logging implementation
        }
    }
}

