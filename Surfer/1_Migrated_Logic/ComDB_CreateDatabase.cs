```csharp
using System;
using System.Data;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDB_CreateDatabase
    {
        // *****************************************************************************************************
        // *****************************************************************************************************
        // *** PLAYLIST
        // *****************************************************************************************************
        // *****************************************************************************************************

        public static string Query_Table_Program_Universal(string tableName)
        {
            if (GlobalState.defAdoMode == "mssql")
            {
                return Query_Table_Program_SQL(tableName);
            }
            else
            {
                return Query_Table_Program_Access(tableName);
            }
        }

        public static string Query_Table_Program_SQL(string tableName)
        {
            string query = "CREATE TABLE " + tableName + " (";
            query += "Flag_01 varchar(1), ";
            query += "PlayTitle_02 varchar(250), ";
            query += "EdLength_PlIntro_03 varchar(10), ";
            query += "EdCategory_Pl_Length_04 varchar(30), ";
            query += "EdFileMissing_PlPlayLength_05 varchar(10), ";
            query += "EdS_PlPlayMode_06 varchar(10), ";
            query += "EdRecord_PlClxItems_07 varchar(1), ";
            query += "EdRdsTA_PlStatusOnAir_08 varchar(1), ";
            query += "EdClxGroup_Pl_StatusNext_09 int, ";
            query += "PLRecPic_10 varchar(1), ";
            query += "PLSwitchPic_11 varchar(1), ";
            query += "MSLength_12 int not null, ";
            query += "MsClx_13 int not null, ";
            query += "Fixed_14 varchar(6), ";
            query += "Else_15 varchar(10), ";
            query += "NoFile_16 varchar(7), ";
            query += "Path_17 varchar(100), ";
            query += "Volume_18 smallint not null, ";
            query += "Category_19 int not null, ";
            query += "PerfID_20 int not null, ";
            query += "PlayLength_21 int not null, ";
            query += "StartCue_22 int not null, ";
            query += "Loop1_23 int not null, ";
            query += "Intro1_24 int not null, ";
            query += "Intro2_25 int not null, ";
            query += "NextStart_26 int not null, ";
            query += "Loop2_27 int not null, ";
            query += "MscPlayTime_28 int not null, ";
            query += "FadeIn_29 int not null, ";
            query += "FadeOut_30 int not null, ";
            query += "PlayerTempStartCue_31 int not null, ";
            query += "PlayerTempPlaylength_32 int not null, ";
            query += "PlayerTempLength_33 int not null, ";
            query += "ID_34 int not null, ";
            query += "ClxItems_35 text, ";
            query += "ClxCompilation_36 varchar(100), ";
            query += "TempPlayMS_37 int not null, ";
            query += "PlayMode_38 varchar(1), ";
            query += "PerfID2_39 int not null, ";
            query += "ArchCommand_40 varchar(10), ";
            query += "PlayerMissing_41 varchar(10), ";
            query += "NewsStartCue_42 int not null, ";
            query += "FadeOutCue_43 int not null, ";
            query += "CLXUniqID_44 int not null, ";
            query += "SignalTitle_45 varchar(40), ";
            query += "SignalMsLength_46 int not null, ";
            query += "SignalTotalPath_47 varchar(100), ";
            query += "SignalPosition_48 int not null, ";
            query += "SignalVolume_49 smallint not null, ";
            query += "SignalDuckVolume_50 smallint not null, ";
            query += "StartMode_51 varchar(1), ";
            query += "EndMode_52 varchar(1), ";
            query += "ClxVolume_53 smallint not null, ";
            query += "UnderlayVolume_54 smallint not null, ";
            query += "Duck_55 smallint not null, ";
            query += "ClxGroupID_56 int not null, ";
            query += "More_57 varchar(4), ";
            query += "TotalLength_58 int not null, ";
            query += "EndCue_59 int not null, ";
            query += "SampleStart_60 int not null, ";
            query += "SampleEnd_61 int not null, ";
            query += "NextDuck_62 smallint not null, ";
            query += "NextSignalDuck_63 int not null, ";
            query += "Info_64 text, ";
            query += "SelStr_65 int not null, ";
            query += "SelHourItem_66 varchar(5), ";
            query += "NewMediaGroup_67 int not null, ";
            query += "SignalGroup_68 int not null, ";
            query += "HighCat_69 tinyint, ";
            query += "GlobalUniqID_70 int not null, ";
            query += "ClxDescription_71 varchar(10), ";
            query += "MarkReadCommertials_72 int, ";
            query += "ClxBlocksGrouping_73 int not null, ";
            query += "ClxBlocksGroupName_74 varchar(10), ";
            query += "LoopEnabled_75 varchar(10), ";
            query += "PlayListDay_76 varchar(11), ";
            query += "PlayListHour_77 tinyint not null, ";
            query += "PlayListOrder_78 tinyint not null, ";
            query += "DropInCommand_79 text, ";
            query += "SlideCommandX_80 text, ";
            query += "SlideCommandY_81 text, ";
            query += "RealGlobalUniqID_82 varchar(40), ";
            query += "PrimaryID_83 INT IDENTITY PRIMARY KEY)";

            return query;
        }

        public static string Query_Table_Program_Access(string tableName)
        {
            string query = "CREATE TABLE " + tableName + " (";
            query += "Flag_01 String(1), ";
            query += "PlayTitle_02 String(250), ";
            query += "EdLength_PlIntro_03 String(10), ";
            query += "EdCategory_Pl_Length_04 String(30), ";
            query += "EdFileMissing_PlPlayLength_05 String(10), ";
            query += "EdS_PlPlayMode_06 String(10), ";
            query += "EdRecord_PlClxItems_07 String(1), ";
            query += "EdRdsTA_PlStatusOnAir_08 String(1), ";
            query += "EdClxGroup_Pl_StatusNext_09 INTEGER4 DEFAULT 0, ";
            query += "PLRecPic_10 String(1), ";
            query += "PLSwitchPic_11 String(1), ";
            query += "MSLength_12 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "MsClx_13 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "Fixed_14 String(6), ";
            query += "Else_15 String(10), ";
            query += "NoFile_16 String(7), ";
            query += "Path_17 String(100), ";
            query += "Volume_18 INTEGER2 NOT NULL DEFAULT 0, ";
            query += "Category_19 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "PerfID_20 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "PlayLength_21 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "StartCue_22 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "Loop1_23 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "Intro1_24 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "Intro2_25 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "NextStart_26 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "Loop2_27 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "MscPlayTime_28 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "FadeIn_29 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "FadeOut_30 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "PlayerTempStartCue_31 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "PlayerTempPlaylength_32 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "PlayerTempLength_33 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "ID_34 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "ClxItems_35 LONGTEXT, ";
            query += "ClxCompilation_36 String(100), ";
            query += "TempPlayMS_37 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "PlayMode_38 String(1), ";
            query += "PerfID2_39 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "ArchCommand_40 String(10), ";
            query += "PlayerMissing_41 String(10), ";
            query += "NewsStartCue_42 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "FadeOutCue_43 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "CLXUniqID_44 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "SignalTitle_45 String(40), ";
            query += "SignalMsLength_46 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "SignalTotalPath_47 String(100), ";
            query += "SignalPosition_48 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "SignalVolume_49 INTEGER2 NOT NULL DEFAULT 0, ";
            query += "SignalDuckVolume_50 INTEGER2 NOT NULL DEFAULT 0, ";
            query += "StartMode_51 String(1), ";
            query += "EndMode_52 String(1), ";
            query += "ClxVolume_53 INTEGER2 NOT NULL DEFAULT 0, ";
            query += "UnderlayVolume_54 INTEGER2 NOT NULL DEFAULT 0, ";
            query += "Duck_55 INTEGER2 NOT NULL DEFAULT 0, ";
            query += "ClxGroupID_56 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "More_57 String(4), ";
            query += "TotalLength_58 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "EndCue_59 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "SampleStart_60 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "SampleEnd_61 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "NextDuck_62 INTEGER2 NOT NULL DEFAULT 0, ";
            query += "NextSignalDuck_63 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "Info_64 LONGTEXT, ";
            query += "SelStr_65 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "SelHourItem_66 String(5), ";
            query += "NewMediaGroup_67 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "SignalGroup_68 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "HighCat_69 INTEGER1, ";
            query += "GlobalUniqID_70 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "ClxDescription_71 String(10), ";
            query += "MarkReadCommertials_72 INTEGER4 DEFAULT 0, ";
            query += "ClxBlocksGrouping_73 INTEGER4 NOT NULL DEFAULT 0, ";
            query += "ClxBlocksGroupName_74 String(10), ";
            query += "LoopEnabled_75 String(10), ";
            query += "PlayListDay_76 String(11), ";
            query += "PlayListHour_77 INTEGER1 NOT NULL DEFAULT 0, ";
            query += "PlayListOrder_78 INTEGER1 NOT NULL DEFAULT 0, ";
            query += "DropInCommand_79 LONGTEXT, ";
            query += "SlideCommandX_80 LONGTEXT, ";
            query += "SlideCommandY_81 LONGTEXT, ";
            query += "RealGlobalUniqID_82 String(40), ";
            query += "PrimaryID_83 AUTOINCREMENT primary key)";

            return query;
        }

        // *****************************************************************************************************
        // *****************************************************************************************************
        // *** COMMERCIALS
        // *****************************************************************************************************
        // *****************************************************************************************************

        public static void CheckCommercialsRadioIDFields(int radioID)
        {
            try
            {
                string selDispoCommandField;
                string selDispoPieceField;
                string thisColumnString;

                if (!DatabaseHelper.CheckSQLDatabase("commercials")) return;
                if (radioID == 0) return;

                selDispoCommandField = "dCommand" + radioID;
                selDispoPieceField = "dPiece" + radioID;

                if (!TableHelper.TableFieldExistsUniversal("commercials", GlobalState.defTblCommercial, selDispoCommandField))
                {
                    thisColumnString = SQLHelper.ConvertSQLField(GlobalState.defAdoMode, selDispoCommandField, "longtext", 0, "", "");
                    TableHelper.TableAddColumnUniversal("commercials", GlobalState.defTblCommercial, thisColumnString);
                }

                if (!TableHelper.TableFieldExistsUniversal("commercials", GlobalState.defTblCommercial, selDispoPieceField))
                {
                    thisColumnString = SQLHelper.ConvertSQLField(GlobalState.defAdoMode, selDispoPieceField, "integer", 2, "", "DEFAULT 0");
                    TableHelper.TableAddColumnUniversal("commercials", GlobalState.defTblCommercial, thisColumnString);
                    QueryHelper.ExecuteQuery_SQL("commercials", "UPDATE " + GlobalState.defTblCommercial + " SET " + selDispoPieceField + " = 0");
                }

                DatabaseHelper.CloseConnection("commercials", false);
            }
            catch (Exception ex)
            {
                ErrorHelper.ErrorLogWrite("ERR", "Settings checkCommercialsRadioIDFields: " + ex.Message);
            }
        }

        // *****************************************************************************************************
        // *****************************************************************************************************
        // *** AIR LOG
        // *****************************************************************************************************
        // *****************************************************************************************************

        public static void CheckSelectionDatabases(string radioName)
        {
            try
            {
                string thisTargetTable;
                string thisQuery;

                if (!DatabaseHelper.CheckSQLDatabase("airlog")) return;

                // air database songs
                thisTargetTable = SelectionHelper.SetSelectionTableName(radioName, "air-song");
                if (!TableHelper.TableExistsUniversal("airlog", thisTargetTable))
                {
                    thisQuery = QUERY_CreateThisAirLogTable(thisTargetTable);
                    QueryHelper.ExecuteQuery_SQL("airlog", thisQuery);
                }

                // air database performers
                thisTargetTable = SelectionHelper.SetSelectionTableName(radioName, "air-performer");
                if (!TableHelper.TableExistsUniversal("airlog", thisTargetTable))
                {
                    thisQuery = QUERY_CreateThisAirLogTable(thisTargetTable);
                    QueryHelper.ExecuteQuery_SQL("airlog", thisQuery);
                }

                // selection database songs
                thisTargetTable = SelectionHelper.SetSelectionTableName(radioName, "sel-song");
                if (!TableHelper.TableExis
