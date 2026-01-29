
using System;
using System.Data;
using Microsoft.Data.SqlClient;
using System.IO;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDB_MetaData_Archiving
    {
        public static long cloneOrCopyToAnotherTable_AnyTable(string selFlag, 
                                                               string selOriginalTable, string selTargetTable, 
                                                               string selSourceIDField, string selTargetIDField, 
                                                               long selID, 
                                                               string actionIs)
        {
            try
            {
                string insertQuery = "";
                string fieldString = "";
                string deleteQuery = "";
                long newID = 0;

                insertQuery = "INSERT INTO " + selTargetTable + " (";
                if (actionIs != "clone") insertQuery = insertQuery + selTargetIDField + ", ";

                fieldString = fieldString + def_00_Title + ", " + def_00_TitleType + ", " + def_00_MSLength + ", " + def_00_Format + ", " + def_00_Volume + ", " + def_00_Editor1 + ", " + def_00_Editor2 + ", " + def_00_Author1 + ", " + def_00_Author2 + ", " + def_00_Author3 + ", " + def_00_AuthorRole + ", " + def_00_FileLength + ", " + def_00_FirstDay + ", " + def_00_LastDay + ", " + def_00_DayOfDeletion + ", " + def_00_IsTaken + ", " + def_00_RadioID + ", " + def_00_NewMediaGroup + ", " + def_00_NewMediaStatus + ", ";
                fieldString = fieldString + def_00_Language + ", " + def_00_Publisher + ", ";
                fieldString = fieldString + def_00_Media + ", " + def_00_MediaTrackOrder + ", " + def_00_Year + ", " + def_00_HasBeenModified + ", ";
                fieldString = fieldString + def_01_Text + ", " + def_01_ShortInfo + ", " + def_01_Description + ", " + def_01_Genre + ", " + def_01_KeyWords + ", ";
                fieldString = fieldString + def_02_Contributor + ", " + def_02_ContributorRole + ", " + def_02_Cast + ", ";
                fieldString = fieldString + def_03_RecordDate + ", " + def_03_RecordComputer + ", " + def_03_RecordMode + ", " + def_03_RecordUser + ", ";
                fieldString = fieldString + def_03_RecordModifyDate + ", " + def_03_RecordModifyComputer + ", " + def_03_RecordModifyMode + ", " + def_03_RecordModifyUser + ", ";
                fieldString = fieldString + def_03_DataCreationDate + ", " + def_03_DataCreationComputer + ", " + def_03_DataCreationMode + ", " + def_03_DataCreationUser + ", ";
                fieldString = fieldString + def_03_DataModifyDate + ", " + def_03_DataModifyComputer + ", " + def_03_DataModifyMode + ", " + def_03_DataModifyUser + ", ";
                fieldString = fieldString + def_03_ValidityDate + ", " + def_03_CopyrightExpirationDate + ", " + def_03_Source + ", " + def_03_SourceHolder + ", " + def_03_MFNID + ", " + def_03_Quality + ", " + def_03_ArchiveRecorder + ", " + def_03_Reviewer + ", ";
                fieldString = fieldString + def_04_OnAirFirstDate + ", " + def_04_OnAirFirstTime + ", " + def_04_OnAirFirstRadio + ", " + def_04_OnAirLastDate + ", " + def_04_OnAirLastTime + ", " + def_04_OnAirLastRadio + ", " + def_04_OnAirFurtherDate + ", " + def_04_OnAirFurtherTime + ", " + def_04_OnAirFurtherRadio + ", ";
                fieldString = fieldString + def_05_ContactType + ", " + def_05_OriginPlace + ", " + def_05_OriginTime + ", " + def_05_Rights + ", " + def_05_PermissionInternal + ", " + def_05_PermissionExternal + ", ";
                fieldString = fieldString + def_06_JobNumber + ", " + def_06_AdditionalInformation + ", " + def_06_EventsLog + ", ";

                fieldString = fieldString + def_00_M_Ages + ", " + def_00_M_CommunityMediaServiceType + ", " + def_00_M_Mttv + ", ";
                fieldString = fieldString + def_00_M_PublicService + ", " + def_00_M_ProgramType + ", " + def_00_M_Genre + ", ";
                fieldString = fieldString + def_00_M_Origin + ", " + def_00_M_OwnProduction + ", ";
                fieldString = fieldString + def_00_TitleAlt + ", " + def_00_TitleTranslated + ", " + def_00_TitleItem + ", ";

                fieldString = fieldString + def_00_OpusNr + ", " + def_00_Classification + ", " + def_00_AdditAuthors + ", ";
                fieldString = fieldString + def_00_Month + ", " + def_00_Theme + ", " + def_00_Version + ", ";
                fieldString = fieldString + def_00_Perf1ID + ", " + def_00_Perf2ID + ", " + def_00_Perf3ID + ", " + def_00_PerfRole + ", " + def_00_AdditPerformers + ", " + def_00_CollabMode + ", ";
                fieldString = fieldString + def_07_Style + ", ";
                fieldString = fieldString + def_00_ExtID + ", ";

                switch (selFlag)
                {
                    case "D":
                        fieldString = fieldString + def_07_Intro1 + ", " + def_07_NextCue + ", " + def_07_FadeCue + ", ";
                        fieldString = fieldString + def_07_StartCue + ", " + def_07_Intro2 + ", " + def_07_Intro3 + ", " + def_07_Intro4 + ", " + def_07_EndCue + ", " + def_07_FadeIn1 + ", " + def_07_FadeIn2 + ", " + def_07_Extro + ", " + def_07_LoopStart + ", " + def_07_LoopEnd + ", " + def_07_HookStart + ", " + def_07_HookEnd + ", " + def_07_Era + ", " + def_07_Bpm + ", " + def_07_Fit + ", " + def_07_PrimCat + ", " + def_07_HighCat + ", " + def_07_Tempo + ", " + def_07_Mood + ", " + def_07_Texture + ", " + def_07_OpeningMode + ", " + def_07_ClosingMode + ", ";
                        fieldString = fieldString + def_07_StartTempo + ", " + def_07_EndTempo + ", ";
                        fieldString = fieldString + def_07_CanOpen + ", " + def_07_NoPlay + ", " + def_07_NotInList + ", ";
                        fieldString = fieldString + def_07_FilterCommand + ", ";
                        fieldString = fieldString + def_07_FTimeMin + ", " + def_07_FTimeMax + ", " + def_07_RotValue + ", " + def_07_SeTempo + ", " + def_07_Appr + ", " + def_07_WebID + ", ";
                        fieldString = fieldString + def_07_PowerIntroID + ", " + def_07_PowerIntroPos + ", " + def_07_PowerIntroDuck + ", " + def_07_PowerIntroTitle;
                        break;
                    case "S":
                        fieldString = fieldString + def_07_Intro1 + ", " + def_07_NextCue + ", " + def_07_FadeCue + ", ";
                        fieldString = fieldString + def_07_InAutomatic + ", ";
                        fieldString = fieldString + def_07_StartTempo + ", " + def_07_EndTempo + ", ";
                        fieldString = fieldString + def_07_FilterCommand + ", ";
                        fieldString = fieldString + def_00_JingleGroup;
                        break;
                    case "V":
                        fieldString = fieldString + def_00_VoiceGroup;
                        break;
                    case "R":
                        fieldString = fieldString + def_08_VoiceCommand;
                        break;
                }

                insertQuery = insertQuery + fieldString + ")";
                insertQuery = insertQuery + " SELECT ";
                if (actionIs != "clone") insertQuery = insertQuery + selSourceIDField + ", ";
                insertQuery = insertQuery + fieldString;

                insertQuery = insertQuery + " FROM " + selOriginalTable;
                insertQuery = insertQuery + " WHERE " + selSourceIDField + " = " + selID;

                executeQuery_SQL("songs", insertQuery);

                if (actionIs != "clone")
                {
                    deleteQuery = "DELETE FROM " + selOriginalTable + " WHERE " + selSourceIDField + " = " + selID;
                    executeQuery_SQL("songs", deleteQuery);
                }
                else
                {
                    newID = getMaxIDOfTable("", frm42NETDatabase.conSQLSongs, selTargetTable);
                    return newID;
                }

                return 0;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("SETTINGS - ERR", "cloneOrCopyToAnotherTable_AnyTable: " + ex.Message);
                return 0;
            }
        }

        public static string getArchivingPathByFlag(string selFlag)
        {
            try
            {
                string thisArchivingPath = "";

                switch (selFlag)
                {
                    case "D":
                        if (DirExists(defArchivingPath_Songs) == true)
                        {
                            thisArchivingPath = defArchivingPath_Songs;
                        }
                        else
                        {
                            thisArchivingPath = defSongPath.Replace("data-songs", "data-songs-trash");
                            defArchivingPath_Songs = thisArchivingPath;
                            MakeSureDirectoryPathExists(defArchivingPath_Songs);
                            sWriteINI2("Songs", "SoundPath", defArchivingPath_Songs, defCommonSettingsArchiving);
                        }
                        break;

                    case "S":
                        if (DirExists(defArchivingPath_Jingles) == true)
                        {
                            thisArchivingPath = defArchivingPath_Jingles;
                        }
                        else
                        {
                            if (defSignalPath.Contains("data-signals"))
                            {
                                thisArchivingPath = defSignalPath.Replace("data-signals", "data-signals-trash");
                            }
                            else if (defSignalPath.Contains("data-jingles"))
                            {
                                thisArchivingPath = defSignalPath.Replace("data-jingles", "data-jingles-trash");
                            }

                            defArchivingPath_Jingles = thisArchivingPath;
                            MakeSureDirectoryPathExists(defArchivingPath_Jingles);
                            sWriteINI2("Jingles", "SoundPath", defArchivingPath_Jingles, defCommonSettingsArchiving);
                        }
                        break;

                    case "V":
                        if (DirExists(defArchivingPath_Voices) == true)
                        {
                            thisArchivingPath = defArchivingPath_Voices;
                        }
                        else
                        {
                            thisArchivingPath = defVoicePath.Replace("data-voices", "data-voices-trash");

                            defArchivingPath_Voices = thisArchivingPath;
                            MakeSureDirectoryPathExists(defArchivingPath_Voices);
                            sWriteINI2("Voices", "SoundPath", defArchivingPath_Voices, defCommonSettingsArchiving);
                        }
                        break;

                    case "R":
                        if (DirExists(defArchivingPath_Commercials) == true)
                        {
                            thisArchivingPath = defArchivingPath_Commercials;
                        }
                        else
                        {
                            if (defSignalPath.Contains("data-commertials"))
                            {
                                thisArchivingPath = defCommercialPath.Replace("data-commertials", "data-commertials-trash");
                            }
                            else if (defSignalPath.Contains("data-commercials"))
                            {
                                thisArchivingPath = defSignalPath.Replace("data-commercials", "data-commercials-trash");
                            }

                            defArchivingPath_Commercials = thisArchivingPath;
                            MakeSureDirectoryPathExists(defArchivingPath_Commercials);
                            sWriteINI2("Commercials", "SoundPath", defArchivingPath_Commercials, defCommonSettingsArchiving);
                        }
                        break;
                }

                return thisArchivingPath;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("CATCH-ERR", "getArchivingPathByFlag: " + ex.Message);
                return "";
            }
        }

        public static string getSoundPathByFlag(string selFlag)
        {
            try
            {
                string thisSoundPath = "";

                switch (selFlag)
                {
                    case "D":
                        thisSoundPath = defSongPath;
                        break;
                    case "S":
                        thisSoundPath = defSignalPath;
                        break;
                    case "V":
                        thisSoundPath = defVoicePath;
                        break;
                    case "R":
                        thisSoundPath = defCommercialPath;
                        break;
                }

                return thisSoundPath;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("CATCH-ERR", "getSoundPathByFlag: " + ex.Message);
                return "";
            }
        }

        public static void moveFile(string caller, string sourceFile, string targetFile)
        {
            try
            {
                string selTargetPath = "";

                if (sFileExist2(sourceFile) == false) return;
                
                if (sFileExist2(targetFile) == true)
                {
                    removeFileAttr(targetFile);
                    File.Delete(targetFile);
                }
                else
                {
                    selTargetPath = ExtractPath(targetFile);
                    if (selTargetPath.Length > 0 && !selTargetPath.EndsWith("\\")) 
                        selTargetPath = selTargetPath + "\\";
                    MakeSureDirectoryPathExists(selTargetPath);
                }

                File.Move(sourceFile, targetFile);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "moveFile: " + caller + " " + ex.Message);
            }
        }
    }
}

