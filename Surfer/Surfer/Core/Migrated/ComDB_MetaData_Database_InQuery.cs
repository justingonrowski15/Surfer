```csharp
using System;
using System.Text;
using Microsoft.Data.SqlClient;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDB_MetaData_Database_InQuery
    {
        public static string songFlxQuery_PlaylistEditor(string searchFormQuery = "")
        {
            try
            {
                StringBuilder query = new StringBuilder();
                
                query.Append("select ")
                     .Append(def_00_Title).Append(" AS TIF")
                     .Append(", ").Append(def_00_Title).Append(" AS fk2")
                     .Append(", ").Append(def_00_Title).Append(" AS fk3")
                     .Append(", ").Append(def_00_ID)
                     .Append(", ").Append(def_00_DataID)
                     .Append(", ").Append(def_00_Perf1ID)
                     .Append(", ").Append(def_00_Perf2ID)
                     .Append(", ").Append(def_07_StartCue)
                     .Append(", ").Append(def_07_Intro1)
                     .Append(", ").Append(def_07_Intro2).Append(", ").Append(def_07_Intro3).Append(", ").Append(def_07_FadeCue)
                     .Append(", ").Append(def_07_NextCue)
                     .Append(", ").Append(def_07_EndCue)
                     .Append(", ").Append(def_00_MSLength)
                     .Append(", ").Append(def_03_RecordDate).Append(", ").Append(def_03_RecordUser).Append(", ").Append(def_03_RecordModifyUser)
                     .Append(", ").Append(def_07_PrimCat).Append(", ").Append(def_00_Year).Append(", ").Append(def_00_Language).Append(", ").Append(def_07_NoPlay).Append(", ").Append(def_07_Style)
                     .Append(", ").Append(def_07_Tempo).Append(", ").Append(def_07_StartTempo).Append(", ").Append(def_07_EndTempo).Append(", ").Append(def_07_OpeningMode).Append(", ").Append(def_07_ClosingMode)
                     .Append(", ").Append(def_07_Fit).Append(", ").Append(def_07_Bpm)
                     .Append(", ").Append(def_00_Media).Append(", ").Append(def_00_Publisher)
                     .Append(", ").Append(def_00_Author1).Append(", ").Append(def_00_Author2).Append(", ").Append(def_00_Author3)
                     .Append(", ").Append(def_00_Volume)
                     .Append(", ").Append(def_07_LoopStart).Append(", ").Append(def_07_LoopEnd).Append(", ").Append(def_07_HookStart).Append(", ").Append(def_07_HookEnd)
                     .Append(", ").Append(def_07_HighCat).Append(", ").Append(def_03_DataCreationDate).Append(", ").Append(def_03_DataModifyDate).Append(", ").Append(def_00_PerfRole).Append(", ").Append(def_07_FilterCommand).Append(", ").Append(def_00_ExtID).Append(", ").Append(def_00_AdditPerformers).Append(", ").Append(def_00_Version).Append(", ").Append(def_01_Description).Append(", ").Append(def_01_ShortInfo).Append(", ").Append(def_00_MediaTrackOrder).Append(", ").Append(def_07_PowerIntroID).Append(", ").Append(def_07_PowerIntroPos).Append(", ").Append(def_07_PowerIntroDuck).Append(", ").Append(def_07_PowerIntroTitle)
                     .Append(", ").Append(def_00_Perf3ID).Append(", ").Append(def_00_CollabMode)
                     .Append(" From ").Append(defTblSong);
                
                query.Append(" WHERE ").Append(def_00_ID).Append(" > 0");
                
                if (searchFormQuery != "SELECTOR")
                {
                    query.Append(CreateInQuery_Songs());
                    
                    if (!string.IsNullOrEmpty(searchFormQuery))
                    {
                        query.Append(searchFormQuery);
                    }
                }
                
                query.Append(" Order By ").Append(def_00_ID).Append(" DESC");
                
                return query.ToString();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Options songFlxQuery_PlaylistEditor " + ex.Message);
                return string.Empty;
            }
        }

        public static string songFlxSearchedQuery_PlaylistEditor(string searchString)
        {
            try
            {
                StringBuilder query = new StringBuilder();
                
                query.Append("select ")
                     .Append(def_00_Title).Append(" AS TIF")
                     .Append(", ").Append(def_00_Title).Append(" AS fk1")
                     .Append(", ").Append(def_00_Title).Append(" AS fk2")
                     .Append(", ").Append(def_00_ID)
                     .Append(", ").Append(def_00_DataID)
                     .Append(", ").Append(def_00_Perf1ID)
                     .Append(", ").Append(def_00_Perf2ID)
                     .Append(", ").Append(def_07_StartCue)
                     .Append(", ").Append(def_07_Intro1).Append(", ").Append(def_07_Intro2).Append(", ").Append(def_07_Intro3).Append(", ").Append(def_07_FadeCue)
                     .Append(", ").Append(def_07_NextCue).Append(", ").Append(def_07_EndCue)
                     .Append(", ").Append(def_00_MSLength)
                     .Append(", ").Append(def_03_RecordDate).Append(", ").Append(def_03_RecordUser).Append(", ").Append(def_03_RecordModifyUser)
                     .Append(", ").Append(def_07_PrimCat).Append(", ").Append(def_00_Year).Append(", ").Append(def_00_Language).Append(", ").Append(def_07_NoPlay).Append(", ").Append(def_07_Style)
                     .Append(", ").Append(def_07_Tempo).Append(", ").Append(def_07_StartTempo).Append(", ").Append(def_07_EndTempo).Append(", ").Append(def_07_OpeningMode).Append(", ").Append(def_07_ClosingMode)
                     .Append(", ").Append(def_07_Fit).Append(", ").Append(def_07_Bpm)
                     .Append(", ").Append(def_00_Media).Append(", ").Append(def_00_Publisher)
                     .Append(", ").Append(def_00_Author1).Append(", ").Append(def_00_Author2).Append(", ").Append(def_00_Author3)
                     .Append(", ").Append(def_00_Volume)
                     .Append(", ").Append(def_07_LoopStart).Append(", ").Append(def_07_LoopEnd).Append(", ").Append(def_07_HookStart).Append(", ").Append(def_07_HookEnd)
                     .Append(", ").Append(def_07_HighCat).Append(", ").Append(def_03_DataCreationDate).Append(", ").Append(def_03_DataModifyDate).Append(", ").Append(def_00_PerfRole).Append(", ").Append(def_07_FilterCommand).Append(", ").Append(def_00_ExtID).Append(", ").Append(def_00_AdditPerformers).Append(", ").Append(def_00_Version).Append(", ").Append(def_01_Description).Append(", ").Append(def_01_ShortInfo).Append(", ").Append(def_00_MediaTrackOrder).Append(", ").Append(def_07_PowerIntroID).Append(", ").Append(def_07_PowerIntroPos).Append(", ").Append(def_07_PowerIntroDuck).Append(", ").Append(def_07_PowerIntroTitle)
                     .Append(", ").Append(def_00_Perf3ID).Append(", ").Append(def_00_CollabMode)
                     .Append(" From ").Append(defTblSong);
                
                query.Append(" WHERE ").Append(def_00_ID).Append(" > 0 ");
                query.Append(CreateInQuery_Songs());
                query.Append(searchString);
                query.Append(" Order By ").Append(def_00_ID).Append(" DESC");
                
                return query.ToString();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "Options songFlxSearchedQuery_PlaylistEditor " + ex.Message);
                return string.Empty;
            }
        }

        public static string voiceQueryPlaylistEditor(long ID, string pattern, int itemCount, long createdFrom, long createdTo, string selTable, string searchFormQuery = "")
        {
            try
            {
                StringBuilder query = new StringBuilder();
                
                query.Append("select top ").Append(itemCount).Append(" ")
                     .Append(def_00_Title).Append(" AS Voice")
                     .Append(", ").Append(def_00_Title).Append(" AS Hossz")
                     .Append(", ").Append(def_00_MSLength).Append(" AS itsMSlength")
                     .Append(", ").Append(def_00_ID).Append(" AS itsID")
                     .Append(", ").Append(def_00_MSLength).Append(" AS isTaken")
                     .Append(", ").Append(def_00_Volume).Append(" AS itsvolume")
                     .Append(", ").Append(def_03_RecordDate).Append(" AS itcreated")
                     .Append(", ").Append(def_03_RecordModifyDate).Append(" AS itupdated")
                     .Append(", ").Append(def_00_FirstDay)
                     .Append(", ").Append(def_00_LastDay)
                     .Append(", ").Append(def_00_DayOfDeletion)
                     .Append(" From ").Append(selTable);
                
                query.Append(" Where ").Append(def_00_ID).Append(" > 0");
                
                if (ID > 0)
                {
                    query.Append(" AND ").Append(def_00_VoiceGroup).Append(" = ").Append(ID);
                }
                else
                {
                    query.Append(CreateInQuery_Voices());
                }
                
                if (!string.IsNullOrEmpty(pattern))
                {
                    query.Append(" AND ").Append(def_00_Title).Append(" Like '%").Append(pattern).Append("%'");
                }
                
                if (createdFrom > 0 || createdTo > 0)
                {
                    query.Append(" AND  ").Append(def_03_RecordDate).Append(" >= ").Append(createdFrom);
                    query.Append(" AND  ").Append(def_03_RecordDate).Append(" <= ").Append(createdTo);
                }
                
                if (!string.IsNullOrEmpty(searchFormQuery))
                {
                    query.Append(searchFormQuery);
                }
                
                query.Append(" Order By ").Append(def_00_ID).Append(" DESC");
                
                return query.ToString();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "voiceQueryPlaylistEditor: " + ex.Message);
                return string.Empty;
            }
        }

        public static string voiceQuerySimpleCLX(long groupID, int itemCount)
        {
            try
            {
                if (itemCount < 10) itemCount = 50;
                
                StringBuilder query = new StringBuilder();
                
                query.Append("select top ").Append(itemCount).Append(" ")
                     .Append(def_00_Title).Append(" AS Voice")
                     .Append(", ").Append(def_00_Title).Append(" AS fk2")
                     .Append(", ").Append(def_00_ID).Append("")
                     .Append(", ").Append(def_00_MSLength)
                     .Append(", ").Append(def_03_RecordModifyDate).Append(" AS fk3")
                     .Append(", ").Append(def_00_FirstDay)
                     .Append(", ").Append(def_00_LastDay)
                     .Append(", ").Append(def_00_DayOfDeletion)
                     .Append(" From ").Append(defTblVoice);
                
                query.Append(" Where ").Append(def_00_ID).Append(" > 0");
                
                if (groupID > 0)
                {
                    query.Append(" AND ").Append(def_00_VoiceGroup).Append(" = ").Append(groupID);
                }
                else
                {
                    query.Append(CreateInQuery_Voices());
                }
                
                query.Append(" Order By ").Append(def_00_ID).Append(" DESC");
                
                return query.ToString();
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "voiceQuerySimpleCLX: " + ex.Message);
                return string.Empty;
            }
        }

        public static string CreateInQuery_Songs()
        {
            try
            {
                StringBuilder query = new StringBuilder();
                string inQuery = QUERY_IN_AllEnabledAndNotDeleted(0) + QUERY_IN_NonCategorized(0);
                
                inQuery = inQuery.Trim();
                
                if (inQuery.EndsWith(","))
                {
                    inQuery = inQuery.Substring(0, inQuery.Length - 1);
                }
                
                if (inQuery.Length > 0)
                {
                    query.Append(" AND ").Append(def_07_PrimCat).Append(" IN (").Append(inQuery).Append(")");
                }
                else
                {
                    query.Append(" AND
