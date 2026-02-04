```csharp
using System;
using System.Data;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class ModComDB_MetaData_Database
    {
        // Voice specific
        public const string defTblVoice = "dt42Voice";
        public const string defTblVoice_Archive = "dt42VoiceArchive";

        // Jingles specific
        public const string defTblJingle = "dt42Jingle";
        public const string defTblJingle_Archive = "dt42JingleArchive";

        // Commercials specific
        public const string defTblCommercialsSound = "dt42Commercials";
        public const string defTblCommercialsSound_Archive = "dt42CommercialsArchive";

        // Songs specific
        public const string defTblSong = "t42Song";
        public const string defTblSong_Archive = "t42SongArchive";

        public const string def_00_ExtMetaID = "md_00_extMetaID";

        // 00_basic
        public const string def_00_ID = "ID";
        public const string def_00_ID_arch = "IDarch";
        public const string def_00_Ages = "md_00_Ages";
        public const string def_00_Mttv = "md_00_Mttv";
        public const string def_00_PublicService = "md_00_PublicService";
        public const string def_00_Origin = "md_00_Origin";

        // Songs
        public const string def_00_DataID = "dataID";

        // Songs and jingles
        public const string def_00_ExtID = "md_00_ExtID";

        public const string def_00_Title = "md_00_Title";
        public const string def_00_TitleType = "md_00_TitleType";
        public const string def_00_TitleAlt = "md_00_TitleAlt";
        public const string def_00_Theme = "md_00_Theme";
        public const string def_00_Version = "md_00_Version";

        public const string def_00_Perf1ID = "md_00_Perf1ID";
        public const string def_00_Perf2ID = "md_00_Perf2ID";
        public const string def_00_Perf3ID = "md_00_Perf3ID";
        public const string def_00_AdditPerformers = "md_00_AdditPerformers";

        public const string def_00_Author1 = "md_00_Author1";
        public const string def_00_Author2 = "md_00_Author2";
        public const string def_00_Author3 = "md_00_Author3";
        public const string def_00_AdditAuthors = "md_00_AdditAuthors";

        public const string def_00_AuthorRole = "md_00_AuthorRole";
        public const string def_00_Publisher = "md_00_Publisher";
        public const string def_00_Language = "md_00_Language";
        public const string def_00_PerfRole = "md_00_PerfRole";
        public const string def_00_CollabMode = "md_00_CollabMode";

        public const string def_00_Editor1 = "md_00_Editor1";
        public const string def_00_Editor2 = "md_00_Editor2";

        // Songs
        public const string def_00_Media = "md_00_Media";
        public const string def_00_MediaTrackOrder = "md_00_MediaTrackOrder";
        public const string def_00_Year = "md_00_Year";

        public const string def_00_MSLength = "md_00_MSLength";
        public const string def_00_Format = "md_00_Format";
        public const string def_00_Volume = "md_00_Volume";
        public const string def_00_FileLength = "md_00_FileLength";

        public const string def_00_FirstDay = "md_00_FirstDay";
        public const string def_00_LastDay = "md_00_LastDay";
        public const string def_00_DayOfDeletion = "md_00_DayOfDeletion";

        // Voices
        public const string def_00_VoiceGroup = "md_00_VoiceGroup";

        // Jingles
        public const string def_00_JingleGroup = "md_00_JingleGroup";

        public const string def_00_IsTaken = "md_00_IsTaken";
        public const string def_00_HasBeenModified = "md_00_hbModified";
        public const string def_00_RadioID = "md_00_RadioID";
        public const string def_00_NewMediaGroup = "md_00_nmGroup";
        public const string def_00_NewMediaStatus = "md_00_nmStatus";

        // New columns 20120515 NMHH
        public const string def_00_M_Ages = "md_00_M_Ages";
        public const string def_00_M_CommunityMediaServiceType = "md_00_M_CommunityMediaServiceType";
        public const string def_00_M_Mttv = "md_00_M_Mttv";
        public const string def_00_M_PublicService = "md_00_M_PublicService";
        public const string def_00_M_ProgramType = "md_00_M_ProgramType";
        public const string def_00_M_Genre = "md_00_M_Genre";
        public const string def_00_M_Origin = "md_00_M_Origin";
        public const string def_00_M_OwnProduction = "md_00_M_OwnProduction";

        // New columns 20120515 Artisjus
        public const string def_00_TitleTranslated = "md_00_TitleTranslated";
        public const string def_00_TitleItem = "md_00_TitleItem";
        public const string def_00_OpusNr = "md_00_OpusNr";
        public const string def_00_Classification = "md_00_Classification";

        // New columns 20120515 other
        public const string def_00_Month = "md_00_Month";

        // 01_contents
        public const string def_01_Text = "md_01_Text";
        public const string def_01_Description = "md_01_Description";
        public const string def_01_ShortInfo = "md_01_ShortInfo";
        public const string def_01_Genre = "md_01_Genre";
        public const string def_01_KeyWords = "md_01_KeyWords";

        // 02_msm
        public const string def_02_Contributor = "md_02_Contributor";
        public const string def_02_ContributorRole = "md_02_ContributorRole";
        public const string def_02_Cast = "md_02_Cast";

        // 03_production
        public const string def_03_RecordDate = "md_03_RecordDate";
        public const string def_03_RecordComputer = "md_03_RecordComputer";
        public const string def_03_RecordMode = "md_03_RecordMode";
        public const string def_03_RecordUser = "md_03_RecorderUser";

        public const string def_03_RecordModifyDate = "md_03_RecordModifyDate";
        public const string def_03_RecordModifyComputer = "md_03_RecordModifyComputer";
        public const string def_03_RecordModifyMode = "md_03_RecordModifyMode";
        public const string def_03_RecordModifyUser = "md_03_RecordModifyUser";

        public const string def_03_DataCreationDate = "md_03_DataCreationDate";
        public const string def_03_DataCreationComputer = "md_03_DataCreationComputer";
        public const string def_03_DataCreationMode = "md_03_DataCreationMode";
        public const string def_03_DataCreationUser = "md_03_DataCreationUser";

        public const string def_03_DataModifyDate = "md_03_DataModifyDate";
        public const string def_03_DataModifyComputer = "md_03_DataModifyComputer";
        public const string def_03_DataModifyMode = "md_03_DataModifyMode";
        public const string def_03_DataModifyUser = "md_03_DataModifyUser";

        public const string def_03_ValidityDate = "md_03_ValidityDate";
        public const string def_03_CopyrightExpirationDate = "md_03_CopyrightExpirationDate";
        public const string def_03_Source = "md_03_Source";
        public const string def_03_SourceHolder = "md_03_SourceHolder";
        public const string def_03_MFNID = "md_03_MFNID";
        public const string def_03_Quality = "md_03_Quality";
        public const string def_03_ArchiveRecorder = "md_03_ArchiveRecorder";
        public const string def_03_Reviewer = "md_03_Reviewer";

        // 04_ontheair
        public const string def_04_OnAirFirstDate = "md_04_OnAirFirstDate";
        public const string def_04_OnAirFirstTime = "md_04_OnAirFirstTime";
        public const string def_04_OnAirFirstRadio = "md_04_OnAirFirstRadio";
        public const string def_04_OnAirLastDate = "md_04_OnAirLastDate";
        public const string def_04_OnAirLastTime = "md_04_OnAirLastTime";
        public const string def_04_OnAirLastRadio = "md_04_OnAirLastRadio";
        public const string def_04_OnAirFurtherDate = "md_04_OnAirFurtherDate";
        public const string def_04_OnAirFurtherTime = "md_04_OnAirFurtherTime";
        public const string def_04_OnAirFurtherRadio = "md_04_OnAirFurtherRadio";

        // 05_contact
        public const string def_05_ContactType = "md_05_ContactType";
        public const string def_05_OriginPlace = "md_05_OriginPlace";
        public const string def_05_OriginTime = "md_05_OriginTime";
        public const string def_05_Rights = "md_05_Rights";
        public const string def_05_PermissionInternal = "md_05_PermissionInternal";
        public const string def_05_PermissionExternal = "md_05_PermissionExternal";

        // 06_remark
        public const string def_06_JobNumber = "md_06_JobNumber";
        public const string def_06_AdditionalInformation = "md_06_AdditionalInformation";
        public const string def_06_EventsLog = "md_06_EventsLog";

        // 07_songs and jingles specific
        public const string def_07_Intro1 = "md_07_Intro1";
        public const string def_07_NextCue = "md_07_NextCue";
        public const string def_07_FadeCue = "md_07_FadeCue";

        // 07_jingle specific
        public const string def_07_InAutomatic = "md_07_InAutomatic";

        // 07_songs specific
        public const string def_07_StartCue = "md_07_StartCue";
        public const string def_07_Intro2 = "md_07_Intro2";
        public const string def_07_Intro3 = "md_07_Intro3";
        public const string def_07_Intro4 = "md_07_Intro4";
        public const string def_07_EndCue = "md_07_EndCue";
        public const string def_07_FadeIn1 = "md_07_FadeIn1";
        public const string def_07_FadeIn2 = "md_07_FadeIn2";
        public const string def_07_Extro = "md_07_Extro";
        public const string def_07_LoopStart = "md_07_LoopStart";
        public const string def_07_LoopEnd = "md_07_LoopEnd";
        public const string def_07_HookStart = "md_07_HookStart";
        public const string def_07_HookEnd = "md_07_HookEnd";
        public const string def_07_Era = "md_07_Era";
        public const string def_07_Bpm = "md_07_Bpm";
        public const string def_07_Fit = "md_07_Fit";
        public const string def_07_Style = "md_07_Style";
        public const string def_07_PrimCat = "md_07_PrimCat";
        public const string def_07_HighCat = "md_07_HighCat";
        public const string def_07_Tempo = "md_07_Tempo";
        public const string def_07_Mood = "md_07_Mood";
        public const string def_07_Texture = "md_07_Texture";
        public const string def_07_OpeningMode = "md_07_OpeningMode";
        public const string def_07_ClosingMode = "md_07_ClosingMode";

        // 07_songs and jingles specific
        public const string def_07_StartTempo = "md_07_StartTempo";
        public const string def_07_EndTempo = "md_07_EndTempo";

        // 07_songs specific
        public const string def_07_CanOpen = "md_07_CanOpen";
        public const string def_07_NoPlay = "md_07_NoPlay";
        public const string def_07_NotInList = "md_07_NotInList";

        // 07_songs and jingles specific
        public const string def_07_FilterCommand = "md_07_FilterCommand";

        // 07_songs specific
        public const string def_07_FTimeMin = "md_07_FTimeMin";
        public const string def_07_FTimeMax = "md_07_FTimeMax";
        public const string def_07_RotValue = "md_07_RotValue";
        public const string def_07_SeTempo = "md_07_SeTempo";
        public const string def_07_Appr = "md_07_Appr";
        public const string def_07_WebID = "md_07_WebID";

        public const string def_07_PowerIntroID = "md_07_PowerIntroID";
        public const string def_07_PowerIntroPos = "md_07_PowerIntroPos";
        public const string def_07_PowerIntroDuck = "md_07_PowerIntroDuck";
        public const string def_07_PowerIntroTitle = "md_07_PowerIntroTitle";

        // 08_commercials specific
        public const string def_08_VoiceCommand = "md_08_VoiceCommand";

        // Foreign key tables
        public const string defMetaDataForeignKeyTable_ID = "ID";
        public const string defMetaDataForeignKeyTable_Title = "title";
        public const string defMetaDataForeignKeyTable_SourceIS = "sourceIS";
        public const string defMetaDataForeignKeyTable_Data = "t_data";
        public const string defMetaDataForeignKeyTable_RadioID = "t_radioID";

        public const string defMetaDataForeignKeyTable_Deleted = "t_deleted";
        public const string defMetaDataForeignKeyTable_DeletedUser = "t_delUser";
        public const string defMetaDataForeignKeyTable_DeletedComputer = "t_delComputer";
        public const string defMetaDataForeignKeyTable_DeletedInfo =
