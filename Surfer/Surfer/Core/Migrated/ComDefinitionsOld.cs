
using System;

namespace Surfer.Core.LegacyLogic
{
    public static class ComDefinitionsOld
    {
        // Song table constants
        public const string defTblSong = "t42Song";
        public const string defTblSongDeleted = "t42SongDeleted";

        // Song field constants
        public const string defSongPrmID = "ID";
        public const string defSongID = "dataID";
        public const string defSoundAdded = "sAdded";
        public const string defSoundAddUser = "sCreaUser";
        public const string defSoundUpdUser = "sUpdUser";
        public const string defSongStockID = "stockID";
        public const string defSongTitle = "title";

        public const string defSongStartCue = "startCue";
        public const string defSongIntro1 = "intro1";
        public const string defSongIntro2 = "intro2";
        public const string defSongIntro3 = "intro3";

        public const string defSongOutro = "outro";

        public const string defSongFadeCue = "fadeCue";
        public const string defSongNextCue = "nextCue";
        public const string defSongEndCue = "endCue";

        public const string defSongMSLength = "MSLength";

        public const string defSongDisplayLength = "dispLength";
        public const string defSongDisplayIntro1 = "dispIntro1";
        public const string defSongDisplayIntro2 = "dispIntro2";
        public const string defSongDisplayIntro3 = "dispIntro3";

        public const string defSongLoopStart = "loopStart";
        public const string defSongLoopEnd = "loopEnd";
        public const string defSongSelStart = "selectionStart";
        public const string defSongSelEnd = "selectionEnd";

        public const string defSongYear = "pYear";
        public const string defSongVolume = "volume";
        public const string defSongBPM = "BPM";

        public const string defSongFit = "fit";

        public const string defSongComment1 = "comment1";
        public const string defSongComment2 = "comment2";
        public const string defSongCurrent = "act";
        public const string defSongFilterCommand = "sFilter";
        public const string defSongAdditionalPerformers = "additPerformers";

        // foreign keys
        public const string defSongPerfID = "performer1ID";
        public const string defSongPerfID2 = "performer2ID";
        public const string defSongLangID = "languageID";
        public const string defSongAuthor1 = "author1ID";
        public const string defSongAuthor2 = "author2ID";
        public const string defSongAuthor3 = "author3ID";
        public const string defSongPublisher = "publisherID";
        public const string defSongMedia = "mediaID";
        public const string defSongCatID = "categoryID";
        public const string defSongHighCat = "highCatID";
        public const string defSongHighCategory1 = "Kiemelt 1";
        public const string defSongHighCategory2 = "Kiemelt 2";
        public const string defSongHighCategory3 = "Kiemelt 3";
        public const string defSongTempo = "tempo";
        public const string defSongStyle = "style";
        public const string defSongOpening = "openingMode";
        public const string defSongClosing = "closingMode";
        public const string defSongStartTempo = "startTempo";
        public const string defSongEndTempo = "endTempo";

        // numeric
        public const string defSongWebID = "webID";
        public const string defSongNotInList = "else01";
        public const string defSongPowerIntroID = "else02";
        public const string defSongPowerIntroPos = "else03";
        public const string defSongPowerIntroDuck = "else04";
        public const string defSongElse05 = "else05";

        // textual
        public const string defSongVersion = "else06";
        public const string defSongShortNotice = "else07";
        public const string defSongTrackOrder = "else08";
        public const string defSongPowerIntroTitle = "else09";
        public const string defSongCollab = "else10";

        public const string defSongSelected = "selected";
        public const string defSongOntheAir = "ontheair";
        public const string defSongOntheAirTime = "onairtime";

        public const string defSongCreated = "created";
        public const string defsongUpdated = "updated";
        public const string defSongCreaUser = "cEditor";
        public const string defSongUpdUser = "uEditor";

        // new columns
        public const string defSongTitleAlt = "titleAlt";
        public const string defSongExtro = "extro";
        public const string defSongCanOpen = "canOpen";
        public const string defSongAppr = "appr";
        public const string defSongIntro4 = "intro4";
        public const string defSongTempoStartEnd = "seTempo";
        public const string defSongTheme = "theme";
        public const string defSongFollowTimeMin = "fTimeMin";
        public const string defSongFollowTimeMax = "fTimeMax";
        public const string defSongMood = "mood";
        public const string defSongTexture = "fullness";
        public const string defSongEra = "era";
        public const string defSongRole = "role";
        public const string defSongPerfID3 = "performer3ID";
        public const string defSongPerfID4 = "performer4ID";
        public const string defSongRotValue = "rvalue";
        public const string defSongFadeIn1 = "fadeIn1";
        public const string defSongFadeIn2 = "fadeIn2";

        // performer table
        public const string defSongPerfTable = "t42Performer";
        public const string defSongPerfTableID = "ID";
        public const string defSongPerformer = "Name";

        // performer group
        public const string defSongPerfGroupTable = "t42PerformerGroup";
        public const string defSongPerfGroupTableID = "ID";
        public const string defSongPerfGroupName = "Name";
        public const string defSongPerfGroupCommand = "performers";
        public const string defSongPerfGroupElse01 = "else01";
        public const string defSongPerfGroupElse02 = "else02";
        public const string defSongPerfGroupElse03 = "else03";
        public const string defSongPerfGroupElse04 = "else04";
        public const string defSongPerfGroupComment = "comment";

        // author table
        public const string defSongAuthTable = "t42Author";
        public const string defSongAuthTableID = "ID";
        public const string defSongAuthor = "Name";

        // language table
        public const string defSongLangTable = "t42Lang";
        public const string defSongLangTableID = "ID";
        public const string defSongLanguage = "Title";

        // publisher table
        public const string defSongPublTable = "t42Publisher";
        public const string defSongPublID = "ID";
        public const string defSongPublisherName = "Title";

        // media table
        public const string defSongMediaTable = "t42Media";
        public const string defSongMediaTableID = "ID";
        public const string defSongMediaName = "Title";

        // tempo table
        public const string defSongTempoTable = "t42Tempo";
        public const string defSongTempoID = "ID";
        public const string defSongTempoName = "Tempo";

        // style table
        public const string defSongStyleTable = "t42Style";
        public const string defSongStyleTableID = "ID";
        public const string defSongStyleName = "Style";

        // category table
        public const string defSongCategoryTable = "t42Category";
        public const string defSongCategoryTableID = "ID";
        public const string defSongCategory = "Category";
        public const string defSongCategoryShortTitle = "ShortTitle";
        public const string defSongCategoryMaxFreq = "maxFreq";
        public const string defSongCategoryMaxFreqPerformer = "maxFreqPerf";
        public const string defSongCategoryHourDifference = "hourDiff";
        public const string defSongCategoryColor = "else01";
        public const string defSongCategoryElse02 = "else02";
        public const string defSongCategoryElse03 = "else03";
        public const string defSongCategoryElse04 = "else04";
        public const string defSongCategoryMaxnum = "MaxNum";

        // mood
        public const string defSongMoodTable = "t42Mood";
        public const string defSongMoodTableID = "ID";
        public const string defSongMoodName = "Mood";

        // texture
        public const string defSongTextureTable = "t42Texture";
        public const string defSongTextureTableID = "ID";
        public const string defSongTextureName = "Texture";

        // era
        public const string defSongEraTable = "t42Era";
        public const string defSongEraTableID = "ID";
        public const string defSongEraName = "Era";

        // role
        public const string defSongRoleTable = "t42Role";
        public const string defSongRoleTableID = "ID";
        public const string defSongRoleName = "Role";

        // signal stuffs
        public const string defTblSignal = "dt42Signal";
        public const string defSignalID = "ID";
        public const string defSignalTitle = "title";
        public const string defSignalMSLength = "MSlength";
        public const string defSignalNextCue = "nextCue";
        public const string defSignalFadeCue = "fadeCue";
        public const string defSignalCreated = "created";
        public const string defSignalUpdated = "updated";
        public const string defSignalVolume = "volume";
        public const string defSignalCreaUser = "cEditor";
        public const string defSignalUpdUser = "uEditor";
        public const string defSignalInAutomatic = "else01";
        public const string defSignalStartTempo = "else02";
        public const string defSignalEndTempo = "else03";
        public const string defSignalOwnRadio = "else04";
        public const string defSignalFilterCommand = "sFilter";
        public const string defSignalStockID = "else05";
        public const string defSignalElse06 = "else06";
        public const string defSignalElse07 = "else07";
        public const string defSignalElse08 = "else08";
        public const string defSignalElse09 = "else09";
        public const string defSignalElse10 = "else10";
        public const string defSignalIntro = "sIntro";

        // commercials stuffs
        public const string defSoundTblCommercial = "dt42Commertial";
        public const string defSoundCommercialID = "ID";
        public const string defSoundCommercialTitle = "title";
        public const string defSoundCommercialLength = "length";
        public const string defSoundCommercialMSLength = "MSlength";
        public const string defSoundCommercialCreated = "created";
        public const string defSoundCommercialUpdated = "updated";
        public const string defSoundCommercialCreaUser = "cEditor";
        public const string defSoundCommercialUpdUser = "uEditor";
        public const string defSoundCommercialVolume = "volume";

        // voice stuffs
        public const string defTblVoice = "dt42Voice";
        public const string defTblVoice_Archive = "dt42VoiceArchive";
        public const string defVoiceID = "ID";
        public const string defVoiceTitle = "Title";
        public const string defVoiceMSLength = "MSlength";
        public const string defVoiceVolume = "volume";
        public const string defVoiceGroup = "vGroup";
        public const string defVoiceTaken = "taken";
        public const string defVoiceCreated = "created";
        public const string defVoiceUpdated = "updated";
        public const string defVoiceCreaUser = "cEditor";
        public const string defVoiceUpdUser = "uEditor";

        public const string defVoiceValidFrom = "validFrom";
        public const string defVoiceValidTo = "validTo";
        public const string defVoiceDescription = "vDescription";
        public const string defVoiceInterviewPerson = "vInterviewPerson";

        public const string defVoiceNewMediaGroup = "nmGroup";
        public const string defVoiceNewMediaStatus = "nmStatus";
    }
}

