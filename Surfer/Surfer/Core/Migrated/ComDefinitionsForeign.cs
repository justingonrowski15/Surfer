
namespace Surfer.Core.LegacyLogic
{
    public static class ComDefinitionsForeign
    {
        // tblSong definitions
        public const string m_defTblSong = "tblSong";
        public const string m_defSongPrmID = "ID";
        public const string m_defSongID = "JukeID";
        public const string m_defSongStockID = "userID";

        public const string m_defSongTitle = "Title";

        public const string m_defSongIntro1 = "Free4";
        public const string m_defSongIntro2 = "Free3";
        public const string m_defSongIntro3 = "Free3";

        public const string m_defSongOutro = "MandFade";
        public const string m_defSongLength = "Lgt";
        public const string m_defSongStartCue = "Cue";

        public const string m_defSongYear = "Year";
        public const string m_defSongBPM = "BPM1";
        public const string m_defSongTempo = "Mood";
        public const string m_defSongStartTempo = "BSpeed";
        public const string m_defSongEndTempo = "ESpeed";
        public const string m_defSongOpening = "Opening";
        public const string m_defSongClosing = "Closing";
        public const string m_defSongFit = "Love";
        public const string m_defSongStyle = "Style";
        public const string m_defSongCreated = "ModDate";
        public const string m_defSongUpdated = "free19";
        public const string m_defSongComment1 = "U1";
        public const string m_defSongComment2 = "U2";
        public const string m_defSongCurrent = "Bits";

        public const string m_defSongLoopStart = "free19";
        public const string m_defSongLoopEnd = "free19";
        public const string m_defSongSelStart = "free19";
        public const string m_defSongSelEnd = "free19";

        // foreign keys
        public const string m_defSongPerfID = "Perf1";
        public const string m_defSongPerfID2 = "Perf2";
        public const string m_defSongLangID = "Lang";
        public const string m_defSongAuthor1 = "Auth1";
        public const string m_defSongAuthor2 = "Auth2";
        public const string m_defSongAuthor3 = "Auth3";
        public const string m_defSongPublisher = "Pub";
        public const string m_defSongMedia = "CDID";
        public const string m_defSongCatID = "PrimCat";
        public const string m_defSongCreaUser = "free19";
        public const string m_defSongUpdUser = "free19";

        public const string m_defSongSelected = "free19";
        public const string m_defSongOntheAir = "free19";
        public const string m_defSongOntheAirTime = "free19";

        public const string m_defSongHighCat = "free19";

        // performer table
        public const string m_defSongPerfTable = "tblPerf";
        public const string m_defSongPerfTableID = "ID";
        public const string m_defSongPerformer = "Name";
        public const string m_defSongPerfSelected = "selected";
        public const string m_defSongPerfOntheAir = "ontheair";
        public const string m_defSongPerfOntheAirTime = "onairtime";

        // language table
        public const string m_defSongLangTable = "tblLang";
        public const string m_defSongLangTableID = "ID";
        public const string m_defSongLanguage = "Name";

        // author table
        public const string m_defSongAuthTable = "tblAuth";
        public const string m_defSongAuthTableID = "ID";
        public const string m_defSongAuthor = "Name";

        // publisher table
        public const string m_defSongPublTable = "tblPub";
        public const string m_defSongPublID = "ID";
        public const string m_defSongPublisherName = "Name";

        // media table
        public const string m_defSongMediaTable = "tblCD";
        public const string m_defSongMediaTableID = "ID";
        public const string m_defSongMediaTableStockID = "userID";
        public const string m_defSongMediaTableType = "Type";
        public const string m_defSongMediaName = "Title";
        public const string m_defSongMediaPerformer1 = "Perf1";
        public const string m_defSongMediaPerformer2 = "Perf2";
        public const string m_defSongMediaYear = "Year";
        public const string m_defSongMediaPublisher = "Pub";

        // tempo table
        public const string m_defSongTempoTable = "tblMood";
        public const string m_defSongTempoID = "ID";
        public const string m_defSongTempoName = "Name";

        // style table
        public const string m_defSongStyleTable = "tblStyle";
        public const string m_defSongStyleTableID = "ID";
        public const string m_defSongStyleName = "Name";

        // sound database
        public const string m_defTblRestInfoSong = "tblSong";
        public const string m_defRestInfoSongID = "ID";
        public const string m_defRestInfoSongPerformer = "Perfs";
        public const string m_defRestInfoSongTitle = "Title";
        public const string m_defSongRestCreated = "RecDate";
        public const string m_defSongRestUpdated = "Free42";
        public const string m_defSongRestMSLength = "lengthMS";
        public const string m_defSongRestInfoVolume = "DefLevel";
        public const string m_defSongRestInfoCreaUser = "Free9";
        public const string m_defSongRestInfoUpdUser = "Free9";

        // signal stuffs
        public const string m_defTblSignal = "tblSign";
        public const string m_defSignalID = "ID";
        public const string m_defSignalTitle = "Title";
        public const string m_defSignalLength = "Length";
        public const string m_defSignalMSLength = "LengthMS";
        public const string m_defSignalMSplaylength = "Free42";
        public const string m_defSignalCreated = "RecDate";
        public const string m_defSignalUpdated = "RecDate";
        public const string m_defSignalVolume = "DefLevel";
        public const string m_defSignalCreaUser = "Free9";
        public const string m_defSignalUpdUser = "Free9";

        // commercials stuffs
        public const string m_defTblCommertial = "tblAdv";
        public const string m_defCommertialID = "ID";
        public const string m_defCommertialTitle = "Title";
        public const string m_defCommertialLength = "Length";
        public const string m_defCommertialMSLength = "LengthMS";
        public const string m_defCommertialCreated = "RecDate";
        public const string m_defCommertialUpdated = "Free42";
        public const string m_defCommertialCreaUser = "free9";
        public const string m_defCommertialUpdUser = "free9";
        public const string m_defCommertialVolume = "DefLevel";

        // voice stuffs
        public const string m_defTblVoice = "tblVTX";
        public const string m_defVoiceID = "ID";
        public const string m_defVoiceTitle = "Title";
        public const string m_defVoiceLength = "Length";
        public const string m_defVoiceCreated = "RecDate";
        public const string m_defVoiceUpdated = "Free42";
        public const string m_defVoiceMSLength = "LengthMS";
        public const string m_defVoiceVolume = "DefLevel";
        public const string m_defVoiceGroup = "groupID";
    }
}

