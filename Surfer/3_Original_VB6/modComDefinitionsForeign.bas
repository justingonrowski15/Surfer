Attribute VB_Name = "modComDefinitionsForeign"
'***************************************************************************************'
'*
'*
'* DEFINITIONS
'*
'*
'***************************************************************************************'
Public Const m_defTblSong = "tblSong"
Public Const m_defSongPrmID = "ID"
Public Const m_defSongID = "JukeID"
Public Const m_defSongStockID = "userID"

Public Const m_defSongTitle = "Title"

Public Const m_defSongIntro1 = "Free4"
Public Const m_defSongIntro2 = "Free3"
Public Const m_defSongIntro3 = "Free3"

Public Const m_defSongOutro = "MandFade"
Public Const m_defSongLength = "Lgt"
Public Const m_defSongStartCue = "Cue"


Public Const m_defSongYear = "Year"
Public Const m_defSongBPM = "BPM1"
Public Const m_defSongTempo = "Mood"
Public Const m_defSongStartTempo = "BSpeed"
Public Const m_defSongEndTempo = "ESpeed"
Public Const m_defSongOpening = "Opening"
Public Const m_defSongClosing = "Closing"
Public Const m_defSongFit = "Love"
Public Const m_defSongStyle = "Style"
Public Const m_defSongCreated = "ModDate"
Public Const m_defSongUpdated = "free19"  ' symbolic
Public Const m_defSongComment1 = "U1"
Public Const m_defSongComment2 = "U2"
Public Const m_defSongCurrent = "Bits"
 
Public Const m_defSongLoopStart = "free19"  ' symbolic
Public Const m_defSongLoopEnd = "free19"
Public Const m_defSongSelStart = "free19"
Public Const m_defSongSelEnd = "free19"

' foreign keys
Public Const m_defSongPerfID = "Perf1"
Public Const m_defSongPerfID2 = "Perf2"
Public Const m_defSongLangID = "Lang"
Public Const m_defSongAuthor1 = "Auth1"
Public Const m_defSongAuthor2 = "Auth2"
Public Const m_defSongAuthor3 = "Auth3"
Public Const m_defSongPublisher = "Pub"
Public Const m_defSongMedia = "CDID"
Public Const m_defSongCatID = "PrimCat"
Public Const m_defSongCreaUser = "free19"  ' symbolic
Public Const m_defSongUpdUser = "free19"

Public Const m_defSongSelected = "free19"
Public Const m_defSongOntheAir = "free19"
Public Const m_defSongOntheAirTime = "free19"

Public Const m_defSongHighCat = "free19"

' performer table
Public Const m_defSongPerfTable = "tblPerf"
Public Const m_defSongPerfTableID = "ID"
Public Const m_defSongPerformer = "Name"
Public Const m_defSongPerfSelected = "selected"
Public Const m_defSongPerfOntheAir = "ontheair"
Public Const m_defSongPerfOntheAirTime = "onairtime"

' language table
Public Const m_defSongLangTable = "tblLang"
Public Const m_defSongLangTableID = "ID"
Public Const m_defSongLanguage = "Name"

' author table
Public Const m_defSongAuthTable = "tblAuth"
Public Const m_defSongAuthTableID = "ID"
Public Const m_defSongAuthor = "Name"

' publisher table
Public Const m_defSongPublTable = "tblPub"
Public Const m_defSongPublID = "ID"
Public Const m_defSongPublisherName = "Name"

' media table
Public Const m_defSongMediaTable = "tblCD"
Public Const m_defSongMediaTableID = "ID"
Public Const m_defSongMediaTableStockID = "userID"
Public Const m_defSongMediaTableType = "Type"
Public Const m_defSongMediaName = "Title"
Public Const m_defSongMediaPerformer1 = "Perf1"
Public Const m_defSongMediaPerformer2 = "Perf2"
Public Const m_defSongMediaYear = "Year"
Public Const m_defSongMediaPublisher = "Pub"

' tempo table
Public Const m_defSongTempoTable = "tblMood"
Public Const m_defSongTempoID = "ID"
Public Const m_defSongTempoName = "Name"

' style table
Public Const m_defSongStyleTable = "tblStyle"
Public Const m_defSongStyleTableID = "ID"
Public Const m_defSongStyleName = "Name"

'*************************
'** sound database
'*************************

'Public Const m_defRestInfoSongDatabase   path is in INI file
Public Const m_defTblRestInfoSong = "tblSong"
Public Const m_defRestInfoSongID = "ID"
Public Const m_defRestInfoSongPerformer = "Perfs"
Public Const m_defRestInfoSongTitle = "Title"
Public Const m_defSongRestCreated = "RecDate"
Public Const m_defSongRestUpdated = "Free42" ' just symbolic
Public Const m_defSongRestMSLength = "lengthMS"
Public Const m_defSongRestInfoVolume = "DefLevel"
Public Const m_defSongRestInfoCreaUser = "Free9"  ' just symbolic
Public Const m_defSongRestInfoUpdUser = "Free9"

' signal stuffs
Public Const m_defTblSignal = "tblSign"
Public Const m_defSignalID = "ID"
Public Const m_defSignalTitle = "Title"
Public Const m_defSignalLength = "Length"
Public Const m_defSignalMSLength = "LengthMS"
Public Const m_defSignalMSplaylength = "Free42"
Public Const m_defSignalCreated = "RecDate"
Public Const m_defSignalUpdated = "RecDate"
Public Const m_defSignalVolume = "DefLevel"
Public Const m_defSignalCreaUser = "Free9"  ' just symbolic
Public Const m_defSignalUpdUser = "Free9"

' commercials stuffs
Public Const m_defTblCommertial = "tblAdv"
Public Const m_defCommertialID = "ID"
Public Const m_defCommertialTitle = "Title"
Public Const m_defCommertialLength = "Length"
Public Const m_defCommertialMSLength = "LengthMS"
Public Const m_defCommertialCreated = "RecDate"
Public Const m_defCommertialUpdated = "Free42"
Public Const m_defCommertialCreaUser = "free9"  ' just symbolic
Public Const m_defCommertialUpdUser = "free9"
Public Const m_defCommertialVolume = "DefLevel"

' voice stuffs
Public Const m_defTblVoice = "tblVTX"
Public Const m_defVoiceID = "ID"
Public Const m_defVoiceTitle = "Title"
Public Const m_defVoiceLength = "Length"
Public Const m_defVoiceCreated = "RecDate"
Public Const m_defVoiceUpdated = "Free42"
Public Const m_defVoiceMSLength = "LengthMS"
Public Const m_defVoiceVolume = "DefLevel"
Public Const m_defVoiceGroup = "groupID"


