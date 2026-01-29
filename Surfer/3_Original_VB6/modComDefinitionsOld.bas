Attribute VB_Name = "modComDefinitionsOld"
Option Explicit

Public Const defTblSong As String = "t42Song"
Public Const defTblSongDeleted As String = "t42SongDeleted"


Public Const defSongPrmID As String = "ID"
Public Const defSongID As String = "dataID"
Public Const defSoundAdded As String = "sAdded"
Public Const defSoundAddUser As String = "sCreaUser"
Public Const defSoundUpdUser As String = "sUpdUser"
Public Const defSongStockID As String = "stockID"
Public Const defSongTitle As String = "title"

Public Const defSongStartCue As String = "startCue"
Public Const defSongIntro1 As String = "intro1"
Public Const defSongIntro2 As String = "intro2"
Public Const defSongIntro3 As String = "intro3"

Public Const defSongOutro As String = "outro"         ' old

Public Const defSongFadeCue As String = "fadeCue"
Public Const defSongNextCue As String = "nextCue"
Public Const defSongEndCue As String = "endCue"

Public Const defSongMSLength As String = "MSLength"

Public Const defSongDisplayLength As String = "dispLength"
Public Const defSongDisplayIntro1 As String = "dispIntro1"
Public Const defSongDisplayIntro2 As String = "dispIntro2"
Public Const defSongDisplayIntro3 As String = "dispIntro3"

Public Const defSongLoopStart As String = "loopStart"
Public Const defSongLoopEnd As String = "loopEnd"
Public Const defSongSelStart As String = "selectionStart"
Public Const defSongSelEnd As String = "selectionEnd"

Public Const defSongYear As String = "pYear"
Public Const defSongVolume As String = "volume"
Public Const defSongBPM As String = "BPM"

Public Const defSongFit As String = "fit"

Public Const defSongComment1 As String = "comment1"
Public Const defSongComment2 As String = "comment2"
Public Const defSongCurrent As String = "act"
Public Const defSongFilterCommand As String = "sFilter"
Public Const defSongAdditionalPerformers As String = "additPerformers"

' foreign keys
Public Const defSongPerfID As String = "performer1ID"
Public Const defSongPerfID2 As String = "performer2ID"
Public Const defSongLangID As String = "languageID"
Public Const defSongAuthor1 As String = "author1ID"
Public Const defSongAuthor2 As String = "author2ID"
Public Const defSongAuthor3 As String = "author3ID"
Public Const defSongPublisher As String = "publisherID"
Public Const defSongMedia As String = "mediaID"
Public Const defSongCatID As String = "categoryID"
Public Const defSongHighCat As String = "highCatID"
Public Const defSongHighCategory1 As String = "Kiemelt 1"
Public Const defSongHighCategory2 As String = "Kiemelt 2"
Public Const defSongHighCategory3 As String = "Kiemelt 3"
Public Const defSongTempo As String = "tempo"
Public Const defSongStyle As String = "style"
Public Const defSongOpening As String = "openingMode"
Public Const defSongClosing As String = "closingMode"
Public Const defSongStartTempo As String = "startTempo"
Public Const defSongEndTempo As String = "endTempo"

' numeric
Public Const defSongWebID As String = "webID"
Public Const defSongNotInList As String = "else01"     ' is prohibited in list
Public Const defSongPowerIntroID As String = "else02"   ' added 20100805
Public Const defSongPowerIntroPos As String = "else03"  ' added 20100805
Public Const defSongPowerIntroDuck As String = "else04"         ' added 20100805
Public Const defSongElse05 As String = "else05"

' textual
Public Const defSongVersion As String = "else06"
Public Const defSongShortNotice As String = "else07"
Public Const defSongTrackOrder As String = "else08" ' added 20100803
Public Const defSongPowerIntroTitle As String = "else09"     ' added 20100805
Public Const defSongCollab As String = "else10" ' added 20110126

Public Const defSongSelected As String = "selected"
Public Const defSongOntheAir As String = "ontheair"       ' represents now performers selection
Public Const defSongOntheAirTime As String = "onairtime"

Public Const defSongCreated As String = "created"
Public Const defsongUpdated As String = "updated"
Public Const defSongCreaUser As String = "cEditor"
Public Const defSongUpdUser As String = "uEditor"

' new columns
Public Const defSongTitleAlt As String = "titleAlt"
Public Const defSongExtro = "extro"
Public Const defSongCanOpen = "canOpen"
Public Const defSongAppr = "appr"
Public Const defSongIntro4 = "intro4"
Public Const defSongTempoStartEnd = "seTempo"
Public Const defSongTheme = "theme"
Public Const defSongFollowTimeMin = "fTimeMin"
Public Const defSongFollowTimeMax = "fTimeMax"
Public Const defSongMood = "mood"
Public Const defSongTexture = "fullness"
Public Const defSongEra = "era"
Public Const defSongRole = "role"
Public Const defSongPerfID3 = "performer3ID"
Public Const defSongPerfID4 = "performer4ID"
Public Const defSongRotValue As String = "rvalue"
Public Const defSongFadeIn1 As String = "fadeIn1"
Public Const defSongFadeIn2 As String = "fadeIn2"



' performer table
Public Const defSongPerfTable As String = "t42Performer"
Public Const defSongPerfTableID As String = "ID"
Public Const defSongPerformer As String = "Name"
'Public Const defSongPerfSelected As String = "selected"
'Public Const defSongPerfOntheAir As String = "ontheair"
'Public Const defSongPerfOntheAirTime As String = "onairtime"
'Public Const defSongPerfWebID As String = "webID"
'Public Const defSongPerfElse01 As String = "else01"
'Public Const defSongPerfElse02 As String = "else02"
'Public Const defSongPerfElse03 As String = "else03"
'Public Const defSongPerfElse04 As String = "else04"
'Public Const defSongPerfComment As String = "comment"                   '!!! NEW
'Public Const defSongPerfGroup As String = "groupID"   ' not used from 20110127, groups are stored in defSongPerfGroupTable defSongPerfGroupCommand


' preformer group   ' added 20110125
Public Const defSongPerfGroupTable As String = "t42PerformerGroup"
Public Const defSongPerfGroupTableID As String = "ID"
Public Const defSongPerfGroupName As String = "Name"
Public Const defSongPerfGroupCommand As String = "performers"
Public Const defSongPerfGroupElse01 As String = "else01"
Public Const defSongPerfGroupElse02 As String = "else02"
Public Const defSongPerfGroupElse03 As String = "else03"
Public Const defSongPerfGroupElse04 As String = "else04"
Public Const defSongPerfGroupComment As String = "comment"


' author table
Public Const defSongAuthTable As String = "t42Author"
Public Const defSongAuthTableID As String = "ID"
Public Const defSongAuthor As String = "Name"
'Public Const defSongAuthWebID As String = "webID"
'Public Const defSongAuthElse01 As String = "else01"
'Public Const defSongAuthElse02 As String = "else02"
'Public Const defSongAuthElse03 As String = "else03"
'Public Const defSongAuthElse04 As String = "else04"
'
'Public Const defSongAuthComment As String = "comment"               '!!! NEW
'

' language table
Public Const defSongLangTable As String = "t42Lang"
Public Const defSongLangTableID As String = "ID"
Public Const defSongLanguage As String = "Title"

' publisher table
Public Const defSongPublTable As String = "t42Publisher"
Public Const defSongPublID As String = "ID"
Public Const defSongPublisherName As String = "Title"
'Public Const defSongPublWebID As String = "webID"
'Public Const defSongPublElse01 As String = "else01"
'Public Const defSongPublElse02 As String = "else02"
'Public Const defSongPublElse03 As String = "else03"
'Public Const defSongPublElse04 As String = "else04"
'Public Const defSongPublComment As String = "comment"

' media table
Public Const defSongMediaTable As String = "t42Media"
Public Const defSongMediaTableID As String = "ID"
'Public Const defSongMediaTableStockID As String = "stockID"
'Public Const defSongMediaTableType As String = "mediaType"
Public Const defSongMediaName As String = "Title"
'Public Const defSongMediaPerformer1 As String = "performer1ID"
'Public Const defSongMediaPerformer2 As String = "performer2ID"
'Public Const defSongMediaYear As String = "pYear"
'Public Const defSongMediaPublisher As String = "publisher"
'Public Const defSongMediaWebID As String = "webID"
'Public Const defSongMediaElse01 As String = "else01"
'Public Const defSongMediaElse02 As String = "else02"
'Public Const defSongMediaElse03 As String = "else03"
'Public Const defSongMediaElse04 As String = "else04"
'Public Const defSongMediaComment As String = "comment"


' tempo table
Public Const defSongTempoTable As String = "t42Tempo"
Public Const defSongTempoID As String = "ID"
Public Const defSongTempoName As String = "Tempo"

' style table
Public Const defSongStyleTable As String = "t42Style"
Public Const defSongStyleTableID As String = "ID"
Public Const defSongStyleName As String = "Style"

' category table
Public Const defSongCategoryTable As String = "t42Category"
Public Const defSongCategoryTableID As String = "ID"
Public Const defSongCategory As String = "Category"
Public Const defSongCategoryShortTitle As String = "ShortTitle"
Public Const defSongCategoryMaxFreq As String = "maxFreq"
Public Const defSongCategoryMaxFreqPerformer As String = "maxFreqPerf"
Public Const defSongCategoryHourDifference As String = "hourDiff"
Public Const defSongCategoryColor As String = "else01"
Public Const defSongCategoryElse02 As String = "else02"
Public Const defSongCategoryElse03 As String = "else03"
Public Const defSongCategoryElse04 As String = "else04"
Public Const defSongCategoryMaxnum As String = "MaxNum"     ' not used

' mood
Public Const defSongMoodTable = "t42Mood"
Public Const defSongMoodTableID = "ID"
Public Const defSongMoodName = "Mood"

' texture
Public Const defSongTextureTable = "t42Texture"
Public Const defSongTextureTableID = "ID"
Public Const defSongTextureName = "Texture"

' era
Public Const defSongEraTable = "t42Era"
Public Const defSongEraTableID = "ID"
Public Const defSongEraName = "Era"

' role
Public Const defSongRoleTable = "t42Role"
Public Const defSongRoleTableID = "ID"
Public Const defSongRoleName = "Role"

'*************************
'** sound database
'*************************

' signal stuffs
Public Const defTblSignal As String = "dt42Signal"
Public Const defSignalID As String = "ID"
Public Const defSignalTitle As String = "title"
Public Const defSignalMSLength As String = "MSlength"
Public Const defSignalNextCue As String = "nextCue"
Public Const defSignalFadeCue As String = "fadeCue"
Public Const defSignalCreated As String = "created"
Public Const defSignalUpdated As String = "updated"
Public Const defSignalVolume As String = "volume"
Public Const defSignalCreaUser As String = "cEditor"
Public Const defSignalUpdUser As String = "uEditor"
Public Const defSignalInAutomatic As String = "else01"
Public Const defSignalStartTempo As String = "else02"
Public Const defSignalEndTempo As String = "else03"
Public Const defSignalOwnRadio As String = "else04" ' own radio
Public Const defSignalFilterCommand As String = "sFilter"
Public Const defSignalStockID As String = "else05"
Public Const defSignalElse06 As String = "else06"
Public Const defSignalElse07 As String = "else07"
Public Const defSignalElse08 As String = "else08"
Public Const defSignalElse09 As String = "else09"
Public Const defSignalElse10 As String = "else10"
Public Const defSignalIntro As String = "sIntro"

' commercials stuffs
Public Const defSoundTblCommercial = "dt42Commertial"
Public Const defSoundCommercialID = "ID"
Public Const defSoundCommercialTitle = "title"
Public Const defSoundCommercialLength = "length"
Public Const defSoundCommercialMSLength = "MSlength"
Public Const defSoundCommercialCreated = "created"
Public Const defSoundCommercialUpdated = "updated"
Public Const defSoundCommercialCreaUser = "cEditor"
Public Const defSoundCommercialUpdUser = "uEditor"
Public Const defSoundCommercialVolume = "volume"

  ' voice stuffs
Public Const defTblVoice As String = "dt42Voice"
Public Const defTblVoice_Archive As String = "dt42VoiceArchive"
Public Const defVoiceID As String = "ID"
Public Const defVoiceTitle As String = "Title"
Public Const defVoiceMSLength As String = "MSlength"
Public Const defVoiceVolume As String = "volume"
Public Const defVoiceGroup As String = "vGroup"
Public Const defVoiceTaken As String = "taken"
Public Const defVoiceCreated As String = "created"
Public Const defVoiceUpdated As String = "updated"
Public Const defVoiceCreaUser As String = "cEditor"
Public Const defVoiceUpdUser As String = "uEditor"

Public Const defVoiceValidFrom As String = "validFrom"
Public Const defVoiceValidTo As String = "validTo"
Public Const defVoiceDescription As String = "vDescription"
Public Const defVoiceInterviewPerson As String = "vInterviewPerson"

Public Const defVoiceNewMediaGroup As String = "nmGroup"
Public Const defVoiceNewMediaStatus As String = "nmStatus"

