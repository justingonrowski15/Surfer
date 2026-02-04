Attribute VB_Name = "modComDefinitions_News"
Option Explicit

' news feeds
Public Const defTblNews_old As String = "42NewsFeeds"
Public Const defTblNews As String = "t42NewsFeeds"
Public Const defTblNews_archive As String = "t42NewsFeedsArchive"
Public Const defNewsID As String = "ID"
Public Const defNewsID_arch As String = "IDarch"
Public Const defNewsUserIDNR As String = "userIDNR"
Public Const defNewsUserID As String = "userID"
Public Const defNewsGroupID As String = "newsGroupID"
Public Const defNewsTitle As String = "title"
Public Const defNewsHeadlineText As String = "textHeadline"
Public Const defNewsLeadText As String = "textLead"
Public Const defNewsText1 As String = "text1plain"
Public Const defNewsText2 As String = "text2plain"
Public Const defNewsText3 As String = "text3plain"
Public Const defNewsText4 As String = "text4plain"
Public Const defVoiceGroupID As String = "voiceGroupID"
Public Const defNewsSoundID1 As String = "soundID1"
Public Const defNewsSoundID2 As String = "soundID2"
Public Const defNewsSoundID3 As String = "soundID3"
Public Const defNewsSoundID4 As String = "soundID4"
Public Const defSoundAdded1 As String = "soundAdded1"
Public Const defSoundAdded2 As String = "soundAdded2"
Public Const defSoundAdded3 As String = "soundAdded3"
Public Const defSoundAdded4 As String = "soundAdded4"
Public Const defSoundReaderID1 As String = "readerID1"
Public Const defSoundReaderID2 As String = "readerID2"
Public Const defSoundReaderID3 As String = "readerID3"
Public Const defSoundReaderID4 As String = "readerID4"
Public Const defNewsInList As String = "inList"
Public Const defNewsOnInternet As String = "onInternet"
Public Const defNewsOnInternetFromDispo As String = "onInternetFromDispo"
Public Const defNewsOnTV As String = "onTV"
Public Const defNewsOnTVFromDispo As String = "onTVFromDispo"
Public Const defNewsIsPlanned As String = "isPlanned"
Public Const defNewsLastInDispo As String = "lastDispo"
Public Const defNewsImageThumbnail As String = "imageThumb"
Public Const defNewsImageMain As String = "imageMain"
Public Const defNewsValidFrom As String = "validFrom"
Public Const defNewsValidTo As String = "validTo"
Public Const defNewsCreated As String = "created"
Public Const defNewsUpdated As String = "updated"
Public Const defNewsCreaUser As String = "creaEditor"
Public Const defNewsUpdUser As String = "updEditor"

Public Const defNewsCategory As String = "newsCatID"
Public Const defNewsSubCategory As String = "newsSubCatID"

Public Const defNewsKey As String = "newsKey"

Public Const defNewsHeadlineSoundID1 As String = "headlineID1"
Public Const defNewsHeadlineSoundID2 As String = "headlineID2"
Public Const defNewsHeadlineSoundID3 As String = "headlineID3"
Public Const defNewsHeadlineSoundID4 As String = "headlineID4"

Public Const defNewsInterview As String = "itvSoundID"
Public Const defNewsInterviewTitle As String = "itvTitle"
Public Const defNewsInterviewPerson As String = "itvPerson"
Public Const defNewsSource As String = "newsSource"

Public Const defHeadlineSoundAdded1 As String = "headlineAdded1"
Public Const defHeadlineSoundAdded2 As String = "headlineAdded2"
Public Const defHeadlineSoundAdded3 As String = "headlineAdded3"
Public Const defHeadlineSoundAdded4 As String = "headlineAdded4"

Public Const defHeadlineSoundReaderID1 As String = "headlineReader1"
Public Const defHeadlineSoundReaderID2 As String = "headlineReader2"
Public Const defHeadlineSoundReaderID3 As String = "headlineReader3"
Public Const defHeadlineSoundReaderID4 As String = "headlineReader4"

Public Const defNewsRelSource As String = "refSource"

Public Const defNewsContID As String = "contID"
Public Const defNewsContUserID As String = "contUserID"

Public Const defNewsRadioID As String = "radioID"
 

  ' news options readers
 Public Const defTblNewsOptionsReaders_old As String = "42Readers"
 Public Const defTblNewsOptionsReaders As String = "t42Readers"
 Public Const defNewsOptionsReaderPrmID As String = "ID"
 Public Const defNewsOptionsReaderID As String = "UserID"

 ' news options else
 Public Const defTblNewsOptionsElse_old As String = "42NewsOptionsElse"
 Public Const defTblNewsOptionsElse As String = "t42NewsOptionsElse"
 Public Const defNewsOptionsElseID As String = "ID"
 Public Const defNewsOptionsElseTitle As String = "opt_title"
 Public Const defNewsOptionsElseValue As String = "opt_value"



' news dispo archive
Public Const defTblNewsDispo_Archive_old As String = "42NewsDispoArchive"
Public Const defTblNewsDispo_Archive As String = "t42NewsDispoArchive"
Public Const defNewsDispoID_Archive As String = "ID"
Public Const defNewsDispoDay_Archive As String = "DispoDay"
Public Const defNewsDispoRadio_Archive As String = "Radio"
Public Const defNewsDispoBlockID_Archive As String = "BlockID"     ' is uniqID
Public Const defNewsDispoBlockTime_Archive As String = "BlockTime"  ' new column, check on start and update it
Public Const defNewsDispoBlockTitle_Archive As String = "BlockTitle"  ' new column, check on start and update it
Public Const defNewsDispoTitle_Archive As String = "n_Title"
Public Const defNewsDispoNewsID_Archive As String = "n_newsID"
Public Const defNewsDispoCategory_Archive As String = "n_Category"
Public Const defNewsDispoSoundID_Archive As String = "n_SoundID"
Public Const defNewsDispoHeadlineSoundID_Archive As String = "n_HeadlineSoundID"
Public Const defNewsDispoReaderID_Archive As String = "n_SoundReader"
Public Const defNewsDispoCommand_Archive As String = "n_Command"
Public Const defNewsDispoOrder_Archive As String = "n_Order"


' news options
Public Const defTblNewsOptions_old As String = "42NewsOptions"
Public Const defTblNewsOptions As String = "t42NewsOptions"
Public Const defNewsOptionsID As String = "ID"
Public Const defNewsOptionsTitle As String = "Title"
Public Const defNewsOptionsCLXGroupID As String = "CLXGroupID"
Public Const defNewsOptionsCLXGroupTitle As String = "CLXGroupTitle"
Public Const defNewsOptionsVoiceGroupID As String = "VoiceGroupID"
Public Const defNewsOptionsVoiceGroupTitle As String = "VoiceGroupTitle"
Public Const defNewsOptionsIntVoiceGroupID As String = "IntVoiceGroupID"
Public Const defNewsOptionsIntVoiceGroupTitle As String = "IntVoiceGroupTitle"
Public Const defNewsOptionsRadioID As String = "RadioID"

Public Const defNewsOptionsPrefix As String = "Prefix"
Public Const defNewsOptionsCurrent As String = "IsCurrent"


 ' news categories
 Public Const defTblNewsCategories_old As String = "42NewsCategories"
 Public Const defTblNewsCategories As String = "t42NewsCategories"
 Public Const defNewsCategoryID As String = "ID"
 Public Const defNewsCategoryTitle As String = "Category"
 Public Const defNewsCategoryNewsGroupID As String = "newsGroupID"
 Public Const defNewsCategoryCreated As String = "created"
 Public Const defNewsCategoryUpdated As String = "updated"
 Public Const defNewsCategoryCreaUser As String = "creaUser"
 Public Const defNewsCategoryUpdUser As String = "updUser"
 Public Const defNewsCategoryColor As String = "color"
 Public Const defNewsCategoryColorID As String = "colorID"
 

 ' news sub categories
 Public Const defTblNewsSubCategories_old As String = "42NewsSubCategories"
 Public Const defTblNewsSubCategories As String = "t42NewsSubCategories"
 Public Const defNewsSubCategoryID As String = "ID"
 Public Const defNewsSubCategoryTitle As String = "SubCategory"
 Public Const defNewsSubCategoryCreated As String = "created"
 Public Const defNewsSubCategoryUpdated As String = "updated"
 Public Const defNewsSubCategoryCreaUser As String = "creaUser"
 Public Const defNewsSubCategoryUpdUser As String = "updUser"
 Public Const defNewsSubCategoryColor As String = "color"
 Public Const defNewsSubCategoryMainCategoryID As String = "mainCatID"

'*******************************************************************************************
'*** NEWS new 2013.05.01
'*******************************************************************************************
' news blocks
Public Const defTblNewsInBlocks As String = "t42NewsInBlocks"
Public Const defTblNewsInBlocksArchive As String = "t42NewsInBlocksArchive"

Public Const defNewsInBlockTableID As String = "ID"
Public Const defNewsInBlockDay As String = "blockDay"
Public Const defNewsInBlockRadio As String = "blockRadio"
Public Const defNewsInBlockTime As String = "blockTime"
Public Const defNewsInBlockClxUniqID As String = "clxUniqID"
Public Const defNewsInBlockNewsID As String = "newsID"
Public Const defNewsInBlockNewsTitle As String = "newsTitle"
Public Const defNewsInBlockNewsCategory As String = "newsCategory"
Public Const defNewsInBlockReaderUserID As String = "readerUserID"
Public Const defNewsInBlockHeadlineEnabled As String = "headlineEnabled"
Public Const defNewsInBlockItemsEnabled As String = "itemsEnabled"
Public Const defNewsInBlockOrder As String = "newsOrder"

Public Const defTblNewsInBlocksItems As String = "t42NewsInBlockItems"
Public Const defNewsInBlockItemID As String = "ID"
Public Const defNewsInBlockID As String = "newsInBlockID"
Public Const defNewsInBlockUniqID As String = "newsInBlockUniqID"
Public Const defNewsInBlockItemType As String = "itemType"
Public Const defNewsInBlockItemSourceID As String = "itemSourceID"
Public Const defNewsInBlockItemTitle As String = "itemTitle"
Public Const defNewsInBlockItemVoiceID As String = "itemVoiceID"
Public Const defNewsInBlockItemOrder As String = "itemOrder"
