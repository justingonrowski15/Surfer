Attribute VB_Name = "modComDefinitionsNewMedia"
Option Explicit

' ftp
Public m_GettingDir As Boolean


' ftp common
Public defFTPRadioID As Integer
Public defFTPRadio As String

Public defFTPHost As String
Public defFTPUserName As String
Public defFTPPassword As String

Public defFTPPort  As Integer
Public defFTPTimeout  As Integer

Public defFTPpassiveMode  As Integer

Public defFTPSetDirectoryTimer  As Integer
Public defFTPUploadTimer  As Integer

' ftp orm common
Public defFTPHost_ORM As String
Public defFTPUserName_ORM As String
Public defFTPPassword_ORM As String

Public defFTPPort_ORM  As Integer
Public defFTPTimeout_ORM  As Integer

Public defFTPpassiveMode_ORM  As Integer

Public defFTPSetDirectoryTimer_ORM  As Integer
Public defFTPUploadTimer_ORM  As Integer



Public defDefaultNMVoiceGroup As Integer
Public defDefaultNMRecordGroup As Integer

' enabled
Public defFTPOnAirEnabled As Integer
Public defFTPNewsEnabled As Integer
Public defFTPTVNewsEnabled As Integer
Public defFTPCommercialsEnabled As Integer


Public defFTPMePicPerfEnabled As Integer

' update period
Public defFTPOnAirUpdatePeriod As Integer
Public defFTPNewsUpdatePeriod As Integer
Public defFTPTVNewsUpdatePeriod As Integer
Public defFTPCommercialsUpdatePeriod As Integer


Public defFTPMePicPerfUpdateTime As String


Public defRemoteNewsListPath As String
Public defRemoteNewsThumbnailImagesPath As String
Public defRemoteNewsMainImagesPath As String

' on air
Public defRemoteOnAirFilePath As String
Public defRemoteOnAirPresentersImagesPath As String
Public defRemoteOnAirShowsImagesPath As String
Public defRemoteOnAirPerformersImagesPath As String

Public defFTPOnAirShowSignals As Integer
Public defFTPOnAirShowVoices As Integer
Public defFTPOnAirShowCLX As Integer
Public defFTPOnAirShowMp3 As Integer

Public defOnAirNowFile As String
Public defOnAirUpload10 As String

' tv news
Public defTVNewsFilesPath As String

' orm
Public defRemoteXmlPath_ORM As String

' Web
Public defWebUrl As String
Public defWebScriptsDirectory As String

Public defWebSoundStreamUrl As String   ' added 090726, represents remote path of interviews.... path+year

' MySQL
Public defMySQL_Host As String
Public defMySQL_User As String
Public defMySQL_Password As String
Public defMySQL_Database As String

' use MySQL in programs
Public defMySQL_UseIn_News As Integer   ' update news from News

' MySQL tables news
Public defMySQL_NewsTableField_TableName As String
        
Public defMySQL_NewsTableField_ID As String
Public defMySQL_NewsTableField_NewsID As String
Public defMySQL_NewsTableField_Created As String
Public defMySQL_NewsTableField_Updated As String
Public defMySQL_NewsTableField_ValidFrom As String
Public defMySQL_NewsTableField_ValidTo As String
Public defMySQL_NewsTableField_NewsGroup As String
Public defMySQL_NewsTableField_NewsCategory As String
Public defMySQL_NewsTableField_Editor As String
        
Public defMySQL_NewsTableField_NewsTitle As String
Public defMySQL_NewsTableField_NewsLead As String
Public defMySQL_NewsTableField_NewsText As String
Public defMySQL_NewsTableField_NewsExtendedText As String
Public defMySQL_NewsTableField_NewsPermitted As String
Public defMySQL_NewsTableField_NewsIsTopNews As String
    
Public defMySQL_NewsTableField_NewsInterviewTitle As String
Public defMySQL_NewsTableField_NewsInterviewID As String
