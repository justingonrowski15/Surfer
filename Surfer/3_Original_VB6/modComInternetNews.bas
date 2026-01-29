Attribute VB_Name = "modComInternetNews"
Option Explicit

' ftp
Public m_GettingDir As Boolean

Public Enabled As Boolean

Public defFTPHost As String
Public defFTPUserName As String
Public defFTPPassword As String
Public defLocalNewsListFile As String
Public defRemoteNewsListFile As String

Public defRemoteNewsThumbnailImagesPath As String
Public defRemoteNewsMainImagesPath As String

Public defFTPRadioID As Integer
Public defFTPRadio As String

Public defFTPNewsEnabled As Integer

Public defFTPNewsLast As Integer
