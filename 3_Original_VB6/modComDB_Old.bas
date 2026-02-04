Attribute VB_Name = "modComDB_Old"
Option Explicit

Public dbpStructures As String
Public dbpMain As String
Public dbpNews As String
Public dbpCommercials As String
Public dbpNewMedia As String
Public dbpErrors As String
Public dbpAirLog As String
Public dbpProgram As String
Public dbpPlayer As String
Public dbpProfiles As String

' tables to alter to allow null
' voices:
   'rs(defVoiceValidFrom) = 0
    'rs(defVoiceValidTo) = 0
    
    'rs(defVoiceInterviewPerson) = 0
    'rs(defVoiceNewMediaGroup) = 0

Public Sub setDBP()
On Error GoTo ErrorHandler
 
    dbpStructures = "erutcurts"
    dbpMain = "esabatad"
    dbpNews = "swen"
    dbpCommercials = "slaitremmoc"
    dbpNewMedia = "aidemwen"
    dbpErrors = "srorre"
    dbpAirLog = "golria"
    dbpProgram = "margorp"
    dbpPlayer = "reyalp"
    dbpProfiles = "seliforpoidar"
    
Exiting:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setDBP: " & Err.Number)
    Resume Exiting
End Sub

