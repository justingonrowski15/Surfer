Attribute VB_Name = "modComDefinitionsSelector"
Option Explicit



' high category As Long
Public defHighCatH1MaxFreq As Long
Public defHighCatH2MaxFreq As Long
Public defHighCatH3MaxFreq As Long
        
Public defHighCatH1MaxFreqPerformer As Long
Public defHighCatH2MaxFreqPerformer As Long
Public defHighCatH3MaxFreqPerformer As Long
        
Public defHighCatH1HourDifference As Long
Public defHighCatH2HourDifference As Long
Public defHighCatH3HourDifference As Long

Public defHighCatH1Color As Long
Public defHighCatH2Color As Long
Public defHighCatH3Color As Long

Public defNonCategoryMaxFreq As Long            ' added 20110204 to ensure, that with category=0 will select items by other conditions
Public defNonCategoryMaxFreqPerformer As Long
Public defNonCategoryHourDifference As Long

Public defSecondTryMaxFreq As Long    '= defNonCategoryMaxFreq  ' added 20110224 for second try max freq
Public defSecondTryMaxFreqPerformer As Long    ' = 7200 '2 clock
Public defSecondTryHourDifference As Long   ' = 7200 '2 clock


' reserve category
Public defReserveCatMaxFreq As Long
Public defReserveCatMaxFreqPerformer As Long
Public defReserveCatHourDifference As Long

Public defReserveCatColor As Long

Public defReserveMaxFreqPerformer As Long
Public defReserveHourDifference As Long

' default signal group
Public defDefaultSignalGroup As Long
Public defSignalFreq As Integer

' selection preference
Public defSelectionPreferenceMode As Integer
Public defSelectionOnNoMatch As Integer
Public defSelectionOnNoMatchForce3rdTry As Integer
        
' signals
Public defSelectionAutomaticSignals As Integer
Public defSelectionSignalSongFollow As Integer

' log selection
Public defSelectionIsLogged As Integer
Public defSelectionLoggedCategory As String
