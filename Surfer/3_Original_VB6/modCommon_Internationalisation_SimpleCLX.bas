Attribute VB_Name = "modCommon_Internationalisation_SimpleCLX"
Option Explicit


' interaction
Public sysCaptions_simpleclx_log(30) As String

Public sysCaptions_simpleclx_warning(20) As String
Public sysCaptions_simpleclx_question(20) As String
Public sysCaptions_simpleclx_expression(50) As String


Public Sub setLanguage(index As Integer)
On Error GoTo ErrorHandler
    
    Select Case index
        Case 0
            setLanguageCommon_Hungarian
            setLanguageSimpleCLX_Hungarian
            setLanguageMetadata_Hungarian
            setLanguagePermissions_Hungarian
        Case Else
            setLanguageCommon_English
            setLanguageSimpleCLX_English
            setLanguageMetadata_English
            setLanguagePermissions_English
    End Select
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguage: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setLanguageSimpleCLX_English()
On Error GoTo ErrorHandler
    
    sysCaptions_simpleclx_log(1) = "Deleted files in backup dir"
    sysCaptions_simpleclx_log(2) = "Can't delete files in backup folder!"
    sysCaptions_simpleclx_log(3) = "No early arrived files"""
    sysCaptions_simpleclx_log(4) = "Early files moved back"
    sysCaptions_simpleclx_log(5) = "Later files moved back"
    sysCaptions_simpleclx_log(6) = "Can't copy file"
    sysCaptions_simpleclx_log(7) = "*Régi mûsor"
    sysCaptions_simpleclx_log(8) = "Nincs még mûsor ezen a napon"
    sysCaptions_simpleclx_log(9) = "Mûsorban nincs ilyen maszk"
    sysCaptions_simpleclx_log(10) = "Második kisérlet"
    
    sysCaptions_simpleclx_log(11) = "Nem sikerült létrehozni a fájlt"
    sysCaptions_simpleclx_log(12) = "Átkerült a LATER mappába"
    sysCaptions_simpleclx_log(13) = "Mûsorban nincs ilyen Wav"
    sysCaptions_simpleclx_log(14) = "Nem sikerült létrehozni a mappát"
    sysCaptions_simpleclx_log(15) = "Feldolgoznám a fájlt, de csak teszt üzemmód"
    sysCaptions_simpleclx_log(16) = "Egy korábbi nap fájlja érkezett"
    sysCaptions_simpleclx_log(17) = "Nincs egyetlen definiált import maszk sem"
    sysCaptions_simpleclx_log(18) = "A fájl nem felelt meg egyik maszknak sem"
    sysCaptions_simpleclx_log(19) = ""
    sysCaptions_simpleclx_log(20) = ""
    
    
    
     
    '*******************************************************************************
    '*** INTERACTION warning english
    '*******************************************************************************
    'sysCaptions_simpleclx_warning(0) = defApplicationName & " is already running !"
    sysCaptions_simpleclx_warning(1) = "Invalid path!"
    sysCaptions_simpleclx_warning(2) = "Can't find folder: "
    sysCaptions_simpleclx_warning(3) = "Folder is empty: "
    sysCaptions_simpleclx_warning(4) = "Please, check selected path!"
    sysCaptions_simpleclx_warning(5) = "None selected sound!"
    
    sysCaptions_simpleclx_warning(6) = "Default source and target DATA folders must differ!"
    sysCaptions_simpleclx_warning(7) = "*A backup mappa nem egyezhet meg az import mappával!"
    sysCaptions_simpleclx_warning(8) = "*Nem sikerült létrehozni a backup mappát"
    sysCaptions_simpleclx_warning(9) = "*Nem sikerült létrehozni a BACKUPWAV mappát"
     
    sysCaptions_simpleclx_warning(10) = "You have selected CLX as output type, you don't have to specify clx import folder\nPlease, enter output file name or pattern!"
    sysCaptions_simpleclx_warning(11) = "Please specify folder in DATA-MP3 and output file name!"
    sysCaptions_simpleclx_warning(12) = "Please specify full path for output file!"
    
    '*******************************************************************************
    '*** INTERACTION question english
    '*******************************************************************************
    sysCaptions_simpleclx_question(0) = "Are you sure you want to delete the selected item from block?"
    sysCaptions_simpleclx_question(1) = "Are you sure you wan't to delete selected task?"
    
    '*******************************************************************************
    '*** INTERACTION info english
    '*******************************************************************************
    sysCaptions_simpleclx_expression(0) = "Select default source folder"
    sysCaptions_simpleclx_expression(1) = "Selected sound: "
    sysCaptions_simpleclx_expression(2) = "not selected"
    sysCaptions_simpleclx_expression(3) = "Can't save CLX block" & vbNewLine & "Block is not actual anymore"
    sysCaptions_simpleclx_expression(4) = "Please, set target Voice group!"
    sysCaptions_simpleclx_expression(5) = "Select import source folder"
    sysCaptions_simpleclx_expression(6) = "Select backup folder"
    sysCaptions_simpleclx_expression(7) = ""
    sysCaptions_simpleclx_expression(8) = "Load day"
    
    sysCaptions_simpleclx_expression(9) = "List"
    sysCaptions_simpleclx_expression(10) = "Clear Log"
    sysCaptions_simpleclx_expression(11) = "All events"
    sysCaptions_simpleclx_expression(12) = "Imported"
    
    sysCaptions_simpleclx_expression(13) = "CLX import source"
    sysCaptions_simpleclx_expression(14) = "WAV import source"
    sysCaptions_simpleclx_expression(15) = "Import events"
    sysCaptions_simpleclx_expression(16) = "Import errors"
    
    sysCaptions_simpleclx_expression(17) = "Import folder"
    sysCaptions_simpleclx_expression(18) = "Backup folder"
    sysCaptions_simpleclx_expression(19) = "disable CLX"
    
    sysCaptions_simpleclx_expression(20) = "only test"
    sysCaptions_simpleclx_expression(21) = "CLX import"
    sysCaptions_simpleclx_expression(22) = "Import by pattern and create specified output file"
    sysCaptions_simpleclx_expression(23) = "Source"
    sysCaptions_simpleclx_expression(24) = "Type"
    sysCaptions_simpleclx_expression(25) = "Target"
    sysCaptions_simpleclx_expression(26) = "Frequency"
    sysCaptions_simpleclx_expression(27) = "DeleteOriginal"
    sysCaptions_simpleclx_expression(28) = "Enabled"
    sysCaptions_simpleclx_expression(29) = "DayFilter"
    
    sysCaptions_simpleclx_expression(30) = "next"
    sysCaptions_simpleclx_expression(31) = "code"
    sysCaptions_simpleclx_expression(32) = "time"
    sysCaptions_simpleclx_expression(33) = "last action"
    
    sysCaptions_simpleclx_expression(34) = "event"
    sysCaptions_simpleclx_expression(35) = "detailed"
    sysCaptions_simpleclx_expression(36) = "try"
    sysCaptions_simpleclx_expression(37) = "Input file or pattern"
    sysCaptions_simpleclx_expression(38) = "Output file or pattern"
    sysCaptions_simpleclx_expression(39) = "Days of week"
    
    sysCaptions_simpleclx_expression(40) = "Exporting aborted" 'Exportálás megszakítva"
    sysCaptions_simpleclx_expression(41) = "*Hanganyag hozzáadása"
    sysCaptions_simpleclx_expression(42) = "Exporting %(var1)"
    

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageSimpleCLX_English: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setLanguageSimpleCLX_Hungarian()
10    On Error GoTo ErrorHandler
          
20        sysCaptions_simpleclx_log(1) = "Deleted files in backup dir"
30        sysCaptions_simpleclx_log(2) = "Nem sikerült törölni a fájlokat a Backup mappában!"
40        sysCaptions_simpleclx_log(3) = "Nincsenek korán érkezõ fájlok"
50        sysCaptions_simpleclx_log(4) = "A korán érkezõ fájlokat visszamásoltam az import mappába"
60        sysCaptions_simpleclx_log(5) = "A késõn érkezett fájlokat visszamásoltam az import mappába"
70        sysCaptions_simpleclx_log(6) = "Nem sikerült a fájl másolása"
80        sysCaptions_simpleclx_log(7) = "*Régi mûsor"
90        sysCaptions_simpleclx_log(8) = "Nincs még mûsor ezen a napon"
100       sysCaptions_simpleclx_log(9) = "Mûsorban nincs ilyen maszk"
110       sysCaptions_simpleclx_log(10) = "Második kisérlet"
          
120       sysCaptions_simpleclx_log(11) = "Nem sikerült létrehozni a fájlt"
130       sysCaptions_simpleclx_log(12) = "Átkerült a LATER mappába"
140       sysCaptions_simpleclx_log(13) = "Mûsorban nincs ilyen Wav"
150       sysCaptions_simpleclx_log(14) = "Nem sikerült létrehozni a mappát"
160       sysCaptions_simpleclx_log(15) = "Feldolgoznám a fájlt, de csak teszt üzemmód"
170       sysCaptions_simpleclx_log(16) = "Egy korábbi nap fájlja érkezett"
180       sysCaptions_simpleclx_log(17) = "Nincs egyetlen definiált import maszk sem"
190       sysCaptions_simpleclx_log(18) = "A fájl nem felelt meg egyik maszknak sem"
200       sysCaptions_simpleclx_log(19) = ""
210       sysCaptions_simpleclx_log(20) = ""
          
          '*******************************************************************************
          '*** INTERACTION warning hungarian
          '*******************************************************************************
          'sysCaptions_simpleclx_warning(0) = defApplicationName & " már fut !"
220       sysCaptions_simpleclx_warning(1) = "Hibás elérési út"
230       sysCaptions_simpleclx_warning(2) = "Nem található a mappa: "
240       sysCaptions_simpleclx_warning(3) = "A mappa üres: "
250       sysCaptions_simpleclx_warning(4) = "Ellenõrizze a mappa elérési útját!"
260       sysCaptions_simpleclx_warning(5) = "Nem választott ki fájlt!"
          
270       sysCaptions_simpleclx_warning(6) = "A hanganyagok forrása mappa és a DATA célmappa nem egyezhet meg!"
280       sysCaptions_simpleclx_warning(7) = "A backup mappa nem egyezhet meg az import mappával!"
290       sysCaptions_simpleclx_warning(8) = "Nem sikerült létrehozni a backup mappát"
300       sysCaptions_simpleclx_warning(9) = "Nem sikerült létrehozni a BACKUPWAV mappát"
          
310       sysCaptions_simpleclx_warning(10) = "You have selected CLX as output type, you don't have to specify clx import folder\nPlease, enter output file name or pattern!"
320       sysCaptions_simpleclx_warning(11) = "Please specify folder in DATA-MP3 and output file name!"
330       sysCaptions_simpleclx_warning(12) = "Adja meg a kimeõ fájl teljes elérési útját!"

          
          
          '*******************************************************************************
          '*** INTERACTION question hungarian
          '*******************************************************************************
340       sysCaptions_simpleclx_question(0) = "Biztos törli a mûsorelemet a blokkból?"
350       sysCaptions_simpleclx_question(1) = "Biztos törli a kiválasztott feladatot?"
          
          '*******************************************************************************
          '*** INTERACTION info hungarian
          '*******************************************************************************
360       sysCaptions_simpleclx_expression(0) = "Alapértelmezett forrás mappa beállítása"
370       sysCaptions_simpleclx_expression(1) = "Kiválasztott hanganyag: "
380       sysCaptions_simpleclx_expression(2) = "nincs kiválasztott hanganyag"
390       sysCaptions_simpleclx_expression(3) = "A blokk nem lett mentve, mert aktualitását veszítette"
400       sysCaptions_simpleclx_expression(4) = "Válassza ki a cél Voice csoportot!"
410       sysCaptions_simpleclx_expression(5) = "Import mappa beállítása"
420       sysCaptions_simpleclx_expression(6) = "Háttér mappa beállítása"
430       sysCaptions_simpleclx_expression(7) = ""
440       sysCaptions_simpleclx_expression(8) = "Nap beolvasása"
          
450       sysCaptions_simpleclx_expression(9) = "Listáz"
460       sysCaptions_simpleclx_expression(10) = "Napló törl."
470       sysCaptions_simpleclx_expression(11) = "Minden esemény"
480       sysCaptions_simpleclx_expression(12) = "Importált"
          
490       sysCaptions_simpleclx_expression(13) = "CLX import forrás"
500       sysCaptions_simpleclx_expression(14) = "WAV import forrás"
510       sysCaptions_simpleclx_expression(15) = "Importálási események"
520       sysCaptions_simpleclx_expression(16) = "Importálási hibák"
530       sysCaptions_simpleclx_expression(17) = "Import mappa"
540       sysCaptions_simpleclx_expression(18) = "Backup mappa"
550       sysCaptions_simpleclx_expression(19) = "CLX tiltása"
          
560       sysCaptions_simpleclx_expression(20) = "csak teszt"
570       sysCaptions_simpleclx_expression(21) = "CLX import"
580       sysCaptions_simpleclx_expression(22) = "Import by pattern and create specified output file"
590       sysCaptions_simpleclx_expression(23) = "Forrás"
600       sysCaptions_simpleclx_expression(24) = "Típus"
610       sysCaptions_simpleclx_expression(25) = "Cél"
620       sysCaptions_simpleclx_expression(26) = "Gyakoriság"
630       sysCaptions_simpleclx_expression(27) = "EredetiTöröl"
640       sysCaptions_simpleclx_expression(28) = "Engedélyezve"
650       sysCaptions_simpleclx_expression(29) = "NapFilter"
          
660       sysCaptions_simpleclx_expression(30) = "következõ"
670       sysCaptions_simpleclx_expression(31) = "kód"
680       sysCaptions_simpleclx_expression(32) = "idõ"
690       sysCaptions_simpleclx_expression(33) = "utolsó esemény"
          
700       sysCaptions_simpleclx_expression(34) = "esemény"
710       sysCaptions_simpleclx_expression(35) = "részletek"
720       sysCaptions_simpleclx_expression(36) = "próba"
730       sysCaptions_simpleclx_expression(37) = "Feldolgozandó fájl vagy minta"
740       sysCaptions_simpleclx_expression(38) = "Kimenõ fájl vagy minta"
750       sysCaptions_simpleclx_expression(39) = "A hét napjai"
          
760       sysCaptions_simpleclx_expression(40) = "Exportálás megszakítva"
770       sysCaptions_simpleclx_expression(41) = "Hanganyag hozzáadása"
780       sysCaptions_simpleclx_expression(42) = "%(var1) exportálása"
          
ExitFromSub:
790       Exit Sub
ErrorHandler:
800       Call ErrorLogWrite("ERR", "setLanguageSimpleCLX_Hungarian: " & Err.Description & " " & Erl)
810       Resume ExitFromSub
End Sub

Public Sub setCaptionsSimpleCLX()
On Error GoTo ErrorHandler
    
    With frm42SimpleCLX
        .cmdRefresh(0).Caption = UCase(sysCaptions_common_expression(75))
        .cmdRefresh(1).Caption = UCase(sysCaptions_common_expression(75))
        
        .cmdSetDate.Caption = sysCaptions_common_expression(78) 'sysCaptions_simpleclx_expression(7)
        
        .btnSystem(0).Caption = UCase(sysCaptions_common_expression(76))
        .btnSystem(1).Caption = UCase(sysCaptions_common_expression(59))
        .btnSystem(2).Caption = UCase(sysCaptions_common_expression(77))
        
        .cmdExportAllDay.Caption = sysCaptions_common_expression(80)
        .cmdExport.Caption = sysCaptions_common_expression(80)
        .cmdDeleteFromDispo.Caption = sysCaptions_common_expression(18)
        .cmdExportSettings.Caption = sysCaptions_common_expression(77)
        
        .cmdListCodes.Caption = UCase(sysCaptions_simpleclx_expression(9))
        .cmdListImportWavs.Caption = UCase(sysCaptions_simpleclx_expression(9))
        
        .btnImportProcessCLX(0).Caption = UCase(sysCaptions_simpleclx_expression(11)) ' "Minden esemény"
        .btnImportProcessWAV(0).Caption = UCase(sysCaptions_simpleclx_expression(11)) ' "Minden esemény"
        
        .btnImportProcessCLX(1).Caption = UCase(sysCaptions_simpleclx_expression(12)) ' "Importált
        .btnImportProcessWAV(1).Caption = UCase(sysCaptions_simpleclx_expression(12))  '"Importált
        
        .btnImportProcessCLX(2).Caption = UCase(sysCaptions_simpleclx_expression(10))  '"Napló törl."
        .btnImportProcessWAV(2).Caption = UCase(sysCaptions_simpleclx_expression(10))  '"Napló törl."
       
        
        .lblImportFolderCLX.Caption = " " & sysCaptions_simpleclx_expression(13) ' "CLX import forrás"
        .lblImportFolderWav.Caption = " " & sysCaptions_simpleclx_expression(14) ' "WAV import forrás"
        
        .lblImportProcessClx.Caption = " " & sysCaptions_simpleclx_expression(15) ' "Importálási események"
        .lblImportProcessWav.Caption = " " & sysCaptions_simpleclx_expression(15) ' "Importálási események"
        
        .lblImportProblemsClx.Caption = " " & sysCaptions_simpleclx_expression(16)  ' "Importálási hibák"
        .lblImportProblemsWav.Caption = " " & sysCaptions_simpleclx_expression(16)  ' "Importálási hibák"
        
        
        .lblImportFolder.Caption = sysCaptions_simpleclx_expression(17) ' "Import mappa"
        .lblBackupFolder.Caption = sysCaptions_simpleclx_expression(18) ' "Backup mappa"
        .chkDisableCLX.Caption = sysCaptions_simpleclx_expression(19) ' "CLX tiltása"
    
        .chkOnlyTest.Caption = sysCaptions_simpleclx_expression(20) ' "csak teszt"
        .lblImportHeader.Caption = " " & sysCaptions_simpleclx_expression(21) ' "CLX import"
        .lblImportByPattern.Caption = " " & sysCaptions_simpleclx_expression(22) ' "Import by pattern and create specified output file"
        .lblAutomateInputFile.Caption = sysCaptions_simpleclx_expression(23) ' "Forrás"
        .lblAutomateOutputType.Caption = sysCaptions_simpleclx_expression(24) ' "Típus"
        .lblAutomateOutputFile.Caption = sysCaptions_simpleclx_expression(25) ' "Cél"
        .lblImportFrequency.Caption = sysCaptions_simpleclx_expression(26) ' "Gyakoriság"
        .lblImportDeleteOriginal.Caption = sysCaptions_simpleclx_expression(27) ' "EredetiTöröl"
        .lblImportEnabled.Caption = sysCaptions_simpleclx_expression(28) ' "Engedélyezve"
        .lblAutomateDayFilter.Caption = sysCaptions_simpleclx_expression(29) ' "NapFilter"
        
        .btnAutomateOutputFileNew.Caption = UCase(sysCaptions_common_expression(52))
        .btnAutomateOutputFileCancel.Caption = UCase(sysCaptions_common_expression(43))
        .btnAutomateOutputFileSave.Caption = UCase(sysCaptions_common_expression(44))
        .btnAutomateOutputFileDelete.Caption = UCase(sysCaptions_common_expression(49))
        .btnAutomateOutputFileCopy.Caption = UCase(sysCaptions_common_expression(83))
        .btnAutomateOutputFilePaste.Caption = UCase(sysCaptions_common_expression(84))
        .btnAutomateOutputFileTestNow.Caption = UCase(sysCaptions_common_expression(85))
     
        .btnImportView(0).Caption = LCase(sysCaptions_common_expression(60)) & " 1"
        .btnImportView(1).Caption = LCase(sysCaptions_common_expression(60)) & " 2"
        .btnImportView(2).Caption = LCase(sysCaptions_common_expression(60)) & " 3"
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsSimpleCLX: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
Public Sub fetchLanguageArray_SimpleCLX()
On Error GoTo ErrorHandler
    
    Dim i As Long
    Dim thisKey As String
    Dim thisID As Long
    
    If (Not xmlLanguageArray_ID) = True Then
    
    Else
        For i = LBound(xmlLanguageArray_ID) To UBound(xmlLanguageArray_ID)
            thisKey = Left$(xmlLanguageArray_ID(i), 7)
            thisID = checkNumeric(Mid$(xmlLanguageArray_ID(i), 9, 3))
            
            Select Case thisKey
                Case "sim_log"
                    If thisID <= UBound(sysCaptions_simpleclx_log) Then sysCaptions_simpleclx_log(thisID) = xmlLanguageArray_Text(i)
                Case "sim_wrn"
                    If thisID <= UBound(sysCaptions_simpleclx_warning) Then sysCaptions_simpleclx_warning(thisID) = xmlLanguageArray_Text(i)
                Case "sim_qst"
                    If thisID <= UBound(sysCaptions_simpleclx_question) Then sysCaptions_simpleclx_question(thisID) = xmlLanguageArray_Text(i)
                Case "sim_exp"
                    If thisID <= UBound(sysCaptions_simpleclx_expression) Then sysCaptions_simpleclx_expression(thisID) = xmlLanguageArray_Text(i)
            End Select
        Next i
    End If
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fetchLanguageArray_SimpleCLX: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

