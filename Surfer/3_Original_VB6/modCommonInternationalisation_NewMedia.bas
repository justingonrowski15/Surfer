Attribute VB_Name = "modCommonInternationalisation_NewMedia"
Option Explicit

Public sysCaptions_newmedia_log(50) As String


Public sysCaptions_newmedia_warning(60) As String
Public sysCaptions_newmedia_question(60) As String
Public sysCaptions_newmedia_expression(60) As String


Public Sub setLanguage(Index As Integer)
On Error GoTo ErrorHandler
    
    Select Case Index
        Case 0
            setLanguageCommon_Hungarian
            setLanguageNewMedia_Hungarian
            setLanguageMetadata_Hungarian
        Case Else
            setLanguageCommon_English
            setLanguageNewMedia_English
            setLanguageMetadata_English
    End Select
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguage: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setLanguageNewMedia_English()
On Error GoTo ErrorHandler
        
        '********************************************************************************************
        '*** log
        '********************************************************************************************
        sysCaptions_newmedia_log(1) = "on"
        sysCaptions_newmedia_log(2) = "off"
        sysCaptions_newmedia_log(3) = "*manuális onair XML készítés"
        sysCaptions_newmedia_log(4) = "*manuális hírek XML készítés"
        sysCaptions_newmedia_log(5) = "listening"
        sysCaptions_newmedia_log(6) = "*képújság hírek manuális készítése"
        sysCaptions_newmedia_log(7) = "*képújság hírek készítése"
        sysCaptions_newmedia_log(8) = "*képújság hírek elkészítve"
        sysCaptions_newmedia_log(9) = "*hiba történt a képújság hírek készítése során"
        
        sysCaptions_newmedia_log(10) = "create news XML"
        sysCaptions_newmedia_log(11) = "copy news XML"
        sysCaptions_newmedia_log(12) = "upload news XML"
        sysCaptions_newmedia_log(13) = "*nincs még internetre szánt hír"
        sysCaptions_newmedia_log(14) = "*a hírek XML készítése során hiba történt"
        sysCaptions_newmedia_log(15) = "*nincs új érvényes hír"
        sysCaptions_newmedia_log(16) = "can't find in dispo"
        sysCaptions_newmedia_log(17) = "*diszpó alapján"
        sysCaptions_newmedia_log(18) = "Upload OnAir XML file" ' & uploadMode & " feltöltése"
        sysCaptions_newmedia_log(19) = "*Nem található az eredeti XML fájl a 42net közös mappájában"
        
        sysCaptions_newmedia_log(20) = "RDS file is missing"
        sysCaptions_newmedia_log(21) = "Upload OnAir XML10 file"
        sysCaptions_newmedia_log(22) = "FTP is disabled"
        sysCaptions_newmedia_log(23) = "FTP is busy"
        sysCaptions_newmedia_log(24) = "next"
        sysCaptions_newmedia_log(25) = "*FTP újraininicializálás"
        sysCaptions_newmedia_log(26) = "*Az RDS beállítás hiányos"
        sysCaptions_newmedia_log(27) = "*Az RDS beállítás rendben van"
        sysCaptions_newmedia_log(28) = "*FTP kapcsolat bontva"
        sysCaptions_newmedia_log(29) = "target directory successfully set"
        
        sysCaptions_newmedia_log(30) = "upload file"
        sysCaptions_newmedia_log(31) = "No FTP connection"
        sysCaptions_newmedia_log(32) = "connected to FTP"
        sysCaptions_newmedia_log(33) = "*Könyvtár lekérdezve"
        sysCaptions_newmedia_log(34) = "*Könyvtár beállítva"
        sysCaptions_newmedia_log(35) = "*Fájl sikeresen feltöltve"
        sysCaptions_newmedia_log(36) = "*Nem sikerült a feltöltés"
        sysCaptions_newmedia_log(37) = "%(var1) file uploaded successfull"
        
        
        sysCaptions_newmedia_log(40) = "creating XML files for ORM"
        sysCaptions_newmedia_log(41) = "total %(var1) new XML files created"
        sysCaptions_newmedia_log(42) = "Upload ORM XML"
        sysCaptions_newmedia_log(43) = "*nincs új ORM XML diszpó"
        sysCaptions_newmedia_log(44) = "creating %(var1)"
        sysCaptions_newmedia_log(45) = "creating XML files for ORM manually"
        sysCaptions_newmedia_log(46) = "creating target directory"
        
        '********************************************************************************************
        '*** question
        '********************************************************************************************

        sysCaptions_newmedia_question(1) = "*Kilép vagy figyelõ üzemmódba helyezi a programot?\n" & _
                        "Igen = Kilépés\n" & _
                        "Nem = Figyelés"
        sysCaptions_newmedia_question(2) = "*Frissíti most az OnAir infót?"
        sysCaptions_newmedia_question(3) = "*Frissíti most a news XML-t?"
        sysCaptions_newmedia_question(4) = "*Frissíti most a képújság híreit?"
        sysCaptions_newmedia_question(5) = "*Frissíti most az ORM xml diszpókat?"

        '********************************************************************************************
        '*** warning
        '********************************************************************************************
        sysCaptions_newmedia_warning(1) = "*A képújság hírek kimenõ mappája nem található!"
        sysCaptions_newmedia_warning(2) = "*Ez a funkció nem elérhetõ!"
        sysCaptions_newmedia_warning(3) = "*Az FTP foglat, próbja meg késõbb!"
        sysCaptions_newmedia_warning(4) = "*Nem találom a %(var1) mappát"
        
        '********************************************************************************************
        '*** expression
        '********************************************************************************************

        sysCaptions_newmedia_expression(1) = "*Azok a hírek lesznek az XML-ben, amelyek:\n" & _
                 "be van jelölve interneten\n" & _
                 "a hír érvénnyeség vége késõbb van, mint a beállított nap vége (nem kerülnek be feleslegesen a lejárt hírek, de megjelennek az esetleges módosítások)\n" & _
                 "mód:\n" & _
                 "diszpóból: a hír az elsõ diszponált idõtõl kezdve és a beállított érvényességi idõpontig lesz elérhetõ az interneten.\n" & _
                 "rádió rövid neve: a hír a kiválasztott rádió xml-jében lesz elérhetõ az érvényességi idõintervallumon belül.\n" & _
                 "mind: a hír minden rádió xml-jében lesz elérhetõ az érvényességi idõintervallumon belül."
        
        sysCaptions_newmedia_expression(2) = "*A lista elkészült!"
        sysCaptions_newmedia_expression(3) = "insertSongs"
        sysCaptions_newmedia_expression(4) = "insertPerformers"
        sysCaptions_newmedia_expression(5) = "clear log"
        sysCaptions_newmedia_expression(6) = "previous %(var1)"
        sysCaptions_newmedia_expression(7) = "next %(var1)"
        sysCaptions_newmedia_expression(8) = "MySQL songs"
        sysCaptions_newmedia_expression(9) = "MySQL performers"
        sysCaptions_newmedia_expression(10) = "back"
        sysCaptions_newmedia_expression(11) = "rds file"
        sysCaptions_newmedia_expression(12) = "rds copy folder"
        
        
        

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageNewMedia_English: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub


Public Sub setLanguageNewMedia_Hungarian()
On Error GoTo ErrorHandler
        
        '********************************************************************************************
        '*** log
        '********************************************************************************************
        sysCaptions_newmedia_log(1) = "bekapcsolva"
        sysCaptions_newmedia_log(2) = "kikapcsolva"
        sysCaptions_newmedia_log(3) = "manuális onair XML készítés"
        sysCaptions_newmedia_log(4) = "manuális hírek XML készítés"
        sysCaptions_newmedia_log(5) = "figyelés"
        sysCaptions_newmedia_log(6) = "képújság hírek manuális készítése"
        sysCaptions_newmedia_log(7) = "képújság hírek készítése"
        sysCaptions_newmedia_log(8) = "képújság hírek elkészítve"
        sysCaptions_newmedia_log(9) = "hiba történt a képújság hírek készítése során"
        
        sysCaptions_newmedia_log(10) = "hírek XML készítése"
        sysCaptions_newmedia_log(11) = "hírek másolása"
        sysCaptions_newmedia_log(12) = "hírek feltöltése"
        sysCaptions_newmedia_log(13) = "nincs még internetre szánt hír"
        sysCaptions_newmedia_log(14) = "a hírek XML készítése során hiba történt"
        sysCaptions_newmedia_log(15) = "nincs új érvényes hír"
        sysCaptions_newmedia_log(16) = "nincs diszpóban"
        sysCaptions_newmedia_log(17) = "diszpó alapján"
        sysCaptions_newmedia_log(18) = "On Air XML fájl feltöltése" ' & uploadMode & " feltöltése"
        sysCaptions_newmedia_log(19) = "Nem található az eredeti XML fájl a 42net közös mappájában"
        
        sysCaptions_newmedia_log(20) = "Nincs beállított RDS fájl"
        sysCaptions_newmedia_log(21) = "On Air XML10 fájl feltöltése"
        sysCaptions_newmedia_log(22) = "FTP tiltva"
        sysCaptions_newmedia_log(23) = "Az FTP foglalt"
        sysCaptions_newmedia_log(24) = "köv"
        sysCaptions_newmedia_log(25) = "FTP újraininicializálás"
        sysCaptions_newmedia_log(26) = "Az RDS beállítás hiányos"
        sysCaptions_newmedia_log(27) = "Az RDS beállítás rendben van"
        sysCaptions_newmedia_log(28) = "FTP kapcsolat bontva"
        sysCaptions_newmedia_log(29) = "célkönyvtár beállítása"
        
        sysCaptions_newmedia_log(30) = "fájl feltöltése"
        sysCaptions_newmedia_log(31) = "Nincs FTP kapcsolat"
        sysCaptions_newmedia_log(32) = "FTP csatlakoztatva"
        sysCaptions_newmedia_log(33) = "Könyvtár lekérdezve"
        sysCaptions_newmedia_log(34) = "Könyvtár beállítva"
        sysCaptions_newmedia_log(35) = "Fájl sikeresen feltöltve"
        sysCaptions_newmedia_log(36) = "Nem sikerült a feltöltés"
        sysCaptions_newmedia_log(37) = "%(var1) fájl sikeresen feltöltve"
        sysCaptions_newmedia_log(38) = ""
        sysCaptions_newmedia_log(39) = ""
        
        sysCaptions_newmedia_log(40) = "XML diszpók készítése ORM részére"
        sysCaptions_newmedia_log(41) = "összesen %(var1) új XML diszpó létrehozva"
        sysCaptions_newmedia_log(42) = "ORM XML diszpók feltöltése"
        sysCaptions_newmedia_log(43) = "nincs új ORM XML diszpó"
        sysCaptions_newmedia_log(44) = "%(var1) készítése"
        sysCaptions_newmedia_log(45) = "manuális XML diszpók készítése ORM részére"
        sysCaptions_newmedia_log(46) = "könyvtár létrehozása"

        sysCaptions_newmedia_log(47) = ""
        sysCaptions_newmedia_log(48) = ""
        sysCaptions_newmedia_log(49) = ""
        
        
        '********************************************************************************************
        '*** question
        '********************************************************************************************

        sysCaptions_newmedia_question(1) = "Kilép vagy figyelõ üzemmódba helyezi a programot?\n" & _
                        "Igen = Kilépés\n" & _
                        "Nem = Figyelés"
        
        sysCaptions_newmedia_question(2) = "Frissíti most az OnAir infót?"
        sysCaptions_newmedia_question(3) = "Frissíti most a news XML-t?"
        sysCaptions_newmedia_question(4) = "Frissíti most a képújság híreit?"
        sysCaptions_newmedia_question(5) = "Frissíti most az ORM xml diszpókat?"
        
        '********************************************************************************************
        '*** warning
        '********************************************************************************************
        sysCaptions_newmedia_warning(1) = "A képújság hírek kimenõ mappája nem található!"
        sysCaptions_newmedia_warning(2) = "Ez a funkció nem elérhetõ!"
        sysCaptions_newmedia_warning(3) = "Az FTP foglat, próbja meg késõbb!"
        sysCaptions_newmedia_warning(4) = "Nem találom a %(var1) mappát"
        sysCaptions_newmedia_warning(5) = ""
        sysCaptions_newmedia_warning(6) = ""
        sysCaptions_newmedia_warning(7) = ""
        sysCaptions_newmedia_warning(8) = ""
        sysCaptions_newmedia_warning(9) = ""
        
        sysCaptions_newmedia_warning(10) = ""
        sysCaptions_newmedia_warning(11) = ""
        sysCaptions_newmedia_warning(12) = ""
        sysCaptions_newmedia_warning(13) = ""
        sysCaptions_newmedia_warning(14) = ""
        sysCaptions_newmedia_warning(15) = ""
        sysCaptions_newmedia_warning(16) = ""
        sysCaptions_newmedia_warning(17) = ""
        sysCaptions_newmedia_warning(18) = ""
        sysCaptions_newmedia_warning(19) = ""
        
        
        '********************************************************************************************
        '*** expression
        '********************************************************************************************
        
        sysCaptions_newmedia_expression(1) = "Azok a hírek lesznek az XML-ben, amelyek:\n" & _
                 "be van jelölve interneten\n" & _
                 "a hír érvénnyeség vége késõbb van, mint a beállított nap vége (nem kerülnek be feleslegesen a lejárt hírek, de megjelennek az esetleges módosítások)\n" & _
                 "mód:\n" & _
                 "diszpóból: a hír az elsõ diszponált idõtõl kezdve és a beállított érvényességi idõpontig lesz elérhetõ az interneten.\n" & _
                 "rádió rövid neve: a hír a kiválasztott rádió xml-jében lesz elérhetõ az érvényességi idõintervallumon belül.\n" & _
                 "mind: a hír minden rádió xml-jében lesz elérhetõ az érvényességi idõintervallumon belül."

        sysCaptions_newmedia_expression(2) = "A lista elkészült!"
        sysCaptions_newmedia_expression(3) = "insertDalok"
        sysCaptions_newmedia_expression(4) = "insertEloadok"
        sysCaptions_newmedia_expression(5) = "napló törlése"
        sysCaptions_newmedia_expression(6) = "elõzõ %(var1)"
        sysCaptions_newmedia_expression(7) = "következõ %(var1)"
        sysCaptions_newmedia_expression(8) = "MySQL dalok"
        sysCaptions_newmedia_expression(9) = "MySQL elõadók"
        
        sysCaptions_newmedia_expression(10) = "vissza"
        sysCaptions_newmedia_expression(11) = "rds fájl"
        sysCaptions_newmedia_expression(12) = "rds másolat mappa"
        sysCaptions_newmedia_expression(13) = ""
        sysCaptions_newmedia_expression(14) = ""
        sysCaptions_newmedia_expression(15) = ""
        sysCaptions_newmedia_expression(16) = ""
        sysCaptions_newmedia_expression(17) = ""
        sysCaptions_newmedia_expression(18) = ""
        sysCaptions_newmedia_expression(19) = ""
        
        
        
        
        
        
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageNewMedia_Hungarian: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setNewMediaCaptions()
On Error GoTo ErrorHandler
    
    With frm42NewMedia
        .cmdClearLog(0).caption = sysCaptions_newmedia_expression(5)
        .cmdShowLast10.caption = GetThisLangText(sysCaptions_newmedia_expression(6), "10")
        .cmdShowNext10.caption = GetThisLangText(sysCaptions_newmedia_expression(7), "10")
        .cmdShowClear.caption = sysCaptions_newmedia_expression(10)
        
        .btnCreateMysqlSongs.caption = sysCaptions_newmedia_expression(8)
        .btnCreateMysqlPerformers.caption = sysCaptions_newmedia_expression(9)
        'sysCaptions_newmedia_log(1) = "status: on"
        'sysCaptions_newmedia_log(2) = "status: off"
        .btnRadioIsActive(1).caption = UCase(sysCaptions_newmedia_log(2)) '= "status: off"
        .btnRadioIsActive(2).caption = UCase(sysCaptions_newmedia_log(2)) '= "status: off"
        .btnRadioIsActive(3).caption = UCase(sysCaptions_newmedia_log(2)) '= "status: off"
        .btnRadioIsActive(4).caption = UCase(sysCaptions_newmedia_log(2)) '= "status: off"
        
        '.btnTestNews.caption =
        '.btnShowFTPSettings.caption =
        '.btnStressFTP.caption =
        '.btnStopFTP.caption =
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setNewMediaCaptions: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub


'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
Public Sub fetchLanguageArray_NewMedia()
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
                Case "nme_log"
                    If thisID <= UBound(sysCaptions_newmedia_log) Then sysCaptions_newmedia_log(thisID) = xmlLanguageArray_Text(i)
                Case "nme_wrn"
                    If thisID <= UBound(sysCaptions_newmedia_warning) Then sysCaptions_newmedia_warning(thisID) = xmlLanguageArray_Text(i)
                Case "nme_qst"
                    If thisID <= UBound(sysCaptions_newmedia_question) Then sysCaptions_newmedia_question(thisID) = xmlLanguageArray_Text(i)
                Case "nme_exp"
                    If thisID <= UBound(sysCaptions_newmedia_expression) Then sysCaptions_newmedia_expression(thisID) = xmlLanguageArray_Text(i)
            End Select
        Next i
    End If
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fetchLanguageArray_NewMedia: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

