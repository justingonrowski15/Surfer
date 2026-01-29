Attribute VB_Name = "modCommon_Internationalization_NewsOwn"
Option Explicit


Public sysCaptions_news_warning(60) As String
Public sysCaptions_news_question(60) As String
Public sysCaptions_news_expression(60) As String

Public sysCaptions_news_form(50) As String
Public sysCaptions_news_dispo(30) As String


Public Sub setLanguage(Index As Integer)
On Error GoTo ErrorHandler
    
    Select Case Index
        Case 0
            setLanguageCommon_Hungarian
            setLanguageNews_Hungarian
            setLanguageMetadata_Hungarian
            setLanguageMusicScheduler_Hungarian
        Case Else
            setLanguageCommon_English
            setLanguageNews_English
            setLanguageMetadata_English
            setLanguageMusicScheduler_English
    End Select
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguage: " & Err.Number)
    Resume ExitFromSub
End Sub


Public Sub setLanguageNews_English()
On Error GoTo ErrorHandler
    
    '***************************************************************************************************************
    '*** question english
    '***************************************************************************************************************
    sysCaptions_news_question(0) = "Would you like to make a copy from selected news?" 'Másolatot készít a hírbõl?"
    sysCaptions_news_question(1) = "Are you sure you want to delete selected news?"
    sysCaptions_news_question(2) = "news imported"    ' mti
    sysCaptions_news_question(3) = "News list saved"
    sysCaptions_news_question(4) = "Összesítés készítése és mentése fájlba"
    sysCaptions_news_question(5) = "Are you sure you want to delete selected interview from news?"
    sysCaptions_news_question(6) = "Dispo is locked!\nWould You like to unlock?"
    sysCaptions_news_question(7) = "A hírhez interjú is tartozik!\nBlokkba helyezi az interjút is?"
    sysCaptions_news_question(8) = "Menti a hírt?"
    sysCaptions_news_question(9) = "This news has expired"
    sysCaptions_news_question(10) = "Would You like to place it into block?"
    sysCaptions_news_question(11) = "This news is valid from"
    sysCaptions_news_question(12) = "Yes = not archived dispo\nNo = archived dispo"
    sysCaptions_news_question(13) = "Are you sure you want to delete selected news from dispo?"
    sysCaptions_news_question(14) = ""
    sysCaptions_news_question(15) = ""
    sysCaptions_news_question(16) = "Are you sure you want to edit selected sound?"
    sysCaptions_news_question(17) = "Are you sure you want to delete selected sound?"
    sysCaptions_news_question(18) = "Teljes szöveg vagy szótöredék"
    sysCaptions_news_question(19) = "" 'Aktualizálja az idõközben megszerkesztett hírblokkok hanganyagait?"
    sysCaptions_news_question(20) = "Are you sure you want to close dispo?"
    
    '*******************************************************************************
    '*** warning english
    '*******************************************************************************
    sysCaptions_news_warning(0) = "Please select news category first!"
    sysCaptions_news_warning(1) = "Please save dispo before You close News"
    sysCaptions_news_warning(2) = "Bezárás elõtt mentse a diszpót"
        
    sysCaptions_news_warning(3) = "Please select newsreader first!"
    sysCaptions_news_warning(4) = "Please select newsreader first!"
    
    sysCaptions_news_warning(5) = "Unable to play selected sound, probably it was deleted."

    sysCaptions_news_warning(6) = "Please save dispo first!"
    sysCaptions_news_warning(7) = "Please save dispo first!"
    
    sysCaptions_news_warning(8) = "Please save dispo first!"
    sysCaptions_news_warning(9) = "A headline blokkot már használja: "
    
    sysCaptions_news_warning(10) = "Selected block is already in use!"
    sysCaptions_news_warning(11) = "Nincs találat"
    
    sysCaptions_news_warning(12) = "A hír nem található!"

    sysCaptions_news_warning(13) = "A kép feltöltõ program (42Image) nem található"
    sysCaptions_news_warning(14) = "Nincs engedélyezve az azonnali internetes frissítés!"
    sysCaptions_news_warning(15) = "Hiba történt az adatbázis lekérdezése során. Forduljon a rendszeradminisztrátorhoz!"
    sysCaptions_news_warning(16) = "Hibás mûsorlista"
    sysCaptions_news_warning(17) = "Nincs még szerkesztett mûsorlista!"
    sysCaptions_news_warning(18) = "törölve: "
    sysCaptions_news_warning(19) = "A csoport diszpója üres!"
    sysCaptions_news_warning(20) = "Ez a funkció ezen a munkaállomáson nem elérhetõ!"
    sysCaptions_news_warning(21) = ""
    sysCaptions_news_warning(22) = ""
    sysCaptions_news_warning(23) = "A headline mûveletek nem engedélyzettek, mert a headline blokkot használja: "
    sysCaptions_news_warning(24) = "A headline blokkot jelenleg senki sem használja\nA headline mûveletekhez zárja be a blokkot és kapcsolja be a headline-t!"
    
    sysCaptions_news_warning(25) = "A diszpó archivált, ezért a blokkok tartalma nem módosítható!"
    
    sysCaptions_news_warning(26) = "A hanganyag felvételéhez vagy szerkesztéséhez válasszon hírt a listából!"
    sysCaptions_news_warning(27) = "A hanganyag felvételéhez vagy szerkesztéséhez válasszon hírolvasót"
    
    sysCaptions_news_warning(28) = "Az átmeneti mappa nem található!"
    
    sysCaptions_news_warning(29) = "Felvételhez válasszon ki hírt!"
    
    sysCaptions_news_warning(30) = "Már létezik hanganyag!"
    sysCaptions_news_warning(31) = "Válassza ki a hírolvasót!"
    sysCaptions_news_warning(32) = " "
    sysCaptions_news_warning(33) = "Felülírja?"
    
    sysCaptions_news_warning(34) = "Ez a funkció a 42News jelenlegi változatában nem mûködik!"
    
    sysCaptions_news_warning(35) = "Válassza ki azt a hírcsoportot, amelyhez hozzá szeretné adni az új hír kategóriát"
    sysCaptions_news_warning(36) = "Válassza ki azt a hír kategóriát, amelyhez hozzá szeretné adni az új hír alkategóriát"
    sysCaptions_news_warning(37) = "Nevezze el az új kategóriát!"
    sysCaptions_news_warning(38) = "Nevezze el az új alkategóriát!"
    sysCaptions_news_warning(39) = "Nevezze el az új hírforrást!"
    sysCaptions_news_warning(40) = "Válassza ki azt a hírcsoportot, amelyhez hozzá szeretné adni az új hírt!"
    
    '*******************************************************************************
    '*** INTERACTION info english
    '*******************************************************************************
    sysCaptions_news_expression(0) = "" 'A keresési feltételek: "
    sysCaptions_news_expression(1) = "Search"
    
    sysCaptions_news_expression(2) = "" 'All files (*.*)|*.*|RTF (*.rtf)|*.rtf|Text files(*.txt)|*.txt"
    sysCaptions_news_expression(3) = "Save news list into file"
    sysCaptions_news_expression(4) = "News list"
    sysCaptions_news_expression(5) = "News list (dispo archive) "
    sysCaptions_news_expression(6) = "total: "
    sysCaptions_news_expression(7) = ""
    sysCaptions_news_expression(8) = "interview"
    sysCaptions_news_expression(9) = "news"
    sysCaptions_news_expression(10) = "Delete: "
    sysCaptions_news_expression(11) = "Válassza ki a nyomtatandó blokkokat!"
    sysCaptions_news_expression(12) = "Zárja be a korábban készített átmeneti forgatókönyvet!"
    sysCaptions_news_expression(13) = "A helyesírás-ellenõrzés megtörtént."
    sysCaptions_news_expression(14) = "Aktualizáltuk a következõ hírek hanganyagát: "
    sysCaptions_news_expression(15) = "Nem volt aktualizálandó hanganyag."
    sysCaptions_news_expression(15) = "Válassza ki az összetett hír elemeit!"
    sysCaptions_news_expression(16) = "and"
    sysCaptions_news_expression(17) = "Voice list"
    sysCaptions_news_expression(18) = "Newsreaders"
    sysCaptions_news_expression(19) = "Newsreader"
    
    
    sysCaptions_news_expression(20) = "Creation date"
    sysCaptions_news_expression(21) = "valid"
    sysCaptions_news_expression(22) = "refresh"
    sysCaptions_news_expression(23) = "in list"
    sysCaptions_news_expression(24) = "draft"
    sysCaptions_news_expression(25) = "dispo"
    sysCaptions_news_expression(26) = "order by"
    
    
    
    sysCaptions_news_expression(30) = "Show blocks"
    sysCaptions_news_expression(31) = "Hide blocks"
    sysCaptions_news_expression(32) = "Show preview"
    sysCaptions_news_expression(33) = "Hide preview"
    
    
    
    
    '*********************************************************************************************
    '*** form english
    '*********************************************************************************************
        
    sysCaptions_news_form(0) = ""
    sysCaptions_news_form(1) = "Title"
    sysCaptions_news_form(2) = "Number"
    sysCaptions_news_form(3) = "News ID"
    sysCaptions_news_form(4) = "Headline ID"
    sysCaptions_news_form(5) = "Text ID"
    sysCaptions_news_form(6) = "Radio"
    sysCaptions_news_form(7) = "News group"
    sysCaptions_news_form(8) = "Category"
    sysCaptions_news_form(9) = "Subcategory"
    sysCaptions_news_form(10) = "Created"
    sysCaptions_news_form(11) = "Modified"
    sysCaptions_news_form(12) = "Voice gr."
    sysCaptions_news_form(13) = "Interview gr."
    sysCaptions_news_form(14) = "In list"
    sysCaptions_news_form(15) = "Draft"
    
    sysCaptions_news_form(16) = "Validity"
    sysCaptions_news_form(17) = "Headline"
    sysCaptions_news_form(18) = "Text"
    sysCaptions_news_form(19) = "Without underlay"
    
    sysCaptions_news_form(20) = "On internet"
    sysCaptions_news_form(21) = "On teletext"
    sysCaptions_news_form(22) = "From dispo"
    sysCaptions_news_form(23) = "Interval"
    
    sysCaptions_news_form(24) = "Interview"
    sysCaptions_news_form(25) = "News source"
    sysCaptions_news_form(26) = "Keys"
    
    sysCaptions_news_form(27) = "Upload picture"
    sysCaptions_news_form(28) = "Background"
    sysCaptions_news_form(29) = "Source"
    sysCaptions_news_form(30) = "More"
    sysCaptions_news_form(31) = "On the air"
    
    sysCaptions_news_form(40) = "New"
    sysCaptions_news_form(41) = "Cancel"
    sysCaptions_news_form(42) = "Edit"
    sysCaptions_news_form(43) = "Save"
    sysCaptions_news_form(44) = "Copy"
    sysCaptions_news_form(45) = "Delete"
    sysCaptions_news_form(46) = "OK"
    sysCaptions_news_form(47) = ""
    sysCaptions_news_form(48) = "Listen interview"
    sysCaptions_news_form(49) = "Add interview"
    sysCaptions_news_form(50) = "Deletion of interview"
    
    
    '*********************************************************************************************
    '*** dispo english
    '*********************************************************************************************

    ' tooltip
    sysCaptions_news_dispo(0) = "Open dispo"
    sysCaptions_news_dispo(1) = "Save dispo"
    sysCaptions_news_dispo(2) = "New dispo"
    sysCaptions_news_dispo(3) = "Print dispo"
    sysCaptions_news_dispo(4) = "Close dispo"
    sysCaptions_news_dispo(5) = "Összes hírblokk megtekintése"
    sysCaptions_news_dispo(6) = "Hírolvasó ablak"
    sysCaptions_news_dispo(7) = "GROUP"
    sysCaptions_news_dispo(8) = "block"
    

    
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageNews_English: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setLanguageNews_Hungarian()
On Error GoTo ErrorHandler
     
    '*******************************************************************************
    '*** INTERACTION question hungarian
    '*******************************************************************************
    sysCaptions_news_question(0) = "Másolatot készít a hírbõl?"
    sysCaptions_news_question(1) = "Biztos törli a hírt?"
    sysCaptions_news_question(2) = " hír importálva"    ' mti
    sysCaptions_news_question(3) = "A lista mentve"
    sysCaptions_news_question(4) = "Összesítés készítése és mentése fájlba"
    
    sysCaptions_news_question(5) = "Törli az interjút a hírbõl?"
    
    sysCaptions_news_question(6) = "A diszpó le van zárva!\nEngedélyezi?"
    sysCaptions_news_question(7) = "A hírhez interjú is tartozik!\nBlokkba helyezi az interjút is?"
    sysCaptions_news_question(8) = "Menti a hírt?"
    sysCaptions_news_question(9) = "A hír lejárt "
    sysCaptions_news_question(10) = "Mégis blokkba helyezi?"
    sysCaptions_news_question(11) = "A hír érvényes ettõl a naptól"
    sysCaptions_news_question(12) = "Igen = még nem archivált diszpó\nNem = archívált diszpó"
                     
    sysCaptions_news_question(13) = "Biztos törli a blokkból?"
    sysCaptions_news_question(14) = ""
    sysCaptions_news_question(15) = ""
    sysCaptions_news_question(16) = "Biztos szerkeszti a hanganyagot?"
    sysCaptions_news_question(17) = "Biztos törli a hanganyagot?"
    sysCaptions_news_question(18) = "Teljes szöveg vagy szótöredék"
    sysCaptions_news_question(19) = "" 'Aktualizálja az idõközben megszerkesztett hírblokkok hanganyagait?"
    sysCaptions_news_question(20) = "Biztos bezárja a diszpót?"
    
    '*******************************************************************************
    '*** INTERACTION warning hungarian
    '*******************************************************************************
    sysCaptions_news_warning(0) = "Válassza ki a hír kategóriát!"
    sysCaptions_news_warning(1) = "Kilépés elõtt mentse a diszpót"
    sysCaptions_news_warning(2) = "Bezárás elõtt mentse a diszpót"
    
        
    sysCaptions_news_warning(3) = "Blokkba helyezés elõt válasszon hírolvasót!"
    sysCaptions_news_warning(4) = "Belehallgatáshoz válassza ki a hírolvasót!"
    
    sysCaptions_news_warning(5) = "A hanganyagot nem sikerül lejátszani, mert nem található!"

    sysCaptions_news_warning(6) = "Mentse el a szerkesztett blokkot!"
    sysCaptions_news_warning(7) = "A Playerre történõ másolásához zárja be a blokkot!"
    
    sysCaptions_news_warning(8) = "A headline zárolásához/engedélyezéséhez zárja be a blokkot!"
    sysCaptions_news_warning(9) = "A headline blokkot már használja: "
    
    sysCaptions_news_warning(10) = "A blokk már használatban van!"
    sysCaptions_news_warning(11) = "Nincs találat"
    
    sysCaptions_news_warning(12) = "A hír nem található!"

    sysCaptions_news_warning(13) = "A kép feltöltõ program (42Image) nem található"
    sysCaptions_news_warning(14) = "Nincs engedélyezve az azonnali internetes frissítés!"
    sysCaptions_news_warning(15) = "Hiba történt az adatbázis lekérdezése során. Forduljon a rendszeradminisztrátorhoz!"
    sysCaptions_news_warning(16) = "Hibás mûsorlista"
    sysCaptions_news_warning(17) = "Nincs még szerkesztett mûsorlista!"
    sysCaptions_news_warning(18) = "törölve"
    sysCaptions_news_warning(19) = "A csoport diszpója üres!"
    sysCaptions_news_warning(20) = "Ez a funkció ezen a munkaállomáson nem elérhetõ!"
    sysCaptions_news_warning(21) = ""
    sysCaptions_news_warning(22) = ""
    
    sysCaptions_news_warning(23) = "A headline mûveletek nem engedélyzettek, mert a headline blokkot használja: "
    sysCaptions_news_warning(24) = "A headline blokkot jelenleg senki sem használja,\nA headline mûveletekhez zárja be a blokkot és kapcsolja be a headline-t!"
    sysCaptions_news_warning(25) = "A diszpó archivált, ezért a blokkok tartalma nem módosítható!"
    sysCaptions_news_warning(26) = "A hanganyag felvételéhez vagy szerkesztéséhez válasszon hírt a listából!"
    sysCaptions_news_warning(27) = "A hanganyag felvételéhez vagy szerkesztéséhez válasszon hírolvasót"
    sysCaptions_news_warning(28) = "Az átmeneti mappa nem található!"
    sysCaptions_news_warning(29) = "Felvételhez válasszon ki hírt!"
    sysCaptions_news_warning(30) = "Már létezik hanganyag!"
    sysCaptions_news_warning(31) = "Válassza ki a hírolvasót!"
    sysCaptions_news_warning(32) = ""
    sysCaptions_news_warning(33) = "Felülírja?"
    sysCaptions_news_warning(34) = "Ez a funkció a 42News jelenlegi változatában nem mûködik!"
    sysCaptions_news_warning(35) = "Válassza ki azt a hírcsoportot, amelyhez hozzá szeretné adni az új hír kategóriát"
    sysCaptions_news_warning(36) = "Válassza ki azt a hír kategóriát, amelyhez hozzá szeretné adni az új hír alkategóriát"
    sysCaptions_news_warning(37) = "Nevezze el az új kategóriát!"
    sysCaptions_news_warning(38) = "Nevezze el az új alkategóriát!"
    sysCaptions_news_warning(39) = "Nevezze el az új hírforrást!"
    sysCaptions_news_warning(40) = "Válassza ki azt a hírcsoportot, amelyhez hozzá szeretné adni az új hírt!"
    
    
    '*******************************************************************************
    '*** INTERACTION info hungarian
    '*******************************************************************************
    sysCaptions_news_expression(0) = "" 'A keresési feltételek: "
    sysCaptions_news_expression(1) = "Keresés"
    
    sysCaptions_news_expression(2) = "" 'Minden file (*.*)|*.*|RTF (*.rtf)|*.rtf|Szövegfájlok(*.txt)|*.txt"
    sysCaptions_news_expression(3) = "Hírek lista mentése fájlba"
    sysCaptions_news_expression(4) = "Hírek lista"
    sysCaptions_news_expression(5) = "Hírek lista (archív diszpó) "
    sysCaptions_news_expression(6) = "összesen: "
    
    sysCaptions_news_expression(7) = ""
    
    sysCaptions_news_expression(8) = "interjú"
    sysCaptions_news_expression(9) = "hír"
    sysCaptions_news_expression(10) = "Törlés: "
    
    sysCaptions_news_expression(11) = "Válassza ki a nyomtatandó blokkokat!"
    sysCaptions_news_expression(12) = "Zárja be a korábban készített átmeneti forgatókönyvet!"
    
    sysCaptions_news_expression(13) = "A helyesírás-ellenõrzés megtörtént."
    
    sysCaptions_news_expression(14) = "Aktualizáltuk a következõ hírek hanganyagát: "
    sysCaptions_news_expression(15) = "Nem volt aktualizálandó hanganyag."
    
    sysCaptions_news_expression(15) = "Válassza ki az összetett hír elemeit!"
    
    sysCaptions_news_expression(16) = "és"
    sysCaptions_news_expression(17) = "Voice lista"
    sysCaptions_news_expression(18) = "Hírolvasók"
    sysCaptions_news_expression(19) = "Hírolvasó"
      
    
    sysCaptions_news_expression(20) = "Létrehozás"
    sysCaptions_news_expression(21) = "érvényes"
    sysCaptions_news_expression(22) = "frissít"
    sysCaptions_news_expression(23) = "listában"
    sysCaptions_news_expression(24) = "tervezett"
    sysCaptions_news_expression(25) = "diszpó"
    sysCaptions_news_expression(26) = "rendezés"
    sysCaptions_news_expression(27) = ""
    sysCaptions_news_expression(28) = ""
    sysCaptions_news_expression(29) = ""
    
    sysCaptions_news_expression(30) = "Blokkok megjelenítése"
    sysCaptions_news_expression(31) = "Blokkok elrejtése"
    sysCaptions_news_expression(32) = "Betekintõ megjelenítése"
    sysCaptions_news_expression(33) = "Betekintõ elrejtése"
    sysCaptions_news_expression(34) = ""
    sysCaptions_news_expression(35) = ""
    sysCaptions_news_expression(36) = ""
    sysCaptions_news_expression(37) = ""
    sysCaptions_news_expression(38) = ""
    sysCaptions_news_expression(39) = ""
    
   
    '*********************************************************************************************
    '*** form
    '*********************************************************************************************
    sysCaptions_news_form(0) = ""
    sysCaptions_news_form(1) = "Hír címe"
    sysCaptions_news_form(2) = "Sorszám"
    sysCaptions_news_form(3) = "Hír azonosító"
    sysCaptions_news_form(4) = "Headline ID"
    sysCaptions_news_form(5) = "Szöveg ID"
    sysCaptions_news_form(6) = "Rádió"
    sysCaptions_news_form(7) = "Hír csoport"
    sysCaptions_news_form(8) = "Kategória"
    sysCaptions_news_form(9) = "Alkategória"
    sysCaptions_news_form(10) = "Létrehozva"
    sysCaptions_news_form(11) = "Módosítva"
    sysCaptions_news_form(12) = "Voice csop."
    sysCaptions_news_form(13) = "Interjú csop."
    sysCaptions_news_form(14) = "Listában"
    sysCaptions_news_form(15) = "Tervezet"
    
    sysCaptions_news_form(16) = "Érvényes"
    sysCaptions_news_form(17) = "Headline"
    sysCaptions_news_form(18) = "Szöveg"
    sysCaptions_news_form(19) = "Aláfestõ zene nélkül"
    
    sysCaptions_news_form(20) = "Interneten"
    sysCaptions_news_form(21) = "Képújságon"
    sysCaptions_news_form(22) = "Diszpóból"
    sysCaptions_news_form(23) = "Intervallumban"
    
    sysCaptions_news_form(24) = "Interjú"
    sysCaptions_news_form(25) = "Hírforrás"
    sysCaptions_news_form(26) = "Kulcsszavak"
    
    sysCaptions_news_form(27) = "Kép feltöltése"
    sysCaptions_news_form(28) = "Háttér"
    sysCaptions_news_form(29) = "Forrás"
    sysCaptions_news_form(30) = "Bõvebben"
    sysCaptions_news_form(31) = "Adásban"
    
    sysCaptions_news_form(32) = "DISZPÓBAN"
    sysCaptions_news_form(33) = "ARCHÍVUMBAN"
    
    sysCaptions_news_form(40) = "Új hír"
    sysCaptions_news_form(41) = "Mégse"
    sysCaptions_news_form(42) = "Szerkeszt"
    sysCaptions_news_form(43) = "Ment"
    sysCaptions_news_form(44) = "Másolat"
    sysCaptions_news_form(45) = "Töröl"
    sysCaptions_news_form(46) = "OK"
    sysCaptions_news_form(47) = ""
    sysCaptions_news_form(48) = "Interjú meghallgatása"
    sysCaptions_news_form(49) = "Interjú hozzáadása"
    sysCaptions_news_form(50) = "Interjú törlése"
    
    '*********************************************************************************************
    '*** dispo
    '*********************************************************************************************
           
    ' tooltip
    sysCaptions_news_dispo(0) = "Hír diszpó megnyitása"
    sysCaptions_news_dispo(1) = "Hír diszpó mentése"
    sysCaptions_news_dispo(2) = "Új hír diszpó"
    sysCaptions_news_dispo(3) = "Diszpó nyomtatása"
    sysCaptions_news_dispo(4) = "Diszpó bezárása"
    sysCaptions_news_dispo(5) = "Összes hírblokk megtekintése"
    sysCaptions_news_dispo(6) = "Hírolvasó ablak"
    sysCaptions_news_dispo(7) = "CSOPORT"
    sysCaptions_news_dispo(8) = "blokk"
    sysCaptions_news_dispo(9) = ""
    sysCaptions_news_dispo(10) = ""
    

    
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageNews_Hungarian: " & Err.Number & " " & Erl)
    Resume ExitFromSub
End Sub

'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
Public Sub fetchLanguageArray_News()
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
                Case "nws_wrn"
                    If thisID <= UBound(sysCaptions_news_warning) Then sysCaptions_news_warning(thisID) = xmlLanguageArray_Text(i)
                Case "nws_qst"
                    If thisID <= UBound(sysCaptions_news_question) Then sysCaptions_news_question(thisID) = xmlLanguageArray_Text(i)
                Case "nws_exp"
                    If thisID <= UBound(sysCaptions_news_expression) Then sysCaptions_news_expression(thisID) = xmlLanguageArray_Text(i)
                Case "nws_frm"
                    If thisID <= UBound(sysCaptions_news_form) Then sysCaptions_news_form(thisID) = xmlLanguageArray_Text(i)
                Case "nws_dsp"
                    If thisID <= UBound(sysCaptions_news_dispo) Then sysCaptions_news_dispo(thisID) = xmlLanguageArray_Text(i)
            End Select
        Next i
    End If
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fetchLanguageArray_News: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

