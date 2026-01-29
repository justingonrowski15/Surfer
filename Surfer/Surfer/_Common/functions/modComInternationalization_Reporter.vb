Module modComInternationalization_Reporter
    Public sysCaption_reporter_custom_list_item(20) As String
    Public sysTag_reporter_custom_list_item(21) As String
    Public sysCaption_reporter_custom_list_display(31) As String

    Public sysCaptions_reporter_expression(80) As String

    'Public Sub setLanguage(Index As Integer)
    '    Try

    '        Select Case Index
    '            Case 0
    '                setLanguageCommon_Hungarian()
    '                setLanguageReporter_Hungarian()
    '            Case Else
    '                setLanguageCommon_English()
    '                setLanguageReporter_English()
    '        End Select

    '    Catch ex As Exception
    '        Call clsComLog.ErrorLogWrite("ERR", "setLanguage: " & ex.ToString)
    '    End Try
    'End Sub

    Public Sub setLanguageReporter_English()
        Try


            '*******************************************************************************
            '*** INTERACTION warning english
            '*******************************************************************************

            '*******************************************************************************
            '*** quarter list custom settings English
            '*******************************************************************************
            sysCaption_reporter_custom_list_item(0) = ""
            sysCaption_reporter_custom_list_item(1) = "ID"
            sysCaption_reporter_custom_list_item(2) = "Performer"
            sysCaption_reporter_custom_list_item(3) = "Title"
            sysCaption_reporter_custom_list_item(4) = "Version"
            sysCaption_reporter_custom_list_item(5) = "Publisher"
            sysCaption_reporter_custom_list_item(6) = "Author"
            sysCaption_reporter_custom_list_item(7) = "Year"
            sysCaption_reporter_custom_list_item(8) = "Language"
            sysCaption_reporter_custom_list_item(9) = "Length"
            sysCaption_reporter_custom_list_item(10) = "PlayLength"
            sysCaption_reporter_custom_list_item(11) = "PlayDay"
            sysCaption_reporter_custom_list_item(12) = "PlayTime"
            sysCaption_reporter_custom_list_item(13) = "AirCode"

            sysCaption_reporter_custom_list_item(14) = "Style"
            sysCaption_reporter_custom_list_item(15) = "Album"
            sysCaption_reporter_custom_list_item(16) = "Origin"
            sysCaption_reporter_custom_list_item(17) = "EndOfPlayTime"
            sysCaption_reporter_custom_list_item(18) = ""
            sysCaption_reporter_custom_list_item(19) = ""
            sysCaption_reporter_custom_list_item(20) = ""

            sysTag_reporter_custom_list_item(0) = ""
            sysTag_reporter_custom_list_item(1) = "id"
            sysTag_reporter_custom_list_item(2) = "performer"
            sysTag_reporter_custom_list_item(3) = "title"
            sysTag_reporter_custom_list_item(4) = "version"
            sysTag_reporter_custom_list_item(5) = "publisher"
            sysTag_reporter_custom_list_item(6) = "author"
            sysTag_reporter_custom_list_item(7) = "year"
            sysTag_reporter_custom_list_item(8) = "language"
            sysTag_reporter_custom_list_item(9) = "length"
            sysTag_reporter_custom_list_item(10) = "playlength"
            sysTag_reporter_custom_list_item(11) = "playday"
            sysTag_reporter_custom_list_item(12) = "playTime"
            sysTag_reporter_custom_list_item(13) = "airCode"

            sysTag_reporter_custom_list_item(14) = "style"
            sysTag_reporter_custom_list_item(15) = "album"
            sysTag_reporter_custom_list_item(16) = "origin"
            sysTag_reporter_custom_list_item(17) = "endOfPlayTime"
            sysTag_reporter_custom_list_item(18) = "free1"
            sysTag_reporter_custom_list_item(19) = "free2"
            sysTag_reporter_custom_list_item(20) = "free3"

            sysCaption_reporter_custom_list_display(0) = "MUSIC"
            sysCaption_reporter_custom_list_display(1) = "Text files(*.txt)|*.txt"
            sysCaption_reporter_custom_list_display(2) = "Save playlist to file"

            sysCaption_reporter_custom_list_display(3) = "Upper case"
            sysCaption_reporter_custom_list_display(4) = "Foreign"
            sysCaption_reporter_custom_list_display(5) = "Domestic"

            sysCaption_reporter_custom_list_display(6) = "monday (previous week)"
            sysCaption_reporter_custom_list_display(7) = "tuesday (previous week)"
            sysCaption_reporter_custom_list_display(8) = "wednesday (previous week)"
            sysCaption_reporter_custom_list_display(9) = "thursday (previous week)"
            sysCaption_reporter_custom_list_display(10) = "friday (previous week)"
            sysCaption_reporter_custom_list_display(11) = "saturday (previous week)"
            sysCaption_reporter_custom_list_display(12) = "sunday (previous week)"
            sysCaption_reporter_custom_list_display(13) = "previous quarter year"
            sysCaption_reporter_custom_list_display(14) = "previous month"
            sysCaption_reporter_custom_list_display(15) = "previous year"
            sysCaption_reporter_custom_list_display(16) = "actual I. quarter year"
            sysCaption_reporter_custom_list_display(17) = "actual II. quarter year"
            sysCaption_reporter_custom_list_display(18) = "actual III. quarter year"
            sysCaption_reporter_custom_list_display(19) = "actual IV. quarter year"
            sysCaption_reporter_custom_list_display(20) = "previous year I. quarter year"
            sysCaption_reporter_custom_list_display(21) = "previous year II. quarter year"
            sysCaption_reporter_custom_list_display(22) = "previous year III. quarter year"
            sysCaption_reporter_custom_list_display(23) = "previous year IV. quarter year"
            sysCaption_reporter_custom_list_display(24) = "today"
            sysCaption_reporter_custom_list_display(25) = "every day (yesterday)"
            sysCaption_reporter_custom_list_display(26) = "Tab delimited fields, (.txt)"
            sysCaption_reporter_custom_list_display(27) = "Fixed length fields, (.txt)"
            sysCaption_reporter_custom_list_display(28) = "Column delimited fields, (.csv)"
            sysCaption_reporter_custom_list_display(29) = "Language selected"
            sysCaption_reporter_custom_list_display(30) = "Selected fields for report"
            sysCaption_reporter_custom_list_display(31) = "custom"

            sysCaptions_reporter_expression(0) = "Signed language »"
            sysCaptions_reporter_expression(1) = "Report path »"
            sysCaptions_reporter_expression(2) = "List type »"
            sysCaptions_reporter_expression(3) = "List format »"
            sysCaptions_reporter_expression(4) = "Make report"
            sysCaptions_reporter_expression(5) = "Create report"
            sysCaptions_reporter_expression(6) = "upload"
            sysCaptions_reporter_expression(7) = "Period »"
            sysCaptions_reporter_expression(8) = "List type selected"
            sysCaptions_reporter_expression(9) = "Radio selected"
            sysCaptions_reporter_expression(10) = "Period selected"
            sysCaptions_reporter_expression(11) = "Select the lists folder!"
            sysCaptions_reporter_expression(12) = "The selected path is not available!"
            sysCaptions_reporter_expression(13) = "Missing informations: "
            sysCaptions_reporter_expression(14) = "Creating manual list"
            sysCaptions_reporter_expression(15) = "The name of new list"
            sysCaptions_reporter_expression(16) = "Add new custom list"
            sysCaptions_reporter_expression(17) = "Please set the file format"
            sysCaptions_reporter_expression(18) = "Are you sure you want to delete the custom settings?"
            sysCaptions_reporter_expression(19) = "Program started"
            sysCaptions_reporter_expression(20) = "Getting login datas"
            sysCaptions_reporter_expression(21) = "Querying database"
            sysCaptions_reporter_expression(22) = "(deleted songs)"
            sysCaptions_reporter_expression(23) = "Period: "
            sysCaptions_reporter_expression(24) = "Getting plays: "
            sysCaptions_reporter_expression(25) = "Creating XML file: "
            sysCaptions_reporter_expression(26) = "Connecting to the server"
            sysCaptions_reporter_expression(27) = "Login was successfull"
            sysCaptions_reporter_expression(28) = "Uploading XML..."
            sysCaptions_reporter_expression(29) = "XML uploaded successfully"
            sysCaptions_reporter_expression(30) = "Uploading is permitted."
            sysCaptions_reporter_expression(31) = "XML didn't created"
            sysCaptions_reporter_expression(32) = "The setted period onair datas are missing!"
            sysCaptions_reporter_expression(33) = "The %(var1) radio doesn't have access for upload"
            sysCaptions_reporter_expression(34) = "No upload, just list creating."

            sysCaptions_reporter_expression(35) = "Log file missing"
            sysCaptions_reporter_expression(36) = "Processing log file"
            sysCaptions_reporter_expression(37) = "Dameta list created"

            sysCaptions_reporter_expression(38) = "Please wait"
            sysCaptions_reporter_expression(39) = "Header settings"
            sysCaptions_reporter_expression(40) = "Set enabled fields"
            sysCaptions_reporter_expression(41) = "List creation in progress..."
            sysCaptions_reporter_expression(42) = "Opening list..."
            sysCaptions_reporter_expression(43) = "Compressing list..."
            sysCaptions_reporter_expression(44) = "Uploading list..."
            sysCaptions_reporter_expression(45) = "The compressing was unsuccessfull"
            sysCaptions_reporter_expression(46) = "The file write is not set for this output format"
            sysCaptions_reporter_expression(47) = "Custom list created"
            sysCaptions_reporter_expression(48) = "Saving XML"
            sysCaptions_reporter_expression(49) = "XML file created successfully"

            sysCaptions_reporter_expression(50) = "Problem when upload: "

            sysCaptions_reporter_expression(51) = "Didn't received proper parameter"
            sysCaptions_reporter_expression(52) = "Wron user name or password"
            sysCaptions_reporter_expression(53) = "There's no security key"
            sysCaptions_reporter_expression(54) = "Bad security key"
            sysCaptions_reporter_expression(55) = "Expired security key"
            sysCaptions_reporter_expression(56) = "Data service period is not received"
            sysCaptions_reporter_expression(57) = "Data service period is not exists"
            sysCaptions_reporter_expression(58) = "You cannot upload file for this data service"
            sysCaptions_reporter_expression(59) = "Not defined..."
            sysCaptions_reporter_expression(60) = "Didn't receive uploaded file"
            sysCaptions_reporter_expression(61) = "Playlist.hu: unknown error"
            sysCaptions_reporter_expression(62) = "Total "
            sysCaptions_reporter_expression(63) = ", from "
            sysCaptions_reporter_expression(64) = " valid row"
            sysCaptions_reporter_expression(65) = " record(s)"
            sysCaptions_reporter_expression(66) = "Report cancelled."
            sysCaptions_reporter_expression(67) = "Compiling sounds."

            sysCaptions_reporter_expression(68) = "DELETED RECORD"
            sysCaptions_reporter_expression(69) = "The %(var1) radio have access for upload"
            sysCaptions_reporter_expression(70) = "BAD upload authentication datas: "

            sysCaptions_reporter_expression(71) = "records"
            sysCaptions_reporter_expression(72) = "Songs count: "
            sysCaptions_reporter_expression(73) = "The onair table is missing"
            sysCaptions_reporter_expression(74) = "-- Custom list --"
            sysCaptions_reporter_expression(75) = "Close"

            sysCaptions_reporter_expression(76) = "Playlist.hu - User:"
            sysCaptions_reporter_expression(77) = "Playlist.hu - Password:"
            sysCaptions_reporter_expression(78) = "It looks like that you haven't set any automatic uploads date to one or more radios."
            sysCaptions_reporter_expression(79) = "The next radios doesn't have settings for automatic uploads: " & vbNewLine & "%(var1)" & vbNewLine & vbNewLine & "The application will ask for it when you will run it on next time." & vbNewLine & "Do you want to ignore this notice and go to Reporter?"
            sysCaptions_reporter_expression(80) = "Radio:"
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setLanguageReporter_English: " & ex.ToString)
        End Try
    End Sub

    Public Sub setLanguageReporter_Hungarian()
        Try

            '*******************************************************************************
            '*** INTERACTION warning hungarian
            '*******************************************************************************

            '*******************************************************************************
            '*** quarter list custom settings hungarian
            '*******************************************************************************
            sysCaption_reporter_custom_list_item(0) = ""
            sysCaption_reporter_custom_list_item(1) = "Azonosító"   'ID
            sysCaption_reporter_custom_list_item(2) = "Előadó" '"Performer"
            sysCaption_reporter_custom_list_item(3) = "Műcím (er.)" '"Title"
            sysCaption_reporter_custom_list_item(4) = "Műcím (fo.)" '"Version"
            sysCaption_reporter_custom_list_item(5) = "Hangfelvételkiadó" '"Publisher"
            sysCaption_reporter_custom_list_item(6) = "Szerző" '"Author"
            sysCaption_reporter_custom_list_item(7) = "Év" '"Year"
            sysCaption_reporter_custom_list_item(8) = "Nyelv" '"Language"
            sysCaption_reporter_custom_list_item(9) = "Műidőtartam" '"Length"
            sysCaption_reporter_custom_list_item(10) = "Felhasznált időtarttam" '"PlayLength"
            sysCaption_reporter_custom_list_item(11) = "Felhasználás dátuma" '"PlayDay"
            sysCaption_reporter_custom_list_item(12) = "Felhasználás időpontja" '"PlayTime"
            sysCaption_reporter_custom_list_item(13) = "Elhangzás jellemzője" '"AirCode"

            sysCaption_reporter_custom_list_item(14) = "Stílus"
            sysCaption_reporter_custom_list_item(15) = "Album"
            sysCaption_reporter_custom_list_item(16) = "Származás"
            sysCaption_reporter_custom_list_item(17) = "Felvétel vége"
            sysCaption_reporter_custom_list_item(18) = ""
            sysCaption_reporter_custom_list_item(19) = ""
            sysCaption_reporter_custom_list_item(20) = ""

            sysTag_reporter_custom_list_item(0) = ""
            sysTag_reporter_custom_list_item(1) = "id"
            sysTag_reporter_custom_list_item(2) = "performer"
            sysTag_reporter_custom_list_item(3) = "title"
            sysTag_reporter_custom_list_item(4) = "version"
            sysTag_reporter_custom_list_item(5) = "publisher"
            sysTag_reporter_custom_list_item(6) = "author"
            sysTag_reporter_custom_list_item(7) = "year"
            sysTag_reporter_custom_list_item(8) = "language"
            sysTag_reporter_custom_list_item(9) = "length"
            sysTag_reporter_custom_list_item(10) = "playlength"
            sysTag_reporter_custom_list_item(11) = "playday"
            sysTag_reporter_custom_list_item(12) = "playTime"
            sysTag_reporter_custom_list_item(13) = "airCode"

            sysTag_reporter_custom_list_item(14) = "style"
            sysTag_reporter_custom_list_item(15) = "album"
            sysTag_reporter_custom_list_item(16) = "origin"
            sysTag_reporter_custom_list_item(17) = "endOfPlayTime"
            sysTag_reporter_custom_list_item(18) = "free1"
            sysTag_reporter_custom_list_item(19) = "free2"
            sysTag_reporter_custom_list_item(20) = "free3"

            sysCaption_reporter_custom_list_display(0) = "ZENE"
            sysCaption_reporter_custom_list_display(1) = "Szövegfájlok(*.txt)|*.txt"
            sysCaption_reporter_custom_list_display(2) = "Játszási lista mentése fájlba"

            sysCaption_reporter_custom_list_display(3) = "Nagy betűk"
            sysCaption_reporter_custom_list_display(4) = "Külföldi"
            sysCaption_reporter_custom_list_display(5) = "Hazai"

            sysCaption_reporter_custom_list_display(6) = "hétfőn (előző heti)"
            sysCaption_reporter_custom_list_display(7) = "kedden (előző heti)"
            sysCaption_reporter_custom_list_display(8) = "szerdán (előző heti)"
            sysCaption_reporter_custom_list_display(9) = "csütörtökön (előző heti)"
            sysCaption_reporter_custom_list_display(10) = "pénteken (előző heti)"
            sysCaption_reporter_custom_list_display(11) = "szombaton (előző heti)"
            sysCaption_reporter_custom_list_display(12) = "vasárnap (előző heti)"
            sysCaption_reporter_custom_list_display(13) = "előző negyedéves"
            sysCaption_reporter_custom_list_display(14) = "előző havi lista"
            sysCaption_reporter_custom_list_display(15) = "előző éves lista"
            sysCaption_reporter_custom_list_display(16) = "aktuális év I. negyedév"
            sysCaption_reporter_custom_list_display(17) = "aktuális év II. negyedév"
            sysCaption_reporter_custom_list_display(18) = "aktuális év III. negyedév"
            sysCaption_reporter_custom_list_display(19) = "aktuális év IV. negyedév"
            sysCaption_reporter_custom_list_display(20) = "előző év I. negyedév"
            sysCaption_reporter_custom_list_display(21) = "előző év II. negyedév"
            sysCaption_reporter_custom_list_display(22) = "előző év III. negyedév"
            sysCaption_reporter_custom_list_display(23) = "előző év IV. negyedév"
            sysCaption_reporter_custom_list_display(24) = "mai nap"
            sysCaption_reporter_custom_list_display(25) = "mindennap (előző napi)"
            sysCaption_reporter_custom_list_display(26) = "Tabb-bal elválasztott mezők, (.txt)"
            sysCaption_reporter_custom_list_display(27) = "Rögzített hosszúságú mezők, (.txt)"
            sysCaption_reporter_custom_list_display(28) = "Vesszővel elválasztott mezők, (.csv)"
            sysCaption_reporter_custom_list_display(29) = "Jelölt nyelv kiválasztása"
            sysCaption_reporter_custom_list_display(30) = "A listában résztvevő mezők"
            sysCaption_reporter_custom_list_display(31) = "egyéni"

            sysCaptions_reporter_expression(0) = "Nyelv jelölése »"
            sysCaptions_reporter_expression(1) = "Fájl mappa »"
            sysCaptions_reporter_expression(2) = "Lista típusa »"
            sysCaptions_reporter_expression(3) = "Lista formátuma »"
            sysCaptions_reporter_expression(4) = "Manuális játszási lista készítése"
            sysCaptions_reporter_expression(5) = "Lista készítése"
            sysCaptions_reporter_expression(6) = "feltöltése"
            sysCaptions_reporter_expression(7) = "Időszak »"
            sysCaptions_reporter_expression(8) = "Lista típus kiválasztása"
            sysCaptions_reporter_expression(9) = "Rádió kiválasztása"
            sysCaptions_reporter_expression(10) = "Időszak kiválasztása"
            sysCaptions_reporter_expression(11) = "Válaszd ki az listák mappáját!"
            sysCaptions_reporter_expression(12) = "A célmappa nem létezik!"
            sysCaptions_reporter_expression(13) = "Hiányzó adatok: "
            sysCaptions_reporter_expression(14) = "Manuális lista készítése"
            sysCaptions_reporter_expression(15) = "Az új lista neve"
            sysCaptions_reporter_expression(16) = "Új egyéni típusú lista hozzáadása"
            sysCaptions_reporter_expression(17) = "Adja meg a fájl formátumát"
            sysCaptions_reporter_expression(18) = "Törli az egyéni beállítást?"
            sysCaptions_reporter_expression(19) = "Program elindult"
            sysCaptions_reporter_expression(20) = "Login adatok lekérdezése"
            sysCaptions_reporter_expression(21) = "Adatbázis lekérdezése"
            sysCaptions_reporter_expression(22) = "(törölt dalok)"
            sysCaptions_reporter_expression(21) = "Időszak: "
            sysCaptions_reporter_expression(24) = "Elhangzások lekérdezése: "
            sysCaptions_reporter_expression(25) = "XML fájl készítése: "
            sysCaptions_reporter_expression(26) = "Kapcsolódás a szerverhez"
            sysCaptions_reporter_expression(27) = "Sikeres azonosítás"
            sysCaptions_reporter_expression(28) = "XML feltöltése..."
            sysCaptions_reporter_expression(29) = "XML sikeresen feltöltve"
            sysCaptions_reporter_expression(30) = "A feltöltés tiltva van."
            sysCaptions_reporter_expression(31) = "Nem készült el az XML fájl"
            sysCaptions_reporter_expression(32) = "Hiányzanak a megadott időszak sugárzási adatai!"
            sysCaptions_reporter_expression(33) = "A(z) %(var1) radióban nincs feltöltési hozzáférés"
            sysCaptions_reporter_expression(34) = "Nincs feltöltés, csak lista készítés."

            sysCaptions_reporter_expression(35) = "Hiányzik a log fájl"
            sysCaptions_reporter_expression(36) = "Log fájl feldolgozása"
            sysCaptions_reporter_expression(37) = "Dameta lista elkészült"

            sysCaptions_reporter_expression(38) = "Kérjük, várjon"
            sysCaptions_reporter_expression(39) = "Fejléc beállítások"
            sysCaptions_reporter_expression(40) = "Engedélyezett mezők beállítása"
            sysCaptions_reporter_expression(41) = "Lista készítése folyamatban..."
            sysCaptions_reporter_expression(42) = "Lista megnyitása..."
            sysCaptions_reporter_expression(43) = "Lista kompresszálása ..."
            sysCaptions_reporter_expression(44) = "Lista feltöltése ..."
            sysCaptions_reporter_expression(45) = "A kompresszálás nem sikerült"
            sysCaptions_reporter_expression(46) = "Ehhez a kimeneti formátumhoz még nincs beállítva a fájl kiírás"
            sysCaptions_reporter_expression(47) = "Egyéni lista elkészült"
            sysCaptions_reporter_expression(48) = "XML mentése"
            sysCaptions_reporter_expression(49) = "XML fájl elkészült"

            sysCaptions_reporter_expression(50) = "Probléma a feltöltés során: "

            sysCaptions_reporter_expression(51) = "Nem érkezett megfelelő paraméter"
            sysCaptions_reporter_expression(52) = "Hibás felhasználó név és/vagy jelszó"
            sysCaptions_reporter_expression(53) = "Nem érkezett biztonsági kulcs"
            sysCaptions_reporter_expression(54) = "Hibás a küldött biztonsági kulcs"
            sysCaptions_reporter_expression(55) = "Lejárt a küldött biztonsági kulcs"
            sysCaptions_reporter_expression(56) = "Nem érkezett adatszolgáltatási idszak (period)"
            sysCaptions_reporter_expression(57) = "Nem létezik a küldött adatszolgáltatási idszak"
            sysCaptions_reporter_expression(58) = "A megadott adatszolgáltatási idszakhoz már nem lehet file-t feltölteni"
            sysCaptions_reporter_expression(59) = "Még nincs definiálva..."
            sysCaptions_reporter_expression(60) = "Nem érkezett feltöltött fájl"
            sysCaptions_reporter_expression(61) = "Playlist.hu: ismeretlen hiba"
            sysCaptions_reporter_expression(62) = "Összesen"
            sysCaptions_reporter_expression(63) = ", ebből "
            sysCaptions_reporter_expression(64) = " érvényes sor"
            sysCaptions_reporter_expression(65) = " rekord"
            sysCaptions_reporter_expression(66) = "Bevallás megszakítva."
            sysCaptions_reporter_expression(67) = "Hanganyagok összeállítása."

            sysCaptions_reporter_expression(68) = "TÖRÖLT FELVÉTEL"
            sysCaptions_reporter_expression(69) = "A(z) %(var1) radióban van feltöltési hozzáférés"
            sysCaptions_reporter_expression(70) = "HIBÁS feltöltési hitelesítési adatok: "

            sysCaptions_reporter_expression(71) = "felvételek"
            sysCaptions_reporter_expression(72) = "Dalok száma: "
            sysCaptions_reporter_expression(73) = "Hiányzik az elhangzás tábla"

            sysCaptions_reporter_expression(74) = "-- Egyéni lista --"
            sysCaptions_reporter_expression(75) = "Bezár"

            sysCaptions_reporter_expression(76) = "Playlist.hu - Felhasználó:"
            sysCaptions_reporter_expression(77) = "Playlist.hu - Jelszó:"
            sysCaptions_reporter_expression(78) = "Úgy tűnik, hogy egy vagy több rádióhoz még nem rendelkezel automatikus feltöltési beállításokkal."
            sysCaptions_reporter_expression(79) = "A következő rádiónál még nem lettek megadva az automatikus feltöltéssel kapcsolatos adatok: " & vbNewLine & "%(var1)" & vbNewLine & vbNewLine & "Az alkalmazás következő indításakor a program ismételten kéri majd az adatokat." & vbNewLine & "Így is szeretnél továbblépni a Reporter alkalmazáshoz?"
            sysCaptions_reporter_expression(80) = "Rádió:"

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setLanguageReporter_Hungarian: " & ex.ToString)
        End Try
       
    End Sub


End Module

