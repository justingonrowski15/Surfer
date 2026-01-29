Attribute VB_Name = "modComDividePerformers"
Option Explicit

Dim dividerArray() As String
Private Const collabDividers As String = "feat feat. ft ft. featuring vs. vs vers vers. versus & , and with pres pres. presents - /"

Public Function getDividers() As String
On Error GoTo ErrorHandler
    
    getDividers = collabDividers
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "createDivideArray: " & Err.Number & "  " & Err.Description)
End Function

Public Sub createDivideArray()
On Error GoTo ErrorHandler
    
    Dim dividerCommand As String
    
    Dim D As Integer    ' index
    Dim selDivider As String
    
    dividerCommand = Trim$(collabDividers)
    dividerCommand = LCase(dividerCommand)
    
    If Len(dividerCommand) = 0 Then
        MsgBox "Adja meg az elválasztókat", vbInformation, ""
        Exit Sub
    End If
    
    dividerArray = Split(dividerCommand, " ")
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "createDivideArray: " & Err.Number & "  " & Err.Description)
End Sub

Public Function checkDividerInString(selPerformer As String) As Boolean
On Error GoTo ErrorHandler
    
    Dim i As Integer
    Dim selDivider
    Dim P As Integer
    Dim selPerformerLCase As String
    Dim dividerStringFound As Boolean
    
    selPerformerLCase = Trim(LCase(selPerformer))
    
    ' search for performer2
    For i = 0 To UBound(dividerArray)
        selDivider = " " & Trim(dividerArray(i)) & " "      ' trailing space
        If selDivider = " , " Then selDivider = "," ' remove trailing space
   
        P = InStr(selPerformerLCase, selDivider)
        
        If P > 0 Then
            dividerStringFound = True
            Exit For
        End If
    Next i
    
    checkDividerInString = dividerStringFound
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkDividerInString: " & Err.Number & "  " & Err.Description)
End Function

Public Function DividePerformer(selPerformer As String, objTextType As String, objPerformer1 As Object, objPerformer2 As Object, objPerformer3 As Object, objCollab1 As Object, objCollab2 As Object) As String
On Error GoTo ErrorHandler
    
    Dim i As Integer
    Dim J As Integer
    Dim selDivider As String
    Dim selPerformerLCase As String
    
    Dim P2 As Integer
    Dim P3 As Integer
    
    Dim performer1 As String
    Dim performer2 As String
    Dim performer3 As String
    
    Dim collab1 As String
    Dim collab2 As String
    Dim foundP(0 To 10) As Integer
    Dim foundCollab(0 To 10) As String
    Dim a As Integer
    
    selPerformerLCase = LCase(selPerformer)
'
'    If checkWellKnownArtists_WithAnd(selPerformerLCase) = True Then
'        objPerformer1 = selPerformer
'        objPerformer2 = ""
'        objPerformer3 = ""
'
'        objCollab1 = ""
'        objCollab2 = ""
'        Exit Function
'    End Select
    
    createDivideArray
    
    performer1 = selPerformer
    
    ' search for performer2
    For i = 0 To UBound(dividerArray)
        selDivider = " " & Trim(dividerArray(i)) & " "      ' trailing space
        If selDivider = " , " Then selDivider = "," ' remove trailing space
        
        P2 = InStr(selPerformerLCase, selDivider)
        
        If P2 > 0 Then
            foundP(a) = P2
            foundCollab(a) = selDivider
            a = a + 1
        End If
    Next i
    
    If foundP(0) > 0 Or foundP(1) > 0 Then
        ' initially first found is result
        P2 = foundP(0)
        collab1 = foundCollab(0)
        
        ' but, if second collab exist and it's index is smaller than first
        If foundP(1) > 0 And foundP(1) < foundP(0) Then
            P2 = foundP(1)
            collab1 = foundCollab(1)
        End If
        
        performer1 = Left$(selPerformer, P2 - 1)
        performer2 = Mid$(selPerformer, P2 + Len(collab1))
        collab1 = correctCollabString(Trim(collab1))
        
        ' search for performer 3
        For J = 0 To UBound(dividerArray)
            selDivider = " " & Trim(dividerArray(J)) & " "
            If selDivider = " , " Then selDivider = "," ' remove trailing space
            P3 = InStr(LCase(performer2), selDivider)
            
            If P3 > 0 Then
                performer3 = Mid$(performer2, P3 + Len(selDivider))
                performer2 = Left$(performer2, P3 - 1)
                collab2 = correctCollabString(Trim(selDivider))
                Exit For
            End If
        Next J
    End If
   
    If objTextType = "caption" Then
        objPerformer1.Caption = Replace$(performer1, "&", "&&")
        objPerformer2.Caption = Replace$(performer2, "&", "&&")
        objPerformer3.Caption = Replace$(performer3, "&", "&&")
    
        objCollab1.Caption = Replace$(collab1, "&", "&&")
        objCollab2.Caption = Replace$(collab2, "&", "&&")
    Else
        objPerformer1.text = performer1
        objPerformer2.text = performer2
        objPerformer3.text = performer3
    
        objCollab1.text = collab1
        objCollab2.text = collab2
    End If
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "DividePerformer: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

Private Function checkWellKnownArtists_WithAnd(ByVal selPerformer As String) As Boolean
On Error GoTo ErrorHandler
    
    Select Case selPerformer
        Case "kool & the gang", "kool and the gang", "the good, the bad and dread", "(the) good, the bad and the queen", "touch and go", "touch & go", "jam and spoon", "john & yoko", "wu-2"
            checkWellKnownArtists_WithAnd = True
        
        Case "ac/dc", "earth , wind & fire", "earth , wind And fire", "eagle-eye cherry", "jazz & az", "jazz&az", "kc & the sunshine band", "kc and the sunshine band"
            checkWellKnownArtists_WithAnd = True
            
        Case "kartina and the waves", "katrina & the waves", "bon -bon", "amadou & mariam", "anna & the barbies", "anna and the barbies"
            checkWellKnownArtists_WithAnd = True
        Case "baldwin and the whiffles", "baldwin & the whiffles", "bambi & the boys", "bambi and the boys", "barefoot & shitfaced", "barefoot and shitfaced", "bar -kays", "bar -kays", "beavis and butt-head", "bill haley & his comets", "bill haley and his comets", "bin -jip"
            checkWellKnownArtists_WithAnd = True
        Case "bird and the bee", "brandy and monica", "brintkley and parker", "sly and robbie", "sly and the family stone", "keyser and shuriken", "sneekie and toyboy", "toots and the maytals", "pumpkin and the profile", "all -stars", "chris joss and his orchestra", "balwin and the whiffles", "les elgart and his orchestra", "herman kelly And life"
            checkWellKnownArtists_WithAnd = True
        Case "dick dale and his del tones", "badmarsh amd shri", "me first and the gimme gimmes", "mcalmont and butler", "dzihan and kamien", "die and skitz", "urban S And bab", "juliette and the licks", "reverend and makers", "kinny and horne", "(the) good, the bad and the queen"
            checkWellKnownArtists_WithAnd = True
        Case "trolle and siebenhaar", "tegan and sara", "tilly and the wall", "bird and the bee (the)", "brandy and monica", "rae & christian", "shirley & company", "shirley and company", "ozzy & ol'dirty", "c & c music factory", "tito & tarantula", "eric b & rakim"
            checkWellKnownArtists_WithAnd = True
        Case "bill & ben chapman", "bill & ben baggio", "maceo & the macks", "birds & brass", "bt & the roots", "huey lewis & the news", "huey lewis and the news", "simon & garfunkel", "emerson lake & palmer", "greenboy & quantic", "kraak & smaak", "collén & webb", "amadou & mariam", "kinny & horne", "makossa & megablast"
            checkWellKnownArtists_WithAnd = True
        Case "layo & bushwacka!", "brancaccio & aisher", "palov & mishkin", "bost & bim", "deekline & wizard", "dzihan & kamien", "tumi & the volume", "milk and sugar", "milk & sugar", "lola & symbien", "soerii & poolek", "chase & status", "hall & oates", "hall and oates"
            checkWellKnownArtists_WithAnd = True
        Case "istván, a király", "mumm - ra", "run–d.m.c.", "nick cave & the bad seeds", "nick cave and the bad seeds", "vmoto-rock"""
            checkWellKnownArtists_WithAnd = True
        Case "nitus and the rollin' dice"
            checkWellKnownArtists_WithAnd = True
    End Select
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "DividePerformer: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

Public Function DividePerformer_ByRef(selPerformer As String, ByRef objPerformer1 As String, ByRef objPerformer2 As String, ByRef objPerformer3 As String, ByRef objCollab1 As String, ByRef objCollab2 As String) As String
On Error GoTo ErrorHandler
    
    Dim i As Integer
    Dim J As Integer
    Dim selDivider As String
    Dim selPerformerLCase As String
    
    Dim P2 As Integer
    Dim P3 As Integer
    
    Dim performer1 As String
    Dim performer2 As String
    Dim performer3 As String
    
    Dim collab1 As String
    Dim collab2 As String
    Dim foundP(0 To 10) As Integer
    Dim foundCollab(0 To 10) As String
    Dim a As Integer
    
    selPerformerLCase = Trim$(LCase(selPerformer))
    
    If checkWellKnownArtists_WithAnd(LCase(selPerformer)) = True Then
        objPerformer1 = selPerformer
        objPerformer2 = ""
        objPerformer3 = ""
    
        objCollab1 = ""
        objCollab2 = ""
        Exit Function
    End If
    
    createDivideArray
    
    performer1 = selPerformer
    
    ' search for performer2
    For i = 0 To UBound(dividerArray)
        selDivider = " " & Trim(dividerArray(i)) & " "      ' trailing space
        If selDivider = " , " Then selDivider = "," ' remove trailing space
        
        P2 = InStr(selPerformerLCase, selDivider)
        
        If P2 > 0 Then
            foundP(a) = P2
            foundCollab(a) = selDivider
            a = a + 1
        End If
    Next i
    
    If foundP(0) > 0 Or foundP(1) > 0 Then
        ' initially first found is result
        P2 = foundP(0)
        collab1 = foundCollab(0)
        
        ' but, if second collab exist and it's index is smaller than first
        If foundP(1) > 0 And foundP(1) < foundP(0) Then
            P2 = foundP(1)
            collab1 = foundCollab(1)
        End If
        
        performer1 = Left$(selPerformer, P2 - 1)
        performer2 = Mid$(selPerformer, P2 + Len(collab1))
        collab1 = correctCollabString(Trim(collab1))
        
        ' search for performer 3
        For J = 0 To UBound(dividerArray)
            selDivider = " " & Trim(dividerArray(J)) & " "
            If selDivider = " , " Then selDivider = "," ' remove trailing space
            P3 = InStr(LCase(performer2), selDivider)
            
            If P3 > 0 Then
                performer3 = Mid$(performer2, P3 + Len(selDivider))
                performer2 = Left$(performer2, P3 - 1)
                collab2 = correctCollabString(Trim(selDivider))
                Exit For
            End If
        Next J
    End If
   
    
    objPerformer1 = performer1
    objPerformer2 = performer2
    objPerformer3 = performer3
    
    objCollab1 = collab1
    objCollab2 = collab2
   
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "DividePerformer_ByRef: " & Err.Number & "  " & Err.Description & " " & Erl)
End Function

Public Function correctCollabString(selCollab As String) As String
On Error GoTo ErrorHandler
    
    Select Case selCollab
        Case "ft"
            correctCollabString = "feat."
        Case "ft."
            correctCollabString = "feat."
        Case "feat"
            correctCollabString = "feat."
        Case "featuring"
            correctCollabString = "feat."
        Case "vs"
            correctCollabString = "vs."
        Case "vers"
            correctCollabString = "vs."
        Case "vers."
            correctCollabString = "vs."
        Case "versus"
            correctCollabString = "vs."
        Case ","
        
        Case ""
        Case Else
            correctCollabString = selCollab
    End Select

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "correctCollabString: " & Err.Number & "  " & Err.Description)
End Function

Public Sub formatTitleFromFileName(ByVal callerForm As Form, extractedFileName As String)
On Error GoTo ErrorHandler
    
    Dim performer As String
    Dim title As String
    Dim version As String
    Dim extID As String
    
    DivideText extractedFileName, defFormatFile_Title, defFormatFile_Version, defFormatFile_ExtID, _
                performer, title, version, extID
    
    With callerForm
        .lblSoundPerformer.Caption = Trim(performer)
        .lblSoundPerformer.Tag = Trim(performer)
        
        If Len(title) > 0 Then
            .lblSoundTitle.Caption = Trim(title)
            .lblSoundVersion.Caption = Trim(version)
            .lblSoundExtID.Caption = Trim(extID)
        Else
            .lblSoundTitle.Caption = Trim(version)
            .lblSoundVersion.Caption = ""
            .lblSoundExtID.Caption = ""
        End If
    End With

Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "formatTitleFromFileName: " & Err.Number & "  " & Err.Description)
End Sub

Public Function ExtractF(sFileName As String) As String
On Error GoTo ErrorHandler
    
    Dim fName As String
    Dim ExtrFName As String
    
    fName = UCase(sFileName)
    fName = Replace(fName, ".UMX", "")
    fName = Replace(fName, ".S44.S44", ".S44")
    fName = Replace(fName, ".S48.S44", ".S48")
    fName = Replace(fName, ".WAV.S44", ".WAV")
    fName = Replace(fName, ".MP3.S44", ".MP3")
    fName = Replace(fName, ".MP2.S44", ".MP2")
    fName = Replace(fName, ".OGG.S44", ".OGG")
    fName = Replace(fName, ".PCX.S44", ".PCX")
    
    
    ExtrFName = Replace(ExtractFileName(fName), ".UMX", "")
    ExtrFName = Replace(ExtractFileName(ExtrFName), ".S48", "")
    ExtrFName = Replace(ExtractFileName(ExtrFName), ".WAV", "")
    ExtrFName = Replace(ExtractFileName(ExtrFName), ".MP3", "")
    ExtrFName = Replace(ExtractFileName(ExtrFName), ".MP2", "")
    ExtrFName = Replace(ExtractFileName(ExtrFName), ".OGG", "")
    ExtrFName = Replace(ExtractFileName(ExtrFName), ".PCX", "")
    
    ExtrFName = LCase(ExtrFName)
    ExtrFName = LwrToUpprCase(ExtrFName)
    
    ExtractF = ExtrFName
    
Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "ExtractF: " & Err.Number & "  " & Err.Description)
End Function

Public Sub DivideText(ByVal inputText As String, _
                        ByVal divTitle As String, ByVal divVersion As String, ByVal divExtID As String, _
                        ByRef performer As String, ByRef title As String, ByRef version As String, ByRef extID As String)

On Error GoTo ErrorHandler
        
    Dim pos As Long
    
    Dim thisPerformer As String
    Dim thisTitle As String
    Dim thisVersion As String
    Dim thisExtID As String
    
    Dim versionFound As Boolean
    
    divTitle = Trim(divTitle)
    divVersion = Trim(divVersion)
    divExtID = Trim(divExtID)
    
    ' if none divider setted, fill only title
    If Len(divTitle) = 0 And Len(divVersion) = 0 And Len(divExtID) Then
        title = inputText
        Exit Sub
    End If

    ' Get the text before divTitle.
    pos = InStr(inputText, divTitle)
    If pos = 0 Then
        ' dividerTitle is missing. Set performer = "".
        thisPerformer = ""
    Else
        ' Set performer.
        thisPerformer = Trim(Left$(inputText, pos - 1))

        ' Remove up to target1 from the string.
        inputText = Mid$(inputText, pos + Len(divTitle))
    End If
    
    ' if filled only first divider
    If divVersion = "" And divExtID = "" Then
        performer = thisPerformer
        title = inputText
        version = ""
        extID = ""
        Exit Sub
    End If
     
    ' Get the text before divVersion.
    pos = InStr(inputText, divVersion)
    If pos = 0 Then
        If Len(divExtID) > 0 Then
            ' Get the text before divExtID.
            pos = InStr(inputText, divExtID)
            If pos > 0 Then
                thisTitle = Trim(Left$(inputText, pos - 1))
            Else
                ' target2 is missing
                thisTitle = inputText
            End If
        Else
            thisTitle = inputText
        End If
    Else
        If Len(divVersion) > 0 Then
            ' Set title.
            thisTitle = Trim(Left$(inputText, pos - 1))
            versionFound = True
        Else
            'thisTitle = inputText
            ' Get the text before divExtID.
            pos = InStr(inputText, divExtID)
            If pos > 0 Then
                thisTitle = Trim(Left$(inputText, pos - 1))
            Else
                ' target2 is missing
                thisTitle = inputText
            End If
        End If
        
        ' Remove up to target2 from the string.
        inputText = Mid$(inputText, pos + Len(divVersion))
    End If
    
    ' if filled divTitle and divVersion
    If divExtID = "" Then
        performer = thisPerformer
        title = thisTitle
        If pos > 0 Then
            version = inputText
            version = Trim(Replace$(inputText, ")", ""))
        Else
            version = ""
        End If
        extID = ""
        Exit Sub
    End If
    
    ' Get the text before divExtID.
    pos = InStr(inputText, divExtID)
    If pos = 0 Then
        ' target3 is missing. Set version = "".
        If versionFound = True Then thisVersion = inputText
    Else
        ' Set version.
        If versionFound = True Then thisVersion = Left$(inputText, pos - 1)

        ' Remove up to target3 from the string.
        inputText = Mid$(inputText, pos + Len(divExtID))
    End If
    
    performer = thisPerformer
    title = thisTitle
    version = Trim(Replace$(thisVersion, ")", ""))
    If pos > 0 Then extID = inputText
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "SSource DivideText: " & Err.Number & "  " & Err.Description)
End Sub
