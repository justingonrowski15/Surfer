Attribute VB_Name = "modComStringManipulation"
Option Explicit

' subroutine to normalize 1 piece of data Capitalize
'           Inputs:  char label                             10/29/91
'          Outputs:  Normalized Label
'
' Rules Cap char after [ ][>][-][.][/][#][0-9][&][Mc][,][(],[\],[|]
'       Cap char after [!][@][$][%][^][*][+][=]["]['(not s)]
'       abbreviations [po][nw][ne][sw][se][ii] are capitalized
'       abbreviations [st][th][nd][rd][c/o]    are not capitalized
'               words [of][and]                are not capitalized
Public Function LwrToUpprCase(ByVal edit$) As String
On Error GoTo ErrorHandler

    Dim a$, b$, c$, i%
    On Error Resume Next

    If Len(Trim(edit$)) = 0 Then
        LwrToUpprCase = edit$
        Exit Function
    End If

    edit$ = edit$ + Space$(3)       'end of word match ???
    Mid$(edit$, 1, 1) = UCase$(Mid$(edit$, 1, 1)) 'cap first char
    If Mid$(edit$, 1, 3) = "Po " Then
        Mid$(edit$, 1, 3) = "PO " 'PO Box cap
    End If
    b$ = "NwNeSwSeIi"       'NW NE SW SE II
    If Mid$(edit$, 1, 2) = "Mc" Then
        Mid$(edit$, 3, 1) = UCase$(Mid$(edit$, 3, 1))
    End If
    If Mid$(edit$, 1, 1) > Chr$(47) And Mid$(edit$, 1, 1) < Chr$(58) Then
        Mid$(edit$, 2, 1) = UCase$(Mid$(edit$, 2, 1)) 'nos 0 - 9
    End If
    c$ = " >-./#&,(!@$%^*+=\|" & Chr(34)
    If InStr(c$, Mid$(edit$, 1, 1)) > 0 Then
        Mid$(edit$, 2, 1) = UCase$(Mid$(edit$, 2, 1))
    End If
    For i% = 2 To Len(edit$)
        If InStr(b$, Mid$(edit$, i%, 2)) > 0 Then
            If Mid$(edit$, i% - 1, 1) = " " And Mid$(edit$, i% + 2, 1) = " " Then
                Mid$(edit$, i%, 2) = UCase$(Mid$(edit$, i%, 2))
            End If
            i% = i% + 2
        End If
        If Mid$(edit$, i%, 4) = " of " Then 'dont cap word "of"
            i% = i% + 2
            GoTo skipcapchar
        ElseIf Mid$(edit$, i%, 5) = " and " Then 'dont cap word "and"
            i% = i% + 3
            GoTo skipcapchar
        
        ElseIf Mid$(edit$, i%, 5) = " c/o " Then 'dont cap abbrev c/o
            i% = i% + 3
            GoTo skipcapchar
        End If
        If InStr(c$, Mid$(edit$, i%, 1)) > 0 And i% < Len(edit$) Then
            Mid$(edit$, i% + 1, 1) = UCase(Mid$(edit$, i% + 1, 1))
        End If
        If Mid$(edit$, i%, 1) = Chr$(39) And Mid$(edit$, i% + 1, 1) <> "s" Then
            Mid$(edit$, i% + 1, 1) = UCase$(Mid$(edit$, i% + 1, 1)) 'O'Malley's
        End If
        If Mid$(edit$, i%, 2) = "Mc" Then
            Mid$(edit$, i% + 2, 1) = UCase$(Mid$(edit$, i% + 2, 1))
        End If
        If InStr("0123456789", Mid$(edit$, i%, 1)) > 0 Then 'nos 0-9
            a$ = Mid$(edit$, i% + 1, 2)
            If a$ <> "st" And a$ <> "th" And a$ <> "nd" And a$ <> "rd" Then
                Mid$(edit$, i% + 1, 1) = UCase$(Mid$(edit$, i% + 1, 1)) 'no's 0-9
            End If
        End If
skipcapchar:
    Next i%
    edit$ = RTrim$(edit$) 'trim space added earlier

    LwrToUpprCase = edit$

Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "LwrToUpprCase: " & Err.Number)
End Function

