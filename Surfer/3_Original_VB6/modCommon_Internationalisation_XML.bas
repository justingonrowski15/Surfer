Attribute VB_Name = "modCommon_Internationalisation_XML"
Option Explicit

Public xmlLanguageArray_ID() As String
Public xmlLanguageArray_Text() As String

Private Function convertThisXmlText(inputString As String) As String
On Error GoTo ErrorHandler
    
    Dim str As String
    
    str = inputString
    str = Replace$(str, "\n", vbNewLine)
    str = Replace$(str, "&apos,", "'")
    str = Replace$(str, "&amp", "&")
     
    convertThisXmlText = str
    
ExitFromSub:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "convertThisXmlText: " & " " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Function

Public Function openXML(selLanguageID As String) As Boolean
On Error GoTo ErrorHandler
    
    Dim sourceXML As String
    Dim xmlDoc As DOMDocument30
    Dim nodes As IXMLDOMNodeList
    Dim Node As IXMLDOMNode
    
    Set xmlDoc = New DOMDocument30
    
    Dim thisID As String
    Dim thisText As String
    
    Dim newIndex As Long
    
    sourceXML = defCommonPath & "\resources\languages\lang_" & selLanguageID & ".xml"
    'Debug.Print sourceXML
    
    If xmlDoc.Load(sourceXML) = False Then
        Debug.Print "can't load " & sourceXML & " " & xmlDoc.parseError.errorCode, , xmlDoc.parseError.reason
    End If
    
    Set nodes = xmlDoc.selectNodes("//label")
    
    Erase xmlLanguageArray_ID
    Erase xmlLanguageArray_Text
    
    For Each Node In nodes
        thisID = Left$(Node.text, 11)
        thisText = Mid$(Node.text, 13)
           
        If (Not xmlLanguageArray_ID) = True Then
           newIndex = 0
        Else
           newIndex = UBound(xmlLanguageArray_ID) + 1
        End If
          
        ReDim Preserve xmlLanguageArray_ID(newIndex)
        ReDim Preserve xmlLanguageArray_Text(newIndex)
          
        xmlLanguageArray_ID(newIndex) = thisID
        xmlLanguageArray_Text(newIndex) = convertThisXmlText(thisText)
    Next
    
    openXML = True
    
ExitFromSub:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "openXML: " & " " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Function


Public Function getLanguageTextSimple(intext As String) As String
On Error GoTo ErrorHandler
    
    getLanguageTextSimple = Replace$(intext, "\n", vbNewLine)
    
ExitFromSub:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getLanguageTextSimple: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Function

Public Function GetThisLangText(languageString As String, variables As String) As String
On Error GoTo ErrorHandler
    
    Dim varsArray() As String
    Dim str As String
    Dim i As Integer
    
    varsArray = Split(variables, "|")
    str = languageString
    str = Replace$(str, "%(Var", "%(var")
    
    For i = 0 To UBound(varsArray)
        str = Replace$(str, "%(var" & i + 1 & ")", varsArray(i))
    Next i
    
    GetThisLangText = Replace$(str, "\n", vbNewLine)
    
ExitFromSub:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "GetThisLangText: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Function

Public Function getLangTextWithNewline(ByVal inputString As String) As String
On Error GoTo ErrorHandler
    
    getLangTextWithNewline = Replace$(inputString, "\n", vbNewLine)
    
ExitFromSub:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getLangTextWithNewline: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Function

Public Function getTitleWithFirstLetterUcaption(selText As String) As String
On Error GoTo ErrorHandler
    
    Dim strResult As String
    
    strResult = LCase(selText)
    strResult = Left$(strResult, 1) & Mid(strResult, 2, Len(strResult) - 1)
    getTitleWithFirstLetterUcaption = strResult
    
ExitFromSub:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getTitleWithFirstLetterUcaption: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Function

Public Sub loadLanguageXML(languageID As Integer)
On Error GoTo ErrorHandler
    
    Dim xmlFile As String
    Dim xmlDoc As DOMDocument30
    
    xmlFile = defCommonPath & "\RESOURCES\LANGUAGES\lang_" & Format(languageID, "00") & ".xml"
    
    Set xmlDoc = New DOMDocument30
    If xmlDoc.Load(xmlFile) = False Then
        Debug.Print "can't load " & xmlFile
        Exit Sub
    End If
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "loadLanguageXML: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Function getLanguageCodeFromXmlFile(xmlFile As String) As String
On Error GoTo ErrorHandler
    
    Dim codeStr As String
    
    codeStr = LCase(xmlFile)
    codeStr = Replace$(codeStr, "lang_", "")
    codeStr = Replace$(codeStr, ".xml", "")
    codeStr = Replace$(codeStr, "_1", "")
    codeStr = Replace$(codeStr, "_2", "")
    
    getLanguageCodeFromXmlFile = codeStr
    
ExitFromSub:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "getLanguageCodeFromXmlFile: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Function

' new variables
'sysCaptions_news_warning(40) = "Válassza ki azt a hírcsoportot, amelyhez hozzá szeretné adni az új hírt!"

