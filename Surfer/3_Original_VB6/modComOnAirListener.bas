Attribute VB_Name = "modComOnAirListener"
Option Explicit

Public displayIndex As Byte
Public onAirTime(6) As String
Public onAirItem(6) As String


Public Function checkFileModifiedDate(ByVal xmlFile As String) As String
On Error GoTo ErrorHandler

    Dim fso As Scripting.FileSystemObject
    Set fso = New Scripting.FileSystemObject
    Dim filFile As Scripting.file
    Set filFile = fso.GetFile(xmlFile)
    
    If sFileExist2(xmlFile) = False Then Exit Function
    
    checkFileModifiedDate = filFile.DateLastModified
    
    Set fso = Nothing
    Set filFile = Nothing

ErrorExiting:
    Exit Function
ErrorHandler:
    Call ErrorLogWrite("ERR", "checkFileModifiedDate: " & Err.Number & "  " & Err.Description)
    Resume ErrorExiting
End Function

Public Sub newMediaRead_Player(xmlFile As String)
On Error GoTo ErrorHandler

    Dim xml_doc As DOMDocument
    Dim root_node As IXMLDOMElement
    Dim record_node As IXMLDOMElement
    Dim txt As String
    Dim values() As String
    
    Dim resultStringTime As String
    Dim resultStringOnAirItem As String
    
    Dim resultStringNextItem1 As String
    Dim resultStringNextItem2 As String
    Dim resultStringNextItem3 As String
    Dim resultStringNextItem4 As String
    Dim resultStringNextItem5 As String
    
    ' Read the XML file.
    Set xml_doc = New DOMDocument
    xml_doc.Load xmlFile
    Set root_node = xml_doc.documentElement

    For Each record_node In root_node.childNodes
        txt = GetAttributeAndNameValues(record_node)
        values = Split(txt, "|")
        
        resultStringTime = resultStringTime & Format(values(5), "HH:mm")
        resultStringOnAirItem = resultStringOnAirItem & " " & values(3) & " - " & values(4) '& " mûsor: " & values(9) & " mûsorvezetõ: " & values(7)
        
        resultStringNextItem1 = resultStringNextItem1 & " " & values(12)
        resultStringNextItem2 = resultStringNextItem2 & " " & values(13)
        resultStringNextItem3 = resultStringNextItem3 & " " & values(14)
        resultStringNextItem4 = resultStringNextItem4 & " " & values(15)
        resultStringNextItem5 = resultStringNextItem5 & " " & values(16)
    Next record_node
    
    onAirTime(0) = resultStringTime
    onAirItem(0) = resultStringOnAirItem
    
    
    values = Split(resultStringNextItem1, "~")
    onAirTime(1) = Format(values(0), "HH:mm")
    onAirItem(1) = " " & values(2)
    
    values = Split(resultStringNextItem2, "~")
    onAirTime(2) = Format(values(0), "HH:mm")
    onAirItem(2) = " " & values(2)
    
    values = Split(resultStringNextItem3, "~")
    onAirTime(3) = Format(values(0), "HH:mm")
    onAirItem(3) = " " & values(2)
    
    values = Split(resultStringNextItem4, "~")
    onAirTime(4) = Format(values(0), "HH:mm")
    onAirItem(4) = " " & values(2)
    
    values = Split(resultStringNextItem5, "~")
    onAirTime(5) = Format(values(0), "HH:mm")
    onAirItem(5) = " " & values(2)
     
Exit Sub
ErrorHandler:
    onAirTime(0) = "xx"
    onAirItem(0) = "Hibás mûsor XML kód: " & Err.Number
    Call ErrorLogWrite("ERR", "Hibás mûsor XML kód: " & Err.Number)
End Sub

