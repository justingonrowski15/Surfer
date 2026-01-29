Attribute VB_Name = "modComParseXML"
Option Explicit

' Return a string giving the element names and attributes
' for this node's subtree separated by | characters.
Public Function GetAttributesAndNames(ByVal xml_node As IXMLDOMElement) As String
On Error Resume Next
    
    Dim result As String
    Dim i As Integer
    Dim child As IXMLDOMNode

    ' Get this element's attributes.
    result = ""
    For i = 0 To xml_node.Attributes.length - 1
        result = result & "|" & _
            xml_node.nodeName & " " & _
            xml_node.Attributes(i).nodeName
    Next i

    ' If the element has a single text child,
    ' add the element's name.
    If (xml_node.childNodes.length = 1) And _
       (xml_node.firstChild.nodeType = NODE_TEXT) _
    Then
        ' It's a text node. Use its name.
        result = result & "|" & xml_node.nodeName
    Else
        ' Get the sub-tree's names and attributes.
        For Each child In xml_node.childNodes
            If TypeOf child Is IXMLDOMElement Then
                result = result & "|" & GetAttributesAndNames(child)
            End If
        Next child
    End If

    If Len(result) > 0 Then result = Mid$(result, 2)
    GetAttributesAndNames = result
End Function

' Return a string giving the values of element names and attributes
' for this node's subtree separated by | characters.
Public Function GetAttributeAndNameValues(ByVal xml_node As IXMLDOMElement) As String
On Error Resume Next
    
    Dim result As String
    Dim i As Integer
    Dim child As IXMLDOMNode

    ' Get this element's attribute values.
    result = ""
    For i = 0 To xml_node.Attributes.length - 1
        result = result & "|" & _
            xml_node.Attributes(i).Text
    Next i

    ' If the element has a single text child,
    ' add the text.
    If (xml_node.childNodes.length = 1) And _
       (xml_node.firstChild.nodeType = NODE_TEXT) _
    Then
        ' It's a text node. Use its name.
        result = result & "|" & xml_node.firstChild.Text
    Else
        ' Get the sub-tree's name and attribute values.
        For Each child In xml_node.childNodes
            If TypeOf child Is IXMLDOMElement Then
                result = result & "|" & GetAttributeAndNameValues(child)
            End If
        Next child
    End If

    If Len(result) > 0 Then result = Mid$(result, 2)
    GetAttributeAndNameValues = result
End Function

