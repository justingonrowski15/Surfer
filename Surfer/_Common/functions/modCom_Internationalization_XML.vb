Imports System.IO
Imports System.Xml

Module modCom_Internationalization_XML

    Private Function ConvertThisXmlText(ByRef inputString As String) As String

        Dim str As String = inputString

        Try
            str = Replace$(str, "\n", vbNewLine)
            str = Replace$(str, "&apos,", "'")
            str = Replace$(str, "&amp", "&")
            str = Replace$(str, "&lt;", "<")
            str = Replace$(str, "&gt;", ">")
        Catch ex As Exception
            'Call clsComLog.ErrorLogWrite("ERR", "convertThisXmlText: " & ex.tostring)
            clsComLog.CW("modCom_Internationalization_XML", "Err: convertThisXmlText:  " & ex.ToString, False, True, False)
            str = String.Empty
        End Try

        Return str
    End Function


    Public Function openXML(ByVal p_selLanguageID As String) As Boolean

        Dim l_fname As String = "openXML(): "
        Dim l_returnValue As Boolean = True

        Dim sourceXML As String = String.Empty
        Dim xmlDoc As XmlDocument = Nothing
        Dim nsmgr As XmlNamespaceManager = Nothing
        Dim nodeList As XmlNodeList = Nothing
        Dim root As XmlElement = Nothing

        Dim l_thisID As String = String.Empty
        Dim l_thisText As String = String.Empty

        Try
            xmlDoc = New XmlDocument()

            sourceXML = defCommonPath & "\resources\languages\lang_" & p_selLanguageID & ".xml"
            clsComLog.ApplicationLogWrite(clsComLog.LogLevel.InfoLevel,
                                          l_fname,
                                          "Language: " & p_selLanguageID & ", file to be processed: " & sourceXML)

            If File.Exists(sourceXML) = True Then

                xmlDoc.Load(sourceXML)

                nsmgr = New XmlNamespaceManager(xmlDoc.NameTable)
                nsmgr.AddNamespace(String.Empty, "xxx")

                root = xmlDoc.DocumentElement
                nodeList = root.SelectNodes("//label", nsmgr)

                For Each Node As XmlNode In nodeList
                    For Each Node2 As XmlNode In Node.ChildNodes
                        If Node2.Name = "id" Then
                            l_thisID = Node2.InnerText
                        End If
                        If Node2.Name = "text" Then
                            l_thisText = Node2.InnerText
                        End If
                    Next

                    If String.IsNullOrEmpty(l_thisID) = False Then
                        If String.IsNullOrEmpty(l_thisText) = True Then
                            clsComLog.ApplicationLogWrite(clsComLog.LogLevel.WarningLevel, l_fname, "This ID is without text: " & l_thisID)
                            Continue For
                        End If
                    Else
                        If String.IsNullOrEmpty(l_thisText) = False Then
                            clsComLog.ApplicationLogWrite(clsComLog.LogLevel.WarningLevel, l_fname, "This text is without ID: " & l_thisText)
                            Continue For
                        Else
                            clsComLog.ApplicationLogWrite(clsComLog.LogLevel.WarningLevel, l_fname, "There is no text or ID defined!")
                            Continue For
                        End If
                    End If

                    Application.Current.Resources(l_thisID) = ConvertThisXmlText(l_thisText)
                Next
            Else
                clsComLog.ErrorLogWrite(l_fname, "SourceXML Not exist: " & sourceXML)
                l_returnValue = False
            End If
        Catch ex As Xml.XmlException
            ' Call clsComLog.ErrorLogWrite("ERR", "XmlException " & ex.ToString)
            clsComLog.ErrorLogWrite(l_fname, ex.ToString())
            l_returnValue = False
        Catch ex As Exception
            'Call clsComLog.ErrorLogWrite("ERR", "openXML: " & ex.ToString)
            clsComLog.ErrorLogWrite(l_fname, ex)
            l_returnValue = False
        End Try

        Return l_returnValue
    End Function
    Public Function GetThisLangText(ByVal languageString As String, ByVal variables As String) As String

        Dim returnStr As String = String.Empty
        Dim varsArray() As String = Nothing
        Dim str As String = String.Empty
        Dim i As Integer = 0

        Try

            varsArray = Split(variables, "|")
            str = languageString
            str = Replace$(str, "%(Var", "%(var")

            For i = 0 To UBound(varsArray)
                str = Replace$(str, "%(var" & i + 1 & ")", varsArray(i))
            Next i

            returnStr = Replace$(str, "\n", vbNewLine)
        Catch ex As Exception
            clsComLog.ErrorLogWrite("ERR", "GetThisLangText: " & ex.ToString)
            returnStr = String.Empty
        End Try

        Return returnStr
    End Function
End Module
