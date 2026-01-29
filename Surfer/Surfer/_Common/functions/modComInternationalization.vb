Module modComInternationalization
    ' interactions
    Public sysCaptions_common_expression(250) As String

    Public Sub setLanguage(ByVal index As Integer)
        Try

            Select Case index
                Case 0
                    setLanguageReporter_Hungarian()

                Case Else
                    setLanguageReporter_English()

            End Select
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setLanguage: " & ex.ToString)
        End Try

    End Sub
End Module
