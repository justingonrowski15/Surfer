Imports System.Threading
Imports System.Security.Cryptography.X509Certificates
Imports System.Net.Security
Imports ICSharpCode.SharpZipLib.Zip
Imports System.IO

Module modComFunctionsGabor

    Public Function CleanPathString(ByVal Path As String) As String
        Try
            Dim DRIVE As String = ""
            If Path <> "" Then
                DRIVE = Path.Replace("\\", "\")

                If DRIVE.StartsWith("\") Then
                    DRIVE = "\" + DRIVE
                End If

                If Not DRIVE.EndsWith("\") Then
                    DRIVE = DRIVE + "\"
                End If

                Return DRIVE
            Else
                Return Path
            End If
        Catch ex As Exception
            clsComLog.ErrorLogWrite("CleanPathString(" + Path.ToString() + ")", ex.ToString)
        End Try
    End Function

    Public Sub CleanEmailString()
        Try
            If setEmailUser.EndsWith(",") Then
                setEmailUser = setEmailUser.Replace(" ", "").TrimEnd(","c)
            End If

            If setEmailUser.EndsWith(",") Then
                setEmailNMHH = setEmailNMHH.Replace(" ", "").TrimEnd(","c)
            End If
        Catch ex As Exception
            clsComLog.ErrorLogWrite("CleanEmailString", ex.ToString)
        End Try
    End Sub


    Public Function RealEscape_MSSQL(usString As String) As [String]
        Try
            If usString Is Nothing Then
                Return Nothing
            End If
            Return usString.Replace("'", "''")
        Catch ex As Exception
            clsComLog.ErrorLogWrite("RealEscape_MSSQL(" + usString.ToString() + ")", ex.ToString)
            'clsComLog.ErrorLogWrite("CleanEmailString", ex.ToString)
        End Try
    End Function

    'REAL ESCAPE STRING:

    Public Function ConvertToTimestamp(value As DateTime) As Double
        Try
            Dim span As TimeSpan = (value - New DateTime(1970, 1, 1, 0, 0, 0, _
            0).ToLocalTime())
            Return CDbl(span.TotalSeconds)
        Catch ex As Exception
            clsComLog.ErrorLogWrite("ConvertToTimestamp()", ex.ToString)
            'clsComLog.ErrorLogWrite("RealEscape_MSSQL(" + usString.ToString() + ")", ex.ToString)
        End Try
    End Function

    'UNIX IDŐ:
    Public Function UnixTimeStampToDateTime(unixTimeStamp As Double) As String
        Try
            Dim dtDateTime As System.DateTime = New DateTime(1970, 1, 1, 0, 0, 0, _
            0, DateTimeKind.Local)
            dtDateTime = dtDateTime.AddSeconds(unixTimeStamp).AddHours(2).ToLocalTime()
            Dim format As String = "yyyy.MM.dd. HH:mm:ss"

            Return dtDateTime.ToString(format)
        Catch ex As Exception
            clsComLog.ErrorLogWrite("UnixTimeStampToDateTime()", ex.ToString)

        End Try
    End Function

    Public Function CharacterReplace(SZOVEG As String) As String
        Try
            Dim CSERELENDOK As String() = New String() {"Á", "É", "Í", "Ó", "Ö", "Ő", _
                "Ú", "Ü", "Ű", "á", "é", "í", _
                "ó", "ö", "ő", "ü", "ú", "ű"}
            Dim ERRE As String() = New String() {"A", "E", "I", "O", "O", "O", _
                "U", "U", "U", "a", "e", "i", _
                "o", "o", "o", "u", "u", "u"}
            For szamol As Integer = 0 To CSERELENDOK.Length - 1
                SZOVEG = SZOVEG.Replace(CSERELENDOK(szamol), ERRE(szamol))
            Next

            Return SZOVEG
        Catch ex As Exception
            clsComLog.ErrorLogWrite("CharacterReplace(" + SZOVEG.ToString() + ")", ex.ToString)
        End Try
    End Function

    Public Sub UnzipFile(ByVal args As String())
        Try
            'Debug.Print(args(0) + " > " + args(1))
            'Debug.Print(args(0) + " > " + args(2))


            UnZipFiles(args(0))
        Catch ex1 As Exception
            MessageBox.Show("A frissítés nem sikerült, mert frissítőcsomag nem elérhető, vagy nem alkalmazható. (1)")
            clsComLog.ErrorLogWrite("UnZipFile()", ex1.ToString)
        End Try
    End Sub

    Public Function UnZipFiles(InputPathOfZipFile As String) As Boolean
        Dim ret As Boolean = True
        Try
            If File.Exists(InputPathOfZipFile) Then
                Dim baseDirectory As String = Path.GetDirectoryName(InputPathOfZipFile)

                Using ZipStream As New ZipInputStream(File.OpenRead(InputPathOfZipFile))
                    Dim theEntry As ZipEntry
                    While (InlineAssignHelper(theEntry, ZipStream.GetNextEntry())) IsNot Nothing
                        If theEntry.IsFile Then
                            If theEntry.Name <> "" Then

                                Dim strNewFile As String = ("" & baseDirectory & "\") + theEntry.Name
                                If File.Exists(strNewFile) Then
                                    File.Delete(strNewFile)
                                End If

                                Using streamWriter As FileStream = File.Create(strNewFile)
                                    Dim size As Integer = 2048
                                    Dim data As Byte() = New Byte(2047) {}
                                    While True
                                        size = ZipStream.Read(data, 0, data.Length)
                                        If size > 0 Then
                                            streamWriter.Write(data, 0, size)
                                        Else
                                            Exit While
                                        End If
                                    End While
                                    streamWriter.Close()
                                End Using

                                Try
                                    'If (Path.GetFileName(strNewFile) <> "update.zip") Then
                                    Debug.Print(strNewFile + ">" + varApplicationDirectory + "42app\" + Path.GetFileName(strNewFile))
                                    File.Delete(varApplicationDirectory + "42app\" + Path.GetFileName(strNewFile))
                                    File.Copy(strNewFile, varApplicationDirectory + "42app\" + Path.GetFileName(strNewFile))
                                    'End If
                                Catch ex As Exception
                                    clsComLog.ErrorLogWrite("UnZipFiles()", ex.ToString)
                                End Try
                            End If
                        ElseIf theEntry.IsDirectory Then

                            Dim strNewDirectory As String = ("" & baseDirectory & "\") + theEntry.Name
                            If Not Directory.Exists(strNewDirectory) Then
                                Directory.CreateDirectory(strNewDirectory)
                            End If
                        End If
                    End While
                    ZipStream.Close()
                End Using
            End If
        Catch ex As Exception
            ret = False
            MessageBox.Show("A frissítés nem sikerült, mert frissítőcsomag nem elérhető, vagy nem alkalmazható. (2)")
            clsComLog.ErrorLogWrite("UnZipFile()", ex.ToString)
        End Try
        Return ret
    End Function

    Private Function InlineAssignHelper(Of T)(ByRef target As T, value As T) As T
        target = value
        Return value
    End Function
End Module
