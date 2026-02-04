Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Text
Imports System.Runtime.InteropServices

' TODO: remove this class and use the IniFunctions class from the 42Common package
Public Class clsComIni

	Private Declare Function GetPrivateProfileString Lib "kernel32" Alias "GetPrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As String, ByVal lpDefault As String, ByVal lpReturnedString As StringBuilder, ByVal nSize As Integer, ByVal lpFileName As String) As Integer

	Private Declare Function WritePrivateProfileString Lib "kernel32" Alias "WritePrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As String, ByVal lpString As String, ByVal lpFileName As String) As Integer

	'	Private Declare Function GetPrivateProfileString Lib "kernel32" Alias "GetPrivateProfileStringW" (ByVal lpApplicationName As String, ByVal lpKeyName As String, ByVal lpDefault As String, ByVal lpReturnedString As System.Text.StringBuilder, ByVal nSize As Integer, ByVal lpFileName As String) As Integer
	'Public Sub New(ByVal INIPath As String)
	'    path = INIPath
	'End Sub

	'Public Shared Sub sWriteIni(ByVal Section As String, ByVal Key As String, ByVal Value As String)
	'    WritePrivateProfileString(Section, Key, Value, Me.path)
	'End Sub

	Public Shared Sub sWriteINIPath(ByVal Section As String, ByVal Key As String, ByVal Value As String, ByVal selPath As String)
        WritePrivateProfileString(Section, Key, Value, selPath)
    End Sub

    Public Shared Sub sDeleteINIPath_Key(ByVal Section As String, ByVal Key As String, ByVal selPath As String)
        WritePrivateProfileString(Section, Key, Nothing, selPath)
    End Sub

    Public Shared Sub sDeleteINIPath_Section(ByVal Section As String, ByVal selPath As String)
        WritePrivateProfileString(Section, Nothing, Nothing, selPath)
    End Sub

    Public Shared Function sReadIniPath(ByVal Section As String, ByVal Key As String, ByVal selPath As String, Optional ByVal toCreateIfNotExists As Boolean = False, Optional ByVal defaultValue As String = "", Optional ByVal boolTrimReturn As Boolean = True) As String
        Try
			Dim temp As StringBuilder = New StringBuilder(255)
			Dim strReturn As String
			Dim i As Integer = GetPrivateProfileString(Section, Key, "", temp, 255, selPath)

			'Debug.Print(Section & ": " & Key & " - " & temp.Length.ToString())
			'Dim encodedBytes As Byte() = Encoding.Convert(Encoding.Unicode, Encoding.UTF8, utf8.GetBytes(temp.ToString()))
			'strReturn = utf8.GetString(encodedBytes)
			strReturn = temp.ToString()
			strReturn = If(boolTrimReturn, Trim(strReturn), strReturn)

			If toCreateIfNotExists = True And Len(strReturn) = 0 Then
                sWriteINIPath(Section, Key, defaultValue, selPath)
                strReturn = defaultValue
            End If

            Return strReturn
        Catch ex As System.Exception
            clsComLog.ErrorLogWrite("sReadIniPath", ex.ToString())
            Return defaultValue
        End Try
    End Function

    'Public Function sReadIni(ByVal Section As String, ByVal Key As String) As String
    '    Dim temp As StringBuilder = New StringBuilder(255)
    '    Dim i As Integer = GetPrivateProfileString(Section, Key, "", temp, 255)
    '    Return temp.ToString()
    'End Function
End Class

