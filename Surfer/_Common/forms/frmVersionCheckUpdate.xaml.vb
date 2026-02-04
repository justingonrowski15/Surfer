Imports System.Net
Imports System.ComponentModel
Imports System.IO
Imports System.IO.Compression
Imports System.Threading
Imports System
Imports ICSharpCode.SharpZipLib.Zip
Imports System.Security.Principal

Public Class frmVersionCheckUpdate
    Public varApplicationName As String = "New Media"
    Public varApplicationID As Integer = 30
    Public varCommonDirectory As String = ""
    Public varApplicationDirectory As String = defApplicationPath
    Public varWindowCanMove As Boolean = True
    Public bgwDownload As BackgroundWorker
    Public varCopyFiles As String = ""
    Public varUpdaterFileName As String = ""
    Public varIsCriticalUpdate As Boolean = False
    Public varNotShowQuestions As Boolean = False
    Public varCommandLineArgs As String()

    Public Sub New()
        Try
            Dim var42PlayerINILocation As String = Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData) & "\42NET\localsettings\42Player.ini"
            varCommonDirectory = clsComIni.sReadIniPath("App", "CommonPath", var42PlayerINILocation)
            varApplicationDirectory = clsComIni.sReadIniPath("App", "Path", var42PlayerINILocation)
            defLogPath = clsComIni.sReadIniPath("App", "CommonPath", var42PlayerINILocation) & "\log\"

            InitializeComponent()

            If varCommonDirectory <> "" And varApplicationDirectory <> "" Then
                defApplicationName = varApplicationName
                Dim varIdentity = WindowsIdentity.GetCurrent()
                Dim varPrincipal = New WindowsPrincipal(varIdentity)
                Dim varIsAdministrator As Boolean = varPrincipal.IsInRole(WindowsBuiltInRole.Administrator)

                If Not varIsAdministrator Then
                    Dim rsltMB As MessageBoxResult = MessageBox.Show("Az alkalmazást adminisztrátori jogosultságokkal kell futtatnod." & vbNewLine & vbNewLine & "Az adminisztrátori futtatáshoz kattints az alkalmazáson jobb klikkel és válaszd a Tulajdonságok lehetőséget, majd a Kompatibilitás fülön engedélyezd A program futtatása rendszergazdaként opciót." & vbNewLine & vbNewLine & "Ne feledd, hogy ezt a műveletet az automatikus indításnál, az indítópultban található ikonon is el kell végezned, ha az alkalmazás a számítógép indításával egyidőben indul." & vbNewLine & vbNewLine & "Folytatod adminisztrátori jogosultságok nélkül?", "Figyelem!", MessageBoxButton.YesNo, MessageBoxImage.Error)
                    If rsltMB = MessageBoxResult.Yes Then
                    Else
                        Application.Current.Shutdown()
                    End If
                End If

                If Not Directory.Exists(varCommonDirectory & "\42app\") Then
                    Directory.CreateDirectory(varCommonDirectory & "\42app\")
                End If

                varCommandLineArgs = System.Environment.GetCommandLineArgs()
                varUpdaterFileName = System.IO.Path.GetFileNameWithoutExtension(System.Diagnostics.Process.GetCurrentProcess().MainModule.FileName) & "_updater.exe"
            Else
                MessageBox.Show("A közös mappa vagy alkalmazás mappa nem található!" & vbNewLine & "Fordulj rendszergazdához!")
                My.Application.Shutdown()
                Exit Sub
            End If
        Catch ex As Exception
            clsComLog.ErrorLogWrite("frmVersionCheckUpdate().New", ex.ToString())
        End Try
    End Sub

    Private Sub Window_Loaded_1(sender As Object, e As RoutedEventArgs)
        Try
            If CheckForInternetConnection() Then
                InitializeUpdate()
            Else
                StartApplication(False)
            End If
        Catch ex As Exception
            clsComLog.ErrorLogWrite("frmVersionCheckUpdate().Window_Loaded_1", ex.ToString())
        End Try
    End Sub

    Public Sub CopyUpdate(ByVal varFiles As String())
        Try
            For Each varFile As String In varFiles
                Try
                    If varFile.Length > 0 Then
                        If File.Exists(varApplicationDirectory & "\42app\" & varFile) Then
                            File.Delete(varApplicationDirectory & "\42app\" & varFile)
                        End If
                        File.Copy(varCommonDirectory + "\42app\" & varFile, varApplicationDirectory & "\42app\" & varFile)
                    End If
                Catch ex As Exception
                    clsComLog.ErrorLogWrite("frmVersionCheckUpdate().CopyUpdate", "Maybe it's in use? " & vbNewLine & ex.ToString())
                    If varNotShowQuestions = False Then
                        Dim rsltMB As MessageBoxResult = MessageBox.Show("Figyelem! A következő fájl foglalt, így nem sikerült másolni: " & vbNewLine & varApplicationDirectory & "\" & varFile & vbNewLine & "A frissítéshez elképzelhető, hogy az összes futó 42NET alkalmazást be kell zárni. Ha a probléma futtatható állománnyal merült fel, akkor a frissítés nem lesz sikeres!" & vbNewLine & "Megpróbálod ismét?", "Figyelem!", MessageBoxButton.YesNo, MessageBoxImage.Information)
                        If rsltMB = MessageBoxResult.Yes Then
                            CopyUpdate(varFiles)
                            Exit Sub
                        Else
                            If varFile.Contains("exe") Then
                                If varNotShowQuestions = False Then
                                    MessageBox.Show("Figyelem! A következő fájl foglalt, így nem sikerült másolni: " & varApplicationDirectory & "\" & varFile & vbNewLine & "A frissítéshez ezen futtatható állomány elengedhetetlen a megfelelő futáshoz. A frissítés sikertelen.", "Figyelem!", MessageBoxButton.OK, MessageBoxImage.Error)
                                End If
                            End If
                        End If
                    End If
                End Try
            Next

            SaveChangeLOG()

            StartApplication(True)
        Catch ex As Exception
            clsComLog.ErrorLogWrite("frmVersionCheckUpdate().CopyUpdate", ex.ToString())
        End Try
    End Sub

    Public Sub SaveChangeLOG()
        Try
            Dim varAppChangeLogPath As String = varCommonDirectory & "\..\" & "data-changelog\" & thisComputerName_Normal_LowCase() & "\"

            If Not Directory.Exists(varAppChangeLogPath) Then
                Directory.CreateDirectory(varAppChangeLogPath)
            End If

            Dim varChangeLOGContent As String = ("#" + lblVersion.Content.ToString() + vbNewLine + lblInfo.Content.ToString() + vbNewLine + vbNewLine + "Információk:" + vbNewLine + atDescription.Text + vbNewLine + vbNewLine).ToString()

            Dim swChangeLOG As New StreamWriter(varAppChangeLogPath & "\" & varApplicationName & ".txt", True)
            swChangeLOG.WriteLine(varChangeLOGContent)
            swChangeLOG.Close()
            swChangeLOG.Dispose()
        Catch ex As Exception
            clsComLog.ErrorLogWrite("frmVersionCheckUpdate().SaveChangeLOG", ex.ToString())
        End Try
    End Sub

    Public Sub StartApplication(ByVal varAfterUpdate As Boolean)
        Try
            If varAfterUpdate Then
                'MessageBox.Show(varApplicationDirectory & "\42app\" & System.IO.Path.GetFileName(System.Diagnostics.Process.GetCurrentProcess().MainModule.FileName.Replace("_updater", "")))
                Process.Start(varApplicationDirectory & "\42app\" & System.IO.Path.GetFileName(System.Diagnostics.Process.GetCurrentProcess().MainModule.FileName.Replace("_updater", "")))
                My.Application.Shutdown()
            Else
                Me.Hide()
                Dim frmLoginStarter As New frmLogin
                Me.Close()
            End If
        Catch ex As Exception
            clsComLog.ErrorLogWrite("frmVersionCheckUpdate().StartApplication", ex.ToString())
        End Try
    End Sub

    Public Sub InitializeUpdate()
        Try
            Dim varCount As Integer = 0
            lblDescription.MaxWidth = svContent.ActualWidth - 20

            Try
                Dim varCheckForUpdateQuery As String = "http://www.42netmedia.com/admin/action.42checkforupdate.php?AppID=" + varApplicationID.ToString() + "&AppVersion=" + My.Application.Info.Version.ToString()

                Debug.Print(varCheckForUpdateQuery)

                Dim objHTTPRequest As HttpWebRequest = DirectCast(WebRequest.Create(varCheckForUpdateQuery), HttpWebRequest)
                objHTTPRequest.Method = "GET"

                Dim varResponseString As String = ""
                Dim varIsConnectionSuccess As Boolean = False

                Try
                    Dim objWebResponse As WebResponse = objHTTPRequest.GetResponse()
                    Dim streamData As Stream = objWebResponse.GetResponseStream()
                    Dim rdStream As StreamReader = New StreamReader(streamData)
                    varResponseString = rdStream.ReadToEnd()

                    rdStream.Close()
                    streamData.Close()
                    objWebResponse.Close()

                    varIsConnectionSuccess = True
                Catch ex As Exception
                    clsComLog.ErrorLogWrite("Cannot connect to Update server: ", ex.ToString())
                End Try

                objHTTPRequest = Nothing

                If varResponseString.StartsWith("CHECKRESULTS") Then
                    Debug.Print("UPDATE FOUND")
                    Dim varResponseDatas() As String = varResponseString.Split("|")

                    If IsNumeric(varResponseDatas(1).ToString()) Then
                        If varResponseDatas(1).ToString() = 1 Then
                            lblVersion.Foreground = New SolidColorBrush(Colors.Red)
                            varIsCriticalUpdate = True
                            lblInfo.Content = "Új kritikus frissítések váltak elérhetővé:"
                        End If
                    End If

                    lblVersion.Content = varResponseDatas(2).ToString()
                    atDescription.Text = ""

                    For varCounter As Integer = 3 To varResponseDatas.Length - 1
                        Debug.Print(varResponseDatas(varCounter).ToString())
                        atDescription.Text += varResponseDatas(varCounter).ToString()
                    Next
                Else
                    Debug.Print("NO NEED TO UPDATE")
                    StartApplication(False)
                End If

                If varCommandLineArgs.Length > 1 Then
                    DoEvents()
                    Grid.SetRowSpan(brdContent, 1)
                    lblState.Content = "Másolás..."
                    lblState.Visibility = Windows.Visibility.Visible
                    pgbState.Visibility = Windows.Visibility.Visible
                    btnSkip.IsEnabled = False
                    btnUpdate.IsEnabled = False
                    pgbState.IsIndeterminate = True
                    DoEvents()
                    If varCommandLineArgs(1).Length > 0 Then
                        CopyUpdate(varCommandLineArgs(1).Split(";"))
                    End If
                Else
                    If File.Exists(varCommonDirectory + "\42app\" & varUpdaterFileName) Then
                        File.Delete(varCommonDirectory + "\42app\" & varUpdaterFileName)
                    End If
                End If

            Catch ex As Exception
                clsComLog.ErrorLogWrite("frmVersionCheckUpdate().Window_Loaded_1.SearchInDatabase", ex.ToString())
            End Try
        Catch ex As Exception
            clsComLog.ErrorLogWrite("frmVersionCheckUpdate().InitializeUpdate", ex.ToString())
        End Try
    End Sub

    'ABLAK MOZGATÁSA:
    Private Sub appTitleBar_MouseDown(sender As Object, e As MouseButtonEventArgs)
        MoveWindow(varWindowCanMove, Me, e)
    End Sub

    'ABLAK BEZÁRÁSA:
    Private Sub appTitleBar_CloseButton_MouseDown(sender As Object, e As MouseButtonEventArgs)
        CloseWindow(varWindowCanMove, Me, True)
        Application.Current.Shutdown()
    End Sub

    'ABLAK TELJES MÉRETRE ÁLLÍTÁSA:
    Private Sub appTitleBar_FullSizeButton_MouseDown(sender As Object, e As MouseButtonEventArgs)
        FullSizeWindow(Me)
    End Sub

    'ABLAK KIS MÉRETRE ÁLLÍTÁSA:
    Private Sub appTitleBar_MinimizeButton_MouseDown(sender As Object, e As MouseButtonEventArgs)
        MinimizeWindow(Me)
    End Sub

    Private Sub Button_Click_1(sender As Object, e As RoutedEventArgs)
        If varIsCriticalUpdate Then
            MessageBox.Show("Az alkalmazás kritikus frissítéssel rendelkezik." & vbNewLine & "A frissítés nem hagyható ki." & vbNewLine & "Kérlek, válaszd a Frissítem lehetőséget!", "Figyelem!", MessageBoxButton.OK, MessageBoxImage.Error)
        Else
            MessageBox.Show("Az alkalmazás a következő indításkor is felhívja a figyelmed a frissítés fontosságára.", "Figyelem!", MessageBoxButton.OK, MessageBoxImage.Information)
            StartApplication(False)
        End If
    End Sub

    Private Sub Button_Click_2(sender As Object, e As RoutedEventArgs)
        Try
            DownloadUpdate()
        Catch ex As Exception
            clsComLog.ErrorLogWrite("frmVersionCheckUpdate.Button_Click_2", ex.ToString())
        End Try
    End Sub

    Public Sub DownloadUpdate()
        Try
            lblState.Content = "Letöltés..."

            Try
                If Not Directory.Exists(varCommonDirectory + "\42app\") Then
                    Directory.CreateDirectory(varCommonDirectory + "\42app\")
                End If
            Catch ex As Exception
                clsComLog.ErrorLogWrite("frmVersionCheckUpdate.DownloadUpdate().CreateDirectory()", ex.ToString())
            End Try

            Dim wc As New WebClient()
            AddHandler wc.DownloadProgressChanged, AddressOf wc_DownloadProgressChanged
            AddHandler wc.DownloadFileCompleted, AddressOf wc_DownloadCompleted

            Debug.Print("http://www.42netmedia.com/downloads/" + varApplicationID.ToString() + "/" + lblVersion.Content + ".zip to " & varCommonDirectory + "\42app\update_" + varApplicationName.Replace(" ", "") + ".zip")
            wc.DownloadFileAsync(New Uri("http://www.42netmedia.com/downloads/" + varApplicationID.ToString() + "/" + lblVersion.Content + ".zip"), varCommonDirectory + "\42app\update_" + varApplicationName.Replace(" ", "") + ".zip")

        Catch ex As Exception
            If varNotShowQuestions = False Then
                MessageBox.Show("Hiba történt a frissítések letöltése során.")
            End If

            clsComLog.ErrorLogWrite("frmVersionCheckUpdate.DownloadUpdate()", ex.ToString())
        End Try
    End Sub

    Public Sub wc_DownloadProgressChanged(ByVal sender As Object, ByVal e As DownloadProgressChangedEventArgs)
        Try
            Grid.SetRowSpan(brdContent, 1)
            lblState.Visibility = Windows.Visibility.Visible
            pgbState.Visibility = Windows.Visibility.Visible
            btnSkip.IsEnabled = False
            btnUpdate.IsEnabled = False
            pgbState.Value = e.ProgressPercentage
        Catch ex As Exception
            clsComLog.ErrorLogWrite("frmVersionCheckUpdate.wc_DownloadProgressChanged()", ex.ToString())
        End Try
    End Sub

    Public Sub wc_DownloadCompleted(ByVal sender As Object, ByVal e As AsyncCompletedEventArgs)
        Try
            pgbState.IsIndeterminate = True
            lblState.Content = "Másolás..."
            DoEvents()
            InstallUpdate()
            Grid.SetRowSpan(brdContent, 2)
            lblState.Visibility = Windows.Visibility.Hidden
            pgbState.Visibility = Windows.Visibility.Hidden
            btnSkip.IsEnabled = True
            btnUpdate.IsEnabled = True
            DoEvents()
        Catch ex As Exception
            clsComLog.ErrorLogWrite("frmVersionCheckUpdate.wc_DownloadCompleted()", ex.ToString())
        End Try
    End Sub

    Public Sub InstallUpdate()
        Try
            Dim args(3) As String
            args(0) = varCommonDirectory + "\42app\update_" + varApplicationName.Replace(" ", "") + ".zip"
            args(1) = varCommonDirectory + "\42app\"
            args(2) = varApplicationDirectory + "\42app\"
            UnzipFile(args)

            If File.Exists(varCommonDirectory + "\42app\update_" + varApplicationName.Replace(" ", "") + ".zip") Then
                File.Delete(varCommonDirectory + "\42app\update_" + varApplicationName.Replace(" ", "") + ".zip")
            End If

            lblState.Content = "Újraindítás..."
            pgbState.IsIndeterminate = False
            pgbState.Value = 100
            Thread.Sleep(1000)

            'varRestartInProgress = True

            If File.Exists(varApplicationName.Replace(" ", "") + "_updater.exe") Then
                File.Delete(varApplicationName.Replace(" ", "") + "_updater.exe")
            End If

            Debug.Print(System.Diagnostics.Process.GetCurrentProcess().MainModule.FileName)

            If File.Exists(varCommonDirectory + "\42app\" & varUpdaterFileName) Then
                File.Delete(varCommonDirectory + "\42app\" & varUpdaterFileName)
            End If

            File.Copy(System.Diagnostics.Process.GetCurrentProcess().MainModule.FileName, varCommonDirectory + "42app\" & varUpdaterFileName)

            Try
                Process.Start(varCommonDirectory + "42app\" & varUpdaterFileName, String.Join(" ", varCopyFiles))
                Debug.Print(varCommonDirectory + "42app\" & varUpdaterFileName + String.Join(" ", varCopyFiles))
                Me.Close()
            Catch ex As Exception
                clsComLog.ErrorLogWrite("frmVersionCheckUpdate.StartUpdater()", ex.ToString())
                If varNotShowQuestions = False Then
                    MessageBox.Show("Probléma merült fel a frissítés során." & vbNewLine & "Kérlek, próbáld meg egy későbbi időpontban vagy ellenőrizd a hibanaplót további információkért.")
                End If
                Grid.SetRowSpan(brdContent, 2)
                lblState.Visibility = Windows.Visibility.Hidden
                pgbState.Visibility = Windows.Visibility.Hidden
                btnSkip.IsEnabled = True
                btnUpdate.IsEnabled = True
            End Try
        Catch ex As Exception
            clsComLog.ErrorLogWrite("frmVersionCheckUpdate.InstallUpdate()", ex.ToString())
        End Try
    End Sub

    Public Sub UnzipFile(ByVal args As String())
        Try
            UnZipFiles(args(0))
        Catch ex1 As Exception
            If varNotShowQuestions Then
                MessageBox.Show("A frissítés nem sikerült, mert frissítőcsomag nem elérhető, vagy nem alkalmazható. (1)")
            End If
            clsComLog.ErrorLogWrite("UnZipFile()", ex1.ToString())
        End Try
    End Sub

    Public Function UnZipFiles(InputPathOfZipFile As String) As Boolean
        Dim ret As Boolean = True
        Try
            varCopyFiles = ""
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
                                    Debug.Print(strNewFile + ">" + varApplicationDirectory + "42app\" + Path.GetFileName(strNewFile))
                                    varCopyFiles += Path.GetFileName(strNewFile) & ";"
                                Catch ex As Exception
                                    clsComLog.ErrorLogWrite("UnZipFiles()", ex.ToString())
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
            If varNotShowQuestions = False Then
                MessageBox.Show("A frissítés nem sikerült, mert frissítőcsomag nem elérhető, vagy nem alkalmazható. (2)")
            End If
            clsComLog.ErrorLogWrite("UnZipFile()", ex.ToString())
        End Try
        Return ret
    End Function

    Private Function InlineAssignHelper(Of T)(ByRef target As T, value As T) As T
        target = value
        Return value
    End Function

    Public Shared Function CheckForInternetConnection() As Boolean
        Try
            If NetworkInformation.NetworkInterface.GetIsNetworkAvailable Then
                Using wcCheck = New WebClient()
                    Using strCheck = wcCheck.OpenRead("http://www.42netmedia.com/")
                        strCheck.Dispose()
                        Return True
                    End Using
                    wcCheck.Dispose()
                End Using
            Else
                Return False
            End If
        Catch
            Return False
        End Try
    End Function

    Private Sub CloseWindow(ByVal blnSomething As Boolean, ByVal callerWindow As Window, ByVal eValue As Object)
        Debug.Print("megkérdezni: CloseWindow")
    End Sub

    Private Sub FullSizeWindow(ByVal callerWindow As Window)
        Debug.Print("megkérdezni: FullSizeWindow")
    End Sub

    Private Sub MinimizeWindow(ByVal callerWindow As Window)
        Debug.Print("megkérdezni: MinimizeWindow")
    End Sub

    Private Sub MoveWindow(ByVal blnSomething As Boolean, ByVal callerWindow As Window, ByVal eValue As Object)
        Debug.Print("megkérdezni: MoveWindow")
    End Sub

End Class
