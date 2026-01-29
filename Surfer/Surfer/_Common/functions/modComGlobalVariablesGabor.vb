Imports System.Threading
Imports System.IO
Imports System.Collections.ObjectModel
Imports System.Data.SqlClient
Imports _42NET.Common.Database.Helper

Module modComGlobalVariables
    Public ApplicationGUID As New Mutex(True, "{9F3F1CC4-B9A1-45fd-A8CF-72F04E6BDE8F}")
    Public varPlayerINI = Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData) + "\42NET\localsettings\42Player.ini"

    Public strCustomerNumber As String = ""
    Public varDatabaseINI As String = "data\42settingsdatabase.ini"
    Public varError As String = ""
    Public varCommonDirectory As String = ""
    Public varApplicationDirectory As String = ""
    Public varComputerName As String = System.Environment.MachineName
    Public varErrors As String = ""
    Public varJustInTimeSave As Boolean = True
    Public varAccessX64Problem As Boolean = False
    Public varRestartInProgress As Boolean = False

    Public varDefaultRadioID As Integer = 0
    Public varStationName As String = ""
    Public varStationSHTitle As String = ""
    Public varStationSHTitles() As String
    Public varSelectedDates As SelectedDatesCollection
    Public varSelectedDate As Integer = 0
    Public wrtLogFile As StreamWriter

    'OPTIONS
    Public setLogWriteEnabled As Boolean = True
    Public setLogEnabled As Boolean = True
    Public setLogComments As Boolean = True
    Public setCLXAsSpeak As Boolean = True
    Public setLogEditable As Boolean = True
    Public setNMHH2013 As Boolean = False
    Public setServiceMode As String = "0"
    Public setFirstRun As String = "0"
    Public CreateIntervallFromGroupingItems As Boolean = True
    Public CreateIntervallFromShowsXML As Boolean = False
    Public IntervallRowToPixel As Integer = 27

    Public AddJingleTemplateItemsAtJingleSchedulingMenu As Boolean = False
    Public setNeedToUpdateTo As String = "0"
    Public setEmailUser As String = ""
    Public setEmailNMHH As String = ""

    Public setSMTPHost As String = "92.61.114.195"
    Public setSMTPPort As Integer = 587
    Public setSMTPIsEnabledSSL As Boolean = False
    Public setSMTPIsUseDefaultCredentials As Boolean = True
    Public setSMTPSenderEmailAddress As String = "nmhh@soundal.eu"
    Public setSMTPSenderEmailPassword As String = "42netNM44"
    Public setSMTPTimeOut As Integer = 20000
    Public setMediaType As Integer = 2
    Public setLogFilePath As String = ""
    Public setHandlingFilePath As String = ""

    'Windows
    Public wndEditor As frmReportEditor
    Public wndSendEmail As frmReportSendEmail
    Public wndReportRequest As frmReportRequest

    'ReportEditor
    Public varReportFileHeader As String = """Dátum"";""Kezdés"";""Vége"";""Cím"";""Típus"";""Korhatári besorolás"";""Besorolható Mttv. 83§"";""Közszolgálat"";""Előadó"";""Szerző(k)"";""Kiadás éve"";""Származás"";""Saját gyártású"";""Megjegyzés"""
    Public varModifiedAirlogCount As Integer = 0
    Public varModifiedAirlogExists As [Boolean] = False
    Public varReadReady As Boolean = False

    'ReporterLogins
    Public setLoginArtisjusFTPUserName() As String
    Public setLoginArtisjusFTPPassword() As String
    Public setLoginEJIMahaszUserName() As String
    Public setLoginEJIMahaszPassword() As String

    Public lngLastTick As Long
End Module

'REPORT CLASS
Public Class dgReport_ItemCollection
    Implements ComponentModel.INotifyPropertyChanged
    Public Event PropertyChanged As ComponentModel.PropertyChangedEventHandler Implements ComponentModel.INotifyPropertyChanged.PropertyChanged

#Region "Property"
    Public Property ID() As String
        Get
            Return m_ID
        End Get
        Set(value As String)
            m_ID = value
            RaiseEvent PropertyChanged(Me, New ComponentModel.PropertyChangedEventArgs("ID"))
        End Set
    End Property
    Private m_ID As String = ""

    Public Property ExtID() As String
        Get
            Return m_ExtID
        End Get
        Set(value As String)
            m_ExtID = value
            RaiseEvent PropertyChanged(Me, New ComponentModel.PropertyChangedEventArgs("ExtID"))
        End Set
    End Property
    Private m_ExtID As String = ""

    Public Property SoundItemPosition() As String
        Get
            Return m_SoundItemPosition
        End Get
        Set(value As String)
            m_SoundItemPosition = value
            RaiseEvent PropertyChanged(Me, New ComponentModel.PropertyChangedEventArgs("SoundItemPosition"))
        End Set
    End Property
    Private m_SoundItemPosition As String = ""

    Public Property TABLE() As String
        Get
            Return m_TABLE
        End Get
        Set(value As String)
            m_TABLE = value
            RaiseEvent PropertyChanged(Me, New ComponentModel.PropertyChangedEventArgs("TABLE"))
        End Set
    End Property
    Private m_TABLE As String = ""
    Public Property SORSZAM() As String
        Get
            Return m_SORSZAM
        End Get
        Set(value As String)
            m_SORSZAM = value
            RaiseEvent PropertyChanged(Me, New ComponentModel.PropertyChangedEventArgs("SORSZAM"))
        End Set
    End Property
    Private m_SORSZAM As String = ""
    Public Property DATUM() As String
        Get
            Return m_DATUM
        End Get
        Set(value As String)
            m_DATUM = value
            RaiseEvent PropertyChanged(Me, New ComponentModel.PropertyChangedEventArgs("DATUM"))
        End Set
    End Property
    Private m_DATUM As String = ""
    Public Property KEZDES() As String
        Get
            Return m_KEZDES
        End Get
        Set(value As String)
            m_KEZDES = value
            RaiseEvent PropertyChanged(Me, New ComponentModel.PropertyChangedEventArgs("KEZDES"))
        End Set
    End Property
    Private m_KEZDES As String = ""
    Public Property BEFEJEZES() As String
        Get
            Return m_BEFEJEZES
        End Get
        Set(value As String)
            m_BEFEJEZES = value
            RaiseEvent PropertyChanged(Me, New ComponentModel.PropertyChangedEventArgs("BEFEJEZES"))
        End Set
    End Property
    Private m_BEFEJEZES As String = ""
    Public Property CIM() As String
        Get
            Return m_CIM
        End Get
        Set(value As String)
            m_CIM = value
            RaiseEvent PropertyChanged(Me, New ComponentModel.PropertyChangedEventArgs("CIM"))
        End Set
    End Property
    Private m_CIM As String = ""
    Public Property TIPUS() As String
        Get
            Return m_TIPUS
        End Get
        Set(value As String)
            m_TIPUS = value
            RaiseEvent PropertyChanged(Me, New ComponentModel.PropertyChangedEventArgs("TIPUS"))
        End Set
    End Property
    Private m_TIPUS As String = "M"
    Public Property KORHATAR() As String
        Get
            Return m_KORHATAR
        End Get
        Set(value As String)
            m_KORHATAR = value
            RaiseEvent PropertyChanged(Me, New ComponentModel.PropertyChangedEventArgs("KORHATAR"))
        End Set
    End Property
    Private m_KORHATAR As String = ""
    Public Property MTTV83() As String
        Get
            Return m_MTTV83
        End Get
        Set(value As String)
            m_MTTV83 = value
            RaiseEvent PropertyChanged(Me, New ComponentModel.PropertyChangedEventArgs("MTTV83"))
        End Set
    End Property
    Private m_MTTV83 As String = "N"
    Public Property KOZSZOLGALAT() As String
        Get
            Return m_KOZSZOLGALAT
        End Get
        Set(value As String)
            m_KOZSZOLGALAT = value
            RaiseEvent PropertyChanged(Me, New ComponentModel.PropertyChangedEventArgs("KOZSZOLGALAT"))
        End Set
    End Property
    Private m_KOZSZOLGALAT As String = ""
    Public Property ELOADOK() As String
        Get
            Return m_ELOADOK
        End Get
        Set(value As String)
            m_ELOADOK = value
            RaiseEvent PropertyChanged(Me, New ComponentModel.PropertyChangedEventArgs("ELOADOK"))
        End Set
    End Property
    Private m_ELOADOK As String = ""
    Public Property SZERZOK() As String
        Get
            Return m_SZERZOK
        End Get
        Set(value As String)
            m_SZERZOK = value
            RaiseEvent PropertyChanged(Me, New ComponentModel.PropertyChangedEventArgs("SZERZOK"))
        End Set
    End Property
    Private m_SZERZOK As String = ""
    Public Property KIADASIEV() As String
        Get
            Return m_KIADASIEV
        End Get
        Set(value As String)
            m_KIADASIEV = value
            RaiseEvent PropertyChanged(Me, New ComponentModel.PropertyChangedEventArgs("KIADASIEV"))
        End Set
    End Property
    Private m_KIADASIEV As String = ""
    Public Property SZARMAZAS() As String
        Get
            Return m_SZARMAZAS
        End Get
        Set(value As String)
            m_SZARMAZAS = value
            RaiseEvent PropertyChanged(Me, New ComponentModel.PropertyChangedEventArgs("SZARMAZAS"))
        End Set
    End Property
    Private m_SZARMAZAS As String
    Public Property LANGUAGE() As String
        Get
            Return m_LANGUAGE
        End Get
        Set(value As String)
            m_LANGUAGE = value
            RaiseEvent PropertyChanged(Me, New ComponentModel.PropertyChangedEventArgs("LANGUAGE"))
        End Set
    End Property
    Private m_LANGUAGE As String
    Public Property GYARTAS() As String
        Get
            Return m_GYARTAS
        End Get
        Set(value As String)
            m_GYARTAS = value
            RaiseEvent PropertyChanged(Me, New ComponentModel.PropertyChangedEventArgs("GYARTAS"))
        End Set
    End Property
    Private m_GYARTAS As String = "K"
    Public Property MEGJEGYZES() As String
        Get
            Return m_MEGJEGYZES
        End Get
        Set(value As String)
            m_MEGJEGYZES = value
            RaiseEvent PropertyChanged(Me, New ComponentModel.PropertyChangedEventArgs("MEGJEGYZES"))
        End Set
    End Property
    Private m_MEGJEGYZES As String = ""
    Public Property LISTBOXITEMHATTER() As String
        Get
            Return m_LISTBOXITEMHATTER
        End Get
        Set(value As String)
            m_LISTBOXITEMHATTER = value
            RaiseEvent PropertyChanged(Me, New ComponentModel.PropertyChangedEventArgs("LISTBOXITEMHATTER"))
        End Set
    End Property
    Private m_LISTBOXITEMHATTER As String = "/component/Images/42NET-LIST-FAJL-ERROR.png"
    Public Property CLX_GROUP_ID() As String
        Get
            Return m_CLX_GROUP_ID
        End Get
        Set(value As String)
            m_CLX_GROUP_ID = value
            RaiseEvent PropertyChanged(Me, New ComponentModel.PropertyChangedEventArgs("CLX_GROUP_ID"))
        End Set
    End Property
    Private m_CLX_GROUP_ID As String = ""

    Public Property IsSaved() As Boolean
        Get
            Return m_IsSaved
        End Get
        Set(value As Boolean)
            m_IsSaved = value
            RaiseEvent PropertyChanged(Me, New ComponentModel.PropertyChangedEventArgs("IsSaved"))
        End Set
    End Property
    Private m_IsSaved As Boolean = False
#End Region
End Class

Public Class clsPlaylist
    Implements ComponentModel.INotifyPropertyChanged

    Public Property dgReport_ItemCollection_List As ObservableCollection(Of dgReport_ItemCollection)
        Get
            Try
                'Debug.Print("GET")
                Return Me._dgReport_ItemCollection_List
            Catch ex As Exception
                clsComLog.ErrorLogWrite("clsPlaylist.dgReport_ItemCollection_List.GET", ex.ToString())
            End Try
        End Get

        Set(value As ObservableCollection(Of dgReport_ItemCollection))
            Try
                'Debug.Print("SET")
                Me._dgReport_ItemCollection_List = value
                Me.NotifyPropertyChanged("dgReport_ItemCollection_List")
            Catch ex As Exception
                clsComLog.ErrorLogWrite("clsPlaylist.dgReport_ItemCollection_List.SET", ex.ToString())
            End Try
        End Set
    End Property

    Public Event PropertyChanged As ComponentModel.PropertyChangedEventHandler Implements ComponentModel.INotifyPropertyChanged.PropertyChanged

    Private Sub NotifyPropertyChanged([property] As String)
        Try

            Debug.Print("PropertyChanged")
            RaiseEvent PropertyChanged(Me, New ComponentModel.PropertyChangedEventArgs([property]))

        Catch ex As Exception
            clsComLog.ErrorLogWrite("clsPlaylist.NotifyPropertyChanged", ex.ToString)
        End Try
    End Sub

    Private _dgReport_ItemCollection_List As New ObservableCollection(Of dgReport_ItemCollection)
End Class

Public Class TIPUS_LIST
    Inherits List(Of String)
    Public Sub New()
        Me.Add("R")
        Me.Add("Z")
        Me.Add("M")
        Me.Add("T")
        Me.Add("K")
        Me.Add("A")
        Me.Add("O")
    End Sub
End Class

Public Class TIPUS_TOOLTIP
    Inherits List(Of String)
    Public Sub New()
        Me.Add("Reklám")
        Me.Add("Zene")
        Me.Add("Műsorszám")
        Me.Add("TCR - Társadalmi célú hírdetés")
        Me.Add("Közérdekű-közlemény")
        Me.Add("Ajánló")
        Me.Add("Önpromóció, mely része a reklámidőnek")
    End Sub
End Class

Public Class KORHATAR_LIST
    Inherits List(Of String)
    Public Sub New()
        Me.Add("")
        Me.Add("16")
        Me.Add("18")
        Me.Add("NK")
    End Sub
End Class

Public Class KORHATAR_TOOLTIP
    Inherits List(Of String)
    Public Sub New()
        Me.Add("nem tartozik egyetlen kategóriába sem")
        'Me.Add("6 éven aluliaknak nem ajánlott")
        'Me.Add("12 éven aluliaknak nem ajánlott")
        Me.Add("16 éven aluliaknak nem ajánlott")
        Me.Add("18 éven aluliaknak nem ajánlott")
        Me.Add("korhatárra tekintet nélkül meghallgatható")
        'Me.Add("pornográfiát vagy szélsőséges, illetve indokolatlan erőszakot tartalmaz, tehát nem közzétehető")
    End Sub
End Class

Public Class KMT_LIST
    Inherits List(Of String)
    Public Sub New()
        Me.Add("")
        Me.Add("A")
        Me.Add("B")
        Me.Add("C")
    End Sub
End Class

Public Class KMT_TOOLTIP
    Inherits List(Of String)
    Public Sub New()
        Me.Add("nem tartozik egyetlen kategóriába sem")
        Me.Add("egy meghatározott társadalmi, nemzeti és etnikai kisebbség, kulturális vagy vallási közösség igényeit szolgálja ki")
        Me.Add("egy adott településen, régióban vagy vételkörzetben élők tájékoztatására, kulturális műsorszámok elérésére irányuló különleges igényeit szolgálja ki")
        Me.Add("műsoridejének túlnyomó részében közszolgálati médiaszolgáltatás 83. §-han meghatározott céljait szolgáló müsorszámok kerülnek közzétételre")
    End Sub
End Class

Public Class MTTV83_LIST
    Inherits List(Of String)
    Public Sub New()
        Me.Add("N")
        Me.Add("I")
    End Sub
End Class

Public Class MTTV83_TOOLTIP
    Inherits List(Of String)
    Public Sub New()
        Me.Add("Nem")
        Me.Add("Igen")
    End Sub
End Class

Public Class KOZSZOLGALAT_LIST
    Inherits List(Of String)
    Public Sub New()
        Me.Add("")
        Me.Add("T")
        Me.Add("H")
        Me.Add("F")
    End Sub
End Class

Public Class KOZSZOLGALAT_TOOLTIP
    Inherits List(Of String)
    Public Sub New()
        Me.Add("nem közszolgálati tartalmú")
        Me.Add("a társadalmi kötelezettségvállalás keretében közreadottaknál")
        Me.Add("a hírműsorok esetében")
        Me.Add("más közszolgálati programok esetében")
    End Sub
End Class

Public Class MSZT_LIST
    Inherits List(Of String)
    Public Sub New()
        Me.Add("")
        Me.Add("A")
        Me.Add("B")
        Me.Add("C")
        Me.Add("D")
        Me.Add("E")
        Me.Add("F")
        Me.Add("G")
        Me.Add("H")
        Me.Add("I")
    End Sub
End Class

Public Class MSZT_TOOLTIP
    Inherits List(Of String)
    Public Sub New()
        Me.Add("nem tartozik egyetlen kategóriába sem")
        Me.Add("tájékozódási, kulturálìs, állampolgári ígényeket szolgáló műsorszám")
        Me.Add("oktatási, képzési célú ismeretek közzététele")
        Me.Add("tudományos tevékenység és eredmények ismertetése")
        Me.Add("a vallásszabadság megvalósulását szolgáló, valamint az egyházi és a hitéleti tevékenységet bemutató műsorok")
        Me.Add("a gyermek- és ifjúsági műsorok, valamint a gyermekvédelem céljait szolgáló ismeretterjesztő, felvilágosító műsorok")
        Me.Add("a mindennapi életvitelt segítő, jogi és közéleti, egészséges életmódot, a környezetvédelmet... ismeretek terjesztése")
        Me.Add("súlyosan hátrányos helyzetben lévő csoportok számára készített műsorszám")
        Me.Add("hírszolgáltatás")
        Me.Add("műveltségi játék")
    End Sub
End Class

Public Class ZSZZS_LIST
    Inherits List(Of String)
    Public Sub New()
        Me.Add("")
        Me.Add("1")
        Me.Add("2")
        Me.Add("3")
        Me.Add("4")
        Me.Add("5")
        Me.Add("6")
        Me.Add("7")
        Me.Add("8")
        Me.Add("9")
        Me.Add("10")
        Me.Add("11")
        Me.Add("12")
        Me.Add("13")
        Me.Add("14")
        Me.Add("15")
        Me.Add("16")
        Me.Add("17")
    End Sub
End Class

Public Class ZSZZS_TOOLTIP
    Inherits List(Of String)
    Public Sub New()
        Me.Add("Nem behatárolható")
        Me.Add("Blues")
        Me.Add("Classical")
        Me.Add("Country")
        Me.Add("Electro/Dance")
        Me.Add("Electronica")
        Me.Add("Jazz")
        Me.Add("Latin")
        Me.Add("Metal")
        Me.Add("Mulatós")
        Me.Add("Pop")
        Me.Add("RnB")
        Me.Add("Rap")
        Me.Add("Reggie")
        Me.Add("Rock")
        Me.Add("Soul")
        Me.Add("Soundtrack")
        Me.Add("World")
    End Sub
End Class

Public Class SZARMAZAS_LIST
    Inherits List(Of String)
    Public Sub New()
        Me.Add("K")
        Me.Add("M")
    End Sub
End Class

Public Class SZARMAZAS_TOOLTIP
    Inherits List(Of String)
    Public Sub New()
        Me.Add("Külföldi")
        Me.Add("Magyar")
    End Sub
End Class

' TODO: remove the database query from the constructor
Public Class LANGUAGE_LIST
    Inherits List(Of String)
    Public Sub New()
        Dim l_sqlParemeter() As SqlParameter = {}
        Try
            '' Reading al languages into dictionary and using for selection in LANGUAGE TABLE AND for showing values instead of id-s in view
            Using l_sqlConnection As New SqlConnection(Application.GlobalVariables.DBHelper.GetConnectionString(MSSQLDatabaseHelper.Databases.Database.DatabaseName))
                l_sqlConnection.Open()
                Application.GlobalVariables.DBHelper.GetIdAndTextAll(l_sqlConnection,
                                                MSSQLDatabaseHelper.Databases.Database.Language.TableName,
                                                MSSQLDatabaseHelper.Databases.Database.Language.FldId,
                                                MSSQLDatabaseHelper.Databases.Database.Language.FldTitle,
                                                "",
                                                l_sqlParemeter,
                                                Application.GlobalVariables.languageDict)
                Application.GlobalVariables.languageDict.Add(-1, String.Empty)
            End Using
            For Each l_Language As KeyValuePair(Of Integer, String) In Application.GlobalVariables.languageDict
                Me.Add(l_Language.Value)
            Next
        Catch ex As Exception
            WriteErrorLog("frmReportEditor.ReadingLanguageData()", ex)
        End Try
    End Sub
End Class
Public Class GYARTAS_LIST
    Inherits List(Of String)
    Public Sub New()
        Me.Add("N")
        Me.Add("I")
    End Sub
End Class

Public Class INCOMMERCIALUSE_LIST
    Inherits List(Of String)
    Public Sub New()
        Me.Add("N")
        Me.Add("I")
    End Sub
End Class

Public Class ELHANGZASMODJA_LIST
    Inherits List(Of String)
    Public Sub New()
        Me.Add("K")
        Me.Add("SZI")
        Me.Add("H")
        Me.Add("R")
        Me.Add("SZU")
        Me.Add("P")
        Me.Add("SZI")
    End Sub
End Class

Public Class GYARTAS_TOOLTIP
    Inherits List(Of String)
    Public Sub New()
        Me.Add("Nem saját gyártású")
        Me.Add("Saját gyártású")
    End Sub
End Class

