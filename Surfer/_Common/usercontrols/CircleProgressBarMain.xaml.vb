Imports System.Windows.Threading

Public Class CircleProgressBarMain
    Public varPGBValue As Double = 0
    Public IsIntermediate As Boolean = False
    Public varPGBStringValue As String = ""
    Public IsRefreshEnabled As Boolean = True


    Dim _varToDisplayPercent As Boolean

    Public tmrRefresh As DispatcherTimer

    Public Sub New(ByVal toDisplayPercent As Boolean, ByVal toDisplayCircleBackground As Boolean)
        Try
            InitializeComponent()

            _varToDisplayPercent = toDisplayPercent

            If toDisplayCircleBackground = True Then
                grdCircleBackground.Visibility = Windows.Visibility.Visible
            Else
                grdCircleBackground.Visibility = Windows.Visibility.Hidden
            End If

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "Circle progressbar InitializeComponent: " & ex.ToString)
        End Try
    End Sub

    Public Sub InitializeProgressBar()
        Try
            tmrRefresh = New DispatcherTimer
            tmrRefresh.Interval = TimeSpan.FromMilliseconds(1)
            AddHandler tmrRefresh.Tick, AddressOf tmrRefresh_Tick
            tmrRefresh.IsEnabled = True
            tmrRefresh.Start()

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "Circle progressbar InitializeProgressBar: " & ex.ToString)
        End Try
    End Sub

    Public Sub tmrRefresh_Tick()
        Try
            If IsRefreshEnabled Then
                If IsIntermediate Then
                    DoIntermediate()
                Else
                    DoSetValue(varPGBValue)
                End If
            End If
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "Circle progressbar refresh: " & ex.ToString)
        End Try
    End Sub

    Public Sub DoSetValue(ByVal varValue As Double)
        Try
            Select Case varValue
                Case Is <= 0, Is = 100
                    Me.Visibility = Windows.Visibility.Hidden
                    rt00_0_A.Visibility = Windows.Visibility.Hidden
                    rt4_5_A.Visibility = Windows.Visibility.Hidden
                    rt9_0_A.Visibility = Windows.Visibility.Hidden
                    rt13_5_A.Visibility = Windows.Visibility.Hidden
                    rt18_0_A.Visibility = Windows.Visibility.Hidden
                    rt22_5_A.Visibility = Windows.Visibility.Hidden
                    rt27_0_A.Visibility = Windows.Visibility.Hidden
                    rt31_5_A.Visibility = Windows.Visibility.Hidden
                    rt36_0_A.Visibility = Windows.Visibility.Hidden
                    rt40_5_A.Visibility = Windows.Visibility.Hidden
                    rt45_0_A.Visibility = Windows.Visibility.Hidden
                    rt50_A.Visibility = Windows.Visibility.Hidden
                    rt54_5_A.Visibility = Windows.Visibility.Hidden
                    rt59_0_A.Visibility = Windows.Visibility.Hidden
                    rt63_5_A.Visibility = Windows.Visibility.Hidden
                    rt68_0_A.Visibility = Windows.Visibility.Hidden
                    rt72_5_A.Visibility = Windows.Visibility.Hidden
                    rt77_0_A.Visibility = Windows.Visibility.Hidden
                    rt81_5_A.Visibility = Windows.Visibility.Hidden
                    rt86_0_A.Visibility = Windows.Visibility.Hidden
                    rt90_5_A.Visibility = Windows.Visibility.Hidden
                    rt95_0_A.Visibility = Windows.Visibility.Hidden

                    lblState.Visibility = Windows.Visibility.Hidden
                    Exit Sub

                Case Is < 1.0
                    'Debug.Print("SET MIN")
                    rt00_0_A.Visibility = Windows.Visibility.Visible
                    rt4_5_A.Visibility = Windows.Visibility.Hidden
                    rt9_0_A.Visibility = Windows.Visibility.Hidden
                    rt13_5_A.Visibility = Windows.Visibility.Hidden
                    rt18_0_A.Visibility = Windows.Visibility.Hidden
                    rt22_5_A.Visibility = Windows.Visibility.Hidden
                    rt27_0_A.Visibility = Windows.Visibility.Hidden
                    rt31_5_A.Visibility = Windows.Visibility.Hidden
                    rt36_0_A.Visibility = Windows.Visibility.Hidden
                    rt40_5_A.Visibility = Windows.Visibility.Hidden
                    rt45_0_A.Visibility = Windows.Visibility.Hidden
                    rt50_A.Visibility = Windows.Visibility.Hidden
                    rt54_5_A.Visibility = Windows.Visibility.Hidden
                    rt59_0_A.Visibility = Windows.Visibility.Hidden
                    rt63_5_A.Visibility = Windows.Visibility.Hidden
                    rt68_0_A.Visibility = Windows.Visibility.Hidden
                    rt72_5_A.Visibility = Windows.Visibility.Hidden
                    rt77_0_A.Visibility = Windows.Visibility.Hidden
                    rt81_5_A.Visibility = Windows.Visibility.Hidden
                    rt86_0_A.Visibility = Windows.Visibility.Hidden
                    rt90_5_A.Visibility = Windows.Visibility.Hidden
                    rt95_0_A.Visibility = Windows.Visibility.Hidden
                Case Is < 4.5
                    'Debug.Print("SET 4.5")
                    rt00_0_A.Visibility = Windows.Visibility.Visible
                    rt4_5_A.Visibility = Windows.Visibility.Hidden
                    rt9_0_A.Visibility = Windows.Visibility.Hidden
                    rt13_5_A.Visibility = Windows.Visibility.Hidden
                    rt18_0_A.Visibility = Windows.Visibility.Hidden
                    rt22_5_A.Visibility = Windows.Visibility.Hidden
                    rt27_0_A.Visibility = Windows.Visibility.Hidden
                    rt31_5_A.Visibility = Windows.Visibility.Hidden
                    rt36_0_A.Visibility = Windows.Visibility.Hidden
                    rt40_5_A.Visibility = Windows.Visibility.Hidden
                    rt45_0_A.Visibility = Windows.Visibility.Hidden
                    rt50_A.Visibility = Windows.Visibility.Hidden
                    rt54_5_A.Visibility = Windows.Visibility.Hidden
                    rt59_0_A.Visibility = Windows.Visibility.Hidden
                    rt63_5_A.Visibility = Windows.Visibility.Hidden
                    rt68_0_A.Visibility = Windows.Visibility.Hidden
                    rt72_5_A.Visibility = Windows.Visibility.Hidden
                    rt77_0_A.Visibility = Windows.Visibility.Hidden
                    rt81_5_A.Visibility = Windows.Visibility.Hidden
                    rt86_0_A.Visibility = Windows.Visibility.Hidden
                    rt90_5_A.Visibility = Windows.Visibility.Hidden
                    rt95_0_A.Visibility = Windows.Visibility.Hidden
                Case Is < 9
                    'Debug.Print("SET 9.0")
                    rt00_0_A.Visibility = Windows.Visibility.Visible
                    rt4_5_A.Visibility = Windows.Visibility.Visible
                    rt9_0_A.Visibility = Windows.Visibility.Hidden
                    rt13_5_A.Visibility = Windows.Visibility.Hidden
                    rt18_0_A.Visibility = Windows.Visibility.Hidden
                    rt22_5_A.Visibility = Windows.Visibility.Hidden
                    rt27_0_A.Visibility = Windows.Visibility.Hidden
                    rt31_5_A.Visibility = Windows.Visibility.Hidden
                    rt36_0_A.Visibility = Windows.Visibility.Hidden
                    rt40_5_A.Visibility = Windows.Visibility.Hidden
                    rt45_0_A.Visibility = Windows.Visibility.Hidden
                    rt50_A.Visibility = Windows.Visibility.Hidden
                    rt54_5_A.Visibility = Windows.Visibility.Hidden
                    rt59_0_A.Visibility = Windows.Visibility.Hidden
                    rt63_5_A.Visibility = Windows.Visibility.Hidden
                    rt68_0_A.Visibility = Windows.Visibility.Hidden
                    rt72_5_A.Visibility = Windows.Visibility.Hidden
                    rt77_0_A.Visibility = Windows.Visibility.Hidden
                    rt81_5_A.Visibility = Windows.Visibility.Hidden
                    rt86_0_A.Visibility = Windows.Visibility.Hidden
                    rt90_5_A.Visibility = Windows.Visibility.Hidden
                    rt95_0_A.Visibility = Windows.Visibility.Hidden
                Case Is < 13.5
                    'Debug.Print("SET 13.5")
                    rt00_0_A.Visibility = Windows.Visibility.Visible
                    rt4_5_A.Visibility = Windows.Visibility.Visible
                    rt9_0_A.Visibility = Windows.Visibility.Visible
                    rt13_5_A.Visibility = Windows.Visibility.Hidden
                    rt18_0_A.Visibility = Windows.Visibility.Hidden
                    rt22_5_A.Visibility = Windows.Visibility.Hidden
                    rt27_0_A.Visibility = Windows.Visibility.Hidden
                    rt31_5_A.Visibility = Windows.Visibility.Hidden
                    rt36_0_A.Visibility = Windows.Visibility.Hidden
                    rt40_5_A.Visibility = Windows.Visibility.Hidden
                    rt45_0_A.Visibility = Windows.Visibility.Hidden
                    rt50_A.Visibility = Windows.Visibility.Hidden
                    rt54_5_A.Visibility = Windows.Visibility.Hidden
                    rt59_0_A.Visibility = Windows.Visibility.Hidden
                    rt63_5_A.Visibility = Windows.Visibility.Hidden
                    rt68_0_A.Visibility = Windows.Visibility.Hidden
                    rt72_5_A.Visibility = Windows.Visibility.Hidden
                    rt77_0_A.Visibility = Windows.Visibility.Hidden
                    rt81_5_A.Visibility = Windows.Visibility.Hidden
                    rt86_0_A.Visibility = Windows.Visibility.Hidden
                    rt90_5_A.Visibility = Windows.Visibility.Hidden
                    rt95_0_A.Visibility = Windows.Visibility.Hidden
                Case Is < 18
                    'Debug.Print("SET 18.0")
                    rt00_0_A.Visibility = Windows.Visibility.Visible
                    rt4_5_A.Visibility = Windows.Visibility.Visible
                    rt9_0_A.Visibility = Windows.Visibility.Visible
                    rt13_5_A.Visibility = Windows.Visibility.Visible
                    rt18_0_A.Visibility = Windows.Visibility.Hidden
                    rt22_5_A.Visibility = Windows.Visibility.Hidden
                    rt27_0_A.Visibility = Windows.Visibility.Hidden
                    rt31_5_A.Visibility = Windows.Visibility.Hidden
                    rt36_0_A.Visibility = Windows.Visibility.Hidden
                    rt40_5_A.Visibility = Windows.Visibility.Hidden
                    rt45_0_A.Visibility = Windows.Visibility.Hidden
                    rt50_A.Visibility = Windows.Visibility.Hidden
                    rt54_5_A.Visibility = Windows.Visibility.Hidden
                    rt59_0_A.Visibility = Windows.Visibility.Hidden
                    rt63_5_A.Visibility = Windows.Visibility.Hidden
                    rt68_0_A.Visibility = Windows.Visibility.Hidden
                    rt72_5_A.Visibility = Windows.Visibility.Hidden
                    rt77_0_A.Visibility = Windows.Visibility.Hidden
                    rt81_5_A.Visibility = Windows.Visibility.Hidden
                    rt86_0_A.Visibility = Windows.Visibility.Hidden
                    rt90_5_A.Visibility = Windows.Visibility.Hidden
                    rt95_0_A.Visibility = Windows.Visibility.Hidden
                Case Is < 22.5
                    'Debug.Print("SET 22.5")
                    rt00_0_A.Visibility = Windows.Visibility.Visible
                    rt4_5_A.Visibility = Windows.Visibility.Visible
                    rt9_0_A.Visibility = Windows.Visibility.Visible
                    rt13_5_A.Visibility = Windows.Visibility.Visible
                    rt18_0_A.Visibility = Windows.Visibility.Visible
                    rt22_5_A.Visibility = Windows.Visibility.Hidden
                    rt27_0_A.Visibility = Windows.Visibility.Hidden
                    rt31_5_A.Visibility = Windows.Visibility.Hidden
                    rt36_0_A.Visibility = Windows.Visibility.Hidden
                    rt40_5_A.Visibility = Windows.Visibility.Hidden
                    rt45_0_A.Visibility = Windows.Visibility.Hidden
                    rt50_A.Visibility = Windows.Visibility.Hidden
                    rt54_5_A.Visibility = Windows.Visibility.Hidden
                    rt59_0_A.Visibility = Windows.Visibility.Hidden
                    rt63_5_A.Visibility = Windows.Visibility.Hidden
                    rt68_0_A.Visibility = Windows.Visibility.Hidden
                    rt72_5_A.Visibility = Windows.Visibility.Hidden
                    rt77_0_A.Visibility = Windows.Visibility.Hidden
                    rt81_5_A.Visibility = Windows.Visibility.Hidden
                    rt86_0_A.Visibility = Windows.Visibility.Hidden
                    rt90_5_A.Visibility = Windows.Visibility.Hidden
                    rt95_0_A.Visibility = Windows.Visibility.Hidden
                Case Is < 27
                    ' Debug.Print("SET 27.0")
                    rt00_0_A.Visibility = Windows.Visibility.Visible
                    rt4_5_A.Visibility = Windows.Visibility.Visible
                    rt9_0_A.Visibility = Windows.Visibility.Visible
                    rt13_5_A.Visibility = Windows.Visibility.Visible
                    rt18_0_A.Visibility = Windows.Visibility.Visible
                    rt22_5_A.Visibility = Windows.Visibility.Visible
                    rt27_0_A.Visibility = Windows.Visibility.Hidden
                    rt31_5_A.Visibility = Windows.Visibility.Hidden
                    rt36_0_A.Visibility = Windows.Visibility.Hidden
                    rt40_5_A.Visibility = Windows.Visibility.Hidden
                    rt45_0_A.Visibility = Windows.Visibility.Hidden
                    rt50_A.Visibility = Windows.Visibility.Hidden
                    rt54_5_A.Visibility = Windows.Visibility.Hidden
                    rt59_0_A.Visibility = Windows.Visibility.Hidden
                    rt63_5_A.Visibility = Windows.Visibility.Hidden
                    rt68_0_A.Visibility = Windows.Visibility.Hidden
                    rt72_5_A.Visibility = Windows.Visibility.Hidden
                    rt77_0_A.Visibility = Windows.Visibility.Hidden
                    rt81_5_A.Visibility = Windows.Visibility.Hidden
                    rt86_0_A.Visibility = Windows.Visibility.Hidden
                    rt90_5_A.Visibility = Windows.Visibility.Hidden
                    rt95_0_A.Visibility = Windows.Visibility.Hidden
                Case Is < 31.5
                    'Debug.Print("SET 31.5")
                    rt00_0_A.Visibility = Windows.Visibility.Visible
                    rt4_5_A.Visibility = Windows.Visibility.Visible
                    rt9_0_A.Visibility = Windows.Visibility.Visible
                    rt13_5_A.Visibility = Windows.Visibility.Visible
                    rt18_0_A.Visibility = Windows.Visibility.Visible
                    rt22_5_A.Visibility = Windows.Visibility.Visible
                    rt27_0_A.Visibility = Windows.Visibility.Visible
                    rt31_5_A.Visibility = Windows.Visibility.Hidden
                    rt36_0_A.Visibility = Windows.Visibility.Hidden
                    rt40_5_A.Visibility = Windows.Visibility.Hidden
                    rt45_0_A.Visibility = Windows.Visibility.Hidden
                    rt50_A.Visibility = Windows.Visibility.Hidden
                    rt54_5_A.Visibility = Windows.Visibility.Hidden
                    rt59_0_A.Visibility = Windows.Visibility.Hidden
                    rt63_5_A.Visibility = Windows.Visibility.Hidden
                    rt68_0_A.Visibility = Windows.Visibility.Hidden
                    rt72_5_A.Visibility = Windows.Visibility.Hidden
                    rt77_0_A.Visibility = Windows.Visibility.Hidden
                    rt81_5_A.Visibility = Windows.Visibility.Hidden
                    rt86_0_A.Visibility = Windows.Visibility.Hidden
                    rt90_5_A.Visibility = Windows.Visibility.Hidden
                    rt95_0_A.Visibility = Windows.Visibility.Hidden
                Case Is < 36
                    'Debug.Print("SET 36")
                    rt00_0_A.Visibility = Windows.Visibility.Visible
                    rt4_5_A.Visibility = Windows.Visibility.Visible
                    rt9_0_A.Visibility = Windows.Visibility.Visible
                    rt13_5_A.Visibility = Windows.Visibility.Visible
                    rt18_0_A.Visibility = Windows.Visibility.Visible
                    rt22_5_A.Visibility = Windows.Visibility.Visible
                    rt27_0_A.Visibility = Windows.Visibility.Visible
                    rt31_5_A.Visibility = Windows.Visibility.Visible
                    rt36_0_A.Visibility = Windows.Visibility.Hidden
                    rt40_5_A.Visibility = Windows.Visibility.Hidden
                    rt45_0_A.Visibility = Windows.Visibility.Hidden
                    rt50_A.Visibility = Windows.Visibility.Hidden
                    rt54_5_A.Visibility = Windows.Visibility.Hidden
                    rt59_0_A.Visibility = Windows.Visibility.Hidden
                    rt63_5_A.Visibility = Windows.Visibility.Hidden
                    rt68_0_A.Visibility = Windows.Visibility.Hidden
                    rt72_5_A.Visibility = Windows.Visibility.Hidden
                    rt77_0_A.Visibility = Windows.Visibility.Hidden
                    rt81_5_A.Visibility = Windows.Visibility.Hidden
                    rt86_0_A.Visibility = Windows.Visibility.Hidden
                    rt90_5_A.Visibility = Windows.Visibility.Hidden
                    rt95_0_A.Visibility = Windows.Visibility.Hidden
                Case Is < 40.5
                    'Debug.Print("SET 40.5")
                    rt00_0_A.Visibility = Windows.Visibility.Visible
                    rt4_5_A.Visibility = Windows.Visibility.Visible
                    rt9_0_A.Visibility = Windows.Visibility.Visible
                    rt13_5_A.Visibility = Windows.Visibility.Visible
                    rt18_0_A.Visibility = Windows.Visibility.Visible
                    rt22_5_A.Visibility = Windows.Visibility.Visible
                    rt27_0_A.Visibility = Windows.Visibility.Visible
                    rt31_5_A.Visibility = Windows.Visibility.Visible
                    rt36_0_A.Visibility = Windows.Visibility.Visible
                    rt40_5_A.Visibility = Windows.Visibility.Hidden
                    rt45_0_A.Visibility = Windows.Visibility.Hidden
                    rt50_A.Visibility = Windows.Visibility.Hidden
                    rt54_5_A.Visibility = Windows.Visibility.Hidden
                    rt59_0_A.Visibility = Windows.Visibility.Hidden
                    rt63_5_A.Visibility = Windows.Visibility.Hidden
                    rt68_0_A.Visibility = Windows.Visibility.Hidden
                    rt72_5_A.Visibility = Windows.Visibility.Hidden
                    rt77_0_A.Visibility = Windows.Visibility.Hidden
                    rt81_5_A.Visibility = Windows.Visibility.Hidden
                    rt86_0_A.Visibility = Windows.Visibility.Hidden
                    rt90_5_A.Visibility = Windows.Visibility.Hidden
                    rt95_0_A.Visibility = Windows.Visibility.Hidden
                Case Is < 45
                    'Debug.Print("SET 45.0")
                    rt00_0_A.Visibility = Windows.Visibility.Visible
                    rt4_5_A.Visibility = Windows.Visibility.Visible
                    rt9_0_A.Visibility = Windows.Visibility.Visible
                    rt13_5_A.Visibility = Windows.Visibility.Visible
                    rt18_0_A.Visibility = Windows.Visibility.Visible
                    rt22_5_A.Visibility = Windows.Visibility.Visible
                    rt27_0_A.Visibility = Windows.Visibility.Visible
                    rt31_5_A.Visibility = Windows.Visibility.Visible
                    rt36_0_A.Visibility = Windows.Visibility.Visible
                    rt40_5_A.Visibility = Windows.Visibility.Visible
                    rt45_0_A.Visibility = Windows.Visibility.Hidden
                    rt50_A.Visibility = Windows.Visibility.Hidden
                    rt54_5_A.Visibility = Windows.Visibility.Hidden
                    rt59_0_A.Visibility = Windows.Visibility.Hidden
                    rt63_5_A.Visibility = Windows.Visibility.Hidden
                    rt68_0_A.Visibility = Windows.Visibility.Hidden
                    rt72_5_A.Visibility = Windows.Visibility.Hidden
                    rt77_0_A.Visibility = Windows.Visibility.Hidden
                    rt81_5_A.Visibility = Windows.Visibility.Hidden
                    rt86_0_A.Visibility = Windows.Visibility.Hidden
                    rt90_5_A.Visibility = Windows.Visibility.Hidden
                    rt95_0_A.Visibility = Windows.Visibility.Hidden
                Case Is < 50
                    ' Debug.Print("SET 50.0")
                    rt00_0_A.Visibility = Windows.Visibility.Visible
                    rt4_5_A.Visibility = Windows.Visibility.Visible
                    rt9_0_A.Visibility = Windows.Visibility.Visible
                    rt13_5_A.Visibility = Windows.Visibility.Visible
                    rt18_0_A.Visibility = Windows.Visibility.Visible
                    rt22_5_A.Visibility = Windows.Visibility.Visible
                    rt27_0_A.Visibility = Windows.Visibility.Visible
                    rt31_5_A.Visibility = Windows.Visibility.Visible
                    rt36_0_A.Visibility = Windows.Visibility.Visible
                    rt40_5_A.Visibility = Windows.Visibility.Visible
                    rt45_0_A.Visibility = Windows.Visibility.Visible
                    rt50_A.Visibility = Windows.Visibility.Hidden
                    rt54_5_A.Visibility = Windows.Visibility.Hidden
                    rt59_0_A.Visibility = Windows.Visibility.Hidden
                    rt63_5_A.Visibility = Windows.Visibility.Hidden
                    rt68_0_A.Visibility = Windows.Visibility.Hidden
                    rt72_5_A.Visibility = Windows.Visibility.Hidden
                    rt77_0_A.Visibility = Windows.Visibility.Hidden
                    rt81_5_A.Visibility = Windows.Visibility.Hidden
                    rt86_0_A.Visibility = Windows.Visibility.Hidden
                    rt90_5_A.Visibility = Windows.Visibility.Hidden
                    rt95_0_A.Visibility = Windows.Visibility.Hidden
                Case Is < 54.5
                    'Debug.Print("SET 54.5")
                    rt00_0_A.Visibility = Windows.Visibility.Visible
                    rt4_5_A.Visibility = Windows.Visibility.Visible
                    rt9_0_A.Visibility = Windows.Visibility.Visible
                    rt13_5_A.Visibility = Windows.Visibility.Visible
                    rt18_0_A.Visibility = Windows.Visibility.Visible
                    rt22_5_A.Visibility = Windows.Visibility.Visible
                    rt27_0_A.Visibility = Windows.Visibility.Visible
                    rt31_5_A.Visibility = Windows.Visibility.Visible
                    rt36_0_A.Visibility = Windows.Visibility.Visible
                    rt40_5_A.Visibility = Windows.Visibility.Visible
                    rt45_0_A.Visibility = Windows.Visibility.Visible
                    rt50_A.Visibility = Windows.Visibility.Visible
                    rt54_5_A.Visibility = Windows.Visibility.Hidden
                    rt59_0_A.Visibility = Windows.Visibility.Hidden
                    rt63_5_A.Visibility = Windows.Visibility.Hidden
                    rt68_0_A.Visibility = Windows.Visibility.Hidden
                    rt72_5_A.Visibility = Windows.Visibility.Hidden
                    rt77_0_A.Visibility = Windows.Visibility.Hidden
                    rt81_5_A.Visibility = Windows.Visibility.Hidden
                    rt86_0_A.Visibility = Windows.Visibility.Hidden
                    rt90_5_A.Visibility = Windows.Visibility.Hidden
                    rt95_0_A.Visibility = Windows.Visibility.Hidden
                Case Is < 59.0
                    'Debug.Print("SET 59.0")
                    rt00_0_A.Visibility = Windows.Visibility.Visible
                    rt4_5_A.Visibility = Windows.Visibility.Visible
                    rt9_0_A.Visibility = Windows.Visibility.Visible
                    rt13_5_A.Visibility = Windows.Visibility.Visible
                    rt18_0_A.Visibility = Windows.Visibility.Visible
                    rt22_5_A.Visibility = Windows.Visibility.Visible
                    rt27_0_A.Visibility = Windows.Visibility.Visible
                    rt31_5_A.Visibility = Windows.Visibility.Visible
                    rt36_0_A.Visibility = Windows.Visibility.Visible
                    rt40_5_A.Visibility = Windows.Visibility.Visible
                    rt45_0_A.Visibility = Windows.Visibility.Visible
                    rt50_A.Visibility = Windows.Visibility.Visible
                    rt54_5_A.Visibility = Windows.Visibility.Visible
                    rt59_0_A.Visibility = Windows.Visibility.Hidden
                    rt63_5_A.Visibility = Windows.Visibility.Hidden
                    rt68_0_A.Visibility = Windows.Visibility.Hidden
                    rt72_5_A.Visibility = Windows.Visibility.Hidden
                    rt77_0_A.Visibility = Windows.Visibility.Hidden
                    rt81_5_A.Visibility = Windows.Visibility.Hidden
                    rt86_0_A.Visibility = Windows.Visibility.Hidden
                    rt90_5_A.Visibility = Windows.Visibility.Hidden
                    rt95_0_A.Visibility = Windows.Visibility.Hidden
                Case Is < 63.5
                    'Debug.Print("SET 63.5")
                    rt00_0_A.Visibility = Windows.Visibility.Visible
                    rt4_5_A.Visibility = Windows.Visibility.Visible
                    rt9_0_A.Visibility = Windows.Visibility.Visible
                    rt13_5_A.Visibility = Windows.Visibility.Visible
                    rt18_0_A.Visibility = Windows.Visibility.Visible
                    rt22_5_A.Visibility = Windows.Visibility.Visible
                    rt27_0_A.Visibility = Windows.Visibility.Visible
                    rt31_5_A.Visibility = Windows.Visibility.Visible
                    rt36_0_A.Visibility = Windows.Visibility.Visible
                    rt40_5_A.Visibility = Windows.Visibility.Visible
                    rt45_0_A.Visibility = Windows.Visibility.Visible
                    rt50_A.Visibility = Windows.Visibility.Visible
                    rt54_5_A.Visibility = Windows.Visibility.Visible
                    rt59_0_A.Visibility = Windows.Visibility.Visible
                    rt63_5_A.Visibility = Windows.Visibility.Hidden
                    rt68_0_A.Visibility = Windows.Visibility.Hidden
                    rt72_5_A.Visibility = Windows.Visibility.Hidden
                    rt77_0_A.Visibility = Windows.Visibility.Hidden
                    rt81_5_A.Visibility = Windows.Visibility.Hidden
                    rt86_0_A.Visibility = Windows.Visibility.Hidden
                    rt90_5_A.Visibility = Windows.Visibility.Hidden
                    rt95_0_A.Visibility = Windows.Visibility.Hidden
                Case Is < 68
                    'Debug.Print("SET 68.0")
                    rt00_0_A.Visibility = Windows.Visibility.Visible
                    rt4_5_A.Visibility = Windows.Visibility.Visible
                    rt9_0_A.Visibility = Windows.Visibility.Visible
                    rt13_5_A.Visibility = Windows.Visibility.Visible
                    rt18_0_A.Visibility = Windows.Visibility.Visible
                    rt22_5_A.Visibility = Windows.Visibility.Visible
                    rt27_0_A.Visibility = Windows.Visibility.Visible
                    rt31_5_A.Visibility = Windows.Visibility.Visible
                    rt36_0_A.Visibility = Windows.Visibility.Visible
                    rt40_5_A.Visibility = Windows.Visibility.Visible
                    rt45_0_A.Visibility = Windows.Visibility.Visible
                    rt50_A.Visibility = Windows.Visibility.Visible
                    rt54_5_A.Visibility = Windows.Visibility.Visible
                    rt59_0_A.Visibility = Windows.Visibility.Visible
                    rt63_5_A.Visibility = Windows.Visibility.Visible
                    rt68_0_A.Visibility = Windows.Visibility.Hidden
                    rt72_5_A.Visibility = Windows.Visibility.Hidden
                    rt77_0_A.Visibility = Windows.Visibility.Hidden
                    rt81_5_A.Visibility = Windows.Visibility.Hidden
                    rt86_0_A.Visibility = Windows.Visibility.Hidden
                    rt90_5_A.Visibility = Windows.Visibility.Hidden
                    rt95_0_A.Visibility = Windows.Visibility.Hidden
                Case Is < 72.5
                    'Debug.Print("SET 72.5")
                    rt00_0_A.Visibility = Windows.Visibility.Visible
                    rt4_5_A.Visibility = Windows.Visibility.Visible
                    rt9_0_A.Visibility = Windows.Visibility.Visible
                    rt13_5_A.Visibility = Windows.Visibility.Visible
                    rt18_0_A.Visibility = Windows.Visibility.Visible
                    rt22_5_A.Visibility = Windows.Visibility.Visible
                    rt27_0_A.Visibility = Windows.Visibility.Visible
                    rt31_5_A.Visibility = Windows.Visibility.Visible
                    rt36_0_A.Visibility = Windows.Visibility.Visible
                    rt40_5_A.Visibility = Windows.Visibility.Visible
                    rt45_0_A.Visibility = Windows.Visibility.Visible
                    rt50_A.Visibility = Windows.Visibility.Visible
                    rt54_5_A.Visibility = Windows.Visibility.Visible
                    rt59_0_A.Visibility = Windows.Visibility.Visible
                    rt63_5_A.Visibility = Windows.Visibility.Visible
                    rt68_0_A.Visibility = Windows.Visibility.Visible
                    rt72_5_A.Visibility = Windows.Visibility.Hidden
                    rt77_0_A.Visibility = Windows.Visibility.Hidden
                    rt81_5_A.Visibility = Windows.Visibility.Hidden
                    rt86_0_A.Visibility = Windows.Visibility.Hidden
                    rt90_5_A.Visibility = Windows.Visibility.Hidden
                    rt95_0_A.Visibility = Windows.Visibility.Hidden
                Case Is < 77
                    'Debug.Print("SET 77.0")
                    rt00_0_A.Visibility = Windows.Visibility.Visible
                    rt4_5_A.Visibility = Windows.Visibility.Visible
                    rt9_0_A.Visibility = Windows.Visibility.Visible
                    rt13_5_A.Visibility = Windows.Visibility.Visible
                    rt18_0_A.Visibility = Windows.Visibility.Visible
                    rt22_5_A.Visibility = Windows.Visibility.Visible
                    rt27_0_A.Visibility = Windows.Visibility.Visible
                    rt31_5_A.Visibility = Windows.Visibility.Visible
                    rt36_0_A.Visibility = Windows.Visibility.Visible
                    rt40_5_A.Visibility = Windows.Visibility.Visible
                    rt45_0_A.Visibility = Windows.Visibility.Visible
                    rt50_A.Visibility = Windows.Visibility.Visible
                    rt54_5_A.Visibility = Windows.Visibility.Visible
                    rt59_0_A.Visibility = Windows.Visibility.Visible
                    rt63_5_A.Visibility = Windows.Visibility.Visible
                    rt68_0_A.Visibility = Windows.Visibility.Visible
                    rt72_5_A.Visibility = Windows.Visibility.Visible
                    rt77_0_A.Visibility = Windows.Visibility.Hidden
                    rt81_5_A.Visibility = Windows.Visibility.Hidden
                    rt86_0_A.Visibility = Windows.Visibility.Hidden
                    rt90_5_A.Visibility = Windows.Visibility.Hidden
                    rt95_0_A.Visibility = Windows.Visibility.Hidden
                Case Is < 81.5
                    'Debug.Print("SET 81.5")
                    rt00_0_A.Visibility = Windows.Visibility.Visible
                    rt4_5_A.Visibility = Windows.Visibility.Visible
                    rt9_0_A.Visibility = Windows.Visibility.Visible
                    rt13_5_A.Visibility = Windows.Visibility.Visible
                    rt18_0_A.Visibility = Windows.Visibility.Visible
                    rt22_5_A.Visibility = Windows.Visibility.Visible
                    rt27_0_A.Visibility = Windows.Visibility.Visible
                    rt31_5_A.Visibility = Windows.Visibility.Visible
                    rt36_0_A.Visibility = Windows.Visibility.Visible
                    rt40_5_A.Visibility = Windows.Visibility.Visible
                    rt45_0_A.Visibility = Windows.Visibility.Visible
                    rt50_A.Visibility = Windows.Visibility.Visible
                    rt54_5_A.Visibility = Windows.Visibility.Visible
                    rt59_0_A.Visibility = Windows.Visibility.Visible
                    rt63_5_A.Visibility = Windows.Visibility.Visible
                    rt68_0_A.Visibility = Windows.Visibility.Visible
                    rt72_5_A.Visibility = Windows.Visibility.Visible
                    rt77_0_A.Visibility = Windows.Visibility.Visible
                    rt81_5_A.Visibility = Windows.Visibility.Hidden
                    rt86_0_A.Visibility = Windows.Visibility.Hidden
                    rt90_5_A.Visibility = Windows.Visibility.Hidden
                    rt95_0_A.Visibility = Windows.Visibility.Hidden
                Case Is < 86
                    'Debug.Print("SET 86.0")
                    rt00_0_A.Visibility = Windows.Visibility.Visible
                    rt4_5_A.Visibility = Windows.Visibility.Visible
                    rt9_0_A.Visibility = Windows.Visibility.Visible
                    rt13_5_A.Visibility = Windows.Visibility.Visible
                    rt18_0_A.Visibility = Windows.Visibility.Visible
                    rt22_5_A.Visibility = Windows.Visibility.Visible
                    rt27_0_A.Visibility = Windows.Visibility.Visible
                    rt31_5_A.Visibility = Windows.Visibility.Visible
                    rt36_0_A.Visibility = Windows.Visibility.Visible
                    rt40_5_A.Visibility = Windows.Visibility.Visible
                    rt45_0_A.Visibility = Windows.Visibility.Visible
                    rt50_A.Visibility = Windows.Visibility.Visible
                    rt54_5_A.Visibility = Windows.Visibility.Visible
                    rt59_0_A.Visibility = Windows.Visibility.Visible
                    rt63_5_A.Visibility = Windows.Visibility.Visible
                    rt68_0_A.Visibility = Windows.Visibility.Visible
                    rt72_5_A.Visibility = Windows.Visibility.Visible
                    rt77_0_A.Visibility = Windows.Visibility.Visible
                    rt81_5_A.Visibility = Windows.Visibility.Visible
                    rt86_0_A.Visibility = Windows.Visibility.Hidden
                    rt90_5_A.Visibility = Windows.Visibility.Hidden
                    rt95_0_A.Visibility = Windows.Visibility.Hidden
                Case Is < 90.5
                    'Debug.Print("SET 90.5")
                    rt00_0_A.Visibility = Windows.Visibility.Visible
                    rt4_5_A.Visibility = Windows.Visibility.Visible
                    rt9_0_A.Visibility = Windows.Visibility.Visible
                    rt13_5_A.Visibility = Windows.Visibility.Visible
                    rt18_0_A.Visibility = Windows.Visibility.Visible
                    rt22_5_A.Visibility = Windows.Visibility.Visible
                    rt27_0_A.Visibility = Windows.Visibility.Visible
                    rt31_5_A.Visibility = Windows.Visibility.Visible
                    rt36_0_A.Visibility = Windows.Visibility.Visible
                    rt40_5_A.Visibility = Windows.Visibility.Visible
                    rt45_0_A.Visibility = Windows.Visibility.Visible
                    rt50_A.Visibility = Windows.Visibility.Visible
                    rt54_5_A.Visibility = Windows.Visibility.Visible
                    rt59_0_A.Visibility = Windows.Visibility.Visible
                    rt63_5_A.Visibility = Windows.Visibility.Visible
                    rt68_0_A.Visibility = Windows.Visibility.Visible
                    rt72_5_A.Visibility = Windows.Visibility.Visible
                    rt77_0_A.Visibility = Windows.Visibility.Visible
                    rt81_5_A.Visibility = Windows.Visibility.Visible
                    rt86_0_A.Visibility = Windows.Visibility.Visible
                    rt90_5_A.Visibility = Windows.Visibility.Hidden
                    rt95_0_A.Visibility = Windows.Visibility.Hidden
                Case Is < 95
                    'Debug.Print("SET 95.0")
                    rt00_0_A.Visibility = Windows.Visibility.Visible
                    rt4_5_A.Visibility = Windows.Visibility.Visible
                    rt9_0_A.Visibility = Windows.Visibility.Visible
                    rt13_5_A.Visibility = Windows.Visibility.Visible
                    rt18_0_A.Visibility = Windows.Visibility.Visible
                    rt22_5_A.Visibility = Windows.Visibility.Visible
                    rt27_0_A.Visibility = Windows.Visibility.Visible
                    rt31_5_A.Visibility = Windows.Visibility.Visible
                    rt36_0_A.Visibility = Windows.Visibility.Visible
                    rt40_5_A.Visibility = Windows.Visibility.Visible
                    rt45_0_A.Visibility = Windows.Visibility.Visible
                    rt50_A.Visibility = Windows.Visibility.Visible
                    rt54_5_A.Visibility = Windows.Visibility.Visible
                    rt59_0_A.Visibility = Windows.Visibility.Visible
                    rt63_5_A.Visibility = Windows.Visibility.Visible
                    rt68_0_A.Visibility = Windows.Visibility.Visible
                    rt72_5_A.Visibility = Windows.Visibility.Visible
                    rt77_0_A.Visibility = Windows.Visibility.Visible
                    rt81_5_A.Visibility = Windows.Visibility.Visible
                    rt86_0_A.Visibility = Windows.Visibility.Visible
                    rt90_5_A.Visibility = Windows.Visibility.Visible
                    rt95_0_A.Visibility = Windows.Visibility.Hidden
                Case Is < 99.5
                    'Debug.Print("SET 99.5")

                    rt00_0_A.Visibility = Windows.Visibility.Visible
                    rt4_5_A.Visibility = Windows.Visibility.Visible
                    rt9_0_A.Visibility = Windows.Visibility.Visible
                    rt13_5_A.Visibility = Windows.Visibility.Visible
                    rt18_0_A.Visibility = Windows.Visibility.Visible
                    rt22_5_A.Visibility = Windows.Visibility.Visible
                    rt27_0_A.Visibility = Windows.Visibility.Visible
                    rt31_5_A.Visibility = Windows.Visibility.Visible
                    rt36_0_A.Visibility = Windows.Visibility.Visible
                    rt40_5_A.Visibility = Windows.Visibility.Visible
                    rt45_0_A.Visibility = Windows.Visibility.Visible
                    rt50_A.Visibility = Windows.Visibility.Visible
                    rt54_5_A.Visibility = Windows.Visibility.Visible
                    rt59_0_A.Visibility = Windows.Visibility.Visible
                    rt63_5_A.Visibility = Windows.Visibility.Visible
                    rt68_0_A.Visibility = Windows.Visibility.Visible
                    rt72_5_A.Visibility = Windows.Visibility.Visible
                    rt77_0_A.Visibility = Windows.Visibility.Visible
                    rt81_5_A.Visibility = Windows.Visibility.Visible
                    rt86_0_A.Visibility = Windows.Visibility.Visible
                    rt90_5_A.Visibility = Windows.Visibility.Visible
                    rt95_0_A.Visibility = Windows.Visibility.Visible
                    FlipIt(rt95_0_A, rt95_0_IA)
            End Select

            If _varToDisplayPercent = True Then
                lblState.Content = Math.Round(varValue).ToString() + "%"
                lblState.Visibility = Windows.Visibility.Visible
            Else
                lblState.Visibility = Windows.Visibility.Hidden
            End If
            Me.Visibility = Windows.Visibility.Visible

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "DoSetProgressbar: " & ex.ToString)
        End Try
    End Sub

    Public Sub DoIntermediate()
        Try
            lblState.Content = varPGBStringValue

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "DoIntermediate: " & ex.ToString)
        End Try
    End Sub

    Private Sub UserControl_Loaded_1(sender As Object, e As RoutedEventArgs)
        Try
            InitializeProgressBar()
        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "CircleProgressbar loaded: " & ex.ToString)
        End Try
    End Sub

    Public Sub FlipIt(ByVal objUI1 As Grid, ByVal objUI2 As Grid)
        Try

        Catch ex As Exception
            Debug.Print(ex.ToString())
        End Try
    End Sub


End Class
