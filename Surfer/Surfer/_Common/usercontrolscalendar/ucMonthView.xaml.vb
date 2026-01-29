Imports System.Globalization

Public Class MonthView

    ' variables
    Friend _DisplayStartDate As Date = Date.Now.AddDays(-1 * (Date.Now.Day - 1))
    Private _DisplayMonth As Integer = _DisplayStartDate.Month
    Private _DisplayYear As Integer = _DisplayStartDate.Year

    Private _cultureInfo As New CultureInfo(CultureInfo.CurrentUICulture.LCID)
    Private sysCal As Calendar = _cultureInfo.Calendar()

    Public thisTargetRadio As String

    Public clickedDateForSaveAs As Date

    ' events
    Public Event DisplayMonthChanged(ByVal e As MonthChangedEventArgs)

    Dim dayBox(31) As ucDayBox
    Public dayFilled(31) As Integer

    Dim alreadyFilled As Boolean

    ' structures
    Public Structure MonthChangedEventArgs
        Public OldDisplayStartDate As Date
        Public NewDisplayStartDate As Date
    End Structure

    ' get/set
    Public Property DisplayStartDate() As Date
        Get
            Return _DisplayStartDate
        End Get
        Set(ByVal value As Date)
            _DisplayStartDate = value
            _DisplayMonth = _DisplayStartDate.Month
            _DisplayYear = _DisplayStartDate.Year
        End Set
    End Property

    Private Sub setCalendarDayCaptions()
        Try

            lblWeekDay1.Content = Application.Current.FindResource("com_dno_002") '"Hétfő"
            lblWeekDay2.Content = Application.Current.FindResource("com_dno_003") '"Kedd"
            lblWeekDay3.Content = Application.Current.FindResource("com_dno_004") '"Szerda"
            lblWeekDay4.Content = Application.Current.FindResource("com_dno_005") '"Csütörtök"
            lblWeekDay5.Content = Application.Current.FindResource("com_dno_006") '"Péntek"
            lblWeekDay6.Content = Application.Current.FindResource("com_dno_007") '"Szombat"
            lblWeekDay7.Content = Application.Current.FindResource("com_dno_001") '"Vasárnap"

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "setCalendarDayCaptions: " & ex.ToString)
        End Try
    End Sub

    Private Sub createDayBoxes()
        Dim I As Integer

        Try
            For I = 1 To 31
                If IsNothing(dayBox(I)) = False Then dayBox(I) = Nothing
                dayBox(I) = New ucDayBox
            Next

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "createDayBoxes: " & ex.ToString)
            createDayBoxes()
        End Try
    End Sub

    Private Sub BuildCalendarUI()
        Dim I As Integer = 0
        Dim logIEr As Integer = 0
        Dim iWeekCount As Integer = 0

        Try
            Dim iDaysInMonth As Integer = sysCal.GetDaysInMonth(_DisplayStartDate.Year, _DisplayStartDate.Month)
            Dim iOffsetDays As Integer = CInt(System.Enum.ToObject(GetType(System.DayOfWeek), _DisplayStartDate.DayOfWeek))

            Dim weekRowCtrl As New ucWeekDays

            createDayBoxes()

            ' decrement by 1 for monday as first day (default is sunday)
            iOffsetDays = iOffsetDays - 1

            If iOffsetDays < 0 Then
                Select Case iOffsetDays
                    Case -1
                        iOffsetDays = 6
                    Case -2
                        iOffsetDays = 5
                    Case -4
                        iOffsetDays = 4
                End Select
            End If

            Call AddRowsToMonthGrid(iDaysInMonth, iOffsetDays)
            MonthYearLabel.Content = Microsoft.VisualBasic.MonthName(_DisplayMonth) & " " & _DisplayYear

            If iOffsetDays < 0 Then iOffsetDays = 0

            weekRowCtrl.WeekRowGrid.Children.Clear()
            MonthViewGrid.Children.Clear()

            Dim thisSetColumn As Integer

            'Debug.Print("iDaysInMonth: " & iDaysInMonth)

            For I = 1 To iDaysInMonth
                logIEr = I
                If (I <> 1) AndAlso System.Math.IEEERemainder((I + iOffsetDays - 1), 7) = 0 Then
                    '-- add existing weekrowcontrol to the monthgrid
                    Grid.SetRow(weekRowCtrl, iWeekCount)
                    MonthViewGrid.Children.Add(weekRowCtrl)
                    '-- make a new weekrowcontrol
                    weekRowCtrl = New ucWeekDays()
                    iWeekCount += 1
                End If

                '-- load each weekrow with a DayBoxControl whose label is set to day number

                dayBox(I).lblDayNumberLabel.Content = I.ToString
                dayBox(I).Tag = I
                AddHandler dayBox(I).MouseDown, AddressOf DayBox_MouseDown
                AddHandler dayBox(I).MouseDoubleClick, AddressOf DayBox_DoubleClick

                thisSetColumn = (I - (iWeekCount * 7)) + iOffsetDays
                'Debug.Print("" & I & " - (" & iWeekCount & " * 7)) + " & iOffsetDays & " = " & thisSetColumn)

                Grid.SetColumn(dayBox(I), thisSetColumn)

                weekRowCtrl.WeekRowGrid.Children.Add(dayBox(I))
            Next

            Grid.SetRow(weekRowCtrl, iWeekCount)

            MonthViewGrid.Children.Add(weekRowCtrl)

            colorDayBoxes()

            alreadyFilled = True

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "BuildCalendarUI: day " & logIEr & " " & ex.ToString & " I=" & I)
        End Try
    End Sub

    Private Sub colorDayBoxes()
        Try
            Dim iDaysInMonth As Integer = sysCal.GetDaysInMonth(_DisplayStartDate.Year, _DisplayStartDate.Month)
            dayFilled = My.Windows.frmCalendar.createCalendarDateCommand(thisTargetRadio, _DisplayStartDate.Year, _DisplayStartDate.Month, iDaysInMonth)

            For i As Integer = 1 To iDaysInMonth
                '-- customize daybox for today:
                If (New Date(_DisplayYear, _DisplayMonth, i)) <> Date.Today Then
                    If dayFilled(i) = 1 Then
                        If Not IsNothing(dayBox(i)?.DayLabelRowBorder) Then
                            dayBox(i)?.DayLabelRowBorder?.DispatchNow(Sub(p) p.Background = CType(dayBox(i).TryFindResource("GradientBrush_Calendar_Filled"), Brush))
                            dayBox(i)?.lblDayNumberLabel?.DispatchNow(Sub(p) p.Style = CType(FindResource("StyleLabel_Calendar_DayBox_Filled"), Style))
                        End If
                    Else
                        dayBox(i)?.DayLabelRowBorder?.DispatchNow(Sub(p) p.Background = CType(dayBox(i).TryFindResource("GradientBrush_Calendar_NotFilled"), Brush))
                        dayBox(i)?.lblDayNumberLabel?.DispatchNow(Sub(p) p.Style = CType(FindResource("StyleLabel_Calendar_DayBox_NotFilled"), Style))
                    End If
                Else
                    dayBox(i)?.DayLabelRowBorder?.DispatchNow(Sub(p) p.Background = CType(dayBox(i).TryFindResource("GradientBrush_Calendar_Today"), Brush))
                    dayBox(i)?.lblDayNumberLabel?.DispatchNow(Sub(p) p.Style = CType(FindResource("StyleLabel_Calendar_DayBox_Today"), Style))
                End If

                dayBox(i)?.brdDaySelectionBorder?.DispatchNow(Sub(p) p.Style = CType(FindResource("StyleBorder_Calendar_NotSelected"), Style))
            Next

        Catch ex As Exception
            If isAppInIdeMode() = True Then Call clsComLog.ErrorLogWrite("ERR", "colorDayBoxes: " & ex.ToString)
        End Try
    End Sub

    Private Sub HighlightThisDayBox(selectedDay As Integer)
        Try
            Dim iDaysInMonth As Integer = sysCal.GetDaysInMonth(_DisplayStartDate.Year, _DisplayStartDate.Month)

            For i As Integer = 1 To iDaysInMonth
                If i <> selectedDay Then
                    dayBox(i).brdDaySelectionBorder.Style = CType(FindResource("StyleBorder_Calendar_NotSelected"), Style)
                Else
                    dayBox(i).brdDaySelectionBorder.Style = CType(FindResource("StyleBorder_Calendar_Selected"), Style)
                End If
            Next

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "HighlightThisDayBox: " & ex.ToString)
        End Try
    End Sub

    Private Sub AddRowsToMonthGrid(ByVal DaysInMonth As Integer, ByVal OffSetDays As Integer)
        Try
            MonthViewGrid.RowDefinitions.Clear()
            Dim rowHeight As New System.Windows.GridLength(40, System.Windows.GridUnitType.Star)

            Dim EndOffSetDays As Integer = 7 - (CInt(System.Enum.ToObject(GetType(System.DayOfWeek), _DisplayStartDate.AddDays(DaysInMonth - 1).DayOfWeek)) + 1)

            For i As Integer = 1 To CInt((DaysInMonth + OffSetDays + EndOffSetDays) / 7)
                Dim rowDef = New RowDefinition()
                rowDef.Height = rowHeight
                MonthViewGrid.RowDefinitions.Add(rowDef)
            Next

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "AddRowsToMonthGrid: " & ex.ToString)
        End Try
    End Sub

    Private Sub UpdateMonth(ByVal MonthsToAdd As Integer)
        Try
            Dim ev As New MonthChangedEventArgs()

            ev.OldDisplayStartDate = _DisplayStartDate

            Me.DisplayStartDate = _DisplayStartDate.AddMonths(MonthsToAdd)
            ev.NewDisplayStartDate = _DisplayStartDate
            RaiseEvent DisplayMonthChanged(ev)


            BuildCalendarUI()

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "UpdateMonth: " & ex.ToString)
        End Try
    End Sub

#Region " UI Event Handlers "

    Private Sub setCalendarFormValues()
        Try

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "setCalendarValues: " & ex.ToString)
        End Try
    End Sub

    Private Sub cboRadio_DropDownClosed(sender As Object, e As EventArgs) Handles cboRadio.DropDownClosed
        Dim ID As Long

        Try

            ID = CType(cboRadio.SelectedItem, clsComDescriptionPair).Value
            thisTargetRadio = Application.GlobalVariables.RadiosRs.GetRecord(ID).ShTitle

            'MsgBox("ID: " & ID & " thisTargetRadio: " & thisTargetRadio)

            colorDayBoxes()

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "cboRadio_DropDownClosed: " & ex.ToString)
        End Try
    End Sub

    Private Sub cboRadio_SelectionChanged(ByVal sender As System.Object, ByVal e As System.Windows.Controls.SelectionChangedEventArgs) Handles cboRadio.SelectionChanged
        Try
            Dim ID As Long

            If cboRadio.Items.Count = 0 Then Exit Sub
            If cboRadio.SelectedIndex = -1 Then Exit Sub

            ID = CType(cboRadio.SelectedItem, clsComDescriptionPair).Value
            thisTargetRadio = Application.GlobalVariables.RadiosRs.GetRecord(ID).ShTitle
            colorDayBoxes()

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "cboRadio_SelectionChanged: " & ex.ToString)
        End Try
    End Sub

    Private Sub btnMonthGoPrev_Click(sender As Object, e As RoutedEventArgs) Handles btnMonthGoPrev.Click
        Try
            UpdateMonth(-1)
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "btnMonthGoPrev_Click: " & ex.ToString)
        End Try

    End Sub

    Private Sub btnMonthGoNext_Click(sender As Object, e As RoutedEventArgs) Handles btnMonthGoNext.Click
        Try
            UpdateMonth(1)
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "btnMonthGoNext_Click: " & ex.ToString)
        End Try
    End Sub

    Private Sub DayBox_MouseDown(ByVal sender As Object, ByVal e As MouseButtonEventArgs)

        Dim thisDay As Date
        Dim thisIndex As Integer

        Try
            If e.Source.GetType Is GetType(ucDayBox) Then
                If CType(e.Source, ucDayBox).Tag IsNot Nothing Then
                    thisIndex = CInt(CType(e.Source, ucDayBox).Tag)
                    HighlightThisDayBox(thisIndex)


                    If e.Source.GetType Is GetType(ucDayBox) Then
                        If CType(e.Source, ucDayBox).Tag IsNot Nothing Then
                            thisDay = New Date(_DisplayYear, _DisplayMonth, CInt(CType(e.Source, ucDayBox).Tag), 10, 0, 0)
                            clickedDateForSaveAs = thisDay
                        End If
                    End If
                End If
            End If
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "DayBox_MouseDown: " & ex.ToString)
        End Try
    End Sub

    Private Sub DayBox_DoubleClick(ByVal sender As Object, ByVal e As MouseButtonEventArgs)
        Dim thisDay As Date
        Dim ID As Long
        Dim thisActionIs As String

        Try

            ' if in some reason no targetradio is set
            If Len(thisTargetRadio) = 0 Then
                If cboRadio.Items.Count = 0 Then Exit Sub
                If cboRadio.SelectedIndex = -1 Then Exit Sub

                ID = CType(cboRadio.SelectedItem, clsComDescriptionPair).Value
                thisTargetRadio = Application.GlobalVariables.RadiosRs.GetRecord(ID).ShTitle
            End If

            Debug.Print("targerRadio: " & thisTargetRadio)
            Call My.Windows.frmCalendar.setPlaylistRadio(thisTargetRadio)

            If e.Source.GetType Is GetType(ucDayBox) Then
                If CType(e.Source, ucDayBox).Tag IsNot Nothing Then
                    thisDay = New Date(_DisplayYear, _DisplayMonth, CInt(CType(e.Source, ucDayBox).Tag), 10, 0, 0)
                    thisActionIs = My.Windows.frmCalendar.calendarActionIs

                    'atlogin

                    Select thisActionIs

                        Case "save"
                            Call My.Windows.frmCalendar.saveDispo(thisDay, thisTargetRadio)
                        Case "open"
                            Call My.Windows.frmCalendar.openDispo(thisDay, thisTargetRadio)
                            clsComLog.CW("DayBox_DoubleClick()", "INFO: My.Windows.frmCalendar.openDispo(thisDay, thisTargetRadio)", False, True, False)
                        Case "atlogin"
                            Call My.Windows.frmCalendar.openPlayerWithThisDate(thisDay, thisTargetRadio)
                        Case "importsongs"
                            Call My.Windows.frmCalendar.openImportSongs(thisDay, thisTargetRadio)
                        Case "comparerotation"
                            Call My.Windows.frmCalendar.openCompareRotation(thisDay, thisTargetRadio)
                        Case "playlistbackup"
                            Call My.Windows.frmCalendar.openPlaylistBackup(thisDay, thisTargetRadio)
                        Case Else
                            Call clsComLog.ErrorLogWrite("ERR", "DayBox_DoubleClick: invalid caller: " & thisActionIs)
                    End Select
                End If
            End If
        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "DayBox_DoubleClick: " & ex.ToString)
        End Try

        '-- call to FindVisualAncestor to make sure they didn't click on existing appointment (in which case,
        '   that appointment window is already opened by handler Appointment_DoubleClick)
        'If e.Source.GetType Is GetType(ucDayBox) AndAlso _
        'Utilities.FindVisualAncestor(GetType(DayBoxAppointmentControl), e.OriginalSource) Is Nothing Then

        '    Dim ev As New NewAppointmentEventArgs()
        '    If CType(e.Source, DayBoxControl).Tag IsNot Nothing Then
        '        ev.StartDate = New Date(_DisplayYear, _DisplayMonth, CInt(CType(e.Source, DayBoxControl).Tag), 10, 0, 0)
        '        ev.EndDate = CDate(ev.StartDate).AddHours(2)
        '    End If
        '    RaiseEvent DayBoxDoubleClicked(ev)
        '    e.Handled = True
        'End If
    End Sub

    Private Sub ErrorLogWrite(selErrString As String)
        ' Debug.Print(selErrString)
    End Sub

#End Region

    Private Sub ucMonthView_Loaded(sender As Object, e As RoutedEventArgs) Handles Me.Loaded
        setCalendarDayCaptions()
        'createDayBoxes()
        BuildCalendarUI()
    End Sub



End Class
