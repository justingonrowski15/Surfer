Attribute VB_Name = "modComDB_MetaData_Categorization_Selector_Layout"
Option Explicit

Public widthPlaceClockCategories As Long
Public heightPlaceCategories As Long


Public Sub setMetaDataSelectorOnStart()
On Error GoTo ErrorHandler
    
    With frm42MetaData.frmEmbedCategorization
        .pctSelector.backColor = &H8000000F
        .cntHolder_Clocks_Structures.backColor = &H8000000F
        
        
    End With
    
Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setMetaDataSelectorOnStart: " & Err.Description & " " & Erl)
End Sub

Public Sub setMetaDataCategorizationLayout_Selector(callerForm As Form, ByVal formWidth As Single, ByVal formHeight As Single, _
                                                 ByVal pctHolder As PictureBox)
10    On Error GoTo ErrorHandler
          
          Dim totalWidth As Single
          Dim oneCategoryWidth As Long
          Dim i As Integer
          
20        With pctHolder
30            .Width = formWidth
40            .Height = formHeight
50            .Move 0, 0, formWidth, formHeight
60        End With
          
70        With frm42MetaData.frmEmbedCategorization
              totalWidth = .pctSelector.Width
              
              Debug.Print .pctSelector.Visible & " " & totalWidth
              
80            .cntHolder_Clocks_Statistics.Width = 3495
90            .cntHolder_Clocks_Statistics.Left = totalWidth - .cntHolder_Clocks_Statistics.Width - 100
100           .cntHolder_Clocks_Statistics.Height = totalWidth - 200
              
110           .chaCategoryHour.Height = .cntHolder_Clocks_Statistics.Height - 400
120           .chaCategoryHour.Width = .cntHolder_Clocks_Statistics.Width - 200
              
130           .cntHolder_Clocks_Structures.Width = .cntHolder_Clocks_Statistics.Left - (.cntHolder_Clocks_Structures.Left + 100)
140           .cntHolder_Clocks_Structures.Height = .cntHolder_Clocks_Statistics.Height - .cntHolder_Clocks_Jingles.Height
              
150           .cntHolder_Clocks_Jingles.Width = .cntHolder_Clocks_Structures.Width
160           .cntHolder_Clocks_Jingles.top = .cntHolder_Clocks_Structures.top + .cntHolder_Clocks_Structures.Height
              
              
              ' match display
170           .cmdShowCatMatch.Left = .cntHolder_Clocks_Structures.Width - .cmdShowCatMatch.Width - 100
180           For i = 0 To 19
190               .lblCatMatch(i).Left = .cmdShowCatMatch.Left
200           Next i
              
              
              ' signal groups if use only order
              '.lblSignal.top = .cntHolder_Clocks_Structures.height - 735
              '.lblHourSignalGroup.top = .lblSignal.top
              '.btnSignalGroups.top = .lblSignal.top + 345
              
              'heightPlaceCategories = .lblSignal.top - .pctClockCategoriesHeight.top - 200
210           widthPlaceClockCategories = .cmdShowCatMatch.Left - .pctClockCategoriesWidth.Left - 200
220           .lblSignal.Width = widthPlaceClockCategories
              
230           .shaPlus.Width = .cntHolder_Clocks_Structures.Width - 120
              
              '.pctClockCategoriesHeight.height = heightPlaceCategories
240           .pctClockCategoriesWidth.Width = widthPlaceClockCategories
              
250           oneCategoryWidth = widthPlaceClockCategories / 6
              
              
              ' positions od category holders
260           .lblHours(0).Caption = "1"
270           .lblHours(0).Left = 300
280           .lblHours(0).Width = 315
              
290           .lblHourJingle(0).Left = 640
300           .lblHourJingle(0).Width = oneCategoryWidth - 100
310           .lblJingleHead.Left = .lblHourJingle(0).Left
              
320           .lblHourCategoryColor(0).Left = .lblHourJingle(0).Left + .lblHourJingle(0).Width + 70
              
330           .lblHourCategory(0).Left = .lblHourCategoryColor(0).Left + .lblHourCategoryColor(0).Width
340           .lblHourCategory(0).Width = oneCategoryWidth - 100
350           .lblSelectorHead(0).Left = .lblHourCategory(0).Left
              
360           .lblHourStyle(0).Left = .lblHourCategory(0).Left + .lblHourCategory(0).Width + 70
370           .lblHourStyle(0).Width = oneCategoryWidth - 100
380           .lblSelectorHead(1).Left = .lblHourStyle(0).Left
              
390           .lblHourTempo(0).Left = .lblHourStyle(0).Left + .lblHourStyle(0).Width + 70
400           .lblHourTempo(0).Width = oneCategoryWidth - 100
410           .lblSelectorHead(2).Left = .lblHourTempo(0).Left
              
420           .lblHourBPMFrom(0).Left = .lblHourTempo(0).Left + .lblHourTempo(0).Width + 70
430           .lblHourBPMFrom(0).Width = (oneCategoryWidth / 3) - 200
440           .lblSelectorHead(3).Left = .lblHourBPMFrom(0).Left
              
450           .lblHourBPMTo(0).Left = .lblHourBPMFrom(0).Left + .lblHourBPMFrom(0).Width + 70
460           .lblHourBPMTo(0).Width = (oneCategoryWidth / 3) - 200
              
470           .lblHourLanguage(0).Left = .lblHourBPMTo(0).Left + .lblHourBPMTo(0).Width + 70
480           .lblHourLanguage(0).Width = oneCategoryWidth - 100
490           .lblSelectorHead(4).Left = .lblHourLanguage(0).Left
              
              
500           .lblHourFitFrom(0).Left = .lblHourLanguage(0).Left + .lblHourLanguage(0).Width + 70
510           .lblHourFitFrom(0).Width = (oneCategoryWidth / 4) - 200
520           .lblSelectorHead(5).Left = .lblHourFitFrom(0).Left
              
530           .lblHourFitTo(0).Left = .lblHourFitFrom(0).Left + .lblHourFitFrom(0).Width + 70
540           .lblHourFitTo(0).Width = (oneCategoryWidth / 4) - 200
              
              
              
550           .lnSongDivider(0).x1 = .lblHourJingle(0).Left
560           .lnSongDivider(0).x2 = .lblHourFitTo(0).Left + .lblHourFitTo(0).Width
              
570           For i = 1 To 19
580               .lblHours(i).Caption = (i + 1)
590               .lblHours(i).Left = .lblHours(0).Left
600               .lblHours(i).Width = .lblHours(0).Width
610               .lnSongDivider(i).x1 = .lnSongDivider(0).x1
620               .lnSongDivider(i).x2 = .lnSongDivider(0).x2
630               .lblHourJingle(i).Left = .lblHourJingle(0).Left: .lblHourJingle(i).Width = .lblHourJingle(0).Width
640               .lblHourCategoryColor(i).Left = .lblHourCategoryColor(0).Left
650               .lblHourCategory(i).Left = .lblHourCategory(0).Left: .lblHourCategory(i).Width = .lblHourCategory(0).Width
660               .lblHourStyle(i).Left = .lblHourStyle(0).Left: .lblHourStyle(i).Width = .lblHourStyle(0).Width
670               .lblHourTempo(i).Left = .lblHourTempo(0).Left: .lblHourTempo(i).Width = .lblHourTempo(0).Width
680               .lblHourBPMFrom(i).Left = .lblHourBPMFrom(0).Left: .lblHourBPMFrom(i).Width = .lblHourBPMFrom(0).Width
690               .lblHourBPMTo(i).Left = .lblHourBPMTo(0).Left: .lblHourBPMTo(i).Width = .lblHourBPMTo(0).Width
700               .lblHourLanguage(i).Left = .lblHourLanguage(0).Left: .lblHourLanguage(i).Width = .lblHourLanguage(0).Width
710               .lblHourFitFrom(i).Left = .lblHourFitFrom(0).Left: .lblHourFitFrom(i).Width = .lblHourFitFrom(0).Width
720               .lblHourFitTo(i).Left = .lblHourFitTo(0).Left: .lblHourFitTo(i).Width = .lblHourFitTo(0).Width
              
                  ' to positions
730               .lblHourCategoryColor(i).top = .lblHourCategory(i).top
740           Next i
              
750           .lnSongDivider(20).x1 = .lnSongDivider(0).x1
760           .lnSongDivider(20).x2 = .lnSongDivider(0).x2
              
770           .lblHourCategoryColor(0).top = .lblHourCategory(0).top
              
780           If .flxSelectorCategory.Visible = True Then
790               .flxSelectorCategory.Left = .lblHourCategory(.flxSelectorCategory.Tag).Left
800               .flxSelectorCategory.top = .lblHourCategory(.flxSelectorCategory.Tag).top
810           End If
              
820           If .flxSelectorStyle.Visible = True Then
830               .flxSelectorStyle.Left = .lblHourStyle(.flxSelectorStyle.Tag).Left
840               .flxSelectorStyle.top = .lblHourStyle(.flxSelectorStyle.Tag).top
850           End If
            
860           If .flxSelectorTempo.Visible = True Then
870               .flxSelectorTempo.Left = .lblHourTempo(.flxSelectorTempo.Tag).Left
880               .flxSelectorTempo.top = .lblHourTempo(.flxSelectorTempo.Tag).top
890           End If
              
900           If .flxSelectorLanguage.Visible = True Then
910               .flxSelectorLanguage.Left = .lblHourLanguage(.flxSelectorLanguage.Tag).Left
920               .flxSelectorLanguage.top = .lblHourLanguage(.flxSelectorLanguage.Tag).top
930           End If
              
940           If .cboFitFrom.Visible = True Then
950               .cboFitFrom.Left = .lblHourFitFrom(.cboFitFrom.Tag).Left
960               .cboFitFrom.top = .lblHourFitFrom(.cboFitFrom.Tag).top
970           End If
              
980           If .cboFitTo.Visible = True Then
990               .cboFitTo.Left = .lblHourFitTo(.cboFitTo.Tag).Left
1000              .cboFitTo.top = .lblHourFitTo(.cboFitTo.Tag).top
1010          End If
          
1020      End With
          
1030  Exit Sub
ErrorHandler:
1040      Call ErrorLogWrite("ERR", "setMetaDataCategorizationLayout_Selector: " & Err.Description & " " & Erl)
End Sub
