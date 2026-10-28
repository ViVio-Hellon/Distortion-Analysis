Attribute VB_Name = "補助1"
Public Sub test1()
Test.Show vbModeless
End Sub
Sub auto_open()

Sheets("板厚補正値").Select
Call フォーム1起動
'UserForm1.Show vbModeless

End Sub

Sub フォーム1起動()
path = "\\NLM-LANDISK\disk1\Data"
With CreateObject("Scripting.FileSystemObject")

  If .FolderExists(path) Then  '目的のﾌｫﾙﾀﾞﾁｪｯｸ

    UserForm1.Show vbModeless
  Else
    MsgBox path & " に参照ﾌｫﾙﾀﾞがありません。"
  End If

End With
End Sub
Sub フォーム3起動()
UserForm3.Show vbModeless
End Sub
Sub フォーム4起動()
UserForm4.Show vbModeless
End Sub
Sub フォーム5起動()
UserForm5.Show vbModeless
End Sub
Sub 位置決め()
A1 = 4 'Rows 左端セル位置決め（Y座標）
B1 = 7 'Columns 左端セル位置決め（X座標）
End Sub
Sub 印刷設定()
Application.ScreenUpdating = False
Application.PrintCommunication = True
Application.PrintCommunication = False
With ActiveSheet.PageSetup
    .PrintTitleRows = ""
    .PrintTitleColumns = ""
End With
Application.PrintCommunication = True
ActiveSheet.PageSetup.PrintArea = "$B$2:$AC$45"
Application.PrintCommunication = False
With ActiveSheet.PageSetup
    .LeftHeader = "LOT情報 " & UserForm1.ComboBox2 & " " & UserForm1.ComboBox3
    .LeftMargin = Application.InchesToPoints(0.25)
    .RightMargin = Application.InchesToPoints(0.25)
    .TopMargin = Application.InchesToPoints(0.75)
    .BottomMargin = Application.InchesToPoints(0.75)
    .HeaderMargin = Application.InchesToPoints(0.3)
    .FooterMargin = Application.InchesToPoints(0.3)
    .PrintComments = xlPrintNoComments
    .PrintQuality = 600
    .orientation = xlLandscape
    .PaperSize = xlPaperA4
    .FirstPageNumber = xlAutomatic
    .Order = xlDownThenOver
    .FitToPagesWide = 1
    .FitToPagesTall = 1
    .PrintErrors = xlPrintErrorsDisplayed
End With
    Application.PrintCommunication = True
Application.ScreenUpdating = True
End Sub

Sub データ書き込み()

n = Cells(rows.count, 1).End(xlUp).row + 1 'ﾒｲﾝﾘｽﾄの行数確認
st = n 'ｽﾀｰﾄ

For i = 1 To MaxRow
      
Cells(n, 1) = Format$(ITAINFO(i, 1), "0") '枚数
Cells(n, 2) = Format$(ITAINFO(i, 8), "YYYY/mm/dd hh:mm") '開始
Cells(n, 3) = Format$(ITAINFO(i, 9), "YYYY/mm/dd hh:mm") '終了
Cells(n, 4) = LOTINFO2(1, 2) 'ﾛｯﾄNo
Cells(n, 5) = LOTINFO2(1, 9) '材質
Cells(n, 6) = LOTINFO2(1, 10) '調質
Cells(n, 7) = LOTINFO2(1, 20) '用途ｺｰﾄﾞ
Cells(n, 8) = LOTINFO2(1, 21) '用途名
Cells(n, 9) = Format$(LOTINFO2(1, 11), "0.00") '製造板厚
Cells(n, 10) = Format$(LOTINFO2(1, 12), "0.0") '製造板幅
Cells(n, 11) = Format$(LOTINFO2(1, 13), "0.0") '製造板丈


If ITAINFO(i, 10) = "" Or ITAINFO(i, 12) = "" Then
Cells(n, 12) = Format$(ITAINFO(i, 10), "0.000") '板厚min
Cells(n, 13) = Format$(ITAINFO(i, 12), "0.000") '板厚max
ElseIf Flag6 = 1 And UserForm1.OptionButton3 = True Then
Cells(n, 12) = Format$(ITAINFO(i, 10), "0.000") '板厚min
Cells(n, 13) = Format$(ITAINFO(i, 12), "0.000") '板厚max
ElseIf Flag6 = 1 And UserForm1.OptionButton4 = True Then
Cells(n, 12) = Format$(Application.Round(ITAINFO(i, 10), 2), "0.00") '板厚min
Cells(n, 13) = Format$(Application.Round(ITAINFO(i, 12), 2), "0.00") '板厚max
ElseIf Flag6 = 1 And UserForm1.OptionButton5 = True Then
Cells(n, 12) = Format$(Application.RoundDown(ITAINFO(i, 10), 2), "0.000") '板厚min最小値を繰り上げると公差外を混入させてしまう為
Cells(n, 13) = Format$(Application.RoundUp(ITAINFO(i, 12), 2), "0.000") '板厚max最大値を切り捨てると公差外を混入させてしまう為
Else
Cells(n, 12) = Format$(ITAINFO(i, 10), "0.000") '板厚min
Cells(n, 13) = Format$(ITAINFO(i, 12), "0.000") '板厚max
End If

Cells(n, 14) = Format$(ITAINFO(i, 14), "0.00") '板厚偏差
Cells(n, 15) = Format$(ITAINFO(i, 16), "0.00") '板厚平均
Cells(n, 16) = Format$(ITAINFO(i, 17), "0.0") '板幅min
Cells(n, 17) = Format$(ITAINFO(i, 19), "0.0") '板幅max
Cells(n, 18) = Format$(ITAINFO(i, 21), "0.0")  '板丈min
Cells(n, 19) = Format$(ITAINFO(i, 23), "0.0") '板丈max
Cells(n, 20) = Format$(ITAINFO(i, 25), "0.0")  '対角線差
Cells(n, 21) = Format$(ITAINFO(i, 27), "0.0") 'ﾗﾃﾗﾙﾎﾞｰ
Cells(n, 22) = Format$(ITAINFO(i, 29), "0.00") '幅反り
Cells(n, 23) = Format$(ITAINFO(i, 31), "0.00") '丈反り
Cells(n, 24) = Format$(ITAINFO(i, 33), "0.00")  '歪
Cells(n, 25) = Format$(ITAINFO(i, 35), "0.00") 'フリー反り
Cells(n, 26) = Format$(ITAINFO(i, 37), "0.000") '表面欠陥数
Cells(n, 27) = Format$(ITAINFO(i, 38), "0.000") '裏面欠陥数

Cells(n, 30) = Format$(ITAINFO(i, 11), "0.000") '板厚min
Cells(n, 31) = Format$(ITAINFO(i, 13), "0.000") '板厚max
Cells(n, 32) = Format$(ITAINFO(i, 15), "0.00") '板厚偏差
Cells(n, 33) = Format$(ITAINFO(i, 18), "0.0") '板幅min
Cells(n, 34) = Format$(ITAINFO(i, 20), "0.0") '板幅max
Cells(n, 35) = Format$(ITAINFO(i, 22), "0.0")  '板丈min
Cells(n, 36) = Format$(ITAINFO(i, 24), "0.0") '板丈max
Cells(n, 37) = Format$(ITAINFO(i, 26), "0.0")  '対角線差
Cells(n, 38) = Format$(ITAINFO(i, 28), "0.0") 'ﾗﾃﾗﾙﾎﾞｰ
Cells(n, 39) = Format$(ITAINFO(i, 30), "0.00") '幅反り
Cells(n, 40) = Format$(ITAINFO(i, 32), "0.00") '丈反り
Cells(n, 41) = Format$(ITAINFO(i, 34), "0.00")  '歪
Cells(n, 42) = Format$(ITAINFO(i, 36), "0.00") 'フリー反り
Cells(n, 43) = Format$(ITAINFO(i, 39), "0.000") '表面欠陥

'2025.4.10_JIS高精度追加
If LOTINFO2(1, 20) = "H162" Or LOTINFO2(1, 20) = "H191" Or LOTINFO2(1, 20) = "H241" Or LOTINFO2(1, 20) = "H242" Or UserForm1.OptionButton19 = True Then    '高精度品の場合
  'H:高精度、M:中精度、N:NG、S:スポット、K:工程ストア、E:異常、G：ストアNG
  If ITAINFO(i, 6) = "H" Then '選別搬送場所
  Cells(n, 28) = "高精度"
  Cells(n, 28).Interior.Color = RGB(60, 130, 255)
  ElseIf ITAINFO(i, 6) = "M" Then
  Cells(n, 28) = "中精度"
  Cells(n, 28).Font.Color = RGB(150, 100, 0)
  ElseIf ITAINFO(i, 6) = "N" Then
  Cells(n, 28) = "廃棄"
  Cells(n, 28).Font.Color = RGB(200, 0, 0)
  ElseIf ITAINFO(i, 6) = "S" Then
  Cells(n, 28) = "廃棄(ｽﾎﾟｯﾄ)"
  Cells(n, 28).Font.Color = RGB(200, 0, 0)
  ElseIf ITAINFO(i, 6) = "K" Then
  Cells(n, 28) = "ｽﾄｱ(製品)"
  ElseIf ITAINFO(i, 6) = "E" Then
  Cells(n, 28) = "異常"
  Cells(n, 28).Font.Color = RGB(250, 0, 0)
  ElseIf ITAINFO(i, 6) = "G" Then
  Cells(n, 28) = "廃棄(ｽﾄｱ)"
  Cells(n, 28).Font.Color = RGB(200, 0, 0)
  Else
  Cells(n, 28) = "-"
  End If
Else
  'H:良品、M:判定待ち、N:不良、S:スポット、K:工程ストア、E:異常、G：ストアNG
  If ITAINFO(i, 6) = "H" Then '選別搬送場所
  Cells(n, 28) = "製品"
  ElseIf ITAINFO(i, 6) = "M" Then
  Cells(n, 28) = "判定待ち"
  Cells(n, 28).Font.Color = RGB(150, 100, 0)
  ElseIf ITAINFO(i, 6) = "N" Then
  Cells(n, 28) = "不良"
  Cells(n, 28).Font.Color = RGB(200, 0, 0)
  ElseIf ITAINFO(i, 6) = "S" Then
  Cells(n, 28) = "廃棄(ｽﾎﾟｯﾄ)"
  Cells(n, 28).Font.Color = RGB(200, 0, 0)
  ElseIf ITAINFO(i, 6) = "K" Then
  Cells(n, 28) = "ｽﾄｱ(製品)"
  ElseIf ITAINFO(i, 6) = "E" Then
  Cells(n, 28) = "異常"
  Cells(n, 28).Font.Color = RGB(250, 0, 0)
  ElseIf ITAINFO(i, 6) = "G" Then
  Cells(n, 28) = "廃棄(ｽﾄｱ)"
  Cells(n, 28).Font.Color = RGB(200, 0, 0)
  Else
  Cells(n, 28) = "-"
  End If

End If

Cells(n, 28).HorizontalAlignment = xlCenter
n = n + 1 '処理行数ｶｳﾝﾀ

Next i
End Sub
Sub クリア()

SheetsName = "HIZUMI"
Dim ws As Worksheet, flag As Boolean
    
For Each ws In Worksheets
  If ws.Name = SheetsName Then flag = True
Next ws

If flag = True Then
  Sheets(SheetsName).Select
Else
  Sheets.Add After:=Sheets(Sheets.count)
  ActiveSheet.Name = SheetsName
  Cells.Font.Size = 8
End If

Call 位置決め

  Range(Cells(A1 + 1, B1 + 1), Cells(A1 + 41, B1 + 21)).Select
  Selection.Borders(xlDiagonalDown).LineStyle = xlNone
  Selection.Borders(xlDiagonalUp).LineStyle = xlNone
  Selection.Borders(xlEdgeLeft).LineStyle = xlNone
  Selection.Borders(xlEdgeTop).LineStyle = xlNone
  Selection.Borders(xlEdgeBottom).LineStyle = xlNone
  Selection.Borders(xlEdgeRight).LineStyle = xlNone
  Selection.Borders(xlInsideVertical).LineStyle = xlNone
  Selection.Borders(xlInsideHorizontal).LineStyle = xlNone

End Sub

'Sub ロットのindex作成()
'
'With UserForm1 'コンボボックスの初期化
'.ComboBox2.Clear
'.ComboBox3.Clear
'End With
'Dim buf As String, wb As Workbook
'Dim ListName As String: SheetsName = "LotIndex"
''Call シートの存在チェック
'
'Workbooks.Open FileName:="\\NLM-LANDISK\disk1\Data\DIRINFO2.csv"
'
'    ActiveWorkbook.Worksheets("DIRINFO2").Sort.SortFields.Clear
'    ActiveWorkbook.Worksheets("DIRINFO2").Sort.SortFields.Add Key:=Range("C1:C201"), SortOn:=xlSortOnValues, Order:=xlDescending, DataOption:=xlSortNormal
'    With ActiveWorkbook.Worksheets("DIRINFO2").Sort
'
'
''ActiveWorkbook.Worksheets("DIRINFO2").Cells.Copy
''ThisWorkbook.Worksheets(SheetsName).Cells.PasteSpecial Paste:=xlPasteAllUsingSourceTheme, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
''Application.CutCopyMode = False
'
''        .SetRange Range("A1:C201")
''        .Header = xlNo
''        .MatchCase = False
''        .Orientation = xlTopToBottom
''        .SortMethod = xlPinYin
''        .Apply
'        .SetRange Range("A1:C201")
'        .Header = xlGuess
'        .MatchCase = False
'        .Orientation = xlTopToBottom
'        .SortMethod = xlPinYin
'        .Apply
'    End With
'
'MaxRow = Cells(Rows.count, 1).End(xlUp).Row '最終行判断
'For i = 1 To MaxRow
'
'  Lot(i, 1) = Cells(i, 1)
'  Lot(i, 2) = Mid(Cells(i, 2), 1, 8) 'Cells(i, 2) 'Mid(Cells(i, 2), 1, 8)
'  Lot(i, 3) = Cells(i, 3)
'
'Next i
'
'For i = 1 To MaxRow
'  If Lot(i, 3) = "" Then
'  '作業日がないものはパス
'  Else
'    If UserForm1.TestCheck = False Then
'      If IsNumeric(Left(Lot(i, 2), 1)) = False Then
'        'フォルダ名の処理***************************************************************
'          If Lot(i, 1) < 10 Then
'            folderName(i) = "00" & Lot(i, 1)
'          ElseIf Lot(i, 1) < 100 Then
'            folderName(i) = "0" & Lot(i, 1)
'          Else
'            folderName(i) = Lot(i, 1)
'          End If
'        'P001(1枚目フォルダ)がある場合******************************************************************
'          checkbuf = "\\NLM-LANDISK\disk1\Data\" & folderName(i) & "\" & "P001"
'          With CreateObject("Scripting.FileSystemObject")
'
'              If .FolderExists(checkbuf) Then  'P001フォルダがある場合のみプルダウンリストに追加
'                 UserForm1.ComboBox2.AddItem "[" & Lot(i, 1) & "]" & "  " & Lot(i, 3) & "  " & Lot(i, 2)
'                 'UserForm5.ComboBox1.AddItem Mid(Cells(i, 3), 6) & " " & " " & " " & Mid(Cells(i, 2), 1, 8)
'              Else
'
'              End If
'
'          End With
'      End If
'    Else
'      'フォルダ名の処理***************************************************************
'        If Lot(i, 1) < 10 Then
'          folderName(i) = "00" & Lot(i, 1)
'        ElseIf Lot(i, 1) < 100 Then
'          folderName(i) = "0" & Lot(i, 1)
'        Else
'          folderName(i) = Lot(i, 1)
'        End If
'      'P001(1枚目フォルダ)がある場合******************************************************************
'        checkbuf = "\\NLM-LANDISK\disk1\Data\" & folderName(i) & "\" & "P001"
'        With CreateObject("Scripting.FileSystemObject")
'
'            If .FolderExists(checkbuf) Then  'P001フォルダがある場合のみプルダウンリストに追加
'               UserForm1.ComboBox2.AddItem "[" & Lot(i, 1) & "]" & "  " & Lot(i, 3) & "  " & Lot(i, 2)
'               'UserForm5.ComboBox1.AddItem Mid(Cells(i, 3), 6) & " " & " " & " " & Mid(Cells(i, 2), 1, 8)
'            Else
'
'            End If
'
'        End With
'    End If
'  End If
'Next i
'
'Application.DisplayAlerts = False
'Workbooks("DIRINFO2.csv").Close
'Application.DisplayAlerts = True
'
'End Sub

'2024.12.17_改良
Public Sub ロットのindex作成()
UserForm1.ComboBox2.Clear
UserForm1.ComboBox3.Clear
' CSVファイルのパスを直接指定
Dim CsvPath As String:     CsvPath = "\\NLM-LANDISK\disk1\Data\DIRINFO2.csv"
Dim SetArry As Variant:    SetArry = ReadCSVFile(CsvPath)
Dim SortedData As Variant: SortedData = SortArray(SetArry, 2, True, vbDate)

Dim MaxSet As Long:        MaxSet = UBound(SortedData, 1)
Dim i As Long
For i = 0 To MaxSet
  If SortedData(i, 2) <> "" Then
      If UserForm1.TestCheck = False Then
          If Not IsNumeric(left(SortedData(i, 1), 1)) Then
              ' フォルダ名の処理
              If SortedData(i, 0) < 10 Then
                Dim countA As Long: countA = Len(SortedData(i, 0))
                If countA < 3 Then folderName(i) = "00" & SortedData(i, 0)
                If countA = 3 Then folderName(i) = SortedData(i, 0)
              ElseIf SortedData(i, 1) < 100 Then
                If countA = 2 Then folderName(i) = "0" & SortedData(i, 0)
                If countA = 3 Then folderName(i) = SortedData(i, 0)
              Else
                folderName(i) = SortedData(i, 0)
              End If

              ' P001フォルダの存在チェック  Mid(Cells(i, 2), 1, 8)
              Dim checkbuf As String: checkbuf = "\\NLM-LANDISK\disk1\Data\" & folderName(i) & "\P001"
              With CreateObject("Scripting.FileSystemObject")
                  If .FolderExists(checkbuf) Then
                      UserForm1.ComboBox2.AddItem "[" & SortedData(i, 0) & "]" & "  " & SortedData(i, 2) & "  " & Mid(SortedData(i, 1), 1, 8)
                  End If
              End With
          End If
      Else
          Dim countB As Long: countB = Len(SortedData(i, 0))
          ' TestCheckがTrueの場合の処理
          If IsNumeric(left(SortedData(i, 1), 1)) Then
            If SortedData(i, 0) < 10 Then
                If countB < 3 Then folderName(i) = "00" & SortedData(i, 0)
                If countB = 3 Then folderName(i) = SortedData(i, 0)
            ElseIf SortedData(i, 1) < 100 Then
                If countB < 2 Then folderName(i) = "00" & SortedData(i, 0)
                If countB = 3 Then folderName(i) = SortedData(i, 0)
            Else
              folderName(i) = SortedData(i, 0)
            End If

          ' P001フォルダの存在チェック
            checkbuf = "\\NLM-LANDISK\disk1\Data\" & folderName(i) & "\P001"
            With CreateObject("Scripting.FileSystemObject")
              If .FolderExists(checkbuf) Then
                UserForm1.ComboBox2.AddItem "[" & SortedData(i, 0) & "]" & "  " & SortedData(i, 2) & "  " & SortedData(i, 1)
              End If
            End With
          End If
      End If
  End If
Next i
End Sub
Public Sub DIRINFO2読込()
Dim CsvPath As String:     CsvPath = "\\NLM-LANDISK\disk1\Data\DIRINFO2.csv"
Dim SetArry As Variant:    SetArry = ReadCSVFile(CsvPath)
Dim SortedData As Variant: SortedData = SortArray(SetArry, 2, True, vbDate)
Dim MaxSet As Long:        MaxSet = UBound(SortedData, 1)
Dim i As Long

For i = 0 To MaxSet
  Lot(i + 1, 1) = SortedData(i, 0)
  Lot(i + 1, 2) = Mid(SortedData(i, 1), 1, 8)
  Lot(i + 1, 3) = SortedData(i, 2)

  If UserForm1.ComboBox2 = "[" & SortedData(i, 0) & "]" & "  " & SortedData(i, 2) & "  " & Mid(SortedData(i, 1), 1, 8) Then
    k = i
  End If
Next i

'Dim buf As String, wb As Workbook
'Application.ScreenUpdating = False
'Workbooks.Open FileName:="\\NLM-LANDISK\disk1\Data\DIRINFO2.csv"
'    ActiveWorkbook.Worksheets("DIRINFO2").Sort.SortFields.Clear
'    ActiveWorkbook.Worksheets("DIRINFO2").Sort.SortFields.Add Key:=Range("C1:C201"), SortOn:=xlSortOnValues, Order:=xlDescending, DataOption:=xlSortNormal
'    With ActiveWorkbook.Worksheets("DIRINFO2").Sort
'        .SetRange Range("A1:C201")
'        .Header = xlGuess
'        .MatchCase = False
'        .Orientation = xlTopToBottom
'        .SortMethod = xlPinYin
'        .Apply
'    End With
'MaxRow = Cells(Rows.count, 1).End(xlUp).Row '最終行判断
'For i = 1 To MaxRow
'  Lot(i, 1) = Cells(i, 1)
'  Lot(i, 2) = Mid(Cells(i, 2), 1, 8)
'  Lot(i, 3) = Cells(i, 3)
'Next i
'  'フォルダ名の処理***************************************************************
'    If Lot(i, 1) <= "" Then
'    ElseIf Lot(i, 1) < 10 Then
'      folderName(i) = "00" & Lot(i, 1)
'    ElseIf Lot(i, 1) < 100 Then
'      folderName(i) = "0" & Lot(i, 1)
'    Else
  '      folderName(i) = Lot(i, 1)
'    End If
'For i = 1 To MaxRow
'  If UserForm1.ComboBox2 = "[" & Lot(i, 1) & "]" & "  " & Lot(i, 3) & "  " & Lot(i, 2) Then
'    k = i
'  End If
'Next i
'Application.DisplayAlerts = False
'Workbooks("DIRINFO2.csv").Close
'Application.DisplayAlerts = True
End Sub

Sub ITAINFO読込()
MaxRow = Cells(rows.count, 1).End(xlUp).row '最終行判断
itaMai = MaxRow
For i = 1 To MaxRow
  Qua(i, 1) = Cells(i, 1)
  If Qua(i, 1) = "・ｿ" Then
    ITA2 = "-"
  Else
    If Qua(i, 1) < 10 Then
      ITA2 = "P00" & Qua(i, 1)
    ElseIf Num < 100 Then
      ITA2 = "P0" & Qua(i, 1)
    Else
      ITA2 = "P" & Qua(i, 1)
    End If
  End If
  UserForm1.ComboBox3.AddItem ITA2
Next i
End Sub

Sub ITAINFO読込2()
MaxRow = Cells(rows.count, 1).End(xlUp).row '最終行判断
For i = 1 To MaxRow
  Qua(i, 1) = Cells(i, 1)
  If Qua(i, 1) = "・ｿ" Then
    ita3(i, 1) = ""
  Else
    If Qua(i, 1) < 10 Then
      ita3(i, 1) = "P00" & Qua(i, 1)
    ElseIf Num < 100 Then
      ita3(i, 1) = "P0" & Qua(i, 1)
    Else
      ita3(i, 1) = "P" & Qua(i, 1)
    End If
  End If

  If ita3(i, 1) = UserForm1.ComboBox3 Then
  UserForm1.Label28 = Cells(i, 8) & "　～　" & Cells(i, 9)
  UserForm1.Label29 = Format$((Cells(i, 9) - Cells(i, 8)) * 24 * 60 * 60, "0") & "秒" & _
  " (" & Format$((Cells(i, 9) - Cells(i, 8)) * 24 * 60, "0.0") & "分) " & _
  " (ロット作業時間 " & Format$((Cells(MaxRow, 9) - Cells(1, 8)), "0.0") & "日/ﾛｯﾄ) "
  End If
Next i
End Sub
Sub ITAINFO読込3()
MaxRow = Cells(rows.count, 1).End(xlUp).row 'ITAINFO最終行判断
For a = 1 To MaxRow
  For b = 1 To 40
    ITAINFO(a, b) = Cells(a, b)
  Next b
Next a
End Sub
Sub HizumiHosei読込()
MaxRow = Cells(rows.count, 1).End(xlUp).row 'HizumiHosei最終行判断
For a = 1 To MaxRow
  For b = 1 To 42
    HizumiHosei(a, b) = Cells(a, b)
  Next b
Next a
End Sub

Public Sub メイン処理()
Call AddWS("DATA")
Application.ScreenUpdating = False
Call DIRINFO2読込

''実行ボタン　板厚・歪実績の収集
'Workbooks.Open FileName:="\\NLM-LANDISK\disk1\Data\" & folderName(k) & "\" & UserForm1.ComboBox3 & "\" & "ITAATSU.csv"
'Range("A1:D10").Copy
'
'Workbooks.Open FileName:="\\NLM-LANDISK\disk1\Data\" & folderName(k) & "\" & UserForm1.ComboBox3 & "\" & "JYOUBAN.csv"
'Cells(2, 5).Select
'ActiveSheet.Paste
'Cells(1, 5) = "板厚測定情報"
'Cells.Copy
'
'Windows("厚板校正・データ.xlsm").Activate
'ActiveSheet.Paste
'
'Application.DisplayAlerts = False
'Workbooks("ITAATSU.csv").Close
'Workbooks("JYOUBAN.csv").Close
'Application.DisplayAlerts = True

' ■ ファイルパス・ブック変数の宣言
Dim FolderNameValue As String:        FolderNameValue = folderName(k)
Dim subFolder As String:              subFolder = UserForm1.ComboBox3
Dim folderPath As String:             folderPath = "\\NLM-LANDISK\disk1\Data\" & FolderNameValue & "\" & subFolder & "\"

' ■ ワークブック/データ配列の宣言と取得
Dim WbITAATSU As Workbook:            Set WbITAATSU = Workbooks.Open(folderPath & "ITAATSU.csv")
Dim DataArray As Variant:             DataArray = WbITAATSU.Sheets(1).Range("A1:D10").Value
WbITAATSU.Close SaveChanges:=False
Dim WbJYOUBAN As Workbook:            Set WbJYOUBAN = Workbooks.Open(folderPath & "JYOUBAN.csv")
Dim JyoubanArray As Variant:          JyoubanArray = WbJYOUBAN.Sheets(1).UsedRange.Value
WbJYOUBAN.Close SaveChanges:=False

' ■ メインブックとシートの取得
Dim MainWb As Workbook:               Set MainWb = Workbooks("厚板校正・データ.xlsm")
Dim TgtSheet As Worksheet:            Set TgtSheet = MainWb.Sheets("DATA")

' ■ JYOUBANの内容をA1から貼り付け
TgtSheet.Range("A1").Resize(UBound(JyoubanArray, 1), UBound(JyoubanArray, 2)).Value = JyoubanArray

' ■ 板厚情報見出しとデータを指定座標に貼り付け
Dim LastRow As Long:                  LastRow = TgtSheet.Cells(TgtSheet.rows.count, 1).End(xlUp).row + 1

TgtSheet.Cells(1, 5) = "板厚測定情報"
TgtSheet.Cells(2, 5).Resize(UBound(DataArray, 1), UBound(DataArray, 2)).Value = DataArray

Call 歪解析

Call ITA

ThisWorkbook.Sheets("HIZUMI").Select
ThisWorkbook.Sheets("DATA").Visible = False
Call データ結合 '印刷用にデータをまとめる

Call 印刷設定
Application.ScreenUpdating = True
End Sub

Sub データ結合()
Application.ScreenUpdating = False

For a = 23 To 30
  For b = 2 To 5
   Sheets("HIZUMI").Cells(a, b) = Sheets("ITAATSU").Cells(a - 21, b)
  Next b
Next a

Cells(2, 2) = "【歪情報】"
Cells(22, 2) = "【板厚情報】"
Cells(27, 2) = "座標"

Cells.Font.Size = 8
Cells.EntireColumn.AutoFit

Application.ScreenUpdating = True

End Sub

Sub ITAATSUCSV読込()
For a = 1 To 10
  For b = 1 To 4
    ITAATSU(a, b) = Cells(a, b)
  Next b
Next a
End Sub
Sub LOTINFO読込()
For a = 1 To 25 'MAX値747
  LOTINFO(a) = Cells(1, a)
Next a
End Sub
Sub LOTINFO読込3()
For b = 1 To 25
  LOTINFO2(1, b) = Cells(1, b)
Next b
End Sub
Sub ファイルの有無()
'With CreateObject("Scripting.FileSystemObject")
'    If .FileExists(path) Then  '目的のﾌｧｲﾙﾁｪｯｸ
'        skipflag = 0
'    Else
'        skipflag = 1
'    End If
'End With
End Sub
Sub シートの存在チェック()
Dim ws As Worksheet, flag As Boolean

For Each ws In Worksheets
    If ws.Name = SheetsName Then flag = True
Next ws

If flag = True Then
    Application.DisplayAlerts = False
    Sheets(SheetsName).Delete
    Application.DisplayAlerts = True
End If

Sheets.Add After:=Sheets(Sheets.count)
ActiveSheet.Name = SheetsName
Cells.Font.Size = 8
End Sub

Public Sub リストラベル記入()
Call AddWS("帳票")
Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets("帳票")
ws.Cells(1, 1) = "枚数"
ws.Cells(1, 2) = "開始"
ws.Cells(1, 3) = "終了"
ws.Cells(1, 4) = "ﾛｯﾄ№"
ws.Cells(1, 5) = "材質"
ws.Cells(1, 6) = "調質"
ws.Cells(1, 7) = "用途ｺｰﾄﾞ"
ws.Cells(1, 8) = "用途名"
ws.Cells(1, 9) = "製造" & Chr(10) & "板厚"
ws.Cells(1, 10) = "製造" & Chr(10) & "板幅"
ws.Cells(1, 11) = "製造" & Chr(10) & "板丈"
ws.Cells(1, 12) = "板厚" & Chr(10) & "min"
ws.Cells(1, 13) = "板厚" & Chr(10) & "max"
ws.Cells(1, 14) = "板厚" & Chr(10) & "偏差"
ws.Cells(1, 15) = "板厚" & Chr(10) & "平均"
ws.Cells(1, 16) = "板幅" & Chr(10) & "min"
ws.Cells(1, 17) = "板幅" & Chr(10) & "max"
ws.Cells(1, 18) = "板丈" & Chr(10) & "min"
ws.Cells(1, 19) = "板丈" & Chr(10) & "max"
ws.Cells(1, 20) = "対角" & Chr(10) & "線差"
ws.Cells(1, 21) = "ﾗﾃﾗﾙﾎﾞｰ"
ws.Cells(1, 22) = "幅反り"
ws.Cells(1, 23) = "丈反り"
ws.Cells(1, 24) = "ゲージ" '"歪"
ws.Cells(1, 25) = "フリー反り" & Chr(10) & "欠陥名"
ws.Cells(1, 26) = "表面" & Chr(10) & "欠陥数"
ws.Cells(1, 27) = "裏面" & Chr(10) & "欠陥数"
ws.Cells(1, 28) = "判定"
ws.Cells(1, 30) = "板厚" & Chr(10) & "min"
ws.Cells(1, 31) = "板厚" & Chr(10) & "max"
ws.Cells(1, 32) = "板厚" & Chr(10) & "偏差"
ws.Cells(1, 33) = "板幅" & Chr(10) & "min"
ws.Cells(1, 34) = "板幅" & Chr(10) & "max"
ws.Cells(1, 35) = "板丈" & Chr(10) & "min"
ws.Cells(1, 36) = "板丈" & Chr(10) & "max"
ws.Cells(1, 37) = "対角線差"
ws.Cells(1, 38) = "ﾗﾃﾗﾙﾎﾞｰ"
ws.Cells(1, 39) = "幅反り"
ws.Cells(1, 40) = "丈反り"
ws.Cells(1, 41) = "ゲージ" '"歪"
ws.Cells(1, 42) = "フリー反り" & Chr(10) & "欠陥名"
ws.Cells(1, 43) = "表面" & Chr(10) & "欠陥"
ws.Cells(1, 58) = "開始日付"
ws.Cells(1, 59) = "終了日付"
ws.Cells(1, 60) = "開始時間"
ws.Cells(1, 61) = "終了時間"
End Sub

'Public Sub 帳票印刷設定()
'
'    Dim EndRow As Long
'    Dim i As Integer 'カウンタ
'    Dim a As Integer '高精度枚数カウンタ
'    Dim b As Integer '中精度枚数カウンタ
'    Dim c As Integer '廃棄枚数カウンタ
'    Dim MAXtime As Single
'    Dim MINtime As Single
'    Dim time1 As Single  '作業時間算出用
'
'    Dim FAtsu As Boolean
'    Dim FHizumi As Boolean
'    Dim d As Integer '板厚(min/max）
'    Dim e As Integer '歪（巾、丈、ゲージ）
'    Dim f As Integer '板厚＆歪
'
'    Dim NAtsu As Boolean
'    Dim NHizumi As Boolean
'    Dim Nhabasun As Boolean
'    Dim Ntakesun As Boolean
'    Dim o As Integer '板厚公差外
'    Dim p As Integer '歪公差外
'    Dim q As Integer '板厚＆歪公差外
'    Dim R As Integer '外観異常
'    Dim ss As Integer '巾寸法外れ
'    Dim tt As Integer '丈寸法外れ
'    Dim g As Integer '巾丈寸法外れ
'    Dim h As Integer 'ｽﾎﾟｯﾄ(NG)カウンタ
'
'    '初期値セット
'    a = 0
'    b = 0
'    c = 0
'    d = 0
'    e = 0
'    f = 0
'    o = 0
'    p = 0
'    q = 0
'    R = 0
'    ss = 0
'    tt = 0
'    g = 0
'    h = 0
'
'    EndRow = Cells(rows.Count, 1).End(xlUp).Row
'    MAXtime = Application.WorksheetFunction.Max(Cells(2, 2), Cells(EndRow, 3))
'    MINtime = Application.WorksheetFunction.Min(Cells(2, 2), Cells(EndRow, 3))
'    time1 = (MAXtime - MINtime) * 24 * 60
'
'For i = 2 To EndRow
''*********************************************高精度カウント
'  If Cells(i, 28) = "高精度" Then
'      a = a + 1
'  ElseIf Cells(i, 28) = "製品" Then
'      a = a + 1
''*********************************************中精度カウント
'  ElseIf Cells(i, 28) = "中精度" Or Cells(i, 28) = "判定待ち" Then
'      b = b + 1
''***********************************Mのカウント　中精度公差内
'         FAtsu = False
'         FHizumi = False
'        If Cells(i, 30) = "M" Or Cells(i, 31) = "M" Then
'            FAtsu = True
'        End If
'        If Cells(i, 39) = "M" Or Cells(i, 40) = "M" Or Cells(i, 41) = "M" Then
'             FHizumi = True
'        End If
'        If FAtsu And FHizumi Then '板厚＆歪
'              f = f + 1
'        ElseIf FAtsu Then '板厚(min/max）
'              d = d + 1
'        ElseIf FHizumi Then '歪公差外
'              e = e + 1
'        End If
''*********************************************廃棄カウント　高精度材
'  ElseIf Cells(i, 28) = "廃棄" Then
'      c = c + 1
'      'ElseIf Cells(i, 28) = "不良" Then
'      'c = c + 1
''*********************************************Nのカウント　公差外不良
'           NAtsu = False
'           NHizumi = False
'           Nhabasun = False
'           Ntakesun = False
'        If Cells(i, 30) = "N" Or Cells(i, 31) = "N" Then
'             NAtsu = True
'        End If
'        If Cells(i, 39) = "N" Or Cells(i, 40) = "N" Or Cells(i, 41) = "N" Then
'             NHizumi = True
'        End If
'        If Cells(i, 33) = "N" Or Cells(i, 34) = "N" Then
'             Nhabasun = True
'        End If
'        If Cells(i, 35) = "N" Or Cells(i, 36) = "N" Then
'            Ntakesun = True
'        End If
'        If NAtsu And NHizumi Then '板厚＆歪公差外
'              q = q + 1
'        ElseIf NAtsu Then '板厚公差外
'              o = o + 1
'        ElseIf NHizumi Then '歪公差外
'               p = p + 1
'        ElseIf Nhabasun And Ntakesun Then '巾＆丈寸法外れ
'              g = g + 1
'        ElseIf Nhabasun Then '巾寸法外れ
'              ss = ss + 1
'        ElseIf Ntakesun Then '丈寸法外れ
'              tt = tt + 1
'        End If
''********************************************　不良カウント　一般材
'  ElseIf Cells(i, 28) = "不良" Then
'      c = c + 1
''********************************************　一般材で不良　MのカウントM規格
'          NAtsu = False
'          NHizumi = False
'          Nhabasun = False
'          Ntakesun = False
'        If Cells(i, 30) = "N" Or Cells(i, 31) = "N" Or Cells(i, 30) = "M" Or Cells(i, 31) = "M" Then
'              NAtsu = True
'        End If
'        If Cells(i, 39) = "N" Or Cells(i, 40) = "N" Or Cells(i, 41) = "N" Or Cells(i, 39) = "M" Or Cells(i, 40) = "M" Or Cells(i, 41) = "M" Then
'              NHizumi = True
'        End If
'        If Cells(i, 33) = "N" Or Cells(i, 34) = "N" Then
'              Nhabasun = True
'        End If
'        If Cells(i, 35) = "N" Or Cells(i, 36) = "N" Then
'             Ntakesun = True
'        End If
'        If NAtsu And NHizumi Then '板厚＆歪公差外
'               q = q + 1
'        ElseIf NAtsu Then '板厚公差外
'               o = o + 1
'        ElseIf NHizumi Then '歪公差外
'               p = p + 1
'        ElseIf Nhabasun And Ntakesun Then '巾＆丈寸法外れ
'               g = g + 1
'        ElseIf Nhabasun Then '巾寸法外れ
'               ss = ss + 1
'        ElseIf Ntakesun Then '丈寸法外れ
'               tt = tt + 1
'        End If
''*************************************************　スポットカウント
'  ElseIf Cells(i, 28) = "NG(ｽﾎﾟｯﾄ)" Or Cells(i, 28) = "スポット" Or Cells(i, 28) = "廃棄(ｽﾎﾟｯﾄ)" Then
'    h = h + 1
'    c = c + 1
'  End If
'Next i
'
'    '厚　歪 巾　丈　以外の不良
'      R = c - o - p - q - ss - tt - g - h
'
''***********************
'  If Cells(2, 7) = "H162" Or Cells(2, 7) = "H191" Or Cells(2, 7) = "H241" Or Cells(2, 7) = "H242" Or UserForm1.OptionButton19 = True Then    '高精度品の場合
'   Cells(EndRow + 3, 4) = "高精度"
'   Cells(EndRow + 4, 4) = "中精度"
'   Cells(EndRow + 4, 6) = "枚"
'  Else
'   Cells(EndRow + 3, 4) = "製品" '高精度以外の場合
'   Cells(EndRow + 4, 4) = "判定待ち"
'   Cells(EndRow + 4, 6) = "枚"
'  End If
''***********************
'
'    Cells(EndRow + 9, 4) = "作業時間"
'    Cells(EndRow + 9, 5) = Format(time1, "0")
'    Cells(EndRow + 9, 6) = "分"
'    'Cells(EndRow + 3, 4) = "高精度"
'    Cells(EndRow + 3, 5) = a
'    Cells(EndRow + 3, 6) = "枚"
'    'Cells(EndRow + 4, 4) = "中精度"
'    Cells(EndRow + 4, 5) = b
'    'Cells(EndRow + 4, 6) = "枚"
'    Cells(EndRow + 5, 4) = "廃棄"
'    Cells(EndRow + 5, 5) = c
'    Cells(EndRow + 5, 6) = "枚"
'
'    Cells(EndRow + 6, 4) = "板厚(minmax）"
'    Cells(EndRow + 6, 5) = d
'    Cells(EndRow + 6, 6) = "枚"
'    Cells(EndRow + 7, 4) = "歪（巾丈ゲージ）"
'    Cells(EndRow + 7, 5) = e
'    Cells(EndRow + 7, 6) = "枚"
'    Cells(EndRow + 8, 4) = "厚＆歪"
'    Cells(EndRow + 8, 5) = f
'    Cells(EndRow + 8, 6) = "枚"
'    Cells(EndRow + 10, 4) = "厚公差外"
'    Cells(EndRow + 10, 5) = o
'    Cells(EndRow + 10, 6) = "枚"
'    Cells(EndRow + 11, 4) = "歪公差外"
'    Cells(EndRow + 11, 5) = p
'    Cells(EndRow + 11, 6) = "枚"
'    Cells(EndRow + 12, 4) = "厚＆歪公差外"
'    Cells(EndRow + 12, 5) = q
'    Cells(EndRow + 12, 6) = "枚"
'    Cells(EndRow + 13, 4) = "外観異常"
'    Cells(EndRow + 13, 5) = R
'    Cells(EndRow + 13, 6) = "枚"
'   If R > 0 Then '廃棄枚数から厚、寸法、歪NG枚数を引いた枚数が外観異常枚数
'   MsgBox "外観異常" & Chr(10) & "異常名称を記入してください", vbExclamation
'   End If
'    Cells(EndRow + 14, 4) = "巾寸法外れ"
'    Cells(EndRow + 14, 5) = ss
'    Cells(EndRow + 14, 6) = "枚"
'    Cells(EndRow + 15, 4) = "丈寸法外れ"
'    Cells(EndRow + 15, 5) = tt
'    Cells(EndRow + 15, 6) = "枚"
'    Cells(EndRow + 16, 4) = "巾丈寸法外れ"
'    Cells(EndRow + 16, 5) = g
'    Cells(EndRow + 16, 6) = "枚"
'    Cells(EndRow + 17, 4) = LOTINFO(15) & " " & " " & LOTINFO(16)
'    Cells(EndRow + 18, 4) = LOTINFO(2)
'    Cells(1, 44) = LOTINFO(1)
'    Cells(EndRow + 20, 4) = "廃棄(ｽﾎﾟｯﾄ)"
'    Cells(EndRow + 20, 5) = h
'    Cells(EndRow + 20, 6) = "枚"
''*********************************************************************
'
'    Range("A1").Select
'    Range(Selection, Selection.End(xlToRight)).Select
'    Range(Selection, Selection.End(xlDown)).Select
'
'    Application.PrintCommunication = True
'    Selection.Borders(xlDiagonalDown).LineStyle = xlNone
'    Selection.Borders(xlDiagonalUp).LineStyle = xlNone
'    With Selection.Borders(xlEdgeLeft)
'        .LineStyle = xlContinuous
'        .ColorIndex = 0
'        .TintAndShade = 0
'        .Weight = xlThin
'    End With
'    With Selection.Borders(xlEdgeTop)
'        .LineStyle = xlContinuous
'        .ColorIndex = 0
'        .TintAndShade = 0
'        .Weight = xlThin
'    End With
'    With Selection.Borders(xlEdgeBottom)
'        .LineStyle = xlContinuous
'        .ColorIndex = 0
'        .TintAndShade = 0
'        .Weight = xlThin
'    End With
'    With Selection.Borders(xlEdgeRight)
'        .LineStyle = xlContinuous
'        .ColorIndex = 0
'        .TintAndShade = 0
'        .Weight = xlThin
'    End With
'    With Selection.Borders(xlInsideVertical)
'        .LineStyle = xlContinuous
'        .ColorIndex = 0
'        .TintAndShade = 0
'        .Weight = xlThin
'    End With
'    With Selection.Borders(xlInsideHorizontal)
'        .LineStyle = xlContinuous
'        .ColorIndex = 0
'        .TintAndShade = 0
'        .Weight = xlThin
'    End With
'    Application.PrintCommunication = False
'    With ActiveSheet.PageSetup
'        .PrintTitleRows = ""
'        .PrintTitleColumns = ""
'    End With
'
'    Application.PrintCommunication = True
'    ActiveSheet.PageSetup.PrintArea = "$A$1:$AC$" & MaxRow + 1 + 5
'    Application.PrintCommunication = False
'    With ActiveSheet.PageSetup
'
'        .LeftHeader = "AIM実績"
'        .CenterHeader = ""
'        .RightHeader = "&D  印刷　"
'        .LeftFooter = ""
'        .CenterFooter = ""
'        .RightFooter = ""
'        .LeftMargin = Application.InchesToPoints(0)
'        .RightMargin = Application.InchesToPoints(0)
'        .TopMargin = Application.InchesToPoints(0.5)
'        .BottomMargin = Application.InchesToPoints(0.3)
'        .HeaderMargin = Application.InchesToPoints(0.3)
'        .FooterMargin = Application.InchesToPoints(0.3)
'        .Orientation = xlLandscape
'        .Draft = False
'        .PaperSize = xlPaperA4
'        .FirstPageNumber = xlAutomatic
'        .Order = xlDownThenOver
'        .FitToPagesWide = 1
'        .FitToPagesTall = 1
'        .PrintErrors = xlPrintErrorsDisplayed
'
'    End With
'    Application.PrintCommunication = True
'
'    Cells.RowHeight = 20
'
'    '表題設定
'    rows("1:1").RowHeight = 30
'    rows("1:1").HorizontalAlignment = xlCenter
'    rows("1:1").VerticalAlignment = xlCenter
'
'End Sub
Public Sub 帳票印刷設定()
Dim ws As Worksheet: Set ws = ActiveSheet
Dim EndRow As Long:  EndRow = ws.Cells(ws.rows.count, 1).End(xlUp).row
Dim i As Long
Dim a As Long, b As Long, c As Long
Dim D As Long, e As Long, f As Long
Dim o As Long, p As Long, q As Long, r As Long
Dim ss As Long, tt As Long, g As Long, h As Long
Dim FAtsu As Boolean, FHizumi As Boolean
Dim NAtsu As Boolean, NHizumi As Boolean
Dim Nhabasun As Boolean, Ntakesun As Boolean

Dim MAXtime As Single: MAXtime = Application.WorksheetFunction.Max(ws.Cells(2, 2), ws.Cells(EndRow, 3))
Dim MINtime As Single: MINtime = Application.WorksheetFunction.Min(ws.Cells(2, 2), ws.Cells(EndRow, 3))
Dim Time1 As Single:   Time1 = (MAXtime - MINtime) * 24 * 60

' 各種カウント
For i = 2 To EndRow
   Select Case ws.Cells(i, 28)
       Case "高精度", "製品"
           a = a + 1
       Case "中精度", "判定待ち"
           b = b + 1
           FAtsu = (ws.Cells(i, 30) = "M" Or ws.Cells(i, 31) = "M")
           FHizumi = (ws.Cells(i, 39) = "M" Or ws.Cells(i, 40) = "M" Or ws.Cells(i, 41) = "M")
           If FAtsu And FHizumi Then
               f = f + 1
           ElseIf FAtsu Then
               D = D + 1
           ElseIf FHizumi Then
               e = e + 1
           End If
       Case "廃棄", "不良"
           c = c + 1
           ' 不良原因分析
           NAtsu = (ws.Cells(i, 30) = "N" Or ws.Cells(i, 31) = "N")
           NHizumi = (ws.Cells(i, 39) = "N" Or ws.Cells(i, 40) = "N" Or ws.Cells(i, 41) = "N")
           Nhabasun = (ws.Cells(i, 33) = "N" Or ws.Cells(i, 34) = "N")
           Ntakesun = (ws.Cells(i, 35) = "N" Or ws.Cells(i, 36) = "N")
           If NAtsu And NHizumi Then
               q = q + 1
           ElseIf NAtsu Then
               o = o + 1
           ElseIf NHizumi Then
               p = p + 1
           ElseIf Nhabasun And Ntakesun Then
               g = g + 1
           ElseIf Nhabasun Then
               ss = ss + 1
           ElseIf Ntakesun Then
               tt = tt + 1
           End If
       Case "NG(ｽﾎﾟｯﾄ)", "スポット", "廃棄(ｽﾎﾟｯﾄ)"
           h = h + 1
           c = c + 1
   End Select
Next i

' 外観異常の算出
r = c - o - p - q - ss - tt - g - h '廃棄枚数から厚、寸法、歪NG枚数を引いた枚数が外観異常枚数

' ヘッダー分類の出力
If ws.Cells(2, 7) = "H162" Or ws.Cells(2, 7) = "H191" Or ws.Cells(2, 7) = "H241" Or ws.Cells(2, 7) = "H242" _
  Or UserForm1.OptionButton19 = True Then
   ws.Cells(EndRow + 3, 4) = "高精度":        ws.Cells(EndRow + 3, 5) = a: ws.Cells(EndRow + 3, 6) = "枚"
   ws.Cells(EndRow + 4, 4) = "中精度":        ws.Cells(EndRow + 4, 5) = b: ws.Cells(EndRow + 4, 6) = "枚"
Else
   ws.Cells(EndRow + 3, 4) = "製品":         ws.Cells(EndRow + 3, 5) = a: ws.Cells(EndRow + 3, 6) = "枚"
   ws.Cells(EndRow + 4, 4) = "判定待ち":     ws.Cells(EndRow + 4, 5) = b: ws.Cells(EndRow + 4, 6) = "枚"
End If
ws.Cells(EndRow + 5, 4) = "廃棄":             ws.Cells(EndRow + 5, 5) = c: ws.Cells(EndRow + 5, 6) = "枚"
' 出力
ws.Cells(EndRow + 9, 4) = "作業時間":         ws.Cells(EndRow + 9, 5) = Format(Time1, "0"): ws.Cells(EndRow + 9, 6) = "分"


ws.Cells(EndRow + 6, 4) = "板厚(minmax）":    ws.Cells(EndRow + 6, 5) = D:   ws.Cells(EndRow + 6, 6) = "枚"
ws.Cells(EndRow + 7, 4) = "歪（巾丈ゲージ）": ws.Cells(EndRow + 7, 5) = e:   ws.Cells(EndRow + 7, 6) = "枚"
ws.Cells(EndRow + 8, 4) = "厚＆歪":           ws.Cells(EndRow + 8, 5) = f:   ws.Cells(EndRow + 8, 6) = "枚"
ws.Cells(EndRow + 10, 4) = "厚公差外":        ws.Cells(EndRow + 10, 5) = o:  ws.Cells(EndRow + 10, 6) = "枚"
ws.Cells(EndRow + 11, 4) = "歪公差外":        ws.Cells(EndRow + 11, 5) = p:  ws.Cells(EndRow + 11, 6) = "枚"
ws.Cells(EndRow + 12, 4) = "厚＆歪公差外":    ws.Cells(EndRow + 12, 5) = q:  ws.Cells(EndRow + 12, 6) = "枚"
ws.Cells(EndRow + 13, 4) = "外観異常":        ws.Cells(EndRow + 13, 5) = r:  ws.Cells(EndRow + 13, 6) = "枚"

If r > 0 Then MsgBox "外観異常" & vbCrLf & "異常名称を記入してください", vbExclamation

ws.Cells(EndRow + 14, 4) = "巾寸法外れ":      ws.Cells(EndRow + 14, 5) = ss: ws.Cells(EndRow + 14, 6) = "枚"
ws.Cells(EndRow + 15, 4) = "丈寸法外れ":      ws.Cells(EndRow + 15, 5) = tt: ws.Cells(EndRow + 15, 6) = "枚"
ws.Cells(EndRow + 16, 4) = "巾丈寸法外れ":    ws.Cells(EndRow + 16, 5) = g:  ws.Cells(EndRow + 16, 6) = "枚"
ws.Cells(EndRow + 17, 4) = LOTINFO(15) & " " & LOTINFO(16)
ws.Cells(EndRow + 18, 4) = LOTINFO(2)

ws.Cells(1, 44) = LOTINFO(1)
ws.Cells(EndRow + 20, 4) = "廃棄(ｽﾎﾟｯﾄ)":     ws.Cells(EndRow + 20, 5) = h: ws.Cells(EndRow + 20, 6) = "枚"

' 印刷設定
Application.PrintCommunication = False
With ws
   .Range("A1").Select
   Range(Selection, Selection.End(xlToRight)).Select
   Range(Selection, Selection.End(xlDown)).Select
   With Selection.Borders
       .LineStyle = xlContinuous
       .Weight = xlThin
       .ColorIndex = 0
   End With

   .PageSetup.PrintArea = "$A$1:$AC$" & EndRow + 5
   With .PageSetup
      .orientation = xlLandscape
      .PaperSize = xlPaperA4
      .FitToPagesWide = 1
      .FitToPagesTall = 1
      .LeftHeader = "AIM実績"
      .RightHeader = "&D  印刷　"
      .TopMargin = Application.InchesToPoints(0.5)
      .BottomMargin = Application.InchesToPoints(0.3)
      .HeaderMargin = Application.InchesToPoints(0.3)
      .FooterMargin = Application.InchesToPoints(0.3)
      .PaperSize = xlPaperA4
      .FitToPagesWide = 1
      .FitToPagesTall = 1
   End With

   .Cells.RowHeight = 20
   .rows("1:1").RowHeight = 30
   .rows("1:1").HorizontalAlignment = xlCenter
   .rows("1:1").VerticalAlignment = xlCenter
End With
Application.PrintCommunication = True
End Sub

Public Sub ロットナンバー変更()
Sheets("帳票").Select

Dim EndRow As Long '最終行判断
Dim h As Integer  '高精度枚数
Dim m As Integer  '中精度枚数
Dim n As Integer  'NG枚数
Dim i As Integer  'カウンタ
Dim flag As Integer  'フラグ
Dim w As Integer 'ロットNO左から7桁目

EndRow = Cells(rows.count, 1).End(xlUp).row
'初期化
h = 0
m = 0
n = 0
flag = 0

'全数チェック****************************************
For i = 2 To EndRow
  If Cells(i, 28) = "高精度" Then
     h = h + 1
  ElseIf Cells(i, 28) = "中精度" Then
     m = m + 1
  ElseIf Cells(i, 28) = "廃棄" Then
     n = n + 1
  End If
Next i
'****************************************************
'2018.09.07　高精度のみ、中精度のみのときは51,52の子カードは消滅させて親の50で処理する
'フラグ作成******************************************
If m > 0 And n > 0 And h > 0 Then
  flag = 0 '高精度＆中精度＆NG
ElseIf m = 0 And n = 0 And h > 0 Then
  flag = 1 '高精度だけ**********************************
ElseIf h = 0 And n = 0 And m > 0 Then
  flag = 2 '中精度だけ**********************************
ElseIf h = 0 And m = 0 And n > 0 Then
  flag = 3 'NGだけ
ElseIf n = 0 And h > 0 And m > 0 Then
  flag = 4 '高精度＆中精度
ElseIf m = 0 And h > 0 And n > 0 Then
  flag = 5 '高精度＆NG**********************************
ElseIf h = 0 And m > 0 And n > 0 Then
  flag = 6 '中精度＆NG**********************************
End If
'****************************************************

For i = 2 To EndRow
If IsNumeric(Mid(Cells(i, 4), 8, 1)) = False Then
  Cells(i, 4) = Mid(Cells(i, 4), 1, 7) '左から8桁目は消す　ロット情報登録テスト材アルファベット
 
 If IsNumeric(Mid(Cells(i, 4), 1, 7)) = True Then '全てが数字のものは変えない　数字羅列テスト材
 ElseIf IsNumeric(Mid(Cells(i, 4), 3, 1)) = False Then '左から3番目がアルファベットのものは変えない　10,11,12月　数字羅列テスト材
 Else
 '左から6桁目が数字の時とそれ以外(ｱﾙﾌｧﾍﾞｯﾄ)で分ける
 '主に50ｼﾘｰｽﾞのとき========================================
    If IsNumeric(Mid(Cells(i, 4), 6, 2)) = True Then '下2桁が数字（50）
    
      If Cells(i, 28) = "高精度" Then 'Flag0,1,4,5
      
        If flag = 0 Then '高精度＆中精度＆NG
           Cells(i, 4) = Mid(Cells(i, 4), 1, 6) & "1"
        ElseIf flag = 1 Then '高精度だけ
           Cells(i, 4) = Mid(Cells(i, 4), 1, 6) & "1" 'Cells(i, 4) '50とする
        ElseIf flag = 4 Then '高精度＆中精度
           Cells(i, 4) = Mid(Cells(i, 4), 1, 6) & "1"
        ElseIf flag = 5 Then '高精度＆NG
           Cells(i, 4) = Mid(Cells(i, 4), 1, 6) & "1" 'Cells(i, 4) '50とする
        End If
       
      ElseIf Cells(i, 28) = "中精度" Then 'Flag0,2,4,6
      
        If flag = 0 Then '高精度＆中精度＆NG
           Cells(i, 4) = Mid(Cells(i, 4), 1, 6) & "2"
        ElseIf flag = 2 Then '中精度だけ
           Cells(i, 4) = Mid(Cells(i, 4), 1, 6) & "2" 'Cells(i, 4)  '50とする
        ElseIf flag = 4 Then '高精度＆中精度
           Cells(i, 4) = Mid(Cells(i, 4), 1, 6) & "2"
        ElseIf flag = 6 Then '中精度＆NG
           Cells(i, 4) = Mid(Cells(i, 4), 1, 6) & "2" 'Cells(i, 4)  '50とする
        End If
        
      ElseIf Cells(i, 28) = "廃棄" Then 'NG Flag0,3,5,6
      
       If flag = 5 Then  '高精度&NG
           Cells(i, 4) = Mid(Cells(i, 4), 1, 6) & "1" 'Cells(i, 4)  '50とする
       ElseIf flag = 3 Then 'NGだけ
           Cells(i, 4) = Mid(Cells(i, 4), 1, 7) '***********************************NO変更なしで処理
       ElseIf flag = 6 Then  '中精度＆NG
           Cells(i, 4) = Mid(Cells(i, 4), 1, 6) & "2" 'Cells(i, 4) '50とする
       ElseIf flag = 0 Then '高精度＆中精度＆NG
           Cells(i, 4) = Mid(Cells(i, 4), 1, 6) & "2"
       End If
       
      End If
    End If
 '主にA0ｼﾘｰｽﾞのとき========================================
           x = Mid(Cells(i, 4), 7, 1) '左から7桁目
    If IsNumeric(Mid(Cells(i, 4), 6, 2)) = False Then
    
      If Cells(i, 28) = "高精度" Then  'Flag1,4,5
       Cells(i, 4) = Mid(Cells(i, 4), 1, 6) & x
      ElseIf Cells(i, 28) = "中精度" Then 'Flag0,2,4,6
        If flag = 0 Then '高精度＆中精度＆NG
           Cells(i, 4) = Mid(Cells(i, 4), 1, 6) & x + 1
        ElseIf flag = 2 Then '中精度だけ
           Cells(i, 4) = Mid(Cells(i, 4), 1, 6) & x
        ElseIf flag = 4 Then '高精度＆中精度
           Cells(i, 4) = Mid(Cells(i, 4), 1, 6) & x + 1
        ElseIf flag = 6 Then '中精度＆NG
           Cells(i, 4) = Mid(Cells(i, 4), 1, 6) & x
        End If
      ElseIf Cells(i, 28) = "廃棄" Then 'NG Flag0,3,5,6
       If flag = 3 Then 'NGだけ
           Cells(i, 4) = Mid(Cells(i, 4), 1, 6) & x
       ElseIf flag = 5 Then  '高精度&NG
           Cells(i, 4) = Mid(Cells(i, 4), 1, 6) & x
       ElseIf flag = 6 Then  '中精度＆NG
           Cells(i, 4) = Mid(Cells(i, 4), 1, 6) & x
       ElseIf flag = 0 Then '高精度＆中精度＆NG
           Cells(i, 4) = Mid(Cells(i, 4), 1, 6) & x + 1
       End If
      End If
     End If
     
  End If
ElseIf IsNumeric(Mid(Cells(i, 4), 8, 1)) = True Then
  MsgBox "8桁目に数字があります"
  Cells(i, 4) = Mid(Cells(i, 4), 1, 7) '左から8桁目は消す　8桁のロット番号はありえない
End If
Next i
End Sub
Sub 並び替え()
'高精度　中精度　廃棄　製品　判定待ち　不良　アイウエオ順並べ替え
    ActiveWorkbook.Worksheets("帳票").Sort.SortFields.Clear
    ActiveWorkbook.Worksheets("帳票").Sort.SortFields.Add Key:=Range("AB2:AB79"), _
        SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
    With ActiveWorkbook.Worksheets("帳票").Sort
        .SetRange Range("A1:AQ79") '表面欠陥判定までの範囲を並べ替える
        .Header = xlYes
        .MatchCase = False
        .orientation = xlTopToBottom
        .SortMethod = xlPinYin
        .Apply
    End With

End Sub

'Sub 再カウント()
'
'    Dim endRow As Long
'    Dim i As Integer 'カウンタ
'    Dim a As Integer '高精度枚数カウンタ
'    Dim b As Integer '中精度枚数カウンタ
'    Dim c As Integer '廃棄枚数カウンタ
'    Dim MAXtime As Single
'    Dim MINtime As Single
'    Dim Time1 As Single  '作業時間算出用
'    Dim FAtsu As Boolean
'    Dim FHizumi As Boolean
'    Dim d As Integer '板厚(min/max）
'    Dim e As Integer '歪（巾、丈、ゲージ）
'    Dim f As Integer '板厚＆歪
'    Dim NAtsu As Boolean
'    Dim NHizumi As Boolean
'    Dim Nhabasun As Boolean
'    Dim Ntakesun As Boolean
'    Dim o As Integer '板厚公差外
'    Dim p As Integer '歪公差外
'    Dim q As Integer '板厚＆歪公差外
'    Dim R As Integer '外観異常
'    Dim ss As Integer '巾寸法外れ
'    Dim tt As Integer '丈寸法外れ
'    Dim g As Integer '巾丈寸法外れ
'    Dim h As Integer  'スポットカウンタ
'
'    '初期値セット
'    a = 0
'    b = 0
'    c = 0
'    d = 0
'    e = 0
'    f = 0
'    o = 0
'    p = 0
'    q = 0
'    R = 0
'    ss = 0
'    tt = 0
'    g = 0
'    h = 0
'
'
'    endRow = Cells(rows.Count, 1).End(xlUp).row
'    MAXtime = Application.WorksheetFunction.Max(Cells(2, 2), Cells(endRow, 3))
'    MINtime = Application.WorksheetFunction.Min(Cells(2, 2), Cells(endRow, 3))
'    Time1 = (MAXtime - MINtime) * 24 * 60
'
' For i = 2 To endRow
''*********************************************高精度カウント
'  If Cells(i, 28) = "高精度" Then
'      a = a + 1
'  ElseIf Cells(i, 28) = "製品" Then
'      a = a + 1
''*********************************************中精度カウント
'  ElseIf Cells(i, 28) = "中精度" Or Cells(i, 28) = "判定待ち" Then
'      b = b + 1
''***********************************Mのカウント　中精度公差内
'      FAtsu = False
'      FHizumi = False
'     If Cells(i, 30) = "M" Or Cells(i, 31) = "M" Then
'         FAtsu = True
'     End If
'     If Cells(i, 39) = "M" Or Cells(i, 40) = "M" Or Cells(i, 41) = "M" Then
'          FHizumi = True
'     End If
'     If FAtsu And FHizumi Then '板厚＆歪
'           f = f + 1
'      ElseIf FAtsu Then '板厚(min/max）
'           d = d + 1
'      ElseIf FHizumi Then '歪公差外
'           e = e + 1
'      End If
''*********************************************廃棄カウント　高精度材
'  ElseIf Cells(i, 28) = "廃棄" Then
'      c = c + 1
'      'ElseIf Cells(i, 28) = "不良" Then
'      'c = c + 1
''*********************************************Nのカウント　公差外不良
'      NAtsu = False
'      NHizumi = False
'      Nhabasun = False
'      Ntakesun = False
'     If Cells(i, 30) = "N" Or Cells(i, 31) = "N" Then
'          NAtsu = True
'     End If
'     If Cells(i, 39) = "N" Or Cells(i, 40) = "N" Or Cells(i, 41) = "N" Then
'          NHizumi = True
'     End If
'     If Cells(i, 33) = "N" Or Cells(i, 34) = "N" Then
'          Nhabasun = True
'     End If
'     If Cells(i, 35) = "N" Or Cells(i, 36) = "N" Then
'         Ntakesun = True
'     End If
'     If NAtsu And NHizumi Then '板厚＆歪公差外
'           q = q + 1
'     ElseIf NAtsu Then '板厚公差外
'           o = o + 1
'     ElseIf NHizumi Then '歪公差外
'            p = p + 1
'
'     ElseIf Nhabasun And Ntakesun Then '巾＆丈寸法外れ
'           g = g + 1
'     ElseIf Nhabasun Then '巾寸法外れ
'           ss = ss + 1
'     ElseIf Ntakesun Then '丈寸法外れ
'           tt = tt + 1
'     End If
''********************************************　不良カウント　一般材
'  ElseIf Cells(i, 28) = "不良" Then
'      c = c + 1
''********************************************　一般材で不良　MのカウントM規格
'      NAtsu = False
'      NHizumi = False
'      Nhabasun = False
'      Ntakesun = False
'    If Cells(i, 30) = "N" Or Cells(i, 31) = "N" Or Cells(i, 30) = "M" Or Cells(i, 31) = "M" Then
'          NAtsu = True
'    End If
'    If Cells(i, 39) = "N" Or Cells(i, 40) = "N" Or Cells(i, 41) = "N" Or Cells(i, 39) = "M" Or Cells(i, 40) = "M" Or Cells(i, 41) = "M" Then
'          NHizumi = True
'    End If
'    If Cells(i, 33) = "N" Or Cells(i, 34) = "N" Then
'          Nhabasun = True
'    End If
'    If Cells(i, 35) = "N" Or Cells(i, 36) = "N" Then
'         Ntakesun = True
'    End If
'    If NAtsu And NHizumi Then '板厚＆歪公差外
'           q = q + 1
'    ElseIf NAtsu Then '板厚公差外
'           o = o + 1
'    ElseIf NHizumi Then '歪公差外
'           p = p + 1
'    ElseIf Nhabasun And Ntakesun Then '巾＆丈寸法外れ
'           g = g + 1
'    ElseIf Nhabasun Then '巾寸法外れ
'           ss = ss + 1
'    ElseIf Ntakesun Then '丈寸法外れ
'           tt = tt + 1
'    End If
''*************************************************　スポットカウント
'  ElseIf Cells(i, 28) = "NG(ｽﾎﾟｯﾄ)" Or Cells(i, 28) = "スポット" Or Cells(i, 28) = "廃棄(ｽﾎﾟｯﾄ)" Then
'    h = h + 1
'    c = c + 1
'  End If
'Next i
'
'    '厚　歪 巾　丈　以外の不良
'      R = c - o - p - q - ss - tt - g - h
'
' Columns("D:AA").Font.Color = RGB(0, 0, 0) '**********************************色消し
'
''***********************
''2025.4.10_JIS高精度追加
'  If Cells(2, 7) = "H162" Or Cells(2, 7) = "H191" Or Cells(2, 7) = "H241" Or Cells(2, 7) = "H242" Or UserForm1.OptionButton19 = True Then      '高精度品の場合
'   Cells(endRow + 3, 4) = "高精度"
'   Cells(endRow + 4, 4) = "中精度"
'    Cells(endRow + 4, 4).Font.Color = RGB(150, 100, 0)
'   Cells(endRow + 4, 6) = "枚"
'  Else
'   Cells(endRow + 3, 4) = "製品" '高精度以外の場合
'   Cells(endRow + 4, 4) = "判定待ち"
'    Cells(endRow + 4, 4).Font.Color = RGB(150, 100, 0)
'   Cells(endRow + 4, 6) = "枚"
'  End If
''***********************
'
'    Cells(endRow + 9, 4) = "作業時間"
'    Cells(endRow + 9, 5) = Format(Time1, "0")
'    Cells(endRow + 9, 6) = "分"
'    'Cells(EndRow + 3, 4) = "高精度"
'    Cells(endRow + 3, 5) = a
'    Cells(endRow + 3, 6) = "枚"
'    'Cells(EndRow + 4, 4) = "中精度"
'    Cells(endRow + 4, 5) = b
'    'Cells(EndRow + 4, 6) = "枚"
'    Cells(endRow + 5, 4) = "廃棄"
'    Cells(endRow + 5, 4).Font.Color = RGB(200, 0, 0)
'    Cells(endRow + 5, 5) = c
'    Cells(endRow + 5, 6) = "枚"
'
'    Cells(endRow + 6, 4) = "板厚(minmax）"
'    Cells(endRow + 6, 5) = d
'    Cells(endRow + 6, 6) = "枚"
'    Cells(endRow + 6, 4).Font.Color = RGB(150, 100, 0)
'    Cells(endRow + 7, 4) = "歪（巾丈ゲージ）"
'    Cells(endRow + 7, 5) = e
'    Cells(endRow + 7, 6) = "枚"
'    Cells(endRow + 7, 4).Font.Color = RGB(150, 100, 0)
'    Cells(endRow + 8, 4) = "厚＆歪"
'    Cells(endRow + 8, 5) = f
'    Cells(endRow + 8, 6) = "枚"
'    Cells(endRow + 8, 4).Font.Color = RGB(150, 100, 0)
'    Cells(endRow + 10, 4) = "厚公差外"
'    Cells(endRow + 10, 5) = o
'    Cells(endRow + 10, 6) = "枚"
'    Cells(endRow + 10, 4).Font.Color = RGB(200, 0, 0)
'    Cells(endRow + 11, 4) = "歪公差外"
'    Cells(endRow + 11, 5) = p
'    Cells(endRow + 11, 6) = "枚"
'    Cells(endRow + 11, 4).Font.Color = RGB(200, 0, 0)
'    Cells(endRow + 12, 4) = "厚＆歪公差外"
'    Cells(endRow + 12, 5) = q
'    Cells(endRow + 12, 6) = "枚"
'    Cells(endRow + 12, 4).Font.Color = RGB(200, 0, 0)
'    Cells(endRow + 13, 4) = "外観異常"
'    Cells(endRow + 13, 5) = R
'    Cells(endRow + 13, 6) = "枚"
'    Cells(endRow + 13, 4).Font.Color = RGB(200, 0, 0)
'    Cells(endRow + 14, 4) = "巾寸法外れ"
'    Cells(endRow + 14, 5) = ss
'    Cells(endRow + 14, 6) = "枚"
'    Cells(endRow + 14, 4).Font.Color = RGB(200, 0, 0)
'    Cells(endRow + 15, 4) = "丈寸法外れ"
'    Cells(endRow + 15, 5) = tt
'    Cells(endRow + 15, 6) = "枚"
'    Cells(endRow + 15, 4).Font.Color = RGB(200, 0, 0)
'    Cells(endRow + 16, 4) = "巾丈寸法外れ"
'    Cells(endRow + 16, 5) = g
'    Cells(endRow + 16, 6) = "枚"
'    Cells(endRow + 16, 4).Font.Color = RGB(200, 0, 0)
'    Cells(endRow + 20, 4) = "廃棄(ｽﾎﾟｯﾄ)"
'    Cells(endRow + 20, 5) = h
'    Cells(endRow + 20, 6) = "枚"
'    'Cells(EndRow + 17, 4) = LOTINFO(15) & " " & " " & LOTINFO(16)
'    'Cells(EndRow + 18, 4) = LOTINFO(2)
'    'Cells(1, 44) = LOTINFO(2)
'
'   Call 外観異常 '==============================================================================
'   Call 歪値修正
'
'   Cells(endRow + 3, 4).Font.Size = 10
'   Cells(endRow + 4, 4).Font.Size = 10
'   Cells(endRow + 5, 4).Font.Size = 10
'   Cells(endRow + 6, 4).Font.Size = 10
'   Cells(endRow + 7, 4).Font.Size = 10
'   Cells(endRow + 8, 4).Font.Size = 10
'   Cells(endRow + 9, 4).Font.Size = 10
'   Cells(endRow + 10, 4).Font.Size = 10
'   Cells(endRow + 11, 4).Font.Size = 10
'   Cells(endRow + 12, 4).Font.Size = 10
'   Cells(endRow + 13, 4).Font.Size = 10
'   Cells(endRow + 14, 4).Font.Size = 10
'   Cells(endRow + 15, 4).Font.Size = 10
'   Cells(endRow + 16, 4).Font.Size = 10
'   Cells(endRow + 17, 4).Font.Size = 10
'   Cells(endRow + 18, 4).Font.Size = 10
'   Cells(endRow + 20, 4).Font.Size = 10
'   Cells(endRow + 3, 6).Font.Size = 10
'   Cells(endRow + 4, 6).Font.Size = 10
'   Cells(endRow + 5, 6).Font.Size = 10
'   Cells(endRow + 6, 6).Font.Size = 10
'   Cells(endRow + 7, 6).Font.Size = 10
'   Cells(endRow + 8, 6).Font.Size = 10
'   Cells(endRow + 9, 6).Font.Size = 10
'   Cells(endRow + 10, 6).Font.Size = 10
'   Cells(endRow + 11, 6).Font.Size = 10
'   Cells(endRow + 12, 6).Font.Size = 10
'   Cells(endRow + 13, 6).Font.Size = 10
'   Cells(endRow + 14, 6).Font.Size = 10
'   Cells(endRow + 15, 6).Font.Size = 10
'   Cells(endRow + 16, 6).Font.Size = 10
'   Cells(endRow + 17, 6).Font.Size = 10
'   Cells(endRow + 18, 6).Font.Size = 10
'   Cells(endRow + 19, 6).Font.Size = 10
'   Cells(endRow + 20, 6).Font.Size = 10
'
'
'   Columns("D:D").EntireColumn.AutoFit
' '*************************
' Application.ScreenUpdating = False
'
'    With ActiveSheet.PageSetup
'        .PrintTitleRows = ""
'        .PrintTitleColumns = ""
'    End With
'    Application.PrintCommunication = True
'    ActiveSheet.PageSetup.PrintArea = "$B$2:$AC$45"
'    Application.PrintCommunication = False
'    With ActiveSheet.PageSetup
'        .LeftHeader = "AIM実績"
'        .CenterHeader = ""
'        .RightHeader = "&D  印刷　"
'        .LeftFooter = ""
'        .CenterFooter = ""
'        .RightFooter = ""
'        .LeftMargin = Application.InchesToPoints(0)
'        .RightMargin = Application.InchesToPoints(0)
'        .TopMargin = Application.InchesToPoints(0.5)
'        .BottomMargin = Application.InchesToPoints(0.3)
'        .HeaderMargin = Application.InchesToPoints(0.3)
'        .FooterMargin = Application.InchesToPoints(0.3)
'        .Orientation = xlLandscape
'        .Draft = False
'        .PaperSize = xlPaperA4
'        .FirstPageNumber = xlAutomatic
'        .Order = xlDownThenOver
'        .FitToPagesWide = 1
'        .FitToPagesTall = 1
'        .PrintErrors = xlPrintErrorsDisplayed
'    End With
'    Application.PrintCommunication = True
'  '******************************************************
'       LastRow = Range("A:AB").End(xlDown).row
'
'  Application.PrintCommunication = True
'  ActiveSheet.PageSetup.PrintArea = "$A$1:$AC$" & LastRow + 5
'  Application.PrintCommunication = False
'  With ActiveSheet.PageSetup
'    Cells.RowHeight = 20
'    '表題設定
'    rows("1:1").RowHeight = 30
'    rows("1:1").HorizontalAlignment = xlCenter
'    rows("1:1").VerticalAlignment = xlCenter
'  End With
'  Call 抜取り検査
'  Call 時間
'  Call 必要量確保
'End Sub
' 再カウント処理の整理版
Public Sub 再カウント()
Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets("帳票")
Dim EndRow As Long: EndRow = ws.Cells(ws.rows.count, 1).End(xlUp).row
Application.ScreenUpdating = False

Dim Time1 As Single:      Time1 = CalcWorkingTime(ws, EndRow) '時間計算
Dim Counts As Dictionary: Set Counts = InitializeCounts() 'Dictセット

Call CountAllRows(ws, EndRow, Counts) '枚数カウント
Call OutputCounts(ws, EndRow, Time1, Counts) '文字ラベル

Call FormatOutput(ws, EndRow) 'フォント
Call SetupPage(ws, EndRow) '印刷設定

Call 外観異常(ws, EndRow)
Call 歪値修正(ws, EndRow)
Call 抜取り検査(ws, EndRow)
Call 時間
Call 必要量確保(ws, EndRow)

Set Counts = Nothing 'お決まり
Application.ScreenUpdating = True
End Sub
Public Sub 必要量確保(ws As Worksheet, EndRow As Long)
'===============================帳票出力と再カウントにcall
Dim i As Long: i = 0  'カウンタ
Dim a As Long: a = 0 '中精度枚数カウンタ

For i = 2 To EndRow
'*********************************************中精度カウント　高精度公差で中精度に運搬したものをカウント
    If ws.Cells(i, 28) = "中精度" And ws.Cells(i, 30) = "H" And ws.Cells(i, 31) = "H" And ws.Cells(i, 39) = "H" And ws.Cells(i, 40) = "H" And ws.Cells(i, 41) = "H" Then  '・厚、minmax・歪、巾丈ゲージが高精度のとき
      a = a + 1
    ElseIf ws.Cells(i, 28) = "中精度" And ws.Cells(i, 30) = "H" And ws.Cells(i, 31) = "H" And ws.Cells(i, 39) = "" And ws.Cells(i, 40) = "" And ws.Cells(i, 41) = "" Then   '・厚、minmax高精度、歪検査を行っていない場合
      a = a + 1
    End If

    ws.Cells(EndRow + 21, 4) = "確保後検査"
    ws.Cells(EndRow + 21, 5) = a
    ws.Cells(EndRow + 21, 6) = "枚"
    ws.Cells(EndRow + 21, 4).Font.Size = 10
    ws.Cells(EndRow + 21, 6).Font.Size = 10
Next i
End Sub
Public Sub 抜取り検査(ws As Worksheet, EndRow As Long)
'***************************UserForm1CommandButton15_帳票出力と再カウントにcall
Dim a As Integer
Dim b As Integer: a = 0
Dim i As Integer: b = 0 'カウンタ

For i = 2 To EndRow
  If ws.Cells(i, 28) = "廃棄" Or ws.Cells(i, 28) = "不良" Or ws.Cells(i, 28) = "ｽﾎﾟｯﾄ" Or ws.Cells(i, 28) = "廃棄(ｽﾎﾟｯﾄ)" Or ws.Cells(i, 28) = "スポット" Then
  Else
    If ws.Cells(i, 22) = "" Then '不良ではなく歪検査を行っていないもの
    a = a + 1
    End If
  End If
Next i
ws.Cells(EndRow + 19, 4) = "抜取り検査": ws.Cells(EndRow + 19, 5) = a: ws.Cells(EndRow + 19, 6) = "枚"
ws.Cells(EndRow + 19, 4).Font.Size = 10
ws.Cells(EndRow + 19, 6).Font.Size = 10
End Sub
Public Sub 歪値修正(ws As Worksheet, EndRow As Long)
 '===============================帳票出力,再カウントにcall
Dim i As Long: i = 0 'カウンタ
Dim a As Long: a = 0  '中精度枚数カウンタ
Dim flag As Boolean: flag = False

For i = 2 To EndRow
   If ws.Cells(i, 22) >= 5 Then '*********************************************巾歪の値が5を超えるもの（ピッキングがずれてレーザーが外れたもの）
        If MsgBox(ws.Cells(i, 1) & "枚目" & "の巾歪値が" & (ws.Cells(i, 22)) & "あります" & Chr(10) & "歪の測定結果はピッキングのずれによるものですか？", vbYesNo) = vbYes Then
            If ws.Cells(i, 22) <> "" Then '数字があるもの
            score1 = InputBox((ws.Cells(i, 1)) & "枚目" & "　" & "正値入力")
                If score1 = "" Or score1 = " " Then 'そのままokクリック
                ElseIf score1 <> "" Or score1 <> " " Then '正値を入力した場合
                ws.Cells(i, 22) = score1
                    If ws.Cells(i, 28) = "中精度" Then '*********************************************判定結果書き換え
                       ws.Cells(i, 39) = "M"
                    ElseIf ws.Cells(i, 28) = "高精度" Then
                       ws.Cells(i, 39) = "H"
                    End If
                End If
            ElseIf IsEmpty(score1) Then 'キャンセルクリック
            End If
        End If
   End If
Next i
For i = 2 To EndRow
   If ws.Cells(i, 23) >= 5 Then '*********************************************丈歪の値が5を超えるもの（ピッキングがずれてレーザーが外れたもの）
        If MsgBox(ws.Cells(i, 1) & "枚目" & "の丈歪値が" & (ws.Cells(i, 23)) & "あります" & Chr(10) & "歪の測定結果はピッキングのずれによるものですか？", vbYesNo) = vbYes Then
            If ws.Cells(i, 23) <> "" Then '数字があるもの
            score1 = InputBox((ws.Cells(i, 1)) & "枚目" & "　" & "正値入力")
                If score1 = "" Or score1 = " " Then 'そのままokクリック
                ElseIf score1 <> "" Or score1 <> " " Then '正値を入力した場合
                ws.Cells(i, 23) = score1
                    If ws.Cells(i, 28) = "中精度" Then '*********************************************判定結果書き換え
                       ws.Cells(i, 40) = "M"
                    ElseIf ws.Cells(i, 28) = "高精度" Then
                       ws.Cells(i, 40) = "H"
                    End If
                End If
            ElseIf IsEmpty(score1) Then 'キャンセルクリック
            End If
        End If
   End If
Next i
End Sub
Public Sub 外観異常(ws As Worksheet, EndRow As Long) '帳票に外観異常発生時に書き込む
'===============================再カウントにcall
For i = 2 To EndRow
  If ws.Cells(i, 28) = "廃棄" Or ws.Cells(i, 28) = "不良" Then ' <> "N" NGカウント　厚寸法歪に異常がなく廃棄したもの
    If ws.Cells(i, 25) = "" Or ws.Cells(i, 25) = " " Or ws.Cells(i, 25) = False Then '空白の時だけインプットボックスを表示する
      If ws.Cells(i, 30) <> "N" And ws.Cells(i, 31) <> "N" And ws.Cells(i, 33) <> "N" And ws.Cells(i, 34) <> "N" And ws.Cells(i, 35) <> "N" And ws.Cells(i, 36) <> "N" And ws.Cells(i, 39) <> "N" And ws.Cells(i, 40) <> "N" And ws.Cells(i, 41) <> "N" Then '公差外で捨てていないもの
        score1 = InputBox((ws.Cells(i, 1)) & "枚目" & "　" & "外観異常名入力")
        ws.Cells(i, 25) = score1
      ElseIf IsEmpty(score1) Then 'キャンセルクリック
      ElseIf score1 = "" Then 'そのままokクリック
      End If
    End If
  End If
Next i
End Sub
'時間計算
Private Function CalcWorkingTime(ws As Worksheet, EndRow As Long) As Single
Dim MAXtime As Single, MINtime As Single
MAXtime = Application.WorksheetFunction.Max(ws.Cells(2, 2), ws.Cells(EndRow, 3))
MINtime = Application.WorksheetFunction.Min(ws.Cells(2, 2), ws.Cells(EndRow, 3))
CalcWorkingTime = (MAXtime - MINtime) * 24 * 60
End Function
'Dictセット
Private Function InitializeCounts() As Dictionary
Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
Dim keys: keys = Array("a", "b", "c", "d", "e", "f", "o", "p", "q", "R", "ss", "tt", "g", "h")
Dim k
For Each k In keys
    dict(k) = 0
Next
Set InitializeCounts = dict
End Function
'枚数カウント
Private Sub CountAllRows(ws As Worksheet, EndRow As Long, Counts As Dictionary)
Dim i As Long
For i = 2 To EndRow
    Dim val28 As String: val28 = ws.Cells(i, 28).Value
    Select Case val28
        Case "高精度", "製品"
            Counts("a") = Counts("a") + 1
        Case "中精度", "判定待ち":
            Counts("b") = Counts("b") + 1
            Call CountM判定(ws, i, Counts)
        Case "廃棄":
            Counts("c") = Counts("c") + 1
            Call CountN判定(ws, i, Counts)
        Case "不良":
            Counts("c") = Counts("c") + 1
            Call CountN判定(ws, i, Counts, True)
        Case "NG(ｽﾎﾟｯﾄ)", "スポット", "廃棄(ｽﾎﾟｯﾄ)":
            Counts("h") = Counts("h") + 1
            Counts("c") = Counts("c") + 1
    End Select
Next i
Counts("R") = Counts("c") - Counts("o") - Counts("p") - Counts("q") - Counts("ss") - Counts("tt") - Counts("g") - Counts("h")
End Sub

Private Sub CountM判定(ws As Worksheet, i As Long, Counts As Dictionary)
Dim FAtsu As Boolean:   FAtsu = (ws.Cells(i, 30) = "M" Or ws.Cells(i, 31) = "M")
Dim FHizumi As Boolean: FHizumi = (ws.Cells(i, 39) = "M" Or ws.Cells(i, 40) = "M" Or ws.Cells(i, 41) = "M")

If FAtsu And FHizumi Then
    Counts("f") = Counts("f") + 1
ElseIf FAtsu Then
    Counts("d") = Counts("d") + 1
ElseIf FHizumi Then
    Counts("e") = Counts("e") + 1
End If
End Sub

Private Sub CountN判定(ws As Worksheet, i As Long, Counts As Dictionary, Optional checkM As Boolean = False)
Dim NAtsu As Boolean:    NAtsu = IsNInCols(ws, i, 30, 31) '板厚
Dim NHizumi As Boolean:  NHizumi = IsNInCols(ws, i, 39, 40, 41) '歪
Dim Nhabasun As Boolean: Nhabasun = IsNInCols(ws, i, 33, 34) '巾寸法
Dim Ntakesun As Boolean: Ntakesun = IsNInCols(ws, i, 35, 36) '丈寸法

If NAtsu And NHizumi Then
    Counts("q") = Counts("q") + 1
ElseIf NAtsu Then
    Counts("o") = Counts("o") + 1
ElseIf NHizumi Then
    Counts("p") = Counts("p") + 1
ElseIf Nhabasun And Ntakesun Then
    Counts("g") = Counts("g") + 1
ElseIf Nhabasun Then
    Counts("ss") = Counts("ss") + 1
ElseIf Ntakesun Then
    Counts("tt") = Counts("tt") + 1
End If
End Sub

Private Function IsN(ws As Worksheet, i As Long, col1 As Long, col2 As Long) As Boolean
IsN = (ws.Cells(i, col1) = "N" Or ws.Cells(i, col2) = "N")
End Function
Private Function IsNOrM(ws As Worksheet, i As Long, checkM As Boolean, ParamArray cols() As Variant) As Boolean 'いらないかも
Dim c As Variant
For Each c In cols
  If ws.Cells(i, c) = "N" Or (checkM And ws.Cells(i, c) = "M") Then
      IsNOrM = True
      Exit Function
  End If
Next
IsNOrM = False
End Function
Private Function IsNInCols(ws As Worksheet, i As Long, ParamArray cols() As Variant) As Boolean
'ParamArray 呼び出し時に任意の個数の引数を渡せる
'cols()　配列受け取り
Dim c As Variant
For Each c In cols
  If ws.Cells(i, c) = "N" Then
      IsNInCols = True
      Exit Function
  End If
Next
IsNInCols = False
End Function

'文字ラベル
Private Sub OutputCounts(ws As Worksheet, EndRow As Long, Time1 As Single, Counts As Dictionary)
ws.Columns("D:AA").Font.Color = RGB(0, 0, 0)

If ws.Cells(2, 7) = "H162" Or ws.Cells(2, 7) = "H191" Or ws.Cells(2, 7) = "H241" Or ws.Cells(2, 7) = "H242" Or UserForm1.OptionButton19 = True Then
    ws.Cells(EndRow + 3, 4) = "高精度"
    ws.Cells(EndRow + 4, 4) = "中精度"
Else
    ws.Cells(EndRow + 3, 4) = "製品"
    ws.Cells(EndRow + 4, 4) = "判定待ち"
End If
ws.Cells(EndRow + 4, 4).Font.Color = RGB(150, 100, 0)
ws.Cells(EndRow + 4, 6) = "枚"

ws.Cells(EndRow + 3, 5) = Counts("a")
ws.Cells(EndRow + 3, 6) = "枚"
ws.Cells(EndRow + 5, 4) = "廃棄":        ws.Cells(EndRow + 5, 4).Font.Color = RGB(200, 0, 0)
ws.Cells(EndRow + 5, 5) = Counts("c"):   ws.Cells(EndRow + 5, 6) = "枚"

Dim labels, keys, i As Long
labels = Array("板厚(minmax）", "歪（巾丈ゲージ）", "厚＆歪", "厚公差外", "歪公差外", "厚＆歪公差外", _
              "外観異常", "巾寸法外れ", "丈寸法外れ", "巾丈寸法外れ")
keys = Array("d", "e", "f", "o", "p", "q", "R", "ss", "tt", "g")

For i = 0 To 2
  ws.Cells(EndRow + 6 + i, 4) = labels(i)
  ws.Cells(EndRow + 6 + i, 5) = Counts(keys(i))
  ws.Cells(EndRow + 6 + i, 6) = "枚"
Next
'作業時間スキップ
For i = 3 To UBound(labels)
  ws.Cells(EndRow + 7 + i, 4) = labels(i)
  ws.Cells(EndRow + 7 + i, 5) = Counts(keys(i))
  ws.Cells(EndRow + 7 + i, 6) = "枚"
Next
    
For i = 0 To 3
  ws.Cells(EndRow + 6 + i, 4).Font.Color = RGB(150, 100, 0)
Next
For i = 0 To 6
  ws.Cells(EndRow + 10 + i, 4).Font.Color = RGB(150, 0, 0)
Next

ws.Cells(EndRow + 9, 4) = "作業時間"
ws.Cells(EndRow + 9, 5) = Format(Time1, "0")
ws.Cells(EndRow + 9, 6) = "分"
ws.Cells(EndRow + 9, 4).Font.Color = RGB(0, 0, 0)

ws.Cells(EndRow + 20, 4) = "廃棄(ｽﾎﾟｯﾄ)"
ws.Cells(EndRow + 20, 5) = Counts("h")
ws.Cells(EndRow + 20, 6) = "枚"
End Sub
'フォント
Private Sub FormatOutput(ws As Worksheet, EndRow As Long)
Dim r As Long
For r = 3 To 20
    ws.Cells(EndRow + r, 4).Font.Size = 10
    ws.Cells(EndRow + r, 6).Font.Size = 10
Next
ws.Columns("D:D").EntireColumn.AutoFit
End Sub
'印刷設定
Private Sub SetupPage(ws As Worksheet, EndRow As Long)
With ws.PageSetup
    .PrintTitleRows = ""
    .PrintTitleColumns = ""
    .LeftHeader = "AIM実績"
    .RightHeader = "&D  印刷"
    .LeftMargin = Application.InchesToPoints(0)
    .RightMargin = Application.InchesToPoints(0)
    .TopMargin = Application.InchesToPoints(0.5)
    .BottomMargin = Application.InchesToPoints(0.3)
    .HeaderMargin = Application.InchesToPoints(0.3)
    .FooterMargin = Application.InchesToPoints(0.3)
    .orientation = xlLandscape
    .PaperSize = xlPaperA4
    .FitToPagesWide = 1
    .FitToPagesTall = 1
End With

LastRow = UR(ws, 1)
ws.PageSetup.PrintArea = "$A$1:$AC$" & LastRow + 5

ws.rows("1:1").RowHeight = 30
ws.rows("1:1").HorizontalAlignment = xlCenter
ws.rows("1:1").VerticalAlignment = xlCenter
End Sub

Public Sub 時間()
Dim ws As Worksheet:             Set ws = ThisWorkbook.Sheets("帳票")

Dim currentDate As String:        currentDate = Format(Date, "yyyy/mm/dd")
Dim nightShiftBaseDate As String: nightShiftBaseDate = Format(DateAdd("d", -1, Date), "yyyy/mm/dd")

' 区切り時間設定
If Hour(Time) >= 0 And Hour(Time) <= 7 Then
  SetTimeRanges ws, nightShiftBaseDate
Else
  SetTimeRanges ws, currentDate
End If

' 書式整形
CopyTimeAndDateFormats ws

' 夜勤日付処理
AdjustNightShiftDates ws
End Sub

Private Sub SetTimeRanges(ws As Worksheet, baseDate As String)
' 時間帯設定（上段）
Dim timesUpper As Variant: timesUpper = Array("7:00", "18:59", "19:00", "22:50", "0:00", "7:00", "23:59", "14:59")

Dim i As Long
For i = 0 To UBound(timesUpper)
  ws.Cells(1, 45 + i).Value = baseDate & " " & timesUpper(i)
Next i

' 休憩などの時間帯（下段）
Dim timesLower As Variant
timesLower = Array("12:00", "12:49", "18:00", "18:49", "2:00", "2:49")
For i = 0 To UBound(timesLower)
  ws.Cells(5, 45 + i).Value = baseDate & " " & timesLower(i)
Next i
End Sub

Private Sub CopyTimeAndDateFormats(ws As Worksheet)
Dim i As Long
' 時間フォーマット（1行 → 2行）
For i = 45 To 52
  ws.Cells(2, i).Value = Format(ws.Cells(1, i).Value, "h:mm")
  ws.Cells(3, i).Value = Format(ws.Cells(1, i).Value, "yyyy/m/d")
Next i

' 休憩時間フォーマット（5行 → 6行）
For i = 45 To 50
  ws.Cells(6, i).Value = Format(ws.Cells(5, i).Value, "h:mm")
Next i
End Sub

Private Sub AdjustNightShiftDates(ws As Worksheet)
Dim EndRow As Long: EndRow = ws.Cells(ws.rows.count, 1).End(xlUp).row
Dim i As Long
For i = 2 To EndRow
' 書式用に分解して格納
  Dim StartTime As String: StartTime = Trim(ws.Cells(i, 2).Value)
  Dim endTime As String:   endTime = Trim(ws.Cells(i, 3).Value)
  ws.Cells(i, 58) = Format(StartTime, "yyyy/m/d")
  ws.Cells(i, 59) = Format(endTime, "yyyy/m/d")
  ws.Cells(i, 60) = Format(StartTime, "h:mm")
  ws.Cells(i, 61) = Format(endTime, "h:mm")
  Dim startDate As String: startDate = ws.Cells(i, 58)
  Dim endDate As String:   endDate = ws.Cells(i, 59)
  
  ' 空白チェック
  If StartTime = "" Or endTime = "" Or startDate = "" Or endDate = "" Then GoTo NextRow
  
  
  ' 夜勤（0時～7時）の処理（開始時刻）
  If ws.Cells(i, 60).Value >= ws.Cells(2, 49).Value And _
     ws.Cells(i, 60).Value <= ws.Cells(2, 45).Value Then
      ws.Cells(i, 58).Value = Format(DateAdd("d", -1, ws.Cells(i, 58).Value), "yyyy/m/d")
      ws.Cells(i, 57).Value = "夜勤日付処理"
      ws.Cells(i, 58).Font.Color = RGB(200, 0, 0)
  End If
  
  ' 夜勤（0時～7時）の処理（終了時刻）
  If ws.Cells(i, 61).Value >= ws.Cells(2, 49).Value And _
     ws.Cells(i, 61).Value <= ws.Cells(2, 45).Value Then
      ws.Cells(i, 59).Value = Format(DateAdd("d", -1, ws.Cells(i, 59).Value), "yyyy/m/d")
      ws.Cells(i, 57).Value = "夜勤日付処理"
      ws.Cells(i, 59).Font.Color = RGB(200, 0, 0)
  End If
NextRow:
Next i

' 最終整形
With ws.Columns("AS:BI")
  .Font.Size = 10
  .EntireColumn.AutoFit
End With
End Sub

'Sub 時間()
''************UserForm1CommandButton18_CommandButton19_
'Dim endRow As Long
'Dim a As Integer  '昼
'Dim b As Integer  '2直
'Dim c As Integer  '3直
'Dim d As Integer  '1直
'Dim i As Integer  'カウンタ
'Dim e As Integer  '昼
'Dim f As Integer  '2直
'Dim g As Integer  '3直
'Dim j As Integer  '1直
'Dim k As Integer  '
'Dim l As Integer  '
'Dim m As Integer  '
'Dim n As Integer  '
'Dim o As Integer  '
'Dim p As Integer  '
'Dim q As Integer  '
'Dim r As Integer  '
'Dim flag As Boolean  'フラグ
'Dim DT As String
'Dim strDate As String
'
' strDate = Format$(Date, "YYYY/mm/dd")
' DT = DateAdd("d", -1, strDate) '==========================夜勤の日付またぎ前日扱い
'
'If Hour(Time) >= 0 And Hour(Time) <= 7 Then '==========================夜勤の日付またぎ前日扱い　0時以降7時未満
'Sheets("帳票").Cells(1, 45) = DT & " " & "7:00" '区切り時間
'Sheets("帳票").Cells(1, 46) = DT & " " & "18:59"
'Sheets("帳票").Cells(1, 47) = DT & " " & "19:00"
'Sheets("帳票").Cells(1, 48) = DT & " " & "22:50"
'Sheets("帳票").Cells(1, 49) = DT & " " & "0:00"
'Sheets("帳票").Cells(1, 50) = DT & " " & "7:00"
'Sheets("帳票").Cells(1, 51) = DT & " " & "23:59"
'Sheets("帳票").Cells(1, 52) = DT & " " & "14:59"
'
'Sheets("帳票").Cells(5, 45) = DT & " " & "12:00"
'Sheets("帳票").Cells(5, 46) = DT & " " & "12:49"
'Sheets("帳票").Cells(5, 47) = DT & " " & "18:00"
'Sheets("帳票").Cells(5, 48) = DT & " " & "18:49"
'Sheets("帳票").Cells(5, 49) = DT & " " & "2:00"
'Sheets("帳票").Cells(5, 50) = DT & " " & "2:49"
'Else
'Sheets("帳票").Cells(1, 45) = strDate & " " & "7:00" '区切り時間
'Sheets("帳票").Cells(1, 46) = strDate & " " & "18:59"
'Sheets("帳票").Cells(1, 47) = strDate & " " & "19:00"
'Sheets("帳票").Cells(1, 48) = strDate & " " & "22:50"
'Sheets("帳票").Cells(1, 49) = strDate & " " & "0:00"
'Sheets("帳票").Cells(1, 50) = strDate & " " & "7:00"
'Sheets("帳票").Cells(1, 51) = strDate & " " & "23:59"
'Sheets("帳票").Cells(1, 52) = strDate & " " & "14:59"
'
'Sheets("帳票").Cells(5, 45) = strDate & " " & "12:00"
'Sheets("帳票").Cells(5, 46) = strDate & " " & "12:49"
'Sheets("帳票").Cells(5, 47) = strDate & " " & "18:00"
'Sheets("帳票").Cells(5, 48) = strDate & " " & "18:49"
'Sheets("帳票").Cells(5, 49) = strDate & " " & "2:00"
'Sheets("帳票").Cells(5, 50) = strDate & " " & "2:49"
'End If
'
'Sheets("帳票").Cells(2, 45) = Format$(Cells(1, 45), "h:mm") '比較対象と表示形式をそろえる　時分
'Sheets("帳票").Cells(2, 46) = Format$(Cells(1, 46), "h:mm")
'Sheets("帳票").Cells(2, 47) = Format$(Cells(1, 47), "h:mm")
'Sheets("帳票").Cells(2, 48) = Format$(Cells(1, 48), "h:mm")
'Sheets("帳票").Cells(2, 49) = Format$(Cells(1, 49), "h:mm")
'Sheets("帳票").Cells(2, 50) = Format$(Cells(1, 50), "h:mm")
'Sheets("帳票").Cells(2, 51) = Format$(Cells(1, 51), "h:mm")
'Sheets("帳票").Cells(2, 52) = Format$(Cells(1, 52), "h:mm")
'
'Sheets("帳票").Cells(6, 45) = Format$(Cells(5, 45), "h:mm")
'Sheets("帳票").Cells(6, 46) = Format$(Cells(5, 46), "h:mm")
'Sheets("帳票").Cells(6, 47) = Format$(Cells(5, 47), "h:mm")
'Sheets("帳票").Cells(6, 48) = Format$(Cells(5, 48), "h:mm")
'Sheets("帳票").Cells(6, 49) = Format$(Cells(5, 49), "h:mm")
'Sheets("帳票").Cells(6, 50) = Format$(Cells(5, 50), "h:mm")
'
'Sheets("帳票").Cells(3, 45) = Format$(Cells(1, 45), "yyyy/m/d") '比較対象と表示形式をそろえる　年月日
'Sheets("帳票").Cells(3, 46) = Format$(Cells(1, 46), "yyyy/m/d")
'Sheets("帳票").Cells(3, 47) = Format$(Cells(1, 47), "yyyy/m/d")
'Sheets("帳票").Cells(3, 48) = Format$(Cells(1, 48), "yyyy/m/d")
'Sheets("帳票").Cells(3, 49) = Format$(Cells(1, 49), "yyyy/m/d")
'Sheets("帳票").Cells(3, 50) = Format$(Cells(1, 50), "yyyy/m/d")
'Sheets("帳票").Cells(3, 51) = Format$(Cells(1, 51), "yyyy/m/d")
'Sheets("帳票").Cells(3, 52) = Format$(Cells(1, 52), "yyyy/m/d")
'
'
'endRow = Sheets("帳票").Cells(rows.Count, 1).End(xlUp).row '*******************************************************
'
'For i = 2 To endRow
' Sheets("帳票").Cells(i, 60) = Format$(Sheets("帳票").Cells(i, 2), "h:mm") '"比較対象YYYY/mm/dd hh:mmを書き写す
' Sheets("帳票").Cells(i, 61) = Format$(Sheets("帳票").Cells(i, 3), "h:mm")
' Sheets("帳票").Cells(i, 58) = Format$(Sheets("帳票").Cells(i, 2), "yyyy/m/d") '"比較対象"yyyy/m/dを書き写す
' Sheets("帳票").Cells(i, 59) = Format$(Sheets("帳票").Cells(i, 3), "yyyy/m/d")
' '0時から7時、3直作業のものは日付を前日にする
' '============================開始時間
' If Sheets("帳票").Cells(i, 58) = "" Or Sheets("帳票").Cells(i, 58) = " " Or Sheets("帳票").Cells(i, 59) = "" Or Sheets("帳票").Cells(i, 59) = " " Or Sheets("帳票").Cells(i, 60) = "" Or Sheets("帳票").Cells(i, 60) = " " Or Sheets("帳票").Cells(i, 61) = "" Or Sheets("帳票").Cells(i, 61) = " " Then
'  Else
'  If Sheets("帳票").Cells(i, 60) >= Sheets("帳票").Cells(2, 49) And Sheets("帳票").Cells(i, 60) <= Sheets("帳票").Cells(2, 45) Then '0時以降　7時以前==3
'     Sheets("帳票").Cells(i, 58) = DateAdd("d", -1, Sheets("帳票").Cells(i, 58)) 'add関数日付を-1にする
'     Sheets("帳票").Cells(i, 57) = "夜勤日付処理"
'     Sheets("帳票").Cells(i, 58).Font.Color = RGB(200, 0, 0)
'  End If
' '============================終了時間
'  If Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 49) And Sheets("帳票").Cells(i, 61) <= Sheets("帳票").Cells(2, 45) Then '0時以降　7時以前==3
'     Sheets("帳票").Cells(i, 59) = DateAdd("d", -1, Sheets("帳票").Cells(i, 59)) 'add関数日付を-1にする
'     Sheets("帳票").Cells(i, 57) = "夜勤日付処理"
'     Sheets("帳票").Cells(i, 59).Font.Color = RGB(200, 0, 0)
'  End If
'  End If
'Next i
' Columns("AS:BI").Font.Size = 10
' Columns("AS:BI").EntireColumn.AutoFit
''==================並べ替え前にcallして順番は変えないようにする
'End Sub

'Sub 時間計算()
''============================作業途中にcall
'Dim endRow As Long
'Dim a As Integer  '昼
'Dim b As Integer  '2直
'Dim c As Integer  '3直
'Dim d As Integer  '1直
'Dim i As Integer  'カウンタ
'Dim e As Integer  '昼
'Dim f As Integer  '2直
'Dim g As Integer  '3直
'Dim j As Integer  '1直
'Dim k As Integer  '22時50分以降　23時59分時以前
'Dim l As Integer  '0時以降　7時以前
'Dim m As Integer  '22時50分以降　23時59分時以前 ======日付が違うとき
'Dim n As Integer  '0時以降　7時以前 ======日付が違うとき
'Dim o As Integer  '19時以降　22時50分以前
'Dim p As Integer  '15時以降 18時59分以前
'Dim q As Integer  '19時以降　22時50分以前 ======日付が違うとき
'Dim r As Integer  '15時以降 18時59分以前 ======日付が違うとき
'Dim flag As Integer  'フラグ
'
''初期化
'a = 0
'b = 0
'c = 0
'd = 0
'e = 0
'f = 0
'g = 0
'j = 0
'k = 0 '
'l = 0 '
'm = 0 '
'n = 0 '
'o = 0 '
'p = 0 '
'q = 0 '
'r = 0 '
'
'endRow = Sheets("帳票").Cells(rows.Count, 1).End(xlUp).row '*******************************************************
'
''全数チェック****************************************
'For i = 2 To endRow
'If Sheets("帳票").Cells(i, 61) = "" Or Sheets("帳票").Cells(i, 61) = " " Then
'Else
'  If UserForm1.OptionButton23 = True Then '=====================================日勤用
'   If Sheets("帳票").Cells(3, 45) = Sheets("帳票").Cells(i, 59) Then '日付が同じとき
'     If Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 45) And Sheets("帳票").Cells(i, 61) <= Sheets("帳票").Cells(2, 47) Then '8時以降　19時以前
'     a = a + 1
'     ElseIf Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 47) And Sheets("帳票").Cells(i, 61) < Sheets("帳票").Cells(2, 48) Then '19時以降　22時50分以前==2
'     o = o + 1
'     ElseIf Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 48) And Sheets("帳票").Cells(i, 61) <= Sheets("帳票").Cells(2, 51) Then '22時50分以降　23時59分時以前==3
'     k = k + 1
'     ElseIf Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 49) And Sheets("帳票").Cells(i, 61) <= Sheets("帳票").Cells(2, 50) Then '0時以降　7時以前==3
'     l = l + 1
'     Else '7時～8時
'       If MsgBox("7時以降8時未満" & Chr(10) & "早出っすか?", vbYesNo) = vbYes Then
'       a = a + 1
'       Else
'       l = l + 1
'       End If
'     End If
'   ElseIf Sheets("帳票").Cells(3, 45) <> Sheets("帳票").Cells(i, 59) Then '日付が違うとき
'    If Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 45) And Sheets("帳票").Cells(i, 61) <= Sheets("帳票").Cells(2, 47) Then '8時以降　19時以前
'     e = e + 1
'      ElseIf Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 47) And Sheets("帳票").Cells(i, 61) < Sheets("帳票").Cells(2, 48) Then '19時以降　22時50分以前==2
'     q = q + 1
'      ElseIf Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 48) And Sheets("帳票").Cells(i, 61) <= Sheets("帳票").Cells(2, 51) Then '22時50分以降　23時59分時以前==3
'     m = m + 1
'      ElseIf Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 49) And Sheets("帳票").Cells(i, 61) <= Sheets("帳票").Cells(2, 50) Then '0時以降　7時以前==3
'     n = n + 1
'      Else '7時～8時
'       If MsgBox("7時以降8時未満" & Chr(10) & "早出っすか?", vbYesNo) = vbYes Then
'        e = e + 1
'       Else
'       n = n + 1
'       End If
'      End If
'   End If
'  ElseIf UserForm1.OptionButton24 Or UserForm1.OptionButton25 Or UserForm1.OptionButton6 Or UserForm1.OptionButton26 = True Then '=============================直
'   If Sheets("帳票").Cells(3, 45) = Sheets("帳票").Cells(i, 59) Then '日付が同じとき
'     If Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 50) And Sheets("帳票").Cells(i, 61) < Sheets("帳票").Cells(2, 52) Then '7時以降　15時以前==1
'     d = d + 1
'     ElseIf Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 47) And Sheets("帳票").Cells(i, 61) < Sheets("帳票").Cells(2, 48) Then '19時以降　22時50分以前==2
'     o = o + 1
'     ElseIf Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 48) And Sheets("帳票").Cells(i, 61) <= Sheets("帳票").Cells(2, 51) Then '22時50分以降　23時59分時以前==3
'     k = k + 1
'     ElseIf Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 49) And Sheets("帳票").Cells(i, 61) <= Sheets("帳票").Cells(2, 50) Then '0時以降　7時以前==3
'     l = l + 1
'
'     ElseIf Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 52) And Sheets("帳票").Cells(i, 61) <= Sheets("帳票").Cells(2, 46) Then '15時以降 18時59分以前==2
'     p = p + 1
'     Else
'     End If
'    ElseIf Sheets("帳票").Cells(3, 45) <> Sheets("帳票").Cells(i, 59) Then '日付が違うとき
'     If Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 50) And Sheets("帳票").Cells(i, 61) < Sheets("帳票").Cells(2, 52) Then '7時以降　15時以前==1
'     j = j + 1
'     ElseIf Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 47) And Sheets("帳票").Cells(i, 61) < Sheets("帳票").Cells(2, 48) Then '19時以降　22時50分以前==2
'     q = q + 1
'     ElseIf Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 48) And Sheets("帳票").Cells(i, 61) <= Sheets("帳票").Cells(2, 51) Then '22時50分以降　23時59分時以前==3
'     m = m + 1
'     ElseIf Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 49) And Sheets("帳票").Cells(i, 61) <= Sheets("帳票").Cells(2, 50) Then '0時以降　7時以前==3
'     n = n + 1
'
'     ElseIf Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 52) And Sheets("帳票").Cells(i, 61) <= Sheets("帳票").Cells(2, 46) Then '15時以降 18時59分以前==2
'     r = r + 1
'     Else
'     End If
'    End If
'  Else '=============================================名前チェック無し
'   If Sheets("帳票").Cells(3, 45) = Sheets("帳票").Cells(i, 59) Then '日付が同じとき
'     If Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 50) And Sheets("帳票").Cells(i, 61) < Sheets("帳票").Cells(2, 52) Then '7時以降　15時以前
'     d = d + 1
'     ElseIf Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 47) And Sheets("帳票").Cells(i, 61) < Sheets("帳票").Cells(2, 48) Then '19時以降　22時50分以前
'     o = o + 1
'     ElseIf Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 48) And Sheets("帳票").Cells(i, 61) <= Sheets("帳票").Cells(2, 51) Then '22時50分以降　23時59分時以前
'     k = k + 1
'     ElseIf Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 49) And Sheets("帳票").Cells(i, 61) <= Sheets("帳票").Cells(2, 50) Then '0時以降　7時以前
'     l = l + 1
'
'     ElseIf Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 52) And Sheets("帳票").Cells(i, 61) <= Sheets("帳票").Cells(2, 46) Then '15時以降 18時59分以前
'     p = p + 1
'     Else
'     End If
'    ElseIf Sheets("帳票").Cells(3, 45) <> Sheets("帳票").Cells(i, 59) Then '日付が違うとき
'     If Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 50) And Sheets("帳票").Cells(i, 61) < Sheets("帳票").Cells(2, 52) Then '7時以降　15時以前
'     j = j + 1
'     ElseIf Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 47) And Sheets("帳票").Cells(i, 61) < Sheets("帳票").Cells(2, 48) Then '19時以降　22時50分以前
'     q = q + 1
'     ElseIf Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 48) And Sheets("帳票").Cells(i, 61) <= Sheets("帳票").Cells(2, 51) Then '22時50分以降　23時59分時以前
'     m = m + 1
'     ElseIf Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 49) And Sheets("帳票").Cells(i, 61) <= Sheets("帳票").Cells(2, 50) Then '0時以降　7時以前
'     n = n + 1
'
'     ElseIf Sheets("帳票").Cells(i, 61) >= Sheets("帳票").Cells(2, 52) And Sheets("帳票").Cells(i, 61) <= Sheets("帳票").Cells(2, 46) Then '15時以降 18時59分以前
'     r = r + 1
'     Else
'     End If
'    End If
'  End If
'End If
'Next i
'
'    c = k + l '3直
'    g = m + n
'    b = o + p '2直
'    f = q + r
'
'Sheets("帳票").Cells(1, 53) = a '当日'昼
'Sheets("帳票").Cells(1, 54) = b '2直
'Sheets("帳票").Cells(1, 55) = c '3直
'Sheets("帳票").Cells(1, 56) = d '1直
'
'Sheets("帳票").Cells(2, 53) = e '次日'昼
'Sheets("帳票").Cells(2, 54) = f '2直
'Sheets("帳票").Cells(2, 55) = g '3直
'Sheets("帳票").Cells(2, 56) = j '1直
'
'End Sub
Public Sub 時間計算()
Dim ws As Worksheet:         Set ws = ThisWorkbook.Sheets("帳票")
Dim EndRow As Long:          EndRow = ws.Cells(ws.rows.count, 1).End(xlUp).row

' 結果格納用
Dim result(1 To 2, 1 To 4) As Long ' (日付一致/不一致, 昼/2直/3直/1直)

Dim i As Long
For i = 2 To EndRow
  Dim logDate As Variant: logDate = ws.Cells(i, 59).Value
  Dim logTime As Variant: logTime = ws.Cells(i, 61).Value

  If Trim(logTime) <> "" Then
      Dim isSameDate As Boolean: isSameDate = (ws.Cells(3, 45).Value = logDate)
      Dim dateIndex As Long: dateIndex = IIf(isSameDate, 1, 2)
      
      Dim category As Long: category = GetShiftCategory(logTime, isSameDate)
      If category > 0 Then
          result(dateIndex, category) = result(dateIndex, category) + 1
      End If
  End If
Next i

' 出力（当日: 1行目、次日: 2行目）
ws.Cells(1, 53).Resize(1, 4).Value = Array(result(1, 1), result(1, 2), result(1, 3), result(1, 4))
ws.Cells(2, 53).Resize(1, 4).Value = Array(result(2, 1), result(2, 2), result(2, 3), result(2, 4))
End Sub

Private Function GetShiftCategory(logTime As Variant, isSameDate As Boolean) As Long
Dim ws As Worksheet:            Set ws = ThisWorkbook.Sheets("帳票")
Dim tDayStart As Variant:       tDayStart = ws.Cells(2, 45).Value ' 8:00
Dim tDayEnd As Variant:         tDayEnd = ws.Cells(2, 47).Value   ' 19:00
Dim t19Start As Variant:        t19Start = ws.Cells(2, 47).Value ' 19:00
Dim t2250Start As Variant:      t2250Start = ws.Cells(2, 48).Value ' 22:50
Dim tMidnightStart As Variant:  tMidnightStart = ws.Cells(2, 49).Value ' 0:00
Dim t7End As Variant:           t7End = ws.Cells(2, 50).Value ' 7:00
Dim tMidnightEnd As Variant:    tMidnightEnd = ws.Cells(2, 51).Value ' 23:59
Dim t15Start As Variant:        t15Start = ws.Cells(2, 52).Value ' 15:00
Dim t1859End As Variant:        t1859End = ws.Cells(2, 46).Value ' 18:59

If UserForm1.OptionButton23 Then ' 日勤
  If logTime >= tDayStart And logTime <= tDayEnd Then
      GetShiftCategory = 1 ' 昼
  ElseIf logTime >= t19Start And logTime < t2250Start Then
      GetShiftCategory = 2 ' 2直
  ElseIf logTime >= t2250Start And logTime <= tMidnightEnd Then
      GetShiftCategory = 3 ' 3直
  ElseIf logTime >= tMidnightStart And logTime <= t7End Then
      GetShiftCategory = 3 ' 3直
  ElseIf logTime < tDayStart Then
      If MsgBox("7時以降8時未満" & vbCrLf & "早出っすか?", vbYesNo) = vbYes Then
          GetShiftCategory = 1
      Else
          GetShiftCategory = 3
      End If
  End If

ElseIf UserForm1.OptionButton24 Or UserForm1.OptionButton25 Or UserForm1.OptionButton6 Or UserForm1.OptionButton26 Then ' 直
  If logTime >= tMidnightStart And logTime < t15Start Then
      GetShiftCategory = 4 ' 1直
  ElseIf logTime >= t19Start And logTime < t2250Start Then
      GetShiftCategory = 2 ' 2直
  ElseIf logTime >= t2250Start And logTime <= tMidnightEnd Then
      GetShiftCategory = 3 ' 3直
  ElseIf logTime >= tMidnightStart And logTime <= t7End Then
      GetShiftCategory = 3 ' 3直
  ElseIf logTime >= t15Start And logTime <= t1859End Then
      GetShiftCategory = 2 ' 2直
  End If

Else ' 名前チェック無し
  If logTime >= tMidnightStart And logTime < t15Start Then
      GetShiftCategory = 4 ' 1直
  ElseIf logTime >= t19Start And logTime < t2250Start Then
      GetShiftCategory = 2 ' 2直
  ElseIf logTime >= t2250Start And logTime <= tMidnightEnd Then
      GetShiftCategory = 3 ' 3直
  ElseIf logTime >= tMidnightStart And logTime <= t7End Then
      GetShiftCategory = 3 ' 3直
  ElseIf logTime >= t15Start And logTime <= t1859End Then
      GetShiftCategory = 2 ' 2直
  End If
End If
End Function

Public Sub NG公差外チェック()
Application.ScreenUpdating = False
Dim ws As Worksheet
Set ws = ThisWorkbook.Sheets("帳票")

Dim EndRow As Long
EndRow = ws.Cells(ws.rows.count, 1).End(xlUp).row

' 列Y 書式設定
With ws.Columns("Y:Y")
  .Font.Size = 9
  .ReadingOrder = xlContext
  .HorizontalAlignment = xlCenter
End With

If MsgBox("判定を書き換えますか？" & vbCrLf & _
        "測定値がNGの時" & vbCrLf & _
        "判定を廃棄に書き換えます", vbYesNo) <> vbYes Then
  Exit Sub
End If

Dim i As Long
For i = 2 To EndRow
  Call ProcessRow(ws, i)
Next i

ws.Columns("AB:AB").EntireColumn.AutoFit
Application.ScreenUpdating = True
End Sub

Private Sub ProcessRow(ByRef ws As Worksheet, ByVal i As Long)
Dim waitsuNG As Boolean, hizumiNG As Boolean
waitsuNG = (ws.Cells(i, 30) = "N" Or ws.Cells(i, 31) = "N")
hizumiNG = (ws.Cells(i, 39) = "N" Or ws.Cells(i, 40) = "N")

' 寸法NGチェック
If ReplaceDimension(ws, i) Then
  ApplyFormatting ws, i, GetDimensionCol(ws, i)
  SetJudgment ws, i, "寸法公差外"
  ReplaceTextLogic ws, i
End If

' 厚さ／歪みNGチェック（優先）
If ws.Cells(i, 30) = "N" Then HighlightField ws, i, 12, "板厚公差外"
If ws.Cells(i, 31) = "N" Then HighlightField ws, i, 13, "板厚公差外"
If ws.Cells(i, 39) = "N" Then HighlightField ws, i, 22, "歪公差外"
If ws.Cells(i, 40) = "N" Then HighlightField ws, i, 23, "歪公差外"
If ws.Cells(i, 41) = "N" Then HighlightField ws, i, 24, "歪公差外"

If waitsuNG And hizumiNG Then
  SetJudgment ws, i, "厚・歪公差外"
  If UserForm3.CheckBox2 Then ReplaceTextLogic ws, i
End If
End Sub

Private Function ReplaceDimension(ByRef ws As Worksheet, ByVal i As Long) As Boolean
ReplaceDimension = (ws.Cells(i, 33) = "N" _
               Or ws.Cells(i, 34) = "N" _
               Or ws.Cells(i, 35) = "N" _
               Or ws.Cells(i, 36) = "N")
End Function

Private Function GetDimensionCol(ByRef ws As Worksheet, ByVal i As Long) As Long
Select Case True
  Case ws.Cells(i, 33) = "N": GetDimensionCol = 16
  Case ws.Cells(i, 34) = "N": GetDimensionCol = 17
  Case ws.Cells(i, 35) = "N": GetDimensionCol = 18
  Case ws.Cells(i, 36) = "N": GetDimensionCol = 19
  Case Else: GetDimensionCol = 0
End Select
End Function

Private Sub HighlightField(ByRef ws As Worksheet, ByVal i As Long, ByVal col As Long, ByVal judgment As String)
ApplyFormatting ws, i, col
SetJudgment ws, i, judgment
End Sub

Private Sub ApplyFormatting(ByRef ws As Worksheet, ByVal i As Long, ByVal col As Long)
With ws.Cells(i, col)
  .Font.Color = RGB(200, 0, 0)
  If UserForm3.CheckBox2 Then
      .Interior.Color = RGB(UserForm3.TextBox1, UserForm3.TextBox2, UserForm3.TextBox3)
  End If
End With
'ws.Cells(i, col).Select
Call 斜線(ws.Cells(i, col)) ' ここは既存の斜線ルーチンが前提。必要に応じて引数化可能。
End Sub

Private Sub SetJudgment(ByRef ws As Worksheet, ByVal i As Long, ByVal txt As String)
With ws.Cells(i, 25)
  .Value = txt
  .Font.Color = RGB(200, 0, 0)
  If UserForm3.CheckBox2 Then
      .Interior.Color = RGB(UserForm3.TextBox1, UserForm3.TextBox2, UserForm3.TextBox3)
  End If
End With
End Sub

Private Sub ReplaceTextLogic(ByRef ws As Worksheet, ByVal i As Long)
With ws.Cells(i, 28)
  .Value = Replace(.Value, "高精度", "廃棄")
  .Value = Replace(.Value, "製品", "不良")
  .Value = Replace(.Value, "中精度", "廃棄")
  .Value = Replace(.Value, "判定待ち", "不良")
  .Font.Color = RGB(200, 0, 0)
End With
End Sub
Public Sub 高精度外れ()
Application.ScreenUpdating = False
Dim ws As Worksheet
Set ws = ThisWorkbook.Sheets("帳票")

Dim EndRow As Long
EndRow = ws.Cells(ws.rows.count, 1).End(xlUp).row

Dim i As Long, FAtsu As Boolean, FHizumi As Boolean
Dim flag As Boolean: flag = False

' Y列の書式設定
With ws.Columns("Y:Y")
  .Font.Size = 9
  .ReadingOrder = xlContext
  .HorizontalAlignment = xlCenter
End With

' 確認メッセージ
If MsgBox("判定を書き換えますか？" & vbCrLf & _
        "測定値が中精度公差内の時" & vbCrLf & _
        "判定を中精度に書き換えます", vbYesNo) = vbYes Then
  flag = True
Else
  Exit Sub
End If

For i = 2 To EndRow
  FAtsu = False: FHizumi = False

  If ws.Cells(i, 30) = "M" Or ws.Cells(i, 31) = "M" Then FAtsu = True
  If ws.Cells(i, 39) = "M" Or ws.Cells(i, 40) = "M" Or ws.Cells(i, 41) = "M" Then FHizumi = True

  ' 各項目ごとの判定・処理
  If ws.Cells(i, 30) = "M" Then Call ApplyMidPrecision(ws, i, 12, "厚公差外", flag)
  If ws.Cells(i, 31) = "M" Then Call ApplyMidPrecision(ws, i, 13, "厚公差外", flag)
  If ws.Cells(i, 39) = "M" Then Call ApplyMidPrecision(ws, i, 22, "歪公差外", flag)
  If ws.Cells(i, 40) = "M" Then Call ApplyMidPrecision(ws, i, 23, "歪公差外", flag)
  If ws.Cells(i, 41) = "M" Then Call ApplyMidPrecision(ws, i, 24, "歪公差外", flag)

  ' 厚＆歪両方あれば統合表示
  If FAtsu And FHizumi Then
      ws.Cells(i, 25).Value = "厚・歪公差外"
      If flag Then Call ReplaceJudgmentText(ws, i, RGB(150, 100, 0))
  End If
Next i

ws.Columns("AB:AB").EntireColumn.AutoFit
Application.ScreenUpdating = True
End Sub

Private Sub ApplyMidPrecision(ws As Worksheet, ByVal row As Long, ByVal col As Long, ByVal judgment As String, ByVal updateFlag As Boolean)
With ws.Cells(row, col)
  If UserForm3.CheckBox2 Then
      .Interior.Color = RGB(250, 200, 0)
  End If
End With

ws.Cells(row, 25).Value = judgment

If updateFlag Then
  Call ReplaceJudgmentText(ws, row, RGB(150, 100, 0))
End If
End Sub

Private Sub ReplaceJudgmentText(ws As Worksheet, ByVal row As Long, ByVal fontColor As Long)
With ws.Cells(row, 28)
  .Value = Replace(.Value, "高精度", "中精度")
  .Value = Replace(.Value, "廃棄", "中精度")
  .Value = Replace(.Value, "製品", "中精度")
  .Value = Replace(.Value, "判定待ち", "中精度")
  .Font.Color = fontColor
End With
End Sub
Public Sub 公差外塗りつぶし()
Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets("帳票")
Dim EndRow As Long:  EndRow = ws.Cells(ws.rows.count, 1).End(xlUp).row

Dim i As Long
Dim FAtsu As Boolean
Dim FHizumi As Boolean
Dim useFill As Boolean:   useFill = UserForm3.CheckBox2

If useFill Then
  Dim cellColor As Long:  cellColor = RGB(UserForm3.TextBox1, UserForm3.TextBox2, UserForm3.TextBox3)
End If

' 初期フォーマット
With ws.Columns("Y:Y")
  .Font.Size = 9
  .ReadingOrder = xlContext
  .HorizontalAlignment = xlCenter
End With

For i = 2 To EndRow
  If ws.Cells(i, 28).Value = "廃棄" Or ws.Cells(i, 28).Value = "不良" Then

      FAtsu = (ws.Cells(i, 30).Value = "N" Or ws.Cells(i, 31).Value = "N")
      FHizumi = (ws.Cells(i, 39).Value = "N" Or ws.Cells(i, 40).Value = "N")

      ' 寸法公差外処理（33～36列）
      Dim dimCols As Variant:      dimCols = Array(33, 34, 35, 36)
      Dim targetCols As Variant:   targetCols = Array(16, 17, 18, 19)
      Dim j As Long
      For j = 0 To UBound(dimCols)
          If ws.Cells(i, dimCols(j)).Value = "N" Then
              Call 塗りつぶし(ws.Cells(i, targetCols(j)), useFill, cellColor)
              Call 斜線(ws.Cells(i, targetCols(j)))
              Call 書き込み(ws.Cells(i, 25), "寸法公差外", useFill, cellColor)
              Exit For
          End If
      Next j

      ' 厚み公差外（30,31列 → 12,13列）
      If ws.Cells(i, 30).Value = "N" Then
          Call 塗りつぶし(ws.Cells(i, 12), useFill, cellColor)
          Call 斜線(ws.Cells(i, 12))
          Call 書き込み(ws.Cells(i, 25), "板厚公差外", useFill, cellColor)
      ElseIf ws.Cells(i, 31).Value = "N" Then
          Call 塗りつぶし(ws.Cells(i, 13), useFill, cellColor)
          Call 斜線(ws.Cells(i, 13))
          Call 書き込み(ws.Cells(i, 25), "板厚公差外", useFill, cellColor)
      End If

      ' 歪み公差外（39～41列 → 22～24列）
      Dim hizumiCols As Variant: hizumiCols = Array(39, 40, 41)
      Dim hizumiTargets As Variant: hizumiTargets = Array(22, 23, 24)
      For j = 0 To UBound(hizumiCols)
          If ws.Cells(i, hizumiCols(j)).Value = "N" Then
              Call 塗りつぶし(ws.Cells(i, hizumiTargets(j)), useFill, cellColor)
              Call 斜線(ws.Cells(i, hizumiTargets(j)))
              Call 書き込み(ws.Cells(i, 25), "歪公差外", useFill, cellColor)
              Exit For
          End If
      Next j

      ' 両方の場合
      If FAtsu And FHizumi Then
          Call 書き込み(ws.Cells(i, 25), "厚・歪公差外", useFill, cellColor)
      End If
  End If
Next i
End Sub

Private Sub 塗りつぶし(ByRef targetCell As Range, ByVal doFill As Boolean, ByVal fillColor As Long)
With targetCell
  .Font.Color = RGB(200, 0, 0)
  If doFill Then .Interior.Color = fillColor
End With
End Sub

Private Sub 書き込み(ByRef targetCell As Range, ByVal text As String, ByVal doFill As Boolean, ByVal fillColor As Long)
With targetCell
  .Value = text
  .Font.Color = RGB(200, 0, 0)
  If doFill Then .Interior.Color = fillColor
End With
End Sub
Public Sub 高精度公差チェック() '2019.02.11
Dim ws As Worksheet:         Set ws = Worksheets("帳票")
Dim EndRow As Long: EndRow = ws.Cells(ws.rows.count, 1).End(xlUp).row

Dim HabaK As Double: HabaK = 0.3 ' 高精度 歪巾
Dim TakeK As Double: TakeK = 0.4 ' 高精度 歪丈

Dim HabaT As Double, TakeT As Double
Dim thickness As Double
thickness = Val(ws.Cells(2, 9).Value)

If thickness = 40 Then
  HabaT = 1.8 ' シャーシ 歪巾
  TakeT = 2
Else
  HabaT = 0.6 ' 中精度 歪巾
  TakeT = 0.7
End If

' 中・高精度厚み公差
Dim AtuKmin As Double, AtuKmax As Double
Dim AtuTmin As Double, AtuTmax As Double

AtuKmin = WorksheetFunction.RoundDown(thickness - thickness * 0.005, 2)
AtuKmax = WorksheetFunction.RoundUp(thickness + thickness * 0.005, 2)
AtuTmin = WorksheetFunction.RoundDown(thickness - thickness * 0.01, 2)
AtuTmax = WorksheetFunction.RoundUp(thickness + thickness * 0.01, 2)

' 例外処理
Select Case thickness
  Case 8, 12
      AtuKmin = thickness - 0.05: AtuKmax = thickness + 0.05
  Case 15, 16
      AtuKmin = thickness - 0.08: AtuKmax = thickness + 0.08
  Case 22
      AtuKmin = thickness - 0.1:  AtuKmax = thickness + 0.1
  Case 25
      AtuKmin = thickness - 0.12: AtuKmax = thickness + 0.12
End Select

Select Case thickness
  Case 8, 9, 10, 12
      AtuTmin = thickness - 0.1:  AtuTmax = thickness + 0.1
  Case 13
      AtuTmin = thickness - 0.13:  AtuTmax = thickness + 0.13
  Case 15, 16, 18, 20, 22
      AtuTmin = thickness - 0.15: AtuTmax = thickness + 0.15
  Case 25, 28, 30
      AtuTmin = thickness - 0.2: AtuTmax = thickness + 0.2
End Select

Application.ScreenUpdating = False

Dim i As Long
For i = 2 To EndRow
  Dim warpWidth As Double:    warpWidth = ws.Cells(i, 22).Value
  Dim warpLength As Double:   warpLength = ws.Cells(i, 23).Value
  Dim thickMin As Double:     thickMin = ws.Cells(i, 12).Value
  Dim thickMax As Double:     thickMax = ws.Cells(i, 13).Value

  ' 歪巾判定 (Col 39)
  If warpWidth <= HabaK Then
      ws.Cells(i, 39).Value = "H"
  ElseIf warpWidth <= HabaT Then
      ws.Cells(i, 39).Value = "M"
  Else
      ws.Cells(i, 39).Value = "N"
  End If
  ws.Cells(i, 39).Font.Color = RGB(200, 0, 0)

  ' 歪丈判定 (Col 40)
  If warpLength < TakeK Then
      ws.Cells(i, 40).Value = "H"
  ElseIf warpLength <= TakeT Then
      ws.Cells(i, 40).Value = "M"
  Else
      ws.Cells(i, 40).Value = "N"
  End If
  ws.Cells(i, 40).Font.Color = RGB(200, 0, 0)

  ' 厚みmin判定 (Col 30)
  If thickMin >= AtuKmin Then
      ws.Cells(i, 30).Value = "H"
  ElseIf thickMin >= AtuTmin Then
      ws.Cells(i, 30).Value = "M"
  Else
      ws.Cells(i, 30).Value = "N"
  End If
  ws.Cells(i, 30).Font.Color = RGB(200, 0, 0)

  ' 厚みmax判定 (Col 31)
  If thickMax <= AtuKmax Then
      ws.Cells(i, 31).Value = "H"
  ElseIf thickMax <= AtuTmax Then
      ws.Cells(i, 31).Value = "M"
  Else
      ws.Cells(i, 31).Value = "N"
  End If
  ws.Cells(i, 31).Font.Color = RGB(200, 0, 0)

  ' 判定（Col 28）
  Dim minCode As String:    minCode = ws.Cells(i, 30).Value
  Dim maxCode As String:    maxCode = ws.Cells(i, 31).Value
  Dim habaCode As String:   habaCode = ws.Cells(i, 39).Value
  Dim takeCode As String:   takeCode = ws.Cells(i, 40).Value

  With ws.Cells(i, 28)
      If minCode = "N" Or maxCode = "N" Or habaCode = "N" Or takeCode = "N" Then
          .Value = "廃棄"
          .Font.Color = RGB(200, 0, 0)
      ElseIf minCode = "H" And maxCode = "H" And habaCode = "H" And takeCode = "H" Then
          .Value = "高精度"
          .Interior.Color = RGB(60, 130, 255)
      Else
          .Value = "中精度"
          .Font.Color = RGB(150, 100, 0)
      End If
  End With
Next i

With ws
  .Columns("AB:AB").AutoFit
  .Cells(EndRow + 3, 12).Value = AtuKmin
  .Cells(EndRow + 3, 13).Value = "～" & AtuKmax
  .Cells(EndRow + 4, 12).Value = AtuTmin
  .Cells(EndRow + 4, 13).Value = "～" & AtuTmax
  .Cells(2, 7).Value = "H191"
  .Cells(EndRow + 3, 4).Value = "高精度"
  .Cells(EndRow + 4, 4).Value = "中精度"
  .Cells(EndRow + 4, 4).Font.Color = RGB(150, 100, 0)
  .Cells(EndRow + 4, 6).Value = "枚"
End With

Application.ScreenUpdating = True
End Sub

