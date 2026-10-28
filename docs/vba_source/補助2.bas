Attribute VB_Name = "補助2"
Public mTimerID As Long
#If Win64 Then
  Public Declare PtrSafe Function SetTimer Lib "user32" (ByVal hwnd As Long, ByVal nIDEvent As Long, ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As Long
  Public Declare PtrSafe Function KillTimer Lib "user32" (ByVal hwnd As Long, ByVal nIDEvent As Long) As Long
#Else
  Public Declare Function SetTimer Lib "USER32" (ByVal hwnd As Long, ByVal nIDEvent As Long, ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As Long
  Public Declare Function KillTimer Lib "USER32" (ByVal hwnd As Long, ByVal nIDEvent As Long) As Long
#End If

Public Sub UFSS()
UserFormSS.Show vbModeless
End Sub
Public Sub TimerProc()
    If mTimerID = 0 Then End '終了できない時の対策
    On Error Resume Next 'デバッグ出すとExcelが固まるので
    UserForm1.Label45 = Now()
End Sub
Public Sub TimerStart()
    If mTimerID <> 0 Then
'        MsgBox "起動済です。"
        Exit Sub
    End If
    mTimerID = SetTimer(0&, 1&, 1000&, AddressOf TimerProc)
End Sub
Public Sub TimerStop()
    Call KillTimer(0&, mTimerID)
    mTimerID = 0
End Sub

Sub ChkFirstUntilA()
    counter = 0
    myNum = 20
    Do Until myNum = 10
        myNum = myNum - 1
        counter = counter + 1
    Loop
    MsgBox "このループは " & counter & " 回繰り返されました。"
End Sub

Sub ChkLastUntilB()
    counter = 0
    myNum = 1
    Do
        myNum = myNum + 1
        counter = counter + 1
    Loop Until myNum = 10
    MsgBox "このループは " & counter & " 回繰り返されました。"
End Sub

Sub CSV入力1()
    Dim varFileName As Variant
    Dim intFree As Integer
    Dim strRec As String
    Dim strSplit() As String
    Dim i As Long, j As Long
    varFileName = Application.GetOpenFilename(FileFilter:="CSVファイル(*.csv),*.csv", Title:="Textファイルの選択")
    If varFileName = False Then
        Exit Sub
    End If
    intFree = FreeFile '空番号を取得
    Open varFileName For Input As #intFree 'CSVファィルをオープン
  
    i = 0
    Do Until EOF(intFree)
        Line Input #intFree, strRec '1行読み込み
        i = i + 1
        strSplit = Split(strRec, ",") 'カンマ区切りで配列へ
        For j = 0 To UBound(strSplit)
            Cells(i, j + 1) = strSplit(j)
        Next
        '配列をそのまま入れる方法も、ただし全て文字列として入力される
        'Range(Cells(i, 1), Cells(i,UBound(strSplit) + 1)) = strSplit
    Loop
  
    Close #intFree
End Sub
Sub 名前定義()
Dim Name As Object
For Each Name In Names
 If Name.Visible = False Then
  Name.Visible = True
 End If
Next
End Sub
Sub プログレス表示()
Dim i As Long
Dim sum As Long
Dim percent As Integer
Dim count As Long
  count = mydata3_i
  'プログレスバーFormを表示
  ProgForm.Show vbModeless
  'プログレスバーの最小値を設定
  ProgForm.ProgressBar1.Min = 1
  'プログレスバーの最大値を設定
  ProgForm.ProgressBar1.Max = count
  'プログレスバーの現在値を設定
  ProgForm.ProgressBar1.Value = 1
  'DoEventsの度にマウスカーソルがちらつく為アイコンを待機中に固定
  Application.Cursor = xlWait
  '時間の掛かる処理を行う
  For i = 0 To count
      sum = sum + i
      'キャンセルボタン処理
      If ProgForm.IsCancel = True Then
        'プログレスバーFormを閉じる
        Unload ProgForm
        'マウスカーソルをデフォルトに戻す
        Application.Cursor = xlDefault
        MsgBox "処理を中断しました。"
      End
      '※今回はロールバック処理を考慮せずにバッサリ処理を終了しています｡
      End If
      'プログレスバーの値表示を更新
      If ProgForm.ProgressBar1.Min < i And ProgForm.ProgressBar1.Max >= i Then
        'プログレスバーのLabel表示を更新
        percent = CInt(i / count * 100)
        ProgForm.Label1.Caption = percent & "%完了"
        'プログレスバーの値を更新
        ProgForm.ProgressBar1.Value = i
        '滞留処理を実行
        DoEvents
      End If
  Next
'プログレスバーFormを閉じる
Unload ProgForm
'マウスカーソルをデフォルトに戻す
Application.Cursor = xlDefault
End Sub
Sub 文字分け()
Dim i As Long, Tmp As Variant
Dim EndRow As Long '最終行判断

EndRow = Cells(rows.count, 5).End(xlUp).row

'    For i = 2 To EndRow
'      tmp = Split(Cells(i, 2), "×")
'      Cells(i, 3) = tmp(0)
'      Cells(i, 4) = tmp(1)
'    Next i

On Error Resume Next
   Err.Clear
    For i = 2 To EndRow
      Tmp = Split(Cells(i, 5), "、")
      Cells(i, 6) = Tmp(0)
      Cells(i, 7) = Tmp(1)
      Cells(i, 8) = Tmp(2)
      Cells(i, 9) = Tmp(3)
      Cells(i, 10) = Tmp(4)
    Next i
    
End Sub

Sub 重複行削除() '2018.04.24 公差外保存にCall

Dim a As Integer
Dim gyou As Long
Dim retu As Long
Dim lastgyou As Long
Dim i As Long
Dim ii As Long
Dim SH As Worksheet

Application.ScreenUpdating = False
'*******************************最新データ最下行を残す
Sheets("変更履歴").Activate
Range("O4").Select
gyou = ActiveCell.row 'アクティブセルの行を取得
retu = ActiveCell.Column 'アクティブセルの列を取得
lastgyou = Sheets("変更履歴").Cells(rows.count, 15).End(xlUp).row 'ラスト行取得
i = -1
ii = lastgyou

Do

  '重複セルのセルカラーを赤に
      If Cells(ii, retu).Value2 = Cells(ii + i, retu).Value2 Then
       If Cells(ii + i, retu).Interior.ColorIndex <> 3 Then
        Cells(ii + i, retu).Interior.ColorIndex = 3
       End If
      End If
  '比較セル行がラスト行の時、参照セル行がREDの時の操作
    If ii + i = gyou Or Cells(ii, retu).Interior.ColorIndex = 3 Then
      i = -1 '比較セル行を参照セルの上にする
      ii = ii - 1 '参照セル行を一つずつ上げる
    Else
      i = i - 1 '比較セル行を一つずつ上げる
    End If
  
Loop Until ii = gyou

'セル範囲最下セルよりアクティブセルまで上方向にセルカラー検索・行削除
  For i = lastgyou To gyou Step -1
    If Cells(i, retu).Interior.ColorIndex = 3 Then
      Cells(i, retu).EntireRow.Delete
    End If
  Next i
  
  
Application.ScreenUpdating = True
End Sub
Public Sub DeleteSameValue() '2022.03.29_重複削除
Dim dic As Object: Set dic = CreateObject("Scripting.Dictionary")
Dim SH As Worksheet: Set SH = ThisWorkbook.Sheets("変更履歴")
Dim LastRow As Long: LastRow = SH.Cells(rows.count, 15).End(xlUp).row
Dim i As Long, n As Long: n = 0
For i = 4 To LastRow '番号を振る
  n = n + 1
  SH.Cells(i, 1) = n
Next i
Dim ListHist(): ListHist = Range(SH.Cells(4, 1), SH.Cells(LastRow, 16)) '番号を振ってから配列
Dim a As Long, b As Long, dicCount As Long, itti As Long, Test
Dim wID As String
For i = 1 To UBound(ListHist, 1)
    wID = ListHist(i, 15)
    If dic.Exists(wID) = False Then '一致がない場合格納
      dic(wID) = ListHist(i, 1)
    Else '重複時は上書き
'    itti = i
'    test = dic.Item(wID)
      dic(wID) = ListHist(i, 1) '一致した古いものが上書きされる
    End If
Next

ReDim DicArry(1 To dic.count, 1)
Dim DicCou As Long, VarName As Variant
For Each VarName In dic '重複なし配列作成
  DicCou = DicCou + 1
  DicArry(DicCou, 0) = VarName
  DicArry(DicCou, 1) = dic.Item(VarName)
Next
'>>>>>>>
'Dim arryrange As Range: Set arryrange = Range(SH.Cells(4, 18), SH.Cells(UBound(DicArry, 1) + 3, UBound(DicArry, 2) + 18))
'arryrange = DicArry
'>>>>>>>
Dim DicMax As Long:      DicMax = UBound(ListHist, 1)
Dim DicArrycMax As Long: DicArrycMax = UBound(DicArry, 1)

ReDim temp(1 To DicArrycMax, 1 To 16)

For a = LBound(DicArry, 1) To UBound(DicArry, 1) '重複なし配列のループ
  For b = LBound(ListHist, 1) To UBound(ListHist, 1) '元配列のループ
    If ListHist(b, 15) = DicArry(a, 0) Then '重複なしの番号があるばあい必要データ抜き取り
      itti = a 'DicArryの辞書No
      For dicCount = 1 To 16
        temp(itti, dicCount) = ListHist(b, dicCount) '元配列から必要データ抜き取り
      Next dicCount
    End If
  Next b
Next a
'>>>>>>>
'Dim SH2 As Worksheet: Set SH2 = ThisWorkbook.Sheets("変更履歴_Backup")
'Dim LastRow2 As Long: LastRow2 = SH2.Cells(Rows.Count, 2).End(xlUp).Row
'>>>>>>>
'Stop

Dim SH2Clear As Range: Set SH2Clear = Range(SH.Cells(4, 1), SH.Cells(LastRow, 16))
SH2Clear.Clear
Dim Sh2Range As Range: Set Sh2Range = Range(SH.Cells(4, 1), SH.Cells(UBound(temp, 1) + 3, UBound(temp, 2)))
Sh2Range = temp

With SH.Cells
  .EntireColumn.AutoFit
  .Font.Name = "Meiryo UI"
  .Font.Size = 10
End With

Erase DicArry
Set dic = Nothing
End Sub

Sub 太枠線記入()
'選択範囲を囲う太枠線を追記する
    Selection.Borders(xlDiagonalDown).LineStyle = xlNone
    Selection.Borders(xlDiagonalUp).LineStyle = xlNone
    With Selection.Borders(xlEdgeLeft)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlMedium
    End With
    With Selection.Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlMedium
    End With
    With Selection.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlMedium
    End With
    With Selection.Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlMedium
    End With
    With Selection.Borders(xlInsideVertical)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    With Selection.Borders(xlInsideHorizontal)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With

End Sub

Sub 枠線リセット()

Application.ScreenUpdating = False '処理高速化のための画面更新停止


    With Selection.Interior
        .Pattern = xlNone
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With

    Selection.Font.Underline = xlUnderlineStyleNone
    Selection.Borders(xlDiagonalDown).LineStyle = xlNone
    Selection.Borders(xlDiagonalUp).LineStyle = xlNone
    With Selection.Borders(xlEdgeLeft)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    With Selection.Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    With Selection.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    With Selection.Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    With Selection.Borders(xlInsideVertical)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    With Selection.Borders(xlInsideHorizontal)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    
     Columns("AC:AC").Clear '梱包番号消去
     
    Dim i As Long
    For i = 2 To Cells(rows.count, 25).End(xlUp).row 'フリー反り結果まで消さない様書き換え
     If Cells(i, 25) = "板厚公差外" Then
        Cells(i, 25) = Replace(Cells(i, 25), "板厚公差外", "")
     ElseIf Cells(i, 25) = "厚公差外" Then
        Cells(i, 25) = Replace(Cells(i, 25), "厚公差外", "")
     ElseIf Cells(i, 25) = "歪公差外" Then
        Cells(i, 25) = Replace(Cells(i, 25), "歪公差外", "")
     ElseIf Cells(i, 25) = "寸法公差外" Then
        Cells(i, 25) = Replace(Cells(i, 25), "寸法公差外", "")
     ElseIf Cells(i, 25) = "厚・歪公差外" Then
        Cells(i, 25) = Replace(Cells(i, 25), "厚・歪公差外", "")
     End If
     Next i
    
     Columns("A:AA").Font.Color = RGB(0, 0, 0) '中精度チェックで変わった文字色を戻す
Application.ScreenUpdating = True '処理高速化のための画面更新再開

End Sub

Public Sub 強調表示()

'初期化****************************
    '列数の数列化
    ColBuf(1) = 12
    ColBuf(2) = 13
    
    ColBuf(3) = 16
    ColBuf(4) = 17
    
    ColBuf(5) = 18
    ColBuf(6) = 19
   
'各min,max初期値の記憶*************
    For b = 1 To 6
      MMBuf(b) = Cells(x, ColBuf(b))
      RowBuf(b) = x
    Next b
'**********************************

'各最小値、最大値のある行番号を取得する
For b = 1 To 6 '対象列番号回し
  For y = 1 To a '対象行番号回し
    If b = 1 Or b = 3 Or b = 5 Then  '最小値判断
  
       If MMBuf(b) >= Cells(x + y - 1, ColBuf(b)) And Cells(x + y - 1, ColBuf(b)) <> "" Then
          MMBuf(b) = Cells(x + y - 1, ColBuf(b))
          RowBuf(b) = x + y - 1
       'Or Cells(x + y - 1, ColBuf(b)) <> ""
       ElseIf Cells(x + y - 1, ColBuf(b)) = "" And MMBuf(b) = "" Then '対象セルが空白且つ変数MMBuf(b)が空の場合
         MMBuf(b) = 1000000 '変数MMBuf(b)に仮数値1000000を代入する
       End If
   
    Else '最大値判断
        If MMBuf(b) <= Cells(x + y - 1, ColBuf(b)) Then
          MMBuf(b) = Cells(x + y - 1, ColBuf(b))
          RowBuf(b) = x + y - 1
          
        End If
    End If
  Next y
Next b

EndRow = Cells(rows.count, 1).End(xlUp).row
endCol = Cells(rows.count, 1).End(xlToRight).row

'記憶した行番号から、読みだして強調表示する
For b = 1 To 6
  For z = 3 To 7
    With UserForm3
      If .CheckBox1 = True Then
        Cells(RowBuf(b), ColBuf(b)).Font.Underline = xlUnderlineStyleSingle
      End If
      If .CheckBox2 = True Then
        Cells(RowBuf(b), ColBuf(b)).Interior.Color = RGB(.TextBox1.text, .TextBox2.text, .TextBox3.text)
      End If
      If .CheckBox3 = True Then
        Cells(EndRow + z, ColBuf(b)) = MMBuf(b)
      End If
    End With
  Next z
Next b
End Sub

Sub 強調表示中()

'初期化****************************
    '列数の数列化
    ColBuf(1) = 12
    ColBuf(2) = 13
    ColBuf(3) = 16
    ColBuf(4) = 17
    ColBuf(5) = 18
    ColBuf(6) = 19
   
'各min,max初期値の記憶*************
    For b = 1 To 6
    MMBuf(b) = Cells(x, ColBuf(b))
    RowBuf(b) = x
    Next b
'**********************************

'各最小値、最大値のある行番号を取得する
For b = 1 To 6 '対象列番号回し
  For y = 1 To a '対象行番号回し
    If b = 1 Or b = 3 Or b = 5 Then  '最小値判断
  
     If MMBuf(b) >= Cells(x + y - 1, ColBuf(b)) And Cells(x + y - 1, ColBuf(b)) <> "" Then
          MMBuf(b) = Cells(x + y - 1, ColBuf(b))
          RowBuf(b) = x + y - 1
       'Or Cells(x + y - 1, ColBuf(b)) <> ""
        ElseIf Cells(x + y - 1, ColBuf(b)) = "" And MMBuf(b) = "" Then '対象セルが空白且つ変数MMBuf(b)が空の場合
         MMBuf(b) = 1000000 '変数MMBuf(b)に仮数値1000000を代入する
        End If
   
    Else '最大値判断
        If MMBuf(b) <= Cells(x + y - 1, ColBuf(b)) Then
          MMBuf(b) = Cells(x + y - 1, ColBuf(b))
          RowBuf(b) = x + y - 1
          
        End If
    End If
  Next y
Next b

EndRow = Cells(rows.count, 1).End(xlUp).row
endCol = Cells(rows.count, 1).End(xlToRight).row

'記憶した行番号から、読みだして強調表示する
For b = 1 To 6
 
  With UserForm3
  If .CheckBox1 = True Then
    Cells(RowBuf(b), ColBuf(b)).Font.Underline = xlUnderlineStyleSingle
    'Cells(EndRow + 8, ColBuf(b)) = Cells(RowBuf(b), ColBuf(b))
  End If
  If .CheckBox2 = True Then
    Cells(RowBuf(b), ColBuf(b)).Interior.Color = RGB(.TextBox1, .TextBox2, .TextBox3)
  End If
  End With
 
Next b

End Sub

Public Sub 重量計算()
'**************************************日報出力で使用***********************************************
If WsCheck("日報") = False Then
  MsgBox "日報を出力しなさい "
  Exit Sub
End If
Dim ws日報 As Worksheet: Set ws日報 = ThisWorkbook.Sheets("日報")
If WsCheck("帳票") = False Then
  MsgBox "帳票を出力しなさい "
  Exit Sub
End If
Dim ws帳票 As Worksheet: Set ws帳票 = ThisWorkbook.Sheets("帳票")
Dim tkg As Double
Dim x As Single: x = ws日報.Cells(4, 5)  '厚
Dim y As Single: y = ws日報.Cells(4, 6)  '巾
Dim z As Single: z = ws日報.Cells(4, 7) '丈
Dim s As Long:   s = ws日報.Cells(8, 3) '総枚数
Dim U As Single
'**************比重
If ws帳票.Cells(2, 5) = "52S" Or ws帳票.Cells(2, 5) = "F52S" Then
 U = 2.68
ElseIf ws帳票.Cells(2, 5) = "995" Or ws帳票.Cells(2, 5) = "997B" Then
 U = 2.71
ElseIf ws帳票.Cells(2, 5) = "17S" Or ws帳票.Cells(2, 5) = "N17S" Then
 U = 2.78
ElseIf ws帳票.Cells(2, 5) = "U74S" Then
 U = 2.77
ElseIf ws帳票.Cells(2, 5) = "NP56" Then
 U = 2.65
ElseIf ws帳票.Cells(2, 5) = "61S" Or ws帳票.Cells(2, 5) = "R61S" Then
 U = 2.7
Else
 U = 2.68
End If
'*******************

tkg = x * y * z * U / 10 ^ 6

ws日報.Cells(9, 3) = Format$(Application.RoundDown((tkg * s), 2), "0.000") '切り捨て
ws日報.Cells(10, 3) = Format$(Application.RoundDown((tkg), 2), "0.000")
End Sub
Sub 重量計算2()
'***********************************UserForm5で使用*****************************
 Dim tkg As Double
 Dim ttk As Double
 Dim tttk As Double
 Dim x As Single
 Dim y As Single
 Dim z As Single
 Dim U As Single
 Dim o As Single
 
     o = UserForm5.TextBox1
     x = UserForm5.Label9 '厚
     y = UserForm5.Label10 '巾
     z = UserForm5.Label11 '丈

 '**************比重
 If UserForm1.Label22 = "52S" Or UserForm1.Label22 = "F52S" Then
 U = 2.68
 ElseIf UserForm1.Label22 = "995" Or UserForm1.Label22 = "997B" Then
 U = 2.71
 ElseIf UserForm1.Label22 = "17S" Or UserForm1.Label22 = "N17S" Then
 U = 2.78
 ElseIf UserForm1.Label22 = "U74S" Then
 U = 2.77
 ElseIf UserForm1.Label22 = "NP56" Then
 U = 2.65
 ElseIf UserForm1.Label22 = "61S" Or UserForm1.Label22 = "R61S" Then
 U = 2.7
 Else
 U = 2.68
 End If
 '*******************
 
 tkg = x * y * z * U / 10 ^ 6
 ttk = 1550 / tkg
 tttk = 1060 / tkg
 
 Sheets("板厚補正値").Cells(58, 2) = Format$(Application.RoundDown((tkg), 2), "0.000") '単重
 Sheets("板厚補正値").Cells(59, 2) = Format$(Application.Round(ttk, "0"))
 Sheets("板厚補正値").Cells(60, 2) = Format$(Application.Round(tttk, "0"))
 Sheets("板厚補正値").Cells(61, 2) = Format$(Sheets("板厚補正値").Cells(58, 2) * Sheets("板厚補正値").Cells(59, 2), "0.0")
 Sheets("板厚補正値").Cells(62, 2) = Format$(Sheets("板厚補正値").Cells(58, 2) * Sheets("板厚補正値").Cells(60, 2), "0.0")
 Sheets("板厚補正値").Cells(63, 2) = Format$(x * Sheets("板厚補正値").Cells(59, 2), "0.0") '高さ
 Sheets("板厚補正値").Cells(64, 2) = Format$(x * Sheets("板厚補正値").Cells(60, 2), "0.0")
 
 UserForm5.Label14 = "単重" & " " & " " & Sheets("板厚補正値").Cells(58, 2) & "Kg"
 UserForm5.Label16 = Sheets("板厚補正値").Cells(59, 2) & "枚"
 UserForm5.Label19 = Sheets("板厚補正値").Cells(60, 2) & "枚"
 UserForm5.Label30 = Sheets("板厚補正値").Cells(63, 2) & "mm"
 UserForm5.Label31 = Sheets("板厚補正値").Cells(64, 2) & "mm"
 
 UserForm5.Label22 = Format$((tkg * o), "0") & "Kg" 'テキストボックスで変動
 UserForm5.Label26 = "検算" & " " & " " & Sheets("板厚補正値").Cells(61, 2) & "Kg"
 UserForm5.Label27 = "検算" & " " & " " & Sheets("板厚補正値").Cells(62, 2) & "Kg"
 UserForm5.Label32 = Format$((x * o), "0.0") & "mm"
 UserForm5.L15 = Val(Sheets("板厚補正値").Cells(58, 2)) * Val(Sheets("板厚補正値").Cells(59, 2))
 UserForm5.L10 = Val(Sheets("板厚補正値").Cells(58, 2)) * Val(Sheets("板厚補正値").Cells(60, 2))
End Sub

Public Sub 日報書き込み()
Dim i As Long, a As Long: a = 0
Dim b As Single, c As Single, D As Single, e As Single, f As Single

Call AddWS("日報")
Dim ws日報 As Worksheet: Set ws日報 = ThisWorkbook.Sheets("日報")
If WsCheck("帳票") = False Then
  MsgBox "帳票を出力しなさい "
  Exit Sub
End If
Dim ws帳票 As Worksheet: Set ws帳票 = ThisWorkbook.Sheets("帳票")
Dim EndRow As Long: EndRow = ws帳票.Cells(ws帳票.rows.count, 2).End(xlUp).row ' 最終行

 ' ヘッダー情報
 With ws日報
     .Cells(1, 1) = "AIM　検査実績"
     .Cells(3, 2) = "ﾛｯﾄ№": .Cells(3, 3) = "材質": .Cells(3, 4) = "調質"
     .Cells(5, 2) = "用途名": .Cells(3, 5) = "板厚": .Cells(3, 6) = "板幅": .Cells(3, 7) = "板丈"
     .Cells(12, 2) = "開始、終了日時": .Cells(12, 7) = "休憩": .Cells(12, 8) = "12:00～13:00"
     .Cells(17, 2) = "高精度": .Cells(17, 4) = "枚"
     .Cells(19, 2) = "中精度": .Cells(19, 4) = "枚"
     .Cells(25, 2) = "NG": .Cells(25, 4) = "枚"
     .Cells(8, 2) = "総枚数": .Cells(8, 4) = "枚"
     .Cells(20, 2) = "不合格理由"
     .Cells(21, 2) = "板厚（min/max）": .Cells(21, 4) = "枚"
     .Cells(22, 2) = "歪": .Cells(22, 4) = "枚"
     .Cells(23, 2) = "板厚＆歪": .Cells(23, 4) = "枚"
     .Cells(26, 2) = "不良理由"
     .Cells(27, 2) = "板厚公差外": .Cells(27, 4) = "枚"
     .Cells(28, 2) = "歪公差外": .Cells(28, 4) = "枚"
     .Cells(29, 2) = "板厚＆歪公差外": .Cells(29, 4) = "枚"
     .Cells(30, 2) = "寸法公差外": .Cells(30, 4) = "枚"
     .Cells(31, 2) = "外観異常": .Cells(31, 4) = "枚"
     .Cells(1, 8) = "検査員"
     .Cells(9, 2) = "総重量": .Cells(9, 4) = "KG"
     .Cells(10, 2) = "1枚重量": .Cells(10, 4) = "KG"
 End With

 ' 帳票データの転記
 With ws帳票
     ws日報.Cells(4, 2) = Mid(.Cells(1, 44), 1, 7) 'LOT
     ws日報.Cells(4, 3) = .Cells(2, 5) '材質
     ws日報.Cells(4, 4) = .Cells(2, 6) '調質
     ws日報.Cells(6, 2) = .Cells(2, 8) '用途
     ws日報.Cells(4, 5) = .Cells(2, 9)  '厚
     ws日報.Cells(4, 6) = .Cells(2, 10) '幅
     ws日報.Cells(4, 7) = .Cells(2, 11) '丈
 End With

  ws日報.Cells(4, 5).NumberFormatLocal = "0.000_ "
  ws日報.Range(ws日報.Cells(4, 6), ws日報.Cells(4, 7)).NumberFormatLocal = "0.0_ "
  ws日報.Range(ws日報.Cells(9, 3), ws日報.Cells(10, 3)).NumberFormatLocal = "0.00_ "
  
 ' 高精度チェック
 If UserForm1.OptionButton19 = True Then ws日報.Cells(6, 2) = "高精度プレート"

 ' 日時
  ws日報.Cells(13, 2) = Application.WorksheetFunction.Min(ws帳票.Range("BF:BF"))
  ws日報.Cells(15, 2) = Application.WorksheetFunction.Max(ws帳票.Range("BG:BG"))
  ws日報.Range(ws日報.Cells(13, 2), ws日報.Cells(15, 2)).NumberFormatLocal = "yyyy/mm/dd;@"

 ' 枚数・不合格・不良
 With ws日報
     .Cells(17, 3) = ws帳票.Cells(EndRow + 3, 5)
     .Cells(19, 3) = ws帳票.Cells(EndRow + 4, 5)
     .Cells(25, 3) = ws帳票.Cells(EndRow + 5, 5)
     .Cells(21, 3) = ws帳票.Cells(EndRow + 6, 5)
     .Cells(22, 3) = ws帳票.Cells(EndRow + 7, 5)
     .Cells(23, 3) = ws帳票.Cells(EndRow + 8, 5)
     .Cells(8, 3) = ws帳票.Range("A1").End(xlDown).row - 1

     .Cells(27, 3) = ws帳票.Cells(EndRow + 10, 5)
     .Cells(28, 3) = ws帳票.Cells(EndRow + 11, 5)
     .Cells(29, 3) = ws帳票.Cells(EndRow + 12, 5)
     .Cells(30, 3) = ws帳票.Cells(EndRow + 14, 5) + ws帳票.Cells(EndRow + 15, 5)
     .Cells(31, 3) = ws帳票.Cells(EndRow + 13, 5)
 End With

 ' スポット処理
 If ws帳票.Cells(EndRow + 20, 5) > 0.999 Then
     With ws日報
         .Cells(32, 2) = "オーダー無　スポット処理"
         .Cells(32, 3) = ws帳票.Cells(EndRow + 20, 5)
         .Cells(32, 4) = "枚"
     End With
 End If

 ' 作業区分表示
 With UserForm1
     If .OptionButton21 Then
         ws日報.Cells(17, 8) = "選別"
     ElseIf .OptionButton22 Then
         ws日報.Cells(17, 8) = "VC作業"
         ws日報.Cells(18, 2) = ws帳票.Cells(EndRow + 17, 4)
         ws日報.Cells(18, 2).Interior.Color = RGB(255, 150, 150)
     ElseIf .OptionButton27 Then
         ws日報.Cells(17, 8) = "梱包"
     End If
 End With

 ' ユーザー名入力
 Select Case True
     Case UserForm1.OptionButton23: ws日報.Cells(1, 9) = "吉井"
     Case UserForm1.OptionButton24: ws日報.Cells(1, 9) = "加賀谷"
     Case UserForm1.OptionButton25: ws日報.Cells(1, 9) = "梶田"
     Case UserForm1.OptionButton6:  ws日報.Cells(1, 9) = "森川"
     Case UserForm1.OptionButton26: ws日報.Cells(1, 9) = "山田(有)"
 End Select

 ' 高精度 → 中精度への処理表示
 If ws帳票.Cells(2, 7) Like "H1*" Or UserForm1.OptionButton19 = True Then
     If ws帳票.Cells(EndRow + 21, 5) > 0.999 Then
         ws日報.Cells(33, 2) = "・高精度の必要量が取れた為"
         ws日報.Cells(34, 2) = "　中精度処理"
         ws日報.Cells(34, 3) = ws帳票.Cells(EndRow + 21, 5)
         ws日報.Cells(34, 4) = "枚"
     End If
 End If

 ' 歪測定 抜き取り検査
 If ws帳票.Cells(EndRow + 19, 5) > 0.999 Then
     ws日報.Cells(35, 2) = "・歪測定　抜き取り検査"
     ws日報.Cells(35, 3) = ws帳票.Cells(EndRow + 19, 5)
     ws日報.Cells(35, 4) = "枚"
 End If

 ' 高精度のJIS対応以外 → 高中廃表記変更
 Dim 用途コード As String: 用途コード = ws帳票.Cells(2, 7)

 If Not (用途コード = "H162" Or 用途コード = "H191" Or 用途コード = "H241" Or 用途コード = "H242" Or UserForm1.OptionButton19 = True) Then
     With ws日報.Cells(17, 2)
         .Value = "良品"
         .Characters(1, 2).PhoneticCharacters = "リョウヒン"
     End With
    ws日報.Cells(17, 3) = ws帳票.Cells(EndRow + 3, 5)
    ws日報.Range(ws日報.Cells(19, 2), ws日報.Cells(23, 5)).ClearContents
    ws日報.Range(ws日報.Cells(19, 2), ws日報.Cells(23, 5)).Borders.LineStyle = xlNone
 End If

 ' スポット処理が存在する場合の罫線装飾
 If ws日報.Cells(32, 3) > 1 Then
     With ws日報.Range(ws日報.Cells(32, 2), ws日報.Cells(32, 5))
        .Borders(xlEdgeLeft).LineStyle = xlContinuous
        .Borders(xlEdgeTop).LineStyle = xlDash
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeRight).LineStyle = xlContinuous
     End With
 End If
 '==================================================
 ' 数値取得（不良・重量関連）
 b = ws日報.Cells(10, 3) ' 1枚重量
 c = ws日報.Cells(27, 3) ' 板厚公差外
 D = ws日報.Cells(28, 3) ' 歪公差外
 f = ws日報.Cells(30, 3) ' 寸法公差外
 e = ws日報.Cells(31, 3) ' 外観異常

 ' 異常ロットチェック
 If ws日報.Cells(25, 3).Value > 0.999 Then
     If b * c >= 150 Then
         MsgBox "異常ﾛｯﾄ必要"
         ws日報.Cells(27, 3).Interior.Color = RGB(255, 150, 150)
     End If
     If b * D >= 150 Then
         MsgBox "異常ﾛｯﾄ必要"
         ws日報.Cells(28, 3).Interior.Color = RGB(255, 150, 150)
     End If
     If b * f >= 150 Then
         MsgBox "異常ﾛｯﾄ必要"
         ws日報.Cells(30, 3).Interior.Color = RGB(255, 150, 150)
     End If
     If b * e >= 150 Then
         MsgBox "同一外観不良なら異常ﾛｯﾄ必要"
         ws日報.Cells(31, 3).Interior.Color = RGB(255, 150, 150)
     End If
 End If

 ' 用途名の正規化
 With ws日報.Cells(6, 2)
     Select Case Trim(.Value)
         Case "板厚高精度":      .Value = "板厚高精度プレート"
         Case "平坦度高精度":    .Value = "平坦度高精度プレート"
         Case "高精度プレ－ト":  .Value = "高精度プレート"
         Case "中精度プレ－ト":  .Value = "中精度プレート"
     End Select
 End With

 ' 高中廃と総数チェック
 With ws日報
     If .Cells(17, 3) + .Cells(19, 3) + .Cells(25, 3) <> .Cells(8, 3) Then
         MsgBox "総枚数と高、中、廃の合計が合いません"
         .Cells(8, 2).Interior.Color = vbYellow
     End If

     If .Cells(19, 3) < Application.WorksheetFunction.Max(.Cells(21, 3), .Cells(22, 3), .Cells(23, 3), .Cells(34, 3)) Then
         MsgBox "不合格理由枚数が中精度枚数を超えています"
         .Range(ws日報.Cells(19, 2), ws日報.Cells(23, 5)).Interior.Color = vbYellow
     End If

     If .Cells(25, 3) < Application.WorksheetFunction.Max(.Cells(27, 3), .Cells(28, 3), .Cells(29, 3), .Cells(30, 3), .Cells(31, 3), .Cells(32, 3)) Then
         MsgBox "不良理由枚数がNG枚数を超えています"
         .Range(ws日報.Cells(25, 2), ws日報.Cells(31, 5)).Interior.Color = vbYellow
     End If
 End With
 
  Call 重量計算
  
 ' フォント・全体書式・印刷設定
 With ws日報.Cells
    .Font.Name = "Meiryo UI"
    .Font.Size = 15
    .HorizontalAlignment = xlLeft
    .WrapText = False
    .MergeCells = False
    .Cells.EntireColumn.AutoFit
 End With
  ws日報.Columns("A:A").ColumnWidth = 5
  ws日報.Columns("B:B").ColumnWidth = 30
  ws日報.rows("2:2").RowHeight = 110
  
  Call 日報罫線
  ws日報.Cells(34, 3).Borders(xlEdgeBottom).LineStyle = xlNone '関数処理めんどい
  If Not (用途コード = "H162" Or 用途コード = "H191" Or 用途コード = "H241" Or 用途コード = "H242" Or UserForm1.OptionButton19 = True) Then
     ws日報.Range(ws日報.Cells(19, 2), ws日報.Cells(23, 5)).ClearContents
     ws日報.Range(ws日報.Cells(19, 2), ws日報.Cells(23, 5)).Borders.LineStyle = xlNone
  End If



 With ActiveWindow
     .View = xlPageBreakPreview
 End With
With ws日報
    .Activate
    ActiveWindow.ScrollColumn = 1
    ActiveWindow.ScrollRow = 1 '行も一番上
End With
Application.PrintCommunication = False
 With ws日報.PageSetup
     .PrintArea = "$A$1:$J$39"
     .PaperSize = xlPaperA4
     .orientation = xlPortrait
     .FitToPagesWide = 1
     .FitToPagesTall = 1
     .TopMargin = 0
     .BottomMargin = 0
     .LeftMargin = 0
     .RightMargin = 0
'     .RightHeader = "&D  印刷　"
 End With
 Application.PrintCommunication = True
 Application.ScreenUpdating = True
End Sub
Public Sub 日報罫線()
' 罫線を引く範囲の配列
Dim ranges(8) As String
ranges(0) = "B3:G4"
ranges(1) = "B5:B6"
ranges(2) = "B8:D10"
ranges(3) = "B17:D17"
ranges(4) = "B19:D19"
ranges(5) = "B25:D25"
ranges(6) = "B21:D23"
ranges(7) = "B27:D31"
ranges(8) = "H1:I1"
' 各範囲に標準の罫線を適用
Dim i As Integer
For i = 0 To 8
    Call 罫線設定(ranges(i), True)
Next i

' B12:I15は内側の罫線なし
Call 罫線設定("B12:I15", False)
Call 罫線設定("H1:I1", False)

' C17:C31の書式設定と部分罫線
Call C列書式設定("C8:C10")
Call C列書式設定("C17:C34")
End Sub

Private Sub 罫線設定(rangeAddress As String, includeInside As Boolean)
Dim rng As Range
Set rng = Range(rangeAddress)

' 対角線を削除
With rng
  .Borders(xlDiagonalDown).LineStyle = xlNone
  .Borders(xlDiagonalUp).LineStyle = xlNone
End With

' 外枠の罫線を設定
With rng.Borders
  .Item(xlEdgeLeft).LineStyle = xlContinuous
  .Item(xlEdgeTop).LineStyle = xlContinuous
  .Item(xlEdgeBottom).LineStyle = xlContinuous
  .Item(xlEdgeRight).LineStyle = xlContinuous
  .ColorIndex = 0
  .TintAndShade = 0
  .Weight = xlThin
End With

' 内側の罫線設定（必要な場合のみ）
If includeInside Then
  With rng.Borders
      .Item(xlInsideVertical).LineStyle = xlContinuous
      .Item(xlInsideHorizontal).LineStyle = xlContinuous
  End With
Else
  rng.Borders(xlInsideVertical).LineStyle = xlNone
  rng.Borders(xlInsideHorizontal).LineStyle = xlNone
End If
End Sub

Private Sub C列書式設定(rangeAddress As String)
Dim rng As Range
Set rng = Range(rangeAddress)

' セルの書式設定
With rng
  .HorizontalAlignment = xlRight
  .VerticalAlignment = xlCenter
  .WrapText = False
  .orientation = 0
  .AddIndent = False
  .IndentLevel = 0
  .ShrinkToFit = False
  .ReadingOrder = xlContext
  .MergeCells = False
End With

' 罫線設定（上下のみ）
With rng
  .Borders(xlDiagonalDown).LineStyle = xlNone
  .Borders(xlDiagonalUp).LineStyle = xlNone
  .Borders(xlEdgeRight).LineStyle = xlNone
  .Borders(xlInsideVertical).LineStyle = xlNone
End With

With rng.Borders(xlEdgeTop)
  .LineStyle = xlContinuous
  .ColorIndex = 0
  .TintAndShade = 0
  .Weight = xlThin
End With

With rng.Borders(xlEdgeBottom)
  .LineStyle = xlContinuous
  .ColorIndex = 0
  .TintAndShade = 0
  .Weight = xlThin
End With
End Sub
Public Sub 斜線(対象範囲 As Range)
' 右下から左上への斜線のみ描画（左上→右下は非表示）
With 対象範囲
  .Borders(xlDiagonalDown).LineStyle = xlNone
  With .Borders(xlDiagonalUp)
      .LineStyle = xlContinuous
      .ColorIndex = 0
      .TintAndShade = 0
      .Weight = xlThin
  End With
  With .Borders(xlEdgeLeft)
      .LineStyle = xlContinuous
      .ColorIndex = 0
      .TintAndShade = 0
      .Weight = xlThin
  End With
  With .Borders(xlEdgeTop)
      .LineStyle = xlContinuous
      .ColorIndex = 0
      .TintAndShade = 0
      .Weight = xlThin
  End With
  With .Borders(xlEdgeBottom)
      .LineStyle = xlContinuous
      .ColorIndex = 0
      .TintAndShade = 0
      .Weight = xlThin
  End With
  With .Borders(xlEdgeRight)
      .LineStyle = xlContinuous
      .ColorIndex = 0
      .TintAndShade = 0
      .Weight = xlThin
  End With
  .Borders(xlInsideVertical).LineStyle = xlNone
  .Borders(xlInsideHorizontal).LineStyle = xlNone
End With
End Sub

Sub 梱包実績()


If UserForm1.TextBox1 = 1 Then
 Call 実績日報表コピー

 rows("1:3").RowHeight = 21
 rows("4:4").RowHeight = 13.5
 rows("5:7").RowHeight = 19
 rows("8:18").RowHeight = 33
 rows("19:19").RowHeight = 9
 rows("20:25").RowHeight = 18
 Columns("Q:Q").ColumnWidth = 11.25
 Columns("R:S").ColumnWidth = 10.25
 
Range("A8:J18").Select
    With Selection
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = False
        .orientation = 0
        .AddIndent = False
        .IndentLevel = 0
        .ShrinkToFit = False
        .ReadingOrder = xlContext
        .MergeCells = False
    End With
    
Range("D8:D18").Select
   With Selection
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .WrapText = False
        .orientation = 0
        .AddIndent = False
        .IndentLevel = 0
        .ShrinkToFit = False
        .ReadingOrder = xlContext
        .MergeCells = False
    End With
    
    Application.PrintCommunication = True
    Application.PrintCommunication = False
    With ActiveSheet.PageSetup
        .PrintTitleRows = ""
        .PrintTitleColumns = ""
    End With
    Application.PrintCommunication = True
    ActiveSheet.PageSetup.PrintArea = "$A$1:$S$25"
    Application.PrintCommunication = False
    With ActiveSheet.PageSetup
        .CenterHorizontally = True
        .CenterVertically = True
        .ScaleWithDocHeaderFooter = True
        .AlignMarginsHeaderFooter = True
        .LeftMargin = Application.InchesToPoints(0.5)
        .RightMargin = Application.InchesToPoints(0.5)
        .TopMargin = Application.InchesToPoints(0.7)
        .BottomMargin = Application.InchesToPoints(0)
        .HeaderMargin = Application.InchesToPoints(0)
        .FooterMargin = Application.InchesToPoints(0)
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

Range("A1:S25").Select
ActiveWindow.Zoom = 80
End If

End Sub

Sub 実績日報表コピー()
    
    Dim buf As String, wb As Workbook

    Const TARGET As String = "C:\実績日報表.xlsx"
    'ファイル存在チェック
    buf = Dir(TARGET)
    If buf = "" Then
       MsgBox taeget & vbCrLf & "は存在しません", vbExclamation
      Exit Sub
    End If
    
   '同名チェック
   For Each wb In Workbooks
      If wb.Name = buf Then
       MsgBox taeget & vbCrLf & "は開かれています", vbExclamation
      Exit Sub
      End If
      
    Next wb
    
   'ブック開く
  Workbooks.Open TARGET
  
    Windows("実績日報表.xlsx").Activate
    Cells.Select
    Selection.Copy
    
    Windows("厚板校正・データ.xlsm").Activate
    Cells.Select
    Selection.PasteSpecial Paste:=xlPasteAllUsingSourceTheme, Operation:=xlNone _
        , SkipBlanks:=False, Transpose:=False
        
   Application.CutCopyMode = False
 
  Workbooks("実績日報表.xlsx").Close
End Sub

Sub 実績入力()

'====================================================================日付の設定
 EndRow = Sheets("帳票").Cells(rows.count, 1).End(xlUp).row
 Dim DT As String
 Dim strDate As String
 strDate = Format$(Date, "yyyy""年""m""月""d""日"";@")
 DT = DateAdd("d", -1, Date) '==========================夜勤の日付またぎ前日扱い
 Dim i As Long
 
With Sheets("梱包実績日報")
 If UserForm1.TextBox1 = 1 Then '***************************************1
     score1 = Application.InputBox((.Cells(8, 1)) & " " & "検入枚数")
   If score1 = False Then
     Exit Sub
   ElseIf score1 = "" Then
     Exit Sub
   Else
     .Cells(1, 3) = strDate
     .Cells(2, 3) = "AIM"
     If Hour(Time) >= 0 And Hour(Time) <= 7 Then '==========================夜勤の日付またぎ前日扱い　0時以降7時未満
      Cells(1, 3) = Format$(DT, "yyyy""年""m""月""d""日"";@")
     End If
     
     'Day(Date) & "日" DateAdd("d", -1, Date) & "日"Year(Date)
     .Cells(8, 1) = Mid(LOTINFO(1), 1, 8) 'ロットNO
     .Cells(8, 1) = Mid(Cells(8, 1), 1, 7) 'テスト材アルファベットを消す
      Sheets("梱包実績日報").Cells(8, 9) = score1
     .Cells(8, 2) = UserForm1.Label22 '材質
     .Cells(8, 3) = UserForm1.Label19 '調質
     .Cells(8, 4) = Format$(UserForm1.Label9, "0.00") & " " & "×" & " " & UserForm1.Label10 & " " & "×" & " " & UserForm1.Label11
      If UserForm1.OptionButton21 = True Then
      Cells(8, 17) = UserForm1.Label13 & "選別" '用途名
      '***********************************用途書き換え
         If .Cells(8, 17) = "板厚高精度              選別" Then
           .Cells(8, 17) = Replace(.Cells(8, 17), "板厚高精度              ", "板厚高精度プレート  ")
         ElseIf .Cells(8, 17) = "平坦度高精度             選別" Then
            .Cells(8, 17) = Replace(.Cells(8, 17), "平坦度高精度             ", "平坦度高精度プレート　　")
         ElseIf .Cells(8, 17) = "高精度プレ－ト          選別" Then
            .Cells(8, 17) = Replace(.Cells(8, 17), "高精度プレ－ト          ", "高精度プレート　　")
         End If
      ElseIf UserForm1.OptionButton22 = True Then
      .Cells(8, 17) = "上" & " " & " " & UserForm1.Label37 & Chr(10) & "下" & " " & " " & UserForm1.Label38  'VC
      ElseIf UserForm1.OptionButton27 = True Then
      .Cells(8, 17) = UserForm1.Label13 & "梱包" '梱包作業
      ElseIf UserForm1.OptionButton28 = True Then
      .Cells(8, 17) = "技革品検査"  '技革品作業
      End If
    End If
 Else
   i = UserForm1.TextBox1
     score1 = Application.InputBox((.Cells(7 + i, 1)) & " " & "検入枚数")
   If score1 = False Then
     Exit Sub
   ElseIf score1 = "" Then
     Exit Sub
   Else
     .Cells(7 + i, 1) = Mid(LOTINFO(1), 1, 8) 'ロットNO
     .Cells(7 + i, 1) = Mid(Cells(7 + i, 1), 1, 7) 'テスト材アルファベットを消す
      Sheets("梱包実績日報").Cells(7 + i, 9) = score1
     .Cells(7 + i, 2) = UserForm1.Label22 '材質
     .Cells(7 + i, 3) = UserForm1.Label19 '調質
     .Cells(7 + i, 4) = Format$(UserForm1.Label9, "0.00") & " " & "×" & " " & UserForm1.Label10 & " " & "×" & " " & UserForm1.Label11
      If UserForm1.OptionButton21 = True Then
       .Cells(7 + i, 17) = UserForm1.Label13 & "選別" '用途名
      '***********************************用途書き換え
         If .Cells(7 + i, 17) = "板厚高精度              選別" Then
           .Cells(7 + i, 17) = Replace(.Cells(7 + i, 17), "板厚高精度              ", "板厚高精度プレート  ")
         ElseIf .Cells(7 + i, 17) = "平坦度高精度             選別" Then
            .Cells(7 + i, 17) = Replace(.Cells(7 + i, 17), "平坦度高精度             ", "平坦度高精度プレート　　")
         ElseIf .Cells(7, 17) = "高精度プレ－ト          選別" Then
            .Cells(7 + i, 17) = Replace(.Cells(7 + i, 17), "高精度プレ－ト          ", "高精度プレート　　")
         End If
      ElseIf UserForm1.OptionButton22 = True Then
       .Cells(7 + i, 17) = "上" & " " & " " & UserForm1.Label37 & Chr(10) & "下" & " " & " " & UserForm1.Label38 'VC
      ElseIf UserForm1.OptionButton27 = True Then
       .Cells(7 + i, 17) = UserForm1.Label13 & "梱包" '梱包作業
      ElseIf UserForm1.OptionButton28 = True Then
       .Cells(7 + i, 17) = "技革品検査" '技革品作業
      End If
    End If
 End If
End With
 
End Sub

Sub 並び替え2()
'選別ではない時、板の並びは1枚目が一番下に行く
    ActiveWorkbook.Worksheets("帳票").Sort.SortFields.Clear
    ActiveWorkbook.Worksheets("帳票").Sort.SortFields.Add Key:=Range("A1:A60"), SortOn _
        :=xlSortOnValues, Order:=xlDescending, DataOption:=xlSortNormal
    With ActiveWorkbook.Worksheets("帳票").Sort
        .SetRange Range("A1:AQ60")
        .Header = xlYes
        .MatchCase = False
        .orientation = xlTopToBottom
        .SortMethod = xlPinYin
        .Apply
    End With
End Sub
 Sub 名前()
 If UserForm1.OptionButton23 = True Then
   Cells(3, 3) = "吉井"
  ElseIf UserForm1.OptionButton24 = True Then
   Cells(3, 3) = "加賀谷"
  ElseIf UserForm1.OptionButton25 = True Then
   Cells(3, 3) = "梶田"
  ElseIf UserForm1.OptionButton6 = True Then
   Cells(3, 3) = "森川"
  ElseIf UserForm1.OptionButton26 = True Then
   Cells(3, 3) = "山田(有)"
  Else
 End If
 End Sub
 
 Sub UF更新()
 Application.ScreenUpdating = False

 Sheets("帳票").Activate
 LastRow = Sheets("帳票").Range("A1").End(xlDown).row

 RowD = Cells(rows.count, 1).End(xlUp).row + 1 '最終行の下にある検査結果を2行消す
 Range("A" & RowD, "AB" & RowD + 1).Select
 Selection.ClearContents

 Call 再カウント '再カウント後　検査結果を表示しフォーム起動
 UserForm3.H0 = Sheets("帳票").Cells(LastRow + 3, 5) '高精度枚数
 UserForm3.M0 = Sheets("帳票").Cells(LastRow + 4, 5) '中精度枚数
 UserForm3.N0 = Sheets("帳票").Cells(LastRow + 5, 5) '廃棄枚数
 Call フォーム3起動

 Application.ScreenUpdating = True
 End Sub

Public Sub IMEOFF()
 Application.ScreenUpdating = False
  
  With Worksheets.Add
    With Range("A1").Validation
     .Add Type:=xlValidateInputOnly
     .IMEMode = xlIMEModeOff
    End With
  
    Application.DisplayAlerts = False '確認メッセージ抑止
     .Delete
    Application.DisplayAlerts = True '確認メッセージ表示
  End With
  
 Application.ScreenUpdating = True
End Sub
'任意のﾜｰｸｼｰﾄの存在ﾁｪｯｸ
Public Function WsCheck(ByRef WsName As String) As Boolean
Dim ws As Worksheet 'ﾜｰｸｼｰﾄ
WsCheck = False
For Each ws In ThisWorkbook.Worksheets
  If ws.Name = WsName Then
    WsCheck = True
    Exit For
  End If
Next ws
Set ws = Nothing
End Function
'選択した範囲は空かどうか。データが無い場合は中断
Public Sub EmptyRangeJudge(Optional tgtRange As Range, Optional Msg As String = "空のWorkSheet")
If Application.WorksheetFunction.countA(tgtRange) = 0 Then
'  MsgBox msg & "を参照しています。中断します。", vbExclamation
'  End
End If
End Sub
'最終行の取得
Public Function UR(Optional SH As Worksheet, Optional n As Long = 0) As Long
If SH Is Nothing Then Set SH = ActiveSheet
Dim tgtRange As Range
Call EmptyRangeJudge(SH.UsedRange)
Dim lDummy As Long '仕様上のバグ対策(xlLastCellがﾘｾｯﾄされない)
Select Case n
  Case 0 '(含む：書式設定、非表示行)
  
    Application.EnableEvents = False 'ｲﾍﾞﾝﾄSelectChange抑制
    lDummy = SH.UsedRange.row 'UsedRangeを無駄に使用して初期化
    SH.Unprotect
    UR = SH.Cells(1, 1).SpecialCells(xlLastCell).row
    Application.EnableEvents = True
  Case Else '(含まない：書式設定、非表示行)
    UR = SH.Cells(rows.count, n).End(xlUp).row
    Set tgtRange = Range(SH.Cells(1, n), SH.Cells(UR, n))
    Call EmptyRangeJudge(tgtRange, "空の列")
End Select
End Function
'最終列の取得
Public Function UC(Optional SH As Worksheet, Optional n As Long = 0) As Long
If SH Is Nothing Then Set SH = ActiveSheet
Call EmptyRangeJudge(SH.UsedRange)
Dim lDummy As Long '仕様上のバグ対策(xlLastCellがﾘｾｯﾄされない)
Dim tgtRange As Range
Select Case n
  Case 0 '(含む：書式設定、非表示列)
    Application.EnableEvents = False 'ｲﾍﾞﾝﾄSelectChange抑制
    lDummy = SH.UsedRange.Column 'UsedRangeを無駄に使用して初期化
    UC = SH.Cells(1, 1).SpecialCells(xlLastCell).Column
    Application.EnableEvents = True
  Case Else '(含まない：書式設定、非表示列)
    UC = SH.Cells(n, Columns.count).End(xlToLeft).Column
    Set tgtRange = Range(SH.Cells(1, 1), SH.Cells(n, UC))
    Call EmptyRangeJudge(tgtRange, "空の行")
End Select
End Function
'指定WSデータの2次元配列化
Public Function shDataGet(shName As String, Optional k As Long = 0) As Variant
Dim SH As Worksheet: Set SH = Worksheets(shName)
shDataGet = Range(SH.Cells(1, 1), SH.Cells(UR(SH), UC(SH, k)))
End Function
'指定WSデータの2次元配列化
Public Function UseWs(SH As Worksheet, Optional k As Long = 0) As Variant
UseWs = Range(SH.Cells(1, 1), SH.Cells(UR(SH), UC(SH, k)))
End Function

Function ReadCSVFile(ByVal filePath As String, Optional ByVal hasHeader As Boolean = False, Optional ByVal delimiter As String = ",") As Variant
' CSVファイルを2次元配列として読み込む関数
' 引数:
'   filePath: CSVファイルのフルパス
'   hasHeader: 先頭行をヘッダーとして扱うかどうか（デフォルトはFalse）
'   delimiter: 区切り文字（デフォルトはカンマ）

Dim fileNum As Integer
Dim fileContent As String
Dim lines() As String
Dim data() As Variant
Dim rowCount As Long
Dim colCount As Long
Dim i As Long, j As Long

' ファイルが存在しない場合はエラー
If Dir(filePath) = "" Then
  MsgBox "ファイルが見つかりません: " & filePath
  ReadCSVFile = Empty
  Exit Function
End If

' ファイルを開いて内容を読み取る
fileNum = FreeFile
Open filePath For Input As #fileNum
fileContent = Input(LOF(fileNum), #fileNum)
Close #fileNum

' 行ごとに分割
lines = Split(Replace(fileContent, vbCr, ""), vbLf)

' 空行を除去
Dim cleanedLines() As String
ReDim cleanedLines(0 To UBound(lines))
Dim cleanIndex As Long
cleanIndex = 0
For i = 0 To UBound(lines)
  If Trim(lines(i)) <> "" Then
      cleanedLines(cleanIndex) = lines(i)
      cleanIndex = cleanIndex + 1
  End If
Next i
ReDim Preserve cleanedLines(0 To cleanIndex - 1)

' データ行数と列数を決定
rowCount = UBound(cleanedLines) + 1

' ヘッダーを除外するかどうか
Dim startRow As Long
startRow = IIf(hasHeader, 1, 0)

' 列数を最初の行から決定
Dim firstRowItems As Variant
firstRowItems = Split(cleanedLines(0), delimiter)
colCount = UBound(firstRowItems) + 1

' データ配列を初期化
ReDim data(0 To rowCount - startRow - 1, 0 To colCount - 1)

' データを2次元配列に読み込む
For i = startRow To UBound(cleanedLines)
  Dim rowItems As Variant
  rowItems = Split(cleanedLines(i), delimiter)
  
  ' 列数が異なる行は無視
  If UBound(rowItems) + 1 = colCount Then
      For j = 0 To colCount - 1
          ' 引用符を除去（オプション）
          data(i - startRow, j) = Replace(Replace(rowItems(j), """", ""), "'", "")
      Next j
  End If
Next i

' 配列を返す
ReadCSVFile = data
End Function

Function SortArray(ByRef inputArray As Variant, ByVal sortColumn As Long, Optional ByVal isDescending As Boolean = False, Optional ByVal sortType As VbVarType = vbVariant) As Variant
' 2次元配列をソートする関数
' 引数:
'   inputArray: ソート対象の2次元配列
'   sortColumn: ソートに使用する列のインデックス
'   isDescending: 降順でソートするかどうか（デフォルトは昇順）
'   sortType: ソートする値の型（デフォルトは自動判定）

Dim tempArray As Variant
Dim rowCount As Long
Dim colCount As Long
Dim i As Long, j As Long, k As Long
Dim temp As Variant

' 入力配列の次元と要素数をチェック
If Not IsArray(inputArray) Then
  MsgBox "入力はVarian配列ではありません"
  SortArray = inputArray
  Exit Function
End If

' 2次元配列であることを確認
If Rank(inputArray) <> 2 Then
  MsgBox "入力は2次元配列である必要があります"
  SortArray = inputArray
  Exit Function
End If

rowCount = UBound(inputArray, 1) - LBound(inputArray, 1) + 1
colCount = UBound(inputArray, 2) - LBound(inputArray, 2) + 1

' ソート列のインデックスが範囲外の場合
If sortColumn < 0 Or sortColumn >= colCount Then
  MsgBox "ソート列のインデックスが無効です"
  SortArray = inputArray
  Exit Function
End If

' 配列をコピー
ReDim tempArray(LBound(inputArray, 1) To UBound(inputArray, 1), LBound(inputArray, 2) To UBound(inputArray, 2))
For i = LBound(inputArray, 1) To UBound(inputArray, 1)
  For j = LBound(inputArray, 2) To UBound(inputArray, 2)
      tempArray(i, j) = inputArray(i, j)
  Next j
Next i

' バブルソートアルゴリズム
For i = LBound(tempArray, 1) To UBound(tempArray, 1) - 1
  For j = LBound(tempArray, 1) To UBound(tempArray, 1) - i - 1
      Dim swapCondition As Boolean
      
      ' ソートの型と順序に応じて比較
      Select Case sortType
          Case vbString
              If isDescending Then
                  swapCondition = CStr(tempArray(j, sortColumn)) < CStr(tempArray(j + 1, sortColumn))
              Else
                  swapCondition = CStr(tempArray(j, sortColumn)) > CStr(tempArray(j + 1, sortColumn))
              End If
          
          Case vbLong, vbInteger, vbDouble, vbSingle
              If isDescending Then
                  swapCondition = CDbl(tempArray(j, sortColumn)) < CDbl(tempArray(j + 1, sortColumn))
              Else
                  swapCondition = CDbl(tempArray(j, sortColumn)) > CDbl(tempArray(j + 1, sortColumn))
              End If
          
          Case vbDate
              If isDescending Then
                  swapCondition = CDate(tempArray(j, sortColumn)) < CDate(tempArray(j + 1, sortColumn))
              Else
                  swapCondition = CDate(tempArray(j, sortColumn)) > CDate(tempArray(j + 1, sortColumn))
              End If
          
          Case Else ' vbVariant（自動判定）
              If VarType(tempArray(j, sortColumn)) = VarType(tempArray(j + 1, sortColumn)) Then
                  If isDescending Then
                      swapCondition = tempArray(j, sortColumn) < tempArray(j + 1, sortColumn)
                  Else
                      swapCondition = tempArray(j, sortColumn) > tempArray(j + 1, sortColumn)
                  End If
              Else
                  swapCondition = False
              End If
      End Select
      
      ' 行の入れ替え
      If swapCondition Then
          For k = LBound(tempArray, 2) To UBound(tempArray, 2)
              temp = tempArray(j, k)
              tempArray(j, k) = tempArray(j + 1, k)
              tempArray(j + 1, k) = temp
          Next k
      End If
  Next j
Next i

' ソートされた配列を返す
SortArray = tempArray
End Function
'2次元配列を指定列でソートする汎用関数
'日付・時刻の文字列 "2025/05/29 16:04:37" を Date 型に変換して比較する
Public Sub SortArrayByColumn(arr As Variant, sortColumn As Long, Optional ascending As Boolean = True)
Dim i As Long, j As Long, k As Long
Dim temp As Variant
Dim rows As Long, cols As Long
Dim val1 As Variant, val2 As Variant

rows = UBound(arr, 1)
cols = UBound(arr, 2)

If sortColumn < 1 Or sortColumn > cols Then
  MsgBox "ソートする列番号が範囲外です。", vbExclamation
  Exit Sub
End If

For i = 1 To rows - 1
  For j = i + 1 To rows
      val1 = arr(i, sortColumn)
      val2 = arr(j, sortColumn)
      
      ' 日付/時刻が比較対象であると仮定してCDateで変換
      On Error Resume Next
      val1 = CDate(val1)
      val2 = CDate(val2)
      On Error GoTo 0
      
      If (ascending And val1 > val2) Or (Not ascending And val1 < val2) Then
          For k = 1 To cols
              temp = arr(i, k)
              arr(i, k) = arr(j, k)
              arr(j, k) = temp
          Next k
      End If
  Next j
Next i
End Sub

' 1次元配列の配列を2次元配列に変換
Function To2DArray(data As Variant) As Variant
Dim result() As Variant
Dim rows As Long, cols As Long
Dim i As Long, j As Long

rows = UBound(data) + 1
cols = UBound(data(0)) + 1
ReDim result(1 To rows, 1 To cols)

For i = 0 To rows - 1
  For j = 0 To cols - 1
      result(i + 1, j + 1) = data(i)(j)
  Next j
Next i

To2DArray = result
End Function

Private Function Rank(arr As Variant) As Integer
  Dim i As Integer
  On Error GoTo ErrorHandler
  
  ' 配列の次元数を確認
  For i = 1 To 60 ' 最大60次元まで確認
      If IsArray(arr) Then
          If UBound(arr, i) >= 0 Then
              ' 次元が存在する場合は次の次元を確認
          Else
              Exit For ' 次元が存在しない場合は終了
          End If
      End If
  Next i
  
  Rank = i - 1 ' 最後に存在した次元数を返す
  
  Exit Function
  
ErrorHandler:
  Rank = i - 1 ' エラーハンドリング時に現在の次元数を返す
End Function
Public Function GetSelectedItems(La As MSForms.listBox) As String 'リストボックスから選んだ項目を抜き取る
Dim SelectedItems As String, i As Long
'完全一致では指定した文字列と判定する文字列を=
'部分一致では指定した文字列と判定する文字列を =ではなくLike
If La.Name <> "DefectFactorLB" Then
  With La
    For i = 0 To .ListCount - 1 'リストボックスの行数
      If .Selected(i) Then '選択されていた場合
        If SelectedItems = "" Then
          If Not (.List(i) = SelectedItems) Then SelectedItems = .List(i) '1こめのとき
        Else
          If Not (.List(i) = SelectedItems) Then SelectedItems = SelectedItems & " " & .List(i)  '複数あるとき
        End If
      End If
    Next i
  End With
Else
  With La
    For i = 0 To .ListCount - 1 'リストボックスの行数
      If .Selected(i) Then '選択されていた場合
        If SelectedItems = "" Then
          If Not (.List(i) = SelectedItems) Then SelectedItems = .List(i, 0) & "_" & .List(i, 1) '1こめのとき
        Else
          If Not (.List(i) = SelectedItems) Then SelectedItems = SelectedItems & " " & .List(i, 0) & "_" & .List(i, 1) '複数あるとき
        End If
      End If
    Next i
  End With
End If
If SelectedItems = "" Then Exit Function

If Len(SelectedItems) = 0 Then GetSelectedItems = "" ' 選択された項目がない場合は空を返す
If Right(SelectedItems, 1) = "_" Then SelectedItems = left(SelectedItems, Len(SelectedItems) - 1) '最後が_の時は消す_2024.1.10
GetSelectedItems = SelectedItems
End Function
'2次元配列内の空白を削除して2次元で返す
Public Function RemoveEmptyStringsFrom2DArray(Tmp As Variant) As Variant
Dim rows As Long, cols As Long
Dim i As Long, j As Long
Dim RowCounter As Long, ColCounter As Long
Dim result() As Variant
Dim NonEmptyCount As Long

' 元の配列の行と列のサイズを取得
On Error GoTo ErrorHandler
rows = UBound(Tmp, 1)
cols = UBound(Tmp, 2)
On Error GoTo 0

' 空文字列でない値をカウントして新しい配列のサイズを計算
NonEmptyCount = 0
For i = LBound(Tmp, 1) To rows
  For j = LBound(Tmp, 2) To cols
      If Tmp(i, j) <> "" Then
          NonEmptyCount = NonEmptyCount + 1
      End If
  Next j
Next i

' 空の場合は空の配列を返す
If NonEmptyCount = 0 Then
  RemoveEmptyStringsFrom2DArray = Array()
  Exit Function
End If

' 新しい配列を初期化（行数を計算して正方形配列に近い形にする）
ReDim result(1 To NonEmptyCount \ cols + IIf(NonEmptyCount Mod cols > 0, 1, 0), 1 To cols)

' 新しい配列に値を格納
RowCounter = 1
ColCounter = 1
For i = LBound(Tmp, 1) To rows
  For j = LBound(Tmp, 2) To cols
      If Tmp(i, j) <> "" Then
          result(RowCounter, ColCounter) = Tmp(i, j)
          ColCounter = ColCounter + 1
          ' 列が溢れたら次の行に進む
          If ColCounter > cols Then
              ColCounter = 1
              RowCounter = RowCounter + 1
          End If
      End If
  Next j
Next i

' 結果を返す
RemoveEmptyStringsFrom2DArray = result
Exit Function

ErrorHandler:
MsgBox "エラーが発生しました: " & Err.Description, vbExclamation
RemoveEmptyStringsFrom2DArray = Array() ' 空の配列を返す
End Function

Public Function GetCSVRowCount(filePath As String) As Long
Dim fileNum As Integer
Dim lineText As String
Dim rowCount As Long
On Error GoTo ErrorHandler
' ファイルを読み取る準備
fileNum = FreeFile
Open filePath For Input As #fileNum

rowCount = 0

' ファイルの各行を読み取ってカウント
Do While Not EOF(fileNum)
  Line Input #fileNum, lineText
  rowCount = rowCount + 1
Loop

GetCSVRowCount = rowCount ' 行数を返す

Close #fileNum ' ファイルを閉じる
Exit Function

ErrorHandler:
' エラー処理
MsgBox "Error reading file: " & Err.Description, vbExclamation
Close #fileNum
GetCSVRowCount = -1 ' エラーの場合は -1 を返す
End Function
Public Sub InsertTextBoxWithText(ws As Worksheet, textContent As String, Optional top As Double = 50, Optional left As Double = 50, Optional width As Double = 200, Optional height As Double = 100, Optional fontName As String = "MS ゴシック", Optional fontSize As Double = 12)
' 新しいテキストボックスを挿入
Set shp = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, left, top, width, height)
' テキストボックスのプロパティを設定
With shp
  .TextFrame.Characters.text = textContent ' テキストを設定
'  .TextFrame.HorizontalAlignment = xlHAlignCenter ' 水平位置を中央に設定（任意）
'  .TextFrame.VerticalAlignment = xlVAlignCenter ' 垂直位置を中央に設定（任意）
  .TextFrame.AutoSize = False ' サイズ変更を禁止
  ' フォント設定
  With .TextFrame.Characters.Font
      .Name = fontName
      .Size = fontSize
  End With
End With
End Sub
'末尾「50」のみを「51」に変更
Public Function ReplaceEnd50With51(ByVal inputStr As String) As String
Dim parts() As String
Dim i As Long

parts = Split(inputStr, " ")

For i = LBound(parts) To UBound(parts)
    If Len(parts(i)) >= 2 Then
        If Right$(parts(i), 2) = "50" Then
            parts(i) = left$(parts(i), Len(parts(i)) - 2) & "51"
        End If
    End If
Next i

ReplaceEnd50With51 = Join(parts, " ")
End Function
