Attribute VB_Name = "オーダー展開"
Option Explicit

Private Const filePath As String = "C:\Users\NLM\Desktop" '参照先ﾃﾞｰﾀ保管場所

Private Sika(1 To 10000, 1 To 384)   '2次元配列


'不必要なﾃﾞｰﾀ処理を飛ばす
Public skipflag As Byte
Public listflag As Byte

Private Add1 As Long
Private Add2 As Long

Private MaxRow As Long  '読込ﾃｷｽﾄの行数取得用
Private Time1 As Date '時間計測用
'Private Buff() As Byte 'ﾃﾞｰﾀ格納用 ReDim用
Private ws1 As Worksheet

Sub オーダー更新()
Dim stDate As String
Dim FM As String

stDate = Format$(Date, "yyyymmdd;@")
FM = "sikaodr"
Application.ScreenUpdating = False

If ReadCheck(filePath & "\" & FM & stDate & ".txt", 1) = False Then Exit Sub
Call オーダー処理(filePath & "\" & FM & stDate & ".txt", "オーダー一覧")

End Sub


Sub オーダー処理(fileName As String, WsName As String)
Dim FileTime As String
Dim Buff
Dim Uni As String
Dim OldStatusBar As Boolean 'ｽﾃｰﾀｽﾊﾞｰ表示状態保存

OldStatusBar = Application.DisplayStatusBar
Application.StatusBar = True '強制表示
Application.ScreenUpdating = False
Application.Calculation = xlCalculationManual
Application.StatusBar = "ﾌｧｲﾙにｱｸｾｽを開始しました。"

Time1 = Timer

Call AddWS(WsName) 'ﾜｰｸｼｰﾄを追加(初期化)

Set ws1 = Sheets(WsName) '転記先シート名

With ws1.Cells
  '.ClearContents 'ﾃﾞｰﾀｸﾘｱ
  .Font.Size = 8
  .Font.Name = "メイリオ"
  .NumberFormatLocal = "@"
  .HorizontalAlignment = xlCenter
  .VerticalAlignment = xlCenter
End With

i = 1 'ｶｳﾝﾀ初期化
 Open fileName For Input As #1
 Do Until EOF(1)
     
    Line Input #1, Buff

'Buffから文字列を抽出しながら、ｺﾝﾊﾞｰﾄ処理
  'Conv(Char As String, FuncNo As Long, FormatNo As Long, PosiNo As long, j As Long, Title As String) As String
  'Char = 読み込んだ8桁の文字列
  'FuncNo = 処理番号　               1：日付変換、2：無変換
  'FormatNo = 書式番号(XY)       (X) 1～9(全9ﾊﾟﾀｰﾝ)
  '                              (Y) 1：文字列型、2：整数、3：小数点1桁、4：小数点2桁、5：小数点3桁、6：日付型
  'PosiNo = 書式位置番号             1：Center、  2：Left  3：Right
  'j = 配列内の格納番号(配列：LineBufの該当番号)
  'Title = 表題（i=1のときのみ有効）

    Sika(i, 1) = Conv("'" & Mid(Buff, 2, 8), 2, 1, 11, 1, "ｵｰﾀﾞｰ" & vbCrLf & "№") 'ｵｰﾀﾞｰ№
    
    Sika(i, 2) = Conv(Mid(Buff, 126, 8), 2, 86, 1, 2, "用途" & vbCrLf & "コード")    '用途コード
    Sika(i, 3) = Conv(Mid(Buff, 619, 20), 2, 86, 1, 3, "用途名")    '用途名

    Sika(i, 4) = Conv(Mid(Buff, 45, 5), 2, 11, 1, 4, "ｵｰﾀﾞｰ" & vbCrLf & "材質")     'ｵｰﾀﾞｰ材質
    Sika(i, 5) = Conv(Mid(Buff, 50, 6), 2, 11, 1, 5, "ｵｰﾀﾞｰ" & vbCrLf & "調質")    'ｵｰﾀﾞｰ調質
    Sika(i, 6) = Conv(Mid(Buff, 58, 4), 2, 15, 3, 6, "ｵｰﾀﾞｰ" & vbCrLf & "板厚")  'ｵｰﾀﾞｰ板厚
    Sika(i, 7) = Conv(Mid(Buff, 67, 5), 2, 13, 3, 7, "ｵｰﾀﾞｰ" & vbCrLf & "板幅")    'ｵｰﾀﾞｰ板幅
    Sika(i, 8) = Conv(Mid(Buff, 77, 6), 2, 13, 3, 8, "ｵｰﾀﾞｰ" & vbCrLf & "板丈")    'ｵｰﾀﾞｰ板丈
    
    Sika(i, 9) = Conv(Mid(Buff, 251, 7), 2, 81, 1, 9, "VC" & vbCrLf & "A名称") 'VC A面
    Sika(i, 10) = Conv(Mid(Buff, 645, 7), 2, 81, 1, 10, "VC" & vbCrLf & "B名称")  'VC B面
    Sika(i, 11) = Conv(Mid(Buff, 665, 8), 2, 11, 1, 11, "合紙")  '合紙
    
    Sika(i, 12) = Conv(Mid(Buff, 346, 11), 2, 86, 1, 12, "コメント")  'コメント
    Sika(i, 13) = Conv(Mid(Buff, 357, 11), 2, 86, 1, 13, "コメント")  'コメント
    Sika(i, 14) = Conv(Mid(Buff, 368, 11), 2, 86, 1, 14, "コメント")  'コメント
    
    Sika(i, 15) = Conv(Mid(Buff, 379, 11), 2, 86, 1, 15, "コメント")  'コメント
    Sika(i, 16) = Conv(Mid(Buff, 390, 11), 2, 86, 1, 16, "コメント")  'コメント
    Sika(i, 17) = Conv(Mid(Buff, 401, 11), 2, 86, 1, 17, "コメント")  'コメント
    
    Sika(i, 18) = Conv(Mid(Buff, 519, 8), 2, 86, 1, 18, "梱包" & vbCrLf & "仕様書") '仕様書
    
    Sika(i, 19) = Conv(Mid(Buff, 678, 30), 2, 86, 1, 19, "取引先")  '取引
    Sika(i, 20) = Conv(Mid(Buff, 708, 30), 2, 86, 1, 20, "納入先")  '納入
    Sika(i, 21) = Conv(Mid(Buff, 738, 30), 2, 86, 1, 21, "送り先") '送り
    Sika(i, 22) = Conv(Mid(Buff, 768, 30), 2, 86, 1, 22, "送り先住所") '送り住所
    
    Sika(i, 23) = Conv(Mid(Buff, 4601, 6), 2, 3, 1, 23, "梱包" & vbCrLf & "単位重量")  '梱包単位重量
    Sika(i, 24) = Conv(Mid(Buff, 4607, 8), 2, 2, 1, 24, "梱包" & vbCrLf & "単位枚数")  '梱包単位枚数
    Sika(i, 25) = Conv(Mid(Buff, 4616, 8), 2, 3, 1, 25, "許容上限")  '許容上限
    Sika(i, 26) = Conv(Mid(Buff, 4624, 8), 2, 3, 1, 26, "許容下限")  '許容下限
    Sika(i, 27) = Conv(Mid(Buff, 4632, 5), 2, 2, 1, 27, "制限山数")  '制限山数
    Sika(i, 28) = Conv(Mid(Buff, 4637, 5), 2, 3, 1, 28, "制限製品高さ")  '制限製品高さ
    Sika(i, 29) = Conv(Mid(Buff, 4642, 5), 2, 3, 1, 29, "制限総高さ") '制限総高さ
    
    Sika(i, 30) = Conv(Mid(Buff, 4654, 5), 2, 13, 1, 30, "外装巾")  '外装巾
    Sika(i, 31) = Conv(Mid(Buff, 4659, 5), 2, 13, 1, 31, "外装丈")  '外装丈
    Sika(i, 32) = Conv(Mid(Buff, 4664, 3), 2, 86, 1, 32, "輸出国") '輸出国
    
    Sika(i, 33) = Conv(Mid(Buff, 4805, 3), 2, 11, 1, 33, "ケース開始No")  'ケース開始No
    Sika(i, 34) = Conv(Mid(Buff, 4808, 2), 2, 11, 1, 34, "ケース数")  'ケース数
    Sika(i, 35) = Conv(Mid(Buff, 4810, 1), 2, 11, 1, 35, "貴注No" & vbCrLf & "表示有無")  '貴注No表示有無
    Sika(i, 36) = Conv(Mid(Buff, 4811, 5), 2, 11, 1, 36, "荷印")  '荷印
    Sika(i, 37) = Conv(Mid(Buff, 4816, 20), 2, 86, 1, 37, "備考")  '備考
    Sika(i, 38) = Conv(Mid(Buff, 4836, 5), 2, 13, 1, 38, "梱包指示" & vbCrLf & "ケースNo")  '梱包指示ケースNo
    Sika(i, 39) = Conv(Mid(Buff, 4800, 5), 2, 1, 1, 39, "事務担当") '事務担当
    
    Sika(i, 40) = Conv(Mid(Buff, 3592, 6), 2, 13, 1, 40, "検査持込" & vbCrLf & "予定量")  '検査持込み予定量
    Sika(i, 41) = Conv(Mid(Buff, 3598, 6), 2, 13, 1, 41, "検査良品" & vbCrLf & "予定量") '検査良品予定量
    
    Sika(i, 42) = Conv(Mid(Buff, 89, 8), 2, 2, 1, 42, "契約枚数")  '契約枚数
    Sika(i, 43) = Conv(Mid(Buff, 97, 9), 2, 13, 1, 43, "契約重量")  '契約重量
    Sika(i, 44) = Conv(Mid(Buff, 107, 8), 2, 13, 1, 44, "単価") '単価
    'オーダー
'    Sika(i, 45) = Conv(Mid(Buff, 1417, 6), 2, 13, 1, 45, "オーダー厚-")  '厚公差-
'    Sika(i, 46) = Conv(Mid(Buff, 1411, 6), 2, 13, 1, 46, "オーダー厚+")  '厚公差+
'
'    Sika(i, 47) = Conv(Mid(Buff, 1451, 4), 2, 13, 1, 47, "オーダー幅-")  '幅公差-
'    Sika(i, 48) = Conv(Mid(Buff, 1447, 4), 2, 13, 1, 48, "オーダー幅+")  '幅公差+
'
'    Sika(i, 49) = Conv(Mid(Buff, 1475, 4), 2, 13, 1, 49, "オーダー丈-")  '丈公差-
'    Sika(i, 50) = Conv(Mid(Buff, 1471, 4), 2, 13, 1, 50, "オーダー丈+")  '丈公差+
    
    '製造
    Sika(i, 45) = Conv(Mid(Buff, 1423, 6), 2, 13, 1, 45, "製造厚+")  '厚公差+
    Sika(i, 46) = Conv(Mid(Buff, 1429, 6), 2, 13, 1, 46, "製造厚-")  '厚公差-
    
    Sika(i, 47) = Conv(Mid(Buff, 1455, 4), 2, 13, 1, 47, "製造幅+")  '幅公差+
    Sika(i, 48) = Conv(Mid(Buff, 1459, 4), 2, 13, 1, 48, "製造幅-")  '幅公差-
    
    Sika(i, 49) = Conv(Mid(Buff, 1479, 4), 2, 13, 1, 49, "製造丈+")  '丈公差+
    Sika(i, 50) = Conv(Mid(Buff, 1483, 4), 2, 13, 1, 50, "製造丈-")  '丈公差-
    
    '製造目標
'    Sika(i, 57) = Conv(Mid(Buff, 1441, 6), 2, 13, 1, 57, "目標厚-")  '厚-
'    Sika(i, 58) = Conv(Mid(Buff, 1435, 6), 2, 13, 1, 58, "目標厚+")  '厚+
'
'    Sika(i, 59) = Conv(Mid(Buff, 1467, 4), 2, 13, 1, 59, "目標巾-")  '幅-
'    Sika(i, 60) = Conv(Mid(Buff, 1463, 4), 2, 13, 1, 60, "目標巾+")  '幅+
'
'    Sika(i, 61) = Conv(Mid(Buff, 1491, 4), 2, 13, 1, 61, "目標丈-")  '丈-
'    Sika(i, 62) = Conv(Mid(Buff, 1487, 4), 2, 13, 1, 62, "目標丈+")  '丈+
    
'    Cells(i, 36) = Mid(Buff, 2487, 4)    '検査持込み
'    Cells(i, 37) = Mid(Buff, 2490, 4)   '検査良品予定
'
'
'    Cells(i, 38) = Mid(Buff, 3081, 4)   '梱包単位重量
'    Cells(i, 39) = Mid(Buff, 3085, 4)   '梱包単位枚数
'    Cells(i, 40) = Mid(Buff, 3090, 4)   '許容範囲+
'    Cells(i, 41) = Mid(Buff, 3094, 4)   '許容範囲-
'
'    Cells(i, 42) = Mid(Buff, 3098, 3)   '山数
'
'    Cells(i, 43) = Mid(Buff, 3101, 3)   '梱包高さ
'    Cells(i, 44) = Mid(Buff, 3104, 3)   '総高さ
'
'    Cells(i, 45) = Mid(Buff, 3112, 3)   '許容外装巾
'    Cells(i, 46) = Mid(Buff, 3115, 3)   '許容外装丈
'
'    Cells(i, 47) = Mid(Buff, 3094, 3)   '輸出先国名
'
'    Cells(i, 48) = Mid(Buff, 3148, 5)   '試験番号
'
'    Cells(i, 49) = Mid(Buff, 1105, 2)   '歪巾公差
'    Cells(i, 50) = Mid(Buff, 1103, 2)   '％
'    Cells(i, 51) = Mid(Buff, 1109, 2)   '歪丈公差
'    Cells(i, 52) = Mid(Buff, 1107, 2)   '％
'
'    Cells(i, 53) = Mid(Buff, 1168, 8)   'ラテラルボー
'    Cells(i, 54) = Mid(Buff, 1176, 8)   '直角度

'    If i >= 2 Then
'      Call データ変換 'フラグの変換や空欄処理
'    End If
'
    If (i Mod 12) = 0 Then
       Application.StatusBar = fileName & " 　" & i - 1 & "行目　読取中"
    End If

    i = i + 1
   Loop

 Close #1

 Application.StatusBar = "EXCELｼｰﾄへﾃﾞｰﾀを書込中"
 Range(ws1.Cells(1, 1), ws1.Cells(i, UBound(Sika, 2))) = Sika
 ws1.Cells.EntireColumn.AutoFit
 Erase Sika
 
  ws1.Activate
  ActiveWindow.ScrollRow = 1
  ActiveWindow.ScrollColumn = 1
  rows("2:2").Select
  ActiveWindow.FreezePanes = True '固定
  Application.ScreenUpdating = True
  Application.Calculation = xlCalculationAutomatic
  Application.StatusBar = OldStatusBar '戻す

    With ActiveWorkbook.Sheets("オーダー一覧").Tab
        .Color = &HC0C000
        .TintAndShade = 0
    End With

  Time1 = Timer - Time1
  Set ws1 = Nothing  'ｵﾌﾞｼﾞｪｸﾄの解放
  
'  MsgBox "更新が完了しました。" & vbCrLf & "実行時間は" & Format(Time1, "0.0") & "秒 ", vbInformation
End Sub
'表題・書式設定、日付ﾃﾞｰﾀ変換等の処理(データの基本処理)
Private Function Conv(Char As String, FuncNo As Long, FormatNo As Long, PosiNo As Long, j As Long, Title As String) As String

'FuncNo = 処理番号　               1：日付変換、2：無変換
'FormatNo = 書式番号(XY)       (X) 1～9(全9ﾊﾟﾀｰﾝ)
'                              (Y) 1：文字列型、2：整数、3：小数点1桁、4：小数点2桁、5：小数点3桁、6：日付型
'PosiNo = 書式位置番号             1：Center、  2：Left  3：Right
'Char = 読み込んだ8桁の文字列
'j = 配列内の格納番号
'Title = 表題
'Conv = 出力するデータ

Select Case FuncNo
  '日付格納データの展開処理（8桁のﾃﾞｰﾀを日付の表示の形に変換する）
  Case Is = 1 '日付
    If Val(Char) = 0 Then
      Conv = ""
    Else
      If Mid(Char, 1, 2) = "98" Or Mid(Char, 1, 2) = "99" Then  '19**年処理
        Conv = "19" & Mid(Char, 1, 2) & "/" & Mid(Char, 3, 2) & "/" & Mid(Char, 5, 2)
      Else  '20**年処理
        Conv = "20" & Mid(Char, 1, 2) & "/" & Mid(Char, 3, 2) & "/" & Mid(Char, 5, 2)
      End If

      If j >= 175 Then '進度情報(175列以降)は時刻データ追加
        Conv = Conv & " " & Mid(Char, 10, 2) & ":" & Mid(Char, 12, 2) & ":" & Mid(Char, 14, 2)
      End If
    End If
  Case Is = 2
    Conv = Trim(Char)
End Select

'表題・書式設定
If i = 1 Then

   Conv = Title '表題

  With Range(ws1.Cells(1, j), ws1.Cells(1, j))
    Select Case left(FormatNo, 1)
      Case Is = 1: .Interior.Color = RGB(250, 240, 230)
      Case Is = 2: .Interior.Color = RGB(245, 230, 250)
      Case Is = 3: .Interior.Color = RGB(230, 240, 220)
      Case Is = 4: .Interior.Color = RGB(240, 250, 210)
      Case Is = 5: .Interior.Color = RGB(235, 200, 245)
      Case Is = 6: .Interior.Color = RGB(250, 250, 230)
      Case Is = 7: .Interior.Color = RGB(255, 240, 220)
      Case Is = 8: .Interior.Color = RGB(235, 230, 250)
      Case Is = 9: .Interior.Color = RGB(240, 250, 245)
    End Select
  End With
   
ElseIf i = 2084 Then '最終行処理時のみ一括書式設定 '最終行判定難しい。
  With Range(ws1.Cells(2, j), ws1.Cells(i, j))
    Select Case Right(FormatNo, 1)
      Case Is = 1: .NumberFormatLocal = "@" '文字列
      Case Is = 2: .NumberFormatLocal = "0" '整数
      Case Is = 3: .NumberFormatLocal = "0.0" '1桁
      Case Is = 4: .NumberFormatLocal = "0.00" '2桁
      Case Is = 5: .NumberFormatLocal = "0.000" '3桁
      Case Is = 6: .NumberFormatLocal = "yyyy/mm/dd" '日付
      Case Is = 7: .NumberFormatLocal = "0.00000"  '5桁（分析結果用）
    End Select
    Select Case PosiNo
      Case Is = 1: .HorizontalAlignment = xlCenter 'センター合わせ
      Case Is = 2: .HorizontalAlignment = xlLeft '左寄せ
      Case Is = 3: .HorizontalAlignment = xlRight '右寄せ
    End Select
  End With
End If

  
End Function
'Public Sub オーダー毎VC()
'
'  Dim a As Long 'カウンタ
'  Dim i As Long 'カウンタ
'  Dim E As Long 'カウンタ
'  Dim f As Long 'カウンタ
'  Dim k As String
'  Dim b As Long 'カウンタ
'  Dim c As Long 'カウンタ
'  Dim d As Long 'カウンタ
'  Dim z As String
' Sheets("公差外").Range("DH1:DJ100").Clear '112~114
'
'    k = Sheets("引当一覧").Cells(rows.Count, 3).End(xlUp).Row
'    For E = 2 To k '高精度
'        If Sheets("公差外").Cells(1, 100) = Sheets("引当一覧").Cells(E, 3) Then '同ロットを探しオーダーNOを書き写す
'            Sheets("公差外").Cells(1, 112) = Sheets("引当一覧").Cells(E, 2) 'オーダー
'        End If
'    Next E
'
'    k = Sheets("引当一覧").Cells(rows.Count, 3).End(xlUp).Row
'    For E = 2 To k '中精度
'        If Sheets("公差外").Cells(1, 101) = Sheets("引当一覧").Cells(E, 3) Then '同ロットを探しオーダーNOを書き写す
'            Sheets("公差外").Cells(2, 112) = Sheets("引当一覧").Cells(E, 2) 'オーダー
'        End If
'    Next E
'
'    z = Sheets("オーダー一覧").Cells(rows.Count, 1).End(xlUp).Row
'    For i = 2 To z '高精度
'        If Sheets("公差外").Cells(1, 112) = Sheets("オーダー一覧").Cells(i, 1) Then '同オーダーを探しVCを書き写す
'            Sheets("公差外").Cells(1, 113) = Sheets("オーダー一覧").Cells(i, 9)
'            Sheets("公差外").Cells(1, 114) = Sheets("オーダー一覧").Cells(i, 10)
'        End If
'    Next i
'
'    z = Sheets("オーダー一覧").Cells(rows.Count, 1).End(xlUp).Row
'    For i = 2 To z '中精度
'        If Sheets("公差外").Cells(2, 112) = Sheets("オーダー一覧").Cells(i, 1) Then '同オーダーを探しVCを書き写す
'            Sheets("公差外").Cells(2, 113) = Sheets("オーダー一覧").Cells(i, 9)
'            Sheets("公差外").Cells(2, 114) = Sheets("オーダー一覧").Cells(i, 10)
'        End If
'    Next i
'End Sub

