Attribute VB_Name = "【AIM】仕掛展開"
Option Explicit

Private Sika(1 To 10000, 1 To 384)   '2次元配列

'不必要なﾃﾞｰﾀ処理を飛ばす
Public skipflag As Byte
Public listflag As Byte

Private Const filePath As String = "C:\Users\NLM\Desktop" '"\\Nlmfanago02d\仕掛ﾃﾞｰﾀ" '参照先ﾃﾞｰﾀ保管場所
'Private FilePath As String  '参照先ﾃﾞｰﾀ保管場所(test環境)
Private Const FileName1 As String = "sikajdf.txt" 'PITRUN前　sikahik20170807
Private Const FileName2 As String = "sikahik20170807.txt"  'PITRUN後　_sikalot.txt

'Private i As Long  '汎用ｶｳﾝﾀ
'Private n As Long '汎用ｶｳﾝﾀ
Private Add1 As Long
Private Add2 As Long

Private MaxRow As Long  '読込ﾃｷｽﾄの行数取得用
Private Time1 As Date '時間計測用
'Private Buff() As Byte 'ﾃﾞｰﾀ格納用 ReDim用
Private ws1 As Worksheet
'ﾌｫﾙﾀﾞ・ﾌｧｲﾙの存在確認
Public Function ReadCheck(ReadTarget As String, n As Long) As Boolean
'※ﾈｯﾄﾜｰｸ上のﾌｧｲﾙ･ﾌｫﾙﾀﾞをﾁｪｯｸする際、Dir関数では存在しない場合ｴﾗｰが発生する。
Dim FSO As New FileSystemObject '参照設定必須
ReadCheck = False 'ない(初期化)
Select Case True 'ﾁｪｯｸｶﾃｺﾞﾘ(1:ﾌｧｲﾙ, 2:ﾌｫﾙﾀﾞ)
  Case n = 1 And FSO.FileExists(ReadTarget)
    If FileLen(ReadTarget) >= 0 Then ReadCheck = True 'ある(ﾌｧｲﾙｻｲｽﾞ追加)
  Case n = 2 And FSO.FolderExists(ReadTarget): ReadCheck = True 'ある
End Select
End Function
Sub 更新確認()
Application.ScreenUpdating = False
Dim ws As Worksheet
Dim FileTime As String, SheetsName As String
Dim ToDate As String, YeDate As String, DT As String, FM As String, k As String
Dim a As Long, i As Long, sum As Long, count As Long, last As Long
Dim flag2 As Boolean, flag As Boolean
    
  SheetsName = "仕掛一覧" 'ｼｰﾄ名
  ToDate = Format$(Date, "yyyymmdd;@") '当日
  DT = DateAdd("d", -1, Date) '*****************夜勤の日付またぎ前日扱い
  YeDate = Format$(DT, "yyyymmdd;@") '夜勤用1日戻し
  FM = "sikalot" 'ﾃｷｽﾄ名
  '--------------------------------------------------------------------------------ﾃｷｽﾄの有無
  For Each ws In Worksheets
    If ws.Name = SheetsName Then flag = True
  Next ws
  '--------------------------------------------------------------------------------textチェック
  If Time >= CDate("6:35") And Time <= CDate("23:59") Then
    If ReadCheck((filePath & "\" & FM & ToDate & ".txt"), 1) = True Then
      FileTime = FileDateTime(filePath & "\" & FM & ToDate & ".txt") '最後に変更された日付と時刻
    Else
      MsgBox "当日ﾌｧｲﾙがない、もしくはﾈｯﾄﾜｰｸにつながっていません", vbCritical
      'ここでExit Subで止める前に引当シートがあればリスト処理だけは行う
        If flag = True Then '引当一覧有
'          MainForm.ComboBox1.Clear 'ComboBoxｸﾘｱ
          k = Sheets(SheetsName).Cells(rows.count, 1).End(xlUp).row
          For a = 2 To k '空白は含まない
            If Sheets(SheetsName).Cells(a, 3) = "" Then
            Else
'              MainForm.ComboBox1.AddItem Sheets(SheetsName).Cells(a, 3) 'ComboBoxﾘｽﾄ
            End If
          Next a
        End If
      Exit Sub
    End If
  ElseIf Time >= CDate("00:00") And Time <= CDate("6:34") Then
    If ReadCheck((filePath & "\" & FM & YeDate & ".txt"), 1) = True Then
      FileTime = FileDateTime(filePath & "\" & FM & YeDate & ".txt") '夜勤の日付またぎ前日扱い
    Else
      MsgBox "当日ﾌｧｲﾙがない、もしくはﾈｯﾄﾜｰｸにつながっていません", vbCritical
      'ここでExit Subで止める前に引当シートがあればリスト処理だけは行う
        If flag = True Then '一覧有
'          MainForm.ComboBox1.Clear 'ComboBoxｸﾘｱ
          k = Sheets(SheetsName).Cells(rows.count, 1).End(xlUp).row
          For a = 2 To k '空白は含まない
            If Sheets(SheetsName).Cells(a, 3) = "" Then
            Else
'              MainForm.ComboBox1.AddItem Sheets(SheetsName).Cells(a, 3) 'ComboBoxﾘｽﾄ
            End If
          Next a
        End If
      Exit Sub
    End If
  End If
  '--------------------------------------------------------------------------------
  If flag = True Then '一覧有
  last = Sheets(SheetsName).Cells(1, Columns.count).End(xlToLeft).Column
     If FileTime = Sheets(SheetsName).Cells(1, last) Then 'ﾌｧｲﾙ更新日が一致　引当一覧最終列に更新日を記載済
'       MainForm.ComboBox1.Clear 'ComboBoxｸﾘｱ
       k = Sheets(SheetsName).Cells(rows.count, 1).End(xlUp).row
       For a = 2 To k '空白は含まない
         If Sheets(SheetsName).Cells(a, 3) = "" Then
         Else
'           MainForm.ComboBox1.AddItem Sheets(SheetsName).Cells(a, 3) 'ComboBoxﾘｽﾄ
         End If
       Next a
     Else 'ﾌｧｲﾙ更新日が一致しない時
        Call 更新
'        MainForm.ComboBox1.Clear 'ComboBoxｸﾘｱ
        k = Sheets(SheetsName).Cells(rows.count, 1).End(xlUp).row
        For a = 2 To k '空白は含まない
          If Sheets(SheetsName).Cells(a, 3) = "" Then
          Else
'            MainForm.ComboBox1.AddItem Sheets(SheetsName).Cells(a, 3) 'ComboBoxﾘｽﾄ
          End If
        Next a
     End If
  ElseIf flag = False Then '引当一覧無
    Call 更新
    last = Sheets(SheetsName).Cells(1, Columns.count).End(xlToLeft).Column
'    MainForm.ComboBox1.Clear 'ComboBoxｸﾘｱ
    k = Sheets(SheetsName).Cells(rows.count, 1).End(xlUp).row
    For a = 2 To k '空白は含まない
      If Sheets(SheetsName).Cells(a, 3) = "" Then
      Else
'        MainForm.ComboBox1.AddItem Sheets(SheetsName).Cells(a, 3) 'ComboBoxﾘｽﾄ
      End If
    Next a
  End If
 Sheets(SheetsName).Visible = False
 Application.ScreenUpdating = True
End Sub
Sub 更新()
Dim stDate As String: stDate = Format$(Date, "yyyymmdd;@")
Dim FM As String: FM = "sikalot"

Call 処理(filePath & "\" & FM & stDate & ".txt", "仕掛一覧")

Dim last As Long: last = Sheets("仕掛一覧").Cells(1, Columns.count).End(xlToLeft).Column
Dim FileTime As String: FileTime = FileDateTime(filePath & "\" & FM & stDate & ".txt") 'ファイル更新日の取得
Sheets("仕掛一覧").Cells(1, last + 1) = FileTime
Sheets("仕掛一覧").Cells(1, last + 1).HorizontalAlignment = xlLeft
End Sub

Sub 処理(fileName As String, WsName As String)
Dim n As Long
Dim FileTime As String
Dim LineBuff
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
     
    Line Input #1, LineBuff

'LineBufから文字列を抽出しながら、ｺﾝﾊﾞｰﾄ処理
  'Conv(Char As String, FuncNo As Long, FormatNo As Long, PosiNo As long, j As Long, Title As String) As String
  'Char = 読み込んだ8桁の文字列
  'FuncNo = 処理番号　               1：日付変換、2：無変換
  'FormatNo = 書式番号(XY)       (X) 1～9(全9ﾊﾟﾀｰﾝ)
  '                              (Y) 1：文字列型、2：整数、3：小数点1桁、4：小数点2桁、5：小数点3桁、6：日付型
  'PosiNo = 書式位置番号             1：Center、  2：Left  3：Right
  'j = 配列内の格納番号(配列：LineBufの該当番号)
  'Title = 表題（i=1のときのみ有効）

  Sika(i, 1) = Conv(Mid(LineBuff, 1, 10), 2, 1, 11, 1, "ﾛｯﾄ" & vbCrLf & "番号") 'ﾛｯﾄ番号
  Sika(i, 2) = Conv(Mid(LineBuff, 11, 10), 2, 1, 11, 2, "鋳造" & vbCrLf & "番号") '鋳造番号
  Sika(i, 3) = Conv(Mid(LineBuff, 21, 10), 2, 1, 11, 3, "検査" & vbCrLf & "番号") '検査番号
  Sika(i, 4) = Conv(Mid(LineBuff, 31, 10), 2, 1, 11, 4, "ｵｰﾀﾞｰ" & vbCrLf & "番号") 'ｵｰﾀﾞｰ番号
  Sika(i, 5) = Conv("", 2, 21, 1, 5, "ｵｰﾀﾞｰ" & vbCrLf & "有" & vbCrLf & "ﾌﾗｸﾞ") 'ｵｰﾀﾞｰ有ﾌﾗｸﾞ
  Sika(i, 6) = Conv(Mid(LineBuff, 11837, 4), 2, 31, 1, 6, "需要" & vbCrLf & "分野" & vbCrLf & "ｺｰﾄﾞ") '需要分野ｺｰﾄﾞ
  Sika(i, 7) = Conv(Mid(LineBuff, 11841, 1), 2, 31, 1, 7, "BU" & vbCrLf & "ｺｰﾄﾞ") 'BUｺｰﾄﾞ
  Sika(i, 8) = Conv(Mid(LineBuff, 293, 8), 2, 1, 11, 8, "用途" & vbCrLf & "ｺｰﾄﾞ") '用途ｺｰﾄﾞ
  Sika(i, 9) = Conv(Mid(LineBuff, 11712, 12), 2, 11, 1, 9, "用途名") '用途名
  Sika(i, 10) = Conv(Mid(LineBuff, 152, 5), 2, 11, 1, 10, "ｵｰﾀﾞｰ" & vbCrLf & "材質")  'ｵｰﾀﾞｰ材質
  Sika(i, 11) = Conv(Mid(LineBuff, 157, 6), 2, 11, 1, 11, "ｵｰﾀﾞｰ" & vbCrLf & "調質") 'ｵｰﾀﾞｰ調質
  Sika(i, 12) = Conv(Mid(LineBuff, 163, 8), 2, 15, 3, 12, "ｵｰﾀﾞｰ" & vbCrLf & "板厚") 'ｵｰﾀﾞｰ板厚
  Sika(i, 13) = Conv(Mid(LineBuff, 171, 8), 2, 13, 3, 13, "ｵｰﾀﾞｰ" & vbCrLf & "板巾") 'ｵｰﾀﾞｰ板巾
  Sika(i, 14) = Conv(Mid(LineBuff, 179, 8), 2, 13, 3, 14, "ｵｰﾀﾞｰ" & vbCrLf & "板丈") 'ｵｰﾀﾞｰ板丈
  Sika(i, 15) = Conv(Mid(LineBuff, 315, 5), 2, 11, 1, 15, "製造" & vbCrLf & "材質") '製造材質
  Sika(i, 16) = Conv(Mid(LineBuff, 320, 6), 2, 11, 1, 16, "製造" & vbCrLf & "調質") '製造調質
  Sika(i, 17) = Conv(Mid(LineBuff, 326, 8), 2, 15, 3, 17, "製品" & vbCrLf & "板厚") '製品板厚
  Sika(i, 18) = Conv(Mid(LineBuff, 334, 8), 2, 13, 3, 18, "製品" & vbCrLf & "板巾") '製品板巾
  Sika(i, 19) = Conv(Mid(LineBuff, 342, 8), 2, 13, 3, 19, "製品" & vbCrLf & "板丈") '製品板丈
  Sika(i, 20) = Conv(Mid(LineBuff, 46, 1), 2, 41, 1, 20, "0.5本" & vbCrLf & "ｶｰﾄﾞ" & vbCrLf & "区分") '0.5本ｶｰﾄﾞ区分
  Sika(i, 21) = Conv(Mid(LineBuff, 350, 10), 2, 41, 3, 21, "製品単重" & vbCrLf & "C->枚数") '製品単重C->枚数
  Sika(i, 22) = Conv(Mid(LineBuff, 9054, 8), 2, 42, 3, 22, "仕掛検査" & vbCrLf & "良品" & vbCrLf & "予定量C") '仕掛検査良品予定量C
  Sika(i, 23) = Conv(Mid(LineBuff, 50, 1), 2, 41, 1, 23, "地取" & vbCrLf & "区分") '地取区分
  Sika(i, 24) = Conv(Mid(LineBuff, 778, 8), 2, 44, 3, 24, "設計" & vbCrLf & "ｽﾗﾌﾞ" & vbCrLf & "本数") '設計ｽﾗﾌﾞ本数
  Sika(i, 25) = Conv(Mid(LineBuff, 61, 2), 2, 41, 1, 25, "形状") '形状
  Sika(i, 26) = Conv(Mid(LineBuff, 63, 2), 2, 41, 1, 26, "表面") '表面
  Sika(i, 27) = Conv(Mid(LineBuff, 80, 1), 2, 41, 1, 27, "ﾛｰﾙ") 'ﾛｰﾙ
  Sika(i, 28) = Conv(Mid(LineBuff, 9305, 4), 2, 41, 1, 28, "試験票" & vbCrLf & "Ｎｏ") '試験票Ｎｏ
  Sika(i, 29) = Conv("", 2, 51, 2, 29, "設計コース") '設計コース
  Sika(i, 30) = Conv("", 2, 51, 2, 30, "実績コース") '実績コース
  Sika(i, 31) = Conv("", 2, 51, 2, 31, "残コース") '残コース
  Sika(i, 32) = Conv("", 2, 51, 1, 32, "最終" & vbCrLf & "実績" & vbCrLf & "設備") '最終実績設備
  Sika(i, 33) = Conv("", 2, 51, 1, 33, "現仕掛" & vbCrLf & "設備") '現仕掛設備
  Sika(i, 34) = Conv(Mid(LineBuff, 1136, 2), 2, 51, 1, 34, "仕掛" & vbCrLf & "BOX" & vbCrLf & "NO") '仕掛BOXNO
  Sika(i, 35) = Conv(Mid(LineBuff, 480, 4), 2, 61, 1, 35, "設計" & vbCrLf & "ｽﾗﾌﾞ" & vbCrLf & "記号") '設計ｽﾗﾌﾞ記号
  Sika(i, 36) = Conv(Mid(LineBuff, 484, 3), 2, 62, 3, 36, "設計" & vbCrLf & "ｽﾗﾌﾞ" & vbCrLf & "厚") '設計ｽﾗﾌﾞ厚
  Sika(i, 37) = Conv(Mid(LineBuff, 502, 6), 2, 62, 3, 37, "設計" & vbCrLf & "面削代") '設計面削代
  Sika(i, 38) = Conv(Mid(LineBuff, 1006, 8), 2, 72, 1, 38, "実績" & vbCrLf & "面削後" & vbCrLf & "厚") '実績面削後厚
  Sika(i, 39) = Conv(Mid(LineBuff, 9492, 8), 1, 66, 1, 39, "HOT" & vbCrLf & "予定日") 'HOT予定日
  Sika(i, 40) = Conv(Mid(LineBuff, 787, 3), 2, 61, 1, 40, "設計" & vbCrLf & "釜番") '設計釜番
  Sika(i, 41) = Conv(Mid(LineBuff, 1028, 3), 2, 71, 1, 41, "実績" & vbCrLf & "釜番") '実績釜番
  Sika(i, 42) = Conv(Mid(LineBuff, 513, 2), 2, 61, 1, 42, "設計" & vbCrLf & "PIT" & vbCrLf & "条件") '設計PIT条件
  Sika(i, 43) = Conv(Mid(LineBuff, 515, 2), 2, 61, 1, 43, "設計" & vbCrLf & "HOT" & vbCrLf & "条件") '設計HOT条件
  Sika(i, 44) = Conv(Mid(LineBuff, 523, 6), 2, 63, 1, 44, "設計" & vbCrLf & "F-1厚") '設計F-1厚
  Sika(i, 45) = Conv(Mid(LineBuff, 517, 6), 2, 63, 1, 45, "設計" & vbCrLf & "F厚") '設計F厚
  Sika(i, 46) = Conv(Mid(LineBuff, 538, 3), 2, 62, 1, 46, "設計" & vbCrLf & "終了" & vbCrLf & "温度") '設計終了温度
  Sika(i, 47) = Conv(Mid(LineBuff, 1219, 3), 2, 61, 1, 47, "設計" & vbCrLf & "冷却" & vbCrLf & "PT") '設計冷却PT
  Sika(i, 48) = Conv(Mid(LineBuff, 553, 6), 2, 63, 1, 48, "設計" & vbCrLf & "火延巾") '設計火延巾
  Sika(i, 49) = Conv(Mid(LineBuff, 571, 6), 2, 63, 3, 49, "設計" & vbCrLf & "巾出率") '設計巾出率
  Sika(i, 50) = Conv(Mid(LineBuff, 11248, 7), 2, 73, 3, 50, "実績" & vbCrLf & "HOT" & vbCrLf & "PC値") '実績HOTPC値
  Sika(i, 51) = Conv(Mid(LineBuff, 1113, 3), 2, 73, 3, 51, "実績" & vbCrLf & "上り" & vbCrLf & "温度") '実績上り温度
  Sika(i, 52) = Conv(Mid(LineBuff, 360, 6), 2, 84, 3, 52, "比重") '比重
  Sika(i, 53) = Conv(Mid(LineBuff, 8950, 7), 2, 81, 1, 53, "ＶＣ" & vbCrLf & "名称") 'ＶＣ名称
  Sika(i, 54) = Conv(Mid(LineBuff, 9091, 2), 2, 81, 1, 54, "地区") '地区
  Sika(i, 55) = Conv(Mid(LineBuff, 9234, 5), 2, 81, 1, 55, "販売員") '販売員
  Sika(i, 56) = Conv(Mid(LineBuff, 9292, 1), 2, 81, 1, 56, "納期" & vbCrLf & "符号") '納期符号
  
  '営業納期 文字列開始番号修正（105 ⇒ 105+1 : 2016/05/20）
  Sika(i, 57) = Conv(Mid(LineBuff, 105 + 1, 7), 1, 86, 1, 57, "営業納期") '営業納期
  
  Sika(i, 58) = Conv(Mid(LineBuff, 9081, 8), 1, 86, 1, 58, "納期" & vbCrLf & "管理" & vbCrLf & "出荷日") '納期管理出荷日
  Sika(i, 59) = Conv(Mid(LineBuff, 52, 1), 2, 81, 1, 59, "特急" & vbCrLf & "区分") '特急区分
  Sika(i, 60) = Conv(Mid(LineBuff, 11590, 1), 2, 81, 1, 60, "保留" & vbCrLf & "区分") '保留区分
  
  
  Sika(i, 61) = Conv(Mid(LineBuff, 11507, 1), 2, 81, 1, 61, "個装") '個装
  Sika(i, 62) = Conv(Mid(LineBuff, 9089, 2), 2, 81, 1, 62, "Fﾛｰﾙ" & vbCrLf & "指定") 'Fﾛｰﾙ指定
  Sika(i, 63) = Conv(Mid(LineBuff, 53, 1), 2, 81, 1, 63, "BF指定") 'BF指定
  Sika(i, 64) = Conv(Mid(LineBuff, 9600, 1), 2, 81, 1, 64, "CFｽﾃｰﾀｽ") 'CFｽﾃｰﾀｽ
  Sika(i, 65) = Conv(Mid(LineBuff, 11832, 1), 2, 81, 1, 65, "1x2" & vbCrLf & "ﾊﾟﾚｯﾄ") '1x2ﾊﾟﾚｯﾄ
  Sika(i, 66) = Conv(Mid(LineBuff, 11833, 1), 2, 81, 1, 66, "4x8" & vbCrLf & "ﾊﾟﾚｯﾄ") '4x8ﾊﾟﾚｯﾄ
  Sika(i, 67) = Conv(Mid(LineBuff, 11834, 1), 2, 81, 1, 67, "5x10" & vbCrLf & "ﾊﾟﾚｯﾄ") '5x10ﾊﾟﾚｯﾄ
  Sika(i, 68) = Conv(Mid(LineBuff, 11835, 1), 2, 81, 1, 68, "長尺" & vbCrLf & "ﾊﾟﾚｯﾄ") '長尺ﾊﾟﾚｯﾄ
  Sika(i, 69) = Conv(Mid(LineBuff, 11836, 1), 2, 81, 1, 69, "HR" & vbCrLf & "ﾊﾟﾚｯﾄ" & vbCrLf & "区分") 'HRﾊﾟﾚｯﾄ区分
  Sika(i, 70) = Conv(Mid(LineBuff, 11842, 1), 2, 81, 1, 70, "合積" & vbCrLf & "ﾌﾗｸﾞ") '合積ﾌﾗｸﾞ
  Sika(i, 71) = Conv(Mid(LineBuff, 11843, 1), 2, 81, 1, 71, "合積" & vbCrLf & "ﾊﾟﾚｯﾄ" & vbCrLf & "ﾊﾟﾀｰﾝ") '合積ﾊﾟﾚｯﾄﾊﾟﾀｰﾝ
  Sika(i, 72) = Conv(Mid(LineBuff, 11844, 7), 2, 81, 1, 72, "合積" & vbCrLf & "ﾛｯﾄ-1") '合積ﾛｯﾄ-1
  Sika(i, 73) = Conv(Mid(LineBuff, 11851, 7), 2, 81, 1, 73, "合積" & vbCrLf & "ﾛｯﾄ-2") '合積ﾛｯﾄ-2
  Sika(i, 74) = Conv(Mid(LineBuff, 11858, 7), 2, 81, 1, 74, "合積" & vbCrLf & "ﾛｯﾄ-3") '合積ﾛｯﾄ-3
  Sika(i, 75) = Conv(Mid(LineBuff, 11865, 7), 2, 81, 1, 75, "合積" & vbCrLf & "ﾛｯﾄ-4") '合積ﾛｯﾄ-4
  Sika(i, 76) = Conv(Mid(LineBuff, 11872, 1), 2, 91, 1, 76, "ANI" & vbCrLf & "優先" & vbCrLf & "ﾌﾗｸﾞ") 'ANI優先ﾌﾗｸﾞ
  Sika(i, 77) = Conv(Mid(LineBuff, 11873, 1), 2, 91, 1, 77, "ANF" & vbCrLf & "優先" & vbCrLf & "ﾌﾗｸﾞ") 'ANF優先ﾌﾗｸﾞ
  Sika(i, 78) = Conv(Mid(LineBuff, 9105, 6), 2, 95, 3, 78, "設計" & vbCrLf & "ANI-1" & vbCrLf & "板厚") '設計ANI-1板厚
  Sika(i, 79) = Conv(Mid(LineBuff, 583, 3), 2, 92, 3, 79, "設計" & vbCrLf & "ANI-1" & vbCrLf & "温度") '設計ANI-1温度
  Sika(i, 80) = Conv(Mid(LineBuff, 595, 3), 2, 92, 3, 80, "設計" & vbCrLf & "ANI-1" & vbCrLf & "時間") '設計ANI-1時間
  Sika(i, 81) = Conv(Mid(LineBuff, 9111, 6), 2, 95, 3, 81, "設計" & vbCrLf & "ANI-2" & vbCrLf & "板厚") '設計ANI-2板厚
  Sika(i, 82) = Conv(Mid(LineBuff, 586, 3), 2, 92, 3, 82, "設計" & vbCrLf & "ANI-2" & vbCrLf & "温度") '設計ANI-2温度
  Sika(i, 83) = Conv(Mid(LineBuff, 598, 3), 2, 92, 3, 83, "設計" & vbCrLf & "ANI-2" & vbCrLf & "時間") '設計ANI-2時間
  Sika(i, 84) = Conv(Mid(LineBuff, 607, 3), 2, 92, 3, 84, "設計" & vbCrLf & "焼鈍" & vbCrLf & "温度") '設計焼鈍温度
  Sika(i, 85) = Conv(Mid(LineBuff, 610, 3), 2, 92, 3, 85, "設計" & vbCrLf & "焼鈍" & vbCrLf & "時間") '設計焼鈍時間
  Sika(i, 86) = Conv(Mid(LineBuff, 613, 3), 2, 92, 3, 86, "設計" & vbCrLf & "安定化" & vbCrLf & "温度") '設計安定化温度
  Sika(i, 87) = Conv(Mid(LineBuff, 616, 3), 2, 92, 3, 87, "設計" & vbCrLf & "安定化" & vbCrLf & "時間") '設計安定化時間
  Sika(i, 88) = Conv(Mid(LineBuff, 656, 3), 2, 92, 3, 88, "設計" & vbCrLf & "時効化" & vbCrLf & "温度") '設計時効化温度
  Sika(i, 89) = Conv(Mid(LineBuff, 659, 6), 2, 92, 3, 89, "設計" & vbCrLf & "時効化" & vbCrLf & "時間") '設計時効化時間
  Sika(i, 90) = Conv(Mid(LineBuff, 621, 3), 2, 92, 3, 90, "設計" & vbCrLf & "溶体化" & vbCrLf & "温度") '設計溶体化温度
  Sika(i, 91) = Conv(Mid(LineBuff, 11724, 30), 2, 11, 1, 91, "取引先") '取引先
  Sika(i, 92) = Conv(Mid(LineBuff, 11784, 30), 2, 11, 1, 92, "送り先") '送り先
  Sika(i, 93) = Conv(Mid(LineBuff, 11754, 30), 2, 11, 1, 93, "納入先") '納入先
  Sika(i, 94) = Conv(Mid(LineBuff, 89, 8), 2, 11, 1, 94, "納入先ｺｰﾄﾞ") '納入先ｺｰﾄﾞ
  Sika(i, 95) = Conv(Mid(LineBuff, 836, 8), 2, 27, 3, 95, "Ｃｕ") 'Ｃｕ
  Sika(i, 96) = Conv(Mid(LineBuff, 844, 8), 2, 27, 3, 96, "Ｓｉ") 'Ｓｉ
  Sika(i, 97) = Conv(Mid(LineBuff, 852, 8), 2, 27, 3, 97, "Ｆｅ") 'Ｆｅ
  Sika(i, 98) = Conv(Mid(LineBuff, 860, 8), 2, 27, 3, 98, "Ｍｎ") 'Ｍｎ
  Sika(i, 99) = Conv(Mid(LineBuff, 868, 8), 2, 27, 3, 99, "Ｍｇ") 'Ｍｇ
  Sika(i, 100) = Conv(Mid(LineBuff, 876, 8), 2, 27, 3, 100, "Ｚｎ") 'Ｚｎ
  Sika(i, 101) = Conv(Mid(LineBuff, 884, 8), 2, 27, 3, 101, "Ｃｒ") 'Ｃｒ
  Sika(i, 102) = Conv(Mid(LineBuff, 892, 8), 2, 27, 3, 102, "Ｔｉ") 'Ｔｉ
  Sika(i, 103) = Conv(Mid(LineBuff, 900, 8), 2, 27, 3, 103, "Ｂ") 'Ｂ
  Sika(i, 104) = Conv(Mid(LineBuff, 908, 8), 2, 27, 3, 104, "Ｎｉ") 'Ｎｉ
  Sika(i, 105) = Conv(Mid(LineBuff, 916, 8), 2, 27, 3, 105, "Ｖ") 'Ｖ
  Sika(i, 106) = Conv(Mid(LineBuff, 924, 8), 2, 27, 3, 106, "Ｇａ") 'Ｇａ
  Sika(i, 107) = Conv(Mid(LineBuff, 932, 8), 2, 27, 3, 107, "Ｚｒ") 'Ｚｒ
  Sika(i, 108) = Conv(Mid(LineBuff, 940, 8), 2, 27, 3, 108, "Ｂｅ") 'Ｂｅ
  Sika(i, 109) = Conv(Mid(LineBuff, 948, 8), 2, 27, 3, 109, "Ｎａ") 'Ｎａ
  Sika(i, 110) = Conv(Mid(LineBuff, 956, 8), 2, 27, 3, 110, "Ａｌ") 'Ａｌ
  Sika(i, 111) = Conv(Mid(LineBuff, 11814, 9), 2, 27, 3, 111, "Ｐｂ") 'Ｐｂ
  Sika(i, 112) = Conv(Mid(LineBuff, 541, 8), 2, 31, 1, 112, "ﾌﾞﾗｼ" & vbCrLf & "種類C") 'ﾌﾞﾗｼ種類C
  Sika(i, 113) = Conv(Mid(LineBuff, 301, 4), 2, 41, 1, 113, "ﾏｽﾀｰ" & vbCrLf & "NO") 'ﾏｽﾀｰNO
  Sika(i, 114) = Conv(Mid(LineBuff, 305, 2), 2, 41, 1, 114, "仕様" & vbCrLf & "NO") '仕様NO
  Sika(i, 115) = Conv(Mid(LineBuff, 307, 2), 2, 41, 1, 115, "品質" & vbCrLf & "NO") '品質NO
  Sika(i, 116) = Conv(Mid(LineBuff, 309, 2), 2, 41, 1, 116, "製造" & vbCrLf & "NO") '製造NO
  Sika(i, 117) = Conv("", 2, 52, 3, 117, "最終実績" & vbCrLf & "設備後" & vbCrLf & "滞留日数") '最終実績設備後滞留日数
  Sika(i, 118) = Conv("", 2, 55, 3, 118, "仕掛" & vbCrLf & "板厚") '仕掛板厚
  Sika(i, 119) = Conv("", 2, 53, 3, 119, "仕掛" & vbCrLf & "板巾") '仕掛板巾
  Sika(i, 120) = Conv("", 2, 53, 3, 120, "仕掛" & vbCrLf & "板丈") '仕掛板丈
  Sika(i, 121) = Conv("", 2, 51, 1, 121, "仕掛" & vbCrLf & "形状") '仕掛形状
  Sika(i, 122) = Conv(Mid(LineBuff, 11874, 1), 2, 61, 1, 122, "CAF" & vbCrLf & "嵩上" & vbCrLf & "区分") 'CAF嵩上区分
  Sika(i, 123) = Conv(Mid(LineBuff, 11875, 4), 2, 63, 3, 123, "CAF" & vbCrLf & "EL率")  'CAFEL率
  Sika(i, 124) = Conv(Mid(LineBuff, 11889, 4), 2, 63, 3, 124, "以下" & vbCrLf & "表示") '以下表示
  Sika(i, 125) = Conv(Mid(LineBuff, 11879, 8), 2, 63, 3, 125, "嵩上" & vbCrLf & "板厚") '嵩上板厚
  Sika(i, 126) = Conv(Mid(LineBuff, 11894, 4), 2, 63, 3, 126, "TLV" & vbCrLf & "EL率") 'TLVEL率
  Sika(i, 127) = Conv(Mid(LineBuff, 11898, 4), 2, 63, 3, 127, "MS指定" & vbCrLf & "CAF" & vbCrLf & "EL率") 'MS指定CAFEL率
  Sika(i, 128) = Conv(Mid(LineBuff, 11910, 4), 2, 63, 3, 128, "MS指定" & vbCrLf & "以下" & vbCrLf & "表示") 'MS指定以下表示
  Sika(i, 129) = Conv(Mid(LineBuff, 11902, 8), 2, 63, 3, 129, "MS指定" & vbCrLf & "嵩上" & vbCrLf & "板厚") 'MS指定嵩上板厚
  Sika(i, 130) = Conv(Mid(LineBuff, 11914, 4), 2, 63, 3, 130, "MS指定" & vbCrLf & "TLV" & vbCrLf & "EL率") 'MS指定TLVEL率
  Sika(i, 131) = Conv(Mid(LineBuff, 187, 1), 2, 71, 1, 131, "ｽﾌﾟｰﾙ" & vbCrLf & "種別") 'ｽﾌﾟｰﾙ種別
  Sika(i, 132) = Conv(Mid(LineBuff, 191, 3), 2, 71, 3, 132, "ｽﾌﾟｰﾙ" & vbCrLf & "内径") 'ｽﾌﾟｰﾙ内径
  Sika(i, 133) = Conv(Mid(LineBuff, 200, 4), 2, 71, 3, 133, "ｽﾌﾟｰﾙ" & vbCrLf & "肉厚") 'ｽﾌﾟｰﾙ肉厚
  Sika(i, 134) = Conv(Mid(LineBuff, 204, 5), 2, 71, 3, 134, "ｽﾌﾟｰﾙ" & vbCrLf & "巾") 'ｽﾌﾟｰﾙ巾
  Sika(i, 135) = Conv(Mid(LineBuff, 214, 5), 2, 82, 3, 135, "単重" & vbCrLf & "下限") '単重下限
  Sika(i, 136) = Conv(Mid(LineBuff, 209, 5), 2, 82, 3, 136, "単重" & vbCrLf & "目標") '単重目標
  Sika(i, 137) = Conv(Mid(LineBuff, 219, 5), 2, 82, 3, 137, "単重" & vbCrLf & "上限") '単重上限
  Sika(i, 138) = Conv(Mid(LineBuff, 238, 5), 2, 82, 3, 138, "外径" & vbCrLf & "下限") '外径下限
  Sika(i, 139) = Conv(Mid(LineBuff, 233, 5), 2, 82, 3, 139, "外径" & vbCrLf & "目標") '外径目標
  Sika(i, 140) = Conv(Mid(LineBuff, 243, 5), 2, 82, 3, 140, "外径" & vbCrLf & "上限") '外径上限
  Sika(i, 141) = Conv(Mid(LineBuff, 45, 1), 2, 91, 1, 141, "振替" & vbCrLf & "区分") '振替区分
  Sika(i, 142) = Conv(Mid(LineBuff, 9360, 6), 1, 96, 1, 142, "Yﾏｰｸ日") 'Yﾏｰｸ日
  Sika(i, 143) = Conv(Mid(LineBuff, 11944, 1), 2, 11, 1, 143, "HOT" & vbCrLf & "PT") 'HOTPT
  Sika(i, 144) = Conv(Mid(LineBuff, 11945, 5), 2, 12, 3, 144, "HOT" & vbCrLf & "表面ｵﾌ") 'HOT表面ｵﾌ
  Sika(i, 145) = Conv(Mid(LineBuff, 11950, 5), 2, 12, 3, 145, "次工程" & vbCrLf & "持込ｵﾌ") '次工程持込ｵﾌ
  Sika(i, 146) = Conv(Mid(LineBuff, 11955, 6), 2, 12, 3, 146, "HOT" & vbCrLf & "枚数") 'HOT枚数
  Sika(i, 147) = Conv(Mid(LineBuff, 11961, 5), 2, 13, 3, 147, "HOT" & vbCrLf & "倍取" & vbCrLf & "丈") 'HOT倍取丈
  Sika(i, 148) = Conv(Mid(LineBuff, 11966, 3), 2, 12, 3, 148, "HOT" & vbCrLf & "倍取" & vbCrLf & "数") 'HOT倍取数
  Sika(i, 149) = Conv(Mid(LineBuff, 11969, 3), 2, 12, 3, 149, "HOT" & vbCrLf & "倍取" & vbCrLf & "枚数") 'HOT倍取枚数
  Sika(i, 150) = Conv(Mid(LineBuff, 11972, 5), 2, 13, 3, 150, "HOT" & vbCrLf & "半割丈") 'HOT半割丈
  Sika(i, 151) = Conv(Mid(LineBuff, 11977, 3), 2, 12, 3, 151, "HOT" & vbCrLf & "半割数") 'HOT半割数
  Sika(i, 152) = Conv(Mid(LineBuff, 11980, 3), 2, 12, 3, 152, "HOT" & vbCrLf & "半割枚数") 'HOT半割枚数
  Sika(i, 153) = Conv(Mid(LineBuff, 11983, 2), 2, 11, 1, 153, "製板" & vbCrLf & "ｶｰﾄﾞ" & vbCrLf & "展開") '製板ｶｰﾄﾞ展開
  Sika(i, 154) = Conv(Mid(LineBuff, 283, 1), 2, 21, 1, 154, "表面" & vbCrLf & "処理" & vbCrLf & "ｺｰﾄﾞ") '表面処理ｺｰﾄﾞ
  Sika(i, 155) = Conv(Mid(LineBuff, 11089, 6), 2, 33, 3, 155, "試験" & vbCrLf & "引張強さ" & vbCrLf & "AV") '試験引張強さAV
  Sika(i, 156) = Conv(Mid(LineBuff, 11125, 6), 2, 33, 3, 156, "試験" & vbCrLf & "耐力" & vbCrLf & "AV") '試験耐力AV
  Sika(i, 157) = Conv(Mid(LineBuff, 11107, 6), 2, 33, 3, 157, "試験" & vbCrLf & "伸び" & vbCrLf & "AV") '試験伸びAV
  Sika(i, 158) = Conv(Mid(LineBuff, 8030, 6), 2, 33, 3, 158, "検査" & vbCrLf & "引張強さ" & vbCrLf & "AV") '検査引張強さAV
  Sika(i, 159) = Conv(Mid(LineBuff, 8066, 6), 2, 33, 3, 159, "検査" & vbCrLf & "耐力" & vbCrLf & "AV") '検査耐力AV
  Sika(i, 160) = Conv(Mid(LineBuff, 8048, 6), 2, 33, 3, 160, "検査" & vbCrLf & "伸び" & vbCrLf & "AV") '検査伸びAV
  Sika(i, 161) = Conv(Mid(LineBuff, 9376, 1), 2, 41, 1, 161, "自動引当" & vbCrLf & "ｷｬﾝｾﾙ") '自動引当ｷｬﾝｾﾙ
  Sika(i, 162) = Conv(Mid(LineBuff, 9377, 9), 2, 41, 1, 162, "試験" & vbCrLf & "担当者") '試験担当者
  Sika(i, 163) = Conv(Mid(LineBuff, 11985, 1), 2, 41, 1, 163, "仮梱包" & vbCrLf & "ﾌﾗｸﾞ") '仮梱包ﾌﾗｸﾞ
  Sika(i, 164) = Conv(Mid(LineBuff, 11986, 6), 1, 46, 1, 164, "仮梱日") '仮梱日
 
  For n = 1 To 20
    'LOOP処理のための加算用数値計算
    Add1 = (n - 1) * 11 '11種類
    Add2 = (n - 1) * 266 '266文字毎
    
    Sika(i, 165 + Add1) = Conv(Mid(LineBuff, 1191 + Add2, 4), 2, 51, 1, 165 + Add1, "設計" & vbCrLf & "設備" & n) '設計設備1～20
    Sika(i, 166 + Add1) = Conv(Mid(LineBuff, 1195 + Add2, 8), 2, 55, 3, 166 + Add1, "設計" & vbCrLf & "板厚" & n) '設計板厚1～20
    Sika(i, 167 + Add1) = Conv(Mid(LineBuff, 1203 + Add2, 8), 2, 53, 3, 167 + Add1, "設計" & vbCrLf & "板巾" & n) '設計板巾1～20
    Sika(i, 168 + Add1) = Conv(Mid(LineBuff, 1211 + Add2, 8), 2, 53, 3, 168 + Add1, "設計" & vbCrLf & "板丈" & n) '設計板丈1～20
    Sika(i, 169 + Add1) = Conv(Mid(LineBuff, 1244 + Add2, 1), 2, 51, 1, 169 + Add1, "設計" & vbCrLf & "形状" & n) '設計形状1～20
    Sika(i, 170 + Add1) = Conv(Mid(LineBuff, 1236 + Add2, 8), 2, 52, 3, 170 + Add1, "設計" & vbCrLf & "枚本" & n)  '設計枚本1～20
    Sika(i, 171 + Add1) = Conv(Mid(LineBuff, 1228 + Add2, 8), 2, 52, 3, 171 + Add1, "設計" & vbCrLf & "重量" & n) '設計重量1～20
    Sika(i, 172 + Add1) = Conv(Mid(LineBuff, 1268 + Add2, 4), 2, 51, 1, 172 + Add1, "実績" & vbCrLf & "設備" & n) '実績設備1～20
    Sika(i, 173 + Add1) = Conv(Mid(LineBuff, 1310 + Add2, 8), 2, 52, 3, 173 + Add1, "実績" & vbCrLf & "枚本" & n) '実績枚本1～20
    Sika(i, 174 + Add1) = Conv(Mid(LineBuff, 1302 + Add2, 8), 2, 52, 3, 174 + Add1, "実績" & vbCrLf & "重量" & n) '実績重量1～20
    Sika(i, 175 + Add1) = Conv(Mid(LineBuff, 1334 + Add2, 15), 1, 56, 1, 175 + Add1, "実績" & vbCrLf & "終了" & n) '実績終了1～20
    
  Next n
  
    
    If i >= 2 Then
      Call データ変換 'フラグの変換や空欄処理
    End If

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

    With ActiveWorkbook.Sheets(WsName).Tab
        .Color = &H80FF80
        .TintAndShade = 0
    End With

  Time1 = Timer - Time1
  Set ws1 = Nothing  'ｵﾌﾞｼﾞｪｸﾄの解放
  MsgBox "更新が完了しました。" & vbCrLf & "実行時間は" & Format(Time1, "0.0") & "秒 ", vbInformation
End Sub
'フラグの変換や空欄処理（データの最終調整）
Sub データ変換()

Dim a As Long '汎用ｶｳﾝﾀ
Dim b As Long '汎用ｶｳﾝﾀ
Dim c As Long '汎用ｶｳﾝﾀ
Dim midT As Single
Dim midW As Single
Dim midL As Single
Dim midD As Single

  If Mid(Sika(i, 2), 1, 4) = "0000" Then Sika(i, 2) = "" '鋳造番号-空白処理
  If Mid(Sika(i, 3), 1, 4) = "0000" Then Sika(i, 3) = "" '検査番号-空白処理
  If Val(Sika(i, 4)) = 0 Then Sika(i, 4) = "" 'ｵｰﾀﾞｰ番号-空白処理

  '0.5本ｶｰﾄﾞ区分
  Select Case Sika(i, 20)
    Case Is = "0": Sika(i, 20) = "一本口"
    Case Is = "1": Sika(i, 20) = "厚別親"
    Case Is = "2": Sika(i, 20) = "切別親"
    Case Is = "3": Sika(i, 20) = "子ｶｰﾄﾞ"
    Case Is = "9": Sika(i, 20) = "0.5本残"
  End Select
  
  '地取区分
  Select Case Sika(i, 23)
    Case Is = "0": Sika(i, 23) = "一般"
    Case Is = "2": Sika(i, 23) = "再地取"
    Case Is = "4": Sika(i, 23) = "計画"
  End Select

 '納期符号
  Select Case Sika(i, 56)
    Case Is = "1": Sika(i, 56) = "1:事前約束品"
    Case Is = "2": Sika(i, 56) = "2:顧客指定品"
    Case Is = "3": Sika(i, 56) = "3:短納期品"
    Case Is = "4": Sika(i, 56) = "4:当月売上品"
    Case Is = "5": Sika(i, 56) = "5:顧客在庫品"
    Case Is = "6": Sika(i, 56) = "6:看_敷_中素"
    Case Is = "C": Sika(i, 56) = "C:中間素材"
    Case Is = "D": Sika(i, 56) = "D:HOTﾀﾞﾐｰ"
    Case Is = "K": Sika(i, 56) = "K:皮材"
    Case Is = "G": Sika(i, 56) = "G:技革品"
    Case Is = "S": Sika(i, 56) = "S:予備資材"
    Case Is = "Y": Sika(i, 56) = "Y:原価見積"
    Case Is = "Z": Sika(i, 56) = "Z:ﾏｽﾀｰﾛｯﾄ"
  End Select

 '特急区分
  Select Case Sika(i, 59)
    Case Is = 0: Sika(i, 59) = ""
    Case Is = 1: Sika(i, 59) = "約"
    Case Is = 2: Sika(i, 59) = "特"
  End Select

 '保留区分
  Select Case Sika(i, 60)
    Case Is = 0: Sika(i, 60) = "" '異常なし
    Case Is = 1: Sika(i, 60) = "工" '工程
    Case Is = 2: Sika(i, 60) = "R" 'R
    Case Is = 3: Sika(i, 60) = "F" '仕
    Case Is = 4: Sika(i, 60) = "A" '仕
    Case Is = 5: Sika(i, 60) = "K" '検
    Case Is = 6: Sika(i, 60) = "B" 'B
    Case Is = 7: Sika(i, 60) = "ｽｹ"
    Case Is = 8: Sika(i, 60) = "解"
  End Select

 'CFｽﾃｰﾀｽ
  Select Case Sika(i, 64)
    Case Is = 0: Sika(i, 64) = ""
    Case Is = 1: Sika(i, 64) = "準"
    Case Is = 2: Sika(i, 64) = "炉"
    Case Is = 3: Sika(i, 64) = "炉"
  End Select

 '合積ﾌﾗｸﾞ
  Select Case Sika(i, 70)
    Case Is = 0: Sika(i, 70) = ""
    Case Is = 1: Sika(i, 70) = "子"
    Case Is = 2: Sika(i, 70) = "親"
  End Select

 '合積ﾊﾟﾚｯﾄﾊﾟﾀｰﾝ
  Select Case Sika(i, 71)
    Case Is = 0: Sika(i, 71) = ""
    Case Is = 1: Sika(i, 71) = "1x2"
    Case Is = 2: Sika(i, 71) = "4x8"
    Case Is = 3: Sika(i, 71) = "5x10"
    Case Is = 4: Sika(i, 71) = "Long"
  End Select

  'HRﾛｯﾄ最終->時効化ﾃﾞｰﾀｺﾝﾊﾞｰﾄ (2HI･HOTは､時効化温度を最終温度にｾｯﾄしているため)
  If Sika(i, 26) = "10" Or Sika(i, 26) = "20" Then
    If Sika(i, 16) Like "T*" And Sika(i, 84) <> "" Then
      Sika(i, 88) = Sika(i, 84)
      Sika(i, 89) = Sika(i, 85)
      Sika(i, 84) = ""
      Sika(i, 85) = ""
    End If
  End If

 '試験担当者
  If Len(Sika(i, 162)) = 9 And Mid(Sika(i, 162), 9, 1) = "0" Then
    Sika(i, 162) = Replace(Sika(i, 162), "0", "")
  End If


 '単重->枚数変換
  If Sika(i, 25) Like "2*" Or Sika(i, 25) = "10" Then
    If Sika(i, 21) = "" Or Sika(i, 22) = "" Then
       Sika(i, 21) = ""
    Else
     ' Sika(i, 21) = Application.WorksheetFunction.Round(Sika(i, 21 + 1) / Sika(i, 21), 0)
    End If
  Else
    Sika(i, 21) = ""
  End If

  If Sika(i, 28) = "0000" Then Sika(i, 28) = "" '試験票対応Ｎｏ-空白処理
  If Sika(i, 53) = "0000000" Then Sika(i, 53) = ""   '53名称-空白処理
  If Sika(i, 61) = "0" Then Sika(i, 61) = ""   '個装-空白処理

  For c = 72 To 75
    If Sika(i, c) = "0000000" Then Sika(i, c) = "" '合積ﾊﾟﾚｯﾄ-空白処理
  Next c

  If Sika(i, 112) = "00000000" Then Sika(i, 112) = ""   'ﾌﾞﾗｼ条件-空白処理


'=====焼鈍温度変換=============================
'ANI1
  If Sika(i, 78) = 0 Then Sika(i, 78) = ""

  If Sika(i, 79) = 0 Then
    Sika(i, 79) = ""
    Sika(i, 80) = ""
  ElseIf Sika(i, 79) = 30 Then '30x0.0はﾃﾞｰﾀｶｯﾄ
    Sika(i, 79) = ""
    Sika(i, 80) = ""
  End If

'ANI2
  If Sika(i, 81) = 0 Then Sika(i, 81) = ""

  If Sika(i, 82) = 0 Then
    Sika(i, 82) = ""
    Sika(i, 83) = ""
  End If

'最終温度
  If Sika(i, 84) = 0 Then
    Sika(i, 84) = ""
    Sika(i, 85) = ""
  End If

'安定化温度
  If Sika(i, 86) = 0 Then
    Sika(i, 86) = ""
    Sika(i, 87) = ""
  End If

'時効化温度
  If Sika(i, 88) = 0 Or Sika(i, 88) = 404 Then
    Sika(i, 88) = ""
    Sika(i, 89) = ""
  Else '分単位変換
    Sika(i, 89) = Val(Sika(i, 89)) * 60
  End If

'溶体化温度
  Select Case Sika(i, 90)
    Case Is = 0: Sika(i, 90) = ""
    Case Is = 404: Sika(i, 90) = ""
  End Select

'LNﾛｯﾄ各->時効化ﾃﾞｰﾀｺﾝﾊﾞｰﾄ
  If Sika(i, 26) Like "4*" And Sika(i, 16) Like "T*" Then

    If Sika(i, 90) <> "" Then

      '余分な温度時間ﾃﾞｰﾀをｶｯﾄ
      Select Case Sika(i, 90)
        Case Is = Sika(i, 79): Sika(i, 79) = "": Sika(i, 80) = ""
        Case Is = Sika(i, 82): Sika(i, 82) = "": Sika(i, 83) = ""
        Case Is = Sika(i, 84): Sika(i, 84) = "": Sika(i, 85) = ""
      End Select

      '最終->時効化ｺﾝﾊﾞｰﾄ
      If Sika(i, 90) <> Sika(i, 84) And Sika(i, 88) = "" And Sika(i, 84) <> "" Then
        Sika(i, 88) = Sika(i, 84)
        Sika(i, 89) = Sika(i, 85)
        Sika(i, 84) = ""
        Sika(i, 85) = ""
        Sika(i, 86) = ""
        Sika(i, 87) = ""
      '安定化->時効化ｺﾝﾊﾞｰﾄ
      ElseIf Sika(i, 90) <> Sika(i, 86) And Sika(i, 88) = "" And Sika(i, 86) <> "" Then
        Sika(i, 88) = Sika(i, 86)
        Sika(i, 89) = Sika(i, 87)
        Sika(i, 86) = ""
        Sika(i, 87) = ""
      End If

    End If

  End If
  
  For c = 165 To 384 Step 11

    a = a + 1

    If Sika(i, c) <> "" Then
      midT = Val(Sika(i, c + 1)) '仕掛厚
      midW = Val(Sika(i, c + 2)) '仕掛幅
      midL = Val(Sika(i, c + 3)) '仕掛丈
      midD = Val(Sika(i, c + 4)) '仕掛径
    End If


    '設計コース集計
    If Sika(i, c) <> "" Then
      Sika(i, 29) = Trim(Sika(i, 29) & " " & Sika(i, c))
    End If
    '実績コース集計
    If Sika(i, c + 7) <> "" Then
      Sika(i, 30) = Trim(Sika(i, 30) & " " & Sika(i, c + 7))
    End If

    '残コース集計
    If Sika(i, 34) <= a And b <> 1 And Sika(i, c + 7) = "" Then
      Sika(i, 31) = Trim(Sika(i, 31) & " " & Sika(i, c))
      If Sika(i, c) Like "KE*" Then
        b = 1
      End If
    ElseIf Sika(i, 34) <= a And b = 1 Then
      Exit For
    End If

    '最終実績設備
    If Val(Sika(i, 34)) - 1 = a Then
      Sika(i, 32) = Sika(i, c + 7)

      '仕掛ｻｲｽﾞ､滞留日数
'      If Sika(i, c + 10) <> "" Then
'        Sika(i, 117) = Application.WorksheetFunction.Round(CDate(Date & " " & "06:00:00") - Val(Sika(i, c + 10)), 1)
'      End If

      Sika(i, 118) = midT '仕掛厚
      Sika(i, 119) = midW '仕掛幅
      Sika(i, 120) = midL '仕掛丈
      Sika(i, 121) = midD '仕掛径
      
    '現仕掛設備抜出
    ElseIf Sika(i, 34) = a And Sika(i, c + 7) = "" Then
      Sika(i, 33) = Sika(i, c)
    End If

  Next c

  '=====進度情報実績設備日付変換================================
  For c = 165 To 384 Step 11
    If Sika(i, c + 7) = "" Or left(Sika(i, c + 10), 6) = "000000" Then  '設備実績なし Or 設備実績ありで、時間０実績
      Sika(i, c + 10) = ""
    Else
      '=====ICAS日付を通常の日付に変換==========
'      On Error Resume Next 'ｴﾗｰ無視
      If IsDate(Sika(i, c + 10)) = True Then
        If CDate(TimeValue(Sika(i, c + 10))) >= CDate("00:00:00") And CDate(TimeValue(Sika(i, c + 10))) < CDate("07:00:00") Then
            '00:00～07:00までは､日付＋１
          Sika(i, c + 10) = DateAdd("d", 1, Sika(i, c + 10))
        End If
      Else
        Sika(i, c + 10) = "ERROR" 'Date型をﾁｪｯｸし違う場合はｴﾗｰ表示
        ws1.Cells(i, c + 10).Interior.Color = RGB(255, 0, 0) 'セルを赤色に配色
      End If
'      On Error GoTo 0 'ｴﾗｰ確認通常
    End If
  Next c

For c = 165 To 384 Step 11
  '設備が0だったら空白に置き換え
  If Sika(i, c) = 0 Then Sika(i, c) = ""
  'ﾃﾞｰﾀが0だったら空白に置き換え
  For b = 1 To 10
    If Sika(i, c + b) = 0 Then Sika(i, c + b) = ""
  Next b
Next c
      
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
