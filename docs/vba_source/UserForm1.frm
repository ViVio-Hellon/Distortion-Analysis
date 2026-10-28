Attribute VB_Name = "UserForm1"
Attribute VB_Base = "0{523566E8-7620-4BD8-9326-F33B3800DFE1}{9489B80A-41F5-4C42-9CA8-1D1E2A89880B}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub CommandButton29_Click()
Application.ScreenUpdating = False
Call Kousei
Call Hantei
Call Hantei1_2
Call 履歴保存
Application.ScreenUpdating = True
End Sub

Private Sub CommandButton31_Click()
Call Hantei
Call Hantei1_2
End Sub

Private Sub CommandButton32_Click()
'定盤校正データ出力************************************************
Application.ScreenUpdating = False '処理高速化のための画面更新停止
If Me.CB4.text = "" Then Exit Sub
Dim HizumiFilename As String
HizumiFilename = Me.CB4

Workbooks.Open fileName:="\\NLM-LANDISK\disk1\Data\Hizumi" & "\" & HizumiFilename
Call HizumiHosei読込
Application.DisplayAlerts = False
Workbooks(HizumiFilename).Close
Application.DisplayAlerts = True

SheetsName = "定盤ゼロ点"
Call シートの存在チェック

Dim SumH As Double
Dim AveH As Double
Dim n As Long
SumH = 0 '初期化
n = 0

For a = 1 To 80
  For b = 1 To 42
    Cells(a, b) = Val(HizumiHosei(a, b))
    SumH = SumH + HizumiHosei(a, b)
    n = n + 1
  Next b
Next a

    Cells.Select
    Selection.ColumnWidth = 0.77
    Selection.RowHeight = 7.5
    Range("B2").Select
    Range(Selection, Selection.End(xlDown)).Select
    Range(Selection, Selection.End(xlToRight)).Select
    Selection.FormatConditions.AddColorScale ColorScaleType:=3
    Selection.FormatConditions(Selection.FormatConditions.count).SetFirstPriority
    Selection.FormatConditions(1).ColorScaleCriteria(1).Type = _
        xlConditionValueLowestValue
    With Selection.FormatConditions(1).ColorScaleCriteria(1).FormatColor
        .Color = 13011546
        .TintAndShade = 0
    End With
    Selection.FormatConditions(1).ColorScaleCriteria(2).Type = _
        xlConditionValuePercentile
    Selection.FormatConditions(1).ColorScaleCriteria(2).Value = 50
    With Selection.FormatConditions(1).ColorScaleCriteria(2).FormatColor
        .Color = 16776444
        .TintAndShade = 0
    End With
    Selection.FormatConditions(1).ColorScaleCriteria(3).Type = _
        xlConditionValueHighestValue
    With Selection.FormatConditions(1).ColorScaleCriteria(3).FormatColor
        .Color = 7039480
        .TintAndShade = 0
    End With
    Columns("AS:AS").ColumnWidth = 6
    Columns("AT:AT").ColumnWidth = 4
    Columns("AU:AU").ColumnWidth = 4

   RYOIKI = "R2C2:R80C42"
   Cells(3, 45) = "Ave."
   Cells(4, 45) = "MAX"
   Cells(5, 45) = "MIN"
   Cells(6, 45) = "MAX-MIN"
   Cells(7, 45) = "MEDIAN"
   Cells(8, 45) = "MODE"
   
   Cells(3, 46).FormulaR1C1 = "=AVERAGE(" & RYOIKI & ")"
   Cells(4, 46).FormulaR1C1 = "=MAX(" & RYOIKI & ")"
   Cells(5, 46).FormulaR1C1 = "=MIN(" & RYOIKI & ")"
   Cells(6, 46).FormulaR1C1 = "=MAX(" & RYOIKI & ")" & "-MIN(" & RYOIKI & ")"
   Cells(7, 46).FormulaR1C1 = "=MEDIAN(" & RYOIKI & ")"
   Cells(8, 46).FormulaR1C1 = "=MODE(" & RYOIKI & ")"
   Cells(3, 46).NumberFormatLocal = "0"
   Cells(4, 46).NumberFormatLocal = "0"
   Cells(5, 46).NumberFormatLocal = "0"
   Cells(6, 46).NumberFormatLocal = "0"
   Cells(7, 46).NumberFormatLocal = "0"
   Cells(8, 46).NumberFormatLocal = "0"

AveH = SumH / n

'異常値検出ロジック********************************************************
n = 0 '異常数カウンタ


For a = 1 To 80
  For b = 1 To 42
  
    If a >= 2 And b >= 2 And HizumiHosei(a, b) <= UserForm1.TB1 Then
    n = n + 1
    Com(n, 1) = HizumiHosei(a, 1)
    Com(n, 2) = HizumiHosei(1, b)
    Com(n, 3) = HizumiHosei(a, b)
    Cells(a, b).Select
    Call マーキング
    End If
    
  Next b
Next a

Cells(10, 45) = "行"
Cells(10, 46) = "列"
Cells(10, 47) = "数値"

For k = 1 To n

Cells(10 + k, 45) = Com(k, 1)
Cells(10 + k, 46) = Com(k, 2)
Cells(10 + k, 47) = Com(k, 3)

Next k

Application.ScreenUpdating = True '画面更新停止解除
End Sub

Private Sub CommandButton33_Click()
UserForm1.Tag = "" 'フラグリセット

'歪データのみの強制読込
Application.ScreenUpdating = False '処理高速化のための画面更新停止
Application.DisplayAlerts = False
'寸法
If UserForm1.Label23 = 1 And Me.TestCheck Then
  If Me.ComboBox2.text = "" Then Me.ComboBox2.ListIndex = 0
  SheetsName = "DATA"
  Call シートの存在チェック
  
  Call DIRINFO2読込
  '実行ボタン　歪実績の収集
  Workbooks.Open fileName:="\\NLM-LANDISK\disk1\Data\" & folderName(k) & "\" & UserForm1.ComboBox3 & "\" & "JYOUBAN.csv"
  Cells.Copy
  
  ThisWorkbook.Activate
  ActiveSheet.Paste
  Application.CutCopyMode = False
  Workbooks("JYOUBAN.csv").Close
  ThisWorkbook.Sheets("DATA").Visible = False
Else
  MsgBox "テスト材測定後にLoadしてください。", vbExclamation
  Exit Sub
End If
'デフォルト校正
Dim Fpath As String:   Fpath = "\\NLM-LANDISK\disk1\Data\KOUSEI\"
Dim KFolder As String: KFolder = FolderDateCreate(Fpath) '最新フォルダ名
If UserForm1.Tag = "Stop" Or KFolder = "" Then '当日フォルダがないかフォルダ自体ない場合
  UserForm1.Tag = ""
  Exit Sub
End If
Dim Kfile As String: Kfile = GetLatestModifiedFilePath(Fpath & KFolder) '最新ファイル名
If Kfile = "" Then Exit Sub
If Not IsBookOpened(Kfile) Then
  SheetsName = "KouseiData"
  Call シートの存在チェック
  Dim BK As Workbook: Set BK = Workbooks.Open(fileName:=Kfile)
  BK.Sheets(KFolder & "_KOUSEI").Cells.Copy

  ThisWorkbook.Activate
  ThisWorkbook.Sheets("KouseiData").Paste
  Application.CutCopyMode = False
  
  ThisWorkbook.Sheets("KouseiData").Visible = False
  ThisWorkbook.Sheets("校正記録").Activate
  BK.Close
Else
  MsgBox "ファイルが開いています"
  Exit Sub
End If
MsgBox "出力OK"
Application.DisplayAlerts = True
Application.ScreenUpdating = True
End Sub

Private Sub CommandButton34_Click()
If MsgBox("クリアしますか？", vbYesNo) = vbYes Then
  If Not WsCheck("校正記録") Then Exit Sub
  Dim SH As Worksheet: Set SH = ThisWorkbook.Sheets("校正記録")
  Dim TempClear As Range: Set TempClear = Range(SH.Cells(9, 3), SH.Cells(39, 23))
  TempClear.ClearContents
  
  Dim i As Long
  For i = 1 To 31
    SH.Cells(i + 8, 2) = i & "日"
  Next i
  
  
  Dim Hrange As Range: Set Hrange = Range(SH.Cells(9, 3), SH.Cells(39, 13))
  Dim Lrange As Range: Set Lrange = Range(SH.Cells(9, 15), SH.Cells(39, 21))
  
  Hrange.NumberFormatLocal = "0.0_);[赤](0.0)"
  Lrange.NumberFormatLocal = "0.000_);[赤](0.000)"
End If
End Sub

Private Sub CommandButton35_Click()
Dim ws As Worksheet
For Each ws In ThisWorkbook.Worksheets
  ws.Visible = xlSheetVisible
Next ws
End Sub

Private Sub CommandButton36_Click()
Dim ws As Worksheet
For Each ws In ThisWorkbook.Worksheets
  If ws.Name <> "板厚補正値" And ws.Name <> "公差外" And ws.Name <> "校正記録" And ws.Name <> "梱包実績日報" And ws.Name <> "帳票" And ws.Name <> "日報" Then
    ws.Visible = False
  End If
Next ws
End Sub

Private Sub Frame1_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
Call TimerStart
End Sub

Private Sub PrintB_Click()
Dim ListPass As String: ListPass = "C:\Users\NLM\Documents\【1】業務\品質関係\高精度\"
Dim ListName As String: ListName = "高精度公差.xlsx"
If ReadCheck(ListPass & ListName, 1) = False Then
  MsgBox ListPass & ListName & "がありません" & "_NameConv", vbCritical
  Exit Sub
End If
Application.ScreenUpdating = False
Application.DisplayAlerts = False
Dim KenBook As Workbook: Set KenBook = Workbooks.Open(ListPass & ListName, UpdateLinks:=3)
Dim ws As Worksheet 'ﾜｰｸｼｰﾄ
Dim WsC As Boolean: WsC = False 'ｼｰﾄを探す
For Each ws In KenBook.Worksheets
  If ws.Name = "目視チェックシート" Then
    WsC = True
    Exit For
  End If
Next ws
Set ws = Nothing

If WsC Then
  If MsgBox("印刷する？", vbYesNo) = vbYes Then
    Application.PrintCommunication = False
    KenBook.Sheets("目視チェックシート").PrintOut Copies:=1, Collate:=True, IgnorePrintAreas:=False
  End If
Else
  MsgBox ListPass & "「目視チェックシート」ｼｰﾄがありません。" & vbCrLf & "やり直してください。", vbExclamation
  Exit Sub
End If
KenBook.Close
Application.ScreenUpdating = True
Application.DisplayAlerts = True
End Sub

Private Sub TestCommand_Click()
Call 履歴保存
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
Call TimerStop
End Sub
Private Sub Frame2_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
Call TimerStop
End Sub
Private Sub ComboBox4_Change()
Application.ScreenUpdating = False '処理高速化のための画面更新停止
UserForm1.ComboBox3.Clear 'コンボボックスの初期化
UserForm1.Label28 = "" 'ラベルの初期化
UserForm1.Label29 = "" 'ラベルの初期化

Call DIRINFO2読込

Flag1 = 0 'ITAINFO
flag2 = 0 'LOTINFO

'ITAINFO.csvがある場合******************************************************************
Dim checkbuf As String: checkbuf = "\\NLM-LANDISK\disk1\Data\" & folderName(k) & "\" & "ITAINFO.csv"
With CreateObject("Scripting.FileSystemObject")

    If .FileExists(checkbuf) Then  '目的のﾌｧｲﾙﾁｪｯｸ
    
    Flag1 = 1
    
    Workbooks.Open fileName:=checkbuf
    Call ITAINFO読込
    
    UserForm1.Label8 = itaMai
    UserForm1.Label17 = Flag1
    
    Application.DisplayAlerts = False
    Workbooks("ITAINFO.csv").Close
    Application.DisplayAlerts = True
    
    Else
    End If
    
End With
'***************************************************************************************
    
'LOTINFO.csvがある場合******************************************************************
checkbuf = "\\NLM-LANDISK\disk1\Data\" & folderName(k) & "\" & "LOTINFO.csv"
With CreateObject("Scripting.FileSystemObject")
    If .FileExists(checkbuf) Then  '目的のﾌｧｲﾙﾁｪｯｸ
    flag2 = 1

    Workbooks.Open fileName:=checkbuf
    Call LOTINFO読込
    
    UserForm1.Label22 = LOTINFO(9) '材質
    UserForm1.Label19 = LOTINFO(10) '調質
    UserForm1.Label9 = Format$(LOTINFO(11), "0.000") '板厚
    UserForm1.Label10 = Format(LOTINFO(12), "0.0") '板幅
    UserForm1.Label11 = Format$(LOTINFO(13), "0.0") '板丈
    UserForm1.Label12 = LOTINFO(20) '用途ｺｰﾄﾞ
    UserForm1.Label13 = LOTINFO(21) '用途名

    UserForm1.Label18 = flag2
    
    Application.DisplayAlerts = False
    Workbooks("LOTINFO.csv").Close
    Application.DisplayAlerts = True
    
    Else
    End If
    
End With
'***********************************************************************************************

If UserForm1.ComboBox3.ListCount > 0 Then
UserForm1.ComboBox3.ListIndex = 0
End If

Application.ScreenUpdating = True '画面更新停止解除

End Sub

Private Sub CommandButton1_Click()
Application.ScreenUpdating = False '処理高速化のための画面更新停止
If UserForm1.Label23 = 1 And UserForm1.Label26 = 1 Then
  Call メイン処理
Else
  MsgBox "対象のデータがありません。"
End If
Application.ScreenUpdating = True '画面更新停止解除
End Sub

Private Sub ComboBox2_Change()
Dim a As Long
'Application.ScreenUpdating = False '処理高速化のための画面更新停止
UserForm1.ComboBox3.Clear 'コンボボックスの初期化
UserForm1.Label28 = "" 'ラベルの初期化
UserForm1.Label29 = "" 'ラベルの初期化

Call DIRINFO2読込

Flag1 = 0 'ITAINFO
flag2 = 0 'LOTINFO

'ITAINFO.csvがある場合
Dim checkbuf As String: checkbuf = "\\NLM-LANDISK\disk1\Data\" & folderName(k) & "\" & "ITAINFO.csv"
With CreateObject("Scripting.FileSystemObject")
    If .FileExists(checkbuf) Then  '目的のﾌｧｲﾙﾁｪｯｸ
    Flag1 = 1
    
    Dim n As Long: n = GetCSVRowCount(checkbuf)
    
'    Workbooks.Open FileName:=checkbuf
'    Call ITAINFO読込
    UserForm1.Label8 = n 'itaMai
    UserForm1.Label17 = Flag1
'    Application.DisplayAlerts = False
'    Workbooks("ITAINFO.csv").Close
'    Application.DisplayAlerts = True
      '板番号をフォルダ有無から作成******************************************************
      For a = 1 To 50
        checkbuf = "\\NLM-LANDISK\disk1\Data\" & folderName(k) & "\P0" & Format(a, "00")
        If .FolderExists(checkbuf) Then
          UserForm1.ComboBox3.AddItem "P0" & Format(a, "00")
        End If
      Next a
      '**********************************************************************************
    End If
End With
    
'LOTINFO.csvがある場合******************************************************************
'CSVファイルのパスを定義
Dim temp As String:        temp = folderName(k)
Dim CheckINFO As String:   CheckINFO = "\\NLM-LANDISK\disk1\Data\" & temp & "\" & "LOTINFO.csv"
Dim FSO As Object:         Set FSO = CreateObject("Scripting.FileSystemObject")
' ファイル存在チェック
If CreateObject("Scripting.FileSystemObject").FileExists(CheckINFO) Then flag2 = 1

' TextStreamでファイルを開く
Dim FileStream As Object: Set FileStream = FSO.OpenTextFile(CheckINFO, 1) ' 1 = ForReading
Dim HeaderLine As String
Dim A_LOTINF() As String

' 最初の行（ヘッダー）を読み込む
If Not FileStream.AtEndOfStream Then
    HeaderLine = FileStream.ReadLine
    A_LOTINF = Split(HeaderLine, ",") ' カンマで分割して配列に格納
End If

  For a = 1 To 25 'MAX値747
    LOTINFO(a) = A_LOTINF(a)
  Next a
  
  FileStream.Close
  Set FileStream = Nothing
  Set FSO = Nothing
  
' A_LOTINF (1)_LotNo,(8)_材質,(9)_調質,(10)_板厚,(11)_板幅,(12)_板丈,(19)_用途ｺｰﾄﾞ,(20)_用途名
  UserForm1.Label22 = A_LOTINF(8) '材質
  UserForm1.Label19 = A_LOTINF(9) '調質
  UserForm1.Label9 = Format$(A_LOTINF(10), "0.000") '板厚
  UserForm1.Label10 = Format(A_LOTINF(11), "0.0") '板幅
  UserForm1.Label11 = Format$(A_LOTINF(12), "0.0") '板丈
  UserForm1.Label12 = A_LOTINF(19) '用途ｺｰﾄﾞ
  UserForm1.Label13 = A_LOTINF(20) '用途名
  UserForm1.Label37 = A_LOTINF(14)  'VC上
  UserForm1.Label38 = A_LOTINF(15)  'VC下
  UserForm1.Label18 = flag2

  'checkbuf = "\\NLM-LANDISK\disk1\Data\" & folderName(k) & "\" & "LOTINFO.csv"
  'With CreateObject("Scripting.FileSystemObject")
  '    If .FileExists(checkbuf) Then  '目的のﾌｧｲﾙﾁｪｯｸ
  '    flag2 = 1
  '    Workbooks.Open FileName:=checkbuf
  '    Call LOTINFO読込
  '    'UserForm4.Label34 = LOTINFO(1) 'ロット番号
  '    'UserForm4.Label34 = Mid(LOTINFO(1), 1, 8)
  '    UserForm1.Label22 = LOTINFO(9) '材質
  '    UserForm1.Label19 = LOTINFO(10) '調質
  '    UserForm1.Label9 = Format$(LOTINFO(11), "0.000") '板厚
  '    UserForm1.Label10 = Format(LOTINFO(12), "0.0") '板幅
  '    UserForm1.Label11 = Format$(LOTINFO(13), "0.0") '板丈
  '    UserForm1.Label12 = LOTINFO(20) '用途ｺｰﾄﾞ
  '    UserForm1.Label13 = LOTINFO(21) '用途名
  '    UserForm1.Label37 = LOTINFO(15)  'VC上
  '    UserForm1.Label38 = LOTINFO(16)  'VC下
  '    UserForm1.Label18 = flag2
  '
  '    Application.DisplayAlerts = False
  '    Workbooks("LOTINFO.csv").Close
  '    Application.DisplayAlerts = True
  '    End If
  'End With

If UserForm1.ComboBox3.ListCount > 0 Then
UserForm1.ComboBox3.ListIndex = 0
End If

Application.ScreenUpdating = True '画面更新停止解除
End Sub

Private Sub ComboBox3_Change()

Application.ScreenUpdating = False '処理高速化のための画面更新停止
    
Call DIRINFO2読込
If UserForm1.ComboBox2.text = "" Then Exit Sub
'JYOUBAN.csvがある場合******************************************************************
Dim checkbuf As String: checkbuf = "\\NLM-LANDISK\disk1\Data\" & folderName(k) & "\" & UserForm1.ComboBox3 & "\" & "JYOUBAN.csv"
With CreateObject("Scripting.FileSystemObject")

    If .FileExists(checkbuf) Then  '目的のﾌｧｲﾙﾁｪｯｸ
      flag3 = 1
    Else
      flag3 = 0
    End If
    
End With
'***********************************************************************************************

'ITAATSU.csvがある場合******************************************************************
checkbuf = "\\NLM-LANDISK\disk1\Data\" & folderName(k) & "\" & UserForm1.ComboBox3 & "\" & "ITAATSU.csv"
With CreateObject("Scripting.FileSystemObject")

    If .FileExists(checkbuf) Then  '目的のﾌｧｲﾙﾁｪｯｸ
      flag4 = 1
    Else
      flag4 = 0
    End If
    
End With
'***********************************************************************************************

'FREESORI.csvがある場合******************************************************************
checkbuf = "\\NLM-LANDISK\disk1\Data\" & folderName(k) & "\" & UserForm1.ComboBox3 & "\" & "FREESORI.csv"
With CreateObject("Scripting.FileSystemObject")

    If .FileExists(checkbuf) Then  '目的のﾌｧｲﾙﾁｪｯｸ
      Flag5 = 1
    Else
      Flag5 = 0
    End If
    
End With
'***********************************************************************************************

'ITAINFO.csvがある場合******************************************************************
checkbuf = "\\NLM-LANDISK\disk1\Data\" & folderName(k) & "\" & "ITAINFO.csv"
With CreateObject("Scripting.FileSystemObject")

    If .FileExists(checkbuf) Then  '目的のﾌｧｲﾙﾁｪｯｸ
    
    Flag1 = 1
    
    Workbooks.Open fileName:=checkbuf
    Call ITAINFO読込2
    
    Application.DisplayAlerts = False
    Workbooks("ITAINFO.csv").Close
    Application.DisplayAlerts = True
    
    Else
    End If
    
End With
'***************************************************************************************

UserForm1.Label23 = flag3
UserForm1.Label26 = flag4
UserForm1.Label33 = Flag5

Application.ScreenUpdating = True '画面更新停止解除

End Sub

Private Sub CommandButton11_Click()
Application.ScreenUpdating = False '処理高速化のための画面更新停止
Call クリア
Application.ScreenUpdating = True '画面更新停止解除
End Sub

Private Sub CommandButton10_Click()
'2D対象座標RD=5,18 7,17 9,16 11,15 13,14 15,13 17,12
'RD***************************************************************
Application.ScreenUpdating = False '処理高速化のための画面更新停止
Call クリア
k = 18
For a = 5 To 17 Step 2
Cells(a + A1 + 1, k + B1 + 1).Select
マーキング
k = k - 1
Next a
Application.ScreenUpdating = True '画面更新停止解除
End Sub
Private Sub CommandButton12_Click()
'歪データのみの強制読込
If UserForm1.Label23 = 1 Then
  Application.ScreenUpdating = False '処理高速化のための画面更新停止
  
  '実行ボタン　歪実績の収集
  Dim TempPath As String: TempPath = "\\NLM-LANDISK\disk1\Data\" & folderName(k) & "\" & UserForm1.ComboBox3 & "\" & "JYOUBAN.csv"
  With CreateObject("Scripting.FileSystemObject")
      If .FileExists(TempPath) Then  '目的のﾌｧｲﾙﾁｪｯｸ
        Call AddWS("DATA")
        Call DIRINFO2読込
        Workbooks.Open fileName:=TempPath
        Cells.Copy
        
        ThisWorkbook.Activate
        ThisWorkbook.Sheets("DATA").Paste
        
        Application.DisplayAlerts = False
        Workbooks("JYOUBAN.csv").Close
        Application.DisplayAlerts = True
      Else
        MsgBox "対象パスなし"
        Exit Sub
      End If
  End With
  
  Call 歪解析
  
  If WsCheck("ITAATSU") Then
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets("ITAATSU").Delete
    Application.DisplayAlerts = True
  End If
  If WsCheck("HIZUMI") Then ThisWorkbook.Sheets("HIZUMI").Select
  ThisWorkbook.Sheets("DATA").Visible = False
Else
  MsgBox "対象のデータがありません。"
  Exit Sub
End If
Application.ScreenUpdating = True '画面更新停止解除
End Sub

Private Sub CommandButton13_Click()

'板厚データのみの強制読込
Application.ScreenUpdating = False '処理高速化のための画面更新停止

If UserForm1.Label26 = 1 Then

SheetsName = "DATA"
シートの存在チェック
ThisWorkbook.Sheets("DATA").Visible = False

Call DIRINFO2読込


'実行ボタン　歪実績の収集

Workbooks.Open fileName:="\\NLM-LANDISK\disk1\Data\" & folderName(k) & "\" & UserForm1.ComboBox3 & "\" & "ITAATSU.csv"
Call ITAATSUCSV読込

Application.DisplayAlerts = False
Workbooks("ITAATSU.csv").Close
Application.DisplayAlerts = True

Call 板厚解析

    Dim ws As Worksheet, flag As Boolean
    
    For Each ws In Worksheets
        If ws.Name = "HIZUMI" Then flag = True
    Next ws
    
    If flag = True Then
        Application.DisplayAlerts = False
        Sheets("HIZUMI").Delete
        Application.DisplayAlerts = True
    End If

Sheets("ITAATSU").Select

'板厚合わせ用編集作業***********************************************
    Range("C13:J27").Select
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
    Selection.Borders(xlInsideVertical).LineStyle = xlNone
    Selection.Borders(xlInsideHorizontal).LineStyle = xlNone
    Range("C13:D14").Merge
    Range("C19:D20").Merge
    Range("C26:D27").Merge
    Range("F13:G14").Merge
    Range("F26:G27").Merge
    Range("I13:J14").Merge
    Range("I19:J20").Merge
    Range("I26:J27").Merge

    Cells.ColumnWidth = 5.63
    
    Cells(29, 3) = "測定値"
    Cells(29, 4) = "ﾏｲｸﾛﾒｰﾀ"
    Cells(29, 5) = "補正値"
    Range("C30").FormulaR1C1 = "=R[-23]C"
    Range("C31").FormulaR1C1 = "=R[-24]C[1]"
    Range("C32").FormulaR1C1 = "=R[-25]C[2]"
    Range("D30").FormulaR1C1 = "=R[-17]C[-1]"
    Range("D31").FormulaR1C1 = "=R[-18]C[2]"
    Range("D32").FormulaR1C1 = "=R[-19]C[5]"
    Range("C35").FormulaR1C1 = "=R[-27]C"
    Range("C36").FormulaR1C1 = "=R[-28]C[2]"
    Range("D35").FormulaR1C1 = "=R[-16]C[-1]"
    Range("D36").FormulaR1C1 = "=R[-17]C[5]"
    Range("C39").FormulaR1C1 = "=R[-30]C"
    Range("C40").FormulaR1C1 = "=R[-31]C[1]"
    Range("C41").FormulaR1C1 = "=R[-32]C[2]"
    Range("D39").FormulaR1C1 = "=R[-13]C[-1]"
    Range("D40").FormulaR1C1 = "=R[-14]C[2]"
    Range("D41").FormulaR1C1 = "=R[-15]C[5]"
    
    Range("E30").FormulaR1C1 = "=RC[-1]-RC[-2]"
    Range("E31").FormulaR1C1 = "=RC[-1]-RC[-2]"
    Range("E32").FormulaR1C1 = "=RC[-1]-RC[-2]"
    Range("E35").FormulaR1C1 = "=RC[-1]-RC[-2]"
    Range("E36").FormulaR1C1 = "=RC[-1]-RC[-2]"
    Range("E39").FormulaR1C1 = "=RC[-1]-RC[-2]"
    Range("E40").FormulaR1C1 = "=RC[-1]-RC[-2]"
    Range("E41").FormulaR1C1 = "=RC[-1]-RC[-2]"
    
    Range("E33").FormulaR1C1 = "=AVERAGE(R[-3]C:R[-1]C)"
    Range("E37").FormulaR1C1 = "=AVERAGE(R[-2]C:R[-1]C)"
    Range("E42").FormulaR1C1 = "=AVERAGE(R[-3]C:R[-1]C)"
'********************************************************************

Else

MsgBox "対象のデータがありません。"

End If

Application.ScreenUpdating = True '画面更新停止解除


End Sub

Private Sub CommandButton14_Click()

'板厚補正値確認*************************************************************
Application.ScreenUpdating = False '処理高速化のための画面更新停止

If UserForm1.Label26 = 1 Then

Call DIRINFO2読込

'実行ボタン　歪実績の収集

Workbooks.Open fileName:="\\NLM-LANDISK\disk1\Data\" & folderName(k) & "\" & UserForm1.ComboBox3 & "\" & "ITAATSU.csv"
Call ITAATSUCSV読込

Application.DisplayAlerts = False
Workbooks("ITAATSU.csv").Close
Application.DisplayAlerts = True

Sheets("板厚補正値").Activate
Range("A1").Activate


UserForm2.Show vbModeless
Else
MsgBox "板厚のデータがありません"
End If

End Sub

Private Sub CommandButton15_Click()
Application.ScreenUpdating = False
Flag6 = 1 '帳票出力ボタン実行フラグ
If UserForm1.Label17 = 1 Then
    Call DIRINFO2読込
  'LOTINFO.csvがある場合******************************************************************
    Dim checkbuf As String: checkbuf = "\\NLM-LANDISK\disk1\Data\" & folderName(k) & "\" & "LOTINFO.csv"
    If CreateObject("Scripting.FileSystemObject").FileExists(checkbuf) Then  '目的のﾌｧｲﾙﾁｪｯｸ
      Flag1 = 1
      Workbooks.Open fileName:=checkbuf
      Call LOTINFO読込
      Call LOTINFO読込3
      Application.DisplayAlerts = False
      Workbooks("LOTINFO.csv").Close
      Application.DisplayAlerts = True
    End If
  'ITAINFO.csvがある場合******************************************************************
    checkbuf = "\\NLM-LANDISK\disk1\Data\" & folderName(k) & "\" & "ITAINFO.csv"
    If CreateObject("Scripting.FileSystemObject").FileExists(checkbuf) Then  '目的のﾌｧｲﾙﾁｪｯｸ
      Workbooks.Open fileName:=checkbuf
      Call ITAINFO読込2
      Call ITAINFO読込3
      Application.DisplayAlerts = False
      Workbooks("ITAINFO.csv").Close
      Application.DisplayAlerts = True
    End If
    
    Call リストラベル記入
    Call データ書き込み
    Call 帳票印刷設定
    
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets("帳票")
    Dim EndRow As Long:  EndRow = ws.Cells(ws.rows.count, 1).End(xlUp).row
    
    ws.Cells.Cells.EntireColumn.AutoFit
    ws.Cells.Font.Size = 12
    ws.Cells.Font.Name = "HGPｺﾞｼｯｸM"
    
    '項目(作業時間)を非表示
    ws.Range("B:C,G:K,O:O").EntireColumn.Hidden = True

    '追加処理に関する記述
    If UserForm1.OptionButton7 = True Then '変換有の場合
      Call ロットナンバー変更
    End If
      Call 時間
    If UserForm1.OptionButton9 = True Then '並び替え有の場合
      Call 並び替え
    End If
      Call 抜取り検査(ws, EndRow)
      Call 公差外塗りつぶし
      Call 必要量確保(ws, EndRow)
      Call 歪値修正(ws, EndRow)
    If UserForm1.OptionButton11 = True Then '梱包枚数指定する場合
    '※梱包枚数指定は並び替えを必須とする（オプションボタン強制変更組み込み済み）
    UserForm3.Show vbModeless
    End If
End If
Application.ScreenUpdating = True
End Sub

Private Sub CommandButton16_Click()
'定盤校正データ出力************************************************
Application.ScreenUpdating = False '処理高速化のための画面更新停止

Dim HizumiFilename As String
HizumiFilename = Me.CB4

Workbooks.Open fileName:="\\NLM-LANDISK\disk1\Data\Hizumi" & "\" & HizumiFilename
Call HizumiHosei読込
Application.DisplayAlerts = False
Workbooks(HizumiFilename).Close
Application.DisplayAlerts = True

SheetsName = "定盤ゼロ点"
Call シートの存在チェック

Dim SumH As Double
Dim AveH As Double
Dim n As Long
SumH = 0 '初期化
n = 0

For a = 1 To 80
  For b = 1 To 42
    Cells(a, b) = Val(HizumiHosei(a, b))
    SumH = SumH + HizumiHosei(a, b)
    n = n + 1
  Next b
Next a

    Cells.Select
    Selection.ColumnWidth = 0.77
    Selection.RowHeight = 7.5
    Range("B2").Select
    Range(Selection, Selection.End(xlDown)).Select
    Range(Selection, Selection.End(xlToRight)).Select
    Selection.FormatConditions.AddColorScale ColorScaleType:=3
    Selection.FormatConditions(Selection.FormatConditions.count).SetFirstPriority
    Selection.FormatConditions(1).ColorScaleCriteria(1).Type = _
        xlConditionValueLowestValue
    With Selection.FormatConditions(1).ColorScaleCriteria(1).FormatColor
        .Color = 13011546
        .TintAndShade = 0
    End With
    Selection.FormatConditions(1).ColorScaleCriteria(2).Type = _
        xlConditionValuePercentile
    Selection.FormatConditions(1).ColorScaleCriteria(2).Value = 50
    With Selection.FormatConditions(1).ColorScaleCriteria(2).FormatColor
        .Color = 16776444
        .TintAndShade = 0
    End With
    Selection.FormatConditions(1).ColorScaleCriteria(3).Type = _
        xlConditionValueHighestValue
    With Selection.FormatConditions(1).ColorScaleCriteria(3).FormatColor
        .Color = 7039480
        .TintAndShade = 0
    End With
    Columns("AS:AS").ColumnWidth = 6
    Columns("AT:AT").ColumnWidth = 4
    Columns("AU:AU").ColumnWidth = 4

   RYOIKI = "R2C2:R80C42"
   Cells(3, 45) = "Ave."
   Cells(4, 45) = "MAX"
   Cells(5, 45) = "MIN"
   Cells(6, 45) = "MAX-MIN"
   Cells(7, 45) = "MEDIAN"
   Cells(8, 45) = "MODE"
   
   Cells(3, 46).FormulaR1C1 = "=AVERAGE(" & RYOIKI & ")"
   Cells(4, 46).FormulaR1C1 = "=MAX(" & RYOIKI & ")"
   Cells(5, 46).FormulaR1C1 = "=MIN(" & RYOIKI & ")"
   Cells(6, 46).FormulaR1C1 = "=MAX(" & RYOIKI & ")" & "-MIN(" & RYOIKI & ")"
   Cells(7, 46).FormulaR1C1 = "=MEDIAN(" & RYOIKI & ")"
   Cells(8, 46).FormulaR1C1 = "=MODE(" & RYOIKI & ")"
   Cells(3, 46).NumberFormatLocal = "0"
   Cells(4, 46).NumberFormatLocal = "0"
   Cells(5, 46).NumberFormatLocal = "0"
   Cells(6, 46).NumberFormatLocal = "0"
   Cells(7, 46).NumberFormatLocal = "0"
   Cells(8, 46).NumberFormatLocal = "0"

AveH = SumH / n

'異常値検出ロジック********************************************************
n = 0 '異常数カウンタ


For a = 1 To 80
  For b = 1 To 42
  
    If a >= 2 And b >= 2 And HizumiHosei(a, b) <= UserForm1.TB1 Then
    n = n + 1
    Com(n, 1) = HizumiHosei(a, 1)
    Com(n, 2) = HizumiHosei(1, b)
    Com(n, 3) = HizumiHosei(a, b)
    Cells(a, b).Select
    Call マーキング
    End If
    
  Next b
Next a

Cells(10, 45) = "行"
Cells(10, 46) = "列"
Cells(10, 47) = "数値"

For k = 1 To n

Cells(10 + k, 45) = Com(k, 1)
Cells(10 + k, 46) = Com(k, 2)
Cells(10 + k, 47) = Com(k, 3)

Next k

Application.ScreenUpdating = True '画面更新停止解除

End Sub

Private Sub CommandButton17_Click()
Application.ScreenUpdating = False
Call 日報書き込み
Application.ScreenUpdating = True
End Sub

Private Sub CommandButton18_Click()
Application.ScreenUpdating = False

Dim xWsheet As Worksheet
  On Error Resume Next
  Set xWsheet = Worksheets("帳票")
  On Error GoTo 0
  If xWsheet Is Nothing Then
     MsgBox "帳票を出力しなさい "
 Else
    If MsgBox("出力内容は一致してる？", vbYesNo) = vbYes Then
     SheetsName = "引継ぎ用"
     Call シートの存在チェック
    
  '*****************
    
    Columns("A:A").ColumnWidth = 32
    Cells.EntireColumn.AutoFit
    
    Cells.Font.Size = 21
    Cells(1, 1) = "ﾛｯﾄ№"
    Cells(1, 2) = "材質"
    Cells(1, 3) = "調質"
    Cells(4, 1) = "用途名"
    Cells(4, 2) = "板厚"
    Cells(4, 3) = "板幅"
    Cells(4, 4) = "板丈"
    Cells(10, 1) = "開始"
    Cells(12, 1) = "終了"
    Cells(7, 1) = "作業枚数"
    Cells(7, 3) = "枚"
    Cells(19, 1) = "【連絡事項】"
    Cells(7, 4) = "昼"
    Cells(8, 4) = "2直"
    Cells(9, 4) = "3直"
    Cells(7, 6) = "枚"
    Cells(8, 6) = "枚"
    Cells(9, 6) = "枚"
    Cells(10, 4) = "1直"
    Cells(10, 6) = "枚"
    Cells(12, 4) = "昼"
    Cells(13, 4) = "2直"
    Cells(14, 4) = "3直"
    Cells(12, 6) = "枚"
    Cells(13, 6) = "枚"
    Cells(14, 6) = "枚"
    Cells(15, 4) = "1直"
    Cells(15, 6) = "枚"
    Cells(11, 4) = "--日付変更--"
    
  If UserForm1.OptionButton23 = True Then
   Cells(20, 5) = "吉井"
  ElseIf UserForm1.OptionButton24 = True Then
   Cells(20, 5) = "加賀谷"
  ElseIf UserForm1.OptionButton25 = True Then
   Cells(20, 5) = "鬼龍院"
  ElseIf UserForm1.OptionButton6 = True Then
   Cells(20, 5) = "森川"
  ElseIf UserForm1.OptionButton26 = True Then
   Cells(20, 5) = "ﾁﾝﾊﾟﾝ山地"
  Else
  End If
  
  Call 時間計算 '直毎の枚数をカウント
  
    Cells(2, 1) = Sheets("帳票").Cells(1, 44)  'ロットNO
    Cells(2, 2) = Sheets("帳票").Cells(2, 5) '材質
    Cells(2, 3) = Sheets("帳票").Cells(2, 6)  '調質
    Cells(5, 2) = Sheets("帳票").Cells(2, 9) '板厚
    Cells(5, 3) = Sheets("帳票").Cells(2, 10) '板幅
    Cells(5, 4) = Sheets("帳票").Cells(2, 11) '板丈
    Cells(5, 1) = Sheets("帳票").Cells(2, 8)  '用途名
    Cells(7, 5) = Sheets("帳票").Cells(1, 53) '昼　作業枚数
    Cells(8, 5) = Sheets("帳票").Cells(1, 54) '2
    Cells(9, 5) = Sheets("帳票").Cells(1, 55) '3
    Cells(10, 5) = Sheets("帳票").Cells(1, 56) '1
    Cells(12, 5) = Sheets("帳票").Cells(2, 53) '昼
    Cells(13, 5) = Sheets("帳票").Cells(2, 54) '2
    Cells(14, 5) = Sheets("帳票").Cells(2, 55) '3
    Cells(15, 5) = Sheets("帳票").Cells(2, 56) '1
    
    Range("B5:D5").Select
    Selection.NumberFormatLocal = "0.0_ "
    Range("D7:F15").Select
    With Selection.Font
        .Size = 24
    End With

    Dim EndRow As Long: EndRow = Sheets("帳票").Cells(rows.count, 1).End(xlUp).row '*****************************
    
    If UserForm1.OptionButton21 = True Then
    Cells(20, 1) = Sheets("帳票").Cells(2, 8) & "選別" '用途
    ElseIf UserForm1.OptionButton22 = True Then
    Cells(20, 1) = Sheets("帳票").Cells(2, 8) '用途
    Cells(21, 1) = "VC" & " " & " " & Sheets("帳票").Cells(EndRow + 17, 4) 'VC
    Cells(21, 1).Interior.Color = RGB(200, 100, 125)
    Cells(21, 2).Interior.Color = RGB(200, 100, 125)
    'Cells(22, 2) = "下" & " " & " " & UserForm1.Label38
    ElseIf UserForm1.OptionButton27 = True Then
    Cells(20, 1) = Sheets("帳票").Cells(2, 8) & "梱包" '用途
    End If
    
    If Sheets("帳票").Cells(EndRow + 19, 5) > 0.9999 Then
    Cells(23, 1) = "抜き取り検査"
    Cells(23, 3) = "枚"
    Cells(23, 2) = Sheets("帳票").Cells(EndRow + 19, 5)
    Else
    End If
    
    Cells(7, 2) = Application.WorksheetFunction.Max(Sheets("帳票").Range("A:A")) '総枚数 MAX値
    Dim LastRow As Long: LastRow = Sheets("帳票").Cells(rows.count, "BI").End(xlUp).row '**********************************************
   '*************************************開始、終了
For i = 2 To EndRow
 If Sheets("帳票").Cells(i, 58) = "" Or Sheets("帳票").Cells(i, 58) = " " Or Sheets("帳票").Cells(i, 59) = "" Or Sheets("帳票").Cells(i, 59) = " " Or Sheets("帳票").Cells(i, 60) = "" Or Sheets("帳票").Cells(i, 60) = " " Or Sheets("帳票").Cells(i, 61) = "" Or Sheets("帳票").Cells(i, 61) = " " Then
 Else
    Set myRange1 = Worksheets("帳票").Range("BF:BF") '開始年月日　58
    Set myRange2 = Worksheets("帳票").Range("BG:BG") '終了年月日　59
    Set myRange3 = Worksheets("帳票").Range("BH:BH") '開始時間　60
    Set myRange4 = Worksheets("帳票").Range("BI:BI") '終了時間　61
    Cells(11, 2) = Format$(Worksheets("帳票").Cells(2, 60), "h:mm")  '開始 Cells(2, 60)で固定　分
    Cells(13, 2) = Format$(Worksheets("帳票").Cells(LastRow, 61), "h:mm") '終了　最終行で固定　分
    Cells(11, 2) = Application.WorksheetFunction.Floor(Cells(11, 2), 1 / 144) '開始10分単位切り捨て
    Cells(13, 2) = Application.WorksheetFunction.Floor(Cells(13, 2), 1 / 144) '終了10分単位切り捨て
    Cells(11, 1) = Format$(Worksheets("帳票").Application.WorksheetFunction.Min(myRange1), "YYYY/mm/dd ") & Format$(Cells(11, 2), " hh:mm")  '開始　年月日時間
    Cells(13, 1) = Format$(Worksheets("帳票").Application.WorksheetFunction.Max(myRange2), "YYYY/mm/dd ") & Format$(Cells(13, 2), "hh:mm") '終了　年月日時間
    'Cells(14, 1) = Format((Cells(13, 1) - Cells(11, 1)) * 24 * 60, "0")’月日がない為MAXMINが判断できない
    Cells(14, 1) = Worksheets("帳票").Cells(EndRow + 9, 5) '帳票で計算したものを移す
    Cells(14, 2) = "分"
  '*****************************************************************************************************
    If Cells(11, 2) >= Sheets("帳票").Cells(2, 49) And Cells(11, 2) <= Sheets("帳票").Cells(2, 45) Then '==========夜勤の日付またぎ前日扱い　0時以降8時未満
    Cells(15, 1) = "開始0～8時　日付-1日カウント"
    Cells(15, 1).Font.Size = 10
    Cells(15, 1).Font.Color = RGB(200, 0, 0)
    Else
    End If
    Cells(11, 2) = ""
    If Cells(13, 2) >= Sheets("帳票").Cells(2, 49) And Cells(13, 2) <= Sheets("帳票").Cells(2, 45) Then '==========夜勤の日付またぎ前日扱い　0時以降8時未満
    Cells(16, 1) = "終了0～8時　日付-1日カウント"
    Cells(16, 1).Font.Size = 10
    Cells(16, 1).Font.Color = RGB(200, 0, 0)
    Else
    End If
    Cells(13, 2) = ""
 End If
Next i
  '*********************************************************************************************************
    Cells.Select
    With Selection.Font
        .Name = "メイリオ"
        .Strikethrough = False
        .Superscript = False
        .Subscript = False
        .OutlineFont = False
        .Shadow = False
        .Underline = xlUnderlineStyleNone
        .ThemeColor = xlThemeColorLight1
        .TintAndShade = 0
        .ThemeFont = xlThemeFontNone
    End With
    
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
    Columns("A:A").Select
    With Selection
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
    Range("B14,C7").Select
    Range("C7").Activate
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
    Cells.Select
    Cells.EntireColumn.AutoFit
    Columns("B:D").ColumnWidth = 20
    
    Application.PrintCommunication = True
    ActiveSheet.PageSetup.PrintArea = "$A$1:$I$36"
    Application.PrintCommunication = False
    
    With ActiveSheet.PageSetup

        .LeftMargin = Application.InchesToPoints(0.5)
        .RightMargin = Application.InchesToPoints(0.5)
        .TopMargin = Application.InchesToPoints(0.5)
        .BottomMargin = Application.InchesToPoints(0.5)
        .HeaderMargin = Application.InchesToPoints(0.3)
        .FooterMargin = Application.InchesToPoints(0.3)
        .PrintComments = xlPrintNoComments
        .PrintQuality = 600
        .PaperSize = xlPaperA4
        .FirstPageNumber = xlAutomatic
        .Order = xlDownThenOver
        .FitToPagesWide = 1
        .FitToPagesTall = 1
   End With
    Application.PrintCommunication = True
    With ActiveSheet.PageSetup

        .LeftHeader = "引継ぎ用"
        .CenterHeader = ""
        .RightHeader = "&D  印刷　"
        .LeftFooter = ""
        .CenterFooter = ""
        .RightFooter = ""
        
    End With
     
     ActiveWindow.Zoom = 60
    Else
     MsgBox "一致させろ "
    End If
  End If

Application.ScreenUpdating = True
End Sub

Private Sub CommandButton19_Click()
Dim xWsheet As Worksheet: Set xWsheet = ThisWorkbook.Sheets("帳票")

If xWsheet Is Nothing Then
    MsgBox "帳票を出力して下さい "
Else
  xWsheet.Activate
  Dim LastRow As Long:   LastRow = xWsheet.Range("A1").End(xlDown).row
  Dim LastRow_1 As Long: LastRow_1 = LastRow + 1
  
  '最終行の下にある検査結果を2行消す
  Range("A" & LastRow_1, "AB" & LastRow_1 + 1).ClearContents
  
  Call 再カウント '再カウント後　検査結果を表示しフォーム起動
  UserForm3.H0 = xWsheet.Cells(LastRow + 3, 5) '高精度枚数
  UserForm3.M0 = xWsheet.Cells(LastRow + 4, 5) '中精度枚数
  UserForm3.N0 = xWsheet.Cells(LastRow + 5, 5) '廃棄枚数
  
  Call フォーム3起動
End If
End Sub

Private Sub CommandButton20_Click()

 Dim xWsheet As Worksheet
 On Error Resume Next
 Set xWsheet = Worksheets("帳票")
 On Error GoTo 0
 If xWsheet Is Nothing Then
     MsgBox "帳票を出力して下さい "
     'UserForm1.Hide
   
 Else
Sheets("帳票").Activate
Call ロットナンバー変更
 End If
End Sub

Private Sub CommandButton21_Click()

Dim xWsheet As Worksheet
 On Error Resume Next
 Set xWsheet = Worksheets("帳票")
 On Error GoTo 0
 If xWsheet Is Nothing Then
     MsgBox "帳票を出力して下さい "
     'UserForm1.Hide
   
 Else

Sheets("帳票").Activate

 For i = 2 To Cells(rows.count, 28).End(xlUp).row
 If Cells(i, 28) = "高精度" Then
   Cells(i, 28) = "高精度"
 ElseIf Cells(i, 28) = "中精度" Then
   Cells(i, 28) = "中精度"
 ElseIf Cells(i, 28) = "製品" Then
  Cells(i, 28) = "製品"
 ElseIf Cells(i, 28) = "廃棄" Then
   Cells(i, 28) = "廃棄"
 ElseIf Cells(i, 28) = "製品" Then
   Cells(i, 28) = "製品"
 ElseIf Cells(i, 28) = "判定待ち" Then
   Cells(i, 28) = "判定待ち"
 ElseIf Cells(i, 28) = "不良" Then
   Cells(i, 28) = "不良"
 ElseIf Cells(i, 28) = "ｽﾄｱ(製品)" Then
   Cells(i, 28) = "ｽﾄｱ(製品)"
 ElseIf Cells(i, 28) = "NG(ｽﾄｱ)" Then
   Cells(i, 28) = "NG(ｽﾄｱ)"
 ElseIf Cells(i, 28) = "廃棄(ｽﾄｱ)" Then
   Cells(i, 28) = "廃棄(ｽﾄｱ)"
 End If
 Next
Call 並び替え
End If
End Sub

Private Sub CommandButton23_Click()
  SheetsName = "梱包実績日報"
Application.ScreenUpdating = False
 If UserForm1.TextBox1 = 1 Then
  Call シートの存在チェック
 End If
  Sheets("梱包実績日報").Activate
 Call 梱包実績
 Call 名前
 Call 実績入力
Application.ScreenUpdating = True
End Sub

Private Sub CommandButton24_Click()
Call 引当表作成
End Sub

Private Sub CommandButton25_Click()
Call オーダー更新
End Sub


Private Sub CommandButton27_Click()
Application.ScreenUpdating = False
Call シートコピー
  ActiveSheet.Shapes.AddShape(msoShapeOval, 110, 270, 228.75, 223.75).Select 'KEN

  Selection.ShapeRange.IncrementLeft -6.25
  Selection.ShapeRange.IncrementTop 38.75
  Selection.ShapeRange.TextFrame2.VerticalAnchor = msoAnchorMiddle
  Selection.ShapeRange(1).TextFrame2.TextRange.Characters.text = "済"
  Selection.ShapeRange.Fill.Visible = msoFalse
  With Selection.ShapeRange(1).TextFrame2.TextRange.Characters(1, 1). _
      ParagraphFormat
      .FirstLineIndent = 0
      .Alignment = msoAlignCenter
  End With
  
  With Selection.ShapeRange(1).TextFrame2.TextRange.Characters(1, 1).Font
      .NameComplexScript = "+mn-cs"
      .NameFarEast = "+mn-ea"
      .Fill.Visible = msoTrue
      .Fill.ForeColor.ObjectThemeColor = msoThemeColorLight1
      .Fill.ForeColor.TintAndShade = 0
      .Fill.ForeColor.Brightness = 0
      .Fill.Transparency = 0
      .Fill.Solid
      .Size = 150
      .Name = "+mn-lt"
  End With
  
  With Selection.ShapeRange.Line
      .Visible = msoTrue
      .Weight = 2.5
  End With
  
  With Selection.ShapeRange(1).TextFrame2.TextRange.Characters(1, 1).Font.Fill
      .Visible = msoTrue
      .ForeColor.RGB = RGB(0, 0, 0)
      .Transparency = 0
      .Solid
  End With
Sheets("表題").Cells(2, 1) = "TP提出"

    ActiveSheet.Shapes.AddTextbox(msoTextOrientationHorizontal, 400, 150, 520, 300).Select
    Selection.ShapeRange.Rotation = 90
    Selection.ShapeRange(1).TextFrame2.TextRange.Characters.text = "キャスク先行TPです。" & Chr(10) & "試験結果の連絡をお願いします。"
    Selection.ShapeRange(1).TextFrame2.TextRange.Characters(1, 4).ParagraphFormat.FirstLineIndent = 0
    Selection.ShapeRange.Fill.Visible = msoFalse
    Selection.ShapeRange.Line.Visible = msoFalse
    With Selection.ShapeRange(1).TextFrame2.TextRange.Characters(1, 26).Font
      .NameComplexScript = "+mn-cs"
      .NameFarEast = "+mn-ea"
      .Fill.Visible = msoTrue
      .Fill.ForeColor.ObjectThemeColor = msoThemeColorDark1
      .Fill.ForeColor.TintAndShade = 0
      .Fill.ForeColor.Brightness = 0
      .Fill.Transparency = 0
      .Fill.Solid
      .Size = 48
      .Name = "+mn-lt"
    End With


    ActiveWindow.View = xlPageBreakPreview
    Application.PrintCommunication = False
    With ActiveSheet.PageSetup
        .PrintTitleRows = ""
        .PrintTitleColumns = ""
    End With
    Application.PrintCommunication = True
    ActiveSheet.PageSetup.PrintArea = ""
    Application.PrintCommunication = False
    With ActiveSheet.PageSetup
        .LeftMargin = Application.InchesToPoints(0)
        .RightMargin = Application.InchesToPoints(0)
        .TopMargin = Application.InchesToPoints(0)
        .BottomMargin = Application.InchesToPoints(0)
        .HeaderMargin = Application.InchesToPoints(0)
        .FooterMargin = Application.InchesToPoints(0)
        .CenterHorizontally = True
        .CenterVertically = True
        .orientation = xlLandscape
        .Draft = False
        .PaperSize = xlPaperA4
        .FirstPageNumber = xlAutomatic
        .Order = xlDownThenOver
        .BlackAndWhite = False
        .Zoom = 100
        .PrintErrors = xlPrintErrorsDisplayed
        .OddAndEvenPagesHeaderFooter = False
        .DifferentFirstPageHeaderFooter = False
        .ScaleWithDocHeaderFooter = True
        .AlignMarginsHeaderFooter = True
    End With
Application.ScreenUpdating = True
End Sub




Private Sub CommandButton28_Click()
Test.Show vbModeless
'Dim MyWaitTime As Date
'
'
'MyWaitTime = TimeSerial(Hour(Now()), Minute(Now()), Second(Now()) + 2)
'Application.Wait MyWaitTime
'
'
'
'
'
'If UserForm1.Tag = "実行中" Then
'Exit Sub
'End If
'MsgBox UserForm1.Tag
'
'UserForm1.Tag = "実行中"
'Dim i As Long, a As Long
'For i = 1 To 50
'  For a = 1 To 10
'    Cells(i, a) = i
'    Cells(i, a).Interior.Color = RGB(10, 155, 200)
'  Next a
'Next i
'DoEvents
'For i = 1 To 50
'  For a = 1 To 10
'    Cells(i, a).Interior.Color = RGB(255, 255, 255)
'  Next a
'Next i
'MsgBox UserForm1.Tag
'UserForm1.Tag = ""
End Sub

Function Loadtext(fileName, Optional Encoding = "Unicode") As String
On Error Resume Next
With CreateObject("ADODB.Stream")
.Open
.Charset = Encoding
.LoadFromFile fileName
Loadtext = .ReadText
.Close
End With
If Err.Number <> 0 Then
Loadtext = ""
End If
End Function

Private Sub MultiPage1_Change()
Dim xWsheet As Worksheet
On Error Resume Next
Set xWsheet = Worksheets("帳票")
On Error GoTo 0
If xWsheet Is Nothing Then
     MsgBox "帳票がありません"
Exit Sub
Else
UserForm1.Label43 = Sheets("帳票").Cells(1, 44)
End If
End Sub

Private Sub OptionButton11_Click()
OptionButton9 = True
End Sub

Private Sub SpinButton1_SpinUp()

If UserForm1.TextBox1 <> 11 Then
UserForm1.TextBox1 = UserForm1.TextBox1 + 1
Else: End If

End Sub

Private Sub SpinButton1_SpinDown()

If UserForm1.TextBox1 <> 1 Then
UserForm1.TextBox1 = UserForm1.TextBox1 - 1
Else: End If

End Sub

Private Sub TB1_KeyPress(ByVal keyascii As MSForms.ReturnInteger)
'If Chr(KeyAscii) < "0" Or Chr(KeyAscii) > "15" Then
' KeyAscii = 0
'End If
End Sub
Private Sub TB1_Change()

If TB1 = "-" Then Exit Sub
If Not IsNumeric(TB1.text) Then TB1.text = ""
If Val(Format(TB1.text, "#")) - Val(TB1.text) <> 0 Then TB1.text = Format(TB1.text, "#.##")

End Sub
Private Sub TestCheck_Click()
Call ロットのindex作成
End Sub

Private Sub TextBox1_Change()
If Not IsNumeric(TextBox1.text) Then TextBox1.text = ""
End Sub
Private Sub UserForm_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
Call ロットのindex作成 '初期設定
End Sub

Private Sub UserForm_Initialize()
Application.ScreenUpdating = False '処理高速化のための画面更新停止
Application.Cursor = xlDefault
Call ロットのindex作成 '初期設定
If UserForm1.ComboBox2.ListCount > 0 Then
UserForm1.ComboBox2.ListIndex = 0
End If

With SpinButton1
     .Min = 1
     .Max = 11
End With

With TextBox1
    With .Font
         .Size = 15
    End With
    .TextAlign = fmTextAlignCenter
    '.Caption = 1
 End With


Dim HizumiFolder(1 To 12) As String
Dim a As Long
HizumiFolder(1) = "DebugHizumiHosei1B.csv"
HizumiFolder(2) = "DebugHizumiHosei1A.csv"
HizumiFolder(3) = "DebugHizumiHosei1S.csv"
HizumiFolder(4) = "DebugHizumiHosei2B1.csv"
HizumiFolder(5) = "DebugHizumiHosei2A1.csv"
HizumiFolder(6) = "DebugHizumiHosei2S1.csv"
HizumiFolder(7) = "DebugHizumiHosei2B4.csv"
HizumiFolder(8) = "DebugHizumiHosei2A4.csv"
HizumiFolder(9) = "DebugHizumiHosei2S4.csv"
HizumiFolder(10) = "DebugHizumiHosei2B5.csv"
HizumiFolder(11) = "DebugHizumiHosei2A5.csv"
HizumiFolder(12) = "DebugHizumiHosei2S5.csv"

For a = 1 To 12
  Me.CB4.AddItem HizumiFolder(a)
Next a


'Dim X As String
'Dim Y As Long, z As Long
'Y = Format$(Now, "e")
'z = Val(Y - 30)
'
'  X = Format$(Now, "yyyy年(" & "R" & Y & "年) mm月dd日 h時mm分ss秒")
'  Me.Label45 = "本日" & " " & X & "です"
'
Application.ScreenUpdating = True '画面更新停止解除
End Sub
Private Sub CommandButton2_Click()

'LU***************************************************************
Application.ScreenUpdating = False '処理高速化のための画面更新停止
Call クリア

k = 8
For a = 23 To 35 Step 2
Cells(a + A1 + 1, k + B1 + 1).Select
Call マーキング
k = k - 1
Next a

Application.ScreenUpdating = True '画面更新停止解除

End Sub
Private Sub CommandButton3_Click()

'LT***************************************************************
Application.ScreenUpdating = False '処理高速化のための画面更新停止
Call クリア

For a = 3 To 17
Cells(39 + A1 + 1, a + B1 + 1).Select
Call マーキング
Next a

Application.ScreenUpdating = True '画面更新停止解除

End Sub
Private Sub CommandButton4_Click()

'LD***************************************************************
Application.ScreenUpdating = False '処理高速化のための画面更新停止
Call クリア

k = 12
For a = 23 To 35 Step 2
Cells(a + A1 + 1, k + B1 + 1).Select
Call マーキング
k = k + 1
Next a

Application.ScreenUpdating = True '画面更新停止解除

End Sub
Private Sub CommandButton5_Click()
'2D対象座標UP=13,19 14,19 15,19 16,19 17,19 18,19 19,19 20,19 21,19 22,19 23,19 24,19 25,19 26,19 27,19
'UP***************************************************************
Application.ScreenUpdating = False '処理高速化のための画面更新停止
Call クリア

k = 19
For a = 13 To 27
Cells(a + A1 + 1, k + B1 + 1).Select
Call マーキング
Next a

Application.ScreenUpdating = True '画面更新停止解除

End Sub
Private Sub CommandButton6_Click()
'2D対象座標CT=20,3 20,4 20,5 20,6 20,7 20,8 20,9 20,10 20,11 20,12 20,13 20,14 20,15 20,16 20,17
'CT***************************************************************
Application.ScreenUpdating = False '処理高速化のための画面更新停止
Call クリア
a = 20
For k = 3 To 17
Cells(a + A1 + 1, k + B1 + 1).Select
Call マーキング
Next k
Application.ScreenUpdating = True '画面更新停止解除
End Sub
Private Sub CommandButton7_Click()
'2D対象座標DW=13,1 14,1 15,1 16,1 17,1 18,1 19,1 20,1 21,1 22,1 23,1 24,1 25,1 26,1 27,1
'DW***************************************************************
Application.ScreenUpdating = False '処理高速化のための画面更新停止
Call クリア
k = 1
For a = 13 To 27
Cells(a + A1 + 1, k + B1 + 1).Select
Call マーキング
Next a
Application.ScreenUpdating = True '画面更新停止解除
End Sub
Private Sub CommandButton8_Click()
'2D対象座標RU=5,2 7,3 9,4 11,5 13,6 15,7 17,8
'RU***************************************************************
Application.ScreenUpdating = False '処理高速化のための画面更新停止
Call クリア
k = 2
For a = 5 To 17 Step 2
Cells(a + A1 + 1, k + B1 + 1).Select
Call マーキング
k = k + 1
Next a
Application.ScreenUpdating = True '画面更新停止解除
End Sub
Private Sub CommandButton9_Click()
'2D対象座標RT=1,3 1,4 1,5 1,6 1,7 1,8 1,9 1,10 1,11 1,12 1,13 1,14 1,15 1,16 1,17
'RT***************************************************************
Application.ScreenUpdating = False '処理高速化のための画面更新停止
Call クリア
a = 1
For k = 3 To 17
Cells(a + A1 + 1, k + B1 + 1).Select
Call マーキング
Next k
Application.ScreenUpdating = True '画面更新停止解除
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
'フォーム1を閉じたらフォーム3,4も閉じる
'If UserForm3.Visible = False And UserForm4.Visible = False Then
'ElseIf UserForm3.Visible = False Then
'ElseIf UserForm4.Visible = False Then
'Else
'End If

'If UserForm3.Visible = True And UserForm4.Visible = True Then
'UserForm4.Hide
'UserForm3.Hide
'ElseIf UserForm3.Visible = True Then
'UserForm3.Hide
'ElseIf UserForm4.Visible = True Then
'UserForm4.Hide
'Else
'End If
End Sub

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
Function IsBookOpened(filePath) As Boolean
On Error Resume Next
Open filePath For Append As #1 '保存済みのブックか判定
Close #1

  If Err.Number > 0 Then '既に開かれている場合
    IsBookOpened = True
  Else ' 開かれていない場合
    IsBookOpened = False
  End If
End Function
