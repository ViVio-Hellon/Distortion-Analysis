Attribute VB_Name = "UserForm3"
Attribute VB_Base = "0{9273DE7A-6F8A-4B1A-8E32-6570B8A0AFA8}{4C2113CA-2D38-485B-A3EB-4047A00403D5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False


Private Sub CommandButton1_Click()
ThisWorkbook.Sheets("帳票").Activate
Application.ScreenUpdating = False '処理高速化のための画面更新停止


x = 2  '初期化

'高精度全数を分けたときのみ太枠線を記入する
If UserForm3.H0.Caption = "0" Then

    '5梱包目から順に枚数をチェックする
    For i = 5 To 1 Step -1
    a = UserForm3.Controls("H" & i).Caption
        If Not a = 0 Then
          ThisWorkbook.Sheets("帳票").Range(Cells(x, 1), Cells((x - 1) + a, 28)).Select
          Call 太枠線記入
          Call 強調表示
          
          ThisWorkbook.Sheets("帳票").Cells((x - 1) + a, 29).Borders(xlEdgeBottom).LineStyle = xlContinuous
          ThisWorkbook.Sheets("帳票").Cells((x - 1) + a, 29).Borders(xlEdgeBottom).Weight = xlMedium
  
          ThisWorkbook.Sheets("帳票").Cells((x - 1) + a, 29) = "[" & "No." & i & "]" '梱包NO
          ThisWorkbook.Sheets("帳票").Cells((x - 1) + a, 29).Font.FontStyle = "太字"
          ThisWorkbook.Sheets("帳票").Cells((x - 1) + a, 29).Font.Size = 9
 
          x = x + a
        End If
    Next i

Else

MsgBox "高精度が余っています。"

End If

'中精度全数を分けたときのみ太枠線を記入する
If UserForm3.M0.Caption = "0" Then

    '5梱包目から順に枚数をチェックする
    For i = 5 To 1 Step -1
    a = UserForm3.Controls("M" & i).Caption
        If Not a = 0 Then
          ThisWorkbook.Sheets("帳票").Range(Cells(x, 1), Cells((x - 1) + a, 28)).Select
          Call 太枠線記入
          Call 強調表示
          
          ThisWorkbook.Sheets("帳票").Cells((x - 1) + a, 29).Borders(xlEdgeBottom).LineStyle = xlContinuous
          ThisWorkbook.Sheets("帳票").Cells((x - 1) + a, 29).Borders(xlEdgeBottom).Weight = xlThin
   
          ThisWorkbook.Sheets("帳票").Cells((x - 1) + a, 29) = "[" & "No." & i & "]" '梱包NO
          ThisWorkbook.Sheets("帳票").Cells((x - 1) + a, 29).Font.Color = RGB(150, 100, 0)
          ThisWorkbook.Sheets("帳票").Cells((x - 1) + a, 29).Font.Size = 10
      
           x = x + a
        End If
        
        Columns("AC:AC").EntireColumn.AutoFit
        Columns("AC:AC").HorizontalAlignment = xlCenter
    Next i

Else

MsgBox "中精度が余っています。"

End If
 
'Call 公差外塗りつぶし

Application.ScreenUpdating = True '処理高速化のための画面更新再開

End Sub

Private Sub CommandButton10_Click()
Dim stDate As String, filePath As String, FileTime As String, FM As String
Dim last As Long

filePath = "C:\Users\NLM\Desktop"  '"\\Nlmfanago02d\仕掛ﾃﾞｰﾀ" '参照先ﾃﾞｰﾀ保管場所
stDate = Format$(Date, "yyyymmdd;@")
FM = "sikahik"
Dim buf As String: buf = filePath & "\" & FM & stDate & ".txt"
'Stop
If ReadCheck(filePath & "\" & FM & stDate & ".txt", 1) = False Then Exit Sub
Call 引当表作成

Application.ScreenUpdating = False
  last = Sheets("引当一覧").Cells(1, Columns.count).End(xlToLeft).Column
  FileTime = FileDateTime(filePath & "\" & FM & stDate & ".txt") 'ファイル更新日の取得
  ThisWorkbook.Sheets("引当一覧").Cells(1, last + 1) = FileTime

  ThisWorkbook.Sheets("帳票").Activate
Application.ScreenUpdating = True
End Sub

Private Sub CommandButton11_Click()
Application.ScreenUpdating = False
Call シートコピー
Call ロット検索
Call オーダー毎VC

Call 表題書き写し
Call 積合せ票発行
Application.ScreenUpdating = True
End Sub

Private Sub CommandButton12_Click()
Dim stDate As String, filePath As String, FileTime As String, FM As String
Dim last As Long

filePath = "C:\Users\NLM\Desktop"  '"\\Nlmfanago02d\仕掛ﾃﾞｰﾀ" '参照先ﾃﾞｰﾀ保管場所

stDate = Format$(Date, "yyyymmdd;@")
FM = "sikaodr"
If ReadCheck(filePath & "\" & FM & stDate & ".txt", 1) = False Then Exit Sub
Call オーダー更新
'Application.ScreenUpdating = False
  last = Sheets("オーダー一覧").Cells(1, Columns.count).End(xlToLeft).Column
  FileTime = FileDateTime(filePath & "\" & FM & stDate & ".txt") 'ファイル更新日の取得
  ThisWorkbook.Sheets("オーダー一覧").Cells(1, last + 1) = FileTime
  ThisWorkbook.Sheets("オーダー一覧").Visible = False
  ThisWorkbook.Sheets("帳票").Activate
'Application.ScreenUpdating = True
End Sub

Private Sub CommandButton13_Click()
EndRow = ThisWorkbook.Sheets("帳票").Cells(rows.count, 1).End(xlUp).row
Call 高精度公差チェック
End Sub


Private Sub CommandButton15_Click()
Application.ScreenUpdating = False
Call ロット検索
Call オーダー毎VC
Call 積合せ票発行

Call 表題1枚で出力
Application.ScreenUpdating = True
End Sub

Private Sub CommandButton2_Click()

EndRow = ThisWorkbook.Sheets("帳票").Cells(rows.count, 1).End(xlUp).row
ThisWorkbook.Sheets("帳票").Activate
ThisWorkbook.Sheets("帳票").Range(Cells(2, 1), Cells(EndRow, 28)).Select
Call 枠線リセット
End Sub

Private Sub CommandButton3_Click()
ThisWorkbook.Sheets("帳票").Activate
Application.ScreenUpdating = False
Call 公差外塗りつぶし
Application.ScreenUpdating = True
End Sub

Private Sub CommandButton4_Click()

If MsgBox("選別じゃなくて梱包なの？", vbYesNo) = vbYes Then
Call 並び替え2
Call 並び替え
Else
MsgBox ("何押してんだよ")
End If

End Sub

Private Sub CommandButton5_Click()
Call フォーム5起動
End Sub

Private Sub CommandButton6_Click()
ThisWorkbook.Sheets("帳票").Activate
Call 高精度外れ
End Sub

Private Sub CommandButton7_Click()
ThisWorkbook.Sheets("帳票").Activate

EndRow = ThisWorkbook.Sheets("帳票").Cells(rows.count, 1).End(xlUp).row
 
For i = 2 To EndRow
  If Cells(i, 28) = "判定待ち" Then
     Cells(i, 28) = Replace(ThisWorkbook.Sheets("帳票").Cells(i, 28), "判定待ち", "製品")
     Cells(i, 28).Font.Color = RGB(0, 0, 0)
  End If
  If Cells(i, 28) = "中精度" Then
     Cells(i, 28) = Replace(ThisWorkbook.Sheets("帳票").Cells(i, 28), "中精度", "高精度")
     Cells(i, 28).Font.Color = RGB(0, 0, 0)
  End If
Next i
End Sub

Private Sub CommandButton8_Click()
Unload Me
Call UF更新
End Sub

Private Sub CommandButton9_Click()
ThisWorkbook.Sheets("帳票").Activate
Call NG公差外チェック
End Sub

Private Sub LB1_Click()
Call 直近Lot抜き取り
End Sub
Private Sub LB1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
Me.LB1.height = 193
End Sub
Private Sub LB1_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
'Me.LB1.height = 193
End Sub

Private Sub TextBox1_Change()
If IsNumeric(Me.TextBox1) = False Or Me.TextBox1 < 0 Or Me.TextBox1 > 255 Then
Me.TextBox1 = 0
End If
End Sub
Private Sub TextBox2_Change()
If IsNumeric(Me.TextBox2) = False Or Me.TextBox2 < 0 Or Me.TextBox2 > 255 Then
Me.TextBox2 = 0
End If
End Sub
Private Sub TextBox3_Change()
If IsNumeric(Me.TextBox3) = False Or Me.TextBox3 < 0 Or Me.TextBox3 > 255 Then
Me.TextBox3 = 0
End If
End Sub

Private Sub UserForm_Activate()
Call 直近Lot抜き取り
End Sub
Private Sub UserForm_Click()
Call btn_allClea(Me.LB1)
End Sub

Private Sub UserForm_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
Application.ScreenUpdating = False

 ThisWorkbook.Sheets("帳票").Activate
 LastRow = ThisWorkbook.Sheets("帳票").Range("A1").End(xlDown).row

 RowD = ThisWorkbook.Sheets("帳票").Cells(rows.count, 1).End(xlUp).row + 1 '最終行の下にある検査結果を2行消す
 Range("A" & RowD, "AB" & RowD + 1).Select
 Selection.ClearContents

 Call 再カウント '再カウント後　検査結果を表示しフォーム起動
 UserForm3.H0.Caption = ThisWorkbook.Sheets("帳票").Cells(LastRow + 3, 5) '高精度枚数
 UserForm3.M0.Caption = ThisWorkbook.Sheets("帳票").Cells(LastRow + 4, 5) '中精度枚数
 UserForm3.N0.Caption = ThisWorkbook.Sheets("帳票").Cells(LastRow + 5, 5) '廃棄枚数
 Call フォーム3起動

Application.ScreenUpdating = True
End Sub
Private Sub UserForm_Initialize()
LastRow = ThisWorkbook.Sheets("帳票").Range("A1").End(xlDown).row
'EndRow = Sheets("帳票").Cells(Rows.Count, 1).End(xlUp).Row
UserForm3.H0.Caption = ThisWorkbook.Sheets("帳票").Cells(LastRow + 3, 5) '高精度枚数
UserForm3.M0.Caption = ThisWorkbook.Sheets("帳票").Cells(LastRow + 4, 5) '中精度枚数
UserForm3.N0.Caption = ThisWorkbook.Sheets("帳票").Cells(LastRow + 5, 5) '廃棄枚数
Dim Tmp As String:  Tmp = left(ThisWorkbook.Sheets("帳票").Cells(2, 4), 6) & "0"
Dim TmpA As String: TmpA = ThisWorkbook.Sheets("帳票").Cells(2, 9)
Me.LotNoTmp.Caption = Tmp
Me.TempAtu.Caption = "現帳票:" & TmpA & "mm"
End Sub
'高精度梱包１*********************************************************
Private Sub SpinButton1_SpinUp()
With UserForm3
If .H0.Caption >= 1 Then
  .H0.Caption = .H0.Caption - 1
  .H1.Caption = .H1.Caption + 1
End If
End With
End Sub
Private Sub SpinButton1_SpinDown()
With UserForm3
If .H1.Caption = 1 And H2.Caption >= 1 Then
ElseIf .H1.Caption >= 1 Then
  .H0.Caption = .H0.Caption + 1
  .H1.Caption = .H1.Caption - 1
End If
End With
End Sub
'*********************************************************************
'高精度梱包２*********************************************************
Private Sub SpinButton2_SpinUp()
With UserForm3
If .H0.Caption >= 1 And .H1.Caption >= 1 Then
  .H0 = .H0.Caption - 1
  .H2 = .H2.Caption + 1
End If
End With
End Sub
Private Sub SpinButton2_SpinDown()
With UserForm3
If .H2.Caption = 1 And H3.Caption >= 1 Then
ElseIf .H2.Caption >= 1 Then
  .H0.Caption = .H0.Caption + 1
  .H2.Caption = .H2.Caption - 1
End If
End With
End Sub
'*********************************************************************
'高精度梱包３*********************************************************
Private Sub SpinButton3_SpinUp()
With UserForm3
If .H0.Caption >= 1 And .H2.Caption >= 1 Then
  .H0.Caption = .H0.Caption - 1
  .H3.Caption = .H3.Caption + 1
End If
End With
End Sub
Private Sub SpinButton3_SpinDown()
With UserForm3
If .H3.Caption = 1 And H4.Caption >= 1 Then
ElseIf .H3.Caption >= 1 Then
  .H0.Caption = .H0.Caption + 1
  .H3.Caption = .H3.Caption - 1
End If
End With
End Sub
'*********************************************************************
'高精度梱包４*********************************************************
Private Sub SpinButton4_SpinUp()
With UserForm3
If .H0.Caption >= 1 And .H3.Caption >= 1 Then
  .H0 = .H0.Caption - 1
  .H4 = .H4.Caption + 1
End If
End With
End Sub
Private Sub SpinButton4_SpinDown()
With UserForm3
If .H4.Caption = 1 And H5.Caption >= 1 Then
ElseIf .H4.Caption >= 1 Then
  .H0.Caption = .H0.Caption + 1
  .H4.Caption = .H4.Caption - 1
End If
End With
End Sub
'*********************************************************************
'高精度梱包５*********************************************************
Private Sub SpinButton5_SpinUp()
With UserForm3
If .H0.Caption >= 1 And .H4.Caption >= 1 Then
  .H0.Caption = .H0.Caption - 1
  .H5.Caption = .H5.Caption + 1
End If
End With
End Sub
Private Sub SpinButton5_SpinDown()
With UserForm3
If .H5.Caption >= 1 Then
  .H0.Caption = .H0.Caption + 1
  .H5.Caption = .H5.Caption - 1
End If
End With
End Sub
'*********************************************************************

'中精度梱包１*********************************************************
Private Sub SpinButton6_SpinUp()
With UserForm3
If .M0.Caption >= 1 Then
  .M0.Caption = .M0.Caption - 1
  .M1.Caption = .M1.Caption + 1
End If
End With
End Sub
Private Sub SpinButton6_SpinDown()
With UserForm3
If .M1.Caption = 1 And M2.Caption >= 1 Then
ElseIf .M1.Caption >= 1 Then
  .M0.Caption = .M0.Caption + 1
  .M1.Caption = .M1.Caption - 1
End If
End With
End Sub
'*********************************************************************
'中精度梱包２*********************************************************
Private Sub SpinButton7_SpinUp()
With UserForm3
If .M0.Caption >= 1 And .M1.Caption >= 1 Then
  .M0.Caption = .M0.Caption - 1
  .M2.Caption = .M2.Caption + 1
End If
End With
End Sub
Private Sub SpinButton7_SpinDown()
With UserForm3
If .M2.Caption = 1 And M3.Caption >= 1 Then
ElseIf .M2.Caption >= 1 Then
  .M0.Caption = .M0.Caption + 1
  .M2.Caption = .M2.Caption - 1
End If
End With
End Sub
'*********************************************************************
'中精度梱包３*********************************************************
Private Sub SpinButton8_SpinUp()
With UserForm3
If .M0.Caption >= 1 And .M2.Caption >= 1 Then
.M0.Caption = .M0.Caption - 1
.M3.Caption = .M3.Caption + 1
End If
End With
End Sub
Private Sub SpinButton8_SpinDown()
With UserForm3
If .M3.Caption = 1 And M4.Caption >= 1 Then
ElseIf .M3.Caption >= 1 Then
  .M0.Caption = .M0.Caption + 1
  .M3.Caption = .M3.Caption - 1
End If
End With
End Sub
'*********************************************************************
'中精度梱包４*********************************************************
Private Sub SpinButton9_SpinUp()
With UserForm3
If .M0.Caption >= 1 And .M3.Caption >= 1 Then
  .M0.Caption = .M0.Caption - 1
  .M4.Caption = .M4.Caption + 1
End If
End With
End Sub
Private Sub SpinButton9_SpinDown()
With UserForm3
If .M4.Caption = 1 And M5.Caption >= 1 Then
ElseIf .M4.Caption >= 1 Then
.M0.Caption = .M0.Caption + 1
.M4.Caption = .M4.Caption - 1
End If
End With
End Sub
'*********************************************************************
'中精度梱包５*********************************************************
Private Sub SpinButton10_SpinUp()
With UserForm3
If .M0.Caption >= 1 And .M4.Caption >= 1 Then
.M0.Caption = .M0.Caption - 1
.M5.Caption = .M5.Caption + 1
End If
End With
End Sub
Private Sub SpinButton10_SpinDown()
With UserForm3
If .M5.Caption >= 1 Then
.M0.Caption = .M0.Caption + 1
.M5.Caption = .M5.Caption - 1
End If
End With
End Sub
'*********************************************************************

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
Me.LB1.height = 16.3
End Sub
