Attribute VB_Name = "UserForm2"
Attribute VB_Base = "0{3177FAC0-68FE-4235-A4DA-2419A0221949}{8E392716-2233-43E4-9971-DDCFBEFFF1CB}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False

Private Sub CommandButton1_Click()

If UserForm2.TextBox1 = 0 Or UserForm2.TextBox2 = 0 Or UserForm2.TextBox3 = 0 Then
MsgBox "ﾏｲｸﾛﾒｰﾀ測定値を入力してください"
Exit Sub
Else

  With UserForm2
  .Label12 = Format$(.Label8 - (.Label3 - .TextBox1), "0.000")
  .Label13 = Format$(.Label9 - (.Label4 - .TextBox2), "0.000")
  .Label14 = Format$(.Label10 - (.Label5 - .TextBox3), "0.000")
  End With
  
End If

  With UserForm2
  .Label27 = Format$((.Label3 - .TextBox1), "0.000")
  .Label28 = Format$((.Label4 - .TextBox2), "0.000")
  .Label29 = Format$((.Label5 - .TextBox3), "0.000")
  End With
  
If UserForm2.Label27 > 0.005 Then
  UserForm2.Label27.ForeColor = RGB(250, 0, 0)
ElseIf UserForm2.Label27 < -0.005 Then
  UserForm2.Label27.ForeColor = RGB(250, 0, 0)
End If
If UserForm2.Label28 > 0.005 Then
  UserForm2.Label28.ForeColor = RGB(250, 0, 0)
ElseIf UserForm2.Label28 < -0.005 Then
  UserForm2.Label28.ForeColor = RGB(250, 0, 0)
End If
If UserForm2.Label29 > 0.005 Then
  UserForm2.Label29.ForeColor = RGB(250, 0, 0)
ElseIf UserForm2.Label29 < -0.005 Then
  UserForm2.Label29.ForeColor = RGB(250, 0, 0)
End If

If UserForm2.Label27 > 0.005 Or UserForm2.Label28 > 0.005 Or UserForm2.Label29 > 0.005 Or UserForm2.Label27 < -0.005 Or UserForm2.Label28 < -0.005 Or UserForm2.Label29 < -0.005 Then
MsgBox taeget & vbCrLf & "誤差±0.005超え", vbExclamation
End If

If UserForm2.Label27 <= 0.005 And UserForm2.Label27 >= -0.005 Then
  UserForm2.Label27.ForeColor = RGB(0, 0, 0)
End If
If UserForm2.Label28 <= 0.005 And UserForm2.Label28 >= -0.005 Then
  UserForm2.Label28.ForeColor = RGB(0, 0, 0)
End If
If UserForm2.Label29 <= 0.005 And UserForm2.Label29 >= -0.005 Then
  UserForm2.Label29.ForeColor = RGB(0, 0, 0)
End If

End Sub

Private Sub CommandButton2_Click()

Sheets("板厚補正値").Activate
' Call IMEOFF
'Result=MsgBox("設定に数値を反映しますか？",vbYesNo+vbExclamation+vbDefaultButton2)
Application.ScreenUpdating = False
 score1 = Application.InputBox("本当に反映しますか？反映する場合は、「YES」を入力", Type:=2)
'score1 = InputBox("本当に反映しますか？反映する場合は、「YES」を入力")
If score1 = "" Or score1 = " " Then
ElseIf score1 = "YES" Or score1 = "yes" Then
  Sheets("板厚補正値").Cells(6, 3) = Format$(UserForm2.Label13, "0.000")
  If UserForm2.OptionButton1 = True Then
    Sheets("板厚補正値").Cells(5, 3) = Format$(UserForm2.Label12, "0.000")
    Sheets("板厚補正値").Cells(7, 3) = Format$(UserForm2.Label14, "0.000")
    UserForm2.Label8 = Format$(Sheets("板厚補正値").Cells(5, 3), "0.000")
    UserForm2.Label9 = Format$(Sheets("板厚補正値").Cells(6, 3), "0.000")
    UserForm2.Label10 = Format$(Sheets("板厚補正値").Cells(7, 3), "0.000")
  ElseIf UserForm2.OptionButton2 = True Then
    Sheets("板厚補正値").Cells(4, 3) = Format$(UserForm2.Label12, "0.000")
    Sheets("板厚補正値").Cells(8, 3) = Format$(UserForm2.Label14, "0.000")
    UserForm2.Label8 = Format$(Sheets("板厚補正値").Cells(4, 3), "0.000")
    UserForm2.Label9 = Format$(Sheets("板厚補正値").Cells(6, 3), "0.000")
    UserForm2.Label10 = Format$(Sheets("板厚補正値").Cells(8, 3), "0.000")
  ElseIf UserForm2.OptionButton3 = True Then
    Sheets("板厚補正値").Cells(3, 3) = Format$(UserForm2.Label12, "0.000")
    Sheets("板厚補正値").Cells(9, 3) = Format$(UserForm2.Label14, "0.000")
    UserForm2.Label8 = Format$(Sheets("板厚補正値").Cells(3, 3), "0.000")
    UserForm2.Label9 = Format$(Sheets("板厚補正値").Cells(6, 3), "0.000")
    UserForm2.Label10 = Format$(Sheets("板厚補正値").Cells(9, 3), "0.000")
  Else
  End If

'履歴用リストの作成

    With Sheets("変更履歴")
'    .Visible = True
    MaxRow = .Cells(rows.count, 2).End(xlUp).row + 1 '最終行判断
    .Cells(MaxRow, 2) = Format$(Now, "YYYY/MM/DD")
    .Cells(MaxRow, 3) = Sheets("板厚補正値").Cells(3, 3)
    .Cells(MaxRow, 4) = Sheets("板厚補正値").Cells(4, 3)
    .Cells(MaxRow, 5) = Sheets("板厚補正値").Cells(5, 3)
    .Cells(MaxRow, 6) = Sheets("板厚補正値").Cells(6, 3)
    .Cells(MaxRow, 7) = Sheets("板厚補正値").Cells(7, 3)
    .Cells(MaxRow, 8) = Sheets("板厚補正値").Cells(8, 3)
    .Cells(MaxRow, 9) = Sheets("板厚補正値").Cells(9, 3)
    .Cells(MaxRow, 10) = UserForm1.Label22
    .Cells(MaxRow, 11) = UserForm1.Label19
    .Cells(MaxRow, 12) = Format$(UserForm1.Label9, "0.000")
    .Cells(MaxRow, 13) = Format$(UserForm1.Label10, "0.0")
    .Cells(MaxRow, 14) = Format$(UserForm1.Label11, "0.0")
    .Cells(MaxRow, 15) = UserForm1.ComboBox2
    .Cells(MaxRow, 16) = UserForm1.ComboBox3
    .Visible = False
    End With
'Call 重複行削除
Workbooks("厚板校正・データ.xlsm").Save '自動上書き保存
ElseIf score1 <> "yes" Or score1 <> "YES" Then
 MsgBox "何やて？"
End If
Call DeleteSameValue
Application.ScreenUpdating = True
End Sub

Private Sub CommandButton3_Click()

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

Sheets("板厚補正値").Select

With UserForm2
  .Label3 = Format$(ITAATSU(8, 4) / 1000, "0.000")
  .Label4 = Format$(ITAATSU(9, 4) / 1000, "0.000")
  .Label5 = Format$(ITAATSU(10, 4) / 1000, "0.000")
End With

With UserForm2
  .Label12 = Format$(.Label8 - (.Label3 - .TextBox1), "0.000")
  .Label13 = Format$(.Label9 - (.Label4 - .TextBox2), "0.000")
  .Label14 = Format$(.Label10 - (.Label5 - .TextBox3), "0.000")
End With

With UserForm2
  .Label27 = Format$((.Label3 - .TextBox1), "0.000")
  .Label28 = Format$((.Label4 - .TextBox2), "0.000")
  .Label29 = Format$((.Label5 - .TextBox3), "0.000")
End With

  If UserForm2.Label27 > 0.005 Then
  UserForm2.Label27.ForeColor = RGB(250, 0, 0)
  ElseIf UserForm2.Label27 < -0.005 Then
  UserForm2.Label27.ForeColor = RGB(250, 0, 0)
  End If
  If UserForm2.Label28 > 0.005 Then
  UserForm2.Label28.ForeColor = RGB(250, 0, 0)
  ElseIf UserForm2.Label28 < -0.005 Then
  UserForm2.Label28.ForeColor = RGB(250, 0, 0)
  End If
  If UserForm2.Label29 > 0.005 Then
  UserForm2.Label29.ForeColor = RGB(250, 0, 0)
  ElseIf UserForm2.Label29 < -0.005 Then
  UserForm2.Label29.ForeColor = RGB(250, 0, 0)
  End If

  If UserForm2.Label27 > 0.005 Or UserForm2.Label28 > 0.005001 Or UserForm2.Label29 > 0.005 Or UserForm2.Label27 < -0.005 Or UserForm2.Label28 < -0.005 Or UserForm2.Label29 < -0.005 Then
  MsgBox taeget & vbCrLf & "誤差±0.005超え", vbExclamation
  End If


  If UserForm2.Label27 <= 0.005 And UserForm2.Label27 >= -0.005 Then
  UserForm2.Label27.ForeColor = RGB(0, 0, 0)
  End If
  If UserForm2.Label28 <= 0.005 And UserForm2.Label28 >= -0.005 Then
  UserForm2.Label28.ForeColor = RGB(0, 0, 0)
  End If
  If UserForm2.Label29 <= 0.005 And UserForm2.Label29 >= -0.005 Then
  UserForm2.Label29.ForeColor = RGB(0, 0, 0)
  End If
  
Else
MsgBox "板厚のデータがありません"
End If

End Sub

Private Sub CommandButton4_Click()
Application.ScreenUpdating = False
If UserForm2.TextBox4 = 0 Or UserForm2.TextBox4 = " " Or UserForm2.TextBox4 = "" Then
MsgBox "補正値を入力してください"
Else
score1 = InputBox("本当に反映しますか？反映する場合は、「YES」を入力")

 If score1 = "YES" Or score1 = "yes" Then
 UserForm2.Label12 = Format$(UserForm2.TextBox4, "0.000")
 UserForm2.Label8 = Format$(UserForm2.TextBox4, "0.000")
  If UserForm2.OptionButton1 = True Then  '1×2　北'********************************
    Sheets("板厚補正値").Cells(5, 3) = Format$(UserForm2.Label12, "0.000")
  ElseIf UserForm2.OptionButton2 = True Then '4×8　北
    Sheets("板厚補正値").Cells(4, 3) = Format$(UserForm2.Label12, "0.000")
  ElseIf UserForm2.OptionButton3 = True Then '5×10　北
    Sheets("板厚補正値").Cells(3, 3) = Format$(UserForm2.Label12, "0.000")
  Else
  End If '****************************************************************************
 
'履歴用リストの作成

    With Sheets("変更履歴")
    .Visible = True
    MaxRow = .Cells(rows.count, 2).End(xlUp).row + 1 '最終行判断
    .Cells(MaxRow, 2) = Format$(Now, "YYYY/MM/DD")
    .Cells(MaxRow, 3) = Sheets("板厚補正値").Cells(3, 3)
    .Cells(MaxRow, 4) = Sheets("板厚補正値").Cells(4, 3)
    .Cells(MaxRow, 5) = Sheets("板厚補正値").Cells(5, 3)
    .Cells(MaxRow, 6) = Sheets("板厚補正値").Cells(6, 3)
    .Cells(MaxRow, 7) = Sheets("板厚補正値").Cells(7, 3)
    .Cells(MaxRow, 8) = Sheets("板厚補正値").Cells(8, 3)
    .Cells(MaxRow, 9) = Sheets("板厚補正値").Cells(9, 3)
    .Cells(MaxRow, 10) = UserForm1.Label22
    .Cells(MaxRow, 11) = UserForm1.Label19
    .Cells(MaxRow, 12) = Format$(UserForm1.Label9, "0.000")
    .Cells(MaxRow, 13) = Format$(UserForm1.Label10, "0.0")
    .Cells(MaxRow, 14) = Format$(UserForm1.Label11, "0.0")
    .Cells(MaxRow, 15) = UserForm1.ComboBox2
    .Cells(MaxRow, 16) = UserForm1.ComboBox3
    .Visible = False
    End With
' Call 重複行削除
 Workbooks("厚板校正・データ.xlsm").Save '自動上書き保存
 ElseIf score1 = "" Then
 ElseIf score1 <> "yes" Or score1 <> "YES" Then
 MsgBox "何やて？"
 End If
End If
Call DeleteSameValue
Application.ScreenUpdating = True
End Sub

Private Sub CommandButton5_Click()
Application.ScreenUpdating = False
If UserForm2.TextBox5 = 0 Or UserForm2.TextBox5 = " " Or UserForm2.TextBox5 = "" Then
MsgBox "補正値を入力してください"
Else
score1 = InputBox("本当に反映しますか？反映する場合は、「YES」を入力")

 If score1 = "YES" Or score1 = "yes" Then
 UserForm2.Label13 = Format$(UserForm2.TextBox5, "0.000")
 UserForm2.Label9 = Format$(UserForm2.TextBox5, "0.000")
  If UserForm2.OptionButton1 = True Then '1×2 センター'********************************
    Sheets("板厚補正値").Cells(6, 3) = Format$(UserForm2.Label13, "0.000")
  ElseIf UserForm2.OptionButton2 = True Then '4×8 センター
    Sheets("板厚補正値").Cells(6, 3) = Format$(UserForm2.Label13, "0.000")
  ElseIf UserForm2.OptionButton3 = True Then '5×10 センター
    Sheets("板厚補正値").Cells(6, 3) = Format$(UserForm2.Label13, "0.000")
  Else
  End If '****************************************************************************
 
'履歴用リストの作成

    With Sheets("変更履歴")
    .Visible = True
    MaxRow = .Cells(rows.count, 2).End(xlUp).row + 1 '最終行判断
    .Cells(MaxRow, 2) = Format$(Now, "YYYY/MM/DD")
    .Cells(MaxRow, 3) = Sheets("板厚補正値").Cells(3, 3)
    .Cells(MaxRow, 4) = Sheets("板厚補正値").Cells(4, 3)
    .Cells(MaxRow, 5) = Sheets("板厚補正値").Cells(5, 3)
    .Cells(MaxRow, 6) = Sheets("板厚補正値").Cells(6, 3)
    .Cells(MaxRow, 7) = Sheets("板厚補正値").Cells(7, 3)
    .Cells(MaxRow, 8) = Sheets("板厚補正値").Cells(8, 3)
    .Cells(MaxRow, 9) = Sheets("板厚補正値").Cells(9, 3)
    .Cells(MaxRow, 10) = UserForm1.Label22
    .Cells(MaxRow, 11) = UserForm1.Label19
    .Cells(MaxRow, 12) = Format$(UserForm1.Label9, "0.000")
    .Cells(MaxRow, 13) = Format$(UserForm1.Label10, "0.0")
    .Cells(MaxRow, 14) = Format$(UserForm1.Label11, "0.0")
    .Cells(MaxRow, 15) = UserForm1.ComboBox2
    .Cells(MaxRow, 16) = UserForm1.ComboBox3
    .Visible = False
    End With
' Call 重複行削除
 Workbooks("厚板校正・データ.xlsm").Save '自動上書き保存
 ElseIf score1 = "" Then
 ElseIf score1 <> "yes" Or score1 <> "YES" Then
 MsgBox "何やて？"
 End If
End If
Call DeleteSameValue
Application.ScreenUpdating = True
End Sub

Private Sub CommandButton6_Click()
Application.ScreenUpdating = False
If UserForm2.TextBox6 = 0 Or UserForm2.TextBox6 = " " Or UserForm2.TextBox6 = "" Then
MsgBox "補正値を入力してください"
Else
score1 = InputBox("本当に反映しますか？反映する場合は、「YES」を入力")

 If score1 = "YES" Or score1 = "yes" Then
 UserForm2.Label14 = Format$(UserForm2.TextBox6, "0.000")
 UserForm2.Label10 = Format$(UserForm2.TextBox6, "0.000")
  If UserForm2.OptionButton1 = True Then  '1×2　南'********************************
    Sheets("板厚補正値").Cells(7, 3) = Format$(UserForm2.Label14, "0.000")
  ElseIf UserForm2.OptionButton2 = True Then '4×8　南
    Sheets("板厚補正値").Cells(8, 3) = Format$(UserForm2.Label14, "0.000")
  ElseIf UserForm2.OptionButton3 = True Then '5×10　南
    Sheets("板厚補正値").Cells(9, 3) = Format$(UserForm2.Label14, "0.000")
  Else
  End If '****************************************************************************
 
'履歴用リストの作成

    With Sheets("変更履歴")
    .Visible = True
    MaxRow = .Cells(rows.count, 2).End(xlUp).row + 1 '最終行判断
    .Cells(MaxRow, 2) = Format$(Now, "YYYY/MM/DD")
    .Cells(MaxRow, 3) = Sheets("板厚補正値").Cells(3, 3)
    .Cells(MaxRow, 4) = Sheets("板厚補正値").Cells(4, 3)
    .Cells(MaxRow, 5) = Sheets("板厚補正値").Cells(5, 3)
    .Cells(MaxRow, 6) = Sheets("板厚補正値").Cells(6, 3)
    .Cells(MaxRow, 7) = Sheets("板厚補正値").Cells(7, 3)
    .Cells(MaxRow, 8) = Sheets("板厚補正値").Cells(8, 3)
    .Cells(MaxRow, 9) = Sheets("板厚補正値").Cells(9, 3)
    .Cells(MaxRow, 10) = UserForm1.Label22
    .Cells(MaxRow, 11) = UserForm1.Label19
    .Cells(MaxRow, 12) = Format$(UserForm1.Label9, "0.000")
    .Cells(MaxRow, 13) = Format$(UserForm1.Label10, "0.0")
    .Cells(MaxRow, 14) = Format$(UserForm1.Label11, "0.0")
    .Cells(MaxRow, 15) = UserForm1.ComboBox2
    .Cells(MaxRow, 16) = UserForm1.ComboBox3
    .Visible = False
    End With
' Call 重複行削除
 Workbooks("厚板校正・データ.xlsm").Save '自動上書き保存
 ElseIf score1 = "" Then
 ElseIf score1 <> "yes" Or score1 <> "YES" Then
 MsgBox "何やて？"
 End If
End If
Call DeleteSameValue
Application.ScreenUpdating = True
End Sub


Private Sub CommandButton7_Click()
 Call DeleteSameValue
End Sub

Private Sub OptionButton1_Click()
With UserForm2
    .OptionButton1 = True
    .OptionButton2 = False
    .OptionButton3 = False
    .Label8 = Format$(SetGOT(5, 3), "0.000")
    .Label10 = Format$(SetGOT(7, 3), "0.000")
End With

With UserForm2
  .Label12 = Format$(.Label8 - (.Label3 - .TextBox1), "0.000")
  .Label13 = Format$(.Label9 - (.Label4 - .TextBox2), "0.000")
  .Label14 = Format$(.Label10 - (.Label5 - .TextBox3), "0.000")
End With

End Sub

Private Sub OptionButton2_Click()
With UserForm2
    .OptionButton1 = False
    .OptionButton2 = True
    .OptionButton3 = False
    .Label8 = Format$(SetGOT(4, 3), "0.000")
    .Label10 = Format$(SetGOT(8, 3), "0.000")
End With

With UserForm2
  .Label12 = Format$(.Label8 - (.Label3 - .TextBox1), "0.000")
  .Label13 = Format$(.Label9 - (.Label4 - .TextBox2), "0.000")
  .Label14 = Format$(.Label10 - (.Label5 - .TextBox3), "0.000")
End With

End Sub

Private Sub OptionButton3_Click()
With UserForm2
    .OptionButton1 = False
    .OptionButton2 = False
    .OptionButton3 = True
    .Label8 = Format$(SetGOT(3, 3), "0.000")
    .Label10 = Format$(SetGOT(9, 3), "0.000")
End With

With UserForm2
  .Label12 = Format$(.Label8 - (.Label3 - .TextBox1), "0.000")
  .Label13 = Format$(.Label9 - (.Label4 - .TextBox2), "0.000")
  .Label14 = Format$(.Label10 - (.Label5 - .TextBox3), "0.000")
End With

End Sub

Private Sub TextBox1_Change()
If Not IsNumeric(UserForm2.TextBox1.text) Then UserForm2.TextBox1.text = ""
End Sub

Private Sub TextBox2_Change()
If Not IsNumeric(UserForm2.TextBox2.text) Then UserForm2.TextBox2.text = ""
End Sub

Private Sub TextBox3_Change()
If Not IsNumeric(UserForm2.TextBox3.text) Then UserForm2.TextBox3.text = ""
End Sub

Private Sub TextBox4_Change()
If Not IsNumeric(UserForm2.TextBox4.text) Then UserForm2.TextBox4.text = ""
End Sub

Private Sub TextBox5_Change()
If Not IsNumeric(UserForm2.TextBox5.text) Then UserForm2.TextBox5.text = ""
End Sub

Private Sub TextBox6_Change()
If Not IsNumeric(UserForm2.TextBox6.text) Then UserForm2.TextBox6.text = ""
End Sub

Private Sub UserForm_Initialize()
Application.ScreenUpdating = False '処理高速化のための画面更新停止
Dim temp As Variant:  temp = LOTINFO
Dim SetAtu As Single: SetAtu = UserForm1.Label10

Dim i As Long
For i = 3 To 9
  SetGOT(i, 3) = Sheets("板厚補正値").Cells(i, 3)
Next i

With UserForm2
.Label3 = Format$(ITAATSU(8, 4) / 1000, "0.000")
.Label4 = Format$(ITAATSU(9, 4) / 1000, "0.000")
.Label5 = Format$(ITAATSU(10, 4) / 1000, "0.000")
.Label19 = Format$(SetAtu, "0.0")

.Label9 = Format$(SetGOT(6, 3), "0.000")

  If SetAtu <= 1235# Then
    .OptionButton1 = True
    .OptionButton2 = False
    .OptionButton3 = False
    .Label8 = Format$(SetGOT(5, 3), "0.000")
    .Label10 = Format$(SetGOT(7, 3), "0.000")
  ElseIf SetAtu <= 1505# Then
    .OptionButton1 = False
    .OptionButton2 = True
    .OptionButton3 = False
    .Label8 = Format$(SetGOT(4, 3), "0.000")
    .Label10 = Format$(SetGOT(8, 3), "0.000")
  ElseIf SetAtu > 1505# Then
    .OptionButton1 = False
    .OptionButton2 = False
    .OptionButton3 = True
    .Label8 = Format$(SetGOT(3, 3), "0.000")
    .Label10 = Format$(SetGOT(9, 3), "0.000")
  End If
  
End With
FormNo = 2

Application.ScreenUpdating = True '画面更新停止解除
End Sub
