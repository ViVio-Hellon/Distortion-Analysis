Attribute VB_Name = "UserForm5"
Attribute VB_Base = "0{CA84D0A8-2A83-4EF3-B7E0-9E353877F8D5}{007F09D9-C4D6-4BD2-A699-8FAE9D9EF928}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False


Private Sub CommandButton1_Click()
Call 重量計算2
End Sub



Private Sub CommandButton2_Click()
Dim rng As Range
Set rng = ActiveCell
MsgBox rng.Address '(False, False)
End Sub

Private Sub TextBox1_Change()
If TextBox1 = "-" Then Exit Sub
If Not IsNumeric(TextBox1.text) Then TextBox1.text = ""
If Val(Format(TextBox1.text, "#")) - Val(TextBox1.text) <> 0 Then TextBox1.text = Format(TextBox1.text, "#.##")
End Sub

Private Sub UserForm_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
Application.ScreenUpdating = False '処理高速化のための画面更新停止
  UserForm5.Label9 = ""
  UserForm5.Label10 = ""
  UserForm5.Label11 = ""
  UserForm5.Label16 = ""
  UserForm5.Label19 = ""
  UserForm5.Label22 = ""
  UserForm5.Label23 = ""
  
  UserForm5.Label23 = "ロットNo." & " " & Mid(LOTINFO(1), 1, 8) 'ロット番号
  
  UserForm5.Label9 = UserForm1.Label9  '板厚
  UserForm5.Label10 = UserForm1.Label10  '板幅
  UserForm5.Label11 = UserForm1.Label11 '板丈
    
Call 重量計算2

Application.ScreenUpdating = True '画面更新停止解除
End Sub

Private Sub UserForm_Initialize()
Application.ScreenUpdating = False '処理高速化のための画面更新停止
  UserForm5.Label9 = ""
  UserForm5.Label10 = ""
  UserForm5.Label11 = ""
  UserForm5.Label16 = ""
  UserForm5.Label19 = ""
  UserForm5.Label22 = ""
  UserForm5.Label23 = ""
  
  UserForm5.Label23 = "ロットNo." & " " & Mid(LOTINFO(1), 1, 8) 'ロット番号
  
  UserForm5.Label9 = UserForm1.Label9  '板厚
  UserForm5.Label10 = UserForm1.Label10  '板幅
  UserForm5.Label11 = UserForm1.Label11 '板丈
    
Call 重量計算2

Application.ScreenUpdating = True '画面更新停止解除
End Sub
