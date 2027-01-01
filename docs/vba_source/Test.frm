Attribute VB_Name = "Test"
Attribute VB_Base = "0{5016A194-E9E1-459C-A0FC-0B162F3B9F8E}{F79E964F-4FF5-4E44-93D6-E73A97E4F416}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False

Option Explicit
#If VBA7 And Win64 Then
  '64ビット版
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As LongPtr)
#Else
  '32ビット版
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If

Private Sub CommandButton1_Click()
Sleep 1
Me.L1.BackColor = RGB(0, 128, 128)

Sleep 1
Me.L2.BackColor = RGB(0, 128, 128)

Sleep 1
Me.L3.BackColor = RGB(0, 128, 128)

Sleep 1
Me.L4.BackColor = RGB(0, 128, 128)

Sleep 1
Me.L5.BackColor = RGB(0, 128, 128)

'Dim i As Long
'For i = 1 To 5
'  Me("L" & i).BackColor = &H8000000F
'Next i
End Sub

Private Sub UserForm_Initialize()
'Dim temp1() As Variant: temp1 = Range(Sh1.Cells(2, 2), Sh1.Cells(2, 3))
'Dim temp2() As Variant: temp2 = Range(Sh1.Cells(3, 2), Sh1.Cells(9, 3))
'Call CreateField(Me.ListView1, temp1)
'Call CreateList(Me.ListView1, temp2)

Dim Hiki As Worksheet: Set Hiki = Worksheets("引当一覧")
'MsgBox Hiki.Cells(1, 1)
Dim temp1() As Variant: temp1 = Range(Hiki.Cells(1, 1), Hiki.Cells(1, 15))
Dim temp2() As Variant: temp2 = Range(Hiki.Cells(2, 1), Hiki.Cells(500, 15))
Call CreateField(Me.ListView1, temp1)
Call CreateList(Me.ListView1, temp2)


End Sub
