Attribute VB_Name = "ProgForm"
Attribute VB_Base = "0{C41CCE9A-5C57-46D6-8BF8-460B0BAEEB9E}{EF877D13-BE35-4A1A-918E-410EC06A955B}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False

Option Explicit

'キャンセル処理用フラグ
Public IsCancel As Boolean
'初期化
Private Sub ProgForm_Initialize()
'キャンセルフラグにFalseを設定
IsCancel = False
End Sub
'キャンセルボタンクリックイベント
Private Sub BtnCancel_Click()
'キャンセルフラグにTrueを設定
IsCancel = True
End Sub

