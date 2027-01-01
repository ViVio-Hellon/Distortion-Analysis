Attribute VB_Name = "UserFormSS"
Attribute VB_Base = "0{3139DE36-53F9-4BE7-9030-A4461899F6B7}{BA7C8CF1-A650-4BE5-B434-182B721DD789}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False

Option Explicit
Private fileList As Collection
Private currentImageIndex As Long

'' ドライブの一覧を取得
'Function GetDriveLetter() As Variant
'Dim fso As Object
'Dim drive() As Variant
'Dim d As Variant
'Dim idx As Integer
'Set fso = CreateObject("Scripting.FileSystemObject")
'ReDim drive(fso.drives.count)
'For Each d In fso.drives
'  idx = idx + 1
'  drive(idx) = d.driveLetter & ":\"
'  ' ローカルドライブをリストに追加（C:以外）
'  DriveListBox.AddItem drive(idx)
'Next d
'GetDriveLetter = drive
'' FileSystemObjectの解放
'Set fso = Nothing
'End Function


' ドライブとその配下のDCIM\100MSDCFフォルダを取得
Function GetDriveLetter() As Variant
Dim FSO As Object
Dim drive() As Variant
Dim D As Variant
Dim idx As Integer
Dim Folder As Object
Set FSO = CreateObject("Scripting.FileSystemObject")

' ドライブの数に合わせて配列を再定義
ReDim drive(FSO.drives.count)

' ドライブを列挙
For Each D In FSO.drives
  idx = idx + 1
  drive(idx) = D.driveLetter & ":\" ' ドライブの追加

'        ' ローカルドライブのみを対象に処理
'        If d.DriveType = 2 Then ' ローカルドライブの場合
  ' ルートフォルダを取得
  Set Folder = FSO.GetFolder(D.driveLetter & ":\")

  ' DCIM\100MSDCFがない場合、そのままドライブをリストに追加
  If Not FolderExists(FSO, Folder, "DCIM\100MSDCF") Then
      DriveListBox.AddItem drive(idx)
  Else
      ' DCIM\100MSDCFがあれば、その配下のすべてのフォルダをリストに追加
      Call ListAllFolders(FSO.GetFolder(D.driveLetter & ":\DCIM\100MSDCF"), DriveListBox)
  End If
'        End If
Next D

GetDriveLetter = drive
' FileSystemObjectの解放
Set FSO = Nothing
End Function

' フォルダが存在するか確認する関数
Function FolderExists(FSO As Object, parentFolder As Object, folderPath As String) As Boolean
Dim subFolder As Object
FolderExists = False
On Error Resume Next
' サブフォルダをチェック
Set subFolder = FSO.GetFolder(parentFolder.path & "\" & folderPath)
If Err.Number = 0 Then
  FolderExists = True
End If
On Error GoTo 0
End Function

' 指定されたフォルダとその配下のすべてのフォルダをリストに追加するサブルーチン
Private Sub ListAllFolders(ByVal Folder As Object, ByVal listBox As Object)
Dim subFolder As Object
On Error Resume Next ' エラーハンドリング（フォルダのアクセスに失敗した場合を考慮）

' 現在のフォルダのパスをリストに追加
listBox.AddItem Folder.path

' 配下のすべてのサブフォルダを再帰的にリストに追加
For Each subFolder In Folder.SubFolders
  ' サブフォルダも再帰的に追加
  Call ListAllFolders(subFolder, listBox)
Next subFolder

On Error GoTo 0 ' エラーハンドリング解除
End Sub

Private Sub CommandButton1_Click()
Me.DriveListBox.Clear
Call GetDriveLetter
End Sub

Private Sub CommandButton2_Click()
Dim folderPath As String: folderPath = DriveListBox.Value & "\"
Call ManageImageFiles_WithInput(folderPath)
End Sub

Private Sub DriveListBox_Click()
Me.ProgressBarBackground.Visible = False
Me.ProgressBar.Visible = False
Me.ProgressLabel.Visible = False
End Sub

Private Sub UserForm_Click()
Me.ProgressBarBackground.Visible = False
Me.ProgressBar.Visible = False
Me.ProgressLabel.Visible = False
End Sub
Private Sub UserForm_Initialize()
Call GetDriveLetter
End Sub

Private Sub DriveListBox_Change()
Dim folderPath As String
Dim FSO As Object
Dim Folder As Object
Dim File As Object
Dim tempFileList As Collection
Dim fileArray() As Variant
Dim i As Long, currentFile As Long
Dim imageFileCount As Long

Me.ProgressBarBackground.Visible = True
Me.ProgressBar.Visible = True
Me.ProgressLabel.Visible = True

' 画像ファイルのカウントを初期化
imageFileCount = 0

' プログレスバーの初期化
Call InitializeProgressBar(imageFileCount, Me)

' 選択されたドライブのパスを取得
folderPath = DriveListBox.Value & "\"

' FileSystemObjectを初期化
Set FSO = CreateObject("Scripting.FileSystemObject")

' フォルダが存在しない場合のエラーメッセージ
If Not FSO.FolderExists(folderPath) Then
    MsgBox "選択されたフォルダが存在しません。", vbExclamation
    Exit Sub
End If

' ファイルリストの初期化
Set Folder = FSO.GetFolder(folderPath)
Set tempFileList = New Collection
Set fileList = New Collection

' フォルダ内の画像ファイルをコレクションに格納
For Each File In Folder.Files
    If IsImageFile(File.Name) Then
        imageFileCount = imageFileCount + 1
        tempFileList.Add Array(File.path, File.DateLastModified) ' ファイルパスと更新日時を格納
    End If
Next File

' 画像ファイルが見つからない場合の処理
If tempFileList.count = 0 Then
    MsgBox "指定したフォルダに画像ファイルが見つかりません。", vbExclamation
    Exit Sub
End If
    
    
' コレクションを配列に変換してソート
ReDim fileArray(1 To tempFileList.count, 1 To 2)
For i = 1 To tempFileList.count
    fileArray(i, 1) = tempFileList(i)(0) ' ファイルパス
    fileArray(i, 2) = tempFileList(i)(1) ' 更新日時
Next i

Call SortArray(fileArray, tempFileList.count) ' ソート処理を呼び出し

' ソート結果をfileListに格納しながらプログレスバーを更新
For i = 1 To tempFileList.count
  fileList.Add fileArray(i, 1) ' ファイルパスのみ追加

  ' プログレスバーの更新
  currentFile = currentFile + 1
  Call UpdateProgressBar(currentFile, imageFileCount, Me)
Next i

' ラベルに画像ファイル数を表示
Me.L1.Caption = "画像ファイルの総数: " & imageFileCount

' 現在の画像インデックスを最新の画像に設定
currentImageIndex = fileList.count

'' ManageImageFilesをモジュールから呼び出す
'Call ManageImageFiles(folderPath, Me.CheckBoxDelete.value)

' 画像を表示
Call ShowImage
End Sub

' 指定されたファイルが画像かどうかを判定する関数
Function IsImageFile(fileName As String) As Boolean
Dim extensions As Variant
Dim fileExt As String
Dim ext As Variant

' サポートする画像ファイル形式
extensions = Array("jpg", "JPG", "png", "bmp", "gif", "tif", "tiff", "PNG")

' ファイル拡張子を取得
fileExt = LCase(Mid(fileName, InStrRev(fileName, ".") + 1))

' 拡張子がリストに含まれているか確認
For Each ext In extensions
If fileExt = ext Then
    IsImageFile = True
    Exit Function
End If
Next ext

IsImageFile = False
End Function
' スピンボタンのDownイベント（古い順に遡る）
Private Sub ImageSpinButton_SpinDown()
If fileList Is Nothing Then Exit Sub
If fileList.count = 0 Then Exit Sub
If currentImageIndex < fileList.count Then
    currentImageIndex = currentImageIndex + 1
    ShowImage
End If
End Sub

' スピンボタンのUpイベント（新しい順に戻る）
Private Sub ImageSpinButton_SpinUp()
If fileList Is Nothing Then Exit Sub
If fileList.count = 0 Then Exit Sub
If currentImageIndex > 1 Then
    currentImageIndex = currentImageIndex - 1
    ShowImage
End If
End Sub

' 画像を表示するサブルーチン
Private Sub ShowImage()
On Error GoTo ErrorHandler

' fileList が Nothing または空なら終了
If fileList Is Nothing Then Exit Sub
If fileList.count = 0 Then Exit Sub

' currentImageIndex が範囲外なら終了
If currentImageIndex < 1 Or currentImageIndex > fileList.count Then Exit Sub

' 画像パス取得
Dim imagePath As String
imagePath = fileList(currentImageIndex)

' ファイルが存在しないなら終了
If Dir(imagePath) = "" Then Exit Sub

' ImagePreview が Nothing じゃなければ表示
If Not (ImagePreview Is Nothing) Then
    With ImagePreview
        .Picture = LoadPicture(imagePath)
        .PictureSizeMode = fmPictureSizeModeStretch
    End With
End If

' ファイル名を表示
If Not (Me.L2 Is Nothing) Then
    Me.L2.Caption = Mid(imagePath, InStrRev(imagePath, "\") + 1)
End If

Exit Sub

ErrorHandler:
    MsgBox "画像を表示できません。" & vbCrLf & imagePath, vbExclamation
    Err.Clear
End Sub

Private Sub PrintButton_Click()
' --- 事前チェック ---
If fileList Is Nothing Then
    MsgBox "印刷する画像がありません。", vbExclamation
    Exit Sub
End If

If fileList.count = 0 Then
    MsgBox "印刷する画像がありません。", vbExclamation
    Exit Sub
End If

' 現在表示されている画像のファイル名とパスを取得
Dim displayedFileName As String
Dim imagePath As String
displayedFileName = Me.L2.Caption

If displayedFileName = "" Then
    MsgBox "表示中の画像がありません。", vbExclamation
    Exit Sub
End If

' fileListから該当するファイルのフルパスを見つける
imagePath = ""
Dim j As Long
For j = 1 To fileList.count
    If Mid(fileList(j), InStrRev(fileList(j), "\") + 1) = displayedFileName Then
        imagePath = fileList(j)
        Exit For
    End If
Next j

If imagePath = "" Then
    MsgBox "表示中の画像ファイルが見つかりません: " & displayedFileName, vbExclamation
    Exit Sub
End If

' ファイルの存在確認
If Dir(imagePath) = "" Then
    MsgBox "画像ファイルが存在しません: " & imagePath, vbExclamation
    Exit Sub
End If

' --- プログレスバー初期化と強制表示 ---
Me.ProgressBarBackground.Visible = True
Me.ProgressBar.Visible = True
Me.ProgressLabel.Visible = True
Me.ProgressBar.width = 0
Me.ProgressLabel.Caption = "準備中..."

' 強制的に画面更新を実行
Me.Repaint
DoEvents
Application.ScreenUpdating = True
DoEvents

' 少し待機して確実に表示
Application.Wait Now + TimeValue("00:00:01")

Dim StartTime As Double: StartTime = Timer ' 開始時刻

' --- 処理段階の詳細表示 ---
Me.ProgressLabel.Caption = "シート作成中..."
Me.ProgressBar.width = Me.ProgressBarBackground.width * 0.1
Me.Repaint
DoEvents

' --- シート作成 ---
Call AddWS("写真印刷用")
Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets("写真印刷用")
On Error Resume Next
ws.Move After:=ThisWorkbook.Sheets("メイン")
On Error GoTo 0
ws.Activate

' --- Exif情報取得表示 ---
Me.ProgressLabel.Caption = "画像情報読み込み中..."
Me.ProgressBar.width = Me.ProgressBarBackground.width * 0.3
Me.Repaint
DoEvents

' --- Exif情報取得 ---
Dim objWia As Object, orientation As Integer
orientation = 1
Set objWia = CreateObject("Wia.ImageFile")
objWia.LoadFile imagePath
Dim p As Object
For Each p In objWia.Properties
    If p.Name = "Orientation" Then
        orientation = p.Value
        Exit For
    End If
Next
Set objWia = Nothing

' --- 用紙設定表示 ---
Me.ProgressLabel.Caption = "用紙設定中..."
Me.ProgressBar.width = Me.ProgressBarBackground.width * 0.5
Me.Repaint
DoEvents

' --- 用紙サイズと方向設定 ---
Dim pageWidth As Double, pageHeight As Double
Dim scaleFactor As Double, leftOffset As Double, topOffset As Double
Dim isPortrait As Boolean
isPortrait = (orientation = 6 Or orientation = 8)
If isPortrait Then
    pageWidth = Application.CentimetersToPoints(21)
    pageHeight = Application.CentimetersToPoints(29.7)
Else
    pageWidth = Application.CentimetersToPoints(29.7)
    pageHeight = Application.CentimetersToPoints(21)
End If

With ws.PageSetup
    .LeftHeader = "": .CenterHeader = "": .RightHeader = ""
    .LeftFooter = "": .CenterFooter = "": .RightFooter = ""
    .LeftMargin = Application.CentimetersToPoints(1) ' 例: 左マージンを1cmに設定
    .RightMargin = Application.CentimetersToPoints(0)
    .TopMargin = Application.CentimetersToPoints(0)
    .BottomMargin = Application.CentimetersToPoints(0)
    .PaperSize = xlPaperA4
    .orientation = IIf(isPortrait, xlPortrait, xlLandscape)
    .Zoom = False
    .CenterHorizontally = False
    .CenterVertically = False
    .FitToPagesWide = 1
    .FitToPagesTall = 1
End With

' --- 画像挿入表示 ---
Me.ProgressLabel.Caption = "画像挿入中..."
Me.ProgressBar.width = Me.ProgressBarBackground.width * 0.8
Me.Repaint
DoEvents

' --- 画像挿入とサイズ調整 ---
Dim pic As Object
Set pic = ws.Pictures.Insert(imagePath)
Dim originalWidth As Double, originalHeight As Double
originalWidth = pic.width
originalHeight = pic.height

' 画像の向きに合わせてサイズを入れ替える
If isPortrait Then
    Dim temp As Double
    temp = originalWidth
    originalWidth = originalHeight
    originalHeight = temp
End If

If pageWidth / pageHeight < originalWidth / originalHeight Then
    scaleFactor = pageWidth / originalWidth * 0.95
Else
    scaleFactor = pageHeight / originalHeight * 0.95
End If

' マージンで調整するため、画像の位置は一番左に設定
pic.left = Application.CentimetersToPoints(0)
pic.top = (pageHeight - (originalHeight * scaleFactor)) / 2

pic.width = originalWidth * scaleFactor
pic.height = originalHeight * scaleFactor


' --- 完了表示 ---
Me.ProgressBar.width = Me.ProgressBarBackground.width
Dim elapsed As Double
elapsed = Timer - StartTime
Me.ProgressLabel.Caption = "処理完了！ 経過時間: " & Format(elapsed / 86400, "nn:ss")
Me.Repaint
DoEvents

' 最終的にプログレスバーを少し表示してから非表示にする場合
Application.Wait Now + TimeValue("00:00:02")
Me.ProgressBarBackground.Visible = False
Me.ProgressBar.Visible = False
Me.ProgressLabel.Visible = False

Dim ConfirmResult As VbMsgBoxResult ' または Dim ConfirmResult As Integer
ConfirmResult = MsgBox("画像の印刷準備が完了しました: " & displayedFileName & vbCrLf & "このまま印刷しますか？", vbYesNo + vbQuestion, "印刷確認")
If ConfirmResult = vbYes Then
    ws.PrintOut Copies:=1
End If
End Sub

' 指定フォルダ内の画像ファイルを管理する（100件を超えた場合、古い順に削除）
Private Sub ManageImageFiles(folderPath As String, deleteEnabled As Boolean)
Dim FSO As Object
Dim Folder As Object
Dim File As Object
Dim tempFileList As Collection
Dim imageFileCount As Long
Dim fileArray() As Variant
Dim i As Long

Set FSO = CreateObject("Scripting.FileSystemObject")
Set Folder = FSO.GetFolder(folderPath)
Set tempFileList = New Collection

imageFileCount = 0

' フォルダ内の画像ファイルを収集
For Each File In Folder.Files
  If IsImageFile(File.Name) Then
      imageFileCount = imageFileCount + 1
      tempFileList.Add Array(File.path, File.DateLastModified) ' ファイルパスと更新日時を格納
  End If
Next File

' ファイル数が100件を超えた場合、チェックボックスがTrueなら削除
If imageFileCount > 100 Then
  If Me.CheckBoxDelete.Value = True Then
      ' コレクションを配列に変換
      ReDim fileArray(1 To tempFileList.count, 1 To 2)
      For i = 1 To tempFileList.count
          fileArray(i, 1) = tempFileList(i)(0)
          fileArray(i, 2) = tempFileList(i)(1)
      Next i

      ' 配列を更新日時で昇順ソート
      Call SortArray(fileArray, tempFileList.count)

      ' 古いファイルを削除
      For i = 1 To imageFileCount - 100
          On Error Resume Next
          FSO.DeleteFile fileArray(i, 1)
          If Err.Number = 0 Then
              Debug.Print "削除: " & fileArray(i, 1)
          Else
              Debug.Print "削除失敗: " & fileArray(i, 1)
          End If
          On Error GoTo 0
      Next i

'      MsgBox "古い画像ファイルを " & (imageFileCount - 100) & " 件削除しました。", vbInformation
'  Else
'      MsgBox "画像ファイルが 100 件を超えていますが、削除は無効化されています。", vbInformation
  End If
Else
'  MsgBox "画像ファイルは 100 件を超えていません。", vbInformation
End If
End Sub

' 配列を作成日時でソートする関数（バブルソートを改良）
Private Sub SortArray(arr As Variant, itemCount As Long)
Dim i As Long, j As Long
Dim TempPath As Variant, tempDate As Date

For i = 1 To itemCount - 1
  For j = 1 To itemCount - i
      ' 日付を昇順で並び替える（古いものが先になる）
      If arr(j, 2) > arr(j + 1, 2) Then
          ' ファイルパスを交換
          TempPath = arr(j, 1)
          arr(j, 1) = arr(j + 1, 1)
          arr(j + 1, 1) = TempPath

          ' 作成日時を交換
          tempDate = arr(j, 2)
          arr(j, 2) = arr(j + 1, 2)
          arr(j + 1, 2) = tempDate
      End If
  Next j
Next i
End Sub

' プログレスバーを初期化
Public Sub InitializeProgressBar(maxValue As Long, form As Object)
With form.ProgressBar
    .width = 0 ' プログレスバーの幅をリセット
End With
form.ProgressLabel.Caption = "0 / " & maxValue
DoEvents
End Sub

' プログレスバーを更新
Public Sub UpdateProgressBar(currentValue As Long, maxValue As Long, form As Object)
Dim progress As Double
progress = currentValue / maxValue ' 進捗割合
With form.ProgressBar
    .width = form.ProgressBarBackground.width * progress ' 幅を更新
End With
form.ProgressLabel.Caption = currentValue & " / " & maxValue
DoEvents
End Sub

' InputBoxを使用して都度入力し、削除中はプログレス表示（修正版）
Private Sub ManageImageFiles_WithInput(folderPath As String)
Dim FSO As Object
Dim Folder As Object
Dim File As Object
Dim tempFileList As Collection
Dim imageFileCount As Long
Dim fileArray() As Variant
Dim i As Long
Dim deleteFiles As Long
Dim inputValue As String
Dim deletedCount As Long
Dim failedCount As Long
Dim failedFiles As String
Dim progress As Double

Set FSO = CreateObject("Scripting.FileSystemObject")
Set Folder = FSO.GetFolder(folderPath)
Set tempFileList = New Collection

imageFileCount = 0

' フォルダ内の画像ファイルを収集
For Each File In Folder.Files
    If IsImageFile(File.Name) Then
        imageFileCount = imageFileCount + 1
        tempFileList.Add Array(File.path, File.DateLastModified)
    End If
Next File

' 削除するファイル数を入力
inputValue = InputBox("削除する画像ファイルの枚数を入力してください:" & vbCrLf & _
                      "(現在: " & imageFileCount & " 件)", _
                      "削除枚数設定", "10")

' 入力値の検証
If inputValue = "" Then Exit Sub ' キャンセル
If Not IsNumeric(inputValue) Then
    MsgBox "数値を入力してください。", vbExclamation
    Exit Sub
End If

deleteFiles = CLng(inputValue)
If deleteFiles <= 0 Then
    MsgBox "正の数値を入力してください。", vbExclamation
    Exit Sub
End If

' 削除数が存在数を超えた場合は全削除
If deleteFiles > imageFileCount Then deleteFiles = imageFileCount

If deleteFiles > 0 Then
    ' 確認
    Dim ConfirmResult As VbMsgBoxResult
    ConfirmResult = MsgBox("古い画像ファイルを " & deleteFiles & " 件削除しますか？", _
                          vbYesNo + vbQuestion, "ファイル削除確認")
    
    If ConfirmResult = vbYes Then
        ' プログレスバーを表示・初期化
        Me.ProgressBarBackground.Visible = True
        Me.ProgressBar.Visible = True
        Me.ProgressLabel.Visible = True
        Me.ProgressBar.width = 0
        Me.ProgressLabel.Caption = "0 / " & deleteFiles & " 削除中..."
        DoEvents
        
        ' コレクションを配列に変換
        ReDim fileArray(1 To tempFileList.count, 1 To 2)
        For i = 1 To tempFileList.count
            fileArray(i, 1) = tempFileList(i)(0)
            fileArray(i, 2) = tempFileList(i)(1)
        Next i
        
        ' 更新日時で昇順ソート（古い順）
        Call SortArray(fileArray, tempFileList.count)
        
        ' 古いファイルから削除
        deletedCount = 0
        failedCount = 0
        failedFiles = ""
        
        For i = 1 To deleteFiles
            On Error Resume Next
            
            ' 読み取り専用属性を解除
            SetAttr fileArray(i, 1), vbNormal
            
            ' ファイル削除を実行
            FSO.DeleteFile fileArray(i, 1), True ' 強制削除オプション
            
            If Err.Number = 0 Then
                deletedCount = deletedCount + 1
                Debug.Print "削除成功: " & fileArray(i, 1)
            Else
                failedCount = failedCount + 1
                failedFiles = failedFiles & vbCrLf & "・" & FSO.GetFileName(fileArray(i, 1)) & " (エラー: " & Err.Description & ")"
                Debug.Print "削除失敗: " & fileArray(i, 1) & " - " & Err.Description
            End If
            On Error GoTo 0
            
            ' プログレスバー更新
            progress = i / deleteFiles
            Me.ProgressBar.width = Me.ProgressBarBackground.width * progress
            Me.ProgressLabel.Caption = i & " / " & deleteFiles & " 処理中..."
            DoEvents
        Next i
        
        ' プログレスバー非表示
        Me.ProgressBarBackground.Visible = False
        Me.ProgressBar.Visible = False
        Me.ProgressLabel.Visible = False
        
        ' 結果メッセージ
        Dim resultMessage As String
        If deletedCount > 0 And failedCount = 0 Then
            ' 全て成功
            resultMessage = "古い画像ファイルを " & deletedCount & " 件削除しました。"
            MsgBox resultMessage, vbInformation
        ElseIf deletedCount > 0 And failedCount > 0 Then
            ' 一部成功・一部失敗
            resultMessage = "削除結果:" & vbCrLf & _
                           "成功: " & deletedCount & " 件" & vbCrLf & _
                           "失敗: " & failedCount & " 件" & vbCrLf & vbCrLf & _
                           "削除できなかったファイル:" & failedFiles
            MsgBox resultMessage, vbExclamation, "削除結果"
        ElseIf deletedCount = 0 Then
            ' 全て失敗
            resultMessage = "ファイルの削除に失敗しました。" & vbCrLf & _
                           "以下のファイルは削除できませんでした:" & failedFiles & vbCrLf & vbCrLf & _
                           "ファイルが他のアプリケーションで使用中か、" & vbCrLf & _
                           "アクセス権限に問題がある可能性があります。"
            MsgBox resultMessage, vbCritical, "削除失敗"
        End If
        
    Else
        MsgBox "削除をキャンセルしました。", vbInformation
    End If
Else
    MsgBox "削除対象はありません。", vbInformation
End If
End Sub

