' AIM検査データツール 起動(コンソールを出さずに起動し、すぐ戻る)
Option Explicit
Dim sh, fso, here
Set sh = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
here = fso.GetParentFolderName(WScript.ScriptFullName)
If Not fso.FileExists(here & "\start_app.py") Then
  MsgBox "start_app.py が見つかりません: " & here, vbCritical, "AIM検査データツール"
  WScript.Quit 1
End If
sh.CurrentDirectory = here
sh.Run "pythonw """ & here & "\start_app.py""", 0, False
