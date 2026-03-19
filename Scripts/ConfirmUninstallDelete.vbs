Option Explicit

Const vbYesNo = 4
Const vbQuestion = 32
Const vbDefaultButton2 = 256
Const vbSystemModal = 4096
Const vbMsgBoxSetForeground = 65536

Dim folder, result, style

folder = Session.Property("INSTALLFOLDER")
If Len(folder) = 0 Then
  WScript.Quit 0
End If

style = vbYesNo + vbQuestion + vbDefaultButton2 + vbSystemModal + vbMsgBoxSetForeground

result = MsgBox( _
    "Uninstalling this product will delete the install folder below and all files/subfolders inside it:" & vbCrLf & vbCrLf & _
    folder & vbCrLf & vbCrLf & _
    "Do you want to continue?", _
    style, _
    "Confirm uninstall folder deletion")

If result = vbNo Then
  Err.Raise 2001, "ConfirmUninstallDelete", "User cancelled uninstall."
End If