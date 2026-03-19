Option Explicit

Dim folder, answer, fso
folder = Session.Property("CustomActionData")
Set fso = CreateObject("Scripting.FileSystemObject")
If Right(folder,1)="\\" Then folder = Left(folder, Len(folder)-1)
If LCase(InStr(folder, "add-ins")) = 0 Then WScript.Quit 0
answer = MsgBox("Uninstall will delete all files in this folder and its subfolders:" & vbCrLf & vbCrLf & folder & vbCrLf & vbCrLf & _
                "Click Yes to delete the folder, or No to leave it behind.", vbYesNo + vbQuestion, "Delete installation folder")
If answer = vbYes Then
  On Error Resume Next
  If fso.FolderExists(folder) Then fso.DeleteFolder folder, True
  Err.Clear
End If
