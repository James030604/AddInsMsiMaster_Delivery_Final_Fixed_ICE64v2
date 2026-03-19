Option Explicit

Function EndsWithIgnoreCase(text, suffix)
  EndsWithIgnoreCase = (LCase(Right(text, Len(suffix))) = LCase(suffix))
End Function

Function TrimTrailingSlashes(path)
  Do While Len(path) > 0 And (Right(path, 1) = "\" Or Right(path, 1) = "/")
    path = Left(path, Len(path) - 1)
  Loop
  TrimTrailingSlashes = path
End Function

Function FolderExists(path)
  Dim fso
  Set fso = CreateObject("Scripting.FileSystemObject")
  FolderExists = fso.FolderExists(path)
End Function

Sub EnsureFolderTree(path)
  Dim fso, parts, current, i
  Set fso = CreateObject("Scripting.FileSystemObject")

  path = Replace(path, "/", "\")
  path = TrimTrailingSlashes(path)

  If Len(path) = 0 Then Exit Sub

  If Mid(path, 2, 1) = ":" Then
    current = Left(path, 3)   ' e.g. D:\
    parts = Split(Mid(path, 4), "\")
  Else
    current = ""
    parts = Split(path, "\")
  End If

  For i = 0 To UBound(parts)
    If Len(parts(i)) > 0 Then
      If Right(current, 1) <> "\" Then current = current & "\"
      current = current & parts(i)
      If Not fso.FolderExists(current) Then
        fso.CreateFolder current
      End If
    End If
  Next
End Sub

Function CanWriteToFolder(path)
  On Error Resume Next

  Dim fso, tf, testFile
  Set fso = CreateObject("Scripting.FileSystemObject")

  testFile = path & "\_msi_write_test.tmp"
  Set tf = fso.CreateTextFile(testFile, True)
  tf.WriteLine "ok"
  tf.Close

  If fso.FileExists(testFile) Then
    fso.DeleteFile testFile, True
  End If

  CanWriteToFolder = (Err.Number = 0)
  Err.Clear
End Function

Dim folder, result
folder = Session.Property("INSTALLFOLDER")
folder = Replace(folder, "/", "\")
folder = TrimTrailingSlashes(folder)

If Not EndsWithIgnoreCase(folder, "\Add-ins") Then
  folder = folder & "\Add-ins"
End If

Session.Property("INSTALLFOLDER") = folder & "\"

If Not FolderExists(folder) Then
  result = MsgBox( _
      "The folder '" & folder & "' does not exist." & vbCrLf & vbCrLf & _
      "Click Yes to create it, or No to return to the previous dialog.", _
      vbYesNo + vbQuestion, _
      "Create Add-ins folder")

  If result = vbYes Then
    On Error Resume Next
    EnsureFolderTree folder
    If Err.Number <> 0 Then
      Session.Property("INSTALLFOLDER_OK") = "0"
      MsgBox "The Add-ins folder could not be created.", vbCritical, "Installation cannot continue"
      Err.Raise 1001, "NormalizeInstallFolder", "Could not create folder tree."
    End If
    On Error GoTo 0
  Else
    Session.Property("INSTALLFOLDER_OK") = "0"
    Err.Raise 1002, "NormalizeInstallFolder", "User cancelled folder creation."
  End If
End If

If CanWriteToFolder(folder) Then
  Session.Property("INSTALLFOLDER_OK") = "1"
Else
  Session.Property("INSTALLFOLDER_OK") = "0"
  MsgBox "You do not have write access to '" & folder & "'. Installation cannot continue.", vbCritical, "Installation cannot continue"
  Err.Raise 1003, "NormalizeInstallFolder", "Folder is not writable."
End If