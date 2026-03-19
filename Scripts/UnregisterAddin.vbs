Option Explicit

Function GetShell()
    Set GetShell = CreateObject("WScript.Shell")
End Function

Function RegReadSafe(path)
    On Error Resume Next
    Dim sh, v
    Set sh = GetShell()
    v = sh.RegRead(path)
    If Err.Number <> 0 Then
        RegReadSafe = ""
        Err.Clear
    Else
        RegReadSafe = v
    End If
    Set sh = Nothing
    On Error GoTo 0
End Function

Sub RegDeleteValue(path)
    On Error Resume Next
    Dim sh
    Set sh = GetShell()
    sh.RegDelete path
    Err.Clear
    Set sh = Nothing
    On Error GoTo 0
End Sub

Sub RegWriteString(path, value)
    Dim sh
    Set sh = GetShell()
    sh.RegWrite path, value, "REG_SZ"
    Set sh = Nothing
End Sub

Function ExistingValueName(index)
    If index = 0 Then
        ExistingValueName = "OPEN"
    Else
        ExistingValueName = "OPEN" & CStr(index)
    End If
End Function

Function RemoveQuotes(text)
    RemoveQuotes = Replace(text, """", "")
End Function

Function GetFileNameOnly(path)
    On Error Resume Next
    Dim fso
    Set fso = CreateObject("Scripting.FileSystemObject")
    GetFileNameOnly = LCase(fso.GetFileName(path))
    Set fso = Nothing
    On Error GoTo 0
End Function

Function ExcelVersionKeyExists(versionText)
    Dim root
    root = "HKCU\Software\Microsoft\Office\" & versionText & "\Excel\Options\"

    If RegReadSafe(root & "OPEN") <> "" Then
        ExcelVersionKeyExists = True
        Exit Function
    End If

    If RegReadSafe("HKCU\Software\Microsoft\Office\" & versionText & "\Excel\Security\AccessVBOM") <> "" Then
        ExcelVersionKeyExists = True
        Exit Function
    End If

    ExcelVersionKeyExists = False
End Function

Function DetectExcelVersion()
    Dim versions, i
    versions = Array("19.0", "18.0", "17.0", "16.0", "15.0")

    For i = 0 To UBound(versions)
        If ExcelVersionKeyExists(versions(i)) Then
            DetectExcelVersion = versions(i)
            Exit Function
        End If
    Next

    DetectExcelVersion = "16.0"
End Function

Function GetOpenValueNames(root)
    Dim shellApp, execObj, line, names(), count, parts, nm, cmd
    ReDim names(-1)
    count = 0

    cmd = "cmd /c reg query """ & Left(root, Len(root)-1) & """"
    Set shellApp = CreateObject("WScript.Shell")
    Set execObj = shellApp.Exec(cmd)

    Do While Not execObj.StdOut.AtEndOfStream
        line = Trim(execObj.StdOut.ReadLine())
        If line <> "" Then
            If InStr(line, "REG_SZ") > 0 Then
                parts = Split(line)
                If UBound(parts) >= 0 Then
                    nm = parts(0)
                    If UCase(Left(nm, 4)) = "OPEN" Then
                        count = count + 1
                        ReDim Preserve names(count - 1)
                        names(count - 1) = nm
                    End If
                End If
            End If
        End If
    Loop

    GetOpenValueNames = names
End Function

Sub CompactOpenValues(root)
    Dim names, collected(), count, i, val

    names = GetOpenValueNames(root)
    ReDim collected(-1)
    count = 0

    For i = 0 To UBound(names)
        val = RegReadSafe(root & names(i))
        If val <> "" Then
            count = count + 1
            ReDim Preserve collected(count - 1)
            collected(count - 1) = val
        End If
    Next

    For i = 0 To UBound(names)
        RegDeleteValue root & names(i)
    Next

    For i = 0 To count - 1
        RegWriteString root & ExistingValueName(i), collected(i)
    Next
End Sub

Sub RemoveMatchingOpenEntries(root, targetFileName)
    Dim names, i, val, baseName

    names = GetOpenValueNames(root)

    For i = 0 To UBound(names)
        val = RegReadSafe(root & names(i))
        baseName = GetFileNameOnly(RemoveQuotes(val))

        If baseName = LCase(targetFileName) Then
            RegDeleteValue root & names(i)
        End If
    Next

    CompactOpenValues root
End Sub

Sub Main()
    On Error Resume Next

    Dim excelVersion, root, targetFileName

    targetFileName = LCase(Session.Property("STARTUP_ADDIN_FILE"))
    If targetFileName = "" Then
        Session.Log "UnregisterAddin: STARTUP_ADDIN_FILE property is empty."
        Exit Sub
    End If

    excelVersion = DetectExcelVersion()
    root = "HKCU\Software\Microsoft\Office\" & excelVersion & "\Excel\Options\"

    Session.Log "UnregisterAddin: removing " & targetFileName & " from " & root
    RemoveMatchingOpenEntries root, targetFileName
End Sub

Main