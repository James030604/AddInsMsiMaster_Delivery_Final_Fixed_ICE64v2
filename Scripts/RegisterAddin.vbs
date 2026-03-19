Option Explicit

Function GetProp(name)
    GetProp = Session.Property(name)
End Function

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

Sub RegWriteString(path, value)
    Dim sh
    Set sh = GetShell()
    sh.RegWrite path, value, "REG_SZ"
    Set sh = Nothing
End Sub

Sub RegDeleteValue(path)
    On Error Resume Next
    Dim sh
    Set sh = GetShell()
    sh.RegDelete path
    Err.Clear
    Set sh = Nothing
    On Error GoTo 0
End Sub

Function EnsureTrailingSlash(path)
    If path = "" Then
        EnsureTrailingSlash = ""
    ElseIf Right(path, 1) = "\" Then
        EnsureTrailingSlash = path
    Else
        EnsureTrailingSlash = path & "\"
    End If
End Function

Function GetFileNameOnly(path)
    On Error Resume Next
    Dim fso
    Set fso = CreateObject("Scripting.FileSystemObject")
    GetFileNameOnly = LCase(fso.GetFileName(path))
    Set fso = Nothing
    On Error GoTo 0
End Function

Function RemoveQuotes(text)
    RemoveQuotes = Replace(text, """", "")
End Function

Function ExistingValueName(index)
    If index = 0 Then
        ExistingValueName = "OPEN"
    Else
        ExistingValueName = "OPEN" & CStr(index)
    End If
End Function

Function ExcelVersionKeyExists(versionText)
    Dim root
    root = "HKCU\Software\Microsoft\Office\" & versionText & "\Excel\Options\"
    If RegReadSafe(root & "Default") <> "" Then
        ExcelVersionKeyExists = True
        Exit Function
    End If

    ' If key exists but no Default value, try common value reads as existence probe
    If RegReadSafe("HKCU\Software\Microsoft\Office\" & versionText & "\Excel\Options\OPEN") <> "" Then
        ExcelVersionKeyExists = True
        Exit Function
    End If

    ' Fallback: if Excel branch exists at all, use it
    If RegReadSafe("HKCU\Software\Microsoft\Office\" & versionText & "\Excel\Security\AccessVBOM") <> "" Then
        ExcelVersionKeyExists = True
        Exit Function
    End If

    ExcelVersionKeyExists = False
End Function

Function DetectExcelVersion()
    Dim versions, i, v
    versions = Array("19.0", "18.0", "17.0", "16.0", "15.0")

    ' Prefer MSI property if already populated
    v = Trim(GetProp("EXCEL_VERSION"))
    If v <> "" Then
        DetectExcelVersion = v
        Exit Function
    End If

    For i = 0 To UBound(versions)
        If ExcelVersionKeyExists(versions(i)) Then
            DetectExcelVersion = versions(i)
            Exit Function
        End If
    Next

    ' Most Microsoft 365 installs still use 16.0
    DetectExcelVersion = "16.0"
End Function

Sub CompactOpenValues(root)
    Dim collected(), count, i, nm, val

    ReDim collected(0)
    count = 0
    i = 0

    Do
        nm = ExistingValueName(i)
        val = RegReadSafe(root & nm)
        If val = "" Then Exit Do

        ReDim Preserve collected(count)
        collected(count) = val
        count = count + 1
        i = i + 1
    Loop

    For i = 0 To count - 1
        RegDeleteValue root & ExistingValueName(i)
    Next

    For i = 0 To count - 1
        RegWriteString root & ExistingValueName(i), collected(i)
    Next
End Sub

Sub RemoveMatchingOpenEntries(root, fileNames)
    Dim i, nm, val, baseName, j

    i = 0
    Do
        nm = ExistingValueName(i)
        val = RegReadSafe(root & nm)
        If val = "" Then Exit Do

        baseName = GetFileNameOnly(RemoveQuotes(val))

        For j = 0 To UBound(fileNames)
            If baseName = LCase(fileNames(j)) Then
                RegDeleteValue root & nm
                CompactOpenValues root
                i = -1
                Exit For
            End If
        Next

        i = i + 1
    Loop
End Sub

Sub WriteFirstFreeOpenSlot(root, regData)
    Dim i, nm, val
    i = 0
    Do
        nm = ExistingValueName(i)
        val = RegReadSafe(root & nm)
        If val = "" Then
            RegWriteString root & nm, regData
            Exit Do
        End If
        i = i + 1
    Loop
End Sub

Sub Main()
    On Error Resume Next

    Dim excelVersion, root, installFolder, startupFile, regData
    Dim removeList

    Session.Property("REGISTRYWRITEFAILED") = "0"

    excelVersion = DetectExcelVersion()
    Session.Property("EXCEL_VERSION") = excelVersion

    root = "HKCU\Software\Microsoft\Office\" & excelVersion & "\Excel\Options\"

    installFolder = EnsureTrailingSlash(GetProp("INSTALLFOLDER"))
    startupFile = GetProp("STARTUP_ADDIN_FILE")

    If installFolder = "" Or startupFile = "" Then
        Session.Property("REGISTRYWRITEFAILED") = "1"
        Exit Sub
    End If

    regData = """" & installFolder & startupFile & """"

    removeList = Array( _
        "addinmgr.xla", _
        "address assistant.xla", _
        "add-in mgr 2007-2013.xlam", _
        "business analysis collection 2007-2013.xlam", _
        "risk analysis collection 2007-2013.xlam", _
        LCase(startupFile) _
    )

    RemoveMatchingOpenEntries root, removeList
    WriteFirstFreeOpenSlot root, regData

    If Err.Number <> 0 Then
        Session.Property("REGISTRYWRITEFAILED") = "1"
        Err.Clear
    End If
End Sub

Main