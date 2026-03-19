Option Explicit

Dim shell, fso, found, version, paths, i

Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")

found = False

' First, try Office/Excel registry keys for common versions
On Error Resume Next

Dim officeVersions
officeVersions = Array("16.0", "15.0")

For i = 0 To UBound(officeVersions)
    version = officeVersions(i)

    If Not found Then
        Dim installRoot, exePath

        installRoot = ""
        exePath = ""

        Err.Clear
        installRoot = shell.RegRead("HKLM\SOFTWARE\Microsoft\Office\" & version & "\Excel\InstallRoot\Path")
        If Err.Number = 0 Then
            exePath = installRoot & "EXCEL.EXE"
            If fso.FileExists(exePath) Then found = True
        End If

        If Not found Then
            Err.Clear
            installRoot = shell.RegRead("HKLM\SOFTWARE\WOW6432Node\Microsoft\Office\" & version & "\Excel\InstallRoot\Path")
            If Err.Number = 0 Then
                exePath = installRoot & "EXCEL.EXE"
                If fso.FileExists(exePath) Then found = True
            End If
        End If
    End If
Next

On Error GoTo 0

' Fallback: check a few common paths
If Not found Then
    paths = Array( _
        "C:\Program Files\Microsoft Office\root\Office16\EXCEL.EXE", _
        "C:\Program Files (x86)\Microsoft Office\root\Office16\EXCEL.EXE", _
        "C:\Program Files\Microsoft Office\Office16\EXCEL.EXE", _
        "C:\Program Files (x86)\Microsoft Office\Office16\EXCEL.EXE", _
        "C:\Program Files\Microsoft Office\Office15\EXCEL.EXE", _
        "C:\Program Files (x86)\Microsoft Office\Office15\EXCEL.EXE" _
    )

    For i = 0 To UBound(paths)
        If fso.FileExists(paths(i)) Then
            found = True
            Exit For
        End If
    Next
End If

If found Then
    Session.Property("EXCEL_FOUND") = "1"
Else
    Session.Property("EXCEL_FOUND") = "0"
    MsgBox "Microsoft Excel 2013 or later must be installed before this product can be installed.", vbExclamation, "Address Assistant (Licensed version) Setup"
    Err.Raise 1001, "CheckExcelInstalled", "Excel not found."
End If