Option Explicit

Dim service, processes, excelIsClosed

excelIsClosed = True

On Error Resume Next
Set service = GetObject("winmgmts:\\.\root\cimv2")
If Err.Number <> 0 Then
    ' If WMI is unavailable, do not block the install on that basis.
    Session.Property("EXCEL_CLOSED") = "1"
    WScript.Quit 0
End If
On Error GoTo 0

Set processes = service.ExecQuery("SELECT * FROM Win32_Process WHERE Name='EXCEL.EXE'")

If Not processes Is Nothing Then
    If processes.Count > 0 Then
        excelIsClosed = False
    End If
End If

If excelIsClosed Then
    Session.Property("EXCEL_CLOSED") = "1"
Else
    Session.Property("EXCEL_CLOSED") = "0"
    MsgBox "Installation cannot continue while Microsoft Excel is running. Please close Excel and try again.", vbExclamation, "Address Assistant (Licensed version) Setup"
    Err.Raise 1002, "CheckExcelClosed", "Excel is running."
End If