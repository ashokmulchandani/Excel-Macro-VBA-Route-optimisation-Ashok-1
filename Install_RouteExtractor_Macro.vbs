' Install_RouteExtractor_Macro.vbs
' One-time installer: imports RouteExtractor.bas into your Personal
' Macro Workbook (PERSONAL.XLSB) so the macros are available in
' every Excel workbook. Safe to run again to update the module.
Option Explicit

Dim fso, scriptDir, basPath, xl, wb, personalPath, createdExcel, w, comp, importErr
Dim silentMode
silentMode = WScript.Arguments.Named.Exists("silent")

Sub Msg(m)
    If silentMode Then
        WScript.Echo m
    Else
        MsgBox m, 64, "Install RouteExtractor"
    End If
End Sub

Sub MsgErr(m)
    If silentMode Then
        WScript.Echo m
    Else
        MsgBox m, 16, "Install RouteExtractor"
    End If
End Sub

Sub Trace(m)
    If silentMode Then WScript.Echo "[trace] " & m
    On Error Resume Next
    Dim tf, tfo
    Set tfo = CreateObject("Scripting.FileSystemObject")
    Set tf = tfo.OpenTextFile("C:\Users\ashok\AppData\Local\Temp\install_trace.log", 8, True)
    tf.WriteLine Time & " " & m
    tf.Close
End Sub

Set fso = CreateObject("Scripting.FileSystemObject")
scriptDir = fso.GetParentFolderName(WScript.ScriptFullName)
basPath = scriptDir & "\RouteExtractor.bas"
If Not fso.FileExists(basPath) Then
    MsgErr "Could not find RouteExtractor.bas next to this script." & vbCrLf & basPath
    WScript.Quit 1
End If

createdExcel = False
On Error Resume Next
Set xl = GetObject(, "Excel.Application")
If Err.Number <> 0 Then
    Err.Clear
    Set xl = CreateObject("Excel.Application")
    createdExcel = True
End If
On Error GoTo 0

If createdExcel Then
    xl.Visible = False
End If

' wait until the Excel instance answers (a dialog box may be open,
' which makes Excel reject automation calls)
Dim ready, waited, wbCount
ready = False
For waited = 1 To 240
    On Error Resume Next
    Err.Clear
    wbCount = xl.Workbooks.Count
    If Err.Number = 0 Then
        ready = True
        Exit For
    End If
    On Error GoTo 0
    WScript.Sleep 500
Next
On Error GoTo 0
If Not ready Then
    MsgErr "Excel is busy (a dialog box is probably open). Close any Excel dialog and run this script again."
    If createdExcel Then xl.Quit
    WScript.Quit 1
End If

xl.DisplayAlerts = False
Trace "Excel attached=" & (Not createdExcel)

personalPath = xl.StartupPath & "\PERSONAL.XLSB"
Trace "Personal path: " & personalPath

' find the personal workbook in any open session, else open or create it
Set wb = Nothing
For Each w In xl.Workbooks
    If LCase(w.Name) = "personal.xlsb" Then Set wb = w
Next
If wb Is Nothing Then
    If fso.FileExists(personalPath) Then
        Trace "Opening existing PERSONAL.XLSB"
        Set wb = xl.Workbooks.Open(personalPath)
    Else
        Trace "Creating new PERSONAL.XLSB"
        Set wb = xl.Workbooks.Add
        wb.SaveAs personalPath, 50   ' xlExcel12 = .xlsb format
    End If
End If
Trace "Personal workbook ready: " & wb.FullName

If wb.ReadOnly Then
    MsgErr "PERSONAL.XLSB is currently read-only (probably open elsewhere)." & vbCrLf & _
           "Close Excel and run this script again."
    If createdExcel Then xl.Quit
    WScript.Quit 1
End If

' remove ANY existing copy of the module (including auto-renamed
' duplicates like RouteExtractor1), then import the new one
Dim removedAny
On Error Resume Next
Do
    removedAny = False
    For Each comp In wb.VBProject.VBComponents
        If InStr(LCase(comp.Name), "routeextractor") > 0 Then
            Trace "Removing existing module: " & comp.Name
            Err.Clear
            wb.VBProject.VBComponents.Remove comp
            If Err.Number = 0 Then
                removedAny = True
                Exit For
            End If
        End If
    Next
Loop While removedAny

Trace "Importing RouteExtractor.bas"
Err.Clear
wb.VBProject.VBComponents.Import basPath
importErr = Err.Number

' verify exactly one module named exactly "routeextractor" now exists
Dim cnt
cnt = 0
For Each comp In wb.VBProject.VBComponents
    If LCase(comp.Name) = "routeextractor" Then cnt = cnt + 1
    If InStr(LCase(comp.Name), "routeextractor") > 0 Then Trace "Component after import: " & comp.Name
Next
If cnt <> 1 Then importErr = -2
On Error GoTo 0
Trace "Import result: " & importErr

If importErr <> 0 Then
    MsgErr "Import failed (error " & importErr & ")." & vbCrLf & vbCrLf & _
           "Please enable:" & vbCrLf & _
           "File > Options > Trust Center > Trust Center Settings > Macro Settings > " & _
           Chr(34) & "Trust access to the VBA project object model" & Chr(34) & vbCrLf & vbCrLf & _
           "Then run this script again."
    If createdExcel Then xl.Quit
    WScript.Quit 1
End If

wb.Save
Trace "Personal workbook saved"

Msg "Done! RouteExtractor macros are now in your Personal Macro Workbook." & vbCrLf & vbCrLf & _
    "How to use:" & vbCrLf & _
    "  1. Open the Inspections Data workbook" & vbCrLf & _
    "  2. Press Alt+F8 and run ExtractRouteSheet" & vbCrLf & _
    "     (run PrepAuditSheet to prep the day's audit list)"

If createdExcel Then
    On Error Resume Next
    wb.Saved = True
    wb.Close False
    xl.Quit
    On Error GoTo 0
End If
