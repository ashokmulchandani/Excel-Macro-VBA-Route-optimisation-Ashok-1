Attribute VB_Name = "RouteExtractor"
Option Explicit

'===============================================================
' RouteExtractor v4 - DOWNER inspections daily route extractor
'
' Numbered entry macros (M1-M8, the sequence of a normal day;
'   M1_ExtractRouteSheet  -> builds the route sheet (prompts)
'   2_SortByDistance     -> sorts the pasted Gemini list by distance
'   M3_AddSORDetails      -> SOR Code/Trade/Rate (confident matches)
'   M4_AggressiveSORSearch-> best-guess codes in Aggressive SOR column
'   M5_DecodeSORColumn    -> decodes SOR Code + Aggressive SOR columns
'   6_LogGeminiSummary   -> appends the Gemini Suburb_Summary log
'   7_BuildSMS           -> WhatsApp click-to-send + SMS Text column
'   8_PrepAuditSheet     -> audit-list prep (audit days)
' Core routines (no dialogs, callable with parameters):
'   ExtractRouteCore, AddSORCore, AggressiveSORCore, DecodeSORCore,
'   LogGeminiCore, BuildSMSCore, PrepSheet
'
' v4 output columns (match the Rev3 Gemini export 1:1, so the
' sorted Gemini list can be pasted straight over columns A-L):
'   Rank | Order Number | Response Type | Address | Building Suburb |
'   Region / Corridor | Est. Driving Distance (km) |
'   Approx. Distance from Previous Stop | Est. Drive Time |
'   Straight-Line Distance (km) | Status | Task Title / Work Description
' then the computed extras:
'   Unit | Name | Phone | Address (Maps) | Inspect & Report | APPOINTMENT
' (Address (Maps) is a second copy of the address with its own Google
'  Maps link - the Gemini paste overwrites column D, this one survives)
'
' Distances G/H/I/J are left blank - paste the Gemini export
' (Paste > Values) over A1:L<last> after running Gemini.
' Address links to Google Maps, Phone is click-to-call,
' duplicate addresses are highlighted red.
'===============================================================

Public Sub M1_ExtractRouteSheet()
    Dim wb As Workbook
    Set wb = GetDataWorkbook()
    If wb Is Nothing Then Exit Sub

    Dim sheetName As String
    sheetName = InputBox("Output sheet name (e.g. 131226ROUTE):", _
                         "Route extractor", Format(Date, "ddmmyy") & "ROUTE")
    If StrPtr(sheetName) = 0 Then Exit Sub          ' Cancel pressed
    sheetName = MakeValidSheetName(Trim$(sheetName))
    If Len(sheetName) = 0 Then Exit Sub

    Dim region As String
    region = InputBox("Region filter (Macarthur / Inner City / Illawarra / ALL):", _
                      "Route extractor", "Macarthur")
    If StrPtr(region) = 0 Then Exit Sub
    region = Trim$(region)
    If Len(region) = 0 Then region = "Macarthur"

    Dim completedOnly As Boolean
    completedOnly = (MsgBox("Include COMPLETED status only?" & vbCrLf & _
                            "Yes = Completed only" & vbCrLf & _
                            "No  = all statuses", _
                            vbYesNo + vbQuestion, "Route extractor") = vbYes)

    Dim unassignedOnly As Boolean
    unassignedOnly = (MsgBox("Only UNASSIGNED jobs (Supervisor Name = NA)?" & vbCrLf & _
                             "Yes = your pool only" & vbCrLf & _
                             "No  = include jobs already taken by other supervisors", _
                             vbYesNo + vbQuestion, "Route extractor") = vbYes)

    If ExtractRouteCore(wb, sheetName, region, completedOnly, False, "", False, unassignedOnly) Then
        If MsgBox("Sheet """ & sheetName & """ is ready." & vbCrLf & vbCrLf & _
                  "Next: run the jobs through Gemini, then paste the sorted" & vbCrLf & _
                  "list back over A1:L on this sheet (Paste > Values)." & vbCrLf & vbCrLf & _
                  "Save the workbook now?", _
                  vbYesNo + vbQuestion, "Route extractor") = vbYes Then
            wb.Save
        End If
    End If
End Sub

Private Function ExtractRouteCore(ByVal wb As Workbook, ByVal sheetName As String, _
                              ByVal region As String, ByVal completedOnly As Boolean, _
                              Optional ByVal quiet As Boolean = False, _
                              Optional ByVal startAddr As String = "", _
                              Optional ByVal chainMode As Boolean = False, _
                              Optional ByVal unassignedOnly As Boolean = False) As Boolean
    On Error GoTo fail
    TraceLog "ExtractRouteCore start: sheet=" & sheetName & " region=" & region & " completedOnly=" & completedOnly & " start=" & startAddr
    Application.ScreenUpdating = False
    ExtractRouteCore = False

    Dim wsSrc As Worksheet
    Set wsSrc = FindSourceSheet(wb)
    If wsSrc Is Nothing Then
        WarnOrRaise quiet, "Sheet ""DATA - don't touch"" not found in workbook """ & wb.Name & """.", "Route extractor"
        GoTo cleanup
    End If

    Dim cOrder As Long, cStatus As Long, cAddr As Long, cSuburb As Long, cTitle As Long, cRegion As Long, cResp As Long
    cOrder = FindCol(wsSrc, "Order_Number")
    cStatus = FindCol(wsSrc, "Status")
    cAddr = FindCol(wsSrc, "Address")
    cSuburb = FindCol(wsSrc, "Building Suburb")
    cTitle = FindCol(wsSrc, "Task Title")
    cRegion = FindCol(wsSrc, "Region")
    cResp = FindCol(wsSrc, "Response Type")
    Dim cSup As Long
    cSup = FindCol(wsSrc, "Supervisor Name")
    If cOrder = 0 Or cAddr = 0 Or cSuburb = 0 Or cTitle = 0 Then
        WarnOrRaise quiet, "Required columns not found in row 1 of """ & wsSrc.Name & """:" & vbCrLf & _
                   "Order_Number / Address / Building Suburb / Task Title", "Route extractor"
        GoTo cleanup
    End If
    If cRegion = 0 Or cStatus = 0 Then
        WarnOrRaise quiet, "Region or Status column not found in row 1 of """ & wsSrc.Name & """.", "Route extractor"
        GoTo cleanup
    End If

    Dim lastRow As Long, lastCol As Long
    lastRow = wsSrc.Cells(wsSrc.Rows.Count, cOrder).End(xlUp).Row
    If lastRow < 2 Then
        WarnOrRaise quiet, "No data rows found.", "Route extractor"
        GoTo cleanup
    End If
    lastCol = wsSrc.Cells(1, wsSrc.Columns.Count).End(xlToLeft).Column

    ' --- read everything into memory in one call (fast) ---
    Dim data As Variant
    data = wsSrc.Range(wsSrc.Cells(1, 1), wsSrc.Cells(lastRow, lastCol)).Value2
    TraceLog "data array read OK"

    ' --- first pass: count matching rows ---
    Dim i As Long, n As Long
    Dim ordNo As String, reg As String, st As String
    For i = 2 To lastRow
        ordNo = SafeStr(data(i, cOrder))
        If Len(ordNo) > 0 And StrComp(ordNo, "NA", vbTextCompare) <> 0 And StrComp(ordNo, "0", vbTextCompare) <> 0 Then
            reg = SafeStr(data(i, cRegion))
            st = SafeStr(data(i, cStatus))
            If StrComp(region, "ALL", vbTextCompare) = 0 Or InStr(1, reg, region, vbTextCompare) > 0 Then
                If Not completedOnly Or StrComp(st, "Completed", vbTextCompare) = 0 Then
                    If Not unassignedOnly Or cSup = 0 Or Len(SafeStr(data(i, cSup))) = 0 Or StrComp(SafeStr(data(i, cSup)), "NA", vbTextCompare) = 0 Then
                        n = n + 1
                    End If
                End If
            End If
        End If
    Next i
    If n = 0 Then
        WarnOrRaise quiet, "No rows matched region """ & region & """ and the status filter." & vbCrLf & _
                   "Try ALL as the region, or answer No to the status question.", "Route extractor"
        GoTo cleanup
    End If
    TraceLog "pass1 done, matched=" & n

    ' --- second pass: build output array ----------------------------
    ' cols 1-20 = final output, 21-24 = sort keys (suburb, street, num, unit)
    Dim out() As Variant
    ReDim out(1 To n, 1 To 24)
    Dim r As Long
    Dim streetName As String, streetNum As Double, unitKey As String
    Dim addrS As String, titleS As String, phoneS As String
    r = 0
    For i = 2 To lastRow
        ordNo = SafeStr(data(i, cOrder))
        If Len(ordNo) > 0 And StrComp(ordNo, "NA", vbTextCompare) <> 0 And StrComp(ordNo, "0", vbTextCompare) <> 0 Then
            reg = SafeStr(data(i, cRegion))
            st = SafeStr(data(i, cStatus))
            If (StrComp(region, "ALL", vbTextCompare) = 0 Or InStr(1, reg, region, vbTextCompare) > 0) And _
               (Not completedOnly Or StrComp(st, "Completed", vbTextCompare) = 0) And _
               (Not unassignedOnly Or cSup = 0 Or Len(SafeStr(data(i, cSup))) = 0 Or StrComp(SafeStr(data(i, cSup)), "NA", vbTextCompare) = 0) Then
                r = r + 1
                addrS = SafeStr(data(i, cAddr))
                titleS = SafeStr(data(i, cTitle))
                phoneS = ExtractPhone(titleS)
                ParseAddress addrS, streetName, streetNum, unitKey
                out(r, 1) = r                                  ' rank (Gemini paste overwrites with its rank)
                out(r, 2) = ordNo                              ' order number (text)
                If cResp > 0 Then
                    out(r, 3) = SafeStr(data(i, cResp))        ' response type (10D / 5D / 18D-A ...)
                Else
                    out(r, 3) = vbNullString
                End If
                out(r, 4) = addrS                              ' address (hyperlink added later)
                out(r, 5) = SafeStr(data(i, cSuburb))
                out(r, 6) = SafeStr(data(i, cRegion))          ' region / corridor
                out(r, 7) = vbNullString                       ' est. driving distance (km) - Gemini paste
                out(r, 8) = vbNullString                       ' approx. distance from previous stop - Gemini paste
                out(r, 9) = vbNullString                       ' est. drive time - Gemini paste
                out(r, 10) = vbNullString                      ' straight-line distance (km) - Gemini paste
                out(r, 11) = st                                ' status
                out(r, 12) = titleS                            ' task title / work description
                Dim lhOrd As String
                lhOrd = ordNo
                If IsNumeric(lhOrd) Then
                    Do While Len(lhOrd) < 8
                        lhOrd = "0" & lhOrd
                    Loop
                End If
                out(r, 13) = lhOrd & " RAPMLHPWI"               ' Lighthouse file name (next to L)
                out(r, 14) = ExtractUnit(addrS)                ' unit
                out(r, 15) = vbNullString                      ' STATUS - manual (yellow column)
                out(r, 16) = vbNullString                      ' appointment - manual (yellow column)
                out(r, 17) = ExtractName(titleS, phoneS)       ' name (best effort)
                out(r, 18) = phoneS                            ' phone (hyperlink added later)
                out(r, 19) = addrS                             ' address copy - own Maps link, survives the Gemini paste
                out(r, 20) = HasIR(titleS)                     ' Inspect & Report / PAS flag
                out(r, 21) = SafeStr(data(i, cSuburb))
                out(r, 22) = streetName
                out(r, 23) = streetNum
                out(r, 24) = unitKey
            End If
        End If
    Next i
    TraceLog "pass2 done, rows built=" & r

    ' --- create / refresh the output sheet ---
    Dim wsOut As Worksheet
    On Error Resume Next
    Application.DisplayAlerts = False
    wb.Worksheets(sheetName).Delete
    Application.DisplayAlerts = True
    On Error GoTo fail
    Set wsOut = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    wsOut.Name = sheetName

    wsOut.Range("A1:T1").Value = Array("Rank", "Order Number", "Response Type", "Address", "Building Suburb", _
                                       "Region / Corridor", "Est. Driving Distance (km)", _
                                       "Approx. Distance from Previous Stop", "Est. Drive Time", _
                                       "Straight-Line Distance (km)", "Status", "Task Title / Work Description", _
                                       "Lighthouse", "Unit", "STATUS", "APPOINTMENT", "Name", "Phone", _
                                       "Address (Maps)", "Inspect & Report")
    wsOut.Range("A2").Resize(n, 24).Value = out
    TraceLog "array written"

    ' Force order numbers, response types, units and phones to TEXT
    ' (array writes coerce numeric-looking strings, which would drop
    ' leading zeros).
    Dim k As Long
    For k = 1 To n
        wsOut.Cells(k + 1, 2).Value = "'" & out(k, 2)
        wsOut.Cells(k + 1, 3).Value = "'" & out(k, 3)
        wsOut.Cells(k + 1, 14).Value = "'" & out(k, 14)
        wsOut.Cells(k + 1, 18).Value = "'" & out(k, 18)
    Next k

    ' --- sort: suburb, street, street number, unit, order number ---
    With wsOut.Sort
        .SortFields.Clear
        .SortFields.Add2 Key:=wsOut.Range("U2:U" & n + 1), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        .SortFields.Add2 Key:=wsOut.Range("V2:V" & n + 1), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        .SortFields.Add2 Key:=wsOut.Range("W2:W" & n + 1), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        .SortFields.Add2 Key:=wsOut.Range("X2:X" & n + 1), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        .SortFields.Add2 Key:=wsOut.Range("B2:B" & n + 1), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        .SetRange wsOut.Range("A1:X" & n + 1)
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .Apply
    End With
    TraceLog "sort done"

    ' --- hyperlinks: address (D), address copy (R), phone (Q) ---
    Dim iu As Long, uLink As String, pLink As String, phoneClean As String
    For iu = 1 To n
        uLink = "https://www.google.com/maps/search/?api=1&query=" & _
                Application.WorksheetFunction.EncodeURL( _
                    SafeStr(wsOut.Cells(iu + 1, 4).Value2) & ", " & _
                    SafeStr(wsOut.Cells(iu + 1, 5).Value2) & " NSW Australia")
        wsOut.Cells(iu + 1, 4).Formula = "=HYPERLINK(""" & uLink & """,""" & _
                    Replace(SafeStr(wsOut.Cells(iu + 1, 4).Value2), """", "") & """)"
        ' the copy keeps its link even after the Gemini paste overwrites column D
        wsOut.Cells(iu + 1, 19).Formula = "=HYPERLINK(""" & uLink & """,""" & _
                    Replace(SafeStr(wsOut.Cells(iu + 1, 19).Value2), """", "") & """)"
        phoneClean = Replace(SafeStr(wsOut.Cells(iu + 1, 18).Value2), " ", "")
        If Len(phoneClean) > 0 Then
            pLink = "tel:" & phoneClean
            wsOut.Cells(iu + 1, 18).Formula = "=HYPERLINK(""" & pLink & """,""" & _
                        SafeStr(wsOut.Cells(iu + 1, 18).Value2) & """)"
        End If
    Next iu
    TraceLog "hyperlinks done"

    ' --- rank numbers, then drop helper columns ---
    For i = 2 To n + 1
        wsOut.Cells(i, 1).Value = i - 1
    Next i
    wsOut.Range("U:X").EntireColumn.Delete

    ' --- formatting (colours match the reference route sheet) ---
    With wsOut.Range("A1:F1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(44, 94, 138)
        .HorizontalAlignment = xlCenter
    End With
    With wsOut.Range("G1:J1")
        .Font.Bold = True
        .Interior.Color = RGB(44, 94, 138)
        .HorizontalAlignment = xlCenter
    End With
    With wsOut.Range("K1:N1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 121)
        .HorizontalAlignment = xlCenter
    End With
    With wsOut.Range("O1:P1")
        .Font.Bold = True
        .Interior.Color = RGB(255, 255, 0)
        .HorizontalAlignment = xlCenter
    End With
    With wsOut.Range("Q1:T1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 121)
        .HorizontalAlignment = xlCenter
    End With
    With wsOut.Range("A1:T" & n + 1)
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
    End With
    wsOut.Columns("A").ColumnWidth = 6.5
    wsOut.Columns("B").ColumnWidth = 13
    wsOut.Columns("C").ColumnWidth = 13
    wsOut.Columns("D").ColumnWidth = 30
    wsOut.Columns("E").ColumnWidth = 18
    wsOut.Columns("F").ColumnWidth = 18
    wsOut.Columns("G").ColumnWidth = 12
    wsOut.Columns("H").ColumnWidth = 14
    wsOut.Columns("I").ColumnWidth = 11
    wsOut.Columns("J").ColumnWidth = 12
    wsOut.Columns("K").ColumnWidth = 11
    wsOut.Columns("L").ColumnWidth = 60
    wsOut.Columns("M").ColumnWidth = 22
    wsOut.Columns("N").ColumnWidth = 9
    wsOut.Columns("O").ColumnWidth = 10
    wsOut.Columns("P").ColumnWidth = 14
    wsOut.Columns("Q").ColumnWidth = 18
    wsOut.Columns("R").ColumnWidth = 14
    wsOut.Columns("S").ColumnWidth = 30
    wsOut.Columns("T").ColumnWidth = 12
    wsOut.Range("A2:T" & n + 1).VerticalAlignment = xlTop
    wsOut.Range("L2:L" & n + 1).WrapText = True
    wsOut.Range("D2:D" & n + 1).WrapText = True
    wsOut.Range("S2:S" & n + 1).WrapText = True

    ' --- colour each street's address cells with a unique cycling colour ---
    Dim streetDict As Object
    Set streetDict = CreateObject("Scripting.Dictionary")
    Dim stColours(1 To 10) As Long
    stColours(1) = RGB(198, 239, 206)
    stColours(2) = RGB(189, 215, 238)
    stColours(3) = RGB(255, 235, 156)
    stColours(4) = RGB(252, 213, 180)
    stColours(5) = RGB(217, 206, 241)
    stColours(6) = RGB(255, 199, 206)
    stColours(7) = RGB(189, 238, 238)
    stColours(8) = RGB(226, 239, 218)
    stColours(9) = RGB(242, 220, 219)
    stColours(10) = RGB(227, 227, 227)
    Dim streetIdx As Long
    streetIdx = 0
    Dim si As Long
    Dim addrS2 As String, streetS2 As String, numD2 As Double, unitK2 As String
    For si = 1 To n
        addrS2 = SafeStr(wsOut.Cells(si + 1, 4).Value2)
        ParseAddress addrS2, streetS2, numD2, unitK2
        If Len(streetS2) = 0 Then streetS2 = "OTHER"
        If Not streetDict.Exists(streetS2) Then
            streetIdx = streetIdx + 1
            If streetIdx > 10 Then streetIdx = 1
            streetDict.Add streetS2, streetIdx
        End If
        wsOut.Cells(si + 1, 4).Interior.Color = stColours(streetDict.Item(streetS2))
        wsOut.Cells(si + 1, 19).Interior.Color = stColours(streetDict.Item(streetS2))
    Next si
    TraceLog "street colours done"

    ' duplicate addresses highlighted red - applied to the Address (Maps)
    ' column (R) so the Gemini paste over A:L can never wipe it out
    Dim dupRng As Range
    Set dupRng = wsOut.Range("S2:S" & n + 1)
    dupRng.FormatConditions.AddUniqueValues
    dupRng.FormatConditions(1).SetFirstPriority
    dupRng.FormatConditions(1).DupeUnique = xlDuplicate
    dupRng.FormatConditions(1).Font.Color = RGB(192, 0, 0)
    dupRng.FormatConditions(1).Interior.Color = RGB(255, 199, 206)
    dupRng.FormatConditions(1).StopIfTrue = False

    wsOut.Range("A1:T1").AutoFilter
    On Error Resume Next
    wsOut.Activate
    wsOut.Range("A2").Select
    ActiveWindow.FreezePanes = True
    wsOut.Range("A1").Select
    On Error GoTo fail
    TraceLog "formatting done, extraction complete"

    If Not quiet Then
        MsgBox "Done! Created sheet """ & sheetName & """ with " & n & " rows." & vbCrLf & _
               "Run the jobs through Gemini, then paste the sorted list back" & vbCrLf & _
               "over A1:L on this sheet (Paste > Values). Distances and times" & vbCrLf & _
               "come from the Gemini paste." & vbCrLf & vbCrLf & _
               "Then run M3_AddSORDetails for the SOR codes, and fill APPOINTMENT.", _
               vbInformation, "Route extractor"
    End If
    ExtractRouteCore = True

cleanup:
    Application.ScreenUpdating = True
    Exit Function
fail:
    Application.ScreenUpdating = True
    TraceLog "FAIL: " & Err.Number & " " & Err.Description & " (line " & Erl & ")"
    If quiet Then
        Err.Raise Err.Number, "RouteExtractor", Err.Description
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "Route extractor"
    End If
    ExtractRouteCore = False
End Function

'===============================================================
' AutoRoute - distance ordering and distance columns.
' chainMode = True  -> driving chain suburb by suburb (v2 style)
' chainMode = False -> closest-to-farthest list (Gemini style)
' If a Gemini_Export_*.xlsx exists next to the workbook, its
' Google-quality distances/drive times are imported and used.
'===============================================================


' Loads the newest Gemini_*.xlsx from the given folder. Headers are
' located by name so different Gemini layouts still work.
' Returns a Dictionary: order number -> Array(rank, driving km from
' start, distance from previous stop, drive time, straight-line km)

' Geocodes an address via free OpenStreetMap Nominatim (max 1 request
' per second). Results are cached in the hidden sheet "_GEO_CACHE" of
' the data workbook so daily re-runs skip already-known addresses.

' Approximate driving distance in km via the free OSRM routing server.
' Falls back to straight-line (haversine) km when the request fails.
' Also returns the driving duration in seconds via durSec.

' Straight-line distance between two GPS points, in km.

' Simple HTTP GET with timeouts; returns "" on any failure.

'===============================================================
' v3 extraction helpers
'===============================================================

' "31/9-15 BALMORAL ST" -> "31", "UNITS 21-24/17-19 OSULLIVAN RD" ->
' "UNITS 21-24", "F/210 CLEVELAND ST" -> "F", no unit -> ""
Private Function ExtractUnit(ByVal addr As String) As String
    Dim re As Object, m As Object
    Set re = CreateObject("VBScript.RegExp")
    re.IgnoreCase = True
    re.Pattern = "^\s*([^/]+)/(\d+(-\d+)?[A-Za-z]?)\s+"
    Set m = re.Execute(addr)
    If m.Count > 0 Then
        ExtractUnit = Trim$(m(0).SubMatches(0))
    Else
        ExtractUnit = ""
    End If
End Function

' First mobile/landline number starting with 02 or 04, e.g.
' "Tnt Brett 0455467011 called..." -> "0455467011"
Private Function ExtractPhone(ByVal title As String) As String
    Dim re As Object, m As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "0[24][\d\s\-]{7,11}"
    Set m = re.Execute(title)
    If m.Count > 0 Then
        ExtractPhone = m(0).Value
        ' trim trailing spaces/dashes (e.g. "0404451608 -" -> "0404451608")
        re.Pattern = "[\s\-]+$"
        ExtractPhone = re.Replace(ExtractPhone, "")
    Else
        ExtractPhone = ""
    End If
End Function

' Best-effort name from the job description (free text, ~85-90%
' accurate). Uses: "Tenant <Name>...", "TNT <Name>...",
' "<CAPS NAME> - Mobile:", or the words right before the phone.
Private Function ExtractName(ByVal title As String, ByVal phone As String) As String
    ' NOTE: IgnoreCase is OFF - VBScript applies it to character
    ' classes too, which breaks the capital-letter name detection.
    ' Keywords are written case-explicit instead.
    Dim re As Object, m As Object
    Set re = CreateObject("VBScript.RegExp")
    re.IgnoreCase = False
    Dim t As String
    t = title

    ' strip common noise prefixes
    re.Pattern = "^\s*([Rr][Ee][Cc][Aa][Ll][Ll]\s+[Ww][Oo]-?\S+|[Cc][Ss][Oo]|[Mm][Hh][Rr]|[Mm]y\s*[Hh]ousing|[Ii][Nn][Tt][Ee][Rr][Nn][Aa][Ll][^A-Za-z]*|[Ee][Xx][Tt][Ee][Rr][Nn][Aa][Ll][^A-Za-z]*)[:\- ]*"
    t = re.Replace(t, "")

    ' 1) Tenant <Name> ...
    re.Pattern = "[Tt]enant\s+(?:[Mm]r|[Mm]rs|[Mm]s|[Mm]iss|[Dd]r)?\s*([A-Z][A-Za-z'\-\.]+(?:\s+[A-Z][A-Za-z'\-\.]+){0,3})"
    Set m = re.Execute(t)
    If m.Count > 0 Then
        ExtractName = CleanName(m(0).SubMatches(0))
        Exit Function
    End If

    ' 2) TNT <Name> ...
    re.Pattern = "[Tt][Nn][Tt]\s*-?\s*(?:[Cc]alled|[Aa]dvis(?:es|ed)|[Rr]eport(?:s|ed))?\s*([A-Z][A-Za-z'\-\.]+(?:\s+[A-Z][A-Za-z'\-\.]+){0,3})"
    Set m = re.Execute(t)
    If m.Count > 0 Then
        ExtractName = CleanName(m(0).SubMatches(0))
        Exit Function
    End If

    ' 3) CAPS NAME before "Mobile"
    re.Pattern = "([A-Z][A-Z'\-\.]+(?:\s+[A-Z][A-Z'\-\.]+){1,3})\s*-?\s*[Mm]obile"
    Set m = re.Execute(t)
    If m.Count > 0 Then
        ExtractName = CleanName(m(0).SubMatches(0))
        Exit Function
    End If

    ' 4) words right before the phone number
    If Len(phone) > 0 Then
        Dim pos As Long
        pos = InStr(1, t, phone, vbTextCompare)
        If pos > 1 Then
            re.Pattern = "([A-Z][A-Za-z'\-\.]+(?:\s+[A-Z][A-Za-z'\-\.]+){0,2})\s*-?\s*$"
            Set m = re.Execute(Left$(t, pos - 1))
            If m.Count > 0 Then
                ExtractName = CleanName(m(0).SubMatches(0))
                Exit Function
            End If
        End If
    End If

    ExtractName = ""
End Function

Private Function CleanName(ByVal s As String) As String
    ' IgnoreCase OFF on purpose (see ExtractName).
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.IgnoreCase = False
    re.Pattern = "\s*(?:[Cc]alled|[Cc]all|[Rr]eports?|[Rr]eported|[Aa]dvis(?:es|ed)|[Mm]ob(?:ile)?|[Pp]hones?|[Ss]aid|[Ss]tates|[Rr]equesting|[Tt]enant|[Tt][Nn][Tt])\s*-?$"
    s = re.Replace(s, "")
    ' strip any noise before the first capital (e.g. "also leaking. Sam" -> "Sam")
    re.Pattern = "^\s*[a-z0-9][^A-Z]*"
    s = re.Replace(s, "")
    ' drop trailing punctuation/dashes left behind (e.g. "RICHARD WALTER JENSEN-")
    re.Pattern = "[\s\-\.]+$"
    s = re.Replace(s, "")
    s = Trim$(s)
    If Len(s) > 30 Then s = Left$(s, 30)
    CleanName = s
End Function

' "Inspect and Report" flag: returns "I&R" when the description
' mentions inspect and report (or the IAR acronym), else "".
Private Function HasIR(ByVal title As String) As String
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.IgnoreCase = False
    re.Pattern = "[Ii]nspect\s*([Aa]nd|&)?\s*[Rr]eport|[Ii]\s*&\s*[Rr]|\b[Ii][Aa][Rr]\b"
    If re.Test(title) Then
        HasIR = "I&R"
        Exit Function
    End If
    ' PAS / gain entry jobs (e.g. locksmith needed to gain entry)
    re.Pattern = "\bPAS\b|[Gg]ain(?:ing)?\s+[Ee]ntry|[Ee]ntry\s+(?:is\s+)?[Nn]eeded"
    If re.Test(title) Then
        HasIR = "PAS"
    Else
        HasIR = ""
    End If
End Function

'===============================================================
' AddSORDetails - run ON the route sheet created by
' ExtractRouteSheet. Matches each job description against the
' SOR catalogue for the chosen contract area and adds:
'   SOR Code | Trade | Rate (ex GST) | ? (uncertain match)
' Uncertain rows are flagged with "?" and the top alternatives
' are stored as a cell comment for a one-second fix.
'===============================================================

Public Sub M3_AddSORDetails()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    If ws Is Nothing Then Exit Sub

    If FindCol(ws, "Order Number") = 0 Then
        MsgBox "This does not look like a route sheet (no 'Order Number' column)." & vbCrLf & _
               "Run this on the sheet created by M1_ExtractRouteSheet.", vbExclamation, "SOR lookup"
        Exit Sub
    End If

    Dim area As String
    area = InputBox("SOR catalogue contract area (3 / 8 / 9 / 10 / 11 / 12):", "SOR lookup", "12")
    If StrPtr(area) = 0 Then Exit Sub
    area = Trim$(area)
    If Len(area) = 0 Then area = "12"

    AddSORCore ws, area, False
End Sub

Private Sub AddSORCore(ByVal ws As Worksheet, ByVal area As String, Optional ByVal quiet As Boolean = False)
    On Error GoTo fail
    TraceLog "SOR: entry area=" & area & " ws=" & SafeStr(ws.Name)

    Dim zOrd As Long, zJob As Long
    zOrd = FindCol(ws, "Order Number")
    zJob = FindCol(ws, "Task Title / Work Description")
    If zOrd = 0 Or zJob = 0 Then
        WarnOrRaise quiet, "This does not look like a route sheet (no 'Order Number' or" & vbCrLf & _
                    "'Task Title / Work Description' column)." & vbCrLf & _
                    "Run this on the sheet created by M1_ExtractRouteSheet.", "SOR lookup"
        Exit Sub
    End If

    Dim zPath As String
    zPath = FindSorCatalogue(ws.Parent.Path, area)
    If Len(zPath) = 0 Then
        WarnOrRaise quiet, "No SOR catalogue found for area " & area & " in the DOWNER_SOR_Codes folder.", _
                    "SOR lookup"
        Exit Sub
    End If
    TraceLog "SOR catalogue: " & zPath

    Application.ScreenUpdating = False
    Application.Cursor = xlWait
    Application.StatusBar = "SOR lookup: loading catalogue..."

    Dim zWb As Workbook
    Set zWb = Application.Workbooks.Open(zPath, ReadOnly:=True)
    Dim zWs As Worksheet
    On Error Resume Next
    Set zWs = zWb.Worksheets("SoR Register")
    On Error GoTo fail
    If zWs Is Nothing Then
        zWb.Close False
        WarnOrRaise quiet, "The catalogue has no 'SoR Register' sheet.", "SOR lookup"
        GoTo cleanup
    End If
    Dim zLast As Long
    zLast = zWs.Cells(zWs.Rows.Count, 1).End(xlUp).Row
    Dim zVals As Variant
    zVals = zWs.Range(zWs.Cells(1, 1), zWs.Cells(zLast, 21)).Value2
    zWb.Close False

    Dim zCode() As String
    Dim zComp() As String
    Dim zType() As String
    Dim zSub() As String
    Dim zAct() As String
    Dim zDesc() As String
    Dim zTrade() As String
    Dim zPrice() As String
    Dim zAll() As String
    ReDim zCode(2 To zLast)
    ReDim zComp(2 To zLast)
    ReDim zType(2 To zLast)
    ReDim zSub(2 To zLast)
    ReDim zAct(2 To zLast)
    ReDim zDesc(2 To zLast)
    ReDim zTrade(2 To zLast)
    ReDim zPrice(2 To zLast)
    ReDim zAll(2 To zLast)
    Dim zI As Long
    For zI = 2 To zLast
        zCode(zI) = SafeStr(zVals(zI, 11))
        zComp(zI) = " " & LCase$(SafeStr(zVals(zI, 3))) & " "
        zType(zI) = " " & LCase$(SafeStr(zVals(zI, 5))) & " "
        zSub(zI) = " " & LCase$(SafeStr(zVals(zI, 7))) & " "
        zAct(zI) = " " & LCase$(SafeStr(zVals(zI, 9))) & " "
        zDesc(zI) = " " & LCase$(SafeStr(zVals(zI, 13))) & " "
        zTrade(zI) = SafeStr(zVals(zI, 15))
        zPrice(zI) = SafeStr(zVals(zI, 18))
        zAll(zI) = zComp(zI) & zType(zI) & zSub(zI) & zAct(zI) & zDesc(zI)
    Next zI

    Dim zRow As Long
    zRow = ws.Cells(ws.Rows.Count, zOrd).End(xlUp).Row
    If zRow < 2 Then
        WarnOrRaise quiet, "No data rows found.", "SOR lookup"
        GoTo cleanup
    End If
    Dim zCol As Long
    zCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    Dim zOut As Long, zOut2 As Long, zOut3 As Long, zOut4 As Long
    zOut = zCol + 1
    zOut2 = zCol + 2
    zOut3 = zCol + 3
    zOut4 = zCol + 4
    ws.Cells(1, zOut).Value = "SOR Code"
    ws.Cells(1, zOut2).Value = "Trade"
    ws.Cells(1, zOut3).Value = "Rate (ex GST)"
    ws.Cells(1, zOut4).Value = "?"

    Dim zI2 As Long
    Dim zKw() As String
    Dim zKCnt As Long
    Dim zBest As Long
    Dim zBestSc As Long
    Dim zSecondSc As Long
    Dim zSecondTxt As String
    Dim zThirdTxt As String
    Dim zMatched As Long
    Dim zFlagged As Long
    Dim zJobS As String
    Dim zLi As Long
    Dim zSc As Long
    Dim zFirstK As String
    Dim zAlt As String
    Dim zDbg As String
    zDbg = ""
    For zI2 = 2 To zRow
        zDbg = "row=" & zI2 & " job=" & Left$(SafeStr(ws.Cells(zI2, zJob).Value2), 40)
        zJobS = SafeStr(ws.Cells(zI2, zJob).Value2)
        If Len(zJobS) > 0 Then
            BuildKeywords zJobS, zKw, zKCnt
            zBest = 0
            zBestSc = 0
            zSecondSc = 0
            zSecondTxt = ""
            zThirdTxt = ""
            zFirstK = ""
            If zKCnt > 0 Then zFirstK = " " & zKw(0) & " "
            For zLi = 2 To zLast
                If Len(zCode(zLi)) > 0 Then
                    If Len(zFirstK) = 0 Or InStr(1, zAll(zLi), zFirstK, vbTextCompare) > 0 Then
                        zSc = SorScore(zKw, zKCnt, zComp(zLi), zType(zLi), zSub(zLi), zAct(zLi), zDesc(zLi))
                        If zSc > zBestSc Then
                            zThirdTxt = zSecondTxt
                            zSecondSc = zBestSc
                            If zBest > 0 Then zSecondTxt = zCode(zBest) & " (" & zTrade(zBest) & ")"
                            zBestSc = zSc
                            zBest = zLi
                        ElseIf zSc > 0 And zSc > zSecondSc Then
                            zSecondSc = zSc
                            zSecondTxt = zCode(zLi) & " (" & zTrade(zLi) & ")"
                        End If
                    End If
                End If
            Next zLi
            If zBest > 0 Then
                ws.Cells(zI2, zOut).Value = "'" & zCode(zBest)
                ws.Cells(zI2, zOut2).Value = zTrade(zBest)
                If Len(zPrice(zBest)) > 0 And IsNumeric(zPrice(zBest)) Then
                    ws.Cells(zI2, zOut3).Value = CDbl(zPrice(zBest))
                    ws.Cells(zI2, zOut3).NumberFormat = "$#,##0.00"
                End If
                If zBestSc < 6 Or (zSecondSc > 0 And zSecondSc >= zBestSc - 2) Then
                    ws.Cells(zI2, zOut4).Value = "?"
                    zFlagged = zFlagged + 1
                End If
                zAlt = ""
                If Len(zSecondTxt) > 0 Then zAlt = zAlt & "2nd: " & zSecondTxt & " | "
                If Len(zThirdTxt) > 0 Then zAlt = zAlt & "3rd: " & zThirdTxt
                If Len(zAlt) > 0 Then
                    On Error Resume Next
                    ws.Cells(zI2, zOut).ClearComments
                    ws.Cells(zI2, zOut).AddComment zAlt
                    On Error GoTo fail
                End If
                zMatched = zMatched + 1
            End If
        End If
        If zI2 Mod 20 = 0 Then
            Application.StatusBar = "SOR lookup: matching " & zI2 & " of " & zRow
        End If
        DoEvents
    Next zI2
    TraceLog "SOR step: match loop done, matched=" & zMatched

    With ws.Range(ws.Cells(1, zOut), ws.Cells(1, zOut4))
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(112, 48, 160)
        .HorizontalAlignment = xlCenter
    End With
    ws.Columns(zOut).ColumnWidth = 15
    ws.Columns(zOut2).ColumnWidth = 12
    ws.Columns(zOut3).ColumnWidth = 13
    ws.Columns(zOut4).ColumnWidth = 4
    With ws.Range(ws.Cells(2, zOut), ws.Cells(zRow, zOut4))
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
    End With
    Dim zFlagRng As Range
    Set zFlagRng = ws.Range(ws.Cells(2, zOut4), ws.Cells(zRow, zOut4))
    zFlagRng.FormatConditions.AddUniqueValues
    zFlagRng.FormatConditions(1).SetFirstPriority
    zFlagRng.FormatConditions(1).DupeUnique = xlDuplicate
    zFlagRng.FormatConditions(1).Font.Color = RGB(192, 0, 0)
    zFlagRng.FormatConditions(1).Interior.Color = RGB(255, 199, 206)
    zFlagRng.FormatConditions(1).StopIfTrue = False

    Application.StatusBar = False
    Application.Cursor = xlDefault
    If Not quiet Then
        MsgBox "SOR lookup done: " & zMatched & " of " & zRow - 1 & " jobs matched." & vbCrLf & _
               zFlagged & " flagged with ? - hover the SOR Code for alternatives.", _
               vbInformation, "SOR lookup"
    End If

cleanup:
    Application.ScreenUpdating = True
    Application.StatusBar = False
    Application.Cursor = xlDefault
    Exit Sub
fail:
    Application.ScreenUpdating = True
    Application.StatusBar = False
    Application.Cursor = xlDefault
    TraceLog "SOR FAIL: " & Err.Number & " " & Err.Description & " (line " & Erl & ") at " & zDbg
    If quiet Then
        Err.Raise Err.Number, "RouteExtractor", Err.Description
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "SOR lookup"
    End If
End Sub

'===============================================================
' LogGeminiSummary - appends the Suburb_Summary sheet of the daily
' Gemini export into the cumulative "SUBURB SUMMARY LOG" worksheet
' of the Inspections Data workbook. Each day's rows stack up under
' each other, sorted by date (then route stop), ready for a pivot
' table. Re-running on the same day skips rows already logged.
'===============================================================

Public Sub M6_LogGeminiSummary()
    Dim wb As Workbook
    Set wb = GetDataWorkbook()
    If wb Is Nothing Then Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub

    Dim fName As Variant
    fName = Application.GetOpenFilename("Excel files (*.xlsx), *.xlsx", , _
             "Pick the Gemini export (the one with a Suburb_Summary sheet)")
    If VarType(fName) = vbBoolean Then Exit Sub   ' cancelled

    Dim appendMode As Boolean
    appendMode = (MsgBox("Append into the shared SUBURB SUMMARY LOG sheet?" & vbCrLf & _
                         "Yes = one sheet with all days" & vbCrLf & _
                         "No  = separate worksheet for this date", _
                         vbYesNo + vbQuestion, "Suburb summary log") = vbYes)

    Dim useExisting As Boolean
    useExisting = (MsgBox("MASTER FILE - what do you want?" & vbCrLf & _
                          "Yes = PICK an existing master (file dialog)" & vbCrLf & _
                          "No  = CREATE a new master (type a name)", _
                          vbYesNo + vbQuestion, "Suburb summary log") = vbYes)
    Dim mf As String
    mf = ""
    If useExisting Then
        Dim fName2 As Variant
        Dim startDir As String
        On Error Resume Next
        startDir = Environ$("OneDrive") & "\DOWNER_Excel_Macro_Project_1"
        If Dir(startDir, vbDirectory) = "" Then startDir = Environ$("USERPROFILE") & "\OneDrive - Downer\Ashok_Daily_Run_Downer_1"
        If Dir(startDir, vbDirectory) = "" Then startDir = wb.Path
        ChDir startDir
        On Error GoTo 0
        fName2 = Application.GetOpenFilename("Excel files (*.xlsx), *.xlsx", , "Pick the master file")
        If VarType(fName2) = vbBoolean Then Exit Sub   ' cancelled
        If Not LogGeminiCore(wb, CStr(fName), False, appendMode, CStr(fName2)) Then
            MsgBox "Nothing was appended (no Suburb_Summary sheet found, or all rows already logged).", _
                   vbExclamation, "Suburb summary log"
        End If
        Exit Sub
    End If
    mf = InputBox("Name for the new master file:", "Suburb summary log", "Suburb_Summary_Master_2.xlsx")
    If StrPtr(mf) = 0 Then Exit Sub
    mf = Trim$(mf)
    If Len(mf) = 0 Then Exit Sub
    If LCase$(Right$(mf, 5)) <> ".xlsx" Then mf = mf & ".xlsx"

    If Not LogGeminiCore(wb, CStr(fName), False, appendMode, mf) Then
        MsgBox "Nothing was appended (no Suburb_Summary sheet found, or all rows already logged).", _
               vbExclamation, "Suburb summary log"
    End If
End Sub

Private Function LogGeminiCore(ByVal wb As Workbook, ByVal gemFile As String, _
                              Optional ByVal quiet As Boolean = False, _
                              Optional ByVal appendMode As Boolean = True, _
                              Optional ByVal masterFile As String = "") As Boolean
    On Error GoTo fail
    LogGeminiCore = False

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(gemFile) Then
        WarnOrRaise quiet, "Gemini file not found: " & gemFile, "Suburb summary log"
        Exit Function
    End If

    Dim gwb As Workbook
    Set gwb = Application.Workbooks.Open(gemFile, ReadOnly:=True)
    Dim gws As Worksheet
    On Error Resume Next
    Set gws = gwb.Worksheets("Suburb_Summary")
    On Error GoTo fail
    If gws Is Nothing Then
        gwb.Close False
        WarnOrRaise quiet, "The picked file has no 'Suburb_Summary' sheet.", "Suburb summary log"
        Exit Function
    End If

    ' read the summary block (title rows 1-2, blank 3, header 4, data from 5)
    Dim gLast As Long
    gLast = gws.Cells(gws.Rows.Count, 1).End(xlUp).Row
    If gLast < 5 Then
        gwb.Close False
        WarnOrRaise quiet, "The Suburb_Summary sheet is empty.", "Suburb summary log"
        Exit Function
    End If
    Dim gData As Variant
    gData = gws.Range("A4:J" & gLast).Value2
    gwb.Close False

    ' find or create the MASTER summary workbook next to the daily file
    ' (one consolidated log for all days - the daily workbook stays clean)
    Dim masterPath As String
    If Len(masterFile) > 0 Then
        If InStr(masterFile, "\") > 0 Then
            masterPath = masterFile
        Else
            Dim mFolder2 As String
            mFolder2 = Environ$("OneDrive") & "\DOWNER_Excel_Macro_Project_1"
            If Dir(mFolder2, vbDirectory) = "" Then mFolder2 = Environ$("USERPROFILE") & "\OneDrive - Downer\Ashok_Daily_Run_Downer_1"
            If Dir(mFolder2, vbDirectory) = "" Then mFolder2 = wb.Path
            masterPath = mFolder2 & "\" & masterFile
        End If
    Else
        masterPath = wb.Path & "\Suburb_Summary_Master.xlsx"
    End If
    ' safety net: back up the summary master before touching it
    If fso.FileExists(masterPath) Then
        On Error Resume Next
        fso.CopyFile masterPath, masterPath & ".backup.xlsx", True
        On Error GoTo fail
    End If
    TraceLog "summary master: " & masterPath
    Dim mWb As Workbook
    Dim createdMaster As Boolean
    createdMaster = False
    If fso.FileExists(masterPath) Then
        Set mWb = Application.Workbooks.Open(masterPath)
        If mWb Is Nothing Then
            WarnOrRaise quiet, "Cannot open the summary master:" & vbCrLf & masterPath, "Suburb summary log"
            Exit Function
        End If
        If mWb.ReadOnly Then
            mWb.Close False
            WarnOrRaise quiet, "The summary master is open elsewhere (read-only)." & vbCrLf & _
                        "Close Suburb_Summary_Master.xlsx and run M6_LogGeminiSummary again.", _
                        "Suburb summary log"
            Exit Function
        End If
    Else
        Set mWb = Application.Workbooks.Add
        createdMaster = True
    End If

    ' the log sheet lives inside the master
    Dim logWs As Worksheet
    Dim logLast As Long
    Dim appended As Long
    Dim i As Long, j As Long, r As Long
    Dim dt As Variant, subb As String, stopNo As String, dup As Boolean
    Dim sheetName As String
    appended = 0
    If appendMode Then
        On Error Resume Next
        Set logWs = mWb.Worksheets("SUBURB SUMMARY LOG")
        On Error GoTo fail
        If logWs Is Nothing Then
            Set logWs = mWb.Worksheets.Add(After:=mWb.Worksheets(mWb.Worksheets.Count))
            logWs.Name = "SUBURB SUMMARY LOG"
            logWs.Range("A1:J1").Value = Array("Date", "Day", "Route Stop #", "Building Suburb", _
                                               "Region / Corridor", "Avg Driving Distance (km)", _
                                               "Total Work Orders", "24H Urgent", "5D Priority", _
                                               "10D / 18D-A Routine")
            With logWs.Range("A1:J1")
                .Font.Bold = True
                .Font.Color = RGB(255, 255, 255)
                .Interior.Color = RGB(31, 78, 121)
                .HorizontalAlignment = xlCenter
            End With
        End If
        logLast = logWs.Cells(logWs.Rows.Count, 1).End(xlUp).Row

        ' append each summary row (skip empty rows and the TOTAL row)
        For i = 2 To UBound(gData, 1)
            dt = gData(i, 1)
            subb = SafeStr(gData(i, 4))
            stopNo = SafeStr(gData(i, 3))
            If Len(subb) > 0 And Len(stopNo) > 0 Then
                ' skip if this date + suburb is already in the log
                dup = False
                For r = 2 To logLast
                    If StrComp(CStr(logWs.Cells(r, 1).Value2), CStr(dt), vbTextCompare) = 0 And _
                       StrComp(SafeStr(logWs.Cells(r, 4).Value2), subb, vbTextCompare) = 0 Then
                        dup = True
                        Exit For
                    End If
                Next r
                If Not dup Then
                    logLast = logLast + 1
                    For j = 1 To 10
                        logWs.Cells(logLast, j).Value = gData(i, j)
                    Next j
                    If IsDate(dt) Then logWs.Cells(logLast, 2).Value = Format$(dt, "ddd")
                    appended = appended + 1
                End If
            End If
        Next i

        If appended = 0 Then
            TraceLog "summary log: nothing new to append"
            If Not createdMaster Then mWb.Close False
            LogGeminiCore = False
            Exit Function
        End If

        ' sort the whole log by date then route stop number
        With logWs.Sort
            .SortFields.Clear
            .SortFields.Add2 Key:=logWs.Range("A2:A" & logLast), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
            .SortFields.Add2 Key:=logWs.Range("C2:C" & logLast), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
            .SetRange logWs.Range("A1:J" & logLast)
            .Header = xlYes
            .MatchCase = False
            .Orientation = xlTopToBottom
            .Apply
        End With

        ' alternate light blue / light green per day block
        Dim colBlue As Long, colGreen As Long
        colBlue = RGB(189, 215, 238)
        colGreen = RGB(198, 239, 206)
        Dim block As Long
        block = 0
        Dim prevD As Double
        prevD = -1
        Dim ri As Long
        For ri = 2 To logLast
            If IsNumeric(logWs.Cells(ri, 1).Value2) Then
                If CDbl(logWs.Cells(ri, 1).Value2) <> prevD Then
                    block = block + 1
                    prevD = CDbl(logWs.Cells(ri, 1).Value2)
                End If
                If (block Mod 2) = 1 Then
                    logWs.Cells(ri, 1).Interior.Color = colBlue
                Else
                    logWs.Cells(ri, 1).Interior.Color = colGreen
                End If
            End If
        Next ri
    Else
        ' separate worksheet per date
        sheetName = "Summary"
        dt = gData(2, 1)
        On Error Resume Next
        sheetName = Format$(CDate(dt), "dd-mm-yyyy")
        On Error GoTo fail
        On Error Resume Next
        Set logWs = mWb.Worksheets(sheetName)
        On Error GoTo fail
        If logWs Is Nothing Then
            Set logWs = mWb.Worksheets.Add(After:=mWb.Worksheets(mWb.Worksheets.Count))
            logWs.Name = sheetName
        End If
        logWs.Cells.Clear
        Dim gh As Long
        For gh = 1 To 10
            logWs.Cells(1, gh).Value = gData(1, gh)
        Next gh
        With logWs.Range("A1:J1")
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(31, 78, 121)
            .HorizontalAlignment = xlCenter
        End With
        Dim gr As Long
        gr = 0
        For i = 2 To UBound(gData, 1)
            subb = SafeStr(gData(i, 4))
            stopNo = SafeStr(gData(i, 3))
            If Len(subb) > 0 And Len(stopNo) > 0 Then
                gr = gr + 1
                For j = 1 To 10
                    logWs.Cells(gr + 1, j).Value = gData(i, j)
                Next j
                If IsDate(gData(i, 1)) Then logWs.Cells(gr + 1, 2).Value = Format$(gData(i, 1), "ddd")
            End If
        Next i
        appended = gr
        logLast = gr + 1
    End If

    ' remove the default empty sheet now that the log sheet exists
    On Error Resume Next
    mWb.Worksheets("Sheet1").Delete
    On Error GoTo fail

    ' formatting
    logWs.Range("A2:A" & logLast).NumberFormat = "dd/mm/yyyy"
    With logWs.Range("A1:J" & logLast)
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
    End With
    logWs.Columns("A").ColumnWidth = 12
    logWs.Columns("B").ColumnWidth = 6
    logWs.Columns("C").ColumnWidth = 11
    logWs.Columns("D").ColumnWidth = 18
    logWs.Columns("E").ColumnWidth = 22
    logWs.Columns("F").ColumnWidth = 21
    logWs.Columns("G").ColumnWidth = 15
    logWs.Columns("H").ColumnWidth = 9
    logWs.Columns("I").ColumnWidth = 9
    logWs.Columns("J").ColumnWidth = 17
    logWs.Range("A1:J1").AutoFilter
    On Error Resume Next
    logWs.Activate
    logWs.Range("A1").Select
    On Error GoTo fail

    ' save the master (create the file on first use)
    If createdMaster Then
        On Error Resume Next
        mWb.SaveAs masterPath, 51
        If Err.Number <> 0 Then
            On Error GoTo fail
            WarnOrRaise quiet, "Could not save the summary master:" & vbCrLf & masterPath, "Suburb summary log"
            mWb.Close False
            LogGeminiCore = False
            Exit Function
        End If
        On Error GoTo fail
    Else
        mWb.Save
    End If
    mWb.Close False

    TraceLog "summary log: appended " & appended & " rows, total " & logLast - 1
    LogGeminiCore = True
    If Not quiet Then
        If appendMode Then
            MsgBox "Appended " & appended & " rows to SUBURB SUMMARY LOG." & vbCrLf & _
                   "The log now has " & logLast - 1 & " rows, sorted by date.", _
                   vbInformation, "Suburb summary log"
        Else
            MsgBox "Wrote " & appended & " rows to sheet """ & sheetName & """ in the master.", _
                   vbInformation, "Suburb summary log"
        End If
    End If
    Exit Function

fail:
    TraceLog "SUMMARY FAIL: " & Err.Number & " " & Err.Description & " (line " & Erl & ")"
    If quiet Then
        Err.Raise Err.Number, "RouteExtractor", Err.Description
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "Suburb summary log"
    End If
    LogGeminiCore = False
End Function

'===============================================================
' SortByDistance - run ON the route sheet AFTER pasting the
' Gemini list. Sorts all rows by Est. Driving Distance (km),
' closest first (rows with no distance sink to the bottom), and
' renumbers the Rank column 1..n. Hyperlinks, conditional
' formatting and SOR columns move with their rows.
'===============================================================

Public Sub M2_SortByDistance(Optional ByVal quiet As Boolean = False)
    Dim ws As Worksheet
    Set ws = ActiveSheet
    If ws Is Nothing Then Exit Sub

    Dim cDist As Long, cRank As Long
    cDist = FindCol(ws, "Est. Driving Distance (km)")
    cRank = FindCol(ws, "Rank")
    If cDist = 0 Or cRank = 0 Then
        WarnOrRaise quiet, "This does not look like a route sheet (no 'Rank' or" & vbCrLf & _
                    "'Est. Driving Distance (km)' column)." & vbCrLf & _
                    "Run this on the sheet created by M1_ExtractRouteSheet, after pasting Gemini.", _
                    "Sort by distance"
        Exit Sub
    End If

    Dim lastRow As Long, lastCol As Long
    lastRow = ws.Cells(ws.Rows.Count, cDist).End(xlUp).Row
    If lastRow < 2 Then Exit Sub
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    Application.ScreenUpdating = False
    With ws.Sort
        .SortFields.Clear
        .SortFields.Add2 Key:=ws.Cells(2, cDist).Resize(lastRow - 1, 1), _
                         SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        .SetRange ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol))
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .Apply
    End With

    ' renumber Rank 1..n (blank distances sit at the bottom)
    Dim i As Long
    For i = 2 To lastRow
        ws.Cells(i, cRank).Value = i - 1
    Next i
    Application.ScreenUpdating = True

    If Not quiet Then
        MsgBox "Sorted " & lastRow - 1 & " rows by distance (closest first) and" & vbCrLf & _
               "renumbered the Rank column.", vbInformation, "Sort by distance"
    End If
End Sub

'===============================================================
' DecodeSORColumn - FAST standalone decoder. Reads the SOR Code
' column already on the sheet (filled by AddSORDetails or
' AggressiveSORSearch) and adds a "Decoded SOR" column in the
' cheat-sheet style: COMPONENT / TYPE / SUB COMPONENT / ACTIVITY.
' No matching loop - a single catalogue pass, so it takes ~2 s.
'===============================================================

Public Sub M5_DecodeSORColumn()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    If ws Is Nothing Then Exit Sub

    Dim area As String
    area = InputBox("SOR catalogue contract area (3 / 8 / 9 / 10 / 11 / 12):", "Decode SOR", "12")
    If StrPtr(area) = 0 Then Exit Sub
    area = Trim$(area)
    If Len(area) = 0 Then area = "12"

    DecodeSORCore ws, area, False
End Sub

Private Sub DecodeSORCore(ByVal ws As Worksheet, ByVal area As String, Optional ByVal quiet As Boolean = False)
    On Error GoTo fail
    TraceLog "DECODE: entry area=" & area

    Dim dOrd As Long
    dOrd = FindCol(ws, "SOR Code")
    If dOrd = 0 Then
        WarnOrRaise quiet, "No 'SOR Code' column on this sheet." & vbCrLf & _
                    "Run M3_AddSORDetails or M4_AggressiveSORSearch first.", "Decode SOR"
        Exit Sub
    End If
    Dim dRow As Long
    dRow = ws.Cells(ws.Rows.Count, dOrd).End(xlUp).Row
    If dRow < 2 Then
        WarnOrRaise quiet, "No data rows found.", "Decode SOR"
        Exit Sub
    End If

    Dim dPath As String
    dPath = FindSorCatalogue(ws.Parent.Path, area)
    If Len(dPath) = 0 Then
        WarnOrRaise quiet, "No SOR catalogue found for area " & area & " in the DOWNER_SOR_Codes folder.", _
                    "Decode SOR"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.Cursor = xlWait
    Application.StatusBar = "Decode SOR: loading catalogue..."

    Dim dWb As Workbook
    Set dWb = Application.Workbooks.Open(dPath, ReadOnly:=True)
    Dim dWs As Worksheet
    On Error Resume Next
    Set dWs = dWb.Worksheets("SoR Register")
    On Error GoTo fail
    If dWs Is Nothing Then
        dWb.Close False
        WarnOrRaise quiet, "The catalogue has no 'SoR Register' sheet.", "Decode SOR"
        GoTo cleanup
    End If
    Dim dLast As Long
    dLast = dWs.Cells(dWs.Rows.Count, 1).End(xlUp).Row
    Dim dVals As Variant
    dVals = dWs.Range(dWs.Cells(1, 1), dWs.Cells(dLast, 21)).Value2
    dWb.Close False

    ' one pass: build a code -> decoded lookup
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    Dim dI As Long
    Dim dCode As String
    Dim dSubName As String
    Dim dDec As String
    For dI = 2 To dLast
        dCode = SafeStr(dVals(dI, 11))
        If Len(dCode) > 0 Then
            If Not dict.Exists(dCode) Then
                dSubName = SafeStr(dVals(dI, 7))
                If StrComp(dSubName, "NO SUBCOMPONENT", vbTextCompare) = 0 Or Len(dSubName) = 0 Then
                    dDec = SafeStr(dVals(dI, 3)) & " / " & SafeStr(dVals(dI, 5)) & " / " & _
                           SafeStr(dVals(dI, 9))
                Else
                    dDec = SafeStr(dVals(dI, 3)) & " / " & SafeStr(dVals(dI, 5)) & " / " & _
                           dSubName & " / " & SafeStr(dVals(dI, 9))
                End If
                dict.Add dCode, dDec
            End If
        End If
    Next dI

    ' decode the Aggressive SOR column first - its decode lands
    ' right next to it
    Dim dAgg As Long
    dAgg = FindCol(ws, "Aggressive SOR")
    Dim dAggCnt As Long
    dAggCnt = 0
    If dAgg > 0 Then
        Dim dAggOut As Long
        dAggOut = FindCol(ws, "Aggressive Decoded")
        If dAggOut = 0 Then
            dAggOut = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column + 1
            ws.Cells(1, dAggOut).Value = "Aggressive Decoded"
            With ws.Cells(1, dAggOut)
                .Font.Bold = True
                .Font.Color = RGB(255, 255, 255)
                .Interior.Color = RGB(31, 78, 121)
                .HorizontalAlignment = xlCenter
            End With
            ws.Columns(dAggOut).ColumnWidth = 46
        End If
        Dim dAI As Long
        For dAI = 2 To dRow
            dCode = SafeStr(ws.Cells(dAI, dAgg).Value)
            If Len(dCode) > 0 Then
                If dict.Exists(dCode) Then
                    ws.Cells(dAI, dAggOut).Value = dict.Item(dCode)
                    dAggCnt = dAggCnt + 1
                End If
            End If
        Next dAI
    End If

    ' decode the conservative SOR Code column
    Dim dOut As Long
    dOut = FindCol(ws, "Decoded SOR")
    If dOut = 0 Then
        dOut = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column + 1
        ws.Cells(1, dOut).Value = "Decoded SOR"
        With ws.Cells(1, dOut)
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(31, 78, 121)
            .HorizontalAlignment = xlCenter
        End With
        ws.Columns(dOut).ColumnWidth = 46
    End If
    Dim dI2 As Long
    Dim dDecoded As Long
    dDecoded = 0
    For dI2 = 2 To dRow
        dCode = SafeStr(ws.Cells(dI2, dOrd).Value)
        If Len(dCode) > 0 Then
            If dict.Exists(dCode) Then
                ws.Cells(dI2, dOut).Value = dict.Item(dCode)
                dDecoded = dDecoded + 1
            End If
        End If
    Next dI2
    TraceLog "DECODE: decoded " & dDecoded & " SOR rows + " & dAggCnt & " aggressive rows"

    Application.StatusBar = False
    Application.Cursor = xlDefault
    If Not quiet Then
        MsgBox "Decoded " & dDecoded & " SOR codes and " & dAggCnt & " aggressive codes.", _
               vbInformation, "Decode SOR"
    End If
    Exit Sub

cleanup:
    Application.ScreenUpdating = True
    Application.StatusBar = False
    Application.Cursor = xlDefault
    Exit Sub
fail:
    Application.ScreenUpdating = True
    Application.StatusBar = False
    Application.Cursor = xlDefault
    TraceLog "DECODE FAIL: " & Err.Number & " " & Err.Description & " (line " & Erl & ")"
    If quiet Then
        Err.Raise Err.Number, "RouteExtractor", Err.Description
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "Decode SOR"
    End If
End Sub

'===============================================================
' AggressiveSORSearch - the aggressive cousin of AddSORDetails.
' Fills EVERY job with its best-guess SOR code (no blanks unless
' the job text has no keyword hits at all), and shows low-confidence
' matches in RED so they stand out for a quick review. Alternatives
' are stored as cell comments. Run M5_DecodeSORColumn separately to
' add the Decoded SOR column (keeps this macro fast).
'===============================================================

Public Sub M4_AggressiveSORSearch()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    If ws Is Nothing Then Exit Sub

    Dim area As String
    area = InputBox("SOR catalogue contract area (3 / 8 / 9 / 10 / 11 / 12):", "Aggressive SOR search", "12")
    If StrPtr(area) = 0 Then Exit Sub
    area = Trim$(area)
    If Len(area) = 0 Then area = "12"

    AggressiveSORCore ws, area, False
End Sub

Private Sub AggressiveSORCore(ByVal ws As Worksheet, ByVal area As String, Optional ByVal quiet As Boolean = False)
    On Error GoTo fail
    TraceLog "AGGRO: entry area=" & area

    Dim aOrd As Long, aJob As Long, aSOR As Long
    aOrd = FindCol(ws, "Order Number")
    aJob = FindCol(ws, "Task Title / Work Description")
    aSOR = FindCol(ws, "SOR Code")
    If aOrd = 0 Or aJob = 0 Then
        WarnOrRaise quiet, "This does not look like a route sheet (no 'Order Number' or" & vbCrLf & _
                    "'Task Title / Work Description' column).", "Aggressive SOR search"
        Exit Sub
    End If

    Dim aPath As String
    aPath = FindSorCatalogue(ws.Parent.Path, area)
    If Len(aPath) = 0 Then
        WarnOrRaise quiet, "No SOR catalogue found for area " & area & " in the DOWNER_SOR_Codes folder.", _
                    "Aggressive SOR search"
        Exit Sub
    End If
    TraceLog "AGGRO: catalogue " & aPath

    Application.ScreenUpdating = False
    Application.Cursor = xlWait
    Application.StatusBar = "Aggressive SOR search: loading catalogue..."

    Dim aWb As Workbook
    Set aWb = Application.Workbooks.Open(aPath, ReadOnly:=True)
    Dim aWs As Worksheet
    On Error Resume Next
    Set aWs = aWb.Worksheets("SoR Register")
    On Error GoTo fail
    If aWs Is Nothing Then
        aWb.Close False
        WarnOrRaise quiet, "The catalogue has no 'SoR Register' sheet.", "Aggressive SOR search"
        GoTo cleanup
    End If
    Dim aLast As Long
    aLast = aWs.Cells(aWs.Rows.Count, 1).End(xlUp).Row
    Dim aVals As Variant
    aVals = aWs.Range(aWs.Cells(1, 1), aWs.Cells(aLast, 21)).Value2
    aWb.Close False

    Dim aCode() As String
    Dim aComp() As String
    Dim aType() As String
    Dim aSub() As String
    Dim aAct() As String
    Dim aDesc() As String
    Dim aTrade() As String
    Dim aPrice() As String
    Dim aAll() As String
    ReDim aCode(2 To aLast)
    ReDim aComp(2 To aLast)
    ReDim aType(2 To aLast)
    ReDim aSub(2 To aLast)
    ReDim aAct(2 To aLast)
    ReDim aDesc(2 To aLast)
    ReDim aTrade(2 To aLast)
    ReDim aPrice(2 To aLast)
    ReDim aAll(2 To aLast)
    Dim aI As Long
    For aI = 2 To aLast
        aCode(aI) = SafeStr(aVals(aI, 11))
        aComp(aI) = " " & LCase$(SafeStr(aVals(aI, 3))) & " "
        aType(aI) = " " & LCase$(SafeStr(aVals(aI, 5))) & " "
        aSub(aI) = " " & LCase$(SafeStr(aVals(aI, 7))) & " "
        aAct(aI) = " " & LCase$(SafeStr(aVals(aI, 9))) & " "
        aDesc(aI) = " " & LCase$(SafeStr(aVals(aI, 13))) & " "
        aTrade(aI) = SafeStr(aVals(aI, 15))
        aPrice(aI) = SafeStr(aVals(aI, 18))
        aAll(aI) = aComp(aI) & aType(aI) & aSub(aI) & aAct(aI) & aDesc(aI)
    Next aI

    ' own column next to the SOR block - never overwrites SOR Code
    Dim aRow As Long
    aRow = ws.Cells(ws.Rows.Count, aOrd).End(xlUp).Row
    If aRow < 2 Then
        WarnOrRaise quiet, "No data rows found.", "Aggressive SOR search"
        GoTo cleanup
    End If
    Dim aOut As Long, aOut2 As Long, aOut3 As Long
    aOut = FindCol(ws, "Aggressive SOR")
    If aOut = 0 Then
        aOut = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column + 1
        ws.Cells(1, aOut).Value = "Aggressive SOR"
    End If
    aOut2 = FindCol(ws, "Aggressive Trade")
    If aOut2 = 0 Then
        aOut2 = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column + 1
        ws.Cells(1, aOut2).Value = "Aggressive Trade"
    End If
    aOut3 = FindCol(ws, "Aggressive Rate")
    If aOut3 = 0 Then
        aOut3 = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column + 1
        ws.Cells(1, aOut3).Value = "Aggressive Rate"
    End If

    ' match every row - aggressive: always take the best guess
    Dim aI2 As Long
    Dim aKw() As String
    Dim aKCnt As Long
    Dim aBest As Long
    Dim aBestSc As Long
    Dim aSecondSc As Long
    Dim aSecondTxt As String
    Dim aThirdTxt As String
    Dim aJobS As String
    Dim aLi As Long
    Dim aSc As Long
    Dim aFirstK As String
    Dim aAlt As String
    Dim aLow As Boolean
    Dim aFilled As Long
    Dim aRed As Long
    Dim aSkipped As Long
    Dim aDbg As String
    aDbg = ""
    For aI2 = 2 To aRow
        aDbg = "row=" & aI2
        aJobS = SafeStr(ws.Cells(aI2, aJob).Value2)
        If Len(aJobS) > 0 Then
            BuildKeywords aJobS, aKw, aKCnt
            aBest = 0
            aBestSc = 0
            aSecondSc = 0
            aSecondTxt = ""
            aThirdTxt = ""
            aFirstK = ""
            If aKCnt > 0 Then aFirstK = " " & aKw(0) & " "
            ' two passes: fast pass with the first-keyword prefilter;
            ' if nothing scores at all, a full scan (aggressive)
            Dim aPass As Long
            For aPass = 1 To 2
                For aLi = 2 To aLast
                    If Len(aCode(aLi)) > 0 Then
                        If aPass = 2 Or Len(aFirstK) = 0 Or InStr(1, aAll(aLi), aFirstK, vbTextCompare) > 0 Then
                            aSc = SorScore(aKw, aKCnt, aComp(aLi), aType(aLi), aSub(aLi), aAct(aLi), aDesc(aLi))
                            If aSc > aBestSc Then
                                aThirdTxt = aSecondTxt
                                aSecondSc = aBestSc
                                If aBest > 0 Then aSecondTxt = aCode(aBest) & " (" & aTrade(aBest) & ")"
                                aBestSc = aSc
                                aBest = aLi
                            ElseIf aSc > 0 And aSc > aSecondSc Then
                                aSecondSc = aSc
                                aSecondTxt = aCode(aLi) & " (" & aTrade(aLi) & ")"
                            End If
                        End If
                    End If
                Next aLi
                If aBestSc > 0 Then Exit For
            Next aPass
            ' aggressive: write the best guess whenever there is ANY
            ' keyword hit - UNLESS the row already has a conservative
            ' SOR Code, in which case this column stays empty
            If aBest > 0 And aBestSc > 0 Then
                If aSOR > 0 And Len(SafeStr(ws.Cells(aI2, aSOR).Value)) > 0 Then
                    ws.Cells(aI2, aOut).Value = ""
                    ws.Cells(aI2, aOut2).Value = ""
                    ws.Cells(aI2, aOut3).Value = ""
                    ws.Cells(aI2, aOut).Font.Color = RGB(0, 0, 0)
                    ws.Cells(aI2, aOut).Interior.ColorIndex = 0
                    On Error Resume Next
                    ws.Cells(aI2, aOut).ClearComments
                    On Error GoTo fail
                    aSkipped = aSkipped + 1
                Else
                    ws.Cells(aI2, aOut).Value = "'" & aCode(aBest)
                    ws.Cells(aI2, aOut2).Value = aTrade(aBest)
                    If Len(aPrice(aBest)) > 0 And IsNumeric(aPrice(aBest)) Then
                        ws.Cells(aI2, aOut3).Value = CDbl(aPrice(aBest))
                        ws.Cells(aI2, aOut3).NumberFormat = "$#,##0.00"
                    End If
                aLow = (aBestSc < 6) Or (aSecondSc > 0 And aSecondSc >= aBestSc - 2)
                If aLow Then
                    ' low confidence -> RED so it stands out for review
                    ws.Cells(aI2, aOut).Font.Color = RGB(192, 0, 0)
                    ws.Cells(aI2, aOut).Interior.Color = RGB(255, 199, 206)
                    aRed = aRed + 1
                Else
                    ws.Cells(aI2, aOut).Font.Color = RGB(0, 0, 0)
                    ws.Cells(aI2, aOut).Interior.ColorIndex = 0
                End If
                aAlt = ""
                If Len(aSecondTxt) > 0 Then aAlt = aAlt & "2nd: " & aSecondTxt & " | "
                If Len(aThirdTxt) > 0 Then aAlt = aAlt & "3rd: " & aThirdTxt
                If Len(aAlt) > 0 Then
                    On Error Resume Next
                    ws.Cells(aI2, aOut).ClearComments
                    ws.Cells(aI2, aOut).AddComment aAlt
                    On Error GoTo fail
                End If
                    aFilled = aFilled + 1
                End If
            End If
        End If
        If aI2 Mod 20 = 0 Then
            Application.StatusBar = "Aggressive SOR search: matching " & aI2 & " of " & aRow
        End If
        DoEvents
    Next aI2
    TraceLog "AGGRO: filled=" & aFilled & " skipped=" & aSkipped & " red=" & aRed

    With ws.Range(ws.Cells(1, aOut), ws.Cells(1, aOut3))
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(192, 0, 0)
        .HorizontalAlignment = xlCenter
    End With
    ws.Columns(aOut).ColumnWidth = 15
    ws.Columns(aOut2).ColumnWidth = 13
    ws.Columns(aOut3).ColumnWidth = 13
    With ws.Range(ws.Cells(2, aOut), ws.Cells(aRow, aOut3))
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
    End With

    Application.StatusBar = False
    Application.Cursor = xlDefault
    If Not quiet Then
        MsgBox "Aggressive SOR search done: " & aFilled & " of " & aRow - 1 & " jobs filled." & vbCrLf & _
               aSkipped & " already had a SOR code and were left empty." & vbCrLf & _
               aRed & " low-confidence matches are shown in RED - please review those.", _
               vbInformation, "Aggressive SOR search"
    End If

cleanup:
    Application.ScreenUpdating = True
    Application.StatusBar = False
    Application.Cursor = xlDefault
    Exit Sub
fail:
    Application.ScreenUpdating = True
    Application.StatusBar = False
    Application.Cursor = xlDefault
    TraceLog "AGGRO FAIL: " & Err.Number & " " & Err.Description & " (line " & Erl & ") at " & aDbg
    If quiet Then
        Err.Raise Err.Number, "RouteExtractor", Err.Description
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "Aggressive SOR search"
    End If
End Sub

'===============================================================
' BuildSMS - writes a ready-to-send SMS text for every job, for
' when the tenant does not pick up the phone. Uses the extracted
' Name (first name only) and the issue from the job description.
' Copy the SMS Message cell into your phone / SMS app.
'===============================================================

Public Sub M7_BuildSMS()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    If ws Is Nothing Then Exit Sub
    BuildSMSCore ws, False
End Sub

Private Sub BuildSMSCore(ByVal ws As Worksheet, Optional ByVal quiet As Boolean = False)
    On Error GoTo fail
    Dim cName As Long, cJob As Long, cPhone As Long
    cName = FindCol(ws, "Name")
    cJob = FindCol(ws, "Task Title / Work Description")
    cPhone = FindCol(ws, "Phone")
    If cJob = 0 Then
        WarnOrRaise quiet, "This does not look like a route sheet (no" & vbCrLf & _
                    "'Task Title / Work Description' column).", "SMS messages"
        Exit Sub
    End If
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, cJob).End(xlUp).Row
    If lastRow < 2 Then Exit Sub

    Dim cSms As Long, cSmsTxt As Long
    cSms = FindCol(ws, "WhatsApp Message")
    cSmsTxt = FindCol(ws, "SMS Text")
    If cSms = 0 Then
        cSms = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column + 1
        ws.Cells(1, cSms).Value = "WhatsApp Message"
        With ws.Cells(1, cSms)
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(31, 78, 121)
            .HorizontalAlignment = xlCenter
        End With
        ws.Columns(cSms).ColumnWidth = 60
    End If
    If cSmsTxt = 0 Then
        cSmsTxt = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column + 1
        ws.Cells(1, cSmsTxt).Value = "SMS Text"
        With ws.Cells(1, cSmsTxt)
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(31, 78, 121)
            .HorizontalAlignment = xlCenter
        End With
        ws.Columns(cSmsTxt).ColumnWidth = 60
    End If

    Dim i As Long
    Dim nm As String
    Dim firstN As String
    Dim issue As String
    Dim msg As String
    Dim shortMsg As String
    Dim phoneNum As String
    Dim smsLink As String
    Dim disp As String
    For i = 2 To lastRow
        If cName > 0 Then
            nm = Trim$(SafeStr(ws.Cells(i, cName).Value))
        Else
            nm = ""
        End If
        If Len(nm) > 0 Then
            Dim parts As Variant
            parts = Split(nm, " ")
            firstN = StrConv(parts(0), vbProperCase)
        Else
            firstN = ""
        End If
        issue = ShortIssue(SafeStr(ws.Cells(i, cJob).Value))
        If Len(firstN) > 0 Then
            msg = "Hi " & firstN & ", I am contractor from Housing. Just wanted to check if your " & _
                  issue & " is fixed. Please feel free to call me or I can call you again. " & _
                  "Thanks and regards, Ashok"
            ' compact version for the click-to-send link (link bodies are
            ' limited to ~255 chars)
            shortMsg = "Hi " & firstN & ", is your " & issue & _
                       " fixed? Please call me or I can call you again. Thanks and regards, Ashok"
        Else
            msg = "Hi, I am contractor from Housing. Just wanted to check if your " & _
                  issue & " is fixed. Please feel free to call me or I can call you again. " & _
                  "Thanks and regards, Ashok"
            shortMsg = "Hi, is your " & issue & _
                       " fixed? Please call me or I can call you again. Thanks and regards, Ashok"
        End If
        ' click-to-send: sms: link with the tenant's phone and the
        ' compact message pre-filled (works when Phone Link is set up
        ' on the PC); the full text stays in the cell for copy-paste
        If cPhone > 0 Then
            phoneNum = Replace(SafeStr(ws.Cells(i, cPhone).Value), " ", "")
            phoneNum = Replace(phoneNum, "-", "")
        Else
            phoneNum = ""
        End If
        If Len(phoneNum) >= 9 Then
            ' Normalise to international format.
            If Left$(phoneNum, 1) = "0" Then phoneNum = "+61" & Mid$(phoneNum, 2)
            If Left$(phoneNum, 1) <> "+" Then phoneNum = "+61" & phoneNum
            ' WhatsApp link (works on both phones - https based)
            Dim waNum As String
            waNum = Replace(phoneNum, "+", "")
            smsLink = "https://wa.me/" & waNum & "?text=" & Application.WorksheetFunction.EncodeURL(shortMsg)
            disp = Replace(Left$(msg, 100), """", "")
            ws.Cells(i, cSms).Formula = "=HYPERLINK(""" & smsLink & """,""" & disp & """)"
        Else
            ws.Cells(i, cSms).Value = msg
        End If
        ws.Cells(i, cSms).WrapText = True
        ' plain copyable SMS text (not clickable - for the Messages app)
        ws.Cells(i, cSmsTxt).Value = msg
        ws.Cells(i, cSmsTxt).WrapText = True
    Next i

    If Not quiet Then
        MsgBox "WhatsApp messages are ready in the WhatsApp Message column." & vbCrLf & vbCrLf & _
               "Click a message to open WhatsApp with it pre-filled." & vbCrLf & _
               "For a real SMS, copy the text into your Messages app.", _
               vbInformation, "WhatsApp messages"
    End If
    Exit Sub

fail:
    TraceLog "SMS FAIL: " & Err.Number & " " & Err.Description & " (line " & Erl & ")"
    If quiet Then
        Err.Raise Err.Number, "RouteExtractor", Err.Description
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "SMS messages"
    End If
End Sub

Private Function ShortIssue(ByVal t As String, Optional ByVal maxLen As Long = 60) As String
    ' Pulls out the MAIN ISSUE as a short noun phrase, e.g.
    ' "back sliding door lock" from a long job description.
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.IgnoreCase = False
    re.Global = True
    ' drop phone numbers
    re.Pattern = "0[24][\d\s\-]{7,11}"
    t = re.Replace(t, "")
    ' subcontractor -> contractor
    re.Pattern = "[Ss]ub[\-\s]?contractors?"
    t = re.Replace(t, "contractor")
    ' drop common lead-in noise
    re.Pattern = "^\s*([Mm]y[Hh]ousing\s+[Rr]epairs?\s+[Rr]equest[\.\:\- ]*|[Rr][Ee][Cc][Aa][Ll][Ll]\s+[Ww][Oo]-?\S+[:\- ]*|[Tt]enant\s*'?s?\s+(?:[Cc]alled|[Rr]eports?|[Rr]eported|[Aa]dvis(?:es|ed)|[Hh]as\s+[Rr]eported)\s+(?:to\s+)?(?:advise|report|advised|reported)?\s*(?:that\s+)?|[Tt][Nn][Tt]\s*-?\s*(?:[Cc]alled|[Rr]eport(?:s|ed)|[Aa]dvis(?:es|ed))?\s*)"
    t = re.Replace(t, "")

    Dim items As String
    items = " door lock locks tap taps faucet toilet cistern window windows roof fence fencing gate gutter gutters sink basin shower bath tub drain drainage heater hws oven stove cooktop light lights switch switches powerpoint outlet outlets tile tiles mould mold floor flooring wall walls ceiling garage driveway pavement path footpath letterbox clothesline exhaust fan vent aircon unit meter pipe pipes plumbing deck verandah balcony steps stairs ramp railing handrail paint plaster glass screen screens blind blinds curtain curtains mixer spout seal seals grout hotwater system leak leaks leaking broken damaged blocked dripping running overflowing loose jammed cracked corroded rusted faulty worn sagging mouldy hole holes "
    Dim mods As String
    mods = " back front rear sliding hinged security screen fly main external internal ensuite bathroom kitchen laundry bedroom lounge living dining entry hot cold rain storm water power light wall floor roof ceiling glass shower door garage window "

    Dim words() As String
    words = Split(LCase$(Trim$(t)), " ")
    Dim wCount As Long
    wCount = UBound(words) + 1
    Dim found As Long
    found = -1
    Dim wi As Long
    For wi = 0 To UBound(words)
        If InStr(1, items, " " & words(wi) & " ", vbTextCompare) > 0 Then
            found = wi
            Exit For
        End If
    Next wi
    If found < 0 Then
        ' no known item - fall back to the first few words
        Dim fb As String
        fb = ""
        For wi = 0 To Application.WorksheetFunction.Min(4, UBound(words))
            fb = fb & words(wi) & " "
        Next wi
        ShortIssue = Trim$(fb)
        Exit Function
    End If

    ' walk back over up to 3 modifier words
    Dim back As Long
    back = found
    Do While back > 0 And found - back < 3
        If InStr(1, mods, " " & words(back - 1) & " ", vbTextCompare) > 0 Then
            back = back - 1
        Else
            Exit Do
        End If
    Loop
    ' include up to 2 following words that are also items (e.g. "door lock")
    Dim fwd As Long
    fwd = found
    Do While fwd < UBound(words) And fwd - found < 2
        If InStr(1, items, " " & words(fwd + 1) & " ", vbTextCompare) > 0 Then
            fwd = fwd + 1
        Else
            Exit Do
        End If
    Loop

    Dim j As Long, s As String
    s = ""
    For j = back To fwd
        s = s & words(j) & " "
    Next j
    s = Trim$(s)
    If Len(s) > maxLen Then s = Left$(s, maxLen)
    ShortIssue = s
End Function


' Diagnostic wrapper: runs AddSORCore and traps ANY error inside VBA
' so no dialog can appear when driven from automation/tests.

' Finds the SOR catalogue file for a contract area in the
' DOWNER_SOR_Codes folder next to the workbook.
Private Function FindSorCatalogue(ByVal folderPath As String, ByVal area As String) As String
    FindSorCatalogue = ""
    Dim roots(1 To 10) As String
    Dim rI As Long
    Dim f As String
    ' candidate locations, in order: next to the workbook, the work
    ' OneDrive layout (SOR files in Downer_Ashok_RAPM_COntact, daily
    ' workbook in Ashok_Daily_Run_Downer_1), then common spots on
    ' this machine (works for any user)
    roots(1) = folderPath & "\DOWNER_SOR_Codes"
    roots(2) = folderPath & "\..\Downer_Ashok_RAPM_COntact"
    roots(3) = Environ$("USERPROFILE") & "\OneDrive - Downer\Downer_Ashok_RAPM_COntact"
    roots(4) = Environ$("USERPROFILE") & "\OneDrive - Downer\Ashok_Daily_Run_Downer_1\DOWNER_SOR_Codes"
    roots(5) = Environ$("USERPROFILE") & "\OneDrive - Downer\DOWNER_SOR_Codes"
    roots(6) = Environ$("USERPROFILE") & "\OneDrive\NOblox\DOWNER_Excel_Macro_Project_1\DOWNER_SOR_Codes"
    roots(7) = Environ$("USERPROFILE") & "\OneDrive\DOWNER_Excel_Macro_Project_1\DOWNER_SOR_Codes"
    roots(8) = Environ$("USERPROFILE") & "\Documents\DOWNER_SOR_Codes"
    roots(9) = Environ$("USERPROFILE") & "\Desktop\DOWNER_SOR_Codes"
    roots(10) = Environ$("USERPROFILE") & "\DOWNER_SOR_Codes"
    Dim pat As String
    If Len(area) = 1 Then
        pat = "\Spotless - Schedule 08 - SoR Catalogue - Area 0" & area & "*.xlsx"
    Else
        pat = "\Spotless - Schedule 08 - SoR Catalogue - Area " & area & "*.xlsx"
    End If
    For rI = 1 To 10
        If Len(roots(rI)) > 0 Then
            TraceLog "FSC: checking " & roots(rI)
            On Error Resume Next
            f = Dir(roots(rI) & pat)
            On Error GoTo 0
            If Len(f) > 0 Then
                TraceLog "FSC: found " & f & " in " & roots(rI)
                FindSorCatalogue = roots(rI) & "\" & f
                Exit Function
            End If
        End If
    Next rI
    TraceLog "FSC: nothing found for area " & area
End Function

' Splits a job description into useful search words (noise removed).
Private Sub BuildKeywords(ByVal txt As String, ByRef kw() As String, ByRef kCnt As Long)
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.IgnoreCase = True
    re.Pattern = "[A-Za-z]{3,}"
    Dim ms As Object, m As Object
    Set ms = re.Execute(txt)
    ReDim kw(0 To ms.Count * 3)  ' room for word + singular + gerund folds
    kCnt = 0
    Dim stops As String
    stops = " the a an and or in on at for to of with from that there was were has have had is " & _
            " are be been this no not reports report reported reporting states tenant tnt name " & _
            " contact unit called advises advised mob mobile phone damage damaged significant " & _
            " minor hp asset none internal common areas front back work working also then just " & _
            " says said states requesting advised states states "
    Dim w As String
    For Each m In ms
        w = LCase$(m.Value)
        If InStr(1, stops, " " & w & " ", vbTextCompare) = 0 Then
            kw(kCnt) = w
            kCnt = kCnt + 1
            ' simple singular / gerund folds: lights->light, leaking->leak
            If Right$(w, 1) = "s" And Len(w) > 4 Then
                kw(kCnt) = Left$(w, Len(w) - 1)
                kCnt = kCnt + 1
            End If
            If Right$(w, 3) = "ing" And Len(w) > 5 Then
                kw(kCnt) = Left$(w, Len(w) - 3)
                kCnt = kCnt + 1
            End If
        End If
    Next
    If kCnt > 12 Then kCnt = 12
End Sub

' Scores one catalogue line against the job keywords. Structured
' fields weigh much more than the long description.
Private Function SorScore(ByRef kw() As String, ByVal kCnt As Long, _
                          ByVal comp As String, ByVal typ As String, ByVal subc As String, _
                          ByVal act As String, ByVal desc As String) As Long
    SorScore = 0
    Dim k As Long, hay As String
    For k = 0 To kCnt - 1
        hay = " " & kw(k) & " "
        If InStr(1, comp, hay, vbTextCompare) > 0 Then
            SorScore = SorScore + 8
        ElseIf InStr(1, subc, hay, vbTextCompare) > 0 Then
            SorScore = SorScore + 6
        ElseIf InStr(1, typ, hay, vbTextCompare) > 0 Then
            SorScore = SorScore + 5
        ElseIf InStr(1, act, hay, vbTextCompare) > 0 Then
            SorScore = SorScore + 3
        ElseIf InStr(1, desc, hay, vbTextCompare) > 0 Then
            SorScore = SorScore + 1
        End If
    Next k
End Function

'===============================================================
' PrepAuditSheet - parameterised version of the old recorded
' AUDITSORT* macros. Works on the ACTIVE sheet, any date, any
' number of rows. Inserts NOTES/SORT, sorts by suburb/street/
' number, highlights duplicate orders, formats.
'===============================================================

Public Sub M9_ExportRouteToMaster()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    If ws Is Nothing Then Exit Sub

    ' pre-fill the date from the sheet name (e.g. 221226ROUTE -> 22/12/2026)
    ' so the right date is always used for the right sheet
    Dim dDefault As String
    dDefault = Format(Date, "dd/mm/yyyy")
    Dim sn As String
    sn = UCase$(ws.Name)
    If Len(sn) >= 8 Then
        Dim ddPart As String, mmPart As String, yyPart As String
        ddPart = Mid$(sn, 1, 2)
        mmPart = Mid$(sn, 3, 2)
        yyPart = Mid$(sn, 5, 2)
        If IsNumeric(ddPart) And IsNumeric(mmPart) And IsNumeric(yyPart) Then
            On Error Resume Next
            Dim tmpD As Date
            tmpD = DateSerial(2000 + CInt(yyPart), CInt(mmPart), CInt(ddPart))
            If Err.Number = 0 Then dDefault = Format$(tmpD, "dd/mm/yyyy")
            On Error GoTo 0
        End If
    End If
    Dim d As String
    d = InputBox("Date for this route export (dd/mm/yyyy):", "Route master", dDefault)
    If StrPtr(d) = 0 Then Exit Sub
    d = Trim$(d)
    If Len(d) = 0 Then d = dDefault

    Dim useExisting As Boolean
    useExisting = (MsgBox("MASTER FILE - what do you want?" & vbCrLf & _
                          "Yes = PICK an existing master (file dialog)" & vbCrLf & _
                          "No  = CREATE a new master (type a name)", _
                          vbYesNo + vbQuestion, "Route master") = vbYes)
    Dim appendMode As Boolean
    appendMode = (MsgBox("Append into the shared ROUTE LOG sheet?" & vbCrLf & _
                         "Yes = one sheet, all dates stacked" & vbCrLf & _
                         "No  = separate worksheet for this date", _
                         vbYesNo + vbQuestion, "Route master") = vbYes)
    Dim mf As String
    mf = ""
    If useExisting Then
        ' file picker for the existing master (start in the master folder)
        Dim fName As Variant
        Dim startDir As String
        On Error Resume Next
        startDir = Environ$("OneDrive") & "\DOWNER_Excel_Macro_Project_1"
        If Dir(startDir, vbDirectory) = "" Then startDir = Environ$("USERPROFILE") & "\OneDrive - Downer\Ashok_Daily_Run_Downer_1"
        If Dir(startDir, vbDirectory) = "" Then startDir = ws.Parent.Path
        ChDir startDir
        On Error GoTo 0
        fName = Application.GetOpenFilename("Excel files (*.xlsx), *.xlsx", , "Pick the master file")
        If VarType(fName) = vbBoolean Then Exit Sub   ' cancelled
        ExportRouteToMasterCore ws, d, False, CStr(fName), appendMode
        Exit Sub
    End If
    mf = InputBox("Name for the new master file:", "Route master", "Route_Master_2.xlsx")
    If StrPtr(mf) = 0 Then Exit Sub
    mf = Trim$(mf)
    If Len(mf) = 0 Then Exit Sub
    If LCase$(Right$(mf, 5)) <> ".xlsx" Then mf = mf & ".xlsx"

    ExportRouteToMasterCore ws, d, False, mf, appendMode
End Sub

Private Sub ExportRouteToMasterCore(ByVal ws As Worksheet, ByVal d As String, Optional ByVal quiet As Boolean = False, Optional ByVal masterFile As String = "", Optional ByVal appendMode As Boolean = False)
    On Error GoTo fail
    TraceLog "ROUTE MASTER: entry date=" & d

    Dim cOrd As Long
    cOrd = FindCol(ws, "Order Number")
    If cOrd = 0 Then
        WarnOrRaise quiet, "This does not look like a route sheet (no 'Order Number' column).", "Route master"
        Exit Sub
    End If
    Dim lastRow As Long, lastCol As Long
    lastRow = ws.Cells(ws.Rows.Count, cOrd).End(xlUp).Row
    If lastRow < 2 Then
        WarnOrRaise quiet, "No data rows found.", "Route master"
        Exit Sub
    End If
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Dim altA As String, altB As String
    altA = Environ$("OneDrive") & "\DOWNER_Excel_Macro_Project_1\Route_Master.xlsx"
    altB = Environ$("USERPROFILE") & "\OneDrive - Downer\Ashok_Daily_Run_Downer_1\Route_Master.xlsx"
    Dim masterPath As String
    If Len(masterFile) > 0 Then
        If InStr(masterFile, "\") > 0 Then
            ' full path from the file picker
            masterPath = masterFile
        Else
            ' new master name -> the machine-level master folder
            Dim mFolder As String
            mFolder = fso.GetParentFolderName(altA)
            If Not fso.FolderExists(mFolder) Then mFolder = fso.GetParentFolderName(altB)
            If Not fso.FolderExists(mFolder) Then mFolder = ws.Parent.Path
            masterPath = mFolder & "\" & masterFile
        End If
    Else
        masterPath = ws.Parent.Path & "\Route_Master.xlsx"
        If Not fso.FileExists(masterPath) Then
            ' fixed machine-level home so every folder shares ONE master
            If fso.FileExists(altA) Then
                masterPath = altA
            ElseIf fso.FileExists(altB) Then
                masterPath = altB
            ElseIf fso.FolderExists(fso.GetParentFolderName(altA)) Then
                masterPath = altA
            ElseIf fso.FolderExists(fso.GetParentFolderName(altB)) Then
                masterPath = altB
            End If
        End If
    End If
    ' safety net: back up the master before touching it
    If fso.FileExists(masterPath) Then
        On Error Resume Next
        fso.CopyFile masterPath, masterPath & ".backup.xlsx", True
        On Error GoTo fail
    End If
    TraceLog "route master file: " & masterPath
    Dim mWb As Workbook
    Dim created As Boolean
    created = False
    If fso.FileExists(masterPath) Then
        Set mWb = Application.Workbooks.Open(masterPath)
        If mWb Is Nothing Then
            WarnOrRaise quiet, "Cannot open the route master:" & vbCrLf & masterPath, "Route master"
            Exit Sub
        End If
        If mWb.ReadOnly Then
            mWb.Close False
            WarnOrRaise quiet, "The route master is open elsewhere (read-only)." & vbCrLf & _
                        "Close Route_Master.xlsx and run M9_ExportRouteToMaster again.", "Route master"
            Exit Sub
        End If
    Else
        Set mWb = Application.Workbooks.Add
        created = True
    End If

    Dim logWs As Worksheet
    If appendMode Then
        ' shared ROUTE LOG sheet - all dates stacked with a Date column
        On Error Resume Next
        Set logWs = mWb.Worksheets("ROUTE LOG")
        On Error GoTo fail
        If logWs Is Nothing Then
            Set logWs = mWb.Worksheets.Add(After:=mWb.Worksheets(mWb.Worksheets.Count))
            logWs.Name = "ROUTE LOG"
            logWs.Cells(1, 1).Value = "Date"
            ws.Range(ws.Cells(1, 1), ws.Cells(1, lastCol)).Copy
            logWs.Cells(1, 2).PasteSpecial xlPasteAll
            Application.CutCopyMode = False
            With logWs.Cells(1, 1)
                .Font.Bold = True
                .Font.Color = RGB(255, 255, 255)
                .Interior.Color = RGB(31, 78, 121)
                .HorizontalAlignment = xlCenter
            End With
        End If
        ' replace this date's rows, then append with full formatting
        Dim logLast As Long
        logLast = logWs.Cells(logWs.Rows.Count, 1).End(xlUp).Row
        Dim dSerial As Double
        dSerial = DateSerialFromText(d)
        Dim rr As Long
        For rr = logLast To 2 Step -1
            If IsNumeric(logWs.Cells(rr, 1).Value2) Then
                If CDbl(logWs.Cells(rr, 1).Value2) = dSerial Then
                    logWs.Rows(rr).Delete
                End If
            End If
        Next rr
        logLast = logWs.Cells(logWs.Rows.Count, 1).End(xlUp).Row

        ' map by header name so sheets with different column counts
        ' merge cleanly - new columns are appended, missing ones stay
        ' empty for the new rows
        Dim hdrDict As Object
        Set hdrDict = CreateObject("Scripting.Dictionary")
        Dim mLastCol As Long
        mLastCol = logWs.Cells(1, logWs.Columns.Count).End(xlToLeft).Column
        Dim mc As Long
        Dim hS As String
        For mc = 2 To mLastCol
            hS = SafeStr(logWs.Cells(1, mc).Value)
            If Len(hS) > 0 And Not hdrDict.Exists(hS) Then hdrDict.Add hS, mc
        Next mc
        Dim colMap() As Long
        ReDim colMap(1 To lastCol)
        Dim sc2 As Long
        For sc2 = 1 To lastCol
            hS = SafeStr(ws.Cells(1, sc2).Value)
            If Len(hS) = 0 Then
                colMap(sc2) = 0
            ElseIf hdrDict.Exists(hS) Then
                colMap(sc2) = hdrDict.Item(hS)
            Else
                mLastCol = mLastCol + 1
                logWs.Cells(1, mLastCol).Value = hS
                logWs.Cells(1, mLastCol).Font.Bold = ws.Cells(1, sc2).Font.Bold
                logWs.Cells(1, mLastCol).Font.Color = ws.Cells(1, sc2).Font.Color
                logWs.Cells(1, mLastCol).Interior.Color = ws.Cells(1, sc2).Interior.Color
                logWs.Cells(1, mLastCol).HorizontalAlignment = xlCenter
                hdrDict.Add hS, mLastCol
                colMap(sc2) = mLastCol
            End If
        Next sc2

        Dim dtVal As Variant
        dtVal = DateSerialFromText(d)
        Dim nRows As Long
        nRows = lastRow - 1
        Dim srcV As Variant
        Dim rr2 As Long
        For rr2 = 2 To lastRow
            logLast = logLast + 1
            logWs.Cells(logLast, 1).Value = dtVal
            For sc2 = 1 To lastCol
                If colMap(sc2) > 0 Then
                    srcV = ws.Cells(rr2, sc2).Value
                    If VarType(srcV) = vbString Then
                        logWs.Cells(logLast, colMap(sc2)).Value = "'" & srcV
                    Else
                        logWs.Cells(logLast, colMap(sc2)).Value = srcV
                    End If
                    ' retain the original cell formatting
                    logWs.Cells(logLast, colMap(sc2)).Interior.Color = ws.Cells(rr2, sc2).Interior.Color
                    logWs.Cells(logLast, colMap(sc2)).Font.Color = ws.Cells(rr2, sc2).Font.Color
                    logWs.Cells(logLast, colMap(sc2)).Font.Bold = ws.Cells(rr2, sc2).Font.Bold
                    logWs.Cells(logLast, colMap(sc2)).NumberFormat = ws.Cells(rr2, sc2).NumberFormat
                End If
            Next sc2
        Next rr2
        logWs.Range("A2:A" & logLast).NumberFormat = "dd/mm/yyyy"
        ' widths per mapped column and row heights
        For sc2 = 1 To lastCol
            If colMap(sc2) > 0 Then logWs.Columns(colMap(sc2)).ColumnWidth = ws.Columns(sc2).ColumnWidth
        Next sc2
        logWs.Rows(1).RowHeight = ws.Rows(1).RowHeight
        Dim rh As Long
        For rh = 1 To nRows
            logWs.Rows(logLast - nRows + rh).RowHeight = ws.Rows(rh + 1).RowHeight
        Next rh
        With logWs.Sort
            .SortFields.Clear
            .SortFields.Add2 Key:=logWs.Range("A2:A" & logLast), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
            .SortFields.Add2 Key:=logWs.Range("B2:B" & logLast), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
            .SetRange logWs.Range(logWs.Cells(1, 1), logWs.Cells(logLast, mLastCol))
            .Header = xlYes
            .MatchCase = False
            .Orientation = xlTopToBottom
            .Apply
        End With
        logWs.Columns("A").ColumnWidth = 12
        ' alternate light blue / light green per day block
        Dim colBlue As Long, colGreen As Long
        colBlue = RGB(189, 215, 238)
        colGreen = RGB(198, 239, 206)
        Dim block As Long
        block = 0
        Dim prevD As Double
        prevD = -1
        Dim ri As Long
        For ri = 2 To logLast
            If IsNumeric(logWs.Cells(ri, 1).Value2) Then
                If CDbl(logWs.Cells(ri, 1).Value2) <> prevD Then
                    block = block + 1
                    prevD = CDbl(logWs.Cells(ri, 1).Value2)
                End If
                If (block Mod 2) = 1 Then
                    logWs.Cells(ri, 1).Interior.Color = colBlue
                Else
                    logWs.Cells(ri, 1).Interior.Color = colGreen
                End If
            End If
        Next ri
        logWs.Range("A1").AutoFilter
        On Error Resume Next
        logWs.Range("A1").Select
        On Error GoTo fail
        GoTo saveMaster
    End If

    ' one worksheet per date inside the master
    Dim sheetName As String
    sheetName = Format$(DateSerialFromText(d), "dd-mm-yyyy")
    On Error Resume Next
    Set logWs = mWb.Worksheets(sheetName)
    On Error GoTo fail
    If logWs Is Nothing Then
        Set logWs = mWb.Worksheets.Add(After:=mWb.Worksheets(mWb.Worksheets.Count))
        logWs.Name = sheetName
    End If

    ' rewrite the sheet with an exact copy - values, formulas,
    ' hyperlinks and ALL formatting look identical to the source
    logWs.Cells.Clear
    ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol)).Copy
    logWs.Range("A1").PasteSpecial xlPasteAll
    logWs.Range("A1").PasteSpecial xlPasteColumnWidths
    Application.CutCopyMode = False
    ' preserve source row heights (widths came with the paste)
    Dim rh2 As Long
    logWs.Rows(1).RowHeight = ws.Rows(1).RowHeight
    For rh2 = 2 To lastRow
        logWs.Rows(rh2).RowHeight = ws.Rows(rh2).RowHeight
    Next rh2
    logWs.Range("A1").AutoFilter
    On Error Resume Next
    logWs.Range("A1").Select
    On Error GoTo fail

saveMaster:
    On Error Resume Next
    mWb.Worksheets("Sheet1").Delete
    On Error GoTo fail
    If created Then
        On Error Resume Next
        mWb.SaveAs masterPath, 51
        If Err.Number <> 0 Then
            On Error GoTo fail
            WarnOrRaise quiet, "Could not save the route master:" & vbCrLf & masterPath, "Route master"
            mWb.Close False
            Exit Sub
        End If
        On Error GoTo fail
    Else
        mWb.Save
    End If
    mWb.Close False

    TraceLog "route master: exported " & lastRow - 1 & " rows for " & d & " into sheet " & sheetName
    If Not quiet Then
        If appendMode Then
            MsgBox "Appended " & lastRow - 1 & " rows for " & d & " to the ROUTE LOG sheet.", _
                   vbInformation, "Route master"
        Else
            MsgBox "Exported " & lastRow - 1 & " rows for " & d & "." & vbCrLf & _
                   "Sheet """ & sheetName & """ in the master has been updated.", _
                   vbInformation, "Route master"
        End If
    End If

    Exit Sub

fail:
    TraceLog "ROUTE MASTER FAIL: " & Err.Number & " " & Err.Description & " (line " & Erl & ")"
    If quiet Then
        Err.Raise Err.Number, "RouteExtractor", Err.Description
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "Route master"
    End If
End Sub

Public Sub M10_MarkEasyJobs()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    If ws Is Nothing Then Exit Sub
    MarkEasyJobsCore ws, False
End Sub

Private Sub MarkEasyJobsCore(ByVal ws As Worksheet, Optional ByVal quiet As Boolean = False)
    On Error GoTo fail
    Dim cJob As Long
    cJob = FindCol(ws, "Task Title / Work Description")
    If cJob = 0 Then
        WarnOrRaise quiet, "No 'Task Title / Work Description' column on this sheet." & vbCrLf & _
                    "Run this on the route sheet created by M1_ExtractRouteSheet.", "Mark easy jobs"
        Exit Sub
    End If
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, cJob).End(xlUp).Row
    If lastRow < 2 Then Exit Sub

    ' Miguel's shortlist rule: quick one-visit jobs (taps, lights,
    ' locks, handles, small leaks...) vs complex/urgent ones
    Dim easyWords As Variant
    easyWords = Array("tap", "taps", "tapware", "water tap", "washer", "washers", "dripping", _
                      "drips", "spout", "leaking", "leak", "lock", "locks", "latch", "handle", _
                      "hinge", "hinges", "gate", "back yard", "front yard", "rear yard", _
                      "shower head", "flush", "button", "window", "windows", "cupboard", _
                      "pantry", "rehang", "realign", "cistern", "plug", "light fitting", _
                      "light switch", "door light", "light", "screen door", "door jamb", "door frame")
    Dim hardWords As Variant
    hardWords = Array("fuse", "spark", "burnt", "burning", "mould", "mold", "carpet", "rot", _
                      "trip hazard", "pas", "gain entry", "locksmith", "excavate", _
                      "underground", "hws", "hot water", "air con", "fence", "roof", "ceiling", _
                      "structural", "cracked", "sharp", "risk", "disabled", "safety", "asbestos", _
                      "blocked", "mains", "short circuit", "floor", _
                      "off the tracks", "tracks", "detached", "snapped", "must call", "dead", _
                      "banging", "noise", "drain", "supply")

    Dim i As Long
    Dim t As String
    Dim w As Variant
    Dim easyHit As Boolean
    Dim hardHit As Boolean
    Dim marked As Long
    ' clear previous greens so re-runs stay clean
    ws.Range(ws.Cells(2, cJob), ws.Cells(lastRow, cJob)).Interior.ColorIndex = 0
    For i = 2 To lastRow
        t = LCase$(SafeStr(ws.Cells(i, cJob).Value))
        easyHit = False
        hardHit = False
        For Each w In hardWords
            If InStr(1, t, CStr(w), vbTextCompare) > 0 Then
                hardHit = True
                Exit For
            End If
        Next w
        If Not hardHit Then
            For Each w In easyWords
                If InStr(1, t, CStr(w), vbTextCompare) > 0 Then
                    easyHit = True
                    Exit For
                End If
            Next w
        End If
        If easyHit And Not hardHit And Len(t) <= 280 Then
            ws.Cells(i, cJob).Interior.Color = RGB(198, 239, 206)
            marked = marked + 1
        End If
    Next i

    If Not quiet Then
        MsgBox "Marked " & marked & " easy jobs in GREEN (quick one-visit jobs)." & vbCrLf & _
               "Filter the column by colour to shortlist them for calling.", _
               vbInformation, "Mark easy jobs"
    End If
    Exit Sub

fail:
    TraceLog "MARK EASY FAIL: " & Err.Number & " " & Err.Description & " (line " & Erl & ")"
    If quiet Then
        Err.Raise Err.Number, "RouteExtractor", Err.Description
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "Mark easy jobs"
    End If
End Sub

Public Sub M11_SetCallStatus()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    If ws Is Nothing Then Exit Sub

    Dim cStat As Long
    cStat = FindCol(ws, "STATUS")
    If cStat = 0 Then
        MsgBox "No 'STATUS' column on this sheet." & vbCrLf & _
               "Run this on the route sheet created by M1_ExtractRouteSheet.", _
               vbExclamation, "Call status"
        Exit Sub
    End If

    ' the status list is PERMANENT - edits in this dialog are saved
    ' and appear next time (stored per user in Windows settings)
    Dim opts As String
    opts = GetSetting("RouteExtractor", "Statuses", "List", _
                      "Fail, Pass, Voicemail, Not Home, Blank, Booked, Already Checked, Call Not Connecting, WIP")
    opts = InputBox("STATUS options (comma separated - your edits are remembered):", _
                    "Call status", opts)
    If StrPtr(opts) = 0 Then Exit Sub
    opts = Trim$(opts)
    If Len(opts) = 0 Then Exit Sub
    SaveSetting "RouteExtractor", "Statuses", "List", opts

    Dim choice As String
    choice = InputBox("Which status? (pick one from: " & opts & ")", "Call status", "Pass")
    If StrPtr(choice) = 0 Then Exit Sub
    choice = Trim$(choice)
    If Len(choice) = 0 Then Exit Sub

    ' apply to every selected STATUS cell (select the cell(s) first)
    Dim sel As Range
    Set sel = Selection
    Dim cell As Range
    Dim applied As Long
    For Each cell In sel
        If cell.Column = cStat And cell.Row >= 2 Then
            If StrComp(choice, "Blank", vbTextCompare) = 0 Then
                cell.Value = ""
            Else
                cell.Value = choice
            End If
            applied = applied + 1
        End If
    Next cell
    If applied = 0 Then
        MsgBox "No STATUS cells selected - click the job's STATUS cell first, then run M11 again.", _
               vbExclamation, "Call status"
    Else
        MsgBox "Set " & applied & " cell(s) to """ & choice & """.", vbInformation, "Call status"
    End If
End Sub

Public Sub M12_FixPhones()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    If ws Is Nothing Then Exit Sub
    FixPhonesCore ws, False
End Sub

Private Sub FixPhonesCore(ByVal ws As Worksheet, Optional ByVal quiet As Boolean = False)
    On Error GoTo fail
    Dim cPhone As Long, cJob As Long
    cPhone = FindCol(ws, "Phone")
    cJob = FindCol(ws, "Task Title / Work Description")
    If cPhone = 0 Then
        WarnOrRaise quiet, "No 'Phone' column on this sheet.", "Fix phones"
        Exit Sub
    End If
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, cPhone).End(xlUp).Row
    If lastRow < 2 Then Exit Sub

    Dim i As Long
    Dim num As String
    Dim fixed As Long
    For i = 2 To lastRow
        num = NormalizePhone(SafeStr(ws.Cells(i, cPhone).Value2))
        If Len(num) = 0 And cJob > 0 Then
            ' the phone is missing in the column - pull it from the job text
            num = NormalizePhone(ExtractPhone(SafeStr(ws.Cells(i, cJob).Value)))
        End If
        If Len(num) > 0 Then
            ws.Cells(i, cPhone).Formula = "=HYPERLINK(""tel:" & num & """,""" & num & """)"
            fixed = fixed + 1
        End If
    Next i

    If Not quiet Then
        MsgBox "Fixed " & fixed & " phone cells into click-to-call links." & vbCrLf & _
               "Any rows still blank have no phone in the job text either.", _
               vbInformation, "Fix phones"
    End If
    Exit Sub

fail:
    TraceLog "FIX PHONES FAIL: " & Err.Number & " " & Err.Description & " (line " & Erl & ")"
    If quiet Then
        Err.Raise Err.Number, "RouteExtractor", Err.Description
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "Fix phones"
    End If
End Sub

' Turns messy phone text into a clean 10-digit 04/02 number.
Private Function NormalizePhone(ByVal s As String) As String
    NormalizePhone = ""
    If Len(s) = 0 Then Exit Function
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.Pattern = "\D"
    Dim out As String
    out = re.Replace(s, "")
    ' +61 / 61 country code -> local 0 prefix
    If Left$(out, 2) = "61" And Len(out) = 11 Then out = "0" & Mid$(out, 3)
    If Len(out) = 10 And (Left$(out, 2) = "04" Or Left$(out, 2) = "02") Then
        NormalizePhone = out
    ElseIf Len(out) = 9 And (Left$(out, 1) = "4" Or Left$(out, 1) = "2") Then
        ' dropped leading zero (copied from WMS) - restore it
        NormalizePhone = "0" & out
    End If
End Function

Public Sub M13_FixWorkOrders()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    If ws Is Nothing Then Exit Sub
    FixWorkOrdersCore ws, False
End Sub

Private Sub FixWorkOrdersCore(ByVal ws As Worksheet, Optional ByVal quiet As Boolean = False)
    On Error GoTo fail
    Dim cOrd As Long
    cOrd = FindCol(ws, "Order Number")
    If cOrd = 0 Then
        WarnOrRaise quiet, "No 'Order Number' column on this sheet.", "Fix work orders"
        Exit Sub
    End If
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, cOrd).End(xlUp).Row
    If lastRow < 2 Then Exit Sub

    ' force every work-order cell to TEXT so the leading zero
    ' survives click-and-copy (numeric cells from a paste lose it)
    Dim i As Long
    Dim v As Variant
    Dim s As String
    Dim digits As String
    Dim fixed As Long
    For i = 2 To lastRow
        v = ws.Cells(i, cOrd).Value2
        s = Trim$(SafeStr(v))
        If Len(s) > 0 Then
            If IsNumeric(s) Then
                digits = s
                If InStr(digits, ".") > 0 Then digits = Left$(digits, InStr(digits, ".") - 1)
                Do While Len(digits) < 8
                    digits = "0" & digits
                Loop
                ws.Cells(i, cOrd).Value = "'" & digits
                fixed = fixed + 1
            ElseIf StrComp(s, SafeStr(ws.Cells(i, cOrd).Value), vbTextCompare) <> 0 Or ws.Cells(i, cOrd).NumberFormat <> "@" Then
                ws.Cells(i, cOrd).Value = "'" & s
                fixed = fixed + 1
            End If
        End If
    Next i

    ' freeze the header row AND the columns through the work-order column
    On Error Resume Next
    ws.Activate
    ws.Cells(2, cOrd + 1).Select
    ActiveWindow.FreezePanes = True
    ws.Cells(1, 1).Select
    On Error GoTo fail

    If Not quiet Then
        MsgBox "Fixed " & fixed & " work-order cells to text (zeros preserved on copy)." & vbCrLf & _
               "The work-order column is now frozen in view.", vbInformation, "Fix work orders"
    End If
    Exit Sub

fail:
    TraceLog "FIX WORKORDERS FAIL: " & Err.Number & " " & Err.Description & " (line " & Erl & ")"
    If quiet Then
        Err.Raise Err.Number, "RouteExtractor", Err.Description
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "Fix work orders"
    End If
End Sub

Private Function PhoneMatch(ByVal a As String, ByVal b As String) As Boolean
    PhoneMatch = False
    If Len(a) = 0 Or Len(b) = 0 Then Exit Function
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.Pattern = "\D"
    a = re.Replace(a, "")
    b = re.Replace(b, "")
    If Len(a) >= 9 And Len(b) >= 9 Then
        PhoneMatch = (Right$(a, 9) = Right$(b, 9))
    Else
        PhoneMatch = (a = b)
    End If
End Function
Public Sub M14_LookupWorkOrder()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    If ws Is Nothing Then Exit Sub

    Dim ord As String
    ord = InputBox("Work order number OR phone number to look up in the route master:", "Work order lookup")
    If StrPtr(ord) = 0 Then Exit Sub
    ord = Trim$(ord)
    If Len(ord) = 0 Then Exit Sub
    If IsNumeric(ord) Then
        Do While Len(ord) < 8
            ord = "0" & ord
        Loop
    End If

    ' which worksheet should receive the details (active sheet by default)
    Dim targetName As String
    targetName = InputBox("Copy the details into which worksheet?", "Work order lookup", ws.Name)
    If StrPtr(targetName) = 0 Then Exit Sub
    targetName = Trim$(targetName)
    If Len(targetName) > 0 Then
        Dim wT As Workbook
        Dim wsT As Worksheet
        Set wsT = Nothing
        For Each wT In Application.Workbooks
            On Error Resume Next
            Set wsT = wT.Worksheets(targetName)
            On Error GoTo 0
            If Not wsT Is Nothing Then
                Set ws = wsT
                Exit For
            End If
        Next wT
    End If

    LookupWorkOrderCore ws, ord, False
End Sub

Private Sub LookupWorkOrderCore(ByVal ws As Worksheet, ByVal ord As String, Optional ByVal quiet As Boolean = False)
    On Error GoTo fail
    ' the details must land on the user's ROUTE sheet, never on the
    ' master log - a master has a Date column, a route sheet does not
    If FindCol(ws, "Order Number") = 0 Or FindCol(ws, "Date") > 0 Then
        Dim w3 As Workbook
        Dim w4 As Worksheet
        Dim alt As Worksheet
        Set alt = Nothing
        For Each w3 In Application.Workbooks
            For Each w4 In w3.Worksheets
                If FindCol(w4, "Order Number") > 0 And FindCol(w4, "Date") = 0 Then
                    Set alt = w4
                    Exit For
                End If
            Next w4
            If Not alt Is Nothing Then Exit For
        Next w3
        If Not alt Is Nothing Then Set ws = alt
    End If

    Dim tOrd As Long, tStat As Long, tAppt As Long, tName As Long, tPhone As Long
    tOrd = FindCol(ws, "Order Number")
    tStat = FindCol(ws, "STATUS")
    tAppt = FindCol(ws, "APPOINTMENT")
    tName = FindCol(ws, "Name")
    tPhone = FindCol(ws, "Phone")
    If tOrd = 0 Then
        WarnOrRaise quiet, "This does not look like a route sheet (no 'Order Number' column).", "Work order lookup"
        Exit Sub
    End If

    ' find the route master among the open workbooks (ROUTE LOG first,
    ' then any other sheet with an Order Number + STATUS header)
    Dim w As Workbook
    Dim logWs As Worksheet
    Set logWs = Nothing
    For Each w In Application.Workbooks
        On Error Resume Next
        Set logWs = w.Worksheets("ROUTE LOG")
        On Error GoTo fail
        If Not logWs Is Nothing Then Exit For
    Next w
    If logWs Is Nothing Then
        Dim w2 As Worksheet
        For Each w In Application.Workbooks
            For Each w2 In w.Worksheets
                If Not (w2 Is ws) Then
                    If FindCol(w2, "Order Number") > 0 And FindCol(w2, "STATUS") > 0 Then
                        Set logWs = w2
                        Exit For
                    End If
                End If
            Next w2
            If Not logWs Is Nothing Then Exit For
        Next w
    End If
    If logWs Is Nothing Then
        WarnOrRaise quiet, "No open route master found (ROUTE LOG sheet)." & vbCrLf & _
                    "Open the route master file and run again.", "Work order lookup"
        Exit Sub
    End If

    Dim mOrd As Long, mStat As Long, mAppt As Long, mName As Long, mPhone As Long
    mOrd = FindCol(logWs, "Order Number")
    mStat = FindCol(logWs, "STATUS")
    mAppt = FindCol(logWs, "APPOINTMENT")
    mName = FindCol(logWs, "Name")
    mPhone = FindCol(logWs, "Phone")
    If mOrd = 0 Then
        WarnOrRaise quiet, "The master sheet has no 'Order Number' column.", "Work order lookup"
        Exit Sub
    End If

    ' latest row with this order number
    Dim lastR As Long
    lastR = logWs.Cells(logWs.Rows.Count, mOrd).End(xlUp).Row
    Dim i As Long
    Dim fStat As String, fAppt As String, fName As String, fPhone As String
    Dim fOrd As String
    Dim fDate As String
    fStat = "" : fAppt = "" : fName = "" : fPhone = "" : fOrd = ""
    Dim found As Boolean
    found = False
    For i = lastR To 2 Step -1
        If StrComp(Trim$(SafeStr(logWs.Cells(i, mOrd).Value2)), ord, vbTextCompare) = 0 Then
            found = True
            ' newest non-empty value per field (older days fill the gaps)
            If Len(fOrd) = 0 And mOrd > 0 Then fOrd = SafeStr(logWs.Cells(i, mOrd).Value2)
            If Len(fStat) = 0 And mStat > 0 Then fStat = SafeStr(logWs.Cells(i, mStat).Value2)
            If Len(fAppt) = 0 And mAppt > 0 Then fAppt = SafeStr(logWs.Cells(i, mAppt).Value2)
            If Len(fName) = 0 And mName > 0 Then fName = SafeStr(logWs.Cells(i, mName).Value2)
            If Len(fPhone) = 0 And mPhone > 0 Then fPhone = SafeStr(logWs.Cells(i, mPhone).Value2)
            If Len(fDate) = 0 Then
                If IsNumeric(logWs.Cells(i, 1).Value2) Then
                    fDate = Format$(CDate(logWs.Cells(i, 1).Value2), "dd/mm/yyyy")
                End If
                If Len(fDate) = 0 Then fDate = logWs.Name
            End If
        End If
    Next i
    If Not found Then
        ' try the phone number instead
        mPhone = FindCol(logWs, "Phone")
        If mPhone > 0 Then
            For i = lastR To 2 Step -1
                If PhoneMatch(SafeStr(logWs.Cells(i, mPhone).Value2), ord) Then
                    found = True
                    If Len(fOrd) = 0 And mOrd > 0 Then fOrd = SafeStr(logWs.Cells(i, mOrd).Value2)
                    If Len(fStat) = 0 And mStat > 0 Then fStat = SafeStr(logWs.Cells(i, mStat).Value2)
                    If Len(fAppt) = 0 And mAppt > 0 Then fAppt = SafeStr(logWs.Cells(i, mAppt).Value2)
                    If Len(fName) = 0 And mName > 0 Then fName = SafeStr(logWs.Cells(i, mName).Value2)
                    If Len(fDate) = 0 Then
                        If IsNumeric(logWs.Cells(i, 1).Value2) Then
                            fDate = Format$(CDate(logWs.Cells(i, 1).Value2), "dd/mm/yyyy")
                        End If
                        If Len(fDate) = 0 Then fDate = logWs.Name
                    End If
                End If
            Next i
        End If
    End If
    If Not found Then
        If Not quiet Then MsgBox "Work order / phone " & ord & " was not found in the route master.", vbExclamation, "Work order lookup"
        Exit Sub
    End If

    ' fill the matching row in the active route sheet (non-empty only)
    Dim tLast As Long
    tLast = ws.Cells(ws.Rows.Count, tOrd).End(xlUp).Row
    Dim filled As Long
    filled = 0
    For i = 2 To tLast
        Dim rowHit As Boolean
        rowHit = (StrComp(Trim$(SafeStr(ws.Cells(i, tOrd).Value2)), ord, vbTextCompare) = 0)
        If Not rowHit And tPhone > 0 Then
            rowHit = PhoneMatch(SafeStr(ws.Cells(i, tPhone).Value2), ord)
        End If
        If rowHit Then
            If tOrd > 0 And Len(SafeStr(ws.Cells(i, tOrd).Value2)) = 0 And Len(fOrd) > 0 Then
                ws.Cells(i, tOrd).Value = "'" & fOrd
                filled = filled + 1
            End If
            If tStat > 0 And Len(fStat) > 0 Then
                ws.Cells(i, tStat).Value = fStat
                filled = filled + 1
            End If
            If tAppt > 0 And Len(fAppt) > 0 Then
                ws.Cells(i, tAppt).Value = fAppt
                filled = filled + 1
            End If
            If tName > 0 And Len(fName) > 0 Then
                ws.Cells(i, tName).Value = fName
                filled = filled + 1
            End If
            If tPhone > 0 And Len(fPhone) > 0 Then
                ws.Cells(i, tPhone).Value = fPhone
                filled = filled + 1
            End If
            ' note which date this came from in a cell comment
            On Error Resume Next
            ws.Cells(i, tOrd).ClearComments
            ws.Cells(i, tOrd).AddComment "From route log " & fDate
            On Error GoTo fail
            Exit For
        End If
    Next i

    If filled = 0 Then
        If Not quiet Then MsgBox "Order " & ord & " is in the master but not on this sheet.", vbExclamation, "Work order lookup"
    Else
        If Not quiet Then
            MsgBox "Filled " & filled & " cell(s) for order " & ord & ":" & vbCrLf & _
                   "STATUS: " & fStat & vbCrLf & "APPOINTMENT: " & fAppt & vbCrLf & _
                   "NAME: " & fName & vbCrLf & "PHONE: " & fPhone, _
                   vbInformation, "Work order lookup"
        End If
    End If
    Exit Sub

fail:
    TraceLog "LOOKUP FAIL: " & Err.Number & " " & Err.Description & " (line " & Erl & ")"
    If quiet Then
        Err.Raise Err.Number, "RouteExtractor", Err.Description
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "Work order lookup"
    End If
End Sub



Public Sub M16_EmailWorkOrder()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    If ws Is Nothing Then Exit Sub

    Dim ord As String
    ord = InputBox("Work order number for the email:", "Work order email")
    If StrPtr(ord) = 0 Then Exit Sub
    ord = Trim$(ord)
    If Len(ord) = 0 Then Exit Sub
    If IsNumeric(ord) Then
        Do While Len(ord) < 8
            ord = "0" & ord
        Loop
    End If

    ' find the row on the active sheet (or the open route master)
    Dim w As Workbook
    Dim s As Worksheet
    Dim cOrd As Long, cAddr As Long, cSub As Long, cJob As Long
    Set s = Nothing
    For Each w In Application.Workbooks
        For Each s In w.Worksheets
            cOrd = FindCol(s, "Order Number")
            If cOrd > 0 Then
                Dim lr As Long, i As Long
                lr = s.Cells(s.Rows.Count, cOrd).End(xlUp).Row
                For i = 2 To lr
                    If StrComp(Trim$(SafeStr(s.Cells(i, cOrd).Value2)), ord, vbTextCompare) = 0 Then
                        Exit For
                    End If
                Next i
                If i <= lr Then Exit For
            End If
        Next s
        If Not s Is Nothing And i <= lr Then Exit For
    Next w
    If s Is Nothing Or i > lr Then
        MsgBox "Work order " & ord & " was not found on any open sheet.", vbExclamation, "Work order email"
        Exit Sub
    End If

    cAddr = FindCol(s, "Address")
    cSub = FindCol(s, "Building Suburb")
    cJob = FindCol(s, "Task Title / Work Description")
    Dim addr As String, suburb As String, issue As String
    addr = ""
    suburb = ""
    issue = ""
    If cAddr > 0 Then addr = SafeStr(s.Cells(i, cAddr).Value2)
    If cSub > 0 Then suburb = SafeStr(s.Cells(i, cSub).Value2)
    If cJob > 0 Then issue = SafeStr(s.Cells(i, cJob).Value2)

    Dim mapsLink As String
    mapsLink = "https://www.google.com/maps/search/?api=1&query=" & _
               Application.WorksheetFunction.EncodeURL(addr & ", " & suburb & " NSW Australia")

    ' build the Outlook draft
    Dim ol As Object
    Dim mail As Object
    On Error Resume Next
    Set ol = CreateObject("Outlook.Application")
    If ol Is Nothing Then
        MsgBox "Outlook is not available on this machine.", vbExclamation, "Work order email"
        Exit Sub
    End If
    On Error GoTo 0
    Set mail = ol.CreateItem(0)   ' olMailItem

    mail.Subject = "WO " & ord & " <> location " & addr & " " & suburb
    mail.CC = "RAPM.QualityAssurance@spotless.com.au"
    Dim html As String
    html = "Dear team,<br><br>" & _
           "Hope you are well.<br><br>" & _
           "Observation:<br><br>" & _
           "As promised the details of the job are below<br><br>" & _
           "During our review of <b>WO " & ord & "</b>, we identified the following issue that requires rectification:<br><br>" & _
           "<b>Issue:</b> " & issue & "<br>" & _
           "<b>Location:</b> <a href=""" & mapsLink & """>" & addr & "</a> " & suburb & "<br><br>" & _
           "It is ideal to have this addressed in next 24-48 hours<br><br>" & _
           "You can <span style=""background-color:#FFFF00;"">reply all</span> this email to help provide the details from your perspective or details of completion along with any photos that you want to attach<br><br>" & _
           "I hope this helps"
    mail.HTMLBody = html
    mail.Display

    MsgBox "Outlook draft created for WO " & ord & "." & vbCrLf & _
           "Edit the Issue line if needed, then send.", vbInformation, "Work order email"
End Sub

Public Sub M17_FindInMaster()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    If ws Is Nothing Then Exit Sub

    Dim ord As String
    ord = InputBox("Work order number OR phone number to find in the route master:", "Find in master")
    If StrPtr(ord) = 0 Then Exit Sub
    ord = Trim$(ord)
    If Len(ord) = 0 Then Exit Sub
    If IsNumeric(ord) Then
        Do While Len(ord) < 8
            ord = "0" & ord
        Loop
    End If

    Dim masterOnly As Boolean
    masterOnly = (MsgBox("Search in the MASTER only?" & vbCrLf & _
                         "Yes = master (ROUTE LOG / dated sheets)" & vbCrLf & _
                         "No  = all open sheets", _
                         vbYesNo + vbQuestion, "Find in master") = vbYes)

    FindInMasterCore ws, ord, False, masterOnly
End Sub

Private Sub FindInMasterCore(ByVal ws As Worksheet, ByVal ord As String, Optional ByVal quiet As Boolean = False, Optional ByVal masterOnly As Boolean = True)
    On Error GoTo fail
    ' locate the route master among the open workbooks
    Dim w As Workbook
    Dim logWs As Worksheet
    Set logWs = Nothing
    For Each w In Application.Workbooks
        On Error Resume Next
        Set logWs = w.Worksheets("ROUTE LOG")
        On Error GoTo fail
        If Not logWs Is Nothing Then Exit For
    Next w
    If logWs Is Nothing Then
        Dim w2 As Worksheet
        For Each w In Application.Workbooks
            For Each w2 In w.Worksheets
                If masterOnly Then
                    ' dated master sheets only (e.g. 22-12-2026)
                    If w2.Name Like "##-##-####" And FindCol(w2, "Order Number") > 0 Then
                        Set logWs = w2
                        Exit For
                    End If
                Else
                    ' any sheet with the route columns
                    If FindCol(w2, "Order Number") > 0 And FindCol(w2, "Phone") > 0 Then
                        Set logWs = w2
                        Exit For
                    End If
                End If
            Next w2
            If Not logWs Is Nothing Then Exit For
        Next w
    End If
    If logWs Is Nothing Then
        WarnOrRaise quiet, "No open route master found." & vbCrLf & _
                    "Open the route master file and run again.", "Find in master"
        Exit Sub
    End If

    Dim mOrd As Long, mPhone As Long
    mOrd = FindCol(logWs, "Order Number")
    mPhone = FindCol(logWs, "Phone")
    If mOrd = 0 And mPhone = 0 Then
        WarnOrRaise quiet, "The master sheet has no Order Number or Phone column.", "Find in master"
        Exit Sub
    End If

    ' highlight every matching cell in yellow - no data is copied
    Dim lastR As Long
    lastR = logWs.Cells(logWs.Rows.Count, mOrd).End(xlUp).Row
    Dim i As Long
    Dim cnt As Long
    Dim firstRow As Long
    Dim firstCol As Long
    firstRow = 0
    For i = 2 To lastR
        If mOrd > 0 And StrComp(Trim$(SafeStr(logWs.Cells(i, mOrd).Value2)), ord, vbTextCompare) = 0 Then
            logWs.Cells(i, mOrd).Interior.Color = RGB(255, 255, 0)
            cnt = cnt + 1
            If firstRow = 0 Then
                firstRow = i
                firstCol = mOrd
            End If
        ElseIf mPhone > 0 And PhoneMatch(SafeStr(logWs.Cells(i, mPhone).Value2), ord) Then
            logWs.Cells(i, mPhone).Interior.Color = RGB(255, 255, 0)
            cnt = cnt + 1
            If firstRow = 0 Then
                firstRow = i
                firstCol = mPhone
            End If
        End If
    Next i

    If cnt = 0 Then
        If Not quiet Then MsgBox "Work order / phone " & ord & " was not found in the route master.", vbExclamation, "Find in master"
        Exit Sub
    End If
    ' jump to the first found cell
    On Error Resume Next
    logWs.Activate
    Application.Goto logWs.Cells(firstRow, firstCol), True
    On Error GoTo fail
    If Not quiet Then
        MsgBox "Found " & cnt & " row(s) for " & ord & " - highlighted YELLOW in the master.", _
               vbInformation, "Find in master"
    End If
    Exit Sub

fail:
    TraceLog "FIND IN MASTER FAIL: " & Err.Number & " " & Err.Description & " (line " & Erl & ")"
    If quiet Then
        Err.Raise Err.Number, "RouteExtractor", Err.Description
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "Find in master"
    End If
End Sub

Public Sub M8_PrepAuditSheet()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    If ws Is Nothing Then Exit Sub
    If MsgBox("Prepare audit sheet """ & ws.Name & """?" & vbCrLf & vbCrLf & _
              "1. Inserts NOTES / SORT columns (if missing)" & vbCrLf & _
              "2. Sorts by suburb, street, street number" & vbCrLf & _
              "3. Highlights duplicate orders, addresses and titles" & vbCrLf & _
              "4. Adds borders, autofilter and frozen header row", _
              vbYesNo + vbQuestion, "Prep audit sheet") <> vbYes Then Exit Sub
    PrepSheet ws
End Sub

Private Sub PrepSheet(ByVal ws As Worksheet, Optional ByVal quiet As Boolean = False)
    On Error GoTo fail
    Application.ScreenUpdating = False

    Dim cOrder As Long, cAddr As Long, cSuburb As Long, cTitle As Long, cPRN As Long, cAlert As Long
    cOrder = FindCol(ws, "Order_Number")
    cAddr = FindCol(ws, "Address")
    cSuburb = FindCol(ws, "Building Suburb")
    cTitle = FindCol(ws, "Task Title")
    cPRN = FindCol(ws, "PRN")
    cAlert = FindCol(ws, "Alert")
    If cOrder = 0 Or cAddr = 0 Or cSuburb = 0 Then
        WarnOrRaise quiet, "Required columns not found in row 1: Order_Number / Address / Building Suburb", _
                    "Prep audit sheet"
        GoTo cleanup
    End If

    ' --- insert NOTES / SORT before Alert (or Order_Number) ---
    If FindCol(ws, "NOTES") = 0 Then
        Dim insertAt As Long
        insertAt = IIf(cAlert > 0, cAlert, cOrder)
        ws.Columns(insertAt).Insert Shift:=xlToRight
        ws.Cells(1, insertAt).Value = "NOTES"
        ws.Columns(insertAt + 1).Insert Shift:=xlToRight
        ws.Cells(1, insertAt + 1).Value = "SORT"
        cOrder = FindCol(ws, "Order_Number")
        cAddr = FindCol(ws, "Address")
        cSuburb = FindCol(ws, "Building Suburb")
        cTitle = FindCol(ws, "Task Title")
        cPRN = FindCol(ws, "PRN")
    End If

    Dim lastRow As Long, lastCol As Long
    lastRow = ws.Cells(ws.Rows.Count, cOrder).End(xlUp).Row
    If lastRow < 2 Then
        WarnOrRaise quiet, "No data rows found.", "Prep audit sheet"
        GoTo cleanup
    End If
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    ' --- helper sort keys in two columns past the data ---
    Dim kStreet As Long, kNum As Long
    kStreet = lastCol + 1
    kNum = lastCol + 2
    ws.Cells(1, kStreet).Value = "_street"
    ws.Cells(1, kNum).Value = "_num"
    Dim i As Long
    Dim streetName As String, streetNum As Double, unitKey As String
    For i = 2 To lastRow
        ParseAddress CStr(ws.Cells(i, cAddr).Value2), streetName, streetNum, unitKey
        ws.Cells(i, kStreet).Value = streetName
        ws.Cells(i, kNum).Value = streetNum
    Next i

    ' --- sort ---
    With ws.Sort
        .SortFields.Clear
        .SortFields.Add2 Key:=ws.Range(ws.Cells(2, cSuburb), ws.Cells(lastRow, cSuburb)), _
                         SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        .SortFields.Add2 Key:=ws.Range(ws.Cells(2, kStreet), ws.Cells(lastRow, kStreet)), _
                         SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        .SortFields.Add2 Key:=ws.Range(ws.Cells(2, kNum), ws.Cells(lastRow, kNum)), _
                         SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        If cPRN > 0 Then
            .SortFields.Add2 Key:=ws.Range(ws.Cells(2, cPRN), ws.Cells(lastRow, cPRN)), _
                             SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortTextAsNumbers
        End If
        .SetRange ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, kNum))
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .Apply
    End With
    ws.Columns(kStreet).Resize(, 2).Delete Shift:=xlToLeft

    ' --- duplicate highlighting (same as the old recorded macros) ---
    Dim dupRng As Range
    Set dupRng = ws.Range(ws.Cells(2, cOrder), ws.Cells(lastRow, cOrder))
    Set dupRng = Union(dupRng, ws.Range(ws.Cells(2, cAddr), ws.Cells(lastRow, cAddr)))
    If cTitle > 0 Then Set dupRng = Union(dupRng, ws.Range(ws.Cells(2, cTitle), ws.Cells(lastRow, cTitle)))
    dupRng.FormatConditions.Delete
    dupRng.FormatConditions.AddUniqueValues
    dupRng.FormatConditions(1).SetFirstPriority
    dupRng.FormatConditions(1).DupeUnique = xlDuplicate
    dupRng.FormatConditions(1).Font.Color = -16383844
    dupRng.FormatConditions(1).Interior.Color = 13551615
    dupRng.FormatConditions(1).StopIfTrue = False

    ' --- presentation ---
    With ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol))
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .VerticalAlignment = xlTop
        .HorizontalAlignment = xlLeft
    End With
    If cTitle > 0 Then
        ws.Columns(cTitle).ColumnWidth = 60
        ws.Columns(cTitle).WrapText = True
    End If
    ws.Range(ws.Cells(1, 1), ws.Cells(1, lastCol)).AutoFilter
    On Error Resume Next
    ws.Activate
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
    ws.Range("A1").Select
    On Error GoTo fail

    If Not quiet Then
        MsgBox "Audit sheet prepared: " & lastRow - 1 & " rows sorted and formatted.", _
               vbInformation, "Prep audit sheet"
    End If

cleanup:
    Application.ScreenUpdating = True
    Exit Sub
fail:
    Application.ScreenUpdating = True
    If quiet Then
        Err.Raise Err.Number, "RouteExtractor", Err.Description
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "Prep audit sheet"
    End If
End Sub

'===============================================================
' Helpers
'===============================================================

Private Function GetDataWorkbook() As Workbook
    If Not ActiveWorkbook Is Nothing Then
        If Not FindSourceSheet(ActiveWorkbook) Is Nothing Then
            Set GetDataWorkbook = ActiveWorkbook
            Exit Function
        End If
    End If
    Dim f As Variant
    f = Application.GetOpenFilename("Excel Files (*.xls*), *.xls*", , _
                                    "Select the Inspections Data workbook")
    If VarType(f) = vbBoolean Then Exit Function       ' Cancel
    Dim wb As Workbook
    For Each wb In Application.Workbooks
        If StrComp(wb.FullName, f, vbTextCompare) = 0 Then
            Set GetDataWorkbook = wb
            Exit Function
        End If
    Next wb
    Set GetDataWorkbook = Application.Workbooks.Open(f)
End Function

Private Function FindSourceSheet(wb As Workbook) As Worksheet
    Dim ws As Worksheet
    ' prefer the exact "DATA - don't touch" sheet
    For Each ws In wb.Worksheets
        If StrComp(ws.Name, "DATA - don't touch", vbTextCompare) = 0 Then
            Set FindSourceSheet = ws
            Exit Function
        End If
    Next ws
    ' fallback: any other sheet whose name contains "DATA"
    For Each ws In wb.Worksheets
        If InStr(1, ws.Name, "DATA", vbTextCompare) > 0 Then
            Set FindSourceSheet = ws
            Exit Function
        End If
    Next ws
End Function

Private Function FindCol(ws As Worksheet, ByVal hdr As String) As Long
    Dim c As Long
    ' exact (case-sensitive) match first - "STATUS" must not hit "Status"
    For c = 1 To 60
        If StrComp(Trim$(CStr(ws.Cells(1, c).Value2)), hdr, vbBinaryCompare) = 0 Then
            FindCol = c
            Exit Function
        End If
    Next c
    ' case-insensitive fallback
    For c = 1 To 60
        If StrComp(Trim$(CStr(ws.Cells(1, c).Value2)), hdr, vbTextCompare) = 0 Then
            FindCol = c
            Exit Function
        End If
    Next c
    FindCol = 0
End Function

Private Function MakeValidSheetName(ByVal s As String) As String
    Dim bad As String, i As Long
    bad = "[]:*?/\"
    For i = 1 To Len(bad)
        s = Replace(s, Mid$(bad, i, 1), "")
    Next i
    If Len(s) > 31 Then s = Left$(s, 31)
    MakeValidSheetName = s
End Function

' Splits an address into street name, street number and a unit
' sort key. Reproduces the ordering used in the ROUTE sheets:
'   suburb (A-Z) -> street name (A-Z) -> street number (numeric)
'   -> unit (text) -> order number (text)
Private Sub ParseAddress(ByVal addr As String, ByRef streetName As String, _
                         ByRef streetNum As Double, ByRef unitKey As String)
    streetName = Trim$(addr)
    streetNum = 0
    unitKey = "0"
    Dim re As Object, m As Object
    Set re = CreateObject("VBScript.RegExp")
    re.IgnoreCase = True

    ' unit/number form: "70/8 KIKORI PL", "UNITS 21-24/17-19 OSULLIVAN RD",
    ' "LG05/50 BELVOIR ST", "G01 WILLIAM MCKELL PLACE/55 WALKER ST",
    ' "UNITS 601-608 & 1601-1608/2 POPLAR ST"
    re.Pattern = "^\s*([^/]+)/(\d+(-\d+)?[A-Za-z]?)\s+(.+)$"
    Set m = re.Execute(addr)
    If m.Count = 1 Then
        unitKey = m(0).SubMatches(0)
        streetNum = GetFirstNumber(m(0).SubMatches(1))
        streetName = m(0).SubMatches(3)
        Exit Sub
    End If

    ' plain number form: "27 DOBU PL", "5A BILGOLA ST", "40-50 BELVOIR ST",
    ' "136A LINDESAY ST", "73-76 N/A BINNING ST"
    re.Pattern = "^\s*(\d+(-\d+)?)([A-Za-z]?)\s+(.+)$"
    Set m = re.Execute(addr)
    If m.Count = 1 Then
        streetNum = GetFirstNumber(m(0).SubMatches(0))
        unitKey = "0" & m(0).SubMatches(2)      ' "0" or "0A": suffix sorts before units
        streetName = m(0).SubMatches(3)
        Exit Sub
    End If

    ' fallback: no number found - the whole address sorts by itself
    ' at the top of its suburb block
End Sub

Private Function GetFirstNumber(ByVal s As String) As Double
    Dim i As Long, buf As String
    For i = 1 To Len(s)
        If Mid$(s, i, 1) Like "#" Then
            Do While i <= Len(s) And Mid$(s, i, 1) Like "#"
                buf = buf & Mid$(s, i, 1)
                i = i + 1
            Loop
            GetFirstNumber = Val(buf)
            Exit Function
        End If
    Next i
    GetFirstNumber = 0
End Function

' Error-safe string conversion: formula errors become empty strings
' instead of crashing the macro.
Private Function DateSerialFromText(ByVal t As String) As Double
    ' deterministic d/m/y or d-m-y parse (locale-proof)
    Dim parts As Variant
    DateSerialFromText = 0
    t = Replace(t, "-", "/")
    parts = Split(t, "/")
    On Error Resume Next
    If UBound(parts) >= 2 Then
        DateSerialFromText = DateSerial(CInt(parts(2)), CInt(parts(1)), CInt(parts(0)))
    End If
    If Err.Number <> 0 Or DateSerialFromText = 0 Then
        Err.Clear
        DateSerialFromText = CDbl(CDate(t))
    End If
    On Error GoTo 0
End Function

Private Function SafeStr(ByVal v As Variant) As String
    If IsError(v) Then
        SafeStr = ""
    Else
        SafeStr = CStr(v)
    End If
End Function

' Quiet mode (used by automated tests): raise the error so the caller
' sees it. Interactive mode: show a message box.
Private Sub WarnOrRaise(ByVal quiet As Boolean, ByVal msg As String, ByVal title As String)
    If quiet Then
        Err.Raise vbObjectError + 1001, title, msg
    Else
        MsgBox msg, vbExclamation, title
    End If
End Sub

' Progress trace for troubleshooting; appends to a log file if present.
' (Helper for diagnostics only - harmless in normal use.)
Private Sub TraceLog(ByVal msg As String)
    On Error Resume Next
    Dim f As Integer
    f = FreeFile
    Open Environ$("TEMP") & "\RouteExtractor_trace.log" For Append As #f
    Print #f, Format$(Now, "hh:nn:ss") & " " & msg
    Close #f
    On Error GoTo 0
End Sub

