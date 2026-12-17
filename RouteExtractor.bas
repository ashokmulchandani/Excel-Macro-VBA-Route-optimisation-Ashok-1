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

    If ExtractRouteCore(wb, sheetName, region, completedOnly) Then
        If MsgBox("Sheet """ & sheetName & """ is ready." & vbCrLf & vbCrLf & _
                  "Next: run the jobs through Gemini, then paste the sorted" & vbCrLf & _
                  "list back over A1:L on this sheet (Paste > Values)." & vbCrLf & vbCrLf & _
                  "Save the workbook now?", _
                  vbYesNo + vbQuestion, "Route extractor") = vbYes Then
            wb.Save
        End If
    End If
End Sub

Public Function ExtractRouteCore(ByVal wb As Workbook, ByVal sheetName As String, _
                              ByVal region As String, ByVal completedOnly As Boolean, _
                              Optional ByVal quiet As Boolean = False, _
                              Optional ByVal startAddr As String = "", _
                              Optional ByVal chainMode As Boolean = False) As Boolean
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
                    n = n + 1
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
    ' cols 1-18 = final output, 19-22 = sort keys (suburb, street, num, unit)
    Dim out() As Variant
    ReDim out(1 To n, 1 To 22)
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
               (Not completedOnly Or StrComp(st, "Completed", vbTextCompare) = 0) Then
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
                out(r, 13) = ExtractUnit(addrS)                ' unit
                out(r, 14) = ExtractName(titleS, phoneS)       ' name (best effort)
                out(r, 15) = phoneS                            ' phone (hyperlink added later)
                out(r, 16) = addrS                             ' address copy - own Maps link, survives the Gemini paste
                out(r, 17) = HasIR(titleS)                     ' Inspect & Report flag
                out(r, 18) = vbNullString                      ' appointment - manual
                out(r, 19) = SafeStr(data(i, cSuburb))
                out(r, 20) = streetName
                out(r, 21) = streetNum
                out(r, 22) = unitKey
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

    wsOut.Range("A1:R1").Value = Array("Rank", "Order Number", "Response Type", "Address", "Building Suburb", _
                                       "Region / Corridor", "Est. Driving Distance (km)", _
                                       "Approx. Distance from Previous Stop", "Est. Drive Time", _
                                       "Straight-Line Distance (km)", "Status", "Task Title / Work Description", _
                                       "Unit", "Name", "Phone", "Address (Maps)", "Inspect & Report", "APPOINTMENT")
    wsOut.Range("A2").Resize(n, 22).Value = out
    TraceLog "array written"

    ' Force order numbers, response types, units and phones to TEXT
    ' (array writes coerce numeric-looking strings, which would drop
    ' leading zeros).
    Dim k As Long
    For k = 1 To n
        wsOut.Cells(k + 1, 2).Value = "'" & out(k, 2)
        wsOut.Cells(k + 1, 3).Value = "'" & out(k, 3)
        wsOut.Cells(k + 1, 13).Value = "'" & out(k, 13)
        wsOut.Cells(k + 1, 15).Value = "'" & out(k, 15)
    Next k

    ' --- sort: suburb, street, street number, unit, order number ---
    With wsOut.Sort
        .SortFields.Clear
        .SortFields.Add2 Key:=wsOut.Range("S2:S" & n + 1), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        .SortFields.Add2 Key:=wsOut.Range("T2:T" & n + 1), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        .SortFields.Add2 Key:=wsOut.Range("U2:U" & n + 1), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        .SortFields.Add2 Key:=wsOut.Range("V2:V" & n + 1), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        .SortFields.Add2 Key:=wsOut.Range("B2:B" & n + 1), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        .SetRange wsOut.Range("A1:V" & n + 1)
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .Apply
    End With
    TraceLog "sort done"

    ' --- hyperlinks: address (D), address copy (P), phone (O) ---
    Dim iu As Long, uLink As String, pLink As String, phoneClean As String
    For iu = 1 To n
        uLink = "https://www.google.com/maps/search/?api=1&query=" & _
                Application.WorksheetFunction.EncodeURL( _
                    SafeStr(wsOut.Cells(iu + 1, 4).Value2) & ", " & _
                    SafeStr(wsOut.Cells(iu + 1, 5).Value2) & " NSW Australia")
        wsOut.Cells(iu + 1, 4).Formula = "=HYPERLINK(""" & uLink & """,""" & _
                    Replace(SafeStr(wsOut.Cells(iu + 1, 4).Value2), """", "") & """)"
        ' the copy keeps its link even after the Gemini paste overwrites column D
        wsOut.Cells(iu + 1, 16).Formula = "=HYPERLINK(""" & uLink & """,""" & _
                    Replace(SafeStr(wsOut.Cells(iu + 1, 16).Value2), """", "") & """)"
        phoneClean = Replace(SafeStr(wsOut.Cells(iu + 1, 15).Value2), " ", "")
        If Len(phoneClean) > 0 Then
            pLink = "tel:" & phoneClean
            wsOut.Cells(iu + 1, 15).Formula = "=HYPERLINK(""" & pLink & """,""" & _
                        SafeStr(wsOut.Cells(iu + 1, 15).Value2) & """)"
        End If
    Next iu
    TraceLog "hyperlinks done"

    ' --- rank numbers, then drop helper columns ---
    For i = 2 To n + 1
        wsOut.Cells(i, 1).Value = i - 1
    Next i
    wsOut.Range("S:V").EntireColumn.Delete

    ' --- formatting ---
    With wsOut.Range("A1:R1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 121)
        .HorizontalAlignment = xlCenter
    End With
    With wsOut.Range("A1:R" & n + 1)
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
    wsOut.Columns("M").ColumnWidth = 9
    wsOut.Columns("N").ColumnWidth = 18
    wsOut.Columns("O").ColumnWidth = 14
    wsOut.Columns("P").ColumnWidth = 30
    wsOut.Columns("Q").ColumnWidth = 12
    wsOut.Columns("R").ColumnWidth = 13
    wsOut.Range("A2:R" & n + 1).VerticalAlignment = xlTop
    wsOut.Range("L2:L" & n + 1).WrapText = True
    wsOut.Range("D2:D" & n + 1).WrapText = True
    wsOut.Range("P2:P" & n + 1).WrapText = True

    ' duplicate addresses highlighted red - applied to the Address (Maps)
    ' column (P) so the Gemini paste over A:L can never wipe it out
    Dim dupRng As Range
    Set dupRng = wsOut.Range("P2:P" & n + 1)
    dupRng.FormatConditions.AddUniqueValues
    dupRng.FormatConditions(1).SetFirstPriority
    dupRng.FormatConditions(1).DupeUnique = xlDuplicate
    dupRng.FormatConditions(1).Font.Color = RGB(192, 0, 0)
    dupRng.FormatConditions(1).Interior.Color = RGB(255, 199, 206)
    dupRng.FormatConditions(1).StopIfTrue = False

    wsOut.Range("A1:R1").AutoFilter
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

Private Sub AutoRoute(ByVal wb As Workbook, ByVal ws As Worksheet, ByVal n As Long, _
                      ByVal startAddr As String, ByVal chainMode As Boolean, _
                      ByVal quiet As Boolean)
    On Error GoTo fail
    Application.StatusBar = "Auto-route: reading rows..."
    Application.Cursor = xlWait

    Dim arr As Variant
    arr = ws.Range("A2").Resize(n, 17).Value2

    ' --- load the Gemini export (best effort) ---
    Dim gem As Object
    Set gem = LoadGemini(wb.Path)
    Dim hasGem As Boolean
    hasGem = Not gem Is Nothing
    If hasGem Then
        TraceLog "gemini export loaded: " & gem.Count & " orders"
    End If

    ' FAST PATH: with a Gemini export and closest-to-farthest sorting,
    ' distances come straight from the file - no geocoding, no routing.
    Dim fastPath As Boolean
    fastPath = hasGem And Not chainMode
    TraceLog "autoroute fastPath=" & fastPath

    Dim sLat As Double, sLon As Double
    If Not fastPath Then
        ' --- geocode the start point ---
        If Not GeoCodeCached(wb, startAddr & ", Australia", sLat, sLon) Then
            WarnOrRaise quiet, "Could not find the start point """ & startAddr & """. " & _
                        "Check the spelling (e.g. Waitara NSW 2077), or leave the start blank for manual mode.", _
                        "Route extractor"
            Application.StatusBar = False
            Application.Cursor = xlDefault
            Exit Sub
        End If
    End If

    ' --- geocode every stop (skipped on the fast path) ---
    Dim lat() As Double, lon() As Double, ok() As Boolean
    ReDim lat(1 To n), lon(1 To n), ok(1 To n)
    Dim i As Long, j As Long, q As String
    Dim okCnt As Long
    okCnt = 0
    If Not fastPath Then
    For i = 1 To n
        q = Trim$(CStr(arr(i, 4))) & ", " & Trim$(CStr(arr(i, 5))) & ", NSW, Australia"
        ok(i) = GeoCodeCached(wb, q, lat(i), lon(i))
        If Not ok(i) Then
            ' fallback: suburb-level lookup so the stop still gets routed
            ok(i) = GeoCodeCached(wb, Trim$(CStr(arr(i, 5))) & ", NSW, Australia", lat(i), lon(i))
        End If
        If ok(i) Then okCnt = okCnt + 1
        If i Mod 5 = 0 Then
            Application.StatusBar = "Auto-route: geocoding " & i & " of " & n
        End If
        DoEvents
    Next i
    End If
    TraceLog "autoroute: geocoded " & okCnt & " of " & n

    ' --- distances from the start point for every stop (skipped on the fast path) ---
    Dim fromStart() As Double, fsOsm() As Boolean, fsDur() As Double
    ReDim fromStart(1 To n), fsOsm(1 To n), fsDur(1 To n)
    Dim km As Double, isOsm As Boolean, dur As Double
    If Not fastPath Then
    For i = 1 To n
        If ok(i) Then
            fromStart(i) = DriveKm(sLat, sLon, lat(i), lon(i), isOsm, dur)
            fsOsm(i) = isOsm
            fsDur(i) = dur
        Else
            fromStart(i) = -1
        End If
        If i Mod 10 = 0 Then
            Application.StatusBar = "Auto-route: distances from start " & i & " of " & n
        End If
        DoEvents
    Next i
    Else
    For i = 1 To n
        fromStart(i) = -1
    Next i
    End If

    ' --- build the visit order ---
    Dim order() As Long
    ReDim order(1 To n)
    Dim used() As Boolean
    ReDim used(1 To n)
    Dim cnt As Long
    cnt = 0

    If Not chainMode Then
        ' closest-to-farthest: Gemini ranks first, then computed distances
        Dim rk() As Double
        ReDim rk(1 To n)
        For i = 1 To n
            Dim gRank As Variant
            gRank = ""
            If Not gem Is Nothing Then
                If gem.Exists(CStr(arr(i, 2))) Then
                    gRank = gem.Item(CStr(arr(i, 2)))(0)
                End If
            End If
            If IsNumeric(gRank) Then
                rk(i) = CDbl(gRank)
            ElseIf fromStart(i) >= 0 Then
                rk(i) = 1000000 + fromStart(i)
            Else
                rk(i) = 2000000
            End If
        Next i
        Dim oi As Long, pick As Long
        For oi = 1 To n
            pick = 0
            For i = 1 To n
                If Not used(i) Then
                    If pick = 0 Then
                        pick = i
                    ElseIf rk(i) < rk(pick) Then
                        pick = i
                    ElseIf rk(i) = rk(pick) And i < pick Then
                        pick = i
                    End If
                End If
            Next i
            used(pick) = True
            cnt = cnt + 1
            order(cnt) = pick
        Next oi
    Else
        ' driving chain, suburb by suburb (nearest neighbour)
        Dim curLat As Double, curLon As Double
        curLat = sLat
        curLon = sLon
        Dim suburbs As Collection
        Set suburbs = New Collection
        Dim key As String, sb As Long
        For i = 1 To n
            key = CStr(arr(i, 14))
            On Error Resume Next
            suburbs.Add key, key
            On Error GoTo fail
        Next i
        Dim bestS As Long, bestStart As Long, bestD As Double, d As Double
        Dim nearIdx As Long, nearD As Double, idx As Long
        Do While suburbs.Count > 0
            bestD = -1
            bestS = 0
            For sb = 1 To suburbs.Count
                key = suburbs.Item(sb)
                nearD = -1
                nearIdx = 0
                For i = 1 To n
                    If Not used(i) And ok(i) And StrComp(CStr(arr(i, 14)), key, vbTextCompare) = 0 Then
                        d = HavKm(curLat, curLon, lat(i), lon(i))
                        If nearD < 0 Or d < nearD Then
                            nearD = d
                            nearIdx = i
                        End If
                    End If
                Next i
                If nearD >= 0 Then
                    If bestD < 0 Or nearD < bestD Then
                        bestD = nearD
                        bestS = sb
                        bestStart = nearIdx
                    End If
                End If
            Next sb
            If bestS = 0 Then Exit Do
            key = suburbs.Item(bestS)
            suburbs.Remove bestS
            idx = bestStart
            Do While idx > 0
                used(idx) = True
                cnt = cnt + 1
                order(cnt) = idx
                curLat = lat(idx)
                curLon = lon(idx)
                idx = 0
                nearD = -1
                For i = 1 To n
                    If Not used(i) And ok(i) And StrComp(CStr(arr(i, 14)), key, vbTextCompare) = 0 Then
                        d = HavKm(curLat, curLon, lat(i), lon(i))
                        If nearD < 0 Or d < nearD Then
                            nearD = d
                            idx = i
                        End If
                    End If
                Next i
            Loop
        Loop
    End If

    ' stops not yet ordered: insert each one after the last ordered stop
    ' of its own suburb (keeps suburb blocks intact)
    Dim fin As Collection
    Set fin = New Collection
    Dim p As Long
    For i = 1 To cnt
        fin.Add order(i)
    Next i
    For i = 1 To n
        If Not used(i) Then
            Dim ins As Long
            ins = 0
            For p = 1 To fin.Count
                If StrComp(CStr(arr(fin.Item(p), 14)), CStr(arr(i, 14)), vbTextCompare) = 0 Then ins = p
            Next p
            If ins = 0 Then
                fin.Add i
            Else
                fin.Add i, , , ins
            End If
        End If
    Next i
    ReDim order(1 To fin.Count)
    For i = 1 To fin.Count
        order(i) = fin.Item(i)
    Next i

    ' --- rebuild rows in visit order, filling F / G / H ---
    Dim newArr As Variant
    ReDim newArr(1 To n, 1 To 17)
    Dim src As Long, gv As Variant
    For i = 1 To n
        src = order(i)
        For j = 1 To 17
            newArr(i, j) = arr(src, j)
        Next j

        ' F / G / H: Gemini values when available (drv, time, dist-from-prev)
        If hasGem Then
            If gem.Exists(CStr(arr(src, 2))) Then
                gv = gem.Item(CStr(arr(src, 2)))
                If Len(CStr(gv(1))) > 0 Then newArr(i, 6) = CStr(gv(1))
                If Len(CStr(gv(3))) > 0 Then newArr(i, 7) = CStr(gv(3))
                If Len(CStr(gv(2))) > 0 Then newArr(i, 8) = CStr(gv(2))
            End If
        End If
        ' computed fallback for rows missing from Gemini
        If Len(CStr(newArr(i, 6))) = 0 And ok(src) Then
            newArr(i, 6) = IIf(fsOsm(src), "", "~") & Format(fromStart(src), "0.0")
            If fsOsm(src) Then
                newArr(i, 7) = Format(fsDur(src) / 60, "0") & " mins"
            End If
        End If

        ' H fallback: distance from the previous stop in the new order
        If i > 1 And Len(CStr(newArr(i, 8))) = 0 Then
            If ok(src) And ok(order(i - 1)) Then
                km = DriveKm(lat(order(i - 1)), lon(order(i - 1)), lat(src), lon(src), isOsm, dur)
                If km < 0.05 Then
                    newArr(i, 8) = "0 km"
                Else
                    newArr(i, 8) = IIf(isOsm, "", "~") & Format(km, "0.0") & " km"
                End If
            End If
        End If

        If i Mod 10 = 0 Then
            Application.StatusBar = "Auto-route: writing " & i & " of " & n
        End If
        DoEvents
    Next i

    ws.Range("A2").Resize(n, 17).Value = newArr

    ' array writes coerce numeric-looking strings - re-apply text fix
    For i = 1 To n
        ws.Cells(i + 1, 2).Value = "'" & CStr(newArr(i, 2))
        ws.Cells(i + 1, 3).Value = "'" & CStr(newArr(i, 3))
        ws.Cells(i + 1, 11).Value = "'" & CStr(newArr(i, 11))
        ws.Cells(i + 1, 17).Value = "'" & CStr(newArr(i, 17))
    Next i

    Application.StatusBar = False
    Application.Cursor = xlDefault
    TraceLog "autoroute complete"
    Exit Sub
fail:
    Application.StatusBar = False
    Application.Cursor = xlDefault
    WarnOrRaise quiet, "Auto-route skipped: " & Err.Description & vbCrLf & _
                "The sheet keeps the sorted list with blank distances.", "Route extractor"
End Sub

' Loads the newest Gemini_*.xlsx from the given folder. Headers are
' located by name so different Gemini layouts still work.
' Returns a Dictionary: order number -> Array(rank, driving km from
' start, distance from previous stop, drive time, straight-line km)
Private Function LoadGemini(ByVal folderPath As String) As Object
    Set LoadGemini = Nothing
    If Len(folderPath) = 0 Then Exit Function

    Dim gemFile As String
    gemFile = Dir(folderPath & "\Gemini_*.xlsx")
    If Len(gemFile) = 0 Then Exit Function
    Dim gemPath As String
    gemPath = folderPath & "\" & gemFile
    TraceLog "gemini file: " & gemPath

    Dim gwb As Workbook
    Set gwb = Application.Workbooks.Open(gemPath, ReadOnly:=True)
    Dim gws As Worksheet
    Set gws = Nothing
    On Error Resume Next
    Set gws = gwb.Worksheets("Sorted_Work_Orders")
    On Error GoTo 0
    If gws Is Nothing Then
        gwb.Close False
        Exit Function
    End If

    Dim hRow As Long
    Dim rLoop As Long
    hRow = 0
    For rLoop = 1 To 8
        If StrComp(Trim$(SafeStr(gws.Cells(rLoop, 2).Value2)), "Order Number", vbTextCompare) = 0 Then
            hRow = rLoop
            Exit For
        End If
    Next rLoop
    If hRow = 0 Then
        gwb.Close False
        Exit Function
    End If

    Dim cRank As Long
    Dim cOrd As Long
    Dim cDrv As Long
    Dim cPrev As Long
    Dim cTime As Long
    Dim cStr As Long
    Dim cLoop As Long
    Dim hv As String
    cRank = 0
    cOrd = 0
    cDrv = 0
    cPrev = 0
    cTime = 0
    cStr = 0
    For cLoop = 1 To 15
        hv = Trim$(SafeStr(gws.Cells(hRow, cLoop).Value2))
        If Left$(hv, 4) = "Rank" Then cRank = cLoop
        If StrComp(hv, "Order Number", vbTextCompare) = 0 Then cOrd = cLoop
        If StrComp(hv, "Est. Driving Distance (km)", vbTextCompare) = 0 Then cDrv = cLoop
        If InStr(1, hv, "Previous Stop", vbTextCompare) > 0 Then cPrev = cLoop
        If StrComp(hv, "Est. Drive Time", vbTextCompare) = 0 Then cTime = cLoop
        If InStr(1, hv, "Straight-Line", vbTextCompare) > 0 Then cStr = cLoop
    Next cLoop
    If cOrd = 0 Or cDrv = 0 Then
        gwb.Close False
        Exit Function
    End If

    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    Dim lastRow As Long
    lastRow = gws.Cells(gws.Rows.Count, cOrd).End(xlUp).Row
    Dim pLoop As Long
    Dim ordKey As String
    For pLoop = hRow + 1 To lastRow
        ordKey = Trim$(SafeStr(gws.Cells(pLoop, cOrd).Value2))
        If Len(ordKey) > 0 And StrComp(ordKey, "NA", vbTextCompare) <> 0 Then
            dict.Item(ordKey) = Array(SafeStr(gws.Cells(pLoop, cRank).Value2), SafeStr(gws.Cells(pLoop, cDrv).Value2), SafeStr(gws.Cells(pLoop, cPrev).Value2), SafeStr(gws.Cells(pLoop, cTime).Value2), SafeStr(gws.Cells(pLoop, cStr).Value2))
        End If
    Next pLoop
    gwb.Close False
    TraceLog "gemini parsed: " & dict.Count & " orders"
    Set LoadGemini = dict
End Function

' Geocodes an address via free OpenStreetMap Nominatim (max 1 request
' per second). Results are cached in the hidden sheet "_GEO_CACHE" of
' the data workbook so daily re-runs skip already-known addresses.
Private Function GeoCodeCached(ByVal wb As Workbook, ByVal query As String, _
                               ByRef lat As Double, ByRef lon As Double) As Boolean
    On Error GoTo fail
    Dim wsCache As Worksheet, c As Long
    On Error Resume Next
    Set wsCache = wb.Worksheets("_GEO_CACHE")
    On Error GoTo fail
    If Not wsCache Is Nothing Then
        For c = 2 To wsCache.Cells(wsCache.Rows.Count, 1).End(xlUp).Row
            If StrComp(CStr(wsCache.Cells(c, 1).Value2), query, vbTextCompare) = 0 Then
                lat = CDbl(wsCache.Cells(c, 2).Value2)
                lon = CDbl(wsCache.Cells(c, 3).Value2)
                GeoCodeCached = True
                Exit Function
            End If
        Next c
    End If

    Dim resp As String, re As Object, m As Object
    resp = HttpGet("https://nominatim.openstreetmap.org/search?format=json&limit=1&countrycodes=au&q=" & _
                   Application.WorksheetFunction.EncodeURL(query))
    If Len(resp) = 0 Then
        Application.Wait Now + TimeSerial(0, 0, 2)
        resp = HttpGet("https://nominatim.openstreetmap.org/search?format=json&limit=1&countrycodes=au&q=" & _
                       Application.WorksheetFunction.EncodeURL(query))
    End If
    Application.Wait Now + TimeSerial(0, 0, 1)   ' Nominatim usage policy: 1 request/sec
    If Len(resp) = 0 Then Exit Function

    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = """lat"":""(-?\d+\.?\d*)"",""lon"":""(-?\d+\.?\d*)"""
    Set m = re.Execute(resp)
    If m.Count = 0 Then Exit Function

    lat = CDbl(m(0).SubMatches(0))
    lon = CDbl(m(0).SubMatches(1))

    If wsCache Is Nothing Then
        Set wsCache = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        wsCache.Name = "_GEO_CACHE"
        wsCache.Visible = xlSheetVeryHidden
        wsCache.Cells(1, 1).Value = "Query"
        wsCache.Cells(1, 2).Value = "Lat"
        wsCache.Cells(1, 3).Value = "Lon"
    End If
    Dim r As Long
    r = wsCache.Cells(wsCache.Rows.Count, 1).End(xlUp).Row + 1
    wsCache.Cells(r, 1).Value = query
    wsCache.Cells(r, 2).Value = lat
    wsCache.Cells(r, 3).Value = lon

    GeoCodeCached = True
    Exit Function
fail:
    GeoCodeCached = False
End Function

' Approximate driving distance in km via the free OSRM routing server.
' Falls back to straight-line (haversine) km when the request fails.
' Also returns the driving duration in seconds via durSec.
Private Function DriveKm(ByVal lat1 As Double, ByVal lon1 As Double, _
                         ByVal lat2 As Double, ByVal lon2 As Double, _
                         ByRef isOsm As Boolean, _
                         Optional ByRef durSec As Double = 0) As Double
    isOsm = False
    durSec = 0
    Dim url As String, resp As String, re As Object, m As Object
    url = "https://router.project-osrm.org/route/v1/driving/" & _
          Replace(Format(lon1, "0.000000"), ",", ".") & "," & Replace(Format(lat1, "0.000000"), ",", ".") & ";" & _
          Replace(Format(lon2, "0.000000"), ",", ".") & "," & Replace(Format(lat2, "0.000000"), ",", ".") & _
          "?overview=false"
    resp = HttpGet(url)
    If Len(resp) > 0 Then
        Set re = CreateObject("VBScript.RegExp")
        re.Pattern = """distance"":(\d+(?:\.\d+)?)"
        Set m = re.Execute(resp)
        If m.Count > 0 Then
            DriveKm = CDbl(m(0).SubMatches(0)) / 1000
            isOsm = True
            Dim re2 As Object, m2 As Object
            Set re2 = CreateObject("VBScript.RegExp")
            re2.Pattern = """duration"":(\d+(?:\.\d+)?)"
            Set m2 = re2.Execute(resp)
            If m2.Count > 0 Then durSec = CDbl(m2(0).SubMatches(0))
            Exit Function
        End If
    End If
    DriveKm = HavKm(lat1, lon1, lat2, lon2)
End Function

' Straight-line distance between two GPS points, in km.
Private Function HavKm(ByVal lat1 As Double, ByVal lon1 As Double, _
                       ByVal lat2 As Double, ByVal lon2 As Double) As Double
    Const PI As Double = 3.14159265358979
    Dim p1 As Double, p2 As Double, dp As Double, dl As Double, a As Double
    p1 = lat1 * PI / 180
    p2 = lat2 * PI / 180
    dp = (lon2 - lon1) * PI / 180
    dl = (lat2 - lat1) * PI / 180
    a = Sin(dl / 2) ^ 2 + Cos(p1) * Cos(p2) * Sin(dp / 2) ^ 2
    HavKm = 6371 * 2 * Atn(Sqr(a) / Sqr(1 - a))
End Function

' Simple HTTP GET with timeouts; returns "" on any failure.
Private Function HttpGet(ByVal url As String) As String
    On Error GoTo fail
    Dim http As Object
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.SetTimeouts 10000, 10000, 20000, 30000
    http.Open "GET", url, False
    http.setRequestHeader "User-Agent", "DownerRoutePlanner/1.0 (personal daily use)"
    http.Send
    HttpGet = http.ResponseText
    Exit Function
fail:
    HttpGet = ""
End Function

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

Public Sub AddSORCore(ByVal ws As Worksheet, ByVal area As String, Optional ByVal quiet As Boolean = False)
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

    If Not LogGeminiCore(wb, CStr(fName), False) Then
        MsgBox "Nothing was appended (no Suburb_Summary sheet found, or all rows already logged).", _
               vbExclamation, "Suburb summary log"
    End If
End Sub

Public Function LogGeminiCore(ByVal wb As Workbook, ByVal gemFile As String, _
                              Optional ByVal quiet As Boolean = False) As Boolean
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

    ' find or create the log sheet
    Dim logWs As Worksheet
    On Error Resume Next
    Set logWs = wb.Worksheets("SUBURB SUMMARY LOG")
    On Error GoTo fail
    If logWs Is Nothing Then
        Set logWs = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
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
    Dim logLast As Long
    logLast = logWs.Cells(logWs.Rows.Count, 1).End(xlUp).Row

    ' append each summary row (skip empty rows and the TOTAL row)
    Dim i As Long, j As Long, r As Long
    Dim dt As Variant, subb As String, stopNo As String, dup As Boolean
    Dim appended As Long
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

    TraceLog "summary log: appended " & appended & " rows, total " & logLast - 1
    LogGeminiCore = True
    If Not quiet Then
        MsgBox "Appended " & appended & " rows to SUBURB SUMMARY LOG." & vbCrLf & _
               "The log now has " & logLast - 1 & " rows, sorted by date." & vbCrLf & vbCrLf & _
               "Insert > PivotTable on this sheet to pivot by date/suburb.", _
               vbInformation, "Suburb summary log"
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

Public Sub DecodeSORCore(ByVal ws As Worksheet, ByVal area As String, Optional ByVal quiet As Boolean = False)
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

Public Sub AggressiveSORCore(ByVal ws As Worksheet, ByVal area As String, Optional ByVal quiet As Boolean = False)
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
    Dim aOut As Long
    aOut = FindCol(ws, "Aggressive SOR")
    If aOut = 0 Then
        aOut = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column + 1
        ws.Cells(1, aOut).Value = "Aggressive SOR"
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
                    ws.Cells(aI2, aOut).Font.Color = RGB(0, 0, 0)
                    ws.Cells(aI2, aOut).Interior.ColorIndex = 0
                    On Error Resume Next
                    ws.Cells(aI2, aOut).ClearComments
                    On Error GoTo fail
                    aSkipped = aSkipped + 1
                Else
                    ws.Cells(aI2, aOut).Value = "'" & aCode(aBest)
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

    With ws.Cells(1, aOut)
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(192, 0, 0)
        .HorizontalAlignment = xlCenter
    End With
    ws.Columns(aOut).ColumnWidth = 15
    With ws.Range(ws.Cells(2, aOut), ws.Cells(aRow, aOut))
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

Public Sub BuildSMSCore(ByVal ws As Worksheet, Optional ByVal quiet As Boolean = False)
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
            msg = "Hi " & firstN & ", I am Contractor from Housing. Just want to check if your " & _
                  issue & " is fixed. Please feel free to call me or I can call you again. " & _
                  "Thanks and regards, Ashok"
            ' compact version for the click-to-send link (sms: link bodies
            ' are limited to ~255 chars - the full text stays in the cell)
            shortMsg = "Hi " & firstN & ", is your " & ShortIssue(SafeStr(ws.Cells(i, cJob).Value), 45) & _
                       " fixed? Please call me or I can call you again. Thanks and regards, Ashok"
        Else
            msg = "Hi, I am Contractor from Housing. Just want to check if your " & _
                  issue & " is fixed. Please feel free to call me or I can call you again. " & _
                  "Thanks and regards, Ashok"
            shortMsg = "Hi, is your " & ShortIssue(SafeStr(ws.Cells(i, cJob).Value), 45) & _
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

' Short readable issue from the job description: phones and common
' lead-in noise stripped, capped at maxLen characters at a word
' boundary, lowercased for the middle of the sentence.
Private Function ShortIssue(ByVal t As String, Optional ByVal maxLen As Long = 100) As String
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.IgnoreCase = False
    re.Global = True
    ' drop phone numbers
    re.Pattern = "0[24][\d\s\-]{7,11}"
    t = re.Replace(t, "")
    ' drop common lead-in noise
    re.Pattern = "^\s*([Mm]y[Hh]ousing\s+[Rr]epairs?\s+[Rr]equest[\.\:\- ]*|[Rr][Ee][Cc][Aa][Ll][Ll]\s+[Ww][Oo]-?\S+[:\- ]*|[Tt]enant\s*'?s?\s+(?:[Cc]alled|[Rr]eports?|[Rr]eported|[Aa]dvis(?:es|ed)|[Hh]as\s+[Rr]eported)\s+(?:to\s+)?(?:advise|report|advised|reported)?\s*(?:that\s+)?|[Tt][Nn][Tt]\s*-?\s*(?:[Cc]alled|[Rr]eport(?:s|ed)|[Aa]dvis(?:es|ed))?\s*)"
    t = re.Replace(t, "")
    Dim s As String
    s = Trim$(t)
    If Len(s) > maxLen Then
        s = Left$(s, maxLen)
        Dim p As Long, q As Long
        p = 0
        For q = Len(s) To 1 Step -1
            If Mid$(s, q, 1) = " " Then
                p = q
                Exit For
            End If
        Next q
        If p > 30 Then s = Left$(s, p - 1)
    End If
    If Len(s) > 0 Then s = LCase$(Left$(s, 1)) & Mid$(s, 2)
    s = Trim$(s)
    If Len(s) > 0 Then
        If Right$(s, 1) = "." Or Right$(s, 1) = "," Then s = Left$(s, Len(s) - 1)
    End If
    ShortIssue = Trim$(s)
End Function

' Diagnostic wrapper: runs AddSORCore and traps ANY error inside VBA
' so no dialog can appear when driven from automation/tests.
Public Sub TestWrapSOR(ByVal ws As Worksheet, ByVal area As String)
    On Error GoTo fail
    AddSORCore ws, area, True
    TraceLog "SOR WRAP: completed OK"
    Exit Sub
fail:
    TraceLog "SOR WRAP ERR: " & Err.Number & " " & Err.Description & " line " & Erl
    Err.Clear
End Sub

' Finds the SOR catalogue file for a contract area in the
' DOWNER_SOR_Codes folder next to the workbook.
Private Function FindSorCatalogue(ByVal folderPath As String, ByVal area As String) As String
    FindSorCatalogue = ""
    Dim base As String, f As String
    base = folderPath & "\DOWNER_SOR_Codes"
    TraceLog "FSC: checking " & base
    ' OneDrive cloud URLs (https://d.docs.live.net/...) are not real
    ' local folders - Dir fails on them with error 52. Use the local
    ' mirrored folder instead.
    If Left$(LCase$(folderPath), 4) = "http" Then
        base = ""
    Else
        On Error Resume Next
        If Len(Dir(base, vbDirectory)) = 0 Then base = ""
        On Error GoTo 0
    End If
    If Len(base) = 0 Then
        base = "C:\Users\ashok\OneDrive\NOblox\DOWNER_Excel_Macro_Project_1\DOWNER_SOR_Codes"
        TraceLog "FSC: fallback to " & base
    End If
    f = Dir(base & "\Spotless - Schedule 08 - SoR Catalogue - Area " & area & "*.xlsx")
    TraceLog "FSC: found " & f
    If Len(f) > 0 Then FindSorCatalogue = base & "\" & f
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

Public Sub PrepSheet(ByVal ws As Worksheet, Optional ByVal quiet As Boolean = False)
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
    Open "C:\Users\ashok\AppData\Local\Temp\RouteExtractor_trace.log" For Append As #f
    Print #f, Format$(Now, "hh:nn:ss") & " " & msg
    Close #f
    On Error GoTo 0
End Sub

