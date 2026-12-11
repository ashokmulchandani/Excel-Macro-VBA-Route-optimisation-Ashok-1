Attribute VB_Name = "RouteExtractor"
Option Explicit

'===============================================================
' RouteExtractor - DOWNER inspections daily route extractor
'
' ExtractRouteSheet  -> interactive entry point (prompts)
' ExtractRouteCore      -> core routine, callable with parameters
' PrepAuditSheet     -> interactive audit-list prep
' PrepSheet          -> core for PrepAuditSheet (no dialogs)
'
' Source: sheet "DATA - don't touch" in the Inspections Data
'         workbook (formulas auto-update from the M DATA paste).
' Output: new sheet named e.g. "101226ROUTE" with the same 7
'         columns as the 261208ROUTE template.
'===============================================================

Public Sub ExtractRouteSheet()
    Dim wb As Workbook
    Set wb = GetDataWorkbook()
    If wb Is Nothing Then Exit Sub

    Dim startAddr As String
    startAddr = InputBox("START address or suburb for auto-routing (e.g. Waitara NSW):" & vbCrLf & _
                         "Leave BLANK to skip auto-routing - distances stay blank for manual fill.", _
                         "Route extractor", "Waitara NSW")
    If StrPtr(startAddr) = 0 Then Exit Sub          ' Cancel pressed
    startAddr = Trim$(startAddr)

    Dim groupSuburbs As Boolean
    groupSuburbs = True
    If Len(startAddr) > 0 Then
        groupSuburbs = (MsgBox("Keep suburbs together when routing?" & vbCrLf & _
                               "Yes = suburb by suburb, like your current routes" & vbCrLf & _
                               "No  = one continuous chain over all jobs", _
                               vbYesNo + vbQuestion, "Route extractor") = vbYes)
    End If

    Dim sheetName As String
    sheetName = InputBox("Output sheet name (e.g. 261208ROUTE):", _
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

    If ExtractRouteCore(wb, sheetName, region, completedOnly, False, startAddr, groupSuburbs) Then
        If MsgBox("Save the workbook now?", vbYesNo + vbQuestion, "Route extractor") = vbYes Then
            wb.Save
        End If
    End If
End Sub

Public Function ExtractRouteCore(ByVal wb As Workbook, ByVal sheetName As String, _
                              ByVal region As String, ByVal completedOnly As Boolean, _
                              Optional ByVal quiet As Boolean = False, _
                              Optional ByVal startAddr As String = "", _
                              Optional ByVal groupSuburbs As Boolean = True) As Boolean
    On Error GoTo fail
    TraceLog "ExtractRouteCore start: sheet=" & sheetName & " region=" & region & " completedOnly=" & completedOnly
    Application.ScreenUpdating = False
    ExtractRouteCore = False

    Dim wsSrc As Worksheet
    Set wsSrc = FindSourceSheet(wb)
    TraceLog "source sheet: " & IIf(wsSrc Is Nothing, "NOT FOUND", wsSrc.Name)
    If wsSrc Is Nothing Then
        WarnOrRaise quiet, "Sheet ""DATA - don't touch"" not found in workbook """ & wb.Name & """.", "Route extractor"
        GoTo cleanup
    End If

    Dim cOrder As Long, cStatus As Long, cAddr As Long, cSuburb As Long, cTitle As Long, cRegion As Long
    cOrder = FindCol(wsSrc, "Order_Number")
    cStatus = FindCol(wsSrc, "Status")
    cAddr = FindCol(wsSrc, "Address")
    cSuburb = FindCol(wsSrc, "Building Suburb")
    cTitle = FindCol(wsSrc, "Task Title")
    cRegion = FindCol(wsSrc, "Region")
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
    TraceLog "cols found: order=" & cOrder & " status=" & cStatus & " addr=" & cAddr & " suburb=" & cSuburb & " title=" & cTitle & " region=" & cRegion & " lastRow=" & lastRow & " lastCol=" & lastCol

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
    ' cols 1-7 = final output, 8-11 = sort keys (suburb, street, num, unit)
    Dim out() As Variant
    ReDim out(1 To n, 1 To 11)
    Dim r As Long
    Dim streetName As String, streetNum As Double, unitKey As String
    r = 0
    For i = 2 To lastRow
        ordNo = SafeStr(data(i, cOrder))
        If Len(ordNo) > 0 And StrComp(ordNo, "NA", vbTextCompare) <> 0 And StrComp(ordNo, "0", vbTextCompare) <> 0 Then
            reg = SafeStr(data(i, cRegion))
            st = SafeStr(data(i, cStatus))
            If (StrComp(region, "ALL", vbTextCompare) = 0 Or InStr(1, reg, region, vbTextCompare) > 0) And _
               (Not completedOnly Or StrComp(st, "Completed", vbTextCompare) = 0) Then
                r = r + 1
                ParseAddress SafeStr(data(i, cAddr)), streetName, streetNum, unitKey
                out(r, 1) = r                                  ' sequence (refilled after sort)
                out(r, 2) = ordNo                              ' order number (text)
                out(r, 3) = SafeStr(data(i, cAddr))
                out(r, 4) = SafeStr(data(i, cSuburb))
                out(r, 5) = vbNullString                       ' distance - filled manually
                out(r, 6) = SafeStr(data(i, cTitle))
                out(r, 7) = vbNullString                       ' appointment - filled manually
                out(r, 8) = SafeStr(data(i, cSuburb))
                out(r, 9) = streetName
                out(r, 10) = streetNum
                out(r, 11) = unitKey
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
    TraceLog "output sheet created: " & sheetName

    wsOut.Range("A1:G1").Value = Array("Sequence", "Order Number", "Address", "Building Suburb", _
                                       "Approx. Distance from Previous Stop", "JOB DESCRIPTION", "APPOINTMENT")
    wsOut.Range("A2").Resize(n, 11).Value = out

    ' Force order numbers and unit sort keys to TEXT: Excel turns
    ' numeric-looking strings into numbers on array writes, which
    ' would drop the leading zero of order numbers like 05142388.
    Dim k As Long
    For k = 1 To n
        wsOut.Cells(k + 1, 2).Value = "'" & out(k, 2)
        wsOut.Cells(k + 1, 11).Value = "'" & out(k, 11)
    Next k
    TraceLog "array written, starting sort"

    ' --- sort: suburb, street, street number, unit, order number ---
    With wsOut.Sort
        .SortFields.Clear
        .SortFields.Add2 Key:=wsOut.Range("H2:H" & n + 1), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        .SortFields.Add2 Key:=wsOut.Range("I2:I" & n + 1), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        .SortFields.Add2 Key:=wsOut.Range("J2:J" & n + 1), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        .SortFields.Add2 Key:=wsOut.Range("K2:K" & n + 1), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        .SortFields.Add2 Key:=wsOut.Range("B2:B" & n + 1), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        .SetRange wsOut.Range("A1:K" & n + 1)
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .Apply
    End With
    TraceLog "sort done"

    ' --- v2: auto-route (order jobs by nearest-neighbour from the start
    ' point and fill the Distance column with driving km) ---
    If Len(startAddr) > 0 Then
        AutoRoute wb, wsOut, n, startAddr, groupSuburbs, quiet
    End If

    ' --- sequence numbers, then drop helper columns ---
    For i = 2 To n + 1
        wsOut.Cells(i, 1).Value = i - 1
    Next i
    wsOut.Range("H:K").EntireColumn.Delete

    ' --- formatting ---
    With wsOut.Range("A1:G1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 121)
        .HorizontalAlignment = xlCenter
    End With
    With wsOut.Range("A1:G" & n + 1)
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
    End With
    wsOut.Columns("A").ColumnWidth = 8.5
    wsOut.Columns("B").ColumnWidth = 13
    wsOut.Columns("C").ColumnWidth = 30
    wsOut.Columns("D").ColumnWidth = 18
    wsOut.Columns("E").ColumnWidth = 18
    wsOut.Columns("F").ColumnWidth = 70
    wsOut.Columns("G").ColumnWidth = 13
    wsOut.Range("A2:G" & n + 1).VerticalAlignment = xlTop
    wsOut.Range("F2:F" & n + 1).WrapText = True
    wsOut.Range("A1:G1").AutoFilter
    On Error Resume Next
    wsOut.Activate
    wsOut.Range("A2").Select
    ActiveWindow.FreezePanes = True
    wsOut.Range("A1").Select
    On Error GoTo fail
    TraceLog "formatting done, extraction complete"

    If Not quiet Then
        MsgBox "Done! Created sheet """ & sheetName & """ with " & n & " rows." & vbCrLf & _
               "Fill the Distance and APPOINTMENT columns while planning the route.", _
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
' PrepAuditSheet - parameterised version of the old recorded
' AUDITSORT* macros. Works on the ACTIVE sheet, any date, any
' number of rows. Inserts NOTES/SORT, sorts by suburb/street/
' number, highlights duplicate orders, formats.
'===============================================================

Public Sub PrepAuditSheet()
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
' v2: auto-routing. Orders the stops nearest-neighbour from the
' start point and fills the Distance column with approximate
' driving km (free OSRM routing; falls back to straight-line km).
' Geocoding uses free OpenStreetMap Nominatim with a hidden
' cache sheet so repeat runs are fast.
'===============================================================

Private Sub AutoRoute(ByVal wb As Workbook, ByVal ws As Worksheet, ByVal n As Long, _
                      ByVal startAddr As String, ByVal groupSuburbs As Boolean, _
                      ByVal quiet As Boolean)
    On Error GoTo fail
    Application.StatusBar = "Auto-route: reading rows..."
    Application.Cursor = xlWait

    Dim arr As Variant
    arr = ws.Range("A2").Resize(n, 11).Value2

    ' --- geocode the start point ---
    Dim sLat As Double, sLon As Double
    If Not GeoCodeCached(wb, startAddr & ", Australia", sLat, sLon) Then
        WarnOrRaise quiet, "Could not find the start point """ & startAddr & """. " & _
                    "Check the spelling (e.g. Waitara NSW 2077), or leave the start blank for manual mode.", _
                    "Route extractor"
        Application.StatusBar = False
        Application.Cursor = xlDefault
        Exit Sub
    End If

    ' --- geocode every stop ---
    Dim lat() As Double, lon() As Double, ok() As Boolean
    ReDim lat(1 To n), lon(1 To n), ok(1 To n)
    Dim i As Long, j As Long, q As String
    Dim okCnt As Long
    okCnt = 0
    For i = 1 To n
        q = Trim$(CStr(arr(i, 3))) & ", " & Trim$(CStr(arr(i, 4))) & ", NSW, Australia"
        ok(i) = GeoCodeCached(wb, q, lat(i), lon(i))
        If Not ok(i) Then
            ' fallback: suburb-level lookup so the stop still gets routed
            ok(i) = GeoCodeCached(wb, Trim$(CStr(arr(i, 4))) & ", NSW, Australia", lat(i), lon(i))
        End If
        If ok(i) Then okCnt = okCnt + 1
        If i Mod 5 = 0 Then
            Application.StatusBar = "Auto-route: geocoding " & i & " of " & n
        End If
        DoEvents
    Next i
    TraceLog "autoroute: geocoded " & okCnt & " of " & n

    ' --- build the visit order (nearest neighbour) ---
    Dim order() As Long
    ReDim order(1 To n)
    Dim used() As Boolean
    ReDim used(1 To n)
    Dim cnt As Long
    cnt = 0
    Dim curLat As Double, curLon As Double
    curLat = sLat
    curLon = sLon

    If groupSuburbs Then
        ' suburb by suburb: nearest block first, nearest-neighbour inside each block
        Dim suburbs As Collection
        Set suburbs = New Collection
        Dim key As String, sb As Long
        For i = 1 To n
            key = CStr(arr(i, 8))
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
                    If Not used(i) And ok(i) And StrComp(CStr(arr(i, 8)), key, vbTextCompare) = 0 Then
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
                    If Not used(i) And ok(i) And StrComp(CStr(arr(i, 8)), key, vbTextCompare) = 0 Then
                        d = HavKm(curLat, curLon, lat(i), lon(i))
                        If nearD < 0 Or d < nearD Then
                            nearD = d
                            idx = i
                        End If
                    End If
                Next i
            Loop
        Loop
    Else
        ' one continuous nearest-neighbour chain over all stops
        Dim bestIdx As Long
        Do While cnt < n
            bestD = -1
            bestIdx = 0
            For i = 1 To n
                If Not used(i) And ok(i) Then
                    d = HavKm(curLat, curLon, lat(i), lon(i))
                    If bestD < 0 Or d < bestD Then
                        bestD = d
                        bestIdx = i
                    End If
                End If
            Next i
            If bestIdx = 0 Then Exit Do
            used(bestIdx) = True
            cnt = cnt + 1
            order(cnt) = bestIdx
            curLat = lat(bestIdx)
            curLon = lon(bestIdx)
        Loop
    End If

    ' stops that could not be geocoded: insert each one right after the
    ' last routed stop of its own suburb, so suburb blocks stay intact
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
                If StrComp(CStr(arr(fin.Item(p), 8)), CStr(arr(i, 8)), vbTextCompare) = 0 Then ins = p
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

    ' --- rebuild rows in visit order and fill the Distance column ---
    Dim newArr As Variant
    ReDim newArr(1 To n, 1 To 11)
    Dim src As Long, km As Double, isOsm As Boolean
    For i = 1 To n
        src = order(i)
        For j = 1 To 11
            newArr(i, j) = arr(src, j)
        Next j
        If i = 1 Then
            If ok(src) Then
                km = DriveKm(sLat, sLon, lat(src), lon(src), isOsm)
                newArr(i, 5) = IIf(isOsm, "", "~") & Format(km, "0.0") & " km from " & startAddr
            End If
        Else
            If ok(src) And ok(order(i - 1)) Then
                km = DriveKm(lat(order(i - 1)), lon(order(i - 1)), lat(src), lon(src), isOsm)
                If km < 0.05 Then
                    newArr(i, 5) = "0 km"
                Else
                    newArr(i, 5) = IIf(isOsm, "", "~") & Format(km, "0.0") & " km"
                End If
            End If
        End If
        If i Mod 10 = 0 Then
            Application.StatusBar = "Auto-route: driving distances " & i & " of " & n
        End If
        DoEvents
    Next i

    ws.Range("A2").Resize(n, 11).Value = newArr

    ' array writes coerce numeric-looking strings - re-apply text fix
    For i = 1 To n
        ws.Cells(i + 1, 2).Value = "'" & CStr(newArr(i, 2))
        ws.Cells(i + 1, 11).Value = "'" & CStr(newArr(i, 11))
    Next i

    Application.StatusBar = False
    Application.Cursor = xlDefault
    Exit Sub
fail:
    Application.StatusBar = False
    Application.Cursor = xlDefault
    WarnOrRaise quiet, "Auto-route skipped: " & Err.Description & vbCrLf & _
                "The sheet keeps the sorted list with blank distances.", "Route extractor"
End Sub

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
Private Function DriveKm(ByVal lat1 As Double, ByVal lon1 As Double, _
                         ByVal lat2 As Double, ByVal lon2 As Double, _
                         ByRef isOsm As Boolean) As Double
    isOsm = False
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


