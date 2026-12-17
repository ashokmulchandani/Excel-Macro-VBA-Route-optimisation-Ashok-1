Attribute VB_Name = "DormantAutoRoute"
Option Explicit

' DORMANT AUTO-ROUTE CODE - kept for future improvements.
' This module is NOT imported into PERSONAL.XLSB. It contains the
' old automatic route engine (geocoding + free routing + Gemini
' import) that was replaced by the manual Gemini copy-paste
' workflow in v4. To revive: copy the procedures back into
' RouteExtractor.bas. NOTE: it calls TraceLog / SafeStr /
' WarnOrRaise which live in RouteExtractor - import this module
' together with that one if you ever use it.

'===============================================================
' Dormant AutoRoute (removed from RouteExtractor on 17 Dec 2026 -
' kept here for possible future auto-route improvements)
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

'===============================================================
' Dormant LoadGemini (removed from RouteExtractor on 17 Dec 2026 -
' kept here for possible future auto-route improvements)
'===============================================================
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

'===============================================================
' Dormant GeoCodeCached (removed from RouteExtractor on 17 Dec 2026 -
' kept here for possible future auto-route improvements)
'===============================================================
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

'===============================================================
' Dormant DriveKm (removed from RouteExtractor on 17 Dec 2026 -
' kept here for possible future auto-route improvements)
'===============================================================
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

'===============================================================
' Dormant HavKm (removed from RouteExtractor on 17 Dec 2026 -
' kept here for possible future auto-route improvements)
'===============================================================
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

'===============================================================
' Dormant HttpGet (removed from RouteExtractor on 17 Dec 2026 -
' kept here for possible future auto-route improvements)
'===============================================================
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
' Dormant TestWrapSOR (removed from RouteExtractor on 17 Dec 2026 -
' kept here for possible future auto-route improvements)
'===============================================================
Public Sub TestWrapSOR(ByVal ws As Worksheet, ByVal area As String)
    On Error GoTo fail
    AddSORCore ws, area, True
    TraceLog "SOR WRAP: completed OK"
    Exit Sub
fail:
    TraceLog "SOR WRAP ERR: " & Err.Number & " " & Err.Description & " line " & Erl
    Err.Clear
End Sub

