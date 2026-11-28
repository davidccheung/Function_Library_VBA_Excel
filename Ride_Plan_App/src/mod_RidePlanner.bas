Attribute VB_Name = "mod_RidePlanner"
'==============================================================================
' mod_RidePlanner
' Workbook macros for Ride Plan App.
'
'   SetupRiderWorkbook  - creates the Settings, Route, Legs, RideLog and Stats
'                         sheets (safe to re-run; existing data is kept)
'   LoadSampleRoute     - fills Route with a short demo loop
'   PlanRoute           - turns Route waypoints into a leg-by-leg plan on Legs
'   LogPlannedRide      - appends the current plan to RideLog
'   RefreshStats        - rebuilds totals and a monthly summary on Stats
'   ClearRoute          - empties Route and Legs
'
' Sheet layouts are defined by the constants below; change them in one place.
'==============================================================================
Option Explicit

Public Const SH_SETTINGS As String = "Settings"
Public Const SH_ROUTE As String = "Route"
Public Const SH_LEGS As String = "Legs"
Public Const SH_LOG As String = "RideLog"
Public Const SH_STATS As String = "Stats"

' Route sheet columns (row 1 = headers, waypoints from row 2)
Private Const RT_NAME As Long = 1
Private Const RT_LAT As Long = 2
Private Const RT_LON As Long = 3
Private Const RT_ELEV As Long = 4
Private Const RT_STOP_MIN As Long = 5      ' planned stop at this waypoint, minutes

' Legs sheet: summary block in rows 1-8, leg table header on row 10
Private Const LG_HEADER_ROW As Long = 10

' RideLog columns
Private Const LOG_DATE As Long = 1
Private Const LOG_ROUTE As Long = 2
Private Const LOG_DIST As Long = 3
Private Const LOG_CLIMB As Long = 4
Private Const LOG_EST_MIN As Long = 5
Private Const LOG_ACT_MIN As Long = 6
Private Const LOG_AVG_KPH As Long = 7
Private Const LOG_KCAL As Long = 8
Private Const LOG_DIFF As Long = 9
Private Const LOG_NOTES As Long = 10

'------------------------------------------------------------------------------
' Setup
'------------------------------------------------------------------------------

Public Sub SetupRiderWorkbook()
    Dim ws As Worksheet

    Set ws = EnsureSheet(SH_SETTINGS)
    If IsEmpty(ws.Range("A1").Value) Then
        ws.Range("A1:C1").Value = Array("Setting", "Value", "Notes")
        AddSetting ws, 2, "RouteName", "My Route", "Name used when logging the ride"
        AddSetting ws, 3, "StartTime", TimeSerial(8, 0, 0), "Planned departure (time of day)"
        AddSetting ws, 4, "FlatSpeedKph", 22, "Your average speed on flat road"
        AddSetting ws, 5, "ClimbRateMph", 600, "Metres climbed per hour (VAM)"
        AddSetting ws, 6, "RiderWeightKg", 75, "Used for calorie estimate"
        AddSetting ws, 7, "TempC", 20, "Expected temperature, for water estimate"
        ws.Range("B3").NumberFormat = "hh:mm"
        StyleHeader ws.Range("A1:C1")
        ws.Columns("A:C").AutoFit
    End If

    Set ws = EnsureSheet(SH_ROUTE)
    If IsEmpty(ws.Range("A1").Value) Then
        ws.Range("A1:E1").Value = Array("Waypoint", "Latitude", "Longitude", "Elevation (m)", "Stop (min)")
        StyleHeader ws.Range("A1:E1")
        ws.Columns("A:E").ColumnWidth = 16
    End If

    EnsureSheet SH_LEGS

    Set ws = EnsureSheet(SH_LOG)
    If IsEmpty(ws.Range("A1").Value) Then
        ws.Range("A1:J1").Value = Array("Date", "Route", "Distance (km)", "Climb (m)", _
            "Est. time (min)", "Actual time (min)", "Avg speed (km/h)", "Calories", _
            "Difficulty", "Notes")
        StyleHeader ws.Range("A1:J1")
        ws.Columns("A").NumberFormat = "yyyy-mm-dd"
        ws.Columns("A:J").ColumnWidth = 14
    End If

    EnsureSheet SH_STATS

    MsgBox "Ride Plan App is ready. Add waypoints on '" & SH_ROUTE & "' (or run LoadSampleRoute), " & _
           "then run PlanRoute.", vbInformation, "Ride Plan App"
End Sub

Public Sub LoadSampleRoute()
    Dim ws As Worksheet
    Set ws = EnsureSheet(SH_ROUTE)
    ClearRoute
    ws.Range("A1:E1").Value = Array("Waypoint", "Latitude", "Longitude", "Elevation (m)", "Stop (min)")
    ws.Range("A2:E2").Value = Array("Start - Town Square", 51.2362, -0.5704, 40, 0)
    ws.Range("A3:E3").Value = Array("River Bridge", 51.2105, -0.5912, 35, 0)
    ws.Range("A4:E4").Value = Array("Hill Top", 51.1812, -0.5521, 240, 10)
    ws.Range("A5:E5").Value = Array("Village Cafe", 51.1988, -0.4987, 95, 25)
    ws.Range("A6:E6").Value = Array("Finish - Town Square", 51.2362, -0.5704, 40, 0)
    StyleHeader ws.Range("A1:E1")
    SetRiderSetting "RouteName", "Sample Hill Loop"
End Sub

Public Sub ClearRoute()
    Dim ws As Worksheet
    Set ws = EnsureSheet(SH_ROUTE)
    If LastRow(ws, RT_NAME) >= 2 Then ws.Range(ws.Cells(2, 1), ws.Cells(LastRow(ws, RT_NAME), RT_STOP_MIN)).ClearContents
    EnsureSheet(SH_LEGS).Cells.Clear
End Sub

'------------------------------------------------------------------------------
' Planning
'------------------------------------------------------------------------------

Public Sub PlanRoute()
    Dim wsR As Worksheet, wsL As Worksheet
    Dim n As Long, i As Long, outRow As Long
    Dim flatKph As Double, vam As Double, startTime As Double
    Dim dist As Double, climb As Double, descent As Double, legMin As Double, stopMin As Double
    Dim cumDist As Double, cumClimb As Double, cumDescent As Double, cumMin As Double, cumStop As Double
    Dim maxGrade As Double, g As Double, b As Double

    Set wsR = EnsureSheet(SH_ROUTE)
    n = LastRow(wsR, RT_NAME)
    If n < 3 Then
        MsgBox "Add at least two waypoints on '" & SH_ROUTE & "' first.", vbExclamation, "Ride Plan App"
        Exit Sub
    End If
    If Not ValidateRoute(wsR, n) Then Exit Sub

    flatKph = CDbl(GetRiderSetting("FlatSpeedKph", 22))
    vam = CDbl(GetRiderSetting("ClimbRateMph", 600))
    startTime = CDbl(GetRiderSetting("StartTime", TimeSerial(8, 0, 0)))

    Set wsL = EnsureSheet(SH_LEGS)
    wsL.Cells.Clear
    wsL.Range(wsL.Cells(LG_HEADER_ROW, 1), wsL.Cells(LG_HEADER_ROW, 13)).Value = Array( _
        "#", "From", "To", "Distance (km)", "Climb (m)", "Descent (m)", "Grade (%)", _
        "Heading", "Ride (min)", "Stop (min)", "Cum. km", "Cum. time", "Arrive")
    StyleHeader wsL.Range(wsL.Cells(LG_HEADER_ROW, 1), wsL.Cells(LG_HEADER_ROW, 13))

    outRow = LG_HEADER_ROW
    maxGrade = -1E+30
    Application.ScreenUpdating = False
    For i = 2 To n - 1
        dist = HaversineKm(wsR.Cells(i, RT_LAT).Value, wsR.Cells(i, RT_LON).Value, _
                           wsR.Cells(i + 1, RT_LAT).Value, wsR.Cells(i + 1, RT_LON).Value)
        climb = ClimbM(Nz(wsR.Cells(i, RT_ELEV).Value), Nz(wsR.Cells(i + 1, RT_ELEV).Value))
        descent = DescentM(Nz(wsR.Cells(i, RT_ELEV).Value), Nz(wsR.Cells(i + 1, RT_ELEV).Value))
        g = GradePct(dist, climb - descent)
        If g > maxGrade Then maxGrade = g
        b = InitialBearing(wsR.Cells(i, RT_LAT).Value, wsR.Cells(i, RT_LON).Value, _
                           wsR.Cells(i + 1, RT_LAT).Value, wsR.Cells(i + 1, RT_LON).Value)
        legMin = EstimateMinutes(dist, climb, flatKph, vam)
        stopMin = Nz(wsR.Cells(i + 1, RT_STOP_MIN).Value)
        ' no stop counted at the finish
        If i + 1 = n Then stopMin = 0

        cumDist = cumDist + dist
        cumClimb = cumClimb + climb
        cumDescent = cumDescent + descent
        cumMin = cumMin + legMin
        cumStop = cumStop + stopMin

        outRow = outRow + 1
        wsL.Cells(outRow, 1).Value = i - 1
        wsL.Cells(outRow, 2).Value = wsR.Cells(i, RT_NAME).Value
        wsL.Cells(outRow, 3).Value = wsR.Cells(i + 1, RT_NAME).Value
        wsL.Cells(outRow, 4).Value = Round(dist, 2)
        wsL.Cells(outRow, 5).Value = Round(climb, 0)
        wsL.Cells(outRow, 6).Value = Round(descent, 0)
        wsL.Cells(outRow, 7).Value = Round(g, 1)
        wsL.Cells(outRow, 8).Value = CompassPoint(b)
        wsL.Cells(outRow, 9).Value = Round(legMin, 0)
        wsL.Cells(outRow, 10).Value = stopMin
        wsL.Cells(outRow, 11).Value = Round(cumDist, 2)
        wsL.Cells(outRow, 12).Value = FormatDuration(cumMin + cumStop)
        ' arrival = start + riding so far + stops before this waypoint
        wsL.Cells(outRow, 13).Value = startTime + (cumMin + cumStop - stopMin) / 1440#
        wsL.Cells(outRow, 13).NumberFormat = "hh:mm"
        If g >= 6 Then wsL.Cells(outRow, 7).Interior.Color = RGB(255, 199, 206)
    Next i
    wsL.Columns("A:M").AutoFit

    WriteSummary wsL, cumDist, cumClimb, cumDescent, cumMin, cumStop, maxGrade, startTime
    Application.ScreenUpdating = True
    wsL.Activate
End Sub

Private Sub WriteSummary(ByVal ws As Worksheet, ByVal dist As Double, ByVal climb As Double, _
                         ByVal descent As Double, ByVal rideMin As Double, ByVal stopMin As Double, _
                         ByVal maxGrade As Double, ByVal startTime As Double)
    Dim kph As Double
    kph = AvgSpeedKph(dist, rideMin)

    ws.Range("A1").Value = "Ride plan: " & GetRiderSetting("RouteName", "My Route")
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14

    Dim labels As Variant, values As Variant, i As Long
    labels = Array("Distance (km)", "Climb / descent (m)", "Riding time", "Total incl. stops", _
                   "Depart / finish", "Difficulty", "Fuel & water")
    values = Array(Round(dist, 1), _
                   Round(climb, 0) & " / " & Round(descent, 0), _
                   FormatDuration(rideMin), _
                   FormatDuration(rideMin + stopMin), _
                   Format$(startTime, "hh:mm") & " / " & Format$(startTime + (rideMin + stopMin) / 1440#, "hh:mm"), _
                   Difficulty(dist, climb) & " (" & Round(EffortPoints(dist, climb), 0) & " pts)", _
                   Round(EstimateCalories(rideMin, CDbl(GetRiderSetting("RiderWeightKg", 75)), kph), 0) & _
                       " kcal, " & WaterLitres(rideMin, CDbl(GetRiderSetting("TempC", 20))) & " L")
    For i = 0 To UBound(labels)
        ws.Cells(2 + i, 1).Value = labels(i)
        ws.Cells(2 + i, 2).Value = values(i)
    Next i
    ws.Range("D2").Value = "Avg moving speed (km/h)"
    ws.Range("E2").Value = Round(kph, 1)
    ws.Range("D3").Value = "Steepest leg (%)"
    ws.Range("E3").Value = Round(maxGrade, 1)
    ws.Range("A2:A8,D2:D3").Font.Bold = True
End Sub

' Checks every waypoint has numeric lat/lon in range. Highlights bad cells.
Private Function ValidateRoute(ByVal ws As Worksheet, ByVal n As Long) As Boolean
    Dim i As Long, ok As Boolean, lat As Variant, lon As Variant
    ok = True
    ws.Range(ws.Cells(2, RT_LAT), ws.Cells(n, RT_LON)).Interior.ColorIndex = xlNone
    For i = 2 To n
        lat = ws.Cells(i, RT_LAT).Value
        lon = ws.Cells(i, RT_LON).Value
        If Not IsNumeric(lat) Or IsEmpty(lat) Then
            ok = False: ws.Cells(i, RT_LAT).Interior.Color = RGB(255, 199, 206)
        ElseIf lat < -90 Or lat > 90 Then
            ok = False: ws.Cells(i, RT_LAT).Interior.Color = RGB(255, 199, 206)
        End If
        If Not IsNumeric(lon) Or IsEmpty(lon) Then
            ok = False: ws.Cells(i, RT_LON).Interior.Color = RGB(255, 199, 206)
        ElseIf lon < -180 Or lon > 180 Then
            ok = False: ws.Cells(i, RT_LON).Interior.Color = RGB(255, 199, 206)
        End If
    Next i
    If Not ok Then MsgBox "Some waypoints have missing or out-of-range coordinates (highlighted).", _
                          vbExclamation, "Ride Plan App"
    ValidateRoute = ok
End Function

'------------------------------------------------------------------------------
' Logging
'------------------------------------------------------------------------------

' Appends the plan on Legs to RideLog. Prompts for the actual time (optional).
Public Sub LogPlannedRide()
    Dim wsL As Worksheet, wsLog As Worksheet
    Dim lastLeg As Long, r As Long
    Dim dist As Double, climb As Double, estMin As Double, actMin As Double
    Dim answer As String, kph As Double

    Set wsL = EnsureSheet(SH_LEGS)
    lastLeg = LastRow(wsL, 1)
    If lastLeg <= LG_HEADER_ROW Then
        MsgBox "Nothing to log - run PlanRoute first.", vbExclamation, "Ride Plan App"
        Exit Sub
    End If

    For r = LG_HEADER_ROW + 1 To lastLeg
        dist = dist + wsL.Cells(r, 4).Value
        climb = climb + wsL.Cells(r, 5).Value
        estMin = estMin + wsL.Cells(r, 9).Value
    Next r

    answer = InputBox("Actual riding time (h:mm), or leave blank if not ridden yet:", "Log ride")
    If Len(Trim$(answer)) > 0 Then
        On Error Resume Next
        actMin = ParseDuration(answer)
        If Err.Number <> 0 Then
            On Error GoTo 0
            MsgBox "Couldn't read '" & answer & "' as a time. Use h:mm, e.g. 1:45.", vbExclamation, "Ride Plan App"
            Exit Sub
        End If
        On Error GoTo 0
    End If

    Set wsLog = EnsureSheet(SH_LOG)
    r = LastRow(wsLog, LOG_DATE) + 1
    If r < 2 Then r = 2
    If actMin > 0 Then kph = AvgSpeedKph(dist, actMin) Else kph = AvgSpeedKph(dist, estMin)

    wsLog.Cells(r, LOG_DATE).Value = Date
    wsLog.Cells(r, LOG_ROUTE).Value = GetRiderSetting("RouteName", "My Route")
    wsLog.Cells(r, LOG_DIST).Value = Round(dist, 2)
    wsLog.Cells(r, LOG_CLIMB).Value = Round(climb, 0)
    wsLog.Cells(r, LOG_EST_MIN).Value = Round(estMin, 0)
    If actMin > 0 Then wsLog.Cells(r, LOG_ACT_MIN).Value = Round(actMin, 0)
    wsLog.Cells(r, LOG_AVG_KPH).Value = Round(kph, 1)
    wsLog.Cells(r, LOG_KCAL).Value = Round(EstimateCalories(IIf(actMin > 0, actMin, estMin), _
                                           CDbl(GetRiderSetting("RiderWeightKg", 75)), kph), 0)
    wsLog.Cells(r, LOG_DIFF).Value = Difficulty(dist, climb)
    wsLog.Cells(r, LOG_NOTES).Value = IIf(actMin > 0, "", "Planned")

    RefreshStats
End Sub

'------------------------------------------------------------------------------
' Stats
'------------------------------------------------------------------------------

Public Sub RefreshStats()
    Dim wsLog As Worksheet, ws As Worksheet
    Dim n As Long, r As Long, rides As Long
    Dim totKm As Double, totClimb As Double, totMin As Double, longest As Double
    Dim longestRoute As String, mins As Double, key As String
    Dim months As Object, k As Variant, agg As Variant, outRow As Long, monthKeys() As String, i As Long, j As Long, tmp As String

    Set wsLog = EnsureSheet(SH_LOG)
    Set ws = EnsureSheet(SH_STATS)
    ws.Cells.Clear
    Dim co As ChartObject
    For Each co In ws.ChartObjects
        co.Delete
    Next co
    Set months = CreateObject("Scripting.Dictionary")

    n = LastRow(wsLog, LOG_DATE)
    For r = 2 To n
        ' only count rides actually ridden (planned-only rows have no actual time)
        If IsNumeric(wsLog.Cells(r, LOG_ACT_MIN).Value) And Not IsEmpty(wsLog.Cells(r, LOG_ACT_MIN).Value) Then
            mins = wsLog.Cells(r, LOG_ACT_MIN).Value
            rides = rides + 1
            totKm = totKm + wsLog.Cells(r, LOG_DIST).Value
            totClimb = totClimb + wsLog.Cells(r, LOG_CLIMB).Value
            totMin = totMin + mins
            If wsLog.Cells(r, LOG_DIST).Value > longest Then
                longest = wsLog.Cells(r, LOG_DIST).Value
                longestRoute = wsLog.Cells(r, LOG_ROUTE).Value
            End If
            key = Format$(wsLog.Cells(r, LOG_DATE).Value, "yyyy-mm")
            If months.Exists(key) Then agg = months(key) Else agg = Array(0#, 0#, 0#, 0&)
            agg(0) = agg(0) + wsLog.Cells(r, LOG_DIST).Value
            agg(1) = agg(1) + wsLog.Cells(r, LOG_CLIMB).Value
            agg(2) = agg(2) + mins
            agg(3) = agg(3) + 1
            months(key) = agg
        End If
    Next r

    ws.Range("A1").Value = "Rider stats"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14
    ws.Range("A2").Value = "Rides completed":   ws.Range("B2").Value = rides
    ws.Range("A3").Value = "Total distance (km)": ws.Range("B3").Value = Round(totKm, 1)
    ws.Range("A4").Value = "Total climb (m)":   ws.Range("B4").Value = Round(totClimb, 0)
    ws.Range("A5").Value = "Total time":        ws.Range("B5").Value = FormatDuration(totMin)
    ws.Range("A6").Value = "Avg ride (km)":     If rides > 0 Then ws.Range("B6").Value = Round(totKm / rides, 1) Else ws.Range("B6").Value = 0
    ws.Range("A7").Value = "Avg speed (km/h)":  ws.Range("B7").Value = Round(AvgSpeedKph(totKm, totMin), 1)
    ws.Range("A8").Value = "Longest ride":      ws.Range("B8").Value = IIf(rides > 0, Round(longest, 1) & " km - " & longestRoute, "-")
    ws.Range("A2:A8").Font.Bold = True

    ws.Range("A10:E10").Value = Array("Month", "Rides", "Distance (km)", "Climb (m)", "Time")
    StyleHeader ws.Range("A10:E10")
    outRow = 10
    If months.Count > 0 Then
        ' sort month keys ascending (simple insertion sort; few entries)
        ReDim monthKeys(0 To months.Count - 1)
        i = 0
        For Each k In months.keys
            monthKeys(i) = k: i = i + 1
        Next k
        For i = 1 To UBound(monthKeys)
            tmp = monthKeys(i): j = i - 1
            Do While j >= 0
                If monthKeys(j) <= tmp Then Exit Do
                monthKeys(j + 1) = monthKeys(j): j = j - 1
            Loop
            monthKeys(j + 1) = tmp
        Next i
        For i = 0 To UBound(monthKeys)
            outRow = outRow + 1
            agg = months(monthKeys(i))
            ws.Cells(outRow, 1).Value = "'" & monthKeys(i)
            ws.Cells(outRow, 2).Value = agg(3)
            ws.Cells(outRow, 3).Value = Round(agg(0), 1)
            ws.Cells(outRow, 4).Value = Round(agg(1), 0)
            ws.Cells(outRow, 5).Value = FormatDuration(agg(2))
        Next i
        AddMonthlyChart ws, outRow
    End If
    ws.Columns("A:E").AutoFit
End Sub

Private Sub AddMonthlyChart(ByVal ws As Worksheet, ByVal lastDataRow As Long)
    Dim co As ChartObject
    Set co = ws.ChartObjects.Add(Left:=ws.Range("G2").Left, Top:=ws.Range("G2").Top, Width:=420, Height:=240)
    With co.Chart
        .ChartType = xlColumnClustered
        .SetSourceData ws.Range(ws.Cells(10, 3), ws.Cells(lastDataRow, 3))
        .SeriesCollection(1).XValues = ws.Range(ws.Cells(11, 1), ws.Cells(lastDataRow, 1))
        .HasTitle = True
        .ChartTitle.Text = "Distance per month (km)"
        .HasLegend = False
    End With
End Sub

'------------------------------------------------------------------------------
' Helpers
'------------------------------------------------------------------------------

Private Function EnsureSheet(ByVal name As String) As Worksheet
    On Error Resume Next
    Set EnsureSheet = ThisWorkbook.Worksheets(name)
    On Error GoTo 0
    If EnsureSheet Is Nothing Then
        Set EnsureSheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        EnsureSheet.Name = name
    End If
End Function

Private Function LastRow(ByVal ws As Worksheet, ByVal col As Long) As Long
    LastRow = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
End Function

Private Sub StyleHeader(ByVal rng As Range)
    rng.Font.Bold = True
    rng.Interior.Color = RGB(31, 78, 121)
    rng.Font.Color = RGB(255, 255, 255)
End Sub

Private Sub AddSetting(ByVal ws As Worksheet, ByVal r As Long, ByVal name As String, _
                       ByVal value As Variant, ByVal note As String)
    ws.Cells(r, 1).Value = name
    ws.Cells(r, 2).Value = value
    ws.Cells(r, 3).Value = note
End Sub

' Reads a setting by name from the Settings sheet; returns defaultValue if absent/blank.
Public Function GetRiderSetting(ByVal name As String, ByVal defaultValue As Variant) As Variant
    Dim ws As Worksheet, hit As Range
    GetRiderSetting = defaultValue
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SH_SETTINGS)
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    Set hit = ws.Columns(1).Find(What:=name, LookAt:=xlWhole, MatchCase:=False)
    If hit Is Nothing Then Exit Function
    If Not IsEmpty(hit.Offset(0, 1).Value) Then GetRiderSetting = hit.Offset(0, 1).Value
End Function

Public Sub SetRiderSetting(ByVal name As String, ByVal value As Variant)
    Dim ws As Worksheet, hit As Range, r As Long
    Set ws = EnsureSheet(SH_SETTINGS)
    Set hit = ws.Columns(1).Find(What:=name, LookAt:=xlWhole, MatchCase:=False)
    If hit Is Nothing Then
        r = LastRow(ws, 1) + 1
        ws.Cells(r, 1).Value = name
        ws.Cells(r, 2).Value = value
    Else
        hit.Offset(0, 1).Value = value
    End If
End Sub

Private Function Nz(ByVal v As Variant) As Double
    If IsNumeric(v) And Not IsEmpty(v) Then Nz = CDbl(v) Else Nz = 0
End Function
