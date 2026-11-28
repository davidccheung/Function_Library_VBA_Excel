Attribute VB_Name = "mod_RideMath"
'==============================================================================
' mod_RideMath
' Pure calculation functions for Ride Plan App. No worksheet access here, so every
' function can be unit tested from mod_RideMathTest and reused from any macro.
'
' Units: distances in km, elevations in metres, speeds in km/h, time in minutes.
'==============================================================================
Option Explicit

Public Const EARTH_RADIUS_KM As Double = 6371.0088
Private Const PI As Double = 3.14159265358979

'------------------------------------------------------------------------------
' Geometry
'------------------------------------------------------------------------------

Private Function Rad(ByVal degrees As Double) As Double
    Rad = degrees * PI / 180#
End Function

Private Function Deg(ByVal radians As Double) As Double
    Deg = radians * 180# / PI
End Function

' VBA has no Atan2 or Asin; these are the standard identities.
Private Function Atan2(ByVal y As Double, ByVal x As Double) As Double
    If x > 0 Then
        Atan2 = Atn(y / x)
    ElseIf x < 0 Then
        If y >= 0 Then Atan2 = Atn(y / x) + PI Else Atan2 = Atn(y / x) - PI
    Else
        If y > 0 Then
            Atan2 = PI / 2
        ElseIf y < 0 Then
            Atan2 = -PI / 2
        Else
            Atan2 = 0
        End If
    End If
End Function

Private Function Asin(ByVal x As Double) As Double
    If x >= 1 Then
        Asin = PI / 2
    ElseIf x <= -1 Then
        Asin = -PI / 2
    Else
        Asin = Atn(x / Sqr(1 - x * x))
    End If
End Function

' Great-circle distance between two lat/lon points (decimal degrees), in km.
Public Function HaversineKm(ByVal lat1 As Double, ByVal lon1 As Double, _
                            ByVal lat2 As Double, ByVal lon2 As Double) As Double
    Dim dLat As Double, dLon As Double, a As Double
    dLat = Rad(lat2 - lat1)
    dLon = Rad(lon2 - lon1)
    a = Sin(dLat / 2) ^ 2 + Cos(Rad(lat1)) * Cos(Rad(lat2)) * Sin(dLon / 2) ^ 2
    HaversineKm = 2 * EARTH_RADIUS_KM * Asin(Sqr(a))
End Function

' Initial compass bearing from point 1 to point 2, 0-360 degrees (0 = north).
Public Function InitialBearing(ByVal lat1 As Double, ByVal lon1 As Double, _
                               ByVal lat2 As Double, ByVal lon2 As Double) As Double
    Dim y As Double, x As Double, b As Double
    y = Sin(Rad(lon2 - lon1)) * Cos(Rad(lat2))
    x = Cos(Rad(lat1)) * Sin(Rad(lat2)) - Sin(Rad(lat1)) * Cos(Rad(lat2)) * Cos(Rad(lon2 - lon1))
    b = Deg(Atan2(y, x))
    b = b - 360# * Int(b / 360#)          ' normalise to [0, 360)
    InitialBearing = b
End Function

' 16-point compass label for a bearing in degrees.
Public Function CompassPoint(ByVal bearing As Double) As String
    Dim pts As Variant, idx As Long
    pts = Array("N", "NNE", "NE", "ENE", "E", "ESE", "SE", "SSE", _
                "S", "SSW", "SW", "WSW", "W", "WNW", "NW", "NNW")
    bearing = bearing - 360# * Int(bearing / 360#)
    idx = Int((bearing + 11.25) / 22.5) Mod 16
    CompassPoint = pts(idx)
End Function

'------------------------------------------------------------------------------
' Elevation
'------------------------------------------------------------------------------

' Metres gained going from elevFrom to elevTo (0 if downhill).
Public Function ClimbM(ByVal elevFrom As Double, ByVal elevTo As Double) As Double
    If elevTo > elevFrom Then ClimbM = elevTo - elevFrom Else ClimbM = 0
End Function

' Metres lost going from elevFrom to elevTo (0 if uphill).
Public Function DescentM(ByVal elevFrom As Double, ByVal elevTo As Double) As Double
    If elevTo < elevFrom Then DescentM = elevFrom - elevTo Else DescentM = 0
End Function

' Average gradient in percent; positive uphill. 0 for a zero-length leg.
Public Function GradePct(ByVal distKm As Double, ByVal riseM As Double) As Double
    If distKm <= 0 Then
        GradePct = 0
    Else
        GradePct = riseM / (distKm * 1000#) * 100#
    End If
End Function

'------------------------------------------------------------------------------
' Time, effort and energy
'------------------------------------------------------------------------------

' Estimated riding minutes: flat time at flatSpeedKph plus climbing time at a
' vertical ascent rate of climbRateMph (metres climbed per hour, a.k.a. VAM).
' Typical VAM: 400 casual, 600 fit recreational, 900+ strong club rider.
Public Function EstimateMinutes(ByVal distKm As Double, ByVal climbMetres As Double, _
                                Optional ByVal flatSpeedKph As Double = 22, _
                                Optional ByVal climbRateMph As Double = 600) As Double
    If flatSpeedKph <= 0 Then Err.Raise 5, "EstimateMinutes", "flatSpeedKph must be > 0"
    If climbRateMph <= 0 Then Err.Raise 5, "EstimateMinutes", "climbRateMph must be > 0"
    EstimateMinutes = distKm / flatSpeedKph * 60# + climbMetres / climbRateMph * 60#
End Function

' Average moving speed implied by a distance and a duration.
Public Function AvgSpeedKph(ByVal distKm As Double, ByVal minutes As Double) As Double
    If minutes <= 0 Then AvgSpeedKph = 0 Else AvgSpeedKph = distKm / (minutes / 60#)
End Function

' MET value for road cycling at a given average speed (Compendium of Physical
' Activities bands).
Public Function CyclingMet(ByVal avgSpeedKph As Double) As Double
    Select Case avgSpeedKph
        Case Is < 16:   CyclingMet = 4#
        Case Is < 19:   CyclingMet = 6.8
        Case Is < 22.5: CyclingMet = 8#
        Case Is < 25.7: CyclingMet = 10#
        Case Is < 30.6: CyclingMet = 12#
        Case Else:      CyclingMet = 15.8
    End Select
End Function

' Rough calories burned: MET x body weight (kg) x hours.
Public Function EstimateCalories(ByVal minutes As Double, ByVal weightKg As Double, _
                                 ByVal avgSpeedKph As Double) As Double
    EstimateCalories = CyclingMet(avgSpeedKph) * weightKg * (minutes / 60#)
End Function

' Effort points: distance plus 1 point per 10 m climbed. A flat 50 km ride and
' a 30 km ride with 200 m of climbing score the same.
Public Function EffortPoints(ByVal distKm As Double, ByVal climbMetres As Double) As Double
    EffortPoints = distKm + climbMetres / 10#
End Function

' Difficulty band from effort points.
Public Function Difficulty(ByVal distKm As Double, ByVal climbMetres As Double) As String
    Dim pts As Double
    pts = EffortPoints(distKm, climbMetres)
    Select Case pts
        Case Is < 40:  Difficulty = "Easy"
        Case Is < 80:  Difficulty = "Moderate"
        Case Is < 140: Difficulty = "Hard"
        Case Else:     Difficulty = "Epic"
    End Select
End Function

' Litres of water to carry: ~0.6 L per riding hour, +0.25 L/h above 25 C.
Public Function WaterLitres(ByVal minutes As Double, Optional ByVal tempC As Double = 20) As Double
    Dim perHour As Double
    perHour = 0.6
    If tempC > 25 Then perHour = perHour + 0.25
    WaterLitres = Round(perHour * minutes / 60#, 1)
End Function

'------------------------------------------------------------------------------
' Formatting
'------------------------------------------------------------------------------

' 95 -> "1:35"; 1500 -> "25:00". Negative input returns "0:00".
Public Function FormatDuration(ByVal minutes As Double) As String
    Dim total As Long
    If minutes < 0 Then minutes = 0
    total = CLng(minutes)
    FormatDuration = CStr(total \ 60) & ":" & Format$(total Mod 60, "00")
End Function

' Parses "h:mm" or "h:mm:ss" (or a plain number of minutes) back to minutes.
Public Function ParseDuration(ByVal text As String) As Double
    Dim parts() As String
    text = Trim$(text)
    If Len(text) = 0 Then Exit Function
    If InStr(text, ":") = 0 Then
        ParseDuration = CDbl(text)
        Exit Function
    End If
    parts = Split(text, ":")
    Select Case UBound(parts)
        Case 1: ParseDuration = CDbl(parts(0)) * 60 + CDbl(parts(1))
        Case 2: ParseDuration = CDbl(parts(0)) * 60 + CDbl(parts(1)) + CDbl(parts(2)) / 60
        Case Else: Err.Raise 5, "ParseDuration", "Unrecognised duration: " & text
    End Select
End Function
