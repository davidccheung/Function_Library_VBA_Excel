Attribute VB_Name = "mod_RideMathTest"
'==============================================================================
' mod_RideMathTest
' Unit tests for mod_RideMath. Run RunAllRideTests from the VBA editor
' (F5) and read the results in the Immediate window (Ctrl+G).
'==============================================================================
Option Explicit

Private mPassed As Long
Private mFailures As Long

Public Function RunAllRideTests() As Boolean
    mPassed = 0: mFailures = 0
    Debug.Print String(60, "-")
    Debug.Print "Ride Plan App tests  " & Format$(Now, "yyyy-mm-dd hh:nn:ss")

    Test_Haversine
    Test_Bearing
    Test_Compass
    Test_Elevation
    Test_Time
    Test_Energy
    Test_Difficulty
    Test_Water
    Test_Formatting

    Debug.Print "Passed: " & mPassed & "   Failed: " & mFailures
    RunAllRideTests = (mFailures = 0)
End Function

Private Sub Test_Haversine()
    AssertNear "London-Paris km", 343.56, HaversineKm(51.5074, -0.1278, 48.8566, 2.3522), 0.05
    AssertNear "1 deg longitude at equator", 111.195, HaversineKm(0, 0, 0, 1), 0.01
    AssertNear "same point", 0, HaversineKm(10, 10, 10, 10), 0.000001
End Sub

Private Sub Test_Bearing()
    AssertNear "due north", 0, InitialBearing(0, 0, 1, 0), 0.000001
    AssertNear "due east", 90, InitialBearing(0, 0, 0, 1), 0.000001
    AssertNear "due west", 270, InitialBearing(0, 0, 0, -1), 0.000001
    AssertNear "London-Paris bearing", 148.12, InitialBearing(51.5074, -0.1278, 48.8566, 2.3522), 0.05
End Sub

Private Sub Test_Compass()
    AssertEqual "0 is N", "N", CompassPoint(0)
    AssertEqual "359 is N", "N", CompassPoint(359)
    AssertEqual "11.24 is N", "N", CompassPoint(11.24)
    AssertEqual "11.25 is NNE", "NNE", CompassPoint(11.25)
    AssertEqual "148 is SSE", "SSE", CompassPoint(148.1)
    AssertEqual "270 is W", "W", CompassPoint(270)
    AssertEqual "-90 wraps to W", "W", CompassPoint(-90)
End Sub

Private Sub Test_Elevation()
    AssertNear "climb up", 50, ClimbM(100, 150), 0
    AssertNear "climb down is 0", 0, ClimbM(150, 100), 0
    AssertNear "descent", 50, DescentM(150, 100), 0
    AssertNear "5% grade", 5, GradePct(1, 50), 0.000001
    AssertNear "zero-length grade", 0, GradePct(0, 50), 0
End Sub

Private Sub Test_Time()
    AssertNear "flat hour", 60, EstimateMinutes(22, 0, 22, 600), 0.000001
    AssertNear "flat + 600m climb", 120, EstimateMinutes(22, 600, 22, 600), 0.000001
    AssertNear "avg speed", 20, AvgSpeedKph(30, 90), 0.000001
    AssertNear "avg speed zero time", 0, AvgSpeedKph(30, 0), 0
End Sub

Private Sub Test_Energy()
    AssertNear "MET at 20 km/h", 8, CyclingMet(20), 0
    AssertNear "MET slow", 4, CyclingMet(12), 0
    AssertNear "MET fast", 15.8, CyclingMet(35), 0
    AssertNear "kcal 1h 75kg 20kph", 600, EstimateCalories(60, 75, 20), 0.000001
End Sub

Private Sub Test_Difficulty()
    AssertEqual "easy", "Easy", Difficulty(20, 100)
    AssertEqual "moderate", "Moderate", Difficulty(30, 200)
    AssertEqual "hard", "Hard", Difficulty(90, 300)
    AssertEqual "epic", "Epic", Difficulty(100, 500)
    AssertNear "effort points", 50, EffortPoints(30, 200), 0
End Sub

Private Sub Test_Water()
    AssertNear "2h mild", 1.2, WaterLitres(120, 20), 0.000001
    AssertNear "2h hot", 1.7, WaterLitres(120, 30), 0.000001
End Sub

Private Sub Test_Formatting()
    AssertEqual "95 min", "1:35", FormatDuration(95)
    AssertEqual "0 min", "0:00", FormatDuration(0)
    AssertEqual "negative", "0:00", FormatDuration(-5)
    AssertEqual "25 hours", "25:00", FormatDuration(1500)
    AssertNear "parse h:mm", 105, ParseDuration("1:45"), 0.000001
    AssertNear "parse h:mm:ss", 90.5, ParseDuration("1:30:30"), 0.000001
    AssertNear "parse minutes", 45, ParseDuration("45"), 0.000001
    AssertNear "parse blank", 0, ParseDuration(""), 0
End Sub

'------------------------------------------------------------------------------
Private Sub AssertNear(ByVal label As String, ByVal expected As Double, _
                       ByVal actual As Double, ByVal tolerance As Double)
    If Abs(expected - actual) <= tolerance Then
        mPassed = mPassed + 1
    Else
        mFailures = mFailures + 1
        Debug.Print "FAIL " & label & ": expected " & expected & ", got " & actual
    End If
End Sub

Private Sub AssertEqual(ByVal label As String, ByVal expected As String, ByVal actual As String)
    If expected = actual Then
        mPassed = mPassed + 1
    Else
        mFailures = mFailures + 1
        Debug.Print "FAIL " & label & ": expected '" & expected & "', got '" & actual & "'"
    End If
End Sub
