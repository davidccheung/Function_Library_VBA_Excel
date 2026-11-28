Attribute VB_Name = "mod_RideUDF"
'==============================================================================
' mod_RideUDF
' Worksheet functions (UDFs) wrapping mod_RideMath, so the maths works directly
' in cells, e.g.  =RIDE_DISTANCE(B2,C2,B3,C3)
' Bad input returns #VALUE! instead of raising a VBA error dialog.
'==============================================================================
Option Explicit

Public Function RIDE_DISTANCE(lat1 As Variant, lon1 As Variant, _
                              lat2 As Variant, lon2 As Variant) As Variant
    On Error GoTo Bad
    RIDE_DISTANCE = HaversineKm(CDbl(lat1), CDbl(lon1), CDbl(lat2), CDbl(lon2))
    Exit Function
Bad:
    RIDE_DISTANCE = CVErr(xlErrValue)
End Function

Public Function RIDE_BEARING(lat1 As Variant, lon1 As Variant, _
                             lat2 As Variant, lon2 As Variant, _
                             Optional asCompass As Boolean = False) As Variant
    On Error GoTo Bad
    Dim b As Double
    b = InitialBearing(CDbl(lat1), CDbl(lon1), CDbl(lat2), CDbl(lon2))
    If asCompass Then RIDE_BEARING = CompassPoint(b) Else RIDE_BEARING = b
    Exit Function
Bad:
    RIDE_BEARING = CVErr(xlErrValue)
End Function

Public Function RIDE_GRADE(distKm As Variant, riseM As Variant) As Variant
    On Error GoTo Bad
    RIDE_GRADE = GradePct(CDbl(distKm), CDbl(riseM))
    Exit Function
Bad:
    RIDE_GRADE = CVErr(xlErrValue)
End Function

' Returns minutes. Wrap with RIDE_HMM() for "h:mm" text.
Public Function RIDE_TIME(distKm As Variant, climbM As Variant, _
                          Optional flatSpeedKph As Variant = 22, _
                          Optional climbRateMph As Variant = 600) As Variant
    On Error GoTo Bad
    RIDE_TIME = EstimateMinutes(CDbl(distKm), CDbl(climbM), CDbl(flatSpeedKph), CDbl(climbRateMph))
    Exit Function
Bad:
    RIDE_TIME = CVErr(xlErrValue)
End Function

Public Function RIDE_HMM(minutes As Variant) As Variant
    On Error GoTo Bad
    RIDE_HMM = FormatDuration(CDbl(minutes))
    Exit Function
Bad:
    RIDE_HMM = CVErr(xlErrValue)
End Function

Public Function RIDE_CALORIES(minutes As Variant, weightKg As Variant, avgSpeedKph As Variant) As Variant
    On Error GoTo Bad
    RIDE_CALORIES = EstimateCalories(CDbl(minutes), CDbl(weightKg), CDbl(avgSpeedKph))
    Exit Function
Bad:
    RIDE_CALORIES = CVErr(xlErrValue)
End Function

Public Function RIDE_DIFFICULTY(distKm As Variant, climbM As Variant) As Variant
    On Error GoTo Bad
    RIDE_DIFFICULTY = Difficulty(CDbl(distKm), CDbl(climbM))
    Exit Function
Bad:
    RIDE_DIFFICULTY = CVErr(xlErrValue)
End Function

Public Function RIDE_WATER(minutes As Variant, Optional tempC As Variant = 20) As Variant
    On Error GoTo Bad
    RIDE_WATER = WaterLitres(CDbl(minutes), CDbl(tempC))
    Exit Function
Bad:
    RIDE_WATER = CVErr(xlErrValue)
End Function
