# Ride Plan App

An Excel VBA ride planner for cyclists. Enter your route as a list of waypoints
and it works out each leg's distance, climb, gradient, heading and riding time,
when you'll get to each stop, and your calories and water. It also keeps a log
of your rides with monthly stats and a chart.

## Install

1. Create a new macro-enabled workbook (`RidePlanApp.xlsm`).
2. Open the VBA editor (Alt+F11) and use **File > Import File...** to import:
   - `src/mod_RideMath.bas`: the calculations, with no sheet access
   - `src/mod_RideUDF.bas`: worksheet functions
   - `src/mod_RidePlanner.bas`: macros and sheet layout
   - `tests/mod_RideMathTest.bas`: unit tests (optional)
3. Run `SetupRiderWorkbook`. It creates the **Settings**, **Route**, **Legs**,
   **RideLog** and **Stats** sheets. You can run it again safely: it won't
   overwrite your data.

## Using it

| Macro | What it does |
|---|---|
| `LoadSampleRoute` | Fills **Route** with a demo hill loop |
| `PlanRoute` | Builds the leg-by-leg plan and a summary on **Legs** |
| `LogPlannedRide` | Adds the current plan to **RideLog** and asks for your actual time |
| `RefreshStats` | Rebuilds totals, the monthly table and the chart on **Stats** |
| `ClearRoute` | Empties **Route** and **Legs** |

**Route** columns: Waypoint, Latitude, Longitude, Elevation (m), Stop (min).
Coordinates are in decimal degrees. You can copy them from any map app by
right-clicking a point.

**Settings** you can change: `RouteName`, `StartTime`, `FlatSpeedKph`,
`ClimbRateMph` (metres climbed per hour, also called VAM), `RiderWeightKg` and `TempC`.

A ride logged without an actual time is marked *Planned* and left out of the
stats. Once you've ridden it, type the minutes into the **Actual time** column
and run `RefreshStats`.

Legs steeper than 6% are highlighted.

## Worksheet functions

| Function | Returns |
|---|---|
| `=RIDE_DISTANCE(lat1, lon1, lat2, lon2)` | Great-circle distance in km |
| `=RIDE_BEARING(lat1, lon1, lat2, lon2, [asCompass])` | Bearing in degrees, or a compass point such as "SSE" |
| `=RIDE_GRADE(distKm, riseM)` | Average gradient in % |
| `=RIDE_TIME(distKm, climbM, [flatKph=22], [vam=600])` | Estimated minutes |
| `=RIDE_HMM(minutes)` | Minutes as "h:mm" text |
| `=RIDE_CALORIES(minutes, weightKg, avgKph)` | kcal |
| `=RIDE_DIFFICULTY(distKm, climbM)` | Easy / Moderate / Hard / Epic |
| `=RIDE_WATER(minutes, [tempC=20])` | Litres to carry |

## How the estimates work

- **Distance** is the straight line between waypoints over the Earth's surface
  (haversine formula), not the distance along roads. Adding more waypoints
  gets you closer to the real road distance.
- **Time** is distance ÷ flat speed, plus metres climbed ÷ climb rate.
- **Calories** = MET × weight × hours. The MET value depends on your average
  speed, using the bands from the Compendium of Physical Activities.
- **Difficulty** uses effort points: km + (metres climbed ÷ 10).
  Under 40 is Easy, under 80 Moderate, under 140 Hard, and anything higher Epic.
- **Water**: 0.6 L per hour, plus 0.25 L per hour above 25 °C.

## Tests

In the VBA editor, run `RunAllRideTests` and check the Immediate window
(Ctrl+G) for the pass and fail counts.
