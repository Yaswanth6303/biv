# F1 Racing Analytics — Power BI Dashboard Guide

**Dataset file:** `F1_Racing_Analytics_Dataset.xlsx`
**Theme:** Formula 1 — 2024 Season Analytics
**Goal:** A unique, full-fledged dashboard with custom visuals (not the regular bar/line/pie set), 10 DAX queries graded Easy → High, and a one-page interactive report.

---

## 1. Data Model (set this up first in Power BI)

After loading the Excel file, go to **Model view** and create these relationships (all single-direction, 1-to-many from the lookup tables to the fact tables):

| From (1) | To (Many) | Cardinality |
|---|---|---|
| `Drivers[DriverID]` | `Results[DriverID]` | 1 : * |
| `Constructors[ConstructorID]` | `Results[ConstructorID]` | 1 : * |
| `Constructors[ConstructorID]` | `Drivers[ConstructorID]` | 1 : * |
| `Races[RaceID]` | `Results[RaceID]` | 1 : * |
| `Circuits[CircuitID]` | `Races[CircuitID]` | 1 : * |
| `Races[RaceID]` | `PitStops[RaceID]` | 1 : * |
| `Drivers[DriverID]` | `PitStops[DriverID]` | 1 : * |
| `Races[RaceID]` | `LapTimes[RaceID]` | 1 : * |
| `Drivers[DriverID]` | `LapTimes[DriverID]` | 1 : * |
| `Races[RaceID]` | `DriverStandings[RaceID]` | 1 : * |
| `Drivers[DriverID]` | `DriverStandings[DriverID]` | 1 : * |
| `Races[RaceID]` | `ConstructorStandings[RaceID]` | 1 : * |
| `Constructors[ConstructorID]` | `ConstructorStandings[ConstructorID]` | 1 : * |

Also mark `Races[Date]` as a Date table (or build a separate Calendar table).

---

## 2. The 10 Queries (DAX)

Add a new **Measure Table** in Power BI: Home → Enter Data → name it `_Measures`, give it one dummy column, then create the measures below inside it. Calculated columns live on their respective tables.

### EASY (3) — Basic Measures & Calculated Columns

#### Q1 — Total Points Scored (Measure)
```DAX
Total Points = SUM(Results[TotalPoints])
```

#### Q2 — Total Races Completed (Measure)
```DAX
Total Races =
DISTINCTCOUNT(Results[RaceID])
```

#### Q3 — Driver Age (Calculated Column on `Drivers` table)
```DAX
Driver Age =
DATEDIFF(Drivers[DOB], TODAY(), YEAR)
```

---

### MODERATE (3) — DAX Functions (CALCULATE / FILTER / Time Intel)

#### Q4 — Total Wins per Driver (Measure)
```DAX
Total Wins =
CALCULATE(
    COUNTROWS(Results),
    Results[FinishPosition] = 1
)
```

#### Q5 — Podium Finishes (Measure)
```DAX
Podium Finishes =
CALCULATE(
    COUNTROWS(Results),
    Results[FinishPosition] <= 3,
    NOT(ISBLANK(Results[FinishPosition]))
)
```

#### Q6 — Average Pit Stop Time per Team (Measure)
```DAX
Avg Pit Stop (sec) =
AVERAGEX(
    FILTER(
        PitStops,
        RELATED(Drivers[ConstructorID]) = SELECTEDVALUE(Constructors[ConstructorID])
    ),
    PitStops[DurationSec]
)
```

---

### HIGH (4) — Advanced DAX (RANKX / Variables / Iterators / Dynamic Calc)

#### Q7 — Dynamic Driver Ranking by Points (Measure)
```DAX
Driver Rank =
VAR CurrentPoints = [Total Points]
RETURN
IF(
    ISBLANK(CurrentPoints),
    BLANK(),
    RANKX(
        ALL(Drivers[DriverName]),
        [Total Points],
        ,
        DESC,
        Dense
    )
)
```

#### Q8 — Points Gap to Championship Leader (Measure)
```DAX
Gap to Leader =
VAR LeaderPoints =
    MAXX(
        ALL(Drivers[DriverName]),
        [Total Points]
    )
VAR CurrentPoints = [Total Points]
RETURN
IF(
    CurrentPoints = LeaderPoints,
    "LEADER",
    FORMAT(LeaderPoints - CurrentPoints, "-0") & " pts"
)
```

#### Q9 — DNF Rate % (Reliability KPI) (Measure)
```DAX
DNF Rate % =
VAR TotalRaces = COUNTROWS(Results)
VAR DNFs =
    CALCULATE(
        COUNTROWS(Results),
        SEARCH("DNF", Results[Status], 1, 0) > 0
    )
RETURN
DIVIDE(DNFs, TotalRaces, 0) * 100
```

#### Q10 — Grid-to-Finish Position Change (Overtaking Score) (Measure)
```DAX
Positions Gained =
VAR ValidResults =
    FILTER(
        Results,
        NOT(ISBLANK(Results[FinishPosition]))
    )
RETURN
SUMX(
    ValidResults,
    Results[GridPosition] - Results[FinishPosition]
)
```

> **Tip:** Each measure should be added to the report. Number them visibly so the evaluator can see all 10.

---

## 3. Unique Visuals — from `Get more visuals` (AppSource marketplace)

In Power BI Desktop click the **`...`** at the bottom of the Visualizations pane → **Get more visuals** → search and **Add**.

Use these **uncommon / custom** visuals instead of regular bar/line/pie:

| # | Custom Visual | Use it for | Why it's unique |
|---|---|---|---|
| 1 | **Bullet Chart by OKViz** | Driver points vs target (champion's points) | Single bar with target marker — way better than a regular bar |
| 2 | **Sankey Chart (Microsoft)** | Driver → Team → Country flow of points | Shows flow of championship points visually |
| 3 | **Word Cloud** | Frequency of winning drivers | Quick visual identification of dominant drivers |
| 4 | **Radar / Spider Chart (xViz)** | Compare 2-3 drivers across multiple metrics (Wins, Podiums, Pole, FastestLap, DNF%) | One glance multi-metric comparison |
| 5 | **Tornado Chart** | Grid Position vs Finish Position per driver | Shows overtakers vs draggers |
| 6 | **Decomposition Tree (built-in but underused)** | Drill: Total Points → Team → Driver → Circuit | Interactive AI-driven exploration |
| 7 | **Hierarchy Slicer** | Country → Team → Driver filter cascade | Better than chained slicers |
| 8 | **Chiclet Slicer** | Team logo / color tile selector | Replaces the boring slicer with team-colored tiles |
| 9 | **Card with States by OKViz** | KPI card that turns red/yellow/green by performance | Visual urgency for DNF rate |
| 10 | **Image Grid / Drilldown Choropleth (ZoomCharts)** | World map of race locations colored by attendance | Geographic story |

Pick **at least 4-5 from this list** plus 1-2 built-in visuals (KPI, Card, Decomposition Tree) for a varied, unique look.

---

## 4. Dashboard Layout (One Page)

```
+--------------------------------------------------------------+
|  F1 2024 SEASON ANALYTICS                  [Race Filter ▼]   |
|  [Team Chiclet Slicer:  RBR  FER  MCL  MER  AST  …]          |
+--------------------------------------------------------------+
|  KPI Cards row:                                              |
|  [Total Races] [Total Pts] [#1 Driver] [#1 Team] [DNF Rate]  |
+--------------------------------------------------------------+
|  Sankey: Driver → Team → Country  |  Radar: Driver compare   |
|  (left half)                      |  (right half)            |
+--------------------------------------------------------------+
|  Bullet chart:                    |  Tornado:                |
|  Drivers points vs leader         |  Grid vs Finish (gained) |
+--------------------------------------------------------------+
|  Decomposition Tree:              |  Map: Circuits by        |
|  Points by Team → Driver → Race   |  Attendance              |
+--------------------------------------------------------------+
```

**Color theme:** use the `TeamColor` column from `Constructors` (already in dataset) via *Format → Data colors → fx → Field value → TeamColor*.

---

## 5. Calculations Section (3 marks)

Add a separate page titled **"Calculations"** with a Table visual that displays for every driver:

| Driver | Total Points | Wins | Podiums | DNF % | Rank | Gap to Leader | Pos Gained |
|---|---|---|---|---|---|---|---|

This shows all 10 measures working together — perfect for the calculations rubric.

---

## 6. Report Section (4 marks)

Add a third page titled **"Report"** with text boxes covering:

1. **Objective** — Analyse 2024 F1 season performance across drivers, teams, circuits.
2. **Data Sources** — 9 related tables generated from 2024 season schedule (Ergast-style structure). Refreshable via Excel.
3. **Key Findings** — call out the champion, most reliable team, best overtaker, slowest pit-stop team, etc. (read these from your own dashboard).
4. **Recommendations** — what each team should improve (e.g., Williams reliability, Alpine pit-stop speed).
5. **Insights from Unique Visuals** — explain what the Sankey/Radar/Tornado revealed that a bar chart couldn't.

---

## 7. Live Data (the "NOTE: live data" item)

Two ways to make this "live":

1. **Excel refresh** — keep `F1_Racing_Analytics_Dataset.xlsx` in OneDrive / SharePoint, click *Refresh* in Power BI.
2. **Truly live via Ergast F1 API** — *Home → Get Data → Web* with URL:
   ```
   https://ergast.com/api/f1/current/last/results.json
   ```
   This pulls the most recent race results in JSON; expand the records in Power Query. You can keep our Excel as historical and add the Web source for "current race".

---

## 8. Submission Checklist

- [ ] 10 measures/columns visible in `_Measures` table (3 easy + 3 moderate + 4 high)
- [ ] At least 4 custom visuals from AppSource on the main dashboard
- [ ] Title block on the dashboard page (Queries → Title: 1 mark)
- [ ] One main dashboard page (1 mark for "one dashboard")
- [ ] Calculations page showing all measures in a table (3 marks)
- [ ] Report page with objective / findings / recommendations (4 marks)
- [ ] Live data note: mention Excel refresh + Ergast Web option

---

## 9. File List

| File | Purpose |
|---|---|
| `F1_Racing_Analytics_Dataset.xlsx` | The 9-sheet dataset to import |
| `generate_f1_dataset.py` | Re-run to regenerate the dataset if needed |
| `F1_PowerBI_Dashboard_Guide.md` | This guide |
