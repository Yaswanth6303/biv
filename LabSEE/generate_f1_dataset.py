"""
F1 Racing Analytics Dataset Generator
======================================
Generates a multi-sheet Excel workbook with realistic 2024 F1 season data
for building a Power BI dashboard.

Tables (related via foreign keys for Power BI relationships):
  - Drivers           (DriverID, Name, Team, Nationality, DOB, Number, ...)
  - Constructors      (ConstructorID, Team, Base, Chassis, Engine, ...)
  - Circuits          (CircuitID, Name, Country, Length_km, Laps, ...)
  - Races             (RaceID, Round, Date, CircuitID, Weather, ...)
  - Results           (ResultID, RaceID, DriverID, ConstructorID, Grid, Position, Points, Fastest_Lap, Status, ...)
  - LapTimes          (RaceID, DriverID, Lap, Time_Seconds)
  - PitStops          (RaceID, DriverID, Stop_No, Lap, Duration_Sec)
  - DriverStandings   (computed snapshot per round)
  - ConstructorStandings
"""

import pandas as pd
import numpy as np
from datetime import date, timedelta
import os
import random

random.seed(42)
np.random.seed(42)

OUT_DIR = "/Users/yaswanthgudivada/Documents/RVCE/Semesters/AY 2025-2026/Semester-2/BIV/LabSessions/LabSEE"
OUT_FILE = os.path.join(OUT_DIR, "F1_Racing_Analytics_Dataset.xlsx")

# ---------------------------------------------------------------
# 1. CONSTRUCTORS  (10 teams - real 2024 grid)
# ---------------------------------------------------------------
constructors = pd.DataFrame([
    [1, "Red Bull Racing",      "Milton Keynes, UK",   "RB20",     "Honda RBPT", 2005, "Christian Horner", "#1E5BC6"],
    [2, "Ferrari",               "Maranello, Italy",    "SF-24",    "Ferrari",     1950, "Frederic Vasseur", "#DC0000"],
    [3, "McLaren",               "Woking, UK",          "MCL38",    "Mercedes",    1966, "Andrea Stella",     "#FF8000"],
    [4, "Mercedes",              "Brackley, UK",        "W15",      "Mercedes",    1970, "Toto Wolff",        "#27F4D2"],
    [5, "Aston Martin",          "Silverstone, UK",     "AMR24",    "Mercedes",    2021, "Mike Krack",        "#229971"],
    [6, "Alpine",                "Enstone, UK",         "A524",     "Renault",     1981, "Bruno Famin",       "#0093CC"],
    [7, "Williams",              "Grove, UK",           "FW46",     "Mercedes",    1977, "James Vowles",      "#64C4FF"],
    [8, "RB",                    "Faenza, Italy",       "VCARB 01", "Honda RBPT",  1985, "Laurent Mekies",    "#6692FF"],
    [9, "Kick Sauber",           "Hinwil, Switzerland", "C44",      "Ferrari",     1993, "Alessandro Alunni", "#52E252"],
    [10,"Haas",                  "Kannapolis, USA",     "VF-24",    "Ferrari",     2016, "Ayao Komatsu",      "#B6BABD"],
], columns=["ConstructorID","Team","Base","Chassis","Engine","FoundedYear","TeamPrincipal","TeamColor"])

# ---------------------------------------------------------------
# 2. DRIVERS  (20 drivers - real 2024 grid)
# ---------------------------------------------------------------
drivers = pd.DataFrame([
    [1,  "Max Verstappen",  "Netherlands", "1997-09-30", 1,  1, 2015, "NED"],
    [2,  "Sergio Perez",    "Mexico",      "1990-01-26", 11, 1, 2011, "MEX"],
    [3,  "Charles Leclerc", "Monaco",      "1997-10-16", 16, 2, 2018, "MON"],
    [4,  "Carlos Sainz",    "Spain",       "1994-09-01", 55, 2, 2015, "ESP"],
    [5,  "Lando Norris",    "UK",          "1999-11-13", 4,  3, 2019, "GBR"],
    [6,  "Oscar Piastri",   "Australia",   "2001-04-06", 81, 3, 2023, "AUS"],
    [7,  "Lewis Hamilton",  "UK",          "1985-01-07", 44, 4, 2007, "GBR"],
    [8,  "George Russell",  "UK",          "1998-02-15", 63, 4, 2019, "GBR"],
    [9,  "Fernando Alonso", "Spain",       "1981-07-29", 14, 5, 2001, "ESP"],
    [10, "Lance Stroll",    "Canada",      "1998-10-29", 18, 5, 2017, "CAN"],
    [11, "Pierre Gasly",    "France",      "1996-02-07", 10, 6, 2017, "FRA"],
    [12, "Esteban Ocon",    "France",      "1996-09-17", 31, 6, 2016, "FRA"],
    [13, "Alex Albon",      "Thailand",    "1996-03-23", 23, 7, 2019, "THA"],
    [14, "Logan Sargeant",  "USA",         "2000-12-31", 2,  7, 2023, "USA"],
    [15, "Yuki Tsunoda",    "Japan",       "2000-05-11", 22, 8, 2021, "JPN"],
    [16, "Daniel Ricciardo","Australia",   "1989-07-01", 3,  8, 2011, "AUS"],
    [17, "Valtteri Bottas", "Finland",     "1989-08-28", 77, 9, 2013, "FIN"],
    [18, "Zhou Guanyu",     "China",       "1999-05-30", 24, 9, 2022, "CHN"],
    [19, "Kevin Magnussen", "Denmark",     "1992-10-05", 20, 10,2014, "DEN"],
    [20, "Nico Hulkenberg", "Germany",     "1987-08-19", 27, 10,2010, "GER"],
], columns=["DriverID","DriverName","Nationality","DOB","CarNumber","ConstructorID","DebutYear","Code"])
drivers["DOB"] = pd.to_datetime(drivers["DOB"])

# ---------------------------------------------------------------
# 3. CIRCUITS  (24 races of 2024 season)
# ---------------------------------------------------------------
circuits = pd.DataFrame([
    [1,  "Bahrain International Circuit",  "Sakhir",         "Bahrain",      5.412, 57, "Permanent",  2004],
    [2,  "Jeddah Corniche Circuit",        "Jeddah",         "Saudi Arabia", 6.174, 50, "Street",     2021],
    [3,  "Albert Park Circuit",            "Melbourne",      "Australia",    5.278, 58, "Street",     1996],
    [4,  "Suzuka International",           "Suzuka",         "Japan",        5.807, 53, "Permanent",  1987],
    [5,  "Shanghai International",         "Shanghai",       "China",        5.451, 56, "Permanent",  2004],
    [6,  "Miami International Autodrome",  "Miami",          "USA",          5.412, 57, "Street",     2022],
    [7,  "Autodromo Enzo e Dino Ferrari",  "Imola",          "Italy",        4.909, 63, "Permanent",  1980],
    [8,  "Circuit de Monaco",              "Monte Carlo",    "Monaco",       3.337, 78, "Street",     1950],
    [9,  "Circuit Gilles Villeneuve",      "Montreal",       "Canada",       4.361, 70, "Semi-Street",1978],
    [10, "Circuit de Barcelona-Catalunya", "Barcelona",      "Spain",        4.657, 66, "Permanent",  1991],
    [11, "Red Bull Ring",                  "Spielberg",      "Austria",      4.318, 71, "Permanent",  1970],
    [12, "Silverstone Circuit",            "Silverstone",    "UK",           5.891, 52, "Permanent",  1950],
    [13, "Hungaroring",                    "Budapest",       "Hungary",      4.381, 70, "Permanent",  1986],
    [14, "Spa-Francorchamps",              "Stavelot",       "Belgium",      7.004, 44, "Permanent",  1950],
    [15, "Zandvoort",                      "Zandvoort",      "Netherlands",  4.259, 72, "Permanent",  1952],
    [16, "Monza",                          "Monza",          "Italy",        5.793, 53, "Permanent",  1950],
    [17, "Baku City Circuit",              "Baku",           "Azerbaijan",   6.003, 51, "Street",     2016],
    [18, "Marina Bay Street Circuit",      "Singapore",      "Singapore",    4.940, 62, "Street",     2008],
    [19, "Circuit of the Americas",        "Austin",         "USA",          5.513, 56, "Permanent",  2012],
    [20, "Autodromo Hermanos Rodriguez",   "Mexico City",    "Mexico",       4.304, 71, "Permanent",  1963],
    [21, "Interlagos",                     "Sao Paulo",      "Brazil",       4.309, 71, "Permanent",  1973],
    [22, "Las Vegas Strip Circuit",        "Las Vegas",      "USA",          6.201, 50, "Street",     2023],
    [23, "Lusail International",           "Lusail",         "Qatar",        5.419, 57, "Permanent",  2021],
    [24, "Yas Marina Circuit",             "Abu Dhabi",      "UAE",          5.281, 58, "Permanent",  2009],
], columns=["CircuitID","CircuitName","Location","Country","LengthKm","Laps","Type","FirstGP"])

# ---------------------------------------------------------------
# 4. RACES  (2024 season schedule, one race per circuit)
# ---------------------------------------------------------------
race_dates = [
    "2024-03-02","2024-03-09","2024-03-24","2024-04-07","2024-04-21","2024-05-05",
    "2024-05-19","2024-05-26","2024-06-09","2024-06-23","2024-06-30","2024-07-07",
    "2024-07-21","2024-07-28","2024-08-25","2024-09-01","2024-09-15","2024-09-22",
    "2024-10-20","2024-10-27","2024-11-03","2024-11-23","2024-12-01","2024-12-08"
]
weathers = ["Sunny","Cloudy","Sunny","Sunny","Cloudy","Sunny","Wet","Cloudy","Sunny","Sunny",
            "Sunny","Cloudy","Sunny","Wet","Cloudy","Sunny","Sunny","Hot","Sunny","Sunny",
            "Cloudy","Cool","Hot","Sunny"]
race_names = ["Bahrain GP","Saudi Arabian GP","Australian GP","Japanese GP","Chinese GP","Miami GP",
              "Emilia Romagna GP","Monaco GP","Canadian GP","Spanish GP","Austrian GP","British GP",
              "Hungarian GP","Belgian GP","Dutch GP","Italian GP","Azerbaijan GP","Singapore GP",
              "United States GP","Mexico City GP","Sao Paulo GP","Las Vegas GP","Qatar GP","Abu Dhabi GP"]

races = pd.DataFrame({
    "RaceID":   range(1, 25),
    "Round":    range(1, 25),
    "Season":   [2024]*24,
    "RaceName": race_names,
    "CircuitID":range(1, 25),
    "Date":     pd.to_datetime(race_dates),
    "Weather":  weathers,
    "AirTempC": np.random.randint(15, 38, 24),
    "TrackTempC":np.random.randint(20, 50, 24),
    "Attendance":np.random.randint(80000, 400000, 24),
})

# ---------------------------------------------------------------
# 5. RESULTS  (per race, all 20 drivers)
# ---------------------------------------------------------------
# Performance tiers (loosely 2024 pecking order) drive expected finishing position
team_strength = {1:1, 3:2, 2:3, 4:4, 5:5, 8:6, 7:7, 6:8, 9:9, 10:10}  # ConstructorID -> tier
driver_skill_mod = {  # within-team modifier (lower is better)
    1: -0.5, 2: 0.5,    # Verstappen / Perez
    3: -0.2, 4: 0.2,    # Leclerc / Sainz
    5: -0.3, 6: 0.3,    # Norris / Piastri
    7:  0.0, 8: 0.0,    # Hamilton / Russell
    9: -0.2, 10:0.5,    # Alonso / Stroll
    11:-0.1, 12:0.1,
    13:-0.4, 14:0.6,
    15:-0.2, 16:0.2,
    17:-0.1, 18:0.1,
    19: 0.0, 20:0.0,
}

points_table = {1:25,2:18,3:15,4:12,5:10,6:8,7:6,8:4,9:2,10:1}
statuses = ["Finished"]*85 + ["+1 Lap"]*8 + ["DNF - Mechanical"]*3 + ["DNF - Accident"]*3 + ["DNF - Engine"]*1

result_rows = []
result_id = 1
for race in races.itertuples():
    # Compute expected score per driver, then add noise to get grid + finishing order
    rows = []
    for d in drivers.itertuples():
        tier = team_strength[d.ConstructorID]
        skill = driver_skill_mod[d.DriverID]
        # Qualifying performance
        qual_score = tier + skill + np.random.normal(0, 0.6)
        # Race performance
        race_score = tier + skill + np.random.normal(0, 0.8)
        rows.append((d.DriverID, d.ConstructorID, qual_score, race_score))
    # Sort by qual_score -> grid
    rows.sort(key=lambda r: r[2])
    grid_map = {row[0]: i+1 for i, row in enumerate(rows)}
    # Sort by race_score -> finishing
    rows.sort(key=lambda r: r[3])
    fastest_lap_driver = random.choice([rows[0][0], rows[1][0], rows[2][0]])
    for finish_pos, (driver_id, constructor_id, _qs, _rs) in enumerate(rows, start=1):
        status = random.choice(statuses)
        if "DNF" in status:
            finish_pos_display = None
            points = 0
            laps_completed = np.random.randint(5, race.RaceID.bit_length()*5 + 20)
        else:
            finish_pos_display = finish_pos
            points = points_table.get(finish_pos, 0)
            laps_completed = circuits.loc[circuits["CircuitID"] == race.CircuitID, "Laps"].iloc[0]
            if status == "+1 Lap":
                laps_completed -= 1
        fastest_lap_bonus = 1 if (driver_id == fastest_lap_driver and finish_pos_display and finish_pos_display <= 10) else 0
        total_points = points + fastest_lap_bonus
        result_rows.append([
            result_id, race.RaceID, driver_id, constructor_id,
            grid_map[driver_id], finish_pos_display, points, fastest_lap_bonus,
            total_points, status, laps_completed,
            1 if driver_id == fastest_lap_driver else 0,
        ])
        result_id += 1

results = pd.DataFrame(result_rows, columns=[
    "ResultID","RaceID","DriverID","ConstructorID","GridPosition","FinishPosition",
    "Points","FastestLapBonus","TotalPoints","Status","LapsCompleted","HasFastestLap"
])

# ---------------------------------------------------------------
# 6. PIT STOPS
# ---------------------------------------------------------------
pit_rows = []
for race in races.itertuples():
    laps_total = circuits.loc[circuits["CircuitID"] == race.CircuitID, "Laps"].iloc[0]
    for d in drivers.itertuples():
        n_stops = np.random.choice([1, 2, 3], p=[0.2, 0.65, 0.15])
        used = set()
        for stop in range(1, n_stops + 1):
            lap = np.random.randint(8, laps_total - 5)
            while lap in used:
                lap = np.random.randint(8, laps_total - 5)
            used.add(lap)
            duration = round(np.random.normal(2.6, 0.4), 2)
            duration = max(2.1, duration)
            pit_rows.append([race.RaceID, d.DriverID, stop, lap, duration])
pit_stops = pd.DataFrame(pit_rows, columns=["RaceID","DriverID","StopNumber","Lap","DurationSec"])

# ---------------------------------------------------------------
# 7. LAP TIMES  (sample per race - one lap-time avg per driver per race)
# ---------------------------------------------------------------
lap_rows = []
for race in races.itertuples():
    base = circuits.loc[circuits["CircuitID"] == race.CircuitID, "LengthKm"].iloc[0] * 12  # ~12s per km
    for d in drivers.itertuples():
        tier = team_strength[d.ConstructorID]
        skill = driver_skill_mod[d.DriverID]
        avg_lap = base + tier * 0.3 + skill * 0.15 + np.random.normal(0, 0.4)
        best_lap = avg_lap - abs(np.random.normal(0.7, 0.2))
        lap_rows.append([race.RaceID, d.DriverID, round(avg_lap, 3), round(best_lap, 3)])
lap_times = pd.DataFrame(lap_rows, columns=["RaceID","DriverID","AvgLapSec","BestLapSec"])

# ---------------------------------------------------------------
# 8. DRIVER STANDINGS (cumulative after each round)
# ---------------------------------------------------------------
standings_rows = []
cum_points = {d: 0 for d in drivers["DriverID"]}
cum_wins   = {d: 0 for d in drivers["DriverID"]}
cum_podiums= {d: 0 for d in drivers["DriverID"]}
for r in races.itertuples():
    race_res = results[results["RaceID"] == r.RaceID]
    for row in race_res.itertuples():
        cum_points[row.DriverID] += row.TotalPoints
        if row.FinishPosition == 1: cum_wins[row.DriverID] += 1
        if row.FinishPosition is not None and row.FinishPosition <= 3:
            cum_podiums[row.DriverID] += 1
    # Now rank
    sorted_drivers = sorted(cum_points.items(), key=lambda x: -x[1])
    for rank, (drv, pts) in enumerate(sorted_drivers, start=1):
        standings_rows.append([r.RaceID, r.Round, drv, pts, cum_wins[drv], cum_podiums[drv], rank])
driver_standings = pd.DataFrame(standings_rows, columns=[
    "RaceID","Round","DriverID","CumulativePoints","Wins","Podiums","ChampionshipRank"
])

# ---------------------------------------------------------------
# 9. CONSTRUCTOR STANDINGS
# ---------------------------------------------------------------
cs_rows = []
cum_team_points = {c: 0 for c in constructors["ConstructorID"]}
cum_team_wins   = {c: 0 for c in constructors["ConstructorID"]}
for r in races.itertuples():
    race_res = results[results["RaceID"] == r.RaceID]
    for row in race_res.itertuples():
        cum_team_points[row.ConstructorID] += row.TotalPoints
        if row.FinishPosition == 1: cum_team_wins[row.ConstructorID] += 1
    sorted_teams = sorted(cum_team_points.items(), key=lambda x: -x[1])
    for rank, (cid, pts) in enumerate(sorted_teams, start=1):
        cs_rows.append([r.RaceID, r.Round, cid, pts, cum_team_wins[cid], rank])
constructor_standings = pd.DataFrame(cs_rows, columns=[
    "RaceID","Round","ConstructorID","CumulativePoints","Wins","ChampionshipRank"
])

# ---------------------------------------------------------------
# WRITE ALL SHEETS
# ---------------------------------------------------------------
with pd.ExcelWriter(OUT_FILE, engine="openpyxl") as writer:
    drivers.to_excel(writer,               sheet_name="Drivers",               index=False)
    constructors.to_excel(writer,          sheet_name="Constructors",          index=False)
    circuits.to_excel(writer,              sheet_name="Circuits",              index=False)
    races.to_excel(writer,                 sheet_name="Races",                 index=False)
    results.to_excel(writer,               sheet_name="Results",               index=False)
    pit_stops.to_excel(writer,             sheet_name="PitStops",              index=False)
    lap_times.to_excel(writer,             sheet_name="LapTimes",              index=False)
    driver_standings.to_excel(writer,      sheet_name="DriverStandings",       index=False)
    constructor_standings.to_excel(writer, sheet_name="ConstructorStandings",  index=False)

print(f"Wrote: {OUT_FILE}")
print("Sheets:")
print(f"  Drivers:               {len(drivers)} rows")
print(f"  Constructors:          {len(constructors)} rows")
print(f"  Circuits:              {len(circuits)} rows")
print(f"  Races:                 {len(races)} rows")
print(f"  Results:               {len(results)} rows")
print(f"  PitStops:              {len(pit_stops)} rows")
print(f"  LapTimes:              {len(lap_times)} rows")
print(f"  DriverStandings:       {len(driver_standings)} rows")
print(f"  ConstructorStandings:  {len(constructor_standings)} rows")
