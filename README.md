# Course Scheduler — MIP Solver

A senior capstone project that automatically generates university course timetables using a **Mixed Integer Programming (MIP)** model. It reads course/instructor data from Excel, encodes hard and soft constraints into an optimization model, finds the best schedule with the [HiGHS](https://highs.dev/) solver (via scipy's `milp`), and exports the result as formatted Excel and PDF files.

It can be used either as a browser-based web app or as a native desktop app (via pywebview).

## Features

- **MIP-based solving** — hourly slot-based course assignment model solved with `scipy.optimize.milp` (HiGHS).
- **Hard constraints**: instructor conflicts, year/semester pool conflicts, no overlapping remedial courses, instructor availability windows and day-blocks, prerequisite course ordering, no course spanning 3 consecutive days, etc.
- **Soft constraints (weighted penalties)**: overlap between consecutive years' courses, late Monday/Friday slots, Friday prayer-time slots, back-to-back blocks for an instructor, capping how many days per week senior students are on campus, capping an instructor's days on campus, rewarding prerequisite courses scheduled at the same time.
- **Web UI** ([app.py](app.py), [templates/index.html](templates/index.html)) — adjust penalty weights with sliders, upload your own Excel file, watch live solver logs (Server-Sent Events), view the result as a table, download Excel/PDF.
- **Native desktop app** ([launcher.py](launcher.py)) — starts the Flask server in the background and opens a `pywebview` window; `run.command` for macOS, `run.bat` for Windows.
- **Grid search** ([grid_search.py](grid_search.py)) — runs a one-at-a-time sensitivity analysis on the penalty weights and produces a color-coded Excel comparison table plus a PDF of the resulting schedules.
- **Outputs**: a day × slot matrix for all courses, separate sheets per year and per instructor in the Excel output, an equivalent PDF report, and an annotated copy of the original input file with the solved slots filled in.

## Project Structure

```
.
├── app.py                  # Flask web server / API (solve, stream, result, download)
├── course_scheduler.py     # MIP model: data loading, constraints, solver, Excel/PDF output
├── grid_search.py          # Sensitivity analysis for penalty weights
├── launcher.py             # Native app launcher (Flask + pywebview)
├── templates/index.html    # Web UI (single page)
├── data/
│   ├── input/               # Course schedule Excel files to be solved
│   ├── output/               # Solver outputs (Excel, PDF)
│   └── reference/            # Reference/supporting documents
├── uploads/                  # Excel files uploaded via the web UI
├── requirements.txt         # Python dependencies
├── setup_mac.sh             # First-time setup script for macOS
├── run.command              # macOS double-click launcher
└── run.bat                  # Windows double-click launcher
```

## Setup

Python 3.12+ recommended.

```bash
pip install -r requirements.txt
```

> On macOS, the `pyobjc-*` packages are pulled in automatically for native window support. For a quick setup: `bash setup_mac.sh`

## Usage

### 1. Native desktop app (recommended)

```bash
python3 launcher.py
```

or double-click `run.command` on macOS (right-click → "Open" the first time) or `run.bat` on Windows.

### 2. Web UI

```bash
python app.py
```

The browser opens automatically at `http://127.0.0.1:5000`. From there:

1. Optionally upload your own `.xlsx` file (otherwise `data/input/Course_Schedule.xlsx` is used).
2. Adjust the penalty weights with the sliders and set the solver time limit.
3. Click **Solve** and watch the live logs.
4. View the result as a table and download it as Excel/PDF.

### 3. Solver from the command line

```bash
python course_scheduler.py
```

Reads `data/input/Course_Schedule.xlsx` and writes `Course_Schedule_Solved.xlsx`, `..._annotated.xlsx`, and `Schedule_Matrix.pdf` into `data/output/`.

### 4. Grid search (weight sensitivity analysis)

```bash
python grid_search.py
```

Produces `data/output/grid_search_results.xlsx` and `grid_search_schedules.pdf`.

## Input Excel Format

The input file (e.g. `data/input/Course_Schedule.xlsx`) must contain at least two sheets, **`Courses`** and **`Instructors`**. Columns are read **by position**, not by header text — keep the column order exactly as below; don't insert, remove, or reorder columns.

### `Courses` sheet

| # | Column | Meaning | Format / valid values |
|---|---|---|---|
| 1 | Course | Course code (unique per row/section) | e.g. `IE202`, `MATH201.01` |
| 2 | Instructor | Instructor code — must match a row in `Instructors` | e.g. `TEA` |
| 3 | Year | Class/semester level | `1`-`4` = undergrad year, `5` = graduate; any other value is ignored by year-based rules |
| 4 | Type | Course type | present in the template but **not read** by the current solver — value has no effect |
| 5 | IsRemedial | Whether this is a remedial/makeup course | `1` / `0` (or blank = `0`) |
| 6–10 | Lecture1 … Lecture5 | Duration, in hourly slots, of each session/package of the course | integer ≥ 1; the list stops at the first blank or `0`, so a course with 2 sessions has `Lecture1`, `Lecture2` filled and `Lecture3..5` left blank |
| 11–15 | Lecture1 … Lecture5 *(duplicate header, 2nd occurrence)* | Pre-assigned slot for the matching session in columns 6–10, if it must be fixed in advance | slot code such as `F5`, `Th3`, `T6` — or blank/`NA` to let the solver choose freely |
| 16 | Description | Free-text note | optional, not used by the solver |

Notes:
- A course can have **1 to 5 packages** (independent weekly session blocks — e.g. a 3-hour lecture plus a 1-hour recitation as two separate packages). Packages are read left to right and the scan stops at the first empty/zero duration, so never leave a gap (a filled duration after a blank one is ignored).
- Slot codes (used for pre-assigned sessions, and below for instructor unavailability) are a day letter immediately followed by the slot number: `M`, `T`, `W`, `Th`, `F` + `1`–`10`, e.g. `Th3` = Thursday, slot 3.
- Any columns beyond column 16, or extra scratch sheets, are ignored by the loader.
- If a course participates in a prerequisite relationship you want enforced/rewarded, its code must also be added to `PREREQ_PAIRS` in [course_scheduler.py](course_scheduler.py) — the Excel sheet itself has no prerequisite column.

### `Instructors` sheet

| Column | Meaning | Format |
|---|---|---|
| Instructor | Instructor code, referenced from the `Courses.Instructor` column | short code, e.g. `TEA` |
| ES | Earliest slot (1–10) this instructor can be scheduled | integer; any value `> 1` marks them a "late starter" and they're never scheduled in slot 1 on any day |
| LF | Latest slot (1–10) this instructor can be scheduled | integer |
| UnavailableTimes | Day/slot ranges this instructor is blocked | comma-separated `Day:slot` or `Day:lo-hi` entries, e.g. `T:2-4,M:1` (blank = always available within ES–LF) |
| FullName | Full name, used as the sheet/page title in the output | free text; falls back to the instructor code if blank |

Only instructor codes listed in `SCHEDULED_INSTRUCTORS` in [course_scheduler.py](course_scheduler.py) get their own schedule sheet/page in the Excel and PDF outputs — add new codes there if a particular instructor should get a dedicated page.

### General rules

- The week is fixed at 5 days (`M, T, W, Th, F`) and 10 slots per day (`Slot 1`–`Slot 10`); the model itself assumes this shape, so it can't be changed from the Excel file alone.
- Every `Instructor` value in `Courses` should have a matching row in `Instructors`; otherwise that instructor's availability/day-limit constraints are simply skipped for those courses.

## Dependencies

`flask`, `werkzeug`, `pandas`, `numpy`, `scipy` (HiGHS MILP solver), `openpyxl`, `reportlab`, `pywebview` (+ `pyobjc-*` on macOS). See [requirements.txt](requirements.txt) for the full list.
