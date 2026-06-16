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

The input file must contain two sheets:

- **Courses** — course code, instructor, year/semester, whether it's a remedial course, package (session) durations, pre-assigned slot codes (`pre1..pre5`), prerequisite info, etc.
- **Instructors** — instructor code, earliest (`es`) / latest (`lf`) slot they can start, unavailable day/slot ranges (e.g. `T:2-4,M:1`), full name.

There are 10 time slots per day (`Slot 1`–`Slot 10`), and days are coded as M/T/W/Th/F (e.g. `Th3` = Thursday, slot 3).

## Dependencies

`flask`, `werkzeug`, `pandas`, `numpy`, `scipy` (HiGHS MILP solver), `openpyxl`, `reportlab`, `pywebview` (+ `pyobjc-*` on macOS). See [requirements.txt](requirements.txt) for the full list.
