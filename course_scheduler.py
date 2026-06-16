from __future__ import annotations

import sys
import math
import time
from pathlib import Path

import numpy as np
import pandas as pd
from scipy.optimize import milp, LinearConstraint, Bounds
from scipy.sparse import lil_matrix, csr_matrix

_SCRIPT_DIR  = Path(__file__).resolve().parent
_DATA_DIR    = _SCRIPT_DIR / "data"
INPUT_PATH   = _DATA_DIR / "input"  / "Course_Schedule.xlsx"
_OUT_DIR     = _DATA_DIR / "output"
_OUT_DIR.mkdir(parents=True, exist_ok=True)
OUT_EXCEL    = _OUT_DIR / "Course_Schedule_Solved.xlsx"
OUT_PDF      = _OUT_DIR / "Schedule_Matrix.pdf"
BIG_M        = 50

DAYS        = ["M", "T", "W", "Th", "F"]
NUM_DAYS    = 5
NUM_SLOTS   = 10

W1_CONSEC_OVERLAP   =  4
W2_MON_LATE         =  3
W3_FRI_LATE         =  3
W4_PRAYER           =  4
W5_BACK2BACK        =  2
W6_SENIOR_DAY       =  2
W7_INSTR_DAY        =  1
W8_PREREQ_OVERLAP   = -4  # negative = reward

PREREQ_PAIRS = [
    # MATH201 → IE courses (her iki section numarasını da kapsıyor)
    ("MATH201.01", "IE202"),
    ("MATH201.01", "IE310"),
    ("MATH201.01", "IE312"),
    ("MATH201.04", "IE202"),
    ("MATH201.04", "IE310"),
    ("MATH201.04", "IE312"),
    # IE course prereq zincirleri
    ("IE202",      "IE310"),
    ("IE202",      "IE312"),
    ("IE310",      "IE312"),
    ("IE255",      "IE306"),
    ("IE255",      "IE312"),
    ("IE255",      "IE423"),
]

DAY_CODE_TO_IDX = {"M": 0, "T": 1, "W": 2, "Th": 3, "F": 4}

# Only these instructors get individual schedule pages in Excel/PDF output
SCHEDULED_INSTRUCTORS = {
    # Fall 26
    "AK", "ARK", "ATÜ", "EK", "GY", "IO",
    "MA", "ME", "MGB", "OGE", "RG", "TB", "TEA", "ÜB",
    # Eski dönem (geriye dönük uyumluluk)
    "HY", "KA", "WH", "ZCT",
}


def _parse_unavail(s) -> set[tuple[int, int]]:
    """Parse 'T:2-4,M:1' → {(day_idx, slot), ...}  — used for instructor day-blocks."""
    result: set[tuple[int, int]] = set()
    if not s or str(s).strip().lower() in ("nan", ""):
        return result
    for token in str(s).split(","):
        token = token.strip()
        if ":" not in token:
            continue
        day_str, slots_str = token.split(":", 1)
        day_str = day_str.strip()
        # longest match first so "Th" beats "T"
        day_idx = next(
            (di for dc, di in sorted(DAY_CODE_TO_IDX.items(), key=lambda x: -len(x[0]))
             if day_str == dc),
            None,
        )
        if day_idx is None:
            continue
        slots_str = slots_str.strip()
        if "-" in slots_str:
            lo, hi = slots_str.split("-", 1)
            for sl in range(int(lo.strip()), int(hi.strip()) + 1):
                result.add((day_idx, sl))
        else:
            result.add((day_idx, int(slots_str)))
    return result


def parse_slot_code(code: str) -> tuple[int, int] | None:
    if not isinstance(code, str):
        return None
    code = code.strip()
    if code.upper() in ("NA", "NAN", ""):
        return None
    for day_str, didx in sorted(DAY_CODE_TO_IDX.items(), key=lambda x: -len(x[0])):
        if code.startswith(day_str):
            slot_str = code[len(day_str):]
            if slot_str.isdigit():
                return didx, int(slot_str)
    return None

def load_data(path: Path) -> dict:
    xl = pd.ExcelFile(path)

    # Courses sheet 
    raw = pd.read_excel(xl, sheet_name="Courses")
    raw.columns = list(raw.columns)
    col_map = {
        raw.columns[0]:  "course",
        raw.columns[1]:  "instructor",
        raw.columns[2]:  "year",
        raw.columns[4]:  "is_remedial",
        raw.columns[5]:  "pkg1",
        raw.columns[6]:  "pkg2",
        raw.columns[7]:  "pkg3",
        raw.columns[8]:  "pkg4",
        raw.columns[9]:  "pkg5",
        raw.columns[10]: "pre1",
        raw.columns[11]: "pre2",
        raw.columns[12]: "pre3",
        raw.columns[13]: "pre4",
        raw.columns[14]: "pre5",
        raw.columns[15]: "description",
    }
    raw = raw.rename(columns=col_map)
    courses_df = raw[raw["course"].notna()].copy().reset_index(drop=True)

    courses: list[dict] = []
    for _, row in courses_df.iterrows():
        pkgs: list[int] = []
        pre_slots: list[tuple[int, int] | None] = []

        for i in range(1, 6):
            pv = row.get(f"pkg{i}", None)
            if pd.isna(pv) or pv == 0:
                break
            pkgs.append(int(pv))
            pre_code = row.get(f"pre{i}", None)
            pre_slots.append(parse_slot_code(pre_code) if isinstance(pre_code, str) else None)

        year = int(row["year"]) if pd.notna(row["year"]) else 0
        is_remedial = bool(row["is_remedial"]) if pd.notna(row["is_remedial"]) else False
        is_grad = (year == 5)
        slot_ub = 8

        sem_class: int | None = int(year) if year in (1, 2, 3, 4, 5) else None

        instr = str(row["instructor"]).strip() if pd.notna(row["instructor"]) else "UNKNOWN"

        courses.append({
            "id":           str(row["course"]).strip(),
            "instructor":   instr,
            "year":         year,
            "is_remedial":  is_remedial,
            "packages":     pkgs,
            "pre_slots":    pre_slots,
            "slot_ub":      slot_ub,
            "is_grad":      is_grad,
            "sem_class":    sem_class,
        })

    # Instructors sheet 
    inst_df = pd.read_excel(xl, sheet_name="Instructors")
    instructors: dict[str, dict] = {}
    for _, row in inst_df.iterrows():
        code = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else None
        if not code or code == "nan":
            continue
        es = int(row.iloc[1]) if pd.notna(row.iloc[1]) else 1
        lf = int(row.iloc[2]) if pd.notna(row.iloc[2]) else 10
        unavail_raw = row.iloc[3] if len(row) > 3 else None
        instructors[code] = {
            "code":   code,
            "es":     es,
            "lf":     lf,
            "unavail": _parse_unavail(unavail_raw),
            "name":   str(row.iloc[4]) if len(row) > 4 and pd.notna(row.iloc[4]) else code,
        }

    late_instructors = {k for k, v in instructors.items() if v["es"] > 1}

    return {
        "courses":          courses,
        "instructors":      instructors,
        "late_instructors": late_instructors,
    }

class VarIndex:

    def __init__(self):
        self._map:    dict[tuple, int] = {}
        self._types:  list[str]        = []
        self._n: int = 0

    def add(self, key: tuple, vtype: str = "B") -> int:
        if key in self._map:
            return self._map[key]
        idx = self._n
        self._map[key] = idx
        self._types.append(vtype)
        self._n += 1
        return idx

    def get(self, key: tuple) -> int:
        return self._map[key]

    def __contains__(self, key: tuple) -> bool:
        return key in self._map

    @property
    def n(self) -> int:
        return self._n

    def integrality_array(self) -> np.ndarray:
        return np.array([0 if t == "C" else 1 for t in self._types], dtype=int)


class CourseSchedulingMIP:

    def __init__(self, data: dict):
        self.data        = data
        self.courses     = data["courses"]
        self.instructors = data["instructors"]
        self.late_instr  = data["late_instructors"]

        self.vi  = VarIndex()
        self.rows: list[dict] = []

        self._declare_variables()

    # Variable declaration

    def _declare_variables(self):
        vi = self.vi

        for c in self.courses:
            j = c["id"]
            for p, L in enumerate(c["packages"]):
                for i in range(NUM_DAYS):
                    for y in range(1, NUM_SLOTS + 1):
                        vi.add(("Z", j, p, i, y), "B")

        for c in self.courses:
            j = c["id"]
            for i in range(NUM_DAYS):
                for y in range(1, NUM_SLOTS + 1):
                    vi.add(("X", j, i, y), "B")

        for c in range(1, 4):
            for i in range(NUM_DAYS):
                for y in range(1, NUM_SLOTS + 1):
                    vi.add(("OC", c, i, y), "C")

        for k in self.instructors:
            for i in range(NUM_DAYS):
                vi.add(("W", k, i), "B")

        for i in range(NUM_DAYS):
            vi.add(("V", i), "B")

        for k in self.instructors:
            vi.add(("OverDay", k), "C")

        vi.add(("P4",), "C")

        for k in self.instructors:
            for i in range(NUM_DAYS):
                for y in range(1, NUM_SLOTS):
                    vi.add(("B", k, i, y), "C")

        vi.add(("Pmon",),    "C")
        vi.add(("Pfri",),    "C")
        vi.add(("Pprayer",), "C")

        for (j1, j2) in PREREQ_PAIRS:
            for i in range(NUM_DAYS):
                for y in range(1, NUM_SLOTS + 1):
                    vi.add(("O", j1, j2, i, y), "B")

        print(f"  Variables declared: {vi.n}")

    # Constraint helpers 

    def _add_row(self, coeffs: dict[int, float], lb: float, ub: float):
        self.rows.append({"coeffs": coeffs, "lb": lb, "ub": ub})

    def _eq(self, coeffs: dict[int, float], rhs: float):
        self._add_row(coeffs, rhs, rhs)

    def _leq(self, coeffs: dict[int, float], rhs: float):
        self._add_row(coeffs, -np.inf, rhs)

    def _geq(self, coeffs: dict[int, float], rhs: float):
        self._add_row(coeffs, rhs, np.inf)

    # Hard Constraints 

    def _c1_linkage(self):
        vi = self.vi
        for c in self.courses:
            j = c["id"]
            for i in range(NUM_DAYS):
                for y in range(1, NUM_SLOTS + 1):
                    coeffs: dict[int, float] = {vi.get(("X", j, i, y)): 1.0}
                    for p, L in enumerate(c["packages"]):
                        for t in range(L):
                            yt = y - t
                            if 1 <= yt <= NUM_SLOTS:
                                zk = vi.get(("Z", j, p, i, yt))
                                coeffs[zk] = coeffs.get(zk, 0.0) - 1.0
                    self._eq(coeffs, 0.0)

    def _c2_all_packages_scheduled(self):
        vi = self.vi
        for c in self.courses:
            j = c["id"]
            for p in range(len(c["packages"])):
                coeffs = {}
                for i in range(NUM_DAYS):
                    for y in range(1, NUM_SLOTS + 1):
                        coeffs[vi.get(("Z", j, p, i, y))] = 1.0
                self._eq(coeffs, 1.0)

    def _c3_no_overflow(self):
        vi = self.vi
        for c in self.courses:
            j = c["id"]
            for p, L in enumerate(c["packages"]):
                for i in range(NUM_DAYS):
                    for y in range(NUM_SLOTS - L + 2, NUM_SLOTS + 1):
                        self._leq({vi.get(("Z", j, p, i, y)): 1.0}, 0.0)

    def _c4_packages_different_days(self):
        vi = self.vi
        for c in self.courses:
            j = c["id"]
            for i in range(NUM_DAYS):
                coeffs = {}
                for p in range(len(c["packages"])):
                    for y in range(1, NUM_SLOTS + 1):
                        coeffs[vi.get(("Z", j, p, i, y))] = coeffs.get(
                            vi.get(("Z", j, p, i, y)), 0.0) + 1.0
                self._leq(coeffs, 1.0)

    def _c5_instructor_conflict(self):
        vi = self.vi
        instr_courses: dict[str, list[str]] = {}
        for c in self.courses:
            instr_courses.setdefault(c["instructor"], []).append(c["id"])

        for k, jlist in instr_courses.items():
            for i in range(NUM_DAYS):
                for y in range(1, NUM_SLOTS + 1):
                    coeffs = {vi.get(("X", j, i, y)): 1.0 for j in jlist}
                    if coeffs:
                        self._leq(coeffs, 1.0)

    def _c6_semester_pool_conflict(self):
        vi = self.vi
        by_year: dict[int, list[str]] = {}
        for c in self.courses:
            if c["year"] in (1, 2, 3, 4, 5):
                by_year.setdefault(c["year"], []).append(c["id"])

        for year, jlist in by_year.items():
            for i in range(NUM_DAYS):
                for y in range(1, NUM_SLOTS + 1):
                    coeffs = {vi.get(("X", j, i, y)): 1.0 for j in jlist}
                    if len(coeffs) > 1:
                        self._leq(coeffs, 1.0)

    def _c7_remedial_no_conflict(self):
        vi = self.vi
        rem_courses = [c["id"] for c in self.courses if c["is_remedial"]]
        for i in range(NUM_DAYS):
            for y in range(1, NUM_SLOTS + 1):
                coeffs = {vi.get(("X", j, i, y)): 1.0 for j in rem_courses}
                if len(coeffs) > 1:
                    self._leq(coeffs, 1.0)

    def _c8_morning_restriction(self):
        vi = self.vi
        for c in self.courses:
            if c["instructor"] in self.late_instr:
                for i in range(NUM_DAYS):
                    self._leq({vi.get(("X", c["id"], i, 1)): 1.0}, 0.0)

    def _c9_instructor_availability(self):
        vi = self.vi
        for c in self.courses:
            k = c["instructor"]
            if k not in self.instructors:
                continue
            es      = self.instructors[k]["es"]
            lf      = self.instructors[k]["lf"]
            unavail = self.instructors[k].get("unavail", set())
            for i in range(NUM_DAYS):
                for y in range(1, NUM_SLOTS + 1):
                    if y < es or y > lf or (i, y) in unavail:
                        self._leq({vi.get(("X", c["id"], i, y)): 1.0}, 0.0)

    def _c10_ug_slot_limit(self):
        vi = self.vi
        for c in self.courses:
            ub = c["slot_ub"]
            for p, L in enumerate(c["packages"]):
                for i in range(NUM_DAYS):
                    for y in range(ub - L + 2, NUM_SLOTS + 1):
                        self._leq({vi.get(("Z", c["id"], p, i, y)): 1.0}, 0.0)

    def _c11_preassigned_slots(self):
        vi = self.vi
        for c in self.courses:
            j = c["id"]
            for p, pre in enumerate(c["pre_slots"]):
                if pre is None:
                    continue
                day_idx, slot_1b = pre
                for i in range(NUM_DAYS):
                    for y in range(1, NUM_SLOTS + 1):
                        if (i, y) != (day_idx, slot_1b):
                            self._leq({vi.get(("Z", j, p, i, y)): 1.0}, 0.0)

    def _c12_no_three_consecutive_days(self):
        vi = self.vi
        for c in self.courses:
            j = c["id"]
            for (d0, d1, d2) in [(0, 1, 2), (1, 2, 3), (2, 3, 4)]:
                coeffs: dict[int, float] = {}
                for p in range(len(c["packages"])):
                    for d in (d0, d1, d2):
                        for y in range(1, 9):
                            idx = vi.get(("Z", j, p, d, y))
                            coeffs[idx] = coeffs.get(idx, 0.0) + 1.0
                self._leq(coeffs, 2.0)

    # Soft Constraints

    def _sc1_consecutive_year_overlap(self):
        vi = self.vi

        by_year: dict[int, list[str]] = {}
        for c in self.courses:
            if c["year"] in (1, 2, 3, 4):
                by_year.setdefault(c["year"], []).append(c["id"])

        for c in range(1, 4):
            s_c  = by_year.get(c, [])
            s_c1 = by_year.get(c + 1, [])

            for i in range(NUM_DAYS):
                for y in range(1, NUM_SLOTS + 1):
                    coeffs: dict[int, float] = {}
                    for j in s_c:
                        idx = vi.get(("X", j, i, y))
                        coeffs[idx] = coeffs.get(idx, 0.0) + 1.0
                    for j in s_c1:
                        idx = vi.get(("X", j, i, y))
                        coeffs[idx] = coeffs.get(idx, 0.0) + 1.0
                    coeffs[vi.get(("OC", c, i, y))] = -1.0
                    self._leq(coeffs, 1.0)

    def _sc2_instructor_day_limit(self):
        vi = self.vi
        instr_courses: dict[str, list[str]] = {}
        for c in self.courses:
            instr_courses.setdefault(c["instructor"], []).append(c["id"])

        for k, jlist in instr_courses.items():
            if k not in self.instructors:
                continue
            for i in range(NUM_DAYS):
                coeffs: dict[int, float] = {}
                for j in jlist:
                    for y in range(1, NUM_SLOTS + 1):
                        idx = vi.get(("X", j, i, y))
                        coeffs[idx] = coeffs.get(idx, 0.0) + 1.0
                coeffs[vi.get(("W", k, i))] = -BIG_M
                self._leq(coeffs, 0.0)

            coeffs2 = {vi.get(("W", k, i)): 1.0 for i in range(NUM_DAYS)}
            coeffs2[vi.get(("OverDay", k))] = -1.0
            self._leq(coeffs2, 3.0)

    def _sc3_senior_day_limit(self):
        vi = self.vi
        s4_courses = [c["id"] for c in self.courses if c["year"] == 4]
        if not s4_courses:
            return

        for i in range(NUM_DAYS):
            coeffs: dict[int, float] = {}
            for j in s4_courses:
                for y in range(1, NUM_SLOTS + 1):
                    idx = vi.get(("X", j, i, y))
                    coeffs[idx] = coeffs.get(idx, 0.0) + 1.0
            coeffs[vi.get(("V", i))] = -BIG_M
            self._leq(coeffs, 0.0)

        coeffs2 = {vi.get(("V", i)): 1.0 for i in range(NUM_DAYS)}
        coeffs2[vi.get(("P4",))] = -1.0
        self._leq(coeffs2, 3.0)

    def _sc4_undesirable_slots(self):
        vi = self.vi
        MON, FRI = 0, 4
        late_slots   = [7, 8]
        prayer_slots = [5, 6]

        coeffs_mon: dict[int, float] = {}
        for c in self.courses:
            for y in late_slots:
                idx = vi.get(("X", c["id"], MON, y))
                coeffs_mon[idx] = coeffs_mon.get(idx, 0.0) + 1.0
        coeffs_mon[vi.get(("Pmon",))] = -1.0
        self._eq(coeffs_mon, 0.0)

        coeffs_fri: dict[int, float] = {}
        for c in self.courses:
            for y in late_slots:
                idx = vi.get(("X", c["id"], FRI, y))
                coeffs_fri[idx] = coeffs_fri.get(idx, 0.0) + 1.0
        coeffs_fri[vi.get(("Pfri",))] = -1.0
        self._eq(coeffs_fri, 0.0)

        coeffs_pr: dict[int, float] = {}
        for c in self.courses:
            for y in prayer_slots:
                idx = vi.get(("X", c["id"], FRI, y))
                coeffs_pr[idx] = coeffs_pr.get(idx, 0.0) + 1.0
        coeffs_pr[vi.get(("Pprayer",))] = -1.0
        self._eq(coeffs_pr, 0.0)

    def _sc5_back_to_back(self):
        vi = self.vi
        instr_courses: dict[str, list] = {}
        for c in self.courses:
            instr_courses.setdefault(c["instructor"], []).append(c)

        for k, clist in instr_courses.items():
            if k not in self.instructors:
                continue
            for i in range(NUM_DAYS):
                for y in range(1, NUM_SLOTS):
                    coeffs: dict[int, float] = {}
                    for c in clist:
                        j = c["id"]
                        for p, L in enumerate(c["packages"]):
                            start = y - L + 1
                            if 1 <= start <= NUM_SLOTS:
                                idx = vi.get(("Z", j, p, i, start))
                                coeffs[idx] = coeffs.get(idx, 0.0) + 1.0
                    for c in clist:
                        j = c["id"]
                        for p in range(len(c["packages"])):
                            idx = vi.get(("Z", j, p, i, y + 1))
                            coeffs[idx] = coeffs.get(idx, 0.0) + 1.0

                    coeffs[vi.get(("B", k, i, y))] = -1.0
                    self._leq(coeffs, 1.0)

    def _sc6_prereq_overlap(self):
        vi = self.vi
        course_ids = {c["id"] for c in self.courses}
        for (j1, j2) in PREREQ_PAIRS:
            if j1 not in course_ids or j2 not in course_ids:
                continue
            for i in range(NUM_DAYS):
                for y in range(1, NUM_SLOTS + 1):
                    oid = vi.get(("O", j1, j2, i, y))
                    self._leq({oid: 1.0, vi.get(("X", j1, i, y)): -1.0}, 0.0)
                    self._leq({oid: 1.0, vi.get(("X", j2, i, y)): -1.0}, 0.0)

    # Build full model

    def build(self):
        print("  Building constraints...")
        t0 = time.time()
        self._c1_linkage()
        print(f"    HC-1 linkage:              {len(self.rows):6d} rows so far")
        self._c2_all_packages_scheduled()
        print(f"    HC-2 all pkgs scheduled:   {len(self.rows):6d} rows so far")
        self._c3_no_overflow()
        print(f"    HC-3 no overflow:          {len(self.rows):6d} rows so far")
        self._c4_packages_different_days()
        print(f"    HC-4 diff days:            {len(self.rows):6d} rows so far")
        self._c5_instructor_conflict()
        print(f"    HC-5 instructor conflict:  {len(self.rows):6d} rows so far")
        self._c6_semester_pool_conflict()
        print(f"    HC-6 semester conflict:    {len(self.rows):6d} rows so far")
        self._c7_remedial_no_conflict()
        print(f"    HC-7 remedial conflict:    {len(self.rows):6d} rows so far")
        self._c8_morning_restriction()
        print(f"    HC-8 morning restriction:  {len(self.rows):6d} rows so far")
        self._c9_instructor_availability()
        print(f"    HC-9 availability:         {len(self.rows):6d} rows so far")
        self._c10_ug_slot_limit()
        print(f"    HC-10 UG slot limit:       {len(self.rows):6d} rows so far")
        self._c11_preassigned_slots()
        print(f"    HC-11 pre-assigned slots:  {len(self.rows):6d} rows so far")
        self._c12_no_three_consecutive_days()
        print(f"    HC-12 no 3 consec days:    {len(self.rows):6d} rows so far")
        self._sc1_consecutive_year_overlap()
        print(f"    SC-1 consec year overlap:  {len(self.rows):6d} rows so far")
        self._sc2_instructor_day_limit()
        print(f"    SC-2 instructor day limit: {len(self.rows):6d} rows so far")
        self._sc3_senior_day_limit()
        print(f"    SC-3 senior day limit:     {len(self.rows):6d} rows so far")
        self._sc4_undesirable_slots()
        print(f"    SC-4 undesirable slots:    {len(self.rows):6d} rows so far")
        self._sc5_back_to_back()
        print(f"    SC-5 back-to-back:         {len(self.rows):6d} rows so far")
        self._sc6_prereq_overlap()
        print(f"    SC-6 prereq overlap:       {len(self.rows):6d} rows so far")
        print(f"  Constraints built in {time.time()-t0:.1f}s")

    def _build_sparse_matrix(self):
        n_rows = len(self.rows)
        n_vars = self.vi.n
        A = lil_matrix((n_rows, n_vars), dtype=np.float64)
        lb = np.empty(n_rows, dtype=np.float64)
        ub = np.empty(n_rows, dtype=np.float64)

        for r, row in enumerate(self.rows):
            for col, val in row["coeffs"].items():
                A[r, col] = val
            lb[r] = row["lb"]
            ub[r] = row["ub"]

        return csr_matrix(A), lb, ub

    def _build_objective(self) -> np.ndarray:
        c = np.zeros(self.vi.n, dtype=np.float64)
        vi = self.vi

        for c_pair in range(1, 4):
            for i in range(NUM_DAYS):
                for y in range(1, NUM_SLOTS + 1):
                    c[vi.get(("OC", c_pair, i, y))] += W1_CONSEC_OVERLAP

        c[vi.get(("Pmon",))]    += W2_MON_LATE
        c[vi.get(("Pfri",))]    += W3_FRI_LATE
        c[vi.get(("Pprayer",))] += W4_PRAYER

        for k in self.instructors:
            for i in range(NUM_DAYS):
                for y in range(1, NUM_SLOTS):
                    c[vi.get(("B", k, i, y))] += W5_BACK2BACK

        c[vi.get(("P4",))] += W6_SENIOR_DAY

        for k in self.instructors:
            c[vi.get(("OverDay", k))] += W7_INSTR_DAY

        course_ids = {cr["id"] for cr in self.courses}
        for (j1, j2) in PREREQ_PAIRS:
            if j1 not in course_ids or j2 not in course_ids:
                continue
            for i in range(NUM_DAYS):
                for y in range(1, NUM_SLOTS + 1):
                    c[vi.get(("O", j1, j2, i, y))] += W8_PREREQ_OVERLAP

        return c

    def solve(self, time_limit: int = 300) -> dict | None:
        print("\n  Assembling sparse matrix...")
        t0 = time.time()
        A, lb_c, ub_c = self._build_sparse_matrix()
        print(f"  Matrix shape: {A.shape}  ({A.nnz} nonzeros)  [{time.time()-t0:.1f}s]")

        obj   = self._build_objective()
        integ = self.vi.integrality_array()

        var_lb = np.zeros(self.vi.n, dtype=np.float64)
        var_ub = np.ones(self.vi.n, dtype=np.float64)
        for idx, t in enumerate(self.vi._types):
            if t == "C":
                var_ub[idx] = np.inf

        bounds   = Bounds(lb=var_lb, ub=var_ub)
        constr   = LinearConstraint(A, lb=lb_c, ub=ub_c)

        options = {
            "disp":         True,
            "time_limit":   time_limit,
            "mip_rel_gap":  0.02,
            "mip_abs_gap":  0.5,
        }

        print(f"\n  Calling HiGHS solver (time limit {time_limit}s)...")
        result = milp(
            c=obj,
            constraints=constr,
            integrality=integ,
            bounds=bounds,
            options=options,
        )

        print(f"\n  Solver status: {result.status} – {result.message}")
        if result.x is None:
            return None

        return {
            "x":       result.x,
            "obj":     result.fun,
            "status":  result.status,
            "message": result.message,
        }

    def extract_schedule(self, x: np.ndarray) -> list[dict]:
        vi     = self.vi
        sched  = []
        EPS    = 0.5

        for c in self.courses:
            j = c["id"]
            for p, L in enumerate(c["packages"]):
                for i in range(NUM_DAYS):
                    for y in range(1, NUM_SLOTS + 1):
                        key = ("Z", j, p, i, y)
                        if key in vi and x[vi.get(key)] > EPS:
                            sched.append({
                                "course":     j,
                                "instructor": c["instructor"],
                                "year":       c["year"],
                                "package":    p + 1,
                                "day":        DAYS[i],
                                "day_idx":    i,
                                "start_slot": y,
                                "end_slot":   y + L - 1,
                                "duration":   L,
                            })
        return sorted(sched, key=lambda r: (r["day_idx"], r["start_slot"], r["course"]))


def build_matrix(schedule: list[dict], filter_fn=None) -> pd.DataFrame:
    mat = pd.DataFrame(
        "",
        index=DAYS,
        columns=[f"Slot {y}" for y in range(1, NUM_SLOTS + 1)],
    )
    for entry in schedule:
        if filter_fn and not filter_fn(entry):
            continue
        day = entry["day"]
        for y in range(entry["start_slot"], entry["end_slot"] + 1):
            col = f"Slot {y}"
            cell = mat.at[day, col]
            tag  = entry["course"]
            mat.at[day, col] = tag if not cell else f"{cell}\n{tag}"
    return mat

def write_excel_output(
    schedule:    list[dict],
    courses:     list[dict],
    input_path:  Path,
    out_path:    Path,
    instructors: dict = None,
):
    from openpyxl import load_workbook, Workbook
    from openpyxl.styles import (
        PatternFill, Font, Alignment, Border, Side, numbers
    )
    from openpyxl.utils import get_column_letter

    # 1. Annotated input copy
    wb_in = load_workbook(input_path)
    ws    = wb_in["Courses"]

    slot_map: dict[str, list] = {}
    for e in schedule:
        slot_map.setdefault(e["course"], []).append(
            (e["package"] - 1, e["day"], e["start_slot"])
        )
    for v in slot_map.values():
        v.sort()

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        cid_cell = row[0]
        if not cid_cell.value:
            continue
        cid = str(cid_cell.value).strip()
        if cid not in slot_map:
            continue
        for pkg_idx, day, slot in slot_map[cid]:
            col_idx = 11 + pkg_idx
            if col_idx <= 15:
                row[col_idx - 1].value = f"{day}{slot}"

    wb_in.save(out_path.parent / (out_path.stem + "_annotated.xlsx"))

    # 2. Matrix workbook 
    wb = Workbook()

    HEADER_FILL  = PatternFill("solid", fgColor="1F4E79")
    HEADER_FONT  = Font(bold=True, color="FFFFFF", name="Arial", size=10)
    DAY_FILL     = PatternFill("solid", fgColor="2E75B6")
    DAY_FONT     = Font(bold=True, color="FFFFFF", name="Arial", size=10)
    CELL_FONT    = Font(name="Arial", size=9)
    CENTER       = Alignment(horizontal="center", vertical="center", wrap_text=True)
    THIN         = Side(style="thin", color="AAAAAA")
    BORDER       = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

    YEAR_FILLS = {
        1: PatternFill("solid", fgColor="D9F0FF"),
        2: PatternFill("solid", fgColor="D9FFD9"),
        3: PatternFill("solid", fgColor="FFF5CC"),
        4: PatternFill("solid", fgColor="FFE0CC"),
        5: PatternFill("solid", fgColor="EDD9FF"),
    }

    course_year = {c["id"]: c["year"] for c in courses}

    def write_matrix_sheet(ws_out, title: str, filtered_schedule: list[dict]):
        ws_out.title = title[:31]
        ws_out.freeze_panes = "B2"
        ws_out["A1"] = "Day \\ Slot"
        ws_out["A1"].fill    = HEADER_FILL
        ws_out["A1"].font    = HEADER_FONT
        ws_out["A1"].alignment = CENTER
        for y in range(1, NUM_SLOTS + 1):
            time_str = f"{8+y}:00–{9+y}:00"
            cell = ws_out.cell(row=1, column=y + 1, value=f"Slot {y}\n{time_str}")
            cell.fill      = HEADER_FILL
            cell.font      = HEADER_FONT
            cell.alignment = CENTER
            ws_out.column_dimensions[get_column_letter(y + 1)].width = 15
        ws_out.column_dimensions["A"].width = 6
        ws_out.row_dimensions[1].height = 30

        mat = build_matrix(filtered_schedule)
        for r, day in enumerate(DAYS, start=2):
            dc = ws_out.cell(row=r, column=1, value=day)
            dc.fill      = DAY_FILL
            dc.font      = DAY_FONT
            dc.alignment = CENTER
            dc.border    = BORDER
            max_lines = max(
                (len(mat.at[day, f"Slot {y}"].split("\n"))
                 for y in range(1, NUM_SLOTS + 1)
                 if mat.at[day, f"Slot {y}"]),
                default=1
            )
            ws_out.row_dimensions[r].height = max(55, max_lines * 16)
            for y in range(1, NUM_SLOTS + 1):
                val  = mat.at[day, f"Slot {y}"]
                cell = ws_out.cell(row=r, column=y + 1, value=val)
                cell.font      = CELL_FONT
                cell.alignment = CENTER
                cell.border    = BORDER
                if val:
                    first = val.split("\n")[0]
                    yr    = course_year.get(first, 0)
                    if yr in YEAR_FILLS:
                        cell.fill = YEAR_FILLS[yr]

    ws_all = wb.active
    write_matrix_sheet(ws_all, "All Courses", schedule)

    groups = {
        "Year 1":  lambda e: course_year.get(e["course"], 0) == 1,
        "Year 2":  lambda e: course_year.get(e["course"], 0) == 2,
        "Year 3":  lambda e: course_year.get(e["course"], 0) == 3,
        "Year 4":  lambda e: course_year.get(e["course"], 0) == 4,
        "Grad":    lambda e: course_year.get(e["course"], 0) == 5,
    }
    for name, fn in groups.items():
        ws_g = wb.create_sheet(name)
        write_matrix_sheet(ws_g, name, [e for e in schedule if fn(e)])

    # Per-instructor sheets (only defined instructors)
    all_instructors = sorted(
        {e["instructor"] for e in schedule if e["instructor"] in SCHEDULED_INSTRUCTORS}
    )
    for instr in all_instructors:
        full_name = (instructors or {}).get(instr, {}).get("name", instr)
        sheet_title = full_name[:31]
        ws_i = wb.create_sheet(sheet_title)
        write_matrix_sheet(ws_i, full_name, [e for e in schedule if e["instructor"] == instr])

    ws_leg = wb.create_sheet("Legend")
    ws_leg["A1"] = "Colour Legend"
    ws_leg["A1"].font = Font(bold=True, size=12)
    legend_data = [
        (1, "Year 1", "D9F0FF"), (2, "Year 2", "D9FFD9"),
        (3, "Year 3", "FFF5CC"), (4, "Year 4", "FFE0CC"),
        (5, "Grad (Year 5)", "EDD9FF"),
    ]
    for r, (yr, lbl, hex_col) in enumerate(legend_data, start=3):
        ws_leg.cell(row=r, column=1, value=lbl).fill = PatternFill("solid", fgColor=hex_col)
        ws_leg.cell(row=r, column=1).font = Font(name="Arial", size=10)

    wb.save(out_path)
    print(f"  Excel output written: {out_path}")
    print(f"  Annotated input:     {out_path.parent / (out_path.stem + '_annotated.xlsx')}")

def write_pdf_output(
    schedule:    list[dict],
    courses:     list[dict],
    out_path:    Path,
    instructors: dict = None,
):
    from reportlab.lib.pagesizes import landscape, A4
    from reportlab.lib import colors
    from reportlab.lib.units import cm
    from reportlab.platypus import (
        SimpleDocTemplate, Table, TableStyle, Paragraph,
        Spacer, PageBreak,
    )
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    _FONT_PATHS = [
        "/Library/Fonts/Arial Unicode.ttf",
        "/Library/Fonts/Arial.ttf",
        "/System/Library/Fonts/Supplemental/Arial Unicode.ttf",
    ]
    _UNI_FONT = "Helvetica"
    _UNI_FONT_BOLD = "Helvetica-Bold"
    for _fp in _FONT_PATHS:
        if Path(_fp).exists():
            pdfmetrics.registerFont(TTFont("ArialUni", _fp))
            _UNI_FONT = "ArialUni"
            _UNI_FONT_BOLD = "ArialUni"
            break

    PAGE_W, PAGE_H = landscape(A4)
    doc = SimpleDocTemplate(
        str(out_path),
        pagesize=landscape(A4),
        leftMargin=1.5*cm, rightMargin=1.5*cm,
        topMargin=1.5*cm, bottomMargin=1.5*cm,
    )
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "Title2", parent=styles["Heading1"],
        fontSize=14, spaceAfter=6, textColor=colors.HexColor("#1F4E79"),
        fontName=_UNI_FONT_BOLD,
    )
    cell_style = ParagraphStyle(
        "Cell", parent=styles["Normal"],
        fontSize=7, leading=9, alignment=1,
        fontName=_UNI_FONT,
    )

    course_year = {c["id"]: c["year"] for c in courses}

    YEAR_COLORS = {
        1: colors.HexColor("#D9F0FF"),
        2: colors.HexColor("#D9FFD9"),
        3: colors.HexColor("#FFF5CC"),
        4: colors.HexColor("#FFE0CC"),
        5: colors.HexColor("#EDD9FF"),
    }
    HEADER_BG   = colors.HexColor("#1F4E79")
    DAY_BG      = colors.HexColor("#2E75B6")
    WHITE       = colors.white
    DARK        = colors.HexColor("#1F1F1F")

    def make_matrix_table(filtered_schedule: list[dict], show_year_colors: bool = True) -> Table:
        mat = build_matrix(filtered_schedule)
        time_labels = [f"Slot {y}\n{8+y}:00" for y in range(1, NUM_SLOTS + 1)]

        header = ["Day"] + time_labels
        data   = [header]
        for day in DAYS:
            row_data = [day]
            for y in range(1, NUM_SLOTS + 1):
                val = mat.at[day, f"Slot {y}"]
                row_data.append(Paragraph(val.replace("\n", "<br/>"), cell_style) if val else "")
            data.append(row_data)

        avail_w = PAGE_W - 3*cm
        day_col = 1.0*cm
        slot_w  = (avail_w - day_col) / NUM_SLOTS

        col_widths = [day_col] + [slot_w] * NUM_SLOTS
        LINE_H = 0.38*cm
        MIN_H  = 1.8*cm
        PAD    = 0.4*cm
        row_heights = [0.8*cm]
        for day in DAYS:
            max_lines = 1
            for y in range(1, NUM_SLOTS + 1):
                val = mat.at[day, f"Slot {y}"]
                if val:
                    n = len(val.split("\n"))
                    max_lines = max(max_lines, n)
            row_heights.append(max(MIN_H, max_lines * LINE_H + PAD))

        tbl = Table(data, colWidths=col_widths, rowHeights=row_heights)

        style_cmds = [
            ("BACKGROUND",  (0, 0), (-1, 0),   HEADER_BG),
            ("TEXTCOLOR",   (0, 0), (-1, 0),   WHITE),
            ("FONTNAME",    (0, 0), (-1, 0),   _UNI_FONT_BOLD),
            ("FONTSIZE",    (0, 0), (-1, 0),   7),
            ("BACKGROUND",  (0, 1), (0, -1),   DAY_BG),
            ("TEXTCOLOR",   (0, 1), (0, -1),   WHITE),
            ("FONTNAME",    (0, 1), (0, -1),   _UNI_FONT_BOLD),
            ("FONTSIZE",    (0, 1), (0, -1),   9),
            ("ALIGN",       (0, 0), (-1, -1),  "CENTER"),
            ("VALIGN",      (0, 0), (-1, -1),  "MIDDLE"),
            ("GRID",        (0, 0), (-1, -1),  0.4, colors.grey),
            ("FONTNAME",    (1, 1), (-1, -1),  _UNI_FONT),
            ("FONTSIZE",    (1, 1), (-1, -1),  7),
        ]

        if show_year_colors:
          for r_idx, day in enumerate(DAYS, start=1):
            for c_idx in range(1, NUM_SLOTS + 1):
                val = mat.at[day, f"Slot {c_idx}"]
                if val:
                    first = val.split("\n")[0]
                    yr    = course_year.get(first, 0)
                    if yr in YEAR_COLORS:
                        style_cmds.append(
                            ("BACKGROUND", (c_idx, r_idx), (c_idx, r_idx), YEAR_COLORS[yr])
                        )
                        style_cmds.append(
                            ("TEXTCOLOR", (c_idx, r_idx), (c_idx, r_idx), DARK)
                        )

        tbl.setStyle(TableStyle(style_cmds))
        return tbl

    story = []

    groups = [
        ("All Courses",  None),
        ("Year 1 Courses", lambda e: course_year.get(e["course"], 0) == 1),
        ("Year 2 Courses", lambda e: course_year.get(e["course"], 0) == 2),
        ("Year 3 Courses", lambda e: course_year.get(e["course"], 0) == 3),
        ("Year 4 Courses", lambda e: course_year.get(e["course"], 0) == 4),
        ("Graduate (Year 5) Courses", lambda e: course_year.get(e["course"], 0) == 5),
    ]

    for title, fn in groups:
        filtered = [e for e in schedule if fn is None or fn(e)]
        story.append(Paragraph(title, title_style))
        use_colors = (fn is not None)
        story.append(make_matrix_table(filtered, show_year_colors=use_colors))
        story.append(PageBreak())

    # Per-instructor pages (only defined instructors)
    all_instructors = sorted(
        {e["instructor"] for e in schedule if e["instructor"] in SCHEDULED_INSTRUCTORS}
    )
    for instr in all_instructors:
        full_name = (instructors or {}).get(instr, {}).get("name", instr)
        filtered = [e for e in schedule if e["instructor"] == instr]
        story.append(Paragraph(f"Instructor: {full_name}", title_style))
        story.append(make_matrix_table(filtered, show_year_colors=True))
        story.append(PageBreak())

    legend_rows = [["Year", "Colour"]]
    for yr, lbl, _ in [
        (1,"Year 1","D9F0FF"),(2,"Year 2","D9FFD9"),
        (3,"Year 3","FFF5CC"),(4,"Year 4","FFE0CC"),(5,"Graduate","EDD9FF")
    ]:
        legend_rows.append([lbl, ""])
    leg_tbl = Table(legend_rows, colWidths=[4*cm, 3*cm])
    leg_style = [
        ("BACKGROUND", (0,0), (-1,0), HEADER_BG),
        ("TEXTCOLOR",  (0,0), (-1,0), WHITE),
        ("FONTNAME",   (0,0), (-1,0), _UNI_FONT_BOLD),
        ("GRID",       (0,0), (-1,-1), 0.5, colors.grey),
    ]
    for r_idx, (_, lbl, hex_c) in enumerate([
        (1,"Year 1","D9F0FF"),(2,"Year 2","D9FFD9"),
        (3,"Year 3","FFF5CC"),(4,"Year 4","FFE0CC"),(5,"Graduate","EDD9FF")
    ], start=1):
        leg_style.append(("BACKGROUND", (1, r_idx), (1, r_idx),
                          colors.HexColor(f"#{hex_c}")))
    leg_tbl.setStyle(TableStyle(leg_style))
    story.append(Paragraph("Colour Legend", title_style))
    story.append(leg_tbl)

    doc.build(story)
    print(f"  PDF output written: {out_path}")

def main():
    print("=" * 70)
    print("  COURSE SCHEDULING — MIXED INTEGER PROGRAMMING SOLVER")
    print("=" * 70)

    # Load data 
    print("\n[1/4] Loading data...")
    data = load_data(INPUT_PATH)
    courses     = data["courses"]
    instructors = data["instructors"]
    print(f"  Courses loaded:     {len(courses)}")
    print(f"  Instructors loaded: {len(instructors)}")
    print(f"  Late starters:      {data['late_instructors']}")

    # Build model
    print("\n[2/4] Building MIP model...")
    model = CourseSchedulingMIP(data)
    model.build()
    print(f"  Total variables:   {model.vi.n}")
    print(f"  Total constraints: {len(model.rows)}")

    # Solve
    print("\n[3/4] Solving...")
    result = model.solve(time_limit=86400)

    if result is None or result["x"] is None:
        print("\n  ⚠  No feasible solution found. Check constraints and data.")
        sys.exit(1)

    print(f"\n  Objective value: {result['obj']:.4f}")
    schedule = model.extract_schedule(result["x"])
    print(f"  Scheduled entries: {len(schedule)}")

    if not schedule:
        print("  ⚠  Schedule is empty after extraction.")
        sys.exit(1)

    # Write outputs 
    print("\n[4/4] Writing outputs...")
    OUT_EXCEL.parent.mkdir(parents=True, exist_ok=True)

    write_excel_output(schedule, courses, INPUT_PATH, OUT_EXCEL, instructors)
    write_pdf_output(schedule, courses, OUT_PDF, instructors)

    # Print summary to console 
    print("\n" + "=" * 70)
    print("  SCHEDULE SUMMARY")
    print("=" * 70)
    print(f"{'Course':<15} {'Pkg':>3} {'Day':>3} {'Start':>5} {'End':>5}  {'Instructor'}")
    print("-" * 70)
    for e in schedule:
        print(f"{e['course']:<15} {e['package']:>3}   {e['day']:>2}  "
              f"slot {e['start_slot']:>2}–{e['end_slot']:>2}  {e['instructor']}")

    print("\n  Done. Outputs:")
    print(f"    {OUT_EXCEL}")
    print(f"    {OUT_EXCEL.parent / (OUT_EXCEL.stem + '_annotated.xlsx')}")
    print(f"    {OUT_PDF}")

    return schedule

if __name__ == "__main__":
    main()