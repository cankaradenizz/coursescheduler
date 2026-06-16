import sys, time, warnings
from pathlib import Path
from collections import defaultdict
import pandas as pd
warnings.filterwarnings('ignore')

sys.path.insert(0, str(Path(__file__).resolve().parent))
import course_scheduler as m

_SCRIPT_DIR = Path(__file__).resolve().parent
INPUT       = _SCRIPT_DIR / "data" / "input" / "Course_Schedule.xlsx"
_OUT_DIR    = _SCRIPT_DIR / "data" / "output"
_OUT_DIR.mkdir(parents=True, exist_ok=True)

BASELINE = {
    'W2_MON_LATE':   3,
    'W3_FRI_LATE':   3,
    'W4_PRAYER':     4,
    'W5_BACK2BACK':  2,
    'W6_SENIOR_DAY': 2,
    'W7_INSTR_DAY':  1,
}

SWEEP = {
    'W2_MON_LATE':   [1, 3, 6, 10],
    'W3_FRI_LATE':   [1, 3, 6, 10],
    'W4_PRAYER':     [1, 4, 8, 15],
    'W5_BACK2BACK':  [1, 2, 5, 10],
    'W6_SENIOR_DAY': [1, 2, 5, 10],
    'W7_INSTR_DAY':  [1, 3, 6, 10],
}

MIP_TIME_LIMIT = 60


def set_weights(w):
    m.W2_MON_LATE   = w['W2_MON_LATE']
    m.W3_FRI_LATE   = w['W3_FRI_LATE']
    m.W4_PRAYER     = w['W4_PRAYER']
    m.W5_BACK2BACK  = w['W5_BACK2BACK']
    m.W6_SENIOR_DAY = w['W6_SENIOR_DAY']
    m.W7_INSTR_DAY  = w['W7_INSTR_DAY']


def solve_and_eval(data, w):
    set_weights(w)
    model  = m.CourseSchedulingMIP(data)
    model.build()
    result = model.solve(time_limit=MIP_TIME_LIMIT)
    if result is None or result['x'] is None:
        return None

    schedule    = model.extract_schedule(result['x'])
    course_year = {c['id']: c['year'] for c in data['courses']}

    mon_late = fri_late = prayer = back2back = prereq_overlap = 0
    senior_days_set   = set()
    by_instr_day      = defaultdict(set)
    by_instr_day_slot = defaultdict(list)
    by_year_slot: dict = defaultdict(set)   # SC-1

    for e in schedule:
        di, s, end = e['day_idx'], e['start_slot'], e['end_slot']
        yr = course_year.get(e['course'], 0)
        for y in range(s, end + 1):
            if di == 0 and y in (7, 8): mon_late += 1
            if di == 4 and y in (7, 8): fri_late += 1
            if di == 4 and y in (5, 6): prayer   += 1
            if yr in (1, 2, 3, 4):
                by_year_slot[yr].add((di, y))
        if yr == 4:
            senior_days_set.add(di)
        by_instr_day[e['instructor']].add(di)
        by_instr_day_slot[(e['instructor'], di)].append((s, end))

    # SC-1: consecutive year overlap count
    consec_overlap = sum(
        len(by_year_slot[c] & by_year_slot[c + 1]) for c in range(1, 4)
    )

    senior_days = max(0, len(senior_days_set) - 3)
    instr_days  = sum(max(0, len(d) - 3) for d in by_instr_day.values())
    for slots in by_instr_day_slot.values():
        ss = sorted(slots)
        for i in range(len(ss) - 1):
            if ss[i][1] + 1 == ss[i + 1][0]:
                back2back += 1

    cids = {c['id'] for c in data['courses']}
    for (j1, j2) in m.PREREQ_PAIRS:
        if j1 not in cids or j2 not in cids:
            continue
        a1 = {(e['day_idx'], y) for e in schedule if e['course'] == j1
              for y in range(e['start_slot'], e['end_slot'] + 1)}
        a2 = {(e['day_idx'], y) for e in schedule if e['course'] == j2
              for y in range(e['start_slot'], e['end_slot'] + 1)}
        prereq_overlap += len(a1 & a2)

    stats = {
        'SC1_consec':   consec_overlap,
        'SC2_instr_days': instr_days,
        'SC3_sen_days': senior_days,
        'SC4_mon_late': mon_late,
        'SC4_fri_late': fri_late,
        'SC4_prayer':   prayer,
        'SC5_back2back': back2back,
        'SC6_prereq':   prereq_overlap,
    }
    return stats, schedule


def build_schedules_pdf(all_runs, courses, out_path):
    from reportlab.lib.pagesizes import landscape, A4
    from reportlab.lib import colors
    from reportlab.lib.units import cm
    from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle,
                                    Paragraph, PageBreak)
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle

    PAGE_W, _ = landscape(A4)
    doc = SimpleDocTemplate(
        str(out_path), pagesize=landscape(A4),
        leftMargin=1.5*cm, rightMargin=1.5*cm,
        topMargin=1.5*cm, bottomMargin=1.5*cm,
    )

    styles     = getSampleStyleSheet()
    title_sty  = ParagraphStyle("GS_T", parent=styles["Heading2"],
                                fontSize=10, textColor=colors.HexColor("#1F4E79"),
                                spaceAfter=2)
    metric_sty = ParagraphStyle("GS_M", parent=styles["Normal"],
                                fontSize=8, textColor=colors.HexColor("#555555"),
                                spaceAfter=4)
    cell_sty   = ParagraphStyle("GS_C", parent=styles["Normal"],
                                fontSize=7, leading=9, alignment=1)

    HEADER_BG = colors.HexColor("#1F4E79")
    DAY_BG    = colors.HexColor("#2E75B6")
    WHITE     = colors.white
    story     = []

    for run_no, (w, stats, schedule) in enumerate(all_runs, 1):
        w_str = "  ".join(f"{k}={v}" for k, v in w.items())
        m_str = (f"SC1:{stats['SC1_consec']}  SC2:{stats['SC2_instr_days']}  "
                 f"SC3:{stats['SC3_sen_days']}  "
                 f"SC4_Mon:{stats['SC4_mon_late']}  SC4_Fri:{stats['SC4_fri_late']}  "
                 f"SC4_Pr:{stats['SC4_prayer']}  SC5:{stats['SC5_back2back']}  "
                 f"SC6:{stats['SC6_prereq']}")
        story.append(Paragraph(f"Run #{run_no} | {w_str}", title_sty))
        story.append(Paragraph(m_str, metric_sty))

        mat = {(day, y): [] for day in m.DAYS for y in range(1, m.NUM_SLOTS + 1)}
        for e in schedule:
            for y in range(e['start_slot'], e['end_slot'] + 1):
                mat[(e['day'], y)].append(e['course'])

        NL = "\n"
        BR = "<br/>"
        time_labels = [f"Slot {y}{NL}{8+y}:00" for y in range(1, m.NUM_SLOTS + 1)]
        data_rows   = [["Day"] + time_labels]
        for day in m.DAYS:
            row = [day]
            for y in range(1, m.NUM_SLOTS + 1):
                val = NL.join(mat[(day, y)])
                row.append(Paragraph(val.replace(NL, BR), cell_sty) if val else "")
            data_rows.append(row)

        col_widths = [1.0*cm] + [(PAGE_W - 3*cm - 1.0*cm) / m.NUM_SLOTS] * m.NUM_SLOTS
        LINE_H, MIN_H, PAD = 0.38*cm, 1.8*cm, 0.4*cm
        row_heights = [0.7*cm]
        for day in m.DAYS:
            mx = max((len(mat[(day, y)]) for y in range(1, m.NUM_SLOTS+1) if mat[(day, y)]), default=1)
            row_heights.append(max(MIN_H, mx * LINE_H + PAD))

        tbl = Table(data_rows, colWidths=col_widths, rowHeights=row_heights)
        tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0),  HEADER_BG),
            ("TEXTCOLOR",  (0, 0), (-1, 0),  WHITE),
            ("FONTNAME",   (0, 0), (-1, 0),  "Helvetica-Bold"),
            ("FONTSIZE",   (0, 0), (-1, 0),  7),
            ("BACKGROUND", (0, 1), (0, -1),  DAY_BG),
            ("TEXTCOLOR",  (0, 1), (0, -1),  WHITE),
            ("FONTNAME",   (0, 1), (0, -1),  "Helvetica-Bold"),
            ("FONTSIZE",   (0, 1), (0, -1),  9),
            ("ALIGN",      (0, 0), (-1, -1), "CENTER"),
            ("VALIGN",     (0, 0), (-1, -1), "MIDDLE"),
            ("GRID",       (0, 0), (-1, -1), 0.4, colors.grey),
            ("FONTSIZE",   (1, 1), (-1, -1), 7),
        ]))
        story.append(tbl)
        story.append(PageBreak())

    doc.build(story)
    print(f"  Schedules PDF: {out_path}")


def format_excel(df, path):
    from openpyxl import load_workbook
    from openpyxl.styles import PatternFill, Font, Alignment
    from openpyxl.utils import get_column_letter
    from openpyxl.formatting.rule import ColorScaleRule

    df.to_excel(path, index=False)
    wb = load_workbook(path)
    ws = wb.active

    HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
    HEADER_FONT = Font(bold=True, color="FFFFFF", name="Arial", size=10)
    CELL_FONT   = Font(name="Arial", size=9)
    CENTER      = Alignment(horizontal="center", vertical="center")

    for cell in ws[1]:
        cell.fill = HEADER_FILL; cell.font = HEADER_FONT; cell.alignment = CENTER
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.font = CELL_FONT; cell.alignment = CENTER

    for col_idx, col in enumerate(ws.columns, 1):
        max_len = max(len(str(cell.value or '')) for cell in col)
        ws.column_dimensions[get_column_letter(col_idx)].width = max(12, max_len + 3)

    col_headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    n_rows      = ws.max_row

    from openpyxl.formatting.rule import CellIsRule
    GREEN = PatternFill("solid", fgColor="63BE7B")
    RED   = PatternFill("solid", fgColor="F8696B")

    # Lower = better for all SC except SC6 (higher = more rewarded overlaps)
    for metric in ['SC1_consec', 'SC2_instr_days', 'SC3_sen_days',
                   'SC4_mon_late', 'SC4_fri_late', 'SC4_prayer', 'SC5_back2back']:
        if metric in col_headers:
            cl = get_column_letter(col_headers.index(metric) + 1)
            cell_range = f"{cl}2:{cl}{n_rows}"
            ws.conditional_formatting.add(cell_range,
                CellIsRule(operator='equal', formula=['0'], fill=GREEN))
            ws.conditional_formatting.add(cell_range,
                CellIsRule(operator='greaterThan', formula=['0'], fill=RED))

    if 'SC6_prereq' in col_headers:
        cl = get_column_letter(col_headers.index('SC6_prereq') + 1)
        cell_range = f"{cl}2:{cl}{n_rows}"
        ws.conditional_formatting.add(cell_range,
            CellIsRule(operator='equal', formula=['0'], fill=RED))
        ws.conditional_formatting.add(cell_range,
            CellIsRule(operator='greaterThan', formula=['0'], fill=GREEN))

    ws.freeze_panes = "A2"
    wb.save(path)


def main():
    print("=" * 65)
    print("  GRID SEARCH — Ceza Katsayisi Optimizasyonu")
    print("  Yontem: One-at-a-time sensitivity")
    print("=" * 65)

    data       = m.load_data(INPUT)
    total_runs = sum(len(v) for v in SWEEP.values())
    print(f"\n  Baseline   : {BASELINE}")
    print(f"  Toplam run : {total_runs}")
    print(f"  Tahmini    : ~{total_runs * MIP_TIME_LIMIT // 60 + 1} dk\n")

    rows     = []
    all_runs = []
    t0       = time.time()
    run      = 0

    for param, values in SWEEP.items():
        print(f"\n-- {param} --")
        for val in values:
            w      = {**BASELINE, param: val}
            t1     = time.time()
            result = solve_and_eval(data, w)
            run   += 1
            elapsed = time.time() - t0
            eta     = elapsed / run * (total_runs - run)
            marker  = " <- baseline" if val == BASELINE[param] else ""

            if result:
                stats, schedule = result
                print(f"  {param}={val:<4}{marker:<14} | "
                      f"SC1:{stats['SC1_consec']:2d}  SC2:{stats['SC2_instr_days']:2d}  "
                      f"SC3:{stats['SC3_sen_days']}  "
                      f"SC4_Mon:{stats['SC4_mon_late']:2d}  SC4_Fri:{stats['SC4_fri_late']:2d}  "
                      f"SC4_Pr:{stats['SC4_prayer']:2d}  SC5:{stats['SC5_back2back']:2d}  "
                      f"SC6:{stats['SC6_prereq']:2d}  "
                      f"({time.time()-t1:.0f}s)  ETA:{eta/60:.1f}dk")
                rows.append({'param': param, 'value': val, **w, **stats})
                all_runs.append((w, stats, schedule))
            else:
                print(f"  {param}={val:<4} INFEASIBLE")

    weight_cols = list(BASELINE.keys())
    metric_cols = ['SC1_consec', 'SC2_instr_days', 'SC3_sen_days',
                   'SC4_mon_late', 'SC4_fri_late', 'SC4_prayer',
                   'SC5_back2back', 'SC6_prereq']
    df = pd.DataFrame(rows)[['param', 'value'] + weight_cols + metric_cols]

    xlsx_path = _OUT_DIR / "grid_search_results.xlsx"
    pdf_path  = _OUT_DIR / "grid_search_schedules.pdf"

    format_excel(df, xlsx_path)
    build_schedules_pdf(all_runs, data['courses'], pdf_path)

    print(f"\n{'='*65}")
    print(f"  Toplam sure   : {(time.time()-t0)/60:.1f} dakika")
    print(f"  Metrik tablosu: {xlsx_path}")
    print(f"  Schedules PDF : {pdf_path}")
    print(f"{'='*65}")

    print("\n  En dusuk SC1 (consec year overlap):")
    b = df.loc[df['SC1_consec'].idxmin()]
    print(f"    {b['param']}={b['value']}  -> SC1={b['SC1_consec']}")
    print("\n  En dusuk SC4_prayer:")
    b = df.loc[df['SC4_prayer'].idxmin()]
    print(f"    {b['param']}={b['value']}  -> SC4_prayer={b['SC4_prayer']}")
    print("\n  En dusuk SC5 (back2back):")
    b = df.loc[df['SC5_back2back'].idxmin()]
    print(f"    {b['param']}={b['value']}  -> SC5={b['SC5_back2back']}")
    print("\n  En yuksek SC6 (prereq overlap):")
    b = df.loc[df['SC6_prereq'].idxmax()]
    print(f"    {b['param']}={b['value']}  -> SC6={b['SC6_prereq']}")


if __name__ == "__main__":
    main()