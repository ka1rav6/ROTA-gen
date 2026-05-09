from ortools.sat.python import cp_model
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from datetime import datetime, timedelta
import os
import json
from config import *

################### DO NOT CHANGE ANYTHING HERE #################

# =========================================================
# WEEK ROTATION
# =========================================================

def get_start_date():
    if os.path.exists(STATE_FILE):
        with open(STATE_FILE) as f:
            state = json.load(f)
        last = datetime.strptime(state["last_start"], "%Y-%m-%d")
        return last + timedelta(weeks=1)
    return datetime(2026, 3, 30)  # First week start

def save_start_date(dt):
    with open(STATE_FILE, "w") as f:
        json.dump({"last_start": dt.strftime("%Y-%m-%d")}, f)

# =========================================================
# SOLVE
# =========================================================

def solve_rota(start_date, leaves=None):
    if leaves is None:
        leaves = {}

    model = cp_model.CpModel()

    x = {}
    for e in EMPLOYEES:
        for d in range(DAYS):
            for s in SHIFTS:
                x[(e, d, s)] = model.new_bool_var(f"{e}_{d}_{s}")

    # One shift per employee per day
    for e in EMPLOYEES:
        for d in range(DAYS):
            model.add(sum(x[(e, d, s)] for s in SHIFTS) == 1)

    # Minimum coverage per day (at least these many on each working shift)
    MIN_COVERAGE = {"M": 1, "E": 1, "A": 4, "N": 1}
    MAX_COVERAGE = {"M": 2, "E": 2, "A": 8, "N": 2}

    for d in range(DAYS):
        for s in ["M", "E", "A", "N"]:
            total = sum(x[(e, d, s)] for e in EMPLOYEES)
            model.add(total >= MIN_COVERAGE[s])
            model.add(total <= MAX_COVERAGE[s])

    # Exactly 2 OFF days per employee
    for e in EMPLOYEES:
        model.add(sum(x[(e, d, "OFF")] for d in range(DAYS)) == 2)

    # No night shift for restricted employees
    for e in NO_NIGHT:
        for d in range(DAYS):
            model.add(x[(e, d, "N")] == 0)

    # Fixed offs
    for e, off_days in FIXED_OFFS.items():
        for d in off_days:
            model.add(x[(e, d, "OFF")] == 1)

    # Leave days (treat as OFF)
    for e, leave_days in leaves.items():
        for d in leave_days:
            model.add(x[(e, d, "OFF")] == 1)

    # No consecutive night shifts
    for e in EMPLOYEES:
        for d in range(DAYS - 1):
            model.add(x[(e, d, "N")] + x[(e, d + 1, "N")] <= 1)

    # No morning after night shift
    for e in EMPLOYEES:
        for d in range(DAYS - 1):
            model.add(x[(e, d, "N")] + x[(e, d + 1, "M")] <= 1)

    # Soft constraint: balanced shift distribution
    penalties = []
    for e in EMPLOYEES:
        shift_counts = []
        for s in ["M", "E", "A", "N"]:
            count_var = model.new_int_var(0, DAYS, f"{e}_{s}_count")
            model.add(count_var == sum(x[(e, d, s)] for d in range(DAYS)))
            shift_counts.append(count_var)
        max_var = model.new_int_var(0, DAYS, f"{e}_max")
        min_var = model.new_int_var(0, DAYS, f"{e}_min")
        model.add_max_equality(max_var, shift_counts)
        model.add_min_equality(min_var, shift_counts)
        penalties.append(max_var - min_var)

    model.minimize(sum(penalties))

    solver = cp_model.CpSolver()
    solver.parameters.max_time_in_seconds = 15
    status = solver.solve(model)

    if status not in [cp_model.OPTIMAL, cp_model.FEASIBLE]:
        return None

    rota = {}
    for e in EMPLOYEES:
        rota[e] = []
        for d in range(DAYS):
            for s in SHIFTS:
                if solver.value(x[(e, d, s)]) == 1:
                    rota[e].append(s)
                    break

    return rota

# =========================================================
# EXPORT TO EXCEL
# =========================================================

def export_excel(rota, start_date, output_file):
    wb = Workbook()
    ws = wb.active
    ws.title = "ROTA"

    dark_fill  = PatternFill("solid", start_color="1F2937", end_color="1F2937")
    white_bold = Font(bold=True, color="FFFFFF", name="Arial", size=10)
    black_bold = Font(bold=True, color="000000", name="Arial", size=10)
    center     = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_side  = Side(style="thin", color="CCCCCC")
    thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    # Row 1: day names  |  Row 2: dates
    ws.cell(row=1, column=1, value="Members").fill = dark_fill
    ws.cell(row=1, column=1).font  = white_bold
    ws.cell(row=1, column=1).alignment = center
    ws.merge_cells(start_row=1, start_column=1, end_row=2, end_column=1)

    for col in range(DAYS):
        date = start_date + timedelta(days=col)
        # Day name cell (row 1)
        day_cell = ws.cell(row=1, column=col + 2, value=date.strftime("%a"))
        day_cell.fill      = dark_fill
        day_cell.font      = white_bold
        day_cell.alignment = center
        day_cell.border    = thin_border

        # Date cell (row 2)
        date_cell = ws.cell(row=2, column=col + 2, value=date.strftime("%d-%b-%y"))
        date_cell.fill      = dark_fill
        date_cell.font      = white_bold
        date_cell.alignment = center
        date_cell.border    = thin_border

    # Members header merged cell border
    ws.cell(row=1, column=1).border = thin_border
    ws.cell(row=2, column=1).border = thin_border

    # Employee rows start at row 3
    for row_idx, emp in enumerate(EMPLOYEES, start=3):
        name_cell = ws.cell(row=row_idx, column=1, value=emp)
        name_cell.font      = black_bold
        name_cell.alignment = center
        name_cell.border    = thin_border
        name_cell.fill      = PatternFill("solid", start_color="F0F0F0", end_color="F0F0F0")

        for day_idx, shift in enumerate(rota[emp], start=2):
            info = SHIFT_INFO[shift]
            cell = ws.cell(row=row_idx, column=day_idx, value=info["time"])
            cell.fill      = PatternFill("solid", start_color=info["color"], end_color=info["color"])
            cell.alignment = center
            cell.border    = thin_border
            cell.font      = Font(
                bold=True,
                color="FFFFFF" if shift == "N" else "1F2937",
                name="Arial",
                size=10
            )

    # Column widths
    ws.column_dimensions["A"].width = 12
    for col in range(2, DAYS + 2):
        ws.column_dimensions[ws.cell(row=1, column=col).column_letter].width = 16

    # Row heights
    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 22
    for row in range(3, len(EMPLOYEES) + 3):
        ws.row_dimensions[row].height = 28

    # Freeze panes: freeze first 2 rows and first column
    ws.freeze_panes = "B3"

    wb.save(output_file)
    print(f"Rota saved: {output_file}")

# =========================================================
# PRINT TO TERMINAL
# =========================================================

def print_rota(rota, start_date):
    print("\n========== GENERATED ROTA ==========\n")
    header = ["Employee"] + [(start_date + timedelta(days=d)).strftime("%a %d-%b") for d in range(DAYS)]
    print(f"{'Employee':<12}", end="")
    for h in header[1:]:
        print(f"{h:<16}", end="")
    print()
    for emp in EMPLOYEES:
        print(f"{emp:<12}", end="")
        for shift in rota[emp]:
            print(f"{SHIFT_INFO[shift]['time']:<16}", end="")
        print()

# =========================================================
# MAIN
# =========================================================

if __name__ == "__main__":
    start_date = get_start_date()
    print(f"Generating rota for week starting: {start_date.strftime('%d-%b-%Y')}")

    # Add leaves here per week if needed: {"Rahul": [3]}
    leaves = {}

    rota = solve_rota(start_date, leaves)

    if rota is None:
        print("No valid rota found. Check constraints.")
    else:
        print_rota(rota, start_date)
        export_excel(rota, start_date, OUTPUT_FILE)
        save_start_date(start_date)
        print(f"\nNext run will generate week starting: {(start_date + timedelta(weeks=1)).strftime('%d-%b-%Y')}")