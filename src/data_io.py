"""
data_io.py -- Data I/O and reporting pipeline for the production planning problem.
"""
import csv
import os
import time
from dataclasses import dataclass

import pulp
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

THIS_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_DATA_DIR = os.path.join(THIS_DIR, "..", "input")
DEFAULT_OUTPUT_DIR = os.path.join(THIS_DIR, "..", "outputs")


@dataclass
class Instance:
    # sets 
    T: int
    ITEMS: list
    FG: list
    SF: list
    RM: list
    PRODUCED: list      # FG + SF (items that get scheduled/produced)
    STATIONS: list
    FAB_STATIONS: list
    FIN_STATIONS: list
    CRAFT_FAMILIES: list

    # item master data 
    item_name: dict
    item_level: dict
    item_type: dict
    craft_family_of: dict       # SF item_id -> craft family (only SF items)
    holding_cost: dict
    backlog_cost: dict          # FG item_id -> cost (only FG items)
    initial_inventory: dict
    max_storage: dict

    # BOM 
    bom_req: dict       # (parent_id, child_id) -> units required
    bom_child: dict      # parent_id -> [(child_id, units_required), ...]
    bom_parents: dict       # child_id -> [(parent_id, units_required), ...]

    # stations 
    station_name: dict
    station_group: dict     # "fabrication" / "finishing"
    regular_capacity: dict
    overtime_capacity: dict
    overtime_multiplier: dict
    base_hourly_rate: dict

    # eligibility & setup/production data 
    eligible_stations: dict     # item_id -> [station_id, ...]
    eligible_pairs: set         # {(item_id, station_id), ...}
    setup_time: dict            # (item_id, station_id) -> hours
    unit_prod_time: dict        # (item_id, station_id) -> hours/unit
    unit_prod_cost: dict        # (item_id, station_id) -> cost/unit
    min_lot_size: dict          # (item_id, station_id) -> minimum lot

    # demand 
    demand: dict    # (FG item_id, period t) -> quantity

    # raw material supply 
    rm_supplier: dict
    rm_unit: dict
    rm_weekly_supply_cap: dict

    # craftsmen 
    num_craftsmen: dict     # craft_family -> count
    craftsman_rate: dict    # craft_family -> hours/craftsman/week

    # jig sets 
    num_jig_sets: int
    jig_rate: float


def _read_csv(path):
    with open(path, newline="") as f:
        return list(csv.DictReader(f))


def load_instance(data_dir=DEFAULT_DATA_DIR, T=12):
    items_rows = _read_csv(os.path.join(data_dir, "items.csv"))
    bom_rows = _read_csv(os.path.join(data_dir, "bom.csv"))
    stations_rows = _read_csv(os.path.join(data_dir, "stations.csv"))
    elig_rows = _read_csv(os.path.join(data_dir, "eligibility.csv"))
    setup_rows = _read_csv(os.path.join(data_dir, "setup.csv"))
    demand_rows = _read_csv(os.path.join(data_dir, "demand.csv"))
    rm_supply_rows = _read_csv(os.path.join(data_dir, "raw_material_supply.csv"))
    craftsmen_rows = _read_csv(os.path.join(data_dir, "craftsmen.csv"))
    jig_rows = _read_csv(os.path.join(data_dir, "jig_sets.csv"))

    # items 
    ITEMS = [r["item_id"] for r in items_rows]
    FG = [r["item_id"] for r in items_rows if r["item_type"] == "finished_good"]
    SF = [r["item_id"] for r in items_rows if r["item_type"] == "semi_finished"]
    RM = [r["item_id"] for r in items_rows if r["item_type"] == "raw_material"]
    PRODUCED = FG + SF

    item_name = {r["item_id"]: r["item_name"] for r in items_rows}
    item_level = {r["item_id"]: int(r["level"]) for r in items_rows}
    item_type = {r["item_id"]: r["item_type"] for r in items_rows}
    craft_family_of = {r["item_id"]: r["craft_family"] for r in items_rows if r["craft_family"]}
    holding_cost = {r["item_id"]: float(r["echelon_holding_cost"]) for r in items_rows}
    backlog_cost = {r["item_id"]: float(r["backlog_penalty_cost"])
                     for r in items_rows if r["backlog_penalty_cost"] != ""}
    initial_inventory = {r["item_id"]: float(r["initial_inventory"]) for r in items_rows}
    max_storage = {r["item_id"]: float(r["max_storage"]) for r in items_rows}

    # BOM 
    bom_req = {(r["parent_item"], r["child_item"]): float(r["units_required"]) for r in bom_rows}
    bom_child, bom_parents = {}, {}
    for r in bom_rows:
        p, c, req = r["parent_item"], r["child_item"], float(r["units_required"])
        bom_child.setdefault(p, []).append((c, req))
        bom_parents.setdefault(c, []).append((p, req))

    # stations 
    STATIONS = [r["station_id"] for r in stations_rows]
    FAB_STATIONS = [r["station_id"] for r in stations_rows if r["station_group"] == "fabrication"]
    FIN_STATIONS = [r["station_id"] for r in stations_rows if r["station_group"] == "finishing"]
    station_name = {r["station_id"]: r["station_name"] for r in stations_rows}
    station_group = {r["station_id"]: r["station_group"] for r in stations_rows}
    regular_capacity = {r["station_id"]: float(r["regular_capacity_hours"]) for r in stations_rows}
    overtime_capacity = {r["station_id"]: float(r["overtime_capacity_hours"]) for r in stations_rows}
    overtime_multiplier = {r["station_id"]: float(r["overtime_cost_multiplier"]) for r in stations_rows}
    base_hourly_rate = {r["station_id"]: float(r["base_hourly_rate"]) for r in stations_rows}

    # eligibility & setup 
    eligible_stations, eligible_pairs = {}, set()
    for r in elig_rows:
        eligible_stations.setdefault(r["item_id"], []).append(r["station_id"])
        eligible_pairs.add((r["item_id"], r["station_id"]))

    setup_time = {(r["item_id"], r["station_id"]): float(r["setup_time_hours"]) for r in setup_rows}
    unit_prod_time = {(r["item_id"], r["station_id"]): float(r["unit_production_time_hours"]) for r in setup_rows}
    unit_prod_cost = {(r["item_id"], r["station_id"]): float(r["unit_production_cost"]) for r in setup_rows}
    min_lot_size = {(r["item_id"], r["station_id"]): float(r["min_lot_size"]) for r in setup_rows}

    # demand 
    demand = {(r["item_id"], int(r["period"])): int(r["demand"]) for r in demand_rows}
    for f in FG:
        for t in range(1, T + 1):
            demand.setdefault((f, t), 0)

    # raw materials 
    rm_supplier = {r["item_id"]: r["supplier"] for r in rm_supply_rows}
    rm_unit = {r["item_id"]: r["unit"] for r in rm_supply_rows}
    rm_weekly_supply_cap = {r["item_id"]: float(r["weekly_supply_capacity"]) for r in rm_supply_rows}

    # craftsmen 
    CRAFT_FAMILIES = [r["craft_family"] for r in craftsmen_rows]
    num_craftsmen = {r["craft_family"]: int(r["num_craftsmen"]) for r in craftsmen_rows}
    craftsman_rate = {r["craft_family"]: float(r["hours_per_craftsman_per_week"]) for r in craftsmen_rows}

    # jig sets 
    num_jig_sets = int(jig_rows[0]["num_jig_sets"])
    jig_rate = float(jig_rows[0]["hours_per_jig_set_per_week"])

    return Instance(
        T=T, ITEMS=ITEMS, FG=FG, SF=SF, RM=RM, PRODUCED=PRODUCED,
        STATIONS=STATIONS, FAB_STATIONS=FAB_STATIONS, FIN_STATIONS=FIN_STATIONS,
        CRAFT_FAMILIES=CRAFT_FAMILIES,
        item_name=item_name, item_level=item_level, item_type=item_type,
        craft_family_of=craft_family_of, holding_cost=holding_cost,
        backlog_cost=backlog_cost, initial_inventory=initial_inventory, max_storage=max_storage,
        bom_req=bom_req, bom_child=bom_child, bom_parents=bom_parents,
        station_name=station_name, station_group=station_group,
        regular_capacity=regular_capacity, overtime_capacity=overtime_capacity,
        overtime_multiplier=overtime_multiplier, base_hourly_rate=base_hourly_rate,
        eligible_stations=eligible_stations, eligible_pairs=eligible_pairs,
        setup_time=setup_time, unit_prod_time=unit_prod_time,
        unit_prod_cost=unit_prod_cost, min_lot_size=min_lot_size,
        demand=demand,
        rm_supplier=rm_supplier, rm_unit=rm_unit, rm_weekly_supply_cap=rm_weekly_supply_cap,
        num_craftsmen=num_craftsmen, craftsman_rate=craftsman_rate,
        num_jig_sets=num_jig_sets, jig_rate=jig_rate,
    )


# Unified excel theme and styling constants
FONT_FAMILY = "Calibri"

# Color Palette: Modern Corporate Navy & Ice Blue
NAVY_HEADER_FILL = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
SECTION_HEADER_FILL = PatternFill(start_color="2E5B82", end_color="2E5B82", fill_type="solid")
SUBHEADER_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
HIGHLIGHT_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
WHITE_FILL = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
ZEBRA_FILL = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")

# Typography
HEADER_FONT = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
SECTION_FONT = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
TITLE_FONT = Font(name=FONT_FAMILY, size=13, bold=True, color="1F4E79")
SUBHEADER_FONT = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
REGULAR_FONT = Font(name=FONT_FAMILY, size=10, color="000000")
BOLD_FONT = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
ITALIC_FONT = Font(name=FONT_FAMILY, size=10, italic=True, color="595959")

# Borders
THIN_GRAY = Side(style="thin", color="D9D9D9")
DOUBLE_BOTTOM = Side(style="double", color="1F4E79")
DATA_BORDER = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
TOTAL_BORDER = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=DOUBLE_BOTTOM)

# Number Formats
CURRENCY_FMT = "$#,##0.00"
NUM_FMT = "#,##0.00"
INT_FMT = "#,##0"
PERCENT_FMT = "0.00%"


def _val(var):
    """Safely extract float value from a PuLP LpVariable or numeric value."""
    if var is None:
        return 0.0
    v = pulp.value(var)
    return float(v) if v is not None else 0.0


def _apply_border_and_font(cell, font=REGULAR_FONT, border=DATA_BORDER, fill=None, alignment=None, num_format=None):
    if font:
        cell.font = font
    if border:
        cell.border = border
    if fill:
        cell.fill = fill
    if alignment:
        cell.alignment = alignment
    if num_format:
        cell.number_format = num_format


def _style_header_row(ws, row_idx, start_col, end_col):
    """Style a table header row with Navy Blue fill and White text."""
    for c in range(start_col, end_col + 1):
        cell = ws.cell(row=row_idx, column=c)
        cell.fill = NAVY_HEADER_FILL
        cell.font = HEADER_FONT
        cell.border = DATA_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _style_section_title(ws, row_idx, start_col, end_col, title_text):
    """Write and style a section header bar across columns."""
    for c in range(start_col, end_col + 1):
        cell = ws.cell(row=row_idx, column=c)
        cell.fill = SECTION_HEADER_FILL
        cell.border = DATA_BORDER
        if c == start_col:
            cell.value = title_text
            cell.font = SECTION_FONT
            cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)


def _autofit_columns(ws, min_width=8, padding=2, max_width=32):
    """
    Dynamically set column widths to fit content compactly without horizontal stretching.
    Ignores multi-column section title banners and handles numeric formatting cleanly.
    """
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = 0
        for cell in col:
            val = cell.value
            if val is not None:
                # Handle numeric formatting cleanly to prevent float precision string inflation
                if isinstance(val, float):
                    val_str = f"{val:,.2f}"
                elif isinstance(val, int):
                    val_str = f"{val:,}"
                else:
                    val_str = str(val).strip()

                if not val_str:
                    continue

                # Skip section title banners spanning across the table
                if len(val_str) > 25 and any(kw in val_str for kw in [
                    "MASTER PRODUCTION", "Grid", "Matrix", "Deployment", "Procurement Plan",
                    "Key Performance", "Cost Breakdown", "Production & Inventory", "Executive Summary",
                    "Assigned Item & Quantity", "Authorized Overtime"
                ]):
                    continue

                # Handle multi-line cells
                lines = val_str.split("\n")
                line_max = max(len(l) for l in lines)
                max_len = max(max_len, line_max)

        width = max(max_len + padding, min_width)
        ws.column_dimensions[col_letter].width = min(width, max_width)


# Sheet builder
def _build_executive_summary_sheet(wb, data, variables):
    """Build Sheet 1: Executive_Summary."""
    ws = wb.active
    ws.title = "Executive_Summary"
    ws.views.sheetView[0].showGridLines = True

    prod = variables["prod"]
    inv = variables["inv"]
    backlog = variables["backlog"]
    overtime = variables["overtime"]
    periods = list(range(1, data.T + 1))
    week_headers = [f"Week {t}" for t in periods]

    # Weekly cost breakdown
    weekly_prod_cost = []
    weekly_holding_cost = []
    weekly_backlog_cost = []
    weekly_ot_cost = []
    weekly_total_cost = []

    for t in periods:
        p_cost = sum(
            _val(prod[i, s, t]) * (data.unit_prod_cost[i, s] + data.unit_prod_time[i, s] * data.base_hourly_rate[s])
            for (i, s) in data.eligible_pairs
        )
        h_cost = sum(data.holding_cost[i] * _val(inv[i, t]) for i in data.ITEMS)
        b_cost = sum(data.backlog_cost[i] * _val(backlog[i, t]) for i in data.FG)
        ot_cost = sum(_val(overtime[s, t]) * data.base_hourly_rate[s] * data.overtime_multiplier[s] for s in data.STATIONS)

        weekly_prod_cost.append(p_cost)
        weekly_holding_cost.append(h_cost)
        weekly_backlog_cost.append(b_cost)
        weekly_ot_cost.append(ot_cost)
        weekly_total_cost.append(p_cost + h_cost + b_cost + ot_cost)

    total_prod_cost = sum(weekly_prod_cost)
    total_holding_cost = sum(weekly_holding_cost)
    total_backlog_cost = sum(weekly_backlog_cost)
    total_ot_cost = sum(weekly_ot_cost)
    grand_total_cost = sum(weekly_total_cost)

    total_ot_hours = sum(_val(overtime[s, t]) for s in data.STATIONS for t in periods)
    total_demand = sum(data.demand.get((i, t), 0) for i in data.FG for t in periods)
    total_backlog_units = sum(_val(backlog[i, t]) for i in data.FG for t in periods)
    otif = (1.0 - (total_backlog_units / total_demand)) if total_demand > 0 else 1.0

    # Title
    ws.cell(row=1, column=1, value="MASTER PRODUCTION PLAN").font = TITLE_FONT
    ws.cell(row=2, column=1, value="Executive Summary & Operational KPI Report").font = ITALIC_FONT

    # Section 1: KPI Summary Cards
    _style_section_title(ws, 4, 1, 4, "1. Key Performance Indicators (KPIs) & Total Cost Breakdown")

    ws.cell(row=5, column=1, value="Financial Metric")
    ws.cell(row=5, column=2, value="Amount ($)")
    ws.cell(row=5, column=3, value="Operational Metric")
    ws.cell(row=5, column=4, value="Value")
    _style_header_row(ws, 5, 1, 4)

    kpi_rows = [
        ("Production Cost", total_prod_cost, CURRENCY_FMT, "Total Demand (Units)", total_demand, INT_FMT),
        ("Inventory Holding Cost", total_holding_cost, CURRENCY_FMT, "Total Backlog Units", total_backlog_units, NUM_FMT),
        ("Backlog Penalty Cost", total_backlog_cost, CURRENCY_FMT, "Demand Fulfillment (OTIF)", otif, PERCENT_FMT),
        ("Overtime Cost", total_ot_cost, CURRENCY_FMT, "Total Overtime Hours Used", total_ot_hours, NUM_FMT),
    ]

    for idx, (f_label, f_val, f_fmt, op_label, op_val, op_fmt) in enumerate(kpi_rows, start=6):
        c1 = ws.cell(row=idx, column=1, value=f_label)
        c2 = ws.cell(row=idx, column=2, value=f_val)
        c3 = ws.cell(row=idx, column=3, value=op_label)
        c4 = ws.cell(row=idx, column=4, value=op_val)

        _apply_border_and_font(c1, font=REGULAR_FONT, fill=WHITE_FILL)
        _apply_border_and_font(c2, font=REGULAR_FONT, fill=WHITE_FILL, alignment=Alignment(horizontal="right"), num_format=f_fmt)
        _apply_border_and_font(c3, font=REGULAR_FONT, fill=WHITE_FILL)
        _apply_border_and_font(c4, font=REGULAR_FONT, fill=WHITE_FILL, alignment=Alignment(horizontal="right"), num_format=op_fmt)

    # Total row for KPIs
    idx_total = 10
    c1 = ws.cell(row=idx_total, column=1, value="Total Plan Cost")
    c2 = ws.cell(row=idx_total, column=2, value=grand_total_cost)
    c3 = ws.cell(row=idx_total, column=3, value="Planning Horizon")
    c4 = ws.cell(row=idx_total, column=4, value=f"{data.T} Weeks")

    _apply_border_and_font(c1, font=BOLD_FONT, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
    _apply_border_and_font(c2, font=BOLD_FONT, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER, alignment=Alignment(horizontal="right"), num_format=CURRENCY_FMT)
    _apply_border_and_font(c3, font=BOLD_FONT, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
    _apply_border_and_font(c4, font=BOLD_FONT, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER, alignment=Alignment(horizontal="right"))

    # Section 2: Weekly Cost Breakdown Table
    start_weekly_row = 12
    end_col = data.T + 2
    _style_section_title(ws, start_weekly_row, 1, end_col, "2. Weekly Itemized Cost Breakdown ($)")

    header_cols = ["Cost Category"] + week_headers + ["Total Cost"]
    for c_idx, h in enumerate(header_cols, start=1):
        ws.cell(row=start_weekly_row + 1, column=c_idx, value=h)
    _style_header_row(ws, start_weekly_row + 1, 1, end_col)

    cost_categories = [
        ("Production Cost", weekly_prod_cost, total_prod_cost),
        ("Inventory Holding Cost", weekly_holding_cost, total_holding_cost),
        ("Backlog Penalty Cost", weekly_backlog_cost, total_backlog_cost),
        ("Overtime Cost", weekly_ot_cost, total_ot_cost),
    ]

    curr_row = start_weekly_row + 2
    for cat_name, weekly_vals, cat_total in cost_categories:
        ws.cell(row=curr_row, column=1, value=cat_name).font = REGULAR_FONT
        ws.cell(row=curr_row, column=1).border = DATA_BORDER
        for t_idx, val in enumerate(weekly_vals, start=2):
            c = ws.cell(row=curr_row, column=t_idx, value=val)
            _apply_border_and_font(c, font=REGULAR_FONT, alignment=Alignment(horizontal="right"), num_format=CURRENCY_FMT)
        c_tot = ws.cell(row=curr_row, column=end_col, value=cat_total)
        _apply_border_and_font(c_tot, font=BOLD_FONT, alignment=Alignment(horizontal="right"), num_format=CURRENCY_FMT)
        curr_row += 1

    # Total Weekly Row
    ws.cell(row=curr_row, column=1, value="Total Weekly Cost").font = BOLD_FONT
    ws.cell(row=curr_row, column=1).border = TOTAL_BORDER
    ws.cell(row=curr_row, column=1).fill = HIGHLIGHT_FILL
    for t_idx, val in enumerate(weekly_total_cost, start=2):
        c = ws.cell(row=curr_row, column=t_idx, value=val)
        _apply_border_and_font(c, font=BOLD_FONT, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER, alignment=Alignment(horizontal="right"), num_format=CURRENCY_FMT)
    c_grand = ws.cell(row=curr_row, column=end_col, value=grand_total_cost)
    _apply_border_and_font(c_grand, font=BOLD_FONT, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER, alignment=Alignment(horizontal="right"), num_format=CURRENCY_FMT)

    _autofit_columns(ws, min_width=10, padding=2)


def _build_station_schedule_sheet(wb, data, variables):
    """Build Sheet 2: Station_Schedule."""
    ws = wb.create_sheet("Station_Schedule")
    ws.views.sheetView[0].showGridLines = True

    prod = variables["prod"]
    y_setup = variables["y_setup"]
    overtime = variables["overtime"]
    periods = list(range(1, data.T + 1))
    week_headers = [f"Week {t}" for t in periods]
    last_col = len(periods) + 3

    # Main Grid
    _style_section_title(ws, 1, 1, last_col, "1. Main Production Grid (12 Stations × 12 Weeks) - Assigned Item & Quantity")

    headers = ["Station ID", "Station Name", "Station Group"] + week_headers
    for c_idx, h in enumerate(headers, start=1):
        ws.cell(row=2, column=c_idx, value=h)
    _style_header_row(ws, 2, 1, last_col)

    curr_row = 3
    for s in data.STATIONS:
        ws.cell(row=curr_row, column=1, value=s)
        ws.cell(row=curr_row, column=2, value=data.station_name[s])
        ws.cell(row=curr_row, column=3, value=data.station_group[s].capitalize())

        for c_idx in range(1, 4):
            _apply_border_and_font(ws.cell(row=curr_row, column=c_idx), font=BOLD_FONT if c_idx == 1 else REGULAR_FONT, fill=WHITE_FILL)

        for t_idx, t in enumerate(periods, start=4):
            assigned = []
            for i in data.ITEMS:
                if (i, s) in data.eligible_pairs:
                    is_set = _val(y_setup[i, s, t]) > 0.5
                    qty = _val(prod[i, s, t])
                    if is_set or qty > 0.01:
                        assigned.append(f"{data.item_name[i]} ({qty:,.0f})")

            cell_text = "\n".join(assigned) if assigned else ""
            c = ws.cell(row=curr_row, column=t_idx, value=cell_text)
            _apply_border_and_font(c, font=REGULAR_FONT, fill=WHITE_FILL, alignment=Alignment(horizontal="center", vertical="center", wrap_text=True))
        curr_row += 1

    # Overtime Matrix
    curr_row += 1
    ot_last_col = last_col + 1
    _style_section_title(ws, curr_row, 1, ot_last_col, "2. Overtime Matrix (12 Stations × 12 Weeks) - Authorized Overtime Hours")

    ot_headers = ["Station ID", "Station Name", "Station Group"] + week_headers + ["Total OT (hrs)"]
    for c_idx, h in enumerate(ot_headers, start=1):
        ws.cell(row=curr_row + 1, column=c_idx, value=h)
    _style_header_row(ws, curr_row + 1, 1, ot_last_col)

    curr_row += 2
    for s in data.STATIONS:
        ws.cell(row=curr_row, column=1, value=s)
        ws.cell(row=curr_row, column=2, value=data.station_name[s])
        ws.cell(row=curr_row, column=3, value=data.station_group[s].capitalize())

        for c_idx in range(1, 4):
            _apply_border_and_font(ws.cell(row=curr_row, column=c_idx), font=BOLD_FONT if c_idx == 1 else REGULAR_FONT, fill=WHITE_FILL)

        st_total_ot = 0.0
        for t_idx, t in enumerate(periods, start=4):
            ot_hrs = _val(overtime[s, t])
            st_total_ot += ot_hrs
            c = ws.cell(row=curr_row, column=t_idx, value=ot_hrs)
            _apply_border_and_font(c, font=REGULAR_FONT, fill=WHITE_FILL, alignment=Alignment(horizontal="right", vertical="center"), num_format=NUM_FMT)

        c_tot = ws.cell(row=curr_row, column=ot_last_col, value=st_total_ot)
        _apply_border_and_font(c_tot, font=BOLD_FONT, fill=WHITE_FILL, alignment=Alignment(horizontal="right", vertical="center"), num_format=NUM_FMT)
        curr_row += 1

    # Total Overtime Row
    ws.cell(row=curr_row, column=1, value="Total Weekly Overtime (hrs)").font = BOLD_FONT
    ws.cell(row=curr_row, column=1).border = TOTAL_BORDER
    ws.cell(row=curr_row, column=1).fill = HIGHLIGHT_FILL
    ws.cell(row=curr_row, column=2, value="").border = TOTAL_BORDER
    ws.cell(row=curr_row, column=2).fill = HIGHLIGHT_FILL
    ws.cell(row=curr_row, column=3, value="").border = TOTAL_BORDER
    ws.cell(row=curr_row, column=3).fill = HIGHLIGHT_FILL

    grand_total_ot = 0.0
    for t_idx, t in enumerate(periods, start=4):
        w_ot = sum(_val(overtime[s, t]) for s in data.STATIONS)
        grand_total_ot += w_ot
        c = ws.cell(row=curr_row, column=t_idx, value=w_ot)
        _apply_border_and_font(c, font=BOLD_FONT, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER, alignment=Alignment(horizontal="right"), num_format=NUM_FMT)

    c_g_tot = ws.cell(row=curr_row, column=ot_last_col, value=grand_total_ot)
    _apply_border_and_font(c_g_tot, font=BOLD_FONT, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER, alignment=Alignment(horizontal="right"), num_format=NUM_FMT)

    _autofit_columns(ws, min_width=10, padding=2, max_width=28)


def _build_resource_allocation_sheet(wb, data, variables):
    """Build Sheet 3: Resource_Allocation."""
    ws = wb.create_sheet("Resource_Allocation")
    ws.views.sheetView[0].showGridLines = True

    craftsmen = variables["craftsmen"]
    jig = variables["jig"]
    prod = variables["prod"]
    periods = list(range(1, data.T + 1))
    week_headers = [f"Week {t}" for t in periods]
    last_col = len(periods) + 2

    # Part A: Craftsmen
    _style_section_title(ws, 1, 1, last_col, "Part A - Craftsmen Deployment & Hours Utilization")

    headers = ["Craft Family", "Metric"] + week_headers
    for c_idx, h in enumerate(headers, start=1):
        ws.cell(row=2, column=c_idx, value=h)
    _style_header_row(ws, 2, 1, last_col)

    curr_row = 3
    for fam in data.CRAFT_FAMILIES:
        max_craftsmen = data.num_craftsmen[fam]
        rate = data.craftsman_rate[fam]

        # Row 1: Assigned Count
        ws.cell(row=curr_row, column=1, value=fam.capitalize()).font = BOLD_FONT
        ws.cell(row=curr_row, column=1).border = DATA_BORDER
        ws.cell(row=curr_row, column=1).fill = SUBHEADER_FILL
        ws.cell(row=curr_row, column=2, value=f"Assigned Craftsmen").font = BOLD_FONT
        ws.cell(row=curr_row, column=2).border = DATA_BORDER
        ws.cell(row=curr_row, column=2).fill = SUBHEADER_FILL

        for t_idx, t in enumerate(periods, start=3):
            c_val = _val(craftsmen[fam, t])
            c = ws.cell(row=curr_row, column=t_idx, value=round(c_val))
            _apply_border_and_font(c, font=BOLD_FONT, fill=SUBHEADER_FILL, alignment=Alignment(horizontal="center"), num_format=INT_FMT)
        curr_row += 1

        # Row 2: Hours Used vs Available
        ws.cell(row=curr_row, column=1, value=fam.capitalize())
        ws.cell(row=curr_row, column=1).border = DATA_BORDER
        ws.cell(row=curr_row, column=1).font = Font(name=FONT_FAMILY, size=10, color="FFFFFF")
        ws.cell(row=curr_row, column=1).fill = WHITE_FILL

        ws.cell(row=curr_row, column=2, value="Hours Used / Available").font = REGULAR_FONT
        ws.cell(row=curr_row, column=2).border = DATA_BORDER
        ws.cell(row=curr_row, column=2).fill = WHITE_FILL

        for t_idx, t in enumerate(periods, start=3):
            assigned_c = _val(craftsmen[fam, t])
            avail_hrs = assigned_c * rate
            c_items = [i for i in data.SF if data.craft_family_of.get(i) == fam]
            used_hrs = sum(
                data.unit_prod_time[i, s] * _val(prod[i, s, t])
                for i in c_items for s in data.eligible_stations.get(i, [])
            )
            c = ws.cell(row=curr_row, column=t_idx, value=f"{used_hrs:.1f} / {avail_hrs:.1f}")
            _apply_border_and_font(c, font=REGULAR_FONT, fill=WHITE_FILL, alignment=Alignment(horizontal="center"))
        curr_row += 1

    # Part B: Jig Sets
    curr_row += 1
    _style_section_title(ws, curr_row, 1, last_col, "Part B - Jig Set Deployment & Finishing Capacity")

    jig_headers = ["Finishing Station", "Metric"] + week_headers
    for c_idx, h in enumerate(jig_headers, start=1):
        ws.cell(row=curr_row + 1, column=c_idx, value=h)
    _style_header_row(ws, curr_row + 1, 1, last_col)

    curr_row += 2
    for s in data.FIN_STATIONS:
        st_name = data.station_name[s]
        rate = data.jig_rate

        # Row 1: Assigned Jig Sets
        ws.cell(row=curr_row, column=1, value=f"{s} - {st_name}").font = BOLD_FONT
        ws.cell(row=curr_row, column=1).border = DATA_BORDER
        ws.cell(row=curr_row, column=1).fill = SUBHEADER_FILL
        ws.cell(row=curr_row, column=2, value="Assigned Jig Sets").font = BOLD_FONT
        ws.cell(row=curr_row, column=2).border = DATA_BORDER
        ws.cell(row=curr_row, column=2).fill = SUBHEADER_FILL

        for t_idx, t in enumerate(periods, start=3):
            j_val = _val(jig[s, t])
            c = ws.cell(row=curr_row, column=t_idx, value=round(j_val))
            _apply_border_and_font(c, font=BOLD_FONT, fill=SUBHEADER_FILL, alignment=Alignment(horizontal="center"), num_format=INT_FMT)
        curr_row += 1

        # Row 2: Hours Used vs Available
        ws.cell(row=curr_row, column=1, value=f"{s} - {st_name}")
        ws.cell(row=curr_row, column=1).border = DATA_BORDER
        ws.cell(row=curr_row, column=1).font = Font(name=FONT_FAMILY, size=10, color="FFFFFF")
        ws.cell(row=curr_row, column=1).fill = WHITE_FILL

        ws.cell(row=curr_row, column=2, value="Hours Used / Available").font = REGULAR_FONT
        ws.cell(row=curr_row, column=2).border = DATA_BORDER
        ws.cell(row=curr_row, column=2).fill = WHITE_FILL

        for t_idx, t in enumerate(periods, start=3):
            assigned_j = _val(jig[s, t])
            avail_hrs = assigned_j * rate
            used_hrs = sum(
                data.unit_prod_time[i, s] * _val(prod[i, s, t])
                for i in data.FG if (i, s) in data.eligible_pairs
            )
            c = ws.cell(row=curr_row, column=t_idx, value=f"{used_hrs:.1f} / {avail_hrs:.1f}")
            _apply_border_and_font(c, font=REGULAR_FONT, fill=WHITE_FILL, alignment=Alignment(horizontal="center"))
        curr_row += 1

    # Total Jig Sets Row
    ws.cell(row=curr_row, column=1, value="Total Jig Sets Assigned across Plant").font = BOLD_FONT
    ws.cell(row=curr_row, column=1).border = TOTAL_BORDER
    ws.cell(row=curr_row, column=1).fill = HIGHLIGHT_FILL
    ws.cell(row=curr_row, column=2, value=f"Total (Cap: {data.num_jig_sets})").font = BOLD_FONT
    ws.cell(row=curr_row, column=2).border = TOTAL_BORDER
    ws.cell(row=curr_row, column=2).fill = HIGHLIGHT_FILL

    for t_idx, t in enumerate(periods, start=3):
        total_j = sum(_val(jig[s, t]) for s in data.FIN_STATIONS)
        c = ws.cell(row=curr_row, column=t_idx, value=round(total_j))
        _apply_border_and_font(c, font=BOLD_FONT, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER, alignment=Alignment(horizontal="center"), num_format=INT_FMT)

    _autofit_columns(ws, min_width=8, padding=2, max_width=32)


def _build_production_inventory_sheet(wb, data, variables):
    """Build Sheet 4: Production_and_Inventory."""
    ws = wb.create_sheet("Production_and_Inventory")
    ws.views.sheetView[0].showGridLines = True

    prod = variables["prod"]
    inv = variables["inv"]
    backlog = variables["backlog"]
    procure = variables["procure"]
    periods = list(range(1, data.T + 1))
    week_headers = [f"Week {t}" for t in periods]
    pi_last_col = len(periods) + 4

    # Header row on Row 1
    pi_headers = ["Item ID", "Item Name", "Type", "Metric"] + week_headers
    for c_idx, h in enumerate(pi_headers, start=1):
        ws.cell(row=1, column=c_idx, value=h)
    _style_header_row(ws, 1, 1, pi_last_col)

    ordered_items = data.FG + data.SF + data.RM
    row_idx = 2

    for item_idx, item in enumerate(ordered_items):
        item_name = data.item_name[item]
        itype = "FG" if item in data.FG else ("SF" if item in data.SF else "RM")

        is_even = (item_idx % 2 == 0)
        bg_fill = WHITE_FILL if is_even else ZEBRA_FILL
        bg_hex = "FFFFFF" if is_even else "F2F2F2"

        font_visible_bold = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
        font_visible_regular = Font(name=FONT_FAMILY, size=10, color="000000")
        font_invisible = Font(name=FONT_FAMILY, size=10, color=bg_hex)

        # 5 Metrics computation
        starting_inv = [_val(inv[item, t - 1]) for t in periods]

        if item in data.PRODUCED:
            inflow = [sum(_val(prod[item, s, t]) for s in data.eligible_stations.get(item, [])) for t in periods]
        else:
            inflow = [_val(procure[item, t]) for t in periods]

        if item in data.FG:
            outflow = [data.demand.get((item, t), 0) for t in periods]
        else:
            outflow = []
            for t in periods:
                consumed = sum(
                    req * _val(prod[parent, s, t])
                    for (parent, req) in data.bom_parents.get(item, [])
                    for s in data.eligible_stations.get(parent, [])
                )
                outflow.append(consumed)

        ending_inv = [_val(inv[item, t]) for t in periods]
        backlog_qty = [_val(backlog[item, t]) for t in periods] if item in data.FG else [0.0 for _ in periods]

        metric_definitions = [
            ("Starting Inv", starting_inv, False),
            ("Produced/Procured", inflow, False),
            ("Demand/BOM", outflow, False),
            ("Ending Inv", ending_inv, True),
            ("Backlog", backlog_qty, False),
        ]

        for m_idx, (m_label, m_values, is_bold) in enumerate(metric_definitions):
            # Col 1: Item ID
            c1 = ws.cell(row=row_idx, column=1, value=item)
            c1.fill = bg_fill
            c1.border = DATA_BORDER
            c1.font = font_visible_bold if m_idx == 0 else font_invisible

            # Col 2: Item Name
            c2 = ws.cell(row=row_idx, column=2, value=item_name)
            c2.fill = bg_fill
            c2.border = DATA_BORDER
            c2.font = font_visible_regular if m_idx == 0 else font_invisible

            # Col 3: Type (FG / SF / RM)
            c3 = ws.cell(row=row_idx, column=3, value=itype)
            c3.fill = bg_fill
            c3.border = DATA_BORDER
            c3.alignment = Alignment(horizontal="center", vertical="center")
            c3.font = font_visible_regular if m_idx == 0 else font_invisible

            # Col 4: Metric
            c4 = ws.cell(row=row_idx, column=4, value=m_label)
            c4.fill = bg_fill
            c4.border = DATA_BORDER
            c4.font = font_visible_bold if is_bold else font_visible_regular

            # Cols 5..: Weekly values
            for t_idx, val in enumerate(m_values, start=5):
                c = ws.cell(row=row_idx, column=t_idx, value=val)
                _apply_border_and_font(
                    c,
                    font=font_visible_bold if is_bold else font_visible_regular,
                    fill=bg_fill,
                    border=DATA_BORDER,
                    alignment=Alignment(horizontal="right", vertical="center"),
                    num_format=NUM_FMT,
                )

            row_idx += 1

    # AutoFilter
    last_data_row = row_idx - 1
    ws.auto_filter.ref = f"A1:{get_column_letter(pi_last_col)}{last_data_row}"

    _autofit_columns(ws, min_width=8, padding=2)


def _build_procurement_plan_sheet(wb, data, variables):
    """Build Sheet 5: Procurement_Plan."""
    ws = wb.create_sheet("Procurement_Plan")
    ws.views.sheetView[0].showGridLines = True

    procure = variables["procure"]
    periods = list(range(1, data.T + 1))
    week_headers = [f"Week {t}" for t in periods]
    last_col = len(periods) + 6

    _style_section_title(ws, 1, 1, last_col, "Weekly Procurement Plan for Raw Materials (Orders vs. Maximum Weekly Supplier Capacity)")

    headers = ["RM Item ID", "Item Name", "Supplier", "Unit"] + week_headers + ["Weekly Supply Cap", "Total Procured"]
    for c_idx, h in enumerate(headers, start=1):
        ws.cell(row=2, column=c_idx, value=h)
    _style_header_row(ws, 2, 1, last_col)

    curr_row = 3
    for rm in data.RM:
        rm_name = data.item_name[rm]
        supplier = data.rm_supplier.get(rm, "N/A")
        unit = data.rm_unit.get(rm, "units")
        cap = data.rm_weekly_supply_cap[rm]

        ws.cell(row=curr_row, column=1, value=rm)
        ws.cell(row=curr_row, column=2, value=rm_name)
        ws.cell(row=curr_row, column=3, value=supplier)
        ws.cell(row=curr_row, column=4, value=unit)

        for c_idx in range(1, 5):
            _apply_border_and_font(ws.cell(row=curr_row, column=c_idx), font=BOLD_FONT if c_idx == 1 else REGULAR_FONT, fill=WHITE_FILL)

        total_proc = 0.0
        for t_idx, t in enumerate(periods, start=5):
            qty = _val(procure[rm, t])
            total_proc += qty
            val_str = f"{qty:,.1f}"
            c = ws.cell(row=curr_row, column=t_idx, value=val_str)
            is_near_cap = (qty >= 0.95 * cap and cap > 0)
            cell_fill = HIGHLIGHT_FILL if is_near_cap else WHITE_FILL
            _apply_border_and_font(c, font=REGULAR_FONT, fill=cell_fill, alignment=Alignment(horizontal="center", vertical="center"))

        # Weekly supply cap column
        c_cap = ws.cell(row=curr_row, column=last_col - 1, value=cap)
        _apply_border_and_font(c_cap, font=BOLD_FONT, fill=SUBHEADER_FILL, alignment=Alignment(horizontal="right"), num_format=NUM_FMT)

        # Total procured column
        c_tot = ws.cell(row=curr_row, column=last_col, value=total_proc)
        _apply_border_and_font(c_tot, font=BOLD_FONT, fill=WHITE_FILL, alignment=Alignment(horizontal="right"), num_format=NUM_FMT)

        curr_row += 1

    _autofit_columns(ws, min_width=8, padding=2)


# Main write output pipeline
def write_output(prob, variables, data, output_dir=DEFAULT_OUTPUT_DIR):
    """
    Write solved model results directly to ``outputs/Master_Production_Plan.xlsx``,
    overwriting existing file, with five fully-formatted and theme-synchronized sheets:

      1. Executive_Summary
      2. Station_Schedule
      3. Resource_Allocation
      4. Production_and_Inventory (Pseudo-merging & Slicer/AutoFilter ready)
      5. Procurement_Plan
    """
    os.makedirs(output_dir, exist_ok=True)
    out_path = os.path.join(output_dir, "Master_Production_Plan.xlsx")
    wb = Workbook()

    # Sheet 1: Executive_Summary
    _build_executive_summary_sheet(wb, data, variables)

    # Sheet 2: Station_Schedule
    _build_station_schedule_sheet(wb, data, variables)

    # Sheet 3: Resource_Allocation
    _build_resource_allocation_sheet(wb, data, variables)

    # Sheet 4: Production_and_Inventory
    _build_production_inventory_sheet(wb, data, variables)

    # Sheet 5: Procurement_Plan
    _build_procurement_plan_sheet(wb, data, variables)

    # Direct save (overwriting if exists)
    wb.save(out_path)
    print(f"[OK] Master Production Plan written to {out_path}")

    # Summary log
    periods = list(range(1, data.T + 1))
    prod = variables["prod"]
    inv = variables["inv"]
    backlog = variables["backlog"]
    overtime = variables["overtime"]

    production_cost = sum(
        _val(prod[i, s, t]) * (data.unit_prod_cost[i, s] + data.unit_prod_time[i, s] * data.base_hourly_rate[s])
        for (i, s) in data.eligible_pairs for t in periods
    )
    holding_cost_total = sum(data.holding_cost[i] * _val(inv[i, t]) for i in data.ITEMS for t in periods)
    backlog_cost_total = sum(data.backlog_cost[i] * _val(backlog[i, t]) for i in data.FG for t in periods)
    overtime_cost_total = sum(
        _val(overtime[s, t]) * data.base_hourly_rate[s] * data.overtime_multiplier[s]
        for s in data.STATIONS for t in periods
    )
    total_cost = production_cost + holding_cost_total + backlog_cost_total + overtime_cost_total
    total_overtime_hours = sum(_val(overtime[s, t]) for s in data.STATIONS for t in periods)
    total_demand = sum(data.demand.get((i, t), 0) for i in data.FG for t in periods)
    total_backlog = sum(_val(backlog[i, t]) for i in data.FG for t in periods)
    otif = (1.0 - total_backlog / total_demand) if total_demand > 0 else 1.0

    print(f"  Total Cost: ${total_cost:,.2f}  |  OTIF: {otif:.2%}  |  Overtime: {total_overtime_hours:,.1f} hrs")
    return out_path


if __name__ == "__main__":
    data = load_instance()
    print(f"T = {data.T} weeks")
    print(f"Items: {len(data.ITEMS)} total "
          f"({len(data.FG)} FG / {len(data.SF)} SF / {len(data.RM)} RM)")
    print(f"Stations: {len(data.STATIONS)} total "
          f"({len(data.FAB_STATIONS)} fabrication / {len(data.FIN_STATIONS)} finishing)")
    print(f"Eligible (item, station) pairs: {len(data.eligible_pairs)}")
    print(f"Craft families: {data.CRAFT_FAMILIES}")
    print(f"Jig sets: {data.num_jig_sets} @ {data.jig_rate} hours/week each")