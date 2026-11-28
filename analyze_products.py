"""Measure true product profitability, find break-even volumes, and optimize the product mix.

Reads the validated CSV produced by validate_data.py and writes a brand-new Excel workbook with:
  - Input Data           the validated records the analysis was run on
  - Summary              current vs. optimal profit and the headline findings
  - Product Profitability revenue rank vs. profit rank, contribution, allocated overhead, break-even
  - Mix Optimization     current units vs. the profit-maximizing units under a space limit

Contribution per unit sold (r = return rate, s = share of a returned unit that can be resold):
  net revenue     = price * (1 - r)
  cost of goods   = cost * (1 - r * s)        (returned units come back and are partly recovered)
  handling        = handling minutes / 60 * labour rate * (1 + r)   (a return is handled twice)
  contribution    = net revenue - cost of goods - handling

Overhead is spread with three simple activity-based pools instead of one revenue percentage:
  handling pool  (default 40 %)  allocated by total handling minutes
  space pool     (default 30 %)  allocated by total space used (space per unit * units)
  general pool   (remaining)     allocated by revenue
Profit = contribution - allocated overhead.  Break-even units = allocated overhead / contribution per unit.

Mix optimization maximizes total contribution subject to total space <= current space used.  With a single
capacity constraint the linear program is solved exactly by a greedy rule: fill space in order of
contribution per unit of space until each product reaches its demand ceiling.  Products with a negative
contribution per unit may be cut to zero; the rest keep at least --min-share of today's volume.
"""

import argparse
import csv
import os

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from product_common import CSV_FIELDS, OUTPUT_WORKBOOK_PATH, VALIDATED_DATA_PATH, Product

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")
RISK_FILL = PatternFill("solid", fgColor="F8CBAD")
GOOD_FILL = PatternFill("solid", fgColor="C6EFCE")
WARN_FILL = PatternFill("solid", fgColor="FFEB9C")

PROFIT_FIELDS = [
    "product_id",
    "product_name",
    "category",
    "units_sold",
    "revenue",
    "revenue_rank",
    "contribution_per_unit",
    "contribution",
    "contribution_margin_pct",
    "overhead_traditional",
    "overhead_activity_based",
    "profit",
    "profit_margin_pct",
    "profit_rank",
    "rank_gap",
    "break_even_units",
    "margin_of_safety_pct",
    "verdict",
]

MIX_FIELDS = [
    "product_id",
    "product_name",
    "contribution_per_unit",
    "space_units",
    "contribution_per_space",
    "current_units",
    "optimal_units",
    "change_units",
    "change_pct",
    "current_contribution",
    "optimal_contribution",
    "contribution_change",
    "action",
]


class Assumptions:
    """Business assumptions behind the cost model (all overridable from the command line)."""

    def __init__(self, args: argparse.Namespace):
        self.labour_rate = args.labour_rate_per_hour
        self.salvage = args.salvage_rate
        self.overhead_pct = args.overhead_pct
        self.handling_pool = args.handling_pool_share
        self.space_pool = args.space_pool_share
        self.min_share = args.min_share
        self.capacity_pct = args.capacity_pct


def read_products(path: str) -> list[Product]:
    with open(path, newline="", encoding="utf-8") as f:
        return [Product(**row) for row in csv.DictReader(f)]


def contribution_per_unit(p: Product, a: Assumptions) -> float:
    r = p.return_rate
    net_revenue = p.unit_price * (1 - r)
    cogs = p.unit_cost * (1 - r * a.salvage)
    handling = p.handling_minutes / 60 * a.labour_rate * (1 + r)
    return net_revenue - cogs - handling


def build_profitability(products: list[Product], a: Assumptions) -> list[dict]:
    revenue = {p.product_id: p.units_sold * p.unit_price for p in products}
    total_revenue = sum(revenue.values())
    pool = a.overhead_pct * total_revenue

    handling_driver = {p.product_id: p.units_sold * p.handling_minutes for p in products}
    space_driver = {p.product_id: p.units_sold * p.space_units for p in products}
    total_handling = sum(handling_driver.values()) or 1.0
    total_space = sum(space_driver.values()) or 1.0
    general_share = max(0.0, 1.0 - a.handling_pool - a.space_pool)

    rows = []
    for p in products:
        pid = p.product_id
        cpu = contribution_per_unit(p, a)
        contribution = cpu * p.units_sold
        overhead_trad = pool * revenue[pid] / total_revenue
        overhead_abc = pool * (
            a.handling_pool * handling_driver[pid] / total_handling
            + a.space_pool * space_driver[pid] / total_space
            + general_share * revenue[pid] / total_revenue
        )
        profit = contribution - overhead_abc
        break_even = overhead_abc / cpu if cpu > 0 else None
        rows.append(
            {
                "product_id": pid,
                "product_name": p.product_name,
                "category": p.category,
                "units_sold": p.units_sold,
                "revenue": round(revenue[pid]),
                "contribution_per_unit": round(cpu, 2),
                "contribution": round(contribution),
                "contribution_margin_pct": round(100 * contribution / revenue[pid], 1),
                "overhead_traditional": round(overhead_trad),
                "overhead_activity_based": round(overhead_abc),
                "profit": round(profit),
                "profit_margin_pct": round(100 * profit / revenue[pid], 1),
                "break_even_units": round(break_even) if break_even is not None else "never",
                "margin_of_safety_pct": round(100 * (p.units_sold - break_even) / p.units_sold, 1) if break_even is not None else "n/a",
            }
        )

    for rank, r in enumerate(sorted(rows, key=lambda r: -r["revenue"]), start=1):
        r["revenue_rank"] = rank
    for rank, r in enumerate(sorted(rows, key=lambda r: -r["profit"]), start=1):
        r["profit_rank"] = rank

    n = len(rows)
    for r in rows:
        r["rank_gap"] = r["revenue_rank"] - r["profit_rank"]  # negative: revenue rank flatters the product
        if r["profit"] < 0:
            r["verdict"] = "Loss-maker: reprice, cut handling or drop"
        elif r["revenue_rank"] <= n / 4 and r["profit_rank"] > n / 2:
            r["verdict"] = "Busy fool: big seller, weak earner"
        elif r["profit_rank"] <= n / 4:
            r["verdict"] = "Star: protect and grow"
        else:
            r["verdict"] = "Core: keep"

    rows.sort(key=lambda r: r["profit_rank"])
    return rows


def optimize_mix(products: list[Product], profit_rows: list[dict], a: Assumptions) -> tuple[list[dict], dict]:
    cpu = {r["product_id"]: r["contribution_per_unit"] for r in profit_rows}
    # Use unrounded contribution per unit for the optimization itself.
    exact = {p.product_id: contribution_per_unit(p, a) for p in products}

    capacity = a.capacity_pct * sum(p.units_sold * p.space_units for p in products)

    x = {}
    for p in products:
        x[p.product_id] = 0.0 if exact[p.product_id] <= 0 else a.min_share * p.units_sold

    used = sum(x[p.product_id] * p.space_units for p in products)
    if used > capacity > 0:  # minimum volumes alone do not fit: scale them down
        scale = capacity / used
        x = {pid: v * scale for pid, v in x.items()}
        used = capacity

    remaining = capacity - used
    candidates = [p for p in products if exact[p.product_id] > 0]
    candidates.sort(key=lambda p: -exact[p.product_id] / p.space_units)
    for p in candidates:
        if remaining <= 1e-9:
            break
        room_units = p.max_demand_units - x[p.product_id]
        add = max(0.0, min(room_units, remaining / p.space_units))
        x[p.product_id] += add
        remaining -= add * p.space_units

    rows = []
    cur_total = opt_total = 0.0
    for p in sorted(products, key=lambda p: -exact[p.product_id] / p.space_units):
        pid = p.product_id
        cur_c = exact[pid] * p.units_sold
        opt_units = round(x[pid])
        opt_c = exact[pid] * opt_units
        cur_total += cur_c
        opt_total += opt_c
        change = opt_units - p.units_sold
        if opt_units == 0:
            action = "Drop: loses money on every unit"
        elif change > 0.05 * p.units_sold:
            action = "Grow: best use of scarce space"
        elif change < -0.05 * p.units_sold:
            action = "Shrink: space earns more elsewhere"
        else:
            action = "Hold"
        rows.append(
            {
                "product_id": pid,
                "product_name": p.product_name,
                "contribution_per_unit": cpu[pid],
                "space_units": p.space_units,
                "contribution_per_space": round(exact[pid] / p.space_units, 2),
                "current_units": p.units_sold,
                "optimal_units": opt_units,
                "change_units": change,
                "change_pct": round(100 * change / p.units_sold, 1),
                "current_contribution": round(cur_c),
                "optimal_contribution": round(opt_c),
                "contribution_change": round(opt_c - cur_c),
                "action": action,
            }
        )
    return rows, {"current_contribution": cur_total, "optimal_contribution": opt_total, "capacity": capacity}


def build_summary(profit_rows: list[dict], mix_totals: dict, a: Assumptions) -> list[tuple[str, object]]:
    total_revenue = sum(r["revenue"] for r in profit_rows)
    total_contribution = sum(r["contribution"] for r in profit_rows)
    total_overhead = sum(r["overhead_activity_based"] for r in profit_rows)
    total_profit = sum(r["profit"] for r in profit_rows)
    losers = [r for r in profit_rows if r["profit"] < 0]
    traps = [r for r in profit_rows if r["verdict"].startswith("Busy fool")]
    top5_rev = sorted(profit_rows, key=lambda r: r["revenue_rank"])[:5]
    top5_rev_profit = sum(r["profit"] for r in top5_rev)
    top5_rev_share = 100 * sum(r["revenue"] for r in top5_rev) / total_revenue
    uplift = mix_totals["optimal_contribution"] - mix_totals["current_contribution"]
    return [
        ("Products analysed", len(profit_rows)),
        ("Total revenue", round(total_revenue)),
        ("Total contribution (after returns and handling)", round(total_contribution)),
        ("Overhead allocated (activity-based)", round(total_overhead)),
        ("Total profit today", round(total_profit)),
        ("", ""),
        ("Loss-making products (after overhead)", len(losers)),
        ("Loss of those products combined", round(sum(r["profit"] for r in losers))),
        ("'Busy fool' products (top-quarter revenue, bottom-half profit)", len(traps)),
        ("Top-5 revenue products: share of revenue (%)", round(top5_rev_share, 1)),
        ("Top-5 revenue products: profit they actually earn", round(top5_rev_profit)),
        ("", ""),
        ("Space capacity (current usage, space units)", round(mix_totals["capacity"])),
        ("Contribution with today's mix", round(mix_totals["current_contribution"])),
        ("Contribution with the optimal mix", round(mix_totals["optimal_contribution"])),
        ("Profit uplift from re-mixing (same space, same overhead)", round(uplift)),
        ("Uplift as % of today's profit", round(100 * uplift / total_profit, 1) if total_profit > 0 else "n/a"),
        ("", ""),
        ("Assumption: labour rate per hour", a.labour_rate),
        ("Assumption: share of returned units resold", a.salvage),
        ("Assumption: overhead as % of revenue", a.overhead_pct),
        ("Assumption: minimum volume kept for profitable products", a.min_share),
    ]


def autosize_columns(ws) -> None:
    for col_cells in ws.columns:
        length = max((len(str(c.value)) for c in col_cells if c.value is not None), default=10)
        ws.column_dimensions[get_column_letter(col_cells[0].column)].width = min(length + 2, 70)


def write_sheet(ws, fieldnames: list[str], rows: list[dict]) -> None:
    ws.append(fieldnames)
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")
    for row in rows:
        ws.append([row.get(f, "") for f in fieldnames])
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(fieldnames))}{len(rows) + 1}"
    autosize_columns(ws)


def highlight_rows(ws, fieldnames: list[str], column: str, predicate, fill) -> None:
    col = fieldnames.index(column)
    for row_cells in ws.iter_rows(min_row=2, max_row=ws.max_row):
        if predicate(row_cells[col].value):
            for cell in row_cells:
                cell.fill = fill


def build_workbook(input_rows, summary, profit_rows, mix_rows) -> Workbook:
    wb = Workbook()

    ws_input = wb.active
    ws_input.title = "Input Data"
    write_sheet(ws_input, CSV_FIELDS, input_rows)

    ws_sum = wb.create_sheet("Summary")
    ws_sum.append(["Metric", "Value"])
    for cell in ws_sum[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
    for label, value in summary:
        ws_sum.append([label, value])
    for row in ws_sum.iter_rows(min_row=2, min_col=2, max_col=2):
        for cell in row:
            if isinstance(cell.value, (int, float)) and abs(cell.value) >= 1000:
                cell.number_format = "#,##0"
    ws_sum.column_dimensions["A"].width = 66
    ws_sum.column_dimensions["B"].width = 18

    ws_profit = wb.create_sheet("Product Profitability")
    write_sheet(ws_profit, PROFIT_FIELDS, profit_rows)
    highlight_rows(ws_profit, PROFIT_FIELDS, "verdict", lambda v: str(v).startswith("Loss-maker"), RISK_FILL)
    highlight_rows(ws_profit, PROFIT_FIELDS, "verdict", lambda v: str(v).startswith("Busy fool"), WARN_FILL)
    highlight_rows(ws_profit, PROFIT_FIELDS, "verdict", lambda v: str(v).startswith("Star"), GOOD_FILL)

    ws_mix = wb.create_sheet("Mix Optimization")
    write_sheet(ws_mix, MIX_FIELDS, mix_rows)
    highlight_rows(ws_mix, MIX_FIELDS, "action", lambda v: str(v).startswith("Grow"), GOOD_FILL)
    highlight_rows(ws_mix, MIX_FIELDS, "action", lambda v: str(v).startswith(("Drop", "Shrink")), RISK_FILL)

    return wb


def main() -> None:
    parser = argparse.ArgumentParser(description="Product profitability, break-even and mix optimization; write results to Excel.")
    parser.add_argument("--input", type=str, default=VALIDATED_DATA_PATH, help="Path to the validated CSV")
    parser.add_argument("--output", type=str, default=OUTPUT_WORKBOOK_PATH, help="Path to write the Excel workbook to")
    parser.add_argument("--labour-rate-per-hour", type=float, default=22.0, help="Fully loaded warehouse labour cost per hour (default: 22)")
    parser.add_argument("--salvage-rate", type=float, default=0.5, help="Share of a returned unit's cost that is recovered by reselling (default: 0.5)")
    parser.add_argument("--overhead-pct", type=float, default=0.15, help="Overhead pool as a share of total revenue (default: 0.15)")
    parser.add_argument("--handling-pool-share", type=float, default=0.40, help="Share of overhead driven by handling minutes (default: 0.40)")
    parser.add_argument("--space-pool-share", type=float, default=0.30, help="Share of overhead driven by space used (default: 0.30)")
    parser.add_argument("--min-share", type=float, default=0.30, help="Minimum share of today's volume kept for profitable products (default: 0.30)")
    parser.add_argument("--capacity-pct", type=float, default=1.0, help="Space capacity as a share of current usage (default: 1.0)")
    args = parser.parse_args()

    a = Assumptions(args)
    products = read_products(args.input)
    with open(args.input, newline="", encoding="utf-8") as f:
        input_rows = list(csv.DictReader(f))

    profit_rows = build_profitability(products, a)
    mix_rows, mix_totals = optimize_mix(products, profit_rows, a)
    summary = build_summary(profit_rows, mix_totals, a)

    wb = build_workbook(input_rows, summary, profit_rows, mix_rows)
    os.makedirs(os.path.dirname(args.output) or ".", exist_ok=True)
    wb.save(args.output)

    losers = sum(1 for r in profit_rows if r["profit"] < 0)
    uplift = mix_totals["optimal_contribution"] - mix_totals["current_contribution"]
    print(f"Analysed {len(products)} products -> {args.output}")
    print(f"{losers} product(s) lose money after overhead; re-mixing adds {uplift:,.0f} of contribution in the same space.")


if __name__ == "__main__":
    main()
