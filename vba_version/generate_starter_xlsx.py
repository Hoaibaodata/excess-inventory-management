"""Generate ExcessInventory.xlsx starter."""
from __future__ import annotations
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

HEADER_FONT = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
HEADER_FILL = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
TITLE_FONT = Font(name="Segoe UI", size=18, bold=True, color="1F4E79")


def write_headers(ws, headers):
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 22


def main():
    wb = Workbook()
    wb.remove(wb.active)

    ws_d = wb.create_sheet("Dashboard")
    ws_d["A1"] = "Excess Inventory Management — Dashboard"
    ws_d["A1"].font = TITLE_FONT
    ws_d.merge_cells("A1:H1")
    workflow = [
        "",
        "Workflow:",
        "  BƯỚC 1: Generate Sample (150 items, 20 models, BOM)",
        "  BƯỚC 2: Classify Aging (In-line / Slow-moving / Excess / Obsolete)",
        "  BƯỚC 3: Find Substitution Opportunities (>= 2/3 spec match)",
        "  BƯỚC 4: Compute Disposal Recommendations (SUBSTITUTE / LIQUIDATE / DESTROY / HOLD)",
        "",
        "Hoặc bấm 'Run Full Analysis' để chạy hết.",
    ]
    for i, line in enumerate(workflow, start=3):
        ws_d.cell(row=i, column=1, value=line).font = Font(name="Segoe UI", size=11, bold=(i in (4, 9)))
        ws_d.merge_cells(start_row=i, start_column=1, end_row=i, end_column=8)
    ws_d.column_dimensions["A"].width = 80

    ws_i = wb.create_sheet("Item_Master")
    write_headers(ws_i, ["item_id", "item_name", "material", "size_class", "tolerance_grade", "unit_price"])

    ws_inv = wb.create_sheet("Inventory")
    write_headers(ws_inv, ["item_id", "on_hand_qty", "avg_monthly_demand", "last_12m_total_demand", "last_3m_demand", "underlying_profile"])

    ws_b = wb.create_sheet("BOM")
    write_headers(ws_b, ["model_id", "item_id", "qty_per_unit_model"])

    ws_a = wb.create_sheet("Aging_Output")
    write_headers(ws_a, [
        "item_id", "on_hand_qty", "avg_monthly_demand", "last_3m_demand",
        "forward_cover_months", "is_in_active_bom", "zero_recent_demand",
        "unit_price", "inventory_value", "aging_bucket",
    ])

    ws_s = wb.create_sheet("Substitution_Opps")
    write_headers(ws_s, [
        "excess_item_id", "aging_bucket", "excess_on_hand",
        "candidate_model_id", "original_item_id", "similarity_score",
        "excess_unit_price", "potential_value_consumed",
    ])

    ws_disp = wb.create_sheet("Disposal")
    write_headers(ws_disp, [
        "item_id", "aging_bucket", "on_hand_qty", "inventory_value",
        "annual_holding_cost", "destruction_total_cost", "salvage_value",
        "has_substitution", "recommendation",
    ])

    ws_log = wb.create_sheet("Log")
    write_headers(ws_log, ["Timestamp", "Level", "Source", "Message"])

    out = Path(__file__).resolve().parent / "ExcessInventory.xlsx"
    wb.save(out)
    print(f"[OK] Tao xong: {out}")
    print("Buoc tiep theo: Save As .xlsm > Import 5 .bas > add 6 buttons trong Dashboard.")


if __name__ == "__main__":
    main()
