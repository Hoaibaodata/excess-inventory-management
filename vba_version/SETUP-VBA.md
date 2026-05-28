# Excess Inventory Management — VBA Setup

## Bước 1 — Generate starter
```powershell
cd "D:\HOC_TAP\excess-inventory-management\vba_version"
python generate_starter_xlsx.py
```

## Bước 2 — Save As .xlsm
`ExcessInventory.xlsx` → Save As → `.xlsm` → `ExcessInventory.xlsm`

## Bước 3 — Import 5 modules
Alt+F11 → Import 5 .bas: M0, M1, M2, M3, M4, M5

## Bước 4 — Tạo 6 nút trên Dashboard

| Caption | Macro |
|---|---|
| 🚀 **Run Full Analysis** | `Action_RunFullAnalysis` |
| 📥 Generate Sample | `Action_GenerateSample` |
| 📊 Classify Aging | `Action_ClassifyAging` |
| 🔄 Find Substitutions | `Action_FindSubstitutions` |
| ♻️ Compute Disposal | `Action_ComputeDisposal` |
| 🗑️ Reset Outputs | `Action_ResetOutputs` |

## Bước 5 — Chạy thử

Bấm **Run Full Analysis** → expect:
- 150 items classified vào 4 buckets (Aging_Output)
- Top 50 substitution opportunities (Substitution_Opps)
- Disposal recommendations cho ~50 items excess/obsolete

## UDFs Available

```excel
=ClassifyAging(forward_cover_months, is_in_bom, zero_recent_demand)
=RecommendDisposal(inventory_value, on_hand_qty, has_substitution)
```

## Logic giống Python version

- Aging thresholds: <6m / 6-12m / 12-24m / >24m
- Substitution: match ≥2 of 3 specs (material, size, tolerance)
- Disposal decision tree: substitute > liquidate (if salvage > destruction) > destroy (if hold > destruction) > hold-and-monitor

## Patterns demonstrated

| Module | VBA pattern |
|---|---|
| M1 | UDF + dictionary lookup + COUNTIF/SUMIFS aggregation |
| M2 | Nested dictionary (specs), pairwise comparison, similarity score |
| M3 | UDF (recommendation) + decision tree implementation |
| M4 | Multi-sheet sample data generation |
| M5 | Action router with ScreenUpdating optimization |
