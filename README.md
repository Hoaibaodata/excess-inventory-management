# Excess Inventory Management

Classify inventory by aging, find cross-BOM substitution opportunities, and compute disposal economics. Reduce excess/obsolete stock that ties up working capital.

> Companion to [inventory-optimization-portfolio](https://github.com/Hoaibaodata/inventory-optimization-portfolio).

## Why this matters

Excess + obsolete inventory typically represents **10-15% of total inventory value** at manufacturing plants. A 5% reduction = millions of $ in unlocked working capital. This is a CFO-level impact metric.

From field knowledge in [inventory-optimization-portfolio/MRP-INSIGHTS](https://github.com/Hoaibaodata/inventory-optimization-portfolio/blob/main/docs/MRP-INSIGHTS-FROM-INDUSTRY.md): when customers cancel firm orders, the materials ordered for them become excess. Options:
1. **Substitute** in another model (cross-BOM swap)
2. **Destroy** (sometimes cheaper than holding cost)
3. **Liquidate** at salvage value
4. **Transfer** to another factory in the group

This tool **automates step 1-3** decision-making.

## Output (verified end-to-end on 500 synthetic items)

### Aging breakdown

```
aging_bucket   item_count  inventory_value  avg_forward_cover  pct_items  pct_value
In-line        291         $6,690,540       3.5 months         58.2%      70.3%
Slow-moving    39          $190,412         9.7 months         7.8%       2.0%
Excess         107         $1,046,768       16.8 months        21.4%      11.0%
Obsolete       63          $1,595,721       >24 months         12.6%      16.8%
```

→ 34% of items are slow-moving / excess / obsolete, representing **30% of inventory value** at risk.

### Disposal action breakdown (170 excess + obsolete items)

| Action | Count | Description |
|---|---|---|
| LIQUIDATE | 126 | Salvage value > destruction cost → sell at 10% of book |
| DESTROY | 34 | Holding cost > destruction cost → write off |
| SUBSTITUTE_IN_OTHER_MODEL | 3 | Has cross-BOM substitution opportunity |
| HOLD_AND_MONITOR | 7 | None of the above clearly wins |

### Top substitution opportunities

```
excess_item  bucket   on_hand  candidate_model  original_item  similarity  potential_value
ITM00155     Obsolete 1,050    MDL0001          ITM00217       1.000       $208,929
ITM00155     Obsolete 1,050    MDL0012          ITM00459       1.000       $208,929
ITM00155     Obsolete 1,050    MDL0047          ITM00459       1.000       $208,929
...
```

Total potential value recoverable via substitution: **$8.7M** (across 50 substitution opportunities found in graph).

## How the analysis works

### Aging classification (4 buckets)

```python
if avg_monthly_demand == 0 OR forward_cover_months > 24:
    → Obsolete
elif 12 < forward_cover_months <= 24:
    → Excess
elif 6 < forward_cover_months <= 12:
    → Slow-moving
else:
    → In-line
```

Forward cover = `on_hand / avg_monthly_demand`.

### Substitution graph

Items can substitute each other if they match on **≥ 2 of 3 spec dimensions**:
- `material` (Steel-A36, Aluminum-6061, Plastic-POM, ...)
- `size_class` (XS to XL)
- `tolerance_grade` (H7 to Coarse)

Industry-realistic: tighter tolerance can replace looser, larger can replace smaller (within size_class compatibility).

### Substitution opportunity discovery

For each Excess/Obsolete item with on_hand > 0:
1. Find items it CAN substitute (via spec graph)
2. Find Models currently using those replacement-target items (via BOM)
3. Recommend: swap excess item into that Model's BOM

This finds redirection paths that human planners often miss because BOM data is large.

### Disposal economics

```
1-year hold cost = inventory_value × 25%   (holding rate)
Destruction cost = on_hand_qty × $0.50      (per-unit destruction)
Salvage value    = inventory_value × 10%    (liquidation rate)

Decision tree:
  Has substitution? → SUBSTITUTE
  salvage > destruction? → LIQUIDATE
  hold_cost > destruction? → DESTROY
  else → HOLD_AND_MONITOR
```

Parameters in `src/substitution_engine.py:compute_disposal_recommendation()` — tunable per industry.

## Setup

```powershell
cd "D:\HOC_TAP\excess-inventory-management"
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python run_excess_analysis.py
```

Runs in ~5 seconds. No external data needed.

## Synthetic data note

`src/synthetic_data.py` generates:
- **500 items** with 9 materials × 5 size classes × 5 tolerance grades = 225 possible spec combinations
- **50 Models** each composed of 5-10 items (random BOM)
- **Substitution graph**: pairs matching ≥ 2/3 specs (~tens of thousands of pairs)
- **Inventory profile**: 60% in-line, 20% slow-moving, 10% excess, 10% obsolete (industry-typical)

Real BOM data is proprietary (very rare in Kaggle/public datasets). Synthetic with realistic structure is standard practice for portfolio.

## File structure

```
excess-inventory-management/
├── data/
│   ├── item_master.csv         (gitignored)
│   ├── inventory_snapshot.csv  (gitignored)
│   ├── bom.csv                 (gitignored)
│   └── substitution_graph.csv  (gitignored)
├── exports/
│   ├── aging_classification.csv      # full 500-item classification
│   ├── aging_summary.csv             # bucket totals
│   ├── substitution_opportunities.csv # top 50 substitution pairs
│   └── disposal_recommendations.csv  # action per excess item
├── src/
│   ├── synthetic_data.py        # item + inventory + BOM + sub graph generators
│   ├── aging_classifier.py      # 4-bucket classification
│   └── substitution_engine.py   # sub opp finder + disposal calculator
├── docs/
│   ├── ROADMAP.md
│   └── IDEAS.md
├── requirements.txt
└── run_excess_analysis.py
```

## Roadmap

See [docs/ROADMAP.md](docs/ROADMAP.md). Phase 1 (current) = single-factory classification + substitution. Phase 2+: multi-factory transfer optimization (linear programming via PuLP), interactive substitution graph visualization (networkx + plotly), trend tracking over time.

## License

MIT
