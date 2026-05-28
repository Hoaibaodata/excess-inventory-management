# Excess Inventory Management — Tech Ideas

## Aging buckets (industry-standard)
| Bucket | Months of forward cover | Action |
|---|---|---|
| In-line | < 6 | Normal — no action |
| Slow-moving | 6 - 12 | Monitor, consider promo |
| Excess | 12 - 24 | Active mitigation needed |
| Obsolete | > 24 OR zero forward demand | Dispose / liquidate |

## Disposal decision tree
```
Has substitute opportunity in cross-BOM? → Use as substitute
  ↓ No
Salvage value > holding cost + destruction cost? → Liquidate
  ↓ No
Holding cost > destruction cost? → Destroy
  ↓ No
Hold + monitor (rare — usually one of above applies)
```

## Cross-BOM substitution — graph approach
Use `networkx`:
- Nodes: SKU + Model (BOM positions)
- Edges: SKU → Model if SKU spec ≥ Model requirement
- Excess SKU = has node in graph but not currently used
- For each excess SKU, find models that COULD use it → recommend BOM swap

Constraint: switching cost (production line setup) must be < savings.

## Multi-factory transfer LP

```
Decision variable: transfer[i, j, k] = qty of SKU i moved from factory j to factory k
Objective: minimize sum(transfer_cost[i, j, k] * transfer[i, j, k])
Constraints:
  - Sum of transfers out of factory j ≤ excess[i, j]
  - Sum of transfers into factory k ≤ shortage[i, k]
  - Transfer time + LT ≤ shortage window
```

## Insight from MRP-INSIGHTS
Friend mentions: "Có hàng excess là demand chậm, phải cả năm mới xử lý xong lô hàng này". Translation: even AFTER classifying excess, **takes 12 months to consume**. This means:
- Mitigation must START 6 months before flag
- Lagging metric — but predictable if forecast is good

## Visualization patterns
- **Aging waterfall**: % SKU in each bucket over time
- **Pareto chart**: top 20 excess SKU by value
- **Substitution opportunity matrix**: SKU × Model possibilities

## Recruiter angle (insight)
> "Excess inventory typically 10-15% of total value at manufacturing plants. A 5% reduction = millions of $$ unlocked working capital. CFO-level impact metric — perfect for senior planner role narrative."
