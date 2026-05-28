# Excess Inventory Management — Roadmap

## Phase 1: Aging classification
- For each SKU: forward demand months = on_hand / avg_monthly_demand
- Classify: In-line (<6 months) / Slow-moving (6-12) / Excess (12-24) / Obsolete (>24 or zero demand)
- Track over time (rolling categorization)

## Phase 2: Disposal economics
- For each excess/obsolete SKU:
  - Holding cost forward N months
  - Salvage value (% of book value)
  - Destruction cost
  - Compare: hold vs destroy vs liquidate

## Phase 3: Cross-BOM substitution engine
- Build substitution graph: SKU A can replace SKU B in model X if specs match
- Identify excess SKU with viable substitution
- Recommend: switch BOM in next production cycle

## Phase 4: Transfer optimization
- Multi-factory setup
- Identify factory with shortage of SKU that another factory has in excess
- Linear programming: minimize total transfer cost subject to demand coverage

## Phase 5: Dashboard
- Excess summary by category, by factory, by year (aging trend)
- Disposal recommendations queue
- Substitution opportunities table
- Transfer optimization output
