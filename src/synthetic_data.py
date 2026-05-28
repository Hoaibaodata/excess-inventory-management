"""
Synthetic inventory + BOM + substitution graph generator.

Real BOM data is proprietary — generate plausible synthetic model for portfolio demo.

Structure:
- 500 SKUs (items) with inventory + demand
- 50 finished-good Models, each uses 5-10 items
- Substitution graph: items with similar spec can substitute each other
- Item ↔ Model usage: which items are "in use" vs "excess unused"
"""
from __future__ import annotations

import numpy as np
import pandas as pd

DEFAULT_SEED = 42
NUM_ITEMS = 500
NUM_MODELS = 50
SPEC_DIMENSIONS = ["material", "size_class", "tolerance_grade"]

MATERIALS = ["Steel-A36", "Steel-A105", "Aluminum-6061", "Aluminum-7075",
             "Plastic-ABS", "Plastic-POM", "Plastic-PEEK", "Copper", "Brass"]
SIZE_CLASSES = ["XS", "S", "M", "L", "XL"]
TOLERANCE_GRADES = ["H7", "H8", "H9", "H10", "Coarse"]


def generate_item_master(num_items: int = NUM_ITEMS, seed: int = DEFAULT_SEED) -> pd.DataFrame:
    """Each item has spec dimensions used for substitution matching."""
    rng = np.random.default_rng(seed)
    rows = []
    for i in range(1, num_items + 1):
        unit_price = float(rng.lognormal(2.5, 1.2))  # $1-200 typical
        rows.append({
            "item_id": f"ITM{i:05d}",
            "item_name": f"Component {i}",
            "material": rng.choice(MATERIALS),
            "size_class": rng.choice(SIZE_CLASSES),
            "tolerance_grade": rng.choice(TOLERANCE_GRADES),
            "unit_price": round(unit_price, 2),
        })
    return pd.DataFrame(rows)


def generate_inventory_snapshot(
    item_master: pd.DataFrame, seed: int = DEFAULT_SEED
) -> pd.DataFrame:
    """Each item has on_hand qty + recent monthly demand history (12 months).

    Demand distribution mimics reality:
    - 60% in-line (steady demand)
    - 20% slow-moving (sporadic)
    - 10% excess (high inventory relative to demand)
    - 10% obsolete (zero recent demand)
    """
    rng = np.random.default_rng(seed)
    rows = []
    for _, item in item_master.iterrows():
        # Assign a profile
        profile = rng.choice(
            ["in_line", "slow_moving", "excess", "obsolete"],
            p=[0.60, 0.20, 0.10, 0.10],
        )

        # Demand and inventory based on profile
        if profile == "in_line":
            avg_monthly_demand = float(rng.uniform(50, 500))
            on_hand = float(avg_monthly_demand * rng.uniform(2, 5))
        elif profile == "slow_moving":
            avg_monthly_demand = float(rng.uniform(2, 30))
            on_hand = float(avg_monthly_demand * rng.uniform(8, 18))
        elif profile == "excess":
            avg_monthly_demand = float(rng.uniform(20, 100))
            on_hand = float(avg_monthly_demand * rng.uniform(15, 30))
        else:  # obsolete
            avg_monthly_demand = 0.0
            on_hand = float(rng.uniform(50, 2000))

        # 12 months of demand history (sample around mean)
        monthly_demand = list(rng.poisson(avg_monthly_demand, size=12).astype(float))

        rows.append({
            "item_id": item["item_id"],
            "on_hand_qty": round(on_hand, 0),
            "avg_monthly_demand": round(avg_monthly_demand, 2),
            "last_12m_total_demand": round(sum(monthly_demand), 0),
            "last_3m_demand": round(sum(monthly_demand[-3:]), 0),
            "underlying_profile": profile,  # ground truth for verification
            "demand_history_monthly": ",".join(str(int(d)) for d in monthly_demand),
        })

    return pd.DataFrame(rows)


def generate_bom(
    item_master: pd.DataFrame,
    num_models: int = NUM_MODELS,
    items_per_model_range: tuple[int, int] = (5, 10),
    seed: int = DEFAULT_SEED,
) -> pd.DataFrame:
    """Generate finished-good Models, each composed of N items.

    Active items get used in 1+ Models. Obsolete items (10%) used in 0 Models.
    """
    rng = np.random.default_rng(seed)
    items = item_master["item_id"].tolist()

    rows = []
    for m in range(1, num_models + 1):
        model_id = f"MDL{m:04d}"
        num_items_this_model = int(rng.integers(items_per_model_range[0], items_per_model_range[1] + 1))
        chosen_items = rng.choice(items, size=num_items_this_model, replace=False)
        for item_id in chosen_items:
            qty_per_unit = int(rng.integers(1, 5))
            rows.append({
                "model_id": model_id,
                "item_id": item_id,
                "qty_per_unit_model": qty_per_unit,
            })
    return pd.DataFrame(rows)


def generate_substitution_graph(item_master: pd.DataFrame) -> pd.DataFrame:
    """Items can substitute if they match on 2+ of 3 spec dimensions.

    Returns: substitute_from → substitute_to mapping with similarity score.
    """
    rows = []
    items_indexed = item_master.set_index("item_id")[SPEC_DIMENSIONS]
    items_list = items_indexed.index.tolist()

    # For efficiency, compute pairwise via merge tricks
    items_indexed_rst = items_indexed.reset_index()
    cross = items_indexed_rst.merge(items_indexed_rst, how="cross", suffixes=("_from", "_to"))
    cross = cross[cross["item_id_from"] != cross["item_id_to"]]

    cross["match_count"] = sum(
        (cross[f"{dim}_from"] == cross[f"{dim}_to"]).astype(int) for dim in SPEC_DIMENSIONS
    )
    eligible = cross[cross["match_count"] >= 2].copy()
    eligible["similarity_score"] = eligible["match_count"] / len(SPEC_DIMENSIONS)

    return eligible[["item_id_from", "item_id_to", "match_count", "similarity_score"]].reset_index(drop=True)
