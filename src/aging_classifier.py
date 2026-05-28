"""
Aging classification engine.

Buckets:
- In-line:     < 6 months forward cover, active demand
- Slow-moving: 6-12 months forward cover
- Excess:      12-24 months forward cover OR ratio_excess > threshold
- Obsolete:    > 24 months forward cover OR zero demand in last 3 months
"""
from __future__ import annotations

import numpy as np
import pandas as pd

AGING_BUCKETS = ["In-line", "Slow-moving", "Excess", "Obsolete"]

THRESHOLDS_MONTHS = {
    "in_line_max": 6,
    "slow_moving_max": 12,
    "excess_max": 24,
}


def classify_aging(
    inventory_df: pd.DataFrame,
    bom_df: pd.DataFrame,
) -> pd.DataFrame:
    """Classify each item into 1 of 4 aging buckets.

    Logic:
    - Calculate forward_cover_months = on_hand / avg_monthly_demand
    - Check if item is used in any active model (BOM coverage)
    - Apply thresholds
    """
    items_in_bom = bom_df["item_id"].unique()
    is_in_bom_lookup = pd.Series(True, index=items_in_bom)

    result = inventory_df.copy()
    result["is_in_active_bom"] = result["item_id"].map(is_in_bom_lookup).fillna(False)

    # Forward cover months
    result["forward_cover_months"] = np.where(
        result["avg_monthly_demand"] > 0,
        result["on_hand_qty"] / result["avg_monthly_demand"],
        np.inf,
    )

    # Zero recent demand flag
    result["zero_recent_demand"] = result["last_3m_demand"] == 0

    # Classification
    conditions = [
        # Obsolete: zero demand last 3m AND not used in BOM, OR forward cover > 24m
        (result["zero_recent_demand"] & ~result["is_in_active_bom"])
        | (result["forward_cover_months"] > THRESHOLDS_MONTHS["excess_max"]),
        # Excess: 12-24 months forward cover
        (result["forward_cover_months"] > THRESHOLDS_MONTHS["slow_moving_max"])
        & (result["forward_cover_months"] <= THRESHOLDS_MONTHS["excess_max"]),
        # Slow-moving: 6-12 months
        (result["forward_cover_months"] > THRESHOLDS_MONTHS["in_line_max"])
        & (result["forward_cover_months"] <= THRESHOLDS_MONTHS["slow_moving_max"]),
        # In-line: < 6 months
        result["forward_cover_months"] <= THRESHOLDS_MONTHS["in_line_max"],
    ]
    choices = ["Obsolete", "Excess", "Slow-moving", "In-line"]

    result["aging_bucket"] = np.select(conditions, choices, default="In-line")

    return result


def build_aging_summary(classified_df: pd.DataFrame, item_master: pd.DataFrame) -> pd.DataFrame:
    """Aggregate per bucket: count, % of items, total inventory value."""
    enriched = classified_df.merge(
        item_master[["item_id", "unit_price"]], on="item_id", how="left"
    )
    enriched["inventory_value"] = enriched["on_hand_qty"] * enriched["unit_price"]

    summary = (
        enriched.groupby("aging_bucket")
        .agg(
            item_count=("item_id", "count"),
            total_inventory_value=("inventory_value", "sum"),
            avg_forward_cover_months=("forward_cover_months", "mean"),
        )
        .reset_index()
    )
    summary["pct_of_items"] = summary["item_count"] / summary["item_count"].sum()
    summary["pct_of_value"] = summary["total_inventory_value"] / summary["total_inventory_value"].sum()
    summary["avg_forward_cover_months"] = summary["avg_forward_cover_months"].replace([np.inf], 999).round(1)
    summary["bucket_order"] = summary["aging_bucket"].map(
        {"In-line": 1, "Slow-moving": 2, "Excess": 3, "Obsolete": 4}
    )
    return summary.sort_values("bucket_order").drop(columns="bucket_order")
