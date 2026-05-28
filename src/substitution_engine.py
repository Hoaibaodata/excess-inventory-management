"""
Substitution opportunity engine.

For each Excess/Obsolete item, find Models that COULD use it (via substitution graph)
and currently use a different (in-line) item. Recommend BOM swap to consume excess.
"""
from __future__ import annotations

import pandas as pd


def find_substitution_opportunities(
    classified_df: pd.DataFrame,
    substitution_graph: pd.DataFrame,
    bom_df: pd.DataFrame,
    item_master: pd.DataFrame,
    top_n: int = 50,
) -> pd.DataFrame:
    """For each Excess/Obsolete item, find which Models could use it as substitute.

    Returns rows: excess_item → candidate_model → currently_used_item → potential_units_consumed
    """
    # Filter Excess + Obsolete items with available stock
    excess_items = classified_df[
        classified_df["aging_bucket"].isin(["Excess", "Obsolete"])
        & (classified_df["on_hand_qty"] > 0)
    ][["item_id", "on_hand_qty", "aging_bucket"]].rename(
        columns={"item_id": "excess_item_id", "on_hand_qty": "excess_on_hand"}
    )

    # Substitution graph: excess_item → potential_replacement_targets
    # graph.item_id_from = excess; item_id_to = the item it can replace
    candidates = excess_items.merge(
        substitution_graph,
        left_on="excess_item_id",
        right_on="item_id_from",
        how="inner",
    )

    # Find models that currently use the "to" item
    models_using_to = bom_df.rename(columns={"item_id": "item_id_to", "qty_per_unit_model": "qty_per_unit"})
    candidates = candidates.merge(models_using_to, on="item_id_to", how="inner")

    # Enrich with prices
    item_prices = item_master[["item_id", "unit_price"]]
    candidates = candidates.merge(
        item_prices.rename(columns={"item_id": "excess_item_id", "unit_price": "excess_unit_price"}),
        on="excess_item_id",
        how="left",
    ).merge(
        item_prices.rename(columns={"item_id": "item_id_to", "unit_price": "original_unit_price"}),
        on="item_id_to",
        how="left",
    )

    candidates["potential_value_consumed"] = candidates["excess_on_hand"] * candidates["excess_unit_price"]
    candidates = candidates.rename(
        columns={
            "item_id_to": "original_item_id",
            "model_id": "candidate_model_id",
        }
    )

    result = candidates[
        [
            "excess_item_id",
            "aging_bucket",
            "excess_on_hand",
            "candidate_model_id",
            "original_item_id",
            "qty_per_unit",
            "similarity_score",
            "excess_unit_price",
            "original_unit_price",
            "potential_value_consumed",
        ]
    ].sort_values(["potential_value_consumed", "similarity_score"], ascending=[False, False])

    return result.head(top_n).reset_index(drop=True)


def compute_disposal_recommendation(
    classified_df: pd.DataFrame,
    item_master: pd.DataFrame,
    substitution_opps: pd.DataFrame,
    holding_rate_annual: float = 0.25,
    destruction_cost_per_unit: float = 0.50,
    salvage_rate: float = 0.10,
) -> pd.DataFrame:
    """For Excess/Obsolete items WITHOUT substitution opportunity, compute disposal economics.

    Options:
    - HOLD: continue carrying (cost = holding_rate × value)
    - DESTROY: pay destruction cost
    - LIQUIDATE: sell at salvage_rate of value
    - SUBSTITUTE: if listed in substitution_opps
    """
    items_with_subs = set(substitution_opps["excess_item_id"].unique()) if not substitution_opps.empty else set()

    excess_items = classified_df[
        classified_df["aging_bucket"].isin(["Excess", "Obsolete"])
        & (classified_df["on_hand_qty"] > 0)
    ].copy()
    excess_items = excess_items.merge(
        item_master[["item_id", "unit_price"]], on="item_id", how="left"
    )
    excess_items["inventory_value"] = excess_items["on_hand_qty"] * excess_items["unit_price"]
    excess_items["annual_holding_cost"] = excess_items["inventory_value"] * holding_rate_annual
    excess_items["destruction_total_cost"] = excess_items["on_hand_qty"] * destruction_cost_per_unit
    excess_items["salvage_value"] = excess_items["inventory_value"] * salvage_rate
    excess_items["has_substitution_opportunity"] = excess_items["item_id"].isin(items_with_subs)

    # Decision logic
    def recommend(row):
        if row["has_substitution_opportunity"]:
            return "SUBSTITUTE_IN_OTHER_MODEL"
        # Compare 1-year hold cost vs immediate actions
        if row["salvage_value"] > row["destruction_total_cost"]:
            return "LIQUIDATE"
        if row["annual_holding_cost"] > row["destruction_total_cost"]:
            return "DESTROY"
        return "HOLD_AND_MONITOR"

    excess_items["recommendation"] = excess_items.apply(recommend, axis=1)
    excess_items["estimated_savings_if_action"] = (
        excess_items["annual_holding_cost"] - excess_items["destruction_total_cost"].where(
            excess_items["recommendation"] == "DESTROY", 0
        ) - (excess_items["inventory_value"] - excess_items["salvage_value"]).where(
            excess_items["recommendation"] == "LIQUIDATE", 0
        )
    )

    return excess_items[
        [
            "item_id",
            "aging_bucket",
            "on_hand_qty",
            "inventory_value",
            "annual_holding_cost",
            "destruction_total_cost",
            "salvage_value",
            "has_substitution_opportunity",
            "recommendation",
        ]
    ].sort_values("annual_holding_cost", ascending=False).reset_index(drop=True)
