"""Entry point — classify aging, find substitutions, compute disposal economics."""
from __future__ import annotations

from pathlib import Path

import pandas as pd

from src.aging_classifier import build_aging_summary, classify_aging
from src.substitution_engine import (
    compute_disposal_recommendation,
    find_substitution_opportunities,
)
from src.synthetic_data import (
    generate_bom,
    generate_inventory_snapshot,
    generate_item_master,
    generate_substitution_graph,
)


def main() -> None:
    project_root = Path(__file__).resolve().parent
    data_dir = project_root / "data"
    export_dir = project_root / "exports"
    data_dir.mkdir(parents=True, exist_ok=True)
    export_dir.mkdir(parents=True, exist_ok=True)

    print("Generating synthetic data (500 items, 50 models, BOM, inventory)...")
    item_master = generate_item_master()
    inventory = generate_inventory_snapshot(item_master)
    bom = generate_bom(item_master)
    sub_graph = generate_substitution_graph(item_master)

    item_master.to_csv(data_dir / "item_master.csv", index=False)
    inventory.to_csv(data_dir / "inventory_snapshot.csv", index=False)
    bom.to_csv(data_dir / "bom.csv", index=False)
    sub_graph.to_csv(data_dir / "substitution_graph.csv", index=False)
    print(f"  Items: {len(item_master)}, Models: {bom['model_id'].nunique()}, BOM rows: {len(bom)}")
    print(f"  Substitution graph edges: {len(sub_graph):,}")

    print("\nClassifying aging buckets...")
    classified = classify_aging(inventory, bom)
    aging_summary = build_aging_summary(classified, item_master)
    classified.to_csv(export_dir / "aging_classification.csv", index=False)
    aging_summary.to_csv(export_dir / "aging_summary.csv", index=False)
    print(f"  Saved aging_classification.csv ({len(classified)} items)")

    print("\nFinding substitution opportunities...")
    sub_opps = find_substitution_opportunities(classified, sub_graph, bom, item_master, top_n=50)
    sub_opps.to_csv(export_dir / "substitution_opportunities.csv", index=False)
    print(f"  Found {len(sub_opps)} substitution opportunities")

    print("\nComputing disposal recommendations...")
    disposal = compute_disposal_recommendation(classified, item_master, sub_opps)
    disposal.to_csv(export_dir / "disposal_recommendations.csv", index=False)
    print(f"  Disposal table: {len(disposal)} excess/obsolete items")

    # Summary
    print("\n" + "=" * 80)
    print("AGING SUMMARY")
    print("=" * 80)
    print(aging_summary.to_string(index=False))

    print("\n" + "=" * 80)
    print("DISPOSAL RECOMMENDATIONS — Action breakdown")
    print("=" * 80)
    action_counts = disposal["recommendation"].value_counts()
    print(action_counts.to_string())

    print("\n" + "=" * 80)
    print("TOP 10 SUBSTITUTION OPPORTUNITIES (by potential value consumed)")
    print("=" * 80)
    print(sub_opps.head(10)[
        [
            "excess_item_id", "aging_bucket", "excess_on_hand",
            "candidate_model_id", "original_item_id", "similarity_score",
            "potential_value_consumed",
        ]
    ].to_string(index=False))

    total_excess_value = classified[
        classified["aging_bucket"].isin(["Excess", "Obsolete"])
    ].merge(item_master[["item_id", "unit_price"]], on="item_id")
    total_excess_value["value"] = total_excess_value["on_hand_qty"] * total_excess_value["unit_price"]
    print(f"\nTotal excess + obsolete inventory value: ${total_excess_value['value'].sum():,.0f}")
    print(f"Potential value via substitution: ${sub_opps['potential_value_consumed'].sum():,.0f}")
    print("=" * 80)


if __name__ == "__main__":
    main()
