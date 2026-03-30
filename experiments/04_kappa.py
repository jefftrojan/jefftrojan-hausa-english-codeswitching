"""
HausaCS — Inter-Annotator Agreement Calculator
Computes Cohen's κ for language ID and sentiment from the annotation spreadsheet.

Usage:
    python 04_kappa.py --xlsx path/to/HausaCS_annotation_template.xlsx

Reads IAA overlap rows (IDs 1–400, marked Y in column L) from the
'📝 Annotate' sheet and computes pairwise κ for each annotator pair.
"""

import argparse
from pathlib import Path
from collections import defaultdict
from itertools import combinations

import numpy as np
import openpyxl
from sklearn.metrics import cohen_kappa_score


def load_iaa_rows(xlsx_path: str) -> dict:
    """
    Load all rows with IAA Overlap = 'Y' from the annotation workbook.
    Returns a dict: {sentence_id: {'lid': {annotator: label}, 'sent': {annotator: label}}}
    """
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb["📝 Annotate"]

    records = defaultdict(lambda: {"lid": {}, "sent": {}})

    for row in ws.iter_rows(min_row=2, values_only=True):
        sid, text, platform, lid, hausa_tok, eng_tok, amb_tok, sent, ann, conf, notes, iaa = row[:12]
        if iaa == "Y" and sid is not None and ann:
            if lid:
                records[sid]["lid"][ann]  = lid
            if sent:
                records[sid]["sent"][ann] = sent

    return dict(records)


def compute_kappa(records: dict, field: str) -> dict:
    """
    Compute Cohen's κ for a given field ('lid' or 'sent') for all annotator pairs
    that have labelled the same sentences.
    """
    # Collect per-annotator labels keyed by sentence ID
    by_annotator = defaultdict(dict)
    for sid, data in records.items():
        for ann, label in data[field].items():
            by_annotator[ann][sid] = label

    annotators = sorted(by_annotator.keys())
    results    = {}

    for ann_a, ann_b in combinations(annotators, 2):
        shared_ids = sorted(
            set(by_annotator[ann_a]) & set(by_annotator[ann_b])
        )
        if len(shared_ids) < 10:
            print(f"  ⚠️  Only {len(shared_ids)} shared {field} rows for "
                  f"{ann_a} vs {ann_b} — skipping")
            continue

        labels_a = [by_annotator[ann_a][sid] for sid in shared_ids]
        labels_b = [by_annotator[ann_b][sid] for sid in shared_ids]

        kappa = cohen_kappa_score(labels_a, labels_b)
        pair  = f"{ann_a} vs {ann_b}"
        results[pair] = {
            "kappa": round(kappa, 4),
            "n":     len(shared_ids),
        }
        print(f"  {pair}: κ = {kappa:.4f}  (n={len(shared_ids)})")

    return results


def interpret(kappa: float, task: str) -> str:
    thresholds = {
        "lid":  [(0.75, "✅ Meets LID target"), (0.61, "⚠️ Substantial — review guidelines"),
                  (0.00, "❌ Below target — revise guidelines")],
        "sent": [(0.65, "✅ Meets Sentiment target"), (0.41, "⚠️ Moderate — review guidelines"),
                  (0.00, "❌ Below target — revise guidelines")],
    }
    for threshold, label in thresholds[task]:
        if kappa >= threshold:
            return label
    return "❌ No agreement"


def main(xlsx_path: str):
    print(f"\nLoading: {xlsx_path}")
    records = load_iaa_rows(xlsx_path)
    print(f"Found {len(records)} IAA overlap sentences.\n")

    all_results = {}

    for field in ["lid", "sent"]:
        task_label = "Language Identification" if field == "lid" else "Sentiment"
        print(f"── {task_label} (κ) ──────────────────────")
        kappa_results = compute_kappa(records, field)

        if kappa_results:
            mean_kappa = np.mean([v["kappa"] for v in kappa_results.values()])
            print(f"  Mean κ = {mean_kappa:.4f}  →  {interpret(mean_kappa, field)}\n")
        else:
            print("  No pairs with sufficient overlap.\n")

        all_results[field] = kappa_results

    # Summary
    print("\n══ SUMMARY ══════════════════════════════")
    for field, pairs in all_results.items():
        if pairs:
            mean_k = np.mean([v["kappa"] for v in pairs.values()])
            task   = "LID" if field == "lid" else "Sentiment"
            print(f"  {task:<12}: mean κ = {mean_k:.4f}  {interpret(mean_k, field)}")
    print("═"*44)


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--xlsx", required=True,
                        help="Path to HausaCS_annotation_template.xlsx")
    args = parser.parse_args()
    main(args.xlsx)
