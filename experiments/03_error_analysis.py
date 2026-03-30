"""
HausaCS — Experiment 3: Error Analysis
Loads the best model's predictions on the code-switched test set
and categorises errors into the failure modes described in the paper.

Usage:
    python 03_error_analysis.py \
        --model_dir results/sent_prefix_pred_prefix_XLM-R_seed42/ \
        --output_dir results/
"""

import argparse
import json
import re
from pathlib import Path
from collections import Counter, defaultdict
from typing import Optional

import numpy as np
import torch
from sklearn.metrics import classification_report
from transformers import pipeline

from 00_data_utils import (
    build_dataset_dict, filter_for_task, filter_code_switched,
    SENT_LABELS, LID_LABELS
)

RESULTS_DIR = Path(__file__).parent.parent / "results"

# ── Hausa seed vocabulary for pattern detection ───────────────────────────────
HAUSA_NEGATION     = re.compile(r'\bba\b', re.IGNORECASE)
HAUSA_WORDS_COMMON = {
    "ina", "na", "wannan", "kuma", "amma", "kai", "sannu", "gode",
    "mummunar", "kyakkyawa", "banza", "wahala", "tafi", "zo", "yi",
    "shi", "ita", "mu", "su", "wallahi", "insha", "alhamdulillah",
    "mai", "da", "don", "dan", "kasuwa", "gida", "fimu", "mota",
    "saboda", "ko", "ai", "wancan", "ruwa", "abinci", "makaranta",
}
ENGLISH_NEG = re.compile(r"\b(not|no|never|neither|nor|n't|cannot|won't|isn't|aren't|wasn't|weren't)\b",
                          re.IGNORECASE)

INTRAWORD_PATTERN = re.compile(
    r"\b[a-z]+(in|awa|sa|wa|shi|ta|na)\b", re.IGNORECASE
)

SARCASM_CUES = re.compile(
    r"\b(yeah|sure|right|obviously|clearly|of course|as if|lol|smh)\b",
    re.IGNORECASE
)


def detect_error_type(text: str, true_label: str, pred_label: str) -> str:
    """
    Heuristically categorise a misclassified example into one of the
    error types discussed in the paper.
    """
    text_lower = text.lower()
    tokens = text_lower.split()

    # 1. Intra-word code-switching
    if INTRAWORD_PATTERN.search(text):
        hausa_like = [t for t in tokens if INTRAWORD_PATTERN.match(t)]
        if hausa_like:
            return "intra_word_code_switch"

    # 2. Cross-lingual negation (Hausa Ba...ba wrapping English)
    if HAUSA_NEGATION.findall(text_lower) and any(w in text_lower for w in ENGLISH_NEG.findall(text)):
        return "cross_lingual_negation"
    ba_matches = [m.start() for m in re.finditer(r'\bba\b', text_lower)]
    if len(ba_matches) >= 2:
        return "cross_lingual_negation"

    # 3. Sarcasm
    if SARCASM_CUES.search(text):
        return "sarcasm"

    # 4. Mixed sentiment in one sentence
    has_pos = any(w in text_lower for w in ["love", "great", "kyakkyawa", "gode", "amazing"])
    has_neg = any(w in text_lower for w in ["bad", "mummunar", "hate", "terrible", "banza"])
    if has_pos and has_neg:
        return "mixed_sentiment_leakage"

    # 5. Dialectal variation (detected by unusual Hausa forms)
    DIALECT_FORMS = {"kwano", "kwano", "dogo", "gaskiya", "toh", "to"}
    if any(w in text_lower for w in DIALECT_FORMS):
        return "dialectal_variation"

    # 6. Idiomatic expression
    IDIOMS = ["ba ni gida", "yi masa", "yi masa wawa", "gidan yari"]
    if any(idiom in text_lower for idiom in IDIOMS):
        return "idiomatic_expression"

    return "other"


def run_error_analysis(
    model_dir: str,
    output_dir: Path = RESULTS_DIR,
    task: str = "sent",
    prefix: bool = True,
):
    print(f"Loading model: {model_dir}")
    raw_ds = build_dataset_dict()

    if prefix:
        from 00_data_utils import add_lid_prefix
        raw_ds = add_lid_prefix(raw_ds, lid_key="lid_label")  # use gold for analysis clarity

    sent_ds = filter_for_task(raw_ds, task)
    cs_ds   = filter_code_switched(sent_ds)
    test_cs = cs_ds["test"]

    clf = pipeline(
        "text-classification",
        model=model_dir,
        tokenizer=model_dir,
        device=0 if torch.cuda.is_available() else -1,
        batch_size=32,
    )

    label_map = {f"LABEL_{i}": lbl for i, lbl in enumerate(SENT_LABELS)}

    # ── Predict ───────────────────────────────────────────────────────────────
    texts  = test_cs["text"]
    labels = test_cs["label"]
    preds_raw = clf(texts, truncation=True, max_length=128)
    preds = [SENT_LABELS.index(label_map[p["label"]]) for p in preds_raw]

    # ── Classification report ─────────────────────────────────────────────────
    print("\nCode-Switched Test Set — Classification Report:")
    print(classification_report(labels, preds, target_names=SENT_LABELS, zero_division=0))

    # ── Error analysis ────────────────────────────────────────────────────────
    errors = []
    for text, true_int, pred_int in zip(texts, labels, preds):
        if true_int != pred_int:
            true_lbl = SENT_LABELS[true_int]
            pred_lbl = SENT_LABELS[pred_int]
            etype = detect_error_type(text, true_lbl, pred_lbl)
            errors.append({
                "text":       text,
                "true_label": true_lbl,
                "pred_label": pred_lbl,
                "error_type": etype,
            })

    total_errors = len(errors)
    print(f"\nTotal errors: {total_errors} / {len(texts)} "
          f"({total_errors/len(texts)*100:.1f}%)")

    # Count by type
    type_counts = Counter(e["error_type"] for e in errors)
    print("\nError breakdown:")
    print(f"{'Error type':<35} {'Count':>7} {'%':>8}")
    print("-"*52)
    for etype, count in type_counts.most_common():
        pct = count / total_errors * 100
        print(f"{etype:<35} {count:>7} {pct:>7.1f}%")

    # ── Save detailed errors ──────────────────────────────────────────────────
    out_errors = output_dir / "error_analysis_detailed.json"
    with open(out_errors, "w", encoding="utf-8") as f:
        json.dump({
            "total_errors": total_errors,
            "total_examples": len(texts),
            "error_rate": total_errors / len(texts),
            "type_counts": dict(type_counts),
            "errors": errors,
        }, f, indent=2, ensure_ascii=False)
    print(f"\nDetailed errors → {out_errors}")

    # ── Save summary table ────────────────────────────────────────────────────
    out_summary = output_dir / "error_analysis_summary.json"
    summary_rows = [
        {
            "error_type": etype,
            "count": count,
            "pct_of_errors": round(count / total_errors * 100, 1),
            "example": next(
                (e["text"][:80] for e in errors if e["error_type"] == etype), ""
            ),
        }
        for etype, count in type_counts.most_common()
    ]
    with open(out_summary, "w", encoding="utf-8") as f:
        json.dump(summary_rows, f, indent=2, ensure_ascii=False)
    print(f"Summary table  → {out_summary}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--model_dir",  required=True,
                        help="Path to fine-tuned sentiment model directory")
    parser.add_argument("--output_dir", default=str(RESULTS_DIR))
    parser.add_argument("--no_prefix",  action="store_true",
                        help="Skip LID prefix (use for baseline model analysis)")
    args = parser.parse_args()

    run_error_analysis(
        model_dir=args.model_dir,
        output_dir=Path(args.output_dir),
        prefix=not args.no_prefix,
    )
