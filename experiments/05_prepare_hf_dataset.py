"""
HausaCS — Prepare HuggingFace Dataset Upload
Reads the annotation spreadsheet, filters and validates all rows,
converts to JSONL splits (train/dev/test), and uploads to HuggingFace Hub.

Usage:
    # Step 1: Convert spreadsheet → JSONL
    python 05_prepare_hf_dataset.py --xlsx HausaCS_annotation_template.xlsx --output_dir data/processed/

    # Step 2: Upload to HuggingFace (set HF_TOKEN env var first)
    python 05_prepare_hf_dataset.py --upload --repo_id YOUR_USERNAME/hausacs
"""

import argparse
import json
import os
import random
from pathlib import Path
from collections import Counter

import openpyxl


# ── Load from spreadsheet ─────────────────────────────────────────────────────
def load_annotations(xlsx_path: str) -> list[dict]:
    """Load fully-labelled rows from the annotation workbook."""
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb["📝 Annotate"]

    records = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if len(row) < 8:
            continue
        sid, text, platform, lid, hausa_tok, eng_tok, amb_tok, sent, ann, conf, notes, iaa = (
            list(row[:12]) + [None] * 12
        )[:12]

        # Must have required fields
        if not text or not lid or not sent:
            continue
        # Validate enums
        if lid  not in ("HAUSA-ONLY", "ENGLISH-ONLY", "CODE-SWITCHED"):
            continue
        if sent not in ("POSITIVE", "NEGATIVE", "NEUTRAL", "MIXED"):
            continue

        records.append({
            "id":           int(sid) if sid else len(records) + 1,
            "text":         str(text).strip(),
            "platform":     str(platform or "Unknown"),
            "lid_label":    lid,
            "hausa_tokens": [t.strip() for t in str(hausa_tok or "").split(",") if t.strip()],
            "eng_tokens":   [t.strip() for t in str(eng_tok   or "").split(",") if t.strip()],
            "amb_tokens":   [t.strip() for t in str(amb_tok   or "").split(",") if t.strip()],
            "sentiment":    sent,
            "annotator":    str(ann or ""),
            "confidence":   int(conf) if conf else 2,
            "notes":        str(notes or ""),
            "iaa_overlap":  (iaa == "Y"),
        })

    print(f"Loaded {len(records)} valid annotated rows.")
    return records


# ── Stratified split ──────────────────────────────────────────────────────────
def stratified_split(
    records: list[dict],
    train_pct: float = 0.80,
    dev_pct:   float = 0.10,
    seed: int = 42,
) -> tuple[list, list, list]:
    """
    Stratified 80/10/10 split by (lid_label, sentiment) to keep class
    distributions balanced across splits.
    """
    random.seed(seed)
    by_stratum = {}
    for r in records:
        key = (r["lid_label"], r["sentiment"])
        by_stratum.setdefault(key, []).append(r)

    train, dev, test = [], [], []
    for stratum, items in by_stratum.items():
        random.shuffle(items)
        n   = len(items)
        n_tr = max(1, round(n * train_pct))
        n_dv = max(1, round(n * dev_pct))
        train.extend(items[:n_tr])
        dev.extend(items[n_tr:n_tr + n_dv])
        test.extend(items[n_tr + n_dv:])

    random.shuffle(train)
    random.shuffle(dev)
    random.shuffle(test)
    return train, dev, test


# ── Write JSONL ───────────────────────────────────────────────────────────────
def write_jsonl(records: list[dict], path: Path):
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        for r in records:
            f.write(json.dumps(r, ensure_ascii=False) + "\n")
    print(f"  Wrote {len(records):>5} rows → {path}")


# ── Print corpus stats ────────────────────────────────────────────────────────
def print_stats(train, dev, test):
    all_data = {"train": train, "dev": dev, "test": test}
    print("\n══ CORPUS STATISTICS ════════════════════════════")
    print(f"{'Split':<8} {'Total':>7} {'HAU':>6} {'ENG':>6} {'CS':>7} {'POS':>6} {'NEG':>6} {'NEU':>6} {'MIX':>6}")
    print("-"*62)
    for split, data in all_data.items():
        n    = len(data)
        hau  = sum(1 for r in data if r["lid_label"] == "HAUSA-ONLY")
        eng  = sum(1 for r in data if r["lid_label"] == "ENGLISH-ONLY")
        cs   = sum(1 for r in data if r["lid_label"] == "CODE-SWITCHED")
        pos  = sum(1 for r in data if r["sentiment"] == "POSITIVE")
        neg  = sum(1 for r in data if r["sentiment"] == "NEGATIVE")
        neu  = sum(1 for r in data if r["sentiment"] == "NEUTRAL")
        mix  = sum(1 for r in data if r["sentiment"] == "MIXED")
        print(f"{split:<8} {n:>7} {hau:>6} {eng:>6} {cs:>7} {pos:>6} {neg:>6} {neu:>6} {mix:>6}")
    total = train + dev + test
    n    = len(total)
    hau  = sum(1 for r in total if r["lid_label"] == "HAUSA-ONLY")
    eng  = sum(1 for r in total if r["lid_label"] == "ENGLISH-ONLY")
    cs   = sum(1 for r in total if r["lid_label"] == "CODE-SWITCHED")
    pos  = sum(1 for r in total if r["sentiment"] == "POSITIVE")
    neg  = sum(1 for r in total if r["sentiment"] == "NEGATIVE")
    neu  = sum(1 for r in total if r["sentiment"] == "NEUTRAL")
    mix  = sum(1 for r in total if r["sentiment"] == "MIXED")
    print("-"*62)
    print(f"{'TOTAL':<8} {n:>7} {hau:>6} {eng:>6} {cs:>7} {pos:>6} {neg:>6} {neu:>6} {mix:>6}")
    print("═"*62)


# ── HuggingFace upload ────────────────────────────────────────────────────────
def upload_to_hf(data_dir: Path, repo_id: str):
    from huggingface_hub import HfApi
    token = os.environ.get("HF_TOKEN")
    assert token, "Set HF_TOKEN environment variable before uploading."
    api = HfApi(token=token)

    # Create repo if it doesn't exist
    api.create_repo(repo_id=repo_id, repo_type="dataset", exist_ok=True)

    # Upload all JSONL files
    for f in data_dir.glob("*.jsonl"):
        api.upload_file(
            path_or_fileobj=str(f),
            path_in_repo=f"data/{f.name}",
            repo_id=repo_id,
            repo_type="dataset",
        )
        print(f"Uploaded: {f.name}")

    # Upload README if present
    readme = data_dir.parent / "README.md"
    if readme.exists():
        api.upload_file(
            path_or_fileobj=str(readme),
            path_in_repo="README.md",
            repo_id=repo_id,
            repo_type="dataset",
        )
        print("Uploaded: README.md")

    print(f"\n✅  Dataset available at: https://huggingface.co/datasets/{repo_id}")


# ── Entry point ───────────────────────────────────────────────────────────────
def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--xlsx",       default="HausaCS_annotation_template.xlsx")
    parser.add_argument("--output_dir", default="data/processed")
    parser.add_argument("--upload",     action="store_true")
    parser.add_argument("--repo_id",    default="YOUR_USERNAME/hausacs",
                        help="HuggingFace dataset repo ID (username/dataset-name)")
    args = parser.parse_args()

    out_dir = Path(args.output_dir)

    if not args.upload:
        records = load_annotations(args.xlsx)
        train, dev, test = stratified_split(records)
        print_stats(train, dev, test)

        for split, data in [("train", train), ("dev", dev), ("test", test)]:
            write_jsonl(data, out_dir / f"{split}.jsonl")

        print(f"\n✅  JSONL splits written to {out_dir}/")
        print("    Next step: python 05_prepare_hf_dataset.py --upload --repo_id <your-username>/hausacs")
    else:
        upload_to_hf(out_dir, args.repo_id)


if __name__ == "__main__":
    main()
