"""
HausaCS — Data utilities.
Loads the JSONL splits, builds HuggingFace datasets, and provides
helper functions used across all experiment scripts.
"""

import json
import re
from pathlib import Path
from typing import Optional

from datasets import Dataset, DatasetDict, ClassLabel, Value, Features

# ── Label maps ────────────────────────────────────────────────────────────────
LID_LABELS   = ["HAUSA-ONLY", "ENGLISH-ONLY", "CODE-SWITCHED"]
SENT_LABELS  = ["POSITIVE", "NEGATIVE", "NEUTRAL"]   # MIXED excluded from clf task

DATA_DIR = Path(__file__).parent.parent / "data" / "processed"


def load_jsonl(path: Path) -> list[dict]:
    with open(path, encoding="utf-8") as f:
        return [json.loads(line) for line in f if line.strip()]


def build_dataset_dict(data_dir: Path = DATA_DIR) -> DatasetDict:
    """
    Load train / dev / test JSONL splits into a HuggingFace DatasetDict.

    Each JSONL record is expected to have at minimum:
        id        : int
        text      : str
        lid_label : str  (HAUSA-ONLY | ENGLISH-ONLY | CODE-SWITCHED)
        sentiment : str  (POSITIVE | NEGATIVE | NEUTRAL | MIXED)
        platform  : str
    """
    splits = {}
    for split in ["train", "dev", "test"]:
        path = data_dir / f"{split}.jsonl"
        records = load_jsonl(path)
        splits[split] = Dataset.from_list(records)

    return DatasetDict(splits)


def filter_for_task(dataset: DatasetDict, task: str) -> DatasetDict:
    """
    task='lid'  → keep all rows, encode lid_label as int
    task='sent' → drop MIXED rows, encode sentiment as int
    """
    assert task in ("lid", "sent")

    def encode_lid(ex):
        ex["label"] = LID_LABELS.index(ex["lid_label"])
        return ex

    def encode_sent(ex):
        ex["label"] = SENT_LABELS.index(ex["sentiment"])
        return ex

    result = {}
    for split, ds in dataset.items():
        if task == "sent":
            ds = ds.filter(lambda ex: ex["sentiment"] in SENT_LABELS)
            ds = ds.map(encode_sent, batched=False)
        else:
            ds = ds.map(encode_lid, batched=False)
        result[split] = ds

    return DatasetDict(result)


def filter_code_switched(dataset: DatasetDict) -> DatasetDict:
    """Return only code-switched sentences from each split."""
    return DatasetDict({
        split: ds.filter(lambda ex: ex["lid_label"] == "CODE-SWITCHED")
        for split, ds in dataset.items()
    })


def add_lid_prefix(dataset: DatasetDict, lid_key: str = "lid_label") -> DatasetDict:
    """
    Prepend a language-ID token to the text field.
    Use lid_key='lid_pred' at inference to use predicted labels.
    """
    TOKEN_MAP = {
        "HAUSA-ONLY":    "[HAUSA]",
        "ENGLISH-ONLY":  "[ENGLISH]",
        "CODE-SWITCHED": "[CODE-SWITCH]",
    }

    def prepend(ex):
        tok = TOKEN_MAP.get(ex[lid_key], "[CODE-SWITCH]")
        ex["text"] = f"{tok} {ex['text']}"
        return ex

    return DatasetDict({
        split: ds.map(prepend, batched=False)
        for split, ds in dataset.items()
    })


# ── Quick sanity check ────────────────────────────────────────────────────────
if __name__ == "__main__":
    ds = build_dataset_dict()
    print(ds)
    for split, d in ds.items():
        print(f"\n{split}: {len(d)} rows")
        if len(d) > 0:
            print("  Sample:", d[0])
