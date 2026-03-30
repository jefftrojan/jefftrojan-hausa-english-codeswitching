"""
HausaCS — Experiment 1: Baseline Benchmarking
Evaluates mBERT, XLM-R base, and AfriBERTa on:
  - Task A: Language Identification (3-class)
  - Task B: Sentiment Classification (3-class, MIXED excluded)
    → Reported both on ALL sentences and CODE-SWITCHED only

Usage:
    python 01_baseline_benchmark.py --task lid
    python 01_baseline_benchmark.py --task sent
    python 01_baseline_benchmark.py --task both   # default
"""

import argparse
import json
import os
from pathlib import Path
from typing import Optional

import numpy as np
import torch
from sklearn.metrics import (
    accuracy_score, f1_score, classification_report
)
from transformers import (
    AutoTokenizer, AutoModelForSequenceClassification,
    TrainingArguments, Trainer, DataCollatorWithPadding
)

from 00_data_utils import (
    build_dataset_dict, filter_for_task, filter_code_switched,
    LID_LABELS, SENT_LABELS
)

# ── Config ────────────────────────────────────────────────────────────────────
MODELS = {
    "mBERT":      "bert-base-multilingual-cased",
    "XLM-R":      "xlm-roberta-base",
    "AfriBERTa":  "castorini/afriberta_large",
}

HYPERPARAMS = dict(
    num_train_epochs       = 3,
    per_device_train_batch_size = 32,
    per_device_eval_batch_size  = 64,
    learning_rate          = 2e-5,
    warmup_steps           = 500,
    weight_decay           = 0.01,
    evaluation_strategy    = "epoch",
    save_strategy          = "epoch",
    load_best_model_at_end = True,
    metric_for_best_model  = "f1_macro",
    seed                   = 42,
    fp16                   = torch.cuda.is_available(),
)

RESULTS_DIR = Path(__file__).parent.parent / "results"
RESULTS_DIR.mkdir(exist_ok=True)


# ── Metrics ───────────────────────────────────────────────────────────────────
def compute_metrics(eval_pred, label_names):
    logits, labels = eval_pred
    preds = np.argmax(logits, axis=-1)
    acc  = accuracy_score(labels, preds)
    f1   = f1_score(labels, preds, average="macro", zero_division=0)
    report = classification_report(
        labels, preds, target_names=label_names,
        output_dict=True, zero_division=0)
    return {
        "accuracy":  acc,
        "f1_macro":  f1,
        "report":    report,
    }


# ── Fine-tuning ───────────────────────────────────────────────────────────────
def finetune_and_eval(
    model_name: str,
    model_id: str,
    task: str,                   # 'lid' or 'sent'
    dataset,
    label_names: list[str],
    output_tag: str,
    cs_dataset=None,             # code-switched subset for extra eval
    run_seed: int = 42,
):
    print(f"\n{'='*60}")
    print(f"Model: {model_name} | Task: {task.upper()} | Seed: {run_seed}")
    print(f"{'='*60}")

    num_labels = len(label_names)
    tokenizer  = AutoTokenizer.from_pretrained(model_id)
    model      = AutoModelForSequenceClassification.from_pretrained(
        model_id, num_labels=num_labels)

    # Tokenise
    def tokenize(batch):
        return tokenizer(batch["text"], truncation=True, max_length=128)

    tokenized = dataset.map(tokenize, batched=True, remove_columns=["text"])
    collator  = DataCollatorWithPadding(tokenizer)

    output_dir = RESULTS_DIR / f"{output_tag}_{model_name}_seed{run_seed}"

    def metrics_fn(eval_pred):
        return compute_metrics(eval_pred, label_names)

    args = TrainingArguments(
        output_dir=str(output_dir),
        **{k: v for k, v in HYPERPARAMS.items() if k != "seed"},
        seed=run_seed,
        report_to="none",
    )

    trainer = Trainer(
        model=model,
        args=args,
        train_dataset=tokenized["train"],
        eval_dataset=tokenized["dev"],
        tokenizer=tokenizer,
        data_collator=collator,
        compute_metrics=metrics_fn,
    )

    trainer.train()

    # ── Evaluate on test set ──────────────────────────────────────────────────
    test_results = trainer.evaluate(tokenized["test"])
    print(f"\n[TEST] Accuracy: {test_results['eval_accuracy']:.4f}  "
          f"Macro-F1: {test_results['eval_f1_macro']:.4f}")

    summary = {
        "model":    model_name,
        "task":     task,
        "seed":     run_seed,
        "test_acc": test_results["eval_accuracy"],
        "test_f1":  test_results["eval_f1_macro"],
        "report":   test_results.get("eval_report", {}),
    }

    # ── Evaluate on code-switched subset only ─────────────────────────────────
    if cs_dataset is not None and task == "sent":
        tokenized_cs = cs_dataset.map(tokenize, batched=True, remove_columns=["text"])
        cs_results   = trainer.evaluate(tokenized_cs["test"])
        print(f"[CS-ONLY TEST] Accuracy: {cs_results['eval_accuracy']:.4f}  "
              f"Macro-F1: {cs_results['eval_f1_macro']:.4f}")
        summary["cs_test_acc"] = cs_results["eval_accuracy"]
        summary["cs_test_f1"]  = cs_results["eval_f1_macro"]

    return summary


# ── Main ──────────────────────────────────────────────────────────────────────
def main(task: str = "both", n_seeds: int = 3):
    raw_ds      = build_dataset_dict()
    tasks_to_run = ["lid", "sent"] if task == "both" else [task]
    all_results  = []

    for t in tasks_to_run:
        label_names = LID_LABELS if t == "lid" else SENT_LABELS
        ds          = filter_for_task(raw_ds, t)
        cs_ds       = filter_for_task(filter_code_switched(raw_ds), t) if t == "sent" else None

        for model_name, model_id in MODELS.items():
            seed_results = []
            for seed in range(n_seeds):
                r = finetune_and_eval(
                    model_name=model_name,
                    model_id=model_id,
                    task=t,
                    dataset=ds,
                    label_names=label_names,
                    output_tag=t,
                    cs_dataset=cs_ds,
                    run_seed=42 + seed,
                )
                seed_results.append(r)

            # Average across seeds
            avg = {
                "model":    model_name,
                "task":     t,
                "test_acc": np.mean([r["test_acc"] for r in seed_results]),
                "test_f1":  np.mean([r["test_f1"]  for r in seed_results]),
            }
            if t == "sent":
                avg["cs_test_acc"] = np.mean([r.get("cs_test_acc", 0) for r in seed_results])
                avg["cs_test_f1"]  = np.mean([r.get("cs_test_f1", 0) for r in seed_results])
            all_results.append(avg)
            print(f"\n[AVG over {n_seeds} seeds] {model_name} | {t}: "
                  f"acc={avg['test_acc']:.4f} f1={avg['test_f1']:.4f}")

    # ── Save ──────────────────────────────────────────────────────────────────
    out_path = RESULTS_DIR / "baseline_results.json"
    with open(out_path, "w") as f:
        json.dump(all_results, f, indent=2)
    print(f"\nResults saved to {out_path}")

    # ── Pretty print summary table ────────────────────────────────────────────
    print("\n" + "="*70)
    print(f"{'Model':<14} {'Task':<6} {'Acc':>8} {'F1 (macro)':>12} {'CS F1':>10}")
    print("-"*70)
    for r in all_results:
        cs = f"{r.get('cs_test_f1', 0):.4f}" if "cs_test_f1" in r else "  N/A  "
        print(f"{r['model']:<14} {r['task']:<6} {r['test_acc']:>8.4f} "
              f"{r['test_f1']:>12.4f} {cs:>10}")
    print("="*70)


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--task",    default="both", choices=["lid", "sent", "both"])
    parser.add_argument("--n_seeds", default=3, type=int,
                        help="Number of random seeds to average over")
    args = parser.parse_args()
    main(task=args.task, n_seeds=args.n_seeds)
