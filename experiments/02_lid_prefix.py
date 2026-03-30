"""
HausaCS — Experiment 2: Language-ID Prefix Augmentation
Tests whether prepending a predicted LID token improves sentiment classification,
especially on code-switched sentences.

Usage:
    # Using gold LID labels (oracle upper bound):
    python 02_lid_prefix.py --lid_source gold

    # Using predicted LID labels (realistic setting):
    python 02_lid_prefix.py --lid_source predicted --lid_model_dir results/lid_XLM-R_seed42/

    # Full ablation (all settings):
    python 02_lid_prefix.py --ablation
"""

import argparse
import json
import os
import numpy as np
from pathlib import Path

import torch
from sklearn.metrics import accuracy_score, f1_score
from transformers import (
    AutoTokenizer, AutoModelForSequenceClassification,
    TrainingArguments, Trainer, DataCollatorWithPadding,
    pipeline
)

from 00_data_utils import (
    build_dataset_dict, filter_for_task, filter_code_switched,
    add_lid_prefix, LID_LABELS, SENT_LABELS
)

MODELS = {
    "mBERT":     "bert-base-multilingual-cased",
    "XLM-R":     "xlm-roberta-base",
    "AfriBERTa": "castorini/afriberta_large",
}

HYPERPARAMS = dict(
    num_train_epochs=3,
    per_device_train_batch_size=32,
    per_device_eval_batch_size=64,
    learning_rate=2e-5,
    warmup_steps=500,
    weight_decay=0.01,
    evaluation_strategy="epoch",
    save_strategy="epoch",
    load_best_model_at_end=True,
    metric_for_best_model="f1_macro",
    fp16=torch.cuda.is_available(),
)

RESULTS_DIR = Path(__file__).parent.parent / "results"
RESULTS_DIR.mkdir(exist_ok=True)


# ── Predict LID labels using a fine-tuned LID model ──────────────────────────
def predict_lid_labels(dataset, lid_model_dir: str) -> dict:
    """
    Run a saved LID model over all splits and add 'lid_pred' key.
    Returns a new DatasetDict with the predicted labels attached.
    """
    print(f"Loading LID model from: {lid_model_dir}")
    lid_pipe = pipeline(
        "text-classification",
        model=lid_model_dir,
        tokenizer=lid_model_dir,
        device=0 if torch.cuda.is_available() else -1,
        batch_size=64,
    )

    label_map = {f"LABEL_{i}": lbl for i, lbl in enumerate(LID_LABELS)}

    def add_pred(batch):
        preds = lid_pipe(batch["text"], truncation=True, max_length=128)
        batch["lid_pred"] = [label_map[p["label"]] for p in preds]
        return batch

    result = {}
    for split, ds in dataset.items():
        result[split] = ds.map(add_pred, batched=True, batch_size=64)
    from datasets import DatasetDict
    return DatasetDict(result)


# ── Fine-tune sentiment with prefix ──────────────────────────────────────────
def finetune_sentiment(
    model_name: str, model_id: str,
    dataset,           # DatasetDict with sentiment labels + text (already prefixed)
    cs_dataset,        # code-switched subset (same structure)
    tag: str,
    seed: int = 42,
):
    num_labels = len(SENT_LABELS)
    tokenizer  = AutoTokenizer.from_pretrained(model_id)
    model      = AutoModelForSequenceClassification.from_pretrained(
        model_id, num_labels=num_labels)

    def tok(batch):
        return tokenizer(batch["text"], truncation=True, max_length=128)

    tok_ds    = dataset.map(tok, batched=True, remove_columns=["text"])
    tok_cs_ds = cs_dataset.map(tok, batched=True, remove_columns=["text"])
    collator  = DataCollatorWithPadding(tokenizer)

    def metrics_fn(eval_pred):
        logits, labels = eval_pred
        preds = np.argmax(logits, axis=-1)
        return {
            "accuracy": accuracy_score(labels, preds),
            "f1_macro": f1_score(labels, preds, average="macro", zero_division=0),
        }

    output_dir = RESULTS_DIR / f"sent_prefix_{tag}_{model_name}_seed{seed}"
    trainer    = Trainer(
        model=model,
        args=TrainingArguments(
            output_dir=str(output_dir),
            seed=seed,
            report_to="none",
            **HYPERPARAMS,
        ),
        train_dataset=tok_ds["train"],
        eval_dataset=tok_ds["dev"],
        tokenizer=tokenizer,
        data_collator=collator,
        compute_metrics=metrics_fn,
    )
    trainer.train()

    test_res = trainer.evaluate(tok_ds["test"])
    cs_res   = trainer.evaluate(tok_cs_ds["test"])

    return {
        "model":       model_name,
        "tag":         tag,
        "seed":        seed,
        "test_acc":    test_res["eval_accuracy"],
        "test_f1":     test_res["eval_f1_macro"],
        "cs_test_acc": cs_res["eval_accuracy"],
        "cs_test_f1":  cs_res["eval_f1_macro"],
    }


# ── Ablation runner ───────────────────────────────────────────────────────────
def run_ablation(n_seeds: int = 3):
    """
    Ablation settings for XLM-R on code-switched sentiment:
      A) Baseline (no prefix)
      B) Gold LID prefix (oracle)
      C) Predicted LID prefix (realistic)
    """
    raw_ds  = build_dataset_dict()
    sent_ds = filter_for_task(raw_ds, "sent")
    cs_ds   = filter_for_task(filter_code_switched(raw_ds), "sent")

    settings = {
        "A_baseline":  sent_ds,
        "B_gold_prefix": add_lid_prefix(sent_ds, lid_key="lid_label"),
    }

    all_results = []
    model_name  = "XLM-R"
    model_id    = MODELS[model_name]

    for tag, ds in settings.items():
        cs_ds_tag = filter_code_switched(ds) if tag != "A_baseline" else cs_ds
        cs_sent   = filter_for_task(cs_ds_tag, "sent")
        seed_results = []

        for seed in range(n_seeds):
            r = finetune_sentiment(
                model_name=model_name, model_id=model_id,
                dataset=ds, cs_dataset=cs_sent,
                tag=tag, seed=42+seed,
            )
            seed_results.append(r)

        avg = {
            "model":       model_name,
            "setting":     tag,
            "test_f1":     np.mean([r["test_f1"]     for r in seed_results]),
            "cs_test_f1":  np.mean([r["cs_test_f1"]  for r in seed_results]),
        }
        all_results.append(avg)
        print(f"[{tag}] CS F1 = {avg['cs_test_f1']:.4f}")

    out = RESULTS_DIR / "ablation_results.json"
    with open(out, "w") as f:
        json.dump(all_results, f, indent=2)
    print(f"\nAblation results → {out}")

    # Pretty-print
    print("\n" + "="*55)
    print(f"{'Setting':<30} {'F1 (All)':>10} {'F1 (CS)':>10}")
    print("-"*55)
    for r in all_results:
        print(f"{r['setting']:<30} {r['test_f1']:>10.4f} {r['cs_test_f1']:>10.4f}")
    print("="*55)


# ── Prefix experiment (all 3 models) ─────────────────────────────────────────
def run_prefix_experiment(lid_source: str, lid_model_dir: Optional[str], n_seeds: int = 3):
    raw_ds = build_dataset_dict()

    if lid_source == "gold":
        prefixed_ds = add_lid_prefix(raw_ds, lid_key="lid_label")
        tag = "gold_prefix"
    else:
        assert lid_model_dir, "Provide --lid_model_dir when using predicted labels"
        raw_with_pred = predict_lid_labels(raw_ds, lid_model_dir)
        prefixed_ds   = add_lid_prefix(raw_with_pred, lid_key="lid_pred")
        tag = "pred_prefix"

    sent_ds = filter_for_task(prefixed_ds, "sent")
    cs_ds   = filter_for_task(filter_code_switched(prefixed_ds), "sent")

    all_results = []
    for model_name, model_id in MODELS.items():
        seed_results = []
        for seed in range(n_seeds):
            r = finetune_sentiment(
                model_name=model_name, model_id=model_id,
                dataset=sent_ds, cs_dataset=cs_ds,
                tag=tag, seed=42+seed,
            )
            seed_results.append(r)
        avg = {
            "model":      model_name,
            "tag":        tag,
            "test_f1":    np.mean([r["test_f1"]    for r in seed_results]),
            "cs_test_f1": np.mean([r["cs_test_f1"] for r in seed_results]),
        }
        all_results.append(avg)
        print(f"{model_name} | {tag} → CS F1 = {avg['cs_test_f1']:.4f}")

    out = RESULTS_DIR / f"prefix_{tag}_results.json"
    with open(out, "w") as f:
        json.dump(all_results, f, indent=2)
    print(f"\nResults → {out}")


# ── Entry point ───────────────────────────────────────────────────────────────
if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--lid_source",    default="gold", choices=["gold", "predicted"])
    parser.add_argument("--lid_model_dir", default=None,
                        help="Path to a fine-tuned LID model (needed when --lid_source=predicted)")
    parser.add_argument("--ablation",      action="store_true",
                        help="Run full ablation study (XLM-R only)")
    parser.add_argument("--n_seeds",       default=3, type=int)
    args = parser.parse_args()

    if args.ablation:
        run_ablation(n_seeds=args.n_seeds)
    else:
        run_prefix_experiment(
            lid_source=args.lid_source,
            lid_model_dir=args.lid_model_dir,
            n_seeds=args.n_seeds,
        )
