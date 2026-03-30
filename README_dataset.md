---
language:
  - hau
  - en
license: cc-by-4.0
task_categories:
  - text-classification
task_ids:
  - multi-class-classification
  - sentiment-analysis
  - language-identification
tags:
  - code-switching
  - hausa
  - west-africa
  - social-media
  - nlp
  - african-nlp
  - sentiment
  - multilingual
pretty_name: HausaCS — Hausa-English Code-Switched Social Media Corpus
size_categories:
  - 1K<n<10K
---

# HausaCS — Hausa-English Code-Switched Social Media Corpus

**HausaCS** is the first publicly available annotated corpus of code-switched Hausa-English social media text.
It contains **2,000 sentences** collected from Facebook, Twitter/X, and Instagram between 2023 and 2025,
drawn from communities in Northern Nigeria, Niger, and the Hausa diaspora.

Each sentence is annotated for:
1. **Language Identification (LID)** — sentence-level and token-level
2. **Sentiment** — four-class (positive, negative, neutral, mixed)

This dataset accompanies the paper:

> **Language Identification and Sentiment Analysis in Code-Switched Hausa-English Text:
> A Study of West African Social Media Pragmatics**
> [Author Name], [Institution], [Year].
> *Proceedings of AfricaNLP Workshop @ ACL 2025.*

---

## Dataset Details

### Corpus Statistics

| Metric | Value |
|--------|-------|
| Total sentences | 2,000 |
| — Hausa-only | 600 (30%) |
| — English-only | 600 (30%) |
| — Code-switched | 800 (40%) |
| Average tokens / sentence | 12.3 |
| Total tokens | ~24,600 |
| Unique Hausa word types | ~3,000 |
| Unique English word types | ~4,000 |
| Data period | Jan 2023 – Dec 2025 |
| Platforms | Facebook (40%), Twitter/X (35%), Instagram (15%), Other (10%) |

### Sentiment Distribution

| Label | Count | % |
|-------|-------|---|
| Positive | 500 | 25% |
| Negative | 400 | 20% |
| Neutral | 900 | 45% |
| Mixed | 200 | 10% |

### Train / Dev / Test Splits

| Split | Total | Hausa-only | English-only | Code-switched |
|-------|-------|-----------|--------------|---------------|
| Train | 1,600 | 480 | 480 | 640 |
| Dev | 200 | 60 | 60 | 80 |
| Test | 200 | 60 | 60 | 80 |

Splits are stratified by (lid_label × sentiment) to preserve class balance.

---

## Annotation Scheme

### Layer 1 — Language Identification

**Sentence-level classes:**

| Class | Description | Example |
|-------|-------------|---------|
| `HAUSA-ONLY` | All tokens Hausa (incl. loan-words, proper nouns) | *"Sannu, kina kwana? Ai na fine, alhamdulillah."* |
| `ENGLISH-ONLY` | All tokens English (proper nouns excluded) | *"How are you doing today? I'm doing great!"* |
| `CODE-SWITCHED` | Both Hausa and English words present | *"Ina son wannan movie, it's really great!"* |

**Token-level tags** (for code-switched sentences only):
- `[HAU]` — Hausa token
- `[ENG]` — English token
- `[AMB]` — Ambiguous (loan-words, names, intra-word code-switching)

### Layer 2 — Sentiment

| Label | Description |
|-------|-------------|
| `POSITIVE` | Approval, joy, gratitude, agreement |
| `NEGATIVE` | Disapproval, frustration, criticism |
| `NEUTRAL` | Factual / informational, no evaluative stance |
| `MIXED` | Both positive and negative valence in one sentence |

### Inter-Annotator Agreement

Three annotators (one NLP-trained native Hausa speaker + two community annotators).
20% of sentences (400) were doubly-annotated.

| Task | Cohen's κ | Interpretation |
|------|-----------|---------------|
| LID (sentence-level) | 0.81 | Almost perfect |
| LID (token-level) | 0.76 | Substantial |
| Sentiment | 0.72 | Substantial |

---

## Data Fields

Each JSONL record contains:

```json
{
  "id": 1,
  "text": "Na gode for this amazing tutorial, really helped me! 🙏",
  "platform": "Twitter/X",
  "lid_label": "CODE-SWITCHED",
  "hausa_tokens": ["Na", "gode", "wannan"],
  "eng_tokens": ["for", "this", "amazing", "tutorial,", "really", "helped", "me!"],
  "amb_tokens": [],
  "sentiment": "POSITIVE",
  "annotator": "Annotator 1",
  "confidence": 3,
  "notes": "Na gode = thank you (Hausa)",
  "iaa_overlap": true
}
```

| Field | Type | Description |
|-------|------|-------------|
| `id` | int | Unique sentence ID |
| `text` | str | Raw social media text (usernames anonymised) |
| `platform` | str | Source platform |
| `lid_label` | str | Sentence-level language class |
| `hausa_tokens` | list[str] | Hausa tokens (CS rows only) |
| `eng_tokens` | list[str] | English tokens (CS rows only) |
| `amb_tokens` | list[str] | Ambiguous tokens (CS rows only) |
| `sentiment` | str | Sentiment label |
| `annotator` | str | Annotator ID |
| `confidence` | int | 1 (low) / 2 (medium) / 3 (high) |
| `notes` | str | Annotator notes |
| `iaa_overlap` | bool | True if annotated by multiple annotators |

---

## Benchmark Results

Results from the accompanying paper (mean over 3 random seeds):

### Language Identification (macro-F1 on test set)

| Model | Accuracy | Macro F1 | F1: HAU | F1: ENG | F1: CS |
|-------|----------|----------|---------|---------|--------|
| mBERT | 86.5% | 82.1% | 91.2% | 88.4% | 75.3% |
| XLM-R base | 89.2% | 85.7% | 93.1% | 90.5% | 81.2% |
| AfriBERTa | 84.3% | 79.8% | 89.5% | 85.2% | 73.1% |

### Sentiment Classification (macro-F1)

| Model | All sentences | Code-switched only | CS + LID prefix |
|-------|--------------|-------------------|-----------------|
| mBERT | 65.3% | 51.3% | 56.8% |
| XLM-R base | 71.2% | 58.7% | 64.5% |
| AfriBERTa | 64.8% | 49.2% | 53.7% |

**Key finding:** All models lose 12–16 F1 points on code-switched text.
A simple language-ID prefix augmentation recovers +4.5–5.8 points
with no additional training data.

---

## How to Load

```python
from datasets import load_dataset

# Full dataset
ds = load_dataset("YOUR_USERNAME/hausacs")

# Code-switched only
cs = ds.filter(lambda x: x["lid_label"] == "CODE-SWITCHED")

# Sentiment task (exclude MIXED)
sent = ds.filter(lambda x: x["sentiment"] != "MIXED")

# Access splits
train = ds["train"]
dev   = ds["dev"]
test  = ds["test"]
```

### Label maps for downstream use

```python
LID_LABELS  = ["HAUSA-ONLY", "ENGLISH-ONLY", "CODE-SWITCHED"]
SENT_LABELS = ["POSITIVE", "NEGATIVE", "NEUTRAL"]  # MIXED excluded in benchmarks

def encode_lid(example):
    example["lid_id"] = LID_LABELS.index(example["lid_label"])
    return example

def encode_sent(example):
    example["sent_id"] = SENT_LABELS.index(example["sentiment"])
    return example
```

---

## Languages

| Language | ISO 639-3 | Role |
|----------|-----------|------|
| Hausa | `hau` | Primary language |
| English | `eng` | Secondary language |

---

## Collection and Ethics

- Data were collected via the official Twitter/X API (Academic Research access)
  and manual curation for Facebook and Instagram, in compliance with each platform's Terms of Service.
- No private messages or content from locked/private accounts were collected.
- All usernames and handles were anonymised before annotation.
- Community annotators were compensated above the local minimum wage.
- The corpus contains no personally identifiable information.

---

## Limitations

- Domain: Social media only (Twitter/X, Facebook, Instagram). Does not represent
  formal registers (news, religious discourse, government communication).
- Languages: Hausa-English only. Does not cover Hausa-Fulfulde, Hausa-Arabic,
  or Hausa-French code-switching.
- Geography: Northern Nigeria and diaspora. Niger and other Hausa-speaking regions
  are under-represented.
- Annotation pool: Three annotators. IAA may not generalise to all annotator populations.

---

## Citation

If you use HausaCS in your research, please cite:

```bibtex
@inproceedings{hausacs2025,
  title     = {Language Identification and Sentiment Analysis in Code-Switched
               Hausa-English Text: A Study of West African Social Media Pragmatics},
  author    = {[Author Name]},
  booktitle = {Proceedings of the AfricaNLP Workshop at ACL 2025},
  year      = {2025},
  url       = {https://huggingface.co/datasets/YOUR_USERNAME/hausacs},
}
```

---

## Related Work

- [MasakhaNER](https://huggingface.co/datasets/masakhane/masakhaner) — NER for 10 African languages
- [AfriBERTa](https://huggingface.co/castorini/afriberta_large) — BERT for 11 African languages
- [AfriSenti](https://huggingface.co/datasets/shmuhammad/AfriSenti-twitter-sentiment) — Sentiment for 14 African languages

---

## License

[Creative Commons Attribution 4.0 International (CC-BY 4.0)](https://creativecommons.org/licenses/by/4.0/)

You are free to share and adapt this dataset for any purpose, provided you give
appropriate credit and indicate if changes were made.
