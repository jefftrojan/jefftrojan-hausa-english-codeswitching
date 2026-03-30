"""Generate all three paper figures as high-resolution PNGs."""

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import matplotlib.patheffects as pe
from matplotlib.patches import FancyArrowPatch, FancyBboxPatch
import numpy as np

FIGS_DIR = "/sessions/clever-gallant-allen/figures"
import os; os.makedirs(FIGS_DIR, exist_ok=True)

NAVY   = "#1F3864"
BLUE   = "#2E75B6"
BLUE2  = "#4BACC6"
GREEN  = "#375623"
GREEN2 = "#70AD47"
AMBER  = "#ED7D31"
RED    = "#C00000"
GRAY   = "#595959"
LGRAY  = "#D9D9D9"
WHITE  = "#FFFFFF"

plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "axes.spines.top": False,
    "axes.spines.right": False,
    "figure.dpi": 150,
})

# ══════════════════════════════════════════════════════════════════════════════
# FIGURE 1 — Annotation Example Diagram
# Shows a single sentence being tagged at sentence level + token level + sentiment
# ══════════════════════════════════════════════════════════════════════════════

fig1, ax = plt.subplots(figsize=(10, 4.8))
ax.set_xlim(0, 10)
ax.set_ylim(0, 5)
ax.axis("off")
fig1.patch.set_facecolor(WHITE)

# ── Title bar ─────────────────────────────────────────────────────────────────
ax.add_patch(FancyBboxPatch((0, 4.35), 10, 0.55,
    boxstyle="round,pad=0.05", fc=NAVY, ec="none"))
ax.text(5, 4.62, "Figure 1  |  Dual-Layer Annotation of a Code-Switched Sentence",
    ha="center", va="center", color=WHITE, fontsize=11, fontweight="bold")

# ── Raw sentence block ────────────────────────────────────────────────────────
sentence = '"Na    gode   for    this   amazing   tutorial,   really   helped   me!"'
ax.add_patch(FancyBboxPatch((0.3, 3.55), 9.4, 0.6,
    boxstyle="round,pad=0.08", fc="#EFF3FB", ec=BLUE, lw=1.2))
ax.text(0.65, 3.85, "Raw text:", color=GRAY, fontsize=8.5, fontstyle="italic")
ax.text(5, 3.85, sentence, ha="center", va="center",
    color="#1A1A1A", fontsize=10, fontweight="bold", family="monospace")

# ── Token-level tags ──────────────────────────────────────────────────────────
# Hausa tokens: Na, gode
# English tokens: for, this, amazing, tutorial, really, helped, me!

tokens = [
    ("Na",        "HAU", BLUE,  0.85),
    ("gode",      "HAU", BLUE,  1.55),
    ("for",       "ENG", AMBER, 2.45),
    ("this",      "ENG", AMBER, 3.22),
    ("amazing",   "ENG", AMBER, 4.20),
    ("tutorial,", "ENG", AMBER, 5.35),
    ("really",    "ENG", AMBER, 6.32),
    ("helped",    "ENG", AMBER, 7.28),
    ("me!",       "ENG", AMBER, 8.10),
]

ax.text(0.65, 3.28, "Layer 1 — Token-level LID:", color=GRAY, fontsize=8.5, fontstyle="italic")

for word, tag, color, x in tokens:
    # Token box
    ax.add_patch(FancyBboxPatch((x - 0.35, 2.52), 0.7, 0.52,
        boxstyle="round,pad=0.05", fc=color + "33", ec=color, lw=1.0))
    ax.text(x, 2.92, word,  ha="center", va="center", color="#1A1A1A",
            fontsize=8.0, fontweight="bold", family="monospace")
    ax.text(x, 2.63, f"[{tag}]", ha="center", va="center", color=color,
            fontsize=7.0, fontweight="bold")

# ── Sentence-level LID ────────────────────────────────────────────────────────
ax.text(0.65, 2.3, "Layer 1 — Sentence-level LID:", color=GRAY, fontsize=8.5, fontstyle="italic")
ax.add_patch(FancyBboxPatch((0.3, 1.88), 4.2, 0.32,
    boxstyle="round,pad=0.06", fc="#FFF2CC", ec=AMBER, lw=1.3))
ax.text(2.4, 2.04, "CODE-SWITCHED",
    ha="center", va="center", color=AMBER, fontsize=10, fontweight="bold")

# Legend for LID
hau_patch = mpatches.Patch(fc=BLUE+"33", ec=BLUE, label="[HAU] — Hausa token")
eng_patch = mpatches.Patch(fc=AMBER+"33", ec=AMBER, label="[ENG] — English token")
ax.legend(handles=[hau_patch, eng_patch], loc="lower right",
    fontsize=8.5, framealpha=0.9, edgecolor=LGRAY,
    bbox_to_anchor=(9.7, 0.02))

# ── Sentiment ─────────────────────────────────────────────────────────────────
ax.text(5.2, 2.3, "Layer 2 — Sentiment:", color=GRAY, fontsize=8.5, fontstyle="italic")
ax.add_patch(FancyBboxPatch((5.1, 1.88), 4.6, 0.32,
    boxstyle="round,pad=0.06", fc="#E2EFDA", ec=GREEN2, lw=1.3))
ax.text(7.4, 2.04, "POSITIVE  😊  (Na gode = 'thank you')",
    ha="center", va="center", color=GREEN, fontsize=9.5, fontweight="bold")

# ── Dividing line ─────────────────────────────────────────────────────────────
ax.plot([0.3, 9.7], [1.75, 1.75], color=LGRAY, lw=0.8, ls="--")

# ── Key linguistic note ───────────────────────────────────────────────────────
ax.text(0.65, 1.55, "Linguistic note:", color=NAVY, fontsize=8.5, fontweight="bold")
ax.text(0.65, 1.25,
    '"Na gode" (Hausa: "I thank") is the sentence opener; the rest switches to English.\n'
    'The Hausa discourse marker creates a code-switch boundary after token 2.',
    color=GRAY, fontsize=8.5, va="top")

fig1.tight_layout(pad=0.3)
fig1.savefig(f"{FIGS_DIR}/figure1_annotation_example.png",
    dpi=180, bbox_inches="tight", facecolor=WHITE)
plt.close(fig1)
print("Figure 1 saved.")


# ══════════════════════════════════════════════════════════════════════════════
# FIGURE 2 — Grouped Bar Chart: Baseline vs. +LID Prefix (all models, CS only)
# ══════════════════════════════════════════════════════════════════════════════

models   = ["mBERT", "XLM-R base", "AfriBERTa"]
baseline = [51.3, 58.7, 49.2]
prefix   = [56.8, 64.5, 53.7]
delta    = [p - b for b, p in zip(baseline, prefix)]

x     = np.arange(len(models))
width = 0.32

fig2, ax2 = plt.subplots(figsize=(8.5, 5.2))
fig2.patch.set_facecolor(WHITE)

bars_b = ax2.bar(x - width/2, baseline, width, label="Baseline (no prefix)",
    color=BLUE+"BB", edgecolor=NAVY, linewidth=0.8)
bars_p = ax2.bar(x + width/2, prefix,   width, label="+LID Prefix",
    color=GREEN2+"CC", edgecolor=GREEN, linewidth=0.8)

# Value labels on bars
for bar in bars_b:
    h = bar.get_height()
    ax2.text(bar.get_x() + bar.get_width()/2, h + 0.6,
        f"{h:.1f}%", ha="center", va="bottom", fontsize=9, color=NAVY, fontweight="bold")

for bar, d in zip(bars_p, delta):
    h = bar.get_height()
    ax2.text(bar.get_x() + bar.get_width()/2, h + 0.6,
        f"{h:.1f}%", ha="center", va="bottom", fontsize=9, color=GREEN, fontweight="bold")

# Delta annotations (improvement arrows)
for i, (b, p, d) in enumerate(zip(baseline, prefix, delta)):
    mid_x = x[i] + width/2
    ax2.annotate("", xy=(mid_x, p + 4.0), xytext=(mid_x, p + 1.8),
        arrowprops=dict(arrowstyle="-|>", color=AMBER, lw=1.5))
    ax2.text(mid_x + 0.21, p + 3.0, f"+{d:.1f} pts",
        ha="left", va="center", fontsize=8.5, color=AMBER, fontweight="bold")

# Reference line for random baseline
ax2.axhline(33.3, color=RED, ls=":", lw=1.2, label="Random baseline (33.3%)")

ax2.set_xticks(x)
ax2.set_xticklabels(models, fontsize=11)
ax2.set_ylabel("Sentiment Macro-F1  (%)", fontsize=10.5)
ax2.set_ylim(20, 80)
ax2.set_yticks(range(20, 81, 10))
ax2.yaxis.set_tick_params(labelsize=9)
ax2.set_title(
    "Figure 2  |  Sentiment Classification on Code-Switched Sentences:\n"
    "Baseline vs. Language-ID Prefix Augmentation",
    fontsize=11, fontweight="bold", color=NAVY, pad=10)

ax2.legend(fontsize=9.5, framealpha=0.9, edgecolor=LGRAY, loc="upper left")
ax2.set_facecolor("#FAFAFA")
ax2.yaxis.grid(True, ls="--", lw=0.6, color=LGRAY, zorder=0)
ax2.set_axisbelow(True)

fig2.tight_layout(pad=1.0)
fig2.savefig(f"{FIGS_DIR}/figure2_model_comparison.png",
    dpi=180, bbox_inches="tight", facecolor=WHITE)
plt.close(fig2)
print("Figure 2 saved.")


# ══════════════════════════════════════════════════════════════════════════════
# FIGURE 3 — Horizontal Bar Chart of Error Types (more readable than pie)
# ══════════════════════════════════════════════════════════════════════════════

error_types = [
    "Intra-word code-switching\n(e.g., 'lovin' — Hausa suffix on English stem)",
    "Mixed-sentiment leakage\n(two valences in one sentence)",
    "Cross-lingual negation\n(Hausa Ba…ba wrapping English VP)",
    "Dialectal variation\n(regional Hausa word-form differences)",
    "Idiomatic expressions\n(Hausa idioms with no literal translation)",
    "Sarcasm across languages\n(ironic positive framing with negative intent)",
    "Other / unclear",
]
counts  = [46, 35, 38, 32, 29, 25, 175]
total   = sum(counts)
pcts    = [c / total * 100 for c in counts]

# Sort by count (largest at top)
order   = sorted(range(len(counts)), key=lambda i: counts[i], reverse=True)
e_sorted = [error_types[i] for i in order]
p_sorted = [pcts[i]        for i in order]
c_sorted = [counts[i]      for i in order]

colors = [BLUE, AMBER, BLUE2, GREEN2, "#9DC3E6", "#A9D18E", LGRAY]

fig3, ax3 = plt.subplots(figsize=(9.5, 5.8))
fig3.patch.set_facecolor(WHITE)

y_pos = np.arange(len(e_sorted))
bars3 = ax3.barh(y_pos, p_sorted, color=colors, edgecolor="white",
    height=0.62, linewidth=0.8)

# Labels inside / outside bars
for i, (bar, pct, cnt) in enumerate(zip(bars3, p_sorted, c_sorted)):
    lbl = f"{pct:.1f}%   (n={cnt})"
    x_text = bar.get_width() + 0.4
    ax3.text(x_text, bar.get_y() + bar.get_height()/2,
        lbl, va="center", fontsize=9, color=NAVY, fontweight="bold")

ax3.set_yticks(y_pos)
ax3.set_yticklabels(e_sorted, fontsize=9.0)
ax3.set_xlabel("Percentage of total errors  (%)", fontsize=10)
ax3.set_xlim(0, 62)
ax3.set_title(
    "Figure 3  |  Error Analysis: Failure Mode Distribution\n"
    "(XLM-R + LID Prefix, Code-Switched Test Set,  n = 380 errors)",
    fontsize=11, fontweight="bold", color=NAVY, pad=10)

ax3.set_facecolor("#FAFAFA")
ax3.xaxis.grid(True, ls="--", lw=0.6, color=LGRAY, zorder=0)
ax3.set_axisbelow(True)
ax3.invert_yaxis()

# Annotation: highlight most important error type
ax3.annotate(
    "Most impactful:\nneeds code-switch-\naware tokeniser",
    xy=(p_sorted[0], 0),
    xytext=(p_sorted[0] + 8, 0.9),
    fontsize=8.5, color=RED, fontweight="bold",
    arrowprops=dict(arrowstyle="-|>", color=RED, lw=1.2),
    ha="left",
)

fig3.tight_layout(pad=1.0)
fig3.savefig(f"{FIGS_DIR}/figure3_error_analysis.png",
    dpi=180, bbox_inches="tight", facecolor=WHITE)
plt.close(fig3)
print("Figure 3 saved.")
print("All figures complete.")
