# 🎬 Instagram Reel View, Engagement & Bot Tracker

A credit-efficient, transparent system to extract Instagram Reel URLs from Excel sheets, scrape views and engagement metrics via Apify, and update your workbook with **3 clean columns** (**`Views`**, **`Engagement Rate`**, **`Flag`**) plus a dedicated **`Flagged Botted Reels`** review tab using a deterministic **Whop-style 0–100 Bot Risk Score** (without black-box ML models).

---

## ⚡ Key Features

- **Clean 3-Column Main Sheet Output**:
  - **`Views`**: Formatted view count (or `-` if private/unavailable).
  - **`Engagement Rate`**: `(Likes + Comments + Shares + Saves) / Views × 100` (falls back to Partial ER using `Likes + Comments` when shares/saves are unavailable, or `-` when Instagram hides likes).
  - **`Flag`**: Color-coded status — **`Potential Bot`** (`>= 60`), **`Needs Review`** (`40–59`), **`Clean`** (`< 40`), **`Likes Hidden`**, or scrape status (`Private / Unavailable`).
- **Transparent Whop-Style Bot Detection (0–100 Score)**:
  - **Rule 1 (`+40`)**: `LOW_ER_SUSPECT` — `Engagement Rate < 0.3%`
  - **Rule 2 (`+25`)**: `LIKE_COMMENT_RATIO_ANOMALY` — `Likes / max(Comments, 1) > 100`
  - **Rule 3 (`+25`)**: `VIEW_SPIKE_SUSPECT` — `Views > 10× Creator Median Views`
  - **Rule 4 (`+10`)**: `VELOCITY_ANOMALY` / `VELOCITY_VIEW_DROP` — Snapshot comparison across re-scrapes (`--no-resume`) catching large view jumps with negligible engagement growth or sudden view drops (purged bot views)
  - **Optional (`info`)**: `NEAR_PAYOUT_CAP` via `--payout-cap` to spot view counts snapping near a campaign payout cap
- **Separate Workbook Sections (Tabs)**:
  - **`Flagged Botted Reels` Tab**: Dedicated human-review queue of all `Potential Bot` and `Needs Review` reels sorted by risk score, showing raw `Likes`, `Comments`, `Creator Median Views`, `Bot Score`, `Bot Signals`, and preserving manual `Review Decision` and `Reviewer Notes` across runs.
  - **`Creator Medians` Tab**: Per-creator baseline `Median Views` and `Median Engagement Rate` persisted across runs for Rule 3.
  - **`Snapshot History` Tab**: Stores scraped raw metrics (`Creator`, `Views`, `Likes`, `Comments`, `Shares`, `Saves`, `Engagement`) per reel for `--analyze-only` and Rule 4 velocity checks.

> **Human-in-the-loop policy:** Automated flags indicate a **hold for human review**, not an automatic rejection.

---

## 🚀 Quick Start Guide

### 1. Setup Your Apify API Token

Copy `.env.example` to `.env` and add your token:
```env
APIFY_API_TOKEN=apify_api_YOUR_TOKEN_HERE
BATCH_SIZE=25
```

### 2. Dry Run (No Apify Credits Used)
```bash
python cli.py --file sample_reels.xlsx --dry-run
```

### 3. Run Live Scraping + Engagement & Bot Analysis
```bash
python cli.py --file "your_excel_sheet.xlsx"
```

### 4. Re-Evaluate Existing Metrics Without Scraping
```bash
python cli.py --file "your_excel_sheet.xlsx" --analyze-only
```

### 5. Re-Scrape for Velocity Anomaly Checks (Layer 2)
```bash
python cli.py --file "your_excel_sheet.xlsx" --no-resume
```

---

## 🛠️ CLI Options

| Flag | Description | Default |
| :--- | :--- | :--- |
| `-f`, `--file` | Path to the Excel `.xlsx` file (**Required**) | `None` |
| `-t`, `--token` | Apify API token | Reads from `.env` |
| `-b`, `--batch-size` | Number of URLs per Apify batch | `25` |
| `-o`, `--output` | Optional output file path | Updates input safely with backup |
| `--dry-run` | Inspect rows and URLs without calling Apify | `False` |
| `--no-resume` | Re-scrapes all rows (updates snapshots for Rule 4 velocity checks) | `False` |
| `--analyze-only` | Computes engagement & bot flags from existing sheet/snapshot metrics without calling Apify | `False` |
| `--payout-cap` | Optional view payout cap (e.g. `100000`) to flag cap-snapping | `None` |

---

## 🧪 Testing

Run the automated test suite:
```bash
python -m pytest -v tests/test_tracker.py
```
