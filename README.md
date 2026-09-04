# 🎬 Instagram Reel View Tracker & Excel Sync System

A robust, credit-efficient, and scalable system designed to extract Instagram Reel URLs from large Excel sheets, track views, plays, likes, and comments using the Apify API, and safely update the Excel workbook.

---

## ⚡ Key Highlights & Architecture

- **Minimal Apify Credit Usage**:
  - Uses direct URL batching (default 25-50 links per actor run) to eliminate container startup overhead.
  - Limits actor search depth to 1 and requests only essential fields (`views`, `plays`, `likes`, `comments`).
- **Scalable & Fault Tolerant for Large Sheets**:
  - **Auto-Resume & Checkpointing**: Automatically skips rows that already have views recorded. If a 5,000-row sheet is interrupted, it resumes from the exact un-scraped link without wasting credits.
  - **Automatic Timestamped Backups**: Generates safety copies in `./backups/` before modifying any files.
  - **Incremental Saves**: Writes data after every batch, preventing data loss in case of unexpected termination.
- **Smart Column Detection**:
  - Automatically identifies columns named `Reel Link`, `Instagram URL`, `URL`, `Link`, or any column containing valid Instagram URLs.
  - Appends styled header columns (`Views`, `Plays`, `Likes`, `Comments`, `Status`, `Last Updated`) if missing.
- **URL Sanitization**:
  - Normalizes tracking query parameters (e.g. `?igsh=...`, `?utm_source=...`) and handles `/reel/` and `/p/` shortcodes.

---

## 🚀 Quick Start Guide

### 1. Setup Your Apify API Token

Create a file named `.env` in the project root:
```env
APIFY_API_TOKEN=apify_api_YOUR_TOKEN_HERE
BATCH_SIZE=25
```
*(You can copy `.env.example` to `.env`)*

### 2. Test Run Without Spending Credits (Dry Run)
Preview detected columns and URLs without calling Apify:
```bash
python cli.py --file sample_reels.xlsx --dry-run
```

### 3. Run Live Tracking
Track views on your Excel file:
```bash
python cli.py --file "your_excel_sheet.xlsx"
```

Or pass your token directly via CLI flag:
```bash
python cli.py --file "your_excel_sheet.xlsx" --token "apify_api_YOUR_TOKEN_HERE"
```

---

## 🛠️ CLI Options

| Flag | Description | Default |
| :--- | :--- | :--- |
| `-f`, `--file` | Path to the Excel `.xlsx` file (**Required**) | `None` |
| `-t`, `--token` | Apify API token | Reads from `.env` |
| `-b`, `--batch-size`| Number of URLs to process per Apify run batch | `25` |
| `-o`, `--output` | Optional output file path (if not in-place update) | Overwrites input safely with backup |
| `--dry-run` | Inspects rows and URLs without calling Apify | `False` |
| `--no-resume` | Forces re-scraping of completed rows | `False` |

---

## 🧪 Testing

Run the automated test suite:
```bash
python -m pytest -v tests/test_tracker.py
```
