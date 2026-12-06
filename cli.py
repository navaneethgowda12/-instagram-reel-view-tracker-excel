"""
Command Line Interface (CLI) for running the Instagram Reel View Tracker.
"""
import argparse
import sys
from pathlib import Path

# Ensure UTF-8 output on Windows consoles
if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    except Exception:
        pass

from tracker import ReelTrackerPipeline
from rich.console import Console

console = Console(force_terminal=True, legacy_windows=False)


def parse_args():
    parser = argparse.ArgumentParser(
        description="🚀 Instagram Reel View Tracker & Excel Updater using Apify API",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter
    )

    parser.add_argument(
        "-f", "--file",
        required=True,
        help="Path to the Excel file (.xlsx) containing Instagram Reel links."
    )

    parser.add_argument(
        "-t", "--token",
        default=None,
        help="Apify API Token (can also be set in .env as APIFY_API_TOKEN)."
    )

    parser.add_argument(
        "-b", "--batch-size",
        type=int,
        default=25,
        help="Number of URLs per Apify run batch (higher batch size saves container compute costs)."
    )

    parser.add_argument(
        "-o", "--output",
        default=None,
        help="Optional output Excel file path. If omitted, safely updates the input file with a backup."
    )

    parser.add_argument(
        "--actor",
        default="apify/instagram-scraper",
        help="Apify Actor ID to use."
    )

    parser.add_argument(
        "--no-resume",
        action="store_true",
        help="If set, re-scrapes all rows even if they already have view counts recorded."
    )

    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Preview detected columns and reel URLs without calling Apify or spending any credits."
    )

    parser.add_argument(
        "--analyze-only",
        action="store_true",
        help="Compute engagement and Whop-style bot risk flags from existing Excel metrics without calling Apify."
    )

    parser.add_argument(
        "--payout-cap",
        type=int,
        default=None,
        help="Optional view payout cap (e.g. 100000) to flag reels snapping near the cap."
    )

    return parser.parse_args()


def main():
    args = parse_args()
    
    if not Path(args.file).exists():
        console.print(f"[bold red]Error: Excel file '{args.file}' does not exist![/bold red]")
        sys.exit(1)

    try:
        pipeline = ReelTrackerPipeline(
            excel_path=args.file,
            api_token=args.token,
            actor_id=args.actor,
            batch_size=args.batch_size,
            skip_completed=not args.no_resume,
            output_path=args.output,
            dry_run=args.dry_run,
            analyze_only=args.analyze_only,
            payout_cap=args.payout_cap,
        )
        pipeline.run()

    except Exception as e:
        console.print(f"\n[bold red]Pipeline Error:[/bold red] {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
