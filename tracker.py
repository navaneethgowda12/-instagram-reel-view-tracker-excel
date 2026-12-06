import sys
import time
from typing import Dict, List, Optional, Tuple

from rich.console import Console
from rich.table import Table
from rich.progress import Progress, SpinnerColumn, TextColumn, BarColumn, TimeRemainingColumn

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    except Exception:
        pass

from config import Config
from excel_handler import ExcelHandler, ReelRow, FLAGGED_SHEET_NAME, MEDIANS_SHEET_NAME
from apify_service import ApifyScraperService, ScrapedMetrics
from engagement_handler import (
    BotEvaluation,
    BotThresholds,
    EngagementBotHandler,
    ReelSnapshot,
)

console = Console(force_terminal=True, legacy_windows=False)


class ReelTrackerPipeline:
    def __init__(
        self,
        excel_path: str,
        api_token: Optional[str] = None,
        actor_id: Optional[str] = None,
        batch_size: Optional[int] = None,
        skip_completed: bool = True,
        output_path: Optional[str] = None,
        dry_run: bool = False,
        analyze_only: bool = False,
        payout_cap: Optional[int] = None,
    ):
        self.excel_path = excel_path
        self.api_token = api_token or Config.APIFY_API_TOKEN
        self.actor_id = actor_id or Config.APIFY_ACTOR_ID
        self.batch_size = batch_size or Config.BATCH_SIZE
        self.skip_completed = skip_completed
        self.output_path = output_path
        self.dry_run = dry_run
        self.analyze_only = analyze_only

        thresholds = BotThresholds(
            payout_cap_views=payout_cap if payout_cap is not None else (Config.PAYOUT_CAP_VIEWS or None)
        )
        self.engagement_handler = EngagementBotHandler(thresholds=thresholds)

        self.excel_handler = ExcelHandler(self.excel_path)
        if not self.dry_run and not self.analyze_only:
            if not self.api_token:
                raise ValueError("Apify API Token is missing. Set APIFY_API_TOKEN in .env or pass --token.")
            self.apify_service = ApifyScraperService(
                api_token=self.api_token,
                actor_id=self.actor_id,
            )
        else:
            self.apify_service = None

    def run(self) -> List[BotEvaluation]:
        console.print(f"\n[bold cyan]🚀 Starting Instagram Reel View & Bot Tracker Pipeline[/bold cyan]")
        console.print(f"[dim]Excel File:[/dim] {self.excel_path}")
        console.print(f"[dim]Batch Size:[/dim] {self.batch_size} URLs/batch")
        console.print(f"[dim]Resume/Skip Completed:[/dim] {self.skip_completed}")
        console.print(f"[dim]Analyze Only:[/dim] {self.analyze_only}")
        console.print(f"[dim]Dry Run Mode:[/dim] {self.dry_run}\n")

        # Load prior snapshots and historical creator medians before updating cells
        prior_snapshots = self.excel_handler.load_snapshots()
        historical_medians = self.excel_handler.load_historical_creator_medians()

        # 1. Create a backup of the Excel workbook
        backup_file = self.excel_handler.create_backup()
        console.print(f"[green]✔ Created safety backup:[/green] {backup_file}\n")

        # 2. Extract rows to process
        all_rows = self.excel_handler.get_reel_rows(skip_completed=False)
        pending_rows = self.excel_handler.get_reel_rows(skip_completed=self.skip_completed)

        console.print(f"[bold]Total Reel Links Found:[/bold] {len(all_rows)}")
        console.print(f"[bold]Links To Scrape:[/bold] {0 if self.analyze_only else len(pending_rows)}")

        if self.dry_run:
            console.print("\n[bold yellow]🔍 DRY RUN PREVIEW (No Apify credits will be used):[/bold yellow]")
            sample_table = Table(title="Sample Detected Reels")
            sample_table.add_column("Row", style="cyan", width=6)
            sample_table.add_column("Shortcode", style="magenta")
            sample_table.add_column("Normalized URL", style="green")

            for r in pending_rows[:10]:
                sample_table.add_row(str(r.row_idx), r.shortcode, r.normalized_url)

            console.print(sample_table)
            if len(pending_rows) > 10:
                console.print(f"[dim]... and {len(pending_rows) - 10} more rows.[/dim]")
            return []

        total_scraped = 0
        total_errors = 0

        if not self.analyze_only and pending_rows:
            batches: List[List[ReelRow]] = [
                pending_rows[i:i + self.batch_size]
                for i in range(0, len(pending_rows), self.batch_size)
            ]
            console.print(f"[bold]Processing {len(batches)} batches...[/bold]\n")

            with Progress(
                SpinnerColumn(),
                TextColumn("[progress.description]{task.description}"),
                BarColumn(),
                TextColumn("[progress.percentage]{task.percentage:>3.0f}%"),
                TimeRemainingColumn(),
                console=console,
            ) as progress:
                task = progress.add_task("[cyan]Tracking Reel Views & Engagement...", total=len(pending_rows))

                for batch_num, batch in enumerate(batches, 1):
                    batch_urls = [r.normalized_url for r in batch]
                    progress.update(task, description=f"[cyan]Scraping Batch {batch_num}/{len(batches)} ({len(batch)} URLs)...")

                    try:
                        results = self.apify_service.scrape_batch(
                            urls=batch_urls,
                            max_retries=Config.MAX_RETRIES,
                        )

                        for r in batch:
                            metric: Optional[ScrapedMetrics] = results.get(r.shortcode)
                            if metric and metric.status == "Success":
                                self.excel_handler.update_row_metrics(
                                    row_idx=r.row_idx,
                                    views=metric.views,
                                    likes=metric.likes,
                                    comments=metric.comments,
                                    shares=metric.shares,
                                    saves=metric.saves,
                                    creator=metric.creator,
                                    status="Success",
                                )
                                total_scraped += 1
                            elif metric:
                                self.excel_handler.update_row_metrics(
                                    row_idx=r.row_idx,
                                    likes=metric.likes,
                                    comments=metric.comments,
                                    shares=metric.shares,
                                    saves=metric.saves,
                                    creator=metric.creator,
                                    status=metric.status,
                                )
                                total_errors += 1
                            else:
                                self.excel_handler.update_row_metrics(
                                    row_idx=r.row_idx,
                                    status="Not Found",
                                )
                                total_errors += 1

                        self.excel_handler.save(self.output_path)

                    except Exception as e:
                        console.print(f"\n[red]❌ Batch {batch_num} failed with error:[/red] {e}")
                        for r in batch:
                            self.excel_handler.update_row_metrics(
                                row_idx=r.row_idx,
                                status=f"Batch Error: {str(e)[:30]}",
                            )
                            total_errors += 1
                        self.excel_handler.save(self.output_path)

                    progress.advance(task, advance=len(batch))
                    time.sleep(Config.BATCH_DELAY_SECONDS)
        elif not self.analyze_only and not pending_rows:
            console.print("[yellow]All rows are already scraped. Running engagement & bot risk evaluation...[/yellow]")

        # 3. Run Engagement & Whop-style Bot Detection across all rows
        evaluations = self._run_engagement_and_bot_analysis(prior_snapshots, historical_medians)
        saved_path = self.excel_handler.save(self.output_path)

        # Final Summary
        console.print(f"\n[bold green]✅ Pipeline Completed Successfully![/bold green]")
        if not self.analyze_only:
            console.print(f"[bold]Successfully Scraped Metrics for:[/bold] [green]{total_scraped}[/green] reels")
            if total_errors > 0:
                console.print(f"[bold]Errors/Unavailable:[/bold] [yellow]{total_errors}[/yellow] reels")

        self._print_bot_summary(evaluations)
        console.print(f"[bold]Updated Excel File:[/bold] {saved_path}")
        console.print(f"[dim]Review Tabs Updated: '{FLAGGED_SHEET_NAME}', '{MEDIANS_SHEET_NAME}'[/dim]\n")
        return evaluations

    def _run_engagement_and_bot_analysis(
        self,
        prior_snapshots: Dict[str, ReelSnapshot],
        historical_medians: Dict[str, Tuple[float, int]],
    ) -> List[BotEvaluation]:
        """Evaluates engagement rates and bot risk flags across all tracked reels."""
        metric_inputs = self.excel_handler.read_metrics_for_evaluation(snapshots=prior_snapshots)
        if not metric_inputs:
            return []

        evaluations, baselines = self.engagement_handler.evaluate_batch(
            items=metric_inputs,
            historical_creator_medians=historical_medians,
        )
        self.excel_handler.write_bot_evaluations(evaluations, baselines)
        return evaluations

    def _print_bot_summary(self, evaluations: List[BotEvaluation]) -> None:
        if not evaluations:
            return

        high_risk = [e for e in evaluations if e.bot_flag == "HIGH_RISK"]
        review = [e for e in evaluations if e.bot_flag == "REVIEW"]
        low_risk = [e for e in evaluations if e.bot_flag == "LOW_RISK"]

        console.print(
            f"[bold]Bot Risk Summary:[/bold] "
            f"[red]Potential Bot: {len(high_risk)}[/red] | "
            f"[yellow]Needs Review: {len(review)}[/yellow] | "
            f"[green]Clean: {len(low_risk)}[/green]"
        )

        flagged = sorted(high_risk + review, key=lambda e: e.bot_risk_score or 0, reverse=True)
        if flagged:
            table = Table(title="Flagged Reels (Hold for Human Review)")
            table.add_column("Row", style="cyan", width=5)
            table.add_column("Creator", style="magenta")
            table.add_column("Views", justify="right")
            table.add_column("ER %", justify="right")
            table.add_column("Score", justify="right")
            table.add_column("Flag", style="bold")
            table.add_column("Signals")

            for ev in flagged[:10]:
                flag_color = "red" if ev.bot_flag == "HIGH_RISK" else "yellow"
                table.add_row(
                    str(ev.row_idx),
                    ev.creator or "Unknown",
                    f"{ev.views:,}" if ev.views is not None else "-",
                    f"{ev.engagement_rate_pct:.2f}%" if ev.engagement_rate_pct is not None else "-",
                    str(ev.bot_risk_score or 0),
                    f"[{flag_color}]{ev.display_flag}[/{flag_color}]",
                    ev.signals_summary,
                )
            console.print(table)
