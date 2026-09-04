import sys
import time
from pathlib import Path
from typing import List, Optional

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
from excel_handler import ExcelHandler, ReelRow
from apify_service import ApifyScraperService, ScrapedMetrics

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
        dry_run: bool = False
    ):
        self.excel_path = excel_path
        self.api_token = api_token or Config.APIFY_API_TOKEN
        self.actor_id = actor_id or Config.APIFY_ACTOR_ID
        self.batch_size = batch_size or Config.BATCH_SIZE
        self.skip_completed = skip_completed
        self.output_path = output_path
        self.dry_run = dry_run

        self.excel_handler = ExcelHandler(self.excel_path)
        if not self.dry_run:
            if not self.api_token:
                raise ValueError("Apify API Token is missing. Set APIFY_API_TOKEN in .env or pass --token.")
            self.apify_service = ApifyScraperService(
                api_token=self.api_token,
                actor_id=self.actor_id
            )
        else:
            self.apify_service = None

    def run(self) -> None:
        console.print(f"\n[bold cyan]🚀 Starting Instagram Reel View Tracker Pipeline[/bold cyan]")
        console.print(f"[dim]Excel File:[/dim] {self.excel_path}")
        console.print(f"[dim]Batch Size:[/dim] {self.batch_size} URLs/batch")
        console.print(f"[dim]Resume/Skip Completed:[/dim] {self.skip_completed}")
        console.print(f"[dim]Dry Run Mode:[/dim] {self.dry_run}\n")

        # 1. Create a backup of the Excel workbook
        backup_file = self.excel_handler.create_backup()
        console.print(f"[green]✔ Created safety backup:[/green] {backup_file}\n")

        # 2. Extract rows to process
        all_rows = self.excel_handler.get_reel_rows(skip_completed=False)
        pending_rows = self.excel_handler.get_reel_rows(skip_completed=self.skip_completed)

        console.print(f"[bold]Total Reel Links Found:[/bold] {len(all_rows)}")
        console.print(f"[bold]Links To Process:[/bold] {len(pending_rows)}")

        if not pending_rows:
            console.print("[yellow]All rows are already tracked and completed. Nothing to scrape![/yellow]")
            return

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
            return

        # 3. Chunk into batches
        batches: List[List[ReelRow]] = [
            pending_rows[i:i + self.batch_size]
            for i in range(0, len(pending_rows), self.batch_size)
        ]
        console.print(f"[bold]Processing {len(batches)} batches...[/bold]\n")

        total_scraped = 0
        total_errors = 0

        with Progress(
            SpinnerColumn(),
            TextColumn("[progress.description]{task.description}"),
            BarColumn(),
            TextColumn("[progress.percentage]{task.percentage:>3.0f}%"),
            TimeRemainingColumn(),
            console=console
        ) as progress:
            task = progress.add_task("[cyan]Tracking Reel Views...", total=len(pending_rows))

            for batch_num, batch in enumerate(batches, 1):
                batch_urls = [r.normalized_url for r in batch]
                progress.update(task, description=f"[cyan]Scraping Batch {batch_num}/{len(batches)} ({len(batch)} URLs)...")

                try:
                    results = self.apify_service.scrape_batch(
                        urls=batch_urls,
                        max_retries=Config.MAX_RETRIES
                    )

                    # Update rows in Excel handler
                    for r in batch:
                        metric: Optional[ScrapedMetrics] = results.get(r.shortcode)
                        if metric and metric.status == "Success":
                            self.excel_handler.update_row_metrics(
                                row_idx=r.row_idx,
                                views=metric.views,
                                status="Success"
                            )
                            total_scraped += 1
                        elif metric:
                            self.excel_handler.update_row_metrics(
                                row_idx=r.row_idx,
                                status=metric.status
                            )
                            total_errors += 1
                        else:
                            self.excel_handler.update_row_metrics(
                                row_idx=r.row_idx,
                                status="Not Found"
                            )
                            total_errors += 1

                    # Incremental save after each batch to prevent data loss
                    self.excel_handler.save(self.output_path)

                except Exception as e:
                    console.print(f"\n[red]❌ Batch {batch_num} failed with error:[/red] {e}")
                    for r in batch:
                        self.excel_handler.update_row_metrics(
                            row_idx=r.row_idx,
                            status=f"Batch Error: {str(e)[:30]}"
                        )
                        total_errors += 1
                    self.excel_handler.save(self.output_path)

                progress.advance(task, advance=len(batch))
                time.sleep(Config.BATCH_DELAY_SECONDS)

        # Final Summary
        saved_file = self.output_path or self.excel_path
        console.print(f"\n[bold green]✅ Pipeline Completed Successfully![/bold green]")
        console.print(f"[bold]Successfully Updated Views for:[/bold] [green]{total_scraped}[/green] reels")
        if total_errors > 0:
            console.print(f"[bold]Errors/Unavailable:[/bold] [yellow]{total_errors}[/yellow] reels")
        console.print(f"[bold]Updated Excel File:[/bold] {saved_file}\n")
