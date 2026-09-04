"""
Excel Handler for reading Instagram Reel URLs, managing columns, and safely writing tracked metrics.
"""
from dataclasses import dataclass
from datetime import datetime
import os
import shutil
from pathlib import Path
from typing import Dict, List, Optional, Tuple, Any

import openpyxl
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.styles import Font, PatternFill, Alignment

from url_utils import extract_shortcode, normalize_reel_url, is_valid_instagram_url
from config import Config


@dataclass
class ReelRow:
    row_idx: int
    raw_url: str
    normalized_url: str
    shortcode: str
    existing_views: Optional[Any] = None
    status: Optional[str] = None


class ExcelHandler:
    # Standard output tracking columns (Only Views, Status, and Last Updated)
    OUTPUT_COLUMNS = [
        "Views",
        "Status",
        "Last Updated"
    ]

    def __init__(self, file_path: str, sheet_name: Optional[str] = None):
        self.file_path = Path(file_path)
        if not self.file_path.exists():
            raise FileNotFoundError(f"Excel file not found at: {self.file_path}")
        
        self.sheet_name = sheet_name
        self.wb: openpyxl.Workbook = openpyxl.load_workbook(self.file_path)
        self.ws: Worksheet = (
            self.wb[sheet_name] if sheet_name and sheet_name in self.wb.sheetnames
            else self.wb.active
        )
        self.header_row_idx = 1
        self.col_indices: Dict[str, int] = {}
        self.url_col_idx: Optional[int] = None
        self._detect_headers_and_columns()

    def _detect_headers_and_columns(self) -> None:
        """Inspects headers and detects the URL column and existing metric columns."""
        # Read header row (row 1)
        for col_idx in range(1, self.ws.max_column + 1):
            cell_val = self.ws.cell(row=self.header_row_idx, column=col_idx).value
            if cell_val is not None:
                header_name = str(cell_val).strip()
                self.col_indices[header_name.lower()] = col_idx

        # 1. Try finding URL column by common header names
        url_header_candidates = [
            "reel link", "reel url", "reels link", "reels url", "instagram link", 
            "instagram url", "reel", "link", "url", "post link", "post url", "ig link", "ig url"
        ]
        for candidate in url_header_candidates:
            for header_name, col_idx in self.col_indices.items():
                if candidate in header_name:
                    self.url_col_idx = col_idx
                    break
            if self.url_col_idx:
                break

        # 2. If not found by header, inspect content of each column (sample rows 2-30)
        if not self.url_col_idx:
            best_col = None
            max_matches = 0
            for col_idx in range(1, self.ws.max_column + 1):
                matches = 0
                for row_idx in range(2, min(self.ws.max_row + 1, 30)):
                    val = self.ws.cell(row=row_idx, column=col_idx).value
                    if val and is_valid_instagram_url(str(val)):
                        matches += 1
                if matches > max_matches:
                    max_matches = matches
                    best_col = col_idx
            
            if best_col and max_matches > 0:
                self.url_col_idx = best_col

        if not self.url_col_idx:
            raise ValueError(
                f"Could not automatically locate the Instagram Reel URL column in '{self.file_path.name}'. "
                f"Please ensure a column has headers like 'Reel Link' or 'URL', or contains valid Instagram links."
            )

    def ensure_output_columns(self) -> Dict[str, int]:
        """
        Ensures that output tracking columns (Views, Status, Last Updated)
        exist in the sheet header, and removes old legacy columns (Plays, Likes, Comments) if present.
        """
        # 1. Clean up legacy columns if user previously ran with them
        legacy_cols = ["plays", "likes", "comments"]
        for legacy in legacy_cols:
            if legacy in self.col_indices:
                col_idx_to_del = self.col_indices[legacy]
                self.ws.delete_cols(col_idx_to_del)
                # Re-index remaining columns
                self.col_indices = {}
                for c in range(1, self.ws.max_column + 1):
                    val = self.ws.cell(row=self.header_row_idx, column=c).value
                    if val is not None:
                        self.col_indices[str(val).strip().lower()] = c

        # 2. Ensure Views, Status, Last Updated exist
        mapping = {}
        for out_col in self.OUTPUT_COLUMNS:
            col_key = out_col.lower()
            if col_key in self.col_indices:
                mapping[out_col] = self.col_indices[col_key]
            else:
                # Find the next available column index
                new_col_idx = self.ws.max_column + 1
                cell = self.ws.cell(row=self.header_row_idx, column=new_col_idx, value=out_col)
                
                # Apply header styling
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
                cell.alignment = Alignment(horizontal="center", vertical="center")
                
                self.col_indices[col_key] = new_col_idx
                mapping[out_col] = new_col_idx
        
        return mapping

    def get_reel_rows(self, skip_completed: bool = False) -> List[ReelRow]:
        """
        Extracts all valid Instagram reel rows from the worksheet.
        
        Args:
            skip_completed: If True, skips rows that already have non-empty Views and Success status.
        """
        out_cols = self.ensure_output_columns()
        views_col = out_cols.get("Views")
        status_col = out_cols.get("Status")

        reel_rows: List[ReelRow] = []
        for row_idx in range(self.header_row_idx + 1, self.ws.max_row + 1):
            cell_val = self.ws.cell(row=row_idx, column=self.url_col_idx).value
            if not cell_val:
                continue

            raw_url = str(cell_val).strip()
            shortcode = extract_shortcode(raw_url)
            if not shortcode:
                continue

            norm_url = normalize_reel_url(raw_url)
            existing_views = self.ws.cell(row=row_idx, column=views_col).value if views_col else None
            status_val = self.ws.cell(row=row_idx, column=status_col).value if status_col else None

            # Skip completed if requested and valid data exists
            if skip_completed and existing_views is not None and str(existing_views).strip() != "" and str(status_val).lower() == "success":
                continue

            reel_rows.append(
                ReelRow(
                    row_idx=row_idx,
                    raw_url=raw_url,
                    normalized_url=norm_url,
                    shortcode=shortcode,
                    existing_views=existing_views,
                    status=str(status_val) if status_val else None,
                )
            )

        return reel_rows

    def update_row_metrics(
        self,
        row_idx: int,
        views: Optional[int] = None,
        status: str = "Success",
        timestamp: Optional[str] = None
    ) -> None:
        """Updates metric columns for a specific row index."""
        out_cols = self.ensure_output_columns()
        if timestamp is None:
            timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        if views is not None:
            self.ws.cell(row=row_idx, column=out_cols["Views"], value=views)
        
        self.ws.cell(row=row_idx, column=out_cols["Status"], value=status)
        self.ws.cell(row=row_idx, column=out_cols["Last Updated"], value=timestamp)

    def create_backup(self) -> Path:
        """Creates a timestamped backup before modifying the workbook."""
        backup_dir = Config.BACKUP_DIR
        backup_dir.mkdir(parents=True, exist_ok=True)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_path = backup_dir / f"{self.file_path.stem}_backup_{timestamp}{self.file_path.suffix}"
        shutil.copy2(self.file_path, backup_path)
        return backup_path

    def save(self, output_path: Optional[str] = None) -> Path:
        """Saves the workbook safely. If the file is locked by Excel, saves to fallback _updated.xlsx."""
        target_path = Path(output_path) if output_path else self.file_path
        try:
            self.wb.save(target_path)
            return target_path
        except PermissionError:
            # File is locked by Excel
            fallback_path = target_path.parent / f"{target_path.stem}_updated{target_path.suffix}"
            try:
                self.wb.save(fallback_path)
                return fallback_path
            except Exception as e:
                raise PermissionError(
                    f"Permission denied: '{target_path.name}' is currently open in Microsoft Excel. "
                    f"Please close Excel and try again."
                )
