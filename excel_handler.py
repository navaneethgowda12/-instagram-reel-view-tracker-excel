"""
Excel Handler for reading Instagram Reel URLs, keeping the main sheet clean with
only 3 added columns (Views, Engagement Rate, Flag), and maintaining the separate
Flagged Botted Reels, Creator Medians, and Snapshot History tabs.
"""
from dataclasses import dataclass
from datetime import datetime
import shutil
from pathlib import Path
from typing import Dict, List, Optional, Tuple, Any

import openpyxl
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

from url_utils import extract_shortcode, normalize_reel_url, is_valid_instagram_url
from config import Config
from engagement_handler import (
    BotEvaluation,
    CreatorBaseline,
    ReelMetricsInput,
    ReelSnapshot,
)


FLAGGED_SHEET_NAME = "Flagged Botted Reels"
MEDIANS_SHEET_NAME = "Creator Medians"
SNAPSHOT_SHEET_NAME = "Snapshot History"
GENERATED_SHEETS = {FLAGGED_SHEET_NAME, MEDIANS_SHEET_NAME, SNAPSHOT_SHEET_NAME}

HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(bold=True, color="FFFFFF")
HEADER_ALIGN = Alignment(horizontal="center", vertical="center")
CELL_BORDER = Border(
    left=Side(style="thin", color="D9E1F2"),
    right=Side(style="thin", color="D9E1F2"),
    top=Side(style="thin", color="D9E1F2"),
    bottom=Side(style="thin", color="D9E1F2"),
)

FLAG_STYLES = {
    "HIGH_RISK": (
        PatternFill(start_color="FADBD8", end_color="FADBD8", fill_type="solid"),
        Font(bold=True, color="922B21"),
    ),
    "REVIEW": (
        PatternFill(start_color="FCF3CF", end_color="FCF3CF", fill_type="solid"),
        Font(bold=True, color="9A7D0A"),
    ),
    "LOW_RISK": (
        PatternFill(start_color="D5F5E3", end_color="D5F5E3", fill_type="solid"),
        Font(bold=True, color="1E8449"),
    ),
    "INSUFFICIENT_DATA": (
        PatternFill(start_color="EAEDED", end_color="EAEDED", fill_type="solid"),
        Font(color="566573"),
    ),
}

# Previous verbose output columns to clean up if migrating an older sheet
_LEGACY_MANAGED_COLS = {
    "creator",
    "plays",
    "likes",
    "comments",
    "shares",
    "saves",
    "engagement",
    "engagement rate (%)",
    "er basis",
    "bot risk score",
    "bot flag",
    "bot signals",
    "status",
    "last updated",
}

_COMPLETED_FLAG_LABELS = {
    "potential bot",
    "needs review",
    "clean",
    "likes hidden",
    "high_risk",
    "review",
    "low_risk",
    "success",
}


def _to_optional_int(value: Any) -> Optional[int]:
    """Parses numeric cell values into int, returning None for empty, '-', or invalid values."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return int(value)
    text = str(value).strip().replace(",", "")
    if not text or text == "-":
        return None
    try:
        return int(float(text))
    except ValueError:
        return None


def _style_header_cell(cell: Any) -> None:
    cell.font = HEADER_FONT
    cell.fill = HEADER_FILL
    cell.alignment = HEADER_ALIGN
    cell.border = CELL_BORDER


def _style_flag_cell(cell: Any, flag_key: str) -> None:
    style = FLAG_STYLES.get(flag_key, FLAG_STYLES["INSUFFICIENT_DATA"])
    cell.fill, cell.font = style
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = CELL_BORDER


def _auto_fit_columns(
    ws: Worksheet,
    min_row: int = 1,
    min_width: int = 12,
    max_width: int = 48,
    col_overrides: Optional[Dict[int, int]] = None,
) -> None:
    """Sets readable column widths without letting merged banner rows distort columns."""
    overrides = col_overrides or {}
    for col_idx in range(1, ws.max_column + 1):
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        if col_idx in overrides:
            ws.column_dimensions[col_letter].width = overrides[col_idx]
            continue

        longest = 0
        for row_idx in range(min_row, ws.max_row + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is not None:
                longest = max(longest, len(str(val)))

        if longest > 0:
            ws.column_dimensions[col_letter].width = min(max(longest + 4, min_width), max_width)


@dataclass
class ReelRow:
    row_idx: int
    raw_url: str
    normalized_url: str
    shortcode: str
    existing_views: Optional[Any] = None
    status: Optional[str] = None
    creator: Optional[str] = None


class ExcelHandler:
    # Strictly 3 additional columns on the main tracking sheet
    OUTPUT_COLUMNS = [
        "Views",
        "Engagement Rate",
        "Flag",
    ]

    CREATOR_COL_ALIASES = ("creator", "account", "username", "handle", "ig handle", "author", "pages", "page")

    def __init__(self, file_path: str, sheet_name: Optional[str] = None):
        self.file_path = Path(file_path)
        if not self.file_path.exists():
            raise FileNotFoundError(f"Excel file not found at: {self.file_path}")

        self.sheet_name = sheet_name
        self.wb: openpyxl.Workbook = openpyxl.load_workbook(self.file_path)
        self.ws: Worksheet = self._resolve_main_worksheet(sheet_name)
        self.header_row_idx = 1
        self.col_indices: Dict[str, int] = {}
        self.url_col_idx: Optional[int] = None
        self._scraped_cache: Dict[int, Dict[str, Any]] = {}
        self._detect_headers_and_columns()
        self._cache_existing_legacy_metrics()

    def _resolve_main_worksheet(self, sheet_name: Optional[str]) -> Worksheet:
        if sheet_name and sheet_name in self.wb.sheetnames:
            return self.wb[sheet_name]
        active = self.wb.active
        if active.title not in GENERATED_SHEETS:
            return active
        for name in self.wb.sheetnames:
            if name not in GENERATED_SHEETS:
                return self.wb[name]
        return active

    def _detect_headers_and_columns(self) -> None:
        """Inspects headers and detects the URL column and existing metric columns."""
        self.col_indices = {}
        for col_idx in range(1, self.ws.max_column + 1):
            cell_val = self.ws.cell(row=self.header_row_idx, column=col_idx).value
            if cell_val is not None:
                header_name = str(cell_val).strip()
                self.col_indices[header_name.lower()] = col_idx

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

    def _cache_existing_legacy_metrics(self) -> None:
        """
        Captures any existing scraped metrics from older multi-column runs before
        cleaning up extra columns from the main sheet.
        """
        if not any(col in self.col_indices for col in _LEGACY_MANAGED_COLS):
            return

        for row_idx in range(self.header_row_idx + 1, self.ws.max_row + 1):
            url_val = self.ws.cell(row=row_idx, column=self.url_col_idx).value
            if not url_val or not extract_shortcode(str(url_val)):
                continue

            entry: Dict[str, Any] = {}
            for key in ("views", "likes", "comments", "shares", "saves"):
                if key in self.col_indices:
                    val = _to_optional_int(self.ws.cell(row=row_idx, column=self.col_indices[key]).value)
                    if val is not None:
                        entry[key] = val

            creator_val = self._get_creator_from_row(row_idx)
            if creator_val:
                entry["creator"] = creator_val

            for status_key in ("status", "flag", "bot flag"):
                if status_key in self.col_indices:
                    st = self.ws.cell(row=row_idx, column=self.col_indices[status_key]).value
                    if st is not None and str(st).strip():
                        entry["status"] = str(st).strip()
                        break

            if entry:
                self._scraped_cache[row_idx] = entry

    def _last_non_empty_column(self) -> int:
        """Finds the rightmost column index containing any header or cell value."""
        last_col = self.url_col_idx or 0
        for col_idx in range(1, self.ws.max_column + 1):
            for row_idx in range(1, min(self.ws.max_row + 1, 50)):
                val = self.ws.cell(row=row_idx, column=col_idx).value
                if val is not None and str(val).strip() != "":
                    last_col = max(last_col, col_idx)
                    break
        return last_col

    def ensure_output_columns(self) -> Dict[str, int]:
        """
        Ensures only the 3 requested output columns (Views, Engagement Rate, Flag)
        exist on the main sheet, removing older verbose columns if present.
        """
        # Remove older verbose columns if migrating from an earlier run
        # Keep 'creator' if it appears before the URL column (user-supplied input column)
        cols_to_delete = sorted(
            [
                idx
                for name, idx in self.col_indices.items()
                if name in _LEGACY_MANAGED_COLS
                and not (name == "creator" and self.url_col_idx and idx < self.url_col_idx)
            ],
            reverse=True,
        )
        if cols_to_delete:
            for col_idx in cols_to_delete:
                self.ws.delete_cols(col_idx)
            self._detect_headers_and_columns()

        mapping = {}
        next_col_idx = self._last_non_empty_column() + 1
        for out_col in self.OUTPUT_COLUMNS:
            col_key = out_col.lower()
            if col_key in self.col_indices:
                col_idx = self.col_indices[col_key]
                _style_header_cell(self.ws.cell(row=self.header_row_idx, column=col_idx))
                mapping[out_col] = col_idx
            else:
                cell = self.ws.cell(row=self.header_row_idx, column=next_col_idx, value=out_col)
                _style_header_cell(cell)
                self.col_indices[col_key] = next_col_idx
                mapping[out_col] = next_col_idx
                next_col_idx += 1

        return mapping

    def _get_creator_from_row(self, row_idx: int) -> Optional[str]:
        for alias in self.CREATOR_COL_ALIASES:
            col_idx = self.col_indices.get(alias)
            if col_idx:
                val = self.ws.cell(row=row_idx, column=col_idx).value
                if val is not None and str(val).strip():
                    return str(val).strip().lstrip("@")
        return None

    def get_reel_rows(self, skip_completed: bool = False) -> List[ReelRow]:
        """
        Extracts all valid Instagram reel rows from the worksheet.

        Args:
            skip_completed: If True, skips rows that already have valid Views and completed Flag.
        """
        out_cols = self.ensure_output_columns()
        views_col = out_cols.get("Views")
        flag_col = out_cols.get("Flag")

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
            flag_val = self.ws.cell(row=row_idx, column=flag_col).value if flag_col else None
            numeric_views = _to_optional_int(existing_views)
            flag_lower = str(flag_val or "").strip().lower()

            if skip_completed and numeric_views is not None and (not flag_lower or flag_lower in _COMPLETED_FLAG_LABELS):
                continue

            cached = self._scraped_cache.get(row_idx, {})
            creator = self._get_creator_from_row(row_idx) or cached.get("creator")

            reel_rows.append(
                ReelRow(
                    row_idx=row_idx,
                    raw_url=raw_url,
                    normalized_url=norm_url,
                    shortcode=shortcode,
                    existing_views=numeric_views,
                    status=str(flag_val) if flag_val else cached.get("status"),
                    creator=creator,
                )
            )

        return reel_rows

    def update_row_metrics(
        self,
        row_idx: int,
        views: Optional[int] = None,
        likes: Optional[int] = None,
        comments: Optional[int] = None,
        shares: Optional[int] = None,
        saves: Optional[int] = None,
        creator: Optional[str] = None,
        status: str = "Success",
        timestamp: Optional[str] = None,
    ) -> None:
        """Updates Views & provisional Flag on the main sheet and caches full scraped metrics."""
        out_cols = self.ensure_output_columns()
        ts = timestamp or datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        entry = self._scraped_cache.setdefault(row_idx, {})
        if views is not None:
            entry["views"] = views
        if likes is not None:
            entry["likes"] = likes
        if comments is not None:
            entry["comments"] = comments
        if shares is not None:
            entry["shares"] = shares
        if saves is not None:
            entry["saves"] = saves
        if creator:
            entry["creator"] = creator
        entry["status"] = status
        entry["timestamp"] = ts

        views_cell = self.ws.cell(row=row_idx, column=out_cols["Views"])
        if views is not None:
            views_cell.value = views
            views_cell.number_format = "#,##0"
            views_cell.alignment = Alignment(horizontal="right", vertical="center")
        else:
            views_cell.value = "-"
            views_cell.alignment = Alignment(horizontal="center", vertical="center")
        views_cell.border = CELL_BORDER

        flag_cell = self.ws.cell(row=row_idx, column=out_cols["Flag"])
        if status and status.lower() != "success":
            flag_cell.value = status
            _style_flag_cell(flag_cell, "INSUFFICIENT_DATA")
        elif views is not None:
            flag_cell.value = "Pending Eval"
            _style_flag_cell(flag_cell, "INSUFFICIENT_DATA")

    def read_metrics_for_evaluation(
        self,
        snapshots: Optional[Dict[str, ReelSnapshot]] = None,
    ) -> List[ReelMetricsInput]:
        """
        Reads all reel rows with their latest metrics (from sheet + in-memory cache +
        Snapshot History) for engagement & bot evaluation.
        """
        out_cols = self.ensure_output_columns()
        snap_map = snapshots if snapshots is not None else self.load_snapshots()
        items: List[ReelMetricsInput] = []

        for row in self.get_reel_rows(skip_completed=False):
            r = row.row_idx
            cached = self._scraped_cache.get(r, {})
            prev_snap = snap_map.get(row.shortcode)

            sheet_views = _to_optional_int(self.ws.cell(row=r, column=out_cols["Views"]).value)
            views = cached.get("views") if "views" in cached else sheet_views
            if views is None and prev_snap is not None:
                views = prev_snap.views

            likes = cached.get("likes") if "likes" in cached else (prev_snap.likes if prev_snap else None)
            comments = cached.get("comments") if "comments" in cached else (prev_snap.comments if prev_snap else None)
            shares = cached.get("shares") if "shares" in cached else (prev_snap.shares if prev_snap else None)
            saves = cached.get("saves") if "saves" in cached else (prev_snap.saves if prev_snap else None)
            creator = row.creator or cached.get("creator") or (prev_snap.creator if prev_snap else None)
            status = cached.get("status") or row.status or (prev_snap.status if prev_snap else None)

            items.append(
                ReelMetricsInput(
                    row_idx=r,
                    shortcode=row.shortcode,
                    url=row.normalized_url,
                    creator=creator,
                    views=views,
                    likes=likes,
                    comments=comments,
                    shares=shares,
                    saves=saves,
                    status=status,
                    previous_snapshot=prev_snap,
                )
            )
        return items

    def write_bot_evaluations(
        self,
        evaluations: List[BotEvaluation],
        baselines: List[CreatorBaseline],
        timestamp: Optional[str] = None,
    ) -> None:
        """
        Writes the 3 clean columns (Views, Engagement Rate, Flag) to the main sheet,
        applies readable layout formatting, and updates the separate tabs.
        """
        out_cols = self.ensure_output_columns()
        ts = timestamp or datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        for ev in evaluations:
            r = ev.row_idx

            # 1. Views
            views_cell = self.ws.cell(row=r, column=out_cols["Views"])
            if ev.views is not None:
                views_cell.value = ev.views
                views_cell.number_format = "#,##0"
                views_cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                views_cell.value = "-"
                views_cell.alignment = Alignment(horizontal="center", vertical="center")
            views_cell.border = CELL_BORDER

            # 2. Engagement Rate
            er_cell = self.ws.cell(row=r, column=out_cols["Engagement Rate"])
            if ev.engagement_rate_pct is not None and ev.er_basis != "Partial (Likes Hidden)":
                er_cell.value = ev.engagement_rate_pct
                er_cell.number_format = '0.00"%"'
                er_cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                er_cell.value = "-"
                er_cell.alignment = Alignment(horizontal="center", vertical="center")
            er_cell.border = CELL_BORDER

            # 3. Flag (Potential Bot / Needs Review / Clean / Likes Hidden / Status)
            flag_cell = self.ws.cell(row=r, column=out_cols["Flag"], value=ev.display_flag)
            _style_flag_cell(flag_cell, ev.bot_flag)

        self._format_main_sheet(out_cols)
        self._write_flagged_reels_sheet(evaluations)
        self._write_creator_medians_sheet(baselines, ts)
        self._update_snapshot_history_sheet(evaluations, ts)

    def _format_main_sheet(self, out_cols: Dict[str, int]) -> None:
        """Fixes column widths, row heights, borders, and alignment for crisp readability."""
        max_col = max(self._last_non_empty_column(), max(out_cols.values()))

        # Style non-empty existing headers and normalize row heights & cell borders
        self.ws.row_dimensions[self.header_row_idx].height = 26
        for c in range(1, max_col + 1):
            h_cell = self.ws.cell(row=self.header_row_idx, column=c)
            if h_cell.value is not None and str(h_cell.value).strip():
                h_cell.font = HEADER_FONT
                h_cell.fill = HEADER_FILL
                h_cell.alignment = HEADER_ALIGN
            h_cell.border = CELL_BORDER

        for r in range(self.header_row_idx + 1, self.ws.max_row + 1):
            self.ws.row_dimensions[r].height = 22
            for c in range(1, max_col + 1):
                cell = self.ws.cell(row=r, column=c)
                cell.border = CELL_BORDER
                if c not in out_cols.values():
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)

        overrides: Dict[int, int] = {
            out_cols["Views"]: 15,
            out_cols["Engagement Rate"]: 18,
            out_cols["Flag"]: 24,
        }
        if self.url_col_idx:
            overrides[self.url_col_idx] = 50

        _auto_fit_columns(self.ws, min_row=1, min_width=14, max_width=36, col_overrides=overrides)
        self.ws.freeze_panes = "A2"

    def _load_existing_review_notes(self) -> Dict[str, Tuple[str, str]]:
        """Preserves manual Review Decision and Reviewer Notes across runs."""
        preserved: Dict[str, Tuple[str, str]] = {}
        if FLAGGED_SHEET_NAME not in self.wb.sheetnames:
            return preserved

        ws = self.wb[FLAGGED_SHEET_NAME]
        header_row = None
        col_map: Dict[str, int] = {}
        for r in range(1, min(ws.max_row + 1, 10)):
            row_vals = [str(ws.cell(row=r, column=c).value or "").strip().lower() for c in range(1, ws.max_column + 1)]
            if "reel url" in row_vals and ("flag" in row_vals or "bot flag" in row_vals):
                header_row = r
                for c_idx, name in enumerate(row_vals, 1):
                    if name:
                        col_map[name] = c_idx
                break

        if not header_row:
            return preserved

        url_c = col_map.get("reel url")
        dec_c = col_map.get("review decision")
        notes_c = col_map.get("reviewer notes")
        if not url_c:
            return preserved

        for r in range(header_row + 1, ws.max_row + 1):
            url_val = ws.cell(row=r, column=url_c).value
            if not url_val:
                continue
            sc = extract_shortcode(str(url_val)) or str(url_val).strip()
            decision = str(ws.cell(row=r, column=dec_c).value or "Pending Review").strip() if dec_c else "Pending Review"
            notes = str(ws.cell(row=r, column=notes_c).value or "").strip() if notes_c else ""
            preserved[sc] = (decision, notes)
        return preserved

    def _write_flagged_reels_sheet(self, evaluations: List[BotEvaluation]) -> None:
        """Creates/refreshes the separate Flagged Botted Reels tab sorted by Bot Risk Score."""
        preserved_reviews = self._load_existing_review_notes()

        if FLAGGED_SHEET_NAME in self.wb.sheetnames:
            del self.wb[FLAGGED_SHEET_NAME]
        ws = self.wb.create_sheet(title=FLAGGED_SHEET_NAME)

        evaluated = [e for e in evaluations if e.bot_risk_score is not None]
        flagged = sorted(
            [e for e in evaluated if e.is_flagged],
            key=lambda e: (e.bot_risk_score or 0, e.views or 0),
            reverse=True,
        )
        high_risk_count = sum(1 for e in evaluated if e.bot_flag == "HIGH_RISK")
        review_count = sum(1 for e in evaluated if e.bot_flag == "REVIEW")
        low_risk_count = sum(1 for e in evaluated if e.bot_flag == "LOW_RISK")
        flagged_rate = round((len(flagged) / len(evaluated)) * 100, 1) if evaluated else 0.0

        ws.merge_cells("A1:J1")
        ws.merge_cells("A2:J2")
        ws.row_dimensions[1].height = 26
        ws.row_dimensions[2].height = 20
        ws.row_dimensions[3].height = 20

        ws.cell(row=1, column=1, value="Flagged Botted Reels — Human Review Queue").font = Font(bold=True, size=13, color="1F4E78")
        ws.cell(
            row=2,
            column=1,
            value="Policy: Automated flags (Potential Bot >= 60, Needs Review 40-59) indicate a hold for human review, NOT an automatic rejection.",
        ).font = Font(italic=True, color="566573")

        summary_items = [
            ("Evaluated:", len(evaluated)),
            ("Potential Bot:", high_risk_count),
            ("Needs Review:", review_count),
            ("Clean:", low_risk_count),
            ("Flagged Rate:", f"{flagged_rate}%"),
        ]
        col_cursor = 1
        for label, val in summary_items:
            ws.cell(row=3, column=col_cursor, value=label).font = Font(bold=True)
            ws.cell(row=3, column=col_cursor + 1, value=val)
            col_cursor += 2

        headers = [
            "Row",
            "Creator",
            "Reel URL",
            "Views",
            "Likes",
            "Comments",
            "Engagement Rate",
            "Creator Median Views",
            "Bot Score",
            "Flag",
            "Bot Signals",
            "Review Decision",
            "Reviewer Notes",
        ]
        header_row = 5
        ws.row_dimensions[header_row].height = 26
        for c_idx, h in enumerate(headers, 1):
            _style_header_cell(ws.cell(row=header_row, column=c_idx, value=h))

        if not flagged:
            ws.row_dimensions[header_row + 1].height = 22
            ws.cell(
                row=header_row + 1,
                column=1,
                value="No reels currently flagged as Potential Bot or Needs Review.",
            ).font = Font(italic=True, color="1E8449")
        else:
            for offset, ev in enumerate(flagged, 1):
                r = header_row + offset
                ws.row_dimensions[r].height = 22
                decision, notes = preserved_reviews.get(ev.shortcode, ("Pending Review", ""))
                row_values = [
                    ev.row_idx,
                    ev.creator or "Unknown",
                    ev.url,
                    ev.views,
                    ev.likes if ev.likes is not None else "-",
                    ev.comments if ev.comments is not None else "-",
                    ev.engagement_rate_pct,
                    ev.creator_median_views if ev.creator_median_views is not None else "-",
                    ev.bot_risk_score,
                    ev.display_flag,
                    ev.signals_summary,
                    decision,
                    notes,
                ]
                for c_idx, val in enumerate(row_values, 1):
                    cell = ws.cell(row=r, column=c_idx, value=val)
                    cell.border = CELL_BORDER
                    cell.alignment = Alignment(vertical="center")
                    if c_idx in (4, 5, 6, 8) and isinstance(val, (int, float)):
                        cell.number_format = "#,##0"
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                    elif c_idx == 7 and val is not None:
                        cell.number_format = '0.00"%"'
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                    elif c_idx in (9, 10):
                        _style_flag_cell(cell, ev.bot_flag)

        ws.freeze_panes = "A6"
        _auto_fit_columns(
            ws,
            min_row=header_row,
            min_width=10,
            max_width=55,
            col_overrides={1: 8, 3: 46, 10: 16, 11: 48, 12: 20, 13: 24},
        )

    def _write_creator_medians_sheet(
        self,
        baselines: List[CreatorBaseline],
        timestamp: str,
    ) -> None:
        """Creates/updates the Creator Medians tab for account-level Rule 3 baselines."""
        if MEDIANS_SHEET_NAME in self.wb.sheetnames:
            del self.wb[MEDIANS_SHEET_NAME]
        ws = self.wb.create_sheet(title=MEDIANS_SHEET_NAME)

        headers = [
            "Creator",
            "Reels Tracked",
            "Median Views",
            "Median Engagement Rate",
            "Total Views",
            "Flagged Reels",
            "Last Updated",
        ]
        ws.row_dimensions[1].height = 26
        for c_idx, h in enumerate(headers, 1):
            _style_header_cell(ws.cell(row=1, column=c_idx, value=h))

        sorted_baselines = sorted(
            baselines,
            key=lambda b: (b.flagged_count, b.total_views),
            reverse=True,
        )
        for idx, b in enumerate(sorted_baselines, 2):
            ws.row_dimensions[idx].height = 22
            ws.cell(row=idx, column=1, value=b.creator).border = CELL_BORDER
            c2 = ws.cell(row=idx, column=2, value=b.reels_count)
            c2.number_format = "#,##0"
            c2.border = CELL_BORDER
            c3 = ws.cell(row=idx, column=3, value=b.median_views)
            if b.median_views is not None:
                c3.number_format = "#,##0"
            c3.border = CELL_BORDER
            c4 = ws.cell(row=idx, column=4, value=b.median_er_pct)
            if b.median_er_pct is not None:
                c4.number_format = '0.00"%"'
            c4.border = CELL_BORDER
            c5 = ws.cell(row=idx, column=5, value=b.total_views)
            c5.number_format = "#,##0"
            c5.border = CELL_BORDER
            c6 = ws.cell(row=idx, column=6, value=b.flagged_count)
            c6.number_format = "#,##0"
            c6.border = CELL_BORDER
            c7 = ws.cell(row=idx, column=7, value=timestamp)
            c7.border = CELL_BORDER

        ws.freeze_panes = "A2"
        _auto_fit_columns(ws, min_row=1, min_width=14, max_width=32)

    def load_historical_creator_medians(self) -> Dict[str, Tuple[float, int]]:
        """Loads stored per-creator median views from the Creator Medians tab."""
        medians: Dict[str, Tuple[float, int]] = {}
        if MEDIANS_SHEET_NAME not in self.wb.sheetnames:
            return medians

        ws = self.wb[MEDIANS_SHEET_NAME]
        for r in range(2, ws.max_row + 1):
            creator = ws.cell(row=r, column=1).value
            count = _to_optional_int(ws.cell(row=r, column=2).value)
            med_val = ws.cell(row=r, column=3).value
            if creator and count and med_val is not None:
                try:
                    medians[str(creator).strip().lstrip("@").lower()] = (float(med_val), count)
                except (TypeError, ValueError):
                    continue
        return medians

    def load_snapshots(self) -> Dict[str, ReelSnapshot]:
        """Loads prior reel snapshots from Snapshot History tab for Rule 4 and --analyze-only."""
        snapshots: Dict[str, ReelSnapshot] = {}
        if SNAPSHOT_SHEET_NAME not in self.wb.sheetnames:
            return snapshots

        ws = self.wb[SNAPSHOT_SHEET_NAME]
        headers = {
            str(ws.cell(row=1, column=c).value or "").strip().lower(): c
            for c in range(1, ws.max_column + 1)
        }
        sc_col = headers.get("shortcode", 1)
        creator_col = headers.get("creator")
        views_col = headers.get("views", 3)
        likes_col = headers.get("likes", 4)
        comments_col = headers.get("comments", 5)
        shares_col = headers.get("shares")
        saves_col = headers.get("saves")
        eng_col = headers.get("engagement", 6)
        status_col = headers.get("status")
        ts_col = headers.get("snapshot timestamp", 7)

        for r in range(2, ws.max_row + 1):
            sc = ws.cell(row=r, column=sc_col).value
            if not sc:
                continue
            shortcode = str(sc).strip()
            snapshots[shortcode] = ReelSnapshot(
                shortcode=shortcode,
                creator=str(ws.cell(row=r, column=creator_col).value or "").strip() or None if creator_col else None,
                views=_to_optional_int(ws.cell(row=r, column=views_col).value),
                likes=_to_optional_int(ws.cell(row=r, column=likes_col).value),
                comments=_to_optional_int(ws.cell(row=r, column=comments_col).value),
                shares=_to_optional_int(ws.cell(row=r, column=shares_col).value) if shares_col else None,
                saves=_to_optional_int(ws.cell(row=r, column=saves_col).value) if saves_col else None,
                engagement=_to_optional_int(ws.cell(row=r, column=eng_col).value),
                status=str(ws.cell(row=r, column=status_col).value or "").strip() or None if status_col else None,
                timestamp=str(ws.cell(row=r, column=ts_col).value or ""),
            )
        return snapshots

    def _update_snapshot_history_sheet(
        self,
        evaluations: List[BotEvaluation],
        timestamp: str,
    ) -> None:
        """
        Persists latest metric snapshots per shortcode (including Likes/Comments/Shares/Saves/Creator)
        so --analyze-only works cleanly and Rule 4 detects changes across re-scrapes.
        """
        existing = self.load_snapshots()
        merged: Dict[str, Tuple[str, Optional[str], Optional[int], Optional[int], Optional[int], Optional[int], Optional[int], Optional[int], Optional[str], str]] = {}

        url_by_sc: Dict[str, str] = {}
        if SNAPSHOT_SHEET_NAME in self.wb.sheetnames:
            old_ws = self.wb[SNAPSHOT_SHEET_NAME]
            for r in range(2, old_ws.max_row + 1):
                sc_val = old_ws.cell(row=r, column=1).value
                url_val = old_ws.cell(row=r, column=2).value
                if sc_val:
                    url_by_sc[str(sc_val).strip()] = str(url_val or "")

        for sc, snap in existing.items():
            merged[sc] = (
                url_by_sc.get(sc, normalize_reel_url(f"https://www.instagram.com/reel/{sc}/") or ""),
                snap.creator,
                snap.views,
                snap.likes,
                snap.comments,
                snap.shares,
                snap.saves,
                snap.engagement,
                snap.status,
                snap.timestamp or timestamp,
            )

        for ev in evaluations:
            if ev.views is None and ev.status is None:
                continue
            prev = existing.get(ev.shortcode)
            if (
                prev
                and prev.views == ev.views
                and prev.likes == ev.likes
                and prev.comments == ev.comments
                and prev.shares == ev.shares
                and prev.saves == ev.saves
                and prev.engagement == ev.engagement
                and prev.creator == ev.creator
                and prev.status == ev.status
            ):
                continue
            merged[ev.shortcode] = (
                ev.url,
                ev.creator,
                ev.views,
                ev.likes,
                ev.comments,
                ev.shares,
                ev.saves,
                ev.engagement,
                ev.status,
                timestamp,
            )

        if SNAPSHOT_SHEET_NAME in self.wb.sheetnames:
            del self.wb[SNAPSHOT_SHEET_NAME]
        ws = self.wb.create_sheet(title=SNAPSHOT_SHEET_NAME)

        headers = [
            "Shortcode",
            "Reel URL",
            "Creator",
            "Views",
            "Likes",
            "Comments",
            "Shares",
            "Saves",
            "Engagement",
            "Status",
            "Snapshot Timestamp",
        ]
        ws.row_dimensions[1].height = 26
        for c_idx, h in enumerate(headers, 1):
            _style_header_cell(ws.cell(row=1, column=c_idx, value=h))

        for r_idx, (sc, data) in enumerate(sorted(merged.items()), 2):
            ws.row_dimensions[r_idx].height = 22
            url, creator, views, likes, comments, shares, saves, engagement, status, snap_ts = data
            ws.cell(row=r_idx, column=1, value=sc).border = CELL_BORDER
            ws.cell(row=r_idx, column=2, value=url).border = CELL_BORDER
            ws.cell(row=r_idx, column=3, value=creator).border = CELL_BORDER
            for c_idx, val in ((4, views), (5, likes), (6, comments), (7, shares), (8, saves), (9, engagement)):
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                if val is not None:
                    cell.number_format = "#,##0"
                cell.border = CELL_BORDER
            ws.cell(row=r_idx, column=10, value=status).border = CELL_BORDER
            ws.cell(row=r_idx, column=11, value=snap_ts).border = CELL_BORDER

        ws.freeze_panes = "A2"
        _auto_fit_columns(ws, min_row=1, min_width=12, max_width=46)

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
            fallback_path = target_path.parent / f"{target_path.stem}_updated{target_path.suffix}"
            try:
                self.wb.save(fallback_path)
                return fallback_path
            except Exception:
                raise PermissionError(
                    f"Permission denied: '{target_path.name}' is currently open in Microsoft Excel. "
                    f"Please close Excel and try again."
                )
