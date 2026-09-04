"""
Unit and Integration Tests for Instagram Reel View Tracking System.
"""
import os
import shutil
import tempfile
from pathlib import Path
import openpyxl
import pytest

from url_utils import extract_shortcode, normalize_reel_url, is_valid_instagram_url
from excel_handler import ExcelHandler, ReelRow
from apify_service import ApifyScraperService, ScrapedMetrics
from tracker import ReelTrackerPipeline


class TestUrlUtils:
    def test_extract_shortcode(self):
        urls = {
            "https://www.instagram.com/reel/C7xyz123/?igsh=MWQ1": "C7xyz123",
            "https://instagram.com/p/DFabc_456/": "DFabc_456",
            "https://www.instagram.com/reels/Xyz-890": "Xyz-890",
            "http://instagr.am/p/TEST_123": "TEST_123",
        }
        for url, expected in urls.items():
            assert extract_shortcode(url) == expected

    def test_normalize_reel_url(self):
        raw = "https://instagram.com/p/DF12345/?utm_source=ig_web_button_share_sheet&igsh=abc"
        expected = "https://www.instagram.com/reel/DF12345/"
        assert normalize_reel_url(raw) == expected

    def test_invalid_urls(self):
        assert extract_shortcode("https://google.com") is None
        assert extract_shortcode("not_a_url") is None
        assert extract_shortcode("") is None
        assert not is_valid_instagram_url("https://facebook.com/reel/123")


class TestExcelHandler:
    @pytest.fixture
    def sample_excel_file(self):
        temp_dir = tempfile.mkdtemp()
        file_path = Path(temp_dir) / "test_reels.xlsx"
        
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Reels"
        
        # Headers
        ws.append(["ID", "Title", "Reel Link", "Notes"])
        
        # Rows
        ws.append([1, "Sample 1", "https://www.instagram.com/reel/C1111111/?igsh=1", "Test note 1"])
        ws.append([2, "Sample 2", "https://www.instagram.com/p/C2222222/", "Test note 2"])
        ws.append([3, "Sample 3", "https://www.instagram.com/reel/C3333333/", "Test note 3"])
        ws.append([4, "Empty row", None, "No link"])
        
        wb.save(file_path)
        yield file_path
        shutil.rmtree(temp_dir, ignore_errors=True)

    def test_auto_detection_and_parsing(self, sample_excel_file):
        handler = ExcelHandler(str(sample_excel_file))
        assert handler.url_col_idx == 3  # "Reel Link" column
        
        rows = handler.get_reel_rows(skip_completed=False)
        assert len(rows) == 3
        assert rows[0].shortcode == "C1111111"
        assert rows[1].shortcode == "C2222222"
        assert rows[2].shortcode == "C3333333"

    def test_ensure_columns_and_update(self, sample_excel_file):
        handler = ExcelHandler(str(sample_excel_file))
        cols = handler.ensure_output_columns()
        
        for expected_col in ["Views", "Status", "Last Updated"]:
            assert expected_col in cols

        # Update row 2 (which is Excel row index 2 for Sample 1)
        handler.update_row_metrics(
            row_idx=2,
            views=154200,
            status="Success"
        )
        handler.save()

        # Re-load and verify
        updated_handler = ExcelHandler(str(sample_excel_file))
        ws = updated_handler.ws
        views_col = updated_handler.col_indices["views"]
        status_col = updated_handler.col_indices["status"]
        
        assert ws.cell(row=2, column=views_col).value == 154200
        assert ws.cell(row=2, column=status_col).value == "Success"

    def test_skip_completed(self, sample_excel_file):
        handler = ExcelHandler(str(sample_excel_file))
        handler.update_row_metrics(row_idx=2, views=5000, status="Success")
        handler.save()

        fresh_handler = ExcelHandler(str(sample_excel_file))
        pending_rows = fresh_handler.get_reel_rows(skip_completed=True)
        assert len(pending_rows) == 2
        assert pending_rows[0].shortcode == "C2222222"
        assert pending_rows[1].shortcode == "C3333333"


class TestApifyDatasetParsing:
    def test_dataset_item_parsing(self):
        service = ApifyScraperService(api_token="dummy_token")
        results = {
            "C1111": ScrapedMetrics(shortcode="C1111", url="https://www.instagram.com/reel/C1111/", status="Pending"),
            "C2222": ScrapedMetrics(shortcode="C2222", url="https://www.instagram.com/reel/C2222/", status="Pending"),
            "CPRIVATE": ScrapedMetrics(shortcode="CPRIVATE", url="https://www.instagram.com/reel/CPRIVATE/", status="Pending"),
        }

        mock_items = [
            {
                "shortCode": "C1111",
                "videoPlayCount": 61000,
            },
            {
                "url": "https://www.instagram.com/reel/C2222/",
                "viewsCount": 98000,
            },
            {
                "shortcode": "CPRIVATE",
                "isPrivate": True,
                "error": "This post is private",
            }
        ]

        for item in mock_items:
            service._parse_dataset_item(item, results)

        assert results["C1111"].views == 61000
        assert results["C1111"].status == "Success"

        assert results["C2222"].views == 98000
        assert results["C2222"].status == "Success"

        assert results["CPRIVATE"].status == "Private / Unavailable"


class TestDryRunPipeline:
    def test_dry_run_execution(self, tmp_path):
        excel_file = tmp_path / "dry_run_test.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Links"])
        ws.append(["https://www.instagram.com/reel/C_TEST1/"])
        ws.append(["https://www.instagram.com/reel/C_TEST2/"])
        wb.save(excel_file)

        pipeline = ReelTrackerPipeline(
            excel_path=str(excel_file),
            dry_run=True
        )
        pipeline.run()
