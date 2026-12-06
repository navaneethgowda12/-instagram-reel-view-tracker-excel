"""
Unit and Integration Tests for Instagram Reel View, Engagement & Bot Tracking System.
"""
import shutil
import tempfile
from pathlib import Path
from unittest.mock import patch
import openpyxl
import pytest

from url_utils import extract_shortcode, normalize_reel_url, is_valid_instagram_url
from excel_handler import (
    ExcelHandler,
    FLAGGED_SHEET_NAME,
    MEDIANS_SHEET_NAME,
    SNAPSHOT_SHEET_NAME,
)
from apify_service import ApifyScraperService, ScrapedMetrics
from engagement_handler import (
    BotThresholds,
    EngagementBotHandler,
    ReelMetricsInput,
    ReelSnapshot,
    compute_engagement,
)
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

        ws.append(["ID", "Title", "Reel Link", "Notes"])
        ws.append([1, "Sample 1", "https://www.instagram.com/reel/C1111111/?igsh=1", "Test note 1"])
        ws.append([2, "Sample 2", "https://www.instagram.com/p/C2222222/", "Test note 2"])
        ws.append([3, "Sample 3", "https://www.instagram.com/reel/C3333333/", "Test note 3"])
        ws.append([4, "Empty row", None, "No link"])

        wb.save(file_path)
        yield file_path
        shutil.rmtree(temp_dir, ignore_errors=True)

    def test_auto_detection_and_parsing(self, sample_excel_file):
        handler = ExcelHandler(str(sample_excel_file))
        assert handler.url_col_idx == 3

        rows = handler.get_reel_rows(skip_completed=False)
        assert len(rows) == 3
        assert rows[0].shortcode == "C1111111"
        assert rows[1].shortcode == "C2222222"
        assert rows[2].shortcode == "C3333333"

    def test_ensure_columns_and_update(self, sample_excel_file):
        handler = ExcelHandler(str(sample_excel_file))
        cols = handler.ensure_output_columns()

        assert list(cols.keys()) == ["Views", "Engagement Rate", "Flag"]

        handler.update_row_metrics(
            row_idx=2,
            views=154200,
            likes=4200,
            comments=180,
            creator="creator_one",
            status="Success",
        )
        handler.save()

        updated_handler = ExcelHandler(str(sample_excel_file))
        ws = updated_handler.ws
        assert ws.cell(row=2, column=updated_handler.col_indices["views"]).value == 154200
        assert ws.cell(row=2, column=updated_handler.col_indices["flag"]).value == "Pending Eval"

    def test_skip_completed(self, sample_excel_file):
        handler = ExcelHandler(str(sample_excel_file))
        handler.update_row_metrics(row_idx=2, views=5000, status="Success")
        handler.ws.cell(row=2, column=handler.col_indices["flag"], value="Clean")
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
            "CZERO": ScrapedMetrics(shortcode="CZERO", url="https://www.instagram.com/reel/CZERO/", status="Pending"),
            "CPRIVATE": ScrapedMetrics(shortcode="CPRIVATE", url="https://www.instagram.com/reel/CPRIVATE/", status="Pending"),
        }

        mock_items = [
            {
                "shortCode": "C1111",
                "videoPlayCount": 61000,
                "likesCount": 2400,
                "commentsCount": 95,
                "sharesCount": 120,
                "savesCount": 310,
                "ownerUsername": "travel_creator",
            },
            {
                "url": "https://www.instagram.com/reel/C2222/",
                "viewsCount": 98000,
                "likesCount": -1,  # Hidden likes on IG
                "commentsCount": 42,
                "owner": {"username": "nested_creator"},
            },
            {
                "shortCode": "CZERO",
                "videoPlayCount": 0,
                "likesCount": 0,
                "commentsCount": 0,
            },
            {
                "shortcode": "CPRIVATE",
                "isPrivate": True,
                "error": "This post is private",
            },
        ]

        for item in mock_items:
            service._parse_dataset_item(item, results)

        assert results["C1111"].views == 61000
        assert results["C1111"].likes == 2400
        assert results["C1111"].comments == 95
        assert results["C1111"].shares == 120
        assert results["C1111"].saves == 310
        assert results["C1111"].creator == "travel_creator"
        assert results["C1111"].status == "Success"

        assert results["C2222"].views == 98000
        assert results["C2222"].likes is None
        assert results["C2222"].comments == 42
        assert results["C2222"].creator == "nested_creator"
        assert results["C2222"].status == "Success"

        assert results["CZERO"].views == 0
        assert results["CZERO"].status == "Success"

        assert results["CPRIVATE"].status == "Private / Unavailable"


class TestEngagementAndBotDetection:
    def test_compute_engagement_full_and_partial(self):
        full = compute_engagement(views=10000, likes=300, comments=50, shares=30, saves=20)
        assert full.engagement == 400
        assert full.engagement_rate_pct == 4.0
        assert full.er_basis == "Full"
        assert full.like_comment_ratio == 6.0

        partial = compute_engagement(views=10000, likes=150, comments=10)
        assert partial.engagement == 160
        assert partial.engagement_rate_pct == 1.6
        assert partial.er_basis == "Partial (Likes+Comments)"
        assert partial.like_comment_ratio == 15.0

        hidden = compute_engagement(views=10000, likes=None, comments=10)
        assert hidden.engagement == 10
        assert hidden.er_basis == "Partial (Likes Hidden)"

        zero_views = compute_engagement(views=0, likes=10, comments=1)
        assert zero_views.engagement == 11
        assert zero_views.engagement_rate_pct is None

    def test_composite_bot_rules_and_thresholds(self):
        handler = EngagementBotHandler(BotThresholds(payout_cap_views=100000))
        items = [
            # Healthy baseline reels for creator_a (median = 5,000)
            ReelMetricsInput(
                row_idx=2, shortcode="R1", url="https://www.instagram.com/reel/R1/",
                creator="creator_a", views=5000, likes=250, comments=20,
            ),
            ReelMetricsInput(
                row_idx=3, shortcode="R2", url="https://www.instagram.com/reel/R2/",
                creator="creator_a", views=6000, likes=300, comments=25,
            ),
            # Botted reel: 100k views (near cap, >10x median 5.5k), ER = 150/100000 = 0.15% (<0.3%),
            # ratio = 150/1 = 150 (>100), velocity = +60k views with +1 like
            ReelMetricsInput(
                row_idx=4, shortcode="RBOT", url="https://www.instagram.com/reel/RBOT/",
                creator="creator_a", views=100000, likes=150, comments=0,
                previous_snapshot=ReelSnapshot(
                    shortcode="RBOT", views=40000, likes=149, comments=0, engagement=149
                ),
            ),
            # Medium risk (REVIEW): low ER (+40) + no other flags -> 40
            ReelMetricsInput(
                row_idx=5, shortcode="RREV", url="https://www.instagram.com/reel/RREV/",
                creator="solo_creator", views=50000, likes=80, comments=10,
            ),
        ]

        evaluations, baselines = handler.evaluate_batch(items)
        by_sc = {e.shortcode: e for e in evaluations}

        assert by_sc["R1"].bot_flag == "LOW_RISK"
        assert by_sc["R1"].bot_risk_score == 0

        bot = by_sc["RBOT"]
        assert bot.bot_risk_score == 100  # 40 + 25 + 25 + 10
        assert bot.bot_flag == "HIGH_RISK"
        assert any("LOW_ER_SUSPECT" in s for s in bot.signals)
        assert any("LIKE_COMMENT_RATIO_ANOMALY" in s for s in bot.signals)
        assert any("VIEW_SPIKE_SUSPECT" in s for s in bot.signals)
        assert any("VELOCITY_ANOMALY" in s for s in bot.signals)
        assert any("NEAR_PAYOUT_CAP" in s for s in bot.signals)

        rev = by_sc["RREV"]
        assert rev.bot_risk_score == 40
        assert rev.bot_flag == "REVIEW"

        # Creator baseline check
        creator_a = next(b for b in baselines if b.creator == "creator_a")
        assert creator_a.reels_count == 3
        assert creator_a.median_views == 6000.0
        assert creator_a.flagged_count == 1

    def test_velocity_view_drop_triggers_rule4(self):
        handler = EngagementBotHandler()
        items = [
            ReelMetricsInput(
                row_idx=2,
                shortcode="RDROP",
                url="https://www.instagram.com/reel/RDROP/",
                creator="creator_b",
                views=10000,
                likes=500,
                comments=20,
                previous_snapshot=ReelSnapshot(
                    shortcode="RDROP", views=15000, likes=500, comments=20, engagement=520
                ),
            )
        ]
        evaluations, _ = handler.evaluate_batch(items)
        assert evaluations[0].bot_risk_score == 10
        assert any("VELOCITY_VIEW_DROP" in s for s in evaluations[0].signals)

    def test_hidden_likes_avoids_false_positive(self):
        handler = EngagementBotHandler()
        items = [
            ReelMetricsInput(
                row_idx=2,
                shortcode="RHIDDEN",
                url="https://www.instagram.com/reel/RHIDDEN/",
                creator="creator_c",
                views=50000,
                likes=None,
                comments=40,
            )
        ]
        evaluations, _ = handler.evaluate_batch(items)
        assert evaluations[0].bot_flag == "INSUFFICIENT_DATA"
        assert evaluations[0].bot_risk_score is None
        assert evaluations[0].er_basis == "Partial (Likes Hidden)"


class TestPipelineIntegration:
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
            dry_run=True,
        )
        pipeline.run()

    def test_analyze_only_creates_only_three_columns_and_flagged_tabs(self, tmp_path):
        excel_file = tmp_path / "analyze_only.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Campaign Reels"
        ws.append(["Creator", "Reel Link", "Views", "Likes", "Comments"])
        ws.append(["clipper_1", "https://www.instagram.com/reel/C_OK1/", 4000, 200, 15])
        ws.append(["clipper_1", "https://www.instagram.com/reel/C_OK2/", 5000, 250, 20])
        ws.append(["clipper_1", "https://www.instagram.com/reel/C_BOT1/", 200000, 300, 0])
        wb.save(excel_file)

        pipeline = ReelTrackerPipeline(
            excel_path=str(excel_file),
            analyze_only=True,
        )
        evaluations = pipeline.run()
        assert len(evaluations) == 3

        reloaded = openpyxl.load_workbook(excel_file)
        assert FLAGGED_SHEET_NAME in reloaded.sheetnames
        assert MEDIANS_SHEET_NAME in reloaded.sheetnames
        assert SNAPSHOT_SHEET_NAME in reloaded.sheetnames

        main_ws = reloaded["Campaign Reels"]
        header_names = [str(main_ws.cell(row=1, column=c).value).strip() for c in range(1, main_ws.max_column + 1)]
        assert header_names == ["Creator", "Reel Link", "Views", "Engagement Rate", "Flag"]

        headers = {name: idx for idx, name in enumerate(header_names, 1)}
        assert main_ws.cell(row=2, column=headers["Flag"]).value == "Clean"
        assert main_ws.cell(row=4, column=headers["Views"]).value == 200000
        assert main_ws.cell(row=4, column=headers["Engagement Rate"]).value == 0.15
        assert main_ws.cell(row=4, column=headers["Flag"]).value == "Potential Bot"
        assert main_ws.column_dimensions["C"].width >= 15
        assert main_ws.column_dimensions["D"].width >= 15
        assert main_ws.column_dimensions["E"].width >= 20

        # Flagged tab should list C_BOT1 (and not C_OK1 / C_OK2)
        flagged_ws = reloaded[FLAGGED_SHEET_NAME]
        assert "C_BOT1" in str(flagged_ws.cell(row=6, column=3).value)
        assert flagged_ws.cell(row=6, column=10).value == "Potential Bot"
        assert flagged_ws.cell(row=6, column=12).value == "Pending Review"

        # Simulate human reviewer updating decision/notes, then re-run --analyze-only
        flagged_ws.cell(row=6, column=12, value="Held - Contacted Clipper")
        flagged_ws.cell(row=6, column=13, value="Checking raw analytics screenshot")
        reloaded.save(excel_file)

        ReelTrackerPipeline(excel_path=str(excel_file), analyze_only=True).run()
        reloaded_again = openpyxl.load_workbook(excel_file)
        flagged_ws_again = reloaded_again[FLAGGED_SHEET_NAME]
        assert flagged_ws_again.cell(row=6, column=12).value == "Held - Contacted Clipper"
        assert flagged_ws_again.cell(row=6, column=13).value == "Checking raw analytics screenshot"

    def test_mocked_scrape_two_runs_detects_velocity_anomaly(self, tmp_path):
        excel_file = tmp_path / "velocity_test.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Reel Link"])
        ws.append(["https://www.instagram.com/reel/CVEL1/"])
        wb.save(excel_file)

        run1_metrics = {
            "CVEL1": ScrapedMetrics(
                shortcode="CVEL1",
                url="https://www.instagram.com/reel/CVEL1/",
                views=10000,
                likes=500,
                comments=25,
                creator="clipper_v",
                status="Success",
            )
        }
        run2_metrics = {
            "CVEL1": ScrapedMetrics(
                shortcode="CVEL1",
                url="https://www.instagram.com/reel/CVEL1/",
                views=70000,
                likes=501,
                comments=25,
                creator="clipper_v",
                status="Success",
            )
        }

        with patch("tracker.ApifyScraperService.scrape_batch", side_effect=[run1_metrics, run2_metrics]):
            ev1 = ReelTrackerPipeline(
                excel_path=str(excel_file),
                api_token="dummy",
                skip_completed=False,
            ).run()
            assert ev1[0].bot_risk_score == 0

            ev2 = ReelTrackerPipeline(
                excel_path=str(excel_file),
                api_token="dummy",
                skip_completed=False,
            ).run()
            assert ev2[0].bot_risk_score == 10
            assert any("VELOCITY_ANOMALY" in s for s in ev2[0].signals)
