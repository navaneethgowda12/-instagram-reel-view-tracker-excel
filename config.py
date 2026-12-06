"""
Configuration settings for Instagram Reel Tracker.
"""
import os
from pathlib import Path
from dotenv import load_dotenv

# Automatically load .env file from the current directory or parent
load_dotenv()

class Config:
    # Apify API Token
    APIFY_API_TOKEN: str = os.getenv("APIFY_API_TOKEN", "")
    
    # Actor ID (Default: apify/instagram-scraper)
    # This actor accepts directUrls and retrieves videoPlayCount, videoViewCount, likesCount, commentsCount
    APIFY_ACTOR_ID: str = os.getenv("APIFY_ACTOR_ID", "apify/instagram-scraper")
    
    # Batch size for grouping URLs in single Apify actor runs
    BATCH_SIZE: int = int(os.getenv("BATCH_SIZE", "25"))
    
    # Delay in seconds between batches
    BATCH_DELAY_SECONDS: float = float(os.getenv("BATCH_DELAY_SECONDS", "1.5"))
    
    # Maximum retries on failure
    MAX_RETRIES: int = int(os.getenv("MAX_RETRIES", "3"))
    
    # Timeout in seconds for an Apify run
    RUN_TIMEOUT_SECS: int = int(os.getenv("RUN_TIMEOUT_SECS", "300"))
    
    # Backups directory
    BACKUP_DIR: Path = Path("./backups")

    # --- Engagement & Whop-style Rule-Based Bot Detection Settings ---
    # Rule 1: Low engagement rate threshold (in %, e.g. 0.3 means 0.3%)
    LOW_ER_THRESHOLD_PCT: float = float(os.getenv("LOW_ER_THRESHOLD_PCT", "0.3"))
    WEIGHT_LOW_ER: int = int(os.getenv("WEIGHT_LOW_ER", "40"))

    # Rule 2: Like-to-comment ratio upper threshold (likes / max(comments, 1))
    MAX_LIKE_COMMENT_RATIO: float = float(os.getenv("MAX_LIKE_COMMENT_RATIO", "100.0"))
    WEIGHT_RATIO_ANOMALY: int = int(os.getenv("WEIGHT_RATIO_ANOMALY", "25"))

    # Rule 3: Views-to-account-median spike multiplier
    VIEW_SPIKE_MULTIPLIER: float = float(os.getenv("VIEW_SPIKE_MULTIPLIER", "10.0"))
    WEIGHT_VIEW_SPIKE: int = int(os.getenv("WEIGHT_VIEW_SPIKE", "25"))
    MIN_BASELINE_REELS_FOR_MEDIAN: int = int(os.getenv("MIN_BASELINE_REELS_FOR_MEDIAN", "2"))

    # Rule 4: Snapshot velocity anomaly settings
    VELOCITY_MIN_VIEW_DELTA: int = int(os.getenv("VELOCITY_MIN_VIEW_DELTA", "5000"))
    VELOCITY_MAX_INCREMENTAL_ER_PCT: float = float(os.getenv("VELOCITY_MAX_INCREMENTAL_ER_PCT", "0.1"))
    VELOCITY_DROP_THRESHOLD: int = int(os.getenv("VELOCITY_DROP_THRESHOLD", "100"))
    WEIGHT_VELOCITY_ANOMALY: int = int(os.getenv("WEIGHT_VELOCITY_ANOMALY", "10"))

    # Composite Bot Risk Score classification thresholds (0-100 scale)
    BOT_HIGH_RISK_THRESHOLD: int = int(os.getenv("BOT_HIGH_RISK_THRESHOLD", "60"))
    BOT_REVIEW_THRESHOLD: int = int(os.getenv("BOT_REVIEW_THRESHOLD", "40"))

    # Optional payout cap (views) to detect suspicious snapping near payout caps
    PAYOUT_CAP_VIEWS: int = int(os.getenv("PAYOUT_CAP_VIEWS", "0"))
    
    @classmethod
    def validate(cls) -> None:
        if not cls.APIFY_API_TOKEN:
            raise ValueError(
                "APIFY_API_TOKEN is missing! Please set it in your .env file or pass it via --token flag."
            )
