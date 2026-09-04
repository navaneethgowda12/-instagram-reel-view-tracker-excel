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
    
    @classmethod
    def validate(cls) -> None:
        if not cls.APIFY_API_TOKEN:
            raise ValueError(
                "APIFY_API_TOKEN is missing! Please set it in your .env file or pass it via --token flag."
            )
