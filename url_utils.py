"""
URL Utilities for Instagram Reel link parsing, cleaning, and normalization.
"""
import re
from typing import Optional, Tuple
from urllib.parse import urlparse, urlunparse

# Regex pattern matching Instagram reel / post shortcodes
INSTAGRAM_PATTERN = re.compile(
    r"(?:https?:\/\/)?(?:www\.)?(?:instagram\.com|instagr\.am)\/(?:p|reel|reels)\/([A-Za-z0-9_-]+)",
    re.IGNORECASE
)


def extract_shortcode(url: str) -> Optional[str]:
    """
    Extracts the unique shortcode from an Instagram reel or post URL.
    
    Example:
        'https://www.instagram.com/reel/C1234567/?igsh=xyz' -> 'C1234567'
    """
    if not url or not isinstance(url, str):
        return None
    
    match = INSTAGRAM_PATTERN.search(url.strip())
    if match:
        return match.group(1)
    return None


def normalize_reel_url(url: str) -> Optional[str]:
    """
    Cleans and normalizes an Instagram URL into a standardized canonical reel URL.
    Strips query tracking parameters (?igsh=..., utm_source=..., etc.).
    
    Example:
        'https://instagram.com/p/DF123/?utm_source=ig_web_copy_link' 
        -> 'https://www.instagram.com/reel/DF123/'
    """
    shortcode = extract_shortcode(url)
    if shortcode:
        return f"https://www.instagram.com/reel/{shortcode}/"
    return None


def is_valid_instagram_url(url: str) -> bool:
    """Checks if the given string contains a valid Instagram post/reel URL."""
    return extract_shortcode(url) is not None
