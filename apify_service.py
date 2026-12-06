"""
Apify Service client for Instagram Reel scraping with credit-optimization and error recovery.
"""
from dataclasses import dataclass
import time
from typing import Dict, List, Optional, Any
from apify_client import ApifyClient
from url_utils import extract_shortcode, normalize_reel_url


@dataclass
class ScrapedMetrics:
    shortcode: str
    url: str
    views: Optional[int] = None
    likes: Optional[int] = None
    comments: Optional[int] = None
    shares: Optional[int] = None
    saves: Optional[int] = None
    creator: Optional[str] = None
    status: str = "Success"
    error_message: Optional[str] = None


def _extract_non_negative_int(data: Dict[str, Any], keys: List[str]) -> Optional[int]:
    """Returns the first non-negative integer value found across candidate keys."""
    for key in keys:
        val = data.get(key)
        if val is None or isinstance(val, bool):
            continue
        try:
            num = int(val)
            if num >= 0:
                return num
        except (TypeError, ValueError):
            continue
    return None


def _extract_creator(data: Dict[str, Any]) -> Optional[str]:
    """Extracts creator handle/username from common Apify actor payload shapes."""
    for key in ("ownerUsername", "username", "authorUsername", "channelName", "creator"):
        val = data.get(key)
        if isinstance(val, str) and val.strip():
            return val.strip().lstrip("@")

    for nested_key in ("owner", "authorMeta", "author"):
        nested = data.get(nested_key)
        if isinstance(nested, dict):
            for sub_key in ("username", "name", "uniqueId"):
                val = nested.get(sub_key)
                if isinstance(val, str) and val.strip():
                    return val.strip().lstrip("@")
    return None


class ApifyScraperService:
    def __init__(self, api_token: str, actor_id: str = "apify/instagram-scraper"):
        if not api_token:
            raise ValueError("Apify API Token is required.")
        self.api_token = api_token.strip().strip('"').strip("'")
        self.actor_id = actor_id
        self.client = ApifyClient(self.api_token)

    def validate_connection(self) -> bool:
        """Verifies if the provided API token is valid."""
        try:
            user = self.client.user().get()
            return user is not None
        except Exception as e:
            raise ConnectionError(f"Failed to authenticate with Apify API: {e}")

    def scrape_batch(
        self,
        urls: List[str],
        max_retries: int = 3
    ) -> Dict[str, ScrapedMetrics]:
        """
        Runs an Apify Actor job for a batch of direct Reel URLs.
        Returns a dictionary mapping shortcode -> ScrapedMetrics.
        """
        if not urls:
            return {}

        # Prepare normalized URLs
        clean_urls = []
        shortcode_map: Dict[str, str] = {}  # shortcode -> normalized_url
        for u in urls:
            sc = extract_shortcode(u)
            if sc:
                norm = normalize_reel_url(u)
                clean_urls.append(norm)
                shortcode_map[sc] = norm

        # Input payload configured for minimal compute & direct link parsing
        run_input = {
            "directUrls": clean_urls,
            "resultsType": "posts",
            "searchLimit": 1,
            "maxRequestRetries": 2
        }

        results: Dict[str, ScrapedMetrics] = {}
        # Prepopulate with fallback status
        for sc, norm_url in shortcode_map.items():
            results[sc] = ScrapedMetrics(
                shortcode=sc,
                url=norm_url,
                status="Pending"
            )

        attempt = 0
        last_error = None

        while attempt < max_retries:
            attempt += 1
            try:
                # Call actor synchronously
                run = self.client.actor(self.actor_id).call(run_input=run_input)

                status = getattr(run, "status", None) or (run.get("status") if isinstance(run, dict) else None)
                if status != "SUCCEEDED":
                    raise RuntimeError(f"Apify Actor run ended with status: {status}")

                dataset_id = getattr(run, "default_dataset_id", None) or (run.get("defaultDatasetId") if isinstance(run, dict) else None)
                if not dataset_id:
                    raise RuntimeError("No dataset ID returned by Apify run.")

                # Iterate through dataset items
                dataset = self.client.dataset(dataset_id)
                items = dataset.list_items().items

                for item in items:
                    self._parse_dataset_item(item, results)

                # Mark remaining pending items as not found or private
                for sc, metric in results.items():
                    if metric.status == "Pending":
                        metric.status = "Not Found / Private"
                
                return results

            except Exception as e:
                last_error = e
                if attempt < max_retries:
                    wait_time = 2 ** attempt
                    time.sleep(wait_time)
                else:
                    # Final failure for this batch
                    for sc in results:
                        results[sc].status = "Error"
                        results[sc].error_message = str(last_error)
                    return results

        return results

    def _parse_dataset_item(self, item: Any, results: Dict[str, ScrapedMetrics]) -> None:
        """Extracts views metric from an item returned by Apify dataset."""
        data = item if isinstance(item, dict) else (getattr(item, "__dict__", {}) or {})

        # Find shortcode from item
        item_shortcode = (
            data.get("shortCode") 
            or data.get("code")
            or data.get("shortcode")
            or extract_shortcode(str(data.get("url", "")))
            or extract_shortcode(str(data.get("inputUrl", "")))
        )

        if not item_shortcode or item_shortcode not in results:
            # Try to match by candidate url fields
            for field in ["url", "inputUrl", "postUrl", "reelUrl"]:
                candidate_url = data.get(field)
                if candidate_url:
                    sc = extract_shortcode(str(candidate_url))
                    if sc and sc in results:
                        item_shortcode = sc
                        break

        if not item_shortcode or item_shortcode not in results:
            return

        # Check if error or private
        if data.get("error") or data.get("isPrivate"):
            results[item_shortcode].status = "Private / Unavailable"
            results[item_shortcode].error_message = str(data.get("error", "Private post"))
            return

        # Extract Views (Reels on Instagram API usually store view counts in videoPlayCount or videoViewCount)
        views = _extract_non_negative_int(
            data,
            [
                "videoPlayCount",
                "videoViewCount",
                "viewCount",
                "viewsCount",
                "playCount",
                "igPlayCount",
                "views",
            ],
        )

        # Extract engagement metrics (likes, comments, shares, saves) and creator handle
        likes = _extract_non_negative_int(
            data,
            ["likesCount", "likeCount", "likes", "diggCount"],
        )
        comments = _extract_non_negative_int(
            data,
            ["commentsCount", "commentCount", "comments"],
        )
        shares = _extract_non_negative_int(
            data,
            ["sharesCount", "shareCount", "shares", "resharesCount"],
        )
        saves = _extract_non_negative_int(
            data,
            ["savesCount", "saveCount", "saves", "collectCount", "bookmarksCount"],
        )
        creator = _extract_creator(data)

        metric = results[item_shortcode]
        metric.likes = likes
        metric.comments = comments
        metric.shares = shares
        metric.saves = saves
        metric.creator = creator

        if views is not None:
            metric.views = views
            metric.status = "Success"
        else:
            metric.status = "No Views Data"
