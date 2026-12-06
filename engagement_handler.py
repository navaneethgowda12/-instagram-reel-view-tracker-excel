"""
Engagement Rate & Whop-Style Rule-Based Bot Detection Handler.

Implements transparent, deterministic Layer 1 (engagement signature) and
Layer 2 (velocity/temporal snapshot anomaly) scoring without ML black boxes:

    Engagement = Likes + Comments + Shares + Saves
    Engagement Rate (%) = (Engagement / Views) * 100
    (Falls back to Partial ER using Likes + Comments when Shares/Saves are unavailable.)

    Composite Bot Risk Score (0-100):
      - Rule 1: Low ER (< 0.3%)                     -> +40
      - Rule 2: Like/Comment ratio > 100            -> +25
      - Rule 3: Views > 10x creator median          -> +25
      - Rule 4: Snapshot velocity anomaly           -> +10

    Flags:
      - >= 60 : HIGH_RISK  (Hold for human review)
      - 40-59 : REVIEW     (Hold for human review)
      - < 40  : LOW_RISK
"""
from dataclasses import dataclass, field
from statistics import median
from typing import Dict, List, Optional, Tuple

from config import Config


@dataclass
class BotThresholds:
    """Configurable thresholds and weights for rule-based bot scoring."""
    low_er_pct: float = Config.LOW_ER_THRESHOLD_PCT
    weight_low_er: int = Config.WEIGHT_LOW_ER
    max_like_comment_ratio: float = Config.MAX_LIKE_COMMENT_RATIO
    weight_ratio_anomaly: int = Config.WEIGHT_RATIO_ANOMALY
    view_spike_multiplier: float = Config.VIEW_SPIKE_MULTIPLIER
    weight_view_spike: int = Config.WEIGHT_VIEW_SPIKE
    min_baseline_reels: int = Config.MIN_BASELINE_REELS_FOR_MEDIAN
    velocity_min_view_delta: int = Config.VELOCITY_MIN_VIEW_DELTA
    velocity_max_incremental_er_pct: float = Config.VELOCITY_MAX_INCREMENTAL_ER_PCT
    velocity_drop_threshold: int = Config.VELOCITY_DROP_THRESHOLD
    weight_velocity_anomaly: int = Config.WEIGHT_VELOCITY_ANOMALY
    high_risk_threshold: int = Config.BOT_HIGH_RISK_THRESHOLD
    review_threshold: int = Config.BOT_REVIEW_THRESHOLD
    payout_cap_views: Optional[int] = Config.PAYOUT_CAP_VIEWS or None


@dataclass
class ReelSnapshot:
    """Previous scrape snapshot for a single reel shortcode."""
    shortcode: str
    views: Optional[int] = None
    likes: Optional[int] = None
    comments: Optional[int] = None
    shares: Optional[int] = None
    saves: Optional[int] = None
    engagement: Optional[int] = None
    creator: Optional[str] = None
    status: Optional[str] = None
    timestamp: Optional[str] = None


@dataclass
class ReelMetricsInput:
    """Normalized metrics input for evaluating one reel row."""
    row_idx: int
    shortcode: str
    url: str
    creator: Optional[str] = None
    views: Optional[int] = None
    likes: Optional[int] = None
    comments: Optional[int] = None
    shares: Optional[int] = None
    saves: Optional[int] = None
    status: Optional[str] = None
    previous_snapshot: Optional[ReelSnapshot] = None


@dataclass
class EngagementSummary:
    """Computed engagement metrics for a reel."""
    engagement: Optional[int]
    engagement_rate_pct: Optional[float]
    er_basis: str
    like_comment_ratio: Optional[float]


@dataclass
class BotEvaluation:
    """Full engagement + rule-based bot risk evaluation for a reel."""
    row_idx: int
    shortcode: str
    url: str
    creator: Optional[str]
    views: Optional[int]
    likes: Optional[int]
    comments: Optional[int]
    shares: Optional[int]
    saves: Optional[int]
    engagement: Optional[int]
    engagement_rate_pct: Optional[float]
    er_basis: str
    like_comment_ratio: Optional[float]
    creator_median_views: Optional[float]
    bot_risk_score: Optional[int]
    bot_flag: str
    signals: List[str] = field(default_factory=list)
    status: Optional[str] = None
    view_delta: Optional[int] = None
    engagement_delta: Optional[int] = None

    @property
    def signals_summary(self) -> str:
        return "; ".join(self.signals) if self.signals else "None"

    @property
    def is_flagged(self) -> bool:
        return self.bot_flag in ("HIGH_RISK", "REVIEW")

    @property
    def display_flag(self) -> str:
        if self.bot_flag == "HIGH_RISK":
            return "Potential Bot"
        if self.bot_flag == "REVIEW":
            return "Needs Review"
        if self.bot_flag == "LOW_RISK":
            return "Clean"
        if self.er_basis == "Partial (Likes Hidden)":
            return "Likes Hidden"
        if self.status and self.status.lower() != "success":
            return self.status
        return "Unavailable"


@dataclass
class CreatorBaseline:
    """Aggregated baseline stats per creator for the Creator Medians tab."""
    creator: str
    reels_count: int
    median_views: Optional[float]
    median_er_pct: Optional[float]
    total_views: int
    flagged_count: int


def compute_engagement(
    views: Optional[int],
    likes: Optional[int],
    comments: Optional[int],
    shares: Optional[int] = None,
    saves: Optional[int] = None,
) -> EngagementSummary:
    """
    Computes total engagement and engagement rate (%) by views.
    Falls back to Partial ER when Shares and Saves are both unavailable.
    """
    has_shares_or_saves = shares is not None or saves is not None
    like_comment_ratio = (
        round(likes / max(comments or 0, 1), 2)
        if likes is not None
        else None
    )

    if likes is None and comments is None and not has_shares_or_saves:
        return EngagementSummary(
            engagement=None,
            engagement_rate_pct=None,
            er_basis="Unavailable",
            like_comment_ratio=None,
        )

    engagement = (likes or 0) + (comments or 0) + (shares or 0) + (saves or 0)

    if likes is None:
        er_basis = "Partial (Likes Hidden)"
    elif has_shares_or_saves:
        er_basis = "Full"
    else:
        er_basis = "Partial (Likes+Comments)"

    if views is None or views <= 0:
        return EngagementSummary(
            engagement=engagement,
            engagement_rate_pct=None,
            er_basis=er_basis,
            like_comment_ratio=like_comment_ratio,
        )

    er_pct = round((engagement / views) * 100.0, 2)
    return EngagementSummary(
        engagement=engagement,
        engagement_rate_pct=er_pct,
        er_basis=er_basis,
        like_comment_ratio=like_comment_ratio,
    )


class EngagementBotHandler:
    """Evaluates engagement metrics and transparent Whop-style bot risk signals."""

    def __init__(self, thresholds: Optional[BotThresholds] = None):
        self.thresholds = thresholds or BotThresholds()

    def evaluate_batch(
        self,
        items: List[ReelMetricsInput],
        historical_creator_medians: Optional[Dict[str, Tuple[float, int]]] = None,
    ) -> Tuple[List[BotEvaluation], List[CreatorBaseline]]:
        """
        Evaluates all reel rows together so per-creator medians are computed
        across the full sheet plus any stored historical creator baselines.

        Args:
            items: Reel rows with scraped/existing metrics.
            historical_creator_medians: Optional map creator_lower -> (median_views, reels_count).
        """
        hist = historical_creator_medians or {}
        creator_views_map: Dict[str, List[Tuple[str, int]]] = {}

        for item in items:
            if item.creator and item.views is not None and item.views > 0:
                key = item.creator.strip().lstrip("@").lower()
                if key:
                    creator_views_map.setdefault(key, []).append((item.shortcode, item.views))

        evaluations: List[BotEvaluation] = []
        for item in items:
            peer_median = self._resolve_peer_median(item, creator_views_map, hist)
            evaluations.append(self._evaluate_single(item, peer_median))

        baselines = self._build_creator_baselines(evaluations)
        return evaluations, baselines

    def _resolve_peer_median(
        self,
        item: ReelMetricsInput,
        creator_views_map: Dict[str, List[Tuple[str, int]]],
        historical_medians: Dict[str, Tuple[float, int]],
    ) -> Optional[float]:
        """
        Computes a creator's baseline median views excluding the current reel
        so a single botted spike does not inflate its own baseline.
        """
        if not item.creator:
            return None

        key = item.creator.strip().lstrip("@").lower()
        entries = creator_views_map.get(key, [])
        other_views = [v for sc, v in entries if sc != item.shortcode]

        # If duplicate shortcodes exist for the same creator, fall back by row exclusion
        if len(other_views) < self.thresholds.min_baseline_reels and len(entries) > len(other_views) + 1:
            removed_once = False
            other_views = []
            for sc, v in entries:
                if not removed_once and sc == item.shortcode and v == item.views:
                    removed_once = True
                    continue
                other_views.append(v)

        if len(other_views) >= self.thresholds.min_baseline_reels:
            return round(float(median(other_views)), 2)

        if key in historical_medians:
            hist_med, hist_count = historical_medians[key]
            if hist_count >= self.thresholds.min_baseline_reels and hist_med > 0:
                return round(float(hist_med), 2)

        return None

    def _evaluate_single(
        self,
        item: ReelMetricsInput,
        creator_median_views: Optional[float],
    ) -> BotEvaluation:
        eng = compute_engagement(
            views=item.views,
            likes=item.likes,
            comments=item.comments,
            shares=item.shares,
            saves=item.saves,
        )

        # Cannot assess bot risk without valid views
        if item.views is None or item.views <= 0 or eng.engagement is None:
            return BotEvaluation(
                row_idx=item.row_idx,
                shortcode=item.shortcode,
                url=item.url,
                creator=item.creator,
                views=item.views,
                likes=item.likes,
                comments=item.comments,
                shares=item.shares,
                saves=item.saves,
                engagement=eng.engagement,
                engagement_rate_pct=eng.engagement_rate_pct,
                er_basis=eng.er_basis,
                like_comment_ratio=eng.like_comment_ratio,
                creator_median_views=creator_median_views,
                bot_risk_score=None,
                bot_flag="INSUFFICIENT_DATA",
                signals=[],
                status=item.status,
            )

        # If creator hid like counts on Instagram, avoid false-positive Low ER flags
        if item.likes is None:
            return BotEvaluation(
                row_idx=item.row_idx,
                shortcode=item.shortcode,
                url=item.url,
                creator=item.creator,
                views=item.views,
                likes=item.likes,
                comments=item.comments,
                shares=item.shares,
                saves=item.saves,
                engagement=eng.engagement,
                engagement_rate_pct=eng.engagement_rate_pct,
                er_basis=eng.er_basis,
                like_comment_ratio=None,
                creator_median_views=creator_median_views,
                bot_risk_score=None,
                bot_flag="INSUFFICIENT_DATA",
                signals=["LIKES_HIDDEN (Manual review recommended if views are high)"],
                status=item.status,
            )

        t = self.thresholds
        score = 0
        signals: List[str] = []

        # Rule 1: Low engagement rate (< 0.3%)
        if eng.engagement_rate_pct is not None and eng.engagement_rate_pct < t.low_er_pct:
            score += t.weight_low_er
            signals.append(
                f"LOW_ER_SUSPECT (+{t.weight_low_er}: ER {eng.engagement_rate_pct:.2f}% < {t.low_er_pct:.2f}%)"
            )

        # Rule 2: Like-to-comment ratio anomaly (likes / max(comments, 1) > 100)
        if (
            eng.like_comment_ratio is not None
            and item.likes > 0
            and eng.like_comment_ratio > t.max_like_comment_ratio
        ):
            score += t.weight_ratio_anomaly
            signals.append(
                f"LIKE_COMMENT_RATIO_ANOMALY (+{t.weight_ratio_anomaly}: "
                f"{eng.like_comment_ratio:.1f}:1 > {t.max_like_comment_ratio:.0f}:1)"
            )

        # Rule 3: Views-to-account-median spike (> 10x creator median)
        if (
            creator_median_views is not None
            and creator_median_views > 0
            and item.views > t.view_spike_multiplier * creator_median_views
        ):
            multiple = item.views / creator_median_views
            score += t.weight_view_spike
            signals.append(
                f"VIEW_SPIKE_SUSPECT (+{t.weight_view_spike}: "
                f"{multiple:.1f}x creator median {int(creator_median_views):,})"
            )

        # Rule 4: Velocity / temporal anomaly between snapshots
        view_delta: Optional[int] = None
        engagement_delta: Optional[int] = None
        if item.previous_snapshot and item.previous_snapshot.views is not None:
            prev = item.previous_snapshot
            view_delta = item.views - prev.views
            if prev.engagement is not None:
                engagement_delta = eng.engagement - prev.engagement
            likes_delta = (
                item.likes - prev.likes
                if prev.likes is not None and item.likes is not None
                else None
            )

            if view_delta <= -t.velocity_drop_threshold:
                score += t.weight_velocity_anomaly
                signals.append(
                    f"VELOCITY_VIEW_DROP (+{t.weight_velocity_anomaly}: "
                    f"Views dropped by {abs(view_delta):,})"
                )
            elif view_delta >= t.velocity_min_view_delta:
                if view_delta >= 50000 and likes_delta is not None and likes_delta < 5:
                    score += t.weight_velocity_anomaly
                    signals.append(
                        f"VELOCITY_ANOMALY (+{t.weight_velocity_anomaly}: "
                        f"+{view_delta:,} views with +{likes_delta} likes)"
                    )
                elif engagement_delta is not None:
                    inc_er_pct = (engagement_delta / view_delta) * 100.0
                    if inc_er_pct < t.velocity_max_incremental_er_pct:
                        score += t.weight_velocity_anomaly
                        signals.append(
                            f"VELOCITY_ANOMALY (+{t.weight_velocity_anomaly}: "
                            f"+{view_delta:,} views at {inc_er_pct:.2f}% incremental ER)"
                        )

        # Optional informational check: Views clustering near payout cap
        if t.payout_cap_views and t.payout_cap_views > 0:
            ratio_to_cap = item.views / t.payout_cap_views
            if 0.95 <= ratio_to_cap <= 1.02:
                signals.append(
                    f"NEAR_PAYOUT_CAP (info: {ratio_to_cap * 100:.1f}% of {t.payout_cap_views:,} cap)"
                )

        score = min(score, 100)
        if score >= t.high_risk_threshold:
            bot_flag = "HIGH_RISK"
        elif score >= t.review_threshold:
            bot_flag = "REVIEW"
        else:
            bot_flag = "LOW_RISK"

        return BotEvaluation(
            row_idx=item.row_idx,
            shortcode=item.shortcode,
            url=item.url,
            creator=item.creator,
            views=item.views,
            likes=item.likes,
            comments=item.comments,
            shares=item.shares,
            saves=item.saves,
            engagement=eng.engagement,
            engagement_rate_pct=eng.engagement_rate_pct,
            er_basis=eng.er_basis,
            like_comment_ratio=eng.like_comment_ratio,
            creator_median_views=creator_median_views,
            bot_risk_score=score,
            bot_flag=bot_flag,
            signals=signals,
            status=item.status,
            view_delta=view_delta,
            engagement_delta=engagement_delta,
        )

    def _build_creator_baselines(
        self,
        evaluations: List[BotEvaluation],
    ) -> List[CreatorBaseline]:
        grouped: Dict[str, List[BotEvaluation]] = {}
        display_names: Dict[str, str] = {}

        for ev in evaluations:
            if not ev.creator or ev.views is None:
                continue
            clean_name = ev.creator.strip().lstrip("@")
            key = clean_name.lower()
            if not key:
                continue
            display_names.setdefault(key, clean_name)
            grouped.setdefault(key, []).append(ev)

        baselines: List[CreatorBaseline] = []
        for key, evs in sorted(grouped.items()):
            view_vals = [e.views for e in evs if e.views is not None and e.views >= 0]
            er_vals = [e.engagement_rate_pct for e in evs if e.engagement_rate_pct is not None]
            baselines.append(
                CreatorBaseline(
                    creator=display_names[key],
                    reels_count=len(evs),
                    median_views=round(float(median(view_vals)), 2) if view_vals else None,
                    median_er_pct=round(float(median(er_vals)), 2) if er_vals else None,
                    total_views=sum(view_vals),
                    flagged_count=sum(1 for e in evs if e.is_flagged),
                )
            )
        return baselines
