"""YouTube Data API v3 adapter with mock data for baby/mom video research.

Provides video search, stats, comments, and trending analysis for the
baby/parenting category.
"""

from __future__ import annotations

import copy
from typing import Any, Optional

from app.adapters.base import AdapterResult, BaseAdapter

# ---------------------------------------------------------------------------
# TEST DATA — Mock video catalogue (baby / mom focus)
# Replace with live API calls when YouTube API key is configured.
# ---------------------------------------------------------------------------

MOCK_VIDEOS: list[dict[str, Any]] = [
    {
        "video_id": "VID_BABY_001",
        "title": "Momcozy M5 Hands Free Breast Pump Review | 6 Months Later Honest Review",
        "description": "After 6 months of using the Momcozy M5 wearable breast pump, here's my honest review. I cover output comparison with Spectra, fit tips, cleaning routine, and whether it's worth the money.",
        "channel_title": "The Pumping Mama",
        "channel_id": "UC_pump_mama",
        "subscriber_count": 45200,
        "published_at": "2026-05-15T14:00:00Z",
        "duration_seconds": 948,
        "view_count": 187000,
        "like_count": 12300,
        "comment_count": 892,
        "category": "Baby > Breastfeeding",
        "tags": ["momcozy m5", "breast pump review", "wearable breast pump", "pumping tips", "hands free pump"],
        "thumbnail_url": "https://i.ytimg.com/vi/VID_BABY_001/maxresdefault.jpg",
        "has_captions": True,
    },
    {
        "video_id": "VID_BABY_002",
        "title": "BABY REGISTRY 2026 | What You Actually NEED vs What's a Waste",
        "description": "Comprehensive baby registry guide for 2026. I break down every category: nursery, feeding, diapering, car seats, strollers, and more. Learn which products are worth the splurge and which you can skip.",
        "channel_title": "Mom Knows Best",
        "channel_id": "UC_mom_best",
        "subscriber_count": 321000,
        "published_at": "2026-05-28T11:00:00Z",
        "duration_seconds": 2106,
        "view_count": 892000,
        "like_count": 45600,
        "comment_count": 3200,
        "category": "Baby > Registry",
        "tags": ["baby registry", "registry 2026", "baby must haves", "new mom", "nursery essentials"],
        "thumbnail_url": "https://i.ytimg.com/vi/VID_BABY_002/maxresdefault.jpg",
        "has_captions": True,
    },
    {
        "video_id": "VID_BABY_003",
        "title": "Hatch Rest+ Sound Machine FULL Review | Worth the Hype?",
        "description": "Testing the Hatch Rest+ sound machine and nightlight. I compare it with the basic Rest model, test all 11 sound options, review the app experience, and give my verdict after 3 months of daily use.",
        "channel_title": "Sleepy Baby Reviews",
        "channel_id": "UC_sleepy_baby",
        "subscriber_count": 18900,
        "published_at": "2026-06-02T09:30:00Z",
        "duration_seconds": 1254,
        "view_count": 45000,
        "like_count": 3200,
        "comment_count": 215,
        "category": "Baby > Nursery > Sound Machines",
        "tags": ["hatch rest plus", "sound machine review", "baby sleep", "hatch rest vs rest plus"],
        "thumbnail_url": "https://i.ytimg.com/vi/VID_BABY_003/maxresdefault.jpg",
        "has_captions": True,
    },
    {
        "video_id": "VID_BABY_004",
        "title": "How to Breastfeed in Public WITHOUT Being Awkward | Tips from a Lactation Consultant",
        "description": "Breastfeeding in public shouldn't be stressful. I share practical tips for nursing confidently in restaurants, parks, airplanes, and at work. Plus the best nursing bras and covers that actually work.",
        "channel_title": "Lactation Station",
        "channel_id": "UC_lactation_station",
        "subscriber_count": 87500,
        "published_at": "2026-06-10T16:00:00Z",
        "duration_seconds": 780,
        "view_count": 234000,
        "like_count": 18700,
        "comment_count": 1456,
        "category": "Baby > Breastfeeding > Tips",
        "tags": ["breastfeeding tips", "public breastfeeding", "nursing in public", "breastfeeding guide"],
        "thumbnail_url": "https://i.ytimg.com/vi/VID_BABY_004/maxresdefault.jpg",
        "has_captions": False,
    },
    {
        "video_id": "VID_BABY_005",
        "title": "Nuna PIPA vs Uppababy Mesa V2 | Which Infant Car Seat Should You Buy?",
        "description": "Head-to-head comparison of the Nuna PIPA and Uppababy Mesa V2 infant car seats. I test installation, weight, safety features, fabric quality, and compatibility with popular stroller systems.",
        "channel_title": "Car Seat Safe",
        "channel_id": "UC_carseat_safe",
        "subscriber_count": 145000,
        "published_at": "2026-06-14T12:00:00Z",
        "duration_seconds": 1680,
        "view_count": 345000,
        "like_count": 22100,
        "comment_count": 1875,
        "category": "Baby > Car Seats",
        "tags": ["nuna pipa", "uppababy mesa", "car seat comparison", "infant car seat review"],
        "thumbnail_url": "https://i.ytimg.com/vi/VID_BABY_005/maxresdefault.jpg",
        "has_captions": True,
    },
]

# TEST DATA — Mock comments for mock videos above.
MOCK_COMMENTS: dict[str, list[dict[str, Any]]] = {
    "VID_BABY_001": [
        {
            "comment_id": "c_001_1",
            "video_id": "VID_BABY_001",
            "author": "@pumping_mom_2026",
            "body": "I've been using the M5 for 3 months and completely agree with your review! The flange sizing is critical though — I wish they included a measuring guide in the box.",
            "like_count": 234,
            "published_at": "2026-05-16T08:30:00Z",
        },
        {
            "comment_id": "c_001_2",
            "video_id": "VID_BABY_001",
            "author": "@spectra_fan_girl",
            "body": "Switched from Spectra to Momcozy and never looked back. Output is 90% what I got with the S2 but I'm not tied to a wall. Game changer for work.",
            "like_count": 189,
            "published_at": "2026-05-17T14:15:00Z",
        },
        {
            "comment_id": "c_001_3",
            "video_id": "VID_BABY_001",
            "author": "@mom_of_twins_2025",
            "body": "For twin moms reading this: get TWO M5s. Being able to pump both sides simultaneously while making bottles saved my sanity. Worth every penny.",
            "like_count": 312,
            "published_at": "2026-05-18T21:00:00Z",
        },
        {
            "comment_id": "c_001_4",
            "video_id": "VID_BABY_001",
            "author": "@frustrated_mama",
            "body": "My M5 stopped holding charge after 4 months. Customer service sent a replacement but it took 2 weeks. Not great for exclusive pumpers who need reliability.",
            "like_count": 56,
            "published_at": "2026-05-20T10:45:00Z",
        },
    ],
    "VID_BABY_002": [
        {
            "comment_id": "c_002_1",
            "video_id": "VID_BABY_002",
            "author": "@first_time_dad_dan",
            "body": "This saved us so much money! We were about to buy a diaper changing table that everyone says is useless. Stick to a dresser with a changing pad!",
            "like_count": 445,
            "published_at": "2026-05-29T09:00:00Z",
        },
        {
            "comment_id": "c_002_2",
            "video_id": "VID_BABY_002",
            "author": "@grandma_knows_best",
            "body": "As a grandmother of 6, I can confirm that half of these 'must-have' items weren't around when I raised my kids and they turned out just fine. Love this practical approach!",
            "like_count": 678,
            "published_at": "2026-05-30T18:30:00Z",
        },
    ],
    "VID_BABY_003": [
        {
            "comment_id": "c_003_1",
            "video_id": "VID_BABY_003",
            "author": "@sleep_deprived_dad",
            "body": "We've had the Rest+ for a year now and the battery backup alone is worth the upgrade over the basic Rest. Power went out during a storm and the white noise never stopped — baby slept through it.",
            "like_count": 167,
            "published_at": "2026-06-03T07:15:00Z",
        },
        {
            "comment_id": "c_003_2",
            "video_id": "VID_BABY_003",
            "author": "@minimalist_mommy",
            "body": "Unpopular opinion: the app subscription is a money grab. The basic Rest works fine without it. Save $70 and get the regular version.",
            "like_count": 89,
            "published_at": "2026-06-04T12:00:00Z",
        },
    ],
}

# TEST DATA — Mock trending seeds for demo/development use.
TRENDING_SEEDS: dict[str, list[dict[str, Any]]] = {
    "baby": [
        {"video_id": "VID_TREND_1", "title": "NEW BORN HACKS That Will Save Your Sanity (2026)", "view_count": 1200000},
        {"video_id": "VID_TREND_2", "title": "I Tried Every Baby Carrier So You Don't Have To", "view_count": 890000},
        {"video_id": "VID_TREND_3", "title": "Baby Led Weaning 101 | First Foods Complete Guide", "view_count": 756000},
    ],
    "breastfeeding": [
        {"video_id": "VID_TREND_4", "title": "Breast Pump Comparison 2026 | 15 Pumps Tested", "view_count": 520000},
        {"video_id": "VID_TREND_5", "title": "Increasing Milk Supply Naturally — What Actually Works", "view_count": 450000},
    ],
}


# ---------------------------------------------------------------------------
# YouTubeAdapter
# ---------------------------------------------------------------------------


class YouTubeAdapter(BaseAdapter):
    """Adapter for the YouTube Data API v3.

    Usage
    -----
    >>> adapter = YouTubeAdapter()
    >>> result = adapter.search_videos("breast pump review")
    >>> result.success
    True
    """

    # ------------------------------------------------------------------
    # Standard interface (inherited from BaseAdapter)
    # ------------------------------------------------------------------

    def search(self, query: str, **kwargs) -> AdapterResult:
        """Search YouTube videos.  Alias for search_videos."""
        return self.search_videos(query, **kwargs)

    def get_details(self, item_id: str, **kwargs) -> AdapterResult:
        """Get details for a single video.  Alias for get_video_details."""
        return self.get_video_details(item_id, **kwargs)

    # ------------------------------------------------------------------
    # YouTube-specific methods
    # ------------------------------------------------------------------

    def search_videos(
        self,
        query: str,
        max_results: int = 20,
    ) -> AdapterResult:
        """Search YouTube for videos matching *query*.

        Parameters
        ----------
        query : str
            Free-text search query (e.g. "breast pump review").
        max_results : int
            Maximum number of results (default 20).

        Returns
        -------
        AdapterResult with *data* containing "results", "total", "query".
        """
        if self.use_mock:
            results = _search_mock_videos(query, max_results)
            return AdapterResult(
                success=True,
                data={
                    "results": results,
                    "total": len(results),
                    "query": query,
                },
                source="mock",
            )

        return AdapterResult(
            success=False,
            data={"results": [], "total": 0, "query": query},
            error="Live YouTube API not yet wired up",
            source="live",
        )

    def get_video_details(self, video_id: str) -> AdapterResult:
        """Get statistics and metadata for a single video.

        Returns
        -------
        AdapterResult with *data* containing "video" dict or None.
        """
        if self.use_mock:
            for video in MOCK_VIDEOS:
                if video["video_id"] == video_id:
                    return AdapterResult(
                        success=True,
                        data={"video": copy.deepcopy(video)},
                        source="mock",
                    )
            return AdapterResult(
                success=False,
                data={"video": None},
                error=f"Video not found: {video_id}",
                source="mock",
            )

        return AdapterResult(
            success=False,
            data={"video": None},
            error="Live YouTube API not yet wired up",
            source="live",
        )

    def get_video_comments(
        self,
        video_id: str,
        max_results: int = 50,
    ) -> AdapterResult:
        """Get comments for a specific video.

        Returns
        -------
        AdapterResult with *data* containing "comments", "video_id".
        """
        if self.use_mock:
            comments = MOCK_COMMENTS.get(video_id, [])[:max_results]
            return AdapterResult(
                success=True,
                data={
                    "comments": copy.deepcopy(comments),
                    "video_id": video_id,
                    "total": len(comments),
                },
                source="mock",
            )

        return AdapterResult(
            success=False,
            data={"comments": [], "video_id": video_id},
            error="Live YouTube API not yet wired up",
            source="live",
        )

    def analyze_trending(
        self,
        category: str = "baby",
        max_results: int = 10,
    ) -> AdapterResult:
        """Find trending videos in the given category.

        Parameters
        ----------
        category : str
            Category to search (e.g. "baby", "breastfeeding").
        max_results : int
            Maximum trending results to return.

        Returns
        -------
        AdapterResult with *data* containing "results", "category".
        """
        if self.use_mock:
            seed = TRENDING_SEEDS.get(category, [])[:max_results]
            return AdapterResult(
                success=True,
                data={
                    "results": copy.deepcopy(seed),
                    "category": category,
                    "total": len(seed),
                },
                source="mock",
            )

        return AdapterResult(
            success=False,
            data={"results": [], "category": category},
            error="Live YouTube API not yet wired up",
            source="live",
        )


# ---------------------------------------------------------------------------
# Internal helpers
# ---------------------------------------------------------------------------


def _search_mock_videos(query: str, max_results: int) -> list[dict[str, Any]]:
    """Keyword-score matching against the mock video catalogue.

    Uses per-word substring matching so that, e.g., query word 'products'
    still matches text containing 'product' (without requiring an exact
    word-boundary match).
    """
    q_words = query.lower().split()
    scored: list[tuple[dict[str, Any], int]] = []

    if not q_words:
        return [copy.deepcopy(v) for v in MOCK_VIDEOS[:max_results]]

    for video in MOCK_VIDEOS:
        text = (
            video["title"]
            + " "
            + video["description"]
            + " "
            + video["channel_title"]
            + " "
            + " ".join(video["tags"])
        ).lower()

        # Substring matching: each query word counts 2 points if it is a
        # substring of any word in *text*, or if *any* word in the text
        # starts with the query word (handles stems / partial misses).
        score = 0
        for qw in q_words:
            # Prefer exact match (2 points), fall back to substring (1 point)
            if qw in text:
                score += 2
            elif any(qw in word for word in text.split()):
                score += 1

        if score > 0:
            scored.append((video, score))

    scored.sort(key=lambda x: -x[1])
    return [copy.deepcopy(v) for v, _ in scored[:max_results]]
