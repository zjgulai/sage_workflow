"""Reddit API adapter with mock data for baby/mom community research.

Provides access to subreddit search, post comments, and basic keyword-based
sentiment analysis of posts and comments.
"""

from __future__ import annotations

import copy
import re
from typing import Any, Optional

from app.adapters.base import AdapterResult, BaseAdapter

# ---------------------------------------------------------------------------
# Mock subreddit posts (baby/mom focus)
# ---------------------------------------------------------------------------

MOCK_POSTS: dict[str, list[dict[str, Any]]] = {
    "BabyBumps": [
        {
            "post_id": "p1b1",
            "title": "What breast pump did you actually use and love?",
            "body": "I'm 32 weeks and trying to decide between the Spectra S1 and the Momcozy M5 wearable. I work from home but travel occasionally. What did you actually end up using regularly vs what collected dust?",
            "author": "pump-curious-mom",
            "subreddit": "BabyBumps",
            "score": 342,
            "upvote_ratio": 0.94,
            "num_comments": 86,
            "created_utc": "2026-06-10T14:30:00Z",
            "flair": "Product Question",
            "url": "https://reddit.com/r/BabyBumps/comments/p1b1",
        },
        {
            "post_id": "p2b1",
            "title": "PSA: Hatch Rest vs Hatch Rest+ — what nobody tells you",
            "body": "I've seen so many people recommend the Hatch Rest without mentioning the caveats. The Rest+ has a battery backup, a better speaker, and a clock that actually works during power outages. If you're on the fence, splurge for the Plus. Also the subscription is optional despite what Target displays suggest.",
            "author": "nightlight-ninja",
            "subreddit": "BabyBumps",
            "score": 891,
            "upvote_ratio": 0.97,
            "num_comments": 124,
            "created_utc": "2026-06-08T09:15:00Z",
            "flair": "Tips & Tricks",
            "url": "https://reddit.com/r/BabyBumps/comments/p2b1",
        },
        {
            "post_id": "p3b1",
            "title": "Registry must-haves vs waste of money — share your experience",
            "body": "Building my registry and overwhelmed by the checklists. What items were genuinely lifesavers in the first 3 months? What ended up being a complete waste? Trying to stay practical.",
            "author": "first-time-mama-2026",
            "subreddit": "BabyBumps",
            "score": 523,
            "upvote_ratio": 0.96,
            "num_comments": 201,
            "created_utc": "2026-06-05T16:45:00Z",
            "flair": "Registry",
            "url": "https://reddit.com/r/BabyBumps/comments/p3b1",
        },
        {
            "post_id": "p4b1",
            "title": "Third trimester insomnia is no joke — how are you coping?",
            "body": "32+5 and I've been awake since 3am. Maternity pillow helps but I still can't get comfortable. Anyone found a prenatal sleep routine that actually works? Melatonin is out since my OB said no.",
            "author": "sleepless-in-seattle",
            "subreddit": "BabyBumps",
            "score": 445,
            "upvote_ratio": 0.95,
            "num_comments": 167,
            "created_utc": "2026-06-12T11:00:00Z",
            "flair": "Vent",
            "url": "https://reddit.com/r/BabyBumps/comments/p4b1",
        },
        {
            "post_id": "p5b1",
            "title": "Nuna vs Uppababy — which stroller system wins long term?",
            "body": "We're between the Nuna Mixx Next and Uppababy Cruz V2. Both get great reviews but I'm worried about longevity. Anyone used either for 2+ kids? How do they hold up? Our primary use is urban walking and public transit.",
            "author": "stroller-wars-2026",
            "subreddit": "BabyBumps",
            "score": 312,
            "upvote_ratio": 0.93,
            "num_comments": 98,
            "created_utc": "2026-06-01T08:30:00Z",
            "flair": "Product Question",
            "url": "https://reddit.com/r/BabyBumps/comments/p5b1",
        },
    ],
    "breastfeeding": [
        {
            "post_id": "p1bf",
            "title": "Help! Oversupply making nursing miserable for both of us",
            "body": "Baby is 3 weeks old and my supply came in like a firehose. She chokes, pulls off, and gets frustrated. LC says it'll regulate but in the meantime I'm dreading feeds. Laid-back position helps a little but not enough. Anyone else go through this?",
            "author": "over-supply-momma",
            "subreddit": "breastfeeding",
            "score": 287,
            "upvote_ratio": 0.96,
            "num_comments": 143,
            "created_utc": "2026-06-11T19:20:00Z",
            "flair": "Support Needed",
            "url": "https://reddit.com/r/breastfeeding/comments/p1bf",
        },
        {
            "post_id": "p2bf",
            "title": "Best hands-free pump for exclusive pumping?",
            "body": "My baby is in the NICU so I'm exclusively pumping for now. I have the hospital-grade Medela but want something portable for home. Budget is ~$200. Currently considering Willow Go vs Momcozy M5. Real-world reviews appreciated!",
            "author": "nicu-mama-pump",
            "subreddit": "breastfeeding",
            "score": 198,
            "upvote_ratio": 0.92,
            "num_comments": 76,
            "created_utc": "2026-06-07T14:00:00Z",
            "flair": "Product Question",
            "url": "https://reddit.com/r/breastfeeding/comments/p2bf",
        },
        {
            "post_id": "p3bf",
            "title": "Silverettes are worth every penny — change my mind?",
            "body": "After 2 weeks of cracked nipples and dreading every latch, I bought Silverette nursing cups. 48 hours later I'm a new person. They're expensive ($50 for two little cups) but the healing difference is incredible. Curious if others had the same experience?",
            "author": "silver-lining-mama",
            "subreddit": "breastfeeding",
            "score": 634,
            "upvote_ratio": 0.98,
            "num_comments": 112,
            "created_utc": "2026-06-09T22:15:00Z",
            "flair": "Product Review",
            "url": "https://reddit.com/r/breastfeeding/comments/p3bf",
        },
    ],
    "NewParents": [
        {
            "post_id": "p1np",
            "title": "The 4-month sleep regression hit HARD — need survival tips",
            "body": "My 17-week-old was sleeping 7-hour stretches and suddenly we're back to waking every 90 minutes. I've read all the sleep training books but in the moment nothing seems to work. Send coffee and advice.",
            "author": "tired-new-dad-2026",
            "subreddit": "NewParents",
            "score": 756,
            "upvote_ratio": 0.97,
            "num_comments": 234,
            "created_utc": "2026-06-13T03:45:00Z",
            "flair": "Sleep",
            "url": "https://reddit.com/r/NewParents/comments/p1np",
        },
    ],
}

MOCK_COMMENTS: dict[str, list[dict[str, Any]]] = {
    "p1b1": [
        {
            "comment_id": "c1",
            "post_id": "p1b1",
            "author": "bf-pro-2026",
            "body": "I have both the Spectra S1 and Momcozy M5. Spectra is better for primary pumping (stronger suction, more consistent). Momcozy is great for on-the-go but definitely secondary. If I had to pick one, Spectra S1 hands down.",
            "score": 124,
            "created_utc": "2026-06-10T15:00:00Z",
        },
        {
            "comment_id": "c2",
            "post_id": "p1b1",
            "author": "mom-of-two-2024",
            "body": "Momcozy M5 changed my life. With a toddler chasing me around I don't have time to sit tethered to a wall. Output is close enough to my spectra that I don't worry. Just make sure you get the right flange size!",
            "score": 89,
            "created_utc": "2026-06-10T15:45:00Z",
        },
        {
            "comment_id": "c3",
            "post_id": "p1b1",
            "author": "lc-megan-rn",
            "body": "Lactation consultant here — the most important factor is flange fit, not brand. Get measured by a LC before investing. That said, Spectra S1 is our most-recommened for primary use in terms of reliability and suction strength.",
            "score": 201,
            "created_utc": "2026-06-11T08:30:00Z",
        },
    ],
    "p2bf": [
        {
            "comment_id": "c4",
            "post_id": "p2bf",
            "author": "nicu-nurse-jen",
            "body": "For exclusive pumping I'd recommend Willow Go over Momcozy. The collection cups are lower profile and the suction is stronger. Also Willow has a NICU discount program — ask your social worker about it.",
            "score": 67,
            "created_utc": "2026-06-07T15:30:00Z",
        },
        {
            "comment_id": "c5",
            "post_id": "p2bf",
            "author": "pumping-at-work",
            "body": "Momcozy M5 user here! I pump 4x a day at work and get consistent output. The app is a bit buggy but the pump itself is solid. Battery lasts about 4 sessions. For $160 it's hard to beat.",
            "score": 45,
            "created_utc": "2026-06-08T12:00:00Z",
        },
    ],
    "p3np": [
        {
            "comment_id": "c6",
            "post_id": "p1np",
            "author": "sleep-train-survivor",
            "body": "We survived 4 months with a strict routine: bath, book, feed, bed by 7pm. Used the Hatch Rest with a red light and white noise. It took 2 weeks but she eventually consolidated. Stay consistent — it feels impossible until it suddenly works!",
            "score": 156,
            "created_utc": "2026-06-13T05:00:00Z",
        },
        {
            "comment_id": "c7",
            "post_id": "p1np",
            "author": "peds-ot-mom",
            "body": "Check for teething or an ear infection first! My baby's sleep regression was actually an ear infection. Also, weighted sleep sacks helped us get longer stretches once we got the all-clear from the ped.",
            "score": 98,
            "created_utc": "2026-06-13T06:30:00Z",
        },
    ],
}

# ---------------------------------------------------------------------------
# Sentiment analysis helpers
# ---------------------------------------------------------------------------

POSITIVE_WORDS: set[str] = {
    "love", "amazing", "great", "best", "wonderful", "fantastic", "perfect",
    "life-changing", "worth", "recommend", "excellent", "saved", "helpful",
    "happy", "incredible", "changed my life", "easy", "convenient",
}
NEGATIVE_WORDS: set[str] = {
    "hate", "terrible", "worst", "awful", "useless", "broke", "waste",
    "regret", "disappointed", "poor", "frustrating", "impossible", "dread",
    "nightmare", "overwhelmed", "struggling", "uncomfortable",
}


def _keyword_sentiment(text: str) -> float:
    """Return a sentiment score in [-1.0, 1.0] based on keyword matching."""
    lower = text.lower()
    pos = sum(1 for w in POSITIVE_WORDS if w in lower)
    neg = sum(1 for w in NEGATIVE_WORDS if w in lower)
    total = pos + neg
    if total == 0:
        return 0.0
    return round((pos - neg) / total, 3)


# ---------------------------------------------------------------------------
# RedditAdapter
# ---------------------------------------------------------------------------


class RedditAdapter(BaseAdapter):
    """Adapter for the Reddit API (praw / OAuth2).

    Usage
    -----
    >>> adapter = RedditAdapter()
    >>> result = adapter.search_subreddit("BabyBumps", "breast pump")
    >>> result.success
    True
    """

    # ------------------------------------------------------------------
    # Standard interface (inherited from BaseAdapter)
    # ------------------------------------------------------------------

    def search(self, query: str, **kwargs) -> AdapterResult:
        """Search across a subreddit (calls search_subreddit)."""
        subreddit = kwargs.pop("subreddit", "all")
        return self.search_subreddit(subreddit, query, **kwargs)

    def get_details(self, item_id: str, **kwargs) -> AdapterResult:
        """Get a single post with its comments."""
        return self.get_post_comments(item_id, **kwargs)

    # ------------------------------------------------------------------
    # Reddit-specific methods
    # ------------------------------------------------------------------

    def search_subreddit(
        self,
        subreddit: str,
        query: str = "",
        limit: int = 25,
    ) -> AdapterResult:
        """Search for posts within a subreddit.

        Parameters
        ----------
        subreddit : str
            Name of the subreddit (e.g. "BabyBumps", "breastfeeding").
        query : str
            Search keywords.  Empty string returns trending posts.
        limit : int
            Maximum number of posts to return (default 25).

        Returns
        -------
        AdapterResult with *data* containing "posts", "total", "subreddit".
        """
        if self.use_mock:
            posts = _search_mock_posts(subreddit, query, limit)
            return AdapterResult(
                success=True,
                data={
                    "posts": posts,
                    "total": len(posts),
                    "subreddit": subreddit,
                    "query": query,
                },
                source="mock",
            )

        return AdapterResult(
            success=False,
            data={"posts": [], "total": 0, "subreddit": subreddit},
            error="Live Reddit API not yet wired up",
            source="live",
        )

    def get_post_comments(
        self,
        post_id: str,
        limit: int = 50,
    ) -> AdapterResult:
        """Get comments on a specific Reddit post.

        Parameters
        ----------
        post_id : str
            The post ID (e.g. "p1b1").
        limit : int
            Maximum number of comments to return.

        Returns
        -------
        AdapterResult with *data* containing "comments", "post_id".
        """
        if self.use_mock:
            comments = MOCK_COMMENTS.get(post_id, [])[:limit]
            return AdapterResult(
                success=True,
                data={"comments": copy.deepcopy(comments), "post_id": post_id},
                source="mock",
            )

        return AdapterResult(
            success=False,
            data={"comments": [], "post_id": post_id},
            error="Live Reddit API not yet wired up",
            source="live",
        )

    def analyze_sentiment(
        self,
        posts: list[dict[str, Any]] | None = None,
    ) -> AdapterResult:
        """Perform keyword-based sentiment analysis on a collection of posts.

        If *posts* is None, all mock posts are analysed instead.

        Returns
        -------
        AdapterResult with *data* containing:
          - overall_sentiment: float in [-1.0, 1.0]
          - total_posts: int
          - positive_ratio: float
          - negative_ratio: float
          - neutral_ratio: float
          - breakdown: list of per-post scores
        """
        if self.use_mock:
            if posts is None:
                posts = []
                for sub_posts in MOCK_POSTS.values():
                    posts.extend(sub_posts)

            breakdown = []
            pos_count = neg_count = neu_count = 0

            for post in posts:
                text = f"{post['title']} {post.get('body', '')}"
                score = _keyword_sentiment(text)
                breakdown.append({
                    "post_id": post["post_id"],
                    "title": post["title"],
                    "sentiment_score": score,
                    "label": "positive" if score > 0.05 else ("negative" if score < -0.05 else "neutral"),
                })
                if score > 0.05:
                    pos_count += 1
                elif score < -0.05:
                    neg_count += 1
                else:
                    neu_count += 1

            total = len(breakdown) or 1
            return AdapterResult(
                success=True,
                data={
                    "overall_sentiment": round(
                        sum(b["sentiment_score"] for b in breakdown) / total, 3
                    ),
                    "total_posts": len(breakdown),
                    "positive_ratio": round(pos_count / total, 3),
                    "negative_ratio": round(neg_count / total, 3),
                    "neutral_ratio": round(neu_count / total, 3),
                    "breakdown": breakdown,
                },
                source="mock",
            )

        return AdapterResult(
            success=False,
            data={},
            error="Live Reddit API not yet wired up",
            source="live",
        )


# ---------------------------------------------------------------------------
# Internal helpers
# ---------------------------------------------------------------------------


def _search_mock_posts(
    subreddit: str,
    query: str,
    limit: int,
) -> list[dict[str, Any]]:
    """Search mock posts by subreddit name and optional query keywords."""
    q_words = query.lower().split()

    all_posts: list[dict[str, Any]] = []
    for sr, posts in MOCK_POSTS.items():
        if sr.lower() == subreddit.lower():
            all_posts.extend(posts)

    if not all_posts:
        # Fallback: collect from all subreddits if name doesn't match
        for posts in MOCK_POSTS.values():
            all_posts.extend(posts)

    if not q_words:
        return [copy.deepcopy(p) for p in all_posts[:limit]]

    scored: list[tuple[dict[str, Any], int]] = []
    for post in all_posts:
        text = (post["title"] + " " + post.get("body", "")).lower()
        score = sum(2 for w in q_words if w in text)
        if score > 0:
            scored.append((post, score))

    scored.sort(key=lambda x: -x[1])
    return [copy.deepcopy(p) for p, _ in scored[:limit]]
