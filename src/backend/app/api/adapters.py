"""REST API endpoints for external data adapters (Amazon, Reddit, YouTube).

All endpoints default to mock mode so the API works out of the box in
development without any API keys.
"""

from __future__ import annotations

from fastapi import APIRouter, Query, HTTPException

from app.adapters import AmazonAdapter, RedditAdapter, YouTubeAdapter

router = APIRouter(prefix="/api/adapters", tags=["Adapters"])

# ------------------------------------------------------------------
# Amazon
# ------------------------------------------------------------------


@router.get("/amazon/search")
def amazon_search(
    query: str = Query(..., description="Search query (e.g. 'breast pump')"),
    category: str | None = Query(None, description="Optional category filter"),
    max_results: int = Query(20, description="Maximum results to return"),
):
    """Search the Amazon product catalogue."""
    adapter = AmazonAdapter()
    result = adapter.search_products(query, category, max_results)
    return {"success": result.success, "data": result.data, "source": result.source}


@router.get("/amazon/product/{asin}")
def amazon_product(asin: str):
    """Get full product details for an ASIN.

    Unwraps ``data.product`` so that ``title``, ``price``, etc. are
    directly accessible under ``data``.
    """
    adapter = AmazonAdapter()
    result = adapter.get_product(asin)
    data = result.data or {}
    if isinstance(data, dict) and "product" in data:
        data = data["product"]
    return {"success": result.success, "data": data, "source": result.source}


@router.get("/amazon/reviews/{asin}")
def amazon_reviews(
    asin: str,
    max_reviews: int = Query(50, description="Maximum reviews to return"),
):
    """Get customer reviews for an ASIN."""
    adapter = AmazonAdapter()
    result = adapter.get_reviews(asin, max_reviews)
    return {"success": result.success, "data": result.data, "source": result.source}


@router.get("/amazon/best-sellers")
def amazon_best_sellers(
    category: str | None = Query(None, description="Optional category filter"),
    max_results: int = Query(20, description="Maximum results"),
):
    """Get Amazon best-seller list."""
    adapter = AmazonAdapter()
    result = adapter.get_best_sellers(category, max_results)
    return {"success": result.success, "data": result.data, "source": result.source}


@router.get("/amazon/analyze-listing/{asin}")
def amazon_analyze_listing(asin: str):
    """Analyze the quality of a product listing (title, bullets, images, A+)."""
    adapter = AmazonAdapter()
    result = adapter.analyze_listing(asin)
    return {"success": result.success, "data": result.data, "source": result.source}


# ------------------------------------------------------------------
# Reddit
# ------------------------------------------------------------------


@router.get("/reddit/search")
def reddit_search(
    subreddit: str = Query("BabyBumps", description="Subreddit to search"),
    query: str = Query("", description="Search keywords (empty = trending)"),
    limit: int = Query(25, description="Maximum posts to return"),
):
    """Search posts in a subreddit."""
    adapter = RedditAdapter()
    result = adapter.search_subreddit(subreddit, query, limit)
    return {"success": result.success, "data": result.data, "source": result.source}


@router.get("/reddit/comments/{post_id}")
def reddit_comments(
    post_id: str,
    limit: int = Query(50, description="Maximum comments"),
):
    """Get comments on a Reddit post."""
    adapter = RedditAdapter()
    result = adapter.get_post_comments(post_id, limit)
    return {"success": result.success, "data": result.data, "source": result.source}


@router.post("/reddit/sentiment")
def reddit_sentiment():
    """Analyze sentiment of all mock Reddit posts."""
    adapter = RedditAdapter()
    result = adapter.analyze_sentiment()
    return {"success": result.success, "data": result.data, "source": result.source}


# ------------------------------------------------------------------
# YouTube
# ------------------------------------------------------------------


@router.get("/youtube/search")
def youtube_search(
    query: str = Query(..., description="Search query"),
    max_results: int = Query(20, description="Maximum results"),
):
    """Search YouTube videos."""
    adapter = YouTubeAdapter()
    result = adapter.search_videos(query, max_results)
    return {"success": result.success, "data": result.data, "source": result.source}


@router.get("/youtube/video/{video_id}")
def youtube_video(video_id: str):
    """Get video statistics and metadata."""
    adapter = YouTubeAdapter()
    result = adapter.get_video_details(video_id)
    return {"success": result.success, "data": result.data, "source": result.source}


@router.get("/youtube/comments/{video_id}")
def youtube_comments(
    video_id: str,
    max_results: int = Query(50, description="Maximum comments"),
):
    """Get comments on a YouTube video."""
    adapter = YouTubeAdapter()
    result = adapter.get_video_comments(video_id, max_results)
    return {"success": result.success, "data": result.data, "source": result.source}


@router.get("/youtube/trending")
def youtube_trending(
    category: str = Query("baby", description="Category (baby, breastfeeding)"),
    max_results: int = Query(10, description="Maximum results"),
):
    """Find trending videos in a category."""
    adapter = YouTubeAdapter()
    result = adapter.analyze_trending(category, max_results)
    return {"success": result.success, "data": result.data, "source": result.source}
