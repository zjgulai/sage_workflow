"""Tests for external API adapters."""
import pytest


def test_amazon_search_returns_results():
    from app.adapters import AmazonAdapter

    amz = AmazonAdapter()
    r = amz.search_products("breast pump")
    assert r.success
    assert r.source == "mock"
    assert r.data.get("total", 0) > 0
    products = r.data.get("results", [])
    assert len(products) > 0
    assert "asin" in products[0]
    assert "title" in products[0]
    assert "price" in products[0]


def test_amazon_get_product():
    from app.adapters import AmazonAdapter

    amz = AmazonAdapter()
    r = amz.get_product("B0EXAMPLE1")
    assert r.success
    p = r.data.get("product", {})
    assert p["asin"] == "B0EXAMPLE1"
    assert len(p["title"]) > 10


def test_amazon_get_product_not_found():
    from app.adapters import AmazonAdapter

    amz = AmazonAdapter()
    r = amz.get_product("NONEXISTENT999")
    assert not r.success
    assert "not found" in r.error.lower()


def test_amazon_reviews():
    from app.adapters import AmazonAdapter

    amz = AmazonAdapter()
    r = amz.get_reviews("B0EXAMPLE1")
    assert r.success
    reviews = r.data.get("reviews", [])
    assert len(reviews) >= 1


def test_amazon_best_sellers():
    from app.adapters import AmazonAdapter

    amz = AmazonAdapter()
    r = amz.get_best_sellers("Baby")
    assert r.success
    assert r.data.get("total", 0) >= 3


def test_reddit_search():
    from app.adapters import RedditAdapter

    reddit = RedditAdapter()
    r = reddit.search_subreddit("BabyBumps")
    assert r.success
    assert r.source == "mock"
    assert len(r.data.get("posts", [])) > 0


def test_youtube_search():
    from app.adapters import YouTubeAdapter

    yt = YouTubeAdapter()
    r = yt.search_videos("baby products")
    assert r.success
    assert r.source == "mock"
    videos = r.data.get("results", [])
    assert len(videos) > 0
    assert "video_id" in videos[0]


def test_youtube_trending():
    from app.adapters import YouTubeAdapter

    yt = YouTubeAdapter()
    r = yt.analyze_trending("baby")
    assert r.success
    assert len(r.data.get("results", [])) > 0


def test_adapter_result_to_dict():
    from app.adapters.base import AdapterResult

    r = AdapterResult(success=True, data={"key": "value"}, source="mock")
    d = r.to_dict()
    assert d["success"] == True
    assert d["data"] == {"key": "value"}
    assert d["source"] == "mock"


def test_adapter_falls_back_to_mock_without_key():
    from app.adapters import AmazonAdapter

    amz = AmazonAdapter()  # no api_key
    assert amz.use_mock == True
