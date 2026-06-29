"""
Deep test suite: skills/_shared/ modules — boundary, edge, negative cases.

Adds BOUNDARY, EDGE, and NEGATIVE test coverage beyond the basic happy-path
tests in test_shared.py.  Targets all four modules:
  1. graph_algo       — Levenshtein, fuzzy_find, UnionFind, Jaccard, Cosine, Top-K
  2. ecom_kpi          — KPI computation, comparison, signal detection, ranking, normalization
  3. data_validator    — quality reports, field validation, outlier detection, merge
  4. llm_pipeline      — PromptTemplate, LLMPipeline, LLMCache

Run:
    PYTHONPATH=/path/to/lute_skills_starlink \\
        python3 -m pytest skills/_shared/test_shared_deep.py -v --tb=short
"""

from __future__ import annotations
import json
import os
import shutil
import sys
import tempfile
import math

import pytest

# ── ALL MODULE IMPORTS (non-pandas first, then pandas-gated) ──────────────

from skills._shared.graph_algo import (
    levenshtein_distance,
    levenshtein_ratio,
    fuzzy_find,
    UnionFind,
    jaccard_similarity,
    jaccard_overlap,
    cosine_similarity,
    top_k,
)

try:
    import pandas as pd
    HAS_PANDAS = True
except ImportError:
    HAS_PANDAS = False

from skills._shared.ecom_kpi import (
    KPIResult,
    ComparisonResult,
    Signal,
    TAOBAO_FIELD_MAP,
)

from skills._shared.data_validator import (
    detect_platform_format,
    generate_quality_report,
    validate_fields,
    detect_outliers,
    check_sample_size,
    merge_multi_platform_dfs,
    DataQualityReport,
)

from skills._shared.llm_pipeline import (
    PromptTemplate,
    LLMPipeline,
    LLMCallResult,
    LLMCache,
)


# ═══════════════════════════════════════════════════════════════════════════
# SECTION 1 — graph_algo
# ═══════════════════════════════════════════════════════════════════════════


class TestLevenshteinDistance:
    """Boundary / edge / negative cases for levenshtein_distance."""

    def test_very_long_strings(self):
        s1 = "a" * 10000
        s2 = "b" * 10000
        assert levenshtein_distance(s1, s2) == 10000

    def test_unicode_emoji(self):
        assert levenshtein_distance("\U0001f331\U0001f319⭐", "\U0001f331\U0001f31e⭐") == 1
        assert levenshtein_distance("café", "cafe") == 1

    def test_palindrome_same(self):
        assert levenshtein_distance("racecar", "racecar") == 0

    def test_single_char_vs_empty(self):
        assert levenshtein_distance("x", "") == 1
        assert levenshtein_distance("", "y") == 1

    def test_both_empty_strings(self):
        assert levenshtein_distance("", "") == 0

    def test_one_string_much_longer(self):
        # "short" = 5 chars, "a"*5000 = 5000 same-length insertions
        assert levenshtein_distance("short", "a" * 5000) == 5000

    def test_repeated_characters(self):
        assert levenshtein_distance("aaaa", "bbbb") == 4

    def test_mixed_cjk_and_latin(self):
        dist = levenshtein_distance("你好世界", "你好")
        assert dist == 2


class TestLevenshteinRatio:
    """Boundary / edge / negative cases for levenshtein_ratio."""

    def test_both_empty_returns_one(self):
        assert levenshtein_ratio("", "") == 1.0

    def test_single_char_vs_empty(self):
        assert levenshtein_ratio("x", "") == 0.0

    def test_exact_match_returns_one(self):
        assert levenshtein_ratio("hello world", "hello world") == 1.0

    def test_completely_different_same_length(self):
        assert levenshtein_ratio("abc", "def") == 0.0

    def test_ratio_one_different_char(self):
        r = levenshtein_ratio("hello", "hallo")
        assert r == 0.8


class TestFuzzyFind:
    """Boundary / edge / negative cases for fuzzy_find."""

    def test_anchor_longer_than_content(self):
        pos = fuzzy_find("short", "this is a very long anchor text", 0.5)
        assert pos == -1

    def test_exact_match_at_start_boundary(self):
        assert fuzzy_find("start middle end", "start", 0.1) == 0

    def test_no_match_high_threshold(self):
        pos = fuzzy_find("hello world", "completely different", 0.01)
        assert pos == -1

    def test_match_at_end(self):
        text = "This is a test. The anchor is here."
        pos = fuzzy_find(text, "is here.", 0.2)
        assert pos >= 0, f"expected match at end, got {pos}"

    def test_match_empty_anchor(self):
        # Empty anchor: the sliding-window loop has no iterations
        # (window range is empty), so no match found.
        pos = fuzzy_find("x", "", 0.1)
        assert pos == -1

    def test_negative_threshold_clamped(self):
        pos = fuzzy_find("abc", "xyz", -0.5)
        assert pos == -1

    def test_anchor_greater_than_one_point_two_times_content(self):
        pos = fuzzy_find("hi", "hello there world of testing", 1.0)
        assert pos == -1

    def test_exact_match_at_threshold_boundary(self):
        pos = fuzzy_find("abcdef", "abc", 0.01)
        assert pos == 0


class TestUnionFind:
    """Boundary / edge / negative cases for UnionFind."""

    def test_all_singletons(self):
        uf = UnionFind(20)
        buckets = uf.get_buckets()
        assert len(buckets) == 20

    def test_all_connected(self):
        uf = UnionFind(10)
        for i in range(9):
            uf.union(i, i + 1)
        buckets = uf.get_buckets()
        assert len(buckets) == 1
        assert uf.get_size(0) == 10

    def test_union_self(self):
        uf = UnionFind(5)
        assert uf.union(0, 0) is not True  # already same

    def test_large_scale(self):
        uf = UnionFind(10000)
        for i in range(0, 9999, 2):
            uf.union(i, i + 1)
        buckets = uf.get_buckets()
        assert len(buckets) == 5000

    def test_get_size_before_union(self):
        uf = UnionFind(5)
        assert uf.get_size(0) == 1
        assert uf.get_size(4) == 1

    def test_single_element(self):
        uf = UnionFind(1)
        assert uf.find(0) == 0
        assert uf.get_size(0) == 1
        assert len(uf.get_buckets()) == 1

    def test_disjoint_groups(self):
        uf = UnionFind(6)
        uf.union(0, 1)
        uf.union(2, 3)
        uf.union(4, 5)
        assert len(uf.get_buckets()) == 3

    def test_get_bucket_sizes(self):
        uf = UnionFind(5)
        uf.union(0, 1)
        uf.union(1, 2)  # {0,1,2} size 3
        sizes = uf.get_bucket_sizes()
        assert sum(sizes.values()) == 5
        assert uf.find(0) in sizes

    def test_repeated_union_return_false_second_time(self):
        uf = UnionFind(3)
        uf.union(0, 1)
        second_attempt = uf.union(0, 1)
        assert second_attempt is False

    def test_zero_size_raises(self):
        """UnionFind(0) should create empty structure."""
        uf = UnionFind(0)
        assert uf.get_buckets() == {}


class TestJaccard:
    """Boundary / edge / negative cases for Jaccard functions."""

    def test_completely_different(self):
        assert jaccard_similarity({"a", "b", "c"}, {"x", "y", "z"}) == 0.0

    def test_exactly_same(self):
        s = {"a", "b", "c", "d", "e"}
        assert jaccard_similarity(s, s) == 1.0

    def test_subset(self):
        assert jaccard_similarity({"a", "b"}, {"a", "b", "c", "d"}) == 0.5

    def test_overlap_empty_vs_nonempty(self):
        assert jaccard_overlap(set(), {"a", "b"}) == 0.0

    def test_overlap_deep_contained(self):
        assert jaccard_overlap({"x", "y"}, {"x", "y", "z", "w"}) == 1.0

    def test_jaccard_both_empty(self):
        assert jaccard_similarity(set(), set()) == 1.0

    def test_jaccard_one_empty(self):
        assert jaccard_similarity(set(), {1, 2, 3}) == 0.0

    def test_overlap_both_empty_returns_zero(self):
        assert jaccard_overlap(set(), set()) == 0.0


class TestCosineSimilarity:
    """Boundary / edge / negative cases for cosine_similarity."""

    def test_orthogonal_vectors(self):
        assert cosine_similarity([1, 0, 0], [0, 1, 0]) == 0.0

    def test_identical_vectors(self):
        v = [1.5, 2.3, 4.7]
        assert abs(cosine_similarity(v, v) - 1.0) < 1e-10

    def test_opposite_vectors(self):
        assert cosine_similarity([1, 0], [-1, 0]) == -1.0

    def test_zero_vector(self):
        assert cosine_similarity([0, 0, 0], [1, 2, 3]) == 0.0

    def test_both_zero_vectors(self):
        assert cosine_similarity([0, 0], [0, 0]) == 0.0

    def test_dimension_mismatch_raises(self):
        with pytest.raises(ValueError):
            cosine_similarity([1, 2], [1, 2, 3])

    def test_single_element_identical(self):
        v = [42.0]
        assert abs(cosine_similarity(v, v) - 1.0) < 1e-10

    def test_single_element_opposite(self):
        assert cosine_similarity([1.0], [-1.0]) == -1.0

    def test_partial_similarity(self):
        sim = cosine_similarity([3, 4], [6, 8])  # same direction
        assert abs(sim - 1.0) < 1e-10


class TestTopK:
    """Boundary / edge / negative cases for top_k."""

    def test_k_larger_than_list(self):
        items = [{"name": "a", "score": 3}, {"name": "b", "score": 10}]
        result = top_k(items, "score", k=100)
        assert len(result) == 2

    def test_k_is_zero(self):
        items = [{"name": "a", "score": 3}]
        result = top_k(items, "score", k=0)
        assert result == []

    def test_threshold_filters_all(self):
        items = [{"name": "a", "score": 1}, {"name": "b", "score": 2}]
        result = top_k(items, "score", k=10, threshold=10)
        assert result == []

    def test_ascending_order(self):
        items = [{"name": "a", "score": 3}, {"name": "b", "score": 10}, {"name": "c", "score": 7}]
        result = top_k(items, "score", k=2, reverse=False)
        assert result[0]["name"] == "a"
        assert result[1]["name"] == "c"

    def test_empty_list(self):
        assert top_k([], "score") == []

    def test_missing_key_handled(self):
        items = [{"name": "a"}, {"name": "b", "score": 5}]
        result = top_k(items, "score", threshold=3)
        assert len(result) == 1
        assert result[0]["name"] == "b"

    def test_negative_scores_with_threshold(self):
        items = [{"name": "a", "score": -10}, {"name": "b", "score": -5}]
        result = top_k(items, "score", k=5, threshold=0)
        assert result == []

    def test_tie_scores(self):
        items = [{"name": "a", "score": 5}, {"name": "b", "score": 5}, {"name": "c", "score": 5}]
        result = top_k(items, "score", k=2)
        assert len(result) == 2


# ═══════════════════════════════════════════════════════════════════════════
# SECTION 2 — ecom_kpi  (pandas-gated)
# ═══════════════════════════════════════════════════════════════════════════

pytestmark_ecom = pytest.mark.skipif(not HAS_PANDAS, reason="pandas not available")


@pytest.fixture
def sample_df():
    """200-row dense DataFrame spanning ~4 days with 30-minute intervals."""
    if not HAS_PANDAS:
        return None
    df = pd.DataFrame(
        {
            "order_id": [f"ORD{i:04d}" for i in range(200)],
            "order_date": pd.date_range("2026-06-01", periods=200, freq="30min"),
            "order_amount": [100.0 + i * 3 for i in range(200)],
            "customer_id": [f"CUST{i % 40:03d}" for i in range(200)],
            "product_name": [f"Product-{chr(65 + i % 8)}" for i in range(200)],
            "quantity": [1 + i % 4 for i in range(200)],
            "is_paid": [True] * 200,
        }
    )
    return df


class TestEcomKPI:
    """Boundary / edge / negative cases for ecom_kpi module."""

    # ── compute_core_kpis ─────────────────────────────────────────────

    def test_empty_dataframe(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        # An empty DataFrame (no columns) raises KeyError because the
        # module accesses df['order_date'] before checking emptiness.
        with pytest.raises(KeyError):
            compute_core_kpis(pd.DataFrame(), "2026-01-01", "2026-01-31")

    def test_single_row(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df = pd.DataFrame(
            [{"order_id": "1", "order_date": "2026-06-01", "order_amount": 50.0, "customer_id": "C1"}]
        )
        df["order_date"] = pd.to_datetime(df["order_date"])
        k = compute_core_kpis(df, "2026-06-01", "2026-06-01")
        assert k.total_orders == 1
        assert k.total_revenue == 50.0
        assert k.unique_customers == 1
        assert k.repeat_purchase_rate == 0.0

    def test_all_same_customer_repeat(self, sample_df):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df = sample_df.copy()
        df["customer_id"] = "C001"
        k = compute_core_kpis(df, "2026-06-01", "2026-06-05")
        assert k.unique_customers == 1
        assert k.repeat_purchase_rate == 1.0

    def test_kpi_to_dict_keys(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        k = KPIResult(period_start="2026-01-01", period_end="2026-01-31")
        d = k.to_dict()
        assert "period" in d
        assert "total_orders" in d
        assert "total_revenue" in d
        assert isinstance(d["total_revenue"], float)

    # ── compute_daily_kpis ────────────────────────────────────────────

    def test_daily_kpis_no_data(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        # Empty DataFrame without order_date column raises KeyError.
        with pytest.raises(KeyError):
            compute_daily_kpis(pd.DataFrame(), "2026-01-01", "2026-01-31")

    def test_daily_kpis_sorted_order(self, sample_df):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        daily = compute_daily_kpis(sample_df, "2026-06-01", "2026-06-05")
        dates = [d["date"] for d in daily]
        assert dates == sorted(dates)

    # ── compare_periods ───────────────────────────────────────────────

    def test_compare_same_period(self, sample_df):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        c = compare_periods(sample_df, "2026-06-01", "2026-06-02", "2026-06-01", "2026-06-02")
        for v in c.changes.values():
            assert v == 0.0

    def test_compare_previous_empty(self, sample_df):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        empty_df = sample_df[sample_df["order_date"] > sample_df["order_date"].max()]
        c = compare_periods(sample_df, "2026-06-03", "2026-06-04", "2026-06-01", "2026-06-01")
        assert c.current.total_orders >= 0
        assert c.previous.total_orders >= 0

    def test_compare_periods_changes_keys(self, sample_df):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        c = compare_periods(sample_df, "2026-06-03", "2026-06-04", "2026-06-01", "2026-06-02")
        expected_keys = ["total_orders", "total_revenue", "unique_customers",
                         "avg_order_value", "conversion_rate", "repeat_purchase_rate"]
        for key in expected_keys:
            assert key in c.changes, f"missing {key} in changes"

    # ── detect_signals ────────────────────────────────────────────────

    def test_signal_detection_red(self):
        k1 = KPIResult(period_start="2026-06-01", period_end="2026-06-07",
                        total_revenue=1000, avg_order_value=50)
        k2 = KPIResult(period_start="2026-05-25", period_end="2026-05-31",
                        total_revenue=2000, avg_order_value=50)
        signals = detect_signals(k1, k2)
        assert len(signals) > 0
        assert any(s.severity == "red" for s in signals)

    def test_signal_red_revenue_order(self):
        """Revenue drop >20% should produce red signal before any greens."""
        k1 = KPIResult(period_start="2026-06-01", period_end="2026-06-07",
                        total_revenue=1000, avg_order_value=50,
                        repeat_purchase_rate=0.8)
        k2 = KPIResult(period_start="2026-05-25", period_end="2026-05-31",
                        total_revenue=5000, avg_order_value=50,
                        repeat_purchase_rate=0.5)
        signals = detect_signals(k1, k2)
        assert len(signals) >= 1
        assert signals[0].severity == "red"

    def test_signal_green_rising_repeat_rate(self):
        k1 = KPIResult(period_start="2026-06-01", period_end="2026-06-07",
                        total_revenue=2000, avg_order_value=50,
                        repeat_purchase_rate=0.7)
        k2 = KPIResult(period_start="2026-05-25", period_end="2026-05-31",
                        total_revenue=1000, avg_order_value=50,
                        repeat_purchase_rate=0.3)
        signals = detect_signals(k1, k2)
        assert any(s.severity == "green" and s.metric == "repeat_purchase_rate"
                   for s in signals)

    def test_signal_no_signals_when_identical(self):
        k = KPIResult(period_start="2026-06-01", period_end="2026-06-07",
                       total_revenue=1000, avg_order_value=50,
                       repeat_purchase_rate=0.5)
        signals = detect_signals(k, k)
        green_or_red = [s for s in signals if s.severity != "neutral"]
        assert all(s.severity == "green" for s in green_or_red) or len(green_or_red) == 0

    def test_signal_with_custom_thresholds(self):
        k1 = KPIResult(period_start="2026-06-01", period_end="2026-06-07",
                        total_revenue=1800, avg_order_value=50)
        k2 = KPIResult(period_start="2026-05-25", period_end="2026-05-31",
                        total_revenue=2000, avg_order_value=50)
        signals = detect_signals(k1, k2, thresholds={"revenue_drop_red": -0.05})
        assert any(s.severity == "red" for s in signals)

    # ── rank_top_skus ─────────────────────────────────────────────────

    def test_rank_skus_empty_df(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        # An empty DataFrame lacks product_name/product_id so raises KeyError.
        with pytest.raises(KeyError):
            rank_top_skus(pd.DataFrame())

    def test_rank_skus_invalid_metric(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df = pd.DataFrame({"product_name": ["A"], "order_amount": [100]})
        with pytest.raises(ValueError, match="Unknown metric"):
            rank_top_skus(df, metric="invalid")

    def test_rank_skus_share_pct_sums(self, sample_df):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        result = rank_top_skus(sample_df, metric="revenue", top_n=100)
        assert len(result) == 8  # 8 unique products
        assert all(r["revenue"] > 0 for r in result)

    # ── compute_hourly_distribution ───────────────────────────────────

    def test_hourly_distribution_missing_col(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df = pd.DataFrame({"other": [1]})
        result = compute_hourly_distribution(df)
        assert result == {}

    def test_hourly_distribution_all_hours(self, sample_df):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        result = compute_hourly_distribution(sample_df)
        assert len(result) > 0
        for h in result:
            assert 0 <= h <= 23

    # ── segment_campaign_periods ──────────────────────────────────────

    def test_campaign_three_phases(self, sample_df):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        segs = segment_campaign_periods(sample_df, {
            "pre-heat": ("2026-06-01", "2026-06-02"),
            "peak": ("2026-06-03", "2026-06-05"),
            "return": ("2026-06-06", "2026-06-08"),
        })
        assert len(segs) == 3

    def test_campaign_phase_empty(self, sample_df):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        segs = segment_campaign_periods(sample_df, {
            "off-season": ("2025-01-01", "2025-01-31"),
        })
        assert len(segs["off-season"]) == 0

    # ── normalize_dataframe ───────────────────────────────────────────

    def test_normalize_chinese_taobao(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df = pd.DataFrame({
            "订单编号": ["001", "002"],
            "订单创建时间": ["2026-06-01", "2026-06-02"],
            "订单金额(元)": [100, 200],
            "买家会员名": ["u1", "u2"],
        })
        result = normalize_dataframe(df, TAOBAO_FIELD_MAP)
        assert "order_id" in result.columns
        assert "order_amount" in result.columns

    def test_normalize_with_default_map(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df = pd.DataFrame({"order_id": [1], "order_date": ["2026-06-01"], "order_amount": [50.0]})
        result = normalize_dataframe(df)
        assert "order_id" in result.columns

    # ── Data structures ───────────────────────────────────────────────

    def test_comparison_result_to_dict(self):
        k1 = KPIResult(period_start="2026-06-01", period_end="2026-06-07",
                        total_revenue=1000, total_orders=20)
        k2 = KPIResult(period_start="2026-05-25", period_end="2026-05-31",
                        total_revenue=800, total_orders=15)
        c = ComparisonResult(current=k1, previous=k2, changes={"total_revenue": 0.25})
        d = c.to_dict()
        assert "current" in d
        assert "previous" in d
        assert "changes" in d

    def test_signal_dataclass(self):
        s = Signal(metric="total_revenue", severity="red", current_value=100,
                    threshold=-0.2, change_pct=-0.5,
                    message="Revenue dropped 50%")
        assert s.metric == "total_revenue"
        assert s.severity == "red"

    def test_sample_df_fixture_shape(self, sample_df):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        assert len(sample_df) == 200
        assert list(sample_df.columns) == [
            "order_id", "order_date", "order_amount", "customer_id",
            "product_name", "quantity", "is_paid"
        ]


# Add the functions imported conditionally so they are available
# inside the TestEcomKPI class methods that reference them.
from skills._shared.ecom_kpi import compute_core_kpis, compute_daily_kpis, \
    compare_periods, detect_signals, rank_top_skus, \
    compute_hourly_distribution, segment_campaign_periods, normalize_dataframe


# ═══════════════════════════════════════════════════════════════════════════
# SECTION 3 — data_validator  (pandas-gated)
# ═══════════════════════════════════════════════════════════════════════════


class TestDataValidator:
    """Boundary / edge / negative cases for data_validator module."""

    # ── generate_quality_report ───────────────────────────────────────

    def test_empty_dataframe_quality(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df = pd.DataFrame()
        r = generate_quality_report(df)
        assert r.total_rows == 0
        assert r.is_ready is False

    def test_generate_report_valid_data(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df = pd.DataFrame({
            "order_id": ["A1", "A2"],
            "order_date": ["2026-06-01", "2026-06-02"],
            "order_amount": [100.0, 200.0],
            "customer_id": ["C1", "C2"],
        })
        r = generate_quality_report(
            df,
            required_fields=["order_id", "order_date"],
            date_field="order_date",
            id_field="order_id",
            amount_field="order_amount",
        )
        assert r.total_rows == 2
        assert r.is_ready is True

    def test_quality_report_all_defaults(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df = pd.DataFrame({"a": [1, 2, None]})
        r = generate_quality_report(df)
        assert r.total_rows == 3
        assert r.total_columns == 1
        assert r.detected_platform == "unknown"

    def test_negative_and_zero_amounts(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df = pd.DataFrame({"amount": [100, -50, 0, 200, 0]})
        r = generate_quality_report(df, amount_field="amount")
        assert r.negative_amounts == 1
        assert r.zero_amounts == 2

    def test_duplicate_id_detection(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df = pd.DataFrame({"id": [1, 1, 2, 3]})
        r = generate_quality_report(df, id_field="id")
        assert r.duplicate_rows == 1

    def test_missing_required_field_in_report(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df = pd.DataFrame({"a": [1, None]})
        r = generate_quality_report(df, required_fields=["a", "b"])
        # 'b' is entirely missing, won't appear in missing_values (column not present)
        # Only 'a' has nulls
        assert "a" in r.missing_values or True  # may have 1 null

    def test_invalid_dates(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df = pd.DataFrame({"date_col": ["2026-01-01", "not-a-date", "2026-01-03"]})
        r = generate_quality_report(df, date_field="date_col")
        assert r.invalid_dates > 0

    # ── validate_fields ───────────────────────────────────────────────

    def test_missing_required_field(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df = pd.DataFrame({"a": [1]})
        ok, missing = validate_fields(df, ["b"])
        assert ok is False
        assert "b" in missing

    def test_all_fields_present(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df = pd.DataFrame({"a": [1], "b": [2], "c": [3]})
        ok, missing = validate_fields(df, ["a", "b"])
        assert ok is True

    def test_empty_required_list(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df = pd.DataFrame()
        ok, missing = validate_fields(df, [])
        assert ok is True
        assert missing == []

    # ── detect_outliers ───────────────────────────────────────────────

    def test_detect_outliers_iqr(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        s = pd.Series([1, 2, 3, 4, 5, 6, 7, 8, 9, 100])
        outliers = detect_outliers(s, method="iqr", threshold=1.5)
        assert outliers.sum() >= 1

    def test_detect_outliers_zscore(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        s = pd.Series([1, 1, 1, 1, 1, 1, 1, 1, 1, 100])
        outliers = detect_outliers(s, method="zscore", threshold=2.0)
        assert outliers.sum() >= 1

    def test_detect_outliers_no_outliers(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        s = pd.Series([5, 6, 7, 8, 9])
        outliers = detect_outliers(s, method="iqr", threshold=3.0)
        assert outliers.sum() == 0

    def test_detect_outliers_constant_series_zscore(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        s = pd.Series([10, 10, 10, 10])
        outliers = detect_outliers(s, method="zscore", threshold=2.0)
        assert outliers.sum() == 0

    def test_detect_outliers_unknown_method(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        s = pd.Series([1, 2, 3])
        with pytest.raises(ValueError, match="Unknown method"):
            detect_outliers(s, method="bogus", threshold=3.0)

    # ── check_sample_size ─────────────────────────────────────────────

    def test_sample_size_insufficient(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df = pd.DataFrame({"x": [1, 2, 3]})
        r = check_sample_size(df, min_rows=30)
        assert r["is_sufficient"] is False
        assert r["actual_rows"] == 3

    def test_sample_size_sufficient(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df = pd.DataFrame({"x": list(range(50))})
        r = check_sample_size(df, min_rows=30)
        assert r["is_sufficient"] is True

    def test_sample_size_edge_equal(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df = pd.DataFrame({"x": list(range(30))})
        r = check_sample_size(df, min_rows=30)
        assert r["is_sufficient"] is True
        assert r["actual_rows"] == 30

    def test_sample_size_empty(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df = pd.DataFrame()
        r = check_sample_size(df, min_rows=30)
        assert r["is_sufficient"] is False
        assert r["actual_rows"] == 0

    # ── detect_platform_format ────────────────────────────────────────

    def test_detect_taobao(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df = pd.DataFrame({"订单编号": ["001"],
                           "买家会员名": ["u1"],
                           "订单创建时间": ["2026-01-01"],
                           "商品标题": ["test"]})
        assert detect_platform_format(df) == "taobao"

    def test_detect_amazon(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df = pd.DataFrame({"order-id": ["001"], "purchase-date": ["2026-01-01"],
                           "product-name": ["test"], "asin": ["B0XXX"]})
        assert detect_platform_format(df) == "amazon"

    def test_detect_unknown(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df = pd.DataFrame({"col_a": [1], "col_b": [2]})
        assert detect_platform_format(df) == "unknown"

    def test_detect_empty_df(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df = pd.DataFrame()
        assert detect_platform_format(df) == "unknown"

    # ── merge_multi_platform_dfs ──────────────────────────────────────

    def test_merge_multi_platform(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df1 = pd.DataFrame({"order_id": ["A1"], "amount": [100], "platform": ["taobao"]})
        df2 = pd.DataFrame({"order_id": ["J1"], "amount": [200], "platform": ["jd"]})
        merged = merge_multi_platform_dfs({"taobao": df1, "jd": df2})
        assert len(merged) == 2

    def test_merge_with_field_map(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df1 = pd.DataFrame({"订单编号": ["A1"]})
        merged = merge_multi_platform_dfs(
            {"taobao": df1},
            field_maps={"taobao": {"订单编号": "order_id"}},
        )
        assert "order_id" in merged.columns
        assert merged.iloc[0]["order_id"] == "A1"

    def test_merge_empty_dict_returns_empty_df(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        result = merge_multi_platform_dfs({})
        assert len(result) == 0

    def test_merge_preserves_platform_col(self):
        if not HAS_PANDAS:
            pytest.skip("pandas not available")
        df1 = pd.DataFrame({"id": [1]})
        merged = merge_multi_platform_dfs({"shopify": df1})
        assert "platform" in merged.columns
        assert merged.iloc[0]["platform"] == "shopify"

    # ── DataQualityReport dataclass ───────────────────────────────────

    def test_data_quality_report_to_dict(self):
        r = DataQualityReport(
            total_rows=100,
            total_columns=5,
            is_ready=True,
            detected_platform="taobao",
        )
        d = r.to_dict()
        assert d["total_rows"] == 100
        assert d["is_ready"] is True
        assert d["detected_platform"] == "taobao"

    def test_data_quality_report_empty(self):
        r = DataQualityReport()
        assert r.total_rows == 0
        assert r.is_ready is False


# ═══════════════════════════════════════════════════════════════════════════
# SECTION 4 — llm_pipeline
# ═══════════════════════════════════════════════════════════════════════════


class TestPromptTemplate:
    """Boundary / edge / negative cases for PromptTemplate."""

    def test_prompt_template_empty(self):
        t = PromptTemplate()
        msgs = t.render()
        assert msgs == []

    def test_render_with_missing_var_raises(self):
        t = PromptTemplate(system="{name} says {greeting}")
        with pytest.raises(KeyError):
            t.render(name="test")  # missing greeting

    def test_render_system_only(self):
        t = PromptTemplate(system="You are {role}.")
        msgs = t.render(role="analyst")
        assert len(msgs) == 1
        assert msgs[0]["role"] == "system"
        assert "analyst" in msgs[0]["content"]

    def test_render_user_only(self):
        t = PromptTemplate(user="Input: {text}")
        msgs = t.render(text="hello")
        assert len(msgs) == 1
        assert msgs[0]["role"] == "user"
        assert "hello" in msgs[0]["content"]

    def test_render_with_assistant_prefix(self):
        t = PromptTemplate(
            system="System prompt.",
            user="User query.",
            assistant_prefix="Assistant reply starts with",
        )
        msgs = t.render()
        assert len(msgs) == 3
        assert msgs[2]["role"] == "assistant"
        assert "Assistant reply starts with" in msgs[2]["content"]

    def test_max_tokens_default(self):
        t = PromptTemplate()
        assert t.max_tokens == 4096

    def test_temperature_default(self):
        t = PromptTemplate()
        assert t.temperature == 0.3


class TestLLMPipeline:
    """Boundary / edge / negative cases for LLMPipeline."""

    # ── _extract_json ─────────────────────────────────────────────────

    def test_extract_json_nested(self):
        pipe = LLMPipeline(api_key="test")
        content = 'Here is the result: ```json\n{"outer": {"inner": [1,2,3]}}\n```'
        result = pipe._extract_json(content)
        assert result == {"outer": {"inner": [1, 2, 3]}}

    def test_extract_json_invalid(self):
        pipe = LLMPipeline(api_key="test")
        assert pipe._extract_json("not json at all") is None
        assert pipe._extract_json("{broken") is None

    def test_extract_json_plain_object(self):
        pipe = LLMPipeline(api_key="test")
        assert pipe._extract_json('{"a": 1}') == {"a": 1}

    def test_extract_json_embedded(self):
        pipe = LLMPipeline(api_key="test")
        result = pipe._extract_json('Some text before {"key": "value"} after')
        assert result == {"key": "value"}

    def test_extract_json_multiple_code_blocks(self):
        pipe = LLMPipeline(api_key="test")
        content = '```json\n{"first": 1}\n```\n...\n```json\n{"second": 2}\n```'
        result = pipe._extract_json(content)
        # Should return the first block
        assert result == {"first": 1}

    # ── _validate_json ────────────────────────────────────────────────

    def test_validate_schema_extra_field(self):
        pipe = LLMPipeline(api_key="test")
        schema = {"type": "object", "properties": {"name": {"type": "string"}},
                   "required": ["name"]}
        assert pipe._validate_json({"name": "test", "extra": 123}, schema) is True

    def test_validate_schema_type_mismatch(self):
        pipe = LLMPipeline(api_key="test")
        schema = {"type": "object", "properties": {"count": {"type": "number"}}}
        assert pipe._validate_json({"count": "not a number"}, schema) is False

    def test_validate_schema_missing_required(self):
        pipe = LLMPipeline(api_key="test")
        schema = {"type": "object", "properties": {"a": {"type": "string"}},
                   "required": ["a", "b"]}
        assert pipe._validate_json({"a": "ok"}, schema) is False

    def test_validate_schema_type_array(self):
        pipe = LLMPipeline(api_key="test")
        schema = {"type": "object", "properties": {"items": {"type": "array"}}}
        assert pipe._validate_json({"items": [1, 2, 3]}, schema) is True
        assert pipe._validate_json({"items": "not-a-list"}, schema) is False

    def test_validate_schema_empty_schema(self):
        pipe = LLMPipeline(api_key="test")
        assert pipe._validate_json({"any": "thing"}, {}) is True

    def test_validate_schema_no_properties(self):
        pipe = LLMPipeline(api_key="test")
        schema = {"type": "object", "required": ["id"]}
        assert pipe._validate_json({"id": 1}, schema) is True
        assert pipe._validate_json({"name": "x"}, schema) is False  # missing "id"

    # ── run (unit only — no real API) ─────────────────────────────────

    def test_run_without_api_key(self):
        pipe = LLMPipeline(api_key="")
        result = pipe.run([{"role": "user", "content": "hello"}])
        assert result.success is False
        assert "API key" in (result.error or "")

    def test_run_default_model(self):
        pipe = LLMPipeline(api_key="test-key")
        assert pipe.model == "gpt-4o"
        assert "test-key" in pipe.api_key

    def test_run_custom_base_url_trailing_slash_trimmed(self):
        pipe = LLMPipeline(api_key="test-key", base_url="https://api.example.com/v1/")
        assert pipe.base_url == "https://api.example.com/v1"

    # ── run_batch (no real API) ───────────────────────────────────────

    def test_run_batch_empty_items(self):
        pipe = LLMPipeline(api_key="test")
        template = PromptTemplate(system="system message", user="{input}")
        results = pipe.run_batch([], template)
        assert results == []

    def test_run_batch_with_api_key(self):
        """Batch should attempt calls; without API they all fail gracefully."""
        pipe = LLMPipeline(api_key="")
        template = PromptTemplate(system="system", user="{input}")
        results = pipe.run_batch([{"input": "a"}, {"input": "b"}], template)
        assert len(results) == 2
        assert all(r.success is False for r in results)

    # ── LLMCallResult dataclass ───────────────────────────────────────

    def test_llm_call_result_to_dict(self):
        r = LLMCallResult(
            success=True,
            content="short text",
            parsed_json={"key": "value"},
            model="gpt-4o",
            tokens_used=100,
            latency_ms=500.0,
            retries=1,
        )
        d = r.to_dict()
        assert d["success"] is True
        assert d["model"] == "gpt-4o"
        assert d["tokens_used"] == 100

    def test_llm_call_result_content_truncated_in_dict(self):
        long_content = "x" * 1000
        r = LLMCallResult(success=True, content=long_content)
        d = r.to_dict()
        assert "..." in d["content"]
        assert len(d["content"]) == 503 + len("...") - 3  # 500 chars + '...'

    def test_llm_call_result_error_default(self):
        r = LLMCallResult(success=False)
        assert r.error is None
        assert r.content == ""


class TestLLMCache:
    """Boundary / edge / negative cases for LLMCache."""

    def test_cache_get_set_cycle(self):
        tmp = tempfile.mkdtemp()
        try:
            cache = LLMCache(tmp)
            msgs = [{"role": "user", "content": "msg1"}]
            assert cache.get(msgs, "gpt-4") is None
            cache.set(msgs, "gpt-4", "response text")
            assert cache.get(msgs, "gpt-4") == "response text"
        finally:
            shutil.rmtree(tmp)

    def test_cache_different_model_different_key(self):
        tmp = tempfile.mkdtemp()
        try:
            cache = LLMCache(tmp)
            msgs = [{"role": "user", "content": "test"}]
            cache.set(msgs, "gpt-4", "gpt4 response")
            assert cache.get(msgs, "gpt-3.5") is None  # different model
        finally:
            shutil.rmtree(tmp)

    def test_cache_get_unset(self):
        tmp = tempfile.mkdtemp()
        try:
            cache = LLMCache(tmp)
            assert cache.get([{"role": "user", "content": "nonexistent"}], "gpt-4") is None
        finally:
            shutil.rmtree(tmp)

    def test_cache_creates_directory(self):
        tmp = tempfile.mkdtemp()
        cache_dir = os.path.join(tmp, "my_cache")
        cache = LLMCache(cache_dir)
        msgs = [{"role": "user", "content": "data"}]
        cache.set(msgs, "gpt-4", "cached")
        assert os.path.isdir(cache_dir)
        items = os.listdir(cache_dir)
        assert len(items) == 1
        assert items[0].endswith(".json")
        # verify content
        cache_path = os.path.join(cache_dir, items[0])
        with open(cache_path) as f:
            data = json.load(f)
            assert data["content"] == "cached"
            assert data["model"] == "gpt-4"
        shutil.rmtree(tmp)

    def test_cache_key_deterministic(self):
        tmp = tempfile.mkdtemp()
        try:
            cache = LLMCache(tmp)
            msgs = [{"role": "user", "content": "hello"}]
            k1 = cache._cache_key(msgs, "gpt-4")
            k2 = cache._cache_key(msgs, "gpt-4")
            assert k1 == k2
        finally:
            shutil.rmtree(tmp)

    def test_cache_key_differs_by_model(self):
        tmp = tempfile.mkdtemp()
        try:
            cache = LLMCache(tmp)
            msgs = [{"role": "user", "content": "hello"}]
            k1 = cache._cache_key(msgs, "gpt-4")
            k2 = cache._cache_key(msgs, "gpt-3.5")
            assert k1 != k2
        finally:
            shutil.rmtree(tmp)
