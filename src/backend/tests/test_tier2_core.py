"""
Comprehensive unit tests for Tier 2 Skill core modules.

Covers:
  - ecom-daily-report         (daily KPIs, WoW comparison, hourly dist, anomalies, report)
  - ecom-monthly-review       (monthly KPIs, daily trend, weekday/weekend, MoM, shortfalls)
  - ecom-quarterly-strategy   (quarterly KPIs, monthly breakdown, annual projection, drivers)
  - ecom-promo-analysis       (campaign segmentation, KPI/incremental, ROI, funnel, peak load)
  - da-ecom-insights          (KPI tree, trend comparison, red/green signals, attribution)
  - da-voc-sentiment-analyzer (sentiment dist, aspect extraction, pain/praise, priority matrix)
"""

import importlib.util
import os
import sys
from datetime import datetime, timedelta

import numpy as np
import pandas as pd
import pytest

# Determine project root dynamically — works on host and inside Cowork container
_PROJECT_CANDIDATES = [
    "/Users/pray/project/lute_skills_starlink",
    "/sessions/great-lucid-goodall/mnt/lute_skills_starlink",
]
PROJECT_ROOT = next((p for p in _PROJECT_CANDIDATES if os.path.isdir(p)), None)
if PROJECT_ROOT is None:
    raise RuntimeError("Cannot find project root directory in any known location")
if PROJECT_ROOT not in sys.path:
    sys.path.insert(0, PROJECT_ROOT)

# ── Dynamic loader ────────────────────────────────────────────────────────────


def load_core(skill_name: str):
    """Import a skill's core.py as a module and return it."""
    path = os.path.join(PROJECT_ROOT, "skills", skill_name, "scripts", "core.py")
    spec = importlib.util.spec_from_file_location(f"test_{skill_name}", path)
    if spec is None:
        raise ImportError(f"Cannot find spec for {skill_name} at {path}")
    mod = importlib.util.module_from_spec(spec)
    mod.__package__ = f"skills.{skill_name}.scripts"
    spec.loader.exec_module(mod)
    return mod


# ── Shared fixtures ──────────────────────────────────────────────────────────


@pytest.fixture
def order_df():
    """Standardized order DataFrame with 150 rows spanning ~12.5 days."""
    np.random.seed(42)
    dates = pd.date_range("2026-06-01", periods=150, freq="2h")
    df = pd.DataFrame({
        "order_id": [f"ORD{i:04d}" for i in range(150)],
        "order_date": dates,
        "order_amount": np.random.uniform(50, 300, 150).round(2),
        "customer_id": [f"CUST{i % 35:03d}" for i in range(150)],
        "product_name": [f"Product-{chr(65 + i % 6)}" for i in range(150)],
        "quantity": np.random.randint(1, 5, 150),
        "is_paid": [True] * 150,
    })
    return df


@pytest.fixture
def single_day_df():
    """DataFrame with orders only on one day."""
    df = pd.DataFrame({
        "order_id": [f"ORD{i:04d}" for i in range(20)],
        "order_date": [pd.Timestamp("2026-06-01")] * 20,
        "order_amount": [100.0] * 20,
        "customer_id": [f"CUST{i:03d}" for i in range(20)],
        "product_name": ["Product-A"] * 20,
        "quantity": [1] * 20,
        "is_paid": [True] * 20,
    })
    return df


# ═══════════════════════════════════════════════════════════════════════════════
# Ecom Daily Report
# ═══════════════════════════════════════════════════════════════════════════════


class TestEcomDailyReport:
    @pytest.fixture(autouse=True)
    def _setup(self):
        self.mod = load_core("ecom-daily-report")

    # ── compute_daily_kpis ────────────────────────────────────────────────

    def test_compute_daily_kpis(self, order_df):
        kpis = self.mod.compute_daily_kpis(order_df, "2026-06-01")
        assert kpis is not None
        assert kpis["date"] == "2026-06-01"
        assert "total_orders" in kpis
        assert "total_revenue" in kpis

    def test_compute_daily_kpis_empty_df(self):
        empty = pd.DataFrame()
        result = self.mod.compute_daily_kpis(empty, "2026-06-01")
        assert result["total_orders"] == 0

    def test_compute_daily_kpis_no_data_for_date(self, order_df):
        result = self.mod.compute_daily_kpis(order_df, "2024-01-01")
        # Should still return a properly structured dict
        assert result["date"] == "2024-01-01"

    # ── compute_wow_comparison ────────────────────────────────────────────

    def test_compute_wow_comparison(self, order_df):
        comparison = self.mod.compute_wow_comparison(order_df, "2026-06-02", "2026-06-01")
        assert "current" in comparison
        assert "previous" in comparison
        assert "changes" in comparison

    def test_compute_wow_comparison_empty_df(self):
        result = self.mod.compute_wow_comparison(pd.DataFrame(), "2026-06-01", "2026-06-01")
        assert "warning" in result

    # ── compute_hourly_distribution ───────────────────────────────────────

    def test_compute_hourly_distribution(self, order_df):
        dist = self.mod.compute_hourly_distribution(order_df, "2026-06-01")
        assert dist["date"] == "2026-06-01"
        assert len(dist["hours"]) == 24
        if dist["total_orders"] > 0:
            assert dist["peak_hour"] is not None

    def test_compute_hourly_distribution_no_data(self, order_df):
        dist = self.mod.compute_hourly_distribution(order_df, "2024-01-01")
        assert dist["total_orders"] == 0

    # ── rank_top_skus ─────────────────────────────────────────────────────

    def test_rank_top_skus(self, order_df):
        ranked = self.mod.rank_top_skus(order_df, top_n=5)
        assert isinstance(ranked, list)
        if ranked:  # Should have results since product_name column exists
            assert "product" in ranked[0]

    def test_rank_top_skus_empty(self):
        assert self.mod.rank_top_skus(pd.DataFrame(), top_n=5) == []

    def test_rank_top_skus_no_product_col(self, order_df):
        df_no_product = order_df.drop(columns=["product_name"])
        # Should produce empty list warning
        result = self.mod.rank_top_skus(df_no_product, top_n=5)
        assert result == []

    # ── detect_daily_anomalies ─────────────────────────────────────────────

    def test_detect_daily_anomalies(self, order_df):
        anomalies = self.mod.detect_daily_anomalies(order_df, "2026-06-01")
        assert isinstance(anomalies, list)

    def test_detect_daily_anomalies_empty(self):
        assert self.mod.detect_daily_anomalies(pd.DataFrame(), "2026-06-01") == []

    # ── generate_daily_report ─────────────────────────────────────────────

    def test_generate_daily_report(self, order_df):
        report = self.mod.generate_daily_report(order_df, "2026-06-01", {})
        assert report["report_type"] == "daily"
        assert report["date"] == "2026-06-01"
        assert "summary" in report
        assert "comparison" in report
        assert "hourly_distribution" in report
        assert "top_skus" in report
        assert "anomalies" in report

    def test_generate_daily_report_empty(self):
        report = self.mod.generate_daily_report(pd.DataFrame(), "2026-06-01", {})
        assert "warning" in report

    def test_generate_daily_report_single_day(self, single_day_df):
        report = self.mod.generate_daily_report(single_day_df, "2026-06-01", {})
        assert report["date"] == "2026-06-01"
        # Single day data — comparison may be absent or with a warning
        assert "summary" in report

    # ── _pct_change helper ────────────────────────────────────────────────

    def test_pct_change_positive(self):
        assert self.mod._pct_change(150, 100) == 50.0

    def test_pct_change_negative(self):
        assert self.mod._pct_change(50, 100) == -50.0

    def test_pct_change_zero_prev(self):
        assert self.mod._pct_change(100, 0) == 0.0


# ═══════════════════════════════════════════════════════════════════════════════
# Ecom Monthly Review
# ═══════════════════════════════════════════════════════════════════════════════


class TestEcomMonthlyReview:
    @pytest.fixture(autouse=True)
    def _setup(self):
        self.mod = load_core("ecom-monthly-review")

    # ── compute_monthly_kpis ──────────────────────────────────────────────

    def test_compute_monthly_kpis(self, order_df):
        kpis = self.mod.compute_monthly_kpis(order_df, 2026, 6)
        assert kpis is not None
        assert kpis["period"] == "2026-06"
        assert "total_orders" in kpis
        assert "total_revenue" in kpis

    def test_compute_monthly_kpis_empty(self):
        result = self.mod.compute_monthly_kpis(pd.DataFrame(), 2026, 6)
        assert result["total_orders"] == 0

    def test_compute_monthly_kpis_with_targets(self, order_df):
        targets = {"total_revenue": 50000}
        kpis = self.mod.compute_monthly_kpis(order_df, 2026, 6, targets=targets)
        assert "attainment" in kpis
        assert "total_revenue" in kpis["attainment"]

    # ── compute_daily_trend ───────────────────────────────────────────────

    def test_compute_daily_trend(self, order_df):
        trend = self.mod.compute_daily_trend(order_df, 2026, 6)
        assert isinstance(trend, list)
        if trend:
            assert "date" in trend[0]
            assert "cumulative_revenue" in trend[0]

    def test_compute_daily_trend_empty(self):
        assert self.mod.compute_daily_trend(pd.DataFrame(), 2026, 6) == []

    # ── compute_weekday_weekend_breakdown ─────────────────────────────────

    def test_compute_weekday_weekend_breakdown(self, order_df):
        result = self.mod.compute_weekday_weekend_breakdown(order_df, 2026, 6)
        assert "weekday" in result
        assert "weekend" in result
        assert "days" in result["weekday"]
        assert "days" in result["weekend"]

    def test_compute_weekday_weekend_empty(self):
        result = self.mod.compute_weekday_weekend_breakdown(pd.DataFrame(), 2026, 6)
        assert result["weekday"]["days"] == 0

    # ── compute_mom_comparison ────────────────────────────────────────────

    def test_compute_mom_comparison(self, order_df):
        result = self.mod.compute_mom_comparison(
            order_df, (2026, 6), (2026, 5)
        )
        assert "current_period" in result
        assert "current" in result
        assert "changes" in result

    def test_compute_mom_comparison_empty(self):
        result = self.mod.compute_mom_comparison(pd.DataFrame(), (2026, 6), (2026, 5))
        assert "warning" in result

    # ── diagnose_shortfalls ───────────────────────────────────────────────

    def test_diagnose_shortfalls_no_targets(self, order_df):
        kpis = self.mod.compute_monthly_kpis(order_df, 2026, 6)
        diagnoses = self.mod.diagnose_shortfalls(kpis, {})
        assert diagnoses == []

    def test_diagnose_shortfalls_with_gap(self, order_df):
        kpis = self.mod.compute_monthly_kpis(order_df, 2026, 6)
        big_target = {"total_revenue": kpis["total_revenue"] * 10}
        diagnoses = self.mod.diagnose_shortfalls(kpis, big_target)
        assert len(diagnoses) > 0
        assert all(d["gap_pct"] < 0 for d in diagnoses)

    # ── generate_monthly_report ───────────────────────────────────────────

    def test_generate_monthly_report(self, order_df):
        report = self.mod.generate_monthly_report(order_df, 2026, 6, {})
        assert report["report_type"] == "monthly_review"
        assert report["period"] == "2026-06"
        assert "kpis" in report
        assert "daily_trend" in report
        assert "weekday_weekend" in report
        assert "mom_comparison" in report
        assert "top_skus" in report

    def test_generate_monthly_report_empty(self):
        report = self.mod.generate_monthly_report(pd.DataFrame(), 2026, 6, {})
        assert "warning" in report

    # ── Internal helpers ──────────────────────────────────────────────────

    def test_month_bounds(self):
        start, end = self.mod._month_bounds(2026, 6)
        assert start == "2026-06-01"
        assert end == "2026-06-30"

    def test_month_bounds_december(self):
        start, end = self.mod._month_bounds(2026, 12)
        assert start == "2026-12-01"
        assert end == "2026-12-31"

    def test_prev_month(self):
        assert self.mod._prev_month(2026, 6) == (2026, 5)
        assert self.mod._prev_month(2026, 1) == (2025, 12)


# ═══════════════════════════════════════════════════════════════════════════════
# Ecom Quarterly Strategy
# ═══════════════════════════════════════════════════════════════════════════════


class TestEcomQuarterlyStrategy:
    @pytest.fixture(autouse=True)
    def _setup(self):
        self.mod = load_core("ecom-quarterly-strategy")

    # ── _quarter_bounds ───────────────────────────────────────────────────

    def test_quarter_bounds(self):
        start, end = self.mod._quarter_bounds(2026, 2)
        assert start == "2026-04-01"
        assert end == "2026-06-30"

    def test_quarter_bounds_invalid(self):
        with pytest.raises(ValueError, match="季度"):
            self.mod._quarter_bounds(2026, 5)

    # ── compute_quarterly_kpis ────────────────────────────────────────────

    def test_compute_quarterly_kpis(self, order_df):
        kpis = self.mod.compute_quarterly_kpis(order_df, 2026, 2)
        assert kpis is not None
        assert kpis["period"] == "2026-Q2"
        assert "total_orders" in kpis
        assert "total_revenue" in kpis

    def test_compute_quarterly_kpis_empty(self):
        result = self.mod.compute_quarterly_kpis(pd.DataFrame(), 2026, 2)
        assert result["total_orders"] == 0

    def test_compute_quarterly_kpis_with_annual_target(self, order_df):
        target = {"total_revenue": 100000}
        kpis = self.mod.compute_quarterly_kpis(order_df, 2026, 2, annual_target=target)
        assert "attainment" in kpis

    # ── compute_monthly_breakdown ─────────────────────────────────────────

    def test_compute_monthly_breakdown(self, order_df):
        breakdown = self.mod.compute_monthly_breakdown(order_df, 2026, 2)
        assert isinstance(breakdown, list)
        if breakdown:
            entry = breakdown[0]
            assert "month" in entry
            assert "total_revenue" in entry
            assert "share_pct" in entry

    def test_compute_monthly_breakdown_empty(self):
        assert self.mod.compute_monthly_breakdown(pd.DataFrame(), 2026, 2) == []

    # ── project_annual_performance ────────────────────────────────────────

    def test_project_annual_performance(self, order_df):
        kpis = self.mod.compute_quarterly_kpis(order_df, 2026, 2)
        target = {"total_revenue": 1000000}
        proj = self.mod.project_annual_performance(kpis, target)
        assert "projected_full_year" in proj
        assert "attainment" in proj
        assert "confidence" in proj

    def test_project_annual_performance_no_target(self):
        result = self.mod.project_annual_performance(
            {"total_revenue": 10000, "total_orders": 100, "data_days": 30}, {}
        )
        assert result["attainment"] == {}

    def test_project_annual_performance_no_data(self):
        result = self.mod.project_annual_performance({}, {"total_revenue": 10000})
        assert result["confidence"] == "low"

    # ── identify_growth_drivers ───────────────────────────────────────────

    def test_identify_growth_drivers(self, order_df):
        breakdown = self.mod.compute_monthly_breakdown(order_df, 2026, 2)
        drivers = self.mod.identify_growth_drivers(breakdown)
        assert isinstance(drivers, list)

    def test_identify_growth_drivers_insufficient(self):
        assert self.mod.identify_growth_drivers([]) == []
        assert self.mod.identify_growth_drivers([{"month": 1}]) == []

    # ── generate_strategic_recommendations ─────────────────────────────────

    def test_generate_strategic_recommendations(self):
        kpis = {"total_revenue": 1000000, "total_orders": 5000}
        recs = self.mod.generate_strategic_recommendations(kpis, [], [])
        # Generates: target, resource, seasonal (no growth drivers, no risks)
        assert len(recs) >= 3

    def test_generate_strategic_recommendations_no_kpis(self):
        recs = self.mod.generate_strategic_recommendations({}, [], [])
        assert len(recs) == 1
        assert recs[0]["category"] == "data"

    # ── generate_quarterly_report ─────────────────────────────────────────

    def test_generate_quarterly_report(self, order_df):
        report = self.mod.generate_quarterly_report(order_df, 2026, 2, {})
        assert report["report_type"] == "quarterly_strategy"
        assert report["period"] == "2026-Q2"
        assert "kpis" in report
        assert "monthly_breakdown" in report
        assert "qoq_comparison" in report
        assert "growth_drivers" in report
        assert "recommendations" in report

    def test_generate_quarterly_report_empty(self):
        report = self.mod.generate_quarterly_report(pd.DataFrame(), 2026, 2, {})
        assert "warning" in report


# ═══════════════════════════════════════════════════════════════════════════════
# Ecom Promo Analysis
# ═══════════════════════════════════════════════════════════════════════════════


class TestEcomPromoAnalysis:
    @pytest.fixture(autouse=True)
    def _setup(self):
        self.mod = load_core("ecom-promo-analysis")

    @pytest.fixture
    def promo_df(self):
        np.random.seed(42)
        dates = pd.date_range("2026-06-01", periods=200, freq="1h")
        df = pd.DataFrame({
            "order_id": [f"PROMO{i:04d}" for i in range(200)],
            "order_date": dates,
            "order_amount": np.random.uniform(80, 500, 200).round(2),
            "customer_id": [f"CUST{i % 40:03d}" for i in range(200)],
            "product_name": [f"Product-{chr(65 + i % 8)}" for i in range(200)],
            "quantity": np.random.randint(1, 6, 200),
            "is_paid": [True] * 200,
        })
        return df

    # ── segment_campaign_periods ──────────────────────────────────────────

    def test_segment_campaign_periods(self, promo_df):
        campaign_dates = {
            "pre-heat": ("2026-06-01", "2026-06-03"),
            "peak": ("2026-06-04", "2026-06-06"),
            "return": ("2026-06-07", "2026-06-08"),
        }
        segs = self.mod.segment_campaign_periods(promo_df, campaign_dates)
        assert len(segs["segments"]) == 3
        assert "total_revenue" in segs
        assert "total_orders" in segs

    def test_segment_campaign_periods_empty_df(self):
        result = self.mod.segment_campaign_periods(
            pd.DataFrame(), {"pre-heat": ("2026-06-01", "2026-06-03")}
        )
        assert result["total_orders"] == 0

    def test_segment_campaign_periods_no_dates(self, promo_df):
        result = self.mod.segment_campaign_periods(promo_df, {})
        assert result["total_orders"] == 0

    # ── compute_campaign_kpis ─────────────────────────────────────────────

    def test_compute_campaign_kpis(self, promo_df):
        result = self.mod.compute_campaign_kpis(promo_df)
        assert "campaign" in result
        assert "campaign_period" in result
        # Without baseline_df, incremental should be None
        assert result["incremental"] is None

    def test_compute_campaign_kpis_with_baseline(self, promo_df):
        promo_start = promo_df["order_date"].min()
        promo_end = promo_df["order_date"].max()
        baseline_dates = pd.date_range(
            promo_start - timedelta(days=8), periods=len(promo_df), freq="1h"
        )
        baseline_df = promo_df.copy()
        baseline_df["order_date"] = baseline_dates[:len(promo_df)]
        # Ensure baseline doesn't overlap
        result = self.mod.compute_campaign_kpis(promo_df, baseline_df=baseline_df)
        if "incremental" in result and result["incremental"] is not None:
            assert "revenue_increment" in result["incremental"]

    def test_compute_campaign_kpis_empty(self):
        result = self.mod.compute_campaign_kpis(pd.DataFrame())
        assert result["campaign"]["total_orders"] == 0

    # ── compute_roi ───────────────────────────────────────────────────────

    def test_compute_roi_positive(self):
        roi = self.mod.compute_roi(100000, {"ad_spend": 20000, "discount_cost": 10000})
        assert roi["roi_ratio"] == pytest.approx(3.33, abs=0.02)
        assert roi["net_profit"] == 70000

    def test_compute_roi_no_costs(self):
        roi = self.mod.compute_roi(50000, {})
        assert roi["roi_ratio"] == 0.0

    def test_compute_roi_breakdown(self):
        roi = self.mod.compute_roi(100000, {"ad_spend": 30000, "discount_cost": 10000})
        breakdown = roi["cost_breakdown_pct"]
        assert breakdown["ad_spend"] == 75.0
        assert breakdown["discount_cost"] == 25.0

    # ── compute_conversion_funnel ─────────────────────────────────────────

    def test_compute_conversion_funnel(self, promo_df):
        funnel = self.mod.compute_conversion_funnel(promo_df)
        assert "traffic" in funnel
        assert "orders" in funnel
        assert "funnel_rates" in funnel
        assert "order_to_paid" in funnel["funnel_rates"]

    def test_compute_conversion_funnel_empty(self):
        funnel = self.mod.compute_conversion_funnel(pd.DataFrame())
        assert funnel["traffic"] == 0

    # ── compute_peak_load_analysis ────────────────────────────────────────

    def test_compute_peak_load_analysis(self, promo_df):
        peak = self.mod.compute_peak_load_analysis(promo_df)
        assert "hourly_distribution" in peak
        assert len(peak["hourly_distribution"]) == 24
        assert "top_3_hours" in peak

    def test_compute_peak_load_analysis_empty(self):
        peak = self.mod.compute_peak_load_analysis(pd.DataFrame())
        assert peak["peak_hour"] is None

    # ── generate_optimization_suggestions ─────────────────────────────────

    def test_generate_optimization_suggestions(self, promo_df):
        kpis = self.mod.compute_campaign_kpis(promo_df)
        roi = self.mod.compute_roi(100000, {"ad_spend": 30000})
        funnel = self.mod.compute_conversion_funnel(promo_df)
        suggestions = self.mod.generate_optimization_suggestions(kpis, roi, funnel)
        assert isinstance(suggestions, list)
        assert len(suggestions) > 0

    # ── generate_promo_report ─────────────────────────────────────────────

    def test_generate_promo_report(self, promo_df):
        campaign_dates = {
            "pre-heat": ("2026-06-01", "2026-06-03"),
            "peak": ("2026-06-04", "2026-06-06"),
            "return": ("2026-06-07", "2026-06-08"),
        }
        report = self.mod.generate_promo_report(
            promo_df, campaign_dates,
            costs={"ad_spend": 50000},
            config={"campaign_name": "618测试"},
        )
        assert report["report_type"] == "promo_analysis"
        assert report["campaign_name"] == "618测试"
        assert "segment_analysis" in report
        assert "campaign_kpis" in report
        assert "roi" in report
        assert "conversion_funnel" in report
        assert "peak_load" in report
        assert "optimization_suggestions" in report

    def test_generate_promo_report_empty(self):
        report = self.mod.generate_promo_report(
            pd.DataFrame(), {"peak": ("2026-06-01", "2026-06-03")}, config={}
        )
        assert "warning" in report


# ═══════════════════════════════════════════════════════════════════════════════
# Da Ecom Insights
# ═══════════════════════════════════════════════════════════════════════════════


class TestDaEcomInsights:
    @pytest.fixture(autouse=True)
    def _setup(self):
        self.mod = load_core("da-ecom-insights")

    # ── compute_kpi_tree ──────────────────────────────────────────────────

    def test_compute_kpi_tree(self, order_df):
        tree = self.mod.compute_kpi_tree(order_df, window_days=30)
        assert tree is not None
        assert "polar_star" in tree
        assert "growth_factors" in tree
        assert "customer_quality" in tree
        assert "product_structure" in tree

    def test_compute_kpi_tree_empty(self):
        tree = self.mod.compute_kpi_tree(pd.DataFrame(), window_days=30)
        assert "error" in tree

    def test_compute_kpi_tree_polar_star_keys(self, order_df):
        tree = self.mod.compute_kpi_tree(order_df, window_days=30)
        ps = tree["polar_star"]
        assert "gmv" in ps
        assert "revenue" in ps
        assert "total_orders" in ps

    def test_compute_kpi_tree_growth_factors(self, order_df):
        tree = self.mod.compute_kpi_tree(order_df, window_days=30)
        gf = tree["growth_factors"]
        assert "orders" in gf
        assert "aov" in gf
        assert "avg_units_per_order" in gf
        assert "avg_unit_price" in gf

    # ── compute_trend_comparison ──────────────────────────────────────────

    def test_compute_trend_comparison(self, order_df):
        mid = len(order_df) // 2
        current = order_df.iloc[:mid]
        comparison = order_df.iloc[mid:]
        # Need both to be non-empty with their own date ranges
        result = self.mod.compute_trend_comparison(current, comparison)
        if "error" not in result and result.get("comparison"):
            assert "changes" in result
            assert "flags" in result

    def test_compute_trend_comparison_empty_current(self, order_df):
        result = self.mod.compute_trend_comparison(pd.DataFrame(), order_df)
        assert "error" in result

    def test_compute_trend_comparison_empty_comparison(self, order_df):
        result = self.mod.compute_trend_comparison(order_df, pd.DataFrame())
        assert "current" in result and "comparison" in result

    # ── flag_red_green_signals ────────────────────────────────────────────

    def test_flag_red_green_signals_with_data(self, order_df):
        mid = len(order_df) // 2
        current = order_df.iloc[:mid]
        comparison = order_df.iloc[mid:]
        if len(comparison) > 0:
            trend = self.mod.compute_trend_comparison(current, comparison)
            if "error" not in trend and trend.get("comparison"):
                signals = self.mod.flag_red_green_signals(trend, {})
                assert isinstance(signals, list)

    def test_flag_red_green_signals_empty(self):
        signals = self.mod.flag_red_green_signals({})
        assert signals == []

    def test_flag_red_green_signals_revenue_drop(self):
        kpi_dict = {
            "current": {"total_revenue": 5000},
            "changes": {"total_revenue": -0.25},
        }
        signals = self.mod.flag_red_green_signals(kpi_dict)
        red = [s for s in signals if s["severity"] == "red"]
        assert any(s["metric"] == "total_revenue" for s in red)

    def test_flag_red_green_signals_revenue_growth(self):
        kpi_dict = {
            "current": {"total_revenue": 15000},
            "changes": {"total_revenue": 0.15},
        }
        signals = self.mod.flag_red_green_signals(kpi_dict)
        green = [s for s in signals if s["severity"] == "green"]
        assert any(s["metric"] == "total_revenue" for s in green)

    # ── attribute_changes ─────────────────────────────────────────────────

    def test_attribute_changes_basic(self):
        change_dict = {
            "current": {"total_orders": 120, "total_revenue": 12000,
                        "avg_order_value": 100, "new_customer_orders": 40},
            "comparison": {"total_orders": 100, "total_revenue": 10000,
                           "avg_order_value": 100, "new_customer_orders": 30},
            "changes": {"total_orders": 0.2, "avg_order_value": 0.0},
        }
        attrs = self.mod.attribute_changes(change_dict)
        assert isinstance(attrs, list)

    def test_attribute_changes_empty(self):
        assert self.mod.attribute_changes({"error": "no data"}) == []

    # ── generate_action_plan ──────────────────────────────────────────────

    def test_generate_action_plan(self):
        signals = [
            {"metric": "total_revenue", "severity": "red",
             "current_value": 10000, "threshold": -0.20, "change_pct": -0.25,
             "message": "Revenue dropped 25%"},
        ]
        attribution = []
        plan = self.mod.generate_action_plan(signals, attribution)
        assert len(plan) > 0
        assert plan[0]["priority"] >= 1

    def test_generate_action_plan_no_signals(self):
        assert self.mod.generate_action_plan([], []) == []

    # ── generate_review_report ────────────────────────────────────────────

    def test_generate_review_report(self, order_df):
        report = self.mod.generate_review_report(order_df, "2026-06-01", "2026-06-10")
        assert report["metadata"]["report_type"] == "business_review"
        assert "kpi_tree" in report
        assert "trend" in report
        assert "signals" in report
        assert "attribution" in report
        assert "action_plan" in report
        assert "review_markdown" in report

    def test_generate_review_report_empty(self, request):
        # Use a DataFrame with the right columns but zero rows
        df = pd.DataFrame({"order_date": pd.Series(dtype="datetime64[ns]"),
                           "order_amount": pd.Series(dtype="float64"),
                           "order_id": pd.Series(dtype="object")})
        report = self.mod.generate_review_report(df, "2026-06-01", "2026-06-10")
        assert "data_quality" in report


# ═══════════════════════════════════════════════════════════════════════════════
# Da Voc Sentiment Analyzer
# ═══════════════════════════════════════════════════════════════════════════════


class TestDaVocSentiment:
    @pytest.fixture(autouse=True)
    def _setup(self):
        self.mod = load_core("da-voc-sentiment-analyzer")

    @pytest.fixture
    def sample_reviews(self):
        return [
            {"text": "产品质量很好，非常满意", "rating": 5},
            {"text": "物流太慢了，包装破损", "rating": 2},
            {"text": "还行吧，一般般", "rating": 3},
            {"text": "性价比很高，推荐购买", "rating": 5},
            {"text": "质量太差，用了两次就坏了", "rating": 1},
        ]

    @pytest.fixture
    def text_only_reviews(self):
        return [
            {"text": "This product is amazing and works great!"},
            {"text": "Terrible quality, broke after one use."},
            {"text": "It's okay, nothing special."},
        ]

    # ── parse_reviews ─────────────────────────────────────────────────────

    def test_parse_reviews_dict_list(self, sample_reviews):
        parsed = self.mod.parse_reviews(sample_reviews)
        assert len(parsed) == 5
        assert all("text" in r for r in parsed)

    def test_parse_reviews_csv_string(self):
        csv_text = "review,rating\nGreat product!,5\nToo expensive,2\n"
        parsed = self.mod.parse_reviews(csv_text, source_format="csv")
        assert len(parsed) == 2
        assert parsed[0]["text"] == "Great product!"

    def test_parse_reviews_empty(self):
        assert self.mod.parse_reviews("") == []
        assert self.mod.parse_reviews([]) == []

    # ── compute_sentiment_distribution ────────────────────────────────────

    def test_compute_sentiment_distribution_with_ratings(self, sample_reviews):
        dist = self.mod.compute_sentiment_distribution(sample_reviews)
        assert dist["total_reviews"] == 5
        assert "by_rating" in dist
        assert "positive" in dist
        assert "negative" in dist
        assert dist["method"] == "rating_based"
        assert dist["avg_rating"] is not None

    def test_compute_sentiment_distribution_text_only(self, text_only_reviews):
        dist = self.mod.compute_sentiment_distribution(text_only_reviews)
        assert dist["total_reviews"] == 3
        assert dist["method"] == "text_based"

    def test_compute_sentiment_distribution_empty(self):
        dist = self.mod.compute_sentiment_distribution([])
        assert dist["total_reviews"] == 0
        assert dist["method"] == "none"

    def test_compute_sentiment_nps_score(self, sample_reviews):
        dist = self.mod.compute_sentiment_distribution(sample_reviews)
        assert dist["nps_score"] is not None
        # Reviews: rating 5 (promoter), 2 (detractor), 3 (detractor), 5 (promoter), 1 (detractor)
        # Promoters (4-5): 2; Detractors (1-3): 3; total: 5
        # NPS = (2 - 3) / 5 * 100 = -20.0
        assert dist["nps_score"] == -20.0

    # ── extract_aspects_by_keyword ────────────────────────────────────────

    def test_extract_aspects_by_keyword(self, sample_reviews):
        aspects = self.mod.extract_aspects_by_keyword(sample_reviews, None)
        assert aspects is not None
        assert "quality" in aspects
        assert "delivery" in aspects
        assert "price" in aspects
        # "质量" should match quality aspect
        assert aspects["quality"]["total_mentions"] > 0
        # Each aspect should have score field
        assert "score" in aspects["quality"]

    def test_extract_aspects_by_keyword_empty(self):
        aspects = self.mod.extract_aspects_by_keyword([], None)
        assert aspects is not None
        # Should have all default aspect keys with zero counts
        assert "quality" in aspects
        assert aspects["quality"]["total_mentions"] == 0

    def test_extract_aspects_custom_keywords(self, sample_reviews):
        custom_kw = {"shipping": ["物流", "delivery"]}
        aspects = self.mod.extract_aspects_by_keyword(sample_reviews, custom_kw)
        assert "shipping" in aspects
        assert aspects["shipping"]["total_mentions"] > 0

    # ── rank_pain_points_and_praise ───────────────────────────────────────

    def test_rank_pain_points_and_praise(self, sample_reviews):
        aspects = self.mod.extract_aspects_by_keyword(sample_reviews, None)
        result = self.mod.rank_pain_points_and_praise(aspects, top_n=5)
        assert "pain_points" in result
        assert "praise_areas" in result
        assert isinstance(result["pain_points"], list)
        assert isinstance(result["praise_areas"], list)

    def test_rank_pain_points_and_praise_empty(self):
        aspects = self.mod.extract_aspects_by_keyword([], None)
        result = self.mod.rank_pain_points_and_praise(aspects, top_n=5)
        assert result["pain_points"] == []
        assert result["praise_areas"] == []

    # ── _text_sentiment ───────────────────────────────────────────────────

    def test_text_sentiment_positive(self):
        assert self.mod._text_sentiment("This product is great and amazing!") == "positive"

    def test_text_sentiment_negative(self):
        assert self.mod._text_sentiment("Terrible quality, broken and useless.") == "negative"

    def test_text_sentiment_neutral(self):
        assert self.mod._text_sentiment("It is a product.") == "neutral"

    def test_text_sentiment_empty(self):
        assert self.mod._text_sentiment("") == "neutral"

    def test_text_sentiment_chinese_positive(self):
        assert self.mod._text_sentiment("产品很好，非常满意") == "positive"

    def test_text_sentiment_chinese_negative(self):
        assert self.mod._text_sentiment("质量太差了，后悔购买") == "negative"

    # ── build_priority_matrix ─────────────────────────────────────────────

    def test_build_priority_matrix(self, sample_reviews):
        aspects = self.mod.extract_aspects_by_keyword(sample_reviews, None)
        pp = self.mod.rank_pain_points_and_praise(aspects, top_n=5)
        matrix = self.mod.build_priority_matrix(pp["pain_points"])
        assert isinstance(matrix, list)
        if matrix:
            assert "priority" in matrix[0]
            assert matrix[0]["priority"] in ("critical", "important", "nice_to_have")

    def test_build_priority_matrix_empty(self):
        assert self.mod.build_priority_matrix([]) == []

    # ── generate_voc_report ───────────────────────────────────────────────

    def test_generate_voc_report(self, sample_reviews):
        report = self.mod.generate_voc_report(sample_reviews, config={})
        assert report["metadata"]["report_type"] == "voc_sentiment"
        assert report["metadata"]["total_reviews"] == 5
        assert "sentiment_distribution" in report
        assert "aspect_analysis" in report
        assert "pain_points_and_praise" in report
        assert "priority_matrix" in report
        assert "action_plan" in report
        assert "report_text" in report

    def test_generate_voc_report_empty(self):
        report = self.mod.generate_voc_report([], config={})
        assert report["data_quality"]["total_reviews"] == 0
