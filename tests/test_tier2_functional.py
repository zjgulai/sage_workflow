"""
Tier 2 Functional Tests — 6 skills.

Imports via importlib.util.spec_from_file_location (hyphenated dirs).
Usage:
    PYTHONPATH=/sessions/great-lucid-goodall/mnt/lute_skills_starlink \
    python tests/test_tier2_functional.py
"""

import sys, os, traceback
import importlib.util
from pathlib import Path
import pandas as pd
import numpy as np

__test__ = False

ROOT = str(Path(__file__).resolve().parents[1])
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

PASS = 0
FAIL = 0
RESULTS = []
CURRENT_SKILL = [""]
SKILL_COUNTS = {}  # skill_name -> {pass: int, fail: int}


def _init_skill(name):
    CURRENT_SKILL[0] = name
    SKILL_COUNTS[name] = {"pass": 0, "fail": 0}


def test(name, ok, detail=""):
    global PASS, FAIL
    skill = CURRENT_SKILL[0]
    if ok:
        PASS += 1
        SKILL_COUNTS[skill]["pass"] += 1
        RESULTS.append(f"  OK   [{skill}] {name}")
    else:
        FAIL += 1
        SKILL_COUNTS[skill]["fail"] += 1
        RESULTS.append(f"  FAIL [{skill}] {name}: {detail}")


def import_skill_module(skill_dir):
    path = os.path.join(ROOT, "skills", skill_dir, "scripts", "core.py")
    module_name = skill_dir.replace("-", "_")
    spec = importlib.util.spec_from_file_location(module_name + ".scripts.core", path)
    mod = importlib.util.module_from_spec(spec)
    sys.modules[module_name + ".scripts.core"] = mod
    spec.loader.exec_module(mod)
    return mod


def build_order_df(rows=50, days=2, customers=20, min_amt=50.0, max_amt=200.0, seed=42):
    np.random.seed(seed)
    base = pd.Timestamp("2026-06-01")
    df = pd.DataFrame({
        "order_id": [f"ORD{i:04d}" for i in range(rows)],
        "order_date": pd.to_datetime([base + pd.Timedelta(days=int(np.random.randint(0, days))) for _ in range(rows)]),
        "order_amount": np.random.uniform(min_amt, max_amt, rows).round(2),
        "customer_id": [f"CUST{c:04d}" for c in np.random.randint(0, customers, rows)],
        "product_name": [f"SKU-{chr(65+np.random.randint(0,6))}{np.random.randint(10,99)}" for _ in range(rows)],
        "quantity": np.random.randint(1, 4, rows),
        "is_refunded": [np.random.random() < 0.05 for _ in range(rows)],
    })
    return df


# ── 1. ecom-daily-report ─────────────────────────────────
def test_ecom_daily_report():
    _init_skill("ecom-daily-report")
    mod = import_skill_module("ecom-daily-report")
    df = build_order_df(50, 2, 20, 50, 200)
    kpi = mod.compute_daily_kpis(df, "2026-06-01")
    test("daily_kpi returns dict", isinstance(kpi, dict))
    test("daily_kpi total_orders > 0", kpi.get("total_orders", 0) > 0)
    test("daily_kpi total_revenue > 0", kpi.get("total_revenue", 0) > 0)
    test("daily_kpi unique_customers > 0", kpi.get("unique_customers", 0) > 0)
    test("daily_kpi avg_order_value > 0", kpi.get("avg_order_value", 0) > 0)

    df2 = build_order_df(100, 5, 30, 50, 200)
    anomalies = mod.detect_daily_anomalies(df2, "2026-06-02")
    test("anomalies is list", isinstance(anomalies, list))
    report = mod.generate_daily_report(df2, "2026-06-02")
    test("daily report has summary", "summary" in report)
    test("daily report has hourly_distribution", "hourly_distribution" in report)

    rev = kpi.get("total_revenue", 0)
    orders = kpi.get("total_orders", 0)
    aov = kpi.get("avg_order_value", 0)
    test("rev in range 300-15000", 300 < rev < 15000, f"rev={rev}")
    test("orders in range 3-50", 3 <= orders <= 50, f"orders={orders}")
    test("aov in range 50-200", 50 <= aov <= 200, f"aov={aov}")


# ── 2. ecom-monthly-review ───────────────────────────────
def test_ecom_monthly_review():
    _init_skill("ecom-monthly-review")
    mod = import_skill_module("ecom-monthly-review")
    df = build_order_df(200, 60, 40, 50, 200)
    df["order_date"] = pd.to_datetime("2026-05-15") + pd.to_timedelta(
        np.random.randint(0, 45, len(df)), unit="D"
    )
    kpi = mod.compute_monthly_kpis(df, 2026, 6)
    test("monthly_kpi returns dict", isinstance(kpi, dict))
    test("monthly_kpi has period", "period" in kpi)
    test("monthly_kpi total_orders > 0", kpi.get("total_orders", 0) > 0)
    test("monthly_kpi total_revenue > 0", kpi.get("total_revenue", 0) > 0)
    test("monthly_kpi data_days > 0", kpi.get("data_days", 0) > 0)
    kpi_tgt = mod.compute_monthly_kpis(df, 2026, 6, targets={"total_revenue": 50000, "total_orders": 200})
    test("targets: attainment present", "attainment" in kpi_tgt)
    if "attainment" in kpi_tgt:
        test("attainment non-empty", isinstance(kpi_tgt["attainment"], dict) and len(kpi_tgt["attainment"]) > 0)
    ww = mod.compute_weekday_weekend_breakdown(df, 2026, 6)
    test("ww returns dict", isinstance(ww, dict))
    test("ww has weekday", "weekday" in ww)
    test("ww has weekend", "weekend" in ww)
    test("ww weekday revenue >= 0", ww["weekday"]["total_revenue"] >= 0)
    test("ww weekend revenue >= 0", ww["weekend"]["total_revenue"] >= 0)
    report = mod.generate_monthly_report(df, 2026, 6)
    test("report has kpis", "kpis" in report)
    test("report has weekday_weekend", "weekday_weekend" in report)
    test("report has mom_comparison", "mom_comparison" in report)


# ── 3. ecom-quarterly-strategy ───────────────────────────
def test_ecom_quarterly_strategy():
    _init_skill("ecom-quarterly-strategy")
    mod = import_skill_module("ecom-quarterly-strategy")
    df = build_order_df(300, 90, 50, 50, 200)
    df["order_date"] = pd.to_datetime("2026-04-01") + pd.to_timedelta(
        np.random.randint(0, 90, len(df)), unit="D"
    )
    kpi = mod.compute_quarterly_kpis(df, 2026, 2)
    test("quarterly_kpi returns dict", isinstance(kpi, dict))
    test("quarterly_kpi has period", "period" in kpi)
    test("quarterly_kpi total_orders > 0", kpi.get("total_orders", 0) > 0)
    test("quarterly_kpi total_revenue > 0", kpi.get("total_revenue", 0) > 0)
    test("quarterly_kpi data_days > 0", kpi.get("data_days", 0) > 0)
    mb = mod.compute_monthly_breakdown(df, 2026, 2)
    test("monthly_breakdown returns list", isinstance(mb, list))
    test("monthly_breakdown has 3 months", len(mb) == 3, f"got {len(mb)} months")
    for entry in mb:
        test(f"mb month {entry['month']} has period", "period" in entry)
        test(f"mb month {entry['month']} has share_pct", "share_pct" in entry)
    annual_target = {"total_revenue": 500000, "total_orders": 3000}
    proj = mod.project_annual_performance(kpi, annual_target)
    test("projection returns dict", isinstance(proj, dict))
    test("projection has projected_full_year", "projected_full_year" in proj)
    test("projection has attainment", "attainment" in proj)
    test("projection has confidence", "confidence" in proj)
    test("projected revenue > 0", proj["projected_full_year"]["total_revenue"] > 0)
    test("projected orders > 0", proj["projected_full_year"]["total_orders"] > 0)
    test("projected >= quarterly revenue", proj["projected_full_year"]["total_revenue"] >= kpi["total_revenue"])


# ── 4. ecom-promo-analysis ──────────────────────────────
def test_ecom_promo_analysis():
    _init_skill("ecom-promo-analysis")
    mod = import_skill_module("ecom-promo-analysis")
    np.random.seed(99)
    base = pd.Timestamp("2026-06-01")
    orders = []
    for i in range(10):
        orders.append({"order_id": f"PH{i:04d}", "order_date": base + pd.Timedelta(hours=np.random.randint(0, 24)),
                       "order_amount": round(np.random.uniform(50, 150), 2),
                       "customer_id": f"CUST{i:04d}", "product_name": "SKU-A01", "quantity": 1, "is_refunded": False})
    for i in range(30):
        orders.append({"order_id": f"PK{i:04d}", "order_date": base + pd.Timedelta(days=3, hours=np.random.randint(0, 24)),
                       "order_amount": round(np.random.uniform(80, 300), 2),
                       "customer_id": f"CUST{10+i:04d}", "product_name": "SKU-B02", "quantity": 2, "is_refunded": False})
    for i in range(5):
        orders.append({"order_id": f"RT{i:04d}", "order_date": base + pd.Timedelta(days=7, hours=np.random.randint(0, 24)),
                       "order_amount": round(np.random.uniform(30, 100), 2),
                       "customer_id": f"CUST{40+i:04d}", "product_name": "SKU-C03", "quantity": 1, "is_refunded": True})
    df = pd.DataFrame(orders)
    df["order_date"] = pd.to_datetime(df["order_date"])
    campaign_dates = {
        "pre-heat": ("2026-06-01", "2026-06-02"),
        "peak": ("2026-06-04", "2026-06-06"),
        "return": ("2026-06-08", "2026-06-09"),
    }
    seg = mod.segment_campaign_periods(df, campaign_dates)
    test("seg returns dict", isinstance(seg, dict))
    test("seg has segments", "segments" in seg)
    test("seg has 3 phases", len(seg["segments"]) == 3, f"got {len(seg['segments'])}")
    test("seg total_revenue > 0", seg["total_revenue"] > 0)
    test("seg total_orders > 0", seg["total_orders"] > 0)
    for phase in ["pre-heat", "peak", "return"]:
        test(f"segment {phase} has share_pct", "share_pct" in seg["segments"][phase])
    ck = mod.compute_campaign_kpis(df)
    test("campaign_kpis has campaign", "campaign" in ck)
    test("campaign_kpis baseline None", ck.get("baseline") is None)
    test("campaign_kpis incremental None", ck.get("incremental") is None)

    baseline_df = build_order_df(10, 3, 10, 30, 60, seed=77)
    baseline_df["customer_id"] = [f"BL_CUST{i:04d}" for i in range(10)]
    baseline_df["order_date"] = pd.to_datetime("2026-05-20") + pd.to_timedelta(np.random.randint(0, 3, len(baseline_df)), unit="D")
    ck_wb = mod.compute_campaign_kpis(df, baseline_df=baseline_df)
    test("w/ baseline has baseline", ck_wb.get("baseline") is not None)
    test("w/ baseline has incremental", ck_wb.get("incremental") is not None)
    inc = ck_wb.get("incremental", {})
    test("revenue_increment > 0", inc.get("revenue_increment", 0) > 0)
    test("order_increment > 0", inc.get("order_increment", 0) > 0)
    costs = {"ad_spend": 200.0, "discount_cost": 100.0, "logistics_subsidy": 50.0, "other": 0.0}
    roi = mod.compute_roi(inc.get("revenue_increment", 10000), costs)
    test("ROI returns dict", isinstance(roi, dict))
    test("ROI roi_ratio > 0", roi.get("roi_ratio", 0) > 0, f"roi={roi.get('roi_ratio')}")
    test("ROI total_cost > 0", roi.get("total_cost", 0) > 0)
    test("ROI net_profit > 0", roi.get("net_profit", 0) > 0)
    test("ROI cost_breakdown_pct present", "cost_breakdown_pct" in roi)
    test("ROI roi_label non-empty", bool(roi.get("roi_label", "")))


# ── 5. da-ecom-insights ──────────────────────────────────
def test_da_ecom_insights():
    _init_skill("da-ecom-insights")
    mod = import_skill_module("da-ecom-insights")
    df = build_order_df(200, 45, 50, 50, 200)
    df["order_date"] = pd.to_datetime("2026-05-15") + pd.to_timedelta(np.random.randint(0, 45, len(df)), unit="D")
    tree = mod.compute_kpi_tree(df, window_days=30)
    test("kpi_tree returns dict", isinstance(tree, dict))
    test("polar_star present", "polar_star" in tree)
    test("growth_factors present", "growth_factors" in tree)
    test("customer_quality present", "customer_quality" in tree)
    test("product_structure present", "product_structure" in tree)
    test("gmv > 0", tree["polar_star"]["gmv"] > 0)
    test("revenue > 0", tree["polar_star"]["revenue"] > 0)
    test("orders > 0", tree["polar_star"]["total_orders"] > 0)
    test("aov > 0", tree["growth_factors"]["aov"] > 0)
    test("unique_customers > 0", tree["customer_quality"]["unique_customers"] > 0)

    mock_kpi_red = {
        "current": {"total_revenue": 50000.0, "total_orders": 200, "avg_order_value": 250.0, "new_customer_orders": 80},
        "changes": {"total_revenue": -0.25, "total_orders": -0.30, "avg_order_value": -0.15, "new_customer_orders": -0.30},
    }
    signals = mod.flag_red_green_signals(mock_kpi_red)
    test("signals returns list", isinstance(signals, list))
    test("signals non-empty", len(signals) > 0)
    reds = [s for s in signals if s.get("severity") == "red"]
    test("red signals exist", len(reds) > 0, f"got {len(reds)}")
    test("revenue signal present", any(s.get("metric") == "total_revenue" for s in signals))
    test("AOV signal present", any(s.get("metric") == "avg_order_value" for s in signals))

    mock_kpi_green = {
        "current": {"total_revenue": 100000.0, "total_orders": 400, "avg_order_value": 300.0, "new_customer_orders": 150},
        "changes": {"total_revenue": 0.15, "total_orders": 0.05, "avg_order_value": 0.08, "new_customer_orders": 0.10},
    }
    green_signals = mod.flag_red_green_signals(mock_kpi_green)
    test("green scenario has green entries", any(s.get("severity") == "green" for s in green_signals))


# ── 6. da-voc-sentiment-analyzer ─────────────────────────
def test_da_voc_sentiment_analyzer():
    _init_skill("da-voc-sentiment-analyzer")
    mod = import_skill_module("da-voc-sentiment-analyzer")
    reviews = [
        {"text": "质量很好很满意，性价比很高", "rating": 5},
        {"text": "物流太慢了，等了很久才到", "rating": 2},
        {"text": "产品做工精致，外观漂亮", "rating": 4},
        {"text": "客服态度差，退货流程复杂", "rating": 1},
        {"text": "价格实惠，值得推荐", "rating": 5},
        {"text": "电池续航一般，勉强能用", "rating": 3},
        {"text": "包装破损，产品有划痕", "rating": 2},
        {"text": "使用方便，功能强大", "rating": 4},
    ]
    parsed = mod.parse_reviews(reviews)
    test("parse_reviews returns list", isinstance(parsed, list))
    test("parse_reviews len=8", len(parsed) == 8, f"got {len(parsed)}")
    test("first review has text", "text" in parsed[0])
    test("first rating = 5.0", parsed[0]["rating"] == 5.0)

    sd = mod.compute_sentiment_distribution(parsed)
    test("sentiment_dist returns dict", isinstance(sd, dict))
    test("total=8", sd.get("total_reviews") == 8)
    test("has positive", "positive" in sd)
    test("has negative", "negative" in sd)
    test("positive count > 0", sd["positive"]["count"] > 0, f"pos={sd['positive']['count']}")
    test("negative count > 0", sd["negative"]["count"] > 0, f"neg={sd['negative']['count']}")
    test("has by_rating", bool(sd.get("by_rating")))
    test("has avg_rating", sd.get("avg_rating") is not None)
    test("has nps_score", sd.get("nps_score") is not None)
    test("avg_rating 1-5", 1 <= sd["avg_rating"] <= 5)

    aspects = mod.extract_aspects_by_keyword(parsed)
    test("aspect_analysis returns dict", isinstance(aspects, dict))
    for k in ["quality", "delivery", "price", "customer_service", "packaging", "usability", "performance"]:
        test(f"aspect {k} present", k in aspects)
    q = aspects["quality"]
    test("quality mentions > 0", q["total_mentions"] > 0, f"q={q['total_mentions']}")
    test("quality positive > 0", q["positive_count"] > 0)
    test("quality score in [-1,1]", -1 <= q["score"] <= 1)
    d = aspects["delivery"]
    test("delivery mentions > 0", d["total_mentions"] > 0, f"d={d['total_mentions']}")
    test("delivery mentions check pass", d.get("total_mentions", 0) > 0)
    cs = aspects["customer_service"]
    test("cs mentions > 0", cs["total_mentions"] > 0, f"cs={cs['total_mentions']}")


# ── Runner ───────────────────────────────────────────────
def main():
    print("=" * 65)
    print("  Tier 2 Skill Functional Tests")
    print("=" * 65)
    print()

    skill_tests = [
        ("ecom-daily-report", test_ecom_daily_report),
        ("ecom-monthly-review", test_ecom_monthly_review),
        ("ecom-quarterly-strategy", test_ecom_quarterly_strategy),
        ("ecom-promo-analysis", test_ecom_promo_analysis),
        ("da-ecom-insights", test_da_ecom_insights),
        ("da-voc-sentiment-analyzer", test_da_voc_sentiment_analyzer),
    ]

    for name, func in skill_tests:
        print(f"-- [{name}] " + "-" * 45)
        try:
            func()
        except Exception as e:
            global FAIL
            FAIL += 1
            RESULTS.append(f"  FAIL [{name}] exception: {e}")
            traceback.print_exc()
        print()

    for r in RESULTS:
        print(r)

    total = PASS + FAIL
    print()
    print("=" * 65)
    print(f"  SUMMARY: {PASS} PASS / {FAIL} FAIL / {total} TOTAL")
    print("=" * 65)
    print()

    # Per-skill tally using SKILL_COUNTS
    for name, func in skill_tests:
        c = SKILL_COUNTS.get(name, {"pass": 0, "fail": 0})
        s_tot = c["pass"] + c["fail"]
        status = "PASS" if c["fail"] == 0 else "FAIL"
        print(f"  {status} {name} ({s_tot} tests)")

    return FAIL == 0


if __name__ == "__main__":
    success = main()
    sys.exit(0 if success else 1)
