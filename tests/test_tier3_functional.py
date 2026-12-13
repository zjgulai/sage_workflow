#!/usr/bin/env python3
"""
Tier 3 Functional Tests (SCM + SalesOps + ProductPlanning)

Tests the core logic modules of 10 skills with minimal but meaningful test data.
Uses importlib to load each skill's core.py (hyphen-safe directory names).
Prints PASS/FAIL per test with final tally.
"""

import importlib
import importlib.util
import sys
import os
import json
import math
from pathlib import Path

BASE = Path(__file__).resolve().parents[1]
SKILLS = BASE / "skills"

sys.path.insert(0, str(BASE))

RESULTS = {"pass": 0, "fail": 0, "skip": 0}
FAILURES = []

def _load_core(skill_dir: str):
    """Load a skill's scripts.core module via importlib (handles hyphens in dir name)."""
    spec = importlib.util.spec_from_file_location(
        f"{skill_dir}.scripts.core",
        str(SKILLS / skill_dir / "scripts" / "core.py"),
    )
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod

def test(name, condition, detail=""):
    """Assert test condition and record pass/fail."""
    if condition:
        RESULTS["pass"] += 1
        print(f"  PASS: {name}")
    else:
        RESULTS["fail"] += 1
        msg = f"  FAIL: {name} -- {detail}" if detail else f"  FAIL: {name}"
        FAILURES.append(msg)
        print(msg)

def check_positive_numbers(result_dict, *keys):
    """Check that specified keys in a dict contain positive numbers."""
    for k in keys:
        val = result_dict.get(k)
        if val is None or (isinstance(val, (int, float)) and val <= 0):
            return False
    return True

# ============================================================
# 1. scm-inventory-forecaster
# ============================================================
print("\n" + "="*70)
print("TEST GROUP 1: scm-inventory-forecaster")
print("="*70)

try:
    inv = _load_core("scm-inventory-forecaster")
    history = [100, 110, 105, 120, 115, 125, 130, 128, 135, 140]

    # forecast_demand
    result = inv.forecast_demand(history, periods=3)
    test("forecast_demand returns dict", isinstance(result, dict))
    fv = result.get("forecast_values", [])
    test("forecast_values has 3 entries", len(fv) == 3)
    test("forecast_values are positive", all(v > 0 for v in fv))
    test("confidence_interval present", len(result.get("confidence_interval", ())) == 2)
    test("method matches", result.get("method") == "moving_average")
    test("mape computed", result.get("mape") is not None)

    # calculate_safety_stock
    ss = inv.calculate_safety_stock(history, lead_time=7, service_level=0.95)
    test("safety_stock > 0", isinstance(ss, float) and ss > 0)

    # calculate_rop
    rop = inv.calculate_rop(avg_daily_demand=120, lead_time=7, safety_stock=ss)
    test("rop > 0", isinstance(rop, float) and rop > 0)
    test("rop > safety_stock", rop > ss)

    # calculate_eoq
    eoq = inv.calculate_eoq(annual_demand=50000, order_cost=100, holding_cost=20)
    test("eoq > 0", isinstance(eoq, float) and eoq > 0)

except Exception as e:
    test("scm-inventory-forecaster module load", False, str(e))

# ============================================================
# 2. scm-logistics-optimizer
# ============================================================
print("\n" + "="*70)
print("TEST GROUP 2: scm-logistics-optimizer")
print("="*70)

try:
    logi = _load_core("scm-logistics-optimizer")
    carriers = [
        {"name": "Carrier_A", "transit_days": 5, "cost_per_kg": 3.5, "reliability_score": 0.95, "damage_rate": 0.01},
        {"name": "Carrier_B", "transit_days": 7, "cost_per_kg": 2.8, "reliability_score": 0.88, "damage_rate": 0.03},
    ]
    cargo = {"weight_kg": 150, "volume_cbm": 0.5, "value_usd": 5000}

    # compare_shipping_options
    ranked = logi.compare_shipping_options("Shenzhen", "Los Angeles", cargo, carriers)
    test("compare_shipping_options returns list", isinstance(ranked, list))
    test("returns 2 results", len(ranked) == 2)
    test("ranked by score descending", ranked[0]["score"] >= ranked[1]["score"])
    test("rank field present", all("rank" in r for r in ranked))
    test("total_cost > 0 for both", all(r["total_cost"] > 0 for r in ranked))

    # calculate_tco
    route_info = {
        "transport_cost_per_unit": 50,
        "warehousing_cost_per_month": 1000,
        "customs_duty_rate": 0.05,
        "avg_unit_value": 5000,
    }
    tco = logi.calculate_tco(route_info, annual_volume=1000, monthly_shipments=50)
    test("calculate_tco returns dict", isinstance(tco, dict))
    test("tco has total_annual_tco", "total_annual_tco" in tco)
    test("total_annual_tco > 0", tco["total_annual_tco"] > 0)
    test("cost_breakdown present", "breakdown" in tco)
    test("breakdown sums to ~100%", abs(sum(tco["breakdown"].values()) - 100) < 1)

except Exception as e:
    test("scm-logistics-optimizer module load", False, str(e))

# ============================================================
# 3. scm-supplier-evaluator
# ============================================================
print("\n" + "="*70)
print("TEST GROUP 3: scm-supplier-evaluator")
print("="*70)

try:
    supp = _load_core("scm-supplier-evaluator")
    profile = {
        "name": "TestFactory",
        "quality_capability": 85,
        "production_capacity": 70,
        "price_competitiveness": 60,
        "delivery_reliability": 90,
        "certification_compliance": 80,
        "financial_stability": 75,
        "communication": 65,
    }

    # score_supplier
    scored = supp.score_supplier(profile)
    test("score_supplier returns dict", isinstance(scored, dict))
    test("composite_score is float 0-100", 0 <= scored["composite_score"] <= 100)
    test("composite_score > 0", scored["composite_score"] > 0)
    test("tier is classified", scored["tier"] in ("preferred", "approved", "conditional", "rejected"))
    test("dimension_scores has all 7 dims", len(scored["dimension_scores"]) == 7)
    test("weighted_scores present", len(scored["weighted_scores"]) > 0)

    # rank_suppliers with 3 suppliers
    suppliers = [
        {"name": "Supplier_A", "quality_capability": 90, "production_capacity": 85, "price_competitiveness": 70,
         "delivery_reliability": 95, "certification_compliance": 90, "financial_stability": 80, "communication": 75},
        {"name": "Supplier_B", "quality_capability": 60, "production_capacity": 50, "price_competitiveness": 80,
         "delivery_reliability": 55, "certification_compliance": 45, "financial_stability": 60, "communication": 70},
        {"name": "Supplier_C", "quality_capability": 75, "production_capacity": 80, "price_competitiveness": 65,
         "delivery_reliability": 70, "certification_compliance": 75, "financial_stability": 70, "communication": 80},
    ]
    ranked = supp.rank_suppliers(suppliers)
    test("rank_suppliers returns list", isinstance(ranked, list))
    test("returns 3 results", len(ranked) == 3)
    test("ranked in correct order", ranked[0]["composite_score"] >= ranked[1]["composite_score"] >= ranked[2]["composite_score"])
    test("rank field present", all("rank" in r for r in ranked))

except Exception as e:
    test("scm-supplier-evaluator module load", False, str(e))

# ============================================================
# 4. so-amazon-ppc-analyzer
# ============================================================
print("\n" + "="*70)
print("TEST GROUP 4: so-amazon-ppc-analyzer")
print("="*70)

try:
    ppc = _load_core("so-amazon-ppc-analyzer")
    campaign = {"acos": 0.25, "target_acos": 0.30, "roas": 3.5, "ctr": 0.008, "cvr": 0.12, "impression_share": 0.60}
    terms = [
        {"keyword": "wireless earbuds", "spend": 150.0, "sales": 300.0, "orders": 5, "impressions": 5000, "clicks": 120, "acos": 0.30},
        {"keyword": "bluetooth headphones", "spend": 80.0, "sales": 0.0, "orders": 0, "impressions": 2000, "clicks": 45, "acos": 0.0},
        {"keyword": "cheap earplugs", "spend": 25.0, "sales": 0.0, "orders": 0, "impressions": 800, "clicks": 20, "acos": 1.0},
        {"keyword": "premium earbuds", "spend": 45.0, "sales": 90.0, "orders": 2, "impressions": 1500, "clicks": 35, "acos": 0.33},
    ]

    # calculate_ppc_health_score
    health = ppc.calculate_ppc_health_score(campaign)
    test("health_score returns dict", isinstance(health, dict))
    test("overall_score is 0-100", 0 <= health["overall_score"] <= 100)
    test("rating present", health["rating"] in ("Excellent", "Good", "Fair", "Poor", "Critical"))
    test("5 dimensions", len(health.get("dimensions", {})) == 5)

    # identify_wasted_spend
    wasted = ppc.identify_wasted_spend(terms)
    test("identify_wasted_spend returns list", isinstance(wasted, list))
    test("wasted spend items found", len(wasted) > 0)
    test("wasted sorted by spend desc", len(wasted) < 2 or wasted[0]["spend"] >= wasted[1]["spend"])

    # suggest_negative_keywords
    neg = ppc.suggest_negative_keywords(terms)
    test("suggest_negative_keywords returns list", isinstance(neg, list))
    if neg:
        test("negative keywords are strings", isinstance(neg[0], str))

except Exception as e:
    test("so-amazon-ppc-analyzer module load", False, str(e))

# ============================================================
# 5. so-amazon-listing-optimizer
# ============================================================
print("\n" + "="*70)
print("TEST GROUP 5: so-amazon-listing-optimizer")
print("="*70)

try:
    listing = _load_core("so-amazon-listing-optimizer")

    # validate_title_length
    title = "Premium Wireless Bluetooth Earbuds with Noise Cancelling, IPX5 Waterproof, 24H Battery Life HiFi Sound"
    title_result = listing.validate_title_length(title)
    test("validate_title_length returns dict", isinstance(title_result, dict))
    test("is_valid is bool", isinstance(title_result.get("is_valid"), bool))
    test("total_length matches", title_result["total_length"] == len(title))

    # score_bullet_points with 5 bullets
    bullets = [
        "Crystal clear sound with advanced noise cancelling technology for immersive listening experience",
        "Comfortable ergonomic design with soft silicone ear tips for all-day wear without fatigue",
        "IPX5 waterproof rating perfect for workouts and outdoor activities in any weather condition",
        "Long 24-hour battery life with quick charging case gives you music all week long",
        "Universal compatibility with all Bluetooth devices ensures seamless connection every time",
    ]
    bullet_result = listing.score_bullet_points(bullets)
    test("score_bullet_points returns dict", isinstance(bullet_result, dict))
    test("overall_score 0-100", 0 <= bullet_result["overall_score"] <= 100)
    test("5 bullet scores", len(bullet_result.get("bullet_scores", [])) == 5)

    # format_backend_keywords
    raw_keywords = ["wireless earbuds", "bluetooth headphones", "earbuds", "noise cancelling", "wireless earbuds"]
    formatted = listing.format_backend_keywords(raw_keywords)
    test("format_backend_keywords returns string", isinstance(formatted, str))
    test("formatted < 250 bytes", len(formatted.encode("utf-8")) <= 250)
    test("no duplicates", len(formatted.split()) == len(set(formatted.split())))
    test("no commas", "," not in formatted)

except Exception as e:
    test("so-amazon-listing-optimizer module load", False, str(e))

# ============================================================
# 6. so-multi-platform-listing-generator
# ============================================================
print("\n" + "="*70)
print("TEST GROUP 6: so-multi-platform-listing-generator")
print("="*70)

try:
    mplg = _load_core("so-multi-platform-listing-generator")
    product = {
        "title": "Smart Water Bottle with Temperature Display",
        "description": "A premium smart water bottle that tracks hydration and displays water temperature in real time.",
        "features": ["LED temperature display", "Double-wall vacuum insulation", "500ml capacity", "BPA-free materials"],
        "benefits": ["Know your water temperature instantly", "Stay hydrated with smart reminders", "Drinks stay cold 24h or hot 12h"],
        "specifications": {"capacity": "500ml", "material": "Stainless Steel", "battery": "CR2032"},
        "keywords": ["smart bottle", "water bottle", "temperature display", "hydration tracker", "insulated bottle", "reusable"],
    }

    # adapt_listing for amazon
    amazon = mplg.adapt_listing(product, "amazon")
    test("amazon listing has platform", amazon.get("platform") == "amazon")
    test("amazon title <= 200 chars", len(amazon.get("title", "")) <= 200)
    test("amazon has bullets", len(amazon.get("bullets", [])) >= 3)
    test("amazon backend_keywords present", "backend_keywords" in amazon)

    # adapt_listing for shopify
    shopify = mplg.adapt_listing(product, "shopify")
    test("shopify listing has platform", shopify.get("platform") == "shopify")
    test("shopify has description", len(shopify.get("description", "")) > 0)
    test("shopify has tags", len(shopify.get("tags", [])) > 0)

    # validate_platform_listing
    validation = mplg.validate_platform_listing(amazon, "amazon")
    test("validate returns dict", isinstance(validation, dict))
    test("is_compliant present", "is_compliant" in validation)
    test("checks list present", len(validation.get("checks", [])) > 0)

except Exception as e:
    test("so-multi-platform-listing-generator module load", False, str(e))

# ============================================================
# 7. pp-product-research-matrix
# ============================================================
print("\n" + "="*70)
print("TEST GROUP 7: pp-product-research-matrix")
print("="*70)

try:
    ppm = _load_core("pp-product-research-matrix")
    dims = ppm.define_evaluation_dimensions()

    candidate = {
        "name": "Smart Plant Pot",
        "scores": {
            "demand_size": 7,
            "competition_intensity": 6,
            "margin_potential": 8,
            "entry_barriers": 5,
            "differentiation_space": 8,
            "trend_momentum": 9,
            "operational_fit": 6,
            "risk_profile": 7,
        },
        "notes": "Growing smart home trend",
    }

    # score_product_opportunity
    scored = ppm.score_product_opportunity(candidate, dims)
    test("score_product_opportunity returns dict", isinstance(scored, dict))
    test("weighted_score is 1-10", 1 <= scored["weighted_score"] <= 10)
    test("weighted_score > 0", scored["weighted_score"] > 0)
    test("dimension_scores present", len(scored.get("dimension_scores", [])) == 8)

    # rank_opportunities with 3 candidates
    candidates = [
        {"name": "Product_A", "scores": {d["name"]: 8 for d in dims}},
        {"name": "Product_B", "scores": {d["name"]: 5 for d in dims}},
        {"name": "Product_C", "scores": {d["name"]: 3 for d in dims}},
    ]
    ranked = ppm.rank_opportunities(candidates, dims)
    test("rank_opportunities returns list", isinstance(ranked, list))
    test("returns 3 results", len(ranked) == 3)
    test("ranked in correct order", ranked[0]["weighted_score"] >= ranked[1]["weighted_score"] >= ranked[2]["weighted_score"])
    test("rank field present", all("rank" in r for r in ranked))

except Exception as e:
    test("pp-product-research-matrix module load", False, str(e))

# ============================================================
# 8. pp-jtbd-analyzer
# ============================================================
print("\n" + "="*70)
print("TEST GROUP 8: pp-jtbd-analyzer")
print("="*70)

try:
    jtbd = _load_core("pp-jtbd-analyzer")
    reviews = [
        "This water bottle is incredibly durable and keeps my water cold for hours. I use it every day at the gym.",
        "Love the sleek design! My friends always ask where I got it. Makes me feel great about my purchase.",
        "The bottle is easy to clean and the wide mouth makes adding ice simple. No more spills in my bag!",
        "I was frustrated with my old bottle that leaked constantly. This one finally solved that problem.",
        "Perfect size for hiking. The carry loop is very convenient when I'm on the trail.",
        "Great value for the price. Much better quality than other bottles I've tried that were more expensive.",
        "Bought this as a gift and my friend absolutely loves it. The packaging was also very nice.",
        "I switched from Brand X because their bottles developed rust. This one seems much better built.",
    ]

    # extract_jobs_from_reviews
    jobs = jtbd.extract_jobs_from_reviews(reviews)
    test("extract_jobs returns list", isinstance(jobs, list))
    test("jobs found from reviews", len(jobs) > 0)
    test("each job has job_type", all("job_type" in j for j in jobs))
    test("each job has category", all("category" in j for j in jobs))
    test("frequency present", all("frequency" in j for j in jobs))

    # identify_hiring_criteria
    criteria = jtbd.identify_hiring_criteria(jobs, reviews)
    test("identify_hiring_criteria returns dict", isinstance(criteria, dict))
    test("has criteria list", len(criteria.get("criteria", [])) > 0)
    test("top_criteria present", len(criteria.get("top_criteria", [])) > 0)

    # identify_switching_triggers
    triggers = jtbd.identify_switching_triggers(reviews)
    test("identify_switching_triggers returns list", isinstance(triggers, list))

    # score_opportunity_matrix
    opportunities = jtbd.score_opportunity_matrix(jobs)
    test("score_opportunity_matrix returns list", isinstance(opportunities, list))
    if opportunities:
        test("opportunity_score 0-2", 0 <= opportunities[0]["opportunity_score"] <= 2)
        test("priority classified", opportunities[0]["priority"] in ("High", "Medium", "Low"))

except Exception as e:
    test("pp-jtbd-analyzer module load", False, str(e))

# ============================================================
# 9. scm-logistics-tracker (holdout)
# ============================================================
print("\n" + "="*70)
print("TEST GROUP 9: scm-logistics-tracker")
print("="*70)

try:
    tracker = _load_core("scm-logistics-tracker")

    # parse_tracking_event
    raw = {
        "carrier": "fedex",
        "tracking_number": "FX1234567890",
        "keyed_event_status_descr": "Package delivered to recipient",
        "event_location": "Los Angeles, CA",
        "event_timestamp": "2026-06-25T14:30:00",
    }
    parsed = tracker.parse_tracking_event(raw)
    test("parse_tracking_event returns dict", isinstance(parsed, dict))
    test("carrier normalized", parsed.get("carrier") == "fedex")
    test("tracking_number extracted", "tracking_number" in parsed)
    test("event_type classified", parsed.get("event_type") == "delivered")
    test("status mapped", parsed.get("status") == "Package delivered to recipient")

    # detect_delivery_exceptions
    history = [
        {"carrier": "fedex", "tracking_number": "FX123", "keyed_event_status_descr": "Package picked up",
         "event_location": "Shanghai, CN", "event_timestamp": "2026-06-20T08:00:00", "status": "Package picked up",
         "location": "Shanghai, CN", "timestamp": "2026-06-20T08:00:00"},
        {"carrier": "fedex", "tracking_number": "FX123", "keyed_event_status_descr": "In transit",
         "event_location": "Anchorage, AK", "event_timestamp": "2026-06-22T10:00:00", "status": "In transit",
         "location": "Anchorage, AK", "timestamp": "2026-06-22T10:00:00"},
        {"carrier": "fedex", "tracking_number": "FX123", "keyed_event_status_descr": "On hold - awaiting documentation",
         "event_location": "Memphis, TN", "event_timestamp": "2026-06-24T06:00:00", "status": "On hold - awaiting documentation",
         "location": "Memphis, TN", "timestamp": "2026-06-24T06:00:00"},
        {"carrier": "fedex", "tracking_number": "FX123", "keyed_event_status_descr": "Clearance delay - customs hold",
         "event_location": "Memphis, TN", "event_timestamp": "2026-06-25T09:00:00", "status": "Clearance delay - customs hold",
         "location": "Memphis, TN", "timestamp": "2026-06-25T09:00:00"},
    ]
    parsed_history = [tracker.parse_tracking_event(e) for e in history]
    exceptions = tracker.detect_delivery_exceptions(parsed_history)
    test("detect_exceptions returns list", isinstance(exceptions, list))
    test("customs_hold detected", any(e.get("type") == "customs_hold" for e in exceptions))
    test("delivery_hold detected", any(e.get("type") == "delivery_hold" for e in exceptions))

except Exception as e:
    test("scm-logistics-tracker module load", False, str(e))

# ============================================================
# 10. so-amazon-competitor-monitor (holdout)
# ============================================================
print("\n" + "="*70)
print("TEST GROUP 10: so-amazon-competitor-monitor")
print("="*70)

try:
    mon = _load_core("so-amazon-competitor-monitor")

    # detect_price_changes with before/after data
    before = {
        "B001": {"price": 29.99, "title": "Widget Pro", "seller": "SellerA"},
        "B002": {"price": 49.99, "title": "Gadget X", "seller": "SellerB"},
        "B003": {"price": 19.99, "title": "Tool Y", "seller": "SellerC"},
        "B004": {"price": 99.99, "title": "Premium Kit", "seller": "SellerA"},
    }
    after = {
        "B001": {"price": 24.99, "title": "Widget Pro", "seller": "SellerA"},   # -16.7% drop
        "B002": {"price": 49.99, "title": "Gadget X", "seller": "SellerB"},     # unchanged
        "B003": {"price": 15.99, "title": "Tool Y", "seller": "SellerD"},       # -20% drop
        "B005": {"price": 39.99, "title": "New Item", "seller": "SellerE"},     # new
    }

    changes = mon.detect_price_changes(after, before)
    test("detect_price_changes returns list", isinstance(changes, list))
    test("changes detected", len(changes) > 0)
    price_up_or_down = [c for c in changes if c.get("direction") in ("up", "down")]
    test("price changes flagged", len(price_up_or_down) > 0)
    test("new ASIN detected", any(c.get("direction") == "new" for c in changes))
    test("removed ASIN detected", any(c.get("direction") == "removed" for c in changes))
    test("severity assigned", all(c.get("severity") for c in changes if c.get("direction") in ("up", "down")))

except Exception as e:
    test("so-amazon-competitor-monitor module load", False, str(e))

# ============================================================
# FINAL REPORT
# ============================================================
print("\n" + "="*70)
print("FINAL TEST RESULTS")
print("="*70)
total = RESULTS["pass"] + RESULTS["fail"] + RESULTS["skip"]
print(f"  PASS: {RESULTS['pass']} / {total}")
print(f"  FAIL: {RESULTS['fail']} / {total}")
print(f"  SKIP: {RESULTS['skip']} / {total}")

if RESULTS["fail"] > 0:
    print("\nFAILURE DETAILS:")
    for f in FAILURES:
        print(f)

if RESULTS["fail"] == 0:
    print("\nAll tests PASSED!")
else:
    print(f"\n{RESULTS['fail']} test(s) FAILED")

sys.exit(0 if RESULTS["fail"] == 0 else 1)
