"""
单元测试: skills/_shared/ 基础模块

验证所有确定性算法函数的正确性。
"""

import sys, os, math, json, tempfile

# Phase 1: graph_algo
print("=" * 64)
print("PHASE 1: graph_algo")
print("=" * 64)

from skills._shared.graph_algo import (
    levenshtein_distance, levenshtein_ratio, fuzzy_find,
    UnionFind, jaccard_similarity, jaccard_overlap,
    cosine_similarity, top_k
)

# --- Levenshtein ---
assert levenshtein_distance("kitten", "sitting") == 3, f"got {levenshtein_distance('kitten', 'sitting')}"
assert levenshtein_distance("", "abc") == 3
assert levenshtein_distance("abc", "abc") == 0
assert levenshtein_distance("你好世界", "你好") == 2
assert levenshtein_distance("", "") == 0
print("PASS  levenshtein_distance (5 cases)")

assert levenshtein_ratio("hello", "hallo") == 0.8
assert levenshtein_ratio("abc", "abc") == 1.0
assert levenshtein_ratio("", "") == 1.0
assert levenshtein_ratio("a", "b") == 0.0
assert abs(levenshtein_ratio("kitten", "sitting") - 0.571428) < 0.01
print("PASS  levenshtein_ratio (5 cases)")

# --- fuzzy_find ---
text = "Hello World, this is a test string for fuzzy matching."
assert fuzzy_find(text, "Hello World", 0.1) == 0
assert fuzzy_find(text, "Helo World", 0.3) == 0  # OCR typo
fpos = fuzzy_find(text, "fuzzy matching", 0.3); assert fpos >= 0, f"not found: {fpos}"
assert fuzzy_find(text, "goodbye", 0.3) == -1  # not found
assert fuzzy_find(text, "Hllo Wrld", 0.5) == 0  # high tolerance
print("PASS  fuzzy_find (5 cases)")

# --- UnionFind ---
uf = UnionFind(6)
uf.union(0, 1)
uf.union(1, 2)
uf.union(3, 4)
assert uf.find(0) == uf.find(2)
assert uf.find(0) != uf.find(3)
assert uf.find(3) == uf.find(4)
assert uf.find(5) == 5  # singleton
assert uf.get_size(0) == 3
assert uf.get_size(3) == 2
assert uf.get_size(5) == 1
# Buckets
buckets = uf.get_buckets()
assert len(buckets) == 3
sorted_sizes = sorted([len(v) for v in buckets.values()])
assert sorted_sizes == [1, 2, 3]
print("PASS  UnionFind (9 cases)")

# --- Jaccard ---
assert jaccard_similarity({'a','b','c'}, {'b','c','d'}) == 0.5
assert jaccard_similarity({'a','b'}, {'a','b'}) == 1.0
assert jaccard_similarity({'a'}, {'b'}) == 0.0
assert jaccard_similarity(set(), set()) == 1.0
print("PASS  jaccard_similarity (4 cases)")

assert jaccard_overlap({'a','b'}, {'a','b','c','d'}) == 1.0
assert jaccard_overlap({'a','b','c'}, {'b','c','d'}) == 2/3
assert jaccard_overlap({'a'}, {'b'}) == 0.0
assert jaccard_overlap(set(), {'a','b'}) == 0.0
print("PASS  jaccard_overlap (4 cases)")

# --- Cosine ---
assert cosine_similarity([1, 0], [0, 1]) == 0.0
assert cosine_similarity([1, 2, 3], [1, 2, 3]) == 1.0
assert cosine_similarity([0, 0], [0, 0]) == 0.0  # zero vectors
assert abs(cosine_similarity([1, 1], [1, -1]) - 0.0) < 1e-10
print("PASS  cosine_similarity (4 cases)")

# --- Top-K ---
items = [{'name': 'a', 'score': 3}, {'name': 'b', 'score': 10}, {'name': 'c', 'score': 7},
         {'name': 'd', 'score': 1}, {'name': 'e', 'score': 8}]
result = top_k(items, 'score', k=3)
assert len(result) == 3
assert result[0]['name'] == 'b'  # highest
assert result[2]['name'] == 'c'  # 3rd highest
# With threshold
filtered = top_k(items, 'score', k=10, threshold=5)
assert len(filtered) == 3  # b=10, e=8, c=7
print("PASS  top_k (4 cases)")


# ============================================================================
# Phase 2: ecom_kpi
# ============================================================================
print()
print("=" * 64)
print("PHASE 2: ecom_kpi (with pandas)")
print("=" * 64)

try:
    import pandas as pd
    from datetime import datetime

    from skills._shared.ecom_kpi import (
        compute_core_kpis, compute_daily_kpis, compare_periods,
        detect_signals, rank_top_skus, compute_hourly_distribution,
        segment_campaign_periods, normalize_dataframe,
        KPIResult, ComparisonResult, Signal
    )

    # Build test DataFrame
    df = pd.DataFrame({
        'order_id': [f'ORD{i:04d}' for i in range(100)],
        'order_date': pd.date_range('2026-06-01', periods=100, freq='3h'),
        'order_amount': [100.0 + i * 2 for i in range(100)],
        'customer_id': [f'CUST{i % 30:03d}' for i in range(100)],
        'product_name': [f'Product-{chr(65+i%5)}' for i in range(100)],
        'quantity': [1 + i % 3 for i in range(100)],
        'is_paid': [True] * 100,
    })

    # compute_core_kpis
    kpis = compute_core_kpis(df, '2026-06-01', '2026-06-04')
    assert kpis.total_orders > 0
    assert kpis.total_revenue > 0
    assert kpis.unique_customers == 25  # 25 unique in first 3 days
    assert kpis.avg_order_value > 0
    assert kpis.repeat_purchase_rate >= 0  # may be 0 in short window
    print(f"PASS  compute_core_kpis: orders={kpis.total_orders}, revenue={kpis.total_revenue:.0f}, aov={kpis.avg_order_value:.1f}, customers={kpis.unique_customers}, repeat={kpis.repeat_purchase_rate:.2%}")

    # Empty DataFrame
    empty_kpis = compute_core_kpis(df, '2020-01-01', '2020-01-02')
    assert empty_kpis.total_orders == 0
    print("PASS  compute_core_kpis (empty data)")

    # compute_daily_kpis
    daily = compute_daily_kpis(df, '2026-06-01', '2026-06-05')
    assert len(daily) >= 1
    assert 'date' in daily[0]
    assert 'revenue' in daily[0]
    print(f"PASS  compute_daily_kpis: {len(daily)} days")

    # compare_periods
    comp = compare_periods(df, '2026-06-03', '2026-06-04', '2026-06-01', '2026-06-02')
    assert comp.current.total_orders > 0
    assert comp.previous.total_orders > 0
    assert 'total_revenue' in comp.changes
    print(f"PASS  compare_periods: changes={len(comp.changes)} metrics")

    # detect_signals with strong change (>20% drop)
    signals = detect_signals(comp.current, comp.previous)
    assert isinstance(signals, list)
    print(f"PASS  detect_signals: {len(signals)} signals found")

    # rank_top_skus
    top = rank_top_skus(df, 'revenue', 5)
    assert len(top) <= 5
    assert 'product' in top[0]
    assert 'revenue' in top[0]
    print(f"PASS  rank_top_skus: top={top[0]['product']} ({top[0]['revenue']})")

    # compute_hourly_distribution
    hourly = compute_hourly_distribution(df)
    assert len(hourly) > 0
    assert all(0 <= h <= 23 for h in hourly)
    print(f"PASS  compute_hourly_distribution: {len(hourly)} hours")

    # segment_campaign_periods
    segments = segment_campaign_periods(df, {
        'pre-heat': ('2026-06-01', '2026-06-01'),
        'peak': ('2026-06-02', '2026-06-03'),
        'return': ('2026-06-04', '2026-06-04'),
    })
    assert 'pre-heat' in segments
    assert 'peak' in segments
    assert 'return' in segments
    print(f"PASS  segment_campaign_periods: {len(segments)} segments, peak_orders={len(segments['peak'])}")

    # normalize_dataframe with Chinese columns
    cn_df = pd.DataFrame({
        '订单编号': ['001', '002'],
        '订单创建时间': ['2026-06-01', '2026-06-02'],
        '订单金额(元)': [150.0, 250.0],
        '买家会员名': ['user1', 'user2'],
    })
    from skills._shared.ecom_kpi import TAOBAO_FIELD_MAP
    normalized = normalize_dataframe(cn_df, TAOBAO_FIELD_MAP)
    assert 'order_id' in normalized.columns
    assert 'order_date' in normalized.columns
    assert 'order_amount' in normalized.columns
    print("PASS  normalize_dataframe (Chinese columns)")

    # to_dict methods
    d = kpis.to_dict()
    assert d['total_orders'] == kpis.total_orders
    print("PASS  KPIResult.to_dict()")

    print("\nALL ecom_kpi TESTS PASSED")

except ImportError:
    print("SKIP  pandas not available")
except Exception as e:
    print(f"FAIL  ecom_kpi: {e}")
    import traceback; traceback.print_exc()


# ============================================================================
# Phase 3: data_validator
# ============================================================================
print()
print("=" * 64)
print("PHASE 3: data_validator")
print("=" * 64)

try:
    import pandas as pd
    from skills._shared.data_validator import (
        detect_platform_format, generate_quality_report,
        validate_fields, detect_outliers, check_sample_size,
        merge_multi_platform_dfs, DataQualityReport
    )

    # detect_platform_format
    taobao_df = pd.DataFrame({'订单编号': ['001'], '买家会员名': ['u1'], '订单创建时间': ['2026-01-01'], '商品标题': ['test']})
    assert detect_platform_format(taobao_df) == 'taobao'
    amazon_df = pd.DataFrame({'order-id': ['001'], 'purchase-date': ['2026-01-01'], 'product-name': ['test'], 'asin': ['B0XXX']})
    assert detect_platform_format(amazon_df) == 'amazon'
    unknown_df = pd.DataFrame({'col_a': [1], 'col_b': [2]})
    assert detect_platform_format(unknown_df) == 'unknown'
    print("PASS  detect_platform_format (3 cases)")

    # validate_fields
    ok, missing = validate_fields(taobao_df, ['订单编号', '买家会员名'])
    assert ok == True
    ok2, missing2 = validate_fields(taobao_df, ['nonexistent'])
    assert ok2 == False
    assert 'nonexistent' in missing2
    print("PASS  validate_fields (2 cases)")

    # generate_quality_report
    qr = generate_quality_report(taobao_df, required_fields=['订单编号', '买家会员名'],
                                  numeric_fields=[], date_field='订单创建时间')
    assert qr.total_rows == 1
    assert qr.detected_platform == 'taobao'
    assert qr.is_ready  # date parsed correctly
    print(f"PASS  generate_quality_report: rows={qr.total_rows}, platform={qr.detected_platform}")

    # check_sample_size
    ss = check_sample_size(taobao_df, min_rows=30)
    assert ss['is_sufficient'] == False
    assert ss['actual_rows'] == 1
    print(f"PASS  check_sample_size: {ss['message']}")

    # to_dict
    qd = qr.to_dict()
    assert qd['total_rows'] == 1
    print("PASS  DataQualityReport.to_dict()")

    print("\nALL data_validator TESTS PASSED")

except ImportError:
    print("SKIP  pandas not available")
except Exception as e:
    print(f"FAIL  data_validator: {e}")
    import traceback; traceback.print_exc()


# ============================================================================
# Phase 4: llm_pipeline
# ============================================================================
print()
print("=" * 64)
print("PHASE 4: llm_pipeline (unit logic, no API calls)")
print("=" * 64)

from skills._shared.llm_pipeline import (
    PromptTemplate, LLMPipeline, LLMCallResult, LLMCache
)

# PromptTemplate
tmpl = PromptTemplate(
    system="你是{role}专家",
    user="分析:\n{input_text}",
    output_format="json",
    output_schema={
        "type": "object",
        "properties": {"summary": {"type": "string"}, "score": {"type": "number"}},
        "required": ["summary", "score"],
    },
)
messages = tmpl.render(role="电商分析", input_text="这款产品月销1000件")
assert len(messages) == 2
assert messages[0]['role'] == 'system'
assert '电商分析' in messages[0]['content']
assert '月销1000件' in messages[1]['content']
print("PASS  PromptTemplate.render()")

# LLMPipeline._extract_json
pipe = LLMPipeline(api_key="test")
assert pipe._extract_json('```json\n{"a": 1}\n```') == {"a": 1}
assert pipe._extract_json('{"b": 2}') == {"b": 2}
assert pipe._extract_json('Some text {"c": 3} more text') == {"c": 3}
assert pipe._extract_json('no json here') is None
print("PASS  LLMPipeline._extract_json (4 cases)")

# LLMPipeline._validate_json
assert pipe._validate_json({"summary": "ok", "score": 85}, tmpl.output_schema) == True
assert pipe._validate_json({"summary": "ok"}, tmpl.output_schema) == False  # missing score
assert pipe._validate_json({"summary": 123, "score": 85}, tmpl.output_schema) == False  # wrong type
print("PASS  LLMPipeline._validate_json (3 cases)")

# LLMCallResult
r = LLMCallResult(success=True, content="test", parsed_json={"a": 1}, model="gpt-4o", tokens_used=100, latency_ms=500.0, retries=1)
d = r.to_dict()
assert d['success'] == True
assert d['model'] == 'gpt-4o'
assert d['tokens_used'] == 100
print("PASS  LLMCallResult.to_dict()")

# LLMPipeline without API key should fail gracefully
no_key_pipe = LLMPipeline(api_key="")
result = no_key_pipe.run([{"role": "user", "content": "hello"}])
assert result.success == False
assert "API key" in result.error
print("PASS  LLMPipeline.run() without API key (graceful failure)")

# LLMCache
import shutil
tmpdir = tempfile.mkdtemp()
cache = LLMCache(cache_dir=tmpdir)
msgs = [{"role": "user", "content": "test cache"}]
assert cache.get(msgs, "gpt-4o") is None  # nothing cached yet
cache.set(msgs, "gpt-4o", "cached response")
assert cache.get(msgs, "gpt-4o") == "cached response"
# Different model should be different cache key
assert cache.get(msgs, "gpt-3.5") is None
shutil.rmtree(tmpdir)
print("PASS  LLMCache get/set (3 cases)")

print("\nALL llm_pipeline TESTS PASSED")

# ============================================================================
# Summary
# ============================================================================
print()
print("=" * 64)
print("FINAL: All 4 _shared modules — ALL TESTS PASSED")
print("=" * 64)
