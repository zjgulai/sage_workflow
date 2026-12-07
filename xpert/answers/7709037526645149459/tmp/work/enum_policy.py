#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import itertools, importlib.util, sys
spec = importlib.util.spec_from_file_location("model", "/Users/pray/project/xpert/answers/7709037526645149459/work/model.py")
m = importlib.util.module_from_spec(spec); spec.loader.exec_module(m)

# 先跑策略A取得基准结构
base = m.run(m.policyA)
# 可在20%档顶仍满足底线的轻小入选SKU（即若指定为流量款会停在20%）
cand = []
for sku, r in base.items():
    if r["status"] == "入选" and r["price"] < 30:
        p20 = m.r2(r["price"] * 0.80)
        m20 = m.margin(p20, r["comm"], r["fulfill"], r["cost"])
        cand.append((sku, m20 >= r["floor"] - 1e-12, round(m20, 4)))
print("轻小入选SKU在20%档顶的毛利是否达标：")
for s, ok, mm in cand:
    print(f"  {s:9} 20%档顶净毛利率{mm:.2%} 可达档顶={ok}")

traffic_pool = [s for s, ok, _ in cand if ok]
print("\n可作为流量款(20%)的集合：", traffic_pool)

def give_with(traffic_set):
    total = 0.0
    detail = {}
    for sku, r in base.items():
        if r["status"] != "入选":
            continue
        if sku in traffic_set:
            promo = m.r2(r["price"] * 0.80)
            disc = 0.20
        else:
            promo, disc = r["promo"], r["exec_disc"]
        g = (r["price"] - promo) * r["fc_qty"]
        detail[sku] = (disc, promo, g)
        total += g
    return total, detail

target = 14475
best = []
for k in range(0, len(traffic_pool) + 1):
    for combo in itertools.combinations(traffic_pool, k):
        t, det = give_with(set(combo))
        best.append((abs(t - target), t, combo))
best.sort()
print("\n最接近让利14,475的前8种流量款组合：")
for diff, t, combo in best[:8]:
    print(f"  让利={t:,.2f} 差额={t-target:+,.2f} 流量款={combo}")
