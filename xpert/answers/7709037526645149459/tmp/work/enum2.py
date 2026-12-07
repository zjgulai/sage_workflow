#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import itertools, importlib.util
spec = importlib.util.spec_from_file_location("model", "/Users/pray/project/xpert/answers/7709037526645149459/work/model.py")
m = importlib.util.module_from_spec(spec); spec.loader.exec_module(m)
from decimal import Decimal, ROUND_HALF_UP
def r2(x): return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
def r0(x): return float(Decimal(str(x)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))

base = m.run(m.policyA)
sel = [r for r in base.values() if r["status"] == "入选"]
light_ok = ["NB-DB02","NB-Pull","BF-250","TK-100","SW-60","CM-50"]  # BF-150固定18%

def calc(traffic, qty_round=False, price_round=True, extra_skus=None):
    rows = list(sel)
    if extra_skus:
        rows += [base[s] for s in extra_skus]
    tot = 0
    for r in rows:
        d = r.get("exec_disc", 0.18)
        if r["sku"] in traffic:
            d = 0.20
        if extra_skus and r["sku"] in extra_skus:
            d = 0.15 if r["sku"] == "FW-80" else r.get("exec_disc", 0.18)
        praw = r["price"] * (1-d)
        promo = r2(praw) if price_round else praw
        b = r0(r["daily"]*14) if qty_round else r["daily"]*14
        fc = r0(b*r["mult"]) if qty_round else b*r["mult"]
        tot += (r["price"]-promo)*fc
    return tot

print("== 固定BF-150=18%，枚举其余轻小流量款，整数销量 ==")
hits=[]
for k in range(0,7):
    for combo in itertools.combinations(light_ok,k):
        v = calc(set(combo), qty_round=True)
        hits.append((abs(v-14475), v, combo))
hits.sort()
for diff,v,c in hits[:6]: print(f"  {v:9.2f} 差{v-14475:+8.2f} {c}")

print("\n== 策略A(轻小全18%)范围敏感性，整数销量 ==")
for label, extra in [("仅13入选", None),
                     ("+FW-80@15%", ["FW-80"]),
                     ("+FW-80@18%档顶初始", None)]:
    if "FW-80@15" in label:
        print(f"  {label}: {calc(set(), True, True, ['FW-80']):.2f}")
    else:
        print(f"  {label}: {calc(set(), True):.2f}")

# FW-80 不同直降率单独贡献
fw = base["FW-80"]
b = r0(fw["daily"]*14); fc = r0(b*fw["mult"])
for d in [0.15,0.16,0.17,0.18,0.20]:
    promo = r2(fw["price"]*(1-d))
    print(f"  FW-80 @{d:.0%} 促销价{promo:.2f} 预测{fc:.1f}件 让利贡献{(fw['price']-promo)*fc:.2f}")

print("\n== 全轻小20%(策略B)但BF-150钉18%，整数销量 ==")
v = calc(set(light_ok), qty_round=True)
print(f"  让利={v:.2f}  目标14475 差={v-14475:+.2f}")
v2 = calc(set(light_ok), qty_round=True, price_round=False)
print(f"  同上但促销价不折零: {v2:.2f} 差={v2-14475:+.2f}")
