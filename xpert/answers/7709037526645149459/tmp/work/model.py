#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""棉朵 BloomBaby 双11促销机制测算模型（口径严格依据附件03 PR-01~PR-10 / 附件05字典）"""
from openpyxl import load_workbook
import os, json

ATT = "/Users/pray/project/xpert/answers/7709037526645149459/attachments"
F1 = os.path.join(ATT, "附件01_双11促销目标与候选SKU池.xlsx")
F2 = os.path.join(ATT, "附件02_SKU成本毛利与价格数据.xlsx")

# ---------- 读取附件01 ----------
wb1 = load_workbook(F1, read_only=True, data_only=True)
ws = wb1["候选SKU池"]
pool = {}
order = []
for r in ws.iter_rows(min_row=2, values_only=True):
    if not r or r[0] is None:
        continue
    sku = r[0]
    pool[sku] = dict(name=r[1], cat=r[2], life=r[3], price=float(r[4]),
                     daily=float(r[5]), mult=float(r[6]), kol=(r[7] == "Y"),
                     band=r[8], note=r[9])
    order.append(sku)
wb1.close()

# ---------- 读取附件02 ----------
wb2 = load_workbook(F2, read_only=True, data_only=True)
ws = wb2["SKU成本与价格"]
for r in ws.iter_rows(min_row=3, values_only=True):
    if not r or r[0] is None:
        continue
    sku = r[0]
    pool[sku].update(cost=float(r[4]), fulfill=float(r[5]), comm=float(r[6]),
                     member=float(r[7]), low30=float(r[8]), stock=float(r[9]),
                     wk=float(r[10]), aged=float(r[11]))
wb2.close()

FLOOR = {"出行": .18, "消耗品": .22, "喂养": .18, "家居": .15, "玩具": .18, "洗护": .18}
DAYS = 14

def r2(x):
    # 四舍五入至0.01美元（银行家round避免，采用十进制ROUND HALF UP）
    from decimal import Decimal, ROUND_HALF_UP
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))

def margin(promo, g, F, C):
    return (promo * (1 - g) - F - C) / promo

def net_profit(promo, g, F, C):
    return promo * (1 - g) - F - C

results = {}
for sku in order:
    d = pool[sku]
    rec = dict(sku=sku, **d)
    # ---- PR-01 ----
    reasons = []
    if d["aged"] >= 0.40:
        reasons.append(f"库龄>180天占比{d['aged']:.0%}≥40%，aged inventory转清仓渠道(PR-01①)")
    if d["stock"] < d["wk"] * 2:
        reasons.append(f"可售库存{d['stock']:.0f}件<周均{d['wk']:.0f}×2={d['wk']*2:.0f}件(PR-01②)")
    if d.get("low30") is None:
        reasons.append("近30天最低成交价缺失(PR-01③)")
    rec["pr01_pass"] = len(reasons) == 0
    rec["pr01_reason"] = "；".join(reasons)
    results[sku] = rec

# ---------- 价格带分档 ----------
def band_range(price, pressure):
    if price >= 100:      # 大件
        lo, hi = 0.08, 0.12
    elif price >= 30:     # 中件
        lo, hi = 0.10, 0.15
    else:                 # 轻小件
        lo, hi = 0.15, 0.20
    if pressure:
        hi += 0.05        # 库存压力上浮5pp
    return lo, hi

def run(initial_policy):
    """initial_policy: 函数(rec)->初始直降率"""
    out = {}
    for sku in order:
        rec = dict(results[sku])
        if not rec["pr01_pass"]:
            rec["status"] = "PR-01剔除"
            out[sku] = rec
            continue
        pressure = rec["aged"] >= 0.30
        rec["pressure"] = pressure
        lo, hi = band_range(rec["price"], pressure)
        rec["band_lo"], rec["band_hi"] = lo, hi
        d0 = initial_policy(rec, lo, hi)
        rec["init_disc"] = d0
        floor = FLOOR[rec["cat"]]
        rec["floor"] = floor
        # PR-04 逐1pp降档
        dcur = d0
        chosen = None
        trace = []
        while dcur >= lo - 1e-9:
            promo = r2(rec["price"] * (1 - dcur))
            m = margin(promo, rec["comm"], rec["fulfill"], rec["cost"])
            trace.append((round(dcur, 4), promo, m))
            if m >= floor - 1e-12:
                chosen = (round(dcur, 4), promo, m)
                break
            dcur = round(dcur - 0.01, 4)
        if chosen is None:
            # 档底仍不满足
            promo_bottom = r2(rec["price"] * (1 - lo))
            mb = margin(promo_bottom, rec["comm"], rec["fulfill"], rec["cost"])
            rec["status"] = "PR-04剔除"
            rec["exec_disc"] = lo
            rec["promo"] = promo_bottom
            rec["net_margin"] = mb
            rec["pr04_reason"] = f"档底直降{lo:.0%}净毛利率{mb:.2%}仍<品类底线{floor:.0%}"
        else:
            rec["status"] = "入选"
            rec["exec_disc"], rec["promo"], rec["net_margin"] = chosen
        rec["trace"] = trace
        # 单件净利
        if "promo" in rec:
            rec["unit_profit"] = net_profit(rec["promo"], rec["comm"], rec["fulfill"], rec["cost"])
        # ---- PR-06 划线价 ----
        thr = r2(rec["low30"] * 1.05)
        if thr > rec["price"]:
            rec["strike"] = r2(rec["price"])
            rec["strike_restricted"] = True
        else:
            rec["strike"] = r2(max(rec["price"], thr))
            rec["strike_restricted"] = False
        rec["low_x105"] = thr
        # ---- PR-09 销量 ----
        base = rec["daily"] * DAYS
        fc = base * rec["mult"]
        inc = fc - base
        rec["base_qty"] = base
        rec["fc_qty"] = fc
        rec["inc_qty"] = inc
        if rec["status"] == "入选":
            rec["gmv"] = rec["promo"] * fc
            rec["giveaway"] = (rec["price"] - rec["promo"]) * fc
            rec["inc_profit"] = inc * rec["unit_profit"]
            # ---- PR-08 TikTok 23% ----
            if rec["kol"]:
                mtt = margin(rec["promo"], 0.23, rec["fulfill"], rec["cost"])
                rec["tt_margin"] = mtt
                rec["tt_pass"] = mtt >= floor - 1e-12
            # ---- PR-07 审批 ----
            if pressure:
                rec["approve"] = "定价总监审批+商品总监会签"
            elif rec["exec_disc"] <= 0.12 + 1e-9:
                rec["approve"] = "品类经理审批"
            elif rec["exec_disc"] <= 0.18 + 1e-9:
                rec["approve"] = "商品总监审批"
            else:
                rec["approve"] = "定价总监审批+商品总监会签"
        out[sku] = rec
    return out

def summarize(out, tag):
    sel = [r for r in out.values() if r["status"] == "入选"]
    gmv = sum(r["gmv"] for r in sel)
    incq = sum(r["inc_qty"] for r in sel)
    incp = sum(r["inc_profit"] for r in sel)
    give = sum(r["giveaway"] for r in sel)
    print(f"\n===== 策略 {tag} | 入选{len(sel)}个 =====")
    for r in sel:
        print(f"{r['sku']:9} {r['cat']:4} 带{'压力' if r.get('pressure') else '常规':2} "
              f"初始{r['init_disc']:.0%} 执行{r['exec_disc']:.0%} 促销价{r['promo']:7.2f} "
              f"净毛利率{r['net_margin']:6.2%}(底{r['floor']:.0%}) 划线{r['strike']:7.2f}{'受限' if r['strike_restricted'] else '    '} "
              f"审批:{r['approve']}")
    for r in out.values():
        if r["status"] != "入选":
            print(f"{r['sku']:9} {r['status']} | {r.get('pr01_reason') or r.get('pr04_reason')}")
    print(f"GMV={gmv:,.2f} (目标95,000) | 增量销量={incq:,.2f} (目标1,300) | "
          f"增量净毛利={incp:,.2f} (目标14,000) | 让利总额={give:,.2f} (附件实测约14,475)")
    return dict(gmv=gmv, incq=incq, incp=incp, give=give, n=len(sel))

# 锚点校验
anchors = {"BB-1000": 179.10, "CM-90": 82.17, "NB-DB01": 8.22, "BF-150": 7.30}

# 策略A：大件10%、中件档顶15%(压力17%)、轻小件统一18%起
def policyA(rec, lo, hi):
    p = rec["price"]
    if p >= 100:
        return 0.10
    if p >= 30:
        return 0.17 if rec["aged"] >= 0.30 else 0.15
    return 0.18

# 策略B：轻小件流量款(高日均)取档顶20%，其余18%
def policyB(rec, lo, hi):
    p = rec["price"]
    if p >= 100:
        return 0.10
    if p >= 30:
        return 0.17 if rec["aged"] >= 0.30 else 0.15
    return 0.20  # 轻小件全部档顶起

if __name__ == "__main__":
    outA = run(policyA)
    sA = summarize(outA, "A: 轻小初始18%")
    print("锚点校验A:", {k: (outA[k]["promo"], outA[k]["promo"] == v) for k, v in anchors.items()})
    outB = run(policyB)
    sB = summarize(outB, "B: 轻小初始20%档顶")
    print("锚点校验B:", {k: (outB[k]["promo"], outB[k]["promo"] == v) for k, v in anchors.items()})
