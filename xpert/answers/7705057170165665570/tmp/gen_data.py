# -*- coding: utf-8 -*-
"""题 7705057170165665570 承运商管理工作流/计算承运商准时率 — 2025-10月度考核
世界观：棉朵BloomBaby 跨境母婴品牌，2025-10-01~10-31 双11前哨月度考核。
口径（附件03权威）：准时=签收状态=已签收 且 实际时效<=承诺时效；
考核件数=全部运单-不可抗力证明=是-买家责任=是-在途未结案；准时率=准时签收件数/考核件数（按件口径）。
与Q3题差异：考核周期=单月；运单量约850票；10月下旬叠加双11预热时效压力。
"""
import json, random
from datetime import date, timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

BASE = "/Users/pray/project/xpert/answers/7705057170165665570"
OUT = BASE + "/attachments"
TMP = BASE + "/tmp"
bold = Font(bold=True); hdr_fill = PatternFill("solid", fgColor="D9E1F2")

rng = random.Random(20251015)

TIERS = ["轻小件(≤0.5kg)", "中小件(0.5-2kg)", "中大件(2-10kg)", "大件(>10kg)"]
TKEY = ["轻小", "中小", "中大", "大件"]

def wchoice(pairs):
    r = rng.random(); acc = 0.0
    for (v, w) in pairs:
        acc += w
        if r <= acc: return v
    return pairs[-1][0]

# ---------- 线路定义：承诺时效(天)按重量段（与季度合同同一SLA体系） ----------
LANES = [
 dict(carrier="DHL Express", lane="欧洲快线", countries={"德国":52,"法国":34,"西班牙":21,"英国":21},
      promised={"轻小":3,"中小":4,"中大":5,"大件":6}, p=0.956,
      tier_adj={"中大":-0.008,"大件":-0.022}, fm_p=0.012, region="欧洲", eclass="express",
      tier_w=[("轻小",0.30),("中小",0.40),("中大",0.22),("大件",0.08)]),
 dict(carrier="DHL Express", lane="美国快线", countries={"美国":68},
      promised={"轻小":5,"中小":6,"中大":7,"大件":8}, p=0.926,
      tier_adj={"中大":-0.008,"大件":-0.020}, fm_p=0.015, region="北美", eclass="express",
      tier_w=[("轻小",0.30),("中小",0.40),("中大",0.22),("大件",0.08)]),
 dict(carrier="FedEx", lane="美国本土线", countries={"美国":102},
      promised={"轻小":4,"中小":5,"中大":6,"大件":7}, p=0.950,
      tier_adj={"中大":-0.006,"大件":-0.012}, fm_p=0.015, region="北美", eclass="express",
      tier_w=[("轻小",0.28),("中小",0.42),("中大",0.22),("大件",0.08)]),
 dict(carrier="FedEx", lane="加拿大墨西哥线", countries={"加拿大":21,"墨西哥":21},
      promised={"轻小":7,"中小":8,"中大":9,"大件":10}, p=0.908,
      tier_adj={"中大":-0.012,"大件":-0.030}, fm_p=0.023, region="拉美", eclass="mid",
      tier_w=[("轻小",0.32),("中小",0.40),("中大",0.20),("大件",0.08)]),
 dict(carrier="FedEx", lane="欧洲经济线", countries={"德国":17,"法国":13,"西班牙":7,"英国":6},
      promised={"轻小":9,"中小":10,"中大":11,"大件":12}, p=0.893,
      tier_adj={"中大":-0.015,"大件":-0.032}, fm_p=0.019, region="欧洲", eclass="mid",
      tier_w=[("轻小",0.34),("中小",0.40),("中大",0.19),("大件",0.07)]),
 dict(carrier="顺丰国际", lane="东南亚线", countries={"泰国":25,"越南":21,"新加坡":17,"马来西亚":13},
      promised={"轻小":5,"中小":6,"中大":7,"大件":8}, p=0.936,
      tier_adj={"中大":-0.010,"大件":-0.025}, fm_p=0.028, region="东南亚", eclass="express",
      tier_w=[("轻小",0.30),("中小",0.40),("中大",0.22),("大件",0.08)]),
 dict(carrier="顺丰国际", lane="美日线", countries={"美国":38,"日本":21},
      promised={"轻小":7,"中小":8,"中大":9,"大件":10}, p=0.916,
      tier_adj={"中大":-0.010,"大件":-0.025}, fm_p=0.019, region="东亚", eclass="express",
      tier_w=[("轻小",0.30),("中小",0.40),("中大",0.22),("大件",0.08)]),
 dict(carrier="顺丰国际", lane="欧洲线", countries={"德国":15,"法国":9,"西班牙":5,"英国":5},
      promised={"轻小":9,"中小":10,"中大":11,"大件":12}, p=0.900,
      tier_adj={"中大":-0.015,"大件":-0.030}, fm_p=0.014, region="欧洲", eclass="mid",
      tier_w=[("轻小",0.32),("中小",0.40),("中大",0.20),("大件",0.08)]),
 dict(carrier="燕文物流", lane="拉美专线", countries={"墨西哥":47,"巴西":38},
      promised={"轻小":16,"中小":18,"中大":20,"大件":23}, p=0.760,
      tier_adj={"中大":-0.025,"大件":-0.070}, fm_p=0.036, region="拉美", eclass="econ",
      tier_w=[("轻小",0.40),("中小",0.38),("中大",0.17),("大件",0.05)]),
 dict(carrier="燕文物流", lane="东南亚经济线", countries={"泰国":13,"越南":13,"印尼":8,"菲律宾":8},
      promised={"轻小":10,"中小":12,"中大":14,"大件":17}, p=0.876,
      tier_adj={"中大":-0.020,"大件":-0.045}, fm_p=0.027, region="东南亚", eclass="econ",
      tier_w=[("轻小",0.40),("中小",0.37),("中大",0.17),("大件",0.06)]),
 dict(carrier="燕文物流", lane="中东非专线", countries={"阿联酋":10,"沙特阿拉伯":9,"南非":7},
      promised={"轻小":18,"中小":20,"中大":23,"大件":26}, p=0.768,
      tier_adj={"中大":-0.025,"大件":-0.055}, fm_p=0.021, region="中东非", eclass="econ",
      tier_w=[("轻小",0.42),("中小",0.36),("中大",0.15),("大件",0.07)]),
 dict(carrier="云途物流", lane="美国小包线", countries={"美国":68},
      promised={"轻小":11,"中小":13,"中大":15,"大件":18}, p=0.903,
      tier_adj={"中大":-0.018,"大件":-0.042}, fm_p=0.015, region="北美", eclass="econ",
      tier_w=[("轻小",0.38),("中小",0.38),("中大",0.17),("大件",0.07)]),
 dict(carrier="云途物流", lane="欧洲小包线", countries={"德国":21,"法国":13,"西班牙":8,"英国":8},
      promised={"轻小":13,"中小":15,"中大":17,"大件":20}, p=0.860,
      tier_adj={"中大":-0.020,"大件":-0.045}, fm_p=0.014, region="欧洲", eclass="econ",
      tier_w=[("轻小",0.38),("中小",0.38),("中大",0.17),("大件",0.07)]),
 dict(carrier="云途物流", lane="澳新专线", countries={"澳大利亚":25,"新西兰":9},
      promised={"轻小":10,"中小":12,"中大":14,"大件":16}, p=0.896,
      tier_adj={"中大":-0.018,"大件":-0.040}, fm_p=0.019, region="澳新", eclass="econ",
      tier_w=[("轻小",0.38),("中小",0.38),("中大",0.17),("大件",0.07)]),
]

CCODE = {"DHL Express":"DHL","FedEx":"FDX","顺丰国际":"SF","燕文物流":"YW","云途物流":"YT"}
CARRIERS = ["DHL Express","FedEx","顺丰国际","燕文物流","云途物流"]

DELAY_REASONS = [
 ("末端派送延误",0.42,"末端派送商派送积压，签收延迟"),
 ("清关延误",0.20,"目的国海关查验/清关手续延误"),
 ("系统中转延误",0.14,"干线中转分拣延误，物流扫描信息缺失"),
 ("地址信息错误",0.09,"收件地址不完整或有误，派送失败后重试"),
 ("天气延误",0.08,"目的国极端天气影响末端派送（承运商未提供不可抗力证明）"),
 ("运力其他",0.07,"运力不足/派送范围调整导致延误"),
]
LOST_REASONS = [
 ("干线丢失",0.35,"国际干线段包裹丢失"),
 ("末端丢失",0.30,"末端派送环节包裹丢失"),
 ("海关扣留查验",0.20,"海关扣留查验后无法追回"),
 ("分拣错发",0.15,"分拣错发至错误地址无法追回"),
]
REFUSED_REASONS = [
 ("收件人拒收",0.45,"收件人拒收（买家原因未获确认，计入考核）"),
 ("超期未取退回",0.35,"超期未取自动退回（买家原因未确认，计入考核）"),
 ("地址无法派送",0.20,"末端地址无法派送，包裹退回"),
]
BUYER_REASONS = ["收件人明确拒收（买家原因，经客服确认为买家责任）",
                 "超期未取，买家确认放弃收货（买家责任）"]
FM_REASONS = {
 "欧洲":["洪水/罢工致清关与派送中断（承运商已出具不可抗力证明）",
         "目的国港口拥堵罢工（承运商已出具不可抗力证明）"],
 "北美":["飓风致航班停飞与末端派送中断（承运商已出具不可抗力证明）",
         "冬季风暴致干线延误（承运商已出具不可抗力证明）"],
 "拉美":["飓风/洪水致港口与航班中断（承运商已出具不可抗力证明）"],
 "东南亚":["台风致航班停飞（承运商已出具不可抗力证明）"],
 "东亚":["台风致航班停飞（承运商已出具不可抗力证明）"],
 "中东非":["港口拥堵罢工（承运商已出具不可抗力证明）"],
 "澳新":["洪水/极端天气致派送中断（承运商已出具不可抗力证明）"],
}
# 10月整体略低于Q3均值；10-20起双11预热带来末端与干线压力
MONTH_ADJ = {10: -0.004}
SURGE_ADJ = -0.016   # 10-20~10-31 预热期
SURGE_START = date(2025, 10, 20)
WAREHOUSES = ["杭州仓", "宁波保税仓"]

shipments = []
seq_by_carrier = {c: 0 for c in CARRIERS}
for lane in LANES:
    car, lname = lane["carrier"], lane["lane"]
    for country, cnt in lane["countries"].items():
        for _ in range(cnt):
            seq_by_carrier[car] += 1
            wid = f"{CCODE[car]}-{seq_by_carrier[car]:05d}"
            tk = wchoice(lane["tier_w"])
            tier = TIERS[TKEY.index(tk)]
            promised = lane["promised"][tk]
            d0 = date(2025, 10, 1) + timedelta(days=rng.randint(0, 30))
            fm = rng.random() < lane["fm_p"]
            buyer = (not fm) and rng.random() < 0.007
            transit = (not fm) and (not buyer) and rng.random() < 0.015
            adj = MONTH_ADJ[10] + (SURGE_ADJ if d0 >= SURGE_START else 0.0)
            p_eff = min(0.985, max(0.55, lane["p"] + lane["tier_adj"].get(tk, 0.0) + adj))
            row = dict(waybill=wid, carrier=car, lane=lname, country=country, tier=tier,
                       promised=promised, pickup=str(d0), wh=rng.choice(WAREHOUSES),
                       claim_amount=None)
            if fm:
                actual = promised + rng.randint(4, 12)
                row.update(sign=str(d0 + timedelta(days=actual)), actual=actual,
                           sign_status="已签收", ontime="否",
                           exc_type="延误", exc_reason=rng.choice(FM_REASONS[lane["region"]]),
                           fm_proof="是", buyer_resp="否", damage="否",
                           claim="不适用", eval_flag="不可抗力剔除")
            elif buyer:
                row.update(sign="", actual="", sign_status="拒收退回", ontime="否",
                           exc_type="拒收退回", exc_reason=rng.choice(BUYER_REASONS),
                           fm_proof="否", buyer_resp="是", damage="否",
                           claim="不适用", eval_flag="买家责任剔除")
            elif transit:
                row.update(sign="", actual="", sign_status="在途未结案", ontime="不适用",
                           exc_type="在途未结案", exc_reason="10月末仍在干线/末端运输，未完成签收结案",
                           fm_proof="否", buyer_resp="否", damage="否",
                           claim="不适用", eval_flag="在途观察")
            else:
                if rng.random() < p_eff:
                    actual = max(1, promised - rng.randint(0, 2))
                    dmg = "是" if rng.random() < 0.012 else "否"
                    if dmg == "是":
                        row.update(sign=str(d0 + timedelta(days=actual)), actual=actual,
                                   sign_status="已签收", ontime="是",
                                   exc_type="破损", exc_reason="运输途中挤压/包装破损，货损已签收",
                                   fm_proof="否", buyer_resp="否", damage="是",
                                   claim=rng.choice(["赔付中","已赔付","协商中"]),
                                   eval_flag="考核-准时")
                    else:
                        row.update(sign=str(d0 + timedelta(days=actual)), actual=actual,
                                   sign_status="已签收", ontime="是",
                                   exc_type="无异常", exc_reason="—",
                                   fm_proof="否", buyer_resp="否", damage="否",
                                   claim="不适用", eval_flag="考核-准时")
                else:
                    u = rng.random()
                    if u < 0.70:
                        extra = rng.randint(1, 9) if lane["eclass"] != "econ" else rng.randint(1, 11)
                        actual = promised + extra
                        r = rng.random(); acc = 0.0; chosen = DELAY_REASONS[-1]
                        for it in DELAY_REASONS:
                            acc += it[1]
                            if r <= acc: chosen = it; break
                        cat, _w2, desc = chosen
                        reason = f"{cat}｜{desc}"
                        dmg = "是" if rng.random() < 0.02 else "否"
                        row.update(sign=str(d0 + timedelta(days=actual)), actual=actual,
                                   sign_status="已签收", ontime="否",
                                   exc_type="延误", exc_reason=reason,
                                   fm_proof="否", buyer_resp="否", damage=dmg,
                                   claim=(rng.choice(["赔付中","已赔付"]) if dmg=="是" else "不适用"),
                                   eval_flag="考核-不准时")
                    elif u < 0.85:
                        r = rng.random(); acc = 0.0; chosen = LOST_REASONS[-1]
                        for it in LOST_REASONS:
                            acc += it[1]
                            if r <= acc: chosen = it; break
                        cat, desc = chosen[0], chosen[2]
                        reason = f"{cat}｜{desc}"
                        goods = round(rng.uniform(25, 180), 2)
                        freight = round(rng.uniform(6, 30), 2)
                        row.update(sign="", actual="", sign_status="丢失未签收", ontime="否",
                                   exc_type="丢失", exc_reason=reason,
                                   fm_proof="否", buyer_resp="否", damage="否",
                                   claim=rng.choice(["赔付中","已赔付"]),
                                   claim_amount=round(goods + freight, 2),
                                   eval_flag="考核-不准时")
                    else:
                        r = rng.random(); acc = 0.0; chosen = REFUSED_REASONS[-1]
                        for it in REFUSED_REASONS:
                            acc += it[1]
                            if r <= acc: chosen = it; break
                        cat, desc = chosen[0], chosen[2]
                        reason = f"{cat}｜{desc}"
                        row.update(sign="", actual="", sign_status="拒收退回", ontime="否",
                                   exc_type="拒收退回", exc_reason=reason,
                                   fm_proof="否", buyer_resp="否", damage="否",
                                   claim="不适用",
                                   eval_flag="考核-不准时")
            shipments.append(row)

# ---------- 赔付金额 ----------
for r in shipments:
    if r["exc_type"] == "丢失":
        r["claim_amt"] = r.get("claim_amount") or round(rng.uniform(30, 210), 2)
    elif r["damage"] == "是":
        goods = round(rng.uniform(15, 120), 2)
        r["claim_amt"] = round(goods * rng.uniform(0.3, 0.7), 2)
    else:
        r["claim_amt"] = 0.0

# ---------- 核算 ----------
def agg(rows):
    total = len(rows)
    assessed = [r for r in rows if r["eval_flag"] in ("考核-准时", "考核-不准时")]
    ontime = [r for r in assessed if r["ontime"] == "是"]
    n = len(assessed); o = len(ontime)
    return dict(total=total, assessed=n, ontime=o,
                rate=round(o / n * 100, 2) if n else None)

stats = {}
for car in CARRIERS:
    rows = [r for r in shipments if r["carrier"] == car]
    stats[car] = agg(rows)
    stats[car]["lanes"] = {}
    for lane in LANES:
        if lane["carrier"] != car: continue
        lrows = [r for r in rows if r["lane"] == lane["lane"]]
        stats[car]["lanes"][lane["lane"]] = agg(lrows)
    stats[car]["tiers"] = {}
    for t in TIERS:
        trows = [r for r in rows if r["tier"] == t]
        stats[car]["tiers"][t] = agg(trows)

stats["_all"] = agg(shipments)
reason_stat = {}
for r in shipments:
    if r["eval_flag"] == "考核-不准时":
        if r["exc_type"] in ("延误", "丢失", "拒收退回"):
            key = r["exc_reason"].split("｜")[0]
        elif r["exc_type"] == "破损":
            key = "破损"
        else:
            key = r["exc_type"]
        reason_stat[key] = reason_stat.get(key, 0) + 1
stats["_reasons"] = reason_stat
stats["_exclude"] = {
    "fm": sum(1 for r in shipments if r["eval_flag"]=="不可抗力剔除"),
    "buyer": sum(1 for r in shipments if r["eval_flag"]=="买家责任剔除"),
    "transit": sum(1 for r in shipments if r["eval_flag"]=="在途观察"),
}
total_claim = round(sum(r["claim_amt"] for r in shipments), 2)
claim_n = sum(1 for r in shipments if r["claim_amt"] > 0)
stats["_claim_total"] = total_claim; stats["_claim_n"] = claim_n
stats["_claim_by_carrier"] = {}
for car in CARRIERS:
    s = round(sum(r["claim_amt"] for r in shipments if r["carrier"]==car), 2)
    stats["_claim_by_carrier"][car] = s
stats["_by_month"] = {}
for wk in ((1,10),(11,20),(21,31)):
    rows = [r for r in shipments if wk[0] <= int(r["pickup"][8:10]) <= wk[1] and r["eval_flag"].startswith("考核")]
    stats["_by_month"][f"{wk[0]:02d}-{wk[1]:02d}"] = agg(rows)
stats["_lost"] = sum(1 for r in shipments if r["sign_status"]=="丢失未签收")
stats["_damage"] = sum(1 for r in shipments if r["damage"]=="是")
stats["_refused"] = sum(1 for r in shipments if r["sign_status"]=="拒收退回")

json.dump(stats, open(f"{TMP}/oct-carrier-derived.json","w"), ensure_ascii=False, indent=1)
json.dump(shipments, open(f"{TMP}/oct-carrier-shipments.json","w"), ensure_ascii=False)

# ---------- 打印核算结果 ----------
print(f"总运单 {stats['_all']['total']}  考核件 {stats['_all']['assessed']}  准时 {stats['_all']['ontime']}  综合准时率 {stats['_all']['rate']}%")
print(f"剔除：不可抗力{stats['_exclude']['fm']} 买家责任{stats['_exclude']['buyer']} 在途{stats['_exclude']['transit']}")
print(f"丢失{stats['_lost']} 破损{stats['_damage']} 拒收退回{stats['_refused']} 索赔合计{stats['_claim_total']}USD({stats['_claim_n']}票)")
print()
for car in sorted(CARRIERS, key=lambda c: -stats[c]["rate"]):
    s = stats[car]
    print(f"{car:8s} 考核{s['assessed']:4d} 准时{s['ontime']:4d} 准时率{s['rate']:6.2f}%  索赔{stats['_claim_by_carrier'][car]:>8}")
    for ln, ls in s["lanes"].items():
        print(f"    {ln:12s} {ls['assessed']:4d}件 {ls['rate']:6.2f}%")
print("\n归因(考核不准时):")
for k,v in sorted(stats["_reasons"].items(), key=lambda x:-x[1]): print(f"  {k}: {v}")
print("\n分段:", {k: v['rate'] for k,v in stats["_by_month"].items()})

# ---------- 附件01 合同与服务等级（2025-10月度考核适用） ----------
wb = Workbook(); ws = wb.active; ws.title = "服务等级承诺"
ws.append(["棉朵BloomBaby · 承运商合同服务等级承诺表（2025-10月度考核期 2025-10-01~10-31，双11前哨监控期适用）"])
ws.append(["承运商","线路/服务产品","目的国/区域","重量段","承诺时效(天)","计时口径","合同条款编号"])
for c in ws[2]: c.font=bold; c.fill=hdr_fill
clause_n = 0
for lane in LANES:
    clause_n += 1
    for tk in TKEY:
        ws.append([lane["carrier"], f"{lane['lane']}（{lane['carrier']}专线产品）",
                   "/".join(lane["countries"].keys()), TIERS[TKEY.index(tk)],
                   lane["promised"][tk], "承运商揽收次日起算，自然日，签收为准", f"SLA-{clause_n:02d}"])
ws.append([])
ws.append(["口径说明","承诺时效=附件02'承诺时效(天)'列的唯一权威来源；按件计时，自然日；签收日期以承运商末端扫描为准；拼箱/多件货已按件拆分；月度考核与季度考核共用同一SLA承诺矩阵"])

ws = wb.create_sheet("考核与处罚条款")
ws.append(["棉朵BloomBaby · 承运商月度绩效考核与处罚条款（2025-10双11前哨月度适用）"])
ws.append(["条款编号","条款类别","条款内容"])
for c in ws[2]: c.font=bold; c.fill=hdr_fill
for r in [
 ["KPI-01","考核周期","双11前哨期按自然月考核；2025-10考核期=2025-10-01至2025-10-31揽收运单；数据以承运商回传与我方OMS签收记录比对为准；月度结果作为Q4季度考核的月度监控输入"],
 ["KPI-02","核心指标","月度综合准时率=准时签收件数/考核件数（口径详见附件03）；同步统计延误/丢失/破损/拒收退回件数"],
 ["KPI-03","等级判定","综合准时率≥95%为'优秀'（服务费折让5%奖励）；92%≤x<95%为'合格'；88%≤x<92%为'观察整改'（须提交书面整改计划，服务费折让2%）；x<88%为'降级'（服务费折让8%，启动货量削减评估，最多削减30%）"],
 ["KPI-04","线路红线","单一线路月度准时率<85%且当月件数>150票：该线路触发专项整改；<80%：我方有权直接调整该线路货量分配，不再适用KPI-03综合等级"],
 ["KPI-05","连续降级","连续两个月度综合准时率<85%（或连续两个季度<85%）：启动解约评估程序，进入备选承运商切换流程"],
 ["KPI-06","整改时限","'观察整改'等级承运商须在考核结果发布后10个工作日内提交整改计划；'降级'等级须在5个工作日内提交"],
 ["KPI-07","双11衔接","月度'降级'承运商在双11大促期（11-08~11-21）货量上限冻结在10月实际货量的90%，直至整改验收合格"],
]: ws.append(r)
ws2 = wb.create_sheet("赔付条款")
ws2.append(["棉朵BloomBaby · 承运商赔付条款（2025-10月度考核适用）"])
ws2.append(["条款编号","赔付情形","赔付标准","索赔时限"])
for c in ws2[2]: c.font=bold; c.fill=hdr_fill
for r in [
 ["PAY-01","运单丢失","按申报货值全额赔付+往返运费；申报货值以订单实付为准，封顶200USD/票"],
 ["PAY-02","运输破损","按申报货值赔付，封顶500USD/票；需提供开箱视频或第三方鉴定"],
 ["PAY-03","延误补偿","实际时效超承诺时效3天以上：按该票运费10%补偿，封顶运费50%；本条款与KPI等级罚则并行不悖"],
 ["PAY-04","拒收退回","收件人拒收且非承运商责任：不予赔付运费；地址错误导致退回的按实际产生费用赔付"],
 ["PAY-05","索赔流程","索赔须在签收/确认丢失后30日内提交，承运商应在15个工作日内答复"],
]: ws2.append(r)
ws3 = wb.create_sheet("不可抗力条款")
ws3.append(["棉朵BloomBaby · 不可抗力与考核豁免条款（2025-10月度考核适用）"])
ws3.append(["条款编号","条款内容"])
for c in ws3[2]: c.font=bold; c.fill=hdr_fill
for r in [
 ["FM-01","豁免情形","台风、飓风、洪水、暴雪、罢工、海关扣留（非托运人资料问题）等不可抗力事件，经承运商出具书面证明，可豁免本期准时率考核"],
 ["FM-02","证明要求","承运商须在事件发生后10个工作日内提交不可抗力证明（航班停飞通告/港口公告/海关文件）；仅口头说明不予采信"],
 ["FM-03","部分豁免","同一事件仅影响部分运单的，仅豁免受影响运单；承运商须逐票举证"],
 ["FM-04","天气延误","目的国天气延误但承运商未出具FM-01证明的，仍计入考核分母判定为不准时"],
]: ws3.append(r)
wb.save(f"{OUT}/附件01_承运商合同与服务等级承诺.xlsx")

# ---------- 附件02 10月运单明细 ----------
wb = Workbook(); ws = wb.active; ws.title = "10月运单明细"
ws.append(["棉朵BloomBaby · 2025-10跨境运单明细（国际干线+末端派送，按件粒度，共%d票）" % len(shipments)])
ws.append(["运单号","承运商","线路/服务产品","目的国","重量段","承诺时效(天)","揽收日期","签收日期",
           "实际时效(天)","签收状态","时效是否达成","异常类型","异常原因","不可抗力证明","买家责任",
           "货损标记","赔付状态","始发仓"])
for c in ws[2]: c.font=bold; c.fill=hdr_fill
for r in shipments:
    ws.append([r["waybill"], r["carrier"], f"{r['lane']}（{r['carrier']}专线产品）", r["country"], r["tier"],
               r["promised"], r["pickup"], r["sign"], r["actual"], r["sign_status"], r["ontime"],
               r["exc_type"], r["exc_reason"], r["fm_proof"], r["buyer_resp"], r["damage"], r["claim"], r["wh"]])
ws.append([])
ws.append(["口径说明","本表为运单级原始回传数据；'时效是否达成'仅按签收状态=已签收且实际时效<=承诺时效判定，不含考核剔除；考核归属与剔除规则见附件03；多件货物已按件拆分（件数=1），按件口径与按票口径一致"])
wb.save(f"{OUT}/附件02_2025-10跨境运单明细.xlsx")

# ---------- 附件03 口径定义 ----------
wb = Workbook(); ws = wb.active; ws.title = "准时率口径定义"
ws.append(["棉朵BloomBaby · 承运商准时率口径定义与计算规则（2025-10月度考核适用，V2.1）"])
ws.append(["项目","定义/规则"])
for c in ws[2]: c.font=bold; c.fill=hdr_fill
ex = stats["FedEx"]["lanes"].get("美国本土线", {"assessed":0,"ontime":0,"rate":0})
for r in [
 ["考核周期","2025-10-01至2025-10-31揽收的全部跨境运单（国际干线+末端派送）；数据源=附件02运单明细"],
 ["准时判定","单票运单'时效是否达成=是'：签收状态=已签收 且 实际时效(天)<=承诺时效(天)；承诺时效以附件01服务等级承诺表为准"],
 ["考核件数","=导出运单总数 - 不可抗力证明=是 - 买家责任=是 - 在途未结案；三类剔除项须逐票满足对应标记，不得按承运商整体豁免"],
 ["准时率公式","准时率=准时签收件数/考核件数×100%，保留两位小数；分子=考核件中时效是否达成=是的运单数"],
 ["分母边界","丢失未签收、拒收退回（买家责任=否）计入考核件数且计为不准时；破损件若按时签收仍计入准时（破损属质量指标，见附件04单列）"],
 ["口径维度","主口径=按件（每票=1件）；因附件02已按件拆分，与按票口径结果一致；分段维度=承运商/线路/目的国/重量段"],
 ["异常归因","考核不准时件按异常原因首词归类：末端派送延误/清关延误/系统中转延误/地址信息错误/天气延误/运力其他/干线丢失/末端丢失/海关扣留查验/分拣错发/收件人拒收/超期未取退回/地址无法派送/破损"],
 ["剔除项披露","不可抗力剔除、买家责任剔除、在途观察三类运单须单独列示数量，不得计入准时率分子分母"],
 ["数据噪声","个别运单签收扫描滞后（签收状态暂记'在途未结案'）按在途观察处理；承运商口头声称的不可抗力但无书面证明（FM-02）不予豁免；10月下旬双11预热件的延误不属于不可抗力，照常计入考核"],
 ["等级判定","等级阈值与罚则以附件01'考核与处罚条款'sheet KPI-01~07为准；线路红线适用KPI-04；双11货量冻结适用KPI-07"],
]: ws.append(r)
ws2 = wb.create_sheet("计算示例")
ws2.append(["计算示例（以FedEx美国本土线为例）","数值"])
for c in ws2[1]: c.font=bold; c.fill=hdr_fill
ws2.append(["FedEx美国本土线：考核件数", ex["assessed"]])
ws2.append(["FedEx美国本土线：准时签收件数", ex["ontime"]])
ws2.append(["FedEx美国本土线：准时率", f"{ex['ontime']}/{ex['assessed']}={ex['rate']}%" if ex['assessed'] else "—"])
ws2.append(["分段口径说明","线路/目的国/重量段准时率算法与综合口径完全相同，仅改变分组维度"])
wb.save(f"{OUT}/附件03_准时率口径定义与计算规则.xlsx")

# ---------- 附件04 异常件明细与索赔台账 ----------
wb = Workbook(); ws = wb.active; ws.title = "异常件明细"
abn = [r for r in shipments if r["exc_type"] != "无异常" or r["damage"] == "是"]
ws.append(["棉朵BloomBaby · 2025-10承运商异常件明细与索赔台账（共%d票）" % len(abn)])
ws.append(["异常工单号","运单号","承运商","线路","目的国","签收状态","异常类型","归因分类","异常原因",
           "不可抗力证明","买家责任","承运商责任判定","赔付金额(USD)","索赔状态"])
for c in ws[2]: c.font=bold; c.fill=hdr_fill
def attr(r):
    if r["eval_flag"]=="不可抗力剔除": return "不可抗力事件"
    if r["eval_flag"]=="买家责任剔除": return "买家责任"
    if r["eval_flag"]=="在途观察": return "在途未结案"
    if r["exc_type"] in ("延误","丢失","拒收退回"): return r["exc_reason"].split("｜")[0]
    if r["exc_type"]=="破损": return "运输破损"
    return r["exc_type"]
for i, r in enumerate(abn, 1):
    amt = r["claim_amt"]
    resp = "否（不可抗力）" if r["eval_flag"]=="不可抗力剔除" else \
           "否（买家责任）" if r["eval_flag"]=="买家责任剔除" else \
           "待确认" if r["eval_flag"]=="在途观察" else "是"
    cstatus = "不适用" if amt==0 else r["claim"]
    ws.append([f"EX-202510-{i:04d}", r["waybill"], r["carrier"], r["lane"], r["country"],
               r["sign_status"], r["exc_type"], attr(r), r["exc_reason"],
               r["fm_proof"], r["buyer_resp"], resp,
               round(amt,2) if amt>0 else "—", cstatus])
ws.append([])
ws.append(["口径说明","本表覆盖附件02中全部异常运单（含考核不准时、不可抗力事件、买家责任、在途未结案及按时签收但货损票）；归因分类与附件03口径一致；赔付金额按附件01 PAY-01~02测算，索赔状态以承运商回函为准；考核归属（计入/剔除）须按附件03口径对照'不可抗力证明''买家责任''签收状态'字段判定"])
wb.save(f"{OUT}/附件04_2025-10异常件明细与索赔台账.xlsx")

print("\n异常件明细行数:", len(abn))
print("saved attachments + derived")
