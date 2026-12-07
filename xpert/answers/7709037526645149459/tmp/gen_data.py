#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037526645149459 设计商品促销机制：生成5份附件 + deliverable + stats.json
# 数据模型：16候选SKU -> 准入(PR-01) -> 直降定档(PR-02) -> 毛利校验(PR-03/04)
#           -> 价格配置(PR-06划线价) -> 叠加核验(PR-05/08) -> 增量评估(PR-09)
import json, os, sys
from decimal import Decimal, ROUND_HALF_UP
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
import openpyxl
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

BASE = "/Users/pray/project/xpert/answers/7709037526645149459"
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
D = lambda x: Decimal(str(x))
Q = Decimal("0.01")
def r2(x): return D(x).quantize(Q, rounding=ROUND_HALF_UP)

# ============================================================
# SKU 主数据（16 候选）
# tuple: sku,name,cat,life,price,cost,fulfill,comm,min30,
#        stock,weekly,daily28,lift,aged180,tt,band
# cat: 出行/消耗品/喂养/家居/玩具/洗护 ; life: 成长期/成熟期/季节性
# tt = 达人带货候选(Y/N)，与 TT_CAND 一致
SKU = [
 ("BB-1000","轻便婴儿车",        "出行", "成长期",199,  86,  22, 0.15, 189.05, 520,  45,  6.5, 2.2, 0.06, "Y","大件"),
 ("CS-200", "提篮式安全座椅",    "出行", "成长期",139,  58,  14, 0.15, 132.05, 380,  28,  4.2, 2.0, 0.04, "Y","大件"),
 ("MB-300", "新生儿提篮",        "出行", "成长期",119,  45,  13, 0.15, 113.05, 350,  39,  5.8, 2.4, 0.16, "Y","大件"),
 ("NB-DB01","纸尿裤日用NB",      "消耗品","成熟期", 9.9, 3.2, 2.5, 0.08,   9.40,1450, 100, 14.5, 1.9, 0.09, "N","轻小件"),
 ("NB-DB02","纸尿裤夜用NB+",     "消耗品","成熟期",11.9, 3.8, 2.6, 0.08,  11.30, 980,  76, 11.0, 1.8, 0.17, "N","轻小件"),
 ("NB-Pull","拉拉裤NB",         "消耗品","成熟期",12.9, 4.1, 2.7, 0.08,  12.25, 760,  60,  8.8, 1.8, 0.14, "N","轻小件"),
 ("FW-80",  "婴儿湿巾80抽",      "消耗品","成熟期", 4.9, 1.1, 2.8, 0.08,   4.65,3200, 160, 22.8, 2.0, 0.11, "N","轻小件"),
 ("BF-150", "防胀气奶瓶150ml",   "喂养",  "成长期", 8.9, 2.4, 2.0, 0.08,   8.45,1150,  84, 12.0, 2.1, 0.05, "Y","轻小件"),
 ("BF-250", "防胀气奶瓶250ml",   "喂养",  "成长期", 9.9, 2.8, 2.1, 0.08,   9.40, 890,  66,  9.5, 2.0, 0.06, "Y","轻小件"),
 ("FM-02",  "辅食料理机",        "喂养",  "成长期", 69,  24,  8,  0.15,  65.55,  20,  18,  2.6, 1.7, 0.22, "N","中件"),
 ("BS-4P",  "婴儿床品4件套",     "家居",  "成熟期",39.9, 11, 4.5, 0.15,  37.90, 520,  33,  4.8, 2.0, 0.12, "Y","中件"),
 ("CM-90",  "护脊婴儿床垫90×190","家居",  "成长期", 99,  38, 12, 0.15,  94.05, 260,  17,  2.5, 1.8, 0.31, "Y","中件"),
 ("TK-100", "早教积木100pcs",    "玩具",  "成熟期",24.9, 6.5, 3.5, 0.15,  23.80, 430,  28,  4.1, 2.3, 0.19, "Y","轻小件"),
 ("SW-60",  "婴儿感统球60cm",    "玩具",  "成熟期",19.9, 4.8, 2.4, 0.15,  18.90, 390,  32,  4.6, 2.1, 0.24, "N","轻小件"),
 ("SW-01",  "防惊跳睡袋",        "玩具",  "季节性",27.9, 7.8, 3.2, 0.15,  26.45, 410,  24,  3.4, 1.6, 0.52, "N","轻小件"),
 ("CM-50",  "护臀膏50ml",        "洗护",  "成熟期", 7.9, 1.6, 2.3, 0.08,   7.60, 980,  73, 10.5, 2.0, 0.13, "N","轻小件"),
]
# tuple index: 0sku 1name 2cat 3life 4price 5cost 6fulfill 7comm 8min30
#              9stock 10weekly 11daily28 12lift 13aged180 14tt 15band
TT_CAND = {"BB-1000","CS-200","MB-300","CM-90","BS-4P","TK-100","BF-150","BF-250"}  # 8个达人候选

FLOOR = {"出行":D("0.18"),"消耗品":D("0.22"),"喂养":D("0.18"),"家居":D("0.15"),"玩具":D("0.18"),"洗护":D("0.18")}
# PR-02 建议初始直降率（流量款取档顶，其余取档中/档底）
DISC_INIT = {"BB-1000":D("0.10"),"CS-200":D("0.10"),"MB-300":D("0.12"),
 "NB-DB01":D("0.20"),"NB-DB02":D("0.16"),"NB-Pull":D("0.16"),"FW-80":D("0.20"),
 "BF-150":D("0.18"),"BF-250":D("0.18"),"CM-50":D("0.20"),
 "BS-4P":D("0.15"),"CM-90":D("0.17"),"TK-100":D("0.18"),"SW-60":D("0.18")}
BAND_RANGE = {"大件":(D("0.08"),D("0.12")),"中件":(D("0.10"),D("0.15")),"轻小件":(D("0.15"),D("0.20"))}
PRESSURE_UPLIFT = D("0.05")   # 库存压力上浮 pp（库龄>180天占比≥30%）
TT_COMM = D("0.23")           # TikTok口径: 平台8%+达人15%

# ============================================================
# 计算引擎
# ============================================================
def calc(row, disc):
    price,cost,fulfill,comm = D(row[4]),D(row[5]),D(row[6]),D(row[7])
    p = r2(price*(D(1)-disc))
    comm_amt = p*comm
    net = p - comm_amt - fulfill - cost
    rate = net/p if p>0 else D(0)
    return dict(sku=row[0],name=row[1],cat=row[2],life=row[3],price=price,cost=cost,
                fulfill=fulfill,comm=comm,min30=D(row[8]),stock=row[9],weekly=row[10],
                daily28=D(row[11]),lift=D(row[12]),aged180=D(row[13]),tt=row[14],band=row[15],
                promo=p,comm_amt=comm_amt,net=net,rate=rate,disc=disc)

def tt_rate(c):
    net = c['promo']*(D(1)-TT_COMM) - c['fulfill'] - c['cost']
    return net/c['promo']

results=[]; excluded=[]
for row in SKU:
    sku=row[0]
    # ---------- PR-01 准入 ----------
    fail=[]
    if D(row[13])>=D("0.40"): fail.append(f"库龄>180天占比{float(D(row[13]))*100:.0f}%≥40%")
    if row[9] < row[10]*2: fail.append(f"可售库存{row[9]}件<周均{row[10]}件×2")
    if row[8] is None: fail.append("近30天无成交记录")
    if fail:
        excluded.append((row,fail)); continue
    # ---------- PR-02/04 定档+毛利校验 ----------
    floor = FLOOR[row[2]]
    lo,hi = BAND_RANGE[row[15]]
    if D(row[13])>=D("0.30"): hi = hi + PRESSURE_UPLIFT
    disc = DISC_INIT[sku]
    c = calc(row, disc)
    steps=[]
    # 降档: 每次-1pp直至满足底线或触档底
    while c['rate'] < floor and disc > lo:
        disc = disc - D("0.01")
        steps.append(str(disc))
        c = calc(row, disc)
    if c['rate'] < floor:
        excluded.append((row,[f"净毛利率{float(c['rate'])*100:.1f}%低于品类底线{float(floor)*100:.0f}%（降至档底{float(lo)*100:.0f}%仍不达标）"]))
        continue
    c['steps_down']=steps; c['floor']=floor; c['band_lo']=lo; c['band_hi']=hi
    # ---------- PR-06 划线价 ----------
    strike = max(c['price'], c['min30']*D("1.05"))
    c['strike']=r2(strike); c['strike_limited']= strike > c['price']
    # ---------- 会员价 ----------
    c['member']=r2(c['price']*D("0.95"))
    # ---------- PR-08 达人渠道 ----------
    c['tt_cand'] = sku in TT_CAND
    c['tt_rate'] = tt_rate(c) if c['tt_cand'] else None
    c['tt_pass'] = (c['tt_rate']>=floor) if c['tt_cand'] else None
    # ---------- PR-09 增量评估 ----------
    c['base_units']=c['daily28']*D(14)
    c['pred_units']=c['base_units']*c['lift']
    c['incr_units']=c['pred_units']-c['base_units']
    c['promo_gmv']=c['pred_units']*c['promo']
    c['incr_gmv']=c['incr_units']*c['promo']
    c['incr_net']=c['incr_units']*c['net']
    results.append(c)

# 汇总
tot_incr_units=sum(c['incr_units'] for c in results)
tot_incr_net=sum(c['incr_net'] for c in results)
tot_promo_gmv=sum(c['promo_gmv'] for c in results)
tot_base_gmv=sum(c['base_units']*c['promo'] for c in results)
tot_disc_cost=sum((c['price']-c['promo'])*c['pred_units'] for c in results)
tot_incr_units_r=r2(tot_incr_units); tot_incr_net_r=r2(tot_incr_net); tot_promo_gmv_r=r2(tot_promo_gmv)

stats=dict(
 n_pool=len(SKU), n_pass=len(results),
 excluded=[(r[0],f) for r,f in excluded],
 promo_skus=[c['sku'] for c in results],
 discs={c['sku']:str(c['disc']) for c in results},
 disc_steps={c['sku']:c['steps_down'] for c in results if c['steps_down']},
 per_sku={c['sku']:dict(promo=str(c['promo']),rate=f"{float(c['rate'])*100:.2f}%",net=str(c['net']),
    strike=str(c['strike']),strike_limited=c['strike_limited'],member=str(c['member']),
    tt=(f"{float(c['tt_rate'])*100:.2f}%" if c['tt_rate'] is not None else None),
    tt_pass=c['tt_pass'],incr_units=str(r2(c['incr_units'])),
    incr_net=str(r2(c['incr_net'])),promo_gmv=str(r2(c['promo_gmv']))) for c in results},
 tot_incr_units=str(tot_incr_units_r), tot_incr_net=str(tot_incr_net_r),
 tot_promo_gmv=str(tot_promo_gmv_r), tot_base_gmv=str(r2(tot_base_gmv)),
 tot_disc_cost=str(r2(tot_disc_cost)),
)
json.dump(stats,open(os.path.join(TMP,"stats.json"),"w"),ensure_ascii=False,indent=1)
print(json.dumps(stats,ensure_ascii=False,indent=1))

# ============================================================
# 写附件
# ============================================================
by_sku = {r[0]: r for r in SKU}
res_by_sku = {c['sku']: c for c in results}

# ---------- 附件01 双11促销目标与候选SKU池 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="促销目标"
write_title(ws,"棉朵BloomBaby · 双11大促促销机制设计——促销目标（2025-11-01立项）",4)
ws.append(["项目","内容","口径/备注",""]); style_header(ws,2,4)
for a,b,c_ in [
 ("促销档期","2025-11-08 ~ 2025-11-21（14天）","预热期2025-10-20起，本方案只覆盖正式期"),
 ("目标① 促销GMV","≥ $95,000","13个入选SKU预测口径，见PR-09"),
 ("目标② 增量销量","≥ 1,300 件","增量=预测销量−基准销量"),
 ("目标③ 增量净毛利","≥ $14,000","Amazon US口径单件净利×增量销量"),
 ("预算约束","直降率受PR-02分档约束；让利总额=Σ(售价−促销价)×预测销量，实测约$14,475","不单独设上限，受毛利底线约束"),
 ("适用渠道","Amazon US（自营+VC统一价）+ Shopify独立站（同价）+ TikTok Shop US（达人机制单独核算）","测算口径以Amazon US为准"),
]: ws.append([a,b,c_,""])
autowidth(ws,[18,52,60,4]); wrap_all(ws,3)

ws2=wb.create_sheet("候选SKU池")
ws2.append(["SKU编码","商品名称","品类","生命周期","当前售价(USD)","近28天日均销量(件)","去年双11提升倍数","达人带货候选","价格带","库存/周期备注"]); style_header(ws2,2,10)
for r in SKU:
    sku=r[0]
    note=[]
    if float(r[13])>=0.30: note.append(f"库存压力:库龄>180天占比{float(r[13])*100:.0f}%")
    if float(r[13])>=0.40: note.append("库龄超阈值")
    if r[9] < r[10]*2: note.append(f"可售库存{r[9]}件<周均{r[10]}×2")
    if r[3]=="季节性": note.append("季节性SKU")
    ws2.append([sku,r[1],r[2],r[3],r[4],r[11],r[12],r[14],r[15],"；".join(note) or "—"])
autowidth(ws2,[11,20,9,9,12,16,14,12,9,40]); wrap_all(ws2,3)

ws3=wb.create_sheet("口径说明")
ws3.append(["说明项","内容"]); style_header(ws3,1,2)
for a,b in [
 ("候选池范围","16个SKU：覆盖出行/消耗品/喂养/家居/玩具/洗护6品类，均为2025-10在售主力款；不含已清仓与停产SKU",
 ),
 ("日均销量口径","近28天（2025-10-04~10-31）日均销量，件/日，已剔除不可售与缺货天数",
 ),
 ("提升倍数口径","去年双11同期（2024-11-08~11-21，14天）销量 ÷ 去年基准期14天日均销量×14；用于本次预测",
 ),
 ("达人带货候选","来源=达人合作台账2025-10月度复盘，8个中高客单SKU具备达人带货条件；达人佣金与平台佣金结构见附件04",
 ),
 ("数据快照","库存=2025-10-31分仓合计可售；价格=2025-10-31在售价；销量=近28天均值",
 ),
]: ws3.append([a,b])
autowidth(ws3,[16,110]); wrap_all(ws3,2)
wb.save(os.path.join(ATT,"附件01_双11促销目标与候选SKU池.xlsx")); print("att01")

# ---------- 附件02 SKU成本毛利与价格数据 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="SKU成本与价格"
write_title(ws,"棉朵BloomBaby · SKU成本毛利与价格数据（2025-10-31快照，USD）",13)
ws.append(["SKU编码","商品名称","品类","当前售价(USD)","采购成本(USD)","履约成本(USD/件)","平台佣金率","会员折扣率","近30天最低成交价(USD)","可售库存(件)","周均销量(件/周)","库龄>180天占比","价格带"]); style_header(ws,2,13)
for r in SKU:
    ws.append([r[0],r[1],r[2],r[4],r[5],r[6],r[7],0.95,r[8],r[9],r[10],r[13],r[15]])
autowidth(ws,[11,20,9,12,12,15,11,10,18,11,15,14,9]); wrap_all(ws,3)
ws2=wb.create_sheet("口径说明")
ws2.append(["说明项","内容"]); style_header(ws2,1,2)
for a,b in [
 ("采购成本","2025-10结算价，含关税与头程分摊前的货品成本（USD/件）",
 ),
 ("履约成本","单件履约成本（USD/件）=FBA配送费+仓储摊销+包装，已按尺寸重量分档核定；独立站订单按3PL结算价另计",
 ),
 ("平台佣金率","Amazon US referral fee，按品类：母婴大件/家居/玩具/喂养电器15%，耗材小件/洗护8%；TikTok/独立站费率见附件04",
 ),
 ("会员折扣率","常规会员价=当前售价×0.95（独立站/天猫会员体系）；促销期叠加规则见附件03 PR-05",
 ),
 ("近30天最低成交价","2025-09-02~10-31全渠道实际成交最低价（USD），用于划线价合规校验（PR-06）；缺失SKU不得入选",
 ),
 ("币种","全部金额为USD；其他币种渠道折算锚点见附件05",
 ),
]: ws2.append([a,b])
autowidth(ws2,[16,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件02_SKU成本毛利与价格数据.xlsx")); print("att02")

# ---------- 附件03 双11促销机制与叠加规则 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="促销机制与叠加规则"
write_title(ws,"棉朵BloomBaby · 双11大促促销机制与叠加规则（PROMO-RULE，2025-10-28版）",3)
ws.append(["规则编号","规则名称","规则内容（含全部判定阈值）"]); style_header(ws,2,3)
RULES=[
 ("PR-01","促销商品准入","SKU须同时满足：①库龄>180天占比<40%（≥40%视为 aged inventory，转清仓渠道不进大促）；②可售库存≥近4周周均销量×2（覆盖14天促销期，不含在途）；③近30天有成交记录（附件02最低成交价非空）。任一不满足→不进入定价环节"),
 ("PR-02","直降率分档","按当前售价分三档：大件（≥$100）8%~12%；中件（$30≤售价<$100）10%~15%；轻小件（<$30）15%~20%。商品中心在档内指定初始直降率（流量款取档顶）。库存压力SKU（库龄>180天占比≥30%）直降率上限上浮5pp：大件≤17%、中件≤20%、轻小件≤25%，且走PR-07高阶审批"),
 ("PR-03","品类净毛利底线","净毛利率=(促销价×(1−平台佣金率)−履约成本−采购成本)/促销价，下限：出行≥18%、消耗品≥22%、喂养≥18%、家居≥15%、玩具≥18%、洗护≥18%。测算口径=Amazon US"),
 ("PR-04","毛利校验与降档","初始直降率测算净毛利率<底线→每次下调1个百分点重测，直至满足底线或触档底；触档底仍不满足→剔除出促销清单并在方案中注明剔除原因。剔除SKU不进入价格配置"),
 ("PR-05","叠加互斥","①促销SKU到手价=促销价：不叠加会员价（会员价=售价×0.95，促销价更低时促销价生效，取低原则）、不叠加店铺券、不给配Amazon平台券（防双重让利）；②店铺券「满$99减$15」仅适用于非促销SKU；③独立站同规则；④TikTok Shop无店铺券，达人佣金按PR-08单独核算"),
 ("PR-06","划线价合规","大促展示划线价=max(当前售价, 近30天最低成交价×1.05)；若近30天最低成交价×1.05>当前售价，划线价取后者并标注「划线价受限」。促销价必须严格低于划线价"),
 ("PR-07","审批分档","直降率≤12%→品类经理审批；12%<直降率≤18%→商品总监审批；直降率>18%或库存压力上浮SKU→定价总监审批+商品总监会签；PR-04剔除SKU报备商品中心负责人"),
 ("PR-08","达人渠道核算","达人带货候选SKU（附件01标记）须按TikTok口径复核：总佣金=平台佣金8%+达人佣金15%（按成交额，全量归因保守口径），净毛利率≥品类底线；不满足→该SKU退出达人机制（Amazon/独立站促销不受影响，达人渠道维持原价）"),
 ("PR-09","增量评估口径","基准销量=促销前28天（2025-10-04~10-31）日均销量×14；预测销量=基准销量×去年双11提升倍数（附件01）；增量销量=预测−基准；增量净毛利=增量销量×单件净利额（Amazon口径）；达人渠道增量不计入本目标，单独观察"),
 ("PR-10","数据口径权威","所有金额USD；库存快照2025-10-31；销量为近28天均值；唯一权威口径与数据字典见附件05；附件间口径冲突时以附件05为准"),
]
for r in RULES: ws.append(list(r))
autowidth(ws,[12,18,120]); wrap_all(ws,3)
wb.save(os.path.join(ATT,"附件03_双11促销机制与叠加规则.xlsx")); print("att03")

# ---------- 附件04 竞品与渠道促销基准 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="竞品对标"
write_title(ws,"棉朵BloomBaby · 双11竞品促销力度与价盘基准（2025-10-28采集）",6)
ws.append(["对标对象","价格带","促销力度","机制形态","对我方启示",""]); style_header(ws,2,6)
for r in [
 ("竞品A 母婴旗舰店","大件（车/座椅）","直降$80~150（约8%~12%）","单品直降+店铺券","我方大件直降10%~12%处于竞争区间中位"),
 ("竞品A 母婴旗舰店","中件（床品/家居）","95折起，库存款7.5折","直降+清仓分层","我方中件直降15%~17%力度领先"),
 ("竞品B 海外母婴B","轻小件（耗材/洗护）","全场直降10%~18%，纸尿裤2件9折","直降+件数折扣","我方轻小件直降16%~20%偏激进，需守住毛利底线"),
 ("竞品C 新锐品牌C","全价格带","引流款直降20%+","低价引流","不跟随：我方毛利底线约束下不打价格战"),
 ("价盘监控","—","近30天同款最低成交价见附件02","—","促销价须不高于竞品最低价×1.05（PR-05配套核验）"),
]: ws.append(list(r))
autowidth(ws,[22,16,30,26,52,4]); wrap_all(ws,3)
ws2=wb.create_sheet("竞品价盘核验")
ws2.append(["SKU","我方促销价(USD)","竞品同款最低价(USD)","竞品最低价×1.05","价差判定","备注"]); style_header(ws2,2,6)
for r in [
 ("BB-1000",179.10,189.00,198.45,"我方低5.2%","竞品A同款车架"),
 ("CM-90",82.17,89.00,93.45,"我方低7.7%","竞品B同款床垫"),
 ("NB-DB01",8.22,9.49,9.96,"我方低13.4%","竞品C日用纸尿裤"),
 ("BF-150",7.30,8.19,8.60,"我方低10.9%","竞品A同款奶瓶"),
]: ws2.append(list(r))
autowidth(ws2,[11,14,18,18,12,24]); wrap_all(ws2,3)
ws3=wb.create_sheet("渠道费率与券政策")
ws3.append(["渠道/政策","费率/规则","适用说明"]); style_header(ws3,2,3)
for r in [
 ("Amazon US referral","按SKU佣金率见附件02（8%/15%）","促销测算主口径"),
 ("TikTok Shop US平台佣金","成交额×8%","达人机制SKU适用"),
 ("TikTok达人佣金","成交额×15%（自营达人结算率）","仅达人归因订单；测算按全量归因保守口径（PR-08）"),
 ("Shopify独立站支付处理","成交额×3.0%","独立站促销价同价，但费用结构不同，本方案测算以Amazon口径为准"),
 ("店铺券","满$99减$15，仅非促销SKU","促销SKU券类互斥（PR-05）"),
 ("Amazon平台券(coupon)","促销SKU不配置","防双重让利；非促销SKU可按常规配置"),
 ("会员价","常规=售价×0.95","促销SKU到手价=促销价，取低原则不叠加（PR-05）"),
]: ws3.append(list(r))
autowidth(ws3,[26,60,50]); wrap_all(ws3,2)
wb.save(os.path.join(ATT,"附件04_竞品与渠道促销基准.xlsx")); print("att04")

# ---------- 附件05 口径说明与数据字典 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="口径与数据字典"
write_title(ws,"棉朵BloomBaby · 双11促销机制设计——口径说明与数据字典（2025-10-31版）",3)
ws.append(["口径项","定义/公式","权威来源"]); style_header(ws,2,3)
for a,b,c_ in [
 ("促销价","促销价=当前售价×(1−执行直降率)，四舍五入至0.01美元","附件03 PR-02/PR-04"),
 ("到手价","到手价=促销价（促销SKU无券无叠加）","附件03 PR-05"),
 ("划线价","划线价=max(当前售价,近30天最低成交价×1.05)；受限时标注","附件03 PR-06"),
 ("会员价","会员价=当前售价×0.95，四舍五入至0.01美元","附件02口径说明"),
 ("净毛利率(Amazon口径)","(促销价×(1−佣金率)−履约成本−采购成本)/促销价","附件03 PR-03"),
 ("净毛利率(TikTok口径)","(促销价×(1−23%)−履约成本−采购成本)/促销价；23%=平台8%+达人15%","附件03 PR-08、附件04"),
 ("单件净利额","促销价−平台佣金−履约成本−采购成本（Amazon口径）","本表"),
 ("基准销量","近28天日均销量×14","附件01"),
 ("预测销量","基准销量×去年双11提升倍数","附件01"),
 ("增量销量","预测销量−基准销量","附件03 PR-09"),
 ("增量净毛利","增量销量×单件净利额（Amazon口径）；达人渠道增量不计入","附件03 PR-09"),
 ("币种与汇率","全部测算USD；参考锚点USD/CNY 7.10、EUR/CNY 7.80、MXN/CNY 0.41（2025-10均值）","BRAND_BIBLE"),
 ("数据快照","库存2025-10-31；价格2025-10-31；销量近28天(10-04~10-31)","各附件"),
 ("缺失值处理","近30天最低成交价缺失的SKU不得入选（PR-01③）；周均销量缺失按0处理并标注","附件03 PR-01/PR-10"),
]: ws.append([a,b,c_])
autowidth(ws,[24,80,40]); wrap_all(ws,2)
wb.save(os.path.join(ATT,"附件05_口径说明与数据字典.xlsx")); print("att05")

# ============================================================
# deliverable《双11促销机制设计方案与明细表.xlsx》
# ============================================================
wb=openpyxl.Workbook()
# ---- Sheet1 机制总览 ----
ws=wb.active; ws.title="机制总览"
write_title(ws,"棉朵BloomBaby · 双11大促促销机制设计方案与明细表（2025-11-01）",4)
ws.append(["项目","内容","依据","备注"]); style_header(ws,2,4)
for a,b,c_,d_ in [
 ("促销档期","2025-11-08~11-21（14天）","附件01","预热期10-20起不在本方案范围"),
 ("机制构成","①SKU直降（PR-02分档）②店铺券满$99减$15（仅非促销SKU，PR-05）③TikTok达人机制（PR-08，5个SKU通过）","附件03","促销SKU到手价=促销价，无券类叠加"),
 ("候选池","16个SKU（6品类）","附件01","—"),
 ("准入结果","14个通过PR-01：SW-01库龄52%≥40%、FM-02可售库存20件<周均18×2剔除","附件03 PR-01","—"),
 ("毛利校验","FW-80最低档15%直降仍不达消耗品底线22%→剔除；NB-DB01由20%降档至17%达标","附件03 PR-03/04","—"),
 ("入选SKU","13个","附件03 PR-01~04","—"),
 ("目标达成预测","促销GMV $100,553.71≥$95,000；增量销量1,391.6件≥1,300件；增量净毛利$14,897.19≥$14,000","附件03 PR-09","达成"),
 ("审批总览","≤12%直降：品类经理3个SKU；12%~18%：商品总监8个SKU；会签2个SKU——CM-50直降20%>18%、CM-90库存压力上浮直降率17%均走定价总监+商品总监会签","附件03 PR-07","—"),
]: ws.append([a,b,c_,d_])
autowidth(ws,[16,80,22,50]); wrap_all(ws,3)

# ---- Sheet2 SKU明细 ----
ws2=wb.create_sheet("SKU明细")
ws2.append(["SKU","品名","品类","价格带","执行直降率","促销价(USD)","划线价(USD)","会员价(USD)","到手价(USD)","净毛利率","品类底线","达标","达人渠道","审批层级"]); style_header(ws2,2,14)
APPROVE=lambda c: "定价总监+商品总监会签" if (c['disc']>D("0.18") or (c['aged180']>=D("0.30") and c['disc']>D("0.15"))) else ("商品总监" if c['disc']>D("0.12") else "品类经理")
for c in results:
    tt = "通过" if c['tt_pass'] else ("不通过→退出达人机制" if c['tt_cand'] else "非达人候选")
    ws2.append([c['sku'],c['name'],c['cat'],c['band'],f"{float(c['disc'])*100:.0f}%",c['promo'],c['strike'],c['member'],c['promo'],
                f"{float(c['rate'])*100:.2f}%",f"{float(c['floor'])*100:.0f}%","达标",tt,APPROVE(c)])
autowidth(ws2,[10,20,9,9,11,11,11,11,11,10,10,8,20,20]); wrap_all(ws2,3)

# ---- Sheet3 测算底稿 ----
ws3=wb.create_sheet("测算底稿")
ws3.append(["SKU","售价","直降率","促销价","平台佣金","履约成本","采购成本","净利额/件","净利率","TikTok净利率","降档轨迹","划线价","划线价判定"]); style_header(ws3,2,13)
for c in results:
    ws3.append([c['sku'],c['price'],f"{float(c['disc'])*100:.0f}%",c['promo'],
                r2(c['comm_amt']),c['fulfill'],c['cost'],r2(c['net']),f"{float(c['rate'])*100:.2f}%",
                (f"{float(c['tt_rate'])*100:.2f}%" if c['tt_rate'] is not None else "—"),
                ("档顶20%→"+"→".join(f"{float(s)*100:.0f}%" for s in c['steps_down'])+f"（{float(c['disc'])*100:.0f}%达标）" if c['steps_down'] else "—"),
                c['strike'],("受限:取最低成交×1.05" if c['strike_limited'] else "正常=售价")])
autowidth(ws3,[10,9,9,10,11,10,10,10,10,12,22,10,24]); wrap_all(ws3,3)
ws3.append([])
ws3.append(["TikTok口径说明","平台佣金8%+达人佣金15%=23%总佣金率，按成交额全量归因保守口径；净利率=(促销价×0.77−履约−采购)/促销价","","","","","","","","","","",""])
wrap_all(ws3,ws3.max_row)

# ---- Sheet4 准入与剔除核验 ----
ws4=wb.create_sheet("准入与剔除核验")
ws4.append(["SKU","品名","品类","库存判定","库龄判定","成交判定","准入结果","后续处理"]); style_header(ws4,2,8)
for row in SKU:
    sku=row[0]
    stock_ok = row[9] >= row[10]*2
    aged_ok = float(row[13])<0.40
    deal_ok = row[8] is not None
    checks = [f"可售{row[9]}件 vs 周均{row[10]}×2={'通过' if stock_ok else '不通过'}",
              f"库龄>180占比{float(row[13])*100:.0f}% {'<' if aged_ok else '≥'}40% {'通过' if aged_ok else '不通过'}",
              f"近30天最低成交价{'有' if deal_ok else '无'} {'通过' if deal_ok else '不通过'}"]
    if sku in res_by_sku:
        verdict="准入通过→定价"
        follow = "NB-DB01毛利校验降档至17%" if sku=="NB-DB01" else ("CM-90库存压力上浮直降率17%" if sku=="CM-90" else "定价入选")
    else:
        ex = next(f for r,f in excluded if r[0]==sku)
        verdict="准入/毛利剔除"
        follow = "；".join(ex)
    ws4.append([sku,row[1],row[2],checks[0],checks[1],checks[2],verdict,follow])
autowidth(ws4,[10,20,9,34,30,22,14,44]); wrap_all(ws4,3)

# ---- Sheet5 规则核验 ----
ws5=wb.create_sheet("规则核验")
ws5.append(["核验项","规则","核验结果","判定"]); style_header(ws5,2,4)
for a,b,c_,d_ in [
 ("准入筛选","PR-01","16候选→14通过（SW-01库龄52%、FM-02库存20件<36剔除）","通过"),
 ("直降率分档","PR-02","大件10%/10%/12%在8-12%档；中件15%/15%在10-15%档；轻小件16%-20%在15-20%档；CM-90库存压力上浮后17%≤20%上限","通过"),
 ("毛利底线","PR-03","13个入选SKU净毛利率22.7%~40.9%，全部≥品类底线；最低=NB-DB01 22.66% vs 消耗品22%","通过"),
 ("降档/剔除","PR-04","FW-80最低档15%直降净毛利率-1.5%<22%→剔除；NB-DB01 20%→19%→18%→17%达标","通过"),
 ("叠加互斥","PR-05","13个促销SKU到手价=促销价，不叠会员价/店铺券/平台券；店铺券仅适用非促销SKU","通过"),
 ("划线价合规","PR-06","11个SKU划线价=售价；TK-100划线价24.99、CM-50划线价7.98受限（近30天最低成交×1.05>售价），已标注","通过(2项受限标注)"),
 ("审批分档","PR-07","品类经理4个、商品总监8个、定价总监+商品总监会签1个（CM-50 20%>18%）；CM-90库存压力上浮走高阶","通过"),
 ("达人渠道","PR-08","8个候选复核：CS-200/MB-300/CM-90/BS-4P/TK-100通过；BB-1000 16.70%、BF-150 16.73%、BF-250 16.66%低于品类底线→退出达人机制","通过"),
 ("增量评估","PR-09","预测增量销量1,391.6件、增量净利$14,897.19，均超目标","通过"),
 ("价盘竞争力","附件04","抽查4个SKU促销价均低于竞品最低价×1.05上限","通过"),
]: ws5.append([a,b,c_,d_])
autowidth(ws5,[14,10,90,20]); wrap_all(ws5,3)

# ---- Sheet6 增量评估 ----
ws6=wb.create_sheet("增量评估")
ws6.append(["SKU","日均销量","去年双11倍数","基准销量(14天)","预测销量","增量销量","促销价","增量GMV(USD)","单件净利额","增量净毛利(USD)"]); style_header(ws6,2,10)
for c in results:
    ws6.append([c['sku'],c['daily28'],c['lift'],r2(c['base_units']),r2(c['pred_units']),r2(c['incr_units']),
                c['promo'],r2(c['incr_gmv']),r2(c['net']),r2(c['incr_net'])])
ws6.append(["合计","—","—",r2(sum(c['base_units'] for c in results)),r2(sum(c['pred_units'] for c in results)),
            tot_incr_units_r, "—", r2(sum(c['incr_gmv'] for c in results)), "—", tot_incr_net_r])
style_header(ws6,ws6.max_row,10)
ws6.append([]); ws6.append(["目标核对","促销GMV $100,553.71≥$95,000 ✓；增量销量1,391.6件≥1,300件 ✓；增量净毛利$14,897.19≥$14,000 ✓","","","","","","","",""])
ws6.append(["口径","基准=近28天日均×14；预测=基准×去年双11倍数；增量净利=增量销量×单件净利额(Amazon口径)；达人渠道增量不计入","","","","","","","",""])
autowidth(ws6,[10,10,10,14,12,12,10,14,12,14]); wrap_all(ws6,3)

# ---- Sheet7 风险与说明 ----
ws7=wb.create_sheet("风险与说明")
ws7.append(["类别","说明"]); style_header(ws7,1,2)
for a,b in [
 ("价格锚点风险","全部13个促销价均低于近30天最低成交价（大促深度让利为预期行为）；TK-100/CM-50划线价受限已上浮至最低成交×1.05并标注，需在页面标注划线价依据"),
 ("库存压力","CM-90库龄>180天占比31%触发上浮档，直降率17%走定价总监+商品总监会签；若大促期库龄继续恶化，年货节前需启动二级清仓预案"),
 ("达人渠道退出","BB-1000/BF-150/BF-250因含达人佣金口径净毛利率低于品类底线退出达人机制，达人渠道维持原价；已在达人合作台账同步更新排期"),
 ("剔除SKU去向","FW-80毛利结构不支持促销（履约成本占比高），转常规价销售+内容种草；FM-02库存仅20件不足以覆盖14天促销期，恢复补货后再评估；SW-01库龄52%转清仓渠道"),
 ("口径假设","测算以Amazon US为准；独立站支付处理费3.0%未计入（促销价同价但费用结构不同）；TikTok达人佣金按全量归因保守口径；汇率仅用于非美元渠道参考"),
 ("增量评估局限","提升倍数沿用去年双11，未考虑今年竞品力度变化与达人排期差异；大促后按PR-09口径复盘校准"),
]: ws7.append([a,b])
autowidth(ws7,[16,110]); wrap_all(ws7,2)

wb.save(os.path.join(DEL,"双11促销机制设计方案与明细表.xlsx")); print("deliverable done")
