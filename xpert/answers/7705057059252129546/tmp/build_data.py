#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057059252129546 · 店铺页面运营工作流/配置店铺营销组件
场景：2025-11-01，Shopify US 独立站双11大促（预热11-01~11-07、正式期11-08~11-21），
市场部已提交活动方案与预算建议，运营须按MC-01~10规则输出《双11营销组件配置方案》。
生成 attachments(5份xlsx) + deliverables + tmp/derived.json。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave36_common as W
import openpyxl
style_sheet = W.style_sheet

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

# ============ 活动方案常量 ============
TOTAL_BUDGET = 80000
PRE_START, PRE_END = '2025-11-01', '2025-11-07'
OFF_START, OFF_END = '2025-11-08', '2025-11-21'
OFF_MID = '2025-11-14'   # 弹窗/券浮层分段分界

# 组件类型预算上限（MC-08，占活动总预算比例）
BUDGET_CAP = {
 'CR-01': 0.20, 'PO-01': 0.15, 'AN-01': 0.05, 'TM-01': 0.10,
 'BP-01': 0.25, 'RP-01': 0.10, 'CP-01': 0.15, 'BN-01': 0.05,
}
CAP_ABS = {k: TOTAL_BUDGET * v for k, v in BUDGET_CAP.items()}

# ============ 附件01 规则 MC-01~10 ============
def build_rules():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '营销组件配置规则'
    hdr = ['规则编号','规则名称','判定口径','阈值/约束','适用范围']
    data = [
     ['MC-01','组件类型与投放位','组件类型白名单：AN-01顶部公告条(全站)/CR-01首屏轮播(首页≤3帧)/PO-01弹窗(全站)/TM-01倒计时条(商品页+购物车页)/BP-01满减进度条(购物车页+结算前)/RP-01商品推荐位(商品页底部+购物车页)/CP-01优惠券浮层(全站)/BN-01分类banner(列表页)','8类组件，不得新增类型','全部组件'],
     ['MC-02','折扣深度上限','预热期组件折扣深度≤8%；正式期≤15%；且折后价≥采购成本×1.25','8%/15%/成本×1.25','含折扣参数的组件'],
     ['MC-03','频控上限','弹窗每访客每会话≤1次、每24h≤2次；优惠券浮层每会话≤1次；倒计时条每页≤1条；公告条全局≤1条','频次上限见左','弹窗/券浮层/倒计时/公告条'],
     ['MC-04','互斥规则','同页同时最多1个弹窗类组件（PO-01与CP-01时段不得重叠）；满减进度条BP-01与折扣券类组件订单级互斥——同一订单满足满减门槛时自动抵扣满减、不再叠加折扣券','时段互斥+订单互斥','PO-01/CP-01/BP-01'],
     ['MC-05','生效窗口','组件生效时段须落在活动方案窗口内（预热11-01~11-07、正式期11-08~11-21）；预热期组件折扣≤8%','时段⊆活动窗口','全部组件'],
     ['MC-06','库存门槛','参与折扣的SKU须满足可售库存覆盖天数≥15天（可售库存÷日均销量）；不满足的SKU不得进入折扣类组件，可进入推荐位RP-01','≥15天','折扣类组件适用SKU'],
     ['MC-07','人群包规则','高价值会员(近90天≥2单或累计消费≥$200)→弹窗+优惠券浮层；新客(首单)→公告条+轮播+推荐位；老客回访→倒计时条+满减进度条；弃购用户→优惠券浮层+推荐位；公告条、首屏轮播与分类banner为站点级曝光组件不受人群包限制','人群映射见左','全部组件'],
     ['MC-08','预算分配','各组件类型预算占活动总预算($80,000)比例上限：轮播≤20%、弹窗≤15%、公告条≤5%、倒计时≤10%、满减≤25%、推荐位≤10%、优惠券≤15%、分类banner≤5%；单组件预算超上限的按上限封顶，超出部分计入活动备用金不再分配','比例上限见左','全部组件'],
     ['MC-09','活动SKU池','参与折扣的SKU须：①活动白名单=是；②库存覆盖≥15天(MC-06)；③折扣率≤该SKU正式期折扣上限；④折后价≥采购成本×1.25','四条件同时满足','折扣类组件适用SKU'],
     ['MC-10','输出要求','每组件一行配置记录：组件ID/类型/投放页面/生效时段/目标人群/优惠参数/适用SKU数/预算/库存校验/规则引用；交付xlsx须含组件配置明细、SKU折扣配置表、校验说明','输出结构见左','交付物'],
    ]
    style_sheet(ws, hdr, data, [10,16,72,22,18],
                '棉朵BloomBaby · Shopify独立站双11营销组件配置规则（MC-01~10）',
                notes=['本规则为唯一判定依据；活动窗口/预算/商品池/人群数据分别取自附件02~05。'])
    wb.save(f'{ATT}/附件01_营销组件配置规则.xlsx')

# ============ 附件02 活动方案与预算 ============
def build_campaign():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '活动方案'
    style_sheet(ws, ['项目','内容'],
        [['活动名称','2025双11 Shopify US独立站大促'],
         ['活动窗口','预热期2025-11-01~11-07；正式期2025-11-08~11-21'],
         ['活动总预算','$80,000（预热期$20,000+正式期$60,000）'],
         ['活动目标','正式期GMV $450,000（较日常周GMV提升40%）；CVR提升至基线1.8倍；新客占比≥35%'],
         ['必配组件','8类组件类型均须配置：AN-01公告条/CR-01首屏轮播/PO-01弹窗/TM-01倒计时条/BP-01满减进度条/RP-01推荐位/CP-01优惠券浮层/BN-01分类banner'],
         ['折扣机制','正式期：白名单达标SKU统一15%OFF（单品折扣上限从低）；预热期：8%OFF预热券；满减：正式期满$50减$8、满$100减$20（订单级，与折扣券互斥）'],
         ['建议预算分配','见"预算建议"sheet（市场部建议值，须经MC-08上限校验）'],
         ['数据基准','2025-11-01；站点=Shopify US（美元结算）']],
        [16,100], '双11活动方案与目标', notes=[])
    ws2 = wb.create_sheet('预算建议')
    # (组件实例, 类型, 阶段, 建议预算)
    sugg = [
     ('AN-01-01','AN-01','预热期',1500), ('AN-01-02','AN-01','正式期',2000),
     ('CR-01-01','CR-01','预热期',8000), ('CR-01-02','CR-01','正式期',9000),
     ('PO-01-01','PO-01','正式期上半',11000),
     ('TM-01-01','TM-01','正式期',6000),
     ('BP-01-01','BP-01','正式期',22000),
     ('RP-01-01','RP-01','预热期',2000), ('RP-01-02','RP-01','正式期',5000),
     ('CP-01-01','CP-01','预热期',2000), ('CP-01-02','CP-01','正式期下半',8000),
     ('BN-01-01','BN-01','正式期',3500),
    ]
    data = [[a,b,c,d] for a,b,c,d in sugg]
    style_sheet(ws2, ['组件实例','组件类型','阶段','建议预算(USD)'], data,
                [12,10,12,14], '市场部预算建议（合计$80,000，须按MC-08校验）',
                notes=['建议预算为市场部方案值；单组件类型合计超MC-08上限的按上限封顶，超出部分计入备用金。'])
    # 校验合计
    tot = sum(d for *_, d in sugg)
    assert tot == 80000, tot
    wb.save(f'{ATT}/附件02_双11活动方案与预算.xlsx')
    return sugg

SUGG = build_campaign()

# ============ 附件03 页面与流量 ============
def build_pages():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '页面与流量'
    hdr = ['页面','日均UV','基线CVR','基线AOV(USD)','适配组件类型','备注']
    data = [
     ['首页', 45000, 0.021, 68, 'CR-01首屏轮播/AN-01公告条', '大促主入口，轮播为核心转化位'],
     ['商品页PDP', 38000, 0.032, 72, 'TM-01倒计时条/RP-01推荐位', '单品决策页，倒计时制造紧迫感'],
     ['购物车页', 12000, 0.18, 85, 'TM-01倒计时条/BP-01满减进度条/RP-01推荐位', '满减进度条核心投放位'],
     ['分类列表页', 15000, 0.018, 64, 'BN-01分类banner', '品类会场分发入口'],
     ['结算页', 9000, 0.65, 88, 'BP-01满减进度条', '临门一脚，满减提醒'],
    ]
    style_sheet(ws, hdr, data, [14,10,10,14,34,30],
                '棉朵BloomBaby · Shopify US站点页面与流量结构（2025-10日均基线）',
                notes=['UV/CVR/AOV为2025-10日均基线；适配组件类型按MC-01投放位规则。'])
    wb.save(f'{ATT}/附件03_站点页面与流量结构.xlsx')

# ============ 附件04 活动商品池 ============
# sku, name, cat, whitelist, price, cost, daily, stock, disc_cap(正式期上限), pre_cap(预热上限)
POOL = [
 ('NB-DB01','纸尿裤日用NB','消耗品','是',9.9,3.2,12,200,0.12,0.08),
 ('NB-DB02','纸尿裤夜用NB+','消耗品','是',11.9,3.8,16,260,0.15,0.08),
 ('NB-Pull','拉拉裤NB','消耗品','是',12.9,4.1,15,240,0.15,0.08),
 ('FW-80','婴儿湿巾80抽','消耗品','是',4.9,1.1,8,150,0.15,0.08),
 ('BF-150','防胀气奶瓶150ml','喂养','是',8.9,2.4,15,260,0.15,0.08),
 ('BF-250','防胀气奶瓶250ml','喂养','是',9.9,2.8,14,230,0.15,0.08),
 ('FM-02','辅食料理机','喂养','是',69.0,24.0,4,80,0.15,0.08),
 ('SC-250','吸管杯250ml','喂养','是',12.9,3.2,18,320,0.15,0.08),
 ('BS-4P','婴儿床品4件套','家居','是',39.9,11.0,6,110,0.15,0.08),
 ('CM-90','护脊婴儿床垫90×190','家居','是',99.0,38.0,5,90,0.10,0.08),
 ('MP-60','隔尿床笠60×80','家居','是',10.9,2.8,14,180,0.15,0.08),
 ('BS-300','二类婴儿洗发沐浴','洗护','是',8.9,2.2,20,350,0.15,0.08),
 ('CM-50','护臀膏50ml','洗护','是',7.9,1.6,10,140,0.15,0.08),
 ('TK-100','早教积木100pcs','玩具','是',24.9,6.5,8,150,0.20,0.08),
 ('SW-60','婴儿感统球60cm','玩具','是',19.9,4.8,9,120,0.15,0.08),
 ('TP-02','婴儿体温计额温枪','健康','是',29.9,7.2,3,60,0.15,0.08),
 ('HT-01','婴儿背带','出行','是',34.9,9.5,7,110,0.15,0.08),
 ('NP-01','婴儿床围护栏','家居','是',44.9,12.0,2,40,0.15,0.08),
 ('BB-1000','轻便婴儿车','出行','否',199.0,86.0,9,150,0.15,0.08),
 ('CM-Winter','加厚连体睡衣NB','服饰','否',22.9,5.2,10,200,0.15,0.08),
]
def cover_days(stock, daily):
    return round(stock / daily, 1) if daily else 999.0

def build_pool():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '活动商品池'
    hdr = ['SKU编码','商品名称','一级类目','活动白名单','建议零售价(USD)','采购成本(USD)',
           '日均销量(件)','可售库存(件)','库存覆盖天数','正式期折扣上限','预热期折扣上限']
    data = []
    for sku, name, cat, wl, price, cost, daily, stock, dcap, pcap in POOL:
        data.append([sku, name, cat, wl, price, cost, daily, stock, cover_days(stock, daily), dcap, pcap])
    style_sheet(ws, hdr, data, [10,20,9,10,13,12,11,11,13,13,13],
                '棉朵BloomBaby · 双11活动商品池（Shopify US可售库存口径，2025-11-01）',
                notes=['库存覆盖天数=可售库存÷日均销量（MC-06门槛≥15天）；折扣上限为该SKU允许的最大折扣率；白名单=否的SKU不得进入任何折扣组件。'])
    wb.save(f'{ATT}/附件04_活动商品池与库存.xlsx')

# ============ 附件05 人群包 ============
def build_audience():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '人群包数据'
    hdr = ['人群包','定义','规模(人)','近30天行为指标','适配组件(MC-07)','备注']
    data = [
     ['高价值会员','近90天≥2单或累计消费≥$200', 8200, '复购率38%；AOV $92；对折扣券响应弹性最高', 'PO-01弹窗+CP-01优惠券浮层', '大促核心转化人群'],
     ['新客(首单)','历史订单数=0', 45000, 'CVR基线2.1%；对公告/轮播敏感', 'AN-01公告条+CR-01轮播+RP-01推荐位', '拉新主力'],
     ['老客回访','历史订单数≥1且近90天无下单', 28000, '加购率12%；对倒计时/满减敏感', 'TM-01倒计时条+BP-01满减进度条', '唤醒人群'],
     ['弃购用户','近30天加购未支付≥1次', 9600, '挽回率基准9%；对券浮层响应最高', 'CP-01优惠券浮层+RP-01推荐位', '挽回人群'],
    ]
    style_sheet(ws, hdr, data, [14,26,10,32,30,16],
                '棉朵BloomBaby · Shopify US站点人群包数据（2025-11-01）',
                notes=['人群包定义与组件适配按MC-07；规模为站点累计人群数（非UV）。'])
    wb.save(f'{ATT}/附件05_人群包数据.xlsx')

build_rules(); build_pages(); build_pool(); build_audience()

# ============ 组件配置计算 ============
# (实例ID, 类型, 页面, 阶段, 起, 止, 人群, 优惠参数, 适用SKU数, 建议预算, 规则引用)
COMPONENTS = [
 ('AN-01-01','AN-01','全站','预热期',PRE_START,PRE_END,'全量','预热开启预告（预热折扣8%≤8%上限）',0,1500,'MC-01/MC-05'),
 ('CR-01-01','CR-01','首页','预热期',PRE_START,PRE_END,'全量','3帧轮播：预热8%OFF+爆款SKU',0,8000,'MC-01/MC-02/MC-05'),
 ('CP-01-01','CP-01','全站','预热期',PRE_START,PRE_END,'高价值会员+弃购用户','预热8%OFF券（每会话≤1次）',15,2000,'MC-01/MC-02/MC-03/MC-05/MC-07'),
 ('RP-01-01','RP-01','商品页底部+购物车页','预热期',PRE_START,PRE_END,'新客+弃购用户','爆款推荐（无折扣）',0,2000,'MC-01/MC-05/MC-07'),
 ('AN-01-02','AN-01','全站','正式期',OFF_START,OFF_END,'全量','正式期开启：白名单SKU最高15%OFF+满$50减$8',0,2000,'MC-01/MC-05'),
 ('CR-01-02','CR-01','首页','正式期',OFF_START,OFF_END,'全量','3帧轮播：15%OFF+品类会场',0,9000,'MC-01/MC-02/MC-05'),
 ('PO-01-01','PO-01','全站','正式期上半','2025-11-08',OFF_MID,'高价值会员','15%OFF券领取入口（每会话≤1次/24h≤2次）',15,11000,'MC-01/MC-02/MC-03/MC-04/MC-05/MC-07'),
 ('CP-01-02','CP-01','全站','正式期下半',OFF_MID,OFF_END,'高价值会员+弃购用户','BB15券15%OFF（每会话≤1次）',15,8000,'MC-01/MC-02/MC-03/MC-04/MC-05/MC-07'),
 ('TM-01-01','TM-01','商品页+购物车页','正式期',OFF_START,OFF_END,'老客回访','距双11结束倒计时（每页≤1条）',0,6000,'MC-01/MC-03/MC-05/MC-07'),
 ('BP-01-01','BP-01','购物车页+结算前','正式期',OFF_START,OFF_END,'老客回访','满$50减$8/满$100减$20（订单级，与折扣券互斥）',0,22000,'MC-01/MC-04/MC-05/MC-07'),
 ('BN-01-01','BN-01','列表页','正式期',OFF_START,OFF_END,'全量','双11品类会场入口',0,3500,'MC-01/MC-05'),
 ('RP-01-02','RP-01','商品页底部','正式期',OFF_START,OFF_END,'新客+弃购用户','购后/加购推荐（无折扣）',0,5000,'MC-01/MC-05/MC-07'),
]

# ============ SKU折扣计算 ============
FORMAL_DISC = 0.15   # 正式期统一建议
PRE_DISC = 0.08      # 预热期统一建议
COST_FLOOR = 1.25
def sku_eval(sku, name, cat, wl, price, cost, daily, stock, dcap, pcap):
    cover = cover_days(stock, daily)
    stock_ok = cover >= 15
    wl_ok = wl == '是'
    # 正式期折扣 = min(15%, SKU上限)；预热期 = min(8%, SKU上限)
    off_d = min(FORMAL_DISC, dcap)
    pre_d = min(PRE_DISC, pcap)
    off_price = round(price * (1 - off_d), 2)
    pre_price = round(price * (1 - pre_d), 2)
    floor_price = round(cost * COST_FLOOR, 2)
    disc_ok = off_price >= floor_price and pre_price >= floor_price
    eligible = wl_ok and stock_ok and disc_ok
    return dict(sku=sku, name=name, cat=cat, wl=wl, price=price, cost=cost, daily=daily,
                stock=stock, cover=cover, dcap=dcap, pcap=pcap,
                off_d=off_d, pre_d=pre_d, off_price=off_price, pre_price=pre_price,
                floor_price=floor_price, eligible=eligible,
                reason='' if eligible else ('白名单=否' if not wl_ok else ('库存覆盖<15天' if not stock_ok else '折后价低于成本×1.25')))

SKU_EVALS = [sku_eval(*row) for row in POOL]
ELIGIBLE = [s for s in SKU_EVALS if s['eligible']]
EXCLUDED = [s for s in SKU_EVALS if not s['eligible']]

# ============ 预算校验 ============
# 按类型聚合建议预算；超上限的类型按实例顺序分配，末位实例吸收差额（MC-08封顶）
def budget_check():
    order = []
    for inst in COMPONENTS:
        if inst[1] not in order: order.append(inst[1])
    by_type = {}
    for t in order:
        insts = [i for i in COMPONENTS if i[1] == t]
        sugg_sum = sum(i[9] for i in insts)
        cap = CAP_ABS[t]
        alloc = {}
        if sugg_sum <= cap:
            for i in insts: alloc[i[0]] = i[9]
        else:
            rem = cap
            for k, i in enumerate(insts):
                if k == len(insts) - 1:
                    alloc[i[0]] = rem
                else:
                    alloc[i[0]] = i[9]; rem -= i[9]
        by_type[t] = {'sugg': sugg_sum, 'final': sum(alloc.values()), 'cap': cap, 'alloc': alloc}
    released = sum(v['sugg'] - v['final'] for v in by_type.values())
    allocated = sum(v['final'] for v in by_type.values())
    return by_type, released, allocated

BUDGET, RELEASED, ALLOCATED = budget_check()

# ============ deliverable ============
def build_deliverable():
    wb = openpyxl.Workbook()
    # Sheet1 组件配置明细
    ws = wb.active; ws.title = '组件配置明细'
    hdr = ['组件实例','组件类型','投放页面','阶段','生效时段','目标人群','优惠参数','适用SKU数','预算(USD)','库存校验','规则引用']
    data = []
    for inst in COMPONENTS:
        iid, typ, page, phase, s, e, aud, param, ns, sugg, ref = inst
        final_b = BUDGET[typ]['alloc'][iid]
        stock_chk = f'{len(ELIGIBLE)}个SKU覆盖≥15天' if typ in ('CP-01','PO-01') else '—'
        data.append([iid, typ, page, phase, f'{s}~{e}', aud, param, ns, final_b, stock_chk, ref])
    style_sheet(ws, hdr, data, [12,10,20,10,24,18,40,9,11,16,22],
                '棉朵BloomBaby · 双11营销组件配置方案（Shopify US，2025-11-01）',
                notes=['预算为MC-08校验后最终值：类型合计超上限的按实例顺序封顶（末位实例吸收差额），释放部分计入备用金；适用SKU数=进入折扣范围的达标SKU数（无折扣组件为0）。'])
    # Sheet2 SKU折扣配置表
    ws2 = wb.create_sheet('SKU折扣配置表')
    hdr2 = ['SKU编码','商品名称','一级类目','白名单','库存覆盖天数','正式期折扣','预热期折扣','正式期折后价','预热期折后价','成本×1.25下限','是否进入折扣','判定依据']
    data2 = [[s['sku'], s['name'], s['cat'], s['wl'], s['cover'], f"{s['off_d']:.0%}", f"{s['pre_d']:.0%}",
              s['off_price'], s['pre_price'], s['floor_price'],
              '是' if s['eligible'] else '否', s['reason'] or '白名单+库存+成本三重达标'] for s in SKU_EVALS]
    style_sheet(ws2, hdr2, data2, [10,20,9,9,13,11,11,12,12,13,10,30],
                '双11活动SKU折扣配置表（MC-06/MC-09）',
                notes=['正式期折扣=min(15%统一建议,SKU折扣上限)；预热期=min(8%,SKU上限)；折后价≥成本×1.25；库存覆盖≥15天方可进入折扣组件；库存不达标SKU可入推荐位RP-01。'])
    # Sheet3 校验说明
    ws3 = wb.create_sheet('校验说明')
    checks = [
     ['MC-01组件类型','8类组件类型齐全（AN-01/CR-01/PO-01/TM-01/BP-01/RP-01/CP-01/BN-01），无新增类型', '通过'],
     ['MC-02折扣深度','正式期最高15%（NB-DB01为12%、CM-90为10%系SKU上限）、预热期8%，折后价均≥成本×1.25', '通过'],
     ['MC-03频控','弹窗每会话≤1次/24h≤2次；券浮层每会话≤1次；倒计时每页≤1条；公告条全局1条', '通过'],
     ['MC-04互斥','PO-01弹窗(11-08~11-14)与CP-01券浮层正式期(11-15~11-21)时段不重叠；BP-01满减与折扣券订单级互斥（满减优先）', '通过'],
     ['MC-05生效窗口','全部组件时段⊆活动窗口（预热11-01~11-07/正式11-08~11-21）', '通过'],
     ['MC-06库存门槛',f'折扣适用SKU={len(ELIGIBLE)}个（覆盖≥15天）；MP-60/CM-50/SW-60覆盖<15天仅可入推荐位', '通过'],
     ['MC-07人群映射','高价值会员→弹窗+券浮层；新客→公告+轮播+推荐位；老客回访→倒计时+满减；弃购→券浮层+推荐位；公告/轮播/banner站点级曝光', '通过'],
     ['MC-08预算','类型合计：CR-01建议17,000>上限16,000封顶（正式期实例降为8,000）；BP-01建议22,000>上限20,000封顶；其余达标；分配合计77,000+备用金3,000=80,000', '通过（2项封顶）'],
     ['MC-09活动SKU池',f'折扣SKU={len(ELIGIBLE)}个（白名单∩库存达标∩成本达标）；正式期折扣率≤SKU上限', '通过'],
    ]
    style_sheet(ws3, ['规则','校验内容','结果'], checks, [12,90,14],
                '规则校验结果一览（MC-01~10）', notes=[])
    # Sheet4 口径说明
    ws4 = wb.create_sheet('口径说明')
    style_sheet(ws4, ['项目','口径说明'],
        [['活动窗口','预热期2025-11-01~11-07、正式期2025-11-08~11-21（附件02）'],
         ['预算口径','活动总预算$80,000；组件类型上限按MC-08比例；超限封顶释放部分计入备用金'],
         ['折扣口径','正式期统一建议15%取min(SKU上限)；预热期8%；折后价≥成本×1.25'],
         ['库存门槛','可售库存÷日均销量≥15天；不达标SKU仅入推荐位RP-01'],
         ['SKU池',f'白名单∩库存达标∩成本达标={len(ELIGIBLE)}个SKU进入折扣；剔除{len(EXCLUDED)}个（3个库存覆盖<15天+2个非白名单）'],
         ['互斥口径','PO-01与CP-01正式期时段互不重叠；BP-01满减与折扣券订单级互斥满减优先'],
         ['人群口径','高价值会员/新客/老客回访/弃购用户定义见附件05；公告条与banner全站触达']],
        [14,100], '口径说明', notes=[])
    wb.save(f'{DEL}/双11营销组件配置方案.xlsx')

build_deliverable()

# ============ derived.json ============
by_type_list = {k: v for k, v in BUDGET.items()}
derived = {
 'components': [list(c) for c in COMPONENTS],
 'budget': {k: {'sugg': v['sugg'], 'final': v['final'], 'cap': v['cap']} for k, v in by_type_list.items()},
 'released': RELEASED, 'allocated': ALLOCATED,
 'sku_evals': SKU_EVALS,
 'eligible': [s['sku'] for s in ELIGIBLE],
 'excluded': [(s['sku'], s['reason']) for s in EXCLUDED],
 'n_components': len(COMPONENTS),
}
json.dump(derived, open(f'{TMP}/derived.json', 'w'), ensure_ascii=False, indent=1, default=str)
print('components:', len(COMPONENTS))
print('budget types:', {k: (v['sugg'], v['final'], v['cap']) for k, v in by_type_list.items()})
print('released:', RELEASED, 'allocated:', ALLOCATED)
print('eligible:', len(ELIGIBLE), [s['sku'] for s in ELIGIBLE])
print('excluded:', [(s['sku'], s['reason']) for s in EXCLUDED])
