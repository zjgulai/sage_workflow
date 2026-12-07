#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037484982865718 销售订单与回款工作流 > 创建销售订单草稿（P1，meta_hit=true）
场景：棉朵BloomBaby 双11大促备货订单草稿——KA经销商杭州禾木母婴商贸有限公司
  （C-3307）2025-10-28提交SO11-RQ-2025-1028备货申请，12行申请→8行有效+4行剔除：
  峰值MOQ（大促期间调整的起订量，部分上调部分放宽）、大促库存池预占
  （可售库存×大促占比-已预占-安全库存）、信用额度占用峰值（敞口超限→
  临时上调审批判例）、预付/尾款回款计划、订单草稿交付。
  与同 s3 姊妹题 T2 门店常规补货差异：本题=大促备货+峰值约束（峰值MOQ/库存池
  锁定/信用临时上调/大促日历），非常规价目+常规MOQ的常规补货。
输入：附件01双11大促备货订单规则与字段要求（SO11-RULE-2025）、
  附件02客户备货申请单、附件03大促备货价目与峰值MOQ表（BB-2025-11PRE）、
  附件04客户信用与库存池快照、附件05费用与回款参数。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden 数字由本脚本数据直接生成，保证可复算。
"""
import json, os, sys
from datetime import date, timedelta

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037484982865718")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)


def sheet(ws, headers, data, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = openpyxl.styles.Font(bold=True, size=12)
    r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = openpyxl.styles.Font(italic=True, size=9, color='555555')
            r += 1
        r += 1
    hr = r
    for j, h in enumerate(headers, 1): ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    r += 1
    for row in data:
        for j, v in enumerate(row, 1): ws.cell(r, j, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate


def money(x):
    return f"{x:,.2f}"


# ============ 客户与订单常量 ============
CUST = dict(code='C-3307', name='杭州禾木母婴商贸有限公司',
            region='浙江杭州·萧山客户仓', grade='B（KA经销商，合作起始2024-09）',
            channel='KA经销·浙北渠道', role='区域KA经销商（下辖12家母婴集合店）')
RQ_NO = 'SO11-RQ-2025-1028'
SO_NO = 'SO-2025-1028-001'
APPLY_DATE = date(2025, 10, 28)          # 申请单日期（周二）
PRICE_START, PRICE_END = date(2025, 10, 20), date(2025, 11, 5)   # 价目有效期
PROMO_START, PROMO_END = date(2025, 11, 1), date(2025, 11, 11)    # 双11大促期
POOL_LOCK_END = date(2025, 11, 15)       # 库存池锁定截止
REQ_ARRIVAL = date(2025, 11, 8)          # 客户申请交期（大促前到货）

# 预计确认日 = 申请日 + 2个工作日（10-29周三、10-30周四）
CONFIRM_DATE = date(2025, 10, 30)
# 预付款截止 = 确认后1个工作日（10-31周五）；发货日=2025-11-03（周一）；到货=2025-11-08
DEPOSIT_DEADLINE = date(2025, 10, 31)
SHIP_DATE = date(2025, 11, 3)
FINAL_DEADLINE = date(2025, 11, 2)       # 尾款发货前付清（发货日前一日）

# ============ 大促备货价目表 BB-2025-11PRE（附件03） ============
# (SKU, 商品名称, 大促单价CNY, 常规MOQ, 峰值MOQ(大促), 单位重量kg, 类别占比键, 峰值MOQ说明)
CAT_RATE = {'纸尿裤': 0.70, '奶粉': 0.60, '辅食': 0.60, '洗护': 0.40,
            '喂养': 0.40, '寝具': 0.40, '玩具': 0.40, '服饰': 0.40}
PRICE = [
    ['NB-DB01', '纸尿裤日用NB（大促爆款）', 72.00, 200, 500, 0.9, '纸尿裤',
     '峰值MOQ上调：爆款控量，防超卖'],
    ['NB-DB02', '纸尿裤夜用NB+', 82.00, 100, 100, 1.0, '纸尿裤', '峰值MOQ不变'],
    ['NB-Pull', '拉拉裤NB', 88.00, 100, 50, 1.0, '纸尿裤',
     '峰值MOQ放宽：长尾SKU拉动动销'],
    ['MP-800', '婴幼儿配方奶粉800g', 268.00, 50, 100, 0.85, '奶粉',
     '峰值MOQ上调：奶粉大促限量配给'],
    ['CF-6M', '婴儿米粉6月+ 250g×6', 128.00, 50, 50, 0.6, '辅食', '峰值MOQ不变'],
    ['FW-80', '婴儿湿巾80抽', 36.00, 200, 100, 0.35, '洗护',
     '峰值MOQ放宽：搭赠引流款'],
    ['BF-250', '防胀气奶瓶250ml', 78.00, 50, 50, 0.3, '喂养', '峰值MOQ不变'],
    ['BS-4P', '婴儿床品4件套', 320.00, 20, 20, 1.1, '寝具', '峰值MOQ不变'],
    ['CM-90', '护脊婴儿床垫90×190', 698.00, 10, 10, 7.5, '寝具', '峰值MOQ不变'],
    ['TY-Set', '婴儿早教玩具套装', 158.00, 30, 30, 0.7, '玩具', '峰值MOQ不变'],
    ['CL-3P', '婴儿连体衣3件套', 58.00, 80, 80, 0.3, '服饰', '峰值MOQ不变'],
]
PRICE_MAP = {p[0]: p for p in PRICE}

# ============ 客户备货申请单（附件02，12行） ============
# (SKU, 商品名称, 申请数量)
REQUEST = [
    ['NB-DB01', '纸尿裤日用NB（大促爆款）', 1200],
    ['NB-DB02', '纸尿裤夜用NB+', 700],
    ['NB-Pull', '拉拉裤NB', 80],
    ['MP-800', '婴幼儿配方奶粉800g', 80],
    ['CF-6M', '婴儿米粉6月+ 250g×6', 200],
    ['FW-80', '婴儿湿巾80抽', 800],
    ['BF-250', '防胀气奶瓶250ml', 120],
    ['BS-4P', '婴儿床品4件套', 40],
    ['CM-90', '护脊婴儿床垫90×190', 8],
    ['TY-Set', '婴儿早教玩具套装', 60],
    ['CL-3P', '婴儿连体衣3件套', 100],
    ['BB-CYB', '遛娃神器轻便伞车（出行装备）', 25],
]
REQ_TOTAL_QTY = sum(r[2] for r in REQUEST)
REQ_TOTAL_SKU = len(REQUEST)

# ============ 库存池快照（附件04） ============
# (SKU, 可售库存, 大促占比, 库存池, 已预占, 安全库存) → 可预占=池-已预占-安全
POOL_RAW = [
    ['NB-DB01', 8000, 0.70, 5300, 200],
    ['NB-DB02', 5600, 0.70, 3000, 150],
    ['NB-Pull', 2000, 0.70, 800, 100],
    ['MP-800', 3000, 0.60, 1500, 100],
    ['CF-6M', 1500, 0.60, 500, 80],
    ['FW-80', 12000, 0.40, 3500, 300],
    ['BF-250', 1500, 0.40, 300, 80],
    ['BS-4P', 300, 0.40, 60, 20],
    ['CM-90', 500, 0.40, 100, 30],
    ['TY-Set', 600, 0.40, 150, 30],
    ['CL-3P', 900, 0.40, 200, 40],
]
POOL = {}
for sku, avail, rate, locked, safe in POOL_RAW:
    pool = int(round(avail * rate))
    avail_pool = pool - locked - safe
    POOL[sku] = dict(avail=avail, rate=rate, pool=pool, locked=locked,
                     safe=safe, avail_pool=avail_pool)

# ============ 有效行筛选（四条件判定，规则见附件01/03/04） ============
def line_check(sku, qty):
    """返回 (是否有效, 剔除原因或'通过', 峰值MOQ, 可预占)。"""
    if sku not in PRICE_MAP:
        return False, '不在BB-2025-11PRE价目表内', None, None
    p = PRICE_MAP[sku]
    peak_moq = p[4]
    if qty < peak_moq:
        return False, f'申请数量{qty}<峰值MOQ{peak_moq}（大促期间起订量）', peak_moq, POOL.get(sku, {}).get('avail_pool')
    ap = POOL[sku]['avail_pool']
    if qty > ap:
        return False, f'申请数量{qty}>大促库存池可预占{ap}（峰值期库存不足）', peak_moq, ap
    return True, '通过', peak_moq, ap


VALID = []   # (sku, name, qty, price, amount, weight_line, peak_moq, avail_pool)
EXCLUDED = []  # (sku, name, qty, reason)
for sku, name, qty in REQUEST:
    ok, reason, moq, ap = line_check(sku, qty)
    if ok:
        p = PRICE_MAP[sku]
        VALID.append([sku, name, qty, p[2], qty * p[2], p[5], moq, ap])
    else:
        EXCLUDED.append([sku, name, qty, reason])

VALID_QTY = sum(v[2] for v in VALID)
PREF_VAL = sum(v[4] for v in VALID)          # 折前货值
TOTAL_WT = sum(v[2] * v[5] for v in VALID)  # 毛重kg
TOTAL_PCS = VALID_QTY                        # 有效件数

# ============ 折扣阶梯（附件01） ============
TIERS = [(300000, 0.12), (150000, 0.08), (80000, 0.05), (30000, 0.03)]
DISC_RATE = next((r for th, r in TIERS if PREF_VAL >= th), 0.0)
DISC_AMT = round(PREF_VAL * DISC_RATE, 2)
NET_VAL = round(PREF_VAL - DISC_AMT, 2)

# ============ 费用（附件05） ============
FREIGHT_RATE, FREIGHT_MIN = 2.2, 800.0       # 元/kg，最低消费
OPS_RATE = 0.8                                # 元/件
LOAD_FEE = 500.0                              # 元/票
FREIGHT = round(TOTAL_WT * FREIGHT_RATE, 2)
if FREIGHT < FREIGHT_MIN: FREIGHT = FREIGHT_MIN
OPS_FEE = round(TOTAL_PCS * OPS_RATE, 2)
FEES = round(FREIGHT + OPS_FEE + LOAD_FEE, 2)
ORDER_TOTAL = round(NET_VAL + FEES, 2)

# ============ 信用校验与临时上调（附件04/05） ============
CREDIT_LIMIT = 600000.00
IN_TRANSIT = 470000.00
EXPOSURE = round(IN_TRANSIT + ORDER_TOTAL, 2)
OVER_LIMIT = round(EXPOSURE - CREDIT_LIMIT, 2) if EXPOSURE > CREDIT_LIMIT else 0.0
UTIL_RATE = EXPOSURE / CREDIT_LIMIT
TEMP_LIMIT = round(EXPOSURE * 1.10, 2)       # 临时额度=敞口×110%
CREDIT_PASS = EXPOSURE <= CREDIT_LIMIT

# ============ 回款计划 ============
DEPOSIT_RATE, FINAL_RATE = 0.50, 0.50
DEPOSIT_AMT = round(ORDER_TOTAL * DEPOSIT_RATE, 2)
FINAL_AMT = round(ORDER_TOTAL - DEPOSIT_AMT, 2)

# ============ 附件01 双11大促备货订单规则与字段要求 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单规则'
sheet(ws, ['项目', '规则内容'], [
    ['订单类型', '双11大促备货销售订单（B端KA经销/批发）；本任务产出为"草稿"，未确认前不占用库存池与信用额度'],
    ['适用价目表', 'BB-2025-11PRE双11大促备货价目表（有效期2025-10-20~2025-11-05，币种CNY）；单价为大促备货单价（已含大促折让）'],
    ['有效行条件', '①SKU在价目表内；②申请数量≥该SKU峰值期MOQ（以附件03"峰值MOQ"列为准，未调整SKU沿用常规MOQ）；③大促库存池可预占量≥申请数量；④下单日在价目表有效期内。任一不满足→剔除并在"校验与剔除说明"注明'],
    ['峰值MOQ口径', '大促接单期（价目有效期内）一律按附件03"峰值MOQ"列判定起订量；峰值MOQ可高于或低于常规MOQ（上调=控量/配给，下调=放宽拉动），以峰值列为准，不得按常规MOQ替代'],
    ['库存预占口径', '大促库存池=可售库存×大促占比（纸尿裤类70%、奶粉/辅食类60%、洗护/喂养/寝具/玩具/服饰类40%）；可预占量=库存池-已预占-安全库存；草稿确认后对应数量锁定至2025-11-15；申请数量>可预占量→该行整行剔除（不部分履行）'],
    ['折扣阶梯', '按"折前货值=Σ(有效行数量×大促单价)"取最高适用档：≥300,000→12%；≥150,000→8%；≥80,000→5%；≥30,000→3%；<30,000→0%；金额四舍五入至0.01元'],
    ['国内物流费', '干线物流费CNY=毛重kg×2.2元/kg，每票最低消费800元；毛重=Σ(有效行数量×单位重量kg)'],
    ['大促仓储操作费', '操作费CNY=有效行总件数×0.8元/件；提货装卸费=500元/票固定'],
    ['订单总额', '订单总额CNY=折后货值+国内物流费+大促仓储操作费+装卸费；本单为CNY计价，无汇率折算'],
    ['付款条款', '大促备货单条款：①预付款50%（订单确认后1个工作日内到账）；②尾款50%（发货前付清）；③不适用账期，未确认前不占用库存池与信用额度'],
    ['信用校验', '下单前校验：客户"在途应收CNY+本单订单总额CNY≤信用额度CNY"；通过→草稿可提交确认；超限→草稿标记"待审批"，须按附件05临时上调规则出具临时额度测算与审批建议（临时额度=敞口×110%，期限至2025-11-15）'],
    ['时效', '预计确认日=申请日+2个工作日；确认后备货拣货+国内干线约5~7天到货；客户申请交期2025-11-08（大促前到仓），库存池锁定至2025-11-15'],
    ['草稿必填字段', '订单号(草稿)、客户编码/名称/等级/渠道、申请单号、币种、交货方式、明细行(SKU/名称/数量/单价/金额)、折前货值→档率→折扣→折后货值推导、费用明细、订单总额、回款计划、四项校验结论'],
    ['剔除规则', '不满足有效行条件的申请行不进入草稿明细，须在"校验与剔除说明"逐行列出SKU、申请数量、剔除原因；剔除行不参与折前货值、毛重、件数与任何合计'],
], [16, 120], '棉朵BloomBaby · 双11大促备货订单规则（SO11-RULE-2025，2025-10-20版）')
wb.save(os.path.join(ATT, '附件01_双11大促备货订单规则与字段要求.xlsx'))

# =====================================================
# 附件02 客户备货申请单
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '申请单头信息'
sheet(ws, ['项目', '内容'], [
    ['备货申请单号', RQ_NO],
    ['申请日期', '2025-10-28'],
    ['客户编码', CUST['code']],
    ['客户名称', CUST['name']],
    ['客户等级/渠道', CUST['grade'] + ' / ' + CUST['channel']],
    ['客户角色', CUST['role']],
    ['收货仓', CUST['region']],
    ['申请用途', '双11大促备货（2025-11-01~11-11大促期内门店销售）'],
    ['申请币种', 'CNY'],
    ['交货方式要求', '门到门送货至客户萧山仓（国内干线，运费按规则计入订单）'],
    ['申请交期', '2025-11-08前到货（大促前到仓备货）'],
    ['付款条款意向', '按公司大促备货默认条款（预付款50%+尾款50%发货前付清）'],
    ['备注', '客户为2024-09起合作KA经销商，常规批发单信用良好；本次为双11大促备货单，申请12个SKU共3,413件；客户确认页脚签章件随申请一并提交'],
], [18, 100], '棉朵BloomBaby · 客户备货申请单（' + RQ_NO + '）')
ws2 = wb.create_sheet('申请明细')
sheet(ws2, ['序号', 'SKU', '商品名称', '申请数量(件)'],
      [[i + 1, r[0], r[1], r[2]] for i, r in enumerate(REQUEST)],
      [6, 12, 40, 14], '棉朵BloomBaby · 备货申请明细（12行，合计3,413件）',
      notes=['口径说明：申请数量为客户申请备货件数；是否进入订单草稿由订单专员按附件01有效行条件逐行判定。'])
wb.save(os.path.join(ATT, '附件02_客户备货申请单.xlsx'))

# =====================================================
# 附件03 大促备货价目与峰值MOQ表
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '大促备货价目表'
sheet(ws,
      ['SKU编码', '商品名称', '大促备货单价CNY', '常规MOQ(件)', '峰值MOQ(件·大促)', '单位重量kg', '峰值MOQ说明'],
      [p[:5] + [p[5], p[7]] for p in PRICE],
      [12, 34, 16, 12, 16, 12, 40],
      '棉朵BloomBaby · BB-2025-11PRE双11大促备货价目表（有效期2025-10-20~2025-11-05，币种CNY）',
      notes=['口径说明：①大促备货单价=常规B2B价×大促折让已固化；②峰值MOQ=大促接单期起订量，以本列为准——上调（如NB-DB01 200→500、MP-800 50→100）为控量/配给，下调（如NB-Pull 100→50、FW-80 200→100）为放宽；③未列入本表的SKU不满足价目表条件，申请行直接剔除。'])
wb.save(os.path.join(ATT, '附件03_大促备货价目与峰值MOQ表.xlsx'))

# =====================================================
# 附件04 客户信用与库存池快照
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客户信用'
sheet(ws, ['项目', '内容'], [
    ['客户编码', CUST['code']],
    ['客户名称', CUST['name']],
    ['信用等级', CUST['grade']],
    ['客户角色', CUST['role']],
    ['信用额度CNY', money(CREDIT_LIMIT)],
    ['在途应收CNY（截至2025-10-28）', money(IN_TRANSIT)],
    ['在途应收构成', '常规批发在途应收¥260,000.00＋早前大促预售在途应收¥210,000.00（峰值期多笔叠加）'],
    ['额度使用率（本单前）', f"{IN_TRANSIT / CREDIT_LIMIT * 100:.2f}%（470,000.00/600,000.00）"],
    ['账期内逾期记录', '无'],
    ['历史违约', '无'],
    ['信用备注', '额度使用率本单前已达78.33%；叠加本单订单总额后敞口超限，须按附件05临时上调规则审批'],
], [30, 90], '棉朵BloomBaby · 客户信用快照（截至2025-10-28）')

ws2 = wb.create_sheet('大促库存池快照')
pool_rows = []
for sku, name, price, moq_c, moq_p, wt, cat, note in [(p[0], p[1], p[2], p[3], p[4], p[5], p[6], p[7]) for p in PRICE]:
    d = POOL[sku]
    pool_rows.append([sku, name, d['avail'], f"{d['rate']*100:.0f}%", d['pool'], d['locked'], d['safe'], d['avail_pool']])
sheet(ws2,
      ['SKU编码', '商品名称', '可售库存(件)', '大促占比', '大促库存池(件)', '已预占(件)', '安全库存(件)', '可预占量(件)'],
      pool_rows, [12, 32, 12, 10, 14, 12, 12, 14],
      '棉朵BloomBaby · 双11大促库存池快照（快照日2025-10-28，锁定期至2025-11-15）',
      notes=['口径说明：库存池=可售库存×大促占比（纸尿裤70%/奶粉辅食60%/其他40%）；可预占量=库存池-已预占-安全库存；草稿确认后按有效行数量锁定，锁定期至2025-11-15。'])
wb.save(os.path.join(ATT, '附件04_客户信用与库存池快照.xlsx'))

# =====================================================
# 附件05 费用与回款参数
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '费用与回款参数'
sheet(ws, ['参数项', '代码', '数值', '说明/来源'], [
    ['国内干线物流费率', 'CNY/kg', '2.20', '按有效行毛重计费；每票最低消费800.00元'],
    ['物流最低消费', 'CNY/票', '800.00', '单票运费低于800元按800计'],
    ['大促仓储操作费率', 'CNY/件', '0.80', '按有效行总件数计'],
    ['提货装卸费', 'CNY/票', '500.00', '固定每票'],
    ['金额精度', '—', '0.01元', '所有CNY金额四舍五入至0.01元'],
    ['预付款比例', '订单总额比例', '50%', '订单确认后1个工作日内到账'],
    ['尾款比例', '订单总额比例', '50%', '发货前付清（预计发货日2025-11-03）'],
    ['大促备货单账期', '—', '不适用', '大促备货单不适用账期，须预付+尾款两段回款'],
    ['信用临时上调规则', '—', '敞口×110%', '超限时草稿标记"待审批"；临时额度=敞口金额×110%，期限至2025-11-15；审批链=销售总监初审+财务总监复核；预付款到账后生效'],
], [24, 16, 14, 80], '棉朵BloomBaby · 双11大促费用与回款参数（基准日2025-10-28）')

ws2 = wb.create_sheet('大促日历')
sheet(ws2, ['节点', '日期', '说明'], [
    ['价目表生效', '2025-10-20', 'BB-2025-11PRE大促备货价目表启用'],
    ['价目表截止', '2025-11-05', '价目表有效期止；此后申请按常规流程'],
    ['双11大促期', '2025-11-01~2025-11-11', '平台大促销售期，备货须大促前到仓'],
    ['库存池锁定截止', '2025-11-15', '草稿确认后库存池锁定期止，逾期释放'],
    ['客户申请交期', '2025-11-08', '备货须于大促前到达客户萧山仓'],
    ['临时额度建议期限', '2025-11-15', '信用临时上调额度有效期（至库存池锁定截止）'],
], [22, 26, 80], '棉朵BloomBaby · 双11大促日历（2025）')
wb.save(os.path.join(ATT, '附件05_费用与回款参数.xlsx'))

# =====================================================
# 交付物 双11大促备货订单草稿
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单头信息'
sheet(ws, ['项目', '内容'], [
    ['订单号(草稿)', SO_NO],
    ['状态', '草稿（未确认；不占用库存池与信用额度）'],
    ['客户编码', CUST['code']],
    ['客户名称', CUST['name'] + '（' + CUST['region'] + '）'],
    ['客户等级/渠道', CUST['grade'] + ' / ' + CUST['channel']],
    ['申请单号', RQ_NO + '（申请日2025-10-28）'],
    ['币种', 'CNY（国内计价，无汇率折算）'],
    ['交货方式', '门到门送货至客户萧山仓（国内干线，运费卖方承担计入订单）'],
    ['预计确认日', '2025-10-30（申请日+2个工作日）'],
    ['预计发货日', '2025-11-03'],
    ['预计到货日', '2025-11-08（=客户申请交期，大促前到仓）'],
    ['付款条款', '预付款50%（确认后1个工作日内，截止2025-10-31）+尾款50%（发货前付清，发货日2025-11-03）；不适用账期'],
    ['信用校验结论', f"待审批：在途应收{money(IN_TRANSIT)}+本单{money(ORDER_TOTAL)}=敞口{money(EXPOSURE)}>信用额度{money(CREDIT_LIMIT)}（超限{money(OVER_LIMIT)}，使用率{UTIL_RATE*100:.2f}%）；建议临时上调额度至{money(TEMP_LIMIT)}（敞口×110%），期限至2025-11-15"],
    ['适用价目表', 'BB-2025-11PRE（2025-10-20~2025-11-05）'],
    ['计价规则', f"折扣阶梯≥150,000→8%；物流=毛重{TOTAL_WT:.2f}kg×2.2；操作费=件数{TOTAL_PCS}×0.8；装卸500/票"],
], [18, 110], '双11大促备货订单草稿 · 订单头信息（' + SO_NO + '）')

ws2 = wb.create_sheet('明细与计价')
detail_rows = [[i + 1, v[0], v[1], v[2], money(v[3]), money(v[4])] for i, v in enumerate(VALID)]
sheet(ws2, ['序号', 'SKU', '商品名称', '数量(件)', '大促单价CNY', '金额CNY'],
      detail_rows + [
          ['', '折前货值CNY', '', VALID_QTY, '', money(PREF_VAL)],
          ['', '折扣档率', f'{DISC_RATE*100:.0f}%（折前货值≥150,000档）', '', '', ''],
          ['', '折扣金额CNY', '', '', '', money(DISC_AMT)],
          ['', '折后货值CNY', '', '', '', money(NET_VAL)],
      ], [6, 12, 32, 10, 14, 14],
      '双11大促备货订单草稿 · 明细与计价（有效行8行，申请12行剔除4行）')

ws3 = wb.create_sheet('费用与合计')
sheet(ws3, ['项目', '数值/口径', '金额CNY'], [
    ['有效行总件数', f'Σ数量={VALID_QTY}件', VALID_QTY],
    ['毛重kg', f'Σ数量×单位重量={TOTAL_WT:.2f}', f'{TOTAL_WT:.2f}'],
    ['国内干线物流费', f'毛重{TOTAL_WT:.2f}kg×2.2元/kg={money(FREIGHT)}（≥最低消费800.00）', money(FREIGHT)],
    ['大促仓储操作费', f'件数{TOTAL_PCS}×0.8元/件', money(OPS_FEE)],
    ['提货装卸费', '固定每票', money(LOAD_FEE)],
    ['折后货值', f'折前{money(PREF_VAL)}-折扣{money(DISC_AMT)}', money(NET_VAL)],
    ['订单总额CNY', '折后货值+物流费+操作费+装卸费', money(ORDER_TOTAL)],
    ['应收说明', 'CNY计价，无汇率折算；应收=订单总额', money(ORDER_TOTAL)],
], [18, 60, 16], '双11大促备货订单草稿 · 费用与合计')

ws4 = wb.create_sheet('回款计划')
sheet(ws4, ['款项', '金额CNY', '占比', '计划到账/截止', '说明'], [
    ['预付款', money(DEPOSIT_AMT), '50%', '2025-10-31（订单确认后1个工作日内，确认日2025-10-30）', '确认后支付，库存池锁定生效前提'],
    ['尾款', money(FINAL_AMT), '50%', '2025-11-02（发货前付清，发货日2025-11-03）', '发货前付清'],
    ['合计', money(ORDER_TOTAL), '100%', '—', '与订单总额一致'],
], [12, 16, 8, 56, 40], '双11大促备货订单草稿 · 回款计划')

ws5 = wb.create_sheet('校验与剔除说明')
check_rows = [
    ['价目表有效期', '通过', f"下单日2025-10-28在BB-2025-11PRE有效期2025-10-20~2025-11-05内"],
    ['峰值MOQ校验', '1行剔除', f"MP-800申请80<峰值MOQ100（常规50，大促上调）；CM-90申请8<MOQ10；其余8行均≥峰值MOQ（NB-Pull 80≥峰值放宽50、FW-80 800≥峰值放宽100）"],
    ['库存池校验', '1行剔除', f"NB-DB01申请1200>可预占100（池5600-已预占5300-安全200）；其余8行可预占≥申请（NB-DB02余量70、BS-4P与TY-Set恰等于申请量边界通过）"],
    ['信用校验', '超限→待审批', f"在途应收{money(IN_TRANSIT)}+本单{money(ORDER_TOTAL)}=敞口{money(EXPOSURE)}>额度{money(CREDIT_LIMIT)}，超限{money(OVER_LIMIT)}，使用率{UTIL_RATE*100:.2f}%"],
]
exc_rows = [[e[0], e[1], e[2], e[3]] for e in EXCLUDED]
sheet(ws5, ['校验项', '结果', '说明'], check_rows,
      [14, 14, 110], '双11大促备货订单草稿 · 四项校验结果')
ws5b = wb.create_sheet('剔除行明细')
sheet(ws5b, ['SKU', '商品名称', '申请数量(件)', '剔除原因'], exc_rows,
      [12, 34, 14, 90],
      '双11大促备货订单草稿 · 剔除行明细（4行，均不参与任何合计）',
      notes=['判例①峰值期库存不足：NB-DB01大促库存池已预占5300/池5600，可预占仅100件<申请1200件，整行剔除不部分履行；判例②信用额度临时上调审批：敞口618,888.00超限18,888.00，草稿标记待审批，建议临时额度680,776.80（敞口×110%）至2025-11-15。'])

ws6 = wb.create_sheet('口径与说明')
sheet(ws6, ['项目', '说明'], [
    ['价格口径', '大促备货单价=常规B2B价×大促折让已固化于价目表；折扣阶梯按折前货值取最高档（≥150,000→8%），金额四舍五入至0.01元'],
    ['峰值MOQ口径', '大促接单期一律按附件03峰值MOQ列判定；上调SKU（NB-DB01/MP-800）防超卖，下调SKU（NB-Pull/FW-80）放宽拉动，以峰值列为准'],
    ['库存池口径', '库存池=可售库存×大促占比（纸尿裤70%/奶粉辅食60%/其他40%）；可预占=池-已预占-安全库存；申请>可预占整行剔除；草稿确认后锁定至2025-11-15'],
    ['费用口径', f"物流=毛重{TOTAL_WT:.2f}kg×2.2={money(FREIGHT)}（≥最低800）；操作费=件数{TOTAL_PCS}×0.8={money(OPS_FEE)}；装卸={money(LOAD_FEE)}/票；订单总额={money(ORDER_TOTAL)}"],
    ['信用口径', f"敞口=在途应收{money(IN_TRANSIT)}+本单{money(ORDER_TOTAL)}={money(EXPOSURE)}>额度{money(CREDIT_LIMIT)}；临时额度建议={money(EXPOSURE)}×110%={money(TEMP_LIMIT)}，期限至2025-11-15，预付款到账后生效"],
    ['回款口径', f"预付款50%={money(DEPOSIT_AMT)}（2025-10-31前）+尾款50%={money(FINAL_AMT)}（2025-11-02发货前）；大促备货单不适用账期"],
    ['剔除口径', '申请单12行中4行剔除（BB-CYB不在价目表、MP-800低于峰值MOQ100、CM-90低于MOQ10、NB-DB01库存池不足），剔除行不参与折前货值/毛重/件数/合计；草稿仅含8个有效行'],
    ['草稿性质', '本文件为订单草稿，未确认前不占用库存池与信用额度；确认后按预付/尾款计划回款并锁定库存池，预计2025-11-03发货、2025-11-08到货'],
], [16, 110], '双11大促备货订单草稿 · 口径与说明')
wb.save(os.path.join(DEL, '双11大促备货订单草稿_SO-2025-1028-001.xlsx'))

# ============ stats.json ============
stats = dict(
    customer=dict(code=CUST['code'], name=CUST['name'], grade=CUST['grade'], channel=CUST['channel']),
    order=dict(rq_no=RQ_NO, so_no=SO_NO, apply_date='2025-10-28', confirm_date='2025-10-30',
               ship_date='2025-11-03', arrival_date='2025-11-08', currency='CNY'),
    promo=dict(price_valid='2025-10-20~2025-11-05', promo_period='2025-11-01~2025-11-11',
               pool_lock_end='2025-11-15'),
    lines=dict(request_rows=REQ_TOTAL_SKU, request_qty=REQ_TOTAL_QTY,
               valid_rows=len(VALID), valid_qty=VALID_QTY, excluded_rows=len(EXCLUDED),
               excluded_qty=REQ_TOTAL_QTY - VALID_QTY),
    pricing=dict(pref_value=money(PREF_VAL), disc_rate=f'{DISC_RATE*100:.0f}%',
                 disc_amt=money(DISC_AMT), net_value=money(NET_VAL),
                 tiers='≥300,000→12% / ≥150,000→8% / ≥80,000→5% / ≥30,000→3% / 其他0%'),
    fees=dict(total_pcs=TOTAL_PCS, total_wt=f'{TOTAL_WT:.2f}',
              freight=money(FREIGHT), ops_fee=money(OPS_FEE), load_fee=money(LOAD_FEE),
              fees_total=money(FEES), order_total=money(ORDER_TOTAL)),
    credit=dict(limit=money(CREDIT_LIMIT), in_transit=money(IN_TRANSIT),
                exposure=money(EXPOSURE), over_limit=money(OVER_LIMIT),
                util_rate=f'{UTIL_RATE*100:.2f}%', temp_limit=money(TEMP_LIMIT),
                temp_rule='敞口×110%', temp_until='2025-11-15',
                verdict='超限→草稿标记待审批+临时上调审批建议'),
    payment=dict(deposit_rate='50%', deposit_amt=money(DEPOSIT_AMT),
                 deposit_deadline='2025-10-31',
                 final_rate='50%', final_amt=money(FINAL_AMT),
                 final_deadline='2025-11-02（发货前，发货日2025-11-03）'),
    cases=dict(
        peak_moq_up=['NB-DB01 常规200→峰值500（爆款控量）', 'MP-800 常规50→峰值100（奶粉配给）'],
        peak_moq_down=['NB-Pull 常规100→峰值50（放宽）', 'FW-80 常规200→峰值100（放宽）'],
        inventory_shortage='NB-DB01 可售8000×70%=池5600-已预占5300-安全200=可预占100<申请1200→整行剔除',
        credit_temp_increase=f'敞口{money(EXPOSURE)}>额度{money(CREDIT_LIMIT)}，建议临时额度{money(TEMP_LIMIT)}至2025-11-15'),
    valid=[dict(sku=v[0], qty=v[2], price=money(v[3]), amount=money(v[4])) for v in VALID],
    excluded=[dict(sku=e[0], qty=e[2], reason=e[3]) for e in EXCLUDED],
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('\nFILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:', f)
for f in sorted(os.listdir(DEL)): print(' del:', f)
print(' stats:', os.path.join(TMP, 'stats.json'))
print(' KEY: 折前', money(PREF_VAL), '| 折扣', f'{DISC_RATE*100:.0f}%', money(DISC_AMT),
      '| 折后', money(NET_VAL), '| 总额', money(ORDER_TOTAL),
      '| 敞口', money(EXPOSURE), '| 临时额度', money(TEMP_LIMIT),
      '| valid', len(VALID), 'excl', len(EXCLUDED))
