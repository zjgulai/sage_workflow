#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057740146675510 · 门店促销执行工作流/解析门店促销规则
场景：总部下发《门店Q4促销执行方案》，门店运营专员须在2025-11-03前完成
规则解析，输出《门店促销规则解析表》：将促销方案条款解析为结构化规则、
处理叠加冲突与歧义、标注底价触发点、完成示例核算。
产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys_path_added = False
import sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave96_common as W

ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

HDR_FILL = PatternFill('solid', fgColor='1F4E79'); HDR_FONT = Font(color='FFFFFF', bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color='1F4E79'); NOTE_FONT = Font(size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def sheet_title(ws, text, note=''):
    ws.cell(1,1,text).font = TITLE_FONT
    if note: ws.cell(2,1,note).font = NOTE_FONT
    return 4

def put_table(ws, r0, headers, rows, widths=None):
    for j,h in enumerate(headers,1):
        c=ws.cell(r0,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN
        c.alignment=Alignment(wrap_text=True, vertical='center', horizontal='center')
    for i,row in enumerate(rows):
        for j,v in enumerate(row,1):
            c=ws.cell(r0+1+i,j,v); c.border=THIN; c.alignment=WRAP
            if isinstance(v,(int,float)) and not isinstance(v,bool): c.number_format='#,##0.00'
    if widths:
        for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    return r0+1+len(rows)

FX = W.FX
SKUS = W.SKUS; SKU = W.SKU; STORES = W.STORES; CATS = W.CATS
CN_ONLY = W.CN_ONLY

# ============ SKU门店状态（附件02） ============
# (store, sku) -> (应售, 状态, 说明)；默认应售+在售
STATUS_OVERRIDE = {
 ('SH','BB-1100'):('是','清仓','老款双人车清仓，售完即止；清仓价显著标识'),
 ('SH','NB-DB02'):('是','临期冻结','效期剩余约5个月，按门店规则冻结不可售'),
 ('CD','SW-01'):('是','清仓','睡袋季末清仓'),
 ('LA','FM-02'):('是','下架整改','抽检包装印刷偏差，待质检放行'),
 ('SEA','CM-90'):('是','下架整改','床垫抽检待复核，整批暂停销售'),
 ('SEA','MP-60'):('是','临期冻结','效期剩余约5个月，冻结待退'),
 ('AUS','BS-300'):('是','临期冻结','效期剩余约4个月，冻结待退'),
 ('AUS','TK-Xmas'):('是','清仓','圣诞积木季末清仓'),
}

def assort_status(store_code, sku_code):
    """返回 (应售, 状态, 说明)"""
    in_scope = W.in_assort(sku_code, store_code)
    if not in_scope:
        return ('否','—','北美门店暂未引进')
    st, status, note = STATUS_OVERRIDE.get((store_code, sku_code), ('是','在售',''))
    return (st, status, note)

# ============ 促销方案条款（附件01） ============
# 活动定义
ACTS = [
 ('ACT-01','双11门店狂欢节','2025-11-08~2025-11-21','全部5店应售SKU','总部大促'),
 ('ACT-02','黑五预热·大件福利周','2025-11-24~2025-11-27','全部5店应售SKU','总部大促'),
 ('ACT-03','黑五门店盛典','2025-11-28~2025-12-02','全部5店应售SKU','总部大促'),
 ('ACT-04','圣诞季亲子好物节','2025-12-10~2025-12-25','全部5店应售SKU','季节活动'),
 ('ACT-05','年货节预热·新年焕新','2026-01-05~2026-01-09','全部5店应售SKU','季节活动'),
 ('ACT-06','月度会员日','每月15日（本期11-15、12-15）','会员SKU（全部应售SKU会员可享）','常规会员'),
]
# 执行规则条款 P-01~P-15
CLAUSES = [
 ('P-01','适用范围','促销活动适用于全部5店应售SKU，以门店应售清单（附件02）为准；应售范围外SKU不参与任何活动。SKU状态为临期冻结/下架整改的不得参与任何促销；清仓品可参与折扣类活动但须显著标识「清仓价」，且不参与满减门槛累计与买赠活动'),
 ('P-02','折扣基数与满减门槛','折扣价=吊牌零售价×折扣率（国内店用CNY吊牌价、北美店用USD吊牌价）。满减门槛按「参与活动商品吊牌价合计」判断，不含赠品金额、不含已优惠订单金额，折扣品按其吊牌价计入门槛'),
 ('P-03','活动优惠明细','ACT-01双11：全场满300减50/满600减120/满1000减220（按P-02门槛口径）；耗材类+洗护类8折。ACT-02黑五预热：出行类9折。ACT-03黑五：全场满500减80；玩具类85折。ACT-04圣诞季：玩具类+家居类85折；TK-Xmas买一赠一（每店每日限10组先到先得）。ACT-05年货节：出行类满2000减300；耗材类纸尿裤（NB-DB01/NB-DB02/NB-Pull）买二赠一。ACT-06会员日：会员专享9.5折（全部应售SKU会员可享）'),
 ('P-04','叠加规则','同一订单内满减与折扣可叠加，计算顺序为先折扣后满减；满减门槛按P-02吊牌价合计判断，不受折扣影响。同一SKU同时命中多个折扣活动时，取折后价最低者（不叠加折扣率）。买赠活动商品不再叠加折扣'),
 ('P-05','会员价规则','会员专享价与促销价从低（不叠加）；会员日与大促同日时（如11-15双11期、12-15圣诞季内），会员SKU同时命中两类优惠的按「促销折后价 vs 会员价9.5折」取低，满减照常执行；会员积分按实际成交价1%累计'),
 ('P-06','赠品规则','满赠/买赠赠品为方案指定SKU或等价耗材；每店每日限量先到先得，赠品按门店库存台账核销；赠品不计销售额、不计满减门槛；赠品售罄即止并在店内公告'),
 ('P-07','排除项','SKU状态为临期冻结/下架整改的不得参与任何促销（含折扣、满减、买赠）；清仓品可参与折扣类活动（须显著标识清仓价），不参与满减门槛累计、不参与买赠活动'),
 ('P-08','价格保护与底价','任何促销成交价不得低于该SKU促销底价（附件03）；POS系统对低于底价的手动改价自动拦截；确需低于底价的须商品中心书面审批并留档'),
 ('P-09','时间口径','活动按门店当地时间自然日计算；门店店休日不计活动日；跨天订单按下单时间所属自然日判定活动归属'),
 ('P-10','核销与退货','促销价由POS按活动时段与SKU自动识别核销；促销商品退货按实付金额退还；赠品退货须退回赠品，否则按赠品吊牌价补差'),
 ('P-11','库存联动','促销SKU门店可用库存<安全库存5件时，门店可申请暂停该SKU活动库存扣减并转入常规销售；赠品每日限量以赠品台账核销数为准'),
 ('P-12','报备与价格保护','门店不得自建促销、不得擅自改价；所有折扣以总部方案为准；违规改价纳入门店月度考核并通报区域运营'),
 ('P-13','数据报送','门店须于每日22:00前报送当日促销销售数据（活动销售额/折扣销售额/件数/毛利额/赠品核销数），逾期视为未执行并预警'),
 ('P-14','特殊条款','TK-Xmas买一赠一每店每日限10组先到先得；纸尿裤买二赠一赠品为同SKU第二件；北美店SKU底价按USD计、国内店按CNY计（附件03已列示两种币种底价）'),
 ('P-15','价格口径','国内店CNY吊牌价=USD建议零售价×7.10取整；北美店USD吊牌价=USD建议零售价；CNY促销底价=USD底价×7.10取整（附件03已列示）'),
]

# ============ 解析规范 PAR-01~08（附件04） ============
PARS = [
 ('PAR-01','输出字段','每条解析规则须包含字段：规则编号（自编R-xx）、来源条款编号（P-xx）、促销活动编码（ACT-xx或「通用」）、规则类型（折扣/满减/买赠/会员/排除/叠加/底价/时间/核销/报备）、适用门店、适用品类或SKU、时间窗、折扣方式、折扣值、门槛条件、赠品规则、排除项、叠加关系、执行口径、核算示例（如适用）'),
 ('PAR-02','规则粒度','每个活动的每种优惠形式（折扣/满减/买赠/会员）拆为独立规则行；同一条款含多种优惠形式或多档门槛的拆多行；通用条款（P-04~P-15）各为一条规则'),
 ('PAR-03','折扣基数','折扣价=吊牌零售价×折扣率；国内店用CNY吊牌价、北美店用USD吊牌价（P-15）；折扣率换算：9折=×0.9、85折=×0.85、8折=×0.8、会员9.5折=×0.95'),
 ('PAR-04','满减口径','满减门槛按「参与活动商品吊牌价合计」判断（P-02）：含折扣品吊牌价、不含赠品、不含已优惠订单；清仓品不计入门槛（P-07）；减免额按门槛档直接扣除，扣除顺序在折扣之后（P-04）'),
 ('PAR-05','叠加优先级','同一SKU多折扣取折后价最低者（不叠加折扣率）；满减与折扣可叠加（先折扣后满减）；会员价与促销价从低不叠加；买赠商品不再叠加折扣；会员日与大促同日按P-05取低+满减照常'),
 ('PAR-06','底价约束','任何成交价<促销底价时按底价成交（P-08）；解析表须对每个折扣规则标注是否触发底价及触发SKU清单'),
 ('PAR-07','时间判定','活动按门店当地自然日（P-09）；店休日不计；跨天订单按下单时间判定；会员日每月15日固定，若15日为店休则顺延至最近营业日'),
 ('PAR-08','核算示例','须对≥3个示例场景完成价格核算，展示完整链条：适用活动判定→折扣计算→底价校验→满减扣除→会员从低→实付金额；示例须覆盖折扣触底价、满减叠加、买赠、会员日重叠至少各一例'),
]

# ============ 促销底价表（附件03数据） ============
def price_rows():
    rows = []
    for s in SKUS:
        code = s[0]
        usd_list = W.SKU_FLOOR[code]
        floor_usd, floor_cny = usd_list[0], usd_list[1]
        list_usd = s[4]
        list_cny = W.cny_price(code)
        rows.append((code, s[1], s[2], s[3], list_usd, list_cny, floor_usd, floor_cny,
                     round(floor_usd/list_usd, 4), usd_list[2]))
    return rows
PRICE_ROWS = price_rows()

# ============ 底价触发核查（折扣价<底价的SKU） ============
# 对每个折扣活动计算折后价并对比底价
def check_floor(sku_code, disc_rate, currency='CNY'):
    """返回 (折后价, 底价, 是否触发底价, 成交价)"""
    pr = next(r for r in PRICE_ROWS if r[0]==sku_code)
    if currency == 'CNY':
        list_p, floor_p = pr[5], pr[7]
    else:
        list_p, floor_p = pr[4], pr[6]
    promo = round(list_p * disc_rate, 2)
    final = max(promo, floor_p)
    return promo, floor_p, promo < floor_p, final

FLOOR_CHECKS = []
# ACT-01 耗材+洗护8折（CNY）
for sku in ['NB-DB01','NB-DB02','NB-Pull','FW-80','BS-300','CM-50']:
    promo, floor, trig, final = check_floor(sku, 0.8, 'CNY')
    FLOOR_CHECKS.append(('ACT-01','耗材/洗护8折', sku, promo, floor, trig, final))
# ACT-02 出行9折（CNY示例+USD）
for sku in ['BB-1000','BB-1100','CS-200','MB-300','HT-01']:
    promo, floor, trig, final = check_floor(sku, 0.9, 'CNY')
    FLOOR_CHECKS.append(('ACT-02','出行9折(CNY)', sku, promo, floor, trig, final))
    promo_u, floor_u, trig_u, final_u = check_floor(sku, 0.9, 'USD')
    FLOOR_CHECKS.append(('ACT-02','出行9折(USD)', sku, promo_u, floor_u, trig_u, final_u))
# ACT-03/04 玩具85折、家居85折（CNY）
for sku in ['TK-100','SW-60','TK-Xmas','BS-4P','CM-90','MP-60','NP-01','SW-01']:
    promo, floor, trig, final = check_floor(sku, 0.85, 'CNY')
    FLOOR_CHECKS.append(('ACT-03/04','玩具/家居85折(CNY)', sku, promo, floor, trig, final))
# ACT-06 会员9.5折（CNY抽样）
for sku in ['NB-DB01','BF-150','TK-100','BB-1000']:
    promo, floor, trig, final = check_floor(sku, 0.95, 'CNY')
    FLOOR_CHECKS.append(('ACT-06','会员9.5折(CNY)', sku, promo, floor, trig, final))
TRIGGERS = [f for f in FLOOR_CHECKS if f[5]]

# ============ 示例核算（PAR-08） ============
# 场景1: SH店 2025-11-10 双11期，NB-DB01×4+BF-150×1
# NB-DB01 CNY吊牌70, 8折=56<底价57→57; BF-150 CNY吊牌63无折扣
# 吊牌合计门槛=4×70+63=343≥300→满300减50; 折后合计=4×57+63=291; 实付=291-50=241
EX1 = dict(store='上海体验店', date='2025-11-10', act='ACT-01双11',
           items=[('NB-DB01','纸尿裤日用NB','耗材类',4,70,0.8,57,57),('BF-150','防胀气奶瓶150ml','喂养类',1,63,None,None,63)],
           threshold_base=4*70+63, threshold=300, minus=50,
           disc_total=4*57+63, pay=4*57+63-50)
# 场景2: LA店 2025-11-25 黑五预热，BB-1000×1 出行9折USD
# 199×0.9=179.1≥底价160→179.1
EX2 = dict(store='洛杉矶门店', date='2025-11-25', act='ACT-02黑五预热',
           items=[('BB-1000','轻便婴儿车','出行类',1,199.0,0.9,160.0,179.10)],
           threshold_base=None, threshold=None, minus=0,
           disc_total=179.10, pay=179.10)
# 场景3: SH店 2025-12-12 圣诞季，TK-Xmas×1 买一赠一 + BS-4P×1 家居85折
# TK-Xmas买赠: 付1件248得2件(不叠85折); BS-4P 283×0.85=240.55≥227
# 实付=248+240.55=488.55
EX3 = dict(store='上海体验店', date='2025-12-12', act='ACT-04圣诞季',
           items=[('TK-Xmas','圣诞主题积木','玩具类',1,248,None,'买赠',248),('BS-4P','婴儿床品4件套','家居类',1,283,0.85,227,240.55)],
           threshold_base=None, threshold=None, minus=0,
           disc_total=488.55, pay=488.55)
# 场景4: SH店 2025-12-15 会员日+圣诞季重叠，会员买BS-4P×1
# 圣诞家居85折=240.55 vs 会员9.5折=283×0.95=268.85 → 从低240.55; 底价227✓
EX4 = dict(store='上海体验店', date='2025-12-15', act='ACT-06会员日+ACT-04圣诞季',
           items=[('BS-4P','婴儿床品4件套','家居类',1,283,0.85,227,240.55)],
           member_price=round(283*0.95,2),
           threshold_base=None, threshold=None, minus=0,
           disc_total=240.55, pay=240.55)

EXAMPLES = [EX1, EX2, EX3, EX4]

# ============ 附件01 促销方案原文 =================
wb = Workbook()
ws = wb.active; ws.title = '促销活动定义'
ws.cell(1,1,'棉朵BloomBaby · 门店促销 · 附件01 门店Q4促销执行方案（总部下发原文）').font = TITLE_FONT
ws.cell(2,1,'版本：2025-10-28｜适用范围：全部5店（SH/CD/LA/SEA/AUS）｜执行期：2025-11-08~2026-01-09').font = NOTE_FONT
ws.append([]); ws.append(['一、促销活动定义']); ws.cell(ws.max_row,1).font=Font(bold=True)
put_table(ws, ws.max_row+1, ['活动编码','活动名称','时间窗','适用范围','活动类型'],
          [list(a) for a in ACTS], [10,22,32,40,12])
ws2 = wb.create_sheet('执行规则条款')
ws2.cell(1,1,'门店Q4促销执行方案——执行规则条款（P-01~P-15）').font = TITLE_FONT
ws2.cell(2,1,'条款编号供解析引用；门店运营须将全部条款解析为可执行规则（附件04 PAR规范）').font = NOTE_FONT
put_table(ws2, 4, ['条款编号','条款类别','条款内容'],
          [list(c) for c in CLAUSES], [10,16,120])
for row in ws2.iter_rows(min_row=5, max_row=4+len(CLAUSES)):
    for c in row: c.alignment = WRAP
for col,w in zip('ABC',[10,16,120]): ws2.column_dimensions[col].width=w
wb.save(f'{ATT}/附件01_门店Q4促销方案原文.xlsx')

# ============ 附件02 门店品类适用范围 =================
wb = Workbook(); ws = wb.active; ws.title = '应售与状态矩阵'
ws.cell(1,1,'棉朵BloomBaby · 门店促销 · 附件02 门店SKU应售范围与当前状态（2025-11-01）').font = TITLE_FONT
ws.cell(2,1,'口径：应售=该店月度应售清单口径（与门店月度经营清单一致）；当前状态∈{在售,清仓,临期冻结,下架整改,停售}；'
              'CN-only SKU（HT-01/SW-01/BB-Rain/CM-Winter）仅国内店SH/CD应售；状态为临期冻结/下架整改的SKU不得参与任何促销（P-07）').font = NOTE_FONT
rows = []
for st in STORES:
    sc = st[0]
    for sku in SKUS:
        assort, status, note = assort_status(sc, sku[0])
        rows.append([st[1], sc, sku[0], sku[1], sku[2], sku[3], assort, status, note if note else '—'])
put_table(ws, 4, ['门店','门店编码','SKU编码','商品名称','门店品类','一级类目','应售','当前状态','状态说明'],
          rows, [26,10,10,22,10,10,8,12,44])
for row in ws.iter_rows(min_row=5, max_row=4+len(rows)):
    for c in row: c.alignment = WRAP
wb.save(f'{ATT}/附件02_门店品类适用范围.xlsx')

# ============ 附件03 SKU促销底价与毛利红线 =================
wb = Workbook(); ws = wb.active; ws.title = 'SKU底价表'
ws.cell(1,1,'棉朵BloomBaby · 门店促销 · 附件03 SKU促销底价与毛利红线（2025-10）').font = TITLE_FONT
ws.cell(2,1,'口径：CNY吊牌价=USD建议零售价×7.10取整（P-15）；USD吊牌价=USD建议零售价；'
              '促销底价=该SKU允许的最低成交价，任何促销成交价不得低于底价（P-08）；'
              '毛利红线=底价/吊牌价比例，全部SKU统一约82折红线（大件略宽）').font = NOTE_FONT
hdr = ['SKU编码','商品名称','门店品类','一级类目','USD吊牌价','CNY吊牌价','USD促销底价','CNY促销底价','底价/吊牌(USD)','毛利红线说明']
put_table(ws, 4, hdr, [list(r) for r in PRICE_ROWS], [10,22,10,10,12,12,13,13,14,26])
for row in ws.iter_rows(min_row=5, max_row=4+len(PRICE_ROWS)):
    for c in row: c.alignment = WRAP
ws.append([])
ws.append(['应售范围说明','HT-01/SW-01/BB-Rain/CM-Winter 4个SKU仅国内店SH/CD应售（北美店无此SKU，不适用底价校验）'])
for col,w in zip('ABCDEFGHIJ',[10,22,10,10,12,12,13,13,14,26]): ws.column_dimensions[col].width=w
wb.save(f'{ATT}/附件03_SKU促销底价与毛利红线.xlsx')

# ============ 附件04 促销规则解析规范 =================
wb = Workbook(); ws = wb.active; ws.title = '解析规范'
ws.cell(1,1,'棉朵BloomBaby · 门店促销 · 附件04 门店促销规则解析规范（PAR-01~08）').font = TITLE_FONT
ws.cell(2,1,'用途：门店运营将促销方案条款（附件01 P-01~15）解析为结构化规则表的字段与口径规范').font = NOTE_FONT
put_table(ws, 4, ['规范编号','规范名称','规范内容'],
          [list(p) for p in PARS], [10,16,120])
for row in ws.iter_rows(min_row=5, max_row=4+len(PARS)):
    for c in row: c.alignment = WRAP
for col,w in zip('ABC',[10,16,120]): ws.column_dimensions[col].width=w
wb.save(f'{ATT}/附件04_促销规则解析规范.xlsx')

# ================= deliverable《门店促销规则解析表》 =================
wb = Workbook()

# Sheet1 规则解析总表
ws = wb.active; ws.title = '规则解析总表'
ws.cell(1,1,'棉朵BloomBaby · 门店促销 —— 《门店Q4促销规则解析表》').font = TITLE_FONT
ws.cell(2,1,'解析基准日2025-11-03｜依据：附件01 P-01~15条款 + 附件04 PAR-01~08规范｜共解析22条原子规则').font = NOTE_FONT
hdr = ['规则编号','来源条款','活动编码','规则类型','适用门店','适用品类/SKU','时间窗','折扣方式','折扣值','门槛条件','赠品规则','排除项','叠加关系','执行口径']
RULE_ROWS = [
 ['R-01','P-03','ACT-01','满减','全部5店','全部应售SKU','2025-11-08~11-21','满减','满300减50','参与活动商品吊牌价合计≥300元','—','清仓品不计门槛','可与折扣叠加（先折扣后满减）','POS按吊牌合计自动判定门槛档'],
 ['R-02','P-03','ACT-01','满减','全部5店','全部应售SKU','2025-11-08~11-21','满减','满600减120','吊牌价合计≥600元','—','清仓品不计门槛','可与折扣叠加','同上，取最高达成档'],
 ['R-03','P-03','ACT-01','满减','全部5店','全部应售SKU','2025-11-08~11-21','满减','满1000减220','吊牌价合计≥1000元','—','清仓品不计门槛','可与折扣叠加','同上'],
 ['R-04','P-03','ACT-01','折扣','全部5店','耗材类+洗护类','2025-11-08~11-21','折扣','8折（×0.8）','—','—','临期冻结/下架整改SKU除外','同SKU多折扣取最低','折后价=吊牌×0.8，低于底价按底价（R-16）'],
 ['R-05','P-03','ACT-02','折扣','全部5店','出行类','2025-11-24~11-27','折扣','9折（×0.9）','—','—','临期冻结/下架整改除外','同SKU多折扣取最低','折后价=吊牌×0.9'],
 ['R-06','P-03','ACT-03','满减','全部5店','全部应售SKU','2025-11-28~12-02','满减','满500减80','吊牌价合计≥500元','—','清仓品不计门槛','可与折扣叠加','POS自动判定'],
 ['R-07','P-03','ACT-03','折扣','全部5店','玩具类','2025-11-28~12-02','折扣','85折（×0.85）','—','—','临期冻结/下架整改除外','同SKU多折扣取最低','折后价=吊牌×0.85'],
 ['R-08','P-03','ACT-04','折扣','全部5店','玩具类','2025-12-10~12-25','折扣','85折（×0.85）','—','—','临期冻结/下架整改除外','同SKU多折扣取最低','折后价=吊牌×0.85'],
 ['R-09','P-03','ACT-04','折扣','全部5店','家居类','2025-12-10~12-25','折扣','85折（×0.85）','—','—','临期冻结/下架整改除外','同SKU多折扣取最低','折后价=吊牌×0.85'],
 ['R-10','P-03/P-14','ACT-04','买赠','全部5店','TK-Xmas','2025-12-10~12-25','买一赠一','付1件得2件','—','赠品=同SKU第2件','清仓品不参与买赠（P-07）；临期冻结/下架整改除外','买赠商品不再叠加折扣（P-04）','每店每日限10组先到先得，赠品按台账核销'],
 ['R-11','P-03','ACT-05','满减','全部5店','出行类','2026-01-05~01-09','满减','满2000减300','吊牌价合计≥2000元','—','清仓品不计门槛','可与折扣叠加','POS自动判定'],
 ['R-12','P-03/P-14','ACT-05','买赠','全部5店','耗材类纸尿裤（NB-DB01/NB-DB02/NB-Pull）','2026-01-05~01-09','买二赠一','买2件赠1件','—','赠品=同SKU第3件','临期冻结/下架整改除外','买赠商品不再叠加折扣','赠品为同SKU第三件，按台账核销'],
 ['R-13','P-03/P-05','ACT-06','会员折扣','全部5店','全部应售SKU（会员）','每月15日（11-15、12-15）','会员专享','9.5折（×0.95）','会员身份核验','—','临期冻结/下架整改除外','与促销价从低不叠加（P-05）','会员价=吊牌×0.95，会员日与大促同日取低+满减照常'],
 ['R-14','P-01/P-07','通用','排除','全部5店','临期冻结/下架整改SKU','全活动期','—','—','—','—','临期冻结/下架整改SKU不得参与任何促销','—','系统按SKU状态自动拦截促销价'],
 ['R-15','P-01/P-07','通用','排除','全部5店','清仓品','全活动期','—','—','—','—','清仓品可参与折扣（须标识清仓价），不参与满减门槛累计与买赠','—','清仓价显著标识，满减门槛计算剔除清仓品吊牌价'],
 ['R-16','P-08','通用','底价','全部5店','全部应售SKU','全活动期','底价保护','成交价≥促销底价','—','—','—','—','低于底价按底价成交；手动改价须商品中心审批'],
 ['R-17','P-04/P-05','通用','叠加','全部5店','全部应售SKU','全活动期','叠加优先级','—','—','—','—','—','多折扣取最低；满减+折扣可叠加；会员价从低；买赠不叠加','计算顺序：折扣→底价校验→满减扣除→会员从低'],
 ['R-18','P-09','通用','时间','全部5店','全部应售SKU','全活动期','时间口径','—','—','—','—','—','—','按门店当地自然日；店休日不计；跨天按下单时间'],
 ['R-19','P-06/P-14','通用','赠品','全部5店','赠品SKU','全活动期','赠品规则','—','—','赠品为指定SKU/等价耗材','—','—','赠品不计销售额不计门槛；每日限量先到先得；售罄即止公告'],
 ['R-20','P-10','通用','核销','全部5店','促销商品','全活动期','退货口径','—','—','—','—','—','—','退货按实付金额；赠品退货须退回否则按吊牌价补差'],
 ['R-21','P-12','通用','报备','全部5店','全部SKU','全活动期','价格保护','—','—','—','—','—','—','门店不得自建促销/擅自改价；违规改价纳入考核'],
 ['R-22','P-13','通用','报备','全部5店','促销数据','每日','数据报送','—','—','—','—','—','—','每日22:00前报送活动销售额/折扣额/件数/毛利额/赠品核销数'],
]
put_table(ws, 4, hdr, RULE_ROWS, [9,10,12,9,10,30,20,10,14,26,30,30,30,44])
for row in ws.iter_rows(min_row=5, max_row=4+len(RULE_ROWS)):
    for c in row: c.alignment = WRAP
for col,w in zip('ABCDEFGHIJKLMN',[9,10,12,9,10,30,20,10,14,26,30,30,30,44]): ws.column_dimensions[col].width=w

# Sheet2 活动-规则映射
ws = wb.create_sheet('活动规则映射')
ws.cell(1,1,'促销活动×解析规则映射与时间窗校验').font = TITLE_FONT
ws.cell(2,1,'口径：每活动列示其包含的规则编号；时间窗重叠已按P-05/P-09处理').font = NOTE_FONT
hdr = ['活动编码','活动名称','时间窗','包含规则','优惠形式','适用品类','备注']
rows = [
 ['ACT-01','双11门店狂欢节','2025-11-08~11-21','R-01/R-02/R-03/R-04','满减3档+品类8折','全部应售SKU；耗材+洗护8折','11-15会员日与本活动重叠→P-05取低'],
 ['ACT-02','黑五预热·大件福利周','2025-11-24~11-27','R-05','出行9折','出行类','与ACT-03间11-28无缝衔接'],
 ['ACT-03','黑五门店盛典','2025-11-28~12-02','R-06/R-07','满500减80+玩具85折','全部应售SKU；玩具85折',''],
 ['ACT-04','圣诞季亲子好物节','2025-12-10~12-25','R-08/R-09/R-10','玩具+家居85折+TK-Xmas买赠','玩具类/家居类；TK-Xmas买赠','12-15会员日与本活动重叠→P-05取低；TK-Xmas买赠限10组/日'],
 ['ACT-05','年货节预热·新年焕新','2026-01-05~01-09','R-11/R-12','出行满2000减300+纸尿裤买二赠一','出行类；NB-DB01/02/NB-Pull',''],
 ['ACT-06','月度会员日','每月15日（11-15/12-15）','R-13','会员9.5折','全部应售SKU（会员）','与大促重叠日按P-05取低+满减照常'],
]
put_table(ws, 4, hdr, rows, [10,22,30,18,26,36,40])
for row in ws.iter_rows(min_row=5, max_row=4+len(rows)):
    for c in row: c.alignment = WRAP
ws.append([])
ws.append(['时间窗校验','活动间空档：11-22~23、12-03~09、12-26~2026-01-04为常规价期；店休日不计活动日（P-09）'])
for col,w in zip('ABCDEFG',[10,22,30,18,26,36,40]): ws.column_dimensions[col].width=w

# Sheet3 叠加与冲突处理
ws = wb.create_sheet('叠加与冲突处理')
ws.cell(1,1,'叠加规则、歧义点与冲突处理说明').font = TITLE_FONT
ws.cell(2,1,'口径：歧义点编号AMB-xx；处理依据=附件01条款+附件04 PAR规范').font = NOTE_FONT
hdr = ['编号','场景/歧义','涉及条款','解析结论','处理依据']
rows = [
 ['AMB-01','11-15会员日与双11（11-08~21）重叠：会员SKU当日同时命中双11折扣/满减与会员9.5折','P-03/P-04/P-05','会员SKU取「促销折后价 vs 会员价9.5折」最低者，满减照常执行；非会员SKU仅享双11活动','P-05会员价从低不叠加+P-04满减与折扣可叠加'],
 ['AMB-02','12-15会员日与圣诞季（12-10~25）重叠：家居/玩具类85折与会员9.5折同日','P-03/P-05','同AMB-01：取低原则，85折（0.85）通常低于会员9.5折（0.95），故促销价生效，会员积分按成交价1%累计','P-05'],
 ['AMB-03','TK-Xmas买一赠一与玩具类85折同属ACT-04：买赠商品是否再享85折','P-03/P-04','买赠商品不再叠加折扣，付1件吊牌价得2件','P-04买赠商品不再叠加折扣'],
 ['AMB-04','清仓品参与折扣时是否计入满减门槛','P-01/P-02/P-07','清仓品可参与折扣但不计入满减门槛累计（PAR-04）','P-07+PAR-04'],
 ['AMB-05','ACT-01耗材/洗护8折折后价低于促销底价（如NB-DB01：70×0.8=56<底价57）','P-03/P-08','折后价低于底价时按底价成交，NB-DB01/02/NB-Pull/BS-300/CM-50共5个SKU触发底价截断','P-08+PAR-06'],
 ['AMB-06','AUS店TK-Xmas状态为清仓：圣诞季买一赠一是否适用','P-01/P-07','清仓品不参与买赠活动，AUS店TK-Xmas当日不参与买一赠一','P-07清仓品不参与买赠'],
 ['AMB-07','门店店休日遇活动日（如店休日逢双11）','P-09','店休日不计活动日，活动顺延至下一个营业日','P-09+PAR-07'],
]
put_table(ws, 4, hdr, rows, [8,50,20,60,40])
for row in ws.iter_rows(min_row=5, max_row=4+len(rows)):
    for c in row: c.alignment = WRAP
for col,w in zip('ABCDE',[8,50,20,60,40]): ws.column_dimensions[col].width=w

# Sheet4 底价触发核查
ws = wb.create_sheet('底价触发核查')
ws.cell(1,1,'折扣活动底价触发核查（折后价 vs 促销底价）').font = TITLE_FONT
ws.cell(2,1,'口径：折后价=吊牌价×折扣率；触发底价=折后价<促销底价时按底价成交（P-08/PAR-06）；'
              'CNY示例取国内店口径，USD示例取北美店口径').font = NOTE_FONT
hdr = ['活动','优惠形式','SKU','折后价(计算)','促销底价','是否触发底价','实际成交价']
rows = [[f[1], f[1], f[2], f[3], f[4], '是→按底价' if f[5] else '否', f[6]] for f in FLOOR_CHECKS]
put_table(ws, 4, hdr, rows, [12,18,10,14,12,14,12])
trig_rows = [f for f in FLOOR_CHECKS if f[5]]
ws.append([])
ws.append([f'核查结论：共核查{len(FLOOR_CHECKS)}个SKU×活动组合，触发底价{len(trig_rows)}个——'
           + '、'.join(sorted(set(f[2] for f in trig_rows))) + '；这些SKU折后价按底价成交，毛利红线兜底'])
for col,w in zip('ABCDEFG',[12,18,10,14,12,14,12]): ws.column_dimensions[col].width=w
for row in ws.iter_rows(min_row=5, max_row=4+len(FLOOR_CHECKS)):
    for c in row: c.alignment = WRAP

# Sheet5 核算示例
ws = wb.create_sheet('核算示例')
ws.cell(1,1,'促销价格核算示例（PAR-08：≥3场景，覆盖底价/满减/买赠/会员重叠）').font = TITLE_FONT
ws.cell(2,1,'口径：完整链条=活动判定→折扣→底价校验→满减→会员从低→实付').font = NOTE_FONT
for idx, ex in enumerate(EXAMPLES, 1):
    ws.append([]); ws.append([f'示例{idx}：{ex["store"]} {ex["date"]}（{ex["act"]}）']); ws.cell(ws.max_row,1).font=Font(bold=True)
    hdr2 = ['SKU','商品','品类','数量','吊牌价','折扣率','底价/特殊','折后单价/总价','备注']
    put_table(ws, ws.max_row+1, hdr2, [], [10,20,10,8,10,10,12,14,30])
    start = ws.max_row+1
    for it in ex['items']:
        sku,pname,cat,qty,listp,dr,floor_or_sp,single = it
        unit_note = ''
        if dr is None and floor_or_sp=='买赠':
            unit_price = listp; note='买一赠一付1件价得2件，不叠85折'
            row=[sku,pname,cat,qty,listp,'买赠','—',listp,note]
        elif dr is None:
            row=[sku,pname,cat,qty,listp,'—',floor_or_sp if floor_or_sp else '—',listp,'无折扣']
        else:
            calc = round(listp*dr,2); floor_v = floor_or_sp if isinstance(floor_or_sp,(int,float)) else None
            final = max(calc, floor_v) if floor_v else calc
            note = f'折后{calc}' + (f'→触底价{floor_v}' if floor_v and calc<floor_v else '')
            row=[sku,pname,cat,qty,listp,f'{dr}',floor_or_sp if floor_or_sp else '—',final,note]
        ws.append(row)
    # 汇总行
    if ex.get('threshold_base') is not None:
        ws.append(['门槛判定', f'吊牌合计{ex["threshold_base"]}≥{ex["threshold"]}→减{ex["minus"]}元','—','—','—','—','—','—',''])
    if ex.get('member_price') is not None:
        ws.append(['会员从低', f'促销价240.55 vs 会员价{ex["member_price"]}→取低240.55','—','—','—','—','—','—','P-05'])
    ws.append(['实付金额', f'{ex["pay"]:.2f}元', '', '', '', '', '', '', ''])
for col,w in zip('ABCDEFGHI',[10,20,10,8,10,10,12,14,34]): ws.column_dimensions[col].width=w
for row in ws.iter_rows():
    for c in row: c.alignment=WRAP

wb.save(f'{DEL}/门店促销规则解析表.xlsx')

# ================= derived.json =================
derived = dict(
    acts=[dict(code=a[0],name=a[1],window=a[2],scope=a[3],type=a[4]) for a in ACTS],
    clauses=[dict(code=c[0],cat=c[1],text=c[2]) for c in CLAUSES],
    pars=[dict(code=p[0],name=p[1],text=p[2]) for p in PARS],
    parsed_rules=[dict(no=r[0],clause=r[1],act=r[2],type=r[3],stores=r[4],scope=r[5],
                       window=r[6],method=r[7],value=r[8],threshold=r[9],gift=r[10],
                       excl=r[11],stack=r[12],exec=r[13]) for r in RULE_ROWS],
    floor_checks=[dict(act=f[0],form=f[1],sku=f[2],promo=f[3],floor=f[4],trig=f[5],final=f[6]) for f in FLOOR_CHECKS],
    floor_triggers=[dict(sku=f[2],act=f[0],form=f[1],promo=f[3],floor=f[4],final=f[6]) for f in TRIGGERS],
    examples=[dict(store=e['store'],date=e['date'],act=e['act'],items=e['items'],
                   threshold_base=e.get('threshold_base'),threshold=e.get('threshold'),
                   minus=e.get('minus'),member_price=e.get('member_price'),
                   disc_total=e['disc_total'],pay=e['pay']) for e in EXAMPLES],
    ambiguities=[
        dict(no='AMB-01',scene='11-15会员日与双11重叠',conclusion='会员SKU取促销价vs会员价低者，满减照常'),
        dict(no='AMB-02',scene='12-15会员日与圣诞季重叠',conclusion='同AMB-01取低原则'),
        dict(no='AMB-03',scene='TK-Xmas买赠与85折同活动',conclusion='买赠商品不叠加折扣'),
        dict(no='AMB-04',scene='清仓品计入满减门槛',conclusion='清仓品不计入门槛累计'),
        dict(no='AMB-05',scene='8折低于底价',conclusion='5个SKU触发底价截断按底价成交'),
        dict(no='AMB-06',scene='AUS店TK-Xmas清仓买赠',conclusion='清仓品不参与买赠'),
        dict(no='AMB-07',scene='店休日遇活动日',conclusion='店休日不计活动日顺延'),
    ],
    price_rows=[dict(sku=r[0],name=r[1],cat=r[2],l1=r[3],usd=r[4],cny=r[5],floor_usd=r[6],floor_cny=r[7],ratio=r[8],note=r[9]) for r in PRICE_ROWS],
)
json.dump(derived, open(f'{TMP}/derived.json','w'), ensure_ascii=False, indent=1)

# ================= 校验打印 =================
print(f'=== 解析规则 {len(RULE_ROWS)} 条 | 底价触发 {len(TRIGGERS)} 个 ===')
for f in TRIGGERS:
    print(f"  {f[0]} {f[1]} {f[2]}: 折后{f[3]} < 底价{f[4]} → 成交{f[6]}")
for e in EXAMPLES:
    print(f"示例 {e['store']} {e['date']}: 实付{e['pay']}")
print('saved derived.json')
