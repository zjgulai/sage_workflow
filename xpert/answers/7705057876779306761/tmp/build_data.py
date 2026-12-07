#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057876779306761 · 门店促销执行工作流/监控门店促销执行
场景：双11促销执行第3天（2025-11-10），门店运营专员须完成5店促销执行
监控，输出《双11促销执行监控报告》：达成率、折扣执行核查、异常定级、整改建议。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import wave96_common as W

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

HDR_FILL = PatternFill('solid', fgColor='1F4E79'); HDR_FONT = Font(color='FFFFFF', bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color='1F4E79'); NOTE_FONT = Font(size=9, color='555555')
WARN_FILL = PatternFill('solid', fgColor='FCE4EC'); OK_FILL = PatternFill('solid', fgColor='E8F5E9')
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

# ============ 基础数据 ============
STORES = {'SH':'上海体验店','CD':'成都旗舰店','LA':'洛杉矶门店','SEA':'新加坡门店','AUS':'墨尔本门店'}
CURRENCY = {'SH':'CNY','CD':'CNY','LA':'USD','SEA':'USD','AUS':'USD'}
# SKU状态（与任务3一致）
SKU_STATUS = {
 ('SH','BB-1100'):'清仓', ('SH','NB-DB02'):'临期冻结',
 ('CD','SW-01'):'清仓',
 ('LA','FM-02'):'下架整改',
 ('SEA','CM-90'):'下架整改', ('SEA','MP-60'):'临期冻结',
 ('AUS','BS-300'):'临期冻结', ('AUS','TK-Xmas'):'清仓',
 ('AUS','CM-90'):'下架整改',
}
DISCOUNT_8 = ['NB-DB01','NB-DB02','NB-Pull','FW-80','BS-300','CM-50']  # ACT-01耗材+洗护8折

def list_price(sku, store):
    """该店口径吊牌价"""
    if CURRENCY[store]=='CNY': return W.cny_price(sku)
    return W.SKU[s][4] if (s:=sku) in W.SKU else None

def floor_price(sku, store):
    f = W.SKU_FLOOR[sku]
    return f[1] if CURRENCY[store]=='CNY' else f[0]

def sku_name(sku): return W.SKU[sku][1]
def sku_cat(sku): return W.SKU[sku][2]

# ============ 门店日报汇总（11-08~10三天 + 目标） ============
# (店, 币种, 日目标, 11-08, 11-09, 11-10)
DAILY = [
 ('SH','CNY',65000, 63120, 64890, 66210),
 ('CD','CNY',52000, 50800, 52200, 53000),
 ('LA','USD',9800, 9410, 9680, 9150),
 ('SEA','USD',7200, 7040, 7290, 7380),
 ('AUS','USD',6500, 6210, 6340, 6180),
]

# ============ POS SKU销售明细（11-10当日，促销相关SKU） ============
# (店, SKU, 数量, 吊牌单价, 实收单价, 备注)  — 实收按实际成交
POS_ROWS = [
 # SH店 CNY
 ('SH','NB-DB01',6,70,57,'8折触底价'),
 ('SH','NB-DB02',3,84,67.2,'临期冻结SKU被8折售出'),
 ('SH','NB-Pull',2,92,74,'8折触底价'),
 ('SH','FW-80',4,35,28,'8折=底价'),
 ('SH','BS-300',5,63,51,'8折触底价'),
 ('SH','CM-50',3,56,45,'8折触底价'),
 ('SH','BF-150',8,63,63,'喂养类无折扣'),
 ('SH','TK-100',2,177,177,'玩具类双11无折扣'),
 ('SH','BB-1100',1,2052,1744.20,'清仓价0.85'),
 ('SH','HT-01',2,248,248,'应季品无折扣'),
 # CD店 CNY
 ('CD','NB-DB01',5,70,57,'8折触底价'),
 ('CD','NB-DB02',4,84,68,'8折触底价'),
 ('CD','NB-Pull',3,92,74,'8折触底价'),
 ('CD','FW-80',3,35,28,'8折=底价'),
 ('CD','BS-300',4,63,51,'8折触底价'),
 ('CD','CM-50',2,56,45,'8折触底价'),
 ('CD','SW-01',1,198,168.30,'清仓价0.85'),
 ('CD','BF-250',6,70,70,'喂养类无折扣'),
 ('CD','TK-100',3,177,177,'玩具类无折扣'),
 # LA店 USD
 ('LA','BB-1000',1,199,179.10,'出行类被提前9折（ACT-02未开始）'),
 ('LA','BB-1100',1,289,289,'双人车无折扣'),
 ('LA','CS-200',1,139,139,'安全座椅无折扣'),
 ('LA','FM-02',1,69,69,'下架整改SKU出现销售'),
 ('LA','NB-DB01',4,9.9,8.0,'8折触底价'),
 ('LA','BS-300',3,8.9,7.2,'8折触底价'),
 ('LA','TK-100',2,24.9,24.9,'玩具类无折扣'),
 ('LA','BF-150',5,8.9,8.9,'喂养类无折扣'),
 # SEA店 USD
 ('SEA','MP-60',2,10.9,9.265,'临期冻结SKU被85折售出（未授权折扣）'),
 ('SEA','CM-90',1,99,99,'下架整改SKU出现销售'),
 ('SEA','NB-DB01',5,9.9,8.0,'8折触底价'),
 ('SEA','NB-Pull',2,12.9,10.4,'8折触底价'),
 ('SEA','CM-50',4,7.9,6.4,'8折触底价'),
 ('SEA','TK-100',3,24.9,24.9,'玩具类无折扣'),
 ('SEA','BB-1000',1,199,199,'出行类无折扣'),
 ('SEA','SW-60',2,19.9,19.9,'玩具类无折扣'),
 # AUS店 USD
 ('AUS','BB-1000',1,199,155.00,'手动改价低于底价160成交'),
 ('AUS','BS-300',4,8.9,7.12,'临期冻结SKU被8折售出'),
 ('AUS','CM-90',1,99,99,'下架整改SKU出现销售'),
 ('AUS','TK-Xmas',1,34.9,29.665,'清仓价0.85'),
 ('AUS','NB-DB01',3,9.9,8.0,'8折触底价'),
 ('AUS','NB-DB02',2,11.9,9.6,'8折触底价'),
 ('AUS','TK-100',2,24.9,24.9,'玩具类无折扣'),
 ('AUS','BF-150',4,8.9,8.9,'喂养类无折扣'),
]

# ============ 异常事件台账（附件04） ============
# (事件号, 店, 时间, 类型, SKU/对象, 描述, 系统记录)
EVENTS = [
 ('EV-01','SH','2025-11-10 14:32','状态SKU违规','NB-DB02','临期冻结SKU被按8折售出3件，实收201.60元（折后67.20/件<底价68）','POS未拦截，交易正常完成'),
 ('EV-02','SH','2025-11-10 16:05','门槛口径违规','BB-1100','订单#SH-1010-087清仓SKU金额1744.20元计入满300减50门槛计算','POS门槛判定含清仓品金额'),
 ('EV-03','LA','2025-11-10 11:20','提前执行','BB-1000','出行类按9折售出179.10美元，ACT-02黑五预热11-24才开始','POS活动时段配置提前'),
 ('EV-04','LA','2025-11-10 15:44','状态SKU违规','FM-02','下架整改SKU售出1件69.00美元','POS未拦截下架状态SKU'),
 ('EV-05','SEA','2025-11-10 22:47','报送逾期','门店日报','当日促销数据22:47才报送（截止22:00）','系统标记逾期预警'),
 ('EV-06','SEA','2025-11-10 10:15','状态SKU违规','MP-60','临期冻结SKU被按85折售出2件18.53美元（双11无家居折扣授权）','POS未拦截，折扣率0.85'),
 ('EV-07','AUS','2025-11-10 09:58','底价违规','BB-1000','手动改价155.00美元成交，低于促销底价160.00','底价拦截未生效，店长手动放行'),
 ('EV-08','AUS','2025-11-10 13:26','状态SKU违规','BS-300','临期冻结SKU被按8折售出4件28.48美元（折后7.12/件<底价7.20）','POS未拦截'),
 ('EV-09','AUS','2025-11-10 17:40','状态SKU违规','CM-90','下架整改SKU售出1件99.00美元','POS未拦截下架状态SKU'),
 ('EV-10','CD','2025-11-10','—','—','当日监控未发现异常事件','—'),
]

# ============ 监控管理办法 MON-01~08 ============
MON = [
 ('MON-01','达成率口径','日达成率=当日促销销售额÷当日目标；累计达成率=监控期累计促销销售额÷累计目标（本期11-08~11-10共3天）。达成率≥100%为达标，90%~100%为预警，<90%为不达标'),
 ('MON-02','折扣执行核查','ACT-01耗材类+洗护类8折SKU（NB-DB01/NB-DB02/NB-Pull/FW-80/BS-300/CM-50）折后价=吊牌×0.8，低于底价时按底价成交；核查口径=实收金额÷吊牌金额，应≈折扣率或底价/吊牌比'),
 ('MON-03','状态SKU核查','SKU状态为临期冻结/下架整改的不得参与任何促销（P-07）；当日出现任何成交（无论折扣与否）均为异常，出现折扣成交为严重异常'),
 ('MON-04','清仓品口径','清仓品可参与折扣但金额不得计入满减门槛（P-07）；清仓SKU折扣成交属正常，计入门槛属违规'),
 ('MON-05','底价核查','任何成交价低于促销底价（附件03）为严重异常；手动改价低于底价须商品中心书面审批，未审批成交按严重违规处理'),
 ('MON-06','活动时段核查','优惠须在活动时间窗内执行：ACT-01双11=11-08~21；ACT-02黑五预热=11-24~27。11-10出现9折出行类优惠属提前执行违规'),
 ('MON-07','报送时效','门店须每日22:00前报送当日促销数据（P-13）；逾期报送记违规1次并预警区域运营'),
 ('MON-08','评级规则','门店评级：累计达成率≥100%且无严重异常=优；累计达成率90%~100%或仅一般异常=良；累计达成率<90%或存在严重异常（底价违规/冻结SKU折扣/提前执行）=差，须48小时内提交整改方案'),
]

# ============ 计算核查结果 ============
def disc_rate_check(store, sku, qty, lp, rp):
    """返回 (折扣率, 判定)"""
    if qty==0: return None,'无销售'
    orig = lp*qty; recv = rp*qty
    if orig==0: return None,'—'
    rate = round(recv/orig,4)
    status = SKU_STATUS.get((store,sku),'在售')
    fl = floor_price(sku, store)
    expected = None
    if sku in DISCOUNT_8 and status=='在售':
        expected = round(max(lp*0.8, fl)/lp, 4)  # 8折或触底价
    return rate, dict(status=status, expected=expected, floor=fl, lp=lp, rp=rp, orig=orig, recv=recv)

# 逐店核查
CHECKS = []
for (st,sku,qty,lp,rp,note) in POS_ROWS:
    rate, info = disc_rate_check(st, sku, qty, lp, rp)
    extra = info if isinstance(info, dict) else {}
    CHECKS.append(dict(store=st, sku=sku, name=sku_name(sku), cat=sku_cat(sku), qty=qty,
                       note=note, rate=rate, **extra))

# 每店汇总
STORE_SUM = []
for st in STORES:
    rows = [c for c in CHECKS if c['store']==st]
    promo_recv = sum(c['recv'] for c in rows)
    d = next(x for x in DAILY if x[0]==st)
    cum = d[3]+d[4]+d[5]; target_cum = d[2]*3
    day_rate = d[5]/d[2]; cum_rate = cum/target_cum
    # 异常数（非CD店事件 + SKU级异常）
    ev = [e for e in EVENTS if e[1]==st and e[0]!='EV-10']
    n_abn = len(ev)
    # 严重异常标记
    severe = any(('底价' in e[3] or '状态SKU' in e[3] or '提前' in e[3]) for e in ev)
    grade = '优' if cum_rate>=1.0 and n_abn==0 else ('良' if cum_rate>=0.9 and not severe else '差')
    if st=='CD': grade='优'
    STORE_SUM.append(dict(store=st, name=STORES[st], ccy=CURRENCY[st], target=d[2],
                          d08=d[3],d09=d[4],d10=d[5], cum=cum, target_cum=target_cum,
                          day_rate=day_rate, cum_rate=cum_rate, n_abn=n_abn, severe=severe, grade=grade))

# ============ 附件01 促销执行方案摘要 =================
wb = Workbook(); ws = wb.active; ws.title='方案摘要'
ws.cell(1,1,'棉朵BloomBaby · 门店促销 · 附件01 双11促销执行方案摘要（监控基准）').font=TITLE_FONT
ws.cell(2,1,'监控期：2025-11-08~11-21（本报告覆盖11-08~11-10前三天）｜方案详见总部《门店Q4促销执行方案》').font=NOTE_FONT
put_table(ws,4,['项目','规则内容'],[
 ['适用活动','ACT-01双11门店狂欢节（2025-11-08~11-21，全部5店应售SKU）'],
 ['满减规则','全场满300减50 / 满600减120 / 满1000减220（门槛按参与活动商品吊牌价合计，清仓品不计入）'],
 ['品类折扣','耗材类+洗护类8折（NB-DB01/NB-DB02/NB-Pull/FW-80/BS-300/CM-50）；出行类/玩具类/家居类/喂养类双11期间无折扣'],
 ['SKU状态排除','临期冻结/下架整改SKU不得参与任何促销；清仓品可参与折扣但不计满减门槛'],
 ['底价保护','成交价≥促销底价（附件03）；低于底价须商品中心书面审批'],
 ['会员日','每月15日会员专享9.5折；11-10非会员日不得出现会员专享价'],
 ['报送要求','每日22:00前报送当日促销数据（P-13）'],
 ['数据口径','促销销售额=促销SKU实收金额合计；达成率=实际÷目标（MON-01）'],
],[16,120])
for row in ws.iter_rows(min_row=5,max_row=12):
    for c in row: c.alignment=WRAP
ws.column_dimensions['A'].width=16; ws.column_dimensions['B'].width=120
wb.save(f'{ATT}/附件01_双11促销执行方案摘要.xlsx')

# ============ 附件02 SKU状态与应售 =================
wb = Workbook(); ws = wb.active; ws.title='SKU状态台账'
ws.cell(1,1,'棉朵BloomBaby · 门店促销 · 附件02 门店SKU状态台账（2025-11-01）').font=TITLE_FONT
ws.cell(2,1,'口径：仅列示非「在售」状态SKU；未列示的应售SKU均为「在售」状态。临期冻结/下架整改SKU当日不得有任何促销成交（MON-03）').font=NOTE_FONT
rows=[]
for (st,sku),status in sorted(SKU_STATUS.items()):
    rows.append([STORES[st],st,sku,sku_name(sku),sku_cat(sku),status,
                 {'清仓':'可参与折扣，不计满减门槛','临期冻结':'不得参与任何促销','下架整改':'不得销售，暂停一切交易'}[status]])
put_table(ws,4,['门店','门店编码','SKU编码','商品名称','门店品类','当前状态','状态说明'],rows,[24,10,10,22,10,12,40])
for row in ws.iter_rows(min_row=5,max_row=4+len(rows)):
    for c in row: c.alignment=WRAP
for col,w in zip('ABCDEFG',[24,10,10,22,10,12,40]): ws.column_dimensions[col].width=w
wb.save(f'{ATT}/附件02_门店SKU状态台账.xlsx')

# ============ 附件03 促销底价表 =================
wb = Workbook(); ws = wb.active; ws.title='SKU底价表'
ws.cell(1,1,'棉朵BloomBaby · 门店促销 · 附件03 SKU促销底价表（2025-10）').font=TITLE_FONT
ws.cell(2,1,'口径：USD吊牌价=USD建议零售价；CNY吊牌价=USD×7.10取整；USD底价/CNY底价同口径换算；任何成交价低于底价为严重异常（MON-05）').font=NOTE_FONT
rows=[]
for code in DISCOUNT_8 + ['BB-1000','BB-1100','CS-200','FM-02','CM-90','MP-60','TK-Xmas','BF-150','BF-250','TK-100','SW-60','HT-01','SW-01']:
    f=W.SKU_FLOOR[code]; s=W.SKU[code]
    rows.append([code,s[1],s[2],s[4],W.cny_price(code),f[0],f[1],round(f[0]/s[4],3)])
put_table(ws,4,['SKU编码','商品名称','门店品类','USD吊牌价','CNY吊牌价','USD促销底价','CNY促销底价','底价/吊牌比'],rows,[10,22,10,12,12,13,13,12])
for row in ws.iter_rows(min_row=5,max_row=4+len(rows)):
    for c in row: c.alignment=WRAP
for col,w in zip('ABCDEFGH',[10,22,10,12,12,13,13,12]): ws.column_dimensions[col].width=w
wb.save(f'{ATT}/附件03_SKU促销底价表.xlsx')

# ============ 附件04 POS日报+SKU明细 =================
wb = Workbook()
ws = wb.active; ws.title='门店日报汇总'
ws.cell(1,1,'棉朵BloomBaby · 门店促销 · 附件04 门店POS日报（2025-11-08~11-10）').font=TITLE_FONT
ws.cell(2,1,'口径：促销销售额=当日促销SKU实收金额合计（本币）；日目标=总部下达的双11日均促销销售目标').font=NOTE_FONT
hdr=['门店','币种','日目标','11-08销售额','11-09销售额','11-10销售额','3日累计','累计目标','累计达成率']
rows=[]
for d in DAILY:
    cum=d[3]+d[4]+d[5]; ct=d[2]*3
    rows.append([STORES[d[0]],d[1],d[2],d[3],d[4],d[5],cum,ct,round(cum/ct,4)])
put_table(ws,4,hdr,rows,[24,8,12,14,14,14,14,12,12])
for row in ws.iter_rows(min_row=5,max_row=9):
    for c in row: c.alignment=WRAP
ws2 = wb.create_sheet('SKU销售明细')
ws2.cell(1,1,'门店POS日报——11-10促销相关SKU销售明细').font=TITLE_FONT
ws2.cell(2,1,'口径：实收单价=实际成交单价（本币）；折扣率=实收单价÷吊牌单价；备注为门店/POS原始记录').font=NOTE_FONT
hdr2=['门店','SKU编码','商品名称','门店品类','数量','吊牌单价','实收单价','吊牌金额','实收金额','折扣率','备注']
rows2=[]
for (st,sku,qty,lp,rp,note) in POS_ROWS:
    rows2.append([STORES[st],st,sku,sku_name(sku),qty,lp,rp,round(lp*qty,2),round(rp*qty,2),round(rp/lp,4),note])
put_table(ws2,4,hdr2,rows2,[24,8,10,20,10,10,10,12,12,10,44])
for row in ws2.iter_rows(min_row=5,max_row=4+len(rows2)):
    for c in row: c.alignment=WRAP
for col,w in zip('ABCDEFGHIJK',[24,8,10,20,10,10,10,12,12,10,44]): ws2.column_dimensions[col].width=w
wb.save(f'{ATT}/附件04_门店POS日报与SKU明细.xlsx')

# ============ 附件05 异常事件台账 =================
wb = Workbook(); ws = wb.active; ws.title='异常事件台账'
ws.cell(1,1,'棉朵BloomBaby · 门店促销 · 附件05 异常事件台账（2025-11-10）').font=TITLE_FONT
ws.cell(2,1,'口径：POS系统与门店上报的异常/预警事件原始记录；是否违规及定级由监控人按附件05 MON办法判定').font=NOTE_FONT
put_table(ws,4,['事件号','门店','发生时间','事件类型','涉及SKU/对象','事件描述','系统处置记录'],
          [list(e) for e in EVENTS],[9,10,18,14,14,70,40])
for row in ws.iter_rows(min_row=5,max_row=4+len(EVENTS)):
    for c in row: c.alignment=WRAP
wb.save(f'{ATT}/附件05_异常事件台账.xlsx')

# ============ 附件06 监控管理办法 =================
wb = Workbook(); ws = wb.active; ws.title='监控办法'
ws.cell(1,1,'棉朵BloomBaby · 门店促销 · 附件06 门店促销执行监控管理办法（MON-01~08）').font=TITLE_FONT
ws.cell(2,1,'用途：双11期间每日促销执行监控的口径、核查项与评级规则').font=NOTE_FONT
put_table(ws,4,['规范编号','规范名称','规范内容'],[list(m) for m in MON],[10,16,120])
for row in ws.iter_rows(min_row=5,max_row=4+len(MON)):
    for c in row: c.alignment=WRAP
for col,w in zip('ABC',[10,16,120]): ws.column_dimensions[col].width=w
wb.save(f'{ATT}/附件06_门店促销执行监控管理办法.xlsx')

# ================= deliverable《双11促销执行监控报告》 =================
wb = Workbook()
ws = wb.active; ws.title='监控总览'
ws.cell(1,1,'棉朵BloomBaby · 《双11促销执行监控报告》（2025-11-10，第3天）').font=TITLE_FONT
ws.cell(2,1,'监控期11-08~11-10｜口径：MON-01达成率/MON-08评级｜数据源：附件04 POS日报+附件05异常台账').font=NOTE_FONT
hdr=['门店','币种','日目标','11-10销售额','日达成率','3日累计','累计目标','累计达成率','异常数','评级']
rows=[]
for s in STORE_SUM:
    rows.append([s['name'],s['ccy'],s['target'],s['d10'],f"{s['day_rate']*100:.1f}%",s['cum'],s['target_cum'],
                 f"{s['cum_rate']*100:.1f}%",s['n_abn'],s['grade']])
put_table(ws,4,hdr,rows,[24,8,12,14,12,14,12,12,10,8])
ws.append([])
ws.append(['监控结论','CD店合规优；SH/LA/SEA/AUS店存在异常需整改：SH门槛口径+冻结SKU折扣、LA提前执行+下架SKU销售、SEA逾期报送+冻结SKU未授权折扣、AUS底价违规（严重）+冻结SKU折扣+下架SKU销售'])
for col,w in zip('ABCDEFGHIJ',[24,8,12,14,12,14,12,12,10,8]): ws.column_dimensions[col].width=w
for row in ws.iter_rows(min_row=5,max_row=9):
    for c in row: c.alignment=WRAP

ws2 = wb.create_sheet('折扣执行核查')
ws2.cell(1,1,'折扣执行核查明细（8折SKU逐店比对）').font=TITLE_FONT
ws2.cell(2,1,'口径：应执行=在售状态8折SKU；实际折扣率=实收÷吊牌；触底价SKU实际折扣率=底价÷吊牌').font=NOTE_FONT
hdr2=['门店','SKU','商品','状态','数量','吊牌单价','实收单价','实际折扣率','应执行','判定']
rows2=[]
for c in CHECKS:
    if c['sku'] in DISCOUNT_8 or (c['rate'] is not None and abs((c['rate'] or 1)-1)>0.001) or c.get('status') not in (None,'在售'):
        if c.get('expected'): exp = '8折/触底价'
        elif c['status']=='清仓': exp = '清仓折扣(不计门槛)'
        elif c['status'] in ('临期冻结','下架整改'): exp = '应停售'
        else: exp='无折扣'
        # 判定逻辑（MON-02/03/04/05/06）
        if c['status'] in ('临期冻结','下架整改'):
            verdict = '严重异常' if c['qty']>0 else '—'
        elif c['status']=='清仓':
            verdict = '合规(清仓折扣)' if c['rate']<1.0 else '合规'
        elif c.get('expected'):
            verdict = '合规' if abs(c['rate']-c['expected'])<0.01 else '异常'
        else:
            verdict = '合规' if c['rate']==1.0 else '异常(未授权折扣)'
        if c['store']=='LA' and c['sku']=='BB-1000': verdict='严重异常(提前执行)'
        if c['store']=='AUS' and c['sku']=='BB-1000': verdict='严重异常(低于底价)'
        rows2.append([STORES[c['store']],c['store'],c['sku'],c['name'],c['status'],c['qty'],c['lp'],c['rp'],
                      f"{c['rate']*100:.1f}%" if c['rate'] else '—',exp,verdict])
put_table(ws2,4,hdr2,rows2,[24,8,10,20,10,8,10,10,10,14,12])
for row in ws2.iter_rows(min_row=5,max_row=4+len(rows2)):
    for c in row: c.alignment=WRAP
for col,w in zip('ABCDEFGHIJK',[24,8,10,20,10,8,10,10,10,14,12]): ws2.column_dimensions[col].width=w

ws3 = wb.create_sheet('异常事件清单')
ws3.cell(1,1,'异常事件清单与定级').font=TITLE_FONT
ws3.cell(2,1,'定级口径：MON-03冻结/下架SKU折扣成交=严重；MON-05底价违规=严重；MON-06提前执行=严重；MON-07报送逾期=一般；MON-04清仓品计门槛=一般').font=NOTE_FONT
hdr3=['事件号','门店','时间','类型','涉及对象','违规条款','定级','整改建议']
rows3=[
 ['EV-01','SH','11-10 14:32','状态SKU违规','NB-DB02临期冻结被8折售出','P-07/MON-03/MON-05','严重','冻结SKU立即下架POS促销价；排查同类SKU；补差退客户'],
 ['EV-02','SH','11-10 16:05','门槛口径违规','清仓BB-1100计入满减门槛','P-07/MON-04','一般','POS门槛计算剔除清仓品；复核当日满减订单'],
 ['EV-03','LA','11-10 11:20','提前执行','BB-1000被提前9折','MON-06','严重','恢复原价；核查POS活动时段配置；追溯同期同类订单'],
 ['EV-04','LA','11-10 15:44','状态SKU违规','FM-02下架整改被售出','P-07/MON-03','严重','下架SKU POS拦截配置；暂停该SKU销售；核查库存'],
 ['EV-05','SEA','11-10 22:47','报送逾期','日报22:47报送','P-13/MON-07','一般','报送流程整改；指定专人22:00前提交'],
 ['EV-06','SEA','11-10 10:15','状态SKU违规','MP-60临期冻结被85折售出','P-07/MON-03','严重','冻结SKU停售；未授权折扣追回差价'],
 ['EV-07','AUS','11-10 09:58','底价违规','BB-1000手动改价155<底价160','P-08/MON-05','严重','底价拦截规则修复；店长手动放行权限收回；差价补提'],
 ['EV-08','AUS','11-10 13:26','状态SKU违规','BS-300临期冻结被8折售出','P-07/MON-03/MON-05','严重','冻结SKU停售；折后7.12<底价7.20补差'],
 ['EV-09','AUS','11-10 17:40','状态SKU违规','CM-90下架整改被售出','P-07/MON-03','严重','下架SKU POS拦截；暂停销售核查库存'],
]
put_table(ws3,4,hdr3,rows3,[9,8,14,14,30,18,10,50])
for row in ws3.iter_rows(min_row=5,max_row=13):
    for c in row: c.alignment=WRAP
for col,w in zip('ABCDEFGH',[9,8,14,14,30,18,10,50]): ws3.column_dimensions[col].width=w

ws4 = wb.create_sheet('整改与跟踪')
ws4.cell(1,1,'门店整改要求与跟踪（截止2025-11-11 18:00反馈）').font=TITLE_FONT
ws4.cell(2,1,'口径：严重异常48小时内提交整改方案（MON-08）；一般异常24小时内说明').font=NOTE_FONT
hdr4=['门店','评级','异常数','严重异常','整改要求','反馈时限','跟进人']
rows4=[]
for s in STORE_SUM:
    sev = sum(1 for e in EVENTS if e[1]==s['store'] and '严重' in str(e))
    req = '优：保持执行，纳入标杆复盘' if s['grade']=='优' else (
          '一般异常24h说明+严重异常48h整改方案：POS状态拦截/底价拦截/活动时段配置/报送流程四项自查' if s['grade']!='优' else '')
    rows4.append([s['name'],s['grade'],s['n_abn'],sev if s['store']!='CD' else 0,req,'11-11 18:00','区域运营'])
put_table(ws4,4,hdr4,rows4,[24,8,10,10,80,14,10])
for row in ws4.iter_rows(min_row=5,max_row=9):
    for c in row: c.alignment=WRAP
for col,w in zip('ABCDEFG',[24,8,10,10,80,14,10]): ws4.column_dimensions[col].width=w
wb.save(f'{DEL}/双11促销执行监控报告.xlsx')

# ================= derived.json =================
derived = dict(
    stores=[dict(code=k,name=v,ccy=CURRENCY[k]) for k,v in STORES.items()],
    daily=[dict(store=d[0],ccy=d[1],target=d[2],d08=d[3],d09=d[4],d10=d[5]) for d in DAILY],
    store_sum=[dict(store=s['store'],name=s['name'],ccy=s['ccy'],target=s['target'],d10=s['d10'],
                    cum=s['cum'],target_cum=s['target_cum'],day_rate=round(s['day_rate'],4),
                    cum_rate=round(s['cum_rate'],4),n_abn=s['n_abn'],severe=s['severe'],grade=s['grade']) for s in STORE_SUM],
    pos_rows=[dict(store=p[0],sku=p[1],qty=p[2],lp=p[3],rp=p[4],note=p[5]) for p in POS_ROWS],
    checks=[dict(store=c['store'],sku=c['sku'],name=c['name'],qty=c['qty'],lp=c['lp'],rp=c['rp'],
                 rate=c['rate'],status=c.get('status'),expected=c.get('expected'),floor=c.get('floor')) for c in CHECKS],
    events=[dict(no=e[0],store=e[1],time=e[2],type=e[3],obj=e[4],desc=e[5],sys=e[6]) for e in EVENTS],
    anomaly_verdicts=[
        dict(no='EV-01',store='SH',level='严重',clause='P-07/MON-03/MON-05',issue='临期冻结SKU被8折售出且折后低于底价'),
        dict(no='EV-02',store='SH',level='一般',clause='P-07/MON-04',issue='清仓品金额计入满减门槛'),
        dict(no='EV-03',store='LA',level='严重',clause='MON-06',issue='ACT-02未开始即执行9折'),
        dict(no='EV-04',store='LA',level='严重',clause='P-07/MON-03',issue='下架整改SKU被售出'),
        dict(no='EV-05',store='SEA',level='一般',clause='P-13/MON-07',issue='日报逾期报送'),
        dict(no='EV-06',store='SEA',level='严重',clause='P-07/MON-03',issue='临期冻结SKU被85折售出（未授权折扣）'),
        dict(no='EV-07',store='AUS',level='严重',clause='P-08/MON-05',issue='手动改价155低于底价160成交'),
        dict(no='EV-08',store='AUS',level='严重',clause='P-07/MON-03/MON-05',issue='临期冻结SKU被8折售出且低于底价'),
        dict(no='EV-09',store='AUS',level='严重',clause='P-07/MON-03',issue='下架整改SKU被售出'),
    ],
    mons=[dict(no=m[0],name=m[1],text=m[2]) for m in MON],
)
json.dump(derived, open(f'{TMP}/derived.json','w'), ensure_ascii=False, indent=1)

# ================= 校验打印 =================
print('=== 门店汇总 ===')
for s in STORE_SUM:
    print(f"{s['name']}: 日{ s['d10']}/{s['target']}={s['day_rate']*100:.1f}% 累计{s['cum_rate']*100:.1f}% 异常{s['n_abn']} 评级{s['grade']}")
print(f"异常事件 {len(EVENTS)-1} 条（CD店EV-10为无异常记录）")
print('saved derived.json')
