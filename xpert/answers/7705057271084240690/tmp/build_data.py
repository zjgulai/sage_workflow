#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7705057271084240690 · 关键客户销售工作流/制定客户销售方案
生成：
  attachments/附件01_关键客户销售方案规则与模板要求.xlsx
  attachments/附件02_关键客户档案与试销数据.xlsx
  attachments/附件03_B2B-NAM-2026价目表与折扣政策.xlsx
  attachments/附件04_SKU供给配额与组合参数.xlsx
  attachments/附件05_大促日历与铺货窗口.xlsx
  deliverables/BrightNest_FY2026年度销售方案.xlsx
  tmp/derived.json（全部 golden 数字）
基准日：2025-11-01
"""
import json, os, datetime
from pathlib import Path
from collections import OrderedDict
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path('/Users/pray/project/xpert/answers/7705057271084240690')
ATT = ROOT / 'attachments'; DEL = ROOT / 'deliverables'; TMP = ROOT / 'tmp'
for d in (ATT, DEL, TMP): d.mkdir(parents=True, exist_ok=True)

# ============ SKU 数据（24个意向SKU） ============
# sku: (名称, 类目, B2B基准单价USD, 季度MOQ件, 重量kg, 采购成本USD, FY2026配额件数, 生命周期, 是否季节性)
# B2B价≈零售价55%~65%档；成本源自SKU总表；配额=商品中心FY2026 B2B承诺
SKU24 = OrderedDict([
 ('BB-1000',  ('轻便婴儿车',        '出行',   125.0,  20, 9.8,  86.0,  2000,  '成长期', '否')),
 ('BB-1100',  ('双人折叠婴儿车',    '出行',   205.0,  10, 12.5, 132.0,  300,  '成长期', '否')),
 ('CS-200',   ('提篮式安全座椅',    '出行',    90.0,  15, 5.2,   58.0,   1200, '成长期', '否')),
 ('MB-300',   ('新生儿提篮',        '出行',    70.0,  20, 3.8,   45.0,   800,  '成长期', '否')),
 ('HT-01',    ('婴儿背带',          '出行',    15.5,  50, 0.9,    9.5,  20000, '成熟期',   '否')),
 ('NP-01',    ('婴儿床围护栏',      '家居',    19.0,  30, 1.6,   12.0,   900,  '成熟期',   '否')),
 ('NB-DB01',  ('纸尿裤日用NB',      '消耗品',   5.4, 500, 0.9,    3.2,  26000, '成熟期',   '否')),
 ('NB-DB02',  ('纸尿裤夜用NB+',     '消耗品',   6.5, 400, 1.0,    3.8,  18000, '成熟期',   '否')),
 ('NB-Pull',  ('拉拉裤NB',          '消耗品',   7.0, 300, 1.0,    4.1,  13000, '成熟期',   '否')),
 ('FW-80',    ('婴儿湿巾80抽',      '消耗品',   2.7, 800, 0.35,   1.1,  40000, '成熟期',   '否')),
 ('BF-150',   ('防胀气奶瓶150ml',   '喂养',     4.9, 200, 0.25,   2.4,  20000, '成长期',   '否')),
 ('BF-250',   ('防胀气奶瓶250ml',   '喂养',     5.4, 200, 0.3,    2.8,  13000, '成长期',   '否')),
 ('FM-02',    ('辅食料理机',        '喂养',    39.0,  30, 1.4,   24.0,   600,  '成长期',   '否')),
 ('SC-250',   ('吸管杯250ml',       '喂养',     7.0, 150, 0.3,    3.2,   9000, '成长期',   '否')),
 ('PT-03',    ('恒温水壶1.5L',      '喂养',    18.0, 100, 1.1,    8.4,   8000, '成熟期',   '否')),
 ('BS-4P',    ('婴儿床品4件套',     '家居',    22.0, 100, 1.1,   11.0,   6500, '成熟期',   '否')),
 ('CM-90',    ('护脊婴儿床垫90×190','家居',    60.0,  60, 7.5,   38.0,   2600, '成长期',   '否')),
 ('MP-60',    ('隔尿床笠60×80',     '家居',     6.0, 200, 0.5,    2.8,  11000, '成熟期',   '否')),
 ('SW-01',    ('防惊跳睡袋',        '家居',    15.5, 100, 0.5,    7.8,   700,  '季节性',   '是')),
 ('BS-300',   ('二类婴儿洗发沐浴',  '洗护',     4.9, 300, 0.4,    2.2,  12000, '成熟期',   '否')),
 ('CM-50',    ('护臀膏50ml',        '洗护',     4.3, 300, 0.15,   1.6,  10000, '成熟期',   '否')),
 ('TK-100',   ('早教积木100pcs',    '玩具',    14.0, 150, 0.8,    6.5,   6500, '成熟期',   '否')),
 ('SW-60',    ('婴儿感统球60cm',    '玩具',    11.0, 150, 0.6,    4.8,  20000, '成熟期',   '否')),
 ('TP-02',    ('婴儿体温计额温枪',  '健康',    16.8, 100, 0.3,    7.2,   500,  '成熟期',   '否')),
])

# 试销销量（12店×30天，件）；未列出的=未动销
TRIAL_QTY = {
 'FW-80':2160,'NB-DB01':1440,'BF-150':1080,'NB-DB02':960,'BF-250':720,'NB-Pull':720,
 'BS-300':600,'MP-60':540,'CM-50':480,'SC-250':420,'PT-03':360,'BS-4P':300,
 'TK-100':240,'HT-01':210,'SW-60':180,'CS-200':150,'CM-90':120,'BB-1000':90,
}
TRIAL_STORES = 12
TARGET_STORES = 86
RAMP = 0.90
DISCOUNT = 0.08          # 8% 档（意向额1.85M ∈ [1.5M,3M)）
INTENT_GMV = 1_850_000   # 客户意向框架额 USD（折后口径）
MARGIN_FLOOR = 0.28

# ============ 计算 ============
def margin_base(price, cost):      # 基准毛利率
    return (price - cost) / price

def price_disc(price):             # 折后单价
    return price * (1 - DISCOUNT)

def margin_disc(price, cost):      # 折后毛利率
    p = price_disc(price)
    return (p - cost) / p

sku_rows = []
for sku,(name,cat,b2b,moq,wt,cost,quota,life,seas) in SKU24.items():
    tq = TRIAL_QTY.get(sku, 0)
    active = tq > 0
    per_store_month = tq / TRIAL_STORES            # 单店月均件数（30天≈1月）
    pot_units = per_store_month * 12 * TARGET_STORES * RAMP   # 潜在年销量
    pot_units_r = round(pot_units, 2)
    base_m = margin_base(b2b, cost)
    # KP-004 分档
    if active and base_m >= 0.40 and quota >= 3000 and life != '季节性':
        band = '主推'
    elif active and base_m >= 0.30 and quota >= 800:
        band = '常规'
    else:
        band = '观察'
    # KP-005 折后毛利底线（仅对主推+常规生效）
    dm = margin_disc(b2b, cost)
    pass_floor = (band in ('主推','常规')) and dm >= MARGIN_FLOOR
    target_units = min(pot_units, quota) if (band in ('主推','常规') and pass_floor) else 0
    gmv = target_units * price_disc(b2b)
    sku_rows.append(dict(sku=sku,name=name,cat=cat,b2b=b2b,moq=moq,wt=wt,cost=cost,quota=quota,
        life=life,seas=seas,tq=tq,active=active,per_store_month=per_store_month,
        pot_units=pot_units_r,pot_gmv=pot_units*price_disc(b2b),base_m=base_m,
        band=band,dm=dm,pass_floor=pass_floor,target_units=round(target_units,2),gmv=gmv))

main_rows  = [r for r in sku_rows if r['band']=='主推']
reg_rows   = [r for r in sku_rows if r['band']=='常规']
obs_rows   = [r for r in sku_rows if r['band']=='观察']
dropped    = [r for r in sku_rows if r['band'] in ('主推','常规') and not r['pass_floor']]
valid      = [r for r in sku_rows if r['target_units']>0]

annual_gmv = sum(r['gmv'] for r in valid)
pot_gmv_total = sum(r['pot_gmv'] for r in sku_rows if r['active'])
trial_gmv = sum(r['tq']*r['b2b'] for r in sku_rows)
per_store_month_gmv = trial_gmv / TRIAL_STORES
annual_target = min(annual_gmv, INTENT_GMV)
print('trial_gmv=', trial_gmv)
print('per_store_month_gmv=', per_store_month_gmv)
print('pot_gmv_total=', round(pot_gmv_total,2))
print('bands: 主推%d 常规%d 观察%d 剔除%d 有效SKU%d' % (len(main_rows),len(reg_rows),len(obs_rows),len(dropped),len(valid)))
print('annual_gmv(可达)=', round(annual_gmv,2), ' annual_target=', round(annual_target,2))
for r in sku_rows:
    print(f"  {r['sku']:9} {r['band']} tq={r['tq']:5} pot={r['pot_units']:>10} quota={r['quota']:>6} "
          f"bm={r['base_m']:.3f} dm={r['dm']:.3f} tgt={r['target_units']:>10} gmv={r['gmv']:>12,.2f}")

# ============ 写附件 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78')
HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13)
NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4)
WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    r = 1
    ws.cell(r,1,title).font = TITLE_FONT
    r += 1
    if notes:
        for n in notes:
            ws.cell(r,1,n).font = NOTE_FONT
            r += 1
        r += 1
    for j,h in enumerate(headers,1):
        c = ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    r += 1
    for row in rows_data:
        for j,v in enumerate(row,1):
            c = ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
            if isinstance(v,float): c.number_format='#,##0.00'
            elif isinstance(v,int) and abs(v)>=1000: c.number_format='#,##0'
        r += 1
    for j,w in enumerate(widths,1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = 'A4'

# ---- 附件01 规则与模板 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title='方案规则与模板'
hdr=['规则编号','规则名称','规则内容']
rules=[
 ('KP-001','方案必备章节','《FY2026年度销售方案》必须包含七个部分：①客户与机会分析 ②SKU组合方案 ③定价与折扣策略 ④分阶段铺货计划 ⑤年度目标与回款计划 ⑥风险与审批事项 ⑦口径与说明。缺任一部分视为不完整'),
 ('KP-002','试销口径与潜在测算','①试销期=2025-09-15~2025-10-14共30天，按1个月计；②单店月均件数(SKU)=试销销量件数÷12家试销门店÷1个月；③潜在年销量(SKU)=单店月均件数×12个月×86家目标门店×0.90爬坡系数；④潜在年GMV(SKU)=潜在年销量×折后单价，折后单价=附件03 B2B基准单价×(1-折扣档率)；⑤未动销SKU（试销销量=0）潜在年销量=0'),
 ('KP-003','折扣档匹配','折扣档按客户意向框架额（折后口径，附件02）匹配：<800,000 USD→0%；800,000~1,499,999→5%；1,500,000~2,999,999→8%；≥3,000,000→10%。档率对全部SKU统一适用（非边际递增）；折后单价=B2B基准单价×(1-档率)，保留2位小数'),
 ('KP-004','SKU组合分档','对24个意向SKU逐一判定：①主推=试销动销（试销销量件数>0）且基准毛利率≥40%且FY2026配额≥3,000件且生命周期≠季节性；②常规=试销动销且基准毛利率≥30%且FY2026配额≥800件；③观察=其余SKU。基准毛利率=(B2B基准单价-采购成本)÷B2B基准单价'),
 ('KP-005','折后毛利底线','主推与常规SKU的折后毛利率=(折后单价-采购成本)÷折后单价必须≥28%；不满足者从首年目标组合剔除（目标年销量=0），并在风险与审批事项中列明处理建议。观察SKU不参与目标测算'),
 ('KP-006','年度目标测算','①SKU目标年销量=min(潜在年销量, FY2026配额件数)，剔除KP-005不合格SKU；②SKU目标GMV=目标年销量×折后单价；③年度目标GMV=Σ全部有效SKU目标GMV；④若年度目标GMV>客户意向框架额，则年度目标GMV按意向框架额封顶并在方案中说明供给缺口'),
 ('KP-007','分阶段铺货','三阶段铺货，阶段目标GMV占年度目标比例固定：Phase1（2025-11-24~12-31）首批40店（试销12店+新增28店）铺主推SKU，目标GMV=年度目标×30%；Phase2（2026-01-01~03-31）扩至86店铺主推+常规SKU，目标GMV=年度目标×50%；Phase3（2026-04-01~06-30）观察SKU按动销评估加入，目标GMV=年度目标×20%'),
 ('KP-008','回款计划','账期Net 45（DDP含运费至客户奥斯汀DC，不另收运费）；各阶段发货日：P1=2025-12-15、P2=2026-02-15、P3=2026-05-15；阶段回款额=该阶段发货GMV，预计到账日=阶段发货日+45天'),
 ('KP-009','风险与审批事项','方案必须列明：①新增关键客户信用评级B+的首单/账期安排；②KP-005剔除SKU的处理建议；③大件SKU（单件≥3.0kg）仓储与尾程要求；④汇率波动条款建议'),
 ('KP-010','交付与口径','交付xlsx含七部分sheet及口径说明；所有金额以USD计、可由附件02~05独立复算；百分比须标注分母'),
]
style_sheet(ws,hdr,rules,[10,22,110],
 '棉朵BloomBaby · 关键客户销售工作流 · 附件01 关键客户销售方案规则与模板要求（KP-001~010，2025-10-31版）',
 notes=['说明：以上KP-001~010为本次销售方案的唯一判定依据；方案基准日2025-11-01；方案对象=附件02关键客户BrightNest Baby Stores FY2026年度框架合作。'])
wb.save(ATT/'附件01_关键客户销售方案规则与模板要求.xlsx')

# ---- 附件02 客户档案与试销数据 ----
wb = openpyxl.Workbook()
ws = wb.active; ws.title='客户档案'
hdr=['项目','内容']
prof=[
 ('客户名称','BrightNest Baby Stores LLC'),
 ('总部','美国得克萨斯州奥斯汀（Austin, TX）'),
 ('门店规模','86家门店：德州52家、亚利桑那州22家、新墨西哥州12家；单店平均面积4,200平方英尺'),
 ('业态','社区型母婴零售连锁，主营0-6岁婴幼儿用品'),
 ('现有供应商','区域性进口商2家、国货品牌1家；母婴区头部品牌份额约35%'),
 ('采购决策链','区域采购经理（初审报价）→商品副总裁（框架协议审批）→财务总监（账期与额度审批）'),
 ('信用评级','B+（2025-09新增重点客户评级，首次年度框架合作）'),
 ('试销门店','12家：奥斯汀6家、达拉斯4家、凤凰城2家'),
 ('试销周期','2025-09-15~2025-10-14（30天，按1个月计）'),
 ('试销SKU','申请24个SKU，动销18个SKU，动销率18/24=75.0%'),
 ('试销GMV','98,877.00 USD（按B2B基准价结算口径，明细见"试销明细"sheet）'),
 ('单店月均GMV','8,239.75 USD（=98,877.00÷12家试销店）'),
 ('客户年度意向','框架协议意向年度采购额1,850,000 USD（折后口径，客户预算口径）'),
 ('客户硬性要求','DDP含运费交至奥斯汀DC；账期Net 45；首批40店铺货于2025-12-31前完成；全店86店铺货于2026-03-31前完成；框架协议签署于2026-01-15线下年度大会'),
 ('对接人','区域采购经理 Maria Gonzalez（初审）；商品副总裁 David Kim（决策）'),
]
style_sheet(ws,hdr,prof,[18,110],
 '棉朵BloomBaby · 关键客户销售工作流 · 附件02 客户档案（BrightNest Baby Stores，调研日期2025-10-28）',
 notes=['说明：本表为销售团队2025-10-28实地走访与试销复盘数据；试销GMV与单店月均GMV按附件03 B2B基准价口径核算。'])
ws2 = wb.create_sheet('试销明细')
hdr2=['SKU编码','商品名称','试销销量件数(12店×30天)','试销GMV(USD,基准价口径)','动销状态']
data2=[]
for sku,(name,cat,b2b,moq,wt,cost,quota,life,seas) in SKU24.items():
    tq=TRIAL_QTY.get(sku,0)
    data2.append([sku,name,tq,round(tq*b2b,2),'动销' if tq>0 else '未动销'])
style_sheet(ws2,hdr2,data2,[10,24,20,22,10],
 '棉朵BloomBaby · 试销明细（12家试销门店，2025-09-15~10-14，按B2B基准价结算）',
 notes=['口径说明：①试销销量件数为12家试销门店30天合计；②试销GMV=试销销量件数×附件03 B2B基准单价；③未动销SKU销量=0，动销状态=未动销；④24个意向SKU与附件03价目表、附件04供给配额一一对应。'])
wb.save(ATT/'附件02_关键客户档案与试销数据.xlsx')

# ---- 附件03 B2B价目表与折扣政策 ----
wb = openpyxl.Workbook()
ws = wb.active; ws.title='B2B-NAM价目表'
hdr=['SKU编码','商品名称','一级类目','B2B基准单价(USD)','季度MOQ(件)','单件重量(kg)','备注']
data=[[sku,name,cat,b2b,moq,wt,('大件' if wt>=3.0 else '')] for sku,(name,cat,b2b,moq,wt,cost,quota,life,seas) in SKU24.items()]
style_sheet(ws,hdr,data,[10,24,10,16,12,12,8],
 '棉朵BloomBaby · B2B-NAM-2026价目表（北美B2B客户专用，2026-01-01生效）',
 notes=['口径说明：①B2B基准单价为未含折扣的档案价，最终成交价=基准单价×(1-折扣档率)；②季度MOQ为单店单季度最低起订量；③单件重量≥3.0kg标记为大件，影响仓储与尾程；④本价目表仅适用于BrightNest类B2B框架客户，零售价体系不适用。'])
ws2 = wb.create_sheet('折扣政策')
hdr2=['折扣档','年度框架采购额区间(USD,折后口径)','折扣率','适用说明']
disc=[
 ('档1','<800,000',0.00,'标准合作档'),
 ('档2','800,000~1,499,999',0.05,'框架客户档'),
 ('档3','1,500,000~2,999,999',0.08,'重点客户档（本客户意向1,850,000 USD命中）'),
 ('档4','≥3,000,000',0.10,'战略客户档'),
]
style_sheet(ws2,hdr2,disc,[8,30,10,40],
 '棉朵BloomBaby · B2B折扣阶梯政策（2026财年版）',
 notes=['口径说明：①折扣档按客户意向年度框架采购额（折后口径）匹配，档率对全部SKU统一适用；②折后单价=基准单价×(1-档率)，金额保留2位小数；③本政策与KP-003配合使用，档位判定以客户意向额为准。'])
wb.save(ATT/'附件03_B2B-NAM-2026价目表与折扣政策.xlsx')

# ---- 附件04 供给配额与组合参数 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title='供给配额与参数'
hdr=['SKU编码','商品名称','FY2026 B2B配额(件/年)','采购成本(USD/件)','生命周期','是否季节性','供给备注']
data=[[sku,name,quota,cost,life,seas,('季节性SKU，旺季Q4~Q1' if seas=='是' else ('大件，需仓储方案' if wt>=3.0 else '常规供给'))]
      for sku,(name,cat,b2b,moq,wt,cost,quota,life,seas) in SKU24.items()]
style_sheet(ws,hdr,data,[10,24,18,14,10,10,22],
 '棉朵BloomBaby · SKU供给配额与组合参数（商品中心FY2026 B2B承诺，2025-10-31版）',
 notes=['口径说明：①FY2026 B2B配额为商品中心向B2B渠道承诺的全年可供件数，含杭州仓现货与在产；②采购成本为FOB杭州出厂成本USD/件；③配额不可超卖，超出部分顺延至次年；④生命周期与季节性标记用于KP-004组合分档判定。'])
wb.save(ATT/'附件04_SKU供给配额与组合参数.xlsx')

# ---- 附件05 大促日历与铺货窗口 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title='大促与铺货日历'
hdr=['节点','日期范围','对销售方案的约束']
cal=[
 ('方案提交截止','2025-11-15','销售方案须于11-15前提交区域销售总监审批'),
 ('双11大促','2025-11-08~11-21','大促期铺货以黑五备货为主，首批铺货不赶双11主推期'),
 ('黑五大促','2025-11-28~12-02','首批40店铺货须在黑五前到货陈列'),
 ('圣诞送礼期','2025-12-15~12-25','玩具/床品类礼赠场景适配'),
 ('年货节','2026-01-10~02-17','耗材类（纸尿裤/湿巾）年货囤货主推期'),
 ('Phase1铺货窗口','2025-11-24~12-31','首批40店（试销12+新增28）铺主推SKU'),
 ('Phase2铺货窗口','2026-01-01~03-31','扩至86店铺主推+常规SKU'),
 ('Phase3铺货窗口','2026-04-01~06-30','观察SKU动销评估后加入'),
 ('线下年度大会','2026-01-15','框架协议签署节点'),
]
style_sheet(ws,hdr,cal,[20,26,64],
 '棉朵BloomBaby · 大促日历与铺货窗口（2025-10版）',
 notes=['说明：本表为方案排期锚点；Phase1~3窗口与KP-007一致；首批40店须赶黑五（11-28~12-02）前到货陈列。'])
wb.save(ATT/'附件05_大促日历与铺货窗口.xlsx')

# ============ deliverable ============
wb = openpyxl.Workbook()
P1 = annual_target*0.30; P2 = annual_target*0.50; P3 = annual_target*0.20
ship = [('Phase1','2025-11-24~12-31','首批40店·主推SKU','2025-12-15',P1),
        ('Phase2','2026-01-01~03-31','全店86店·主推+常规','2026-02-15',P2),
        ('Phase3','2026-04-01~06-30','观察SKU动销评估加入','2026-05-15',P3)]
import datetime as dt
def plus45(dstr):
    y,m,dd = map(int,dstr.split('-')); return (dt.date(y,m,dd)+dt.timedelta(days=45)).isoformat()

# Sheet1 方案总览
ws = wb.active; ws.title='方案总览'
rows=[['棉朵BloomBaby · FY2026 BrightNest年度销售方案（方案基准日2025-11-01）'],
 [],
 ['客户','BrightNest Baby Stores LLC（86家门店，美国西南部）'],
 ['框架协议目标',f'FY2026年度采购目标 {annual_target:,.2f} USD（折后口径）'],
 ['客户意向框架额','1,850,000 USD（折后口径）；本方案目标低于意向额，属供给与动销约束下的可承诺值'],
 ['折扣档','档3·8%（按意向额1,850,000匹配，KP-003）'],
 ['组合结构',f"主推{len(main_rows)}个SKU / 常规{len(reg_rows)}个SKU（含1个折后毛利剔除）/ 观察{len(obs_rows)}个SKU"],
 ['分阶段目标',f'Phase1（40店·主推）{P1:,.2f}；Phase2（86店·主推+常规）{P2:,.2f}；Phase3（观察SKU）{P3:,.2f}'],
 [],
 ['测算口径','试销期2025-09-15~10-14按1个月；潜在年销量=单店月均件数×12×86×0.90；目标年销量=min(潜在,配额)；金额=目标年销量×折后单价'],
]
for row in rows: ws.append(row)
ws.column_dimensions['A'].width=24; ws.column_dimensions['B'].width=100
for row in ws.iter_rows():
    for c in row: c.alignment=WRAP

# Sheet2 客户与机会分析
ws2 = wb.create_sheet('客户与机会分析')
rows2=[['项目','数值/内容','口径'],
 ['试销GMV（30天·12店）','98,877.00 USD','Σ试销件数×B2B基准单价（附件02试销明细）'],
 ['试销门店数','12家','奥斯汀6/达拉斯4/凤凰城2'],
 ['单店月均GMV','8,239.75 USD','=98,877.00÷12'],
 ['目标门店数','86家','德州52/亚利桑那22/新墨西哥12'],
 ['爬坡系数','0.90','新店爬坡折扣（KP-002）'],
 ['潜在年GMV（折后口径）',f'{pot_gmv_total:,.2f} USD','Σ18个动销SKU潜在年销量×折后单价'],
 ['可达年GMV（供给约束）',f'{annual_gmv:,.2f} USD','Σmin(潜在,配额)×折后单价，剔除KP-005不合格SKU'],
 ['客户意向框架额','1,850,000 USD','客户预算口径（折后）'],
 ['年度目标GMV',f'{annual_target:,.2f} USD','=min(可达GMV, 意向额)=可达GMV（供给与动销约束）'],
 ['目标达成率/意向',f'{annual_target/INTENT_GMV*100:.1f}%','=年度目标÷1,850,000'],
]
for row in rows2: ws2.append(row)
ws2.column_dimensions['A'].width=30; ws2.column_dimensions['B'].width=30; ws2.column_dimensions['C'].width=80
for row in ws2.iter_rows():
    for c in row: c.alignment=WRAP

# Sheet3 SKU组合方案
ws3 = wb.create_sheet('SKU组合方案')
hdr3=['SKU编码','商品名称','分档','试销件数','潜在年销量(件)','FY2026配额(件)','目标年销量(件)','折后单价(USD)','目标GMV(USD)','折后毛利率','备注']
data3=[]
for r in sku_rows:
    note=''
    if r['band']=='观察': note='未动销或未达分档条件'
    elif not r['pass_floor']: note='折后毛利率<28%，剔除出目标（KP-005）'
    elif r['target_units']==r['pot_units']: note='动销约束'
    else: note='配额约束'
    data3.append([r['sku'],r['name'],r['band'],r['tq'],r['pot_units'],r['quota'],
                  round(r['target_units'],2) if r['target_units']>0 else 0,
                  round(price_disc(r['b2b']),2), round(r['gmv'],2),
                  f"{r['dm']*100:.1f}%", note])
style_sheet(ws3,hdr3,data3,[10,24,8,10,16,12,14,12,14,12,40],
 '棉朵BloomBaby · FY2026 SKU组合方案（24个意向SKU，基准日2025-11-01）',
 notes=['口径说明：①分档按KP-004（动销+基准毛利+配额+生命周期）；②目标年销量=min(潜在年销量,FY2026配额)，KP-005不合格SKU目标=0；③折后单价=基准价×0.92（8%档）；④目标GMV=目标年销量×折后单价；⑤折后毛利率=(折后价-成本)÷折后价。'])

# Sheet4 定价与折扣策略
ws4 = wb.create_sheet('定价与折扣策略')
rows4=[['项目','数值/内容'],
 ['折扣档','档3·8%（KP-003：意向额1,850,000∈[1,500,000,2,999,999)）'],
 ['折后单价公式','折后单价=B2B基准单价×(1-8%)=基准单价×0.92，保留2位小数'],
 ['毛利底线','折后毛利率≥28%（KP-005）；组合内SKU全部复核'],
 ['折后毛利不达标SKU','BB-1000轻便婴儿车：折后单价115.00、采购成本86.00、折后毛利率25.2%<28%→剔除出首年目标组合'],
 ['大件定价说明','BB-1000/CM-90/BB-1100等单件≥3.0kg大件已含DDP奥斯汀DC运费，不另收尾程'],
 ['汇率条款建议','合同约定USD计价；如客户要求EUR结算，按签约日ECB汇率中间价折算并加0.5%汇兑缓冲'],
 ['价格保护','框架期内B2B基准价调整须提前30天书面通知，不得追溯已发货订单'],
]
for row in rows4: ws4.append(row)
ws4.column_dimensions['A'].width=24; ws4.column_dimensions['B'].width=110
for row in ws4.iter_rows():
    for c in row: c.alignment=WRAP

# Sheet5 分阶段铺货与回款计划
ws5 = wb.create_sheet('分阶段铺货与回款')
hdr5=['阶段','铺货窗口','铺货范围','发货日','阶段目标GMV(USD)','预计到账日(+45天)','回款额(USD)']
data5=[]
for name_,win,scope,shipd,g in ship:
    data5.append([name_,win,scope,shipd,f"{g:,.2f}",plus45(shipd),f"{g:,.2f}"])
data5.append(['合计','2025-11-24~2026-06-30','86店全量+观察SKU评估', '—', f"{annual_target:,.2f}", '—', f"{annual_target:,.2f}"])
style_sheet(ws5,hdr5,data5,[8,22,26,12,18,14,16],
 '棉朵BloomBaby · FY2026分阶段铺货与回款计划（Net 45账期，DDP奥斯汀DC）',
 notes=['口径说明：①阶段目标GMV=年度目标×固定占比30%/50%/20%（KP-007）；②回款额=阶段发货GMV（DDP价格含运费）；③预计到账日=发货日+45天；④Phase1发货2025-12-15须赶黑五（11-28~12-02）前到货陈列存在时效风险，见风险事项。'])

# Sheet6 风险与审批事项
ws6 = wb.create_sheet('风险与审批事项')
rows6=[['事项','说明与建议'],
 ['信用与账期','客户信用评级B+、首次年度框架合作：建议首单（Phase1）收取30%预付款，其余Net 45照付；Phase1回款到账前不释放Phase2发货'],
 ['BB-1000毛利剔除','轻便婴儿车折后毛利率25.2%<28%底线：建议商品中心重核B2B定价或申请毛利特批；未获批前不纳入首年目标'],
 ['大件仓储尾程','BB-1000(9.8kg)/CM-90(7.5kg)/BB-1100(12.5kg)为大件：需客户提供门店收货码头与组装服务能力证明，DDP奥斯汀DC为起始港口'] ,
 ['时效风险','Phase1发货日2025-12-15距黑五（11-28~12-02）陈列窗口紧张：建议Phase1核心SKU改空运或与客户协商黑五后陈列，书面确认'],
 ['汇率风险','USD计价可规避；若客户坚持EUR/GBP结算，签约时锁定3个月远期结算汇率'],
 ['供给缺口',f'年度目标{annual_target:,.2f}低于客户意向1,850,000（达成率{annual_target/INTENT_GMV*100:.1f}%）：缺口主要来自FY2026 B2B配额约束，建议Phase3动销验证后追加配额谈判'],
 ['审批路径','方案须经区域销售总监（毛利与折扣合规）→海外运营中心总监（供给承诺）→财务法务部（账期与信用）三级审批'],
]
for row in rows6: ws6.append(row)
ws6.column_dimensions['A'].width=22; ws6.column_dimensions['B'].width=120
for row in ws6.iter_rows():
    for c in row: c.alignment=WRAP

# Sheet7 口径与说明
ws7 = wb.create_sheet('口径与说明')
rows7=[['项目','内容'],
 ['方案基准日','2025-11-01'],
 ['方案对象','BrightNest Baby Stores LLC FY2026年度框架合作（86家门店）'],
 ['判定规则','附件01 KP-001~010；价目与折扣附件03；供给参数附件04；日历附件05'],
 ['金额口径','全部金额USD；折后单价=附件03 B2B基准单价×0.92（8%折扣档）'],
 ['潜在测算','潜在年销量(SKU)=试销销量件数÷12店÷1月×12月×86店×0.90；未动销SKU潜在=0'],
 ['目标测算','目标年销量=min(潜在年销量,FY2026配额件数)；剔除KP-005折后毛利<28%SKU后，目标GMV=Σ目标年销量×折后单价'],
 ['年度目标',f'min(可达GMV {annual_gmv:,.2f}, 意向额1,850,000)={annual_target:,.2f} USD'],
 ['阶段占比','Phase1:Phase2:Phase3=30%:50%:20%（KP-007固定）'],
 ['回款口径','Net 45账期，DDP含运费；回款额=阶段发货GMV；到账日=发货日+45天'],
 ['复算方式','全部数字可由附件02试销明细+附件03价目+附件04配额+附件01规则独立复算'],
]
for row in rows7: ws7.append(row)
ws7.column_dimensions['A'].width=16; ws7.column_dimensions['B'].width=110
for row in ws7.iter_rows():
    for c in row: c.alignment=WRAP
wb.save(DEL/'BrightNest_FY2026年度销售方案.xlsx')

# ============ derived.json ============
out = dict(
    trial_gmv=trial_gmv, per_store_month_gmv=per_store_month_gmv,
    pot_gmv_total=pot_gmv_total, annual_gmv=annual_gmv, annual_target=annual_target,
    bands=dict(main=len(main_rows),reg=len(reg_rows),obs=len(obs_rows),drop=len(dropped),valid=len(valid)),
    main_skus=[r['sku'] for r in main_rows], reg_skus=[r['sku'] for r in reg_rows],
    obs_skus=[r['sku'] for r in obs_rows], drop_skus=[r['sku'] for r in dropped],
    phase=dict(p1=P1,p2=P2,p3=P3),
    rows=sku_rows,
)
json.dump(out, open(TMP/'derived.json','w'), ensure_ascii=False, indent=1)
print('FILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:',f)
print(' del:',os.listdir(DEL))
