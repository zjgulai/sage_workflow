#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056796562362175 · 门店日常经营工作流/监控门店商品可售率
场景：棉朵BloomBaby 5家线下门店（国内体验店SH/CD + 北美连锁店LA/SEA/AUS）
2025-10月度商品可售率巡检，基准日2025-10-31，报告周期次月3个工作日前提交。
产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os, random
from openpyxl import Workbook
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

HDR_FILL = PatternFill('solid', fgColor='1F4E79'); HDR_FONT = Font(color='FFFFFF', bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color='1F4E79'); NOTE_FONT = Font(size=9, color='555555')
WARN_FILL = PatternFill('solid', fgColor='FCE4EC'); YEL_FILL = PatternFill('solid', fgColor='FFF3E0')
OK_FILL = PatternFill('solid', fgColor='E8F5E9')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

rng = random.Random(20251031)

def sheet_title(ws, text, note=''):
    ws.cell(1,1,text).font = TITLE_FONT
    if note: ws.cell(2,1,note).font = NOTE_FONT
    return 4

def put_table(ws, r0, headers, rows, widths=None, fills=None):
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

# ============ 门店与SKU主数据 ============
# code, name, region, currency, staff_note
STORES = [
    ('SH',  '上海体验店（静安大悦城店）', '国内', 'CNY'),
    ('CD',  '成都体验店（太古里店）',     '国内', 'CNY'),
    ('LA',  '洛杉矶门店（Santa Monica）', '北美', 'USD'),
    ('SEA', '西雅图门店（U-Village）',    '北美', 'USD'),
    ('AUS', '奥斯汀门店（Domain）',       '北美', 'USD'),
]
FX = 7.10  # USD/CNY 折算锚点（2025-10均值，BRAND_BIBLE §3）

# sku, 品名, 门店品类, 一级类目, USD建议价, 应售范围, 应售说明
SKUS = [
    ('BB-1000','轻便婴儿车','出行类','出行',199.0,'ALL',''),
    ('BB-1100','双人折叠婴儿车','出行类','出行',289.0,'ALL',''),
    ('CS-200','提篮式安全座椅','出行类','出行',139.0,'ALL',''),
    ('MB-300','新生儿提篮','出行类','出行',119.0,'ALL',''),
    ('HT-01','婴儿背带','出行类','出行',34.9,'CN','北美门店暂未引进'),
    ('NB-DB01','纸尿裤日用NB','耗材类','消耗品',9.9,'ALL',''),
    ('NB-DB02','纸尿裤夜用NB+','耗材类','消耗品',11.9,'ALL',''),
    ('NB-Pull','拉拉裤NB','耗材类','消耗品',12.9,'ALL',''),
    ('FW-80','婴儿湿巾80抽','耗材类','消耗品',4.9,'ALL',''),
    ('BF-150','防胀气奶瓶150ml','喂养类','喂养',8.9,'ALL',''),
    ('BF-250','防胀气奶瓶250ml','喂养类','喂养',9.9,'ALL',''),
    ('FM-02','辅食料理机','喂养类','喂养',69.0,'ALL',''),
    ('SC-250','吸管杯250ml','喂养类','喂养',12.9,'ALL',''),
    ('PT-03','恒温水壶1.5L','喂养类','喂养',32.9,'ALL',''),
    ('BS-4P','婴儿床品4件套','家居类','家居',39.9,'ALL',''),
    ('CM-90','护脊婴儿床垫90×190','家居类','家居',99.0,'ALL',''),
    ('MP-60','隔尿床笠60×80','家居类','家居',10.9,'ALL',''),
    ('NP-01','婴儿床围护栏','家居类','家居',44.9,'ALL',''),
    ('SW-01','防惊跳睡袋','家居类','家居',27.9,'CN','北美门店暂未引进'),
    ('BS-300','二类婴儿洗发沐浴','洗护类','洗护',8.9,'ALL',''),
    ('CM-50','护臀膏50ml','洗护类','洗护',7.9,'ALL',''),
    ('TK-100','早教积木100pcs','玩具类','玩具',24.9,'ALL',''),
    ('SW-60','婴儿感统球60cm','玩具类','玩具',19.9,'ALL',''),
    ('TK-Xmas','圣诞主题积木','玩具类','玩具',34.9,'ALL',''),
    ('TP-02','婴儿体温计额温枪','其他类','健康',29.9,'ALL',''),
    ('BB-Rain','婴儿车雨罩','其他类','配件',14.9,'CN','北美门店暂未引进'),
    ('CM-Winter','加厚连体睡衣NB','其他类','服饰',22.9,'CN','北美门店暂未引进'),
]
CN_ONLY = {'HT-01','SW-01','BB-Rain','CM-Winter'}

def in_assort(sku, store):
    return sku[5] == 'ALL' or (sku[5] == 'CN' and store[0] in ('SH','CD'))

CATS = ['出行类','耗材类','喂养类','家居类','洗护类','玩具类','其他类']

# ============ 库存基线生成（确定性伪随机） ============
# (sku_cat -> (陈列min,max, 后仓min,max, 不良品概率))
STOCK_RANGE = {
    '耗材类': (150, 420, 120, 320),
    '喂养类': (18, 70, 25, 110),
    '家居类': (4, 16, 6, 32),
    '洗护类': (30, 95, 40, 140),
    '玩具类': (15, 55, 20, 75),
    '出行类': (1, 5, 2, 9),
    '其他类': (8, 40, 10, 60),
}

def gen_stock(sku, store):
    """返回 (陈列, 后仓, 不良品, 状态, 备注)"""
    cat = sku[2]
    lo1, hi1, lo2, hi2 = STOCK_RANGE[cat]
    disp = rng.randint(lo1, hi1)
    back = rng.randint(lo2, hi2)
    defect = rng.choice([0,0,0,0,1,1,2,3])
    status = '在售'
    note = ''
    return disp, back, defect, status, note

# ============ 设计的异常（store, sku -> 覆盖字段） ============
# key=(store_code, sku_code): dict(disp,back,defect,status,note)
EXC = {
    # ---- SH 上海体验店 ----
    ('SH','MP-60'):  dict(disp=0,  back=1, defect=1, status='在售',      note='月末盘点差异待复核：账面陈列为0，后仓1件判不良品'),
    ('SH','NB-DB02'):dict(disp=20, back=40, defect=0, status='临期冻结', note='效期剩余约5个月，按AV-05冻结不可售，待退换货'),
    ('SH','BB-1000'):dict(disp=1,  back=2, defect=0, status='在售',      note='10月中大件调拨至CD店，月末补货在途'),
    ('SH','BB-1100'):dict(disp=3,  back=5, defect=0, status='清仓',      note='老款双人车清仓，售完即止'),
    # ---- CD 成都体验店 ----
    ('CD','FM-02'):  dict(disp=0,  back=0, defect=0, status='在售',      note='开学季需求旺盛断货，供应商补货7天在途'),
    ('CD','TK-100'): dict(disp=6,  back=12, defect=0, status='在售',     note='10月上旬断货2天后补货到位'),
    ('CD','SW-01'):  dict(disp=6,  back=10, defect=0, status='清仓',     note='睡袋季末清仓'),
    # ---- LA 洛杉矶门店 ----
    ('LA','NB-DB01'):dict(disp=0,  back=0, defect=0, status='在售',      note='海运补货延误，预计11-08到仓'),
    ('LA','CS-200'): dict(disp=0,  back=0, defect=0, status='在售',      note='大件补货走FBA转运，预计11-05到仓'),
    ('LA','FM-02'):  dict(disp=8,  back=12, defect=0, status='下架整改', note='抽检疑似包装印刷偏差，待质检放行'),
    ('LA','TK-100'): dict(disp=0,  back=0, defect=0, status='在售',      note='断货后补货未到，转入11月补货计划'),
    ('LA','BB-1100'):dict(disp=1,  back=3, defect=0, status='在售',      note='大件低库存周转中'),
    # ---- SEA 西雅图门店 ----
    ('SEA','CM-90'): dict(disp=1,  back=3, defect=0, status='下架整改', note='床垫抽检待复核，整批暂停售卖'),
    ('SEA','MP-60'): dict(disp=4,  back=6, defect=0, status='临期冻结', note='效期剩余约5个月，冻结待退'),
    ('SEA','NB-Pull'):dict(disp=8, back=15, defect=0, status='在售',     note='10月上旬断货5天，月中补货到位'),
    ('SEA','TK-Xmas'):dict(disp=18,back=25, defect=0, status='在售',     note='圣诞季备货充足'),
    # ---- AUS 奥斯汀门店 ----
    ('AUS','BS-300'):dict(disp=10, back=20, defect=0, status='临期冻结', note='效期剩余约4个月，冻结待退'),
    ('AUS','SW-60'): dict(disp=0,  back=0, defect=0, status='在售',      note='盘点差异调整后断货，补货在途'),
    ('AUS','BF-250'):dict(disp=0,  back=0, defect=0, status='在售',      note='奶瓶断货6天，补货在途'),
    ('AUS','TK-Xmas'):dict(disp=15,back=30, defect=0, status='清仓',     note='圣诞积木季末清仓'),
}

# ============ 附件03 销售与断货记录（store -> {sku:(销量,断货天数,备注)}） ============
# 仅收录 10月销量>0 或 断货天数>0 的记录
SALES = {
 'SH': {
   'NB-DB01':(96,0,''),'NB-DB02':(30,10,'临期冻结后断货'),'NB-Pull':(88,0,''),'FW-80':(42,0,''),
   'BF-150':(34,0,''),'BF-250':(28,0,''),'FM-02':(11,0,''),'SC-250':(26,0,''),'PT-03':(9,0,''),
   'BS-4P':(7,0,''),'CM-90':(4,0,''),'MP-60':(22,6,'盘点差异断货'),'NP-01':(3,0,''),
   'BS-300':(38,0,''),'CM-50':(30,0,''),'TK-100':(12,0,''),'SW-60':(9,0,''),'TK-Xmas':(15,0,''),
   'BB-1000':(5,3,'大件调拨期断货'),'BB-1100':(4,0,''),'CS-200':(6,0,''),'MB-300':(8,0,''),
   'HT-01':(7,0,''),'TP-02':(5,0,''),'BB-Rain':(2,0,''),'CM-Winter':(4,0,''),
 },
 'CD': {
   'NB-DB01':(110,0,''),'NB-DB02':(52,0,''),'NB-Pull':(95,0,''),'FW-80':(48,0,''),
   'BF-150':(40,0,''),'BF-250':(33,0,''),'FM-02':(12,7,'开学季断货'),'SC-250':(30,0,''),'PT-03':(11,0,''),
   'BS-4P':(9,0,''),'CM-90':(5,0,''),'MP-60':(26,0,''),'NP-01':(4,0,''),'SW-01':(6,0,''),
   'BS-300':(44,0,''),'CM-50':(35,0,''),'TK-100':(9,2,'上旬断货后补货'),'SW-60':(11,0,''),'TK-Xmas':(18,0,''),
   'BB-1000':(6,0,''),'BB-1100':(3,0,''),'CS-200':(7,0,''),'MB-300':(9,0,''),'HT-01':(8,0,''),
   'TP-02':(6,0,''),'BB-Rain':(3,0,''),'CM-Winter':(5,0,''),
 },
 'LA': {
   'NB-DB01':(80,12,'海运延误断货'),'NB-DB02':(46,0,''),'NB-Pull':(74,0,''),'FW-80':(36,0,''),
   'BF-150':(30,0,''),'BF-250':(24,0,''),'FM-02':(10,15,'下架整改断货'),'SC-250':(22,0,''),'PT-03':(8,0,''),
   'BS-4P':(6,0,''),'CM-90':(3,0,''),'MP-60':(19,0,''),'NP-01':(2,0,''),
   'BS-300':(33,0,''),'CM-50':(26,0,''),'TK-100':(8,9,'断货未补'),'SW-60':(8,0,''),'TK-Xmas':(14,0,''),
   'BB-1000':(5,0,''),'BB-1100':(2,0,''),'CS-200':(4,8,'大件断货'),'MB-300':(6,0,''),
   'TP-02':(4,0,''),
 },
 'SEA': {
   'NB-DB01':(64,0,''),'NB-DB02':(38,0,''),'NB-Pull':(58,5,'断货后补货'),'FW-80':(28,0,''),
   'BF-150':(25,0,''),'BF-250':(19,0,''),'FM-02':(8,0,''),'SC-250':(17,0,''),'PT-03':(6,0,''),
   'BS-4P':(5,0,''),'CM-90':(3,20,'下架整改断货'),'MP-60':(15,8,'临期冻结断货'),'NP-01':(2,0,''),
   'BS-300':(26,0,''),'CM-50':(21,0,''),'TK-100':(7,0,''),'SW-60':(7,0,''),'TK-Xmas':(16,0,''),
   'BB-1000':(4,0,''),'BB-1100':(2,0,''),'CS-200':(4,0,''),'MB-300':(5,0,''),'TP-02':(3,0,''),
 },
 'AUS': {
   'NB-DB01':(58,0,''),'NB-DB02':(32,0,''),'NB-Pull':(51,0,''),'FW-80':(24,0,''),
   'BF-150':(22,0,''),'BF-250':(15,6,'断货'),'FM-02':(7,0,''),'SC-250':(14,0,''),'PT-03':(5,0,''),
   'BS-4P':(4,0,''),'CM-90':(3,0,''),'MP-60':(13,0,''),'NP-01':(2,0,''),
   'BS-300':(22,10,'临期冻结断货'),'CM-50':(18,0,''),'TK-100':(6,0,''),'SW-60':(6,3,'盘点差异断货'),'TK-Xmas':(12,0,''),
   'BB-1000':(3,0,''),'BB-1100':(2,0,''),'CS-200':(3,0,''),'MB-300':(4,0,''),'TP-02':(3,0,''),
 },
}

# ============ 计算派生指标 ============
records = []  # 附件02行
for st in STORES:
    sc = st[0]
    for sku in SKUS:
        if not in_assort(sku, st):
            continue
        key = (sc, sku[0])
        if key in EXC:
            e = EXC[key]
            disp, back, defect, status, note = e['disp'], e['back'], e['defect'], e['status'], e['note']
        else:
            disp, back, defect, status, note = gen_stock(sku, st)
            # 防呆：非设计异常行不得出现可用库存<=0（否则制造未设计的不可售SKU）
            if disp + back - defect <= 0:
                defect = max(0, disp + back - 1)
        avail = disp + back - defect
        records.append(dict(store=sc, sname=st[1], region=st[2], ccy=st[3],
                            sku=sku[0], pname=sku[1], cat=sku[2], l1=sku[3],
                            price_usd=sku[4], disp=disp, back=back, defect=defect,
                            avail=avail, status=status, note=note))

def sellable(r):
    """AV-01: 可售=应售∧可用库存>0∧状态∈{在售,清仓}"""
    return r['avail'] > 0 and r['status'] in ('在售', '清仓')

# 附件03结构
sales_rows = []
for st in STORES:
    sc = st[0]
    for sku_code, (qty, oos_days, note) in SALES[sc].items():
        sku = next(s for s in SKUS if s[0] == sku_code)
        if not in_assort(sku, st):
            continue
        sales_rows.append(dict(store=sc, sname=st[1], region=st[2], ccy=st[3],
                               sku=sku_code, pname=sku[1], cat=sku[2],
                               qty=qty, oos_days=oos_days, note=note))

# 派生：店级/品类级可售率 + 断货清单
summary = {}
for st in STORES:
    sc = st[0]
    rs = [r for r in records if r['store'] == sc]
    sellable_n = sum(1 for r in rs if sellable(r))
    total = len(rs)
    # 分品类
    cats = {}
    for cat in CATS:
        crs = [r for r in rs if r['cat'] == cat]
        if not crs: continue
        cn = sum(1 for r in crs if sellable(r))
        cats[cat] = dict(total=len(crs), sellable=cn, rate=cn/len(crs))
    # 断货（附件03中断货天数>0）
    srs = [s for s in sales_rows if s['store'] == sc and s['oos_days'] > 0]
    oos_sku = len(srs); oos_days_sum = sum(s['oos_days'] for s in srs)
    # 断货损失估算（CNY）：断货天数/30 × 月销量 × USD价 × 7.10
    loss_cny = 0.0; loss_detail = []
    for s in srs:
        sku = next(x for x in SKUS if x[0] == s['sku'])
        est = s['oos_days'] / 30.0 * s['qty'] * sku[4] * FX
        loss_cny += est
        loss_detail.append(dict(store=sc, sku=s['sku'], days=s['oos_days'], qty=s['qty'],
                                price_usd=sku[4], est_cny=round(est, 2)))
    summary[sc] = dict(name=st[1], region=st[2], ccy=st[3],
                       total=total, sellable=sellable_n,
                       rate=sellable_n/total, cats=cats,
                       oos_sku=oos_sku, oos_days=oos_days_sum, loss_cny=round(loss_cny,2),
                       loss_detail=loss_detail,
                       unsellable=[dict(sku=r['sku'], pname=r['pname'], cat=r['cat'],
                                        status=r['status'], avail=r['avail'], note=r['note'])
                                   for r in rs if not sellable(r)])

# ============ 附件01 门店应售SKU清单 ============
wb = Workbook(); ws = wb.active; ws.title = '应售SKU清单'
ws.cell(1,1,'棉朵BloomBaby · 门店月度经营 · 附件01 门店应售SKU清单与售价（2025-10）').font = TITLE_FONT
ws.cell(2,1,'口径：应售范围为门店月度经营清单口径（AV-02）；CN=仅国内体验店（SH/CD）应售；ALL=全部5店应售；'
              '国内店零售价=USD建议价×7.10取整，北美店零售价=USD建议价；损失估算统一按USD建议价×7.10折CNY（AV-08）').font = NOTE_FONT
rows = []
for sku in SKUS:
    scope = '全部5店' if sku[5]=='ALL' else '国内体验店（SH/CD）'
    rows.append([sku[0], sku[1], sku[2], sku[3], sku[4],
                 round(sku[4]*FX), sku[4] if sku[5]=='ALL' else '—',
                 scope, sku[6] if sku[6] else '—'])
r = put_table(ws, 4, ['SKU编码','商品名称','门店品类','一级类目','建议零售价(USD)',
                      '国内店零售价(CNY,估)','北美店零售价(USD)','应售范围','应售说明'],
              rows, [12,26,10,10,16,20,18,22,26])
ws.append([])
ws.append(['应售SKU数：国内体验店27个/店，北美门店23个/店（HT-01/SW-01/BB-Rain/CM-Winter 4个SKU仅国内应售）'])
ws.cell(ws.max_row,1).font = Font(italic=True, size=9)
wb.save(f'{ATT}/附件01_门店应售SKU清单.xlsx')

# ============ 附件02 门店库存盘点快照 ============
wb = Workbook(); ws = wb.active; ws.title = '库存盘点快照'
ws.cell(1,1,'棉朵BloomBaby · 门店月度经营 · 附件02 门店SKU库存盘点快照（2025-10-31盘点）').font = TITLE_FONT
ws.cell(2,1,'口径：可用库存=陈列库存+后仓库存−不良品（AV-04）；在途/采购在途不计入门店可用库存；'
              'SKU状态∈{在售,清仓,停售,临期冻结,下架整改}；清仓品可售但须标注（AV-01）；仅列示应售范围内SKU').font = NOTE_FONT
rows = []
for r in records:
    rows.append([r['sname'], r['sku'], r['pname'], r['cat'],
                 r['disp'], r['back'], r['defect'], r['avail'], r['status'], r['note'] if r['note'] else '—'])
put_table(ws, 4, ['门店','SKU编码','商品名称','门店品类','陈列库存(件)','后仓库存(件)',
                  '不良品(件)','可用库存(件)','SKU状态','备注'],
          rows, [26,10,24,10,13,13,12,13,12,52])
wb.save(f'{ATT}/附件02_门店SKU库存盘点快照.xlsx')

# ============ 附件03 门店销售与断货记录 ============
wb = Workbook(); ws = wb.active; ws.title = '销售与断货记录'
ws.cell(1,1,'棉朵BloomBaby · 门店月度经营 · 附件03 门店SKU销售与断货记录（2025-10-01~10-31）').font = TITLE_FONT
ws.cell(2,1,'口径：销量=门店POS当月售出件数（不含退货）；断货天数=当月门店可用库存≤0且仍有销售需求的天数'
              '（由门店每日库存巡检记录汇总，AV-03）；仅列示当月有销量或有断货的SKU；'
              '未列示的应售SKU视为当月销量0、断货0天').font = NOTE_FONT
rows = []
for s in sales_rows:
    rows.append([s['sname'], s['sku'], s['pname'], s['cat'], s['qty'], s['oos_days'], s['note'] if s['note'] else '—'])
put_table(ws, 4, ['门店','SKU编码','商品名称','门店品类','10月销量(件)','断货天数(天)','备注'],
          rows, [26,10,24,10,14,14,46])
wb.save(f'{ATT}/附件03_门店销售与断货记录.xlsx')

# ============ 附件04 可售率监控与补货规则 ============
wb = Workbook(); ws = wb.active; ws.title = '可售率监控规则'
ws.cell(1,1,'棉朵BloomBaby · 门店月度经营 · 附件04 门店商品可售率监控与补货规则（AV-01~AV-09）').font = TITLE_FONT
ws.cell(2,1,'版本：2025-09-15版｜适用范围：全部线下门店月度可售率巡检').font = NOTE_FONT
rows = [
 ('AV-01','可售率口径','门店月度可售率=可售SKU数÷应售SKU数（按店、按品类分别计算）。可售SKU=同时满足：①在附件01应售清单内；②月末可用库存>0（可用库存=陈列库存+后仓库存−不良品，AV-04）；③SKU状态∈{在售,清仓}。SKU状态为停售/临期冻结/下架整改的，无论库存多少均不计可售。分母=该店应售SKU数，不含应售范围外SKU'),
 ('AV-02','应售范围','应售范围以附件01为准：全部5店应售SKU与仅国内体验店应售SKU分列；门店新增/退出应售SKU须经商品中心审批并更新附件01，巡检当月以盘点快照（附件02）实际在售范围与附件01一致性核对为准'),
 ('AV-03','断货判定','断货SKU=应售SKU∧当月销量>0∧断货天数>0（断货天数以附件03门店每日库存巡检汇总为准）。断货SKU率=断货SKU数÷应售SKU数；断货天数合计=Σ断货SKU断货天数。注意：断货SKU可能在月末已补货恢复可售（如断货后补货到位），可售率与断货率是两个独立指标，不可互相替代'),
 ('AV-04','库存口径','可用库存=陈列库存+后仓库存−不良品（损坏/变形/临期待退）。在途库存、采购在途、门店调拨在途均不计入门店可用库存。盘点差异（账实不符）以盘点日实盘数为准，差异未复核的按实盘数计'),
 ('AV-05','临期与冻结规则','食品/消耗品类SKU效期剩余<6个月、洗护类SKU效期剩余<3个月的，门店不得上架销售，系统状态置"临期冻结"；冻结期间不计可售，恢复销售须商品中心书面放行'),
 ('AV-06','下架整改规则','抽检不合格、质量争议、合规待审的SKU状态置"下架整改"，整批下架待质检放行；下架整改期间不计可售，放行后次月恢复'),
 ('AV-07','补货SLA','断货SKU补货时限：国内店T+3个工作日（杭州仓直发）；北美店T+7个工作日（海外仓/FBA转运）。下架整改SKU以质检放行时限为准；临期冻结SKU退换货T+7个工作日内闭环，闭环后次月恢复销售'),
 ('AV-08','损失估算口径','断货损失估算=Σ(断货天数÷30×当月销量×SKU建议零售价USD×USD/CNY汇率7.10)。该估算为未实现零售额口径，不含平台扣点与履约成本，仅用于优先级排序'),
 ('AV-09','分级与报告','可售率分级：≥96%正常（绿）；90%（含）~96%关注（黄）；85%（含）~90%预警（橙）；<85%严重（红）。红色门店须在报告中给出3个工作日内整改清单；月度巡检报告须于次月3个工作日前提交区域运营复核，门店店长为第一责任人'),
]
r = put_table(ws, 4, ['规则编号','规则名称','规则内容'], rows, [10,16,120])
for row in ws.iter_rows(min_row=5, max_row=4+len(rows)):
    for c in row: c.alignment = WRAP
wb.save(f'{ATT}/附件04_门店商品可售率监控与补货规则.xlsx')

# ============ deliverable《门店商品可售率月度监控报告》 ============
wb = Workbook()

def level(rate):
    if rate >= 0.96: return '正常（绿）'
    if rate >= 0.90: return '关注（黄）'
    if rate >= 0.85: return '预警（橙）'
    return '严重（红）'

# Sheet1 总览
ws = wb.active; ws.title = '可售率总览'
ws.cell(1,1,'棉朵BloomBaby · 门店月度经营 —— 《门店商品可售率月度监控报告（2025-10）》').font = TITLE_FONT
ws.cell(2,1,'巡检基准日：2025-10-31｜口径：AV-01~AV-09｜数据来源：附件01应售清单/附件02盘点快照/附件03销售断货记录').font = NOTE_FONT
ws.append([]); ws.append(['一、门店可售率总览']); ws.cell(ws.max_row,1).font = Font(bold=True)
hdr = ['门店','应售SKU数','可售SKU数','可售率','分级(AV-09)','不可售SKU数','断货SKU数','断货率(÷应售)','断货天数合计','断货损失估算(CNY)']
put_table(ws, ws.max_row+1, hdr, [], [26,12,12,10,14,12,12,14,14,20])
start = ws.max_row+1
rows = []
for st in STORES:
    sc = st[0]; s = summary[sc]
    rows.append([s['name'], s['total'], s['sellable'], f"{s['rate']*100:.2f}%", level(s['rate']),
                 s['total']-s['sellable'], s['oos_sku'], f"{s['oos_sku']/s['total']*100:.2f}%",
                 s['oos_days'], s['loss_cny']])
# 合计
tot_t = sum(summary[st[0]]['total'] for st in STORES)
tot_s = sum(summary[st[0]]['sellable'] for st in STORES)
tot_o = sum(summary[st[0]]['oos_sku'] for st in STORES)
tot_d = sum(summary[st[0]]['oos_days'] for st in STORES)
tot_l = sum(summary[st[0]]['loss_cny'] for st in STORES)
rows.append(['全渠道合计', tot_t, tot_s, f"{tot_s/tot_t*100:.2f}%", '—',
             tot_t-tot_s, tot_o, f"{tot_o/tot_t*100:.2f}%", tot_d, round(tot_l,2)])
put_table(ws, start, hdr, rows, [26,12,12,10,14,12,12,14,14,20])
for i,r_ in enumerate(rows):
    rate = float(str(r_[3]).rstrip('%'))/100
    if i < len(rows)-1:
        fill = OK_FILL if rate>=0.96 else (YEL_FILL if rate>=0.90 else (WARN_FILL if rate>=0.85 else PatternFill('solid',fgColor='FFCDD2')))
        for c in ws[start+1+i]: c.fill = fill
    else:
        for c in ws[start+1+i]: c.font = Font(bold=True)
ws.append([])
for line in [
 f'· 全渠道合计：应售SKU {tot_t}个、可售{tot_s}个、可售率{tot_s/tot_t*100:.2f}%；断货SKU {tot_o}个、断货天数合计{tot_d}天、断货损失估算约{tot_l/10000:.1f}万元。',
 f'· 洛杉矶门店可售率{summary["LA"]["rate"]*100:.2f}%触发红色严重预警，为全渠道最低；不可售{summary["LA"]["total"]-summary["LA"]["sellable"]}个SKU中2个为断货（NB-DB01海运延误/CS-200大件转运）、1个下架整改（FM-02抽检）、1个断货未补（TK-100）。',
 f'· 成都体验店{summary["CD"]["rate"]*100:.2f}%为唯一正常级门店；上海{summary["SH"]["rate"]*100:.2f}%、西雅图{summary["SEA"]["rate"]*100:.2f}%关注；奥斯汀{summary["AUS"]["rate"]*100:.2f}%预警。',
 '· 断货与不可售高度重叠但不等同：成都TK-100断货2天、西雅图NB-Pull断货5天均于月中补货恢复可售；上海BB-1100清仓仍可售。',
]:
    ws.append([line])
for col,w in zip('ABCDEFGHIJ',[26,12,12,10,14,12,12,14,14,20]): ws.column_dimensions[col].width=w

# Sheet2 分品类
ws = wb.create_sheet('分品类可售率')
ws.cell(1,1,'分品类可售率矩阵（2025-10）').font = TITLE_FONT
ws.cell(2,1,'口径：同Sheet1，按门店品类分别计算可售率；—=该品类无应售SKU').font = NOTE_FONT
rows = []
for cat in CATS:
    row = [cat]
    for st in STORES:
        sc=st[0]; c=summary[sc]['cats'].get(cat)
        row.append(f"{c['sellable']}/{c['total']}={c['rate']*100:.1f}%" if c else '—')
    rows.append(row)
put_table(ws, 4, ['门店品类']+[s[1].split('（')[0] for s in STORES]+['全渠道'], rows,
          [12,16,16,16,16,16,16])
# 全渠道行
row=['全渠道合计']
for cat in CATS:
    tt=sum(summary[st[0]]['cats'].get(cat,{}).get('total',0) for st in STORES)
    ss=sum(summary[st[0]]['cats'].get(cat,{}).get('sellable',0) for st in STORES)
    row.append(f"{ss}/{tt}={ss/tt*100:.1f}%" if tt else '—')
row.append(f"{tot_s}/{tot_t}={tot_s/tot_t*100:.2f}%")
put_table(ws, ws.max_row+2, ['门店品类']+[s[1].split('（')[0] for s in STORES]+['全渠道'], [row],
          [12,16,16,16,16,16,16])
for c in ws[ws.max_row]: c.font=Font(bold=True)
ws.append([])
for line in [
 '· 出行类为不可售重灾区：LA店CS-200安全座椅断货8天+BB-1100低库存；SEA店CM-90床垫下架整改属家居类。',
 '· 耗材类整体健康，唯LA店NB-DB01断货12天为全渠道最长单SKU断货；SH店NB-DB02临期冻结。',
 '· 玩具类TK-Xmas圣诞积木在LA/SEA/AUS三店备货充足（清仓/在售），CD店TK-100断货2天已恢复。',
]: ws.append([line])

# Sheet3 不可售与断货清单
ws = wb.create_sheet('不可售断货清单')
ws.cell(1,1,'不可售SKU与断货SKU明细（2025-10）').font = TITLE_FONT
ws.cell(2,1,'不可售=可售率分母内未满足AV-01的SKU；断货=附件03断货天数>0的SKU；两表口径独立，交集SKU在备注中标注').font = NOTE_FONT
ws.append([]); ws.append(['一、不可售SKU清单（8个）']); ws.cell(ws.max_row,1).font=Font(bold=True)
rows=[]
for st in STORES:
    for u in summary[st[0]]['unsellable']:
        r=[u['store'] if 'store' in u else st[1], u['sku'], u['pname'], u['cat'], u['status'], u['avail'], u['note']]
        rows.append(r)
put_table(ws, ws.max_row+1, ['门店','SKU编码','商品名称','门店品类','SKU状态','可用库存(件)','原因与备注'],
          rows, [24,10,24,10,12,14,56])
ws.append([]); ws.append(['二、断货SKU清单（15个，按断货天数降序）']); ws.cell(ws.max_row,1).font=Font(bold=True)
rows=[]
for st in STORES:
    sc=st[0]
    for d in sorted(summary[sc]['loss_detail'], key=lambda x:-x['days']):
        s=next(x for x in sales_rows if x['store']==sc and x['sku']==d['sku'])
        # 找库存记录状态
        inv=next(r for r in records if r['store']==sc and r['sku']==d['sku'])
        tag='月末仍不可售' if not sellable(inv) else '月末已恢复可售'
        rows.append([st[1], d['sku'], s['pname'], s['cat'], d['days'], d['qty'], tag, inv['status'], s['note']])
put_table(ws, ws.max_row+1, ['门店','SKU编码','商品名称','门店品类','断货天数','10月销量(件)','月末状态','SKU状态','备注'],
          rows, [24,10,24,10,12,14,14,12,44])

# Sheet4 根因与补货建议
ws = wb.create_sheet('根因与补货建议')
ws.cell(1,1,'根因分析与补货/整改建议').font = TITLE_FONT
ws.cell(2,1,'根因分类：供应链缺货/大件转运/质量整改/临期冻结/盘点差异/需求波动').font = NOTE_FONT
ws.append([])
ROOT = {
 'LA': [
   ('供应链缺货','NB-DB01海运补货延误12天，为全渠道最长断货；建议升级供应链催货并评估美西仓安全库存下限',
    'T+7到仓（11-08）后48小时内上架验收，双11前必须恢复'),
   ('大件转运','CS-200安全座椅断货8天（FBA转运在途）；大件补货周期长，建议Q4安全座椅美西仓常备库存≥10件',
    '11-05到仓后优先陈列体验区'),
   ('质量整改','FM-02辅食机下架整改（包装印刷抽检）；放行前门店以SC-250吸管杯+PT-03水壶组合陈列替代',
    '质检放行后次月恢复可售（AV-06）'),
   ('断货未补','TK-100早教积木断货9天补货未到；建议并入11月补货计划并设置断货>7天自动升级预警',
    '11月第一周补货到位'),
 ],
 'SEA': [
   ('质量整改','CM-90护脊床垫下架整改（整批抽检），断货20天为全渠道最长整改断货；床垫为高客单品，缺货直接损失大件成交',
    '质检放行后次月恢复；放行前以BS-4P床品4件套替代推荐'),
   ('临期冻结','MP-60隔尿床笠效期<6个月冻结（AV-05），断货8天；建议门店临期预警提前60天启动退换',
    '退换货完成后恢复，或11月上旬新品批次替代'),
   ('断货补货','NB-Pull拉拉裤断货5天已补货；耗材类断货影响复购粘性，建议安全库存覆盖14天销量',
    '已恢复，纳入常规监控'),
 ],
 'AUS': [
   ('临期冻结','BS-300洗发沐浴效期<6个月冻结，断货10天；二类护肤品效期管理须前置',
    '退换货完成或11月新批次替代'),
   ('盘点差异','SW-60感统球盘点差异调整后断货3天；盘点差异须双人复核（AV-04）',
    '补货在途，11月上旬到位'),
   ('断货补货','BF-250奶瓶250ml断货6天；奶瓶属高频复购品，断货直接影响客单价',
    '补货在途'),
 ],
 'SH': [
   ('盘点差异','MP-60隔尿床笠月末盘点差异待复核（账面0/实盘待确认），断货6天；差异未闭环前按实盘0计',
    '3个工作日内完成复盘并提交差异说明'),
   ('临期冻结','NB-DB02夜用纸尿裤效期<6个月冻结，断货10天；纸尿裤为耗材复购核心，冻结影响夜间复购',
    '退换货或11月新批次替代'),
   ('大件调拨','BB-1000轻便婴儿车10月中调拨至CD店致断货3天；门店间调拨须提前3天报备',
    '补货在途'),
 ],
 'CD': [
   ('需求波动','FM-02辅食机开学季需求旺盛断货7天；开学季（2-3月）备货模型需上调，建议Q1前重测预测',
    '补货7天在途，恢复后跟踪转化'),
   ('断货恢复','TK-100早教积木断货2天后补货到位；短期断货未影响月末可售率',
    '常规监控'),
 ],
}
for st in STORES:
    sc=st[0]
    ws.append([f'【{st[1]}】']); ws.cell(ws.max_row,1).font=Font(bold=True)
    rows=[[cat, desc, act] for cat,desc,act in ROOT[sc]]
    put_table(ws, ws.max_row+1, ['根因分类','问题描述与证据','处置建议与时限'], rows, [14,80,50])
ws.append([])
ws.append(['补货SLA汇总（AV-07）：国内店断货SKU T+3个工作日补货（杭州仓直发）；北美店T+7个工作日（海外仓/FBA转运）；'
           '红色门店LA店整改清单须3个工作日内提交区域运营（AV-09）。'])
for col,w in zip('ABC',[14,80,50]): ws.column_dimensions[col].width=w
for row in ws.iter_rows():
    for c in row: c.alignment=WRAP

wb.save(f'{DEL}/门店商品可售率月度监控报告.xlsx')

# ============ derived.json ============
derived = dict(
    stores=[dict(code=s[0],name=s[1],region=s[2],ccy=s[3]) for s in STORES],
    fx=FX,
    cats=CATS,
    sku_count=len(SKUS),
    assort={'CN':27,'NA':23},
    summary={sc: dict(name=summary[sc]['name'], total=summary[sc]['total'],
                      sellable=summary[sc]['sellable'], rate=round(summary[sc]['rate'],6),
                      level=level(summary[sc]['rate']),
                      oos_sku=summary[sc]['oos_sku'], oos_days=summary[sc]['oos_days'],
                      loss_cny=summary[sc]['loss_cny'], loss_detail=summary[sc]['loss_detail'],
                      unsellable=summary[sc]['unsellable'],
                      cats={k:dict(total=v['total'],sellable=v['sellable'],rate=round(v['rate'],6)) for k,v in summary[sc]['cats'].items()})
             for sc in summary},
    total=dict(total=tot_t, sellable=tot_s, rate=round(tot_s/tot_t,6),
               oos_sku=tot_o, oos_days=tot_d, loss_cny=round(tot_l,2)),
)
json.dump(derived, open(f'{TMP}/derived.json','w'), ensure_ascii=False, indent=1)

# ============ 校验打印 ============
print('=== 可售率总览 ===')
for st in STORES:
    sc=st[0]; s=summary[sc]
    print(f"{s['name']}: 应售{s['total']} 可售{s['sellable']} 可售率{s['rate']*100:.2f}% {level(s['rate'])} | "
          f"断货SKU{s['oos_sku']} 断货{s['oos_days']}天 损失¥{s['loss_cny']:,.0f}")
print('合计:', derived['total'])
print('断货明细:')
for st in STORES:
    sc=st[0]
    for d in summary[sc]['loss_detail']:
        print(' ', st[1], d)
print('saved derived.json')
