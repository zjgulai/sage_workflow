#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057150800580403 · 供应商寻源工作流/检索候选供应商
场景：棉朵BloomBaby 美国对华关税升级，启动核心大件海外第二供应源专项，
检索越南/印度/墨西哥产地OEM供应商，基准日2025-11-01。
对象：BB-1000轻便婴儿车（月均800台）、CM-90护脊床垫（月均600张）。
规则：硬性门槛SR-01~09（品类/产地/贴牌/认证/MOQ/交期/可承接产能/负荷/价格）
     + 加权评分S1~S5（价格landed 25/交期15/产能20/资质15/合作15）。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 需求单（附件01 数据源） ============
# origins: country -> (tariff_US, freight_$/CBM)
ORIGINS = {
 '越南': ('VN', 0.20, 92.0),
 '印度': ('IN', 0.25, 96.0),
 '墨西哥': ('MX', 0.00, 45.0),   # USMCA原产地关税0
 '中国': ('CN', 0.32, 88.0),     # 基准/落选对照
 '泰国': ('TH', 0.20, 94.0),     # 非本专项允许产地
}
ALLOWED = {'越南', '印度', '墨西哥'}
US_FREIGHT_BASE = 88.0  # 统一海运到美西参照（各产地运费见ORIGINS）

SKUS = {
 'BB': dict(code='BB-1000', name='轻便婴儿车', unit='台', monthly=800, po_qty=6000,
            moq_max=6000, lead_max=50, cn_fob=86.0, price_ratio=1.08,
            tags={'婴儿车', '童车', '出行童车'},
            certs={'CPC', 'F833', 'EN1888', 'CFR-1225', 'CFR-1226', 'EN14988'},
            cap_need=1200),   # 可承接产能≥月均×1.5
 'CM': dict(code='CM-90', name='护脊婴儿床垫90×190', unit='张', monthly=600, po_qty=5000,
            moq_max=5000, lead_max=50, cn_fob=38.0, price_ratio=1.08,
            tags={'床垫', '床品', '家居寝具', '寝具'},
            certs={'CPC', 'CFR-1632', 'CFR-1633', 'EN16890'},
            cap_need=900),
}
CERT_VALID_MIN = '2026-06-30'
LOAD_MAX = 0.80

# ============ 供应商名录（附件02 数据源，%d家） ============
# 字段: code,name,city,country,tags,oem,certs,valid,cap,booked,moq,lead,qlo,qhi,rating,status,quals,carton(L,W,H,件/箱),risk,note
S = []
def sup(code, name, city, country, tags, oem, certs, valid, cap, booked, moq, lead, qlo, qhi,
        rating, status, quals, carton, risk, note=''):
    S.append(dict(code=code, name=name, city=city, country=country, tags=tags, oem=oem, certs=certs,
                  valid=valid, cap=cap, booked=booked, moq=moq, lead=lead, qlo=qlo, qhi=qhi,
                  rating=rating, status=status, quals=quals, carton=carton, risk=risk, note=note))

BB6 = ['CPC', 'F833', 'EN1888', 'CFR-1225', 'CFR-1226', 'EN14988']
CM4 = ['CPC', 'CFR-1632', 'CFR-1633', 'EN16890']
# ---- BB-1000 池 ----
sup('SUP-BB01','永丰童车','胡志明市','越南',['婴儿车'],True,BB6,'2027-03-31',
    1500,200,800,45,78,88,'B','未合作',['ISO9001','IATF16949','BSCI'],(85,60,45,1),'通过','出口型童车厂，已通过品牌工厂审核')
sup('SUP-BB02','安南婴童','河内','越南',['婴儿车'],True,['CPC','F833','EN1888','CFR-1225','CFR-1226'],'2027-01-31',
    1800,300,1000,44,80,90,'A','未合作',['ISO9001','IATF16949','BSCI'],(85,60,45,1),'通过','缺EN14988儿童约束认证')
sup('SUP-BB03','顺化童车','岘港','越南',['婴儿车'],True,BB6,'2027-05-31',
    1100,600,500,50,80,92,'C','未合作',['ISO9001'],(85,60,45,1),'通过','可承接产能不足')
sup('SUP-BB04','富安童车','越南','越南',['婴儿车'],True,BB6,'2027-02-28',
    1400,100,600,38,90,104,'B','未合作',['ISO9001','BSCI'],(85,60,45,1),'通过','报价偏高超价格容忍')
sup('SUP-IN01','恒信童车','新德里','印度',['婴儿车'],True,BB6,'2027-04-30',
    2000,300,1200,48,85,98,'B','未合作',['ISO9001','BSCI'],(90,60,45,1),'通过','BSCI复审C级待改进')
sup('SUP-IN02','泰姬童车','钦奈','印度',['童车'],True,BB6,'2027-06-30',
    1600,200,2500,42,82,94,'A','未合作',['ISO9001','IATF16949'],(85,60,45,1),'通过','产能弹性好')
sup('SUP-IN03','浦那童车','浦那','印度',['婴儿车'],True,BB6,'2027-03-31',
    2200,400,1500,55,84,96,'B','未合作',['ISO9001','BSCI'],(85,60,45,1),'通过','交期55天超上限')
sup('SUP-MX01','蒙特雷婴童','蒙特雷','墨西哥',['婴儿车'],True,BB6,'2027-05-31',
    1400,200,600,30,88,96,'B','未合作',['ISO9001','IATF16949'],(90,60,45,1),'通过','USMCA原产地，关税0%')
sup('SUP-MX02','瓜达拉哈拉童车','瓜达拉哈拉','墨西哥',['童车'],True,['CPC','F833','EN1888','CFR-1225','EN14988'],'2027-02-28',
    1500,250,800,36,86,98,'A','未合作',['ISO9001','IATF16949','SMETA'],(85,60,45,1),'通过','缺CFR-1226')
sup('SUP-MX03','莱昂童车','莱昂','墨西哥',['婴儿车'],False,BB6,'2027-04-30',
    1600,200,700,34,85,95,'B','未合作',['ISO9001'],(85,60,45,1),'通过','仅ODM不支持贴牌')
sup('SUP-TH01','曼谷童车','曼谷','泰国',['婴儿车'],True,BB6,'2027-03-31',
    1500,300,800,40,82,92,'B','未合作',['ISO9001','BSCI'],(85,60,45,1),'通过','泰国产地不在本专项范围')
sup('SUP-TH02','罗勇童车','罗勇','泰国',['童车'],True,BB6,'2027-05-31',
    1300,250,700,42,84,94,'C','未合作',['ISO9001'],(85,60,45,1),'通过','泰国产地不在本专项范围')
sup('SUP-CN01','现有婴儿车供应商','宁波','中国',['婴儿车'],True,BB6,'2027-12-31',
    5000,2000,3000,35,82,90,'A','现有合作',['ISO9001','IATF16949','BSCI'],(85,60,45,1),'通过','现有主供，产能受限是启动本专项原因')
sup('SUP-ODM1','越南ODM童车厂','胡志明市','越南',['婴儿车'],False,BB6,'2027-03-31',
    2000,300,1000,40,80,90,'B','未合作',['ISO9001','BSCI'],(85,60,45,1),'通过','仅ODM模式不贴牌')
sup('SUP-VN05','芹苴童车','芹苴','越南',['婴儿车'],True,BB6,'2027-04-30',
    3000,200,8000,40,80,90,'B','未合作',['ISO9001','BSCI'],(85,60,45,1),'通过','MOQ8000超首批量6000')
sup('SUP-IN04','海得拉巴德童车','海得拉巴德','印度',['童车'],True,BB6,'2027-05-31',
    7000,5800,3000,45,82,92,'B','未合作',['ISO9001','BSCI'],(85,60,45,1),'通过','大厂在手占用率82.9%超80%')
# ---- CM-90 池 ----
sup('SUP-CM01','永新寝具','胡志明市','越南',['床垫'],True,CM4,'2027-04-30',
    1200,300,1000,40,33,39,'B','未合作',['ISO9001','BSCI'],(75,60,40,1),'通过','床垫出口型厂')
sup('SUP-CM02','安南床品','河内','越南',['床品'],True,['CPC','CFR-1632','CFR-1633'],'2027-02-28',
    1100,200,800,38,34,41,'A','未合作',['ISO9001','IATF16949'],(75,60,40,1),'通过','缺EN16890')
sup('SUP-CM03','富安寝具','岘港','越南',['寝具'],True,CM4,'2027-03-31',
    800,100,600,36,32,38,'C','未合作',['ISO9001'],(75,60,40,1),'通过','可承接产能不足')
sup('SUP-ICM01','恒信寝具','新德里','印度',['床垫'],True,CM4,'2027-05-31',
    1400,200,1500,46,35,42,'B','未合作',['ISO9001'],(80,60,40,1),'通过','产能弹性好')
sup('SUP-ICM02','钦奈床品','钦奈','印度',['床品'],True,['CPC','CFR-1632','EN16890'],'2027-01-31',
    1300,200,900,44,36,43,'B','未合作',['ISO9001','BSCI'],(75,60,40,1),'通过','缺CFR-1633阻燃认证')
sup('SUP-ICM03','浦那床垫','浦那','印度',['床垫'],True,CM4,'2027-04-30',
    1100,150,1000,44,40,46,'B','未合作',['ISO9001','BSCI'],(75,60,40,1),'通过','报价超价格容忍')
sup('SUP-MC01','蒙特雷寝具','蒙特雷','墨西哥',['床垫'],True,CM4,'2027-06-30',
    1300,200,800,28,36,44,'A','未合作',['ISO9001','IATF16949','BSCI'],(75,60,40,1),'通过','USMCA原产地')
sup('SUP-MC02','瓜达拉哈拉床品','瓜达拉哈拉','墨西哥',['床品'],True,CM4,'2027-03-31',
    950,500,700,35,34,40,'B','未合作',['ISO9001','BSCI'],(75,55,40,1),'通过','可承接产能不足')
sup('SUP-CN02','现有床垫供应商','南通','中国',['床垫'],True,CM4,'2027-12-31',
    6000,2500,4000,32,36,40,'A','现有合作',['ISO9001','ISO13485','BSCI'],(75,60,40,1),'通过','现有主供')
sup('SUP-ICM04','钦奈寝具二厂','钦奈','印度',['床品'],True,CM4,'2027-04-30',
    2000,200,8000,40,35,42,'B','未合作',['ISO9001','BSCI'],(75,60,40,1),'通过','MOQ8000超首批量5000')
sup('SUP-MC03','蒙特雷寝具二厂','蒙特雷','墨西哥',['寝具'],True,CM4,'2027-05-31',
    2000,300,800,55,34,40,'B','未合作',['ISO9001','BSCI'],(75,60,40,1),'通过','交期55天超上限50天')
sup('SUP-CM04','河内寝具大厂','河内','越南',['寝具'],True,CM4,'2027-03-31',
    8000,6800,1000,40,32,38,'B','未合作',['ISO9001','BSCI'],(75,60,40,1),'通过','大厂在手占用率85%超80%')
# ---- 其他品类（对照组） ----
sup('SUP-D01','越南纸尿裤厂','胡志明市','越南',['纸尿裤'],True,['CPC','EN1400','TISI','CR','SNI'],
    '2027-06-30',50000,30000,10000,25,2.8,3.6,'A','现有合作',['ISO9001','ISO13485','BSCI'],(60,40,30,12),'通过','现有合作SKU：NB-DB01')
sup('SUP-D02','印度玩具厂','新德里','印度',['益智玩具'],True,['CPC','EN71','ASTM','TISI','CR','SNI'],
    '2027-05-31',15000,7000,4000,35,5.5,7.5,'A','已合作',['ISO9001','IATF16949','BSCI'],(50,40,35,6),'通过','现有合作SKU：TK-100')
sup('SUP-D03','墨西哥服饰厂','蒙特雷','墨西哥',['服饰'],True,['CPC','OEKO','REACH','TISI','CR','SNI'],
    '2027-04-30',20000,9000,5000,30,4.5,6.5,'B','已合作',['ISO9001','BSCI'],(55,45,32,8),'通过','现有合作SKU：CM-Winter')
sup('SUP-D04','越南奶瓶厂','河内','越南',['奶瓶'],True,['CPC','EN14350','LFGB','FDA','TISI','CR','SNI'],
    '2027-07-31',12000,6000,3000,30,2.0,2.8,'A','现有合作',['ISO9001','ISO13485'],(30,25,20,12),'通过','现有合作SKU：BF-150')
sup('SUP-D05','印度辅食电器厂','钦奈','印度',['辅食电器'],True,['CPC','CE','FCC','UN38.3','RoHS','TISI','CR','SNI'],
    '2027-08-31',6000,2500,2000,38,18.0,24.0,'B','已合作',['ISO9001','ISO13485'],(40,35,30,4),'通过','现有合作SKU：FM-02')
sup('SUP-D06','墨西哥安全座椅厂','莱昂','墨西哥',['安全座椅'],True,['CPC','F833','EN1888','CFR-1225','CFR-1226','EN14988'],
    '2027-09-30',4000,1800,1500,40,52.0,65.0,'A','已合作',['ISO9001','IATF16949','BSCI'],(70,55,45,1),'通过','现有合作SKU：CS-200')
sup('SUP-D07','越南童车配件厂','胡志明市','越南',['童车配件'],True,['CPC','EN71','TISI','CR','SNI'],
    '2027-05-31',8000,3000,2500,32,12.0,18.0,'B','未合作',['ISO9001'],(40,35,28,4),'通过','只产配件不产整车')
sup('SUP-D08','越南睡袋厂','岘港','越南',['睡袋'],True,['CPC','EN71','TISI','CR','SNI'],
    '2027-03-31',7000,2800,2000,32,6.0,8.0,'B','未合作',['ISO9001','BSCI'],(50,40,30,4),'通过','季节性品类')
sup('SUP-D09','印度背带厂','新德里','印度',['背带'],True,['CPC','EN71','TISI','CR','SNI'],
    '2027-06-30',5000,1500,1500,30,7.5,10.0,'A','已合作',['ISO9001','BSCI'],(45,38,30,2),'通过','现有合作SKU：HT-01')
sup('SUP-D10','墨西哥床围厂','瓜达拉哈拉','墨西哥',['床围'],True,['CPC','EN71','TISI','CR','SNI'],
    '2027-04-30',6000,2500,2000,30,10.0,14.0,'B','未合作',['ISO9001'],(60,50,38,2),'通过','床品配件非床垫')

# ============ 评分规则 ============
QUAL_SCORE = {'ISO9001': 30, 'IATF16949': 30, 'ISO13485': 30, 'BSCI': 20, 'SMETA': 20}
RATING_SCORE = {'A': 60, 'B': 40, 'C': 20}
STATUS_SCORE = {'现有合作': 30, '已合作': 20, '未合作': 0}
WEIGHTS = {'P': 0.25, 'L': 0.15, 'C': 0.20, 'Q': 0.15, 'H': 0.15}

def cbm(s):
    L, W, H, n = s['carton']
    return (L * W * H / 1e6) / n

def landed_us(s, sku_key):
    """美国站landed估算：FOB中值+产地海运+产地关税（计税价=FOB+运费）"""
    sku = SKUS[sku_key]
    _, tariff, freight = ORIGINS[s['country']]
    fob = (s['qlo'] + s['qhi']) / 2
    fr = cbm(s) * freight
    duty = (fob + fr) * tariff
    return fob + fr + duty

def baseline_landed(sku_key):
    """现有中国供应商landed_US基准"""
    for s in S:
        if s['status'] == '现有合作' and sku_key in ('BB' if '婴儿车' in s['tags'] else 'CM'):
            return landed_us(s, sku_key)
    return None

def eval_supplier(s, sku_key):
    sku = SKUS[sku_key]
    fails = []
    # SR-01 品类
    if not (set(s['tags']) & sku['tags']):
        fails.append(('SR-01', '品类不匹配：标签%s不在%s可承接范围%s' % ('/'.join(s['tags']), sku['code'], '/'.join(sorted(sku['tags'])))))
    # SR-02 产地
    if s['country'] not in ALLOWED:
        fails.append(('SR-02', '产地不符：%s（本专项限定越南/印度/墨西哥）' % s['country']))
    # SR-03 贴牌
    if not s['oem']:
        fails.append(('SR-03', '不支持贴牌OEM'))
    # SR-04 认证
    missing = sku['certs'] - set(s['certs'])
    if missing:
        fails.append(('SR-04', '认证缺失：%s' % '/'.join(sorted(missing))))
    if s['valid'] < CERT_VALID_MIN:
        fails.append(('SR-04', '证书有效期至%s早于%s' % (s['valid'], CERT_VALID_MIN)))
    # SR-05 MOQ
    if s['moq'] > sku['moq_max']:
        fails.append(('SR-05', 'MOQ %d件超首批量 %d件' % (s['moq'], sku['po_qty'])))
    # SR-06 交期
    if s['lead'] > sku['lead_max']:
        fails.append(('SR-06', '交期%d天超上限%d天' % (s['lead'], sku['lead_max'])))
    # SR-07 可承接产能
    avail = s['cap'] - s['booked']
    if avail < sku['cap_need']:
        fails.append(('SR-07', '可承接产能%d件/月<月均%d×1.5=%d件/月' % (avail, sku['monthly'], sku['cap_need'])))
    # SR-08 负荷
    load = s['booked'] / s['cap']
    if load > LOAD_MAX:
        fails.append(('SR-08', '在手占用率%.1f%%>80%%' % (load * 100)))
    # SR-09 价格
    mid = (s['qlo'] + s['qhi']) / 2
    limit = sku['cn_fob'] * sku['price_ratio']
    if mid > limit:
        fails.append(('SR-09', '报价中值$%.2f超中国FOB$%.0f×1.08=$%.2f' % (mid, sku['cn_fob'], limit)))
    s['avail'] = avail; s['load_rate'] = load; s['qmid'] = mid
    s['landed'] = landed_us(s, sku_key)
    first = fails[0][0] if fails else None
    return (not fails), first, fails

def s_price_ratio(s, sku_key):
    base = baseline_landed(sku_key)
    return s['landed'] / base if base else 1.0

def s_price(s, sku_key):
    r = s_price_ratio(s, sku_key)
    if r <= 0.92: return 100
    if r <= 0.97: return 85
    if r <= 1.02: return 70
    if r <= 1.08: return 55
    return 30

def s_lead(lead):
    if lead <= 30: return 100
    if lead <= 40: return 85
    return 70

def s_cap(s, sku_key):
    sku = SKUS[sku_key]
    r = s['avail'] / sku['monthly']
    if r >= 2.0: return 100
    if r >= 1.5: return 85
    if r >= 1.2: return 70
    if r >= 1.0: return 40
    return 10

def s_qual(s):
    return min(100, sum(QUAL_SCORE.get(q, 0) for q in s['quals']))

def s_hist(s):
    return min(100, RATING_SCORE[s['rating']] + STATUS_SCORE[s['status']])

RESULTS = {}
for sk in ['BB', 'CM']:
    rows = []
    for s in S:
        passed, first, fails = eval_supplier(s, sk)
        rows.append(dict(s=s, passed=passed, first=first, fails=fails))
    cands = []
    for r in rows:
        if r['passed']:
            s = r['s']
            subs = dict(P=s_price(s, sk), L=s_lead(s['lead']), C=s_cap(s, sk),
                        Q=s_qual(s), H=s_hist(s))
            total = round(WEIGHTS['P']*subs['P'] + WEIGHTS['L']*subs['L'] + WEIGHTS['C']*subs['C']
                          + WEIGHTS['Q']*subs['Q'] + WEIGHTS['H']*subs['H'], 1)
            cands.append(dict(s=s, subs=subs, total=total))
    cands.sort(key=lambda r: -r['total'])
    for i, r in enumerate(cands):
        r['rank'] = i + 1
        r['rec'] = '主推' if i == 0 else ('备选' if i <= 2 else '观察')
    RESULTS[sk] = dict(rows=rows, cands=cands)

# ============ xlsx 样式 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13); NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = TITLE_FONT; r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = NOTE_FONT; r += 1
        r += 1
    for j, h in enumerate(headers, 1):
        c = ws.cell(r, j, h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    r += 1
    for row in rows_data:
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v); c.border = THIN; c.alignment = WRAP
            if isinstance(v, float): c.number_format = '#,##0.00'
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(4, 1)

SKU_CN = {'BB': '轻便婴儿车BB-1000', 'CM': '护脊床垫CM-90'}

# ---------- 附件01 需求单 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '寻源需求单'
hdr = ['需求编号', 'SKU', '品类', '月均需求(件/月)', '首批采购量(件)', 'MOQ上限(件)', '目标交期(天)',
       '可承接产能要求', '现有中国FOB(USD)', '报价中值上限(USD)', '必需认证', '目标市场']
data = []
for sk in ['BB', 'CM']:
    k = SKUS[sk]
    data.append(['OS-'+sk, k['code'], k['name'], k['monthly'], k['po_qty'], k['moq_max'], k['lead_max'],
                 '可承接产能≥月均%d×1.5=%d件/月' % (k['monthly'], k['cap_need']),
                 '%.0f' % k['cn_fob'], '%.2f（中国FOB×1.08）' % (k['cn_fob']*k['price_ratio']),
                 '/'.join(sorted(k['certs'])), '美国站为主（US70%/EU20%/MX10%）'])
style_sheet(ws, hdr, data, [9, 11, 20, 14, 14, 12, 12, 26, 14, 20, 50, 24],
 '棉朵BloomBaby · 海外第二供应源专项（关税对冲）· 附件01 寻源需求单（基准日2025-11-01）',
 notes=['口径说明：①月均需求为品牌全渠道月均预测；②可承接产能=设计月产能-在手订单占用；③报价中值上限=现有中国供应商FOB×1.08（价格容忍线）；④必需认证为US/EU目标市场法规要求全集；⑤本专项限定产地=越南/印度/墨西哥，须支持贴牌OEM。'])
wb.save(os.path.join(ATT, '附件01_海外第二供应源寻源需求单.xlsx'))

# ---------- 附件02 供应商名录库 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '供应商名录'
hdr = ['供应商编码', '供应商名称', '城市', '国家', '主营类目标签', '贴牌OEM', '产品认证', '证书有效期至',
       '设计月产能(件)', '在手订单占用(件/月)', 'MOQ(件)', '标准交期(天)', 'FOB报价区间(USD/件)',
       '质量评级', '合作状态', '体系资质', '包装规格(箱规cm/件每箱)', '备注']
data = []
for s in S:
    L, W, H, n = s['carton']
    data.append([s['code'], s['name'], s['city'], s['country'], '/'.join(s['tags']),
                 '是' if s['oem'] else '否', '/'.join(s['certs']), s['valid'],
                 s['cap'], s['booked'], s['moq'], s['lead'], '%.1f~%.1f' % (s['qlo'], s['qhi']),
                 s['rating'], s['status'], '/'.join(s['quals']), '%d×%d×%d/%d件' % (L, W, H, n), s['note']])
style_sheet(ws, hdr, data, [11, 18, 10, 8, 18, 9, 40, 12, 13, 17, 9, 11, 15, 9, 9, 28, 18, 30],
 '棉朵BloomBaby · 海外第二供应源专项 · 附件02 供应商名录库（%d家，基准日2025-11-01）' % len(S),
 notes=['口径说明：①主营类目标签同一供应商可多个；②贴牌OEM=是否支持我方品牌贴牌生产（否=仅ODM/OBM）；③在手订单占用=其他客户订单折合月均产能占用，可承接产能=设计产能-在手占用；④包装规格用于landed cost体积换算；⑤现有中国供应商（SUP-CN01/SUP-CN02）为基准对照，产地不符本专项要求。'])
wb.save(os.path.join(ATT, '附件02_供应商名录库.xlsx'))

# ---------- 附件03 筛选与评分规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '筛选规则'
hdr = ['规则编号', '门槛/规则', '判定条件', '归因说明']
rules = [
 ['SR-01', '品类匹配', '主营类目标签与需求SKU可承接标签集合有交集（映射见下表）', '不满足→品类不匹配'],
 ['SR-02', '产地要求', '国家∈{越南,印度,墨西哥}（本专项限定；中国/泰国不符）', '不满足→产地不符'],
 ['SR-03', '贴牌能力', '支持贴牌OEM（名录"贴牌OEM"=是）', '不满足→不支持贴牌'],
 ['SR-04', '认证覆盖', '产品认证覆盖附件01必需全集，且证书有效期至≥2026-06-30', '缺认证或有效期不足→认证落选'],
 ['SR-05', 'MOQ上限', 'MOQ≤需求单首批采购量', '不满足→MOQ落选'],
 ['SR-06', '交期上限', '标准交期≤50天', '不满足→交期落选'],
 ['SR-07', '产能下限', '可承接产能=设计产能-在手占用≥月均需求×1.5（BB≥1,200/CM≥900件/月）', '不满足→产能落选'],
 ['SR-08', '履约负荷', '在手订单占用÷设计产能≤80%', '不满足→负荷落选'],
 ['SR-09', '价格上限', '报价中值≤现有中国FOB×1.08（BB≤$92.88/CM≤$41.04）', '不满足→价格落选'],
]
style_sheet(ws, hdr, rules, [10, 16, 64, 24],
 '棉朵BloomBaby · 海外第二供应源专项 · 附件03 候选筛选规则（SR-01~09）',
 notes=['判定顺序：按SR-01→SR-09顺序过闸，命中首个未通过门槛即归因并停止；全部通过进入评分。落选归因按此口径，分母=%d家。' % len(S)])
ws2 = wb.create_sheet('品类标签映射')
hdr2 = ['需求SKU', '可承接供应商标签', '说明']
map_rows = [
 ['BB-1000 轻便婴儿车', '婴儿车、童车、出行童车', '整车OEM；童车配件、安全座椅不在承接范围'],
 ['CM-90 护脊床垫', '床垫、床品、家居寝具、寝具', '床垫/寝具类；床围等配件不在承接范围'],
]
style_sheet(ws2, hdr2, map_rows, [24, 40, 50],
 '棉朵BloomBaby · 品类标签映射表（SR-01依据）')
ws3 = wb.create_sheet('评分规则')
hdr3 = ['维度', '权重', '计分规则']
score_rows = [
 ['S1 价格竞争力', '25%', '按美国站landed_US估算÷现有中国供应商landed_US基准：≤0.92→100；≤0.97→85；≤1.02→70；≤1.08→55；>1.08→30。landed_US=FOB中值+CBM×产地运费+(FOB+运费)×产地关税率'],
 ['S2 交期', '15%', '标准交期：≤30天→100；≤40天→85；≤50天→70（门槛SR-06已保证≤50）'],
 ['S3 产能弹性', '20%', '可承接产能÷月均需求：≥2.0→100；≥1.5→85；≥1.2→70；≥1.0→40；<1.0→10'],
 ['S4 体系资质', '15%', 'ISO9001=30、IATF16949=30、ISO13485=30、BSCI或SMETA取高=20，合计封顶100'],
 ['S5 合作与评级', '15%', '质量评级分(A=60/B=40/C=20)+合作状态分(现有合作=30/已合作=20/未合作=0)，合计封顶100'],
 ['加权总分', '100%', '总分=0.25×S1+0.15×S2+0.20×S3+0.15×S4+0.15×S5，保留1位小数'],
 ['推荐等级', '—', '按总分降序：第1名=主推，第2~3名=备选，第4名及以后=观察'],
]
style_sheet(ws3, hdr3, score_rows, [16, 8, 100],
 '棉朵BloomBaby · 候选评分规则（S1~S5）',
 notes=['说明：仅全部通过SR-01~09门槛的供应商进入评分；同一供应商可在两个SKU中独立评分。'])
wb.save(os.path.join(ATT, '附件03_候选筛选与评分规则.xlsx'))

# ---------- 附件04 认证与关税物流费率 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '认证与关税费率'
hdr = ['需求SKU', '美国(US)', '欧盟(EU)', '墨西哥(MX)', '必需认证全集']
cert_cn = {'CPC':'CPC','F833':'ASTM F833','EN1888':'EN1888','CFR-1225':'16CFR1225','CFR-1226':'16CFR1226',
           'EN14988':'EN14988','CFR-1632':'16CFR1632','CFR-1633':'16CFR1633','EN16890':'EN16890'}
data = [
 ['BB-1000 轻便婴儿车', 'CPC+F833+CFR-1225+CFR-1226', 'EN1888+EN14988', 'CPC+F833', '/'.join(sorted(SKUS['BB']['certs']))],
 ['CM-90 护脊床垫', 'CPC+CFR-1632+CFR-1633', 'EN16890', 'CPC', '/'.join(sorted(SKUS['CM']['certs']))],
]
style_sheet(ws, hdr, data, [20, 34, 22, 16, 52],
 '棉朵BloomBaby · 海外第二供应源专项 · 附件04 目标市场认证与关税费率（2025-10口径）',
 notes=['口径说明：①美国CPC=消费品安全改进法案证书；ASTM F833=婴儿车安全标准；16CFR1225/1226=美国婴儿车/约束系统法规；EN1888=欧盟婴儿车；EN14988=欧盟儿童约束；16CFR1632/1633=美国床垫阻燃法规；EN16890=欧盟床垫；②必需认证全集=US/EU/MX三市场要求并集（SR-04依据）。'])
ws2 = wb.create_sheet('产地关税与物流')
hdr2 = ['产地', '对美关税率', '海运费率(USD/CBM)', '备注']
origin_rows = [
 ['中国（基准）', '32.0%', '88', '现有供应链，301+对等关税叠加后综合税率（2025-10询价口径）'],
 ['越南', '20.0%', '92', '东南亚产地，关税低于中国但高于墨西哥'],
 ['印度', '25.0%', '96', '南亚产地，运费最高'],
 ['墨西哥', '0.0%', '45', 'USMCA原产地证→对美关税0%，近岸物流成本最低'],
 ['泰国（非本专项）', '20.0%', '94', '仅作参考，产地不符SR-02'],
]
style_sheet(ws2, hdr2, origin_rows, [16, 12, 18, 60],
 '棉朵BloomBaby · 产地关税与物流费率（美国站口径，2025-10询价）',
 notes=['口径说明：①landed_US估算=FOB中值+CBM/件×产地运费+(FOB+运费)×产地关税率；②CBM/件=(箱长×箱宽×箱高cm÷1e6)÷件/箱；③墨西哥USMCA须提供原产地证书，未获证按最惠国税率10%计；④费率为基准日2025-11-01前最近有效报价。'])
wb.save(os.path.join(ATT, '附件04_认证与关税物流费率.xlsx'))

# ---------- 附件05 风险筛查与黑名单 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '风险筛查'
hdr = ['供应商编码', '供应商名称', '国家', '制裁/合规筛查', '劳动合规', '知识产权风险', '环保合规', '黑名单/备注']
data = []
for s in S:
    # 默认通过；个别标记
    flags = {'SUP-IN01': ('通过', 'BSCI复审C级（2025-10，改进项：加班管理/消防）', '低', '通过', '—'),
             'SUP-MX03': ('通过', '通过', '中（ODM模式有贴牌限制）', '通过', '—'),
             'SUP-ODM1': ('通过', '通过', '高（ODM模式可能带走设计稿）', '通过', '—'),
             'SUP-BB03': ('通过', '通过', '低', '通过', '—'),
             'SUP-CN01': ('通过', '通过', '低', '通过', '现有主供，产能受限'),
             'SUP-CN02': ('通过', '通过', '低', '通过', '现有主供')}.get(s['code'], ('通过', '通过', '低', '通过', '—'))
    data.append([s['code'], s['name'], s['country']] + list(flags))
style_sheet(ws, hdr, data, [11, 18, 8, 18, 40, 24, 12, 26],
 '棉朵BloomBaby · 海外第二供应源专项 · 附件05 供应商风险筛查与黑名单（基准日2025-11-01）',
 notes=['口径说明：①风险筛查覆盖制裁名单/出口管制/劳动合规(BSCI等)/知识产权/环保五维；②标记"中/高"风险不直接淘汰但须在评估报告中提示；③黑名单=因质量/合规事故被清退，本名录暂无新增黑名单记录；④筛查结果为采购决策参考，最终以签约前复审为准。'])
wb.save(os.path.join(ATT, '附件05_风险筛查与黑名单.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
# Sheet1 检索结论总表
ws = wb.active; ws.title = '检索结论总表'
hdr = ['需求SKU', '供应商总数(分母)', '品类匹配', '通过全部门槛', '主推', '备选', '落选合计']
data = []
for sk in ['BB', 'CM']:
    res = RESULTS[sk]; rows = res['rows']; cands = res['cands']
    matched = sum(1 for r in rows if not any(f[0] == 'SR-01' for f in r['fails']))
    main = cands[0]['s']['name'] if cands else '—'
    alt = '、'.join(r['s']['name'] for r in cands[1:3]) if len(cands) > 1 else '—'
    data.append([SKU_CN[sk], len(S), matched, len(cands), main, alt, len(S) - len(cands)])
style_sheet(ws, hdr, data, [20, 14, 10, 12, 18, 36, 10],
 '棉朵BloomBaby · 海外第二供应源专项 · 检索结论总表（基准日2025-11-01）',
 notes=['口径说明：①分母=附件02名录库全部%d家；②品类匹配=SR-01通过家数；③通过全部门槛=SR-01~09全部通过进入评分家数；④主推/备选按加权总分降序。' % len(S)])
# Sheet2 候选评分明细
ws2 = wb.create_sheet('候选评分明细')
hdr2 = ['需求SKU', '排名', '推荐等级', '供应商编码', '供应商名称', '产地', 'S1价格', 'S2交期', 'S3产能', 'S4资质', 'S5合作', '加权总分',
        'FOB中值(USD)', 'landed_US(USD)', 'landed比基准', '可承接产能(件/月)']
data2 = []
for sk in ['BB', 'CM']:
    base = baseline_landed(sk)
    for r in RESULTS[sk]['cands']:
        s = r['s']
        data2.append([SKU_CN[sk], r['rank'], r['rec'], s['code'], s['name'], s['country'],
                      r['subs']['P'], r['subs']['L'], r['subs']['C'], r['subs']['Q'], r['subs']['H'],
                      r['total'], '%.2f' % s['qmid'], '%.2f' % s['landed'], '%.3f' % (s['landed']/base), s['avail']])
style_sheet(ws2, hdr2, data2, [18, 6, 9, 11, 16, 8, 8, 8, 8, 8, 8, 10, 12, 13, 12, 15],
 '棉朵BloomBaby · 候选评分明细（仅通过全部门槛者）',
 notes=['口径说明：S1价格按landed_US÷中国基准landed_US分档；landed_US=FOB+CBM×产地运费+(FOB+运费)×产地关税率；基准=现有中国供应商同SKU landed_US。'])
# Sheet3 落选归因统计
ws3 = wb.create_sheet('落选归因统计')
GATES = ['SR-01', 'SR-02', 'SR-03', 'SR-04', 'SR-05', 'SR-06', 'SR-07', 'SR-08', 'SR-09']
hdr3 = ['需求SKU'] + ['品类不匹配', '产地不符', '不贴牌', '认证缺失', 'MOQ超限', '交期超限', '产能不足', '负荷超80%', '价格超限', '通过门槛', '合计']
data3 = []
for sk in ['BB', 'CM']:
    rows = RESULTS[sk]['rows']
    counts = {g: 0 for g in GATES}
    for r in rows:
        if r['first']:
            counts[r['first']] += 1
    data3.append([SKU_CN[sk]] + [counts[g] for g in GATES] + [len(RESULTS[sk]['cands']), len(S)])
style_sheet(ws3, hdr3, data3, [18, 10, 9, 9, 10, 9, 9, 10, 10, 10, 8],
 '棉朵BloomBaby · 落选归因统计（按首个未通过门槛归因，分母=%d）' % len(S),
 notes=['口径说明：归因顺序SR-01→SR-09，命中首个未通过门槛即归因并停止；通过门槛=进入评分家数。'])
# Sheet4 关税对冲参考
ws4 = wb.create_sheet('关税对冲参考')
hdr4 = ['需求SKU', '供应商编码', '供应商名称', '产地', 'FOB中值(USD)', 'CBM/件(m³)', '产地运费(USD)', '产地关税(USD)', 'landed_US(USD)', '中国基准landed_US', '节省额(USD/件)', '节省率']
data4 = []
for sk in ['BB', 'CM']:
    base = baseline_landed(sk)
    for r in RESULTS[sk]['cands']:
        s = r['s']; _, tariff, freight = ORIGINS[s['country']]
        fr = cbm(s) * freight
        duty = (s['qmid'] + fr) * tariff
        lu = s['qmid'] + fr + duty
        data4.append([SKU_CN[sk], s['code'], s['name'], s['country'], '%.2f' % s['qmid'],
                      '%.4f' % cbm(s), '%.2f' % fr, '%.2f' % duty, '%.2f' % lu,
                      '%.2f' % base, '%.2f' % (base - lu), '%.1f%%' % ((base - lu) / base * 100)])
style_sheet(ws4, hdr4, data4, [18, 11, 16, 8, 12, 13, 13, 12, 13, 16, 13, 9],
 '棉朵BloomBaby · 关税对冲参考测算（美国站landed_US口径）',
 notes=['口径说明：landed_US=FOB中值+CBM/件×产地运费+(FOB+运费)×产地关税率；中国基准=现有中国供应商同SKU landed_US；墨西哥USMCA原产地关税0%；节省额=基准-landed_US，正值为关税对冲收益。'])
# Sheet5 落选明细
ws5 = wb.create_sheet('落选明细')
hdr5 = ['需求SKU', '供应商编码', '供应商名称', '产地', '归因门槛', '落选原因']
data5 = []
for sk in ['BB', 'CM']:
    for r in RESULTS[sk]['rows']:
        if not r['passed']:
            data5.append([SKU_CN[sk], r['s']['code'], r['s']['name'], r['s']['country'], r['first'], r['fails'][0][1]])
style_sheet(ws5, hdr5, data5, [18, 11, 18, 8, 10, 60],
 '棉朵BloomBaby · 落选供应商明细（按SKU×首个未通过门槛）',
 notes=['说明：同一供应商可在不同SKU下因不同门槛落选；仅列示首个未通过门槛。'])
wb.save(os.path.join(DEL, '核心大件海外第二供应源检索报告.xlsx'))

# ---------- derived.json ----------
def ser(s):
    return dict(code=s['code'], name=s['name'], city=s['city'], country=s['country'], tags=s['tags'],
                oem=s['oem'], certs=s['certs'], valid=s['valid'], cap=s['cap'], booked=s['booked'],
                moq=s['moq'], lead=s['lead'], qlo=s['qlo'], qhi=s['qhi'], qmid=round(s['qmid'], 2),
                rating=s['rating'], status=s['status'], quals=s['quals'], avail=s['avail'],
                load_rate=round(s['load_rate'], 4), cbm=round(cbm(s), 5), landed=round(s['landed'], 3),
                risk=s['risk'], note=s['note'])

derived = dict(skus={k: dict(code=v['code'], name=v['name'], unit=v['unit'], monthly=v['monthly'],
                             po_qty=v['po_qty'], moq_max=v['moq_max'], lead_max=v['lead_max'],
                             cn_fob=v['cn_fob'], price_ratio=v['price_ratio'],
                             tags=sorted(v['tags']), certs=sorted(v['certs']), cap_need=v['cap_need'])
               for k, v in SKUS.items()},
               origins={k: dict(code=v[0], tariff=v[1], freight=v[2]) for k, v in ORIGINS.items()},
               allowed=sorted(ALLOWED), cert_valid_min=CERT_VALID_MIN, load_max=LOAD_MAX,
               suppliers=[ser(s) for s in S],
               results={sk: dict(cands=[dict(code=r['s']['code'], name=r['s']['name'], country=r['s']['country'],
                                             rank=r['rank'], rec=r['rec'], total=r['total'], subs=r['subs'],
                                             landed=round(r['s']['landed'], 3), ratio=round(r['s']['landed']/baseline_landed(sk), 4))
                                      for r in RESULTS[sk]['cands']],
                               baselines={'cn_landed': round(baseline_landed(sk), 3)})
                       for sk in RESULTS})
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)

# ============ 打印校验 ============
GATES = ['SR-01','SR-02','SR-03','SR-04','SR-05','SR-06','SR-07','SR-08','SR-09']
for sk in ['BB', 'CM']:
    print('=== %s (%s) 基准landed=%.2f ===' % (sk, SKU_CN[sk], baseline_landed(sk)))
    for r in RESULTS[sk]['cands']:
        print('  ', r['rank'], r['rec'], r['s']['code'], r['s']['name'], r['s']['country'],
              'total=%.1f' % r['total'], 'landed=%.2f ratio=%.3f' % (r['s']['landed'], r['s']['landed']/baseline_landed(sk)), r['subs'])
    attr = {g: sum(1 for r in RESULTS[sk]['rows'] if r['first']==g) for g in GATES}
    print('   归因:', {k:v for k,v in attr.items() if v}, 'pass=%d' % len(RESULTS[sk]['cands']))
assert len(RESULTS['BB']['cands']) >= 3 and len(RESULTS['CM']['cands']) >= 3
print('OK: attachments=%d suppliers=%d' % (len(os.listdir(ATT)), len(S)))
