#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056649434451747 · 供应商寻源工作流/检索候选供应商
场景：棉朵BloomBaby 2026东南亚站（SEA-2026-Q2）扩品寻源，基准日2025-11-01。
品类：P1辅食餐具套装 / P2婴儿监护器 / P3孕产收纳包。
规则：硬性门槛SR-01~08（归因顺序）+ 加权评分S1~S5（30/20/20/15/15）。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本确定性计算。
"""
import json, os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 需求单（附件01 数据源） ============
# target band: (下限, 中值点, 上限) FOB USD/件；交期上限天；首批量件；目标市场
CATS = {
 'P1': dict(code='SEA-P1', name='儿童辅食餐具套装（辅食碗×2+餐盘+围兜）', unit='套',
            markets=['泰国', '越南', '印尼'], qty=8000, moq_max=8000, lead_max=45,
            band=(6.5, 8.0, 9.5), certs={'TISI', 'CR', 'SNI', 'CPC', 'EN71'}),
 'P2': dict(code='SEA-P2', name='婴儿监护器（视频监控）', unit='台',
            markets=['泰国', '越南', '印尼'], qty=5000, moq_max=5000, lead_max=50,
            band=(22.0, 26.0, 30.0), certs={'TISI', 'CR', 'SNI', 'CPC', 'FCC', 'UN38.3', 'RED', 'RoHS'}),
 'P3': dict(code='SEA-P3', name='孕产收纳包（待产包）', unit='个',
            markets=['泰国', '越南', '印尼'], qty=6000, moq_max=6000, lead_max=40,
            band=(8.0, 10.0, 12.0), certs={'TISI', 'CR', 'SNI', 'CPC', 'REACH', 'OEKO'}),
}
# 品类→可承接供应商标签集合（规则SR-01）
CAT_TAGS = {
 'P1': {'餐具', '母婴餐具', '辅食器具', '餐椅'},
 'P2': {'婴童监控', '儿童手表', '智能家居安防'},
 'P3': {'收纳箱包', '孕产用品'},
}
CERT_VALID_MIN = '2026-06-30'   # 认证有效期下限（须覆盖首批交付期）
CAPACITY_RATIO = 0.5            # SR-07 月产能 ≥ 首批量×50%
LOAD_MAX = 0.80                 # SR-08 在手订单占用/月产能 ≤ 80%

# ============ 供应商名录（附件02 数据源，39家） ============
# 字段: code,name,province,country,tags,certs,cert_valid,cap,booked,moq,lead,qlo,qhi,rating,status,quals,notes
S = []
def sup(code,name,prov,country,tags,certs,valid,cap,booked,moq,lead,qlo,qhi,rating,status,quals,notes=''):
    S.append(dict(code=code,name=name,province=prov,country=country,tags=tags,certs=certs,
                  cert_valid=valid,cap=cap,booked=booked,moq=moq,lead=lead,qlo=qlo,qhi=qhi,
                  rating=rating,status=status,quals=quals,notes=notes))

P1C = ['ISO9001','CPC','EN71','TISI','CR','SNI']
# ---- P1 池（餐具/辅食器具/餐椅/水具） ----
sup('SUP-01','恒芯婴童制品','台州','中国',['母婴餐具','辅食器具'],
    ['ISO9001','ISO14001','BSCI','LFGB','CPC','EN71','TISI','CR','SNI'],'2027-06-30',
    8000,4200,2000,30,6.8,8.6,'A','现有合作',['ISO9001','ISO14001','BSCI'],'现有合作SKU：BF-150/BF-250奶瓶')
sup('SUP-02','乐蓓家居','佛山','中国',['餐具','水具'],
    ['ISO9001','CPC','EN71','CR','SNI'],'2027-03-31',
    5000,1500,3000,35,7.2,9.0,'A','已合作',['ISO9001','BSCI'],'缺泰国TISI认证')
sup('SUP-03','安贝氏婴童','义乌','中国',['餐具','餐椅'],
    ['ISO9001','CPC','EN71','TISI','CR','SNI'],'2026-12-31',
    3200,800,1500,32,6.9,8.4,'B','未合作',['ISO9001'],'产能偏小')
sup('SUP-04','美嘉儿童用品','汕头','中国',['餐具','益智玩具'],
    ['ISO9001','CPC','EN71','ASTM','TISI','CR'],'2027-01-31',
    6000,3000,5000,28,7.0,8.8,'B','未合作',['ISO9001','ISO14001'],'缺印尼SNI认证')
sup('SUP-05','绿源家居','杭州','中国',['母婴餐具','收纳箱包'],
    ['ISO9001','ISO14001','BSCI','LFGB','CPC','EN71','TISI','CR','SNI'],'2027-09-30',
    4500,900,2000,40,8.0,9.8,'A','已合作',['ISO9001','ISO14001','BSCI'],'现有合作SKU：MP-60隔尿垫')
sup('SUP-06','津桥婴童','宁波','中国',['辅食器具','餐具'],
    ['ISO9001','LFGB','CPC','EN71','TISI','CR','SNI'],'2026-11-30',
    4200,2000,4000,42,9.2,10.8,'B','未合作',['ISO9001'],'报价偏高')
sup('SUP-07','安捷母婴','金华','中国',['母婴餐具'],
    ['ISO9001','IATF16949','ISO14001','CPC','EN71','TISI','CR','SNI','LFGB'],'2027-12-31',
    9000,2000,1000,25,6.5,8.0,'A','黑名单',['ISO9001','IATF16949','ISO14001'],'2025-08因供应假货被清退，列入黑名单')
sup('SUP-08','紫薇婴童','广州','中国',['餐具'],
    ['ISO9001','CPC','EN71','TISI','CR','SNI'],'2027-04-30',
    2800,600,1200,30,7.4,9.0,'C','未合作',['ISO9001'],'产能不足')
sup('SUP-09','馨乐婴童','温州','中国',['餐具','水具'],
    ['ISO9001','ISO14001','BSCI','CPC','EN71','TISI','CR','SNI'],'2026-03-31',
    6000,1000,2500,33,7.5,9.2,'B','未合作',['ISO9001','ISO14001','BSCI'],'核心认证2026-03-31到期')
sup('SUP-10','优贝餐具','潮州','中国',['餐具'],
    ['ISO9001','CPC','EN71','TISI','CR','SNI'],'2027-08-31',
    5500,4800,3000,30,7.0,8.5,'A','已合作',['ISO9001','BSCI'],'在手订单饱和')
# ---- P2 池（监控/儿童手表/安防） ----
sup('SUP-11','视界智能','深圳','中国',['婴童监控'],
    ['ISO9001','ISO14001','BSCI','CPC','RED','FCC','UN38.3','RoHS','TISI','CR','SNI'],'2027-05-31',
    3000,900,2000,45,23.0,28.0,'A','未合作',['ISO9001','ISO14001','BSCI'],'婴童监控整机厂')
sup('SUP-12','智联天下','东莞','中国',['儿童手表','智能家居安防'],
    ['ISO9001','ISO14001','CPC','RED','FCC','UN38.3','RoHS','TISI','CR'],'2027-02-28',
    4000,1200,2500,40,24.0,29.0,'A','已合作',['ISO9001','ISO14001'],'缺印尼SNI')
sup('SUP-13','星辰电子','深圳','中国',['婴童监控'],
    ['ISO9001','ISO14001','BSCI','CPC','RED','FCC','UN38.3','RoHS','TISI','CR','SNI'],'2027-07-31',
    2800,2380,3000,38,22.5,27.5,'B','未合作',['ISO9001','ISO14001','BSCI'],'在手订单负荷85%')
sup('SUP-14','安防易','杭州','中国',['智能家居安防'],
    ['ISO9001','CPC','RED','FCC','UN38.3','RoHS','TISI','CR','SNI'],'2027-01-31',
    2000,400,1500,42,21.0,26.0,'C','未合作',['ISO9001'],'产能不足')
sup('SUP-15','明眸科技','苏州','中国',['婴童监控'],
    ['ISO9001','ISO14001','IATF16949','BSCI','SMETA','CPC','RED','FCC','UN38.3','RoHS','TISI','CR','SNI'],'2027-10-31',
    3400,1400,2500,47,27.5,33.5,'A','已合作',['ISO9001','ISO14001','IATF16949','BSCI','SMETA'],'现有合作SKU：TP-02体温计（ODM）')
sup('SUP-16','瞳眸智能','厦门','中国',['婴童监控'],
    ['ISO9001','ISO14001','CPC','RED','FCC','UN38.3','RoHS','TISI','CR','SNI'],'2026-08-31',
    3200,700,2000,42,24.0,29.0,'B','未合作',['ISO9001','ISO14001'],'部分认证2026-08到期，仍覆盖交付期')
sup('SUP-17','云启电子','深圳','中国',['儿童手表'],
    ['ISO9001','CPC','RED','UN38.3','RoHS','TISI','CR','SNI'],'2027-06-30',
    3600,1000,2000,36,23.5,28.5,'B','未合作',['ISO9001'],'缺FCC认证')
sup('SUP-18','谷小宝监控','东莞','中国',['婴童监控'],
    ['ISO9001','CPC','RED','FCC','RoHS','TISI','CR','SNI'],'2027-04-30',
    3000,600,2000,44,24.5,30.0,'B','未合作',['ISO9001'],'缺UN38.3电池认证')
# ---- P3 池（收纳箱包/孕产用品） ----
sup('SUP-21','软语家纺','绍兴','中国',['收纳箱包'],
    ['ISO9001','ISO14001','BSCI','CPC','REACH','OEKO','TISI','CR','SNI'],'2027-08-31',
    6000,2400,1500,30,8.5,10.5,'A','现有合作',['ISO9001','ISO14001','BSCI'],'现有合作SKU：BS-4P床品4件套')
sup('SUP-22','包爱你箱包','广州','中国',['收纳箱包'],
    ['ISO9001','CPC','REACH','TISI','CR','SNI'],'2027-05-31',
    7000,2100,2000,32,8.8,11.0,'A','已合作',['ISO9001','BSCI'],'缺OEKO-TEX')
sup('SUP-23','妮妮母婴','泉州','中国',['孕产用品','收纳箱包'],
    ['ISO9001','ISO14001','CPC','REACH','OEKO','TISI','CR','SNI'],'2027-03-31',
    5000,2600,2500,35,10.5,12.5,'B','未合作',['ISO9001','ISO14001'],'孕产用品专精')
sup('SUP-24','佳韵纺织','苏州','中国',['收纳箱包'],
    ['ISO9001','CPC','REACH','TISI','CR','SNI'],'2027-09-30',
    4500,900,1800,33,9.0,11.5,'B','已合作',['ISO9001'],'缺OEKO-TEX')
sup('SUP-25','棉语家居','青岛','中国',['收纳箱包'],
    ['ISO9001','ISO14001','BSCI','CPC','REACH','OEKO','TISI','CR','SNI'],'2027-11-30',
    5500,1100,1000,25,8.2,10.0,'A','已合作',['ISO9001','ISO14001','BSCI'],'现有合作SKU：HT-01婴儿背带')
sup('SUP-26','米兰箱包','广州','中国',['收纳箱包'],
    ['ISO9001','CPC','REACH','OEKO','TISI','CR','SNI'],'2027-07-31',
    2800,400,800,28,8.0,10.2,'B','已合作',['ISO9001'],'产能不足')
# ---- 其他品类（品类不匹配对照组） ----
sup('SUP-31','恒康纸尿裤','江苏','中国',['纸尿裤'],
    ['ISO9001','ISO13485','BSCI','FDA','CPC','EN1400','TISI','CR','SNI'],'2027-12-31',
    50000,30000,10000,25,2.8,3.6,'A','现有合作',['ISO9001','ISO13485','BSCI'],'现有合作SKU：NB-DB01/NB-DB02/NB-Pull')
sup('SUP-32','乐蓓奶瓶','台州','中国',['奶瓶'],
    ['ISO9001','ISO13485','LFGB','FDA','CPC','EN14350','TISI','CR','SNI'],'2027-10-31',
    12000,6000,3000,30,2.0,2.8,'A','现有合作',['ISO9001','ISO13485'],'现有合作SKU：BF-150/BF-250')
sup('SUP-33','智学玩具','汕头','中国',['益智玩具'],
    ['ISO9001','IATF16949','BSCI','CPC','EN71','ASTM','TISI','CR','SNI'],'2027-08-31',
    15000,7000,4000,35,5.5,7.5,'A','现有合作',['ISO9001','IATF16949','BSCI'],'现有合作SKU：TK-100/TK-Xmas')
sup('SUP-34','童颜服饰','绍兴','中国',['服饰'],
    ['ISO9001','BSCI','OEKO','REACH','TISI','CR','SNI'],'2027-06-30',
    20000,9000,5000,30,4.5,6.5,'B','已合作',['ISO9001','BSCI'],'现有合作SKU：CM-Winter')
sup('SUP-35','康贝床品','南通','中国',['床品','床垫'],
    ['ISO9001','ISO13485','BSCI','CPC','EN16890','TISI','CR','SNI'],'2027-09-30',
    8000,3500,2500,32,9.0,12.0,'B','已合作',['ISO9001','ISO13485','BSCI'],'现有合作SKU：BS-4P/CM-90')
sup('SUP-36','安途婴儿车','金华','中国',['婴儿车'],
    ['ISO9001','IATF16949','BSCI','CPC','ASTM','EN1888','TISI','CR','SNI'],'2027-11-30',
    4000,1800,1500,40,68.0,85.0,'A','现有合作',['ISO9001','IATF16949','BSCI'],'现有合作SKU：BB-1000/BB-1100')
sup('SUP-37','洗护世家','杭州','中国',['洗护'],
    ['ISO9001','ISO22716','GMPC','CPC','FDA','TISI','CR','SNI'],'2027-04-30',
    10000,4000,3000,28,1.8,2.5,'A','现有合作',['ISO9001','ISO22716','GMPC'],'现有合作SKU：BS-300/CM-50')
sup('SUP-38','辅食大师','宁波','中国',['辅食电器'],
    ['ISO9001','ISO13485','CPC','CE','FCC','UN38.3','RoHS','TISI','CR','SNI'],'2027-07-31',
    6000,2500,2000,38,18.0,24.0,'B','已合作',['ISO9001','ISO13485'],'现有合作SKU：FM-02')
sup('SUP-39','恒温水具','永康','中国',['水具'],
    ['ISO9001','LFGB','FDA','CPC','TISI','CR','SNI'],'2027-05-31',
    9000,3000,2500,30,3.5,5.0,'B','已合作',['ISO9001'],'现有合作SKU：PT-03')
sup('SUP-40','安泊睡袋','慈溪','中国',['睡袋'],
    ['ISO9001','BSCI','CPC','EN71','TISI','CR','SNI'],'2027-03-31',
    7000,2800,2000,32,6.0,8.0,'B','未合作',['ISO9001','BSCI'],'季节性品类')
sup('SUP-41','康尼背带','杭州','中国',['背带'],
    ['ISO9001','BSCI','CPC','EN71','TISI','CR','SNI'],'2027-06-30',
    5000,1500,1500,30,7.5,10.0,'A','已合作',['ISO9001','BSCI'],'现有合作SKU：HT-01')
# ---- 边界案例（MOQ/交期门槛） ----
sup('SUP-44','优选餐具','江门','中国',['餐具'],
    ['ISO9001','LFGB','CPC','EN71','TISI','CR','SNI'],'2027-04-30',
    5000,500,9000,30,7.2,9.0,'B','未合作',['ISO9001'],'MOQ 9000件超P1首批量8000件')
sup('SUP-45','迅捷监控','深圳','中国',['婴童监控'],
    ['ISO9001','ISO14001','CPC','RED','FCC','UN38.3','RoHS','TISI','CR','SNI'],'2027-05-31',
    3500,500,2000,55,23.0,28.0,'B','未合作',['ISO9001','ISO14001'],'标准交期55天超P2目标50天')
# ---- 海外对照（产地门槛SR-02落选） ----
sup('SUP-42','永新制品','胡志明市','越南',['母婴餐具'],
    ['ISO9001','CPC','EN71','TISI','CR','SNI'],'2027-02-28',
    6000,1500,2500,35,7.0,9.0,'B','未合作',['ISO9001'],'东南亚本地产能，产地不符本阶段要求')
sup('SUP-43','马恒达电子','浦那','印度',['婴童监控'],
    ['ISO9001','ISO14001','CPC','RED','FCC','UN38.3','RoHS','TISI','CR','SNI'],'2027-01-31',
    5000,1200,2000,48,24.0,30.0,'B','未合作',['ISO9001','ISO14001'],'南亚产能，产地不符本阶段要求')

# ============ 评分规则（附件03 数据源） ============
WEIGHTS = {'S1': 0.30, 'S2': 0.20, 'S3': 0.20, 'S4': 0.15, 'S5': 0.15}
QUAL_SCORE = {'ISO9001': 30, 'ISO14001': 20, 'IATF16949': 30, 'BSCI': 20, 'SMETA': 20}
RATING_SCORE = {'A': 60, 'B': 40, 'C': 20}
STATUS_SCORE = {'现有合作': 30, '已合作': 20, '未合作': 0, '黑名单': 0}

def s1_price(mid, band):
    lo, midp, hi = band
    if mid <= lo: return 100
    if mid <= midp: return 85
    if mid <= hi: return 60
    return 30

def s2_lead(lead, lead_max):
    if lead <= lead_max * 0.6: return 100
    if lead <= lead_max * 0.8: return 90
    return 80   # 门槛已保证 lead<=lead_max

def s3_cap(cap, qty):
    if cap >= qty: return 100
    if cap >= qty * 0.75: return 85
    return 70   # 门槛已保证 cap>=qty*0.5

def s4_quals(quals):
    sc = 0
    for q in quals:
        sc += QUAL_SCORE.get(q, 0)
    return min(100, sc)

def s5_history(rating, status):
    return min(100, RATING_SCORE[rating] + STATUS_SCORE[status])

# ============ 门槛判定（归因顺序 SR-01→SR-08） ============
def eval_supplier(s, cat_key):
    """返回 (passed_all, first_fail_gate, fail_reasons[list], subscores, total)"""
    cat = CATS[cat_key]
    fails = []
    # SR-01 品类匹配
    if not (set(s['tags']) & CAT_TAGS[cat_key]):
        fails.append(('SR-01', '品类不匹配：主营标签%s不在%s可承接范围%s' % ('/'.join(s['tags']), cat['code'], '/'.join(sorted(CAT_TAGS[cat_key])))))
    # SR-02 产地
    if s['country'] != '中国':
        fails.append(('SR-02', '产地不符：%s（本阶段限定中国境内OEM）' % s['country']))
    # SR-03 黑名单
    if s['status'] == '黑名单':
        fails.append(('SR-03', '黑名单：%s' % s['notes']))
    # SR-04 认证覆盖+有效期
    missing = cat['certs'] - set(s['certs'])
    if missing:
        fails.append(('SR-04', '认证缺失：%s' % '/'.join(sorted(missing))))
    if s['cert_valid'] < CERT_VALID_MIN:
        fails.append(('SR-04', '认证有效期至%s早于下限%s' % (s['cert_valid'], CERT_VALID_MIN)))
    # SR-05 MOQ
    if s['moq'] > cat['qty']:
        fails.append(('SR-05', 'MOQ %d件超首批采购量 %d件' % (s['moq'], cat['qty'])))
    # SR-06 交期
    if s['lead'] > cat['lead_max']:
        fails.append(('SR-06', '标准交期%d天超目标%d天' % (s['lead'], cat['lead_max'])))
    # SR-07 产能
    cap_need = cat['qty'] * CAPACITY_RATIO
    if s['cap'] < cap_need:
        fails.append(('SR-07', '月产能%d件<首批量×50%%=%d件' % (s['cap'], cap_need)))
    # SR-08 负荷
    load = s['booked'] / s['cap']
    if load > LOAD_MAX:
        fails.append(('SR-08', '在手订单占用率%.1f%%>80%%' % (load * 100)))
    first = fails[0][0] if fails else None
    # 评分（仅全过者）
    subs = total = None
    if not fails:
        mid = (s['qlo'] + s['qhi']) / 2
        subs = dict(S1=s1_price(mid, cat['band']), S2=s2_lead(s['lead'], cat['lead_max']),
                    S3=s3_cap(s['cap'], cat['qty']), S4=s4_quals(s['quals']),
                    S5=s5_history(s['rating'], s['status']))
        total = round(WEIGHTS['S1']*subs['S1'] + WEIGHTS['S2']*subs['S2'] + WEIGHTS['S3']*subs['S3']
                      + WEIGHTS['S4']*subs['S4'] + WEIGHTS['S5']*subs['S5'], 1)
    return (not fails), first, fails, subs, total

# ============ 执行评估 ============
RESULTS = {}
for ck in ['P1', 'P2', 'P3']:
    cat = CATS[ck]
    rows = []
    for s in S:
        passed, first, fails, subs, total = eval_supplier(s, ck)
        rows.append(dict(s=s, passed=passed, first=first, fails=fails, subs=subs, total=total))
    cands = sorted([r for r in rows if r['passed']], key=lambda r: -r['total'])
    for i, r in enumerate(cands):
        r['rank'] = i + 1
        r['rec'] = '主推' if i == 0 else ('备选' if i <= 2 else '观察')
    RESULTS[ck] = dict(cat=cat, rows=rows, cands=cands)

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

CAT_CN = {'P1': '辅食餐具套装', 'P2': '婴儿监护器', 'P3': '孕产收纳包'}

# ---------- 附件01 寻源需求单 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '寻源需求单'
hdr = ['需求编号', '品类', '产品名称', '目标市场', '必需认证（附件04口径）', '首批采购量(件)', 'MOQ上限(件)', '目标交期(天)', 'FOB目标价带(USD/件)', '品牌渠道复用要求']
data = []
for ck in ['P1', 'P2', 'P3']:
    c = CATS[ck]
    cert_cn = {'TISI':'泰国TISI','CR':'越南CR(DOC)','SNI':'印尼SNI','CPC':'美国CPC','EN71':'欧盟EN71',
               'FCC':'美国FCC','UN38.3':'UN38.3电池运输','RED':'欧盟RED','RoHS':'欧盟RoHS',
               'REACH':'欧盟REACH','OEKO':'OEKO-TEX'}
    data.append([c['code'], CAT_CN[ck], c['name'], '/'.join(c['markets']),
                 '、'.join(cert_cn[x] for x in sorted(c['certs'])), c['qty'], c['moq_max'],
                 c['lead_max'], '%.1f~%.1f（中值点%.1f）' % (c['band'][0], c['band'][2], c['band'][1]),
                 '东南亚站首发，后续复用Amazon US/EU渠道'])
style_sheet(ws, hdr, data, [12, 12, 30, 14, 60, 13, 13, 12, 20, 30],
 '棉朵BloomBaby · SEA-2026-Q2扩品项目 · 附件01 寻源需求单（基准日2025-11-01）',
 notes=['口径说明：①首批采购量单位：P1=套、P2=台、P3=个；②FOB目标价带为供应商报价区间中值的可接受区间，供评分S1使用；③必需认证为品类×5市场（泰/越/印尼/美/欧）法规速查的并集，权威清单见附件04；④MOQ上限=首批采购量（MOQ不得超过首批量）；⑤交期为供应商标准交期（ex-factory），不含国际运输与清关。'])
wb.save(os.path.join(ATT, '附件01_SEA扩品寻源需求单.xlsx'))

# ---------- 附件02 供应商名录库 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '供应商名录'
hdr = ['供应商编码', '供应商名称', '总部/产地', '国家', '主营类目标签', '产品认证', '证书有效期至',
       '月产能(件)', '在手订单占用(件/月)', 'MOQ(件)', '标准交期(天)', 'FOB报价区间(USD/件)',
       '质量评级', '合作状态', '体系资质', '备注']
data = []
for s in S:
    data.append([s['code'], s['name'], s['province'], s['country'], '/'.join(s['tags']),
                 '/'.join(s['certs']), s['cert_valid'], s['cap'], s['booked'], s['moq'], s['lead'],
                 '%.1f~%.1f' % (s['qlo'], s['qhi']), s['rating'], s['status'],
                 '/'.join(s['quals']), s['notes']])
style_sheet(ws, hdr, data, [11, 18, 10, 8, 22, 46, 12, 11, 16, 9, 11, 16, 9, 9, 30, 34],
 '棉朵BloomBaby · SEA-2026-Q2扩品项目 · 附件02 供应商名录库（39家，基准日2025-11-01）',
 notes=['口径说明：①主营类目标签取值见附件03映射表，同一供应商可有多个标签；②产品认证=已取得并可出示的产品层面证书（TISI/CR/SNI/CPC/EN71/FCC/UN38.3/RED/RoHS/REACH/OEKO/ASTM/LFGB等）；③证书有效期至=所列认证中最早到期日；④在手订单占用=现有客户订单折合的月均产能占用；⑤质量评级A/B/C由供应链中心年度评审给出；⑥合作状态取值：现有合作/已合作/未合作/黑名单；⑦FOB报价区间为该供应商对本项目品类的报价区间（USD/件，ex-factory不含税）。'])
wb.save(os.path.join(ATT, '附件02_供应商名录库.xlsx'))

# ---------- 附件03 筛选与评分规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '筛选规则'
hdr = ['规则编号', '门槛/规则', '判定条件', '归因/评分说明']
rules = [
 ['SR-01', '品类匹配', '供应商主营类目标签与需求品类可承接标签集合有交集（映射见下表）', '不满足→品类不匹配落选'],
 ['SR-02', '产地要求', '供应商国家=中国（本阶段限定境内OEM产能）', '不满足→产地不符落选'],
 ['SR-03', '黑名单排除', '合作状态≠黑名单', '不满足→黑名单落选'],
 ['SR-04', '认证覆盖', '产品认证须覆盖附件04该品类必需认证全集，且证书有效期至≥2026-06-30', '缺任一必需认证或有效期不足→认证落选'],
 ['SR-05', 'MOQ上限', '供应商MOQ≤需求单首批采购量', '不满足→MOQ落选'],
 ['SR-06', '交期上限', '标准交期≤需求单目标交期天数', '不满足→交期落选'],
 ['SR-07', '产能下限', '月产能≥首批采购量×50%（首批量须在2个月产能窗口内可完成）', '不满足→产能落选'],
 ['SR-08', '履约负荷', '在手订单占用÷月产能≤80%（保证我方首批可插单）', '不满足→负荷落选'],
]
style_sheet(ws, hdr, rules, [10, 16, 62, 40],
 '棉朵BloomBaby · SEA-2026-Q2扩品项目 · 附件03 候选筛选规则（SR-01~08）',
 notes=['判定顺序与归因：对每个需求品类，将名录库全部39家供应商按SR-01→SR-08顺序过闸，命中首个未通过门槛即归因该门槛并停止后续判定；全部通过进入评分。落选归因统计按此口径，分母=39家。'])
ws2 = wb.create_sheet('品类标签映射')
hdr2 = ['需求品类', '可承接供应商标签', '说明']
map_rows = [
 ['SEA-P1 辅食餐具套装', '餐具、母婴餐具、辅食器具、餐椅', '辅食碗/餐盘/围兜属餐具与辅食器具范畴；水具、辅食电器不在承接范围'],
 ['SEA-P2 婴儿监护器', '婴童监控、儿童手表、智能家居安防', '视频监控整机；儿童手表与安防类可承接ODM'],
 ['SEA-P3 孕产收纳包', '收纳箱包、孕产用品', '待产包/收纳包；泛母婴用品标签不在承接范围'],
]
style_sheet(ws2, hdr2, map_rows, [24, 40, 50],
 '棉朵BloomBaby · 品类标签映射表（SR-01依据）')
ws3 = wb.create_sheet('评分规则')
hdr3 = ['维度', '权重', '计分规则']
score_rows = [
 ['S1 价格', '30%', '报价区间中值=(下限+上限)/2，对比目标价带(下限/中值点/上限)：中值≤下限→100；≤中值点→85；≤上限→60；>上限→30'],
 ['S2 交期', '20%', '标准交期对比目标交期L：≤0.6L→100；≤0.8L→90；≤L→80（门槛SR-06已保证≤L）'],
 ['S3 产能', '20%', '月产能对比首批量Q：≥Q→100；≥0.75Q→85；≥0.5Q→70（门槛SR-07已保证≥0.5Q）'],
 ['S4 资质', '15%', '体系资质计分：ISO9001=30、ISO14001=20、IATF16949=30、BSCI或SMETA取高=20，合计封顶100'],
 ['S5 合作历史', '15%', '质量评级分(A=60/B=40/C=20)+合作状态分(现有合作=30/已合作=20/未合作=0)，合计封顶100'],
 ['加权总分', '100%', '总分=0.30×S1+0.20×S2+0.20×S3+0.15×S4+0.15×S5，保留1位小数'],
 ['推荐等级', '—', '按总分降序：第1名=主推，第2~3名=备选，第4名及以后=观察（不足3家时按实际家数定级）'],
]
style_sheet(ws3, hdr3, score_rows, [14, 8, 90],
 '棉朵BloomBaby · 候选评分规则（S1~S5）',
 notes=['说明：仅全部通过SR-01~08门槛的供应商进入评分；同一供应商可在多个需求品类中独立评分，互不影响。'])
wb.save(os.path.join(ATT, '附件03_候选筛选与评分规则.xlsx'))

# ---------- 附件04 法规速查 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '法规速查'
hdr = ['需求品类', '泰国(TH)', '越南(VN)', '印尼(ID)', '美国(US)', '欧盟(EU)', '必需认证全集']
cert_cn = {'TISI':'TISI','CR':'CR(DOC)','SNI':'SNI','CPC':'CPC','EN71':'EN71',
           'FCC':'FCC','UN38.3':'UN38.3','RED':'RED','RoHS':'RoHS','REACH':'REACH','OEKO':'OEKO-TEX'}
data = []
for ck in ['P1', 'P2', 'P3']:
    c = CATS[ck]
    # 分市场认证映射（全集=5市场并集）
    m = {
     'P1': {'泰国':'TISI','越南':'CR','印尼':'SNI','美国':'CPC','欧盟':'EN71'},
     'P2': {'泰国':'TISI','越南':'CR','印尼':'SNI','美国':'CPC+FCC+UN38.3','欧盟':'RED+RoHS'},
     'P3': {'泰国':'TISI','越南':'CR','印尼':'SNI','美国':'CPC','欧盟':'REACH+OEKO'},
    }[ck]
    data.append([CAT_CN[ck], m['泰国'], m['越南'], m['印尼'], m['美国'], m['欧盟'],
                 '/'.join(sorted(c['certs']))])
style_sheet(ws, hdr, data, [16, 10, 10, 10, 20, 16, 44],
 '棉朵BloomBaby · SEA-2026-Q2扩品项目 · 附件04 目标市场准入法规速查（2025-10口径）',
 notes=['口径说明：①泰国TISI=泰国工业标准认证（婴幼儿用品强制）；②越南CR=符合性声明（DOC）；③印尼SNI=国家标准认证；④美国CPC=消费品安全改进法案儿童产品证书，电子类加FCC（射频）与UN38.3（电池运输）；⑤欧盟EN71=玩具安全，RED=无线电设备指令，RoHS=有害物质限制，REACH=化学品注册，OEKO-TEX=纺织品生态；⑥必需认证全集=该品类5市场要求的并集，供应商须全部持有（SR-04）。'])
wb.save(os.path.join(ATT, '附件04_目标市场准入法规速查.xlsx'))

# ---------- 附件05 合作记录与黑名单 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '合作记录与黑名单'
hdr = ['供应商编码', '供应商名称', '合作状态', '现有合作SKU', '近12月质量记录', '黑名单/风险说明']
data = []
for s in S:
    if s['status'] in ('现有合作', '已合作', '黑名单') or s['notes']:
        qi = {'SUP-07': '2025-08质量事故：抽检不合格并供应假货，客诉率 spike，已清退',
              'SUP-13': '近12月准时交货率91%，1次交期延误超30天',
              'SUP-10': '近12月客诉PPM 2,800，良品率99.0%'}.get(s['code'], '无重大质量事故记录')
        data.append([s['code'], s['name'], s['status'], s['notes'].replace('现有合作SKU：', '') if '现有合作SKU' in s['notes'] else '—', qi,
                     '2025-08列入黑名单，永久不得合作' if s['status'] == '黑名单' else '—'])
style_sheet(ws, hdr, data, [11, 18, 10, 30, 44, 26],
 '棉朵BloomBaby · SEA-2026-Q2扩品项目 · 附件05 合作记录与黑名单（基准日2025-11-01）',
 notes=['口径说明：①现有合作=当前正在供应品牌SKU；已合作=历史合作过但当前无在供SKU；未合作=无历史合作；②黑名单=因质量/合规事故被清退，永久不得合作；③本表为S5合作历史评分与SR-03黑名单门槛的佐证材料，评分仍以附件02状态字段为准。'])
wb.save(os.path.join(ATT, '附件05_合作记录与黑名单.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
# Sheet1 检索结论总表
ws = wb.active; ws.title = '检索结论总表'
hdr = ['需求品类', '供应商总数(分母)', '品类匹配', '通过全部门槛', '进入评分', '主推', '备选', '落选合计']
data = []
for ck in ['P1', 'P2', 'P3']:
    res = RESULTS[ck]; rows = res['rows']; cands = res['cands']
    matched = sum(1 for r in rows if not any(f[0] == 'SR-01' for f in r['fails']))
    passed = len(cands)
    main = cands[0]['s']['name'] if cands else '—'
    alt = '、'.join(r['s']['name'] for r in cands[1:3]) if len(cands) > 1 else '—'
    data.append([CAT_CN[ck] + '（' + CATS[ck]['code'] + '）', len(S), matched, passed, passed, main, alt, len(S) - passed])
style_sheet(ws, hdr, data, [30, 14, 10, 12, 10, 16, 30, 10],
 '棉朵BloomBaby · SEA-2026-Q2扩品项目 · 候选供应商检索结论总表（基准日2025-11-01）',
 notes=['口径说明：①分母=附件02名录库全部39家供应商；②品类匹配=SR-01通过家数；③通过全部门槛=SR-01~08全部通过进入评分家数；④主推/备选按加权总分降序（第1名主推、第2~3名备选）。'])
# Sheet2 候选评分明细
ws2 = wb.create_sheet('候选评分明细')
hdr2 = ['需求品类', '排名', '推荐等级', '供应商编码', '供应商名称', '产地', 'S1价格', 'S2交期', 'S3产能', 'S4资质', 'S5合作', '加权总分', '报价中值(USD)', '标准交期(天)', '月产能(件)']
data2 = []
for ck in ['P1', 'P2', 'P3']:
    for r in RESULTS[ck]['cands']:
        s = r['s']; mid = (s['qlo'] + s['qhi']) / 2
        data2.append([CAT_CN[ck], r['rank'], r['rec'], s['code'], s['name'], s['province'],
                      r['subs']['S1'], r['subs']['S2'], r['subs']['S3'], r['subs']['S4'], r['subs']['S5'],
                      r['total'], round(mid, 2), s['lead'], s['cap']])
style_sheet(ws2, hdr2, data2, [14, 6, 9, 11, 16, 8, 8, 8, 8, 8, 8, 10, 14, 11, 11],
 '棉朵BloomBaby · 候选供应商评分明细（仅通过全部门槛者）',
 notes=['口径说明：评分规则见附件03；总分=0.30×S1+0.20×S2+0.20×S3+0.15×S4+0.15×S5；同一供应商在不同品类独立评分。'])
# Sheet3 落选归因统计
ws3 = wb.create_sheet('落选归因统计')
hdr3 = ['需求品类', 'SR-01品类', 'SR-02产地', 'SR-03黑名单', 'SR-04认证', 'SR-05 MOQ', 'SR-06交期', 'SR-07产能', 'SR-08负荷', '通过门槛', '合计']
data3 = []
GATES = ['SR-01', 'SR-02', 'SR-03', 'SR-04', 'SR-05', 'SR-06', 'SR-07', 'SR-08']
for ck in ['P1', 'P2', 'P3']:
    rows = RESULTS[ck]['rows']
    counts = {g: 0 for g in GATES}
    for r in rows:
        if r['first']:
            counts[r['first']] += 1
    passed = len(RESULTS[ck]['cands'])
    data3.append([CAT_CN[ck]] + [counts[g] for g in GATES] + [passed, len(S)])
style_sheet(ws3, hdr3, data3, [14, 9, 9, 10, 9, 9, 9, 9, 9, 10, 8],
 '棉朵BloomBaby · 落选归因统计（按首个未通过门槛归因，分母=37）',
 notes=['口径说明：归因顺序SR-01→SR-08，命中首个未通过门槛即归因并停止；通过门槛=进入评分家数；合计=39家名录全量。'])
# Sheet4 落选明细
ws4 = wb.create_sheet('落选明细')
hdr4 = ['需求品类', '供应商编码', '供应商名称', '归因门槛', '落选原因', '备注']
data4 = []
for ck in ['P1', 'P2', 'P3']:
    for r in RESULTS[ck]['rows']:
        if not r['passed']:
            reason = r['fails'][0][1] if r['fails'] else ''
            data4.append([CAT_CN[ck], r['s']['code'], r['s']['name'], r['first'], reason, r['s']['notes']])
style_sheet(ws4, hdr4, data4, [14, 11, 16, 10, 60, 30],
 '棉朵BloomBaby · 落选供应商明细（按品类×首个未通过门槛）',
 notes=['说明：同一供应商可在不同品类下因不同门槛落选；仅列示首个未通过门槛，完整失败项见评估过程。'])
wb.save(os.path.join(DEL, '东南亚扩品候选供应商检索报告.xlsx'))

# ---------- derived.json ----------
def ser_rows(ck):
    out = []
    for r in RESULTS[ck]['rows']:
        s = r['s']
        out.append(dict(code=s['code'], name=s['name'], province=s['province'], country=s['country'],
                        tags=s['tags'], certs=s['certs'], cert_valid=s['cert_valid'], cap=s['cap'],
                        booked=s['booked'], moq=s['moq'], lead=s['lead'], qlo=s['qlo'], qhi=s['qhi'],
                        qmid=round((s['qlo']+s['qhi'])/2, 2), rating=s['rating'], status=s['status'],
                        quals=s['quals'], notes=s['notes'], passed=r['passed'], first=r['first'],
                        fails=[[f[0], f[1]] for f in r['fails']], subs=r['subs'], total=r['total'],
                        rec=r.get('rec'), rank=r.get('rank')))
    return out

derived = dict(cats={k: dict(code=v['code'], name=v['name'], unit=v['unit'], markets=v['markets'],
                             qty=v['qty'], moq_max=v['moq_max'], lead_max=v['lead_max'], band=v['band'],
                             certs=sorted(v['certs'])) for k, v in CATS.items()},
               cat_tags={k: sorted(v) for k, v in CAT_TAGS.items()},
               suppliers=[dict(code=s['code'], name=s['name'], province=s['province'], country=s['country'],
                               tags=s['tags'], certs=s['certs'], cert_valid=s['cert_valid'], cap=s['cap'],
                               booked=s['booked'], moq=s['moq'], lead=s['lead'], qlo=s['qlo'], qhi=s['qhi'],
                               rating=s['rating'], status=s['status'], quals=s['quals'], notes=s['notes']) for s in S],
               results={k: dict(rows=ser_rows(k), cands=[r['s']['code'] for r in RESULTS[k]['cands']]) for k in RESULTS})
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)

# ============ 打印校验摘要 ============
print('=== P1 ===')
for r in RESULTS['P1']['cands']: print(' ', r['rank'], r['rec'], r['s']['code'], r['s']['name'], r['total'], r['subs'])
print('  落选归因:', {g: sum(1 for r in RESULTS['P1']['rows'] if r['first']==g) for g in GATES})
print('=== P2 ===')
for r in RESULTS['P2']['cands']: print(' ', r['rank'], r['rec'], r['s']['code'], r['s']['name'], r['total'], r['subs'])
print('  落选归因:', {g: sum(1 for r in RESULTS['P2']['rows'] if r['first']==g) for g in GATES})
print('=== P3 ===')
for r in RESULTS['P3']['cands']: print(' ', r['rank'], r['rec'], r['s']['code'], r['s']['name'], r['total'], r['subs'])
print('  落选归因:', {g: sum(1 for r in RESULTS['P3']['rows'] if r['first']==g) for g in GATES})
assert all(len(RESULTS[k]['cands']) == 3 for k in RESULTS), '每品类须恰好3家候选'
assert len(S) == 39
print('OK: attachments=%d deliverable written, suppliers=%d' % (len(os.listdir(ATT)), len(S)))
