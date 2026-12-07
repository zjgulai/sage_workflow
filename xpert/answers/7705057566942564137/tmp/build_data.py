#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057566942564137 · 供应商寻源工作流/核验供应商经营资质
场景：棉朵BloomBaby供应链中心对16家在供合作供应商开展2025年度资质复审。
基准日2025-11-01；复审维度AR-01~08（证书到期/变更申报/处罚/质量事故/交付/产能偏差/体系审核/客诉率）。
判定：红牌→终止、橙牌≥2→暂停、橙=1或黄≥3→限期整改、其余→继续合作（黄1~2标注关注）。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本确定性计算。
"""
import json, os, datetime
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

BASE_DATE = datetime.date(2025, 11, 1)
CERT_WARN_90 = 90    # 证书到期≤90天未续→橙
CERT_WARN_180 = 180  # ≤180天未续→黄
CAP_DEV_YELLOW = 20.0   # 产能申报偏差20~30%→黄
CAP_DEV_ORANGE = 30.0   # >30%→橙
OT_YELLOW_LO, OT_YELLOW_HI = 85.0, 90.0   # 交付率85~90→黄
OT_ORANGE = 85.0        # <85→橙
PPM_YELLOW = 3000       # 客诉PPM>3000→黄

def days_to(date_str):
    return (datetime.date.fromisoformat(date_str) - BASE_DATE).days

# ============ 16家在供供应商（附件02 台账数据源） ============
# 字段: code,name,cat,coop_since,iso,prod,bsci(三证有效期至),accidents,ontime,ppm,
#       change,penalty,cap_d,cap_v,nc,major_nc,notes
S = []
def sup(**kw): S.append(kw)

# ---- 继续合作组（全绿或黄≤2） ----
sup(code='SUP-21', name='恒康纸尿裤', cat='纸尿裤NB系列', coop_since='2023-04',
    iso='2028-06-30', prod='2029-03-31', bsci='2027-03-10', accidents=0, ontime=96.0, ppm=800,
    change='无变更', penalty='无', cap_d=50000, cap_v=50000, nc=0, major_nc=0,
    notes='现有合作SKU：NB-DB01/NB-DB02/NB-Pull；年度质量评级A')
sup(code='SUP-22', name='恒芯婴童制品', cat='母婴餐具/辅食器具', coop_since='2024-01',
    iso='2028-09-30', prod='2028-12-31', bsci='2027-06-15', accidents=0, ontime=95.0, ppm=1200,
    change='无变更', penalty='无', cap_d=8000, cap_v=8000, nc=0, major_nc=0,
    notes='现有合作SKU：BF-150/BF-250奶瓶')
sup(code='SUP-23', name='乐蓓奶瓶', cat='奶瓶/喂养', coop_since='2023-11',
    iso='2028-04-30', prod='2028-08-31', bsci='2027-01-20', accidents=0, ontime=88.0, ppm=2100,
    change='无变更', penalty='无', cap_d=12000, cap_v=12000, nc=1, major_nc=0,
    notes='现有合作SKU：BF-150/BF-250；交付率88%连续两季低于90%')
sup(code='SUP-24', name='安途婴儿车', cat='婴儿车BB系列', coop_since='2024-02',
    iso='2029-01-31', prod='2029-05-31', bsci='2027-09-10', accidents=0, ontime=94.0, ppm=600,
    change='无变更', penalty='无', cap_d=4500, cap_v=4500, nc=0, major_nc=0,
    notes='现有合作SKU：BB-1000/BB-1100；一供主力')
sup(code='SUP-25', name='康贝床品', cat='床品/床垫', coop_since='2023-08',
    iso='2028-07-31', prod='2028-10-31', bsci='2027-02-28', accidents=0, ontime=93.0, ppm=3200,
    change='无变更', penalty='无', cap_d=8000, cap_v=8000, nc=1, major_nc=0,
    notes='现有合作SKU：BS-4P床品4件套/CM-90护脊床垫；客诉PPM 3,200超阈值')
sup(code='SUP-26', name='智学玩具', cat='益智玩具', coop_since='2024-05',
    iso='2028-10-31', prod='2028-12-31', bsci='2027-08-20', accidents=1, ontime=89.0, ppm=1800,
    change='无变更', penalty='无', cap_d=15000, cap_v=15000, nc=0, major_nc=0,
    notes='现有合作SKU：TK-100/TK-Xmas；2025-08发生1次开胶质量事故已专项整改')
sup(code='SUP-27', name='洗护世家', cat='洗护/护理', coop_since='2023-06',
    iso='2029-03-31', prod='2029-06-30', bsci='2027-11-15', accidents=0, ontime=97.0, ppm=900,
    change='无变更', penalty='无', cap_d=10000, cap_v=10000, nc=0, major_nc=0,
    notes='现有合作SKU：BS-300洗发沐浴/CM-50护臀膏')
# ---- 限期整改组（橙=1 或 黄≥3） ----
sup(code='SUP-28', name='辅食大师', cat='辅食电器', coop_since='2023-09',
    iso='2028-05-31', prod='2026-03-31', bsci='2027-04-30', accidents=1, ontime=91.0, ppm=1500,
    change='无变更', penalty='无', cap_d=6000, cap_v=7320, nc=0, major_nc=0,
    notes='现有合作SKU：FM-02；CE证书2026-03-31到期未续；产能申报6000核验7320偏差22%')
sup(code='SUP-29', name='恒温水具', cat='水具/温奶器', coop_since='2024-03',
    iso='2028-12-31', prod='2029-04-30', bsci='2027-07-31', accidents=0, ontime=92.0, ppm=1100,
    change='未申报', penalty='无', cap_d=9000, cap_v=9000, nc=1, major_nc=0,
    notes='现有合作SKU：PT-03；2025-08实控人变更未申报（工商佐证）')
sup(code='SUP-30', name='软语家纺', cat='床品/收纳', coop_since='2023-07',
    iso='2028-08-31', prod='2026-03-01', bsci='2027-05-31', accidents=0, ontime=90.5, ppm=3500,
    change='无变更', penalty='无', cap_d=6000, cap_v=6000, nc=2, major_nc=0,
    notes='现有合作SKU：BS-4P；OEKO-TEX证书2026-03-01到期未续；客诉PPM 3,500；监督审核不符合项2个')
sup(code='SUP-31', name='视界智能', cat='婴童监控', coop_since='2024-06',
    iso='2028-11-30', prod='2029-01-31', bsci='2027-10-31', accidents=1, ontime=87.0, ppm=2400,
    change='无变更', penalty='无', cap_d=3000, cap_v=3840, nc=0, major_nc=0,
    notes='现有合作SKU：TP-02体温计（ODM）；产能申报3000核验3840偏差28%；交付率87%')
# ---- 暂停合作组（橙≥2） ----
sup(code='SUP-32', name='明眸科技', cat='辅食电器/监控', coop_since='2024-01',
    iso='2028-03-31', prod='2026-01-30', bsci='2027-02-28', accidents=2, ontime=90.0, ppm=1900,
    change='无变更', penalty='无', cap_d=3400, cap_v=3400, nc=2, major_nc=1,
    notes='历史合作SKU：FM-02备选；FCC证书2026-01-30到期未提交续证；近12月质量事故2次')
sup(code='SUP-33', name='智联天下', cat='儿童手表/安防', coop_since='2023-12',
    iso='2028-05-31', prod='2028-09-30', bsci='2027-04-30', accidents=0, ontime=82.0, ppm=1600,
    change='无变更', penalty='无', cap_d=4000, cap_v=4000, nc=1, major_nc=1,
    notes='历史合作SKU：TP-02早期供应商；准时交货率82%；监督审核重大不符合项1个（固件追溯缺失）')
sup(code='SUP-34', name='童颜服饰', cat='婴童服饰', coop_since='2023-10',
    iso='2028-06-30', prod='2028-09-30', bsci='2027-06-30', accidents=2, ontime=84.0, ppm=2800,
    change='无变更', penalty='无', cap_d=20000, cap_v=20000, nc=0, major_nc=0,
    notes='现有合作SKU：CM-Winter冬装；准时交货率84%；近12月质量事故2次（缝制/染色）')
sup(code='SUP-35', name='安泊睡袋', cat='睡袋/床品', coop_since='2024-04',
    iso='2028-07-31', prod='2025-12-31', bsci='2027-01-31', accidents=0, ontime=91.0, ppm=1300,
    change='无变更', penalty='无', cap_d=7000, cap_v=9450, nc=1, major_nc=0,
    notes='季节性供应商；EN16890证书2025-12-31到期未续；产能申报7000核验9450偏差35%')
# ---- 终止合作组（红≥1） ----
sup(code='SUP-36', name='康尼背带', cat='背带/服饰', coop_since='2022-05',
    iso='2025-09-30', prod='2028-01-31', bsci='2026-08-31', accidents=0, ontime=89.0, ppm=2200,
    change='无变更', penalty='无', cap_d=5000, cap_v=5000, nc=0, major_nc=0,
    notes='现有合作SKU：HT-01婴儿背带；ISO9001证书2025-09-30已过期未续（红牌）')

# ============ AR-01~08 复审规则（附件03 数据源） ============
AR_RULES = [
 ('AR-01','证书到期预警','取ISO9001/产品认证/社会责任报告三证中最早有效期至，与基准日2025-11-01之差：已过期→红；≤90天→橙；≤180天→黄；>180天→绿','证照时效'),
 ('AR-02','重大变更申报','实控人/经营范围/产能变更>30%须申报：未申报→橙；已申报或无变更→绿','合规申报'),
 ('AR-03','行政处罚复核','近12月重大处罚（单笔≥10万元或停产整顿）未整改→红；一般处罚→黄；无→绿','合规记录'),
 ('AR-04','质量事故','近12月质量事故：≥3次→红；=2次→橙；=1次→黄；0→绿','质量记录'),
 ('AR-05','交付指标','准时交货率：<85%→橙；85%~90%→黄；≥90%→绿','交付绩效'),
 ('AR-06','产能申报偏差','|核验产能-申报产能|÷申报产能：>30%→橙；20%~30%→黄；≤20%→绿','产能核验'),
 ('AR-07','体系审核','年度监督审核：重大不符合项≥1→橙；一般不符合项1~2个→黄；0→绿','审核结果'),
 ('AR-08','客诉率','近12月客诉PPM：>3,000→黄；≤3,000→绿','客诉数据'),
]
FLAG_ORDER = {'红': 3, '橙': 2, '黄': 1, '绿': 0}

def eval_supplier(s):
    """返回 {AR: flag, flags[list], outcome}"""
    flags = {}
    # AR-01 证书到期（取三证最早）
    earliest = min(s['iso'], s['prod'], s['bsci'])
    dd = days_to(earliest)
    s['_earliest_cert'] = earliest; s['_earliest_days'] = dd
    if dd < 0: flags['AR-01'] = '红'
    elif dd <= CERT_WARN_90: flags['AR-01'] = '橙'
    elif dd <= CERT_WARN_180: flags['AR-01'] = '黄'
    else: flags['AR-01'] = '绿'
    # AR-02
    flags['AR-02'] = '橙' if s['change'] == '未申报' else '绿'
    # AR-03
    flags['AR-03'] = {'无': '绿', '一般': '黄', '重大未整改': '红'}[s['penalty']]
    # AR-04
    flags['AR-04'] = '红' if s['accidents'] >= 3 else ('橙' if s['accidents'] == 2 else ('黄' if s['accidents'] == 1 else '绿'))
    # AR-05
    flags['AR-05'] = '橙' if s['ontime'] < OT_ORANGE else ('黄' if s['ontime'] < 90.0 else '绿')
    # AR-06
    dev = abs(s['cap_v'] - s['cap_d']) / s['cap_d'] * 100
    s['_cap_dev'] = round(dev, 1)
    flags['AR-06'] = '橙' if dev > CAP_DEV_ORANGE else ('黄' if dev > CAP_DEV_YELLOW else '绿')
    # AR-07
    flags['AR-07'] = '橙' if s['major_nc'] >= 1 else ('黄' if s['nc'] >= 1 else '绿')
    # AR-08
    flags['AR-08'] = '黄' if s['ppm'] > PPM_YELLOW else '绿'
    # 综合判定
    lv = [flags[a] for a in flags]
    n_red = lv.count('红'); n_orange = lv.count('橙'); n_yellow = lv.count('黄')
    if n_red >= 1: outcome = '终止合作'
    elif n_orange >= 2: outcome = '暂停合作'
    elif n_orange == 1 or n_yellow >= 3: outcome = '限期整改'
    else: outcome = '继续合作'
    watch = (n_yellow >= 1) and outcome == '继续合作'
    return flags, outcome, watch, n_red, n_orange, n_yellow

# ============ 执行复审 ============
RESULTS = {}
for s in S:
    flags, outcome, watch, nr, no, ny = eval_supplier(s)
    RESULTS[s['code']] = dict(flags=flags, outcome=outcome, watch=watch,
                              n_red=nr, n_orange=no, n_yellow=ny)

from collections import Counter
oc = Counter(r['outcome'] for r in RESULTS.values())
print('复审结论分布:', dict(oc))
for s in S:
    r = RESULTS[s['code']]
    trig = [f'{a}={r["flags"][a]}' for a in r['flags'] if r['flags'][a] != '绿']
    print(s['code'], s['name'], r['outcome'], ('关注' if r['watch'] else ''), '|', ','.join(trig),
          '| earliest', s['_earliest_cert'], s['_earliest_days'], 'd | capdev', s['_cap_dev'])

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

OUT_CN = {'继续合作': '继续合作', '限期整改': '限期整改', '暂停合作': '暂停合作', '终止合作': '终止合作'}
FLAG_CN = {'绿': '绿', '黄': '黄', '橙': '橙', '红': '红'}

# ---------- 附件01 复审方案 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '复审方案'
hdr = ['项目要素', '内容', '说明']
data = [
 ['项目编号', 'SUP-REVIEW-2025', '供应链中心年度供应商资质复审'],
 ['复审对象', '在供合作供应商16家', '附件02台账全量；黑名单/已终止供应商不在复审范围'],
 ['基准日', '2025-11-01', '全部时效与期间指标以此日为基准'],
 ['复审维度', 'AR-01~08共8项', '证书到期/变更申报/行政处罚/质量事故/交付/产能偏差/体系审核/客诉率'],
 ['判定等级', '绿/黄/橙/红四级旗标', '每项复审维度独立打旗标，再综合判定合作结论'],
 ['合作结论', '继续合作/限期整改/暂停合作/终止合作', '综合规则见附件03'],
 ['整改期限', '限期整改30天', '黄牌/橙牌=1情形限期30天（至2025-12-01）提交整改证据'],
 ['复审依据', '资质台账+证书日历+监督审核摘要+佐证信息', '附件02~05'],
 ['输出要求', '《在供供应商2025年度资质复审报告》', '结论总表/逐项明细/到期预警/分级统计/口径说明'],
]
style_sheet(ws, hdr, data, [14, 30, 70],
 '棉朵BloomBaby · 供应链中心 · 附件01 在供供应商2025年度资质复审方案（基准日2025-11-01）',
 notes=['口径说明：①复审覆盖全部在供合作供应商，不抽样；②近12月=2024-11-01~2025-10-31；③整改期限30天统一为2025-12-01；④复审结论供采购委员会季度评审使用。'])
# Sheet2 判定规则速览
ws2 = wb.create_sheet('判定规则速览')
hdr2 = ['层级', '规则', '说明']
data2 = [
 ['单项旗标', '绿/黄/橙/红', '每项AR维度独立判定，红>橙>黄>绿'],
 ['终止合作', '任一维度红旗', '证书过期未续/质量事故≥3次/重大处罚未整改'],
 ['暂停合作', '橙旗≥2项', '或橙=1且黄≥3（本方案未采用，见附件03综合规则）'],
 ['限期整改', '橙=1 或 黄≥3', '限期30天提交整改证据，逾期升级'],
 ['继续合作', '其余情形', '黄旗1~2项标注"关注"纳入季度跟踪'],
]
style_sheet(ws2, hdr2, data2, [16, 30, 70],
 '棉朵BloomBaby · 复审判定规则速览（详见附件03）')
wb.save(os.path.join(ATT, '附件01_年度资质复审方案.xlsx'))

# ---------- 附件02 在供供应商资质台账 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '资质台账'
hdr = ['供应商编码', '供应商名称', '供应品类', '合作起始', 'ISO9001有效期至', '产品认证有效期至',
       'BSCI/SEDEX有效期至', '近12月质量事故(次)', '准时交货率(%)', '客诉PPM',
       '重大变更申报', '近12月行政处罚', '产能申报(月)', '产能核验(月)',
       '监督审核不符合项(个)', '其中重大(个)', '年度质量评级', '备注']
data = []
for s in S:
    data.append([s['code'], s['name'], s['cat'], s['coop_since'], s['iso'], s['prod'], s['bsci'],
                 s['accidents'], s['ontime'], s['ppm'], s['change'], s['penalty'],
                 s['cap_d'], s['cap_v'], s['nc'], s['major_nc'], s.get('rating', '—'), s['notes']])
style_sheet(ws, hdr, data, [10, 14, 16, 10, 12, 12, 13, 14, 12, 9, 12, 14, 12, 12, 16, 12, 16],
 '棉朵BloomBaby · SUP-REVIEW-2025 · 附件02 在供供应商资质台账（16家，基准日2025-11-01）',
 notes=['口径说明：①三证有效期至=ISO9001/产品认证/BSCI或SEDEX报告有效期（BSCI按审核日起24个月）；②近12月=2024-11-01~2025-10-31；③产能申报=供应商年度申报产能，产能核验=我方年度核验值；④重大变更=实控人/经营范围/产能变更>30%；⑤行政处罚分级：无/一般（单笔<10万）/重大未整改（≥10万或停产）；⑥监督审核不符合项含一般与重大，重大单列。'])
wb.save(os.path.join(ATT, '附件02_在供供应商资质台账.xlsx'))

# ---------- 附件03 复审判定规则 AR-01~08 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '复审判定规则'
hdr = ['规则编号', '复审维度', '判定标准（绿/黄/橙/红）', '类别']
data = [[a, b, c, d] for a, b, c, d in AR_RULES]
style_sheet(ws, hdr, data, [10, 16, 90, 12],
 '棉朵BloomBaby · SUP-REVIEW-2025 · 附件03 年度资质复审判定规则 AR-01~08（基准日2025-11-01）',
 notes=['口径说明：①AR-01取ISO9001/产品认证/BSCI三证中最早有效期至计算剩余天数；②AR-06产能偏差=|核验-申报|÷申报×100%；③综合判定：任一红→终止；橙≥2→暂停；橙=1或黄≥3→限期整改（30天）；其余→继续合作，黄1~2项标注关注；④所有阈值为公司统一标准，项目不得另设。'])
# Sheet2 综合判定规则
ws2 = wb.create_sheet('综合判定规则')
hdr2 = ['合作结论', '触发条件', '后续动作', '时限']
data2 = [
 ['终止合作', '任一AR维度红旗', '终止新订单、清退在库、启动替代供应商寻源；保留质量追溯记录', '立即执行'],
 ['暂停合作', '橙旗≥2项', '暂停新PO与样品寄送；限期30天提交整改证据，复审通过后恢复', '30天（至2025-12-01）'],
 ['限期整改', '橙=1 或 黄≥3', '发出整改通知书，限期30天提交证据（续证/整改报告/申报补正）', '30天（至2025-12-01）'],
 ['继续合作', '其余情形', '维持合作；黄旗1~2项标注"关注"纳入季度跟踪', '按季度复查'],
]
style_sheet(ws2, hdr2, data2, [14, 30, 70, 18],
 '棉朵BloomBaby · 复审综合判定与后续动作')
wb.save(os.path.join(ATT, '附件03_复审判定规则AR-01-08.xlsx'))

# ---------- 附件04 证书到期日历 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '证书到期日历'
hdr = ['供应商编码', '供应商名称', '证书类型', '有效期至', '距基准日天数', '预警档', '续证状态']
data = []
CERT_LABEL = {'iso': 'ISO9001', 'prod': '产品认证', 'bsci': 'BSCI/SEDEX'}
for s in S:
    r = RESULTS[s['code']]
    for k, lab in CERT_LABEL.items():
        val = s[k]; dd = days_to(val)
        if dd < 0: warn = '已过期'
        elif dd <= 90: warn = '90天内到期'
        elif dd <= 180: warn = '180天内到期'
        else: warn = '正常'
        renew = '未提交续证' if (dd <= 180 and dd >= 0) else ('已过期未续' if dd < 0 else '—')
        data.append([s['code'], s['name'], lab, val, dd, warn, renew])
style_sheet(ws, hdr, data, [10, 14, 14, 12, 12, 12, 14],
 '棉朵BloomBaby · SUP-REVIEW-2025 · 附件04 证书到期日历（基准日2025-11-01）',
 notes=['口径说明：①距基准日天数=有效期至-2025-11-01；②预警档：已过期/≤90天/≤180天/>180天；③续证状态由供应商申报+我方跟踪记录确认；④本表为AR-01判定的明细依据。'])
wb.save(os.path.join(ATT, '附件04_证书到期日历.xlsx'))

# ---------- 附件05 年度监督审核摘要 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '监督审核摘要'
hdr = ['供应商编码', '供应商名称', '审核机构', '审核日期', '一般不符合项(个)', '重大不符合项(个)', '主要不符合描述', '整改状态']
AUDIT = {
 'SUP-21': ('SGS', '2025-05-12', 0, 0, '—', '无不符合项'),
 'SUP-22': ('BV', '2025-06-20', 0, 0, '—', '无不符合项'),
 'SUP-23': ('SGS', '2025-04-15', 1, 0, '来料检验记录不完整', '已整改关闭'),
 'SUP-24': ('TUV', '2025-07-08', 0, 0, '—', '无不符合项'),
 'SUP-25': ('BV', '2025-03-25', 1, 0, '客诉处理台账缺失', '已整改关闭'),
 'SUP-26': ('SGS', '2025-08-11', 0, 0, '—（8月开胶事故已专项整改并复盘）', '无不符合项'),
 'SUP-27': ('TUV', '2025-09-02', 0, 0, '—', '无不符合项'),
 'SUP-28': ('BV', '2025-05-30', 0, 0, '—', '无不符合项'),
 'SUP-29': ('SGS', '2025-06-18', 1, 0, '变更管理流程未覆盖实控人变更', '整改中'),
 'SUP-30': ('TUV', '2025-07-22', 2, 0, '色牢度抽检记录缺失；退货流程未书面化', '整改中'),
 'SUP-31': ('BV', '2025-08-29', 0, 0, '—', '无不符合项'),
 'SUP-32': ('SGS', '2025-04-08', 1, 1, '来料检验记录不完整；固件版本追溯缺失（重大）', '重大项整改中'),
 'SUP-33': ('TUV', '2025-05-19', 0, 1, '出货检验放行记录不完整（重大）', '重大项整改中'),
 'SUP-34': ('BV', '2025-06-27', 0, 0, '—', '无不符合项'),
 'SUP-35': ('SGS', '2025-07-14', 1, 0, '原材料批次记录不完整', '已整改关闭'),
 'SUP-36': ('TUV', '2024-10-15', 1, 0, '管理评审记录过期（审核超期未复审）', '未复审'),
}
data = []
for s in S:
    a = AUDIT[s['code']]
    data.append([s['code'], s['name'], a[0], a[1], a[2], a[3], a[4], a[5]])
style_sheet(ws, hdr, data, [10, 14, 10, 12, 16, 16, 46, 14],
 '棉朵BloomBaby · SUP-REVIEW-2025 · 附件05 年度监督审核摘要（SGS/BV/TUV，2025年度）',
 notes=['口径说明：①监督审核=我方委托第三方对供应商质量体系的年度审核；②一般不符合项=程序性偏差，重大不符合项=体系性缺失或影响产品安全/合规；③SUP-36康尼背带2024-10审核后未复审，台账nc按0计但备注标注；④本表为AR-07判定依据。'])
wb.save(os.path.join(ATT, '附件05_年度监督审核摘要.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
# Sheet1 复审结论总表
ws = wb.active; ws.title = '复审结论总表'
hdr = ['供应商编码', '供应商名称', '供应品类', '合作起始', '合作结论', '关注标记', '触发项（非绿旗标）', '最早证书到期', '剩余天数', '整改/后续要求']
data = []
ACTION = {
 '继续合作': '维持合作；黄旗项纳入季度跟踪',
 '限期整改': '发出整改通知书，限期30天（至2025-12-01）提交整改证据',
 '暂停合作': '暂停新PO与样品寄送，限期30天提交整改证据，复审通过后恢复',
 '终止合作': '终止新订单、清退在库、启动替代供应商寻源',
}
for s in S:
    r = RESULTS[s['code']]
    trig = '、'.join(f'{a}({r["flags"][a]})' for a in ['AR-01','AR-02','AR-03','AR-04','AR-05','AR-06','AR-07','AR-08'] if r['flags'][a] != '绿')
    data.append([s['code'], s['name'], s['cat'], s['coop_since'], r['outcome'],
                 '关注' if r['watch'] else '—', trig or '全部绿旗',
                 s['_earliest_cert'], s['_earliest_days'], ACTION[r['outcome']]])
# 合计行
tot = f"继续合作{oc['继续合作']}家（含关注{sum(1 for r in RESULTS.values() if r['watch'])}家）/限期整改{oc['限期整改']}家/暂停合作{oc['暂停合作']}家/终止合作{oc['终止合作']}家"
data.append(['合计', '16家', '—', '—', tot, '—', '—', '—', '—', '—'])
style_sheet(ws, hdr, data, [10, 14, 16, 10, 30, 8, 44, 12, 10, 52],
 '棉朵BloomBaby · 在供供应商2025年度资质复审报告 · 复审结论总表（基准日2025-11-01）',
 notes=['口径说明：①合作结论按附件03综合规则：红≥1→终止、橙≥2→暂停、橙=1或黄≥3→限期整改、其余→继续合作；②黄旗1~2项标注"关注"纳入季度跟踪；③触发项列出全部非绿旗标及其级别。'])
# Sheet2 逐项复审明细
ws2 = wb.create_sheet('逐项复审明细')
hdr2 = ['供应商编码', '供应商名称'] + [a for a,_,_,_ in AR_RULES] + ['红', '橙', '黄', '绿', '合作结论']
data2 = []
for s in S:
    r = RESULTS[s['code']]
    lv = [r['flags'][a] for a in r['flags']]
    data2.append([s['code'], s['name']] + [r['flags'][a] for a in r['flags']]
                 + [lv.count('红'), lv.count('橙'), lv.count('黄'), lv.count('绿'), r['outcome']])
style_sheet(ws2, hdr2, data2, [10, 14] + [8]*8 + [6,6,6,6,12],
 '棉朵BloomBaby · 逐项复审明细（16家×AR-01~08旗标）',
 notes=['口径说明：旗标绿/黄/橙/红对应附件03判定标准；综合结论按附件03规则计算。'])
# Sheet3 到期预警清单
ws3 = wb.create_sheet('到期预警清单')
hdr3 = ['供应商编码', '供应商名称', '最早证书', '有效期至', '剩余天数', '预警档', '处置建议']
data3 = []
ADVICE = {
 '已过期': '立即停供评估，启动替代供应商寻源（AR-01红牌）',
 '90天内到期': '限期提交续证受理回执，逾期未取得新证暂停合作',
 '180天内到期': '列入续证跟踪清单，90天内未提交续证升级橙牌',
 '正常': '常规年度跟踪',
}
CERT_NAME = {'iso': 'ISO9001', 'prod': '产品认证', 'bsci': 'BSCI/SEDEX'}
for s in sorted(S, key=lambda x: x['_earliest_days']):
    dd = s['_earliest_days']
    if dd < 0: warn = '已过期'
    elif dd <= 90: warn = '90天内到期'
    elif dd <= 180: warn = '180天内到期'
    else: warn = '正常'
    earliest_key = min(('iso', 'prod', 'bsci'), key=lambda k: s[k])
    data3.append([s['code'], s['name'], CERT_NAME[earliest_key],
                  s[earliest_key], dd, warn, ADVICE[warn]])
style_sheet(ws3, hdr3, data3, [10, 14, 12, 12, 10, 12, 56],
 '棉朵BloomBaby · 证书到期预警清单（按剩余天数升序，基准日2025-11-01）',
 notes=['口径说明：①最早证书=ISO9001/产品认证/BSCI三证中有效期至最早者；②预警档与AR-01一致：已过期→红、≤90天→橙、≤180天→黄、>180天→绿；③本清单为续证管理行动入口。'])
# Sheet4 分级统计与整改要求
ws4 = wb.create_sheet('分级统计与整改要求')
hdr4 = ['统计项', '数值', '说明']
ar_flag_counts = {a: Counter(r['flags'][a] for r in RESULTS.values()) for a,_,_,_ in AR_RULES}
data4 = [
 ['复审对象总数', '16家', '在供合作供应商全量'],
 ['继续合作', f"{oc['继续合作']}家（含关注{sum(1 for r in RESULTS.values() if r['watch'])}家）", '黄旗1~2项标注关注'],
 ['限期整改', f"{oc['限期整改']}家", '30天整改期至2025-12-01'],
 ['暂停合作', f"{oc['暂停合作']}家", '暂停新PO，30天整改复审'],
 ['终止合作', f"{oc['终止合作']}家", '立即执行清退程序'],
 ['——各维度旗标分布（分母=16家）——', '—', '—'],
]
for a, name, rule, cat in AR_RULES:
    c = ar_flag_counts[a]
    data4.append([f'{a} {name}', f"红{c['红']}/橙{c['橙']}/黄{c['黄']}/绿{c['绿']}", '一维度一旗标'])
data4 += [
 ['——重点风险项——', '—', '—'],
 ['证书90天内到期未续', '2家（SUP-32明眸/SUP-35安泊）', 'AR-01橙旗'],
 ['证书180天内到期未续', '2家（SUP-28辅食/SUP-30软语）', 'AR-01黄旗'],
 ['证书已过期', '1家（SUP-36康尼）', 'AR-01红旗→终止'],
 ['产能申报偏差>20%', '3家（SUP-28/31/35）', 'AR-06'],
 ['准时交货率<90%', '5家（SUP-23/26/31/33/34）', 'AR-05'],
 ['重大变更未申报', '1家（SUP-29恒温水具）', 'AR-02'],
]
style_sheet(ws4, hdr4, data4, [40, 40, 40],
 '棉朵BloomBaby · 分级统计与重点风险项（分母=16家）',
 notes=['口径说明：①旗标分布按AR-01~08逐维统计，一家可多维触发；②重点风险项为本期复审需管理层关注的集中问题。'])
# Sheet5 口径与局限
ws5 = wb.create_sheet('口径与局限')
hdr5 = ['序号', '口径/局限说明']
data5 = [
 ['1', '全部判定按附件03 AR-01~08执行：单项旗标绿/黄/橙/红，综合规则=红≥1终止、橙≥2暂停、橙=1或黄≥3限期整改、其余继续合作。'],
 ['2', 'AR-01取ISO9001/产品认证/BSCI三证中最早有效期至；证书有效期至<基准日判已过期（红），≤90天橙，≤180天黄，>180天绿。'],
 ['3', '近12月=2024-11-01~2025-10-31；产能偏差=|核验-申报|÷申报×100%；客诉PPM为近12月口径。'],
 ['4', 'SUP-36康尼背带2024-10审核后未复审，其nc按台账0计但备注标注；ISO9001已过期触发红牌终止。'],
 ['5', '限期整改/暂停合作均以2025-12-01为整改证据截止日，逾期未通过复审自动升级一档（整改→暂停、暂停→终止评估）。'],
 ['6', '本报告仅覆盖资质复审维度，不含价格/交期商务评分；商务条款复审另行进行。'],
]
style_sheet(ws5, hdr5, data5, [8, 110],
 '棉朵BloomBaby · 复审口径与局限说明')
wb.save(os.path.join(DEL, '在供供应商2025年度资质复审报告.xlsx'))

# ---------- derived.json ----------
def ser(s):
    r = RESULTS[s['code']]
    return dict(code=s['code'], name=s['name'], cat=s['cat'], coop_since=s['coop_since'],
                iso=s['iso'], prod=s['prod'], bsci=s['bsci'], accidents=s['accidents'],
                ontime=s['ontime'], ppm=s['ppm'], change=s['change'], penalty=s['penalty'],
                cap_d=s['cap_d'], cap_v=s['cap_v'], cap_dev=s['_cap_dev'], nc=s['nc'],
                major_nc=s['major_nc'], notes=s['notes'],
                earliest_cert=s['_earliest_cert'], earliest_days=s['_earliest_days'],
                flags=r['flags'], outcome=r['outcome'], watch=r['watch'],
                n_red=r['n_red'], n_orange=r['n_orange'], n_yellow=r['n_yellow'])

derived = dict(
    base_date='2025-11-01', thresholds=dict(cert90=CERT_WARN_90, cert180=CERT_WARN_180,
        cap_dev_yellow=CAP_DEV_YELLOW, cap_dev_orange=CAP_DEV_ORANGE,
        ot_yellow=(OT_YELLOW_LO, OT_YELLOW_HI), ot_orange=OT_ORANGE, ppm_yellow=PPM_YELLOW),
    ar_rules=[dict(code=a, name=b, rule=c, cat=d) for a, b, c, d in AR_RULES],
    suppliers=[ser(s) for s in S],
    outcome_counts=dict(oc), watch_count=sum(1 for r in RESULTS.values() if r['watch']),
    ar_flag_counts={a: dict(Counter(r['flags'][a] for r in RESULTS.values())) for a,_,_,_ in AR_RULES},
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK files:', sorted(os.listdir(ATT)), '| del:', os.listdir(DEL))
assert oc['继续合作'] == 7 and oc['限期整改'] == 4 and oc['暂停合作'] == 4 and oc['终止合作'] == 1, oc
print('outcome dist OK')
