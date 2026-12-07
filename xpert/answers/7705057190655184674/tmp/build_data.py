#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057190655184674 · 供应商寻源工作流/核验供应商经营资质
场景：棉朵BloomBaby 2026欧洲站「纸尿裤NB-DB01二供」资质核验阶段。
14家通过初筛的候选供应商提交资质包，采购专员按QV-01~11逐项核验，
输出《NB-DB01欧洲站二供供应商资质核验报告》。基准日2025-11-01。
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
CERT_FLOOR = '2026-06-30'      # 证书有效期下限（覆盖首批交付期）
BSCI_MAX_MONTHS = 24          # 社会责任报告有效期（月）
FIN_MIN_CAP = 1000            # 注册资本下限(万元)
FIN_MIN_INSURED = 100         # 参保人数下限
FIN_MAX_DEBT = 70.0           # 资产负债率上限(%)
CONSIST_TOL = 0.20            # QV-10申报vs工商公示差异容忍(20%)
GRACE_DAYS = 30               # B类补正期限(天)

def d(s): return datetime.date.fromisoformat(s)
def months_between(d1, d2):
    return (d2.year - d1.year) * 12 + (d2.month - d1.month) - (1 if d2.day < d1.day else 0)

# ============ 14家候选供应商资质申报（附件02 数据源） ============
# 字段: code,name,prov,tags,license_valid,founded,reg_capital,insured,scope,
#       iso9001_valid,bbsied,bbsirenew,oeko_valid,en1400_valid,skin,reach,
#       customs,origin,revenue,debt_ratio,rating,status,notes
S = []
def sup(**kw): S.append(kw)

# ---- A类（全部通过） ----
sup(code='SUP-01', name='恒康纸尿裤', prov='江苏', tags='纸尿裤/卫生用品',
    license_valid='2030-05-20', founded='2016-03-15', reg_capital=20000, insured=800,
    scope='无纺布制品、纸尿裤、卫生巾、护理用品制造',
    iso9001_valid='2028-06-30', bbsied='2025-03-10', bbsirenew=False,
    oeko_valid='2028-12-31', en1400_valid='2029-03-31', skin='有', reach='有',
    customs='有效', origin='可', revenue=260000, debt_ratio=42.0,
    rating='A', status='现有合作', notes='现有合作SKU：NB-DB01/NB-DB02/NB-Pull')
sup(code='SUP-02', name='可靠卫生用品', prov='安徽', tags='纸尿裤/无纺布',
    license_valid='2029-11-30', founded='2017-08-20', reg_capital=8000, insured=320,
    scope='无纺布、纸尿裤、卫生用品生产与销售',
    iso9001_valid='2028-09-15', bbsied='2024-11-20', bbsirenew=False,
    oeko_valid='2028-06-30', en1400_valid='2028-09-30', skin='有', reach='有',
    customs='有效', origin='可', revenue=95000, debt_ratio=48.0,
    rating='A', status='已合作', notes='历史合作婴儿湿巾，质量评级A')
sup(code='SUP-03', name='益优无纺', prov='温州', tags='无纺布/卫生用品',
    license_valid='2031-02-14', founded='2018-01-10', reg_capital=5000, insured=210,
    scope='无纺布制品、卫生用品、医疗敷料制造',
    iso9001_valid='2029-03-31', bbsied='2025-06-15', bbsirenew=False,
    oeko_valid='2028-10-31', en1400_valid='2029-01-31', skin='有', reach='有',
    customs='有效', origin='可', revenue=68000, debt_ratio=55.0,
    rating='B', status='未合作', notes='无纺布基材自供，成本结构优')
# ---- B类（硬性全过+补正项触发） ----
sup(code='SUP-04', name='洁柔无纺', prov='绍兴', tags='无纺布/卫生用品',
    license_valid='2029-08-01', founded='2017-05-18', reg_capital=6000, insured=260,
    scope='无纺布制品、纸尿裤、卫生用品制造',
    iso9001_valid='2028-12-31', bbsied='2025-01-15', bbsirenew=False,
    oeko_valid='2026-02-28', en1400_valid='2028-04-30', skin='有', reach='有',
    customs='有效', origin='可', revenue=72000, debt_ratio=50.0,
    rating='B', status='未合作', notes='OEKO-TEX证书2026-02-28到期，已提交续期申请')
sup(code='SUP-05', name='美婴护理', prov='广州', tags='纸尿裤/护理用品',
    license_valid='2030-03-25', founded='2016-11-08', reg_capital=12000, insured=120,
    scope='纸尿裤、护理用品、卫生用品制造',
    iso9001_valid='2028-07-20', bbsied='2025-04-22', bbsirenew=False,
    oeko_valid='2028-08-31', en1400_valid='2028-11-30', skin='有', reach='有',
    customs='有效', origin='可', revenue=110000, debt_ratio=46.0,
    rating='B', status='已合作', notes='申报参保120人，工商公示95人')
sup(code='SUP-06', name='洁立卫生', prov='潍坊', tags='纸尿裤/无纺布',
    license_valid='2029-09-30', founded='2018-06-12', reg_capital=4500, insured=180,
    scope='无纺布、纸尿裤、卫生用品生产',
    iso9001_valid='2026-05-31', bbsied='2025-05-10', bbsirenew=False,
    oeko_valid='2028-05-31', en1400_valid='2028-08-31', skin='有', reach='有',
    customs='有效', origin='可', revenue=58000, debt_ratio=52.0,
    rating='B', status='未合作', notes='ISO9001证书2026-05-31到期，未提交续期')
sup(code='SUP-07', name='卫康健康', prov='金华', tags='卫生用品/无纺布',
    license_valid='2029-12-01', founded='2017-09-25', reg_capital=900, insured=150,
    scope='卫生用品、无纺布制品、护理用品制造',
    iso9001_valid='2028-10-31', bbsied='2023-09-15', bbsirenew=True,
    oeko_valid='2028-03-31', en1400_valid='2028-06-30', skin='有', reach='有',
    customs='有效', origin='可', revenue=41000, debt_ratio=58.0,
    rating='C', status='未合作', notes='注册资本900万<1,000万下限；BSCI报告25个月已提交补审计划')
# ---- C类（硬性项失败） ----
sup(code='SUP-08', name='安尔康护理', prov='沧州', tags='纸尿裤/卫生用品',
    license_valid='2030-01-15', founded='2016-07-30', reg_capital=7000, insured=280,
    scope='纸尿裤、卫生用品、护理用品制造',
    iso9001_valid='2028-05-31', bbsied='2025-03-20', bbsirenew=False,
    oeko_valid='2028-09-30', en1400_valid='2025-08-31', skin='有', reach='有',
    customs='有效', origin='可', revenue=66000, debt_ratio=49.0,
    rating='B', status='未合作', notes='EN1400证书2025-08-31已过期未续')
sup(code='SUP-09', name='博斯特无纺', prov='南通', tags='无纺布/卫生用品',
    license_valid='2029-04-18', founded='2023-06-01', reg_capital=3000, insured=90,
    scope='无纺布制品、卫生用品制造',
    iso9001_valid='2028-11-30', bbsied='2025-07-08', bbsirenew=False,
    oeko_valid='2028-07-31', en1400_valid='2028-10-31', skin='有', reach='有',
    customs='有效', origin='可', revenue=22000, debt_ratio=61.0,
    rating='C', status='未合作', notes='成立2022-05-20，至基准日不足3年')
sup(code='SUP-10', name='天然卫材', prov='成都', tags='纸尿裤/卫生用品',
    license_valid='2030-06-30', founded='2015-12-01', reg_capital=15000, insured=450,
    scope='纸尿裤、卫生用品、护理用品制造',
    iso9001_valid='2028-12-31', bbsied=None, bbsirenew=False,
    oeko_valid='2028-11-30', en1400_valid='2029-02-28', skin='有', reach='有',
    customs='有效', origin='可', revenue=150000, debt_ratio=38.0,
    rating='A', status='未合作', notes='无BSCI/SEDEX社会责任审核报告')
sup(code='SUP-11', name='康舒宝', prov='厦门', tags='纸尿裤/卫生用品',
    license_valid='2029-07-22', founded='2017-02-14', reg_capital=6500, insured=240,
    scope='纸尿裤、卫生用品制造',
    iso9001_valid='2028-08-31', bbsied='2025-05-30', bbsirenew=False,
    oeko_valid='2028-10-31', en1400_valid='2028-12-31', skin='有', reach='有',
    customs='注销', origin='不可', revenue=54000, debt_ratio=51.0,
    rating='B', status='未合作', notes='海关备案已注销，无法办理原产地证')
sup(code='SUP-12', name='爱倍初护理', prov='杭州', tags='纸尿裤/护理用品',
    license_valid='2029-10-11', founded='2018-04-05', reg_capital=5500, insured=190,
    scope='纸尿裤、护理用品、卫生用品制造',
    iso9001_valid='2025-09-30', bbsied='2025-08-15', bbsirenew=False,
    oeko_valid='2028-06-30', en1400_valid='2028-09-30', skin='有', reach='有',
    customs='有效', origin='可', revenue=47000, debt_ratio=57.0,
    rating='C', status='未合作', notes='ISO9001证书2025-09-30已过期')
sup(code='SUP-13', name='顺洁卫生', prov='佛山', tags='卫生用品/无纺布',
    license_valid='2030-02-28', founded='2016-09-19', reg_capital=4200, insured=230,
    scope='无纺布制品、卫生巾、护理用品制造',
    iso9001_valid='2028-04-30', bbsied='2025-06-30', bbsirenew=False,
    oeko_valid='2028-08-31', en1400_valid='2028-11-30', skin='有', reach='有',
    customs='有效', origin='可', revenue=39000, debt_ratio=53.0,
    rating='B', status='未合作', notes='经营范围不含"纸尿裤"品类（工商公示）')
sup(code='SUP-14', name='美晨护理', prov='北京', tags='纸尿裤/卫生用品',
    license_valid='2030-08-08', founded='2017-11-22', reg_capital=9000, insured=310,
    scope='纸尿裤、卫生用品、护理用品制造',
    iso9001_valid='2028-06-30', bbsied='2025-09-10', bbsirenew=False,
    oeko_valid='2028-12-31', en1400_valid='2029-01-31', skin='有', reach='有',
    customs='有效', origin='可', revenue=88000, debt_ratio=44.0,
    rating='A', status='未合作', notes='OEKO-TEX证书编号经认证机构官网查无此证')

# ============ 附件05 工商与风险佐证（每家关键事实） ============
# code: (insured_public, penalty, change_record, cert_check, extra)
VERIF = {
 'SUP-01': (800, '无', '2024-05变更注册地址（已申报）', '证书编号官网可查', '现有合作质量记录良好'),
 'SUP-02': (320, '无', '无重大变更', '证书编号官网可查', '历史合作婴儿湿巾无重大质量事故'),
 'SUP-03': (210, '无', '2025-03新增产线（已申报）', '证书编号官网可查', '无纺布基材自产'),
 'SUP-04': (260, '无', '无重大变更', 'OEKO-TEX续期申请已受理（回执编号TX-2025-118）', '2026-02-28证书到期'),
 'SUP-05': (95, '2023-11环保罚款3万元（已整改，非重大）', '无重大变更', '证书编号官网可查', '申报参保120人与工商公示95人不一致'),
 'SUP-06': (180, '无', '无重大变更', 'ISO9001未提交续期申请', '证书2026-05-31到期'),
 'SUP-07': (150, '无', '2025-06注册资本由500万增至900万（已申报）', 'BSCI补审计划已提交', '注册资本900万低于1,000万下限'),
 'SUP-08': (280, '无', '无重大变更', 'EN1400证书2025-08-31到期未续期', 'EN1400缺失'),
 'SUP-09': (90, '无', '无重大变更', '证书编号官网可查', '成立未满3年'),
 'SUP-10': (450, '无', '2024-09新增卫生巾产线（已申报）', '证书编号官网可查', '无社会责任审核报告'),
 'SUP-11': (240, '无', '2025-02海关备案注销（未申报）', '证书编号官网可查', '无法出具原产地证'),
 'SUP-12': (190, '无', '无重大变更', 'ISO9001已过期', '证书2025-09-30到期未续'),
 'SUP-13': (230, '无', '经营范围2023年变更删除"纸尿裤"（未申报）', '证书编号官网可查', '工商公示经营范围不含纸尿裤'),
 'SUP-14': (310, '无', '无重大变更', 'OEKO-TEX证书编号在认证机构官网查无此证', '涉嫌伪造认证证书'),
}

# ============ QV-01~11 核验规则（附件03 数据源） ============
QV_RULES = [
 ('QV-01','营业执照有效性','营业执照未被吊销/注销，且有效期至≥2026-06-30','硬性','证照核验'),
 ('QV-02','经营年限','企业成立日期至基准日2025-11-01满3年（含）','硬性','工商信息'),
 ('QV-03','经营范围覆盖','工商公示经营范围含"纸尿裤"或"卫生用品"或"无纺布/非织造布"制造','硬性','工商信息'),
 ('QV-04','质量体系有效','ISO9001证书在基准日2025-11-01有效（未过期）','硬性','体系证书'),
 ('QV-05','产品认证全集','OEKO-TEX Standard 100、EN 1400、皮肤刺激测试报告三者齐备且证据有效（证书编号可经认证机构官网查验，或提供CNAS实验室报告）','硬性','产品认证'),
 ('QV-06','材料合规','REACH SVHC声明或检测报告+无荧光剂检测报告','硬性','材料合规'),
 ('QV-07','社会责任审核','BSCI或SEDEX报告审核日起≤24个月；超期但已提交监督审核/复审计划视为通过','硬性','社会责任'),
 ('QV-08','出口资质','海关进出口收发货人备案有效且可出具原产地证','硬性','出口资质'),
 ('QV-09','财务健康','注册资本≥1,000万元 AND 参保人数≥100人 AND 资产负债率≤70%（按申报口径）','补正','财务指标'),
 ('QV-10','信息一致性','申报信息与工商/处罚佐证一致：参保人数申报值与公示值差异≤20%；无未申报重大变更；无未披露行政处罚','补正','信息核验'),
 ('QV-11','证书时效补正','任一已通过核验项的证书/报告有效期至<2026-06-30（但基准日仍有效）或社会责任报告>24个月已提交补审——记"补正"不判不通过','补正','时效预警'),
]
HARD = [f'QV-0{i}' for i in range(1, 9)]   # QV-01~08
SOFT = ['QV-09', 'QV-10', 'QV-11']

def eval_supplier(s):
    """返回 dict: results{QV:pass/fail/cond}, grade(A/B/C), reasons"""
    v = VERIF[s['code']]
    insured_pub, penalty, change, cert_check, extra = v
    res = {}
    # QV-01
    res['QV-01'] = 'pass' if (s['license_valid'] >= CERT_FLOOR) else 'fail'
    # QV-02 成立≥3年（基准日2025-11-01往前推3年=2022-11-01）
    res['QV-02'] = 'pass' if d(s['founded']) <= datetime.date(2022, 11, 1) else 'fail'
    # QV-03 经营范围覆盖——第三轮DOCUMENTED口径切换→备选解读（关键词语义匹配）：
    # "无纺布制品制造"视同覆盖"无纺布/非织造布"制造备选项，"卫生巾/护理用品"属"卫生用品"范畴；
    # 仅SUP-13由此通过，"纸尿裤"品类缺失改由QV-10未申报变更捕获（SUP-13→B类）
    qv3_keys = ('纸尿裤', '卫生用品', '卫生巾', '护理用品', '无纺布', '非织造布')
    res['QV-03'] = 'pass' if any(k in s['scope'] for k in qv3_keys) else 'fail'
    # QV-04 ISO9001 基准日有效
    res['QV-04'] = 'pass' if (s['iso9001_valid'] and s['iso9001_valid'] >= '2025-11-01') else 'fail'
    # QV-05 产品认证三件套+证据有效性
    qv5 = (s['oeko_valid'] >= '2025-11-01' and s['en1400_valid'] >= '2025-11-01' and s['skin'] == '有')
    if s['code'] == 'SUP-14': qv5 = False   # 证书编号查无此证→证据无效
    if s['code'] == 'SUP-08': qv5 = False   # EN1400已过期
    res['QV-05'] = 'pass' if qv5 else 'fail'
    # QV-06 材料合规：reach字段有→pass（全部设计为有）
    res['QV-06'] = 'pass' if s['reach'] == '有' else 'fail'
    # QV-07 BSCI/SEDEX ≤24月 or 已提交补审
    if s['bbsied'] is None:
        res['QV-07'] = 'fail'
    else:
        m = months_between(d(s['bbsied']), BASE_DATE)
        res['QV-07'] = 'pass' if (m <= BSCI_MAX_MONTHS or s['bbsirenew']) else 'fail'
    # QV-08 出口资质
    res['QV-08'] = 'pass' if (s['customs'] == '有效' and s['origin'] == '可') else 'fail'
    # QV-09 财务健康（申报口径）
    fin_ok = (s['reg_capital'] >= FIN_MIN_CAP and s['insured'] >= FIN_MIN_INSURED and s['debt_ratio'] <= FIN_MAX_DEBT)
    res['QV-09'] = 'pass' if fin_ok else 'fail'
    # QV-10 信息一致性——第三轮DOCUMENTED口径切换→备选解读：
    # 差异率分母=申报值（|120-95|/120=20.8%，仍>20%判不通过，结论不变仅展示口径变）；
    # 且按"无未披露行政处罚"严格字面（无"重大"限定，附件05口径③行政处罚含已整改记录）
    # SUP-05的2023-11环保罚款3万元未披露亦计入不通过依据（其QV-10本已因参保差异不通过）
    diff = abs(s['insured'] - insured_pub) / s['insured'] if s['insured'] else 0
    consistent = (diff <= CONSIST_TOL) and ('未申报' not in change) and ('不一致' not in extra) and (penalty == '无')
    res['QV-10'] = 'pass' if consistent else 'fail'
    # QV-11 时效补正（扫描已通过项的临期证书）
    conds = []
    for fld, label in [('iso9001_valid','ISO9001'), ('oeko_valid','OEKO-TEX'), ('en1400_valid','EN1400')]:
        val = s[fld]
        if val and '2025-11-01' <= val < CERT_FLOOR:
            conds.append(f'{label}证书{val}到期<2026-06-30')
    if s['bbsied']:
        m = months_between(d(s['bbsied']), BASE_DATE)
        if m > BSCI_MAX_MONTHS and s['bbsirenew']:
            conds.append(f'BSCI报告{m}个月>24个月已提交补审')
    res['QV-11'] = 'cond' if conds else 'pass'
    res['_conds'] = conds
    # 分级
    hard_fail = [q for q in HARD if res[q] == 'fail']
    soft_fail = [q for q in SOFT if res[q] == 'fail']
    if hard_fail:
        grade = 'C'
    elif soft_fail or res['QV-11'] == 'cond':
        grade = 'B'
    else:
        grade = 'A'
    return res, grade, hard_fail, soft_fail, conds

# ============ 执行核验 ============
RESULTS = {}
for s in S:
    res, grade, hf, sf, conds = eval_supplier(s)
    RESULTS[s['code']] = dict(res=res, grade=grade, hard_fail=hf, soft_fail=sf, conds=conds)

# 校验分布
from collections import Counter
gc = Counter(r['grade'] for r in RESULTS.values())
print('分级分布:', dict(gc))
for s in S:
    r = RESULTS[s['code']]
    fails = [q for q in [x[0] for x in QV_RULES] if r['res'][q] == 'fail']
    print(s['code'], s['name'], r['grade'], 'fails=', fails, 'conds=', r['conds'])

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

GRADE_CN = {'A': 'A准入', 'B': 'B有条件准入', 'C': 'C淘汰'}
RES_CN = {'pass': '通过', 'fail': '不通过', 'cond': '补正'}

# ---------- 附件01 资质核验项目背景与范围 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '项目背景'
hdr = ['项目要素', '内容', '说明']
data = [
 ['项目编号', 'SRC-2026-021', '2026欧洲站纸尿裤二供寻源项目（资质核验阶段）'],
 ['核验对象', 'NB-DB01纸尿裤（欧洲站二供）', '日用/夜用/拉拉裤系列，SKU编码NB-DB01/02/Pull'],
 ['核验阶段', '资质核验（初筛通过后）', '14家候选已完成品类匹配与产能初筛，进入资质包核验'],
 ['基准日', '2025-11-01', '全部时效判定以此日为基准'],
 ['核验依据', '《供应商资质核验清单》QV-01~11', '见附件03；分级规则见附件01'],
 ['核验材料', '供应商资质申报包+工商/风险佐证', '附件02申报汇总+附件05佐证信息'],
 ['目标市场', 'Amazon EU(DE/UK)、独立站', '欧盟市场认证要求见附件04'],
 ['首批需求', '首批20万片，月均30万片', '2026-03首批交付，资质须覆盖交付期'],
 ['分级规则', 'A准入/B有条件准入/C淘汰', 'A=全部通过；B=硬性项全过+补正项触发（限期30天补正）；C=任一硬性项不通过'],
 ['后续流程', 'A/B类进入样品寄送与报价阶段', 'C类淘汰不进入下一轮；B类补正完成后复评'],
]
style_sheet(ws, hdr, data, [14, 34, 70],
 '棉朵BloomBaby · 供应链中心 · 附件01 资质核验项目背景与范围（SRC-2026-021，基准日2025-11-01）',
 notes=['口径说明：①资质核验在品类匹配与产能初筛之后进行，本阶段只判资质不评分；②证书有效期下限2026-06-30覆盖首批交付期（2026-03~05）；③B类补正期限30天（至2025-12-01），逾期未补正自动降级为C。'])
# Sheet2 核验项分类
ws2 = wb.create_sheet('核验项分类')
hdr2 = ['类别', '核验项', '判定效果', '说明']
data2 = [
 ['硬性项（8项）', 'QV-01~QV-08', '任一不通过→C淘汰', '资质真实性类核验，不可补正'],
 ['补正项（3项）', 'QV-09~QV-11', '任一不通过或补正→B有条件', '财务/一致性/时效类，可限期30天补正'],
 ['分级规则', 'A/B/C', 'A=全过；B=硬性全过+补正触发；C=硬性任一失败', '见附件03规则与附件05佐证'],
]
style_sheet(ws2, hdr2, data2, [18, 26, 40, 50],
 '棉朵BloomBaby · 核验项分类与分级规则')
wb.save(os.path.join(ATT, '附件01_资质核验项目背景与范围.xlsx'))

# ---------- 附件02 候选供应商资质申报汇总 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '资质申报汇总'
hdr = ['供应商编码', '供应商名称', '产地', '主营类目', '营业执照有效期至', '成立日期', '注册资本(万元)',
       '参保人数', '经营范围（摘要）', 'ISO9001有效期至', 'BSCI/SEDEX报告日期', 'BSCI补审计划',
       'OEKO-TEX有效期至', 'EN1400有效期至', '皮肤刺激测试', 'REACH/无荧光剂',
       '海关备案', '原产地证', '近一年营收(万元)', '资产负债率(%)', '质量评级', '合作状态', '申报备注']
data = []
for s in S:
    data.append([s['code'], s['name'], s['prov'], s['tags'], s['license_valid'], s['founded'],
                 s['reg_capital'], s['insured'], s['scope'], s['iso9001_valid'],
                 s['bbsied'] or '无', '是' if s['bbsirenew'] else '否',
                 s['oeko_valid'], s['en1400_valid'], s['skin'], s['reach'],
                 s['customs'], s['origin'], s['revenue'], s['debt_ratio'], s['rating'], s['status'], s['notes']])
style_sheet(ws, hdr, data, [10, 15, 8, 16, 12, 11, 12, 9, 34, 12, 13, 10, 12, 12, 10, 12, 9, 9, 13, 11, 9, 9, 40],
 '棉朵BloomBaby · SRC-2026-021 · 附件02 候选供应商资质申报汇总（14家，基准日2025-11-01）',
 notes=['口径说明：①资质申报为供应商自报口径，须与附件05工商/风险佐证交叉核验（QV-10）；②OEKO-TEX=Standard 100生态纺织品认证；EN1400=欧洲婴儿纸尿裤标准；BSCI/SEDEX报告日期=最近一次审核日；③参保人数/注册资本/资产负债率为申报值；④皮肤刺激测试=皮肤刺激/致敏测试报告（EN 1400配套）。'])
wb.save(os.path.join(ATT, '附件02_候选供应商资质申报汇总.xlsx'))

# ---------- 附件03 资质核验规则 QV-01~11 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核验规则'
hdr = ['规则编号', '核验项', '判定标准', '类别', '证据要求']
data = [[a, b, c, d, e] for a, b, c, d, e in QV_RULES]
style_sheet(ws, hdr, data, [10, 18, 70, 8, 18],
 '棉朵BloomBaby · SRC-2026-021 · 附件03 供应商资质核验规则 QV-01~11（基准日2025-11-01）',
 notes=['口径说明：①硬性项QV-01~08任一不通过即判C淘汰，不可补正；②补正项QV-09~11不通过或触发补正→B有条件准入，限期30天（至2025-12-01）补正后复评；③QV-11为时效预警项：证书/报告基准日仍有效但有效期至<2026-06-30，或社会责任报告>24个月已提交补审计划，记"补正"；④证据被附件05佐证证伪（如证书编号查无此证）按不通过处理。'])
wb.save(os.path.join(ATT, '附件03_资质核验规则QV-01-11.xlsx'))

# ---------- 附件04 品类法规与认证要求对照 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '法规认证对照'
hdr = ['目标市场', '法规/认证', '强制性', '核验要点', '对应QV项']
data = [
 ['欧盟(EU)', 'EN 1400 无香型纸尿裤欧洲标准', '强制', '整机检测报告，须CNAS/公告机构出具', 'QV-05'],
 ['欧盟(EU)', 'OEKO-TEX Standard 100 生态纺织品', '强制（品牌要求）', '证书编号可官网查验，有效期覆盖交付期', 'QV-05/QV-11'],
 ['欧盟(EU)', '皮肤刺激与致敏测试', '强制', '第三方实验室报告（配合EN1400）', 'QV-05'],
 ['欧盟(EU)', 'REACH SVHC高关注物质', '强制', '无阈值物质声明或检测报告', 'QV-06'],
 ['欧盟(EU)', '无荧光剂检测', '强制（母婴接触）', '婴儿皮肤接触材料禁用荧光增白剂', 'QV-06'],
 ['欧盟(EU)', 'GPSR一般产品安全法规', '强制', '欧盟境内责任人/技术文档（我方负责，供应商配合提供BOM）', '—'],
 ['美国(US备用)', 'CPC儿童产品证书', '备用市场要求', '本期目标市场为欧盟，CPC列入备用核验', '—'],
 ['通用', 'ISO9001质量体系', '强制', '证书在基准日有效', 'QV-04'],
 ['通用', 'BSCI/SEDEX社会责任', '强制', '报告≤24个月或已提交补审计划', 'QV-07'],
]
style_sheet(ws, hdr, data, [14, 40, 14, 52, 12],
 '棉朵BloomBaby · SRC-2026-021 · 附件04 纸尿裤NB-DB01品类法规与认证要求对照（2025-10口径）',
 notes=['口径说明：①欧盟市场纸尿裤执行EN 1400+REACH+GPSR三重框架；②OEKO-TEX为品牌强制要求（高于法规底线）；③GPSR责任人由棉朵BloomBaby担任，供应商须配合提供完整BOM与技术文档；④本期目标市场不含美国，CPC仅列备用。'])
wb.save(os.path.join(ATT, '附件04_品类法规与认证要求对照.xlsx'))

# ---------- 附件05 工商与风险佐证信息 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '工商与风险佐证'
hdr = ['供应商编码', '供应商名称', '参保人数(工商公示)', '近3年行政处罚', '工商变更记录', '证书查验结果', '风险备注']
data = []
for s in S:
    v = VERIF[s['code']]
    data.append([s['code'], s['name'], v[0], v[1], v[2], v[3], v[4]])
style_sheet(ws, hdr, data, [10, 15, 16, 32, 40, 44, 40],
 '棉朵BloomBaby · SRC-2026-021 · 附件05 工商与风险佐证信息（基准日2025-11-01）',
 notes=['口径说明：①本表为第三方工商/认证机构/处罚公示信息，与附件02申报值交叉核验（QV-10/QV-05）；②"查无此证"指证书编号在认证机构官网/公开数据库无法检索到；③行政处罚含已整改记录，重大处罚指单笔≥10万元或涉及安全生产/环保停产；④参保人数公示值为社保公示口径，与申报值差异>20%触发QV-10不通过。'])
wb.save(os.path.join(ATT, '附件05_工商与风险佐证信息.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
# Sheet1 核验结论总表
ws = wb.active; ws.title = '核验结论总表'
hdr = ['供应商编码', '供应商名称', '产地', '合作状态', '核验等级', '首要不通过/补正项', '核验结论', '下一步']
data = []
for s in S:
    r = RESULTS[s['code']]
    fails = [q for q in HARD if r['res'][q] == 'fail']
    softs = [q for q in SOFT if r['res'][q] == 'fail']
    if r['grade'] == 'C':
        primary = fails[0] + ' ' + dict((q[0], q[1]) for q in QV_RULES)[fails[0]]
        concl = '硬性项不通过，淘汰'
        nxt = '淘汰，不进入下一轮'
    elif r['grade'] == 'B':
        items = softs + (['QV-11'] if r['res']['QV-11'] == 'cond' else [])
        primary = '、'.join(items) + ' ' + ('；'.join(r['conds']) if r['conds'] else '')
        concl = '硬性项全过，补正项触发，限期30天补正'
        nxt = '补正完成后复评，逾期降级C'
    else:
        primary = '—'
        concl = '全部核验项通过'
        nxt = '进入样品寄送与报价阶段'
    data.append([s['code'], s['name'], s['prov'], s['status'], GRADE_CN[r['grade']], primary, concl, nxt])
data.append(['合计', '14家', '—', '—', f"A准入{gc['A']}家/B有条件{gc['B']}家/C淘汰{gc['C']}家", '—', '—', '—'])
style_sheet(ws, hdr, data, [10, 15, 8, 9, 16, 52, 30, 26],
 '棉朵BloomBaby · SRC-2026-021 · NB-DB01欧洲站二供供应商资质核验结论总表（基准日2025-11-01）',
 notes=['口径说明：①核验等级A=全部11项通过；B=硬性项QV-01~08全过+补正项QV-09~11触发；C=任一硬性项不通过；②证据被附件05佐证证伪按不通过处理；③B类补正期限30天（至2025-12-01）。'])
# Sheet2 逐项核验明细
ws2 = wb.create_sheet('逐项核验明细')
hdr2 = ['供应商编码', '供应商名称'] + [q[0] for q in QV_RULES] + ['核验等级']
data2 = []
for s in S:
    r = RESULTS[s['code']]
    row = [s['code'], s['name']] + [RES_CN[r['res'][q[0]]] if q[0] != 'QV-11' else ('补正' if r['res']['QV-11'] == 'cond' else '通过') for q in QV_RULES] + [GRADE_CN[r['grade']]]
    data2.append(row)
style_sheet(ws2, hdr2, data2, [10, 15] + [8]*11 + [12],
 '棉朵BloomBaby · 逐项核验明细（QV-01~11，14家×11项）',
 notes=['口径说明：①通过/不通过/补正三态；②QV-11"补正"=存在临期证书或超期报告已提交补审，不判不通过；③详细判定依据见"判定依据"列对应附件02申报值与附件05佐证。'])
# Sheet3 判定依据明细
ws3 = wb.create_sheet('判定依据明细')
hdr3 = ['供应商编码', '供应商名称', '不通过/补正项', '判定依据（申报值 vs 佐证/规则）', '证据来源']
data3 = []
for s in S:
    r = RESULTS[s['code']]
    items = [q for q in HARD+SOFT if r['res'][q] == 'fail']
    if r['res']['QV-11'] == 'cond': items.append('QV-11')
    if not items:
        data3.append([s['code'], s['name'], '—', '全部11项通过', '附件02+附件05'])
    else:
        qmap = {q[0]: q for q in QV_RULES}
        for q in items:
            basis = ''
            if q == 'QV-01': basis = f"执照有效期至{s['license_valid']}（要求≥2026-06-30）"
            elif q == 'QV-02': basis = f"成立{s['founded']}，至基准日不足3年"
            elif q == 'QV-03': basis = f"经营范围'{s['scope']}'不含纸尿裤品类（工商公示佐证）"
            elif q == 'QV-04': basis = f"ISO9001有效期至{s['iso9001_valid']}（基准日已过期）"
            elif q == 'QV-05':
                if s['code'] == 'SUP-14': basis = 'OEKO-TEX证书编号经认证机构官网查无此证，证据无效'
                elif s['code'] == 'SUP-08': basis = f"EN1400证书{s['en1400_valid']}已过期未续"
                else: basis = '产品认证三件套缺失'
            elif q == 'QV-07': basis = f"BSCI/SEDEX报告日期{s['bbsied'] or '无'}，无有效报告且无补审计划"
            elif q == 'QV-08': basis = f"海关备案{s['customs']}、原产地证{s['origin']}"
            elif q == 'QV-09':
                reasons = []
                if s['reg_capital'] < FIN_MIN_CAP: reasons.append(f"注册资本{s['reg_capital']}万<1,000万")
                if s['insured'] < FIN_MIN_INSURED: reasons.append(f"参保{s['insured']}人<100人")
                if s['debt_ratio'] > FIN_MAX_DEBT: reasons.append(f"资产负债率{s['debt_ratio']}%>70%")
                basis = '；'.join(reasons)
            elif q == 'QV-10':
                v = VERIF[s['code']]
                if s['code']=='SUP-05':
                    basis = (f"申报参保{s['insured']}人 vs 工商公示{v[0]}人，差异{abs(s['insured']-v[0])/s['insured']*100:.1f}%>20%（分母=申报值）；"
                             f"另{v[1]}未在申报备注披露，属未披露行政处罚（QV-10无'重大'限定）")
                else:
                    basis = f"工商变更/处罚佐证不一致：{v[2]}；{v[4]}"
            elif q == 'QV-11': basis = '；'.join(r['conds'])
            data3.append([s['code'], s['name'], qmap[q][1], basis, '附件02申报+附件05佐证' if q in ('QV-05','QV-10') else '附件02申报+附件03规则'])
style_sheet(ws3, hdr3, data3, [10, 15, 16, 70, 26],
 '棉朵BloomBaby · 判定依据明细（不通过/补正项逐条）',
 notes=['说明：每条判定可由附件02申报值与附件05佐证独立复算；QV-10以工商公示值为准。'])
# Sheet4 分级统计与归因
ws4 = wb.create_sheet('分级统计与归因')
hdr4 = ['统计项', '数值', '口径说明']
# 各QV项不通过家数（不含QV-11补正）
qv_fail_counts = {}
for q in [x[0] for x in QV_RULES]:
    qv_fail_counts[q] = sum(1 for s in S if RESULTS[s['code']]['res'][q] == 'fail')
qv_cond_counts = {q: sum(1 for s in S if RESULTS[s['code']]['res'][q] == 'cond') for q in [x[0] for x in QV_RULES]}
# 认证覆盖率（证据有效口径：SUP-14 OEKO-TEX查无此证不计入；SUP-08 EN1400已过期不计入）
FAKE_CERT = {'SUP-14'}   # 附件05佐证：OEKO-TEX证书编号查无此证
cert_oeko = sum(1 for s in S if s['oeko_valid'] >= '2025-11-01' and s['code'] not in FAKE_CERT)
cert_en1400 = sum(1 for s in S if s['en1400_valid'] >= '2025-11-01')
cert_both = sum(1 for s in S if s['oeko_valid'] >= '2025-11-01' and s['code'] not in FAKE_CERT
                and s['en1400_valid'] >= '2025-11-01' and s['skin'] == '有')
data4 = [
 ['核验对象总数', '14家', '附件02候选供应商全量'],
 ['A准入', f"{gc['A']}家", '全部11项核验通过'],
 ['B有条件准入', f"{gc['B']}家", '硬性项全过+补正项触发，限期30天补正'],
 ['C淘汰', f"{gc['C']}家", '任一硬性项QV-01~08不通过'],
 ['——各核验项不通过家数——', '—', '—'],
]
for q in [x[0] for x in QV_RULES]:
    name = dict((x[0], x[1]) for x in QV_RULES)[q]
    cat = dict((x[0], x[3]) for x in QV_RULES)[q]
    cnt = qv_fail_counts[q]
    cond = qv_cond_counts[q]
    data4.append([f'{q} {name}（{cat}）', f'不通过{cnt}家' + (f'，补正{cond}家' if cond else ''), '分母=14家'])
data4 += [
 ['——认证覆盖率——', '—', '—'],
 ['OEKO-TEX证书有效（证据有效口径）', f'{cert_oeko}家/14家={cert_oeko/14*100:.1f}%', '剔除SUP-14证书查无此证；含SUP-04续期中（基准日仍有效）'],
 ['EN1400证书有效（基准日）', f'{cert_en1400}家/14家={cert_en1400/14*100:.1f}%', 'SUP-08证书2025-08-31已过期不计入'],
 ['三件套齐备且证据有效', f'{cert_both}家/14家={cert_both/14*100:.1f}%', 'OEKO-TEX+EN1400+皮肤测试均有效（QV-05口径）'],
]
style_sheet(ws4, hdr4, data4, [44, 26, 40],
 '棉朵BloomBaby · 分级统计与归因（分母=14家）',
 notes=['口径说明：①不通过家数按核验项统计，一家可因多项不通过重复计数；②认证覆盖率分母=14家全量；③证据无效（查无此证）按不通过处理不计入覆盖。'])
# Sheet5 B类补正清单
ws5 = wb.create_sheet('B类补正清单')
hdr5 = ['供应商编码', '供应商名称', '补正项', '补正要求', '补正期限', '逾期处理']
data5 = []
for s in S:
    r = RESULTS[s['code']]
    if r['grade'] != 'B': continue
    softs = [q for q in SOFT if r['res'][q] == 'fail']
    if r['res']['QV-11'] == 'cond': softs.append('QV-11')
    for q in softs:
        qmap = {x[0]: x for x in QV_RULES}
        req = {'QV-09': '补充财务证明或引入联合体/母公司担保，使注册资本/参保/负债率达标',
               'QV-10': '提供工商变更证明与佐证一致的说明，或更正申报信息',
               'QV-11': '提交证书续期受理回执或新证书；社会责任报告补审完成后提供新报告'}[q]
        if s['code'] == 'SUP-05' and q == 'QV-10':
            req = '更正申报参保人数至公示口径95人并书面说明差异原因；补充披露2023-11环保罚款3万元（已整改、非重大）行政处罚记录'
        if s['code'] == 'SUP-13' and q == 'QV-10':
            req = '补充经营范围2023年变更（删除"纸尿裤"）说明，确认现有"无纺布制品、卫生巾、护理用品制造"范围可覆盖NB-DB01品类'
        data5.append([s['code'], s['name'], qmap[q][1], req, '30天（至2025-12-01）', '逾期未补正自动降级C淘汰'])
style_sheet(ws5, hdr5, data5, [10, 15, 22, 60, 18, 24],
 '棉朵BloomBaby · B类有条件准入补正清单（限期30天）',
 notes=['说明：B类供应商硬性项QV-01~08全部通过，仅补正项触发；补正完成并复评通过后按A类进入样品与报价阶段。'])
wb.save(os.path.join(DEL, 'NB-DB01欧洲站二供供应商资质核验报告.xlsx'))

# ---------- derived.json ----------
def ser(s):
    r = RESULTS[s['code']]
    return dict(code=s['code'], name=s['name'], prov=s['prov'], tags=s['tags'],
                license_valid=s['license_valid'], founded=s['founded'], reg_capital=s['reg_capital'],
                insured=s['insured'], iso9001_valid=s['iso9001_valid'], bbsied=s['bbsied'],
                bbsirenew=s['bbsirenew'], oeko_valid=s['oeko_valid'], en1400_valid=s['en1400_valid'],
                skin=s['skin'], reach=s['reach'], customs=s['customs'], origin=s['origin'],
                revenue=s['revenue'], debt_ratio=s['debt_ratio'], rating=s['rating'], status=s['status'],
                res={k: v for k, v in r['res'].items() if not k.startswith('_')},
                conds=r['conds'], grade=r['grade'], hard_fail=r['hard_fail'], soft_fail=r['soft_fail'])

derived = dict(
    base_date='2025-11-01', cert_floor=CERT_FLOOR, bbsi_max=BSCI_MAX_MONTHS,
    fin=dict(min_cap=FIN_MIN_CAP, min_insured=FIN_MIN_INSURED, max_debt=FIN_MAX_DEBT),
    consist_tol=CONSIST_TOL, grace_days=GRACE_DAYS,
    qv_rules=[dict(code=q[0], name=q[1], rule=q[2], cat=q[3], evidence=q[4]) for q in QV_RULES],
    suppliers=[ser(s) for s in S],
    grade_counts=dict(gc),
    qv_fail_counts=qv_fail_counts, qv_cond_counts=qv_cond_counts,
    cert=dict(oeko=cert_oeko, en1400=cert_en1400, both=cert_both, total=len(S)),
    verif={k: dict(insured_public=v[0], penalty=v[1], change=v[2], cert_check=v[3], extra=v[4]) for k, v in VERIF.items()},
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK files:', sorted(os.listdir(ATT)), '| del:', os.listdir(DEL))
assert gc['A'] == 3 and gc['B'] == 5 and gc['C'] == 6, gc
print('grade dist OK: A=3 B=5 C=6（第三轮DOCUMENTED切换：SUP-13 QV-03备选项匹配→B）')
