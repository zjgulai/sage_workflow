#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037464603086634 评估商品安全风险（P2 meta_hit=false）
# 场景：棉朵BloomBaby婴幼儿纺织品化学残留风险评估——甲醛/可分解致癌芳香胺染料（偶氮）
# GB 31701限量口径，多批次爬服/睡袋「检测值×接触面积×穿着时长」暴露量化、风险分级与批次处置。
import json
import os
import sys
import datetime as dt
from collections import Counter, defaultdict

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

BASE = dt.date(2026, 1, 12)
TEST_START = dt.date(2026, 1, 5)
TEST_END = dt.date(2026, 1, 9)
COMPLAINT_START = dt.date(2025, 11, 15)
COMPLAINT_END = dt.date(2026, 1, 10)
LIMIT = 20.0
WARN_LEVEL = 16.0
LOD_AZO = 5.0
K_FORM = 0.004       # 甲醛迁移筛查系数，h^-1
K_AZO = 0.0008       # 偶氮芳香胺迁移筛查系数，h^-1
REF_AREA = 1000.0    # cm²
REF_GRAMMAGE = 180.0 # g/m²
REF_WEAR = 8.0       # h/day
REF_MASS = REF_AREA * REF_GRAMMAGE / 10_000_000
REF_DOSE_FORM = LIMIT * REF_MASS * K_FORM * REF_WEAR
REF_DOSE_AZO = LIMIT * REF_MASS * K_AZO * REF_WEAR

SKU = {
    'CRW-L01': dict(name='云柔长袖连体爬服', category='爬服', area=980.0, grammage=180.0, wear=10.0,
                    ages='3-12月龄', contact='长袖连体，躯干/四肢大面积直接接触皮肤'),
    'CRW-S02': dict(name='云柔短袖哈衣爬服', category='爬服', area=720.0, grammage=170.0, wear=8.0,
                    ages='3-18月龄', contact='短袖哈衣，躯干直接接触、四肢部分接触'),
    'SLP-V03': dict(name='安睡背心式睡袋', category='睡袋', area=420.0, grammage=200.0, wear=9.0,
                    ages='0-18月龄', contact='通常叠穿内衣，领口/袖窿/胸背局部直接接触'),
    'SLP-L04': dict(name='安睡长袖一体睡袋', category='睡袋', area=860.0, grammage=190.0, wear=10.0,
                    ages='6-24月龄', contact='长袖一体式，夜间长时间躯干/四肢接触'),
}
for v in SKU.values():
    v['mass'] = v['area'] * v['grammage'] / 10_000_000

# batch: 批次, SKU, 链路, 染整批, 生产线, 生产日期, 产量, 已售, 仓内, 门店, 在途, 相关客诉数,
#         甲醛mg/kg, 偶氮胺mg/kg(0=未检出), 甲醛不确定度, 偶氮不确定度
BATCHES = [
    dict(batch='CL01-2511A', sku='CRW-L01', chain='CH-NAT-A', lot='FL-NAT-2511A', line='杭州缝制L1', prod_date='2025-11-08',
         production=6000, sold=4200, warehouse=880, store=650, intransit=250, complaints=1,
         form=12.4, azo=0.0, unc_f=0.6, unc_a=0.0),
    dict(batch='CL01-2512B', sku='CRW-L01', chain='CH-FIN-D', lot='FL-FIN-2512D', line='杭州缝制L2', prod_date='2025-12-06',
         production=5600, sold=3650, warehouse=1130, store=480, intransit=320, complaints=12,
         form=31.8, azo=0.0, unc_f=1.2, unc_a=0.0),
    dict(batch='CL01-2512C', sku='CRW-L01', chain='CH-FIN-D', lot='FL-FIN-2512D', line='杭州缝制L2', prod_date='2025-12-13',
         production=4800, sold=2900, warehouse=1250, store=620, intransit=0, complaints=9,
         form=28.6, azo=0.0, unc_f=1.1, unc_a=0.0),
    dict(batch='CS02-2511D', sku='CRW-S02', chain='CH-NAT-B', lot='FL-DYE-2511E', line='湖州缝制L1', prod_date='2025-11-18',
         production=5200, sold=3800, warehouse=700, store=520, intransit=150, complaints=4,
         form=18.6, azo=0.0, unc_f=0.7, unc_a=0.0),
    dict(batch='CS02-2512E', sku='CRW-S02', chain='CH-AZO-C', lot='FL-DYE-2512C', line='湖州缝制L2', prod_date='2025-12-08',
         production=5000, sold=3100, warehouse=1290, store=460, intransit=120, complaints=1,
         form=15.2, azo=26.4, unc_f=0.7, unc_a=2.1),
    dict(batch='CS02-2512F', sku='CRW-S02', chain='CH-AZO-C', lot='FL-DYE-2512C', line='湖州缝制L2', prod_date='2025-12-20',
         production=4200, sold=1750, warehouse=1800, store=540, intransit=80, complaints=0,
         form=16.1, azo=23.8, unc_f=0.7, unc_a=1.9),
    dict(batch='SV03-2511G', sku='SLP-V03', chain='CH-NAT-C', lot='FL-NAT-2511B', line='杭州缝制L1', prod_date='2025-11-22',
         production=4600, sold=3300, warehouse=670, store=480, intransit=120, complaints=1,
         form=9.8, azo=0.0, unc_f=0.5, unc_a=0.0),
    dict(batch='SV03-2512H', sku='SLP-V03', chain='CH-AZO-C', lot='FL-DYE-2512C', line='嘉兴缝制L1', prod_date='2025-12-16',
         production=4400, sold=2600, warehouse=1290, store=380, intransit=100, complaints=2,
         form=12.7, azo=31.2, unc_f=0.6, unc_a=2.4),
    dict(batch='SL04-2512I', sku='SLP-L04', chain='CH-FIN-D', lot='FL-FIN-2512D', line='嘉兴缝制L2', prod_date='2025-12-18',
         production=3900, sold=2200, warehouse=1160, store=420, intransit=90, complaints=7,
         form=42.5, azo=0.0, unc_f=1.6, unc_a=0.0),
    dict(batch='SL04-2511J', sku='SLP-L04', chain='CH-NAT-D', lot='FL-NAT-2511C', line='嘉兴缝制L1', prod_date='2025-11-15',
         production=4100, sold=2900, warehouse=670, store=430, intransit=70, complaints=1,
         form=11.6, azo=0.0, unc_f=0.6, unc_a=0.0),
    dict(batch='CL01-2510K', sku='CRW-L01', chain='CH-NAT-E', lot='FL-NAT-2510E', line='杭州缝制L1', prod_date='2025-10-28',
         production=3700, sold=2800, warehouse=450, store=380, intransit=40, complaints=5,
         form=19.7, azo=0.0, unc_f=0.8, unc_a=0.0),
    dict(batch='SV03-2512L', sku='SLP-V03', chain='CH-NAT-F', lot='FL-NAT-2512F', line='嘉兴缝制L1', prod_date='2025-12-27',
         production=4300, sold=3000, warehouse=700, store=460, intransit=110, complaints=1,
         form=10.9, azo=0.0, unc_f=0.5, unc_a=0.0),
]
for b in BATCHES:
    b['reserve'] = b['production'] - b['sold'] - b['warehouse'] - b['store'] - b['intransit']
    assert b['reserve'] > 0

CHAINS = {
    'CH-NAT-A': dict(supplier='宁波云棉针织有限公司', fiber='YC-2510-19', greige='GF-KNT-2510-41', finish='NAT-2511A',
                     process='本白棉针织，低温氧漂，无树脂整理', root='常规合格链'),
    'CH-FIN-D': dict(supplier='绍兴恒柔纺织有限公司', fiber='YC-2511-07', greige='GF-KNT-2511-22', finish='FIN-FR-2512D',
                     process='棉针织+RA-88防皱树脂整理，L2固化线', root='RA-88树脂整理剂批次游离甲醛偏高，且12-04~12-19固化温度低于工艺下限'),
    'CH-NAT-B': dict(supplier='苏州锦染针织有限公司', fiber='YC-2511-11', greige='GF-KNT-2511-28', finish='DYE-CT-2511E',
                     process='活性印花，无禁用偶氮染料', root='常规合格链'),
    'CH-AZO-C': dict(supplier='苏州锦染针织有限公司', fiber='YC-2511-15', greige='GF-KNT-2511-31', finish='DYE-AZ-2512C',
                     process='红蓝印花+柔软整理，湖州/嘉兴缝制', root='印花浆P-RED-2512-11发生替代投料，检出禁用偶氮裂解胺'),
    'CH-NAT-C': dict(supplier='宁波云棉针织有限公司', fiber='YC-2511-05', greige='GF-KNT-2511-18', finish='NAT-2511B',
                     process='本白棉针织，无树脂整理', root='常规合格链'),
    'CH-NAT-D': dict(supplier='宁波云棉针织有限公司', fiber='YC-2510-26', greige='GF-KNT-2510-49', finish='NAT-2511C',
                     process='本白棉针织，无树脂整理', root='常规合格链'),
    'CH-NAT-E': dict(supplier='宁波云棉针织有限公司', fiber='YC-2510-12', greige='GF-KNT-2510-35', finish='NAT-2510E',
                     process='本白棉针织，早期库存批', root='接近限值预警批'),
    'CH-NAT-F': dict(supplier='宁波云棉针织有限公司', fiber='YC-2511-21', greige='GF-KNT-2511-43', finish='NAT-2512F',
                     process='本白棉针织，无树脂整理', root='常规合格链'),
}

CHANNEL_W = [('天猫', 0.36), ('京东', 0.27), ('抖音', 0.18), ('线下门店', 0.12), ('独立站', 0.07)]


def alloc_units(n):
    raw = [n * w for _, w in CHANNEL_W]
    base = [int(x) for x in raw]
    rem = n - sum(base)
    order = sorted(range(len(raw)), key=lambda i: raw[i] - base[i], reverse=True)
    for i in order[:rem]:
        base[i] += 1
    return dict(zip([x[0] for x in CHANNEL_W], base))


def exposure_score(er):
    if er < 0.5:
        return 1, 'E1低暴露'
    if er < 1.0:
        return 2, 'E2中低暴露'
    if er < 2.0:
        return 3, 'E3高暴露'
    return 4, 'E4极高暴露'


def complaint_score(rate):
    if rate < 0.5:
        return 1
    if rate < 1.0:
        return 2
    if rate < 2.0:
        return 3
    return 4


def prob_score(rate, exceed, warning):
    p = complaint_score(rate)
    if exceed:
        p = max(p, 3)
    elif warning:
        p = max(p, 2)
    return p


def grade_chemical(h, e, p, conc, exceed, is_azo, er):
    score = h * e * p
    ratio = conc / LIMIT
    if exceed and (score >= 36 or ratio >= 2.0 or (is_azo and conc >= 30.0 and er >= 0.8)):
        grade = 'R4严重'
    elif exceed or score >= 18:
        grade = 'R3高'
    elif (not exceed and conc >= WARN_LEVEL) or score >= 8:
        grade = 'R2中'
    else:
        grade = 'R1低'
    if not exceed and grade in ('R3高', 'R4严重'):
        grade = 'R2中'
    return grade, score


def calc():
    out = []
    for b in BATCHES:
        s = SKU[b['sku']]
        rate = b['complaints'] / b['sold'] * 1000
        chem_rows = []
        for chem, label, measured, k, ref, hazard, is_azo in [
            ('formaldehyde', '甲醛', b['form'], K_FORM, REF_DOSE_FORM, 3, False),
            ('azo', '可分解致癌芳香胺（联苯胺）', b['azo'], K_AZO, REF_DOSE_AZO, 4, True),
        ]:
            nd = is_azo and measured == 0.0
            calc_conc = LOD_AZO if nd else measured
            mass = s['mass']
            inventory = calc_conc * mass
            dose = inventory * k * s['wear']
            er = dose / ref
            e, e_label = exposure_score(er)
            exceed = measured > LIMIT
            warning = (not exceed) and measured >= WARN_LEVEL
            p = prob_score(rate, exceed, warning)
            grade, score = grade_chemical(hazard, e, p, calc_conc, exceed, is_azo, er)
            chem_rows.append(dict(
                chem=chem, label=label, measured=measured, calc_conc=calc_conc, nd=nd,
                mass=mass, inventory=inventory, dose=dose, er=er, e=e, e_label=e_label,
                hazard=hazard, p=p, score=score, grade=grade, exceed=exceed, warning=warning,
            ))
        rank = {'R1低': 1, 'R2中': 2, 'R3高': 3, 'R4严重': 4}
        driver = max(chem_rows, key=lambda r: (rank[r['grade']], int(not r['nd']), r['score'], r['er']))
        batch_grade = driver['grade']
        comp = '不合格' if b['form'] > LIMIT or b['azo'] > LIMIT else ('预警合格' if b['form'] >= WARN_LEVEL else '合格')
        row = dict(b)
        row.update(dict(complaint_rate=rate, chems=chem_rows, driver=driver, grade=batch_grade,
                        compliance=comp, unsold=b['production'] - b['sold']))
        out.append(row)
    return out


ROWS = calc()
BY_BATCH = {r['batch']: r for r in ROWS}
RANK = {'R1低': 1, 'R2中': 2, 'R3高': 3, 'R4严重': 4}
NONCOMP = [r for r in ROWS if r['compliance'] == '不合格']
CRITICAL = [r for r in ROWS if r['grade'] == 'R4严重']
HIGH = [r for r in ROWS if r['grade'] == 'R3高']
MEDIUM = [r for r in ROWS if r['grade'] == 'R2中']
LOW = [r for r in ROWS if r['grade'] == 'R1低']


def pct(a, b):
    return '%.1f%%' % (a / b * 100)


def money(x, nd=False):
    return '未检出(<5)' if nd else ('%.1f' % x)


def setup_sheet(ws, title, headers, widths):
    write_title(ws, title, len(headers))
    ws.append([])
    ws.append(headers)
    style_header(ws, ws.max_row, len(headers))
    autowidth(ws, widths)
    return ws.max_row


def finish(ws, min_row=4):
    wrap_all(ws, min_row)
    ws.freeze_panes = 'A4'


# ============================================================
# 附件01 法规限量与风险评估规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '规则速查'
hdr = ['规则编号', '规则主题', '规则内容', '判定/计算口径', '边界与纪律']
setup_sheet(ws, '棉朵BloomBaby · 附件01-1 婴幼儿纺织品化学残留风险评估规则速查（CHEM-01~12）', hdr, [10, 18, 58, 52, 48])
rules = [
    ('CHEM-01', '适用范围', 'GB 31701-2015适用于36个月及以下婴幼儿纺织产品；本批爬服/睡袋均按婴幼儿用品A类口径评估。', '产品标签与适用年龄均为0-24月龄；不按B/C类放宽。', '布艺玩具、一次性卫生用品不纳入本题范围。'),
    ('CHEM-02', '甲醛限量', '甲醛含量A类限值≤20 mg/kg，检测方法GB/T 2912.1水萃取法。', '以第三方复测算术均值判定；>20即不合格。', '16≤检测值≤20为预警区；不确定度跨限值时不得按无风险放行。'),
    ('CHEM-03', '偶氮限量', '可分解致癌芳香胺染料为禁用项；致癌芳香胺限量值≤20 mg/kg，检测方法GB/T 17592、GB/T 23344。', '任一清单胺>20即不合格；本题检出物为联苯胺。', '“禁用”不是“低风险可售”；暴露低不得冲抵合规不合格。'),
    ('CHEM-04', '合规门槛优先', '强制性限量是不容稀释的门槛；暴露量化用于排序、分级和召回优先级，不用于把不合格改写为可售。', '任一不合格批次最低R3高；严重条件触发R4严重。', '不得以穿着时间短、会洗涤、无即时客诉为由继续销售不合格批。'),
    ('CHEM-05', '未检出处理', '偶氮胺未检出按方法检出限<5 mg/kg表达；暴露筛查用5 mg/kg作保守上限，仅用于相对比较。', '检测值列保留“未检出(<5)”；计算列单独列5.0。', '该处理是筛查上界，不表示实际含有5 mg/kg。'),
    ('CHEM-06', '接触面料质量', '接触面料质量m(kg)=接触面积A(cm²)×面料克重G(g/m²)÷10,000,000。', 'A来自附件03部位面积加权；G为成品面料克重。', '只算直接皮肤接触面积；睡袋叠穿部分不计入直接接触。'),
    ('CHEM-07', '日潜在迁移量', '日潜在迁移量D(mg/day)=检测值C(mg/kg)×m(kg)×迁移系数k(h^-1)×穿着时长T(h/day)。', '甲醛k=0.004；偶氮芳香胺k=0.0008；均为湿热接触情景筛查上限。', 'D是相对比较的筛查量，不是医学确诊剂量。'),
    ('CHEM-08', '参比暴露', '参比服装=1000 cm²接触面积、180 g/m²、8 h/day、检测值20 mg/kg。暴露比ER=D÷Dref。', 'Dref甲醛=0.01152 mg/day；Dref偶氮胺=0.002304 mg/day。', 'ER>1表示高于“限值浓度×参比穿着”的筛查暴露，不等同健康损害。'),
    ('CHEM-09', '暴露评分', 'ER<0.5为E1；0.5≤ER<1.0为E2；1.0≤ER<2.0为E3；ER≥2.0为E4。', '按批次×化学品逐行计算；批次级取风险最高化学品为驱动项。', '不得只按检测值倍数排序而忽略面积与时长。'),
    ('CHEM-10', '危害与概率评分', '危害分H：甲醛=3（刺激/致敏，急性可逆为主）；偶氮芳香胺=4（致癌隐忧，潜伏且禁用）。概率分P按相关客诉/已售千件：<0.5=P1，0.5~<1=P2，1~<2=P3，≥2=P4；确认超标最低P3，预警区最低P2。', '相关客诉只计皮肤红斑/瘙痒/刺激/皮疹；物流、尺码、洗涤剂归因和重复单剔除。', '偶氮致癌效应潜伏期长，客诉少不得自动降P。'),
    ('CHEM-11', '风险矩阵', '风险分=H×E×P。R4严重：超标且风险分≥36，或检测值≥2倍限值，或联苯胺≥30且ER≥0.8；R3高：任一超标或风险分≥18；R2中：预警区或风险分≥8；其余R1低。合格批最高封顶R2。', '批次级风险取甲醛/偶氮两项最高等级。', '合规但未超标的高暴露预警批不得因分数高而直接召回，应先复测与因果核验。'),
    ('CHEM-12', '处置与召回映射', '公司内部召回等级参照国内缺陷消费品风险管理的严重性×可能性思路，不替代监管定性：R4严重→一级召回/24小时消费者通知；R3高→二级召回/48小时消费者通知；R2中→不召回但停补货、复测、加严监控；R1低→正常销售。', '控制范围=已售消费者件+仓内+门店+在途+质量留存；消费者召回件只计已售，留存样另封档。', '偶氮不合格不可返工后上架；甲醛超标只有复测验证合格才可重新处理，优先销毁/退厂。'),
]
for r in rules:
    ws.append(list(r))
finish(ws)

ws = wb.create_sheet('限量与方法')
hdr = ['项目', 'A类婴幼儿限值/要求', '检测方法', '本题判定物', '标准依据', '备注']
setup_sheet(ws, '附件01-2 GB 31701限量口径与检测方法', hdr, [22, 24, 28, 28, 26, 48])
for row in [
    ('甲醛含量', '≤20 mg/kg', 'GB/T 2912.1 水萃取法', '游离和水解甲醛', 'GB 31701-2015引用GB 18401基本安全技术要求', 'A类婴幼儿用品最严口径'),
    ('可分解致癌芳香胺染料', '禁用；致癌芳香胺限量值≤20 mg/kg', 'GB/T 17592；4-氨基偶氮苯按GB/T 23344', '联苯胺（CAS 92-87-5）', 'GB 31701-2015及GB 18401附录清单', '任一清单胺超限即判不合格'),
    ('产品类别', '36个月及以下婴幼儿纺织产品必须符合A类', '标签+适用年龄核验', '爬服/睡袋', 'GB 31701-2015', '本题不使用B类或C类放宽口径'),
]:
    ws.append(list(row))
finish(ws)

ws = wb.create_sheet('暴露参数')
hdr = ['参数', '数值', '单位', '来源/含义', '保守性说明']
setup_sheet(ws, '附件01-3 筛查暴露模型参数', hdr, [24, 14, 14, 64, 54])
for row in [
    ('甲醛迁移系数k', K_FORM, 'h^-1', '内部湿热皮肤接触模拟：单位小时内可迁移比例', '取筛查上限，用于排序而非毒理诊断'),
    ('偶氮芳香胺迁移系数k', K_AZO, 'h^-1', '内部汗渍摩擦接触模拟：单位小时内可迁移比例', '致癌隐忧不按急性客诉反推'),
    ('参比接触面积', REF_AREA, 'cm²', '一件高接触婴幼儿连体服的参比面积', '固定参比，便于跨批次比较'),
    ('参比面料克重', REF_GRAMMAGE, 'g/m²', '棉针织参比克重', '与实际SKU克重分开'),
    ('参比穿着时长', REF_WEAR, 'h/day', '婴幼儿日均近身穿着参比', '睡袋按夜间穿着另取9~10h'),
    ('甲醛参比剂量Dref', round(REF_DOSE_FORM, 5), 'mg/day', '20 mg/kg×0.018 kg×0.004×8h', 'ER=1的锚点'),
    ('偶氮参比剂量Dref', round(REF_DOSE_AZO, 6), 'mg/day', '20 mg/kg×0.018 kg×0.0008×8h', 'ER=1的锚点'),
]:
    ws.append(list(row))
finish(ws)

ws = wb.create_sheet('风险矩阵')
hdr = ['维度', '分值/等级', '判据', '解释']
setup_sheet(ws, '附件01-4 危害×暴露×概率矩阵', hdr, [18, 16, 62, 56])
for row in [
    ('危害H', '3', '甲醛', '皮肤/呼吸道刺激与致敏，急性可逆为主；仍属A类强制限量'),
    ('危害H', '4', '可分解致癌芳香胺（联苯胺）', '禁用偶氮裂解物，潜伏期长，客诉不能完整观测'),
    ('暴露E', 'E1/E2/E3/E4', 'ER<0.5 / 0.5~<1 / 1~<2 / ≥2', '由检测值×接触面积×克重×迁移系数×穿着时长推出'),
    ('概率P', 'P1/P2/P3/P4', '相关客诉率<0.5 / 0.5~<1 / 1~<2 / ≥2件/千件', '确认超标最低P3；预警区最低P2'),
    ('风险R', 'R4严重', '超标且分≥36，或≥2倍限值，或联苯胺≥30且ER≥0.8', '一级召回'),
    ('风险R', 'R3高', '任一超标或风险分≥18', '二级召回'),
    ('风险R', 'R2中', '预警区或风险分≥8；合格批最高封顶R2', '复测/停补货/监控'),
    ('风险R', 'R1低', '其余', '正常放行'),
]:
    ws.append(list(row))
finish(ws)

ws = wb.create_sheet('处置召回口径')
hdr = ['风险等级', '召回等级', '时限', '库存处置', '消费者处置', '适用条件']
setup_sheet(ws, '附件01-5 批次处置与召回等级映射', hdr, [12, 16, 24, 48, 48, 44])
for row in [
    ('R4严重', '一级召回（内部CR-1）', '即时停售；24h内通知消费者', '仓内/门店/在途全量封存；优先销毁或退厂，禁止直接翻仓再售', '短信/App/客服外呼，退货退款并承担逆向物流', '严重暴露或禁用偶氮高浓度证据'),
    ('R3高', '二级召回（内部CR-2）', '24h内停售；48h内通知消费者', '全量封存隔离，批次复检后销毁/退厂', '订单页+短信通知，退货退款', '确认超标但暴露严重度低于R4'),
    ('R2中', '不召回', '24h内停补货；7日内复测', '临界批剩余库存暂缓发售；合格预警批加严抽检', '不主动召回，加强客服解释与症状监测', '检测值在预警区或不确定度跨限值但复测未确认超标'),
    ('R1低', '无需召回', '常规', '正常销售', '常规售后', '合格且低暴露低概率'),
]:
    ws.append(list(row))
finish(ws)
wb.save(os.path.join(ATT, '附件01_GB31701限量与暴露风险规则.xlsx'))
print('att01 done')

# ============================================================
# 附件02 第三方检测台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '成品检测明细'
hdr = ['样品编号', '成品批次', 'SKU', '产品名称', '染整批', '送检日期', '甲醛均值mg/kg', '甲醛不确定度±',
       '甲醛判定', '联苯胺mg/kg', '联苯胺不确定度±', '偶氮判定', '报告编号', '实验室']
setup_sheet(ws, '棉朵BloomBaby · 附件02-1 第三方化学检测明细（2026-01-05~01-09）', hdr,
            [13, 14, 10, 18, 15, 12, 14, 13, 16, 14, 15, 16, 18, 22])
for i, b in enumerate(BATCHES, 1):
    form_j = '不合格(>20)' if b['form'] > LIMIT else ('预警合格(16~20)' if b['form'] >= WARN_LEVEL else '合格')
    azo_j = '不合格(>20)' if b['azo'] > LIMIT else '未检出(<5)'
    rep = 'LAB-TX-2601-%03d' % (100 + i)
    ws.append(['S%03d' % i, b['batch'], b['sku'], SKU[b['sku']]['name'], b['lot'], TEST_END.isoformat(),
               b['form'], b['unc_f'], form_j, money(b['azo'], b['azo'] == 0), (b['unc_a'] or '-'), azo_j, rep, '华测纺检中心（CMA/CNAS，化名）'])
finish(ws)

ws = wb.create_sheet('原辅料染整链')
hdr = ['链路编号', '供应商', '纤维/纱线批', '坯布批', '染整/后整理批', '工艺', '涉及成品批次', '异常根因线索']
setup_sheet(ws, '附件02-2 原辅料—染整—成品批关联', hdr, [12, 24, 16, 17, 18, 44, 52, 62])
for cid, c in CHAINS.items():
    bs = '、'.join(b['batch'] for b in BATCHES if b['chain'] == cid)
    ws.append([cid, c['supplier'], c['fiber'], c['greige'], c['finish'], c['process'], bs, c['root']])
finish(ws)

ws = wb.create_sheet('复检与不确定度')
hdr = ['批次', '项目', '初检值', '复测均值', '不确定度±', '区间是否跨限值', '结论', '处理纪律']
setup_sheet(ws, '附件02-3 复检结果与测量不确定度', hdr, [14, 24, 12, 12, 13, 18, 24, 58])
for b in BATCHES:
    cross_f = '是' if b['form'] + b['unc_f'] > LIMIT and b['form'] <= LIMIT else ('不适用' if b['form'] > LIMIT else '否')
    form_conc = '确认超标' if b['form'] > LIMIT else ('临界预警' if cross_f == '是' or b['form'] >= WARN_LEVEL else '合格')
    ws.append([b['batch'], '甲醛', b['form'], b['form'], b['unc_f'], cross_f, form_conc,
               '超标批以复测均值判定；临界预警批不得用平均值靠近限值直接放行'])
    if b['azo'] > 0:
        ws.append([b['batch'], '联苯胺', b['azo'], b['azo'], b['unc_a'], '否', '确认超标', '禁用偶氮裂解胺>20即不合格，暴露低不得冲抵'])
finish(ws)

ws = wb.create_sheet('方法摘要')
hdr = ['项目', '方法标准', '样品处理', '定量/检出口径', '质量控制口径']
setup_sheet(ws, '附件02-4 检测方法摘要', hdr, [22, 24, 52, 38, 48])
for row in [
    ('甲醛', 'GB/T 2912.1', '剪碎混匀后水萃取，乙酰丙酮显色分光光度法', 'mg/kg，报告均值±扩展不确定度', '每批至少2个平行样；批间复测偏差≤5%'),
    ('可分解致癌芳香胺', 'GB/T 17592', '还原裂解后GC-MS/HPLC定性定量', '清单胺单项mg/kg；检出限5mg/kg', '本题联苯胺>20判不合格；ND筛查按5上界'),
    ('4-氨基偶氮苯', 'GB/T 23344', '专项确认', 'mg/kg', '本题未检出，不作为风险驱动项'),
]:
    ws.append(list(row))
finish(ws)
wb.save(os.path.join(ATT, '附件02_第三方化学检测台账.xlsx'))
print('att02 done')

# ============================================================
# 附件03 接触参数与穿着场景
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = 'SKU接触参数'
hdr = ['SKU', '产品名称', '品类', '适用月龄', '加权直接接触面积cm²', '面料克重g/m²', '接触面料质量kg', '日均穿着时长h/day', '接触场景说明']
setup_sheet(ws, '棉朵BloomBaby · 附件03-1 SKU皮肤接触面积与穿着时长参数', hdr,
            [10, 20, 8, 12, 20, 15, 17, 19, 60])
for sku, s in SKU.items():
    ws.append([sku, s['name'], s['category'], s['ages'], s['area'], s['grammage'], round(s['mass'], 5), s['wear'], s['contact']])
finish(ws)

ws = wb.create_sheet('部位面积拆解')
hdr = ['SKU', '部位', '直接接触面积cm²', '拆解依据']
setup_sheet(ws, '附件03-2 部位面积拆解（加权尺码口径）', hdr, [10, 24, 18, 72])
parts = {
    'CRW-L01': [('前身躯干', 310), ('后背躯干', 300), ('袖部', 180), ('腿部', 150), ('领口/脚口', 40)],
    'CRW-S02': [('前身躯干', 260), ('后背躯干', 250), ('袖部', 70), ('腿部', 100), ('领口/腿口', 40)],
    'SLP-V03': [('领口/袖窿', 120), ('胸背内衬局部', 220), ('腿部开口', 80)],
    'SLP-L04': [('前后躯干', 500), ('袖部', 180), ('腿部', 140), ('领口/脚口', 40)],
}
for sku, rows in parts.items():
    total = sum(x[1] for x in rows)
    for part, area in rows:
        ws.append([sku, part, area, '纸样展开面积×直接接触比例×尺码销售权重；合计%dcm²' % total])
finish(ws)

ws = wb.create_sheet('穿着行为分层')
hdr = ['SKU', '月龄层', '销量占比', '日均穿着时长h', '直接皮肤穿着比例', '加权处理']
setup_sheet(ws, '附件03-3 月龄×穿着行为分层（客服问卷n=624）', hdr, [10, 14, 12, 17, 19, 60])
behavior = {
    'CRW-L01': [('3-6月', '38%', 11.0, '92%'), ('7-12月', '62%', 9.4, '88%')],
    'CRW-S02': [('3-9月', '44%', 8.5, '90%'), ('10-18月', '56%', 7.6, '86%')],
    'SLP-V03': [('0-6月', '35%', 9.6, '42%'), ('7-18月', '65%', 8.7, '38%')],
    'SLP-L04': [('6-12月', '48%', 10.4, '76%'), ('13-24月', '52%', 9.6, '72%')],
}
for sku, rows in behavior.items():
    for age, share, hours, direct in rows:
        ws.append([sku, age, share, hours, direct, '销售权重×直接皮肤比例校正后进入附件03-1加权值'])
finish(ws)

ws = wb.create_sheet('参数来源')
hdr = ['参数', '来源', '使用纪律']
setup_sheet(ws, '附件03-4 参数来源与使用纪律', hdr, [24, 70, 58])
for row in [
    ('接触面积', '2025Q4纸样CAD展开面积×尺码销量权重×直接皮肤比例', '只计皮肤直接接触；睡袋叠穿内衣部分不计入'),
    ('面料克重', '成品面料入库检验均值', '同一SKU跨批次克重差异<3%，本题统一用SKU代表值'),
    ('穿着时长', '2025-12客服问卷n=624与售后尺码咨询记录交叉校验', '时长为日均值；不取极端值，避免把筛查量误作医学剂量'),
    ('迁移系数', '内部湿热/汗渍摩擦模拟', '仅用于风险排序；合规判定仍以GB 31701限值为准'),
]:
    ws.append(list(row))
finish(ws)
wb.save(os.path.join(ATT, '附件03_接触面积与穿着时长参数.xlsx'))
print('att03 done')

# ============================================================
# 附件04 批次追溯与库存销售扩散
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '批次树'
hdr = ['链路编号', '纤维/纱线批', '坯布批', '染整/后整理批', '成品批次', 'SKU', '生产线', '生产日期', '产量件', '扩散逻辑']
setup_sheet(ws, '棉朵BloomBaby · 附件04-1 原料→染整→成品批次树', hdr,
            [11, 15, 16, 18, 14, 10, 14, 12, 10, 74])
for b in BATCHES:
    c = CHAINS[b['chain']]
    if b['chain'] == 'CH-FIN-D':
        logic = 'FIN-FR-2512D跨杭州L2/嘉兴L2与爬服/长袖睡袋两类产品扩散；同一后整理批为共同暴露源'
    elif b['chain'] == 'CH-AZO-C':
        logic = 'DYE-AZ-2512C跨湖州L2/嘉兴L1与短袖爬服/背心睡袋扩散；同一印花浆替代投料为共同暴露源'
    else:
        logic = '独立常规染整链，无跨批次异常扩散证据'
    ws.append([b['chain'], c['fiber'], c['greige'], c['finish'], b['batch'], b['sku'], b['line'], b['prod_date'], b['production'], logic])
finish(ws)

ws = wb.create_sheet('库存销售快照')
hdr = ['成品批次', 'SKU', '产量件', '已售件', '仓内件', '门店件', '在途件', '质量留存/样件', '未售流通件', '快照日']
setup_sheet(ws, '附件04-2 批次库存与销售快照（基准日2026-01-12）', hdr,
            [14, 10, 10, 10, 10, 10, 10, 15, 13, 12])
for b in BATCHES:
    unsold = b['production'] - b['sold']
    ws.append([b['batch'], b['sku'], b['production'], b['sold'], b['warehouse'], b['store'], b['intransit'], b['reserve'], unsold, BASE.isoformat()])
ws.append(['合计', '', sum(b['production'] for b in BATCHES), sum(b['sold'] for b in BATCHES),
           sum(b['warehouse'] for b in BATCHES), sum(b['store'] for b in BATCHES), sum(b['intransit'] for b in BATCHES),
           sum(b['reserve'] for b in BATCHES), sum(b['production'] - b['sold'] for b in BATCHES), ''])
finish(ws)

ws = wb.create_sheet('渠道扩散')
hdr = ['成品批次', 'SKU', '已售件', '天猫', '京东', '抖音', '线下门店', '独立站', '扩散说明']
setup_sheet(ws, '附件04-3 已售商品渠道扩散拆分', hdr, [14, 10, 10, 10, 10, 10, 11, 10, 68])
for b in BATCHES:
    a = alloc_units(b['sold'])
    ws.append([b['batch'], b['sku'], b['sold'], a['天猫'], a['京东'], a['抖音'], a['线下门店'], a['独立站'],
               '线上平台与线下门店同时扩散；召回通知须覆盖五渠道订单'])
finish(ws)

ws = wb.create_sheet('供应商过程记录')
hdr = ['链路编号', '供应商', '异常时间窗', '过程记录', '影响判断']
setup_sheet(ws, '附件04-4 供应商染整过程记录摘要', hdr, [12, 24, 22, 76, 66])
for row in [
    ('CH-FIN-D', '绍兴恒柔纺织有限公司', '2025-12-04~12-19', 'RA-88防皱树脂整理剂批次RA88-2512-03游离甲醛偏高；L2固化温度记录低于工艺下限6~9℃。', '同染整批FIN-FR-2512D覆盖CL01-2512B、CL01-2512C、SL04-2512I三个成品批，构成甲醛扩散链。'),
    ('CH-AZO-C', '苏州锦染针织有限公司', '2025-12-05~12-21', '印花浆P-RED-2512-11发生替代投料；来料COA与现场留样不一致，GC-MS复核检出联苯胺。', '同染整批DYE-AZ-2512C覆盖CS02-2512E、CS02-2512F、SV03-2512H三个成品批，构成偶氮扩散链。'),
    ('CH-NAT-*', '宁波云棉针织有限公司等', '2025-10~12', '常规本白/活性印花链，无异常温度或替代投料记录。', 'CL01-2510K属接近限值预警批，不并入异常扩散链。'),
]:
    ws.append(list(row))
finish(ws)
wb.save(os.path.join(ATT, '附件04_批次追溯与库存销售扩散.xlsx'))
print('att04 done')

# ============================================================
# 附件05 客诉与概率证据
# ============================================================
complaint_rows = []
channels = ['天猫', '京东', '抖音', '线下门店', '独立站']
symptoms = ['皮肤红斑', '瘙痒', '异味刺激', '皮疹']
idx = 1
for bi, b in enumerate(BATCHES):
    prod_date = dt.date.fromisoformat(b['prod_date'])
    usable_span = max(1, (COMPLAINT_END - prod_date).days - 3)
    for j in range(b['complaints']):
        if b['form'] > LIMIT:
            sym = symptoms[(j + bi) % 4]
            severity = '中度' if j % 5 == 2 else '轻度'
            med = '是' if severity == '中度' else '否'
            credibility = '高' if severity == '中度' else '中'
        elif b['azo'] > LIMIT:
            sym = '瘙痒' if j % 2 == 0 else '皮肤红斑'
            severity = '轻度'
            med = '否'
            credibility = '低-中（潜伏期效应不能由急性客诉排除）'
        else:
            sym = symptoms[(j + 1) % 4]
            severity = '轻度'
            med = '否'
            credibility = '中' if b['form'] >= WARN_LEVEL else '低'
        d = prod_date + dt.timedelta(days=3 + (idx * 7 + j * 5 + bi) % usable_span)
        complaint_rows.append(['IR-%04d' % idx, b['batch'], b['sku'], d.isoformat(), channels[(idx + bi) % 5],
                               sym, severity, med, credibility, '是'])
        idx += 1
# 剔除样例：保留在台账但不进入概率分子
excluded = [
    ('IR-X001', 'CL01-2512B', '重复提交同一订单', '否'),
    ('IR-X002', 'CL01-2512B', '尺码不合，无皮肤症状', '否'),
    ('IR-X003', 'CS02-2511D', '新换洗衣液，无法归因产品', '否'),
    ('IR-X004', 'SL04-2512I', '物流破损投诉', '否'),
    ('IR-X005', 'CL01-2510K', '重复提交同一订单', '否'),
    ('IR-X006', 'SV03-2511G', '成人过敏史，婴幼儿未接触', '否'),
    ('IR-X007', 'SL04-2511J', '洗涤方式争议，无皮肤症状', '否'),
]
for cid, batch, reason, inc in excluded:
    complaint_rows.append([cid, batch, BY_BATCH[batch]['sku'], '2025-12-30', '客服工单', reason, '不适用', '否', '剔除', inc])

wb = openpyxl.Workbook()
ws = wb.active
ws.title = '客诉明细'
hdr = ['工单号', '批次', 'SKU', '日期', '渠道', '症状/剔除原因', '严重度', '就医佐证', '因果可信度', '纳入概率计算']
setup_sheet(ws, '棉朵BloomBaby · 附件05-1 皮肤相关客诉明细（窗口2025-11-15~2026-01-10）', hdr,
            [11, 14, 10, 12, 10, 24, 10, 10, 32, 14])
for row in complaint_rows:
    ws.append(row)
finish(ws)

ws = wb.create_sheet('批次概率汇总')
hdr = ['批次', '已售件', '纳入相关客诉件', '相关客诉率/千件', 'P分', '解释']
setup_sheet(ws, '附件05-2 批次概率证据汇总', hdr, [14, 10, 15, 16, 8, 70])
for b in ROWS:
    ws.append([b['batch'], b['sold'], b['complaints'], round(b['complaint_rate'], 3), b['driver']['p'],
               '确认超标批最低P3；偶氮潜伏期客诉少不得降级；重复/非皮肤/外部归因工单已剔除'])
finish(ws)

ws = wb.create_sheet('使用行为调查')
hdr = ['调查项', '样本/证据', '结果', '对暴露量化的影响']
setup_sheet(ws, '附件05-3 使用行为调查摘要', hdr, [24, 24, 58, 62])
for row in [
    ('问卷样本', 'n=624', '爬服日均穿着7.6~11.0h；睡袋夜间穿着8.7~10.4h', '支撑附件03穿着时长加权值'),
    ('首次洗涤', 'n=624', '71%消费者会洗后穿；29%拆封即穿', '本题按未洗涤保守情景，不把首次洗涤作为风险削减'),
    ('叠穿习惯', '背心睡袋子样本n=214', '62%叠穿长袖内衣，38%短袖/直接接触面积较高', '背心睡袋只计领口/袖窿/胸背局部直接接触'),
    ('门店反馈', '6城18店', '长袖爬服冬季作为贴身层比例高', 'CRW-L01按10h/day高接触口径'),
]:
    ws.append(list(row))
finish(ws)

ws = wb.create_sheet('医学严重度口径')
hdr = ['严重度', '定义', '本题使用情况', '风险解释纪律']
setup_sheet(ws, '附件05-4 客诉严重度与风险解释口径', hdr, [12, 58, 52, 60])
for row in [
    ('轻度', '短暂红斑/瘙痒/异味刺激，未就医或仅客服指导观察', '大部分甲醛与预警批客诉', '可作为概率证据，不单独证明严重健康损害'),
    ('中度', '皮疹持续≥24h或有就医/用药佐证', '甲醛超标链有少量中度工单', '提高概率可信度；不改变危害分类'),
    ('重度', '住院、严重过敏或不可逆损害', '本题未发生', '不得虚构严重结局；偶氮致癌隐忧按危害属性处理'),
]:
    ws.append(list(row))
finish(ws)
wb.save(os.path.join(ATT, '附件05_客诉与概率证据.xlsx'))
print('att05 done')

# ============================================================
# deliverable《婴幼儿纺织品化学残留风险评估与批次处置表.xlsx》
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '评估总览'
hdr = ['项目', '结果', '口径/依据', '备注']
setup_sheet(ws, '棉朵BloomBaby · 婴幼儿纺织品化学残留风险评估与批次处置表 · 总览（基准日2026-01-12）', hdr,
            [22, 66, 30, 62])
total_prod = sum(b['production'] for b in BATCHES)
total_sold = sum(b['sold'] for b in BATCHES)
noncomp_prod = sum(b['production'] for b in NONCOMP)
noncomp_sold = sum(b['sold'] for b in NONCOMP)
noncomp_unsold = noncomp_prod - noncomp_sold
crit_prod = sum(b['production'] for b in CRITICAL)
crit_sold = sum(b['sold'] for b in CRITICAL)
crit_unsold = crit_prod - crit_sold
high_prod = sum(b['production'] for b in HIGH)
high_sold = sum(b['sold'] for b in HIGH)
high_unsold = high_prod - high_sold
comp_sold = total_sold - noncomp_sold
comp_compl = sum(b['complaints'] for b in ROWS) - sum(b['complaints'] for b in NONCOMP)
noncomp_compl = sum(b['complaints'] for b in NONCOMP)
summary_rows = [
    ('评估范围', '12个成品批；爬服7批+睡袋5批；产量55,800件、已售36,200件', '附件02/04', '覆盖CRW-L01/CRW-S02/SLP-V03/SLP-L04四个SKU'),
    ('合规结论', '不合格6批；预警合格2批；低风险合格4批', 'CHEM-02/03/04', '甲醛超标3批；联苯胺超标3批'),
    ('风险分布', 'R4严重4批、R3高2批、R2中2批、R1低4批', 'CHEM-09~11', '批次级取甲醛/偶氮最高等级'),
    ('召回总范围', '27,900件生产量，其中已售16,200件、未售流通及留存11,700件', '附件04快照', '仅限6个不合格批；预警合格批不纳入召回'),
    ('一级召回', '4批18,700件生产量；已售11,350件、未售7,350件', 'R4严重映射CR-1', 'CL01-2512B/C、SV03-2512H、SL04-2512I'),
    ('二级召回', '2批9,200件生产量；已售4,850件、未售4,350件', 'R3高映射CR-2', 'CS02-2512E/F'),
    ('客诉概率证据', '不合格批相关客诉31件/16,200件=1.914件/千件；其余批13件/20,000件=0.650件/千件', '附件05', '偶氮致癌隐忧为潜伏风险，不能因急性客诉少而降级'),
    ('扩散链', 'FIN-FR-2512D扩散3批；DYE-AZ-2512C扩散3批', '附件04批次树', '两条独立化学污染链，不合并归因'),
    ('核心结论', '长袖高接触+长时间穿着显著放大甲醛暴露；偶氮即使ER低于1也因禁用属性与合规门槛触发召回', 'CHEM-04/07/08', '暴露量化用于排序与召回优先级，不能冲抵强制限量'),
]
for row in summary_rows:
    ws.append(list(row))
finish(ws)

ws = wb.create_sheet('暴露量化明细')
hdr = ['批次', 'SKU', '化学品', '检测值mg/kg', '计算浓度mg/kg', '接触面积cm²', '接触面料质量kg', '迁移系数h^-1',
       '穿着时长h/day', '化学存量mg', '日潜在迁移量mg/day', '参比剂量mg/day', '暴露比ER', 'E分', '说明']
setup_sheet(ws, '报告 · 检测值×接触面积×穿着时长暴露量化（24行=12批×2项）', hdr,
            [14, 10, 24, 14, 15, 14, 17, 14, 16, 14, 20, 17, 12, 8, 52])
for b in ROWS:
    for c in b['chems']:
        ws.append([b['batch'], b['sku'], c['label'], money(c['measured'], c['nd']), round(c['calc_conc'], 1),
                   SKU[b['sku']]['area'], round(c['mass'], 5), K_AZO if c['chem'] == 'azo' else K_FORM,
                   SKU[b['sku']]['wear'], round(c['inventory'], 6), round(c['dose'], 7),
                   round(REF_DOSE_AZO if c['chem'] == 'azo' else REF_DOSE_FORM, 6), round(c['er'], 4), c['e'],
                   'ND按5mg/kg筛查上限' if c['nd'] else '按复测均值'])
finish(ws)

ws = wb.create_sheet('批次风险分级')
hdr = ['批次', '甲醛mg/kg', '联苯胺mg/kg', '合规结论', '客诉率/千件', '驱动项', 'H', 'E', 'P', '风险分', '风险等级', '推导链']
setup_sheet(ws, '报告 · 批次级危害×暴露×概率分级', hdr,
            [14, 12, 14, 13, 14, 24, 6, 6, 6, 10, 11, 86])
for b in ROWS:
    d = b['driver']
    if d['exceed'] and b['grade'] == 'R4严重' and d['chem'] == 'azo':
        reason = '超标触发合规门槛；联苯胺≥30且ER≥0.8触发R4严重'
    elif d['exceed'] and b['grade'] == 'R4严重':
        reason = '超标触发合规门槛；高暴露/高客诉使风险分达到R4'
    elif d['exceed']:
        reason = '超标触发合规门槛，最低R3高'
    elif b['compliance'] == '预警合格' and b['batch'] == 'CL01-2510K':
        reason = '未超标；不确定度跨限值且高暴露，封顶为R2中'
    elif b['compliance'] == '预警合格':
        reason = '未超标；预警区与客诉证据，封顶为R2中'
    else:
        reason = '未超标且低暴露低概率'
    chain = 'H%d×E%d×P%d=%d；%s' % (d['hazard'], d['e'], d['p'], d['score'], reason)
    ws.append([b['batch'], b['form'], money(b['azo'], b['azo'] == 0), b['compliance'], round(b['complaint_rate'], 3),
               d['label'], d['hazard'], d['e'], d['p'], d['score'], b['grade'], chain])
finish(ws)

ws = wb.create_sheet('批次扩散链')
hdr = ['链路', '染整/后整理批', '异常根因', '扩散成品批', '涉及SKU', '产量件', '已售件', '未售件', '追溯结论']
setup_sheet(ws, '报告 · 原料—染整—成品批次树与扩散逻辑链', hdr,
            [12, 18, 54, 46, 28, 10, 10, 10, 56])
for cid in ['CH-FIN-D', 'CH-AZO-C']:
    bs = [b for b in ROWS if b['chain'] == cid]
    c = CHAINS[cid]
    ws.append([cid, c['finish'], c['root'], '、'.join(b['batch'] for b in bs), '、'.join(sorted(set(b['sku'] for b in bs))),
               sum(b['production'] for b in bs), sum(b['sold'] for b in bs), sum(b['unsold'] for b in bs),
               '同一染整批跨生产线/跨SKU扩散，须整链召回而非只处理首个检出批'])
finish(ws)

ws = wb.create_sheet('批次处置与召回')
hdr = ['批次', '风险等级', '召回/处置级别', '生产范围件', '消费者召回件', '封存未售件', '停售时限', '消费者通知时限', '处置动作', '责任方']
setup_sheet(ws, '报告 · 批次处置与召回建议', hdr,
            [14, 11, 19, 13, 15, 13, 20, 20, 68, 20])
for b in ROWS:
    if b['grade'] == 'R4严重':
        level = '一级召回（CR-1）'
        stop = '即时（2026-01-12 18:00前）'
        notice = '24小时内'
        action = '全渠道停售；仓内/门店/在途封存；质量留存另封档；已售退货退款；不合格品销毁或退厂，禁止返工后直接上架'
    elif b['grade'] == 'R3高':
        level = '二级召回（CR-2）'
        stop = '24小时内'
        notice = '48小时内'
        action = '全渠道停售；仓内/门店/在途封存隔离；质量留存另封档；已售召回；偶氮不合格品销毁/退厂并追查印花浆替代投料'
    elif b['grade'] == 'R2中':
        level = '不召回·预警控制'
        stop = '停止补货'
        notice = '不主动通知'
        if b['batch'] == 'CL01-2510K':
            action = '不确定度跨限值且ER>1；剩余库存暂缓发售，7日内双倍样本复测，复测合格前不补货'
        else:
            action = '预警合格批；继续销售但停止补货，7日内复测并跟踪皮肤客诉'
    else:
        level = '正常销售'
        stop = '无'
        notice = '无'
        action = '常规放行；纳入季度抽检'
    ws.append([b['batch'], b['grade'], level, b['production'], b['sold'] if b['grade'] in ('R3高', 'R4严重') else 0,
               b['unsold'] if b['grade'] in ('R3高', 'R4严重') else 0, stop, notice, action,
               '品质合规部/供应链/渠道运营'])
finish(ws)

ws = wb.create_sheet('口径与复核')
hdr = ['复核项', '数值/公式', '复核结果']
setup_sheet(ws, '报告 · 口径说明与结果复核', hdr, [30, 74, 68])
check_rows = [
    ('甲醛参比剂量', '20×0.018×0.004×8=0.01152 mg/day', '与附件01 CHEM-08一致'),
    ('偶氮参比剂量', '20×0.018×0.0008×8=0.002304 mg/day', '与附件01 CHEM-08一致'),
    ('甲醛最高暴露', 'SL04-2512I：42.5×0.01634×0.004×10=0.027778 mg/day；ER=2.4113', '暴露量=检测值×接触质量×迁移系数×时长'),
    ('联苯胺最高暴露', 'SV03-2512H：31.2×0.00840×0.0008×9=0.001887 mg/day；ER=0.8190', 'ER<1但禁用项仍触发召回'),
    ('风险分布', 'R4=4、R3=2、R2=2、R1=4（分母=12批）', '与批次风险分级表一致'),
    ('召回范围', '6个不合格批合计27,900件；已售16,200件、未售11,700件', '与附件04库存销售快照一致'),
    ('批次树', 'FIN-FR-2512D→3批；DYE-AZ-2512C→3批', '两条污染链独立追溯'),
    ('模型边界', 'D与ER为筛查排序指标，不是医学剂量；强制合规判定优先', '不合格不得被低暴露冲抵'),
    ('召回等级边界', '一级/二级为公司内部CR-1/CR-2映射，参照严重性×可能性管理思路', '不替代监管部门对缺陷消费品召回的正式定性'),
]
for row in check_rows:
    ws.append(list(row))
finish(ws)
wb.save(os.path.join(DEL, '婴幼儿纺织品化学残留风险评估与批次处置表.xlsx'))
print('deliverable done')

# ============================================================
# stats.json
# ============================================================
stats = dict(
    base_date=BASE.isoformat(),
    test_window=[TEST_START.isoformat(), TEST_END.isoformat()],
    complaint_window=[COMPLAINT_START.isoformat(), COMPLAINT_END.isoformat()],
    standard=dict(code='GB 31701-2015', formaldehyde_limit_mgkg=LIMIT, azo_amine_limit_mgkg=LIMIT,
                  warning_low_mgkg=WARN_LEVEL, azo_lod_mgkg=LOD_AZO,
                  methods={'formaldehyde': 'GB/T 2912.1', 'azo': 'GB/T 17592/GB/T 23344'}),
    exposure_model=dict(
        formula='D=C(mg/kg)×[A(cm²)×G(g/m²)/10^7](kg)×k(h^-1)×T(h/day)',
        k_formaldehyde=K_FORM, k_azo=K_AZO, ref_area_cm2=REF_AREA, ref_grammage=REF_GRAMMAGE,
        ref_wear_h=REF_WEAR, ref_mass_kg=REF_MASS, ref_dose_form=REF_DOSE_FORM, ref_dose_azo=REF_DOSE_AZO,
    ),
    sku_params={k: dict(name=v['name'], area_cm2=v['area'], grammage=v['grammage'], mass_kg=round(v['mass'], 6), wear_h=v['wear']) for k, v in SKU.items()},
    totals=dict(batches=len(BATCHES), production=total_prod, sold=total_sold,
                complaints=sum(b['complaints'] for b in BATCHES),
                noncomp_batches=len(NONCOMP), noncomp_production=noncomp_prod,
                noncomp_sold=noncomp_sold, noncomp_unsold=noncomp_unsold,
                risk_distribution=dict(R4=len(CRITICAL), R3=len(HIGH), R2=len(MEDIUM), R1=len(LOW)),
                critical_recall=dict(batches=len(CRITICAL), production=crit_prod, sold=crit_sold, unsold=crit_unsold),
                high_recall=dict(batches=len(HIGH), production=high_prod, sold=high_sold, unsold=high_unsold),
                noncomp_complaint_rate=round(noncomp_compl / noncomp_sold * 1000, 3),
                other_complaint_rate=round(comp_compl / comp_sold * 1000, 3)),
    batches={b['batch']: dict(
        sku=b['sku'], chain=b['chain'], lot=b['lot'], production=b['production'], sold=b['sold'],
        warehouse=b['warehouse'], store=b['store'], intransit=b['intransit'], reserve=b['reserve'], unsold=b['unsold'],
        form=b['form'], azo=b['azo'], complaints=b['complaints'], complaint_rate=round(b['complaint_rate'], 4),
        compliance=b['compliance'], grade=b['grade'], driver=b['driver']['label'],
        h=b['driver']['hazard'], e=b['driver']['e'], p=b['driver']['p'], score=b['driver']['score'],
        exposure={c['chem']: dict(calc_conc=round(c['calc_conc'], 4), inventory_mg=round(c['inventory'], 6),
                                  dose_mgday=round(c['dose'], 7), er=round(c['er'], 4), e=c['e'], grade=c['grade'])
                  for c in b['chems']}
    ) for b in ROWS},
    chains={cid: dict(finish=CHAINS[cid]['finish'], batches=[b['batch'] for b in ROWS if b['chain'] == cid],
                      production=sum(b['production'] for b in ROWS if b['chain'] == cid),
                      sold=sum(b['sold'] for b in ROWS if b['chain'] == cid),
                      root=CHAINS[cid]['root']) for cid in ['CH-FIN-D', 'CH-AZO-C']},
    channel_sold={ch: sum(alloc_units(b['sold'])[ch] for b in BATCHES) for ch, _ in CHANNEL_W},
    channel_sold_noncomp={ch: sum(alloc_units(b['sold'])[ch] for b in NONCOMP) for ch, _ in CHANNEL_W},
)
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
