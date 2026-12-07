#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037445799546678 核验商品检验报告（P2 meta_hit=false）：出厂抽检报告核验
# 场景：棉朵BloomBaby质量管理部核验供应商恒源纸品2025年10~12月6份婴儿纸尿裤
# 出厂检验报告（HY-CC-2025-101~106，NB/XL/S三规格）。
# 核验程序T1~T5：T1批次一致性（批号追溯链+日期链）、T2抽样方案符合性
# （批量→样本量+8项必检项目覆盖）、T3数据真实性判例J1~J4、T4报告要素16项、
# T5判定结论复核（数据重算vs报告结论）。
# 缺陷：重大4/重要10/一般1=15项；处置=可放行1/附条件1/退回补检2/作废重检1/不合格品1。
# 与同s3姊妹题差异化：T5=来料检验报告（要素+标准符合性）、T8=市场抽检（机构资质+
# 判定复核）；本题=出厂批次一致性+数据真实性判例为独有判分点。
# 自包含：报告/生产批/发货批/基线/逐样本数据全部内联；样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys, random, statistics, datetime as dt
from collections import OrderedDict
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BRAND = '棉朵BloomBaby'
TASK_NO = 'QC-2026-001'          # 核验编号
PERIOD = '2025年10~12月'         # 生产/检验期
SUPPLIER = '恒源纸品有限公司'     # 生产企业/委托单位
ISSUER = '恒源纸品质量管理中心'   # 检验机构
CMA = 'CMA 2023T05112'           # 资质标识
BASIS_FULL = 'GB/T 28005-2021《纸尿裤》、GB 15979-2024《婴幼儿及儿童纸尿裤卫生要求》、QB-BB-2025-V3.2《棉朵BloomBaby婴儿纸尿裤》'
BASIS_NOVER = 'GB/T 28005、GB 15979、QB-BB-2025-V3.2'   # RPT-106 缺版本号

# ============ 抽样方案规范（批量→样本量，企标口径） ============
TIERS = [(2000, 8), (5000, 13), (12000, 20)]   # 批量上限→样本量n
def req_n(qty):
    for cap, n in TIERS:
        if qty <= cap:
            return n
    return 20

# ============ 检验项目（8项必检，企标+国标限值） ============
# (指标, 单位, 类型upper/upper/lower/range, 下限, 上限, 小数位)
INDS = [
 ('pH值', '—', 'range', 4.0, 8.5, 2),
 ('甲醛含量', 'mg/kg', 'upper', None, 20.0, 1),
 ('可迁移性荧光增白剂', '荧光计读数', 'upper', None, 100.0, 0),
 ('吸收量', 'g', 'lower', 430.0, None, 0),
 ('回渗量', 'g', 'upper', None, 1.0, 2),
 ('渗漏量', 'g', 'upper', None, 2.0, 2),
 ('表层导流', 'mm', 'lower', 15.0, None, 1),
 ('粘合强度', 'N/25mm', 'lower', 3.0, None, 2),
]
IND_NAMES = [i[0] for i in INDS]
IND_MAP = {i[0]: i for i in INDS}
REQ_ITEMS = list(IND_NAMES)          # 8项必检

# ============ SKU与历史基线（近12批） ============
SKU_NAME = {'NB': '云朵小宝纸尿裤 NB码 48片', 'XL': '云朵小宝纸尿裤 XL码 26片', 'S': '云朵小宝纸尿裤 S码 72片'}
# 基线: SKU -> 指标 -> (均值, 标准差)
BASE = {
 'NB': {'pH值': (6.8, 0.3), '甲醛含量': (12.0, 3.0), '可迁移性荧光增白剂': (62.0, 15.0),
        '吸收量': (475.0, 10.0), '回渗量': (0.62, 0.12), '渗漏量': (1.15, 0.25),
        '表层导流': (22.0, 3.0), '粘合强度': (4.2, 0.4)},
 'XL': {'pH值': (6.9, 0.3), '甲醛含量': (13.0, 3.0), '可迁移性荧光增白剂': (65.0, 15.0),
        '吸收量': (505.0, 15.0), '回渗量': (0.68, 0.13), '渗漏量': (1.25, 0.25),
        '表层导流': (20.0, 3.0), '粘合强度': (4.0, 0.4)},
 'S':  {'pH值': (6.7, 0.3), '甲醛含量': (11.0, 3.0), '可迁移性荧光增白剂': (58.0, 15.0),
        '吸收量': (465.0, 10.0), '回渗量': (0.60, 0.12), '渗漏量': (1.10, 0.25),
        '表层导流': (23.0, 3.0), '粘合强度': (4.3, 0.4)},
}

# ============ 生产批记录（8批：送检6批+未送检2批） ============
# (生产批号, SKU, 生产日期, 实际产量件, 产线)
PROD_BATCHES = [
 ('PB20251008A1', 'NB', '2025-10-08', 3600, 'L1'),
 ('PB20251015B2', 'XL', '2025-10-15', 5400, 'L2'),
 ('PB20251022C1', 'S',  '2025-10-22', 2800, 'L1'),
 ('PB20251105A2', 'NB', '2025-11-05', 4100, 'L2'),
 ('PB20251112A2', 'NB', '2025-11-12', 3900, 'L1'),   # 未送检批（RPT-104样品批号误指向它）
 ('PB20251119B1', 'XL', '2025-11-19', 6200, 'L1'),
 ('PB20251203C2', 'S',  '2025-12-03', 1900, 'L2'),
 ('PB20251210C3', 'S',  '2025-12-10', 2100, 'L1'),   # 未送检批
]
PROD_MAP = {b[0]: b for b in PROD_BATCHES}

# ============ 发货批记录（9条，销售批号=发货批号） ============
# (发货批号, 生产批号, 发货日期, 发货数量件, 目的仓)
SHIPS = [
 ('FB20251014A1', 'PB20251008A1', '2025-10-14', 3600, '华东仓'),
 ('FB20251022B2a', 'PB20251015B2', '2025-10-22', 3000, '华南仓'),
 ('FB20251024B2b', 'PB20251015B2', '2025-10-24', 2400, '西南仓'),
 ('FB20251029C1', 'PB20251022C1', '2025-10-29', 2800, '华北仓'),
 ('FB20251117A2', 'PB20251112A2', '2025-11-17', 3900, '华东仓'),
 ('FB20251118A2', 'PB20251105A2', '2025-11-18', 4100, '华东仓'),
 ('FB20251124B1', 'PB20251119B1', '2025-11-24', 6200, '华南仓'),
 ('FB20251210C2', 'PB20251203C2', '2025-12-10', 1900, '华中仓'),
 ('FB20251215C3', 'PB20251210C3', '2025-12-15', 2100, '华中仓'),
]
SHIP_BY_PB = {}
for s in SHIPS:
    SHIP_BY_PB.setdefault(s[1], []).append(s)

def D(s):
    return dt.date.fromisoformat(s)

# ============ 6份出厂检验报告（缺陷注入见注释） ============
SIGNERS = ['李建国', '王秀兰', '张伟', '刘芳', '陈静', '杨帆']
# rpt, 检验批号(=生产批号), 样品批号, SKU, 批量, n, 生产日, 报告生产日, 抽样日, 检验日, 签发日, 发货日(对应最早), 判定结论, 签发人, 检验依据, 资质标识
REPS = [
 # RPT-101 干净基线
 ('HY-CC-2025-101', 'PB20251008A1', 'PB20251008A1', 'NB', 3600, 13, '2025-10-08', '2025-10-08', '2025-10-09', '2025-10-11', '2025-10-12', '2025-10-14', '合格', '李建国', BASIS_FULL, CMA),
 # RPT-102 吸收量历史偏差判例（均值上移≈575 vs 基线505 σ15 → 实测≈573/4.5σ）
 ('HY-CC-2025-102', 'PB20251015B2', 'PB20251015B2', 'XL', 5400, 20, '2025-10-15', '2025-10-15', '2025-10-16', '2025-10-20', '2025-10-21', '2025-10-22', '合格', '王秀兰', BASIS_FULL, CMA),
 # RPT-103 漏检回渗量+粘合强度全同值+缺资质标识+判定错误（应不予判定判合格）
 ('HY-CC-2025-103', 'PB20251022C1', 'PB20251022C1', 'S',  2800, 13, '2025-10-22', '2025-10-22', '2025-10-24', '2025-10-27', '2025-10-28', '2025-10-29', '合格', '张伟',   BASIS_FULL, ''),
 # RPT-104 样品批号张冠李戴+检验早于抽样+表层导流超标判合格（应不合格）
 ('HY-CC-2025-104', 'PB20251105A2', 'PB20251112A2', 'NB', 4100, 13, '2025-11-05', '2025-11-05', '2025-11-13', '2025-11-12', '2025-11-15', '2025-11-18', '合格', '刘芳',   BASIS_FULL, CMA),
 # RPT-105 样本量16<20+样品3=样品11序列重复+缺签发人+签发晚于发货
 ('HY-CC-2025-105', 'PB20251119B1', 'PB20251119B1', 'XL', 6200, 16, '2025-11-19', '2025-11-19', '2025-11-21', '2025-11-23', '2025-11-26', '2025-11-24', '合格', '',      BASIS_FULL, CMA),
 # RPT-106 报告生产日期不符+回渗量全同值+依据缺版本+粘合强度超标判不合格（正确）
 ('HY-CC-2025-106', 'PB20251203C2', 'PB20251203C2', 'S',  1900,  8, '2025-12-03', '2025-12-04', '2025-12-05', '2025-12-08', '2025-12-09', '2025-12-10', '不合格', '杨帆', BASIS_NOVER, CMA),
]
RPT_KEYS = ['rpt', 'batch', 'sample_batch', 'sku', 'qty', 'n', 'prod_date', 'rpt_prod_date',
            'sample_date', 'test_date', 'sign_date', 'ship_date', 'verdict', 'signer', 'basis', 'cert']
REPD = [OrderedDict(zip(RPT_KEYS, r)) for r in REPS]
RPT_BY_NO = {r['rpt']: r for r in REPD}

# ============ 逐样本检测数据生成（缺陷注入） ============
random.seed(20260115)
def rnd(v, dec):
    return round(v, dec)

def clip(v, ind):
    _, _, typ, lo, hi, dec = ind
    v = round(v, dec)
    if typ == 'range':
        return min(max(v, lo), hi)
    if typ == 'upper':
        return min(v, hi)
    return max(v, lo)

data = {}   # rpt -> list of dict {ind_name: value|'未检'}
for rep in REPD:
    sku, n, rpt = rep['sku'], rep['n'], rep['rpt']
    rows = []
    for i in range(n):
        row = OrderedDict()
        for ind in INDS:
            name = ind[0]
            # RPT-103 漏检回渗量
            if name == '回渗量' and rpt == 'HY-CC-2025-103':
                row[name] = '未检'; continue
            # RPT-103 粘合强度 13样本全=3.2（J1同值）
            if name == '粘合强度' and rpt == 'HY-CC-2025-103':
                row[name] = 3.2; continue
            # RPT-102 吸收量均值上移（J3历史偏差，基线505 σ15，实测均值≈573）
            if name == '吸收量' and rpt == 'HY-CC-2025-102':
                row[name] = clip(575.0 + random.gauss(0, 8.0), ind); continue
            # RPT-106 回渗量 8样本全=0.6（J1同值）
            if name == '回渗量' and rpt == 'HY-CC-2025-106':
                row[name] = 0.6; continue
            # RPT-104 表层导流 样品7=12.0<15（判定应不合格）
            if name == '表层导流' and rpt == 'HY-CC-2025-104' and i == 6:
                row[name] = 12.0; continue
            # RPT-106 粘合强度 样品5=2.8<3.0（判定不合格正确）
            if name == '粘合强度' and rpt == 'HY-CC-2025-106' and i == 4:
                row[name] = 2.8; continue
            m, s = BASE[sku][name]
            row[name] = clip(m + random.gauss(0, s), ind)
        rows.append(row)
    # RPT-105 样品3=样品11 全8项相同（J2序列重复）：索引2复制到索引10
    if rpt == 'HY-CC-2025-105':
        rows[10] = OrderedDict(rows[2])
    data[rpt] = rows

def is_num(v):
    return isinstance(v, (int, float))

def sample_stats(vals):
    """vals: numeric list -> (n, mean, min, max, pstdev)"""
    n = len(vals)
    if n == 0:
        return (0, None, None, None, None)
    return (n, round(statistics.mean(vals), 3), min(vals), max(vals),
            round(statistics.stdev(vals), 4) if n > 1 else 0.0)

# ============ 执行核验（机械复算） ============
# T1 批次一致性：C1检验批号∈生产记录 / C2样品批号=检验批号 / C3可追溯至发货批 /
#                C4报告生产日期=生产记录 / C5签发日≤最早发货日
T1_findings = []
for rep in REPD:
    rpt, batch = rep['rpt'], rep['batch']
    fails = []
    if batch not in PROD_MAP:
        fails.append('检验批号无对应生产批记录')
    if rep['sample_batch'] != batch:
        fails.append(f"样品批号{rep['sample_batch']}≠检验批号{batch}")
    if batch not in SHIP_BY_PB:
        fails.append('生产批号无发货批记录（批次悬空）')
    pb = PROD_MAP.get(batch)
    if pb and rep['rpt_prod_date'] != pb[2]:
        fails.append(f"报告生产日期{rep['rpt_prod_date']}≠生产记录{pb[2]}")
    if batch in SHIP_BY_PB:
        first_ship = min(D(s[2]) for s in SHIP_BY_PB[batch])
        if D(rep['sign_date']) > first_ship:
            fails.append(f"签发{rep['sign_date']}晚于首发货{first_ship.isoformat()}")
    if fails:
        T1_findings.append((rpt, batch, rep['sku'], fails))

# T2 抽样方案：S1批量→样本量 / S2检验项目覆盖8项必检
T2_findings = []
for rep in REPD:
    fails = []
    need = req_n(rep['qty'])
    if rep['n'] != need:
        fails.append(f"样本量{rep['n']}<批量{rep['qty']}要求{need}")
    covered = [nm for nm in IND_NAMES
               if any(is_num(row.get(nm)) for row in data[rep['rpt']])]
    missing = [nm for nm in REQ_ITEMS if nm not in covered]
    if missing:
        fails.append(f"漏检必检项目{'、'.join(missing)}（仅检{len(covered)}项）")
    if fails:
        T2_findings.append((rep['rpt'], rep['batch'], rep['sku'], rep['qty'], rep['n'], need, fails))

# T3 数据真实性判例 J1~J4
T3_findings = []
for rep in REPD:
    rpt, sku = rep['rpt'], rep['sku']
    rows = data[rpt]
    # J1 同值复制：同报告同指标全部样本值完全相同（极差=0，n>=4）
    for ind in INDS:
        nm = ind[0]
        vals = [r[nm] for r in rows if is_num(r.get(nm))]
        if len(vals) >= 4 and len(set(vals)) == 1:
            T3_findings.append((rpt, 'J1同值复制嫌疑', f'{nm}：{len(vals)}样本全部={vals[0]}{ind[1]}，极差=0'))
    # J2 序列重复：任意两样本全部检验项目值完全相同
    for i in range(len(rows)):
        for j in range(i + 1, len(rows)):
            if all(rows[i].get(nm) == rows[j].get(nm) for nm in IND_NAMES):
                T3_findings.append((rpt, 'J2序列重复', f'样品{i+1}与样品{j+1}全部8项指标值完全相同'))
                break
        else:
            continue
        break
    # J3 历史偏差：|样本均值-基线均值|>3×基线σ
    for ind in INDS:
        nm = ind[0]
        vals = [r[nm] for r in rows if is_num(r.get(nm))]
        if len(vals) < 4:
            continue
        bm, bs = BASE[sku][nm]
        dev = abs(statistics.mean(vals) - bm)
        if dev > 3 * bs:
            z = dev / bs
            T3_findings.append((rpt, 'J3历史偏差', f'{nm}：样本均值{statistics.mean(vals):.2f}偏离{sku}基线{bm}达{z:.1f}σ（>3σ）'))
    # J4 时间倒挂：抽样日>检验日 或 检验日>签发日
    if D(rep['sample_date']) > D(rep['test_date']):
        T3_findings.append((rpt, 'J4时间倒挂', f"检验日{rep['test_date']}早于抽样日{rep['sample_date']}"))
    elif D(rep['test_date']) > D(rep['sign_date']):
        T3_findings.append((rpt, 'J4时间倒挂', f"签发日{rep['sign_date']}早于检验日{rep['test_date']}"))

# T4 报告要素完整性（16项）
ELEMENTS = [
 ('报告编号', lambda r: bool(r['rpt'])),
 ('委托单位', lambda r: r.get('consignor') == SUPPLIER),
 ('生产企业名称', lambda r: r.get('maker') == SUPPLIER),
 ('检验机构名称', lambda r: bool(r.get('issuer'))),
 ('检验机构资质标识', lambda r: bool(r['cert'])),
 ('样品名称与规格', lambda r: bool(r.get('item'))),
 ('样品批号', lambda r: bool(r['sample_batch'])),
 ('样品数量', lambda r: r['n'] > 0),
 ('抽样日期与方式', lambda r: bool(r['sample_date']) and r.get('sample_way') == '简单随机抽样'),
 ('检验日期', lambda r: bool(r['test_date'])),
 ('检验依据（标准编号+版本）', lambda r: '-2021' in r['basis'] and '-2024' in r['basis'] and 'V3.2' in r['basis']),
 ('检验项目', lambda r: len([nm for nm in IND_NAMES if any(is_num(row.get(nm)) for row in data[r['rpt']])]) > 0),
 ('检测数据（逐样本）', lambda r: len(data[r['rpt']]) == r['n']),
 ('判定结论', lambda r: r['verdict'] in ('合格', '不合格', '不予判定')),
 ('签发人', lambda r: bool(r['signer'])),
 ('报告日期', lambda r: bool(r['sign_date'])),
]
for rep in REPD:
    rep['consignor'] = SUPPLIER
    rep['maker'] = SUPPLIER
    rep['issuer'] = ISSUER
    rep['item'] = SKU_NAME[rep['sku']]
    rep['sample_way'] = '简单随机抽样'
T4_findings = []
for rep in REPD:
    missing = [name for name, fn in ELEMENTS if not fn(rep)]
    if missing:
        T4_findings.append((rep['rpt'], missing))

# T5 判定结论复核：数据重算判定 vs 报告结论
# 规则：必检项目漏检→不予判定；任一样本任一项目超标→不合格；全部合格→合格
def data_verdict(rep):
    rows = data[rep['rpt']]
    covered = [nm for nm in IND_NAMES if any(is_num(r.get(nm)) for r in rows)]
    if len(covered) < len(REQ_ITEMS):
        return '不予判定', f"漏检必检项目{'、'.join(nm for nm in REQ_ITEMS if nm not in covered)}"
    bad = []
    for i, row in enumerate(rows):
        for nm in REQ_ITEMS:
            v = row.get(nm)
            if not is_num(v):
                continue
            ind = IND_MAP[nm]
            _, _, typ, lo, hi, _ = ind
            ok = (lo <= v <= hi) if typ == 'range' else ((v <= hi) if typ == 'upper' else (v >= lo))
            if not ok:
                bad.append(f'样品{i+1}{nm}={v}')
    if bad:
        return '不合格', '；'.join(bad[:3]) + (f'等{len(bad)}项' if len(bad) > 3 else '')
    return '合格', '全部必检项目全部样本在限值内'

T5_findings = []
T5_table = []
for rep in REPD:
    dv, reason = data_verdict(rep)
    match = '一致' if dv == rep['verdict'] else '不一致'
    T5_table.append((rep['rpt'], rep['verdict'], dv, reason, match))
    if match == '不一致':
        T5_findings.append((rep['rpt'], rep['verdict'], dv, reason))

print('=== 核验结果 ===')
print('T1 批次不一致:', T1_findings)
print('T2 抽样不符合:', T2_findings)
print('T3 判例:', T3_findings)
print('T4 要素缺失:', T4_findings)
print('T5 判定复核:', T5_table)

# ============ 断言：缺陷清单符合设计 ============
assert len(REPD) == 6
assert len(data) == 6 and sum(len(v) for v in data.values()) == 83
assert len(T1_findings) == 3 and len(T2_findings) == 2
assert len(T3_findings) == 5, T3_findings
assert len(T4_findings) == 3
assert len(T5_findings) == 2
# T5 判定明细断言
t5_map = {t[0]: (t[1], t[2]) for t in T5_table}
assert t5_map['HY-CC-2025-103'] == ('合格', '不予判定')
assert t5_map['HY-CC-2025-104'] == ('合格', '不合格')
assert t5_map['HY-CC-2025-106'] == ('不合格', '不合格')
assert t5_map['HY-CC-2025-101'] == ('合格', '合格')
assert t5_map['HY-CC-2025-102'] == ('合格', '合格')
assert t5_map['HY-CC-2025-105'] == ('合格', '合格')
# J3 仅RPT-102吸收量触发
j3_rpts = {f[0] for f in T3_findings if f[1].startswith('J3')}
assert j3_rpts == {'HY-CC-2025-102'}, j3_rpts
# J1 仅RPT-103粘合强度+RPT-106回渗量
j1 = [f for f in T3_findings if f[1].startswith('J1')]
assert len(j1) == 2
# J2 仅RPT-105
j2 = [f for f in T3_findings if f[1].startswith('J2')]
assert len(j2) == 1 and j2[0][0] == 'HY-CC-2025-105'
# J4 仅RPT-104
j4 = [f for f in T3_findings if f[1].startswith('J4')]
assert len(j4) == 1 and j4[0][0] == 'HY-CC-2025-104'

# ============ 写附件 ============
def save_wb(wb, fname):
    wb.save(os.path.join(ATT, fname))
    print('att done:', fname)

# ---------- 附件01 检验核验规则与判定口径 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核验程序与判定口径'
write_title(ws, f'{BRAND} · 附件01 出厂检验报告核验规则与判定口径（{TASK_NO} · 货期{PERIOD}）', 5)
ws.append([])
ws.append(['编号', '核验程序', '判定标准/口径', '核验程序执行', '缺陷定性'])
style_header(ws, ws.max_row, 5)
T_ROWS = [
 ('T1', '批次一致性核对（批号追溯链+日期链）',
  '①检验批号须=生产批记录生产批号；②样品批号须=检验批号；③生产批号须可追溯至发货批（销售批次）；④报告生产日期须=生产记录生产日期；⑤报告签发日期≤该批首个发货日期（出厂检验先于发货放行）',
  '6份报告逐份核对', '批号不一致/追溯断裂/时效倒挂→批次一致性缺陷'),
 ('T2', '抽样方案符合性',
  '①样本量按批量档位：≤2000件→n=8、2001~5000件→n=13、5001~12000件→n=20；②检验项目须覆盖8项必检：pH值/甲醛含量/可迁移性荧光增白剂/吸收量/回渗量/渗漏量/表层导流/粘合强度',
  '6份报告逐份核对样本量与项目覆盖', '样本量不足/漏检必检项目→抽样方案不符合'),
 ('T3', '检测数据真实性判例（J1~J4）',
  'J1同值复制：同报告同指标全部样本实测值完全相同（极差=0，n≥4）；J2序列重复：同报告内任意两样本全部检验项目值完全相同；J3历史偏差：单项指标样本均值与SKU历史基线偏差|Δ|>3×基线σ；J4时间倒挂：抽样日期>检验日期或检验日期>签发日期',
  '附件03逐样本数据全量扫描+附件05基线比对', '判例命中→数据真实性存疑'),
 ('T4', '报告要素完整性',
  '16项必备要素逐项核验（见「报告要素清单」表），任一缺失或不完整即要素缺陷',
  '6份报告逐份核验', '要素缺失/不完整→报告效力瑕疵'),
 ('T5', '判定结论复核',
  '批级判定规则：必检项目漏检→不予判定（需补检）；任一样本任一必检项目超标→不合格；全部必检项目全部样本在限值内→合格。报告判定结论须与数据重算判定一致',
  '用附件03数据按规则重算6份报告批级判定并与报告结论比对', '判定不一致→判定结论错误'),
]
for r in T_ROWS: ws.append(list(r))
autowidth(ws, [6, 24, 95, 26, 30]); wrap_all(ws, 3)

ws2 = wb.create_sheet('抽样方案与检验项目')
ws2.append(['项目', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('抽样方案', '检验水平=一般检验水平II等效口径；检验严格度=正常检验；抽样方式=简单随机抽样；出厂检验按检验批（同一生产日期/产线/规格）抽样'),
 ('批量→样本量对照', '批量≤2000件→n=8；2001~5000件→n=13；5001~12000件→n=20；>12000件→n=32'),
 ('8项必检项目与限值', 'pH值4.0~8.5；甲醛含量≤20mg/kg；可迁移性荧光增白剂荧光计读数≤100；吸收量≥430g；回渗量≤1.0g；渗漏量≤2.0g；表层导流≥15mm；粘合强度≥3.0N/25mm'),
 ('检验依据', f'{BASIS_FULL}（检验依据须标注标准编号与版本号）'),
 ('判定规则', '批级判定=全部8项必检项目全部样本在限值内→合格；任一样本任一项目超标→不合格；必检项目漏检→不予判定'),
]: ws2.append([a, b])
autowidth(ws2, [22, 110]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('报告要素清单')
ws3.append(['序号', '必备要素', '核验判据']); style_header(ws3, 1, 3)
for i, (nm, _) in enumerate(ELEMENTS, 1):
    crit = {
     '报告编号': '非空且格式规范', '委托单位': f'={SUPPLIER}', '生产企业名称': f'={SUPPLIER}',
     '检验机构名称': f'={ISSUER}', '检验机构资质标识': 'CMA/CNAS证书编号或自检资质声明',
     '样品名称与规格': '品名+规格型号齐全', '样品批号': '非空', '样品数量': '与实际抽样数一致',
     '抽样日期与方式': '日期有效+简单随机抽样', '检验日期': '日期有效且≥抽样日期',
     '检验依据（标准编号+版本）': '国标/行标/企标均须标注版本号',
     '检验项目': '8项必检项目清单', '检测数据（逐样本）': '逐样本实测值齐全',
     '判定结论': '合格/不合格/不予判定', '签发人': '签发人签名', '报告日期': '签发日期',
    }[nm]
    ws3.append([i, nm, crit])
autowidth(ws3, [6, 30, 80]); wrap_all(ws3, 2)

ws4 = wb.create_sheet('判例规则J1~J4')
ws4.append(['判例', '规则', '判据', '处置建议']); style_header(ws4, 1, 4)
for a, b, c, d in [
 ('J1 同值复制', '同一报告同一指标全部样本实测值完全相同', '极差=0且样本数n≥4', '复制粘贴嫌疑，要求原始记录复核'),
 ('J2 序列重复', '同一报告内任意两样本全部检验项目实测值完全相同', '两样本8项指标逐一比对全同', '复制粘贴实锤，数据真实性存疑须重新检验'),
 ('J3 历史偏差', '单项指标样本均值与该SKU历史基线（近12批）均值偏差', '|样本均值-基线均值|>3×基线标准差', '异常偏差须供应商书面解释（原料/工艺变更）'),
 ('J4 时间倒挂', '检验日期早于抽样日期，或签发日期早于检验日期', '抽样日≤检验日≤签发日须成立', '时间逻辑异常，检验程序合规性存疑'),
]: ws4.append([a, b, c, d])
autowidth(ws4, [14, 55, 45, 40]); wrap_all(ws4, 2)

ws5 = wb.create_sheet('缺陷定级与整改')
ws5.append(['定级', '判定标准', '整改时限', '责任人', '复核人']); style_header(ws5, 1, 5)
for a, b, c, d, e in [
 ('重大缺陷', '判定结论错误（放行不合格品/漏检判合格）；送检样品批号与检验批号不一致（样品真实性存疑）；检测数据复制粘贴实锤（序列完全重复）', '15个自然日内整改完成并复核', '质量管理部经理/供应商质量工程师', '质量总监/采购总监'),
 ('重要缺陷', '抽样方案不符合（样本量不足/漏检必检项目）；报告要素缺失影响效力（资质标识/签发人）；批次追溯信息不一致；数据真实性判例（同值复制嫌疑/历史偏差/时间倒挂）', '30个自然日内整改完成并复核', '质检专员/恒源纸品质量部', '质量管理部经理'),
 ('一般缺陷', '表述不规范（检验依据缺版本号等不影响判定的瑕疵）', '60个自然日内整改完成', '质检专员', '质量管理部经理'),
]: ws5.append([a, b, c, d, e])
autowidth(ws5, [10, 85, 26, 30, 22]); wrap_all(ws5, 2)

ws6 = wb.create_sheet('复核链')
ws6.append(['节点', '角色', '职责', '时限']); style_header(ws6, 1, 4)
for row in [
 ('N1', '质检专员', '报告核验执行与缺陷登记（本报告）', '2026-01-20前'),
 ('N2', '质量管理部经理', '复核核验结论与缺陷定级', '2026-01-25前'),
 ('N3', '采购部负责人', '确认供应商处置与退货/补检安排', '2026-02-05前'),
 ('N4', '质量总监', '放行建议审批与供应商整改要求', '2026-02-15前'),
 ('N5', '治理层/质量委员会', '核验结论与供应商质量评级验收', '2026-03-31前'),
]: ws6.append(list(row))
autowidth(ws6, [8, 20, 50, 14]); wrap_all(ws6, 2)
save_wb(wb, '附件01_检验核验规则与判定口径.xlsx')

# ---------- 附件02 出厂检验报告台账 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '出厂检验报告台账'
write_title(ws, f'{BRAND} · 附件02 出厂检验报告台账（{len(REPD)}份 · {PERIOD}生产批次 · 核验编号{TASK_NO}）', 19)
ws.append([])
hdr2 = ['报告编号', '检验批号', '样品批号', '委托单位', '生产企业', '检验机构', '资质标识',
        '样品名称与规格', '样品数量', '抽样日期', '抽样方式', '检验日期', '报告签发日期',
        '生产日期', '签发人', '检验依据', '检验项目数', '判定结论', '备注']
ws.append(hdr2); style_header(ws, ws.max_row, len(hdr2))
for rep in REPD:
    covered = [nm for nm in IND_NAMES if any(is_num(row.get(nm)) for row in data[rep['rpt']])]
    ws.append([rep['rpt'], rep['batch'], rep['sample_batch'], rep['consignor'], rep['maker'],
               rep['issuer'], rep['cert'], rep['item'], rep['n'], rep['sample_date'],
               rep['sample_way'], rep['test_date'], rep['sign_date'], rep['prod_date'],
               rep['signer'], rep['basis'], len(covered), rep['verdict'], ''])
autowidth(ws, [16, 14, 14, 16, 16, 18, 14, 24, 8, 11, 12, 11, 12, 11, 8, 60, 10, 10, 8])
wrap_all(ws, ws.max_row - len(REPD))
ws2 = wb.create_sheet('填表口径说明')
ws2.append(['项目', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('报告来源', f'{SUPPLIER}质量管理部出具的出厂检验报告随货同行副本，{BRAND}质量管理部核验'),
 ('检验批号', '出厂检验按检验批抽样，检验批号与生产批号一致'),
 ('样品批号', '实际送检样品所取批次标识，须与检验批号一致'),
 ('样品数量', '实际抽样数n，按批量档位确定（见附件01）'),
 ('判定结论', '报告出具方给出的批级判定（合格/不合格/不予判定）'),
 ('核验编号', TASK_NO),
]: ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
save_wb(wb, '附件02_出厂检验报告台账.xlsx')

# ---------- 附件03 逐样本检测数据台账 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '逐样本检测数据'
write_title(ws, f'{BRAND} · 附件03 逐样本检测数据台账（{sum(len(v) for v in data.values())}样本 × 8项指标 · {PERIOD}）', 11)
ws.append([])
hdr3 = ['报告编号', '样品编号', 'SKU'] + IND_NAMES
ws.append(hdr3); style_header(ws, ws.max_row, len(hdr3))
for rep in REPD:
    for i, row in enumerate(data[rep['rpt']], 1):
        ws.append([rep['rpt'], f"样品{i}", rep['sku']] + [row[nm] for nm in IND_NAMES])
ws.append(['注：未检=该报告未检该必检项目；数值单位见附件01检验项目表', '', '', '', '', '', '', '', '', '', ''])
autowidth(ws, [16, 9, 7] + [13] * 8); wrap_all(ws, ws.max_row - sum(len(v) for v in data.values()))

ws2 = wb.create_sheet('批级汇总')
ws2.append(['报告编号', 'SKU', '指标', '样本量', '均值', '最小', '最大', '标准差', '超标样本数', '判定']); style_header(ws2, 1, 10)
for rep in REPD:
    for ind in INDS:
        nm, unit, typ, lo, hi, dec = ind
        vals = [r[nm] for r in data[rep['rpt']] if is_num(r.get(nm))]
        if not vals:
            ws2.append([rep['rpt'], rep['sku'], nm, '未检', '', '', '', '', '', '漏检']); continue
        n, mean, mn, mx, sd = sample_stats(vals)
        over = 0
        for v in vals:
            ok = (lo <= v <= hi) if typ == 'range' else ((v <= hi) if typ == 'upper' else (v >= lo))
            if not ok:
                over += 1
        ws2.append([rep['rpt'], rep['sku'], nm, n, mean, mn, mx, sd, over, '合格' if over == 0 else '不合格'])
autowidth(ws2, [16, 7, 20, 8, 10, 10, 10, 10, 12, 10]); wrap_all(ws2, 2)
save_wb(wb, '附件03_逐样本检测数据台账.xlsx')

# ---------- 附件04 生产批与发货批记录 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '生产批记录'
write_title(ws, f'{BRAND} · 附件04 生产批记录（{len(PROD_BATCHES)}批 · {PERIOD}）', 7)
ws.append([])
ws.append(['生产批号', 'SKU', 'SKU名称', '生产日期', '实际产量（件）', '产线', '备注'])
style_header(ws, ws.max_row, 7)
NOTES = {'PB20251112A2': '未送检批', 'PB20251210C3': '未送检批'}
for b in PROD_BATCHES:
    ws.append([b[0], b[1], SKU_NAME[b[1]], b[2], b[3], b[4], NOTES.get(b[0], '')])
autowidth(ws, [14, 7, 26, 12, 14, 8, 12]); wrap_all(ws, 3)
ws2 = wb.create_sheet('发货批记录')
write_title(ws2, f'{BRAND} · 附件04 发货批记录（{len(SHIPS)}条 · 销售批号=发货批号）', 7)
ws2.append([])
ws2.append(['发货批号（销售批号）', '对应生产批号', '发货日期', '发货数量（件）', '目的仓', '物流单号', '备注'])
style_header(ws2, ws2.max_row, 7)
for i, s in enumerate(SHIPS):
    ws2.append([s[0], s[1], s[2], s[3], s[4], f'SF2026{i+1001:04d}', ''])
autowidth(ws2, [18, 14, 12, 14, 10, 14, 8]); wrap_all(ws2, 3)
save_wb(wb, '附件04_生产批与发货批记录.xlsx')

# ---------- 附件05 历史批次检测基线 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '历史基线'
write_title(ws, f'{BRAND} · 附件05 历史批次检测基线（3个SKU × 8项指标 · 各近12批）', 7)
ws.append([])
ws2hdr = ['SKU', 'SKU名称', '指标', '单位', '历史批次数', '基线均值', '基线标准差', '限值']
ws.append(ws2hdr); style_header(ws, ws.max_row, len(ws2hdr))
for sku in ['NB', 'XL', 'S']:
    for ind in INDS:
        nm, unit, typ, lo, hi, dec = ind
        bm, bs = BASE[sku][nm]
        lim = f'{lo}~{hi}' if typ == 'range' else (f'≤{hi}' if typ == 'upper' else f'≥{lo}')
        ws.append([sku, SKU_NAME[sku], nm, unit, 12, bm, bs, lim])
autowidth(ws, [7, 26, 20, 10, 12, 10, 12, 12]); wrap_all(ws, 3)
ws2 = wb.create_sheet('基线口径说明')
ws2.append(['项目', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('基线范围', '同一SKU近12个生产批次的对应指标检测数据汇总'),
 ('基线均值/标准差', '12批样本池化后的均值与样本标准差（n-1）'),
 ('J3判据', '单项指标样本均值与基线均值偏差|Δ|>3×基线标准差→历史偏差判例'),
 ('限值口径', '限值以附件01检验项目表为准（企标QB-BB-2025-V3.2）'),
]: ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
save_wb(wb, '附件05_历史批次检测基线.xlsx')

# ============ 缺陷台账（15项） ============
DEFECTS = [
 ('D-01', 'RPT-104样品批号PB20251112A2≠检验批号PB20251105A2，张冠李戴指向另一未送检批次，送检样品真实性存疑', 'T1', '重大',
  '①作废该报告并追溯实际送检样品批次；②样品批号与检验批号条码绑定核验；③对恒源纸品出具数据真实性专项核查', '质量管理部经理/供应商质量工程师', '15日', '质量总监'),
 ('D-02', 'RPT-105报告签发2025-11-26晚于发货2025-11-24，出厂检验时效倒挂', 'T1', '重要',
  '①核查发货放行流程，签发前不得放行；②系统增加签发-发货时序校验；③追溯该批物流与检验留痕', '质检专员/恒源纸品质量部', '30日', '质量管理部经理'),
 ('D-03', 'RPT-106报告生产日期2025-12-04与生产记录2025-12-03不符', 'T1', '重要',
  '①更正报告生产日期并核对该批全部单据；②生产日期以生产批记录为唯一口径', '质检专员', '30日', '质量管理部经理'),
 ('D-04', 'RPT-105批量6200件按抽样方案要求n=20，实际样本量仅16', 'T2', '重要',
  '①退回补检：按n=20重新抽样检验；②抽样方案执行双人复核', '质检专员/恒源纸品质量部', '30日', '质量管理部经理'),
 ('D-05', 'RPT-103漏检8项必检项目中的「回渗量」，仅检7项', 'T2', '重要',
  '①补检回渗量项目后重新判定；②检验项目清单系统强制8项全检', '恒源纸品质量部', '30日', '质检专员'),
 ('D-06', 'RPT-106「回渗量」8样本实测值全部=0.6g，极差=0，复制粘贴嫌疑', 'T3', '重要',
  '①调取原始记录与仪器数据核实；②未能合理解释的按数据造假嫌疑升级处理', '质检专员/恒源纸品质量部', '30日', '质量管理部经理'),
 ('D-07', 'RPT-103「粘合强度」13样本全部=3.2N/25mm，极差=0，复制粘贴嫌疑', 'T3', '重要',
  '①调取原始记录核实；②粘合强度测试留存过程数据（力-位移曲线）', '质检专员/恒源纸品质量部', '30日', '质量管理部经理'),
 ('D-08', 'RPT-105样品3与样品11全部8项指标值完全相同，序列重复复制粘贴实锤', 'T3', '重大',
  '①该报告数据整体存疑，退回重新抽样检验；②检测数据系统直录禁止手工覆盖；③对恒源纸品数据真实性专项核查', '质量管理部经理/供应商质量工程师', '15日', '质量总监'),
 ('D-09', 'RPT-102「吸收量」样本均值≈573g偏离XL码历史基线505g约4.5σ（>3σ判据）', 'T3', '重要',
  '①要求供应商书面解释偏差原因（原料批次/工艺变更）；②未解释前暂缓放行；③纳入该供应商质量观察名单', '供应商质量工程师/采购部', '30日', '质量管理部经理'),
 ('D-10', 'RPT-104检验日期2025-11-12早于抽样日期2025-11-13，时间逻辑倒挂', 'T3', '重要',
  '①核查检验日期填写与实际检验时序；②日期字段系统自动带出禁止手工修改', '质检专员/恒源纸品质量部', '30日', '质量管理部经理'),
 ('D-11', 'RPT-103缺「检验机构资质标识」（CMA证书号栏空白）', 'T4', '重要',
  '①补充资质标识后重新出具报告；②报告模板资质栏设必填校验', '恒源纸品质量部', '30日', '质检专员'),
 ('D-12', 'RPT-105缺「签发人」', 'T4', '重要',
  '①补签发人签字后重新出具；②签发人栏设必填校验', '恒源纸品质量部', '30日', '质检专员'),
 ('D-13', 'RPT-106「检验依据」仅写GB/T 28005、GB 15979未标版本号', 'T4', '一般',
  '①补充标准版本号（GB/T 28005-2021、GB 15979-2024）；②报告模板依据栏版本号必填', '质检专员', '60日', '质量管理部经理'),
 ('D-14', 'RPT-103漏检必检项目「回渗量」按判定规则应判「不予判定」，报告判「合格」', 'T5', '重大',
  '①更正判定为不予判定并补检；②判定结论由系统按数据自动生成禁止手工填写', '质检专员/恒源纸品质量部', '15日', '质量总监'),
 ('D-15', 'RPT-104「表层导流」样本12mm<15mm限值应判「不合格」，报告判「合格」', 'T5', '重大',
  '①作废报告更正判定为不合格；②该批次按不合格品隔离处理；③排查同报告其他项目判定', '质量管理部经理/恒源纸品质量部', '15日', '质量总监'),
]
assert len(DEFECTS) == 15
assert sum(1 for d in DEFECTS if d[3] == '重大') == 4
assert sum(1 for d in DEFECTS if d[3] == '重要') == 10
assert sum(1 for d in DEFECTS if d[3] == '一般') == 1

# ============ 交付物：核验报告 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核验概况与结论'
write_title(ws, f'{BRAND} · 出厂检验报告核验报告（{TASK_NO} · {PERIOD} · 依据附件01核验规则）', 2)
ws.append([])
total_samples = sum(len(v) for v in data.values())
for a, b in [
 ('核验范围', f'{SUPPLIER}2025年10~12月6份婴儿纸尿裤出厂检验报告（HY-CC-2025-101~106），覆盖NB/XL/S三规格{len(REPD)}个送检批次，逐样本检测数据{total_samples}样本×8项指标'),
 ('核验方法', 'T1批次一致性核对（批号追溯链+日期链）/T2抽样方案符合性（批量→样本量+8项必检项目覆盖）/T3数据真实性判例J1~J4扫描/T4报告要素完整性16项/T5判定结论复核（数据重算vs报告结论）'),
 ('总体核验', f'6份报告全部执行核验，逐样本数据{total_samples}样本全量复算；对照8个生产批记录与9条发货批记录、3个SKU×8指标历史基线'),
 ('缺陷汇总', '共15项缺陷——重大4项、重要10项、一般1项（详见缺陷与整改建议表）'),
 ('放行建议', '可放行1份（RPT-101）；附条件放行1份（RPT-102须供应商书面解释吸收量偏差）；退回补检2份（RPT-103漏检+判定错误、RPT-105样本量不足+数据序列重复）；作废重检并按不合格品隔离1批（RPT-104判定错误+样品批号张冠李戴）；判定正确但信息更正1份（RPT-106批次按不合格品处理）'),
 ('核验结论', '6份报告均存在不同程度不符合项，无一份达到全部符合直接放行标准；其中RPT-103/RPT-104判定结论错误存在放行不合格品风险，须立即处置；建议对恒源纸品启动数据真实性专项核查并纳入供应商质量观察名单'),
]: ws.append([a, b])
style_header(ws, 2, 2); autowidth(ws, [14, 120]); wrap_all(ws, 3)

ws = wb.create_sheet('T1批次一致性核对')
ws.append(['报告编号', '检验批号', '样品批号', '生产日期(报告/记录)', '批号追溯', '签发vs发货', '判定', '不符合项']); style_header(ws, 1, 8)
for rep in REPD:
    pb = PROD_MAP[rep['batch']]
    first_ship = min(D(s[2]) for s in SHIP_BY_PB[rep['batch']])
    issues = []
    if rep['sample_batch'] != rep['batch']:
        issues.append(f"样品批号{rep['sample_batch']}≠检验批号{rep['batch']}")
    if rep['rpt_prod_date'] != pb[2]:
        issues.append(f"报告生产日期{rep['rpt_prod_date']}≠记录{pb[2]}")
    if D(rep['sign_date']) > first_ship:
        issues.append(f"签发{rep['sign_date']}>发货{first_ship.isoformat()}")
    trace = '一致' if rep['sample_batch'] == rep['batch'] and rep['batch'] in SHIP_BY_PB else '断裂'
    ws.append([rep['rpt'], rep['batch'], rep['sample_batch'], f"{rep['rpt_prod_date']}/{pb[2]}",
               trace, f"签发{rep['sign_date']}≤发货{first_ship.isoformat()}" if D(rep['sign_date']) <= first_ship else f"签发{rep['sign_date']}>发货{first_ship.isoformat()}",
               '不符合' if issues else '符合', '；'.join(issues)])
ws.append([f'合计：{len(REPD)}份；批次不一致{len(T1_findings)}份（RPT-104/105/106各1项）', '', '', '', '', '', '', ''])
autowidth(ws, [15, 14, 14, 20, 10, 30, 10, 60]); wrap_all(ws, 2)

ws = wb.create_sheet('T2抽样方案符合性')
ws.append(['报告编号', 'SKU', '批量(件)', '要求样本量n', '实际样本量', '检验项目数', '必检覆盖', '判定', '不符合项']); style_header(ws, 1, 9)
for rep in REPD:
    need = req_n(rep['qty'])
    covered = [nm for nm in IND_NAMES if any(is_num(row.get(nm)) for row in data[rep['rpt']])]
    missing = [nm for nm in REQ_ITEMS if nm not in covered]
    issues = []
    if rep['n'] != need: issues.append(f"样本量{rep['n']}<{need}")
    if missing: issues.append(f"漏检{'、'.join(missing)}")
    ws.append([rep['rpt'], rep['sku'], rep['qty'], need, rep['n'], len(covered),
               '8/8' if not missing else f"{len(covered)}/8", '不符合' if issues else '符合', '；'.join(issues)])
ws.append([f'合计：{len(REPD)}份；不符合{len(T2_findings)}份（RPT-105样本量不足、RPT-103漏检回渗量）', '', '', '', '', '', '', '', ''])
autowidth(ws, [15, 7, 11, 12, 12, 12, 10, 10, 40]); wrap_all(ws, 2)

ws = wb.create_sheet('T3数据真实性判例')
ws.append(['判例编号', '报告编号', '判例类型', '判例明细', '判据', '处置建议']); style_header(ws, 1, 6)
for i, f in enumerate(T3_findings, 1):
    ws.append([f'P-{i:02d}', f[0], f[1], f[2], '见附件01判例规则J1~J4', '见缺陷与整改建议'])
ws.append([f'合计：{len(T3_findings)}项判例（J1×2/J2×1/J3×1/J4×1）', '', '', '', '', ''])
ws2 = wb.create_sheet('批级数据统计')
ws2.append(['报告编号', 'SKU', '指标', '样本量', '均值', '最小', '最大', '标准差', '超标数']); style_header(ws2, 1, 9)
for rep in REPD:
    for ind in INDS:
        nm, unit, typ, lo, hi, dec = ind
        vals = [r[nm] for r in data[rep['rpt']] if is_num(r.get(nm))]
        if not vals:
            ws2.append([rep['rpt'], rep['sku'], nm, '未检', '', '', '', '', '']); continue
        n, mean, mn, mx, sd = sample_stats(vals)
        over = sum(1 for v in vals if not ((lo <= v <= hi) if typ == 'range' else ((v <= hi) if typ == 'upper' else (v >= lo))))
        ws2.append([rep['rpt'], rep['sku'], nm, n, mean, mn, mx, sd, over])
autowidth(ws2, [15, 7, 20, 8, 10, 10, 10, 10, 8]); wrap_all(ws2, 2)

ws = wb.create_sheet('T4报告要素完整性')
ws.append(['报告编号', '要素缺失/不完整项', '判定']); style_header(ws, 1, 3)
for rep, miss in T4_findings:
    ws.append([rep, '、'.join(miss), '要素缺陷'])
ws.append([f'合计：{len(REPD)}份；要素缺陷{len(T4_findings)}份（RPT-103缺资质标识/RPT-105缺签发人/RPT-106依据缺版本）', '', ''])
autowidth(ws, [15, 60, 12]); wrap_all(ws, 2)
ws2 = wb.create_sheet('要素核验矩阵')
ws2.append(['报告编号'] + [e[0] for e in ELEMENTS]); style_header(ws2, 1, len(ELEMENTS) + 1)
for rep in REPD:
    ws2.append([rep['rpt']] + ['✓' if fn(rep) else '✗' for _, fn in ELEMENTS])
autowidth(ws2, [15] + [11] * len(ELEMENTS)); wrap_all(ws2, 2)

ws = wb.create_sheet('T5判定结论复核')
ws.append(['报告编号', '报告判定', '数据重算判定', '重算依据', '一致性', '判定']); style_header(ws, 1, 6)
for rpt, rv, dv, reason, match in T5_table:
    ws.append([rpt, rv, dv, reason, match, '判定错误' if match == '不一致' else '判定正确'])
ws.append([f'合计：{len(REPD)}份；判定错误{len(T5_findings)}份（RPT-103应不予判定、RPT-104应不合格）', '', '', '', '', ''])
autowidth(ws, [15, 10, 12, 60, 10, 12]); wrap_all(ws, 2)

ws = wb.create_sheet('缺陷与整改建议')
ws.append(['缺陷编号', '缺陷描述', '关联核验', '定级', '整改措施', '责任人', '整改时限', '复核人']); style_header(ws, 1, 8)
for r in DEFECTS: ws.append(list(r))
ws.append([f'合计：{len(DEFECTS)}项（重大{sum(1 for d in DEFECTS if d[3]=="重大")}、重要{sum(1 for d in DEFECTS if d[3]=="重要")}、一般{sum(1 for d in DEFECTS if d[3]=="一般")}）', '', '', '', '', '', '', ''])
autowidth(ws, [9, 80, 8, 8, 55, 24, 10, 12]); wrap_all(ws, ws.max_row - len(DEFECTS))

ws = wb.create_sheet('口径与复核说明')
ws.append(['说明项', '内容']); style_header(ws, 1, 2)
for a, b in [
 ('口径复算', f'6份报告全检；逐样本数据{total_samples}样本=13+20+13+13+16+8；对照生产批记录{len(PROD_BATCHES)}批（送检6批+未送检2批）、发货批记录{len(SHIPS)}条、历史基线3SKU×8指标×12批'),
 ('判例口径', 'J1同值复制=同指标全部样本极差0（n≥4）；J2序列重复=两样本8项全同；J3历史偏差=|均值-基线|>3σ；J4时间倒挂=抽样>检验或检验>签发'),
 ('关键结果', f'T1批次不一致3份；T2抽样不符合2份；T3判例{len(T3_findings)}项；T4要素缺陷{len(T4_findings)}份；T5判定错误{len(T5_findings)}份；缺陷{len(DEFECTS)}项=重大4/重要10/一般1'),
 ('处置结论', 'RPT-101可放行；RPT-102附条件放行（吸收量偏差解释）；RPT-103/RPT-105退回补检；RPT-104作废重检+批次隔离；RPT-106不合格品处理+报告更正'),
 ('复核链', '质检专员核验→质量管理部经理复核→采购部确认处置→质量总监放行审批→质量委员会验收（附件01 N1~N5）'),
 ('口径区分', '本核验为出厂检验报告核验（批次一致性+抽样方案+数据真实性判例+要素完整性+判定复核），与来料检验报告核验（供应商来料报告要素+标准符合性）、市场抽检报告核验（第三方机构资质+判定复核）属不同核验域'),
]: ws.append([a, b])
autowidth(ws, [14, 120]); wrap_all(ws, 2)
wb.save(os.path.join(DEL, '出厂检验报告核验报告.xlsx')); print('deliverable done')

# ============ stats.json ============
def t3_z():
    for f in T3_findings:
        if f[1].startswith('J3'):
            return f[2]
    return ''
stats = OrderedDict([
 ('task_no', TASK_NO), ('period', PERIOD), ('supplier', SUPPLIER),
 ('reports', OrderedDict([('n', len(REPD)),
                          ('samples_total', total_samples),
                          ('sample_sizes', {r['rpt']: r['n'] for r in REPD}),
                          ('qty', {r['rpt']: r['qty'] for r in REPD}),
                          ('req_n', {r['rpt']: req_n(r['qty']) for r in REPD})])),
 ('prod_batches', OrderedDict([('n', len(PROD_BATCHES)), ('tested', 6), ('untested', 2)])),
 ('ships', OrderedDict([('n', len(SHIPS))])),
 ('baseline', OrderedDict([('sku', ['NB', 'XL', 'S']), ('items', len(INDS)), ('hist_batches', 12)])),
 ('tests', OrderedDict([
    ('T1', OrderedDict([('n_findings', len(T1_findings)), ('detail', T1_findings)])),
    ('T2', OrderedDict([('n_findings', len(T2_findings)), ('detail', T2_findings)])),
    ('T3', OrderedDict([('n_findings', len(T3_findings)), ('detail', T3_findings)])),
    ('T4', OrderedDict([('n_findings', len(T4_findings)), ('detail', T4_findings)])),
    ('T5', OrderedDict([('n_findings', len(T5_findings)), ('table', T5_table)])),
 ])),
 ('defects', OrderedDict([('major', sum(1 for d in DEFECTS if d[3] == '重大')),
                          ('important', sum(1 for d in DEFECTS if d[3] == '重要')),
                          ('general', sum(1 for d in DEFECTS if d[3] == '一般')),
                          ('total', len(DEFECTS))])),
 ('disposition', OrderedDict([('release', ['HY-CC-2025-101']),
                              ('conditional', ['HY-CC-2025-102']),
                              ('retest', ['HY-CC-2025-103', 'HY-CC-2025-105']),
                              ('void_reinspect', ['HY-CC-2025-104']),
                              ('ng_handling', ['HY-CC-2025-106'])])),
 ('closure', f'6报告全检83样本；T1批次不一致3；T2抽样不符合2；T3判例{len(T3_findings)}；T4要素缺陷3；T5判定错误2；缺陷15=重大4/重要10/一般1'),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
