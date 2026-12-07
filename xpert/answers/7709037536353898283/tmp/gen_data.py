#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037536353898283 评估区域供给覆盖（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby「棉朵闪送」杭州站 12 商圈供给覆盖健康度评估（评估基准日 2025-12-12，
# 双12前）。双维口径：SKU覆盖率（商圈联合在架/核心品类目标SKU清单）+ 时段加权覆盖率
# （6时段需求权重×时段达标判定），按 HEA-01~10 分级 A健康/B亚健康/C预警/D失修。
# 与同 s3 姊妹题差异：本题评估单元=城市内商圈，双维=SKU×时段；非城市分层（T6口径）
# 亦非跨城横向对标（T9口径）。
# 自包含：目标清单/在架明细/分时段营业明细/商家台账全部内联；样式复用 tmp/package_template/xlsx_common.py
import json, os, sys, datetime as dt
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BASE = dt.date(2025, 12, 12)   # 评估基准日（周五，双12当天开售前监测快照取数 2025-12-11）

# ============================================================
# 主数据
# ============================================================
# 8 大母婴核心品类目标SKU（HEA-01：商圈目标清单，合计200）
CATS = [
 ('奶粉/液态奶', 40), ('纸尿裤/拉拉裤', 35), ('婴儿辅食/零食', 30), ('洗护清洁', 25),
 ('喂养用品', 20), ('孕产妇用品', 15), ('婴童玩具', 20), ('出行装备', 15),
]
TARGET = [c[1] for c in CATS]
TARGET_TOTAL = sum(TARGET)   # 200
assert TARGET_TOTAL == 200

# 6 时段（名称, 区间, 需求权重%, 达标阈值=营业商家数）
SLOTS = [
 ('早高峰', '08:00-11:00', 15, 2), ('午间', '11:00-14:00', 20, 2),
 ('下午', '14:00-17:00', 15, 2), ('晚高峰', '17:00-20:00', 25, 2),
 ('夜间', '20:00-23:00', 20, 2), ('深夜', '23:00-08:00', 5, 1),
]
assert sum(s[2] for s in SLOTS) == 100

# 12 商圈：名称, 等级, 在营商家数, 达标商家数(商家SKU完备率≥80%), 配送半径km,
# 常驻人口万, 母婴家庭万户, [8品类在架SKU数], [6时段营业商家数]
DIST = [
 ('武林商圈', '核心商圈', 8, 5, 3.0, 28.5, 2.6, [36,32,28,23,18,14,18,13], [5,6,6,7,4,2]),
 ('湖滨商圈', '核心商圈', 7, 4, 3.0, 24.0, 2.2, [37,33,28,24,19,14,18,13], [3,5,5,6,3,1]),
 ('钱江新城', '核心商圈', 6, 4, 3.5, 22.0, 2.4, [34,30,26,21,17,12,16,14], [3,4,4,5,2,0]),
 ('滨江星光大道', '区域商圈', 5, 3, 4.0, 33.0, 3.5, [32,28,25,20,16,11,16,12], [2,3,3,4,1,0]),
 ('城西银泰', '区域商圈', 5, 3, 4.0, 30.5, 3.1, [30,26,23,19,14,10,16,12], [2,2,3,4,2,0]),
 ('拱墅万达', '区域商圈', 6, 3, 4.0, 26.0, 2.5, [31,27,24,19,15,11,16,12], [1,3,3,4,2,0]),
 ('未来科技城', '区域商圈', 5, 3, 4.5, 35.0, 4.2, [28,25,22,17,13,9,15,11], [2,2,2,3,1,0]),
 ('萧山万象汇', '区域商圈', 5, 3, 4.5, 27.5, 2.6, [29,26,22,18,14,10,15,11], [1,2,2,3,2,0]),
 ('下沙大学城', '新兴商圈', 4, 2, 5.0, 32.0, 1.8, [26,23,20,16,12,8,13,10], [2,3,3,4,1,0]),
 ('临平新城', '新兴商圈', 4, 2, 5.0, 31.0, 2.7, [24,21,18,14,11,7,13,10], [2,2,2,3,1,1]),
 ('良渚文化村', '新兴商圈', 3, 1, 5.5, 18.5, 1.9, [22,20,17,14,10,6,12,9], [1,1,2,2,0,0]),
 ('富阳银泰', '新兴商圈', 3, 1, 5.5, 21.0, 1.7, [20,19,15,13,10,6,11,8], [2,2,1,3,2,0]),
]
assert len(DIST) == 12
# 一致性校验：各时段营业商家数 <= 在营商家数；8品类在架 <= 目标
for d in DIST:
    assert max(d[8]) <= d[2], d[0]
    for i in range(8):
        assert d[7][i] <= TARGET[i], (d[0], CATS[i])

# ------------------------------------------------------------
# 计算：SKU覆盖率 / 时段加权覆盖率 / 综合分 / 分级
# ------------------------------------------------------------
SKU_FLOOR, SKU_A = 70.0, 85.0      # SKU覆盖率阈值：下限70 / 健康线85
SLOT_FLOOR, SLOT_A = 60.0, 80.0    # 时段覆盖率阈值：下限60 / 健康线80

def grade(sku_pct, slot_pct):
    if sku_pct >= SKU_A and slot_pct >= SLOT_A:
        return 'A 健康'
    if sku_pct < SKU_FLOOR and slot_pct < SLOT_FLOOR:
        return 'D 失修'
    if (sku_pct < SKU_FLOOR) != (slot_pct < SLOT_FLOOR):
        return 'C 预警'
    return 'B 亚健康'

ROW = {}
for d in DIST:
    name = d[0]
    instock = sum(d[7])
    sku_pct = instock / TARGET_TOTAL * 100
    covered = [i for i in range(6) if d[8][i] >= SLOTS[i][3]]
    slot_pct = sum(SLOTS[i][2] for i in covered)
    score = round(0.5 * sku_pct + 0.5 * slot_pct, 2)
    g = grade(sku_pct, slot_pct)
    short = []
    if sku_pct < SKU_FLOOR: short.append('SKU')
    if slot_pct < SLOT_FLOOR: short.append('时段')
    if g.startswith('B'):
        short = ['SKU'] if sku_pct < SKU_A else (['时段'] if slot_pct < SLOT_A else [])
        if sku_pct < SKU_A and slot_pct < SLOT_A: short = ['SKU', '时段']
    ROW[name] = dict(instock=instock, gap=TARGET_TOTAL - instock, sku=sku_pct,
                     slot=slot_pct, covered=covered, score=score, grade=g,
                     short='、'.join(short) if short else '—')

grade_order = ['A 健康', 'B 亚健康', 'C 预警', 'D 失修']
gc = {g: sum(1 for v in ROW.values() if v['grade'] == g) for g in grade_order}
print('分级分布=%s' % gc)

# 修复优先级：非A类按综合分升序，同分按SKU低者/商圈名录序优先
fix = sorted([v | {'name': n} for n, v in ROW.items() if not v['grade'].startswith('A')],
             key=lambda v: (v['score'], v['sku']))
for i, v in enumerate(fix, 1):
    ROW[v['name']]['prio'] = 'P%d' % i
for n, v in ROW.items():
    if 'prio' not in v: v['prio'] = '观察'
print('修复序=%s' % [(v['prio'], n, v['score']) for n, v in ROW.items() if v['prio'] != '观察'])

city_sku = sum(v['instock'] for v in ROW.values()) / (TARGET_TOTAL * 12) * 100
city_slot = sum(v['slot'] for v in ROW.values()) / 12
print('全市SKU=%.2f%% 时段=%.2f%%' % (city_sku, city_slot))

# 品类全市覆盖率
cat_pct = []
for i, c in enumerate(CATS):
    s = sum(d[7][i] for d in DIST)
    cat_pct.append((c[0], s, c[1] * 12, s / (c[1] * 12) * 100))
cat_pct.sort(key=lambda x: x[3])
print('品类覆盖率(升序)=%s' % [(c[0], '%.1f%%' % c[3]) for c in cat_pct])

# 时段达标商圈数
slot_ok = [sum(1 for d in DIST if d[8][i] >= SLOTS[i][3]) for i in range(6)]
print('时段达标商圈数=%s' % slot_ok)

# 商家台账：每商圈 N 家，时段覆盖按贪心分配（保证分时段营业数与附件04一致）
MERCH = []
for d in DIST:
    name, n_merch, n_pass = d[0], d[2], d[3]
    need = list(d[8])
    loads = [[] for _ in range(n_merch)]
    for s in range(6):
        cand = sorted(range(n_merch), key=lambda i: (len(loads[i]), i))
        for i in cand[:need[s]]:
            loads[i].append(s)
    for i in range(n_merch):
        rate = (0.95 - 0.03 * i) if i < n_pass else (0.78 - 0.04 * (i - n_pass))
        MERCH.append((name, 'BB-HZ-%s-%02d' % (DIST.index(d) + 1, i + 1), i,
                      round(rate, 2), sorted(loads[i])))
assert len(MERCH) == sum(d[2] for d in DIST)
for d in DIST:
    ms = [m for m in MERCH if m[0] == d[0]]
    for s in range(6):
        assert sum(1 for m in ms if s in m[4]) == d[8][s], (d[0], s)
    assert sum(1 for m in ms if m[3] >= 0.80) == d[3], d[0]
print('商家台账=%d家, 达标=%d家' % (len(MERCH), sum(1 for m in MERCH if m[3] >= 0.80)))

MTYPE = ['母婴旗舰店', '连锁母婴店', '进口精品店', '商超母婴区', '社区母婴店', '药房母婴柜']

# ============================================================
# 附件01 商圈覆盖健康度评估规则（HEA-01~10）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估规则'
write_title(ws, '棉朵BloomBaby · 附件01 商圈供给覆盖健康度评估规则（HEA-01~10，杭州站12商圈，评估基准日%s）' % BASE.isoformat(), 4)
ws.append([])
hdr = ['规则编号', '规则名称', '口径/算法定义', '输出物']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['HEA-01', '评估单元与目标清单', '评估单元=杭州「棉朵闪送」12个商圈（非网格、非城市层级）；每个商圈统一适用8大母婴核心品类目标SKU清单，合计200个SKU（附件02）；商圈间目标不因等级调整，以保证横向可比', '12商圈评估对象表'],
 ['HEA-02', 'SKU覆盖率口径', 'SKU覆盖率=商圈内全部在营商家「联合在架」的核心品类SKU数 ÷ 目标SKU数200 ×100%；联合在架=去重统计，即同一SKU多家在架只计1次；在架判定=监测日（2025-12-11）状态为上架且近7天有动销或库存>0', '商圈SKU覆盖率%'],
 ['HEA-03', '时段加权覆盖率口径', '时段覆盖率=Σ（达标时段的需求权重）；6时段权重=早高峰15%/午间20%/下午15%/晚高峰25%/夜间20%/深夜5%（合计100%）；时段达标=该时段商圈内营业商家数≥2家，深夜时段（23:00-08:00）阈值降为≥1家；平均履约时长仅作服务质量参考，不计入覆盖判定', '商圈时段覆盖率%'],
 ['HEA-04', '健康度分级矩阵', 'A健康=SKU≥85%且时段≥80%；D失修=SKU<70%且时段<60%；C预警=恰一维低于下限（SKU<70%或时段<60%，另一维达标下限）；B亚健康=其余（双维均≥下限但未达A）', '商圈分级A/B/C/D'],
 ['HEA-05', '综合健康分与修复优先级', '综合健康分=0.5×SKU覆盖率+0.5×时段覆盖率（仅用于排序，不改变分级）；非A商圈按综合分升序编修复优先级P1~Pn，同分者SKU覆盖率低者优先；A类进观察池不列修复', '修复优先级P1~P9'],
 ['HEA-06', '短板维度判定', 'C类短板=低于下限的那一维；D类=双短板；B类短板=未达健康线（SKU<85%或时段<80%）的一维或双维；A类无短板', '短板维度（SKU/时段/双维）'],
 ['HEA-07', '修复动作映射', 'SKU短板→品类定向招商与铺货（缺口SKU按品类补齐，优先全市最低覆盖品类）；时段短板→商家延时营业协议+分时段运力增补（重点夜间/深夜）；双短板→立行立改专项（D类7天出整改方案）；C类限期30天、B类90天优化排期', '修复动作清单'],
 ['HEA-08', '数据口径与监测日', '在架SKU与营业时段数据取数日=2025-12-11（T-1快照），评估基准日=2025-12-12；营业商家=当日实际接单状态为开的商家；需求权重取自近90天商圈分时段订单分布，全商圈统一一套权重', '口径声明'],
 ['HEA-09', '达标商家人数口径', '达标商家=商家SKU完备率≥80%（商家自身在架核心SKU/200）；达标商家数用于供给质量参考，不直接参与覆盖率计算（覆盖率按商圈联合在架去重计）', '达标商家数'],
 ['HEA-10', '复算要求', '报告全部数字必须可由附件02~05独立复算：SKU覆盖率=附件03在架合计/200；时段覆盖率=附件04达标时段权重和；分级与优先级=HEA-04/05套用；附件05商家时段分布须与附件04营业商家数一致', '可复算声明'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [10, 22, 100, 22]); wrap_all(ws, 4)

ws2 = wb.create_sheet('分级矩阵与阈值')
ws2.append(['分级', '判定条件', '商圈名单', '修复时限']); style_header(ws2, 1, 4)
for g, cond, names, tlim in [
 ('A 健康', 'SKU≥85% 且 时段≥80%', '、'.join(n for n, v in ROW.items() if v['grade'] == 'A 健康'), '—（观察池）'),
 ('B 亚健康', '双维≥下限但未达A', '、'.join(n for n, v in ROW.items() if v['grade'] == 'B 亚健康'), '90天优化排期'),
 ('C 预警', '恰一维低于下限（SKU<70% 或 时段<60%）', '、'.join(n for n, v in ROW.items() if v['grade'] == 'C 预警'), '限期30天'),
 ('D 失修', 'SKU<70% 且 时段<60%（双低）', '、'.join(n for n, v in ROW.items() if v['grade'] == 'D 失修'), '7天立行立改'),
]:
    ws2.append([g, cond, names, tlim])
autowidth(ws2, [10, 44, 60, 16]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('时段与权重表')
ws3.append(['时段', '区间', '需求权重%', '达标阈值（营业商家数）', '达标商圈数']); style_header(ws3, 1, 5)
for i, s in enumerate(SLOTS):
    ws3.append([s[0], s[1], s[2], '≥%d家' % s[3], slot_ok[i]])
ws3.append(['合计', '—', 100, '—', '—'])
autowidth(ws3, [10, 16, 12, 20, 12]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件01_商圈覆盖健康度评估规则.xlsx')); print('att01 done')

# ============================================================
# 附件02 商圈名录与目标SKU清单
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '商圈名录'
write_title(ws, '棉朵BloomBaby · 附件02 杭州站商圈名录与目标SKU清单（12商圈，监测日2025-12-11）', 7)
ws.append([])
hdr = ['商圈', '等级', '在营商家数', '达标商家数(完备率≥80%)', '配送半径km', '常驻人口(万)', '母婴家庭(万户)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for d in DIST:
    ws.append([d[0], d[1], d[2], d[3], d[4], d[5], d[6]])
ws.append(['全市合计', '—', sum(d[2] for d in DIST), sum(d[3] for d in DIST), '—',
           round(sum(d[5] for d in DIST), 1), round(sum(d[6] for d in DIST), 1)])
autowidth(ws, [14, 10, 12, 20, 12, 14, 14]); wrap_all(ws, 4)

ws2 = wb.create_sheet('核心品类目标SKU清单')
ws2.append(['品类', '目标SKU数', '占比%', '重点SKU示例']); style_header(ws2, 1, 4)
examples = {
 '奶粉/液态奶': '各段婴幼儿配方奶粉、孕妇奶粉、儿童成长奶',
 '纸尿裤/拉拉裤': 'NB~XXL纸尿裤、拉拉裤、游泳裤',
 '婴儿辅食/零食': '米粉、果泥、磨牙棒、泡芙、辅食油',
 '洗护清洁': '洗发沐浴、护臀膏、奶瓶清洗、洗衣液',
 '喂养用品': '奶瓶、奶嘴、餐具、围兜、吸奶器配件',
 '孕产妇用品': '待产包、防溢乳垫、产后修复、孕妇装',
 '婴童玩具': '安抚玩具、牙胶、健身架、布书',
 '出行装备': '婴儿背带、推车配件、安全座椅配件',
}
for c, t in CATS:
    ws2.append([c, t, round(t / TARGET_TOTAL * 100, 1), examples[c]])
ws2.append(['合计', TARGET_TOTAL, 100.0, '—'])
autowidth(ws2, [18, 12, 10, 60]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_商圈名录与目标SKU清单.xlsx')); print('att02 done')

# ============================================================
# 附件03 商圈SKU在架监测明细（12×8=96行）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'SKU在架明细'
write_title(ws, '棉朵BloomBaby · 附件03 商圈SKU在架监测明细（12商圈×8品类=96行，联合在架去重口径，监测日2025-12-11）', 5)
ws.append([])
hdr = ['商圈', '品类', '目标SKU数', '联合在架SKU数', '覆盖率%']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for d in DIST:
    for i, (c, t) in enumerate(CATS):
        ws.append([d[0], c, t, d[7][i], round(d[7][i] / t * 100, 1)])
autowidth(ws, [14, 16, 12, 14, 10]); wrap_all(ws, 4)

ws2 = wb.create_sheet('商圈汇总')
ws2.append(['商圈', '在架SKU合计', '目标', '缺口SKU数', 'SKU覆盖率%']); style_header(ws2, 1, 5)
for d in DIST:
    v = ROW[d[0]]
    ws2.append([d[0], v['instock'], TARGET_TOTAL, v['gap'], round(v['sku'], 1)])
ws2.append(['全市合计', sum(v['instock'] for v in ROW.values()), TARGET_TOTAL * 12,
            TARGET_TOTAL * 12 - sum(v['instock'] for v in ROW.values()), round(city_sku, 2)])
autowidth(ws2, [14, 14, 10, 12, 12]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_商圈SKU在架监测明细.xlsx')); print('att03 done')

# ============================================================
# 附件04 商圈分时段营业监测明细（12×6=72行）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分时段营业明细'
write_title(ws, '棉朵BloomBaby · 附件04 商圈分时段营业监测明细（12商圈×6时段=72行，监测日2025-12-11；履约时长仅参考不计入覆盖判定）', 7)
ws.append([])
hdr = ['商圈', '时段', '区间', '需求权重%', '营业商家数', '时段达标', '平均履约时长(分钟)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for di, d in enumerate(DIST):
    for si, s in enumerate(SLOTS):
        ok = '是' if d[8][si] >= s[3] else '否'
        dur = 19 + (di * 5 + si * 7) % 14
        ws.append([d[0], s[0], s[1], s[2], d[8][si], ok, dur])
autowidth(ws, [14, 10, 14, 12, 12, 10, 18]); wrap_all(ws, 4)

ws2 = wb.create_sheet('商圈时段覆盖汇总')
ws2.append(['商圈', '达标时段', '达标时段数', '时段加权覆盖率%']); style_header(ws2, 1, 4)
for d in DIST:
    v = ROW[d[0]]
    names = '、'.join(SLOTS[i][0] for i in v['covered']) or '无'
    ws2.append([d[0], names, len(v['covered']), v['slot']])
ws2.append(['全市均值', '—', '—', round(city_slot, 2)])
autowidth(ws2, [14, 40, 12, 16]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_商圈分时段营业监测明细.xlsx')); print('att04 done')

# ============================================================
# 附件05 商圈在营商家台账（61家）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '在营商家台账'
write_title(ws, '棉朵BloomBaby · 附件05 商圈在营商家台账（61家，监测日2025-12-11；营业时段分布与附件04一致）', 7)
ws.append([])
hdr = ['商圈', '商家编号', '商家类型', 'SKU完备率%', '达标商家', '营业时段', '24h营业']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for (name, mid, mi, rate, slots) in MERCH:
    ws.append([name, mid, MTYPE[mi % len(MTYPE)], round(rate * 100, 1),
               '是' if rate >= 0.80 else '否',
               '、'.join(SLOTS[s][0] for s in slots), '是' if 5 in slots else '否'])
autowidth(ws, [14, 14, 12, 12, 10, 40, 10]); wrap_all(ws, 4)

ws2 = wb.create_sheet('台账口径')
ws2.append(['口径项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('台账范围', '杭州站12商圈全部在营商家61家（与附件02商圈名录在营商家数一致），无抽样'),
 ('完备率口径', 'SKU完备率=商家自身在架核心品类SKU数/200；≥80%为达标商家（HEA-09）'),
 ('营业时段口径', '营业时段=商家当日实际接单开启的时段集合；各时段营业商家数=覆盖该时段的商家计数，与附件04一致'),
 ('24h标记', '覆盖深夜时段（23:00-08:00）的商家记为24h营业'),
 ('用途', '供给质量参考：达标商家数少=供给依赖少数商家或整体完备率低，修复动作应含商家结构优化'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_商圈在营商家台账.xlsx')); print('att05 done')

# ============================================================
# deliverable《商圈级供给覆盖健康度评估报告.xlsx》（7 sheets）
# ============================================================
FIX_ACTION = {
 'SKU': '品类定向招商与铺货（缺口SKU按品类补齐，优先全市最低覆盖品类）',
 '时段': '商家延时营业协议+分时段运力增补（重点夜间/深夜）',
 'SKU、时段': '双维立行立改专项：定向招商铺货+延时营业+运力增补同步推进',
 '—': '巩固保持，进观察池',
}
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估总览'
write_title(ws, '棉朵BloomBaby · 商圈级供给覆盖健康度评估报告 · 评估总览（杭州站12商圈 · 基准日%s · HEA-01~10）' % BASE.isoformat(), 4)
ws.append([])
ws.append(['项目', '结果', '口径/依据', '备注']); style_header(ws, ws.max_row, 4)
for a, b, c, d in [
 ['评估对象', '杭州「棉朵闪送」12商圈', '附件02名录；HEA-01', '核心3/区域5/新兴4'],
 ['分级分布', 'A健康3 / B亚健康5 / C预警3 / D失修1（分母=12）', 'HEA-04', 'D=良渚文化村（唯一双低）'],
 ['全市SKU覆盖率', '在架合计%d / 目标%d = %.2f%%' % (sum(v['instock'] for v in ROW.values()), TARGET_TOTAL * 12, city_sku), '附件03；HEA-02', '联合在架去重口径'],
 ['全市时段覆盖率（均值）', '%.2f%%（12商圈加权覆盖率算术均值）' % city_slot, '附件04；HEA-03', '权重=需求占比15/20/15/25/20/5'],
 ['最短板品类', '孕产妇用品%.1f%%（缺口%d）、喂养用品%.1f%%、洗护清洁%.1f%%' % (cat_pct[0][3], cat_pct[0][2] - cat_pct[0][1], cat_pct[1][3], cat_pct[2][3]), '附件03品类汇总', '定向铺货优先序'],
 ['时段短板', '深夜达标商圈%d/12（%.0f%%）；夜间20-23达标%d/12' % (slot_ok[5], slot_ok[5] / 12 * 100, slot_ok[4]), '附件04', '良渚时段覆盖率仅40%'],
 ['修复优先级', 'P1良渚文化村 / P2富阳银泰 / P3临平新城 / P4下沙大学城 / P5未来科技城 / P6萧山万象汇 / P7滨江星光大道 / P8拱墅万达 / P9城西银泰', 'HEA-05', '综合分升序，同分SKU低者优先'],
]:
    ws.append([a, b, c, d])
autowidth(ws, [18, 60, 24, 40]); wrap_all(ws, 4)

ws = wb.create_sheet('商圈健康度分级明细')
write_title(ws, '报告 · 12商圈健康度分级明细（SKU×时段双维，HEA-04/05/06）', 9)
ws.append([])
hdr = ['商圈', '等级', '在架SKU', 'SKU覆盖率%', '时段覆盖率%', '综合健康分', '分级', '短板维度', '修复优先级']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for d in DIST:
    v = ROW[d[0]]
    ws.append([d[0], d[1], v['instock'], round(v['sku'], 1), v['slot'], v['score'],
               v['grade'], v['short'], v['prio']])
autowidth(ws, [14, 10, 10, 12, 12, 12, 10, 12, 12]); wrap_all(ws, 4)

ws = wb.create_sheet('SKU覆盖短板分析')
write_title(ws, '报告 · SKU覆盖短板分析（全市品类覆盖排序+商圈缺口）', 5)
ws.append([])
ws.append(['品类', '全市在架', '全市目标', '缺口', '全市覆盖率%']); style_header(ws, ws.max_row, 5)
for c, s, t, p in cat_pct:
    ws.append([c, s, t, t - s, round(p, 1)])
ws.append([])
ws.append(['商圈', 'SKU覆盖率%', '缺口SKU数', '最短板品类', '修复指向']); style_header(ws, ws.max_row, 5)
for d in DIST:
    v = ROW[d[0]]
    worst_i = min(range(8), key=lambda i: d[7][i] / TARGET[i])
    ws.append([d[0], round(v['sku'], 1), v['gap'], CATS[worst_i][0],
               FIX_ACTION['SKU'] if 'SKU' in v['short'] or v['grade'].startswith(('C', 'D')) else '—'])
autowidth(ws, [14, 12, 12, 12, 66]); wrap_all(ws, 4)

ws = wb.create_sheet('时段覆盖短板分析')
write_title(ws, '报告 · 时段覆盖短板分析（达标=营业商家数≥2，深夜≥1；权重15/20/15/25/20/5）', 9)
ws.append([])
hdr = ['商圈'] + [s[0] + '(' + str(s[2]) + '%)' for s in SLOTS] + ['时段覆盖率%', '短板时段']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for d in DIST:
    v = ROW[d[0]]
    miss = '、'.join(SLOTS[i][0] for i in range(6) if i not in v['covered']) or '无'
    ws.append([d[0]] + [('√' if i in v['covered'] else '×') for i in range(6)] + [v['slot'], miss])
ws.append([])
ws.append(['时段达标商圈数'] + ['%d/12' % slot_ok[i] for i in range(6)] + ['', ''])
autowidth(ws, [14] + [11] * 6 + [14, 26]); wrap_all(ws, 4)

ws = wb.create_sheet('双维矩阵象限')
write_title(ws, '报告 · 双维矩阵象限分布（HEA-04：健康线SKU85/时段80，下限SKU70/时段60）', 4)
ws.append([])
ws.append(['象限/分级', '判定', '商圈（SKU%/时段%）', '处置原则']); style_header(ws, ws.max_row, 4)
for g, cond, t in [
 ('A 健康', 'SKU≥85且时段≥80', '巩固保持：观察池，每季度复评'),
 ('B 亚健康', '双维≥下限未达A', '优化提升：90天排期，补短板维度'),
 ('C 预警', '恰一维低于下限', '限期修复：30天内提交修复计划'),
 ('D 失修', 'SKU<70且时段<60', '立行立改：7天内出专项整改方案'),
]:
    names = '；'.join('%s(%.1f/%d)' % (n, v['sku'], v['slot'])
                     for n, v in ROW.items() if v['grade'] == g)
    ws.append([g, cond, names, t])
autowidth(ws, [10, 24, 90, 34]); wrap_all(ws, 4)

ws = wb.create_sheet('修复动作清单')
write_title(ws, '报告 · 修复动作清单（P1~P9，HEA-05/07）', 7)
ws.append([])
hdr = ['优先级', '商圈', '分级', '短板维度', '修复动作', '责任方', '时限']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for i, fv in enumerate(fix, 1):
    n = fv['name']; v = ROW[n]
    lim = '7天' if v['grade'].startswith('D') else ('30天' if v['grade'].startswith('C') else '90天')
    ws.append(['P%d' % i, n, v['grade'], v['short'], FIX_ACTION.get(v['short'], '综合修复'),
               '招商组+供给运营' if 'SKU' in v['short'] else '商家运营+运力组', lim])
autowidth(ws, [8, 14, 10, 14, 66, 20, 10]); wrap_all(ws, 4)

ws = wb.create_sheet('复核与口径说明')
write_title(ws, '报告 · 复核与闭环清单（7项）+ 口径说明', 4)
ws.append([])
ws.append(['序号', '复核/闭环项', '责任方/依据', '时限']); style_header(ws, ws.max_row, 4)
for a in [
 ('1', '良渚文化村（D失修，SKU55.0%/时段40%）立行立改专项方案上会', '供给运营负责人 / HEA-07', '2025-12-19前'),
 ('2', '富阳银泰/临平新城/下沙大学城（C预警，SKU短板）30天定向招商铺货计划', '招商组 / HEA-07', '2026-01-11前'),
 ('3', '全市孕产妇用品（65.6%）与喂养用品（70.4%）品类补货专项：缺口62/71个SKU', '品类运营 / HEA-02', '2025-12-26前'),
 ('4', '夜间20-23点营业商家不足商圈（滨江/未来/下沙）延时协议签订', '商家运营 / HEA-03', '2025-12-31前'),
 ('5', '深夜时段达标商圈仅3/12：24h商家招募与夜间运力补贴评审', '运力组 / HEA-03', '2026-01-15前'),
 ('6', 'B类5商圈90天优化排期归档（滨江/城西/拱墅/未来/萧山）', '供给运营 / HEA-05', '2026-03-12前'),
 ('7', '报告数字复核：分级3/5/3/1、全市SKU72.75%/时段81.25%与附件03/04一致性核对', '数据分析 / HEA-10', '2025-12-16前'),
]:
    ws.append(list(a))
ws.append([])
ws.append(['说明项', '内容', '', '']); style_header(ws, ws.max_row, 4)
for a, b in [
 ('评估口径', '评估单元=城市内商圈（12个）；双维=SKU覆盖率（联合在架/200）+时段加权覆盖率（需求权重×达标判定）'),
 ('分级口径', 'A3/B5/C3/D1（分母=12）：健康线SKU85&时段80；下限SKU70&时段60；C=恰一维低，D=双低'),
 ('时段口径', '6时段权重15/20/15/25/20/5；达标=营业商家数≥2（深夜≥1）；履约时长仅参考不计入'),
 ('优先级口径', '非A按综合分（0.5SKU+0.5时段）升序P1~P9；同分SKU低者优先；A类进观察池'),
 ('数据来源', '全部数字可由附件02~05按HEA-01~10独立复算；附件05商家时段分布与附件04营业商家数一致'),
]:
    ws.append([a, b, '', ''])
autowidth(ws, [7, 66, 30, 18]); wrap_all(ws, 4)
wb.save(os.path.join(DEL, '商圈级供给覆盖健康度评估报告.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    base_date=BASE.isoformat(), measure_date='2025-12-11',
    city='杭州', district_n=len(DIST), merchant_total=len(MERCH),
    merchant_pass=sum(1 for m in MERCH if m[3] >= 0.80),
    target_total=TARGET_TOTAL, slot_weights={s[0]: s[2] for s in SLOTS},
    grade=gc,
    city_sku_pct=round(city_sku, 2), city_slot_pct=round(city_slot, 2),
    districts={n: dict(sku_pct=round(v['sku'], 2), slot_pct=v['slot'], score=v['score'],
                       grade=v['grade'], short=v['short'], prio=v['prio'],
                       instock=v['instock'], gap=v['gap'])
               for n, v in ROW.items()},
    cat_pct={c[0]: round(c[3], 2) for c in cat_pct},
    cat_worst3=[c[0] for c in cat_pct[:3]],
    slot_ok={SLOTS[i][0]: slot_ok[i] for i in range(6)},
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
