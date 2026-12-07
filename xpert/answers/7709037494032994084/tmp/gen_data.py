#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037494032994084 配置门店促销价格（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby「棉朵之家」门店双12感恩周时段特价/闪购价配置——12个SKU×4个促销时段
# （早市08:00-11:00/午市11:00-14:00/晚市17:00-21:00/闪购21:00-22:00）多时段价格表，
# 库存限卖联动（日限卖配额按30/20/35/15配比拆分时段），跨时段价格衔接冲突检测
# （倒挂/异常跳变/伪促销/毛利红线/重复配置/生效越界/门店日历/叠加/分摊/超卖10类）。
# 活动期2025-12-16~2025-12-21（6天），配置审核基准日2025-12-15。规则体系TPC-01~10。
# 自包含：配置单/SKU主数据/库存/门店日历/叠加分摊全部内联；样式复用 tmp/package_template/xlsx_common.py
import json, os, sys, math, datetime as dt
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

BASE = dt.date(2025, 12, 15)          # 配置审核基准日（周一）
ACT_START = dt.date(2025, 12, 16)     # 活动开始（周二）
ACT_END = dt.date(2025, 12, 21)       # 活动结束（周日）
DAYS = (ACT_END - ACT_START).days + 1  # 6天
assert DAYS == 6

SLOTS = ['早市', '午市', '晚市', '闪购']
SLOT_TIME = {'早市': '08:00-11:00', '午市': '11:00-14:00', '晚市': '17:00-21:00', '闪购': '21:00-22:00'}
STORES = ['S01', 'S02', 'S03', 'S04', 'S05']
ALL_S = 'S01/S02/S03/S04/S05'
FLASH_S = 'S01/S02/S03/S05'   # S04商场店21:30闭店，闪购时长30分钟<45分钟下限，全店不开展闪购
MEMBER_SHARE = 0.35           # 会员订单占比（附件05测算参数）
ALLOC_RATIO = {'早市': 0.30, '午市': 0.20, '晚市': 0.35, '闪购': 0.15}  # 时段配额配比
MARGIN_LINE = 0.05            # 毛利红线：时段标价毛利率≥5%
JUMP_LINE = 0.15              # 相邻时段降幅>15%触发异常跳变复核

# ============================================================
# SKU主数据（12个）：编码/名称/品类/成本价/日常零售价/日限卖配额（件/店/日）
# ============================================================
SKUS = {
 'SKU-001': dict(name='婴幼儿配方奶粉1段800g', cat='奶粉', cost=215.00, daily=268.00, quota=4),
 'SKU-002': dict(name='婴幼儿配方奶粉3段800g', cat='奶粉', cost=198.00, daily=248.00, quota=4),
 'SKU-003': dict(name='纸尿裤NB码68片', cat='纸尿裤', cost=68.00, daily=99.00, quota=6),
 'SKU-004': dict(name='纸尿裤L码52片', cat='纸尿裤', cost=75.00, daily=109.00, quota=6),
 'SKU-005': dict(name='婴儿手口湿巾80抽×6包', cat='纸品洗护', cost=35.00, daily=59.90, quota=10),
 'SKU-006': dict(name='婴儿洗衣液1.2L', cat='纸品洗护', cost=26.00, daily=45.90, quota=8),
 'SKU-007': dict(name='婴儿营养米粉225g', cat='辅食', cost=30.00, daily=52.00, quota=8),
 'SKU-008': dict(name='婴儿果泥100g×4袋', cat='辅食', cost=22.00, daily=39.90, quota=10),
 'SKU-009': dict(name='婴儿润肤乳200ml', cat='纸品洗护', cost=45.00, daily=79.00, quota=8),
 'SKU-010': dict(name='婴儿连体棉衣66码', cat='棉品服饰', cost=62.00, daily=129.00, quota=4),
 'SKU-011': dict(name='婴儿六层纱浴巾', cat='棉品服饰', cost=48.00, daily=89.00, quota=5),
 'SKU-012': dict(name='PPSU奶瓶240ml', cat='喂养用品', cost=66.00, daily=119.00, quota=6),
}
assert len(SKUS) == 12

# ============================================================
# 附件02 时段价格配置单（48行，长表：行号/SKU/时段/促销价/适用门店/生效起止/叠加标记/分摊比例/录入时间/配置人）
# 埋点：CF-04毛利击穿、CF-10倒挂、CF-13+14重复、CF-23叠加违规、CF-28异常跳变、
#       CF-29~32分摊偏离、CF-37伪促销、CF-41~44日期越界、CF-48门店日历冲突；SKU-009@S03超卖在附件03
# ============================================================
EM, NM, EV, FL = '早市', '午市', '晚市', '闪购'
STD_STK = '可叠加会员95折'
FL_STK = '不叠加任何优惠'
STD_SHR = '品牌60%/门店40%'
FL_SHR = '品牌100%'
ACT_DATES = ('2025-12-16', '2025-12-21')
BAD_DATES = ('2025-12-22', '2025-12-23')


def cf(rid, sku, slot, price, stores, stk, shr, et, dates=ACT_DATES):
    return dict(rid=rid, sku=sku, slot=slot, price=price, stores=stores,
                stk=stk, shr=shr, dates=dates, et=et)


CONFIG = [
 cf('CF-01', 'SKU-001', EM, 249.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 10:05'),
 cf('CF-02', 'SKU-001', NM, 245.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 10:05'),
 cf('CF-03', 'SKU-001', EV, 239.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 10:05'),
 cf('CF-04', 'SKU-001', FL, 205.00, FLASH_S, FL_STK, FL_SHR, '2025-12-14 10:05'),
 cf('CF-05', 'SKU-002', EM, 229.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 10:12'),
 cf('CF-06', 'SKU-002', NM, 225.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 10:12'),
 cf('CF-07', 'SKU-002', EV, 219.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 10:12'),
 cf('CF-08', 'SKU-002', FL, 209.00, FLASH_S, FL_STK, FL_SHR, '2025-12-14 10:12'),
 cf('CF-09', 'SKU-003', EM, 89.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 10:20'),
 cf('CF-10', 'SKU-003', NM, 92.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 10:20'),
 cf('CF-11', 'SKU-003', EV, 85.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 10:20'),
 cf('CF-12', 'SKU-003', FL, 79.00, FLASH_S, FL_STK, FL_SHR, '2025-12-14 10:20'),
 cf('CF-13', 'SKU-004', EM, 95.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 10:23'),
 cf('CF-14', 'SKU-004', EM, 92.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 15:40'),
 cf('CF-15', 'SKU-004', NM, 89.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 15:40'),
 cf('CF-16', 'SKU-004', EV, 85.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 15:40'),
 cf('CF-17', 'SKU-004', FL, 82.00, FLASH_S, FL_STK, FL_SHR, '2025-12-14 15:40'),
 cf('CF-18', 'SKU-005', EM, 54.90, ALL_S, STD_STK, STD_SHR, '2025-12-14 10:31'),
 cf('CF-19', 'SKU-005', NM, 52.90, ALL_S, STD_STK, STD_SHR, '2025-12-14 10:31'),
 cf('CF-20', 'SKU-005', EV, 49.90, ALL_S, STD_STK, STD_SHR, '2025-12-14 10:31'),
 cf('CF-21', 'SKU-005', FL, 45.90, FLASH_S, FL_STK, FL_SHR, '2025-12-14 10:31'),
 cf('CF-22', 'SKU-006', NM, 38.90, ALL_S, STD_STK, STD_SHR, '2025-12-14 10:38'),
 cf('CF-23', 'SKU-006', EV, 36.90, ALL_S, '可叠加会员95折+平台满减券（满199减30）', STD_SHR, '2025-12-14 10:38'),
 cf('CF-24', 'SKU-006', FL, 34.90, FLASH_S, FL_STK, FL_SHR, '2025-12-14 10:38'),
 cf('CF-25', 'SKU-007', EM, 46.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 10:45'),
 cf('CF-26', 'SKU-007', NM, 44.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 10:45'),
 cf('CF-27', 'SKU-007', EV, 44.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 10:45'),
 cf('CF-28', 'SKU-007', FL, 34.90, FLASH_S, FL_STK, FL_SHR, '2025-12-14 10:45'),
 cf('CF-29', 'SKU-008', EM, 34.90, ALL_S, STD_STK, '品牌50%/门店50%', '2025-12-14 10:52'),
 cf('CF-30', 'SKU-008', NM, 33.90, ALL_S, STD_STK, '品牌50%/门店50%', '2025-12-14 10:52'),
 cf('CF-31', 'SKU-008', EV, 32.90, ALL_S, STD_STK, '品牌50%/门店50%', '2025-12-14 10:52'),
 cf('CF-32', 'SKU-008', FL, 29.90, FLASH_S, FL_STK, '品牌50%/门店50%', '2025-12-14 10:52'),
 cf('CF-33', 'SKU-009', EM, 69.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 11:02'),
 cf('CF-34', 'SKU-009', NM, 69.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 11:02'),
 cf('CF-35', 'SKU-009', EV, 65.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 11:02'),
 cf('CF-36', 'SKU-009', FL, 59.00, FLASH_S, FL_STK, FL_SHR, '2025-12-14 11:02'),
 cf('CF-37', 'SKU-010', EM, 135.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 11:10'),
 cf('CF-38', 'SKU-010', NM, 115.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 11:10'),
 cf('CF-39', 'SKU-010', EV, 112.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 11:10'),
 cf('CF-40', 'SKU-010', FL, 109.00, FLASH_S, FL_STK, FL_SHR, '2025-12-14 11:10'),
 cf('CF-41', 'SKU-011', EM, 79.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 11:18', BAD_DATES),
 cf('CF-42', 'SKU-011', NM, 76.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 11:18', BAD_DATES),
 cf('CF-43', 'SKU-011', EV, 72.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 11:18', BAD_DATES),
 cf('CF-44', 'SKU-011', FL, 68.00, FLASH_S, FL_STK, FL_SHR, '2025-12-14 11:18', BAD_DATES),
 cf('CF-45', 'SKU-012', EM, 105.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 11:25'),
 cf('CF-46', 'SKU-012', NM, 102.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 11:25'),
 cf('CF-47', 'SKU-012', EV, 99.00, ALL_S, STD_STK, STD_SHR, '2025-12-14 11:25'),
 cf('CF-48', 'SKU-012', FL, 94.00, ALL_S, FL_STK, FL_SHR, '2025-12-14 11:25'),
]
assert len(CONFIG) == 48

# 附件03 门店×SKU期初可售库存（12×5=60行；SKU-009@S03=40<48超卖；SKU-010@S04=24=配额边界通过）
STOCK = {
 'SKU-001': dict(S01=35, S02=42, S03=38, S04=30, S05=33),
 'SKU-002': dict(S01=40, S02=36, S03=33, S04=29, S05=31),
 'SKU-003': dict(S01=55, S02=48, S03=52, S04=40, S05=44),
 'SKU-004': dict(S01=50, S02=46, S03=44, S04=38, S05=42),
 'SKU-005': dict(S01=85, S02=78, S03=90, S04=66, S05=72),
 'SKU-006': dict(S01=70, S02=64, S03=58, S04=50, S05=55),
 'SKU-007': dict(S01=66, S02=60, S03=52, S04=49, S05=54),
 'SKU-008': dict(S01=88, S02=80, S03=76, S04=64, S05=70),
 'SKU-009': dict(S01=55, S02=60, S03=40, S04=52, S05=58),
 'SKU-010': dict(S01=30, S02=28, S03=26, S04=24, S05=27),
 'SKU-011': dict(S01=42, S02=38, S03=36, S04=31, S05=34),
 'SKU-012': dict(S01=48, S02=44, S03=50, S04=37, S05=40),
}

# 门店（附件04）：S04商场店10:00-21:30，早市10:00-11:00（1小时，满足1小时下限），闪购仅30分钟<45分钟下限→不开展
STORE_INFO = {
 'S01': dict(name='棉朵之家·城西银泰店', hours='08:00-22:00', em='08:00-11:00', nm='11:00-14:00', ev='17:00-21:00', fl='21:00-22:00', flash=True),
 'S02': dict(name='棉朵之家·滨江宝龙店', hours='08:00-22:00', em='08:00-11:00', nm='11:00-14:00', ev='17:00-21:00', fl='21:00-22:00', flash=True),
 'S03': dict(name='棉朵之家·拱墅万达店', hours='08:00-22:00', em='08:00-11:00', nm='11:00-14:00', ev='17:00-21:00', fl='21:00-22:00', flash=True),
 'S04': dict(name='棉朵之家·西溪龙湖店（商场店）', hours='10:00-21:30', em='10:00-11:00', nm='11:00-14:00', ev='17:00-21:00', fl='—（不开展）', flash=False),
 'S05': dict(name='棉朵之家·未来科技城店', hours='08:00-22:00', em='08:00-11:00', nm='11:00-14:00', ev='17:00-21:00', fl='21:00-22:00', flash=True),
}

# ============================================================
# 冲突检测引擎（TPC-09 检测顺序：①伪促销 ②重复配置 ③生效日期越界 ④门店日历冲突
# ⑤价格倒挂 ⑥异常跳变 ⑦毛利红线 ⑧库存超卖 ⑨叠加标记 ⑩分摊比例）
# ============================================================
def r4(x):
    return round(x, 4)


conflicts = []  # (seq, ctype, level, sku, target, detail, rule)


def add_conf(ctype, level, sku, target, detail, rule):
    conflicts.append(dict(seq=len(conflicts) + 1, ctype=ctype, level=level, sku=sku,
                          target=target, detail=detail, rule=rule))


# ①伪促销：时段价≥日常价
for c in CONFIG:
    d = SKUS[c['sku']]['daily']
    if c['price'] >= d:
        add_conf('伪促销', '阻断级', c['sku'], c['rid'],
                 '%s%s时段价%.2f元≥日常价%.2f元，不具促销效力' % (c['sku'], c['slot'], c['price'], d),
                 'TPC-05')
# ②重复配置：同SKU同时段多条
seen = {}
for c in CONFIG:
    key = (c['sku'], c['slot'])
    if key in seen:
        add_conf('重复配置', '阻断级', c['sku'], '%s+%s' % (seen[key], c['rid']),
                 '%s%s存在两条配置（%s / %s），同时段只允许一条生效' % (c['sku'], c['slot'], seen[key], c['rid']),
                 'TPC-08')
    else:
        seen[key] = c['rid']
# ③生效日期越界
for c in CONFIG:
    s, e = c['dates']
    if s < ACT_START.isoformat() or e > ACT_END.isoformat():
        add_conf('生效日期越界', '阻断级', c['sku'], c['rid'],
                 '%s%s生效期%s~%s越出活动期%s~%s' % (c['sku'], c['slot'], s, e, ACT_START.isoformat(), ACT_END.isoformat()),
                 'TPC-03')
# ④门店日历冲突：闪购行含S04
for c in CONFIG:
    if c['slot'] == FL and 'S04' in c['stores'].split('/'):
        add_conf('门店日历冲突', '阻断级', c['sku'], c['rid'],
                 '%s闪购适用门店含S04；S04商场店21:30闭店，闪购可执行时长30分钟<45分钟下限，全店不开展闪购' % c['sku'],
                 'TPC-02')
# ⑤价格倒挂 / ⑥异常跳变：按SKU参与时段序列相邻比较（取每时段价格行，重复行各自独立不参与梯度判定）
by_sku = {}
for c in CONFIG:
    by_sku.setdefault(c['sku'], {})[c['slot']] = c  # 后录入覆盖先录入（同键后者为最新行）
for sku, rows in by_sku.items():
    seq = [rows[s] for s in SLOTS if s in rows]
    for a, b in zip(seq, seq[1:]):
        if b['price'] > a['price']:
            add_conf('跨时段价格倒挂', '复核级', sku, b['rid'],
                     '%s%s价%.2f元＞前一时段（%s）价%.2f元，违反早市→闪购单调不升梯度' % (sku, b['slot'], b['price'], a['slot'], a['price']),
                     'TPC-04')
        elif a['price'] > 0:
            drop = r4((a['price'] - b['price']) / a['price'])
            if drop > JUMP_LINE:
                add_conf('异常跳变', '复核级', sku, b['rid'],
                         '%s%s→%s降幅%.1f%%＞15%%复核线（%.2f→%.2f元）' % (sku, a['slot'], b['slot'], drop * 100, a['price'], b['price']),
                         'TPC-05')
# ⑦毛利红线：时段标价毛利率<5%
for c in CONFIG:
    cost = SKUS[c['sku']]['cost']
    m = r4((c['price'] - cost) / c['price'])
    if m < MARGIN_LINE:
        add_conf('毛利红线击穿', '阻断级', c['sku'], c['rid'],
                 '%s%s价%.2f元毛利率%.2f%%＜5%%红线（成本%.2f元）' % (c['sku'], c['slot'], c['price'], m * 100, cost),
                 'TPC-05')
# ⑧库存超卖：门店期初库存<活动期总配额（日配额×6天）
for sku, st in STOCK.items():
    q_total = SKUS[sku]['quota'] * DAYS
    for s in STORES:
        if st[s] < q_total:
            add_conf('库存超卖风险', '阻断级', sku, '%s@%s' % (sku, s),
                     '%s店%s期初可售库存%d件＜活动期限卖总配额%d件（日配额%d×6天），超卖缺口%d件'
                     % (s, sku, st[s], q_total, SKUS[sku]['quota'], q_total - st[s]),
                     'TPC-06')
# ⑨叠加标记违规
for c in CONFIG:
    ok = (c['stk'] == FL_STK) if c['slot'] == FL else (c['stk'] == STD_STK)
    if not ok:
        add_conf('叠加规则冲突', '复核级', c['sku'], c['rid'],
                 '%s%s叠加标记「%s」违规：时段特价仅可叠加会员95折，不得叠加平台满减券/品类券' % (c['sku'], c['slot'], c['stk']),
                 'TPC-07')
# ⑩分摊比例偏离
for c in CONFIG:
    ok = (c['shr'] == FL_SHR) if c['slot'] == FL else (c['shr'] == STD_SHR)
    if not ok:
        add_conf('分摊比例偏离', '复核级', c['sku'], c['rid'],
                 '%s%s分摊标记「%s」偏离口径（早午晚=品牌60%%/门店40%%，闪购=品牌100%%）' % (c['sku'], c['slot'], c['shr']),
                 'TPC-08')

n_blk = sum(1 for x in conflicts if x['level'] == '阻断级')
n_rev = sum(1 for x in conflicts if x['level'] == '复核级')
print('冲突总数=%d 阻断=%d 复核=%d' % (len(conflicts), n_blk, n_rev))
# SKU-008四行分摊偏离合并为1个冲突项（同SKU同因），SKU-011四行日期越界合并为1个冲突项
# 检测明细按行命中，处置按SKU合并；此处断言行级命中数
assert len(conflicts) == 16, '行级冲突命中应为16条（含SKU-008×4、SKU-011×4），实际%d' % len(conflicts)
# 合并视图：按（类型×SKU）归并→10项处置对象
merge = {}
for x in conflicts:
    merge.setdefault((x['ctype'], x['sku']), []).append(x)
assert len(merge) == 10, '合并后冲突项应为10，实际%d' % len(merge)
n_blk_items = sum(1 for k in merge if merge[k][0]['level'] == '阻断级')
n_rev_items = len(merge) - n_blk_items
print('合并后冲突项=%d（阻断级%d/复核级%d）' % (len(merge), n_blk_items, n_rev_items))
for x in conflicts:
    print('  %s [%s] %s %s — %s' % (x['ctype'], x['level'], x['target'], x['rule'], x['detail'][:60]))

# ============================================================
# 冲突处置（10项，合并口径）：修正/剔除/豁免审批，产出45行生效价格表
# ============================================================
DISPOSITION = [
 dict(cid='CFL-01', ctype='毛利红线击穿', level='阻断级', target='CF-04（SKU-001闪购）', rule='TPC-05',
      action='剔除SKU-001闪购时段：奶粉品类不参与闭店闪购清仓；早/午/晚三时段正常生效'),
 dict(cid='CFL-02', ctype='跨时段价格倒挂', level='复核级', target='CF-10（SKU-003午市）', rule='TPC-04',
      action='修正午市价92.00→89.00元（与前一时段早市价持平，最小改动满足单调不升梯度）'),
 dict(cid='CFL-03', ctype='重复配置', level='阻断级', target='CF-13+CF-14（SKU-004早市）', rule='TPC-08',
      action='保留最新录入行CF-14（92.00元，15:40录入），删除先录入行CF-13（95.00元，10:23录入）；早市生效价92.00元'),
 dict(cid='CFL-04', ctype='叠加规则冲突', level='复核级', target='CF-23（SKU-006晚市）', rule='TPC-07',
      action='修正叠加标记为「可叠加会员95折」，去除平台满减券叠加'),
 dict(cid='CFL-05', ctype='异常跳变', level='复核级', target='CF-28（SKU-007闪购）', rule='TPC-05',
      action='提交品类经理豁免审批（辅食闪购深度清仓，降幅20.7%）；12-15 19:00前未签批则自动修正闪购价为37.40元（=晚市价44.00×0.85，压线15%）'),
 dict(cid='CFL-06', ctype='分摊比例偏离', level='复核级', target='CF-29~32（SKU-008全时段）', rule='TPC-08',
      action='修正分摊比例为标准口径：早/午/晚=品牌60%/门店40%，闪购=品牌100%'),
 dict(cid='CFL-07', ctype='库存超卖风险', level='阻断级', target='SKU-009@S03', rule='TPC-06',
      action='S03店SKU-009日限卖配额8→6件/日（=期初库存40件÷6天取整下限6），活动期总配额36≤库存40；其余4店维持8件/日'),
 dict(cid='CFL-08', ctype='伪促销', level='阻断级', target='CF-37（SKU-010早市）', rule='TPC-05',
      action='剔除SKU-010早市时段（早市价135.00元高于日常价129.00元，不具促销效力）；午/晚/闪正常生效'),
 dict(cid='CFL-09', ctype='生效日期越界', level='阻断级', target='CF-41~44（SKU-011全时段）', rule='TPC-03',
      action='修正生效期为活动期2025-12-16~2025-12-21（原配置2025-12-22~23整体越界，按截断口径回到活动期）'),
 dict(cid='CFL-10', ctype='门店日历冲突', level='阻断级', target='CF-48（SKU-012闪购）', rule='TPC-02',
      action='剔除S04门店闪购（适用门店修正为S01/S02/S03/S05）；SKU-012在S04仅早/午/晚生效'),
]
assert len(DISPOSITION) == 10

# 生效价格表：剔除CF-04/CF-13/CF-37，修正CF-10价/CF-23标记/CF-29~32分摊/CF-41~44日期/CF-48门店
DROP_ROWS = {'CF-04', 'CF-13', 'CF-37'}
EFFECTIVE = []
for c in CONFIG:
    if c['rid'] in DROP_ROWS:
        continue
    e = dict(c)
    if c['rid'] == 'CF-10':
        e['price'] = 89.00
    if c['rid'] == 'CF-23':
        e['stk'] = STD_STK
    if c['rid'] in ('CF-29', 'CF-30', 'CF-31'):
        e['shr'] = STD_SHR
    if c['rid'] == 'CF-32':
        e['shr'] = FL_SHR
    if c['rid'] in ('CF-41', 'CF-42', 'CF-43', 'CF-44'):
        e['dates'] = ACT_DATES
    if c['rid'] == 'CF-48':
        e['stores'] = FLASH_S
    EFFECTIVE.append(e)
assert len(EFFECTIVE) == 45
# 生效表复核：逐SKU单调不升/毛利/伪促销全通过
chk = {}
for e in EFFECTIVE:
    chk.setdefault(e['sku'], {})[e['slot']] = e['price']
for sku, rows in chk.items():
    seq = [rows[s] for s in SLOTS if s in rows]
    for a, b in zip(seq, seq[1:]):
        assert b <= a + 1e-9, '%s 修正后仍倒挂' % sku
    for s, p in rows.items():
        assert p < SKUS[sku]['daily'], '%s 修正后仍伪促销' % sku
        assert r4((p - SKUS[sku]['cost']) / p) >= MARGIN_LINE, '%s %s 修正后毛利击穿' % (sku, s)
print('生效价格表45行复核通过：单调不升/非伪促销/毛利≥5%全部成立')

# ============================================================
# 库存限卖联动：时段配额=日配额按30/20/35/15配比，四舍五入取整、尾差并入晚市
# SKU-009@S03修正后日配额=6
# ============================================================
def round_half(x):
    return int(math.floor(x + 0.5))


def alloc(q):
    a = round_half(q * ALLOC_RATIO['早市'])
    n = round_half(q * ALLOC_RATIO['午市'])
    f = round_half(q * ALLOC_RATIO['闪购'])
    return {'早市': a, '午市': n, '晚市': q - a - n - f, '闪购': f}


def quota_of(sku, store):
    if sku == 'SKU-009' and store == 'S03':
        return 6
    return SKUS[sku]['quota']


ALLOC = {}
for sku in SKUS:
    q = SKUS[sku]['quota']
    ALLOC[sku] = dict(q=q, total=q * DAYS, slots=alloc(q))
ALLOC['SKU-009']['slots_s03'] = alloc(6)
for sku in sorted(ALLOC):
    a = ALLOC[sku]
    print('%s 日配额%d → 早%d/午%d/晚%d/闪%d（活动期总配额%d）' % (
        sku, a['q'], a['slots']['早市'], a['slots']['午市'], a['slots']['晚市'], a['slots']['闪购'], a['total']))
print('SKU-009@S03修正后 日配额6 → 早%d/午%d/晚%d/闪%d（总36）' % (
    ALLOC['SKU-009']['slots_s03']['早市'], ALLOC['SKU-009']['slots_s03']['午市'],
    ALLOC['SKU-009']['slots_s03']['晚市'], ALLOC['SKU-009']['slots_s03']['闪购']))

# 库存深度校验（修正后）：全部60个SKU×店组合通过
stock_fail = []
for sku, st in STOCK.items():
    for s in STORES:
        qt = quota_of(sku, s) * DAYS
        if st[s] < qt:
            stock_fail.append((sku, s))
assert not stock_fail, stock_fail
print('库存深度校验（修正后）：60个SKU×门店组合全部通过（期初库存≥活动期总配额）')

# ============================================================
# 让利与分摊测算（财务按限卖配额全额售罄计提最大让利敞口；会员订单占比35%）
# 基础让利B=(日常价-时段价)×销量：早/午/晚 品牌60%/门店40%；闪购 品牌100%
# 会员额外让利M=时段价×5%×销量×35%（仅早/午/晚）：门店100%
# ============================================================
fin_rows = []
tot_B = tot_M = tot_brand = tot_store = 0.0
tot_vol = 0
for e in EFFECTIVE:
    sku = e['sku']; slot = e['slot']; p = e['price']; d = SKUS[sku]['daily']
    stores = e['stores'].split('/')
    v = 0
    for s in stores:
        a = alloc(quota_of(sku, s))
        v += a[slot] * DAYS
    B = round((d - p) * v, 2)
    if slot == FL:
        brand = B; store = 0.0; M = 0.0
    else:
        brand = round(B * 0.6, 2); store = round(B * 0.4, 2)
        M = round(p * 0.05 * v * MEMBER_SHARE, 2)
        store += M
    fin_rows.append(dict(rid=e['rid'], sku=sku, slot=slot, price=p, vol=v, B=B, M=M,
                         brand=round(brand, 2), store=round(store, 2),
                         total=round(brand + store, 2)))
    tot_B += B; tot_M += M; tot_brand += brand; tot_store += store; tot_vol += v
tot_B = round(tot_B, 2); tot_M = round(tot_M, 2)
tot_brand = round(tot_brand, 2); tot_store = round(tot_store, 2)
tot_exposure = round(tot_brand + tot_store, 2)
print('让利测算：总销量上限%d件，基础让利%.2f，会员额外让利%.2f，总敞口%.2f（品牌%.2f/门店%.2f）' % (
    tot_vol, tot_B, tot_M, tot_exposure, tot_brand, tot_store))
# 分时段汇总
slot_sum = {}
for r in fin_rows:
    s = slot_sum.setdefault(r['slot'], dict(vol=0, total=0.0))
    s['vol'] += r['vol']; s['total'] += r['total']
for s in SLOTS:
    if s in slot_sum:
        print('  %s 销量%d件 让利%.2f元' % (s, slot_sum[s]['vol'], round(slot_sum[s]['total'], 2)))

# ============================================================
# 附件01 时段特价闪购配置规则 TPC-01~10
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '配置规则'
write_title(ws, '棉朵BloomBaby · 附件01 门店时段特价/闪购价配置规则（TPC-01~10，审核基准日%s）' % BASE.isoformat(), 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定口径/配置口径', '输出物']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['TPC-01', '配置对象与活动时段结构', '对象=12个SKU在5家门店（S01~S05）的时段特价/闪购价配置；活动期2025-12-16~2025-12-21（6天）；每日4个促销时段：早市08:00-11:00/午市11:00-14:00/晚市17:00-21:00/闪购21:00-22:00；平峰14:00-17:00与22:00后不促销，恢复日常价', '分时段价格表'],
 ['TPC-02', '适用门店与营业日历例外', '标准门店营业08:00-22:00；S04西溪龙湖店为商场店10:00-21:30：早市缩短为10:00-11:00（1小时，满足早市最短执行时长1小时，保留）；闪购可执行时长仅30分钟＜45分钟下限→S04全店不开展闪购，任何含S04的闪购配置即冲突', '门店时段适配表'],
 ['TPC-03', '生效时序与配置锁定', '配置锁定=活动开始前一日20:00（2025-12-15 20:00）；当日07:30下发门店价签与收银参数；每行配置的生效起止日期须完整落在活动期内（2025-12-16~2025-12-21），越界即阻断；时段整点切换、价签提前5分钟翻牌', '生效时序表'],
 ['TPC-04', '价格梯度与倒挂判定', '同一SKU同日促销时段价格沿早市→午市→晚市→闪购单调不升（允许持平，闪购最低）；任一时段价＞其前一参与时段价=跨时段价格倒挂，复核级：默认修正为与前一时段持平（最小改动），或提交品类经理审批豁免', '梯度校验结果'],
 ['TPC-05', '价格红线', '①促销价≥日常价=伪促销（阻断，剔除该时段）；②时段标价毛利率=(价-成本)/价＜5%=毛利击穿（阻断；毛利红线按时段标价测算，会员折让属门店自主运营成本不计入）；③相邻参与时段降幅＞15%=异常跳变（复核，确认录入错误或审批豁免）', '红线检测结果'],
 ['TPC-06', '库存限卖配额与联动', '每SKU每店每日限卖配额（件）；时段配额按早30%/午20%/晚35%/闪15%配比，四舍五入取整、尾差并入晚市；配额为件数上限，不随门店时段时长折算；库存深度校验=门店期初可售库存≥活动期总配额（日配额×6天），不足即超卖冲突（阻断）；任一时段配额售罄→该时段剩余时间即时恢复日常价，不得沿用上一时段促销价；闪购不结转售罄配额', '配额分配表+库存校验'],
 ['TPC-07', '叠加规则', '早/午/晚市时段特价：可叠加会员95折（会员价=时段价×0.95），不得叠加平台满减券/品类券/店铺满减；闪购价为最低价兜底，不叠加任何优惠；叠加标记与此不一致即冲突', '叠加标记校验'],
 ['TPC-08', '费用分摊口径', '基础让利=（日常价-时段价）×销量：早/午/晚市品牌承担60%、门店承担40%；闪购让利品牌承担100%（闭店清仓品牌兜底）；会员95折额外让利（时段价×5%×会员订单）门店承担100%；财务按限卖配额全额售罄计提最大让利敞口，会员订单占比按35%测算；配置行分摊标记偏离口径即冲突', '让利分摊测算表'],
 ['TPC-09', '冲突检测顺序与分级处置', '检测顺序：①伪促销②重复配置③生效日期越界④门店日历冲突⑤价格倒挂⑥异常跳变⑦毛利红线⑧库存超卖⑨叠加标记⑩分摊比例；阻断级（伪促销/重复/日期越界/门店日历/毛利击穿/超卖）须修正后方可生效；复核级（倒挂/跳变/叠加/分摊）可修正或审批豁免，豁免须品类经理于锁定前签批', '冲突检测明细+处置决定'],
 ['TPC-10', '时段切换执行与售罄联动', '系统整点自动切换时段价，价签提前5分钟翻牌；时段配额售罄→即时恢复日常价并记录售罄时刻；下一时段整点按该时段配置价生效；闪购结束（22:00，S04为21:30闭店）恢复日常价；活动结束2025-12-21 22:00全部SKU恢复日常价', '切换与售罄联动记录'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [10, 24, 100, 22]); wrap_all(ws, 4)

ws2 = wb.create_sheet('时段结构速查')
ws2.append(['时段', '标准执行时段', 'S04商场店执行时段', '价格角色', '叠加口径']); style_header(ws2, 1, 5)
for a, b, c, d, e in [
 ['早市', '08:00-11:00', '10:00-11:00（缩短1小时，达下限保留）', '引流时段，折扣最浅', '可叠加会员95折'],
 ['午市', '11:00-14:00', '11:00-14:00', '日间主力时段', '可叠加会员95折'],
 ['晚市', '17:00-21:00', '17:00-21:00', '晚间高峰时段', '可叠加会员95折'],
 ['闪购', '21:00-22:00', '不开展（30分钟<45分钟下限）', '闭店清仓，价格最低', '不叠加任何优惠'],
 ['平峰', '14:00-17:00', '14:00-17:00', '不促销，恢复日常价', '—'],
]:
    ws2.append([a, b, c, d, e])
autowidth(ws2, [8, 16, 34, 26, 20]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('冲突分级定义')
ws3.append(['级别', '定义', '冲突类型', '处置口径']); style_header(ws3, 1, 4)
for a, b, c, d in [
 ['阻断级', '违反价格红线/配置唯一性/生效边界/库存可支撑性，不得生效', '伪促销、重复配置、生效日期越界、门店日历冲突、毛利红线击穿、库存超卖', '锁定前修正或剔除，修正后复核通过方可进入生效价格表'],
 ['复核级', '不违反硬红线但偏离标准口径或形态异常', '跨时段价格倒挂、异常跳变、叠加标记偏离、分摊比例偏离', '默认按最小改动修正；业务确需保留的提交品类经理审批豁免，锁定前未签批自动按修正口径执行'],
]:
    ws3.append([a, b, c, d])
autowidth(ws3, [10, 40, 52, 52]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件01_时段特价闪购配置规则.xlsx')); print('att01 done')

# ============================================================
# 附件02 时段价格配置单（48行）+ SKU主数据
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '时段价格配置单'
write_title(ws, '棉朵BloomBaby · 附件02 双12感恩周时段特价/闪购价配置单（48行，录入日2025-12-14，审核基准日%s）' % BASE.isoformat(), 11)
ws.append([])
hdr = ['配置行号', 'SKU编码', '商品名称', '品类', '时段', '促销价(元)', '适用门店', '生效起', '生效止', '叠加标记', '分摊比例(品牌/门店)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in CONFIG:
    ws.append([c['rid'], c['sku'], SKUS[c['sku']]['name'], SKUS[c['sku']]['cat'], c['slot'],
               c['price'], c['stores'], c['dates'][0], c['dates'][1], c['stk'], c['shr']])
autowidth(ws, [9, 10, 24, 10, 7, 10, 24, 12, 12, 34, 22]); wrap_all(ws, 4)

ws2 = wb.create_sheet('录入元数据')
ws2.append(['配置行号', '录入时间', '配置人']); style_header(ws2, 1, 3)
for c in CONFIG:
    ws2.append([c['rid'], c['et'], '促销运营-陈某'])
ws2.append([])
ws2.append(['说明', '重复配置冲突以录入时间判定保留行：同SKU同时段保留最新录入行（TPC-08/TPC-09）', ''])
autowidth(ws2, [9, 18, 16]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('SKU主数据')
ws3.append(['SKU编码', '商品名称', '品类', '成本价(元)', '日常零售价(元)', '日限卖配额(件/店/日)']); style_header(ws3, 1, 6)
for sku in sorted(SKUS):
    v = SKUS[sku]
    ws3.append([sku, v['name'], v['cat'], v['cost'], v['daily'], v['quota']])
ws3.append([])
ws3.append(['口径', '成本价为含税进价（财务2025-12-01快照）；日常零售价为非促销期标准标价；毛利红线按时段标价测算=(时段价-成本)/时段价≥5%', '', '', '', ''])
autowidth(ws3, [10, 24, 10, 12, 14, 20]); wrap_all(ws3, 2)

ws4 = wb.create_sheet('口径说明')
ws4.append(['说明项', '内容']); style_header(ws4, 1, 2)
for a, b in [
 ('配置单口径', '长表结构：一行=一个SKU×一个时段×一条价格配置；适用门店列为该行生效门店集合'),
 ('门店口径', 'S04西溪龙湖店为商场店（10:00-21:30），全店不开展闪购；规范配置中闪购行适用门店应为S01/S02/S03/S05'),
 ('时段口径', '早市08:00-11:00/午市11:00-14:00/晚市17:00-21:00/闪购21:00-22:00；未配置时段按日常价销售，平峰14:00-17:00不促销'),
 ('缺失口径', 'SKU-006未配置早市（该SKU早市不促销）；其余SKU均配置4个时段'),
]:
    ws4.append([a, b])
autowidth(ws4, [14, 110]); wrap_all(ws4, 2)
wb.save(os.path.join(ATT, '附件02_时段价格配置单.xlsx')); print('att02 done')

# ============================================================
# 附件03 库存与限卖配额表
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'SKU限卖配额'
write_title(ws, '棉朵BloomBaby · 附件03 库存与限卖配额表（活动期%s~%s共6天）' % (ACT_START.isoformat(), ACT_END.isoformat()), 6)
ws.append([])
hdr = ['SKU编码', '商品名称', '日限卖配额(件/店/日)', '活动期总配额(件/店)', '时段配比', '售罄联动口径']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for sku in sorted(SKUS):
    v = SKUS[sku]; a = ALLOC[sku]
    ws.append([sku, v['name'], v['quota'], a['total'], '早30%/午20%/晚35%/闪15%（四舍五入取整，尾差并入晚市）',
               '任一时段配额售罄→该时段剩余时间即时恢复日常价，不得沿用上一时段促销价'])
autowidth(ws, [10, 24, 18, 18, 44, 52]); wrap_all(ws, 4)

ws2 = wb.create_sheet('门店SKU期初库存')
ws2.append(['SKU编码', '门店', '门店名称', '期初可售库存(件)', '活动期总配额(件)', '库存深度判定']); style_header(ws2, 1, 6)
for sku in sorted(SKUS):
    for s in STORES:
        st = STOCK[sku][s]; qt = SKUS[sku]['quota'] * DAYS
        ws2.append([sku, s, STORE_INFO[s]['name'], st, qt, '通过' if st >= qt else '不足（超卖风险）'])
autowidth(ws2, [10, 7, 28, 16, 16, 18]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('口径说明')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('库存口径', '期初可售库存=2025-12-15 08:00库存中台快照（可售库存，不含在途与预留）'),
 ('配额口径', '日限卖配额按SKU统一配置（全部门店同一配额），单位为件/店/日；活动期总配额=日配额×6天'),
 ('时段拆分', '时段配额=日配额×配比（早30%/午20%/晚35%/闪15%）四舍五入取整，尾差并入晚市；例：日配额8→早2/午2/晚3/闪1'),
 ('不折算口径', '时段配额为件数上限，不随门店时段执行时长折算（S04早市缩短至1小时，配额件数不变）'),
 ('校验口径', '库存深度判定=期初可售库存≥活动期总配额即通过；不足为超卖风险冲突（阻断级）'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件03_库存与限卖配额表.xlsx')); print('att03 done')

# ============================================================
# 附件04 门店营业日历与活动档期
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '门店营业日历'
write_title(ws, '棉朵BloomBaby · 附件04 门店营业日历与活动档期（5家门店，活动期%s~%s）' % (ACT_START.isoformat(), ACT_END.isoformat()), 7)
ws.append([])
hdr = ['门店', '门店名称', '营业时间', '早市执行时段', '午市执行时段', '晚市执行时段', '闪购执行时段']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in STORES:
    v = STORE_INFO[s]
    ws.append([s, v['name'], v['hours'], v['em'], v['nm'], v['ev'], v['fl']])
autowidth(ws, [7, 30, 14, 18, 16, 16, 22]); wrap_all(ws, 4)

ws2 = wb.create_sheet('活动日历')
ws2.append(['日期', '星期', '档期节点', '执行说明']); style_header(ws2, 1, 4)
wd = ['周一', '周二', '周三', '周四', '周五', '周六', '周日']
cal = [
 (dt.date(2025, 12, 14), '配置录入日', '促销运营录入48行配置单'),
 (BASE, '配置审核基准日', '20:00配置锁定；审核报告须于锁定前产出'),
]
d = ACT_START
while d <= ACT_END:
    cal.append((d, '活动日', '07:30价签收银下发；08:00早市生效；整点切换；22:00恢复日常价'))
    d += dt.timedelta(days=1)
for date_, node, desc in cal:
    ws2.append([date_.isoformat(), wd[date_.weekday()], node, desc])
autowidth(ws2, [12, 8, 18, 80]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('生效时序参数')
ws3.append(['参数', '取值', '说明']); style_header(ws3, 1, 3)
for a, b, c in [
 ('配置锁定时刻', '2025-12-15 20:00', '活动开始前一日20:00（T-1 20:00），锁定后配置只读'),
 ('价签收银下发', '每日07:30', '门店价签与收银POS参数下发'),
 ('时段切换', '整点自动切换', '08:00早市/11:00午市/17:00晚市/21:00闪购；价签提前5分钟翻牌'),
 ('早市最短执行时长', '1小时', 'S04早市10:00-11:00=1小时，满足下限予以保留'),
 ('闪购最短执行时长', '45分钟', 'S04闪购可执行时长30分钟<45分钟→S04全店不开展闪购'),
 ('售罄联动', '实时', '时段配额售罄即时恢复日常价；不结转、不沿用上时段价'),
 ('活动收尾', '2025-12-21 22:00', '全部SKU恢复日常价（S04为21:30闭店）'),
]:
    ws3.append([a, b, c])
autowidth(ws3, [18, 20, 80]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件04_门店营业日历与活动档期.xlsx')); print('att04 done')

# ============================================================
# 附件05 叠加与分摊口径表
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '叠加规则矩阵'
write_title(ws, '棉朵BloomBaby · 附件05 叠加规则与费用分摊口径表（TPC-07/08）', 5)
ws.append([])
hdr = ['优惠类型', '早市', '午市', '晚市', '闪购']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
 ['会员95折（会员价=时段价×0.95）', '可叠加', '可叠加', '可叠加', '不可叠加'],
 ['平台满减券（满199减30）', '不可叠加', '不可叠加', '不可叠加', '不可叠加'],
 ['品类券', '不可叠加', '不可叠加', '不可叠加', '不可叠加'],
 ['店铺满减活动', '不可叠加', '不可叠加', '不可叠加', '不可叠加'],
 ['闪购价定位', '—', '—', '—', '最低价兜底，不叠加任何优惠'],
]:
    ws.append(r)
autowidth(ws, [40, 12, 12, 12, 30]); wrap_all(ws, 4)

ws2 = wb.create_sheet('分摊口径')
ws2.append(['让利类型', '计算口径', '品牌承担', '门店承担']); style_header(ws2, 1, 4)
for a, b, c, d in [
 ('基础让利（早/午/晚市）', '（日常价-时段价）×销量', '60%', '40%'),
 ('基础让利（闪购）', '（日常价-闪购价）×销量', '100%', '0%'),
 ('会员额外让利（仅早/午/晚市）', '时段价×5%×会员订单销量', '0%', '100%'),
]:
    ws2.append([a, b, c, d])
autowidth(ws2, [30, 40, 12, 12]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('测算参数')
ws3.append(['参数', '取值', '说明']); style_header(ws3, 1, 3)
for a, b, c in [
 ('财务计提口径', '限卖配额全额售罄', '按配额上限计提最大让利敞口（保守口径）'),
 ('会员订单占比', '35%', '近90天门店促销时段会员订单占比均值'),
 ('销量计量', '时段配额×6天×生效门店数', 'S04不参与闪购，闪购销量按4店计；其余时段按5店计'),
 ('毛利红线', '(时段价-成本)/时段价≥5%', '按时段标价测算，会员折让属门店自主运营成本不计入红线'),
]:
    ws3.append([a, b, c])
autowidth(ws3, [18, 30, 76]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件05_叠加与分摊口径表.xlsx')); print('att05 done')

# ============================================================
# deliverable《时段特价闪购价配置审核报告.xlsx》（7 sheets）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '配置总览'
write_title(ws, '棉朵BloomBaby · 时段特价/闪购价配置审核报告 · 配置总览（审核基准日%s · 规则依据TPC-01~10）' % BASE.isoformat(), 4)
ws.append([])
ws.append(['项目', '结果', '口径/依据', '备注']); style_header(ws, ws.max_row, 4)
for a, b, c, d in [
 ['配置对象', '12个SKU×5家门店时段特价/闪购价配置单48行（CF-01~48）', '附件02；TPC-01', '活动期2025-12-16~2025-12-21（6天）'],
 ['冲突检测', '行级命中16条，按SKU合并为10项冲突：阻断级6/复核级4', 'TPC-09检测顺序①~⑩', '阻断6=毛利击穿/重复/日期越界/门店日历/伪促销/超卖'],
 ['处置结果', '剔除3行（CF-04/CF-13/CF-37）+修正7项，生效价格表45行', '处置决定表', '修正后单调不升/非伪促销/毛利≥5%全部复核通过'],
 ['库存限卖', '12个SKU日配额4~10件/店/日，时段按30/20/35/15配比拆分；库存深度60组合校验：59通过+SKU-009@S03超卖（修正配额8→6后通过）', 'TPC-06；附件03', '时段配额售罄即时恢复日常价'],
 ['门店日历', 'S04商场店10:00-21:30：早市缩短保留、闪购不开展（30分钟<45分钟下限）', 'TPC-02；附件04', '闪购生效门店=S01/S02/S03/S05'],
 ['让利测算', '最大让利敞口%.2f元（品牌分摊%.2f/门店分摊%.2f），销量上限%d件' % (tot_exposure, tot_brand, tot_store, tot_vol), 'TPC-08；附件05', '按配额全额售罄计提，会员订单占比35%'],
 ['生效时序', '2025-12-15 20:00锁定→每日07:30下发→整点切换→2025-12-21 22:00恢复日常价', 'TPC-03/10；附件04', '价签提前5分钟翻牌'],
]:
    ws.append([a, b, c, d])
autowidth(ws, [12, 62, 30, 52]); wrap_all(ws, 4)

ws = wb.create_sheet('冲突检测明细')
write_title(ws, '报告 · 冲突检测明细（按TPC-09顺序①~⑩逐行检测，行级命中16条）', 6)
ws.append([])
hdr = ['检测序', '冲突类型', '级别', '命中对象', '判定依据', '规则']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
ORDER = {'伪促销': '①', '重复配置': '②', '生效日期越界': '③', '门店日历冲突': '④', '跨时段价格倒挂': '⑤',
         '异常跳变': '⑥', '毛利红线击穿': '⑦', '库存超卖风险': '⑧', '叠加规则冲突': '⑨', '分摊比例偏离': '⑩'}
for x in sorted(conflicts, key=lambda z: (ORDER[z['ctype']], z['target'])):
    ws.append([ORDER[x['ctype']], x['ctype'], x['level'], x['target'], x['detail'], x['rule']])
ws.append([])
ws.append(['汇总', '行级命中16条；按（类型×SKU）合并为10项处置对象：阻断级6项/复核级4项', '', '', 'SKU-008分摊偏离4行合并为CFL-06；SKU-011日期越界4行合并为CFL-09', ''])
autowidth(ws, [7, 16, 9, 24, 80, 8]); wrap_all(ws, 4)

ws = wb.create_sheet('冲突处置决定')
write_title(ws, '报告 · 冲突处置决定（10项：阻断级6须修正后生效，复核级4修正或豁免）', 6)
ws.append([])
hdr = ['处置编号', '冲突类型', '级别', '对象', '规则', '处置动作']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for dp in DISPOSITION:
    ws.append([dp['cid'], dp['ctype'], dp['level'], dp['target'], dp['rule'], dp['action']])
autowidth(ws, [9, 16, 9, 26, 8, 92]); wrap_all(ws, 4)

ws = wb.create_sheet('生效价格表')
write_title(ws, '报告 · 生效价格表（修正后45行，锁定后下发收银与价签）', 11)
ws.append([])
hdr = ['原配置行号', 'SKU编码', '商品名称', '品类', '时段', '生效价(元)', '适用门店', '生效起', '生效止', '叠加标记', '分摊比例(品牌/门店)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for e in EFFECTIVE:
    ws.append([e['rid'], e['sku'], SKUS[e['sku']]['name'], SKUS[e['sku']]['cat'], e['slot'],
               e['price'], e['stores'], e['dates'][0], e['dates'][1], e['stk'], e['shr']])
autowidth(ws, [10, 10, 24, 10, 7, 10, 24, 12, 12, 20, 22]); wrap_all(ws, 4)

ws = wb.create_sheet('库存限卖联动')
write_title(ws, '报告 · 库存限卖联动（日配额→时段配额拆分+库存深度校验）', 8)
ws.append([])
hdr = ['SKU编码', '商品名称', '日配额(件/店/日)', '早市配额', '午市配额', '晚市配额', '闪购配额', '活动期总配额(件/店)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for sku in sorted(SKUS):
    a = ALLOC[sku]
    ws.append([sku, SKUS[sku]['name'], a['q'], a['slots']['早市'], a['slots']['午市'], a['slots']['晚市'], a['slots']['闪购'], a['total']])
ws.append([])
ws.append(['例外修正', 'SKU-009@S03：日配额8→6件/日（期初库存40÷6天取整），时段配额早2/午1/晚2/闪1，活动期总配额36≤库存40；其余4店维持8件/日', '', '', '', '', '', ''])
ws.append(['校验结果', '修正后60个SKU×门店组合库存深度全部通过（期初可售库存≥活动期总配额）；SKU-010@S04库存24=总配额24为边界通过', '', '', '', '', '', ''])
ws.append(['售罄联动', '任一时段配额售罄→该时段剩余时间即时恢复日常价，不得沿用上时段促销价；闪购不结转售罄配额；下一时段整点按配置价生效', '', '', '', '', '', ''])
autowidth(ws, [10, 24, 16, 10, 10, 10, 10, 18]); wrap_all(ws, 4)

ws = wb.create_sheet('让利与分摊测算')
write_title(ws, '报告 · 让利与分摊测算（按限卖配额全额售罄计提最大敞口；会员订单占比35%）', 9)
ws.append([])
hdr = ['配置行号', 'SKU编码', '时段', '生效价(元)', '测算销量(件)', '基础让利(元)', '会员额外让利(元)', '品牌分摊(元)', '门店分摊(元)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in fin_rows:
    ws.append([r['rid'], r['sku'], r['slot'], r['price'], r['vol'], r['B'], round(r['M'], 2), r['brand'], r['store']])
ws.append([])
ws.append(['合计', '', '', '', tot_vol, tot_B, tot_M, tot_brand, tot_store])
ws.append([])
ws.append(['口径', '基础让利=(日常价-时段价)×销量：早/午/晚品牌60%%/门店40%%，闪购品牌100%%；会员额外让利=时段价×5%%×销量×35%%（仅早/午/晚）门店100%%；总敞口=品牌+门店=%.2f元' % tot_exposure, '', '', '', '', '', '', ''])
autowidth(ws, [10, 10, 7, 11, 13, 13, 15, 13, 13]); wrap_all(ws, 4)

ws = wb.create_sheet('生效时序与复核')
write_title(ws, '报告 · 生效时序表+复核闭环清单（8项）+口径说明', 4)
ws.append([])
ws.append(['时刻', '动作', '依据', '责任方']); style_header(ws, ws.max_row, 4)
for a, b, c, d in [
 ['2025-12-15 20:00', '配置锁定（T-1 20:00），锁定后只读', 'TPC-03', '促销运营'],
 ['每日07:30', '门店价签与收银POS参数下发', 'TPC-03', '门店运营+收银中台'],
 ['每日08:00/11:00/17:00/21:00', '早市/午市/晚市/闪购整点切换，价签提前5分钟翻牌', 'TPC-10', '收银中台'],
 ['每日14:00', '午市结束，平峰恢复日常价', 'TPC-01', '收银中台'],
 ['每日22:00（S04为21:30）', '闪购结束恢复日常价', 'TPC-10', '收银中台'],
 ['实时', '时段配额售罄→即时恢复日常价并记录售罄时刻', 'TPC-06/10', '库存中台+收银中台'],
 ['2025-12-21 22:00', '活动结束，全部SKU恢复日常价', 'TPC-10', '收银中台'],
]:
    ws.append([a, b, c, d])
ws.append([])
ws.append(['序号', '复核/闭环项', '依据', '时限']); style_header(ws, ws.max_row, 4)
for a in [
 ('1', 'SKU-001闪购剔除（CF-04）并在收银系统核对奶粉品类无闪购价', 'TPC-05', '2025-12-15 18:00前'),
 ('2', 'SKU-004重复行删除（删CF-13留CF-14），收银核对早市唯一生效价92.00元', 'TPC-08', '2025-12-15 18:00前'),
 ('3', 'SKU-010早市剔除（CF-37）、SKU-011生效期修正为12-16~12-21', 'TPC-03/05', '2025-12-15 18:00前'),
 ('4', 'SKU-012闪购剔除S04（CF-48修正为4店），复核S04全店闪购关闭参数', 'TPC-02', '2025-12-15 18:00前'),
 ('5', 'SKU-009@S03日配额下调至6件/日并同步库存中台限卖参数', 'TPC-06', '2025-12-15 18:00前'),
 ('6', 'SKU-007异常跳变豁免审批（品类经理签批）；未签批自动修正闪购价37.40元', 'TPC-05/09', '2025-12-15 19:00前'),
 ('7', '配置锁定+次日07:30价签收银下发复核，抽样3店核对45行生效价', 'TPC-03', '2025-12-15 20:00 / 2025-12-16 08:30'),
 ('8', '活动期每日售罄联动监控+12-21 22:00恢复日常价复核', 'TPC-06/10', '2025-12-16~2025-12-21每日'),
]:
    ws.append(list(a))
ws.append([])
ws.append(['说明项', '内容', '', '']); style_header(ws, ws.max_row, 4)
for a, b in [
 ('冲突口径', '行级命中16条，按（类型×SKU）合并为10项：阻断级6/复核级4；检测顺序TPC-09①~⑩'),
 ('价格口径', '生效价格表45行（剔除3行+修正7项）；修正后逐SKU复核：单调不升/低于日常价/毛利率≥5%全部通过'),
 ('配额口径', '日配额按30/20/35/15配比拆分时段，四舍五入取整、尾差并入晚市；配额为件数上限不随门店时段时长折算'),
 ('分摊口径', '基础让利早午晚品牌60%%/门店40%%、闪购品牌100%%；会员额外让利门店100%%；总敞口%.2f元' % tot_exposure),
 ('数据来源', '全部结论可由附件01~05按TPC-01~10独立复算'),
]:
    ws.append([a, b, '', ''])
autowidth(ws, [30, 66, 12, 30]); wrap_all(ws, 4)
wb.save(os.path.join(DEL, '时段特价闪购价配置审核报告.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    base_date=BASE.isoformat(), act_start=ACT_START.isoformat(), act_end=ACT_END.isoformat(), days=DAYS,
    sku_n=len(SKUS), stores=STORES, flash_stores=FLASH_S,
    config_rows=len(CONFIG), effective_rows=len(EFFECTIVE), dropped_rows=sorted(DROP_ROWS),
    conflict=dict(row_hits=len(conflicts), merged_items=len(DISPOSITION),
                  row_blocking=n_blk, row_review=n_rev,
                  blocking_items=n_blk_items, review_items=n_rev_items,
                  by_type={k: sum(1 for x in conflicts if x['ctype'] == k) for k in ORDER}),
    merged_conflicts=[dict(cid=d['cid'], ctype=d['ctype'], level=d['level'], target=d['target']) for d in DISPOSITION],
    key_corrections=dict(
        sku001_flash_removed=True, sku003_noon_price=89.00, sku004_em_kept=92.00,
        sku009_s03_quota=6, sku010_em_removed=True, sku011_dates='2025-12-16~2025-12-21',
        sku012_flash_stores=FLASH_S, sku007_flash_fallback_price=37.40),
    quota_alloc={sku: ALLOC[sku]['slots'] for sku in sorted(ALLOC)},
    quota_alloc_s03_sku009=ALLOC['SKU-009']['slots_s03'],
    stock_check=dict(combinations=len(SKUS) * len(STORES), fail_before=['SKU-009@S03'], fail_after=[]),
    finance=dict(total_volume=tot_vol, base_discount=tot_B, member_extra=tot_M,
                 exposure=tot_exposure, brand=tot_brand, store=tot_store,
                 by_slot={s: dict(vol=slot_sum[s]['vol'], total=round(slot_sum[s]['total'], 2)) for s in slot_sum}),
    member_share=MEMBER_SHARE,
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
