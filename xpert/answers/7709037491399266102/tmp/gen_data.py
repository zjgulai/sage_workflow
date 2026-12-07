#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037491399266102 核验门店促销商品（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby「棉朵之家」双旦育儿囤货节促销商品池准入核验（任务编号RT-POOL-2026-012）
#   规模：36个候选SKU、6家门店；每个SKU进入5家门店；每店30个SKU=180个SKU×门店候选单元
#   四项核验：参促资格（类目白名单/资质）+库存深度阈值+陈列位分配+价签-系统价一致性
#   结论分层：准入 / 整改后准入 / 剔除；硬失败优先于可整改问题
# 自包含：商品、库存、陈列与价格证据全部内联生成；样式复用 tmp/package_template/xlsx_common.py
import json, os, sys, math, datetime as dt
from collections import Counter
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

# ================= 时间锚点与活动常量 =================
TASK_NO = 'RT-POOL-2026-012'
CAMPAIGN_ID = 'PR-NY-2026-12'
CAMPAIGN_NAME = '双旦育儿囤货节'
CHECK_TIME = '2026-12-15 18:00'
FIX_DEADLINE = dt.datetime(2026, 12, 17, 18, 0)
REPLACE_DEADLINE = '2026-12-17 12:00'
PROMO_START = dt.datetime(2026, 12, 18, 9, 0)
PROMO_END = dt.datetime(2026, 12, 31, 22, 0)
PROMO_END_DATE = PROMO_END.date()
SNAPSHOT_TIME = '2026-12-15 17:30'
PRICE_SCAN_TIME = '2026-12-15 16:00~17:20'
EPS = 1e-9

# ================= 门店主数据 =================
STORES = [
    dict(code='MD-201', short='北京朝阳店', full='棉朵之家·北京朝阳大悦城店', city='北京', size='旗舰店', mgr='沈知远', pass_th=1.25, floor_th=1.00),
    dict(code='MD-202', short='深圳宝安店', full='棉朵之家·深圳宝安壹方城店', city='深圳', size='旗舰店', mgr='许清梧', pass_th=1.25, floor_th=1.00),
    dict(code='MD-203', short='广州天河店', full='棉朵之家·广州天河正佳广场店', city='广州', size='标准店', mgr='梁可盈', pass_th=1.15, floor_th=0.95),
    dict(code='MD-204', short='苏州中心店', full='棉朵之家·苏州中心商场店', city='苏州', size='标准店', mgr='唐敬亭', pass_th=1.15, floor_th=0.95),
    dict(code='MD-205', short='武汉武昌店', full='棉朵之家·武汉武昌梦时代店', city='武汉', size='标准店', mgr='程望舒', pass_th=1.15, floor_th=0.95),
    dict(code='MD-206', short='重庆江北店', full='棉朵之家·重庆江北观音桥店', city='重庆', size='标准店', mgr='韩景行', pass_th=1.15, floor_th=0.95),
]
S_ORDER = [s['code'] for s in STORES]
SP = {s['code']: s for s in STORES}

# ================= 商品主数据 =================
CATS = ['纸尿裤', '婴童洗护', '喂养用品', '婴童棉品', '孕产护理', '玩具早教', '婴幼儿奶粉', '婴幼儿辅食', '出行安全']
WHITELIST = {'纸尿裤', '婴童洗护', '喂养用品', '婴童棉品', '孕产护理', '玩具早教'}
CAT_ORDER = {c: i for i, c in enumerate(CATS)}


def sku(code, name, cat, brand, supplier, base_price, promo_price, cost, qual_no,
        qual_exp=dt.date(2027, 6, 30), auth_exp=dt.date(2027, 3, 31), hold='否', hold_reason=''):
    return dict(code=code, name=name, cat=cat, brand=brand, supplier=supplier,
                base_price=base_price, promo_price=promo_price, cost=cost,
                qual_no=qual_no, qual_exp=qual_exp, auth_exp=auth_exp,
                hold=hold, hold_reason=hold_reason)


SKUS = [
    sku('SKU-301', '棉柔云感纸尿裤NB68片', '纸尿裤', '棉朵自有', '杭州棉朵供应链', 139.0, 119.0, 83.0, 'QS-NP-260301'),
    sku('SKU-302', '棉柔云感纸尿裤S64片', '纸尿裤', '棉朵自有', '杭州棉朵供应链', 139.0, 119.0, 83.0, 'QS-NP-260302'),
    sku('SKU-303', '棉柔云感纸尿裤M58片', '纸尿裤', '棉朵自有', '杭州棉朵供应链', 139.0, 118.0, 82.0, 'QS-NP-260303'),
    sku('SKU-304', '舒眠拉拉裤L48片', '纸尿裤', '棉朵自有', '杭州棉朵供应链', 149.0, 126.0, 88.0, 'QS-NP-260304'),
    sku('SKU-305', '舒眠拉拉裤XL42片', '纸尿裤', '棉朵自有', '杭州棉朵供应链', 149.0, 126.0, 88.0, 'QS-NP-260305'),
    sku('SKU-306', '夜用拉拉裤XXL36片', '纸尿裤', '棉朵自有', '杭州棉朵供应链', 159.0, 135.0, 94.0, 'QS-NP-260306'),
    sku('SKU-307', '敏感肌纸尿裤M54片', '纸尿裤', '棉朵自有', '杭州棉朵供应链', 169.0, 145.0, 102.0, 'QS-NP-260307'),
    sku('SKU-308', '量贩装拉拉裤L96片', '纸尿裤', '棉朵自有', '杭州棉朵供应链', 259.0, 219.0, 154.0, 'QS-NP-260308'),
    sku('SKU-311', '婴儿氨基酸洗发沐浴露300ml', '婴童洗护', '朵护', '广州朵护生物科技', 79.0, 65.0, 38.0, 'QS-WS-260311'),
    sku('SKU-312', '婴儿倍润面霜50g', '婴童洗护', '朵护', '广州朵护生物科技', 89.0, 72.0, 42.0, 'QS-WS-260312'),
    sku('SKU-313', '婴儿护臀膏60g', '婴童洗护', '朵护', '广州朵护生物科技', 69.0, 56.0, 31.0, 'QS-WS-260313'),
    sku('SKU-314', '婴童防晒霜SPF30 50ml', '婴童洗护', '朵护', '广州朵护生物科技', 99.0, 79.0, 47.0, 'QS-WS-260314', qual_exp=dt.date(2026, 12, 20)),
    sku('SKU-315', '婴儿洗衣液1L装', '婴童洗护', '朵护', '广州朵护生物科技', 59.0, 47.0, 27.0, 'QS-WS-260315'),
    sku('SKU-316', '婴儿手口湿巾80抽×3包', '婴童洗护', '棉朵自有', '杭州棉朵供应链', 49.0, 39.0, 22.0, 'QS-WS-260316'),
    sku('SKU-317', '婴儿桃叶精华爽身露200ml', '婴童洗护', '朵护', '广州朵护生物科技', 69.0, 55.0, 32.0, 'QS-WS-260317'),
    sku('SKU-321', 'PPSU宽口奶瓶240ml', '喂养用品', '贝哺', '宁波贝哺用品', 129.0, 105.0, 66.0, 'QS-FD-260321'),
    sku('SKU-322', '硅胶辅食碗勺套装', '喂养用品', '贝哺', '宁波贝哺用品', 89.0, 72.0, 40.0, 'QS-FD-260322'),
    sku('SKU-323', '保温吸管杯300ml', '喂养用品', '贝哺', '宁波贝哺用品', 119.0, 96.0, 58.0, 'QS-FD-260323'),
    sku('SKU-324', '智能恒温调奶器', '喂养用品', '贝哺', '宁波贝哺用品', 299.0, 249.0, 165.0, 'QS-FD-260324', auth_exp=dt.date(2026, 12, 10)),
    sku('SKU-325', '奶粉分装盒四层', '喂养用品', '贝哺', '宁波贝哺用品', 49.0, 39.0, 21.0, 'QS-FD-260325'),
    sku('SKU-326', '宽口奶瓶替换奶嘴2只装', '喂养用品', '贝哺', '宁波贝哺用品', 59.0, 47.0, 25.0, 'QS-FD-260326'),
    sku('SKU-331', '婴儿A类纯棉连体衣59码', '婴童棉品', '棉朵自有', '湖州棉朵服饰', 129.0, 105.0, 62.0, 'QS-TX-260331'),
    sku('SKU-332', '婴儿A类纯棉连体衣66码', '婴童棉品', '棉朵自有', '湖州棉朵服饰', 129.0, 105.0, 62.0, 'QS-TX-260332'),
    sku('SKU-333', '婴儿纱布浴巾六层', '婴童棉品', '棉朵自有', '湖州棉朵服饰', 99.0, 79.0, 45.0, 'QS-TX-260333'),
    sku('SKU-334', '婴儿四季抱被90×90cm', '婴童棉品', '棉朵自有', '湖州棉朵服饰', 159.0, 129.0, 76.0, 'QS-TX-260334'),
    sku('SKU-335', '婴儿外出防风披风', '婴童棉品', '棉朵自有', '湖州棉朵服饰', 189.0, 155.0, 92.0, 'QS-TX-260335'),
    sku('SKU-341', '孕产妇待产包18件套', '孕产护理', '朵妈', '上海朵妈护理用品', 299.0, 249.0, 151.0, 'QS-MT-260341'),
    sku('SKU-342', '产褥期护理垫20片', '孕产护理', '朵妈', '上海朵妈护理用品', 89.0, 72.0, 41.0, 'QS-MT-260342'),
    sku('SKU-343', '孕妇侧睡枕', '孕产护理', '朵妈', '上海朵妈护理用品', 199.0, 165.0, 96.0, 'QS-MT-260343', auth_exp=dt.date(2026, 12, 31)),
    sku('SKU-344', '母乳储存袋120ml×60片', '孕产护理', '朵妈', '上海朵妈护理用品', 69.0, 55.0, 29.0, 'QS-MT-260344'),
    sku('SKU-351', '布书牙胶礼盒', '玩具早教', '启芽', '苏州启芽文教用品', 119.0, 96.0, 55.0, 'QS-TY-260351'),
    sku('SKU-352', '声光安抚海马', '玩具早教', '启芽', '苏州启芽文教用品', 159.0, 129.0, 74.0, 'QS-TY-260352', hold='是', hold_reason='批次TY-2511噪声投诉复检中，质量冻结'),
    sku('SKU-353', '叠叠乐感官球6件套', '玩具早教', '启芽', '苏州启芽文教用品', 99.0, 79.0, 43.0, 'QS-TY-260353'),
    sku('SKU-361', '婴幼儿配方奶粉2段800g', '婴幼儿奶粉', '星乳', '星乳乳业华东分公司', 368.0, 329.0, 245.0, 'QS-MK-260361'),
    sku('SKU-362', '婴儿果蔬泥组合6袋', '婴幼儿辅食', '星乳', '星乳乳业华东分公司', 89.0, 72.0, 39.0, 'QS-MK-260362'),
    sku('SKU-371', '儿童安全座椅0-4岁', '出行安全', '安途', '安途儿童出行科技', 1299.0, 1099.0, 760.0, 'QS-TR-260371'),
]
SKU_ORDER = [s['code'] for s in SKUS]
SKUP = {s['code']: s for s in SKUS}
assert len(SKUS) == 36
assert len([s for s in SKUS if s['cat'] in WHITELIST]) == 33

# 每个SKU按确定规则缺席1家门店，因此每店恰好30个候选SKU。
def participates(sku_code, store_code):
    return S_ORDER.index(store_code) != SKU_ORDER.index(sku_code) % len(S_ORDER)

# ================= 候选池与销量预测 =================
CAT_BASE_FORECAST = {
    '纸尿裤': 108, '婴童洗护': 72, '喂养用品': 58, '婴童棉品': 62,
    '孕产护理': 42, '玩具早教': 34, '婴幼儿奶粉': 68, '婴幼儿辅食': 52, '出行安全': 16,
}
CANDIDATES = []
for si, store in enumerate(STORES):
    mult = 1.25 if store['size'] == '旗舰店' else 1.0
    for ki, sku_code in enumerate(SKU_ORDER):
        if not participates(sku_code, store['code']):
            continue
        prod = SKUP[sku_code]
        variation = ((ki % 5) - 2) * 4 + (si - 2) * 2
        forecast = max(12, int(round((CAT_BASE_FORECAST[prod['cat']] + variation) * mult)))
        role = ['引流品', '主力品', '连带品', '利润品'][(ki + si) % 4]
        CANDIDATES.append(dict(store=store['code'], sku=sku_code, forecast=forecast, role=role,
                               buyer=['唐岚', '周其', '谢云起', '汪澈'][(ki + si) % 4]))
assert len(CANDIDATES) == 180, len(CANDIDATES)
assert Counter(r['store'] for r in CANDIDATES) == {s: 30 for s in S_ORDER}
KEYS = {(r['store'], r['sku']) for r in CANDIDATES}
FC = {(r['store'], r['sku']): r['forecast'] for r in CANDIDATES}
ROLE = {(r['store'], r['sku']): r['role'] for r in CANDIDATES}

# ================= 库存快照生成 =================
# INV_PLAN kind: ok / rectify / hard；ratio为目标当前库存深度，support描述补货证据。
INV_PLAN = {
    ('MD-202', 'SKU-301'): dict(kind='rectify', ratio=1.10, support='enough', note='华东中心仓补货已锁单'),
    ('MD-201', 'SKU-304'): dict(kind='rectify', ratio=1.08, support='enough', note='供应商直送已预约'),
    ('MD-204', 'SKU-311'): dict(kind='rectify', ratio=1.03, support='enough', note='区域仓调拨在途'),
    ('MD-201', 'SKU-321'): dict(kind='rectify', ratio=1.12, support='enough', note='品牌方补货已锁单'),
    ('MD-205', 'SKU-331'): dict(kind='rectify', ratio=1.05, support='enough', note='武汉仓补货在途'),
    ('MD-202', 'SKU-341'): dict(kind='rectify', ratio=1.12, support='enough', note='华南中心仓补货已锁单'),
    ('MD-206', 'SKU-312'): dict(kind='rectify', ratio=1.05, support='enough', note='成渝仓调拨在途'),
    ('MD-203', 'SKU-322'): dict(kind='rectify', ratio=1.08, support='enough', note='华南仓补货在途'),
    ('MD-203', 'SKU-302'): dict(kind='hard', ratio=0.88, support='none', note='中心仓无可用库存'),
    ('MD-204', 'SKU-305'): dict(kind='hard', ratio=0.84, support='none', note='供应商排产晚于活动开始'),
    ('MD-205', 'SKU-323'): dict(kind='hard', ratio=0.90, support='none', note='门店间调拨未确认'),
    ('MD-206', 'SKU-332'): dict(kind='hard', ratio=0.87, support='none', note='尺码断码且中心仓无货'),
    ('MD-201', 'SKU-333'): dict(kind='hard', ratio=0.96, support='none', note='旗舰店整改下限1.00未达且无补货'),
    ('MD-202', 'SKU-342'): dict(kind='hard', ratio=0.91, support='none', note='护理垫批次在途失败'),
    ('MD-203', 'SKU-313'): dict(kind='hard', ratio=1.05, support='none', note='处于整改带但无确认补货'),
    ('MD-204', 'SKU-315'): dict(kind='hard', ratio=1.06, support='late', note='补货预计活动开始后到店'),
    ('MD-205', 'SKU-316'): dict(kind='hard', ratio=1.04, support='insufficient', note='在途数量不足以补到阈值'),
}
for key in INV_PLAN:
    assert key in KEYS, f'库存注入不在候选池: {key}'

INVENTORY = {}
for row in CANDIDATES:
    key = (row['store'], row['sku'])
    prod = SKUP[row['sku']]
    st = SP[row['store']]
    ki = SKU_ORDER.index(row['sku'])
    si = S_ORDER.index(row['store'])
    forecast = row['forecast']
    plan = INV_PLAN.get(key)
    if plan:
        avail = max(1, int(math.floor(forecast * plan['ratio'])))
    else:
        base_depth = st['pass_th'] + 0.12 + ((ki + si) % 3) * 0.04
        avail = int(math.ceil(forecast * base_depth))
    required = max(1, int(math.ceil(forecast * st['pass_th'])) - avail)
    intransit = 0
    eta = ''
    rstatus = '无确认补货'
    if plan and plan['support'] == 'enough':
        intransit = required + 4
        eta = '2026-12-17 12:00'
        rstatus = '已锁单在途'
    elif plan and plan['support'] == 'late':
        intransit = required + 6
        eta = '2026-12-18 10:00'
        rstatus = '在途但晚于整改截止'
    elif plan and plan['support'] == 'insufficient':
        intransit = max(0, required - 4)
        eta = '2026-12-17 12:00'
        rstatus = '已锁单但数量不足'
    locked = 2 + ((ki + si) % 3)
    blocked = 0
    if prod['hold'] == '是':
        blocked = max(3, int(round(forecast * 0.15)))
    on_hand = avail + locked + blocked
    INVENTORY[key] = dict(store=row['store'], sku=row['sku'], on_hand=on_hand, locked=locked,
                          blocked=blocked, available=avail, forecast=forecast,
                          depth=avail / forecast, intransit=intransit, eta=eta,
                          replenish_status=rstatus, required=required,
                          note=(plan['note'] if plan else '常规备货'))

# ================= 陈列位资源与分配计划 =================
# 每店32个物理位置；初始分配只使用除C-06/B-08外的30个位置，两个保留位用于注入品类错配样本。
SLOTS = []
for prefix, count, zname in [('A', 8, '主通道端架'), ('B', 8, '中岛堆头'), ('C', 6, '收银连带位'), ('D', 10, '主题专区货架')]:
    for i in range(1, count + 1):
        SLOTS.append(dict(slot=f'{prefix}-{i:02d}', type=prefix, zone=zname))
SLOT_BY_ID = {s['slot']: s for s in SLOTS}
RESERVED_SLOTS = {'C-06', 'B-08'}


def compatible(cat, slot_type):
    if slot_type in ('A', 'D'):
        return True
    if slot_type == 'B':
        return cat in {'纸尿裤', '喂养用品', '婴童棉品', '孕产护理', '婴幼儿奶粉', '出行安全'}
    if slot_type == 'C':
        return cat in {'婴童洗护', '喂养用品', '玩具早教', '婴幼儿辅食'}
    return False

PREF = {
    '纸尿裤': ['B', 'A', 'D', 'C'],
    '婴童洗护': ['C', 'A', 'D', 'B'],
    '喂养用品': ['B', 'C', 'A', 'D'],
    '婴童棉品': ['B', 'D', 'A', 'C'],
    '孕产护理': ['B', 'D', 'A', 'C'],
    '玩具早教': ['C', 'A', 'D', 'B'],
    '婴幼儿奶粉': ['B', 'D', 'A', 'C'],
    '婴幼儿辅食': ['C', 'D', 'A', 'B'],
    '出行安全': ['B', 'D', 'A', 'C'],
}

DISPLAY = {}
for store in S_ORDER:
    rows = [r for r in CANDIDATES if r['store'] == store]
    rows.sort(key=lambda r: (CAT_ORDER[SKUP[r['sku']]['cat']], r['sku']))
    free = [s for s in SLOTS if s['slot'] not in RESERVED_SLOTS]
    used = set()
    for r in rows:
        prod = SKUP[r['sku']]
        chosen = None
        for typ in PREF[prod['cat']]:
            cand = [s for s in free if s['type'] == typ and s['slot'] not in used and compatible(prod['cat'], typ)]
            if cand:
                chosen = cand[0]
                break
        assert chosen is not None, f'{store} {r["sku"]} 无可分配陈列位'
        used.add(chosen['slot'])
        DISPLAY[(store, r['sku'])] = dict(store=store, sku=r['sku'], slot=chosen['slot'], slot_type=chosen['type'],
                                          zone=chosen['zone'], planner='陈列计划系统自动编排', note='按品类兼容矩阵分配')

DISPLAY_UNASSIGNED = [
    ('MD-201', 'SKU-316'), ('MD-203', 'SKU-334'), ('MD-204', 'SKU-344'), ('MD-205', 'SKU-306'),
    ('MD-206', 'SKU-317'), ('MD-202', 'SKU-307'), ('MD-202', 'SKU-351'), ('MD-203', 'SKU-343'),
]
# 品类错配目标位：纸尿裤/棉品/孕产放在收银连带C位；洗护/玩具放在中岛堆头B位。
DISPLAY_INCOMPATIBLE = {
    ('MD-204', 'SKU-301'): 'C-06',
    ('MD-203', 'SKU-351'): 'B-08',
    ('MD-205', 'SKU-341'): 'C-06',
    ('MD-205', 'SKU-311'): 'B-08',
    ('MD-201', 'SKU-332'): 'C-06',
    ('MD-206', 'SKU-353'): 'B-08',
    ('MD-203', 'SKU-342'): 'C-06',
}
DISPLAY_DUPLICATE = [
    (('MD-201', 'SKU-302'), ('MD-201', 'SKU-303')),
    (('MD-203', 'SKU-307'), ('MD-203', 'SKU-308')),
    (('MD-205', 'SKU-326'), ('MD-205', 'SKU-325')),
]
for key in DISPLAY_UNASSIGNED:
    assert key in KEYS and key not in DISPLAY_INCOMPATIBLE, f'陈列未分配注入冲突: {key}'
for key in DISPLAY_INCOMPATIBLE:
    assert key in KEYS and key not in DISPLAY_UNASSIGNED, f'陈列错配注入冲突: {key}'
for a, b in DISPLAY_DUPLICATE:
    assert a in KEYS and b in KEYS
    assert a not in DISPLAY_UNASSIGNED and a not in DISPLAY_INCOMPATIBLE
    assert b not in DISPLAY_UNASSIGNED and b not in DISPLAY_INCOMPATIBLE

for key in DISPLAY_UNASSIGNED:
    DISPLAY[key]['slot'] = ''
    DISPLAY[key]['slot_type'] = ''
    DISPLAY[key]['zone'] = ''
    DISPLAY[key]['note'] = '门店回传版未分配陈列位'
for key, target_slot in DISPLAY_INCOMPATIBLE.items():
    slot = SLOT_BY_ID[target_slot]
    DISPLAY[key]['slot'] = target_slot
    DISPLAY[key]['slot_type'] = slot['type']
    DISPLAY[key]['zone'] = slot['zone']
    DISPLAY[key]['note'] = '人工调整后出现品类错配'
for offender, victim in DISPLAY_DUPLICATE:
    victim_slot = DISPLAY[victim]['slot']
    slot = SLOT_BY_ID[victim_slot]
    DISPLAY[offender]['slot'] = victim_slot
    DISPLAY[offender]['slot_type'] = slot['type']
    DISPLAY[offender]['zone'] = slot['zone']
    DISPLAY[offender]['note'] = f'人工调整占用{victim[1]}陈列位'

# ================= 价签-系统价核对证据 =================
PRICE_ISSUE = {}
# 价签价不一致8条。
for key in [('MD-201', 'SKU-305'), ('MD-202', 'SKU-306'), ('MD-203', 'SKU-307'), ('MD-204', 'SKU-308'),
            ('MD-205', 'SKU-315'), ('MD-206', 'SKU-316'), ('MD-201', 'SKU-326'), ('MD-202', 'SKU-331')]:
    PRICE_ISSUE[key] = 'tag_mismatch'
# 扫码价不一致4条。
for key in [('MD-203', 'SKU-332'), ('MD-204', 'SKU-341'), ('MD-205', 'SKU-353'), ('MD-206', 'SKU-303')]:
    PRICE_ISSUE[key] = 'scan_mismatch'
# 价签未更换3条。
for key in [('MD-201', 'SKU-313'), ('MD-202', 'SKU-323'), ('MD-203', 'SKU-333')]:
    PRICE_ISSUE[key] = 'tag_missing'
# 系统生效时间错误2条。
for key in [('MD-204', 'SKU-323'), ('MD-205', 'SKU-344')]:
    PRICE_ISSUE[key] = 'wrong_window'
# 系统促销价缺失2条。
for key in [('MD-206', 'SKU-334'), ('MD-201', 'SKU-343')]:
    PRICE_ISSUE[key] = 'system_missing'
for key in PRICE_ISSUE:
    assert key in KEYS, f'价格注入不在候选池: {key}'

PRICE = {}
for row in CANDIDATES:
    key = (row['store'], row['sku'])
    prod = SKUP[row['sku']]
    issue = PRICE_ISSUE.get(key)
    system_price = prod['promo_price']
    tag_price = prod['promo_price']
    scan_price = prod['promo_price']
    tag_status = '已更换'
    eff_start = PROMO_START.strftime('%Y-%m-%d %H:%M')
    eff_end = PROMO_END.strftime('%Y-%m-%d %H:%M')
    version = 'PRICE-NY-1215-V3'
    note = '三方一致'
    if issue == 'tag_mismatch':
        tag_price = prod['base_price']
        note = '价签仍挂日常价'
    elif issue == 'scan_mismatch':
        scan_price = round(prod['promo_price'] + 10.0, 2)
        note = 'POS扫码价未同步促销价'
    elif issue == 'tag_missing':
        tag_price = None
        tag_status = '未更换'
        note = '现场无促销价签'
    elif issue == 'wrong_window':
        eff_start = '2026-12-19 09:00'
        note = '系统生效日晚于活动开始日'
    elif issue == 'system_missing':
        system_price = None
        scan_price = prod['base_price']
        note = '系统未配置促销价'
    PRICE[key] = dict(store=row['store'], sku=row['sku'], system_price=system_price, tag_price=tag_price,
                      scan_price=scan_price, tag_status=tag_status, eff_start=eff_start, eff_end=eff_end,
                      version=version, note=note, scan_time=PRICE_SCAN_TIME)

# ================= 四项核验与结论分层 =================
def money(v):
    return '缺失' if v is None else f'¥{v:.2f}'.rstrip('0').rstrip('.')


def eval_qualification(prod):
    reasons = []
    if prod['cat'] not in WHITELIST:
        reasons.append(f"类目{prod['cat']}不在本次白名单")
    if prod['hold'] == '是':
        reasons.append(prod['hold_reason'])
    if prod['qual_exp'] < PROMO_END_DATE:
        reasons.append(f"资质效期{prod['qual_exp'].isoformat()}早于活动结束{PROMO_END_DATE.isoformat()}")
    if prod['auth_exp'] < PROMO_END_DATE:
        reasons.append(f"品牌授权效期{prod['auth_exp'].isoformat()}早于活动结束{PROMO_END_DATE.isoformat()}")
    if reasons:
        return '剔除', '；'.join(reasons)
    boundary = ''
    if prod['auth_exp'] == PROMO_END_DATE or prod['qual_exp'] == PROMO_END_DATE:
        boundary = '（效期恰覆盖活动结束日，按规则通过）'
    return '通过', f"类目在白名单；资质{prod['qual_exp'].isoformat()}与授权{prod['auth_exp'].isoformat()}覆盖活动期{boundary}"


def eval_inventory(inv):
    st = SP[inv['store']]
    depth = inv['available'] / inv['forecast']
    pass_need = math.ceil(inv['forecast'] * st['pass_th'])
    cover = inv['available'] + inv['intransit']
    eta_ok = False
    if inv['eta']:
        eta_ok = dt.datetime.strptime(inv['eta'], '%Y-%m-%d %H:%M') <= FIX_DEADLINE
    base = f"库存深度={inv['available']}/{inv['forecast']}={depth:.2f}，阈值≥{st['pass_th']:.2f}"
    if depth >= st['pass_th'] - EPS:
        return '通过', base + '，当前可用库存达标'
    if depth >= st['floor_th'] - EPS and inv['intransit'] > 0 and eta_ok and cover >= pass_need:
        return '整改', base + f"，处于整改带（下限{st['floor_th']:.2f}）；在途{inv['intransit']}件{inv['eta']}到店，合计{cover}件≥达标需求{pass_need}件，须到货复核"
    if depth < st['floor_th'] - EPS:
        reason = f"低于整改下限{st['floor_th']:.2f}"
    elif not inv['eta']:
        reason = '处于整改带但无确认补货'
    elif not eta_ok:
        reason = f"补货ETA {inv['eta']}晚于整改截止{FIX_DEADLINE.strftime('%Y-%m-%d %H:%M')}"
    else:
        reason = f"在途后合计{cover}件<达标需求{pass_need}件"
    return '剔除', base + '，' + reason


def eval_display(key):
    d = DISPLAY[key]
    prod = SKUP[d['sku']]
    if not d['slot']:
        return '整改', '未分配陈列位，须在保留位或剔除SKU释放位中重排'
    same = [k for k, v in DISPLAY.items() if v['store'] == d['store'] and v['slot'] == d['slot'] and k != key]
    if same:
        other = '、'.join(x[1] for x in same)
        return '整改', f"陈列位{d['slot']}与{other}重复占用，须一货一位重排"
    if not compatible(prod['cat'], d['slot_type']):
        return '整改', f"品类{prod['cat']}与{d['zone']}（{d['slot']}）不兼容，须调整至兼容位"
    return '通过', f"已分配{d['slot']}（{d['zone']}），一货一位且品类兼容"


def eval_price(p):
    prod = SKUP[p['sku']]
    problems = []
    if p['system_price'] is None:
        problems.append('系统促销价缺失')
    if p['tag_status'] != '已更换' or p['tag_price'] is None:
        problems.append('促销价签未更换')
    elif p['system_price'] is not None and abs(p['tag_price'] - p['system_price']) > 0.005:
        problems.append(f"价签{money(p['tag_price'])}≠系统促销价{money(p['system_price'])}")
    if p['system_price'] is not None and abs(p['scan_price'] - p['system_price']) > 0.005:
        problems.append(f"扫码{money(p['scan_price'])}≠系统促销价{money(p['system_price'])}")
    want_start = PROMO_START.strftime('%Y-%m-%d %H:%M')
    want_end = PROMO_END.strftime('%Y-%m-%d %H:%M')
    if p['eff_start'] != want_start or p['eff_end'] != want_end:
        problems.append(f"系统生效窗{p['eff_start']}~{p['eff_end']}≠活动窗{want_start}~{want_end}")
    if problems:
        return '整改', '；'.join(problems) + '，须2026-12-17 18:00前修正并复扫'
    return '通过', f"价签{money(p['tag_price'])}=系统促销价{money(p['system_price'])}=扫码价{money(p['scan_price'])}，生效窗正确"

RESULTS = []
for row in CANDIDATES:
    key = (row['store'], row['sku'])
    prod = SKUP[row['sku']]
    inv = INVENTORY[key]
    qst, qr = eval_qualification(prod)
    ist, ir = eval_inventory(inv)
    dst, dr = eval_display(key)
    pst, pr = eval_price(PRICE[key])
    hard_reasons = []
    rectify_reasons = []
    if qst == '剔除':
        hard_reasons.append('参促资格：' + qr)
    if ist == '剔除':
        hard_reasons.append('库存深度：' + ir)
    if ist == '整改':
        rectify_reasons.append('库存深度：' + ir)
    if dst == '整改':
        rectify_reasons.append('陈列位：' + dr)
    if pst == '整改':
        rectify_reasons.append('价签价格：' + pr)
    if hard_reasons:
        final = '剔除'
        action = '退出本次商品池；如需替换SKU，须2026-12-17 12:00前提名并重新核验'
    elif rectify_reasons:
        final = '整改后准入'
        action = '2026-12-17 18:00前完成整改并回传复核证据；逾期转剔除'
    else:
        final = '准入'
        action = '纳入本次促销商品池并按计划执行'
    RESULTS.append(dict(store=row['store'], sku=row['sku'], role=row['role'], forecast=row['forecast'],
                        qual_status=qst, qual_reason=qr, inv_status=ist, inv_reason=ir,
                        display_status=dst, display_reason=dr, price_status=pst, price_reason=pr,
                        final=final, hard_reason='；'.join(hard_reasons), rectify_reason='；'.join(rectify_reasons),
                        action=action))

FINAL_COUNTER = Counter(r['final'] for r in RESULTS)
assert sum(FINAL_COUNTER.values()) == 180

# ================= Excel 写入助手 =================
def wb_new():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    return wb


def add_sheet(wb, name, headers, rows, widths=None, title=None):
    ws = wb.create_sheet(name)
    write_title(ws, title or name, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    for r_i, row in enumerate(rows, 4):
        for c_i, v in enumerate(row, 1):
            ws.cell(row=r_i, column=c_i, value=v)
    if widths:
        autowidth(ws, widths)
    else:
        autowidth(ws, [14] * len(headers))
    ws.freeze_panes = 'A4'
    if rows:
        ws.auto_filter.ref = f'A3:{openpyxl.utils.get_column_letter(len(headers))}{len(rows)+3}'
    wrap_all(ws, min_row=4)
    return ws


def save_wb(wb, path):
    wb.save(path)
    print(os.path.relpath(path, ROOT), os.path.getsize(path))

# ================= 附件01：核验规则 =================
rules_rows = [
    ['V-01', '参促资格', '类目白名单', '候选SKU类目须属于纸尿裤/婴童洗护/喂养用品/婴童棉品/孕产护理/玩具早教', '剔除', '附件02商品主数据', '食品类与大件出行类不纳入本次门店即时零售囤货节'],
    ['V-02', '参促资格', '质检/备案效期', '质检报告或备案效期须不早于2026-12-31（活动结束日）', '剔除', '附件02商品主数据', '效期等于2026-12-31视为覆盖活动结束日'],
    ['V-03', '参促资格', '品牌授权与质量冻结', '品牌授权效期须覆盖活动结束日；质量冻结批次不得参促', '剔除', '附件02商品主数据', '授权到期或冻结均为硬失败'],
    ['V-04', '库存深度', '达标阈值', '库存深度=可用库存/活动期预测销量；旗舰店≥1.25，标准店≥1.15', '通过', '附件03库存快照', '可用库存=账面库存-锁定库存-质量冻结库存'],
    ['V-05', '库存深度', '整改带', '旗舰店1.00≤深度<1.25、标准店0.95≤深度<1.15，且确认补货在2026-12-17 18:00前到店并使合计库存达到达标需求', '整改', '附件03库存快照/在途补货', '低于整改下限、无确认补货、补货迟到或补后仍不足均为剔除'],
    ['V-06', '陈列位分配', '必备陈列位', '每个候选单元须分配一个本店促销陈列位', '整改', '附件04分配计划', '未分配不是硬失败，但逾期未补位转剔除'],
    ['V-07', '陈列位分配', '一货一位', '同一门店同一物理陈列位只能分配一个SKU', '整改', '附件04分配计划', '冲突双方均须重排确认'],
    ['V-08', '陈列位分配', '品类兼容', '品类须匹配陈列位类型：A/D通用；B限纸尿裤/喂养/棉品/孕产等中大件；C限洗护/喂养/玩具等小件', '整改', '附件04分配计划', '防止大件堵塞收银连带位或小件无法承担堆头陈列'],
    ['V-09', '价签-系统价一致性', '三方一致', '价签价=系统促销价=POS扫码价，金额精确到分', '整改', '附件05核对明细', '价签未更换、价不一致、扫码未同步均为整改项'],
    ['V-10', '价签-系统价一致性', '生效时序', '系统生效窗须等于2026-12-18 09:00~2026-12-31 22:00', '整改', '附件05核对明细', '生效晚于活动开始会造成开档价格失败'],
    ['V-11', '结论分层', '硬失败优先', '任一资格或库存硬失败→剔除；无硬失败但至少一个整改项→整改后准入；四项全通过→准入', '结论', '全部证据', '剔除优先于整改，整改不抵消资格或库存硬失败'],
    ['V-12', '整改闭环', '复核截止', '整改证据截止2026-12-17 18:00；剔除SKU替换提名截止2026-12-17 12:00', '流程', '任务通知书', '逾期未闭环转剔除'],
]
cat_rows = [
    ['纸尿裤', '是', '纸尿裤/拉拉裤为本档期核心囤货品类', '常规质检报告+供应商授权'],
    ['婴童洗护', '是', '冬季面霜/洗护连带销售', '妆字号或备案凭证+供应商授权'],
    ['喂养用品', '是', '奶瓶/餐具/水杯等耐用品', '食品接触材料检测报告+供应商授权'],
    ['婴童棉品', '是', 'A类婴幼儿纺织品', 'A类检测报告+供应商授权'],
    ['孕产护理', '是', '待产与产褥护理', '产品检测报告+供应商授权'],
    ['玩具早教', '是', '0-3岁安全玩具', '3C或适龄检测报告+供应商授权；质量冻结批次除外'],
    ['婴幼儿奶粉', '否', '食品类须走单独食品促销备案，本档期不纳入', '本次不接受'],
    ['婴幼儿辅食', '否', '食品类须走单独食品促销备案，本档期不纳入', '本次不接受'],
    ['出行安全', '否', '大件高客单品类不参与本次即时零售囤货节', '本次不接受'],
]
compat_rows = [
    ['A', '主通道端架', 8, '全品类', '高曝光通用位，适合主力品与引流品'],
    ['B', '中岛堆头', 8, '纸尿裤/喂养用品/婴童棉品/孕产护理/婴幼儿奶粉/出行安全', '承载中大件与量贩装，不放小件易掉落商品'],
    ['C', '收银连带位', 6, '婴童洗护/喂养用品/玩具早教/婴幼儿辅食', '小件连带位，不放纸尿裤/棉品/孕产大件'],
    ['D', '主题专区货架', 10, '全品类', '主题陈列与补位，均可使用'],
]
time_rows = [
    ['核验基准', CHECK_TIME, '以附件03库存快照、附件04分配计划、附件05价签核对为准'],
    ['替换提名截止', REPLACE_DEADLINE, '剔除SKU如需替换，过时不再进入本轮商品池'],
    ['整改复核截止', FIX_DEADLINE.strftime('%Y-%m-%d %H:%M'), '库存补货到店、陈列重排、价签与系统修正均须完成'],
    ['活动开始', PROMO_START.strftime('%Y-%m-%d %H:%M'), '未完成复核的整改后准入单元不得上架开售'],
    ['活动结束', PROMO_END.strftime('%Y-%m-%d %H:%M'), '资质/授权效期至少覆盖至该日'],
]
wb = wb_new()
add_sheet(wb, '核验规则总表', ['规则号', '核验域', '检查项', '判定标准', '问题级别', '证据来源', '说明'], rules_rows,
          [10, 14, 18, 72, 12, 24, 48])
add_sheet(wb, '类目白名单与资质要求', ['类目', '是否白名单', '纳入口径', '资质要求'], cat_rows, [16, 12, 48, 48])
add_sheet(wb, '陈列位兼容矩阵', ['陈列位类型', '区域名称', '每店数量', '兼容品类', '陈列说明'], compat_rows, [12, 16, 12, 68, 52])
add_sheet(wb, '门禁与时间节点', ['节点', '时间', '口径'], time_rows, [18, 24, 72])
save_wb(wb, os.path.join(ATT, '附件01_促销商品池准入核验规则.xlsx'))

# ================= 附件02：促销方案与候选商品池 =================
promo_rows = [
    ['PR-01', '全场阶梯满减', '2026-12-18 09:00~2026-12-31 22:00', 'MD-201~MD-206全部门店', '满399减60；满799减150；阶梯取高不循环', '可与会员95折叠加，先折后减；不与平台券叠加', '按参与商品促销价金额占比分摊；部分退货按分摊实付退'],
    ['PR-02', '纸尿裤买赠', '2026-12-18 09:00~2026-12-31 22:00', '全部门店', '纸尿裤/拉拉裤每买2包赠棉柔巾便携装1份，单笔限2份', '与满减和会员折扣可叠加；赠品独立触发，不使用券后金额判定', '赠品成本计入品牌费用，不分摊到商品售价'],
    ['PR-03', '婴童洗护第二件半价', '2026-12-18 09:00~2026-12-31 22:00', '全部门店', '同类洗护商品第二件半价，低价款享受半价', '不与单品券叠加；可与全场满减叠加', '半价优惠在两件商品间按售价占比分摊'],
    ['PR-04', '喂养用品满赠', '2026-12-18 09:00~2026-12-24 22:00', '全部门店', '喂养用品实付满299赠学饮杯1个，单笔限1个', '与全场满减叠加；赠品库存为0时停止承诺', '赠品成本门店与品牌方各承担50%'],
]
prod_rows = []
for prod in SKUS:
    prod_rows.append([prod['code'], prod['name'], prod['cat'], '是' if prod['cat'] in WHITELIST else '否',
                      prod['brand'], prod['supplier'], prod['base_price'], prod['promo_price'], prod['cost'],
                      prod['qual_no'], prod['qual_exp'].isoformat(), prod['auth_exp'].isoformat(), prod['hold'], prod['hold_reason']])
cand_rows = []
for row in sorted(CANDIDATES, key=lambda r: (r['store'], CAT_ORDER[SKUP[r['sku']]['cat']], r['sku'])):
    prod = SKUP[row['sku']]
    cand_rows.append([row['store'], SP[row['store']]['short'], row['sku'], prod['name'], prod['cat'], row['role'], row['forecast'], row['buyer']])
store_rows = [[s['code'], s['full'], s['city'], s['size'], s['mgr'], s['pass_th'], s['floor_th'], 32, 30] for s in STORES]
wb = wb_new()
add_sheet(wb, '促销规则四要素', ['规则号', '规则名称', '生效时段', '适用门店', '规则内容', '叠加规则', '分摊口径'], promo_rows,
          [10, 18, 34, 24, 54, 50, 50])
add_sheet(wb, '商品主数据', ['SKU', '商品名称', '类目', '白名单', '品牌', '供应商', '日常价', '促销价', '成本价', '资质编号', '资质效期', '授权效期', '质量冻结', '冻结说明'], prod_rows,
          [12, 30, 14, 10, 14, 24, 10, 10, 10, 16, 14, 14, 10, 40])
add_sheet(wb, '候选池门店组合', ['门店编码', '门店', 'SKU', '商品名称', '类目', '商品角色', '活动期预测销量', '采购负责人'], cand_rows,
          [12, 16, 12, 30, 14, 12, 16, 14])
add_sheet(wb, '门店参数', ['门店编码', '门店全称', '城市', '店型', '店长', '库存达标阈值', '库存整改下限', '陈列位数', '候选SKU数'], store_rows,
          [12, 34, 10, 12, 12, 14, 14, 12, 12])
save_wb(wb, os.path.join(ATT, '附件02_双旦促销方案与候选商品池.xlsx'))

# ================= 附件03：库存快照与补货 =================
inv_rows = []
repl_rows = []
for key in sorted(INVENTORY, key=lambda k: (k[0], k[1])):
    inv = INVENTORY[key]
    prod = SKUP[inv['sku']]
    inv_rows.append([inv['store'], inv['sku'], prod['name'], prod['cat'], SNAPSHOT_TIME, inv['on_hand'], inv['locked'], inv['blocked'],
                     inv['available'], inv['forecast'], round(inv['depth'], 4), inv['intransit'], inv['eta'] or '无', inv['replenish_status'], inv['note']])
    if inv['intransit'] > 0:
        repl_rows.append([inv['store'], inv['sku'], prod['name'], inv['intransit'], inv['eta'], inv['required'], inv['available'] + inv['intransit'], inv['replenish_status'], inv['note']])
threshold_rows = [[s['code'], s['short'], s['size'], s['pass_th'], s['floor_th'], '可用库存/活动期预测销量', '确认补货须不晚于2026-12-17 18:00且补后达到达标需求'] for s in STORES]
wb = wb_new()
add_sheet(wb, '库存快照明细', ['门店编码', 'SKU', '商品名称', '类目', '快照时间', '账面库存', '锁定库存', '质量冻结库存', '可用库存', '活动期预测销量', '当前库存深度', '确认在途数量', '预计到店时间', '补货状态', '备注'], inv_rows,
          [12, 12, 30, 14, 20, 12, 12, 14, 12, 16, 14, 14, 20, 20, 36])
add_sheet(wb, '在途补货明细', ['门店编码', 'SKU', '商品名称', '在途数量', '预计到店时间', '达标缺口数量', '补后可供数量', '补货状态', '备注'], repl_rows,
          [12, 12, 30, 12, 20, 14, 14, 20, 42])
add_sheet(wb, '库存阈值口径', ['门店编码', '门店', '店型', '达标阈值', '整改下限', '深度公式', '补货有效口径'], threshold_rows,
          [12, 16, 12, 12, 12, 28, 56])
save_wb(wb, os.path.join(ATT, '附件03_库存快照与补货在途.xlsx'))

# ================= 附件04：陈列位资源与分配计划 =================
slot_rows = []
for store in S_ORDER:
    for sl in SLOTS:
        slot_rows.append([store, sl['slot'], sl['type'], sl['zone'], '预留核验机动位' if sl['slot'] in RESERVED_SLOTS else '常规促销位'])
disp_rows = []
for key in sorted(DISPLAY, key=lambda k: (k[0], k[1])):
    d = DISPLAY[key]
    prod = SKUP[d['sku']]
    compat_text = ''
    if d['slot']:
        compat_text = '是' if compatible(prod['cat'], d['slot_type']) else '否'
    disp_rows.append([d['store'], d['sku'], prod['name'], prod['cat'], d['slot'] or '未分配', d['slot_type'] or '-', d['zone'] or '-', compat_text or '否', d['planner'], d['note']])
wb = wb_new()
add_sheet(wb, '陈列位资源', ['门店编码', '陈列位编号', '类型', '区域名称', '资源属性'], slot_rows,
          [12, 14, 10, 18, 22])
add_sheet(wb, '陈列位分配计划', ['门店编码', 'SKU', '商品名称', '类目', '计划陈列位', '类型', '区域名称', '品类兼容', '计划来源', '备注'], disp_rows,
          [12, 12, 30, 14, 14, 10, 18, 12, 24, 42])
save_wb(wb, os.path.join(ATT, '附件04_陈列位资源与分配计划.xlsx'))

# ================= 附件05：价签扫码与系统价格核对 =================
price_rows = []
for key in sorted(PRICE, key=lambda k: (k[0], k[1])):
    p = PRICE[key]
    prod = SKUP[p['sku']]
    price_rows.append([p['store'], p['sku'], prod['name'], prod['cat'], p['scan_time'], p['version'],
                       p['system_price'] if p['system_price'] is not None else '缺失',
                       p['tag_price'] if p['tag_price'] is not None else '无价签', p['scan_price'], p['tag_status'],
                       p['eff_start'], p['eff_end'], p['note']])
price_rule_rows = [
    ['抽取范围', '180个SKU×门店候选单元全量核对'],
    ['核对时间', PRICE_SCAN_TIME],
    ['一致口径', '价签价=系统促销价=POS扫码价，精确到分'],
    ['生效窗口径', '2026-12-18 09:00~2026-12-31 22:00'],
    ['系统价版本', 'PRICE-NY-1215-V3为应生效版本'],
]
wb = wb_new()
add_sheet(wb, '价签系统核对明细', ['门店编码', 'SKU', '商品名称', '类目', '抽核时间', '价格版本', '系统促销价', '价签价', 'POS扫码价', '价签状态', '系统生效开始', '系统生效结束', '备注'], price_rows,
          [12, 12, 30, 14, 20, 18, 14, 12, 12, 12, 20, 20, 36])
add_sheet(wb, '价格抽取口径', ['口径项', '口径说明'], price_rule_rows, [18, 72])
save_wb(wb, os.path.join(ATT, '附件05_价签扫码与系统价格核对.xlsx'))

# ================= 交付物：准入核验报告 =================
def pct(n, d):
    return f'{n / d * 100:.1f}%'

store_summary = {}
for store in S_ORDER:
    rows = [r for r in RESULTS if r['store'] == store]
    c = Counter(r['final'] for r in rows)
    store_summary[store] = dict(total=len(rows), admit=c['准入'], rectify=c['整改后准入'], reject=c['剔除'])

sku_summary = {}
for prod in SKUS:
    rows = [r for r in RESULTS if r['sku'] == prod['code']]
    c = Counter(r['final'] for r in rows)
    if c['剔除'] == len(rows):
        chain = '全链剔除'
    elif c['准入'] == len(rows):
        chain = '全店直接准入'
    elif c['剔除'] == 0 and c['整改后准入'] > 0:
        chain = '整改后准入'
    else:
        chain = '分门店分层准入'
    sku_summary[prod['code']] = dict(total=len(rows), admit=c['准入'], rectify=c['整改后准入'], reject=c['剔除'], chain=chain)
CHAIN_COUNTER = Counter(v['chain'] for v in sku_summary.values())

overview_rows = [
    ['核验任务', TASK_NO, '活动', f'{CAMPAIGN_NAME}（{CAMPAIGN_ID}）'],
    ['核验基准时间', CHECK_TIME, '整改复核截止', FIX_DEADLINE.strftime('%Y-%m-%d %H:%M')],
    ['商品池规模', '36个候选SKU×6家门店=180个SKU×门店候选单元；每店30个', '白名单SKU', '33个；非白名单SKU 3个'],
    ['准入', FINAL_COUNTER['准入'], '占比', pct(FINAL_COUNTER['准入'], 180)],
    ['整改后准入', FINAL_COUNTER['整改后准入'], '占比', pct(FINAL_COUNTER['整改后准入'], 180)],
    ['剔除', FINAL_COUNTER['剔除'], '占比', pct(FINAL_COUNTER['剔除'], 180)],
    ['资格剔除单元', sum(1 for r in RESULTS if r['qual_status'] == '剔除'), '库存剔除单元', sum(1 for r in RESULTS if r['inv_status'] == '剔除')],
    ['库存整改单元', sum(1 for r in RESULTS if r['inv_status'] == '整改'), '陈列整改单元', sum(1 for r in RESULTS if r['display_status'] == '整改')],
    ['价格整改单元', sum(1 for r in RESULTS if r['price_status'] == '整改'), '结论优先级', '剔除>整改后准入>准入'],
]

detail_rows = []
for r in sorted(RESULTS, key=lambda x: (x['store'], x['sku'])):
    prod = SKUP[r['sku']]
    inv = INVENTORY[(r['store'], r['sku'])]
    disp = DISPLAY[(r['store'], r['sku'])]
    pr = PRICE[(r['store'], r['sku'])]
    detail_rows.append([r['store'], r['sku'], prod['name'], prod['cat'], r['role'], r['forecast'],
                        r['qual_status'], r['qual_reason'], inv['available'], round(inv['depth'], 4), inv['intransit'], r['inv_status'], r['inv_reason'],
                        disp['slot'] or '未分配', r['display_status'], r['display_reason'],
                        pr['system_price'] if pr['system_price'] is not None else '缺失', pr['tag_price'] if pr['tag_price'] is not None else '无价签', pr['scan_price'], r['price_status'], r['price_reason'],
                        r['final'], r['hard_reason'] or r['rectify_reason'] or '四项核验全部通过', r['action']])

admit_rows = [[r['store'], r['sku'], SKUP[r['sku']]['name'], SKUP[r['sku']]['cat'], r['role'], DISPLAY[(r['store'], r['sku'])]['slot'], r['forecast'], r['action']]
              for r in sorted(RESULTS, key=lambda x: (x['store'], x['sku'])) if r['final'] == '准入']
fix_rows = []
for r in sorted(RESULTS, key=lambda x: (x['store'], x['sku'])):
    if r['final'] != '整改后准入':
        continue
    owners = []
    if r['inv_status'] == '整改':
        owners.append('供应链计划+门店收货')
    if r['display_status'] == '整改':
        owners.append('门店店长+陈列专员')
    if r['price_status'] == '整改':
        owners.append('价格专员+收银主管')
    fix_rows.append([r['store'], r['sku'], SKUP[r['sku']]['name'], SKUP[r['sku']]['cat'], r['rectify_reason'], '；'.join(owners),
                     FIX_DEADLINE.strftime('%Y-%m-%d %H:%M'), r['action']])
reject_rows = []
for r in sorted(RESULTS, key=lambda x: (x['store'], x['sku'])):
    if r['final'] != '剔除':
        continue
    reject_rows.append([r['store'], r['sku'], SKUP[r['sku']]['name'], SKUP[r['sku']]['cat'], r['hard_reason'], r['rectify_reason'],
                        REPLACE_DEADLINE, r['action']])
store_rows2 = []
for store in S_ORDER:
    sm = store_summary[store]
    store_rows2.append([store, SP[store]['short'], SP[store]['size'], sm['total'], sm['admit'], pct(sm['admit'], sm['total']),
                        sm['rectify'], pct(sm['rectify'], sm['total']), sm['reject'], pct(sm['reject'], sm['total']),
                        SP[store]['pass_th'], SP[store]['floor_th']])
sku_rows2 = []
for prod in SKUS:
    sm = sku_summary[prod['code']]
    sku_rows2.append([prod['code'], prod['name'], prod['cat'], '是' if prod['cat'] in WHITELIST else '否', sm['total'], sm['admit'], sm['rectify'], sm['reject'], sm['chain']])
rule_explain_rows = [
    ['候选单元', 'SKU×门店。一个SKU可在多家门店形成不同结论；同店同SKU只有一个候选单元。'],
    ['资格硬失败', '非白名单、资质/授权未覆盖活动结束日、质量冻结，均为剔除。'],
    ['库存深度', '可用库存/活动期预测销量。旗舰店阈值1.25、整改下限1.00；标准店阈值1.15、整改下限0.95。'],
    ['库存整改有效条件', '处于整改带，且确认补货在2026-12-17 18:00前到店，并使补后数量达到达标需求。'],
    ['陈列整改', '未分配、重复占用、品类错配均可整改；逾期未重排转剔除。'],
    ['价格整改', '价签、系统促销价、POS扫码价须三方一致，且系统生效窗等于活动窗。'],
    ['结论优先级', '任一资格或库存硬失败即剔除；无硬失败但有整改项即整改后准入；全部通过即准入。'],
    ['复核责任', '零售运营核验专员初核，商品运营负责人复核，门店店长对陈列与价签整改闭环负责。'],
]
wb = wb_new()
add_sheet(wb, '核验结论总览', ['指标', '值', '指标/说明', '值/说明'], overview_rows, [20, 42, 20, 48])
add_sheet(wb, '逐项核验明细', ['门店编码', 'SKU', '商品名称', '类目', '商品角色', '预测销量', '资格判定', '资格说明', '可用库存', '库存深度', '在途数量', '库存判定', '库存说明', '陈列位', '陈列判定', '陈列说明', '系统促销价', '价签价', 'POS扫码价', '价格判定', '价格说明', '最终结论', '结论依据', '处置要求'], detail_rows,
          [12, 12, 30, 14, 12, 12, 12, 48, 12, 12, 12, 12, 58, 14, 12, 48, 14, 12, 12, 12, 52, 14, 70, 52])
add_sheet(wb, '准入清单', ['门店编码', 'SKU', '商品名称', '类目', '商品角色', '陈列位', '预测销量', '执行要求'], admit_rows,
          [12, 12, 30, 14, 12, 14, 12, 52])
add_sheet(wb, '整改台账', ['门店编码', 'SKU', '商品名称', '类目', '整改问题', '责任方', '整改截止', '处置要求'], fix_rows,
          [12, 12, 30, 14, 86, 34, 20, 54])
add_sheet(wb, '剔除清单', ['门店编码', 'SKU', '商品名称', '类目', '硬失败原因', '并存整改项', '替换提名截止', '处置要求'], reject_rows,
          [12, 12, 30, 14, 88, 54, 20, 54])
add_sheet(wb, '门店汇总', ['门店编码', '门店', '店型', '候选单元', '准入', '准入占比', '整改后准入', '整改占比', '剔除', '剔除占比', '库存达标阈值', '库存整改下限'], store_rows2,
          [12, 16, 12, 12, 10, 12, 14, 12, 10, 12, 14, 14])
add_sheet(wb, 'SKU准入汇总', ['SKU', '商品名称', '类目', '白名单', '参与门店数', '准入单元', '整改单元', '剔除单元', '链路结论'], sku_rows2,
          [12, 30, 14, 10, 12, 12, 12, 12, 20])
add_sheet(wb, '口径与复核说明', ['口径项', '说明'], rule_explain_rows, [20, 100])
save_wb(wb, os.path.join(DEL, '促销商品池准入核验报告.xlsx'))

# ================= stats.json：数字自洽证据 =================
issue_type_counter = Counter()
for key, issue in PRICE_ISSUE.items():
    if eval_price(PRICE[key])[0] == '整改':
        issue_type_counter[issue] += 1
inv_plan_counter = Counter(p['kind'] for p in INV_PLAN.values())

key_examples = {}
for label, key in {
    'inventory_rectify': ('MD-202', 'SKU-301'),
    'inventory_hard_below_floor': ('MD-203', 'SKU-302'),
    'inventory_hard_late': ('MD-204', 'SKU-315'),
    'inventory_hard_insufficient': ('MD-205', 'SKU-316'),
    'price_tag_mismatch': ('MD-201', 'SKU-305'),
    'price_system_missing': ('MD-201', 'SKU-343'),
    'display_unassigned': ('MD-201', 'SKU-316'),
    'display_incompatible': ('MD-204', 'SKU-301'),
}.items():
    r = next(x for x in RESULTS if x['store'] == key[0] and x['sku'] == key[1])
    inv = INVENTORY[key]
    pr = PRICE[key]
    disp = DISPLAY[key]
    key_examples[label] = dict(store=key[0], sku=key[1], final=r['final'],
                               inventory=dict(available=inv['available'], forecast=inv['forecast'], depth=round(inv['depth'], 4), intransit=inv['intransit'], eta=inv['eta'], status=r['inv_status'], reason=r['inv_reason']),
                               display=dict(slot=disp['slot'] or '未分配', status=r['display_status'], reason=r['display_reason']),
                               price=dict(system=pr['system_price'], tag=pr['tag_price'], scan=pr['scan_price'], status=r['price_status'], reason=r['price_reason']))

conflict_examples = []
for offender, victim in DISPLAY_DUPLICATE:
    conflict_examples.append(dict(store=offender[0], slot=DISPLAY[offender]['slot'], offender=offender[1], victim=victim[1],
                                  offender_reason=next(r for r in RESULTS if r['store'] == offender[0] and r['sku'] == offender[1])['display_reason']))

qual_hard_skus = sorted({r['sku'] for r in RESULTS if r['qual_status'] == '剔除'})
stats = {
    'task_no': TASK_NO,
    'campaign_id': CAMPAIGN_ID,
    'campaign_name': CAMPAIGN_NAME,
    'check_time': CHECK_TIME,
    'fix_deadline': FIX_DEADLINE.strftime('%Y-%m-%d %H:%M'),
    'replace_deadline': REPLACE_DEADLINE,
    'promo_start': PROMO_START.strftime('%Y-%m-%d %H:%M'),
    'promo_end': PROMO_END.strftime('%Y-%m-%d %H:%M'),
    'sku_total': len(SKUS),
    'whitelist_sku': len([s for s in SKUS if s['cat'] in WHITELIST]),
    'non_whitelist_sku': len([s for s in SKUS if s['cat'] not in WHITELIST]),
    'stores': S_ORDER,
    'store_n': len(S_ORDER),
    'candidate_per_store': 30,
    'candidate_units': len(RESULTS),
    'slots_per_store': len(SLOTS),
    'reserved_slots': sorted(RESERVED_SLOTS),
    'thresholds': {'旗舰店': {'pass': 1.25, 'floor': 1.00}, '标准店': {'pass': 1.15, 'floor': 0.95}},
    'conclusion_counts': dict(FINAL_COUNTER),
    'conclusion_rates': {k: round(v / len(RESULTS) * 100, 1) for k, v in FINAL_COUNTER.items()},
    'check_status_counts': {
        'qualification': dict(Counter(r['qual_status'] for r in RESULTS)),
        'inventory': dict(Counter(r['inv_status'] for r in RESULTS)),
        'display': dict(Counter(r['display_status'] for r in RESULTS)),
        'price': dict(Counter(r['price_status'] for r in RESULTS)),
    },
    'inventory_injection_counts': dict(inv_plan_counter),
    'price_issue_type_counts': dict(issue_type_counter),
    'display_injection_counts': {'unassigned': len(DISPLAY_UNASSIGNED), 'incompatible': len(DISPLAY_INCOMPATIBLE), 'duplicate_rows': len(DISPLAY_DUPLICATE) * 2},
    'qual_hard_skus': qual_hard_skus,
    'store_summary': store_summary,
    'chain_sku_summary_counts': dict(CHAIN_COUNTER),
    'key_examples': key_examples,
    'display_conflict_examples': conflict_examples,
    'boundary_examples': {'SKU-343': '授权效期2026-12-31等于活动结束日，按覆盖活动期通过'},
}
with open(os.path.join(TMP, 'stats.json'), 'w', encoding='utf-8') as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
print(os.path.relpath(os.path.join(TMP, 'stats.json'), ROOT), os.path.getsize(os.path.join(TMP, 'stats.json')))
print('FINAL', dict(FINAL_COUNTER), 'CHECKS', stats['check_status_counts'])
