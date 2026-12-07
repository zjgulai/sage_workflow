#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037455094091563 生成商家成长任务（P2 meta_hit=false）
# 场景：棉朵BloomBaby严选开放平台 2026 Q1（2026-01-01~2026-03-31）差异化商家成长任务包自动生成。
# 基准锚点：2025-12-20，覆盖18家跨S/A/B/C层级合作商家×6大母婴类目，货币CNY。
# 核心模型（GEN-01~08显式定义于附件05）：
#   1) 原始经营计数→7项诊断指标复算（动销率/CTR/CVR/复购率/48h揽收率/直播占比/季均新品数）
#   2) 相对所属层级×类目标杆缺口诊断与10类标准化模板匹配（T01~T10）
#   3) 动态SMART目标公式：raw=当前+max(缺口×阶梯系数,最小步长)，受限于类目合理上限cap
#   4) 合规前置检查：未闭环违规工单/抽检隐患强制插入P0(T10)并冻结正向激励包
#   5) 单商任务数硬约束2~4项（不足2项按相对缺口率保底补齐，超4项优先保刚性+按缺口优先分裁剪）
#   6) 全池激励预算硬上限¥150,000（按预期GMV增量/激励预算效率比升序裁剪可选冗余项）
import json
import os
import sys
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP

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

TID = '7709037455094091563'
ANCHOR_DATE = '2025-12-20'
Q1_START = '2026-01-01'
Q1_END = '2026-03-31'
DATA_WINDOW = '2025-09-21~2025-12-19（近90天）'
POOL_BUDGET_CAP = 150000
MIN_TASKS_PER_MERCHANT = 2
MAX_TASKS_PER_MERCHANT = 4

CATEGORIES = ['纸尿裤湿巾', '奶粉辅食', '喂养洗护', '出行装备', '益智玩具', '婴童家居']
TIERS = ['S', 'A', 'B', 'C']
TIER_INCENTIVE_COEF = {'S': 1.5, 'A': 1.2, 'B': 1.0, 'C': 0.8}

METRICS = ['动销率', 'CTR', 'CVR', '复购率', '48h揽收率', '直播占比', '季均新品数']
METRIC_DECIMALS = {
    '动销率': 1, 'CTR': 2, 'CVR': 2, '复购率': 1,
    '48h揽收率': 1, '直播占比': 1, '季均新品数': 0,
}
METRIC_UNITS = {
    '动销率': '%', 'CTR': '%', 'CVR': '%', '复购率': '%',
    '48h揽收率': '%', '直播占比': '%', '季均新品数': '款',
}


def r_half_up(val, ndigits):
    if ndigits == 0:
        return int(Decimal(str(val)).quantize(Decimal('1'), rounding=ROUND_HALF_UP))
    fmt = '0.' + '0' * ndigits
    return float(Decimal(str(val)).quantize(Decimal(fmt), rounding=ROUND_HALF_UP))


def fmt_metric(metric, val):
    d = METRIC_DECIMALS[metric]
    u = METRIC_UNITS[metric]
    if d == 0:
        return f'{int(round(val))}{u}'
    return f'{val:.{d}f}{u}'


# ============================================================
# 1. 层级 × 类目标杆 & 类目合理上限（附件02原始权威表）
# ============================================================
TIER_BASE_BM = {
    'S': {'动销率': 84.0, 'CTR': 4.20, 'CVR': 5.40, '复购率': 34.0, '48h揽收率': 96.5, '直播占比': 26.0, '季均新品数': 10},
    'A': {'动销率': 78.0, 'CTR': 3.60, 'CVR': 4.60, '复购率': 28.0, '48h揽收率': 95.0, '直播占比': 22.0, '季均新品数': 7},
    'B': {'动销率': 72.0, 'CTR': 3.00, 'CVR': 3.80, '复购率': 22.0, '48h揽收率': 93.0, '直播占比': 16.0, '季均新品数': 5},
    'C': {'动销率': 65.0, 'CTR': 2.40, 'CVR': 3.00, '复购率': 16.0, '48h揽收率': 90.0, '直播占比': 10.0, '季均新品数': 3},
}

CAT_OFFSET = {
    '纸尿裤湿巾': {'动销率': 2.0, 'CTR': -0.20, 'CVR': 0.40, '复购率': 4.0, '48h揽收率': 1.0, '直播占比': -2.0, '季均新品数': -1},
    '奶粉辅食':   {'动销率': 2.0, 'CTR': -0.30, 'CVR': 0.30, '复购率': 5.0, '48h揽收率': 1.0, '直播占比': -2.0, '季均新品数': -1},
    '喂养洗护':   {'动销率': 0.0, 'CTR': 0.00,  'CVR': 0.00, '复购率': 1.0, '48h揽收率': 0.0, '直播占比': 2.0,  '季均新品数': 0},
    '出行装备':   {'动销率': -2.0,'CTR': 0.20,  'CVR': -0.60,'复购率': -6.0,'48h揽收率': -1.0,'直播占比': 2.0,  '季均新品数': -1},
    '益智玩具':   {'动销率': -2.0,'CTR': 0.40,  'CVR': -0.30,'复购率': -3.0,'48h揽收率': 0.0, '直播占比': 4.0,  '季均新品数': 2},
    '婴童家居':   {'动销率': 0.0, 'CTR': 0.10,  'CVR': -0.20,'复购率': -2.0,'48h揽收率': 0.0, '直播占比': 1.0,  '季均新品数': 1},
}

# 类目合理上限（均满足 cap >= S层标杆，对近天花板的高潜任务产生上限约束）
CAT_CAPS = {
    '纸尿裤湿巾': {'动销率': 90.0, 'CTR': 4.30, 'CVR': 5.90, '复购率': 42.0, '48h揽收率': 97.5, '直播占比': 30.0, '季均新品数': 12},
    '奶粉辅食':   {'动销率': 90.0, 'CTR': 4.20, 'CVR': 5.80, '复购率': 42.0, '48h揽收率': 97.5, '直播占比': 28.0, '季均新品数': 11},
    '喂养洗护':   {'动销率': 88.0, 'CTR': 4.60, 'CVR': 5.60, '复购率': 38.0, '48h揽收率': 97.0, '直播占比': 34.0, '季均新品数': 12},
    '出行装备':   {'动销率': 86.0, 'CTR': 4.80, 'CVR': 5.00, '复购率': 31.0, '48h揽收率': 95.5, '直播占比': 34.0, '季均新品数': 11},
    '益智玩具':   {'动销率': 86.0, 'CTR': 5.00, 'CVR': 5.30, '复购率': 34.0, '48h揽收率': 97.0, '直播占比': 36.0, '季均新品数': 14},
    '婴童家居':   {'动销率': 88.0, 'CTR': 4.70, 'CVR': 5.40, '复购率': 35.0, '48h揽收率': 97.0, '直播占比': 33.0, '季均新品数': 13},
}

BENCHMARKS = {}
for t in TIERS:
    for cat in CATEGORIES:
        BENCHMARKS[(t, cat)] = {
            m: r_half_up(TIER_BASE_BM[t][m] + CAT_OFFSET[cat][m], METRIC_DECIMALS[m])
            for m in METRICS
        }
        for m in METRICS:
            assert CAT_CAPS[cat][m] >= BENCHMARKS[('S', cat)][m]

# ============================================================
# 2. 10类标准化任务模板库（附件03）
# ============================================================
TEMPLATES = [
    dict(tid='T01', name='滞销SKU清退与核心款动销提升', metric='动销率', tiers=['S', 'A', 'B', 'C'],
         rigidity='标准可选', trigger=8.0, weight=1.10, step_ratio=0.50, min_step=5.0,
         elasticity=0.20, base_inc=3000, days=45,
         action='梳理90天零动销SKU清退/搭赠出清，聚焦TOP20主推款资源集中曝光'),
    dict(tid='T02', name='主图测款与精准搜索词CTR优化', metric='CTR', tiers=['S', 'A', 'B', 'C'],
         rigidity='标准可选', trigger=0.40, weight=1.00, step_ratio=0.50, min_step=0.25,
         elasticity=0.22, base_inc=2500, days=30,
         action='完成核心款首图A/B测款与母婴场景关键词词包调优，提升自然与付费点击效率'),
    dict(tid='T03', name='详情页卖点重构与评价CVR转化提升', metric='CVR', tiers=['S', 'A', 'B', 'C'],
         rigidity='标准可选', trigger=0.40, weight=1.30, step_ratio=0.50, min_step=0.60,
         elasticity=0.28, base_inc=3500, days=45,
         action='前置安全认证/适龄选码表与实拍对比模块，治理中差评核心痛点'),
    dict(tid='T04', name='老客触达与阶段周期购复购激活', metric='复购率', tiers=['A', 'B', 'C'],
         rigidity='标准可选', trigger=4.0, weight=1.15, step_ratio=0.50, min_step=2.5,
         elasticity=0.24, base_inc=3000, days=60,
         action='上线跨月阶梯满减券与阶段/码段升级提醒，盘活近90天已购未复购客户'),
    dict(tid='T05', name='仓储波次调优与48h按时揽收保障', metric='48h揽收率', tiers=['S', 'A', 'B', 'C'],
         rigidity='关键刚性', trigger=1.5, weight=1.25, step_ratio=0.60, min_step=2.0,
         elasticity=0.12, base_inc=2500, days=30,
         action='优化截单波次与预打包方案，压降超48h揽收异常单并建立双仓分流预案'),
    dict(tid='T06', name='店铺自播与母婴达人矩阵放量', metric='直播占比', tiers=['S', 'A', 'B'],
         rigidity='标准可选', trigger=5.0, weight=0.95, step_ratio=0.50, min_step=3.0,
         elasticity=0.18, base_inc=4000, days=60,
         action='扩充Q1日播时长至每日6h+并撮合垂类达人专场，拉升直播成交贡献'),
    dict(tid='T07', name='Q1春季适龄新品结构化上新补齐', metric='季均新品数', tiers=['S', 'A', 'B', 'C'],
         rigidity='标准可选', trigger=2, weight=0.90, step_ratio=0.50, min_step=1,
         elasticity=0.15, base_inc=2500, days=60,
         action='围绕Q1踏青/换季刚需补齐高潜新SKU上架与基础评价冷启'),
    dict(tid='T08', name='S层品牌联合会员私域与周期礼盒共建', metric='复购率', tiers=['S'],
         rigidity='关键刚性', trigger=3.0, weight=1.35, step_ratio=0.60, min_step=2.0,
         elasticity=0.30, base_inc=4500, days=75,
         action='打通平台严选会员积分与品牌定制周期礼盒订阅，锁定高净值家庭年复购'),
    dict(tid='T09', name='C层新锐商家短视频种草与轻量开播冷启', metric='直播占比', tiers=['C'],
         rigidity='标准可选', trigger=4.0, weight=0.85, step_ratio=0.50, min_step=2.0,
         elasticity=0.14, base_inc=2000, days=60,
         action='完成核心品短视频场景实拍与每周≥3场轻量自播试水，建立内容获客起点'),
    dict(tid='T10', name='合规工单与抽检隐患P0前置整改', metric='合规闭环率', tiers=['S', 'A', 'B', 'C'],
         rigidity='P0强制刚性', trigger=1, weight=99.00, step_ratio=1.00, min_step=100.0,
         elasticity=0.00, base_inc=0, days=15,
         action='须在15天内完成未闭环违规工单举证/质检批次隔离复检并验收闭环；验收前冻结正向激励'),
]


# ============================================================
# 3. 18家商家原始数据（全指标由原始计数精确反算校验）
# ============================================================
def make_merchant(mid, name, cat, mode, tier, gmv_90d,
                  sku_on, sku_active, imp_uv, ctr_pct, cvr_pct, rep_pct,
                  ship_cnt, p48_pct, live_pct, new_sku):
    clicks = int(round(imp_uv * ctr_pct / 100.0))
    assert abs(clicks / imp_uv * 100.0 - ctr_pct) < 1e-6, f'{mid} ctr'
    buyers = int(round(clicks * cvr_pct / 100.0))
    assert abs(buyers / clicks * 100.0 - cvr_pct) < 1e-6, f'{mid} cvr'
    rep_buyers = int(round(buyers * rep_pct / 100.0))
    assert abs(rep_buyers / buyers * 100.0 - rep_pct) < 1e-6, f'{mid} rep'
    p48_cnt = int(round(ship_cnt * p48_pct / 100.0))
    assert abs(p48_cnt / ship_cnt * 100.0 - p48_pct) < 1e-6, f'{mid} p48'
    live_gmv = int(round(gmv_90d * live_pct / 100.0))
    assert abs(live_gmv / gmv_90d * 100.0 - live_pct) < 1e-6, f'{mid} live'
    active_pct = r_half_up(sku_active / sku_on * 100.0, 1)
    assert abs(sku_active / sku_on * 100.0 - active_pct) < 1e-6, f'{mid} active'
    return dict(
        mid=mid, name=name, cat=cat, mode=mode, tier=tier, gmv_90d=gmv_90d,
        sku_on=sku_on, sku_active=sku_active, imp_uv=imp_uv, clicks=clicks,
        buyers=buyers, rep_buyers=rep_buyers, ship_cnt=ship_cnt,
        p48_cnt=p48_cnt, live_gmv=live_gmv, new_sku=new_sku,
        metrics={
            '动销率': active_pct, 'CTR': ctr_pct, 'CVR': cvr_pct,
            '复购率': rep_pct, '48h揽收率': p48_pct, '直播占比': live_pct,
            '季均新品数': new_sku,
        }
    )


MERCHANTS = [
    # --- S层 (3家) ---
    make_merchant('M01', '棉朵优哺母婴官方旗舰店', '奶粉辅食', '品牌授权', 'S', 1800000,
                  100, 83, 5000000, 4.00, 5.25, 37.0, 10000, 97.0, 23.0, 9),
    make_merchant('M02', '云柔亲肤严选专营店', '纸尿裤湿巾', '严选联营', 'S', 1500000,
                  100, 74, 4000000, 3.75, 5.35, 36.0, 8000, 95.8, 22.0, 8),
    make_merchant('M03', '舒贝乐童行装备旗舰店', '出行装备', '品牌授权', 'S', 1300000,
                  50, 35, 5000000, 4.20, 4.50, 26.0, 4000, 93.8, 21.0, 8),

    # --- A层 (5家) ---
    make_merchant('M04', '贝初净护官方旗舰店', '喂养洗护', '品牌授权', 'A', 800000,
                  50, 33, 5000000, 3.50, 3.80, 26.0, 5000, 92.5, 22.0, 6),
    make_merchant('M05', '麦田芽辅食严选店', '奶粉辅食', '严选联营', 'A', 750000,
                  50, 35, 5000000, 2.80, 4.20, 25.0, 4000, 95.0, 18.0, 5),
    make_merchant('M06', '安睡棉居旗舰店', '婴童家居', '品牌授权', 'A', 680000,
                  50, 32, 3500000, 3.00, 3.60, 20.0, 4000, 92.0, 14.0, 7),
    make_merchant('M07', '童乐芽早教专营店', '益智玩具', '专营入驻', 'A', 620000,
                  50, 34, 2400000, 3.80, 3.75, 20.0, 4000, 94.0, 24.0, 6),
    make_merchant('M08', '轻羽柔护品牌店', '纸尿裤湿巾', '品牌授权', 'A', 720000,
                  50, 38, 3000000, 2.80, 4.25, 30.0, 4000, 95.0, 13.0, 5),

    # --- B层 (6家) ---
    make_merchant('M09', '小鹿喂养严选专营店', '喂养洗护', '严选联营', 'B', 320000,
                  50, 31, 2500000, 2.40, 3.50, 21.0, 2000, 92.5, 11.0, 3),
    make_merchant('M10', '诺米出行户外童品店', '出行装备', '专营入驻', 'B', 360000,
                  40, 24, 2640000, 3.00, 2.50, 15.0, 2000, 90.0, 15.0, 4),
    make_merchant('M11', '糖豆益智工坊', '益智玩具', '专营入驻', 'B', 280000,
                  40, 27, 2500000, 2.80, 2.80, 20.0, 2000, 92.0, 18.0, 6),
    make_merchant('M12', '暖棉织造家居馆', '婴童家居', '严选联营', 'B', 260000,
                  40, 28, 1600000, 2.50, 3.40, 15.0, 2000, 92.0, 10.0, 3),
    make_merchant('M13', '舒芯纸品直营店', '纸尿裤湿巾', '专营入驻', 'B', 340000,
                  50, 31, 2500000, 2.60, 3.50, 24.0, 2000, 91.5, 12.0, 4),
    make_merchant('M14', '谷初营养专营店', '奶粉辅食', '专营入驻', 'B', 300000,
                  50, 32, 1800000, 2.50, 3.80, 20.0, 2000, 93.0, 9.0, 4),

    # --- C层 (4家) ---
    make_merchant('M15', '初萌喂养小铺', '喂养洗护', '专营入驻', 'C', 110000,
                  25, 14, 2000000, 1.80, 2.50, 12.0, 1000, 89.0, 6.0, 2),
    make_merchant('M16', '奇趣积木严选小店', '益智玩具', '专营入驻', 'C', 90000,
                  25, 15, 1250000, 2.00, 2.00, 11.0, 1000, 89.5, 8.0, 4),
    make_merchant('M17', '柔眠童床专营店', '婴童家居', '专营入驻', 'C', 100000,
                  20, 11, 1000000, 2.20, 2.50, 12.0, 1000, 87.0, 9.0, 2),
    make_merchant('M18', '途乐童车新锐店', '出行装备', '专营入驻', 'C', 80000,
                  20, 12, 1000000, 2.00, 2.20, 5.0, 1000, 88.0, 7.0, 2),
]

# ============================================================
# 4. 违规工单与质检抽检隐患台账（附件04）
# ============================================================
VIOLATION_TICKETS = [
    ['VIO-20251205-01', 'M05', '麦田芽辅食严选店', 'A', '标签宣传与资质不符', '2025-12-05', 6, '未闭环', '-',
     '婴幼儿米粉详情页宣称无敏配方但未附最新批次过敏原检验报告，待补充报告并修改页面'],
    ['VIO-20251211-02', 'M11', '糖豆益智工坊', 'B', '诱导好评返现', '2025-12-11', 4, '未闭环', '-',
     '包裹内附带二维码好评返现卡片被消费者举报，待下架包材并提交整改承诺函'],
    ['VIO-20251018-01', 'M08', '轻羽柔护品牌店', 'A', '发货超承诺时效', '2025-10-18', 2, '已闭环', '2025-11-02',
     '已赔付延迟券并调整预售波次，平台复核闭环（历史已结案，不影响2026 Q1激励）'],
    ['VIO-20251109-02', 'M02', '云柔亲肤严选专营店', 'S', '主图尺寸标注笔误', '2025-11-09', 2, '已闭环', '2025-11-16',
     '已于11-16更正规格图并通过巡检，工单已闭环'],
    ['VIO-20251114-03', 'M09', '小鹿喂养严选专营店', 'B', '售后响应超时', '2025-11-14', 2, '已闭环', '2025-11-22',
     '已补发安抚券并完成客服排班整改，工单已闭环'],
    ['VIO-20251120-04', 'M14', '谷初营养专营店', 'B', '类目错放提示', '2025-11-20', 0, '申诉撤销', '2025-11-25',
     '提供报关及品类资质后平台撤销误判，不计违规'],
    ['VIO-20251029-05', 'M16', '奇趣积木严选小店', 'C', '广告违禁词预警', '2025-10-29', 2, '已闭环', '2025-11-08',
     '已替换极限词并通过系统自动复检，工单已闭环'],
    ['VIO-20251125-06', 'M04', '贝初净护官方旗舰店', 'A', '赠品漏发客诉', '2025-11-25', 2, '已闭环', '2025-12-03',
     '全部补发完毕且客诉回访满意闭环'],
]

QC_RECORDS = [
    ['QC-20251209-01', 'M03', '舒贝乐童行装备旗舰店', '出行装备', '安全提篮MB-300',
     '五点式安全带锁扣拉力与GB27887标识复核', '2025-12-09', '标识缺失且锁扣批次待复检', '未闭环',
     '部分批次外箱3C贴标脱落且需补交第三方锁扣拉力复检报告，须15天内隔离复检闭环'],
    ['QC-20251118-02', 'M13', '舒芯纸品直营店', '纸尿裤湿巾', '超薄拉拉裤NB-DB01',
     '荧光增白剂与微生物指标', '2025-11-18', '初检封口异常已复检合格', '已闭环',
     '11-29完成同批次封口复检合格并销毁异常2箱，已闭环'],
    ['QC-20251105-03', 'M01', '棉朵优哺母婴官方旗舰店', '奶粉辅食', '有机配方段位奶粉',
     '营养成分与溯源码抽检', '2025-11-05', '抽检合格', '无需整改', '各项理化指标合格'],
    ['QC-20251122-04', 'M06', '安睡棉居旗舰店', '婴童家居', 'A类纯棉床品BS-4',
     '甲醛与pH值安全检测', '2025-11-22', '抽检合格', '无需整改', '符合GB31701婴幼儿A类标准'],
    ['QC-20251201-05', 'M07', '童乐芽早教专营店', '益智玩具', '大颗粒早教积木TK-100',
     '小零件防吞咽与边角毛刺', '2025-12-01', '抽检合格', '无需整改', '无锐边脱落风险'],
    ['QC-20251204-06', 'M10', '诺米出行户外童品店', '出行装备', '轻便折叠推车BB-1000',
     '制动装置与动态耐久测试', '2025-12-04', '抽检合格', '无需整改', '全部测试通过'],
]


# ============================================================
# 5. 核心规则引擎（GEN-01~08 严格可复算）
# ============================================================
def active_compliance_issues(mid):
    v = [r for r in VIOLATION_TICKETS if r[1] == mid and r[7] == '未闭环']
    q = [r for r in QC_RECORDS if r[1] == mid and r[8] == '未闭环']
    return v, q


def deadline_str(days):
    d = date(2026, 1, 1) + timedelta(days=days - 1)
    return d.isoformat()


def compute_smart_target(m, tpl):
    metric = tpl['metric']
    cur = m['metrics'][metric]
    bm = BENCHMARKS[(m['tier'], m['cat'])][metric]
    cap = CAT_CAPS[m['cat']][metric]
    nd = METRIC_DECIMALS[metric]
    gap = max(0.0, r_half_up(bm - cur, nd))
    raw_delta = max(gap * tpl['step_ratio'], tpl['min_step'])
    raw_target = r_half_up(cur + raw_delta, nd)
    capped = raw_target > cap
    final_target = min(cap, raw_target)
    return dict(cur=cur, bm=bm, cap=cap, gap=gap, raw_target=raw_target,
                smart_target=final_target, capped=capped)


def build_task_obj(m, tpl, source_tag):
    st = compute_smart_target(m, tpl)
    metric = tpl['metric']
    inc = int(round(tpl['base_inc'] * TIER_INCENTIVE_COEF[m['tier']]))
    prio_score = r_half_up((st['gap'] / tpl['trigger']) * tpl['weight'], 2)
    rel_gap = st['gap'] / st['bm'] if st['bm'] > 0 else 0.0
    improve = max(0.0, st['smart_target'] - st['cur'])
    gmv_uplift = int(Decimal(str(m['gmv_90d'] * tpl['elasticity'] * (improve / st['bm']))).quantize(Decimal('1'), rounding=ROUND_HALF_UP))
    eff_ratio = round(gmv_uplift / inc, 2) if inc > 0 else 999.0
    return dict(
        mid=m['mid'], mname=m['name'], tier=m['tier'], cat=m['cat'],
        tid=tpl['tid'], tname=tpl['name'], rigidity=tpl['rigidity'],
        source=source_tag, metric=metric,
        cur=st['cur'], bm=st['bm'], cap=st['cap'], gap=st['gap'],
        trigger=tpl['trigger'], prio_score=prio_score, rel_gap=round(rel_gap * 100, 2),
        raw_target=st['raw_target'], smart_target=st['smart_target'], capped=st['capped'],
        days=tpl['days'], deadline=deadline_str(tpl['days']),
        incentive=inc, gmv_uplift=gmv_uplift, eff_ratio=eff_ratio,
        action=tpl['action'],
    )


def build_p0_task(m, v_list, q_list):
    tpl = next(t for t in TEMPLATES if t['tid'] == 'T10')
    reasons = [f"违规工单{r[0]}({r[4]})" for r in v_list] + [f"抽检隐患{r[0]}({r[7]})" for r in q_list]
    cnt = len(v_list) + len(q_list)
    return dict(
        mid=m['mid'], mname=m['name'], tier=m['tier'], cat=m['cat'],
        tid=tpl['tid'], tname=tpl['name'], rigidity=tpl['rigidity'],
        source='P0强制插队', metric='合规闭环率',
        cur=0.0, bm=100.0, cap=100.0, gap=float(cnt),
        trigger=1, prio_score=99.00, rel_gap=100.0,
        raw_target=100.0, smart_target=100.0, capped=False,
        days=tpl['days'], deadline=deadline_str(tpl['days']),
        incentive=0, gmv_uplift=0, eff_ratio=999.0,
        action=f"{tpl['action']}；待闭环项：{'、'.join(reasons)}",
        p0_reasons='；'.join(reasons),
    )


def run_pipeline():
    # Stage 1: 逐商指标缺口匹配
    diag_rows = []
    stage1_tasks = {}
    for m in MERCHANTS:
        matched = []
        unmatched_candidates = []
        for tpl in TEMPLATES:
            if tpl['tid'] == 'T10' or m['tier'] not in tpl['tiers']:
                continue
            st = compute_smart_target(m, tpl)
            hit = st['gap'] >= tpl['trigger']
            t_obj = build_task_obj(m, tpl, '缺口触发' if hit else '未触发')
            diag_rows.append((m, tpl, st, hit, t_obj))
            if hit:
                matched.append(t_obj)
            elif st['gap'] > 0 and st['cur'] < st['cap']:
                unmatched_candidates.append(t_obj)
        matched.sort(key=lambda x: (0 if x['rigidity'] == '关键刚性' else 1, -x['prio_score'], x['tid']))
        stage1_tasks[m['mid']] = (matched, unmatched_candidates)

    # Stage 2: 合规P0强制插队 & 单商任务数2~4项约束
    stage2_tasks = {}
    stage2_adjustments = []
    p0_merchants = set()
    displaced_keys = set()
    supplemented_keys = set()
    for m in MERCHANTS:
        mid = m['mid']
        v_list, q_list = active_compliance_issues(mid)
        matched, candidates = stage1_tasks[mid]
        tasks = list(matched)
        has_p0 = bool(v_list or q_list)
        if has_p0:
            p0_merchants.add(mid)
            p0_task = build_p0_task(m, v_list, q_list)
            stage2_adjustments.append(dict(
                stage='阶段2-合规与单商约束', mid=mid, tid='T10', tname=p0_task['tname'],
                adj_type='P0强制插队', prio_score=99.00, incentive=0, gmv_uplift=0, eff_ratio='-',
                reason=f"命中未闭环合规问题({p0_task['p0_reasons']})，强制置顶P0并冻结正向激励"
            ))
            if len(tasks) >= MAX_TASKS_PER_MERCHANT:
                kept = tasks[:MAX_TASKS_PER_MERCHANT - 1]
                dropped = tasks[MAX_TASKS_PER_MERCHANT - 1:]
                for d in dropped:
                    displaced_keys.add((mid, d['tid'], 'P0挤占裁除'))
                    stage2_adjustments.append(dict(
                        stage='阶段2-合规与单商约束', mid=mid, tid=d['tid'], tname=d['tname'],
                        adj_type='P0挤占上限裁除', prio_score=d['prio_score'],
                        incentive=d['incentive'], gmv_uplift=d['gmv_uplift'], eff_ratio=d['eff_ratio'],
                        reason=f"因P0强插入占1席，成长任务与P0合计须≤{MAX_TASKS_PER_MERCHANT}项，裁除低优先成长项"
                    ))
                tasks = [p0_task] + kept
            else:
                tasks = [p0_task] + tasks
        else:
            if len(tasks) > MAX_TASKS_PER_MERCHANT:
                kept = tasks[:MAX_TASKS_PER_MERCHANT]
                dropped = tasks[MAX_TASKS_PER_MERCHANT:]
                for d in dropped:
                    displaced_keys.add((mid, d['tid'], '单商>4上限裁除'))
                    stage2_adjustments.append(dict(
                        stage='阶段2-合规与单商约束', mid=mid, tid=d['tid'], tname=d['tname'],
                        adj_type='单商>4上限裁除', prio_score=d['prio_score'],
                        incentive=d['incentive'], gmv_uplift=d['gmv_uplift'], eff_ratio=d['eff_ratio'],
                        reason=f"初选{len(tasks)}项超单商{MAX_TASKS_PER_MERCHANT}项上限，按刚性保护+缺口优先分保留前{MAX_TASKS_PER_MERCHANT}项"
                    ))
                tasks = kept

        if len(tasks) < MIN_TASKS_PER_MERCHANT:
            need = MIN_TASKS_PER_MERCHANT - len(tasks)
            candidates.sort(key=lambda x: (-x['rel_gap'], -x['prio_score'], x['tid']))
            for add_t in candidates[:need]:
                add_t['source'] = '2项保底补齐'
                tasks.append(add_t)
                supplemented_keys.add((mid, add_t['tid']))
                stage2_adjustments.append(dict(
                    stage='阶段2-合规与单商约束', mid=mid, tid=add_t['tid'], tname=add_t['tname'],
                    adj_type='不足2项保底补齐', prio_score=add_t['prio_score'],
                    incentive=add_t['incentive'], gmv_uplift=add_t['gmv_uplift'], eff_ratio=add_t['eff_ratio'],
                    reason=f"仅{len(tasks)-1}项达正式触发门槛，按次高相对缺口率({add_t['rel_gap']:.2f}%)保底补齐至{MIN_TASKS_PER_MERCHANT}项"
                ))
        stage2_tasks[mid] = tasks

    # Stage 3: 全池预算硬上限 ¥150,000 裁剪（GEN-06）
    stage3_tasks = {mid: list(ts) for mid, ts in stage2_tasks.items()}
    stage3_trimmed = []
    budget_trimmed_keys = set()

    def total_budget(task_map):
        return sum(t['incentive'] for ts in task_map.values() for t in ts)

    pre_budget_total = total_budget(stage3_tasks)
    while total_budget(stage3_tasks) > POOL_BUDGET_CAP:
        pool_candidates = []
        for mid, ts in stage3_tasks.items():
            if len(ts) <= MIN_TASKS_PER_MERCHANT:
                continue
            for t in ts:
                if t['rigidity'] == '标准可选':
                    pool_candidates.append(t)
        if not pool_candidates:
            break
        pool_candidates.sort(key=lambda x: (x['eff_ratio'], x['prio_score'], -int(x['mid'][1:]), -int(x['tid'][1:])))
        pick = pool_candidates[0]
        stage3_tasks[pick['mid']].remove(pick)
        budget_trimmed_keys.add((pick['mid'], pick['tid']))
        stage3_trimmed.append(dict(
            stage='阶段3-全池预算硬上限裁剪', mid=pick['mid'], tid=pick['tid'], tname=pick['tname'],
            adj_type='效率比末位裁剪', prio_score=pick['prio_score'],
            incentive=pick['incentive'], gmv_uplift=pick['gmv_uplift'], eff_ratio=pick['eff_ratio'],
            reason=f"全池超¥{POOL_BUDGET_CAP:,}上限，效率比={pick['eff_ratio']:.2f}为可裁候选最低，裁除后保留商家{len(stage3_tasks[pick['mid']])}项(≥2)"
        ))

    post_budget_total = total_budget(stage3_tasks)
    assert post_budget_total <= POOL_BUDGET_CAP

    # 为最终保留任务分配单商内部执行优先级（P0置顶，其余按刚性优先+缺口优先分降序）
    for mid, ts in stage3_tasks.items():
        ts.sort(key=lambda x: (0 if x['tid'] == 'T10' else 1, 0 if x['rigidity'] == '关键刚性' else 1, -x['prio_score'], x['tid']))
        for idx, t in enumerate(ts, 1):
            t['rank_in_merchant'] = idx
            t['pack_id'] = f"TASK-26Q1-{mid}-{idx:02d}"
            if t['tid'] == 'T10':
                t['payout_status'] = 'P0零激励(整改前置)'
            elif mid in p0_merchants:
                t['payout_status'] = '冻结(待P0验收通过后解冻)'
            else:
                t['payout_status'] = '即期解锁(按验收节点兑付)'

    return dict(
        diag_rows=diag_rows,
        stage1_tasks=stage1_tasks,
        stage2_tasks=stage2_tasks,
        stage2_adjustments=stage2_adjustments,
        stage3_tasks=stage3_tasks,
        stage3_trimmed=stage3_trimmed,
        p0_merchants=sorted(p0_merchants),
        displaced_keys=displaced_keys,
        supplemented_keys=supplemented_keys,
        budget_trimmed_keys=budget_trimmed_keys,
        pre_budget_total=pre_budget_total,
        post_budget_total=post_budget_total,
    )


RES = run_pipeline()


def write_table(wb, sheet_name, title, headers, rows, widths):
    ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for row in rows:
        ws.append(row)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'
    return ws


# ============================================================
# 6. 生成 5 份输入附件
# ============================================================
def generate_attachments():
    # ---------- 附件01 商家分层档案与增长诊断底表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    raw_rows = []
    ind_rows = []
    for m in MERCHANTS:
        raw_rows.append([
            m['mid'], m['name'], m['cat'], m['mode'], m['tier'], m['gmv_90d'],
            m['sku_on'], m['sku_active'], m['imp_uv'], m['clicks'], m['buyers'],
            m['rep_buyers'], m['ship_cnt'], m['p48_cnt'], m['live_gmv'], m['new_sku']
        ])
        mt = m['metrics']
        ind_rows.append([
            m['mid'], m['name'], m['tier'], m['cat'], m['gmv_90d'],
            f"{mt['动销率']:.1f}%", f"{mt['CTR']:.2f}%", f"{mt['CVR']:.2f}%",
            f"{mt['复购率']:.1f}%", f"{mt['48h揽收率']:.1f}%", f"{mt['直播占比']:.1f}%",
            mt['季均新品数']
        ])
    write_table(wb, '商家基础档案与原始计数',
                f'棉朵BloomBaby严选生态18家合作商家基础档案与近90天经营原始计数（基准日{ANCHOR_DATE}）',
                ['商家ID', '商家名称', '主营类目', '合作模式', '当前层级', '近90天GMV元',
                 '在售SKU数', '动销SKU数', '曝光UV', '点击UV', '成交买家数',
                 '复购买家数', '发货总单量', '48h按时揽收单量', '直播成交额元', '季均新品上架数'],
                raw_rows, [8, 26, 12, 10, 10, 14, 10, 10, 12, 10, 12, 12, 12, 16, 14, 14])
    write_table(wb, '当前诊断指标汇总',
                f'18家商家7项核心增长诊断指标汇总（数据窗{DATA_WINDOW}）',
                ['商家ID', '商家名称', '当前层级', '主营类目', '近90天GMV元',
                 '动销率', 'CTR', 'CVR', '复购率', '48h揽收率', '直播占比', '季均新品数'],
                ind_rows, [8, 26, 10, 12, 14, 10, 10, 10, 10, 12, 10, 12])
    write_table(wb, '指标口径说明', '商家诊断底表字段与指标复算口径',
                ['字段/指标', '计算公式与口径说明'], [
                    ['统计时间窗', f'{DATA_WINDOW}，基准评估日 {ANCHOR_DATE}，面向 {Q1_START}~{Q1_END} 成长任务包生成'],
                    ['动销率', '动销SKU数 ÷ 在售SKU数 × 100%（保留1位小数）'],
                    ['CTR', '点击UV ÷ 曝光UV × 100%（保留2位小数）'],
                    ['CVR', '成交买家数 ÷ 点击UV × 100%（保留2位小数）'],
                    ['复购率', '复购买家数 ÷ 成交买家数 × 100%（近90天内≥2次下单买家占比，保留1位小数）'],
                    ['48h揽收率', '48h按时揽收单量 ÷ 发货总单量 × 100%（保留1位小数）'],
                    ['直播占比', '直播成交额元 ÷ 近90天GMV元 × 100%（保留1位小数）'],
                    ['季均新品数', '近90天有效新品上架SKU数量（整数，单位：款）'],
                ], [18, 96])
    wb.save(os.path.join(ATT, '附件01_商家分层档案与增长诊断底表.xlsx'))

    # ---------- 附件02 分层类目标杆与合理上限表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    bm_rows = []
    for t in TIERS:
        for cat in CATEGORIES:
            b = BENCHMARKS[(t, cat)]
            bm_rows.append([
                t, cat,
                f"{b['动销率']:.1f}%", f"{b['CTR']:.2f}%", f"{b['CVR']:.2f}%",
                f"{b['复购率']:.1f}%", f"{b['48h揽收率']:.1f}%", f"{b['直播占比']:.1f}%",
                b['季均新品数']
            ])
    write_table(wb, '层级类目标杆阈值',
                '棉朵BloomBaby严选平台 4层级×6类目 成长诊断标杆阈值表（2026 Q1基准）',
                ['经营层级', '主营类目', '动销率标杆', 'CTR标杆', 'CVR标杆',
                 '复购率标杆', '48h揽收率标杆', '直播占比标杆', '季均新品数标杆'],
                bm_rows, [10, 12, 12, 12, 12, 12, 14, 14, 14])
    cap_rows = []
    for cat in CATEGORIES:
        c = CAT_CAPS[cat]
        cap_rows.append([
            cat, f"{c['动销率']:.1f}%", f"{c['CTR']:.2f}%", f"{c['CVR']:.2f}%",
            f"{c['复购率']:.1f}%", f"{c['48h揽收率']:.1f}%", f"{c['直播占比']:.1f}%",
            c['季均新品数']
        ])
    write_table(wb, '类目合理上限表',
                '6大母婴类目 Q1 SMART目标合理上限表（cap，防止高潜商家目标虚高失真）',
                ['主营类目', '动销率上限', 'CTR上限', 'CVR上限', '复购率上限',
                 '48h揽收率上限', '直播占比上限', '季均新品数上限'],
                cap_rows, [12, 12, 12, 12, 12, 14, 14, 14])
    write_table(wb, '标杆与上限口径说明', '标杆与类目上限使用说明',
                ['口径项', '说明'], [
                    ['标杆定位', '各商家仅对照所属「经营层级 × 主营类目」标杆计算缺口，严禁跨层级或全平台均值混用'],
                    ['绝对缺口', '绝对缺口 = max(0, 所属层级类目标杆 - 商家当前值)'],
                    ['类目合理上限(cap)', '所有类目合理上限均满足 cap ≥ S层标杆；当 当前值 + max(缺口×阶梯系数, 最小步长) > cap 时，SMART目标受限封顶为 cap'],
                ], [20, 96])
    wb.save(os.path.join(ATT, '附件02_分层类目标杆与合理上限表.xlsx'))

    # ---------- 附件03 成长任务模板库与激励配置 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    tpl_rows = []
    for tpl in TEMPLATES:
        u = '%' if tpl['metric'] not in ('季均新品数', '合规闭环率') else ('款' if tpl['metric'] == '季均新品数' else '件未闭环')
        su = '%' if tpl['metric'] not in ('季均新品数',) else '款'
        trig_str = f"{tpl['trigger']}" if tpl['metric'] in ('季均新品数', '合规闭环率') else (f"{tpl['trigger']:.2f}pct" if tpl['metric'] in ('CTR', 'CVR') else f"{tpl['trigger']:.1f}pct")
        step_str = f"{tpl['min_step']}款" if tpl['metric'] == '季均新品数' else (f"{tpl['min_step']:.2f}pct" if tpl['metric'] in ('CTR', 'CVR') else f"{tpl['min_step']:.1f}pct")
        tpl_rows.append([
            tpl['tid'], tpl['name'], tpl['metric'], '/'.join(tpl['tiers']), tpl['rigidity'],
            trig_str, f"{tpl['weight']:.2f}", f"{tpl['step_ratio']*100:.0f}%", step_str,
            f"{tpl['elasticity']:.2f}", tpl['base_inc'], tpl['days'], tpl['action']
        ])
    write_table(wb, '标准化成长任务模板库',
                '棉朵BloomBaby严选平台 10类标准化成长任务模板库（T01~T10）',
                ['模板ID', '任务名称', '绑定诊断指标', '适用层级', '任务刚性分类',
                 '触发缺口门槛', '缺口优先权重', '阶梯改善系数', '最小改善步长',
                 'GMV贡献弹性', '基础激励元', '完成时限天数', '核心执行动作'],
                tpl_rows, [8, 28, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 54])

    mat_rows = []
    for tpl in TEMPLATES:
        row = [tpl['tid'], tpl['name'], tpl['rigidity'], tpl['base_inc']]
        for t in TIERS:
            if t in tpl['tiers']:
                row.append(int(round(tpl['base_inc'] * TIER_INCENTIVE_COEF[t])))
            else:
                row.append('不适用')
        mat_rows.append(row)
    write_table(wb, '层级激励系数与预算矩阵',
                '各模板分层级单位激励预算矩阵（单任务激励=round(基础激励×层级系数)；S=1.5/A=1.2/B=1.0/C=0.8）',
                ['模板ID', '任务名称', '任务刚性分类', '基础激励元', 'S层激励元(1.5x)',
                 'A层激励元(1.2x)', 'B层激励元(1.0x)', 'C层激励元(0.8x)'],
                mat_rows, [8, 28, 12, 12, 14, 14, 14, 14])
    write_table(wb, '模板适用与匹配口径', '模板分层互斥与刚性保护口径',
                ['规则点', '口径说明'], [
                    ['复购率分层互斥', 'S层商家绑定T08(品牌会员私域共建，关键刚性)，A/B/C层绑定T04(周期购复购激活，标准可选)，不重复匹配'],
                    ['直播占比分层互斥', 'S/A/B层绑定T06(直播矩阵放量)，C层绑定T09(短视频与轻量开播冷启)，不重复匹配'],
                    ['关键刚性保护', 'T10(P0合规刚性)与T05/T08(关键刚性)在预算裁剪阶段受保护，不得被效率比裁剪；单商>4项上限裁剪亦优先保留刚性'],
                    ['T10合规前置任务', '基础激励=0元，时限15天(截止2026-01-15)，命中即强制置顶P0并冻结同商家其余成长任务正向激励'],
                ], [18, 96])
    wb.save(os.path.join(ATT, '附件03_成长任务模板库与激励配置.xlsx'))

    # ---------- 附件04 违规工单与抽检隐患台账 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    write_table(wb, '平台违规工单台账',
                f'2025 Q4平台商家违规工单明细台账（截至{ANCHOR_DATE}，仅「未闭环」触发P0前置整改）',
                ['违规工单号', '商家ID', '商家名称', '经营层级', '违规类型',
                 '发现日期', '扣分分值', '工单状态', '闭环日期', '问题描述'],
                VIOLATION_TICKETS, [16, 8, 24, 10, 18, 12, 10, 10, 12, 56])
    write_table(wb, '品质抽检隐患台账',
                f'2025 Q4平台品质抽检隐患排查台账（截至{ANCHOR_DATE}，仅「未闭环」触发P0前置整改）',
                ['抽检单号', '商家ID', '商家名称', '主营类目', '抽检SKU',
                 '抽检项目', '抽检日期', '抽检结论', '隐患闭环状态', '整改要求说明'],
                QC_RECORDS, [16, 8, 24, 12, 18, 26, 12, 22, 12, 54])
    sum_rows = []
    for m in MERCHANTS:
        v_all = [r for r in VIOLATION_TICKETS if r[1] == m['mid']]
        q_all = [r for r in QC_RECORDS if r[1] == m['mid']]
        v_open = [r[0] for r in v_all if r[7] == '未闭环']
        q_open = [r[0] for r in q_all if r[8] == '未闭环']
        hit_p0 = '是（触发T10+冻结激励）' if (v_open or q_open) else '否（合规正常）'
        sum_rows.append([
            m['mid'], m['name'], m['tier'], len(v_all), len(v_open),
            len(q_all), len(q_open), hit_p0,
            '、'.join(v_open + q_open) if (v_open or q_open) else '历史记录均已闭环或无记录'
        ])
    write_table(wb, '合规状态核验汇总',
                '18家商家合规前置核验汇总（区分历史已闭环噪声与当前未闭环P0项）',
                ['商家ID', '商家名称', '经营层级', '历史违规记录数', '未闭环违规数',
                 '抽检记录数', '未闭环隐患数', '是否触发P0冻结', '未闭环单号清单'],
                sum_rows, [8, 24, 10, 14, 14, 12, 14, 22, 34])
    wb.save(os.path.join(ATT, '附件04_违规工单与抽检隐患台账.xlsx'))

    # ---------- 附件05 成长任务生成规则与预算口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['GEN-01', '7项指标复算口径',
         '从附件01原始经营计数复算：动销率=动销SKU/在售SKU×100%(1位)；CTR=点击UV/曝光UV×100%(2位)；CVR=成交买家/点击UV×100%(2位)；复购率=复购买家/成交买家×100%(1位)；48h揽收率=48h揽收单/发货总单×100%(1位)；直播占比=直播GMV/近90天GMV×100%(1位)；季均新品数=整数款数。',
         '先复算再对标'],
        ['GEN-02', '缺口诊断与模板匹配',
         '对照附件02所属「层级×类目」标杆算绝对缺口=max(0, 标杆-当前)；当绝对缺口≥附件03对应适用模板的「触发缺口门槛」时命中该模板。缺口优先分=round((绝对缺口÷触发门槛)×模板优先权重, 2)，保留2位小数(ROUND_HALF_UP)。',
         '按适用层级互斥匹配'],
        ['GEN-03', '动态SMART目标公式',
         '成长任务目标值=min(类目合理上限cap, round(当前值 + max(绝对缺口×阶梯改善系数, 最小改善步长), 指标小数位))，取整统一按四舍五入(ROUND_HALF_UP)。截止日期按2026-01-01起算第N天(即2026-01-01+时限天数-1)。',
         '受限cap封顶，非静态写死'],
        ['GEN-04', '预期GMV增量与效率比',
         '预期GMV增量(元)=round(商家近90天GMV × 模板GMV贡献弹性 × ((SMART目标值-当前值) ÷ 所属层级类目标杆), 0)；任务激励预算(元)=round(模板基础激励 × 层级激励系数, 0)；效率比=round(预期GMV增量 ÷ 激励预算, 2)。',
         '全池统一量化ROI口径'],
        ['GEN-05', '单商任务数量硬约束(2~4项)',
         '每家商家最终成长任务包数量必须严格控制在2~4项(含P0任务)。若初选命中>4项(含P0挤占)，优先保留T10(P0)及「关键刚性」任务(T05/T08)，再按缺口优先分降序保留，裁除边缘低分项；若<2项，则从未触发但存在正缺口且当前值<cap的适用模板中，按相对缺口率(绝对缺口÷标杆)降序保底补齐至2项。',
         '保底2项，封顶4项'],
        ['GEN-06', '全池激励预算硬上限与裁剪',
         '2026 Q1全池核定激励预算硬上限为¥150,000（含合规冻结商户待解冻预留额度，确保P0通过解锁后全池不超支）。若阶段2总预算>¥150,000，仅从「任务刚性分类=标准可选」且「所属商家当前任务数>2」的候选中，按效率比升序（同效率比按缺口优先分升序，再按商家ID/模板ID降序）逐项裁剪，直至总预算≤¥150,000。',
         '保护P0/关键刚性与单商2项底线'],
        ['GEN-07', '合规未闭环P0插队与激励冻结',
         '扫描附件04，存在「未闭环」违规工单或「未闭环」质检隐患的商家（历史已闭环/申诉撤销/无需整改不触发），强制插入P0前置任务T10（15天闭环，激励¥0），在满足总任务≤4项约束下置顶第1位，并冻结该商家全部正向流量与现金激励（本期即期可兑付=¥0），直至P0验收通过后按核定预留额度解冻。',
         '合规一票前置与冻结管控'],
        ['GEN-08', '交付台账与审计留痕规范',
         '输出《2026Q1商家成长任务包与预算分配台账.xlsx》，必须含7个独立工作表：生成总览、成长任务明细清单、缺口诊断与SMART测算矩阵、预算裁剪前后对比汇总、约束调优与裁剪明细、合规P0冻结与关键判例、规则与口径说明，确保18家×7指标=126条诊断链与4阶段预算完全闭环可复算。',
         '全链条可审计复算'],
    ]
    write_table(wb, '任务生成规则总表', '成长任务包生成核心规则 GEN-01~08',
                ['规则编号', '规则名称', '规则正文与公式口径', '执行约束'],
                rules, [12, 24, 96, 26])
    params = [
        ['锚点与任务周期', f'基准日 {ANCHOR_DATE}；任务执行周期 {Q1_START}~{Q1_END}（2026 Q1）', 'GEN-01/03'],
        ['全池激励预算硬上限', f'¥{POOL_BUDGET_CAP:,}（含冻结商户待解锁预留额度）', 'GEN-06'],
        ['单商任务数上下限', f'{MIN_TASKS_PER_MERCHANT}~{MAX_TASKS_PER_MERCHANT} 项（含P0前置任务）', 'GEN-05'],
        ['层级激励系数', 'S=1.5 / A=1.2 / B=1.0 / C=0.8', 'GEN-04'],
        ['取整规则', '率类(动销/复购/48h/直播)保留1位小数%，CTR/CVR保留2位小数%，新品数取整，GMV增量/激励取整数元，优先分/效率比保留2位小数，均采用ROUND_HALF_UP', 'GEN-01~04'],
        ['P0截止时限', '15天（2026-01-01~2026-01-15），未闭环验收前冻结全部正向激励', 'GEN-07'],
    ]
    write_table(wb, '全局参数与取整口径', '全局阈值与数值取整规范',
                ['参数项', '参数值/口径', '关联规则'], params, [22, 86, 16])
    dict_rows = [
        ['生成总览', '18行逐商记录：层级/合规状态/初选→约束→预算调整项数/最终任务数/核定总池/即期解锁/冻结预留/预期GMV增量'],
        ['成长任务明细清单', '全部最终核定任务明细（含优先级、模板、SMART基线/标杆/上限/目标、截止日期、激励、发放状态、预期GMV与效率比）'],
        ['缺口诊断与SMART测算矩阵', '18商×7指标=126行完整诊断链路与最终去向（纳入保留/保底补齐/上限裁除/P0挤占/预算裁除/未触发）'],
        ['预算裁剪前后对比汇总', '阶段1(初选)→阶段2(合规与单商2~4约束)→阶段3(全池¥150,000裁剪)→阶段4(即期与冻结拆分)四阶段核对'],
        ['约束调优与裁剪明细', '阶段2所有插队/挤占/上限裁除/保底补齐与阶段3效率比末位裁剪的逐项留痕'],
        ['合规P0冻结与关键判例', '3家P0冻结判例、2家历史闭环噪声对照、保底补齐、上限裁除、类目cap封顶及预算效率比截断判例'],
        ['规则与口径说明', 'GEN-01~08公式血缘与核心统计校验和'],
    ]
    write_table(wb, '交付物字段字典', '《2026Q1商家成长任务包与预算分配台账.xlsx》7表结构契约',
                ['工作表名', '内容与审计字段要求'], dict_rows, [26, 96])
    wb.save(os.path.join(ATT, '附件05_成长任务生成规则与预算口径.xlsx'))


# ============================================================
# 7. 生成交付物：《2026Q1商家成长任务包与预算分配台账.xlsx》（7 sheet）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    p0_set = set(RES['p0_merchants'])
    s1 = RES['stage1_tasks']
    s2 = RES['stage2_tasks']
    s3 = RES['stage3_tasks']

    # Sheet 1: 生成总览 (18行)
    ov_rows = []
    for m in MERCHANTS:
        mid = m['mid']
        ts1 = s1[mid][0]
        ts2 = s2[mid]
        ts3 = s3[mid]
        is_p0 = mid in p0_set
        n_rigid = sum(1 for t in ts3 if t['rigidity'] in ('P0强制刚性', '关键刚性'))
        n_opt = len(ts3) - n_rigid
        pre_inc = sum(t['incentive'] for t in ts2)
        app_inc = sum(t['incentive'] for t in ts3)
        imm_inc = 0 if is_p0 else app_inc
        frz_inc = app_inc if is_p0 else 0
        gmv_up = sum(t['gmv_uplift'] for t in ts3)
        roi = round(gmv_up / app_inc, 2) if app_inc > 0 else 0.0
        # 单商约束说明
        notes = []
        if is_p0:
            notes.append('P0强制插队+激励冻结')
        if len(ts1) < MIN_TASKS_PER_MERCHANT:
            notes.append(f'初选{len(ts1)}项<2保底补齐')
        elif is_p0 and len(ts1) >= MAX_TASKS_PER_MERCHANT:
            notes.append(f'初选{len(ts1)}项+P0超4裁除{len(ts1)+1-MAX_TASKS_PER_MERCHANT}项')
        elif (not is_p0) and len(ts1) > MAX_TASKS_PER_MERCHANT:
            notes.append(f'初选{len(ts1)}项超4裁除{len(ts1)-MAX_TASKS_PER_MERCHANT}项')
        trimmed_cnt = len(ts2) - len(ts3)
        if trimmed_cnt > 0:
            notes.append(f'全池预算裁剪{trimmed_cnt}项')
        if not notes:
            notes.append('正常匹配达标')
        task_summary = '；'.join(f"[{t['tid']}]{t['metric']}" for t in ts3)
        ov_rows.append([
            mid, m['name'], m['cat'], m['tier'], m['gmv_90d'],
            'P0冻结(有未闭环合规项)' if is_p0 else '合规正常',
            len(ts1), len(ts2), trimmed_cnt, len(ts3), n_rigid, n_opt,
            pre_inc, app_inc, imm_inc, frz_inc, gmv_up, f"{roi:.2f}",
            '；'.join(notes), task_summary
        ])
    write_table(wb, '生成总览',
                f'2026 Q1 棉朵BloomBaby 18家合作商家成长任务包生成总览（总预算上限¥{POOL_BUDGET_CAP:,}）',
                ['商家ID', '商家名称', '主营类目', '经营层级', '近90天GMV元', '合规状态判定',
                 '阶段1初选命中数', '阶段2约束后数', '阶段3预算裁剪数', '最终核定任务数',
                 '刚性任务数', '可选任务数', '阶段2预算元', '核定总预算元',
                 '即期可兑付元', '冻结待解锁元', '预期GMV增量合计元', '综合效率比',
                 '约束与裁剪说明', '最终任务包摘要'],
                ov_rows, [8, 24, 12, 10, 14, 20, 14, 14, 14, 14, 10, 10, 12, 12, 12, 12, 16, 12, 26, 44])

    # Sheet 2: 成长任务明细清单 (46行)
    detail_rows = []
    for m in MERCHANTS:
        for t in s3[m['mid']]:
            if t['tid'] == 'T10':
                cur_s, bm_s, cap_s, gap_s, tg_s = '未闭环', '100%闭环', '100%闭环', f"{int(t['gap'])}件", '100%闭环'
                trig_s = '1件未闭环'
            else:
                cur_s = fmt_metric(t['metric'], t['cur'])
                bm_s = fmt_metric(t['metric'], t['bm'])
                cap_s = fmt_metric(t['metric'], t['cap'])
                gap_s = fmt_metric(t['metric'], t['gap'])
                tg_s = fmt_metric(t['metric'], t['smart_target'])
                trig_s = f"{t['trigger']}" if t['metric'] == '季均新品数' else f"{t['trigger']}pct"
            detail_rows.append([
                t['pack_id'], t['mid'], t['mname'], t['tier'], t['cat'],
                t['rank_in_merchant'], t['tid'], t['tname'], t['rigidity'], t['source'],
                t['metric'], cur_s, bm_s, trig_s, gap_s, f"{t['prio_score']:.2f}",
                cap_s, tg_s, '是(封顶cap)' if t['capped'] else '否',
                t['days'], t['deadline'], t['incentive'], t['payout_status'],
                t['gmv_uplift'], f"{t['eff_ratio']:.2f}" if t['incentive'] > 0 else '-',
                t['action']
            ])
    write_table(wb, '成长任务明细清单',
                f'2026 Q1 全部18家商家核定成长任务明细清单（共{len(detail_rows)}项，单商严格2~4项）',
                ['任务包编号', '商家ID', '商家名称', '层级', '主营类目', '商内优先级',
                 '模板ID', '任务名称', '任务刚性分类', '纳入来源', '绑定指标',
                 '当前基线值', '层级类目标杆', '触发门槛', '绝对缺口', '缺口优先分',
                 '类目合理上限', 'SMART目标值', '是否受限上限', '时限天数', '截止日期',
                 '激励预算元', '激励发放状态', '预期GMV增量元', '效率比', '执行动作与验收要求'],
                detail_rows, [20, 8, 22, 8, 12, 10, 8, 28, 12, 12, 12, 12, 12, 10, 10, 10, 12, 12, 12, 10, 12, 12, 22, 14, 10, 56])

    # Sheet 3: 缺口诊断与SMART测算矩阵 (18*7=126行)
    diag_table_rows = []
    for m, tpl, st, hit, t_obj in RES['diag_rows']:
        mid = m['mid']
        tid = tpl['tid']
        metric = tpl['metric']
        if metric == '动销率':
            raw_pair = f"{m['sku_active']}/{m['sku_on']}"
        elif metric == 'CTR':
            raw_pair = f"{m['clicks']}/{m['imp_uv']}"
        elif metric == 'CVR':
            raw_pair = f"{m['buyers']}/{m['clicks']}"
        elif metric == '复购率':
            raw_pair = f"{m['rep_buyers']}/{m['buyers']}"
        elif metric == '48h揽收率':
            raw_pair = f"{m['p48_cnt']}/{m['ship_cnt']}"
        elif metric == '直播占比':
            raw_pair = f"{m['live_gmv']}/{m['gmv_90d']}"
        else:
            raw_pair = f"{m['new_sku']}款"

        final_tids = {t['tid']: t for t in s3[mid]}
        if tid in final_tids:
            dest = '保底补齐纳入' if (mid, tid) in RES['supplemented_keys'] else '纳入保留'
        elif (mid, tid, 'P0挤占裁除') in RES['displaced_keys']:
            dest = 'P0挤占上限裁除'
        elif (mid, tid, '单商>4上限裁除') in RES['displaced_keys']:
            dest = '单商>4上限裁除'
        elif (mid, tid) in RES['budget_trimmed_keys']:
            dest = '全池预算效率裁剪'
        else:
            dest = '未触发'

        trig_s = f"{tpl['trigger']}" if metric == '季均新品数' else f"{tpl['trigger']}pct"
        proc_s = f"{fmt_metric(metric, st['cur'])} + max({st['gap']}×{tpl['step_ratio']}, {tpl['min_step']}) = {fmt_metric(metric, st['raw_target'])}"
        diag_table_rows.append([
            mid, m['tier'], m['cat'], metric, raw_pair,
            fmt_metric(metric, st['cur']), fmt_metric(metric, st['bm']),
            fmt_metric(metric, st['gap']), tid, trig_s, '是' if hit else '否',
            f"{t_obj['prio_score']:.2f}", proc_s, fmt_metric(metric, st['cap']),
            fmt_metric(metric, st['smart_target']), '是' if st['capped'] else '否', dest
        ])
    write_table(wb, '缺口诊断与SMART测算矩阵',
                '18家商家 × 7项指标（126行）全链路缺口诊断、SMART过程值与最终去向核验表',
                ['商家ID', '层级', '类目', '诊断指标', '原始分子/分母', '当前基线值',
                 '层级类目标杆', '绝对缺口', '匹配模板', '触发门槛', '是否触发',
                 '缺口优先分', 'SMART阶梯公式过程', '类目合理上限', '最终SMART目标',
                 '是否触及上限', '最终处置去向'],
                diag_table_rows, [8, 8, 12, 12, 16, 12, 12, 10, 10, 10, 10, 10, 32, 12, 12, 12, 18])

    # Sheet 4: 预算裁剪前后对比汇总 (4阶段)
    s1_all = [t for v in s1.values() for t in v[0]]
    s2_all = [t for v in s2.values() for t in v]
    s3_all = [t for v in s3.values() for t in v]
    imm_all = [t for mid, ts in s3.items() if mid not in p0_set for t in ts]
    frz_all = [t for mid, ts in s3.items() if mid in p0_set for t in ts]

    def stage_row(name, tasks, note):
        b = sum(t['incentive'] for t in tasks)
        g = sum(t['gmv_uplift'] for t in tasks)
        diff = b - POOL_BUDGET_CAP
        diff_s = f"超支 +{diff:,}" if diff > 0 else f"余量 {abs(diff):,}"
        roi = round(g / b, 2) if b > 0 else 0.0
        return [name, len(tasks), b, diff_s, g, f"{roi:.2f}", note]

    cmp_rows = [
        stage_row('阶段1：规则缺口初选命中', s1_all, '仅按绝对缺口≥触发门槛匹配，未做P0插队/单商2~4约束/总预算控制'),
        stage_row('阶段2：P0插队与单商2~4项约束后', s2_all, '插入3个P0(T10)，完成M01保底补齐(+1)、M05 P0挤占(-1)、M06/M15超4裁除(-3)'),
        stage_row('阶段3：全池¥150,000硬上限裁剪后（核定池）', s3_all, f"按效率比升序裁剪{len(RES['stage3_trimmed'])}项可选冗余项，核定总额≤¥150,000"),
        stage_row('阶段4a：合规正常商家即期可释放池（15家）', imm_all, '15家无未闭环违规商家，按Q1各任务验收节点正常兑付'),
        stage_row('阶段4b：P0合规商家冻结待解锁预留池（3家）', frz_all, 'M03/M05/M11共3家本期即期发放¥0；15天内P0验收通过后解冻预留额度'),
    ]
    write_table(wb, '预算裁剪前后对比汇总',
                '全池成长任务数量与激励预算四阶段核对对比表（硬上限 ¥150,000）',
                ['核算阶段', '任务总项数', '激励预算合计元', '相对¥150,000上限', '预期GMV增量合计元', '池综合效率比', '阶段口径与调整说明'],
                cmp_rows, [36, 12, 16, 18, 18, 14, 62])

    # Sheet 5: 约束调优与裁剪明细
    adj_rows = []
    for a in RES['stage2_adjustments'] + RES['stage3_trimmed']:
        adj_rows.append([
            a['stage'], a['mid'], a['tid'], a['tname'], a['adj_type'],
            f"{a['prio_score']:.2f}", a['incentive'], a['gmv_uplift'],
            f"{a['eff_ratio']:.2f}" if isinstance(a['eff_ratio'], (int, float)) else a['eff_ratio'],
            a['reason']
        ])
    write_table(wb, '约束调优与裁剪明细',
                f'阶段2单商约束调优与阶段3预算效率裁剪全量明细（共{len(adj_rows)}条记录）',
                ['调整阶段', '商家ID', '模板ID', '任务名称', '调整类型', '缺口优先分',
                 '激励预算元', '预期GMV增量元', '效率比', '调整依据说明'],
                adj_rows, [22, 8, 8, 28, 18, 12, 12, 14, 10, 62])

    # Sheet 6: 合规P0冻结与关键判例
    case_rows = [
        ['M03', 'P0合规冻结(抽检隐患未闭环)', '舒贝乐童行装备旗舰店(S/出行装备)',
         '命中抽检隐患QC-20251209-01(未闭环)，强制置顶T10(15天/¥0)并保留T05(48h揽收受限cap=95.5%)/T01/T06共4项；核定预留¥14,250全额冻结至P0复检闭环。'],
        ['M05', 'P0合规冻结+挤占第4项成长任务', '麦田芽辅食严选店(A/奶粉辅食)',
         '初选命中4项成长(T04/T03/T01/T02)叠加违规工单VIO-20251205-01(未闭环)；T10强制置顶第1位并挤占裁除最低优先T02，阶段3再按效率比2.60裁除T01，终留T10+T04+T03共3项，核定预留¥7,800全额冻结。'],
        ['M11', 'P0合规冻结(诱导好评返现)', '糖豆益智工坊(B/益智玩具)',
         '命中违规工单VIO-20251211-02(未闭环)，插入T10并保留T03/T02；阶段3按效率比2.17裁除T02后保留T10+T03共2项(受单商≥2项底线保护)，核定预留¥3,500冻结。'],
        ['M08/M13', '历史已闭环噪声对照(不冻结)', '轻羽柔护品牌店(A) / 舒芯纸品直营店(B)',
         'M08存在11-02已闭环违规工单VIO-20251018-01，M13存在11-29复检已闭环抽检记录QC-20251118-02；按GEN-07仅未闭环项触发P0，两家均正常生成任务并即期解锁激励(¥12,000 / ¥6,000)。'],
        ['M01', '单商<2项保底补齐+类目上限封顶', '棉朵优哺母婴官方旗舰店(S/奶粉辅食)',
         '仅CVR(5.25% vs 5.70%)正式触发T03(raw=5.85%受类目上限cap=5.80%封顶)，按GEN-05从未触发项中取次高相对缺口率复购率(5.13%)保底补齐T08，凑足2项(¥12,000)。'],
        ['M06', '单商>4项上限裁除+关键刚性保护', '安睡棉居旗舰店(A/婴童家居)',
         '6项成长指标全部触发(初选6项>4上限)，阶段2保留T05(关键刚性)+高优先T03/T01/T02共4项，裁除T04(1.72)/T06(1.71)；阶段3全池裁剪效率比低于2.60止步，最终保留4项。'],
        ['M02', '双指标受限类目合理上限(cap)', '云柔亲肤严选专营店(S/纸尿裤湿巾)',
         'CVR 5.35%+0.60%=5.95%受类目上限5.90%封顶；48h揽收率95.8%+2.0%=97.8%受类目上限97.5%封顶，体现GEN-03防失真封顶机制。'],
        ['全池裁剪', '全池¥150,000效率比截断线', '阶段3共裁剪14项可选边缘任务',
         f"阶段2预算¥{RES['pre_budget_total']:,}超限¥{RES['pre_budget_total']-POOL_BUDGET_CAP:,}，保护P0/关键刚性/2项底线后按效率比由0.64升序裁至2.60(第14项M05-T01)，裁省¥36,000使核定池落于¥{RES['post_budget_total']:,}(≤¥150,000，余量¥{POOL_BUDGET_CAP-RES['post_budget_total']:,})。"],
    ]
    write_table(wb, '合规P0冻结与关键判例',
                '重点合规冻结与规则边缘判例审计说明（8类判例）',
                ['涉及商家/范围', '判例类型', '主体对象', '规则触发路径与处置结论'],
                case_rows, [14, 28, 32, 82])

    # Sheet 7: 规则与口径说明
    cal_rows = [
        ['GEN-01 指标复算', '7项指标严格由附件01原始分子/分母复算，精度：动销/复购/48h/直播1位小数%，CTR/CVR2位小数%，新品数整数款', '附件01/05'],
        ['GEN-02 缺口匹配', '绝对缺口=max(0, 所属层级类目标杆-当前)；缺口≥触发门槛时命中；优先分=(绝对缺口÷门槛)×权重', '附件02/03/05'],
        ['GEN-03 SMART目标', '目标=min(类目合理上限cap, round(当前+max(缺口×阶梯系数, 最小步长)))，ROUND_HALF_UP', '附件02/03/05'],
        ['GEN-04 激励与GMV增量', '激励=round(基础激励×层级系数)；预期GMV增量=round(近90天GMV×弹性×((目标-当前)÷标杆))；效率比=GMV增量÷激励', '附件01/03/05'],
        ['GEN-05 单商2~4约束', '单商严格2~4项；<2项按相对缺口率补齐；>4项优先保P0与关键刚性(T05/T08)再按优先分保留Top4', '附件05'],
        ['GEN-06 预算硬上限', f"全池硬上限¥{POOL_BUDGET_CAP:,}（含冻结待解锁预留）；超限则从标准可选且商内>2项候选中按效率比升序裁剪", '附件05'],
        ['GEN-07 合规冻结', '未闭环违规工单或抽检隐患强制插入T10(P0/15天/¥0)并冻结正向激励直至验收闭环；已闭环记录不触发', '附件04/05'],
        ['全池校验和', f"初选{len(s1_all)}项(¥{sum(t['incentive'] for t in s1_all):,})→阶段2({len(s2_all)}项/¥{RES['pre_budget_total']:,})→核定{len(s3_all)}项(¥{RES['post_budget_total']:,})：即期¥{sum(t['incentive'] for t in imm_all):,}+冻结¥{sum(t['incentive'] for t in frz_all):,}", '本台账校验'],
    ]
    write_table(wb, '规则与口径说明', '指标公式、约束边界与数据血缘校验说明',
                ['口径项', '公式/定义与核对摘要', '依据来源'], cal_rows, [22, 86, 18])

    wb.save(os.path.join(DEL, '2026Q1商家成长任务包与预算分配台账.xlsx'))


def build_stats():
    s1_all = [t for v in RES['stage1_tasks'].values() for t in v[0]]
    s2_all = [t for v in RES['stage2_tasks'].values() for t in v]
    s3_all = [t for v in RES['stage3_tasks'].values() for t in v]
    p0_set = set(RES['p0_merchants'])
    imm_inc = sum(t['incentive'] for mid, ts in RES['stage3_tasks'].items() if mid not in p0_set for t in ts)
    frz_inc = sum(t['incentive'] for mid, ts in RES['stage3_tasks'].items() if mid in p0_set for t in ts)
    tot_gmv = sum(t['gmv_uplift'] for t in s3_all)

    capped_list = [
        dict(mid=t['mid'], tid=t['tid'], metric=t['metric'], cur=t['cur'],
             raw_target=t['raw_target'], cap=t['cap'], smart_target=t['smart_target'])
        for t in s3_all if t['capped']
    ]

    tpl_counts = {tpl['tid']: sum(1 for t in s3_all if t['tid'] == tpl['tid']) for tpl in TEMPLATES}
    tier_dist = {}
    for tier in TIERS:
        ms = [m['mid'] for m in MERCHANTS if m['tier'] == tier]
        ts = [t for mid in ms for t in RES['stage3_tasks'][mid]]
        tier_dist[tier] = dict(
            merchants=len(ms),
            tasks=len(ts),
            approved_incentive=sum(t['incentive'] for t in ts),
            expected_gmv_uplift=sum(t['gmv_uplift'] for t in ts),
        )

    merchants_out = {}
    for m in MERCHANTS:
        mid = m['mid']
        ts = RES['stage3_tasks'][mid]
        app_inc = sum(t['incentive'] for t in ts)
        is_p0 = mid in p0_set
        merchants_out[mid] = dict(
            name=m['name'], cat=m['cat'], tier=m['tier'], gmv_90d=m['gmv_90d'],
            metrics=m['metrics'],
            p0_frozen=is_p0,
            stage1_hits=len(RES['stage1_tasks'][mid][0]),
            stage2_count=len(RES['stage2_tasks'][mid]),
            stage3_count=len(ts),
            approved_incentive=app_inc,
            immediate_incentive=0 if is_p0 else app_inc,
            frozen_incentive=app_inc if is_p0 else 0,
            expected_gmv_uplift=sum(t['gmv_uplift'] for t in ts),
            tasks=[dict(
                pack_id=t['pack_id'], tid=t['tid'], metric=t['metric'],
                rigidity=t['rigidity'], source=t['source'],
                cur=t['cur'], bm=t['bm'], gap=t['gap'], prio_score=t['prio_score'],
                cap=t['cap'], raw_target=t['raw_target'], smart_target=t['smart_target'],
                capped=t['capped'], days=t['days'], deadline=t['deadline'],
                incentive=t['incentive'], gmv_uplift=t['gmv_uplift'], eff_ratio=t['eff_ratio'],
                payout_status=t['payout_status'],
            ) for t in ts]
        )

    return dict(
        tid=TID,
        scenario='棉朵BloomBaby严选开放平台 2026 Q1 商家成长任务包自动生成',
        anchor_date=ANCHOR_DATE,
        task_period=f'{Q1_START}~{Q1_END}',
        data_window=DATA_WINDOW,
        merchant_count=len(MERCHANTS),
        pool_budget_cap=POOL_BUDGET_CAP,
        stage_summary=dict(
            stage1_raw=dict(tasks=len(s1_all), budget=sum(t['incentive'] for t in s1_all),
                            gmv_uplift=sum(t['gmv_uplift'] for t in s1_all)),
            stage2_constrained=dict(tasks=len(s2_all), budget=RES['pre_budget_total'],
                                    gmv_uplift=sum(t['gmv_uplift'] for t in s2_all)),
            stage3_approved=dict(tasks=len(s3_all), budget=RES['post_budget_total'],
                                 remaining_cap=POOL_BUDGET_CAP - RES['post_budget_total'],
                                 gmv_uplift=tot_gmv,
                                 pool_roi=round(tot_gmv / RES['post_budget_total'], 2)),
            payout_split=dict(immediate_budget=imm_inc, frozen_reserve=frz_inc,
                              normal_merchants=len(MERCHANTS) - len(p0_set),
                              frozen_merchants=len(p0_set)),
        ),
        p0_merchants=RES['p0_merchants'],
        noise_closed_merchants=['M08', 'M13'],
        floor_supplemented=[a for a in RES['stage2_adjustments'] if a['adj_type'] == '不足2项保底补齐'],
        stage2_dropped=[a for a in RES['stage2_adjustments'] if '裁除' in a['adj_type']],
        stage3_trimmed=RES['stage3_trimmed'],
        capped_smart_targets=capped_list,
        template_counts=tpl_counts,
        tier_distribution=tier_dist,
        merchants=merchants_out,
    )


def main():
    generate_attachments()
    generate_deliverable()
    stats = build_stats()
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('generated attachments=5 deliverables=1 stats=', sp)
    print('stage_summary:', json.dumps(stats['stage_summary'], ensure_ascii=False))
    print('p0_merchants:', stats['p0_merchants'])
    print('template_counts:', stats['template_counts'])
    print('capped_smart_targets:', stats['capped_smart_targets'])


if __name__ == '__main__':
    main()
