#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037531724271414 配置客户触达策略（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby客户运营中心CRM专员，基准日2025-11-30（黑五收尾/网一前夕），
# 为2025-12-01~2026-01-31运营窗口（双12→圣诞→年货节）配置《客户触达策略矩阵配置表》：
# 6生命周期阶段 × 6触达渠道 = 36格策略矩阵（覆盖率准入→优先级评分→频控合并核算→
# 超限停格裁决→模板映射→成本预算→KPI核对），规则SM-01~08全部可由附件复算。
import json, os, sys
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

BASE_DATE = '2025-11-30'          # 配置基准日（黑五收尾/网一前夕）
WIN = '2025-12-01 ~ 2026-01-31'   # 策略生效窗口（双12→圣诞→年货节）

# ============ 1. 生命周期阶段（附件01 LDS-01~06，可运营客户池52,000人） ============
# (code, name, 定义, 判定规则, 人数, 客单价USD, 阶段价值分, 说明)
STAGES = [
 ('L1', '新客认知',   '注册/订阅≤30天且未产生首单',           '注册时间距基准日≤30天 AND 累计订单数=0',                8600, 66, 70, '首单转化窗口期，品牌认知建立中'),
 ('L2', '兴趣互动',   '未购但近30天有加购/收藏/高浏览行为',     '近30天加购≥1 OR 收藏≥1 OR 品类页浏览≥5次，且累计订单数=0', 6400, 70, 85, '购买意向最强的未购人群'),
 ('L3', '首购转化',   '首购后≤90天且累计订单=1',             '首单距今≤90天 AND 累计订单数=1',                      10200, 74, 90, '二单转化黄金90天'),
 ('L4', '复购培育',   '近12月订单2~3单且末次购买≤180天',       '近12月订单数∈{2,3} AND 末次购买距今≤180天',            14800, 78, 75, '稳定复购盘，品类扩展期'),
 ('L5', '忠诚会员',   '近12月订单≥4或LTV≥$300或铂金卡',       '近12月订单数≥4 OR LTV≥$300 OR 铂金卡会员',             7600, 96, 95, '高LTV核心资产，服务优先'),
 ('L6', '沉睡流失',   '末次互动>180天',                     '末次购买/互动距今>180天 AND 非新客',                    4400, 70, 35, '召回效率低，低成本渠道试探'),
]
TOTAL = sum(s[4] for s in STAGES)
assert TOTAL == 52000, TOTAL
STG = {s[0]: s for s in STAGES}

# ============ 2. 渠道主数据（附件02：单触成本/常规与大促周频控） ============
# (code, name, 单触成本USD, 常规周频控, 大促周频控, 渠道属性, 说明)
CHANNELS = [
 ('C1', '邮件EDM',       0.002, 2, 3, '广播',  '图文内容丰富，单触成本最低，适配教育/权益类内容'),
 ('C2', 'SMS短信',       0.025, 1, 1, '直达',  '打开率高，适合限时券与关键节点提醒；大促不加频防投诉'),
 ('C3', 'App Push',      0.004, 3, 4, '直达',  'App/PWA推送，行为触发型召回主渠道'),
 ('C4', '企微1v1',       0.080, 1, 2, '服务',  '专属客服一对一（人工+系统辅助），高价值客户专属'),
 ('C5', '企微社群',      0.010, 1, 2, '服务',  '社群运营，福利接龙/会员日活动'),
 ('C6', 'TikTok站内信',  0.012, 1, 1, '平台',  'TikTok Shop店铺消息，平台买家触达'),
]
CH = {c[0]: c for c in CHANNELS}

# ============ 3. 阶段×渠道 覆盖率% 与 渠道适配分（附件02矩阵） ============
# 覆盖率=该阶段客户中该渠道可触达占比（≥30%准入，SM-02）
COV = {
 'L1': {'C1': 58, 'C2': 41, 'C3': 33, 'C4': 12, 'C5': 9,  'C6': 18},
 'L2': {'C1': 62, 'C2': 48, 'C3': 42, 'C4': 15, 'C5': 12, 'C6': 24},
 'L3': {'C1': 71, 'C2': 55, 'C3': 47, 'C4': 22, 'C5': 16, 'C6': 31},
 'L4': {'C1': 74, 'C2': 58, 'C3': 51, 'C4': 28, 'C5': 22, 'C6': 35},
 'L5': {'C1': 78, 'C2': 62, 'C3': 56, 'C4': 45, 'C5': 38, 'C6': 40},
 'L6': {'C1': 44, 'C2': 30, 'C3': 21, 'C4': 8,  'C5': 5,  'C6': 12},
}
# 渠道适配分=渠道内容形态×阶段需求的适配度0-100（附件02专家评定表）
FIT = {
 'L1': {'C1': 75, 'C2': 55, 'C3': 60, 'C4': 30, 'C5': 25, 'C6': 45},
 'L2': {'C1': 70, 'C2': 60, 'C3': 65, 'C4': 35, 'C5': 30, 'C6': 50},
 'L3': {'C1': 72, 'C2': 68, 'C3': 70, 'C4': 55, 'C5': 45, 'C6': 55},
 'L4': {'C1': 70, 'C2': 65, 'C3': 72, 'C4': 60, 'C5': 58, 'C6': 50},
 'L5': {'C1': 68, 'C2': 62, 'C3': 70, 'C4': 85, 'C5': 80, 'C6': 48},
 'L6': {'C1': 72, 'C2': 60, 'C3': 50, 'C4': 25, 'C5': 18, 'C6': 40},
}

# ============ 4. 规则参数（附件03 SM-01~08） ============
COV_MIN = 30            # SM-02 覆盖率准入门槛%
COEF = {'P0': 1.0, 'P1': 0.6, 'P2': 0.3, 'P3': 0.0, 'N/A': 0.0}   # SM-04② 启用系数
CAP_NORMAL = 6          # SM-04④ 常规期合并频控上限（次/客户/周）
CAP_PROMO = 8           # SM-04⑥ 大促周合并频控上限
BUDGET_WINDOW = 11000   # SM-06 窗口期触达成本预算上限USD

def grade_of(score):
    if score >= 60: return 'P0'
    if score >= 40: return 'P1'
    if score >= 20: return 'P2'
    return 'P3'

# ============ 5. 36格策略矩阵计算 ============
cells = {}   # cells[(L,C)] = dict
for l, *_ in STAGES:
    for c in CH:
        cov = COV[l][c]
        fit = FIT[l][c]
        if cov < COV_MIN:
            cells[(l, c)] = dict(stage=l, ch=c, cov=cov, fit=fit, score=None,
                                 grade='N/A', coef=0.0, active=False, note='覆盖率<%d%%，不配置' % COV_MIN)
        else:
            score = round(STG[l][6] * fit / 100.0, 2)   # 阶段价值分×渠道适配分÷100
            g = grade_of(score)
            cells[(l, c)] = dict(stage=l, ch=c, cov=cov, fit=fit, score=score,
                                 grade=g, coef=COEF[g], active=COEF[g] > 0, note='')

def merged_intensity(l):
    """阶段合并触达强度=Σ启用格(渠道周频控×启用系数)（SM-04③）"""
    return round(sum(CH[c][3] * cells[(l, c)]['coef'] for c in CH), 2)

# ---- SM-04⑤ 超限停格裁决：格优先级分升序整格停用，直至合并强度≤上限 ----
verdicts = []
for l, *_ in STAGES:
    while merged_intensity(l) > CAP_NORMAL:
        cand = [cells[(l, c)] for c in CH if cells[(l, c)]['active']]
        cand.sort(key=lambda x: x['score'])
        victim = cand[0]
        victim['coef'] = 0.0
        victim['active'] = False
        victim['note'] = '超限停格：按格优先级分升序停用（合并强度%.2f>%.0f）' % (merged_intensity(l), CAP_NORMAL)
        verdicts.append(dict(stage=l, ch=victim['ch'], score=victim['score'],
                             after=merged_intensity(l)))

merged_normal = {l[0]: merged_intensity(l[0]) for l in STAGES}

# ---- 大促周口径：启用格按附件02"大促周频控"列执行（SM-04⑥），停用格不恢复 ----
def cell_times(l, c, promo=False):
    """计划周触达人次=阶段人数×覆盖率%×渠道周频控×启用系数（SM-06①）"""
    cell = cells[(l, c)]
    freq = CH[c][4] if promo else CH[c][3]
    return STG[l][4] * cell['cov'] / 100.0 * freq * cell['coef']

def cell_intensity(l, c, promo=False):
    cell = cells[(l, c)]
    freq = CH[c][4] if promo else CH[c][3]
    return round(freq * cell['coef'], 2)

merged_promo = {l[0]: round(sum(cell_intensity(l[0], c, True) for c in CH), 2) for l in STAGES}

# ---- 人次与成本（常规周/大促周） ----
def calc(promo=False):
    per_cell, by_stage, by_ch = {}, {l[0]: dict(times=0.0, cost=0.0) for l in STAGES}, {c: dict(times=0.0, cost=0.0) for c in CH}
    for (l, c), cell in cells.items():
        t = cell_times(l, c, promo)
        cost = round(t * CH[c][2], 4)
        per_cell[(l, c)] = dict(times=t, cost=cost)
        by_stage[l]['times'] += t; by_stage[l]['cost'] += cost
        by_ch[c]['times'] += t; by_ch[c]['cost'] += cost
    return per_cell, by_stage, by_ch

cell_normal, stage_normal, ch_normal = calc(False)
cell_promo, stage_promo, ch_promo = calc(True)
wk_normal_cost = round(sum(v['cost'] for v in stage_normal.values()), 2)
wk_promo_cost = round(sum(v['cost'] for v in stage_promo.values()), 2)
wk_normal_times = round(sum(v['times'] for v in stage_normal.values()), 1)
wk_promo_times = round(sum(v['times'] for v in stage_promo.values()), 1)
# 窗口期9周：常规5周(W1/W3/W5/W8/W9)+大促4周(W2双12/W4圣诞/W6-W7年货节)
WINDOW_COST = round(5 * wk_normal_cost + 4 * wk_promo_cost, 2)

# ============ 6. 内容模板库（附件04 MAP-01~23） ============
# (id, 名称, 适用阶段, 渠道, 内容类型, 券面额USD, 券门槛USD, 说明)
TEMPLATES = [
 ('MAP-01', '新人欢迎信',      'L1',   'C1', '内容型', 0,  0,  '品牌故事+热销品类导览+母婴内容专栏'),
 ('MAP-02', '新人首单券短信',   'L1',   'C2', '券型',   5,  50, '新人礼券限时7天'),
 ('MAP-03', '品类导览Push',    'L1',   'C3', '内容型', 0,  0,  '纸尿裤/喂养/出行三品类新手导航'),
 ('MAP-04', '加购召回提醒',     'L2',   'C1', '内容型', 0,  0,  '购物车清单+库存紧张提示'),
 ('MAP-05', '弃购限时券短信',   'L2',   'C2', '券型',   8,  55, '48小时限时召回券'),
 ('MAP-06', '心愿单降价Push',  'L2',   'C3', '内容型', 0,  0,  '收藏商品降价/补货通知'),
 ('MAP-07', '首购关怀指南',     'L3',   'C1', '内容型', 0,  0,  '商品使用教程+育儿知识+晒单引导'),
 ('MAP-08', '二单引导券短信',   'L3',   'C2', '券型',   10, 60, '首购后D14二单专享券'),
 ('MAP-09', '首购晒单Push',    'L3',   'C3', '互动型', 0,  0,  '晒单返双倍积分入口'),
 ('MAP-10', '会员日精选',       'L4',   'C1', '权益型', 0,  0,  '月度会员价+积分翻倍'),
 ('MAP-11', '沉睡预警券短信',   'L4/L6','C2', '券型',   8,  55, 'D60未购预警唤醒券'),
 ('MAP-12', '品类上新Push',    'L4',   'C3', '内容型', 0,  0,  '常购品类上新+关联品类推荐'),
 ('MAP-13', '店铺复购券站内信', 'L3/L4','C6', '券型',   5,  55, 'TikTok Shop店铺券提醒'),
 ('MAP-14', '大促优先购Push',  'L5',   'C3', '权益型', 0,  0,  '双12/年货节优先购码+早鸟价'),
 ('MAP-15', '生日礼遇企微',     'L5',   'C4', '权益型', 12, 80, '生日礼券+专属客服通道'),
 ('MAP-16', '会员福利社群',     'L5',   'C5', '互动型', 0,  0,  '每周福利接龙+会员日秒杀'),
 ('MAP-17', '流失挽回信',       'L6',   'C1', '券型',   8,  50, '"我们想念你"回归券+新品简报'),
 ('MAP-18', '最后机会短信',     'L6',   'C2', '券型',   10, 50, '72小时稀缺性收口券'),
 ('MAP-19', '通用节日问候邮件', '全阶段','C1', '内容型', 0,  0, 'P0格备用：节日节点问候+品牌内容'),
 ('MAP-20', '通用大促通知Push','全阶段','C3', '内容型', 0,  0, 'P0格备用：大促爆发提醒'),
 ('MAP-21', '通用关怀企微',     '全阶段','C4', '服务型', 0,  0, 'P0格备用：专属客服关怀'),
 ('MAP-22', '通用活动社群',     '全阶段','C5', '互动型', 0,  0, 'P0格备用：社群活动同步'),
 ('MAP-23', '通用提醒短信',     '全阶段','C2', '内容型', 0,  0, 'P0格备用：关键节点文字提醒'),
]
TMAP = {t[0]: t for t in TEMPLATES}
# 启用格→(主模板, 备模板或None)。P0格要求主+备（SM-05②）
CELL_TPL = {
 ('L1', 'C1'): ('MAP-01', None), ('L1', 'C2'): ('MAP-02', None), ('L1', 'C3'): ('MAP-03', None),
 ('L2', 'C1'): ('MAP-04', None), ('L2', 'C2'): ('MAP-05', None), ('L2', 'C3'): ('MAP-06', None),
 ('L3', 'C1'): ('MAP-07', 'MAP-19'), ('L3', 'C2'): ('MAP-08', 'MAP-23'), ('L3', 'C3'): ('MAP-09', 'MAP-20'),
 ('L4', 'C1'): ('MAP-10', None), ('L4', 'C2'): ('MAP-11', None), ('L4', 'C3'): ('MAP-12', None), ('L4', 'C6'): ('MAP-13', None),
 ('L5', 'C3'): ('MAP-14', 'MAP-20'), ('L5', 'C4'): ('MAP-15', 'MAP-21'), ('L5', 'C5'): ('MAP-16', 'MAP-22'),
 ('L6', 'C1'): ('MAP-17', None), ('L6', 'C2'): ('MAP-18', None),
}

# ---- 券政策合规核验（CP-01/02） ----
coupon_checks = []
for t in TEMPLATES:
    tid, tname, stg, ch, ctype, face, thr, desc = t
    if face <= 0:
        continue
    for l in stg.split('/'):
        if l == '全阶段':
            continue
        cap = STG[l][5] * 0.15      # 面额上限=客单价×15%
        floor = STG[l][5] * 0.70    # 门槛下限=客单价×70%
        coupon_checks.append(dict(tpl=tid, stage=l, face=face, thr=thr,
                                  cap=round(cap, 2), floor=round(floor, 2),
                                  ok=(face <= cap + 1e-9 and thr >= floor - 1e-9)))

# ---- 打印核对 ----
print('== 36格矩阵 ==')
for l, *_ in STAGES:
    row = []
    for c in CH:
        cell = cells[(l, c)]
        row.append('%s:%s' % (c, cell['grade'] if cell['grade'] == 'N/A' else '%s(%.2f)' % (cell['grade'], cell['score'])))
    print(l, ' '.join(row))
print('合并强度常规:', merged_normal)
print('合并强度大促:', merged_promo)
print('裁决:', verdicts)
for l in merged_normal:
    print(l, '常规强度', merged_normal[l], '大促强度', merged_promo[l],
          '常规人次', round(stage_normal[l]['times'], 1), '成本$%.2f' % stage_normal[l]['cost'],
          '大促人次', round(stage_promo[l]['times'], 1), '成本$%.2f' % stage_promo[l]['cost'])
print('常规周: 人次%.1f 成本$%.2f | 大促周: 人次%.1f 成本$%.2f | 窗口期$%.2f' %
      (wk_normal_times, wk_normal_cost, wk_promo_times, wk_promo_cost, WINDOW_COST))
print('券核验:', [(x['tpl'], x['stage'], x['ok']) for x in coupon_checks], 'ALL OK=', all(x['ok'] for x in coupon_checks))

# ============ 7. 附件01 生命周期阶段定义与分池数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '阶段定义与分池'
write_title(ws, '棉朵BloomBaby · 附件01 客户生命周期阶段定义与分池数据（基准日%s，可运营客户池52,000人）' % BASE_DATE, 9)
ws.append([])
hdr = ['规则编号', '阶段代码', '阶段名称', '定义', '判定规则', '人数(人)', '占池比', '客单价均值(USD)', '阶段价值分(0-100)', '阶段说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for i, s in enumerate(STAGES, 1):
    ws.append(['LDS-%02d' % i, s[0], s[1], s[2], s[3], s[4], '%.1f%%' % (s[4] / TOTAL * 100), s[5], s[6], s[7]])
autowidth(ws, [9, 9, 12, 34, 46, 10, 8, 14, 14, 30])
wrap_all(ws, ws.max_row - len(STAGES) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('客户池口径', '可运营客户池=独立站Shopify会员+TikTok Shop买家+邮件订阅用户去重合计52,000人；Amazon买家数据受平台限制不可触达，不在本池范围'),
 ('互斥与优先级', '6阶段互斥且穷尽客户池；判定优先级：沉睡流失>忠诚会员>复购培育>首购转化>兴趣互动>新客认知（先满足高阶规则者归入对应阶段）'),
 ('阶段价值分', '阶段价值分=该阶段客户推进至下一阶段的边际转化价值综合评定（0-100），为SM-03优先级评分的阶段侧输入；评分由CRM团队与数据团队联合评定并锁定'),
 ('客单价均值', '近12月成交客单价均值（USD），用于券面额/门槛合规（CP-01/02）与成本测算'),
]:
    ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_生命周期阶段定义与分池数据.xlsx')); print('att01 done')

# ============ 8. 附件02 触达渠道能力与覆盖矩阵 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道主数据'
write_title(ws, '棉朵BloomBaby · 附件02 触达渠道能力与覆盖矩阵（监测口径%s）' % BASE_DATE, 8)
ws.append([])
hdr = ['渠道代码', '渠道名称', '单触成本(USD)', '常规周频控(次/客户/周)', '大促周频控(次/客户/周)', '渠道属性', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in CHANNELS:
    ws.append([c[0], c[1], c[2], c[3], c[4], c[5], c[6]])
autowidth(ws, [9, 14, 13, 20, 20, 9, 52])
wrap_all(ws, 3)

ws2 = wb.create_sheet('阶段×渠道覆盖率')
write_title(ws2, '附件02-表2 阶段×渠道覆盖率矩阵（客户可触达占比%，SM-02准入依据）', 8)
ws2.append([])
hdr2 = ['阶段'] + [c[1] + '(' + c[0] + ')' for c in CHANNELS] + ['可用渠道数']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for s in STAGES:
    l = s[0]
    n_ok = sum(1 for c in CH if COV[l][c] >= COV_MIN)
    ws2.append(['%s %s' % (l, s[1])] + [COV[l][c] for c in CH] + [n_ok])
autowidth(ws2, [16, 12, 12, 12, 12, 12, 14, 11])
wrap_all(ws2, 3)

ws3 = wb.create_sheet('渠道适配分')
write_title(ws3, '附件02-表3 渠道适配分矩阵（渠道内容形态×阶段需求适配度0-100，SM-03评分输入）', 8)
ws3.append([])
hdr3 = ['阶段'] + [c[1] + '(' + c[0] + ')' for c in CHANNELS]
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
for s in STAGES:
    ws3.append(['%s %s' % (s[0], s[1])] + [FIT[s[0]][c] for c in CH])
autowidth(ws3, [16, 12, 12, 12, 12, 12, 14])
wrap_all(ws3, 3)
ws4 = wb.create_sheet('口径说明')
ws4.append(['说明项', '内容']); style_header(ws4, 1, 2)
for a, b in [
 ('覆盖率口径', '阶段×渠道覆盖率=该阶段客户中该渠道可触达（已订阅/已授权/已绑定）占比；覆盖率<%d%%判定"不配置"（N/A），不参与优先级评分与触达计划' % COV_MIN),
 ('适配分口径', '渠道适配分=渠道内容形态与阶段运营需求的适配度（0-100），由CRM团队按渠道属性×阶段内容需求评定；与阶段价值分共同决定SM-03优先级分'),
 ('频控口径', '渠道周频控上限=该渠道对同一客户每周最大营销触达次数，分常规周/大促周两列（大促周口径仅双12/圣诞/年货节4个周次生效，见附件05日历）；服务类消息（物流/售后/订单通知）不计入营销频控'),
 ('成本口径', '单触成本=每次成功触达的通道成本；企微1v1含人工坐席分摊成本$0.080/次'),
]:
    ws4.append([a, b])
autowidth(ws4, [16, 110]); wrap_all(ws4, 2)
wb.save(os.path.join(ATT, '附件02_触达渠道能力与覆盖矩阵.xlsx')); print('att02 done')

# ============ 9. 附件03 触达策略配置规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '配置规则SM-01~08'
write_title(ws, '棉朵BloomBaby · 附件03 触达策略配置规则（SM-01~08，本次配置唯一判定依据）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '规则内容/公式', '处置/参数']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['SM-01', '矩阵维度', '策略矩阵=6生命周期阶段（L1~L6，附件01）×6触达渠道（C1~C6，附件02）=36格；每格输出优先级、启用系数、映射模板与计划触达人次', '36格策略矩阵'],
 ['SM-02', '渠道准入', '阶段×渠道覆盖率≥30%→该格进入优先级评分；覆盖率<30%→判定"N/A不配置"，不参与评分与触达计划', '覆盖率门槛30%'],
 ['SM-03', '优先级评分', '格优先级分=阶段价值分（附件01）×渠道适配分（附件02表3）÷100，保留2位小数；分级：≥60→P0必发，40~59.99→P1推荐，20~39.99→P2可选，<20→P3不配置', 'P0/P1/P2/P3四级'],
 ['SM-04', '频控与启停', '①格启用系数：P0=1.0、P1=0.6、P2=0.3、P3/N/A=0；②格触达强度=渠道周频控×启用系数；③阶段合并触达强度=Σ启用格触达强度；④常规期合并上限≤6次/客户/周；⑤超限处理：阶段合并强度>6→按格优先级分升序逐格整格停用（系数置0），每停一格即重算，直至≤6；⑥大促周（附件05标注周次）启用格按附件02「大促周频控」列执行，合并上限放宽至≤8，已停用格不自动恢复', '常规6次/大促8次'],
 ['SM-05', '模板映射', '①每个启用格必须映射≥1个内容模板（附件04），模板适用阶段须覆盖该格阶段、渠道须一致；②P0格须映射主模板+备用模板（备用可为"全阶段"通用模板）；③券型模板须同时通过券政策核验（CP-01/02）', '模板映射表'],
 ['SM-06', '成本与预算', '①格计划周触达人次=阶段人数×覆盖率%×渠道周频控×启用系数（人次为渠道触达次数口径，同一客户多渠道不重复去重）；②格周触达成本=人次×渠道单触成本；③窗口期总预算≤$11,000（9周：常规5周+大促4周）', '预算$11,000'],
 ['SM-07', '发送时段', '营销触达仅允许北京时间9:00-21:00；大促爆发日（12-12/12-25/01-10）放宽至8:00-23:00；企微1v1服务类消息不受时段限制', '时段窗口'],
 ['SM-08', '豁免与退订', '①服务类消息（物流/售后/订单通知）不计入营销频控不占格；②任一渠道退订客户全渠道停发30天；③铂金卡客户可申请"仅企微1v1"白名单，启用后其余渠道格对该客户不生效', '豁免清单'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [10, 16, 110, 18])
wrap_all(ws, ws.max_row - len(rules) + 1)
ws2 = wb.create_sheet('券政策')
ws2.append(['规则编号', '规则名称', '规则内容', '适用范围']); style_header(ws2, 1, 4)
for a, b, c, d in [
 ('CP-01', '券面额上限', '券型模板券面额≤适用阶段客单价均值×15%', '全部券型模板'),
 ('CP-02', '券使用门槛', '券须设最低消费门槛，门槛≥适用阶段客单价均值×70%', '全部券型模板'),
 ('CP-03', '券有效期', '常规券有效期≤7天；最后机会券≤72小时；生日礼券≤30天', '全部券型模板'),
]:
    ws2.append([a, b, c, d])
autowidth(ws2, [10, 16, 80, 18])
wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_触达策略配置规则.xlsx')); print('att03 done')

# ============ 10. 附件04 内容模板库与券政策 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '内容模板库'
write_title(ws, '棉朵BloomBaby · 附件04 内容模板库与券政策（MAP-01~23）', 8)
ws.append([])
hdr = ['模板ID', '模板名称', '适用阶段', '渠道', '内容类型', '券面额(USD)', '券门槛(USD)', '模板说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for t in TEMPLATES:
    ws.append([t[0], t[1], t[2], '%s(%s)' % (CH[t[3]][1], t[3]), t[4], t[5] if t[5] else '—', ('满$%d可用' % t[6]) if t[6] else '—', t[7]])
autowidth(ws, [9, 18, 9, 15, 9, 11, 12, 40])
wrap_all(ws, ws.max_row - len(TEMPLATES) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('模板适用口径', '"适用阶段"为精确阶段码（L1~L6）、"L4/L6"双阶段或"全阶段"通用；启用格映射时适用阶段须覆盖该格阶段（L4/L6型模板可同时服务两个阶段格）'),
 ('主备模板口径', 'P0格须映射主模板+备用模板；备用模板可为同渠道"全阶段"通用模板，用于主模板物料未就绪时的降级发送'),
 ('券字段口径', '券面额/券门槛仅券型模板有效，须满足CP-01/02；内容型/权益型/互动型/服务型模板不挂券'),
]:
    ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_内容模板库与券政策.xlsx')); print('att04 done')

# ============ 11. 附件05 运营日历与目标KPI ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '运营日历'
write_title(ws, '棉朵BloomBaby · 附件05 运营日历与目标KPI（策略生效窗口%s）' % WIN, 5)
ws.append([])
hdr = ['周次', '日期范围', '周期类型', '业务节点', '频控口径']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
cal = [
 ('W1', '2025-12-01~12-07', '常规期', '双12蓄水期（预售种草）', '合并≤6次/客户/周'),
 ('W2', '2025-12-08~12-14', '大促周', '双12爆发（12-12爆发日）', '合并≤8次/客户/周，渠道按大促频控执行'),
 ('W3', '2025-12-15~12-21', '常规期', '圣诞预热', '合并≤6次/客户/周'),
 ('W4', '2025-12-22~12-28', '大促周', '圣诞大促（12-25爆发日）', '合并≤8次/客户/周，渠道按大促频控执行'),
 ('W5', '2025-12-29~2026-01-04', '常规期', '年货节预热启动', '合并≤6次/客户/周'),
 ('W6', '2026-01-05~01-11', '大促周', '年货节启动（01-10爆发日）', '合并≤8次/客户/周，渠道按大促频控执行'),
 ('W7', '2026-01-12~01-18', '大促周', '年货节持续期', '合并≤8次/客户/周，渠道按大促频控执行'),
 ('W8', '2026-01-19~01-25', '常规期', '年货节收尾', '合并≤6次/客户/周'),
 ('W9', '2026-01-26~01-31', '常规期', '月末复盘与2月排期', '合并≤6次/客户/周'),
]
for r in cal:
    ws.append(list(r))
autowidth(ws, [7, 22, 9, 26, 34])
wrap_all(ws, ws.max_row - len(cal) + 1)
ws2 = wb.create_sheet('目标与KPI')
ws2.append(['指标', '目标值', '口径说明', '考核窗口']); style_header(ws2, 1, 4)
kpi = [
 ('矩阵覆盖完整性', '36格全部给出优先级判定', 'N/A判定亦视为已判定', '配置交付'),
 ('P0格模板映射', 'P0格100%映射主+备模板', 'SM-05②', '配置交付'),
 ('启用格模板覆盖', '启用格100%映射主模板', 'SM-05①', '配置交付'),
 ('常规期合并频控', '全部6阶段合并触达强度≤6', 'SM-04④，超限须按⑤裁决', '常规5周'),
 ('大促周合并频控', '全部6阶段合并触达强度≤8', 'SM-04⑥', '大促4周'),
 ('窗口期触达成本', '≤$11,000', 'SM-06③，9周合计', '2025-12-01~2026-01-31'),
 ('券政策合规', '启用券型模板100%通过CP-01/02', '面额≤客单×15%、门槛≥客单×70%', '配置交付'),
]
for r in kpi:
    ws2.append(list(r))
autowidth(ws2, [20, 26, 44, 22])
wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_运营日历与目标KPI.xlsx')); print('att05 done')

# ============ 12. 交付物《客户触达策略矩阵配置表.xlsx》 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '阶段×渠道策略矩阵'
write_title(ws, '棉朵BloomBaby · 客户触达策略矩阵配置表 · Sheet1 阶段×渠道策略矩阵（配置基准日%s，窗口%s）' % (BASE_DATE, WIN), 9)
ws.append([])
hdr = ['阶段'] + [c[1] for c in CHANNELS] + ['合并强度(常规)', '合并强度(大促周)', '判定']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in STAGES:
    l = s[0]
    row = ['%s %s(%s人)' % (l, s[1], format(s[4], ','))]
    for c in CH:
        cell = cells[(l, c)]
        if cell['grade'] == 'N/A':
            row.append('N/A(覆盖%d%%)' % cell['cov'])
        else:
            tpl = CELL_TPL.get((l, c))
            tpl_s = TMAP[tpl[0]][1] if tpl and cell['active'] else '停用'
            row.append('%s %.2f分 系数%.1f →%s' % (cell['grade'], cell['score'], cell['coef'], tpl_s))
    row += [merged_normal[l], merged_promo[l], '合规' if merged_normal[l] <= CAP_NORMAL and merged_promo[l] <= CAP_PROMO else '超限']
    ws.append(row)
autowidth(ws, [20, 26, 26, 26, 26, 26, 26, 14, 14, 8])
wrap_all(ws, ws.max_row - len(STAGES) + 1)

ws2 = wb.create_sheet('优先级评分明细')
write_title(ws2, '客户触达策略矩阵配置表 · Sheet2 优先级评分明细（SM-02/03：覆盖准入→格优先级分→分级）', 12)
ws2.append([])
hdr2 = ['阶段', '渠道', '覆盖率%', '准入判定(SM-02)', '阶段价值分', '渠道适配分', '格优先级分', '分级', '启用系数', '格触达强度', '裁决记录', '主/备模板']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for s in STAGES:
    l = s[0]
    for c in CH:
        cell = cells[(l, c)]
        tpl = CELL_TPL.get((l, c))
        tpl_s = ''
        if tpl and cell['active']:
            tpl_s = TMAP[tpl[0]][1] + (('/' + TMAP[tpl[1]][1]) if tpl[1] else '')
        ws2.append(['%s %s' % (l, s[1]), '%s %s' % (CH[c][1], c), cell['cov'],
                    '准入' if cell['grade'] != 'N/A' else 'N/A(<%d%%)' % COV_MIN,
                    STG[l][6], cell['fit'], cell['score'] if cell['score'] is not None else '—',
                    cell['grade'], cell['coef'], cell_intensity(l, c, False),
                    cell['note'] if cell['note'] else '—', tpl_s if tpl_s else '—'])
autowidth(ws2, [14, 16, 9, 13, 11, 11, 11, 7, 9, 11, 34, 26])
wrap_all(ws2, ws2.max_row - 36 + 1)

ws3 = wb.create_sheet('频控合并核算')
write_title(ws3, '客户触达策略矩阵配置表 · Sheet3 频控合并核算与超限裁决（SM-04）', 10)
ws3.append([])
hdr3 = ['阶段', '格数(启用/停用/N-A)', '合并强度(常规)', '上限(常规)', '判定', '超限裁决(停用格升序)', '合并强度(大促周)', '上限(大促周)', '判定', '说明']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
for s in STAGES:
    l = s[0]
    n_act = sum(1 for c in CH if cells[(l, c)]['active'])
    n_stop = sum(1 for c in CH if cells[(l, c)]['grade'] != 'N/A' and not cells[(l, c)]['active'] and cells[(l, c)]['score'] is not None and cells[(l, c)]['score'] >= 0 and cells[(l, c)]['coef'] == 0 and '超限' in cells[(l, c)]['note'])
    n_na = sum(1 for c in CH if cells[(l, c)]['grade'] == 'N/A')
    v = [x for x in verdicts if x['stage'] == l]
    v_s = '→'.join('%s(%.2f)' % (CH[x['ch']][1], x['score']) for x in v) if v else '—'
    ws3.append(['%s %s' % (l, s[1]), '%d/%d/%d' % (n_act, n_stop, n_na), merged_normal[l], CAP_NORMAL,
                '合规' if merged_normal[l] <= CAP_NORMAL else '超限', v_s,
                merged_promo[l], CAP_PROMO, '合规' if merged_promo[l] <= CAP_PROMO else '超限',
                '启用格按附件02大促周频控执行(SM-04⑥)'])
autowidth(ws3, [14, 15, 13, 10, 7, 40, 14, 11, 7, 34])
wrap_all(ws3, ws3.max_row - len(STAGES) + 1)

ws4 = wb.create_sheet('渠道负载与成本')
write_title(ws4, '客户触达策略矩阵配置表 · Sheet4 渠道负载与成本核算（SM-06，常规周口径）', 9)
ws4.append([])
hdr4 = ['渠道', '启用格数', '周触达人次', '单触成本(USD)', '周触达成本(USD)', '大促周人次', '大促周成本(USD)', '成本占比%', '说明']
ws4.append(hdr4); style_header(ws4, ws4.max_row, len(hdr4))
for c in CH:
    n_act = sum(1 for l in COV if cells[(l, c)]['active'])
    ws4.append(['%s %s' % (CH[c][1], c), n_act, round(ch_normal[c]['times'], 1), CH[c][2],
                round(ch_normal[c]['cost'], 2), round(ch_promo[c]['times'], 1), round(ch_promo[c]['cost'], 2),
                round(ch_normal[c]['cost'] / wk_normal_cost * 100, 1), CH[c][5]])
ws4.append(['合计', sum(1 for k, v in cells.items() if v['active']), wk_normal_times, '—',
            wk_normal_cost, wk_promo_times, wk_promo_cost, 100.0, '窗口期9周=常规5周+大促4周'])
autowidth(ws4, [16, 9, 13, 13, 15, 13, 15, 10, 40])
wrap_all(ws4, ws4.max_row - len(CHANNELS) - 1 + 1)

ws5 = wb.create_sheet('汇总与KPI核对')
write_title(ws5, '客户触达策略矩阵配置表 · Sheet5 汇总与KPI核对（附件05口径）', 3)
ws5.append([])
ws5.append(['指标', '数值/判定', '口径说明']); style_header(ws5, ws5.max_row, 3)
n_p0 = sum(1 for k, v in cells.items() if v['grade'] == 'P0')
n_p1 = sum(1 for k, v in cells.items() if v['grade'] == 'P1')
n_p2 = sum(1 for k, v in cells.items() if v['grade'] == 'P2')
n_p3 = sum(1 for k, v in cells.items() if v['grade'] == 'P3')
n_na = sum(1 for k, v in cells.items() if v['grade'] == 'N/A')
n_act = sum(1 for k, v in cells.items() if v['active'])
rows5 = [
 ('客户池规模', '52,000人', '附件01 LDS-01~06合计'),
 ('矩阵格数', '36格=6阶段×6渠道', 'SM-01'),
 ('优先级分布', 'P0=%d / P1=%d / P2=%d / P3=%d / N/A=%d' % (n_p0, n_p1, n_p2, n_p3, n_na), 'SM-02/03'),
 ('超限裁决', 'L3停TikTok站内信(49.5)；L5停TikTok站内信(45.6)+SMS(58.9)+邮件EDM(64.6)', 'SM-04⑤按格优先级分升序整格停用'),
 ('启用格数', '%d格（停用%d格/N-A %d格）' % (n_act, 36 - n_act - n_na, n_na), 'SM-04⑤裁决后'),
 ('合并触达强度(常规)', 'L1=%.1f L2=%.1f L3=%.1f L4=%.1f L5=%.1f L6=%.1f' % tuple(merged_normal[l] for l in ['L1', 'L2', 'L3', 'L4', 'L5', 'L6']), 'SM-04③，全部≤6'),
 ('合并触达强度(大促周)', 'L1=%.1f L2=%.1f L3=%.1f L4=%.1f L5=%.1f L6=%.1f' % tuple(merged_promo[l] for l in ['L1', 'L2', 'L3', 'L4', 'L5', 'L6']), 'SM-04⑥，全部≤8'),
 ('常规周触达人次', format(wk_normal_times, ',') + '人次', 'SM-06①渠道触达次数口径'),
 ('常规周触达成本', '$' + format(wk_normal_cost, ',.2f'), 'SM-06②'),
 ('大促周触达人次', format(wk_promo_times, ',') + '人次', '启用格按大促周频控执行后'),
 ('大促周触达成本', '$' + format(wk_promo_cost, ',.2f'), '启用格按大促周频控执行后'),
 ('窗口期总成本', '$' + format(WINDOW_COST, ',.2f'), '5常规周×$%.2f+4大促周×$%.2f' % (wk_normal_cost, wk_promo_cost)),
 ('KPI-预算', '达标（$%.0f≤$11,000，利用率%.1f%%）' % (WINDOW_COST, WINDOW_COST / BUDGET_WINDOW * 100), '附件05'),
 ('KPI-频控', '达标（常规6阶段≤6、大促6阶段≤8）', '附件05'),
 ('KPI-模板覆盖', '达标（启用格%d/100%%映射主模板，P0格%d个全部主+备）' % (n_act, sum(1 for k, v in cells.items() if v['grade'] == 'P0' and v['active'])), 'SM-05'),
 ('KPI-券合规', '达标（%d个券型模板×阶段核验全部通过CP-01/02）' % len(coupon_checks), 'CP-01/02'),
]
for r in rows5:
    ws5.append(list(r))
autowidth(ws5, [22, 66, 40])
wrap_all(ws5, 3)
wb.save(os.path.join(DEL, '客户触达策略矩阵配置表.xlsx')); print('deliverable done')

# ============ 13. stats.json（关键数字自洽证据） ============
stats = dict(
    pool=TOTAL, stages={s[0]: dict(name=s[1], num=s[4], aov=s[5], value=s[6]) for s in STAGES},
    cells={'%s|%s' % k: dict(cov=v['cov'], fit=v['fit'], score=v['score'], grade=v['grade'],
                             coef=v['coef'], active=v['active']) for k, v in cells.items()},
    grade_dist=dict(P0=n_p0, P1=n_p1, P2=n_p2, P3=n_p3, NA=n_na),
    merged_normal=merged_normal, merged_promo=merged_promo,
    verdicts=verdicts,
    times_normal_by_stage={l: round(stage_normal[l]['times'], 1) for l in stage_normal},
    cost_normal_by_stage={l: round(stage_normal[l]['cost'], 2) for l in stage_normal},
    times_promo_by_stage={l: round(stage_promo[l]['times'], 1) for l in stage_promo},
    cost_promo_by_stage={l: round(stage_promo[l]['cost'], 2) for l in stage_promo},
    by_ch_normal={c: dict(times=round(ch_normal[c]['times'], 1), cost=round(ch_normal[c]['cost'], 2)) for c in CH},
    wk_normal_times=wk_normal_times, wk_normal_cost=wk_normal_cost,
    wk_promo_times=wk_promo_times, wk_promo_cost=wk_promo_cost,
    window_cost=WINDOW_COST, budget=BUDGET_WINDOW,
    coupon_checks=coupon_checks, coupon_all_ok=all(x['ok'] for x in coupon_checks),
    cell_tpl={'%s|%s' % k: v for k, v in CELL_TPL.items()},
    active_cells=n_act,
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
