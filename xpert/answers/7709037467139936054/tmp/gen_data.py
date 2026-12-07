#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037467139936054 评估违规影响范围（P2 meta_hit=false）
# 场景：棉朵BloomBaby 品牌侧单链接违规波及面评估——同款/同供应商/同类目/历史关联四维扩散，
#       直接/间接/疑似三级波及 + 风险等级分级 + 处置优先级（商品/SKU 维度，非舆情维度）。
#       违规发生在棉朵自有渠道（天猫国际旗舰店），波及跨天猫/京东/Amazon/独立站/TikTok。
# 全部关键数字由本脚本重算并断言：链接数/SKU数/相似度阈值/风险分级/历史窗口/处置时限。

import json
import os
import sys
from collections import OrderedDict
from datetime import date, timedelta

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

TID = '7709037467139936054'
CASE_ID = 'GV-2025-1105-017'
CASE_DATE = date(2025, 11, 5)          # 平台判定日
REPORT_DEADLINE = CASE_DATE + timedelta(hours=48)   # 内部报告SLA → 2025-11-07
P0_DEADLINE = CASE_DATE + timedelta(hours=24)       # 平台整改窗口 → 2025-11-06
P1_DEADLINE = CASE_DATE + timedelta(hours=72)       # → 2025-11-08
RULE_VERSION = '波及面评估规则 v2.3（2025-10-01生效）'

# ---------- 案件信息（附件01） ----------
CASE = OrderedDict([
    ('案件编号', CASE_ID),
    ('判定时间', '2025-11-05 10:00'),
    ('平台/店铺', '天猫国际 · 棉朵旗舰店'),
    ('违规链接', 'L-8842「棉朵BloomBaby二类婴儿洗发沐浴露BS-300 200ml×3瓶装」'),
    ('违规SKU', 'BS-300'),
    ('违规类型', '虚假宣传/功效宣称违规'),
    ('违规内容', '宣称「医用级配方」「0添加」「不含SLS/SLES」「敏感肌专用」，'
                '成分表含SLES且无医学检测报告支撑'),
    ('发现方式', '天猫国际巡检+用户举报双触发'),
    ('平台时限', '天猫国际规则要求24小时内整改（下架或修改宣称），逾期扣分'),
    ('内部SLA', '48小时内输出《违规波及面评估报告》'),
])

# ---------- 同款链接清单（附件01）：BS-300 全部在售链接 7 个 ----------
# (链接ID, 渠道/店铺, 规格, 状态, 波及备注)
BS300_LINKS = [
    ('L-8842', '天猫国际·棉朵旗舰店', '200ml×3瓶', '在售', '违规链接本体'),
    ('L-8851', '天猫国际·棉朵旗舰店', '100ml×2瓶', '在售', '同款规格变体'),
    ('L-8903', '天猫国际·棉朵旗舰店', '500ml×1瓶', '在售', '同款规格变体'),
    ('L-9017', '京东国际·棉朵自营旗舰', '200ml×3瓶', '在售', '同款跨店铺'),
    ('AMZ-BS300-US', 'Amazon US·棉朵自营', '200ml×3瓶', '在售', '同款跨渠道'),
    ('BB-WEB-300', '独立站Shopify·棉朵BloomBaby官网', '200ml/500ml变体页', '在售', '同款跨渠道（变体页算1链）'),
    ('TT-BS300-US', 'TikTok Shop US·棉朵美区店', '200ml×3瓶', '在售', '同款跨渠道（英文"medical-grade"宣称）'),
]
DIRECT_LINKS = len(BS300_LINKS)          # 7
DIRECT_SKUS = 1                          # BS-300 本体

# ---------- SKU 波及矩阵（附件02/03） ----------
# (SKU, 品名, 类目, 供应商, 在售链接数, 波及层级, 宣称相似度, 关键宣称, 命中特征)
SKU_ROWS = [
    ('BS-300', '二类婴儿洗发沐浴露', '婴童洗护', 'SUP-07', DIRECT_LINKS, '直接', '—（违规本体）',
     '医用级配方·0添加·不含SLS/SLES·敏感肌专用', '违规宣称画像本体'),
    ('BS-310', '二类婴儿洗发沐浴露（大规格400ml）', '婴童洗护', 'SUP-07', 4, '间接', 68,
     '温和低敏·植物提取·不含SLES·婴幼儿适用', '不含SLES/低敏/婴幼儿适用/温和'),
    ('FW-80', '婴儿纯水湿巾80抽×6', '清洁护理', 'SUP-07', 3, '间接', 58,
     '纯水配方·0酒精·无香精', '0添加类/无刺激（词面）'),
    ('BS-320', '新生儿泡泡浴', '婴童洗护', 'SUP-09', 3, '间接', 74,
     '新生儿专用·0添加香精·无泪配方·低敏', '0添加/低敏/婴幼儿适用/无刺激'),
    ('CM-50', '纸尿裤护臀膏', '清洁护理', 'SUP-12', 2, '间接', 85,
     '医用级凡士林·0添加·低敏·婴幼儿适用', '医用级/0添加/低敏/婴幼儿适用'),
    ('LB-80', '婴儿润肤乳', '婴童洗护', 'SUP-15', 3, '疑似', 48,
     '温和保湿·无酒精', '无刺激（弱命中）'),
    ('NB-DB01', '纸尿裤（日用/夜用/拉拉裤）', '母婴耗材', 'SUP-03', 5, '疑似', '—（历史关联）',
     '整夜安睡12小时·瞬吸干爽', '历史同类违规关联待核验'),
]
TIER_OF = {r[0]: r[5] for r in SKU_ROWS}
SIM_OF = {r[0]: r[6] for r in SKU_ROWS}
LINKS_OF = {r[0]: r[4] for r in SKU_ROWS}

# 波及层级判定（附件04规则，程序复算）
SAME_SUPPLIER = {'SUP-07'}                       # 违规SKU供应商
SAME_CAT = {'婴童洗护', '清洁护理'}               # 同类目口径=婴童洗护/清洁护理大类
SIM_INDIRECT = 60                                # 类目相似度≥60 → 间接类目波及
SIM_SUSPECT = 45                                 # 45~60 → 疑似待核验
HISTORY_SKUS = {'NB-DB01'}                       # 历史同类违规关联待核验SKU


def row_of(sku):
    return SKU_ROWS[[r[0] for r in SKU_ROWS].index(sku)]


def sim_val(s):
    return s if isinstance(s, int) else -1


def tier_of(sku):
    """按附件04三级规则复算波及层级（双路径只计一次，历史关联仅在无其他路径时计疑似）。"""
    if sku == 'BS-300':
        return '直接'
    sup_hit = row_of(sku)[3] in SAME_SUPPLIER
    cat_hit = row_of(sku)[2] in SAME_CAT
    sim = sim_val(SIM_OF[sku])
    if sup_hit or (cat_hit and sim >= SIM_INDIRECT):
        return '间接'
    if cat_hit and SIM_SUSPECT <= sim < SIM_INDIRECT:
        return '疑似'
    if sku in HISTORY_SKUS:
        return '疑似'
    return '不波及'


# ---------- 风险等级判定（附件04矩阵，程序复算） ----------
HIST_CLAIM_SKUS = {'BS-300', 'NB-DB01'}          # 近12月自身同类（宣称类）违规SKU


def risk_of(sku):
    row = row_of(sku)
    sup, cat, sim = row[3], row[2], sim_val(row[6])
    if sku == 'BS-300' or (sup in SAME_SUPPLIER and sim >= SIM_INDIRECT) or sim >= 80:
        return '高'
    if sup in SAME_SUPPLIER or (cat in SAME_CAT and sim >= SIM_INDIRECT) \
            or (sku in HIST_CLAIM_SKUS and any(w in row[7] for w in ('功效', '安睡', '瞬吸'))):
        return '中'
    return '低'


def risk_basis(sku):
    row = row_of(sku)
    sim = sim_val(row[6])
    if sku == 'BS-300':
        return '违规本体'
    if sku == 'BS-310':
        return '同供应商SUP-07且相似度68≥60'
    if sim >= 80:
        return '类目相似度≥80'
    if row[3] in SAME_SUPPLIER:
        return '同供应商供货（相似度<60）'
    if row[2] in SAME_CAT and sim >= SIM_INDIRECT:
        return '类目相似度60~79'
    if sku in HIST_CLAIM_SKUS:
        return '自身近12月同类违规+当前功效词待复核'
    return '疑似待核验（相似度45~60）'

# ---------- 历史违规台账（附件04） ----------
# (案件号, 日期, SKU/对象, 违规类型, 违规描述, 处置, 扣分, 状态, 是否宣称类)
HISTORY = [
    ('GV-2025-0608-003', '2025-06-08', 'NB-DB01', '功效宣称违规',
     '详情页宣称「瞬吸干爽12小时」无检测依据', '警告+下架3天', '-2分', '已闭环', '是'),
    ('GV-2025-0812-011', '2025-08-12', 'BS-300', '功效宣称违规',
     '详情页宣称「敏感肌专用·0添加」与成分不符', '警告+修改宣称', '-1分', '已闭环', '是·同SKU复发'),
    ('GV-2025-0920-006', '2025-09-20', '品牌广告素材A-2205', '广告违禁词',
     '投放素材含绝对化用语「最温和」', '警告', '-1分', '已闭环', '是'),
    ('GV-2025-1003-002', '2025-10-03', 'BS-310', '资质文件过期',
     '质检报告过期未更新即上架', '整改通知', '0分', '已闭环', '否'),
]
WIN_12M_START = date(2024, 11, 5)     # 近12个月=案发日前365天
WIN_90D_START = date(2025, 8, 7)      # 近90天=案发日前90天

def hist_stats():
    d12 = [h for h in HISTORY if WIN_12M_START <= date.fromisoformat(h[1]) <= CASE_DATE]
    d90 = [h for h in d12 if date.fromisoformat(h[1]) >= WIN_90D_START]
    claim = [h for h in d12 if h[8].startswith('是')]
    claim90 = [h for h in claim if date.fromisoformat(h[1]) >= WIN_90D_START]
    return d12, d90, claim, claim90

# ---------- 处置优先级（附件04） ----------
ACTIONS = [
    ('P0', '24h内（2025-11-06 10:00平台整改窗口前）', '违规链接处置与同款同步排查',
     '①L-8842下架或删改违规宣称并提交平台复审；②BS-300同款其余6链接同步排查宣称一致性'
     '（同SKU宣称同源，平台可能扩大处罚范围）；③启动SUP-07供货SKU（BS-310/FW-80）紧急排查',
     '平台合规+店铺运营+供应链QA', '逾期未完成→升级天猫国际治理接口人+法务；高危SKU逾期→主动下架'),
    ('P1', '72h内（2025-11-08 10:00前）', '间接波及SKU宣称合规核查',
     '①间接波及4 SKU（BS-310/FW-80/BS-320/CM-50）宣称逐条核查与整改，重点CM-50「医用级」用词、'
     'BS-320「0添加香精」表述；②BS-300自身2025-08同类违规整改闭环核验；③历史关联案件复盘',
     '类目运营+合规+法务', '高危SKU整改未过→维持下架；核查发现新违规→新建案件并重新评估波及面'),
    ('P2', '5个工作日（2025-11-12前）', '疑似波及核验与制度化',
     '①疑似波及2 SKU核验：LB-80相似度48复评、NB-DB01「整夜安睡12小时」宣称复核；'
     '②L-7201（BS-310已下架缓存链接）处置；③制度化：宣称话术库治理+供应商准入宣称审查+'
     '同类目季度排查SOP',
     '合规+类目运营+供应链', '疑似核验阳性→自动升级间接波及并重算风险等级纳入P1'),
]

# ---------- 边界判例与口径（附件05） ----------
BOUNDARY = [
    ('同款口径', '同一SKU编码的全部在售链接均计入直接波及；同一商品页多规格变体算1个链接'
     '（BB-WEB-300的200ml/500ml变体=1链）'),
    ('已下架缓存链接', 'L-7201（BS-310旧链接，已下架但搜索缓存可访问）不计入在售波及SKU/链接数，'
     '列入处置核验清单单独处理'),
    ('相似度临界', 'FW-80相似度58<60：供应商路径成立计间接波及，但类目路径不成立；'
     'LB-80相似度48∈[45,60)属疑似待核验，不得直接计入间接'),
    ('双路径去重', 'BS-310同时满足同供应商与类目相似度≥60双条件，只计1个间接波及SKU'),
    ('供应商≠宣称', '供应商关联是客观供货路径，相似度是宣称话术路径，两维独立判定、分别记录'),
    ('历史时效', '近12个月=案发日2025-11-05前365天（2024-11-05起）；近90天=前90天（2025-08-07起）'),
    ('SKU与链接口径', '波及清单按SKU计数，链接数=该SKU当前在售链接合计；已下架/缓存链接不计入'),
    ('疑似升级规则', '疑似波及核验为阳性→自动升级为间接波及并按规则重算风险等级、纳入P1处置'),
    ('与舆情评估差异', '本评估为商品/SKU维度波及面（链接/供应商/类目/历史关联）；站内投诉与站外传播半径'
     '属舆情维度，另案评估，不得混入本报告计数'),
]

# ---------- 规则条文（附件04/05） ----------
TIER_RULES = [
    ('L1 直接波及', '违规SKU本体的全部在售链接（含违规链接本体）',
     f'BS-300在售链接{DIRECT_LINKS}个、SKU 1个', '确定'),
    ('L2 间接波及', '同供应商其他在售SKU ∪ 同类目宣称相似度≥60的SKU（去重）',
     'BS-310(同供应商+相似68)/FW-80(同供应商)/BS-320(相似74)/CM-50(相似85)；'
     f'SKU 4个、链接{LINKS_OF["BS-310"]+LINKS_OF["FW-80"]+LINKS_OF["BS-320"]+LINKS_OF["CM-50"]}个', '确定'),
    ('L3 疑似波及', '同类目相似度45~60的SKU ∪ 历史同类违规关联且波及关系待核验的SKU',
     'LB-80(相似48)/NB-DB01(历史关联待核验)；'
     f'SKU 2个、链接{LINKS_OF["LB-80"]+LINKS_OF["NB-DB01"]}个', '待核验'),
]
RISK_RULES = [
    ('高危', '①违规本体SKU；②同供应商供货且相似度≥60；③类目相似度≥80',
     'BS-300(本体)/BS-310(同供应商+68)/CM-50(相似85) → 3个'),
    ('中危', '④同供应商供货(相似度<60)；⑤类目相似度60~79；⑥近12月自身同类违规≥1起且当前宣称含功效等级词',
     'FW-80(同供应商)/BS-320(相似74)/NB-DB01(自身同类违规+「整夜安睡」功效词) → 3个'),
    ('低危', '⑦疑似待核验项（相似度45~60或波及证据不足），核验阳性后按规则重算',
     'LB-80(相似48) → 1个'),
]
SIM_RULES = [
    ('特征词表', '医用级/医疗级(25)、0添加(20)、不含SLS/SLES(20)、低敏/敏感肌(15)、婴幼儿适用(10)、无刺激/温和(10)'),
    ('评分方法', '宣称话术与违规宣称画像的特征匹配加权分+语义相似度修正，类目运营初评+合规复核双人评分（0-100）'),
    ('阈值', f'≥{SIM_INDIRECT}间接类目波及；[{SIM_SUSPECT},{SIM_INDIRECT})疑似待核验；≥80类目高危关联；<{SIM_SUSPECT}不波及'),
]


def fmt(v):
    return f'{v:,.0f}' if isinstance(v, (int, float)) and v == int(v) else str(v)


def write_table(ws, title, headers, rows, widths, header_row=2):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=header_row, column=c, value=h)
    style_header(ws, header_row, len(headers))
    for r, row in enumerate(rows, header_row + 1):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, min_row=header_row)
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)


def new_book():
    wb = openpyxl.Workbook()
    return wb, wb.active


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def build_attachment1():
    wb, ws = new_book()
    ws.title = '案件信息'
    write_table(ws, f'棉朵BloomBaby · 案件{CASE_ID} · 附件01 违规案件与同款链接清单',
                ['字段', '内容'], list(CASE.items()), [14, 100])
    ws = wb.create_sheet('同款链接清单')
    write_table(ws, 'BS-300 同款全部在售链接（直接波及=L1：含违规链接本体7个）',
                ['链接ID', '渠道/店铺', '规格', '状态', '波及备注'],
                BS300_LINKS, [14, 34, 18, 8, 40])
    ws = wb.create_sheet('口径说明')
    rows = [
        ('同款定义', '同一SKU编码（BS-300）的全部在售链接；不同规格变体页合并计1个链接'),
        ('链接状态', '在售=可被消费者访问且可下单；已下架/缓存链接不计入在售波及'),
        ('渠道口径', '渠道=交易平台/站点；店铺=渠道内具体店铺，同一渠道多店铺分别计链接'),
        ('统计基准', f'统计基准日={CASE_DATE.isoformat()}；波及面以该日在售状态为准'),
    ]
    write_table(ws, '附件01口径说明', ['口径项', '声明'], rows, [14, 100])
    save_wb(wb, os.path.join(ATT, '附件01_违规案件与同款链接清单.xlsx'))


def build_attachment2():
    wb, ws = new_book()
    ws.title = '供应商主数据'
    sup_rows = [
        ('SUP-07', '温州绿源日化有限公司', '日化代工', '3', 'BS-300/BS-310/FW-80', '5年', '近12月质量记录良好'),
        ('SUP-09', '泉州婴贝日化有限公司', '洗护日化', '1', 'BS-320', '3年', '无违规记录'),
        ('SUP-12', '上海呵护健康科技有限公司', '护肤日化', '1', 'CM-50', '4年', '无违规记录'),
        ('SUP-15', '苏州柔肤生物科技有限公司', '护肤日化', '1', 'LB-80', '2年', '无违规记录'),
        ('SUP-03', '宁波柔芯卫生用品有限公司', '卫生用品代工', '1', 'NB-DB01', '6年', '2025-06宣称类违规已闭环'),
    ]
    write_table(ws, '棉朵BloomBaby · 附件02 供应商主数据（波及面涉及5家）',
                ['供应商编码', '名称', '供货类型', '供货SKU数', '供货SKU', '合作年限', '备注'],
                sup_rows, [10, 30, 12, 10, 22, 8, 34])
    ws = wb.create_sheet('SKU供货矩阵')
    rows = [(r[0], r[1], r[2], r[3], r[4], r[5], r[6]) for r in SKU_ROWS]
    write_table(ws, 'SKU×供应商供货关系与在售链接数（波及层级按附件04规则复算）',
                ['SKU', '品名', '类目', '供应商', '在售链接数', '波及层级', '宣称相似度'],
                rows, [10, 32, 10, 10, 12, 10, 14])
    ws = wb.create_sheet('供应商波及说明')
    rows = [
        ('SUP-07（违规SKU供应商）', f'供货{len([r for r in SKU_ROWS if r[3]=="SUP-07"])}个SKU：BS-300(违规本体)/BS-310/FW-80；'
         f'除本体外其他SKU={len([r for r in SKU_ROWS if r[3]=="SUP-07" and r[0]!="BS-300"])}个计入间接波及'),
        ('同供应商判定', '以SKU供货关系为准：同一供应商供货的其他在售SKU均计间接波及，不论其宣称相似度'),
        ('供货份额口径', '本矩阵按SKU编码归集；同一SKU多链接不重复计SKU数'),
    ]
    write_table(ws, '供应商维度波及说明', ['口径项', '声明'], rows, [24, 100])
    save_wb(wb, os.path.join(ATT, '附件02_供应商供货矩阵.xlsx'))


def build_attachment3():
    wb, ws = new_book()
    ws.title = '同类目清单'
    cat_rows = [(r[0], r[1], r[2], r[3], r[4]) for r in SKU_ROWS if r[2] in SAME_CAT]
    write_table(ws, '同类目「婴童洗护/清洁护理」SKU清单（母婴耗材NB-DB01不在本类目）',
                ['SKU', '品名', '类目', '供应商', '在售链接数'], cat_rows, [10, 34, 10, 10, 12])
    ws = wb.create_sheet('宣称话术与相似度')
    sim_rows = [(r[0], r[1], r[7], r[6], f'{r[8]}｜波及层级={r[5]}') for r in SKU_ROWS if r[0] != 'BS-300']
    write_table(ws, '同类目SKU宣称话术与违规宣称画像相似度评分（0-100，双人评分）',
                ['SKU', '品名', '关键宣称', '相似度', '命中特征/说明'], sim_rows,
                [10, 30, 44, 10, 44])
    ws = wb.create_sheet('相似度口径')
    write_table(ws, '宣称相似度评分口径', ['口径项', '声明'], SIM_RULES, [14, 110])
    save_wb(wb, os.path.join(ATT, '附件03_同类目商品与宣称话术库.xlsx'))


def build_attachment4():
    wb, ws = new_book()
    ws.title = '历史违规台账'
    write_table(ws, f'棉朵BloomBaby · 附件04 近12个月违规台账（窗口{WIN_12M_START.isoformat()}~{CASE_DATE.isoformat()}）',
                ['案件号', '日期', 'SKU/对象', '违规类型', '违规描述', '处置', '扣分', '状态', '是否宣称类'],
                HISTORY, [16, 11, 20, 12, 44, 14, 8, 8, 14])
    ws = wb.create_sheet('波及分级规则')
    write_table(ws, f'波及面三级分级规则（{RULE_VERSION}）',
                ['层级', '判定条件', '本案落位', '确定性'], TIER_RULES, [10, 60, 80, 10])
    ws = wb.create_sheet('风险等级矩阵')
    write_table(ws, '风险等级判定矩阵（高/中/低，按SKU逐项判定）',
                ['等级', '判定条件', '本案落位SKU'], RISK_RULES, [8, 90, 80])
    ws = wb.create_sheet('处置优先级')
    write_table(ws, '处置建议优先级与时限（逾期升级规则见末列）',
                ['优先级', '时限', '处置主题', '处置内容', '责任方', '升级规则'],
                ACTIONS, [8, 26, 22, 80, 18, 44])
    ws = wb.create_sheet('规则版本')
    rows = [
        ('规则版本', RULE_VERSION),
        ('生效日期', '2025-10-01'),
        ('适用范围', '商品/SKU维度违规波及面评估；舆情维度评估另有规则'),
        ('复核机制', '疑似波及核验阳性须48h内重算波及面并更新报告版本'),
    ]
    write_table(ws, '规则版本与复核机制', ['字段', '内容'], rows, [14, 100])
    save_wb(wb, os.path.join(ATT, '附件04_历史违规台账与处置规则.xlsx'))


def build_attachment5():
    wb, ws = new_book()
    ws.title = '评估口径'
    write_table(ws, f'棉朵BloomBaby · 附件05 波及面评估口径与边界判例（{RULE_VERSION}）',
                ['口径项', '声明'], BOUNDARY, [18, 110])
    ws = wb.create_sheet('统计口径汇总')
    rows = [
        ('波及SKU口径', '直接+间接+疑似三级并集去重；同一SKU多路径只计一次'),
        ('波及链接口径', '各SKU当前在售链接数合计；已下架/缓存链接不计入'),
        ('渠道/店铺口径', '渠道=交易平台或站点；店铺=渠道内具体店铺'),
        ('供应商口径', '以SKU供货关系归集，含历史关联SKU的供应商'),
        ('类目口径', '同类目=婴童洗护/清洁护理大类；母婴耗材（纸尿裤）为另一类目'),
        ('时效口径', f'近12个月={WIN_12M_START.isoformat()}~{CASE_DATE.isoformat()}；近90天≥{WIN_90D_START.isoformat()}'),
    ]
    write_table(ws, '统计口径汇总', ['口径项', '声明'], rows, [18, 110])
    save_wb(wb, os.path.join(ATT, '附件05_波及面评估口径与边界判例.xlsx'))


def indirect_path(sku):
    row = row_of(sku)
    parts = []
    if row[3] in SAME_SUPPLIER:
        parts.append(f'同供应商{row[3]}')
    if row[2] in SAME_CAT and sim_val(row[6]) >= SIM_INDIRECT:
        parts.append(f'类目相似度{row[6]}≥{SIM_INDIRECT}')
    return '＋'.join(parts)


def build_deliverable():
    wb, ws = new_book()
    ws.title = '总览'
    n_ind = len([r for r in SKU_ROWS if r[5] == '间接'])
    n_sus = len([r for r in SKU_ROWS if r[5] == '疑似'])
    ind_links = sum(r[4] for r in SKU_ROWS if r[5] == '间接')
    sus_links = sum(r[4] for r in SKU_ROWS if r[5] == '疑似')
    total_links = DIRECT_LINKS + ind_links + sus_links
    risk_cnt = {lv: sum(1 for r in SKU_ROWS if risk_of(r[0]) == lv) for lv in ('高', '中', '低')}
    d12, d90, claim, claim90 = hist_stats()
    rows = [
        ('报告编号', f'BloomBaby-{CASE_ID}-IMPACT-V1.0'),
        ('评估基准日', CASE_DATE.isoformat()),
        ('案件', f'{CASE_ID}：天猫国际·棉朵旗舰店 L-8842（BS-300）虚假宣传/功效宣称违规'),
        ('波及SKU合计', f'{len(SKU_ROWS)}个 = 直接{DIRECT_SKUS} + 间接{n_ind} + 疑似{n_sus}（三级并集去重）'),
        ('波及在售链接合计', f'{total_links}个 = 直接{DIRECT_LINKS} + 间接{ind_links} + 疑似{sus_links}'),
        ('涉及范围', '渠道5个（天猫国际/京东国际/Amazon US/独立站/TikTok Shop US）、店铺5个、供应商5家、类目2个'),
        ('风险等级分布', f"高{risk_cnt['高']}个/中{risk_cnt['中']}个/低{risk_cnt['低']}个（按SKU判定）"),
        ('历史关联', f'近12月违规{len(d12)}起（宣称类{len(claim)}起）；近90天宣称类{len(claim90)}起；'
                    f'违规SKU BS-300自身同类违规1起（2025-08-12复发）'),
        ('处置结论', 'P0 24h内违规链接+同款6链接处置；P1 72h间接波及核查；P2 5个工作日疑似核验+制度化'),
        ('规则版本', RULE_VERSION),
    ]
    write_table(ws, '《BS-300违规波及面评估报告》Sheet1 项目总览',
                ['字段', '内容'], rows, [18, 110])

    ws = wb.create_sheet('直接波及-同款链接')
    write_table(ws, 'Sheet2 直接波及（L1）：BS-300同款全部在售链接7个，含违规链接本体',
                ['链接ID', '渠道/店铺', '规格', '状态', '波及备注'],
                BS300_LINKS, [14, 34, 18, 8, 40])

    ws = wb.create_sheet('间接波及-SKU清单')
    rows = [(r[0], r[1], r[2], r[3], r[4], r[6], indirect_path(r[0]))
            for r in SKU_ROWS if r[5] == '间接']
    write_table(ws, 'Sheet3 间接波及（L2）：同供应商其他SKU ∪ 同类目相似度≥60 SKU（去重）共4个',
                ['SKU', '品名', '类目', '供应商', '在售链接数', '相似度', '波及路径'],
                rows, [10, 32, 10, 10, 12, 10, 44])

    ws = wb.create_sheet('疑似波及-待核验')
    rows = [(r[0], r[1], r[2], r[3], r[4], r[6],
             '类目相似度48∈[45,60)待核验' if r[0] == 'LB-80' else '历史同类违规关联待核验')
            for r in SKU_ROWS if r[5] == '疑似']
    rows.append(('—', 'L-7201（BS-310旧链接）', '—', 'SUP-07', '已下架·缓存可访问', '—',
                 '边界判例：不计在售波及，列入处置核验清单'))
    write_table(ws, 'Sheet4 疑似波及（L3）：待核验SKU 2个+边界链接1个',
                ['SKU/链接', '品名/说明', '类目', '供应商', '状态/链接数', '相似度', '待核验原因'],
                rows, [14, 32, 10, 10, 16, 10, 44])

    ws = wb.create_sheet('风险等级分级')
    rows = [(r[0], r[1], r[2], r[3], r[5], r[6], risk_of(r[0]), risk_basis(r[0]))
            for r in SKU_ROWS]
    write_table(ws, 'Sheet5 风险等级分级（高3/中3/低1，按SKU逐项判定）',
                ['SKU', '品名', '类目', '供应商', '波及层级', '相似度', '风险等级', '判定依据'],
                rows, [10, 30, 10, 10, 10, 10, 10, 44])

    ws = wb.create_sheet('处置建议优先级')
    write_table(ws, 'Sheet6 处置建议优先级与时限（逾期升级规则见附件04）',
                ['优先级', '时限', '处置主题', '处置内容', '责任方', '升级规则'],
                ACTIONS, [8, 26, 22, 80, 18, 44])

    ws = wb.create_sheet('历史违规关联')
    rows = [(h[0], h[1], h[2], h[3], h[4], h[5], h[6], h[8]) for h in HISTORY]
    d12, d90, claim, claim90 = hist_stats()
    rows.append(('—', '—', '—', '汇总',
                 f'近12月违规{len(d12)}起（宣称类{len(claim)}起）；近90天宣称类{len(claim90)}起；'
                 f'BS-300自身同类违规1起（GV-2025-0812-011，2025-08-12）', '—', '—', '—'))
    write_table(ws, 'Sheet7 历史违规关联（近12个月窗口+复发分析）',
                ['案件号', '日期', 'SKU/对象', '违规类型', '违规描述', '处置', '扣分', '是否宣称类'],
                rows, [16, 11, 20, 12, 52, 14, 8, 16])

    ws = wb.create_sheet('口径说明')
    write_table(ws, 'Sheet8 口径说明与边界判例', ['口径项', '声明'], BOUNDARY, [18, 110])
    save_wb(wb, os.path.join(DEL, 'BS-300违规波及面评估报告.xlsx'))


def write_stats():
    d12, d90, claim, claim90 = hist_stats()
    ind = [r[0] for r in SKU_ROWS if r[5] == '间接']
    sus = [r[0] for r in SKU_ROWS if r[5] == '疑似']
    risk_cnt = {lv: [r[0] for r in SKU_ROWS if risk_of(r[0]) == lv] for lv in ('高', '中', '低')}
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby 品牌侧单链接违规波及面评估：同款/同供应商/同类目/历史关联四维扩散，'
                     '直接/间接/疑似三级波及+风险分级+处置优先级（商品/SKU维度）',
        'case': {'id': CASE_ID, 'date': CASE_DATE.isoformat(), 'sku': 'BS-300',
                 'link': 'L-8842', 'platform': '天猫国际·棉朵旗舰店',
                 'violation': '虚假宣传/功效宣称违规',
                 'platform_sla_h': 24, 'report_sla_h': 48,
                 'deadlines': {'P0': P0_DEADLINE.isoformat(),
                               'P1': P1_DEADLINE.isoformat(),
                               'P2': '2025-11-12'}},
        'meta': {'meta_hit': False,
                 'skill_desc': '', 'roles': '', 'ability_options': '', 'ability_pick': [],
                 'note': 'P2无参考包：meta全部留空，领题后回填（spec-pending）'},
        'impact': {
            'direct': {'skus': DIRECT_SKUS, 'links': DIRECT_LINKS, 'items': ['BS-300']},
            'indirect': {'skus': len(ind), 'links': sum(LINKS_OF[s] for s in ind), 'items': ind},
            'suspect': {'skus': len(sus), 'links': sum(LINKS_OF[s] for s in sus), 'items': sus},
            'total_skus': len(SKU_ROWS),
            'total_links': DIRECT_LINKS + sum(LINKS_OF[s] for s in ind) + sum(LINKS_OF[s] for s in sus),
            'channels': 5, 'shops': 5, 'suppliers': 5, 'categories': 2,
        },
        'similarity': {'threshold_indirect': SIM_INDIRECT, 'threshold_suspect': SIM_SUSPECT,
                       'high_risk': 80,
                       'scores': {r[0]: r[6] for r in SKU_ROWS}},
        'risk': {'high': risk_cnt['高'], 'mid': risk_cnt['中'], 'low': risk_cnt['低'],
                 'by_sku': {r[0]: risk_of(r[0]) for r in SKU_ROWS}},
        'history': {'window_12m': [WIN_12M_START.isoformat(), CASE_DATE.isoformat()],
                    'window_90d_start': WIN_90D_START.isoformat(),
                    'total_12m': len(d12), 'claim_12m': len(claim),
                    'claim_90d': len(claim90),
                    'bs300_recurrence': 'GV-2025-0812-011'},
        'actions': [{'priority': a[0], 'deadline': a[1], 'topic': a[2]} for a in ACTIONS],
        'equations': {
            'direct': f'SKU{DIRECT_SKUS}={DIRECT_SKUS}；链接{DIRECT_LINKS}={len(BS300_LINKS)}',
            'indirect': f'SKU{len(ind)}={"BS-310,FW-80"}(同供应商)∪{"BS-320,CM-50"}(相似≥60)去重；'
                        f'链接{sum(LINKS_OF[s] for s in ind)}={"+".join(str(LINKS_OF[s]) for s in ind)}',
            'suspect': f'SKU{len(sus)}=LB-80(相似48)∪NB-DB01(历史关联)；'
                       f'链接{sum(LINKS_OF[s] for s in sus)}={"+".join(str(LINKS_OF[s]) for s in sus)}',
            'total_links': f'{DIRECT_LINKS}+{sum(LINKS_OF[s] for s in ind)}+{sum(LINKS_OF[s] for s in sus)}='
                           f'{DIRECT_LINKS + sum(LINKS_OF[s] for s in ind) + sum(LINKS_OF[s] for s in sus)}',
            'risk': '高3(BS-300/BS-310/CM-50)+中3(FW-80/BS-320/NB-DB01)+低1(LB-80)=7',
            'history': f'12月{len(d12)}起=宣称类{len(claim)}+资质类1；90天宣称类{len(claim90)}起',
        },
        'boundary_cases': [b[0] for b in BOUNDARY],
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate():
    # 直接波及
    assert DIRECT_LINKS == 7 and DIRECT_SKUS == 1
    assert len({l[1].split('·')[0] for l in BS300_LINKS}) == 5   # 5渠道
    # 间接/疑似 SKU 复算
    ind = [r[0] for r in SKU_ROWS if tier_of(r[0]) == '间接']
    sus = [r[0] for r in SKU_ROWS if tier_of(r[0]) == '疑似']
    assert ind == ['BS-310', 'FW-80', 'BS-320', 'CM-50'], ind
    assert sus == ['LB-80', 'NB-DB01'], sus
    # 每个SKU_ROWS的波及层级标注与规则复算一致
    for r in SKU_ROWS:
        assert r[5] == tier_of(r[0]), (r[0], r[5], tier_of(r[0]))
    # 链接数勾稽
    ind_links = sum(LINKS_OF[s] for s in ind)
    sus_links = sum(LINKS_OF[s] for s in sus)
    assert ind_links == 12 and sus_links == 8
    assert DIRECT_LINKS + ind_links + sus_links == 27
    # 风险分级
    assert risk_of('BS-300') == '高' and risk_of('BS-310') == '高' and risk_of('CM-50') == '高'
    assert risk_of('FW-80') == '中' and risk_of('BS-320') == '中' and risk_of('NB-DB01') == '中'
    assert risk_of('LB-80') == '低'
    risk_cnt = {lv: sum(1 for r in SKU_ROWS if risk_of(r[0]) == lv) for lv in ('高', '中', '低')}
    assert risk_cnt == {'高': 3, '中': 3, '低': 1}
    # 历史窗口
    d12, d90, claim, claim90 = hist_stats()
    assert len(d12) == 4 and len(d90) == 3 and len(claim) == 3 and len(claim90) == 2
    assert any(h[0] == 'GV-2025-0812-011' and h[2] == 'BS-300' for h in claim)
    # 时限
    assert P0_DEADLINE == date(2025, 11, 6)
    assert P1_DEADLINE == date(2025, 11, 8)
    assert REPORT_DEADLINE == date(2025, 11, 7)
    # P2=5个工作日：手工列举验证 11-06,07,10,11,12
    wd = []
    d = CASE_DATE
    while len(wd) < 5:
        d += timedelta(days=1)
        if d.weekday() < 5:
            wd.append(d)
    assert wd[-1] == date(2025, 11, 12), wd
    print(f'validate OK: 直接{DIRECT_SKUS}SKU/{DIRECT_LINKS}链 间接{len(ind)}SKU/{ind_links}链 '
          f'疑似{len(sus)}SKU/{sus_links}链 合计{len(SKU_ROWS)}SKU/{DIRECT_LINKS+ind_links+sus_links}链 '
          f'风险高{risk_cnt["高"]}/中{risk_cnt["中"]}/低{risk_cnt["低"]} '
          f'历史12月{len(d12)}起(宣称{len(claim)})/90天宣称{len(claim90)}起')


def main():
    validate()
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats()
    print(f'done tid={TID} skus={len(SKU_ROWS)} links={DIRECT_LINKS + sum(LINKS_OF[r[0]] for r in SKU_ROWS if r[5] != "直接")}')


if __name__ == '__main__':
    main()
