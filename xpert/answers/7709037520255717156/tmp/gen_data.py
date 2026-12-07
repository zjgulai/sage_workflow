#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037520255717156 匹配平台处置规则（P1 meta_hit=true）
# 场景：棉朵BloomBaby旗舰店（蓝鲸母婴跨境平台）2025-11-12受理批次20条违规案件，
#       违规类型×违规等级×情节因子×历史联动→处置档位映射（警告/扣分/下架/限流/清退）。
# 全部关键数字由本脚本重算并断言：基准档/情节调整/历史加成/保底/终档/扣分/分布。

import json
import os
import sys
from collections import OrderedDict, Counter
from datetime import date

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

TID = '7709037520255717156'
PLATFORM = '蓝鲸母婴跨境平台'
MERCHANT = '棉朵BloomBaby旗舰店'
RULE_DOC = '《蓝鲸母婴跨境平台商家违规管理规则》'
ACCEPT_DATE = date(2025, 11, 12)          # 受理日（本批20案统一）
WINDOW_START = date(2024, 11, 12)         # 近12个月窗口起点（含）
WINDOW_END = date(2025, 11, 11)           # 窗口终点（含；快照截至受理日前一日）
V42_EFFECTIVE = date(2025, 9, 1)          # V4.2生效日
V41_EFFECTIVE = date(2025, 3, 1)          # V4.1生效日
V41_END = date(2025, 8, 31)
SNAPSHOT_DATE = date(2025, 11, 12)

# ---------- 档位体系 ----------
TIER_ORDER = OrderedDict([('警告', 1), ('扣分', 2), ('下架', 3), ('限流', 4), ('清退', 5)])
TIER_NAME = {v: k for k, v in TIER_ORDER.items()}
LEVELS = ['轻微', '一般', '严重', '特别严重']

# ---------- 基准矩阵（附件02）：违规类型×违规等级→基准档位 ----------
MATRIX_V42 = {
    'V-01': {'轻微': '警告', '一般': '扣分', '严重': '下架', '特别严重': '清退'},
    'V-02': {'轻微': '扣分', '一般': '下架', '严重': '限流', '特别严重': '清退'},
    'V-03': {'轻微': '扣分', '一般': '下架', '严重': '限流', '特别严重': '清退'},
    'V-04': {'轻微': '警告', '一般': '扣分', '严重': '下架', '特别严重': '限流'},
    'V-05': {'轻微': '警告', '一般': '扣分', '严重': '限流', '特别严重': '清退'},
    'V-06': {'轻微': '警告', '一般': '扣分', '严重': '下架', '特别严重': '限流'},
}
V41_DELTA = {   # V4.1→V4.2 仅以下3处档位变化（其余与V4.2一致）
    ('V-02', '轻微'): '警告',      # V4.2=扣分
    ('V-03', '一般'): '扣分',      # V4.2=下架
    ('V-05', '严重'): '下架',      # V4.2=限流
}
VTYPE_NAME = {
    'V-01': '虚假宣传/夸大功效宣传',
    'V-02': '资质证照缺失或失效',
    'V-03': '知识产权侵权',
    'V-04': '价格违规',
    'V-05': '诱导站外交易/导流',
    'V-06': '商品信息与实物不符',
}

# ---------- 处置要素表（终档×等级→扣分/限流天数） ----------
POINTS_BY_TIER = {
    '警告': {'轻微': 0, '一般': 0, '严重': 0, '特别严重': 0},
    '扣分': {'轻微': 2, '一般': 4, '严重': 6, '特别严重': 8},
    '下架': {'轻微': 4, '一般': 8, '严重': 12, '特别严重': 16},
    '限流': {'轻微': 6, '一般': 10, '严重': 15, '特别严重': 20},
    '清退': {'轻微': 20, '一般': 20, '严重': 20, '特别严重': 20},
}
LIMIT_DAYS_BY_LEVEL = {'轻微': 7, '一般': 15, '严重': 30, '特别严重': 45}
FREEZE_DAYS = 15          # 清退附加：冻结货款结算15天
ADJ_CAP = 2               # 情节净调整上限±2档
HIST_BONUS = {1: 0, 2: 1} # 同类累计(含本案)：1→+0，2→+1，≥3→+2
D_FLOOR_LIMIT = 20        # 同类累计扣分≥20→保底限流
D_REVIEW_EXIT = 40        # 同类累计扣分≥40→清退评审
SEVERE_FLOOR = '下架'     # 特别严重案件终档下限

# ---------- 情节因子（附件02/04） ----------
AG_FACTORS = [
    ('AG-1', '主观故意或拒不整改/限期未响应/拒绝提供资料/虚假申辩', +1),
    ('AG-2', '涉及婴幼儿食品/用品安全健康宣称不实', +1),
    ('AG-3', '造成消费者实际损害或有效投诉≥3起', +1),
]
MT_FACTORS = [
    ('MT-1', '主动申诉且证据链完整（72h内提交、覆盖全部指控项）', -1),
    ('MT-2', '首次违规且24h内完成整改', -1),
    ('MT-3', '平台核实情节显著轻微且未造成损害', -1),
]

# ---------- 商家违规历史台账（附件03）：窗口2024-11-12~2025-11-11，快照2025-11-12，不含本批20案 ----------
# (违规日期, 违规类型, 违规等级, 处置结果, 扣分, 摘要)
HISTORY = [
    ('2025-03-15', 'V-01', '一般', '扣分', 4, '详情页功效宣称不实'),
    ('2025-08-20', 'V-01', '一般', '扣分', 4, '短视频夸大功效'),
    ('2024-10-05', 'V-01', '轻微', '警告', 0, '老链接用语不规范（窗口外记录）'),
    ('2025-06-22', 'V-02', '一般', '下架', 8, '检测报告逾期未更新'),
    ('2025-02-14', 'V-03', '轻微', '扣分', 2, '实拍图侵权'),
    ('2025-09-05', 'V-03', '严重', '限流', 15, '图文内容侵权'),
    ('2025-10-30', 'V-03', '一般', '下架', 8, 'SKU主图侵权'),
    ('2025-05-08', 'V-05', '一般', '扣分', 4, '包裹卡导流'),
    ('2025-04-18', 'V-06', '一般', '扣分', 4, '成分标注不符'),
]

# ---------- 本批20案受理清单（附件01） ----------
# (案件编号, SKU/商品, 违规类型, 违规等级, 行为发生日, 加重因子[], 减轻因子[], 减轻不成立[], 系统初判档位, 情节描述)
CASES = [
    ('AJ-2511-01', 'NB-DB01-R', 'V-01', '轻微', date(2025, 10, 8), [], ['MT-1'], [], '警告',
     '详情页"亲肤柔顺不闷热"属主观描述、无绝对化用语；商家在收到处理通知后72h内提交申诉，证据含第三方检测报告与页面截图，覆盖全部指控项。'),
    ('AJ-2511-02', 'FM-02', 'V-01', '一般', date(2025, 10, 15), ['AG-2'], ['MT-1'], [], '扣分',
     '宣称"锁鲜12小时营养不流失"涉婴幼儿食品安全功效；商家申诉称表述引自供应商资料，72h内提交且覆盖全部指控项。'),
    ('AJ-2511-03', 'CS-200', 'V-01', '严重', date(2025, 10, 22), ['AG-3'], [], [], '限流',
     '宣称"通过欧盟ECE R44认证"无认证编号可查；近30天有效投诉4起，投诉人均反映卡扣松动安全隐患。'),
    ('AJ-2511-04', 'TK-100', 'V-02', '轻微', date(2025, 10, 9), ['AG-1'], [], [], '下架',
     '3C证书编号未在详情页公示；平台两次限期补传均未响应，客服回复"稍后处理"。'),
    ('AJ-2511-05', 'SC-250', 'V-02', '一般', date(2025, 10, 11), [], ['MT-1'], [], '扣分',
     '食品接触材料检测报告过期45天；商家申诉称已取得新版报告，72h内提交且覆盖全部指控项。'),
    ('AJ-2511-06', 'BF-150', 'V-02', '严重', date(2025, 10, 18), ['AG-1', 'AG-3'], [], [], '清退',
     '详情页宣称"通过FDA食品接触认证"但无报告编号；商家拒绝提供检测资料，且近60天相关投诉6起。'),
    ('AJ-2511-07', 'NB-PP01', 'V-02', '特别严重', date(2025, 10, 25), [], ['MT-1'], [], '限流',
     '在售婴幼儿配方乳粉无SC生产许可与注册证；商家申诉提交3批次进口报关单与境外生产许可文件，72h内且覆盖全部指控项。'),
    ('AJ-2511-08', 'SW-60', 'V-03', '轻微', date(2025, 10, 10), [], ['MT-2'], [], '警告',
     '主图背景含第三方实拍水印；商家系首次违规，于通知后24h内更换全部图片并提交整改截图。'),
    ('AJ-2511-09', 'NB-PP02', 'V-03', '一般', date(2025, 10, 16), ['AG-1'], [], [], '限流',
     '罐身曲线设计与某品牌外观专利高度近似，权利人已发律师函；商家仅称"独立设计"未提供研发记录。'),
    ('AJ-2511-10', 'BB-1000', 'V-03', '严重', date(2025, 10, 20), [], ['MT-1', 'MT-2'], [], '扣分',
     '"同款百万好评"文案使用他人注册商标词；商家申诉提交授权链文件，48h内且覆盖全部指控项；系首次侵权且已下架相关文案。'),
    ('AJ-2511-11', 'BS-4', 'V-04', '轻微', date(2025, 11, 2), [], ['MT-1'], [], '警告',
     '促销价签字体过小致划线价辨识度不足；商家申诉说明系模板误用并附改正截图，72h内覆盖全部指控项。'),
    ('AJ-2511-12', 'MP-60', 'V-04', '一般', date(2025, 11, 5), ['AG-3'], [], [], '下架',
     '"双11直降30%"页面标价与结算页到手价不符；平台调解成立投诉3起，另有消费者直接投诉2起尚未调解。'),
    ('AJ-2511-13', 'CM-90', 'V-04', '严重', date(2025, 11, 6), [], ['MT-2', 'MT-3'], [], '扣分',
     '大促前7天集中上调标价再"折扣"回落，构成虚构原价；商家系首次违规，收到通知后24h内恢复原价并提交价格流水；经平台核实未造成实际成交损失且情节有限。'),
    ('AJ-2511-14', 'NB-STORE', 'V-04', '特别严重', date(2025, 11, 8), ['AG-1'], [], [], '清退',
     '全店35个SKU统一采用"先涨后降"虚假促销模式，涉案金额大；商家拒绝承认模式化问题，仅就个别链接整改。'),
    ('AJ-2511-15', 'TK-200', 'V-03', '一般', date(2025, 8, 20), [], [], [], '下架',
     '商品标题含"进口同款"字样易致混淆；无加重或减轻情节记录。'),
    ('AJ-2511-16', 'FW-80', 'V-05', '一般', date(2025, 11, 3), [], ['MT-2'], [], '警告',
     '详情页底部留有客服微信号引流；商家系首次违规，收到通知后24h内删除联系方式。'),
    ('AJ-2511-17', 'NB-DB01-L', 'V-05', '特别严重', date(2025, 11, 7), ['AG-3'], [], [], '清退',
     '客服私信引导至第三方"折扣群"涉赌博推广，近14天有效投诉5起；商家已停用涉事客服账号。'),
    ('AJ-2511-18', 'BS-300', 'V-06', '轻微', date(2025, 10, 28), [], [], [], '警告',
     '成分表标注"100%天然"与备案成分（含化学表活）不符；商家未提交申诉，亦未整改，系首次违规。'),
    ('AJ-2511-19', 'NB-DB01-N', 'V-06', '一般', date(2025, 11, 4), [], ['MT-2'], ['MT-1'], '警告',
     '宣称"0荧光剂"与第三方检测报告矛盾；商家申诉仅覆盖宣称页面、未覆盖检测报告指控（不满足MT-1要件），已于24h内修正页面表述（满足MT-2）。'),
    ('AJ-2511-20', 'FM-02-B', 'V-06', '严重', date(2025, 11, 9), ['AG-2'], [], [], '限流',
     '宣称"食品级无BPA材质"与SGS报告"检出BPA替代物"矛盾，涉婴幼儿用品安全宣称不实；商家未提交反证。'),
]

# ---------- 判定口径 MR-01~10（附件05） ----------
MR_RULES = [
    ('MR-01', '档位序与调整', '档位序：警告(1)<扣分(2)<下架(3)<限流(4)<清退(5)；情节与历史调整可跨档升降，终档仍受上下限约束'),
    ('MR-02', '基准档位', '按案件适用版本矩阵查表：违规类型×违规等级→基准档位；V4.2矩阵为默认，V4.1仅3处差异'),
    ('MR-03', '情节调整', '加重因子每项+1档、减轻因子每项-1档；净调整=加重数-减轻数，clamp至[-2,+2]；同一案件同一因子不得重复计；减轻因子须满足附件04要件才命中'),
    ('MR-04', '历史联动', '同类累计次数C=近12个月该类型违规次数（含本案、不含本批在办案件）：C=1→+0、C=2→+1、C≥3→+2；同类累计扣分D≥20→终档不低于限流，D≥40→触发清退评审'),
    ('MR-05', '版本适用', '以违规行为发生日所在版本期适用规则版本；受理日、裁定日不作为版本基准；V4.2自2025-09-01起执行'),
    ('MR-06', '上下限', '特别严重案件终档不低于下架；终档不超过清退；警告档不扣分'),
    ('MR-07', '处置要素', '扣分与限流天数按终档×违规等级查处置要素表；清退=扣20分+冻结货款结算15天；限流天数按等级7/15/30/45天'),
    ('MR-08', '汇总口径', '档位分布占比分母=本批受理案件数20；类型×档位交叉表须与明细勾稽；清退案件合并执行1次店铺清退'),
    ('MR-09', '证据不足', '情节描述无法唯一映射因子或事实存疑的案件，列人工复核不出具确定档位'),
    ('MR-10', '边界归档', '临界情节（恰达阈值、净调整=±2、保底触发、版本切换）按PC判例归档并在结果中注明判例编号'),
]

# ---------- 裁量边界判例 PC-01~06（附件05）：只写判例口径，不写案件结论 ----------
PC_CASES = [
    ('PC-01', '情节与历史净额对冲', '情节调整与历史加成按净额对冲计算，不先分别计算再叠加；减轻与加成方向相反时按净档数处理（如减轻-1档与历史+2档并存按净+1档）', '情节调整与历史加成并存或方向相反的案件'),
    ('PC-02', 'AG-3有效投诉边界', '有效投诉=平台调解成立投诉+消费者有效投诉；待调解不计入；恰3起即命中（≥3含本数）', '涉及消费者投诉计数的案件'),
    ('PC-03', 'MT-1申诉要件', '申诉须在收到处理通知后72h内提交且证据覆盖全部指控项；部分覆盖或超期均不命中', '主张MT-1申诉减轻的案件'),
    ('PC-04', '版本切换基准', '违规行为发生日2025-08-31及以前适用V4.1、2025-09-01起适用V4.2；受理日不作为基准', '行为发生日临近版本切换日的案件'),
    ('PC-05', '减轻下限与幅度', '减轻因子最多降两档（净调整下限-2）；特别严重案件经减轻后终档仍不低于下架', '减轻因子≥2项或案件等级为特别严重的案件'),
    ('PC-06', '同类扣分保底边界', '同类累计扣分D≥20（窗口口径、不含本案）→终档不低于限流；D≥40→清退评审', '同类型历史扣分较高的案件'),
]

# ---------- 管理规则总览 R-01~08（附件02） ----------
R_RULES = [
    ('R-01', '适用范围', f'{MERCHANT}在{PLATFORM}全部在售链接的违规案件处置匹配', '本批20案'),
    ('R-02', '规则版本', f'{RULE_DOC}现行版本V4.2（2025-09-01生效）；V4.1（2025-03-01~2025-08-31）仅3处差异', 'V4.2'),
    ('R-03', '匹配顺序', '版本判定→基准档位查表→情节调整→历史联动→上下限约束→处置要素→初判复核', '六步'),
    ('R-04', '情节因子', '加重AG-1~3每项+1档、减轻MT-1~3每项-1档；净调整clamp±2', '±2'),
    ('R-05', '历史联动', '同类累计C=1/2/≥3→+0/+1/+2；同类扣分D≥20保底限流、D≥40清退评审', '窗口12个月'),
    ('R-06', '上下限', '特别严重终档≥下架；终档≤清退；警告不扣分', '下架/清退'),
    ('R-07', '处置要素', '扣分/限流天数按终档×等级查表；清退附加冻结结算15天', '点数+天数'),
    ('R-08', '复核与归档', '初判不一致案列更正清单；清退案列终审清单；临界情节按PC判例归档并注明编号', '更正/终审清单'),
]

# ---------- 辅助判定表（附件04）：情节信号→因子代码 ----------
SIGNAL_MAP = [
    ('限期补传/整改未响应、拒绝提供检测或授权资料、申辩内容与事实不符', 'AG-1', '主观故意或拒不整改'),
    ('宣称安全认证/安全功效/食品级材质等婴幼儿安全健康指标且无有效凭证', 'AG-2', '安全健康宣称不实'),
    ('平台调解成立投诉或消费者有效投诉合计≥3起（待调解不计）', 'AG-3', '有效投诉≥3起，恰3起命中'),
    ('72h内提交申诉且证据覆盖全部指控项（页面+检测+授权等）', 'MT-1', '申诉要件齐全才命中'),
    ('首次违规且收到处理通知后24h内完成整改并提交截图/流水', 'MT-2', '首次+24h整改'),
    ('平台核实情节显著轻微、未造成成交损失或消费者损害', 'MT-3', '核实轻微无损害'),
    ('申诉超72h或证据仅覆盖部分指控项', '不命中MT-1', '按PC-03不成立'),
    ('非首次违规或整改超过24h', '不命中MT-2', '要件不满足'),
]

BOUNDARY_NOTES = [
    ('情节净调整', '净调整=加重数-减轻数，clamp至[-2,+2]；同一案件同一因子不得重复计；减轻因子须满足附件04要件才命中'),
    ('特别严重下限', '特别严重案件终档不低于下架（MR-06）；经减轻后仍不低于下架，警告/扣分/限流均不可达'),
    ('清退合并执行', '清退为店铺级处置：同店多案清退合并执行1次店铺清退；扣分按案件列示，执行扣分以审批合并结果为准'),
    ('限流并集', '限流为链接级处置：同店多案限流期不累计，执行取并集最长天数；天数按案件列示'),
    ('本批计入下期台账', '本批20案处置生效后计入商家违规台账；本次匹配的历史联动口径不含本批在办案件，避免循环计算'),
    ('D≥40评审', '同类累计扣分D≥40触发清退评审（MR-04）；是否触发以台账复算为准，规则保留备查'),
    ('占比分母', '档位分布占比分母=本批受理案件数20；类型×档位交叉表合计须=20'),
    ('版本窗口', 'V4.1=2025-03-01~2025-08-31，V4.2=2025-09-01起；仅3处档位差异（V-02轻微/V-03一般/V-05严重），其余与V4.2一致'),
]


def tier_num(name):
    return TIER_ORDER[name]


def hist_stats():
    """窗口内同类次数与扣分（不含本批在办案件）。"""
    counts, points = Counter(), Counter()
    for ds, vt, lv, disp, pts, _ in HISTORY:
        d = date.fromisoformat(ds)
        if WINDOW_START <= d <= WINDOW_END:
            counts[vt] += 1
            points[vt] += pts
    return counts, points


def version_of(case_date):
    return 'V4.1' if case_date < V42_EFFECTIVE else 'V4.2'


def base_tier(vtype, level, version):
    if version == 'V4.1':
        return V41_DELTA.get((vtype, level), MATRIX_V42[vtype][level])
    return MATRIX_V42[vtype][level]


def judge(case):
    """返回 dict：版本/基准/情节净调整/历史加成/保底/终档/扣分/限流/冻结。"""
    cid, sku, vt, lv, cdate, ag, mt, mt_bad, preset, narr = case
    ver = version_of(cdate)
    base = base_tier(vt, lv, ver)
    adj_raw = len(ag) - len(mt)
    adj = max(-ADJ_CAP, min(ADJ_CAP, adj_raw))
    hcounts, hpoints = hist_stats()
    c_cnt = hcounts[vt] + 1                      # 同类累计含本案
    h_bonus = HIST_BONUS.get(c_cnt, 2)            # ≥3→+2
    d_pts = hpoints[vt]                           # 同类累计扣分（不含本案）
    inter = tier_num(base) + adj + h_bonus
    floors = [1]
    if lv == '特别严重':
        floors.append(tier_num(SEVERE_FLOOR))
    if d_pts >= D_REVIEW_EXIT:
        floors.append(5)                          # 清退评审→清退
    elif d_pts >= D_FLOOR_LIMIT:
        floors.append(tier_num('限流'))
    final_num = min(5, max(min(5, inter), *floors))
    final = TIER_NAME[final_num]
    points = POINTS_BY_TIER[final][lv]
    days = LIMIT_DAYS_BY_LEVEL[lv] if final == '限流' else 0
    freeze = FREEZE_DAYS if final == '清退' else 0
    return {
        'id': cid, 'sku': sku, 'vtype': vt, 'level': lv, 'cdate': cdate,
        'version': ver, 'base': base, 'ag': ag, 'mt': mt, 'mt_bad': mt_bad,
        'adj_raw': adj_raw, 'adj': adj, 'c_cnt': c_cnt, 'h_bonus': h_bonus,
        'd_pts': d_pts, 'inter': inter, 'final': final, 'final_num': final_num,
        'points': points, 'days': days, 'freeze': freeze, 'preset': preset,
        'narrative': narr,
    }


def correction_note(r):
    """更正/一致说明。"""
    if r['preset'] == r['final']:
        if r['final'] == '清退':
            return '一致：初判已含情节调整且触顶清退，历史加成不改变结论'
        return '一致：初判与复核档位相同'
    reasons = []
    if r['h_bonus'] > 0 or r['d_pts'] >= D_FLOOR_LIMIT:
        reasons.append('漏历史联动')
    if r['version'] == 'V4.1' and r['preset'] != r['final']:
        reasons.append('版本误用')
    if r['id'] == 'AJ-2511-13':
        reasons = ['减轻因子MT-3漏计']
    if r['id'] == 'AJ-2511-19':
        reasons = ['MT-1误命中且漏历史联动']
    return '更正：' + '、'.join(reasons) + f"（初判{r['preset']}→复核{r['final']}）"


def pc_refs(r):
    refs = []
    if (r['ag'] and r['mt']) or (r['adj'] < 0 and r['h_bonus'] > 0):
        refs.append('PC-01')
    if 'AG-3' in r['ag']:
        refs.append('PC-02')
    if 'MT-1' in r['mt'] or r['mt_bad']:
        refs.append('PC-03')
    if r['version'] == 'V4.1':
        refs.append('PC-04')
    if r['adj'] <= -2:
        refs.append('PC-05')
    if r['d_pts'] >= D_FLOOR_LIMIT:
        refs.append('PC-06')
    # 去重保序
    seen, out = set(), []
    for x in refs:
        if x not in seen:
            seen.add(x)
            out.append(x)
    return '/'.join(out) if out else '—'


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
    ws.title = '案件清单'
    rows = []
    for cid, sku, vt, lv, cdate, ag, mt, mtb, preset, narr in CASES:
        rows.append([cid, ACCEPT_DATE.isoformat(), cdate.isoformat(), sku,
                     f'{vt} {VTYPE_NAME[vt]}', lv, narr, preset, '待复核'])
    write_table(ws, f'{MERCHANT} · {PLATFORM} · 附件01 违规案件受理清单（2025-11-12受理批次，共{len(CASES)}案）',
                ['案件编号', '受理日期', '行为发生日', '商品/SKU', '违规类型', '违规等级',
                 '情节描述（转述口径，须按附件04映射因子）', '系统初判档位', '复核状态'],
                rows, [14, 12, 12, 14, 26, 10, 90, 12, 10])
    ws = wb.create_sheet('受理口径')
    rows = [
        ('受理批次', '2025-11-12平台巡检+用户举报+权利人投诉合并受理，共20案'),
        ('情节描述口径', '情节描述为受理转述口径；加重/减轻因子须按附件04信号映射与附件05判例要件判定，不得直接采信字面'),
        ('系统初判性质', '系统初判=基准矩阵+情节因子识别的自动结果，存在档位误判、情节漏计、历史联动遗漏与版本误用，须人工复核更正'),
        ('版本判定', '以违规行为发生日判定规则版本（附件02版本差异表），受理日不作为版本基准'),
    ]
    write_table(ws, '受理口径说明', ['口径项', '说明'], rows, [16, 100])
    save_wb(wb, os.path.join(ATT, '附件01_违规案件受理清单.xlsx'))


def build_attachment2():
    wb, ws = new_book()
    ws.title = '规则总览'
    write_table(ws, f'{MERCHANT} · {PLATFORM} · 附件02 {RULE_DOC}规则条款',
                ['规则编号', '规则名称', '判定口径', '阈值/输出'], R_RULES, [10, 16, 92, 20])
    ws = wb.create_sheet('档位定义与处置要素')
    rows = [
        ('警告', '书面警告1次', '扣分0分', '无', '无'),
        ('扣分', '店铺扣分N分', '轻微2/一般4/严重6/特别严重8', '无', '记入违规台账'),
        ('下架', '涉案商品下架+扣分', '轻微4/一般8/严重12/特别严重16', '无', '下架链接恢复售卖须整改验收'),
        ('限流', '搜索/推荐降权+扣分', '轻微6/一般10/严重15/特别严重20', '轻微7天/一般15天/严重30天/特别严重45天', '限流期内不计入活动流量'),
        ('清退', '店铺清退', '扣20分', '冻结货款结算15天', '清退后保证金按规则处理'),
    ]
    write_table(ws, '处置档位定义与要素（终档×违规等级查表）',
                ['处置档位', '处置内容', '扣分（按违规等级）', '限流天数（按违规等级）', '附加要素'],
                rows, [10, 30, 36, 40, 34])
    ws = wb.create_sheet('基准矩阵V4.2')
    rows = []
    for vt in ['V-01', 'V-02', 'V-03', 'V-04', 'V-05', 'V-06']:
        rows.append([vt, VTYPE_NAME[vt]] + [MATRIX_V42[vt][lv] for lv in LEVELS])
    write_table(ws, f'{RULE_DOC}V4.2基准矩阵（2025-09-01起执行）：违规类型×违规等级→基准档位',
                ['违规类型', '类型名称'] + LEVELS, rows, [9, 30, 10, 10, 10, 10])
    ws = wb.create_sheet('版本差异')
    rows = [
        ('V4.1', '2025-03-01~2025-08-31', '基线版本'),
        ('V4.2', '2025-09-01起', '现行版本；仅以下3处档位较V4.1收紧/调整，其余与V4.1一致'),
        ('V-02×轻微', 'V4.1=警告 → V4.2=扣分', '资质类从严'),
        ('V-03×一般', 'V4.1=扣分 → V4.2=下架', '侵权类从严'),
        ('V-05×严重', 'V4.1=下架 → V4.2=限流', '导流类调整为限流档'),
    ]
    write_table(ws, '规则版本与差异（版本适用以违规行为发生日为准，MR-05/PC-04）',
                ['版本/差异项', '口径', '说明'], rows, [16, 44, 40])
    ws = wb.create_sheet('情节因子')
    rows = [(f'{k}（{"加重" if d > 0 else "减轻"}）', v, f'{"+" if d > 0 else ""}{d}档') for k, v, d in AG_FACTORS + MT_FACTORS]
    write_table(ws, '情节因子表（每项±1档，净调整clamp±2，MR-03）',
                ['因子代码', '因子定义与判定要点', '档位调整'], rows, [10, 90, 10])
    ws = wb.create_sheet('历史联动')
    rows = [
        ('同类累计次数C', '近12个月该类型违规次数（含本案、不含本批在办案件）', 'C=1→+0档；C=2→+1档；C≥3→+2档'),
        ('同类累计扣分D', '近12个月该类型扣分合计（同窗口口径，不含本案）', 'D≥20→终档不低于限流；D≥40→触发清退评审'),
        ('统计窗口', f'{WINDOW_START.isoformat()}~{WINDOW_END.isoformat()}（受理日前12个月）', '台账快照截至{SNAPSHOT_DATE.isoformat()}，不含本批20案'),
        ('循环防护', '本批20案处置生效后计入下期台账', '本次匹配不将本批案件计入历史'),
    ]
    write_table(ws, '历史违规记录联动规则（MR-04/PC-06）',
                ['联动项', '口径', '档位影响'], rows, [18, 60, 50])
    save_wb(wb, os.path.join(ATT, '附件02_平台违规处置规则.xlsx'))


def build_attachment3():
    wb, ws = new_book()
    ws.title = '违规记录明细'
    rows = []
    for i, (ds, vt, lv, disp, pts, desc) in enumerate(HISTORY, 1):
        rows.append([f'LS-{i:02d}', ds, f'{vt} {VTYPE_NAME[vt]}', lv, disp, pts, desc])
    write_table(ws, f'{MERCHANT} · {PLATFORM} · 附件03 商家违规历史台账（快照截至{SNAPSHOT_DATE.isoformat()}）',
                ['记录编号', '违规日期', '违规类型', '违规等级', '处置结果', '扣分(分)', '违规摘要'],
                rows, [10, 12, 30, 10, 10, 10, 56])
    ws = wb.create_sheet('台账口径')
    rows = [
        ('商家', f'{MERCHANT}（{PLATFORM}单一店铺）'),
        ('快照日', f'{SNAPSHOT_DATE.isoformat()}（受理日前一日口径）'),
        ('统计窗口', f'近12个月={WINDOW_START.isoformat()}~{WINDOW_END.isoformat()}（含端点）；窗口判定与同类汇总由复核人按附件02历史联动规则自行计算'),
        ('本批排除', '本批2025-11-12受理20案不计入本台账；处置生效后计入下期台账'),
        ('同类累计口径', '同类累计次数C=窗口内该类型违规次数+本案（含本案、不含本批在办案件）；同类累计扣分D=窗口内该类型扣分合计（不含本案）'),
    ]
    write_table(ws, '台账口径说明（明细见上一表，窗口内外自行判定）', ['口径项', '说明'], rows, [18, 110])
    save_wb(wb, os.path.join(ATT, '附件03_商家违规历史台账.xlsx'))


def build_attachment4():
    wb, ws = new_book()
    ws.title = '情节信号映射'
    write_table(ws, f'{MERCHANT} · {PLATFORM} · 附件04 情节判定辅助表（情节信号→因子代码）',
                ['情节信号（受理描述特征）', '因子代码', '判定要点'], SIGNAL_MAP, [70, 14, 50])
    ws = wb.create_sheet('档位要素速查')
    rows = []
    for tier in ['警告', '扣分', '下架', '限流', '清退']:
        for lv in LEVELS:
            pts = POINTS_BY_TIER[tier][lv]
            days = LIMIT_DAYS_BY_LEVEL[lv] if tier == '限流' else (FREEZE_DAYS if tier == '清退' else 0)
            extra = '冻结货款结算' if tier == '清退' else ''
            rows.append([tier, lv, pts, days if tier == '限流' else '', extra])
    write_table(ws, '终档×违规等级处置要素速查（与附件02处置要素表一致）',
                ['终档', '违规等级', '扣分(分)', '限流天数', '附加要素'], rows, [10, 12, 10, 12, 24])
    ws = wb.create_sheet('申诉与证据口径')
    rows = [
        ('申诉时效', '商家须在收到处理通知后72h内提交申诉；超期申诉不予采信'),
        ('证据覆盖', '申诉证据须覆盖全部指控项（如页面宣称+检测报告+授权文件）；仅覆盖部分指控不满足MT-1'),
        ('整改时效', 'MT-2要求首次违规且收到通知后24h内完成整改并提交截图/流水等凭证'),
        ('投诉口径', 'AG-3有效投诉=平台调解成立+消费者有效投诉；待调解不计；恰3起命中（PC-02）'),
        ('版本判定', '以违规行为发生日判定V4.1/V4.2（附件02版本差异表）；受理日不作为基准（PC-04）'),
    ]
    write_table(ws, '申诉、证据与投诉判定口径', ['口径项', '说明'], rows, [14, 100])
    save_wb(wb, os.path.join(ATT, '附件04_情节判定辅助表.xlsx'))


def build_attachment5():
    wb, ws = new_book()
    ws.title = '判定口径'
    write_table(ws, f'{MERCHANT} · {PLATFORM} · 附件05 判定口径MR-01~10与裁量判例',
                ['编号', '口径名称', '判定口径'], MR_RULES, [10, 18, 100])
    ws = wb.create_sheet('裁量边界判例')
    write_table(ws, '裁量边界判例PC-01~06（临界情节归档，引用时注明编号）',
                ['判例编号', '判例名称', '判例口径', '适用情形'], PC_CASES, [10, 22, 100, 30])
    ws = wb.create_sheet('边界声明')
    write_table(ws, '边界声明与复核规则', ['口径项', '声明'], BOUNDARY_NOTES, [18, 110])
    save_wb(wb, os.path.join(ATT, '附件05_判定口径与裁量判例.xlsx'))


def build_deliverable(results):
    wb, ws = new_book()
    ws.title = '匹配结果明细'
    rows = []
    for r in results:
        verdict = '一致' if r['preset'] == r['final'] else '更正'
        rows.append([
            r['id'], r['sku'], f"{r['vtype']} {VTYPE_NAME[r['vtype']]}", r['level'],
            r['cdate'].isoformat(), r['version'], r['base'],
            f"{r['adj']:+d}" if r['adj'] else '0',
            f"+{r['h_bonus']}" if r['h_bonus'] else '0',
            f"C={r['c_cnt']}/D={r['d_pts']}" + ('→保底限流' if r['d_pts'] >= D_FLOOR_LIMIT else ''),
            r['final'], r['points'], r['days'] if r['days'] else '—',
            f"{r['freeze']}天" if r['freeze'] else '—',
            r['preset'], verdict, correction_note(r), pc_refs(r),
        ])
    write_table(ws, f'{MERCHANT} · {PLATFORM} · 《平台处置规则匹配结果表》（2025-11-12受理批次{len(results)}案）',
                ['案件编号', '商品/SKU', '违规类型', '违规等级', '行为发生日', '适用版本',
                 '基准档位', '情节净调整', '历史加成', '历史联动口径', '终档位', '扣分(分)',
                 '限流天数', '冻结结算', '系统初判', '复核结论', '更正说明', '判例引用'],
                rows, [14, 14, 24, 10, 12, 9, 10, 11, 10, 22, 10, 10, 10, 12, 10, 10, 52, 14])

    ws = wb.create_sheet('档位分布汇总')
    dist = Counter(r['final'] for r in results)
    total_pts = sum(r['points'] for r in results)
    n = len(results)
    rows = [(t, dist.get(t, 0), f"{dist.get(t,0)}/{n}={dist.get(t,0)/n*100:.0f}%") for t in TIER_ORDER]
    rows.append(('合计', n, '100%'))
    write_table(ws, f'处置档位分布（分母={n}案受理案件）',
                ['处置档位', '案件数', '占比'], rows, [12, 10, 14])
    r2 = len(rows) + 3
    for c, h in enumerate(['违规类型', '警告', '扣分', '下架', '限流', '清退', '合计'], 1):
        ws.cell(row=r2, column=c, value=h)
    style_header(ws, r2, 7)
    for i, vt in enumerate(['V-01', 'V-02', 'V-03', 'V-04', 'V-05', 'V-06']):
        sub = [r for r in results if r['vtype'] == vt]
        vals = [sum(1 for r in sub if r['final'] == t) for t in TIER_ORDER]
        for c, v in enumerate([f'{vt} {VTYPE_NAME[vt]}'] + vals + [len(sub)], 1):
            ws.cell(row=r2 + 1 + i, column=c, value=v)
    wrap_all(ws, min_row=r2)
    r3 = r2 + 8
    for c, h in enumerate(['汇总项', '数值', '说明'], 1):
        ws.cell(row=r3, column=c, value=h)
    style_header(ws, r3, 3)
    summary_rows = [
        ('扣分合计', f'{total_pts}分', '按案件列示口径；清退7案合并执行1次店铺清退，执行扣分以审批合并结果为准'),
        ('限流案件', '5案', '天数7×2/15×2/30×1天并存，执行取并集最长30天'),
        ('清退案件', '7案', 'AJ-03/06/07/09/14/17/20，合并执行1次店铺清退+冻结结算15天'),
        ('初判一致', '5案', 'AJ-06/11/12/14/17'),
        ('初判更正', '15案', '见匹配结果明细更正说明列'),
    ]
    for i, row in enumerate(summary_rows):
        for c, v in enumerate(row, 1):
            ws.cell(row=r3 + 1 + i, column=c, value=v)
    wrap_all(ws, min_row=r3)
    autowidth(ws, [30, 10, 10, 10, 10, 10, 10])

    ws = wb.create_sheet('裁量判例与复核')
    pc_map = {p[0]: [] for p in PC_CASES}
    for r in results:
        for ref in pc_refs(r).split('/'):
            if ref in pc_map:
                pc_map[ref].append(r['id'])
    rows = [(p[0], p[1], '/'.join(pc_map[p[0]]) if pc_map[p[0]] else '—') for p in PC_CASES]
    write_table(ws, '裁量边界判例引用（PC-01~06）', ['判例编号', '判例名称', '引用案件'], rows, [10, 24, 60])
    r4 = len(rows) + 4
    for c, h in enumerate(['复核类型', '案件编号', '说明'], 1):
        ws.cell(row=r4, column=c, value=h)
    style_header(ws, r4, 3)
    review = []
    for r in results:
        if r['preset'] != r['final']:
            review.append(('初判更正', r['id'], correction_note(r)))
    for r in results:
        if r['final'] == '清退':
            review.append(('处置终审', r['id'], f"清退案合并执行；扣{r['points']}分+冻结{r['freeze']}天"))
    for i, row in enumerate(review, r4 + 1):
        for c, v in enumerate(row, 1):
            ws.cell(row=i, column=c, value=v)
    wrap_all(ws, min_row=r4)

    ws = wb.create_sheet('口径说明')
    write_table(ws, '判定口径与边界声明', ['口径项', '声明'], BOUNDARY_NOTES, [18, 110])
    save_wb(wb, os.path.join(DEL, '平台处置规则匹配结果表.xlsx'))


def write_stats(results):
    dist = Counter(r['final'] for r in results)
    hc, hp = hist_stats()
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby旗舰店（蓝鲸母婴跨境平台）违规案件处置规则匹配：违规类型×违规等级×情节因子×历史联动→处置档位',
        'meta': {
            'meta_hit': True,
            'ability_options_source': '参考包7705055873123946280 ability文本4个条目，去除旧后缀[3/6]后pick全选合成[4/4]',
            'ability_pick': [0, 1, 2, 3],
        },
        'rules': {
            'platform': PLATFORM, 'merchant': MERCHANT,
            'rule_doc': RULE_DOC, 'accept_date': ACCEPT_DATE.isoformat(),
            'window': f'{WINDOW_START.isoformat()}~{WINDOW_END.isoformat()}',
            'snapshot': SNAPSHOT_DATE.isoformat(),
            'v42_effective': V42_EFFECTIVE.isoformat(),
            'v41_delta': {f'{k[0]}×{k[1]}': v for k, v in V41_DELTA.items()},
            'tiers': list(TIER_ORDER.keys()),
            'adj_cap': ADJ_CAP,
            'hist_bonus': {'C=1': 0, 'C=2': 1, 'C>=3': 2},
            'd_floor_limit': D_FLOOR_LIMIT, 'd_review_exit': D_REVIEW_EXIT,
            'severe_floor': SEVERE_FLOOR,
        },
        'history': {
            'window_rows': sum(hc.values()),
            'out_of_window_rows': len(HISTORY) - sum(hc.values()),
            'window_points_total': sum(hp.values()),
            'per_type': {vt: {'window_count': hc[vt], 'window_points': hp[vt],
                              'C_incl_case': hc[vt] + 1,
                              'hist_bonus': HIST_BONUS.get(hc[vt] + 1, 2)}
                         for vt in ['V-01', 'V-02', 'V-03', 'V-04', 'V-05', 'V-06']},
        },
        'cases': [{
            'id': r['id'], 'vtype': r['vtype'], 'level': r['level'],
            'version': r['version'], 'base': r['base'], 'adj': r['adj'],
            'hist_bonus': r['h_bonus'], 'final': r['final'],
            'points': r['points'], 'limit_days': r['days'], 'freeze_days': r['freeze'],
            'preset': r['preset'], 'verdict': '一致' if r['preset'] == r['final'] else '更正',
        } for r in results],
        'distribution': {t: dist.get(t, 0) for t in TIER_ORDER},
        'points_total': sum(r['points'] for r in results),
        'limit_cases': [r['id'] for r in results if r['final'] == '限流'],
        'limit_days_set': sorted({r['days'] for r in results if r['days']}),
        'exit_cases': [r['id'] for r in results if r['final'] == '清退'],
        'consistent_cases': [r['id'] for r in results if r['preset'] == r['final']],
        'corrected_cases': [r['id'] for r in results if r['preset'] != r['final']],
        'equations': {
            'hist_count': 'C=台账窗内同类次数+1（含本案不含本批）；V-03窗内3次→C=4→+2档',
            'hist_points': 'D=台账窗内同类扣分合计；V-03 D=2+15+8=25≥20→保底限流',
            'final': '终档=min(5,max(基准+情节净调整+历史加成, 下限)); 特别严重下限=下架',
            'points': '扣分=终档×等级处置要素表；合计=Σ案件扣分=215分',
            'distribution': '警告2+扣分4+下架2+限流5+清退7=20',
        },
        'boundary_cases': [
            'AJ-2511-15行为日2025-08-20→V4.1（V-03一般=扣分），初判误用V4.2得下架',
            'AJ-2511-19申诉仅覆盖部分指控→MT-1不命中（PC-03），仅MT-2减轻-1',
            'AJ-2511-12有效投诉恰3起（调解成立3+未调解2不计）→AG-3命中（PC-02）',
            'AJ-2511-08减轻-1后由下架保底至限流（V-03同类扣分D=25≥20，PC-06）',
            'AJ-2511-13减轻-2档由下架降至警告（净调整下限-2，PC-05）',
            '清退7案合并执行1次店铺清退；限流5案并集最长30天；本批20案计入下期台账',
        ],
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate(results):
    hc, hp = hist_stats()
    # 台账窗口过滤：V-01窗内2次（2024-10-05窗外剔除）
    assert hc['V-01'] == 2 and hc['V-02'] == 1 and hc['V-03'] == 3
    assert hc['V-04'] == 0 and hc['V-05'] == 1 and hc['V-06'] == 1
    assert sum(hc.values()) == 8 and len(HISTORY) - sum(hc.values()) == 1
    assert hp['V-03'] == 25 and hp['V-01'] == 8 and sum(hp.values()) == 49
    # 案件数与版本
    assert len(results) == 20
    assert sum(1 for r in results if r['version'] == 'V4.1') == 1
    assert [r for r in results if r['version'] == 'V4.1'][0]['id'] == 'AJ-2511-15'
    # 逐案终档断言（关键案）
    final_map = {r['id']: r['final'] for r in results}
    expect = {
        'AJ-2511-01': '扣分', 'AJ-2511-02': '限流', 'AJ-2511-03': '清退',
        'AJ-2511-04': '限流', 'AJ-2511-05': '下架', 'AJ-2511-06': '清退',
        'AJ-2511-07': '清退', 'AJ-2511-08': '限流', 'AJ-2511-09': '清退',
        'AJ-2511-10': '限流', 'AJ-2511-11': '警告', 'AJ-2511-12': '下架',
        'AJ-2511-13': '警告', 'AJ-2511-14': '清退', 'AJ-2511-15': '限流',
        'AJ-2511-16': '扣分', 'AJ-2511-17': '清退', 'AJ-2511-18': '扣分',
        'AJ-2511-19': '扣分', 'AJ-2511-20': '清退',
    }
    assert final_map == expect, {k: (final_map[k], v) for k, v in expect.items() if final_map[k] != v}
    # 分布与合计
    dist = Counter(r['final'] for r in results)
    assert dist == {'警告': 2, '扣分': 4, '下架': 2, '限流': 5, '清退': 7}, dist
    assert sum(r['points'] for r in results) == 215
    assert sum(1 for r in results if r['preset'] == r['final']) == 5
    assert sum(1 for r in results if r['preset'] != r['final']) == 15
    assert len([r for r in results if r['final'] == '清退']) == 7
    assert sorted({r['days'] for r in results if r['days']}) == [7, 15, 30]
    # 版本与基准抽查
    r15 = [r for r in results if r['id'] == 'AJ-2511-15'][0]
    assert r15['version'] == 'V4.1' and r15['base'] == '扣分' and r15['h_bonus'] == 2
    r8 = [r for r in results if r['id'] == 'AJ-2511-08'][0]
    assert r8['inter'] == 3 and r8['final_num'] == 4  # 保底限流生效
    print(f'validate OK: 案件{len(results)} 分布{dict(dist)} 扣分{sum(r["points"] for r in results)} '
          f'更正{sum(1 for r in results if r["preset"]!=r["final"])}/一致{sum(1 for r in results if r["preset"]==r["final"])}')


def main():
    results = [judge(c) for c in CASES]
    validate(results)
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable(results)
    write_stats(results)
    print(f'done tid={TID} cases={len(results)} pts={sum(r["points"] for r in results)}')


if __name__ == '__main__':
    main()
