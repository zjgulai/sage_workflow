#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037488292089654 定义内容效果指标（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby内容营销中心，2026年9月四渠道（小红书/抖音/视频号/公众号）
# 内容效果指标体系定义。统计期=2026年9月（30天）。
# 指标树：根指标=内容归因成交GMV → 曝光/互动/完播/转化/留存/口碑六层。
# 样式助手复用 tmp/package_template/xlsx_common.py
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
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

CH = ['小红书', '抖音', '视频号', '公众号']
PERIOD = '2026年9月（30天）'

# ============ 1. 发布与曝光基线（附件01数据源） ============
PUB = {'小红书': 45, '抖音': 60, '视频号': 30, '公众号': 8}            # 篇/条
FORM = {'小红书': '图文+视频笔记', '抖音': '短视频', '视频号': '短视频', '公众号': '图文推文'}
UNIT = {'小红书': '篇', '抖音': '条', '视频号': '条', '公众号': '篇'}
EXPO = {'小红书': 1280000, '抖音': 2450000, '视频号': 680000, '公众号': 320000}   # 曝光量
REACH = {'小红书': 860000, '抖音': 1520000, '视频号': 410000, '公众号': 295000}   # 覆盖人数(渠道内去重)
COST = {'小红书': 186000, '抖音': 324000, '视频号': 92000, '公众号': 58000}       # 内容运营成本¥
# 小红书形态拆分：视频笔记/图文笔记
XHS_VIDEO_N = 12
XHS_VIDEO_EXPO = 420000
XHS_IMAGE_N = PUB['小红书'] - XHS_VIDEO_N                    # 33
XHS_IMAGE_EXPO = EXPO['小红书'] - XHS_VIDEO_EXPO             # 860,000
assert XHS_VIDEO_N + XHS_IMAGE_N == PUB['小红书']
assert XHS_VIDEO_EXPO + XHS_IMAGE_EXPO == EXPO['小红书']

TOT_PUB = sum(PUB.values())                                  # 143
TOT_EXPO = sum(EXPO.values())                                # 4,730,000
TOT_REACH = sum(REACH.values())                              # 3,085,000（渠道合计含重叠）
TOT_COST = sum(COST.values())                                # 660,000

# ============ 2. 互动与完播（附件02数据源） ============
LIKE = {'小红书': 96000, '抖音': 185000, '视频号': 28000, '公众号': 0}
FAV = {'小红书': 41000, '抖音': 62000, '视频号': 9500, '公众号': 8600}
CMT = {'小红书': 18500, '抖音': 24800, '视频号': 6200, '公众号': 4300}
SHARE = {'小红书': 12300, '抖音': 38500, '视频号': 4100, '公众号': 6800}
WOW = {'小红书': 0, '抖音': 0, '视频号': 0, '公众号': 15200}   # 公众号「在看」单列
ENG = {ch: LIKE[ch] + FAV[ch] + CMT[ch] + SHARE[ch] + WOW[ch] for ch in CH}
TOT_ENG = sum(ENG.values())                                  # 560,800
# 完播（仅视频内容；分母=视频内容曝光量）
VCOMP = {  # ch: (视频内容数, 视频曝光量, 3s完播率, 5s完播率, 全程完播率, 平均观看时长s)
    '小红书': (XHS_VIDEO_N, XHS_VIDEO_EXPO, 0.685, 0.523, 0.318, 19.4),
    '抖音': (PUB['抖音'], EXPO['抖音'], 0.721, 0.558, 0.342, 21.4),
    '视频号': (PUB['视频号'], EXPO['视频号'], 0.614, 0.447, 0.265, 16.8),
}

# ============ 3. 转化与归因（附件03数据源） ============
CLICK = {'小红书': 53760, '抖音': 166600, '视频号': 23800, '公众号': 28480}
CART = {'小红书': 23040, '抖音': 63700, '视频号': 8160, '公众号': 9920}
ORDN = {'小红书': 3456, '抖音': 6370, '视频号': 1224, '公众号': 1488}
AOV = {'小红书': 60.0, '抖音': 50.0, '视频号': 90.0, '公众号': 60.0}
ATTR_GMV = {ch: ORDN[ch] * AOV[ch] for ch in CH}              # 小红书207,360/抖音318,500/视频号110,160/公众号89,280
ATTR_WIN = {'小红书': '曝光后14日种草窗', '抖音': '点击后7日last-click',
            '视频号': '点击后7日', '公众号': '点击后30日长尾窗'}
CTR_DEF = {'小红书': '店铺组件/私信点击', '抖音': '商品卡/直播间点击',
           '视频号': '商品橱窗/卡片点击', '公众号': '阅读原文/菜单栏跳转'}
TOT_ORDN = sum(ORDN.values())                                 # 12,538
TOT_GMV = sum(ATTR_GMV.values())                               # 725,300

# ============ 4. 留存与口碑（附件04数据源） ============
FANS0 = {'小红书': 486000, '抖音': 1240000, '视频号': 218000, '公众号': 342000}   # 期初粉丝
NEWF = {'小红书': 12400, '抖音': 28600, '视频号': 5200, '公众号': 3800}          # 期内新增关注
FAN_ACT = {'小红书': 152000, '抖音': 386000, '视频号': 96000, '公众号': 88000}    # 期内活跃粉丝
FAN_REV = {'小红书': 28272, '抖音': 58672, '视频号': 20640, '公众号': 23584}     # 次月回访粉丝
NEG = {'小红书': 1165, '抖音': 1860, '视频号': 285, '公众号': 198}                # 负面评论数(NLP置信度≥0.7)
POS = {'小红书': 13180, '抖音': 17000, '视频号': 4512, '公众号': 3223}            # 正面评论数
NEU = {ch: CMT[ch] - NEG[ch] - POS[ch] for ch in CH}           # 中性评论数
for ch in CH:
    assert NEG[ch] + POS[ch] + NEU[ch] == CMT[ch]

# ============ 5. 派生指标（率类） ============
def pct(a, b):
    return a / b if b else None

ENG_RATE = {ch: ENG[ch] / EXPO[ch] for ch in CH}
LIKE_RATE = {ch: (LIKE[ch] / EXPO[ch] if ch != '公众号' else None) for ch in CH}
FAV_RATE = {ch: FAV[ch] / EXPO[ch] for ch in CH}
CMT_RATE = {ch: CMT[ch] / EXPO[ch] for ch in CH}
SHARE_RATE = {ch: SHARE[ch] / EXPO[ch] for ch in CH}
WOW_RATE = {ch: (WOW[ch] / EXPO[ch] if ch == '公众号' else None) for ch in CH}
AVG_EXPO = {ch: EXPO[ch] / PUB[ch] for ch in CH}
CPT = {ch: COST[ch] / REACH[ch] * 1000 for ch in CH}
CPM = {ch: COST[ch] / EXPO[ch] * 1000 for ch in CH}
CPE = {ch: COST[ch] / ENG[ch] * 1000 for ch in CH}
CTR = {ch: CLICK[ch] / EXPO[ch] for ch in CH}
CART_RATE = {ch: CART[ch] / EXPO[ch] for ch in CH}
CART_CLICK = {ch: CART[ch] / CLICK[ch] for ch in CH}
ORD_CART = {ch: ORDN[ch] / CART[ch] for ch in CH}
ORD_EXPO = {ch: ORDN[ch] / EXPO[ch] for ch in CH}
ROI = {ch: ATTR_GMV[ch] / COST[ch] for ch in CH}
CPS = {ch: COST[ch] / ORDN[ch] * 1000 for ch in CH}
F_RATE = {ch: NEWF[ch] / REACH[ch] for ch in CH}
REV_RATE = {ch: FAN_REV[ch] / FAN_ACT[ch] for ch in CH}
NEG_RATE = {ch: NEG[ch] / CMT[ch] for ch in CH}
POS_RATE = {ch: POS[ch] / CMT[ch] for ch in CH}
NEU_RATE = {ch: NEU[ch] / CMT[ch] for ch in CH}

# 校验关键值
assert abs(sum(ATTR_GMV.values()) - 725300) < 1e-6
assert abs(REV_RATE['小红书'] - 0.186) < 1e-9 and abs(REV_RATE['抖音'] - 0.152) < 1e-9
assert abs(REV_RATE['视频号'] - 0.215) < 1e-9 and abs(REV_RATE['公众号'] - 0.268) < 1e-9
assert abs(ROI['抖音'] - 318500 / 324000) < 1e-9

# ============ 6. 指标字典（deliverable 核心数据） ============
# (编号, 名称, 层级, 计算口径, 数据源, 归因窗口, 适用渠道, 分档阈值(合格/良好/优秀或方向说明), 口径备注)
DS = {
    'expo': '各平台创作者/商业后台（小红书蒲公英、抖音巨量/抖店、视频号微信小店、公众号后台）',
    'eng': '同曝光数据源（互动分项后台）',
    'video': '平台视频数据后台（完播率为平台口径字段）',
    'trans': '平台电商后台+站内组件统计（小红书蒲公英/店铺、抖音电商罗盘、视频号小店、公众号带货组件+小程序）',
    'attr': '电商归因后台（多触点归因，分渠道窗口见RULE-06）',
    'fan': '各平台粉丝分析后台',
    'sent': '评论NLP舆情模型（置信度≥0.7计入）+人工复核抽样10%',
    'cost': '财务月度内容运营成本台账',
}
METRICS = [
    # ---- 根指标 ----
    ('MET-00', '内容归因成交GMV', '根指标', '各渠道归因成交GMV合计（分渠道归因窗口加总，混合口径）',
     DS['attr'] + '+' + DS['cost'], '分渠道窗口（抖音/视频号7日、小红书14日、公众号30日）', '全部渠道',
     '规模指标：以同比/环比目标考核（本期基线¥725,300）', '跨渠道窗口不同，加总为混合口径，对外须注明'),
    # ---- L1 曝光层 ----
    ('MET-01', '覆盖人数（去重触达）', 'L1曝光', '渠道内去重触达用户数（绝对量）', DS['expo'], '当期统计', '全部渠道',
     '规模指标：环比增长率考核（合格≥0%/良好≥+8%/优秀≥+15%）', '渠道间用户重叠不可去重，加总=渠道触达合计（含重叠口径）'),
    ('MET-02', '曝光量（播放/阅读合计）', 'L1曝光', '各渠道曝光量合计（绝对量）', DS['expo'], '当期统计', '全部渠道',
     '规模指标：环比增长率考核（合格≥0%/良好≥+8%/优秀≥+15%）', '抖音/视频号=播放量（开播即计）、小红书=笔记曝光、公众号=推文阅读量，跨渠道不可直接排名'),
    ('MET-03', '篇均曝光', 'L1曝光', '曝光量 ÷ 发布量', DS['expo'], '当期统计', '全部渠道',
     '合格≥22,000 / 良好≥32,000 / 优秀≥40,000', '规模效率指标，发布量口径=篇/条'),
    ('MET-04', '千次触达成本CPT', 'L1曝光', '内容成本 ÷ 覆盖人数 × 1,000（元/千人，越低越好）', DS['cost'] + '+' + DS['expo'], '当期统计', '全部渠道',
     '优秀≤200 / 良好≤225 / 合格≤250（元）', '覆盖人数为分母，渠道重叠口径影响CPT可比性'),
    ('MET-05', '千次曝光成本CPM', 'L1曝光', '内容成本 ÷ 曝光量 × 1,000（元/千次，越低越好）', DS['cost'] + '+' + DS['expo'], '当期统计', '全部渠道',
     '优秀≤140 / 良好≤160 / 合格≤190（元）', '曝光量口径跨渠道不同（播放vs曝光vs阅读），CPM仅作渠道内趋势参考'),
    # ---- L2 互动层 ----
    ('MET-06', '互动总量', 'L2互动', '点赞+收藏+评论+分享(+公众号在看)合计（绝对量）', DS['eng'], '当期统计', '全部渠道',
     '规模指标：环比增长率考核', '公众号在看为弱互动单列计入合计，不与点赞混同（RULE-03）'),
    ('MET-07', '互动率', 'L2互动', '互动总量 ÷ 曝光量', DS['eng'] + '+' + DS['expo'], '当期统计', '全部渠道',
     '合格≥7.0% / 良好≥10.5% / 优秀≥13.0%', '率类主考核指标；分母为各渠道曝光量口径'),
    ('MET-08', '点赞率', 'L2互动', '点赞数 ÷ 曝光量', DS['eng'] + '+' + DS['expo'], '当期统计', '小红书/抖音/视频号',
     '合格≥4.0% / 良好≥6.5% / 优秀≥7.5%', '公众号无点赞概念，N/A；降为诊断指标（冗余标注R-02）'),
    ('MET-09', '收藏率', 'L2互动', '收藏数 ÷ 曝光量', DS['eng'] + '+' + DS['expo'], '当期统计', '全部渠道',
     '合格≥1.5% / 良好≥2.5% / 优秀≥3.0%', '小红书收藏=强种草信号，权重高于点赞（CASE-04）'),
    ('MET-10', '评论率', 'L2互动', '评论数 ÷ 曝光量', DS['eng'] + '+' + DS['expo'], '当期统计', '全部渠道',
     '合格≥0.8% / 良好≥1.2% / 优秀≥1.5%', '评论数与口碑层负面占比联动解读'),
    ('MET-11', '分享率', 'L2互动', '分享/转发数 ÷ 曝光量', DS['eng'] + '+' + DS['expo'], '当期统计', '全部渠道',
     '合格≥0.7% / 良好≥1.2% / 优秀≥1.8%', '公众号分享=转发，口径见RULE-03'),
    ('MET-12', '在看率（公众号专属）', 'L2互动', '在看数 ÷ 推文阅读量', DS['eng'] + '+' + DS['expo'], '当期统计', '公众号',
     '合格≥3.5% / 良好≥4.5% / 优秀≥5.5%', '弱互动信号，单列不并入点赞率（冲突标注C-01）'),
    ('MET-13', '千次互动成本CPE', 'L2互动', '内容成本 ÷ 互动总量 × 1,000（元/千次，越低越好）', DS['cost'] + '+' + DS['eng'], '当期统计', '全部渠道',
     '优秀≤1,100 / 良好≤1,500 / 合格≤2,000（元）', '互动口径含在看，跨渠道比较须注明'),
    # ---- L3 完播层（仅视频内容） ----
    ('MET-14', '3秒完播率', 'L3完播', '3秒内完播人数 ÷ 视频内容曝光量', DS['video'], '当期统计', '小红书(视频笔记)/抖音/视频号',
     '合格≥60% / 良好≥68% / 优秀≥72%', '诊断指标；与5秒完播高度相关（冗余标注R-03）'),
    ('MET-15', '5秒完播率', 'L3完播', '5秒内完播人数 ÷ 视频内容曝光量', DS['video'], '当期统计', '小红书(视频笔记)/抖音/视频号',
     '合格≥45% / 良好≥53% / 优秀≥57%', '完播层主考核指标；分母=视频曝光量，小红书仅视频笔记12篇计入'),
    ('MET-16', '全程完播率', 'L3完播', '播放至结尾人数 ÷ 视频内容曝光量', DS['video'], '当期统计', '小红书(视频笔记)/抖音/视频号',
     '合格≥25% / 良好≥32% / 优秀≥38%', '受视频时长结构影响，作趋势参考'),
    ('MET-17', '平均观看时长', 'L3完播', '视频内容总观看时长 ÷ 视频内容曝光量（秒）', DS['video'], '当期统计', '小红书(视频笔记)/抖音/视频号',
     '合格≥15s / 良好≥19s / 优秀≥22s', '与完播率互补，诊断内容吸引力'),
    # ---- L4 转化层 ----
    ('MET-18', '点击率CTR', 'L4转化', '组件点击人数 ÷ 曝光量', DS['trans'], '点击口径当期统计', '全部渠道（分渠道阈值）',
     '小红书≥3.5/4.5/5.5%；抖音≥5.0/6.5/8.0%；视频号≥3.0/4.0/5.0%；公众号≥7.0/8.5/10.5%（合格/良好/优秀）', '「点击」定义分渠道不同（RULE-05），统一阈值不适用，按渠道分档（CASE-01）'),
    ('MET-19', '加购率', 'L4转化', '加购人数 ÷ 曝光量', DS['trans'], '当期统计', '全部渠道',
     '合格≥1.5% / 良好≥2.2% / 优秀≥3.0%', '含CTR效应的全漏斗口径；与点击后加购率互补不合并（冗余标注R-04）'),
    ('MET-20', '点击后加购转化率', 'L4转化', '加购人数 ÷ 组件点击人数', DS['trans'], '当期统计', '全部渠道',
     '合格≥35% / 良好≥40% / 优秀≥45%', '隔离点击质量，分母=点击人数'),
    ('MET-21', '成交转化率', 'L4转化', '归因成交人数 ÷ 加购人数', DS['trans'] + '+' + DS['attr'], '分渠道归因窗口', '全部渠道',
     '合格≥12% / 良好≥15% / 优秀≥18%', '分子为归因口径成交，受归因窗影响'),
    ('MET-22', '内容成交率', 'L4转化', '归因成交人数 ÷ 曝光量', DS['attr'] + '+' + DS['expo'], '分渠道归因窗口', '全部渠道',
     '合格≥0.15% / 良好≥0.25% / 优秀≥0.40%', '跨渠道比较受归因窗差异影响（CASE-03），须注明窗口'),
    ('MET-23', '归因成交人数', 'L4转化', '归因成交去重人数（绝对量）', DS['attr'], '分渠道归因窗口', '全部渠道',
     '规模指标：环比增长率考核', '与GMV互补，人数口径不受客单价影响'),
    ('MET-24', '归因成交GMV', 'L4转化', '归因成交金额合计（绝对量，分渠道窗口加总）', DS['attr'], '分渠道归因窗口', '全部渠道',
     '规模指标：同比/环比目标考核', '即根指标MET-00的渠道分解'),
    ('MET-25', '内容ROI', 'L4转化', '归因成交GMV ÷ 内容运营成本', DS['attr'] + '+' + DS['cost'], '分渠道归因窗口', '全部渠道',
     '合格≥1.0 / 良好≥1.3 / 优秀≥1.6', '归因窗差异显著影响跨渠道比较（CASE-03），对比前须对齐窗口'),
    ('MET-26', '千次成交成本CPS', 'L4转化', '内容成本 ÷ 归因成交人数 × 1,000（元/千人，越低越好）', DS['cost'] + '+' + DS['attr'], '分渠道归因窗口', '全部渠道',
     '优秀≤45,000 / 良好≤60,000 / 合格≤80,000（元）', '受归因窗与客单价结构影响'),
    # ---- L5 留存层 ----
    ('MET-27', '新增关注数', 'L5留存', '期内新增关注人数（绝对量）', DS['fan'], '当期统计', '全部渠道',
     '规模指标：环比增长率考核', '平台粉丝口径，非全域用户'),
    ('MET-28', '关注转化率', 'L5留存', '新增关注数 ÷ 覆盖人数', DS['fan'] + '+' + DS['expo'], '当期统计', '全部渠道',
     '合格≥1.2% / 良好≥1.4% / 优秀≥1.8%', '分母统一为覆盖人数（冲突标注C-04）；分母用曝光量的版本仅作诊断'),
    ('MET-29', '30日回访率', 'L5留存', '期内活跃粉丝中30日内再次活跃人数 ÷ 期内活跃粉丝', DS['fan'], '30日窗口', '全部渠道',
     '合格≥16% / 良好≥20% / 优秀≥25%', '粉丝口径回访，非全域用户回访'),
    # ---- L6 口碑层 ----
    ('MET-30', '负面情感占比', 'L6口碑', '负面评论数 ÷ 评论总数', DS['sent'], '当期统计', '全部渠道',
     '优秀≤5.0% / 良好≤7.0% / 合格≤9.0%（越低越好）', 'NLP置信度≥0.7计入+人工复核10%；须同时看负面绝对数'),
    ('MET-31', '正面情感占比', 'L6口碑', '正面评论数 ÷ 评论总数', DS['sent'], '当期统计', '全部渠道',
     '合格≥65% / 良好≥70% / 优秀≥74%', '与负面占比互补，中性占比作诊断参考'),
    ('MET-32', '中性情感占比', 'L6口碑', '中性评论数 ÷ 评论总数', DS['sent'], '当期统计', '全部渠道',
     '诊断指标不设分档', '中性占比高提示内容议题模糊或情感倾向弱'),
]

# 分档判定函数
def grade(rate, lo, mid, hi, reverse=False):
    """三档判定。reverse=True 表示越低越好（优秀≤hi? 不，用 阈值给的是 优秀/良好/合格 线）。
    约定：正向指标 合格≥lo/良好≥mid/优秀≥hi；反向指标 优秀≤hi/良好≤mid/合格≤lo（此时传入 lo=合格上限, mid=良好上限, hi=优秀上限）。"""
    if rate is None:
        return 'N/A'
    if reverse:
        if rate <= hi:
            return '优秀'
        if rate <= mid:
            return '良好'
        if rate <= lo:
            return '合格'
        return '不达标'
    if rate >= hi:
        return '优秀'
    if rate >= mid:
        return '良好'
    if rate >= lo:
        return '合格'
    return '不达标'

# ============ 7. 基线核算表（deliverable/stats 共用） ============
# (指标编号, 指标名, 渠道值dict或None, 阈值参数或说明, 方向)
BASE_ROWS = [
    ('MET-01', '覆盖人数', REACH, '规模指标', None),
    ('MET-02', '曝光量', EXPO, '规模指标', None),
    ('MET-03', '篇均曝光', AVG_EXPO, (22000, 32000, 40000), 'pos'),
    ('MET-04', '千次触达成本CPT(元)', CPT, (250, 225, 200), 'rev'),
    ('MET-05', '千次曝光成本CPM(元)', CPM, (190, 160, 140), 'rev'),
    ('MET-06', '互动总量', ENG, '规模指标', None),
    ('MET-07', '互动率', ENG_RATE, (0.070, 0.105, 0.130), 'pos'),
    ('MET-08', '点赞率', LIKE_RATE, (0.040, 0.065, 0.075), 'pos'),
    ('MET-09', '收藏率', FAV_RATE, (0.015, 0.025, 0.030), 'pos'),
    ('MET-10', '评论率', CMT_RATE, (0.008, 0.012, 0.015), 'pos'),
    ('MET-11', '分享率', SHARE_RATE, (0.007, 0.012, 0.018), 'pos'),
    ('MET-12', '在看率(公众号)', WOW_RATE, (0.035, 0.045, 0.055), 'pos'),
    ('MET-13', '千次互动成本CPE(元)', CPE, (2000, 1500, 1100), 'rev'),
    ('MET-14', '3秒完播率', {ch: (VCOMP[ch][2] if ch in VCOMP else None) for ch in CH}, (0.60, 0.68, 0.72), 'pos'),
    ('MET-15', '5秒完播率', {ch: (VCOMP[ch][3] if ch in VCOMP else None) for ch in CH}, (0.45, 0.53, 0.57), 'pos'),
    ('MET-16', '全程完播率', {ch: (VCOMP[ch][4] if ch in VCOMP else None) for ch in CH}, (0.25, 0.32, 0.38), 'pos'),
    ('MET-17', '平均观看时长(s)', {ch: (VCOMP[ch][5] if ch in VCOMP else None) for ch in CH}, (15, 19, 22), 'pos'),
    ('MET-18', '点击率CTR', CTR, 'CHANNEL', 'pos'),
    ('MET-19', '加购率', CART_RATE, (0.015, 0.022, 0.030), 'pos'),
    ('MET-20', '点击后加购转化率', CART_CLICK, (0.35, 0.40, 0.45), 'pos'),
    ('MET-21', '成交转化率', ORD_CART, (0.12, 0.15, 0.18), 'pos'),
    ('MET-22', '内容成交率', ORD_EXPO, (0.0015, 0.0025, 0.0040), 'pos'),
    ('MET-23', '归因成交人数', ORDN, '规模指标', None),
    ('MET-24', '归因成交GMV(元)', ATTR_GMV, '规模指标', None),
    ('MET-25', '内容ROI', ROI, (1.0, 1.3, 1.6), 'pos'),
    ('MET-26', '千次成交成本CPS(元)', CPS, (80000, 60000, 45000), 'rev'),
    ('MET-27', '新增关注数', NEWF, '规模指标', None),
    ('MET-28', '关注转化率', F_RATE, (0.012, 0.014, 0.018), 'pos'),
    ('MET-29', '30日回访率', REV_RATE, (0.16, 0.20, 0.25), 'pos'),
    ('MET-30', '负面情感占比', NEG_RATE, (0.09, 0.07, 0.05), 'rev'),
    ('MET-31', '正面情感占比', POS_RATE, (0.65, 0.70, 0.74), 'pos'),
    ('MET-32', '中性情感占比', NEU_RATE, '诊断指标', None),
]

CTR_THR = {  # MET-18 渠道分档阈值 (合格/良好/优秀)
    '小红书': (0.035, 0.045, 0.055), '抖音': (0.050, 0.065, 0.080),
    '视频号': (0.030, 0.040, 0.050), '公众号': (0.070, 0.085, 0.105),
}

def baseline_grade(mid, ch):
    row = next(r for r in BASE_ROWS if r[0] == mid)
    vals, thr, direction = row[2], row[3], row[4]
    v = vals[ch]
    if v is None:
        return 'N/A'
    if thr == '规模指标':
        return '规模指标'
    if thr == '诊断指标':
        return '诊断指标'
    if thr == 'CHANNEL':
        return grade(v, *CTR_THR[ch], reverse=False)
    if direction == 'rev':
        return grade(v, thr[0], thr[1], thr[2], reverse=True)
    return grade(v, thr[0], thr[1], thr[2], reverse=False)

# 打印核算摘要
print('== 基线核算摘要 ==')
for mid, name, vals, thr, d in BASE_ROWS:
    line = ' | '.join(f'{ch}:{(f"{vals[ch]*100:.2f}%" if isinstance(vals[ch],float) and abs(vals[ch])<10 else (f"{vals[ch]:,.1f}" if isinstance(vals[ch],float) else f"{vals[ch]:,}")) if vals[ch] is not None else "N/A"}' for ch in CH)
    print(f'{mid} {name}: {line}')
print('归因GMV合计', TOT_GMV, '| ROI', {ch: round(ROI[ch],3) for ch in CH})

# ============ 8. 附件01 四渠道发布与曝光基线 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道总览'
write_title(ws, f'棉朵BloomBaby · 附件01 {PERIOD}四渠道发布与曝光基线 · 渠道总览', 7)
ws.append([])
hdr = ['渠道', '内容形态', '发布量', '曝光量', '覆盖人数(渠道内去重)', '内容运营成本(¥)', '人均曝光(曝光/覆盖)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for ch in CH:
    ws.append([ch, FORM[ch], PUB[ch], EXPO[ch], REACH[ch], COST[ch], round(EXPO[ch] / REACH[ch], 2)])
ws.append(['合计', '—', TOT_PUB, TOT_EXPO, TOT_REACH, TOT_COST, round(TOT_EXPO / TOT_REACH, 2)])
autowidth(ws, [10, 18, 10, 12, 20, 18, 18]); wrap_all(ws, ws.max_row - len(CH) - 1 + 1)
ws.append([])
ws.append(['口径备注', '曝光量：抖音/视频号=播放量（开播即计，含自动播放）、小红书=笔记曝光合计、公众号=推文阅读量合计；覆盖人数=渠道内去重触达，渠道间用户重叠不可去重，合计3,085,000为「渠道合计（含重叠）」口径；内容运营成本=制作+投流月度台账'])
style_header(ws, ws.max_row, 2); wrap_all(ws, ws.max_row)

ws2 = wb.create_sheet('内容形态拆分')
write_title(ws2, f'棉朵BloomBaby · 附件01 · {PERIOD}内容形态拆分与完播分母说明', 5)
ws2.append([])
hdr2 = ['渠道', '内容形态明细', '内容数', '曝光量', '备注']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for r in [
    ['小红书', '视频笔记', XHS_VIDEO_N, XHS_VIDEO_EXPO, '完播指标分母=视频笔记曝光量'],
    ['小红书', '图文笔记', XHS_IMAGE_N, XHS_IMAGE_EXPO, '图文无完播指标，不计入完播分母'],
    ['小红书', '合计', PUB['小红书'], EXPO['小红书'], '12+33=45篇；420,000+860,000=1,280,000'],
    ['抖音', '短视频（全部）', PUB['抖音'], EXPO['抖音'], '完播分母=全部视频曝光'],
    ['视频号', '短视频（全部）', PUB['视频号'], EXPO['视频号'], '完播分母=全部视频曝光'],
    ['公众号', '图文推文（全部）', PUB['公众号'], EXPO['公众号'], '图文无完播指标，完播N/A'],
]:
    ws2.append(r)
autowidth(ws2, [10, 22, 10, 12, 56]); wrap_all(ws2, ws2.max_row - 5)

ws3 = wb.create_sheet('曝光效率')
write_title(ws3, f'棉朵BloomBaby · 附件01 · {PERIOD}曝光效率指标（成本口径见台账）', 5)
ws3.append([])
hdr3 = ['渠道', 'CPM(元/千次曝光)', 'CPT(元/千人触达)', '计算口径', '备注']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
for ch in CH:
    ws3.append([ch, round(CPM[ch], 1), round(CPT[ch], 1),
                f'CPM=成本{COST[ch]:,}/曝光{EXPO[ch]:,}×1000；CPT=成本{COST[ch]:,}/覆盖{REACH[ch]:,}×1000',
                '曝光量口径跨渠道不同，CPM仅渠道内趋势参考；CPT受渠道重叠口径影响'])
ws3.append(['合计', round(TOT_COST / TOT_EXPO * 1000, 1), round(TOT_COST / TOT_REACH * 1000, 1),
            f'CPM=660,000/4,730,000×1000；CPT=660,000/3,085,000×1000（渠道合计口径）', '合计口径含渠道重叠，仅参考'])
autowidth(ws3, [10, 18, 18, 60, 44]); wrap_all(ws3, ws3.max_row - len(CH) - 1)
wb.save(os.path.join(ATT, '附件01_2026年9月四渠道发布与曝光基线.xlsx')); print('att01 done')

# ============ 9. 附件02 互动与完播指标明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '互动分项'
write_title(ws, f'棉朵BloomBaby · 附件02 {PERIOD}互动指标明细 · 互动分项与互动率', 9)
ws.append([])
hdr = ['渠道', '点赞', '收藏', '评论', '分享/转发', '在看(公众号)', '互动合计', '曝光量', '互动率']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for ch in CH:
    ws.append([ch, LIKE[ch], FAV[ch], CMT[ch], SHARE[ch], WOW[ch], ENG[ch], EXPO[ch],
               f'{ENG_RATE[ch]*100:.2f}%'])
ws.append(['合计', sum(LIKE.values()), sum(FAV.values()), sum(CMT.values()), sum(SHARE.values()),
           sum(WOW.values()), TOT_ENG, TOT_EXPO, f'{TOT_ENG/TOT_EXPO*100:.2f}%'])
autowidth(ws, [10, 10, 10, 10, 12, 14, 12, 12, 12]); wrap_all(ws, ws.max_row - len(CH) - 1)
ws.append([])
ws.append(['口径备注', '互动=点赞+收藏+评论+分享(+公众号在看)；公众号无点赞概念，「在看」为弱互动信号单列计入合计不并入点赞；小红书收藏=强种草信号；互动率=互动合计÷曝光量'])
style_header(ws, ws.max_row, 2); wrap_all(ws, ws.max_row)

ws2 = wb.create_sheet('分项互动率')
write_title(ws2, f'棉朵BloomBaby · 附件02 · {PERIOD}分项互动率（分项÷曝光量）', 6)
ws2.append([])
hdr2 = ['渠道', '点赞率', '收藏率', '评论率', '分享率', '在看率(仅公众号)']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for ch in CH:
    ws2.append([ch,
                f'{LIKE_RATE[ch]*100:.2f}%' if LIKE_RATE[ch] is not None else 'N/A(公众号无点赞)',
                f'{FAV_RATE[ch]*100:.2f}%', f'{CMT_RATE[ch]*100:.2f}%', f'{SHARE_RATE[ch]*100:.2f}%',
                f'{WOW_RATE[ch]*100:.2f}%' if WOW_RATE[ch] is not None else '—'])
autowidth(ws2, [10, 18, 12, 12, 12, 18]); wrap_all(ws2, ws2.max_row - len(CH))

ws3 = wb.create_sheet('完播指标')
write_title(ws3, f'棉朵BloomBaby · 附件02 · {PERIOD}完播指标（仅视频内容，分母=视频曝光量）', 8)
ws3.append([])
hdr3 = ['渠道', '视频内容数', '视频曝光量', '3秒完播率', '5秒完播率', '全程完播率', '平均观看时长(s)', '口径备注']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
for ch in CH:
    if ch in VCOMP:
        n, ve, r3, r5, rf, avg = VCOMP[ch]
        ws3.append([ch, n, ve, f'{r3*100:.1f}%', f'{r5*100:.1f}%', f'{rf*100:.1f}%', avg,
                    '小红书仅12篇视频笔记计入' if ch == '小红书' else '全部内容为视频'])
    else:
        ws3.append([ch, '—', '—', 'N/A(图文)', 'N/A(图文)', 'N/A(图文)', '—', '公众号图文推文无完播指标'])
autowidth(ws3, [10, 12, 12, 12, 12, 12, 16, 40]); wrap_all(ws3, ws3.max_row - len(CH))
wb.save(os.path.join(ATT, '附件02_2026年9月互动与完播指标明细.xlsx')); print('att02 done')

# ============ 10. 附件03 转化漏斗与归因数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '转化漏斗'
write_title(ws, f'棉朵BloomBaby · 附件03 {PERIOD}转化漏斗与归因数据 · 分渠道漏斗', 10)
ws.append([])
hdr = ['渠道', '曝光量', '组件点击人数', 'CTR', '加购人数', '加购率(÷曝光)', '点击后加购率(÷点击)',
       '归因成交人数', '成交转化率(÷加购)', '内容成交率(÷曝光)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for ch in CH:
    ws.append([ch, EXPO[ch], CLICK[ch], f'{CTR[ch]*100:.2f}%', CART[ch],
               f'{CART_RATE[ch]*100:.2f}%', f'{CART_CLICK[ch]*100:.2f}%',
               ORDN[ch], f'{ORD_CART[ch]*100:.2f}%', f'{ORD_EXPO[ch]*100:.3f}%'])
ws.append(['合计', TOT_EXPO, sum(CLICK.values()), '—', sum(CART.values()),
           f'{sum(CART.values())/TOT_EXPO*100:.2f}%', f'{sum(CART.values())/sum(CLICK.values())*100:.2f}%',
           TOT_ORDN, f'{TOT_ORDN/sum(CART.values())*100:.2f}%', f'{TOT_ORDN/TOT_EXPO*100:.3f}%'])
autowidth(ws, [10, 12, 14, 10, 10, 14, 18, 14, 18, 18]); wrap_all(ws, ws.max_row - len(CH) - 1)

ws2 = wb.create_sheet('归因GMV与窗口')
write_title(ws2, f'棉朵BloomBaby · 附件03 · {PERIOD}归因成交GMV、客单价与归因窗口', 6)
ws2.append([])
hdr2 = ['渠道', '归因成交人数', '客单价(¥)', '归因成交GMV(¥)', '归因窗口', '点击口径(CTR分子)']
ws3rows = []
for ch in CH:
    ws3rows.append([ch, ORDN[ch], AOV[ch], ATTR_GMV[ch], ATTR_WIN[ch], CTR_DEF[ch]])
ws3rows.append(['合计', TOT_ORDN, '—', TOT_GMV, '分渠道窗口混合口径', '—'])
for r in ws3rows:
    ws2.append(r)
autowidth(ws2, [10, 14, 12, 16, 26, 34]); wrap_all(ws2, ws2.max_row - len(ws3rows) + 1)
ws2.append([])
ws2.append(['口径备注', '归因成交=分渠道归因窗口内由内容触达链路产生的去重成交；客单价=归因GMV÷归因成交人数；归因窗口分渠道不同（RULE-06），跨渠道GMV/ROI比较须先对齐窗口（CASE-03）'])
style_header(ws2, ws2.max_row, 2); wrap_all(ws2, ws2.max_row)

ws3 = wb.create_sheet('转化效率')
write_title(ws3, f'棉朵BloomBaby · 附件03 · {PERIOD}转化效率（ROI/CPS需结合附件01成本）', 6)
ws3.append([])
hdr3 = ['渠道', '内容成本(¥)', '归因GMV(¥)', '内容ROI', '千次成交成本CPS(元)', '备注']
for ch in CH:
    ws3.append([ch, COST[ch], ATTR_GMV[ch], f'{ROI[ch]:.2f}', f'{CPS[ch]:,.0f}',
                'ROI=归因GMV÷成本；CPS=成本÷归因成交人数×1000；归因窗分渠道不同'])
ws3.append(['合计', TOT_COST, TOT_GMV, f'{TOT_GMV/TOT_COST:.2f}', f'{TOT_COST/TOT_ORDN*1000:,.0f}',
            '合计ROI=725,300/660,000=1.10（混合归因窗口径）'])
autowidth(ws3, [10, 14, 14, 10, 20, 56]); wrap_all(ws3, ws3.max_row - len(CH) - 1)
wb.save(os.path.join(ATT, '附件03_2026年9月转化漏斗与归因数据.xlsx')); print('att03 done')

# ============ 11. 附件04 留存与口碑数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '粉丝与关注'
write_title(ws, f'棉朵BloomBaby · 附件04 {PERIOD}留存指标 · 粉丝与关注转化', 9)
ws.append([])
hdr = ['渠道', '期初粉丝', '期内新增关注', '覆盖人数', '关注转化率(÷覆盖)', '期内活跃粉丝', '次月回访粉丝', '30日回访率', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for ch in CH:
    ws.append([ch, FANS0[ch], NEWF[ch], REACH[ch], f'{F_RATE[ch]*100:.2f}%',
               FAN_ACT[ch], FAN_REV[ch], f'{REV_RATE[ch]*100:.2f}%',
               '关注转化率分母=覆盖人数（统一口径）'])
autowidth(ws, [10, 12, 14, 12, 20, 14, 14, 14, 34]); wrap_all(ws, ws.max_row - len(CH))
ws.append([])
ws.append(['口径备注', '关注转化率=新增关注÷覆盖人数（触达口径）；30日回访率=期内活跃粉丝中30日内再次活跃÷期内活跃粉丝；粉丝口径=平台粉丝非全域用户；分母若用曝光量结果差异见冲突标注C-04'])
style_header(ws, ws.max_row, 2); wrap_all(ws, ws.max_row)

ws2 = wb.create_sheet('口碑情感')
write_title(ws2, f'棉朵BloomBaby · 附件04 · {PERIOD}口碑指标 · 评论情感分析', 8)
ws2.append([])
hdr2 = ['渠道', '评论总数', '正面评论数', '中性评论数', '负面评论数', '负面占比', '正面占比', '中性占比']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for ch in CH:
    ws2.append([ch, CMT[ch], POS[ch], NEU[ch], NEG[ch],
               f'{NEG_RATE[ch]*100:.2f}%', f'{POS_RATE[ch]*100:.2f}%', f'{NEU_RATE[ch]*100:.2f}%'])
ws2.append(['合计', sum(CMT.values()), sum(POS.values()), sum(NEU.values()), sum(NEG.values()),
           f'{sum(NEG.values())/sum(CMT.values())*100:.2f}%', f'{sum(POS.values())/sum(CMT.values())*100:.2f}%',
           f'{sum(NEU.values())/sum(CMT.values())*100:.2f}%'])
autowidth(ws2, [10, 12, 14, 14, 14, 12, 12, 12]); wrap_all(ws2, ws2.max_row - len(CH) - 1)
ws2.append([])
ws2.append(['口径备注', '情感分析覆盖可解析文本评论；NLP置信度≥0.7计入统计，人工复核抽样10%；负面占比=负面数÷评论总数（越低越好），须同时关注负面绝对数与评论量基数差异'])
style_header(ws2, ws2.max_row, 2); wrap_all(ws2, ws2.max_row)
wb.save(os.path.join(ATT, '附件04_2026年9月留存与口碑数据.xlsx')); print('att04 done')

# ============ 12. 附件05 渠道口径规则与判例库 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道口径规则'
write_title(ws, '棉朵BloomBaby · 附件05 渠道口径规则库（RULE-01~08，指标体系适用）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '规则内容', '对指标体系的要求']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
    ['RULE-01', '曝光量口径', '抖音/视频号曝光量=播放量（开播即计，含自动播放）；小红书=笔记曝光合计；公众号=推文阅读量合计', '曝光量跨渠道不可直接加总排名，跨渠道比较限率类指标'],
    ['RULE-02', '覆盖人数口径', '覆盖人数=渠道内去重触达用户数；渠道间用户重叠不可去重', '覆盖人数合计=渠道触达合计（含重叠口径），对外须标注'],
    ['RULE-03', '互动口径', '互动=点赞+收藏+评论+分享四类；公众号「在看」为弱互动单列计入合计不并入点赞；小红书收藏=强种草信号', '互动率分子含在看；分项率按渠道可得性标注N/A'],
    ['RULE-04', '完播口径', '完播仅适用视频内容；分母=视频内容曝光量；小红书仅视频笔记（12/45篇）计入；公众号图文N/A', '完播三项指标仅对视频渠道+小红书视频笔记生效'],
    ['RULE-05', '点击口径', '「点击」分渠道定义：小红书=店铺组件/私信点击、抖音=商品卡/直播间点击、视频号=商品橱窗/卡片点击、公众号=阅读原文/菜单栏跳转', 'CTR跨渠道不可直接比较，须按渠道分档阈值'],
    ['RULE-06', '归因窗口', '抖音/视频号=点击后7日last-click；小红书=曝光后14日种草窗；公众号=点击后30日长尾窗', '归因GMV/成交率/ROI跨渠道比较须先对齐归因窗或标注窗口差异'],
    ['RULE-07', '留存口径', '关注转化率=新增关注÷覆盖人数；回访率=期内活跃粉丝中30日内再次活跃÷期内活跃粉丝', '粉丝口径=平台粉丝非全域用户；关注转化率分母统一为覆盖人数'],
    ['RULE-08', '口碑口径', '情感分析覆盖可解析文本评论；NLP置信度≥0.7计入，人工复核抽样10%', '负面占比=负面数÷评论总数；须同时报告负面绝对数防小样本误判'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [10, 14, 80, 44]); wrap_all(ws, ws.max_row - len(rules) + 1)

ws2 = wb.create_sheet('跨渠道判例')
write_title(ws2, '棉朵BloomBaby · 附件05 · 跨渠道口径差异判例库（CASE-01~05，历史复盘）', 5)
ws2.append([])
hdr2 = ['判例编号', '判例主题', '口径差异/问题', '错误做法与后果', '正确处理规则']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
cases = [
    ['CASE-01', 'CTR跨渠道直接排名', '「点击」定义分渠道：小红书=组件点击（曝光级意向）、公众号=阅读原文跳转（高意向）', '2026Q2曾以统一阈值排名得出"公众号转化最强"结论，误导预算向公众号倾斜', 'CTR按渠道分档阈值分别考核，禁止跨渠道直接排名'],
    ['CASE-02', '完播率分母混用', '小红书图文笔记无完播；完播分母=视频曝光量而非总曝光量', '曾以总曝光量为分母计算小红书完播率，数值被稀释约73%', '完播指标仅对视频内容生效，分母锁定视频曝光量'],
    ['CASE-03', 'ROI归因窗差异', '归因窗：抖音/视频号7日、小红书14日、公众号30日', '曾直接比较各渠道ROI得出"抖音ROI<1应砍投"结论，未考虑7日窗漏计长尾成交', '跨渠道ROI/成交率比较前须对齐归因窗，或标注窗口差异并谨慎解读'],
    ['CASE-04', '收藏信号误读', '小红书收藏=强种草信号（权重高于点赞）；公众号「在看」=弱互动', '曾将小红书收藏率低于抖音判为"种草质量差"，实际收藏/点赞比0.43为渠道特性', '收藏率按渠道基准分档；在看单列不并入点赞率'],
    ['CASE-05', '覆盖人数重复计算', '渠道间用户重叠约两成，渠道内去重但跨渠道不可去重', '曾将四渠道覆盖人数加总3,085,000当作"全域触达"对外汇报，高估约20%', '覆盖人数合计须标注「渠道合计（含重叠）」，全域去重口径另行统计'],
]
for r in cases:
    ws2.append(r)
autowidth(ws2, [10, 18, 56, 56, 44]); wrap_all(ws2, ws2.max_row - len(cases) + 1)

ws3 = wb.create_sheet('冗余冲突线索')
write_title(ws3, '棉朵BloomBaby · 附件05 · 指标冗余与冲突识别线索（预标注，待指标负责人裁决）', 5)
ws3.append([])
hdr3 = ['线索编号', '类型', '涉及指标', '线索说明', '处置建议方向']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
clues = [
    ['DUP-01', '冗余候选', '覆盖人数 vs 曝光量', '渠道内规模强相关（人均曝光1.49~1.66次/人），两者同升同降', '覆盖人数为主考核，曝光量为辅助规模指标，不重复设阈值'],
    ['DUP-02', '冗余候选', '点赞率 vs 互动率', '点赞率是互动率的子集（分子为部分）', '互动率为主考核，点赞率降为诊断指标'],
    ['DUP-03', '冗余候选', '3秒完播率 vs 5秒完播率', '两者高度相关，趋势一致', '5秒完播率为主考核，3秒为诊断指标'],
    ['DUP-04', '冗余候选', '加购率(÷曝光) vs 点击后加购率', '两者相差CTR因子，但含义不同：前者含流量效率、后者隔离点击质量', '保留两级口径，字典标注分母，不合并'],
    ['CONFLICT-01', '冲突候选', '公众号在看 vs 点赞', '在看为弱互动，不等同于点赞', '在看率单列考核，不并入点赞率'],
    ['CONFLICT-02', '冲突候选', 'CTR跨渠道', '点击定义分渠道（RULE-05）', '渠道分档阈值，不统一排名'],
    ['CONFLICT-03', '冲突候选', '关注转化率分母', '÷覆盖人数 vs ÷曝光量结果差异显著（如小红书1.44% vs 0.97%）', '统一为÷覆盖人数口径，÷曝光量版本仅作诊断'],
    ['CONFLICT-04', '冲突候选', '完播率适用范围', '小红书图文/公众号图文无完播', '完播指标仅对视频内容生效，图文渠道标注N/A'],
    ['CONFLICT-05', '冲突候选', 'ROI跨渠道', '归因窗7/14/30日混合（RULE-06）', '跨渠道比较须对齐归因窗或标注窗口差异'],
]
for r in clues:
    ws3.append(r)
autowidth(ws3, [12, 10, 40, 56, 52]); wrap_all(ws3, ws3.max_row - len(clues) + 1)
wb.save(os.path.join(ATT, '附件05_渠道口径规则与判例库.xlsx')); print('att05 done')

# ============ 13. deliverable《棉朵BloomBaby内容效果指标体系手册.xlsx》 ============
# Sheet1 指标体系总览
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '指标体系总览'
write_title(ws, f'棉朵BloomBaby · 内容效果指标体系手册 · 指标体系总览（{PERIOD}基线）', 6)
ws.append([])
ws.append(['层级', '指标编号', '指标名称', '考核口径摘要', '适用渠道', '分档方式'])
style_header(ws, 2, 6)
tree_rows = [
    ['根指标', 'MET-00', '内容归因成交GMV', '各渠道归因GMV合计（混合归因窗）', '全部渠道', '规模指标-同比/环比目标'],
    ['L1曝光', 'MET-01', '覆盖人数（去重触达）', '渠道内去重触达用户数', '全部渠道', '规模指标-环比增长率'],
    ['L1曝光', 'MET-02', '曝光量（播放/阅读合计）', '各渠道曝光量合计', '全部渠道', '规模指标-环比增长率'],
    ['L1曝光', 'MET-03', '篇均曝光', '曝光量÷发布量', '全部渠道', '合格/良好/优秀三档'],
    ['L1曝光', 'MET-04', '千次触达成本CPT', '成本÷覆盖×1000', '全部渠道', '合格/良好/优秀三档(越低越好)'],
    ['L1曝光', 'MET-05', '千次曝光成本CPM', '成本÷曝光×1000', '全部渠道', '合格/良好/优秀三档(越低越好)'],
    ['L2互动', 'MET-06', '互动总量', '点赞+收藏+评论+分享(+在看)', '全部渠道', '规模指标-环比增长率'],
    ['L2互动', 'MET-07', '互动率', '互动合计÷曝光量', '全部渠道', '合格/良好/优秀三档'],
    ['L2互动', 'MET-08', '点赞率', '点赞÷曝光量', '小红书/抖音/视频号', '合格/良好/优秀三档(诊断)'],
    ['L2互动', 'MET-09', '收藏率', '收藏÷曝光量', '全部渠道', '合格/良好/优秀三档'],
    ['L2互动', 'MET-10', '评论率', '评论÷曝光量', '全部渠道', '合格/良好/优秀三档'],
    ['L2互动', 'MET-11', '分享率', '分享÷曝光量', '全部渠道', '合格/良好/优秀三档'],
    ['L2互动', 'MET-12', '在看率', '在看÷阅读量', '公众号', '合格/良好/优秀三档'],
    ['L2互动', 'MET-13', '千次互动成本CPE', '成本÷互动×1000', '全部渠道', '合格/良好/优秀三档(越低越好)'],
    ['L3完播', 'MET-14', '3秒完播率', '3s完播÷视频曝光', '视频渠道+小红书视频笔记', '合格/良好/优秀三档(诊断)'],
    ['L3完播', 'MET-15', '5秒完播率', '5s完播÷视频曝光', '视频渠道+小红书视频笔记', '合格/良好/优秀三档'],
    ['L3完播', 'MET-16', '全程完播率', '全程完播÷视频曝光', '视频渠道+小红书视频笔记', '合格/良好/优秀三档'],
    ['L3完播', 'MET-17', '平均观看时长', '总观看时长÷视频曝光', '视频渠道+小红书视频笔记', '合格/良好/优秀三档'],
    ['L4转化', 'MET-18', '点击率CTR', '点击÷曝光量', '全部渠道(分渠道阈值)', '渠道分档阈值'],
    ['L4转化', 'MET-19', '加购率', '加购÷曝光量', '全部渠道', '合格/良好/优秀三档'],
    ['L4转化', 'MET-20', '点击后加购转化率', '加购÷点击', '全部渠道', '合格/良好/优秀三档'],
    ['L4转化', 'MET-21', '成交转化率', '归因成交÷加购', '全部渠道', '合格/良好/优秀三档'],
    ['L4转化', 'MET-22', '内容成交率', '归因成交÷曝光', '全部渠道', '合格/良好/优秀三档'],
    ['L4转化', 'MET-23', '归因成交人数', '归因成交去重人数', '全部渠道', '规模指标-环比增长率'],
    ['L4转化', 'MET-24', '归因成交GMV', '归因成交金额', '全部渠道', '规模指标-同比/环比目标'],
    ['L4转化', 'MET-25', '内容ROI', '归因GMV÷内容成本', '全部渠道', '合格/良好/优秀三档'],
    ['L4转化', 'MET-26', '千次成交成本CPS', '成本÷成交×1000', '全部渠道', '合格/良好/优秀三档(越低越好)'],
    ['L5留存', 'MET-27', '新增关注数', '期内新增关注', '全部渠道', '规模指标-环比增长率'],
    ['L5留存', 'MET-28', '关注转化率', '新增关注÷覆盖人数', '全部渠道', '合格/良好/优秀三档'],
    ['L5留存', 'MET-29', '30日回访率', '次月回访÷期内活跃粉丝', '全部渠道', '合格/良好/优秀三档'],
    ['L6口碑', 'MET-30', '负面情感占比', '负面评论÷评论总数', '全部渠道', '合格/良好/优秀三档(越低越好)'],
    ['L6口碑', 'MET-31', '正面情感占比', '正面评论÷评论总数', '全部渠道', '合格/良好/优秀三档'],
    ['L6口碑', 'MET-32', '中性情感占比', '中性评论÷评论总数', '全部渠道', '诊断指标不设分档'],
]
for r in tree_rows:
    ws.append(r)
autowidth(ws, [10, 10, 22, 52, 26, 34]); wrap_all(ws, ws.max_row - len(tree_rows) + 1)

# Sheet2 指标字典
ws2 = wb.create_sheet('指标字典')
write_title(ws2, '棉朵BloomBaby · 内容效果指标体系手册 · 指标字典（口径/数据源/归因窗口/分档阈值）', 9)
ws2.append([])
hdr2 = ['指标编号', '指标名称', '层级', '计算口径（分子÷分母）', '数据源', '归因窗口', '适用渠道', '分档阈值（合格/良好/优秀）', '口径备注']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for m in METRICS:
    ws2.append(list(m))
autowidth(ws2, [10, 20, 8, 46, 44, 34, 24, 52, 52]); wrap_all(ws2, ws2.max_row - len(METRICS) + 1)

# Sheet3 基线核算与分档
ws3 = wb.create_sheet('基线核算与分档')
write_title(ws3, f'棉朵BloomBaby · 内容效果指标体系手册 · {PERIOD}各渠道基线核算与分档判定', 7)
ws3.append([])
hdr3 = ['指标编号', '指标名称', '小红书', '抖音', '视频号', '公众号', '分档判定说明']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))

THR_TEXT = {
    'MET-03': '合格≥22,000/良好≥32,000/优秀≥40,000',
    'MET-04': '优秀≤200/良好≤225/合格≤250(元)',
    'MET-05': '优秀≤140/良好≤160/合格≤190(元)',
    'MET-07': '合格≥7.0%/良好≥10.5%/优秀≥13.0%',
    'MET-08': '合格≥4.0%/良好≥6.5%/优秀≥7.5%',
    'MET-09': '合格≥1.5%/良好≥2.5%/优秀≥3.0%',
    'MET-10': '合格≥0.8%/良好≥1.2%/优秀≥1.5%',
    'MET-11': '合格≥0.7%/良好≥1.2%/优秀≥1.8%',
    'MET-12': '合格≥3.5%/良好≥4.5%/优秀≥5.5%',
    'MET-13': '优秀≤1,100/良好≤1,500/合格≤2,000(元)',
    'MET-14': '合格≥60%/良好≥68%/优秀≥72%',
    'MET-15': '合格≥45%/良好≥53%/优秀≥57%',
    'MET-16': '合格≥25%/良好≥32%/优秀≥38%',
    'MET-17': '合格≥15s/良好≥19s/优秀≥22s',
    'MET-18': '渠道分档：小红书3.5/4.5/5.5%、抖音5.0/6.5/8.0%、视频号3.0/4.0/5.0%、公众号7.0/8.5/10.5%',
    'MET-19': '合格≥1.5%/良好≥2.2%/优秀≥3.0%',
    'MET-20': '合格≥35%/良好≥40%/优秀≥45%',
    'MET-21': '合格≥12%/良好≥15%/优秀≥18%',
    'MET-22': '合格≥0.15%/良好≥0.25%/优秀≥0.40%',
    'MET-25': '合格≥1.0/良好≥1.3/优秀≥1.6',
    'MET-26': '优秀≤45,000/良好≤60,000/合格≤80,000(元)',
    'MET-28': '合格≥1.2%/良好≥1.4%/优秀≥1.8%',
    'MET-29': '合格≥16%/良好≥20%/优秀≥25%',
    'MET-30': '优秀≤5.0%/良好≤7.0%/合格≤9.0%(越低越好)',
    'MET-31': '合格≥65%/良好≥70%/优秀≥74%',
}

def fmt_val(mid, ch, v):
    if v is None:
        return 'N/A'
    name = next(m[1] for m in METRICS if m[0] == mid)
    if mid == 'MET-25':
        return f'{v:.2f}'
    if mid == 'MET-22':
        return f'{v*100:.3f}%'
    if '率' in name or '占比' in name:
        return f'{v*100:.2f}%'
    if mid in ('MET-17',):
        return f'{v:.1f}s'
    if '成本' in name:
        return f'{v:,.0f}'
    if mid in ('MET-24', 'MET-00'):
        return f'¥{v:,.0f}'
    if isinstance(v, float):
        return f'{v:,.1f}'
    return f'{v:,}'

GRADES = {}
for mid, name, vals, thr, d in BASE_ROWS:
    thr_show = THR_TEXT.get(mid, thr if thr in ('规模指标', '诊断指标') else '渠道分档阈值')
    ws3.append([mid, name] + [fmt_val(mid, ch, vals[ch]) for ch in CH] + [thr_show])
    GRADES[mid] = {ch: baseline_grade(mid, ch) for ch in CH}
# 追加分档判定列块（长表更清晰：再加一段判定表）
autowidth(ws3, [10, 22, 12, 12, 12, 12, 30]); wrap_all(ws3, ws3.max_row - len(BASE_ROWS) + 1)

ws3b = wb.create_sheet('分档判定明细')
write_title(ws3b, f'棉朵BloomBaby · 内容效果指标体系手册 · {PERIOD}分档判定明细（合格/良好/优秀；不达标=低于合格线）', 7)
ws3b.append([])
hdr3b = ['指标编号', '指标名称', '小红书判定', '抖音判定', '视频号判定', '公众号判定', '判定依据']
ws3b.append(hdr3b); style_header(ws3b, ws3b.max_row, len(hdr3b))
for mid, name, vals, thr, d in BASE_ROWS:
    basis = '规模指标不设统一阈值，按环比增长率考核' if thr == '规模指标' else \
            '诊断指标不设分档' if thr == '诊断指标' else \
            'CTR按渠道分档阈值（口径差异见判例CASE-01）' if thr == 'CHANNEL' else \
            f'阈值：{THR_TEXT.get(mid, thr)}（{"越低越好" if d=="rev" else "越高越好"}）'
    ws3b.append([mid, name] + [GRADES[mid][ch] for ch in CH] + [basis])
autowidth(ws3b, [10, 22, 12, 12, 12, 12, 56]); wrap_all(ws3b, ws3b.max_row - len(BASE_ROWS) + 1)

# Sheet4 跨渠道口径判例
ws4 = wb.create_sheet('跨渠道口径判例')
write_title(ws4, '棉朵BloomBaby · 内容效果指标体系手册 · 跨渠道口径差异判例与处理规则', 5)
ws4.append([])
hdr4 = ['判例编号', '判例主题', '口径差异', '本期数据表现', '处理规则']
ws4.append(hdr4); style_header(ws4, ws4.max_row, len(hdr4))
case_rows = [
    ['CASE-01', 'CTR跨渠道', '「点击」定义分渠道：小红书组件点击/抖音商品卡/视频号橱窗/公众号阅读原文跳转',
     f"CTR={CH[0]}{CTR['小红书']*100:.2f}%/{CH[1]}{CTR['抖音']*100:.2f}%/{CH[2]}{CTR['视频号']*100:.2f}%/{CH[3]}{CTR['公众号']*100:.2f}%",
     '按渠道分档阈值分别考核（小红书3.5/4.5/5.5、抖音5.0/6.5/8.0、视频号3.0/4.0/5.0、公众号7.0/8.5/10.5），禁止统一排名'],
    ['CASE-02', '完播率分母', '小红书仅视频笔记计入；分母=视频曝光量非总曝光量',
     f"小红书视频笔记{XHS_VIDEO_N}篇/视频曝光{XHS_VIDEO_EXPO:,}（总曝光{EXPO['小红书']:,}的{XHS_VIDEO_EXPO/EXPO['小红书']*100:.1f}%）；公众号图文N/A",
     '完播指标仅对视频内容生效；小红书分母锁定视频笔记曝光量'],
    ['CASE-03', 'ROI归因窗', '归因窗：抖音/视频号7日、小红书14日、公众号30日',
     f"ROI={CH[0]}{ROI['小红书']:.2f}/{CH[1]}{ROI['抖音']:.2f}/{CH[2]}{ROI['视频号']:.2f}/{CH[3]}{ROI['公众号']:.2f}；抖音<1.0受7日窗漏计长尾影响",
     '跨渠道ROI/成交率比较前对齐归因窗，或标注窗口差异并谨慎解读；本期抖音ROI0.98不达标须结合窗口因素归因'],
    ['CASE-04', '收藏信号', '小红书收藏=强种草信号；公众号在看=弱互动',
     f"收藏率={CH[0]}{FAV_RATE['小红书']*100:.2f}%/{CH[1]}{FAV_RATE['抖音']*100:.2f}%/{CH[2]}{FAV_RATE['视频号']*100:.2f}%/{CH[3]}{FAV_RATE['公众号']*100:.2f}%；在看率{WOW_RATE['公众号']*100:.2f}%单列",
     '收藏率按渠道基准分档；在看率单列不并入点赞率'],
    ['CASE-05', '覆盖人数口径', '渠道内去重、渠道间不可去重（重叠约两成）',
     f"覆盖人数合计{TOT_REACH:,}=渠道触达合计（含重叠），非全域去重口径",
     '对外口径标注「渠道合计（含重叠）」；全域去重触达另行统计'],
]
for r in case_rows:
    ws4.append(r)
autowidth(ws4, [10, 16, 52, 60, 56]); wrap_all(ws4, ws4.max_row - len(case_rows) + 1)

# Sheet5 冗余与冲突标注
ws5 = wb.create_sheet('冗余与冲突标注')
write_title(ws5, '棉朵BloomBaby · 内容效果指标体系手册 · 指标冗余与冲突标注及处置', 6)
ws5.append([])
ws5.append(['标注编号', '类型', '涉及指标', '判定依据', '处置结论'])
style_header(ws5, 2, 6)
ann_rows = [
    ['R-01', '冗余', '覆盖人数(MET-01) vs 曝光量(MET-02)', '渠道内规模强相关：人均曝光小红书1.49/抖音1.61/视频号1.66/公众号1.08次',
     '覆盖人数为主考核指标（去重口径更接近真实触达），曝光量为辅助规模指标；两者不重复设统一阈值，曝光量按环比考核'],
    ['R-02', '冗余', '点赞率(MET-08) vs 互动率(MET-07)', '点赞率分子为互动率分子子集，趋势同向',
     '互动率为L2主考核指标；点赞率降为诊断指标保留（分渠道可得性差异：公众号N/A）'],
    ['R-03', '冗余', '3秒完播率(MET-14) vs 5秒完播率(MET-15)', '完播率两档高度相关（阈值档位判定一致：抖音优秀/小红书良好/视频号合格-不达标）',
     '5秒完播率为完播层主考核指标；3秒完播率为诊断指标（识别"3秒流失"问题）'],
    ['R-04', '冗余', '加购率(MET-19) vs 点击后加购率(MET-20)', '两者相差CTR因子：加购率=CTR×点击后加购率',
     '保留两级口径不合并：加购率衡量全漏斗效率（含流量质量），点击后加购率隔离点击后承接质量；字典已标注分母'],
    ['R-05', '冗余', '归因成交GMV(MET-24) vs 内容成交率(MET-22)', 'GMV为金额口径、成交率为数量口径，客单价差异导致排序不一致',
     'GMV为北极星与规模考核口径；内容成交率为效率诊断指标；二者互补不互替'],
    ['C-01', '冲突', '公众号在看 vs 点赞', '在看=弱互动信号，不等同于点赞',
     '在看率(MET-12)单列考核；点赞率(MET-08)对公众号标注N/A，禁止合并'],
    ['C-02', '冲突', 'CTR跨渠道(MET-18)', '「点击」定义分渠道（RULE-05/CASE-01）',
     '按渠道分档阈值分别考核；跨渠道CTR排名禁止进入考核报表'],
    ['C-03', '冲突', '关注转化率分母(MET-28)', '÷覆盖人数 vs ÷曝光量结果差异显著（小红书1.44% vs 0.97%）',
     '统一为÷覆盖人数口径；÷曝光量版本仅作诊断不进入考核'],
    ['C-04', '冲突', '完播率适用范围(MET-14~17)', '小红书图文笔记与公众号图文无完播概念',
     '完播指标仅对视频内容生效；图文渠道/图文笔记标注N/A，考核分母=视频曝光量'],
    ['C-05', '冲突', 'ROI跨渠道(MET-25)', '归因窗7/14/30日混合（RULE-06/CASE-03）',
     '跨渠道ROI比较前对齐归因窗或标注窗口差异；本期抖音ROI0.98不达标已结合窗口因素解读'],
]
for r in ann_rows:
    ws5.append(r)
autowidth(ws5, [10, 8, 44, 60, 72]); wrap_all(ws5, ws5.max_row - len(ann_rows) + 1)
wb.save(os.path.join(DEL, '棉朵BloomBaby内容效果指标体系手册.xlsx')); print('deliverable done')

# ============ 14. stats.json ============
def r2(x):
    return round(x, 2)

stats = dict(
    period=PERIOD,
    channels=CH,
    pub=PUB, form=FORM, expo=EXPO, reach=REACH, cost=COST,
    tot_pub=TOT_PUB, tot_expo=TOT_EXPO, tot_reach=TOT_REACH, tot_cost=TOT_COST,
    xhs_split=dict(video_n=XHS_VIDEO_N, video_expo=XHS_VIDEO_EXPO, image_n=XHS_IMAGE_N, image_expo=XHS_IMAGE_EXPO),
    like=LIKE, fav=FAV, cmt=CMT, share=SHARE, wow=WOW, eng=ENG, tot_eng=TOT_ENG,
    vcomp=VCOMP,
    click=CLICK, cart=CART, ordn=ORDN, aov=AOV, attr_gmv=ATTR_GMV, attr_win=ATTR_WIN, ctr_def=CTR_DEF,
    tot_ordn=TOT_ORDN, tot_gmv=TOT_GMV,
    fans0=FANS0, newf=NEWF, fan_act=FAN_ACT, fan_rev=FAN_REV,
    neg=NEG, pos=POS, neu=NEU,
    rates=dict(
        eng_rate={ch: r2(ENG_RATE[ch]*100) for ch in CH},
        like_rate={ch: (r2(LIKE_RATE[ch]*100) if LIKE_RATE[ch] is not None else None) for ch in CH},
        fav_rate={ch: r2(FAV_RATE[ch]*100) for ch in CH},
        cmt_rate={ch: r2(CMT_RATE[ch]*100) for ch in CH},
        share_rate={ch: r2(SHARE_RATE[ch]*100) for ch in CH},
        wow_rate={ch: (r2(WOW_RATE[ch]*100) if WOW_RATE[ch] is not None else None) for ch in CH},
        avg_expo={ch: r2(AVG_EXPO[ch]) for ch in CH},
        cpt={ch: r2(CPT[ch]) for ch in CH}, cpm={ch: r2(CPM[ch]) for ch in CH}, cpe={ch: r2(CPE[ch]) for ch in CH},
        ctr={ch: r2(CTR[ch]*100) for ch in CH},
        cart_rate={ch: r2(CART_RATE[ch]*100) for ch in CH},
        cart_click={ch: r2(CART_CLICK[ch]*100) for ch in CH},
        ord_cart={ch: r2(ORD_CART[ch]*100) for ch in CH},
        ord_expo={ch: round(ORD_EXPO[ch]*100, 3) for ch in CH},
        roi={ch: r2(ROI[ch]) for ch in CH}, cps={ch: r2(CPS[ch]) for ch in CH},
        f_rate={ch: r2(F_RATE[ch]*100) for ch in CH},
        rev_rate={ch: r2(REV_RATE[ch]*100) for ch in CH},
        neg_rate={ch: r2(NEG_RATE[ch]*100) for ch in CH},
        pos_rate={ch: r2(POS_RATE[ch]*100) for ch in CH},
        neu_rate={ch: r2(NEU_RATE[ch]*100) for ch in CH},
    ),
    grades={mid: GRADES[mid] for mid, *_ in BASE_ROWS},
    metric_count=len(METRICS),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
