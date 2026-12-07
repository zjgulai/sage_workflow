#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037526644166419 评估客户影响程度（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby VIP/高净值客户投诉影响评估——
#   2025年Q4受理VIP及以上会员投诉15起，基准日2025-12-31；
#   影响综合分=0.30×客户价值+0.20×历史投诉+0.30×媒体风险+0.20×品类敏感+安全健康加成(+20)；
#   品牌声誉放大系数=1+层级系数+媒体系数；挽留净收益=LTV×p×r-B；差异化响应R1~R4。
# 自包含：客户档案/事件/舆情/参数全部内联；样式复用 tmp/package_template/xlsx_common.py
import json, os, sys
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
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BASE = '2025-12-31'                # 评估基准日
WINDOW = '2025-10-01~12-31'        # 投诉统计窗口（2025年Q4）
HIST_WINDOW = '2024-01-01~2025-12-31'  # 近24月口径

# ---- 规则常量（与附件01 IMP-01~12 一致）----
TIER_GOLD_MIN = 300000             # 金牌：近24月消费额≥30万
TIER_PLAT_MIN, TIER_VIP_MIN = 100000, 30000   # 白金[10万,30万) VIP[3万,10万)
CLV_DIV = 3000                     # 客户价值分=消费额÷3000（顶格100）
HIST_STEP = 25                     # 历史投诉分=次数×25（顶格100）
MEDIA_MENTION_W = 0.1              # 媒体风险分=提及量×0.1
MEDIA_BIGV_W, MEDIA_MEDIA_W, MEDIA_HOT_W = 20, 25, 30
CAT_SCORE = {'奶粉': 90, '纸尿裤': 85, '婴童洗护': 75, '辅食': 70,
             '出行装备': 55, '玩具': 50, '童装': 45, '服务类': 40}
SAFE_BONUS = 20                    # 安全健康加成
W_CLV, W_HIST, W_MEDIA, W_CAT = 0.30, 0.20, 0.30, 0.20
LVL = [(80, '极高'), (60, '高'), (40, '中'), (0, '低')]
TIER_COEF = {'金牌': 0.30, '白金': 0.20, 'VIP': 0.10}
MEDIA_COEF_HI, MEDIA_COEF_MID = 0.20, 0.10   # 媒体分≥60 / [30,60)
P_BASE = {'极高': 0.55, '高': 0.45, '中': 0.30, '低': 0.12}
P_HIST_BONUS, P_SAFE_BONUS, P_CAP = 0.05, 0.05, 0.65
R_RETAIN = {'极高': 0.15, '高': 0.20, '中': 0.25, '低': 0.30}
BUDGET = {'金牌': 8000, '白金': 4000, 'VIP': 2000}
LTV_YEARS, LTV_MARGIN = 3, 0.30
RESP = {
 ('金牌', '极高'): 'R1', ('金牌', '高'): 'R1', ('金牌', '中'): 'R2', ('金牌', '低'): 'R3',
 ('白金', '极高'): 'R1', ('白金', '高'): 'R2', ('白金', '中'): 'R2', ('白金', '低'): 'R3',
 ('VIP', '极高'): 'R2', ('VIP', '高'): 'R2', ('VIP', '中'): 'R3', ('VIP', '低'): 'R4',
}
RESP_TIME = {
 'R1': ('1小时', '4小时', '72小时', '专属客户经理+客服总监双线', 'VP审批'),
 'R2': ('2小时', '8小时', '96小时', '专属客服+客服主管', '总监审批'),
 'R3': ('4小时', '24小时', '120小时', 'VIP专席客服', '主管审批'),
 'R4': ('8小时', '48小时', '168小时', '常规客服通道', '标准审批'),
}

def tier_of(spend):
    if spend >= TIER_GOLD_MIN: return '金牌'
    if spend >= TIER_PLAT_MIN: return '白金'
    return 'VIP'

def lvl_of(s):
    for th, t in LVL:
        if s >= th: return t

# ============================================================
# 附件02 数据源：VIP客户档案（15家）
# (cid, 会员等级, 近24月消费额元, 注册年限, 近24月投诉次数, NPS, 专属客户经理, 主力渠道, 备注)
# ============================================================
CUSTOMERS = [
 ('C01', '金牌', 800000, 8, 3, 62, '是', '天猫+线下门店', '高净值早期会员，多孩家庭'),
 ('C02', '白金', 220000, 6, 1, 71, '是', '抖音直播', '直播渠道为主的高复购客户'),
 ('C03', 'VIP',  50000,  3, 0, 88, '否', '天猫',       'NPS高、首次投诉客户'),
 ('C04', '白金', 260000, 7, 2, 66, '是', '线下门店',   '线下门店高复购客户'),
 ('C05', '金牌', 350000, 5, 4, 45, '是', '抖音+快手',  '复购活跃但NPS偏低'),
 ('C06', 'VIP',  70000,  4, 1, 74, '否', '跨境',       '海淘渠道客户'),
 ('C07', '白金', 150000, 6, 0, 82, '是', '天猫',       '高NPS稳定客户'),
 ('C08', '金牌', 550000, 9, 1, 58, '是', '线下+天猫',  '9年老会员，高客单'),
 ('C09', 'VIP',  35000,  2, 2, 69, '否', '快手',       '新客，低客单'),
 ('C10', '白金', 290000, 8, 3, 60, '是', '线下门店',   '高价值白金，临期敏感'),
 ('C11', '金牌', 420000, 7, 0, 77, '是', '天猫',       '高NPS金牌客户'),
 ('C12', 'VIP',  90000,  5, 3, 55, '是', '抖音',       '复购活跃但投诉偏多'),
 ('C13', '白金', 180000, 4, 2, 68, '否', '天猫',       '标准白金客户'),
 ('C14', 'VIP',  60000,  3, 1, 72, '否', '跨境',       '跨境渠道客户'),
 ('C15', '白金', 200000, 5, 4, 51, '是', '抖音',       '复购活跃，NPS偏低'),
]
CUST = {c[0]: c for c in CUSTOMERS}
# 分层一致性核验：等级字段必须与消费额阈值一致
for c in CUSTOMERS:
    assert c[1] == tier_of(c[2]), f'{c[0]} tier mismatch: {c[1]} vs {tier_of(c[2])}'

# ============================================================
# 附件03 数据源：投诉事件明细（15起，Q4窗口内）
# (eid, cid, 受理日期, 涉诉品类, 投诉类型, 摘要, 涉诉订单金额, 安全健康, 核验状态, 处理状态)
# ============================================================
EVENTS = [
 ('E01', 'C01', '2025-11-18', '奶粉',       '质量异物/变质', '爱他美奶粉罐内发现黑色异物，宝宝食用后呕吐送医', 1280, '是', '核验中', '处理中'),
 ('E02', 'C02', '2025-11-22', '纸尿裤',     '安全健康',       '纸尿裤使用后宝宝臀部大片红疹，疑似过敏', 860, '是', '已核验', '处理中'),
 ('E03', 'C03', '2025-11-25', '婴童洗护',   '安全健康',       '洗护液使用后宝宝皮肤干燥脱皮', 320, '是', '已核验', '处理中'),
 ('E04', 'C04', '2025-11-28', '纸尿裤',     '物流破损',       '整箱纸尿裤快递破损，内袋受潮', 2100, '否', '已核验', '已赔付'),
 ('E05', 'C05', '2025-12-02', '服务类',     '退款拖延',       '客服承诺退款3工作日到账，实际拖延18天', 560, '否', '已核验', '处理中'),
 ('E06', 'C06', '2025-12-05', '辅食',       '安全健康',       '米粉罐内发现金属小碎片', 188, '是', '核验中', '处理中'),
 ('E07', 'C07', '2025-12-08', '童装',       '质量',           '童装收到色差严重，与详情页不符', 450, '否', '已核验', '已补偿'),
 ('E08', 'C08', '2025-12-10', '玩具',       '安全健康',       '积木含小零件存在吞咽风险，3岁以下禁忌标识缺失', 680, '是', '核验中', '处理中'),
 ('E09', 'C09', '2025-12-12', '出行装备',   '质量',           '婴儿车轮子脱落致推车倾倒', 1299, '否', '已核验', '处理中'),
 ('E10', 'C10', '2025-12-15', '奶粉',       '质量/信任',      '收到临期奶粉（剩余保质期不足1个月），未提前告知', 2380, '否', '已核验', '处理中'),
 ('E11', 'C11', '2025-12-18', '服务类',     '服务态度',       '线下门店导购态度恶劣，拒绝出示检测报告', 0, '否', '已核验', '处理中'),
 ('E12', 'C12', '2025-12-20', '奶粉（跨境）','物流时效',      '跨境奶粉清关延误35天，错过喂养窗口', 1560, '否', '核验中', '处理中'),
 ('E13', 'C13', '2025-12-23', '纸尿裤',     '质量',           '尺码发错（发S码应为M码），影响使用', 720, '否', '已核验', '已补发'),
 ('E14', 'C14', '2025-12-26', '婴童洗护',   '服务/缺货',      '洗护液缺货，退款流程拖延21天', 260, '否', '核验中', '处理中'),
 ('E15', 'C15', '2025-12-29', '奶粉',       '质量',           '奶粉结块无法冲泡，二次投诉同一批次问题', 1980, '否', '核验中', '处理中'),
]
EVT = {e[0]: e for e in EVENTS}
assert len(EVENTS) == 15 and len({e[1] for e in EVENTS}) == 15  # 一客一事件

def cat_key(cat):
    return cat.replace('（跨境）', '')

# ============================================================
# 附件04 数据源：舆情与媒体监测（15起，与事件一一对应）
# (eid, 监测窗口, 总提及量, 大V关注数, 媒体报道数, 热搜标记, 主要平台分布, 风险描述)
# ============================================================
MEDIA = [
 ('E01', '2025-11-18~12-31', 1800, 1, 1, '是', '微博1200/小红书400/抖音200', '母婴大V转发+本地媒体跟进，登上热搜'),
 ('E02', '2025-11-22~12-31', 600,  1, 0, '否', '小红书450/微博150',           '母婴博主种草帖翻车，评论区发酵'),
 ('E03', '2025-11-25~12-31', 120,  0, 0, '否', '小红书80/微博40',              '社群零星讨论，无大V介入'),
 ('E04', '2025-11-28~12-31', 80,   0, 0, '否', '微博50/小红书30',               '物流破损类常规吐槽'),
 ('E05', '2025-12-02~12-31', 300,  0, 0, '否', '微博200/黑猫投诉100',           '黑猫投诉平台发酵，客服拖延引不满'),
 ('E06', '2025-12-05~12-31', 250,  1, 0, '否', '小红书150/微博100',             '辅食安全话题下大V转发'),
 ('E07', '2025-12-08~12-31', 30,   0, 0, '否', '微博20/小红书10',               '低热度色差吐槽'),
 ('E08', '2025-12-10~12-31', 500,  1, 1, '否', '微博300/抖音200',               '3C测评博主质疑安全标识，媒体跟进'),
 ('E09', '2025-12-12~12-31', 40,   0, 0, '否', '微博25/小红书15',               '婴儿车质量吐槽，未扩散'),
 ('E10', '2025-12-15~12-31', 150,  0, 0, '否', '小红书100/微博50',              '临期发货引发信任讨论'),
 ('E11', '2025-12-18~12-31', 60,   0, 0, '否', '微博40/小红书20',               '门店服务吐槽，影响有限'),
 ('E12', '2025-12-20~12-31', 100,  0, 0, '否', '微博60/小红书40',               '跨境延误吐槽，未上热搜'),
 ('E13', '2025-12-23~12-31', 20,   0, 0, '否', '微博15/小红书5',                '尺码发错低热度反馈'),
 ('E14', '2025-12-26~12-31', 35,   0, 0, '否', '微博20/小红书15',               '缺货退款拖延吐槽'),
 ('E15', '2025-12-29~12-31', 400,  1, 0, '否', '微博250/小红书150',             '二次投诉引发老客圈讨论，大V转发'),
]
MED = {m[0]: m for m in MEDIA}
assert set(MED) == set(EVT)

# ============================================================
# 评估计算（IMP-03~11）
# ============================================================
def clv_score(spend):      # IMP-03
    return min(round(spend / CLV_DIV), 100)

def hist_score(hist):      # IMP-04
    return min(hist * HIST_STEP, 100)

def media_score(m):        # IMP-05：m=(提及量,大V,媒体,热搜0/1)
    return round(min(m[2] * MEDIA_MENTION_W + m[3] * MEDIA_BIGV_W
                     + m[4] * MEDIA_MEDIA_W + (30 if m[5] == '是' else 0), 100), 2)

def impact_of(eid):
    e, c, m = EVT[eid], CUST[EVT[eid][1]], MED[eid]
    clv, hs = clv_score(c[2]), hist_score(c[4])
    ms, cs = media_score(m), CAT_SCORE[cat_key(e[3])]
    safe = e[7] == '是'
    sb = SAFE_BONUS if safe else 0
    s = round(W_CLV * clv + W_HIST * hs + W_MEDIA * ms + W_CAT * cs + sb, 2)
    lvl = lvl_of(s)
    mcoef = 0.20 if ms >= 60 else (0.10 if ms >= 30 else 0.0)   # IMP-09 媒体系数
    rcoef = 1 + TIER_COEF[c[1]] + mcoef
    rep = round(s * rcoef, 2)
    # IMP-10 挽留测算
    ltv = round(c[2] * LTV_YEARS * LTV_MARGIN)                  # 消费额×3×30%
    p = min(P_BASE[lvl] + (P_HIST_BONUS if c[4] >= 3 else 0)
            + (P_SAFE_BONUS if safe else 0), P_CAP)
    r = R_RETAIN[lvl]
    b = BUDGET[c[1]]
    loss_no = round(ltv * p, 2)
    loss_yes = round(ltv * p * (1 - r) + b, 2)
    net = round(ltv * p * r - b, 2)
    rec = '投入专属挽留' if net > 0 else '不追加专属预算（标准流程）'
    resp = RESP[(c[1], lvl)]
    rt = RESP_TIME[resp]
    return dict(eid=eid, cid=c[0], tier=c[1], spend=c[2], hist=c[4], nps=c[5],
                date=e[2], cat=e[3], ctype=e[4], summary=e[5], order=e[6],
                safe=safe, verify=e[8], status=e[9],
                clv=clv, hs=hs, ms=ms, cs=cs, sb=sb, s=s, lvl=lvl,
                mcoef=mcoef, rcoef=rcoef, rep=rep,
                mentions=m[2], bigv=m[3], median=m[4], hot=m[5],
                platforms=m[6], risk_desc=m[7],
                ltv=ltv, p=p, r=r, b=b, loss_no=loss_no, loss_yes=loss_yes,
                net=net, rec=rec, resp=resp,
                resp_time=rt)

RES = {e[0]: impact_of(e[0]) for e in EVENTS}

# ---- 验证打印 ----
print('事件数=%d 客户数=%d' % (len(RES), len(CUSTOMERS)))
print('影响等级分布:', dict(Counter(r['lvl'] for r in RES.values())))
print('响应等级分布:', dict(Counter(r['resp'] for r in RES.values())))
print('挽留决策:', dict(Counter(r['rec'] for r in RES.values())))
print('会员分层:', dict(Counter(c[1] for c in CUSTOMERS)))
print('安全投诉:', [e for e in RES if RES[e]['safe']])
for eid in sorted(RES, key=lambda x: -RES[x]['rep']):
    r = RES[eid]
    print('%s %s %s S=%.2f %s coef=%.2f rep=%.2f | LTV=%d p=%.2f net=%s %s %s' % (
        eid, r['cid'], r['tier'], r['s'], r['lvl'], r['rcoef'], r['rep'],
        r['ltv'], r['p'], r['net'], r['rec'], r['resp']))

# ============================================================
# 附件01 影响评估规则 IMP-01~12
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估规则'
write_title(ws, '棉朵BloomBaby · 附件01 VIP客户投诉影响评估规则（IMP-01~12，基准日%s，窗口%s）' % (BASE, WINDOW), 4)
ws.append([])
hdr = ['规则编号', '指标/规则', '计算口径', '阈值与动作']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
 ['IMP-01', '评估对象与窗口', 'VIP及以上会员投诉事件；评估基准日2025-12-31；统计窗口2025年Q4（10-01~12-31）；历史口径=近24月（2024-01-01~2025-12-31）', '评估对象=附件03的15起事件全集，一客一事件'],
 ['IMP-02', '会员分层口径', '金牌=近24月消费额≥30万；白金=[10万,30万)；VIP=[3万,10万)；分层以附件02消费额字段为准', '本批次分层=金牌4家/白金6家/VIP5家'],
 ['IMP-03', '客户价值分', 'min(近24月消费额÷3000, 100)；¥3000=1分、¥30万=100分顶格', '分值保留整数'],
 ['IMP-04', '历史投诉频次分', 'min(近24月投诉次数×25, 100)；0次=0/1次=25/2次=50/3次=75/≥4次=100', '次数取自附件02，口径=近24月'],
 ['IMP-05', '媒体风险分', 'min(总提及量×0.1 + 大V关注数×20 + 媒体报道数×25 + 热搜标记×30, 100)；数据取自附件04', '四要素缺一不可；边界值就高'],
 ['IMP-06', '品类敏感度分', '奶粉90/纸尿裤85/婴童洗护75/辅食70/出行装备55/玩具50/童装45/服务类40；跨境订单按品类本身取分', '服务/退款/态度类投诉统一按服务类40'],
 ['IMP-07', '安全健康加成', '投诉涉及安全/健康（异物/变质/红疹/过敏/吞咽风险等）→+20；临期、结块、色差等质量信任问题不加成', '母婴品类安全投诉升级优先'],
 ['IMP-08', '影响综合分与分级', 'S=0.30×客户价值+0.20×历史投诉+0.30×媒体风险+0.20×品类敏感+安全健康加成；≥80极高/[60,80)高/[40,60)中/<40低', '边界值就高（80入极高、60入高、40入中）'],
 ['IMP-09', '品牌声誉放大系数', 'M=1+层级系数(金牌0.30/白金0.20/VIP0.10)+媒体系数(媒体分≥60:+0.20、[30,60):+0.10、<30:0)；声誉加权影响=S×M', '系数区间1.10~1.50；高净值层级与媒体发酵叠加放大'],
 ['IMP-10', '挽留成本测算', 'LTV=近24月消费额×3年×30%毛利率；p=等级基准(极高0.55/高0.45/中0.30/低0.12)+历史投诉≥3次0.05+安全健康0.05(cap0.65)；r=(极高0.15/高0.20/中0.25/低0.30)；B=(金牌8000/白金4000/VIP2000)；不挽留损失=LTV×p；挽留后损失=LTV×p×(1-r)+B；净收益=LTV×p×r-B>0建议挽留', '净收益为负→不追加专属预算走标准流程'],
 ['IMP-11', '差异化响应等级', '金牌：极高/高→R1、中→R2、低→R3；白金：极高→R1、高/中→R2、低→R3；VIP：极高/高→R2、中→R3、低→R4；时限见附件05', '响应等级由会员层级×影响等级共同决定，非单按客户价值'],
 ['IMP-12', '复算纪律', '全部分数可由附件02~05复算；百分比标分母；金额单位=人民币元；分值保留2位小数', '禁止跨口径比较或编造附件外数据'],
]:
    ws.append(r)
autowidth(ws, [10, 20, 78, 46]); wrap_all(ws, 4)

ws2 = wb.create_sheet('分级定义')
ws2.append(['层级', '口径', '阈值', '含义']); style_header(ws2, 1, 4)
for a, b, c, d in [
 ('会员分层', '近24月消费额(元)', '金牌≥300000/白金[100000,300000)/VIP[30000,100000)', '决定层级系数、挽留预算与响应矩阵行'),
 ('影响等级', '影响综合分S', '极高≥80/高[60,80)/中[40,60)/低<40', '决定流失概率基准、挽回率与响应矩阵列'),
 ('媒体风险', '媒体风险分', '高≥60/中[30,60)/低<30', '决定媒体系数+0.20/+0.10/0'),
 ('响应等级', '会员层级×影响等级', 'R1~R4见IMP-11', 'R1金牌哨兵/R2高管/R3标准加急/R4标准'),
 ('挽留决策', '挽留净收益', '>0投入专属挽留/≤0不追加', '净收益=LTV×p×r-B'),
]:
    ws2.append([a, b, c, d])
autowidth(ws2, [12, 30, 52, 44]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('口径速查')
ws3.append(['口径项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('评估基准日', '2025-12-31；投诉统计窗口2025年Q4（10-01~12-31）；历史口径=近24月'),
 ('分项得分', 'CLV=min(消费额÷3000,100)；历史=min(次数×25,100)；媒体=min(提及×0.1+大V×20+媒体×25+热搜×30,100)；品类按IMP-06映射'),
 ('综合分', 'S=0.30×CLV+0.20×历史+0.30×媒体+0.20×品类+安全健康加成(+20)；阈值80/60/40就高'),
 ('声誉加权', 'M=1+层级系数+媒体系数；声誉加权影响=S×M，用于品牌声誉风险排序'),
 ('挽留参数', 'LTV=消费额×3×30%；p基准0.55/0.45/0.30/0.12+加成cap0.65；r=0.15/0.20/0.25/0.30；B=8000/4000/2000'),
 ('响应时限', 'R1=首响1h/方案4h/结案72h；R2=2h/8h/96h；R3=4h/24h/120h；R4=8h/48h/168h'),
 ('币种', '全部金额单位=人民币元（CNY）'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 108]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件01_影响评估规则.xlsx')); print('att01 done')

# ============================================================
# 附件02 VIP客户档案与分层（15家）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'VIP客户档案'
write_title(ws, '棉朵BloomBaby · 附件02 VIP客户档案与分层（15家，基准日%s）' % BASE, 10)
ws.append([])
hdr = ['客户编号', '会员等级', '近24月消费额(元)', '注册年限(年)', '近24月投诉次数',
       'NPS评分', '专属客户经理', '主力渠道', '客户价值分', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in CUSTOMERS:
    ws.append([c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], clv_score(c[2]), c[8]])
ws.append(['合计', '', round(sum(c[2] for c in CUSTOMERS)), '', sum(c[4] for c in CUSTOMERS),
           '', '', '', '', '消费额合计/投诉次数合计'])
autowidth(ws, [9, 9, 15, 11, 13, 9, 13, 12, 11, 30]); wrap_all(ws, 4)

ws2 = wb.create_sheet('分层口径')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('分层门槛', '金牌=近24月消费额≥300000元；白金=[100000,300000)；VIP=[30000,100000)；本批次=金牌4/白金6/VIP5'),
 ('消费额口径', '近24月=2024-01-01~2025-12-31棉朵BloomBaby全渠道消费额（不含售后退款抵扣）'),
 ('客户价值分', 'min(消费额÷3000,100)，见附件01 IMP-03；金牌普遍顶格100、VIP显著偏低'),
 ('历史投诉口径', '近24月内已结案投诉工单次数（不含本次评估窗口内事件本身，窗口内事件计入历史仅当受理日早于统计窗口起点——本批次15起均为窗口内新事件，历史次数取窗口前记录）'),
 ('NPS口径', '近12月投诉后调研NPS，0-100分；复购活跃但投诉偏多客户NPS偏低（C05=45/C15=51）'),
 ('专属客户经理', '金牌/白金标配专属客户经理；VIP按消费额分档配置，本批次仅C12配置'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 108]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_VIP客户档案与分层.xlsx')); print('att02 done')

# ============================================================
# 附件03 投诉事件明细（15起）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '投诉事件明细'
write_title(ws, '棉朵BloomBaby · 附件03 VIP投诉事件明细（15起，窗口%s）' % WINDOW, 12)
ws.append([])
hdr = ['事件编号', '客户编号', '会员等级', '受理日期', '涉诉品类', '投诉类型',
       '投诉摘要', '涉诉订单金额(元)', '是否安全健康相关', '核验状态', '处理状态', '客户备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for e in EVENTS:
    c = CUST[e[1]]
    ws.append([e[0], e[1], c[1], e[2], e[3], e[4], e[5], e[6], e[7], e[8], e[9], c[8]])
ws.append(['合计', '', '', '', '', '', '15起事件', round(sum(e[6] for e in EVENTS)),
           '安全健康5起', '', '', ''])
autowidth(ws, [9, 9, 9, 12, 12, 12, 46, 14, 15, 9, 9, 26]); wrap_all(ws, 4)

ws2 = wb.create_sheet('事件口径')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('事件口径', '2025年Q4（10-01~12-31）受理且客户为VIP及以上会员的投诉工单；本批次15起，一客一事件'),
 ('安全健康判定', '投诉涉及婴幼儿安全/健康（异物/变质/红疹/过敏/吞咽风险等）标记「是」；临期、结块、色差、破损、时效、退款、态度类标记「否」'),
 ('涉诉订单金额', '单次涉诉订单实付金额（元）；服务类投诉无直接订单的记0（E11）'),
 ('核验状态', '已核验=事实链已闭环；核验中=证据收集中（不影响影响评估，仅作背景）'),
 ('品类映射', '品类敏感度分按附件01 IMP-06：奶粉（含跨境）90/纸尿裤85/洗护75/辅食70/出行55/玩具50/童装45/服务类40'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 108]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_投诉事件明细.xlsx')); print('att03 done')

# ============================================================
# 附件04 舆情与媒体监测（15起）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '舆情与媒体监测'
write_title(ws, '棉朵BloomBaby · 附件04 VIP投诉舆情与媒体监测（15起，监测至基准日%s）' % BASE, 10)
ws.append([])
hdr = ['事件编号', '监测窗口', '总提及量', '大V关注数', '媒体报道数', '热搜标记',
       '主要平台分布', '媒体风险分', '风险描述']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for m in MEDIA:
    ws.append([m[0], m[1], m[2], m[3], m[4], m[5], m[6], media_score(MED[m[0]]), m[7]])
autowidth(ws, [9, 20, 10, 11, 11, 9, 26, 11, 44]); wrap_all(ws, 4)

ws2 = wb.create_sheet('监测口径')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('监测范围', '微博/小红书/抖音/黑猫投诉/本地媒体；监测窗口=事件受理日至基准日2025-12-31'),
 ('总提及量', '窗口内全平台与该事件相关的公开提及总数（去重口径）'),
 ('大V关注数', '粉丝量≥50万的母婴/测评类账号转发或评论数'),
 ('媒体报道数', '被正规媒体（含行业媒体、本地媒体）报道的篇数'),
 ('热搜标记', '是否登上微博/抖音热搜榜（是/否）'),
 ('媒体风险分', 'min(提及量×0.1+大V×20+媒体×25+热搜×30,100)，见附件01 IMP-05'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 108]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_舆情与媒体监测.xlsx')); print('att04 done')

# ============================================================
# 附件05 挽留成本与响应参数
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '挽留测算参数'
write_title(ws, '棉朵BloomBaby · 附件05-1 挽留成本测算参数（IMP-10）', 4)
ws.append([])
ws.append(['参数项', '取值', '口径说明', '依据']); style_header(ws, ws.max_row, 4)
for a, b, c, d in [
 ('LTV测算', '近24月消费额×3年×30%毛利率', '剩余生命周期按3年、毛利率30%（母婴复购品类口径）', '财务口径2025Q3毛利率快报'),
 ('流失概率基准', '极高0.55/高0.45/中0.30/低0.12', '按影响等级取基准流失概率', '附件01 IMP-10'),
 ('流失概率加成', '历史投诉≥3次+0.05、安全健康+0.05，cap 0.65', '两项可叠加但封顶65%', '附件01 IMP-10'),
 ('挽回率', '极高0.15/高0.20/中0.25/低0.30', '高规格响应下挽回概率，影响越高越难挽回', '附件01 IMP-10'),
 ('挽留预算上限', '金牌8000/白金4000/VIP2000（元）', '单次专属挽留补偿预算上限，实际以工单核定', 'VIP运营预算2025Q4标准'),
 ('损失口径', '不挽留损失=LTV×p；挽留后损失=LTV×p×(1-r)+B；净收益=LTV×p×r-B', '净收益>0建议投入专属挽留', '附件01 IMP-10'),
]:
    ws.append([a, b, c, d])
autowidth(ws, [16, 44, 44, 30]); wrap_all(ws, 4)

ws2 = wb.create_sheet('响应等级矩阵')
write_title(ws2, '附件05-2 差异化响应等级矩阵与时限（IMP-11）', 7)
ws2.append([])
ws2.append(['会员层级', '极高', '高', '中', '低', '响应通道', '时限（首响/方案/结案）']); style_header(ws2, ws2.max_row, 7)
for tier in ['金牌', '白金', 'VIP']:
    row = [tier]
    for lvl in ['极高', '高', '中', '低']:
        resp = RESP[(tier, lvl)]
        row.append(resp)
    row.append('—')
    ws2.append(row)
ws2.append([])
ws2.append(['等级', '首响时限', '处理方案时限', '结案时限', '响应通道', '补偿审批', '适用说明']); style_header(ws2, ws2.max_row, 7)
for rk in ['R1', 'R2', 'R3', 'R4']:
    t = RESP_TIME[rk]
    ws2.append([rk, t[0], t[1], t[2], t[3], t[4],
                {'R1': '金牌哨兵级：高净值+高烈度，双线响应',
                 'R2': '高管级：白金高烈度或VIP高烈度',
                 'R3': '标准加急：中等烈度或低烈度高净值',
                 'R4': '标准级：VIP低影响'}[rk]])
autowidth(ws2, [10, 9, 9, 9, 26, 12, 36]); wrap_all(ws2, 4)

ws3 = wb.create_sheet('参数依据')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('毛利率', '30%=母婴自营+平台扣点后综合毛利率（2025Q3财务快报口径）'),
 ('生命周期', '3年=VIP及以上会员近24月复购留存测算的中位剩余生命周期'),
 ('流失概率', '基准值来自2024-2025年VIP投诉后90日流失回测；加成项为专家校准参数'),
 ('挽回率', '来自高规格响应SOP试点组（2025Q3）挽回成功率回测'),
 ('预算上限', '金牌8000/白金4000/VIP2000=VIP运营2025Q4专属挽留预算分档上限'),
 ('响应时限', 'R1~R4时限为VIP响应SOP既定标准，结案时限含方案执行与客户确认'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 108]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件05_挽留成本与响应参数.xlsx')); print('att05 done')

# ============================================================
# deliverable《VIP客户投诉影响评估报告.xlsx》（7 sheets）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估总览'
write_title(ws, '棉朵BloomBaby · VIP客户投诉影响评估报告 · 总览（基准日%s · 窗口%s）' % (BASE, WINDOW), 4)
ws.append([])
ws.append(['项目', '结果', '口径/依据', '备注']); style_header(ws, ws.max_row, 4)
lvl_dist = Counter(r['lvl'] for r in RES.values())
resp_dist = Counter(r['resp'] for r in RES.values())
rec_dist = Counter('挽留' if r['net'] > 0 else '不追加' for r in RES.values())
tier_dist = Counter(c[1] for c in CUSTOMERS)
safe_n = sum(1 for r in RES.values() if r['safe'])
top_rep = sorted(RES.values(), key=lambda r: -r['rep'])[:3]
top_net = sorted(RES.values(), key=lambda r: -r['net'])[:3]
for a, b, c, d in [
 ['评估范围', '2025年Q4 VIP及以上会员投诉15起；会员分层金牌%d/白金%d/VIP%d' % (tier_dist['金牌'], tier_dist['白金'], tier_dist['VIP']), '附件02/03；IMP-01/02', '一客一事件，15家客户'],
 ['影响等级分布', '极高%d/高%d/中%d/低%d（分母=15）' % (lvl_dist['极高'], lvl_dist['高'], lvl_dist['中'], lvl_dist['低']), 'IMP-08', '阈值80/60/40就高'],
 ['安全健康投诉', '%d起（E01/E02/E03/E06/E08）全部+20加成' % safe_n, 'IMP-07', '母婴安全投诉升级优先'],
 ['声誉加权Top3', '%s=%.2f＞%s=%.2f＞%s=%.2f' % (top_rep[0]['eid'], top_rep[0]['rep'], top_rep[1]['eid'], top_rep[1]['rep'], top_rep[2]['eid'], top_rep[2]['rep']), 'IMP-09', '系数1.10~1.50'],
 ['挽留决策', '建议专属挽留%d起/不追加%d起' % (rec_dist['挽留'], rec_dist['不追加']), 'IMP-10', '净收益Top3=%s %.0f/%s %.0f/%s %.0f' % (top_net[0]['eid'], top_net[0]['net'], top_net[1]['eid'], top_net[1]['net'], top_net[2]['eid'], top_net[2]['net'])],
 ['响应等级分布', 'R1=%d起/R2=%d起/R3=%d起/R4=%d起' % (resp_dist['R1'], resp_dist['R2'], resp_dist['R3'], resp_dist['R4']), 'IMP-11', '时限1h/2h/4h/8h首响'],
 ['媒体高风险', '媒体分≥60共%d起：%s' % (sum(1 for r in RES.values() if r['ms'] >= 60), '、'.join(r['eid'] for r in sorted(RES.values(), key=lambda x: -x['ms']) if r['ms'] >= 60)), 'IMP-05/09', 'E01=100/E08=95/E02=80/E15=60'],
 ['核心结论', '高净值投诉影响由「客户价值+媒体放大+安全升级」三因子驱动；声誉风险集中于金牌/白金+高媒体组合；挽留投入产出比向高净值倾斜，VIP低影响2起净收益为负走标准流程', 'IMP-08~11', '全部数字可由附件02~05复算'],
]:
    ws.append([a, b, c, d])
autowidth(ws, [16, 62, 16, 50]); wrap_all(ws, 4)

ws = wb.create_sheet('影响评估明细')
write_title(ws, '报告 · 影响评估明细（15起，按影响综合分降序，IMP-03~08）', 15)
ws.append([])
hdr = ['事件编号', '客户编号', '会员等级', '涉诉品类', '投诉类型', '受理日期',
       '客户价值分', '历史投诉分', '媒体风险分', '品类敏感分', '安全加成',
       '影响综合分', '影响等级', '声誉系数', '声誉加权影响']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in sorted(RES.values(), key=lambda x: -x['s']):
    ws.append([r['eid'], r['cid'], r['tier'], r['cat'], r['ctype'], r['date'],
               r['clv'], r['hs'], round(r['ms'], 2), r['cs'], r['sb'],
               r['s'], r['lvl'], r['rcoef'], r['rep']])
ws.append([])
ws.append(['分级分布', '', '', '', '', '', '', '', '', '', '', '',
           '极高3/高3/中5/低4', '系数1.10~1.50', 'Top=E01 169.50'])
autowidth(ws, [9, 9, 9, 11, 11, 12, 10, 11, 11, 11, 9, 11, 9, 9, 11]); wrap_all(ws, 4)

ws = wb.create_sheet('品牌声誉权重测算')
write_title(ws, '报告 · 品牌声誉权重测算（IMP-09：M=1+层级系数+媒体系数，声誉加权=S×M）', 8)
ws.append([])
hdr = ['排名', '事件编号', '会员等级', '媒体风险分', '层级系数', '媒体系数', '声誉放大系数M', '声誉加权影响']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for i, r in enumerate(sorted(RES.values(), key=lambda x: -x['rep']), 1):
    tc = TIER_COEF[r['tier']]
    mc = r['mcoef']
    ws.append(['P%d' % i, r['eid'], r['tier'], round(r['ms'], 2), tc, mc, r['rcoef'], r['rep']])
autowidth(ws, [7, 9, 9, 12, 10, 10, 14, 14]); wrap_all(ws, 4)
ws.append([])
ws.append(['解读', '金牌系数1.30~1.50、白金1.20~1.40、VIP1.10~1.20；媒体分≥60的4起（E01/E02/E08/E15）全部进入加权Top5；高净值层级与媒体发酵叠加放大品牌声誉风险', '', '', '', '', '', ''])
wrap_all(ws, ws.max_row)

ws = wb.create_sheet('媒体风险评估')
write_title(ws, '报告 · 媒体风险评估（IMP-05：提及量×0.1+大V×20+媒体×25+热搜×30）', 10)
ws.append([])
hdr = ['事件编号', '总提及量', '大V关注数', '媒体报道数', '热搜标记', '媒体风险分', '风险分档', '主要平台', '风险描述', '关联等级']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in sorted(RES.values(), key=lambda x: -x['ms']):
    band = '高(≥60)' if r['ms'] >= 60 else ('中[30,60)' if r['ms'] >= 30 else '低(<30)')
    ws.append([r['eid'], r['mentions'], r['bigv'], r['median'], r['hot'], round(r['ms'], 2), band, r['platforms'], r['risk_desc'], r['lvl']])
ws.append([])
ws.append(['汇总', '高风险4起(E01=100/E08=95/E02=80/E15=60)/中风险2起(E06=45/E05=30)/低风险9起', '', '', '', '', '', '', '', ''])
autowidth(ws, [9, 10, 11, 11, 9, 11, 11, 26, 44, 9]); wrap_all(ws, 4)

ws = wb.create_sheet('挽留成本测算')
write_title(ws, '报告 · 挽留成本测算（IMP-10：净收益=LTV×p×r-B）', 11)
ws.append([])
hdr = ['事件编号', '会员等级', 'LTV(元)', '流失概率p', '挽回率r', '预算上限B(元)',
       '不挽留损失(元)', '挽留后损失(元)', '挽留净收益(元)', '挽留建议', '影响等级']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in sorted(RES.values(), key=lambda x: -x['net']):
    ws.append([r['eid'], r['tier'], r['ltv'], '%.2f' % r['p'], '%.2f' % r['r'], r['b'],
               r['loss_no'], r['loss_yes'], r['net'], r['rec'], r['lvl']])
ws.append([])
ws.append(['汇总', '建议挽留13起/不追加2起(E09=-866/E14=-56)；净收益Top3=E01 62200/E08 36550/E05 23500', '', '', '', '', '', '', '', '', '', ''])
autowidth(ws, [9, 9, 12, 10, 9, 12, 14, 14, 14, 24, 9]); wrap_all(ws, 4)

ws = wb.create_sheet('差异化响应等级')
write_title(ws, '报告 · 差异化响应等级（IMP-11矩阵+附件05时限）', 9)
ws.append([])
hdr = ['事件编号', '会员等级', '影响等级', '响应等级', '首响时限', '方案时限', '结案时限', '响应通道', '补偿审批']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in sorted(RES.values(), key=lambda x: (x['resp'], -x['s'])):
    ws.append([r['eid'], r['tier'], r['lvl'], r['resp'],
               r['resp_time'][0], r['resp_time'][1], r['resp_time'][2],
               r['resp_time'][3], r['resp_time'][4]])
ws.append([])
ws.append(['分布', 'R1=4起(E01/E02/E05/E08)/R2=4起(E04/E10/E13/E15)/R3=5起(E03/E06/E07/E11/E12)/R4=2起(E09/E14)', '', '', '', '', '', '', ''])
autowidth(ws, [9, 9, 9, 9, 9, 9, 9, 30, 10]); wrap_all(ws, 4)

ws = wb.create_sheet('口径说明')
write_title(ws, '报告 · 口径与数据来源说明', 2)
ws.append([])
ws.append(['项目', '说明']); style_header(ws, ws.max_row, 2)
for a, b in [
 ('报告名称', 'VIP客户投诉影响评估报告（棉朵BloomBaby，基准日2025-12-31）'),
 ('数据来源', '附件01规则IMP-01~12；附件02客户15家；附件03事件15起；附件04舆情15起；附件05挽留与响应参数'),
 ('分项得分', 'CLV=min(消费额÷3000,100)；历史=min(次数×25,100)；媒体=min(提及×0.1+大V×20+媒体×25+热搜×30,100)；品类按IMP-06'),
 ('综合分', 'S=0.30×CLV+0.20×历史+0.30×媒体+0.20×品类+安全健康加成(+20)；等级80/60/40就高'),
 ('声誉加权', 'M=1+层级系数(金牌0.30/白金0.20/VIP0.10)+媒体系数(≥60:+0.20、[30,60):+0.10)；声誉加权=S×M'),
 ('挽留参数', 'LTV=消费额×3×30%；p=基准0.55/0.45/0.30/0.12+历史≥3次0.05+安全0.05(cap0.65)；r=0.15/0.20/0.25/0.30；B=8000/4000/2000'),
 ('响应矩阵', '金牌极高/高→R1、中→R2、低→R3；白金极高→R1、高/中→R2、低→R3；VIP极高/高→R2、中→R3、低→R4'),
 ('结果核对', '分布极高3/高3/中5/低4；声誉Top3=E01 169.50/E08 140.25/E02 123.06；挽留13/2(E09/E14负)；响应R1~R4=4/4/5/2'),
]:
    ws.append([a, b])
autowidth(ws, [14, 108]); wrap_all(ws, 4)
wb.save(os.path.join(DEL, 'VIP客户投诉影响评估报告.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    base_date=BASE, window=WINDOW, hist_window=HIST_WINDOW,
    customers=dict(total=len(CUSTOMERS),
                   tier_dist={t: sum(1 for c in CUSTOMERS if c[1] == t) for t in ['金牌', '白金', 'VIP']},
                   spend_total=sum(c[2] for c in CUSTOMERS),
                   hist_total=sum(c[4] for c in CUSTOMERS)),
    events=dict(total=len(EVENTS), safe=sum(1 for e in EVENTS if e[7] == '是'),
                order_total=sum(e[6] for e in EVENTS)),
    impact=dict(
        dist={t: sum(1 for r in RES.values() if r['lvl'] == t) for t in ['极高', '高', '中', '低']},
        per_event={eid: dict(cid=r['cid'], tier=r['tier'], clv=r['clv'], hist=r['hs'],
                             media=round(r['ms'], 2), cat=r['cs'], safe=r['sb'],
                             s=r['s'], lvl=r['lvl'], coef=r['rcoef'], rep=r['rep'])
                   for eid, r in RES.items()}),
    reputation=dict(
        top3=[dict(eid=r['eid'], rep=r['rep'], coef=r['rcoef']) for r in
              sorted(RES.values(), key=lambda x: -x['rep'])[:3]],
        coef_range=[min(r['rcoef'] for r in RES.values()), max(r['rcoef'] for r in RES.values())]),
    media=dict(
        dist={'高(≥60)': sum(1 for r in RES.values() if r['ms'] >= 60),
              '中[30,60)': sum(1 for r in RES.values() if 30 <= r['ms'] < 60),
              '低(<30)': sum(1 for r in RES.values() if r['ms'] < 30)},
        per_event={eid: round(r['ms'], 2) for eid, r in RES.items()}),
    retention=dict(
        dist={k: sum(1 for r in RES.values() if ('挽留' if r['net'] > 0 else '不追加') == k)
              for k in ['挽留', '不追加']},
        negative=[dict(eid=r['eid'], net=r['net'], ltv=r['ltv'], p=r['p'])
                  for r in RES.values() if r['net'] <= 0],
        top3=[dict(eid=r['eid'], net=r['net']) for r in
              sorted(RES.values(), key=lambda x: -x['net'])[:3]],
        per_event={eid: dict(ltv=r['ltv'], p=r['p'], r=r['r'], b=r['b'],
                             loss_no=r['loss_no'], loss_yes=r['loss_yes'], net=r['net'],
                             rec=r['rec']) for eid, r in RES.items()}),
    response=dict(
        dist={k: sum(1 for r in RES.values() if r['resp'] == k) for k in ['R1', 'R2', 'R3', 'R4']},
        per_event={eid: dict(resp=r['resp'], times=list(r['resp_time'][:3]))
                   for eid, r in RES.items()}),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
