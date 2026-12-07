#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7709037467471187748 · 客户生命周期运营工作流/定义客户阶段目标（P2, meta_hit=false）
场景：2025双11大促分阶段客户运营目标设定（蓄水/预售/爆发/返场 × 拉新+复购+客单）。
生成 attachments(5份xlsx) + deliverables(1份xlsx) + tmp/stats.json。
所有 golden 数字由本脚本实际计算，保证可由附件复算。
世界观：棉朵BloomBaby跨境母婴电商；制定日2025-10-20；大促周期2025-10-20~11-18。
"""
import json, math, os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments')
DEL = os.path.join(BASE, 'deliverables')
TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 0. 目标设定参数（口径固化于附件05 GS-01~10） ============
GMV_TARGET = 1_200_000            # 附件03 经营目标
GMV_2024_D11 = 880_000            # 附件01 2024双11实绩
DEDUPE = 0.82                     # GS-07 跨阶段重购系数
OLD_BASE = 21_000                 # 附件02 存量老客基盘
REACHABLE = 17_395                # 附件02 可触达老客
BUDGET_NEW = 145_000              # 附件04 拉新定向预算
CAC_CAP = 18.0                    # GS-09 CAC上限(USD/新客)
BUDGET_TOTAL = 400_000

PHASES = [  # (阶段, 周期, 天数, GMV权重, 新客GMV占比, 新客AOV, 老客AOV)
    ('蓄水期', '2025-10-20~10-31', 12, 0.13, 0.45, 48.0, 70.0),
    ('预售期', '2025-11-01~11-10', 10, 0.29, 0.35, 55.0, 85.0),
    ('爆发期', '2025-11-11~11-12',  2, 0.43, 0.38, 52.0, 80.0),
    ('返场期', '2025-11-13~11-18',  6, 0.15, 0.30, 45.0, 68.0),
]

# ============ 1. 目标推导（GS-02~08） ============
plan = []
for name, span, days, w, nshare, naov, oaov in PHASES:
    gmv = round(GMV_TARGET * w)                       # GS-02
    ngmv = round(gmv * nshare)                        # GS-03
    ogmv = gmv - ngmv                                 # GS-04
    n_new = math.ceil(ngmv / naov)                    # GS-06 向上取整
    n_rep = math.ceil(ogmv / oaov)                    # GS-06 复购人次
    aov_mix = gmv / (n_new + n_rep)                   # GS-08
    plan.append(dict(name=name, span=span, days=days, weight=w, gmv=gmv,
                     nshare=nshare, ngmv=ngmv, ogmv=ogmv, naov=naov, oaov=oaov,
                     n_new=n_new, n_rep=n_rep, aov_mix=round(aov_mix, 2)))

T_GMV = sum(p['gmv'] for p in plan)                   # 1,200,000
T_NGMV = sum(p['ngmv'] for p in plan)                 # 442,080
T_OGMV = sum(p['ogmv'] for p in plan)                 # 757,920
T_NEW = sum(p['n_new'] for p in plan)                 # 8,649
T_REP = sum(p['n_rep'] for p in plan)                 # 9,740 人次
T_REP_U = round(T_REP * DEDUPE)                       # 7,987 去重复购人数
REP_RATE = T_REP_U / OLD_BASE                         # 38.0%
AOV_ALL = T_GMV / (T_NEW + T_REP)                     # $65.26
AOV_NEW_MIX = T_NGMV / T_NEW                          # $51.11
YOY = T_GMV / GMV_2024_D11 - 1                        # +36.4%

# ============ 2. 可行性校验（GS-09~10） ============
# 渠道×阶段 可支撑新客数 = 新客UV × 预估CVR（附件04）
CAPACITY = {  # 渠道: [蓄水, 预售, 爆发, 返场] (新客UV, CVR)
    'Amazon US':      [(20000, 0.019), (35000, 0.016), (50000, 0.019), (20000, 0.015)],
    'TikTok Shop':    [(28000, 0.015), (40000, 0.016), (55000, 0.020), (20000, 0.014)],
    '独立站(Google/Meta)': [(24000, 0.015), (40000, 0.013), (50000, 0.018), (20000, 0.014)],
    '天猫国际':        [(20000, 0.012), (20000, 0.014), (30000, 0.015), (15000, 0.012)],
    'Amazon DE/UK':   [(10000, 0.012), (10000, 0.012), (12500, 0.016), (8000, 0.010)],
    '其他(京东国际/ML等)': [(8000, 0.010), (20000, 0.014), (15000, 0.020), (15000, 0.012)],
}
cap_phase = [0, 0, 0, 0]
cap_rows = []
for ch, cells in CAPACITY.items():
    for i, (uv, cvr) in enumerate(cells):
        n = round(uv * cvr)
        cap_phase[i] += n
        cap_rows.append([ch, PHASES[i][0], uv, cvr * 100, n])
CAP_TOTAL = sum(cap_phase)                            # 9,200

cost_need = math.ceil(T_NEW * CAC_CAP)                # 155,682
paid_cap = math.floor(BUDGET_NEW / CAC_CAP)           # 8,055
gap_new = T_NEW - paid_cap                            # 594
gap_gmv = round(gap_new * AOV_NEW_MIX)                # ≈30,361
backfill = {'老带新裂变(私域)': 350, '自然流量/内容SEO': 250}  # 回补方案(估算)

stats = dict(
    gmv_target=T_GMV, gmv_2024=GMV_2024_D11, yoy=round(YOY * 100, 1),
    phases=plan, total_ngmv=T_NGMV, total_ogmv=T_OGMV,
    ngmv_share=round(T_NGMV / T_GMV * 100, 1), ogmv_share=round(T_OGMV / T_GMV * 100, 1),
    total_new=T_NEW, total_rep_times=T_REP, rep_unique=T_REP_U,
    rep_rate=round(REP_RATE * 100, 1), old_base=OLD_BASE, reachable=REACHABLE,
    aov_all=round(AOV_ALL, 2), aov_new_mix=round(AOV_NEW_MIX, 2),
    cap_phase=cap_phase, cap_total=CAP_TOTAL,
    budget_new=BUDGET_NEW, cac_cap=CAC_CAP, cost_need=cost_need,
    paid_cap=paid_cap, gap_new=gap_new, gap_gmv=gap_gmv, backfill=backfill,
)
print(json.dumps(stats, ensure_ascii=False, indent=1))
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)

# ============ 3. xlsx 样式助手 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78')
HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13)
NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')] * 4)
WRAP = Alignment(wrap_text=True, vertical='top')

def sheet(wb, title_ws, headers, rows_data, widths, title, notes=None):
    ws = wb.active if not wb.sheetnames[1:] and wb.active.max_row == 1 else wb.create_sheet()
    ws.title = title_ws
    r = 1
    ws.cell(r, 1, title).font = TITLE_FONT
    r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = NOTE_FONT
            r += 1
        r += 1
    for j, h in enumerate(headers, 1):
        c = ws.cell(r, j, h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    r += 1
    for row in rows_data:
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v); c.border = THIN; c.alignment = WRAP
            if isinstance(v, float):
                c.number_format = '#,##0.00'
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w

def new_wb():
    return openpyxl.Workbook()

# ---------- 附件01 历史大促分阶段复盘 ----------
wb = new_wb()
hdr = ['阶段', '周期', 'GMV(USD)', 'GMV占比(%)', '新客GMV占比(%)', '新客数', '新客AOV(USD)', '老客AOV(USD)', '复购人次']
d11 = [  # 2024双11：GMV 880,000，权重12/28/45/15
    ('蓄水期', '2024-10-24~10-31', 0.12, 0.44, 45.0, 66.0),
    ('预售期', '2024-11-01~11-10', 0.28, 0.36, 52.0, 81.0),
    ('爆发期', '2024-11-11~11-12', 0.45, 0.39, 50.0, 78.0),
    ('返场期', '2024-11-13~11-18', 0.15, 0.31, 42.0, 64.0),
]
rows = []
for nm, span, w, ns, na, oa in d11:
    g = round(GMV_2024_D11 * w)
    rows.append([nm, span, g, w * 100, ns * 100, round(g * ns / na), na, oa, round(g * (1 - ns) / oa)])
rows.append(['合计', '—', GMV_2024_D11, 100.0, round(sum(r[2] * r[4] for r in rows[:4]) / GMV_2024_D11, 1),
             sum(r[5] for r in rows[:4]), '—', '—', sum(r[8] for r in rows[:4])])
sheet(wb, '2024双11复盘', hdr, rows, [10, 20, 12, 12, 14, 10, 13, 13, 10],
      '棉朵BloomBaby · 附件01 历史大促分阶段复盘 · 2024双11实绩',
      notes=['口径说明：①GMV为USD口径；②新客GMV占比=期内首单客户GMV÷阶段GMV；③新客数/复购人次为系统实绩数；④AOV=GMV÷购买人数（分客群）。'])
s618 = [  # 2025年618：GMV 620,000，权重14/30/40/16
    ('蓄水期', '2025-05-25~05-31', 0.14, 0.46, 51.0, 74.0),
    ('预售期', '2025-06-01~06-17', 0.30, 0.34, 58.0, 89.0),
    ('爆发期', '2025-06-18~06-19', 0.40, 0.37, 54.0, 82.0),
    ('返场期', '2025-06-20~06-22', 0.16, 0.29, 48.0, 72.0),
]
rows = []
for nm, span, w, ns, na, oa in s618:
    g = round(620_000 * w)
    rows.append([nm, span, g, w * 100, ns * 100, round(g * ns / na), na, oa, round(g * (1 - ns) / oa)])
rows.append(['合计', '—', 620_000, 100.0, round(sum(r[2] * r[4] for r in rows[:4]) / 620_000, 1),
             sum(r[5] for r in rows[:4]), '—', '—', sum(r[8] for r in rows[:4])])
sheet(wb, '2025年618复盘', hdr, rows, [10, 20, 12, 12, 14, 10, 13, 13, 10],
      '棉朵BloomBaby · 附件01 历史大促分阶段复盘 · 2025年618实绩',
      notes=['口径同2024双11表。两次大促同阶段AOV均值用于2025双11目标设定（附件05 GS-05）。'])
rep_rows = [
    ['2024双11', 19800, 6970, 35.2, '去重复购人数÷存量老客基盘(大促前)'],
    ['2025年618', 20400, 6730, 33.0, '同口径'],
    ['2025双11目标基线', OLD_BASE, '—', '—', '附件02 2025-10-19快照，存量老客基盘21,000人'],
]
sheet(wb, '复购基线', ['大促', '存量老客基盘', '去重复购人数', '复购率(%)', '口径备注'], rep_rows,
      [16, 14, 14, 12, 44], '棉朵BloomBaby · 附件01 历史大促复购基线',
      notes=['口径说明：①复购率=大促期内去重后有≥1单的老客户数÷大促前存量老客基盘；②去重=同一客户跨阶段仅计1人；③2025双11目标设定以35.2%为最近同型大促基线。'])
wb.save(os.path.join(ATT, '附件01_历史大促分阶段复盘.xlsx'))

# ---------- 附件02 客户基盘与分群 ----------
wb = new_wb()
seg_rows = [
    ['忠诚', '累计订单≥5且GMV≥$300且近90天有单', 2400, 2280, 95.0, 92.0, 92.0],
    ['活跃复购', '累计订单≥2且近30天有单', 3900, 3705, 95.0, 78.0, 71.0],
    ['复购', '累计订单≥2且最近31~90天有单', 4200, 3780, 90.0, 66.0, 38.0],
    ['新客未复购', '近90天首单且仅1单', 6800, 5780, 85.0, 51.0, 0.0],
    ['沉睡', '最近91~180天无下单', 3700, 1850, 50.0, 58.0, 6.0],
    ['合计', '存量老客基盘(历史下单≥1)', OLD_BASE, REACHABLE, round(REACHABLE / OLD_BASE * 100, 1), '—', '—'],
]
sheet(wb, '客户基盘', ['客群阶段', '阶段定义', '客户数', '可触达人数', '可触达率(%)', '近90天AOV(USD)', '近90天复购率(%)'],
      seg_rows, [14, 30, 10, 12, 12, 15, 16],
      '棉朵BloomBaby · 附件02 客户基盘与分群（快照日2025-10-19）',
      notes=['口径说明：①存量老客基盘=历史下单≥1的全部客户21,000人；②可触达=订阅任一渠道(短信/邮件/企微/push)的客户，合计17,395人；③近90天AOV与复购率为各客群日常实绩，用于目标设定参照；④流失(>180天无单)客户4,200人不计入大促复购基盘。'])
wb.save(os.path.join(ATT, '附件02_客户基盘与分群.xlsx'))

# ---------- 附件03 经营目标与货盘 ----------
wb = new_wb()
goal_rows = [
    ['GMV目标', '$1,200,000', 'USD口径；2024双11实绩$880,000，目标同比+36.4%'],
    ['毛利率下限', '≥32%', '低于下限须经营运委员会特批'],
    ['大促周期', '2025-10-20~11-18', '四阶段划分见附件05 GS-01'],
    ['蓄水期', '2025-10-20~10-31(12天)', '种草/加购/入会蓄水，拉新侧重'],
    ['预售期', '2025-11-01~11-10(10天)', '定金预售，会员提前购11-01~11-03'],
    ['爆发期', '2025-11-11~11-12(2天)', '双11正期+尾款支付'],
    ['返场期', '2025-11-13~11-18(6天)', '返场续销+沉睡唤醒'],
    ['预售定金规则', '定金$10抵$20', '定金期11-01~11-10；尾款期11-11~11-12；未付尾款定金不退'],
]
sheet(wb, '经营目标与日历', ['项目', '数值/期间', '口径备注'], goal_rows, [16, 26, 52],
      '棉朵BloomBaby · 附件03 2025双11经营目标与大促节奏（定稿2025-10-18）',
      notes=['口径说明：①GMV含预售定金与尾款，按支付完成计入对应阶段；②金额统一USD；③阶段权重与新客占比等目标参数见附件05。'])
cat_rows = [
    ['纸尿裤/湿巾', 18, '$8~15', '囤货装预售定金翻倍、多件折上折', '主力GMV盘'],
    ['喂养用品', 14, '$4~16', '奶瓶/吸奶器套装组合价', '连带率高'],
    ['奶粉/辅食', 10, '$4~35', '满罐买赠、订阅制首单券', '新客首购切入'],
    ['洗护护肤', 8, '$6~14', '第二件半价', '凑单品'],
    ['睡眠家居', 9, '$10~99', '睡袋/床品满减', '高客单拉动'],
    ['玩具/出行', 7, '$15~120', '安全座椅/推车预售直降', '高客单预售盘'],
    ['合计', 66, '—', '—', '—'],
]
sheet(wb, '品类货盘', ['品类', '主力SKU数', '大促价格带(USD)', '促销机制', '货盘角色'], cat_rows,
      [16, 12, 16, 32, 16], '棉朵BloomBaby · 附件03 2025双11品类货盘',
      notes=['口径说明：①货盘66个主力SKU覆盖大促GMV的92%；②促销机制影响分客群AOV假设（附件05 GS-05）。'])
wb.save(os.path.join(ATT, '附件03_2025双11经营目标与货盘.xlsx'))

# ---------- 附件04 渠道投放与流量计划 ----------
wb = new_wb()
rows = cap_rows + [['合计', PHASES[i][0], sum(r[2] for r in cap_rows if r[1] == PHASES[i][0]),
                    '—', cap_phase[i]] for i in range(4)]
sheet(wb, '渠道阶段容量', ['渠道', '阶段', '新客UV', '预估CVR(%)', '可支撑新客数'], rows,
      [22, 10, 12, 12, 14],
      '棉朵BloomBaby · 附件04 渠道投放与流量计划 · 分渠道×阶段新客容量',
      notes=['口径说明：①可支撑新客数=新客UV×预估CVR（取整）；②CVR为渠道组按2024双11与618实测给出的计划值；③容量用于GS-10可行性校验。'])
bud_rows = [
    ['拉新定向投放', 145000, '仅用于新客获取；CAC上限$18/新客（GS-09）'],
    ['老客唤回与会员', 85000, '短信/邮件/企微唤回+会员权益成本'],
    ['品牌与直播', 170000, '直播间、达人合作、品牌广告'],
    ['合计', 400000, '大促投放总盘'],
]
sheet(wb, '投放预算', ['用途', '预算(USD)', '口径备注'], bud_rows, [20, 14, 56],
      '棉朵BloomBaby · 附件04 2025双11投放预算分配',
      notes=['口径说明：①拉新定向预算独立核算，不得挪用至老客唤回；②CAC=拉新定向消耗÷付费新客数。'])
wb.save(os.path.join(ATT, '附件04_渠道投放与流量计划.xlsx'))

# ---------- 附件05 目标设定口径与规则 ----------
wb = new_wb()
rules = [
    ['GS-01', '阶段划分', '蓄水期2025-10-20~10-31、预售期11-01~11-10、爆发期11-11~11-12、返场期11-13~11-18；预售GMV含定金与尾款，按支付完成计入对应阶段'],
    ['GS-02', 'GMV分解', '阶段GMV=GMV总目标$1,200,000×阶段权重：蓄水13%、预售29%、爆发43%、返场15%'],
    ['GS-03', '新客GMV占比', '分阶段新客GMV占比目标：蓄水45%、预售35%、爆发38%、返场30%（=附件01两次大促同阶段占比均值，蓄水期侧重拉新）'],
    ['GS-04', '老客GMV', '阶段老客(复购)GMV=阶段GMV−新客GMV'],
    ['GS-05', 'AOV假设', '取附件01两次大促同阶段AOV均值：新客AOV 蓄水$48/预售$55/爆发$52/返场$45；老客AOV 蓄水$70/预售$85/爆发$80/返场$68'],
    ['GS-06', '人数推导与取整', '阶段新客数=新客GMV÷新客AOV；阶段复购人次=老客GMV÷老客AOV；人数一律向上取整(ceil)'],
    ['GS-07', '复购去重与复购率', '全期去重复购人数=Σ阶段复购人次×0.82(跨阶段重购系数)四舍五入；复购率目标=去重复购人数÷存量老客基盘(附件02=21,000人)'],
    ['GS-08', '混合客单', '阶段混合客单价=阶段GMV÷(阶段新客数+阶段复购人次)；全程混合客单=总GMV÷(总新客数+总复购人次)'],
    ['GS-09', '预算校验', '付费拉新上限=⌊拉新定向预算÷CAC上限⌋=$145,000÷$18=8,055人；目标超出部分必须标注缺口人数与GMV敞口，并给出非付费渠道回补方案'],
    ['GS-10', '容量校验', '各阶段可支撑新客数(附件04 新客UV×预估CVR)须≥阶段拉新目标，否则须下调目标或申请扩容预算'],
]
sheet(wb, '目标设定规则', ['规则编号', '规则名称', '规则内容'], rules, [10, 18, 100],
      '棉朵BloomBaby · 附件05 2025双11分阶段目标设定口径与规则（GS-01~10）',
      notes=['说明：①新客=统计期内产生首单的客户；复购人次=存量老客在各阶段的下单人次，跨阶段不去重；②金额统一USD；③人数目标为下限值（向上取整）。'])
wb.save(os.path.join(ATT, '附件05_目标设定口径与规则.xlsx'))

# ---------- 交付物：2025双11大促分阶段客户运营目标方案 ----------
wb = new_wb()
# S1 目标总览
ov = [
    ['GMV目标', f'${T_GMV:,}', f'vs 2024双11实绩${GMV_2024_D11:,}，同比+{YOY*100:.1f}%', '附件03'],
    ['新客GMV目标', f'${T_NGMV:,}', f'占GMV {T_NGMV/T_GMV*100:.1f}%', 'GS-03'],
    ['老客GMV目标', f'${T_OGMV:,}', f'占GMV {T_OGMV/T_GMV*100:.1f}%', 'GS-04'],
    ['拉新人数目标', f'{T_NEW:,}人', f'新客GMV÷分阶段新客AOV向上取整合计', 'GS-05/06'],
    ['复购人次目标', f'{T_REP:,}人次', f'老客GMV÷分阶段老客AOV向上取整合计', 'GS-05/06'],
    ['去重复购人数目标', f'{T_REP_U:,}人', f'{T_REP:,}×0.82跨阶段重购系数', 'GS-07'],
    ['基盘复购率目标', f'{REP_RATE*100:.1f}%', f'{T_REP_U:,}/{OLD_BASE:,}；vs 2024双11基线35.2%(+2.8pp,挑战目标)', 'GS-07'],
    ['全程混合客单价', f'${AOV_ALL:.2f}', f'${T_GMV:,}÷{T_NEW+T_REP:,}购买人次', 'GS-08'],
    ['拉新预算校验', f'缺口{gap_new}人', f'付费上限{paid_cap:,}人($145,000÷$18)<目标{T_NEW:,}，见可行性校验', 'GS-09'],
]
sheet(wb, '目标总览', ['目标项', '目标值', '口径/分子分母', '依据'], ov, [18, 16, 60, 12],
      '棉朵BloomBaby · 2025双11大促分阶段客户运营目标方案（制定日2025-10-20）',
      notes=['口径说明：全部数字按附件05 GS-01~10由附件01~04复算；金额USD。'])
# S2 分阶段目标
rows = []
for p in plan:
    rows.append([p['name'], p['span'], p['days'], f"{p['weight']*100:.0f}%", p['gmv'],
                 f"{p['nshare']*100:.0f}%", p['ngmv'], p['ogmv'], p['n_new'], p['n_rep'],
                 f"${p['aov_mix']:.2f}"])
rows.append(['合计', '2025-10-20~11-18', 30, '100%', T_GMV, f'{T_NGMV/T_GMV*100:.1f}%',
             T_NGMV, T_OGMV, T_NEW, T_REP, f'${AOV_ALL:.2f}'])
sheet(wb, '分阶段目标', ['阶段', '周期', '天数', 'GMV权重', 'GMV目标(USD)', '新客GMV占比',
      '新客GMV(USD)', '老客GMV(USD)', '拉新人数', '复购人次', '混合客单'],
      rows, [10, 20, 8, 10, 14, 12, 14, 14, 10, 10, 12],
      '棉朵BloomBaby · 分阶段×分指标目标分解表（GS-02~08）',
      notes=['口径说明：①新客/老客GMV=阶段GMV×对应占比；②人数=对应GMV÷对应AOV向上取整；③混合客单=阶段GMV÷(新客数+复购人次)。'])
# S3 客群×阶段矩阵
rows = []
for p in plan:
    rows.append([p['name'], p['ngmv'], p['n_new'], f"${p['naov']:.0f}", p['ogmv'], p['n_rep'], f"${p['oaov']:.0f}"])
rows.append(['合计', T_NGMV, T_NEW, f'${AOV_NEW_MIX:.2f}', T_OGMV, T_REP, f'${T_OGMV/T_REP:.2f}'])
rows.append(['去重后', '—', '—', '—', '—', T_REP_U, '—'])
sheet(wb, '客群阶段矩阵', ['阶段', '新客GMV(USD)', '新客人数', '新客AOV(USD)', '老客GMV(USD)', '复购人次', '老客AOV(USD)'],
      rows, [10, 15, 11, 14, 15, 11, 14],
      '棉朵BloomBaby · 客群×阶段目标矩阵',
      notes=[f'口径说明：①去重复购人数={T_REP:,}人次×0.82={T_REP_U:,}人(GS-07)；②复购率目标={T_REP_U:,}/{OLD_BASE:,}={REP_RATE*100:.1f}%(分母=附件02存量老客基盘)；③人次跨阶段不去重。'])
# S4 推导过程审计
rows = []
for p in plan:
    rows.append([p['name'], 'GMV', f"$1,200,000×{p['weight']*100:.0f}%", f"${p['gmv']:,}"])
    rows.append([p['name'], '新客GMV', f"${p['gmv']:,}×{p['nshare']*100:.0f}%", f"${p['ngmv']:,}"])
    rows.append([p['name'], '拉新人数', f"⌈${p['ngmv']:,}÷${p['naov']:.0f}⌉", f"{p['n_new']:,}人"])
    rows.append([p['name'], '老客GMV', f"${p['gmv']:,}−${p['ngmv']:,}", f"${p['ogmv']:,}"])
    rows.append([p['name'], '复购人次', f"⌈${p['ogmv']:,}÷${p['oaov']:.0f}⌉", f"{p['n_rep']:,}人次"])
    rows.append([p['name'], '混合客单', f"${p['gmv']:,}÷({p['n_new']:,}+{p['n_rep']:,})", f"${p['aov_mix']:.2f}"])
rows += [
    ['全程', '去重复购人数', f'round({T_REP:,}×0.82)', f'{T_REP_U:,}人'],
    ['全程', '基盘复购率', f'{T_REP_U:,}÷{OLD_BASE:,}', f'{REP_RATE*100:.1f}%'],
    ['全程', '全程混合客单', f'${T_GMV:,}÷{T_NEW+T_REP:,}', f'${AOV_ALL:.2f}'],
]
sheet(wb, '目标推导过程', ['阶段', '指标', '计算式', '结果'], rows, [10, 14, 34, 14],
      '棉朵BloomBaby · 目标推导过程审计表',
      notes=['口径说明：⌈⌉=向上取整(GS-06)；round=四舍五入(GS-07)。'])
# S5 可行性校验
rows = [
    ['流量容量', 'GS-10', f'各阶段可支撑新客数 蓄水{cap_phase[0]:,}/预售{cap_phase[1]:,}/爆发{cap_phase[2]:,}/返场{cap_phase[3]:,}=合计{CAP_TOTAL:,}',
     f'拉新目标{T_NEW:,}', '通过：逐阶段容量≥目标，流量不构成瓶颈'],
    ['CAC预算', 'GS-09', f'拉新成本需求={T_NEW:,}×$18=${cost_need:,}；付费拉新上限=⌊$145,000÷$18⌋={paid_cap:,}人',
     f'缺口{T_NEW:,}−{paid_cap:,}={gap_new}人', '不通过：需非付费渠道回补594人（见缺口与策略）'],
    ['复购基线', '附件01', f'目标复购率{REP_RATE*100:.1f}% vs 2024双11基线35.2%(+2.8pp)',
     f'{T_REP_U:,}/{OLD_BASE:,}', '挑战目标：需返场期沉睡唤醒专项承接'],
    ['GMV同比', '附件01/03', f'${T_GMV:,}÷${GMV_2024_D11:,}−1', f'+{YOY*100:.1f}%', '目标增幅高于2024双11vs618趋势，属冲刺目标'],
]
sheet(wb, '可行性校验', ['校验项', '规则依据', '计算过程', '结果', '判定与处置'], rows, [12, 12, 58, 22, 40],
      '棉朵BloomBaby · 目标可行性双重校验（GS-09~10）',
      notes=['口径说明：①容量=附件04各渠道新客UV×预估CVR加总；②CAC上限$18为预算红线，超出部分不得由拉新定向预算支付。'])
# S6 缺口与策略
rows = [
    ['拉新缺口', f'缺口{gap_new}人，GMV敞口≈${gap_gmv:,}(594×全程新客混合客单${AOV_NEW_MIX:.2f})',
     '①老带新裂变：企微私域发起「拼团+推荐有礼」，目标回补350人（估算）；②自然流量/内容SEO：小红书+独立站内容种草，目标回补250人（估算）；合计600≥594，缺口闭合', '私域运营组+内容组'],
    ['复购率挑战', f'目标38.0%高于2024双11基线35.2%两个百分点以上',
     '返场期设沉睡唤醒专项：附件02沉睡3,700人中可触达1,850人，定向发放回流券；预售期会员提前购锁定忠诚/活跃复购基本盘6,300人', 'CRM组'],
    ['爆发期集中度', '爆发期承载GMV 43%($516,000)，单点履约/库存风险高',
     '预售期定金锁定老客AOV最高($85)的高价值盘，爆发期前完成备货压测；返场期保留20%货盘余量承接复购', '运营委员会'],
]
sheet(wb, '缺口与策略', ['风险/缺口项', '量化描述', '达成策略与回补方案', '责任方'], rows, [14, 40, 70, 14],
      '棉朵BloomBaby · 目标缺口量化与达成策略',
      notes=['口径说明：回补人数为策略估算值，非复算目标值；缺口闭合判定=回补合计≥缺口594人。'])
wb.save(os.path.join(DEL, '2025双11大促分阶段客户运营目标方案.xlsx'))

print('done:', os.listdir(ATT), os.listdir(DEL))
