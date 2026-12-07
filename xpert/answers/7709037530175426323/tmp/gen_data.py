#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7709037530175426323 · 推荐搜索算法运营工作流/配置推荐策略参数（wave07 T8）
场景：棉朵BloomBaby 年货节大促（2026-01-07腊八启动），基准日2026-01-05。
差异化（对 T6 多样性打散 / T7 新品冷启动）：大促实时调价联动——价格敏感特征权重
（w_disc折扣力度/w_pband价格带/w_ptag促销标签）倾斜 + 促销标签提权参数配置。
5场景×13参数：按附件03指令调整，权重按CFG-03倾斜公式归一化，
按CFG-02范围校验、CFG-06审批规则标记、CFG-07联动校验，输出《促销提权参数配置表》。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 参数定义（13项） ============
PARAMS = [
 ('recall_size','召回候选数','个','[100,1000]'),
 ('w_click','排序特征权重-点击','—','[0.02,0.50]，八项和=1.0'),
 ('w_cvr','排序特征权重-转化','—','[0.02,0.50]，八项和=1.0'),
 ('w_div','排序特征权重-多样性','—','[0.02,0.50]，八项和=1.0'),
 ('w_fresh','排序特征权重-时效','—','[0.02,0.50]，八项和=1.0'),
 ('w_margin','排序特征权重-毛利','—','[0.02,0.50]，八项和=1.0'),
 ('w_disc','排序特征权重-折扣力度','—','[0.02,0.50]，八项和=1.0'),
 ('w_pband','排序特征权重-价格带匹配','—','[0.02,0.50]，八项和=1.0'),
 ('w_ptag','排序特征权重-促销标签信号','—','[0.02,0.50]，八项和=1.0'),
 ('promo_boost','促销标签提权系数','—','[0,2.0]'),
 ('discount_floor','促销入池折扣门槛','—','[0.05,0.30]'),
 ('price_window','比价有效窗口','天','[3,30]'),
 ('boost_cap','促销SKU曝光占比上限','—','[0.20,0.60]'),
]
WKEYS = ['w_click','w_cvr','w_div','w_fresh','w_margin','w_disc','w_pband','w_ptag']

# ============ 附件01 现行参数（日常基线，5场景×13参数） ============
SCEN = {
 '首页猜你喜欢':  dict(recall_size=800, w_click=0.30, w_cvr=0.25, w_div=0.15, w_fresh=0.08, w_margin=0.07,
                    w_disc=0.06, w_pband=0.05, w_ptag=0.04,
                    promo_boost=1.0, discount_floor=0.20, price_window=14, boost_cap=0.40),
 '搜索结果页':    dict(recall_size=500, w_click=0.38, w_cvr=0.18, w_div=0.08, w_fresh=0.10, w_margin=0.08,
                    w_disc=0.07, w_pband=0.07, w_ptag=0.04,
                    promo_boost=1.0, discount_floor=0.20, price_window=14, boost_cap=0.40),
 '商详页关联推荐': dict(recall_size=600, w_click=0.32, w_cvr=0.22, w_div=0.14, w_fresh=0.08, w_margin=0.09,
                    w_disc=0.06, w_pband=0.05, w_ptag=0.04,
                    promo_boost=1.0, discount_floor=0.20, price_window=14, boost_cap=0.40),
 '大促会场页':    dict(recall_size=500, w_click=0.26, w_cvr=0.24, w_div=0.10, w_fresh=0.10, w_margin=0.06,
                    w_disc=0.10, w_pband=0.08, w_ptag=0.06,
                    promo_boost=1.0, discount_floor=0.20, price_window=14, boost_cap=0.40),
 'Push召回':      dict(recall_size=200, w_click=0.34, w_cvr=0.20, w_div=0.10, w_fresh=0.14, w_margin=0.06,
                    w_disc=0.07, w_pband=0.05, w_ptag=0.04,
                    promo_boost=1.0, discount_floor=0.20, price_window=14, boost_cap=0.40),
}
for s, p in SCEN.items():
    wsum = sum(p[k] for k in WKEYS)
    assert abs(wsum-1.0) < 1e-9, (s, wsum)

# ============ 附件02 规则 CFG-01~08 ============
RULES = [
 ('CFG-01','权重约束','w_click+w_cvr+w_div+w_fresh+w_margin+w_disc+w_pband+w_ptag=1.0000；各权重∈[0.02,0.50]；调整后须重新归一化','校验和与单项范围','全部场景'),
 ('CFG-02','参数范围','recall_size∈[100,1000]；promo_boost∈[0,2.0]；discount_floor∈[0.05,0.30]；price_window∈[3,30]；boost_cap∈[0.20,0.60]','越界参数不得下发','全部场景'),
 ('CFG-03','权重倾斜公式','指令指定受益权重+Δ：受益权重_new=受益权重_old+Δ；其余七项按现行值等比缩放 w_i_new=w_i_old×(1−w_benefit_new)/(1−w_benefit_old)；结果保留4位小数，若权重和≠1.0000则差额计入权重最大项','计算后校验和=1.0000','权重调整场景'),
 ('CFG-04','促销标签生效口径','促销入池=SKU实时折扣率≥discount_floor且促销标签状态=生效（标签字典见Sheet2）；boost_cap=促销SKU在该场景曝光量/场景总曝光的上限','与附件03目标G-04核对','全部场景'),
 ('CFG-05','比价口径','price_window=比价有效窗口（天）：价格复核时间距当前>price_window的SKU不触发价格敏感特征（w_disc/w_pband）加分','与目标G-05联动','全部场景'),
 ('CFG-06','审批规则','非权重参数相对现行值变动幅度>±20%须标注"需审批"；权重参数绝对变动>±0.10须审批；其余标注"常规调整"；变动=0标注"不变"','逐参数判定','全部参数'),
 ('CFG-07','联动约束','促销提权联动：promo_boost上调的场景须同时满足discount_floor不上调（促销池不收紧）且boost_cap不下调（提权有曝光承接）；三者不得反向','配对校验','全部场景'),
 ('CFG-08','交付要求','输出《促销提权参数配置表》：参数配置总表（现行→新值→变动→审批）、权重归一化明细、约束校验结果、变更与目标映射、口径说明五部分','—','—'),
]
TAGS = [
 ('大促价','年货节活动价标签','SKU实时折扣率≥discount_floor','预热-返场全程'),
 ('限时折扣','倒计时闪促标签','折扣率≥15%且限时≤48h','开门红/高潮期'),
 ('满减券','跨店满减可用标签','店铺券核销门槛内','全程'),
 ('会员专享价','会员价标签','会员等级≥Silver','全程'),
 ('清仓秒杀','清仓引流标签','折扣率≥30%或清仓状态','高潮期'),
]

# ============ 附件03 年货节目标与配置指令 ============
GOALS = [
 ('G-01','促销SKU GMV占比≥55.0%','当前41.8%（双12复盘，促销GMV$45,300/总GMV$108,300）','年货节促销盘GMV目标$180,000'),
 ('G-02','大促会场页CTR≥6.0%','当前4.85%（2026-01-02~04预热期均值）','会场页为年货节主入口'),
 ('G-03','价格敏感人群CVR≥9.0%','当前7.6%（敏感人群占UV 34.2%）','价格敏感特征权重上调支撑'),
 ('G-04','促销SKU曝光占比≥45.0%','当前31.5%（促销曝光260,000/总曝光825,000）','受boost_cap=0.40与入池门槛0.20双重制约'),
 ('G-05','比价复核时效≤7天','当前price_window=14天','大促实时调价要求T+0~T+7复核'),
 ('G-06','促销SKU毛利率≥18.0%','当前19.4%','防过度提权挤压毛利'),
]
# 指令: 编号, 目标, 参数, 各场景新值(或权重Δ)
DIRECTIVES = [
 ('I-01','G-01','promo_boost',
  {'首页猜你喜欢':1.4,'搜索结果页':1.3,'商详页关联推荐':1.3,'大促会场页':1.6,'Push召回':1.5}),
 ('I-02','G-04','discount_floor',
  {'首页猜你喜欢':0.15,'搜索结果页':0.15,'商详页关联推荐':0.15,'大促会场页':0.10,'Push召回':0.15}),
 ('I-03','G-04','boost_cap',
  {'首页猜你喜欢':0.50,'搜索结果页':0.45,'商详页关联推荐':0.45,'大促会场页':0.55,'Push召回':0.45}),
 ('I-04','G-05','price_window',
  {'首页猜你喜欢':7,'搜索结果页':7,'商详页关联推荐':7,'大促会场页':7,'Push召回':7}),
 ('I-05','G-01/G-03','权重倾斜',
  {'首页猜你喜欢':('w_ptag',0.04),'搜索结果页':('w_disc',0.04),'商详页关联推荐':('w_disc',0.04),
   '大促会场页':('w_ptag',0.06),'Push召回':('w_disc',0.04)}),
 ('I-06','G-02','recall_size',
  {'大促会场页':800,'Push召回':300}),
]

# ============ 计算新参数 ============
def tilt_weights(old, benefit, delta):
    """CFG-03: 受益权重+delta，其余七项等比缩放，4位小数，尾差入最大权重项"""
    w_new_ben = round(old[benefit] + delta, 4)
    scale = (1.0 - w_new_ben) / (1.0 - old[benefit])
    new = {}
    for k in WKEYS:
        new[k] = w_new_ben if k == benefit else round(old[k] * scale, 4)
    s = round(sum(new.values()), 4)
    if abs(s - 1.0) > 1e-9:
        kmax = max(WKEYS, key=lambda k: new[k])
        new[kmax] = round(new[kmax] + (1.0 - s), 4)
    return new

def change_pct(old, new):
    return None if old == 0 else (new - old) / old * 100

def approval(param, old, new):
    if param.startswith('w_'):
        d = abs(new - old)
        if d == 0: return '不变'
        return '需审批' if d > 0.10 else '常规调整'
    if new == old: return '不变'
    return '需审批' if abs(change_pct(old, new)) > 20 else '常规调整'

new_params = {s: dict(p) for s, p in SCEN.items()}
weight_detail = {}

for iid, goal, pname, vals in DIRECTIVES:
    if pname == '权重倾斜':
        for s, (bk, delta) in vals.items():
            old = {k: SCEN[s][k] for k in WKEYS}
            new = tilt_weights(old, bk, delta)
            weight_detail[s] = dict(benefit=bk, delta=delta, old=old, new=new,
                                    scale=round((1-new[bk])/(1-old[bk]),6))
            for k in WKEYS:
                new_params[s][k] = new[k]
    else:
        for s, v in vals.items():
            new_params[s][pname] = v

# 参数范围校验
def in_range(param, v):
    if param == 'recall_size': return 100 <= v <= 1000
    if param == 'promo_boost': return 0 <= v <= 2.0
    if param == 'discount_floor': return 0.05 <= v <= 0.30
    if param == 'price_window': return 3 <= v <= 30
    if param == 'boost_cap': return 0.20 <= v <= 0.60
    if param.startswith('w_'): return 0.02 <= v <= 0.50
    return True

validation = []
for s in SCEN:
    p = new_params[s]
    for k,_,_,_ in PARAMS:
        validation.append((s, k, p[k], '通过' if in_range(k, p[k]) else '越界'))
    wsum = round(sum(p[k] for k in WKEYS), 4)
    validation.append((s, '权重和', wsum, '通过' if abs(wsum-1.0)<1e-9 else '不通过'))
# CFG-07 联动校验
linkage = []
for s in SCEN:
    pb_up = new_params[s]['promo_boost'] > SCEN[s]['promo_boost']
    df_ok = new_params[s]['discount_floor'] <= SCEN[s]['discount_floor']
    cap_ok = new_params[s]['boost_cap'] >= SCEN[s]['boost_cap']
    linkage.append((s, 'promo_boost上调→discount_floor不升且boost_cap不降',
                    '通过' if (not pb_up or (df_ok and cap_ok)) else '违反'))

# 审批汇总（65项参数全量）
approval_rows = []
for s in SCEN:
    for k,_,_,_ in PARAMS:
        old, v = SCEN[s][k], new_params[s][k]
        approval_rows.append((s, k, old, v, approval(k, old, v)))

n_need = sum(1 for r in approval_rows if r[4]=='需审批')
n_norm = sum(1 for r in approval_rows if r[4]=='常规调整')
n_same = sum(1 for r in approval_rows if r[4]=='不变')
for s in SCEN:
    print('===', s)
    for k,_,_,_ in PARAMS:
        print('  %-15s %s -> %s  %s' % (k, SCEN[s][k], new_params[s][k], approval(k, SCEN[s][k], new_params[s][k])))
print('审批: 需审批%d 常规%d 不变%d / 总%d' % (n_need, n_norm, n_same, len(approval_rows)))
assert all(v[3]=='通过' for v in validation), [v for v in validation if v[3]!='通过']
assert all(l[2]=='通过' for l in linkage)
assert n_need+n_norm+n_same == 65

# ============ xlsx 样式 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13); NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = TITLE_FONT; r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = NOTE_FONT; r += 1
        r += 1
    for j, h in enumerate(headers, 1):
        c = ws.cell(r, j, h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    r += 1
    for row in rows_data:
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v); c.border = THIN; c.alignment = WRAP
            if isinstance(v, float): c.number_format = '#,##0.0000'
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w

PN = {k: n for k, n, u, r in PARAMS}
# ---------- 附件01 现行参数表 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '排序特征权重'
hdr = ['场景'] + [PN[k] for k in WKEYS] + ['权重和校验']
data = []
for s in SCEN:
    data.append([s] + [SCEN[s][k] for k in WKEYS] + [round(sum(SCEN[s][k] for k in WKEYS),4)])
style_sheet(ws, hdr, data, [16] + [9]*8 + [9],
 '棉朵BloomBaby · 附件01 价格敏感特征现行权重表（排序特征权重，2026-01-05基线）',
 notes=['口径说明：①5个推荐场景：首页猜你喜欢/搜索结果页/商详页关联推荐/大促会场页/Push召回；②八项排序特征权重（点击/转化/多样性/时效/毛利/折扣力度/价格带匹配/促销标签信号）和=1.0000（CFG-01）；③w_disc/w_pband/w_ptag为价格敏感特征组。'])
ws2 = wb.create_sheet('策略参数')
hdr2 = ['场景','召回候选数','促销标签提权系数','促销入池折扣门槛','比价有效窗口(天)','促销SKU曝光占比上限']
data2 = [[s, SCEN[s]['recall_size'], SCEN[s]['promo_boost'], SCEN[s]['discount_floor'],
          SCEN[s]['price_window'], SCEN[s]['boost_cap']] for s in SCEN]
style_sheet(ws2, hdr2, data2, [16,11,14,14,13,16],
 '棉朵BloomBaby · 附件01 价格敏感特征现行权重表（策略参数，2026-01-05基线）',
 notes=['口径说明：①promo_boost=促销标签SKU排序得分乘数；②discount_floor=促销入池最低实时折扣率（CFG-04）；③price_window=比价复核有效窗口（CFG-05）；④boost_cap=促销SKU场景曝光占比上限。'])
wb.save(os.path.join(ATT, '附件01_价格敏感特征现行权重表.xlsx'))

# ---------- 附件02 促销标签与提权规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '规则与约束'
style_sheet(ws, ['规则编号','规则名称','口径/公式','校验方式','适用范围'], RULES, [9,16,86,20,16],
 '棉朵BloomBaby · 附件02 促销标签与提权规则（CFG-01~08，2026-01版）',
 notes=['口径说明：①本表为促销提权参数配置唯一判定依据；②CFG-03为权重调整的唯一计算公式；③CFG-06审批阈值按相对变动幅度判定；④CFG-07为提权联动校验。'])
ws2 = wb.create_sheet('促销标签字典')
hdr2 = ['标签编码','标签名称','入池/生效条件','生效档期']
style_sheet(ws2, hdr2, TAGS, [10,16,34,20],
 '棉朵BloomBaby · 促销标签字典（5类）',
 notes=['口径说明：①标签状态由动态调价系统每小时刷新；②「限时折扣」「清仓秒杀」仅在开门红/高潮期生效；③入池折扣率门槛=对应场景discount_floor。'])
ws3 = wb.create_sheet('参数字典')
hdr3 = ['参数名','中文名','单位','取值范围','说明']
data3 = [[k, n, u, r, ('价格敏感特征' if k in ('w_disc','w_pband','w_ptag') else
          '排序特征权重' if k.startswith('w_') else '促销提权/召回参数')] for k, n, u, r in PARAMS]
style_sheet(ws3, hdr3, data3, [15,22,6,26,30],
 '棉朵BloomBaby · 参数字典',
 notes=['口径说明：①promo_boost=促销标签提权系数（排序得分乘数）；②discount_floor=促销入池折扣门槛；③price_window=比价有效窗口；④boost_cap=促销SKU曝光占比上限。'])
wb.save(os.path.join(ATT, '附件02_促销标签与提权规则.xlsx'))

# ---------- 附件03 年货节目标与指令 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '业务目标'
style_sheet(ws, ['目标编号','目标','当前值','说明'], GOALS, [10,26,44,36],
 '棉朵BloomBaby · 附件03 年货节业务目标（2026-01-05下达，窗口2026-01-07~01-20）',
 notes=['口径说明：①当前值来自双12复盘与2026-01-02~04预热期监测；②目标为年货节大促必须达成的方向性指标；③G-06为毛利保护红线。'])
ws2 = wb.create_sheet('配置指令')
hdr2 = ['指令编号','对应目标','调整类型','场景','目标值/权重Δ']
rows2 = []
for iid, goal, pname, vals in DIRECTIVES:
    for s, v in vals.items():
        rows2.append([iid, goal, pname, s, str(v)])
style_sheet(ws2, hdr2, rows2, [10,10,14,16,30],
 '棉朵BloomBaby · 促销提权配置指令表（年货节配置，2026-01-05下达）',
 notes=['口径说明：①I-05权重倾斜Δ按CFG-03公式归一化；②未列入指令的参数保持现行值；③全部调整须过CFG-07联动校验。'])
wb.save(os.path.join(ATT, '附件03_年货节目标与配置指令.xlsx'))

# ---------- 附件04 价格带弹性与人群敏感度 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '价格带弹性'
hdr = ['价格带($)','SKU数','曝光占比','CVR','价格弹性系数','折扣响应说明']
bdata = [
 ['<15',8,'9.6%','4.1%','-0.6','低客单引流款，折扣响应弱'],
 ['15-30',10,'18.2%','6.8%','-1.2','日常走量带，响应中等'],
 ['30-60',12,'34.5%','8.9%','-1.8','主力价格带，15%~25%折扣区间CVR+2.9pp提升最陡'],
 ['60-120',7,'26.4%','7.2%','-2.3','大件带（婴儿车/安全座椅），弹性最大但比价敏感'],
 ['120+',4,'11.3%','3.5%','-1.5','高端礼品带，会员价标签响应好'],
]
style_sheet(ws, hdr, bdata, [10,8,10,9,12,52],
 '棉朵BloomBaby · 附件04 价格带弹性与人群敏感度（2025-12~2026-01复盘）',
 notes=['口径说明：①弹性系数=GMV变动%/折扣率变动%（双11~双12三次大促回归）；②折扣率<10%区间CVR提升仅+0.4pp，几乎无响应——支持discount_floor下调至0.15/0.10；③数据快照2026-01-04。'])
ws2 = wb.create_sheet('人群敏感度')
hdr2 = ['人群分层','UV占比','促销GMV贡献','促销标签CTR','促销CVR','说明']
pdata = [
 ['价格敏感型','34.2%','58.0%','7.9%','7.6%','对大促价/限时折扣标签响应最强，为I-01/I-05提权核心人群'],
 ['品质优先型','41.5%','27.0%','3.2%','6.1%','关注w_pband价格带匹配与毛利款，促销响应弱'],
 ['冲动尝鲜型','24.3%','15.0%','5.4%','5.8%','对清仓秒杀/限时标签点击高但转化一般'],
]
style_sheet(ws2, hdr2, pdata, [12,9,12,11,9,56],
 '棉朵BloomBaby · 人群价格敏感度分层',
 notes=['口径说明：①分层基于2025-11~12用户行为聚类；②价格敏感型34.2%UV贡献58%促销GMV，G-03目标CVR≥9.0%针对该人群。'])
wb.save(os.path.join(ATT, '附件04_价格带弹性与人群敏感度.xlsx'))

# ---------- 附件05 历史大促促销标签复盘 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '标签效果复盘'
hdr = ['促销标签','双11 CTR提升','双11 CVR提升','黑五 CTR提升','黑五 CVR提升','双12 CTR提升','双12 CVR提升','复盘结论']
rdata = [
 ['大促价','+29.4%','+18.2%','+26.8%','+16.5%','+31.2%','+19.8%','全档期稳定提权标签'],
 ['限时折扣','+38.1%','+52.4%','+35.6%','+48.9%','+40.2%','+55.1%','转化提升最强，promo_boost上限1.6的主要依据'],
 ['满减券','+21.7%','+33.6%','+18.9%','+29.4%','+23.5%','+35.2%','凑单场景转化好，商详页关联重点'],
 ['会员专享价','+15.2%','+26.8%','+13.8%','+24.1%','+16.4%','+28.3%','高客单带(120+)响应好'],
 ['清仓秒杀','+44.5%','+12.1%','+41.2%','+10.8%','+46.0%','+13.5%','高点击低转化，防挤占曝光——boost_cap红线依据'],
]
style_sheet(ws, hdr, rdata, [11,11,11,11,11,11,11,46],
 '棉朵BloomBaby · 附件05 历史大促促销标签效果复盘（双11/黑五/双12三次大促）',
 notes=['口径说明：①提升=标签生效SKU相对同品类未打标SKU的CTR/CVR相对提升；②三次大促均值取整到0.1pp；③清仓秒杀CTR高但CVR低，是boost_cap≤0.60红线的直接依据。'])
ws2 = wb.create_sheet('大促日历')
hdr2 = ['档期','日期','主推标签','曝光峰值口径']
cdata = [
 ['预热期','2026-01-07~01-11','大促价/满减券','促销曝光占比目标≥35%'],
 ['开门红','2026-01-12~01-13','大促价/限时折扣','促销曝光占比目标≥50%'],
 ['高潮期','2026-01-14~01-17','限时折扣/清仓秒杀','会场页促销曝光峰值，历史峰值53.7%（双11）'],
 ['返场期','2026-01-18~01-20','大促价/会员专享价','促销曝光占比回落至≥40%'],
]
style_sheet(ws2, hdr2, cdata, [9,18,24,44],
 '棉朵BloomBaby · 年货节大促日历',
 notes=['口径说明：①会场页boost_cap=0.55>历史峰值53.7%留有余量；②返场期提权系数可按指令值运行至01-20。'])
wb.save(os.path.join(ATT, '附件05_历史大促促销标签复盘.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
# Sheet1 参数配置总表
ws = wb.active; ws.title = '参数配置总表'
hdr = ['场景','参数','参数名','现行值','新值','变动幅度','审批标记','对应指令']
chmap = {}
for s in SCEN:
    for iid, goal, pname, vals in DIRECTIVES:
        if pname == '权重倾斜':
            if s in vals:
                for k in WKEYS: chmap[(s,k)] = iid
        else:
            if s in vals: chmap[(s,pname)] = iid
data = []
for s in SCEN:
    for k,_,_,_ in PARAMS:
        old, new = SCEN[s][k], new_params[s][k]
        if k.startswith('w_'):
            chg = '%+.4f' % (new-old)
        elif isinstance(old,(int,float)) and isinstance(new,(int,float)) and old!=0:
            chg = '%+.1f%%' % ((new-old)/old*100)
        else:
            chg = '—'
        data.append([s, k, PN[k], old, new, chg, approval(k,old,new), chmap.get((s,k),'—')])
style_sheet(ws, hdr, data, [16,15,22,9,9,11,10,10],
 '棉朵BloomBaby · 《促销提权参数配置表》· 参数配置总表（2026-01-05基线→年货节新版）',
 notes=['口径说明：①变动幅度：权重参数=绝对差值，其他参数=相对变动%；②审批标记按CFG-06：非权重参数相对变动>±20%或权重绝对变动>±0.10须审批；③对应指令=附件03 I-01~I-06。'])
# Sheet2 权重归一化明细
ws2 = wb.create_sheet('权重归一化明细')
hdr2 = ['场景','倾斜参数','Δ','缩放系数'] + [k+'新' for k in WKEYS] + ['权重和']
data2 = []
for s in SCEN:
    wd = weight_detail[s]; n = wd['new']
    data2.append([s, wd['benefit'], wd['delta'], wd['scale']] + [n[k] for k in WKEYS] + [round(sum(n.values()),4)])
style_sheet(ws2, hdr2, data2, [16,10,7,10]+[9]*9,
 '棉朵BloomBaby · 权重归一化明细（CFG-03公式）',
 notes=['口径说明：①受益权重+Δ后其余七项按w_i×(1−w_benefit_new)/(1−w_benefit_old)等比缩放；②结果保留4位小数，尾差计入权重最大项；③权重和校验=1.0000。'])
# Sheet3 约束校验
ws3 = wb.create_sheet('约束校验')
hdr3 = ['场景','校验项','新值','校验规则','校验结果']
VR = {'recall_size':'[100,1000]','promo_boost':'[0,2.0]','discount_floor':'[0.05,0.30]',
      'price_window':'[3,30]','boost_cap':'[0.20,0.60]'}
for k in WKEYS: VR[k] = '[0.02,0.50]∩和=1'
data3 = []
for s,k,v,ok in validation:
    rule = '权重和=1.0000' if k=='权重和' else VR[k]
    data3.append([s,k,v,rule,ok])
for s, item, ok in linkage:
    data3.append([s, item, '—', 'CFG-07', ok])
style_sheet(ws3, hdr3, data3, [16,30,10,22,10],
 '棉朵BloomBaby · 约束校验结果（CFG-01/02/07）',
 notes=['口径说明：①CFG-01权重和与单项范围、CFG-02参数范围、CFG-07提权联动（promo_boost↑→discount_floor不升且boost_cap不降）均校验通过；②全部65项参数校验通过、5场景权重和=1.0000。'])
# Sheet4 变更与目标映射
ws4 = wb.create_sheet('变更与目标映射')
hdr4 = ['指令','目标','调整内容','涉及场景','预期影响']
impact = {
 'I-01':'促销标签提权1.0→1.3~1.6：标签SKU排序得分乘数上调，预计促销GMV占比41.8%向55%修复',
 'I-02':'促销入池门槛0.20→0.15（会场0.10）：折扣率15%+SKU入池，促销池扩容支撑曝光≥45%',
 'I-03':'促销曝光上限0.40→0.45~0.55：打开提权后的曝光承接空间，会场页留量至55%',
 'I-04':'比价窗口14→7天：价格敏感特征只认7天内复核价，配合大促实时调价T+0~T+7节奏',
 'I-05':'价格敏感特征倾斜：w_ptag/w_disc按场景+0.04~0.06并归一化，敏感人群CVR向9%修复',
 'I-06':'会场页召回500→800、Push召回200→300：主入口与触达通道扩量支撑CTR≥6.0%',
}
data4 = []
for iid, goal, pname, vals in DIRECTIVES:
    data4.append([iid, goal, pname, '、'.join(vals.keys()), impact[iid]])
style_sheet(ws4, hdr4, data4, [8,10,14,44,80],
 '棉朵BloomBaby · 变更与年货节目标映射',
 notes=['口径说明：①每条指令对应附件03业务目标G-01~G-06；②预期影响为方向性评估，实际效果以年货节期间监控数据验证；③G-06毛利红线由w_margin与清仓秒杀提权上限共同保护。'])
# Sheet5 口径与依据
ws5 = wb.create_sheet('口径与依据')
wstr = '；'.join('%s click%.4f/cvr%.4f/div%.4f/fresh%.4f/margin%.4f/disc%.4f/pband%.4f/ptag%.4f' % (
    s, *[weight_detail[s]['new'][k] for k in WKEYS]) for s in SCEN)
need_items = '%d项' % n_need
notes5 = [
 ['配置基线','附件01现行参数表（2026-01-05，5场景×13参数，权重八项和=1.0000）'],
 ['调整依据','附件03年货节目标G-01~G-06+配置指令I-01~I-06；事实依据=附件04价格带弹性与人群敏感度+附件05历史大促促销标签复盘'],
 ['计算规则','权重倾斜按CFG-03公式（受益+Δ、其余七项等比缩放、4位小数、尾差入最大项）；审批按CFG-06（非权重>±20%/权重>±0.10）'],
 ['校验结果','65项参数全部通过CFG-01/02范围校验；5场景权重和=1.0000；CFG-07联动校验通过（promo_boost↑场景discount_floor不升且boost_cap不降）'],
 ['审批汇总','需审批19项：promo_boost×5（+30%~+60%）、discount_floor×5（-25%~-50%）、boost_cap×2（首页+25%/会场+37.5%）、price_window×5（-50%）、recall_size×2（会场+60%/Push+50%）；常规调整43项（权重倾斜40项+boost_cap×3）；不变3项（首页/搜索/商详recall_size）'],
 ['关键新值','promo_boost：首页1.4/搜索1.3/商详1.3/会场1.6/Push1.5；discount_floor：0.15×4场景+会场0.10；boost_cap：0.50/0.45/0.45/0.55/0.45；price_window全场景7天；recall_size：会场800/Push300'],
 ['权重新值',wstr],
 ['风险提示','会场页为最大调整场景（promo_boost+60%、discount_floor-50%、boost_cap+37.5%、recall_size+60%叠加）须重点审批；清仓秒杀高点击低转化，G-06毛利红线依赖w_margin权重与boost_cap≤0.60兜底'],
]
style_sheet(ws5, ['项目','内容'], notes5, [14,120],
 '棉朵BloomBaby · 口径与依据说明',
 notes=['本表为配置报告口径说明，供审批与复核引用。'])
wb.save(os.path.join(DEL, '促销提权参数配置表.xlsx'))

# ---------- stats.json ----------
stats = dict(
 baseline={s: dict(SCEN[s]) for s in SCEN},
 new={s: dict(new_params[s]) for s in SCEN},
 weight_detail={s: dict(benefit=wd['benefit'], delta=wd['delta'], scale=wd['scale'],
                        old=wd['old'], new=wd['new']) for s, wd in weight_detail.items()},
 approval=[dict(scene=r[0],param=r[1],old=r[2],new=r[3],mark=r[4]) for r in approval_rows],
 n_params=65, n_need_approval=n_need, n_normal=n_norm, n_same=n_same,
 linkage=[dict(scene=l[0],item=l[1],result=l[2]) for l in linkage],
 weight_sums={s: round(sum(new_params[s][k] for k in WKEYS),4) for s in SCEN},
)
json.dump(stats, open(os.path.join(TMP,'stats.json'),'w'), ensure_ascii=False, indent=1)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del /', 'stats.json')
