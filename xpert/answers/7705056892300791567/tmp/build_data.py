#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056892300791567 · 推荐搜索算法运营工作流/配置推荐策略参数（B3）
场景：棉朵BloomBaby 独立站+App 推荐策略参数配置，基准日2025-11-01，双11前调整。
5个推荐场景×11项参数：按附件03业务指令调整，权重按CFG-03倾斜公式归一化，
按CFG-02范围校验、CFG-06审批规则标记，输出《推荐策略参数配置表》。
产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 参数定义 ============
PARAMS = [
 ('recall_size','召回候选数','个','[100,1000]'),
 ('w_click','排序权重-点击','—','[0.05,0.60]，五项和=1.0'),
 ('w_cvr','排序权重-转化','—','[0.05,0.60]，五项和=1.0'),
 ('w_div','排序权重-多样性','—','[0.05,0.60]，五项和=1.0'),
 ('w_fresh','排序权重-时效','—','[0.05,0.60]，五项和=1.0'),
 ('w_margin','排序权重-毛利','—','[0.05,0.60]，五项和=1.0'),
 ('epsilon','探索率(冷启动流量占比)','—','[0.01,0.10]'),
 ('cat_cap','类目占比上限','—','[0.20,0.60]'),
 ('exposure_cap','单品曝光占比上限','—','[0.05,0.25]'),
 ('stock_days','库存过滤天数','天','[7,30]'),
 ('new_boost','新品扶持系数','—','[0,2.0]'),
]

# ============ 附件01 现行参数表（5场景×11参数） ============
SCEN = {
 '首页信息流':   dict(recall_size=800, w_click=0.35, w_cvr=0.30, w_div=0.15, w_fresh=0.10, w_margin=0.10,
                    epsilon=0.03, cat_cap=0.40, exposure_cap=0.20, stock_days=7,  new_boost=1.0),
 '商品详情页推荐': dict(recall_size=600, w_click=0.40, w_cvr=0.25, w_div=0.15, w_fresh=0.10, w_margin=0.10,
                    epsilon=0.02, cat_cap=0.50, exposure_cap=0.20, stock_days=7,  new_boost=1.0),
 '购物车推荐':   dict(recall_size=300, w_click=0.30, w_cvr=0.40, w_div=0.15, w_fresh=0.08, w_margin=0.07,
                    epsilon=0.01, cat_cap=0.60, exposure_cap=0.20, stock_days=7,  new_boost=1.0),
 '搜索结果页':   dict(recall_size=500, w_click=0.45, w_cvr=0.20, w_div=0.10, w_fresh=0.15, w_margin=0.10,
                    epsilon=0.02, cat_cap=0.50, exposure_cap=0.20, stock_days=7,  new_boost=1.0),
 '邮件召回':     dict(recall_size=200, w_click=0.35, w_cvr=0.30, w_div=0.15, w_fresh=0.10, w_margin=0.10,
                    epsilon=0.02, cat_cap=0.40, exposure_cap=0.20, stock_days=7,  new_boost=1.0),
}
for s, p in SCEN.items():
    wsum = p['w_click']+p['w_cvr']+p['w_div']+p['w_fresh']+p['w_margin']
    assert abs(wsum-1.0) < 1e-9, (s, wsum)

# ============ 附件02 规则 CFG-01~08 ============
RULES = [
 ('CFG-01','权重约束','w_click+w_cvr+w_div+w_fresh+w_margin=1.0000；各权重∈[0.05,0.60]；调整后须重新归一化','校验和与单项范围','全部场景'),
 ('CFG-02','参数范围','recall_size∈[100,1000]；epsilon∈[0.01,0.10]；cat_cap∈[0.20,0.60]；exposure_cap∈[0.05,0.25]；stock_days∈[7,30]；new_boost∈[0,2.0]','越界参数不得下发','全部场景'),
 ('CFG-03','权重倾斜公式','指令指定受益权重+Δ：受益权重_new=受益权重_old+Δ；其余四项按现行值等比缩放 w_i_new=w_i_old×(1−w_benefit_new)/(1−w_benefit_old)；结果保留4位小数，若权重和≠1.0000则差额计入权重最大项','计算后校验和=1.0000','权重调整场景'),
 ('CFG-04','库存过滤口径','stock_days=库存过滤天数：可售天数<stock_days的SKU不进入该场景候选池；季节性SKU库存=告急（可售<15天）必然被14天阈值过滤','与附件04库存压力表核对','全部场景'),
 ('CFG-05','单品曝光上限口径','exposure_cap=单品曝光占比上限：单SKU在该场景曝光量/场景总曝光≤exposure_cap；用于抑制头部SKU流量集中','与Q4目标G-02联动','信息流/PDP/购物车/搜索'),
 ('CFG-06','审批规则','非权重参数相对现行值变动幅度>±20%须标注"需审批"；权重参数绝对变动>±0.10须审批；其余标注"常规调整"；变动=0标注"不变"','逐参数判定','全部参数'),
 ('CFG-07','联动约束','epsilon与new_boost联动：新品扶持调整时epsilon与new_boost须同向调整，不得单独上调其中一项','配对校验','新品扶持场景'),
 ('CFG-08','交付要求','输出《推荐策略参数配置表》：参数配置总表（现行→新值→变动→审批）、权重归一化明细、约束校验结果、变更与目标映射、口径说明五部分','—','—'),
]

# ============ 附件03 业务目标与调整指令 ============
GOALS = [
 ('G-01','新品期曝光占比≥8.0%','当前3.71%（31,000/836,000）','冷启动流量不足，制约新品验证'),
 ('G-02','单SKU GMV占比≤15.0%','当前BB-1000 29.35%/CS-200 16.65%','头部两款大件流量过度集中'),
 ('G-03','季节性告急SKU降权','BB-Rain/CM-Winter库存=告急仍获曝光','避免超卖与差评风险'),
 ('G-04','邮件召回扩量','当前曝光占比8.93%/CVR 7.88%','高转化低成本渠道可加大投入'),
 ('G-05','整体成交转化率≥6.5%','当前7.80%','维持并小幅提升'),
 ('G-06','整体CTR≥4.0%','当前5.21%','维持'),
]
# 指令: 编号, 目标, 参数, 各场景新值(或权重Δ)
DIRECTIVES = [
 ('I-01','G-01','epsilon+new_boost',
  {'首页信息流':(0.06,1.5),'商品详情页推荐':(0.05,1.4),'购物车推荐':(0.03,1.3),'搜索结果页':(0.04,1.3),'邮件召回':(0.05,1.3)}),
 ('I-02','G-02','exposure_cap',
  {'首页信息流':0.15,'商品详情页推荐':0.15,'购物车推荐':0.15,'搜索结果页':0.15,'邮件召回':0.15}),
 ('I-03','G-03','stock_days',
  {'首页信息流':14,'商品详情页推荐':14,'购物车推荐':14,'搜索结果页':14,'邮件召回':14}),
 ('I-04','G-04','recall_size',
  {'邮件召回':400}),
 ('I-05','G-05','权重倾斜',
  {'首页信息流':('w_cvr',0.05),'商品详情页推荐':('w_div',0.05),'购物车推荐':('w_cvr',0.05),'搜索结果页':('w_click',0.05),'邮件召回':('w_cvr',0.08)}),
 ('I-06','G-06','cat_cap',
  {'首页信息流':0.35,'商品详情页推荐':0.45,'购物车推荐':0.50,'搜索结果页':0.45,'邮件召回':0.35}),
]

# ============ 计算新参数 ============
def tilt_weights(old, benefit, delta):
    """CFG-03: 受益权重+delta，其余等比缩放，4位小数，尾差入最大权重项"""
    keys = ['w_click','w_cvr','w_div','w_fresh','w_margin']
    w = dict(old)
    w_new_ben = w[benefit] + delta
    scale = (1.0 - w_new_ben) / (1.0 - w[benefit])
    new = {}
    for k in keys:
        if k == benefit:
            new[k] = w_new_ben
        else:
            new[k] = round(w[k] * scale, 4)
    s = round(sum(new.values()), 4)
    if abs(s - 1.0) > 1e-9:
        # 尾差计入权重最大项
        kmax = max(keys, key=lambda k: new[k])
        new[kmax] = round(new[kmax] + (1.0 - s), 4)
    return new

def change_pct(old, new):
    if old == 0: return None
    return (new - old) / old * 100

def approval(param, old, new):
    if param.startswith('w_'):
        d = abs(new - old)
        if d == 0: return '不变'
        return '需审批' if d > 0.10 else '常规调整'
    if new == old: return '不变'
    pct = abs(change_pct(old, new))
    return '需审批' if pct > 20 else '常规调整'

# 计算每场景新参数
new_params = {s: dict(p) for s, p in SCEN.items()}
weight_detail = {}
changes = {s: [] for s in SCEN}

for iid, goal, pname, vals in DIRECTIVES:
    if pname == '权重倾斜':
        for s, (bk, delta) in vals.items():
            old = {k: SCEN[s][k] for k in ['w_click','w_cvr','w_div','w_fresh','w_margin']}
            new = tilt_weights(old, bk, delta)
            weight_detail[s] = dict(benefit=bk, delta=delta, old=old, new=new,
                                    scale=round((1-(old[bk]+delta))/(1-old[bk]),6))
            for k in new:
                new_params[s][k] = new[k]
                changes[s].append((k, old[k], new[k], 'CFG-03倾斜'))
    elif pname == 'epsilon+new_boost':
        for s, (ep, nb) in vals.items():
            for k, v in [('epsilon', ep), ('new_boost', nb)]:
                old = SCEN[s][k]
                new_params[s][k] = v
                changes[s].append((k, old, v, iid))
    else:
        for s, v in vals.items():
            old = SCEN[s][pname]
            new_params[s][pname] = v
            changes[s].append((pname, old, v, iid))

# 参数范围校验
def in_range(param, v):
    if param == 'recall_size': return 100 <= v <= 1000
    if param == 'epsilon': return 0.01 <= v <= 0.10
    if param == 'cat_cap': return 0.20 <= v <= 0.60
    if param == 'exposure_cap': return 0.05 <= v <= 0.25
    if param == 'stock_days': return 7 <= v <= 30
    if param == 'new_boost': return 0 <= v <= 2.0
    return True

validation = []
for s in SCEN:
    p = new_params[s]
    wsum = round(p['w_click']+p['w_cvr']+p['w_div']+p['w_fresh']+p['w_margin'], 4)
    for k, v in p.items():
        ok = in_range(k, v)
        if k.startswith('w_'):
            ok = ok and 0.05 <= v <= 0.60
        validation.append((s, k, v, '通过' if ok else '越界'))
    validation.append((s, '权重和', wsum, '通过' if abs(wsum-1.0)<1e-9 else '不通过'))

# 审批汇总
approval_rows = []
for s in SCEN:
    for k, v in new_params[s].items():
        old = SCEN[s][k]
        if old != v or k.startswith('w_'):
            ap = approval(k, old, v)
            approval_rows.append((s, k, old, v, ap))

# 打印核对
for s in SCEN:
    print('===', s)
    for k in ['recall_size','w_click','w_cvr','w_div','w_fresh','w_margin','epsilon','cat_cap','exposure_cap','stock_days','new_boost']:
        print('  %-14s %s -> %s' % (k, SCEN[s][k], new_params[s][k]))
n_need = sum(1 for r in approval_rows if r[4]=='需审批')
n_norm = sum(1 for r in approval_rows if r[4]=='常规调整')
n_same = sum(1 for r in approval_rows if r[4]=='不变')
print('审批: 需审批%d 常规%d 不变%d' % (n_need, n_norm, n_same))
assert all(v[3]=='通过' for v in validation if v[1]!='权重和')
assert all(v[3]=='通过' for v in validation if v[1]=='权重和')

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
            if isinstance(v, float): c.number_format = '#,##0.00'
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(4, 1)

PNAME = {k: n for k, n, u, r in PARAMS}
# ---------- 附件01 现行参数表 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '现行参数'
hdr = ['场景'] + [PNAME[k] for k,_,_,_ in PARAMS]
data = []
for s in SCEN:
    data.append([s] + [SCEN[s][k] for k,_,_,_ in PARAMS])
style_sheet(ws, hdr, data, [18] + [11]*11,
 '棉朵BloomBaby · 附件01 推荐策略现行参数表（2025-11-01基线）',
 notes=['口径说明：①5个推荐场景：首页信息流/商品详情页推荐/购物车推荐/搜索结果页/邮件召回；②权重五项（点击/转化/多样性/时效/毛利）和=1.0000（CFG-01）；③参数定义与范围见附件02 CFG-01~02。'])
wb.save(os.path.join(ATT, '附件01_推荐策略现行参数表.xlsx'))

# ---------- 附件02 规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '规则与约束'
hdr = ['规则编号','规则名称','口径/公式','校验方式','适用范围']
style_sheet(ws, hdr, RULES, [9,16,80,20,16],
 '棉朵BloomBaby · 附件02 参数调整规则与约束（CFG-01~08，2025-11版）',
 notes=['口径说明：①本表为参数配置唯一判定依据；②CFG-03为权重调整的唯一计算公式；③CFG-06审批阈值按相对变动幅度判定。'])
ws2 = wb.create_sheet('参数字典')
hdr2 = ['参数名','中文名','单位','取值范围','说明']
data2 = [[k, n, u, r, '排序/召回/过滤/扶持参数'] for k, n, u, r in PARAMS]
style_sheet(ws2, hdr2, data2, [16,20,6,26,40],
 '棉朵BloomBaby · 参数字典',
 notes=['口径说明：①epsilon=探索率=冷启动流量占比；②exposure_cap=单品曝光占比上限；③stock_days=可售天数过滤阈值；④new_boost=新品排序得分扶持系数。'])
wb.save(os.path.join(ATT, '附件02_参数调整规则与约束.xlsx'))

# ---------- 附件03 目标与指令 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '业务目标'
hdr = ['目标编号','目标','当前值','说明']
style_sheet(ws, hdr, GOALS, [10,26,34,44],
 '棉朵BloomBaby · 附件03 Q4业务目标（2025-10评估基线）',
 notes=['口径说明：①当前值来自2025-10推荐流量复盘（同品牌数据宇宙）；②目标为双11前必须达成的方向性指标。'])
ws2 = wb.create_sheet('调整指令')
hdr2 = ['指令编号','对应目标','调整类型','各场景目标值/权重Δ']
rows2 = []
for iid, goal, pname, vals in DIRECTIVES:
    for s, v in vals.items():
        rows2.append([iid, goal, pname, s, str(v)])
style_sheet(ws2, hdr2, rows2, [10,10,16,16,44],
 '棉朵BloomBaby · 参数调整指令表（双11配置，2025-11-01下达）',
 notes=['口径说明：①I-01 epsilon与new_boost按CFG-07联动同调；②I-05权重倾斜Δ按CFG-03公式归一化；③未列入指令的参数保持现行值。'])
wb.save(os.path.join(ATT, '附件03_业务目标与调整指令.xlsx'))

# ---------- 附件04 SKU分层与库存压力 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分层与库存'
hdr = ['推荐分层','SKU数','曝光占比','GMV占比','库存状态说明']
ldata = [
 ['新品期',4,'3.71%','1.85%','BF-300/TK-200/PT-05/HT-02均正常，上架≤90天'],
 ['成长期',6,'28.59%','66.72%','BB-1000/CS-200为GMV前二大件（29.35%/16.65%超15%阈值）'],
 ['成熟期',9,'52.63%','22.21%','BS-4P高曝光55,000低转化（CVR2.73%）需治理'],
 ['季节性',5,'15.07%','9.21%','BB-Rain/CM-Winter库存=告急（可售<15天）仍获曝光18,000/22,000'],
]
style_sheet(ws, hdr, ldata, [10,8,10,10,72],
 '棉朵BloomBaby · 附件04 SKU分层与库存压力表（2025-10复盘数据）',
 notes=['口径说明：①数据来自2025-10推荐流量复盘；②库存告急=可售天数<15天（2025-10-31快照）；③GMV占比分母=全站GMV$108,470。'])
ws2 = wb.create_sheet('告急与集中SKU')
hdr2 = ['SKU编码','商品名称','分层','库存状态','曝光量','GMV($)','GMV占比','风险类型']
adata = [
 ['BB-1000','轻便婴儿车','成长期','正常','—','31,840','29.35%','GMV过度集中'],
 ['CS-200','提篮式安全座椅','成长期','正常','—','18,070','16.65%','GMV过度集中'],
 ['BB-Rain','婴儿车雨罩','季节性','告急','18,000','1,118','1.03%','库存告急仍获推荐'],
 ['CM-Winter','加厚连体睡衣NB','季节性','告急','22,000','1,695','1.56%','库存告急仍获推荐'],
 ['BS-4P','婴儿床品4件套','成熟期','正常','55,000','1,796','1.66%','高曝光低转化(CVR2.73%)'],
]
style_sheet(ws2, hdr2, adata, [10,20,10,10,10,10,10,26],
 '棉朵BloomBaby · 告急与集中SKU清单',
 notes=['口径说明：①本表为参数调整的事实依据；②stock_days=14将过滤可售<14天SKU，覆盖两告急SKU；③exposure_cap=0.15抑制头部SKU曝光集中。'])
wb.save(os.path.join(ATT, '附件04_SKU分层与库存压力表.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
# Sheet1 参数配置总表
ws = wb.active; ws.title = '参数配置总表'
hdr = ['场景','参数','参数名','现行值','新值','变动幅度','审批标记','对应指令']
data = []
PN = {k: n for k, n, u, r in PARAMS}
chmap = {}
for s in SCEN:
    for iid, goal, pname, vals in DIRECTIVES:
        if pname == '权重倾斜':
            for ss,(bk,delta) in vals.items():
                if ss == s:
                    for k in ['w_click','w_cvr','w_div','w_fresh','w_margin']:
                        chmap[(s,k)] = iid
        elif pname == 'epsilon+new_boost':
            if s in vals:
                chmap[(s,'epsilon')] = iid; chmap[(s,'new_boost')] = iid
        else:
            if s in vals: chmap[(s,pname)] = iid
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
style_sheet(ws, hdr, data, [16,14,20,10,10,11,10,10],
 '棉朵BloomBaby · 《推荐策略参数配置表》· 参数配置总表（2025-11-01基线→双11新版）',
 notes=['口径说明：①变动幅度：权重参数=绝对差值，其他参数=相对变动%；②审批标记按CFG-06：非权重参数相对变动>±20%或权重绝对变动>±0.10须审批；③对应指令=附件03 I-01~I-06。'])
# Sheet2 权重归一化明细
ws2 = wb.create_sheet('权重归一化明细')
hdr2 = ['场景','倾斜参数','Δ','缩放系数','w_click新','w_cvr新','w_div新','w_fresh新','w_margin新','权重和']
data2 = []
for s, wd in weight_detail.items():
    n = wd['new']
    data2.append([s, wd['benefit'], wd['delta'], wd['scale'],
                  n['w_click'], n['w_cvr'], n['w_div'], n['w_fresh'], n['w_margin'],
                  round(sum(n.values()),4)])
style_sheet(ws2, hdr2, data2, [16,10,8,10,10,10,10,10,10,10],
 '棉朵BloomBaby · 权重归一化明细（CFG-03公式）',
 notes=['口径说明：①受益权重+Δ后其余四项按w_i×(1−w_benefit_new)/(1−w_benefit_old)等比缩放；②结果保留4位小数，尾差计入权重最大项；③权重和校验=1.0000。'])
# Sheet3 约束校验
ws3 = wb.create_sheet('约束校验')
hdr3 = ['场景','参数','新值','校验规则','校验结果']
data3 = []
VR = {'recall_size':'[100,1000]','epsilon':'[0.01,0.10]','cat_cap':'[0.20,0.60]','exposure_cap':'[0.05,0.25]',
      'stock_days':'[7,30]','new_boost':'[0,2.0]','w_click':'[0.05,0.60]∩和=1','w_cvr':'[0.05,0.60]∩和=1',
      'w_div':'[0.05,0.60]∩和=1','w_fresh':'[0.05,0.60]∩和=1','w_margin':'[0.05,0.60]∩和=1'}
for s,k,v,ok in validation:
    rule = '权重和=1.0000' if k=='权重和' else VR[k]
    data3.append([s,k,v,rule,ok])
style_sheet(ws3, hdr3, data3, [16,14,10,20,10],
 '棉朵BloomBaby · 约束校验结果（CFG-01/02/07）',
 notes=['口径说明：①CFG-01权重和与单项范围、CFG-02参数范围、CFG-07 epsilon与new_boost联动同调均校验通过；②全部55项参数校验通过、5场景权重和=1.0000。'])
# Sheet4 变更与目标映射
ws4 = wb.create_sheet('变更与目标映射')
hdr4 = ['指令','目标','调整内容','涉及场景','预期影响']
impact = {
 'I-01':'新品扶持：epsilon与new_boost同向上调，预计新品期曝光占比从3.71%向8%目标修复',
 'I-02':'单品曝光上限0.20→0.15：抑制BB-1000/CS-200等头部SKU曝光集中，配合GMV占比≤15%目标',
 'I-03':'库存过滤7→14天：可售<14天SKU（BB-Rain/CM-Winter告急）移出候选池，避免超卖',
 'I-04':'邮件召回召回数200→400：加大高CVR(7.88%)低成本渠道曝光',
 'I-05':'权重倾斜：向转化/多样性/点击倾斜0.05~0.08并归一化，维持CTR≥4%/CVR≥6.5%',
 'I-06':'类目上限微调：按场景流量结构收紧类目集中，防单一类目过度占比',
}
data4 = []
for iid, goal, pname, vals in DIRECTIVES:
    data4.append([iid, goal+' '+dict(GOALS)[iid] if False else goal, pname, '、'.join(vals.keys()), impact[iid]])
style_sheet(ws4, hdr4, data4, [8,10,18,44,80],
 '棉朵BloomBaby · 变更与Q4目标映射',
 notes=['口径说明：①每条指令对应附件03业务目标G-01~G-06；②预期影响为方向性评估，实际效果以双11期间监控数据验证。'])
# Sheet5 口径与依据
ws5 = wb.create_sheet('口径与依据')
hdr5 = ['项目','内容']
wstr = '；'.join('%s click%.4f/cvr%.4f/div%.4f/fresh%.4f/margin%.4f' % (
    s, weight_detail[s]['new']['w_click'], weight_detail[s]['new']['w_cvr'],
    weight_detail[s]['new']['w_div'], weight_detail[s]['new']['w_fresh'], weight_detail[s]['new']['w_margin'])
    for s in SCEN)
notes5 = [
 ['配置基线','附件01现行参数表（2025-11-01，5场景×11参数）'],
 ['调整依据','附件03 Q4目标G-01~G-06+调整指令I-01~I-06；事实依据=附件04分层与库存压力表'],
 ['计算规则','权重倾斜按CFG-03公式（受益+Δ、其余等比缩放、4位小数、尾差入最大项）；审批按CFG-06（非权重>±20%/权重>±0.10）'],
 ['校验结果','55项参数全部通过CFG-01/02范围校验；5场景权重和=1.0000；epsilon与new_boost按CFG-07联动同调'],
 ['审批汇总','需审批参数21项：epsilon×5场景（+100%~+200%）、new_boost×5场景（+30%~+50%）、exposure_cap×5场景（-25%）、stock_days×5场景（+100%）、邮件recall_size（+100%）；权重倾斜与cat_cap共30项为常规调整'],
 ['关键新值','epsilon：首页0.06/PDP0.05/购物车0.03/搜索0.04/邮件0.05；new_boost：1.5/1.4/1.3/1.3/1.3；exposure_cap全场景0.15；stock_days全场景14；邮件recall_size 400'],
 ['权重新值',wstr],
 ['风险提示','epsilon最大变动+200%（购物车0.01→0.03）与stock_days+100%（7→14）变动幅度最大，需重点审批；权重和已校验=1.0000'],
]
style_sheet(ws5, hdr5, notes5, [14,110],
 '棉朵BloomBaby · 口径与依据说明',
 notes=['本表为配置报告口径说明，供审批与复核引用。'])
wb.save(os.path.join(DEL, '推荐策略参数配置表.xlsx'))

# ---------- derived.json ----------
derived = dict(
 baseline={s: dict(SCEN[s]) for s in SCEN},
 new={s: dict(new_params[s]) for s in SCEN},
 weight_detail={s: dict(benefit=wd['benefit'], delta=wd['delta'], scale=wd['scale'],
                        old=wd['old'], new=wd['new']) for s, wd in weight_detail.items()},
 approval=[dict(scene=r[0],param=r[1],old=r[2],new=r[3],mark=r[4]) for r in approval_rows],
 n_need_approval=n_need, n_normal=n_norm, n_same=n_same,
 validation=[dict(scene=v[0],param=v[1],val=v[2],result=v[3]) for v in validation],
)
json.dump(derived, open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
