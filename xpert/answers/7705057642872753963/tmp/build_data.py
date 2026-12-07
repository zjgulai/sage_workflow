#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057642872753963 · 需求预测工作流/调整商品需求预测
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由 wave04_master 引擎实际计算，保证可复算。
"""
import json, os, sys
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ROOT = os.path.abspath(os.path.join(BASE, '..', '..'))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'wave04'))
import wave04_master as M

ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

ROWS = []
for m in M.SKU_META:
    c = m[0]
    st = M.weekly_stats(c); aw = M.adjusted_weekly(c); cleaned, acts = M.clean_series(c)
    ROWS.append(dict(
        sku=c, name=m[1], cat=m[2], cat2=m[3], life=m[4], cost=m[5], price=m[6],
        status=m[7], launch=m[8], idx=M.idx(c), is_new=M.is_new(c),
        sales=M.WEEKLY_SALES[c], rets=M.WEEKLY_RETURNS[c],
        mean12=st['mean12'], mean4=st['mean4'], ret_rate4=st['ret_rate4'],
        cleaned=cleaned, clean_mean=M.base_weekly_mean(c)[0] if not M.is_new(c) else None,
        clean_n=len(cleaned) if not M.is_new(c) else None,
        drift_dev=(aw.get('dev') if 'dev' in aw else None),
        ret_factor=(aw.get('ret_factor') if 'ret_factor' in aw else None),
        ret_flag=(aw.get('ret_flag') if 'ret_flag' in aw else None),
        ret_thr=(M.excess_return_factor(c)[3] if not M.is_new(c) else None),
        raw_weekly=M.baseline_weekly_raw(c),
        weekly_adj=aw['weekly_adj'], methods=aw['method'],
        baseline=M.baseline_forecast(c), adjusted=M.adjusted_forecast(c),
        anomalies=M.detect_anomalies(c),
        stockout=M.STOCKOUT_WEEKS.get(c), missing=M.MISSING_WEEKS.get(c),
        promo=M.PROMO_WEEKS.get(c), spike=M.SPIKE_WEEKS.get(c),
    ))
R = {r['sku']: r for r in ROWS}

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
            elif isinstance(v, int) and j > 2: c.number_format = '#,##0'
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(4, 1)

# ---------- 附件01 SKU主数据 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'SKU主数据'
hdr = ['SKU编码', '商品名称', '品类', '二级类目', '生命周期', '状态', '上架日期', 'Q4季节指数']
data = [[r['sku'], r['name'], r['cat'], r['cat2'], r['life'], r['status'],
         r['launch'].isoformat() if r['launch'] else '—', r['idx']] for r in ROWS]
style_sheet(ws, hdr, data, [12, 22, 9, 10, 9, 9, 12, 12],
 '棉朵BloomBaby · Q4需求预测调整项目 · 附件01 SKU主数据（基准日2025-11-01）',
 notes=['口径说明：①Q4季节指数=该SKU的Q4预测 uplift 系数，品类默认值见附件03，SKU级覆盖见"季节指数表"；②状态取值：正常/清库不补/停采；③停采与清库SKU仍纳入需求预测（用于去化测算），但不生成补货建议。'])
wb.save(os.path.join(ATT, '附件01_SKU主数据.xlsx'))

# ---------- 附件02 近12周分周销量与退货明细（与任务B同构） ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '周度销量与退货明细'
hdr = ['SKU编码', '商品名称', '周次', '周起始日期', '周截止日期', '销量(件)', '退货(件)', '退货率']
data = []
for r in ROWS:
    for i in range(12):
        s = r['sales'][i] if i < len(r['sales']) else 0
        rt = r['rets'][i] if i < len(r['rets']) else 0
        data.append([r['sku'], r['name'], f'W{i+1:02d}', M.WEEK_STARTS[i].isoformat(),
                     M.WEEK_ENDS[i].isoformat(), s, rt, round(rt / s, 4) if s else 0])
style_sheet(ws, hdr, data, [12, 22, 7, 12, 12, 10, 10, 9],
 '棉朵BloomBaby · 附件02 近12周分周销量与退货明细（W01=2025-08-04 ~ W12=2025-10-26）',
 notes=['口径说明：①销量=品牌全渠道周销量合计（件）；②退货=当周确认退货件数；③退货率=退货÷销量；④零销量周须结合附件04异常识别结果与附件05事件背景判断归因。'])
ws2 = wb.create_sheet('周度统计摘要')
hdr2 = ['SKU编码', '商品名称', '12周销量合计(件)', '12周周均(件)', '近4周周均(件)', '近4周销量合计(件)', '近4周退货(件)', '近4周退货率', '12周退货率']
data2 = [[r['sku'], r['name'], r['sum12'] if 'sum12' in r else sum(r['sales']),
          round(r['mean12'], 2), round(r['mean4'], 2),
          sum(r['sales'][8:12]), sum(r['rets'][8:12]), round(r['ret_rate4'], 4),
          round(sum(r['rets'])/sum(r['sales']), 4) if sum(r['sales']) else 0] for r in ROWS]
style_sheet(ws2, hdr2, data2, [12, 22, 15, 13, 13, 15, 13, 12, 12],
 '棉朵BloomBaby · 周度统计摘要（原始口径，未清洗）')
wb.save(os.path.join(ATT, '附件02_近12周分周销量与退货明细.xlsx'))

# ---------- 附件03 Q4预测基线与季节指数 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Q4预测基线'
hdr = ['SKU编码', '商品名称', '品类', '原始周均(件/周)', '季节指数', 'Q4预测周期(周)', '基线Q4预测(件)', '基线口径说明']
data = []
for r in ROWS:
    if r['is_new']:
        note = '新品：首个完整周销量×13×指数（朴素基线）'
        raw_show = r['raw_weekly']
    else:
        note = '原始近12周周均×13×指数（未清洗）'
        raw_show = round(r['raw_weekly'], 2)
    data.append([r['sku'], r['name'], r['cat'], raw_show, r['idx'], M.HORIZON_WEEKS, r['baseline'], note])
style_sheet(ws, hdr, data, [12, 22, 9, 14, 10, 13, 14, 40],
 '棉朵BloomBaby · Q4需求预测调整项目 · 附件03 Q4预测基线与季节指数（基准日2025-11-01）',
 notes=['口径说明：①Q4预测周期=未来13周（2025-11-03~2026-02-01）；②基线Q4预测=原始周均×13×季节指数，新品SKU=首个完整周销量×13×季节指数；③基线为统计模型原始输出，未做异常清洗与人工调整；④季节指数品类默认值与SKU覆盖见同工作簿"季节指数表"。'])
ws2 = wb.create_sheet('季节指数表')
hdr2 = ['适用范围', '品类/SKU', '季节指数', '说明']
data2 = []
for cat, v in M.SEASONAL_INDEX.items():
    data2.append(['品类默认', cat, v, 'Q4预测 uplift 系数（相对周均销量）'])
data2.append(['SKU覆盖', 'SW-01 防惊跳睡袋', 1.80, '家居品类但冬季高峰单品，覆盖品类默认1.30'])
style_sheet(ws2, hdr2, data2, [12, 30, 10, 56],
 '棉朵BloomBaby · Q4季节指数表')
wb.save(os.path.join(ATT, '附件03_Q4预测基线与季节指数.xlsx'))

# ---------- 附件04 商品需求异常识别结果 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '异常识别结果'
hdr = ['SKU编码', '商品名称', '品类', '异常类型', '影响周次', '证据编号', '识别规则', '处置方向']
EV = {'断货截断': 'E-02', '数据缺失': 'E-01', '一次性尖峰': 'E-03', '促销扰动': 'E-04',
      '新品爬坡': 'E-05', '退货异常': 'E-06', '趋势漂移': 'E-07'}
RULE = {'断货截断': 'AN-002', '数据缺失': 'AN-001', '一次性尖峰': 'AN-003', '促销扰动': 'AN-004',
        '新品爬坡': 'AN-007', '退货异常': 'AN-006', '趋势漂移': 'AN-005'}
WK = {'断货截断': 'W10~W12', '数据缺失': 'W08', '一次性尖峰': 'W12', '促销扰动': 'W09~W10',
      '新品爬坡': 'W12起', '退货异常': 'W09~W12', '趋势漂移': 'W09~W12'}
DIR = {'断货截断': '回填后上修', '数据缺失': '剔除缺失周后上修', '一次性尖峰': '剔除尖峰周后下修',
       '促销扰动': '剔除促销周后下修', '新品爬坡': '爬坡平台期系数法重估', '退货异常': '超额退货率下修',
       '趋势漂移': '采用清洗后末4周均'}
data = []
for r in ROWS:
    if r['anomalies']:
        for a in r['anomalies']:
            data.append([r['sku'], r['name'], r['cat'], a, WK[a], EV[a], RULE[a], DIR[a]])
style_sheet(ws, hdr, data, [11, 20, 9, 12, 10, 9, 10, 26],
 '棉朵BloomBaby · 附件04 商品需求异常识别结果（异常扫描项目输出，10个SKU×异常）',
 notes=['说明：本表为上游异常扫描交付物，本次预测调整须按附件05方法对每条异常执行对应处置；未列入本表的17个SKU按"无调整"处理。'])
wb.save(os.path.join(ATT, '附件04_商品需求异常识别结果.xlsx'))

# ---------- 附件05 需求调整方法与参数 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '调整方法'
hdr = ['规则编号', '步骤', '方法内容', '适用']
rules = [
 ['ADJ-01', '适用范围', '除新品外全部SKU执行ADJ-02~ADJ-07清洗流程；新品SKU（上架<8周）直接执行ADJ-08爬坡法', '全部SKU'],
 ['ADJ-02', '断货周回填', '断货周销量=断货前最近4个非断货周均值（四舍五入取整）；不足4周用全部前序非断货周；断货周以附件04记录为准', 'BB-1000'],
 ['ADJ-03', '数据缺失周剔除', '数据缺失周从销量序列剔除，有效周数分母相应减少（12周→11周）', 'FW-80'],
 ['ADJ-04', '尖峰/促销周剔除', '一次性尖峰周与促销期周从销量序列剔除，按剩余有效周数重算周均', 'TK-100、FM-02、BF-250'],
 ['ADJ-05', '清洗后基准周均', '清洗后销量合计÷清洗后有效周数=清洗后基准周均', '全部非常规SKU'],
 ['ADJ-06', '趋势漂移修正', '清洗后末4周均与清洗后总均偏差绝对值>25%→调整后周均=清洗后末4周均；否则=清洗后基准周均', 'SW-01、CM-Winter、BB-Rain等'],
 ['ADJ-07', '退货异常修正', '近4周退货率>max(类目基准退货率×2,6%)→调整后周均×(1-(近4周退货率-类目基准退货率))', 'BS-300'],
 ['ADJ-08', '新品爬坡法', '调整后周均=首个完整周销量×爬坡平台期系数2.35（上架后第8周及以后）', 'TK-Xmas'],
 ['ADJ-09', 'Q4预测换算', '调整后Q4预测=调整后周均×13×季节指数（SKU覆盖优先）；基线Q4预测=原始周均×13×季节指数（见附件03）', '全部SKU'],
 ['ADJ-10', '交付要求', '输出《Q4商品需求预测调整表》：逐SKU列示原始周均/清洗后周均/调整后周均/调整方法/基线与调整后Q4预测/变化率/依据', '全部SKU'],
]
style_sheet(ws, hdr, rules, [10, 18, 80, 24],
 '棉朵BloomBaby · Q4需求预测调整项目 · 附件05 需求调整方法与参数',
 notes=['执行顺序：ADJ-02~04先清洗序列→ADJ-05得基准周均→ADJ-06漂移判定→ADJ-07退货修正→ADJ-09换算预测；新品跳过至ADJ-08。'])
ws2 = wb.create_sheet('调整参数')
hdr2 = ['参数', '取值', '说明']
params = [
 ['Q4预测周期', '13周（2025-11-03~2026-02-01）', 'ADJ-09'],
 ['断货回填周数', '断货前最近4个非断货周', 'ADJ-02'],
 ['趋势漂移阈值', '|末4周均-清洗后总均|/清洗后总均 > 25%', 'ADJ-06'],
 ['退货异常阈值', '近4周退货率>max(类目基准×2,6%)', 'ADJ-07'],
 ['爬坡平台期系数', '2.35（上架后第8周及以后）', 'ADJ-08'],
 ['爬坡系数表(参考)', '第1周1.00/第2周1.35/第3周1.65/第4周1.90/第5周2.10/第6周2.20/第7周2.30/第8周+2.35', 'ADJ-08'],
]
for cat, rate in M.RET_BASE.items():
    params.append([f'类目基准退货率-{cat}', f'{rate*100:.0f}%', 'ADJ-07'])
style_sheet(ws2, hdr2, params, [26, 60, 30],
 '棉朵BloomBaby · 调整参数表')
wb.save(os.path.join(ATT, '附件05_需求调整方法与参数.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '预测调整总表'
hdr = ['SKU编码', '商品名称', '品类', '状态', '原始周均(件)', '清洗后周均(件)', '调整后周均(件)', '调整方法', '基线Q4预测(件)', '调整后Q4预测(件)', '变化量(件)', '变化率', '调整依据']
data = []
for r in ROWS:
    ch = r['adjusted'] - r['baseline']
    pct = ch / r['baseline'] * 100 if r['baseline'] else 0
    if r['is_new']:
        raw_show, clean_show = r['raw_weekly'], '—'
        method = '新品爬坡(ADJ-08)'
        basis = '首周52件×2.35=122.2件/周；E-05'
    else:
        raw_show = round(r['raw_weekly'], 2)
        clean_show = round(r['clean_mean'], 2)
        method = '、'.join(r['methods']) if r['methods'] != ['无调整'] else '无调整'
        basis = '—'
        if r['anomalies']:
            basis = '；'.join(f"{a}({ {'断货截断':'E-02','数据缺失':'E-01','一次性尖峰':'E-03','促销扰动':'E-04','新品爬坡':'E-05','退货异常':'E-06','趋势漂移':'E-07'}[a] })" for a in r['anomalies'])
            if r['ret_flag']: basis += f"；退货率{r['ret_rate4']*100:.1f}%vs基准{M.RET_BASE[r['cat']]*100:.0f}%"
            if r['drift_dev'] is not None and abs(r['drift_dev']) > 0.25:
                basis += f"；末4周偏差{r['drift_dev']*100:+.1f}%"
    data.append([r['sku'], r['name'], r['cat'], r['status'], raw_show, clean_show,
                 round(r['weekly_adj'], 2), method, r['baseline'], r['adjusted'],
                 ch, f'{pct:+.1f}%', basis])
style_sheet(ws, hdr, data, [11, 20, 9, 9, 12, 13, 13, 30, 14, 14, 11, 9, 50],
 '棉朵BloomBaby · Q4商品需求预测调整表（基准日2025-11-01；周期=未来13周）',
 notes=['口径：基线Q4预测=原始周均×13×季节指数（附件03）；调整后Q4预测=调整后周均×13×季节指数（ADJ-09）；调整方法按ADJ-01~10执行；停采/清库SKU预测仅供去化测算。'])
ws2 = wb.create_sheet('调整汇总')
tot_b = sum(r['baseline'] for r in ROWS); tot_a = sum(r['adjusted'] for r in ROWS)
up = [r for r in ROWS if r['adjusted'] > r['baseline']]
dn = [r for r in ROWS if r['adjusted'] < r['baseline']]
eq = [r for r in ROWS if r['adjusted'] == r['baseline']]
anom = [r for r in ROWS if r['anomalies']]
hdr2 = ['项目', '数值', '说明']
data2 = [
 ['SKU总数', len(ROWS), '附件01全量在售SKU'],
 ['执行调整SKU数', len(anom), '命中异常识别结果的SKU（附件04）'],
 ['无调整SKU数', len(eq), '未见异常，维持基线'],
 ['预测上调SKU数', len(up), '调整后>基线'],
 ['预测下调SKU数', len(dn), '调整后<基线'],
 ['基线Q4预测合计(件)', tot_b, '原始周均×13×季节指数'],
 ['调整后Q4预测合计(件)', tot_a, '调整后周均×13×季节指数'],
 ['预测净变化(件)', tot_a - tot_b, f"{(tot_a-tot_b)/tot_b*100:+.1f}%"],
 ['上调SKU清单', '、'.join(r['sku'] for r in up), '—'],
 ['下调SKU清单', '、'.join(r['sku'] for r in dn), '—'],
]
style_sheet(ws2, hdr2, data2, [26, 60, 40],
 '棉朵BloomBaby · 调整汇总')
wb.save(os.path.join(DEL, 'Q4商品需求预测调整表.xlsx'))

json.dump(dict(rows=ROWS,
               summary=dict(total=len(ROWS), adjusted_skus=[r['sku'] for r in anom],
                            unchanged=len(eq), up=len(up), dn=len(dn),
                            tot_base=tot_b, tot_adj=tot_a)),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('done. totals:', tot_b, '->', tot_a)
