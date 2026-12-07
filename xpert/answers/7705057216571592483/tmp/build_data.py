#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057216571592483 · 需求预测工作流/识别商品需求异常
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

# ============ 派生数据 ============
ROWS = []
for m in M.SKU_META:
    c = m[0]
    st = M.weekly_stats(c); aw = M.adjusted_weekly(c)
    cleaned, acts = M.clean_series(c)
    ROWS.append(dict(
        sku=c, name=m[1], cat=m[2], cat2=m[3], life=m[4], cost=m[5], price=m[6],
        status=m[7], launch=m[8], idx=M.idx(c),
        sales=M.WEEKLY_SALES[c], rets=M.WEEKLY_RETURNS[c],
        sum12=st['sum12'], mean12=st['mean12'], mean4=st['mean4'],
        sale4=st['sale4'], ret4=st['ret4'], ret_rate4=st['ret_rate4'], ret_rate12=st['ret_rate12'],
        cleaned=cleaned, clean_mean=M.base_weekly_mean(c)[0],
        drift_dev=(aw.get('dev') if 'dev' in aw else None),
        ret_factor=(aw.get('ret_factor') if 'ret_factor' in aw else None),
        ret_flag=(aw.get('ret_flag') if 'ret_flag' in aw else None),
        ret_thr=(M.excess_return_factor(c)[3]),
        weekly_adj=aw['weekly_adj'],
        baseline=M.baseline_forecast(c), adjusted=M.adjusted_forecast(c),
        anomalies=M.detect_anomalies(c), methods=aw['method'],
        stockout=M.STOCKOUT_WEEKS.get(c), missing=M.MISSING_WEEKS.get(c),
        promo=M.PROMO_WEEKS.get(c), spike=M.SPIKE_WEEKS.get(c),
    ))
ANOM_SKUS = [r for r in ROWS if r['anomalies']]
NORMAL_SKUS = [r for r in ROWS if not r['anomalies']]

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
            elif isinstance(v, int) and j > 2: c.number_format = '#,##0'
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(4, 1)

R = {r['sku']: r for r in ROWS}

# ---------- 附件01 SKU主数据与生命周期 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'SKU主数据'
hdr = ['SKU编码', '商品名称', '品类', '二级类目', '生命周期', '状态', '上架日期', '统计周期内周数']
data = []
for r in ROWS:
    wk = 12 if not M.is_new(r['sku']) else 1
    data.append([r['sku'], r['name'], r['cat'], r['cat2'], r['life'], r['status'],
                 r['launch'].isoformat() if r['launch'] else '—', wk])
style_sheet(ws, hdr, data, [12, 22, 9, 10, 9, 9, 12, 13],
 '棉朵BloomBaby · Q4需求预测异常扫描项目 · 附件01 SKU主数据与生命周期（基准日2025-11-01）',
 notes=['口径说明：①统计周期=近12个完整周 W01~W12（2025-08-04~2025-10-26）；②状态取值：正常/清库不补/停采；③上架日期为空表示周期前已在售；④TK-Xmas于2025-10-20上架，统计周期内仅1个完整周。'])
wb.save(os.path.join(ATT, '附件01_SKU主数据与生命周期.xlsx'))

# ---------- 附件02 近12周分周销量与退货明细 ----------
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
 notes=['口径说明：①销量=品牌全渠道周销量（Amazon US/EU、独立站、TikTok Shop、Mercado Libre、天猫国际合计，件）；②退货=当周确认退货件数；③退货率=退货÷销量，当周销量为0时记0；④零销量周须结合附件04事件记录判断是断货、数据缺失还是真实无销。'])
ws2 = wb.create_sheet('周度统计摘要')
hdr2 = ['SKU编码', '商品名称', '12周销量合计(件)', '12周周均(件)', '近4周周均(件)', '近4周销量合计(件)', '近4周退货(件)', '近4周退货率', '12周退货率']
data2 = []
for r in ROWS:
    data2.append([r['sku'], r['name'], r['sum12'], round(r['mean12'], 2), round(r['mean4'], 2),
                  r['sale4'], r['ret4'], round(r['ret_rate4'], 4), round(r['ret_rate12'], 4)])
style_sheet(ws2, hdr2, data2, [12, 22, 15, 13, 13, 15, 13, 12, 12],
 '棉朵BloomBaby · 周度统计摘要（由周度明细汇总，供规则判定引用）',
 notes=['说明：近4周=W09~W12（2025-09-29~10-26）；统计摘要按原始明细直接汇总，未做任何清洗。'])
wb.save(os.path.join(ATT, '附件02_近12周分周销量与退货明细.xlsx'))

# ---------- 附件03 需求异常识别规则与阈值 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '识别规则'
hdr = ['规则编号', '异常类型', '判定条件', '影响方向', '处置建议']
rules = [
 ['AN-001', '数据缺失', '某周销量=0，且附件04无该SKU该周断货/下架记录，且库存快照显示有可售库存', '需求被低估（假零）', '该周从均值分母剔除（周数-1），标记"待数据组核实"'],
 ['AN-002', '断货截断', '附件04存在该SKU断货记录周（含部分断货周）', '需求被低估（截断）', '断货周回填=断货前最近4个非断货周均值（四舍五入取整）'],
 ['AN-003', '一次性尖峰', '单周销量>该SKU原始12周周均×2.0，且附件05有对应外部事件证据', '需求被高估（混入基线）', '剔除该周后按剩余周数重算周均'],
 ['AN-004', '促销扰动', '周次处于附件05促销期内，且当周销量>该SKU非促销周均值×1.15', '需求被高估（促销拉动）', '剔除全部促销周后重算周均'],
 ['AN-005', '趋势漂移', '完成AN-001~004清洗后，清洗后末4周均与清洗后总均偏差绝对值>25%', '方向随漂移符号', '采用清洗后末4周均作为周均需求'],
 ['AN-006', '退货异常', '近4周退货率>max(类目基准退货率×2, 6%)，或任一周退货率>12%', '净需求被高估', '周均×(1-(近4周退货率-类目基准退货率))'],
 ['AN-007', '新品爬坡', '上架日距基准日2025-11-01不足8周（56天）', '基线不可比', '不参与AN-001~006判定，单独标记"新品爬坡"，预测方法见附件05口径'],
]
style_sheet(ws, hdr, rules, [10, 12, 62, 16, 44],
 '棉朵BloomBaby · Q4需求预测异常扫描项目 · 附件03 需求异常识别规则与阈值',
 notes=['判定顺序：先执行AN-007新品判定（新品直接标记跳过其余规则）；再收集AN-001~004各类标记；AN-005/AN-006在AN-001~004清洗后的序列上判定；同一SKU可命中多类异常，识别表按命中类型逐行列示。'])
ws2 = wb.create_sheet('判定参数')
hdr2 = ['参数', '取值', '说明']
params = [
 ['统计周期', 'W01~W12（2025-08-04~10-26，12个完整周）', '基准日2025-11-01前最近12个完整周'],
 ['近4周定义', 'W09~W12（2025-09-29~10-26）', '用于趋势漂移与退货率判定'],
 ['尖峰倍数阈值', '2.0×原始12周周均', 'AN-003'],
 ['促销抬升阈值', '1.15×非促销周均值', 'AN-004'],
 ['趋势漂移阈值', '|末4周均-清洗后总均|/清洗后总均 > 25%', 'AN-005'],
 ['退货异常阈值', '近4周退货率>max(类目基准×2, 6%) 或 单周>12%', 'AN-006'],
 ['新品爬坡周数', '上架<8周（56天）', 'AN-007'],
]
for cat, rate in M.RET_BASE.items():
    params.append([f'类目基准退货率-{cat}', f'{rate*100:.0f}%', 'AN-006分母基准'])
style_sheet(ws2, hdr2, params, [24, 46, 50],
 '棉朵BloomBaby · 异常判定参数表')
wb.save(os.path.join(ATT, '附件03_需求异常识别规则与阈值.xlsx'))

# ---------- 附件04 断货与异常事件记录 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '异常事件记录'
hdr = ['证据编号', 'SKU编码', '影响周次', '周起止', '事件类型', '事件描述', '影响渠道', '数据表现']
events = [
 ['E-01', 'FW-80', 'W08', '2025-09-22~09-28', '数据缺失', 'ERP系统迁移期间该周销量未归集；同期库存快照显示杭州仓+FBA各仓库存充足，非断货', '全渠道', '周销量记为0，实际应约72件'],
 ['E-02', 'BB-1000', 'W10~W12', '2025-10-06~10-26', '断货截断', 'FBA美西10-06起断货（海运延误，补货ETA2025-12-09）；TikTok Shop US合规下架复查至10-27；杭州仓/欧洲仓库存未投放美区', 'Amazon US、TikTok Shop US', '周销量60/30/45件，正常应约268件/周'],
 ['E-03', 'TK-100', 'W12', '2025-10-20~10-26', '一次性尖峰', 'TikTok US达人@mommyhaul 10-21直播带货，单日订单峰值，周销量940件', 'TikTok Shop US', '周销量940件，为清洗后周均约2.7倍'],
 ['E-04', 'FM-02 / BF-250', 'W09~W10', '2025-09-29~10-12', '促销扰动', '秋季会员日两款参加8折促销；促销期结束后销量回落至常态', '独立站、Amazon US', 'FM-02周销量335/348件；BF-250周销量335/348件'],
 ['E-05', 'TK-Xmas', 'W12起', '2025-10-20起', '新品上架', '圣诞主题积木首发上架，首个完整周（W12）销量52件', '全渠道', '上架后第1周'],
 ['E-06', 'BS-300', 'W11~W12', '2025-10-13~10-26', '退货异常', '批次B2409包装标注错误引发集中退货，客服工单归因确认；W11退货55件、W12退货62件', '全渠道', '近4周退货率9.7%，单周退货率最高15.9%'],
 ['E-07', 'SW-01 / CM-Winter / BB-Rain', 'W09~W12', '2025-09-29~10-26', '季节性背景', '防惊跳睡袋与加厚睡衣进入冬季爬坡期；婴儿车雨罩入冬淡季且供应商停采，自然回落', '全渠道', '末4周周均较12周均+26.5%/-31.9%/+29.6%'],
 ['E-08', '全部SKU', '—', '—', '口径说明', '销量为品牌全渠道周销量合计；退货为当周确认退货件数；异常判定以本表记录为准', '—', '—'],
]
style_sheet(ws, hdr, events, [10, 20, 12, 20, 12, 70, 24, 30],
 '棉朵BloomBaby · 附件04 断货与异常事件记录（证据编号E-01~E-08）',
 notes=['说明：事件记录为异常判定的权威依据；AN-002断货截断、AN-003尖峰、AN-004促销、AN-007新品均须引用本表证据编号。'])
wb.save(os.path.join(ATT, '附件04_断货与异常事件记录.xlsx'))

# ---------- 附件05 活动与外部事件日历 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '事件日历'
hdr = ['日期/周期', '事件', '影响SKU/品类', '对需求的影响说明']
events = [
 ['2025-08-04~10-26', '统计周期（近12周）', '全SKU', '异常识别的数据窗口'],
 ['2025-09-29~10-12', '秋季会员日促销（8折）', 'FM-02、BF-250', '促销期销量抬升，结束后回落；属一次性拉动非自然需求'],
 ['2025-10-06', 'BB-1000 FBA美西断货起', 'BB-1000', '海运延误致美区断货，TikTok US同步下架；补货ETA 2025-12-09'],
 ['2025-10-21', 'TK-100达人直播爆单', 'TK-100', '@mommyhaul直播带货单日峰值，周销量940件'],
 ['2025-10-20', 'TK-Xmas上架', 'TK-Xmas', '圣诞积木首发，Q4为唯一销售窗口'],
 ['2025-11-08~11-21', '双11现货售卖', '全场', '大促峰值（预测窗口内）'],
 ['2025-11-28~12-02', '黑五（Amazon US/EU）', '全场', '北美大促第二高峰'],
 ['2025-12-15~12-25', '圣诞季', '玩具/床品/服饰/出行', '圣诞礼赠与新生儿季，玩具类爆发'],
 ['2026-01-10~02-17', '年货节', '消耗品/家居/喂养', '囤货刚需'],
 ['2026-02~03', '开学季', '喂养/家居', '辅食机/学饮杯/床围护栏备货期'],
 ['常年', '季节性背景', '纸尿裤/湿巾夏季峰值Q4回落；睡袋/冬装冬季爬坡；雨具入冬淡季', '已体现在周销量序列中，供趋势漂移判定参照'],
]
style_sheet(ws, hdr, events, [20, 30, 26, 52],
 '棉朵BloomBaby · Q4需求预测异常扫描项目 · 附件05 活动与外部事件日历',
 notes=['说明：事件日历为异常归因的背景证据；促销期、断货期、尖峰事件与附件04记录相互印证。'])
wb.save(os.path.join(ATT, '附件05_活动与外部事件日历.xlsx'))

# ---------- deliverable ----------
# 异常识别总表：每个 SKU-异常类型一行
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '异常识别总表'
hdr = ['SKU编码', '商品名称', '品类', '异常类型', '影响周次', '证据编号', '影响方向', '量化影响', '识别规则', '处置建议']
IMPACT = {
 ('BB-1000','断货截断'): ('需求被低估', '断货3周（W10~W12）实际周均45件，回填周均268件，周销量低估约83%；12周原始均值208.8件 vs 清洗后264.5件', 'AN-002', '断货周回填=断货前最近4个非断货周均值268件'),
 ('FW-80','数据缺失'): ('需求被低估', 'W08记0应约72件；剔除后周均72.5件 vs 含0的66.5件，12周均值低估约8.3%', 'AN-001', '该周从均值分母剔除，标记待数据组核实'),
 ('BF-250','促销扰动'): ('需求被高估', '促销2周（W09~W10）周均341.5件 vs 非促销周均257.3件，拉动约+32.7%；不剔除则基线高估', 'AN-004', '剔除促销周W09~W10后重算周均'),
 ('FM-02','促销扰动'): ('需求被高估', '促销2周周均341.5件 vs 非促销周均201.0件，拉动约+69.9%；不剔除则基线高估', 'AN-004', '剔除促销周W09~W10后重算周均'),
 ('BS-300','退货异常'): ('净需求被高估', '近4周退货率9.7% vs 类目基准4.0%，超额5.7个百分点；W12单周退货率15.9%>12%', 'AN-006', '周均×(1-(9.7%-4.0%))=×0.943'),
 ('TK-100','一次性尖峰'): ('需求被高估', 'W12销量940件≈清洗后周均345.1件的2.7倍；不剔除则12周均虚高14.4%', 'AN-003', '剔除W12后按11周重算周均'),
 ('SW-01','趋势漂移'): ('需求被低估', '清洗后末4周均447.5件 vs 清洗后总均353.8件，偏差+26.5%>25%', 'AN-005', '采用末4周均447.5件'),
 ('CM-Winter','趋势漂移'): ('需求被低估', '清洗后末4周均422.5件 vs 清洗后总均325.9件，偏差+29.6%>25%', 'AN-005', '采用末4周均422.5件'),
 ('BB-Rain','趋势漂移'): ('需求被高估', '清洗后末4周均101.3件 vs 清洗后总均148.8件，偏差-31.9%，绝对值>25%', 'AN-005', '采用末4周均101.3件'),
 ('TK-Xmas','新品爬坡'): ('基线不可比', '2025-10-20上架，距基准日12天<8周；首周52件，常规12周统计不适用', 'AN-007', '单独标记，预测按爬坡法（首周×平台期系数2.35）'),
}
direction = {k: v[0] for k, v in IMPACT.items()}
data = []
for r in ANOM_SKUS:
    for a in r['anomalies']:
        wk = ''
        if a == '断货截断': wk = 'W10~W12'
        elif a == '数据缺失': wk = 'W08'
        elif a == '一次性尖峰': wk = 'W12'
        elif a == '促销扰动': wk = 'W09~W10'
        elif a == '趋势漂移': wk = 'W09~W12'
        elif a == '退货异常': wk = 'W09~W12'
        elif a == '新品爬坡': wk = 'W12起'
        ev = {'断货截断':'E-02','数据缺失':'E-01','一次性尖峰':'E-03','促销扰动':'E-04','新品爬坡':'E-05','退货异常':'E-06','趋势漂移':'E-07'}[a]
        imp = IMPACT[(r['sku'], a)]
        data.append([r['sku'], r['name'], r['cat'], a, wk, ev, imp[0], imp[1], imp[2], imp[3]])
style_sheet(ws, hdr, data, [11, 20, 9, 12, 10, 9, 13, 60, 10, 44],
 '棉朵BloomBaby · 商品需求异常识别表（识别基准日2025-11-01）',
 notes=['说明：①同一SKU可命中多类异常，本表按SKU×异常类型逐行列示；②量化影响均可由附件02周度明细与附件03规则复算；③处置建议为识别结论，具体调整计算见预测调整环节。'])
ws2 = wb.create_sheet('全SKU核查结论')
hdr2 = ['SKU编码', '商品名称', '品类', '命中异常类型', '异常SKU数判定', '核查结论']
data2 = []
for r in ROWS:
    an = '、'.join(r['anomalies']) if r['anomalies'] else '无'
    data2.append([r['sku'], r['name'], r['cat'], an, len(r['anomalies']),
                  f"命中{len(r['anomalies'])}类异常" if r['anomalies'] else '未见异常，纳入常规预测'])
style_sheet(ws2, hdr2, data2, [11, 20, 9, 24, 13, 30],
 '棉朵BloomBaby · 全SKU异常核查结论（27个SKU全覆盖）')
ws3 = wb.create_sheet('异常汇总')
hdr3 = ['异常类型', '规则编号', '命中SKU数', 'SKU清单', '总体影响方向']
data3 = []
type_map = {'断货截断':'AN-002','数据缺失':'AN-001','一次性尖峰':'AN-003','促销扰动':'AN-004','趋势漂移':'AN-005','退货异常':'AN-006','新品爬坡':'AN-007'}
dir_map = {'断货截断':'低估','数据缺失':'低估','一次性尖峰':'高估','促销扰动':'高估','退货异常':'高估(净需求)','趋势漂移':'双向','新品爬坡':'基线不可比'}
for t, rule in type_map.items():
    skus = [r['sku'] for r in ANOM_SKUS if t in r['anomalies']]
    if skus:
        data3.append([t, rule, len(skus), '、'.join(skus), dir_map[t]])
data3.append(['合计', '—', len(ANOM_SKUS), f"{len(ANOM_SKUS)}个SKU命中异常（另{len(NORMAL_SKUS)}个未见异常）", '—'])
style_sheet(ws3, hdr3, data3, [12, 10, 11, 60, 18],
 '棉朵BloomBaby · 异常汇总（按类型）')
wb.save(os.path.join(DEL, '商品需求异常识别表.xlsx'))

# ---------- derived.json ----------
json.dump(dict(rows=ROWS,
               anom_skus=[r['sku'] for r in ANOM_SKUS],
               normal_skus=[r['sku'] for r in NORMAL_SKUS],
               summary=dict(total=len(ROWS), anom=len(ANOM_SKUS), normal=len(NORMAL_SKUS))),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('attachments:', len(os.listdir(ATT)), 'deliverable written')
for r in ANOM_SKUS:
    print(r['sku'], r['anomalies'], 'baseline', r['baseline'], '-> adjusted', r['adjusted'])
