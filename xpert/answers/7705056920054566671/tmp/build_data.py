#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056920054566671 · 直播场控运营工作流/监控直播在线流量
生成 attachments(4份xlsx) + deliverables + tmp/derived.json
8场×10min采样在线曲线 + 场次目标分档判定（LT-001~008）。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave37_common as W
from openpyxl import Workbook

BASE = '/Users/pray/project/xpert/answers/7705056920054566671'
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)
REPORT_DATE = '2025-11-15'

# ============ LT-001 目标表 ============
TARGET = {
 'TT-US-LATE': dict(uv=15000, avg=2500, peak=4000, name='TikTok Shop US晚场'),
 'TT-US-NOON': dict(uv=5000,  avg=900,  peak=1400, name='TikTok Shop US午场'),
 'TT-UK-LATE': dict(uv=9000,  avg=1600, peak=2600, name='TikTok Shop UK晚场'),
}
def sess_type(sid):
    s = W.SESS_MAP[sid]
    sh, sm = map(int, s[6].split(':'))
    if s[3] == 'TT-UK':
        return 'TT-UK-LATE'
    return 'TT-US-NOON' if (sh * 60 + sm) < 15 * 60 else 'TT-US-LATE'

def sess_peak_pos(sid, tr):
    s = W.SESS_MAP[sid]
    sh, sm = map(int, s[6].split(':')); eh, em = map(int, s[7].split(':'))
    dur = eh * 60 + em - sh * 60 - sm
    ph, pm = map(int, tr['peak_time'].split(':'))
    return round((ph * 60 + pm - sh * 60 - sm) / dur * 100, 1)

# ============ 中断事件检测（LT-004） ============
def interruptions(sid):
    """相邻采样点跌幅≥40%且持续≥2个采样点→中断事件。"""
    curve = W.online_curve(sid)
    vals = [v for _, v in curve]
    out = []
    i = 1
    while i < len(vals):
        if vals[i - 1] > 0 and (vals[i - 1] - vals[i]) / vals[i - 1] >= 0.40:
            # 向后数持续低位采样点（低于前值60%）
            j = i; cnt = 0
            while j < len(vals) and vals[j] < vals[i - 1] * 0.6:
                cnt += 1; j += 1
            if cnt >= 2:
                out.append(dict(start=curve[i - 1][0], end=curve[j - 1][0],
                                before=vals[i - 1], low=vals[i], n=cnt))
            i = j
        else:
            i += 1
    return out

# ============ 场次判定 ============
SM = W.session_metrics()
sess_rows = []
for sid, s in W.SESS_MAP.items():
    tr = W.traffic_stats(sid); v = SM[sid]; st = sess_type(sid); t = TARGET[st]
    uv, avg, peak = v['uv'], v['avg_online'], v['peak_online']
    r_uv, r_avg, r_peak = uv / t['uv'] * 100, avg / t['avg'] * 100, peak / t['peak'] * 100
    def lvl(r): return '红色预警' if r < 80 else ('黄色预警' if r < 100 else '达标')
    overall = max([lvl(r_uv), lvl(r_avg), lvl(r_peak)], key=lambda x: {'达标': 0, '黄色预警': 1, '红色预警': 2}[x])
    pos = sess_peak_pos(sid, tr)
    ratio_uv_avg = round(uv / avg, 2)
    tail_ratio = round(tr['tail_avg'] / peak * 100, 1)
    inter = interruptions(sid)
    sess_rows.append(dict(sid=sid, s=s, st=st, t=t, uv=uv, avg=avg, peak=peak,
                          peak_time=tr['peak_time'], tail_avg=tr['tail_avg'],
                          r_uv=round(r_uv, 1), r_avg=round(r_avg, 1), r_peak=round(r_peak, 1),
                          lvl_uv=lvl(r_uv), lvl_avg=lvl(r_avg), lvl_peak=lvl(r_peak),
                          overall=overall, pos=pos, ratio=ratio_uv_avg,
                          tail_ratio=tail_ratio, interruptions=inter,
                          dur=round((int(s[7][:2]) * 60 + int(s[7][3:]) - int(s[6][:2]) * 60 - int(s[6][3:])) / 60, 1)))

# ---------- 附件01 场次流量汇总 ----------
wb = Workbook(); ws = wb.active; ws.title = '场次流量汇总'
hdr = ['场次编号', '日期', '平台', '币种', '开播-下播', '时长(h)', '场次类型', '主题',
       '观看人次(UV)', '平均在线', '峰值在线', '峰值时点', '下播前30min均值',
       'UV/平均在线', '峰值/平均在线', '峰值位置(%)', '末30min/峰值(%)']
rows = []
for r in sess_rows:
    s = r['s']
    rows.append([r['sid'], s[1], W.PLATFORM_NAME[s[3]], s[4], f"{s[6]}-{s[7]}", r['dur'],
                 r['st'], s[8], r['uv'], r['avg'], r['peak'], r['peak_time'], r['tail_avg'],
                 r['ratio'], round(r['peak'] / r['avg'], 2), r['pos'], r['tail_ratio']])
W.style_sheet(ws, hdr, rows, [21, 11, 14, 6, 13, 8, 12, 22, 11, 9, 9, 9, 13, 11, 12, 11, 12],
    '棉朵BloomBaby · 直播场控运营工作流 · 附件01 双11第一周场次流量汇总（2025-11-08~11-14）',
    notes=['口径说明：①观看人次=累计进房UV（平台口径，非去重）；②平均在线=10分钟采样均值（与附件02逐时曲线一致）；③峰值在线=10分钟采样最大值及其时点；④峰值位置=峰值时点距开播时长占比；⑤UV/平均在线=流量结构指标（≤7.0高粘性）；⑥末30min/峰值=下播前30分钟均值÷峰值在线（收播流失指标）；⑦场次类型：TT-US-LATE=19:00后开播晚场、TT-US-NOON=12:00-15:00开播午场、TT-UK-LATE=TikTok Shop UK晚场。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件01_双11第一周场次流量汇总.xlsx'))

# ---------- 附件02 在线曲线明细 ----------
wb = Workbook(); ws = wb.active; ws.title = '在线曲线'
hdr = ['场次编号', '日期', '平台', '时间点', '在线人数', '环比上点(%)']
rows = []
for r in sess_rows:
    curve = W.online_curve(r['sid']); prev = None
    for t, v in curve:
        chg = '' if prev is None else round((v - prev) / prev * 100, 1)
        rows.append([r['sid'], r['s'][1], W.PLATFORM_NAME[r['s'][3]], t, v, chg])
        prev = v
W.style_sheet(ws, hdr, rows, [21, 11, 14, 9, 10, 12],
    '棉朵BloomBaby · 直播场控运营工作流 · 附件02 直播在线人数10分钟采样曲线（8场共%d个采样点）' % len(rows),
    notes=['口径说明：①采样间隔10分钟，时间点为该分钟在线并发人数；②环比上点=(当点-上点)÷上点×100%，首点留空；③S2场21:20-21:30出现断播下跌（联动异常事件EV-01/EV-02）；④S5场19:40峰值2,024后19:50-20:10跌至1,281（较峰值-36.7%，相邻采样点最大跌幅29%<40%不构成LT-004中断，为弹幕攻击事件EV-03观测佐证）。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件02_直播在线曲线明细.xlsx'))

# ---------- 附件03 规则 ----------
wb = Workbook(); ws = wb.active; ws.title = '流量目标与预警'
hdr = ['规则编号', '规则名称', '判定口径']
rules = [
 ['LT-001', '场次分级与目标', 'TT-US-LATE（19:00后开播且时长≥2.5h）：观看人次≥15,000、平均在线≥2,500、峰值在线≥4,000；TT-US-NOON（12:00-15:00开播）：≥5,000、≥900、≥1,400；TT-UK-LATE（TikTok Shop UK晚场）：≥9,000、≥1,600、≥2,600'],
 ['LT-002', '达成率与预警档', '单项达成率=实际值÷目标×100%；≥100%达标、80%~<100%黄色预警、<80%红色预警；场次综合预警=该场UV/平均在线/峰值三项中的最高档'],
 ['LT-003', '峰值时点', '峰值在线应出现在开播后30%~80%时长区间；早于30%或晚于80%记"峰值时点异常"（排品/节奏问题，转排品复盘）'],
 ['LT-004', '流量中断事件', '相邻采样点在线跌幅≥40%且持续低位≥2个采样点（20min）→判定流量中断事件，转异常事件登记流程（联动断播/封禁/推流故障）；单点大幅波动但低位持续<2点不判中断'],
 ['LT-005', '流量结构', 'UV÷平均在线≤7.0=高粘性正常；7.0~9.0=关注；>9.0=粘性不足预警（流量质量问题，转投放复盘）'],
 ['LT-006', '收播流失', '下播前30min均值÷峰值在线<35%→收播流失异常（疑硬下播/商品讲完提前离场）；≥35%正常'],
 ['LT-007', '数据口径', '平均在线=10min采样均值（与平台报表一致，容差±2%）；峰值在线=采样最大值；观看人次=累计进房UV；环比=相邻采样点变化率'],
 ['LT-008', '输出要求', '输出《双11第一周直播在线流量监控报告》：①场次流量达成表（8场×三指标达成率+综合预警档）；②预警与事件清单（预警场次+中断事件+形态备注）；③处置建议'],
]
W.style_sheet(ws, hdr, rules, [10, 18, 100],
    '棉朵BloomBaby · 直播场控运营工作流 · 附件03 直播在线流量目标与预警规则（LT-2025-11版）',
    notes=['说明：LT-001~008为本报告唯一判定依据；场次类型判定见附件01"场次类型"列；目标值为双11第一周品牌自播考核线。'],
    freeze=4)
ws2 = wb.create_sheet('场次类型目标')
hdr2 = ['场次类型', '适用场次', '观看人次目标', '平均在线目标', '峰值在线目标', '说明']
rows2 = [
 ['TT-US-LATE', 'S1/S2/S4/S6/S8（19:00后开播晚场）', 15000, 2500, 4000, '品牌自播主力场次'],
 ['TT-US-NOON', 'S7（12:00-14:00午场）', 5000, 900, 1400, '午间快闪场，盘子小目标低'],
 ['TT-UK-LATE', 'S3/S5（TikTok Shop UK晚场）', 9000, 1600, 2600, 'UK站起量期，目标低于US'],
]
W.style_sheet(ws2, hdr2, rows2, [14, 30, 14, 12, 12, 30],
    '场次类型与流量目标对照（LT-001）', freeze=4)
wb.save(os.path.join(ATT, '附件03_流量目标与预警规则.xlsx'))

# ---------- 附件04 判定口径 ----------
wb = Workbook(); ws = wb.active; ws.title = '判定口径'
hdr = ['口径编号', '口径名称', '判定说明']
od = [
 ['OD-01', '达成率计算', '达成率=实际值÷目标×100%，保留1位小数；三指标（UV/平均在线/峰值）分别计算，综合预警取最高档'],
 ['OD-02', '中断事件判定', 'LT-004中断与流量预警分开表述：中断事件是曲线形态判定（跌幅≥40%+持续≥2点），预警档是目标达成判定，两者可并存（如S2达标但有中断事件）'],
 ['OD-03', '观测项', '达成率95%~100%区间记"达标但关注"（如S6峰值96.0%黄色预警边界、S7各指标达标但全周最低）；接近红线的指标须点名'],
 ['OD-04', '曲线形态备注', '对每场给出形态备注：爬坡速度/峰值位置/收播流失/异常下跌段；形态备注服务于排品与节奏复盘，不改变预警档判定'],
 ['OD-05', '非事件排除', '正常指标波动（单点±10%内）、已达目标场次的常规曲线波动不构成异常事件；流量中断事件须转异常事件登记（联动任务4台账）'],
 ['OD-06', '数据一致性', '附件01汇总值=附件02采样计算值（平均在线=采样均值、峰值=采样最大值、峰值时点=峰值采样时刻），两表数字必须一致'],
]
W.style_sheet(ws, hdr, od, [10, 16, 100],
    '棉朵BloomBaby · 直播场控运营工作流 · 附件04 流量监控判定口径（OD-01~06）', freeze=4)
wb.save(os.path.join(ATT, '附件04_判定口径与输出要求.xlsx'))

# ---------- deliverable ----------
wb = Workbook()
# Sheet1 场次达成
ws = wb.active; ws.title = '场次流量达成'
hdr = ['场次编号', '日期', '平台', '场次类型', '观看人次', '平均在线', '峰值在线', '峰值时点',
       'UV达成率%', '在线达成率%', '峰值达成率%', '综合预警', '中断事件', '形态备注']
rows = []
for r in sess_rows:
    note = []
    if r['interruptions']: note.append('断播下跌')
    if r['pos'] < 35: note.append('峰值偏早')
    if r['tail_ratio'] < 40: note.append('收播流失偏高')
    if not note: note.append('曲线正常')
    rows.append([r['sid'], r['s'][1], r['s'][3], r['st'], r['uv'], r['avg'], r['peak'], r['peak_time'],
                 r['r_uv'], r['r_avg'], r['r_peak'], r['overall'],
                 f"{r['interruptions'][0]['start']}-{r['interruptions'][0]['end']}" if r['interruptions'] else '无',
                 '；'.join(note)])
W.style_sheet(ws, hdr, rows, [21, 11, 12, 12, 10, 9, 9, 9, 10, 11, 10, 10, 16, 30],
    '双11第一周场次流量达成表（达成率=实际÷目标×100%；综合预警=三指标最高档，LT-002）', freeze=4)
# Sheet2 预警与事件
ws2 = wb.create_sheet('预警与事件清单')
hdr2 = ['序号', '类型', '场次', '规则', '判定', '关键数值', '处置建议']
rows2 = []
i = 0
for r in sess_rows:
    if r['overall'] != '达标':
        i += 1
        weak = min([('UV', r['r_uv']), ('平均在线', r['r_avg']), ('峰值', r['r_peak'])], key=lambda x: x[1])
        rows2.append([i, '流量预警', r['sid'], 'LT-002', r['overall'],
                      f"{r['st']}：UV{r['r_uv']}%/平均在线{r['r_avg']}%/峰值{r['r_peak']}%（最低项={weak[0]}{weak[1]}%）",
                      '红色预警场次当日上报直播负责人并排查流量来源；黄色预警场次纳入次日复盘'])
    for it in r['interruptions']:
        i += 1
        rows2.append([i, '流量中断事件', r['sid'], 'LT-004', '中断事件',
                      f"{it['start']}起在线由{it['before']:,}跌至{it['low']:,}，低位持续{it['n']}个采样点",
                      '转异常事件登记流程，核查断播/推流/封禁原因并评估恢复时长'])
# 关注项
for r in sess_rows:
    if r['overall'] == '达标' and r['sid'] in ('LIVE-TTUS-20251113-01', 'LIVE-TTUS-20251114-01'):
        i += 1
        rows2.append([i, '达标关注', r['sid'], 'OD-03', '达标但关注',
                      f"峰值达成率{r['r_peak']}%/全周排名见汇总" if r['sid'].endswith('01') else '全周流量盘子最小，达标但贴近关注线',
                      '纳入下周排品与投放复盘参考'])
W.style_sheet(ws2, hdr2, rows2, [6, 12, 21, 8, 10, 60, 52],
    '双11第一周流量预警与事件清单', freeze=4)
# Sheet3 汇总建议
ws3 = wb.create_sheet('汇总与建议')
n_red = sum(1 for r in sess_rows if r['overall'] == '红色预警')
n_yellow = sum(1 for r in sess_rows if r['overall'] == '黄色预警')
n_pass = sum(1 for r in sess_rows if r['overall'] == '达标')
n_inter = sum(len(r['interruptions']) for r in sess_rows)
srows = [
 ['监控窗口', '2025-11-08 ~ 2025-11-14（双11第一周），报告基准日2025-11-15'],
 ['场次/采样点', f"8场 / {sum(len(W.online_curve(r['sid'])) for r in sess_rows)}个10min采样点"],
 ['综合预警分布', f"达标{n_pass}场、黄色预警{n_yellow}场（S5/S6）、红色预警{n_red}场（S5）"],
 ['流量中断事件', f"{n_inter}起：S2场21:20-21:30断播下跌（联动EV-01/EV-02）"],
 ['达标关注', 'S6峰值达成率96.0%（断播压制峰值）；S7全周最低但达标'],
 ['UV合计/平均在线加权', f"{sum(r['uv'] for r in sess_rows):,}人次 / 各场平均在线{min(r['avg'] for r in sess_rows):,}~{max(r['avg'] for r in sess_rows):,}"],
 ['结构观察1', 'TT-US晚场4场全部达标且UV/在线规模最大；TT-UK场S5因弹幕攻击事件流量腰斩式下跌是唯一红色预警场'],
 ['结构观察2', 'S2断播6分钟造成在线从5,475跌至767（-86%）并触发中断事件——技术稳定性是流量基本盘'],
 ['结构观察3', '峰值位置全部落在开播后39%~50%区间，节奏正常；收播流失率49%~56%均≥35%正常'],
 ['处置建议', '①S5红色预警场次排查弹幕攻击流量来源并复盘观众运营预案；②S6断播恢复机制复盘（恢复至断播前约七成用时7min）；③S7午场维持耗材快闪模式但精简货盘；④下周目标维持LT-001不变，S5类事件场次单独建档'],
]
W.style_sheet(ws3, ['项目', '内容'], srows[1:], [24, 110],
    '双11第一周直播在线流量监控·汇总与建议', freeze=4)
wb.save(os.path.join(DEL, '双11第一周直播在线流量监控报告.xlsx'))

# ---------- derived.json ----------
derived = dict(
    report_date=REPORT_DATE,
    sessions=[{k: (v.isoformat() if hasattr(v, 'isoformat') else v) for k, v in r.items()
               if k not in ('s', 't')} for r in sess_rows],
    session_raw={r['sid']: dict(date=r['s'][1], platform=r['s'][3], ccy=r['s'][4],
                   theme=r['s'][8], dur=r['dur'], st=r['st'],
                   uv=r['uv'], avg=r['avg'], peak=r['peak'], peak_time=r['peak_time'],
                   tail_avg=r['tail_avg'], r_uv=r['r_uv'], r_avg=r['r_avg'], r_peak=r['r_peak'],
                   overall=r['overall'], pos=r['pos'], ratio=r['ratio'],
                   tail_ratio=r['tail_ratio'], interruptions=r['interruptions']) for r in sess_rows},
    targets=TARGET,
    totals=dict(sessions=8, samples=sum(len(W.online_curve(r['sid'])) for r in sess_rows),
                uv=sum(r['uv'] for r in sess_rows),
                n_red=n_red, n_yellow=n_yellow, n_pass=n_pass, n_inter=n_inter),
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('OK: sessions', len(sess_rows), 'samples', derived['totals']['samples'],
      'red', n_red, 'yellow', n_yellow, 'inter', n_inter)
for r in sess_rows:
    print(r['sid'], r['st'], 'UV', r['r_uv'], 'avg', r['r_avg'], 'peak', r['r_peak'], r['overall'],
          'pos', r['pos'], 'tail', r['tail_ratio'], 'inter', r['interruptions'])
