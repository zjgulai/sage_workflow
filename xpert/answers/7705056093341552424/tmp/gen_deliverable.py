#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056093341552424 · 交付物《直播异常事件记录台账.xlsx》生成。"""
import json, os, sys, datetime as dt
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave36_common as W
from openpyxl import Workbook

BASE = '/Users/pray/project/xpert/answers/7705056093341552424'
TMP = os.path.join(BASE, 'tmp'); DEL = os.path.join(BASE, 'deliverables')
os.makedirs(DEL, exist_ok=True)
der = json.load(open(os.path.join(TMP, 'derived.json')))
events = der['events']

DTm = lambda s: dt.datetime.fromisoformat(s)


def hhmm(s):
    return s[11:16] if s else ''


wb = Workbook(); ws = wb.active; ws.title = '异常事件台账'
headers = ['事件编号', '异常分类', '严重度', '关联SKU', '事件描述', '首末时间',
           '发生次数', '影响', '处置动作', '上报对象', '证据编号']
rows = []
for m in events:
    first_last = f"{hhmm(m['first'])}~{hhmm(m['last'])}" if m['first'] != m['last'] else hhmm(m['first'])
    rows.append([m['event_no'], m['ex_class'], m['severity'], m['sku'], m['title'],
                 first_last, m['count'], m['impact'], m['action'], m['report'], m['evidence']])
warn_rows = {i for i, m in enumerate(events, 1) if m['severity'] in ('P0', 'P1')}
W.style_sheet(ws, headers, rows,
              [9, 10, 8, 10, 34, 13, 8, 30, 40, 18, 14],
              '棉朵BloomBaby · 直播异常事件记录台账（LIVE-TTUS-20251109-01，2025-11-09 20:00-22:30 UTC-5）',
              notes=['台账按EX-01归并：同SKU+同分类+同信号类型30min内合并，发生次数=原始信号条数；'
                     '价格类"偏离/恢复"与"轻微波动"为不同信号类型，分列不并；',
                     'P0事件证据编号EVD-20251109-01~04（场控截图）；提交时限23:30前（EX-09）。',
                     '时间均为美东时间(UTC-5)；"全场"为场次级事件。'],
              freeze=4, warn_col=3, warn_rows=warn_rows)

# ============ Sheet2 需立即处理清单（P0+P1） ============
ws2 = wb.create_sheet('优先处理清单')
pri = [m for m in events if m['severity'] in ('P0', 'P1')]
rows2 = [[m['event_no'], m['severity'], m['ex_class'], m['sku'], m['title'],
          m['first'][11:16], m['last'][11:16], m['count'], m['impact'],
          m['action'], m['report'], m['evidence']] for m in pri]
W.style_sheet(ws2, ['事件编号', '严重度', '异常分类', 'SKU', '事件描述', '首末时间',
                    '次数', '影响', '处置动作', '上报对象', '证据编号'],
              rows2, [9, 8, 10, 10, 34, 13, 7, 30, 40, 18, 14],
              f'需优先处理异常事件清单（P0×{der["sev_counts"]["P0"]}+P1×{der["sev_counts"]["P1"]}，共{len(pri)}条）',
              notes=['P0须15min内响应、P1须30min内响应（EX-03/EX-04）；'
                     '本清单为直播中已执行处置的留痕，供复盘核对。'],
              freeze=4, warn_col=2,
              warn_rows={i for i, m in enumerate(pri, 1) if m['severity'] == 'P0'})

# ============ Sheet3 统计汇总 ============
ws3 = wb.create_sheet('统计汇总')
cls = der['class_counts']; sev = der['sev_counts']
rows3 = [
    ['原始监控信号', der['raw_events'], '—'],
    ['剔除非异常信号(中性弹幕)', der['dropped_noise'], 'EX-02a'],
    ['归并后异常事件', der['merged_n'], 'EX-01'],
    ['P0·立即处理', sev['P0'], '15min响应·须证据编号'],
    ['P1·优先处理', sev['P1'], '30min响应'],
    ['P2·记录观察', sev['P2'], '班后汇总'],
    ['价格异常', cls.get('价格异常', 0), f"占比=类内事件/{der['merged_n']}"],
    ['库存异常', cls.get('库存异常', 0), f"占比=类内事件/{der['merged_n']}"],
    ['合规违规', cls.get('合规违规', 0), f"占比=类内事件/{der['merged_n']}"],
    ['系统故障', cls.get('系统故障', 0), f"占比=类内事件/{der['merged_n']}"],
    ['舆情风险', cls.get('舆情风险', 0), f"占比=类内事件/{der['merged_n']}"],
    ['物流异常', cls.get('物流异常', 0), f"占比=类内事件/{der['merged_n']}"],
]
W.style_sheet(ws3, ['统计项', '数量', '口径/说明'], rows3, [22, 10, 40],
              f'异常事件统计汇总（分母=归并后{der["merged_n"]}条事件）', freeze=4)

# ============ Sheet4 口径说明 ============
ws4 = wb.create_sheet('口径说明')
W.style_sheet(ws4, ['项目', '说明'], [
    ['数据窗口', '2025-11-09 20:00-22:30（UTC-5美东），场次LIVE-TTUS-20251109-01'],
    ['归并口径', 'EX-01：同SKU(或全场)+同分类+同信号类型，首末间隔≤30min合并；'
     '价格类信号按信号类型分列——"偏离/恢复"同组、"轻微波动"独立成组'
     '（MP-60偏离+恢复与轻微波动虽间隔<30min仍分列两条）；发生次数=合并的原始信号条数'],
    ['剔除口径', 'EX-02a：弹幕中性咨询/好评类信号不构成异常；价格恢复信号并入同SKU'
     '偏离/恢复组（无该组时并入30min内最近同SKU价格事件）不单独成条'],
    ['定级口径', 'EX-03：P0(断流>120s/价格偏离>5%/零库存接单/站外引导)；'
     'P1(价格2-5%/击穿安全库存/扣减差异>10%/断流≤120s/绝对化·医疗宣称/负面弹幕≥10条/物流投诉≥5条/非配置链接)；其余P2'],
    ['上报口径', 'EX-04：P0→场控主管+运营经理即时；P1→场控主管；P2→班后汇总'],
    ['证据口径', 'EX-08/EX-09：P0事件须附截图证据编号EVD-20251109-XX；台账23:30前提交'],
    ['数据噪声', '监控流含大量正常波动信号（价格±1%内、零散物流咨询、中性弹幕），'
     '已按规则剔除或定级P2；所有判定以附件01信号+附件02规则机械执行为准'],
], [12, 110], '口径与判定说明', freeze=4)
wb.save(os.path.join(DEL, '直播异常事件记录台账.xlsx'))
print('saved:', os.path.join(DEL, '直播异常事件记录台账.xlsx'))
