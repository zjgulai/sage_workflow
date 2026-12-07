#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037483140599595 执行商品渠道下架（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby海外运营中心，NB-DB02批次RK-20260105-01金属异物一级召回（R-2026-0105-01）
# + SW-60/BB-Rain EU GPSR RP缺失合规下架（D-2026-0108-02），指令EX-2026-0108-01覆盖5渠道17个listing，
# 按多时区低峰窗口分两波（W1欧洲波/W2美洲波）执行停用，T+6h残余曝光首轮扫描+T+24h复核清零。
# 自包含：渠道主数据/排期/规则XC-01~08全部内联；样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys
from collections import OrderedDict
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

CMD = 'EX-2026-0108-01'
EV_RECALL = 'R-2026-0105-01'
EV_COMP = 'D-2026-0108-02'
BASE_DATE = '2026-01-10'          # 复核基准日
W1_UTC = '2026-01-09 01:00-03:00 UTC'
W1_LOCAL = 'CET 02:00-04:00'
W2_UTC = '2026-01-09 07:00-09:30 UTC'
W2_LOCAL = 'EST 02:00-04:30 / PST 前日23:00-01:30'
T1_UTC = '2026-01-08 18:00 UTC'   # 前置冻结截止
W1_END, W2_END = '03:00', '09:30'

# ============ 渠道与站点主数据（附件02） ============
# (cid, channel, site_name, ptype, tz, tz_off, low_peak, op, wh, promo_form)
CHANNELS = [
 ('CH-US-AMZ', 'AMZ-US', 'Amazon美国站', '第三方平台（SP-API+卖家后台）', 'EST', 'UTC-5', '本地02:00-04:30', 'SP-API批量停用+卖家后台复核', 'FBA美西', 'SP广告组'),
 ('CH-EU-AMZ', 'AMZ-EU', 'Amazon欧洲站(DE/UK)', '第三方平台（SP-API+卖家后台）', 'CET', 'UTC+1', '本地02:00-04:00', 'SP-API批量停用+卖家后台复核', 'FBA欧洲', 'SP广告组'),
 ('CH-US-TTS', 'TTS-US', 'TikTok Shop美国站', '内容电商（商家中心+OpenAPI）', 'PST', 'UTC-8', '本地23:00-01:30', '商家中心停用+OpenAPI状态回传', '美东海外仓', '短视频挂链/商品卡/直播挂车'),
 ('CH-US-SHP', 'SHOP-US', 'Shopify独立站美国站', '独立站（Admin API+后台）', 'EST', 'UTC-5', '本地02:00-04:30', 'Admin API下架+后台复核', '美东海外仓', 'Meta/Google购物投放'),
 ('CH-EU-SHP', 'SHOP-EU', 'Shopify独立站欧洲站', '独立站（Admin API+后台）', 'CET', 'UTC+1', '本地02:00-04:00', 'Admin API下架+后台复核', '德国海外仓', 'Meta投放'),
]
CH = {c[1]: c for c in CHANNELS}

# ============ 下架指令明细（附件01，17个listing组合） ============
# (seq, sku, name, channel, listing_id, wave, dtype, basis, stock, promo_n)
LISTINGS = [
 (1,  'NB-DB02-S', 'NB-DB02夜用纸尿裤S码', 'AMZ-EU',  'B0CDB02SEU', 'W1', '召回下架', EV_RECALL, 96,  1),
 (2,  'NB-DB02-M', 'NB-DB02夜用纸尿裤M码', 'AMZ-EU',  'B0CDB02MEU', 'W1', '召回下架', EV_RECALL, 158, 1),
 (3,  'NB-DB02-L', 'NB-DB02夜用纸尿裤L码', 'AMZ-EU',  'B0CDB02LEU', 'W1', '召回下架', EV_RECALL, 74,  1),
 (4,  'SW-60',     'SW-60婴儿睡袋',       'AMZ-EU',  'B0CSW60DEU', 'W1', '合规下架', EV_COMP,   117, 1),
 (5,  'BB-Rain',   'BB-Rain婴儿雨衣',     'AMZ-EU',  'B0CBBRNEU',  'W1', '合规下架', EV_COMP,   94,  1),
 (6,  'NB-DB02-S', 'NB-DB02夜用纸尿裤S码', 'SHOP-EU', 'bb-nbdb02-s-eu', 'W1', '召回下架', EV_RECALL, 22, 1),
 (7,  'NB-DB02-M', 'NB-DB02夜用纸尿裤M码', 'SHOP-EU', 'bb-nbdb02-m-eu', 'W1', '召回下架', EV_RECALL, 35, 1),
 (8,  'NB-DB02-L', 'NB-DB02夜用纸尿裤L码', 'SHOP-EU', 'bb-nbdb02-l-eu', 'W1', '召回下架', EV_RECALL, 18, 1),
 (9,  'NB-DB02-S', 'NB-DB02夜用纸尿裤S码', 'AMZ-US',  'B0CDB02SUS', 'W2', '召回下架', EV_RECALL, 142, 1),
 (10, 'NB-DB02-M', 'NB-DB02夜用纸尿裤M码', 'AMZ-US',  'B0CDB02MUS', 'W2', '召回下架', EV_RECALL, 210, 1),
 (11, 'NB-DB02-L', 'NB-DB02夜用纸尿裤L码', 'AMZ-US',  'B0CDB02LUS', 'W2', '召回下架', EV_RECALL, 88,  1),
 (12, 'NB-DB02-S', 'NB-DB02夜用纸尿裤S码', 'TTS-US',  'TTS-P-880214', 'W2', '召回下架', EV_RECALL, 45, 2),
 (13, 'NB-DB02-M', 'NB-DB02夜用纸尿裤M码', 'TTS-US',  'TTS-P-880215', 'W2', '召回下架', EV_RECALL, 66, 2),
 (14, 'NB-DB02-L', 'NB-DB02夜用纸尿裤L码', 'TTS-US',  'TTS-P-880216', 'W2', '召回下架', EV_RECALL, 30, 1),
 (15, 'NB-DB02-S', 'NB-DB02夜用纸尿裤S码', 'SHOP-US', 'bb-nbdb02-s', 'W2', '召回下架', EV_RECALL, 30, 2),
 (16, 'NB-DB02-M', 'NB-DB02夜用纸尿裤M码', 'SHOP-US', 'bb-nbdb02-m', 'W2', '召回下架', EV_RECALL, 48, 2),
 (17, 'NB-DB02-L', 'NB-DB02夜用纸尿裤L码', 'SHOP-US', 'bb-nbdb02-l', 'W2', '召回下架', EV_RECALL, 26, 2),
]
# 在售保护清单（非涉范围，错杀抽检对象）
GUARDS = [
 ('NB-DB01-S', 'NB-DB01日用纸尿裤S码', 'AMZ-US', 'B0CDB01SUS', '非涉批次（RK-20260105-01以外），保持在售'),
 ('NB-DB03-M', 'NB-DB03云感纸尿裤M码', 'SHOP-US', 'bb-nbdb03-m', '非涉SKU，保持在售'),
]

# ============ 执行回传日志（附件04，UTC时间戳） ============
# key=(seq): (freeze_done, promo_done, submit, receipt, verify, ex_code, note)
# promo_done=None 表示T-1未按时完成（EX-02延迟补停）
LOG = {
 1:  ('2026-01-08 15:12', '2026-01-08 15:14', '2026-01-09 01:12', '2026-01-09 01:19', '2026-01-09 01:26', '', ''),
 2:  ('2026-01-08 15:20', '2026-01-08 15:22', '2026-01-09 01:24', '2026-01-09 01:31', '2026-01-09 01:38', '', ''),
 3:  ('2026-01-08 15:33', '2026-01-08 15:35', '2026-01-09 01:40', '2026-01-09 01:47', '2026-01-09 01:54', '', ''),
 4:  ('2026-01-08 16:02', '2026-01-08 16:04', '2026-01-09 02:03', '2026-01-09 02:41', '2026-01-09 02:55', '', '平台回执延迟，仍落窗内'),
 5:  ('2026-01-08 16:10', '2026-01-08 16:12', '2026-01-09 02:10', '2026-01-09 02:18', '2026-01-09 02:26', '', ''),
 6:  ('2026-01-08 16:20', '2026-01-08 16:22', '2026-01-09 02:15', '2026-01-09 02:38', '2026-01-09 02:46', 'EX-04', 'Admin API超时，重试后02:38回执成功'),
 7:  ('2026-01-08 16:28', '2026-01-08 16:30', '2026-01-09 02:20', '2026-01-09 02:27', '2026-01-09 02:34', '', ''),
 8:  ('2026-01-08 16:35', '2026-01-08 16:37', '2026-01-09 02:30', '2026-01-09 02:36', '2026-01-09 02:43', '', ''),
 9:  ('2026-01-08 16:32', '2026-01-08 16:35', '2026-01-09 07:08', '2026-01-09 07:16', '2026-01-09 07:25', '', ''),
 10: ('2026-01-08 16:40', '2026-01-09 09:12', '2026-01-09 07:20', '2026-01-09 07:29', '2026-01-09 07:38', 'EX-02', 'SP广告组SP-NBDB02-US-03同步延迟，执行期09:12补停'),
 11: ('2026-01-08 16:48', '2026-01-08 16:50', '2026-01-09 07:35', '2026-01-09 07:43', '2026-01-09 07:52', '', ''),
 12: ('2026-01-08 16:58', '2026-01-08 17:00', '2026-01-09 08:05', '2026-01-09 08:14', '2026-01-09 08:23', '', ''),
 13: ('2026-01-08 17:06', '2026-01-08 17:08', '2026-01-09 08:20', '2026-01-09 09:55', '2026-01-09 09:58', 'EX-01', '平台状态滞留"审核中"，回执09:55超窗+25min'),
 14: ('2026-01-08 17:14', '2026-01-08 17:16', '2026-01-09 08:40', '2026-01-09 08:49', '2026-01-09 08:57', '', ''),
 15: ('2026-01-08 17:22', '2026-01-08 17:24', '2026-01-09 08:55', '2026-01-09 09:03', '2026-01-09 09:11', '', ''),
 16: ('2026-01-08 17:30', '2026-01-08 17:32', '2026-01-09 09:05', '2026-01-09 09:12', '2026-01-09 09:20', '', ''),
 17: ('2026-01-08 17:38', '2026-01-08 17:40', '2026-01-09 09:10', '2026-01-09 09:17', '2026-01-09 09:25', '', ''),
}
EXC = {
 'EX-01': ('停用超时偏差', 'TTS-US NB-DB02-M停用提交后平台滞留"审核中"，回执09:55超窗+25min', '偏差记录：停用已确认（前台核验09:58不可购），不阻塞；建议TTS提交时间前移30min预留审核缓冲', '已闭环'),
 'EX-02': ('前置推广暂停延迟', 'AMZ-US NB-DB02-M关联SP广告组SP-NBDB02-US-03 T-1未暂停（同步延迟）', '执行期UTC 01-09 09:12补停，T+6h广告位命中后复核确认清零；SP广告组暂停状态纳入T-1核验项', '已闭环'),
 'EX-03': ('残余曝光残留', 'TTS-US NB-DB02-M达人短视频挂链V-TTS-047平台审核中未解除', '升级工单WK-0110-01，48h SLA跟踪（至2026-01-12 15:30 UTC前闭环复核）', '跟踪中'),
 'EX-04': ('接口超时重试', 'SHOP-EU NB-DB02-S Admin API停用提交超时', '按XC-07重试一次成功，02:38回执窗口内闭环', '已闭环'),
}

# ============ 残余曝光扫描（附件05） ============
# 点位口径 XC-05：每listing 6点位（平台内5+站外1）
POINTS = [
 ('P1', '搜索索引残留', '平台内', '站内搜索关键词仍可检索到listing（不可购）'),
 ('P2', '类目/店铺页残留', '平台内', '类目导航页/店铺主页仍展示listing卡片'),
 ('P3', '广告位/挂链残留', '平台内', 'SP广告位、短视频挂链、商品卡、购物广告投放仍可触达listing'),
 ('P4', '收藏与购物车可下单', '平台内', '已收藏/购物车中的listing仍可完成下单'),
 ('P5', '站内缓存/CDN残留', '平台内', '商品详情页CDN缓存未刷新仍可访问'),
 ('P6', '站外搜索快照残留', '站外', 'Google等站外搜索引擎快照缓存仍展示listing页'),
]
# T+6h命中10个点位：(seq, point_id, detail, action, t24_result, t24_status)
# t24_status: 清零 / 残留-升级 / 外部跟踪
HITS = [
 (3,  'P1', '关键词"NB-DB02 L"站内搜索仍可检索（不可购）', '提交索引刷新', '索引已出，检索无结果', '清零'),
 (6,  'P5', '商品详情页CDN缓存未刷新仍可访问', '手动刷新CDN缓存', '缓存已刷新，页面404', '清零'),
 (7,  'P5', '商品详情页CDN缓存未刷新仍可访问', '手动刷新CDN缓存', '缓存已刷新，页面404', '清零'),
 (10, 'P1', '关键词"NB-DB02 M"站内搜索仍可检索（不可购）', '提交索引刷新', '索引已出，检索无结果', '清零'),
 (10, 'P3', 'SP广告组SP-NBDB02-US-03未暂停，详情页广告位仍可点击', '执行期09:12补停广告组', '广告位已撤，无曝光', '清零'),
 (12, 'P3', '达人短视频V-TTS-021挂链仍可进入商详页', '手动解除挂链', '挂链已解除，商详不可达', '清零'),
 (13, 'P3', '达人短视频V-TTS-047挂链仍可进入商详页', '提交平台解除申请', '平台审核中仍残留，升级工单WK-0110-01（48h SLA）', '残留-升级'),
 (15, 'P5', '商品详情页CDN缓存未刷新仍可访问', '手动刷新CDN缓存', '缓存已刷新，页面404', '清零'),
 (15, 'P6', 'Google搜索结果快照缓存仍展示商品页', '提交Google移除申请', '移除申请已提交，快照待自然过期', '外部跟踪'),
 (16, 'P6', 'Google搜索结果快照缓存仍展示商品页', '提交Google移除申请', '移除申请已提交，快照待自然过期', '外部跟踪'),
]

# ============ 计算与自洽校验 ============
LST = {l[0]: l for l in LISTINGS}
n_list = len(LISTINGS)                      # 17
recall_n = sum(1 for l in LISTINGS if l[6] == '召回下架')   # 15
comp_n = sum(1 for l in LISTINGS if l[6] == '合规下架')     # 2
w1_list = [l for l in LISTINGS if l[5] == 'W1']
w2_list = [l for l in LISTINGS if l[5] == 'W2']
assert (n_list, recall_n, comp_n, len(w1_list), len(w2_list)) == (17, 15, 2, 8, 9)

# 库存冻结：按仓
def wh_of(ch): return CH[ch][8]
wh_sum = OrderedDict()
for l in LISTINGS:
    wh_sum[wh_of(l[3])] = wh_sum.get(wh_of(l[3]), 0) + l[8]
total_stock = sum(wh_sum.values())
# 按渠道
ch_stock = OrderedDict()
for l in LISTINGS:
    ch_stock[l[3]] = ch_stock.get(l[3], 0) + l[8]
assert total_stock == 1299, total_stock
assert wh_sum == {'FBA欧洲': 539, '德国海外仓': 75, 'FBA美西': 440, '美东海外仓': 245}, wh_sum

# 推广单元
promo_total = sum(l[9] for l in LISTINGS)   # 22
promo_t1_done = sum(l[9] for l in LISTINGS if LOG[l[0]][1] <= T1_UTC[:11] + '18:00')
# EX-02的1个单元（seq10 promo_n=1）T-1未完成；其余冻结/暂停时间戳均早于18:00截止
assert promo_total == 22 and promo_t1_done == 21, (promo_total, promo_t1_done)
assert all(LOG[l[0]][0] <= '2026-01-08 18:00' for l in LISTINGS)
assert all(LOG[l[0]][1] <= '2026-01-08 18:00' for l in LISTINGS if l[0] != 10)

# 窗口判定：以平台回执时间落窗为准
def hhmm(s): return s[11:16]
in_win, overdue = [], []
for l in LISTINGS:
    seq = l[0]; log = LOG[seq]
    end = W1_END if l[5] == 'W1' else W2_END
    (in_win if hhmm(log[3]) <= end else overdue).append(l)
assert len(in_win) == 16 and len(overdue) == 1 and overdue[0][0] == 13
over_min = 25  # 09:55 - 09:30

# 残余曝光
scan_total = n_list * len(POINTS)           # 102
hit_rows = [(l, p, d, a, r, st) for (seq, p, d, a, r, st) in HITS for l in [LST[seq]]]
plat_hits = [h for h in hit_rows if dict((p[0], p[2]) for p in POINTS)[h[1]] == '平台内']
off_hits = [h for h in hit_rows if dict((p[0], p[2]) for p in POINTS)[h[1]] == '站外']
t24_cleared = [h for h in plat_hits if h[5] == '清零']
t24_resid = [h for h in plat_hits if h[5] == '残留-升级']
assert (scan_total, len(hit_rows), len(plat_hits), len(off_hits)) == (102, 10, 8, 2)
assert (len(t24_cleared), len(t24_resid)) == (7, 1)
hit_by_ptype = {}
for h in hit_rows:
    hit_by_ptype[h[1]] = hit_by_ptype.get(h[1], 0) + 1
assert hit_by_ptype == {'P1': 2, 'P3': 3, 'P5': 3, 'P6': 2}, hit_by_ptype

ex_total = len(EXC)                          # 4
ex_closed = sum(1 for e in EXC.values() if e[3] == '已闭环')  # 3
print('listing', n_list, '| 召回', recall_n, '合规', comp_n, '| W1', len(w1_list), 'W2', len(w2_list))
print('冻结', total_stock, dict(wh_sum), '| 渠道', dict(ch_stock))
print('推广', promo_total, 'T-1完成', promo_t1_done, '| 停用', n_list, '窗内', len(in_win), '超时', len(overdue), f'+{over_min}min')
print('扫描', scan_total, '命中', len(hit_rows), '平台内', len(plat_hits), '站外', len(off_hits),
      '| T+24h清零', len(t24_cleared), '残留', len(t24_resid), '外部跟踪', len(off_hits))
print('异常', ex_total, '闭环', ex_closed, '跟踪', ex_total - ex_closed)

# ============ 附件01 下架执行指令单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '下架指令明细'
write_title(ws, f'棉朵BloomBaby · 附件01 下架执行指令单（指令号{CMD}，签发2026-01-08，执行日2026-01-09）', 12)
ws.append([])
hdr = ['序号', '指令明细号', 'SKU', '品名', '渠道', 'ListingID', '波次', '下架类型', '依据事件', '在售库存(件)', '关联推广单元数', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for l in LISTINGS:
    seq, sku, name, ch, lid, wave, dtype, basis, stock, pn = l
    ws.append([seq, f'{CMD}-{seq:02d}', sku, name, ch, lid, wave, dtype, basis, stock, pn,
               '批次RK-20260105-01召回' if dtype == '召回下架' else 'EU GPSR RP缺失'])
ws.append(['合计', '—', '—', f'{n_list}个listing组合（召回{recall_n}+合规{comp_n}）', '—', '—', '—', '—', '—', total_stock, promo_total, '—'])
autowidth(ws, [6, 20, 12, 22, 10, 16, 7, 10, 16, 13, 14, 26])
wrap_all(ws, ws.max_row - len(LISTINGS) - 1 + 1)
ws2 = wb.create_sheet('事件依据与在售保护')
ws2.append(['项目', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('召回事件', f'{EV_RECALL}：NB-DB02纸尿裤批次RK-20260105-01金属异物投诉，2026-01-05定性一级安全事件，2026-01-08召回下架审批批复，范围=NB-DB02-S/M/L全部在售渠道listing'),
 ('合规事件', f'{EV_COMP}：合规部核定SW-60、BB-Rain的EU GPSR负责人（RP）信息缺失，须在AMZ-EU主动下架，不追溯已售'),
 ('在售保护清单', '；'.join(f'{g[0]}（{g[2]} {g[3]}）：{g[4]}' for g in GUARDS)),
 ('波次指派口径', 'W1欧洲波=AMZ-EU+SHOP-EU（8个listing，CET低峰窗）；W2美洲波=AMZ-US+TTS-US+SHOP-US（9个listing，EST/PST低峰窗）；窗口时间见附件03排期'),
 ('执行约束', '年货节大促2026-01-10启动前须完成T+24h残余曝光清零复核；执行顺序与判定规则见附件03 XC-01~08'),
]:
    ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_下架执行指令单.xlsx')); print('att01 done')

# ============ 附件02 渠道与站点主数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道主数据'
write_title(ws, '棉朵BloomBaby · 附件02 渠道与站点主数据（执行口径2026-01-09）', 10)
ws.append([])
hdr = ['渠道代码', '渠道', '站点', '平台类型/操作方式', '站点时区', 'UTC偏移', '本地低峰窗', '下架操作方式', '库存仓对应', '广告/推广形态']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in CHANNELS:
    ws.append(list(c))
autowidth(ws, [12, 10, 20, 30, 9, 9, 16, 30, 12, 26])
wrap_all(ws, ws.max_row - len(CHANNELS) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('时区口径', '站点时区为前台流量低峰判定依据；波次窗口统一以UTC记录，本地窗口按"UTC偏移"换算：W1欧洲波UTC 01:00-03:00=CET 02:00-04:00；W2美洲波UTC 07:00-09:30=EST 02:00-04:30（AMZ-US/SHOP-US）=PST前日23:00-01:30（TTS-US）'),
 ('仓对应口径', '库存冻结按渠道对应仓执行：AMZ-EU→FBA欧洲、AMZ-US→FBA美西、TTS-US/SHOP-US→美东海外仓、SHOP-EU→德国海外仓；冻结量=附件01"在售库存"列'),
 ('推广单元口径', '关联推广单元为该listing在下架前须暂停的广告/推广资源计数：AMZ按SP广告组、TTS-US按挂链/商品卡数、SHOP按投放渠道数（Meta/Google）计；总22个见附件01'),
 ('操作方式', 'SP-API/Admin API为批量停用主通道，卖家后台/商家中心为复核与人工补操作通道；API超时按XC-07重试一次'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_渠道与站点主数据.xlsx')); print('att02 done')

# ============ 附件03 分波次下架排期与执行规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分波次排期'
write_title(ws, '棉朵BloomBaby · 附件03 分波次下架排期与执行规则（XC-01~08，执行日2026-01-09）', 6)
ws.append([])
hdr = ['阶段', '计划窗口(UTC)', '本地窗口', '覆盖渠道', 'listing数', '阶段目标']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
sched = [
 ['T-1 前置冻结', '2026-01-08 18:00前', '各站点同日', '全部5渠道', n_list, '库存冻结17/17+推广暂停22/22'],
 ['W1 欧洲波', '2026-01-09 01:00-03:00', W1_LOCAL, 'AMZ-EU、SHOP-EU', len(w1_list), 'listing停用+前台核验8/8'],
 ['W2 美洲波', '2026-01-09 07:00-09:30', W2_LOCAL, 'AMZ-US、TTS-US、SHOP-US', len(w2_list), 'listing停用+前台核验9/9'],
 ['V1 首轮扫描', '2026-01-09 15:30', '—', '全部5渠道', n_list, 'T+6h残余曝光102点位扫描'],
 ['V2 复核', '2026-01-10 09:30', '—', '全部5渠道', n_list, 'T+24h复核清零+残留升级+外部跟踪'],
]
for r in sched:
    ws.append(r)
autowidth(ws, [14, 24, 34, 26, 10, 44])
wrap_all(ws, ws.max_row - len(sched) + 1)
ws2 = wb.create_sheet('执行规则')
ws2.append(['规则编号', '规则名称', '判定条件/公式', '处置']); style_header(ws2, 1, 4)
rules = [
 ['XC-01', '执行顺序', '前置冻结（T-1：库存隔离+推广暂停）→分波次listing停用→前台不可购核验→T+6h残余曝光首轮扫描→T+24h复核；顺序不可颠倒', '—'],
 ['XC-02', '波次窗口与判定', 'W1欧洲波=UTC 2026-01-09 01:00-03:00（CET 02:00-04:00）；W2美洲波=UTC 07:00-09:30（EST 02:00-04:30/PST前日23:00-01:30）；窗口判定以"平台回执时间"是否落窗为准（提交与核验时间仅作证据）；回执晚于窗口终点=超时完成，标记偏差', '超时完成记偏差并复核确认'],
 ['XC-03', '范围与错杀', '下架范围=附件01指令明细17个listing组合（召回15+合规2）；在售保护清单SKU（NB-DB01-S、NB-DB03-M）执行后抽检须正常在售，误下架=错杀P0立即回滚', '错杀=0'],
 ['XC-04', '前置冻结', 'T-1截止UTC 2026-01-08 18:00前完成：①库存冻结=渠道对应仓隔离（FBA仓库存预留/海外仓锁定）；②关联推广单元全部暂停；冻结量=附件01在售库存列，推广单元=附件01推广单元列', '未按时完成→记异常并执行期补停'],
 ['XC-05', '残余曝光扫描点位', '每listing扫描6点位（平台内5+站外1）：P1搜索索引/P2类目店铺页/P3广告位与挂链/P4收藏与购物车/P5站内缓存CDN/P6站外搜索快照；T+6h首轮全量102点位', '命中点位逐项登记处置'],
 ['XC-06', '清零口径', '平台内点位（P1~P5）清零=listing级平台侧清零；站外快照（P6）提交搜索引擎移除申请后转"外部跟踪"，不计入平台内清零率；平台内点位清零率=平台内清零数÷平台内命中数', '—'],
 ['XC-07', '异常分级', '偏差记录（超时完成/重试成功）→记录不阻塞；执行缺口（前置项未完成/残余命中）→执行期补处置并复核；残留未清→工单升级48h SLA跟踪；错杀→P0立即回滚并升级', '输出异常与升级清单'],
 ['XC-08', '交付要求', '输出《跨境多渠道分波次下架执行复核报告》：执行核验台账/波次时效核验/残余曝光复核/异常与升级清单/口径说明五部分；所有数字可由附件01~05按XC-01~08复算', '—'],
]
for r in rules:
    ws2.append(r)
autowidth(ws2, [10, 18, 105, 30])
wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_分波次下架排期与执行规则.xlsx')); print('att03 done')

# ============ 附件04 执行回传日志 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '执行回传日志'
write_title(ws, '棉朵BloomBaby · 附件04 执行回传日志（指令%s，UTC时间戳，窗口判定以平台回执为准）' % CMD, 13)
ws.append([])
hdr = ['序号', '指令明细号', 'SKU', '渠道', 'ListingID', '波次', '库存冻结完成(UTC)', '推广暂停完成(UTC)',
       '停用提交(UTC)', '平台回执(UTC)', '前台核验不可购(UTC)', '窗口判定', '异常码/备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for l in LISTINGS:
    seq = l[0]; log = LOG[seq]
    end = W1_END if l[5] == 'W1' else W2_END
    verdict = '窗口内' if hhmm(log[3]) <= end else f'超时完成（+{over_min}min）'
    promo_s = log[1] + ('（执行期补停）' if seq == 10 else '')
    note = (log[5] + ' ' if log[5] else '') + (log[6] or '')
    ws.append([seq, f'{CMD}-{seq:02d}', l[1], l[3], l[4], l[5], log[0], promo_s,
               log[2], log[3], log[4], verdict, note.strip()])
autowidth(ws, [6, 20, 12, 10, 16, 7, 20, 24, 18, 18, 22, 16, 42])
wrap_all(ws, ws.max_row - len(LISTINGS) + 1)
ws2 = wb.create_sheet('异常码表')
ws2.append(['异常码', '类型', '现象', '处置', '闭环状态']); style_header(ws2, 1, 5)
for code, (typ, ph, act, st) in EXC.items():
    ws2.append([code, typ, ph, act, st])
autowidth(ws2, [9, 18, 60, 70, 10])
wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_执行回传日志.xlsx')); print('att04 done')

# ============ 附件05 残余曝光扫描记录 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '点位口径'
write_title(ws, '棉朵BloomBaby · 附件05 残余曝光扫描记录（XC-05/06口径，首轮T+6h=2026-01-09 15:30 UTC，复核T+24h=2026-01-10 09:30 UTC）', 5)
ws.append([])
ws.append(['点位编号', '点位名称', '分类', '判定说明', '处置路径']); style_header(ws, ws.max_row, 5)
act_map = {'P1': '提交索引刷新', 'P2': '平台工单移除卡片', 'P3': '暂停广告组/解除挂链', 'P4': '下架状态同步校验', 'P5': '手动刷新CDN缓存', 'P6': '提交搜索引擎移除申请→外部跟踪'}
for pid, pname, cls, desc in POINTS:
    ws.append([pid, pname, cls, desc, act_map[pid]])
autowidth(ws, [9, 20, 8, 60, 40]); wrap_all(ws, 3)

ws2 = wb.create_sheet('T+6h首轮扫描')
ws2.append(['序号', 'SKU', '渠道', 'ListingID', '点位编号', '点位名称', '分类', '扫描结果', '命中详情']); style_header(ws2, 1, 9)
i = 0
for l in LISTINGS:
    for pid, pname, cls, _d in POINTS:
        i += 1
        hit = next((h for h in HITS if h[0] == l[0] and h[1] == pid), None)
        ws2.append([i, l[1], l[3], l[4], pid, pname, cls,
                    '命中' if hit else '无残留', hit[2] if hit else '—'])
autowidth(ws2, [6, 12, 10, 16, 9, 18, 8, 9, 56]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('T+24h复核')
ws3.append(['序号', 'SKU', '渠道', 'ListingID', '点位编号', 'T+6h命中详情', '处置动作', 'T+24h复核结果', '复核状态']); style_header(ws3, 1, 9)
for j, (seq, pid, detail, act, res, st) in enumerate(HITS, 1):
    l = LST[seq]
    ws3.append([j, l[1], l[3], l[4], pid, detail, act, res, st])
for g in GUARDS:
    ws3.append(['—', g[0], g[2], g[3], '抽检', '在售保护抽检：搜索/商详页', '确认正常在售', '正常在售，无错杀', '通过'])
ws3.append([])
ws3.append(['汇总', '—', '—', f'T+6h命中{len(hit_rows)}个（平台内{len(plat_hits)}+站外{len(off_hits)}）', '—',
            f'平台内{len(plat_hits)}个命中', '—',
            f'平台内清零{len(t24_cleared)}/残留{len(t24_resid)}（清零率{len(t24_cleared)}/{len(plat_hits)}={len(t24_cleared)/len(plat_hits)*100:.1f}%）；站外{len(off_hits)}个外部跟踪',
            f'异常闭环{ex_closed}/{ex_total}'])
autowidth(ws3, [6, 12, 10, 16, 9, 50, 26, 56, 12]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件05_残余曝光扫描记录.xlsx')); print('att05 done')

# ============ deliverable《跨境多渠道分波次下架执行复核报告.xlsx》 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '执行核验台账'
write_title(ws, '棉朵BloomBaby · 跨境多渠道分波次下架执行复核报告 · 执行核验台账（17个listing，复核基准日%s）' % BASE_DATE, 15)
ws.append([])
hdr = ['序号', '指令明细号', 'SKU', '品名', '渠道', 'ListingID', '波次', '下架类型', '库存冻结(件)',
       '冻结完成(UTC)', '推广单元数', '推广暂停完成(UTC)', '停用提交(UTC)', '平台回执(UTC)', '前台核验(UTC)', '窗口判定/异常码']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for l in LISTINGS:
    seq = l[0]; log = LOG[seq]
    end = W1_END if l[5] == 'W1' else W2_END
    verdict = ('超时完成' if hhmm(log[3]) > end else '窗口内') + (f'/{log[5]}' if log[5] else '')
    promo_s = log[1] + ('（补停）' if seq == 10 else '')
    ws.append([seq, f'{CMD}-{seq:02d}', l[1], l[2], l[3], l[4], l[5], l[6], l[8],
               log[0], l[9], promo_s, log[2], log[3], log[4], verdict])
ws.append(['合计', '—', '—', f'{n_list}个（召回{recall_n}+合规{comp_n}）', '—', '—', '—', '—',
           total_stock, '17/17完成', promo_total, '22/22已暂停（1个补停）', '—', '—', '—',
           f'停用{n_list}/{n_list}；窗内{len(in_win)}/{n_list}'])
autowidth(ws, [6, 20, 12, 20, 10, 16, 7, 10, 12, 18, 10, 24, 18, 18, 18, 20])
wrap_all(ws, ws.max_row - len(LISTINGS) - 1 + 1)

ws2 = wb.create_sheet('波次时效核验')
write_title(ws2, '棉朵BloomBaby · 复核报告 · 波次时效核验（计划vs实际，窗口判定=平台回执落窗）', 8)
ws2.append([])
hdr2 = ['阶段', '计划窗口(UTC)', '本地窗口', '覆盖渠道/listing数', '实际完成(UTC)', 'SLA达成', '偏差']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
rows2 = [
 ['T-1 前置冻结', '2026-01-08 18:00前', '各站点同日', f'5渠道/{n_list}', '库存冻结17/17于15:12-17:40完成；推广22单元21个T-1前完成，1个执行期09:12补停', '库存达成；推广1项延迟', 'EX-02 SP广告组同步延迟'],
 ['W1 欧洲波', '01:00-03:00', W1_LOCAL, f'AMZ-EU+SHOP-EU/{len(w1_list)}', '停用提交01:12-02:30；回执01:19-02:41；核验01:26-02:55', '8/8窗口内达成', 'EX-04 API超时重试成功（窗内）'],
 ['W2 美洲波', '07:00-09:30', W2_LOCAL, f'AMZ-US+TTS-US+SHOP-US/{len(w2_list)}', '停用提交07:08-08:55；回执07:16-09:55；核验07:25-09:58', '8/9窗口内', 'EX-01 TTS-M回执09:55超窗+25min'],
 ['V1 首轮扫描', '2026-01-09 15:30', '—', f'5渠道/{scan_total}点位', '15:30-16:40完成102点位', '达成', f'命中{len(hit_rows)}点位（平台内{len(plat_hits)}+站外{len(off_hits)}）'],
 ['V2 复核', '2026-01-10 09:30', '—', f'命中{len(hit_rows)}点位+保护抽检{len(GUARDS)}', '09:30-10:20完成', '达成', f'平台内清零{len(t24_cleared)}/残留{len(t24_resid)}升级；站外{len(off_hits)}外部跟踪'],
]
for r in rows2:
    ws2.append(r)
autowidth(ws2, [14, 22, 32, 24, 60, 24, 44])
wrap_all(ws2, ws2.max_row - len(rows2) + 1)

ws3 = wb.create_sheet('残余曝光复核')
write_title(ws3, '棉朵BloomBaby · 复核报告 · 残余曝光复核（XC-05/06，T+6h命中→处置→T+24h复核）', 9)
ws3.append([])
hdr3 = ['序号', 'SKU', '渠道', 'ListingID', '点位', 'T+6h命中详情', '处置动作', 'T+24h复核结果', '复核状态']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
for j, (seq, pid, detail, act, res, st) in enumerate(HITS, 1):
    l = LST[seq]
    pname = dict((p[0], p[1]) for p in POINTS)[pid]
    ws3.append([j, l[1], l[3], l[4], f'{pid} {pname}', detail, act, res, st])
for g in GUARDS:
    ws3.append(['—', g[0], g[2], g[3], '在售保护抽检', '非涉范围SKU抽检', '确认正常在售', '正常在售，无错杀', '通过'])
ws3.append([])
for srow in [
 ['汇总-点位', f'扫描{scan_total}点位=17 listing×6点位', '命中', len(hit_rows), '—',
  f'平台内{len(plat_hits)}（P1索引{hit_by_ptype["P1"]}/P3广告挂链{hit_by_ptype["P3"]}/P5缓存{hit_by_ptype["P5"]}）+站外{len(off_hits)}（P6快照）', '—', '—', '—'],
 ['汇总-清零', '平台内清零率', '—', '—', '—',
  f'{len(t24_cleared)}/{len(plat_hits)}={len(t24_cleared)/len(plat_hits)*100:.1f}%', '残留1个升级工单WK-0110-01（48h SLA）', '站外2个提交Google移除转外部跟踪', '跟踪中'],
]:
    ws3.append(srow)
autowidth(ws3, [8, 12, 10, 16, 20, 50, 28, 52, 10])
wrap_all(ws3, ws3.max_row - len(HITS) - len(GUARDS) - 2 + 1)

ws4 = wb.create_sheet('异常与升级清单')
write_title(ws4, '棉朵BloomBaby · 复核报告 · 异常与升级清单（XC-07分级）', 6)
ws4.append([])
hdr4 = ['异常码', '类型/分级', '现象', '处置与复核', '跟踪时限', '闭环状态']
ws4.append(hdr4); style_header(ws4, ws4.max_row, len(hdr4))
ddl_map = {'EX-01': '—（偏差记录）', 'EX-02': '—（执行期补停+T+24h复核）', 'EX-03': '48h SLA（2026-01-12 15:30 UTC前）', 'EX-04': '—（窗口内闭环）'}
for code, (typ, ph, act, st) in EXC.items():
    ws4.append([code, typ, ph, act, ddl_map[code], st])
ws4.append([])
ws4.append(['汇总', f'异常{ex_total}项', f'闭环{ex_closed}/跟踪{ex_total - ex_closed}', '错杀=0（在售保护抽检2项正常）', '—', '—'])
autowidth(ws4, [9, 18, 62, 66, 30, 10])
wrap_all(ws4, ws4.max_row - len(EXC) - 2 + 1)

ws5 = wb.create_sheet('口径说明')
ws5.append(['说明项', '内容']); style_header(ws5, 1, 2)
for a, b in [
 ('范围口径', f'指令{CMD}覆盖{n_list}个listing=召回线{recall_n}（{EV_RECALL}，NB-DB02批次RK-20260105-01）+合规线{comp_n}（{EV_COMP}，EU GPSR RP缺失）；W1={len(w1_list)}、W2={len(w2_list)}；在售保护NB-DB01-S/NB-DB03-M抽检无错杀'),
 ('窗口口径', f'波次窗口以UTC为准：W1={W1_UTC}（{W1_LOCAL}）；W2={W2_UTC}（{W2_LOCAL}）；窗口判定以平台回执落窗为准，回执晚于窗终=超时完成（TTS-M +{over_min}min）'),
 ('前置口径', f'T-1截止{T1_UTC}：库存冻结{n_list}/{n_list}合计{total_stock}件（FBA欧洲539+FBA美西440+德国海外仓75+美东海外仓245）；推广单元{promo_total}个、T-1完成{promo_t1_done}个、执行期补停1个'),
 ('清零口径', f'残余扫描每listing 6点位（平台内P1~P5+站外P6）共{scan_total}个；T+6h命中{len(hit_rows)}（平台内{len(plat_hits)}+站外{len(off_hits)}）；平台内清零率={len(t24_cleared)}/{len(plat_hits)}={len(t24_cleared)/len(plat_hits)*100:.1f}%（1个升级WK-0110-01）；站外快照提交移除后转外部跟踪不计入清零率'),
 ('异常口径', f'XC-07分级：偏差记录（EX-01/EX-04）不阻塞、执行缺口补处置（EX-02）、残留升级48h SLA（EX-03）；闭环{ex_closed}/{ex_total}'),
 ('改进建议', '①TTS渠道停用申请前移30min预留"审核中"缓冲；②达人挂链清单纳入前置解除项（T-1解除后再停用）；③新listing上线前预清站外快照/索引；④SP广告组暂停状态纳入T-1核验清单'),
 ('复算索引', 'listing级数据→附件04；指令范围与库存/推广计数→附件01；时区与仓对应→附件02；排期与XC-01~08→附件03；扫描点位与两轮结果→附件05'),
]:
    ws5.append([a, b])
autowidth(ws5, [14, 115]); wrap_all(ws5, 2)
wb.save(os.path.join(DEL, '跨境多渠道分波次下架执行复核报告.xlsx')); print('deliverable done')

# ============ stats.json（关键数字自洽证据） ============
stats = dict(
    cmd=CMD, events=[EV_RECALL, EV_COMP], base_date=BASE_DATE,
    listings=n_list, recall_n=recall_n, comp_n=comp_n,
    wave={'W1': len(w1_list), 'W2': len(w2_list)},
    wave_utc={'W1': W1_UTC, 'W2': W2_UTC},
    frozen_total=total_stock,
    frozen_by_wh=dict(wh_sum), frozen_by_ch=dict(ch_stock),
    promo_units=promo_total, promo_t1_done=promo_t1_done, promo_delayed=1,
    exec_done=n_list, exec_in_window=len(in_win), exec_overdue=len(overdue),
    overdue_min=over_min,
    scan_points_total=scan_total, scan_per_listing=len(POINTS),
    t6_hits=len(hit_rows), t6_platform_hits=len(plat_hits), t6_offsite_hits=len(off_hits),
    hits_by_point=hit_by_ptype,
    t24_platform_cleared=len(t24_cleared), t24_platform_residual=len(t24_resid),
    t24_offsite_tracking=len(off_hits),
    platform_clear_rate=round(len(t24_cleared) / len(plat_hits) * 100, 1),
    guard_checks=len(GUARDS), guard_kill=0,
    exceptions=ex_total, ex_closed=ex_closed, ex_tracking=ex_total - ex_closed,
    workorder='WK-0110-01',
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
