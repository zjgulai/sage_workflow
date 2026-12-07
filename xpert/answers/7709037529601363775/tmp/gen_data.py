#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037529601363775 验证店铺页面链路（P2 meta_hit=false）
# 场景：棉朵BloomBaby双11大促会场首页性能压测（加载时长/接口成功率/降级链路）；关键数字均机械重算。
import json
import os
import sys
from collections import OrderedDict

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

BRAND = '棉朵BloomBaby'
PAGE_VERSION = 'PV-2026-1111-R3'
PAGE_NAME = '官方商城App与微信H5双11大促会场首页'
TEST_WINDOW = '2026-10-21~10-24'
REPORT_DATE = '2026-10-25'

# 验收阈值（附件05口径，交付物引用同一组常量）
TH_FIRST = 2500      # P75首屏 ms
TH_LCP = 3000        # LCP P75 ms
TH_TTI = 4000        # TTI P75 ms
TH_ERR = 0.5         # 页面错误率 %
TH_ACHIEVE = 95.0    # 负载达成率下限 %

# 接口SLA（按优先级）
SLA = {'P0': (99.90, 800), 'P1': (99.50, 1200), 'P2': (99.00, 2000)}

# ============ 附件01 页面楼层与资源清单 ============
# 字段：楼层ID、名称、类型、转化目标、移动端约束、是否首屏、图片、JS、动态接口数、数据来源
FLOORS = [
    ('F1', '顶部搜索与导航', '动态接口', '搜索发起率≥12%', '移动端吸顶高度≤64px，键盘弹出不遮挡内容', '是', 2, 1, 1, '搜索联想+导航配置'),
    ('F2', '大促主视觉Banner', '静态CDN', 'Banner CTR≥4.5%', '单图适配，禁自动轮播，作为LCP候选', '是', 3, 0, 0, 'CDN静态资源'),
    ('F3', '券与福利中心', '动态接口', '领券率≥18%', '券面图懒加载+骨架屏，券状态实时刷新', '是', 6, 2, 2, '优惠券列表+会员等级'),
    ('F4', '品类金刚区', '动态接口', '品类点击率≥9%', '10宫格一屏展示，icon懒加载', '是', 8, 1, 1, '品类金刚区配置'),
    ('F5', '限时秒杀楼层', '动态接口', '秒杀点击率≥15%，库存刷新≤30s', '倒计时+进度条，库存接口独立容错', '是', 12, 3, 3, '秒杀场次/商品/库存'),
    ('F6', '新品首发', '动态接口', '新品点击率≥6%', '双列卡片瀑布流', '否（懒加载）', 10, 2, 1, '新品首发列表'),
    ('F7', '智能推荐瀑布流', '动态接口', '商品点击→加购漏斗', '无限滚动，曝光埋点异步不上报阻塞', '否', 24, 3, 2, '推荐feed+曝光埋点'),
    ('F8', '直播与内容专区', '动态接口', '内容点击率≥5%', '直播卡片+内容feed混排', '否', 6, 1, 2, '直播列表+内容专区'),
    ('G1', '页面级公共组件', '动态接口', '全局角标与埋点', '异步加载，不阻塞首屏', '—', 0, 2, 2, '页面会场配置+购物车角标'),
]
FIRST_IDS = {'F1', 'F2', 'F3', 'F4', 'F5'}
TOT_IMG = sum(f[6] for f in FLOORS)
TOT_JS = sum(f[7] for f in FLOORS)
TOT_API = sum(f[8] for f in FLOORS)
FS_IMG = sum(f[6] for f in FLOORS if f[0] in FIRST_IDS)
FS_JS = sum(f[7] for f in FLOORS if f[0] in FIRST_IDS)
FS_API = sum(f[8] for f in FLOORS if f[0] in FIRST_IDS)

# ============ 附件02 压测场景与负载模型 ============
# 字段：场景ID、名称、业务背景、峰值页面QPS、平均QPS系数、时长s、并发VU、爬坡、实测PV、FCP、首屏、LCP、TTI、错误率、降级后(首屏,LCP,TTI,错误率)
SCEN = [
    ('SCN-A', '基线日常晚高峰', '非大促日常18-20点流量', 300, 0.50, 600, 1200, '线性爬坡5min',
     88400, 980, 1850, 2240, 2980, 0.02, None),
    ('SCN-B', '大促常态高峰', '双11预热日20-22点（1.5×预期峰值）', 2000, 0.70, 1800, 16000, '阶梯爬坡10min',
     2441000, 1120, 2420, 2890, 3650, 0.28, None),
    ('SCN-C', '秒杀尖峰', '11-11 20:00整点秒杀瞬时（3.2×预期峰值）', 8000, 0.45, 300, 40000, '1min瞬时爬坡',
     1052000, 1680, 4150, 5080, 6210, 2.10, (2460, 2890, 3380, 0.44)),
    ('SCN-D', '降级恢复验证', 'SCN-C后持续高压+全接口30%超时注入段', 3000, 0.60, 900, 20000, '阶梯爬坡8min',
     1548000, 1420, 3860, 4520, 5400, 1.15, (2380, 2860, 3300, 0.42)),
]
PAGE_PEAK_QPS_B = 2000  # SCN-B 峰值页面QPS，接口QPS推导基准


def plan_pv(s):
    return s[3] * s[4] * s[5]


def achieve_pct(s):
    return round(s[8] / plan_pv(s) * 100 + 1e-9, 1)


def perf_verdict(first, lcp, tti, err):
    ok = first <= TH_FIRST and lcp <= TH_LCP and tti <= TH_TTI and err <= TH_ERR
    return '通过' if ok else '不通过'


SCEN_ROWS = []
for s in SCEN:
    sid, name, bg, qps, coeff, dur, vu, ramp, mpv, fcp, first, lcp, tti, err, post = s
    v_pre = perf_verdict(first, lcp, tti, err)
    v_post = perf_verdict(*post[:3], post[3]) if post else '—'
    SCEN_ROWS.append(OrderedDict([
        ('id', sid), ('name', name), ('bg', bg), ('peak_qps', qps), ('coeff', coeff), ('dur', dur),
        ('vu', vu), ('ramp', ramp), ('plan_pv', plan_pv(s)), ('measured_pv', mpv),
        ('achieve', achieve_pct(s)), ('fcp', fcp), ('first', first), ('lcp', lcp), ('tti', tti),
        ('err', err), ('verdict_pre', v_pre), ('post', post), ('verdict_post', v_post),
    ]))

# ============ 附件03 接口清单与压测结果（SCN-B 峰值窗口300s）============
# 字段：接口ID、名称、所属楼层、优先级、触发系数、实测成功率%、P50、P95、P99、SLA_P99、备注
APIS = [
    ('API-01', '页面会场配置 home/config', 'G1', 'P0', 1.00, 99.99, 45, 120, 210, '页面骨架'),
    ('API-02', '搜索联想 search/suggest', 'F1', 'P1', 0.15, 99.97, 38, 95, 180, ''),
    ('API-03', '优惠券列表 coupons', 'F3', 'P0', 0.70, 99.96, 62, 210, 460, ''),
    ('API-04', '会员等级权益 user/level', 'F3', 'P1', 0.45, 99.94, 55, 180, 390, ''),
    ('API-05', '品类金刚区 categories', 'F4', 'P1', 0.60, 99.98, 40, 110, 240, ''),
    ('API-06', '秒杀场次 seckill/session', 'F5', 'P0', 1.00, 99.95, 58, 190, 410, ''),
    ('API-07', '秒杀商品 seckill/sku', 'F5', 'P0', 0.80, 99.90, 85, 320, 780, ''),
    ('API-08', '秒杀库存 seckill/stock', 'F5', 'P0', 1.20, 99.82, 120, 680, 1450, '热点key缓存穿透+DB连接池排队'),
    ('API-09', '新品首发 new/arrival', 'F6', 'P1', 0.40, 99.96, 66, 240, 520, ''),
    ('API-10', '推荐瀑布流 recommend/feed', 'F7', 'P1', 0.80, 99.35, 95, 450, 980, '推荐服务超时重试放大'),
    ('API-11', '曝光埋点 recommend/exposure', 'F7', 'P2', 1.60, 99.10, 30, 150, 420, '异步埋点容错豁免'),
    ('API-12', '直播列表 live/list', 'F8', 'P2', 0.35, 99.92, 70, 260, 610, ''),
    ('API-13', '内容专区 content/feeds', 'F8', 'P2', 0.35, 99.90, 64, 230, 560, ''),
    ('API-14', '购物车角标 cart/badge', 'G1', 'P1', 0.25, 99.98, 42, 130, 280, ''),
]
WINDOW_S = 300
API_ROWS = []
for aid, name, floor, pri, coeff, rate, p50, p95, p99, note in APIS:
    qps = int(round(PAGE_PEAK_QPS_B * coeff))
    req = qps * WINDOW_S
    succ = int(round(req * rate / 100))
    fail = req - succ
    sla_rate, sla_p99 = SLA[pri]
    rate_ok = rate >= sla_rate
    p99_ok = p99 <= sla_p99
    verdict = '达标' if (rate_ok and p99_ok) else ('成功率不达标' if not rate_ok and p99_ok else ('P99不达标' if rate_ok else '双项不达标'))
    API_ROWS.append(OrderedDict([
        ('id', aid), ('name', name), ('floor', floor), ('pri', pri), ('coeff', coeff), ('qps', qps),
        ('req', req), ('succ', succ), ('fail', fail), ('rate', rate), ('p50', p50), ('p95', p95),
        ('p99', p99), ('sla_rate', sla_rate), ('sla_p99', sla_p99), ('rate_ok', rate_ok),
        ('p99_ok', p99_ok), ('verdict', verdict), ('note', note),
    ]))

API_COEFF_SUM = round(sum(a[4] for a in APIS), 2)
API_PEAK_QPS = int(round(PAGE_PEAK_QPS_B * API_COEFF_SUM))
TOTAL_REQ = sum(r['req'] for r in API_ROWS)
TOTAL_SUCC = sum(r['succ'] for r in API_ROWS)
TOTAL_FAIL = TOTAL_REQ - TOTAL_SUCC
WEIGHTED_RATE = round(TOTAL_SUCC / TOTAL_REQ * 100, 2)
PASS_CNT = sum(1 for r in API_ROWS if r['verdict'] == '达标')
FAIL_APIS = [r['name'] for r in API_ROWS if r['verdict'] != '达标']
PRI_PASS = {p: sum(1 for r in API_ROWS if r['pri'] == p and r['verdict'] == '达标') for p in ('P0', 'P1', 'P2')}
PRI_TOT = {p: sum(1 for r in API_ROWS if r['pri'] == p) for p in ('P0', 'P1', 'P2')}

# ============ 附件04 降级链路预案 ============
DEG_LEVELS = [
    ('L0', '正常全量', '全部楼层实时接口', '—', '—', '无感知', '压测全程监控基线'),
    ('L1', '轻度降级·非核心静态化', 'live/list、content/feeds、recommend/feed、recommend/exposure、search/suggest切T-10min CDN静态快照',
     '任一P0接口P99>1.5s持续60s，或任一P1接口成功率<99%持续120s', '指标回落持续300s且人工确认',
     '非核心楼层展示T-10min快照，核心功能无感', 'SCN-C实测触发'),
    ('L2', '中度降级·核心快照', 'coupons/seckill/categories/new-arrival切T-5min静态快照；库存显示“库存紧张”不实时；领券走队列',
     '页面整体成功率<99%或P99>3s持续120s，或L1持续>10min未恢复', '指标回升持续300s+人工确认',
     '券/秒杀可浏览可领（队列），库存非实时', 'SCN-C实测触发'),
    ('L3', '重度降级·静态兜底+排队', '全静态页面+核心动作（搜索/会场导航）可用+排队提示',
     '成功率<95%或P99>5s持续300s', '全量压测复测通过后人工恢复', '排队页/静态会场', '预案演练验证'),
    ('L4', '人工熔断', '全站维护页', '数据正确性风险（脏数据/资损）或L3持续>15min', '人工双签恢复', '维护提示页', '预案演练验证'),
]
DEG_RULES = [
    ('L1触发评估', '监控窗口60s/120s滑动判定；触发后30s内完成人工复核，复核通过即切换；切换时延要求≤60s'),
    ('L1恢复', '触发指标连续300s回落至阈值内且值班SRE确认后恢复；恢复不重启已缓存快照，直接回实时接口'),
    ('L2触发评估', '整体成功率/P99由页面聚合监控每30s采样；L1生效后10min未恢复自动升级评估L2；切换时延要求≤120s'),
    ('L2恢复', '指标回升持续300s+人工确认；恢复顺序L2→L1→L0，每级独立确认，防止抖动反复'),
    ('L3/L4', 'L3切换≤300s；L4需质量+运营双签，仅在资损或数据正确性风险时启用，恢复必须演练验证'),
]
DEG_EVENTS = [
    ('EVT-01', 'SCN-C', '2026-11-11 20:00:00', '秒杀尖峰到达，seckill/stock P99升至4,200ms，页面错误率开始爬升'),
    ('EVT-02', 'SCN-C', '20:00:58', 'L1触发规则命中：P0接口P99>1.5s持续60s，进入人工复核'),
    ('EVT-03', 'SCN-C', '20:01:40', 'L1生效，切换耗时42s：非核心楼层切T-10min静态快照'),
    ('EVT-04', 'SCN-C', '20:11:23', '页面整体成功率98.6%<99%持续120s，L2触发规则命中'),
    ('EVT-05', 'SCN-C', '20:12:18', 'L2生效，切换耗时55s：核心楼层切T-5min快照，库存显示“库存紧张”'),
    ('EVT-06', 'SCN-C', '20:12:18~20:29:59', '降级态P75首屏2,460ms、LCP 2,890ms、错误率0.44%，恢复至阈值内'),
    ('EVT-07', 'SCN-D', '2026-10-24 14:32:10', '注入全接口30%超时，页面整体成功率降至97.8%，L2规则命中'),
    ('EVT-08', 'SCN-D', '14:32:57', 'L2切换完成，耗时47s（复用SCN-C预案路径）'),
    ('EVT-09', 'SCN-D', '14:35:45', '注入停止指标回升；14:38:33完成L2→L1恢复，耗时168s'),
    ('EVT-10', 'SCN-D', '14:42:19', 'L1→L0恢复完成，恢复确认186s；恢复后P75首屏2,380ms、错误率0.42%'),
]

# ============ 附件05 异常注入与验收标准 ============
INJ_CASES = [
    ('CI-01', 'home/config接口', '5xx错误率注入15%', 'SCN-B', '180s',
     '页面骨架屏3s超时后走L1兜底配置', '首页可打开，楼层骨架≤3s，配置接口失败不白屏',
     '首页可用，骨架2.4s出现兜底', '通过'),
    ('CI-02', 'seckill/stock接口', 'P99延迟注入至9s超时', 'SCN-C', '120s',
     '秒杀楼层独立容错显示“手慢了”兜底，其他楼层不受影响', 'F5降级卡片≤2s出现，F3券/F6新品正常',
     'F5兜底1.6s出现，其他楼层正常', '通过'),
    ('CI-03', 'recommend/feed接口', 'TCP连接重置注入', 'SCN-B', '300s',
     'F7切热销榜静态快照兜底', 'F7有商品内容，瀑布流可滚动',
     '静态榜单正常渲染', '通过'),
    ('CI-04', 'coupons接口', '429限流注入（成功率降至92%）', 'SCN-C', '150s',
     '领券按钮置灰+排队提示，重试指数退避，无重复扣券', '无资损记录，重试≤3次退避',
     '资损0，但重试策略触发过快需优化', '整改'),
    ('CI-05', 'categories接口', '脏数据注入（负库存/空品类）', 'SCN-B', '120s',
     '数据校验层拦截，回退默认品类配置', '页面不白屏，脏数据不展示',
     '校验拦截生效', '通过'),
    ('CI-06', 'CDN图片域名', '15%图片404注入', 'SCN-B', '240s',
     '占位图+懒加载重试2次', 'LCP劣化≤1s，布局不抖动（CLS≤0.1）',
     'LCP+0.6s，CLS 0.04', '通过'),
    ('CI-07', 'recommend/exposure埋点', '全量失败注入', 'SCN-B', '300s',
     '异步容错：埋点失败不阻断页面与转化动作', '页面功能完整，曝光数据缺失可接受',
     '页面无感知，仅埋点缺失', '通过'),
    ('CI-08', 'DB主从延迟', '只读接口延迟+500ms注入', 'SCN-B', '300s',
     '只读流量自动走从库', 'P99劣化≤200ms',
     'P99+120ms', '通过'),
    ('CI-09', '全接口超时率', '30%请求超时注入（全接口）', 'SCN-D', '300s',
     '整体成功率跌破99%触发L2静态快照', '降级切换≤120s，核心路径（浏览/领券）可用',
     'L2于47s切换完成', '通过'),
    ('CI-10', '库存展示不一致', '展示库存10/实际0注入', 'SCN-C', '60s',
     '下单侧二次库存校验拦截，不产生超卖', '拦截率100%，无资损',
     '全部拦截，无资损', '通过'),
]
ACCEPT = [
    ('页面性能', 'P75首屏加载', '≤2,500ms', 'SCN-A/B/C/D分别判定', 'B 2,420通过；C 4,150不通过（降级后2,460）；D恢复后2,380', '有条件'),
    ('页面性能', 'LCP P75', '≤3,000ms', '同上', 'C 5,080不通过（降级后2,890）', '有条件'),
    ('页面性能', '页面错误率', '≤0.5%', '全场景', 'C 2.10%不通过（降级后0.44%）', '有条件'),
    ('接口SLA', 'P0成功率/P99', '≥99.9%/≤800ms', '5个P0接口', 'stock成功率99.82%+P99 1,450ms双项不达标', '不通过→整改'),
    ('接口SLA', 'P1成功率/P99', '≥99.5%/≤1,200ms', '6个P1接口', 'feed成功率99.35%不达标', '不通过→整改'),
    ('接口SLA', 'P2成功率/P99', '≥99.0%/≤2,000ms', '3个P2接口（异步豁免阻断）', '全部达标', '通过'),
    ('降级链路', 'L1/L2切换时延', '≤60s/≤120s', 'SCN-C/D实测', '42s/55s/47s达标', '通过'),
    ('降级链路', '恢复确认', '≤300s', 'SCN-D实测', '168s/186s达标', '通过'),
    ('移动端', '真机首屏/弱网首屏', '≤3,000ms/≤5,000ms（4G 1.6Mbps）', 'iOS+Android各2机型', '2,860/4,720达标', '通过'),
    ('注入用例', '注入用例通过率', '≥9/10且核心用例全过', 'CI-01~10', '9通过+1整改', '有条件'),
]
RELEASE = [
    ('放行结论', '有条件通过', '2026-10-25出具'),
    ('附加条件1', '10-27前修复seckill/stock缓存穿透与recommend/feed降级兜底并复测达标', '技术质量+后端SRE'),
    ('附加条件2', '10-28大促演练签字启用L1/L2预案并完成值守表', '产品+运营+SRE'),
    ('附加条件3', '大促期间监控阈值：P0接口P99>800ms告警、页面错误率>1%升级、整体成功率<99%自动评估L2', 'SRE值守'),
    ('复测计划', '2026-10-28 14:00-17:00 SCN-B+C复测，覆盖stock热点与feed降级路径', '压测团队'),
    ('容量水位结论', 'SCN-B常态可承载（首屏2,420ms）；SCN-C尖峰依赖L1/L2降级预案兜底', '技术质量'),
]

# ============ 机械勾稽断言 ============
assert TOT_IMG == 71 and TOT_JS == 15 and TOT_API == 14
assert FS_IMG == 31 and FS_JS == 7 and FS_API == 7
assert len(SCEN) == 4 and len(API_ROWS) == 14 and len(INJ_CASES) == 10
assert API_COEFF_SUM == 9.65 and API_PEAK_QPS == 19300 and TOTAL_REQ == 5790000
assert sum(r['qps'] for r in API_ROWS) == 19300
for sid, plan in [('SCN-A', 90000), ('SCN-B', 2520000), ('SCN-C', 1080000), ('SCN-D', 1620000)]:
    row = next(r for r in SCEN_ROWS if r['id'] == sid)
    assert row['plan_pv'] == plan, (sid, row['plan_pv'])
assert PASS_CNT == 12 and len(FAIL_APIS) == 2
assert FAIL_APIS == ['秒杀库存 seckill/stock', '推荐瀑布流 recommend/feed']
assert PRI_PASS == {'P0': 4, 'P1': 5, 'P2': 3} and PRI_TOT == {'P0': 5, 'P1': 6, 'P2': 3}
assert WEIGHTED_RATE == 99.74
assert sum(1 for c in INJ_CASES if c[8] == '通过') == 9


def r2(x):
    return round(x + 1e-9, 2)


def pct1(a, b):
    return round(a / b * 100 + 1e-9, 1)


def fill_sheet(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    ws.append([])
    ws.append(headers)
    style_header(ws, ws.max_row, len(headers))
    for row in rows:
        ws.append(list(row))
    autowidth(ws, widths)
    wrap_all(ws, 3)


def kv_sheet(ws, title, rows):
    fill_sheet(ws, title, ['项目', '内容'], rows, [18, 120])


def save(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print('written:', name)
    return path


# ============ 附件01 页面楼层与资源清单 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '楼层资源清单'
floor_rows = [(f[0], f[1], f[2], f[3], f[4], f[5], f[6], f[7], f[8], f[9]) for f in FLOORS]
floor_rows.append(('合计', '8楼层+1公共组件', '', '', '', '', TOT_IMG, TOT_JS, TOT_API, ''))
floor_rows.append(('首屏F1~F5', '首屏楼层', '', '', '', '', FS_IMG, FS_JS, FS_API, ''))
fill_sheet(ws, f'{BRAND} · 附件01 {PAGE_NAME}楼层与资源清单（{PAGE_VERSION}）',
           ['楼层ID', '楼层名称', '类型', '转化目标', '移动端优先约束', '首屏', '图片数', 'JS数', '动态接口数', '数据来源'],
           floor_rows, [9, 20, 10, 26, 44, 9, 9, 8, 11, 30])
ws = wb.create_sheet('首屏预算与系数')
kv_sheet(ws, '首屏资源预算与接口调用系数', [
    ('页面版本', f'{PAGE_NAME}（{PAGE_VERSION}），测试窗口{TEST_WINDOW}，报告日{REPORT_DATE}'),
    ('资源合计', f'图片{TOT_IMG}张、JS {TOT_JS}个、动态接口{TOT_API}个'),
    ('首屏合计', f'F1~F5图片{FS_IMG}张（占{pct1(FS_IMG, TOT_IMG)}%）、JS {FS_JS}个（占{pct1(FS_JS, TOT_JS)}%）、接口{FS_API}个（占{pct1(FS_API, TOT_API)}%）'),
    ('首屏口径', '首屏=F1顶部搜索导航+F2主视觉Banner+F3券福利+F4品类金刚区+F5秒杀楼层；F6~F8非首屏懒加载'),
    ('接口调用系数', f'每PV平均触发接口{API_COEFF_SUM}个（页面QPS {PAGE_PEAK_QPS_B}时对应接口峰值QPS {API_PEAK_QPS}）'),
    ('移动端约束总则', '移动端优先：首屏资源克制、图片懒加载、非首屏楼层滚动加载、埋点异步不上报阻塞、库存接口独立容错'),
])
ws = wb.create_sheet('移动端约束明细')
fill_sheet(ws, '逐楼层移动端优先约束与转化目标',
           ['楼层ID', '楼层名称', '转化目标', '移动端优先约束'],
           [(f[0], f[1], f[3], f[4]) for f in FLOORS], [9, 20, 34, 66])
save(wb, ATT, '附件01_页面楼层与资源清单.xlsx')

# ============ 附件02 压测场景与负载模型 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '压测场景'
rows = [(r['id'], r['name'], r['bg'], r['peak_qps'], r['coeff'], r['dur'], r['vu'], r['ramp'],
         r['plan_pv'], r['measured_pv'], f"{r['achieve']}%", r['verdict_pre']) for r in SCEN_ROWS]
rows.append(('合计', '4场景', '', '', '', '', '', '', sum(r['plan_pv'] for r in SCEN_ROWS),
             sum(r['measured_pv'] for r in SCEN_ROWS),
             f"{pct1(sum(r['measured_pv'] for r in SCEN_ROWS), sum(r['plan_pv'] for r in SCEN_ROWS))}%", ''))
fill_sheet(ws, f'{BRAND} · 附件02 {PAGE_NAME}压测场景与负载模型（{PAGE_VERSION}）',
           ['场景ID', '场景名称', '业务背景', '峰值页面QPS', '平均QPS系数', '持续时长(s)', '并发VU', '爬坡方式',
            '计划PV', '实测PV', '达成率', '负载判定'], rows,
           [9, 16, 40, 13, 12, 11, 10, 14, 13, 13, 9, 10])
ws = wb.create_sheet('页面性能实测')
rows = [(r['id'], r['name'], r['fcp'], r['first'], r['lcp'], r['tti'], r['err'],
         perf_verdict(r['first'], r['lcp'], r['tti'], r['err']),
         f"{r['post'][0]}/{r['post'][1]}/{r['post'][2]}/{r['post'][3]}%" if r['post'] else '—',
         r['verdict_post']) for r in SCEN_ROWS]
fill_sheet(ws, '页面加载性能实测（P75口径，ms/错误率%）',
           ['场景ID', '场景名称', 'FCP P75', '首屏P75', 'LCP P75', 'TTI P75', '页面错误率%', '降级前判定', '降级后首屏/LCP/TTI/错误率', '降级后判定'],
           rows, [9, 16, 11, 11, 11, 11, 13, 11, 34, 11])
ws = wb.create_sheet('阈值与有效性')
kv_sheet(ws, '验收阈值与负载有效性口径', [
    ('首屏阈值', f'P75首屏≤{TH_FIRST}ms；LCP P75≤{TH_LCP}ms；TTI P75≤{TH_TTI}ms；页面错误率≤{TH_ERR}%'),
    ('负载有效性', f'计划PV=峰值QPS×平均QPS系数×持续时长；达成率=实测PV/计划PV，≥{TH_ACHIEVE}%判负载有效'),
    ('实测环境', '预发压测集群（生产同构）+移动端真机（iOS/Android各2机型）+CDN生产链路'),
    ('降级口径', 'SCN-C/D的“降级后/恢复后”指标为降级链路生效后的独立采样窗口，与降级前分开判定'),
])
save(wb, ATT, '附件02_压测场景与负载模型.xlsx')

# ============ 附件03 接口清单与压测结果 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '接口压测结果'
rows = [(r['id'], r['name'], r['floor'], r['pri'], r['coeff'], r['qps'], r['req'], r['succ'], r['fail'],
         f"{r['rate']}%", r['p50'], r['p95'], r['p99'], f"{r['sla_rate']}%/{r['sla_p99']}ms", r['verdict'], r['note'])
        for r in API_ROWS]
fill_sheet(ws, f'{BRAND} · 附件03 {PAGE_NAME}接口压测结果（SCN-B峰值窗口{WINDOW_S}s，{PAGE_VERSION}）',
           ['接口ID', '接口名称', '所属楼层', '优先级', '触发系数', '目标QPS', '请求数', '成功数', '失败数',
            '成功率', 'P50(ms)', 'P95(ms)', 'P99(ms)', 'SLA(成功率/P99)', '判定', '备注'],
           rows, [9, 32, 9, 8, 10, 9, 11, 11, 10, 9, 10, 10, 10, 16, 12, 30])
ws = wb.create_sheet('汇总与不达标')
kv_sheet(ws, '接口压测汇总与不达标清单', [
    ('采样窗口', f'SCN-B大促常态峰值窗口{WINDOW_S}s，页面峰值QPS {PAGE_PEAK_QPS_B}'),
    ('接口峰值QPS', f'Σ触发系数{API_COEFF_SUM}×{PAGE_PEAK_QPS_B}={API_PEAK_QPS} QPS'),
    ('总请求', f'{API_PEAK_QPS}×{WINDOW_S}={TOTAL_REQ:,}请求；成功{TOTAL_SUCC:,}、失败{TOTAL_FAIL:,}'),
    ('加权成功率', f'{TOTAL_SUCC:,}/{TOTAL_REQ:,}={WEIGHTED_RATE}%'),
    ('P0达标', f'{PRI_PASS["P0"]}/{PRI_TOT["P0"]}：home/config、coupons、seckill/session、seckill/sku达标'),
    ('P1达标', f'{PRI_PASS["P1"]}/{PRI_TOT["P1"]}：recommend/feed成功率99.35%<99.5%不达标，其余5个达标'),
    ('P2达标', f'{PRI_PASS["P2"]}/{PRI_TOT["P2"]}：全部达标；recommend/exposure异步埋点按容错口径豁免阻断判定'),
    ('不达标清单', '①秒杀库存seckill/stock：P99=1,450ms>800ms且成功率99.82%<99.9%（根因方向：库存热点key缓存穿透+DB连接池排队）；②推荐瀑布流recommend/feed：成功率99.35%<99.5%（根因方向：推荐服务超时重试放大）'),
    ('合计', f'{PASS_CNT}/{len(API_ROWS)}接口达标'),
])
save(wb, ATT, '附件03_接口清单与压测结果.xlsx')

# ============ 附件04 降级链路预案 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '降级层级预案'
fill_sheet(ws, f'{BRAND} · 附件04 {PAGE_NAME}降级链路预案（{PAGE_VERSION}）',
           ['层级', '名称', '降级范围', '触发条件', '恢复条件', '用户感知', '验证状态'], DEG_LEVELS,
           [7, 20, 66, 52, 34, 40, 16])
ws = wb.create_sheet('触发与恢复规则')
fill_sheet(ws, '降级触发评估与恢复规则', ['规则项', '内容'], DEG_RULES, [16, 120])
ws = wb.create_sheet('验证方式')
fill_sheet(ws, '各级降级验证方式', ['层级', '验证方式', '证据'],
           [('L0', 'SCN-A/B全程监控基线', '附件02页面性能实测、附件03接口结果'),
            ('L1', 'SCN-C尖峰段实测触发与切换耗时', '附件02场景、附件05 CI-02/CI-03'),
            ('L2', 'SCN-C升级与SCN-D注入段实测切换/恢复', '附件02场景、附件05 CI-09'),
            ('L3', '全接口30%超时注入下的兜底页验证', '附件05 CI-09/预案演练记录'),
            ('L4', '资损/脏数据场景双签演练', '附件05 CI-05/CI-10')],
           [7, 60, 50])
save(wb, ATT, '附件04_降级链路预案.xlsx')

# ============ 附件05 异常注入与验收标准 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '异常注入用例'
fill_sheet(ws, f'{BRAND} · 附件05 {PAGE_NAME}异常注入用例（{PAGE_VERSION}）',
           ['用例编号', '注入点', '注入方式', '注入场景', '持续时长', '预期降级动作', '验证断言', '实测结果', '判定'],
           INJ_CASES, [10, 24, 30, 9, 10, 52, 44, 36, 8])
ws = wb.create_sheet('验收标准')
fill_sheet(ws, '分层验收标准与本次结果', ['类别', '指标', '阈值', '判定口径', '本次结果', '结论'], ACCEPT,
           [12, 22, 26, 26, 52, 10])
ws = wb.create_sheet('放行条件')
fill_sheet(ws, '放行判定与附加条件', ['事项', '内容', '责任/时限'], RELEASE, [16, 100, 26])
save(wb, ATT, '附件05_异常注入与验收标准.xlsx')

# ============ 交付物：压测报告与降级预案 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '压测总览'
kv_sheet(ws, f'{BRAND} · {PAGE_NAME}性能压测报告与降级预案（{PAGE_VERSION}）', [
    ('报告编号', 'ST-2026-1111-PERF-01'),
    ('页面版本', f'{PAGE_NAME}（{PAGE_VERSION}），8个业务楼层+1个页面级公共组件'),
    ('测试窗口', f'{TEST_WINDOW}；报告日{REPORT_DATE}；环境=预发压测集群（生产同构）+移动端真机'),
    ('压测规模', f'4场景/计划PV合计{sum(r["plan_pv"] for r in SCEN_ROWS):,}/实测PV合计{sum(r["measured_pv"] for r in SCEN_ROWS):,}/14个动态接口/10个异常注入用例'),
    ('资源基线', f'图片{TOT_IMG}张、JS {TOT_JS}个、动态接口{TOT_API}个；首屏F1~F5图片{FS_IMG}（{pct1(FS_IMG, TOT_IMG)}%）、JS {FS_JS}（{pct1(FS_JS, TOT_JS)}%）、接口{FS_API}（{pct1(FS_API, TOT_API)}%）'),
    ('接口压测', f'SCN-B峰值窗口{WINDOW_S}s：{API_PEAK_QPS} QPS/{TOTAL_REQ:,}请求/加权成功率{WEIGHTED_RATE}%；{PASS_CNT}/14接口达标'),
    ('性能判定', 'SCN-A/B通过；SCN-C降级前不达标（首屏4,150ms/错误率2.10%），L1+L2降级后恢复阈值内（首屏2,460ms）；SCN-D恢复后首屏2,380ms'),
    ('放行结论', '有条件通过：10-27前修复seckill/stock与recommend/feed并复测；10-28演练签字启用L1/L2预案'),
])
ws = wb.create_sheet('页面楼层与资源清单')
floor_rows = [(f[0], f[1], f[2], f[3], f[5], f[6], f[7], f[8]) for f in FLOORS]
floor_rows.append(('合计', '8楼层+1公共组件', '', '', '', TOT_IMG, TOT_JS, TOT_API))
floor_rows.append(('首屏F1~F5', '首屏楼层', '', '', '', FS_IMG, FS_JS, FS_API))
fill_sheet(ws, '页面楼层、转化目标与资源清单',
           ['楼层ID', '楼层名称', '类型', '转化目标', '首屏', '图片数', 'JS数', '动态接口数'],
           floor_rows, [9, 20, 10, 30, 12, 9, 8, 11])
ws = wb.create_sheet('压测场景与负载模型')
rows = [(r['id'], r['name'], r['bg'], r['peak_qps'], r['coeff'], r['dur'], r['vu'],
         r['plan_pv'], r['measured_pv'], f"{r['achieve']}%", '有效' if r['achieve'] >= TH_ACHIEVE else '无效')
        for r in SCEN_ROWS]
fill_sheet(ws, '压测场景负载模型与达成率',
           ['场景ID', '场景名称', '业务背景', '峰值页面QPS', '平均QPS系数', '持续时长(s)', '并发VU',
            '计划PV', '实测PV', '达成率', '负载判定'], rows,
           [9, 16, 40, 13, 12, 11, 10, 13, 13, 9, 10])
ws = wb.create_sheet('页面加载性能')
rows = []
for r in SCEN_ROWS:
    rows.append((r['id'], r['name'], '降级前', r['fcp'], r['first'], r['lcp'], r['tti'], r['err'],
                 perf_verdict(r['first'], r['lcp'], r['tti'], r['err'])))
    if r['post']:
        rows.append((r['id'], r['name'], '降级后/恢复后', '—', r['post'][0], r['post'][1], r['post'][2], r['post'][3],
                     perf_verdict(r['post'][0], r['post'][1], r['post'][2], r['post'][3])))
fill_sheet(ws, '页面加载性能对照验收阈值（P75口径）',
           ['场景ID', '场景名称', '口径', 'FCP P75', '首屏P75', 'LCP P75', 'TTI P75', '错误率%', '判定'],
           rows, [9, 16, 14, 11, 11, 11, 11, 9, 9])
ws = wb.create_sheet('接口压测结果汇总')
rows = [(r['id'], r['name'], r['floor'], r['pri'], r['qps'], r['req'], f"{r['rate']}%", r['p50'], r['p95'], r['p99'],
         f"{r['sla_rate']}%/{r['sla_p99']}ms", r['verdict']) for r in API_ROWS]
rows.append(('合计', f'{len(API_ROWS)}个动态接口', '', '', API_PEAK_QPS, TOTAL_REQ, f'{WEIGHTED_RATE}%', '', '', '', '', f'{PASS_CNT}/14达标'))
fill_sheet(ws, '接口压测结果汇总（SCN-B峰值窗口300s）',
           ['接口ID', '接口名称', '所属楼层', '优先级', '目标QPS', '请求数', '成功率', 'P50(ms)', 'P95(ms)', 'P99(ms)', 'SLA', '判定'],
           rows, [9, 32, 9, 8, 9, 11, 9, 10, 10, 10, 15, 12])
ws = wb.create_sheet('降级链路验证')
fill_sheet(ws, '降级层级预案与SCN-C/D实测触发日志',
           ['层级', '名称', '降级范围', '触发条件', '恢复条件', '用户感知', '验证状态'], DEG_LEVELS,
           [7, 20, 66, 52, 34, 40, 16])
ws = wb.create_sheet('异常注入用例结果')
fill_sheet(ws, '异常注入用例结果（预期vs实测）',
           ['用例编号', '注入点', '注入方式', '预期降级动作', '验证断言', '实测结果', '判定'],
           [(c[0], c[1], c[2], c[5], c[6], c[7], c[8]) for c in INJ_CASES],
           [10, 24, 30, 52, 44, 36, 8])
ws = wb.create_sheet('放行判定与改进项')
fill_sheet(ws, '放行判定、附加条件与改进项', ['事项', '内容', '责任/时限'], RELEASE, [16, 100, 26])
save(wb, DEL, '双11大促会场首页性能压测报告与降级预案.xlsx')

# ============ stats.json ============
stats = OrderedDict([
    ('report', '双11大促会场首页性能压测报告与降级预案'),
    ('page_version', PAGE_VERSION), ('page', PAGE_NAME), ('window', TEST_WINDOW), ('report_date', REPORT_DATE),
    ('floor_resources', OrderedDict([
        ('business_floors', 8), ('public_components', 1), ('images', TOT_IMG), ('js', TOT_JS), ('apis', TOT_API),
        ('first_screen', OrderedDict([('floors', 'F1~F5'), ('images', FS_IMG), ('js', FS_JS), ('apis', FS_API)])),
        ('img_ratio_pct', pct1(FS_IMG, TOT_IMG)), ('js_ratio_pct', pct1(FS_JS, TOT_JS)), ('api_ratio_pct', pct1(FS_API, TOT_API)),
        ('api_coeff_per_pv', API_COEFF_SUM), ('api_peak_qps_at_page_2000', API_PEAK_QPS),
    ])),
    ('scenarios', OrderedDict([
        (r['id'], OrderedDict([
            ('name', r['name']), ('peak_qps', r['peak_qps']), ('coeff', r['coeff']), ('duration_s', r['dur']),
            ('plan_pv', r['plan_pv']), ('measured_pv', r['measured_pv']), ('achieve_pct', r['achieve']),
            ('first_p75_ms', r['first']), ('lcp_p75_ms', r['lcp']), ('tti_p75_ms', r['tti']), ('err_pct', r['err']),
            ('verdict_pre', r['verdict_pre']),
            ('post_degraded', OrderedDict([('first', r['post'][0]), ('lcp', r['post'][1]), ('tti', r['post'][2]), ('err', r['post'][3])]) if r['post'] else None),
            ('verdict_post', r['verdict_post']),
        ])) for r in SCEN_ROWS])),
    ('api_summary', OrderedDict([
        ('window_s', WINDOW_S), ('page_peak_qps', PAGE_PEAK_QPS_B), ('api_peak_qps', API_PEAK_QPS),
        ('total_requests', TOTAL_REQ), ('total_success', TOTAL_SUCC), ('total_fail', TOTAL_FAIL),
        ('weighted_success_pct', WEIGHTED_RATE), ('pass_count', PASS_CNT), ('total_apis', len(API_ROWS)),
        ('pass_by_priority', PRI_PASS), ('total_by_priority', PRI_TOT), ('failed_apis', FAIL_APIS),
    ])),
    ('degradation', OrderedDict([
        ('levels', 'L0~L4'), ('scn_c_l1_switch_s', 42), ('scn_c_l2_switch_s', 55),
        ('scn_c_post_first_ms', 2460), ('scn_d_l2_switch_s', 47), ('scn_d_l2_to_l1_s', 168),
        ('scn_d_l1_to_l0_s', 186), ('scn_d_recovered_first_ms', 2380),
    ])),
    ('injection', OrderedDict([('cases', len(INJ_CASES)), ('passed', sum(1 for c in INJ_CASES if c[8] == '通过')), ('rectify', sum(1 for c in INJ_CASES if c[8] == '整改'))])),
    ('verdict', '有条件通过'),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done; weighted_rate', WEIGHTED_RATE, 'total_req', TOTAL_REQ)
