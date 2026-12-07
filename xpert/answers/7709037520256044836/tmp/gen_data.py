#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7709037520256044836 · 拉新与激活工作流/配置新客触达规则（P1 meta_hit=true）
场景：棉朵BloomBaby 会员运营CRM专员，基准日2025-12-01（双12启动前），
沉睡新客唤醒项目——对DTC首单新客中「首单后≥90天未复购」沉睡人群配置自动化唤醒
触达规则：90天未购4层分层（沉睡天数×首单消费力）+券面额阶梯递增+疲劳度阈值退出
（无响应触达计数→退出→90天冷却→流失域）。
与注册后首单转化触达（T+0/1/3/7时序）差异化：本任务只做沉睡人群唤醒口径。
生成 attachments(5份xlsx) + deliverables(1份xlsx) + tmp/stats.json。
"""
import json, os, sys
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

BASE_DATE = '2025-12-01'          # 配置基准日（双12启动前）
WINDOW = '2025-12-01 ~ 2026-02-28'  # 规则生效窗口（双12→圣诞→年货节→春节前）

# ============ 1. 沉睡新客分层（附件01 SD-01~06，池13,000人） ============
# (code, name, 定义, 判定规则, 人数, 客单价USD, 基准唤醒率%, 序列系数, 可触达率%, 疲劳阈值, 说明)
LAYERS = [
 ('S1', '高潜轻度沉睡', '首单后90~180天未复购且首单金额≥$100',
  '首单距基准日∈[90,180]天 AND 累计订单数=1 AND 首单金额≥$100',
  2400, 128, 6.5, 1.35, 68, 4, '轻度沉睡+高消费力，唤醒率最高，轻量券阶梯'),
 ('S2', '标准轻度沉睡', '首单后90~180天未复购且首单金额<$100',
  '首单距基准日∈[90,180]天 AND 累计订单数=1 AND 首单金额<$100',
  3600, 92, 4.2, 1.30, 62, 4, '轻度沉睡普通消费力，标准券阶梯'),
 ('S3', '中度沉睡', '首单后181~365天未复购',
  '首单距基准日∈[181,365]天 AND 累计订单数=1',
  4200, 84, 2.8, 1.25, 55, 3, '中度沉睡，间隔拉长+私域渠道补充'),
 ('S4', '深度沉睡', '首单后366~1095天未复购',
  '首单距基准日∈[366,1095]天 AND 累计订单数=1',
  2800, 76, 1.5, 1.20, 48, 3, '深度沉睡，低频慢节奏+券面额受CP-01约束'),
]
TOTAL = sum(s[4] for s in LAYERS)
assert TOTAL == 13000, TOTAL
LY = {s[0]: s for s in LAYERS}

# ============ 2. 渠道参数（附件03 渠道参数表） ============
# (code, name, 单触成本USD, 退订率%, 说明)
CHANNELS = [
 ('邮件', 0.002, 0.3, '独立站EDM+TikTok店铺邮件，序列主力'),
 ('SMS', 0.025, 0.8, '仅用于收口券提醒，成本最高'),
 ('Push', 0.004, 0.0, 'App/PWA推送，不计退订'),
 ('TikTok私信', 0.010, 0.5, 'TikTok Shop店铺私信，私域唤醒'),
]
CH = {c[0]: c for c in CHANNELS}
COVER_REDEEM = 0.60   # CP-05 券核销率

def ch_cost(channel):
    """组合渠道按子渠道分别计成本（W-07）"""
    return round(sum(CH[c][1] for c in channel.split('+')), 4)

def ch_unsub(channel):
    return round(sum(CH[c][2] for c in channel.split('+')), 4)

# ============ 3. 唤醒序列（附件04：20可配置+2备选+2非本域） ============
# (rid, layer, 步骤名, 触发时点, 渠道, 券面额USD, 券门槛, 券有效期, 预计覆盖率%, 优先级, 内容要点, 状态)
STEPS = [
 # ---- S1 高潜轻度（5步，券阶梯$6→$10→$12→$14） ----
 ('W-01','S1','D0入列回归','入列D0','邮件',0,'—','—',1.00,'P2','「我们想念你」回归内容+常购品类回顾','可配置'),
 ('W-02','S1','回归券提醒','入列D3','邮件+Push',6,'满$90可用','7天',0.88,'P1','轻量回归券促成第二单','可配置'),
 ('W-03','S1','品类上新券','入列D10','Push',10,'满$95可用','7天',0.74,'P1','新品上新+中档券阶梯加码','可配置'),
 ('W-04','S1','补货券','入列D24','邮件+SMS',12,'满$98可用','7天',0.60,'P1','按消耗周期补货券','可配置'),
 ('W-05','S1','最后机会券','入列D45','邮件+SMS',14,'满$100可用','72h',0.46,'P1','序列收口稀缺券','可配置'),
 # ---- S2 标准轻度（5步，券阶梯$8→$11→$13） ----
 ('W-06','S2','D0入列回归','入列D0','邮件',0,'—','—',1.00,'P2','回归内容+新品预告','可配置'),
 ('W-07','S2','回归券提醒','入列D4','邮件+Push',8,'满$66可用','7天',0.84,'P1','标准回归券','可配置'),
 ('W-08','S2','加大券','入列D12','Push',11,'满$70可用','7天',0.68,'P1','阶梯加码券','可配置'),
 ('W-09','S2','上新种草','入列D26','邮件',0,'—','—',0.52,'P3','关联品类新品内容（无券降档）','可配置'),
 ('W-10','S2','最后机会券','入列D48','邮件+SMS',13,'满$75可用','72h',0.36,'P1','序列收口稀缺券','可配置'),
 # ---- S3 中度沉睡（5步，券阶梯$9→$11→$12） ----
 ('W-11','S3','D0入列回归','入列D0','邮件',0,'—','—',1.00,'P2','品类回归内容','可配置'),
 ('W-12','S3','回归券','入列D5','邮件',9,'满$60可用','7天',0.80,'P1','中度沉睡标准券','可配置'),
 ('W-13','S3','品类扩展','入列D16','邮件',0,'—','—',0.62,'P3','纸尿裤→辅食/床品联动','可配置'),
 ('W-14','S3','私域加码券','入列D30','TikTok私信+Push',11,'满$65可用','7天',0.44,'P1','达人种草+加码券','可配置'),
 ('W-15','S3','最后机会券','入列D55','邮件+SMS',12,'满$68可用','72h',0.28,'P1','序列收口稀缺券','可配置'),
 # ---- S4 深度沉睡（5步，券阶梯$7→$9→$11） ----
 ('W-16','S4','D0入列回归','入列D0','邮件',0,'—','—',1.00,'P2','「好久不见」品牌内容','可配置'),
 ('W-17','S4','私域券','入列D8','TikTok私信',7,'满$54可用','7天',0.76,'P1','社媒私域轻券唤醒','可配置'),
 ('W-18','S4','节日问候','入列D20','邮件',0,'—','—',0.56,'P3','圣诞/年货节问候无促销','可配置'),
 ('W-19','S4','加码券','入列D40','Push',9,'满$58可用','7天',0.36,'P1','深度沉睡加码券','可配置'),
 ('W-20','S4','最后机会券','入列D70','邮件+SMS',11,'满$62可用','72h',0.20,'P1','序列收口稀缺券','可配置'),
 # ---- 备选-待评估（2条） ----
 ('W-21','S2','浏览未购行为触发','加购/浏览未购事件','Push',0,'—','—',None,'P3','行为触发型提醒，与固定时点步骤叠加评估','备选-待评估'),
 ('W-22','S4','大额回归券','入列D45','邮件',15,'满$62可用','7天',None,'P1','大额回归券收口（面额待核）','备选-待评估'),
 # ---- 非本域（2条） ----
 ('D-01','复购域','二单激活','首单完成','邮件+Push',0,'—','—',None,'P3','首单后60天二单激活序列','非本域-不纳入'),
 ('D-02','流失域','深度流失召回','末次购买>1095天','邮件+SMS',20,'满$129可用','7天',None,'P1','生命周期流失域召回','非本域-不纳入'),
]
assert len(STEPS) == 24
CFG_STEPS = [s for s in STEPS if s[11] == '可配置']
assert len(CFG_STEPS) == 20

# ============ 4. 规则参数（附件03 W-01~08 + CP-01~05） ============
RULES = [
 ['W-01', '分层口径', '沉睡新客= DTC首单新客（累计订单数=1）且首单后90~1095天未复购；4层互斥穷尽：先判沉睡天数档（90~180/181~365/366~1095天），90~180天档内再按首单金额≥$100分S1/S2；>1095天转流失域、累计订单≥2转复购域，不在本配置', '4层互斥'],
 ['W-02', '频控上限', '同一客户任意7天滑动窗口唤醒营销触达≤2次（沉睡人群从严，低于新客激活期3次）；双12周(12-08~14)、圣诞周(12-15~21)、年货节周(01-19~25)放宽至≤3次；服务类消息（物流/售后/订单通知）不计入', '2次/7天'],
 ['W-03', '发送时段', '营销触达仅允许北京时间8:00-22:00；沉睡人群夜间打扰投诉风险高，22:00-次日8:00一律禁发', '8:00-22:00'],
 ['W-04', '退出条件', '①唤醒成功（触达后7天内下单）→退出序列转入复购域；②退订→全渠道抑制；③投诉→升级人工+抑制14天；④退款/售后中→暂停券步骤，内容类步骤继续', '四类退出'],
 ['W-05', '疲劳度控制', '疲劳值=累计无响应营销触达次数（打开/点击/加购/下单任一即计为响应并清零）；累计无响应触达达层阈值（S1=4/S2=4/S3=3/S4=3）→自动退出序列标记「疲劳退出」；疲劳退出客户进入90天冷却期不接收唤醒触达，期满仍未购→转流失域评估（>1095天口径）', '阈值4/4/3/3+冷却90天'],
 ['W-06', '去重规则', '同一触发事件24h内不重复触发；同一模板30天内不重复发送', '24h/30天'],
 ['W-07', '成本口径', '触达成本=Σ层Σ步(可触达人数×步骤预计覆盖率×子渠道单触成本)；组合渠道按子渠道分别计', '成本表'],
 ['W-08', '归因与覆盖', '步骤转化=触达后7天内下单last-touch归因；序列预期唤醒率=基准唤醒率×序列系数；可触达人数=池规模×可触达率；各步骤按附件04预计覆盖率触达（已含序列内转化/疲劳退出/退订衰减）', '归因7天'],
]
CP_RULES = [
 ['CP-01', '券面额上限', '单券面额≤该层客单价均值×15%', '全部优惠券'],
 ['CP-02', '券使用门槛', '券须设置最低消费门槛，门槛≥该层客单价均值×70%', '全部优惠券'],
 ['CP-03', '券有效期', '常规唤醒券≤7天；最后机会收口券≤72h', '全部优惠券'],
 ['CP-04', '每人限领', '同一客户同一序列每个发券步骤限领1次；自然季（90天）内营销券≤4张', '全部优惠券'],
 ['CP-05', '券成本口径', '券成本=序列预期转化人数×核销率60%×序列券面额均值（各券面额算术平均）', '成本测算'],
]

# ============ 5. 计算引擎 ============
seq = {}
for s in STEPS:
    seq.setdefault(s[1], []).append(s)

out = {}
for code, name, df, rule, n, aov, base, coef, rr, T, note in LAYERS:
    reach = round(n * rr / 100)
    exp_rate = round(base * coef, 3)
    conv = round(reach * exp_rate / 100)
    gmv = round(conv * aov, 2)
    steps = [s for s in seq[code] if s[11] == '可配置']
    # 发送人次与成本（W-07/W-08）
    send_rows = []
    touch = 0.0; unsub = 0.0
    for s in steps:
        sends = reach * s[8]
        c = ch_cost(s[4]); u = ch_unsub(s[4])
        touch += sends * c
        unsub += sends * u / 100
        send_rows.append(dict(rid=s[0], sends=round(sends, 1), cost=round(sends * c, 4)))
    touch = round(touch, 2); unsub = round(unsub, 1)
    coupons = [s[5] for s in steps if s[5] > 0]
    avg_cpn = round(sum(coupons) / len(coupons), 4)
    cpn_cost = round(conv * COVER_REDEEM * avg_cpn, 2)
    total_cost = round(touch + cpn_cost, 2)
    last_cov = steps[-1][8]
    mid_exit = round(reach * (1 - last_cov) - conv - unsub, 1)   # 序列中途退出=疲劳+自然
    fin = round(reach * last_cov, 1)                              # 末步完成触达
    # 基准对照（无序列）
    base_conv = reach * base / 100
    out[code] = dict(code=code, name=name, df=df, num=n, aov=aov, base=base,
                     coef=coef, rate=exp_rate, reach=reach, conv=conv, gmv=gmv,
                     steps=steps, send_rows=send_rows, touch=touch, avg_cpn=avg_cpn,
                     cpn_cost=cpn_cost, total_cost=total_cost, unsub=unsub,
                     mid_exit=mid_exit, fin=fin, T=T, note=note,
                     base_conv=round(base_conv, 2),
                     incr=conv - round(base_conv))

tot = dict(
    pool=TOTAL,
    reach=sum(v['reach'] for v in out.values()),
    conv=sum(v['conv'] for v in out.values()),
    gmv=round(sum(v['gmv'] for v in out.values()), 2),
    touch=round(sum(v['touch'] for v in out.values()), 2),
    cpn=round(sum(v['cpn_cost'] for v in out.values()), 2),
    total=round(sum(v['total_cost'] for v in out.values()), 2),
    unsub=round(sum(v['unsub'] for v in out.values()), 1),
    mid_exit=round(sum(v['mid_exit'] for v in out.values()), 1),
    fin=round(sum(v['fin'] for v in out.values()), 1),
    base_conv=round(sum(v['base_conv'] for v in out.values()), 1),
)
tot['incr'] = tot['conv'] - round(tot['base_conv'])

# ============ 6. 券政策合规核验（CP-01~05） ============
coupon_checks = []
for code, name, df, rule, n, aov, base, coef, rr, T, note in LAYERS:
    cap = round(aov * 0.15, 2)
    floor = round(aov * 0.70, 2)
    for s in seq[code]:
        if s[11] != '可配置' or s[5] <= 0:
            continue
        thr = int(s[6].replace('满$', '').replace('可用', ''))
        coupon_checks.append(dict(layer=code, rid=s[0], face=s[5], thr=thr,
                                  cap=cap, floor=floor,
                                  ok=(s[5] <= cap + 1e-9 and thr >= floor - 1e-9
                                      and s[7] in ('7天', '72h'))))
# W-22 备选券核验（应判违规：$15>S4上限$11.40）
w22 = next(s for s in STEPS if s[0] == 'W-22')
w22_cap = round(LY['S4'][5] * 0.15, 2)
w22_check = dict(rid='W-22', face=w22[5], thr=62, cap=w22_cap,
                 ok=w22[5] <= w22_cap + 1e-9)

# ============ 7. 频控核算（W-02：任一7天窗口≤2次，大促周≤3次） ============
import re
MAXW = {}
for code in out:
    # 时点字段形如「入列D3」→取D后数字；统计任一7天滑动窗口（含端点）最大触达数
    days = sorted(int(re.search(r'D(\d+)', s[3]).group(1)) for s in seq[code] if s[11] == '可配置')
    mx = 1
    for d in days:
        cnt = sum(1 for x in days if d <= x <= d + 7)
        mx = max(mx, cnt)
    MAXW[code] = mx
# W-21 备选冲突推演：行为触发可落入S2任一7天窗口，与D0/D4或D4/D12叠加→3次>2
W21_conflict = 'S2固定时点D0/D4已占同周2次上限，行为触发Push若落入D0~D7窗口将与D0/D4叠加达3次>2次/7天上限（W-02）'

# ============ 8. KPI（附件05） ============
KPI = dict(
    cost_cap=2600, conv_target=350, gmv_target=35000, cpn_cap=2500,
    unsub_pct=2.0, freq_normal=2, freq_peak=3,
)
kpi_results = [
 ('全序列总成本（触达+券）', f"${tot['total']:,.2f}", f"≤${KPI['cost_cap']:,}", tot['total'] <= KPI['cost_cap']),
 ('预期唤醒转化人数', f"{tot['conv']:,}人", f"≥{KPI['conv_target']:,}人", tot['conv'] >= KPI['conv_target']),
 ('唤醒预期GMV', f"${tot['gmv']:,.0f}", f"≥${KPI['gmv_target']:,}", tot['gmv'] >= KPI['gmv_target']),
 ('全序列券成本', f"${tot['cpn']:,.2f}", f"≤${KPI['cpn_cap']:,}", tot['cpn'] <= KPI['cpn_cap']),
 ('月退订人数', f"{tot['unsub']:,}人", f"≤可触达×{KPI['unsub_pct']}%={tot['reach']*KPI['unsub_pct']/100:.1f}人", tot['unsub'] <= tot['reach'] * KPI['unsub_pct'] / 100),
 ('频控合规', '4层100%≤2次/7天', f"常规≤{KPI['freq_normal']}次/大促周≤{KPI['freq_peak']}次", all(v <= KPI['freq_normal'] for v in MAXW.values())),
 ('分层覆盖', '4层全覆盖+备选处置', 'S1~S4各1序列', len(out) == 4),
]
assert all(k[3] for k in kpi_results), [k for k in kpi_results if not k[3]]
assert all(c['ok'] for c in coupon_checks), [c for c in coupon_checks if not c['ok']]
assert not w22_check['ok']
assert all(v <= 2 for v in MAXW.values()), MAXW

print('== 分层测算 ==')
for code in out:
    v = out[code]
    print(f"{code} {v['name']}: reach={v['reach']} rate={v['rate']}% conv={v['conv']} "
          f"gmv=${v['gmv']} touch=${v['touch']} cpn=${v['cpn_cost']} total=${v['total_cost']} unsub={v['unsub']} "
          f"mid={v['mid_exit']} fin={v['fin']} maxw={MAXW[code]}")
print('TOTAL:', json.dumps(tot, ensure_ascii=False))
print('coupon all ok:', all(c['ok'] for c in coupon_checks), '| W-22违规判定:', not w22_check['ok'])
print('MAXW:', MAXW)

# ============ 9. 附件01 沉睡新客分层定义与分池数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分层定义与分池'
write_title(ws, '棉朵BloomBaby · 附件01 沉睡新客分层定义与分池数据（基准日%s，沉睡新客池13,000人）' % BASE_DATE, 10)
ws.append([])
hdr = ['规则编号', '层代码', '层名称', '定义', '判定规则', '人数(人)', '占池比', '客单价均值(USD)',
       '基准唤醒率%', '序列系数', '疲劳阈值(次)', '可触达率%', '层说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for i, s in enumerate(LAYERS, 1):
    ws.append(['SD-%02d' % i, s[0], s[1], s[2], s[3], s[4], '%.1f%%' % (s[4] / TOTAL * 100),
               s[5], s[6], s[7], s[9], s[8], s[10]])
autowidth(ws, [9, 8, 14, 30, 46, 10, 8, 14, 12, 9, 13, 11, 34])
wrap_all(ws, 3)
ws2 = wb.create_sheet('边界与口径')
ws2.append(['规则编号', '规则名称', '规则内容']); style_header(ws2, 1, 3)
for a, b, c in [
 ('SD-05', '沉睡新客边界', '首单后90~1095天未复购且累计订单数=1；首单后<90天仍在新客激活窗口（复购域序列范围）；累计订单≥2为复购客户（复购域）；末次购买>1095天为深度流失（流失域）'),
 ('SD-06', '分层优先级', '先判沉睡天数档（90~180/181~365/366~1095天）再判消费力；90~180天档内首单金额≥$100→S1、<$100→S2；各层互斥且穷尽沉睡新客池'),
 ('SD-07', '疲劳退出冷却', '疲劳退出客户进入90天冷却期不接收唤醒触达；冷却期内产生订单→转复购域；期满仍未购且首单距今>1095天→转流失域'),
 ('SD-08', '数据口径', '池=DTC首单新客去重（独立站Shopify+TikTok Shop买家）；Amazon买家数据受平台限制不可触达不在池内；快照基准日2025-12-01'),
]:
    ws2.append([a, b, c])
autowidth(ws2, [10, 18, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_沉睡新客分层定义与分池数据.xlsx')); print('att01 done')

# ============ 10. 附件02 唤醒漏斗基数与基准 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '漏斗基数'
write_title(ws, '棉朵BloomBaby · 附件02 唤醒漏斗基数与基准数据（2025-12月度口径）', 10)
ws.append([])
hdr = ['层', '池规模(人)', '可触达率%', '可触达人数', '客单价均值(USD)', '基准唤醒率%', '序列系数',
       '预期唤醒率%', '预期唤醒人数/月', '预期唤醒GMV(USD/月)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for code, name, df, rule, n, aov, base, coef, rr, T, note in LAYERS:
    v = out[code]
    ws.append([code, n, rr, v['reach'], aov, base, coef, v['rate'], v['conv'], v['gmv']])
autowidth(ws, [6, 11, 11, 11, 15, 13, 9, 13, 15, 17])
wrap_all(ws, 3)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('可触达口径', '可触达人数=层池规模×可触达率；可触达率=该层客户中至少一个渠道（邮件/SMS/Push/TikTok私信）有效的沉睡新客占比'),
 ('预期唤醒率', '预期唤醒率=基准唤醒率×序列系数（W-08）；基准唤醒率=该层在常规运营（无专项唤醒序列）下90天内产生第二单的历史基准率'),
 ('预期唤醒人数', '预期唤醒人数=可触达人数×预期唤醒率，四舍五入取整；唤醒=触达后7天内下单归因（last-touch）'),
 ('预期GMV', '预期唤醒GMV=预期唤醒人数×该层客单价均值，仅作测算参考'),
 ('序列系数', '序列系数=唤醒序列相对无序列基准的预期提升系数，由CRM团队按历史唤醒序列回测评定并锁定'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_唤醒漏斗基数与基准.xlsx')); print('att02 done')

# ============ 11. 附件03 唤醒规则引擎参数 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '引擎参数'
write_title(ws, '棉朵BloomBaby · 附件03 唤醒规则引擎参数（W-01~08，本次配置唯一判定依据）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '规则内容', '数值/参数']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RULES:
    ws.append(r)
autowidth(ws, [10, 16, 110, 22])
wrap_all(ws, ws.max_row - len(RULES) + 1)
ws2 = wb.create_sheet('优惠券政策')
ws2.append(['规则编号', '规则名称', '规则内容', '适用范围']); style_header(ws2, 1, 4)
for a, b, c, d in CP_RULES:
    ws2.append([a, b, c, d])
autowidth(ws2, [10, 16, 80, 16])
wrap_all(ws2, 2)
ws3 = wb.create_sheet('渠道参数')
ws3.append(['渠道', '单触成本(USD)', '退订率%', '适用场景', '说明']); style_header(ws3, 1, 5)
for c in CHANNELS:
    ws3.append([c[0], c[1], c[2], '唤醒序列', c[3]])
autowidth(ws3, [12, 15, 10, 12, 40])
wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件03_唤醒规则引擎参数.xlsx')); print('att03 done')

# ============ 12. 附件04 唤醒动作库与候选步骤 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '唤醒动作库'
write_title(ws, '棉朵BloomBaby · 附件04 唤醒动作库与候选步骤（24条：20可配置+2备选+2非本域）', 12)
ws.append([])
hdr = ['规则ID', '层', '所属序列', '步骤名', '触发时点', '渠道', '动作/模板', '券面额(USD)',
       '券门槛', '券有效期', '预计覆盖率%', '优先级', '状态', '内容要点']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in STEPS:
    rid, layer, step, delay, ch, face, thr, valid, cov, pri, note, status = s
    act = '唤醒券' if face > 0 else ('回归/问候内容' if status == '可配置' else '序列动作')
    ws.append([rid, layer, {'S1': '高潜轻度唤醒序列', 'S2': '标准轻度唤醒序列',
                            'S3': '中度唤醒序列', 'S4': '深度唤醒序列',
                            '复购域': '复购域序列', '流失域': '流失域序列'}[layer],
               step, delay, ch, act, face if face > 0 else '—', thr, valid,
               ('%.0f%%' % (cov * 100)) if cov is not None else '—', pri, status, note])
autowidth(ws, [8, 7, 16, 16, 16, 14, 14, 11, 12, 9, 11, 8, 13, 34])
wrap_all(ws, 3)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('预计覆盖率口径', '预计覆盖率=该步骤预计触达人数占本层可触达人数的比例，已含序列内转化退出/疲劳退出（W-05）/退订衰减，由历史唤醒序列衰减模型估算；备选与非本域步骤无覆盖率'),
 ('券面额口径', '券面额=0表示无券步骤；券门槛为「满$X可用」最低消费门槛；券有效期常规≤7天、收口券≤72h（CP-03）'),
 ('候选状态', '「可配置」=本期唤醒序列步骤；「备选-待评估」=须按W-02频控与CP-01~05券政策评估后决定；「非本域-不纳入」=复购域/流失域步骤不在本任务配置范围'),
 ('组合渠道', '组合渠道（如邮件+Push、邮件+SMS、TikTok私信+Push）按子渠道分别计触达成本与退订（W-07）'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_唤醒动作库与候选步骤.xlsx')); print('att04 done')

# ============ 13. 附件05 目标与KPI口径 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '目标与KPI'
write_title(ws, '棉朵BloomBaby · 附件05 沉睡新客唤醒触达规则验收目标与KPI（窗口%s）' % WINDOW, 4)
ws.append([])
hdr = ['指标', '目标值', '口径说明', '考核窗口']
kpi = [
 ('沉睡新客池规模', '13,000人', '首单后90~1095天未复购且累计订单=1（附件01）', '2025-12-01基线'),
 ('全序列总成本（触达+券）', '≤$2,600', 'Σ各层(触达成本+券成本)，W-07/CP-05口径', '2025-12-01~2026-02-28'),
 ('全序列预期唤醒转化', '≥350人', 'Σ各层预期唤醒人数（W-08）', '2025-12-01~2026-02-28'),
 ('全序列唤醒预期GMV', '≥$35,000', 'Σ预期唤醒人数×客单价均值', '2025-12-01~2026-02-28'),
 ('全序列券成本', '≤$2,500', 'CP-05口径', '2025-12-01~2026-02-28'),
 ('月退订人数', '≤可触达总人数×2%', 'W-03渠道参数退订率累计估算', '2025-12-01~2026-02-28'),
 ('频控合规', '100%步骤满足W-02', '任一7天窗口触达≤2次（大促周≤3次）', '持续'),
 ('分层覆盖', '4层全覆盖', 'S1~S4各至少1个唤醒序列', '持续'),
 ('疲劳退出规则', '100%序列配置疲劳阈值+冷却', 'W-05：阈值+90天冷却+流失域边界', '持续'),
]
for r in kpi:
    ws.append(list(r))
autowidth(ws, [24, 20, 52, 24])
wrap_all(ws, ws.max_row - len(kpi) + 1)
wb.save(os.path.join(ATT, '附件05_目标与KPI口径.xlsx')); print('att05 done')

# ============ 14. 交付物《沉睡新客唤醒触达规则配置表.xlsx》 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '规则配置总表'
write_title(ws, '棉朵BloomBaby · 沉睡新客唤醒触达规则配置表 · Sheet1 规则配置总表（20条，基准日%s）' % BASE_DATE, 16)
ws.append([])
hdr = ['规则ID', '层', '序列', '步骤名', '触发时点', '渠道', '动作/模板', '券面额(USD)', '券门槛',
       '券有效期', '预计覆盖率%', '优先级', '疲劳阈值(次)', '退出条件', '去重窗口', '内容要点']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
SEQ_NAME = {'S1': '高潜轻度唤醒序列', 'S2': '标准轻度唤醒序列', 'S3': '中度唤醒序列', 'S4': '深度唤醒序列'}
for s in CFG_STEPS:
    rid, layer, step, delay, ch, face, thr, valid, cov, pri, note, status = s
    act = '唤醒券' if face > 0 else '回归/问候内容'
    ws.append([rid, layer, SEQ_NAME[layer], step, delay, ch, act,
               face if face > 0 else '—', thr, valid, '%.0f%%' % (cov * 100), pri,
               LY[layer][9], 'W-04①②③④', '24h/30天(W-06)', note])
autowidth(ws, [8, 6, 18, 14, 12, 14, 14, 11, 12, 9, 11, 8, 12, 14, 13, 32])
wrap_all(ws, 3)

ws2 = wb.create_sheet('分层覆盖与成本测算')
write_title(ws2, '沉睡新客唤醒触达规则配置表 · Sheet2 分层覆盖与成本测算（W-07/W-08口径）', 13)
ws2.append([])
hdr2 = ['层', '池规模(人)', '可触达人数', '步骤数', '触达成本(USD)', '序列券面额均值',
        '预期唤醒率%', '预期唤醒人数', '唤醒GMV(USD)', '券成本(USD)', '序列总成本(USD)',
        '月退订(人)', '序列中途退出(人)']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for code in ['S1', 'S2', 'S3', 'S4']:
    v = out[code]
    ws2.append([code, v['num'], v['reach'], len(v['steps']), v['touch'], v['avg_cpn'],
                v['rate'], v['conv'], v['gmv'], v['cpn_cost'], v['total_cost'], v['unsub'], v['mid_exit']])
ws2.append(['合计', tot['pool'], tot['reach'], sum(len(out[c]['steps']) for c in out),
            tot['touch'], '—', '—', tot['conv'], tot['gmv'], tot['cpn'], tot['total'],
            tot['unsub'], tot['mid_exit']])
autowidth(ws2, [6, 11, 11, 8, 13, 15, 13, 13, 13, 12, 14, 11, 16])
wrap_all(ws2, 3)

ws3 = wb.create_sheet('合规校验')
write_title(ws3, '沉睡新客唤醒触达规则配置表 · Sheet3 合规校验（W-01~08/CP-01~05）', 4)
ws3.append([])
hdr3 = ['校验项', '规则', '结果', '说明']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
rows3 = [
 ['频控-序列内', 'W-02任一7天≤2次', '合规', 'S1: D0/D3同周2次，其余时点两两间隔≥7天；S2: D0/D4同周2次，其余间隔≥8天；S3: D0/D5同周2次，其余间隔≥11天；S4: 全部时点间隔≥8天各1次；大促周放宽≤3次亦合规'],
 ['频控-备选冲突', 'W-02', 'W-21不纳入', W21_conflict + '；行为触发型与固定时点序列叠加不可控'],
 ['静默时段', 'W-03', '合规', '全部营销触达安排北京时间8:00-22:00；沉睡人群夜间禁发'],
 ['退出条件', 'W-04', '合规', '唤醒成功/退订/投诉/退款中四类退出均覆盖；退款中仅暂停券步骤（W-02/W-07/W-08/W-10/W-12/W-14/W-15/W-17/W-19/W-20），内容类步骤继续'],
 ['疲劳度控制', 'W-05', '合规', '疲劳值=累计无响应营销触达次数，响应清零；阈值S1=4/S2=4/S3=3/S4=3达阈值退出标记「疲劳退出」；90天冷却期+期满未购转流失域（>1095天）；预计序列中途退出（疲劳+自然）合计%.1f人' % tot['mid_exit']],
 ['去重', 'W-06', '合规', '同一事件24h不重复触发；同模板30天不重复'],
 ['券政策', 'CP-01~05', '合规', '20条可配置步骤中14个券步骤面额$6~$14均≤客单×15%（上限$11.40~$19.20）；门槛$54~$100均≥客单×70%（下限$53.20~$89.60）；有效期≤7天/收口券72h；每发券步骤限领1次、自然季营销券≤4张'],
 ['备选步骤评估', 'W-02/CP-01', '不纳入', 'W-21行为触发Push与S2固定时点叠加致同周3次>2上限→不纳入本期；W-22大额回归券$15>S4客单×15%上限$11.40→CP-01违规不纳入'],
 ['非本域排除', '附件01', '不纳入', 'D-01首单后<90天激活窗口属新客激活序列；D-02末次购买>1095天属流失域召回，均不在沉睡新客唤醒配置范围'],
 ['KPI核对', '附件05', '全部达标', '总成本$%.2f≤$2,600；预期唤醒转化%d人≥350；GMV $%s≥$35,000；券成本$%.2f≤$2,500；退订%.1f人≤%.1f人(2%%)；频控100%%合规；4层全覆盖' % (tot['total'], tot['conv'], format(tot['gmv'], ','), tot['cpn'], tot['unsub'], tot['reach'] * 0.02)],
]
for r in rows3:
    ws3.append(r)
autowidth(ws3, [16, 14, 14, 100])
wrap_all(ws3, ws3.max_row - len(rows3) + 1)

ws4 = wb.create_sheet('汇总')
write_title(ws4, '沉睡新客唤醒触达规则配置表 · Sheet4 汇总与KPI核对（附件05口径）', 3)
ws4.append([])
ws4.append(['指标', '数值/判定', '口径说明']); style_header(ws4, ws4.max_row, 3)
rows4 = [
 ('沉睡新客池规模', '13,000人', '附件01四层合计（首单后90~1095天未复购且累计订单=1）'),
 ('配置规则数', '20条=4层×5步', 'W-01~20可配置步骤；备选W-21/W-22与非本域D-01/D-02未纳入'),
 ('可触达人数合计', format(tot['reach'], ','), 'Σ层人数×可触达率'),
 ('预期唤醒转化合计', format(tot['conv'], ','), 'Σ可触达×预期唤醒率（W-08），基准约%.0f人增量约%d人' % (tot['base_conv'], tot['incr'])),
 ('唤醒预期GMV合计', '$' + format(tot['gmv'], ','), 'Σ预期唤醒×客单价均值'),
 ('触达成本合计', '$' + format(tot['touch'], ',.2f'), 'W-07：Σ发送人次×子渠道单触成本'),
 ('券成本合计', '$' + format(tot['cpn'], ',.2f'), 'CP-05：预期转化×60%×券面额均值'),
 ('序列总成本合计', '$' + format(tot['total'], ',.2f'), '触达成本+券成本'),
 ('月退订人数', format(tot['unsub'], ','), 'Σ发送人次×子渠道退订率'),
 ('序列中途退出人数', format(tot['mid_exit'], ','), '疲劳退出+自然流失（覆盖衰减残差）'),
 ('末步完成触达人数', format(tot['fin'], ','), 'Σ可触达×末步预计覆盖率'),
 ('KPI-总成本', '达标（$%.2f≤$2,600，%.1f%%）' % (tot['total'], tot['total'] / 2600 * 100), '附件05'),
 ('KPI-唤醒转化', '达标（%d人≥350）' % tot['conv'], '附件05'),
 ('KPI-GMV', '达标（$%s≥$35,000）' % format(tot['gmv'], ','), '附件05'),
 ('KPI-券成本', '达标（$%.2f≤$2,500，%.1f%%）' % (tot['cpn'], tot['cpn'] / 2500 * 100), '附件05'),
 ('KPI-退订', '达标（%.1f人≤%.1f人）' % (tot['unsub'], tot['reach'] * 0.02), '附件05'),
 ('KPI-频控', '达标（4层单周最大触达%s，均≤2次）' % '/'.join(str(MAXW[c]) for c in ['S1', 'S2', 'S3', 'S4']), 'W-02'),
 ('KPI-疲劳退出', '达标（20条序列100%%配置疲劳阈值+90天冷却）', 'W-05'),
]
for r in rows4:
    ws4.append(list(r))
autowidth(ws4, [24, 66, 44])
wrap_all(ws4, 3)
wb.save(os.path.join(DEL, '沉睡新客唤醒触达规则配置表.xlsx')); print('deliverable done')

# ============ 15. stats.json ============
stats = dict(
    base_date=BASE_DATE, window=WINDOW,
    pool=TOTAL,
    layers={c: dict(name=v['name'], num=v['num'], aov=v['aov'], base=v['base'],
                    coef=v['coef'], rate=v['rate'], reach=v['reach'], conv=v['conv'],
                    gmv=v['gmv'], touch=v['touch'], avg_cpn=v['avg_cpn'],
                    cpn_cost=v['cpn_cost'], total_cost=v['total_cost'], unsub=v['unsub'],
                    mid_exit=v['mid_exit'], fin=v['fin'], T=v['T'],
                    base_conv=v['base_conv'], incr=v['incr']) for c, v in out.items()},
    steps=[dict(rid=s[0], layer=s[1], step=s[2], delay=s[3], ch=s[4], face=s[5],
                thr=s[6], valid=s[7], cov=s[8], pri=s[9], status=s[11]) for s in STEPS],
    maxw=MAXW,
    coupon_checks=coupon_checks, coupon_all_ok=all(c['ok'] for c in coupon_checks),
    w22_check=w22_check, w21_conflict=W21_conflict,
    totals=tot, kpi_results=[dict(metric=k[0], value=k[1], target=k[2], ok=k[3]) for k in kpi_results],
    kpi_all_ok=all(k[3] for k in kpi_results),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
