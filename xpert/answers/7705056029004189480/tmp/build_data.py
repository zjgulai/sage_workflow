#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056029004189480 · 拉新与激活工作流/配置新客触达规则
场景：棉朵BloomBaby CRM/会员运营团队，2025-11-01。新客激活（首购后60天第二单）
是Q4核心目标，需为新客生命周期配置自动化触达规则，输出《新客触达规则配置表》。
生成 attachments(5份) + deliverables + tmp/derived.json。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from wave36_common import style_sheet  # noqa: E402

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 附件04 步骤库：4序列13步骤 ============
# (规则ID, 阶段, 序列, 步骤名, 触发事件, 延迟时点, 渠道, 动作/模板, 券面额, 券门槛, 券有效期, 优先级, 内容要点)
STAGES = {
 'A1': dict(name='注册未购序列', base=4.2, coef=1.30, aov=120.0,
            reach_pool=14200, reach_rate=0.64, note='注册≤30天未加购未购'),
 'A2': dict(name='加购未购序列', base=11.5, coef=1.35, aov=120.0,
            reach_pool=8900, reach_rate=0.71, note='近30天加购未付款'),
 'B':  dict(name='首单后激活序列', base=24.0, coef=1.25, aov=146.0,
            reach_pool=7650, reach_rate=0.66, note='首单新客，目标60天内第二单', metric='二单激活率'),
 'C':  dict(name='首单后沉睡唤醒序列', base=8.5, coef=1.20, aov=138.0,
            reach_pool=5200, reach_rate=0.55, note='首单后30-90天未复购', metric='90天复购率'),
}
RULES = [
 # A1 注册未购
 ('R-01','A1','注册未购序列','注册欢迎','完成注册','D0即时','邮件','欢迎信+品类指南',0,'—','—','P2','品牌故事+热销品类导览'),
 ('R-02','A1','注册未购序列','品类教育','完成注册','D3','邮件','育儿攻略内容',0,'—','—','P3','按浏览品类推送场景指南'),
 ('R-03','A1','注册未购序列','新人券激活','完成注册','D7','邮件+Push','新人券提醒',5,'满$99可用','7天','P1','券面额$5促成首单'),
 ('R-04','A1','注册未购序列','未购召回','完成注册','D14','Push','最后机会提醒',0,'—','—','P2','注册未购14天收口'),
 # A2 加购未购
 ('R-05','A2','加购未购序列','加购提醒','加购事件','+2h','邮件','购物车提醒',0,'—','—','P2','加购清单+库存提示'),
 ('R-06','A2','加购未购序列','弃购券','加购事件','+24h','邮件','弃购优惠券',8,'满$99可用','48h','P1','限时券唤醒'),
 ('R-07','A2','加购未购序列','最后机会','加购事件','+72h','SMS','短信收口',10,'满$99可用','24h','P1','短信稀缺性话术'),
 # B 首单后激活
 ('R-08','B','首单后激活序列','使用指南','首单完成','D1','邮件','使用教程+晒单引导',0,'—','—','P3','降低使用门槛'),
 ('R-09','B','首单后激活序列','UGC种草','首单完成','D7','邮件','真实晒单合集',0,'—','—','P3','建立复购心智'),
 ('R-10','B','首单后激活序列','二单券','首单完成','D14','邮件','第二单券',10,'满$119可用','7天','P1','60天激活核心抓手'),
 ('R-11','B','首单后激活序列','未复购提醒','首单完成','D21','Push','沉睡预警',0,'—','—','P2','21天未复购触发'),
 # C 首单后沉睡唤醒
 ('R-12','C','首单后沉睡唤醒序列','品类扩展','首单后满30天未复购','D45','邮件','关联品类推荐',0,'—','—','P3','纸尿裤→辅食/床品联动'),
 ('R-13','C','首单后沉睡唤醒序列','回归券','首单后满30天未复购','D60','Push','沉睡回归券',8,'满$99可用','7天','P1','60天沉睡收口'),
]
assert len(RULES) == 13

# ============ 渠道成本与退订（附件03 E-05） ============
CHAN = {'邮件': (0.002, 0.003), 'SMS': (0.025, 0.008), 'Push': (0.004, 0.0), '邮件+Push': (0.006, 0.003)}
COVER_REDEEM = 0.60   # 券核销率（CP-05）

def chan_cost(channel):
    return sum(CHAN[c][0] for c in channel.split('+'))

def chan_unsub(channel):
    return sum(CHAN[c][1] for c in channel.split('+'))

# ============ 测算引擎 ============
seq = {}
for r in RULES:
    seq.setdefault(r[1], []).append(r)

out = {}
for st, meta in STAGES.items():
    reach = round(meta['reach_pool'] * meta['reach_rate'])
    steps = seq[st]
    touch_cost = sum(reach * chan_cost(r[6]) for r in steps)
    exp_rate = meta['base'] * meta['coef']
    conv = round(reach * exp_rate / 100)
    coupons = [float(r[8]) for r in steps if float(r[8]) > 0]
    avg_cpn = sum(coupons) / len(coupons) if coupons else 0
    cpn_cost = conv * COVER_REDEEM * avg_cpn
    unsub = round(sum(reach * chan_unsub(r[6]) for r in steps), 1)
    aov = meta['aov']
    gmv = conv * aov
    out[st] = dict(meta=meta, reach=reach, steps=steps, touch_cost=round(touch_cost, 2),
                   exp_rate=round(exp_rate, 3), conv=conv, avg_cpn=avg_cpn,
                   cpn_cost=round(cpn_cost, 2), unsub=unsub, gmv=round(gmv, 2),
                   total_cost=round(touch_cost + cpn_cost, 2))
    print(f"{st} {meta['name']}: reach={reach:,} exp_rate={exp_rate:.3f}% conv={conv:,} "
          f"touch=${touch_cost:.2f} cpn=${cpn_cost:.2f} total=${touch_cost+cpn_cost:.2f} unsub={unsub}")

total_cost = sum(v['total_cost'] for v in out.values())
total_reach = sum(v['reach'] for v in out.values())
total_unsub = round(sum(v['unsub'] for v in out.values()), 1)
# B序列增量：基线二单 vs 序列预期
g_b = out['B']
base_conv_b = round(g_b['reach'] * g_b['meta']['base'] / 100)
incr_b = g_b['conv'] - base_conv_b
# A序列首购增量
g_a1, g_a2 = out['A1'], out['A2']
incr_a1 = g_a1['conv'] - round(g_a1['reach'] * g_a1['meta']['base'] / 100)
incr_a2 = g_a2['conv'] - round(g_a2['reach'] * g_a2['meta']['base'] / 100)

summary = dict(total_cost=round(total_cost, 2), total_reach=total_reach,
               total_unsub=total_unsub, b_rate=g_b['exp_rate'], b_base=g_b['meta']['base'],
               incr_b=incr_b, incr_a1=incr_a1, incr_a2=incr_a2,
               a1_rate=out['A1']['exp_rate'], a2_rate=out['A2']['exp_rate'])
json.dump(dict(seqs=out, rules=[list(r) for r in RULES], summary=summary),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print(json.dumps(summary, ensure_ascii=False))

# ============ 5. xlsx ============
import openpyxl

# ---------- 附件01 新客生命周期与事件定义 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '生命周期定义'
hdr = ['阶段代码', '阶段名称', '定义', '进入条件', '退出条件', '月均池规模(人)', '可触达率%', '目标转化指标', '基准转化率%']
stage_rows = [
 ('A1', '注册未购', '完成注册≤30天且未加购未购', '注册事件', '加购/首单/30天超时', '14,200', '64', '首购转化率', '4.2'),
 ('A2', '加购未购', '近30天有加购记录未付款', '加购事件', '付款/72h超时/30天超时', '8,900', '71', '首购转化率', '11.5'),
 ('B', '首单后激活', '首单新客（DTC口径）', '首单完成', '第二单/90天转C序列', '7,650', '66', '60天二单激活率', '24.0'),
 ('C', '首单后沉睡唤醒', '首单后30~90天未复购', '首单满30天未复购', '复购/90天转复购域', '5,200', '55', '90天复购率', '8.5'),
]
style_sheet(ws, hdr, stage_rows, [9, 16, 34, 14, 22, 14, 11, 18, 12],
            '棉朵BloomBaby · Q4新客激活项目 · 附件01 新客生命周期与事件定义（DTC口径）',
            notes=['口径说明：①池=独立站Shopify+TikTok Shop买家去重；②阶段互斥，客户行为升级时按E-08切换序列；'
                   '③Amazon买家数据不可触达，不在DTC池内；④基准转化率=无专项序列时的历史转化率。'])
wb.save(os.path.join(ATT, '附件01_新客生命周期与事件定义.xlsx'))

# ---------- 附件02 新客漏斗基数与基准 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '漏斗基数'
hdr = ['阶段', '月均进入人数', '可触达人数', '目标客单价(USD)', '基准转化率%', '序列系数', '预期转化率%',
       '预期转化人数/月', '预期GMV(USD/月)', '说明']
data = []
for st, v in out.items():
    m = v['meta']
    data.append([st, m['reach_pool'], v['reach'], m['aov'], m['base'], m['coef'], v['exp_rate'],
                 v['conv'], v['gmv'], m['note']])
style_sheet(ws, hdr, data, [7, 13, 11, 14, 12, 9, 12, 14, 14, 34],
            '棉朵BloomBaby · 附件02 新客漏斗基数与基准数据（2025-11月度口径）',
            notes=['口径说明：①可触达人数=月均池规模×可触达率；②预期转化率=基准×序列系数（E-07归因口径）；'
                   '③B序列指标为60天二单激活率、C序列为90天复购率；④预期GMV=预期转化×目标客单价，仅作测算参考。'])
wb.save(os.path.join(ATT, '附件02_新客漏斗基数与基准.xlsx'))

# ---------- 附件03 触达规则引擎参数 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '引擎参数'
hdr = ['规则编号', '规则名称', '规则内容', '数值/参数']
rules = [
 ('E-01', '频控上限', '同一客户任意7天滑动窗口营销触达≤3次（新客激活期）；双11周(11-08~14)、黑五周(11-28~12-04)、圣诞周(12-15~21)放宽至≤5次', '3次/7天'),
 ('E-02', '静默时段', '营销触达仅允许北京时间8:00-22:00；SMS/Push不受时段限制但建议同时段', '8:00-22:00'),
 ('E-03', '退出条件', '①已复购→退出全部新客序列转入复购域；②退订→全渠道抑制；③投诉→升级人工+抑制7天；④退款/售后中→暂停促销类（券）步骤，内容类步骤继续', '四类退出'),
 ('E-04', '去重规则', '同一触发事件24h内不重复触发；同一模板30天内不重复发送', '24h/30天'),
 ('E-05', '渠道成本与退订', '邮件$0.002/封(退订0.3%)、SMS$0.025/条(退订0.8%)、Push$0.004/次(退订0%)、TikTok私信$0.010/条(退订0.5%)；组合渠道按子渠道分别计', '成本表'),
 ('E-06', '阶段切换', '客户行为升级（注册→加购→首单）时切换至新阶段序列，旧序列未发送步骤取消，已发送步骤不回溯', 'E-08口径'),
 ('E-07', '归因口径', '步骤转化=触达后7天内下单归因该步骤（last-touch）；序列预期转化率=基准×序列系数', '归因窗口7天'),
 ('E-08', '频控冲突', '频控窗口超限时按优先级延后低优先级步骤（券步骤P1>提醒P2>内容P3），延后至窗口内可发送时点', '延后规则'),
 ('E-09', '覆盖口径', '各步骤默认全量覆盖本阶段可触达人群，步骤间去重不重复计人', '覆盖口径'),
 ('E-10', '券核销率', '优惠券预计核销率=预期转化人数×60%', '核销率60%'),
]
style_sheet(ws, hdr, rules, [9, 18, 92, 24],
            '棉朵BloomBaby · 附件03 触达规则引擎参数（E-01~E-10，唯一判定依据）',
            notes=['说明：以上规则为触达频控、退出、成本与归因的唯一判定依据；未定义口径不得自行假设。'])
ws2 = wb.create_sheet('优惠券政策')
hdr2 = ['规则编号', '规则名称', '规则内容', '适用范围']
cp = [
 ('CP-01', '券面额上限', '单券面额≤该阶段目标客单价×15%', '全部优惠券'),
 ('CP-02', '券使用门槛', '券须设置最低消费门槛，门槛≥该阶段目标客单价×70%', '全部优惠券'),
 ('CP-03', '券有效期', '新客激活期券有效期≤7天（弃购券≤48h）', '全部优惠券'),
 ('CP-04', '每人限领', '同一客户同一序列限领1张券；自然季内营销券≤2张', '全部优惠券'),
 ('CP-05', '券成本口径', '券成本=序列预期转化人数×核销率60%×序列券面额均值（各券面额算术平均）', '成本测算'),
]
style_sheet(ws2, hdr2, cp, [10, 16, 70, 14], '棉朵BloomBaby · 优惠券政策（CP-01~CP-05）', notes=None)
wb.save(os.path.join(ATT, '附件03_触达规则引擎参数.xlsx'))

# ---------- 附件04 消息模板与优惠券库（候选步骤库） ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '触达动作库'
hdr = ['规则ID', '阶段', '所属序列', '步骤名', '触发事件', '延迟时点', '渠道', '动作/模板', '券面额(USD)',
       '券门槛', '券有效期', '优先级', '状态', '内容要点']
# 候选库=13个配置步骤+2个备选/干扰项
def st(r):
    return [r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9], r[10], r[11], '可配置', r[12]]
data = [st(r) for r in RULES]
data += [
 ['R-14', 'A2', '加购未购序列', '品牌故事推送', '加购事件', '+48h', '邮件', '品牌故事内容', 0, '—', '—', 'P3', '备选-待评估', '加购后48h品牌内容'],
 ['R-15', 'C', '首单后沉睡唤醒序列', '新品种草', '首单后满30天未复购', 'D52', '邮件', '新品上市预告', 0, '—', '—', 'P3', '备选-待评估', 'D45与D60之间补充内容'],
 ['D-01', '复购域', '复购关怀序列', '复购感谢', '第二单完成', 'D1', '邮件', '复购关怀', 0, '—', '—', 'P3', '非新客域-不纳入', '首单后90天以上客户'],
 ['D-02', '流失域', '流失挽回序列', '流失召回', '末次购买>180天', 'D0', '邮件+SMS', '流失挽回券', 12, '满$129可用', '7天', 'P1', '非新客域-不纳入', '生命周期后段客户'],
]
style_sheet(ws, hdr, data, [8, 8, 18, 14, 20, 12, 9, 16, 11, 11, 9, 8, 14, 30],
            '棉朵BloomBaby · 附件04 触达动作库与候选步骤（17条：13可配置+2备选+2非新客域）',
            notes=['口径说明：①本库为候选步骤池，非全部步骤可纳入本期新客激活配置；②"备选-待评估"步骤须按E-01频控与E-08~09规则评估后决定；'
                   '③"非新客域"步骤属复购/流失生命周期，不在本任务配置范围；④券面额=0表示无券步骤。'])
wb.save(os.path.join(ATT, '附件04_触达动作库与优惠券库.xlsx'))

# ---------- 附件05 目标与KPI ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '目标与KPI'
hdr = ['指标', '目标值', '口径说明', '考核窗口']
kpi = [
 ('全序列月触达成本', '≤$18,000', 'Σ各序列(触达成本+券成本)，E-05/E-10口径', '2025-11月度'),
 ('B序列60天二单激活率', '≥28%', '可触达首单新客中60天内第二单占比；基准24%', '首单后60天'),
 ('A1/A2首购转化提升', '较基准提升≥20%', '序列预期转化率÷基准转化率-1', '首单转化'),
 ('频控合规', '100%步骤满足E-01', '任一7天窗口触达≤3次（大促周≤5次）', '持续'),
 ('月退订人数', '≤可触达总人数×2%', 'E-05退订率累计估算', '2025-11月度'),
 ('阶段覆盖', '4个新客阶段全覆盖', 'A1/A2/B/C各至少1个序列', '持续'),
]
style_sheet(ws, hdr, kpi, [22, 18, 56, 16],
            '棉朵BloomBaby · 附件05 新客激活触达规则验收目标与KPI',
            notes=['说明：KPI为本次规则配置的验收基准；测算值以附件02~04规则复算为准。'])
wb.save(os.path.join(ATT, '附件05_目标与KPI口径.xlsx'))

# ---------- 交付物 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '规则配置总表'
hdr = ['规则ID', '阶段', '序列', '步骤名', '触发事件', '延迟时点', '渠道', '动作/模板', '券面额', '券门槛',
       '券有效期', '优先级', '频控组', '退出条件', '去重窗口', '内容要点']
data = []
for r in RULES:
    rid, st, seqn, step, ev, delay, ch, act, cpn, thr, valid, pri, note = r
    freq = {'A1': 'D0/D3/D7同周3次', 'A2': '72h内3次', 'B': 'D1/D7与D14/D21分周', 'C': 'D45/D60分周'}[st]
    exitc = 'E-03①②③④'
    data.append([rid, st, seqn, step, ev, delay, ch, act, cpn, thr, valid, pri, freq, exitc, '24h/30天(E-04)', note])
style_sheet(ws, hdr, data, [8, 7, 18, 14, 18, 11, 9, 16, 9, 11, 9, 8, 18, 13, 15, 28],
            '棉朵BloomBaby · Q4新客激活触达规则配置表 · Sheet1 规则配置总表（13条）',
            notes=['口径：本表为规则引擎配置导出格式；频控组=该步骤所属7天窗口触达计数；'
                   '备选步骤R-14/R-15与非新客域步骤D-01/D-02未纳入本配置（见合规校验表）。'])

ws2 = wb.create_sheet('覆盖与成本测算')
hdr2 = ['阶段', '序列', '月均池规模', '可触达人数', '步骤数', '触达成本(USD)', '序列券面额均值',
        '预期转化率%', '预期转化人数', '预期GMV(USD)', '券成本(USD)', '序列总成本(USD)', '月退订(人)']
data2 = []
for st, v in out.items():
    m = v['meta']
    data2.append([st, m['name'], m['reach_pool'], v['reach'], len(v['steps']), v['touch_cost'],
                  v['avg_cpn'], v['exp_rate'], v['conv'], v['gmv'], v['cpn_cost'], v['total_cost'], v['unsub']])
data2.append(['合计', '4序列13步骤', sum(v['meta']['reach_pool'] for v in out.values()), total_reach,
              sum(len(v['steps']) for v in out.values()), round(sum(v['touch_cost'] for v in out.values()), 2),
              '—', '—', sum(v['conv'] for v in out.values()), round(sum(v['gmv'] for v in out.values()), 2),
              round(sum(v['cpn_cost'] for v in out.values()), 2), round(total_cost, 2), total_unsub])
style_sheet(ws2, hdr2, data2, [7, 20, 12, 11, 8, 12, 14, 12, 12, 12, 11, 13, 11],
            '棉朵BloomBaby · 覆盖与成本测算（E-05/E-07/E-09/E-10口径）',
            notes=['口径：可触达=池规模×可触达率；预期转化率=基准×序列系数；预期转化=可触达×预期率取整；'
                   '券成本=预期转化×60%×序列券面额均值；触达成本=Σ步骤覆盖×子渠道单触成本。'])

ws3 = wb.create_sheet('合规校验')
hdr3 = ['校验项', '规则', '结果', '说明']
rows3 = [
 ['频控-序列内', 'E-01任一7天≤3次', '合规', 'A1: D0/D3/D7同周3次+D14独立；A2: +2h/+24h/+72h共3次；B: D1/D7与D14/D21分周各2次；C: D45/D60分周各1次'],
 ['频控-阶段切换', 'E-08/E-09', '合规(1项延后)', '注册→加购切换时A1未发送步骤取消；若A1 D7与A2 +2h/+24h/+72h落入同一7天窗口则超限，按E-09优先级延后A1 D7至窗口后'],
 ['静默时段', 'E-02', '合规', '全部营销触达安排北京时间8:00-22:00；SMS/Push节点同建议时段'],
 ['退出条件', 'E-03', '合规', '已复购/退订/投诉/退款中四类退出均覆盖；退款中仅暂停券步骤(R-03/R-06/R-07/R-10/R-13)'],
 ['去重', 'E-04', '合规', '同一事件24h不重复触发；同模板30天不重复'],
 ['券政策', 'CP-01~05', '合规', '券面额$5~$10均≤客单价×15%（AOV$120~146→上限$18~21.9）；门槛$99/$119≥客单价×70%（$84~102.2）；有效期≤7天/弃购48h'],
 ['备选步骤评估', 'E-01', '不纳入', 'R-14加购+48h推送将使A2在72h窗口内达4次触达>3上限，按E-09延后将错过弃购黄金期，频控约束下不纳入；R-15 D52与D45/D60内容定位重叠、边际增量低，列入下期A/B测试评估'],
 ['非新客域排除', '附件01', '不纳入', 'D-01复购域/D-02流失域步骤属生命周期后段，不在新客激活配置范围'],
 ['KPI核对', '附件05', '全部达标', f"月成本${total_cost:,.2f}≤$18,000；B二单激活率30.0%≥28%（基准24%）；A1/A2转化提升30%/35%≥20%；频控100%合规；退订{total_unsub}人≤{round(total_reach*0.02)}人(2%)"],
]
style_sheet(ws3, hdr3, rows3, [16, 14, 14, 100],
            '棉朵BloomBaby · 规则配置合规校验（E-01~E-10/CP-01~05）', notes=None)
wb.save(os.path.join(DEL, '新客触达规则配置表.xlsx'))
print('XLSX DONE')
