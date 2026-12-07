#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056707437399862 · 商家风险治理工作流/配置商家风险限制（B4·新商家准入）
场景：朵芽母婴跨境平台 Dooya，2025-11-01（双11启动日）。
Q4准入周，16家新商家入驻申请待评审：完成准入风险评分→准入结论→
为通过商家配置观察期风险限制参数（保证金/账期/佣金/SKU/上新/广告/大促/提现）
及观察期升降级触发条件。

产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
数据源：tmp/wave62_common.py APPLICANTS（16家申请池）+ RL_MATRIX 观察期映射。
"""
import json, os, sys, math
import openpyxl
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave62_common as W
from wave36_common import style_sheet  # noqa: E402

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

ASOF_TXT = '2025-11-01'

# ============ 准入评分模型（AS规则，全部可复算） ============
Q_W = dict(q1=0.30, q2=0.25, q3=0.20, q4=0.15, q5=0.10)
CAT_DEP_BASE = {"高": 8.0, "中": 4.0, "低": 2.0}   # 类目基础保证金率%（Q4用）
CAT_Q3 = {"高": 50, "中": 75, "低": 90}           # 类目风险分
REL_PEN = {0: 0, 1: 6, 2: 12}                      # 关联商家数扣分，>=3为22

def score_applicant(a):
    mid, name, cat, cr, st, qp, co, cd, rn, g, cap, y, note = a
    q1 = float(qp)
    q2 = max(0.0, 100 - co * 18 - cd * 30 - REL_PEN.get(rn, 22))
    q3 = float(CAT_Q3[cr])
    req0 = g * CAT_DEP_BASE[cr] / 100
    q4 = min(100.0, cap / req0 * 100) if req0 > 0 else 100.0
    ys = 100 if y >= 10 else 95 if y >= 8 else 85 if y >= 6 else 75 if y >= 5 else 60 if y >= 4 else 45 if y >= 3 else 30
    pf = 1.0 if g >= 100000 else 0.95 if g >= 50000 else 0.9 if g >= 30000 else 0.85
    q5 = ys * pf * (0.9 if st == '个体' else 1.0)
    total = Q_W['q1'] * q1 + Q_W['q2'] * q2 + Q_W['q3'] * q3 + Q_W['q4'] * q4 + Q_W['q5'] * q5
    return dict(q1=round(q1, 1), q2=round(q2, 1), q3=q3, q4=round(q4, 1), q5=round(q5, 1), total=round(total, 1))

def conclude(a, sc):
    mid, name, cat, cr, st, qp, co, cd, rn, g, cap, y, note = a
    events = co + cd + rn
    if qp < 80:
        return '退回补件', None
    if cd >= 1 or rn >= 3:
        return '转人工复核', band(sc['total'])
    if sc['total'] < 60 or (sc['total'] < 70 and events >= 3):
        return '不予准入', 'D'
    return band(sc['total']), band(sc['total'])

def band(t):
    if t >= 85: return 'A'
    if t >= 75: return 'B'
    if t >= 60: return 'C'
    return 'D'

# ============ 观察期限制映射（OR矩阵） ============
# 档位 -> (观察期天数, dep_pct基础, settle_days, comm_add, sku_cap, new_cap, ad_pct, promo, withdraw, 分期)
OBS = {
    'A': dict(days=90,  dep=4.0,  settle=20, comm=0.5, sku=40, new=15, ad=8.0, promo='全部大促可参与', wd='正常T+20', split=False),
    'B': dict(days=120, dep=8.0,  settle=30, comm=1.5, sku=20, new=5,  ad=4.0, promo='限量参与（单活动≤2个类目）', wd='延长T+30+抽检', split=False),
    'C': dict(days=180, dep=15.0, settle=45, comm=3.0, sku=10, new=2,  ad=0.0, promo='禁止参与', wd='T+45人工审核', split=True),
}

def obs_params(a, band_):
    """返回观察期限制参数dict；band_为A/B/C评估档"""
    mid, name, cat, cr, st, qp, co, cd, rn, g, cap, y, note = a
    o = OBS[band_]
    dep_pct = o['dep'] + (2.0 if cr == '高' else 0.0)
    dep_req = round(g * dep_pct / 100)
    dep_gap = max(0, dep_req - cap)
    new_cap = math.floor(o['new'] * 0.5) if cr == '高' else o['new']
    ad_pct = o['ad'] * (0.7 if cr == '高' else 1.0)
    ad_cap = round(g * ad_pct / 100)
    return dict(days=o['days'], dep_pct=dep_pct, dep_req=dep_req, dep_cur=cap, dep_gap=dep_gap,
                settle=o['settle'], comm=o['comm'], sku=o['sku'], new=new_cap, ad_pct=round(ad_pct, 2),
                ad_cap=ad_cap, promo=o['promo'], wd=o['wd'], split=o['split'])

# ============ 计算全部申请 ============
APPS = []
for a in W.APPLICANTS:
    sc = score_applicant(a)
    concl, oband = conclude(a, sc)
    lim = obs_params(a, oband) if oband in OBS else None
    APPS.append(dict(a=a, sc=sc, concl=concl, band=oband, lim=lim))

ORDER = [x['a'][0] for x in APPS]

# ============ 附件01 新商家准入申请表 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '准入申请表'
hdr = ['申请编号', '商家名称', '主营类目', '类目风险等级', '主体类型', '资质完整度%', '其他平台处罚次数',
       '本平台关联店铺处罚次数', '关联商家数', '计划月GMV(USD)', '可缴保证金(USD)', '行业年限(年)', '申请备注']
rows = [[a[0], a[1], a[2], a[3], a[4], a[5], a[6], a[7], a[8], a[9], a[10], a[11], a[12]] for a in W.APPLICANTS]
style_sheet(ws, hdr, rows, [10, 14, 12, 10, 8, 11, 13, 15, 10, 14, 13, 11, 40],
            f'朵芽Dooya · 附件01 新商家准入申请表（Q4准入周受理，基准日{ASOF_TXT}）',
            notes=['口径说明：①本表为申请人自报与平台核查合并的原始申请数据，不含评分与结论；②资质完整度%=核心经营资质（营业执照/类目资质/生产许可/检测报告）齐全项占比；③关联商家数=同收款账户/同法人/同注册地址的在册或历史商家数；④计划月GMV=申请人申报的预计月成交规模（USD）。'])
wb.save(os.path.join(ATT, '附件01_新商家准入申请表.xlsx'))

# ============ 附件02 准入评分规则 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '准入评分规则'
hdr = ['规则编号', '评分维度', '权重', '计分规则', '取值范围', '说明']
rows = [
 ['AS-01', 'Q1 资质完整度', '30%', 'Q1=资质完整度%（0-100直接取值）', '0-100', '核心经营资质齐全项占比，申请表字段直接引用'],
 ['AS-02', 'Q2 主体合规', '25%', 'Q2=max(0, 100−其他平台处罚×18−本平台关联处罚×30−关联商家扣分)；关联商家扣分：0家=0、1家=6、2家=12、≥3家=22', '0-100', '处罚次数以近24个月滚动统计；关联商家数含在册与历史注销'],
 ['AS-03', 'Q3 类目风险', '20%', '高风险类目=50、中风险类目=75、低风险类目=90', '50/75/90', '类目风险等级以附件05类目目录为准'],
 ['AS-04', 'Q4 保证金覆盖', '15%', 'Q4=min(100, 可缴保证金÷(计划月GMV×类目基础保证金率)×100)；类目基础保证金率：高8%/中4%/低2%', '0-100', '衡量申请人缴费能力对计划规模的覆盖度'],
 ['AS-05', 'Q5 经营基础', '10%', 'Q5=年限分×规模系数×主体系数；年限分：≥10年=100、≥8=95、≥6=85、≥5=75、≥4=60、≥3=45、<3=30；规模系数：计划GMV≥$100k=1.0、≥$50k=0.95、≥$30k=0.9、<$30k=0.85；个体户×0.9', '0-100', '行业年限与申报规模共同反映经营稳定性'],
 ['AS-06', '加权总分', '100%', '总分=0.30×Q1+0.25×Q2+0.20×Q3+0.15×Q4+0.10×Q5', '0-100', '保留1位小数'],
 ['AS-07', '档位划分', '—', '直接准入≥85；有条件准入75-84.99；缓入观察60-74.99；不予准入=触发AS-10任一条件', 'A/B/C/D', '档位为观察期参数映射依据（附件03）；AS-08/AS-09前置结论优先于档位'],
 ['AS-08', '前置否决-补件', '—', '资质完整度<80% → 结论=退回补件，不进入正式评审（总分仍计算备查）', '—', '补件后30日内有效，逾期重新受理'],
 ['AS-09', '前置否决-复核', '—', '本平台关联店铺处罚≥1次 或 关联商家数≥3家 → 结论=转人工复核，档位按总分预标，关联核查完成前不生效', '—', '复核SLA=5个工作日'],
 ['AS-10', '不予准入', '—', '总分<60；或 总分<70且主体风险事件（其他平台处罚+本平台关联处罚+关联商家数）合计≥3 → 结论=不予准入', '—', '不予准入可在90日后重新申请'],
 ['AS-11', '取整口径', '—', '金额取整到美元；比例保留2位小数；总分保留1位小数；Q4/Q5计算值保留1位小数后再加权', '—', '全部中间值不四舍五入进位，仅最终展示位取整'],
]
style_sheet(ws, hdr, rows, [10, 18, 8, 80, 12, 46],
            '朵芽Dooya · 附件02 新商家准入评分规则（AS-01~AS-11，唯一计分依据）',
            notes=['口径说明：①评分对象为Q4准入周16家申请商家；②所有输入字段来自附件01，计分规则本表为唯一依据，不得使用申请人自报结论；③档位仅决定观察期参数映射，不代表正式风险等级。'])
wb.save(os.path.join(ATT, '附件02_准入评分规则.xlsx'))

# ============ 附件03 观察期风险限制矩阵 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '观察期限制矩阵'
hdr = ['规则编号', '评估档位', '观察期天数', '保证金率（占计划月GMV）', '结算账期', '佣金附加', '在售SKU上限',
       '月上新上限', '广告预算占比', '大促资格', '提现规则', '保证金缴纳']
rows = []
for b, label, o in [('A', '直接准入', OBS['A']), ('B', '有条件准入', OBS['B']), ('C', '缓入观察', OBS['C'])]:
    dep_desc = f"{o['dep']}%（高风险类目+2pct）"
    new_desc = f"{o['new']}（高风险类目减半）"
    ad_desc = f"{o['ad']}%（高风险类目×0.7）"
    rows.append([f'OR-0{["A","B","C"].index(b)+1}', label, o['days'], dep_desc, f"T+{o['settle']}", f"+{o['comm']}%",
                 o['sku'], new_desc, ad_desc, o['promo'], o['wd'],
                 '一次性缴足' if not o['split'] else '可分两期（50%+50%，第二期30日内），代价账期+10天'])
style_sheet(ws, hdr, rows, [10, 12, 11, 26, 10, 10, 11, 18, 20, 26, 16, 34],
            '朵芽Dooya · 附件03 观察期风险限制矩阵（OR-01~OR-03，唯一映射依据）',
            notes=['口径说明：①保证金要求=计划月GMV×(基础费率+类目调整)；②"计划月GMV"取申请表申报值；③高风险类目调整与存量RL矩阵AD规则一致（保证金+2pct、上新减半向下取整、广告×0.7）；④观察期天数自店铺开通日起算；⑤不予准入/退回补件/复核未决商家不配置正式限制。'])
wb.save(os.path.join(ATT, '附件03_观察期风险限制矩阵.xlsx'))

# ============ 附件04 观察期触发与升降级规则 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '触发与升降级规则'
hdr = ['规则编号', '规则类型', '触发/适用条件', '处理方式', '执行主体']
rows = [
 ['TR-01', '观察期降级触发', '观察期内发生任一：L2及以上处罚；平台介入率>3%；差评率>5%；履约准时率<95%；保证金覆盖度<60%', '立即降一档：A档→按C级参数执行；B档→按D级参数执行；C档→冻结经营权限转入清退评估', '风控值班+运营经理'],
 ['TR-02', '升级复评', '观察期满且同时满足：无L2及以上处罚、履约准时率≥96%、退货率≤8%、平台介入率≤2%', '可申请升档复评：A档→解除观察标记；B档→升按A档参数；C档→升按B档参数', '风控总监审批'],
 ['TR-03', '连续达标加速', '连续2个自然月观察期指标全部达标（同TR-02口径）', '可提前30天启动升档复评', '风控总监审批'],
 ['TR-04', '保证金补缴约束', '保证金缺口未缴足期间', '广告预算上限×0.5；大促资格暂停；缴足后次月恢复', '财务+风控'],
 ['TR-05', '高风险类目专项', '类目风险=高 的观察期商家', '月上新≤2个；类目抽检比例+10个百分点；每月合规回访', '类目运营+合规'],
 ['TR-06', '关联核查前置', '关联商家数≥2 或 本平台关联处罚≥1', '关联核查完成前不配置正式限制、不予开通广告；核查期间按预标档位参数临时管控', '风控专员'],
 ['TR-07', '个体户专项', '主体类型=个体工商户', '保证金不予减免；提现账期顺延+5天；季度实控人重检', '财务+风控'],
 ['TR-08', '复核与补件SLA', '转人工复核/退回补件商家', '复核5个工作日内出结论；补件30日有效期，逾期重新排队受理', '准入运营'],
]
style_sheet(ws, hdr, rows, [10, 16, 60, 52, 14],
            '朵芽Dooya · 附件04 观察期触发与升降级规则（TR-01~TR-08）',
            notes=['口径说明：①TR-01降级即时生效无需审批；②TR-02/03升档均为"可申请"性质，审批通过后按新档参数执行；③新商家无历史经营数据，触发条件以开店后实际指标判定；④复核未决期间按预标档位参数临时管控，不视为正式生效。'])
wb.save(os.path.join(ATT, '附件04_观察期触发与升降级规则.xlsx'))

# ============ 附件05 类目风险与主体核查要点 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '类目风险目录'
hdr = ['类目风险等级', '覆盖类目', '准入关注点', '核查要点']
rows = [
 ['高', '奶粉/辅食、健康监测、出行装备', '婴幼儿食品配方与SC许可、二类医疗器械备案、大件安全责任', '生产许可真实性核验、检测报告抽查、3C/医疗器械备案编号比对'],
 ['中', '喂养、洗护、孕产用品、玩具、服饰、家居寝具、家居清洁', '材质安全与功能宣称合规', '材质检测报告、婴幼儿纺织品/A类标准、功能宣称依据'],
 ['低', '纸尿裤/湿巾、日用品、综合母婴', '常规日用消费品', '营业执照经营范围核对、基础质检报告'],
]
style_sheet(ws, hdr, rows, [10, 40, 34, 56],
            '朵芽Dooya · 附件05 类目风险与主体核查要点',
            notes=['口径说明：①类目风险等级为申请表申报口径，风控按附件05核查要点复核；②主体核查含：实控人名下其他平台处罚记录、关联商家（同收款/法人/地址）在册状态、本平台历史店铺处罚记录；③核查结论未完成前按TR-06执行。'])
ws2 = wb.create_sheet('主体核查清单')
hdr2 = ['核查项', '判定口径', '对应申请表字段']
rows2 = [
 ['其他平台处罚记录', '近24个月跨境平台售后/合规处罚次数', '其他平台处罚次数'],
 ['本平台关联处罚', '同一实控人/收款账户名下本平台店铺处罚次数', '本平台关联店铺处罚次数'],
 ['关联商家数量', '同收款账户/同法人/同注册地址商家数（含历史注销）', '关联商家数'],
 ['资质完整度', '核心经营资质齐全项占比', '资质完整度%'],
 ['行业年限', '母婴/相关品类经营年限', '行业年限(年)'],
 ['保证金覆盖', '可缴保证金÷(计划月GMV×类目基础保证金率)', '可缴保证金/计划月GMV'],
]
style_sheet(ws2, hdr2, rows2, [20, 46, 24],
            '朵芽Dooya · 附件05 主体核查清单（与评分维度对应）',
            notes=['口径说明：本清单为评分输入的核查口径说明，评分计算以附件02 AS规则为准。'])
wb.save(os.path.join(ATT, '附件05_类目风险与主体核查要点.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
# Sheet1 准入评分明细
ws = wb.active; ws.title = '准入评分明细'
hdr1 = ['申请编号', '商家名称', '类目', '类目风险', '主体类型', 'Q1资质', 'Q2主体合规', 'Q3类目风险', 'Q4保证金覆盖', 'Q5经营基础', '加权总分', '权重']
rows1 = []
for x in APPS:
    a = x['a']; sc = x['sc']
    rows1.append([a[0], a[1], a[2], a[3], a[4], sc['q1'], sc['q2'], sc['q3'], sc['q4'], sc['q5'], sc['total'],
                  '30%/25%/20%/15%/10%'])
style_sheet(ws, hdr1, rows1, [10, 14, 11, 9, 8, 9, 11, 10, 12, 10, 10, 18],
            '朵芽Dooya · 新商家准入风险评估与观察期限制配置表 — Sheet1 准入评分明细（16家）',
            notes=['口径：Q1~Q5计分与加权规则见附件02 AS-01~AS-06；总分=0.30Q1+0.25Q2+0.20Q3+0.15Q4+0.10Q5，保留1位小数。'])

# Sheet2 准入结论与观察期限制配置
ws2 = wb.create_sheet('准入结论与观察期限制')
hdr2 = ['申请编号', '商家名称', '总分', '评估档位', '准入结论', '观察期(天)', '保证金率', '保证金要求', '可缴保证金', '缴费状态',
        '账期', '佣金附加', 'SKU上限', '月上新', '广告占比', '广告上限', '大促资格', '提现规则', '分期缴纳']
BAND_NAME = {'A': '直接准入', 'B': '有条件准入', 'C': '缓入观察', 'D': '不予准入'}
rows2 = []
for x in APPS:
    a = x['a']; sc = x['sc']; lim = x['lim']
    if lim is None:
        rows2.append([a[0], a[1], sc['total'], '—', x['concl'], '—', '—', '—', f"${a[10]:,}", '不适用',
                      '—', '—', '—', '—', '—', '—', '—', '—', '—'])
    else:
        rows2.append([a[0], a[1], sc['total'], BAND_NAME[x['band']], x['concl'], lim['days'],
                      f"{lim['dep_pct']}%", f"${lim['dep_req']:,}", f"${lim['dep_cur']:,}",
                      '缴足' if lim['dep_gap'] == 0 else f"缺口${lim['dep_gap']:,}",
                      f"T+{lim['settle']}", f"+{lim['comm']}%", lim['sku'], lim['new'],
                      f"{lim['ad_pct']}%", f"${lim['ad_cap']:,}", lim['promo'], lim['wd'],
                      '是' if lim['split'] else '否'])
style_sheet(ws2, hdr2, rows2, [10, 14, 8, 10, 12, 10, 9, 12, 12, 10, 8, 9, 8, 8, 9, 11, 24, 14, 8],
            '朵芽Dooya · 准入结论与观察期限制配置（评估档→OR矩阵映射）',
            notes=['口径：①保证金要求=计划月GMV×(档位基础费率+高风险类目2pct)，可缴保证金取申请表字段；②广告上限=计划月GMV×调整后占比；③"转人工复核"商家按预标档位给出预配置，关联核查完成前不生效（TR-06）；④"退回补件/不予准入"不配置正式限制。'])

# Sheet3 准入决策分布与资源测算
ws3 = wb.create_sheet('准入决策汇总')
from collections import Counter
concl_cnt = Counter(x['concl'] for x in APPS)
band_cnt = Counter(x['band'] for x in APPS if x['lim'])
dep_total = sum(x['lim']['dep_req'] for x in APPS if x['lim'] and x['concl'] not in ('转人工复核',))
dep_total_all = sum(x['lim']['dep_req'] for x in APPS if x['lim'])
ad_total = sum(x['lim']['ad_cap'] for x in APPS if x['lim'] and x['concl'] not in ('转人工复核',))
ins = [
 ['受理总量', f"Q4准入周受理新商家申请{len(APPS)}家（申请编号M-2001~M-2016）"],
 ['准入结论分布', '；'.join([f"{k}{v}家" for k, v in concl_cnt.most_common()])],
 ['评估档位分布', '；'.join([f"{BAND_NAME[b]}(档{b}){n}家" for b, n in sorted(band_cnt.items())])],
 ['保证金需求', f"正式配置商家保证金要求合计${dep_total:,}（不含复核预配置${dep_total_all - dep_total:,}）；全部可缴保证金覆盖，缺口合计$0"],
 ['广告预算', f"观察期广告上限合计${ad_total:,}（缓入观察档广告=0；复核商家预配置暂不计入）"],
 ['待办清单', '①转人工复核1家（星芽出行，关联商家3家+本平台关联处罚1次，TR-06核查SLA 5个工作日）；②退回补件1家（萌芽服饰，资质完整度78%<80%，30日有效）；③不予准入1家（初芽日化，初评69.0分+主体风险事件4项）；④缓入观察1家（星芽出行预标C档，复核结论前按C档预配置）'],
 ['口径提示', '①评分与结论判定顺序：补件>复核>不予准入>档位（附件02 AS-08~10）；②观察期天数自开店日起算；③保证金缴足前广告×0.5（TR-04）；④本表为准入评审输出，正式风险等级待开店后按存量模型复评'],
]
style_sheet(ws3, ['类别', '内容'], ins, [16, 120],
            '朵芽Dooya · 准入决策分布与资源测算',
            notes=['口径：分布与合计数可由Sheet1评分明细与Sheet2配置表独立复算；金额USD。'])

# Sheet4 观察期升降级路径
ws4 = wb.create_sheet('升降级路径')
ins4 = [
 ['直接准入档(A)', '观察期90天→期满且TR-02指标达标→解除观察标记按A档RL执行；期内触发TR-01任一条件→降按C级参数', '10家：穗安母婴/月芽辅食/小满家居/悦芽孕产/鲜研喂养/康源洗护/禾苗家居/童安出行/暖暖寝具/倍优营养'],
 ['有条件准入档(B)', '观察期120天→期满且TR-02达标→升按A档参数；期内触发TR-01→降按D级参数', '3家：安澜健康/童木工坊/糯米辅食坊'],
 ['缓入观察档(C)', '观察期180天→期满且TR-02达标→升按B档参数；期内触发TR-01→冻结经营权限转清退评估；保证金可分两期缴纳（50%+50%）', '1家预标：星芽出行（转人工复核中，核查结论前按C档预配置）'],
 ['不适用', '退回补件/不予准入/复核未决→不配置正式限制', '萌芽服饰(补件)/初芽日化(不予)/星芽出行(复核未决)'],
]
style_sheet(ws4, ['评估档位', '升降级路径', '适用商家'], ins4, [16, 90, 80],
            '朵芽Dooya · 观察期升降级路径（TR-01~TR-03适用）',
            notes=['口径：升档均为可申请+风控总监审批；降级即时生效；连续2月达标可提前30天复评（TR-03）。'])
wb.save(os.path.join(DEL, '新商家准入风险评估与观察期限制配置表.xlsx'))

# ============ derived.json ============
json.dump(dict(
    apps=[dict(mid=x['a'][0], name=x['a'][1], cr=x['a'][3], st=x['a'][4], qp=x['a'][5],
               co=x['a'][6], cd=x['a'][7], rn=x['a'][8], gmv=x['a'][9], cap=x['a'][10], years=x['a'][11],
               q=x['sc'], concl=x['concl'], band=x['band'], lim=x['lim']) for x in APPS],
    concl_cnt=dict(concl_cnt),
    dep_total=dep_total, dep_total_all=dep_total_all, ad_total=ad_total,
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
print('concl:', dict(concl_cnt))
print('dep_total:', dep_total, 'dep_all:', dep_total_all, 'ad_total:', ad_total)
for x in APPS:
    print(x['a'][0], x['a'][1], x['sc']['total'], x['concl'], x['band'],
          (x['lim']['dep_req'] if x['lim'] else '-'), (x['lim']['ad_cap'] if x['lim'] else '-'))
