#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056972723408675 · 拉新与激活工作流/定义目标新客人群
场景：棉朵BloomBaby 增长团队，2025-11-01。Q4 拉新 campaign 启动前，
从6个人群池中筛选候选人群，按 SG-01~08 评分模型打分分层，输出
《Q4目标新客人群定义与优先级表》。生成 attachments(5份) + deliverables + tmp/derived.json。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from wave36_common import style_sheet  # noqa: E402

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 附件02 候选人群（10个，含1个排除项） ============
# (代码,名称,来源池,规模,适配度,转化率%,单客触达成本USD,计划覆盖率%,Q4时效分,渠道构成,合规备注)
SEGS = [
 ('G1', '准妈妈-孕晚期', 'P1独立站+P3 TikTok种草', 42000, 88, 3.2, 4.5, 12, 85, '独立站SEO+小红书/KOL内容', '正常'),
 ('G2', '新生儿父母(0-6月)', 'P1独立站+P2邮件+P4 Amazon品牌分析', 68000, 95, 4.1, 3.2, 18, 90, '独立站+Amazon SP+邮件', '正常'),
 ('G3', '辅食期家庭(6-12月)', 'P1独立站+P3 TikTok种草', 55000, 90, 3.8, 3.8, 15, 88, '独立站+TikTok达人', '正常'),
 ('G4', '成长期家庭(1-3岁)', 'P1独立站+P4 Amazon品牌分析', 38000, 72, 2.6, 5.5, 10, 80, '独立站+Amazon SB', '正常'),
 ('G5', '二胎/多孩家庭', 'P1独立站+P2邮件+P5门店', 21000, 85, 5.2, 4.2, 14, 82, '独立站+邮件+门店到店', '正常'),
 ('G6', '高端进口替代人群', 'P6第三方DMP', 18000, 78, 2.9, 9.8, 8, 75, '第三方DMP程序化投放', '第三方DMP竞品人群，法务确认中，Q4窗口内不可用（附件05 EX-02）'),
 ('G7', 'TikTok年轻妈妈(种草)', 'P3 TikTok粉丝/达人受众', 95000, 70, 1.8, 2.1, 20, 70, 'TikTok Ads+达人内容', '正常'),
 ('G8', '线下门店到店人群', 'P5门店会员池', 12000, 80, 6.5, 1.8, 25, 78, '门店短信+小程序+到店转化', '正常'),
 ('G9', '竞品品牌用户', 'P6第三方DMP', 26000, 65, 2.2, 6.5, 10, 72, '第三方DMP竞品拦截', '第三方DMP竞品人群，法务确认中，Q4窗口内不可用（附件05 EX-02）'),
 ('G10', '弃购未购人群', 'P1独立站行为数据', 9600, 90, 11.0, 2.0, 100, 95, '购物车召回邮件/Push', '非新客人群（激活池），不纳入拉新分群（SG-08）'),
]
EXCLUDE = {'G10': '非新客人群：弃购未购属激活池，按SG-08不参与评分（不计算得分），单列排除并注明'}

# ============ 评分模型（附件03 SG-01~08） ============
def scale_score(n):    return min(n / 50000, 1) * 100          # 规模分：5万人=100
def conv_score(r):     return min(r / 5.0, 1) * 100           # 转化分：5%=100
def cost_score(c):     return max(0, min((20 - c) / 20, 1)) * 100  # 成本分：$20→0
def tier(score, conv, cost, scale, code):
    if score >= 75 and conv >= 3.0 and cost <= 10.0 and scale >= 15000:
        return 'T1主攻'
    if score >= 60 and scale >= 10000:
        return 'T2培育'
    return 'T3观察'

rows = []
for code, name, pool, scale, fit, conv, cost, cov, seas, chan, comp in SEGS:
    # 第三轮口径：SG-08「不参与评分」=不计算得分，分项分/综合得分/触达测算均不出分
    if code in EXCLUDE:
        ss = cs = ks = score_r = reach = newc = cost_sum = cac = None
        t = '排除'
    else:
        ss, cs, ks = scale_score(scale), conv_score(conv), cost_score(cost)
        score = 0.30 * fit + 0.20 * ss + 0.25 * cs + 0.15 * ks + 0.10 * seas
        score_r = round(score, 1)
        reach = round(scale * cov / 100)
        newc = round(reach * conv / 100)
        cost_sum = round(reach * cost, 2)
        cac = round(cost_sum / newc, 2) if newc else None
        t = tier(score_r, conv, cost, scale, code)
    rows.append(dict(code=code, name=name, pool=pool, scale=scale, fit=fit, conv=conv,
                     cost=cost, cov=cov, seas=seas, chan=chan, comp=comp,
                     ss=ss, cs=cs, ks=ks,
                     score=score_r, tier=t, reach=reach, newc=newc,
                     cost_sum=cost_sum, cac=cac))

def _dash(v): return '—' if v is None else v
def _fmt(v, spec): return '—' if v is None else format(v, spec)
for r in rows:
    print(f"{r['code']} {r['name'][:14]:16s} 规模{r['scale']:>6,} 得分{_fmt(r['score'],'>5')} "
          f"(适配{r['fit']} 规模分{_dash(r['ss'])} 转化分{_dash(r['cs'])} 成本分{_dash(r['ks'])} 时效{_dash(r['seas'] if r['ss'] is not None else None)}) "
          f"{r['tier']:6s} 触达{_fmt(r['reach'],',>6')} 新客{_fmt(r['newc'],',>5')} 成本${_fmt(r['cost_sum'],',.0f')} CAC${_dash(r['cac'])}")

# ============ Q4 计划（附件05） ============
BUDGET = 190000.0
TARGET_NEW = 1700
funded = [r for r in rows if r['tier'] in ('T1主攻', 'T2培育') and '不可用' not in r['comp']]
plan_cost = sum(r['cost_sum'] for r in funded)
plan_new = sum(r['newc'] for r in funded)
plan_cac = plan_cost / plan_new
summary = dict(budget=BUDGET, target_new=TARGET_NEW, plan_cost=round(plan_cost, 2),
               plan_new=plan_new, plan_cac=round(plan_cac, 2),
               t1=[r['code'] for r in rows if r['tier'] == 'T1主攻'],
               t2=[r['code'] for r in rows if r['tier'] == 'T2培育'],
               t3=[r['code'] for r in rows if r['tier'] == 'T3观察'],
               excluded=[r['code'] for r in rows if r['tier'] == '排除'],
               frozen=[r['code'] for r in rows if r['tier'] == 'T2培育' and '不可用' in r['comp']])
json.dump(dict(segs=rows, summary=summary), open(os.path.join(TMP, 'derived.json'), 'w'),
          ensure_ascii=False, indent=1, default=str)
print(json.dumps(summary, ensure_ascii=False))

# ============ 5. xlsx ============
import openpyxl

# ---------- 附件01 人群池来源与数据字典 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '人群池来源'
hdr = ['池代码', '人群池名称', '来源渠道', '池规模(人)', '画像字段', '数据更新', '合规状态']
pools = [
 ('P1', '独立站访客池', 'Shopify站点行为数据（UV/加购/收藏）', '近90天UV 412,000', '浏览品类/加购记录/停留时长/设备', 'T+1每日', '正常，可用于广告定向'),
 ('P2', '邮件订阅池', '独立站+TikTok店铺订阅', '96,500', '订阅时间/打开率/点击品类', 'T+1每日', '正常，营销触达需含退订入口'),
 ('P3', 'TikTok种草受众池', 'TikTok粉丝+达人受众Lookalike', '1,240,000', '兴趣标签/视频互动/年龄段', 'T+3每周', '正常，平台政策合规'),
 ('P4', 'Amazon品牌分析人群', 'Amazon Brand Analytics', '380,000', '品牌词搜索人群/商品定位人群', 'T+7每周', '仅限站内广告使用，不可导出'),
 ('P5', '线下门店会员池', '上海/成都体验店+北美连锁会员', '8,600', '到店记录/会员等级/复购', 'T+1每日', '正常，短信触达需会员授权'),
 ('P6', '第三方DMP人群', '外部数据管理平台', '520,000', '竞品品牌关注/品类兴趣', 'T+1每日', '竞品人群法务确认中，Q4窗口内不可用（附件05 EX-02）'),
]
style_sheet(ws, hdr, pools, [8, 18, 30, 18, 30, 10, 44],
            '棉朵BloomBaby · Q4拉新人群项目 · 附件01 人群池来源与数据字典',
            notes=['口径说明：①池规模为去重前可触达上限，实际可触达人数=规模×计划覆盖率；②各池数据质量与更新频率见上表；③P6第三方DMP竞品人群须法务书面确认后方可触达。'])
ws2 = wb.create_sheet('字段字典')
hdr2 = ['字段', '定义', '取值说明']
rows2 = [
 ('人群规模', '该候选人群在对应池中的去重人数', '与附件02一致'),
 ('适配度', '人群与品牌品类/价格带/人群画像的匹配度，0-100人工评估', '越高越匹配'),
 ('历史转化率', '该人群在近90天同类触达中的首单转化率', '%，分母=触达人数'),
 ('单客触达成本', '本次campaign计划对单个可触达用户的综合触达成本（含频次摊薄）', 'USD/人'),
 ('计划触达覆盖率', '本次campaign计划触达的人群占其池规模比例', '%'),
 ('Q4季节匹配度', '人群对应品类在Q4（双11/黑五/圣诞/年货）需求热度匹配度，0-100', '依据附件04季节指数评估'),
]
style_sheet(ws2, hdr2, rows2, [16, 60, 30], '棉朵BloomBaby · 字段字典', notes=None)
wb.save(os.path.join(ATT, '附件01_人群池来源与数据字典.xlsx'))

# ---------- 附件02 候选人群画像与指标 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '候选人群'
hdr = ['人群代码', '人群名称', '来源池', '人群规模(人)', '适配度(0-100)', '历史转化率%', '单客触达成本(USD)',
       '计划触达覆盖率%', 'Q4季节匹配度(0-100)', '主要触达渠道', '合规备注']
data = [[c, n, p, s, f, cv, co, cov, se, ch, cp] for c, n, p, s, f, cv, co, cov, se, ch, cp in SEGS]
style_sheet(ws, hdr, data, [9, 20, 26, 12, 13, 12, 15, 15, 18, 26, 56],
            '棉朵BloomBaby · 附件02 候选新客人群清单（10个，评分输入指标）',
            notes=['口径说明：①历史转化率分母=该人群近90天同类触达人数；②单客触达成本为含频次摊薄的综合成本；'
                   '③G10弃购未购属激活池非新客人群，按SG-08不参与评分；④G6/G9第三方DMP竞品人群合规状态见备注。'])
wb.save(os.path.join(ATT, '附件02_候选人群画像与指标.xlsx'))

# ---------- 附件03 评分模型与分层规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评分模型'
hdr = ['规则编号', '规则名称', '规则内容', '数值/参数']
rules = [
 ('SG-01', '综合得分公式', '综合得分=0.30×适配度+0.20×规模分+0.25×转化分+0.15×成本分+0.10×时效分；各分项均为0-100分', '五维加权'),
 ('SG-02', '规模分', '规模分=MIN(人群规模÷50,000,1)×100；5万人及以上=100分', '50,000人封顶'),
 ('SG-03', '转化分', '转化分=MIN(历史转化率÷5.0%,1)×100；5%及以上=100分', '5.0%封顶'),
 ('SG-04', '成本分', '成本分=MAX(0,MIN((20-单客触达成本)÷20,1))×100；成本$20→0分、$0→100分', '$20封底'),
 ('SG-05', '时效分', '时效分=附件02"Q4季节匹配度"字段值（0-100），依据附件04季节指数评估', '直接取值'),
 ('SG-06', 'T1主攻判定', '综合得分≥75 且 历史转化率≥3.0% 且 单客触达成本≤$10.0 且 人群规模≥15,000人', '四条件同时满足'),
 ('SG-07', 'T2培育判定', '不满足T1但 综合得分≥60 且 人群规模≥10,000人', '两条件'),
 ('SG-08', 'T3观察与排除', '其余人群=T3观察；非新客人群（如弃购未购激活池）不参与评分，单列排除并注明', '兜底+排除'),
 ('SG-09', '合规约束', '第三方DMP竞品人群须法务书面确认后方可触达；Q4窗口内未确认的不得列入执行计划', '附件05 EX-02'),
 ('SG-10', '触达测算口径', '可触达人数=人群规模×计划覆盖率；预期新客=可触达人数×历史转化率取整；触达成本=可触达人数×单客触达成本；CAC=成本÷预期新客', '测算公式'),
]
style_sheet(ws, hdr, rules, [9, 18, 88, 26],
            '棉朵BloomBaby · 附件03 人群评分模型与分层规则（SG-01~SG-10，唯一判定依据）',
            notes=['说明：以上规则为人群评分、分层与测算的唯一判定依据；边界值按≥/≤含端点判定。'])
wb.save(os.path.join(ATT, '附件03_人群评分模型与分层规则.xlsx'))

# ---------- 附件04 季节指数与品类基准 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '季节指数'
hdr = ['品类', 'Q4需求指数', '驱动因素', '对应人群']
rows4 = [
 ('纸尿裤/湿巾', 1.35, '双11囤货+年货节刚需消耗', 'G2新生儿父母、G5二胎家庭'),
 ('奶瓶/辅食/喂养', 1.28, '双11+开学季前置', 'G2、G3辅食期'),
 ('婴儿车/出行大件', 1.15, '换季需求+圣诞礼物', 'G1准妈妈、G4成长期'),
 ('床品/家居', 1.42, '圣诞礼品+年货置换', 'G4、G8门店人群'),
 ('玩具/早教', 1.38, '万圣节+圣诞季', 'G3、G7种草人群'),
 ('孕产用品', 1.22, '孕晚期备产+年货', 'G1准妈妈'),
 ('服饰/寝具', 1.18, '年货节换季', 'G4成长期'),
]
style_sheet(ws, hdr, rows4, [18, 12, 40, 26],
            '棉朵BloomBaby · 附件04 Q4品类季节指数（2025-11~12）',
            notes=['口径说明：Q4需求指数=该品类Q4预计销量÷Q3均值（基于近2年同期数据）；人群时效分由对应品类指数与人群自身特征综合评定（0-100）。'])
wb.save(os.path.join(ATT, '附件04_Q4季节指数与品类基准.xlsx'))

# ---------- 附件05 Q4目标与合规约束 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Q4目标与约束'
hdr = ['编号', '约束/目标', '数值/内容', '判定口径']
rows5 = [
 ('TG-01', 'Q4拉新种草预算上限', '$190,000（不含效果广告投放预算）', 'T1+T2可用人群计划触达成本合计≤$190,000'),
 ('TG-02', 'Q4目标新客数', '≥1,700人（T1+T2合规可用人群预期新客合计）', 'SG-10测算口径'),
 ('TG-03', 'T1人群覆盖要求', '全部T1人群按计划覆盖率全量触达', '不得砍T1预算'),
 ('TG-04', 'T2人群优先级', 'T2人群按综合得分降序触达，预算不足时低分者延后', '得分降序'),
 ('EX-01', '非新客人群排除', '弃购未购等激活池人群不纳入拉新分群', 'SG-08'),
 ('EX-02', '第三方DMP合规', '竞品人群（G6/G9）法务确认中，Q4窗口内不可触达', 'SG-09'),
 ('EX-03', '未成年人保护', '所有触达内容不得面向18岁以下人群定向投放', '平台政策+合规'),
 ('EX-04', '频控约束', '同一用户7天营销触达≤3次（种草期放宽至5次）', '频控规则'),
]
style_sheet(ws, hdr, rows5, [8, 26, 56, 30],
            '棉朵BloomBaby · 附件05 Q4目标与合规约束（TG-01~04 / EX-01~04）',
            notes=['说明：TG为验收目标，EX为合规硬约束；人群定义结果须同时满足两者。'])
wb.save(os.path.join(ATT, '附件05_Q4目标与合规约束.xlsx'))

# ---------- 交付物 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '人群评分与分层'
hdr = ['人群代码', '人群名称', '人群规模', '适配度', '规模分', '转化分', '成本分', '时效分',
       '综合得分', '分层', '可触达人数', '预期新客', '触达成本(USD)', 'CAC(USD)', '合规/排除说明']
data = []
for r in rows:
    note = r['comp'] if r['comp'] != '正常' else ''
    if r['code'] in EXCLUDE:
        note = EXCLUDE[r['code']]
    seas_disp = r['seas'] if r['ss'] is not None else '—'   # 排除项不参与评分，时效分不出分
    data.append([r['code'], r['name'], r['scale'], r['fit'], _dash(r['ss']), _dash(r['cs']), _dash(r['ks']), seas_disp,
                 _dash(r['score']), r['tier'], _dash(r['reach']), _dash(r['newc']), _dash(r['cost_sum']), _dash(r['cac']), note])
style_sheet(ws, hdr, data, [9, 20, 11, 9, 8, 8, 8, 8, 10, 9, 11, 10, 13, 10, 52],
            '棉朵BloomBaby · Q4目标新客人群定义与优先级表 · Sheet1 人群评分与分层',
            notes=['口径：综合得分=0.30适配+0.20规模分+0.25转化分+0.15成本分+0.10时效分（SG-01）；'
                   '分层=T1主攻/T2培育/T3观察/排除（SG-06~08）；预期新客=可触达×转化率取整（SG-10）。'])

ws2 = wb.create_sheet('Q4触达测算')
hdr2 = ['人群代码', '人群名称', '分层', '计划覆盖率%', '可触达人数', '单客触达成本', '触达成本(USD)',
        '预期新客', 'CAC(USD)', '是否纳入Q4计划', '说明']
data2 = []
for r in rows:
    if r['tier'] in ('T1主攻', 'T2培育'):
        incl = '否（合规冻结）' if '不可用' in r['comp'] else '是'
        note = '第三方DMP竞品人群法务确认中，Q4不可用（SG-09/EX-02）' if '不可用' in r['comp'] else \
               ('T1主攻全量触达（TG-03）' if r['tier'] == 'T1主攻' else 'T2培育按得分降序（TG-04）')
    elif r['tier'] == 'T3观察':
        incl = '否'; note = 'T3观察，本期不投入'
    else:
        incl = '否'; note = '非新客人群排除（SG-08）'
    data2.append([r['code'], r['name'], r['tier'], r['cov'], _dash(r['reach']), r['cost'],
                  _dash(r['cost_sum']), _dash(r['newc']), _dash(r['cac']), incl, note])
data2.append(['合计', 'T1+T2合规可用', '—', '—', sum(r['reach'] for r in funded), '—',
              round(plan_cost, 2), plan_new, round(plan_cac, 2), '—',
              f"预算${BUDGET:,.0f}内；结余${BUDGET - plan_cost:,.0f}留作Q4中期追加"])
style_sheet(ws2, hdr2, data2, [9, 20, 9, 12, 11, 14, 13, 10, 10, 14, 52],
            '棉朵BloomBaby · Q4触达测算与预算核对',
            notes=['口径：触达成本=可触达×单客触达成本；预期新客=可触达×转化率（SG-10）；'
                   '合计行仅含纳入Q4计划的人群（T1全部+T2合规可用）。'])

ws3 = wb.create_sheet('合规与结论')
rows3 = [
 ['分层结果', f"T1主攻4个（G1/G2/G3/G5）、T2培育4个（G4/G6/G7/G8）、T3观察1个（G9）、排除1个（G10）"],
 ['边界判定', 'G8线下门店人群得分75.2≥75且转化6.5%/成本$1.8达标，但规模12,000<15,000不满足T1规模条件→T2；G10弃购未购属激活池非新客人群，按SG-08不参与评分不计算得分，单列排除'],
 ['合规冻结', 'G6高端进口替代（T2）与G9竞品品牌用户（T3）均为第三方DMP竞品人群，法务确认中Q4不可用（EX-02/SG-09）'],
 ['Q4计划', f"纳入=T1全部4个+T2合规可用3个（G4/G7/G8）；触达成本${plan_cost:,.0f}≤预算${BUDGET:,.0f}；预期新客{plan_new:,}≥目标1,700；计划CAC${plan_cac:.2f}"],
 ['KPI核对', 'TG-01预算≤$190,000：达标；TG-02新客≥1,700：达标（1,766）；TG-03 T1全量：达标；TG-04 T2降序：G8(75.2)→G7(70.4)→G4(68.7)→G6冻结'],
 ['建议', '①T1四人群为Q4主攻，G2新生儿父母规模最大且CAC最低($78.02)优先保障预算；②G8门店人群CAC最低($27.69)但池规模小，建议叠加门店到店活动放大；③G7 TikTok种草CAC$116.67偏高但覆盖19,000人规模最大，作为T2培育观察转化；④竞品人群待法务确认后Q4中期可追加评估'],
]
style_sheet(ws3, ['项目', '内容'], rows3, [16, 120],
            '棉朵BloomBaby · 人群定义结论与合规说明', notes=None)
wb.save(os.path.join(DEL, 'Q4目标新客人群定义与优先级表.xlsx'))
print('XLSX DONE')
