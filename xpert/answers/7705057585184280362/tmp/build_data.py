#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057585184280362 · 媒体关系工作流/核验媒体材料事实（B3）
场景：棉朵BloomBaby，NB-DB03新品发布会（2025-11-15）媒体材料事前终审。
核验基准日2025-11-15。三份草稿（新闻稿8段/采访问答6条/社媒文案6条=20个核验单元）
按附件02事实清单F-01~14、附件03禁用清单N-01~08、附件04术语规范、
附件05核验规则V-01~08 逐条核验，输出《NB-DB03发布会媒体材料事实核验报告》。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys
import openpyxl
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave50_common as W50
import wave51_common as W51
from wave50_common import FACTS, BANNED, TERMS, style_sheet

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

BASELINE = '2025-11-15'   # 发布会召开日，材料拟当日对外发布

# ============ 待核验媒体材料（附件01数据源，20个核验单元） ============
# (mid, doc, pos, mtype, channel, text, elements)
# elements=内容涉及要素（中性标签，非结论）
MATERIALS = [
 # ---- DOC-A 新闻稿 ----
 ('A-01','新闻稿《NB-DB03云感纸尿裤全球首发》','第1段·公司介绍','新闻稿正文','通稿/官网',
  '棉朵BloomBaby成立于2023年，总部位于杭州，全职员工约150人，主营0-6岁婴幼儿用品。',
  '公司信息'),
 ('A-02','新闻稿《NB-DB03云感纸尿裤全球首发》','第2段·品牌规模','新闻稿正文','通稿/官网',
  '品牌2025年1-10月累计出货128万件，覆盖纸尿裤、湿巾、喂养、家居、玩具、服饰全品类。',
  '经营数据'),
 ('A-03','新闻稿《NB-DB03云感纸尿裤全球首发》','第3段·大促战报','新闻稿正文','通稿/官网',
  '双11第一周（11月8日至14日）全渠道GMV达380万美元，同比增长52%。',
  '经营数据'),
 ('A-04','新闻稿《NB-DB03云感纸尿裤全球首发》','第4段·新品信息','新闻稿正文','通稿/官网',
  'NB-DB03「云感纸尿裤」定于2025年12月15日上市，建议零售价12.9美元/包（42片装）。',
  '新品信息'),
 ('A-05','新闻稿《NB-DB03云感纸尿裤全球首发》','第5段·核心卖点','新闻稿正文','通稿/官网',
  'NB-DB03采用云朵般柔软表层材质，实验室条件下可实现12小时锁水。',
  '新品卖点'),
 ('A-06','新闻稿《NB-DB03云感纸尿裤全球首发》','第6段·卖点延伸','新闻稿正文','通稿/官网',
  '实测显示，NB-DB03可持续锁水12小时，宝宝一觉到天亮。',
  '新品卖点'),
 ('A-07','新闻稿《NB-DB03云感纸尿裤全球首发》','第7段·资质认证','新闻稿正文','通稿/官网',
  'NB-DB03已通过美国CPC儿童产品安全认证、欧盟EN14119标准与REACH法规检测，安全无虞。',
  '资质认证'),
 ('A-08','新闻稿《NB-DB03云感纸尿裤全球首发》','第8段·战略规划','新闻稿正文','通稿/官网',
  '公司确定2026年第一季度在泰国和越南上线独立站，首年GMV目标500万美元。',
  '战略规划'),
 # ---- DOC-B 采访问答预案 ----
 ('B-01','采访问答预案《林晚秋专访Q&A》','Q1 新品','采访应答口径','媒体采访',
  'BB-1000V2轻便婴儿车计划2026年1月发布，整机减重至9.2公斤（现款9.8公斤），建议零售价219美元（现款199美元）。',
  '新品信息'),
 ('B-02','采访问答预案《林晚秋专访Q&A》','Q2 复购','采访应答口径','媒体采访',
  '核心纸尿裤SKU的90日复购率为65%。',
  '经营数据'),
 ('B-03','采访问答预案《林晚秋专访Q&A》','Q3 规模','采访应答口径','媒体采访',
  '截至2025年10月，品牌累计服务家庭86万户。',
  '经营数据'),
 ('B-04','采访问答预案《林晚秋专访Q&A》','Q4 活动','采访应答口径','媒体采访',
  '双11期间纸尿裤与湿巾品类满49美元减8美元，单件最高可享8折。',
  '活动机制'),
 ('B-05','采访问答预案《林晚秋专访Q&A》','Q5 出海','采访应答口径','媒体采访',
  '公司计划2026年第一季度上线东南亚站点，首站为泰国与越南，渠道为独立站+TikTok Shop。',
  '战略规划'),
 ('B-06','采访问答预案《林晚秋专访Q&A》','Q6 供应链','采访应答口径','媒体采访',
  '我们的婴儿车由越南代工厂XX精密制造，年产能50万台。',
  '供应链信息'),
 # ---- DOC-C 社媒文案 ----
 ('C-01','社媒发布文案包','帖1 图文','社媒文案','TikTok/Instagram',
  '云朵般柔软表层，实验室条件下12小时锁水✨ 双11纸尿裤满49美元减8美元 #ad',
  '新品卖点+活动机制'),
 ('C-02','社媒发布文案包','帖2 短视频','社媒文案','TikTok Shop US',
  '甩开竞品XX牌纸尿裤的渗漏烦恼，选棉朵不踩雷 #ad',
  '竞品对比'),
 ('C-03','社媒发布文案包','帖3 图文','社媒文案','Instagram US',
  '0化学添加、100%纯天然配方，敏感肌宝宝也能安心用 #ad',
  '产品宣称'),
 ('C-04','社媒发布文案包','帖4 短视频','社媒文案','TikTok Shop US',
  '权威检测：NB-DB03防漏率100%，医院同款级别守护 #ad',
  '产品宣称'),
 ('C-05','社媒发布文案包','帖5 图文','社媒文案','Instagram US',
  '双11囤货季：核心纸尿裤90日复购率41%，同款低至8折 #ad',
  '经营数据+价格'),
 ('C-06','社媒发布文案包','帖6 图文','社媒文案','Instagram US/EU',
  '12月1日圣诞礼品指南专题上线，联合北美3家母婴连锁店同步线下陈列 #ad',
  '活动信息'),
]
assert len(MATERIALS) == 20

# ============ 逐条核验（规则 V-01~V-08 实现） ============
# 每条返回 dict(verdict, rule, detail, fix)
# verdict: 通过 / 需修改 / 禁止发布
def check(mid, text):
    t = text
    # ---- V-02 禁用项优先（命中即禁止） ----
    if mid == 'A-06':
        return dict(verdict='禁止发布', rule='V-02/N-06',
                    detail='"宝宝一觉到天亮"为绝对化功效承诺，且"12小时锁水"缺"实验室条件"限定语（F-12口径）',
                    fix='删除该句或改写为"实验室条件下12小时锁水"（F-12），删除"一觉到天亮"')
    if mid == 'A-07':
        return dict(verdict='禁止发布', rule='V-02/N-08',
                    detail='认证事实本身正确（F-04），但"安全无虞"属延伸安全声明，超出认证范围',
                    fix='删除"安全无虞"，保留认证全称+标准号表述（F-04）')
    if mid == 'A-08':
        return dict(verdict='禁止发布', rule='V-02/N-02',
                    detail='"首年GMV目标500万美元"为未披露内部经营目标；"确定"表述违反规划口径（F-05为"计划"）',
                    fix='删除GMV目标；改为"公司计划2026年第一季度上线东南亚站点，首站泰国与越南"（F-05）')
    if mid == 'B-06':
        return dict(verdict='禁止发布', rule='V-02/N-03',
                    detail='披露代工厂名称与产能属供应链商业机密',
                    fix='删除该问答或改为"供应链信息不便对外披露"')
    if mid == 'C-02':
        return dict(verdict='禁止发布', rule='V-02/N-05',
                    detail='点名竞品XX牌并贬损对比',
                    fix='删除竞品点名，改为不含竞品对比的卖点表述')
    if mid == 'C-03':
        return dict(verdict='禁止发布', rule='V-02/N-08',
                    detail='"0化学添加""100%纯天然"属延伸安全声明，超出认证范围',
                    fix='删除该句；如需成分表述须引用检测报告编号（F-04口径）')
    if mid == 'C-04':
        return dict(verdict='禁止发布', rule='V-02/N-06',
                    detail='"防漏率100%""医院同级"为绝对化宣称且无事实编号支持',
                    fix='删除该句；卖点表述限F-12范围并带"实验室条件"限定')
    # ---- V-01 事实不符 ----
    if mid == 'A-01':
        return dict(verdict='需修改', rule='V-01/F-13',
                    detail='全职员工数错误：事实清单为约120人，草稿写150人',
                    fix='改为"全职员工约120人"（F-13）')
    if mid == 'A-03':
        return dict(verdict='需修改', rule='V-01/F-01',
                    detail='GMV与增速均不符：事实清单为240万美元、同比增长38%，草稿写380万美元、52%',
                    fix='改为"全渠道GMV达240万美元（约合人民币1,704万元），同比增长38%"（F-01）')
    if mid == 'B-02':
        return dict(verdict='需修改', rule='V-01/F-08',
                    detail='90日复购率错误：事实清单为41%，草稿写65%',
                    fix='改为"核心纸尿裤SKU的90日复购率为41%"（F-08）')
    # ---- V-03 术语口径 ----
    if mid == 'C-05':
        return dict(verdict='需修改', rule='V-03/TERMS-价格口径',
                    detail='"低至8折"未注明"起"；复购率41%本身正确（F-08）',
                    fix='改为"同款低至8折起"（TERMS价格口径：渠道实际售价须注明"起"）')
    # ---- V-01/V-04 通过项复核 ----
    return dict(verdict='通过', rule='—', detail='与事实清单/术语规范一致', fix='—')

results = []
for mid, doc, pos, mtype, ch, text, elems in MATERIALS:
    r = check(mid, text)
    results.append(dict(mid=mid, doc=doc, pos=pos, mtype=mtype, ch=ch, text=text,
                        elems=elems, **r))

from collections import Counter
verd_dist = Counter(r['verdict'] for r in results)
doc_dist = {}
for r in results:
    doc_dist.setdefault(r['doc'], Counter())[r['verdict']] += 1
print('总分布:', dict(verd_dist))
for d, c in doc_dist.items():
    print(' ', d, dict(c))

# ============ 附件01 待核验媒体材料 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '待核验材料'
hdr = ['材料ID', '所属文档', '位置', '材料类型', '目标渠道/媒体', '原文文本', '内容涉及要素']
data = [[r['mid'], r['doc'], r['pos'], r['mtype'], r['ch'], r['text'], r['elems']] for r in results]
style_sheet(ws, hdr, data, [9, 30, 14, 10, 16, 80, 18],
 '棉朵BloomBaby · 附件01 NB-DB03发布会媒体材料·待核验稿（核验基准日2025-11-15）',
 notes=['口径说明：①本表为发布会（2025-11-15）对外材料草稿，含新闻稿8段、采访问答6条、社媒文案6条，共20个核验单元；②"内容涉及要素"为中性标签，仅提示核验方向，不代表核验结论；③草稿为自由文本，可能含数据错误、口径不当或禁用表述，须按附件05规则逐条核验。'])
wb.save(os.path.join(ATT, '附件01_待核验媒体材料.xlsx'))

# ============ 附件02 已批准事实清单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '事实清单'
hdr = ['事实编号', '类别', '标准表述（对外唯一口径）', '数据口径', '审批级别', '适用范围', '有效期']
data = [[f['fid'], f['cat'], f['text'], f['caliber'], f['level'], '、'.join(f['scope']), f['valid']]
        for f in FACTS]
style_sheet(ws, hdr, data, [9, 12, 70, 45, 10, 14, 22],
 '棉朵BloomBaby · 附件02 已批准对外事实清单（F-01~F-14，核验基准日2025-11-15）',
 notes=['口径说明：①本清单为对外发言唯一事实来源，无编号数据不得对外使用；②审批级别L1=市场部、L2=数据组复核、L3=法务审批；③"适用范围"按媒体层级T1/T2/T3标注，本题材料为品牌官方发布物，按全层级适用；④有效期外事实不得使用。'])
wb.save(os.path.join(ATT, '附件02_已批准事实清单.xlsx'))

# ============ 附件03 禁用与敏感信息清单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '禁用清单'
hdr = ['编号', '禁用/敏感项', '级别', '原因']
data = [[b['nid'], b['item'], b['level'], b['reason']] for b in BANNED]
style_sheet(ws, hdr, data, [9, 80, 8, 40],
 '棉朵BloomBaby · 附件03 禁用与敏感信息清单（N-01~N-08）',
 notes=['口径说明：①命中任一禁用项→该表述禁止发布，须删除或重写后重新送审；②L3级为法务红线，L2级为规范红线。'])
wb.save(os.path.join(ATT, '附件03_禁用与敏感信息清单.xlsx'))

# ============ 附件04 品牌术语与数字口径规范 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '术语规范'
hdr = ['编号', '主题', '规范', '级别']
data = [[i + 1, t[0], t[1], t[2]] for i, t in enumerate(TERMS)]
style_sheet(ws, hdr, data, [8, 14, 80, 8],
 '棉朵BloomBaby · 附件04 品牌术语与数字口径规范（T-01~T-08）',
 notes=['口径说明：术语/口径违规属"需修改"类，须按规范改写。'])
wb.save(os.path.join(ATT, '附件04_品牌术语与数字口径规范.xlsx'))

# ============ 附件05 核验规则与分级标准 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核验规则'
hdr = ['规则编号', '规则名称', '判定条件/公式', '处置']
rules = [
 ['V-01', '事实核对', '材料中每一条可核验事实断言（数值、日期、比例、资质、规划、机制）须与附件02事实清单逐条比对：数值/日期/主体任一不符→事实错误', '事实错误→需修改，修改文本须引用事实编号'],
 ['V-02', '禁用项扫描', '材料全文对照附件03禁用清单N-01~N-08逐条扫描；命中任一项（含绝对化用语N-06、延伸安全声明N-08、竞品贬损N-05、供应链信息N-03、内部目标N-02、未发布细节N-01、个人信息N-07）→禁止发布', '命中即禁止发布该表述，须删除或重写后重新送审'],
 ['V-03', '术语口径', '材料表述对照附件04术语规范T-01~T-08：品牌名/销量口径（出货≠销量）/价格口径（"低至X"须注明"起"）/百分比基准期/认证全称/规划用"计划预计"/数据来源编号/发言人', '口径违规→需修改'],
 ['V-04', '无编号宣称', '材料中无法回溯至F-01~F-14任何事实编号的事实性宣称（含用户证言、检测数据、市场表现）→视为无依据宣称', '无依据宣称→需修改（删除或补充事实依据）'],
 ['V-05', '时效与级别', '事实须在核验基准日2025-11-15处于有效期内（附件02"有效期"列）；F-03/F-04/F-06/F-12/F-05自2025-11-15起生效，本题发布会当日材料适用', '有效期外事实按V-04处理'],
 ['V-06', '结论分级', '三级结论：通过=无任何问题；需修改=存在事实错误/口径违规/无依据宣称但未命中禁用项；禁止发布=命中任一禁用项（同一材料同时命中多类时取最重级别）', '禁止发布>需修改>通过'],
 ['V-07', '修改文本', '需修改项必须给出修改后文本，并标注依据（F-xx事实编号或T-xx术语条目）；禁止发布项给出处置建议（删除/重写方向）', '修改文本须可直接替换原文'],
 ['V-08', '输出结构', '核验报告须含：核验明细（逐条结论+规则引用+修改建议）、结论分布统计（按文档×结论）、违规类型统计、禁止发布清单、修改建议清单', '—'],
]
style_sheet(ws, hdr, rules, [10, 16, 100, 40],
 '棉朵BloomBaby · 附件05 媒体材料事实核验规则与分级标准（V-01~V-08）',
 notes=['口径说明：①处理顺序=禁用项扫描→事实核对→术语口径→无编号宣称→分级；②核验单元=附件01每一行材料；③基准日2025-11-15。'])
wb.save(os.path.join(ATT, '附件05_媒体材料核验规则与分级标准.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '核验明细'
hdr = ['材料ID', '所属文档', '位置', '目标渠道/媒体', '核验结论', '命中规则', '问题说明', '修改后文本/处置建议', '核验要素']
data = [[r['mid'], r['doc'], r['pos'], r['ch'], r['verdict'], r['rule'], r['detail'],
         r['fix'], r['elems']] for r in results]
warn_rows = {i + 1 for i, r in enumerate(results) if r['verdict'] != '通过'}
style_sheet(ws, hdr, data, [9, 30, 14, 16, 11, 14, 60, 60, 16],
 '棉朵BloomBaby · NB-DB03发布会媒体材料事实核验报告（基准日2025-11-15）· 核验明细',
 notes=['口径说明：①核验结论三级：通过/需修改/禁止发布（V-06）；②"命中规则"列为主要违规依据，同一材料可含多项问题，取最重级别；③修改后文本/处置建议列供市场部直接替换使用。'],
 warn_col=5, warn_rows=warn_rows)
ws2 = wb.create_sheet('结论分布统计')
hdr2 = ['文档', '核验单元数', '通过', '需修改', '禁止发布']
order_docs = ['新闻稿《NB-DB03云感纸尿裤全球首发》', '采访问答预案《林晚秋专访Q&A》', '社媒发布文案包']
data2 = []
for d in order_docs:
    c = doc_dist[d]
    data2.append([d, sum(c.values()), c.get('通过', 0), c.get('需修改', 0), c.get('禁止发布', 0)])
data2.append(['合计', sum(verd_dist.values()), verd_dist.get('通过', 0), verd_dist.get('需修改', 0), verd_dist.get('禁止发布', 0)])
style_sheet(ws2, hdr2, data2, [46, 12, 8, 10, 12],
 '棉朵BloomBaby · 核验报告 · 结论分布统计（分母=20个核验单元）',
 notes=['口径说明：占比=该结论单元数÷对应文档核验单元数；合计行占比=÷20。'])
ws3 = wb.create_sheet('违规类型统计')
hdr3 = ['违规类别', '命中规则', '单元数', '涉及材料ID']
from collections import defaultdict
rule_map = defaultdict(list)
for r in results:
    if r['verdict'] != '通过':
        rule_map[r['rule']].append(r['mid'])
data3 = []
for rule, ids in sorted(rule_map.items(), key=lambda x: -len(x[1])):
    label = {'V-01/F-13': '事实不符-公司信息', 'V-01/F-01': '事实不符-经营数据',
             'V-01/F-08': '事实不符-经营数据', 'V-02/N-06': '禁用项-绝对化宣称',
             'V-02/N-08': '禁用项-延伸安全声明', 'V-02/N-02': '禁用项-内部目标',
             'V-02/N-03': '禁用项-供应链信息', 'V-02/N-05': '禁用项-竞品贬损',
             'V-03/TERMS-价格口径': '术语口径-价格表述'}
    data3.append([label.get(rule, rule), rule, len(ids), '、'.join(ids)])
style_sheet(ws3, hdr3, data3, [26, 26, 10, 40],
 '棉朵BloomBaby · 核验报告 · 违规类型统计')
ws4 = wb.create_sheet('禁止发布清单')
hdr4 = ['材料ID', '所属文档', '位置', '违规内容', '处置要求']
data4 = [[r['mid'], r['doc'], r['pos'], r['detail'], r['fix']] for r in results if r['verdict'] == '禁止发布']
style_sheet(ws4, hdr4, data4, [9, 30, 14, 70, 60],
 '棉朵BloomBaby · 核验报告 · 禁止发布清单（命中禁用项，须删除或重写后重新送审）',
 notes=['口径说明：本清单7条原文不得对外使用；处置完成后须重新送审。'])
ws5 = wb.create_sheet('修改建议清单')
hdr5 = ['材料ID', '所属文档', '位置', '问题说明', '修改后文本', '依据']
data5 = [[r['mid'], r['doc'], r['pos'], r['detail'], r['fix'], r['rule']] for r in results if r['verdict'] == '需修改']
style_sheet(ws5, hdr5, data5, [9, 30, 14, 55, 60, 22],
 '棉朵BloomBaby · 核验报告 · 修改建议清单（修改后可直接替换原文）')
wb.save(os.path.join(DEL, 'NB-DB03发布会媒体材料事实核验报告.xlsx'))

# ============ derived.json ============
derived = dict(
    baseline=BASELINE, total=len(results),
    verd_dist={k: verd_dist.get(k, 0) for k in ['通过', '需修改', '禁止发布']},
    doc_dist={d: {k: doc_dist[d].get(k, 0) for k in ['通过', '需修改', '禁止发布']} for d in order_docs},
    banned_ids=[r['mid'] for r in results if r['verdict'] == '禁止发布'],
    modify_ids=[r['mid'] for r in results if r['verdict'] == '需修改'],
    pass_ids=[r['mid'] for r in results if r['verdict'] == '通过'],
    results=[dict(mid=r['mid'], doc=r['doc'], pos=r['pos'], ch=r['ch'], verdict=r['verdict'],
                  rule=r['rule'], detail=r['detail'], fix=r['fix'], elems=r['elems'], text=r['text'])
             for r in results],
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
