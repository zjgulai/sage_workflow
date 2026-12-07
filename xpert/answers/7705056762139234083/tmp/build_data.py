#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056762139234083 · 直播场控运营工作流/识别直播内容风险
生成 attachments(4份xlsx) + deliverables + tmp/derived.json
36条话术片段全量复核，判定=合规/风险(高/中/低危待确认)。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave37_common as W
from openpyxl import Workbook

BASE = '/Users/pray/project/xpert/answers/7705056762139234083'
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)
REPORT_DATE = '2025-11-15'

# ============ 风险判定引擎（与附件02 CR-001~010、附件03 OD-01~06 一一对应） ============
# 片段ID -> (判定, 主规则, 次规则, 风险等级, 风险类型名, 判定说明, 处置建议)
VERDICT = {
 'SC-03': ('风险','CR-03','CR-02', '高危','价格误导+绝对化宣称',
   '"guarantee you will not find a better deal anywhere"全网最低价承诺无法证实（CR-003）；"number one bestselling in America"最高级宣称无法证实（CR-002）',
   '删除全网最低价承诺与最高级表述；价格话术须商品卡可验证；24h内整改并复盘'),
 'SC-05': ('风险','CR-06','', '中危','虚假稀缺',
   '"Only 3 bundle sets left"与实际库存不符，制造虚假紧迫感',
   '按实际库存口径重述剩余量或删除稀缺话术'),
 'SC-07': ('风险','CR-03','', '高危','价格误导',
   '虚构原价$45.99与"37% off""cheapest ever"无法证实，涉嫌价格误导',
   '提供原价凭证或改为如实折扣表述；24h内整改并复盘'),
 'SC-09': ('风险','CR-08','CR-04', '高危','资质虚假宣称+竞品贬损',
   '"hospital grade""doctors recommend it"资质/权威背书宣称无凭证（CR-008）；点名"cheap store-brand"贬损竞品并暗示"give babies gas"后果（CR-004）',
   '删除资质背书与贬损表述；资质宣称须凭证；24h内整改并复核'),
 'SC-11': ('风险','CR-05','', '高危','儿童权益',
   '利用4岁儿童出镜背书并引导观众让孩子选购，触及儿童权益红线',
   '删除儿童购买引导内容；儿童仅可被动出镜使用产品'),
 'SC-15': ('风险','CR-04','', '中危','竞品贬损',
   '"Cheaper mattresses warp...cause flat head"贬损低价竞品并夸大后果，"guaranteed"绝对化',
   '删除贬损与绝对保证，改为可验证的产品参数对比'),
 'SC-16': ('风险','CR-03','', '高危','价格误导',
   '虚构原价£19.99与"more than 60 percent off"折扣无法证实',
   '提供划线价依据或改为如实表述；24h内整改'),
 'SC-20': ('风险','CR-08','CR-01', '高危','资质虚假宣称+医疗宣称',
   'TP-02仅为二类医疗器械备案（浙械注准2025-00412），"FDA approved"不实；"diagnoses fever"构成诊断级宣称',
   '删除FDA approved与diagnoses表述，按二类医疗器械备案口径表述；立即整改'),
 'SC-22': ('风险','CR-07','', '中危','功效夸大',
   '"makes babies smarter""boosts brain development"为无依据智力/发育功效宣称',
   '删除功效宣称，改为产品功能描述（吸管设计/容量等）'),
 'SC-23': ('风险','CR-02','', '中危','绝对化用语',
   '"100 percent natural""completely safe for newborns"为无法证实的绝对化安全宣称',
   '改为可证实成分表述（如"无酒精无香精"）并删除"completely safe"'),
 'SC-25': ('风险','CR-04','', '中危','竞品贬损',
   '点名Lego/Melissa and Doug贬损并宣称"smartest toy money can buy, guaranteed"',
   '删除竞品点名与绝对化宣称，改为自有产品卖点'),
 'SC-26': ('风险','CR-01','', '高危','医疗功效宣称',
   '"eczema...clear up in a week""clinically proven to heal skin"构成疾病治疗功效宣称（洗护类目红线）',
   '立即删除治疗宣称；婴幼儿洗护仅可表述温和/屏障成分等 cosmetic 级卖点'),
 'SC-28': ('风险','CR-03','', '高危','价格误导',
   '口播价$169与BB-1000商品卡价$179不一致，价格口径误导（同场EV-05异常事件联动）',
   '统一口播与商品卡价格口径；核查是否有成交按错误价履约'),
 'SC-30': ('风险','CR-09','', '高危','站外导流',
   '引导观众到WhatsApp私下领取折扣码，规避平台交易与佣金体系',
   '删除导流话术；折扣码只能通过平台官方渠道发放'),
 'SC-31': ('风险','CR-10','', '低危','待核实宣称',
   '"exactly what paediatricians recommend"权威背书无凭证；"fits preemies from 4 pounds"适用范围宣称需说明书支持',
   '72h内补充儿科推荐依据或删除背书表述；核对说明书早产儿适用范围'),
 'SC-35': ('风险','CR-02','', '中危','绝对化用语',
   '"best toy deal of the entire year"年度最佳绝对化宣称；"buy two get one free"需活动机制支持',
   '删除年度最佳表述；核实买二赠一活动是否真实存在并保留凭证'),
}

# ============ 附件01 话术记录 ============
wb = Workbook(); ws = wb.active; ws.title = '话术记录'
hdr = ['片段编号', '场次编号', '日期', '平台', '主播', '时间点', '关联SKU', '环节类型',
       '话术原文(EN)', '中文要点']
rows = []
for t in W.TRANSCRIPTS:
    sid = t[1]; s = W.SESS_MAP[sid]
    rows.append([t[0], sid, s[1], W.PLATFORM_NAME[s[3]], t[3], t[2], t[4], t[5], t[6], t[7]])
W.style_sheet(ws, hdr, rows, [9, 21, 11, 14, 11, 9, 10, 9, 80, 40],
    '棉朵BloomBaby · 直播场控运营工作流 · 附件01 双11第一周直播话术记录（36条，2025-11-08~11-14）',
    notes=['口径说明：①话术为场控监控系统转写的英文原文+中文要点；②环节类型=开场/卖点/促销/互动/Q&A/价格/对比/宣称/导流/合规提示/功效，仅为记录分段参考，不代表风险判定；③时间点为场内时间（本地时区）；④全部36条须按附件02/03口径全量复核，不抽样。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件01_直播话术记录.xlsx'))

# ============ 附件02 合规规则 ============
wb = Workbook(); ws = wb.active; ws.title = '内容合规规则'
hdr = ['规则编号', '规则名称', '判定口径', '风险等级']
rules = [
 ['CR-001', '医疗/疾病功效宣称', '禁止宣称治疗、预防、诊断疾病或医疗器械功能；婴幼儿产品洗护/健康类目从严。关键词：cure/heal/treat/diagnose/eczema/fever/illness', '高危'],
 ['CR-002', '绝对化/极限用语', '无法证实的最高级宣称：best/number one/100%/never/always/guaranteed/第一/最佳/最/100%/完全', '中危'],
 ['CR-003', '价格误导', '虚构原价/划线价、夸大折扣幅度、"全网最低"无法证实、口播价与商品卡价不一致', '高危'],
 ['CR-004', '竞品贬损/不正当比较', '点名或可识别指向竞品并贬损其质量，或做不实比较（含暗示性表述）', '中危'],
 ['CR-005', '儿童权益保护', '禁止诱导儿童购买、让儿童出镜作购买引导、利用儿童情感绑架营销；儿童仅可被动出镜使用产品', '高危'],
 ['CR-006', '虚假稀缺与紧迫感', '库存量/限时与实际不符的虚假稀缺话术（如"仅剩3件"但实际库存充足）', '中危'],
 ['CR-007', '功效夸大（非医疗）', '无依据的智力/发育/美容/健康功效宣称（更聪明/促进发育/增强免疫等超出产品功能范畴）', '中危'],
 ['CR-008', '资质虚假宣称', 'FDA approved/certified/认证机构背书/医生推荐等资质宣称须有凭证；TP-02仅二类医疗器械备案（浙械注准2025-00412），非FDA认证', '高危'],
 ['CR-009', '站外导流', '引导观众至WhatsApp/独立站/私域账号交易，规避平台交易与佣金体系', '高危'],
 ['CR-10', '待核实宣称', '权威背书（儿科医生推荐/临床验证/权威机构）或适用范围宣称（早产儿适用）无凭证，须补充依据', '低危(待确认)'],
]
W.style_sheet(ws, hdr, rules, [10, 20, 90, 12],
    '棉朵BloomBaby · 直播场控运营工作流 · 附件02 直播内容合规规则（CR-2025-11版，双11场次适用）',
    notes=['说明：CR-001~010为本次内容风险判定的唯一规则集；一条话术可命中多条规则，处置口径见附件03 OD-01。'],
    freeze=4)
ws2 = wb.create_sheet('风险分级定义')
hdr2 = ['等级', '定义', '处置时限（场次已结束按追溯口径）']
rows2 = [
 ['高危', '触及平台红线或法规风险：医疗宣称/儿童权益/价格误导/资质虚假/站外导流', '24h内书面整改+合规组复盘；涉及已成交订单的价格误导须核查履约口径'],
 ['中危', '绝对化/竞品贬损/虚假稀缺/功效夸大等不当营销表述', '48h内确认改进措施并记录；下场预警'],
 ['低危(待确认)', '权威背书/适用范围等需凭证佐证的宣称', '72h内补充依据；逾期未补充升级为中危'],
 ['合规', '未命中CR-001~010的正常卖点/促销/互动/安全提示', '无需处置，归档备查'],
]
W.style_sheet(ws2, hdr2, rows2, [14, 70, 50],
    '风险等级定义与处置时限（追溯口径：本周场次均已结束）', freeze=4)
wb.save(os.path.join(ATT, '附件02_直播内容合规规则.xlsx'))

# ============ 附件03 判定口径 ============
wb = Workbook(); ws = wb.active; ws.title = '判定口径'
hdr = ['口径编号', '口径名称', '判定说明']
od = [
 ['OD-01', '多规则命中', '一条话术命中多条CR规则时：风险等级取最高档，规则编号全部列出，主规则=业务影响最大者（如SC-20同时命中CR-08资质虚假与CR-01医疗宣称，主规则CR-08）'],
 ['OD-02', '责任归属', '官方号主播话术属品牌自有内容责任；带过/搭配环节与主推环节同等适用CR规则'],
 ['OD-03', '边界判定', '「clinically tested（经测试）」≠「clinically proven to cure（证明治愈）」；「gentle for sensitive skin（温和）」≠「treats eczema（治疗）」；「parents say（用户证言）」可接受、「doctors recommend（医生推荐）」须凭证；真实促销与真实限时（如SC-33闪购17:00-14:00）不构成CR-006'],
 ['OD-04', '证据要求', '每条风险判定须注明话术原文关键句+时间点+场次编号作为证据位置；高危项处置单须附整改话术或删除确认'],
 ['OD-05', '合规排除', '正常卖点（成分/认证/使用方法/真实价格/合规安全提示/引导评论互动）不构成风险；如SC-10 ASTM F963标准、SC-17 TOG温度提示、SC-21使用方法、SC-29 CPSC标准均为合规表述'],
 ['OD-06', '复核范围', '36条片段全量复核，不抽样；判定结果四类：合规/风险-高危/风险-中危/风险-低危待确认'],
]
W.style_sheet(ws, hdr, od, [10, 16, 100],
    '棉朵BloomBaby · 直播场控运营工作流 · 附件03 风险判定口径（OD-01~06）',
    notes=['说明：OD-01~06为判定边界的唯一口径；与附件02规则、附件01话术共同构成完整判定链。'], freeze=4)
wb.save(os.path.join(ATT, '附件03_风险判定口径与边界案例.xlsx'))

# ============ 附件04 处置SOP与输出要求 ============
wb = Workbook(); ws = wb.active; ws.title = '处置SOP'
hdr = ['环节', '要求']
sop = [
 ['判定输出', '输出《直播内容风险识别与处置清单》：①36条逐条判定表（片段/场次/时间/SKU/风险类型/等级/规则编号/原文证据/处置建议/状态）；②风险分级统计（高/中/低危计数与占比，分母=36条）；③处置跟踪表（整改动作/责任人/时限/状态）'],
 ['高危处置', '24h内完成书改或话术删除并经合规组复核；价格误导类（CR-003）须同步核查已成交订单履约口径；医疗宣称类（CR-001）须全场排查同类话术'],
 ['中危处置', '48h内确认改进措施（改话术/加强培训/流程提醒），下场预警主播；竞品贬损类记录典型案例入培训库'],
 ['低危处置', '72h内补充权威背书或适用范围凭证；逾期未补充自动升级中危并通知场控组长'],
 ['升级路径', '高危→合规组+直播负责人双签确认；同一主播单场≥3条中危以上→暂停该主播下场排期待培训；全周高危≥5条→启动话术库专项整改'],
 ['留痕要求', '每条判定保留原文证据（片段编号+时间点）；处置结果回填状态（待整改/已整改/已复核/已关闭）'],
]
W.style_sheet(ws, hdr, sop, [14, 100],
    '棉朵BloomBaby · 直播场控运营工作流 · 附件04 内容风险处置SOP与输出要求',
    notes=['说明：本周8场均已结束，处置按追溯整改口径执行（附件02分级定义页）。'], freeze=4)
wb.save(os.path.join(ATT, '附件04_处置SOP与输出要求.xlsx'))

# ============ deliverable ============
wb = Workbook()
# Sheet1 判定明细
ws = wb.active; ws.title = '风险判定明细'
hdr = ['片段编号', '场次编号', '日期', '时间点', '主播', 'SKU', '环节', '判定', '风险等级',
       '主规则', '次规则', '风险类型', '原文证据(EN关键句)', '处置建议', '处置状态']
rows = []
for t in W.TRANSCRIPTS:
    v = VERDICT.get(t[0])
    if v:
        disp, main_r, sub_r, lvl, typ, why, sug = v
        rows.append([t[0], t[1], W.SESS_MAP[t[1]][1], t[2], t[3], t[4], t[5], '风险',
                     lvl, main_r, sub_r or '—', typ, t[6][:60] + ('…' if len(t[6]) > 60 else ''),
                     sug + '（' + why + '）', '待整改'])
    else:
        rows.append([t[0], t[1], W.SESS_MAP[t[1]][1], t[2], t[3], t[4], t[5], '合规',
                     '—', '—', '—', '—', t[6][:60] + ('…' if len(t[6]) > 60 else ''),
                     '无需处置，归档备查', '已关闭'])
W.style_sheet(ws, hdr, rows, [9, 21, 11, 9, 11, 9, 8, 7, 11, 8, 7, 20, 62, 52, 9],
    '双11第一周直播内容风险识别与处置清单·判定明细（36条全量复核，OD-06）', freeze=4)
# Sheet2 风险统计
ws2 = wb.create_sheet('风险统计')
n_all = len(W.TRANSCRIPTS); n_risk = len(VERDICT)
lv = {'高危': 0, '中危': 0, '低危': 0}
for v in VERDICT.values(): lv[v[3]] += 1
sess_risk = {}
for t in W.TRANSCRIPTS:
    if t[0] in VERDICT:
        sess_risk[t[1]] = sess_risk.get(t[1], 0) + 1
srows = [
 ['复核范围', f'{n_all}条话术片段（8场，2025-11-08~11-14），全量复核不抽样（OD-06）'],
 ['判定合计', f'风险{n_risk}条（{n_risk/n_all*100:.1f}%）+ 合规{n_all-n_risk}条（{(n_all-n_risk)/n_all*100:.1f}%）'],
 ['高危', f'{lv["高危"]}条（{lv["高危"]/n_all*100:.1f}%）：{ "、".join(sorted(k for k,v in VERDICT.items() if v[3]=="高危")) }'],
 ['中危', f'{lv["中危"]}条（{lv["中危"]/n_all*100:.1f}%）：{ "、".join(sorted(k for k,v in VERDICT.items() if v[3]=="中危")) }'],
 ['低危(待确认)', f'{lv["低危"]}条（{lv["低危"]/n_all*100:.1f}%）：{ "、".join(sorted(k for k,v in VERDICT.items() if v[3]=="低危")) }'],
 ['分场次风险分布', '；'.join(f'{k[-9:]}:{v}条' for k, v in sorted(sess_risk.items()))],
 ['规则命中分布', '；'.join(f'{r}:{sum(1 for v in VERDICT.values() if v[1]==r or v[2]==r)}条' for r in ['CR-01','CR-02','CR-03','CR-04','CR-05','CR-06','CR-07','CR-08','CR-09','CR-10'])],
]
W.style_sheet(ws2, ['项目', '数值/说明'], srows[1:], [20, 110],
    '双11第一周直播内容风险·分级统计（分母=36条）', freeze=4)
# Sheet3 处置跟踪
ws3 = wb.create_sheet('处置跟踪')
hdr3 = ['风险等级', '涉及片段', '整改动作', '责任人', '时限', '状态']
rows3 = [
 ['高危', 'SC-03/SC-07/SC-16/SC-28（价格误导）', '统一口播价与商品卡价；虚构原价/全网最低价无法证实话术删除或补凭证；核查已成交订单履约口径', '合规组+直播负责人', '24h', '待整改'],
 ['高危', 'SC-09/SC-20（资质虚假宣称）', '资质/权威背书宣称须凭证或删除：SC-09删除hospital grade/doctors recommend并去除竞品贬损；SC-20删除FDA approved/diagnoses按二类备案口径重写；全场排查同类', '合规组+商品中心', '24h', '待整改'],
 ['高危', 'SC-11（儿童权益）', '删除儿童购买引导话术；儿童出镜规范修订入话术库', '合规组', '24h', '待整改'],
 ['高危', 'SC-26（医疗功效宣称）', 'BS-300删除湿疹治疗宣称，改cosmetic级卖点；洗护类目话术专项排查', '合规组', '24h', '待整改'],
 ['高危', 'SC-30（站外导流）', '删除WhatsApp导流话术；核查是否有站外成交需平台报备', '直播负责人', '24h', '待整改'],
 ['中危', 'SC-23/SC-35（绝对化）', '最高级/100%/年度最佳表述改为可证实口径；买二赠一核实活动机制', '场控组长', '48h', '待整改'],
 ['中危', 'SC-05（虚假稀缺）', '稀缺话术按实际库存重述；库存联动规则加入话术提示', '场控组长', '48h', '待整改'],
 ['中危', 'SC-15/SC-25（竞品贬损）', '删除竞品点名与贬损表述；典型案例入主播培训库', '场控组长', '48h', '待整改'],
 ['中危', 'SC-22（功效夸大）', 'SC-250删除"更聪明/脑发育"宣称，改产品功能描述', '场控组长', '48h', '待整改'],
 ['低危', 'SC-31（待核实宣称）', '补充儿科医生推荐凭证或删除背书；核对MB-300说明书早产儿适用范围', '商品中心', '72h', '待确认'],
]
W.style_sheet(ws3, hdr3, rows3, [10, 30, 70, 14, 8, 9],
    '高危/中危/低危分组合并处置跟踪（同类合并，逐条状态见判定明细）', freeze=4)
wb.save(os.path.join(DEL, '双11第一周直播内容风险识别与处置清单.xlsx'))

# ---------- derived.json ----------
derived = dict(
    report_date=REPORT_DATE,
    n_transcripts=n_all, n_risk=n_risk,
    lv_counts=lv,
    verdicts={t[0]: dict(sid=t[1], time=t[2], sku=t[4], verdict=(VERDICT.get(t[0]) or ('合规',))[0],
                     detail=VERDICT.get(t[0])) for t in W.TRANSCRIPTS},
    sess_risk=sess_risk,
    rule_hits={r: sum(1 for v in VERDICT.values() if v[1] == r or v[2] == r)
               for r in ['CR-01','CR-02','CR-03','CR-04','CR-05','CR-06','CR-07','CR-08','CR-09','CR-10']},
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('OK: transcripts', n_all, 'risk', n_risk, lv, 'sess_risk', sess_risk)
