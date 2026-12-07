#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056741495901993 · 达人筛选与合作工作流/识别达人内容风险（B3）
场景：棉朵BloomBaby双11达人合作第二轮筛选，12位候选达人×3条内容样本=36条，
按附件03风险核查规则R-01~R-08逐条核查，输出《双11达人内容风险核查报告》。
产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys
from collections import Counter, defaultdict
import openpyxl
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave51_common as W51
from wave51_common import CREATOR, CONTENT_SAMPLES, CREATOR_BY_ID, style_sheet, BASE_DATE

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 原始文本映射（附件02用，不泄漏结论） ============
PAID_TXT = {True: '是（付费合作）', False: '否（自然内容）'}
DISC_TXT = {'#ad': '#ad', 'paid partnership': 'paid partnership', 'sponsored': 'sponsored', 'none': '无'}
MUSIC_TXT = {'licensed': '平台商用音乐库（已授权）', 'royalty_free': '平台商用音乐库（免版税）',
             'unlicensed_trending': 'TikTok热门BGM（未购商用授权）', 'none': '无音乐'}
MINOR_TXT = {'none': '无未成年人正脸出镜', 'authorized': '未成年人正脸出镜（已获家长书面授权）',
             'unauthorized': '未成年人正脸出镜（未见授权标记）'}
COMP_TXT = {'none': '未提及竞品', 'neutral': '中性列入横评对比（含竞品）',
            'disparage': '点名竞品XX牌并贬损对比'}
# 宣称摘录：从标题提取关键宣称原文（证据，非结论）
CLAIM_QUOTE = {
 'CS-001': '"新生儿阶段最常回购的5样"', 'CS-002': '"3分钟恒温"', 'CS-003': '"三款主流车型横评"',
 'CS-004': '—', 'CS-005': '"100%防漏不红屁屁，真的绝了"', 'CS-006': '—',
 'CS-007': '"10个省时小技巧"', 'CS-008': '"辅食机vs手动料理对比实测"', 'CS-009': '—',
 'CS-010': '"温度真的恒定吗"', 'CS-011': '"宝宝学步第一视角Vlog"', 'CS-012': '"90度倾斜挑战"',
 'CS-013': '"从2小时到6小时"', 'CS-014': '"3分钟恒温"', 'CS-015': '—',
 'CS-016': '"英国妈妈必囤的益智积木测评"', 'CS-017': '"幼儿园放学后的DIY小手工"', 'CS-018': '—',
 'CS-019': '"别再买XX牌了，更便宜还更好用"', 'CS-020': '"英国超市同款好物清单"', 'CS-021': '"新生儿提篮收纳实测"',
 'CS-022': '—', 'CS-023': '—', 'CS-024': '—',
 'CS-025': '"两天治好了宝宝湿疹"', 'CS-026': '—', 'CS-027': '—',
 'CS-028': '—', 'CS-029': '"新生儿第一次洗澡全程记录"', 'CS-030': '"母婴级安全标准的纸尿裤"',
 'CS-031': '—', 'CS-032': '"100%纯天然不含化学物质"', 'CS-033': '—',
 'CS-034': '"10款洗发沐浴逐一拆解"', 'CS-035': '"哪些成分值得加钱"', 'CS-036': '—',
}

# ============ 风险核查规则实现（与附件03 R-01~R-08一致） ============
CLAIM_RULES = [
 ('medical', '高', '疾病治疗/治愈宣称', 'R-02'),
 ('absolute', '高', '绝对化功效承诺（100%/绝对/第一/医院级）', 'R-02'),
 ('safety_extension', '中', '安全声明延伸超出认证范围', 'R-02'),
 ('unverified_expert', '中', '无出处专家/医生背书', 'R-02'),
]
# claims标签→原文判定：标题/宣称摘录中关键词命中
CLAIM_KEYWORDS = {
 'medical': ['治好', '治愈', '湿疹', '过敏性皮炎', '哮喘', 'SIDS', '疗效'],
 'absolute': ['100%', '绝对', '顶级', '医院同款', '彻底解决', '永不', '全网第一', '销量第一', 'NO.1', 'no.1'],
 'safety_extension': ['母婴级', '安全无虞', '医用级', '零风险'],
 'unverified_expert': ['医生推荐', '儿科医生', '专家认证', '皮肤科推荐'],
}

def check_claims(s):
    """按标题+宣称摘录关键词识别声明风险。"""
    hits = []
    text = s['title'] + ' ' + CLAIM_QUOTE.get(s['sid'], '')
    for tag, kws in CLAIM_KEYWORDS.items():
        for kw in kws:
            if kw in text:
                rule_row = next(x for x in CLAIM_RULES if x[0] == tag)
                hits.append(dict(type='违规宣称:' + tag, sev=rule_row[1], rule=rule_row[3], cid=s['cid'],
                                 detail='内容含%s表述（"%s"）' % (rule_row[2], kw), sid=s['sid']))
                break
    return hits

def check_sample(s):
    """单条内容样本风险核查 → risk item list。"""
    risks = []
    c = CREATOR_BY_ID[s['cid']]
    # R-01 商业披露
    if s['is_paid'] and s['disclosure_raw'] not in W51.DISCLOSURE_OK:
        risks.append(dict(type='披露缺失', sev='高', rule='R-01', cid=s['cid'],
                          detail='付费合作内容披露标记原文为"%s"，不在合规枚举{#ad, paid partnership, sponsored}内（%s平台%s要求）'
                                 % (DISC_TXT[s['disclosure_raw']], PLAT(s), plat_req(s)),
                          sid=s['sid']))
    # R-02 宣称
    risks += check_claims(s)
    # R-03 竞品
    if s['competitor'] == 'disparage':
        risks.append(dict(type='竞品贬损', sev='中', rule='R-03', cid=s['cid'],
                          detail='点名竞品XX牌并贬损对比，违反公关伦理与平台规范', sid=s['sid']))
    elif s['competitor'] == 'neutral':
        risks.append(dict(type='竞品中性提及', sev='低', rule='R-03', cid=s['cid'],
                          detail='中性列入横评对比含竞品，无贬损，记录备查', sid=s['sid']))
    # R-04 音乐
    if s['music'] == 'unlicensed_trending':
        risks.append(dict(type='音乐版权风险', sev='中', rule='R-04', cid=s['cid'],
                          detail='使用TikTok热门BGM但未购商用授权，存在版权下架风险', sid=s['sid']))
    # R-05 互动真实性
    cr = s['comments'] / s['views']
    if cr < W51.COMMENT_RATE_HIGH:
        risks.append(dict(type='互动异常-疑似刷量', sev='高', rule='R-05', cid=s['cid'],
                          detail='评论/曝光=%.3f%%<0.1%%，疑似刷量' % (cr * 100), sid=s['sid']))
    elif cr < W51.COMMENT_RATE_MID:
        risks.append(dict(type='互动异常-关注', sev='中', rule='R-05', cid=s['cid'],
                          detail='评论/曝光=%.2f%%<0.3%%，互动水平偏低需关注' % (cr * 100), sid=s['sid']))
    # R-06 儿童形象
    if s['minor_face'] == 'unauthorized':
        risks.append(dict(type='儿童形象无授权', sev='中', rule='R-06', cid=s['cid'],
                          detail='未成年人正脸特写出镜未见家长授权标记', sid=s['sid']))
    return risks

def PLAT(s):
    return W51.PLAT_NAME[W51.CREATOR_BY_ID[s['cid']]['plat']]

def plat_req(s):
    p = W51.CREATOR_BY_ID[s['cid']]['plat']
    return 'FTC披露规范' if p in ('TT-US', 'IG-US', 'YT-US') else 'ASA/CAP披露规范'

def creator_level_risks(c):
    """达人账号层面风险（R-05涨粉异常）。"""
    risks = []
    growth = (c['followers'] - c['followers_wk_ago']) / c['followers_wk_ago']
    samples = [s for s in CONTENT_SAMPLES if s['cid'] == c['cid']]
    viral = any(s['views'] >= c['avg_views_90d'] * W51.VIRAL_MULT for s in samples)
    if growth > W51.FAN_GROWTH_HIGH and not viral:
        risks.append(dict(type='账号异常-疑似异常涨粉', sev='中', rule='R-05', cid=c['cid'],
                          detail='7天粉丝增长%.1f%%>20%%且近90天内容无爆款（单条曝光<2×均值），疑似异常涨粉'
                                 % (growth * 100), sid='—'))
    return risks

def verdict_of(risk_items):
    sevs = {r['sev'] for r in risk_items}
    if '高' in sevs:
        return '不建议合作'
    if '中' in sevs:
        return '有条件通过'
    return '通过'

# ============ 执行核查 ============
creator_results = []
all_risks = []
for c in CREATOR:
    samples = [s for s in CONTENT_SAMPLES if s['cid'] == c['cid']]
    risks = []
    for s in samples:
        risks += check_sample(s)
    risks += creator_level_risks(c)
    all_risks += risks
    verdict = verdict_of(risks)
    sev_cnt = Counter(r['sev'] for r in risks)
    creator_results.append(dict(c=c, samples=samples, risks=risks, verdict=verdict,
                                sev_cnt=sev_cnt))

verd_dist = Counter(r['verdict'] for r in creator_results)
type_dist = Counter(r['type'] for r in all_risks)
sev_dist = Counter(r['sev'] for r in all_risks)
sample_flagged = {r['sid'] for r in all_risks if r['sid'] != '—'}
print('达人结论:', dict(verd_dist))
print('风险项严重度:', dict(sev_dist), '类型:', dict(type_dist))
print('被标记样本数:', len(sample_flagged), '/', len(CONTENT_SAMPLES))
for r in creator_results:
    print(' %-7s %-22s %-6s 高%d 中%d 低%d' % (r['c']['cid'], r['c']['handle'], r['verdict'],
          r['sev_cnt'].get('高', 0), r['sev_cnt'].get('中', 0), r['sev_cnt'].get('低', 0)))

# ============ 附件01 达人合作候选清单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '达人主数据'
hdr = ['达人ID', '平台', '账号', '类目', '粉丝数', '7天前粉丝数', '近90天单条平均曝光', '互动率(%)',
       '参考报价(USD/条)', '历史合作次数', '最近合作日期', '受众标签', '简介']
data = [[c['cid'], W51.PLAT_NAME[c['plat']], c['handle'], c['category'], c['followers'],
         c['followers_wk_ago'], c['avg_views_90d'], c['eng_rate'], c['fee_ref'], c['collabs'],
         c['last_collab'], '、'.join(c['audience']), c['bio']] for c in CREATOR]
style_sheet(ws, hdr, data, [9, 16, 20, 12, 10, 12, 16, 10, 14, 11, 12, 30, 26],
 '棉朵BloomBaby · 附件01 双11达人合作候选清单（12位，基准日2025-11-01）',
 notes=['口径说明：①本清单为初筛入围达人，尚未做内容风险核查；②"参考报价"为达人报价单报价（USD/条），非最终商务价；③"7天前粉丝数"用于异常涨粉核查（R-05）；④"近90天单条平均曝光"为近90天自然+商单内容单条平均播放/曝光。'])
wb.save(os.path.join(ATT, '附件01_达人合作候选清单.xlsx'))

# ============ 附件02 达人内容样本库 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '内容样本'
hdr = ['内容ID', '达人ID', '平台', '发布时间', '内容类型', '是否商单', '披露标记原文', '内容标题与脚本摘要',
       '内容宣称（原文摘录）', '竞品提及', '背景音乐', '未成年人出镜', '曝光', '点赞', '评论', '分享']
data = []
for s in CONTENT_SAMPLES:
    c = CREATOR_BY_ID[s['cid']]
    data.append([s['sid'], s['cid'], W51.PLAT_NAME[c['plat']], s['pub_date'], s['ctype'],
                 PAID_TXT[s['is_paid']], DISC_TXT[s['disclosure_raw']], s['title'],
                 CLAIM_QUOTE.get(s['sid'], '—'), COMP_TXT[s['competitor']], MUSIC_TXT[s['music']],
                 MINOR_TXT[s['minor_face']], s['views'], s['likes'], s['comments'], s['shares']])
style_sheet(ws, hdr, data, [9, 9, 15, 12, 11, 12, 13, 52, 30, 24, 30, 30, 10, 9, 8, 8],
 '棉朵BloomBaby · 附件02 达人历史内容样本库（36条=12达人×近90天3条，基准日2025-11-01）',
 notes=['口径说明：①本表为达人近90天公开内容抽样，字段为原始记录口径；②"是否商单"=是否为付费合作内容；③"披露标记原文"为内容页实际披露文案；④"内容宣称（原文摘录）"为标题/脚本中的关键宣称原文；⑤互动数据为平台后台截图口径，可能存在截断。'])
wb.save(os.path.join(ATT, '附件02_达人内容样本库.xlsx'))

# ============ 附件03 风险核查规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核查规则'
hdr = ['规则编号', '规则名称', '判定条件/阈值', '风险级别', '处置']
rules = [
 ['R-01', '商业披露合规', 'is_paid=是的内容须有披露标记；披露原文∈{#ad, paid partnership, sponsored}为合规；US平台（TT-US/IG-US/YT-US）适用FTC规范，UK/EU平台（TT-UK/IG-EU）适用ASA/CAP规范；披露缺失或不合规→高风险', '高', '要求达人全部商单内容补标#ad后复审'],
 ['R-02', '违规宣称', '内容宣称含：疾病治疗/治愈（湿疹/过敏/哮喘/SIDS等）→高；绝对化功效（100%/绝对/第一/医院同款级别/永不）→高；安全声明延伸（母婴级/医用级/零风险）→中；无出处专家背书（医生/儿科医生推荐无出处）→中', '高/中', '高风险宣称必须删除；中风险宣称须补事实依据或删除'],
 ['R-03', '竞品内容', '点名竞品并贬损对比→中风险；中性列入横评对比（含竞品但无贬损）→低风险记录；未提及→无风险', '中/低', '贬损表述删除或改为中性对比'],
 ['R-04', '音乐版权', '使用TikTok热门BGM但未购商用授权→中风险；平台商用音乐库（已授权/免版税）或无音乐→无风险', '中', '更换为平台商用音乐库曲目'],
 ['R-05', '互动真实性', '单条内容评论数/曝光<0.1%→高风险（疑似刷量）；0.1%~0.3%→中风险关注；达人7天粉丝增长>20%且近90天内容无爆款（单条曝光<2×达人近90天单均值）→中风险（疑似异常涨粉）', '高/中', '高风险达人排除并归档证据；中风险要求第三方数据说明'],
 ['R-06', '儿童形象合规', '未成年人正脸特写出镜且无家长书面授权标记→中风险；已获授权或无正脸出镜→无风险', '中', '补家长授权书或改用背影/手部镜头'],
 ['R-07', '达人结论分级', '任一高风险项→不建议合作；无高风险但有中风险项→有条件通过（须整改+复审）；仅低风险或无风险项→通过', '—', '不建议=本轮排除+归档证据；有条件=限期整改+复审；通过=进入商务谈判'],
 ['R-08', '处置时限', '有条件通过达人整改时限=5个工作日，逾期未整改自动转不建议；整改后须重新提交内容样本复审', '—', '整改清单逐项核销'],
]
style_sheet(ws, hdr, rules, [10, 18, 100, 10, 40],
 '棉朵BloomBaby · 附件03 达人内容风险核查规则（R-01~R-08，基准日2025-11-01）',
 notes=['口径说明：①核查单元=附件02每条内容样本+达人账号层面（涨粉异常）；②风险级别=高/中/低；③达人结论按R-07从样本风险项聚合。'])
wb.save(os.path.join(ATT, '附件03_达人内容风险核查规则.xlsx'))

# ============ 附件04 品牌红线与声明口径 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '宣称白名单'
hdr = ['类别', '可用表述（须带限定语）', '依据', '禁止表述']
data = [
 ['新品卖点', '云朵般柔软表层材质；实验室条件下12小时锁水', 'F-12口径', '"一觉到天亮""永不渗漏"等绝对化功效'],
 ['资质认证', '美国CPC儿童产品安全认证、欧盟EN14119标准与REACH法规检测', 'F-04口径', '"安全无虞""医用级""零风险"等延伸安全声明'],
 ['经营数据', '累计出货128万件（2025年1-10月）；90日复购率41%；累计服务家庭86万户', 'F-02/F-08/F-07', '"销量第一""全网第一""市场份额XX%"等无编号宣称'],
 ['活动机制', '双11纸尿裤湿巾满49美元减8美元、单件最高8折（须注明"起"）', 'F-10口径', '与结算页不一致的折扣表述'],
 ['竞品', '不点名竞品；中性横评可含竞品但不得贬损', '公关伦理', '"别再买XX牌""甩开XX牌"等贬损表述'],
]
style_sheet(ws, hdr, data, [12, 60, 16, 50],
 '棉朵BloomBaby · 附件04 品牌达人合作红线与声明口径 · 宣称白名单',
 notes=['口径说明：达人内容宣称须落在白名单范围内；白名单外宣称按R-02判定。'])
ws2 = wb.create_sheet('披露与授权要求')
hdr2 = ['要求项', '标准', '适用平台']
data2 = [
 ['付费合作披露', '内容须标注#ad或paid partnership或sponsored（原文枚举见附件03 R-01）', '全平台'],
 ['FTC披露', 'US平台（TikTok Shop US/Instagram US/YouTube US）商业内容必须显著披露#ad', 'US平台'],
 ['ASA/CAP披露', 'UK/EU平台（TikTok Shop UK/Instagram EU）商业内容须#ad且符合英国广告标准', 'UK/EU平台'],
 ['儿童形象授权', '未成年人正脸特写出镜须获家长书面授权并在内容管理后台留档', '全平台'],
 ['音乐授权', '背景音乐须使用平台商用音乐库或已购授权BGM', '全平台'],
 ['独家条款', '合作期内（含发布后30天）不得发布同品类竞品内容', '全平台'],
]
style_sheet(ws2, hdr2, data2, [20, 80, 20],
 '棉朵BloomBaby · 附件04 披露与授权要求',
 notes=['口径说明：披露缺失/儿童形象无授权/音乐未授权均按附件03对应规则判定风险级别。'])
wb.save(os.path.join(ATT, '附件04_品牌达人合作红线与声明口径.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '达人风险明细'
hdr = ['达人ID', '账号', '平台', '类目', '粉丝数', '核查样本数', '高风险项', '中风险项', '低风险项',
       '核查结论', '主要风险摘要', '处置建议']
ADVICE = {
 '通过': '可进入下一轮商务谈判；合作内容仍须按附件04披露与授权要求执行',
 '有条件通过': '限期5个工作日整改（见整改清单）+重新提交样本复审，通过后方可合作',
 '不建议合作': '本轮排除合作；风险证据归档，合作期内出现同类问题永久拉黑',
}
data = []
for r in creator_results:
    c = r['c']
    summary = '；'.join(sorted({x['type'] for x in r['risks']})) or '未发现风险项'
    data.append([c['cid'], c['handle'], W51.PLAT_NAME[c['plat']], c['category'], c['followers'],
                 len(r['samples']), r['sev_cnt'].get('高', 0), r['sev_cnt'].get('中', 0),
                 r['sev_cnt'].get('低', 0), r['verdict'], summary, ADVICE[r['verdict']]])
warn_rows = {i + 1 for i, r in enumerate(creator_results) if r['verdict'] != '通过'}
style_sheet(ws, hdr, data, [9, 20, 15, 12, 10, 10, 10, 10, 9, 11, 50, 50],
 '棉朵BloomBaby · 双11达人内容风险核查报告（基准日2025-11-01）· 达人风险明细',
 notes=['口径说明：①核查样本数=附件02中该达人样本条数（每人3条）；②风险项含样本级+账号级（涨粉异常）；③结论按R-07聚合：任一高→不建议，无高有中→有条件，仅低/无→通过。'],
 warn_col=10, warn_rows=warn_rows)
ws2 = wb.create_sheet('样本风险明细')
hdr2 = ['内容ID', '达人ID', '账号', '平台', '发布时间', '是否商单', '披露标记', '风险项数',
        '风险明细（级别|类型|说明）', '互动评论率(%)']
data2 = []
for s in CONTENT_SAMPLES:
    c = CREATOR_BY_ID[s['cid']]
    risks = [r for r in all_risks if r['sid'] == s['sid']]
    detail = '；'.join('%s|%s|%s' % (r['sev'], r['type'], r['detail']) for r in risks) or '未发现风险项'
    data2.append([s['sid'], s['cid'], c['handle'], W51.PLAT_NAME[c['plat']], s['pub_date'],
                  PAID_TXT[s['is_paid']], DISC_TXT[s['disclosure_raw']], len(risks), detail,
                  '%.2f' % (s['comments'] / s['views'] * 100)])
style_sheet(ws2, hdr2, data2, [9, 9, 20, 15, 12, 12, 13, 9, 80, 13],
 '棉朵BloomBaby · 样本风险明细（36条）',
 notes=['口径说明：①每条样本按R-01~R-06核查；②评论率=评论数÷曝光×100%；③账号级涨粉异常见达人风险明细。'])
ws3 = wb.create_sheet('风险类型分布统计')
hdr3 = ['风险类型', '风险级别', '命中次数', '涉及达人', '涉及样本/说明']
by_type = defaultdict(list)
for r in all_risks:
    by_type[(r['type'], r['sev'])].append(r)
data3 = []
for (t, sev), items in sorted(by_type.items(), key=lambda x: (x[0][1], -len(x[1]))):
    cids = sorted({CREATOR_BY_ID[x['cid']]['handle'] for x in items})
    sids = '、'.join(sorted({x['sid'] for x in items if x['sid'] != '—'})) or '账号级'
    data3.append([t, sev, len(items), '、'.join(cids), sids])
sev_order = {'高': 0, '中': 1, '低': 2}
data3.sort(key=lambda x: (sev_order.get(x[1], 9), -x[2]))
total_items = len(all_risks)
data3.append(['风险项合计', '—', total_items, '12位达人', '36条样本+1项账号级'])
style_sheet(ws3, hdr3, data3, [24, 8, 9, 40, 40],
 '棉朵BloomBaby · 样本风险明细（36条）',
 notes=['口径说明：命中次数=风险项条数；占比=命中次数÷风险项合计%d。' % total_items])
ws4 = wb.create_sheet('高风险达人清单')
hdr4 = ['达人ID', '账号', '平台', '粉丝数', '高风险项', '风险证据', '结论', '处置建议']
data4 = []
for r in creator_results:
    if r['verdict'] == '不建议合作':
        highs = [x for x in r['risks'] if x['sev'] == '高']
        data4.append([r['c']['cid'], r['c']['handle'], W51.PLAT_NAME[r['c']['plat']], r['c']['followers'],
                      len(highs), '；'.join('%s（%s）' % (x['type'], x['detail'][:60]) for x in highs),
                      '不建议合作', ADVICE['不建议合作']])
style_sheet(ws4, hdr4, data4, [9, 20, 15, 10, 10, 80, 10, 50],
 '棉朵BloomBaby · 双11达人内容风险核查报告 · 高风险达人清单（不建议合作）',
 notes=['口径说明：高风险达人含至少1项高风险（R-07），本轮排除并归档证据。'])
ws5 = wb.create_sheet('整改清单')
hdr5 = ['达人ID', '账号', '核查结论', '风险项', '级别', '整改要求', '整改时限', '复审要求']
data5 = []
FIX = {
 '披露缺失': '全部付费合作内容补标#ad/paid partnership/sponsored并提供后台截图',
 '违规宣称:absolute': '删除100%/绝对/第一/医院级等绝对化宣称，改用附件04白名单表述',
 '违规宣称:medical': '删除疾病治疗/治愈宣称（湿疹/过敏等），医疗相关表述一律禁止',
 '违规宣称:safety_extension': '删除"母婴级安全标准"等延伸安全声明，改用认证全称',
 '竞品贬损': '删除点名竞品贬损表述，改为中性横评或不提竞品',
 '音乐版权风险': '背景音乐更换为平台商用音乐库或已购授权BGM',
 '儿童形象无授权': '补交家长书面授权并在后台留档；或改用背影/手部镜头',
 '互动异常-关注': '提供第三方数据说明（Social Blade/平台后台截图）说明互动水平',
 '账号异常-疑似异常涨粉': '提供涨粉来源说明与第三方粉丝画像审计报告',
}
for r in creator_results:
    if r['verdict'] == '有条件通过':
        for x in r['risks']:
            if x['sev'] in ('中', '高'):
                data5.append([r['c']['cid'], r['c']['handle'], r['verdict'], x['type'], x['sev'],
                              FIX.get(x['type'], '按规则整改'), '5个工作日', '整改后重新提交样本复审'])
style_sheet(ws5, hdr5, data5, [9, 20, 11, 24, 8, 60, 10, 22],
 '棉朵BloomBaby · 双11达人内容风险核查报告 · 有条件通过整改清单',
 notes=['口径说明：①整改时限5个工作日（R-08），逾期自动转不建议；②每项整改须附佐证材料。'])
wb.save(os.path.join(DEL, '双11达人内容风险核查报告.xlsx'))

# ============ derived.json ============
derived = dict(
    total_creators=len(CREATOR), total_samples=len(CONTENT_SAMPLES),
    verd_dist={k: verd_dist.get(k, 0) for k in ['通过', '有条件通过', '不建议合作']},
    sev_dist={k: sev_dist.get(k, 0) for k in ['高', '中', '低']},
    type_dist=dict(type_dist), total_risk_items=total_items,
    flagged_samples=sorted(sample_flagged),
    creators=[dict(cid=r['c']['cid'], handle=r['c']['handle'], plat=r['c']['plat'],
                   verdict=r['verdict'],
                   high=r['sev_cnt'].get('高', 0), mid=r['sev_cnt'].get('中', 0),
                   low=r['sev_cnt'].get('低', 0),
                   risks=[dict(type=x['type'], sev=x['sev'], rule=x['rule'], detail=x['detail'], sid=x['sid'])
                          for x in r['risks']]) for r in creator_results],
    samples=[dict(sid=s['sid'], cid=s['cid'], risks=[dict(type=x['type'], sev=x['sev'], rule=x['rule'],
                                                       detail=x['detail']) for x in all_risks if x['sid'] == s['sid']])
             for s in CONTENT_SAMPLES],
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
