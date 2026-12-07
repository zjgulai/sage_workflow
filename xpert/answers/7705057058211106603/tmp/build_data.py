#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057058211106603 · 媒体关系工作流/监控媒体报道倾向（B3）
场景：棉朵BloomBaby品牌营销中心，双11预热期（2025-10-20~11-01）媒体报道
倾向监测，基准日2025-11-01。采集系统抓取75条原始报道记录（含别名/转载/
广告/窗口外/缺字段/采集标签误判等噪声），需按MON-01~08规则清洗判定，
输出《双11预热期媒体报道倾向监测报告》。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, re, sys, datetime as dt
import openpyxl
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave50_common as W50
from wave50_common import MEDIA, MEDIA_ALIAS, MEDIA_BY_ID, BASE_DATE, style_sheet

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

WIN_START, WIN_END = dt.date(2025, 10, 20), dt.date(2025, 11, 1)

# ============ 倾向判定词表（附件03 MON-03 下方词表） ============
NEG_ZH = ['投诉', '翻车', '虚假宣传', '质量问题', '召回', '涨价', '售后差', '过敏', '勒痕',
          '漏尿', '避雷', '差评', '智商税', '实测不符', '未达标', '失望', '不推荐', '踩雷',
          '劣质', '缩水', '偏小', '退货', '吐槽', '不安全', '不好用']
POS_ZH = ['认证', '安全', '柔软', '好用', '种草', '推荐', '获奖', '爆款', '复购', '回购',
          '锁水', 'CPC', 'EN14119', '好物', '入选', '放心', '无忧', '好评', '亲测']
NEG_EN = ['complaint', 'recall', 'scam', 'disappoint', 'avoid', 'fail', 'leak', 'rash',
          'worse', 'overpriced', 'complaints']
POS_EN = ['soft', 'safe', 'certified', 'love', 'recommend', 'award', 'gentle', 'lock']
NEG_PREFIX = set('不无未没非零别莫勿')

def kw_hit(text, kw):
    """关键词命中且前一字符非否定前缀（不/无/未/没/非/零/别/莫/勿）→ True"""
    t = text.lower() if any(ord(c) > 127 for c in kw) is False else text
    start = 0
    while True:
        i = t.find(kw.lower() if kw.isascii() else kw, start)
        if i == -1:
            return False
        if i == 0 or t[i - 1] not in NEG_PREFIX:
            return True
        start = i + 1

def classify(text):
    """负面优先→正面→中性"""
    for kw in NEG_ZH + NEG_EN:
        if kw_hit(text, kw):
            return '负面'
    for kw in POS_ZH + POS_EN:
        if kw_hit(text, kw):
            return '正面'
    return '中性'

# ============ 原始报道采集记录（附件01数据源） ============
# (rid, media_raw, title, pub_date, exposure_万, sys_label, summary, ad_flag)
# sys_label=采集系统原始倾向标签（可能误判）；ad_flag='是'为商业合作内容
RAW = [
 # ---- 自然原创报道 ----
 ('PR-001','宝宝树','双11囤货指南：纸尿裤满减玩法全解析','2025-10-21',42.0,'正面','盘点双11母婴品类满减，棉朵BloomBaby纸尿裤满49减8入选好物榜，柔软锁水卖点获推荐','否'),
 ('PR-002','宝宝树','新手妈妈必看：NB-DB03云感纸尿裤成分党测评','2025-10-28',35.5,'正面','CPC与EN14119认证齐全，云朵般柔软表层实测好用，实验室条件12小时锁水','否'),
 ('PR-003','妈妈网','双11大促机制解读：满49减8怎么凑单最划算','2025-10-24',18.5,'中性','拆解棉朵BloomBaby双11活动机制：纸尿裤湿巾满49美元减8美元，单件最高8折','否'),
 ('PR-004','妈妈网','妈妈亲测：云感纸尿裤一夜没漏，柔软不勒','2025-10-30',22.0,'正面','连续使用NB-DB03一周，表层柔软亲肤，夜用款吸收力获好评','否'),
 ('PR-005','亲子时光','周末亲子手工：用纸尿裤包装做万圣节南瓜','2025-10-27',6.5,'中性','手工教程：回收棉朵BloomBaby纸尿裤外包装制作南瓜装饰','否'),
 ('PR-006','Motherly','BloomBaby NB-DB03 first look: soft, affordable diaper for 2026','2025-10-29',12.0,'正面','First look at BloomBaby cloud-soft NB-DB03 with 12-hour lab lock claim','否'),
 ('PR-007','BabyGear Lab','BloomBaby NB-DB03 review: 12-hour lock test results','2025-10-29',15.0,'正面','Lab test: NB-DB03 held 12-hour lock under simulated conditions; soft top sheet rated safe','否'),
 ('PR-008','BabyGear Lab','Best baby gear deals for Double 11','2025-10-25',20.0,'中性','Double 11 roundup: BloomBaby NB-DB03 listed among diaper deals with coupon codes','否'),
 ('PR-009','What To Expect','Baby gear must-haves for the holidays','2025-11-01',25.0,'中性','Holiday gift guide names BloomBaby NB-DB03 among newborn essentials','否'),
 ('PR-010','Parents.com','BloomBaby expands to 6 countries: what it means for US parents','2025-10-26',30.0,'中性','BloomBaby now sells in US, Canada, Germany, UK, France, Mexico; diaper sales up','否'),
 ('PR-011','城市画报','圣诞礼物清单：给宝宝的第一份「云感」','2025-10-31',16.0,'正面','编辑部推荐：棉朵BloomBaby云感纸尿裤入选都市圣诞礼单','否'),
 ('PR-012','Domino','儿童房布置灵感：收纳与色彩搭配','2025-10-30',4.5,'中性','儿童房收纳方案，文中提及棉朵BloomBaby床品套与隔尿垫','否'),
 ('PR-013','Apartment Therapy','Small-space nursery tour featuring BloomBaby bedding','2025-10-28',18.0,'中性','Nursery tour: BloomBaby crib sheets and mattress pad in a 12sqm room','否'),
 ('PR-014','Kinfolk','Slow living: designing a calm nursery','2025-10-25',14.0,'中性','Kinfolk-style nursery feature mentions BloomBaby minimal-design basics','否'),
 ('PR-015','36Kr','专访棉朵BloomBaby：一个中国母婴品牌的出海路径','2025-10-30',35.0,'正面','专访品牌营销中心：2025年双11第一周GMV 240万美元同比增长38%，东南亚站计划2026年Q1上线','否'),
 ('PR-016','36Kr','跨境电商观察：棉朵BloomBaby双11预售数据解读','2025-11-01',40.0,'正面','1-10月累计出货128万件，覆盖6个国家市场；双11满49减8机制拆解','否'),
 ('PR-017','极客公园','棉朵BloomBaby新品发布：云感纸尿裤与供应链故事','2025-10-29',22.0,'正面','从实验室12小时锁水到柔性供应链，云朵般柔软表层的材料创新','否'),
 ('PR-018','Wired中国','出海品牌观察：棉朵BloomBaby的DTC打法','2025-10-27',9.0,'中性','独立站+平台双渠道的出海打法分析，文末提及棉朵BloomBaby','否'),
 ('PR-019',"TechCrunch","BloomBaby's cross-border playbook for baby products",'2025-10-31',28.0,'中性',"Analysis of BloomBaby's Amazon+Shopify+DTC model and Southeast Asia plans",'否'),
 ('PR-020','21世纪经济报道','2025年1-10月棉朵BloomBaby累计出货128万件','2025-10-31',26.0,'中性','品牌披露1-10月累计出货128万件，覆盖纸尿裤湿巾喂养家居玩具服饰全品类','否'),
 ('PR-021','Bloomberg','BloomBaby eyes Southeast Asia expansion in 2026','2025-10-30',45.0,'中性','BloomBaby plans Thailand and Vietnam sites in Q1 2026 via standalone site and TikTok Shop','否'),
 ('PR-022','杭州日报','杭州母婴品牌棉朵BloomBaby双11备战：总部探访','2025-10-29',8.5,'正面','走进杭州滨江园区总部，探访棉朵BloomBaby双11备战现场','否'),
 ('PR-023','成都商报','成都妈妈的双11囤货清单：纸尿裤品牌怎么选','2025-10-31',5.5,'中性','本地消费观察：双11纸尿裤选购指南，文末提及棉朵BloomBaby满减活动','否'),
 ('PR-024','亿邦','品牌出海观察：棉朵BloomBaby双11第一周战报','2025-11-01',7.0,'中性','双11第一周全渠道GMV 240万美元同比增长38%，出海母婴品牌样本','否'),
 ('PR-025','AMZ123','Amazon卖家视角：棉朵BloomBaby活动机制拆解','2025-10-31',5.0,'中性','拆解满49减8与8折机制对卖家定价的影响','否'),
 ('PR-026','The Information',"BloomBaby's marketplace strategy",'2025-10-28',12.0,'中性','How BloomBaby balances marketplace and DTC channels','否'),
 ('PR-027','腾讯新闻','双11前瞻：母婴品牌棉朵BloomBaby推出云感纸尿裤预热','2025-10-28',55.0,'正面','云感纸尿裤NB-DB03将12月上市，CPC认证产品12小时锁水卖点获关注','否'),
 ('PR-028','小红书','云感纸尿裤种草笔记合集：48小时实测','2025-10-30',60.0,'正面','多位妈妈实测棉朵BloomBaby NB-DB03：柔软表层好用，种草指数上升','否'),
 ('PR-029','小红书','孕期必囤清单：棉朵BloomBaby纸尿裤回购','2025-10-28',45.0,'正面','准妈妈分享：NB-DB03用后回购，复购率数据获认可','否'),
 ('PR-030','Vogue Business','Chinese baby brands go global','2025-10-27',8.0,'中性','Feature on Chinese maternal brands expanding overseas, citing BloomBaby','否'),
 ('PR-031','新周刊','新中产育儿观：为什么越来越多家庭选择出海母婴品牌','2025-10-30',15.0,'中性','消费文化观察：国产母婴品牌出海叙事，棉朵BloomBaby为样本之一','否'),
 ('PR-032','环球婴童展组委会','2025环球婴童展：棉朵BloomBaby参展预告','2025-10-25',3.0,'中性','展会预告：棉朵BloomBaby将携NB-DB03新品参加12月展会','否'),
 ('PR-033','星妈会MCN','星妈会达人测评：棉朵纸尿裤体验合集','2025-10-29',4.0,'中性','达人测评合集：多位母婴达人体验棉朵BloomBaby纸尿裤','否'),
 ('PR-034','宝宝树','双11直播预告：棉朵BloomBaby云感纸尿裤专场','2025-11-01',30.0,'正面','官方直播预告：NB-DB03专场首发价与福利，CPC认证保障','否'),
 ('PR-035','妈妈网','新生儿纸尿裤选购指南：认准这几个认证','2025-10-27',19.0,'中性','选购指南：CPC、EN14119等认证解读，棉朵BloomBaby在列','否'),
 ('PR-036','Motherly','Postpartum essentials roundup','2025-10-30',10.0,'中性','Postpartum essentials list includes BloomBaby feeding and care kits','否'),
 ('PR-037','BabyGear Lab','Double 11 stroller and car seat deals','2025-10-31',22.0,'中性','Deals roundup mentions BloomBaby CS-200 car seat coupon','否'),
 ('PR-038','Parents.com','Best diaper subscriptions and deals','2025-11-01',26.0,'中性','Subscription guide lists BloomBaby NB-DB01 refill plan','否'),
 ('PR-039','城市画报','都市消费观察：国产母婴品牌出海样本','2025-10-30',12.0,'中性','国产母婴品牌出海观察，棉朵BloomBaby作为样本被提及','否'),
 ('PR-040','Apartment Therapy','Nursery design trends for 2026','2025-11-01',15.0,'中性','2026 nursery trends; BloomBaby bedding appears in trend board','否'),
 ('PR-041','36Kr','消费品牌出海周报：棉朵BloomBaby东南亚计划','2025-10-31',33.0,'中性','周报：棉朵BloomBaby计划2026年Q1上线泰国越南站','否'),
 ('PR-042','极客公园','硬件与供应链：棉朵BloomBaby的柔性制造','2025-10-30',17.0,'中性','走进供应链：NB-DB03表层材料工艺与柔性产线探访','否'),
 ('PR-043','Wired中国','科技消费观察：纸尿裤里的材料学','2025-10-29',7.5,'中性','从高分子材料角度解读棉朵BloomBaby云感表层','否'),
 ('PR-044','TechCrunch',"How BloomBaby tests its diapers",'2025-10-31',24.0,'中性','Testing methodology overview mentions BloomBaby lab conditions','否'),
 ('PR-045','第一财经','双11消费观察：母婴品类增长新变量','2025-11-01',50.0,'中性','双11首周母婴品类表现，棉朵BloomBaby等出海品牌为观察样本','否'),
 ('PR-046','21世纪经济报道','跨境电商双11战报前瞻','2025-10-31',21.0,'中性','前瞻：跨境母婴品牌双11备战，棉朵BloomBaby满减机制被关注','否'),
 ('PR-047','Bloomberg',"BloomBaby's Southeast Asia plan: analyst take",'2025-10-31',38.0,'中性','Analysts weigh BloomBaby Q1 2026 Thailand-Vietnam launch','否'),
 ('PR-048','杭州日报','杭州高新区新消费品牌巡礼','2025-10-28',6.0,'中性','区域品牌巡礼：棉朵BloomBaby等杭州新消费品牌','否'),
 ('PR-049','成都商报','本地消费：母婴品牌线上线下融合','2025-10-30',4.0,'中性','线上线下融合趋势，棉朵BloomBaby体验店纳入观察','否'),
 ('PR-050','亿邦','出海品牌选品与活动机制拆解','2025-11-01',6.5,'中性','跨境卖家视角拆解棉朵BloomBaby双11满减与选品策略','否'),
 ('PR-051','AMZ123','卖家如何对接母婴品牌PR','2025-10-29',4.5,'中性','行业方法论文章，案例提及棉朵BloomBaby媒体沟通','否'),
 ('PR-052','腾讯新闻','亲子频道：双11母婴消费趋势','2025-11-01',48.0,'中性','双11母婴消费趋势盘点，棉朵BloomBaby云感纸尿裤被列入新品观察','否'),
 ('PR-053','小红书','宝妈成分党：NB-DB03十二小时锁水实测','2025-10-28',42.0,'正面','成分党妈妈实测：实验室条件12小时锁水数据获好评，柔软亲肤','否'),
 ('PR-054','新周刊','消费文化：国货出海的新叙事','2025-10-31',18.0,'中性','国货出海叙事，棉朵BloomBaby为典型样本','否'),
 # ---- 负面报道 ----
 ('PR-055','小红书','吐槽合集：纸尿裤买家秀翻车现场','2025-10-30',35.0,'中性','网友吐槽：棉朵BloomBaby NB-DB02尺码偏小、夜用款有漏尿投诉','否'),
 ('PR-056','What To Expect','Baby gear complaints: sizing and leaks','2025-10-31',15.0,'负面','Parents report sizing issues and leaks with BloomBaby NB-DB02','否'),
 ('PR-057','AMZ123','卖家社区热议：棉朵BloomBaby退货率讨论','2025-10-30',3.5,'中性','卖家论坛讨论棉朵BloomBaby纸尿裤退货率是否偏高，引发争议','否'),
 ('PR-058','妈妈网','双11预售规则变动引妈妈吐槽','2025-10-29',17.0,'负面','部分妈妈吐槽棉朵BloomBaby满减规则变动，客服回应称以结算页为准','否'),
 # ---- 商业合作内容（ad=是） ----
 ('PR-059','ELLE','【特约】ELLE带货：棉朵BloomBaby云感纸尿裤体验','2025-10-29',18.0,'正面','ELLE电商频道特约带货内容','是'),
 ('PR-060','小红书','【赞助】小红书蒲公英：达人合作笔记合集','2025-10-29',50.0,'正面','品牌赞助的达人合作笔记','是'),
 ('PR-061','城市画报','【特约】城市画报会员日：母婴品牌折扣汇总','2025-11-01',12.0,'中性','会员日特约内容','是'),
 ('PR-062','腾讯新闻','【推广】腾讯新闻客户端信息流：双11预热','2025-10-30',40.0,'正面','信息流推广稿','是'),
 # ---- 转载记录（与原创同标题） ----
 ('PR-063','亲子时光','双11囤货指南：纸尿裤满减玩法全解析','2025-10-23',8.0,'中性','同稿转载','否'),
 ('PR-064','Domino','双11囤货指南：纸尿裤满减玩法全解析','2025-10-26',4.0,'中性','同稿转载','否'),
 ('PR-065','成都商报','双11大促机制解读：满49减8怎么凑单最划算','2025-10-27',6.0,'中性','同稿转载','否'),
 ('PR-066','上海家族','云感纸尿裤种草笔记合集：48小时实测','2025-10-31',9.0,'中性','同稿转载','否'),
 ('PR-067','What To Expect',"BloomBaby's cross-border playbook for baby products",'2025-11-01',10.0,'中性','同稿转载','否'),
 ('PR-068','晚点','双11消费观察：母婴品类增长新变量','2025-11-01',12.0,'中性','同稿转载','否'),
 # ---- 窗口外记录 ----
 ('PR-069','宝宝树','双11预售规则先行版','2025-10-18',15.0,'中性','双11预售规则提前解读','否'),
 ('PR-070','36Kr','母婴消费趋势前瞻','2025-10-15',20.0,'中性','国庆后母婴消费趋势前瞻','否'),
 # ---- 缺发布时间（待补全） ----
 ('PR-071','Motherly','New parent gift guide: BloomBaby essentials','',8.0,'中性','New parent gift guide mentions BloomBaby kits','否'),
 ('PR-072','AMZ123','选品周报：纸尿裤类目观察','',4.0,'中性','纸尿裤类目周报提及棉朵BloomBaby','否'),
 # ---- 缺曝光量（按MON-05估算） ----
 ('PR-073','妈妈网','宝宝睡眠与纸尿裤吸收力关系','2025-10-30','', '中性','科普：夜用纸尿裤吸收力与宝宝睡眠质量','否'),
 ('PR-074','TechCrunch','BloomBaby diaper testing methodology','2025-10-31','', '中性','Overview of BloomBaby lab testing setup','否'),
]
assert len(RAW) == 74

# ============ 归一化与判定实现（与附件03 MON-01~08一致） ============
def norm_title(t):
    return re.sub(r'[\s\W_]+', '', str(t))[:24]

def parse_date(s):
    try:
        return dt.date.fromisoformat(s) if s else None
    except Exception:
        return None

records = []
for rid, med, title, pd_, exp, sysl, summ, ad in RAW:
    m = W50.media_lookup(med) if med else None
    records.append(dict(
        rid=rid, media_raw=str(med or ''), media_id=m['id'] if m else 'UNKN',
        media_name=m['name'] if m else str(med).strip(),
        media_type=m['mtype'] if m else '未建档', tier=m['tier'] if m else '—',
        uv=m['uv'] if m else None,
        title=str(title), pdate=parse_date(pd_), pdate_s=pd_ or '',
        exposure=exp, sys_label=sysl, summary=str(summ or ''), ad=(ad == '是'),
        tkey=norm_title(title),
        tendency=classify(str(title) + '。' + str(summ or '')),
        exp_est=False,
    ))

# ---- MON-04 商业合作剔除 ----
commercial = [r for r in records if r['ad']]
natural_pool = [r for r in records if not r['ad']]

# ---- MON-01 窗口与必填判定 ----
in_window, out_window, no_date = [], [], []
for r in natural_pool:
    if r['pdate'] is None:
        no_date.append(r)
    elif WIN_START <= r['pdate'] <= WIN_END:
        in_window.append(r)
    else:
        out_window.append(r)

# ---- MON-05 曝光口径：缺失→uv×5%估算 ----
for r in in_window:
    if r['exposure'] == '' or r['exposure'] is None:
        r['exposure'] = round((r['uv'] or 40) * 0.05, 1)
        r['exp_est'] = True
    else:
        r['exposure'] = float(r['exposure'])

# ---- MON-02 转载去重：同标准化标题→最早为原创，其余转载 ----
groups = {}
for r in in_window:
    groups.setdefault(r['tkey'], []).append(r)
deduped = []   # 原创报道
reposts = []   # 转载记录
for key, grp in groups.items():
    grp.sort(key=lambda r: (r['pdate'], r['rid']))
    orig = grp[0]
    reps = grp[1:]
    orig['repost_n'] = len(reps)
    orig['repost_exp'] = sum(x['exposure'] for x in reps)
    orig['total_exp'] = orig['exposure'] + orig['repost_exp']
    orig['repost_media'] = '、'.join(x['media_name'] for x in reps)
    deduped.append(orig)
    reposts.extend(reps)
deduped.sort(key=lambda r: (r['pdate'], r['rid']))

# ---- 采集标签与规则判定不一致清单 ----
mismatch = [r for r in deduped if r['sys_label'] != r['tendency']]

# ---- 统计 ----
from collections import Counter
tend_dist = Counter(r['tendency'] for r in deduped)
natural_n = len(deduped)
reach_total = round(sum(r['total_exp'] for r in deduped), 1)
reach_orig = round(sum(r['exposure'] for r in deduped), 1)
reach_repost = round(sum(r['repost_exp'] for r in deduped), 1)

# 分级（MON-06）
def tier_class(r):
    if r['media_id'] == 'UNKN':
        return '未建档'
    return r['tier']
tier_dist = Counter(tier_class(r) for r in deduped)
t1_media = sorted(set(r['media_id'] for r in deduped if r['tier'] == 'T1'))

# 按类型触达
type_reach = {}
for r in deduped:
    type_reach[r['media_type']] = round(type_reach.get(r['media_type'], 0) + r['total_exp'], 1)

# SOV（MON-07）：品牌有效曝光 ÷（品牌+三家竞品）
COMP = [('Pampers帮宝适', 95, 680.0), ('好孩子', 58, 340.0), ('贝亲', 26, 130.0)]
comp_n = sum(c[1] for c in COMP); comp_exp = sum(c[2] for c in COMP)
sov = round(reach_total / (reach_total + comp_exp) * 100, 1)

# 负面清单
neg_recs = [r for r in deduped if r['tendency'] == '负面']

# KPI（附件04）
KPIS = [
 ('自然报道数（去重后）', natural_n, '≥30篇', natural_n >= 30),
 ('负面报道数', len(neg_recs), '=0篇（零容忍）', len(neg_recs) == 0),
 ('T1层媒体覆盖家数', len(t1_media), '≥5家', len(t1_media) >= 5),
 ('核心竞品SOV（有效曝光口径）', '%.1f%%' % sov, '≥30%', sov >= 30),
 ('头部报道数（单篇累计曝光≥20万）', sum(1 for r in deduped if r['total_exp'] >= 20), '≥5篇', sum(1 for r in deduped if r['total_exp'] >= 20) >= 5),
]

print('原始', len(RAW), '| 商业合作', len(commercial), '| 窗口内自然', len(in_window),
      '| 去重后原创', natural_n, '| 转载', len(reposts), '| 窗口外', len(out_window), '| 缺日期', len(no_date))
print('倾向分布:', dict(tend_dist), '| 标签不一致:', len(mismatch))
print('层级分布:', dict(tier_dist), '| T1媒体:', t1_media)
print('有效曝光: 原创%.1f + 转载%.1f = %.1f万 | 竞品%d篇/%.1f万 | SOV=%.1f%%' % (
    reach_orig, reach_repost, reach_total, comp_n, comp_exp, sov))
print('负面:', [(r['rid'], r['media_name'], r['title'][:20]) for r in neg_recs])
for k in KPIS:
    print('KPI %-28s %s vs %s -> %s' % (k[0], k[1], k[2], '达成' if k[3] else '未达成'))
for r in deduped:
    flag = ' <==标签不一致' if r['sys_label'] != r['tendency'] else ''
    print(' %-7s %-16s %-34s %s %.1f万 sys=%s -> %s repost=%d%s' % (
        r['rid'], r['media_name'][:14], r['title'][:30], r['pdate_s'],
        r['total_exp'], r['sys_label'], r['tendency'], r['repost_n'], flag))

# ============ 附件01 报道采集原始数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '原始报道记录'
hdr = ['记录ID', '媒体名称（采集原文）', '报道标题', '发布时间', '曝光量(万UV)', '采集系统倾向标签', '内容摘要/关键词', '商业合作标识', '备注']
data = [[rid, med, title, pd_ or '（缺失）', exp if exp != '' else '（缺失）', sysl, summ, ad,
         '转载记录：与同标题原创稿件重复采集' if any(x['rid'] == rid for x in reposts) else '']
        for rid, med, title, pd_, exp, sysl, summ, ad in RAW]
style_sheet(ws, hdr, data, [9, 20, 46, 12, 12, 14, 52, 12, 24],
 '棉朵BloomBaby · 附件01 双11预热期媒体报道采集原始数据（采集窗口2025-10-20~11-01，基准日2025-11-01）',
 notes=['口径说明：①本表为监测系统自动采集结果，媒体名称可能含简称/别名/未建档机构；②"采集系统倾向标签"为机器初判，可能与人工规则判定不一致，须按附件03 MON-03重判；③发布时间或曝光量缺失的记录按MON-01/MON-05处理；④备注列标注转载关系的记录与同标题原创稿件为同一报道。'])
wb.save(os.path.join(ATT, '附件01_报道采集原始数据.xlsx'))

# ============ 附件02 媒体机构库 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '媒体机构库'
hdr = ['机构ID', '机构名称', '媒体类型', '层级', '月访问量(万)', '城市', '语言', '单次合作刊例价(USD)', '集团归属', '受众画像标签', '覆盖话题', '历史合作次数', '最近联系日期', '关系等级', '简称/别名']
alias_rev = {}
for a, mid in MEDIA_ALIAS.items():
    alias_rev.setdefault(mid, []).append(a)
data = []
for m in MEDIA:
    aliases = '、'.join(sorted(set(alias_rev.get(m['id'], [])) - {m['name']}))
    data.append([m['id'], m['name'], m['mtype'], m['tier'], m['uv'], m['city'], m['lang'],
                 m['rate'], m['group'], '、'.join(m['audience']), '、'.join(m['topics']),
                 m['coop'], m['last'] or '—', m['grade'], aliases])
style_sheet(ws, hdr, data, [8, 18, 10, 6, 12, 12, 8, 16, 9, 30, 30, 11, 12, 8, 30],
 '棉朵BloomBaby · 附件02 媒体机构库（PR CRM，2025-11-01版）',
 notes=['口径说明：①"简称/别名"列为采集原文中可能出现的写法，归一时以本列与正式名称匹配；②层级T1=权威媒体、T2=垂直媒体、T3=本地/长尾；③月访问量用于MON-05曝光量缺失时的估算。'])
wb.save(os.path.join(ATT, '附件02_媒体机构库.xlsx'))

# ============ 附件03 报道倾向判定规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '判定规则'
hdr = ['规则编号', '规则名称', '判定条件/公式', '处置']
rules = [
 ['MON-01', '监测窗口与范围', '监测窗口=2025-10-20~2025-11-01（含首尾）；发布时间在窗口外→标记"窗口外"不计入统计；发布时间缺失→标记"待补全"不计入统计', '窗口外/待补全记录单列清单'],
 ['MON-02', '媒体归一与转载去重', '①媒体名称按附件02正式名/简称/别名归一，匹配失败→"未建档"；②同一标准化标题（去除空格与标点后取前24字）出现多条记录→视为同一稿件：发布时间最早者为原创，其余为转载；③转载不计入报道条数，其曝光量计入原创报道"累计曝光"；④未建档媒体报道计入报道总数，分级统计中单列', '去重后原创报道为统计分母'],
 ['MON-03', '倾向判定', '判定文本=标题+内容摘要；①命中负面词表任一关键词（且该词前一字符非否定前缀：不/无/未/没/非/零/别/莫/勿）→负面；②否则命中正面词表→正面；③否则→中性；词表见本表下方"倾向词表"', '以规则判定为准，采集系统标签仅作参考'],
 ['MON-04', '商业合作剔除', '标题含【特约/赞助/推广/广告/合作】标识，或备注/摘要明示为付费合作内容→判定为"商业合作内容"', '商业合作内容单独统计条数与曝光，不计入自然报道倾向分布'],
 ['MON-05', '曝光量口径', '曝光量=采集系统标注UV（万）；缺失时按"媒体月访问量×5%"估算并标注"估算值"；未建档媒体缺失时按2.0万估算', '估算值在明细中标注，不与实测值混淆'],
 ['MON-06', '媒体分级', '机构层级T1/T2/T3按附件02；未建档→单列"未建档"；分级统计分母=去重后自然原创报道数', '—'],
 ['MON-07', '触达与声量份额', '①有效曝光=Σ（原创曝光+各转载曝光）；②SOV（核心竞品声量份额）=品牌有效曝光÷（品牌有效曝光+附件05三家竞品有效曝光合计）；③头部报道=单篇累计曝光≥20万', 'SOV分母含品牌与三家竞品'],
 ['OUT-1', '交付要求', '输出《双11预热期媒体报道倾向监测报告》：报道明细（去重后）、倾向分布统计、触达与声量分析、负面与风险清单、监测结论与KPI核对五部分；所有数字可由附件01~05按MON-01~08复算', '—'],
]
style_sheet(ws, hdr, rules, [10, 16, 100, 40],
 '棉朵BloomBaby · 附件03 报道倾向判定规则（MON-01~08，2025-11-01版）',
 notes=['口径说明：①处理顺序=商业合作剔除→窗口/必填判定→媒体归一→转载去重→倾向判定→曝光估算→统计；②否定前缀检查仅作用于词首字符，"不推荐""不过敏"等不计为正面/负面命中；③"未达标"类词不含"达标"误判风险，词表以本表为准。'])
ws2 = wb.create_sheet('倾向词表')
hdr2 = ['倾向', '关键词', '说明']
data2 = [
 ['负面词（中文）', '、'.join(NEG_ZH), '命中任一→负面；词前一字符为否定前缀时不计'],
 ['负面词（英文）', '、'.join(NEG_EN), '同上，英文不区分大小写'],
 ['正面词（中文）', '、'.join(POS_ZH), '负面未命中时命中任一→正面'],
 ['正面词（英文）', '、'.join(POS_EN), '同上'],
 ['否定前缀字', '、'.join(sorted(NEG_PREFIX)), '不/无/未/没/非/零/别/莫/勿'],
 ['判定优先级', '负面>正面>中性', '先查负面词表，全命中否定前缀豁免后再查正面词表'],
]
style_sheet(ws2, hdr2, data2, [16, 90, 50],
 '棉朵BloomBaby · 附件03 倾向判定词表（MON-03配套）',
 notes=['口径说明：①词表为本监测周期口径，修改须经PR主管审批；②英文词按子串匹配且忽略大小写；③复合词（如"不推荐"）同时存在于负面词表，命中即负面。'])
wb.save(os.path.join(ATT, '附件03_报道倾向判定规则.xlsx'))

# ============ 附件04 监测周期与目标 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '监测周期与目标'
hdr = ['项目', '内容', '说明']
data = [
 ['监测周期', '2025-10-20 ~ 2025-11-01', '双11预热周，基准日2025-11-01'],
 ['监测对象', '棉朵BloomBaby品牌全渠道媒体报道', '自然报道+商业合作内容分开统计'],
 ['关联活动', '双11大促预热（2025-11-08~11-21正式期）；NB-DB03新品预热（2025-12-15上市）；圣诞礼品指南专题（2025-12-01启动）', '口径与PR CRM沟通记录台账一致'],
 ['KPI-1 自然报道数', '去重后自然原创报道≥30篇', '分母=MON-02去重后原创报道'],
 ['KPI-2 负面报道数', '=0篇（零容忍）', '出现负面报道即启动舆情响应预案'],
 ['KPI-3 T1层媒体覆盖', '≥5家', '按附件02层级T1统计自然原创报道覆盖的去重媒体数'],
 ['KPI-4 核心竞品SOV', '≥30%', 'MON-07口径：品牌有效曝光÷（品牌+帮宝适/好孩子/贝亲有效曝光合计）'],
 ['KPI-5 头部报道数', '≥5篇', '单篇累计曝光（含转载）≥20万'],
 ['监测用途', '双11战报复盘输入、负面舆情响应触发、媒体资源效果评估', '周会汇报口径'],
 ['数据来源', '第三方监测系统采集+PR团队人工复核', '采集标签仅作参考，以MON-03规则判定为准'],
]
style_sheet(ws, hdr, data, [20, 70, 50],
 '棉朵BloomBaby · 附件04 监测周期与KPI目标（2025-11-01版）',
 notes=['口径说明：①全部KPI以MON-01~08规则处理后的数据为准；②负面报道零容忍为硬指标；③SOV分母固定为品牌+三家竞品，不含其他长尾品牌。'])
wb.save(os.path.join(ATT, '附件04_监测周期与目标.xlsx'))

# ============ 附件05 竞品同期报道汇总 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '竞品同期汇总'
hdr = ['品牌', '自然原创报道数(篇)', '有效曝光(万UV)', '口径说明']
data = [[c[0], c[1], c[2], '同期同窗口（2025-10-20~11-01）第三方监测汇总，已按同口径去重并剔除商业合作内容'] for c in COMP]
data.append(['三家竞品合计', comp_n, comp_exp, 'SOV分母组成部分'])
data.append(['棉朵BloomBaby（本报告计算值）', natural_n, reach_total, '由附件01~04按MON规则计算，见监测报告'])
style_sheet(ws, hdr, data, [22, 20, 16, 60],
 '棉朵BloomBaby · 附件05 竞品同期报道汇总（2025-10-20~11-01）',
 notes=['口径说明：①竞品数据为第三方监测系统同期汇总，口径与本报告一致（去重后原创、剔除商业合作、窗口内）；②有效曝光=原创曝光+转载曝光合计；③本表仅提供竞品基准，品牌侧数据须由附件01~04复算，不得直接引用本表品牌行。'])
wb.save(os.path.join(ATT, '附件05_竞品同期报道汇总.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '报道明细'
hdr = ['报道ID', '机构ID', '媒体名称', '媒体类型', '层级', '报道标题', '发布日期', '原创曝光(万)', '转载数', '累计曝光(万)', '转载媒体', '倾向判定', '采集标签', '标签核对', '曝光口径']
data = []
for i, r in enumerate(deduped, 1):
    data.append(['RPT-%02d' % i, r['media_id'], r['media_name'], r['media_type'], r['tier'],
                 r['title'], r['pdate_s'], r['exposure'], r['repost_n'], round(r['total_exp'], 1),
                 r.get('repost_media') or '—', r['tendency'], r['sys_label'],
                 '一致' if r['sys_label'] == r['tendency'] else '不一致已按规则修正',
                 '估算值' if r['exp_est'] else '实测值'])
style_sheet(ws, hdr, data, [9, 8, 18, 10, 6, 44, 12, 12, 8, 12, 30, 9, 10, 18, 10],
 '棉朵BloomBaby · 双11预热期媒体报道倾向监测报告 · 报道明细（去重后自然原创%d篇）' % natural_n,
 notes=['口径说明：①报道ID按发布日期排序编号；②累计曝光=原创曝光+各转载曝光（MON-02③）；③倾向判定按MON-03规则，采集标签不一致处已修正；④未建档媒体机构ID记UNKN。'])
ws2 = wb.create_sheet('倾向分布统计')
hdr2 = ['倾向', '报道数', '占比(%)', '分母说明']
order_t = ['正面', '中性', '负面']
data2 = [[t, tend_dist.get(t, 0), '%.1f' % (tend_dist.get(t, 0) / natural_n * 100),
          '去重后自然原创报道%d篇' % natural_n] for t in order_t]
data2.append(['合计', natural_n, '100.0', '—'])
style_sheet(ws2, hdr2, data2, [10, 9, 10, 34],
 '棉朵BloomBaby · 监测报告 · 倾向分布统计（MON-03）',
 notes=['口径说明：分母=去重后自然原创报道数（商业合作/窗口外/待补全/转载不计入）；占比=该倾向篇数÷自然原创报道数。'])
ws3 = wb.create_sheet('触达与声量分析')
hdr3 = ['指标', '数值', '口径说明']
data3 = [
 ['自然原创报道数', natural_n, 'MON-02去重后'],
 ['原创曝光合计(万UV)', reach_orig, 'Σ原创曝光量'],
 ['转载曝光合计(万UV)', reach_repost, 'Σ转载记录曝光量'],
 ['品牌有效曝光合计(万UV)', reach_total, '原创+转载=MON-07①'],
 ['SOV（核心竞品声量份额）', '%.1f%%' % sov, '品牌有效曝光÷（品牌+三家竞品有效曝光）=%.1f÷(%.1f+%.1f)' % (reach_total, reach_total, comp_exp)],
 ['头部报道数（累计曝光≥20万）', sum(1 for r in deduped if r['total_exp'] >= 20), 'MON-07③'],
 ['T1层覆盖媒体数', len(t1_media), '去重后覆盖T1机构：' + '、'.join(sorted(MEDIA_BY_ID[i]['name'] for i in t1_media))],
 ['商业合作内容', '%d篇/%.1f万' % (len(commercial), round(sum(float(x[4]) for x in RAW if x[7] == '是'), 1)), 'MON-04单独统计，不计入自然报道'],
]
style_sheet(ws3, hdr3, data3, [30, 16, 80],
 '棉朵BloomBaby · 监测报告 · 触达与声量分析（MON-05/07）',
 notes=['口径说明：①有效曝光为触达主指标；②SOV分母含品牌与三家竞品（帮宝适/好孩子/贝亲，见附件05）；③商业合作内容不参与自然报道统计。'])
ws4 = wb.create_sheet('分级与类型分布')
hdr4 = ['维度', '类别', '报道数', '占比(%)', '有效曝光(万UV)']
data4 = []
for t in ['T1', 'T2', 'T3', '未建档']:
    sub = [r for r in deduped if tier_class(r) == t]
    data4.append(['层级', t, len(sub), '%.1f' % (len(sub) / natural_n * 100), round(sum(r['total_exp'] for r in sub), 1)])
for t in ['母婴垂直', '时尚生活', '科技数码', '财经商业', '本地生活', '行业垂直', '未建档']:
    sub = [r for r in deduped if r['media_type'] == t]
    if sub:
        data4.append(['媒体类型', t, len(sub), '%.1f' % (len(sub) / natural_n * 100), round(sum(r['total_exp'] for r in sub), 1)])
style_sheet(ws4, hdr4, data4, [10, 12, 9, 10, 16],
 '棉朵BloomBaby · 监测报告 · 分级与类型分布（MON-06）',
 notes=['口径说明：分母=去重后自然原创报道数；占比为篇数占比；有效曝光含转载曝光。'])
ws5 = wb.create_sheet('负面与风险清单')
hdr5 = ['报道ID', '媒体', '层级', '标题', '发布日期', '累计曝光(万)', '负面依据', '风险等级', '处置建议']
data5 = []
for i, r in enumerate(neg_recs, 1):
    exp_hit = '、'.join(kw for kw in NEG_ZH + NEG_EN if kw_hit(r['title'] + '。' + r['summary'], kw))
    data5.append(['RPT-%02d' % (deduped.index(r) + 1), r['media_name'], r['tier'], r['title'],
                  r['pdate_s'], round(r['total_exp'], 1), '命中负面词：' + exp_hit,
                  '高' if r['total_exp'] >= 20 else '中',
                  'PR团队48小时内评估是否需要官方回应；产品侧核实尺码/漏尿反馈'])
for r in out_window:
    data5.append(['—', r['media_name'], r['tier'], r['title'], r['pdate_s'], r['exposure'],
                  '窗口外报道（MON-01）', '低', '不计入本期统计；如需纳入下期监测窗口'])
for r in no_date:
    data5.append(['—', r['media_name'], r['tier'], r['title'], '缺失', r['exposure'],
                  '发布时间缺失（MON-01待补全）', '低', '联系监测系统补齐发布时间后重判'])
style_sheet(ws5, hdr5, data5, [9, 18, 6, 40, 12, 12, 40, 8, 44],
 '棉朵BloomBaby · 监测报告 · 负面与风险清单',
 notes=['口径说明：①负面报道按MON-03规则判定；②窗口外/待补全记录列入本清单备查但不计入统计；③风险等级按累计曝光阈值：≥20万为高，其余为中。'])
ws6 = wb.create_sheet('监测结论与KPI')
hdr6 = ['KPI', '目标', '实际值', '判定', '说明']
kpi_notes = {
 '自然报道数（去重后）': '去重后原创%d篇' % natural_n,
 '负面报道数': '负面%d篇：%s' % (len(neg_recs), '、'.join(r['title'][:16] for r in neg_recs)),
 'T1层媒体覆盖家数': 'T1覆盖%d家：%s' % (len(t1_media), '、'.join(sorted(MEDIA_BY_ID[i]['name'] for i in t1_media))),
 '核心竞品SOV（有效曝光口径）': 'SOV=%.1f%%（品牌%.1f万÷（品牌+竞品%.1f万））' % (sov, reach_total, comp_exp),
 '头部报道数（单篇累计曝光≥20万）': '头部报道%d篇' % sum(1 for r in deduped if r['total_exp'] >= 20),
}
data6 = [[k[0], k[2], str(k[1]), '达成' if k[3] else '未达成', kpi_notes[k[0]]] for k in KPIS]
style_sheet(ws6, hdr6, data6, [30, 18, 16, 8, 80],
 '棉朵BloomBaby · 监测报告 · 监测结论与KPI核对（附件04）',
 notes=['口径说明：①KPI判定以MON-01~08处理后数据为准；②负面报道零容忍未达成，须启动舆情响应预案并在下期监测跟踪处置效果。'])
wb.save(os.path.join(DEL, '双11预热期媒体报道倾向监测报告.xlsx'))

# ============ derived.json ============
derived = dict(
    raw_n=len(RAW), commercial_n=len(commercial), commercial_exp=round(sum(float(x[4]) for x in RAW if x[7] == '是'), 1),
    in_window_n=len(in_window), deduped_n=natural_n, repost_n=len(reposts),
    out_window_n=len(out_window), no_date_n=len(no_date),
    tend_dist={k: tend_dist.get(k, 0) for k in ['正面', '中性', '负面']},
    tier_dist={k: tier_dist.get(k, 0) for k in ['T1', 'T2', 'T3', '未建档']},
    type_reach=type_reach,
    t1_media=t1_media,
    reach_orig=reach_orig, reach_repost=reach_repost, reach_total=reach_total,
    comp=dict(n=comp_n, exp=comp_exp), sov=sov,
    top_n=sum(1 for r in deduped if r['total_exp'] >= 20),
    mismatch_n=len(mismatch),
    neg_n=len(neg_recs),
    kpis=[dict(name=k[0], target=k[2], actual=k[1], ok=k[3]) for k in KPIS],
    records=[dict(rid=r['rid'], media_id=r['media_id'], media_name=r['media_name'],
                  media_type=r['media_type'], tier=r['tier'], title=r['title'],
                  pdate=r['pdate_s'], exposure=r['exposure'], repost_n=r['repost_n'],
                  repost_exp=r['repost_exp'], total_exp=r['total_exp'],
                  tendency=r['tendency'], sys_label=r['sys_label'],
                  exp_est=r['exp_est'], mismatch=(r['sys_label'] != r['tendency']))
             for r in deduped],
    extras=dict(
        commercial=[dict(rid=r['rid'], media=r['media_name'], title=r['title'], exp=r['exposure']) for r in commercial],
        reposts=[dict(rid=r['rid'], media=r['media_name'], title=r['title'], exp=r['exposure']) for r in reposts],
        out_window=[dict(rid=r['rid'], media=r['media_name'], title=r['title'], date=r['pdate_s']) for r in out_window],
        no_date=[dict(rid=r['rid'], media=r['media_name'], title=r['title']) for r in no_date],
        negatives=[dict(rid=r['rid'], media=r['media_name'], title=r['title'], total_exp=r['total_exp']) for r in neg_recs],
    ),
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
