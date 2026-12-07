#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705055780706012991 · 达人筛选与合作工作流/核验达人历史表现
场景：2025-11-01 双11启动日，品牌营销中心为黑五档期达人合作做准入核验。
16名候选达人（TikTok Shop US 12 + Instagram US 4）提交合作申请并自报历史数据；
用历史合作台账+平台归因核验数据按 DV-01~08 规则核验，输出准入结论与分级。
生成 attachments(5份xlsx) + deliverables + tmp/derived.json，golden 数字全部由本脚本计算。
"""
import json, os, sys, random
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave52_common as W

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

style_sheet = W.style_sheet
r2 = W.r2
ASOF = W.ASOF
H6S, H6E = W.H6_START, W.H6_END

rng = random.Random(20251152)

# ============ 附件01 达人合作申请池 ============
# kid, 平台, handle, 类目, 粉丝(万), 自报近6月GMV, 自报互动率%, 报价USD/条, 申请形式, 申请档期, 状态, 邮箱, 类目相关度
CREATORS = [
 ['KOL-T01','TikTok Shop US','@mia.babydiary','母婴好物',42.6,70700,4.8,1800,'短视频+直播','黑五档期2025-11-28~12-02','已提交','biz@miababydiary.example','高'],
 ['KOL-T02','TikTok Shop US','@tinyexplorer','育儿干货',18.3,38200,5.2,950,'短视频','黑五档期2025-11-28~12-02','已提交','collab@tinyexplorer.example','高'],
 ['KOL-T03','TikTok Shop US','@mumlife_us','母婴好物',35.1,83500,6.1,2000,'短视频+直播','黑五档期2025-11-28~12-02','已提交','hello@mumlifeus.example','高'],
 ['KOL-T04','TikTok Shop US','@bottleandsip','喂养用品',9.8,14200,3.9,550,'图文+短视频','黑五档期2025-11-28~12-02','已提交','sip@bottleandsip.example','中'],
 ['KOL-T05','TikTok Shop US','@sleepy.sloth.mom','家居睡眠',22.7,20100,4.4,700,'直播','黑五档期2025-11-28~12-02','已提交','mom@sleepysloth.example','中'],
 ['KOL-T06','TikTok Shop US','@playmatkids','玩具测评',15.4,34300,5.6,1200,'短视频+直播','黑五档期2025-11-28~12-02','已提交','play@playmatkids.example','高'],
 ['KOL-T07','TikTok Shop US','@organicbabyhaul','母婴好物',6.2,17300,3.6,650,'短视频','黑五档期2025-11-28~12-02','已提交','haul@organicbaby.example','高'],
 ['KOL-T08','TikTok Shop US','@newmom.newme','母婴vlog',3.1,5600,4.1,500,'短视频','黑五档期2025-11-28~12-02','已提交','newmom@newme.example','中'],
 ['KOL-T09','TikTok Shop US','@xmasbakingmom','节日家居',11.5,10000,3.4,420,'图文','黑五档期2025-11-28~12-02','已提交','bake@xmasmom.example','中'],
 ['KOL-T10','TikTok Shop US','@carseat.compare','安全座椅测评',27.9,87700,5.9,2100,'短视频+直播','黑五档期2025-11-28~12-02','已提交','compare@carseat.example','高'],
 ['KOL-T11','TikTok Shop US','@minibloomtk','母婴好物',48.3,88900,7.8,2100,'短视频+直播','黑五档期2025-11-28~12-02','已提交','team@minibloomtk.example','高'],
 ['KOL-T12','TikTok Shop US','@drizzleanddream','家居生活',8.9,13400,3.8,520,'图文+短视频','黑五档期2025-11-28~12-02','已提交','dream@drizzle.example','中'],
 ['KOL-I01','Instagram US','@emma.nursery','母婴生活',61.2,40300,4.6,1400,'图文+Reels','黑五档期2025-11-28~12-02','已提交','emma@emmanursery.example','高'],
 ['KOL-I02','Instagram US','@littlesteps_ig','育儿日常',24.5,21000,4.1,750,'图文+Reels','黑五档期2025-11-28~12-02','已提交','steps@littlesteps.example','中'],
 ['KOL-I03','Instagram US','@freshmom.fit','健身+母婴',13.8,18900,4.2,900,'Reels','黑五档期2025-11-28~12-02','已提交','fit@freshmom.example','中'],
 ['KOL-I04','Instagram US','@budgetbubs','好物分享',7.4,12400,2.1,480,'图文','黑五档期2025-11-28~12-02','已提交','bubs@budgetbubs.example','中'],
 ['KOL-T13','TikTok Shop US','@miniwander','家居好物',10.2,8100,3.5,580,'图文+短视频','黑五档期2025-11-28~12-02','已提交','wander@miniwander.example','中'],
]
KID = {c[0]: c for c in CREATORS}

# ============ 附件02 历史合作台账 ============
# cid, kid, 平台, 形式, 起, 止, SKUs, 实付佣金, 自报GMV, 归因方式, 状态, 备注
COLLABS = [
 ['COL-2025-0001','KOL-T01','TikTok Shop US','短视频','2025-04-10','2025-04-25','BF-150;SC-250',800,12000,'平台归因','已完成',''],
 ['COL-2025-0002','KOL-T01','TikTok Shop US','短视频+直播','2025-06-15','2025-06-30','NB-DB01;FW-80;BS-300',2400,28500,'平台归因','已完成',''],
 ['COL-2025-0003','KOL-T01','TikTok Shop US','短视频','2025-08-01','2025-08-16','CM-50;MP-60;BS-4P',1600,19800,'平台归因','已完成',''],
 ['COL-2025-0004','KOL-T01','TikTok Shop US','图文+短视频','2025-09-20','2025-10-05','TK-100;SW-60;TP-02',1800,22400,'平台归因','已完成',''],
 ['COL-2025-0005','KOL-T02','TikTok Shop US','短视频','2025-05-10','2025-05-25','BF-250;PT-03',700,9600,'平台归因','已完成',''],
 ['COL-2025-0006','KOL-T02','TikTok Shop US','直播','2025-07-08','2025-07-20','NB-Pull;FW-80',1100,15200,'平台归因','已完成',''],
 ['COL-2025-0007','KOL-T02','TikTok Shop US','短视频','2025-09-05','2025-09-18','BS-300;CM-50;MP-60',950,13400,'平台归因','已完成',''],
 ['COL-2025-0008','KOL-T03','TikTok Shop US','短视频','2025-05-20','2025-06-02','BB-1000;CS-200',2000,45000,'平台归因','已完成',''],
 ['COL-2025-0009','KOL-T03','TikTok Shop US','短视频+直播','2025-08-10','2025-08-24','BB-1100;MB-300;CM-90',1800,38500,'平台归因','已完成',''],
 ['COL-2025-0010','KOL-T04','TikTok Shop US','图文','2025-06-01','2025-06-15','BF-150;SC-250;PT-03',500,6800,'平台归因','已完成',''],
 ['COL-2025-0011','KOL-T04','TikTok Shop US','短视频','2025-09-12','2025-09-25','BF-250;FM-02',550,7400,'平台归因','已完成',''],
 ['COL-2025-0012','KOL-T05','TikTok Shop US','直播','2025-05-05','2025-05-20','CM-90;MP-60;BS-4P',900,11200,'平台归因','已完成',''],
 ['COL-2025-0013','KOL-T05','TikTok Shop US','短视频','2025-07-15','2025-07-28','SW-01;CM-Winter',700,8900,'平台归因','违约终止','达人未按约定档期履约，合同终止；平台归因数据仅覆盖已发布内容'],
 ['COL-2025-0014','KOL-T06','TikTok Shop US','直播','2025-06-20','2025-07-03','TK-100;TK-Xmas;SW-60',1300,17800,'平台归因','已完成',''],
 ['COL-2025-0015','KOL-T06','TikTok Shop US','短视频','2025-09-18','2025-10-01','TK-100;BB-Rain',1200,16500,'平台归因','已完成',''],
 ['COL-2025-0016','KOL-T07','TikTok Shop US','短视频','2025-05-25','2025-06-08','FW-80;NB-DB02;BS-300',600,8200,'品牌优惠码','已完成','平台归因后台未覆盖该场次，按优惠码BB2025T07核验'],
 ['COL-2025-0017','KOL-T07','TikTok Shop US','图文','2025-08-15','2025-08-29','CM-50;MP-60',650,9100,'平台归因','已完成',''],
 ['COL-2025-0018','KOL-T09','TikTok Shop US','短视频','2025-06-10','2025-06-24','TK-Xmas;BB-Rain',450,5200,'平台归因','已完成',''],
 ['COL-2025-0019','KOL-T09','TikTok Shop US','短视频','2025-09-25','2025-10-08','CM-Winter;SW-01',420,4800,'平台归因','已完成',''],
 ['COL-2025-0020','KOL-T10','TikTok Shop US','短视频','2025-04-15','2025-04-30','CS-200;MB-300',1800,26000,'平台归因','已完成',''],
 ['COL-2025-0021','KOL-T10','TikTok Shop US','直播','2025-06-25','2025-07-10','CS-200;BB-1000',2600,34200,'平台归因','已完成',''],
 ['COL-2025-0022','KOL-T10','TikTok Shop US','短视频','2025-08-20','2025-09-03','CS-200;HT-01;NP-01',2100,28900,'平台归因','已完成',''],
 ['COL-2025-0023','KOL-T10','TikTok Shop US','图文','2025-10-06','2025-10-19','CS-200;MB-300;BB-Rain',1900,24600,'平台归因','已完成',''],
 ['COL-2025-0024','KOL-T11','TikTok Shop US','短视频','2025-05-15','2025-05-29','BB-1000;CM-90',2200,31500,'平台归因','已完成',''],
 ['COL-2025-0025','KOL-T11','TikTok Shop US','短视频','2025-08-05','2025-08-18','BB-1100;CS-200',2100,29800,'平台归因','已完成',''],
 ['COL-2025-0026','KOL-T11','TikTok Shop US','短视频','2025-09-28','2025-10-11','BB-1000;MB-300;CM-90',2000,27600,'平台归因','已完成',''],
 ['COL-2025-0027','KOL-T12','TikTok Shop US','图文','2025-06-28','2025-07-11','MP-60;BS-4P;CM-50',480,6300,'平台归因','已完成',''],
 ['COL-2025-0028','KOL-T12','TikTok Shop US','短视频','2025-09-08','2025-09-21','MP-60;BS-300;CM-50',520,7100,'平台归因','已完成',''],
 ['COL-2025-0029','KOL-I01','Instagram US','图文+Reels','2025-05-18','2025-06-01','BS-4P;CM-90;MP-60',1500,21400,'Instagram购物标签','已完成',''],
 ['COL-2025-0030','KOL-I01','Instagram US','图文','2025-08-22','2025-09-04','BS-4P;CM-90',1300,18900,'Instagram购物标签','已完成',''],
 ['COL-2025-0031','KOL-I02','Instagram US','Reels','2025-06-05','2025-06-19','BF-150;SC-250;PT-03',800,11200,'Instagram购物标签','已完成',''],
 ['COL-2025-0032','KOL-I02','Instagram US','图文','2025-09-15','2025-09-28','BF-250;SC-250',720,9800,'Instagram购物标签','已完成',''],
 ['COL-2025-0033','KOL-T13','TikTok Shop US','图文','2025-06-15','2025-06-28','MP-60;BS-4P',480,3900,'平台归因','已完成',''],
 ['COL-2025-0034','KOL-T13','TikTok Shop US','短视频','2025-09-20','2025-10-02','BS-300;CM-50',520,4200,'平台归因','已完成',''],
]
CID = {c[0]: c for c in COLLABS}

# ============ 附件03 平台归因核验数据 ============
# cid, 核验来源, 归因GMV, 归因订单数, 退款金额, 点赞, 评论, 分享, 数据覆盖率%, 核验数据截至, 备注
# verified_gmv 为核验口径：归因GMV−退款金额（DV-01）
VERIFY = {
 'COL-2025-0001': ['TikTok Shop联盟后台',10800,240,320,8200,640,410,100,'2025-10-31','窗口期外合作，仅作历史参考'],
 'COL-2025-0002': ['TikTok Shop联盟后台',27100,610,960,9100,720,460,100,'2025-10-31',''],
 'COL-2025-0003': ['TikTok Shop联盟后台',19080,428,630,7800,610,390,100,'2025-10-31',''],
 'COL-2025-0004': ['TikTok Shop联盟后台',21450,482,550,8600,680,430,100,'2025-10-31',''],
 'COL-2025-0005': ['TikTok Shop联盟后台',9150,205,250,4200,350,220,100,'2025-10-31',''],
 'COL-2025-0006': ['TikTok Shop联盟后台',14550,328,650,5100,420,270,100,'2025-10-31',''],
 'COL-2025-0007': ['TikTok Shop联盟后台',12990,292,440,4600,380,240,100,'2025-10-31',''],
 'COL-2025-0008': ['TikTok Shop联盟后台',27400,615,1250,8800,690,440,100,'2025-10-31','达人自报45000与归因差异大'],
 'COL-2025-0009': ['TikTok Shop联盟后台',23500,528,1300,7900,620,400,100,'2025-10-31','达人自报38500与归因差异大'],
 'COL-2025-0010': ['TikTok Shop联盟后台',6350,142,200,2800,230,150,100,'2025-10-31',''],
 'COL-2025-0011': ['TikTok Shop联盟后台',6980,156,180,3100,260,170,100,'2025-10-31',''],
 'COL-2025-0012': ['TikTok Shop联盟后台',10550,236,650,5400,450,280,100,'2025-10-31',''],
 'COL-2025-0013': ['TikTok Shop联盟后台',8400,188,620,4700,390,250,68,'2025-10-31','达人违约终止，仅已发布内容可归因，数据覆盖率68%'],
 'COL-2025-0014': ['TikTok Shop联盟后台',17100,384,600,4600,380,240,100,'2025-10-31',''],
 'COL-2025-0015': ['TikTok Shop联盟后台',15650,351,450,4300,350,220,100,'2025-10-31',''],
 'COL-2025-0016': ['品牌优惠码订单',7520,168,70,2100,180,120,96,'2025-10-31','平台归因未覆盖，按优惠码BB2025T07核验'],
 'COL-2025-0017': ['TikTok Shop联盟后台',8690,195,240,2400,200,130,100,'2025-10-31',''],
 'COL-2025-0018': ['TikTok Shop联盟后台',4820,108,70,2900,240,160,100,'2025-10-31',''],
 'COL-2025-0019': ['—','—','—','—','—','—','—',0,'2025-10-31','平台归因与优惠码订单均无记录，待补数据'],
 'COL-2025-0020': ['TikTok Shop联盟后台',24700,553,600,8400,660,420,100,'2025-10-31','窗口期外合作，仅作历史参考'],
 'COL-2025-0021': ['TikTok Shop联盟后台',32500,729,700,9800,780,500,100,'2025-10-31',''],
 'COL-2025-0022': ['TikTok Shop联盟后台',27350,613,550,8900,700,450,100,'2025-10-31',''],
 'COL-2025-0023': ['TikTok Shop联盟后台',23560,528,460,8300,650,410,100,'2025-10-31',''],
 'COL-2025-0024': ['TikTok Shop联盟后台',29350,658,1150,28500,88,310,100,'2025-10-31','互动数据异常：点赞高评论极低'],
 'COL-2025-0025': ['TikTok Shop联盟后台',27600,619,1100,26900,76,295,100,'2025-10-31','互动数据异常：点赞高评论极低'],
 'COL-2025-0026': ['TikTok Shop联盟后台',25500,572,1200,25100,82,280,100,'2025-10-31','互动数据异常：点赞高评论极低'],
 'COL-2025-0027': ['TikTok Shop联盟后台',5980,134,180,2400,200,130,100,'2025-10-31',''],
 'COL-2025-0028': ['TikTok Shop联盟后台',9200,205,2500,2700,220,150,100,'2025-10-31','退款率偏高：退款2500/归因9200=27.2%'],
 'COL-2025-0029': ['Instagram购物标签订单',20600,462,800,0,0,0,100,'2025-10-31','IG不提供点赞评论数据，仅订单归因'],
 'COL-2025-0030': ['Instagram购物标签订单',18200,408,600,0,0,0,100,'2025-10-31',''],
 'COL-2025-0031': ['Instagram购物标签订单',10600,238,400,0,0,0,100,'2025-10-31',''],
 'COL-2025-0032': ['Instagram购物标签订单',9350,210,300,0,0,0,100,'2025-10-31',''],
 'COL-2025-0033': ['TikTok Shop联盟后台',3800,85,120,2300,190,120,100,'2025-10-31',''],
 'COL-2025-0034': ['TikTok Shop联盟后台',4500,101,400,2600,210,140,100,'2025-10-31',''],
}

def verified_gmv(cid):
    """DV-01核验GMV = 归因GMV(v[1]) − 退款金额(v[3])；无来源→0（待补数据）。"""
    v = VERIFY[cid]
    if v[0] == '—':
        return 0.0
    return r2(float(v[1]) - float(v[3]))

# ============ 逐合作核验底表 ============
ROWS = []
for c in COLLABS:
    cid, kid = c[0], c[1]
    v = VERIFY[cid]
    vg = verified_gmv(cid)
    claimed = c[8]
    inwin = H6S <= c[4] <= H6E or H6S <= c[5] <= H6E   # 合作周期与近6月窗口有交集
    # 更严格：以合作结束日判断是否落在窗口内（本数据所有合作周期均在月内，不会跨窗）
    inwin = H6S <= c[5] <= H6E
    dev = abs(claimed - vg) / claimed * 100 if claimed > 0 and vg > 0 else None
    dev_band = '—' if dev is None else ('一致' if dev <= 15 else ('偏差复核' if dev <= 30 else '数据不实'))
    pending = v[0] == '—'
    ROWS.append(dict(cid=cid, kid=kid, collab=c, verify=v, verified=vg, inwin=inwin,
                     dev=dev, dev_band=dev_band, pending=pending))

# ============ 达人级汇总 ============
CREATORS_SUM = []
for c in CREATORS:
    kid = c[0]
    rows = [r for r in ROWS if r['kid'] == kid]
    in6 = [r for r in rows if r['inwin']]
    # 平台互动量（近6月；仅统计有互动数据的合作；IG/待补数据无赞评享→不适用）
    def _num(v):
        try: return float(v)
        except (TypeError, ValueError): return 0.0
    eng_rows = [r for r in in6 if _num(r['verify'][4]) + _num(r['verify'][5]) + _num(r['verify'][6]) > 0]
    likes = sum(_num(r['verify'][4]) for r in eng_rows); cmts = sum(_num(r['verify'][5]) for r in eng_rows); shr = sum(_num(r['verify'][6]) for r in eng_rows)
    fans_w = c[4] * 10000
    # DV-08：互动率=有互动数据合作的（赞+评+享）合计÷该类合作数÷粉丝数×100%（平均每次合作口径）
    eng_rate = (likes + cmts + shr) / len(eng_rows) / fans_w * 100 if fans_w > 0 and eng_rows else None
    cmt_like = cmts / likes * 100 if likes > 0 else 0.0
    verified6 = sum(r['verified'] for r in in6)
    claimed6 = sum(r['collab'][8] for r in in6)
    # 加权偏差：分子=Σ|自报−核验|，分母=Σ自报（仅统计有核验值的合作）
    num = sum(abs(r['collab'][8] - r['verified']) for r in in6 if not r['pending'])
    den = sum(r['collab'][8] for r in in6 if not r['pending'])
    wdev = num / den * 100 if den > 0 else 0.0
    breach = any(r['collab'][10] == '违约终止' for r in in6)
    data_bad = any(r['dev_band'] == '数据不实' for r in in6)
    has_pending = any(r['pending'] for r in in6)
    # DV-08 风险标记
    flags = []
    if eng_rate is not None and eng_rate > 5 and cmt_like < 0.5 and likes > 0:
        flags.append('疑似刷量')
    if any(_num(r['verify'][3]) / _num(r['verify'][1]) > 0.25 for r in in6 if _num(r['verify'][1]) > 0):
        flags.append('履约风险')
    if data_bad:
        flags.append('数据不实')
    if breach:
        flags.append('违约终止')
    CREATORS_SUM.append(dict(c=c, rows=rows, in6=in6, likes=likes, cmts=cmts, shr=shr,
                             eng_rate=eng_rate, cmt_like=cmt_like, verified6=verified6,
                             claimed6=claimed6, wdev=wdev, breach=breach, data_bad=data_bad,
                             has_pending=has_pending, flags=flags))

# ============ 结论判定（DV-04/DV-06） ============
for cs in CREATORS_SUM:
    c = cs['c']; kid = c[0]
    n_hist = len(cs['in6'])
    if n_hist == 0:
        # DV-06 新达人试用准入：粉丝≥5万 且 自报互动率≥3% 且 类目相关度=高/中
        if c[4] >= 5 and c[6] >= 3 and c[12] in ('高', '中'):
            cs['verdict'] = '条件准入'; cs['tier'] = '试用'; cs['reason'] = '无合作历史，满足DV-06试用准入（粉丝≥5万+自报互动率≥3%+类目匹配）'
        else:
            cs['verdict'] = '驳回'; cs['tier'] = '—'; cs['reason'] = '无合作历史且不满足DV-06试用准入门槛'
        continue
    # 驳回条件
    if cs['data_bad']:
        cs['verdict'] = '驳回'; cs['tier'] = '—'; cs['reason'] = '近6月存在偏差>30%合作，判数据不实（DV-03/DV-04②）'
    elif cs['breach']:
        cs['verdict'] = '驳回'; cs['tier'] = '—'; cs['reason'] = '存在未结清违约终止记录（DV-04③）'
    elif cs['verified6'] < 3000:
        cs['verdict'] = '驳回'; cs['tier'] = '—'; cs['reason'] = f'近6月核验GMV ${cs["verified6"]:,.0f}<$3,000，不达DV-04①门槛'
    elif cs['has_pending']:
        cs['verdict'] = '条件准入'; cs['tier'] = '待定'; cs['reason'] = '存在待补数据合作，补齐归因数据后复核GMV达标性（DV-01/DV-07）'
    elif '疑似刷量' in cs['flags']:
        cs['verdict'] = '条件准入'; cs['tier'] = '待定'; cs['reason'] = '互动数据疑似刷量，须人工复核后方可排期（DV-08）'
    else:
        cs['verdict'] = '准入'
        if cs['verified6'] >= 20000 and cs['wdev'] <= 15:
            cs['tier'] = 'S'
        elif cs['verified6'] >= 8000:
            cs['tier'] = 'A'
        else:
            cs['tier'] = 'B'
        cs['reason'] = f'近6月核验GMV ${cs["verified6"]:,.0f}，加权偏差{cs["wdev"]:.1f}%，满足DV-04/DV-05'

# ============ 附件落盘 ============
import openpyxl

def save(name, sheet_title, headers, data, widths, title, notes):
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = sheet_title
    style_sheet(ws, headers, data, widths, title, notes=notes)
    wb.save(os.path.join(ATT, name))
# 附件01
hdr = ['达人编码','平台','账号','内容类目','粉丝数(万)','自报近6月合作GMV(USD)','自报互动率(%)','合作报价(USD/条)','申请合作形式','申请档期','申请状态','类目相关度','联系人邮箱']
data = [[c[0],c[1],c[2],c[3],c[4],c[5],c[6],c[7],c[8],c[9],c[10],c[12],c[11]] for c in CREATORS]
save('附件01_达人合作申请池.xlsx','达人申请池',hdr,data,[10,14,20,12,10,16,12,14,14,26,9,10,28],
 '棉朵BloomBaby · 附件01 达人合作申请池（黑五档期，申请截至2025-10-31）',
 notes=['口径说明：①粉丝数为2025-10-31平台快照；②自报近6月合作GMV/互动率为达人在合作申请中自行申报，未经平台核验，仅作核验对象（DV-03）；③类目相关度由品牌内容组按母婴类目匹配度预评（高/中/低）；④报价为单条视频/图文合作底价，不含佣金分成。'])

# 附件02
hdr = ['合作编号','达人编码','合作平台','合作形式','合作起','合作止','合作SKU','品牌实付佣金(USD)','达人自报GMV(USD)','归因方式','合作状态','备注']
data = [[c[0],c[1],c[2],c[3],c[4],c[5],c[6],c[7],c[8],c[9],c[10],c[11] or '—'] for c in COLLABS]
save('附件02_历史合作台账.xlsx','历史合作台账',hdr,data,[15,10,14,12,11,11,26,14,15,12,10,44],
 f'棉朵BloomBaby · 附件02 历史合作台账（{len(COLLABS)}条，2025-04~10）',
 notes=['口径说明：①达人自报GMV为合作结束后达人申报口径，未经核验；②归因方式=平台归因/品牌优惠码/Instagram购物标签；③合作状态=违约终止的记录达人未履约，平台归因仅覆盖已发布内容；④近6月判定窗口=2025-05-01~2025-10-31（DV-02）。'])

# 附件03
hdr = ['合作编号','核验来源','归因GMV(USD)','归因订单数','退款金额(USD)','点赞数','评论数','分享数','数据覆盖率(%)','核验数据截至','备注']
data = [[cid]+list(v) for cid,v in VERIFY.items()]
save('附件03_平台归因核验数据.xlsx','平台归因核验数据',hdr,data,[15,18,12,11,12,10,9,9,12,12,40],
 f'棉朵BloomBaby · 附件03 平台归因核验数据（{len(VERIFY)}条合作，核验截至2025-10-31）',
 notes=['口径说明：①归因GMV=归因窗口内（内容发布后14天）成交订单金额，未扣退款；②核验GMV=归因GMV−退款金额（DV-01）；③平台归因未覆盖的合作以品牌优惠码订单核验；④Instagram合作不提供赞/评/享数据，仅订单归因；⑤核验来源为"—"表示平台归因与优惠码均无记录，按待补数据处理。'])

# 附件04 规则
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核验规则'
rules = [
 ['DV-01','核验GMV口径','核验GMV=归因GMV−退款金额；归因来源优先级：平台归因（TikTok Shop联盟后台/Amazon Attribution）>品牌优惠码订单>Instagram购物标签订单>达人自报（自报仅作核验对象，不作核验依据）；平台归因与优惠码均无记录的合作，核验GMV=0并标记"待补数据"','附件03核验数据截至2025-10-31'],
 ['DV-02','时间窗','准入判定仅统计合作结束日在2025-05-01~2025-10-31（近6月）的合作；窗口外合作仅作历史参考，不计入核验GMV合计与偏差统计','附件02合作止日期字段'],
 ['DV-03','偏差判定','单次合作偏差率=|达人自报GMV−核验GMV|÷达人自报GMV×100%；≤15%判"一致"，15%<x≤30%判"偏差复核"，>30%判"数据不实"；达人级加权偏差=Σ|自报−核验|÷Σ自报（分母=近6月有核验值的合作自报GMV合计，待补数据合作不计入）','分母须标注'],
 ['DV-04','准入门槛','历史达人须同时满足：①近6月已完成合作≥1次且核验GMV合计≥$3,000；②近6月无偏差>30%（数据不实）记录；③无未结清违约终止记录；④类目相关度=高或中。任一不满足→驳回；存在待补数据合作→条件准入（补数复核）；疑似刷量→条件准入（人工复核）','结论三档：准入/条件准入/驳回'],
 ['DV-05','分级','准入达人分级：S=近6月核验GMV≥$20,000且加权偏差≤15%；A=近6月核验GMV≥$8,000；B=近6月核验GMV≥$3,000且<8,000；条件准入/驳回不分级','分级仅对"准入"结论有效'],
 ['DV-06','新达人条款','无合作历史（近6月无已完成合作且全部历史合作为0）者不适用DV-04①②③，按试用准入：粉丝数≥5万 且 自报互动率≥3% 且 类目相关度=高或中 → 条件准入（试用）；任一不满足→驳回；试用合作佣金上限$2,000/单','自报数据未经核验，试用期以平台归因复核'],
 ['DV-07','结算口径','达人佣金=核验GMV×约定佣金率，按核验GMV结算，不按达人自报GMV；待补数据合作在补齐归因前不结算佣金','与附件05费率表配合'],
 ['DV-08','风险标记','①互动率=近6月有互动数据合作的（点赞+评论+分享）合计÷该类合作数÷粉丝数×100%（平均每次合作口径；Instagram无赞评享数据不适用）；互动率>5%且评论总量÷点赞总量<0.5%→"疑似刷量"；②单次合作退款金额÷归因GMV>25%→"履约风险"；③任一合作偏差>30%→"数据不实"；④合作状态=违约终止→"违约终止"','风险标记不改变核验GMV，仅影响结论与复核'],
]
style_sheet(ws, ['规则编号','规则名称','口径','说明'], rules, [10,16,95,40],
 '棉朵BloomBaby · 附件04 达人历史表现核验规则 DV-01~08',
 notes=['说明：①核验对象=达人自报历史表现数据的真实性与达标性；②近6月窗口=2025-05-01~2025-10-31；③本规则适用于黑五档期达人准入核验。'])
wb.save(os.path.join(ATT, '附件04_达人合作核验规则.xlsx'))

# 附件05
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '合作政策'
rules = [
 ['达人分级','S级','近6月核验GMV≥$20,000且加权偏差≤15%','优先排期+档期费率上浮10%+专属运营对接'],
 ['达人分级','A级','近6月核验GMV≥$8,000','标准档期费率，正常排期'],
 ['达人分级','B级','近6月核验GMV≥$3,000且<8,000','档期费率下浮5%，排期靠后'],
 ['达人分级','试用','DV-06新达人条件准入','单合作佣金上限$2,000，首单须平台归因复核后结算'],
 ['佣金率','母婴好物/育儿干货','核验GMV的12%','按类目适用'],
 ['佣金率','喂养用品/家居睡眠','核验GMV的10%','按类目适用'],
 ['佣金率','玩具测评/安全座椅测评','核验GMV的11%','按类目适用'],
 ['佣金率','家居生活/节日家居','核验GMV的9%','按类目适用'],
 ['黑五档期','2025-11-28~12-02','内容须含#BloomBaby黑五话题标签','达人报价按附件01底价，S/A级可谈上浮'],
 ['结算','T+15','核验GMV确认后15个工作日内付款','待补数据合作不结算'],
]
style_sheet(ws, ['项目','档位/类目','数值/内容','说明'], rules, [12,22,42,40],
 '棉朵BloomBaby · 附件05 达人合作政策与黑五档期费率',
 notes=['说明：①佣金率按达人内容类目适用，按核验GMV计提；②黑五档期内容需通过平台合规审核（母婴类目禁用医疗宣称）；③试用达人首单不享受档期费率上浮。'])
wb.save(os.path.join(ATT, '附件05_达人合作政策与费率.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '达人核验汇总'
hdr = ['达人编码','平台','账号','粉丝数(万)','近6月合作数','近6月核验GMV(USD)','近6月自报GMV(USD)','加权偏差率(%)','平台互动率(%)','风险标记','核验结论','分级','结论依据']
data = []
for cs in sorted(CREATORS_SUM, key=lambda x: (x['verdict']!='准入', -(x['tier']=='S'), -(x['verified6']))):
    c = cs['c']
    data.append([c[0],c[1],c[2],c[4],len(cs['in6']),round(cs['verified6'],2),round(cs['claimed6'],2),
                 round(cs['wdev'],2) if cs['in6'] else '—','—' if cs['eng_rate'] is None else round(cs['eng_rate'],2),
                 '、'.join(cs['flags']) or '无',cs['verdict'],cs['tier'],cs['reason']])
style_sheet(ws, hdr, data, [10,14,20,10,12,16,16,14,13,20,10,8,52],
 '棉朵BloomBaby · 达人历史表现核验汇总（基准日2025-11-01，近6月=2025-05-01~10-31）',
 notes=['口径：核验GMV=归因GMV−退款（DV-01）；加权偏差=Σ|自报−核验|÷Σ自报（DV-03）；互动率=近6月有互动数据合作的赞评享均值÷粉丝数（DV-08）；分级仅对"准入"结论有效（DV-05）。'], freeze=4)

ws = wb.create_sheet('合作明细核验')
hdr = ['合作编号','达人编码','合作形式','合作期间','达人自报GMV(USD)','核验来源','归因GMV(USD)','退款金额(USD)','核验GMV(USD)','偏差率(%)','偏差判定','核验状态','备注']
data = []
for r in sorted(ROWS, key=lambda x: (x['kid'], x['collab'][4])):
    c = r['collab']; v = r['verify']
    data.append([r['cid'], r['kid'], c[3], f"{c[4]}~{c[5]}", c[8], v[0],
                 '—' if v[1]=='—' else v[1], '—' if v[3]=='—' else v[3], round(r['verified'],2),
                 '—' if r['dev'] is None else round(r['dev'],1), r['dev_band'],
                 '窗口外' if not r['inwin'] else ('待补数据' if r['pending'] else '已核验'),
                 c[11] or v[9] or '—'])
style_sheet(ws, hdr, data, [15,10,12,22,14,18,11,11,12,10,10,10,44],
 '棉朵BloomBaby · 合作明细核验（全量32条，含窗口外历史参考）', freeze=4)

ws = wb.create_sheet('判定与风险说明')
hdr = ['类别','对象','判定/标记','说明']
data = []
for cs in CREATORS_SUM:
    c = cs['c']
    data.append([cs['verdict'], f"{c[0]} {c[2]}", cs['tier'], cs['reason'] + ('；风险标记：'+'、'.join(cs['flags']) if cs['flags'] else '')])
style_sheet(ws, hdr, data, [12,26,10,90],
 '棉朵BloomBaby · 达人核验结论与风险标记明细', notes=['说明：结论三档=准入/条件准入/驳回；分级S/A/B仅对准入有效；试用=DV-06新达人条件准入。'])

ws = wb.create_sheet('口径说明')
notes = [
 '1. 分析基准日2025-11-01；近6月判定窗口=2025-05-01~2025-10-31（DV-02），窗口外合作仅作历史参考。',
 '2. 核验GMV=归因GMV−退款金额（DV-01）；归因来源优先级：平台归因>品牌优惠码>Instagram购物标签>达人自报（不作核验依据）。',
 '3. 偏差率=|自报GMV−核验GMV|÷自报GMV（DV-03）；达人级加权偏差分母=近6月有核验值合作的自报GMV合计，待补数据合作不计入。',
 '4. 准入门槛（DV-04）：近6月核验GMV≥$3,000、无数据不实、无未结清违约、类目相关度高/中；新达人按DV-06试用准入。',
 '5. 分级（DV-05）：S≥$20,000且加权偏差≤15%；A≥$8,000；B≥$3,000；仅对"准入"结论分级。',
 '6. 风险标记（DV-08）：疑似刷量=平台互动率>5%且评论总量÷点赞总量<0.5%；履约风险=单次合作退款÷归因GMV>25%；数据不实=偏差>30%；违约终止=合作状态违约。',
 f"7. 本次核验{len(CREATORS)}名申请达人：准入{sum(1 for c in CREATORS_SUM if c['verdict']=='准入')}、条件准入{sum(1 for c in CREATORS_SUM if c['verdict']=='条件准入')}、驳回{sum(1 for c in CREATORS_SUM if c['verdict']=='驳回')}；其中S级{sum(1 for c in CREATORS_SUM if c['tier']=='S')}、A级{sum(1 for c in CREATORS_SUM if c['tier']=='A')}、B级{sum(1 for c in CREATORS_SUM if c['tier']=='B')}。",
]
from openpyxl.styles import Alignment
for i, n in enumerate(notes, 1):
    ws.cell(i, 1, n).alignment = Alignment(wrap_text=True, vertical='top')
ws.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, '达人历史表现核验报告.xlsx'))

# ============ derived.json ============
summary = []
for cs in CREATORS_SUM:
    c = cs['c']
    summary.append(dict(kid=c[0], handle=c[2], platform=c[1], fans=c[4], n6=len(cs['in6']),
                        verified6=round(cs['verified6'],2), claimed6=round(cs['claimed6'],2),
                        wdev=round(cs['wdev'],2) if cs['in6'] else None,
                        eng_rate=None if cs['eng_rate'] is None else round(cs['eng_rate'],2), cmt_like=round(cs['cmt_like'],2),
                        flags=cs['flags'], verdict=cs['verdict'], tier=cs['tier'], reason=cs['reason']))
json.dump(dict(
    creators=summary,
    collabs=[dict(cid=r['cid'], kid=r['kid'], inwin=r['inwin'], claimed=r['collab'][8],
                  verified=r['verified'], dev=None if r['dev'] is None else round(r['dev'],2),
                  dev_band=r['dev_band'], pending=r['pending'], status=r['collab'][10]) for r in ROWS],
    counts=dict(total=len(CREATORS),
                pass_=sum(1 for c in CREATORS_SUM if c['verdict']=='准入'),
                cond=sum(1 for c in CREATORS_SUM if c['verdict']=='条件准入'),
                reject=sum(1 for c in CREATORS_SUM if c['verdict']=='驳回'),
                S=sum(1 for c in CREATORS_SUM if c['tier']=='S'),
                A=sum(1 for c in CREATORS_SUM if c['tier']=='A'),
                B=sum(1 for c in CREATORS_SUM if c['tier']=='B'),
                trial=sum(1 for c in CREATORS_SUM if c['tier']=='试用')),
    total_verified6=sum(cs['verified6'] for cs in CREATORS_SUM),
    total_claimed6=sum(cs['claimed6'] for cs in CREATORS_SUM)),
    open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)

print('done. creators:', len(CREATORS_SUM))
for cs in CREATORS_SUM:
    c = cs['c']
    print(c[0], c[2], 'n6=', len(cs['in6']), 'v6=', round(cs['verified6']), 'wdev=', round(cs['wdev'],1),
          'eng=', '—' if cs['eng_rate'] is None else round(cs['eng_rate'],2), 'flags=', cs['flags'], '->', cs['verdict'], cs['tier'])
