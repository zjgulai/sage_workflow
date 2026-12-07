#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056053461389096 · 达人筛选与合作工作流/核验达人历史表现
场景：2025-11-27 黑五启动前夜，品牌营销中心复核第一波（双11 11-08~11-21）已合作
达人的历史战绩，为黑五第二波预算分配与续约决策提供依据。
14名候选达人、36条合作记录（近90天窗口2025-08-30~11-27含双11第一波）。
按 RK-01~08 评分分层（GMV规模40+ROI30+履约20+数据质量10=100）。
生成 attachments(5份xlsx) + deliverables + tmp/derived.json。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave52_common as W
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

style_sheet = W.style_sheet
r2 = W.r2
ASOF = '2025-11-27'
W0, W1 = '2025-08-30', '2025-11-27'   # 近90天窗口

# ============ 附件01 黑五复核候选名单 ============
# kid, 平台, handle, 类目, 粉丝(万), 来源, 黑五申请形式, 联系人
CREATORS = [
 ['KOL-B01','TikTok Shop US','@lullaby.lab','母婴好物',38.5,'自有达人库','短视频+直播','collab@lullabylab.example'],
 ['KOL-B02','TikTok Shop US','@nip.and.nap','喂养用品',21.2,'自有达人库','短视频+图文','hello@nipandnap.example'],
 ['KOL-B03','TikTok Shop UK','@bundledjoy','家居生活',16.8,'MCN推荐','图文+短视频','joy@bundledjoy.example'],
 ['KOL-B04','TikTok Shop US','@crib.to.couch','母婴vlog',29.4,'自有达人库','直播+短视频','crib@cribtocouch.example'],
 ['KOL-B05','TikTok Shop US','@sippy.science','喂养测评',12.6,'MCN推荐','短视频','sippy@sippyscience.example'],
 ['KOL-B06','TikTok Shop US','@moon.and.milk','母婴好物',44.1,'自有达人库','直播+短视频','milk@moonandmilk.example'],
 ['KOL-B07','TikTok Shop UK','@tiny.travels','出行装备',19.7,'自有达人库','短视频','travel@tinytravels.example'],
 ['KOL-B08','Instagram US','@pom.pom.play','玩具测评',14.3,'MCN推荐','图文+Reels','play@pompomplay.example'],
 ['KOL-B09','TikTok Shop US','@wool.and.wisp','家居睡眠',9.6,'自有达人库','短视频+直播','wisp@woolandwisp.example'],
 ['KOL-B10','TikTok Shop US','@first.bites','辅食育儿',17.5,'自有达人库','短视频+直播','bites@firstbites.example'],
 ['KOL-B11','TikTok Shop US','@nest.and.nestle','母婴好物',33.2,'MCN推荐','直播','nest@nestandnestle.example'],
 ['KOL-B12','TikTok Shop UK','@happy.bum.club','母婴好物',25.8,'自有达人库','直播+短视频','club@happybum.example'],
 ['KOL-B13','TikTok Shop US','@latch.and.love','喂养用品',11.4,'MCN推荐','图文+短视频','love@latchandlove.example'],
 ['KOL-B14','TikTok Shop US','@sprout.and.co','母婴好物',40.6,'自有达人库','直播+短视频','sprout@sproutandco.example'],
]
KID = {c[0]: c for c in CREATORS}

# ============ 附件02 合作执行台账 ============
# cid, kid, 平台, 形式, 起, 止, SKUs, 实付佣金, 自报GMV, 归因方式, 状态, 档期, 备注
COLLABS = [
 ['COL2-2025-0001','KOL-B01','TikTok Shop US','短视频','2025-08-25','2025-09-05','BF-150;SC-250;PT-03',1400,14200,'平台归因','已完成','常规档期',''],
 ['COL2-2025-0002','KOL-B01','TikTok Shop US','直播','2025-10-01','2025-10-12','NB-DB01;FW-80;BS-300',2400,17900,'平台归因','已完成','常规档期',''],
 ['COL2-2025-0003','KOL-B01','TikTok Shop US','直播','2025-11-08','2025-11-15','BB-1000;CS-200;CM-90',2600,14800,'平台归因','已完成','双11第一波',''],
 ['COL2-2025-0004','KOL-B01','TikTok Shop US','图文','2025-07-10','2025-07-22','MP-60;BS-4P',900,8500,'平台归因','已完成','常规档期','窗口外历史合作'],
 ['COL2-2025-0005','KOL-B02','TikTok Shop US','短视频','2025-09-02','2025-09-14','BF-250;FM-02;SC-250',950,9500,'平台归因','已完成','常规档期',''],
 ['COL2-2025-0006','KOL-B02','TikTok Shop US','图文+短视频','2025-10-20','2025-10-31','BF-150;PT-03;CM-50',880,7400,'平台归因','已完成','常规档期',''],
 ['COL2-2025-0007','KOL-B02','TikTok Shop US','直播','2025-11-09','2025-11-16','NB-Pull;FW-80;BS-300',1200,7800,'平台归因','已完成','双11第一波',''],
 ['COL2-2025-0008','KOL-B03','TikTok Shop UK','短视频','2025-09-10','2025-09-22','BS-4P;CM-90;MP-60',760,6800,'平台归因','已完成','常规档期',''],
 ['COL2-2025-0009','KOL-B03','TikTok Shop UK','图文','2025-11-10','2025-11-17','BS-4P;CM-90;BS-300',640,5800,'平台归因','已完成','双11第一波',''],
 ['COL2-2025-0010','KOL-B03','TikTok Shop UK','直播','2025-07-15','2025-07-28','MP-60;CM-50',700,6700,'平台归因','已完成','常规档期','窗口外历史合作'],
 ['COL2-2025-0011','KOL-B04','TikTok Shop US','直播','2025-09-05','2025-09-18','BB-1100;MB-300;HT-01',1300,12500,'平台归因','已完成','常规档期',''],
 ['COL2-2025-0012','KOL-B04','TikTok Shop US','短视频','2025-10-25','2025-11-05','CS-200;NP-01;BB-Rain',1100,9500,'平台归因','已完成','常规档期',''],
 ['COL2-2025-0013','KOL-B04','TikTok Shop US','直播','2025-11-12','2025-11-20','BB-1000;CS-200;CM-90',1200,5900,'平台归因','已完成','双11第一波',''],
 ['COL2-2025-0014','KOL-B05','TikTok Shop US','短视频','2025-09-08','2025-09-20','BF-150;SC-250;PT-03',700,15200,'平台归因','已完成','常规档期','达人自报GMV明显高于归因'],
 ['COL2-2025-0015','KOL-B05','TikTok Shop US','图文','2025-11-11','2025-11-18','BF-250;FM-02;CM-50',650,6800,'平台归因','已完成','双11第一波',''],
 ['COL2-2025-0016','KOL-B06','TikTok Shop US','直播','2025-09-15','2025-09-27','BB-1000;BB-1100;CM-90',2800,37200,'平台归因','已完成','常规档期',''],
 ['COL2-2025-0017','KOL-B06','TikTok Shop US','短视频','2025-10-28','2025-11-08','CS-200;MB-300;HT-01',2600,30100,'平台归因','已完成','常规档期',''],
 ['COL2-2025-0018','KOL-B06','TikTok Shop US','直播','2025-11-13','2025-11-21','BB-1000;CS-200;CM-90;MP-60',2900,33800,'平台归因','已完成','双11第一波',''],
 ['COL2-2025-0019','KOL-B07','TikTok Shop UK','短视频','2025-09-20','2025-10-02','BB-1000;BB-Rain;HT-01',1050,11200,'平台归因','已完成','常规档期',''],
 ['COL2-2025-0020','KOL-B07','TikTok Shop UK','短视频','2025-11-14','2025-11-21','CS-200;NP-01;BB-Rain',1150,9400,'平台归因','已完成','双11第一波',''],
 ['COL2-2025-0021','KOL-B08','Instagram US','图文','2025-09-25','2025-10-07','TK-100;SW-60;TK-Xmas',560,4200,'Instagram购物标签','已完成','常规档期',''],
 ['COL2-2025-0022','KOL-B08','Instagram US','Reels','2025-11-15','2025-11-21','TK-100;SW-60;TP-02',620,2900,'Instagram购物标签','已完成','双11第一波',''],
 ['COL2-2025-0023','KOL-B09','TikTok Shop US','短视频','2025-10-08','2025-10-20','SW-01;CM-Winter;MP-60',640,7800,'平台归因','已完成','常规档期',''],
 ['COL2-2025-0024','KOL-B09','TikTok Shop US','直播','2025-11-16','2025-11-21','SW-01;CM-Winter;BB-Rain',700,6700,'平台归因','已完成','双11第一波',''],
 ['COL2-2025-0025','KOL-B10','TikTok Shop US','短视频','2025-09-12','2025-09-24','FM-02;SC-250;PT-03',980,12600,'平台归因','已完成','常规档期',''],
 ['COL2-2025-0026','KOL-B10','TikTok Shop US','图文','2025-10-30','2025-11-10','BF-150;BF-250;SC-250',920,10400,'平台归因','已完成','常规档期',''],
 ['COL2-2025-0027','KOL-B10','TikTok Shop US','直播','2025-11-17','2025-11-21','FM-02;SC-250;PT-03;CM-50',1100,9100,'平台归因','已完成','双11第一波',''],
 ['COL2-2025-0028','KOL-B11','TikTok Shop US','直播','2025-06-20','2025-07-02','BB-1000;CS-200;CM-90',1800,17000,'平台归因','已完成','常规档期','窗口外历史合作'],
 ['COL2-2025-0029','KOL-B11','TikTok Shop US','短视频','2025-07-25','2025-08-06','MB-300;HT-01;NP-01',1500,14200,'平台归因','已完成','常规档期','窗口外历史合作'],
 ['COL2-2025-0030','KOL-B12','TikTok Shop UK','直播','2025-09-18','2025-09-30','BB-1000;CS-200;CM-90',1600,17800,'平台归因','已完成','常规档期',''],
 ['COL2-2025-0031','KOL-B12','TikTok Shop UK','短视频','2025-10-15','2025-10-26','BB-1100;MB-300;HT-01',800,7800,'平台归因','违约终止','常规档期','达人中途退出，佣金按已履约部分结算80%'],
 ['COL2-2025-0032','KOL-B12','TikTok Shop UK','直播','2025-11-10','2025-11-19','BB-1000;CS-200;CM-90;MP-60',1500,13200,'平台归因','已完成','双11第一波',''],
 ['COL2-2025-0033','KOL-B13','TikTok Shop US','图文','2025-10-05','2025-10-17','BF-150;SC-250;PT-03',520,4800,'平台归因','已完成','常规档期',''],
 ['COL2-2025-0034','KOL-B13','TikTok Shop US','短视频','2025-11-12','2025-11-20','BF-250;FM-02;CM-50',580,5600,'平台归因','已完成','双11第一波',''],
 ['COL2-2025-0035','KOL-B14','TikTok Shop US','直播','2025-09-22','2025-10-04','BB-1000;BB-1100;CM-90',2500,29600,'平台归因','已完成','常规档期',''],
 ['COL2-2025-0036','KOL-B14','TikTok Shop US','短视频+直播','2025-11-09','2025-11-18','CS-200;MB-300;HT-01;NP-01',2700,27400,'平台归因','已完成','双11第一波',''],
]
CID = {c[0]: c for c in COLLABS}

# ============ 附件03 平台归因与售后核验数据 ============
# cid: [核验来源, 归因GMV, 归因订单数, 退款金额, 点赞, 评论, 分享, 覆盖率%, 截至, 备注]
VERIFY = {
 'COL2-2025-0001': ['TikTok Shop联盟后台',13300,296,300,7600,610,390,100,'2025-11-26',''],
 'COL2-2025-0002': ['TikTok Shop联盟后台',17400,387,900,11200,890,560,100,'2025-11-26',''],
 'COL2-2025-0003': ['TikTok Shop联盟后台',14300,318,800,9800,780,490,100,'2025-11-26','双11第一波归因已结算'],
 'COL2-2025-0004': ['TikTok Shop联盟后台',8600,191,800,5400,430,270,100,'2025-11-26','窗口外历史合作'],
 'COL2-2025-0005': ['TikTok Shop联盟后台',9600,213,800,5800,460,290,100,'2025-11-26',''],
 'COL2-2025-0006': ['TikTok Shop联盟后台',7400,164,600,4900,390,240,100,'2025-11-26',''],
 'COL2-2025-0007': ['TikTok Shop联盟后台',7800,173,600,6100,490,310,100,'2025-11-26','双11第一波归因已结算'],
 'COL2-2025-0008': ['TikTok Shop联盟后台',6800,151,600,4700,380,240,100,'2025-11-26',''],
 'COL2-2025-0009': ['TikTok Shop联盟后台',5900,131,600,5200,420,270,100,'2025-11-26','双11第一波归因已结算'],
 'COL2-2025-0010': ['TikTok Shop联盟后台',6700,149,600,4400,350,220,100,'2025-11-26','窗口外历史合作'],
 'COL2-2025-0011': ['TikTok Shop联盟后台',13000,289,2700,8900,710,450,100,'2025-11-26','退款集中：质量投诉3起'],
 'COL2-2025-0012': ['TikTok Shop联盟后台',9200,204,1400,7600,610,390,100,'2025-11-26',''],
 'COL2-2025-0013': ['TikTok Shop联盟后台',5600,124,900,5300,420,270,100,'2025-11-26','双11第一波归因已结算'],
 'COL2-2025-0014': ['TikTok Shop联盟后台',6400,142,600,4100,330,210,100,'2025-11-26','达人自报15200与归因差异显著'],
 'COL2-2025-0015': ['TikTok Shop联盟后台',5400,120,500,4600,370,240,100,'2025-11-26','双11第一波归因已结算'],
 'COL2-2025-0016': ['TikTok Shop联盟后台',37200,827,2700,14800,1180,750,100,'2025-11-26',''],
 'COL2-2025-0017': ['TikTok Shop联盟后台',30100,669,2300,12600,1010,640,100,'2025-11-26',''],
 'COL2-2025-0018': ['TikTok Shop联盟后台',33800,751,2600,13900,1110,700,100,'2025-11-26','双11第一波归因已结算'],
 'COL2-2025-0019': ['TikTok Shop联盟后台',11200,249,1000,6800,540,340,100,'2025-11-26',''],
 'COL2-2025-0020': ['TikTok Shop联盟后台',9400,209,800,5900,470,300,100,'2025-11-26','双11第一波归因已结算'],
 'COL2-2025-0021': ['Instagram购物标签订单',5100,113,1600,0,0,0,100,'2025-11-26','IG不提供赞评享数据'],
 'COL2-2025-0022': ['Instagram购物标签订单',3300,73,900,0,0,0,100,'2025-11-26','双11第一波归因滞后，退款率偏高'],
 'COL2-2025-0023': ['TikTok Shop联盟后台',7800,173,600,3900,310,200,100,'2025-11-26',''],
 'COL2-2025-0024': ['TikTok Shop联盟后台',6700,149,600,4400,350,220,100,'2025-11-26','双11第一波归因已结算'],
 'COL2-2025-0025': ['TikTok Shop联盟后台',12600,280,800,8200,660,420,100,'2025-11-26',''],
 'COL2-2025-0026': ['TikTok Shop联盟后台',10400,231,800,7100,570,360,100,'2025-11-26',''],
 'COL2-2025-0027': ['TikTok Shop联盟后台',9100,202,800,6400,510,320,100,'2025-11-26','双11第一波归因已结算'],
 'COL2-2025-0028': ['TikTok Shop联盟后台',17000,378,1400,11500,920,580,100,'2025-11-26','窗口外历史合作'],
 'COL2-2025-0029': ['TikTok Shop联盟后台',14200,316,1400,9600,770,490,100,'2025-11-26','窗口外历史合作'],
 'COL2-2025-0030': ['TikTok Shop联盟后台',18200,405,1400,12400,990,620,100,'2025-11-26',''],
 'COL2-2025-0031': ['TikTok Shop联盟后台',7200,160,1000,4900,390,250,55,'2025-11-26','达人违约终止，数据覆盖率55%（仅已发布部分）'],
 'COL2-2025-0032': ['TikTok Shop联盟后台',13600,302,1500,9300,740,470,100,'2025-11-26','双11第一波归因已结算'],
 'COL2-2025-0033': ['TikTok Shop联盟后台',4800,106,400,3300,260,170,100,'2025-11-26',''],
 'COL2-2025-0034': ['—','—','—','—','—','—','—',0,'2025-11-26','双11第一波归因数据尚未同步，待补数据'],
 'COL2-2025-0035': ['TikTok Shop联盟后台',29600,658,2200,15200,1220,770,100,'2025-11-26',''],
 'COL2-2025-0036': ['TikTok Shop联盟后台',27400,609,2300,14100,1130,710,100,'2025-11-26','双11第一波归因已结算'],
}

def _num(v):
    try: return float(v)
    except (TypeError, ValueError): return 0.0

def verified_gmv(cid):
    """RK-02核验GMV = 归因GMV − 退款金额；无来源→0（待补数据）。"""
    v = VERIFY[cid]
    if v[0] == '—':
        return 0.0
    return r2(_num(v[1]) - _num(v[3]))

# ============ 逐合作核验底表 ============
ROWS = []
for c in COLLABS:
    cid, kid = c[0], c[1]
    v = VERIFY[cid]
    vg = verified_gmv(cid)
    claimed = c[8]
    inwin = W0 <= c[5] <= W1
    dev = abs(claimed - vg) / claimed * 100 if claimed > 0 and vg > 0 else None
    dev_band = '—' if dev is None else ('一致' if dev <= 15 else ('偏差复核' if dev <= 30 else '数据不实'))
    pending = v[0] == '—'
    d11 = c[11] == '双11第一波'
    ROWS.append(dict(cid=cid, kid=kid, collab=c, verify=v, verified=vg, inwin=inwin,
                     dev=dev, dev_band=dev_band, pending=pending, d11=d11))

# ============ 达人级复核 ============
def gmv_score(v):
    if v >= 30000: return 40
    if v >= 15000: return 30
    if v >= 5000: return 20
    if v >= 1000: return 10
    return 0
def roi_score(roi):
    if roi >= 10: return 30
    if roi >= 6: return 24
    if roi >= 3: return 16
    return 8
def perf_score(rate):
    if rate <= 5: return 20
    if rate <= 15: return 14
    if rate <= 25: return 8
    return 0
def data_score(wdev, has_pending, has_bad):
    if has_bad or has_pending or wdev is None: return 0
    if wdev <= 15: return 10
    if wdev <= 30: return 5
    return 0

CREATORS_SUM = []
for c in CREATORS:
    kid = c[0]
    rows = [r for r in ROWS if r['kid'] == kid]
    inw = [r for r in rows if r['inwin']]
    n_in = len(inw)
    # 近90天聚合（待补数据合作核验GMV=0但仍计入合作数与佣金）
    v90 = sum(r['verified'] for r in inw)
    fees90 = sum(r['collab'][7] for r in inw)
    refund90 = sum(_num(r['verify'][3]) for r in inw if not r['pending'])
    attr90 = sum(_num(r['verify'][1]) for r in inw if not r['pending'])
    roi = v90 / fees90 if fees90 > 0 else 0.0
    refund_rate = refund90 / attr90 * 100 if attr90 > 0 else 0.0
    # 加权偏差：仅统计有核验值的合作
    num = sum(abs(r['collab'][8] - r['verified']) for r in inw if not r['pending'])
    den = sum(r['collab'][8] for r in inw if not r['pending'])
    wdev = num / den * 100 if den > 0 else None
    has_pending = any(r['pending'] for r in inw)
    has_bad = any(r['dev_band'] == '数据不实' for r in inw)
    breach = any(r['collab'][10] == '违约终止' for r in inw)
    n_d11 = sum(1 for r in inw if r['d11'])
    # 评分（RK-06违约终止仅判履约异常定级C，不清零履约分；履约分仍按RK-03退款率档）
    s_gmv = gmv_score(v90); s_roi = roi_score(roi)
    s_perf = perf_score(refund_rate)
    s_data = data_score(wdev, has_pending, has_bad)
    total = s_gmv + s_roi + s_perf + s_data
    # 结论
    if n_in == 0:
        verdict, tier, reason = '观察', '观察', '近90天无已完成合作，不参与黑五分层（RK-07）'
    elif has_bad:
        verdict, tier, reason = 'C', 'C', '近90天存在单次偏差>30%合作，判数据不实（RK-05）'
    elif breach:
        verdict, tier, reason = 'C', 'C', '存在违约终止合作，判履约异常（RK-06）'
    elif total >= 85: tier = 'S'
    elif total >= 70: tier = 'A'
    elif total >= 50: tier = 'B'
    else: tier = 'C'
    if n_in > 0 and not (has_bad or breach):
        verdict = tier
        reason = f'总分{total}（GMV{s_gmv}+ROI{s_roi}+履约{s_perf}+数据{s_data}）'
        if has_pending: reason += '；存在待补数据合作，补齐归因后可重评'
    CREATORS_SUM.append(dict(c=c, rows=rows, inw=inw, n_in=n_in, v90=v90, fees90=fees90,
                             roi=roi, refund_rate=refund_rate, wdev=wdev, has_pending=has_pending,
                             has_bad=has_bad, breach=breach, n_d11=n_d11,
                             s=dict(gmv=s_gmv, roi=s_roi, perf=s_perf, data=s_data), total=total,
                             verdict=verdict, tier=tier, reason=reason))

# ============ 附件落盘 ============
def save(name, sheet_title, headers, data, widths, title, notes):
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = sheet_title
    style_sheet(ws, headers, data, widths, title, notes=notes)
    wb.save(os.path.join(ATT, name))

hdr = ['达人编码','平台','账号','内容类目','粉丝数(万)','合作来源','黑五申请合作形式','申请状态','联系人邮箱']
data = [[c[0],c[1],c[2],c[3],c[4],c[5],c[6],'已提交',c[7]] for c in CREATORS]
save('附件01_黑五复核候选名单.xlsx','复核候选名单',hdr,data,[10,14,20,12,10,12,16,9,28],
 '棉朵BloomBaby · 附件01 黑五复核候选名单（复核基准日2025-11-27）',
 notes=['口径说明：①名单=双11第一波已合作达人+MCN推荐达人，共14名；②粉丝数为2025-11-26平台快照；③申请状态均为已提交黑五档期（2025-11-28~12-02）合作意向；④本表不含历史表现数据，历史数据见附件02/03。'])

hdr = ['合作编号','达人编码','合作平台','合作形式','合作起','合作止','合作SKU','品牌实付佣金(USD)','达人自报GMV(USD)','归因方式','合作状态','档期','备注']
data = [[c[0],c[1],c[2],c[3],c[4],c[5],c[6],c[7],c[8],c[9],c[10],c[11],c[12] or '—'] for c in COLLABS]
save('附件02_合作执行台账.xlsx','合作执行台账',hdr,data,[15,10,14,12,11,11,26,15,15,12,10,12,36],
 f'棉朵BloomBaby · 附件02 合作执行台账（{len(COLLABS)}条，2025-06~11）',
 notes=['口径说明：①达人自报GMV为合作结束后达人申报口径，未经核验；②实付佣金=品牌实际支付的达人佣金（违约终止合作按已履约部分结算）；③档期=双11第一波指2025-11-08~11-21档期合作；④近90天复核窗口=2025-08-30~2025-11-27（RK-01），按合作结束日判定。'])

hdr = ['合作编号','核验来源','归因GMV(USD)','归因订单数','退款金额(USD)','点赞数','评论数','分享数','数据覆盖率(%)','核验数据截至','备注']
data = [[cid]+list(v) for cid,v in VERIFY.items()]
save('附件03_平台归因与售后核验数据.xlsx','平台归因核验数据',hdr,data,[15,18,12,11,12,10,9,9,12,12,40],
 f'棉朵BloomBaby · 附件03 平台归因与售后核验数据（{len(VERIFY)}条，核验截至2025-11-26）',
 notes=['口径说明：①归因GMV=归因窗口（内容发布后14天）成交订单金额，未扣退款；②核验GMV=归因GMV−退款金额（RK-02）；③核验来源为"—"表示平台归因与优惠码均无记录，按待补数据处理（核验GMV=0）；④Instagram合作不提供赞评享数据仅订单归因；⑤双11第一波归因以平台结算口径为准，滞后未同步的标注待补数据。'])

# 附件04 规则
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '复核规则'
rules = [
 ['RK-01','复核范围与窗口','复核对象=附件01名单内全部14名达人；复核窗口=近90天2025-08-30~2025-11-27（含双11第一波档期），按合作结束日判定；窗口外合作仅作历史参考，不计入评分','基准日2025-11-27'],
 ['RK-02','核验GMV口径','核验GMV=归因GMV−退款金额；归因来源优先级：平台归因（TikTok Shop联盟后台/Amazon Attribution）>品牌优惠码订单>Instagram购物标签订单>达人自报（不作核验依据）；平台归因与优惠码均无记录的合作核验GMV=0并标记"待补数据"','与附件03核验数据对应'],
 ['RK-03','评分构成（总分100）','四项分值：①GMV规模分40=近90天核验GMV合计≥$30,000→40、$15,000~30,000→30、$5,000~15,000→20、$1,000~5,000→10、<$1,000→0；②ROI分30=近90天核验GMV÷同期品牌实付佣金，≥10→30、6~10→24、3~6→16、<3→8；③履约质量分20=退款率（退款金额÷归因GMV合计）≤5%→20、5~15%→14、15~25%→8、>25%→0；④数据质量分10=加权偏差≤15%→10、15~30%→5、>30%或存在待补数据→0','加权偏差=Σ|自报−核验|÷Σ自报（分母=近90天有核验值合作）'],
 ['RK-04','分层','总分≥85→S级（黑五优先排期+档期费率上浮10%）；70~84→A级（标准排期）；50~69→B级（降档排期+费率下浮5%）；<50→C级（不续约）；加权偏差>30%或存在待补数据时数据质量分=0','分层仅对有近90天合作的达人有效'],
 ['RK-05','数据不实处理','近90天任一合作单次偏差率>30%→判"数据不实"，总分直接定C级（不续约黑五），不再按分数分层','单次偏差率=|自报−核验|÷自报'],
 ['RK-06','履约异常处理','存在合作状态=违约终止的近90天合作→判"履约异常"，总分直接定C级（不续约黑五）；退款率>25%仅履约质量分=0，不直接定级','违约终止=达人未按约定履约合同终止'],
 ['RK-07','数据不足处理','近90天无已完成合作的达人不参与评分，列"观察名单"（不排期黑五，保留建联，待有新合作数据后重评）','观察名单不计入分层分布分母'],
 ['RK-08','结算口径','黑五合作佣金=核验GMV×类目费率，按核验口径结算；本次复核分数仅用于黑五排期与预算分配，不回溯修改已结算佣金','待补数据合作补齐归因前不结算'],
]
style_sheet(ws, ['规则编号','规则名称','口径','说明'], rules, [10,16,95,40],
 '棉朵BloomBaby · 附件04 达人表现复核规则 RK-01~08',
 notes=['说明：①复核对象=黑五档期续约/新排期决策；②近90天窗口=2025-08-30~2025-11-27；③数据不实与履约异常为一票否决项。'])
wb.save(os.path.join(ATT, '附件04_达人表现复核规则.xlsx'))

# 附件05
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '黑五政策'
rules = [
 ['黑五档期','2025-11-28~12-02','内容须含#BloomBaby黑五话题标签并通过母婴合规审核','档期费+佣金双轨计费'],
 ['预算总盘','品牌侧黑五达人合作预算','档期费+佣金合计上限$180,000（USD）','超出预算按分层优先级削减：C级不排期→B级降档→A/S保障'],
 ['S级权益','复核总分≥85','优先排期+档期费率上浮10%+专属运营对接','限前10名按分数排序取舍'],
 ['A级权益','复核总分70~84','标准档期费率正常排期','预算内全额保障'],
 ['B级权益','复核总分50~69','降档排期（黑五末段）+档期费率下浮5%','预算紧张时可缩减'],
 ['C级处理','复核总分<50或数据不实/履约异常','不续约黑五，移出候选名单','数据不实/履约异常达人同步进入达人库风险标记'],
 ['观察名单','近90天无已完成合作','不排期黑五，保留建联','待新合作数据归因后重评'],
 ['佣金率','按内容类目','母婴好物/育儿干货12%、喂养/家居10%、玩具/测评11%、家居生活/出行9%','按核验GMV计提，T+15结算'],
]
style_sheet(ws, ['项目','档位/范围','数值/内容','说明'], rules, [12,24,52,40],
 '棉朵BloomBaby · 附件05 黑五档期政策与预算',
 notes=['说明：①预算总盘$180,000为品牌侧黑五达人合作全部费用上限；②分层权益与附件04 RK-04分层对应；③C级不续约但不影响历史已结算佣金。'])
wb.save(os.path.join(ATT, '附件05_黑五档期政策与预算.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '复核评分总览'
hdr = ['达人编码','平台','账号','粉丝数(万)','近90天合作数','其中双11第一波','近90天核验GMV(USD)','近90天实付佣金(USD)','ROI','退款率(%)','加权偏差(%)','GMV分','ROI分','履约分','数据分','总分','复核结论','分层','结论依据']
order = {'S':0,'A':1,'B':2,'C':3,'观察':4}
data = []
for cs in sorted(CREATORS_SUM, key=lambda x: (order[x['tier']], -x['total'])):
    c = cs['c']
    watch = cs['tier'] == '观察'
    data.append([c[0],c[1],c[2],c[4],cs['n_in'],cs['n_d11'],round(cs['v90'],2),round(cs['fees90'],2),
                 round(cs['roi'],2), round(cs['refund_rate'],1),
                 '—' if cs['wdev'] is None else round(cs['wdev'],1),
                 '—' if watch else cs['s']['gmv'],'—' if watch else cs['s']['roi'],
                 '—' if watch else cs['s']['perf'],'—' if watch else cs['s']['data'],
                 '—' if watch else cs['total'],
                 cs['verdict'],cs['tier'],cs['reason']])
style_sheet(ws, hdr, data, [10,14,20,10,13,14,16,16,8,10,12,8,8,8,8,8,10,8,56],
 '棉朵BloomBaby · 黑五达人历史表现复核评分总览（基准日2025-11-27，近90天=2025-08-30~11-27）',
 notes=['口径：核验GMV=归因GMV−退款（RK-02）；ROI=核验GMV÷实付佣金；退款率=退款÷归因GMV；加权偏差=Σ|自报−核验|÷Σ自报；分层S≥85/A70-84/B50-69/C<50（RK-04）；数据不实/履约异常一票否决C级（RK-05/06）。'], freeze=4)

ws = wb.create_sheet('合作明细核验')
hdr = ['合作编号','达人编码','合作形式','档期','合作期间','达人自报GMV(USD)','核验来源','归因GMV(USD)','退款金额(USD)','核验GMV(USD)','偏差率(%)','偏差判定','核验状态','备注']
data = []
for r in sorted([r for r in ROWS if r['inwin']], key=lambda x: (x['kid'], x['collab'][4])):
    c = r['collab']; v = r['verify']
    data.append([r['cid'], r['kid'], c[3], c[11], f"{c[4]}~{c[5]}", c[8], v[0],
                 '—' if v[1]=='—' else v[1], '—' if v[3]=='—' else v[3], round(r['verified'],2),
                 '—' if r['dev'] is None else round(r['dev'],1), r['dev_band'],
                 '窗口外' if not r['inwin'] else ('待补数据' if r['pending'] else '已核验'),
                 c[12] or v[9] or '—'])
style_sheet(ws, hdr, data, [15,10,12,12,22,14,18,11,11,12,10,10,10,40],
 '棉朵BloomBaby · 合作明细核验（近90天窗口内32条，窗口外4条不列入）', freeze=4)

ws = wb.create_sheet('分层与预算建议')
hdr = ['分层','人数','达人名单','黑五政策','预算影响']
pol = {'S':'优先排期+档期费率上浮10%+专属运营','A':'标准档期费率正常排期','B':'降档排期+档期费率下浮5%','C':'不续约黑五，移出候选名单','观察':'不排期黑五，保留建联待重评'}
bud = {'S':'预算内优先保障','A':'预算内全额保障','B':'预算紧张时可缩减','C':'不占用黑五预算','观察':'不占用黑五预算'}
data = []
for t in ['S','A','B','C','观察']:
    members = [cs for cs in CREATORS_SUM if cs['tier']==t]
    names = '、'.join(f"{cs['c'][0]} {cs['c'][2]}" for cs in members) or '—'
    data.append([t, len(members), names, pol[t], bud[t]])
style_sheet(ws, hdr, data, [8,8,80,44,26],
 '棉朵BloomBaby · 黑五分层结果与预算建议（预算总盘$180,000）',
 notes=['说明：①S级限前10名按总分排序取舍；②C级含数据不实（RK-05）与履约异常（RK-06）一票否决；③观察名单不计入分层分布。'])

ws = wb.create_sheet('口径说明')
notes = [
 '1. 复核基准日2025-11-27（黑五启动前夜）；近90天窗口=2025-08-30~2025-11-27（RK-01），按合作结束日判定，窗口外合作仅作历史参考。',
 '2. 核验GMV=归因GMV−退款金额（RK-02）；归因来源优先级：平台归因>品牌优惠码>Instagram购物标签>达人自报（不作核验依据）。',
 '3. 评分四项（RK-03）：GMV规模分40+ROI分30+履约质量分20+数据质量分10；ROI=近90天核验GMV÷同期实付佣金；退款率=退款÷归因GMV。',
 '4. 分层（RK-04）：S≥85/A70-84/B50-69/C<50；数据质量分=0当加权偏差>30%或存在待补数据。',
 '5. 一票否决（RK-05/06）：近90天任一合作单次偏差>30%→数据不实→C级；存在违约终止合作→履约异常→C级。',
 '6. 数据不足（RK-07）：近90天无已完成合作→观察名单，不参与评分。',
 '7. 待补数据：COL2-2025-0034（KOL-B13双11第一波）平台归因尚未同步，核验GMV按0计、数据质量分=0，补齐归因后可重评。',
 f"8. 本次复核14名候选：S级{sum(1 for c in CREATORS_SUM if c['tier']=='S')}、A级{sum(1 for c in CREATORS_SUM if c['tier']=='A')}、B级{sum(1 for c in CREATORS_SUM if c['tier']=='B')}、C级{sum(1 for c in CREATORS_SUM if c['tier']=='C')}、观察{sum(1 for c in CREATORS_SUM if c['tier']=='观察')}；近90天核验GMV合计${sum(c['v90'] for c in CREATORS_SUM):,.0f}。",
]
from openpyxl.styles import Alignment
for i, n in enumerate(notes, 1):
    ws.cell(i, 1, n).alignment = Alignment(wrap_text=True, vertical='top')
ws.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, '黑五达人历史表现复核与分层报告.xlsx'))

# ============ derived.json ============
summary = []
for cs in CREATORS_SUM:
    c = cs['c']
    summary.append(dict(kid=c[0], handle=c[2], platform=c[1], fans=c[4], n_in=cs['n_in'], n_d11=cs['n_d11'],
                        v90=round(cs['v90'],2), fees90=round(cs['fees90'],2), roi=round(cs['roi'],2),
                        refund_rate=round(cs['refund_rate'],1), wdev=None if cs['wdev'] is None else round(cs['wdev'],1),
                        has_pending=cs['has_pending'], has_bad=cs['has_bad'], breach=cs['breach'],
                        scores=cs['s'], total=cs['total'], verdict=cs['verdict'], tier=cs['tier'], reason=cs['reason']))
json.dump(dict(
    creators=summary,
    collabs=[dict(cid=r['cid'], kid=r['kid'], inwin=r['inwin'], d11=r['d11'], claimed=r['collab'][8],
                  verified=r['verified'], dev=None if r['dev'] is None else round(r['dev'],2),
                  dev_band=r['dev_band'], pending=r['pending'], status=r['collab'][10]) for r in ROWS],
    counts=dict(total=len(CREATORS),
                S=sum(1 for c in CREATORS_SUM if c['tier']=='S'),
                A=sum(1 for c in CREATORS_SUM if c['tier']=='A'),
                B=sum(1 for c in CREATORS_SUM if c['tier']=='B'),
                C=sum(1 for c in CREATORS_SUM if c['tier']=='C'),
                watch=sum(1 for c in CREATORS_SUM if c['tier']=='观察')),
    total_v90=sum(cs['v90'] for cs in CREATORS_SUM),
    total_fees90=sum(cs['fees90'] for cs in CREATORS_SUM)),
    open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)

print('done. creators:', len(CREATORS_SUM))
for cs in CREATORS_SUM:
    c = cs['c']
    print(c[0], c[2], 'n=', cs['n_in'], 'd11=', cs['n_d11'], 'v90=', round(cs['v90']), 'roi=', round(cs['roi'],2),
          'rr=', round(cs['refund_rate'],1), 'wdev=', None if cs['wdev'] is None else round(cs['wdev'],1),
          'scores=', cs['s'], 'tot=', cs['total'], 'flags p/b/breach=', cs['has_pending'], cs['has_bad'], cs['breach'],
          '->', cs['verdict'], cs['tier'])
