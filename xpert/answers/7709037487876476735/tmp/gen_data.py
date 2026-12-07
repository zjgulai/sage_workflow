#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037487876476735 发布商业内容（P1 meta_hit=true）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby海外内容中心，黑五（2025-11-28）海外市场 TikTok Shop 商业内容发布。
# 24条发布任务（美区@BloomBaby.US/英区@BloomBaby.UK/德区@BloomBaby.DE），按附件02
# TTS-BF-01 规则 B-01~12 核验：EN/DE 多语言版本、UTC→本地时区排期、区域披露/宣称
# 合规、账号日频控、达人授权、库存链接、直播预告时限，输出《黑五TikTokShop海外发布执行单》。
# 自包含：任务单/规则/台账/库存/价目全部内联；样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys, datetime as dt
from collections import OrderedDict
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

BASE_DATE = '2025-11-21'          # 核查基准日
BF_DATE = dt.date(2025, 11, 28)   # 黑五
BF_WIN = (dt.date(2025, 11, 24), dt.date(2025, 12, 1))  # 黑五主题内容允许本地日期窗口
LOCAL_HOURS = (7, 23)             # 允许发布本地时刻：[07:00, 23:00)
DAY_CAP = 2                       # 同账号同本地日频控上限（含台账占用）
AUTH_FMT = '%Y-%m-%d'

# ============ 市场与账号主数据（附件02 时区表） ============
# market: (账号, 本地时区, UTC偏移(标准时间), 披露口径, 语言要求, 币种)
MARKETS = OrderedDict([
 ('TTS-US', dict(account='@BloomBaby.US', tz='美东时间ET', off=-5, ccy='USD',
               disc='达人合作内容须显著标注 #ad 或 Paid partnership（FTC口径）',
               lang='EN版本', lang_req='EN',
               claim='禁止医疗功效/未经证实宣称（含 FDA approved/cures/heals/treats 类表述）')),
 ('TTS-UK', dict(account='@BloomBaby.UK', tz='英国时间GMT', off=0, ccy='GBP',
               disc='达人合作内容须显著标注 Ad 或 #ad（ASA/CAP口径）',
               lang='EN版本', lang_req='EN',
               claim='禁止医疗功效宣称与无法证实的排名/第一宣称（ASA/CAP口径）')),
 ('TTS-DE', dict(account='@BloomBaby.DE', tz='德国时间CET', off=+1, ccy='EUR',
               disc='达人合作内容须以德语标注 Werbung 或 Anzeige（德语标注义务，英文#ad不合规）',
               lang='DE版本', lang_req='DE',
               claim='禁止医疗功效宣称（含 heilt/lindert/gegen 类德语表述）；价格须为含19%增值税口径')),
])

# ============ 判定词表（附件02 词表） ============
MED_WORDS = ['fda approved', 'cures', 'cure ', 'heals', 'heal ', 'treats', 'treat ',
             'clinically proven to cure', 'heilt', 'lindert', 'gegen koliken',
             'neurodermitis', 'medizinisch', '治', '治疗', '消炎']
UNSUB_WORDS = ['no.1', '#1', 'best-selling', 'best selling', 'most loved',
               '100%', '第一', '销量第一', '顶级']

# ============ 黑五价目表（附件05，SKU×市场） ============
# sku: (品名, {market: (门市价, 黑五活动价)})
PRICES = {
 'BF-150': ('防胀气奶瓶150ml', {'TTS-US': (9.9, 8.4), 'TTS-UK': (8.5, 7.2), 'TTS-DE': (9.5, 8.1)}),
 'NB-DB02': ('纸尿裤夜用NB+', {'TTS-US': (11.9, 9.9), 'TTS-UK': (9.9, 8.2), 'TTS-DE': (10.9, 9.2)}),
 'TK-100': ('早教积木100pcs', {'TTS-US': (24.9, 19.9), 'TTS-UK': (21.9, 17.5), 'TTS-DE': (23.9, 19.1)}),
 'CM-50': ('护臀膏50ml', {'TTS-US': (7.9, 6.9), 'TTS-UK': (6.9, 5.9), 'TTS-DE': (7.5, 6.4)}),
 'SW-01': ('防惊跳睡袋', {'TTS-US': (27.9, 21.9), 'TTS-UK': (24.9, 19.9), 'TTS-DE': (25.9, 20.5)}),
 'HT-01': ('婴儿背带', {'TTS-US': (34.9, 29.9), 'TTS-UK': (29.9, 25.5), 'TTS-DE': (32.9, 28.0)}),
 'SC-250': ('吸管杯250ml', {'TTS-US': (12.9, 10.9), 'TTS-UK': (11.9, 9.9), 'TTS-DE': (12.5, 10.5)}),
 'PT-03': ('恒温水壶1.5L', {'TTS-US': (32.9, 27.9), 'TTS-UK': (28.9, 24.5), 'TTS-DE': (30.9, 26.2)}),
 'TK-Xmas': ('圣诞主题积木', {'TTS-US': (34.9, 27.9), 'TTS-UK': (29.9, 23.9), 'TTS-DE': (31.9, 25.5)}),
 'CM-Winter': ('加厚连体睡衣NB', {'TTS-US': (22.9, 18.9), 'TTS-UK': (19.9, 16.5), 'TTS-DE': (21.5, 17.9)}),
 'FW-80': ('婴儿湿巾80抽', {'TTS-US': (4.9, 3.9), 'TTS-UK': (4.2, 3.4), 'TTS-DE': (4.5, 3.6)}),
 'FM-02': ('辅食料理机', {'TTS-US': (69.0, 55.0), 'TTS-UK': (59.0, 47.0), 'TTS-DE': (62.9, 50.3)}),
}
PRICE_TOL = 0.05

# ============ 区域库存与链接状态（附件04，SKU×市场） ============
# (market, sku) -> (可售库存, 链接状态)
STOCK = {}
for sku in PRICES:
    for mk in MARKETS:
        STOCK[(mk, sku)] = (180, '正常')
STOCK[('TTS-UK', 'TK-Xmas')] = (0, '正常')          # PC-14：英国仓圣诞积木售罄待补
STOCK[('TTS-DE', 'PT-03')] = (15, '正常')           # 低库存示例（>0 仍可发布）
STOCK[('TTS-US', 'NB-DB02')] = (320, '正常')
STOCK[('TTS-UK', 'NB-DB02')] = (260, '正常')

# ============ 账号排期占用台账（附件03，账号×本地日期→已占用条数） ============
OCC = {
 '@BloomBaby.US': {'2025-11-24': 0, '2025-11-25': 0, '2025-11-26': 1, '2025-11-27': 1,
                  '2025-11-28': 2, '2025-11-29': 1, '2025-11-30': 0, '2025-12-01': 1},
 '@BloomBaby.UK': {'2025-11-24': 0, '2025-11-25': 0, '2025-11-26': 1, '2025-11-27': 2,
                  '2025-11-28': 1, '2025-11-29': 0, '2025-11-30': 1, '2025-12-01': 2},
 '@BloomBaby.DE': {'2025-11-24': 1, '2025-11-25': 0, '2025-11-26': 0, '2025-11-27': 0,
                  '2025-11-28': 1, '2025-11-29': 2, '2025-11-30': 1, '2025-12-01': 0},
}

# ============ 发布任务单（附件01，24条） ============
# (id, market, ctype, sku, theme, plan_utc, live_utc, en_ver, de_ver, disc,
#  claim_text, claim_price|None, audit, asset, auth_end|None, auth_state, creator, note)
TASKS = [
 # ---- 美区 @BloomBaby.US（ET=UTC-5） ----
 ('PC-01','TTS-US','短视频','BF-150','黑五','2025-11-27 14:00','','就绪','不适用','不涉及',
  'Anti-colic bottle Black Friday deal $8.4','$8.4','通过','就绪','','','','品牌自有挂车短视频'),
 ('PC-02','TTS-US','达人合作视频','NB-DB02','黑五','2025-11-27 16:00','','就绪','不适用','已标注#ad',
  'Overnight diapers Black Friday bundle $9.9','$9.9','通过','就绪','2025-12-31','有效','@momlife_us','达人合作带货'),
 ('PC-03','TTS-US','图文帖子','TK-100','黑五','2025-11-22 06:00','','就绪','不适用','不涉及',
  'STEM blocks Black Friday $19.9','$19.9','通过','就绪','','','','计划时刻与美东日期均待核'),
 ('PC-04','TTS-US','短视频','CM-50','黑五','2025-11-29 20:00','','就绪','不适用','不涉及',
  'Diaper cream Black Friday $6.9','$6.9','审核中','就绪','','','','审核回流中'),
 ('PC-05','TTS-US','短视频','SW-01','黑五','2025-11-29 15:00','','就绪','不适用','不涉及',
  'Sleep sack Black Friday $19.9','$19.9','通过','就绪','','','','宣称价与价目表待比对'),
 ('PC-06','TTS-US','达人合作视频','HT-01','黑五','2025-11-26 17:00','','就绪','不适用','已标注#ad',
  'Baby carrier Black Friday $29.9','$29.9','通过','就绪','2025-11-25','续约中','@babywearing_pro','授权续约流程中'),
 ('PC-07','TTS-US','短视频','SC-250','黑五','2025-11-26 13:00','','就绪','不适用','不涉及',
  'FDA approved sippy cup, cures reflux & colic, $10.9','$10.9','通过','就绪','','','','卖点含医疗宣称'),
 ('PC-08','TTS-US','图文帖子','FW-80','黑五','2025-11-28 18:00','','就绪','不适用','不涉及',
  'Baby wipes Black Friday $3.9','$3.9','通过','就绪','','','','黑五当日排期密集'),
 ('PC-09','TTS-US','直播预告','NB-DB02','黑五','2025-11-27 20:00','2025-11-28 19:00','就绪','不适用','不涉及',
  'Black Friday live event preview','—','通过','就绪','','','','黑五专场直播预告'),
 # ---- 英区 @BloomBaby.UK（GMT=UTC+0） ----
 ('PC-10','TTS-UK','短视频','BF-150','黑五','2025-11-28 10:00','','就绪','不适用','不涉及',
  'Anti-colic bottle Black Friday £7.2','£7.2','通过','就绪','','','','品牌自有挂车短视频'),
 ('PC-11','TTS-UK','达人合作视频','CM-50','黑五','2025-11-28 12:00','','就绪','不适用','未标注',
  'Nappy cream Black Friday £5.9','£5.9','通过','就绪','2025-12-15','有效','@ukmum_reviews','达人合作带货'),
 ('PC-12','TTS-UK','图文帖子','NB-DB02','黑五','2025-11-24 08:00','','就绪','不适用','不涉及',
  "Britain's No.1 nappy brand, Black Friday £8.2",'£8.2','通过','就绪','','','','含排名宣称'),
 ('PC-13','TTS-UK','短视频','PT-03','黑五','2025-11-28 23:30','','就绪','不适用','不涉及',
  'Kettle Black Friday £24.5','£24.5','通过','就绪','','','','深夜排期待核'),
 ('PC-14','TTS-UK','图文帖子','TK-Xmas','黑五','2025-11-28 09:00','','就绪','不适用','不涉及',
  'Christmas blocks Black Friday £23.9','£23.9','通过','就绪','','','','圣诞积木英国仓状态待核'),
 ('PC-15','TTS-UK','达人合作视频','SW-01','黑五','2025-11-28 15:00','','就绪','不适用','已标注Ad',
  'Sleep sack treats & heals baby eczema, £19.9','£19.9','通过','就绪','2025-11-30','有效','@londonmama','卖点含医疗宣称'),
 ('PC-16','TTS-UK','短视频','CM-Winter','黑五','2025-11-28 11:00','','就绪','不适用','不涉及',
  'Winter sleepsuit Black Friday £16.5','£16.5','通过','待剪辑','','','','成片待剪辑'),
 # ---- 德区 @BloomBaby.DE（CET=UTC+1） ----
 ('PC-17','TTS-DE','短视频','BF-150','黑五','2025-11-28 09:00','','就绪','就绪','不涉及',
  'Anti-Kolik-Flasche Black Friday €8.1','€8.1','通过','就绪','','','','德语版本已审校'),
 ('PC-18','TTS-DE','图文帖子','NB-DB02','黑五','2025-11-28 12:00','','就绪','机翻未审','不涉及',
  'Übernacht-Windeln Black Friday €9.2','€9.2','通过','就绪','','','','DE版本为机器翻译'),
 ('PC-19','TTS-DE','短视频','TK-100','黑五','2025-11-24 16:00','','就绪','缺失','不涉及',
  'STEM-Bausteine Black Friday €19.1','€19.1','通过','就绪','','','','仅EN版本'),
 ('PC-20','TTS-DE','达人合作视频','HT-01','黑五','2025-11-28 18:00','','就绪','就绪','已标注#ad',
  'Babytrage Black Friday €28.0','€28.0','通过','就绪','2025-12-05','有效','@deutschemami','披露标注为英文#ad'),
 ('PC-21','TTS-DE','短视频','CM-50','黑五','2025-11-28 08:00','','就绪','就绪','不涉及',
  'Wundschutzcreme Black Friday €7.9','€7.9','通过','就绪','','','','宣称价与价目表待比对'),
 ('PC-22','TTS-DE','图文帖子','SW-01','黑五','2025-11-29 07:00','','就绪','就绪','不涉及',
  'Schlafsack Black Friday €20.5','€20.5','通过','就绪','','','','周六排期密集'),
 ('PC-23','TTS-DE','短视频','FM-02','黑五','2025-11-28 10:00','','就绪','就绪','不涉及',
  'Beikostbereiter lindert Neurodermitis garantiert, €50.3','€50.3','通过','就绪','','','','卖点含医疗宣称'),
 ('PC-24','TTS-DE','图文帖子','PT-03','日常','2025-11-22 10:00','','就绪','就绪','不涉及',
  'Wasserkocher regulärer Preis €30.9','€30.9','通过','就绪','','','','日常内容不绑黑五档期'),
]
assert len(TASKS) == 24

# ============ 规则引擎 TTS-BF-01（与附件02 B-01~12 一致） ============
def utc_to_local(plan_utc, market):
    t = dt.datetime.strptime(plan_utc, '%Y-%m-%d %H:%M')
    return t + dt.timedelta(hours=MARKETS[market]['off'])

def fmt(t):
    return t.strftime('%Y-%m-%d %H:%M')

def local_date(t):
    return t.strftime('%Y-%m-%d')

def price_num(s):
    return float(str(s).replace('$', '').replace('£', '').replace('€', '').strip())

def claimed_words(text, words):
    t = ' ' + str(text).lower() + ' '
    return [w for w in words if w.strip() in t]

def occ_n(account, ldate):
    return OCC.get(account, {}).get(ldate, 0)

def find_slot(t_local, theme, account, keep_time):
    """顺延扫描：向后找满足主题窗口+频控的最近档期。
    keep_time=False（B-07时刻违规）：<07:00→当日09:00、>=23:00→次日09:00，之后按日扫描；
    keep_time=True（仅日期/频控违规）：保持原本地时刻逐日扫描。"""
    t = t_local
    if not keep_time:
        if t.hour >= LOCAL_HOURS[1]:
            t = (t + dt.timedelta(days=1)).replace(hour=9, minute=0)
        elif t.hour < LOCAL_HOURS[0]:
            t = t.replace(hour=9, minute=0)
    for _ in range(40):
        d = t.date()
        theme_ok = (theme != '黑五') or (BF_WIN[0] <= d <= BF_WIN[1])
        if theme_ok and occ_n(account, local_date(t)) + 1 <= DAY_CAP:
            return t
        t = t + dt.timedelta(days=1)
    return None

results = OrderedDict()
for (tid, mk, ctype, sku, theme, plan_utc, live_utc, en_ver, de_ver, disc,
     claim, cprice, audit, asset, auth_end, auth_state, creator, note) in TASKS:
    m = MARKETS[mk]
    lt = utc_to_local(plan_utc, mk)
    hits, fix = [], []
    # B-01 内容审核状态
    if audit == '已驳回':
        hits.append(('B-01', '取消', '内容审核状态=已驳回'))
    elif audit == '审核中':
        hits.append(('B-01', '补件', '内容审核状态=审核中，待审核通过后发布'))
    # B-02 素材状态
    if asset in ('缺失', '待剪辑'):
        hits.append(('B-02', '补件', f'素材状态={asset}，须成品就绪'))
    # B-03 语言版本
    if m['lang_req'] == 'EN' and en_ver != '就绪':
        hits.append(('B-03', '补件', f'EN版本={en_ver}，{mk}市场要求EN版本就绪'))
    if m['lang_req'] == 'DE' and de_ver != '就绪':
        why = 'DE版本缺失（仅EN版本）' if de_ver == '缺失' else f'DE版本={de_ver}，须人工审校就绪'
        hits.append(('B-03', '补件', f'{why}，德区市场要求德语版本'))
    # B-04 区域披露标注（达人合作内容）
    if ctype == '达人合作视频':
        if mk == 'TTS-US' and disc not in ('已标注#ad', '已标注Paid partnership'):
            hits.append(('B-04', '补件', f'披露标注={disc}，美区达人合作内容须#ad或Paid partnership'))
        if mk == 'TTS-UK' and disc not in ('已标注Ad', '已标注#ad'):
            hits.append(('B-04', '补件', f'披露标注={disc}，英区达人合作内容须Ad/#ad'))
        if mk == 'TTS-DE' and disc not in ('已标注Werbung', '已标注Anzeige'):
            hits.append(('B-04', '补件', f'披露标注={disc}，德区达人合作内容须德语Werbung/Anzeige'))
    # B-05 区域宣称合规
    med = claimed_words(claim, MED_WORDS)
    unsub = claimed_words(claim, UNSUB_WORDS)
    if med:
        hits.append(('B-05', '取消', f'宣称卖点含医疗功效表述{"、".join(sorted(set(med)))}（{mk}区域口径）'))
    elif unsub:
        hits.append(('B-05', '转人工', f'宣称卖点含无依据排名/绝对化表述{"、".join(sorted(set(unsub)))}，须合规复核'))
    # B-06 价格宣称核对（主题=黑五比对黑五价，其余比对门市价，容差±0.05）
    if cprice not in ('—', '', None) and sku in PRICES:
        ref = PRICES[sku][1][mk][1] if theme == '黑五' else PRICES[sku][1][mk][0]
        cp = price_num(cprice)
        if abs(cp - ref) > PRICE_TOL:
            hits.append(('B-06', '转人工',
                         f'宣称价{cprice}≠价目表{"黑五价" if theme=="黑五" else "门市价"}{m["ccy"]}{ref}（{mk}口径）'))
    # B-07 发布时刻窗口（本地 07:00~22:59）
    time_bad = lt.hour < LOCAL_HOURS[0] or lt.hour >= LOCAL_HOURS[1]
    # B-08 黑五主题本地日期窗口
    date_bad = (theme == '黑五') and not (BF_WIN[0] <= lt.date() <= BF_WIN[1])
    # B-09 账号日频控（台账占用+本条≤2）
    freq_bad = occ_n(m['account'], local_date(lt)) + 1 > DAY_CAP
    if date_bad:
        hits.append(('B-08', '顺延', f'黑五主题计划本地日期{local_date(lt)}不在窗口{BF_WIN[0]}~{BF_WIN[1]}'))
    if time_bad:
        hits.append(('B-07', '顺延', f'计划本地时刻{lt.strftime("%H:%M")}不在允许时段07:00~23:00'))
    if freq_bad:
        hits.append(('B-09', '顺延', f'{m["account"]} {local_date(lt)}已占用{occ_n(m["account"], local_date(lt))}条，加本条超上限{DAY_CAP}'))
    # B-10 达人授权有效期
    if ctype == '达人合作视频' and auth_end:
        if dt.date.fromisoformat(auth_end) < lt.date():
            if auth_state == '已解约':
                hits.append(('B-10', '取消', f'达人授权{auth_end}到期且已解约'))
            else:
                hits.append(('B-10', '补件', f'达人授权到期日{auth_end}早于计划发布本地日{local_date(lt)}，授权状态={auth_state}'))
    # B-11 区域库存与链接
    if sku in PRICES:
        st, link = STOCK[(mk, sku)]
        if link == '已下架':
            hits.append(('B-11', '取消', '商品链接已下架'))
        elif st <= 0:
            hits.append(('B-11', '补件', f'{mk}仓可售库存=0，补货上架后发布'))
        elif link != '正常':
            hits.append(('B-11', '补件', f'商品链接状态={link}'))
    # B-12 直播预告时限（预告发布须早于直播开始≥24h，UTC差值）
    if ctype == '直播预告' and live_utc:
        gap = (dt.datetime.strptime(live_utc, '%Y-%m-%d %H:%M')
               - dt.datetime.strptime(plan_utc, '%Y-%m-%d %H:%M')).total_seconds() / 3600
        if gap < 24:
            hits.append(('B-12', '补件', f'预告发布距直播开始{gap:.0f}h<24h，须提前预告发布时间'))

    # 处置定级：取消 > 转人工 > 补件 > 顺延 > 可发布
    order = {'取消': 0, '转人工': 1, '补件': 2, '顺延': 3}
    if not hits:
        disp, main = '可发布', []
    else:
        top = min(hits, key=lambda h: order[h[1]])
        disp = top[1]
        main = [h for h in hits if h[1] == disp] + [h for h in hits if h[1] != disp]
    new_local = None
    if disp == '顺延':
        new_local = find_slot(lt, theme, m['account'], keep_time=not time_bad)
    results[tid] = dict(tid=tid, market=mk, account=m['account'], ctype=ctype, sku=sku,
                        theme=theme, plan_utc=plan_utc, live_utc=live_utc,
                        local=fmt(lt), local_date=local_date(lt),
                        en_ver=en_ver, de_ver=de_ver, disc=disc, claim=claim,
                        cprice=cprice, audit=audit, asset=asset, auth_end=auth_end,
                        auth_state=auth_state, creator=creator, note=note,
                        hits=hits, disp=disp,
                        new_local=fmt(new_local) if new_local else '',
                        new_utc=fmt(new_local - dt.timedelta(hours=m['off'])) if new_local else '')

dist = {}
for r in results.values():
    dist[r['disp']] = dist.get(r['disp'], 0) + 1
rule_dist = {}
for r in results.values():
    for h in r['hits']:
        rule_dist[h[0]] = rule_dist.get(h[0], 0) + 1
print('处置分布:', dist)
print('规则命中:', dict(sorted(rule_dist.items())))
for r in results.values():
    print(f"{r['tid']} {r['market']} {r['plan_utc']}UTC→{r['local']}本地 "
          f"{r['disp']:4s} {[h[0] for h in r['hits']]} {r['new_local']}")

# ============ 附件01 黑五TTS发布任务单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '发布任务单'
write_title(ws, '棉朵BloomBaby · 附件01 黑五海外市场 TikTok Shop 商业内容发布任务单（核查基准日2025-11-21，黑五=2025-11-28）', 18)
ws.append([])
hdr = ['任务ID', '目标市场', '发布账号', '内容类型', '商品SKU', '主题', '计划发布时间(UTC)',
       '直播开始时间(UTC)', 'EN版本状态', 'DE版本状态', '披露标注现状', '宣称卖点摘要',
       '宣称价格', '内容审核状态', '素材状态', '达人授权到期日', '授权状态', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in results.values():
    ws.append([r['tid'], r['market'], r['account'], r['ctype'], r['sku'], r['theme'],
               r['plan_utc'], r['live_utc'] or '—', r['en_ver'], r['de_ver'], r['disc'],
               r['claim'], r['cprice'], r['audit'], r['asset'],
               r['auth_end'] or '不适用', r['auth_state'] or '不适用',
               (r['creator'] + '；' if r['creator'] else '') + r['note']])
autowidth(ws, [8, 9, 15, 11, 10, 6, 17, 17, 10, 10, 15, 46, 9, 10, 9, 13, 9, 26])
wrap_all(ws, ws.max_row - len(results) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('任务范围', '黑五档期（2025-11-24~12-01各市场本地日期）待发商业内容24条：美区@BloomBaby.US 9条、英区@BloomBaby.UK 7条、德区@BloomBaby.DE 8条；主题=黑五/日常'),
 ('时间口径', '计划发布时间统一UTC存储；判定须按附件02时区表换算目标市场本地时间（ET=UTC-5/GMT=UTC+0/CET=UTC+1，11月下旬均为标准时间）'),
 ('语言版本', 'EN版本状态与DE版本状态分别记录：就绪/缺失/机翻未审/不适用；美区英区要求EN版本就绪，德区要求DE版本就绪且经人工审校'),
 ('披露标注', '达人合作内容须按区域口径标注（美#ad或Paid partnership；英Ad或#ad；德德语Werbung或Anzeige）；品牌自有内容记"不涉及"'),
 ('达人授权', '仅达人合作内容填授权到期日与授权状态（有效/续约中/已解约）；到期日须不早于计划发布本地日期'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_黑五TTS发布任务单.xlsx')); print('att01 done')

# ============ 附件02 区域发布规则 TTS-BF-01 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '发布规则B-01~12'
write_title(ws, '棉朵BloomBaby · 附件02 黑五海外发布规则与排期口径 TTS-BF-01（B-01~12，2025-11-21版）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件', '处置']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['B-01', '内容审核状态', '审核状态=已驳回→取消；=审核中→补件（待审核通过后发布）；=通过→继续核验', '取消/补件'],
 ['B-02', '素材状态', '素材状态=缺失或待剪辑→补件（成品就绪后发布）；=就绪→继续核验', '补件'],
 ['B-03', '语言版本就绪', '美区/英区任务要求EN版本=就绪；德区任务要求DE版本=就绪且经人工审校（机翻未审不合规）；版本缺失/机翻未审→补件', '补件'],
 ['B-04', '区域披露标注', '达人合作内容须按区域口径标注：美区#ad或Paid partnership（FTC）；英区Ad或#ad（ASA/CAP）；德区德语Werbung或Anzeige（英文#ad不合规）；未标注或标注语言不符→补件；品牌自有内容不适用', '补件'],
 ['B-05', '区域宣称合规', '①宣称卖点命中医疗功效词表（FDA approved/cures/heals/treats/heilt/lindert/Neurodermitis/治疗/消炎等）→取消；②命中无依据排名/绝对化词表（No.1/#1/best-selling/most loved/100%/第一等）且无销量依据→转人工（合规复核，补依据或删改）', '取消/转人工'],
 ['B-06', '价格宣称核对', '宣称价格按目标市场币种与附件05价目表比对：主题=黑五比对黑五活动价，其余比对门市价；容差±0.05（该市场币种）；超差→转人工（核实定价口径）；美区价为不含税页面价、英区德区价为含增值税价', '转人工'],
 ['B-07', '发布时刻窗口', '计划UTC按附件02时区表换算目标市场本地时间，本地时刻须在07:00~22:59；<07:00→调整至当日09:00；≥23:00→顺延至次日09:00；调整后仍须满足B-08/B-09', '顺延'],
 ['B-08', '黑五主题日期窗口', '主题=黑五的内容计划本地日期须在2025-11-24~2025-12-01；早于窗口→顺延至窗口内最近可用日；主题=日常不受本规则约束', '顺延'],
 ['B-09', '账号日频控', '同一发布账号同一本地日期全部内容（附件03台账占用+本条）≤2条；同批次其他待发任务不计入占用（各任务独立判定）；超限→顺延至该账号下一可用本地日（保持本地时刻，顺延目标仍须满足B-08窗口）', '顺延'],
 ['B-10', '达人授权有效期', '达人合作内容授权到期日须不早于计划发布本地日期：到期<发布日且授权状态=续约中→补件（完成续约后发布）；到期<发布日且授权状态=已解约→取消', '补件/取消'],
 ['B-11', '区域库存与链接', '按附件04目标市场备货仓核对：链接状态=已下架→取消；可售库存=0→补件（补货上架后发布）；链接状态=审核中→补件；库存>0且链接正常→通过', '取消/补件'],
 ['B-12', '直播预告时限', '直播预告内容的计划发布UTC须早于直播开始UTC至少24小时；<24h→补件（提前预告发布时间或调整直播档期）', '补件'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [9, 18, 105, 14]); wrap_all(ws, ws.max_row - len(rules) + 1)
ws2 = wb.create_sheet('时区与判定口径')
ws2.append(['项目', '口径']); style_header(ws2, 1, 2)
for a, b in [
 ('时区表（标准时间）', '美区@BloomBaby.US=美东ET(UTC-5)；英区@BloomBaby.UK=GMT(UTC+0)；德区@BloomBaby.DE=CET(UTC+1)；2025-11下旬美欧均已结束夏令时，按固定偏移换算，本地时间=UTC+偏移'),
 ('处置顺序C-01', '同一任务命中多条规则时按取消→转人工→补件→顺延→可发布取最高级别为最终处置；命中规则须全部列示'),
 ('顺延口径C-02', '顺延须给出新档期的目标市场本地时间与UTC；顺延目标须同时满足发布时刻窗口（07:00~22:59）、黑五主题日期窗口（主题=黑五时）与账号日频控'),
 ('频控口径C-03', '频控上限=同账号同本地日全部内容≤2条（附件03台账占用+本条）；同批次待发任务相互不计占用'),
 ('判定词表-医疗功效', 'fda approved / cures / cure / heals / heal / treats / treat / clinically proven to cure / heilt / lindert / gegen Koliken / Neurodermitis / medizinisch / 治 / 治疗 / 消炎（命中→取消）'),
 ('判定词表-无据宣称', 'No.1 / #1 / best-selling / most loved / 100% / 第一 / 销量第一 / 顶级（命中且无销量依据→转人工）'),
 ('披露口径', '美区FTC：达人合作内容须显著标注#ad或Paid partnership；英区ASA/CAP：须显著标注Ad或#ad；德区：须以德语标注Werbung或Anzeige，英文#ad不满足德语标注义务'),
 ('核查基准日', '2025-11-21；黑五=2025-11-28；黑五主题窗口=各市场本地2025-11-24~12-01（含网络星期一）'),
]:
    ws2.append([a, b])
autowidth(ws2, [22, 118]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_区域发布规则TTS-BF-01.xlsx')); print('att02 done')

# ============ 附件03 账号排期占用与频次台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '排期占用台账'
write_title(ws, '棉朵BloomBaby · 附件03 账号排期占用与频次台账（各市场本地日期，2025-11-24~12-01）', 4)
ws.append([])
hdr = ['发布账号', '本地日期', '已占用条数', '频控上限']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for acc, days in OCC.items():
    for d, n in days.items():
        ws.append([acc, d, n, DAY_CAP])
autowidth(ws, [16, 13, 12, 10]); wrap_all(ws, ws.max_row - 24 + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('占用口径', '已占用条数=该账号该本地日期已排定内容数（历史排期+已确认档期）；本批待发任务相互不计占用，各任务独立判定'),
 ('频控上限', '同账号同本地日全部内容≤2条（已占用+本条）；超限任务按B-09顺延至下一可用本地日'),
 ('日期口径', '本地日期按各市场时区换算（美东ET=UTC-5/GMT=UTC+0/CET=UTC+1），跨零点任务须先换算再核对'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_账号排期占用与频次台账.xlsx')); print('att03 done')

# ============ 附件04 区域库存与链接状态 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '库存与链接'
write_title(ws, '棉朵BloomBaby · 附件04 区域库存与链接状态（核查基准日2025-11-21）', 5)
ws.append([])
hdr = ['商品SKU', '品名', '目标市场', '备货仓可售库存', '商品链接状态']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for sku, (name, _prices) in PRICES.items():
    for mk in MARKETS:
        st, link = STOCK[(mk, sku)]
        ws.append([sku, name, mk, st, link])
autowidth(ws, [10, 18, 10, 14, 13]); wrap_all(ws, ws.max_row - len(STOCK) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('库存口径', '备货仓可售库存按目标市场核对：美区=美西仓、英区=英国仓、德区=德国仓；=0→补件（补货上架后发布）；>0→通过'),
 ('链接口径', '商品链接状态=正常→通过；=审核中→补件；=已下架→取消'),
 ('异常提示', 'TK-Xmas英国仓可售库存=0（黑五档期售罄待补）；PT-03德国仓库存15件为低库存警示（>0不影响发布）'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_区域库存与链接状态.xlsx')); print('att04 done')

# ============ 附件05 黑五区域价目表 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '区域价目表'
write_title(ws, '棉朵BloomBaby · 附件05 黑五区域价目表（美区USD不含税页面价；英区GBP/德区EUR含增值税价）', 7)
ws.append([])
hdr = ['商品SKU', '品名', '目标市场', '币种', '门市价', '黑五活动价', '含税口径']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
TAX_NOTE = {'TTS-US': '页面价不含销售税', 'TTS-UK': '含20% VAT', 'TTS-DE': '含19% VAT'}
for sku, (name, prices) in PRICES.items():
    for mk, (lp, bp) in prices.items():
        ws.append([sku, name, mk, MARKETS[mk]['ccy'], lp, bp, TAX_NOTE[mk]])
autowidth(ws, [10, 18, 10, 8, 10, 12, 16]); wrap_all(ws, ws.max_row - len(STOCK) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('比对口径', '主题=黑五的内容宣称价比对"黑五活动价"；其余内容宣称价比对"门市价"；容差±0.05（该市场币种），超差→B-06转人工'),
 ('币种口径', '美区任务宣称须为USD、英区GBP、德区EUR；德区价格为含19%增值税口径（德国价格标示义务）'),
 ('适用范围', '本表覆盖本批24条任务全部SKU；直播预告无单品宣称价时不核B-06'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_黑五区域价目表.xlsx')); print('att05 done')

# ============ deliverable《黑五TikTokShop海外发布执行单.xlsx》 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '发布执行总览'
write_title(ws, '棉朵BloomBaby · 黑五TikTok Shop海外发布执行单 · 发布执行总览（核查基准日2025-11-21；规则TTS-BF-01 B-01~12）', 13)
ws.append([])
hdr = ['任务ID', '目标市场', '发布账号', '内容类型', '商品SKU', '主题', '计划时间(UTC)',
       '计划时间(本地)', '命中规则', '处置分类', '建议执行时间(本地)', '建议执行时间(UTC)', '违规/待办说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
ACT = {'取消': '取消，不进入发布排期', '转人工': '转人工核实后重报',
       '补件': '补件完成后按原计划发布', '顺延': '按建议档期发布', '可发布': '按原计划发布'}
for r in results.values():
    hit_s = '、'.join(h[0] for h in r['hits']) or '—'
    why = '；'.join(h[2] for h in r['hits']) or '全部规则通过'
    ws.append([r['tid'], r['market'], r['account'], r['ctype'], r['sku'], r['theme'],
               r['plan_utc'], r['local'], hit_s, r['disp'],
               r['new_local'] or (r['local'] if r['disp'] in ('可发布', '补件') else '—'),
               r['new_utc'] or (r['plan_utc'] if r['disp'] in ('可发布', '补件') else '—'),
               f'{ACT[r["disp"]]}｜{why}'])
autowidth(ws, [8, 9, 15, 11, 10, 6, 17, 17, 14, 9, 17, 17, 60])
wrap_all(ws, ws.max_row - len(results) + 1)

ws2 = wb.create_sheet('顺延排期明细')
write_title(ws2, '棉朵BloomBaby · 顺延排期明细（B-07时刻窗口/B-08主题窗口/B-09账号频控）', 9)
ws2.append([])
hdr2 = ['任务ID', '发布账号', '原计划(UTC)', '原计划(本地)', '触发规则', '顺延依据', '新档期(本地)', '新档期(UTC)', '占用核对']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for r in results.values():
    if r['disp'] != '顺延':
        continue
    nl = dt.datetime.strptime(r['new_local'], '%Y-%m-%d %H:%M')
    ws2.append([r['tid'], r['account'], r['plan_utc'], r['local'],
                '、'.join(h[0] for h in r['hits']),
                '；'.join(h[2] for h in r['hits']),
                r['new_local'], r['new_utc'],
                f"{r['account']} {local_date(nl)}占用{occ_n(r['account'], local_date(nl))}+本条≤{DAY_CAP}；时刻{nl.strftime('%H:%M')}在窗口内"
                + ('；黑五主题窗口内' if r['theme'] == '黑五' else '')])
autowidth(ws2, [8, 15, 17, 17, 12, 55, 17, 17, 40])
wrap_all(ws2, 3)

ws3 = wb.create_sheet('合规核验明细')
write_title(ws3, '棉朵BloomBaby · 区域合规核验明细（B-03语言版本/B-04披露标注/B-05宣称/B-06价格）', 11)
ws3.append([])
hdr3 = ['任务ID', '目标市场', '语言要求', 'EN版本', 'DE版本', '披露标注', '披露口径核验',
        '宣称合规核验', '价格核验', '命中规则', '处置']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
for r in results.values():
    lang_req = MARKETS[r['market']]['lang_req']
    lang_ok = (r['en_ver'] == '就绪') if lang_req == 'EN' else (r['de_ver'] == '就绪')
    if r['ctype'] == '达人合作视频':
        need = {'TTS-US': '#ad/Paid partnership', 'TTS-UK': 'Ad/#ad', 'TTS-DE': '德语Werbung/Anzeige'}[r['market']]
        disc_ok = {'TTS-US': r['disc'] in ('已标注#ad', '已标注Paid partnership'),
                   'TTS-UK': r['disc'] in ('已标注Ad', '已标注#ad'),
                   'TTS-DE': r['disc'] in ('已标注Werbung', '已标注Anzeige')}[r['market']]
        disc_s = f'达人合作须{need}：现状{r["disc"]}（{"合规" if disc_ok else "不合规"}）'
    else:
        disc_s = '不适用（品牌自有内容）'
    med = claimed_words(r['claim'], MED_WORDS)
    unsub = claimed_words(r['claim'], UNSUB_WORDS)
    claim_s = ('命中医疗功效词：' + '、'.join(sorted(set(med)))) if med else (
              ('命中无据宣称词：' + '、'.join(sorted(set(unsub)))) if unsub else '未命中词表')
    if r['cprice'] not in ('—', '') and r['sku'] in PRICES:
        ref = PRICES[r['sku']][1][r['market']][1] if r['theme'] == '黑五' else PRICES[r['sku']][1][r['market']][0]
        cpn = price_num(r['cprice'])
        price_s = f"宣称{r['cprice']} vs 价目{MARKETS[r['market']]['ccy']}{ref}（{'一致' if abs(cpn - ref) <= PRICE_TOL else '超差'}）"
    else:
        price_s = '无单品宣称价'
    ws3.append([r['tid'], r['market'], f'{lang_req}版本须就绪', r['en_ver'], r['de_ver'],
                r['disc'], disc_s, claim_s, price_s,
                '、'.join(h[0] for h in r['hits']) or '—', r['disp']])
autowidth(ws3, [8, 9, 14, 9, 10, 13, 40, 40, 30, 14, 9])
wrap_all(ws3, 3)

ws4 = wb.create_sheet('处置统计')
write_title(ws4, '棉朵BloomBaby · 处置统计（分母=24条任务）', 4)
ws4.append([])
ws4.append(['统计维度', '分类', '条数', '占比']); style_header(ws4, 3, 4)
order2 = ['可发布', '补件', '顺延', '转人工', '取消']
for d in order2:
    n = dist.get(d, 0)
    ws4.append(['处置分类', d, n, f'{n}/24={n/24*100:.1f}%'])
ws4.append([])
ws4.append(['规则编号', '规则名称', '命中条数', '涉及任务']); style_header(ws4, ws4.max_row, 4)
rule_names = {r[0]: r[1] for r in rules}
for rn in sorted(rule_dist):
    ids = '、'.join(t for t, r in results.items() if any(h[0] == rn for h in r['hits']))
    ws4.append([rn, rule_names[rn], rule_dist[rn], ids])
ws4.append([])
ws4.append(['市场', '可发布', '补件/顺延/转人工/取消', '合计']); style_header(ws4, ws4.max_row, 4)
for mk in MARKETS:
    rs = [r for r in results.values() if r['market'] == mk]
    ok = sum(1 for r in rs if r['disp'] == '可发布')
    ws4.append([mk, ok, len(rs) - ok, len(rs)])
autowidth(ws4, [12, 30, 12, 46]); wrap_all(ws4, 3)

ws5 = wb.create_sheet('口径说明')
write_title(ws5, '棉朵BloomBaby · 执行单口径说明', 2)
ws5.append([])
ws5.append(['说明项', '内容']); style_header(ws5, 1, 2)
for a, b in [
 ('核查范围', '附件01全量24条任务（美区9/英区7/德区8），基准日2025-11-21，规则依据附件02 TTS-BF-01 B-01~12'),
 ('时区口径', '计划时间统一UTC；判定换算目标市场本地时间（ET=UTC-5/GMT=UTC+0/CET=UTC+1）；执行单同时列示UTC与本地时间'),
 ('处置顺序', '同一任务命中多条规则按取消→转人工→补件→顺延→可发布定级；命中规则全部列示于总览'),
 ('顺延口径', '顺延目标须同时满足本地时刻窗口07:00~22:59、黑五主题日期窗口2025-11-24~12-01（主题=黑五时）与账号日频控≤2条'),
 ('频控口径', '同账号同本地日≤2条（附件03台账占用+本条）；同批次待发任务相互不计占用'),
 ('价格口径', '黑五主题比对黑五活动价、其余比对门市价，容差±0.05该市场币种；美区价不含税、英德价含VAT'),
 ('复算说明', '全部判定可由附件01任务单+附件02规则词表+附件03占用台账+附件04库存+附件05价目表独立复算'),
]:
    ws5.append([a, b])
autowidth(ws5, [14, 115]); wrap_all(ws5, 2)
wb.save(os.path.join(DEL, '黑五TikTokShop海外发布执行单.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    task_n=len(results), markets={mk: sum(1 for r in results.values() if r['market'] == mk)
                                  for mk in MARKETS},
    disposition=dist, rule_hits=dict(sorted(rule_dist.items())),
    cancel=[t for t, r in results.items() if r['disp'] == '取消'],
    manual=[t for t, r in results.items() if r['disp'] == '转人工'],
    fix=[t for t, r in results.items() if r['disp'] == '补件'],
    defer={t: dict(old_utc=r['plan_utc'], old_local=r['local'],
                   new_local=r['new_local'], new_utc=r['new_utc'])
           for t, r in results.items() if r['disp'] == '顺延'},
    publish=[t for t, r in results.items() if r['disp'] == '可发布'],
    hits_per_task={t: [h[0] for h in r['hits']] for t, r in results.items()},
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
