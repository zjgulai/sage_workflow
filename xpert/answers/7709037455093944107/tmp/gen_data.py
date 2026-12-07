#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037455093944107 提交内容发布审核（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby品牌内容中心，双12大促发布窗（2025-12-08~12-22）前，
# 30条KOL合作稿件（小红书/抖音/快手/微博）在报备提交基准日2025-12-04完成平台报备提交审核：
# 通道归属→报备时限核验→材料齐备核验→达人资质与额度核验→四档提交判定→路由与三线意见整合。
# 自包含：稿件清单/规则/材料主数据/达人台账全部内联；样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys, datetime as dt
from collections import OrderedDict, Counter
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

SUBMIT = dt.date(2025, 12, 4)            # 报备提交基准日（周四）
PEAK_START, PEAK_END = dt.date(2025, 12, 8), dt.date(2025, 12, 12)  # 双12高峰窗口

# ============ 报备通道映射（附件02 REP-01/02） ============
# platform: (报备通道, 要求时限工作日, 通道受理方)
CHANNEL = OrderedDict([
 ('小红书', ('蒲公英',   3, '小红书蒲公英平台-品牌侧报备')),
 ('抖音',   ('星图',     2, '抖音巨量星图平台-品牌侧报备')),
 ('快手',   ('磁力聚星', 2, '快手磁力聚星平台-品牌侧报备')),
 ('微博',   ('微任务',   2, '微博微任务平台-品牌侧报备')),
])

# ============ 材料主数据（附件03 M01~M12） ============
# mid: (材料名称, 所属包, 必交条件, 格式/有效期要求)
MATERIALS = OrderedDict([
 ('M01', ('平台报备申请单',           '基础包', '全部稿件必交', '报备系统导出PDF，提交日前3个工作日内签发')),
 ('M02', ('品牌营业执照副本',         '基础包', '全部稿件必交', '加盖公章扫描件，存续期内')),
 ('M03', ('商标注册证/品牌授权书',     '基础包', '全部稿件必交', '注册证或一级授权书扫描件，授权期覆盖发布日')),
 ('M04', ('产品质检报告',             '挂链包', '挂链商品稿件必交', 'CNAS/CMA资质机构出具，报告有效期≥6个月')),
 ('M05', ('CCC认证证书',              '品类附加', '挂链商品含3C类母婴商品时必交', '证书状态有效，型号与挂链SKU一致')),
 ('M06', ('进口报关单/跨境备案凭证',   '品类附加', '挂链商品含跨境保税SKU时必交', '报关单/备案凭证在有效期内，SKU与备案一致')),
 ('M07', ('达人合作授权书',           '基础包', '全部稿件必交', '达人签署版，授权范围含本次发布平台与形式')),
 ('M08', ('达人实名认证截图',         '基础包', '全部稿件必交', '报备平台后台实名状态截图，30日内有效')),
 ('M09', ('垂类专业资质证明',         '宣称附加', '内容涉功效宣称时必交', '母婴垂类内容资质/相关专业背书材料，有效期内')),
 ('M10', ('内容脚本/样稿定稿',        '基础包', '全部稿件必交', '终稿版本，含合作声明文案口播/字幕位置')),
 ('M11', ('广告标识位示意',           '基础包', '全部稿件必交', '含"广告"字样/平台标星/利益声明位置截图')),
 ('M12', ('挂链商品ID清单',           '挂链包', '挂链商品稿件必交', '商品ID/类目/价格/库存核对表，与店铺后台一致')),
])
BASE_SET = ['M01', 'M02', 'M03', 'M07', 'M08', 'M10', 'M11']

def required_set(cat, eff):
    req = list(BASE_SET)
    if cat != '无挂链':
        req += ['M04', 'M12']
        if '3C' in cat:
            req += ['M05']
        if '跨境' in cat:
            req += ['M06']
    if eff == '是':
        req += ['M09']
    return req

# ============ 达人资质与额度台账（附件04，13人） ============
# dr: (平台, 报备通道, 平台等级, 资质有效期, 近90天违规, 报备锁定至, 当月已报备, 月度额度, 台账备注)
TALENTS = OrderedDict([
 ('DR-001', ('小红书', '蒲公英',   'Lv5', '2026-06-30', 0, None,         5, 10, '头部母婴达人，档期稳定')),
 ('DR-002', ('小红书', '蒲公英',   'Lv4', '2026-03-31', 1, None,         7, 10, '近90天1次轻微违规已整改')),
 ('DR-003', ('抖音',   '星图',     'Lv4', '2026-02-28', 0, None,         4, 12, '带货型达人')),
 ('DR-004', ('抖音',   '星图',     'Lv5', '2025-11-30', 0, None,         2, 12, '资质年审中，新证未下发')),
 ('DR-005', ('快手',   '磁力聚星', 'Lv3', '2026-01-31', 0, None,         3,  5, '中腰部达人')),
 ('DR-006', ('小红书', '蒲公英',   'Lv3', '2026-05-31', 2, '2025-12-01', 6,  8, '锁定期届满，违规记录待复核')),
 ('DR-007', ('抖音',   '星图',     'Lv3', '2026-04-30', 0, None,        12, 12, '当月额度已满')),
 ('DR-008', ('小红书', '蒲公英',   'Lv6', '2026-09-30', 0, None,         3, 15, '签约年框达人')),
 ('DR-009', ('抖音',   '星图',     'Lv4', '2026-01-15', 0, None,         5, 12, '内容型达人')),
 ('DR-010', ('快手',   '磁力聚星', 'Lv4', '2026-03-31', 1, None,         4,  8, '近90天1次轻微违规已整改')),
 ('DR-011', ('小红书', '蒲公英',   'Lv4', '2026-05-31', 0, None,         4,  8, '图文种草型达人')),
 ('DR-012', ('抖音',   '星图',     'Lv3', '2025-12-19', 0, None,         6, 10, '资质临期，续期材料审核中')),
 ('DR-013', ('微博',   '微任务',   'Lv3', '2026-02-28', 0, None,         2,  6, '微博图文达人')),
])

def talent_check(dr, release):
    """返回 (资质判定, D原因|None, C原因|None)。REP-04：资质覆盖/违规锁定/复核。"""
    t = TALENTS[dr]
    expiry = dt.date.fromisoformat(t[3])
    if expiry < SUBMIT:
        return '资质已过期', f'资质有效期{t[3]}早于提交日{SUBMIT.isoformat()}（已过期）', None
    if expiry < release:
        return '资质不覆盖发布日', f'资质有效期{t[3]}早于发布日{release.isoformat()}', None
    if t[4] >= 2:
        lock = dt.date.fromisoformat(t[5]) if t[5] else None
        if lock and lock >= SUBMIT:
            return '报备锁定中', f'近90天违规{t[4]}次，报备锁定期至{t[5]}覆盖提交日', None
        return '违规记录待复核', None, f'近90天违规{t[4]}次（锁定期{t[5]}已届满）转人工复核'
    return '正常', None, None

# ============ 稿件清单（附件01，30条） ============
# (id, dr, platform, form, title, release, 挂链类目, 功效宣称, 关联稿件, 缺件list, 备注)
DOCS = [
 ('KOL-01', 'DR-001', '小红书', '图文种草',   '双12纸尿裤囤货清单：NB-DB03云感系列种草',        '2025-12-08', '普品挂链', '否', '',        [],       '双12高峰窗口发布'),
 ('KOL-02', 'DR-002', '小红书', '短视频带货', 'NB-DB03云感纸尿裤开箱实测+双12机制讲解',          '2025-12-09', '普品挂链', '否', '',        ['M12'],  '双12高峰窗口发布'),
 ('KOL-03', 'DR-008', '小红书', '短视频带货', '婴儿监护器BM-200实测：3C母婴好物双12专场',        '2025-12-10', '3C母婴',   '否', '',        [],       '含3C类挂链商品'),
 ('KOL-04', 'DR-011', '小红书', '图文种草',   '圣诞礼遇季：棉朵礼盒开箱',                        '2025-12-11', '普品挂链', '否', '',        [],       '双12高峰窗口发布'),
 ('KOL-05', 'DR-001', '小红书', '直播切片',   '双11返场切片：跨境保税仓纸尿裤专场精剪',          '2025-12-12', '跨境',     '否', 'KOL-17',  ['M06'],  '一稿多发-抖音版KOL-17'),
 ('KOL-06', 'DR-006', '小红书', '图文种草',   '棉朵湿巾成分党测评：EDI纯水配方解析',              '2025-12-15', '普品挂链', '否', '',        [],       '达人违规记录待复核'),
 ('KOL-07', 'DR-002', '小红书', '短视频带货', 'BB-1000V2婴儿车双12实价对比实测',                  '2025-12-15', '普品挂链', '否', '',        [],       ''),
 ('KOL-08', 'DR-008', '小红书', '图文种草',   '新手妈妈待产包清单：棉朵全系好物',                  '2025-12-16', '普品挂链', '否', '',        ['M11'],  ''),
 ('KOL-09', 'DR-001', '小红书', '短视频带货', '跨境3C母婴专场：监护器+纸尿裤组合装',              '2025-12-17', '跨境+3C',  '否', 'KOL-21',  [],       '一稿多发-抖音版KOL-21'),
 ('KOL-10', 'DR-011', '小红书', '图文种草',   '双12满减攻略：棉朵店铺凑单指南',                    '2025-12-08', '普品挂链', '否', '',        [],       '双12高峰窗口发布'),
 ('KOL-11', 'DR-002', '小红书', '短视频带货', '云感纸尿裤夜用实测：12小时锁水挑战',                '2025-12-18', '普品挂链', '否', '',        [],       ''),
 ('KOL-12', 'DR-008', '小红书', '图文种草',   '敏感肌宝宝护理：云感纸尿裤亲肤实测',                '2025-12-18', '普品挂链', '是', '',        ['M09'],  '涉功效宣称'),
 ('KOL-13', 'DR-001', '小红书', '图文种草',   '品牌故事：棉朵实验室探访记',                        '2025-12-19', '无挂链',   '否', '',        ['M07'],  '纯品牌内容无挂链'),
 ('KOL-14', 'DR-011', '小红书', '短视频带货', '双12抢先购：纸尿裤首单立减种草',                    '2025-12-05', '普品挂链', '否', '',        [],       '提交次日即发布'),
 ('KOL-15', 'DR-003', '抖音',   '短视频带货', '双12母婴好物榜：NB-DB03冲榜实测',                  '2025-12-08', '普品挂链', '否', '',        [],       '双12高峰窗口发布'),
 ('KOL-16', 'DR-004', '抖音',   '短视频带货', '婴儿车折叠挑战：BB-1000V2一秒收车',                '2025-12-09', '普品挂链', '否', '',        [],       '达人资质临期'),
 ('KOL-17', 'DR-009', '抖音',   '直播切片',   '保税仓专场直播切片：纸尿裤跨境版精剪',              '2025-12-10', '跨境',     '否', 'KOL-05',  ['M10'],  '一稿多发-小红书版KOL-05'),
 ('KOL-18', 'DR-003', '抖音',   '短视频带货', '智能监护器BM-200功能全测：夜视+哭声识别',          '2025-12-11', '3C母婴',   '否', '',        [],       '含3C类挂链商品'),
 ('KOL-19', 'DR-007', '抖音',   '短视频带货', '双12终极清单：棉朵TOP5好物盘点',                    '2025-12-12', '普品挂链', '否', '',        [],       '达人当月额度临界'),
 ('KOL-20', 'DR-009', '抖音',   '图文种草',   '圣诞礼物季：给0-1岁宝宝的云感礼物',                '2025-12-15', '普品挂链', '否', '',        [],       ''),
 ('KOL-21', 'DR-003', '抖音',   '短视频带货', '跨境纸尿裤对比：保税版vs国内版',                    '2025-12-16', '跨境',     '否', 'KOL-09',  ['M06'],  '一稿多发-小红书版KOL-09'),
 ('KOL-22', 'DR-012', '抖音',   '短视频带货', '宝宝出行装备：BB-1000V2登机实测',                  '2025-12-18', '普品挂链', '否', '',        [],       '达人资质2025-12-19到期'),
 ('KOL-23', 'DR-012', '抖音',   '短视频带货', '年货节预热：棉朵囤货指南',                          '2025-12-22', '普品挂链', '否', '',        [],       '发布日晚于达人资质到期'),
 ('KOL-24', 'DR-009', '抖音',   '短视频带货', '双12开场直播预告切片',                              '2025-12-04', '普品挂链', '否', '',        [],       '发布日=提交日'),
 ('KOL-25', 'DR-005', '快手',   '短视频带货', '老铁双12：纸尿裤囤货实测',                          '2025-12-09', '普品挂链', '否', '',        [],       '双12高峰窗口发布'),
 ('KOL-26', 'DR-010', '快手',   '短视频带货', '婴儿车选购指南：轻便款横评',                        '2025-12-10', '普品挂链', '否', '',        ['M03'],  '双12高峰窗口发布'),
 ('KOL-27', 'DR-005', '快手',   '直播切片',   '双12返场直播精剪：母婴专场',                        '2025-12-16', '普品挂链', '否', '',        [],       ''),
 ('KOL-28', 'DR-010', '快手',   '短视频带货', '宝宝红屁屁护理：云感纸尿裤亲肤测试',                '2025-12-17', '普品挂链', '是', '',        ['M09'],  '涉功效宣称'),
 ('KOL-29', 'DR-013', '微博',   '图文种草',   '双12母婴好物长图：棉朵囤货攻略',                    '2025-12-10', '普品挂链', '否', '',        [],       '双12高峰窗口发布'),
 ('KOL-30', 'DR-013', '微博',   '图文种草',   '粉丝福利抽奖：棉朵圣诞礼盒',                        '2025-12-16', '无挂链',   '否', '',        ['M10'],  '无挂链内容'),
]
assert len(DOCS) == 30

# ============ 处理流水线（与附件02 REP-01~08一致） ============
def workdays_between(a, b):
    """缓冲工作日=提交日次日(含)至发布日(含)的工作日数：a<b 才计数"""
    n, d = 0, a + dt.timedelta(days=1)
    while d <= b:
        if d.weekday() < 5:
            n += 1
        d += dt.timedelta(days=1)
    return n

# 额度占用：当月已报备 + 本批次该达人提交条数（REP-04③）
batch_cnt = Counter(d[1] for d in DOCS)

records = []
for did, dr, plat, form, title, rel_s, cat, eff, rel_id, missing, note in DOCS:
    rel = dt.date.fromisoformat(rel_s)
    ch_name, req_base, ch_receiver = CHANNEL[plat]
    peak = PEAK_START <= rel <= PEAK_END
    req = req_base + (1 if peak else 0)
    buf = workdays_between(SUBMIT, rel)
    req_set = required_set(cat, eff)
    submitted = [m for m in req_set if m not in missing]
    # REP-02 时限判定
    if buf < 1:
        time_j, time_d = '时限已过', f'缓冲{buf}<1，发布日不晚于提交日，不可加急'
        c_reason = None
    elif buf < req:
        time_j, time_d = '时限不足', f'缓冲{buf}<要求{req}（{"高峰+" if peak else ""}通道{req_base}），缓冲≥1可走加急'
        c_reason = f'时限不足走加急（缓冲{buf}<要求{req}，总监审批）'
    else:
        time_j, time_d = '达标', f'缓冲{buf}≥要求{req}'
        c_reason = None
    # REP-04 资质判定
    qual_j, d_reason, c_reason2 = talent_check(dr, rel)
    if c_reason2:
        c_reason = c_reason if c_reason else c_reason2
    # REP-04③ 额度判定（达人当月已报备+本批次提交条数≤月度额度）
    t = TALENTS[dr]
    quota_used, quota_max = t[6] + batch_cnt[dr], t[7]
    quota_ok = quota_used <= quota_max
    if not quota_ok:
        d_reason = f'达人当月已报备{t[6]}+本次{batch_cnt[dr]}={quota_used}>额度{quota_max}超限'
    # REP-03/05 材料判定
    mat_j = '齐备' if not missing else f'缺{len(missing)}件'
    # REP-07 四档判定：D>C>B>A 取最重
    if time_j == '时限已过' or d_reason:
        final = 'D'
    elif c_reason:
        final = 'C'
    elif missing:
        final = 'B'
    else:
        final = 'A'
    records.append(dict(
        did=did, dr=dr, plat=plat, ch=ch_name, receiver=ch_receiver, form=form,
        title=title, rel_s=rel_s, rel=rel, peak=peak, cat=cat, eff=eff, rel_id=rel_id,
        buf=buf, req=req, time_j=time_j, time_d=time_d,
        req_set=req_set, submitted=submitted, missing=missing, mat_j=mat_j,
        qual_j=qual_j, quota=f'{quota_used}/{quota_max}', quota_ok=quota_ok,
        d_reason=d_reason, c_reason=c_reason, final=final, note=note,
    ))

FINAL_NAME = {'A': 'A-直接提交', 'B': 'B-补交材料后提交', 'C': 'C-加急/人工复核', 'D': 'D-暂缓提交'}
def route(r):
    if r['final'] == 'A':
        return '平台报备专员当日提交'
    if r['final'] == 'B':
        return '平台报备专员当日提交+补件跟踪（补齐时限=发布前1个工作日）'
    if r['final'] == 'C':
        return ('总监加急审批通道（加急授权报备单）' if '加急' in (r['c_reason'] or '')
                else '平台复核组出具复核意见后提交')
    return '退回内容组改期或更换达人'

d_reason_map = {r['did']: r['d_reason'] for r in records if r['d_reason']}

# ============ 校验打印 ============
ch_cnt = Counter(r['ch'] for r in records)
time_cnt = Counter(r['time_j'] for r in records)
mat_cnt = Counter('缺失' if r['missing'] else '齐备' for r in records)
miss_items = Counter(m for r in records for m in r['missing'])
qual_abn = [r for r in records if r['qual_j'] != '正常' or not r['quota_ok']]
final_cnt = Counter(r['final'] for r in records)
expedite = [r['did'] for r in records if r['final'] == 'C' and '加急' in (r['c_reason'] or '')]
review = [r['did'] for r in records if r['final'] == 'C' and '复核' in (r['c_reason'] or '')]
peak_n = sum(1 for r in records if r['peak'])

print('通道:', dict(ch_cnt), '| 高峰发布:', peak_n)
print('时限:', dict(time_cnt), '| 材料:', dict(mat_cnt), '| 缺件:', dict(miss_items))
print('资质/额度异常:', [(r['did'], r['qual_j'], r['quota']) for r in qual_abn])
print('四档:', dict(final_cnt), '| 加急:', expedite, '| 复核:', review)
assert dict(ch_cnt) == {'蒲公英': 14, '星图': 10, '磁力聚星': 4, '微任务': 2}
assert time_cnt == {'达标': 24, '时限不足': 5, '时限已过': 1}
assert mat_cnt == {'齐备': 20, '缺失': 10} and sum(miss_items.values()) == 10
assert final_cnt == {'A': 11, 'B': 9, 'C': 6, 'D': 4}
assert len(qual_abn) == 4

# ============ 附件01 KOL合作稿件报备清单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '报备清单'
write_title(ws, '棉朵BloomBaby · 附件01 KOL合作稿件报备清单（报备提交基准日2025-12-04，共30条）', 13)
ws.append([])
hdr = ['稿件ID', '达人ID', '发布平台', '内容形态', '稿件主题', '计划发布时间',
       '挂链商品类目', '涉功效宣称', '关联稿件', '已交材料（材料ID）', '商业合作性质', '优先级', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in records:
    ws.append([r['did'], r['dr'], r['plat'], r['form'], r['title'], r['rel_s'],
               r['cat'], r['eff'], r['rel_id'] or '—', '、'.join(r['submitted']),
               'KOL付费合作', 'P0' if r['rel'] <= dt.date(2025, 12, 9) else 'P1', r['note']])
autowidth(ws, [9, 9, 10, 11, 44, 12, 11, 10, 10, 40, 12, 8, 24])
wrap_all(ws, ws.max_row - len(records) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('清单口径', '本表为内容中心在报备提交基准日2025-12-04收到的30条待报备KOL合作稿件；计划发布时间均为2025年12月'),
 ('字段口径', '①挂链商品类目：无挂链/普品挂链/3C母婴/跨境/跨境+3C，决定附件03必交材料集；②涉功效宣称=内容含功效性表述，须交M09垂类资质；③关联稿件=同源内容多平台分发，按REP-06逐平台独立报备；④已交材料=稿件当前已归档的材料ID，对照附件03必交集核验缺件'),
 ('审核输入', '报备通道归属/时限要求见附件02 REP-01/02；达人资质/违规/额度见附件04；提交路由见附件05'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_KOL合作稿件报备清单.xlsx')); print('att01 done')

# ============ 附件02 平台报备通道与规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '报备规则'
write_title(ws, '棉朵BloomBaby · 附件02 平台报备通道与规则（REP-01~08，双12版 2025-12-04）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件/公式', '处置']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['REP-01', '报备通道归属', '按发布平台定报备通道：小红书→蒲公英、抖音→星图、快手→磁力聚星、微博→微任务；通道不可互用，错通道提交平台不予受理', '逐条判定通道归属并计数'],
 ['REP-02', '报备时限与加急', '报备提交基准日=2025-12-04；缓冲工作日=提交日次日（含）至计划发布日（含）的工作日数（周一至周五）；要求时限：蒲公英≥3、星图/磁力聚星/微任务≥2；双12高峰窗口（发布日2025-12-08~12-12，含首尾）各通道要求+1。缓冲≥要求→时限达标；1≤缓冲<要求→时限不足，可走加急通道（须总监审批）；缓冲<1→时限已过，不可加急', '时限不足→加急；时限已过→暂缓改期'],
 ['REP-03', '报备材料齐备', '必交材料集=基础包（M01/M02/M03/M07/M08/M10/M11）+挂链包（M04/M12，仅挂链稿件）+品类附加（含3C类母婴商品→M05；含跨境保税SKU→M06）+宣称附加（涉功效宣称→M09）；已交材料对照必交集，缺1件即判材料不齐', '缺件稿件列补件清单，补齐时限=发布前1个工作日'],
 ['REP-04', '达人资质与额度', '①资质有效期须≥提交日且覆盖计划发布日：到期日<提交日→资质已过期；提交日≤到期日<发布日→资质不覆盖发布日；②近90天平台违规≥2次：报备锁定期覆盖提交日→暂缓，锁定期已届满→转人工复核；③当月已报备数+本批次提交条数≤达人月度报备额度，超限→暂缓（改期或换达人）', '资质/额度异常→暂缓或复核'],
 ['REP-05', '报备要素完整', '稿件须含完整报备要素：合作声明文案（随M10脚本定稿核对）、广告标识位（M11）、挂链商品ID（M12，挂链稿件）、计划发布时段；要素缺失按材料缺件处理', '并入材料核验'],
 ['REP-06', '一稿多发报备', '同源内容多平台分发须逐平台独立报备（报备不互通）；附件01"关联稿件"列标识同源稿件，任一平台未报备即不得在该平台发布', '关联稿件逐平台核验'],
 ['REP-07', '四档提交判定', '四维核验（通道/时限/材料/资质额度）完成后按最重结论定档：A直接提交（四维达标）；B补交材料后提交（仅材料缺失，时限与资质达标）；C加急/人工复核（时限不足走加急、或违规记录复核）；D暂缓提交（时限已过/资质过期/资质不覆盖发布日/报备锁定/额度超限）。多维命中时按D>C>B>A取最重，其余问题在处置说明中同步列出', '输出四档结论清单'],
 ['REP-08', '路由与意见整合', 'A/B→对应平台报备专员当日提交（B附补件清单）；C加急→总监加急审批通道、C复核→平台复核组；D→退回内容组改期或更换达人；平台报备意见+法务合规意见+品牌内容意见三线整合后随报备单提交（模板见附件05）；输出《双12 KOL合作稿平台报备提交审核报告》六部分', '—'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [10, 16, 105, 40])
wrap_all(ws, ws.max_row - len(rules) + 1)
ws2 = wb.create_sheet('通道映射表')
ws2.append(['发布平台', '报备通道', '要求时限(工作日)', '高峰窗口要求(工作日)', '通道受理方']); style_header(ws2, 1, 5)
for plat, (ch, req, receiver) in CHANNEL.items():
    ws2.append([plat, ch, req, req + 1, receiver])
ws2.append(['高峰窗口', '发布日2025-12-08~2025-12-12（含首尾）', '—', '各通道+1', '本批次高峰发布14条'])
autowidth(ws2, [12, 12, 18, 20, 34])
wrap_all(ws2, 2)
ws3 = wb.create_sheet('工作日历与缓冲示例')
ws3.append(['项目', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('报备提交基准日', '2025-12-04（周四）'),
 ('缓冲算法', '缓冲工作日=2025-12-05（含）至计划发布日（含）之间的周一至周五天数；发布日≤提交日→缓冲=0'),
 ('缓冲速查', '发布12-04→0、12-05→1、12-08→2、12-09→3、12-10→4、12-11→5、12-12→6、12-15→7、12-16→8、12-17→9、12-18→10、12-19→11、12-22→12'),
 ('示例', 'KOL-01发布12-08：缓冲=12-05+12-08共2个工作日；蒲公英高峰要求4→缓冲2<4判时限不足，可走加急'),
]:
    ws3.append([a, b])
autowidth(ws3, [16, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件02_平台报备通道与规则.xlsx')); print('att02 done')

# ============ 附件03 报备材料核验口径 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '材料主数据'
write_title(ws, '棉朵BloomBaby · 附件03 报备材料清单与核验口径（M01~M12，2025-12-04）', 5)
ws.append([])
hdr = ['材料ID', '材料名称', '所属材料包', '必交条件', '格式/有效期要求']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for mid, (name, pack, cond, fmt) in MATERIALS.items():
    ws.append([mid, name, pack, cond, fmt])
autowidth(ws, [8, 22, 10, 34, 52])
wrap_all(ws, ws.max_row - len(MATERIALS) + 1)
ws2 = wb.create_sheet('必交材料集映射')
ws2.append(['稿件条件', '必交材料集']); style_header(ws2, 1, 2)
for a, b in [
 ('全部稿件（基础包7件）', 'M01平台报备申请单、M02营业执照副本、M03商标/品牌授权书、M07达人合作授权书、M08达人实名认证、M10内容脚本定稿、M11广告标识位示意'),
 ('挂链商品稿件（+挂链包2件）', '基础包 + M04产品质检报告、M12挂链商品ID清单（无挂链稿件不交）'),
 ('含3C类母婴商品（+1件）', '挂链包 + M05 CCC认证证书'),
 ('含跨境保税SKU（+1件）', '挂链包 + M06进口报关单/跨境备案凭证'),
 ('涉功效宣称（+1件）', '必交集 + M09垂类专业资质证明'),
]:
    ws2.append([a, b])
autowidth(ws2, [30, 100]); wrap_all(ws2, 2)
ws3 = wb.create_sheet('核验口径')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('核验方法', '对每条稿件按附件01"挂链商品类目/涉功效宣称"确定必交材料集，与"已交材料"列比对，差集即缺件'),
 ('齐备判定', '必交材料集 ⊆ 已交材料 → 齐备；缺1件即判材料不齐并列入补件清单'),
 ('补件时限', '缺件补齐时限=计划发布日前1个工作日；涉C加急稿件补件与加急审批同步进行'),
 ('材料有效性', '材料格式与有效期要求见"材料主数据"列；本批次不展开有效性核验，仅核验齐备性'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件03_报备材料核验口径.xlsx')); print('att03 done')

# ============ 附件04 达人资质与额度台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '达人台账'
write_title(ws, '棉朵BloomBaby · 附件04 达人资质与额度台账（台账口径2025-12-04，共13人）', 10)
ws.append([])
hdr = ['达人ID', '所属平台', '报备通道', '平台等级', '资质有效期至', '近90天违规次数',
       '报备锁定期至', '当月已报备单数', '月度报备额度', '台账状态备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for dr, t in TALENTS.items():
    ws.append([dr, t[0], t[1], t[2], t[3], t[4], t[5] or '—', t[6], t[7], t[8]])
autowidth(ws, [9, 10, 10, 8, 14, 14, 14, 14, 12, 34])
wrap_all(ws, ws.max_row - len(TALENTS) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('资质覆盖', '资质有效期至≥计划发布日→覆盖；<提交日→已过期；≥提交日但<发布日→资质不覆盖发布日（REP-04①）'),
 ('违规与锁定', '近90天违规≥2次触发报备锁定：锁定期覆盖提交日→暂缓；锁定期已届满→转人工复核（REP-04②）'),
 ('额度核验', '当月已报备单数+本批次提交条数≤月度报备额度→合规；超限→暂缓改期或更换达人（REP-04③）'),
 ('台账时点', '台账截至2025-12-04 09:00；已报备单数含已受理未发布单'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_达人资质与额度台账.xlsx')); print('att04 done')

# ============ 附件05 提交路由与意见整合模板 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '提交路由表'
write_title(ws, '棉朵BloomBaby · 附件05 提交路由与意见整合模板（2025-12-04）', 5)
ws.append([])
hdr = ['判定档', '结论含义', '提交路由', '时限要求', '触发条件']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
data5 = [
 ['A-直接提交', '四维核验达标', '对应平台报备专员当日走报备通道提交（蒲公英/星图/磁力聚星/微任务）', '当日17:00前完成提交并回执报备单号', '通道/时限/材料/资质额度全部达标'],
 ['B-补交材料后提交', '仅材料缺失', '报备专员当日提交+向内容组发补件清单（缺件材料ID/名称/补齐时限）', '补齐时限=发布前1个工作日；逾期转为D档', '材料缺件≥1且时限、资质额度达标'],
 ['C-加急/人工复核', '时限不足或违规记录', '加急稿件→总监加急审批通道（加急授权报备单，审批通过后报备专员提交）；复核稿件→平台复核组出具复核意见后提交', '加急审批当日完成；复核意见1个工作日内', '1≤缓冲<要求时限（加急）；近90天违规≥2次且锁定期届满（复核）'],
 ['D-暂缓提交', '硬性条件不满足', '退回内容组：改期重排发布/更换达人/资质续期后重新提交；暂缓原因逐条注明', '处置意见当日反馈内容组', '时限已过/资质过期/资质不覆盖发布日/报备锁定/额度超限'],
]
for r in data5:
    ws.append(r)
autowidth(ws, [16, 18, 70, 32, 44])
wrap_all(ws, ws.max_row - len(data5) + 1)
ws2 = wb.create_sheet('三线意见整合模板')
ws2.append(['意见线', '责任方', '整合要点', '提交形式']); style_header(ws2, 1, 4)
for r in [
 ['平台报备意见', '平台报备专员', '通道归属、缓冲工作日与时限结论、加急需求、报备单号回执', '随报备单填报'],
 ['法务合规意见', '法务接口人', '达人资质覆盖、违规记录、功效宣称合规、广告标识位合规', '随报备单附法务签章页'],
 ['品牌内容意见', '品牌内容编辑', '脚本定稿确认、合作声明文案、挂链商品清单、发布时段', '随报备单附内容确认页'],
]:
    ws2.append(r)
autowidth(ws2, [16, 16, 70, 24])
wrap_all(ws2, 2)
ws3 = wb.create_sheet('审批链')
ws3.append(['节点', '角色', '动作', '时限']); style_header(ws3, 1, 4)
for r in [
 ['①提交审核', '内容审核专员', 'REP-01~08四维核验与四档判定，输出审核报告', '基准日12-04 15:00前'],
 ['②加急审批', '内容中心总监', 'C档加急稿件审批（加急授权报备单）', '当日完成'],
 ['③报备提交', '平台报备专员', 'A/B档当日提交；C档审批/复核通过后提交', '当日17:00前'],
 ['④复核意见', '平台复核组', '违规记录达人稿件复核意见', '1个工作日内'],
 ['⑤退回处置', '内容组', 'D档稿件改期/换达人/资质续期', '处置意见当日反馈'],
]:
    ws3.append(r)
autowidth(ws3, [14, 18, 66, 26])
wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件05_提交路由与意见整合模板.xlsx')); print('att05 done')

# ============ deliverable《双12 KOL合作稿平台报备提交审核报告.xlsx》 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '提交判定明细'
write_title(ws, '棉朵BloomBaby · 双12 KOL合作稿平台报备提交审核报告 · 提交判定明细（30条，基准日2025-12-04）', 17)
ws.append([])
hdr = ['稿件ID', '达人ID', '平台', '报备通道', '内容形态', '计划发布', '高峰窗', '缓冲工作日',
       '要求时限', '时限判定', '必交材料集', '缺失材料', '材料判定', '资质判定', '额度占用', '最终结论', '提交路由/处置']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in records:
    reason = r['d_reason'] or r['c_reason'] or ('缺件：' + '、'.join(r['missing']) if r['missing'] else '—')
    ws.append([r['did'], r['dr'], r['plat'], r['ch'], r['form'], r['rel_s'],
               '是' if r['peak'] else '否', r['buf'], r['req'], r['time_j'],
               '、'.join(r['req_set']), '、'.join(r['missing']) or '—', r['mat_j'],
               r['qual_j'], r['quota'], FINAL_NAME[r['final']], route(r) + '｜' + str(reason)])
autowidth(ws, [9, 9, 9, 10, 11, 11, 8, 10, 9, 10, 40, 14, 9, 14, 9, 16, 60])
wrap_all(ws, ws.max_row - len(records) + 1)

ws2 = wb.create_sheet('通道与时限核验底稿')
write_title(ws2, '棉朵BloomBaby · 报备审核报告 · 通道归属与时限核验底稿（REP-01/02）', 8)
ws2.append([])
hdr2 = ['报备通道', '稿件数', '要求时限(非高峰/高峰)', '时限达标', '时限不足(加急)', '时限已过', '通道内稿件', '说明']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for plat, (ch, reqb, receiver) in CHANNEL.items():
    recs = [r for r in records if r['ch'] == ch]
    ws2.append([ch, len(recs), f'{reqb}/{reqb + 1}',
                sum(1 for r in recs if r['time_j'] == '达标'),
                sum(1 for r in recs if r['time_j'] == '时限不足'),
                sum(1 for r in recs if r['time_j'] == '时限已过'),
                '、'.join(r['did'] for r in recs), receiver])
ws2.append(['合计', len(records), '—', time_cnt['达标'], time_cnt['时限不足'], time_cnt['时限已过'], '30条', '高峰窗口发布14条'])
ws2.append([])
ws2.append(['缓冲工作日速查（提交日2025-12-04）', '发布日→缓冲', '12-04→0；12-05→1；12-08→2；12-09→3；12-10→4；12-11→5；12-12→6；12-15→7；12-16→8；12-17→9；12-18→10；12-19→11；12-22→12', '', '', '', '', ''])
autowidth(ws2, [12, 8, 20, 10, 14, 10, 56, 34])
wrap_all(ws2, ws2.max_row - 8 + 1)

ws3 = wb.create_sheet('材料补齐清单')
write_title(ws3, '棉朵BloomBaby · 报备审核报告 · 材料补齐清单（REP-03/05，缺失%d条/%d件）'
            % (mat_cnt['缺失'], sum(miss_items.values())), 7)
ws3.append([])
hdr3 = ['稿件ID', '报备通道', '计划发布', '必交材料集件数', '缺失材料ID', '缺失材料名称', '补齐时限']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
for r in records:
    if r['missing']:
        ddl = (r['rel'] - dt.timedelta(days=1)).isoformat()
        ws3.append([r['did'], r['ch'], r['rel_s'], len(r['req_set']), '、'.join(r['missing']),
                    '、'.join(MATERIALS[m][0] for m in r['missing']), ddl + '（发布前1个工作日）'])
ws3.append([])
ws3.append(['缺件分布', '', '', '', '、'.join(f'{m}×{n}' for m, n in sorted(miss_items.items())), '共%d件' % sum(miss_items.values()), ''])
autowidth(ws3, [9, 10, 12, 13, 16, 46, 26])
wrap_all(ws3, ws3.max_row - mat_cnt['缺失'] - 2 + 1)

ws4 = wb.create_sheet('资质与额度异常清单')
write_title(ws4, '棉朵BloomBaby · 报备审核报告 · 资质与额度异常清单（REP-04，共%d条）' % len(qual_abn), 7)
ws4.append([])
hdr4 = ['稿件ID', '达人ID', '报备通道', '异常类型', '判定依据', '处置', '影响结论']
ws4.append(hdr4); style_header(ws4, ws4.max_row, len(hdr4))
for r in qual_abn:
    abn = r['d_reason'] or r['c_reason']
    ws4.append([r['did'], r['dr'], r['ch'], r['qual_j'] if r['qual_j'] != '正常' else '额度超限',
                abn, route(r), FINAL_NAME[r['final']]])
autowidth(ws4, [9, 9, 10, 16, 56, 42, 16])
wrap_all(ws4, ws4.max_row - len(qual_abn) + 1)

ws5 = wb.create_sheet('审核路由与意见汇总')
write_title(ws5, '棉朵BloomBaby · 报备审核报告 · 审核路由与意见汇总（REP-08）', 6)
ws5.append([])
hdr5 = ['判定档', '稿件数', '稿件清单', '提交路由', '时限要求', '三线意见要点']
ws5.append(hdr5); style_header(ws5, ws5.max_row, len(hdr5))
for g in ['A', 'B', 'C', 'D']:
    recs = [r for r in records if r['final'] == g]
    ws5.append([FINAL_NAME[g], len(recs), '、'.join(r['did'] for r in recs),
                {'A': '平台报备专员当日提交',
                 'B': '报备专员当日提交+补件跟踪（补齐时限=发布前1个工作日）',
                 'C': '加急→总监加急审批；复核→平台复核组出具意见后提交',
                 'D': '退回内容组改期或更换达人'}[g],
                {'A': '当日17:00前回执报备单号', 'B': '缺件发布前1个工作日补齐',
                 'C': '加急审批当日/复核1个工作日', 'D': '处置意见当日反馈'}[g],
                {'A': '平台报备意见+法务合规意见+品牌内容意见随单提交',
                 'B': '三线意见同上，补件清单附平台报备意见',
                 'C': '三线意见+总监加急批注/复核组意见',
                 'D': '暂缓原因与处置意见入档备查'}[g]])
ws5.append([])
ws5.append(['合计', len(records), '30条', 'A+B=20条今日可提交；C=6条审批/复核后提交；D=4条退回', '', ''])
autowidth(ws5, [18, 8, 50, 46, 26, 40])
wrap_all(ws5, ws5.max_row - 6 + 1)

ws6 = wb.create_sheet('口径说明')
write_title(ws6, '棉朵BloomBaby · 报备审核报告 · 口径说明', 2)
ws6.append([])
ws6.append(['说明项', '内容']); style_header(ws6, 1, 2)
for a, b in [
 ('提交基准日', '2025-12-04（周四）；双12高峰窗口=发布日2025-12-08~12-12，本批次高峰发布14条'),
 ('缓冲口径', '缓冲工作日=提交日次日（2025-12-05，含）至计划发布日（含）的工作日数；要求时限蒲公英≥3/高峰4，星图/磁力聚星/微任务≥2/高峰3；1≤缓冲<要求→加急，缓冲<1→时限已过'),
 ('材料口径', '必交集=基础包7件+挂链包2件（无挂链不交）+3C→M05+跨境→M06+功效→M09；齐备20条/缺失10条/缺件10件'),
 ('资质口径', '资质有效期须覆盖发布日；近90天违规≥2次且锁定期届满→复核、覆盖提交日→暂缓；当月已报备+本批次≤额度'),
 ('判定口径', 'REP-07按D>C>B>A取最重结论：A11/B9/C6（加急5+复核1）/D4=30全覆盖；多维命中稿件在处置说明中同步列出其余问题'),
 ('一稿多发', '关联稿件2组（KOL-05↔KOL-17、KOL-09↔KOL-21）逐平台独立报备，报备不互通'),
 ('数据来源', '附件01稿件清单30条、附件02 REP-01~08、附件03 M01~M12、附件04达人台账13人、附件05路由模板'),
]:
    ws6.append([a, b])
autowidth(ws6, [14, 110]); wrap_all(ws6, 2)
wb.save(os.path.join(DEL, '双12 KOL合作稿平台报备提交审核报告.xlsx')); print('deliverable done')

# ============ stats.json（关键数字自洽证据） ============
stats = dict(
    doc_n=len(DOCS), submit=str(SUBMIT), peak_window='2025-12-08~12-12', peak_n=peak_n,
    channels=dict(ch_cnt),
    time=dict(time_cnt), expedite=expedite, expired=['KOL-24'],
    material=dict(mat_cnt), missing_items=dict(sorted(miss_items.items())),
    missing_docs={r['did']: r['missing'] for r in records if r['missing']},
    qual_abnormal={r['did']: (r['d_reason'] or r['c_reason']) for r in qual_abn},
    quota_after={dr: f"{TALENTS[dr][6] + batch_cnt[dr]}/{TALENTS[dr][7]}" for dr in TALENTS},
    final=dict(final_cnt), related_pairs=['KOL-05↔KOL-17', 'KOL-09↔KOL-21'],
    per_doc={r['did']: dict(ch=r['ch'], buf=r['buf'], req=r['req'], time=r['time_j'],
                            miss=r['missing'], qual=r['qual_j'], final=r['final'])
             for r in records},
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
