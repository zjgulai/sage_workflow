#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037497003282219 发布商业内容：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby品牌内容中心「年货节品牌自播间」发布执行核验。
#   6场自播（L01~L06，2026-01-16/19/22/25/28/31 19:00-22:00），每场三阶段：
#   预告2条（开播前24~72h）+ 直播切片4条（开播后至下播后14h）+ 战报2条（下播后12~48h）。
#   48条发布计划（P-01~P-48）按 PC-001~010 做窗口/频控/授权/素材/标识/违禁词核验。
#   判定基准日 2026-01-12（发布计划冻结核验日）。
# 自包含：场次/计划/规则/授权台账/质检结果全部内联；
# 样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys, datetime as dt
from collections import Counter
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

ASOF = dt.date(2026, 1, 12)            # 判定基准日（发布计划冻结核验日）
CH = '抖音自播'                          # 发布渠道（品牌自播阵地）


def DT(s):
    return dt.datetime.strptime(s, '%Y-%m-%d %H:%M')


def fmt(t):
    return t.strftime('%Y-%m-%d %H:%M')


# ============ 自播场次表（附件01） ============
# (场次, 开播日, 开播, 下播, 主题, 主推品类)
SESSIONS = [
 ('L01', '2026-01-16', '19:00', '22:00', '年货节开幕·母婴囤货攻略场', '纸尿裤/喂养爆品'),
 ('L02', '2026-01-19', '19:00', '22:00', '奶粉辅食营养专场', '奶粉/辅食'),
 ('L03', '2026-01-22', '19:00', '22:00', '出行装备专场', '婴儿车/安全座椅'),
 ('L04', '2026-01-25', '19:00', '22:00', '寝居睡袋专场', '睡袋/床品'),
 ('L05', '2026-01-28', '19:00', '22:00', '洗护喂养专场', '洗护/餐具'),
 ('L06', '2026-01-31', '19:00', '22:00', '收官返场·囤货末班车', '全品类'),
]
SE = {s[0]: dict(date=s[1], start=DT(s[1] + ' ' + s[2]), end=DT(s[1] + ' ' + s[3]),
                 theme=s[4], cat=s[5]) for s in SESSIONS}

# ============ 授权台账（附件04） ============
# (授权ID, 授权对象/素材范围, 授权类型, 生效日, 失效日, 渠道范围, 备注)
AUTH = [
 ('AUTH-OWN', '品牌自有素材库（官方拍摄/自制）', '品牌自有', '2025-01-01', '2026-12-31', '全渠道', '免授权报备，长期有效'),
 ('AUTH-M1', '商用音乐曲库A（曲多多授权包）', '音乐', '2025-06-01', '2026-05-31', '全渠道', '年货节期间有效'),
 ('AUTH-M2', '商用音乐曲库B（年度曲库）', '音乐', '2025-01-01', '2025-12-31', '全渠道', '2026年起已失效，续费未签'),
 ('AUTH-F1', '商用字体授权（站酷字库）', '字体', '2025-03-01', '2026-02-28', '全渠道', '年货节期间有效'),
 ('AUTH-IMG-7', '供应商拍摄素材（B组实拍）', '拍摄素材', '2025-11-01', '2026-01-15', '抖音自播', '仅覆盖至年货节开幕前'),
 ('AUTH-KOL-1', '达人@小鹿妈妈 出镜素材授权', '达人出镜', '2025-12-01', '2026-03-31', '抖音自播+抖音投放', '年货节期间有效'),
 ('AUTH-KOL-2', '达人@奶爸测评 出镜素材授权', '达人出镜', '2026-01-20', '2026-04-30', '全渠道', '合同1月20日生效'),
 ('AUTH-KOL-3', '达人@桃妈优选 出镜素材授权', '达人出镜', '2025-09-01', '2026-01-20', '淘宝逛逛+抖音自播', '授权1月20日截止'),
 ('AUTH-CH', '站外分发素材授权（专供）', '素材分发', '2025-10-01', '2026-03-31', '微博/小红书', '渠道范围不含抖音自播'),
 ('AUTH-SHOP', '店铺号素材授权（旗舰店内容库）', '素材', '2025-08-01', '2026-07-31', '抖音自播', '年货节期间有效'),
]
AUTH_MAP = {a[0]: dict(obj=a[1], typ=a[2], beg=dt.date.fromisoformat(a[3]),
                       end=dt.date.fromisoformat(a[4]), ch=a[5], note=a[6]) for a in AUTH}

# ============ 违禁词表（附件05 第二sheet） ============
RED_WORDS = ['全网最低价', '最便宜', '全球第一', '治疗', '根治', '防过敏', '央视推荐', '100%有效']
HINT_WORDS = ['最后一天', '秒杀', '错过不再有', '薅羊毛', '闭眼入', '限量抢购']

# ============ 发布计划明细（附件02，48条=6场×8条） ============
# 基准排期：预告A=开播前48h，预告B=开播前31h，
#   切片a/b/c=开播后1h/2h/下播后40min，切片d=下播后11.5h，
#   战报A=下播后22h，战报B=下播后40h。
PHASE_OFF = [
 ('预告', '预告A', -48 * 60), ('预告', '预告B', -31 * 60),
 ('切片', '切片a', 60), ('切片', '切片b', 120), ('切片', '切片c', 22 * 60 + 40 - 19 * 60),  # 22:40
 ('切片', '切片d', 14 * 60 + 30),  # 下播后11.5h = 开播后870min
 ('战报', '战报A', 25 * 60), ('战报', '战报B', 43 * 60),  # 下播后22h/40h
]
TITLES = {
 ('预告', '预告A'): '【预告】{theme}｜{cat}囤货开抢，锁定1月{d}日19点自播间',
 ('预告', '预告B'): '【预告】{theme}｜年货节专属券已就位，明晚19点见',
 ('切片', '切片a'): '【切片】{theme}｜开场机制讲透，这波福利别错过',
 ('切片', '切片b'): '【切片】{theme}｜主推款实测讲解高光时刻',
 ('切片', '切片c'): '【切片】{theme}｜下播前最后一波福利回顾',
 ('切片', '切片d'): '【切片】{theme}｜主播答疑精选，常见问题一次说清',
 ('战报', '战报A'): '【战报】{theme}｜首场战报出炉，感谢每一位宝妈',
 ('战报', '战报B'): '【战报】{theme}｜数据复盘：这些爆品被抢空',
}

# 覆盖项（埋入的违规与提示项）：
# time=拟发布时间覆盖; auth=授权ID覆盖; kol=达人出镜; res=分辨率; wm=水印;
# red=红线词命中; hint=提示词命中; nolabel=缺广告标识; tip=质检提示项
OVR = {
 'P-01': dict(time='2026-01-12 19:00', auth='AUTH-IMG-7'),          # 预告早于72h窗口 → P1
 'P-05': dict(auth='AUTH-M2'),                                       # 音乐授权已失效 → P0
 'P-07': dict(tip='战报GMV未标注统计区间口径'),                        # → P2
 'P-10': dict(time='2026-01-19 02:00'),                              # 预告晚于24h窗口（开播前17h）→ P1
 'P-11': dict(auth='AUTH-KOL-2', kol='奶爸测评'),                     # 达人授权未生效 → P1
 'P-13': dict(red='全网最低价', wm='有'),                             # 红线词 → P0（叠加水印P1，取最高档）
 'P-14': dict(time='2026-01-20 14:00'),                              # 切片迟于下播后14h（16h）→ P1
 'P-20': dict(auth='AUTH-KOL-3', kol='桃妈优选'),                     # 达人授权已过期 → P0
 'P-22': dict(tip='字幕错别字1处（"守护"误为"守户"）'),                 # → P2
 'P-26': dict(nolabel=True),                                         # 商业内容缺广告标识 → P0
 'P-30': dict(time='2026-01-25 23:30', tip='话题标签遗漏建议补充'),    # 同日第4条切片 → P1（叠加P2提示项）
 'P-32': dict(time='2026-01-28 08:00'),                              # 战报迟于48h窗口（58h）→ P1
 'P-36': dict(time='2026-01-28 20:20'),                              # 与上一条间隔20min<40 → P1
 'P-37': dict(auth='AUTH-CH', res='720p'),                           # 授权渠道不含抖音自播 → P0（叠加720p P1）
 'P-38': dict(tip='封面风格与场次主题不一致'),                          # → P2
 'P-40': dict(time='2026-01-29 08:00'),                              # 战报早于12h窗口（10h）→ P1
 'P-42': dict(res='720p'),                                           # 分辨率不达标 → P1
 'P-44': dict(red='治疗'),                                           # 红线词（医疗宣称"治疗湿疹"）→ P0
 'P-45': dict(tip='BGM音量偏高，建议压低20%'),                          # → P2
 'P-47': dict(hint='最后一天'),                                       # 提示词命中 → P1
}
# 有效授权/达人点缀（不引入违规）
AUTH_PICK = {
 'P-02': 'AUTH-M1', 'P-04': 'AUTH-SHOP', 'P-06': 'AUTH-F1', 'P-08': 'AUTH-F1',
 'P-09': 'AUTH-M1', 'P-15': 'AUTH-F1', 'P-16': 'AUTH-F1', 'P-17': 'AUTH-M1',
 'P-23': 'AUTH-F1', 'P-24': 'AUTH-F1', 'P-25': 'AUTH-M1', 'P-31': 'AUTH-F1',
 'P-33': 'AUTH-M1', 'P-39': 'AUTH-F1', 'P-41': 'AUTH-M1', 'P-46': 'AUTH-SHOP',
 'P-48': 'AUTH-F1',
}
KOL_VALID = {'P-03': '小鹿妈妈', 'P-19': '小鹿妈妈', 'P-35': '小鹿妈妈'}   # AUTH-KOL-1 有效

DUR = {'预告': 30, '切片': 55, '战报': 60}   # 素材时长（秒），均在PC-007区间内

items = []
idx = 0
for sid, d, t1, t2, theme, cat in SESSIONS:
    se = SE[sid]
    day = int(d[8:10])
    for phase, tag, off in PHASE_OFF:
        idx += 1
        pid = f'P-{idx:02d}'
        t = se['start'] + dt.timedelta(minutes=off)
        o = OVR.get(pid, {})
        if 'time' in o:
            t = DT(o['time'])
        kol = o.get('kol') or (KOL_VALID.get(pid) or '无')
        auth = o.get('auth') or ('AUTH-KOL-1' if pid in KOL_VALID else AUTH_PICK.get(pid, 'AUTH-OWN'))
        items.append(dict(
            pid=pid, sid=sid, phase=phase, tag=tag, sched=t,
            title=TITLES[(phase, tag)].format(theme=theme, cat=cat, d=day),
            mid=f'M-{idx:02d}', auth=auth,
            anchor='是',                       # 全部含商品锚点=商业内容
            res=o.get('res', '1080p'), wm=o.get('wm', '无'), dur=DUR[phase],
            red=o.get('red'), hint=o.get('hint'), nolabel=bool(o.get('nolabel')),
            kol=kol, tip=o.get('tip', '')))

# ============ 判定实现（与附件03 PC-001~010 一致） ============
LV = {'P0': 3, 'P1': 2, 'P2': 1, '通过': 0}
DUR_RANGE = {'预告': (15, 60), '切片': (20, 180), '战报': (15, 120)}

for it in items:
    hits = []                                   # (rule, vtype, level, detail, action)
    se = SE[it['sid']]
    t, pub_d = it['sched'], it['sched'].date()
    hrs_start = (t - se['start']).total_seconds() / 3600
    hrs_end = (t - se['end']).total_seconds() / 3600
    # ---- 阶段窗口 PC-001/002/003 ----
    if it['phase'] == '预告':
        h = -hrs_start
        if h > 72 or h < 24:
            hits.append(('PC-001', '预告窗口外发布', 'P1',
                         f'拟发布距开播{h:.0f}h（要求24~72h）',
                         '改期至开播前24~72h窗口内最近时点'))
    elif it['phase'] == '切片':
        if t < se['start'] or hrs_end > 14:
            hits.append(('PC-002', '切片窗口外发布', 'P1',
                         f'拟发布距下播{hrs_end:.1f}h（要求开播后至下播后14h内）',
                         '改期至下播后14h窗口内'))
    else:
        if hrs_end < 12 or hrs_end > 48:
            hits.append(('PC-003', '战报窗口外发布', 'P1',
                         f'拟发布距下播{hrs_end:.1f}h（要求12~48h）',
                         '改期至下播后12~48h窗口内'))
    # ---- 授权 PC-006 ----
    a = AUTH_MAP[it['auth']]
    if CH not in a['ch'] and a['ch'] != '全渠道':
        hits.append(('PC-006', '授权渠道不匹配', 'P0',
                     f"{it['auth']}渠道范围={a['ch']}，不含{CH}",
                     '更换渠道范围内素材/授权，或撤项'))
    elif pub_d > a['end']:
        hits.append(('PC-006', '授权已过期', 'P0',
                     f"{it['auth']}（{a['typ']}）失效日{a['end']}早于发布日{pub_d}",
                     '更换有效授权素材，或完成续约后重新报审'))
    elif pub_d < a['beg']:
        hits.append(('PC-006', '授权未生效', 'P1',
                     f"{it['auth']}（{a['typ']}）生效日{a['beg']}晚于发布日{pub_d}",
                     '改期至授权生效后且阶段窗口内，或更换已生效素材'))
    # 达人出镜须为达人出镜授权（PC-008②：无有效达人授权按PC-006判）
    if it['kol'] != '无' and a['typ'] != '达人出镜':
        hits.append(('PC-008', '达人出镜无有效授权', 'P0',
                     f"素材含达人{it['kol']}出镜但{it['auth']}类型={a['typ']}",
                     '补达人出镜授权或更换素材'))
    # ---- 素材硬指标 PC-007 ----
    lo, hi = DUR_RANGE[it['phase']]
    qbad = []
    if it['res'] != '1080p':
        qbad.append(f"分辨率{it['res']}<1080p")
    if not (lo <= it['dur'] <= hi):
        qbad.append(f"时长{it['dur']}s不在{lo}~{hi}s区间")
    if it['wm'] == '有':
        qbad.append('带第三方平台水印')
    if qbad:
        hits.append(('PC-007', '素材硬指标不达标', 'P1', '；'.join(qbad),
                     '更换达标素材或重新导出'))
    # ---- 广告标识 PC-008① ----
    if it['nolabel']:
        hits.append(('PC-008', '商业内容缺广告标识', 'P0',
                     '含商品锚点但未带"广告"字样/平台广告标星',
                     '补标广告标识或撤项，未补前禁止发布'))
    # ---- 违禁词 PC-009 ----
    if it['red']:
        hits.append(('PC-009', '红线违禁词命中', 'P0',
                     f"文案/字幕命中红线词「{it['red']}」",
                     '更换素材或重写文案后重新报审'))
    elif it['hint']:
        hits.append(('PC-009', '提示词命中', 'P1',
                     f"文案/字幕命中提示词「{it['hint']}」",
                     '改写为合规表述后复检'))
    it['hits'] = hits

# ---- 频控 PC-004/005（基于全部拟发布计划，含P0项占坑） ----
by_day = {}
for it in items:
    by_day.setdefault(it['sched'].date(), []).append(it)
for d, lst in sorted(by_day.items()):
    lst.sort(key=lambda x: x['sched'])
    pc = Counter(x['phase'] for x in lst)
    for ph, n in pc.items():
        if n > 3:
            over = [x for x in lst if x['phase'] == ph][3:]     # 第4条起判
            for x in over:
                x['hits'].append(('PC-004', '同阶段单日频控超限', 'P1',
                                  f'{d}当日{ph}类共{n}条>3条，本条为当日{ph}第4条起',
                                  '顺延改期至次个工作日窗口内'))
    if len(lst) > 4:
        over = lst[4:]
        for x in over:
            x['hits'].append(('PC-004', '单日总量频控超限', 'P1',
                              f'{d}当日发布共{len(lst)}条>4条',
                              '顺延改期至次个工作日窗口内'))
    for prev, cur in zip(lst, lst[1:]):
        gap = (cur['sched'] - prev['sched']).total_seconds() / 60
        if gap < 40:
            cur['hits'].append(('PC-005', '发布间隔不足40分钟', 'P1',
                                f'与上一条{prev["pid"]}间隔{gap:.0f}min<40min',
                                '顺延至满足间隔时点'))

# ---- 汇总判定 ----
for it in items:
    it['level'] = max((LV[h[2]] for h in it['hits']), default=0)
    it['verdict'] = {3: 'P0禁止发布', 2: 'P1须整改', 1: 'P2提示', 0: '通过'}[it['level']]
    if not it['hits'] and it['tip']:
        it['hits'].append(('', '质检提示项', 'P2', it['tip'], '建议优化后发布（不阻断）'))
        it['level'] = 1
        it['verdict'] = 'P2提示'
    elif it['hits'] and it['tip']:
        it['hits'].append(('', '质检提示项', 'P2', it['tip'], '建议优化（不提高档位）'))

vc = Counter(it['verdict'] for it in items)
ph_c = {ph: Counter(it['verdict'] for it in items if it['phase'] == ph)
        for ph in ('预告', '切片', '战报')}
vt_c = Counter(h[1] for it in items for h in it['hits'] if h[2] in ('P0', 'P1'))
p0s = [it['pid'] for it in items if it['verdict'] == 'P0禁止发布']
p1s = [it['pid'] for it in items if it['verdict'] == 'P1须整改']
p2s = [it['pid'] for it in items if it['verdict'] == 'P2提示']
print('verdicts:', dict(vc), '| P0:', p0s, '| P1:', p1s, '| P2:', p2s)
print('by phase:', {k: dict(v) for k, v in ph_c.items()})
assert vc['P0禁止发布'] == 6 and vc['P1须整改'] == 10 and vc['P2提示'] == 4 and vc['通过'] == 28, dict(vc)

FIX = {  # P1建议改期/整改目标（写入交付物P1清单）
 'P-01': '改期至2026-01-14 19:00（开播前48h，预告窗口内）',
 'P-10': '改期至2026-01-18 12:00（开播前31h，预告窗口内）',
 'P-11': '改期至2026-01-20 09:00~12:00（授权生效且切片窗口内），或更换AUTH-OWN素材',
 'P-14': '改期至2026-01-20 10:00前（下播后14h窗口内）',
 'P-30': '顺延至2026-01-26 09:30（次个工作日切片窗口内，当日切片数降至3）',
 'P-32': '改期至2026-01-27 10:00（下播后36h，战报窗口内）',
 'P-36': '顺延至2026-01-28 20:40（与P-35间隔40min）',
 'P-40': '改期至2026-01-29 10:00后（下播后12h起）',
 'P-42': '更换1080p重导出素材后按原排期发布',
 'P-47': '改写文案「最后一天」为合规表述后复检，复检通过可按2026-02-01 20:00发布',
}

# ============ 附件01 年货节自播场次表 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '自播场次表'
write_title(ws, '棉朵BloomBaby · 附件01 年货节品牌自播场次表（抖音自播阵地，发布计划冻结版2026-01-12）', 7)
ws.append([])
hdr = ['场次编号', '开播日期', '开播时间', '下播时间', '场次主题', '主推品类', '三阶段窗口（预告/切片/战报）']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for sid, d, t1, t2, theme, cat in SESSIONS:
    se = SE[sid]
    win = (f"预告：{d} 19:00前24~72h｜切片：开播后~{(se['end'] + dt.timedelta(hours=14)).strftime('%m-%d %H:%M')}｜"
           f"战报：{(se['end'] + dt.timedelta(hours=12)).strftime('%m-%d %H:%M')}~{(se['end'] + dt.timedelta(hours=48)).strftime('%m-%d %H:%M')}")
    ws.append([sid, d, t1, t2, theme, cat, win])
autowidth(ws, [10, 12, 10, 10, 30, 18, 76]); wrap_all(ws, ws.max_row - 6 + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('发布阵地', '抖音「棉朵BloomBaby官方旗舰店」品牌自播间（渠道=抖音自播），年货节档期2026-01-16~02-01'),
 ('三阶段口径', '每场直播按预告（开播前24~72h）→直播切片（开播后至下播后14h）→战报复盘（下播后12~48h）三阶段发布商业内容'),
 ('判定基准日', '2026-01-12发布计划冻结核验日，距首场开播（01-16 19:00）4天'),
]:
    ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_年货节自播场次表.xlsx')); print('att01 done')

# ============ 附件02 内容发布计划明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '发布计划明细'
write_title(ws, '棉朵BloomBaby · 附件02 年货节自播间商业内容发布计划明细（48条=6场×预告2/切片4/战报2，冻结版2026-01-12）', 9)
ws.append([])
hdr = ['内容ID', '关联场次', '阶段', '内容位', '拟发布时间', '内容标题', '关联素材ID', '授权ID', '含商品锚点（商业内容）']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for it in items:
    ws.append([it['pid'], it['sid'], it['phase'], it['tag'], fmt(it['sched']),
               it['title'], it['mid'], it['auth'], it['anchor']])
autowidth(ws, [9, 9, 7, 8, 17, 60, 11, 12, 18]); wrap_all(ws, ws.max_row - 48 + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('拟发布时间口径', '发布执行系统排期时间（冻结版），窗口/频控判定均以本列为准（PC-010③）'),
 ('内容位', '预告A/预告B=开播前两波预告；切片a~d=直播中与下播后切片；战报A/战报B=下播后两波战报复盘'),
 ('商业内容', '本批48条均含商品锚点/挂车，属商业内容，适用PC-008广告标识要求'),
]:
    ws2.append([a, b])
autowidth(ws2, [18, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_内容发布计划明细.xlsx')); print('att02 done')

# ============ 附件03 发布节奏与核验规则（PC-001~010） ============
RULES = [
 ('PC-001', '预告发布窗口',
  '预告内容须在关联场次开播前24小时至72小时内发布（含边界）。早于72小时或晚于24小时均判P1，处置=改期至开播前24~72h窗口内最近时点。',
  '附件02拟发布时间+附件01开播时间'),
 ('PC-002', '切片发布窗口',
  '直播切片须在关联场次开播后至下播后14小时内发布。超出窗口判P1，处置=改期至下播后14h窗口内。',
  '附件02拟发布时间+附件01开播/下播时间'),
 ('PC-003', '战报发布窗口',
  '战报复盘内容须在关联场次下播后12小时至48小时内发布（含边界）。早于12小时或晚于48小时判P1，处置=改期至战报窗口内。',
  '附件02拟发布时间+附件01下播时间'),
 ('PC-004', '发布频控（单日）',
  '品牌自播阵地同一自然日发布总量≤4条；同一阶段内容同一自然日发布≤3条。超限条数按当日该阶段（或当日）发布时间最晚者起判P1，处置=顺延改期至次个工作日窗口内。频控计数覆盖全部拟发布计划（含P0项仍占排期坑位）。',
  '附件02拟发布时间按自然日分组'),
 ('PC-005', '发布间隔',
  '同一自然日内相邻两条发布间隔须≥40分钟。不足者后一条判P1，处置=顺延至满足间隔时点。',
  '附件02拟发布时间同日排序'),
 ('PC-006', '授权有效性',
  '素材授权有效期须覆盖拟发布日（生效日≤发布日≤失效日），且授权渠道范围须含「抖音自播」。授权已过期或渠道范围不含抖音自播→P0；授权生效日晚于发布日（未生效）→P1，处置=改期至授权生效后且阶段窗口内，或更换已生效素材。',
  '附件02授权ID+附件04台账有效期/渠道范围'),
 ('PC-007', '素材硬指标',
  '分辨率≥1080p；预告时长15~60秒、切片20~180秒、战报15~120秒；不得带第三方平台水印。任一不达标→P1，处置=更换达标素材或重新导出。',
  '附件05素材质检结果'),
 ('PC-008', '广告标识与达人出镜',
  '①含商品锚点的商业内容须带"广告"字样或平台广告标星，缺标识→P0，处置=补标广告标识或撤项；②切片含达人出镜素材须关联有效的"达人出镜"类型授权，无有效达人授权按PC-006口径判定。',
  '附件05广告标识/达人出镜列+附件04授权类型'),
 ('PC-009', '违禁词',
  '素材文案/字幕命中附件05红线词表→P0，处置=更换素材或重写文案后重新报审；命中提示词表→P1，处置=改写为合规表述后复检。',
  '附件05违禁词命中列+违禁词表'),
 ('PC-010', '判定口径与交付',
  '①一条内容命中多条规则取最高档（P0>P1>P2>通过）；②P0=禁止按当前计划发布（须换素材/补授权/撤项），P1=须整改或改期后方可发布，P2=提示性优化可发布，通过=按计划发布；③窗口/频控判定以附件02拟发布时间为准；④质检提示项仅作P2标记，不提高既有档位；⑤汇总统计=四档计数+三阶段分布+违规类型分布，计数须与明细一致。',
  '本规则+全部附件'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核验规则'
write_title(ws, '棉朵BloomBaby · 附件03 自播间商业内容发布节奏与核验规则（PC-001~PC-010，品牌内容中心2026-01-12版）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '规则内容', '判定依据']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RULES:
    ws.append(list(r))
autowidth(ws, [10, 20, 110, 34]); wrap_all(ws, ws.max_row - 10 + 1)
ws2 = wb.create_sheet('适用范围')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('适用对象', '年货节自播间全部48条商业内容发布计划（附件02），渠道=抖音自播'),
 ('判定顺序', '阶段窗口（PC-001~003）→频控（PC-004/005）→授权（PC-006/008②）→素材（PC-007）→标识（PC-008①）→违禁词（PC-009）→取最高档（PC-010）'),
]:
    ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_发布节奏与核验规则.xlsx')); print('att03 done')

# ============ 附件04 素材授权台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '授权台账'
write_title(ws, '棉朵BloomBaby · 附件04 素材授权台账（截至2026-01-12，品牌内容中心登记）', 7)
ws.append([])
hdr = ['授权ID', '授权对象/素材范围', '授权类型', '生效日', '失效日', '渠道范围', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in AUTH:
    ws.append(list(r))
autowidth(ws, [12, 34, 10, 12, 12, 20, 34]); wrap_all(ws, ws.max_row - len(AUTH) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('有效期口径', '发布日须落在生效日~失效日闭区间内；发布日>失效日=已过期（P0），发布日<生效日=未生效（P1）'),
 ('渠道口径', '渠道范围=全渠道视为含抖音自播；枚举渠道未含「抖音自播」→P0（PC-006）'),
 ('达人出镜', '切片含达人出镜素材须关联「达人出镜」类型授权并满足有效期与渠道口径（PC-008②）'),
]:
    ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_素材授权台账.xlsx')); print('att04 done')

# ============ 附件05 素材质检与违禁词结果 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '素材质检结果'
write_title(ws, '棉朵BloomBaby · 附件05 素材质检结果（48条素材，质检组2026-01-11出具）', 10)
ws.append([])
hdr = ['素材ID', '对应内容ID', '素材类型', '分辨率', '时长(秒)', '第三方平台水印',
       '违禁词命中', '广告标识', '达人出镜', '质检提示项']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for it in items:
    word = '无'
    if it['red']:
        word = f'红线：{it["red"]}'
    elif it['hint']:
        word = f'提示词：{it["hint"]}'
    ws.append([it['mid'], it['pid'], {'预告': '预告视频', '切片': '直播切片', '战报': '战报视频'}[it['phase']],
               it['res'], it['dur'], it['wm'], word,
               '无' if it['nolabel'] else '有', it['kol'], it['tip'] or '—'])
autowidth(ws, [10, 10, 10, 9, 9, 14, 18, 9, 11, 40]); wrap_all(ws, ws.max_row - 48 + 1)
ws2 = wb.create_sheet('违禁词表')
write_title(ws2, '违禁词表（母婴商业内容发布适用，品牌合规2025-12版）', 3)
ws2.append([])
ws2.append(['级别', '违禁词', '判定']); style_header(ws2, ws2.max_row, 3)
for w in RED_WORDS:
    ws2.append(['红线词', w, '命中→P0禁止发布（PC-009）'])
for w in HINT_WORDS:
    ws2.append(['提示词', w, '命中→P1改写后复检（PC-009）'])
autowidth(ws2, [10, 18, 40]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_素材质检与违禁词结果.xlsx')); print('att05 done')

# ============ deliverable《年货节自播间商业内容发布执行核验报告.xlsx》 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '执行结论总览'
write_title(ws, '棉朵BloomBaby · 年货节自播间商业内容发布执行核验报告 · 结论总览（基准日2026-01-12，依据PC-001~010）', 6)
ws.append([])
hdr = ['统计维度', '分类', '条数', '占比', '明细定位', '处置要求']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
N = len(items)
rows = [
 ['四档判定', 'P0禁止发布', vc['P0禁止发布'], f"{vc['P0禁止发布']}/{N}={vc['P0禁止发布']/N*100:.1f}%", '、'.join(p0s), '禁止按当前计划发布：换素材/补授权/撤项'],
 ['四档判定', 'P1须整改', vc['P1须整改'], f"{vc['P1须整改']}/{N}={vc['P1须整改']/N*100:.1f}%", '、'.join(p1s), '按P1清单整改或改期后复检发布'],
 ['四档判定', 'P2提示', vc['P2提示'], f"{vc['P2提示']}/{N}={vc['P2提示']/N*100:.1f}%", '、'.join(p2s), '建议优化后发布，不阻断'],
 ['四档判定', '通过', vc['通过'], f"{vc['通过']}/{N}={vc['通过']/N*100:.1f}%", '其余28条', '按附件02排期发布'],
]
for ph in ('预告', '切片', '战报'):
    c = ph_c[ph]
    for k in ('P0禁止发布', 'P1须整改', 'P2提示', '通过'):
        if c.get(k):
            rows.append([f'三阶段-{ph}', k, c[k], f'{c[k]}/12' if ph != '切片' else f'{c[k]}/24',
                         '、'.join(it['pid'] for it in items if it['phase'] == ph and it['verdict'] == k), '见逐条明细'])
for r in rows:
    ws.append(r)
autowidth(ws, [14, 12, 8, 12, 60, 44]); wrap_all(ws, ws.max_row - len(rows) + 1)

ws = wb.create_sheet('逐条核验明细')
write_title(ws, '逐条核验明细（48条全量；多违规取最高档，质检提示项不提高档位）', 10)
ws.append([])
hdr = ['内容ID', '场次', '阶段', '拟发布时间', '素材ID', '授权ID', '命中规则', '违规类型', '判定', '处置要求']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for it in items:
    rules = '；'.join(f"{h[0]} {h[1]}（{h[3]}）" if h[0] else h[3] for h in it['hits']) or '—'
    vt = '；'.join(dict.fromkeys(h[1] for h in it['hits'])) or '—'
    act = '；'.join(dict.fromkeys(h[4] for h in it['hits'] if h[2] == it['verdict'][:2])) or '按计划发布'
    ws.append([it['pid'], it['sid'], it['phase'], fmt(it['sched']), it['mid'], it['auth'],
               rules, vt, it['verdict'], act])
autowidth(ws, [9, 7, 7, 17, 9, 12, 60, 26, 12, 40]); wrap_all(ws, ws.max_row - 48 + 1)

ws = wb.create_sheet('P0禁止发布清单')
write_title(ws, 'P0禁止发布清单（6条：授权失效2/渠道不匹配1/红线违禁词2/缺广告标识1）', 6)
ws.append([])
hdr = ['内容ID', '场次/阶段', '拟发布时间', '违规类型', '判定依据', '处置要求']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
P0FIX = {
 'P-05': 'AUTH-M2曲库授权2025-12-31已失效：更换AUTH-OWN/AUTH-M1素材或完成曲库续费后重新报审',
 'P-13': '字幕命中红线词「全网最低价」且带第三方水印：重写文案+换素材后重新报审',
 'P-20': '达人@桃妈优选出镜授权2026-01-20已截止：撤换该达人切片或取得续授权',
 'P-26': '含商品锚点但无广告标识：补标"广告"字样/平台标星后方可排期',
 'P-37': 'AUTH-CH授权渠道仅微博/小红书不含抖音自播：更换AUTH-OWN/AUTH-SHOP素材',
 'P-44': '字幕命中红线词「治疗」（"治疗湿疹"医疗宣称）：换素材或重写文案后重新报审',
}
for pid in p0s:
    it = next(x for x in items if x['pid'] == pid)
    top = [h for h in it['hits'] if h[2] == 'P0']
    ws.append([pid, f"{it['sid']}/{it['phase']}{it['tag'][-1]}", fmt(it['sched']),
               '；'.join(h[1] for h in top),
               '；'.join(f"{h[0]}：{h[3]}" for h in top), P0FIX[pid]])
autowidth(ws, [9, 13, 17, 30, 60, 60]); wrap_all(ws, ws.max_row - 6 + 1)

ws = wb.create_sheet('P1整改与改期清单')
write_title(ws, 'P1整改与改期清单（10条：窗口外5/频控2/授权未生效1/素材指标1/提示词1）', 6)
ws.append([])
hdr = ['内容ID', '场次/阶段', '拟发布时间', '违规类型', '命中规则明细', '建议整改/改期目标']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for pid in p1s:
    it = next(x for x in items if x['pid'] == pid)
    top = [h for h in it['hits'] if h[2] == 'P1']
    ws.append([pid, f"{it['sid']}/{it['phase']}{it['tag'][-1]}", fmt(it['sched']),
               '；'.join(h[1] for h in top),
               '；'.join(f"{h[0]}：{h[3]}" for h in top), FIX[pid]])
autowidth(ws, [9, 13, 17, 30, 60, 56]); wrap_all(ws, ws.max_row - 10 + 1)

ws = wb.create_sheet('P2提示优化清单')
write_title(ws, 'P2提示优化清单（4条，可发布但建议优化）', 5)
ws.append([])
hdr = ['内容ID', '场次/阶段', '拟发布时间', '提示项', '建议']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for pid in p2s:
    it = next(x for x in items if x['pid'] == pid)
    tip = [h for h in it['hits'] if h[2] == 'P2']
    ws.append([pid, f"{it['sid']}/{it['phase']}{it['tag'][-1]}", fmt(it['sched']),
               '；'.join(h[3] for h in tip), '发布前修正提示项，可不阻断排期'])
autowidth(ws, [9, 13, 17, 44, 36]); wrap_all(ws, ws.max_row - 4 + 1)

ws = wb.create_sheet('汇总统计')
write_title(ws, '汇总统计（PC-010⑤：计数与明细一致）', 3)
ws.append([])
hdr = ['统计项', '数值', '口径']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
summ = [
 ['发布计划总数', 48, '附件02全部（6场×预告2/切片4/战报2）'],
 ['P0禁止发布', vc['P0禁止发布'], '授权已过期2（P-05/P-20）+渠道不匹配1（P-37）+红线词2（P-13/P-44）+缺广告标识1（P-26）'],
 ['P1须整改', vc['P1须整改'], '窗口外5（P-01/P-10/P-14/P-32/P-40）+频控2（P-30/P-36）+授权未生效1（P-11）+素材指标1（P-42）+提示词1（P-47）'],
 ['P2提示', vc['P2提示'], '质检提示项4（P-07/P-22/P-38/P-45；P-30提示项不提高其P1档）'],
 ['通过', vc['通过'], '其余28条按计划发布'],
 ['预告阶段', '12条', 'P0=1（P-26）/P1=3（P-01/P-10/P-42）/通过8'],
 ['切片阶段', '24条', 'P0=5（P-05/P-13/P-20/P-37/P-44）/P1=4（P-11/P-14/P-30/P-36）/P2=3（P-22/P-38/P-45）/通过12'],
 ['战报阶段', '12条', 'P1=3（P-32/P-40/P-47）/P2=1（P-07）/通过8'],
 ['窗口违规', 5, 'PC-001×2（P-01早96h、P-10晚17h）+PC-002×1（P-14迟16h）+PC-003×2（P-32迟58h、P-40早10h）'],
 ['频控违规', 2, 'PC-004同阶段单日>3（P-30）+PC-005间隔<40min（P-36）'],
 ['授权违规', 4, '已过期P0×2（P-05/P-20）+渠道不匹配P0×1（P-37）+未生效P1×1（P-11）'],
 ['素材硬指标', 1, 'P-42分辨率720p（P-37/P-13素材项被P0吸收不另计）'],
 ['标识与违禁词', 4, '缺广告标识P0×1（P-26）+红线词P0×2（P-13/P-44）+提示词P1×1（P-47）'],
 ['年货节开幕距基准日', (dt.date(2026, 1, 16) - ASOF).days, 'P0/P1须在首场开播前闭环，战报类可延至对应场次后窗口内'],
]
for r in summ:
    ws.append(r)
autowidth(ws, [20, 12, 96]); wrap_all(ws, ws.max_row - len(summ) + 1)
wb.save(os.path.join(DEL, '年货节自播间商业内容发布执行核验报告.xlsx')); print('deliverable done')

# ============ stats.json（关键数字自洽证据） ============
stats = dict(
    asof=str(ASOF), sessions={s[0]: dict(date=s[1], theme=s[4]) for s in SESSIONS},
    total=N, verdict_counts=dict(vc),
    by_phase={k: dict(v) for k, v in ph_c.items()},
    p0=p0s, p1=p1s, p2=p2s,
    hits={it['pid']: [[h[0], h[1], h[2], h[3]] for h in it['hits']] for it in items if it['hits']},
    day_load={str(d): [x['pid'] for x in lst] for d, lst in by_day.items()},
    fix=FIX,
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
