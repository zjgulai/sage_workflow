#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037498102239012 · 消费者与数据合规工作流/核验用户授权状态
场景：双12 营销活动授权核验——短信/App推送/包裹卡三渠道授权台账交叉比对
生成：
  attachments/附件01_会员营销授权主台账.xlsx（130条会员）
  attachments/附件02_渠道侧落地名单导出.xlsx（130条会员行+6条孤儿名单行）
  attachments/附件03_退订投诉与特殊事件流水.xlsx（21条）
  attachments/附件04_三渠道授权核验规则.xlsx（AUTH-RULE-001~008）
  attachments/附件05_双12触达计划与渠道规格.xlsx（2表）
  deliverables/双12三渠道营销授权核验报告.xlsx（5表）
  tmp/stats.json（数字自洽证据）
基准日：2025-12-01；双12大促 2025-12-10~12-14，触达启动 2025-12-08
"""
import json
from pathlib import Path
from datetime import date, timedelta
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from collections import Counter

ROOT = Path(__file__).resolve().parent.parent
ATT = ROOT / 'attachments'; DEL = ROOT / 'deliverables'; TMP = ROOT / 'tmp'
for d in (ATT, DEL, TMP):
    d.mkdir(parents=True, exist_ok=True)
BASE = date(2025, 12, 1)
CUTOFF24 = date(2023, 12, 1)  # 同意时间<2023-12-01 → >24个月，禁+时效复核
VALID_VER = 'v2025.09'
CHS = ['短信', '推送', '包裹卡']

def iso(x):
    return x.isoformat()

# ================= 场景定义 =================
# code, count, sms(状态,版本,时间档,渠道侧), push(...), pkg(...), minor, extra
R = 'recent'; OLD = 'oldver'; ST = 'stale'
SCEN = [
    # --- S 正常组：台账与渠道侧一致，无异常 ---
    ('S-ALL3',   26, dict(sms=('同意', VALID_VER, R, '订阅中'),     push=('同意', VALID_VER, R, '白名单在线'), pkg=('同意', VALID_VER, R, '随单名单在列'))),
    ('S-SMSPUSH',12, dict(sms=('同意', VALID_VER, R, '订阅中'),     push=('同意', VALID_VER, R, '白名单在线'), pkg=('未授权', '—', '—', '不在随单名单'))),
    ('S-SMSPKG', 10, dict(sms=('同意', VALID_VER, R, '订阅中'),     push=('未授权', '—', '—', '未绑定设备'),  pkg=('同意', VALID_VER, R, '随单名单在列'))),
    ('S-PUSHPKG', 6, dict(sms=('未授权', '—', '—', '未入名单'),     push=('同意', VALID_VER, R, '白名单在线'), pkg=('同意', VALID_VER, R, '随单名单在列'))),
    ('S-SMSONLY',10, dict(sms=('同意', VALID_VER, R, '订阅中'),     push=('未授权', '—', '—', '未开启授权'),   pkg=('未授权', '—', '—', '不在随单名单'))),
    ('S-PUSHONLY',5, dict(sms=('未授权', '—', '—', '未入名单'),     push=('同意', VALID_VER, R, '白名单在线'), pkg=('未授权', '—', '—', '不在随单名单'))),
    ('S-PKGONLY', 5, dict(sms=('未授权', '—', '—', '未入名单'),     push=('未授权', '—', '—', '未开启授权'),   pkg=('同意', VALID_VER, R, '随单名单在列'))),
    # --- B 异常组 ---
    ('B-STOP',    8, dict(sms=('同意', VALID_VER, R, '已退订STOP'), push=('未授权', '—', '—', '未绑定设备'),  pkg=('未授权', '—', '—', '不在随单名单'))),   # 台账滞后(短信)
    ('B-GAP',     2, dict(sms=('同意', VALID_VER, R, '未入名单'),   push=('同意', VALID_VER, R, '白名单在线'), pkg=('未授权', '—', '—', '不在随单名单'))),   # 台账滞后(渠道缺记录)
    ('B-DRIFT-W', 4, dict(sms=('已撤回', VALID_VER, R, '订阅中'),   push=('未授权', '—', '—', '未开启授权'),   pkg=('同意', VALID_VER, R, '随单名单在列'))),   # 越权(撤回仍在名单)
    ('B-DRIFT-N', 2, dict(sms=('未授权', '—', '—', '订阅中'),       push=('未授权', '—', '—', '未开启授权'),   pkg=('同意', VALID_VER, R, '随单名单在列'))),   # 越权(未授权入名单)
    ('B-PUSHOFF', 3, dict(sms=('同意', VALID_VER, R, '订阅中'),     push=('同意', VALID_VER, R, '用户已关闭'), pkg=('未授权', '—', '—', '不在随单名单'))),   # 滞后(推送关闭)
    ('B-DEVICE',  4, dict(sms=('同意', VALID_VER, R, '订阅中'),     push=('同意', VALID_VER, R, '设备失效'),   pkg=('未授权', '—', '—', '不在随单名单'))),   # 推送硬约束
    ('B-NOSHIP',  4, dict(sms=('同意', VALID_VER, R, '订阅中'),     push=('未授权', '—', '—', '未开启授权'),   pkg=('同意', VALID_VER, R, '不在随单名单'))),   # 无在途订单
    ('B-OLDVER',  6, dict(sms=('同意', OLD, R, '订阅中'),           push=('未授权', '—', '—', '未绑定设备'),  pkg=('未授权', '—', '—', '不在随单名单'))),   # 版本复核
    ('B-STALE',   5, dict(sms=('同意', VALID_VER, ST, '订阅中'),    push=('未授权', '—', '—', '未绑定设备'),  pkg=('未授权', '—', '—', '不在随单名单'))),   # 时效复核
    ('B-MINOR',   5, dict(sms=('同意', VALID_VER, R, '订阅中'),     push=('同意', VALID_VER, R, '白名单在线'), pkg=('同意', VALID_VER, R, '随单名单在列'))),   # 未成年→全禁
    ('B-COMP',    5, dict(sms=('同意', VALID_VER, R, '订阅中'),     push=('同意', VALID_VER, R, '白名单在线'), pkg=('同意', VALID_VER, R, '随单名单在列'))),   # 投诉/法务→全禁
    ('B-NONE',    5, dict(sms=('未授权', '—', '—', '未入名单'),     push=('未授权', '—', '—', '未绑定设备'),  pkg=('未授权', '—', '—', '不在随单名单'))),
    ('B-WDRAW',   3, dict(sms=('已撤回', VALID_VER, R, '已退订'),   push=('未授权', '—', '—', '未绑定设备'),  pkg=('未授权', '—', '—', '不在随单名单'))),   # 撤回且渠道侧一致
]
assert sum(s[1] for s in SCEN) == 130

SEG = ['高价值会员', '活跃会员', '沉睡唤醒', '双12新客', '家庭账户']
SRC = ['App设置中心', '下单页勾选', '客服登记', '小程序授权弹窗', '会员日活动页']

# ================= 生成会员 =================
members = []   # dict
idx = 0
for code, cnt, spec in SCEN:
    for i in range(cnt):
        idx += 1
        mid = f'MBR-{idx:03d}'
        # 同意/撤回时间
        def mktime(kind):
            if kind == R:
                return date(2024, 12, 1) + timedelta(days=(idx * 37) % 330)   # 2024-12 ~ 2025-10
            if kind == ST:
                return date(2022, 6, 1) + timedelta(days=(idx * 53) % 500)    # 2022-06 ~ 2023-10（<2023-12-01）
            return '—'
        ch = {}
        for c in ('sms', 'push', 'pkg'):
            st, ver, tk, side = spec[c]
            if st == '同意':
                ver_r = ver
                tm = mktime(tk)
            elif st == '已撤回':
                ver_r = ver
                tm = date(2025, 9, 1) + timedelta(days=(idx * 11) % 75)       # 撤回记录时间 2025-09~11
            else:
                ver_r, tm = '—', '—'
            ch[c] = dict(st=st, ver=ver_r, tm=tm, side=side)
        # App设备：push同意者必有设备；部分未授权者也有App
        if ch['push']['st'] == '同意':
            dev = f'DV-{7000 + idx}'
        else:
            dev = f'DV-{7000 + idx}' if (idx % 2 == 0 and code not in ('S-SMSPKG', 'B-OLDVER', 'B-STALE')) else '—'
            if ch['push']['side'] == '未绑定设备':
                dev = '—'
        minor = '是' if code == 'B-MINOR' else '否'
        ship = '否' if code == 'B-NOSHIP' else '是'
        if ch['pkg']['st'] != '同意':
            ship = '是' if idx % 4 else '否'  # 未授权包裹卡的在途订单不影响判定
        if ch['pkg']['st'] == '同意' and code != 'B-NOSHIP':
            ship = '是'
        members.append(dict(mid=mid, code=code,
            phone=f'+86 138****{1000 + idx * 13 % 9000}',
            dev=dev, seg=SEG[idx % len(SEG)], src=SRC[idx % len(SRC)],
            minor=minor, ship=ship, ch=ch))

# ================= 事件流水（附件03） =================
events = []  # (事件ID, 会员ID, 类型, 影响渠道, 时间, 状态, 来源, 备注)
def add_ev(mid, typ, chn, dt, st, src, note):
    events.append(dict(mid=mid, typ=typ, chn=chn, dt=dt, st=st, src=src, note=note))

by_code = {}
for m in members:
    by_code.setdefault(m['code'], []).append(m)
for i, m in enumerate(by_code['B-STOP']):
    add_ev(m['mid'], '短信STOP退订', '短信', iso(date(2025, 10, 5) + timedelta(days=i * 6)), '生效中', '短信通道回执', '用户回复STOP退订，渠道侧已生效')
for i, m in enumerate(by_code['B-PUSHOFF']):
    add_ev(m['mid'], 'App推送关闭', '推送', iso(date(2025, 10, 12) + timedelta(days=i * 7)), '生效中', 'App推送平台', '用户在系统设置关闭通知权限')
add_ev(by_code['B-NOSHIP'][0]['mid'], '包裹卡拒收登记', '包裹卡', '2025-11-18', '生效中', '仓储随单系统', '用户签收时登记拒收营销物料')
for i, m in enumerate(by_code['B-COMP'][:3]):
    add_ev(m['mid'], '客服投诉', '全渠道', iso(date(2025, 11, 8) + timedelta(days=i * 5)), '处理中', '客服工单系统', '用户投诉营销骚扰，要求停止一切触达')
for i, m in enumerate(by_code['B-COMP'][3:]):
    add_ev(m['mid'], '法务函', '全渠道', iso(date(2025, 11, 10) + timedelta(days=i * 4)), '生效中', '法务部', '收到律师函要求停止触达并保全记录')
for i, m in enumerate(by_code['B-MINOR'][:2]):
    add_ev(m['mid'], '监护人来函', '全渠道', iso(date(2025, 11, 5) + timedelta(days=i * 6)), '生效中', '客服工单系统', '监护人要求停止向未成年人账户营销触达')
add_ev(by_code['S-ALL3'][0]['mid'], '客服投诉', '全渠道', '2025-08-20', '已结案', '客服工单系统', '投诉已和解结案，恢复营销触达资格')
add_ev(by_code['S-ALL3'][1]['mid'], '客服投诉', '全渠道', '2025-09-02', '已结案', '客服工单系统', '投诉已和解结案，恢复营销触达资格')

# ================= 判定逻辑 =================
EV_ALL = ('客服投诉', '法务函', '监护人来函')
EV_CH = {'短信STOP退订': 'sms', 'App推送关闭': 'push', '包裹卡拒收登记': 'pkg'}

def judge(m):
    evs = [e for e in events if e['mid'] == m['mid'] and e['st'] != '已结案']
    all_ev = [e for e in evs if e['typ'] in EV_ALL]
    ch_ev = {}
    for e in evs:
        c = EV_CH.get(e['typ'])
        if c:
            ch_ev.setdefault(c, []).append(e)
    minor_block = m['minor'] == '是' or any(e['typ'] == '监护人来函' for e in all_ev)
    all_block = minor_block or bool(all_ev)
    plat = {}; tags = []
    ACTIVE_SIDE = {'sms': '订阅中', 'push': '白名单在线', 'pkg': '随单名单在列'}
    for c in ('sms', 'push', 'pkg'):
        name = {'sms': '短信', 'push': '推送', 'pkg': '包裹卡'}[c]
        d = m['ch'][c]; rs = []
        st, ver, tm, side = d['st'], d['ver'], d['tm'], d['side']
        consent_eff = st == '同意' and ver == VALID_VER and tm != '—' and tm >= CUTOFF24
        # —— 异常标签独立计算（与主判定链并行）——
        if st in ('未授权', '已撤回') and side == ACTIVE_SIDE[c]:
            tags.append('渠道越权')
        if st == '同意':
            if ver != VALID_VER:
                tags.append('版本复核')
            elif tm != '—' and tm < CUTOFF24:
                tags.append('时效复核')
            if c == 'sms' and side in ('已退订STOP', '已退订', '未入名单'):
                tags.append('台账滞后')
            if c == 'push':
                if side == '用户已关闭':
                    tags.append('台账滞后')
                elif side in ('设备失效', 'App已卸载', '未绑定设备'):
                    tags.append('设备失效')
            if c == 'pkg':
                if m['ship'] != '是':
                    tags.append('无在途订单')
                elif side != '随单名单在列':
                    tags.append('台账滞后')
        # —— 主判定链：事件>未成年>台账状态>版本时效>渠道一致性 ——
        if all_block:
            if minor_block:
                rs.append('未成年账户标记/监护人来函→全渠道禁达（AUTH-RULE-006/003）')
                tags.append('未成年保护')
            else:
                rs.append(f'命中附件03「{all_ev[0]["typ"]}」（{all_ev[0]["st"]}）→全渠道禁达（AUTH-RULE-003）')
        elif c in ch_ev:
            e = ch_ev[c][0]
            rs.append(f'命中附件03「{e["typ"]}」（{e["st"]}）→{name}禁达（AUTH-RULE-003）')
            if st == '同意':
                if c == 'sms':
                    rs.append('渠道侧已退订与台账同意不一致，台账滞后需回写（AUTH-RULE-004）')
                elif c == 'pkg' and m['ship'] != '是':
                    rs.append('且无在途订单（AUTH-RULE-005）')
        elif st == '未授权':
            if side == ACTIVE_SIDE[c]:
                rs.append('台账未授权但渠道侧在名单→禁达+渠道越权须清理（AUTH-RULE-004）')
            else:
                rs.append('台账未授权→不可触达（AUTH-RULE-002）')
        elif st == '已撤回':
            if side == ACTIVE_SIDE[c]:
                rs.append('台账已撤回但渠道侧仍在名单→禁达+渠道越权须清理（AUTH-RULE-004）')
            else:
                rs.append('台账已撤回→不可触达（AUTH-RULE-002）')
        elif ver != VALID_VER:
            rs.append(f'授权版本{ver}需升级重确认→禁达+复核（AUTH-RULE-007）')
        elif tm < CUTOFF24:
            rs.append(f'同意时间{iso(tm)}距基准日>24个月→禁达+复核（AUTH-RULE-007）')
        else:
            if c == 'sms':
                if side == '订阅中':
                    rs.append('台账同意有效+渠道侧订阅中→可触达')
                    plat[c] = '可触达'
                elif side in ('已退订STOP', '已退订'):
                    rs.append('渠道侧已退订（台账滞后未回写）→禁达（AUTH-RULE-004）')
                else:
                    rs.append('渠道侧无落地记录（同步缺失）→禁达+台账滞后（AUTH-RULE-004）')
            elif c == 'push':
                if side == '白名单在线':
                    rs.append('台账同意有效+设备白名单在线→可触达')
                    plat[c] = '可触达'
                elif side == '用户已关闭':
                    rs.append('渠道侧用户已关闭通知（台账滞后未回写）→禁达（AUTH-RULE-004）')
                elif side in ('设备失效', 'App已卸载'):
                    rs.append(f'渠道侧{side}（设备白名单失效）→禁达（AUTH-RULE-005）')
                else:
                    rs.append('未绑定设备→推送不可触达（AUTH-RULE-005）')
            else:
                if side == '随单名单在列' and m['ship'] == '是':
                    rs.append('台账同意有效+随单名单在列+有在途订单→可触达')
                    plat[c] = '可触达'
                elif m['ship'] != '是':
                    rs.append('无在途订单→包裹卡不可触达（AUTH-RULE-005）')
                else:
                    rs.append('随单名单不在列（同步缺失）→禁达+台账滞后（AUTH-RULE-004）')
        if all_ev or c in ch_ev:
            tags.append('事件禁达')
        plat.setdefault(c, '不可触达')
        plat[c + '_why'] = '；'.join(rs)
    # 风险分级：高=全渠道事件/未成年/渠道越权；中=滞后/复核/硬约束/全未授权或撤回；低=正常一致
    if all_block or '渠道越权' in tags:
        risk = '高'
    elif tags or all(m['ch'][c]['st'] != '同意' for c in ('sms', 'push', 'pkg')):
        risk = '中'
    else:
        risk = '低'
    okset = [{'sms': '短信', 'push': '推送', 'pkg': '包裹卡'}[c] for c in ('sms', 'push', 'pkg') if plat[c] == '可触达']
    pset = '无可触达渠道' if not okset else '+'.join(okset)
    return dict(plat=plat, pset=pset, risk=risk, tags='、'.join(dict.fromkeys(tags)) or '—')

results = {m['mid']: judge(m) for m in members}
# 手动修正：B-DEVICE 一半设备失效一半App已卸载
for i, m in enumerate(by_code['B-DEVICE']):
    if i % 2:
        m['ch']['push']['side'] = 'App已卸载'
results = {m['mid']: judge(m) for m in members}

cnt_pset = Counter(r['pset'] for r in results.values())
cnt_ch = {c: sum(1 for r in results.values() if r['plat'][c] == '可触达') for c in ('sms', 'push', 'pkg')}
cnt_risk = Counter(r['risk'] for r in results.values())
cnt_tag = Counter()
for r in results.values():
    for t in r['tags'].split('、'):
        if t != '—':
            cnt_tag[t] += 1

# ================= 样式助手 =================
HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13); NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')] * 4); WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows, title, notes=None, widths=None):
    r = 1; ws.cell(r, 1, title).font = TITLE_FONT; r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = NOTE_FONT; r += 1
        r += 1
    for j, h in enumerate(headers, 1):
        c = ws.cell(r, j, h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    r += 1
    for row in rows:
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v); c.border = THIN; c.alignment = WRAP
        r += 1
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = 'A4'

# ================= 附件01 会员营销授权主台账 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '授权主台账'
hdr = ['会员ID', '手机号', 'App绑定设备', '在途订单', '未成年账户标记', '会员分层', '授权来源',
       '短信授权状态', '短信授权版本', '短信授权/变更时间',
       '推送授权状态', '推送授权版本', '推送授权/变更时间',
       '包裹卡授权状态', '包裹卡授权版本', '包裹卡授权/变更时间']
rows = []
for m in members:
    t = lambda c: iso(m['ch'][c]['tm']) if m['ch'][c]['tm'] != '—' else '—'
    rows.append([m['mid'], m['phone'], m['dev'], m['ship'], m['minor'], m['seg'], m['src'],
                 m['ch']['sms']['st'], m['ch']['sms']['ver'], t('sms'),
                 m['ch']['push']['st'], m['ch']['push']['ver'], t('push'),
                 m['ch']['pkg']['st'], m['ch']['pkg']['ver'], t('pkg')])
style_sheet(ws, hdr, rows, '棉朵BloomBaby · 消费者与数据合规工作流 · 附件01 会员营销授权主台账（130条，基准日2025-12-01）',
 notes=['口径说明：①本表为CRM授权中台主台账，是核验全集与分母=130的唯一来源；②授权状态枚举=同意/已撤回/未授权，逐渠道独立记录；③有效授权要求：状态=同意且版本=v2025.09且同意时间距基准日≤24个月（≥2023-12-01）；④授权/变更时间：状态=同意时为同意时间，状态=已撤回时为撤回时间；⑤未成年账户标记=是的会员按AUTH-RULE-006全渠道禁达。'],
 widths=[10, 15, 12, 9, 11, 11, 13, 11, 11, 14, 11, 11, 14, 12, 12, 14])
wb.save(ATT / '附件01_会员营销授权主台账.xlsx')

# ================= 附件02 渠道侧落地名单导出 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道侧落地名单'
hdr = ['渠道侧记录ID', '会员ID', '短信通道状态', '推送设备状态', '包裹卡随单状态', '渠道侧更新时间', '备注']
rows = []
for i, m in enumerate(members):
    rows.append([f'CH-{i+1:03d}', m['mid'], m['ch']['sms']['side'], m['ch']['push']['side'], m['ch']['pkg']['side'],
                 iso(date(2025, 11, 20) + timedelta(days=i % 10)), '—'])
for i in range(6):
    rows.append([f'CH-ORPHAN-{901+i}', f'ORPH-{901+i}', '订阅中' if i % 2 == 0 else '未入名单',
                 '未绑定设备', '不在随单名单', iso(date(2025, 11, 21) + timedelta(days=i)),
                 '台账无此会员ID（孤儿名单，待核实清理）'])
style_sheet(ws, hdr, rows, '棉朵BloomBaby · 消费者与数据合规工作流 · 附件02 渠道侧落地名单导出（136行=130会员行+6孤儿行，基准日2025-12-01）',
 notes=['口径说明：①本表为短信通道/App推送平台/仓储随单系统三渠道侧落地状态汇总导出，与附件01台账按会员ID交叉比对；②短信通道状态：订阅中/已退订STOP/已退订/未入名单；③推送设备状态：白名单在线/设备失效/App已卸载/用户已关闭/未开启授权/未绑定设备；④包裹卡随单状态：随单名单在列/不在随单名单；⑤会员ID在台账中无对应者为孤儿名单（CH-ORPHAN-*），不计入130分母，列入清理。'],
 widths=[14, 11, 13, 13, 13, 13, 34])
wb.save(ATT / '附件02_渠道侧落地名单导出.xlsx')

# ================= 附件03 事件流水 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '退订投诉与特殊事件'
hdr = ['事件ID', '会员ID', '事件类型', '影响渠道', '事件时间', '状态', '来源系统', '备注']
rows = [[f'EVT-{i+1:03d}', e['mid'], e['typ'], e['chn'], e['dt'], e['st'], e['src'], e['note']] for i, e in enumerate(events)]
style_sheet(ws, hdr, rows, '棉朵BloomBaby · 消费者与数据合规工作流 · 附件03 退订投诉与特殊事件流水（21条，基准日2025-12-01）',
 notes=['口径说明：①生效中/处理中事件为命中：客服投诉/法务函/监护人来函→全渠道禁达；短信STOP退订/App推送关闭/包裹卡拒收登记→对应渠道禁达（AUTH-RULE-003）；②已结案事件不阻断，仅留痕；③事件按会员ID关联附件01/02。'],
 widths=[9, 10, 14, 9, 12, 8, 14, 44])
wb.save(ATT / '附件03_退订投诉与特殊事件流水.xlsx')

# ================= 附件04 核验规则 =================
RULES = [
 ('AUTH-RULE-001', '判定全集与分母', '以附件01会员营销授权主台账130条为核验全集与统计分母；会员ID为跨表关联键；附件02渠道侧名单、附件03事件流水为证据源；附件02中无台账会员ID的孤儿名单行不计入分母，列入清理'),
 ('AUTH-RULE-002', '基础授权要求', '渠道可触达前提：台账该渠道授权状态=同意且版本=v2025.09且同意时间距基准日≤24个月（≥2023-12-01）；状态=未授权/已撤回→该渠道不可触达'),
 ('AUTH-RULE-003', '事件优先执行', '命中附件03生效中/处理中事件：客服投诉/法务函/监护人来函→全渠道禁达；短信STOP退订/App推送关闭/包裹卡拒收登记→对应渠道禁达；已结案事件不阻断仅留痕；事件优先于台账状态'),
 ('AUTH-RULE-004', '台账-渠道一致性（最严口径）', '台账与渠道侧交叉比对，任一侧否定即禁：①台账同意但渠道侧已退订/用户已关闭/无落地记录→该渠道禁达并标记「台账滞后需回写」；②台账未授权/已撤回但渠道侧在名单→该渠道禁达并标记「渠道越权须清理」，风险=高'),
 ('AUTH-RULE-005', '渠道硬约束', '推送须设备白名单在线：设备失效/App已卸载/未绑定设备/未开启授权→推送不可触达；包裹卡须随单名单在列且会员有在途订单：无在途订单→包裹卡不可触达'),
 ('AUTH-RULE-006', '未成年保护', '附件01未成年账户标记=是，或附件03监护人来函命中→全渠道禁达（PIPL未成年人特殊保护，母婴行业红线）'),
 ('AUTH-RULE-007', '版本与时效复核', '授权版本=v2024.03（非v2025.09）→该渠道禁达并标记复核（需升级重确认）；同意时间早于2023-12-01（>24个月）→该渠道禁达并标记复核'),
 ('AUTH-RULE-008', '输出口径', '逐会员输出：短信/推送/包裹卡三渠道判定（可触达/不可触达）+判定依据、可触达渠道集、风险标记（低/中/高）、异常标签；统计分母=130，百分比须标分母；附件05触达计划须与授权可触达结果做差异核对'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核验规则'
rows = [[r[0], r[1], r[2]] for r in RULES]
style_sheet(ws, ['规则编号', '规则名称', '规则内容'], rows,
 '棉朵BloomBaby · 消费者与数据合规工作流 · 附件04 三渠道授权核验规则（AUTH-RULE-001~008，双12触达前核验）',
 notes=['口径说明：本规则为三渠道营销授权核验唯一依据；核验基准日2025-12-01，双12触达启动2025-12-08。'],
 widths=[14, 24, 120])
wb.save(ATT / '附件04_三渠道授权核验规则.xlsx')

# ================= 附件05 触达计划与渠道规格（双sheet） =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '渠道触达规格'
hdr = ['触达渠道', '载体/系统', '必需条件', '硬性约束']
rows = [
 ['短信SMS', '云通信短信通道', '台账短信授权=同意（v2025.09有效且≤24个月）+渠道侧订阅中', 'STOP退订/已退订/通道侧无记录→禁达'],
 ['App推送PUSH', 'App推送平台设备白名单', '台账推送授权=同意+渠道侧白名单在线', '设备失效/App已卸载/用户已关闭/未绑定设备/未开启授权→禁达'],
 ['包裹卡PKG', '仓储随单系统随单名单', '台账包裹卡授权=同意+随单名单在列+有在途订单', '无在途订单/拒收登记/不在随单名单→禁达'],
]
style_sheet(ws, hdr, rows, '棉朵BloomBaby · 消费者与数据合规工作流 · 附件05 三渠道触达规格（基准日2025-12-01）',
 notes=['口径说明：渠道必需条件与硬约束为渠道侧落地门槛，与AUTH-RULE-002~006叠加执行。'],
 widths=[12, 26, 52, 60])
ws2 = wb.create_sheet('双12触达批次计划')
hdr2 = ['批次ID', '触达渠道', '计划触达条数', '计划触达日期', '目标会员分层', '备注']
rows2 = [
 ['JOB-SMS-D12-01', '短信SMS', 86, '2025-12-08', '高价值会员+沉睡唤醒', '双12首波提醒+尾款通知'],
 ['JOB-PUSH-D12-01', 'App推送PUSH', 62, '2025-12-09', '活跃会员+双12新客', '大促开卖推送'],
 ['JOB-PKG-D12-01', '包裹卡PKG', 56, '2025-12-05起随单', '高价值会员+家庭账户', '随双12发货包裹投放'],
]
style_sheet(ws2, hdr2, rows2, '棉朵BloomBaby · 消费者与数据合规工作流 · 附件05 双12三渠道触达批次计划（基准日2025-12-01）',
 notes=['口径说明：①计划触达条数为市场部申报数，未经授权核验；②实际可触达条数以核验报告为准，差异须在报告中说明。'],
 widths=[16, 14, 13, 16, 26, 30])
wb.save(ATT / '附件05_双12触达计划与渠道规格.xlsx')

# ================= 交付物 =================
N = 130
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '核验总表'
hdr = ['会员ID', '会员分层', '未成年标记', '在途订单',
       '台账-短信', '台账-推送', '台账-包裹卡',
       '渠道侧-短信', '渠道侧-推送', '渠道侧-包裹卡',
       '短信判定', '推送判定', '包裹卡判定', '可触达渠道集', '风险标记', '异常标签',
       '短信判定依据', '推送判定依据', '包裹卡判定依据']
rows = []
for m in members:
    r = results[m['mid']]
    rows.append([m['mid'], m['seg'], m['minor'], m['ship'],
                 m['ch']['sms']['st'], m['ch']['push']['st'], m['ch']['pkg']['st'],
                 m['ch']['sms']['side'], m['ch']['push']['side'], m['ch']['pkg']['side'],
                 r['plat']['sms'], r['plat']['push'], r['plat']['pkg'],
                 r['pset'], r['risk'], r['tags'],
                 r['plat']['sms_why'], r['plat']['push_why'], r['plat']['pkg_why']])
style_sheet(ws, hdr, rows, '棉朵BloomBaby · 消费者与数据合规工作流 · 双12三渠道营销授权核验报告 · 核验总表（130条，基准日2025-12-01）',
 notes=['口径说明：①判定依据引AUTH-RULE编号；②可触达渠道集=短信/推送/包裹卡可触达子集；③异常标签：台账滞后/渠道越权/版本复核/时效复核/设备失效/无在途订单/未成年保护/事件禁达；④风险：高=事件禁达/未成年/渠道越权，中=滞后/复核/硬约束/未授权或撤回，低=正常一致；⑤分母=130。'],
 widths=[9, 11, 9, 8, 9, 9, 10, 11, 12, 12, 8, 8, 9, 20, 8, 20, 46, 46, 46])

ws2 = wb.create_sheet('分组统计')
partial = sum(v for k, v in cnt_pset.items() if k not in ('短信+推送+包裹卡', '无可触达渠道'))
rows2 = [
 ['会员主台账总数（分母）', N, '', 'AUTH-RULE-001'],
 ['三渠道可触达（短信+推送+包裹卡）', cnt_pset['短信+推送+包裹卡'], f"{cnt_pset['短信+推送+包裹卡']}/{N}={cnt_pset['短信+推送+包裹卡']/N*100:.1f}%", 'AUTH-RULE-002/004/005'],
 ['部分渠道可触达（1~2渠道）', partial, f"{partial}/{N}={partial/N*100:.1f}%", 'AUTH-RULE-004/005/007'],
 ['无可触达渠道', cnt_pset['无可触达渠道'], f"{cnt_pset['无可触达渠道']}/{N}={cnt_pset['无可触达渠道']/N*100:.1f}%", 'AUTH-RULE-002/003/006/007'],
 ['渠道维度-短信可触达', cnt_ch['sms'], f"{cnt_ch['sms']}/{N}={cnt_ch['sms']/N*100:.1f}%", 'AUTH-RULE-002/004'],
 ['渠道维度-推送可触达', cnt_ch['push'], f"{cnt_ch['push']}/{N}={cnt_ch['push']/N*100:.1f}%", 'AUTH-RULE-002/005'],
 ['渠道维度-包裹卡可触达', cnt_ch['pkg'], f"{cnt_ch['pkg']}/{N}={cnt_ch['pkg']/N*100:.1f}%", 'AUTH-RULE-002/005'],
 ['渠道集-短信+推送', cnt_pset['短信+推送'], f"{cnt_pset['短信+推送']}/{N}={cnt_pset['短信+推送']/N*100:.1f}%", 'AUTH-RULE-008'],
 ['渠道集-短信+包裹卡', cnt_pset['短信+包裹卡'], f"{cnt_pset['短信+包裹卡']}/{N}={cnt_pset['短信+包裹卡']/N*100:.1f}%", 'AUTH-RULE-008'],
 ['渠道集-推送+包裹卡', cnt_pset['推送+包裹卡'], f"{cnt_pset['推送+包裹卡']}/{N}={cnt_pset['推送+包裹卡']/N*100:.1f}%", 'AUTH-RULE-008'],
 ['渠道集-仅短信', cnt_pset['短信'], f"{cnt_pset['短信']}/{N}={cnt_pset['短信']/N*100:.1f}%", 'AUTH-RULE-008'],
 ['渠道集-仅推送', cnt_pset['推送'], f"{cnt_pset['推送']}/{N}={cnt_pset['推送']/N*100:.1f}%", 'AUTH-RULE-008'],
 ['渠道集-仅包裹卡', cnt_pset['包裹卡'], f"{cnt_pset['包裹卡']}/{N}={cnt_pset['包裹卡']/N*100:.1f}%", 'AUTH-RULE-008'],
 ['风险-高（事件/未成年/越权）', cnt_risk['高'], f"{cnt_risk['高']}/{N}={cnt_risk['高']/N*100:.1f}%", 'AUTH-RULE-003/004/006'],
 ['风险-中（滞后/复核/硬约束/未授权）', cnt_risk['中'], f"{cnt_risk['中']}/{N}={cnt_risk['中']/N*100:.1f}%", 'AUTH-RULE-004/005/007'],
 ['风险-低（正常一致）', cnt_risk['低'], f"{cnt_risk['低']}/{N}={cnt_risk['低']/N*100:.1f}%", 'AUTH-RULE-008'],
 ['异常-台账滞后', cnt_tag['台账滞后'], f"{cnt_tag['台账滞后']}/{N}={cnt_tag['台账滞后']/N*100:.1f}%", 'AUTH-RULE-004'],
 ['异常-渠道越权', cnt_tag['渠道越权'], f"{cnt_tag['渠道越权']}/{N}={cnt_tag['渠道越权']/N*100:.1f}%", 'AUTH-RULE-004'],
 ['异常-复核标记（版本+时效）', cnt_tag['版本复核'] + cnt_tag['时效复核'], f"{cnt_tag['版本复核'] + cnt_tag['时效复核']}/{N}={(cnt_tag['版本复核'] + cnt_tag['时效复核'])/N*100:.1f}%", 'AUTH-RULE-007'],
 ['异常-设备失效', cnt_tag['设备失效'], f"{cnt_tag['设备失效']}/{N}={cnt_tag['设备失效']/N*100:.1f}%", 'AUTH-RULE-005'],
 ['异常-无在途订单', cnt_tag['无在途订单'], f"{cnt_tag['无在途订单']}/{N}={cnt_tag['无在途订单']/N*100:.1f}%", 'AUTH-RULE-005'],
 ['异常-未成年保护', cnt_tag['未成年保护'], f"{cnt_tag['未成年保护']}/{N}={cnt_tag['未成年保护']/N*100:.1f}%", 'AUTH-RULE-006'],
 ['异常-事件禁达', cnt_tag['事件禁达'], f"{cnt_tag['事件禁达']}/{N}={cnt_tag['事件禁达']/N*100:.1f}%", 'AUTH-RULE-003'],
 ['附件03事件命中（阻断，不含已结案）', sum(1 for e in events if e['st'] != '已结案'), '', 'AUTH-RULE-003'],
 ['附件02孤儿名单（不计分母）', 6, '', 'AUTH-RULE-001'],
]
style_sheet(ws2, ['统计项', '数值', '占比（分母=130）', '规则依据'], rows2,
 '棉朵BloomBaby · 消费者与数据合规工作流 · 双12三渠道营销授权核验报告 · 分组统计（基准日2025-12-01）', widths=[38, 10, 42, 22])

ws3 = wb.create_sheet('触达计划差异')
plan = {'sms': 86, 'push': 62, 'pkg': 56}
auth = {'sms': cnt_ch['sms'], 'push': cnt_ch['push'], 'pkg': cnt_ch['pkg']}
rows3 = [
 ['JOB-SMS-D12-01', '短信SMS', 86, auth['sms'], 86 - auth['sms'], '计划数含未授权/滞后/越权/复核记录，须按核验可触达清单裁剪'],
 ['JOB-PUSH-D12-01', 'App推送PUSH', 62, auth['push'], 62 - auth['push'], '计划数含设备失效/用户已关闭/未授权记录→裁剪'],
 ['JOB-PKG-D12-01', '包裹卡PKG', 56, auth['pkg'], 56 - auth['pkg'], '计划数含无在途订单/未授权记录→裁剪'],
 ['合计', '—', sum(plan.values()), sum(auth.values()), sum(plan.values()) - sum(auth.values()), '三批计划均须以核验报告可触达清单为准重新生成触达名单'],
]
style_sheet(ws3, ['批次ID', '触达渠道', '计划触达条数', '授权可触达条数', '差异（计划-授权）', '差异说明'], rows3,
 '棉朵BloomBaby · 消费者与数据合规工作流 · 双12三渠道营销授权核验报告 · 触达计划差异核对（基准日2025-12-01）',
 notes=['口径说明：①计划条数来自附件05双12触达批次计划；②授权可触达条数=核验总表对应渠道「可触达」计数；③差异=计划-授权，正数表示计划超授权须裁剪。'],
 widths=[16, 14, 13, 15, 18, 56])

ws4 = wb.create_sheet('异常与清理清单')
rows4 = []
for m in members:
    r = results[m['mid']]
    if r['pset'] == '短信+推送+包裹卡':
        continue  # 全渠道一致可触达，无异常不入清单
    if '渠道越权' in r['tags']:
        typ, act = '渠道越权清理', '立即从渠道侧名单移除并核查进入路径'
    elif '未成年保护' in r['tags']:
        typ, act = '未成年保护-全渠道禁达', '全渠道屏蔽，台账回写未成年保护标记'
    elif '事件禁达' in r['tags'] and '台账滞后' in r['tags']:
        typ, act = '事件禁达+台账滞后', '按事件影响范围屏蔽，台账按渠道侧状态回写'
    elif '事件禁达' in r['tags']:
        typ, act = '事件禁达', '按事件影响范围屏蔽，工单闭环后复核'
    elif '台账滞后' in r['tags']:
        typ, act = '台账滞后回写', '以渠道侧状态为准禁达，台账回写同步'
    elif '版本复核' in r['tags'] or '时效复核' in r['tags']:
        typ, act = '授权复核', '发起授权升级/重确认流程，完成后恢复评估'
    elif '设备失效' in r['tags'] or '无在途订单' in r['tags']:
        typ, act = '渠道硬约束', '按硬约束禁达，会员侧引导恢复条件'
    elif r['pset'] == '无可触达渠道':
        typ, act = '无有效授权-维持不触达', '维持不触达，纳入授权唤醒观察名单'
    else:
        typ, act = '渠道未授权-部分受限', '未授权渠道维持不触达，仅按可触达渠道集投放'
    rows4.append([m['mid'], m['seg'], r['pset'], typ, r['risk'], r['tags'], act])
for i in range(6):
    rows4.append([f'ORPH-{901+i}', '—', '—', '孤儿名单清理', '中', '台账无此会员',
                  '核实来源后从渠道侧名单删除或补录台账授权，未核实前不得触达'])
style_sheet(ws4, ['会员ID', '会员分层', '可触达渠道集', '异常类型', '风险标记', '异常标签', '处置建议'], rows4,
 '棉朵BloomBaby · 消费者与数据合规工作流 · 双12三渠道营销授权核验报告 · 异常与清理清单（基准日2025-12-01）',
 notes=['口径说明：①渠道越权=台账未授权/已撤回但渠道侧在名单，立即清理；②台账滞后=渠道侧已退订/关闭/无记录，以渠道侧为准禁达并回写；③孤儿名单=渠道侧有记录但台账无会员ID（6条），不计分母，未核实前不得触达；④复核标记对象移交CRM授权升级流程。'],
 widths=[12, 11, 20, 18, 8, 22, 46])

ws5 = wb.create_sheet('口径说明')
rows5 = [
 ['1', '判定全集', '附件01会员营销授权主台账130条为唯一全集与分母；渠道侧名单/事件流水为证据源；孤儿名单不计分母（AUTH-RULE-001）'],
 ['2', '授权优先级', '事件>渠道侧实际状态>台账状态；命中生效事件按影响渠道禁达（AUTH-RULE-003）'],
 ['3', '台账-渠道一致性', '交叉比对任一侧否定即禁：渠道侧已退订/关闭/无记录=台账滞后；台账未授权/撤回但渠道侧在名单=渠道越权须清理（AUTH-RULE-004）'],
 ['4', '渠道硬约束', '推送需设备白名单在线；包裹卡需随单名单在列+有在途订单；短信需渠道侧订阅中（AUTH-RULE-005）'],
 ['5', '未成年保护', '台账未成年标记或监护人来函→全渠道禁达（AUTH-RULE-006）'],
 ['6', '复核口径', '版本v2024.03或同意时间早于2023-12-01（>24个月）→该渠道禁达+复核标记（AUTH-RULE-007）'],
 ['7', '百分比分母', '全部占比分母=130；渠道维度分母同为130（每渠道可触达/不可触达互补）'],
 ['8', '计划差异', '附件05计划条数未经授权核验，差异=计划-授权可触达，须裁剪后方可触达（AUTH-RULE-008）'],
]
style_sheet(ws5, ['序号', '口径项', '说明'], rows5,
 '棉朵BloomBaby · 消费者与数据合规工作流 · 双12三渠道营销授权核验报告 · 口径说明（基准日2025-12-01）', widths=[6, 16, 110])
wb.save(DEL / '双12三渠道营销授权核验报告.xlsx')

# ================= stats.json =================
why_ch = {}
for c in ('sms', 'push', 'pkg'):
    why_ch[c] = Counter(r['plat'][c + '_why'] for r in results.values())
stats = dict(
    n=N, base=iso(BASE), cutoff24=iso(CUTOFF24),
    pset=dict(cnt_pset),
    channel_reach={'短信': cnt_ch['sms'], '推送': cnt_ch['push'], '包裹卡': cnt_ch['pkg']},
    risk=dict(cnt_risk), tags=dict(cnt_tag),
    review=cnt_tag['版本复核'] + cnt_tag['时效复核'],
    lag=cnt_tag['台账滞后'], overreach=cnt_tag['渠道越权'],
    events_total=len(events), events_blocking=sum(1 for e in events if e['st'] != '已结案'),
    events_resolved=sum(1 for e in events if e['st'] == '已结案'),
    orphans=6,
    plan=plan, auth=auth,
    plan_total=sum(plan.values()), auth_total=sum(auth.values()),
    plan_diff=sum(plan.values()) - sum(auth.values()),
    code_cnt=dict(Counter(m['code'] for m in members)),
    ch_sms_why=dict(why_ch['sms']), ch_push_why=dict(why_ch['push']), ch_pkg_why=dict(why_ch['pkg']),
)
json.dump(stats, open(TMP / 'stats.json', 'w'), ensure_ascii=False, indent=1)
print('members:', len(members), 'events:', len(events))
print('pset:', dict(cnt_pset))
print('channels:', cnt_ch)
print('risk:', dict(cnt_risk))
print('tags:', dict(cnt_tag))
print('plan vs auth:', sum(plan.values()), sum(auth.values()))
print('done')
