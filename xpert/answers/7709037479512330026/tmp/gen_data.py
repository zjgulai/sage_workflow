#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037479512330026 关务与贸易合规工作流 > 跟踪海关放行状态
场景：棉朵BloomBaby 年货节东南亚线（RCEP 通道）海关放行状态跟踪与异常滞留分级处置。
  基准日 2026-01-12，年货节档期（CNY 2026-02-17，年货节 2026-01-10~02-17）。
  13 票在途报关货物经 RCEP 通道发往东南亚，3 条线路：
    SG 海运线（新加坡 SGSIN→SG 海外仓，Shopee SG/TikTok Shop SG 首波档期）
    MY 海运线（巴生港 MYPKG→吉隆坡 KL 海外仓，Lazada/Shopee MY 首波档期）
    MY 空运快线（吉隆坡 KLIA→KL 海外仓，返场补货档期）
与参考题 7705057113949376283（双11 美国/欧洲/墨西哥/保税仓 17 票）差异：
  - 目的国改为东南亚 SG/MY，RCEP 原产地通道（原产地证书缺失扣留+优惠损失测算）；
  - 查验超期阈值 4 个工作日（参考题 3）；免费堆存期 4 天（参考题 5）；
    滞港费 USD120/天（参考题 USD150），仓储费 USD0.30/件/天（参考题 USD0.35）；
  - 扣留原因集不同：单证不符/RCEP原产地证书缺失/归类质疑/低报价格嫌疑；
  - 处置时限不同：RCEP证书补办5wd、归类质疑7wd、单证不符2wd(48h)、低报价格10wd；
  - 双窗口改为：海运仓首波需到货（SG 01-23 / MY 01-26）+ 空运返场需到货 02-08；
  - 新增「扣留但品类不在缺口内→P1」边界票（MA-02）与「覆盖量封顶」票（SG-06）；
  - 成本口径新增 RC-06 RCEP 关税优惠损失与低报估价调增税基风险项。
输入：附件01 在途货物清单（13 票）、附件02 口岸海关放行状态台账、
  附件03 年货节到货排期与安全库存要求、附件04 异常处置 SOP 与判定规则 RC-01~07、
  附件05 滞期成本与 RCEP 关税参数。
产出：attachments 5 份 xlsx + deliverables 1 份 xlsx + tmp/stats.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys, datetime as dt

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037479512330026")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

BASE_DATE = dt.date(2026, 1, 12)   # 跟踪基准日（周一），年货节备货冲刺期
NEED_SG = dt.date(2026, 1, 23)     # SG 仓首波档期需到货日（档期 2026-01-27~02-05）
NEED_MY = dt.date(2026, 1, 26)     # MY 仓首波档期需到货日（档期 2026-01-29~02-08）
NEED_AIR = dt.date(2026, 2, 8)     # 空运快线返场补货需到货日（档期 2026-02-11~02-16）

# ============ 判定参数（附件04/05 固化的唯一规则源） ============
INSP_LIMIT_WD = 4        # RC-01 查验正常时限（工作日，自申报日起算含申报日）
FREE_DAYS = 4            # RC-05 免费堆存/用箱期（自然日）
DEMURRAGE_PER_DAY = 120  # RC-05 滞港费 USD/天/票（超免费期部分）
STORAGE_PER_PC = 0.30    # RC-05 仓储费 USD/件/天（全程计）
DISPO_LIMIT = {          # RC-03 扣留原因→处置时限（工作日，自扣留通知日起算）
    '单证不符': 2, 'RCEP原产地证书缺失': 5, '归类质疑': 7, '低报价格嫌疑': 10,
}
# RC-06 RCEP 优惠损失：仅「已申报RCEP优惠但证书缺失」票估算 = 申报货值 × (MFN税率 − RCEP税率)
# 附件05 税率参数表（品类×目的国 → (MFN%, RCEP%)）
TARIFF = {
    'NB-DB01纸尿裤': ('MY', 5, 0), 'SC-250吸管杯套装': ('SG', 7, 0),
    'BS-4床品套件': ('SG', 7, 0), 'BS-300洗护二合一': ('SG', 7, 0),
    'FW-80棉柔巾加厚装': ('SG', 7, 0), 'MP-60隔尿垫': ('SG', 7, 0),
    'NB-DB01拉拉裤': ('MY', 5, 0), 'FM-02辅食机': ('MY', 10, 0),
    'BF-150防胀气奶瓶': ('MY', 8, 0), 'TK-100积木+SW-60球': ('MY', 10, 0),
    'FW-80湿巾组合': ('MY', 5, 0), 'FW-80棉柔巾便携装': ('MY', 5, 0),
    'PA-15安抚奶嘴链夹套装': ('MY', 5, 0),
}

# ============ 在途货物清单（附件01+02 主数据，13票） ============
# ticket/lane/port/wh/cat/qty/value_usd/status/itype(查验类型)/decl(申报日)/
# rel(放行日)/noti(扣留通知日)/reason(扣留原因)/supp(补充资料状态)/eta(计划入仓日)/
# bl/decl_no/load/ship_day/arr_day/cert(RCEP证书状态)/note
TICKETS = [
 dict(t='BG-SG-01', lane='SG海运', port='SGSIN 新加坡港', wh='SG海外仓', cat='NB-DB01纸尿裤',
      qty=18000, value=86400, status='已放行', itype='—', decl='2026-01-05', rel='2026-01-07',
      noti=None, reason='—', supp='—', eta='2026-01-16',
      bl='COSU6398214501', dno='SG-IMP-2026-00417', load='40HQ×2', ship='2025-12-28', arr='2026-01-04',
      cert='已随附', note='TradeNet 正常放行'),
 dict(t='BG-SG-02', lane='SG海运', port='SGSIN 新加坡港', wh='SG海外仓', cat='BS-4床品套件',
      qty=9000, value=76500, status='查验中', itype='开箱查验', decl='2026-01-05', rel=None,
      noti=None, reason='—', supp='—', eta='2026-01-21',
      bl='ONEY9S88210433', dno='SG-IMP-2026-00418', load='40HQ×1', ship='2025-12-30', arr='2026-01-05',
      cert='已随附', note='开箱查验未出结果'),
 dict(t='BG-SG-03', lane='SG海运', port='SGSIN 新加坡港', wh='SG海外仓', cat='SC-250吸管杯套装',
      qty=12000, value=54000, status='扣留', itype='—', decl='2026-01-02', rel=None,
      noti='2026-01-06', reason='单证不符', supp='待更正发票（发票金额与装箱单不符，差额USD2,700）',
      eta='2026-01-19', bl='COSU6398842107', dno='SG-IMP-2026-00398', load='40HQ×2',
      ship='2025-12-26', arr='2026-01-02', cert='已随附',
      note='发票品名「硅胶吸管杯」与装箱单「吸管杯套装」不符'),
 dict(t='BG-SG-04', lane='SG海运', port='SGSIN 新加坡港', wh='SG海外仓', cat='BS-300洗护二合一',
      qty=6000, value=33000, status='已放行', itype='—', decl='2026-01-08', rel='2026-01-09',
      noti=None, reason='—', supp='—', eta='2026-01-30',
      bl='ONEY9S88210588', dno='SG-IMP-2026-00451', load='LCL拼箱', ship='2026-01-02', arr='2026-01-08',
      cert='已随附', note='慢船转运，ETA 晚于首波需到货日'),
 dict(t='BG-SG-05', lane='SG海运', port='SGSIN 新加坡港', wh='SG海外仓', cat='FW-80棉柔巾加厚装',
      qty=15000, value=45000, status='查验中', itype='单证审核', decl='2026-01-08', rel=None,
      noti=None, reason='—', supp='—', eta='2026-01-20',
      bl='MAEU92Q771033', dno='SG-IMP-2026-00452', load='40HQ×2', ship='2026-01-01', arr='2026-01-07',
      cert='已随附', note='TradeNet 单证审核中'),
 dict(t='BG-SG-06', lane='SG海运', port='SGSIN 新加坡港', wh='SG海外仓', cat='MP-60隔尿垫',
      qty=4000, value=22000, status='已放行', itype='—', decl='2026-01-09', rel='2026-01-12',
      noti=None, reason='—', supp='—', eta='2026-01-19',
      bl='ONEY9S88210992', dno='SG-IMP-2026-00463', load='LCL拼箱', ship='2026-01-03', arr='2026-01-09',
      cert='已随附', note='放行当日可提'),
 dict(t='BG-MY-01', lane='MY海运', port='MYPKG 巴生港', wh='KL海外仓', cat='NB-DB01拉拉裤',
      qty=20000, value=96000, status='已放行', itype='—', decl='2025-12-29', rel='2026-01-02',
      noti=None, reason='—', supp='—', eta='2026-01-15',
      bl='EGLV14P1028873', dno='K1-2025-12-09143', load='40HQ×3', ship='2025-12-21', arr='2025-12-28',
      cert='已随附', note='K1 正常放行'),
 dict(t='BG-MY-02', lane='MY海运', port='MYPKG 巴生港', wh='KL海外仓', cat='FM-02辅食机',
      qty=5000, value=62000, status='扣留', itype='—', decl='2025-12-30', rel=None,
      noti='2026-01-05', reason='RCEP原产地证书缺失',
      supp='待向签证机构补办 RCEP 原产地证书（已申报RCEP优惠但未随附证书）',
      eta='2026-01-18', bl='EGLV14P1031102', dno='K1-2025-12-09217', load='40HQ×1',
      ship='2025-12-23', arr='2025-12-29', cert='未随附（补办中）',
      note='K1 申报 RCEP 优惠税率，证书缺失待补办'),
 dict(t='BG-MY-03', lane='MY海运', port='MYPKG 巴生港', wh='KL海外仓', cat='BF-150防胀气奶瓶',
      qty=8000, value=40000, status='扣留', itype='—', decl='2026-01-05', rel=None,
      noti='2026-01-08', reason='归类质疑',
      supp='待提交归类复核材料（申报 HS3924.10 塑料制餐具 vs 海关主张 HS7013.42 玻璃奶瓶）',
      eta='2026-01-21', bl='ONEY9S88211501', dno='K1-2026-01-00355', load='40HQ×1',
      ship='2025-12-30', arr='2026-01-04', cert='已随附', note='归类复核中'),
 dict(t='BG-MY-04', lane='MY海运', port='MYPKG 巴生港', wh='KL海外仓', cat='TK-100积木+SW-60球',
      qty=10000, value=35000, status='查验中', itype='抽样送检（SIRIM安全标准）', decl='2025-12-30',
      rel=None, noti=None, reason='—', supp='待 SIRIM 检测报告回传', eta='2026-01-14',
      bl='EGLV14P1030098', dno='K1-2025-12-09219', load='40HQ×2', ship='2025-12-24', arr='2025-12-30',
      cert='已随附', note='抽样送 SIRIM 检测，未出报告'),
 dict(t='BG-MY-05', lane='MY海运', port='MYPKG 巴生港', wh='KL海外仓', cat='FW-80湿巾组合',
      qty=14000, value=42000, status='查验中', itype='单证审核', decl='2026-01-07', rel=None,
      noti=None, reason='—', supp='—', eta='2026-01-22',
      bl='ONEY9S88212344', dno='K1-2026-01-00481', load='40HQ×2', ship='2026-01-01', arr='2026-01-06',
      cert='已随附', note='K1 单证审核中'),
 dict(t='BG-MA-01', lane='MY空运', port='KUL 吉隆坡国际机场', wh='KL海外仓', cat='FW-80棉柔巾便携装',
      qty=3000, value=13500, status='已放行', itype='—', decl='2026-01-06', rel='2026-01-08',
      noti=None, reason='—', supp='—', eta='2026-01-09',
      bl='AWB 232-7710 8845', dno='K1-2026-01-00312', load='1.2吨', ship='2026-01-05', arr='2026-01-06',
      cert='已随附', note='空运快线正常放行'),
 dict(t='BG-MA-02', lane='MY空运', port='KUL 吉隆坡国际机场', wh='KL海外仓', cat='PA-15安抚奶嘴链夹套装',
      qty=4000, value=3600, status='扣留', itype='—', decl='2026-01-08', rel=None,
      noti='2026-01-10', reason='低报价格嫌疑',
      supp='待提交成交凭证（申报单价 USD0.90/件 vs 口岸参考价 USD2.40/件）',
      eta='2026-01-12', bl='AWB 232-7710 9102', dno='K1-2026-01-00496', load='1.6吨',
      ship='2026-01-07', arr='2026-01-08', cert='已随附', note='海关价格质疑，待提供成交凭证'),
]

# ============ 到货排期（附件03）：仓×品类 需到货件数/需到货日/安全库存 ============
# 首波档期：SG 仓 2026-01-27~02-05（需到货 01-23）；MY 仓 2026-01-29~02-08（需到货 01-26）
# 返场档期：MY 仓 2026-02-11~02-16（需到货 02-08，仅空运快线口径）
SCHEDULE = [
 dict(wh='SG海外仓', win='首波(2026-01-27~02-05)', cat='NB-DB01纸尿裤', need=20000, need_date='2026-01-23', safe=6000),
 dict(wh='SG海外仓', win='首波(2026-01-27~02-05)', cat='BS-4床品套件', need=8000, need_date='2026-01-23', safe=2400),
 dict(wh='SG海外仓', win='首波(2026-01-27~02-05)', cat='SC-250吸管杯套装', need=15000, need_date='2026-01-23', safe=4500),
 dict(wh='SG海外仓', win='首波(2026-01-27~02-05)', cat='BS-300洗护二合一', need=5000, need_date='2026-01-23', safe=1500),
 dict(wh='SG海外仓', win='首波(2026-01-27~02-05)', cat='FW-80棉柔巾加厚装', need=16000, need_date='2026-01-23', safe=4800),
 dict(wh='SG海外仓', win='首波(2026-01-27~02-05)', cat='MP-60隔尿垫', need=3000, need_date='2026-01-23', safe=900),
 dict(wh='KL海外仓', win='首波(2026-01-29~02-08)', cat='NB-DB01拉拉裤', need=22000, need_date='2026-01-26', safe=6600),
 dict(wh='KL海外仓', win='首波(2026-01-29~02-08)', cat='FM-02辅食机', need=4500, need_date='2026-01-26', safe=1350),
 dict(wh='KL海外仓', win='首波(2026-01-29~02-08)', cat='BF-150防胀气奶瓶', need=10000, need_date='2026-01-26', safe=3000),
 dict(wh='KL海外仓', win='首波(2026-01-29~02-08)', cat='TK-100积木+SW-60球', need=12000, need_date='2026-01-26', safe=3600),
 dict(wh='KL海外仓', win='首波(2026-01-29~02-08)', cat='FW-80湿巾组合', need=15000, need_date='2026-01-26', safe=4500),
 dict(wh='KL海外仓', win='返场(2026-02-11~02-16)', cat='FW-80棉柔巾便携装', need=4000, need_date='2026-02-08', safe=1200),
]

# ============ 计算 ============
def workdays(d1, d2):
    """d1..d2 内周一至周五天数（含两端）"""
    d = min(d1, d2); e = max(d1, d2); n = 0
    while d <= e:
        if d.weekday() < 5:
            n += 1
        d += dt.timedelta(days=1)
    return n

def iso(s):
    return dt.date.fromisoformat(s) if s else None

for tk in TICKETS:
    tk['decl_d'] = iso(tk['decl']); tk['eta_d'] = iso(tk['eta'])
    tk['noti_d'] = iso(tk['noti']); tk['rel_d'] = iso(tk['rel'])
    tk['wd'] = workdays(tk['decl_d'], BASE_DATE) if tk['status'] == '查验中' else None
    # RC-01 判定
    if tk['status'] == '已放行':
        tk['verdict'] = '正常'; tk['grade'] = '—'
    elif tk['status'] == '查验中':
        if tk['wd'] > INSP_LIMIT_WD:
            tk['verdict'] = '异常·查验超期'; tk['grade'] = 'P1'
        else:
            tk['verdict'] = '关注'; tk['grade'] = 'P2'
    else:
        tk['verdict'] = '异常'; tk['grade'] = None  # P0/P1 待缺口判定
    tk['delay_days'] = (BASE_DATE - tk['noti_d']).days if tk['noti_d'] else 0

def need_of(cat, wh):
    return next((s for s in SCHEDULE if s['cat'] == cat and s['wh'] == wh), None)

def covers(tk):
    """RC-04 覆盖量：已放行且ETA≤需到货日；或查验中正常时限内且ETA≤需到货日。扣留/超期/无排期→0"""
    s = need_of(tk['cat'], tk['wh'])
    if not s:
        return 0, None
    nd = iso(s['need_date'])
    if tk['status'] == '已放行' and tk['eta_d'] <= nd:
        return tk['qty'], s
    if tk['status'] == '查验中' and tk['wd'] <= INSP_LIMIT_WD and tk['eta_d'] <= nd:
        return tk['qty'], s
    return 0, s

# 逐票覆盖量与扣留票分级
for tk in TICKETS:
    cov, s = covers(tk)
    tk['cover'] = cov
    tk['cover_cap'] = min(cov, s['need']) if s else 0
    if tk['status'] == '扣留':
        # RC-02：扣留且品类在年货节到货缺口内→P0；不在缺口内→P1
        gap_now = max((s['need'] if s else 0) - tk['cover_cap'], 0)
        # 缺口按全量需到货扣其他覆盖票计算（下方统一测算），此处用需到货>0即有缺口的可能
        tk['grade'] = 'P0' if s else 'P1'
        tk['gap_in'] = bool(s)

# 缺口测算：覆盖量按仓×品类汇总（封顶需到货件数），扣留/超期票不覆盖
gaps = []
for s in SCHEDULE:
    cats = [t for t in TICKETS if t['cat'] == s['cat'] and t['wh'] == s['wh']]
    cov_raw = sum(t['cover'] for t in cats)
    cov = min(cov_raw, s['need'])
    gap = max(s['need'] - cov, 0)
    gaps.append(dict(s=s, cover_raw=cov_raw, cover=cov, gap=gap,
                     tkids='、'.join(t['t'] for t in cats if t['cover'] > 0) or '—'))

# 扣留票 P0/P1 复核：品类排期需求>0→P0，无排期→P1（与该仓需到货缺口口径一致）
for tk in TICKETS:
    if tk['status'] == '扣留':
        s = need_of(tk['cat'], tk['wh'])
        tk['grade'] = 'P0' if s else 'P1'

# 滞期成本（RC-05，仅扣留票）+ RCEP 优惠损失（RC-06，仅证书缺失票）+ 估价调增风险
for tk in TICKETS:
    if tk['status'] == '扣留':
        dd = tk['delay_days']
        tk['demurrage'] = max(dd - FREE_DAYS, 0) * DEMURRAGE_PER_DAY
        tk['storage'] = round(tk['qty'] * STORAGE_PER_PC * dd, 2)
        tk['delay_cost'] = tk['demurrage'] + tk['storage']
        if tk['reason'] == 'RCEP原产地证书缺失':
            _, mfn, rcep = TARIFF[tk['cat']]
            tk['rcep_loss'] = round(tk['value'] * (mfn - rcep) / 100, 2)
        else:
            tk['rcep_loss'] = 0
        if tk['reason'] == '低报价格嫌疑':
            tk['revalue_base'] = (2.40 - 0.90) * tk['qty']
        else:
            tk['revalue_base'] = 0
    else:
        tk.update(demurrage=0, storage=0, delay_cost=0, rcep_loss=0, revalue_base=0)

# ============ 汇总打印（写 spec 前校对） ============
rel = [t for t in TICKETS if t['status'] == '已放行']
insp = [t for t in TICKETS if t['status'] == '查验中']
det = [t for t in TICKETS if t['status'] == '扣留']
p0 = [t for t in TICKETS if t['grade'] == 'P0']
p1 = [t for t in TICKETS if t['grade'] == 'P1']
p2 = [t for t in TICKETS if t['grade'] == 'P2']
gap_first = sum(g['gap'] for g in gaps if g['s']['win'].startswith('首波'))
gap_back = sum(g['gap'] for g in gaps if g['s']['win'].startswith('返场'))
delay_total = sum(t['delay_cost'] for t in det)

print('=== 汇总 ===')
print('在途%d票 已放行%d 查验中%d 扣留%d | 放行率 %.1f%%' % (
    len(TICKETS), len(rel), len(insp), len(det), len(rel) / len(TICKETS) * 100))
print('异常%d (P0=%d %s | P1=%d %s) 关注%d %s' % (
    len(p0) + len(p1), len(p0), [t['t'] for t in p0], len(p1), [t['t'] for t in p1],
    len(p2), [t['t'] for t in p2]))
for t in insp:
    print(' 查验 %s 申报%s=%dwd → %s %s' % (t['t'], t['decl'], t['wd'], t['verdict'], t['grade']))
for t in det:
    print(' 扣留 %s %s 通知%s 滞期%dd 滞港费%d 仓储%d 小计%d RCEP损失%d 调增税基%d → %s' % (
        t['t'], t['reason'], t['noti'], t['delay_days'], t['demurrage'], t['storage'],
        t['delay_cost'], t['rcep_loss'], t['revalue_base'], t['grade']))
print('缺口: 首波%d + 返场%d = %d' % (gap_first, gap_back, gap_first + gap_back))
for g in gaps:
    print('  %s %s 需%d 覆盖%d(原始%d) 缺%d [%s]' % (
        g['s']['wh'], g['s']['cat'], g['s']['need'], g['cover'], g['cover_raw'], g['gap'], g['tkids']))
print('滞期成本合计 %d' % delay_total)

# ============ 附件01 东南亚在途货物清单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '在途货物清单'
hdr = ['票号', '线路', '运输方式', '提单号/AWB', '报关单号', '目的口岸', '目的仓', '品类(SKU)',
       '件数', '申报货值(USD)', '柜量/重量', '启运港', '启运日', '到港日', '预计入仓日ETA',
       'RCEP原产地证书状态', '备注']
write_title(ws, '棉朵BloomBaby · 附件01 东南亚在途货物清单（RCEP通道，基准日2026-01-12，共%d票）' % len(TICKETS), 17)
ws.append(hdr); style_header(ws, 2, 17)
for t in TICKETS:
    ws.append([t['t'], t['lane'], '海运' if '海运' in t['lane'] else '空运',
               t['bl'], t['dno'], t['port'], t['wh'], t['cat'], t['qty'], t['value'],
               t['load'], '宁波舟山港', t['ship'], t['arr'], t['eta'], t['cert'], t['note']])
ws.append(['合计', '', '', '', '', '', '', '', sum(t['qty'] for t in TICKETS),
           sum(t['value'] for t in TICKETS), '', '', '', '', '', '', ''])
autowidth(ws, [10, 8, 9, 16, 17, 18, 9, 20, 8, 13, 9, 11, 11, 11, 14, 16, 34]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '①线路=SG海运(新加坡SGSIN→SG海外仓，服务Shopee SG/TikTok Shop SG)/'
    'MY海运(巴生港MYPKG→KL海外仓，服务Lazada/Shopee MY)/MY空运快线(吉隆坡KLIA→KL海外仓，返场补货)；'
    '②申报货值为进口申报USD口径（含运保费CIF）；③RCEP原产地证书状态=随附RCEP证书用于申报优惠税率，'
    '「未随附（补办中）」为BG-MY-02；④预计入仓日ETA为原计划口径，扣留/查验票实际入仓可能延后；'
    '⑤报关单号：SG为TradeNet进口许可号，MY为K1报关单号，空运为K1空运单+AWB。'])
wb.save(os.path.join(ATT, '附件01_东南亚在途货物清单.xlsx'))

# ============ 附件02 口岸海关放行状态台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '放行状态台账'
hdr = ['票号', '目的口岸', '清关状态', '查验类型', '申报日期', '放行日期', '扣留通知日',
       '扣留原因', '补充资料状态', '口岸操作备注']
write_title(ws, '棉朵BloomBaby · 附件02 SG/MY口岸海关放行状态台账（基准日2026-01-12 08:00快照）', 10)
ws.append(hdr); style_header(ws, 2, 10)
for t in TICKETS:
    ws.append([t['t'], t['port'], t['status'], t['itype'], t['decl'], t['rel'] or '—',
               t['noti'] or '—', t['reason'], t['supp'], t['note']])
autowidth(ws, [10, 18, 9, 20, 11, 11, 11, 16, 46, 32]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '①清关状态三态：已放行/查验中/扣留；②申报日期=向口岸海关提交报关单日期；'
    '③扣留通知日=口岸海关出具扣留/暂缓放行通知日期（处置时限与滞期天数起算点）；'
    '④查验中票「查验类型」=开箱查验/单证审核/抽样送检（SIRIM）；⑤补充资料状态仅扣留/查验票填写；'
    '⑥BG-MA-02扣留原因附口岸参考价口径：申报USD0.90/件 vs 口岸参考价USD2.40/件（附件05复核）。'])
wb.save(os.path.join(ATT, '附件02_口岸清关状态台账.xlsx'))

# ============ 附件03 年货节到货排期与安全库存要求 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '到货排期'
hdr = ['目的仓', '档期口径', '品类(SKU)', '需到货件数', '需到货日', '安全库存(件)', '备注']
write_title(ws, '棉朵BloomBaby · 附件03 年货节到货排期与安全库存要求（CNY 2026-02-17，双仓双窗口口径）', 7)
ws.append(hdr); style_header(ws, 2, 7)
notes = {'NB-DB01纸尿裤': 'Shopee SG 年货节首波主推', 'BS-4床品套件': 'CNY焕新季主题',
         'SC-250吸管杯套装': '首波主推赠品装', 'BS-300洗护二合一': '常规补货',
         'FW-80棉柔巾加厚装': '首波引流款', 'MP-60隔尿垫': '组合装搭配',
         'NB-DB01拉拉裤': 'Lazada MY 首波主推', 'FM-02辅食机': '年货节厨房家电位',
         'BF-150防胀气奶瓶': '首波核心款', 'TK-100积木+SW-60球': 'CNY礼物场景',
         'FW-80湿巾组合': '首波组合装', 'FW-80棉柔巾便携装': '返场补货，空运快线专属'}
for s in SCHEDULE:
    ws.append([s['wh'], s['win'], s['cat'], s['need'], s['need_date'], s['safe'], notes[s['cat']]])
autowidth(ws, [10, 22, 20, 11, 11, 12, 30]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '①档期口径：首波=年货节主档期（SG仓2026-01-27~02-05、MY仓2026-01-29~02-08），'
    '返场=年货节返场补货档（2026-02-11~02-16）；②需到货日=货物完成清关并入仓可售的最后日期：'
    'SG仓海运线路按2026-01-23、MY仓海运线路按2026-01-26、空运快线（返场补货）按2026-02-08；'
    '③需到货件数=档期可售件数需求（覆盖量超需到货件数时按需到货件数封顶计入）；'
    '④安全库存=档期期间最低在仓库存要求（背景项，不参与缺口公式）；'
    '⑤MY空运快线仅服务返场补货口径，不抵扣首波缺口；PA-15安抚奶嘴链夹套装不在本次排期清单内。'])
wb.save(os.path.join(ATT, '附件03_年货节到货排期与安全库存要求.xlsx'))

# ============ 附件04 异常处置SOP与判定规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '判定规则'
hdr = ['规则编号', '规则名称', '判定条件/公式', '处置']
write_title(ws, '棉朵BloomBaby · 附件04 关务异常处置SOP与判定规则 RC-01~07（东南亚RCEP通道，2026-01版）', 4)
ws.append(hdr); style_header(ws, 2, 4)
rules = [
 ['RC-01', '放行状态判定', '清关状态三态：已放行→判定正常；查验中→按申报日期至基准日的工作日数判定（工作日=周一至周五，含申报日与基准日端点）：>' + str(INSP_LIMIT_WD) + '个工作日=异常（查验超期），≤' + str(INSP_LIMIT_WD) + '个工作日=关注；扣留→判定异常。工作日数规则仅适用查验中票，扣留票不回算工作日。', '逐票判定写入跟踪明细'],
 ['RC-02', '异常分级', 'P0=扣留且品类在年货节到货缺口内（SG/MY海运仓按首波需到货口径，空运快线按返场需到货口径）；P1=扣留但品类不在任何到货排期清单内，或查验超期；P2=查验中正常时限内；已放行=正常。', '分级写入跟踪明细与行动计划'],
 ['RC-03', '扣留处置时限', '自扣留通知日起算（工作日）：单证不符→2个工作日（48小时）内更正发票/箱单；RCEP原产地证书缺失→5个工作日内向签证机构补办证书并提交海关；归类质疑→7个工作日内提交归类复核申请；低报价格嫌疑→10个工作日内提交成交合同/付款水单/价格构成说明。超时限未处置完成→升级关务经理+报关行负责人。', '时限与动作写入处置建议'],
 ['RC-04', '到货缺口测算', '覆盖量=已放行且ETA≤需到货日的件数，或查验中正常时限内（≤' + str(INSP_LIMIT_WD) + '工作日）且ETA≤需到货日的件数；扣留票与查验超期票不覆盖；同一仓×品类覆盖量按需到货件数封顶；缺口=需到货件数−覆盖量（下限0）。首波缺口按海运仓口径合计，返场缺口单独列示后合并总计。', '逐仓逐品类写入缺口测算表'],
 ['RC-05', '滞期成本估算', '仅扣留票估算：滞期天数=基准日−扣留通知日（自然日）；滞港费=超免费堆存期' + str(FREE_DAYS) + '天部分×USD' + str(DEMURRAGE_PER_DAY) + '/天/票；仓储费=件数×USD%.2f/件/天×滞期天数（全程计，无免费期）；空运快线票同口径（KLIA免仓期按' % STORAGE_PER_PC + str(FREE_DAYS) + '天计）。', '写入成本估算表'],
 ['RC-06', 'RCEP关税优惠损失', '对已申报RCEP优惠税率但原产地证书缺失的扣留票：若处置超期证书未补办到位，海关按MFN税率复估。优惠损失风险=申报货值×(MFN税率−RCEP税率)，税率取附件05税率参数表。低报价格嫌疑票另列估价调增税基=(口岸参考价−申报单价)×件数，为风险项不计入滞期成本合计。', '写入成本估算表风险项'],
 ['RC-07', '汇总口径', '放行率=已放行票数/在途总票数（本任务分母=' + str(len(TICKETS)) + '）；异常票=扣留+查验超期；关注票=查验中正常时限内；金额一律USD口径；日期基准2026-01-12。', '写入状态汇总表'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [9, 15, 105, 26]); wrap_all(ws)

ws2 = wb.create_sheet('扣留原因处置表')
write_title(ws2, '棉朵BloomBaby · 扣留原因分类处置表（RC-03 配套，东南亚口岸）', 6)
ws2.append(['扣留原因', '典型场景', '处置动作', '处置时限', '责任方', '升级路径'])
style_header(ws2, 2, 6)
dispo = [
 ['单证不符', '发票/箱单/报关单品名金额不一致', '更正发票与装箱单并重新申报', '2个工作日（48小时）', '关务专员+财务', '超时→关务经理→法务'],
 ['RCEP原产地证书缺失', '已申报RCEP优惠但未随附证书', '向签证机构（贸促会CCPIT）申请补办证书并提交口岸海关', '5个工作日', '关务专员+产地证办理方', '超时→关务经理+按MFN复估关税'],
 ['归类质疑', '申报HS编码与海关主张不一致', '提交产品材质/用途说明与归类复核申请', '7个工作日', '关务专员+报关行归类师', '超时→关务经理→归类预裁定申请'],
 ['低报价格嫌疑', '申报单价显著低于口岸参考价', '提交成交合同、付款水单与价格构成说明', '10个工作日', '关务专员+财务', '超时→关务经理→法务+估价磋商'],
 ['产品认证未齐', '目的国强制认证未覆盖（背景项）', '补办SIRIM/Safety Mark认证或转一般贸易征税', '15个工作日', '合规经理', '本批次未触发，仅列备查'],
]
for r in dispo:
    ws2.append(r)
autowidth(ws2, [18, 32, 44, 18, 20, 36]); wrap_all(ws2)

ws3 = wb.create_sheet('口岸与通道说明')
write_title(ws3, '棉朵BloomBaby · SG/MY口岸与RCEP通道说明', 3)
ws3.append(['项', '说明', '备注'])
style_header(ws3, 2, 3)
notes3 = [
 ['基准日', '2026-01-12（周一），年货节备货冲刺期，CNY 2026-02-17', '全部天数与窗口口径统一基准'],
 ['SGSIN新加坡港', 'TradeNet申报，单证审核为主，正常清关时效1-2个工作日', 'BG-SG-*'],
 ['MYPKG巴生港', 'K1单申报，查验率较高，含SIRIM安全标准抽样送检', 'BG-MY-*'],
 ['KUL吉隆坡国际机场', 'K1空运单+AWB，时效快，查验以价格质疑/知识产权为主', 'BG-MA-* 空运快线'],
 ['RCEP通道', '中国原产货物凭RCEP原产地证书在SG/MY申报优惠税率（本批次RCEP税率均为0%）；证书缺失可在5个工作日内补办，超期按MFN税率复估（RC-06）', 'RCEP累积规则：区域价值成分≥40%'],
 ['工作日口径', '工作日=周一至周五（不含周末，不考虑法定假日），含区间端点', '与RC-01/RC-03配套'],
 ['滞期口径', '滞期天数=基准日−扣留通知日（自然日）；免费堆存期%d天' % FREE_DAYS, '与RC-05配套'],
]
for r in notes3:
    ws3.append(r)
autowidth(ws3, [18, 92, 40]); wrap_all(ws3)
wb.save(os.path.join(ATT, '附件04_异常处置SOP与判定规则.xlsx'))

# ============ 附件05 滞期成本与RCEP关税参数 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '成本参数'
write_title(ws, '棉朵BloomBaby · 附件05 滞期成本与RCEP关税参数（2026-01版，USD口径）', 4)
ws.append(['参数编号', '参数名称', '取值', '说明'])
style_header(ws, 2, 4)
params = [
 ['C-01', '免费堆存/用箱期', '%d 自然日' % FREE_DAYS, 'SGSIN/MYPKG/KUL统一口径，到港卸货起算，扣留票按扣留通知日已实际占用天数折算'],
 ['C-02', '滞港费（demurrage）', 'USD%d/天/票' % DEMURRAGE_PER_DAY, '仅对超免费期部分计收，按票计不按柜量'],
 ['C-03', '仓储费', 'USD%.2f/件/天' % STORAGE_PER_PC, '滞期天数全程计收（无免费期），空运快线同口径'],
 ['C-04', '滞期天数口径', '基准日−扣留通知日（自然日）', '基准日=2026-01-12'],
 ['C-05', '海运费参考', 'SG线 USD1,850/40HQ；MY线 USD1,650/40HQ', '背景项：宁波→SGSIN/MYPKG 运价，不参与滞期公式'],
 ['C-06', '空运费参考', 'USD4.2/kg', '背景项：宁波→KLIA 空运快线运价'],
 ['C-07', '口岸参考价', 'PA-15安抚奶嘴链夹套装 USD2.40/件', 'KLIA海关估价参考价，用于低报价格嫌疑复核（RC-06估价调增税基）'],
]
for r in params:
    ws.append(r)
autowidth(ws, [9, 20, 44, 70]); wrap_all(ws)

ws2 = wb.create_sheet('RCEP税率参数')
write_title(ws2, '棉朵BloomBaby · RCEP vs MFN 税率参数表（本批次品类×目的国）', 5)
ws2.append(['品类(SKU)', '目的国', 'MFN税率', 'RCEP协定税率', '说明'])
style_header(ws2, 2, 5)
for cat, (cty, mfn, rcep) in TARIFF.items():
    ws2.append([cat, cty, '%d%%' % mfn, '%d%%' % rcep,
                'RCEP原产地证书随附可按协定税率申报；证书缺失补办不及→按MFN复估' if rcep == 0 else ''])
autowidth(ws2, [24, 8, 9, 13, 62]); wrap_all(ws2)
ws2.append([]); ws2.append(['口径说明', '①RCEP协定税率以中国原产+RCEP证书为前提，本批次适用品类协定税率均为0%；'
    '②RC-06优惠损失=申报货值×(MFN−RCEP)，仅对已申报优惠但证书缺失票估算；'
    '③MY进口另涉SST销售税（背景项），SG进口GST 9%到付（背景项），均不参与本任务成本公式。'])
wb.save(os.path.join(ATT, '附件05_滞期成本与RCEP关税参数.xlsx'))

# ============ deliverable 交付物 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '放行状态汇总'
write_title(ws, '棉朵BloomBaby · 东南亚RCEP通道海关放行状态跟踪与异常处置建议表 · 放行状态汇总（基准日2026-01-12）', 6)
ws.append(['指标', '数值', '口径/分母', '', '指标', '数值'])
style_header(ws, 2, 6)
summ = [
 ['在途总票数', len(TICKETS), '附件01全量', '', '首波到货缺口(件)', gap_first],
 ['已放行', len(rel), '三态计数', '', '返场到货缺口(件)', gap_back],
 ['查验中', len(insp), '三态计数', '', '到货缺口合计(件)', gap_first + gap_back],
 ['扣留', len(det), '三态计数', '', '滞期成本合计(USD)', delay_total],
 ['放行率', '%.1f%%' % (len(rel) / len(TICKETS) * 100), '已放行%d/在途%d（RC-07）' % (len(rel), len(TICKETS)), '', 'RCEP优惠损失风险(USD)', sum(t['rcep_loss'] for t in det)],
 ['异常合计', len(p0) + len(p1), '扣留%d+查验超期%d' % (len(det), sum(1 for t in insp if t['wd'] > INSP_LIMIT_WD)), '', '估价调增税基风险(USD)', sum(t['revalue_base'] for t in det)],
 ['其中 P0', len(p0), '扣留且品类在缺口内', '', '关注(P2)', len(p2)],
 ['其中 P1', len(p1), '查验超期%d+扣留不在缺口%d' % (sum(1 for t in insp if t['wd'] > INSP_LIMIT_WD), sum(1 for t in det if t['grade'] == 'P1')), '', '正常', len(rel)],
]
for r in summ:
    ws.append(r)
autowidth(ws, [14, 10, 34, 2, 22, 14]); wrap_all(ws)
gap_sg = sum(g['gap'] for g in gaps if g['s']['wh'] == 'SG海外仓')
gap_kl = sum(g['gap'] for g in gaps if g['s']['wh'] == 'KL海外仓' and g['s']['win'].startswith('首波'))
ws.append([]); ws.append(['口径说明', '①放行率分母=在途总票数%d（RC-07）；②异常=扣留%d票+查验超期%d票；'
    '③首波缺口=SG仓%s+KL仓%s（海运仓口径）；返场缺口=返场补货档%s（空运快线口径）；'
    '④滞期成本仅扣留%d票估算（RC-05）；RCEP优惠损失与估价调增为风险项，不计入滞期成本合计。' % (
        len(TICKETS), len(det), sum(1 for t in insp if t['wd'] > INSP_LIMIT_WD),
        format(gap_sg, ','), format(gap_kl, ','), format(gap_back, ','), len(det))])

ws2 = wb.create_sheet('逐票跟踪明细')
hdr2 = ['票号', '线路', '目的口岸', '品类(SKU)', '件数', '申报货值(USD)', '清关状态', '查验类型',
        '申报日期', '工作日数', '扣留通知日', '扣留原因', '滞期天数', '判定', '分级', '覆盖量(计入口径)',
        '处置时限', '处置动作']
write_title(ws2, '棉朵BloomBaby · 逐票跟踪明细（13票，RC-01/02/03/04）', 18)
ws2.append(hdr2); style_header(ws2, 2, 18)
ACTION = {
 '单证不符': '更正发票与装箱单并重新申报（差额USD2,700）',
 'RCEP原产地证书缺失': '向贸促会补办RCEP原产地证书并提交K1海关',
 '归类质疑': '提交材质用途说明与归类复核申请（HS3924.10 vs HS7013.42）',
 '低报价格嫌疑': '提交成交合同/付款水单/价格构成说明（参考价USD2.40/件）',
}
for t in TICKETS:
    if t['status'] == '扣留':
        limit = '%d个工作日（自%s起算）' % (DISPO_LIMIT[t['reason']], t['noti'])
        act = ACTION[t['reason']]
    elif t['status'] == '查验中' and t['wd'] > INSP_LIMIT_WD:
        limit = '即日催办'; act = '每日跟进海关查验进度+升级报关行驻场催办'
    elif t['status'] == '查验中':
        limit = '正常时限内'; act = '例行跟进，放行后按ETA入仓'
    else:
        limit = '—'; act = '已完成放行，按ETA入仓' + ('（ETA晚于需到货日，缺口照计）' if t['t'] == 'BG-SG-04' else '')
    ws2.append([t['t'], t['lane'], t['port'], t['cat'], t['qty'], t['value'], t['status'],
                t['itype'], t['decl'], t['wd'] if t['wd'] is not None else '—',
                t['noti'] or '—', t['reason'], t['delay_days'] if t['status'] == '扣留' else '—',
                t['verdict'], t['grade'], t['cover_cap'], limit, act])
autowidth(ws2, [10, 8, 18, 20, 8, 13, 9, 18, 11, 9, 11, 16, 9, 11, 6, 14, 22, 44]); wrap_all(ws2)
ws2.append([]); ws2.append(['口径说明', '①工作日数=申报日期至基准日2026-01-12的周一至周五天数（含端点，仅查验中票计算）；'
    '②BG-MY-05=4个工作日恰达时限上限→关注P2；③覆盖量(计入口径)=对该仓×品类排期需求的覆盖件数，'
    '按需到货件数封顶（BG-SG-06件数4,000>需3,000计3,000）；④BG-MA-02扣留但品类不在到货排期清单→P1。'])

ws3 = wb.create_sheet('到货缺口测算')
hdr3 = ['目的仓', '档期口径', '品类(SKU)', '需到货件数', '需到货日', '覆盖量(计入口径)', '覆盖票号',
        '到货缺口(件)', '说明']
write_title(ws3, '棉朵BloomBaby · 年货节到货缺口测算（RC-04）', 9)
ws3.append(hdr3); style_header(ws3, 2, 9)
for g in gaps:
    s = g['s']
    note = ''
    if g['cover_raw'] > s['need']:
        note = '覆盖原始%d件超需到货，按需到货%d件封顶' % (g['cover_raw'], s['need'])
    elif g['gap'] == 0:
        note = '覆盖满足'
    elif g['cover'] == 0:
        note = '无有效覆盖（扣留/查验超期/ETA超期）'
    ws3.append([s['wh'], s['win'], s['cat'], s['need'], s['need_date'], g['cover'], g['tkids'], g['gap'], note])
ws3.append(['', '首波合计', '', '', '', '', '', gap_first, 'SG仓+KL仓海运口径'])
ws3.append(['', '返场合计', '', '', '', '', '', gap_back, '空运快线口径'])
ws3.append(['', '总计', '', '', '', '', '', gap_first + gap_back, '首波+返场'])
autowidth(ws3, [10, 22, 20, 11, 11, 14, 16, 12, 36]); wrap_all(ws3)
ws3.append([]); ws3.append(['口径说明', '①覆盖票=已放行且ETA≤需到货日，或查验中正常时限内且ETA≤需到货日（RC-04）；'
    '②BG-SG-04已放行但ETA 2026-01-30晚于SG需到货日2026-01-23→覆盖0，洗护二合一缺口5,000照计；'
    '③扣留票（SG-03/MY-02/MY-03/MA-02）与查验超期票（SG-02/MY-04）均不覆盖。'])

ws4 = wb.create_sheet('滞期成本与关税风险')
hdr4 = ['票号', '扣留原因', '扣留通知日', '滞期天数(自然日)', '滞港费(USD)', '仓储费(USD)',
        '滞期成本小计(USD)', 'RCEP优惠损失风险(USD)', '估价调增税基(USD)', '说明']
write_title(ws4, '棉朵BloomBaby · 扣留票滞期成本与关税风险估算（RC-05/RC-06）', 10)
ws4.append(hdr4); style_header(ws4, 2, 10)
for t in det:
    note = ''
    if t['rcep_loss']:
        _, mfn, rcep = TARIFF[t['cat']]
        note = '证书超期未补办按MFN %d%%复估：%s×%d%%' % (mfn, format(t['value'], ','), mfn)
    if t['revalue_base']:
        note = '(USD2.40−USD0.90)×4,000件，若改判按参考价调增税基'
    if t['delay_days'] <= FREE_DAYS:
        note = (note + '；' if note else '') + '滞期≤%d天免费期，滞港费0' % FREE_DAYS
    ws4.append([t['t'], t['reason'], t['noti'], t['delay_days'], t['demurrage'], t['storage'],
                t['delay_cost'], t['rcep_loss'], t['revalue_base'], note])
ws4.append(['合计', '', '', '', sum(t['demurrage'] for t in det), sum(t['storage'] for t in det),
            delay_total, sum(t['rcep_loss'] for t in det), sum(t['revalue_base'] for t in det),
            '滞期成本合计USD%d；风险项单列不计入' % delay_total])
autowidth(ws4, [10, 18, 11, 13, 12, 12, 16, 19, 15, 52]); wrap_all(ws4)
ws4.append([]); ws4.append(['口径说明', '①滞港费=超免费堆存期%d天部分×USD%d/天/票；仓储费=件数×USD%.2f/件/天×滞期天数（全程计）；'
    '②RCEP优惠损失仅BG-MY-02（已申报RCEP优惠但证书缺失）按MFN 10%%估算；'
    '③估价调增税基仅BG-MA-02（低报价格嫌疑），为风险项非确定成本。' % (FREE_DAYS, DEMURRAGE_PER_DAY, STORAGE_PER_PC)])

ws5 = wb.create_sheet('分级处置行动计划')
hdr5 = ['分级', '票号', '品类(SKU)', '扣留/异常原因', '处置动作', '处置时限', '责任方', '升级路径']
write_title(ws5, '棉朵BloomBaby · 分级处置行动计划（RC-02/RC-03）', 8)
ws5.append(hdr5); style_header(ws5, 2, 8)
plan = []
for t in p0:
    plan.append(['P0（每日跟进，影响年货节档期）', t['t'], t['cat'], t['reason'],
                 ACTION[t['reason']] + '；同步采购启动替代补货评估',
                 '%d个工作日（自%s起算）' % (DISPO_LIMIT[t['reason']], t['noti']),
                 '关务专员+报关行驻场', '超时→关务经理→法务/财务'])
for t in p1:
    if t['status'] == '扣留':
        plan.append(['P1（隔日跟进）', t['t'], t['cat'], t['reason'],
                     ACTION[t['reason']] + '；该品类不在到货排期清单，按常规处置',
                     '%d个工作日（自%s起算）' % (DISPO_LIMIT[t['reason']], t['noti']),
                     '关务专员', '超时→关务经理→法务'])
    else:
        plan.append(['P1（每日跟进）', t['t'], t['cat'], '查验超期（%s已%d个工作日）' % (t['itype'], t['wd']),
                     '每日跟进海关查验进度+升级报关行驻场催办；预计放行后抢装入仓',
                     '即日催办', '关务专员+报关行', '持续超期→关务经理→口岸关系渠道'])
for t in p2:
    plan.append(['P2（例行跟进）', t['t'], t['cat'], '查验中（%s已%d个工作日，时限内）' % (t['itype'], t['wd']),
                 '例行跟进单证审核进度，放行后按ETA入仓', '正常时限内', '关务专员', '超时限→升P1'])
for r in plan:
    ws5.append(r)
autowidth(ws5, [24, 10, 20, 26, 52, 24, 18, 32]); wrap_all(ws5)
ws5.append([]); ws5.append(['口径说明', '①P0=扣留且品类在年货节到货缺口内（首波/返场口径按附件03）；'
    '②P1=查验超期或扣留但品类不在缺口（BG-MA-02）；③P2=查验正常时限内；'
    '④P0票同步启动替代补货评估：首波缺口合计%d件已超安全库存缓冲。' % gap_first])
wb.save(os.path.join(DEL, '东南亚RCEP通道海关放行状态跟踪与异常处置建议表.xlsx'))

# ============ stats.json ============
stats = dict(
    base_date='2026-01-12', scenario='年货节东南亚RCEP通道（SG海运/MY海运/MY空运快线3线路）',
    cny='2026-02-17',
    tickets_total=len(TICKETS), lanes=['SG海运', 'MY海运', 'MY空运'],
    qty_total=sum(t['qty'] for t in TICKETS), value_total=sum(t['value'] for t in TICKETS),
    released_n=len(rel), inspecting_n=len(insp), detained_n=len(det),
    release_rate='%.1f%%' % (len(rel) / len(TICKETS) * 100),
    inspecting_detail=[dict(t=t['t'], decl=t['decl'], wd=t['wd'], verdict=t['verdict'], grade=t['grade']) for t in insp],
    detained_detail=[dict(t=t['t'], reason=t['reason'], noti=t['noti'], delay_days=t['delay_days'],
                          limit_wd=DISPO_LIMIT[t['reason']], grade=t['grade'],
                          demurrage=t['demurrage'], storage=t['storage'], delay_cost=t['delay_cost'],
                          rcep_loss=t['rcep_loss'], revalue_base=t['revalue_base']) for t in det],
    abnormal_n=len(p0) + len(p1), p0=[t['t'] for t in p0], p1=[t['t'] for t in p1],
    p2=[t['t'] for t in p2], normal_n=len(rel),
    gap_first_wave=gap_first, gap_back_wave=gap_back, gap_total=gap_first + gap_back,
    gap_sg=sum(g['gap'] for g in gaps if g['s']['wh'] == 'SG海外仓'),
    gap_kl_first=sum(g['gap'] for g in gaps if g['s']['wh'] == 'KL海外仓' and g['s']['win'].startswith('首波')),
    gaps=[dict(wh=g['s']['wh'], win=g['s']['win'], cat=g['s']['cat'], need=g['s']['need'],
               cover=g['cover'], cover_raw=g['cover_raw'], gap=g['gap'], tickets=g['tkids']) for g in gaps],
    delay_cost_total=delay_total,
    demurrage_total=sum(t['demurrage'] for t in det), storage_total=sum(t['storage'] for t in det),
    rcep_loss_total=sum(t['rcep_loss'] for t in det), revalue_base_total=sum(t['revalue_base'] for t in det),
    boundary_cases=['BG-MY-05 查验恰4个工作日(=时限上限)→关注P2',
                    'BG-SG-04 已放行但ETA01-30晚于需到货01-23→覆盖0缺口照计',
                    'BG-SG-06 覆盖4,000>需到货3,000→封顶计3,000',
                    'BG-MA-02 扣留但品类不在排期清单→P1非P0'],
    need_dates={'SG海外仓首波': '2026-01-23', 'KL海外仓首波': '2026-01-26', '空运返场': '2026-02-08'},
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
print('stats -> tmp/stats.json')
