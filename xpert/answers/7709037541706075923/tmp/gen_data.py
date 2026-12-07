#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037541706075923 处理消费者数据请求（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby法务与数据合规部 2025年11月 DSR 月度处置台账与SLA跟踪。
# 台账期间2025-11-01~11-30，基准日2025-12-05，报送截止2025-12-08。
# 规则依据附件02 DSR-RULE-001~010：法域判定/9类请求/时限映射（GDPR+30自然日、PIPL+15工作日、
# 撤回同意与营销拒绝+3工作日）/补齐件起算/中止/延期+2个月/例外留存/逾期升级。
# 自包含：受理台账/核验记录/执行回执/基线全部内联；样式复用 tmp/package_template/xlsx_common.py
import json, os, sys, datetime as dt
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

ASOF = dt.date(2025, 12, 5)        # 台账基准日
DUEDATE_REPORT = '2025-12-08'      # 报送截止
HOLIDAYS = {dt.date(2026, 1, 1), dt.date(2026, 1, 2), dt.date(2026, 1, 3)}  # 元旦假期（本窗口内仅登记）

def D(s):
    return dt.date.fromisoformat(s) if s else None

def add_wd(start, n):
    """自 start 次日起第 n 个工作日（周一~周五且非法定节假日）"""
    d = start + dt.timedelta(days=1)
    c = 0
    while True:
        if d.weekday() < 5 and d not in HOLIDAYS:
            c += 1
            if c == n:
                return d
        d += dt.timedelta(days=1)

def add_cd(start, n):
    """自 start 次日起第 n 个自然日"""
    return start + dt.timedelta(days=n)

def add_months(d, m):
    y, mo = d.year, d.month + m
    y += (mo - 1) // 12
    mo = (mo - 1) % 12 + 1
    day = min(d.day, [31, 29 if y % 4 == 0 and (y % 100 != 0 or y % 400 == 0) else 28,
                      31, 30, 31, 30, 31, 31, 30, 31, 30, 31][mo - 1])
    return dt.date(y, mo, day)

# ============================================================
# 主数据：36 条 DSR 受理工单（2025-11-03~11-28 受理）
# (no, 法域, 请求类型, 受理日, 渠道, 请求人类型, 核验结果, 补充要求日, 补齐日,
#  当前状态, 完成/处置日, 备注)
# ============================================================
ROWS = [
 ('01', 'GDPR', '查阅复制', '2025-11-04', '独立站隐私中心', '消费者本人', '一次通过', None, None, '已完成', '2025-12-02', 'CRM/OMS/画像/工单全量导出'),
 ('02', 'GDPR', '查阅复制', '2025-11-05', 'Zendesk工单', '消费者本人', '一次通过', None, None, '已完成', '2025-12-05', '时限日当日办结'),
 ('03', 'PIPL', '查阅复制', '2025-11-06', '天猫国际客服', '消费者本人', '一次通过', None, None, '已完成', '2025-11-26', ''),
 ('04', 'GDPR', '查阅复制', '2025-11-03', '独立站隐私中心', '消费者本人', '一次通过', None, None, '处理中', None, '第三方物流数据人工脱敏中'),
 ('05', 'GDPR', '查阅复制', '2025-11-10', '独立站隐私中心', '消费者本人', '一次通过', None, None, '处理中', None, '复杂请求，延期告知2025-11-28发出'),
 ('06', 'PIPL', '查阅复制', '2025-11-03', '京东国际客服', '消费者本人', '一次通过', None, None, '已完成', '2025-11-28', '黑五工单积压致逾期'),
 ('07', 'GDPR', '查阅复制', '2025-11-11', 'Zendesk工单', '消费者本人', '一次通过', None, None, '部分完成', '2025-12-02', '第三方数据脱敏后部分提供'),
 ('08', 'GDPR', '查阅复制', '2025-11-18', '授权代理（律师函）', '授权代理', '一次通过', None, None, '已拒绝', '2025-12-01', '同一主体30日内第4次重复请求，GDPR Art.12(5)过度请求'),
 ('09', 'PIPL', '更正', '2025-11-10', '微信小程序', '消费者本人', '一次通过', None, None, '已完成', '2025-11-25', '收货地址+手机号更正'),
 ('10', 'GDPR', '更正', '2025-11-12', 'Zendesk工单', '消费者本人', '一次通过', None, None, '已完成', '2025-11-28', '邮箱与宝宝月龄标签更正'),
 ('11', 'PIPL', '更正', '2025-11-17', '天猫国际客服', '消费者本人', '一次通过', None, None, '已完成', '2025-12-04', '实名信息更正'),
 ('12', 'GDPR', '更正', '2025-11-19', '邮件privacy@', '消费者本人', '一次通过', None, None, '部分完成', '2025-12-03', 'CRM/OMS已更正，WMS地址库同步中'),
 ('13', 'PIPL', '更正', '2025-11-05', '微信小程序', '消费者本人', '一次通过', None, None, '已完成', '2025-12-01', '三系统联改排期致逾期'),
 ('14', 'GDPR', '删除', '2025-11-04', '独立站隐私中心', '消费者本人', '一次通过', None, None, '已完成', '2025-11-30', '全系统删除完成'),
 ('15', 'GDPR', '删除', '2025-11-06', 'Zendesk工单', '消费者本人', '一次通过', None, None, '部分完成', '2025-12-04', '发票税务记录法定留存10年→部分删除'),
 ('16', 'PIPL', '删除', '2025-11-07', '京东国际客服', '消费者本人', '一次通过', None, None, '部分完成', '2025-11-28', '交易记录法定留存→部分删除'),
 ('17', 'PIPL', '删除', '2025-11-10', '天猫国际客服', '消费者本人', '一次通过', None, None, '已完成', '2025-12-04', '营销退订回执延迟致逾期'),
 ('18', 'GDPR', '删除', '2025-11-13', 'Amazon EU后台', '消费者本人', '一次通过', None, None, '处理中', None, '画像系统排队执行'),
 ('19', 'PIPL', '删除', '2025-11-11', '微信小程序', '消费者本人', '一次通过', None, None, '处理中', None, 'WMS回执未到'),
 ('20', 'GDPR', '撤回同意', '2025-11-12', '独立站隐私中心', '消费者本人', '一次通过', None, None, '已完成', '2025-11-13', '邮件订阅撤回'),
 ('21', 'PIPL', '撤回同意', '2025-11-13', '微信小程序', '消费者本人', '一次通过', None, None, '已完成', '2025-11-14', '个性化推荐同意撤回'),
 ('22', 'GDPR', '撤回同意', '2025-11-18', 'Zendesk工单', '消费者本人', '一次通过', None, None, '已完成', '2025-11-20', '邮件+推送双渠道撤回'),
 ('23', 'PIPL', '撤回同意', '2025-11-20', '天猫国际客服', '消费者本人', '一次通过', None, None, '已完成', '2025-11-26', 'Twilio短信同步延迟致逾期1天'),
 ('24', 'GDPR', '撤回同意', '2025-11-24', 'Zendesk工单', '消费者本人', '一次通过', None, None, '已完成', '2025-11-25', ''),
 ('25', 'PIPL', '撤回同意', '2025-11-26', '京东国际客服', '消费者本人', '一次通过', None, None, '已完成', '2025-11-28', '短信+推送撤回'),
 ('26', 'GDPR', '撤回同意', '2025-11-27', '邮件privacy@', '消费者本人', '一次通过', None, None, '已完成', '2025-12-01', ''),
 ('27', 'PIPL', '营销拒绝', '2025-11-11', '微信小程序', '消费者本人', '一次通过', None, None, '已完成', '2025-11-12', '短信营销拒绝'),
 ('28', 'GDPR', '营销拒绝', '2025-11-14', 'Zendesk工单', '消费者本人', '一次通过', None, None, '已完成', '2025-11-17', '邮件营销拒绝（GDPR Art.21反对）'),
 ('29', 'PIPL', '营销拒绝', '2025-11-21', '上海体验店柜台', '消费者本人', '一次通过', None, None, '已完成', '2025-11-24', '门店登记电话营销拒绝'),
 ('30', 'GDPR', '营销拒绝', '2025-11-28', 'TikTok Shop后台', '消费者本人', '一次通过', None, None, '已完成', '2025-12-03', '站内信营销拒绝'),
 ('31', 'PIPL', '注销账户', '2025-11-06', '微信小程序', '消费者本人', '一次通过', None, None, '已完成', '2025-11-21', '账户注销，订单记录法定留存已书面说明'),
 ('32', 'GDPR', '注销账户', '2025-11-17', '独立站隐私中心', '消费者本人', '一次通过', None, None, '处理中', None, '注销冷静期确认中'),
 ('33', 'GDPR', '数据可携带', '2025-11-05', '独立站隐私中心', '消费者本人', '一次通过', None, None, '已完成', '2025-12-03', 'JSON机读格式导出'),
 ('34', 'GDPR', '数据可携带', '2025-11-14', 'Zendesk工单', '消费者本人', '一次通过', None, None, '已完成', '2025-12-02', '订单+档案JSON导出'),
 ('35', 'PIPL', '监护人代行使', '2025-11-12', '监护人专线', '监护人', '补充后通过', '2025-11-13', '2025-11-19', '已完成', '2025-12-04', '出生证明+监护关系核验，查阅未成年宝宝档案'),
 ('36', 'GDPR', '限制处理', '2025-11-06', '邮件privacy@', '消费者本人', '未补齐', '2025-11-07', None, '已中止', None, '二次催告2025-11-21仍未补齐'),
]
assert len(ROWS) == 36
RID = lambda no: f'DSR-2511-{no}'

TYPES = ['查阅复制', '撤回同意', '删除', '更正', '营销拒绝', '注销账户', '数据可携带', '监护人代行使', '限制处理']
FAST3 = {'撤回同意', '营销拒绝'}          # 统一3工作日严控口径
EXT_NOTE = {'05': ('2025-11-28', '复杂请求延期')}  # GDPR 延期告知登记

def eff_start(r):
    """起算日：补齐件自补齐日起算，其余自受理日起算（受理次日为第1日）"""
    no, law, typ, recv, ch, rq, idv, sreq, sdone, status, done, note = r
    if idv == '补充后通过':
        return D(sdone)
    return D(recv)

def deadline(r):
    """时限日；延期件返回（延期时限, '延期'）"""
    no, law, typ, recv, ch, rq, idv, sreq, sdone, status, done, note = r
    if status == '已中止':
        return None
    s = eff_start(r)
    if typ in FAST3:
        return add_wd(s, 3)
    if law == 'PIPL':
        return add_wd(s, 15)
    dl = add_cd(s, 30)
    if no in EXT_NOTE:
        return add_months(dl, 2)
    return dl

def overdue_days(r):
    """完成件=完成日-时限日；进行中=基准日-时限日；正数即逾期"""
    no, law, typ, recv, ch, rq, idv, sreq, sdone, status, done, note = r
    dl = deadline(r)
    if dl is None:
        return 0
    ref = D(done) if done else ASOF
    return max(0, (ref - dl).days)

CALC = {}
for r in ROWS:
    no = r[0]
    dl = deadline(r)
    od = overdue_days(r)
    CALC[no] = dict(start=eff_start(r), deadline=dl, overdue=od,
                    extended=no in EXT_NOTE)

# ============ 汇总计算 ============
n_total = len(ROWS)
n_gdpr = sum(1 for r in ROWS if r[1] == 'GDPR')
n_pipl = n_total - n_gdpr
type_count = {t: sum(1 for r in ROWS if r[2] == t) for t in TYPES}
status_count = {}
for r in ROWS:
    status_count[r[9]] = status_count.get(r[9], 0) + 1
CLOSED = [r for r in ROWS if r[9] in ('已完成', '部分完成', '已拒绝')]
OPEN = [r for r in ROWS if r[9] == '处理中']
SUSP = [r for r in ROWS if r[9] == '已中止']
OD_DONE = [r for r in CLOSED if CALC[r[0]]['overdue'] > 0 and r[9] != '已拒绝']
OD_OPEN = [r for r in OPEN if CALC[r[0]]['overdue'] > 0]
n_closed = len(CLOSED)
n_ontime_closed = sum(1 for r in CLOSED if CALC[r[0]]['overdue'] == 0)

print('=== 汇总 ===')
print(f'受理{n_total} GDPR={n_gdpr} PIPL={n_pipl}')
print('类型:', type_count)
print('状态:', status_count)
print(f'完结{n_closed} 按时{n_ontime_closed} 逾期完成{len(OD_DONE)} 进行中逾期{len(OD_OPEN)}')
for r in OD_DONE + OD_OPEN:
    no = r[0]
    print('  逾期', RID(no), r[2], '时限', CALC[no]['deadline'], '完成/基准', r[10] or ASOF,
          '逾期', CALC[no]['overdue'], '天')

# ============================================================
# 附件01 DSR受理工单台账
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '受理台账'
write_title(ws, '棉朵BloomBaby · 附件01 DSR受理工单台账（2025-11月受理36条，台账基准日%s）' % ASOF, 11)
ws.append([])
hdr = ['工单号', '受理日期', '受理渠道', '请求人类型', '法域', '请求类型',
       '身份核验状态', '当前状态', '完成/处置日期', '延期告知', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in ROWS:
    no, law, typ, recv, ch, rq, idv, sreq, sdone, status, done, note = r
    ws.append([RID(no), recv, ch, rq, law, typ, idv, status, done or '—',
               EXT_NOTE[no][0] if no in EXT_NOTE else '—', note])
autowidth(ws, [13, 11, 16, 11, 7, 11, 11, 9, 12, 11, 46]); wrap_all(ws, 4)

ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('台账口径', '本表=2025-11自然月受理的全部数据主体请求（DSR-2511-01~36，受理日2025-11-03~11-28），台账基准日2025-12-05'),
 ('法域口径', '按数据主体常住地与购买渠道站点归属判定：独立站EU/Amazon EU/TikTok UK及欧盟居民=GDPR；天猫国际/京东国际/微信小程序/门店/监护人专线=PIPL'),
 ('状态口径', '当前状态为基准日时点快照：已完成/部分完成/处理中/已拒绝/已中止；完成/处置日期仅完结件填写'),
 ('延期口径', 'DSR-2511-05为复杂请求，延期告知2025-11-28已发出（见附件05升级记录），延期后时限见附件02 DSR-RULE-006'),
 ('身份核验', '核验结果明细见附件03；DSR-2511-35为补充材料后通过（补齐2025-11-19）；DSR-2511-36材料未补齐'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_DSR受理工单台账.xlsx')); print('att01 done')

# ============================================================
# 附件02 DSR处理规则与SLA口径
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'DSR处理规则'
write_title(ws, '棉朵BloomBaby · 附件02 DSR处理规则与SLA口径（DSR-RULE-001~010，基准日%s）' % ASOF, 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件/公式', '处置']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['DSR-RULE-001', '受理与台账口径', '月度台账=自然月受理的全部DSR请求；本月=36条（DSR-2511-01~36，受理日2025-11-03~11-28）；台账基准日%s；报送截止%s' % (ASOF, DUEDATE_REPORT), '全量核验，不得抽样'],
 ['DSR-RULE-002', '法域判定', '按数据主体常住地与购买渠道站点归属：欧盟居民/EU站点（独立站EU、Amazon EU、TikTok UK）=GDPR；中国大陆渠道（天猫国际/京东国际/微信小程序/门店/监护人专线）=PIPL；授权代理件按其代理主体法域', '逐条标注法域'],
 ['DSR-RULE-003', '请求类型（9类）', '查阅复制/更正/删除/撤回同意/营销拒绝/注销账户/数据可携带/限制处理/监护人代行使；一请求多诉求时按主诉求归类并备注', '逐条归类'],
 ['DSR-RULE-004', 'SLA时限映射', 'GDPR请求=受理次日+30自然日；PIPL请求=受理次日+15工作日（周一~周五，法定节假日顺延）；撤回同意与营销拒绝=统一受理次日+3工作日（不分法域的内部严控口径）', '逐条计算时限日'],
 ['DSR-RULE-005', '起算与中止', '受理次日为第1日；身份核验补充材料要求须在受理后3工作日内发出，补齐件时限自材料补齐日起算；补齐前挂起为「已中止」，时限未起算、不计逾期', '以附件03核验记录为准'],
 ['DSR-RULE-006', '延期（仅GDPR）', '复杂GDPR请求可在原时限基础上延长2个月（总时限=受理+3个月），须在首个30日时限内书面告知请求人并说明理由；PIPL不设延期档，超时按逾期升级处置', '延期件须登记告知日'],
 ['DSR-RULE-007', '状态机与完结口径', '已受理→核验中→处理中→已完成/部分完成/已拒绝/已中止；完结=已完成+部分完成+已拒绝（拒绝件须书面答复并说明依据）；完结率=完结数/受理数', '逐条标定状态'],
 ['DSR-RULE-008', '例外留存', '删除/注销请求涉及法定义务留存（发票税务10年、交易记录、召回安全记录）→执行部分删除并书面说明留存依据，状态=部分完成；第三方数据混同时脱敏后部分提供', '留存项须写明依据'],
 ['DSR-RULE-009', '特殊请求人与拒绝', '监护人代行使须核验出生证明或户口+监护关系证明，处理结果单独告知监护人；授权代理须授权书+双方身份核验；明显无依据或过度重复请求可按GDPR Art.12(5)拒绝或收费，拒绝须书面答复', '拒绝/中止件留痕'],
 ['DSR-RULE-010', '逾期判定与升级', '逾期天数=完成日（或基准日，对未完结件）-时限日，按自然日计；逾期件24h内升级DPO并向请求人说明；月度报告须含渠道×类型×法域分布与环比', '逾期件全部升级'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [13, 20, 96, 26]); wrap_all(ws, 4)

ws2 = wb.create_sheet('SLA时限映射表')
ws2.append(['法域', '请求类型', '时限口径', '时限日公式', '适用件数（本月）']); style_header(ws2, 1, 5)
for a, b, c, d, e in [
 ['GDPR', '撤回同意/营销拒绝', '受理次日+3工作日', 'add_workdays(受理日,3)', sum(1 for r in ROWS if r[1] == 'GDPR' and r[2] in FAST3)],
 ['GDPR', '其余7类', '受理次日+30自然日；复杂件告知后续延2个月', '受理日+30天（+2个月）', sum(1 for r in ROWS if r[1] == 'GDPR' and r[2] not in FAST3)],
 ['PIPL', '撤回同意/营销拒绝', '受理次日+3工作日', 'add_workdays(受理日,3)', sum(1 for r in ROWS if r[1] == 'PIPL' and r[2] in FAST3)],
 ['PIPL', '其余7类', '受理次日+15工作日', 'add_workdays(受理日,15)', sum(1 for r in ROWS if r[1] == 'PIPL' and r[2] not in FAST3)],
]:
    ws2.append([a, b, c, d, e])
autowidth(ws2, [8, 20, 46, 28, 16]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('状态机与节假日口径')
ws3.append(['项目', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('完结口径', '完结=已完成+部分完成+已拒绝；未完结=处理中+已中止'),
 ('逾期口径', '逾期天数=完成日（完结件）或基准日（未完结件）-时限日，自然日；逾期率=逾期件数/受理总数'),
 ('工作日口径', '工作日=周一~周五且非法定节假日；本窗口（2025-11~12）中国大陆无法定节假日，登记口径含2026-01-01~01-03元旦假期'),
 ('临界口径', '完成日=时限日判按时（不逾期）；基准日=时限日的未完结件判未到期'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件02_DSR处理规则与SLA口径.xlsx')); print('att02 done')

# ============================================================
# 附件03 身份核验与材料补齐记录
# ============================================================
IDV_DETAIL = {
 '04': ('账号登录态+注册邮箱回链', '2025-11-04'),
 '05': ('账号登录态+注册邮箱回链', '2025-11-11'),
 '08': ('授权书+律师执业证+主体身份', '2025-11-19'),
 '35': ('监护人身份证+出生医学证明+监护关系声明', '2025-11-13'),
 '36': ('注册邮箱回链+人工致电', '2025-11-07'),
}
def idv_method(r):
    no = r[0]
    if no in IDV_DETAIL:
        return IDV_DETAIL[no][0]
    if r[5] == '授权代理':
        return '授权书+双方身份核验'
    return '账号登录态+注册邮箱回链' if r[1] == 'GDPR' else '订单号+手机号校验'

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '身份核验记录'
write_title(ws, '棉朵BloomBaby · 附件03 身份核验与材料补齐记录（36条，DSR-RULE-005/009）', 8)
ws.append([])
hdr = ['工单号', '核验方式', '首次核验日', '核验结果', '补充材料要求日', '材料补齐日', '催告记录', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in ROWS:
    no, law, typ, recv, ch, rq, idv, sreq, sdone, status, done, note = r
    first = IDV_DETAIL.get(no, (None, D(recv) + dt.timedelta(days=1)))[1]
    if isinstance(first, dt.date):
        first = first.isoformat()
    ws.append([RID(no), idv_method(r), first, idv, sreq or '—', sdone or '—',
               '二次催告2025-11-21' if no == '36' else '—',
               {'35': '补齐前时限未起算；补齐后自2025-11-19起算',
                '36': '未补齐→已中止，时限未起算，不计逾期',
                '08': '授权代理资质核验通过，请求实质审查后拒绝'}.get(no, '')])
autowidth(ws, [13, 34, 11, 11, 14, 12, 18, 46]); wrap_all(ws, 4)

ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('核验时限', '身份核验须在受理后3工作日内完成或发出补充材料要求；本月35号件要求日11-13（受理次日）、36号件要求日11-07均合规'),
 ('起算修正', '补充材料件（35）时限自补齐日2025-11-19起算；未补齐件（36）挂起为已中止，时限未起算'),
 ('监护人核验', '35号件核验出生医学证明+监护关系声明；未成年人档案查阅结果单独加密发送监护人'),
 ('代理核验', '08号件由授权代理（律师函）提交，授权书+双方身份核验通过'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_身份核验与材料补齐记录.xlsx')); print('att03 done')

# ============================================================
# 附件04 系统执行回执与例外留存
# ============================================================
SYS_EXEC = {
 '查阅复制': 'CRM会员主档/订单OMS/营销画像/客服Zendesk工单 → 已导出（PDF+CSV）',
 '更正': 'CRM会员主档/订单OMS/WMS地址库 → 已更正并回执',
 '删除': 'CRM/订单OMS/Klaviyo/Zendesk/营销画像 → 已删除',
 '撤回同意': 'Klaviyo邮件/Twilio短信/营销画像 → 已退订停用',
 '营销拒绝': 'Klaviyo/广告受众抑制名单 → 已抑制',
 '注销账户': 'CRM/订单OMS/Klaviyo/营销画像 → 已注销，订单记录留存已说明',
 '数据可携带': 'CRM会员主档/订单OMS → JSON机读格式导出',
 '监护人代行使': '宝宝成长档案/CRM主档 → 脱敏后提供监护人',
 '限制处理': 'CRM会员主档/营销画像 → 限制处理标记（未执行，件已中止）',
}
EXEC_OVERRIDE = {
 '04': 'CRM/OMS已导出；第三方物流轨迹数据人工脱敏中（未回执）',
 '05': '多系统归档数据调取中（复杂请求，延期告知已发）',
 '07': '自有数据已提供；第三方联名活动数据脱敏后部分提供',
 '08': '无系统执行（书面拒绝答复2025-12-01已送达）',
 '12': 'CRM/OMS已更正回执；WMS地址库同步中、回执待补',
 '15': 'CRM/Klaviyo/Zendesk/画像已删除；OMS发票税务记录法定留存10年（已书面说明）→部分删除',
 '16': 'CRM/Klaviyo/画像已删除；OMS交易记录法定留存（已书面说明）→部分删除',
 '17': 'CRM/OMS/Zendesk已删除；Klaviyo退订回执2025-12-03补回（延迟）',
 '18': 'CRM已删除；营销画像系统排队执行',
 '19': 'CRM/OMS已删除；WMS回执未到（逾期瓶颈）',
 '23': 'Klaviyo/画像已退订；Twilio短信同步2025-11-26回执（延迟1天）',
 '31': '账户已注销；订单记录法定留存已书面说明',
 '33': 'CRM/OMS已导出JSON；OMS历史订单归档回执待补',
 '36': '无系统执行（已中止，待身份材料）',
}
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '系统执行回执'
write_title(ws, '棉朵BloomBaby · 附件04 系统执行回执与例外留存（逐请求×系统，基准日%s）' % ASOF, 7)
ws.append([])
hdr = ['工单号', '请求类型', '涉及系统与执行状态', '例外留存依据', '回执缺口', '执行完成日', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in ROWS:
    no, law, typ, recv, ch, rq, idv, sreq, sdone, status, done, note = r
    exec_txt = EXEC_OVERRIDE.get(no, SYS_EXEC[typ])
    gap = {'12': 'WMS地址库回执待补', '33': 'OMS归档回执待补'}.get(no, '—')
    retain = {'15': '发票税务记录留存10年（法定义务）',
              '16': '交易记录法定留存（法定义务）',
              '31': '订单记录法定留存（法定义务）'}.get(no, '—')
    ws.append([RID(no), typ, exec_txt, retain, gap, done or '—', note])
autowidth(ws, [13, 11, 62, 26, 20, 12, 40]); wrap_all(ws, 4)

ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('回执口径', '回执=系统执行完成的确认记录；「回执待补」列数据质量复核项，不改变SLA判定'),
 ('例外留存', '仅法定义务类可留存（发票税务10年/交易记录/订单留存）；留存须向请求人书面说明，对应请求状态=部分完成'),
 ('逾期归因', '17号Klaviyo回执延迟、23号Twilio同步延迟、04号第三方物流数据人工脱敏、19号WMS回执未到为本月逾期技术归因'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_系统执行回执与例外留存.xlsx')); print('att04 done')

# ============================================================
# 附件05 渠道分布与历史基线
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '历史月度基线'
write_title(ws, '棉朵BloomBaby · 附件05 渠道分布与历史基线（2025-09~11月度环比+升级预警记录）', 6)
ws.append([])
hdr = ['月份', '受理件数', '完结件数', '完结率', '逾期件数', '逾期率']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for m, a, c, o in [('2025-09', 24, 22, 2), ('2025-10', 28, 25, 3), ('2025-11', 36, 30, 6)]:
    ws.append([m, a, c, pct(c, a), o, pct(o, a)])
autowidth(ws, [10, 10, 10, 14, 10, 14]); wrap_all(ws, 4)

ws2 = wb.create_sheet('升级与预警记录')
ws2.append(['编号', '日期', '关联工单', '类型', '内容']); style_header(ws2, 1, 5)
for a in [
 ['L-01', '2025-12-04', 'DSR-2511-04', '逾期升级', '进行中逾期（时限12-03）→升级DPO，限期12-08办结并回复请求人'],
 ['L-02', '2025-12-04', 'DSR-2511-19', '逾期升级', '进行中逾期（时限12-02）→升级DPO，WMS回执催办'],
 ['L-03', '2025-12-01', 'DSR-2511-08', '法务复核', '拒绝件已书面答复；授权代理可能异议，法务备查代理资质与重复请求证据'],
 ['L-04', '2025-11-21', 'DSR-2511-36', '催告登记', '身份材料二次催告发出；逾期未补齐转已中止'],
 ['L-05', '2025-11-28', 'DSR-2511-05', '延期登记', 'GDPR复杂请求延期告知发出（首个30日时限内），新时限2026-02-10'],
]:
    ws2.append(a)
autowidth(ws2, [7, 11, 13, 11, 80]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('口径说明')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('基线口径', '9月/10月基线为已归档月度台账；11月为本期待核口径（完结30=已完成25+部分完成4+已拒绝1）'),
 ('逾期率口径', '逾期率=逾期件数/受理件数（受理口径分母）；逾期含逾期完成与进行中逾期'),
 ('环比归因', '11月受理量环比+28.6%（对10月）、+50.0%（对9月），双11/黑五流量峰值叠加客服外包高峰'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件05_渠道分布与历史基线.xlsx')); print('att05 done')

# ============================================================
# deliverable《DSR月度处置台账与SLA跟踪报告.xlsx》（6 sheets）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '月度总览'
write_title(ws, '棉朵BloomBaby · DSR月度处置台账与SLA跟踪报告 · 月度总览（2025-11月 · 基准日%s）' % ASOF, 4)
ws.append([])
ws.append(['项目', '结果', '口径/依据', '备注']); style_header(ws, ws.max_row, 4)
for a, b, c, d in [
 ['受理总量', '36条（GDPR 21 / PIPL 15）', '附件01，DSR-RULE-001/002', '环比10月+28.6%、9月+50.0%'],
 ['类型分布', '查阅复制8/撤回同意7/删除6/更正5/营销拒绝4/注销账户2/数据可携带2/监护人代行使1/限制处理1', 'DSR-RULE-003', '分母=36'],
 ['完结状态', '完结30条=已完成25+部分完成4+已拒绝1（完结率30/36=83.3%）；未完结6条=处理中5+已中止1', 'DSR-RULE-007', '拒绝件书面答复送达'],
 ['SLA核验', '完结按时26条（完结按时率26/30=86.7%）；逾期合计6条（逾期率6/36=16.7%）', 'DSR-RULE-004/010', '逾期完成4+进行中逾期2'],
 ['特殊处置', '延期告知1（05）/拒绝1（08）/中止1（36）/例外留存部分删除2（15/16）/监护人代行使1（35）', 'DSR-RULE-005/006/008/009', '均合规留痕'],
 ['升级与归因', '升级4项（04/19升DPO、08法务复核、36催告）；归因=大促积压+系统回执延迟+人工脱敏', '附件04/05', '改进建议3项'],
]:
    ws.append([a, b, c, d])
autowidth(ws, [13, 62, 26, 30]); wrap_all(ws, 4)

ws = wb.create_sheet('逐请求SLA核验台账')
write_title(ws, '报告 · 逐请求SLA核验台账（36条：起算日/时限日/完成日/逾期标记，DSR-RULE-004/005/006）', 11)
ws.append([])
hdr = ['工单号', '法域', '请求类型', '受理日', '起算日', '时限日', '当前状态', '完成/处置日', 'SLA判定', '逾期天数', '依据']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in ROWS:
    no, law, typ, recv, ch, rq, idv, sreq, sdone, status, done, note = r
    c = CALC[no]
    if status == '已中止':
        verdict, dltxt = '中止（时限未起算）', '—'
    else:
        dl = c['deadline']
        dltxt = dl.isoformat() + ('（延期后）' if c['extended'] else '')
        if c['overdue'] > 0:
            verdict = '逾期完成' if done else '进行中逾期'
        else:
            verdict = '按时' if done else '未到期'
    basis = '补齐日%s起算' % sdone if idv == '补充后通过' else ('材料未补齐' if status == '已中止' else '受理次日起算')
    if c['extended']:
        basis += '；延期告知%s' % EXT_NOTE[no][0]
    ws.append([RID(no), law, typ, recv, c['start'].isoformat(), dltxt, status,
               done or '—', verdict, c['overdue'] or '—', basis])
autowidth(ws, [13, 7, 11, 11, 11, 20, 9, 12, 14, 9, 34]); wrap_all(ws, 4)

ws = wb.create_sheet('类型法域分布')
write_title(ws, '报告 · 类型×法域交叉分布与渠道分布（分母=36）', 5)
ws.append([])
ws.append(['请求类型', 'GDPR', 'PIPL', '合计', '占比']); style_header(ws, ws.max_row, 5)
for t in TYPES:
    g = sum(1 for r in ROWS if r[2] == t and r[1] == 'GDPR')
    p = sum(1 for r in ROWS if r[2] == t and r[1] == 'PIPL')
    ws.append([t, g, p, g + p, pct(g + p, n_total)])
ws.append(['合计', n_gdpr, n_pipl, n_total, '36/36=100.0%'])
ws.append([])
ws.append(['受理渠道', '件数', '占比', '', '']); style_header(ws, ws.max_row, 5)
ch_count = {}
for r in ROWS:
    ch_count[r[4]] = ch_count.get(r[4], 0) + 1
for ch, n in sorted(ch_count.items(), key=lambda x: -x[1]):
    ws.append([ch, n, pct(n, n_total), '', ''])
autowidth(ws, [16, 8, 8, 8, 14]); wrap_all(ws, 4)

ws = wb.create_sheet('逾期与升级清单')
write_title(ws, '报告 · SLA逾期清单（6条：逾期完成4+进行中逾期2）与升级记录（4项）', 7)
ws.append([])
ws.append(['工单号', '法域/类型', '时限日', '完成/基准日', '逾期天数', '归因', '升级处置']); style_header(ws, ws.max_row, 7)
ODINFO = {
 '04': ('第三方物流数据人工脱敏中', '12-04升级DPO，限期12-08办结'),
 '06': ('黑五工单积压，导出排队', '已办结，回溯说明请求人'),
 '13': ('CRM/OMS/WMS三系统联改排期', '已办结，联改流程优化'),
 '17': ('Klaviyo退订回执延迟（12-03补回）', '已办结，回执监控接入预警'),
 '19': ('WMS删除回执未到', '12-04升级DPO，回执催办'),
 '23': ('Twilio短信同步延迟1天', '已办结，自动化退订链路立项'),
}
for r in OD_DONE + OD_OPEN:
    no = r[0]
    ws.append([RID(no), '%s/%s' % (r[1], r[2]), CALC[no]['deadline'].isoformat(),
               (r[10] or ASOF.isoformat()), CALC[no]['overdue'],
               ODINFO[no][0], ODINFO[no][1]])
ws.append([])
ws.append(['编号', '日期', '关联工单', '类型', '内容', '', '']); style_header(ws, ws.max_row, 7)
for a in [
 ['L-01', '2025-12-04', 'DSR-2511-04', '逾期升级', '进行中逾期→升级DPO，限期12-08办结并回复'],
 ['L-02', '2025-12-04', 'DSR-2511-19', '逾期升级', '进行中逾期→升级DPO，WMS回执催办'],
 ['L-03', '2025-12-01', 'DSR-2511-08', '法务复核', '拒绝件答复送达；代理异议风险备查'],
 ['L-04', '2025-11-21', 'DSR-2511-36', '催告登记', '二次催告；逾期未补齐转已中止'],
]:
    ws.append(a + ['', ''])
autowidth(ws, [13, 15, 11, 12, 9, 44, 40]); wrap_all(ws, 4)

ws = wb.create_sheet('特殊处置与例外留存')
write_title(ws, '报告 · 特殊处置核验（延期/拒绝/中止/监护人/例外留存）', 5)
ws.append([])
ws.append(['工单号', '情形', '核验要点', '结论', '依据']); style_header(ws, ws.max_row, 5)
for a in [
 ['DSR-2511-05', 'GDPR延期', '复杂请求；延期告知2025-11-28≤原时限12-10；新时限=原时限+2个月=2026-02-10', '合规，不逾期', 'DSR-RULE-006'],
 ['DSR-2511-08', '拒绝', '同一主体30日内第4次重复查阅；授权代理资质已核；答复12-01≤时限12-18', '合规，计入完结', 'GDPR Art.12(5)，DSR-RULE-009'],
 ['DSR-2511-36', '中止', '身份材料二次催告仍未补齐；时限未起算', '不计逾期', 'DSR-RULE-005'],
 ['DSR-2511-35', '监护人代行使', '出生医学证明+监护关系材料11-19补齐；时限自补齐日起算12-10；完成12-04', '按时', 'DSR-RULE-005/009'],
 ['DSR-2511-15', '例外留存', '发票税务记录法定留存10年→部分删除+书面说明', '部分完成合规', 'DSR-RULE-008'],
 ['DSR-2511-16', '例外留存', '交易记录法定留存→部分删除+书面说明', '部分完成合规', 'DSR-RULE-008'],
 ['DSR-2511-07', '第三方脱敏', '第三方联名活动数据脱敏后部分提供', '部分完成合规', 'DSR-RULE-008'],
 ['DSR-2511-12', '同步中', 'CRM/OMS已更正；WMS地址库同步中，回执待补', '部分完成，列复核项', 'DSR-RULE-007'],
 ['DSR-2511-33', '回执待补', 'JSON导出完成；OMS历史订单归档回执待补', '完成，列复核项', '附件04'],
]:
    ws.append(a)
autowidth(ws, [13, 13, 66, 16, 22]); wrap_all(ws, 4)

ws = wb.create_sheet('口径说明')
write_title(ws, '报告 · 口径说明（全部数字可由附件01~05独立复算）', 2)
ws.append([])
ws.append(['说明项', '内容']); style_header(ws, ws.max_row, 2)
for a, b in [
 ('受理口径', '自然月受理36条（DSR-2511-01~36，受理日2025-11-03~11-28）；基准日2025-12-05'),
 ('法域口径', '欧盟居民/EU站点=GDPR 21条；中国大陆渠道=PIPL 15条（DSR-RULE-002）'),
 ('时限口径', 'GDPR受理次日+30自然日；PIPL受理次日+15工作日；撤回同意/营销拒绝统一+3工作日；复杂GDPR件告知后+2个月（DSR-RULE-004/006）'),
 ('起算口径', '受理次日为第1日；补充材料件自补齐日起算（35号=11-19）；未补齐件中止不起算（36号）'),
 ('完结口径', '完结=已完成25+部分完成4+已拒绝1=30条；完结率30/36=83.3%；完结按时率26/30=86.7%'),
 ('逾期口径', '逾期天数=完成日或基准日-时限日（自然日）；逾期6条=逾期完成4+进行中逾期2；逾期率6/36=16.7%'),
 ('环比口径', '逾期率9月2/24=8.3%→10月3/28=10.7%→11月6/36=16.7%；受理量环比+28.6%/+50.0%'),
]:
    ws.append([a, b])
autowidth(ws, [14, 110]); wrap_all(ws, 4)
wb.save(os.path.join(DEL, 'DSR月度处置台账与SLA跟踪报告.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    asof=ASOF.isoformat(), report_due=DUEDATE_REPORT,
    total=n_total, gdpr=n_gdpr, pipl=n_pipl,
    type_count=type_count, status_count=status_count,
    channel_count=ch_count,
    closed=n_closed, closed_rate='30/36=83.3%',
    ontime_closed=n_ontime_closed, ontime_rate='26/30=86.7%',
    overdue_total=len(OD_DONE) + len(OD_OPEN), overdue_rate='6/36=16.7%',
    overdue_done={RID(r[0]): CALC[r[0]]['overdue'] for r in OD_DONE},
    overdue_open={RID(r[0]): CALC[r[0]]['overdue'] for r in OD_OPEN},
    deadlines={RID(r[0]): (CALC[r[0]]['deadline'].isoformat() if CALC[r[0]]['deadline'] else None) for r in ROWS},
    special={'extended': 'DSR-2511-05→2026-02-10', 'refused': 'DSR-2511-08',
             'suspended': 'DSR-2511-36', 'guardian': 'DSR-2511-35补齐11-19→时限12-10',
             'retention_partial': ['DSR-2511-15', 'DSR-2511-16'],
             'receipt_gap': ['DSR-2511-12', 'DSR-2511-33']},
    baseline={'2025-09': dict(n=24, closed=22, overdue=2), '2025-10': dict(n=28, closed=25, overdue=3),
              '2025-11': dict(n=36, closed=30, overdue=6)},
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
