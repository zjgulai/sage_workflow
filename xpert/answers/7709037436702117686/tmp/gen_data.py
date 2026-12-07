#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵BloomBaby 休眠店铺复营激活 任务数据生成器
任务：7709037436702117686 商家入驻与开店工作流 > 激活商家店铺（wave08 T5）
场景：休眠店铺激活——12家连续无经营≥180天被标记休眠的店铺申请复营，
      基准日2025-11-07（周五），双11补录窗口（11-10/11-14/11-17三批次）
与参考题差异：休眠复营而非新店首激活；六项复营条件R1~R6（资质30天线/
      保证金足额/违规清零/体检分≥70/承诺书/账户验证）替代新店G1~G6；
      保证金按当前类目标准足额补缴（非首缴比例）；体检四维加权分；
      违规申诉中阻塞；GMV同值按申请编号升序的边界用例
生成：
  attachments/附件01_休眠店铺复营规则.xlsx（RA-01~08）
  attachments/附件02_休眠店铺复营申请池.xlsx（12家）
  attachments/附件03_店铺体检分明细.xlsx（四维加权分）
  attachments/附件04_类目保证金标准与复营批次排期.xlsx
  attachments/附件05_历史违规扣分台账.xlsx
  deliverables/休眠店铺复营激活执行表.xlsx
  tmp/stats.json
判定口径（附件01权威）：
  RA-01 资格=休眠≥180天；R1资质距到期>30天；R2余额≥类目当前标准；R3扣分清零且无申诉中；
        R4体检分≥70(商品40%+服务30%+物流20%+合规10%)；R5承诺书已提交；R6账户验证=通过
  RA-02 R6不通过→不予复营；存在未过条件→待补齐；全过→可复营
  RA-03 批次=可复营按休眠前月均GMV降序(同值按申请编号升序)填11-10批≤6/11-14批≤8/11-17批≤10
  RA-04 处置时限：保证金补缴11-10 12:00；资质年检5wd；违规申诉3wd；体检复检3wd；承诺书当日；验证申诉7wd
  RA-05 预计批次=全部条件解除后最近批次
  RA-06 不予复营→清退流程，余额15个工作日退回，驳回日起180天后可重新入驻
  RA-07 条件通过率分母=12家；批次占比分母=可复营家数
  RA-08 扶持期=激活日起30天；扶持期月GMV<休眠前月均50%→降级出扶持名单
本批结果：可复营8/待补齐3/不予复营1；11-10批6/11-14批2/11-17批0；补缴$1,200
"""
import json, os, sys
from datetime import date, timedelta

_HERE = os.path.dirname(os.path.abspath(__file__))
_PKG = os.path.dirname(_HERE)                       # answers/<tid>
_BASE = os.path.dirname(os.path.dirname(_PKG))      # 仓根
sys.path.insert(0, os.path.join(_BASE, "tmp", "package_template"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

ATT = os.path.join(_PKG, "attachments")
DEL = os.path.join(_PKG, "deliverables")
TMP = _HERE

BASE = date(2025, 11, 7)             # 基准日（周五）
BATCHES = [('11-10批', date(2025, 11, 10), 6),
           ('11-14批', date(2025, 11, 14), 8),
           ('11-17批', date(2025, 11, 17), 10)]
SUPPORT_DAYS = 30                    # RA-08 扶持期
HEALTH_MIN = 70                      # R4 阈值
LIC_MIN_DAYS = 30                    # R1 资质距到期下限
W_ITEM, W_SVC, W_LOG, W_CMP = 0.4, 0.3, 0.2, 0.1


def add_workdays(a, n):
    """自 a 起第 n 个工作日（a 为工作日则计入）"""
    d, c = a, 0
    while True:
        if d.weekday() < 5:
            c += 1
            if c == n:
                return d
        d += timedelta(days=1)


# ============ 类目保证金标准（附件04） ============
CATS = {
 'CAT-01': ('婴儿奶粉', 5000), 'CAT-02': ('喂养用品', 3000), 'CAT-03': ('辅食营养', 4000),
 'CAT-04': ('尿裤湿巾', 3000), 'CAT-05': ('床品家居', 5000), 'CAT-06': ('出行大件', 6000),
 'CAT-07': ('安全座椅', 6000), 'CAT-08': ('玩具早教', 4000), 'CAT-09': ('童装服饰', 3500),
 'CAT-10': ('孕产用品', 2500), 'CAT-11': ('家居收纳', 1500), 'CAT-12': ('洗护用品', 2000),
}

# ============ 复营申请池（12家，附件02数据源） ============
# (申请编号, 店铺名, 英文, 类目, 休眠天数, 休眠前月均GMV, 保证金余额, 资质到期日,
#  违规扣分, 违规申诉状态, 体检四维(商品,服务,物流,合规), 复营承诺书, 账户安全验证)
SHOPS = [
 ('RA-2025-201', '眠豆家纺', 'Miando', 'CAT-05', 210, 38000, 5200, '2027-03-18', 0, '—', (84, 80, 80, 88), '已提交', '通过'),
 ('RA-2025-202', '咕咚碗', 'Gudong', 'CAT-02', 195, 32000, 3100, '2026-08-20', 0, '—', (80, 78, 76, 80), '已提交', '通过'),
 ('RA-2025-203', '拾光童品', 'Shiguang', 'CAT-08', 240, 28000, 4500, '2026-12-05', 0, '—', (86, 84, 84, 86), '已提交', '通过'),
 ('RA-2025-204', '奶雾森林', 'Naiwu', 'CAT-03', 182, 26000, 4000, '2026-05-30', 0, '—', (78, 76, 74, 78), '已提交', '通过'),
 ('RA-2025-205', '绒团团', 'Rongtuan', 'CAT-09', 300, 24000, 3600, '2027-01-12', 0, '—', (76, 74, 70, 70), '已提交', '通过'),
 ('RA-2025-206', '咕叽座椅', 'Guji', 'CAT-07', 270, 22000, 6200, '2026-10-25', 0, '—', (80, 80, 80, 80), '已提交', '通过'),
 ('RA-2025-207', '晨光妈咪', 'Chenguang', 'CAT-10', 200, 22000, 2800, '2026-06-15', 0, '—', (75, 70, 70, 70), '已提交', '通过'),
 ('RA-2025-208', '积木盒子', 'Jimu', 'CAT-08', 185, 18000, 4200, '2026-09-08', 0, '—', (70, 70, 75, 70), '已提交', '通过'),
 ('RA-2025-209', '泡芙推车', 'Paofu', 'CAT-06', 320, 15000, 4800, '2026-11-30', 0, '—', (60, 60, 70, 60), '已提交', '通过'),
 ('RA-2025-210', '星愿奶瓶', 'Xingyuan', 'CAT-02', 190, 13000, 3200, '2025-12-02', 0, '—', (78, 74, 72, 78), '未提交', '通过'),
 ('RA-2025-211', '布丁柜子', 'Buding', 'CAT-11', 365, 9000, 1800, '2026-04-22', 6, '申诉中', (75, 72, 70, 74), '已提交', '通过'),
 ('RA-2025-212', '小鹿斑比', 'Xiaolu', 'CAT-12', 400, 6000, 2200, '2026-02-14', 0, '—', (78, 76, 75, 78), '已提交', '不通过'),
]
assert len(SHOPS) == 12
assert all(s[4] >= 180 for s in SHOPS)   # RA-01 申请资格

# ============ 违规扣分台账（附件05） ============
VIOLATIONS = [
 ('VIO-2024-118', 'RA-2025-201', '眠豆家纺', '描述不符投诉', 3, '2024-09-12', '已清零', '2025-03-12', '扣分满6个月自动清零'),
 ('VIO-2024-203', 'RA-2025-206', '咕叽座椅', '物流时效投诉', 1, '2024-11-05', '已清零', '2025-05-05', '扣分满6个月自动清零'),
 ('VIO-2025-007', 'RA-2025-203', '拾光童品', '延迟发货投诉', 2, '2025-02-20', '已清零', '2025-04-20', '申诉成立后清零'),
 ('VIO-2025-031', 'RA-2025-211', '布丁柜子', '知识产权投诉成立', 6, '2025-04-28', '申诉中', '—', '商家申诉中，扣6分未清零（R3未完结阻塞项）'),
]

# ============ RA 判定规则（附件01权威） ============
RULES = [
 ('RA-01', '复营申请资格与六项条件', '申请资格=连续无经营≥180天被标记休眠的店铺。六项复营条件：R1主体资质=距到期日>30天（不足须先完成年检续期后方可复营）；R2保证金=账户余额≥主营类目当前保证金标准（附件04，足额口径，非新店首缴比例）；R3违规=历史扣分全部清零且无未完结处罚/申诉中记录；R4店铺体检分≥70（附件03四维加权）；R5复营承诺书+店铺资料更新=已提交；R6账户安全验证（法人实名+绑定账户校验）=通过'),
 ('RA-02', '三态判定', '可复营=R1~R6全部通过；待补齐=存在未过条件但均可补救；不予复营=R6账户安全验证=不通过（风控拒绝，含法人实名校验失败/账户安全风险）'),
 ('RA-03', '复营批次排期', '可复营店铺按休眠前月均GMV降序填充（同GMV按申请编号升序）：11-10批≤6家、11-14批≤8家、11-17批≤10家；批次激活日=批次名日期；扶持期=激活日起30天'),
 ('RA-04', '待补齐处置时限', '保证金补缴截止2025-11-10 12:00（逾期顺延至11-17批）；主体资质年检续期5个工作日；违规申诉出具结果3个工作日；店铺体检复检3个工作日；复营承诺书即提即审（当日）；账户验证申诉窗口7个工作日'),
 ('RA-05', '解除与预计批次', '预计解除时间=该店全部未过条件按RA-04时限解除的最晚日期；预计批次=解除后最近一个未满批次；补缴逾期或复检未过顺延至11-17批'),
 ('RA-06', '不予复营处置', '不予复营店铺转店铺清退流程：保证金余额15个工作日内退回原账户，自驳回日起180天后可重新提交入驻申请，账户验证申诉窗口7个工作日'),
 ('RA-07', '统计口径', '条件通过率分母=复营申请店铺总数（本批12家）；批次占比分母=可复营店铺数；金额一律USD'),
 ('RA-08', '复营扶持与降级', '可复营店铺自激活日起享30天复营扶持期（流量加权+新手豁免）；扶持期内月GMV低于该店休眠前月均50%→降级移出扶持名单'),
]

# ============ 计算 ============
def health(dims):
    return round(W_ITEM * dims[0] + W_SVC * dims[1] + W_LOG * dims[2] + W_CMP * dims[3], 1)


info = {}
for s in SHOPS:
    aid, name, en, cat, dd, gmv, bal, exp, pts, appeal, dims, promise, acct = s
    cat_name, std = CATS[cat]
    lic_days = (date.fromisoformat(exp) - BASE).days
    r1 = lic_days > LIC_MIN_DAYS
    r2 = bal >= std
    r3 = (pts == 0) and appeal not in ('申诉中', '未完结')
    h = health(dims)
    r4 = h >= HEALTH_MIN
    r5 = promise == '已提交'
    r6 = acct == '通过'
    gates = {'R1': r1, 'R2': r2, 'R3': r3, 'R4': r4, 'R5': r5, 'R6': r6}
    if not r6:
        verdict = '不予复营'
    elif all(gates.values()):
        verdict = '可复营'
    else:
        verdict = '待补齐'
    topup = max(0, std - bal)
    info[aid] = dict(name=name, en=en, cat=cat, cat_name=cat_name, dd=dd, gmv=gmv,
                     bal=bal, std=std, topup=topup, exp=exp, lic_days=lic_days,
                     pts=pts, appeal=appeal, dims=dims, health=h, promise=promise,
                     acct=acct, gates=gates, verdict=verdict)

ok = [a for a in info if info[a]['verdict'] == '可复营']
pending = [a for a in info if info[a]['verdict'] == '待补齐']
denied = [a for a in info if info[a]['verdict'] == '不予复营']

# 批次填充（RA-03：GMV降序，同值申请编号升序）
rank = sorted(ok, key=lambda a: (-info[a]['gmv'], a))
batch_of, batch_rows = {}, []
i = 0
for bname, bdate, cap in BATCHES:
    for aid in rank[i:i + cap]:
        batch_of[aid] = bname
        batch_rows.append((aid, bname, bdate))
    i += cap

# 待补齐解除时间（RA-04）与预计批次（RA-05）
relief = {
 'RA-2025-209': ('保证金补缴截止11-10 12:00＋体检复检3个工作日→11-11', date(2025, 11, 11), '11-14批'),
 'RA-2025-210': ('资质年检续期5个工作日→11-13＋承诺书即提即审（当日可补）', date(2025, 11, 13), '11-14批'),
 'RA-2025-211': ('违规申诉3个工作日出结果→11-11（成立即清零解除，不成立转不予复营评估）', date(2025, 11, 11), '11-14批'),
}
assert add_workdays(BASE, 3) == date(2025, 11, 11)
assert add_workdays(BASE, 5) == date(2025, 11, 13)
assert add_workdays(BASE, 7) == date(2025, 11, 17)

# ============ 断言（数字自洽） ============
assert sorted(ok) == ['RA-2025-201', 'RA-2025-202', 'RA-2025-203', 'RA-2025-204',
                      'RA-2025-205', 'RA-2025-206', 'RA-2025-207', 'RA-2025-208']
assert sorted(pending) == ['RA-2025-209', 'RA-2025-210', 'RA-2025-211']
assert denied == ['RA-2025-212']
assert [a for a, g in info.items() if not g['gates']['R1']] == ['RA-2025-210']
assert [a for a, g in info.items() if not g['gates']['R2']] == ['RA-2025-209']
assert [a for a, g in info.items() if not g['gates']['R3']] == ['RA-2025-211']
assert [a for a, g in info.items() if not g['gates']['R4']] == ['RA-2025-209']
assert [a for a, g in info.items() if not g['gates']['R5']] == ['RA-2025-210']
assert [a for a, g in info.items() if not g['gates']['R6']] == ['RA-2025-212']
assert info['RA-2025-209']['topup'] == 1200 and info['RA-2025-209']['health'] == 62.0
assert info['RA-2025-204']['bal'] == info['RA-2025-204']['std'] == 4000  # 边界值
assert info['RA-2025-208']['health'] == 71.0 and info['RA-2025-207']['health'] == 72.0
assert info['RA-2025-210']['lic_days'] == 25
assert rank == ['RA-2025-201', 'RA-2025-202', 'RA-2025-203', 'RA-2025-204',
                'RA-2025-205', 'RA-2025-206', 'RA-2025-207', 'RA-2025-208']
assert [a for a in rank[:6]] == [a for a, b, d in batch_rows if b == '11-10批']
assert sorted(a for a, b, d in batch_rows if b == '11-14批') == ['RA-2025-207', 'RA-2025-208']
gmv_total = sum(info[a]['gmv'] for a in ok)
assert gmv_total == 210000
gate_pass = {g: sum(1 for a in info.values() if a['gates'][g]) for g in ('R1', 'R2', 'R3', 'R4', 'R5', 'R6')}
assert gate_pass == {'R1': 11, 'R2': 11, 'R3': 11, 'R4': 11, 'R5': 11, 'R6': 11}
b10 = [a for a, b, d in batch_rows if b == '11-10批']
b14 = [a for a, b, d in batch_rows if b == '11-14批']
assert len(b10) == 6 and len(b14) == 2
print('verdict:', len(ok), len(pending), len(denied), '| batches:', len(b10), len(b14), '| topup 1200 | gmv', gmv_total)

# ============ 附件01 休眠店铺复营规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '复营规则'
write_title(ws, '棉朵BloomBaby · 商家运营中心 · 附件01 休眠店铺复营规则（RA-01~08）', 3)
ws.append(['口径说明：①本规则为平台级休眠店铺治理规则，复营判定与排期须引用规则编号；②工作日=周一至周五；③金额一律USD；④基准日2025-11-07。', '', ''])
ws.append(['规则编号', '规则名称', '规则内容'])
style_header(ws, 3, 3)
for r in RULES:
    ws.append(list(r))
autowidth(ws, [10, 24, 130]); wrap_all(ws)
wb.save(os.path.join(ATT, '附件01_休眠店铺复营规则.xlsx'))

# ============ 附件02 休眠店铺复营申请池 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '复营申请池'
write_title(ws, '棉朵BloomBaby · 附件02 休眠店铺复营申请池（12家，基准日2025-11-07）', 13)
ws.append(['口径说明：①休眠天数=连续无经营天数，≥180天方具申请资格（RA-01）；②休眠前月均GMV为休眠前6个自然月成交均值（USD），是RA-03批次排序字段；③保证金余额为账户当前可动用余额（USD），R2须对照附件04类目当前标准；④资质距到期天数=资质到期日−基准日，R1要求>30天；⑤账户安全验证三态=通过/复核中/不通过，R6不通过→不予复营。', '', '', '', '', '', '', '', '', '', '', '', ''])
ws.append(['申请编号', '店铺名称', '英文标识', '主营类目', '类目名称', '休眠天数', '休眠前月均GMV(USD)', '保证金余额(USD)', '资质到期日', '资质距到期(天)', '违规扣分(分)', '违规申诉状态', '复营承诺书', '账户安全验证'])
style_header(ws, 3, 14)
for s in SHOPS:
    d = info[s[0]]
    ws.append([s[0], s[1], s[2], s[3], d['cat_name'], s[4], s[5], s[6], s[7], d['lic_days'], s[8], s[9], s[11], s[12]])
autowidth(ws, [13, 11, 11, 9, 10, 9, 17, 15, 12, 13, 11, 12, 11, 12]); wrap_all(ws)
ws.append([]); ws.append(['口径', '违规扣分与申诉状态明细见附件05台账；体检分明细见附件03；类目保证金标准见附件04；12家休眠天数182~400天均满足RA-01申请资格。'])
wb.save(os.path.join(ATT, '附件02_休眠店铺复营申请池.xlsx'))

# ============ 附件03 店铺体检分明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '体检分明细'
write_title(ws, '棉朵BloomBaby · 附件03 店铺体检分明细（四维加权，R4阈值≥70）', 8)
ws.append(['口径说明：①体检分=商品品质×40%+服务体验×30%+物流履约×20%+合规记录×10%，保留1位小数；②各维度满分100；③R4=体检分≥70；④复检规则：申请后3个工作日出复检结果，复检通过以复检分计（RA-04）。', '', '', '', '', '', '', ''])
ws.append(['申请编号', '店铺名称', '商品品质(40%)', '服务体验(30%)', '物流履约(20%)', '合规记录(10%)', '体检分(加权)', 'R4判定'])
style_header(ws, 3, 8)
for s in SHOPS:
    d = info[s[0]]
    ws.append([s[0], s[1], s[10][0], s[10][1], s[10][2], s[10][3], d['health'], '通过' if d['gates']['R4'] else '未过'])
autowidth(ws, [13, 11, 13, 13, 13, 13, 12, 10]); wrap_all(ws)
ws.append([]); ws.append(['口径', '泡芙推车体检分62.0<70为唯一未过店；积木盒子71.0为可复营店中最低分。'])
wb.save(os.path.join(ATT, '附件03_店铺体检分明细.xlsx'))

# ============ 附件04 类目保证金标准与复营批次排期 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '保证金标准'
write_title(ws, '棉朵BloomBaby · 附件04 类目保证金标准与复营批次排期', 3)
ws.append(['口径说明：①R2=保证金余额≥主营类目当前保证金标准（足额口径）；②补缴额=类目当前标准−账户余额（仅未过店）；③休眠店铺复营不适用新店首缴比例优惠。', '', ''])
ws.append(['类目编号', '类目名称', '当前保证金标准(USD)'])
style_header(ws, 3, 3)
for c in sorted(CATS):
    ws.append([c, CATS[c][0], CATS[c][1]])
autowidth(ws, [10, 12, 20]); wrap_all(ws)
ws2 = wb.create_sheet('复营批次排期')
write_title(ws2, '复营激活批次排期（RA-03/08）', 5)
ws2.append(['口径说明：可复营店铺按休眠前月均GMV降序填充（同GMV按申请编号升序）；扶持期=激活日起30天。', '', '', '', ''])
ws2.append(['批次', '激活日期', '批次上限(家)', '扶持期', '状态'])
style_header(ws2, 3, 5)
for bname, bdate, cap in BATCHES:
    ws2.append([bname, bdate.isoformat(), cap, f"{bdate.strftime('%m-%d')}~{(bdate + timedelta(days=SUPPORT_DAYS - 1)).strftime('%m-%d')}", '开放'])
autowidth(ws2, [10, 13, 13, 16, 8]); wrap_all(ws2)
wb.save(os.path.join(ATT, '附件04_类目保证金标准与复营批次排期.xlsx'))

# ============ 附件05 历史违规扣分台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '违规扣分台账'
write_title(ws, '棉朵BloomBaby · 附件05 历史违规扣分台账（R3判定依据）', 9)
ws.append(['口径说明：①R3=历史扣分全部清零且无未完结处罚/申诉中记录；②申诉中视为未完结，申诉成立即清零；③仅列示有违规记录的店铺，其余8家无记录视为扣分0。', '', '', '', '', '', '', '', ''])
ws.append(['记录编号', '申请编号', '店铺名称', '违规类型', '扣分(分)', '发生日期', '处理状态', '清零日期', '备注'])
style_header(ws, 3, 9)
for v in VIOLATIONS:
    ws.append(list(v))
autowidth(ws, [13, 13, 11, 16, 9, 12, 10, 12, 44]); wrap_all(ws)
ws.append([]); ws.append(['口径', '布丁柜子VIO-2025-031扣6分申诉中为唯一未完结记录（R3阻塞项）；已清零记录不阻塞R3。'])
wb.save(os.path.join(ATT, '附件05_历史违规扣分台账.xlsx'))

# ============ 交付物 休眠店铺复营激活执行表 ============
wbk = openpyxl.Workbook()
w = wbk.active; w.title = '复营判定总表'
write_title(w, '棉朵BloomBaby · 休眠店铺复营激活执行表——复营判定总表（12家，基准日2025-11-07）', 16)
w.append(['口径说明：R1资质距到期>30天；R2余额≥类目当前标准；R3扣分清零无申诉中；R4体检分≥70；R5承诺书已提交；R6账户验证通过。判定：R6不通过→不予复营；存在未过条件→待补齐；全过→可复营。', '', '', '', '', '', '', '', '', '', '', '', '', '', '', ''])
w.append(['申请编号', '店铺名称', '类目', '休眠天数', '月均GMV(USD)', 'R1资质', 'R2保证金', 'R3违规', 'R4体检', 'R5承诺书', 'R6账户', '判定', '保证金余额/标准', '补缴额(USD)', '体检分', '未过条件明细'])
style_header(w, 3, 16)
GTXT = {True: '✓', False: '✗'}
for s in SHOPS:
    d = info[s[0]]
    fails = []
    if not d['gates']['R1']:
        fails.append(f"R1资质距到期{d['lic_days']}天<30天")
    if not d['gates']['R2']:
        fails.append(f"R2余额${d['bal']:,}<标准${d['std']:,}")
    if not d['gates']['R3']:
        fails.append(f"R3申诉中扣{d['pts']}分未清零")
    if not d['gates']['R4']:
        fails.append(f"R4体检{d['health']}<70")
    if not d['gates']['R5']:
        fails.append('R5承诺书未提交')
    if not d['gates']['R6']:
        fails.append('R6账户验证不通过')
    w.append([s[0], s[1], f"{s[3]} {d['cat_name']}", s[4], s[5],
              GTXT[d['gates']['R1']], GTXT[d['gates']['R2']], GTXT[d['gates']['R3']],
              GTXT[d['gates']['R4']], GTXT[d['gates']['R5']], GTXT[d['gates']['R6']],
              d['verdict'], f"${d['bal']:,}/${d['std']:,}", d['topup'] or '—', d['health'],
              '；'.join(fails) if fails else '—'])
autowidth(w, [13, 11, 16, 9, 14, 8, 9, 8, 8, 10, 8, 9, 17, 12, 8, 52]); wrap_all(w)

w = wbk.create_sheet('可复营排期表')
write_title(w, '可复营店铺批次排期（8家，GMV降序，同值按申请编号升序）', 8)
w.append(['口径说明：批次上限11-10批6家/11-14批8家/11-17批10家；扶持期=激活日起30天（RA-03/08）。', '', '', '', '', '', '', ''])
w.append(['排序', '申请编号', '店铺名称', '休眠前月均GMV(USD)', '批次', '激活日期', '扶持期', '备注'])
style_header(w, 3, 8)
NOTE = {'RA-2025-207': '与咕叽座椅同GMV$22,000，申请编号206<207故其先排，本店为11-10批满6家后首位溢出',
        'RA-2025-206': '与晨光妈咪同GMV$22,000，按申请编号升序先排'}
for i, (aid, bname, bdate) in enumerate(batch_rows, 1):
    d = info[aid]
    w.append([i, aid, d['name'], d['gmv'], bname, bdate.isoformat(),
              f"{bdate.strftime('%m-%d')}~{(bdate + timedelta(days=SUPPORT_DAYS - 1)).strftime('%m-%d')}",
              NOTE.get(aid, '')])
w.append([]); w.append(['汇总', '', '可复营合计', gmv_total, '11-10批6家/11-14批2家/11-17批0家', '', '', ''])
autowidth(w, [6, 13, 11, 18, 10, 12, 14, 60]); wrap_all(w)

w = wbk.create_sheet('待补齐与不予复营')
write_title(w, '待补齐（3家）与不予复营（1家）清单', 7)
w.append(['口径说明：预计解除时间=全部未过条件按RA-04时限解除的最晚日期；预计批次=解除后最近批次（RA-05）。', '', '', '', '', '', '', ''])
w.append(['申请编号', '店铺名称', '判定', '未过条件', '处置路径与时限', '预计解除时间', '预计批次/结论'])
style_header(w, 3, 7)
for aid in pending:
    d = info[aid]
    fails = [g for g in ('R1', 'R2', 'R3', 'R4', 'R5', 'R6') if not d['gates'][g]]
    w.append([aid, d['name'], '待补齐', '+'.join(fails), relief[aid][0],
              relief[aid][1].isoformat(), relief[aid][2]])
w.append(['RA-2025-212', '小鹿斑比', '不予复营', 'R6账户安全验证不通过',
          '转店铺清退流程；保证金余额$2,200十五个工作日退回；验证申诉窗口7个工作日',
          '—', '驳回日起180天后（2026-05-06起）可重新入驻'])
w.append([]); w.append(['备注', '3家待补齐若全部按时解除进入11-14批，合计5家≤该批8家上限；泡芙推车补缴逾期或复检未过顺延11-17批；布丁柜子申诉不成立转不予复营评估。'])
autowidth(w, [13, 11, 10, 26, 70, 14, 40]); wrap_all(w)

w = wbk.create_sheet('条件与批次统计')
write_title(w, '条件通过率与批次占比统计', 4)
w.append(['口径说明：条件通过率分母=申请总数12家（RA-07）；批次占比分母=可复营8家。', '', '', ''])
w.append(['条件', '通过家数', '通过率', '未过店铺'])
style_header(w, 3, 4)
GFAIL = {g: [d['name'] for d in info.values() if not d['gates'][g]] for g in ('R1', 'R2', 'R3', 'R4', 'R5', 'R6')}
GLBL = {'R1': 'R1主体资质', 'R2': 'R2保证金', 'R3': 'R3违规清零', 'R4': 'R4体检分', 'R5': 'R5承诺书', 'R6': 'R6账户验证'}
for g in ('R1', 'R2', 'R3', 'R4', 'R5', 'R6'):
    w.append([GLBL[g], gate_pass[g], pct(gate_pass[g], 12), '、'.join(GFAIL[g])])
w.append([])
w.append(['批次', '家数', '占比(分母=可复营8家)', '店铺'])
w.append(['11-10批', len(b10), pct(len(b10), 8), '、'.join(info[a]['name'] for a, b, d in batch_rows if b == '11-10批')])
w.append(['11-14批', len(b14), pct(len(b14), 8), '、'.join(info[a]['name'] for a, b, d in batch_rows if b == '11-14批')])
w.append(['11-17批', 0, '0/8=0.0%', '—'])
w.append([]); w.append(['判定分布', '可复营8', '待补齐3', '不予复营1'])
autowidth(w, [14, 10, 22, 66]); wrap_all(w)

w = wbk.create_sheet('口径说明')
write_title(w, '口径说明与依据', 2)
for r in [
 ['基准日', '2025-11-07（周五）；工作日=周一至周五'],
 ['规则依据', '附件01 RA-01~08'],
 ['申请资格', '连续无经营≥180天休眠店铺（12家休眠182~400天均满足）'],
 ['判定', 'R6不通过→不予复营；存在未过条件→待补齐；R1~R6全过→可复营'],
 ['R2口径', '余额≥类目当前保证金标准（附件04，足额口径非首缴比例）；补缴额=标准−余额'],
 ['R4口径', '体检分=商品40%+服务30%+物流20%+合规10%≥70'],
 ['批次', '可复营按休眠前月均GMV降序（同值申请编号升序）；11-10批≤6/11-14批≤8/11-17批≤10'],
 ['扶持期', '激活日起30天：11-10批11-10~12-09；11-14批11-14~12-13；11-17批11-17~12-16'],
 ['统计分母', '条件通过率分母=12家；批次占比分母=可复营8家'],
 ['金额单位', 'USD'],
]:
    w.append(list(r))
autowidth(w, [14, 110]); wrap_all(w)
wbk.save(os.path.join(DEL, '休眠店铺复营激活执行表.xlsx'))
print('deliverable saved')

# ============ stats.json ============
stats = {
 'baseline': '2025-11-07', 'shop_total': 12,
 'verdict': {'可复营': len(ok), '待补齐': len(pending), '不予复营': len(denied)},
 'ok': ok, 'pending': pending, 'denied': denied,
 'gate_pass': gate_pass, 'gate_rate': {g: pct(gate_pass[g], 12) for g in gate_pass},
 'topup': {a: info[a]['topup'] for a in info if info[a]['topup'] > 0},
 'health': {a: info[a]['health'] for a in info},
 'lic_days': {a: info[a]['lic_days'] for a in info},
 'batches': {b: [a for a, bn, d in batch_rows if bn == b] for b, d, c in BATCHES},
 'batch_share': {'11-10批': pct(6, 8), '11-14批': pct(2, 8), '11-17批': '0/8=0.0%'},
 'gmv_total_ok': gmv_total,
 'relief_eta': {a: relief[a][1].isoformat() for a in relief},
 'relief_batch': {a: relief[a][2] for a in relief},
 'support': {'11-10批': '11-10~12-09', '11-14批': '11-14~12-13', '11-17批': '11-17~12-16'},
 'tie_break': '咕叽座椅RA-2025-206与晨光妈咪RA-2025-207同GMV$22,000，206<207先排；晨光妈咪为11-10批满6家后首位溢出至11-14批',
 'denied_refund': {'RA-2025-212': 2200},
}
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json saved; verdict 8/3/1; batches 6/2/0; topup', info['RA-2025-209']['topup'])
