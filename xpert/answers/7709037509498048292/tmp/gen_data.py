#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037509498048292 商品下架与召回协同工作流 > 识别商品下架范围（wave09 T3）
场景：棉朵BloomBaby品质与合规部。玩具新国标 GB 6675.1-2025 于 2026-03-01 强制
实施（过渡政策：实施日前已生产批次可售至 2026-08-31）。2026-04-08 市场监管总局
玩具专项抽查通报+全渠道限期自查，须于 2026-04-15 前完成国内渠道玩具类目全部
SKU 的新国标符合性排查与下架范围界定。数据基准 2026-04-10。
与参考题（7705057634844118847，批次质量事故召回：领料记录定位受影响批次+
资质缺失渠道下架双线）差异：本题为法规变更下架单线——圈定维度=新国标检测
结论×批次生产日期分层（立即冻结 vs 限期销售），不追溯已售，渠道=国内渠道
（自营商城/天猫/京东/抖音/门店），判定粒度=批次而非SKU（混批SKU拆分）。
产出：attachments 5份 + deliverables 1份 + tmp/stats.json
所有数字由本脚本按明细数据实际计算，保证可由附件独立复算。
"""
import json, os, sys
ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from openpyxl.styles import PatternFill, Font
from xlsx_common import style_header, autowidth, write_title, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037509498048292")
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")

IMPL_DATE = "2026-03-01"          # 新国标实施日
TRANS_END = "2026-08-31"          # 过渡期销售截止
BASELINE = "2026-04-10"           # 数据基准
WARES = ["杭州主仓", "广州仓", "成都仓", "门店在架", "在途"]
CHANNELS = ["自营商城", "天猫旗舰", "京东旗舰", "抖音小店", "线下门店"]

# ============================================================
# SKU 主数据
# key: sku -> (品名, 类目, 适用GB6675, 检测结论, 不合格项说明,
#              新标报告编号, 证书有效期, batches=[(批次号,生产日期,[5仓/在途],近90天已售)])
# ============================================================
TOY_SKUS = [
    # --- 不合规 7 ---
    ("TY-RD03", "婴儿布艺手摇铃", "玩具-布艺安抚", True, "不合格",
     "小部件抗拉强度 62N<90N（新标条款5.3）", "JC-GB6675-2602188", "2026-09-30",
     [("RK-TY-20260115-03", "2026-01-15", [180, 90, 60, 45, 0], 890),
      ("RK-TY-20260320-01", "2026-03-20", [220, 110, 0, 0, 150], 95)]),
    ("TY-PL05", "毛绒安抚玩偶", "玩具-毛绒", True, "不合格",
     "软体填充玩具表面闪燃蔓延 12s<30s（新标条款5.7）", "JC-GB6675-2602215", "2026-10-31",
     [("RK-TY-20251108-02", "2025-11-08", [240, 120, 80, 30, 0], 520)]),
    ("TY-EL06", "电子音乐安抚海马", "玩具-电子", True, "不合格",
     "近耳玩具连续声压级 82dB>75dB（新标新增条款4.9）", "JC-GB6675-2602312", "2026-11-30",
     [("RK-TY-20260305-01", "2026-03-05", [310, 140, 95, 0, 120], 240)]),
    ("TY-PZ08", "磁力片积木60片装", "玩具-拼插建构", True, "不合格",
     "小磁体磁通量指数 87kG²mm²≥50（新标加严条款5.11）", "JC-GB6675-2602377", "2026-12-31",
     [("RK-TY-20260210-01", "2026-02-10", [150, 80, 50, 25, 0], 180),
      ("RK-TY-20260402-01", "2026-04-02", [90, 0, 0, 0, 200], 30)]),
    ("TY-KT11", "厨房过家家套装", "玩具-角色扮演", True, "不合格",
     "表面涂层可迁移元素铅 21.3mg/kg>13.5mg/kg（新标加严条款4.4）", "JC-GB6675-2602401", "2026-10-15",
     [("RK-TY-20251220-04", "2025-12-20", [200, 100, 70, 40, 0], 350)]),
    ("TY-CR09", "拼接爬行垫", "玩具-地垫", True, "不合格",
     "发泡材料甲酰胺残留 340mg/kg>200mg/kg（新标新增条款4.6）", "JC-GB6675-2602443", "2026-11-15",
     [("RK-TY-20260118-02", "2026-01-18", [320, 160, 110, 55, 0], 610)]),
    ("TY-BL12", "乳胶气球派对套装", "玩具-派对", True, "不合格",
     "乳胶制品亚硝胺迁移 0.12mg/kg>0.05mg/kg（新标新增条款4.7）", "JC-GB6675-2602489", "2026-09-15",
     [("RK-TY-20251015-01", "2025-10-15", [60, 30, 15, 10, 0], 210)]),
    # --- 合规 7 ---
    ("TY-BB01", "布书启蒙套装", "玩具-布艺早教", True, "全项合格", "—",
     "JC-GB6675-2601102", "2027-03-31",
     [("RK-TY-20250912-01", "2025-09-12", [400, 200, 130, 80, 0], 1150)]),
    ("TY-BB02", "硅胶牙胶摇铃", "玩具-口欲期", True, "全项合格", "—",
     "JC-GB6675-2601255", "2027-01-31",
     [("RK-TY-20260110-02", "2026-01-10", [350, 180, 110, 60, 0], 980)]),
    ("TY-MB04", "原木积木48粒装", "玩具-木制建构", True, "全项合格", "—",
     "JC-GB6675-2603120", "2027-04-30",
     [("RK-TY-20260310-01", "2026-03-10", [280, 150, 90, 50, 0], 45)]),
    ("TY-BT07", "洗澡戏水玩具组", "玩具-戏水", True, "全项合格", "—",
     "JC-GB6675-2512708", "2026-06-30",
     [("RK-TY-20251205-03", "2025-12-05", [250, 120, 80, 40, 0], 620)]),
    ("TY-ST10", "彩虹叠叠杯", "玩具-拼叠", True, "全项合格", "—",
     "JC-GB6675-2601088", "2027-02-28",
     [("RK-TY-20260208-01", "2026-02-08", [180, 100, 60, 30, 0], 540)]),
    ("TY-FG13", "森林动物指偶", "玩具-布艺安抚", True, "全项合格", "—",
     "JC-GB6675-2511440", "2027-05-31",
     [("RK-TY-20251120-02", "2025-11-20", [150, 80, 50, 25, 0], 470)]),
    ("TY-SL14", "室内折叠滑梯", "玩具-运动大件", True, "全项合格", "—",
     "JC-GB6675-2601331", "2027-03-15",
     [("RK-TY-20260125-01", "2026-01-25", [80, 40, 25, 10, 0], 130)]),
]
NONToy_SKUS = [
    ("FD-HB15", "保温学饮杯", "喂养用品", False, "不适用",
     "食品接触材料GB4806管辖，非玩具类目", "JC-GB4806-2600421", "2027-06-30", []),
    ("CL-OP16", "婴儿连体爬服", "婴幼儿纺织品", False, "不适用",
     "婴幼儿纺织品GB31701管辖，非玩具类目", "JC-GB31701-2600133", "2027-08-31", []),
]

# SKU×渠道在售状态：1=在售, 0=未上架, 2=审核中
CH_STATUS = {
    "TY-RD03": [1, 1, 1, 1, 1],
    "TY-PL05": [1, 1, 1, 0, 1],
    "TY-EL06": [1, 1, 0, 1, 0],
    "TY-PZ08": [2, 1, 1, 1, 0],
    "TY-KT11": [1, 1, 1, 1, 1],
    "TY-CR09": [1, 1, 0, 0, 1],
    "TY-BL12": [0, 1, 2, 1, 0],
    "TY-BB01": [1, 1, 1, 1, 1],
    "TY-BB02": [1, 1, 1, 0, 1],
    "TY-MB04": [0, 1, 1, 1, 0],
    "TY-BT07": [1, 1, 0, 0, 1],
    "TY-ST10": [0, 1, 0, 1, 0],
    "TY-FG13": [1, 1, 0, 0, 0],
    "TY-SL14": [1, 0, 0, 0, 1],
}
NEW_LISTING_APPS = [
    ("TY-PZ08", "磁力片积木60片装", "自营商城", "2026-04-02", "审核中", "驳回（不合规SKU，RC-08）"),
    ("TY-BL12", "乳胶气球派对套装", "京东旗舰", "2026-04-06", "审核中", "驳回（不合规SKU，RC-08）"),
    ("TY-ST10", "彩虹叠叠杯", "京东旗舰", "2026-04-08", "审核中", "正常推进（合规SKU，附新标报告）"),
]

# ============================================================
# 派生计算
# ============================================================
def is_noncomp(sku_row):
    return sku_row[4] == "不合格"

NONCOMP = [s for s in TOY_SKUS if is_noncomp(s)]
COMP = [s for s in TOY_SKUS if not is_noncomp(s)]
assert len(NONCOMP) == 7 and len(COMP) == 7

FREEZE, TRANS = [], []   # (sku,品名,批次,生产日期,[5仓],已售)
for sku, name, cat, app, concl, viol, rep, exp, batches in TOY_SKUS:
    for bno, pd, qty, sold in batches:
        rec = (sku, name, bno, pd, qty, sold)
        if is_noncomp((sku, name, cat, app, concl, viol, rep, exp, batches)):
            (FREEZE if pd >= IMPL_DATE else TRANS).append(rec)
assert len(FREEZE) == 3 and len(TRANS) == 6

def colsum(recs, i):
    return sum(r[4][i] for r in recs)

fz_by_wh = [colsum(FREEZE, i) for i in range(5)]
fz_stock = sum(fz_by_wh[:4]); fz_transit = fz_by_wh[4]
fz_total = fz_stock + fz_transit
tr_by_wh = [colsum(TRANS, i) for i in range(5)]
tr_total = sum(tr_by_wh[:4]) + tr_by_wh[4]
nc_exposure = fz_total + tr_total
nc_sold = sum(b[3] for s in NONCOMP for b in s[8])
sold_filed = sum(r[5] for r in FREEZE)
sold_normal = nc_sold - sold_filed

comp_stock = sum(sum(b[2]) for s in COMP for b in s[8])

# 渠道动作
act_immediate, act_trans, act_keep = [], [], []
for sku, name, *_ in TOY_SKUS:
    st = CH_STATUS[sku]
    nonc = sku in {s[0] for s in NONCOMP}
    has_trans_batch = nonc and any(r[0] == sku for r in TRANS)
    has_freeze_only = nonc and not has_trans_batch
    for ch, v in zip(CHANNELS, st):
        if v == 1:
            if has_freeze_only:
                act_immediate.append((sku, ch))
            elif has_trans_batch:
                act_trans.append((sku, ch))
            else:
                act_keep.append((sku, ch))
assert len(act_immediate) == 3 and len(act_trans) == 22 and len(act_keep) == 21
assert len([a for a in NEW_LISTING_APPS if a[5].startswith("驳回")]) == 2

fmt = lambda n: f"{n:,}"
WARN_FILL = PatternFill("solid", fgColor="FCE4D6")
TRANS_FILL = PatternFill("solid", fgColor="FFF2CC")

# ============================================================
# 附件01 新国标实施通告与判定规则（2 sheets）
# ============================================================
notice = [
    ("通告编号", "GB-DL-2026-0408（玩具新国标下架范围界定专项）"),
    ("发文依据", "市场监管总局2026-04-08玩具产品质量安全专项抽查通报暨网络交易平台限期自查通知"),
    ("涉及标准", "GB 6675.1-2025《玩具安全 第1部分：基本规范》及GB 6675.2/.3/.4-2025配套分部分标准（统称\"玩具新国标\"）"),
    ("标准发布日", "2025-06-30"),
    ("标准实施日", "2026-03-01（自实施日起，不符合新国标的玩具不得生产、销售和进口）"),
    ("过渡政策", "实施日前（≤2026-02-29）已生产的不合规批次可继续销售至2026-08-31 24:00；销售页面/价签须标注「过渡期商品」"),
    ("自查范围", "平台国内渠道（自营商城/天猫旗舰/京东旗舰/抖音小店/线下门店）在售玩具类目全部SKU"),
    ("不适用边界", "非玩具类目SKU（适用其各自管辖标准）；跨境站点销售（Amazon/独立站/TikTok Shop/MercadoLibre等适用当地法规）"),
    ("完成时限", "2026-04-15前完成界定并回传渠道与属地监管"),
    ("数据基准", "2026-04-10 24:00"),
    ("发起部门", "品质与合规部商品安全组"),
]

RC_RULES = [
    ["RC-01", "任务口径", "本专项为法规变更下架线：界定=「不合规SKU×批次×渠道」三要素；不追溯已售（与质量事故召回线本质区别），仅实施日后批次成交留档上报。", "与召回线区分"],
    ["RC-02", "适用范围", "GB6675适用于供14岁以下儿童玩耍的产品；判定以商品一级类目=玩具类目为准；非玩具类目按其管辖标准（如GB4806/GB31701）不适用本标准；跨境站点销售不适用。", "类目适用性先行"],
    ["RC-03", "不合规判定", "以新国标检测报告结论为准：任一强制检测项（机械物理/燃烧/化学迁移/声压/磁体等）不合格即判定该SKU不合规；无新标报告或报告过期一律先送检。", "检测结论唯一依据"],
    ["RC-04", "批次分界", "以批次生产日期×实施日2026-03-01分层：生产日期≥2026-03-01的不合规批次=立即冻结批次；生产日期≤2026-02-29的不合规批次=限期销售批次；同一SKU可跨层（混批拆分）。", "批次级判定，禁止SKU一刀切"],
    ["RC-05", "立即冻结处置", "实施日后批次：在库立即冻结（分仓盘点）、在途拦截拒收退供、对应渠道立即下架；该SKU若无过渡期批次则SKU级立即下架。", "24h内执行"],
    ["RC-06", "限期销售处置", "实施日前批次：可售至2026-08-31 24:00，页面/价签标注「过渡期商品」；到期自动下架并盘点剩余库存退供/销毁；不得新建补货订单。", "限期+标注双要素"],
    ["RC-07", "已售口径", "已售商品不召回不追溯不通知消费者；但实施日后生产批次自实施日起的成交记录须脱敏留档并上报属地监管。", "留档≠召回"],
    ["RC-08", "新上架禁令", "不合规SKU不得新增上架任何渠道；审核中的新上架申请一律驳回并留痕；未上架渠道标记不得上架。", "申请驳回留痕"],
    ["RC-09", "合规品口径", "新标检测全项合格的SKU正常可售，不受生产日期限制（含实施日后生产批次）；证书临期按TS-05预警。", "过渡期规则仅约束不合规品"],
    ["RC-10", "复算约束", "所有数量须可由附件明细复算：批次分仓合计=SKU合计=范围合计；渠道动作=在售矩阵逐格判定。", "数字自洽"],
]
wb = openpyxl.Workbook()
wsA = wb.active; wsA.title = "法规变更通告"
wsA.cell(row=1, column=1, value="棉朵BloomBaby · 附件01 玩具新国标实施与专项自查通告（GB-DL-2026-0408）").font = Font(bold=True, size=12)
wsA.append([]); wsA.append(["字段", "内容"])
style_header(wsA, 3, 2)
r = 4
for k, v in notice:
    wsA.cell(row=r, column=1, value=k); wsA.cell(row=r, column=2, value=v); r += 1
autowidth(wsA, [14, 110]); wrap_all(wsA, min_row=4)
wsB = wb.create_sheet("判定规则RC-01~10")
hdr = ["规则编号", "规则名称", "规则内容", "执行要点"]
write_title(wsB, "棉朵BloomBaby · 附件01 下架范围判定规则（RC-01~RC-10）· 数据基准2026-04-10", len(hdr))
for j, h in enumerate(hdr, 1):
    wsB.cell(row=2, column=j, value=h)
style_header(wsB, 2, len(hdr))
for i, row in enumerate(RC_RULES):
    for j, v in enumerate(row, 1):
        wsB.cell(row=3 + i, column=j, value=v)
autowidth(wsB, [9, 14, 100, 20]); wrap_all(wsB, min_row=3)
r = 3 + len(RC_RULES) + 1
wsB.cell(row=r, column=1, value="口径说明：RC-01~RC-10为本专项判定基线；与附件05 TS-01~TS-06执行规则配套使用——RC定\"判定\"，TS定\"执行\"。")
wsB.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(hdr))
wb.save(os.path.join(ATT, "附件01_新国标实施通告与判定规则.xlsx"))

# ============================================================
# 附件02 玩具类SKU新国标符合性检测台账（2 sheets）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "SKU符合性台账"
hdr = ["SKU", "品名", "一级类目", "适用年龄", "是否适用GB6675", "新标检测报告编号",
       "报告日期", "证书有效期", "检测结论", "判定结果"]
write_title(ws, "棉朵BloomBaby · 附件02 SKU新国标符合性台账（16个SKU，检测口径=GB 6675.1-2025及配套分部分，数据基准2026-04-10）", len(hdr))
for j, h in enumerate(hdr, 1):
    ws.cell(row=2, column=j, value=h)
style_header(ws, 2, len(hdr))
AGE = {"TY-RD03": "0-3岁", "TY-PL05": "0-3岁", "TY-EL06": "0-3岁", "TY-PZ08": "3-6岁",
       "TY-KT11": "3-6岁", "TY-CR09": "0-3岁", "TY-BL12": "3-8岁", "TY-BB01": "0-2岁",
       "TY-BB02": "0-1岁", "TY-MB04": "3-6岁", "TY-BT07": "0-3岁", "TY-ST10": "0-3岁",
       "TY-FG13": "0-3岁", "TY-SL14": "2-6岁", "FD-HB15": "0-3岁", "CL-OP16": "0-2岁"}
r = 3
for sku, name, cat, app, concl, viol, rep, exp, batches in TOY_SKUS + NONToy_SKUS:
    verdict = "不适用（排除）" if not app else ("不合规→下架范围" if concl == "不合格" else "合规→保留在售")
    row = [sku, name, cat, AGE[sku], "是" if app else "否", rep, "2026-02~03" if app else "—",
           exp, concl if app else "不适用", verdict]
    for j, v in enumerate(row, 1):
        ws.cell(row=r, column=j, value=v)
    if concl == "不合格":
        for j in range(1, len(hdr) + 1):
            ws.cell(row=r, column=j).fill = WARN_FILL
    elif not app:
        for j in range(1, len(hdr) + 1):
            ws.cell(row=r, column=j).fill = PatternFill("solid", fgColor="F2F2F2")
    r += 1
autowidth(ws, [9, 16, 13, 8, 13, 17, 10, 11, 9, 14]); wrap_all(ws, min_row=3)
ws.cell(row=r + 1, column=1, value="口径说明：①是否适用GB6675以一级类目为准（RC-02）；②判定结果=「不合规→下架范围/合规→保留在售/不适用（排除）」三档；③TY-BT07证书2026-06-30到期触发TS-05黄牌预警（不下架）；④TY-MB04为2026-03-10生产但已按新标全项检测合格（RC-09可售）。")
ws.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=len(hdr))

ws2 = wb.create_sheet("不合格项检测明细")
hdr2 = ["SKU", "品名", "不合格检测项", "新标条款", "限值要求", "实测值", "判定"]
rows2 = [
    ["TY-RD03", "婴儿布艺手摇铃", "小部件抗拉强度（可触及小零件拉力测试）", "GB 6675.2-2025 条款5.3（加严）", "90N保压10s不脱落", "62N脱落", "不合格"],
    ["TY-PL05", "毛绒安抚玩偶", "软体填充玩具表面闪燃蔓延时间", "GB 6675.2-2025 条款5.7", "≥30s", "12s", "不合格"],
    ["TY-EL06", "电子音乐安抚海马", "近耳玩具连续声压级", "GB 6675.2-2025 条款4.9（新增）", "≤75dB", "82dB", "不合格"],
    ["TY-PZ08", "磁力片积木60片装", "小磁体磁通量指数", "GB 6675.2-2025 条款5.11（加严）", "＜50kG²mm²或可完全吞入测试通过", "87kG²mm²且可脱出", "不合格"],
    ["TY-KT11", "厨房过家家套装", "表面涂层可迁移元素-铅", "GB 6675.4-2025 条款4.4（限值加严）", "≤13.5mg/kg", "21.3mg/kg", "不合格"],
    ["TY-CR09", "拼接爬行垫", "发泡材料甲酰胺残留量", "GB 6675.4-2025 条款4.6（新增）", "≤200mg/kg", "340mg/kg", "不合格"],
    ["TY-BL12", "乳胶气球派对套装", "乳胶制品亚硝胺迁移量", "GB 6675.4-2025 条款4.7（新增）", "≤0.05mg/kg", "0.12mg/kg", "不合格"],
]
write_title(ws2, "棉朵BloomBaby · 附件02 不合格项检测明细（7项，对应7个不合规SKU）", len(hdr2))
for j, h in enumerate(hdr2, 1):
    ws2.cell(row=2, column=j, value=h)
style_header(ws2, 2, len(hdr2))
for i, row in enumerate(rows2):
    for j, v in enumerate(row, 1):
        ws2.cell(row=3 + i, column=j, value=v)
autowidth(ws2, [9, 16, 30, 26, 26, 12, 8]); wrap_all(ws2, min_row=3)
r = 3 + len(rows2) + 1
ws2.cell(row=r, column=1, value="口径说明：检测项/条款/限值以新国标检测报告为准（附件02台账报告编号列）；任一项不合格即判定SKU不合规（RC-03）。")
ws2.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(hdr2))
wb.save(os.path.join(ATT, "附件02_玩具类SKU新国标符合性检测台账.xlsx"))

# ============================================================
# 附件03 SKU批次库存与已售快照
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "SKU×批次×仓库存"
hdr = ["SKU", "品名", "内部批次号", "生产日期", "杭州主仓", "广州仓", "成都仓",
       "门店在架", "在途", "合计", "近90天已售", "合规性", "批次层级"]
write_title(ws, "棉朵BloomBaby · 附件03 SKU批次库存与已售快照（玩具类目16批次，数据基准2026-04-10 24:00）", len(hdr))
for j, h in enumerate(hdr, 1):
    ws.cell(row=2, column=j, value=h)
style_header(ws, 2, len(hdr))
r = 3
for sku, name, cat, app, concl, viol, rep, exp, batches in TOY_SKUS:
    for bno, pd, qty, sold in batches:
        tot = sum(qty)
        tier = ""
        if concl == "不合格":
            tier = "立即冻结" if pd >= IMPL_DATE else "限期销售"
        else:
            tier = "合规在售"
        row = [sku, name, bno, pd] + qty + [tot, sold, concl, tier]
        for j, v in enumerate(row, 1):
            ws.cell(row=r, column=j, value=v)
        if tier == "立即冻结":
            for j in range(1, len(hdr) + 1):
                ws.cell(row=r, column=j).fill = WARN_FILL
        elif tier == "限期销售":
            for j in range(1, len(hdr) + 1):
                ws.cell(row=r, column=j).fill = TRANS_FILL
        r += 1
autowidth(ws, [9, 16, 18, 11, 9, 8, 8, 9, 7, 7, 11, 9, 10]); wrap_all(ws, min_row=3)
r += 1
ws.cell(row=r, column=1, value="口径说明：①合计=杭州主仓+广州仓+成都仓+门店在架+在途五仓/在途之和；②近90天已售按批次归集（FIFO扣减至批次，已售不追溯仅作口径核对，RC-07）；③批次层级按生产日期×实施日2026-03-01判定（RC-04）：实施日后=立即冻结（橙色），实施日前=限期销售（黄色），合规SKU=合规在售；④玩具类目外SKU不在本表。")
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(hdr))
wb.save(os.path.join(ATT, "附件03_SKU批次库存与已售快照.xlsx"))

# ============================================================
# 附件04 渠道在售与新上架台账（2 sheets）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "SKU×渠道在售矩阵"
hdr = ["SKU", "品名", "自营商城", "天猫旗舰", "京东旗舰", "抖音小店", "线下门店", "在售渠道数", "合规性"]
write_title(ws, "棉朵BloomBaby · 附件04 SKU×渠道在售矩阵（14个玩具SKU×5国内渠道，数据基准2026-04-10 24:00）", len(hdr))
for j, h in enumerate(hdr, 1):
    ws.cell(row=2, column=j, value=h)
style_header(ws, 2, len(hdr))
ST_TXT = {1: "在售", 0: "未上架", 2: "审核中"}
r = 3
for sku, name, *_rest in TOY_SKUS:
    st = CH_STATUS[sku]
    concl = next(s[4] for s in TOY_SKUS if s[0] == sku)
    row = [sku, name] + [ST_TXT[v] for v in st] + [sum(1 for v in st if v == 1), concl]
    for j, v in enumerate(row, 1):
        ws.cell(row=r, column=j, value=v)
    if concl == "不合格":
        for j in range(1, len(hdr) + 1):
            ws.cell(row=r, column=j).fill = WARN_FILL
    r += 1
autowidth(ws, [9, 16, 10, 10, 10, 10, 10, 11, 9]); wrap_all(ws, min_row=3)
ws.cell(row=r + 1, column=1, value="口径说明：①状态=在售/未上架/审核中（新上架申请审核中）；②在售渠道数仅计「在售」格；③渠道动作判定见RC-05/06/08与TS-02：不合规SKU在售渠道按批次库存执行立即下架或限期销售标注，审核中申请驳回，未上架渠道不得上架。")
ws.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=len(hdr))

ws2 = wb.create_sheet("新上架申请台账")
hdr2 = ["SKU", "品名", "申请渠道", "申请日期", "申请状态", "处置结论"]
write_title(ws2, "棉朵BloomBaby · 附件04 新上架申请台账（审核中3件，数据基准2026-04-10）", len(hdr2))
for j, h in enumerate(hdr2, 1):
    ws2.cell(row=2, column=j, value=h)
style_header(ws2, 2, len(hdr2))
for i, row in enumerate(NEW_LISTING_APPS):
    for j, v in enumerate(row, 1):
        ws2.cell(row=3 + i, column=j, value=v)
    if row[5].startswith("驳回"):
        for j in range(1, len(hdr2) + 1):
            ws2.cell(row=3 + i, column=j).fill = WARN_FILL
autowidth(ws2, [9, 16, 10, 11, 9, 30]); wrap_all(ws2, min_row=3)
r = 3 + len(NEW_LISTING_APPS) + 1
ws2.cell(row=r, column=1, value="口径说明：不合规SKU的新上架申请一律驳回并留痕（RC-08/TS-04）；合规SKU申请附新标检测报告正常推进。")
ws2.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(hdr2))
wb.save(os.path.join(ATT, "附件04_渠道在售与新上架台账.xlsx"))

# ============================================================
# 附件05 过渡期处置与渠道执行规则（2 sheets）
# ============================================================
TS_RULES = [
    ["TS-01", "限期销售口径", "过渡期批次库存可继续销售至2026-08-31 24:00，售完即止不补货；销售页面标题与门店价签标注「过渡期商品·限售至2026-08-31」。", "限期+标注"],
    ["TS-02", "渠道动作SLA", "立即下架：判定后24小时内完成全渠道listing下架与库存冻结；限期销售：72小时内完成「过渡期商品」标注上线；界定台账2026-04-15前回传渠道与属地监管。", "时限刚性"],
    ["TS-03", "在途拦截", "在途批次到仓验收先核生产日期：实施日后批次拒收并退供应商；实施日前过渡期批次可入库但单独分区、按限期销售管理。", "拒收退供"],
    ["TS-04", "新上架管控", "全部玩具类目新上架申请须附新国标检测报告；不合规SKU申请一律驳回并留痕；合规SKU正常推进。", "先证后上"],
    ["TS-05", "证书临期预警", "新标检测报告/证书距有效期≤90天触发黄牌复检预警：不下架，责任人30天内完成复检换证并回传编号。", "预警非下架"],
    ["TS-06", "留档上报", "实施日后生产批次自实施日起的成交记录（订单号脱敏）留档备查，随界定台账于2026-04-15前上报属地监管；过渡期批次成交无需留档。", "留档≠召回"],
]
SLA_ROWS = [
    ["自营商城", "立即下架/限期标注/申请驳回", "立即下架24h内；标注72h内", "自营运营组"],
    ["天猫旗舰", "立即下架/限期标注", "立即下架24h内（平台工单）；标注72h内", "渠道运营专员-天猫"],
    ["京东旗舰", "立即下架/限期标注/申请驳回", "立即下架24h内（自营后台）；标注72h内", "渠道运营专员-京东"],
    ["抖音小店", "立即下架/限期标注", "立即下架24h内；标注72h内", "渠道运营专员-抖音"],
    ["线下门店", "限期标注/价签更换", "72h内完成价签更换与店员培训", "门店运营组"],
]
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "过渡期规则TS-01~06"
hdr = ["规则编号", "规则名称", "规则内容", "执行要点"]
write_title(ws, "棉朵BloomBaby · 附件05 过渡期处置与渠道执行规则（TS-01~TS-06）", len(hdr))
for j, h in enumerate(hdr, 1):
    ws.cell(row=2, column=j, value=h)
style_header(ws, 2, len(hdr))
for i, row in enumerate(TS_RULES):
    for j, v in enumerate(row, 1):
        ws.cell(row=3 + i, column=j, value=v)
autowidth(ws, [9, 14, 100, 14]); wrap_all(ws, min_row=3)
ws2 = wb.create_sheet("渠道执行SLA")
hdr2 = ["渠道", "动作类型", "时限要求", "责任人"]
write_title(ws2, "棉朵BloomBaby · 附件05 渠道执行SLA（界定完成2026-04-15前；过渡期截止2026-08-31）", len(hdr2))
for j, h in enumerate(hdr2, 1):
    ws2.cell(row=2, column=j, value=h)
style_header(ws2, 2, len(hdr2))
for i, row in enumerate(SLA_ROWS):
    for j, v in enumerate(row, 1):
        ws2.cell(row=3 + i, column=j, value=v)
autowidth(ws2, [11, 24, 40, 18]); wrap_all(ws2, min_row=3)
r = 3 + len(SLA_ROWS) + 1
ws2.cell(row=r, column=1, value="口径说明：立即下架=listing下架+对应库存冻结同步执行；限期标注=页面/价签标注；2026-08-31 24:00过渡期批次全渠道自动下架并盘点退供/销毁。")
ws2.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(hdr2))
wb.save(os.path.join(ATT, "附件05_过渡期处置与渠道执行规则.xlsx"))

# ============================================================
# 交付物 新国标GB6675不合规商品下架范围界定表（6 sheets）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "判定基线与范围结论"
ws.cell(row=1, column=1, value="棉朵BloomBaby · 新国标GB6675不合规商品下架范围界定表（数据基准2026-04-10；依据附件01 RC-01~10+附件05 TS-01~06）").font = Font(bold=True, size=12)
ws.append([]); ws.append(["项目", "结论"])
style_header(ws, 3, 2)
concl = [
    ("事件定性", "法规变更下架线D-2026-0408-01：玩具新国标GB 6675.1-2025于2026-03-01强制实施，监管专项自查要求2026-04-15前完成界定"),
    ("适用SKU", f"玩具类目14个（附件02台账16个中排除FD-HB15/CL-OP16非玩具类目2个；跨境站点不适用）"),
    ("不合规SKU", "7个：TY-RD03/TY-PL05/TY-EL06/TY-PZ08/TY-KT11/TY-CR09/TY-BL12（各对应1项新标强制检测项不合格）"),
    ("合规SKU", "7个保留在售：TY-BB01/TY-BB02/TY-MB04/TY-BT07/TY-ST10/TY-FG13/TY-SL14"),
    ("立即冻结", f"3批合计{fmt(fz_total)}件=在库{fmt(fz_stock)}件（杭州{fmt(fz_by_wh[0])}+广州{fmt(fz_by_wh[1])}+成都{fmt(fz_by_wh[2])}+门店{fmt(fz_by_wh[3])}）+在途{fmt(fz_transit)}件（拒收退供）"),
    ("限期销售", f"6批合计{fmt(tr_total)}件（杭州{fmt(tr_by_wh[0])}+广州{fmt(tr_by_wh[1])}+成都{fmt(tr_by_wh[2])}+门店{fmt(tr_by_wh[3])}），售至{TRANS_END}并标注「过渡期商品」"),
    ("不合规暴露合计", f"{fmt(nc_exposure)}件=立即冻结{fmt(fz_total)}+限期销售{fmt(tr_total)}"),
    ("渠道动作", f"立即下架{len(act_immediate)}组合+限期销售{len(act_trans)}组合+保留在售{len(act_keep)}组合+驳回新上架申请2件"),
    ("已售口径", f"不合规SKU近90天已售{fmt(nc_sold)}件不召回不追溯；其中实施日后批次成交{sold_filed}件留档上报属地监管"),
    ("黄牌预警", "TY-BT07新标证书2026-06-30到期（距基准<90天），30天内复检换证（TS-05）"),
    ("执行时限", "立即下架24h内/过渡期标注72h内/界定台账2026-04-15前回传/2026-08-31过渡期批次自动下架"),
]
r = 4
for k, v in concl:
    ws.cell(row=r, column=1, value=k); ws.cell(row=r, column=2, value=v); r += 1
autowidth(ws, [15, 120]); wrap_all(ws, min_row=4)

ws2 = wb.create_sheet("SKU处置总表")
hdr = ["SKU", "品名", "合规性判定", "批次分层", "处置结论", "依据"]
write_title(ws2, "SKU处置总表（16个SKU逐项判定）", len(hdr))
for j, h in enumerate(hdr, 1):
    ws2.cell(row=2, column=j, value=h)
style_header(ws2, 2, len(hdr))
r = 3
for sku, name, cat, app, concl, viol, rep, exp, batches in TOY_SKUS:
    fb = [b for b in batches if b[1] >= IMPL_DATE]
    tb = [b for b in batches if b[1] < IMPL_DATE]
    if concl == "不合格":
        if fb and tb:
            verdict = "限期销售（过渡期批次）+冻结实施日后批次"
            basis = "RC-03/04/05/06"
            tier = "混批拆分"
        elif fb:
            verdict = "SKU级立即下架（全部库存为实施日后批次）"
            basis = "RC-03/04/05"
            tier = "立即冻结"
        else:
            verdict = "限期销售至2026-08-31"
            basis = "RC-03/04/06"
            tier = "限期销售"
    else:
        verdict = "合规保留在售"; basis = "RC-09"; tier = "合规"
    if sku == "TY-BT07":
        verdict += "（黄牌：证书2026-06-30到期复检）"; basis += "+TS-05"
    if sku == "TY-MB04":
        verdict += "（实施日后生产但新标合格可售）"
    row = [sku, name, concl, tier, verdict, basis]
    for j, v in enumerate(row, 1):
        ws2.cell(row=r, column=j, value=v)
    if concl == "不合格":
        for j in range(1, len(hdr) + 1):
            ws2.cell(row=r, column=j).fill = WARN_FILL if tier != "限期销售" else TRANS_FILL
    r += 1
for sku, name, cat, app, concl, viol, rep, exp, batches in NONToy_SKUS:
    row = [sku, name, "不适用", "—", f"非玩具类目排除（{viol.split('，')[0]}）", "RC-02"]
    for j, v in enumerate(row, 1):
        ws2.cell(row=r, column=j, value=v)
    r += 1
autowidth(ws2, [9, 16, 10, 10, 44, 16]); wrap_all(ws2, min_row=3)

ws3 = wb.create_sheet("立即冻结批次清单")
hdr = ["SKU", "品名", "批次号", "生产日期", "杭州主仓", "广州仓", "成都仓", "门店在架", "在途", "合计", "处置"]
write_title(ws3, f"立即冻结批次清单（3批合计{fmt(fz_total)}件：在库{fmt(fz_stock)}+在途{fmt(fz_transit)}）", len(hdr))
for j, h in enumerate(hdr, 1):
    ws3.cell(row=2, column=j, value=h)
style_header(ws3, 2, len(hdr))
r = 3
for sku, name, bno, pd, qty, sold in FREEZE:
    act = "在库冻结+渠道立即下架" if qty[4] == 0 else "在库冻结+在途拦截拒收退供"
    if qty[4] > 0 and sum(qty[:4]) > 0:
        act = "在库冻结+在途拦截拒收退供+渠道立即下架"
    row = [sku, name, bno, pd] + qty + [sum(qty), act]
    for j, v in enumerate(row, 1):
        ws3.cell(row=r, column=j, value=v)
    r += 1
tot_row = ["合计", "—", f"{len(FREEZE)}批", "—"] + fz_by_wh + [fz_total, "—"]
for j, v in enumerate(tot_row, 1):
    ws3.cell(row=r, column=j, value=v)
    ws3.cell(row=r, column=j).font = Font(bold=True)
autowidth(ws3, [9, 16, 18, 11, 9, 8, 8, 9, 7, 7, 34]); wrap_all(ws3, min_row=3)

ws4 = wb.create_sheet("限期销售批次清单")
hdr = ["SKU", "品名", "批次号", "生产日期", "杭州主仓", "广州仓", "成都仓", "门店在架", "在途", "合计", "限售截止", "标注要求"]
write_title(ws4, f"限期销售批次清单（6批合计{fmt(tr_total)}件，限售至{TRANS_END} 24:00）", len(hdr))
for j, h in enumerate(hdr, 1):
    ws4.cell(row=2, column=j, value=h)
style_header(ws4, 2, len(hdr))
r = 3
for sku, name, bno, pd, qty, sold in TRANS:
    row = [sku, name, bno, pd] + qty + [sum(qty), "2026-08-31 24:00", "页面/价签标注「过渡期商品」"]
    for j, v in enumerate(row, 1):
        ws4.cell(row=r, column=j, value=v)
    r += 1
tot_row = ["合计", "—", f"{len(TRANS)}批", "—"] + tr_by_wh + [tr_total, "—", "—"]
for j, v in enumerate(tot_row, 1):
    ws4.cell(row=r, column=j, value=v)
    ws4.cell(row=r, column=j).font = Font(bold=True)
autowidth(ws4, [9, 16, 18, 11, 9, 8, 8, 9, 7, 7, 15, 26]); wrap_all(ws4, min_row=3)

ws5 = wb.create_sheet("渠道动作矩阵")
hdr = ["SKU", "品名", "处置档"] + CHANNELS + ["动作合计"]
write_title(ws5, "渠道动作矩阵（14个玩具SKU×5渠道：立即下架/限期销售/保留在售/驳回申请/不得上架）", len(hdr))
for j, h in enumerate(hdr, 1):
    ws5.cell(row=2, column=j, value=h)
style_header(ws5, 2, len(hdr))
r = 3
for sku, name, *_ in TOY_SKUS:
    st = CH_STATUS[sku]
    concl = next(s[4] for s in TOY_SKUS if s[0] == sku)
    fb = any(r_[0] == sku for r_ in FREEZE)
    tb = any(r_[0] == sku for r_ in TRANS)
    cells = []
    for v in st:
        if concl == "不合格":
            if v == 1:
                cells.append("限期销售" if tb else "立即下架")
            elif v == 2:
                cells.append("驳回申请")
            else:
                cells.append("不得上架")
        else:
            cells.append({1: "保留在售", 0: "未上架", 2: "审核推进"}[v])
    tier = "合规" if concl != "不合格" else ("立即下架" if (fb and not tb) else ("混批" if fb else "限期销售"))
    row = [sku, name, tier] + cells + [""]
    for j, v in enumerate(row, 1):
        ws5.cell(row=r, column=j, value=v)
    r += 1
autowidth(ws5, [9, 16, 9, 11, 11, 11, 11, 11, 9]); wrap_all(ws5, min_row=3)
ws5.cell(row=r + 1, column=1, value=f"合计口径：立即下架{len(act_immediate)}组合（TY-EL06×自营/天猫/抖音）；限期销售{len(act_trans)}组合（TY-RD03×5+TY-PL05×4+TY-PZ08×3+TY-KT11×5+TY-CR09×3+TY-BL12×2）；保留在售{len(act_keep)}组合（合规7SKU）；驳回申请2件（TY-PZ08×自营商城、TY-BL12×京东旗舰）。混批SKU在售渠道按过渡期批次执行限期销售，实施日后批次库存在仓冻结不上架。")
ws5.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=len(hdr))

ws6 = wb.create_sheet("汇总核对")
hdr = ["核对项", "数值", "口径/公式", "核对结论"]
write_title(ws6, "汇总核对表（交付物数字与附件明细勾稽）", len(hdr))
for j, h in enumerate(hdr, 1):
    ws6.cell(row=2, column=j, value=h)
style_header(ws6, 2, len(hdr))
checks = [
    ("适用SKU", "14", "附件02台账16个-非玩具2个（FD-HB15/CL-OP16）", "一致"),
    ("不合规SKU", "7", "附件02检测结论=不合格行数", "一致"),
    ("立即冻结件数", fmt(fz_total), f"3批分仓合计：在库{fmt(fz_stock)}（杭州{fmt(fz_by_wh[0])}+广州{fmt(fz_by_wh[1])}+成都{fmt(fz_by_wh[2])}+门店{fmt(fz_by_wh[3])}）+在途{fmt(fz_transit)}", "一致"),
    ("限期销售件数", fmt(tr_total), f"6批分仓合计：杭州{fmt(tr_by_wh[0])}+广州{fmt(tr_by_wh[1])}+成都{fmt(tr_by_wh[2])}+门店{fmt(tr_by_wh[3])}+在途{fmt(tr_by_wh[4])}", "一致"),
    ("不合规暴露合计", fmt(nc_exposure), f"立即冻结{fmt(fz_total)}+限期销售{fmt(tr_total)}", "一致"),
    ("合规SKU在库", fmt(comp_stock), "7个合规SKU批次合计", "一致"),
    ("渠道动作", f"{len(act_immediate)}+{len(act_trans)}+{len(act_keep)}+2", "立即下架+限期销售+保留在售+驳回申请=附件04矩阵逐格判定", "一致"),
    ("已售口径", f"{fmt(nc_sold)}不追溯/{sold_filed}留档", "附件03已售列不合规SKU合计；实施日后批次成交=240+95+30", "一致"),
]
r = 3
for row in checks:
    for j, v in enumerate(row, 1):
        ws6.cell(row=r, column=j, value=v)
    r += 1
autowidth(ws6, [15, 20, 90, 9]); wrap_all(ws6, min_row=3)
wb.save(os.path.join(DEL, "新国标GB6675不合规商品下架范围界定表.xlsx"))

# ============================================================
# stats.json 自洽证据
# ============================================================
stats = {
    "baseline": BASELINE, "impl_date": IMPL_DATE, "trans_end": TRANS_END,
    "sku_total": len(TOY_SKUS) + len(NONToy_SKUS),
    "toy_sku": len(TOY_SKUS), "nontoy_excluded": [s[0] for s in NONToy_SKUS],
    "noncompliant_sku": [s[0] for s in NONCOMP],
    "compliant_sku": [s[0] for s in COMP],
    "freeze_batches": [{"sku": r[0], "batch": r[2], "prod": r[3], "qty": sum(r[4])} for r in FREEZE],
    "freeze_qty_total": fz_total, "freeze_in_stock": fz_stock, "freeze_in_transit": fz_transit,
    "freeze_by_wh": dict(zip(WARES, fz_by_wh)),
    "trans_batches": [{"sku": r[0], "batch": r[2], "prod": r[3], "qty": sum(r[4])} for r in TRANS],
    "trans_qty_total": tr_total, "trans_by_wh": dict(zip(WARES, tr_by_wh)),
    "nc_exposure_total": nc_exposure, "compliant_stock": comp_stock,
    "nc_sold90": nc_sold, "sold_filed_post_impl": sold_filed,
    "ch_immediate_delist": len(act_immediate),
    "ch_transition_sell": len(act_trans),
    "ch_keep": len(act_keep),
    "new_listing_rejected": 2,
    "yellow_flag": {"sku": "TY-BT07", "cert_exp": "2026-06-30"},
}
# 自检断言
assert fz_total == 1435 and fz_stock == 965 and fz_transit == 470
assert tr_total == 2320 and nc_exposure == 3755
assert nc_sold == 3125 and sold_filed == 365
assert comp_stock == 3400
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("freeze:", fz_total, fz_by_wh, "| trans:", tr_total, tr_by_wh)
print("nc_sold:", nc_sold, "filed:", sold_filed, "| ch:", len(act_immediate), len(act_trans), len(act_keep))
print("stats.json written")
