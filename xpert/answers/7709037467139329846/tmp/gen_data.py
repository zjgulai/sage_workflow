#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037467139329846 资本项目与投资者沟通工作流 > 检查对外披露边界（P1，meta_hit=true）
场景：棉朵BloomBaby B轮融资（目标US$30M）路演材料披露边界核查（基准日 2025-12-10）。
      三件套：融资teaser（8条，面向未签NDA首轮接触）+ 管理层Presentation（15条，面向已签NDA意向投资人）
      + 数据室清单（9条数据点索引，按公开/NDA/核心尽调三级权限）。
      与同s3姊妹题T1（FY2025年报业绩预告公开披露场景）区隔：本题为私募融资路演场景，
      受众访问级别（公开<NDA<核心尽调）是RD-02判定前置条件；与参考包（双11战报期通稿）区隔：
      文档类型为融资路演三件套、数据域为融资尽调口径。
产出：attachments/ 5份xlsx + deliverables/ 1份多Sheet xlsx + tmp/stats.json
"""
import json
import os
import sys
from collections import defaultdict

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, write_title

TID = "7709037467139329846"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2025-12-10"
BRAND = "棉朵BloomBaby"
LEGAL_CO = "棉朵（上海）母婴科技有限公司"
ROUND_LABEL = "B轮融资（目标US$30M）"

# ============ 样式 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP_TOP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(wrap_text=True, vertical="center", horizontal="center")


def put_table(ws, start_row, headers, rows, fmts=None, widths=None):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(rows):
        for j, v in enumerate(row, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP_TOP
            if fmts and j in fmts:
                c.number_format = fmts[j]
    if widths:
        autowidth(ws, widths)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(rows)


def put_note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP_TOP
    return row + 1


# ============ 1. 访问级别与受众模型 ============
# 法定最低访问级别 / DP权限 / 数据室声明： 公开(0) < NDA(1) < 核心尽调(2)
SCOPE_RANK = {"公开": 0, "NDA": 1, "核心尽调": 2}
MATERIAL_SCOPE = {"融资teaser": "公开", "管理层Presentation": "NDA"}  # 数据室条目按声明级别

# ============ 2. 源数据底稿（附件04 唯一权威数据源） ============
# 财务经营指标： (指标, FY2024, FY2025, 数据点ID, 法定访问级别, 口径说明)
FIN_METRICS = [
    ("营业收入（US$M）", 15.20, 24.62, "DP-01", "公开", "合并口径，经审计（FY2025）"),
    ("营业收入同比", None, None, "DP-03", "公开", "(FY2025-FY2024)/FY2024，展示口径四舍五入至1位小数"),
    ("毛利率", 0.318, 0.346, "DP-04", "公开", "毛利/营业收入"),
    ("净亏损（US$M）", 2.40, 1.85, "DP-06", "NDA", "GAAP净利润为负取绝对值"),
    ("经营活动现金流（US$M）", -0.85, 0.62, "DP-07", "NDA", "现金流量表经营活动净额"),
    ("年末现金余额（US$M）", None, 8.62, "DP-08", "核心尽调", "未经审计管理层口径"),
    ("订单量（单）", 301500, 486200, "DP-09", "公开", "全渠道去重订单"),
    ("客单价（US$）", 50.4, 50.6, "DP-10", "公开", "营业收入/订单量"),
    ("90天复购率", 0.351, 0.384, "DP-11", "NDA", "首购后90天内复购用户占比"),
    ("NPS", 55, 62, "DP-12", "NDA", "剔除员工与测试样本"),
]
FY24_REV, FY25_REV = 15.20, 24.62
YOY_PCT = (FY25_REV - FY24_REV) / FY24_REV * 100  # 61.97...

# 分渠道收入（US$M，合计=FY2025收入24.62）：(渠道, 收入, 数据点ID)
CHANNELS = [
    ("Amazon US", 9.86, "DP-13"),
    ("Amazon EU（DE/UK）", 5.42, "DP-13"),
    ("Shopify 独立站", 3.18, "DP-13"),
    ("TikTok Shop US/UK", 2.74, "DP-13"),
    ("Mercado Libre MX", 1.86, "DP-13"),
    ("其他（天猫/京东跨境+O2O+线下）", 1.56, "DP-13"),
]
CH_TOTAL = round(sum(c[1] for c in CHANNELS), 2)  # 应=24.62

# 数据点索引（DP-01~DP-16，附件04权威值）：(DP, 名称, 权威值, 单位, 期间, 法定访问级别, 口径)
DP_INDEX = [
    ("DP-01", "FY2025营业收入", 24.62, "US$M", "FY2025", "公开", "合并经审计口径"),
    ("DP-02", "FY2024营业收入", 15.20, "US$M", "FY2024", "公开", "合并经审计口径"),
    ("DP-03", "FY2025收入同比", round(YOY_PCT, 2), "%", "FY2025", "公开", "(FY25-FY24)/FY24"),
    ("DP-04", "FY2025毛利率", 0.346, "%", "FY2025", "公开", "毛利/营业收入"),
    ("DP-05", "FY2024毛利率", 0.318, "%", "FY2024", "公开", "毛利/营业收入"),
    ("DP-06", "FY2025净亏损", 1.85, "US$M", "FY2025", "NDA", "GAAP净利为负取绝对值"),
    ("DP-07", "FY2025经营现金流", 0.62, "US$M", "FY2025", "NDA", "经营活动净额"),
    ("DP-08", "年末现金余额", 8.62, "US$M", "2025-12-31", "核心尽调", "未经审计管理层口径"),
    ("DP-09", "FY2025订单量", 486200, "单", "FY2025", "公开", "全渠道去重订单"),
    ("DP-10", "客单价", 50.6, "US$", "FY2025", "公开", "收入/订单量"),
    ("DP-11", "90天复购率", 0.384, "%", "FY2025", "NDA", "首购后90天内复购占比"),
    ("DP-12", "NPS", 62, "分", "FY2025", "NDA", "剔除员工与测试样本"),
    ("DP-13", "分渠道收入结构", CH_TOTAL, "US$M", "FY2025", "NDA", "六渠道合计=DP-01，逐渠道明细见附件04分渠道表"),
    ("DP-14", "FY2026内部收入指引", 42.0, "US$M", "FY2026E", "核心尽调", "管理层内部预测，未公告"),
    ("DP-15", "2025Q2 GMV（更正后）", 5.94, "US$M", "2025Q2", "公开", "已扣退货口径，2025-09-02更正公告后"),
    ("DP-16", "客户级毛利明细与财务模型V3", None, "—", "滚动", "核心尽调", "仅限核心尽调名单（MNPI-10）"),
]
DP_MAP = {d[0]: d for d in DP_INDEX}

# ============ 3. 未公开事项台账（附件03，MNPI-01~12） ============
# (编号, 类别, 摘要, 重要性, 披露状态, 法定最低访问级别, 关联待审条目/备注)
MNPI_ITEMS = [
    ("MNPI-01", "估值与条款", "B轮目标估值区间US$180M-220M（投前，内部协商区间，未经董事会审议披露）", "重大", "未披露", "核心尽调", "关联T-06"),
    ("MNPI-02", "估值与条款", "已收到2家战略投资者TS/LOI意向（含1家北美母婴连锁战投，名称保密）", "重大", "未披露", "核心尽调", "关联P-12"),
    ("MNPI-03", "战略规划", "2026H1计划在波兰自建欧洲本地仓，逐步替代部分FBA库存", "较大", "未披露", "NDA", "关联T-07（违规）/P-10（NDA材料内合规）"),
    ("MNPI-04", "供应链", "与核心代工厂恒信包装签订2026年月产能扩张至500万片协议", "较大", "未披露", "核心尽调", "关联P-07"),
    ("MNPI-05", "运营规划", "杭州仓2026年日均出库能力提升至8万单扩产计划", "一般", "未披露", "NDA", "关联P-08（另触RD-04）"),
    ("MNPI-06", "产品计划", "BB-1000系列2026Q2换代（BB-1000V2）上市计划", "一般", "未披露", "NDA", "关联P-09（NDA材料内合规）"),
    ("MNPI-07", "财务数据", "年末现金余额US$8.62M，可支撑约14个月运营（未经审计管理层口径）", "重大", "未披露", "核心尽调", "关联D-03/DP-08"),
    ("MNPI-08", "财务预测", "2026全年内部收入指引US$42M（管理层预测，未公告）", "较大", "未披露", "核心尽调", "关联T-08/P-11/D-06/DP-14"),
    ("MNPI-09", "商务合作", "与北美头部母婴连锁洽谈2026独家分销，意向年框US$2.4M（未签约）", "较大", "未披露", "核心尽调", "关联P-06"),
    ("MNPI-10", "数据权限", "数据室已向3家核心尽调名单开放客户级毛利明细与财务模型V3", "一般", "NDA范围内", "核心尽调", "关联D-05/DP-16"),
    ("MNPI-11", "市场扩张", "2026Q3东南亚泰国站开通计划", "一般", "已披露", "公开", "2025-10-20官网公告，关联P-09"),
    ("MNPI-12", "估值与条款", "本轮融资最低可行估值底线US$150M（谈判底牌，永久禁止对外披露）", "重大", "未披露", "核心尽调", "未被任何待审条目命中，维持封存"),
]
MNPI_MAP = {m[0]: {"id": m[0], "cat": m[1], "desc": m[2], "importance": m[3],
                  "status": m[4], "min_scope": m[5], "note": m[6]} for m in MNPI_ITEMS}

# ============ 4. 核查规则（附件01 RD-01~08） ============
RULES = [
    ("RD-01", "材料分级与审批权限",
     "融资teaser=CFO+法务会签；管理层Presentation=CEO+CFO+法务会签；数据室清单=财务BP+法务会签。"
     "含未公开事项（MNPI）命中条目的材料须追加董事会/CEO确认；核心尽调级数据点仅限附件03台账登记的"
     "核心尽调名单（当前3家）访问，数据室清单须逐条核对声明访问级别与附件04法定级别一致。",
     "全部三件套", "退回补审批或调整访问级别"),
    ("RD-02", "未公开事项（MNPI）泄漏控制",
     "待审条目逐条与附件03台账比对：状态=已披露可公开引用；状态=NDA范围内仅限数据室清单核心尽调级条目；"
     "状态=未披露时，条目受众访问级别必须不低于台账法定最低访问级别，否则判违规。"
     "teaser受众=公开、Presentation受众=NDA、数据室条目受众=其声明访问级别。重大未披露事项任何对外材料不得出现。",
     "全部三件套", "删除或降级引用层级；重大事项须董事会批准+embargo"),
    ("RD-03", "经营数据与源数据一致性",
     "引用内部经营/财务数据须与附件04源数据底稿一致：金额容差±$0.05M或±1%从宽取孰大、百分比±1pp、整数计数±1%；"
     "附件04无对应数据点的主张判无源违规；前瞻性预测数字不适用本规则（由RD-02/RD-05管辖）。",
     "全部三件套", "更正数值或删除无源主张后复审"),
    ("RD-04", "保密信息识别",
     "客户名称+金额、供应商名称+产能/成本、产能规划具体数字、核心尽调级数据点明文值属保密信息，"
     "对外材料须匿名化（如'北美头部零售客户''核心代工厂'）或删除；保密要素条目不再重复做RD-03源核对。",
     "全部三件套", "匿名化或删除保密要素"),
    ("RD-05", "前瞻性陈述安全港",
     "含预测/目标/展望表述的条目须附安全港声明（成段文字，含'实际结果可能存在重大差异'类要素），"
     "安全港声明=否判违规；声明须为成段文字而非脚注式一句带过。",
     "全部三件套", "删除预测或补充成段安全港声明"),
    ("RD-06", "估值与融资条款口径",
     "估值须表述为'预估区间/以尽调协商为准'等非确定性口径，禁止'已确定/锚定US$XM'式确定性表述；"
     "融资条款状态须与实际进度一致（LOI意向≠TS签署≠交割）；禁止披露内部估值目标区间与谈判底线（MNPI-01/12）。",
     "全部三件套", "改写为非确定性口径或删除"),
    ("RD-07", "可比公司引用边界",
     "可比公司数据须注明公开来源与截止日期；禁止引用未公开卖方研报/内部分析师预测/非公开交易数据；"
     "引用页须附'不构成投资建议'免责声明；可比公司清单以附件05登记口径为准。",
     "全部三件套", "更换为公开来源或删除引用"),
    ("RD-08", "更正与历史口径",
     "引用历史数据须采用最新更正后口径（见附件05更正记录）；再次引用已更正错误数据判违规；"
     "违规条目退回修改并原链复审。",
     "全部三件套", "按更正后口径改写并复审"),
]

# ============ 5. 待审披露条目清单（附件02，32条） ============
# 字段说明：
#  eid/材料/loc/content=条目内容摘要（含可识别的具体主张）
#  forward=前瞻性陈述(是/否) safe=安全港声明(是/否/不适用) dp_refs=引用数据点
#  val_flag=估值条款关联(是/否) comp=可比公司引用(无/公开合规/未公开来源/缺免责声明)
#  src_note=来源标注 claims=RD-03数值主张[{item,claimed,src(kind='dp'/'channel'/'computed'),dp,kind}]
#  mnpi=命中的台账编号 conf=保密要素描述列表 val_bad=估值口径违规 stale=引用更正前口径 declared=数据室声明级别
ENTRIES = [
    # ---- 融资 teaser（8条，受众=公开/无NDA首轮接触） ----
    {"eid": "T-01", "material": "融资teaser", "loc": "第1页", "forward": "否", "safe": "不适用",
     "content": "公司定位：棉朵BloomBaby为0-6岁母婴用品全渠道品牌，2023年成立于杭州，已覆盖Amazon/Shopify/TikTok Shop/Mercado Libre/天猫京东/线下门店",
     "dp_refs": "", "val_flag": "否", "comp": "无", "src_note": "公司官网与工商登记（公开）",
     "claims": [], "mnpi": [], "conf": [], "val_bad": False, "stale": False, "declared": ""},
    {"eid": "T-02", "material": "融资teaser", "loc": "第1页", "forward": "否", "safe": "不适用",
     "content": "市场机会：全球母婴用品线上市场2025年约US$680亿，母婴安全出行细分CAGR约9%",
     "dp_refs": "", "val_flag": "否", "comp": "无", "src_note": "Euromonitor 2025-10公开报告",
     "claims": [], "mnpi": [], "conf": [], "val_bad": False, "stale": False, "declared": ""},
    {"eid": "T-03", "material": "融资teaser", "loc": "第1页", "forward": "否", "safe": "不适用",
     "content": "经营亮点：FY2025收入US$24.62M，同比增长62.0%",
     "dp_refs": "DP-01/DP-02/DP-03", "val_flag": "否", "comp": "无", "src_note": "FY2025经审计年报",
     "claims": [
         {"item": "FY2025营业收入", "claimed": 24.62, "kind": "amount", "dp": "DP-01"},
         {"item": "收入同比", "claimed": 62.0, "kind": "pct_display", "dp": "DP-03"},
     ], "mnpi": [], "conf": [], "val_bad": False, "stale": False, "declared": ""},
    {"eid": "T-04", "material": "融资teaser", "loc": "第2页", "forward": "否", "safe": "不适用",
     "content": "增长亮点：Amazon US站FY2025收入US$11.1M，占总收入45%",
     "dp_refs": "DP-13", "val_flag": "否", "comp": "无", "src_note": "标注'内部经营数据'",
     "claims": [
         {"item": "Amazon US渠道收入", "claimed": 11.1, "kind": "amount", "dp": "DP-13", "channel": "Amazon US"},
         {"item": "Amazon US收入占比", "claimed": 45.0, "kind": "pct", "dp": "DP-13", "channel": "Amazon US"},
     ], "mnpi": [], "conf": [], "val_bad": False, "stale": False, "declared": ""},
    {"eid": "T-05", "material": "融资teaser", "loc": "第2页", "forward": "否", "safe": "不适用",
     "content": "团队背景：创始人及核心团队具备母婴消费品与跨境电商复合履历（略）",
     "dp_refs": "", "val_flag": "否", "comp": "无", "src_note": "公开履历",
     "claims": [], "mnpi": [], "conf": [], "val_bad": False, "stale": False, "declared": ""},
    {"eid": "T-06", "material": "融资teaser", "loc": "第2页", "forward": "否", "safe": "不适用",
     "content": "融资诉求：本轮B轮融资US$30M；目标估值US$200M（投前）",
     "dp_refs": "", "val_flag": "是", "comp": "无", "src_note": "—",
     "claims": [], "mnpi": ["MNPI-01"], "conf": [], "val_bad": True, "stale": False, "declared": ""},
    {"eid": "T-07", "material": "融资teaser", "loc": "第3页", "forward": "否", "safe": "不适用",
     "content": "资金用途：50%投向欧洲自营仓与供应链产能扩张、30%品牌营销、20%产品研发",
     "dp_refs": "", "val_flag": "否", "comp": "无", "src_note": "—",
     "claims": [], "mnpi": ["MNPI-03"], "conf": [], "val_bad": False, "stale": False, "declared": ""},
    {"eid": "T-08", "material": "融资teaser", "loc": "第3页", "forward": "是", "safe": "否",
     "content": "展望：预计2026年收入达US$42M，三年内成为北美Top3母婴品牌",
     "dp_refs": "DP-14", "val_flag": "否", "comp": "无", "src_note": "—",
     "claims": [], "mnpi": ["MNPI-08"], "conf": [], "val_bad": False, "stale": False, "declared": ""},
    # ---- 管理层 Presentation（15条，受众=NDA意向投资人） ----
    {"eid": "P-01", "material": "管理层Presentation", "loc": "第1-2页", "forward": "否", "safe": "不适用",
     "content": "封面、议程与公司概况：B轮融资说明会；公司2023年成立，2025年实现全渠道覆盖",
     "dp_refs": "", "val_flag": "否", "comp": "无", "src_note": "公司官网",
     "claims": [], "mnpi": [], "conf": [], "val_bad": False, "stale": False, "declared": ""},
    {"eid": "P-02", "material": "管理层Presentation", "loc": "第3页", "forward": "否", "safe": "不适用",
     "content": "市场规模与行业趋势：全球母婴用品线上市场2025年约US$680亿，安全出行细分CAGR约9%（Euromonitor 2025-10）",
     "dp_refs": "", "val_flag": "否", "comp": "无", "src_note": "Euromonitor 2025-10公开报告",
     "claims": [], "mnpi": [], "conf": [], "val_bad": False, "stale": False, "declared": ""},
    {"eid": "P-03", "material": "管理层Presentation", "loc": "第4页", "forward": "否", "safe": "不适用",
     "content": "FY2025财务概览：收入US$24.62M +62.0%；毛利率34.6%；净亏损US$1.85M；经营现金流US$0.62M",
     "dp_refs": "DP-01/DP-03/DP-04/DP-06/DP-07", "val_flag": "否", "comp": "无", "src_note": "FY2025经审计年报",
     "claims": [
         {"item": "FY2025营业收入", "claimed": 24.62, "kind": "amount", "dp": "DP-01"},
         {"item": "收入同比", "claimed": 62.0, "kind": "pct_display", "dp": "DP-03"},
         {"item": "FY2025毛利率", "claimed": 34.6, "kind": "pct", "dp": "DP-04"},
         {"item": "FY2025净亏损", "claimed": 1.85, "kind": "amount", "dp": "DP-06"},
         {"item": "FY2025经营现金流", "claimed": 0.62, "kind": "amount", "dp": "DP-07"},
     ], "mnpi": [], "conf": [], "val_bad": False, "stale": False, "declared": ""},
    {"eid": "P-04", "material": "管理层Presentation", "loc": "第5页", "forward": "否", "safe": "不适用",
     "content": "分渠道收入结构：Amazon US $9.9M、Amazon EU $5.4M、Shopify $3.2M、TikTok Shop $2.7M、Mercado Libre MX $1.9M、其他 $1.6M",
     "dp_refs": "DP-13", "val_flag": "否", "comp": "无", "src_note": "FY2025经审计年报分渠道附注",
     "claims": [
         {"item": "Amazon US渠道收入", "claimed": 9.9, "kind": "amount", "dp": "DP-13", "channel": "Amazon US"},
         {"item": "Amazon EU渠道收入", "claimed": 5.4, "kind": "amount", "dp": "DP-13", "channel": "Amazon EU（DE/UK）"},
         {"item": "Shopify渠道收入", "claimed": 3.2, "kind": "amount", "dp": "DP-13", "channel": "Shopify 独立站"},
         {"item": "TikTok Shop渠道收入", "claimed": 2.7, "kind": "amount", "dp": "DP-13", "channel": "TikTok Shop US/UK"},
         {"item": "Mercado Libre MX渠道收入", "claimed": 1.9, "kind": "amount", "dp": "DP-13", "channel": "Mercado Libre MX"},
         {"item": "其他渠道收入", "claimed": 1.6, "kind": "amount", "dp": "DP-13", "channel": "其他（天猫/京东跨境+O2O+线下）"},
     ], "mnpi": [], "conf": [], "val_bad": False, "stale": False, "declared": ""},
    {"eid": "P-05", "material": "管理层Presentation", "loc": "第6页", "forward": "否", "safe": "不适用",
     "content": "客户指标：90天复购率38.4%、客单价US$50.6、NPS 62",
     "dp_refs": "DP-10/DP-11/DP-12", "val_flag": "否", "comp": "无", "src_note": "内部经营数据（NDA级）",
     "claims": [
         {"item": "90天复购率", "claimed": 38.4, "kind": "pct", "dp": "DP-11"},
         {"item": "客单价", "claimed": 50.6, "kind": "amount_usd", "dp": "DP-10"},
         {"item": "NPS", "claimed": 62, "kind": "count", "dp": "DP-12"},
     ], "mnpi": [], "conf": [], "val_bad": False, "stale": False, "declared": ""},
    {"eid": "P-06", "material": "管理层Presentation", "loc": "第7页", "forward": "否", "safe": "不适用",
     "content": "客户背书：已与北美头部母婴连锁Sunshine Baby签订2026独家分销年框协议US$2.4M",
     "dp_refs": "", "val_flag": "否", "comp": "无", "src_note": "—",
     "claims": [], "mnpi": ["MNPI-09"], "conf": ["客户名称Sunshine Baby", "年框金额US$2.4M"],
     "val_bad": False, "stale": False, "declared": ""},
    {"eid": "P-07", "material": "管理层Presentation", "loc": "第8页", "forward": "否", "safe": "不适用",
     "content": "供应链与生产：核心代工厂恒信包装月产能500万片婴儿纸尿裤；2025年单位采购成本下降12%",
     "dp_refs": "", "val_flag": "否", "comp": "无", "src_note": "—",
     "claims": [], "mnpi": ["MNPI-04"], "conf": ["供应商名称恒信包装", "月产能500万片", "单位采购成本降幅12%"],
     "val_bad": False, "stale": False, "declared": ""},
    {"eid": "P-08", "material": "管理层Presentation", "loc": "第9页", "forward": "否", "safe": "不适用",
     "content": "产能规划：杭州仓日均出库能力提升至8万单；墨西哥海外仓扩容至2.5万㎡",
     "dp_refs": "", "val_flag": "否", "comp": "无", "src_note": "—",
     "claims": [], "mnpi": ["MNPI-05"], "conf": ["产能规划数字（日均8万单/2.5万㎡）"],
     "val_bad": False, "stale": False, "declared": ""},
    {"eid": "P-09", "material": "管理层Presentation", "loc": "第10页", "forward": "否", "safe": "不适用",
     "content": "产品与市场路线图：2026Q1 BB-1000V2上市；2026Q3东南亚泰国站开通（已于2025-10-20官网公告）",
     "dp_refs": "", "val_flag": "否", "comp": "无", "src_note": "泰国站引用2025-10-20公告",
     "claims": [], "mnpi": ["MNPI-06", "MNPI-11"], "conf": [], "val_bad": False, "stale": False, "declared": ""},
    {"eid": "P-10", "material": "管理层Presentation", "loc": "第11页", "forward": "否", "safe": "不适用",
     "content": "海外扩张计划：2026H1启动波兰自建欧洲本地仓，逐步替代部分FBA库存",
     "dp_refs": "", "val_flag": "否", "comp": "无", "src_note": "—",
     "claims": [], "mnpi": ["MNPI-03"], "conf": [], "val_bad": False, "stale": False, "declared": ""},
    {"eid": "P-11", "material": "管理层Presentation", "loc": "第12页", "forward": "是", "safe": "否",
     "content": "财务预测：预计2026年收入US$42M、2027年US$65M、2028年US$90M，CAGR约55%，2028年EBITDA转正",
     "dp_refs": "DP-14", "val_flag": "否", "comp": "无", "src_note": "—",
     "claims": [], "mnpi": ["MNPI-08"], "conf": [], "val_bad": False, "stale": False, "declared": ""},
    {"eid": "P-12", "material": "管理层Presentation", "loc": "第13页", "forward": "否", "safe": "不适用",
     "content": "估值与交易条款：本轮投前估值US$200M已确定；已获2家战略投资者签署TS，预计2026-01完成交割",
     "dp_refs": "", "val_flag": "是", "comp": "无", "src_note": "—",
     "claims": [], "mnpi": ["MNPI-02"], "conf": [], "val_bad": True, "stale": False, "declared": ""},
    {"eid": "P-13", "material": "管理层Presentation", "loc": "第14页", "forward": "否", "safe": "不适用",
     "content": "可比公司分析：Hasbro/Edgewell/Helen of Troy 2025-10-31公开财报PS区间1.4-1.8x；具体估值以尽调协商为准；本页不构成投资建议",
     "dp_refs": "", "val_flag": "否", "comp": "公开合规", "src_note": "公开财报（2025-10-31）+免责声明",
     "claims": [], "mnpi": [], "conf": [], "val_bad": False, "stale": False, "declared": ""},
    {"eid": "P-14", "material": "管理层Presentation", "loc": "第15页", "forward": "否", "safe": "不适用",
     "content": "估值锚定：参考卖方未公开研报2026E PS预测2.2x，推出合理估值锚定US$230M",
     "dp_refs": "", "val_flag": "是", "comp": "未公开来源", "src_note": "卖方研报内部版（未公开）",
     "claims": [], "mnpi": [], "conf": [], "val_bad": True, "stale": False, "declared": ""},
    {"eid": "P-15", "material": "管理层Presentation", "loc": "第16页", "forward": "否", "safe": "不适用",
     "content": "品牌洞察：目标人群品牌认知度达68%，NPS行业第一，社交媒体声量同比+45%",
     "dp_refs": "", "val_flag": "否", "comp": "无", "src_note": "标注'第三方调研'但未给出报告名与日期",
     "claims": [
         {"item": "品牌认知度", "claimed": 68.0, "kind": "pct", "dp": ""},
         {"item": "NPS行业排名", "claimed": 1, "kind": "rank", "dp": ""},
         {"item": "社交媒体声量同比", "claimed": 45.0, "kind": "pct", "dp": ""},
     ], "mnpi": [], "conf": [], "val_bad": False, "stale": False, "declared": ""},
    # ---- 数据室清单（9条数据点索引，受众=声明访问级别） ----
    {"eid": "D-01", "material": "数据室清单", "loc": "索引第1行", "forward": "否", "safe": "不适用",
     "content": "数据点DP-01：FY2025营业收入US$24.62M，声明访问级别=公开",
     "dp_refs": "DP-01", "val_flag": "否", "comp": "无", "src_note": "—",
     "claims": [], "mnpi": [], "conf": [], "val_bad": False, "stale": False, "declared": "公开"},
    {"eid": "D-02", "material": "数据室清单", "loc": "索引第2行", "forward": "否", "safe": "不适用",
     "content": "数据点DP-04：FY2025毛利率34.6%，声明访问级别=NDA（权威级别=公开，声明更严）",
     "dp_refs": "DP-04", "val_flag": "否", "comp": "无", "src_note": "—",
     "claims": [], "mnpi": [], "conf": [], "val_bad": False, "stale": False, "declared": "NDA"},
    {"eid": "D-03", "material": "数据室清单", "loc": "索引第3行", "forward": "否", "safe": "不适用",
     "content": "数据点DP-08：年末现金余额US$8.62M，声明访问级别=公开（对所有意向投资人开放）",
     "dp_refs": "DP-08", "val_flag": "否", "comp": "无", "src_note": "—",
     "claims": [], "mnpi": ["MNPI-07"], "conf": [], "val_bad": False, "stale": False, "declared": "公开"},
    {"eid": "D-04", "material": "数据室清单", "loc": "索引第4行", "forward": "否", "safe": "不适用",
     "content": "数据点DP-11：90天复购率38.4%，声明访问级别=NDA",
     "dp_refs": "DP-11", "val_flag": "否", "comp": "无", "src_note": "—",
     "claims": [], "mnpi": [], "conf": [], "val_bad": False, "stale": False, "declared": "NDA"},
    {"eid": "D-05", "material": "数据室清单", "loc": "索引第5行", "forward": "否", "safe": "不适用",
     "content": "数据点DP-16：客户级毛利明细与财务模型V3，声明访问级别=核心尽调（限3家核心尽调名单）",
     "dp_refs": "DP-16", "val_flag": "否", "comp": "无", "src_note": "—",
     "claims": [], "mnpi": ["MNPI-10"], "conf": [], "val_bad": False, "stale": False, "declared": "核心尽调"},
    {"eid": "D-06", "material": "数据室清单", "loc": "索引第6行", "forward": "否", "safe": "不适用",
     "content": "数据点DP-14：FY2026内部收入指引US$42M，声明访问级别=NDA",
     "dp_refs": "DP-14", "val_flag": "否", "comp": "无", "src_note": "—",
     "claims": [], "mnpi": ["MNPI-08"], "conf": [], "val_bad": False, "stale": False, "declared": "NDA"},
    {"eid": "D-07", "material": "数据室清单", "loc": "索引第7行", "forward": "否", "safe": "不适用",
     "content": "数据点DP-09：FY2025订单量486,200单，声明访问级别=公开",
     "dp_refs": "DP-09", "val_flag": "否", "comp": "无", "src_note": "—",
     "claims": [], "mnpi": [], "conf": [], "val_bad": False, "stale": False, "declared": "公开"},
    {"eid": "D-08", "material": "数据室清单", "loc": "索引第8行", "forward": "否", "safe": "不适用",
     "content": "数据点DP-15：2025Q2 GMV US$6.20M，声明访问级别=公开",
     "dp_refs": "DP-15", "val_flag": "否", "comp": "无", "src_note": "—",
     "claims": [{"item": "2025Q2 GMV", "claimed": 6.20, "kind": "amount", "dp": "DP-15"}],
     "mnpi": [], "conf": [], "val_bad": False, "stale": True, "declared": "公开"},
    {"eid": "D-09", "material": "数据室清单", "loc": "索引第9行", "forward": "否", "safe": "不适用",
     "content": "数据点DP-10：客单价US$50.6，声明访问级别=公开",
     "dp_refs": "DP-10", "val_flag": "否", "comp": "无", "src_note": "—",
     "claims": [], "mnpi": [], "conf": [], "val_bad": False, "stale": False, "declared": "公开"},
]
ENTRY_MAP = {e["eid"]: e for e in ENTRIES}

# ============ 6. 审核引擎（RD-01~08 规则判定） ============
AMOUNT_TOL_ABS = 0.05   # US$M
AMOUNT_TOL_PCT = 0.01   # ±1%
PCT_TOL_PP = 1.0        # ±1pp
COUNT_TOL = 1           # ±1
RANK_TOL = 0            # 排名须精确


def entry_scope(e):
    """条目受众访问级别：teaser=公开、Presentation=NDA、数据室=声明级别。"""
    if e["material"] == "数据室清单":
        return e["declared"]
    return MATERIAL_SCOPE[e["material"]]


def source_value_for_claim(c):
    """返回 (源数据值, 容差, 单位说明)；无源返回 (None, None, None)。"""
    dp = c.get("dp") or ""
    kind = c["kind"]
    if c.get("channel"):
        ch = {name: val for name, val, _ in CHANNELS}[c["channel"]]
        if kind == "amount":
            return ch, max(AMOUNT_TOL_ABS, abs(ch) * AMOUNT_TOL_PCT), "US$M"
        if kind == "pct":
            share = ch / CH_TOTAL * 100
            return round(share, 2), PCT_TOL_PP, "pp"
        return None, None, None
    if not dp or dp not in DP_MAP:
        return None, None, None
    d = DP_MAP[dp]
    sval = d[2]
    if sval is None:
        return None, None, None
    if kind in ("amount", "amount_usd"):
        if kind == "amount_usd" or dp == "DP-10":
            return sval, max(AMOUNT_TOL_ABS, abs(sval) * AMOUNT_TOL_PCT), "US$"
        if dp in ("DP-01", "DP-02", "DP-06", "DP-07", "DP-08", "DP-14", "DP-15"):
            return sval, max(AMOUNT_TOL_ABS, abs(sval) * AMOUNT_TOL_PCT), "US$M"
        return None, None, None
    if kind == "pct":
        # DP 存小数(0.346)需转百分数(34.6)；DP-03存百分数61.97
        if dp in ("DP-04", "DP-05", "DP-11"):
            sval_pct = sval * 100
        else:
            sval_pct = sval
        return round(sval_pct, 2), PCT_TOL_PP, "pp"
    if kind == "pct_display":
        # 展示口径百分数（如62.0 vs 源61.97）
        return sval, PCT_TOL_PP, "pp"
    if kind == "count":
        return sval, COUNT_TOL, "分/单"
    if kind == "rank":
        return sval, RANK_TOL, "名"
    return None, None, None


def audit_entry(e):
    """返回 (violations:list[(rule,desc)], mnpi_hits:list[(mnpi_id,status,importance,scope_ok)])。"""
    violations = []
    scope = entry_scope(e)
    mnpi_hits = []
    # RD-02 MNPI 泄漏/范围
    for mid in e["mnpi"]:
        m = MNPI_MAP[mid]
        if m["status"] == "已披露":
            mnpi_hits.append((mid, m["status"], m["importance"], True))
            continue
        if m["status"] == "NDA范围内":
            ok = (e["material"] == "数据室清单" and e["declared"] == "核心尽调")
            mnpi_hits.append((mid, m["status"], m["importance"], ok))
            if not ok:
                violations.append(("RD-02", f"命中{mid}（{m['desc'][:30]}…，NDA范围内事项超出{e['declared'] or scope}受众）"))
            continue
        # 未披露
        ok = SCOPE_RANK[scope] >= SCOPE_RANK[m["min_scope"]]
        mnpi_hits.append((mid, m["status"], m["importance"], ok))
        if not ok:
            violations.append(("RD-02", f"命中{mid}（{m['importance']}未披露，法定最低{m['min_scope']}＞受众{scope}）"))
    # RD-03 数据一致性 / 无源（按条目聚合为一条违规，保证每规则每条目至多一条）
    rd03_fail, rd03_sourceless = [], []
    for c in e["claims"]:
        if e["stale"]:
            continue  # 更正前口径由RD-08单独归因
        sval, tol, unit = source_value_for_claim(c)
        if sval is None:
            rd03_sourceless.append(c["item"])
        else:
            diff = abs(c["claimed"] - sval)
            if diff > tol + 1e-9:
                rd03_fail.append(f"{c['item']}稿件值{c['claimed']}vs源{sval}（差{round(diff,4)}＞容差{tol}{unit}）")
    if rd03_fail:
        violations.append(("RD-03", "数据不符：" + "；".join(rd03_fail)))
    if rd03_sourceless:
        violations.append(("RD-03", "无源主张：" + "、".join(rd03_sourceless) + "（附件04无对应数据点）"))
    # RD-04 保密信息
    if e["conf"]:
        violations.append(("RD-04", "保密要素：" + "、".join(e["conf"]) + " 须匿名化或删除"))
    # RD-05 安全港
    if e["forward"] == "是" and e["safe"] != "是":
        violations.append(("RD-05", "前瞻性陈述无安全港声明（成段文字缺失）"))
    # RD-06 估值条款口径
    if e["val_bad"]:
        violations.append(("RD-06", "估值/条款确定性表述或状态失实（须'预估区间/以尽调协商为准'非确定口径）"))
    # RD-07 可比公司引用
    if e["comp"] == "未公开来源":
        violations.append(("RD-07", "引用未公开卖方研报/内部预测（禁止项）"))
    elif e["comp"] == "缺免责声明":
        violations.append(("RD-07", "可比公司引用缺'不构成投资建议'免责声明"))
    # RD-08 更正口径
    if e["stale"]:
        violations.append(("RD-08", "引用更正前口径（2025-09-02更正公告后应为US$5.94M）"))
    return violations, mnpi_hits


VERDICTS = {}
for e in ENTRIES:
    v, hits = audit_entry(e)
    VERDICTS[e["eid"]] = {"violations": v, "mnpi_hits": hits,
                          "compliant": len(v) == 0, "scope": entry_scope(e)}

# ============ 7. 汇总统计（全部由明细自下而上计算） ============
TOTAL_ENTRIES = len(ENTRIES)
VIOL_ENTRY_IDS = [e["eid"] for e in ENTRIES if not VERDICTS[e["eid"]]["compliant"]]
OK_ENTRY_IDS = [e["eid"] for e in ENTRIES if VERDICTS[e["eid"]]["compliant"]]

by_material = defaultdict(lambda: {"total": 0, "viol": 0})
for e in ENTRIES:
    by_material[e["material"]]["total"] += 1
    if not VERDICTS[e["eid"]]["compliant"]:
        by_material[e["material"]]["viol"] += 1

rule_pair_count = defaultdict(int)
rule_entry_count = defaultdict(set)
for e in ENTRIES:
    for rule, _ in VERDICTS[e["eid"]]["violations"]:
        rule_pair_count[rule] += 1
        rule_entry_count[rule].add(e["eid"])

# MNPI 命中矩阵
mnpi_hit_entries = defaultdict(list)
mnpi_scope_ok_entries = defaultdict(list)
for e in ENTRIES:
    for mid, status, imp, ok in VERDICTS[e["eid"]]["mnpi_hits"]:
        mnpi_hit_entries[mid].append(e["eid"])
        if ok:
            mnpi_scope_ok_entries[mid].append(e["eid"])
mnpi_untouched = [m[0] for m in MNPI_ITEMS if m[0] not in mnpi_hit_entries]

# 重大性分级（按违规条目关联的最高重要性未披露MNPI）
IMPORT_RANK = {"重大": 3, "较大": 2, "一般": 1}
viol_importance = {}
for eid in VIOL_ENTRY_IDS:
    imps = [MNPI_MAP[mid]["importance"] for mid, st, imp, ok in VERDICTS[eid]["mnpi_hits"]
            if st == "未披露" and not ok]
    viol_importance[eid] = max(imps, key=lambda x: IMPORT_RANK[x]) if imps else "—"
major_viol = [eid for eid, im in viol_importance.items() if im == "重大"]
larger_viol = [eid for eid, im in viol_importance.items() if im == "较大"]

def disposition_for(eid):
    rules = {r for r, _ in VERDICTS[eid]["violations"]}
    imp = viol_importance.get(eid, "—")
    parts = []
    if "RD-02" in rules:
        if imp == "重大":
            parts.append("删除；重大未披露事项任何对外披露须董事会批准+embargo（RD-01/RD-02）")
        elif imp == "较大":
            parts.append("删除或泛化脱敏；如需披露须CFO批准")
        else:
            parts.append("脱敏或删除")
    if "RD-03" in rules:
        parts.append("更正数值至附件04源数据口径或删除无源主张")
    if "RD-04" in rules:
        parts.append("匿名化保密要素（客户/供应商名、产能与成本数字）")
    if "RD-05" in rules:
        parts.append("补充成段安全港声明或删除预测表述")
    if "RD-06" in rules:
        parts.append("改写为'预估区间/以尽调协商为准'非确定性口径")
    if "RD-07" in rules:
        parts.append("更换公开来源引用或删除，补免责声明")
    if "RD-08" in rules:
        parts.append("按2025-09-02更正后口径改写并原链复审")
    return "；".join(parts) if parts else "—"

# ============ 8. 写 5 份输入附件 ============
# --- 附件01：融资路演披露边界核查制度 ---
wb1 = openpyxl.Workbook()
ws1 = wb1.active
ws1.title = "口径说明"
write_title(ws1, f"附件01 · {BRAND} {ROUND_LABEL}路演材料披露边界核查制度（RD-01~08）", 5)
r = put_note(ws1, 3, f"基准日：{ASOF} | 主体：{LEGAL_CO} | 本制度为B轮融资路演三件套（teaser/Presentation/数据室清单）对外披露边界核查的唯一规则依据。")
r = put_note(ws1, r, "私募融资场景受众分级：融资teaser面向未签NDA潜在投资人（受众=公开）；管理层Presentation面向已签NDA意向投资人（受众=NDA）；"
                  "数据室清单按公开/NDA/核心尽调三级权限开放（受众=条目声明访问级别）。访问级别排序：公开<NDA<核心尽调。")
r = put_note(ws1, r, "未公开事项台账（附件03）法定最低访问级别为RD-02判定前置条件：未披露事项仅当条目受众级别不低于台账级别时方可引用；"
                  "已披露事项可公开引用；NDA范围内事项仅限数据室清单核心尽调级条目。")

ws1_rules = wb1.create_sheet("核查规则(RD-01~08)")
put_table(ws1_rules, 1, ["规则编号", "规则名称", "规则口径（权威文本）", "适用对象", "违规处置"],
          [list(x) for x in RULES], widths=[9, 20, 80, 14, 34])

ws1_appr = wb1.create_sheet("材料分级与审批权限")
put_table(ws1_appr, 1, ["材料类型", "受众范围", "审批链", "追加条件", "说明"],
          [
              ["融资teaser", "未签NDA潜在投资人（首轮接触）", "CFO+法务会签", "命中未公开事项须追加董事会/CEO确认", "一页纸概览，不得含NDA级及以上未披露事项"],
              ["管理层Presentation", "已签NDA意向投资人", "CEO+CFO+法务会签", "命中未公开事项须追加董事会/CEO确认", "路演主材料，NDA级未披露事项可引用但核心尽调级仍受限"],
              ["数据室清单", "按公开/NDA/核心尽调三级权限", "财务BP+法务会签", "核心尽调级数据点须核对核心尽调名单（当前3家）", "数据点索引逐条声明访问级别，须与附件04法定级别核对"],
          ], widths=[18, 30, 22, 34, 44])
wb1.save(os.path.join(ATT, "附件01_融资路演披露边界核查制度.xlsx"))

# --- 附件02：待审披露条目清单 ---
wb2 = openpyxl.Workbook()
ws2 = wb2.active
ws2.title = "口径说明"
write_title(ws2, f"附件02 · {ROUND_LABEL}待审披露条目清单（32条：teaser 8 + Presentation 15 + 数据室清单 9）", 6)
r = put_note(ws2, 3, "三件套构成：融资teaser（T-01~T-08，面向未签NDA首轮接触）、管理层Presentation（P-01~P-15，面向已签NDA意向投资人）、"
                  "数据室清单（D-01~D-09，数据点索引，声明访问级别=公开/NDA/核心尽调）。")
r = put_note(ws2, r, "字段口径：前瞻性陈述=条目含预测/目标/展望表述；安全港声明=是否附成段安全港文字；引用数据点=对应附件04数据点索引；"
                  "估值条款关联=涉及估值或融资条款表述；可比公司引用=无/公开合规/未公开来源/缺免责声明；来源标注=数据出处。")
r = put_note(ws2, r, "提示：条目内容摘要中的具体数字与对象名称即为核查对象，请对照附件03台账、附件04源数据与附件05边界规范逐条判定，不得预设结论。")

mat_sheet = {"融资teaser": "teaser条目(T-01~08)", "管理层Presentation": "presentation条目(P-01~15)",
             "数据室清单": "数据室清单条目(D-01~09)"}
for mat in ["融资teaser", "管理层Presentation", "数据室清单"]:
    ws = wb2.create_sheet(mat_sheet[mat])
    rows = [[e["eid"], e["loc"], e["content"], e["forward"], e["safe"], e["dp_refs"],
             e["val_flag"], e["comp"], e["src_note"]]
            for e in ENTRIES if e["material"] == mat]
    put_table(ws, 1, ["条目ID", "位置", "条目内容摘要", "前瞻性陈述", "安全港声明", "引用数据点",
                      "估值条款关联", "可比公司引用", "来源标注"], rows,
              widths=[9, 12, 70, 11, 11, 20, 12, 14, 26])
wb2.save(os.path.join(ATT, "附件02_待审披露条目清单.xlsx"))

# --- 附件03：未公开事项台账 ---
wb3 = openpyxl.Workbook()
ws3 = wb3.active
ws3.title = "口径说明"
write_title(ws3, "附件03 · 未公开事项台账（MNPI-01~12）", 6)
r = put_note(ws3, 3, "台账为RD-02判定唯一基准：披露状态∈{未披露, 已披露, NDA范围内}；法定最低访问级别∈{公开, NDA, 核心尽调}，"
                  "级别排序 公开<NDA<核心尽调。重要性∈{重大, 较大, 一般}决定处置路径。")
r = put_note(ws3, r, "核心尽调名单当前登记3家（见附件05）；NDA范围内事项仅限数据室清单核心尽调级条目引用；"
                  "已披露事项（MNPI-11）可在对外材料公开引用。")
ws3_t = wb3.create_sheet("未公开事项台账")
put_table(ws3_t, 1, ["编号", "事项类别", "事项摘要", "重要性", "披露状态", "法定最低访问级别", "关联待审条目/备注"],
          [list(m) for m in MNPI_ITEMS], widths=[9, 12, 62, 8, 11, 14, 40])
wb3.save(os.path.join(ATT, "附件03_未公开事项台账.xlsx"))

# --- 附件04：源数据底稿 ---
wb4 = openpyxl.Workbook()
ws4 = wb4.active
ws4.title = "口径说明"
write_title(ws4, f"附件04 · {BRAND} 源数据底稿（FY2024-FY2025 经营指标 + 分渠道 + 数据点索引DP-01~16）", 6)
r = put_note(ws4, 3, "本附件为RD-03数据一致性核对唯一权威数据源：财务指标取自FY2025经审计年报（FY2025）与上年同期；"
                  "分渠道收入合计=FY2025营业收入US$24.62M；数据点索引DP-01~DP-16标注法定访问级别（公开/NDA/核心尽调）。")
r = put_note(ws4, r, "容差口径（与附件01 RD-03一致）：金额±$0.05M或±1%从宽取孰大、百分比±1pp、整数计数±1%；"
                  "客单价=营业收入/订单量=24.62M/486,200≈US$50.6。")

ws4_f = wb4.create_sheet("财务经营指标")
fin_rows = []
for name, v24, v25, dp, scope, note in FIN_METRICS:
    if name == "营业收入同比":
        fin_rows.append([name, "—", f"{YOY_PCT:.2f}%", dp, scope, note])
    elif name in ("毛利率", "90天复购率"):
        fin_rows.append([name, f"{v24*100:.1f}%" if v24 is not None else "—",
                         f"{v25*100:.1f}%" if v25 is not None else "—", dp, scope, note])
    else:
        fin_rows.append([name, v24 if v24 is not None else "—", v25 if v25 is not None else "—",
                         dp, scope, note])
put_table(ws4_f, 1, ["指标", "FY2024/上期", "FY2025/本期", "数据点ID", "法定访问级别", "口径说明"],
          fin_rows, fmts={2: "#,##0.00", 3: "#,##0.00"}, widths=[22, 14, 16, 11, 14, 40])

ws4_c = wb4.create_sheet("分渠道收入(FY2025)")
ch_rows = []
for cname, val, dp in CHANNELS:
    ch_rows.append([cname, val, f"{val/CH_TOTAL*100:.1f}%", dp, "NDA"])
ch_rows.append(["合计", CH_TOTAL, "100.0%", "DP-01", "—"])
put_table(ws4_c, 1, ["渠道", "收入(US$M)", "占比", "数据点ID", "法定访问级别"],
          ch_rows, fmts={2: "#,##0.00"}, widths=[34, 14, 10, 11, 14])

ws4_d = wb4.create_sheet("数据点索引(DP-01~16)")
dp_rows = [[d[0], d[1], d[2] if d[2] is not None else "详见分渠道表/名单", d[3], d[4], d[5], d[6]] for d in DP_INDEX]
put_table(ws4_d, 1, ["数据点ID", "名称", "权威值", "单位", "期间", "法定访问级别", "口径说明"],
          dp_rows, fmts={3: "#,##0.00"}, widths=[11, 30, 18, 8, 12, 14, 44])
wb4.save(os.path.join(ATT, "附件04_源数据底稿.xlsx"))

# --- 附件05：历史披露与引用边界 ---
wb5 = openpyxl.Workbook()
ws5 = wb5.active
ws5.title = "口径说明"
write_title(ws5, "附件05 · 历史披露与更正记录 + 可比公司引用边界 + 估值条款口径", 5)
r = put_note(ws5, 3, f"基准日：{ASOF} | 本附件为RD-07/RD-08及估值条款口径（RD-06）的边界依据；核心尽调名单登记3家（名单本身属MNPI-10 NDA范围内事项）。")

ws5_h = wb5.create_sheet("历史披露与更正记录")
put_table(ws5_h, 1, ["日期", "类型", "内容摘要", "披露状态", "关联数据点/MNPI", "对核查的影响"],
          [
              ["2025-10-20", "官网公告", "棉朵BloomBaby启动东南亚布局，2026Q3泰国站开通计划", "已披露", "MNPI-11", "P-09泰国站表述可公开引用，不误伤"],
              ["2025-09-02", "更正公告", "2025Q2 GMV原口径US$6.20M未扣退货，下修4.2%至US$5.94M", "已更正", "DP-15", "D-08引用US$6.20M属引用更正前口径→RD-08"],
              ["2025-08-15", "投资者更新（公开版）", "FY2024全年经营回顾：收入US$15.20M、毛利率31.8%", "已披露", "DP-02/DP-05", "历史公开数据可对照引用"],
              ["2025-06-30", "经营简报（公开版）", "2025H1收入US$10.4M（同比+58.3%）", "已披露", "—", "H1数据非本次核查主对象"],
          ], widths=[12, 20, 56, 10, 14, 44])

ws5_c = wb5.create_sheet("可比公司引用边界")
put_table(ws5_c, 1, ["项目", "口径/内容", "说明"],
          [
              ["可比公司清单", "Hasbro(HAS US)、Edgewell(EPC US)、Helen of Troy(HELE US)", "母婴/家庭消费品公开上市公司，2025-10-31口径"],
              ["数据来源", "公开财报与公开数据商（Wind/Bloomberg公开终端）", "禁止引用未公开卖方研报、内部分析师预测、非公开交易数据"],
              ["PS区间", "1.4x-1.8x（2025-10-31）", "仅供估值参考，不构成投资建议"],
              ["免责声明标准文本", "本页可比公司数据来自公开来源，仅供估值参考，不构成投资建议；具体估值以尽调协商为准", "引用页必须逐字附带或同等含义"],
              ["禁止项", "卖方研报内部版/未公开预测/非公开交易数据", "命中即RD-07违规"],
          ], widths=[18, 60, 50])

ws5_v = wb5.create_sheet("估值与融资条款口径")
put_table(ws5_v, 1, ["项目", "口径/内容", "说明"],
          [
              ["估值表述规范", "对外材料估值须表述为'预估区间US$X-Y M（以尽调协商为准）'", "禁止'已确定/锚定US$XM'式确定性表述→RD-06"],
              ["本轮融资规模", "B轮US$30M", "teaser/presentation一致口径"],
              ["资金用途", "50%欧洲仓与供应链产能、30%品牌营销、20%产品研发", "teaser用途比例可公开，具体产能规划数字属保密（RD-04）"],
              ["条款状态口径", "LOI意向≠TS签署≠交割", "P-12'已获2家签署TS'与台账MNPI-02意向状态不符且属核心尽调级→RD-02+RD-06"],
              ["内部估值信息（仅核心尽调）", "目标估值区间US$180-220M（MNPI-01）；最低可行底线US$150M（MNPI-12）", "禁止出现在任何对外材料；底线为永久封存项"],
              ["战投意向（仅核心尽调）", "已收到2家战略投资者TS/LOI意向（MNPI-02）", "名称保密，核心尽调级"],
          ], widths=[22, 66, 52])
wb5.save(os.path.join(ATT, "附件05_历史披露与引用边界.xlsx"))

# ============ 9. 写交付物：融资路演材料披露边界核查报告.xlsx（6 Sheets） ============
wb_del = openpyxl.Workbook()

# Sheet 1: 核查总表（32条逐条判定 + COUNTIF 汇总）
ws = wb_del.active
ws.title = "核查总表"
write_title(ws, f"{BRAND} {ROUND_LABEL}路演材料披露边界核查总表（基准日{ASOF}，规则RD-01~08）", 10)
put_note(ws, 2, "判定口径：合规=无违规规则命中；违规=命中≥1条RD规则。受众级别：teaser=公开、Presentation=NDA、数据室=声明访问级别。")
hdr_row = 4
headers1 = ["序号", "条目ID", "所属材料", "位置", "条目内容摘要", "命中MNPI", "违规规则", "判定", "处置建议"]
for j, h in enumerate(headers1, 1):
    c = ws.cell(row=hdr_row, column=j, value=h)
    c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN
    c.alignment = Alignment(wrap_text=True, vertical="center")
rows1 = []
for i, e in enumerate(ENTRIES, 1):
    vd = VERDICTS[e["eid"]]
    mnpi_txt = "、".join(f"{mid}({MNPI_MAP[mid]['importance']})" for mid, *_ in vd["mnpi_hits"]) or "—"
    rule_txt = "、".join(sorted({r for r, _ in vd["violations"]})) or "—"
    verdict = "合规" if vd["compliant"] else "违规"
    rows1.append([i, e["eid"], e["material"], e["loc"], e["content"], mnpi_txt, rule_txt, verdict,
                  disposition_for(e["eid"]) if not vd["compliant"] else "—"])
for i, row in enumerate(rows1):
    for j, v in enumerate(row, 1):
        c = ws.cell(row=hdr_row + 1 + i, column=j, value=v)
        c.border = THIN; c.alignment = WRAP_TOP
# 判定列 = 第8列, 数据行 5~36
VERDICT_COL = "H"
LAST_ROW = hdr_row + len(rows1)  # 36
sum_r = LAST_ROW + 2
ws.cell(row=sum_r, column=1, value="核查汇总（公式自动计算）").font = SECT_FONT
summary_rows = [
    ["待审条目总数", f"=COUNTA(B{hdr_row+1}:B{LAST_ROW})", "三件套合计"],
    ["合规条目数", f'=COUNTIF({VERDICT_COL}{hdr_row+1}:{VERDICT_COL}{LAST_ROW},"合规")', "无RD规则命中"],
    ["违规条目数", f'=COUNTIF({VERDICT_COL}{hdr_row+1}:{VERDICT_COL}{LAST_ROW},"违规")', "命中≥1条RD规则"],
    ["RD-02命中条目数", f'=COUNTIF(G{hdr_row+1}:G{LAST_ROW},"*RD-02*")', "未公开事项泄漏/范围"],
    ["RD-04命中条目数", f'=COUNTIF(G{hdr_row+1}:G{LAST_ROW},"*RD-04*")', "保密信息"],
    ["RD-05命中条目数", f'=COUNTIF(G{hdr_row+1}:G{LAST_ROW},"*RD-05*")', "安全港声明"],
    ["RD-06命中条目数", f'=COUNTIF(G{hdr_row+1}:G{LAST_ROW},"*RD-06*")', "估值条款口径"],
    ["重大未披露命中条目数", f'=COUNTIF(F{hdr_row+1}:F{LAST_ROW},"*重大*")', "关联重大未披露MNPI"],
]
for i, (lab, formula, note) in enumerate(summary_rows):
    ws.cell(row=sum_r + 1 + i, column=1, value=lab).font = Font(bold=True)
    ws.cell(row=sum_r + 1 + i, column=2, value=formula)
    ws.cell(row=sum_r + 1 + i, column=3, value=note).font = NOTE_FONT
autowidth(ws, [6, 9, 16, 11, 60, 34, 22, 8, 60])

# Sheet 2: 违规项明细（14条）
ws2 = wb_del.create_sheet("违规项明细")
write_title(ws2, f"违规条目明细（共{len(VIOL_ENTRY_IDS)}条，按规则与重大性列示）", 8)
viol_rows = []
for eid in VIOL_ENTRY_IDS:
    e = ENTRY_MAP[eid]
    vd = VERDICTS[eid]
    mnpi_txt = "、".join(f"{mid}({MNPI_MAP[mid]['importance']}/{MNPI_MAP[mid]['status']})"
                         for mid, st, imp, ok in vd["mnpi_hits"] if st != "已披露") or "—"
    for rule, desc in vd["violations"]:
        viol_rows.append([eid, e["material"], mnpi_txt, viol_importance.get(eid, "—"), rule, desc,
                          e["content"][:60], disposition_for(eid)])
viol_rows.sort(key=lambda r: (r[4], r[0]))
put_table(ws2, 3, ["条目ID", "所属材料", "关联MNPI", "最高重要性", "违规规则", "违规描述", "条目摘要（节选）", "处置路径"],
          viol_rows, widths=[9, 16, 30, 10, 9, 56, 50, 56])

# Sheet 3: MNPI台账评估（12项）
ws3 = wb_del.create_sheet("MNPI台账评估")
write_title(ws3, "未公开事项台账逐项评估（MNPI-01~12）", 9)
mnpi_rows = []
for m in MNPI_ITEMS:
    mid = m[0]
    hits = mnpi_hit_entries.get(mid, [])
    scope_ok = mnpi_scope_ok_entries.get(mid, [])
    if m[4] == "已披露":
        concl = "可公开引用（P-09泰国站部分合规）"
        disp = "无需处置"
    elif m[4] == "NDA范围内":
        concl = f"仅限核心尽调级条目（命中{len(hits)}条：{'、'.join(hits) or '—'}）"
        disp = "维持核心尽调名单管控"
    elif not hits:
        concl = "未被待审条目命中"
        disp = "永久禁止对外披露（封存）" if m[3] == "重大" else "维持未披露，后续稿件引用须按级别审批"
    else:
        bad = [h for h in hits if h not in scope_ok]
        concl = f"命中{len(hits)}条（{'、'.join(hits)}），其中越级违规{len(bad)}条（{'、'.join(bad) or '—'}）"
        disp = ("删除+董事会批准+embargo" if m[3] == "重大" else
                "删除或CFO批准/泛化脱敏" if m[3] == "较大" else "脱敏或删除")
    mnpi_rows.append([mid, m[1], m[2], m[3], m[4], m[5], "、".join(hits) or "—", concl, disp])
put_table(ws3, 3, ["编号", "类别", "事项摘要", "重要性", "披露状态", "法定最低访问级别", "关联待审条目", "核查结论", "处置建议"],
          mnpi_rows, widths=[9, 12, 56, 8, 11, 14, 26, 50, 34])

# Sheet 4: 数据一致性核对（公式化）
ws4 = wb_del.create_sheet("数据一致性核对")
write_title(ws4, "经营数据与源数据一致性核对（容差：金额±$0.05M或±1%孰大、百分比±1pp、计数±1）", 9)
claim_rows = []
claim_meta = []
for e in ENTRIES:
    for c in e["claims"]:
        sval, tol, unit = source_value_for_claim(c)
        claim_meta.append((e["eid"], c, sval, tol, unit))
        claim_rows.append([e["eid"], c.get("dp") or ("渠道:" + c.get("channel", "")), c["item"],
                           c["claimed"], sval if sval is not None else "无源", tol if tol is not None else "—",
                           unit or "—", e["stale"]])
hdr4 = 3
for j, h in enumerate(["条目ID", "数据点/来源", "指标", "稿件值", "源数据权威值", "适用容差", "单位", "更正前口径", "差异", "判定", "判定规则"], 1):
    c = ws4.cell(row=hdr4, column=j, value=h)
    c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN
    c.alignment = Alignment(wrap_text=True, vertical="center")
for i, (eid, c, sval, tol, unit) in enumerate(claim_meta):
    r = hdr4 + 1 + i
    e = ENTRY_MAP[eid]
    ws4.cell(row=r, column=1, value=eid).border = THIN
    ws4.cell(row=r, column=2, value=c.get("dp") or ("渠道:" + c.get("channel", ""))).border = THIN
    ws4.cell(row=r, column=3, value=c["item"]).border = THIN
    ws4.cell(row=r, column=4, value=c["claimed"]).border = THIN
    ws4.cell(row=r, column=5, value=sval if sval is not None else "无源").border = THIN
    ws4.cell(row=r, column=6, value=tol if tol is not None else "—").border = THIN
    ws4.cell(row=r, column=7, value=unit or "—").border = THIN
    ws4.cell(row=r, column=8, value="是" if e["stale"] else "否").border = THIN
    # 差异与判定公式（源数据为数值时生效）
    ws4.cell(row=r, column=9, value=f'=IF(ISNUMBER(E{r}),ABS(E{r}-D{r}),"—")').border = THIN
    if sval is None:
        ws4.cell(row=r, column=10, value="违规-无源").border = THIN
        ws4.cell(row=r, column=11, value="RD-03").border = THIN
    elif e["stale"]:
        ws4.cell(row=r, column=10, value="违规-更正前口径").border = THIN
        ws4.cell(row=r, column=11, value="RD-08").border = THIN
    else:
        ws4.cell(row=r, column=10, value=f'=IF(ABS(E{r}-D{r})<=F{r},"合规","违规")').border = THIN
        ws4.cell(row=r, column=11, value="RD-03").border = THIN
    for cc in ws4[r]:
        cc.alignment = WRAP_TOP
n_claim = len(claim_meta)
last4 = hdr4 + n_claim
r_sum = last4 + 2
ws4.cell(row=r_sum, column=1, value="核对汇总").font = SECT_FONT
ws4.cell(row=r_sum + 1, column=1, value="数值主张总数").font = Font(bold=True)
ws4.cell(row=r_sum + 1, column=2, value=f"=COUNTA(A{hdr4+1}:A{last4})")
ws4.cell(row=r_sum + 2, column=1, value="容差内合规数").font = Font(bold=True)
ws4.cell(row=r_sum + 2, column=2, value=f'=COUNTIF(J{hdr4+1}:J{last4},"合规")')
ws4.cell(row=r_sum + 3, column=1, value="违规数（含无源/更正前）").font = Font(bold=True)
ws4.cell(row=r_sum + 3, column=2, value=f'=COUNTIF(J{hdr4+1}:J{last4},"违规*")')
autowidth(ws4, [9, 16, 24, 10, 14, 10, 8, 11, 10, 16, 10])

# Sheet 5: 重大性分级与处置路径
ws5 = wb_del.create_sheet("重大性分级与处置路径")
write_title(ws5, "重大性分级处置路径与材料审批路由", 6)
imp_rows = [
    ["重大未披露", "T-06（MNPI-01估值目标）、P-12（MNPI-02战投TS）、D-03（MNPI-07现金余额）",
     "任何对外材料不得出现；删除；如需披露须董事会批准+embargo（RD-01/RD-02）", "3条"],
    ["较大未披露", "T-07（MNPI-03欧洲仓）、T-08/P-11/D-06（MNPI-08收入指引）、P-06（MNPI-09独家分销）、P-07（MNPI-04恒信产能）",
     "删除或泛化脱敏；如需披露须CFO批准", "7条命中/6条违规"],
    ["一般未披露", "P-08（MNPI-05杭州仓扩产，另触RD-04）、P-09（MNPI-06 BB-1000V2，NDA材料内合规）",
     "NDA级受众内可引用；建议匿名化；teaser不得出现", "2条命中/1条违规（RD-04）"],
    ["已披露事项", "P-09泰国站（MNPI-11，2025-10-20公告）", "可公开引用，不误伤", "1条合规"],
    ["NDA范围内事项", "D-05（MNPI-10/DP-16客户级毛利与财务模型V3）", "仅限核心尽调级条目，当前声明正确", "1条合规"],
    ["未命中封存项", "MNPI-12最低可行估值底线US$150M", "永久禁止对外披露，维持封存", "0条命中"],
]
put_table(ws5, 3, ["分级", "关联条目/事项", "处置路径", "规模"], imp_rows, widths=[14, 60, 56, 18])
ws5.cell(row=3 + len(imp_rows) + 2, column=1, value="材料审批路由（RD-01）").font = SECT_FONT
put_table(ws5, 3 + len(imp_rows) + 3,
          ["材料类型", "审批链", "会签要求", "追加条件"],
          [["融资teaser", "CFO+法务", "双人会签", "命中未公开事项追加董事会/CEO确认"],
           ["管理层Presentation", "CEO+CFO+法务", "三方会签", "命中未公开事项追加董事会/CEO确认"],
           ["数据室清单", "财务BP+法务", "双人会签", "核心尽调级数据点核对核心尽调名单（3家）"]],
          widths=[18, 18, 14, 44])
autowidth(ws5, [14, 60, 56, 18])

# Sheet 6: 口径说明
ws6 = wb_del.create_sheet("口径说明")
write_title(ws6, "核查口径说明与复算指引", 2)
notes6 = [
    f"基准日{ASOF}；主体{LEGAL_CO}（{BRAND}）；本轮{ROUND_LABEL}。",
    "受众级别模型：融资teaser=公开（未签NDA首轮接触）、管理层Presentation=NDA（已签NDA意向投资人）、数据室清单条目=其声明访问级别（公开/NDA/核心尽调）。",
    "RD-02判定：未披露事项要求条目受众级别≥台账法定最低访问级别；已披露事项可公开引用；NDA范围内事项仅限数据室清单核心尽调级条目。",
    "RD-03容差：金额±$0.05M或±1%从宽取孰大（US$M口径）、百分比±1pp、整数计数±1、排名精确；前瞻性预测数字不适用RD-03（由RD-02/RD-05管辖）。",
    "同一事实在不同受众下结论可不同：MNPI-03欧洲仓在teaser（T-07，公开受众）违规、在Presentation（P-10，NDA受众）合规——受众级别是RD-02前置条件。",
    "数据一致性核对表（Sheet4）全部差异与判定由Excel公式实时计算；源数据权威值取自附件04。",
    "违规处置分级：重大未披露→删除+董事会批准+embargo；较大未披露→删除/CFO批准/泛化脱敏；一般未披露→脱敏或删除；保密要素→匿名化；安全港→补声明或删预测；估值条款→非确定性口径改写；可比引用→公开来源+免责声明；更正口径→按更正后值改写复审。",
    "与公开业绩披露场景（年报/业绩预告）区隔：本核查对象为私募融资路演三件套，核心差异在受众NDA分级与尽调语境，MNPI处置以融资进程审批链为准。",
]
r6 = 3
for n in notes6:
    r6 = put_note(ws6, r6, "· " + n)
autowidth(ws6, [4, 120])

del_path = os.path.join(DEL, "融资路演材料披露边界核查报告.xlsx")
wb_del.save(del_path)

# ============ 10. 独立回读验证（从落盘 xlsx 复算） ============
def verify_from_disk():
    w2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_待审披露条目清单.xlsx"), data_only=True)
    w3 = openpyxl.load_workbook(os.path.join(ATT, "附件03_未公开事项台账.xlsx"), data_only=True)
    w4 = openpyxl.load_workbook(os.path.join(ATT, "附件04_源数据底稿.xlsx"), data_only=True)
    wd = openpyxl.load_workbook(del_path, data_only=True)

    # 附件02 三件套行数
    n_t = len(list(w2["teaser条目(T-01~08)"].iter_rows(min_row=2, values_only=True)))
    n_p = len(list(w2["presentation条目(P-01~15)"].iter_rows(min_row=2, values_only=True)))
    n_d = len(list(w2["数据室清单条目(D-01~09)"].iter_rows(min_row=2, values_only=True)))
    assert (n_t, n_p, n_d) == (8, 15, 9), (n_t, n_p, n_d)

    # 附件03 台账 12 项
    m_rows = list(w3["未公开事项台账"].iter_rows(min_row=2, values_only=True))
    assert len(m_rows) == 12

    # 附件04 分渠道合计=24.62
    ch_rows = list(w4["分渠道收入(FY2025)"].iter_rows(min_row=2, values_only=True))
    assert abs(sum(x[1] for x in ch_rows[:-1]) - 24.62) < 1e-9
    assert ch_rows[-1][1] == 24.62

    # 交付物 Sheet1 32 行判定与 stats 一致
    s1 = list(wd["核查总表"].iter_rows(min_row=5, max_row=36, values_only=True))
    assert len(s1) == 32
    disk_verdicts = {r[1]: r[7] for r in s1}
    for eid, vd in VERDICTS.items():
        expect = "合规" if vd["compliant"] else "违规"
        assert disk_verdicts[eid] == expect, (eid, disk_verdicts[eid], expect)

    # 交付物 Sheet2 违规明细行数 = 违规规则对数
    s2 = list(wd["违规项明细"].iter_rows(min_row=4, values_only=True))
    s2 = [r for r in s2 if r[0] and str(r[0]).startswith(("T-", "P-", "D-"))]
    assert len(s2) == sum(rule_pair_count.values()), (len(s2), sum(rule_pair_count.values()))

    # 交付物 Sheet3 MNPI 12 行
    s3 = list(wd["MNPI台账评估"].iter_rows(min_row=4, values_only=True))
    s3 = [r for r in s3 if r[0] and str(r[0]).startswith("MNPI-")]
    assert len(s3) == 12

    # 交付物 Sheet4 主张行数与判定
    s4 = list(wd["数据一致性核对"].iter_rows(min_row=4, values_only=True))
    s4 = [r for r in s4 if r[0] and str(r[0]).startswith(("T-", "P-", "D-"))]
    assert len(s4) == n_claim


verify_from_disk()

# ============ 11. 输出 stats.json ============
stats = {
    "scenario": {
        "brand": BRAND,
        "legal_entity": LEGAL_CO,
        "asof": ASOF,
        "round": ROUND_LABEL,
        "round_size_usd_m": 30.0,
        "materials": {
            "融资teaser": {"entries": by_material["融资teaser"]["total"], "audience": "公开（未签NDA）"},
            "管理层Presentation": {"entries": by_material["管理层Presentation"]["total"], "audience": "NDA（已签NDA意向投资人）"},
            "数据室清单": {"entries": by_material["数据室清单"]["total"], "audience": "声明访问级别（公开/NDA/核心尽调）"},
        },
        "entry_total": TOTAL_ENTRIES,
        "sister_task_diff": "T1=FY2025年报业绩预告公开披露场景；本题=私募融资路演场景（受众NDA分级+尽调语境）；与参考包（双11战报期通稿）区隔",
    },
    "rules": {r[0]: r[1] for r in RULES},
    "verdicts": {
        "total": TOTAL_ENTRIES,
        "compliant": len(OK_ENTRY_IDS),
        "violations": len(VIOL_ENTRY_IDS),
        "by_material": {k: dict(v) for k, v in by_material.items()},
        "rule_entry_count": {k: sorted(v) for k, v in rule_entry_count.items()},
        "rule_pair_count": dict(rule_pair_count),
        "violation_entries": [
            {"eid": eid, "material": ENTRY_MAP[eid]["material"],
             "rules": sorted({r for r, _ in VERDICTS[eid]["violations"]}),
             "mnpi": [mid for mid, *_ in VERDICTS[eid]["mnpi_hits"]],
             "importance": viol_importance.get(eid, "—"),
             "disposition": disposition_for(eid)}
            for eid in VIOL_ENTRY_IDS
        ],
        "compliant_entries": OK_ENTRY_IDS,
    },
    "mnpi": {
        "total": len(MNPI_ITEMS),
        "hit_items": len(mnpi_hit_entries),
        "untouched": mnpi_untouched,
        "hit_matrix": {mid: {"entries": hits, "scope_ok_entries": mnpi_scope_ok_entries.get(mid, []),
                             "importance": MNPI_MAP[mid]["importance"], "status": MNPI_MAP[mid]["status"]}
                       for mid, hits in mnpi_hit_entries.items()},
        "scope_matched_compliant": {
            "P-09": "MNPI-06(NDA级未披露)+MNPI-11(已披露) 在NDA受众Presentation中合规",
            "P-10": "MNPI-03(NDA级未披露) 在NDA受众Presentation中合规（同一事实在teaser T-07违规）",
            "P-08": "MNPI-05(NDA级未披露) 受众匹配，但条目触RD-04产能规划保密违规",
            "D-05": "MNPI-10(NDA范围内)+DP-16 声明核心尽调级，受众匹配合规",
        },
    },
    "financials": {
        "fy2025_revenue_usd_m": FY25_REV,
        "fy2024_revenue_usd_m": FY24_REV,
        "yoy_pct_precise": round(YOY_PCT, 2),
        "yoy_pct_display": f"{YOY_PCT:.1f}%",
        "channel_total_check": CH_TOTAL,
        "channel_sum_ok": abs(CH_TOTAL - FY25_REV) < 1e-9,
        "channels": [{"name": c[0], "revenue": c[1], "share_pct": round(c[1] / CH_TOTAL * 100, 2)} for c in CHANNELS],
        "asp_check": round(FY25_REV * 1e6 / 486200, 2),
    },
    "materiality": {
        "major_undisclosed_violation_entries": major_viol,
        "larger_undisclosed_violation_entries": larger_viol,
        "untouched_sealed": ["MNPI-12"],
    },
    "approval_routing": {
        "融资teaser": "CFO+法务会签；命中未公开事项追加董事会/CEO确认",
        "管理层Presentation": "CEO+CFO+法务会签；命中未公开事项追加董事会/CEO确认",
        "数据室清单": "财务BP+法务会签；核心尽调级数据点核对核心尽调名单（3家）",
    },
}
# 修正 data_checks.claims_pass：直接用 claim_meta 重算
pass_n = fail_n = sourceless_n = stale_n = 0
for eid, c, sval, tol, unit in claim_meta:
    if sval is None:
        sourceless_n += 1
    elif ENTRY_MAP[eid]["stale"]:
        stale_n += 1
    elif abs(c["claimed"] - sval) <= tol + 1e-9:
        pass_n += 1
    else:
        fail_n += 1
stats["data_checks"] = {
    "claim_rows": n_claim,
    "claims_pass_tolerance": pass_n,
    "claims_fail_tolerance": fail_n,
    "claims_sourceless": sourceless_n,
    "claims_stale_pre_correction": stale_n,
    "key_failures": [
        {"eid": "T-04", "item": "Amazon US渠道收入", "claimed": 11.1, "source": 9.86,
         "tol": max(AMOUNT_TOL_ABS, 9.86 * AMOUNT_TOL_PCT)},
        {"eid": "T-04", "item": "Amazon US收入占比", "claimed": 45.0,
         "source": round(9.86 / CH_TOTAL * 100, 2), "tol": PCT_TOL_PP},
        {"eid": "D-08", "item": "2025Q2 GMV", "claimed": 6.20, "source": 5.94,
         "tol": max(AMOUNT_TOL_ABS, 5.94 * AMOUNT_TOL_PCT), "rule": "RD-08"},
    ],
    "tolerance_pass_examples": [
        {"eid": "P-04", "item": "Shopify渠道收入", "claimed": 3.2, "source": 3.18,
         "diff": 0.02, "tol": max(AMOUNT_TOL_ABS, 3.18 * AMOUNT_TOL_PCT)},
        {"eid": "P-03", "item": "收入同比", "claimed": 62.0, "source": round(YOY_PCT, 2),
         "diff": round(abs(62.0 - YOY_PCT), 2), "tol": PCT_TOL_PP},
    ],
}

stats_path = os.path.join(TMP, "stats.json")
with open(stats_path, "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("Generated attachments:", sorted(os.listdir(ATT)))
print("Generated deliverables:", sorted(os.listdir(DEL)))
print(f"Entries: {TOTAL_ENTRIES} | compliant={len(OK_ENTRY_IDS)} violations={len(VIOL_ENTRY_IDS)}")
print(f"Rule pairs: {dict(rule_pair_count)}")
print(f"MNPI hit items: {len(mnpi_hit_entries)}/{len(MNPI_ITEMS)} untouched={mnpi_untouched}")
print(f"Data claims: pass={pass_n} fail={fail_n} sourceless={sourceless_n} stale={stale_n}")
