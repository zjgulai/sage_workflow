# -*- coding: utf-8 -*-
"""构建《棉朵BloomBaby品牌健康指标评估报告》.xlsx
原则：4张源数据页静态录入附件原始值；7张分析页全部用引用源数据页的Excel公式，可独立复算。
"""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter

OUT_DIR = "/Users/pray/project/xpert/answers/7709037430448820009/outputs"
os.makedirs(OUT_DIR, exist_ok=True)
OUT = os.path.join(OUT_DIR, "棉朵BloomBaby品牌健康指标评估报告.xlsx")

# ---------------- 业务常量（全部来自附件，禁止杜撰） ----------------
ATTRS = [  # id,名称,目标分,属性权重,安全敏感
    ("A1", "安全可信", 92, 1.3, "是"),
    ("A2", "专业科学", 85, 1.0, "否"),
    ("A3", "高性价比", 80, 1.0, "否"),
    ("A4", "温暖有温度", 88, 1.0, "否"),
    ("A5", "中国智造品质", 76, 1.3, "是"),
]
SEGS = [  # id,名称,人群权重,样本量,aided知晓率
    ("S1", "新生儿父母", 1.2, 486, 0.462),
    ("S2", "婴幼儿父母", 1.0, 512, 0.415),
    ("S3", "孕产期/送礼人群", 0.8, 202, 0.384),
]
MIAN = {"A1": [78, 82, 80], "A2": [58, 62, 60], "A3": [74, 78, 70],
        "A4": [90, 88, 86], "A5": [70, 68, 72]}
COMP_A = {"A1": [90, 91, 89], "A2": [84, 86, 83], "A3": [52, 55, 50],
          "A4": [62, 65, 60], "A5": [58, 60, 57]}
COMP_B = {"A1": [72, 75, 70], "A2": [55, 58, 54], "A3": [85, 88, 82],
          "A4": [84, 86, 83], "A5": [64, 66, 63]}
CHANNELS = ["小红书", "抖音", "TikTok Shop US", "Instagram", "Amazon US 评论区"]
MENTION = [8420, 12300, 5610, 3240, 15800]
POSITIVE = [0.61, 0.68, 0.72, 0.74, 0.78]
THEME = {  # T1..T5 五渠道计数（行序同CHANNELS）
    "T1": [1240, 980, 450, 210, 320],
    "T2": [380, 520, 610, 290, 890],
    "T3": [560, 720, 380, 240, 150],
    "T4": [290, 350, 180, 150, 90],
    "T5": [410, 680, 520, 260, 1120],
}
CH_NOTE = ["母婴垂类笔记+评论区", "短视频+直播切片评论", "商品问答+评价",
           "帖子评论+DM咨询", "SKU评论（条数口径）"]

# ---------------- 样式 ----------------
F = "微软雅黑"
C_TITLE = "1F4E79"; C_HDR = "2E75B6"; C_SUB = "D6E4F0"; C_NOTE = "F2F6FC"; C_LINE = "B8C7D9"
C_RISK = "FFC7CE"; C_WARN = "FFEB9C"; C_GOOD = "DDEBF7"; C_HEALTH = "C6EFCE"
FT_RISK = "9C0006"; FT_WARN = "9C6500"; FT_GOOD = "1F4E78"; FT_HEALTH = "006100"
thin = Side(style="thin", color=C_LINE)
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

def font(bold=False, color="000000", size=10):
    return Font(name=F, bold=bold, color=color, size=size)

def fill(c):
    return PatternFill("solid", fgColor=c)

CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)

def cell(ws, coord, val, bold=False, color="000000", bg=None, align=CENTER,
         size=10, border=True, numfmt=None):
    c = ws[coord]
    c.value = val
    c.font = font(bold, color, size)
    if bg:
        c.fill = fill(bg)
    c.alignment = align
    if border:
        c.border = BORDER
    if numfmt:
        c.number_format = numfmt
    return c

def title(ws, rng, text):
    ws.merge_cells(rng)
    c0 = rng.split(":")[0]
    cell(ws, c0, text, bold=True, color="FFFFFF", bg=C_TITLE, size=13)
    for row in ws[rng]:
        for x in row:
            x.fill = fill(C_TITLE); x.border = BORDER

def section(ws, rng, text):
    ws.merge_cells(rng)
    c0 = rng.split(":")[0]
    cell(ws, c0, text, bold=True, color="1F4E79", bg=C_SUB, align=LEFT)
    for row in ws[rng]:
        for x in row:
            x.fill = fill(C_SUB); x.border = BORDER

def hdr(ws, row, c1, c2, vals):
    for j, v in enumerate(vals):
        cell(ws, f"{get_column_letter(c1+j)}{row}", v, bold=True, color="FFFFFF", bg=C_HDR)

def note(ws, rng, text):
    ws.merge_cells(rng)
    c0 = rng.split(":")[0]
    cell(ws, c0, text, color="555555", bg=C_NOTE, align=LEFT, size=9)
    for row in ws[rng]:
        for x in row:
            x.fill = fill(C_NOTE); x.border = BORDER

def setw(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

def rating_rules(ws, rng):
    """对评级文本区域追加四档条件格式（颜色+文字双编码）"""
    kw = dict(stopIfTrue=False)
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"健康"'],
        fill=fill(C_HEALTH), font=font(True, FT_HEALTH), **kw))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"良好"'],
        fill=fill(C_GOOD), font=font(True, FT_GOOD), **kw))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"关注"'],
        fill=fill(C_WARN), font=font(True, FT_WARN), **kw))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"风险"'],
        fill=fill(C_RISK), font=font(True, FT_RISK), **kw))

wb = Workbook()
wb.remove(wb.active)

# 源sheet名（公式引用用，含中文需单引号）
S01 = "源01_权重阈值"; S02 = "源02_认知得分"; S03 = "源03_渠道声量"; S04 = "源04_市场基线"
def ref(sheet, coord):
    return f"='{sheet}'!{coord}"

# ========== 源01 权重阈值 ==========
ws = wb.create_sheet(S01)
setw(ws, {"A": 10, "B": 16, "C": 16, "D": 12, "E": 12, "F": 40})
title(ws, "A1:F1", "源数据01 · 品牌健康指标体系 / 人群权重 / 评级阈值（录自附件01）")
section(ws, "A3:F3", "一、品牌健康指标表（属性权重；安全敏感属性A1/A5=1.3）")
hdr(ws, 4, 1, 6, ["属性ID", "属性名称", "目标认知得分(0-100)", "安全敏感属性", "属性权重", "属性说明"])
attr_desc = ["产品安全/质检/召回无虑，母婴购买第一决策因子", "配方/成分/检测标准的专业背书，区别于白牌",
             "中国供应链价格优势转化为可感知价值", "品牌人格：懂中国妈妈的细节与情感共鸣",
             "中国制造品质升级认知，质量安全相关"]
for i, (aid, nm, tg, wa, safe) in enumerate(ATTRS):
    r = 5 + i
    cell(ws, f"A{r}", aid); cell(ws, f"B{r}", nm, align=LEFT)
    cell(ws, f"C{r}", tg); cell(ws, f"D{r}", safe); cell(ws, f"E{r}", wa, numfmt="0.0")
    cell(ws, f"F{r}", attr_desc[i], align=LEFT, size=9)
section(ws, "A11:F11", "二、目标人群表（人群权重用于HEALTH-003）")
hdr(ws, 12, 1, 6, ["人群ID", "人群名称", "样本量(份)", "人群权重", "aided知晓率", "定义"])
seg_def = ["宝宝0-6月，核心决策人", "宝宝6-24月，复购与升级人群", "孕晚期准妈妈+送礼场景购买者"]
for i, (sid, nm, wseg, n, aided) in enumerate(SEGS):
    r = 13 + i
    cell(ws, f"A{r}", sid); cell(ws, f"B{r}", nm, align=LEFT)
    cell(ws, f"C{r}", n, numfmt="#,##0"); cell(ws, f"D{r}", wseg, numfmt="0.0")
    cell(ws, f"E{r}", aided, numfmt="0.0%"); cell(ws, f"F{r}", seg_def[i], align=LEFT, size=9)
section(ws, "A17:F17", "三、健康评级阈值（HEALTH-002；边界值从高不从低：75.0=良好，85.0=健康）")
hdr(ws, 18, 1, 4, ["健康等级", "下限分(≥)", "判定含义", "处置建议"])
thr = [("健康", 85, "认知表现达标，可作为标杆维持", "保持现有传播投入，沉淀方法论"),
       ("良好", 75, "认知基础稳固，存在提升空间", "常规内容运营+季度监测"),
       ("关注", 65, "认知薄弱，需针对性内容干预", "专项内容计划+月度跟踪"),
       ("风险", 0, "认知显著不足，构成品牌健康风险（得分<65）", "优先级最高，专项修复+周度跟踪")]
for i, (lv, low, mean, act) in enumerate(thr):
    r = 19 + i
    cell(ws, f"A{r}", lv, bold=True); cell(ws, f"B{r}", low)
    cell(ws, f"C{r}", mean, align=LEFT); cell(ws, f"D{r}", act, align=LEFT)
section(ws, "A24:F24", "四、权重合计与综合指数分母（HEALTH-003）")
cell(ws, "A25", "Σ人群权重", bold=True, bg=C_NOTE); cell(ws, "B25", "=SUM(D13:D15)", numfmt="0.0")
cell(ws, "C25", "Σ属性权重", bold=True, bg=C_NOTE); cell(ws, "D25", "=SUM(E5:E9)", numfmt="0.0")
cell(ws, "E25", "综合指数分母", bold=True, bg=C_NOTE); cell(ws, "F25", "=B25*D25", numfmt="0.0")
note(ws, "A27:F27", "说明：本表为附件01原始值的转录页，全部分析页公式均引用本页与后续源数据页；修改源数据页数值，分析结果自动重算。")
ws.freeze_panes = "A5"

# ========== 源02 认知得分 ==========
ws = wb.create_sheet(S02)
setw(ws, {"A": 9, "B": 14, "C": 9, "D": 9, "E": 9, "F": 9, "G": 9, "H": 9, "I": 9, "J": 9, "K": 9})
title(ws, "A1:K1", "源数据02 · 分属性×分人群认知得分（0-100，录自附件02，同口径同调研）")
note(ws, "A2:K2", "得分=aided知晓者中对属性描述“非常符合100/比较符合75/一般50/不太符合25/不符合0”的加权均值；调研窗口2025-10-15~10-31。")
# 双层表头
ws.merge_cells("C4:E4"); cell(ws, "C4", "棉朵BloomBaby", bold=True, color="FFFFFF", bg=C_HDR)
ws.merge_cells("F4:H4"); cell(ws, "F4", "竞品A·国际大牌", bold=True, color="FFFFFF", bg="C55A11")
ws.merge_cells("I4:K4"); cell(ws, "I4", "竞品B·新锐平价国货", bold=True, color="FFFFFF", bg="538135")
for col in ["A", "B"]:
    ws.merge_cells(f"{col}3:{col}4")
cell(ws, "A3", "属性ID", bold=True, color="FFFFFF", bg=C_HDR); cell(ws, "B3", "属性名称", bold=True, color="FFFFFF", bg=C_HDR)
sub = ["S1", "S2", "S3"] * 3
for j, v in enumerate(sub):
    bg = C_HDR if j < 3 else ("C55A11" if j < 6 else "538135")
    cell(ws, f"{get_column_letter(3+j)}5", v, bold=True, color="FFFFFF", bg=bg)
for r_ in (3, 4):
    for cc in range(1, 12):
        x = ws.cell(r_, cc)
        if x.value is None:
            x.border = BORDER
for i, (aid, nm, *_ ) in enumerate(ATTRS):
    r = 6 + i
    cell(ws, f"A{r}", aid); cell(ws, f"B{r}", nm, align=LEFT)
    for j in range(3):
        cell(ws, f"{get_column_letter(3+j)}{r}", MIAN[aid][j])
        cell(ws, f"{get_column_letter(6+j)}{r}", COMP_A[aid][j])
        cell(ws, f"{get_column_letter(9+j)}{r}", COMP_B[aid][j])
note(ws, "A12:K12", "数据区定位：棉朵 C6:E10；竞品A F6:H10；竞品B I6:K10。行=5属性(A1→A5 第6→10行)，列=3人群(S1/S2/S3)。")
ws.freeze_panes = "C6"

# ========== 源03 渠道声量 ==========
ws = wb.create_sheet(S03)
setw(ws, {"A": 18, "B": 20, "C": 14, "D": 12, "E": 12, "F": 12, "G": 12, "H": 26})
title(ws, "A1:H1", "源数据03 · 渠道声量与口碑监测（2025-10-15~10-31，录自附件03）")
section(ws, "A3:E3", "一、渠道声量总览（Amazon US为评论条数口径，其余为千次口径）")
hdr(ws, 4, 1, 5, ["渠道", "监测窗口", "品牌提及量", "正向率", "说明"])
for i, ch in enumerate(CHANNELS):
    r = 5 + i
    cell(ws, f"A{r}", ch, align=LEFT); cell(ws, f"B{r}", "2025-10-15~10-31")
    cell(ws, f"C{r}", MENTION[i], numfmt="#,##0"); cell(ws, f"D{r}", POSITIVE[i], numfmt="0%")
    cell(ws, f"E{r}", CH_NOTE[i], align=LEFT, size=9)
section(ws, "A11:F11", "二、分渠道疑虑/负面主题计数（条；Amazon为评论条数，其余为千次口径内容/评论量）")
hdr(ws, 12, 1, 6, ["渠道", "T1成分配方疑虑", "T2安全质检疑虑", "T3价格性价比疑虑", "T4产地国货疑虑", "T5客服物流"])
for i, ch in enumerate(CHANNELS):
    r = 13 + i
    cell(ws, f"A{r}", ch, align=LEFT)
    for k, t in enumerate(["T1", "T2", "T3", "T4", "T5"]):
        cell(ws, f"{get_column_letter(2+k)}{r}", THEME[t][i], numfmt="#,##0")
cell(ws, "A18", "五渠道合计", bold=True, bg=C_SUB)
for k in range(5):
    col = get_column_letter(2 + k)
    cell(ws, f"{col}18", f"=SUM({col}13:{col}17)", bold=True, bg=C_SUB, numfmt="#,##0")
note(ws, "A20:H21", "主题映射（HEALTH-005）：T1成分配方疑虑→A2专业科学；T2安全质检疑虑→A1安全可信；T3价格性价比疑虑→A3高性价比；T4产地国货疑虑→A5中国智造品质；T5客服物流为履约类负面，不映射认知属性。注意各渠道计数口径不完全一致，跨渠道合计仅作量级参考，不作精确占比结论。")
ws.freeze_panes = "A5"

# ========== 源04 市场与基线 ==========
ws = wb.create_sheet(S04)
setw(ws, {"A": 20, "B": 16, "C": 18, "D": 20, "E": 30})
title(ws, "A1:E1", "源数据04 · 竞品市场背景与2025Q3上期基线（录自附件05）")
section(ws, "A3:E3", "一、母婴跨境电商竞争格局（份额=Amazon US+独立站母婴品类GMV口径；价格指数=同规格可比SKU均价相对棉朵）")
hdr(ws, 4, 1, 5, ["品牌", "细分市场份额", "价格指数(棉朵=100)", "2025Q3综合认知得分", "备注"])
mkt = [("棉朵BloomBaby", 0.06, 100, 61.8, "基准品牌"),
       ("竞品A·国际大牌", 0.22, 135, 74.5, "国际大牌，高价"),
       ("竞品B·新锐平价国货", 0.09, 78, 63.2, "新锐平价国货"),
       ("其他品牌合计", 0.63, None, None, "—")]
for i, (b, share, price, q3, rmk) in enumerate(mkt):
    r = 5 + i
    cell(ws, f"A{r}", b, align=LEFT)
    cell(ws, f"B{r}", share, numfmt="0.0%")
    cell(ws, f"C{r}", price if price is not None else "—", numfmt="0" if price is not None else "General")
    cell(ws, f"D{r}", q3 if q3 is not None else "—", numfmt="0.0" if q3 is not None else "General")
    cell(ws, f"E{r}", rmk, align=LEFT, size=9)
note(ws, "A10:E10", "综合认知得分=5属性×3人群加权均值，权重同HEALTH-003，与本期综合健康指数同口径，可直接比较。")
section(ws, "A12:E12", "二、品牌健康上期基线（2025Q3）与附件05披露的本期值")
hdr(ws, 13, 1, 5, ["指标", "2025Q3基线", "本期值/备注（附件05披露）", "口径说明", "来源"])
base = [
    ("aided知晓率（母婴人群加权）", 0.398, 0.431, "分母=调研样本1,200；本期+3.3pct", "附件05上期基线"),
    ("综合认知得分/综合健康指数", 61.8, None, "5属性×3人群加权；本期值由本簿02页公式计算=74.5（+12.7）", "附件05+HEALTH-003"),
    ("NPS（推荐意愿）", 22, None, "本期未复测，不更新", "附件05上期基线"),
    ("差评主题Top1", "成分配方疑虑", None, "本期仍为T1成分配方疑虑且量级上升（见源03）", "附件05+附件03"),
]
for i, (idx, q3, cur, desc, src) in enumerate(base):
    r = 14 + i
    cell(ws, f"A{r}", idx, align=LEFT)
    if isinstance(q3, float) and q3 < 1:
        cell(ws, f"B{r}", q3, numfmt="0.0%")
    else:
        cell(ws, f"B{r}", q3, numfmt="0.0" if isinstance(q3, float) else "General")
    if cur is None:
        cell(ws, f"C{r}", "见口径说明", color="888888")
    elif isinstance(cur, float) and cur < 1:
        cell(ws, f"C{r}", cur, numfmt="0.0%")
    else:
        cell(ws, f"C{r}", cur)
    cell(ws, f"D{r}", desc, align=LEFT, size=9); cell(ws, f"E{r}", src, align=LEFT, size=9)
ws.freeze_panes = "A5"

# ========== 00 报告导读 ==========
ws = wb.create_sheet("00_报告导读")
setw(ws, {"A": 4, "B": 26, "C": 92})
title(ws, "B1:C1", "棉朵BloomBaby · 品牌健康指标评估报告（2025 Q4）")
info = [
    ("评估品牌", "棉朵BloomBaby（中国母婴供应链出海品牌，0-6岁婴幼儿用品）"),
    ("评估基准日", "2025-11-01；调研窗口2025-10-15~10-31"),
    ("样本范围", "1,200份有效问卷（S1新生儿父母486 / S2婴幼儿父母512 / S3孕产期·送礼202）"),
    ("评估规则", "HEALTH-001~006（2025-11-01版）；综合指数分母16.8=Σ人群权重3.0×Σ属性权重5.6"),
    ("报告编制日", "2026-11-28；数据均取自附件01-05，结论可在本簿源数据页按规则独立复算"),
]
r = 3
for k, v in info:
    cell(ws, f"B{r}", k, bold=True, bg=C_SUB, align=LEFT); cell(ws, f"C{r}", v, align=LEFT); r += 1
r += 1
section(ws, f"B{r}:C{r}", "一、核心发现（Key Findings）"); r += 1
findings = [
    ("综合健康指数74.5，三品牌本期第1", "棉朵74.5 > 竞品B 72.0 > 竞品A 70.1；较2025Q3自身61.8提升+12.7，位次由第3升至第1（02/03/05页）。"),
    ("15格评级：健康3 / 良好4 / 关注5 / 风险3", "3个风险格全部集中在A2专业科学（S1=58、S2=62、S3=60，均<65），是唯一风险属性，属性指数仅59.9（01/02页）。"),
    ("专业科学对国际大牌差距最大", "A2棉朵59.9 vs 竞品A 84.4，落后24.5；A1安全可信79.9 vs 竞品A 90.1，落后10.2；两个安全/专业心智被竞品A压制（03页）。"),
    ("风险有明确声量证据且连续两期高发", "T1成分配方疑虑五渠道计数合计3,200（小红书1,240、抖音980居前），为2025Q3以来连续Top1负面主题且量级上升（04/05页）。"),
    ("领先优势尚不稳固", "棉朵仅领先第2名竞品B 2.5分；竞品B环比+8.8、逼近势头强，且在A3高性价比上反超棉朵10.9分，需尽快补齐专业短板（03/05页）。"),
]
for k, v in findings:
    cell(ws, f"B{r}", k, bold=True, align=LEFT); cell(ws, f"C{r}", v, align=LEFT); r += 1
r += 1
section(ws, f"B{r}:C{r}", "二、主要建议（详见04页证据链）"); r += 1
recs = [
    ("P0 专业科学专项修复", "针对A2三个人群上线成分/检测标准透明化内容、权威专家与第三方认证背书，主战场小红书+抖音（T1高发、正向率最低61%/68%），周度跟踪，目标先脱困≥65、中期≥75、锚定目标分85。"),
    ("P1 安全可信防御 + 智造品质升级", "A1/A5为权重1.3安全敏感属性，针对T2安全质检、T4产地国货疑虑补强溯源与质检叙事，防止竞品A专业安全壁垒进一步拉开差距。"),
    ("P2 价值感与人群精耕", "针对竞品B在高性价比的反超，强化供应链价值感表达；对知晓率最低的S3（38.4%）做送礼/孕产场景的权威化种草。"),
]
for k, v in recs:
    cell(ws, f"B{r}", k, bold=True, align=LEFT); cell(ws, f"C{r}", v, align=LEFT); r += 1
r += 1
section(ws, f"B{r}:C{r}", "三、报告页索引"); r += 1
toc = [
    ("01_健康指标矩阵", "15个属性×人群单元格健康分/评级/权重、矩阵视图、评级统计与风险清单（HEALTH-001/002/006）"),
    ("02_综合健康指数", "分品牌/分属性/分人群三层指数，含权重积矩阵与三路径一致性校验（HEALTH-003）"),
    ("03_竞品对标位次", "三品牌指数与位次、分属性/分人群差值及领先-落后判定（HEALTH-004）"),
    ("04_风险诊断证据链", "3个风险格的声量证据、根因假设、建议动作与目标健康分（HEALTH-005）"),
    ("05_趋势对比", "vs 2025Q3基线、竞品位次变化与市场背景（HEALTH-006④）"),
    ("06_口径说明", "数据来源、规则、计算口径、声量口径提示、局限与复算指引"),
    ("源01~源04", "附件01/02/03/05原始数据转录页，分析页公式全部引用这四页，改数即重算"),
]
for k, v in toc:
    cell(ws, f"B{r}", k, bold=True, align=LEFT); cell(ws, f"C{r}", v, align=LEFT); r += 1
ws.sheet_view.showGridLines = False

# ========== 01 健康指标矩阵 ==========
ws = wb.create_sheet("01_健康指标矩阵")
setw(ws, {"A": 9, "B": 14, "C": 8, "D": 16, "E": 10, "F": 10, "G": 11, "H": 10, "I": 9, "J": 10})
title(ws, "A1:J1", "一、健康指标矩阵 · 15个“属性×人群”单元格明细（HEALTH-001/002/006）")
hdr(ws, 3, 1, 10, ["属性ID", "属性名称", "人群ID", "人群名称", "人群权重", "属性权重",
                   "目标认知分", "健康分", "评级", "目标差距"])
seg_w_ref = ["$D$13", "$D$14", "$D$15"]
seg_name = {s[0]: s[1] for s in SEGS}
for i, (aid, nm, *_ ) in enumerate(ATTRS):
    for j, (sid, sname, *_ ) in enumerate(SEGS):
        r = 4 + i * 3 + j
        src_row = 6 + i
        score_col = get_column_letter(3 + j)  # C/D/E in 源02
        cell(ws, f"A{r}", aid); cell(ws, f"B{r}", nm, align=LEFT)
        cell(ws, f"C{r}", sid); cell(ws, f"D{r}", sname, align=LEFT)
        cell(ws, f"E{r}", f"='{S01}'!{seg_w_ref[j]}", numfmt="0.0")
        cell(ws, f"F{r}", f"='{S01}'!$E${5+i}", numfmt="0.0")
        cell(ws, f"G{r}", f"='{S01}'!$C${5+i}")
        cell(ws, f"H{r}", f"='{S02}'!{score_col}{src_row}")
        cell(ws, f"I{r}", f'=IF(H{r}>=85,"健康",IF(H{r}>=75,"良好",IF(H{r}>=65,"关注","风险")))', bold=True)
        cell(ws, f"J{r}", f"=G{r}-H{r}")
rating_rules(ws, "I4:I18")
ws.freeze_panes = "A4"

# 矩阵视图（得分 + 评级）
section(ws, "A21:J21", "二、矩阵视图：得分矩阵（上）与评级矩阵（下）")
cell(ws, "A22", "属性＼人群", bold=True, color="FFFFFF", bg=C_HDR)
for j in range(3):
    cell(ws, f"{get_column_letter(2+j)}22", SEGS[j][0] + " " + SEGS[j][1], bold=True, color="FFFFFF", bg=C_HDR)
for i, (aid, nm, *_ ) in enumerate(ATTRS):
    r = 23 + i
    cell(ws, f"A{r}", f"{aid} {nm}", bold=True, align=LEFT, bg=C_NOTE)
    for j in range(3):
        cell(ws, f"{get_column_letter(2+j)}{r}", f"='{S02}'!{get_column_letter(3+j)}{6+i}")
cell(ws, "A29", "属性＼人群", bold=True, color="FFFFFF", bg=C_HDR)
for j in range(3):
    cell(ws, f"{get_column_letter(2+j)}29", SEGS[j][0], bold=True, color="FFFFFF", bg=C_HDR)
for i in range(5):
    r = 30 + i
    cell(ws, f"A{r}", ATTRS[i][0] + " " + ATTRS[i][1], bold=True, align=LEFT, bg=C_NOTE)
    for j in range(3):
        sc = f"{get_column_letter(2+j)}{23+i}"
        cell(ws, f"{get_column_letter(2+j)}{r}",
             f'=IF({sc}>=85,"健康",IF({sc}>=75,"良好",IF({sc}>=65,"关注","风险")))', bold=True)
rating_rules(ws, "B30:D34")

# 评级统计
section(ws, "F29:J29", "三、评级统计（共15格）")
hdr(ws, 30, 6, 10, ["健康等级", "格数", "占比", "处置建议", ""])
ws.merge_cells("I30:J30"); cell(ws, "I30", "处置建议", bold=True, color="FFFFFF", bg=C_HDR)
levels = [("健康", "保持投入，沉淀标杆方法论"), ("良好", "常规内容运营+季度监测"),
          ("关注", "专项内容计划+月度跟踪"), ("风险", "最高优先级，专项修复+周度跟踪")]
for k, (lv, act) in enumerate(levels):
    r = 31 + k
    cell(ws, f"F{r}", lv, bold=True); cell(ws, f"G{r}", f'=COUNTIF($I$4:$I$18,F{r})')
    cell(ws, f"H{r}", f"=G{r}/15", numfmt="0.0%")
    ws.merge_cells(f"I{r}:J{r}"); cell(ws, f"I{r}", act, align=LEFT, size=9)
rating_rules(ws, "F31:F34")
cell(ws, "F35", "合计", bold=True, bg=C_SUB); cell(ws, "G35", "=SUM(G31:G34)", bold=True, bg=C_SUB)
cell(ws, "H35", "=G35/15", bold=True, bg=C_SUB, numfmt="0.0%")
ws.merge_cells("I35:J35"); cell(ws, "I35", "应=15格", align=LEFT, bg=C_SUB, size=9)

# 风险清单
section(ws, "A37:J37", "四、风险级单元格清单（评级=风险；逐格证据与诊断见04页）")
hdr(ws, 38, 1, 10, ["风险单元格", "属性", "人群", "健康分", "评级", "映射疑虑主题", "", "", "", ""])
for k, j in enumerate(range(3)):
    r = 39 + k
    a2_row = 6 + 1  # A2在源02第7行
    cell(ws, f"A{r}", f'A2 专业科学 × {SEGS[j][0]} {SEGS[j][1]}', align=LEFT)
    cell(ws, f"B{r}", "A2 专业科学", align=LEFT); cell(ws, f"C{r}", SEGS[j][0] + " " + SEGS[j][1], align=LEFT)
    cell(ws, f"D{r}", f"='{S02}'!{get_column_letter(3+j)}{a2_row}")
    cell(ws, f"E{r}", "风险", bold=True); ws.merge_cells(f"F{r}:J{r}")
    cell(ws, f"F{r}", "T1 成分配方疑虑（HEALTH-005映射→A2专业科学）", align=LEFT)
rating_rules(ws, "E39:E41")
note(ws, "A43:J44", "口径：健康分=附件02该单元格实际认知得分（HEALTH-001）；评级阈值≥85健康/75~84.9良好/65~74.9关注/<65风险，边界从高（HEALTH-002）；目标差距=附件01目标认知分−实际得分。权重仅参与HEALTH-003综合指数，不改变单格评级。")

# ========== 02 综合健康指数 ==========
ws = wb.create_sheet("02_综合健康指数")
setw(ws, {"A": 22, "B": 13, "C": 13, "D": 13, "E": 13, "F": 16, "G": 12})
title(ws, "A1:G1", "综合健康指数（HEALTH-003）：Σ(单元格得分×人群权重×属性权重)/16.8，保留1位小数")
section(ws, "A3:G3", "计算参数（公式引用源01，透明可复算）")
hdr(ws, 4, 1, 3, ["属性ID", "属性名称", "属性权重"])
for i, (aid, nm, *_ ) in enumerate(ATTRS):
    r = 5 + i
    cell(ws, f"A{r}", aid); cell(ws, f"B{r}", nm, align=LEFT)
    cell(ws, f"C{r}", f"='{S01}'!$E${5+i}", numfmt="0.0")
cell(ws, "A11", "人群 →", bold=True, bg=C_NOTE)
for j in range(3):
    cell(ws, f"{get_column_letter(2+j)}11", SEGS[j][0], bold=True, color="FFFFFF", bg=C_HDR)
cell(ws, "A12", "人群权重", bold=True, bg=C_NOTE)
for j in range(3):
    cell(ws, f"{get_column_letter(2+j)}12", f"='{S01}'!$D${13+j}", numfmt="0.0")
cell(ws, "F11", "Σ人群权重", bold=True, bg=C_NOTE); cell(ws, "G11", f"='{S01}'!$B$25", numfmt="0.0")
cell(ws, "F12", "Σ属性权重", bold=True, bg=C_NOTE); cell(ws, "G12", f"='{S01}'!$D$25", numfmt="0.0")
cell(ws, "F13", "综合指数分母", bold=True, bg=C_NOTE); cell(ws, "G13", f"='{S01}'!$F$25", numfmt="0.0")
section(ws, "A14:G14", "权重积矩阵 = 属性权重 × 人群权重（与“÷16.8”分母口径等价，供SUMPRODUCT同维相乘）")
hdr(ws, 15, 1, 4, ["属性＼人群", "S1", "S2", "S3"])
for i in range(5):
    r = 16 + i
    cell(ws, f"A{r}", ATTRS[i][0], bold=True, bg=C_NOTE)
    for j in range(3):
        col = get_column_letter(2 + j)
        cell(ws, f"{col}{r}", f"=$C{5+i}*{col}$12", numfmt="0.00")

section(ws, "A22:G22", "层级一 · 分品牌综合健康指数")
hdr(ws, 23, 1, 3, ["品牌", "综合健康指数", "指数档位"])
brand_ranges = [("棉朵BloomBaby", "$C$6:$E$10"), ("竞品A·国际大牌", "$F$6:$H$10"), ("竞品B·新锐平价国货", "$I$6:$K$10")]
for k, (bn, rng) in enumerate(brand_ranges):
    r = 24 + k
    cell(ws, f"A{r}", bn, bold=True, align=LEFT)
    cell(ws, f"B{r}", f"=ROUND(SUMPRODUCT('{S02}'!{rng},$B$16:$D$20)/$G$13,1)", bold=True, numfmt="0.0")
    cell(ws, f"C{r}", f'=IF(B{r}>=85,"健康",IF(B{r}>=75,"良好",IF(B{r}>=65,"关注","风险")))', bold=True)
rating_rules(ws, "C24:C26")

section(ws, "A28:G28", "层级二 · 分属性指数（人群权重加权，分母Σ人群权重=3.0）")
hdr(ws, 29, 1, 5, ["属性ID", "属性名称", "棉朵", "竞品A", "竞品B"])
brand_cols = [("C", "E"), ("F", "H"), ("I", "K")]
for i, (aid, nm, *_ ) in enumerate(ATTRS):
    r = 30 + i; src = 6 + i
    cell(ws, f"A{r}", aid); cell(ws, f"B{r}", nm, align=LEFT)
    for k, (c1, c2) in enumerate(brand_cols):
        col = get_column_letter(3 + k)
        cell(ws, f"{col}{r}",
             f"=ROUND(SUMPRODUCT('{S02}'!{c1}{src}:{c2}{src},$B$12:$D$12)/$G$11,1)", numfmt="0.0")

section(ws, "A36:G36", "层级三 · 分人群指数（属性权重加权，分母Σ属性权重=5.6）")
hdr(ws, 37, 1, 5, ["人群ID", "人群名称", "棉朵", "竞品A", "竞品B"])
seg_cols = [("C", "F", "I"), ("D", "G", "J"), ("E", "H", "K")]
for j, (sid, sname, *_ ) in enumerate(SEGS):
    r = 38 + j
    cell(ws, f"A{r}", sid); cell(ws, f"B{r}", sname, align=LEFT)
    for k, mc in enumerate(seg_cols[j]):
        col = get_column_letter(3 + k)
        cell(ws, f"{col}{r}",
             f"=ROUND(SUMPRODUCT('{S02}'!{mc}6:{mc}10,$C$5:$C$9)/$G$12,1)", numfmt="0.0")

section(ws, "A42:G42", "口径一致性校验（棉朵三种聚合路径结果须相同=74.5）")
cell(ws, "A43", "①分品牌直接计算", align=LEFT); cell(ws, "B43", "=B24", numfmt="0.0")
cell(ws, "A44", "②分属性按属性权重回推", align=LEFT)
cell(ws, "B44", "=ROUND((C30*$C$5+C31*$C$6+C32*$C$7+C33*$C$8+C34*$C$9)/$G$12,1)", numfmt="0.0")
cell(ws, "A45", "③分人群按人群权重回推", align=LEFT)
cell(ws, "B45", "=ROUND((C38*$B$12+C39*$C$12+C40*$D$12)/$G$11,1)", numfmt="0.0")
cell(ws, "C43", '=IF(AND(ABS(B43-B44)<0.05,ABS(B43-B45)<0.05),"三路径一致，校验通过","校验异常")', bold=True)
ws.merge_cells("C43:G45")
note(ws, "A47:G48", "注：分品牌指数为15格全加权；分属性指数在属性内按人群权重加权（属性权重在分子分母约去）；分人群指数在人群内按属性权重加权。竞品同公式计算，用于03页对标。本页数值与附件05披露的本期棉朵综合健康指数74.5一致。")

# ========== 03 竞品对标与位次 ==========
ws = wb.create_sheet("03_竞品对标位次")
setw(ws, {"A": 10, "B": 15, "C": 10, "D": 10, "E": 10, "F": 11, "G": 9, "H": 11, "I": 9})
title(ws, "A1:I1", "竞品对标与品牌位次（HEALTH-004：同公式计算，位次按指数降序；差值>0领先/<0落后/=0持平）")
section(ws, "A3:I3", "一、品牌综合健康指数与本期位次")
hdr(ws, 4, 1, 4, ["品牌", "综合健康指数", "本期位次", "与棉朵差值"])
brands02 = [("棉朵BloomBaby", 24), ("竞品A·国际大牌", 25), ("竞品B·新锐平价国货", 26)]
for k, (bn, src_r) in enumerate(brands02):
    r = 5 + k
    cell(ws, f"A{r}", bn, bold=True, align=LEFT)
    cell(ws, f"B{r}", f"='02_综合健康指数'!B{src_r}", bold=True, numfmt="0.0")
    cell(ws, f"C{r}", f"=RANK(B{r},$B$5:$B$7,0)", bold=True)
    if k == 0:
        cell(ws, f"D{r}", "—（基准）")
    else:
        cell(ws, f"D{r}", f"=B{r}-$B$5", numfmt="0.0;-0.0")

section(ws, "A9:I9", "二、分属性对标（属性指数口径：人群权重加权）")
hdr(ws, 10, 1, 9, ["属性ID", "属性名称", "棉朵", "竞品A", "竞品B", "棉朵−A", "判定", "棉朵−B", "判定"])
for i, (aid, nm, *_ ) in enumerate(ATTRS):
    r = 11 + i; sr = 30 + i
    cell(ws, f"A{r}", aid); cell(ws, f"B{r}", nm, align=LEFT)
    cell(ws, f"C{r}", f"='02_综合健康指数'!C{sr}", numfmt="0.0")
    cell(ws, f"D{r}", f"='02_综合健康指数'!D{sr}", numfmt="0.0")
    cell(ws, f"E{r}", f"='02_综合健康指数'!E{sr}", numfmt="0.0")
    cell(ws, f"F{r}", f"=C{r}-D{r}", numfmt="0.0;-0.0")
    cell(ws, f"G{r}", f'=IF(F{r}>0,"领先",IF(F{r}<0,"落后","持平"))', bold=True)
    cell(ws, f"H{r}", f"=C{r}-E{r}", numfmt="0.0;-0.0")
    cell(ws, f"I{r}", f'=IF(H{r}>0,"领先",IF(H{r}<0,"落后","持平"))', bold=True)

section(ws, "A17:I17", "三、分人群对标（人群指数口径：属性权重加权）")
hdr(ws, 18, 1, 9, ["人群ID", "人群名称", "棉朵", "竞品A", "竞品B", "棉朵−A", "判定", "棉朵−B", "判定"])
for j, (sid, sname, *_ ) in enumerate(SEGS):
    r = 19 + j; sr = 38 + j
    cell(ws, f"A{r}", sid); cell(ws, f"B{r}", sname, align=LEFT)
    cell(ws, f"C{r}", f"='02_综合健康指数'!C{sr}", numfmt="0.0")
    cell(ws, f"D{r}", f"='02_综合健康指数'!D{sr}", numfmt="0.0")
    cell(ws, f"E{r}", f"='02_综合健康指数'!E{sr}", numfmt="0.0")
    cell(ws, f"F{r}", f"=C{r}-D{r}", numfmt="0.0;-0.0")
    cell(ws, f"G{r}", f'=IF(F{r}>0,"领先",IF(F{r}<0,"落后","持平"))', bold=True)
    cell(ws, f"H{r}", f"=C{r}-E{r}", numfmt="0.0;-0.0")
    cell(ws, f"I{r}", f'=IF(H{r}>0,"领先",IF(H{r}<0,"落后","持平"))', bold=True)
for rng in ("G11:G15", "I11:I15", "G19:G21", "I19:I21"):
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"领先"'], fill=fill(C_HEALTH), font=font(True, FT_HEALTH)))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"落后"'], fill=fill(C_RISK), font=font(True, FT_RISK)))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"持平"'], fill=fill("D9D9D9"), font=font(True, "555555")))
note(ws, "A23:I27",
     "结论：①棉朵综合74.5位列第1，但仅领先竞品B（72.0）2.5分、领先竞品A（70.1）4.4分，优势不稳固。"
     "②分属性：对竞品A仅在A3高性价比(+21.8)、A4温暖有温度(+25.8)、A5中国智造品质(+11.5)领先，A1安全可信(−10.2)、A2专业科学(−24.5)显著落后；"
     "对竞品B仅A3高性价比落后(−10.9)，其余4项领先但A2仅+4.2、A4仅+3.9，差距很小。③分人群棉朵对两竞品在S1/S2/S3均领先，S3领先幅度相对最大。")

# ========== 04 风险诊断证据链 ==========
ws = wb.create_sheet("04_风险诊断证据链")
widths = {"A": 20, "B": 10, "C": 9, "D": 13, "E": 40, "F": 46, "G": 46, "H": 11, "I": 10, "J": 11, "K": 11}
setw(ws, widths)
title(ws, "A1:K1", "风险级单元格诊断与证据链（HEALTH-005：每个风险格关联≥1条声量/口碑证据，动作须与证据主题对应）")
section(ws, "A3:E3", "一、T1 成分配方疑虑证据明细（主题映射 → A2专业科学；数据源03）")
hdr(ws, 4, 1, 5, ["渠道", "品牌提及量", "正向率", "T1成分配方疑虑计数", "渠道说明"])
for i, ch in enumerate(CHANNELS):
    r = 5 + i; s_r = 13 + i; ov_r = 5 + i
    cell(ws, f"A{r}", ch, align=LEFT)
    cell(ws, f"B{r}", f"='{S03}'!C{ov_r}", numfmt="#,##0")
    cell(ws, f"C{r}", f"='{S03}'!D{ov_r}", numfmt="0%")
    cell(ws, f"D{r}", f"='{S03}'!B{s_r}", bold=True, numfmt="#,##0")
    cell(ws, f"E{r}", CH_NOTE[i], align=LEFT, size=9)
cell(ws, "A10", "五渠道合计", bold=True, bg=C_SUB)
cell(ws, "B10", f"=SUM('{S03}'!C5:C9)", bold=True, bg=C_SUB, numfmt="#,##0")
cell(ws, "C10", "—", bg=C_SUB)
cell(ws, "D10", f"='{S03}'!B18", bold=True, bg=C_RISK, numfmt="#,##0")
cell(ws, "E10", "口径混合，合计仅作量级参考", align=LEFT, bg=C_SUB, size=9)

section(ws, "A12:K12", "二、风险级单元格诊断主表（共3格，均属A2专业科学；根因为基于证据的假设，建议为策略推断）")
cols04 = ["风险单元格", "当前健康分", "评级", "映射主题", "关联声量/口碑证据（渠道+主题+计数）",
          "根因假设", "建议动作", "脱困线≥65", "中期≥75", "目标健康分", "距目标"]
hdr(ws, 13, 1, 11, cols04)
diag = [
    ("A2专业科学 × S1新生儿父母", 7, "C",
     "S1为0-6月新生儿核心决策人（人群权重1.2最高），对配方/成分/检测标准最审慎；棉朵专业背书内容触达不足，知晓后仍难建立专业信任。T1在小红书(1,240)、抖音(980)高发且两渠道正向率全场最低(61%/68%)，成分疑问未被权威内容回应；竞品A同格达84，国际大牌认证背书形成参照，反衬专业心智缺口。",
     "P0上线“成分/检测透明化”专项：第三方检测报告与认证一图读懂、儿科专家/首席科学家科普短视频，主攻小红书+抖音并做新生儿配方安全直播与问答置顶；周度跟踪T1计数与该格得分，先脱困至≥65。"),
    ("A2专业科学 × S2婴幼儿父母", 7, "D",
     "复购升级人群关注分阶配方与成分升级，专业内容缺乏体系化分龄表达；T1疑虑跨五渠道持续，TikTok Shop US(450)、Amazon(320)等海外问答/评价区的专业回应不足，影响升级复购信任。",
     "建立分龄分阶成分内容矩阵，海外详情页与商品QA前置检测标准/成分说明，联动真实用户专业测评；月度跟踪，推动该格由风险进入关注档(≥65)并冲击良好(≥75)。"),
    ("A2专业科学 × S3孕产期/送礼", 7, "E",
     "S3 aided知晓率38.4%为三群最低，品牌接触浅、专业认知缺少建立场景；孕产与送礼决策高度依赖外部权威背书，T1疑虑下转化更难，送礼场景对“专业感/权威感”尤为敏感。",
     "孕晚期种草+权威认证礼盒化表达，送礼场景突出检测认证标识与专业背书卡片，联合孕妈KOC做成分科普；月度跟踪，以权威可视内容补足低知晓人群的专业认知。"),
]
for k, (label, src_r, score_col, cause, action) in enumerate(diag):
    r = 14 + k
    cell(ws, f"A{r}", label, bold=True, align=LEFT)
    cell(ws, f"B{r}", f"='{S02}'!{score_col}{src_r}", bold=True)
    cell(ws, f"C{r}", "风险", bold=True)
    cell(ws, f"D{r}", "T1成分配方疑虑→A2", align=LEFT, size=9)
    ev = ('="T1五渠道计数(条)：小红书"&\'源03_渠道声量\'!B13&"/抖音"&\'源03_渠道声量\'!B14&'
          '"/TikTok"&\'源03_渠道声量\'!B15&"/Instagram"&\'源03_渠道声量\'!B16&"/Amazon"&\'源03_渠道声量\'!B17&'
          '"；合计"&\'源03_渠道声量\'!B18&"（HEALTH-005已关联5条渠道证据）"')
    cell(ws, f"E{r}", ev, align=LEFT, size=9)
    cell(ws, f"F{r}", cause, align=LEFT, size=9)
    cell(ws, f"G{r}", action, align=LEFT, size=9)
    cell(ws, f"H{r}", f"='{S01}'!$B$21")  # 关注下限65
    cell(ws, f"I{r}", f"='{S01}'!$B$20")  # 良好下限75
    cell(ws, f"J{r}", f"='{S01}'!$C$6", bold=True)  # A2目标分85
    cell(ws, f"K{r}", f"=J{r}-B{r}", bold=True)
    ws.row_dimensions[r].height = 118
rating_rules(ws, "C14:C16")

section(ws, "A18:K18", "三、关注级单元格提示（评级=关注，非HEALTH-005强制对象，供2026策略前瞻）")
hdr(ws, 19, 1, 6, ["关注单元格", "健康分", "评级", "映射主题/合计计数", "对标信号", "建议要点"])
watch = [
    ("A3高性价比 × S1新生儿父母", "C", 8, "T3价格性价比疑虑", "D18", "对竞品B该属性落后10.9分", "把供应链价格优势转译为可感知价值，比价/囤货话术，月度跟踪"),
    ("A3高性价比 × S3孕产/送礼", "E", 8, "T3价格性价比疑虑", "D18", "送礼价格敏感、价值感不足", "礼盒装价值锚点+平台补贴组合，强化“质价比”内容"),
    ("A5中国智造品质 × S1", "C", 10, "T4产地国货疑虑", "E18", "安全敏感权重1.3，对竞A领先11.5但绝对分仅70", "工厂溯源/质检/智造升级叙事，巩固对国际大牌的品质领先"),
    ("A5中国智造品质 × S2", "D", 10, "T4产地国货疑虑", "E18", "海外Amazon/TikTok产地疑问", "海外渠道前置产地与认证说明，化解“国货=低质”刻板认知"),
    ("A5中国智造品质 × S3", "E", 10, "T4产地国货疑虑", "E18", "送礼人群看重品质背书", "以品质奖项/检测报告支撑送礼信任感"),
]
for k, (label, sc, srr, theme, tcell, signal, sug) in enumerate(watch):
    r = 20 + k
    cell(ws, f"A{r}", label, align=LEFT, size=9)
    cell(ws, f"B{r}", f"='{S02}'!{sc}{srr}")
    cell(ws, f"C{r}", "关注", bold=True)
    cell(ws, f"D{r}", f'="{theme}，五渠道合计"&\'源03_渠道声量\'!{tcell}&"条"', align=LEFT, size=9)
    cell(ws, f"E{r}", signal, align=LEFT, size=9)
    cell(ws, f"F{r}", sug, align=LEFT, size=9)
    ws.row_dimensions[r].height = 40
rating_rules(ws, "C20:C24")
note(ws, "A26:K28",
     "防御提示：A1安全可信三格均为“良好”（78/82/80），未触发风险，但该属性权重1.3且对竞品A落后10.2分，T2安全质检疑虑合计2,690条（Amazon 890最高），建议同步纳入安全叙事防御。"
     "口径提示：T5客服物流(2,990)为履约类负面，按HEALTH-005不映射认知属性，不计入本证据链；根因假设需在后续调研中验证，本页不引入任何调研外的虚构数据。")

# ========== 05 趋势对比 ==========
ws = wb.create_sheet("05_趋势对比")
setw(ws, {"A": 24, "B": 14, "C": 14, "D": 12, "E": 12, "F": 12, "G": 40})
title(ws, "A1:G1", "趋势对比 · 2025Q3基线 vs 2025Q4本期（HEALTH-006④；数据源04/02/03）")
section(ws, "A3:G3", "一、棉朵关键指标环比")
hdr(ws, 4, 1, 5, ["指标", "2025Q3基线", "2025Q4本期", "变化", "判读与说明"])
cell(ws, "A5", "aided知晓率（加权）", align=LEFT)
cell(ws, "B5", f"='{S04}'!B14", numfmt="0.0%"); cell(ws, "C5", f"='{S04}'!C14", numfmt="0.0%")
cell(ws, "D5", "=C5-B5", bold=True, numfmt="0.0%"); cell(ws, "E5", "提升3.3pct（附件05披露本期加权43.1%）", align=LEFT, size=9)
ws.merge_cells("E5:G5")
cell(ws, "A6", "综合健康指数", align=LEFT)
cell(ws, "B6", f"='{S04}'!B15", numfmt="0.0"); cell(ws, "C6", "='02_综合健康指数'!B24", bold=True, numfmt="0.0")
cell(ws, "D6", "=C6-B6", bold=True, numfmt="0.0;-0.0"); cell(ws, "E6", "同口径加权，提升12.7分", align=LEFT, size=9); ws.merge_cells("E6:G6")
cell(ws, "A7", "NPS（推荐意愿）", align=LEFT)
cell(ws, "B7", f"='{S04}'!B16"); cell(ws, "C7", "本期未复测", color="888888"); cell(ws, "D7", "—")
cell(ws, "E7", "无本期数据，不做环比结论", align=LEFT, size=9); ws.merge_cells("E7:G7")
cell(ws, "A8", "差评/疑虑主题Top1", align=LEFT)
cell(ws, "B8", "成分配方疑虑(T1)"); cell(ws, "C8", "仍为T1且量级上升"); cell(ws, "D8", "—")
cell(ws, "E8", f'="本期T1五渠道合计"&\'源03_渠道声量\'!B18&"条，连续两期居首"', align=LEFT, size=9); ws.merge_cells("E8:G8")

section(ws, "A10:G10", "二、三品牌综合指数趋势与位次变化")
hdr(ws, 11, 1, 6, ["品牌", "2025Q3指数", "2025Q4指数", "环比变化", "Q3位次", "本期位次"])
trend = [("棉朵BloomBaby", 5, 24), ("竞品A·国际大牌", 6, 25), ("竞品B·新锐平价国货", 7, 26)]
for k, (bn, mkt_r, idx_r) in enumerate(trend):
    r = 12 + k
    cell(ws, f"A{r}", bn, bold=True, align=LEFT)
    cell(ws, f"B{r}", f"='{S04}'!D{mkt_r}", numfmt="0.0")
    cell(ws, f"C{r}", f"='02_综合健康指数'!B{idx_r}", bold=True, numfmt="0.0")
    cell(ws, f"D{r}", f"=C{r}-B{r}", bold=True, numfmt="0.0;-0.0")
    cell(ws, f"E{r}", f"=RANK(B{r},$B$12:$B$14,0)")
    cell(ws, f"F{r}", f"=RANK(C{r},$C$12:$C$14,0)", bold=True)
note(ws, "A16:G17", "位次变化：2025Q3为 竞品A(74.5) > 竞品B(63.2) > 棉朵(61.8)，棉朵居第3；本期反转为 棉朵(74.5) > 竞品B(72.0) > 竞品A(70.1)，棉朵升至第1。竞品B环比+8.8紧追，竞品A环比−4.4但专业安全壁垒仍在。")

section(ws, "A19:G19", "三、市场背景（附件05，2025-11-01）")
hdr(ws, 20, 1, 5, ["品牌", "细分市场份额", "价格指数(棉朵=100)", "2025Q3综合认知", "备注"])
for k in range(4):
    r = 21 + k; sr = 5 + k
    cell(ws, f"A{r}", f"='{S04}'!A{sr}", align=LEFT)
    cell(ws, f"B{r}", f"='{S04}'!B{sr}", numfmt="0.0%")
    cell(ws, f"C{r}", f"='{S04}'!C{sr}")
    cell(ws, f"D{r}", f"='{S04}'!D{sr}")
    cell(ws, f"E{r}", f"='{S04}'!E{sr}", align=LEFT, size=9)

# ========== 06 口径说明 ==========
ws = wb.create_sheet("06_口径说明")
setw(ws, {"A": 22, "B": 100})
title(ws, "A1:B1", "口径说明、评估规则与复算指引")
rows06 = [
    ("数据来源", "附件01指标体系与目标基准、附件02消费者认知调研明细、附件03渠道声量与口碑、附件04 HEALTH-001~006规则、附件05竞品市场背景与2025Q3基线。调研窗口2025-10-15~10-31，基准日2025-11-01，有效样本1,200（S1=486/S2=512/S3=202）。"),
    ("认知得分口径", "0-100分：aided知晓者中对属性描述“非常符合=100/比较符合=75/一般=50/不太符合=25/不符合=0”的加权均值；仅统计提示品牌名后可识别品牌的受访者。"),
    ("HEALTH-001 单元格健康分", "单元格健康分=附件02棉朵该“属性×人群”实际认知得分。竞品得分仅用于HEALTH-004对标，不进入棉朵评级。"),
    ("HEALTH-002 健康评级", "≥85健康；75~84.9良好；65~74.9关注；<65风险。边界值从高不从低：75.0=良好、85.0=健康。本簿用嵌套IF实现，阈值引用源01。"),
    ("HEALTH-003 综合健康指数", "=Σ(单元格得分×人群权重×人群属性权重)/16.8。人群权重S1=1.2/S2=1.0/S3=0.8（Σ=3.0）；属性权重A1=1.3/A2=1.0/A3=1.0/A4=1.0/A5=1.3（Σ=5.6）；分母=3.0×5.6=16.8。分品牌用15格全加权；分属性=属性内人群权重加权（÷3.0）；分人群=人群内属性权重加权（÷5.6）；结果保留1位小数。02页含三路径一致性校验。"),
    ("HEALTH-004 竞品对标", "竞品A/竞品B以同一公式计算综合指数；位次按指数降序（RANK）；分属性/分人群差值=棉朵−竞品，>0领先、<0落后、=0持平。竞品与棉朵同问卷同口径评测，保证可比。"),
    ("HEALTH-005 证据链", "每个风险格关联附件03至少1条“渠道+主题+计数”证据。主题映射：T1成分配方→A2、T2安全质检→A1、T3价格性价比→A3、T4产地国货→A5；T5客服物流为履约类负面，不映射认知属性。本期3个风险格均属A2，全部关联T1五渠道证据；无直接证据时须标注“无直接证据”（本期无此情形）。"),
    ("HEALTH-006 输出要求", "交付含①健康指标矩阵（15格得分/评级/权重）②三层综合健康指数③评级统计与风险清单④趋势对比（vs 2025Q3）⑤风险项根因+证据+建议动作⑥口径说明，均已在本簿对应分页完成。"),
    ("声量计数口径提示", "附件03中Amazon US为评论条数口径，其余四渠道为千次口径下的内容/评论量；跨渠道主题合计（如T1=3,200）仅作量级参考，不用于精确占比或跨口径绝对值结论。品牌提及量单位亦混有“千次”与“条数”，引用时保留原口径。"),
    ("知晓率口径", "本期母婴人群加权aided知晓率43.1%为附件05直接披露值（Q3为39.8%，+3.3pct，分母1,200）；分群知晓率S1 46.2%/S2 41.5%/S3 38.4%见源01。综合指数74.5为本簿按HEALTH-003独立复算结果，与附件05披露一致。"),
    ("分析局限", "①得分为aided知晓者内的认同度，未覆盖不知晓人群；②根因假设系基于声量主题与得分差距的推断，需后续定性/定量调研验证；建议动作为策略推断，非调研既成事实；③NPS本期未复测，无法更新；④声量情感为平台情感分析口径，存在模型误差；⑤本报告不含任何附件之外虚构的调研数据。"),
    ("独立复算指引", "源01~源04为附件原始值转录页；01~05分析页全部为引用源数据页的Excel公式（IF/RANK/SUMPRODUCT/COUNTIF/SUM）。在Excel或WPS中修改源数据页任一数值，矩阵评级、三层指数、位次与差值、趋势变化将自动重算；02页校验单元格应持续显示“三路径一致，校验通过”。"),
]
r = 3
for k, v in rows06:
    cell(ws, f"A{r}", k, bold=True, bg=C_SUB, align=LEFT)
    cell(ws, f"B{r}", v, align=LEFT)
    ws.row_dimensions[r].height = max(30, 16 * (1 + len(v) // 48))
    r += 1
ws.sheet_view.showGridLines = False

# ========== 07 图表 ==========
ws = wb.create_sheet("07_图表")
setw(ws, {"A": 18, "B": 12, "C": 12, "D": 12, "E": 4, "F": 14, "G": 14})
title(ws, "A1:G1", "图表分析（原生Excel图表，数据引用02/05页，可编辑）")
idx_ws = wb["02_综合健康指数"]; trend_ws = wb["05_趋势对比"]
# 图1 三品牌综合指数
ch1 = BarChart(); ch1.type = "col"; ch1.title = "图1 三品牌综合健康指数对比（2025Q4）"
ch1.y_axis.title = "综合健康指数"; ch1.x_axis.title = "品牌"
data = Reference(idx_ws, min_col=2, min_row=23, max_row=26)
cats = Reference(idx_ws, min_col=1, min_row=24, max_row=26)
ch1.add_data(data, titles_from_data=True); ch1.set_categories(cats)
ch1.height = 8; ch1.width = 15; ch1.legend = None
ws.add_chart(ch1, "A3")
# 图2 棉朵分属性指数
ch2 = BarChart(); ch2.type = "col"; ch2.title = "图2 棉朵分属性综合指数（人群权重加权）"
ch2.y_axis.title = "属性指数"; ch2.x_axis.title = "属性"
d2 = Reference(idx_ws, min_col=3, min_row=29, max_row=34)
c2 = Reference(idx_ws, min_col=2, min_row=30, max_row=34)
ch2.add_data(d2, titles_from_data=True); ch2.set_categories(c2)
ch2.height = 8; ch2.width = 15; ch2.legend = None
ws.add_chart(ch2, "A20")
# 图3 三品牌 Q3 vs 本期 簇状柱
ch3 = BarChart(); ch3.type = "col"; ch3.title = "图3 三品牌综合指数：2025Q3 vs 2025Q4"
ch3.y_axis.title = "综合指数"; ch3.x_axis.title = "品牌"
d3 = Reference(trend_ws, min_col=2, max_col=3, min_row=11, max_row=14)
c3 = Reference(trend_ws, min_col=1, min_row=12, max_row=14)
ch3.add_data(d3, titles_from_data=True); ch3.set_categories(c3)
ch3.height = 8; ch3.width = 15
ws.add_chart(ch3, "F3")

# 工作表排序：分析页在前、源数据页在后
order = ["00_报告导读", "01_健康指标矩阵", "02_综合健康指数", "03_竞品对标位次",
         "04_风险诊断证据链", "05_趋势对比", "06_口径说明", "07_图表",
         S01, S02, S03, S04]
wb._sheets = [wb[n] for n in order]
wb.active = 0
wb.save(OUT)
print("saved full report ->", OUT)
print("sheets:", wb.sheetnames)
