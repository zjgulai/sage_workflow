#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037538661404459 门店防损措施效果监控（棉朵BloomBaby 12家门店×收银退换防损措施）。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037538661404459"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
REPORT_DATE = date(2026, 11, 30)          # 监控报告基准日：全部评估窗口已关闭
WINDOW_DAYS = 90                          # 基线期/评估期各90天
# 预警阈值（评估期综合损耗率）
WATCH_RATE, RED_RATE, SEVERE_RATE = 0.0060, 0.0080, 0.0100
# 执行率阈值
EXEC_BAD, EXEC_WARN, EXEC_OK = 0.80, 0.90, 0.95
# 降幅分档界（decline=(基线率-评估率)/基线率）
SIG_DECLINE, GRADE_DECLINE, WORSE_DECLINE = 0.30, 0.10, -0.10
OK_DECLINE = 0.15                         # 效果达标所需综合降幅
BAD_SRC_RED = 2                           # 恶化源数≥2 → 专项整改
STRONG_EVAL_CAP = 0.0060                  # 效果显著要求评估综合率≤关注线
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"
def f2(x): return float(money(x))

SOURCES = ["收银短款", "价差漏检", "退货欺诈", "票据异常"]
SUBTYPES = {
 "收银短款": ["现金短款", "移动支付差异", "找零差错"],
 "价差漏检": ["标签价差", "促销价未生效", "会员价错漏"],
 "退货欺诈": ["无票退货", "重复退货", "换货套利", "虚构退货"],
 "票据异常": ["小票缺失", "票据篡改", "重复抵扣", "电子票未核销"],
}
# 措施→对应损耗源（与 T6 门店收银退换防损措施闭环）
MEASURES = [
 ("A", "收银扫码逐件核验", "价差漏检"),
 ("B", "退货扫码核验与原票核验", "退货欺诈"),
 ("C", "电子小票与纸质小票双轨留存", "票据异常"),
 ("D", "日终收银差异对账", "收银短款"),
]
MEASURE_MONITOR = {
 "A": "应执行=评估期成交笔数；实执行=扫码逐件核验完成笔数",
 "B": "应执行=评估期退货申请笔数；实执行=退货核验完成笔数",
 "C": "应执行=评估期应开小票数；实执行=规范开具小票数",
 "D": "应执行=评估期营业日数；实执行=完成日终对账天数",
}
PERIODS = ["基线期", "评估期"]

# 门店主数据：id, 店名, 区域, 面积㎡, 措施上线日, 基线销售额, 评估销售额,
# 基线源损耗率[收银短款,价差漏检,退货欺诈,票据异常], 评估源损耗率,
# 基线待核实金额, 评估待核实金额（待核实不计入损耗额）
STORE_ROWS = [
 ("D-01","五角场旗舰店","上海市杨浦区五角场",380,"2026-02-10",3200000.00,3350000.00,
  [0.0015,0.0030,0.0050,0.0015],[0.0008,0.0015,0.0024,0.0008],5200.00,6100.00),
 ("D-02","徐家汇店","上海市徐汇区徐家汇",320,"2026-02-24",2900000.00,3050000.00,
  [0.0012,0.0025,0.0045,0.0013],[0.0008,0.0016,0.0031,0.0008],4800.00,5300.00),
 ("D-03","静安寺店","上海市静安区静安寺",300,"2026-03-10",2700000.00,2820000.00,
  [0.0010,0.0020,0.0040,0.0010],[0.0006,0.0012,0.0027,0.0008],4100.00,4600.00),
 ("D-04","南京西路店","上海市静安区南京西路",290,"2026-03-24",2500000.00,2620000.00,
  [0.0010,0.0018,0.0034,0.0008],[0.0008,0.0013,0.0025,0.0006],3900.00,4200.00),
 ("D-05","绿地缤纷城店","上海市浦东新区花木",270,"2026-04-07",2400000.00,2510000.00,
  [0.0009,0.0016,0.0032,0.0008],[0.0007,0.0012,0.0026,0.0007],3600.00,3900.00),
 ("D-06","正大广场店","上海市浦东新区陆家嘴",260,"2026-04-21",2300000.00,2410000.00,
  [0.0008,0.0015,0.0030,0.0007],[0.0007,0.0012,0.0025,0.0006],3400.00,3700.00),
 ("D-07","八佰伴店","上海市黄浦区南京东路",250,"2026-05-05",2200000.00,2320000.00,
  [0.0010,0.0018,0.0038,0.0009],[0.0008,0.0017,0.0033,0.0007],3300.00,3600.00),
 ("D-08","大上海时代广场店","上海市黄浦区人民广场",310,"2026-05-19",3500000.00,3680000.00,
  [0.0018,0.0030,0.0055,0.0017],[0.0014,0.0024,0.0045,0.0012],6800.00,7400.00),
 ("D-09","瑞虹天地店","上海市静安区曹家渡",280,"2026-06-02",2600000.00,2740000.00,
  [0.0012,0.0022,0.0042,0.0014],[0.0005,0.0010,0.0050,0.0007],4400.00,5100.00),
 ("D-10","前滩太古里店","上海市浦东新区前滩",240,"2026-06-16",2100000.00,2210000.00,
  [0.0012,0.0020,0.0040,0.0013],[0.0008,0.0013,0.0027,0.0008],3100.00,3500.00),
 ("D-11","港汇恒隆店","上海市徐汇区淮海中路",330,"2026-06-30",3800000.00,3990000.00,
  [0.0020,0.0032,0.0060,0.0018],[0.0016,0.0026,0.0050,0.0013],7900.00,8600.00),
 ("D-12","张江高科店","上海市浦东新区张江",220,"2026-07-14",1900000.00,2010000.00,
  [0.0010,0.0020,0.0038,0.0012],[0.0008,0.0024,0.0030,0.0014],2800.00,3200.00),
]
# 措施执行记录：sid -> [(应执行,实执行)x4] 对应 MEASURES 顺序 A/B/C/D
EXEC_ROWS = {
 "D-01":[(18600,18120),(742,728),(18400,17950),(90,88)],
 "D-02":[(16900,16500),(655,642),(16700,16300),(90,88)],
 "D-03":[(15800,15400),(598,586),(15600,15200),(90,88)],
 "D-04":[(14700,14350),(521,510),(14500,14150),(90,88)],
 "D-05":[(14200,13850),(486,476),(14000,13650),(90,88)],
 "D-06":[(13600,13280),(452,444),(13400,12462),(90,88)],
 "D-07":[(12900,11868),(418,410),(12700,12280),(90,88)],
 "D-08":[(20500,19900),(812,755),(20300,19750),(90,88)],
 "D-09":[(15100,14700),(566,515),(14900,14500),(90,88)],
 "D-10":[(12400,11900),(433,368),(12200,11850),(90,88)],
 "D-11":[(22300,21700),(891,872),(22100,21550),(90,88)],
 "D-12":[(11200,10750),(377,320),(11000,8580),(90,68)],
}

# ---------- 期间与金额计算 ----------
def grade_of(decline):
    if decline >= SIG_DECLINE: return "显著改善"
    if decline >= GRADE_DECLINE: return "改善"
    if decline > WORSE_DECLINE: return "基本持平"
    return "恶化"

STORES = []
for idx, row in enumerate(STORE_ROWS):
    (sid,name,dist,area,golive,sb,se,rb,evr,pb,pe) = row
    g = dt(golive)
    bs, be = g - timedelta(days=WINDOW_DAYS), g - timedelta(days=1)
    es, ee = g, g + timedelta(days=WINDOW_DAYS - 1)
    sales = {"基线期": money(sb), "评估期": money(se)}
    amts = {}
    for p, rates, s in (("基线期", rb, sales["基线期"]), ("评估期", evr, sales["评估期"])):
        parts = [money(D(str(r)) * s) for r in rates]
        amts[p] = parts
    pend = {"基线期": money(pb), "评估期": money(pe)}
    st = dict(id=sid, name=name, district=dist, area=area, go_live=g,
              base_start=bs, base_end=be, eval_start=es, eval_end=ee,
              sales=sales, rates={"基线期": rb, "评估期": evr},
              amts=amts, pend=pend, idx=idx)
    for p in PERIODS:
        st[f"loss_{p}"] = sum(amts[p], D("0.00"))
        st[f"rate_{p}"] = st[f"loss_{p}"] / sales[p]
        st[f"src_rate_{p}"] = [amts[p][k] / sales[p] for k in range(4)]
    st["total_decline"] = float((st["rate_基线期"] - st["rate_评估期"]) / st["rate_基线期"])
    st["total_grade"] = grade_of(st["total_decline"])
    st["src_declines"], st["src_grades"] = [], []
    for k in range(4):
        r1, r2 = st["src_rate_基线期"][k], st["src_rate_评估期"][k]
        d = float((r1 - r2) / r1)
        st["src_declines"].append(d)
        st["src_grades"].append(grade_of(d))
    st["bad_src"] = sum(1 for g in st["src_grades"] if g == "恶化")
    st["exec"] = []
    for m, (should, actual) in zip(MEASURES, EXEC_ROWS[sid]):
        rate = D(actual) / D(should)
        st["exec"].append(dict(code=m[0], name=m[1], src=m[2], should=should,
                               actual=actual, rate=rate,
                               grade="达标" if rate >= EXEC_OK else "待改进" if rate >= EXEC_BAD else "未达标"))
    st["min_exec"] = min(e["rate"] for e in st["exec"])
    st["min_exec_measure"] = min(st["exec"], key=lambda e: e["rate"])
    st["exec_ok_count"] = sum(1 for e in st["exec"] if e["grade"] == "达标")
    # 预警级别：红>黄>无
    if st["rate_评估期"] > RED_RATE or st["bad_src"] >= BAD_SRC_RED:
        st["warning"] = "红色预警"
    elif (st["rate_评估期"] > WATCH_RATE or st["bad_src"] == 1
          or st["total_grade"] == "恶化" or st["min_exec"] < EXEC_WARN):
        st["warning"] = "黄色预警"
    else:
        st["warning"] = "无预警"
    severe = st["rate_评估期"] > SEVERE_RATE or st["bad_src"] >= BAD_SRC_RED
    warn = (st["rate_评估期"] > RED_RATE or st["bad_src"] >= 1
            or st["total_grade"] == "恶化" or st["min_exec"] < EXEC_WARN)
    ok15 = st["total_decline"] >= OK_DECLINE and st["min_exec"] >= EXEC_OK
    strong = (st["total_decline"] >= SIG_DECLINE and st["rate_评估期"] <= STRONG_EVAL_CAP
              and st["min_exec"] >= EXEC_OK)
    if severe: st["conclusion"] = "专项整改"
    elif warn: st["conclusion"] = "预警调整"
    elif not ok15: st["conclusion"] = "巩固提升"
    elif strong: st["conclusion"] = "效果显著"
    else: st["conclusion"] = "效果达标"
    # 恶化源文本 / 最低执行措施文本
    bad_names = [SOURCES[k] for k in range(4) if st["src_grades"][k] == "恶化"]
    st["bad_src_text"] = "、".join(bad_names) if bad_names else "无"
    st["min_exec_text"] = f'{st["min_exec_measure"]["name"]}（{st["min_exec_measure"]["code"]}）'
    # 调整建议文本与责任/时限
    er2 = st["rate_评估期"]
    if st["conclusion"] == "专项整改":
        st["suggestion"] = (f'纳入专项整改：{st["bad_src_text"]}损耗源恶化且评估综合率{er2*100:.2f}%；'
                            f'重点整改措施执行缺口（最低执行率{st["min_exec"]*100:.0f}%对应{st["min_exec_text"]}）；'
                            f'由门店店长牵头建立每日盘点与出入口双人复核机制，14天内提交整改报告。')
        st["owner"], st["deadline"] = "门店店长+防损专员", "整改启动后14天内"
    elif st["conclusion"] == "预警调整":
        st["suggestion"] = (f'预警调整：{st["bad_src_text"]}损耗源需重点关注，最低执行率措施为{st["min_exec_text"]}；'
                            f'建议对恶化源加密巡查频次并复核收银/退货流程，下个监控周期复验。')
        st["owner"], st["deadline"] = "门店运营经理", "下个监控周期（30天）"
    elif st["conclusion"] == "巩固提升":
        st["suggestion"] = (f'巩固提升：综合降幅{st["total_decline"]*100:.1f}%未达效果达标线，'
                            f'最低执行率措施{st["min_exec_text"]}；建议补齐薄弱环节人员培训并维持现有措施频次。')
        st["owner"], st["deadline"] = "门店运营经理", "下个监控周期（30天）"
    elif st["conclusion"] == "效果显著":
        st["suggestion"] = (f'效果显著：综合损耗率降幅{st["total_decline"]*100:.1f}%且评估期综合率{er2*100:.2f}%'
                            f'（≤关注线{STRONG_EVAL_CAP*100:.2f}%），执行率全部≥{EXEC_OK*100:.0f}%；'
                            f'建议沉淀措施清单作为门店防损标准模板并向同区域门店推广。')
        st["owner"], st["deadline"] = "防损专员", "本周期内归档"
    else:
        st["suggestion"] = (f'效果达标：综合损耗率降幅{st["total_decline"]*100:.1f}%，'
                            f'评估期综合率{er2*100:.2f}%，各源无恶化；建议保持措施执行频次并纳入常规巡检。')
        st["owner"], st["deadline"] = "门店运营经理", "下个监控周期（30天）"
    STORES.append(st)

# ---------- 损耗事件生成（确定性拆分，合计=期间源损耗额） ----------
EVENTS = []
FRACS = {1: [1.0], 2: [0.55, 0.45], 3: [0.40, 0.35, 0.25]}
eid_n = 0
for st in STORES:
    i = st["idx"]
    for p_idx, p in enumerate(PERIODS):
        ps, pe = (st["base_start"], st["base_end"]) if p == "基线期" else (st["eval_start"], st["eval_end"])
        for s_idx, src in enumerate(SOURCES):
            total = st["amts"][p][s_idx]
            k = 1 + (i * 5 + p_idx * 3 + s_idx * 7) % 3
            parts = []
            for j in range(k - 1):
                parts.append(money(total * D(str(FRACS[k][j]))))
            parts.append(money(total - sum(parts, D("0.00"))))
            assert all(x > 0 for x in parts), (st["id"], p, src, parts)
            for j, amt in enumerate(parts):
                eid_n += 1
                off = int((j + 1) * WINDOW_DAYS / (k + 1)) - 1 + ((i * 3 + s_idx * 5 + j * 7) % 5) - 2
                off = max(0, min(WINDOW_DAYS - 1, off))
                sub = SUBTYPES[src][(i + p_idx + s_idx + j) % len(SUBTYPES[src])]
                status = "已核销" if (i + p_idx + s_idx + j) % 2 == 0 else "已报损"
                EVENTS.append(dict(id=f"LS-{eid_n:04d}", store=st["id"], period=p, src=src,
                                   sub=sub, day=ps + timedelta(days=off), amount=amt,
                                   status=status, flag=1))
        # 待核实记录：不计入损耗额，单独列示
        eid_n += 1
        psrc = SOURCES[(i + p_idx) % 4]
        EVENTS.append(dict(id=f"LS-{eid_n:04d}", store=st["id"], period=p, src=psrc,
                           sub=SUBTYPES[psrc][(i + p_idx) % len(SUBTYPES[psrc])],
                           day=ps + timedelta(days=30 + (i * 7 + p_idx * 11) % 40),
                           amount=st["pend"][p], status="待核实", flag=0))

# ---------- 汇总与断言 ----------
CNT_CONCL = Counter(s["conclusion"] for s in STORES)
CNT_WARN = Counter(s["warning"] for s in STORES)
CNT_TGRADE = Counter(s["total_grade"] for s in STORES)
SRC_GRADE_CNT = Counter(g for s in STORES for g in s["src_grades"])
EXEC_GRADE_CNT = Counter(e["grade"] for s in STORES for e in s["exec"])
BAD_SRC_CNT = Counter(s["bad_src"] for s in STORES)
COUNTED_EVENTS = sum(1 for e in EVENTS if e["flag"] == 1)
PENDING_EVENTS = len(EVENTS) - COUNTED_EVENTS
EXP_COUNTED = sum(1 + (st["idx"] * 5 + p * 3 + s * 7) % 3
                  for st in STORES for p in range(2) for s in range(4))
assert len(STORES) == 12
assert (COUNTED_EVENTS, PENDING_EVENTS, EXP_COUNTED) == (EXP_COUNTED, 24, EXP_COUNTED)
assert EXP_COUNTED == sum(1 for e in EVENTS if e["flag"] == 1)
# 事件金额回加=期间源损耗额
for st in STORES:
    for p in PERIODS:
        for k, src in enumerate(SOURCES):
            s = sum((e["amount"] for e in EVENTS if e["store"] == st["id"] and e["period"] == p
                     and e["src"] == src and e["flag"] == 1), D("0.00"))
            assert s == st["amts"][p][k], (st["id"], p, src, s, st["amts"][p][k])
# 边界安全断言：所有判定量距阈值≥0.002（比率）或≥0.003（降幅/执行率）
for s in STORES:
    for d in [s["total_decline"]] + s["src_declines"]:
        for b in (SIG_DECLINE, GRADE_DECLINE, WORSE_DECLINE, OK_DECLINE):
            assert abs(d - b) > 0.003, (s["id"], d, b)
    r_eval = float(s["rate_评估期"])
    for b in (WATCH_RATE, RED_RATE, SEVERE_RATE, STRONG_EVAL_CAP):
        assert abs(r_eval - b) > 0.0001, (s["id"], r_eval, b)
    for e in s["exec"]:
        for b in (EXEC_BAD, EXEC_WARN, EXEC_OK):
            assert abs(float(e["rate"]) - b) > 0.003, (s["id"], e["code"], float(e["rate"]), b)
print("stores=12 events=", len(EVENTS), "counted=", COUNTED_EVENTS, "pending=", PENDING_EVENTS)
print("conclusions:", dict(CNT_CONCL), "warnings:", dict(CNT_WARN))
print("total grades:", dict(CNT_TGRADE), "src grades:", dict(SRC_GRADE_CNT))
print("exec grades:", dict(EXEC_GRADE_CNT), "bad_src dist:", dict(BAD_SRC_CNT))

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, INTG = '0.00', '0.000000%', '#,##0', '0.000000'

def put(ws,row,col,val,fmt=None,bold=False,fill=None):
    c = ws.cell(row,col)
    if isinstance(val,tuple) and isinstance(val[0],str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title,f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt: c.number_format = fmt
    if bold: c.font = HF if fill else Font(bold=True)
    if fill: c.fill = fill
    c.alignment = Alignment(wrap_text=True,vertical="center",horizontal="right" if fmt else "left")
    return c

def sheet_table(wb,name,title,headers,rows,widths=None,fmts=None,notes=None,start=4):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1,1,title).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
    ws.row_dimensions[3].height = 32
    for i,row in enumerate(rows,start):
        for j,v in enumerate(row,1): put(ws,i,j,v,fmt=(fmts or {}).get(j))
    if widths: autowidth(ws,widths)
    if notes:
        for k,n in enumerate(notes,start+len(rows)):
            ws.cell(k,1,n).font = NF
            ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=len(headers))
    wrap_all(ws,1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb,path):
    wb.save(path)
    if not CACHE: return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("",ns)
    with zipfile.ZipFile(path) as z:
        files = {n:z.read(n) for n in z.namelist()}
    wr = ET.fromstring(files["xl/workbook.xml"])
    rel = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets = {}
    for e in rel:
        raw = e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]] = raw if raw.startswith("xl/") else "xl/"+raw
    sm = {e.attrib["name"]:targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (s,coord),v in CACHE.items(): byfile.setdefault(sm[s],{})[coord] = v
    for fn,vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals: continue
            v = vals[c.attrib["r"]]
            if isinstance(v,str): c.attrib["t"] = "str"
            else: c.attrib.pop("t",None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None: ve = ET.SubElement(c,f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v,str) else repr(float(v))
        files[fn] = ET.tostring(root,encoding="utf-8",xml_declaration=True)
    with zipfile.ZipFile(path,"w",zipfile.ZIP_DEFLATED) as z:
        for n,v in files.items(): z.writestr(n,v)
    CACHE.clear()

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self,rows): self.rows=rows; self.flat=[v for row in rows for v in row]
def flatten(value):
    if isinstance(value,XRange): return list(value.flat)
    if isinstance(value,(list,tuple)):
        out=[]
        for item in value: out.extend(flatten(item))
        return out
    return [value]
def xl_round(value,ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum,rounding=ROUND_HALF_UP))
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if value == criteria)
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if value == criteria),0)
def xsumifs(*args):
    sumrng=flatten(args[0]); ranges=[flatten(x) for x in args[1::2]]; criteria=args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(values[i] == criterion for values,criterion in zip(ranges,criteria))),0)
def xvlookup(key,table,col_index,exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index)-1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def excel_text(value):
    if value is None: return ""
    if isinstance(value,bool): return "TRUE" if value else "FALSE"
    if isinstance(value,(int,float)) and float(value).is_integer(): return str(int(value))
    return str(value)
def split_concat(expr):
    parts=[]; depth=0; in_string=False; start=0; i=0
    while i < len(expr):
        ch=expr[i]
        if ch == '"':
            if in_string and i+1 < len(expr) and expr[i+1] == '"': i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(': depth += 1
            elif ch == ')': depth -= 1
            elif ch == '&' and depth == 0: parts.append(expr[start:i]); start=i+1
        i += 1
    parts.append(expr[start:])
    return parts
def eval_excel_formula(formula,wb,cache,stack=(),current_sheet=None):
    expr=formula[1:].strip(); parts=split_concat(expr)
    if len(parts)>1: return ''.join(excel_text(eval_excel_expr(part,wb,cache,stack,current_sheet)) for part in parts)
    return eval_excel_expr(expr,wb,cache,stack,current_sheet)
def eval_excel_expr(expr,wb,cache,stack=(),current_sheet=None):
    literals=[]
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr=re.sub(r'"(?:[^"]|"")*"',hold,expr)
    expr=expr.replace('_xlfn.STDEV.S','STDEV_S')
    pattern=r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet=match.group(1); first=(match.group(2) or match.group(4)).replace('$',''); last=match.group(3) or match.group(5)
        if last: return f'CELL({sheet!r},{first!r},{last.replace("$","")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr=re.sub(pattern,ref,expr)
    expr=expr.replace('<>','!=')
    expr=re.sub(r'(?<![<>!])=(?!=)','==',expr)
    expr=re.sub(r'\bFALSE\b','False',expr); expr=re.sub(r'\bTRUE\b','True',expr)
    for i,literal in enumerate(literals): expr=expr.replace(f'__L{i}__',literal)
    def cell_value(sheet,address):
        sheet=sheet or current_sheet or wb.active.title; key=(sheet,address)
        if key in cache: return cache[key]
        raw=wb[sheet][address].value
        if isinstance(raw,str) and raw.startswith('='):
            if key in stack: raise ValueError('circular formula '+repr(key))
            value=eval_excel_formula(raw,wb,cache,stack+(key,),sheet); cache[key]=value; return value
        if isinstance(raw,(date,datetime)): return float(to_excel(raw))
        return raw
    def cell(sheet,address,end=None):
        sheet=sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet,c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet,address)
    def stdev_s(*args):
        values=[float(v) for v in flatten(args)]; mean=sum(values)/len(values)
        return (sum((v-mean)**2 for v in values)/(len(values)-1))**0.5
    env={'CELL':cell,'IF':lambda condition,yes,no: yes if condition else no,'IFERROR':lambda value,fallback:value,
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'ROUND':xl_round,
         'SUM':lambda *args: sum((float(v) for v in flatten(args)),0.0),'COUNTIF':xcountif,'COUNTIFS':xcountifs,
         'SUMIF':xsumif,'SUMIFS':xsumifs,'COUNTA':lambda *args: sum(1 for v in flatten(args) if v not in (None,'')),
         'AVERAGE':lambda *args: sum(float(v) for v in flatten(args))/len(flatten(args)),
         'MIN':lambda *args: min(flatten(args)),'MAX':lambda *args: max(flatten(args)),'STDEV_S':stdev_s,
         'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda value: len(excel_text(value))}
    return eval(expr,{'__builtins__':{}},env)
def validate_formula_semantics(wb):
    formulas=[(ws.title,c.coordinate,c.value) for ws in wb for row in ws for c in row if c.data_type=='f']
    expected_keys={(s,coord) for (s,coord) in EXPECT}; actual_keys={(s,coord) for s,coord,_ in formulas}
    assert actual_keys == expected_keys,(sorted(actual_keys-expected_keys)[:5],sorted(expected_keys-actual_keys)[:5])
    cache={}; errors=[]; max_error=0.0
    for sheet,coord,formula in formulas:
        got=eval_excel_formula(formula,wb,cache,current_sheet=sheet); expected=EXPECT[(sheet,coord)]
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error

# ---------- attachments ----------
# 附件01：监控任务书与口径规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"监控任务书",f"{ENTITY} · 门店防损措施效果监控任务书",["项目","内容"],[
 ["监控主体",f"{COMPANY}（品牌：{ENTITY}）门店网络"],["监控对象","12家门店收银/退换防损措施（扫码核验、退货核验、小票合规、日终对账）"],
 ["监控性质","措施上线前后对比：每店基线期=措施上线前90天，评估期=上线日起90天"],["报告基准日",REPORT_DATE.isoformat()],
 ["损耗域","收银短款、价差漏检、退货欺诈、票据异常四类门店损耗源"],["输出","门店防损措施效果监控报告.xlsx"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[30,110])
sheet_table(wb,"评估窗口与口径",f"{ENTITY} · 评估窗口与核算口径",["口径项","规则","说明"],[
 ["评估窗口",f"基线期={WINDOW_DAYS}天（上线日前）、评估期={WINDOW_DAYS}天（上线日起）；首尾日均计入","各店按自身上线日对齐，不用统一自然月"],
 ["期间损耗率","损耗率=期间计入损耗金额/期间销售额","分母为该期门店销售额，单位元"],
 ["计入口径","处理状态为已核销/已报损的事件计入损耗额","待核实记录不计入损耗额，单独列示金额与笔数"],
 ["源级损耗率","各损耗源损耗额/同期销售额","四源合计=综合损耗额"],
 ["措施执行率","执行率=实执行次数/应执行次数","仅评估期口径；基线期措施未上线不考核"],
 ["金额精度","Decimal+ROUND_HALF_UP保留2位","百分比保留6位小数"],["勾稽要求","事件级金额加总=期间源损耗额；分项合计=合计","所有勾稽差必须为0"]],
 [16,52,72])
sheet_table(wb,"阈值与分档标准",f"{ENTITY} · 预警阈值与效果分档",["项目","阈值/界值","判定规则"],[
 ["综合损耗率关注线","评估期综合损耗率>0.60%","触发黄色预警观察"],
 ["综合损耗率红线","评估期综合损耗率>0.80%","触发红色预警/预警调整"],
 ["综合损耗率严重线","评估期综合损耗率>1.00%","触发专项整改"],
 ["源级恶化界","评估源损耗率≥基线×1.10（降幅≤-10%）","该源档位=恶化；恶化源数=1黄预警、≥2专项整改"],
 ["显著改善","综合/源级降幅≥30%","效果分档最高档"],
 ["改善","降幅≥10%且<30%","效果分档中间档"],
 ["基本持平","降幅>-10%且<10%","效果分档"],
 ["恶化","降幅≤-10%","效果分档最低档"],
 ["执行率达标","≥95%","措施执行档位"],
 ["执行率待改进","≥80%且<95%","措施执行档位"],
 ["执行率未达标","<80%","措施执行档位；<90%触发预警"],
 ["结论优先级","专项整改→预警调整→巩固提升→效果显著→效果达标","互斥分类，先命中先判定"]],
 [20,44,72])
wb.save(os.path.join(ATT,"附件01_防损监控任务书与口径规则.xlsx"))

# 附件02：门店与措施上线台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"门店台账",f"{ENTITY} · 12家门店措施上线与期间台账",
 ["门店ID","店名","区域","门店面积㎡","措施上线日","基线期起","基线期止","评估期起","评估期止","基线销售额","评估销售额","基线待核实金额","评估待核实金额"],
 [[s["id"],s["name"],s["district"],s["area"],s["go_live"],s["base_start"],s["base_end"],s["eval_start"],s["eval_end"],f2(s["sales"]["基线期"]),f2(s["sales"]["评估期"]),f2(s["pend"]["基线期"]),f2(s["pend"]["评估期"])] for s in STORES],
 [12,20,20,12,14,14,14,14,14,16,16,16,16],{5:"yyyy-mm-dd",6:"yyyy-mm-dd",7:"yyyy-mm-dd",8:"yyyy-mm-dd",10:NUM2,11:NUM2,12:NUM2,13:NUM2},
 ["各店措施于上线日统一生效；基线期与评估期均为90天，首尾日计入；销售额单位元。"])
sheet_table(wb,"措施清单",f"{ENTITY} · 收银退换防损措施清单",
 ["措施代码","措施名称","对应损耗源","监控指标","上线批次"],
 [[m[0],m[1],m[2],MEASURE_MONITOR[m[0]],"2026年集中上线"] for m in MEASURES],
 [12,34,14,72,14])
sheet_table(wb,"口径说明",f"{ENTITY} · 门店台账口径",["字段","说明"],[
 ["措施上线日","四项收银退换防损措施在该店统一生效日期；此前为旧流程基线"],
 ["基线期","上线日前90天（上线日-90至上线日-1），作为措施前对照"],
 ["评估期","上线日起90天（上线日至上线日+89），作为措施后观察"],
 ["销售额","期间门店含税销售额，损耗率分母；基线/评估分列"],
 ["待核实金额","期间内登记但尚未核实的疑似损耗金额，不计入损耗额"],
 ["损耗源映射","扫码核验→价差漏检；退货核验→退货欺诈；小票合规→票据异常；日终对账→收银短款"]],
 [18,110])
wb.save(os.path.join(ATT,"附件02_门店与措施上线台账.xlsx"))

# 附件03：损耗事件台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"损耗事件明细",f"{ENTITY} · 门店损耗事件明细台账（基线+评估两期）",
 ["事件ID","门店ID","期间","损耗源","损耗类型","发生日期","金额","处理状态","计入标记"],
 [[e["id"],e["store"],e["period"],e["src"],e["sub"],e["day"],f2(e["amount"]),e["status"],e["flag"]] for e in EVENTS],
 [12,12,10,12,16,14,14,12,10],{6:"yyyy-mm-dd",7:NUM2,9:INT},
 ["计入标记=1的事件计入期间损耗额；待核实记录标记=0，仅列示不计入；金额单位元。"])
sheet_table(wb,"损耗源与状态口径",f"{ENTITY} · 损耗源分类与状态口径",["项目","口径","说明"],[
 ["收银短款","现金短款/移动支付差异/找零差错","日终对账发现的收银环节差异"],
 ["价差漏检","标签价差/促销价未生效/会员价错漏","扫码核验应拦截的错价漏收"],
 ["退货欺诈","无票退货/重复退货/换货套利/虚构退货","退货核验应拦截的异常退换"],
 ["票据异常","小票缺失/票据篡改/重复抵扣/电子票未核销","小票双轨留存应覆盖的票据风险"],
 ["已核销","已完成核实并计入损耗","计入损耗额"],
 ["已报损","已报损待财务入账","计入损耗额"],
 ["待核实","登记未完成核实","不计入损耗额，单独统计"]],
 [14,44,72])
wb.save(os.path.join(ATT,"附件03_损耗事件台账.xlsx"))

# 附件04：措施执行台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
exec_rows=[]
for s in STORES:
    for e in s["exec"]:
        exec_rows.append([f'{s["id"]}|{e["code"]}',s["id"],e["code"],e["name"],e["src"],e["should"],e["actual"]])
sheet_table(wb,"执行记录明细",f"{ENTITY} · 措施执行记录明细（评估期口径）",
 ["执行键","门店ID","措施代码","措施名称","对应损耗源","应执行次数","实执行次数"],
 exec_rows,[16,12,12,34,14,14,14],{6:INT,7:INT},
 ["应执行/实执行为评估期90天累计次数；执行率=实执行/应执行。"])
sheet_table(wb,"执行口径",f"{ENTITY} · 措施执行监控口径",["措施","应执行定义","实执行定义","对应损耗源"],[
 [m[1],MEASURE_MONITOR[m[0]].split("；")[0],MEASURE_MONITOR[m[0]].split("；")[1],m[2]] for m in MEASURES]+[
 ["执行率","实执行次数/应执行次数","分母为0时按0处理","—"],
 ["执行档位","≥95%达标；≥80%待改进；<80%未达标","执行率<90%触发预警","—"]],
 [22,52,52,14])
wb.save(os.path.join(ATT,"附件04_措施执行台账.xlsx"))

# 附件05：预警阈值与调整规则矩阵
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"预警阈值矩阵",f"{ENTITY} · 预警级别触发矩阵",["预警级别","触发条件（满足其一）","优先级","处置动作"],[
 ["红色预警","评估期综合损耗率>0.80%；或恶化源数≥2","1","纳入专项整改，门店运营经理牵头30天内复测"],
 ["黄色预警","评估期综合损耗率>0.60%；或恶化源数=1；或综合档位=恶化；或任一措施执行率<90%","2","防损专员跟踪，下轮监控复核"],
 ["无预警","不满足红/黄任一条件","3","常规月度监控"]],
 [14,80,10,52])
sheet_table(wb,"结论判定矩阵",f"{ENTITY} · 最终结论判定矩阵（互斥，按优先级）",["最终结论","适用条件","含义"],[
 ["专项整改","评估综合率>1.00% 或 恶化源数≥2","损耗绝对水平严重或多源恶化，需公司层面介入"],
 ["预警调整","评估综合率>0.80% 或 恶化源数=1 或 综合恶化 或 最低执行率<90%","触发预警，需调整措施或执行"],
 ["巩固提升","未预警且（综合降幅<15% 或 最低执行率<95%）","未达标线，需巩固执行或观察"],
 ["效果显著","综合降幅≥30% 且 评估综合率≤0.60% 且 全部执行率≥95%","措施效果最佳档"],
 ["效果达标","综合降幅≥15% 且 全部执行率≥95%（未达显著条件）","措施达标档"]],
 [14,80,60])
sheet_table(wb,"调整建议规则",f"{ENTITY} · 调整建议输出规则",["触发情形","建议方向","责任岗位","时限"],[
 ["专项整改","公司层面专项整改组进驻；冻结措施参数调整，先保执行再优化","风控专员+门店运营经理","30日内复测"],
 ["预警-损耗率超线","维持措施并加密对应损耗源抽查；30天内复测综合率","防损专员","30日"],
 ["预警-源级恶化","对恶化源专项整顿（如退货欺诈核查、票据抽查）","防损专员","15日"],
 ["预警-执行不到位","门店经理带队整改执行记录，回补核验凭证","门店运营经理","7日"],
 ["巩固提升","补齐待改进执行项；复核执行率回到95%以上后复评","防损专员","下轮监控"],
 ["效果显著/达标","保持现行措施；将有效做法复制到同区域门店","供应链分析师","季度复盘"]],
 [22,64,30,16])
sheet_table(wb,"统计口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["门店覆盖","12家门店全覆盖","逐项判定=12行"],
 ["期间复算","12店×2期=24行","期间起止与台账一致"],
 ["事件闭合","计入事件+待核实事件=事件总数","192+24=216"],
 ["源级分档","12店×4源=48格","四档合计=48"],
 ["执行监控","12店×4措施=48条","三档合计=48"],
 ["结论分布","五类结论互斥","合计=12"],
 ["预警分布","红/黄/无互斥","合计=12"],
 ["勾稽","所有分项合计=合计，差异=0","金额差=0.00"]],
 [18,44,44])
wb.save(os.path.join(ATT,"附件05_预警阈值与调整规则矩阵.xlsx"))

# ---------- deliverable ----------
# 监控说明快照行位（公式引用的唯一事实源；行位由数据量决定）
N_EVT = len(EVENTS)                       # 216
PERIOD_SNAP = "'监控说明'!$A$17:$L$40"     # 期间键..期间止(24行)
EVT_B = f"'监控说明'!$B$44:$B${43 + N_EVT}"   # 门店ID
EVT_C = f"'监控说明'!$C$44:$C${43 + N_EVT}"   # 期间
EVT_D = f"'监控说明'!$D$44:$D${43 + N_EVT}"   # 损耗源
EVT_G = f"'监控说明'!$G$44:$G${43 + N_EVT}"   # 金额
EVT_I = f"'监控说明'!$I$44:$I${43 + N_EVT}"   # 计入标记
EX_SNAP = f"'监控说明'!$A${44 + N_EVT + 19}:$G${44 + N_EVT + 66}"  # 执行键..实执行(48行)
EX0 = 44 + N_EVT + 19                     # 执行快照数据起始行=263
PEND_TOTAL = sum((s["pend"][p] for s in STORES for p in PERIODS), D("0.00"))
GRAND_LOSS = sum((s[f"loss_{p}"] for s in STORES for p in PERIODS), D("0.00"))
GRAND_SALES = sum((s["sales"][p] for s in STORES for p in PERIODS), D("0.00"))
TOTAL_DECLINES = [s["total_decline"] for s in STORES]
TD_MEAN = sum(TOTAL_DECLINES) / len(TOTAL_DECLINES)
TD_STDEV = (sum((x - TD_MEAN) ** 2 for x in TOTAL_DECLINES) / (len(TOTAL_DECLINES) - 1)) ** 0.5

wb=openpyxl.Workbook(); ws=wb.active; ws.title="监控结论总览"
ws.cell(1,1,f"{ENTITY} · 门店防损措施效果监控报告").font=TF; ws.merge_cells("A1:C1")
params=[
 (3,"报告基准日",REPORT_DATE,"yyyy-mm-dd"),(4,"基线窗口天数",WINDOW_DAYS,INT),(5,"评估窗口天数",WINDOW_DAYS,INT),
 (6,"综合损耗率关注线",WATCH_RATE,PCT6),(7,"综合损耗率红线",RED_RATE,PCT6),(8,"综合损耗率严重线",SEVERE_RATE,PCT6),
 (9,"执行率预警下限",EXEC_WARN,PCT6),(10,"执行率达标线",EXEC_OK,PCT6),(11,"执行率未达标线",EXEC_BAD,PCT6),
 (12,"显著改善降幅界",SIG_DECLINE,PCT6),(13,"改善降幅界",GRADE_DECLINE,PCT6),(14,"恶化降幅界",WORSE_DECLINE,PCT6),
 (15,"效果达标降幅界",OK_DECLINE,PCT6),(16,"恶化源专项整改界",BAD_SRC_RED,INT),
]
for row,label,val,fmt in params:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,19,j,h,bold=True,fill=HDR)
S="'门店逐项判定'"; E="'措施执行核验'"; X="'期间损耗率复算'"
overview=[
 ["监控门店数",("=COUNTA('门店逐项判定'!A4:A15)",12),"12家门店全覆盖"],
 ["期间复算行数",("=COUNTA('期间损耗率复算'!A4:A27)",24),"12店×基线/评估两期"],
 ["计入损耗事件数",(f"=COUNTIFS({EVT_I},1)",COUNTED_EVENTS),"已核销+已报损"],
 ["待核实事件数",(f"=COUNTIFS({EVT_I},0)",PENDING_EVENTS),"不计入损耗额"],
 ["待核实金额合计",(f"=SUMIFS({EVT_G},{EVT_I},0)",float(PEND_TOTAL)),"单独列示"],
 ["效果显著",(f'=COUNTIF({S}!AM4:AM15,"效果显著")',CNT_CONCL["效果显著"]),"结论分档"],
 ["效果达标",(f'=COUNTIF({S}!AM4:AM15,"效果达标")',CNT_CONCL["效果达标"]),"结论分档"],
 ["巩固提升",(f'=COUNTIF({S}!AM4:AM15,"巩固提升")',CNT_CONCL["巩固提升"]),"结论分档"],
 ["预警调整",(f'=COUNTIF({S}!AM4:AM15,"预警调整")',CNT_CONCL["预警调整"]),"结论分档"],
 ["专项整改",(f'=COUNTIF({S}!AM4:AM15,"专项整改")',CNT_CONCL["专项整改"]),"结论分档"],
 ["结论合计",("=SUM(B25:B29)",12),"五类互斥合计"],
 ["红色预警",(f'=COUNTIF({S}!AL4:AL15,"红色预警")',CNT_WARN["红色预警"]),"预警分档"],
 ["黄色预警",(f'=COUNTIF({S}!AL4:AL15,"黄色预警")',CNT_WARN["黄色预警"]),"预警分档"],
 ["无预警",(f'=COUNTIF({S}!AL4:AL15,"无预警")',CNT_WARN["无预警"]),"预警分档"],
 ["恶化源合计",(f"=SUM({S}!AJ4:AJ15)",sum(s['bad_src'] for s in STORES)),"源级恶化计数"],
 ["执行非达标措施数",(f'=COUNTIF({E}!I4:I51,"待改进")+COUNTIF({E}!I4:I51,"未达标")',EXEC_GRADE_CNT["待改进"]+EXEC_GRADE_CNT["未达标"]),"待改进+未达标"],
 ["全部达标门店数",(f'=COUNTIF({S}!AN4:AN15,4)',sum(1 for s in STORES if s['exec_ok_count']==4)),"4项措施执行率均≥95%"],
 ["评估综合率最高",(f"=MAX({S}!I4:I15)",float(max(s['rate_评估期'] for s in STORES))),"PCT6"],
 ["评估综合率最低",(f"=MIN({S}!I4:I15)",float(min(s['rate_评估期'] for s in STORES))),"PCT6"],
]
for i,row in enumerate(overview,20):
    for j,v in enumerate(row,1):
        fmt = PCT6 if j==2 and i in (37,38) else (NUM2 if j==2 and i==24 else (INT if j==2 else None))
        put(ws,i,j,v,fmt=fmt)
autowidth(ws,[26,20,56]); wrap_all(ws,1)

# 期间损耗率复算
ws=wb.create_sheet("期间损耗率复算")
ph=["门店ID","店名","期间","期间起","期间止","上线日","销售额","收银短款损耗","价差漏检损耗","退货欺诈损耗","票据异常损耗","计入损耗合计","综合损耗率","待核实金额","待核实笔数"]
ws.cell(1,1,f"{ENTITY} · 期间损耗率复算（基线/评估两期×四源）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ph))
for j,h in enumerate(ph,1): put(ws,3,j,h,bold=True,fill=HDR)
EVT_AMT=f"{EVT_G}"; EVT_ST=f"{EVT_B}"; EVT_PD=f"{EVT_C}"; EVT_SR=f"{EVT_D}"; EVT_FL=f"{EVT_I}"
SRC_COL={"收银短款":"H","价差漏检":"I","退货欺诈":"J","票据异常":"K"}
for i,s in enumerate(STORES):
    for p_idx,p in enumerate(PERIODS):
        row=4+2*i+p_idx; key=f'{s["id"]}|{p}'
        vals=[s["id"],
          (f'=VLOOKUP("{key}",{PERIOD_SNAP},3,FALSE)',s["name"]),
          p,
          (f'=VLOOKUP("{key}",{PERIOD_SNAP},11,FALSE)',float(to_excel(s["base_start"] if p=="基线期" else s["eval_start"]))),
          (f'=VLOOKUP("{key}",{PERIOD_SNAP},12,FALSE)',float(to_excel(s["base_end"] if p=="基线期" else s["eval_end"]))),
          (f'=VLOOKUP("{key}",{PERIOD_SNAP},5,FALSE)',float(to_excel(s["go_live"]))),
          (f'=VLOOKUP("{key}",{PERIOD_SNAP},10,FALSE)',f2(s["sales"][p])),
         ]
        for src in SOURCES:
            col=SRC_COL[src]; k=SOURCES.index(src)
            vals.append((f'=SUMIFS({EVT_AMT},{EVT_ST},$A{row},{EVT_PD},$C{row},{EVT_SR},"{src}",{EVT_FL},1)',f2(s["amts"][p][k])))
        vals += [
          (f"=SUM(H{row}:K{row})",f2(s[f"loss_{p}"])),
          (f"=IF(G{row}=0,0,L{row}/G{row})",float(s[f"rate_{p}"])),
          (f"=SUMIFS({EVT_AMT},{EVT_ST},$A{row},{EVT_PD},$C{row},{EVT_FL},0)",f2(s["pend"][p])),
          (f"=COUNTIFS({EVT_ST},$A{row},{EVT_PD},$C{row},{EVT_FL},0)",1)]
        fmts={4:"yyyy-mm-dd",5:"yyyy-mm-dd",6:"yyyy-mm-dd",7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:NUM2,12:NUM2,13:PCT6,14:NUM2,15:INT}
        for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,28,1,"合计",bold=True)
SRC_TOT=[sum((s["amts"]["基线期"][k]+s["amts"]["评估期"][k] for s in STORES),D("0.00")) for k in range(4)]
totals_row={7:("=SUM(G4:G27)",float(GRAND_SALES),NUM2),
 8:("=SUM(H4:H27)",float(SRC_TOT[0]),NUM2),9:("=SUM(I4:I27)",float(SRC_TOT[1]),NUM2),
 10:("=SUM(J4:J27)",float(SRC_TOT[2]),NUM2),11:("=SUM(K4:K27)",float(SRC_TOT[3]),NUM2),
 12:("=SUM(L4:L27)",float(GRAND_LOSS),NUM2),13:("=IF(G28=0,0,L28/G28)",float(GRAND_LOSS/GRAND_SALES),PCT6),
 14:("=SUM(N4:N27)",float(PEND_TOTAL),NUM2),15:("=SUM(O4:O27)",PENDING_EVENTS,INT)}
for col,(f,ev,fmt) in totals_row.items(): put(ws,28,col,(f,ev),fmt=fmt,bold=True)
put(ws,30,1,"台账闭合校验",bold=True); ws.merge_cells("A30:F30")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,31,j,h,bold=True,fill=HDR)
vchecks=[
 ("期间复算行数","=COUNTA(A4:A27)",24,"=24",24,INT,"12店×基线/评估两期"),
 ("计入损耗事件数",f"=COUNTIFS({EVT_I},1)",COUNTED_EVENTS,f"={COUNTED_EVENTS}",COUNTED_EVENTS,INT,"已核销+已报损"),
 ("待核实事件数","=SUM(O4:O27)",PENDING_EVENTS,f"=COUNTIFS({EVT_I},0)",PENDING_EVENTS,INT,"期间列示=事件快照"),
 ("待核实金额","=N28",float(PEND_TOTAL),f"=SUMIFS({EVT_G},{EVT_I},0)",float(PEND_TOTAL),NUM2,"不计入损耗额"),
 ("计入损耗合计","=L28",float(GRAND_LOSS),f"=SUMIFS({EVT_G},{EVT_I},1)",float(GRAND_LOSS),NUM2,"事件快照=期间复算"),
 ("销售额合计","=G28",float(GRAND_SALES),"=SUM('监控说明'!$J$17:$J$40)",float(GRAND_SALES),NUM2,"期间快照=期间复算"),
]
for row,(name,lf,lv,rf,rv,fmt,note) in enumerate(vchecks,32):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=fmt); put(ws,row,3,(rf,rv),fmt=fmt)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,20,10,14,14,14,16,16,16,16,16,16,14,16,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# 门店逐项判定
ws=wb.create_sheet("门店逐项判定")
dh=["门店ID","店名","措施上线日","基线销售额","评估销售额","基线计入损耗","评估计入损耗","基线综合损耗率","评估综合损耗率","综合降幅","综合档位",
    "收银短款基线额","收银短款评估额","收银短款基线率","收银短款评估率","收银短款降幅","收银短款档位",
    "价差漏检基线额","价差漏检评估额","价差漏检基线率","价差漏检评估率","价差漏检降幅","价差漏检档位",
    "退货欺诈基线额","退货欺诈评估额","退货欺诈基线率","退货欺诈评估率","退货欺诈降幅","退货欺诈档位",
    "票据异常基线额","票据异常评估额","票据异常基线率","票据异常评估率","票据异常降幅","票据异常档位",
    "恶化源数","最低执行率","预警级别","最终结论","执行达标措施数","调整建议"]
ws.cell(1,1,f"{ENTITY} · 12家门店防损措施效果逐项判定").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(dh))
for j,h in enumerate(dh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=40
# 源块列位：(基线额,评估额,基线率,评估率,降幅,档位) 起始列号
SRC_START=[12,18,24,30]   # L,R,X,AD
SRC_AMT_COL=["H","I","J","K"]  # 期间损耗率复算中的源损耗列
GRADE_F = ("=IF({c}{r}>='监控结论总览'!$B$12,\"显著改善\",IF({c}{r}>='监控结论总览'!$B$13,\"改善\","
           "IF({c}{r}>'监控结论总览'!$B$14,\"基本持平\",\"恶化\")))")
for i,s in enumerate(STORES):
    row=4+i; br=4+2*i; er=5+2*i; ex1=4+4*i; ex2=7+4*i
    vals=[s["id"],
      (f"='期间损耗率复算'!B{br}",s["name"]),
      (f"='期间损耗率复算'!F{br}",float(to_excel(s["go_live"]))),
      (f"='期间损耗率复算'!G{br}",f2(s["sales"]["基线期"])),
      (f"='期间损耗率复算'!G{er}",f2(s["sales"]["评估期"])),
      (f"='期间损耗率复算'!L{br}",f2(s["loss_基线期"])),
      (f"='期间损耗率复算'!L{er}",f2(s["loss_评估期"])),
      (f"='期间损耗率复算'!M{br}",float(s["rate_基线期"])),
      (f"='期间损耗率复算'!M{er}",float(s["rate_评估期"])),
      (f"=IF(H{row}>0,(H{row}-I{row})/H{row},0)",s["total_decline"]),
      (GRADE_F.format(c="J",r=row),s["total_grade"])]
    for k in range(4):
        c0=SRC_START[k]
        c=[get_column_letter(c0+j) for j in range(6)]  # 基线额/评估额/基线率/评估率/降幅/档位
        sr=s["src_rate_基线期"][k]; er2=s["src_rate_评估期"][k]; sd=s["src_declines"][k]; sg=s["src_grades"][k]
        vals += [
          (f"='期间损耗率复算'!{SRC_AMT_COL[k]}{br}",f2(s["amts"]["基线期"][k])),
          (f"='期间损耗率复算'!{SRC_AMT_COL[k]}{er}",f2(s["amts"]["评估期"][k])),
          (f"=IF(D{row}=0,0,{c[0]}{row}/D{row})",float(sr)),
          (f"=IF(E{row}=0,0,{c[1]}{row}/E{row})",float(er2)),
          (f"=IF({c[2]}{row}>0,({c[2]}{row}-{c[3]}{row})/{c[2]}{row},0)",sd),
          (GRADE_F.format(c=c[4],r=row),sg)]
    vals += [
      (f'=COUNTIF(Q{row},"恶化")+COUNTIF(W{row},"恶化")+COUNTIF(AC{row},"恶化")+COUNTIF(AI{row},"恶化")',s["bad_src"]),
      (f"=MIN('措施执行核验'!H{ex1}:H{ex2})",float(s["min_exec"])),
      (f"=IF(OR(I{row}>'监控结论总览'!$B$7,AJ{row}>='监控结论总览'!$B$16),\"红色预警\",IF(OR(I{row}>'监控结论总览'!$B$6,AJ{row}=1,K{row}=\"恶化\",AK{row}<'监控结论总览'!$B$9),\"黄色预警\",\"无预警\"))",s["warning"]),
      (f"=IF(OR(I{row}>'监控结论总览'!$B$8,AJ{row}>='监控结论总览'!$B$16),\"专项整改\",IF(OR(I{row}>'监控结论总览'!$B$7,AJ{row}>=1,K{row}=\"恶化\",AK{row}<'监控结论总览'!$B$9),\"预警调整\",IF(AND(J{row}>='监控结论总览'!$B$15,AK{row}>='监控结论总览'!$B$10),IF(AND(J{row}>='监控结论总览'!$B$12,I{row}<='监控结论总览'!$B$6,AK{row}>='监控结论总览'!$B$10),\"效果显著\",\"效果达标\"),\"巩固提升\")))",s["conclusion"]),
      (f"=COUNTIF('措施执行核验'!I{ex1}:I{ex2},\"达标\")",s["exec_ok_count"]),
      s["suggestion"]]
    fmts={3:"yyyy-mm-dd",4:NUM2,5:NUM2,6:NUM2,7:NUM2,8:PCT6,9:PCT6,10:PCT6,36:INT,37:PCT6,40:INT}
    for j,v in enumerate(vals,1):
        col=j
        fmt=fmts.get(col)
        # 源块内列格式：额 NUM2、率 PCT6、降幅 PCT6
        if 12<=col<=35:
            off=(col-12)%6
            fmt = NUM2 if off in (0,1) else (PCT6 if off in (2,3,4) else None)
        put(ws,row,col,v,fmt=fmt)
put(ws,17,1,"校验汇总",bold=True); ws.merge_cells("A17:F17")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,18,j,h,bold=True,fill=HDR)
dchecks=[
 ("恶化源数合计","=SUM(AJ4:AJ15)",sum(s['bad_src'] for s in STORES),"=3",sum(s['bad_src'] for s in STORES),INT,"源级恶化计数"),
 ("红色预警数",'=COUNTIF(AL4:AL15,"红色预警")',CNT_WARN["红色预警"],'=3',CNT_WARN["红色预警"],INT,"预警分档"),
 ("专项整改数",'=COUNTIF(AM4:AM15,"专项整改")',CNT_CONCL["专项整改"],'=2',CNT_CONCL["专项整改"],INT,"结论分档"),
 ("最低执行率",'=MIN(AK4:AK15)',float(min(s['min_exec'] for s in STORES)),'=MIN(AK4:AK15)',float(min(s['min_exec'] for s in STORES)),PCT6,"全店最低"),
 ("综合降幅均值","=AVERAGE(J4:J15)",TD_MEAN,"=AVERAGE(J4:J15)",TD_MEAN,PCT6,"12店均值"),
 ("综合降幅样本标准差","=_xlfn.STDEV.S(J4:J15)",TD_STDEV,"=_xlfn.STDEV.S(J4:J15)",TD_STDEV,PCT6,"样本标准差"),
]
for row,(name,lf,lv,rf,rv,fmt,note) in enumerate(dchecks,19):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=fmt); put(ws,row,3,(rf,rv),fmt=fmt)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},6)",0),fmt=INTG); put(ws,row,5,(f'=IF(ABS(D{row})<0.000001,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,20,14,14,14,14,12,14,14,12,12,13,13,12,12,12,12,13,13,13,13,13,13,12,13,13,12,12,12,13,13,12,12,12,13,12,12,14,14,52]); wrap_all(ws,1); ws.freeze_panes="A4"

# 措施执行核验（48行=12店×4措施，行序与逐项判定 ex1/ex2 一致）
ws=wb.create_sheet("措施执行核验")
eh=["门店ID","店名","措施代码","措施名称","对应损耗源","应执行次数","实执行次数","执行率","执行档位"]
ws.cell(1,1,f"{ENTITY} · 措施执行监控核验（评估期90天口径）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(eh))
for j,h in enumerate(eh,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,s in enumerate(STORES):
    for j,e in enumerate(s["exec"]):
        row=4+4*i+j; key=f'{s["id"]}|{e["code"]}'
        vals=[s["id"],
          (f"=VLOOKUP(A{row},'门店逐项判定'!$A$4:$B$15,2,FALSE)",s["name"]),
          e["code"],e["name"],e["src"],
          (f'=VLOOKUP("{key}",{EX_SNAP},6,FALSE)',int(e["should"])),
          (f'=VLOOKUP("{key}",{EX_SNAP},7,FALSE)',int(e["actual"])),
          (f"=IF(F{row}=0,0,G{row}/F{row})",float(e["rate"])),
          (f"=IF(H{row}>='监控结论总览'!$B$10,\"达标\",IF(H{row}>='监控结论总览'!$B$11,\"待改进\",\"未达标\"))",e["grade"])]
        for jj,v in enumerate(vals,1): put(ws,row,jj,v,fmt=INT if jj in (6,7) else PCT6 if jj==8 else None)
put(ws,54,1,"执行档位汇总",bold=True); ws.merge_cells("A54:E54")
for j,h in enumerate(["档位","条数","占比","说明",""],1): put(ws,55,j,h,bold=True,fill=HDR)
for k,(g,c) in enumerate([("达标",EXEC_GRADE_CNT["达标"]),("待改进",EXEC_GRADE_CNT["待改进"]),("未达标",EXEC_GRADE_CNT["未达标"])],56):
    put(ws,k,1,g); put(ws,k,2,(f'=COUNTIF(I4:I51,"{g}")',c),fmt=INT)
    put(ws,k,3,(f"=B{k}/48",c/48),fmt=PCT6); put(ws,k,4,"执行率≥95%达标；≥80%待改进；<80%未达标")
put(ws,60,1,"最低执行率",bold=True)
put(ws,60,2,("=MIN(H4:H51)",float(min(e["rate"] for s in STORES for e in s["exec"]))),fmt=PCT6)
autowidth(ws,[12,20,12,32,14,14,14,12,12,60]); wrap_all(ws,1); ws.freeze_panes="A4"

# 监控说明（公式底稿快照：期间24行/事件216行/执行48行）
ws=wb.create_sheet("监控说明")
ws.cell(1,1,f"{ENTITY} · 监控计算底稿快照").font=TF; ws.merge_cells("A1:L1")
ws.cell(3,1,"本表为复算公式唯一数据源：期间快照（行17-40，12店×2期）、损耗事件快照（行44-259，216条）、"
              "措施执行快照（行279-326，48条）。快照取自门店台账/事件台账/执行台账，口径见附件01。").font=NF
ws.merge_cells("A3:L3"); ws.row_dimensions[3].height=30
ph2=["期间键","门店ID","店名","期间","上线日","基线期起","基线期止","评估期起","评估期止","销售额","期间起","期间止"]
for j,h in enumerate(ph2,1): put(ws,16,j,h,bold=True,fill=HDR)
ws.row_dimensions[16].height=30
r=17
for s in STORES:
    for p in PERIODS:
        ps,pe=(s["base_start"],s["base_end"]) if p=="基线期" else (s["eval_start"],s["eval_end"])
        row=[f'{s["id"]}|{p}',s["id"],s["name"],p,s["go_live"],s["base_start"],s["base_end"],
             s["eval_start"],s["eval_end"],f2(s["sales"][p]),ps,pe]
        fmts={5:"yyyy-mm-dd",6:"yyyy-mm-dd",7:"yyyy-mm-dd",8:"yyyy-mm-dd",9:"yyyy-mm-dd",10:NUM2,11:"yyyy-mm-dd",12:"yyyy-mm-dd"}
        for j,v in enumerate(row,1): put(ws,r,j,v,fmt=fmts.get(j))
        r+=1
ws.cell(42,1,"损耗事件快照（计入标记=1计入损耗额；=0待核实不计入）").font=HF
for j,h in enumerate(["事件ID","门店ID","期间","损耗源","损耗类型","发生日期","金额","处理状态","计入标记"],1): put(ws,43,j,h,bold=True,fill=HDR)
ws.row_dimensions[43].height=30
for i,e in enumerate(EVENTS):
    row=44+i
    vals=[e["id"],e["store"],e["period"],e["src"],e["sub"],e["day"],f2(e["amount"]),e["status"],e["flag"]]
    fmts={6:"yyyy-mm-dd",7:NUM2,9:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(261,1,"措施执行快照（评估期90天应执行/实执行次数）").font=HF
for k,n in enumerate(["口径：执行率=实执行/应执行；执行档位≥95%达标、≥80%待改进、<80%未达标；"
                      "执行率<90%触发黄色预警。","损耗源口径：收银短款/价差漏检/退货欺诈/票据异常四类；"
                      "已核销、已报损计入损耗额，待核实不计入。","期间口径：基线期=上线日前90天，评估期=上线日起90天，首尾日计入；"
                      "综合损耗率=计入损耗合计/销售额。","分档口径：降幅≥30%显著改善、≥10%改善、>-10%基本持平、≤-10%恶化；"
                      "恶化源数≥2触发专项整改，=1触发黄色预警。"],262):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=7)
for j,h in enumerate(["执行键","门店ID","措施代码","措施名称","对应损耗源","应执行次数","实执行次数"],1): put(ws,278,j,h,bold=True,fill=HDR)
ws.row_dimensions[278].height=30
r=279
for s in STORES:
    for e in s["exec"]:
        row=[f'{s["id"]}|{e["code"]}',s["id"],e["code"],e["name"],e["src"],int(e["should"]),int(e["actual"])]
        for j,v in enumerate(row,1): put(ws,r,j,v,fmt=INT if j in (6,7) else None)
        r+=1
autowidth(ws,[16,12,20,10,14,14,14,14,14,16,14,14]); wrap_all(ws,1); ws.freeze_panes="A16"

# 调整建议清单
ws=wb.create_sheet("调整建议清单")
sh=["门店ID","店名","预警级别","最终结论","恶化源数","最低执行率","调整建议","责任岗位","时限"]
ws.cell(1,1,f"{ENTITY} · 门店防损措施调整建议清单").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(sh))
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,s in enumerate(STORES):
    row=4+i; sr=4+i
    vals=[(f"='门店逐项判定'!A{sr}",s["id"]),(f"='门店逐项判定'!B{sr}",s["name"]),
          (f"='门店逐项判定'!AL{sr}",s["warning"]),(f"='门店逐项判定'!AM{sr}",s["conclusion"]),
          (f"='门店逐项判定'!AJ{sr}",s["bad_src"]),(f"='门店逐项判定'!AK{sr}",float(s["min_exec"])),
          (f"='门店逐项判定'!AO{sr}",s["suggestion"]),s["owner"],s["deadline"]]
    for jj,v in enumerate(vals,1): put(ws,row,jj,v,fmt=INT if jj==5 else PCT6 if jj==6 else None)
autowidth(ws,[12,20,12,12,10,12,72,22,20]); wrap_all(ws,1); ws.freeze_panes="A4"

# 统计与核验说明
ws=wb.create_sheet("统计与核验")
ws.cell(1,1,f"{ENTITY} · 统计闭合与核验说明").font=TF; ws.merge_cells("A1:D1")
for j,h in enumerate(["核验项","公式结果","期望值","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
SN="'监控说明'"
stats_rows=[
 ("门店覆盖数",("=COUNTA('门店逐项判定'!A4:A15)",12),"12家门店全覆盖"),
 ("期间复算行数",("=COUNTA('期间损耗率复算'!A4:A27)",24),"12店×基线/评估两期"),
 ("期间快照行数",(f"=COUNTA({SN}!A17:A40)",24),"监控说明期间快照"),
 ("损耗事件总数",(f"=COUNTA({SN}!A44:A259)",len(EVENTS)),"基线+评估两期合计"),
 ("计入损耗事件数",(f"=COUNTIFS({SN}!I44:I259,1)",COUNTED_EVENTS),"已核销+已报损"),
 ("待核实事件数",(f"=COUNTIFS({SN}!I44:I259,0)",PENDING_EVENTS),"不计入损耗额"),
 ("待核实金额合计",(f"=SUMIFS({SN}!G44:G259,{SN}!I44:I259,0)",float(PEND_TOTAL)),"单独列示"),
 ("执行快照行数",(f"=COUNTA({SN}!A279:A326)",48),"12店×4措施"),
 ("执行核验行数",("=COUNTA('措施执行核验'!A4:A51)",48),"执行率+档位48条"),
 ("源级分档格数",("=COUNTA('门店逐项判定'!Q4:Q15)+COUNTA('门店逐项判定'!W4:W15)+COUNTA('门店逐项判定'!AC4:AC15)+COUNTA('门店逐项判定'!AI4:AI15)",48),"12店×4源"),
 ("结论分布合计",("=SUM('监控结论总览'!B25:B29)",12),"五类结论互斥"),
 ("预警分布合计",("=SUM('监控结论总览'!B31:B33)",12),"红/黄/无互斥"),
 ("事件计入额勾稽",(f"=ROUND(SUMIFS({SN}!G44:G259,{SN}!I44:I259,1)-'期间损耗率复算'!L28,2)",0.0),"事件计入金额合计=期间计入损耗合计，差=0"),
]
for i,(name,(fml,exp),note) in enumerate(stats_rows,4):
    put(ws,i,1,name); put(ws,i,2,(fml,exp)); put(ws,i,3,exp); put(ws,i,4,note)
notes=["勾稽要求：事件级金额加总=期间源损耗额；分项合计=合计；所有差异必须为0。",
 "待核实记录不计入损耗额，仅单独列示金额与笔数；其核实结论纳入下轮监控。",
 "评估窗口按各店措施上线日对齐：基线期=上线日前90天，评估期=上线日起90天，首尾日计入。",
 "本报告基准日2026-11-30，全部12家门店评估窗口已关闭；下轮监控周期30天。"]
for k,n in enumerate(notes,20):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=4)
autowidth(ws,[22,16,14,60]); wrap_all(ws,1); ws.freeze_panes="A4"

err=validate_formula_semantics(wb)
print("formula_semantics_max_error=",err)
out=os.path.join(DEL,"门店防损措施效果监控报告.xlsx")
save_cached(wb,out)
print("saved",out)

# ---------- stats.json ----------
stats={
 "tid":TID,"entity":ENTITY,"company":COMPANY,"report_date":REPORT_DATE.isoformat(),
 "stores":len(STORES),"events":len(EVENTS),"counted_events":COUNTED_EVENTS,"pending_events":PENDING_EVENTS,
 "pending_amount":float(PEND_TOTAL),"grand_loss":float(GRAND_LOSS),"grand_sales":float(GRAND_SALES),
 "grand_rate":float(GRAND_LOSS/GRAND_SALES),
 "conclusions":{k:CNT_CONCL[k] for k in ["效果显著","效果达标","巩固提升","预警调整","专项整改"]},
 "warnings":{k:CNT_WARN[k] for k in ["红色预警","黄色预警","无预警"]},
 "bad_src_total":sum(s["bad_src"] for s in STORES),
 "exec_grades":{k:EXEC_GRADE_CNT[k] for k in ["达标","待改进","未达标"]},
 "src_grades":{"显著改善":sum(s["src_grades"].count("显著改善") for s in STORES),
               "改善":sum(s["src_grades"].count("改善") for s in STORES),
               "基本持平":sum(s["src_grades"].count("基本持平") for s in STORES),
               "恶化":sum(s["src_grades"].count("恶化") for s in STORES)},
 "decline_mean":float(TD_MEAN),"decline_stdev":float(TD_STDEV),
 "per_store":[{"id":s["id"],"name":s["name"],"go_live":s["go_live"].isoformat(),
   "sales_base":float(s["sales"]["基线期"]),"sales_eval":float(s["sales"]["评估期"]),
   "rate_base":float(s["rate_基线期"]),"rate_eval":float(s["rate_评估期"]),
   "decline":float(s["total_decline"]),"grade":s["total_grade"],"bad_src":s["bad_src"],
   "min_exec":float(s["min_exec"]),"exec_ok":s["exec_ok_count"],
   "warning":s["warning"],"conclusion":s["conclusion"],
   "src_grades":s["src_grades"],"src_declines":[float(x) for x in s["src_declines"]],
   "exec":[{"code":e["code"],"name":e["name"],"should":int(e["should"]),"actual":int(e["actual"]),
            "rate":float(e["rate"]),"grade":e["grade"]} for e in s["exec"]],
   "suggestion":s["suggestion"],"owner":s["owner"],"deadline":s["deadline"]} for s in STORES],
 "thresholds":{"watch":WATCH_RATE,"red":RED_RATE,"severe":SEVERE_RATE,
   "exec_warn":EXEC_WARN,"exec_ok":EXEC_OK,"exec_bad":EXEC_BAD,
   "sig":SIG_DECLINE,"grade":GRADE_DECLINE,"worse":WORSE_DECLINE,"ok":OK_DECLINE,
   "bad_src_red":BAD_SRC_RED,"strong_cap":STRONG_EVAL_CAP},
 "attachments":["附件01_防损监控任务书与口径规则.xlsx","附件02_门店与措施上线台账.xlsx",
   "附件03_损耗事件台账.xlsx","附件04_措施执行台账.xlsx","附件05_预警阈值与调整规则矩阵.xlsx"],
 "deliverable":"门店防损措施效果监控报告.xlsx",
 "formula_semantics_max_error":err,
}
with open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8") as fo:
    json.dump(stats,fo,ensure_ascii=False,indent=1)
print("stats.json written")
