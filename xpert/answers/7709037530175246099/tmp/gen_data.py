#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037530175246099 仓储防损措施效果监控：评估窗口+期间损耗率+预警阈值+源级分档+执行监控+调整建议。"""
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

TID = "7709037530175246099"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
WAREHOUSE = "棉朵华东仓储中心"
GO_LIVE = date(2026, 8, 1)
BASE_START, BASE_END = date(2026, 5, 1), date(2026, 7, 31)
MON_START, MON_END = date(2026, 8, 1), date(2026, 10, 31)
REPORT_DATE = date(2026, 11, 15)
MONTHS = ["2026-05", "2026-06", "2026-07", "2026-08", "2026-09", "2026-10"]
BASE_MONTHS, MON_MONTHS = MONTHS[:3], MONTHS[3:]
SOURCES = ["破损损耗", "丢失损耗", "盘亏损耗", "临期报损", "样品流出"]
SRC_NOTE = {
    "破损损耗": "仓内搬运、上架、拆托与仓储作业造成的实物破损报损",
    "丢失损耗": "收货、出库与库区管理环节实物不明流失核销",
    "盘亏损耗": "月度/滚动盘点账实差异复核后形成的盘亏调整",
    "临期报损": "超过保质期或超临期批次按规定报损清理",
    "样品流出": "样品、赠品与市场物料经领用审批后的非销售流出",
}
# 月度销货成本（元）：期间损耗率分母口径
COST = {"2026-05": 2300000.00, "2026-06": 2450000.00, "2026-07": 2380000.00,
        "2026-08": 2520000.00, "2026-09": 2610000.00, "2026-10": 2560000.00}
INV = [8420000.00, 8680000.00, 8550000.00, 8920000.00, 9180000.00, 9050000.00]  # 月末库存金额（元），仅规模参照
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"
ABS_Y, ABS_R = D("0.0045"), D("0.006")          # 期间/月度绝对预警线（损耗率）
DET_Y, DET_R = D("1.10"), D("1.30")             # 监控期较基准期恶化倍数线
SRC_Y, SRC_R = D("1.15"), D("1.35")             # 源级监控/基准倍数线
G_HI, G_MID, G_LO = D("0.5"), D("0.3"), D("0.1")  # 分档线：显著/有效/一般
G_NEG = D("-0.1")                                # 无效下界，低于即恶化
EXEC_OK, EXEC_WATCH = D("0.95"), D("0.85")       # 执行率合规/关注分界
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d_ in (ATT, DEL):
    os.makedirs(d_, exist_ok=True)

# 损耗事件台账：rid, 发生日期, 损耗源, 金额(元), 单据类型, 备注 —— 共52条
LOSS = [
 ("L-001","2026-05-08","破损损耗",2300.00,"报损单","托盘倾倒致纸尿裤整托破损"),
 ("L-002","2026-05-09","临期报损",1000.00,"报损单","伴手礼装临期报损"),
 ("L-003","2026-05-11","丢失损耗",1600.00,"报损单","收货扫码短少待核实后核销"),
 ("L-004","2026-05-14","盘亏损耗",2000.00,"盘点调整单","5月周盘奶粉类短少"),
 ("L-005","2026-05-16","样品流出",800.00,"领用单","门店拓新样品领用"),
 ("L-006","2026-05-21","破损损耗",1900.00,"报损单","上架作业碰撞致奶粉罐变形"),
 ("L-007","2026-05-24","临期报损",900.00,"报损单","试用装临期清理"),
 ("L-008","2026-05-27","丢失损耗",1200.00,"报损单","夜间巡查发现库区短少"),
 ("L-009","2026-05-29","盘亏损耗",1500.00,"盘点调整单","纸尿裤规格盘点差异"),
 ("L-010","2026-06-03","破损损耗",1800.00,"报损单","叉车作业刮碰货架层板"),
 ("L-011","2026-06-06","临期报损",1100.00,"报损单","有机奶粉临期批次报损"),
 ("L-012","2026-06-08","丢失损耗",1800.00,"报损单","出库复核发现发货短少"),
 ("L-013","2026-06-11","盘亏损耗",2200.00,"盘点调整单","6月月盘辅食类差异"),
 ("L-014","2026-06-13","样品流出",950.00,"领用单","达人合作样品领用"),
 ("L-015","2026-06-17","破损损耗",1500.00,"报损单","拆托作业外包装破损"),
 ("L-016","2026-06-20","临期报损",1000.00,"报损单","零食礼盒临期报损"),
 ("L-017","2026-06-22","丢失损耗",1400.00,"报损单","退货入库数量不符"),
 ("L-018","2026-06-25","盘亏损耗",1600.00,"盘点调整单","洗护类库位盘点差异"),
 ("L-019","2026-06-28","破损损耗",1300.00,"报损单","梅雨季仓顶渗漏泡损纸品"),
 ("L-020","2026-07-06","丢失损耗",1700.00,"报损单","月初盘点账实差异核销"),
 ("L-021","2026-07-08","临期报损",1300.00,"报损单","纸尿裤临期批次报损"),
 ("L-022","2026-07-09","破损损耗",2400.00,"报损单","高位货架倒塌批量破损"),
 ("L-023","2026-07-13","盘亏损耗",2500.00,"盘点调整单","7月上半月滚动盘差异"),
 ("L-024","2026-07-15","样品流出",700.00,"领用单","内部福利与样品发放"),
 ("L-025","2026-07-20","丢失损耗",1200.00,"报损单","临时库位移库未登记"),
 ("L-026","2026-07-22","临期报损",1100.00,"报损单","湿巾临期清理"),
 ("L-027","2026-07-25","破损损耗",1700.00,"报损单","分拣线传送磕碰瓶罐"),
 ("L-028","2026-07-28","盘亏损耗",1700.00,"盘点调整单","月末盘点差异复核后核销"),
 ("L-029","2026-08-10","临期报损",1300.00,"报损单","8月临期预警清单批次报损"),
 ("L-030","2026-08-12","破损损耗",1200.00,"报损单","个别外包装瑕疵破损"),
 ("L-031","2026-08-15","丢失损耗",1800.00,"报损单","双点扫码核对拦截异常批次"),
 ("L-032","2026-08-18","盘亏损耗",1800.00,"盘点调整单","8月滚动盘差异48小时复核"),
 ("L-033","2026-08-19","样品流出",850.00,"领用单","样品领用审批登记"),
 ("L-034","2026-08-26","破损损耗",1000.00,"报损单","退货翻新二次破损"),
 ("L-035","2026-08-27","临期报损",1100.00,"报损单","辅食临期批次报损"),
 ("L-036","2026-08-31","盘亏损耗",1200.00,"盘点调整单","月末盘点差异归因"),
 ("L-037","2026-09-06","破损损耗",1100.00,"报损单","叉车通道标识缺失剐蹭"),
 ("L-038","2026-09-09","临期报损",1500.00,"报损单","9月临期批次集中报损"),
 ("L-039","2026-09-10","丢失损耗",1600.00,"报损单","门禁记录比对定位短少时段"),
 ("L-040","2026-09-15","盘亏损耗",2000.00,"盘点调整单","9月上半月盘点差异"),
 ("L-041","2026-09-16","样品流出",850.00,"领用单","门店活动样品领用"),
 ("L-042","2026-09-19","破损损耗",800.00,"报损单","拆箱验收破损登记"),
 ("L-043","2026-09-24","临期报损",1200.00,"报损单","调拨滞后批次转报损"),
 ("L-044","2026-09-29","盘亏损耗",1400.00,"盘点调整单","月末盘点差异复核"),
 ("L-045","2026-10-09","破损损耗",1200.00,"报损单","雨天棚区淋湿纸尿裤外箱"),
 ("L-046","2026-10-12","临期报损",1600.00,"报损单","10月临期批次报损增加"),
 ("L-047","2026-10-14","丢失损耗",2000.00,"报损单","月度盘点差异核销"),
 ("L-048","2026-10-16","盘亏损耗",2300.00,"盘点调整单","10月上半月盘点差异"),
 ("L-049","2026-10-20","样品流出",800.00,"领用单","季度样品集中领用"),
 ("L-050","2026-10-23","破损损耗",800.00,"报损单","月末盘点前移位磕碰"),
 ("L-051","2026-10-27","临期报损",1400.00,"报损单","月末临期清理报损"),
 ("L-052","2026-10-30","盘亏损耗",1500.00,"盘点调整单","月末盘点差异归因核销"),
]
# 防损措施台账：措施ID, 名称, 目标损耗源, 上线日期, 责任岗位, 状态
MEASURES = [
 ("M-01","托盘打包加盖缠膜与出库复检规范","破损损耗","2026-08-01","仓储运营经理","持续执行"),
 ("M-02","收货双点扫码核对与差异即报","丢失损耗","2026-08-01","仓储运营经理","持续执行"),
 ("M-03","破损品隔离区每日巡查与当日报损督办","破损损耗","2026-08-05","防损专员","持续执行"),
 ("M-04","盘点差异48小时复核与归因","盘亏损耗","2026-08-01","供应链分析师","持续执行"),
 ("M-05","临期批次预警与就近调拨","临期报损","2026-08-15","供应链分析师","持续执行"),
 ("M-06","样品领用审批与领用登记","样品流出","2026-08-01","防损专员","持续执行"),
]
# 措施执行记录：措施ID, 月份, 应执行次数, 实际执行次数, 异常逾期次数 —— 监控期3个月×6项=18条
EXEC = [
 ("M-01","2026-08",10,10,0),("M-01","2026-09",9,9,0),("M-01","2026-10",10,9,1),
 ("M-02","2026-08",15,15,0),("M-02","2026-09",14,14,0),("M-02","2026-10",15,14,1),
 ("M-03","2026-08",21,19,1),("M-03","2026-09",22,19,2),("M-03","2026-10",22,19,3),
 ("M-04","2026-08",8,8,0),("M-04","2026-09",7,7,0),("M-04","2026-10",8,8,0),
 ("M-05","2026-08",5,4,1),("M-05","2026-09",4,3,1),("M-05","2026-10",5,3,2),
 ("M-06","2026-08",12,11,0),("M-06","2026-09",11,10,1),("M-06","2026-10",12,10,1),
]

# ---------- 核算 ----------
assert len(LOSS) == 52 and len(EXEC) == 18 and len(MEASURES) == 6
assert all(r[2] in SOURCES and r[3] > 0 for r in LOSS)
assert all(e[0] in {m[0] for m in MEASURES} and e[1] in MON_MONTHS for e in EXEC)
MLOSS = {m: {s: D(0) for s in SOURCES} for m in MONTHS}
for rid, dstr, src, amt, doc, note in LOSS:
    m = dstr[:7]
    assert m in MONTHS and dt(dstr) >= BASE_START and dt(dstr) <= MON_END
    MLOSS[m][src] += D(amt)
MONTH_TOTAL = {m: sum(MLOSS[m].values()) for m in MONTHS}
COST_D = {m: D(COST[m]) for m in MONTHS}
assert sum(MONTH_TOTAL.values()) == D("74450")
assert sum(COST_D[m] for m in BASE_MONTHS) == D("7130000")
assert sum(COST_D[m] for m in MON_MONTHS) == D("7690000")
BASE_LOSS = sum(MONTH_TOTAL[m] for m in BASE_MONTHS)
MON_LOSS = sum(MONTH_TOTAL[m] for m in MON_MONTHS)
BASE_COST, MON_COST = D("7130000"), D("7690000")
BASE_RATE = BASE_LOSS / BASE_COST
MON_RATE = MON_LOSS / MON_COST
IMPROVE = (BASE_RATE - MON_RATE) / BASE_RATE
MONTH_RATE = {m: MONTH_TOTAL[m] / COST_D[m] for m in MONTHS}
SRC_BASE_AMT = {s: sum(MLOSS[m][s] for m in BASE_MONTHS) for s in SOURCES}
SRC_MON_AMT = {s: sum(MLOSS[m][s] for m in MON_MONTHS) for s in SOURCES}
SRC_BASE_RATE = {s: SRC_BASE_AMT[s] / BASE_COST for s in SOURCES}
SRC_MON_RATE = {s: SRC_MON_AMT[s] / MON_COST for s in SOURCES}
SRC_RATIO = {s: SRC_MON_RATE[s] / SRC_BASE_RATE[s] for s in SOURCES}
SRC_IMPROVE = {s: (SRC_BASE_RATE[s] - SRC_MON_RATE[s]) / SRC_BASE_RATE[s] for s in SOURCES}

def abs_warn(rate):
    if rate > ABS_R: return "红色预警"
    if rate > ABS_Y: return "黄色预警"
    return "正常"

def det_warn(mon_rate):
    if mon_rate > BASE_RATE * DET_R: return "红色预警"
    if mon_rate > BASE_RATE * DET_Y: return "黄色预警"
    return "正常"

def src_warn(s):
    r = SRC_RATIO[s]
    if r > SRC_R: return "红色预警"
    if r > SRC_Y: return "黄色预警"
    return "正常"

def grade(x):
    if x >= G_HI: return "显著有效"
    if x >= G_MID: return "有效"
    if x >= G_LO: return "一般有效"
    if x > G_NEG: return "无效"
    return "恶化"

GRADE = {s: grade(SRC_IMPROVE[s]) for s in SOURCES}
MONTH_WARN = {m: abs_warn(MONTH_RATE[m]) for m in MONTHS}
SRC_WARN = {s: src_warn(s) for s in SOURCES}
EXEC_AGG = {}
for mid, m, plan, act, abn in EXEC:
    a = EXEC_AGG.setdefault(mid, {"plan": 0, "act": 0, "abn": 0})
    a["plan"] += plan; a["act"] += act; a["abn"] += abn
EXEC_RATE = {mid: D(v["act"]) / D(v["plan"]) for mid, v in EXEC_AGG.items()}
def exec_band(rate):
    if rate >= EXEC_OK: return "合规"
    if rate >= EXEC_WATCH: return "关注"
    return "不达标"
EXEC_BAND = {mid: exec_band(r) for mid, r in EXEC_RATE.items()}
# 源级综合执行率 = 该源关联措施的实际执行合计/应执行合计（加权）
SRC_MEASURES = {s: [m[0] for m in MEASURES if m[2] == s] for s in SOURCES}
SRC_EXEC_RATE = {}
for s in SOURCES:
    ids = SRC_MEASURES[s]
    SRC_EXEC_RATE[s] = D(sum(EXEC_AGG[i]["act"] for i in ids)) / D(sum(EXEC_AGG[i]["plan"] for i in ids))

GRADE_DIST = Counter(GRADE.values())
WARN_MONTH_MON = {m: MONTH_WARN[m] for m in MON_MONTHS}
assert GRADE == {"破损损耗":"显著有效","丢失损耗":"有效","盘亏损耗":"一般有效","临期报损":"恶化","样品流出":"无效"}
assert GRADE_DIST == Counter({"显著有效":1,"有效":1,"一般有效":1,"无效":1,"恶化":1})
assert MONTH_WARN == {"2026-05":"黄色预警","2026-06":"黄色预警","2026-07":"红色预警",
                      "2026-08":"正常","2026-09":"正常","2026-10":"黄色预警"}
assert SRC_WARN == {"破损损耗":"正常","丢失损耗":"正常","盘亏损耗":"正常","临期报损":"黄色预警","样品流出":"正常"}
assert EXEC_BAND == {"M-01":"合规","M-02":"合规","M-03":"关注","M-04":"合规","M-05":"不达标","M-06":"关注"}
assert SRC_BASE_AMT == {"破损损耗":D("12900"),"丢失损耗":D("8900"),"盘亏损耗":D("11500"),"临期报损":D("6400"),"样品流出":D("2450")}
assert SRC_MON_AMT == {"破损损耗":D("6100"),"丢失损耗":D("5400"),"盘亏损耗":D("10200"),"临期报损":D("8100"),"样品流出":D("2500")}
assert BASE_LOSS == D("42150") and MON_LOSS == D("32300")
# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT = '0.00', '0.000000%', '#,##0'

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

def sheet_table(wb,name,title,headers,rows,widths=None,fmts=None,notes=None):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1,1,title).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
    ws.row_dimensions[3].height = 32
    for i,row in enumerate(rows,4):
        for j,v in enumerate(row,1): put(ws,i,j,v,fmt=(fmts or {}).get(j))
    if widths: autowidth(ws,widths)
    if notes:
        for k,n in enumerate(notes,5+len(rows)):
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
        got=eval_excel_formula(formula,wb,cache,current_sheet=sheet)
        expected=EXPECT[(sheet,coord)]
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error
# ---------- attachments ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"监控任务书",f"{ENTITY} · 仓储防损措施效果监控任务书",["项目","内容"],[
 ["监控主体",f"{WAREHOUSE}（{COMPANY}，品牌{ENTITY}）"],
 ["监控对象","仓储中心防损措施上线后效果：评估窗口、期间损耗率、预警阈值、源级分档、措施执行、调整建议"],
 ["防损措施上线日","2026-08-01"],
 ["基准期","2026-05-01至2026-07-31（措施上线前3个自然月）"],
 ["监控期","2026-08-01至2026-10-31（措施上线后3个自然月，与基准期等长）"],
 ["报告编制日","2026-11-15"],
 ["损耗率分母","期间销货成本（不含税，取自附件02月度成本台账）"],
 ["输出","仓储防损措施效果监控报告.xlsx"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"],
],[26,116])
sheet_table(wb,"评估窗口与口径",f"{ENTITY} · 评估窗口与损耗口径",["口径项","定义","执行说明"],[
 ["评估窗口","基准期2026-05-01~2026-07-31；监控期2026-08-01~2026-10-31","两期间各3个自然月、首尾相接，保证可比"],
 ["期间损耗率","期间损耗金额合计÷期间销货成本合计","期间汇总=期间损耗合计÷期间成本合计；月度损耗率=当月损耗合计÷当月销货成本；不得用月度率平均代替期间率"],
 ["损耗源口径","破损损耗/丢失损耗/盘亏损耗/临期报损/样品流出五类互斥","每条损耗记录按单据类型与核销结论归入唯一损耗源"],
 ["金额口径","报损单、盘点调整单、领用单核定金额","金额单位人民币元，Decimal计算并ROUND_HALF_UP保留2位小数"],
 ["比率精度","损耗率、改善幅度、执行率统一保留6位小数","百分比按0.000000%格式展示"],
 ["期间归属","按损耗发生日期归入自然月","边界日以发生日期为准，不按核销日期归属"],
],[20,44,84])
sheet_table(wb,"预警阈值规则",f"{ENTITY} · 预警阈值判定规则",["判定层级","指标","阈值","预警等级"],[
 ["期间绝对线","期间损耗率（监控期）",">0.60%为红色预警；>0.45%且≤0.60%为黄色预警；≤0.45%为正常","期间级"],
 ["期间恶化线","监控期损耗率÷基准期损耗率",">1.30为红色预警；>1.10且≤1.30为黄色预警；≤1.10为正常","期间级"],
 ["月度绝对线","月度损耗率","同期间绝对线：>0.60%红、>0.45%黄、≤0.45%正常","月度级"],
 ["源级倍数线","监控期源损耗率÷基准期源损耗率",">1.35为红色预警；>1.15且≤1.35为黄色预警；≤1.15为正常","源级"],
 ["综合等级","取各适用层级最高值","红色预警>黄色预警>正常；基准期仅作参照，不参与恶化判定","综合"],
],[16,40,72,14])
sheet_table(wb,"效果分档规则",f"{ENTITY} · 源级效果分档规则",["分档","改善幅度区间","判定含义"],[
 ["显著有效","改善幅度≥50%","损耗率降幅过半，措施针对性强"],
 ["有效","30%≤改善幅度<50%","损耗率明显下降，措施基本生效"],
 ["一般有效","10%≤改善幅度<30%","损耗率小幅下降，需加强执行或优化措施"],
 ["无效","-10%<改善幅度<10%","损耗率基本持平，措施未产生可测效果"],
 ["恶化","改善幅度≤-10%","损耗率上升超10%，须专项排查"],
],[14,34,96],
 notes=["改善幅度=（基准期源损耗率-监控期源损耗率）÷基准期源损耗率，源损耗率=该源期间损耗金额÷期间销货成本。"])
sheet_table(wb,"执行监控规则",f"{ENTITY} · 措施执行监控规则",["监控项","口径","阈值"],[
 ["执行率","实际执行次数÷应执行次数","≥95%合规；≥85%且<95%关注；<85%不达标"],
 ["应执行次数","当月计划巡检/核对/审批/预警次数","以措施台账与执行记录台账为准"],
 ["实际执行次数","系统打卡与台账登记双确认次数","缺一不计"],
 ["异常逾期次数","未按计划完成或超时完成次数","单独计数，不抵扣执行率"],
 ["监控范围","6项措施×监控期3个月=18条执行记录","逐月判定并汇总综合执行率"],
],[18,84,40])
wb.save(os.path.join(ATT,"附件01_监控任务书与口径规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
INV=[8420000.00,8680000.00,8550000.00,8920000.00,9180000.00,9050000.00]
rows=[[m,COST[m],INV[i]] for i,m in enumerate(MONTHS)]
sheet_table(wb,"月度成本台账",f"{ENTITY} · 月度销货成本与库存规模台账",["月份","销货成本（元）","月末库存金额（元）"],rows,
 [12,20,20],{2:NUM2,3:NUM2},
 ["销货成本为不含税口径，取自财务月结；月末库存金额仅作规模参照，不参与损耗率计算。"])
sheet_table(wb,"口径说明",f"{ENTITY} · 成本台账口径",["项目","说明"],[
 ["销货成本","当月已售商品对应的采购成本不含税合计，是期间损耗率的唯一分母"],
 ["期间归属","自然月2026-05至2026-10，与损耗事件发生月份一一对应"],
 ["基准/监控划分","2026-05~07为基准期，2026-08~10为监控期，防损措施2026-08-01上线"],
 ["勾稽要求","期间成本合计=3个月成本之和；期间损耗率=期间损耗合计÷期间成本合计"],
],[16,108])
wb.save(os.path.join(ATT,"附件02_销售成本与库存规模台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
loss_rows=[[r[0],dt(r[1]),r[1][:7],r[2],float(D(r[3])),r[4],r[5]] for r in LOSS]
sheet_table(wb,"损耗事件明细",f"{ENTITY} · 损耗事件与报损台账（52条）",["记录编号","发生日期","所属月份","损耗源","损耗金额（元）","单据类型","备注"],
 loss_rows,[12,14,12,12,16,14,64],{2:"yyyy-mm-dd",5:NUM2},
 ["损耗金额为核定金额；单据类型含报损单、盘点调整单、领用单；每条记录归入唯一损耗源。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 损耗台账字段口径",["字段","说明"],[
 ["损耗源","破损损耗/丢失损耗/盘亏损耗/临期报损/样品流出五类互斥分类"],
 ["单据类型","报损单=破损/丢失/临期报损；盘点调整单=盘亏；领用单=样品流出"],
 ["所属月份","按发生日期归入自然月，与附件02成本月份对应"],
 ["金额","人民币元，2位小数；台账金额合计须与逐条记录闭合"],
 ["期间边界","2026-07-31及以前为基准期，2026-08-01及以后为监控期"],
],[14,104])
wb.save(os.path.join(ATT,"附件03_损耗事件与报损台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
meas_rows=[[m[0],m[1],m[2],dt(m[3]),m[4],m[5],SRC_NOTE[m[2]]] for m in MEASURES]
sheet_table(wb,"措施清单",f"{ENTITY} · 仓储中心防损措施台账（6项）",["措施ID","措施名称","目标损耗源","上线日期","责任岗位","状态","预期成效"],
 meas_rows,[10,34,12,14,14,10,44],{4:"yyyy-mm-dd"},
 ["措施均于2026年8月上线，状态持续执行；目标损耗源与附件03五分类一一对应或复用。"])
sheet_table(wb,"措施口径",f"{ENTITY} · 措施台账口径",["项目","说明"],[
 ["上线日期","措施正式执行并纳入考核的起始日；2026-08-01为集中上线日，M-03/M-05为补充上线"],
 ["目标损耗源","该措施主要抑制的损耗分类；一源可由多措施覆盖（破损损耗由M-01/M-03覆盖）"],
 ["责任岗位","措施日常执行与台账登记责任人"],
 ["状态","持续执行=正常在执行周期内；本期无停用或调整记录"],
],[14,104])
wb.save(os.path.join(ATT,"附件04_防损措施台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
name_of={m[0]:m[1] for m in MEASURES}
exec_rows=[[e[0],name_of[e[0]],e[1],e[2],e[3],e[4],"巡检/核对/审批/预警执行记录"] for e in EXEC]
sheet_table(wb,"执行记录",f"{ENTITY} · 防损措施执行记录台账（18条）",["措施ID","措施名称","月份","应执行次数","实际执行次数","异常逾期次数","备注"],
 exec_rows,[10,34,12,14,14,16,40],{4:INT,5:INT,6:INT},
 ["应执行=当月计划巡检/核对/审批/预警次数；实际=系统打卡与台账登记双确认次数；异常逾期=未按计划或超时完成次数。"])
sheet_table(wb,"执行口径",f"{ENTITY} · 执行记录口径",["项目","说明"],[
 ["应执行次数","按措施类型折算的当月计划执行次数：巡检按周次、核对按收货批次、复核按任务数、预警按周次、审批按领用申请数"],
 ["实际执行次数","系统打卡与台账登记双确认后计入；单边记录不计"],
 ["异常逾期次数","未按计划完成或超时完成的次数，单独统计不抵扣执行率"],
 ["监控期","2026-08至2026-10共3个月，与损耗监控期一致"],
],[16,104])
wb.save(os.path.join(ATT,"附件05_措施执行记录台账.xlsx"))
# ---------- deliverable ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "监控结论总览"
ws.cell(1,1,f"{ENTITY} · {WAREHOUSE}防损措施效果监控报告").font = TF; ws.merge_cells("A1:C1")
for row,label,val,fmt in [
 (3,"报告编制日",REPORT_DATE,"yyyy-mm-dd"),(4,"防损措施上线日",GO_LIVE,"yyyy-mm-dd"),
 (5,"基准期","2026-05-01至2026-07-31",None),(6,"监控期","2026-08-01至2026-10-31",None),
 (7,"损耗率口径","期间损耗金额合计÷期间销货成本合计",None),
 (8,"期间绝对预警线","黄色>0.45%；红色>0.60%",None),(9,"源级预警倍数线","黄色>×1.15；红色>×1.35",None),
 (10,"效果分档线","显著≥50%；有效≥30%；一般≥10%；恶化≤-10%",None),
 (11,"执行率判定线","合规≥95%；关注≥85%；不达标<85%",None)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["指标","数值","口径/说明"],1): put(ws,13,j,h,bold=True,fill=HDR)
ov=[
 ("损耗事件记录数",("=COUNTA('期间损耗率核算'!A4:A55)",52),"附件03台账52条"),
 ("期间损耗率-基准期",("='期间损耗率核算'!D77",float(BASE_RATE)),"基准期2026-05~07"),
 ("期间损耗率-监控期",("='期间损耗率核算'!D78",float(MON_RATE)),"监控期2026-08~10"),
 ("监控期较基准期改善幅度",("='期间损耗率核算'!D79",float(IMPROVE)),"正值为改善"),
 ("综合预警等级",("='预警阈值判定'!B28","黄色预警"),"监控期月度+源级+期间级取最高"),
 ("源级恶化数",('=COUNTIF(\'源级效果分档\'!G4:G8,"恶化")',1),"改善幅度≤-10%"),
 ("源级显著有效数",('=COUNTIF(\'源级效果分档\'!G4:G8,"显著有效")',1),"改善幅度≥50%"),
 ("源级黄色预警数",('=COUNTIF(\'预警阈值判定\'!E18:E22,"黄色预警")',1),"源级倍数>×1.15"),
 ("措施不达标数",('=COUNTIF(\'措施执行监控\'!I25:I30,"不达标")',1),"综合执行率<85%"),
 ("措施关注数",('=COUNTIF(\'措施执行监控\'!I25:I30,"关注")',2),"综合执行率85%~95%"),
 ("措施合规数",('=COUNTIF(\'措施执行监控\'!I25:I30,"合规")',3),"综合执行率≥95%"),
 ("调整建议条数",("=COUNTA('调整建议输出'!A4:A12)",9),"含P1/P2/P3优先级"),
 ("P1优先级建议数",('=COUNTIF(\'调整建议输出\'!H4:H12,"P1")',2),"临期恶化与M-05不达标"),
 ("损耗源覆盖数",("=COUNTA('源级效果分档'!A4:A8)",5),"五类损耗源全覆盖"),
]
for i,row in enumerate(ov,14):
    for j,v in enumerate(row,1):
        exp = v[1][1] if isinstance(v[1],tuple) else v[1]
        put(ws,i,j,v,fmt=PCT6 if i in (15,16,17) and j==2 else INT if j==2 and isinstance(exp,int) else None)
autowidth(ws,[26,20,56]); wrap_all(ws,1)

# 期间损耗率核算
ws=wb.create_sheet("期间损耗率核算")
ws.cell(1,1,f"{ENTITY} · 期间损耗率核算（事件明细×月度成本）").font=TF; ws.merge_cells("A1:I1")
dh=["记录编号","发生日期","所属月份","损耗源","损耗金额（元）","单据类型","备注"]
for j,h in enumerate(dh,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,r in enumerate(LOSS,4):
    rid,dstr,src,amt,doc,note=r
    vals=[rid,dt(dstr),dstr[:7],src,float(D(amt)),doc,note]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt="yyyy-mm-dd" if j==2 else NUM2 if j==5 else None)
put(ws,57,1,"月度销货成本（附件02镜像）",bold=True); ws.merge_cells("A57:I57")
for j,h in enumerate(["月份","销货成本（元）"],1): put(ws,58,j,h,bold=True,fill=HDR)
for i,m in enumerate(MONTHS,59):
    put(ws,i,1,m); put(ws,i,2,float(COST_D[m]),fmt=NUM2)
put(ws,66,1,"月度×损耗源损耗矩阵与损耗率",bold=True); ws.merge_cells("A66:I66")
mh=["月份","破损损耗","丢失损耗","盘亏损耗","临期报损","样品流出","月度合计","月度销货成本","月度损耗率"]
for j,h in enumerate(mh,1): put(ws,67,j,h,bold=True,fill=HDR)
for i,m in enumerate(MONTHS,68):
    row=i
    vals=[m]
    for k,s in enumerate(SOURCES):
        col=get_column_letter(2+k)
        vals.append((f"=SUMIFS($E$4:$E$55,$D$4:$D$55,\"{s}\",$C$4:$C$55,$A{row})",float(MLOSS[m][s])))
    vals += [
      (f"=SUM(B{row}:F{row})",float(MONTH_TOTAL[m])),
      (f"=SUMIFS($B$59:$B$64,$A$59:$A$64,$A{row})",float(COST_D[m])),
      (f"=G{row}/MAX(H{row},1)",float(MONTH_RATE[m]))]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=NUM2 if 2<=j<=8 else PCT6 if j==9 else None)
put(ws,75,1,"期间汇总",bold=True); ws.merge_cells("A75:I75")
for j,h in enumerate(["期间","损耗金额合计（元）","销货成本合计（元）","期间损耗率","说明"],1): put(ws,76,j,h,bold=True,fill=HDR)
put(ws,77,1,"基准期（2026-05~2026-07）")
put(ws,77,2,("=SUM(G68:G70)",float(BASE_LOSS)),fmt=NUM2)
put(ws,77,3,("=SUM(H68:H70)",float(BASE_COST)),fmt=NUM2)
put(ws,77,4,("=B77/MAX(C77,1)",float(BASE_RATE)),fmt=PCT6)
put(ws,77,5,"措施上线前3个月")
put(ws,78,1,"监控期（2026-08~2026-10）")
put(ws,78,2,("=SUM(G71:G73)",float(MON_LOSS)),fmt=NUM2)
put(ws,78,3,("=SUM(H71:H73)",float(MON_COST)),fmt=NUM2)
put(ws,78,4,("=B78/MAX(C78,1)",float(MON_RATE)),fmt=PCT6)
put(ws,78,5,"措施上线后3个月")
put(ws,79,1,"监控期较基准期改善幅度")
put(ws,79,4,("=(D77-D78)/MAX(D77,0.000001)",float(IMPROVE)),fmt=PCT6)
put(ws,79,5,"正值为改善")
put(ws,81,1,"勾稽校验",bold=True); ws.merge_cells("A81:I81")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,82,j,h,bold=True,fill=HDR)
srccols={s:get_column_letter(2+k) for k,s in enumerate(SOURCES)}
vchecks=[
 ("事件记录数",("=COUNTA(A4:A55)",52),("=52",52),"台账52条全覆盖"),
 ("月度损耗合计闭合",("=SUM(G68:G73)",float(sum(MONTH_TOTAL.values()))),("=SUM(E4:E55)",float(sum(MONTH_TOTAL.values()))),"矩阵=明细"),
 ("期间损耗合计闭合",("=B77+B78",float(BASE_LOSS+MON_LOSS)),("=SUM(E4:E55)",float(sum(MONTH_TOTAL.values()))),"基准+监控=总计"),
 ("期间成本合计闭合",("=C77+C78",float(BASE_COST+MON_COST)),("=SUM(B59:B64)",float(sum(COST_D.values()))),"期间成本=6个月成本"),
]
for k,s in enumerate(SOURCES):
    col=srccols[s]
    vchecks.append((f"{s}金额闭合",
      (f"=SUMIFS($E$4:$E$55,$D$4:$D$55,\"{s}\")",float(SRC_BASE_AMT[s]+SRC_MON_AMT[s])),
      (f"=SUM({col}68:{col}70)+SUM({col}71:{col}73)",float(SRC_BASE_AMT[s]+SRC_MON_AMT[s])),
      "源级金额=月度矩阵合计"))
for i,(name,lf,rf,note) in enumerate(vchecks,83):
    put(ws,i,1,name)
    put(ws,i,2,lf,fmt=NUM2 if "金额" in name or "合计" in name else INT)
    put(ws,i,3,rf,fmt=NUM2 if "金额" in name or "合计" in name else INT)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},6)",0),fmt=NUM2)
    put(ws,i,5,(f'=IF(ABS(D{i})<0.000001,"通过","失败")',"通过"))
    put(ws,i,6,note)
autowidth(ws,[12,14,12,12,16,14,40,16,12]); wrap_all(ws,1); ws.freeze_panes="A4"
# 预警阈值判定
ws=wb.create_sheet("预警阈值判定")
ws.cell(1,1,f"{ENTITY} · 预警阈值判定（期间/月度/源级）").font=TF; ws.merge_cells("A1:F1")
ABS_F='=IF({r}>0.006,"红色预警",IF({r}>0.0045,"黄色预警","正常"))'
for j,h in enumerate(["期间","期间损耗率","绝对预警判定","恶化预警判定","综合预警等级","说明"],1): put(ws,4,j,h,bold=True,fill=HDR)
put(ws,4,1,"基准期（历史参照）")
put(ws,4,2,("='期间损耗率核算'!D77",float(BASE_RATE)),fmt=PCT6)
put(ws,4,3,(ABS_F.format(r="B4"),abs_warn(BASE_RATE)))
put(ws,4,4,"不适用")
put(ws,4,5,("=C4",abs_warn(BASE_RATE)))
put(ws,4,6,"基准期仅作参照，不参与恶化判定")
put(ws,5,1,"监控期（判定对象）")
put(ws,5,2,("='期间损耗率核算'!D78",float(MON_RATE)),fmt=PCT6)
put(ws,5,3,(ABS_F.format(r="B5"),abs_warn(MON_RATE)))
put(ws,5,4,("=IF(B5>'期间损耗率核算'!D77*1.3,\"红色预警\",IF(B5>'期间损耗率核算'!D77*1.1,\"黄色预警\",\"正常\"))",det_warn(MON_RATE)))
put(ws,5,5,("=IF(OR(C5=\"红色预警\",D5=\"红色预警\"),\"红色预警\",IF(OR(C5=\"黄色预警\",D5=\"黄色预警\"),\"黄色预警\",\"正常\"))","正常"))
put(ws,5,6,"绝对线与恶化线取高")
put(ws,7,1,"月度预警判定（6个月）",bold=True); ws.merge_cells("A7:F7")
for j,h in enumerate(["月份","月度损耗率","绝对预警判定","所属期间","说明"],1): put(ws,8,j,h,bold=True,fill=HDR)
for i,m in enumerate(MONTHS,9):
    mr=68+(i-9)
    put(ws,i,1,m)
    put(ws,i,2,(f"='期间损耗率核算'!I{mr}",float(MONTH_RATE[m])),fmt=PCT6)
    put(ws,i,3,(ABS_F.format(r=f"B{i}"),MONTH_WARN[m]))
    put(ws,i,4,"基准期" if i<=11 else "监控期")
    put(ws,i,5,"上线前参照" if i<=11 else "上线后判定")
put(ws,16,1,"源级预警判定（5个损耗源）",bold=True); ws.merge_cells("A16:F16")
for j,h in enumerate(["损耗源","基准期源损耗率","监控期源损耗率","监控/基准倍数","预警判定","说明"],1): put(ws,17,j,h,bold=True,fill=HDR)
GRADE_NOTE={"显著有效":"措施针对性强，维持并固化","有效":"措施基本生效，持续优化","一般有效":"小幅改善，加强执行或优化","无效":"未产生可测效果，需调整","恶化":"损耗率上升，须专项排查"}
for k,s in enumerate(SOURCES):
    col=chr(ord('B')+k); r=18+k
    put(ws,r,1,s)
    put(ws,r,2,(f"=SUM('期间损耗率核算'!{col}68:{col}70)/'期间损耗率核算'!$C$77",float(SRC_BASE_RATE[s])),fmt=PCT6)
    put(ws,r,3,(f"=SUM('期间损耗率核算'!{col}71:{col}73)/'期间损耗率核算'!$C$78",float(SRC_MON_RATE[s])),fmt=PCT6)
    put(ws,r,4,(f"=C{r}/MAX(B{r},0.000001)",float(SRC_RATIO[s])),fmt="0.000000")
    put(ws,r,5,(f"=IF(D{r}>1.35,\"红色预警\",IF(D{r}>1.15,\"黄色预警\",\"正常\"))",SRC_WARN[s]))
    put(ws,r,6,GRADE_NOTE[GRADE[s]])
put(ws,24,1,"预警汇总",bold=True); ws.merge_cells("A24:F24")
for j,h in enumerate(["指标","数值/等级","说明"],1): put(ws,25,j,h,bold=True,fill=HDR)
put(ws,26,1,"期间级综合等级"); put(ws,26,2,("=E5","正常"))
put(ws,26,3,"监控期绝对判定与恶化判定取高")
put(ws,27,1,"监控期月度预警数"); put(ws,27,2,('=COUNTIF(C12:C14,"黄色预警")+COUNTIF(C12:C14,"红色预警")',1),fmt=INT)
put(ws,27,3,"2026-08~10逐月绝对线判定")
put(ws,28,1,"综合预警等级"); put(ws,28,2,("=IF(COUNTIF(C12:C14,\"红色预警\")+COUNTIF(E18:E22,\"红色预警\")+IF(E5=\"红色预警\",1,0)>0,\"红色预警\",IF(COUNTIF(C12:C14,\"黄色预警\")+COUNTIF(E18:E22,\"黄色预警\")+IF(E5=\"黄色预警\",1,0)>0,\"黄色预警\",\"正常\"))","黄色预警"))
put(ws,28,3,"期间级+监控期月度+源级取最高")
put(ws,29,1,"源级预警数"); put(ws,29,2,('=COUNTIF(E18:E22,"黄色预警")+COUNTIF(E18:E22,"红色预警")',1),fmt=INT)
put(ws,29,3,"临期报损源级黄色预警")
autowidth(ws,[16,16,14,14,14,44]); wrap_all(ws,1); ws.freeze_panes="A4"

# 源级效果分档
ws=wb.create_sheet("源级效果分档")
ws.cell(1,1,f"{ENTITY} · 源级效果分档（基准期 vs 监控期）").font=TF; ws.merge_cells("A1:K1")
GRADE_FIX={"显著有效":"维持执行，固化为标准作业并纳入月度复盘","有效":"持续执行并优化流程细节","一般有效":"加强执行管理并复查措施针对性","无效":"复核措施适配性，调整执行口径或更换措施","恶化":"立即专项排查，优先整改执行短板并评估措施失效"}
for j,h in enumerate(["损耗源","基准期损耗金额（元）","监控期损耗金额（元）","基准期损耗率","监控期损耗率","改善幅度","效果分档","关联措施数","措施综合执行率","源级预警等级","调整方向"],1): put(ws,3,j,h,bold=True,fill=HDR)
for k,s in enumerate(SOURCES):
    col=chr(ord('B')+k); r=4+k
    put(ws,r,1,s)
    put(ws,r,2,(f"=SUM('期间损耗率核算'!{col}68:{col}70)",float(SRC_BASE_AMT[s])),fmt=NUM2)
    put(ws,r,3,(f"=SUM('期间损耗率核算'!{col}71:{col}73)",float(SRC_MON_AMT[s])),fmt=NUM2)
    put(ws,r,4,(f"=B{r}/'期间损耗率核算'!$C$77",float(SRC_BASE_RATE[s])),fmt=PCT6)
    put(ws,r,5,(f"=C{r}/'期间损耗率核算'!$C$78",float(SRC_MON_RATE[s])),fmt=PCT6)
    put(ws,r,6,(f"=(D{r}-E{r})/MAX(D{r},0.000001)",float(SRC_IMPROVE[s])),fmt=PCT6)
    put(ws,r,7,(f"=IF(F{r}>=0.5,\"显著有效\",IF(F{r}>=0.3,\"有效\",IF(F{r}>=0.1,\"一般有效\",IF(F{r}>-0.1,\"无效\",\"恶化\"))))",GRADE[s]))
    put(ws,r,8,(f"=COUNTIF('措施执行监控'!$C$25:$C$30,A{r})",len(SRC_MEASURES[s])),fmt=INT)
    put(ws,r,9,(f"=SUMIFS('措施执行监控'!$E$25:$E$30,'措施执行监控'!$C$25:$C$30,A{r})/MAX(SUMIFS('措施执行监控'!$D$25:$D$30,'措施执行监控'!$C$25:$C$30,A{r}),1)",float(SRC_EXEC_RATE[s])),fmt=PCT6)
    put(ws,r,10,(f"='预警阈值判定'!E{18+k}",SRC_WARN[s]))
    put(ws,r,11,GRADE_FIX[GRADE[s]])
put(ws,10,1,"合计",bold=True)
for j,v,fmt in [(2,("=SUM(B4:B8)",float(sum(SRC_BASE_AMT.values()))),NUM2),(3,("=SUM(C4:C8)",float(sum(SRC_MON_AMT.values()))),NUM2),
                (4,("=B10/'期间损耗率核算'!$C$77",float(BASE_RATE)),PCT6),(5,("=C10/'期间损耗率核算'!$C$78",float(MON_RATE)),PCT6),
                (6,("=(D10-E10)/MAX(D10,0.000001)",float(IMPROVE)),PCT6)]:
    put(ws,10,j,v,fmt=fmt,bold=True)
put(ws,10,7,"—",bold=True); put(ws,10,8,("=SUM(H4:H8)",6),fmt=INT,bold=True)
put(ws,10,9,("=SUM('措施执行监控'!$E$25:$E$30)/MAX(SUM('措施执行监控'!$D$25:$D$30),1)",float(sum(D(v['act']) for v in EXEC_AGG.values())/sum(D(v['plan']) for v in EXEC_AGG.values()))),fmt=PCT6,bold=True)
put(ws,10,10,"—",bold=True); put(ws,10,11,"整体改善幅度=期间损耗率改善",bold=True)
put(ws,12,1,"分档分布校验",bold=True); ws.merge_cells("A12:K12")
for j,h in enumerate(["分档","损耗源数","占比","说明"],1): put(ws,13,j,h,bold=True,fill=HDR)
gorder=["显著有效","有效","一般有效","无效","恶化"]
for i,g in enumerate(gorder,14):
    put(ws,i,1,g); put(ws,i,2,(f'=COUNTIF($G$4:$G$8,A{i})',GRADE_DIST[g]),fmt=INT); put(ws,i,3,(f"=B{i}/5",GRADE_DIST[g]/5),fmt=PCT6)
put(ws,19,1,"合计",bold=True); put(ws,19,2,("=SUM(B14:B18)",5),fmt=INT,bold=True); put(ws,19,3,("=SUM(C14:C18)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[12,16,16,13,13,11,11,12,14,13,52]); wrap_all(ws,1); ws.freeze_panes="A4"
# 措施执行监控
ws=wb.create_sheet("措施执行监控")
ws.cell(1,1,f"{ENTITY} · 防损措施执行监控（6项×3个月）").font=TF; ws.merge_cells("A1:K1")
name_of={m[0]:m[1] for m in MEASURES}; src_of={m[0]:m[2] for m in MEASURES}; own_of={m[0]:m[4] for m in MEASURES}
FREQ={"M-01":"每周巡检2次","M-02":"按收货批次核对","M-03":"每日巡查（工作日）","M-04":"按复核任务数","M-05":"每周预警1次","M-06":"按领用申请数"}
for j,h in enumerate(["措施ID","措施名称","目标损耗源","月份","应执行次数","实际执行次数","未执行次数","异常逾期次数","执行率","月度判定","备注"],1): put(ws,3,j,h,bold=True,fill=HDR)
EXEC_PLAN={(e[0],e[1]):(e[2],e[3],e[4]) for e in EXEC}
for i,e in enumerate(EXEC,4):
    mid,m,plan,act,abn=e
    rate=D(act)/D(plan)
    vals=[mid,name_of[mid],src_of[mid],m,plan,act,
          (f"=E{i}-F{i}",plan-act),abn,
          (f"=F{i}/MAX(E{i},1)",float(rate)),
          (f"=IF(I{i}>=0.95,\"合规\",IF(I{i}>=0.85,\"关注\",\"不达标\"))",exec_band(rate)),FREQ[mid]]
    for j,v in enumerate(vals,1):
        if j==7: put(ws,i,j,v,fmt=INT)
        elif j==9: put(ws,i,j,v,fmt=PCT6)
        elif j in (5,6,8): put(ws,i,j,v,fmt=INT)
        else: put(ws,i,j,v)
put(ws,23,1,"措施汇总（监控期）",bold=True); ws.merge_cells("A23:K23")
for j,h in enumerate(["措施ID","措施名称","目标损耗源","应执行合计","实际执行合计","未执行合计","异常合计","综合执行率","综合判定","责任岗位"],1): put(ws,24,j,h,bold=True,fill=HDR)
for k,m in enumerate(MEASURES,25):
    mid=m[0]; agg=EXEC_AGG[mid]; rate=EXEC_RATE[mid]
    vals=[mid,m[1],m[2],
          (f"=SUMIF($A$4:$A$21,A{k},$E$4:$E$21)",agg["plan"]),
          (f"=SUMIF($A$4:$A$21,A{k},$F$4:$F$21)",agg["act"]),
          (f"=D{k}-E{k}",agg["plan"]-agg["act"]),
          (f"=SUMIF($A$4:$A$21,A{k},$H$4:$H$21)",agg["abn"]),
          (f"=E{k}/MAX(D{k},1)",float(rate)),
          (f"=IF(H{k}>=0.95,\"合规\",IF(H{k}>=0.85,\"关注\",\"不达标\"))",EXEC_BAND[mid]),m[4]]
    for j,v in enumerate(vals,1):
        if j in (4,5,6,7): put(ws,k,j,v,fmt=INT)
        elif j==8: put(ws,k,j,v,fmt=PCT6)
        else: put(ws,k,j,v)
put(ws,32,1,"月度执行汇总",bold=True); ws.merge_cells("A32:K32")
for j,h in enumerate(["月份","应执行合计","实际执行合计","未执行合计","异常合计","执行率","判定"],1): put(ws,33,j,h,bold=True,fill=HDR)
for i,m in enumerate(MON_MONTHS,34):
    rows=[x for x in EXEC if x[1]==m]
    plan=sum(x[2] for x in rows); act=sum(x[3] for x in rows); abn=sum(x[4] for x in rows)
    rate=D(act)/D(plan)
    vals=[m,(f"=SUMIF($D$4:$D$21,\"{m}\",$E$4:$E$21)",plan),(f"=SUMIF($D$4:$D$21,\"{m}\",$F$4:$F$21)",act),
          (f"=B{i}-C{i}",plan-act),(f"=SUMIF($D$4:$D$21,\"{m}\",$H$4:$H$21)",abn),
          (f"=C{i}/MAX(B{i},1)",float(rate)),(f"=IF(F{i}>=0.95,\"合规\",IF(F{i}>=0.85,\"关注\",\"不达标\"))",exec_band(rate))]
    for j,v in enumerate(vals,1):
        if j in (2,3,4,5): put(ws,i,j,v,fmt=INT)
        elif j==6: put(ws,i,j,v,fmt=PCT6)
        else: put(ws,i,j,v)
put(ws,38,1,"勾稽校验",bold=True); ws.merge_cells("A38:K38")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,39,j,h,bold=True,fill=HDR)
TOT_PLAN=sum(v["plan"] for v in EXEC_AGG.values()); TOT_ACT=sum(v["act"] for v in EXEC_AGG.values()); TOT_ABN=sum(v["abn"] for v in EXEC_AGG.values())
echecks=[
 ("执行记录数",("=COUNTA(A4:A21)",18),("=18",18),"18条全覆盖"),
 ("应执行合计闭合",("=SUM(E4:E21)",TOT_PLAN),("=SUM(D25:D30)",TOT_PLAN),"明细=措施汇总"),
 ("实际执行合计闭合",("=SUM(F4:F21)",TOT_ACT),("=SUM(E25:E30)",TOT_ACT),"明细=措施汇总"),
 ("未执行合计闭合",("=SUM(G4:G21)",TOT_PLAN-TOT_ACT),("=SUM(F25:F30)",TOT_PLAN-TOT_ACT),"应执行-实际执行"),
 ("异常合计闭合",("=SUM(H4:H21)",TOT_ABN),("=SUM(G25:G30)",TOT_ABN),"明细=措施汇总"),
]
for i,(name,lf,rf,note) in enumerate(echecks,40):
    put(ws,i,1,name); put(ws,i,2,lf,fmt=INT); put(ws,i,3,rf,fmt=INT)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},6)",0),fmt=INT); put(ws,i,5,(f'=IF(ABS(D{i})<0.000001,"通过","失败")',"通过")); put(ws,i,6,note)
put(ws,46,1,"整体执行率复算"); put(ws,46,2,("=SUM(E25:E30)/MAX(SUM(D25:D30),1)",float(D(TOT_ACT)/D(TOT_PLAN))),fmt=PCT6)
put(ws,46,3,float(D(TOT_ACT)/D(TOT_PLAN)),fmt=PCT6); put(ws,46,4,("=ROUND(B46-C46,6)",0),fmt=PCT6)
put(ws,46,5,(f'=IF(ABS(D46)<0.000001,"通过","失败")',"通过")); put(ws,46,6,"全部措施加权执行率")
autowidth(ws,[10,34,12,12,12,12,12,12,11,11,26]); wrap_all(ws,1); ws.freeze_panes="A4"

# 调整建议输出
ws=wb.create_sheet("调整建议输出")
ws.cell(1,1,f"{ENTITY} · 调整建议输出（监控期结论）").font=TF; ws.merge_cells("A1:I1")
for j,h in enumerate(["序号","对象类型","对象","问题/效果依据","建议动作","责任岗位","SLA天数","优先级","依据核验"],1): put(ws,3,j,h,bold=True,fill=HDR)
SUG=[
 (1,"损耗源","临期报损","源级恶化（改善-17.35%）且源级黄色预警","立即启动专项排查：核查临期批次结构、调拨时效与M-05执行缺口，优先压降报损金额","防损专员",7,"P1","='源级效果分档'!G7"),
 (2,"措施","M-05临期批次预警与就近调拨","综合执行率71.43%不达标","执行整改：明确周预警责任人、补执行并纳入周报，目标两周内回到85%以上","供应链分析师",7,"P1","='措施执行监控'!I29"),
 (3,"损耗源","样品流出","源级无效（改善5.39%）","复核领用审批口径与登记完整性，抽查样品流出去向，必要时调整审批阈值","防损专员",15,"P2","='源级效果分档'!G8"),
 (4,"措施","M-06样品领用审批与领用登记","综合执行率88.57%关注","执行提升：审批与登记并轨，月度抽查领用单与台账一致性","防损专员",15,"P2","='措施执行监控'!I30"),
 (5,"损耗源","盘亏损耗","源级一般有效（改善17.76%）","加强48小时复核时效与差异归因，定位盘亏高发库位与时段","仓储运营经理",15,"P2","='源级效果分档'!G6"),
 (6,"措施","M-03破损品隔离区每日巡查与当日报损督办","综合执行率87.69%关注","执行提升：巡查签到与报损督办联动，减少漏巡与延报","防损专员",10,"P2","='措施执行监控'!I27"),
 (7,"损耗源","破损损耗","源级显著有效（改善56.16%）","维持执行并固化为标准作业，纳入月度防损复盘","仓储运营经理",30,"P3","='源级效果分档'!G4"),
 (8,"损耗源","丢失损耗","源级有效（改善43.74%）","持续执行并优化收货扫码核对流程，保持月度监控","仓储运营经理",30,"P3","='源级效果分档'!G5"),
 (9,"措施","M-01/M-02/M-04合规组","三项措施综合执行率均≥95%合规","保持执行，季度复评措施有效性与执行成本","仓储运营经理",30,"P3","='措施执行监控'!I25&\"、\"&'措施执行监控'!I26&\"、\"&'措施执行监控'!I28"),
]
SUG_EXP={"='源级效果分档'!G7":"恶化","='源级效果分档'!G8":"无效","='源级效果分档'!G6":"一般有效",
         "='源级效果分档'!G4":"显著有效","='源级效果分档'!G5":"有效",
         "='措施执行监控'!I29":"不达标","='措施执行监控'!I30":"关注","='措施执行监控'!I27":"关注"}
for i,row in enumerate(SUG,4):
    for j,v in enumerate(row,1):
        if j==9: put(ws,i,j,(v,SUG_EXP.get(v,"合规、合规、合规")))
        elif j in (1,7): put(ws,i,j,v,fmt=INT)
        else: put(ws,i,j,v)
put(ws,14,1,"建议清单校验",bold=True); ws.merge_cells("A14:I14")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,15,j,h,bold=True,fill=HDR)
schecks=[
 ("建议总数",("=COUNTA(A4:A12)",9),("=9",9),"9条建议全覆盖"),
 ("损耗源类建议数",('=COUNTIF(B4:B12,"损耗源")',5),("=5",5),"5个损耗源各有建议"),
 ("措施类建议数",('=COUNTIF(B4:B12,"措施")',4),("=4",4),"4条措施类建议"),
 ("P1优先级数",('=COUNTIF(H4:H12,"P1")',2),("=2",2),"临期恶化+M-05不达标"),
]
for i,(name,lf,rf,note) in enumerate(schecks,16):
    put(ws,i,1,name); put(ws,i,2,lf,fmt=INT); put(ws,i,3,rf,fmt=INT)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},6)",0),fmt=INT); put(ws,i,5,(f'=IF(ABS(D{i})<0.000001,"通过","失败")',"通过")); put(ws,i,6,note)
autowidth(ws,[6,10,26,52,64,14,10,8,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# 核验说明
ws=wb.create_sheet("核验说明")
ws.cell(1,1,f"{ENTITY} · 核验说明与源数据快照").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("评估窗口","基准期2026-05-01至2026-07-31；监控期2026-08-01至2026-10-31；防损措施2026-08-01上线，两期间各3个自然月且等长"),
 ("损耗率口径","期间损耗率=期间损耗金额合计÷期间销货成本合计；月度损耗率=当月损耗合计÷当月销货成本；不用月度率平均代替期间率"),
 ("预警阈值","期间绝对线黄>0.45%红>0.60%；期间恶化线监控期>基准期×1.10黄/×1.30红；月度同绝对线；源级监控/基准>×1.15黄/×1.35红；综合取最高"),
 ("分档口径","改善幅度=（基准期源损耗率-监控期源损耗率）÷基准期源损耗率；≥50%显著有效、≥30%有效、≥10%一般有效、>-10%无效、≤-10%恶化"),
 ("执行监控","执行率=实际执行次数÷应执行次数；≥95%合规、≥85%且<95%关注、<85%不达标；异常逾期单独计数不抵扣"),
 ("金额与比率","金额单位人民币元，Decimal计算并ROUND_HALF_UP保留2位；比率、改善幅度、执行率保留6位小数"),
 ("统计闭合","52条损耗记录、6个月×5个损耗源=30个矩阵单元格、18条执行记录、9条调整建议；所有计数与金额勾稽差=0"),
 ("场景边界","本报告只监控仓储中心防损措施效果并输出调整建议；不重新制定措施方案，不执行措施停用或上线操作"),
 ("平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(15,1,"月度成本快照（附件02只读镜像）").font=TF; ws.merge_cells("A15:F15")
for j,h in enumerate(["月份","销货成本（元）","月末库存金额（元）"],1): put(ws,16,j,h,bold=True,fill=HDR)
for i,m in enumerate(MONTHS,17):
    put(ws,i,1,m); put(ws,i,2,float(COST_D[m]),fmt=NUM2); put(ws,i,3,INV[i-17],fmt=NUM2)
ws.cell(24,1,"防损措施快照（附件04只读镜像）").font=TF; ws.merge_cells("A24:F24")
for j,h in enumerate(["措施ID","措施名称","目标损耗源","上线日期","责任岗位","状态"],1): put(ws,25,j,h,bold=True,fill=HDR)
for i,m in enumerate(MEASURES,26):
    put(ws,i,1,m[0]); put(ws,i,2,m[1]); put(ws,i,3,m[2]); put(ws,i,4,dt(m[3]),fmt="yyyy-mm-dd"); put(ws,i,5,m[4]); put(ws,i,6,m[5])
ws.cell(33,1,"损耗源口径快照").font=TF; ws.merge_cells("A33:F33")
for j,h in enumerate(["损耗源","口径说明"],1): put(ws,34,j,h,bold=True,fill=HDR)
for i,s in enumerate(SOURCES,35): put(ws,i,1,s); put(ws,i,2,SRC_NOTE[s])
ws.cell(41,1,"执行记录月度汇总快照（附件05只读镜像）").font=TF; ws.merge_cells("A41:F41")
for j,h in enumerate(["措施ID","月份","应执行次数","实际执行次数","异常逾期次数","频次口径"],1): put(ws,42,j,h,bold=True,fill=HDR)
for i,e in enumerate(EXEC,43):
    put(ws,i,1,e[0]); put(ws,i,2,e[1]); put(ws,i,3,e[2],fmt=INT); put(ws,i,4,e[3],fmt=INT); put(ws,i,5,e[4],fmt=INT); put(ws,i,6,FREQ[e[0]])
autowidth(ws,[22,30,16,16,16,16,14,14,14,14,40]); wrap_all(ws,1)

# Save and independent readback validation.
name="仓储防损措施效果监控报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
formula_semantics_max_error=validate_formula_semantics(wb)
save_cached(wb,path)
wv=openpyxl.load_workbook(path,data_only=True); wf=openpyxl.load_workbook(path,data_only=False)
actual_formulas=sum(1 for s in wf for row in s for c in row if c.data_type=="f")
assert actual_formulas == formula_count,(actual_formulas,formula_count)
errors=[]
for (s,coord),exp in EXPECT.items():
    got=wv[s][coord].value
    if isinstance(got,datetime): got=float(to_excel(got.date()))
    elif isinstance(got,date): got=float(to_excel(got))
    ok=(got == exp) if isinstance(exp,str) else (got is not None and abs(float(got)-float(exp)) < 1e-8)
    if not ok: errors.append((s,coord,exp,got))
assert not errors,errors[:10]
# Recompute grades/warnings/bands from read-back evidence fields.
gd=wv["源级效果分档"]
for k,s in enumerate(SOURCES):
    r=4+k; imp=gd.cell(r,6).value
    exp_g="显著有效" if imp>=0.5 else "有效" if imp>=0.3 else "一般有效" if imp>=0.1 else "无效" if imp>-0.1 else "恶化"
    assert exp_g == gd.cell(r,7).value,(s,exp_g,gd.cell(r,7).value)
ex=wv["措施执行监控"]
for k in range(6):
    r=25+k; rate=ex.cell(r,8).value
    exp_b="合规" if rate>=0.95 else "关注" if rate>=0.85 else "不达标"
    assert exp_b == ex.cell(r,9).value,(r,exp_b,ex.cell(r,9).value)
assert all(wv["期间损耗率核算"].cell(r,4).value == 0 and wv["期间损耗率核算"].cell(r,5).value == "通过" for r in range(83,92))
assert all(wv["措施执行监控"].cell(r,4).value == 0 and wv["措施执行监控"].cell(r,5).value == "通过" for r in list(range(40,45))+[46])
assert all(wv["调整建议输出"].cell(r,4).value == 0 and wv["调整建议输出"].cell(r,5).value == "通过" for r in range(16,20))
# XML cache presence.
ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"; cached=0
with zipfile.ZipFile(path) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root=ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None,(fn,c.attrib)
                    cached += 1
assert cached == formula_count,(cached,formula_count)
# ---------- stats, spec, docs and forbidden-brand scan ----------
TODAY = date.today().isoformat()
GRADE_ORDER = ["显著有效","有效","一般有效","无效","恶化"]
ids_by_grade = {g:"、".join(s for s in SOURCES if GRADE[s]==g) or "无" for g in GRADE_ORDER}
warn_src_ids = "、".join(s for s in SOURCES if SRC_WARN[s] != "正常") or "无"
reds = sum(1 for m in MON_MONTHS if MONTH_WARN[m]=="红色预警") + sum(1 for s in SOURCES if SRC_WARN[s]=="红色预警") + (1 if "红色预警" in (abs_warn(MON_RATE),det_warn(MON_RATE)) else 0)
yellows = sum(1 for m in MON_MONTHS if MONTH_WARN[m]=="黄色预警") + sum(1 for s in SOURCES if SRC_WARN[s]=="黄色预警") + (1 if "黄色预警" in (abs_warn(MON_RATE),det_warn(MON_RATE)) else 0)
OVERALL_WARN = "红色预警" if reds>0 else "黄色预警" if yellows>0 else "正常"
stats_core={
 "tid":TID,"warehouse":WAREHOUSE,"entity":ENTITY,"company":COMPANY,
 "go_live":GO_LIVE.isoformat(),"base_period":f"{BASE_START.isoformat()}~{BASE_END.isoformat()}","mon_period":f"{MON_START.isoformat()}~{MON_END.isoformat()}","report_date":REPORT_DATE.isoformat(),
 "record_total":len(LOSS),"month_count":len(MONTHS),"source_count":len(SOURCES),"matrix_cell_count":len(MONTHS)*len(SOURCES),
 "exec_record_total":len(EXEC),"measure_total":len(MEASURES),"suggestion_total":len(SUG),
 "cost_monthly":{m:float(COST_D[m]) for m in MONTHS},"cost_base_total":float(BASE_COST),"cost_mon_total":float(MON_COST),"cost_total":float(sum(COST_D.values())),
 "loss_monthly":{m:float(MONTH_TOTAL[m]) for m in MONTHS},"loss_base_total":float(BASE_LOSS),"loss_mon_total":float(MON_LOSS),"loss_total":float(sum(MONTH_TOTAL.values())),
 "month_rate_pct6":{m:pct6(MONTH_RATE[m]) for m in MONTHS},"month_warn":MONTH_WARN,
 "base_rate":float(BASE_RATE),"mon_rate":float(MON_RATE),"improve_rate":float(IMPROVE),
 "base_rate_pct6":pct6(BASE_RATE),"mon_rate_pct6":pct6(MON_RATE),"improve_pct6":pct6(IMPROVE),
 "source_stats":{s:dict(base_amount=float(SRC_BASE_AMT[s]),mon_amount=float(SRC_MON_AMT[s]),base_rate=float(SRC_BASE_RATE[s]),mon_rate=float(SRC_MON_RATE[s]),rate_ratio=float(SRC_RATIO[s]),improve=float(SRC_IMPROVE[s]),improve_pct6=pct6(SRC_IMPROVE[s]),grade=GRADE[s],warn=SRC_WARN[s],measure_count=len(SRC_MEASURES[s]),exec_rate=float(SRC_EXEC_RATE[s])) for s in SOURCES},
 "grade_distribution":{g:GRADE_DIST[g] for g in GRADE_ORDER},"grade_source_ids":ids_by_grade,"warn_source_ids":warn_src_ids,
 "period_warn":{"base":abs_warn(BASE_RATE),"mon":abs_warn(MON_RATE),"mon_deterioration":det_warn(MON_RATE),"overall":OVERALL_WARN},
 "monthly_warn_monitoring":{m:MONTH_WARN[m] for m in MON_MONTHS},
 "exec_measure_stats":{mid:dict(plan=EXEC_AGG[mid]["plan"],act=EXEC_AGG[mid]["act"],abnormal=EXEC_AGG[mid]["abn"],unexecuted=EXEC_AGG[mid]["plan"]-EXEC_AGG[mid]["act"],rate=float(EXEC_RATE[mid]),rate_pct6=pct6(EXEC_RATE[mid]),band=EXEC_BAND[mid],source=src_of[mid],owner=own_of[mid]) for mid in sorted(EXEC_AGG)},
 "exec_totals":{"plan":TOT_PLAN,"act":TOT_ACT,"unexecuted":TOT_PLAN-TOT_ACT,"abnormal":TOT_ABN,"rate":float(D(TOT_ACT)/D(TOT_PLAN)),"rate_pct6":pct6(D(TOT_ACT)/D(TOT_PLAN))},
}
CLOSURE_DIFFS={
 "loss_record_total":sum(Counter(r[1][:7] for r in LOSS).values())-len(LOSS),
 "monthly_loss_closure":sum(MONTH_TOTAL.values())-sum(D(r[3]) for r in LOSS),
 "source_amount_closure":sum(SRC_BASE_AMT.values())+sum(SRC_MON_AMT.values())-sum(MONTH_TOTAL.values()),
 "period_loss_split":BASE_LOSS+MON_LOSS-sum(MONTH_TOTAL.values()),
 "period_cost_split":BASE_COST+MON_COST-sum(COST_D.values()),
 "exec_record_total":len(EXEC)-18,
 "exec_plan_closure":TOT_PLAN-sum(EXEC_AGG[i]["plan"] for i in EXEC_AGG),
 "exec_act_closure":TOT_ACT-sum(EXEC_AGG[i]["act"] for i in EXEC_AGG),
 "grade_source_coverage":sum(GRADE_DIST.values())-len(SOURCES),
 "suggestion_total":len(SUG)-9,
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc="零售损耗与防损工作流是「门店与库存」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖库存损耗事件归集、分类计价、损耗率核算、根因归因到整改建议输出的全链路质量门禁。"
roles="防损专员、供应链分析师、仓储运营经理、门店运营经理、财务分析师、风控专员"
ability_options="评估窗口与口径建立 ||| 期间损耗率核算 ||| 预警阈值判定 ||| 源级效果分档 ||| 措施执行监控 ||| 调整建议输出"

prompt=f"""你是{ENTITY}仓储中心防损专员。{WAREHOUSE}6项防损措施已于2026-08-01上线，需对措施上线前后两个等长期间的损耗表现开展效果监控，输出《仓储防损措施效果监控报告.xlsx》，供防损例会、措施调整与预警处置使用。

现提供：附件01监控任务书与口径规则（评估窗口、损耗率口径、预警阈值、效果分档、执行监控规则）；附件02销售成本与库存规模台账（2026年5-10月销货成本与月末库存）；附件03损耗事件与报损台账（52条损耗记录，五类损耗源）；附件04防损措施台账（6项措施）；附件05措施执行记录台账（监控期6项措施×3个月执行记录）。

请完成：①建立评估窗口与口径：基准期2026-05-01至2026-07-31、监控期2026-08-01至2026-10-31，损耗率=期间损耗金额合计÷期间销货成本，五类损耗源互斥归集；②按月×损耗源核算期间损耗率并汇总基准期与监控期；③按预警阈值判定期间级、月度级与源级预警等级并给出综合等级；④按改善幅度对5个损耗源分档（显著有效/有效/一般有效/无效/恶化）并关联措施执行率；⑤监控6项措施逐月执行率，按95%/85%判定合规/关注/不达标；⑥输出调整建议清单（对象、建议动作、责任岗位、SLA、优先级），并完成52条记录、30个矩阵单元格、18条执行记录与金额勾稽。

注意：本题只监控{WAREHOUSE}防损措施效果并输出调整建议，不重新制定防损措施方案，也不执行措施停用或上线操作。金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；所有数字须可由附件01~05独立复算。"""

golden=f"""《仓储防损措施效果监控报告》目标结论
（{ENTITY} · {WAREHOUSE} · 防损措施2026-08-01上线 · 报告编制日2026-11-15）

一、总体结论
基准期（2026-05~07）损耗率{pct6(BASE_RATE)}，监控期（2026-08~10）损耗率{pct6(MON_RATE)}，改善幅度{pct6(IMPROVE)}。监控期损耗金额32,300.00元、销货成本7,690,000.00元；基准期损耗金额42,150.00元、销货成本7,130,000.00元。综合预警等级为{OVERALL_WARN}：期间级正常，但2026-10单月损耗率0.453125%触发月度黄色预警，临期报损源级倍数1.173460触发源级黄色预警。

二、期间损耗率核算
月度损耗率：2026-05为{pct6(MONTH_RATE['2026-05'])}、2026-06为{pct6(MONTH_RATE['2026-06'])}、2026-07为{pct6(MONTH_RATE['2026-07'])}（红色预警边界判例）、2026-08为{pct6(MONTH_RATE['2026-08'])}、2026-09为{pct6(MONTH_RATE['2026-09'])}、2026-10为{pct6(MONTH_RATE['2026-10'])}。52条损耗记录按月×5个损耗源汇总为30个矩阵单元格，期间损耗合计74,450.00元=基准42,150.00元+监控32,300.00元，期间成本合计14,820,000.00元。

三、预警阈值判定
期间级：基准期绝对判定黄色预警（{pct6(BASE_RATE)}>0.45%），监控期绝对判定正常、恶化判定正常（监控期低于基准期）。月度级：2026-07红色预警、2026-05/06/10黄色预警、2026-08/09正常。源级：临期报损黄色预警（监控/基准=1.173460>1.15），其余4源正常。综合预警等级{OVERALL_WARN}。

四、源级效果分档
破损损耗显著有效（改善{pct6(SRC_IMPROVE['破损损耗'])}，基准率{pct6(SRC_BASE_RATE['破损损耗'])}→监控率{pct6(SRC_MON_RATE['破损损耗'])}）；丢失损耗有效（{pct6(SRC_IMPROVE['丢失损耗'])}，{pct6(SRC_BASE_RATE['丢失损耗'])}→{pct6(SRC_MON_RATE['丢失损耗'])}）；盘亏损耗一般有效（{pct6(SRC_IMPROVE['盘亏损耗'])}，{pct6(SRC_BASE_RATE['盘亏损耗'])}→{pct6(SRC_MON_RATE['盘亏损耗'])}）；样品流出无效（{pct6(SRC_IMPROVE['样品流出'])}，{pct6(SRC_BASE_RATE['样品流出'])}→{pct6(SRC_MON_RATE['样品流出'])}）；临期报损恶化（{pct6(SRC_IMPROVE['临期报损'])}，{pct6(SRC_BASE_RATE['临期报损'])}→{pct6(SRC_MON_RATE['临期报损'])}）。

五、措施执行监控
6项措施综合执行率：M-01合规{pct6(EXEC_RATE['M-01'])}、M-02合规{pct6(EXEC_RATE['M-02'])}、M-03关注{pct6(EXEC_RATE['M-03'])}、M-04合规{pct6(EXEC_RATE['M-04'])}、M-05不达标{pct6(EXEC_RATE['M-05'])}、M-06关注{pct6(EXEC_RATE['M-06'])}；整体加权执行率{pct6(D(TOT_ACT)/D(TOT_PLAN))}。异常逾期合计{TOT_ABN}次、未执行合计{TOT_PLAN-TOT_ACT}次。

六、调整建议
输出9条调整建议：P1两条——临期报损恶化专项排查（防损专员，7天）与M-05执行整改（供应链分析师，7天）；P2四条——样品流出复核、M-06执行提升、盘亏加强复核、M-03执行提升；P3三条——破损固化、丢失持续优化、M-01/M-02/M-04合规组保持。所有勾稽差为0。"""

steps=[
 "锁定评估窗口与口径：基准期2026-05-01至2026-07-31、监控期2026-08-01至2026-10-31等长3个月；损耗率=期间损耗金额合计÷期间销货成本；五类损耗源互斥、52条记录按发生日期归月。",
 "核算期间损耗率：52条损耗记录按月×5个损耗源汇总为30个矩阵单元格，结合6个月销货成本计算月度与期间损耗率，完成基准期与监控期对比。",
 "判定预警阈值：期间级按绝对线（黄>0.45%红>0.60%）与恶化线（×1.10/×1.30）双判定，月度级按绝对线，源级按监控/基准倍数线（×1.15/×1.35），综合取最高。",
 "源级效果分档：按源损耗率改善幅度对5个损耗源分档（≥50%显著有效、≥30%有效、≥10%一般有效、>-10%无效、≤-10%恶化），并关联措施执行率。",
 "措施执行监控：18条执行记录逐月核算执行率=实际执行次数÷应执行次数，按≥95%合规、≥85%关注、<85%不达标判定并汇总至6项措施。",
 "输出调整建议与闭合：按分档与执行判定输出9条调整建议（对象、动作、责任岗位、SLA、优先级），完成52条记录、30个矩阵单元格、18条执行记录与金额勾稽差为0。",
]

rubrics=[
 ["评估窗口与口径建立完整且正确","评估窗口、损耗率分母与损耗源口径全部正确：基准期2026-05-01至2026-07-31、监控期2026-08-01至2026-10-31两期间各3个自然月且等长；损耗率=期间损耗金额合计÷期间销货成本；5个损耗源互斥、52条记录归属唯一","窗口等长与成本分母决定两期间可比性，用销售额或月均率替代会系统性偏差","附件01口径规则、附件02成本台账、附件03损耗台账、交付物期间损耗率核算","基准成本7,130,000.00元、监控成本7,690,000.00元；52条记录、5源×6月=30单元格，容差±0","允许补充销货成本口径说明，但不得更换分母或合并损耗源；边界日按发生日期归属","窗口不等长、分母误用销售额、损耗源混用或跨期归属错误——口径错误导致全部下游结论失真"],
 ["期间损耗率核算正确","月度×源矩阵与期间汇总全部正确：月度损耗率2026-05为0.573913%、2026-06为0.597959%、2026-07为0.600840%、2026-08为0.406746%、2026-09为0.400383%、2026-10为0.453125%；期间损耗率基准0.591164%、监控0.420026%、改善幅度28.949337%","期间率=期间损耗合计÷期间成本合计，不得用月度率平均；30个矩阵单元格须由52条记录独立复算","附件02成本台账、附件03损耗台账、交付物期间损耗率核算","上述比率保留6位小数，金额容差±0.01元","允许调整矩阵行列顺序或拆分损耗源列，但期间汇总与月度率不得改变","漏算记录、跨月归属错误或期间率用月度率平均——核算错误"],
 ["预警阈值判定正确","三级预警判定与综合等级正确：期间级监控期绝对判定正常、恶化判定正常；月度级2026-07红色预警（0.600840%>0.60%）、2026-10黄色预警（0.453125%>0.45%）、其余正常；源级临期报损黄色预警（倍数1.173460>1.15）；综合预警等级黄色预警","预警须按绝对线、恶化线、源级倍数线三级分别判定，综合取最高；基准期仅参照不判恶化","附件01预警阈值规则、交付物预警阈值判定/监控结论总览","临期倍数1.173460、综合等级黄色预警；容差±0.000001","允许把红色/黄色合并表述，但须保留三级判定与边界判例","只报总量正常漏掉源级预警、或把基准期计入恶化判定——预警判定错误"],
 ["源级效果分档正确","5个损耗源分档全部正确且边界处理无误：破损损耗显著有效（改善56.156692%）、丢失损耗有效（43.744247%）、盘亏损耗一般有效（17.763329%）、样品流出无效（5.389984%）、临期报损恶化（-17.345985%）","分档按源损耗率改善幅度而非金额降幅；临期报损率上升判恶化；样品流出持平判无效","附件03损耗台账、附件01分档规则、交付物源级效果分档","改善幅度保留6位小数如上，容差±0.000001","允许调整分档展示顺序，但5档名称与边界（50/30/10/-10）不得改变","按金额降幅分档、漏掉临期恶化或把样品判为一般有效——分档错误"],
 ["措施执行监控正确","18条执行记录与6项措施汇总全部正确：M-01合规96.551724%、M-02合规97.727273%、M-03关注87.692308%、M-04合规100.000000%、M-05不达标71.428571%、M-06关注88.571429%；异常逾期合计14次、未执行合计18次、整体加权执行率91.428571%","执行率=实际执行次数÷应执行次数，按≥95%合规、≥85%关注、<85%不达标判定；异常逾期单独计数不抵扣","附件05执行记录台账、附件04措施台账、交付物措施执行监控","执行率保留6位小数如上，容差±0.000001","允许按月展示或合并展示，但措施级综合执行率与判定不得改变","把关注误判为不达标、漏算异常逾期或用应执行÷实际——执行监控错误"],
 ["调整建议输出完整合理","9条调整建议覆盖全部问题源与措施且优先级合理：P1两条为临期报损恶化专项排查（防损专员，7天）与M-05执行整改（供应链分析师，7天）；P2四条为样品流出复核、M-06执行提升、盘亏加强复核、M-03执行提升；P3三条为破损固化、丢失优化、合规组保持","建议须与分档/执行判定一一对应，给出对象、动作、责任岗位、SLA与优先级；恶化与不达标优先处置","交付物调整建议输出、源级效果分档、措施执行监控","建议条数9条、P1两条；SLA天数7/10/15/30档；容差±0","允许合并同类建议或调整措辞，但每个恶化源、无效源、不达标措施必须有对应建议","建议空泛无对象、优先级倒挂或漏掉M-05不达标——建议输出失败"],
 ["数据勾稽与闭合正确","全部计数、金额与比率勾稽闭合：52条损耗记录、30个矩阵单元格、18条执行记录、9条建议、6项措施、5个损耗源；期间损耗合计74,450.00元=基准42,150.00元+监控32,300.00元；期间成本合计14,820,000.00元；所有勾稽差=0","报告必须可复算，勾稽差和精度直接影响审计可信度","附件各统计口径表、交付物各勾稽校验区","金额容差±0.01元，比率容差±0.000001，计数容差±0","允许增加更多校验项，但不得改变分母、精度或互斥分类","计数不闭合、金额勾稽差非零或类别重叠——统计错误"],
 ["金额与比率精度正确","金额与比率精度全程一致：金额Decimal计算并ROUND_HALF_UP保留2位小数；损耗率、改善幅度、执行率、占比保留6位小数（0.000000%格式）；无浮点漂移","审计报告必须可复算，舍入方式直接影响财务口径一致性","附件01金额口径、交付物全部数值单元格","金额容差±0.01元，比率容差±0.000001","允许增加明细位，但不得改变2位金额与6位比率的展示口径","银行家舍入、浮点尾差、百分比只留2位——精度错误"],
 ["交付物完整性与可追溯","交付物7表完整、公式真实且附件不泄漏结果：交付物含监控结论总览/期间损耗率核算/预警阈值判定/源级效果分档/措施执行监控/调整建议输出/核验说明7表；关键结论有真实公式与缓存值；附件01~05仅含输入数据，不含损耗率、分档、预警等结果数字","底稿须可独立复算，附件若泄漏结果则失去核验意义","deliverables/仓储防损措施效果监控报告.xlsx、attachments/附件01~05","工作表数7、公式与缓存一一对应、回读零误差","允许调整表结构或增加图表，但7个主题域与证据链不得缺失","附件含结果数字、公式无缓存或关键结论无法回溯——完整性失败"],
 ["仓储防损治理洞察与执行建议（加分项）","提出至少1条基于实算结果的治理洞察，如：M-05执行率71.428571%不达标与临期报损恶化（改善-17.345985%）的因果链，建议将措施执行率纳入防损KPI；或2026-10单月损耗率回升至0.453125%触发黄色预警，建议建立月度回升跟踪机制","加分项考察把监控底稿转化为防损治理决策的能力","交付物监控结论总览、调整建议输出、核验说明","建议必须引用具体措施、损耗源、比率或金额，不得为空泛表述","允许其他等价洞察，如按优先级分层推进或复盘基准期高损耗月份","只复述结论、无数据支撑，或建议绕过预警直接停用措施——不构成加分"],
]

spec={
 "tid":TID,"s2":"零售损耗与防损工作流","s3":"监控防损措施效果","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4,5],
 "qualification":"8年零售仓储损耗管理与防损运营经验，主导过仓储中心防损措施从制定到效果监控的闭环；熟悉评估窗口与口径建立、期间损耗率核算（销货成本分母）、预警阈值三级判定、损耗源级效果分档、措施执行率监控与调整建议输出；能够把损耗事件台账、成本台账、措施台账与执行记录转化为可审计、可复算的监控报告。",
 "prompt":prompt,
 "attach_list":"附件01_监控任务书与口径规则.xlsx；附件02_销售成本与库存规模台账.xlsx；附件03_损耗事件与报损台账.xlsx；附件04_防损措施台账.xlsx；附件05_措施执行记录台账.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为防损措施效果监控不是单表对比。附件01固化评估窗口、损耗率分母口径、三级预警阈值、效果分档与执行监控规则；附件02提供6个月销货成本作为损耗率分母；附件03提供52条损耗事件明细支撑月度×源核算；附件04提供6项措施的上线日、目标损耗源与责任岗位；附件05提供监控期18条执行记录支撑执行率判定。缺任一附件，期间损耗率、源级分档、预警判定、执行监控或调整建议均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"仓储防损措施效果监控报告.xlsx（deliverables/，7个工作表：监控结论总览/期间损耗率核算/预警阈值判定/源级效果分档/措施执行监控/调整建议输出/核验说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含7张工作表：总览给出窗口、阈值、结论与风险数字；期间损耗率核算保留52条事件明细、6个月成本、30个矩阵单元格与期间汇总；预警阈值判定覆盖期间级、月度级、源级三级；源级效果分档给出5源改善幅度与分档；措施执行监控保留18条执行记录与6项措施汇总；调整建议输出给出9条建议与优先级；核验说明保存规则与源数据快照。该底稿是防损例会、措施调整与预警处置的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"防损专员"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)
ability_text="评估窗口与口径建立 \\|\\|\\| 期间损耗率核算 \\|\\|\\| 预警阈值判定 \\|\\|\\| 源级效果分档 \\|\\|\\| 措施执行监控 \\|\\|\\| 调整建议输出 [6/6]"
task_md=f'''---
title: 监控防损措施效果 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 监控防损措施效果 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 零售损耗与防损工作流 |
| 三级Skill | 监控防损措施效果 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby棉朵华东仓储中心防损措施效果监控。防损措施2026-08-01上线，基准期2026-05-01至2026-07-31、监控期2026-08-01至2026-10-31等长3个月。任务链路为评估窗口与口径建立→期间损耗率核算→预警阈值判定→源级效果分档→措施执行监控→调整建议输出。

## 与同波其他题区隔

- 本题是**仓储中心防损措施效果监控**（与同波T2仓储防损措施制定闭环），监控对象为仓储中心6项防损措施；同波T5为门店防损措施效果监控（与T6闭环），监控对象与口径不同。
- 本题只做**效果监控与调整建议**，不重新制定防损措施方案，不执行措施停用或上线操作。
- 核心证据是等长评估窗口、期间损耗率（销货成本分母）、三级预警阈值、5个损耗源分档、6项措施18条执行记录。
- 损耗源为仓储口径：破损损耗/丢失损耗/盘亏损耗/临期报损/样品流出；与门店退换欺诈类损耗源不同。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组四契约（域名「门店与库存」）；`ability_pick=[0,1,2,3,4,5]`。能力串保持原文 `[6/6]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 期间损耗率：基准{pct6(BASE_RATE)}、监控{pct6(MON_RATE)}、改善{pct6(IMPROVE)}；期间损耗合计{float(sum(MONTH_TOTAL.values())):.2f}元=基准{float(BASE_LOSS):.2f}+监控{float(MON_LOSS):.2f}；期间成本合计{float(BASE_COST+MON_COST):.2f}元。
- 损耗记录：{len(LOSS)}条；月×源矩阵{len(MONTHS)}×{len(SOURCES)}={len(MONTHS)*len(SOURCES)}单元格。
- 预警：期间级监控期正常；月度2026-07红色预警、2026-10黄色预警；源级临期报损黄色预警；综合预警等级{OVERALL_WARN}。
- 分档：破损显著有效（{pct6(SRC_IMPROVE['破损损耗'])}）、丢失有效（{pct6(SRC_IMPROVE['丢失损耗'])}）、盘亏一般有效（{pct6(SRC_IMPROVE['盘亏损耗'])}）、样品无效（{pct6(SRC_IMPROVE['样品流出'])}）、临期恶化（{pct6(SRC_IMPROVE['临期报损'])}）。
- 执行：M-05不达标{pct6(EXEC_RATE['M-05'])}、M-03/M-06关注、M-01/M-02/M-04合规；整体加权{pct6(D(TOT_ACT)/D(TOT_PLAN))}；异常{TOT_ABN}次、未执行{TOT_PLAN-TOT_ACT}次。
- 建议：{len(SUG)}条，P1×2（临期恶化排查+M-05执行整改）。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_监控任务书与口径规则.xlsx、附件02_销售成本与库存规模台账.xlsx、附件03_损耗事件与报损台账.xlsx、附件04_防损措施台账.xlsx、附件05_措施执行记录台账.xlsx
- `deliverables/`（1）：仓储防损措施效果监控报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 监控防损措施效果 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 监控防损措施效果

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 零售损耗与防损工作流 |
| 三级Skill | 监控防损措施效果 |
| 场景 | 仓储中心防损措施效果监控：等长评估窗口、期间损耗率、三级预警、源级分档、执行监控、调整建议 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：评估窗口与口径建立、期间损耗率核算、预警阈值判定、源级效果分档、措施执行监控、调整建议输出。
- ability_pick=[0,1,2,3,4,5]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 监控对象：{WAREHOUSE}6项防损措施（M-01~M-06），2026-08-01上线；与同波T2仓储防损措施制定闭环；与同波T5门店防损措施效果监控题区隔（监控对象为门店措施）。
- 评估窗口：基准期2026-05-01至2026-07-31、监控期2026-08-01至2026-10-31，各3个自然月等长。
- 损耗率口径：期间损耗金额合计÷期间销货成本；月度损耗率=当月损耗÷当月成本；不用月度率平均。
- 损耗源：破损损耗/丢失损耗/盘亏损耗/临期报损/样品流出，5类互斥。
- 预警阈值：期间绝对线黄>0.45%红>0.60%；恶化线×1.10/×1.30；月度同绝对线；源级×1.15/×1.35；综合取最高。
- 分档：改善幅度≥50%显著有效、≥30%有效、≥10%一般有效、>-10%无效、≤-10%恶化。
- 执行监控：执行率=实际÷应执行；≥95%合规、≥85%关注、<85%不达标；异常逾期单独计数。

## 与同波题目的实质区隔

本题是“监控防损措施效果”P1题（组四meta），不进入措施制定、损耗原因调查或门店场景。与T2/T6措施制定题相比，本题只评估已上线措施的效果并输出调整建议，不重新设计措施；与T5门店措施监控题相比，本题监控对象为仓储中心措施、损耗源为仓储口径（破损/丢失/盘亏/临期/样品），与门店退换欺诈口径不同。

## 关键数字（stats.json实算）

- 期间损耗率：基准{pct6(BASE_RATE)}、监控{pct6(MON_RATE)}、改善{pct6(IMPROVE)}；闭合差{CLOSURE_DIFFS["period_loss_split"]}。
- 损耗：52条记录；期间损耗合计{float(sum(MONTH_TOTAL.values())):.2f}元=基准{float(BASE_LOSS):.2f}+监控{float(MON_LOSS):.2f}；成本合计{float(BASE_COST+MON_COST):.2f}元。
- 月度损耗率：{pct6(MONTH_RATE['2026-05'])}/{pct6(MONTH_RATE['2026-06'])}/{pct6(MONTH_RATE['2026-07'])}/{pct6(MONTH_RATE['2026-08'])}/{pct6(MONTH_RATE['2026-09'])}/{pct6(MONTH_RATE['2026-10'])}；2026-07红色预警、2026-10黄色预警。
- 分档：破损显著有效、丢失有效、盘亏一般有效、样品无效、临期恶化；分布1/1/1/1/1。
- 预警：期间级监控期正常；源级临期报损黄色预警（倍数{float(SRC_RATIO['临期报损']):.6f}）；综合{OVERALL_WARN}。
- 执行：M-05不达标{pct6(EXEC_RATE['M-05'])}、M-03关注{pct6(EXEC_RATE['M-03'])}、M-06关注{pct6(EXEC_RATE['M-06'])}、其余合规；整体{pct6(D(TOT_ACT)/D(TOT_PLAN))}；异常{TOT_ABN}次、未执行{TOT_PLAN-TOT_ACT}次。
- 建议：{len(SUG)}条；P1={sum(1 for s in SUG if s[7]=="P1")}、P2={sum(1 for s in SUG if s[7]=="P2")}、P3={sum(1 for s in SUG if s[7]=="P3")}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_监控任务书与口径规则.xlsx、附件02_销售成本与库存规模台账.xlsx、附件03_损耗事件与报损台账.xlsx、附件04_防损措施台账.xlsx、附件05_措施执行记录台账.xlsx
- deliverables/：仓储防损措施效果监控报告.xlsx（{len(wb.sheetnames)}表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir=os.path.join(ROOT,"docs","tasks"); os.makedirs(doc_dir,exist_ok=True)
doc_path=os.path.join(doc_dir,f"{TID}.md")
open(doc_path,"w",encoding="utf-8").write(doc_md)

BANNED=['朵'+'芽','Do'+'oya','do'+'oya','乐'+'购'+'优'+'品']
def scan_forbidden():
    hits=[]; paths=[]
    for base,dirs,files in os.walk(PKG):
        dirs[:]=[d for d in dirs if d!='__pycache__']
        for fn in files: paths.append(os.path.join(base,fn))
    if os.path.exists(doc_path): paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith('.xlsx'):
            with zipfile.ZipFile(p) as z:
                text='\n'.join(z.read(n).decode('utf-8','ignore') for n in z.namelist() if n.endswith('.xml'))
        else:
            text=open(p,encoding='utf-8',errors='ignore').read()
        for word in BANNED:
            if word in text: hits.append((os.path.relpath(p,PKG),word))
    return hits
brand_hits=scan_forbidden()
assert not brand_hits,brand_hits

stats=dict(stats_core)
stats.update({
 "tid":TID,"generated_date":TODAY,"go_live":GO_LIVE.isoformat(),"base_period":f"{BASE_START.isoformat()}~{BASE_END.isoformat()}","mon_period":f"{MON_START.isoformat()}~{MON_END.isoformat()}","report_date":REPORT_DATE.isoformat(),
 "record_total":len(LOSS),"month_count":len(MONTHS),"source_count":len(SOURCES),"matrix_cell_count":len(MONTHS)*len(SOURCES),
 "exec_record_total":len(EXEC),"measure_total":len(MEASURES),"suggestion_total":len(SUG),
 "month_record_counts":{m:sum(1 for r in LOSS if r[1][:7]==m) for m in MONTHS},
 "source_record_counts":{s:sum(1 for r in LOSS if r[2]==s) for s in SOURCES},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","overall_warn":OVERALL_WARN,"mon_rate":pct6(MON_RATE),"improve":pct6(IMPROVE),"grades":{s:GRADE[s] for s in SOURCES},"exec_bands":EXEC_BAND},ensure_ascii=False))
