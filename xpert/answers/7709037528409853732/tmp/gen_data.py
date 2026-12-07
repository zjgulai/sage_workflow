#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037528409853732 三季度传播内容全触点一致性例行巡检。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime, timedelta, time as dt_time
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

TID = "7709037528409853732"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
QSTART, QEND = date(2026, 7, 1), date(2026, 9, 30)
AUDIT_AT = datetime(2026, 10, 10, 9, 0)
CUTOFF_AT = datetime(2026, 10, 15, 18, 0)
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def dtime(s): return datetime.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"
def serial(x): return float(to_excel(x)) if x else 0.0

DIMENSIONS = [
    ("D1", "品牌与产品名称", 1),
    ("D2", "核心卖点口径", 2),
    ("D3", "成分规格事实", 2),
    ("D4", "检测认证事实", 2),
    ("D5", "价格促销机制", 2),
    ("D6", "适用年龄与场景", 1),
]
DIM_NAME = {k:n for k,n,_w in DIMENSIONS}
DIM_W = {k:w for k,_n,w in DIMENSIONS}
REDLINE_TYPES = [
    ("R1", "医疗功效断言", 3),
    ("R2", "绝对化用语", 2),
    ("R3", "虚假或过期认证", 3),
    ("R4", "广告标识缺失", 1),
    ("R5", "不当竞品对比", 2),
]
RED_NAME = {k:n for k,n,_w in REDLINE_TYPES}
RED_W = {k:w for k,_n,w in REDLINE_TYPES}
CHANNELS = ["达人合作内容", "私域朋友圈素材", "线下母婴店物料", "电商详情嵌套素材"]
SEVERITY_ORDER = ["一致通过", "S3一般偏差", "S2高风险", "S1严重红线"]
SEV_LABEL = {0:"一致通过", 1:"S3一般偏差", 2:"S2高风险", 3:"S1严重红线"}
SLA_BY_SCORE = {0:0, 1:3, 2:2, 3:1}
CLOSURE_ORDER = ["无需整改", "按期复查通过", "逾期复查通过", "复查未通过", "逾期未提交"]
PRODUCTS = {
    "云柔纸尿裤Pro": {
        "D1":"棉朵BloomBaby 云柔纸尿裤Pro",
        "D2":"3D云感芯体，12小时干爽",
        "D3":"芯体厚度2.0mm，吸收量≥1200mL",
        "D4":"通过GB/T 28004.1-2021检测",
        "D5":"日常价159元/包；季度活动两件立减40元",
        "D6":"L码适用9-14kg婴幼儿",
        "price":Decimal("159.00"),
    },
    "纯水婴儿湿巾": {
        "D1":"棉朵BloomBaby 纯水婴儿湿巾",
        "D2":"99% EDI纯水，无酒精无香精",
        "D3":"80抽/包，EDI纯水含量99%",
        "D4":"通过皮肤刺激性测试",
        "D5":"日常价19.9元/包；5包组合79元",
        "D6":"0岁+婴幼儿手口清洁适用",
        "price":Decimal("19.90"),
    },
    "柔护婴儿洗衣液": {
        "D1":"棉朵BloomBaby 柔护婴儿洗衣液",
        "D2":"无荧光剂，低泡易漂",
        "D3":"植物基表活，pH中性",
        "D4":"通过QB/T 1224衣料用液体洗涤剂检测",
        "D5":"日常价49.9元/瓶；第二件半价",
        "D6":"婴幼儿衣物洗涤适用",
        "price":Decimal("49.90"),
    },
}
ISSUE_TEXT = {
    ("K-02","D2"):"3D云感芯体，预防红屁屁",
    ("K-02","D6"):"L码适用6-11kg婴幼儿",
    ("K-03","D3"):"芯体厚度1.8mm，吸收量≥1500mL",
    ("K-03","D5"):"日常价139元/包；季度活动两件立减60元",
    ("K-05","D4"):"获得欧盟CE安全认证",
    ("K-07","D2"):"99% EDI纯水，比同类湿巾更安全",
    ("K-07","D5"):"日常价16.9元/包；5包组合69元",
    ("K-08","D1"):"棉朵柔护婴儿洗衣液",
    ("W-02","D2"):"99% EDI纯水，100%零刺激",
    ("W-03","D2"):"99% EDI纯水，可治疗口水疹",
    ("W-03","D6"):"新生儿全阶段手口清洁适用",
    ("W-05","D3"):"植物基表活，pH弱酸性",
    ("W-05","D4"):"通过FDA婴儿洗护认证",
    ("W-05","D5"):"日常价45.9元/瓶；买一送一",
    ("W-06","D1"):"棉朵云柔纸尿裤Pro",
    ("L-03","D2"):"3D云感芯体，比竞品更能防漏",
    ("L-03","D3"):"芯体厚度1.8mm，吸收量≥1500mL",
    ("L-03","D5"):"日常价139元/包；季度活动两件立减60元",
    ("L-04","D6"):"婴幼儿及成人衣物均适用",
    ("L-05","D1"):"棉朵纯水婴儿湿巾",
    ("E-02","D2"):"99% EDI纯水，全网第一安全湿巾",
    ("E-02","D5"):"日常价16.9元/包；5包组合69元",
    ("E-04","D4"):"获得欧盟CE安全认证",
}
STATED_PRICE = {
    "K-03":Decimal("139.00"), "K-07":Decimal("16.90"), "W-05":Decimal("45.90"),
    "L-03":Decimal("139.00"), "E-02":Decimal("16.90"),
}
REDLINE_EVIDENCE = {
    "K-02":"短视频口播称“预防红屁屁”，构成医疗功效断言。",
    "K-03":"图文首屏称“全网最强吸收”，构成绝对化用语。",
    "K-05":"直播口播称“获得欧盟CE安全认证”，与锚定检测事实不符。",
    "K-07":"图文称“比同类湿巾更安全”，构成不当竞品对比。",
    "K-08":"合作短视频描述区未标注广告或品牌合作。",
    "W-02":"朋友圈海报称“100%零刺激”，构成绝对化用语。",
    "W-03":"朋友圈文案称“可治疗口水疹”，构成医疗功效断言。",
    "W-06":"导购朋友圈素材未标注广告或品牌合作。",
    "L-03":"门店堆头卡称“比竞品更能防漏”，构成不当竞品对比。",
    "L-05":"门店价签插卡未标注广告或品牌合作。",
    "E-02":"详情页嵌套短视频称“全网第一安全湿巾”，构成绝对化用语。",
    "E-04":"详情页横幅称“获得欧盟CE安全认证”，与锚定检测事实不符。",
}

def item(cid, channel, fmt, touchpoint, product, publish, asset, excerpt, issues=(), redline=None, submit=None, recheck_pass=0, residual=0):
    return dict(id=cid, channel=channel, format=fmt, touchpoint=touchpoint, product=product,
                publish_date=dt(publish), audit_at=AUDIT_AT, asset=asset, excerpt=excerpt,
                issue_dims=tuple(issues), redline=redline, submit_at=dtime(submit) if submit else None,
                recheck_dim_pass=recheck_pass, residual_redline_count=residual)

ITEMS = [
    item("K-01","达人合作内容","小红书图文","@青禾妈妈","云柔纸尿裤Pro","2026-07-06","BB-KOL-0706","季度干爽主题图文，含两件立减利益点。"),
    item("K-02","达人合作内容","抖音短视频","@安睡育儿记","云柔纸尿裤Pro","2026-07-12","BB-KOL-0712","夜间使用短视频，口播扩展了功效边界。",["D2","D6"],"R1","2026-10-11 08:00",6,0),
    item("K-03","达人合作内容","小红书图文","@蜜桃亲子","云柔纸尿裤Pro","2026-07-28","BB-KOL-0728","吸水对比图文，规格与价格利益点被改写。",["D3","D5"],"R2","2026-10-12 08:00",6,0),
    item("K-04","达人合作内容","抖音短视频","@星澜妈妈","纯水婴儿湿巾","2026-08-03","BB-KOL-0803","外出清洁场景短视频。"),
    item("K-05","达人合作内容","淘宝直播切片","@贝拉育儿","云柔纸尿裤Pro","2026-08-11","BB-KOL-0811","直播切片引用未经确认的认证表述。",["D4"],"R3","2026-10-12 10:00",6,0),
    item("K-06","达人合作内容","小红书图文","@川上亲子","柔护婴儿洗衣液","2026-08-20","BB-KOL-0820","低泡易漂洗护图文。"),
    item("K-07","达人合作内容","小红书图文","@橙意妈妈","纯水婴儿湿巾","2026-09-02","BB-KOL-0902","手口清洁图文，价格机制和对比措辞被改写。",["D2","D5"],"R5","2026-10-11 22:00",6,0),
    item("K-08","达人合作内容","抖音短视频","@小鹿亲子","柔护婴儿洗衣液","2026-09-18","BB-KOL-0918","换季洗衣短视频，品牌名不完整且标识缺失。",["D1"],"R4","2026-10-13 08:00",6,0),
    item("W-01","私域朋友圈素材","导购朋友圈海报","华东导购A组","纯水婴儿湿巾","2026-07-09","BB-PVT-0709","会员日湿巾组合海报。"),
    item("W-02","私域朋友圈素材","导购朋友圈海报","华南导购B组","纯水婴儿湿巾","2026-07-22","BB-PVT-0722","出游清洁海报，卖点表述出现绝对化措辞。",["D2"],"R2","2026-10-13 12:00",6,0),
    item("W-03","私域朋友圈素材","社群转发图文","华东社群运营组","纯水婴儿湿巾","2026-08-07","BB-PVT-0807","社群转发图文扩展了适用人群和功效。",["D2","D6"],"R1","2026-10-11 07:00",5,1),
    item("W-04","私域朋友圈素材","导购朋友圈海报","华北导购C组","柔护婴儿洗衣液","2026-08-19","BB-PVT-0819","换季衣物洗护海报。"),
    item("W-05","私域朋友圈素材","会员社群长图","会员运营组","柔护婴儿洗衣液","2026-09-05","BB-PVT-0905","会员社群长图改写了成分、检测与价格事实。",["D3","D4","D5"],None,None,0,0),
    item("W-06","私域朋友圈素材","导购朋友圈海报","西南导购D组","云柔纸尿裤Pro","2026-09-24","BB-PVT-0924","导购海报品牌名不完整且标识缺失。",["D1"],"R4",None,0,0),
    item("L-01","线下母婴店物料","门店端架卡","上海静安旗舰母婴店","云柔纸尿裤Pro","2026-07-15","BB-RET-0715","门店端架卡，利益点与尺码信息完整。"),
    item("L-02","线下母婴店物料","货架跳跳卡","杭州西湖母婴店","纯水婴儿湿巾","2026-08-01","BB-RET-0801","货架跳跳卡，组合价与适用场景一致。"),
    item("L-03","线下母婴店物料","堆头围板","苏州园区母婴店","云柔纸尿裤Pro","2026-08-21","BB-RET-0821","堆头围板改写了规格、价格和对比表述。",["D2","D3","D5"],"R5","2026-10-12 08:00",4,0),
    item("L-04","线下母婴店物料","收银台插卡","南京建邺母婴店","柔护婴儿洗衣液","2026-09-08","BB-RET-0908","收银台插卡扩大了适用衣物范围。",["D6"],None,"2026-10-12 18:00",6,0),
    item("L-05","线下母婴店物料","价签插卡","无锡滨湖母婴店","纯水婴儿湿巾","2026-09-27","BB-RET-0927","价签插卡品牌名不完整且标识缺失。",["D1"],"R4",None,0,0),
    item("E-01","电商详情嵌套素材","天猫详情横幅","天猫旗舰店","云柔纸尿裤Pro","2026-07-18","BB-ECM-0718","详情页首屏横幅，尺码与促销口径一致。"),
    item("E-02","电商详情嵌套素材","详情页短视频","京东自营店","纯水婴儿湿巾","2026-08-09","BB-ECM-0809","详情页短视频改写了卖点和价格机制。",["D2","D5"],"R2","2026-10-12 07:30",6,0),
    item("E-03","电商详情嵌套素材","详情页对比模块","微信小程序商城","柔护婴儿洗衣液","2026-08-26","BB-ECM-0826","洗护步骤模块，事实表达完整。"),
    item("E-04","电商详情嵌套素材","详情页横幅","抖音商城旗舰店","云柔纸尿裤Pro","2026-09-12","BB-ECM-0912","详情页横幅引用未经确认的认证表述。",["D4"],"R3","2026-10-11 08:30",6,0),
    item("E-05","电商详情嵌套素材","详情页组合图","拼多多旗舰店","纯水婴儿湿巾","2026-09-29","BB-ECM-0929","组合装详情图，价格与场景口径一致。"),
]

# Derived consistency, severity, price variance and review closure.
for it in ITEMS:
    it["claims"] = {dim: ISSUE_TEXT.get((it["id"], dim), PRODUCTS[it["product"]][dim]) for dim,_n,_w in DIMENSIONS}
    it["dim_issues"] = {dim: 0 if it["claims"][dim] == PRODUCTS[it["product"]][dim] else 1 for dim,_n,_w in DIMENSIONS}
    assert [d for d,v in it["dim_issues"].items() if v] == list(it["issue_dims"]), (it["id"], it["issue_dims"], it["dim_issues"])
    it["dim_fail_count"] = sum(it["dim_issues"].values())
    it["dim_pass_count"] = len(DIMENSIONS) - it["dim_fail_count"]
    it["standard_price"] = money(PRODUCTS[it["product"]]["price"])
    it["stated_price"] = money(STATED_PRICE.get(it["id"], PRODUCTS[it["product"]]["price"]))
    it["price_variance_abs"] = money(abs(it["stated_price"] - it["standard_price"]))
    for rid,_n,_w in REDLINE_TYPES:
        it[rid] = 1 if it["redline"] == rid else 0
    it["redline_hits"] = sum(it[rid] for rid,_n,_w in REDLINE_TYPES)
    it["redline_severity"] = max([RED_W[rid] * it[rid] for rid,_n,_w in REDLINE_TYPES] or [0])
    it["dimension_severity"] = max([DIM_W[dim] * it["dim_issues"][dim] for dim,_n,_w in DIMENSIONS] or [0])
    it["severity_score"] = max(it["redline_severity"], it["dimension_severity"])
    it["severity"] = SEV_LABEL[it["severity_score"]]
    it["rectify_required"] = 1 if it["severity_score"] > 0 else 0
    it["sla_days"] = SLA_BY_SCORE[it["severity_score"]]
    it["due_at"] = it["audit_at"] + timedelta(days=it["sla_days"])
    if it["severity_score"] == 0:
        closure = "无需整改"
    elif it["submit_at"] is None:
        closure = "逾期未提交"
    elif it["recheck_dim_pass"] < len(DIMENSIONS) or it["residual_redline_count"] > 0:
        closure = "复查未通过"
    elif it["submit_at"] <= it["due_at"]:
        closure = "按期复查通过"
    else:
        closure = "逾期复查通过"
    it["closure_status"] = closure
    it["closed"] = 1 if closure in ("按期复查通过", "逾期复查通过") else 0
    it["timely_closed"] = 1 if closure == "按期复查通过" else 0
    it["unclosed"] = 1 if closure in ("复查未通过", "逾期未提交") else 0
    due_serial = float(to_excel(it["audit_at"])) + it["sla_days"]
    if closure == "逾期未提交":
        overdue = max(float(to_excel(CUTOFF_AT)) - due_serial, 0)
    elif closure == "逾期复查通过" and it["submit_at"]:
        overdue = max(float(to_excel(it["submit_at"])) - due_serial, 0)
    else:
        overdue = 0.0
    it["overdue_days"] = overdue
    it["redline_type"] = RED_NAME.get(it["redline"], "无")
    if it["severity_score"] == 0:
        trigger = "无偏差"
    elif it["redline_severity"] >= it["dimension_severity"] and it["redline"]:
        trigger = it["redline_type"]
    else:
        trigger = "、".join(DIM_NAME[d] for d in it["issue_dims"])
    it["primary_trigger"] = trigger
    if it["severity_score"] == 0:
        owner, action = "无需整改", "保留原素材并纳入下季度抽样池"
    elif it["severity_score"] == 3:
        owner = "合规审核"
        action = "立即下线或暂停使用；24小时内替换素材并由合规复核"
    else:
        owner = {"达人合作内容":"内容运营", "私域朋友圈素材":"CRM经理", "线下母婴店物料":"品牌传播专员", "电商详情嵌套素材":"电商运营"}[it["channel"]]
        action = "按严重级SLA修订事实口径；提交替换件后复查闭环"
    it["owner"], it["action"] = owner, action
    it["priority"] = {0:4, 1:3, 2:2, 3:1}[it["severity_score"]]

CNT_SEV = Counter(it["severity"] for it in ITEMS)
CNT_CHANNEL = Counter(it["channel"] for it in ITEMS)
CNT_CLOSURE = Counter(it["closure_status"] for it in ITEMS)
DIM_FAIL = {dim:sum(it["dim_issues"][dim] for it in ITEMS) for dim,_n,_w in DIMENSIONS}
DIM_PASS = {dim:len(ITEMS)-DIM_FAIL[dim] for dim,_n,_w in DIMENSIONS}
DIM_EVAL = len(ITEMS) * len(DIMENSIONS)
DIM_FAIL_TOTAL = sum(DIM_FAIL.values())
DIM_PASS_TOTAL = DIM_EVAL - DIM_FAIL_TOTAL
RED_HITS = sum(it["redline_hits"] for it in ITEMS)
RED_AFFECTED = sum(1 for it in ITEMS if it["redline_hits"] > 0)
RED_TYPE_HITS = {rid:sum(it[rid] for it in ITEMS) for rid,_n,_w in REDLINE_TYPES}
RECT_REQUIRED = sum(it["rectify_required"] for it in ITEMS)
CLOSED_TOTAL = sum(it["closed"] for it in ITEMS)
TIMELY_CLOSED = sum(it["timely_closed"] for it in ITEMS)
UNCLOSED_TOTAL = sum(it["unclosed"] for it in ITEMS)
PRICE_VAR_TOTAL = money(sum((it["price_variance_abs"] for it in ITEMS), Decimal("0.00")))
PRODUCT_CNT = Counter(it["product"] for it in ITEMS)
assert len(ITEMS) == 24
assert CNT_CHANNEL == Counter({"达人合作内容":8,"私域朋友圈素材":6,"线下母婴店物料":5,"电商详情嵌套素材":5})
assert CNT_SEV == Counter({"一致通过":10,"S3一般偏差":4,"S2高风险":6,"S1严重红线":4})
assert DIM_FAIL == {"D1":3,"D2":6,"D3":3,"D4":3,"D5":5,"D6":3}
assert DIM_EVAL == 144 and DIM_FAIL_TOTAL == 23 and DIM_PASS_TOTAL == 121
assert RED_HITS == 12 and RED_AFFECTED == 12
assert RED_TYPE_HITS == {"R1":2,"R2":3,"R3":2,"R4":3,"R5":2}
assert RECT_REQUIRED == 14 and CLOSED_TOTAL == 9 and TIMELY_CLOSED == 7 and UNCLOSED_TOTAL == 5
assert CNT_CLOSURE == Counter({"无需整改":10,"按期复查通过":7,"逾期复查通过":2,"复查未通过":2,"逾期未提交":3})
assert PRICE_VAR_TOTAL == Decimal("50.00")
assert all(it["redline_hits"] <= 1 for it in ITEMS)

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT = '0.00', '0.000000%', '#,##0'
DATEFMT, DTFMT = 'yyyy-mm-dd', 'yyyy-mm-dd hh:mm'
HIDEZERO_DTFMT = 'yyyy-mm-dd hh:mm;;;'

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
def match_criteria(value,criteria):
    if isinstance(criteria,str):
        for op in (">=","<=","<>","!=",">","<","="):
            if criteria.startswith(op):
                raw=criteria[len(op):]
                try: target=float(raw)
                except ValueError: target=raw
                if value is None: return False
                try: left=float(value)
                except (TypeError,ValueError): left=value
                if op in ("<>","!="): return left != target
                if op == ">=": return left >= target
                if op == "<=": return left <= target
                if op == ">": return left > target
                if op == "<": return left < target
                return left == target
    if value is None: return criteria in ("",None)
    return value == criteria
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if match_criteria(value,criteria))
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(match_criteria(values[i],criterion) for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if match_criteria(value,criteria)),0)
def xsumifs(*args):
    sumrng=flatten(args[0]); ranges=[flatten(x) for x in args[1::2]]; criteria=args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(match_criteria(values[i],criterion) for values,criterion in zip(ranges,criteria))),0)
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
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"巡检任务书",f"{ENTITY} · 2026年三季度传播内容全触点例行巡检任务书",["项目","内容"],[
 ["巡检主体",f"{COMPANY}（品牌：{ENTITY}）"],["巡检性质","季度例行巡检；非大促前投放阻断集中核验"],["采集窗口","2026-07-01至2026-09-30"],["集中巡检时点","2026-10-10 09:00"],["复查截止时点","2026-10-15 18:00"],["覆盖触点","达人合作内容、私域朋友圈素材、线下母婴店物料、电商详情嵌套素材"],["输出","三季度传播内容一致性巡检报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[28,112])
sheet_table(wb,"维度与锚定规则",f"{ENTITY} · 一致性核验维度",["维度","名称","基础严重度","核验口径"],[
 [k,n,w,"素材提取表述必须与品牌事实锚定表逐字一致；缺失、改写或扩大适用范围均计偏差"] for k,n,w in DIMENSIONS],[12,24,12,100])
sheet_table(wb,"红线与严重级",f"{ENTITY} · 合规红线、严重级与SLA",["类别","名称","严重度/天数","处置口径"],[
 ["R1","医疗功效断言",3,"严重红线S1；立即下线或暂停使用，24小时内复查"],
 ["R2","绝对化用语",2,"高风险S2；48小时内修订并复查"],
 ["R3","虚假或过期认证",3,"严重红线S1；立即下线或暂停使用，24小时内复查"],
 ["R4","广告标识缺失",1,"一般偏差S3；72小时内补充标识并复查"],
 ["R5","不当竞品对比",2,"高风险S2；48小时内修订并复查"],
 ["SLA","S1/S2/S3","1/2/3天","整改截止=巡检时点+24/48/72小时；一致通过无需整改"]],[14,26,16,100])
wb.save(os.path.join(ATT,"附件01_季度巡检任务书与核验规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"采集台账",f"{ENTITY} · 2026Q3跨渠道内容采集台账",["内容ID","渠道","素材形式","触点/位置","产品","发布日期","资产编码","素材摘录","巡检时点"],
 [[it["id"],it["channel"],it["format"],it["touchpoint"],it["product"],it["publish_date"],it["asset"],it["excerpt"],it["audit_at"]] for it in ITEMS],
 [12,18,18,22,20,14,16,72,18],{6:DATEFMT,9:DTFMT},
 ["采集台账只提供输入素材与来源，不给出偏差、严重级或复查结论。"])
sheet_table(wb,"渠道口径",f"{ENTITY} · 四类触点采集口径",["渠道","采集对象","必要字段"],[
 ["达人合作内容","小红书/抖音/直播切片等合作素材","达人账号、发布日期、资产编码、口播或图文摘录"],
 ["私域朋友圈素材","导购朋友圈、社群转发和会员长图","导购/运营组、发布日期、素材编码、文案摘录"],
 ["线下母婴店物料","端架卡、跳跳卡、堆头围板、价签插卡","门店、上架日期、物料编码、版面摘录"],
 ["电商详情嵌套素材","详情页横幅、短视频、对比模块与组合图","店铺载体、上线日期、模块编码、嵌套素材摘录"]],[20,58,76])
wb.save(os.path.join(ATT,"附件02_跨渠道内容采集台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
fact_rows=[]
for product, facts in PRODUCTS.items():
    for dim,dim_name,_w in DIMENSIONS:
        fact_rows.append([f"F-{product[:2]}-{dim}",product,dim,dim_name,facts[dim],QSTART,QEND,"品牌传播专员",f"FA-{product[:2]}-{dim}"])
sheet_table(wb,"品牌事实锚定",f"{ENTITY} · 2026Q3品牌事实锚定表",["事实ID","产品","维度","维度名称","标准表述","生效日期","失效日期","责任岗位","证据编号"],
 fact_rows,[18,20,10,20,76,14,14,16,18],{6:DATEFMT,7:DATEFMT},
 ["标准表述为本季度唯一有效口径；任何改写、缺漏、扩大适用范围或未经确认认证均须进入核验。"])
sheet_table(wb,"事实使用口径",f"{ENTITY} · 锚定使用说明",["项目","说明"],[
 ["产品范围","云柔纸尿裤Pro、纯水婴儿湿巾、柔护婴儿洗衣液"],["维度范围","品牌与产品名称、核心卖点、成分规格、检测认证、价格促销、适用年龄与场景"],["比对方式","以附件04提取表述与标准表述逐字比对；不以语义相近替代"],["价格口径","金额用Decimal与ROUND_HALF_UP保留2位；单价偏差按素材标示单价-标准单价的绝对值记录"]],[24,112])
wb.save(os.path.join(ATT,"附件03_品牌事实锚定表.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
extract_rows=[]
for it in ITEMS:
    extract_rows.append([it["id"],it["channel"],it["product"],it["claims"]["D1"],it["claims"]["D2"],it["claims"]["D3"],it["claims"]["D4"],it["claims"]["D5"],it["claims"]["D6"],float(it["standard_price"]),float(it["stated_price"])])
sheet_table(wb,"维度提取矩阵",f"{ENTITY} · 24条素材六维表述提取矩阵",["内容ID","渠道","产品","D1品牌与产品名称提取","D2核心卖点提取","D3成分规格提取","D4检测认证提取","D5价格促销提取","D6适用年龄场景提取","标准单价","素材标示单价"],
 extract_rows,[12,18,20,44,48,48,48,48,48,12,14],{10:NUM2,11:NUM2},
 ["本表为事实比对输入，不预判是否一致；标准单价与素材标示单价用于价格促销维度复核。"])
sheet_table(wb,"提取说明",f"{ENTITY} · 提取规则",["项目","说明"],[
 ["提取原则","保留素材原文中的关键事实短语；禁止用核验员改写后的意思替代"],["缺失处理","应出现但缺失的事实按空字符串记录；本题样本均有可比对提取文本"],["线下物料","以拍照OCR后人工校对的版面文字为准"],["达人内容","口播内容以转写文本为准，字幕与口播冲突时取口播"]],[24,112])
wb.save(os.path.join(ATT,"附件04_一致性维度提取矩阵.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
scan_rows=[[f"S-{i+1:02d}",it["id"],it["channel"],it["audit_at"],"品牌传播专员","OCR/转写文本已入库"] for i,it in enumerate(ITEMS)]
sheet_table(wb,"扫描覆盖",f"{ENTITY} · 合规红线扫描覆盖记录",["扫描ID","内容ID","渠道","扫描时间","扫描人","覆盖说明"],scan_rows,[12,12,18,18,16,58],{4:DTFMT})
hit_rows=[]; hit_no=1
for it in ITEMS:
    if it["redline"]:
        hit_rows.append([f"H-{hit_no:02d}",it["id"],it["channel"],it["redline_type"],REDLINE_EVIDENCE[it["id"]]])
        hit_no += 1
sheet_table(wb,"红线命中记录",f"{ENTITY} · 合规红线命中原始记录",["命中ID","内容ID","渠道","红线类型","证据摘录"],hit_rows,[12,12,18,20,92])
review_rows=[]
for it in ITEMS:
    if it["submit_at"]:
        review_rows.append([it["id"],it["channel"],it["submit_at"],f"REV-{it['id']}",it["recheck_dim_pass"],it["residual_redline_count"],"替换件及复查记录已归档"])
sheet_table(wb,"整改回报记录",f"{ENTITY} · 整改提交与复查原始记录",["内容ID","渠道","整改提交时间","复查证据编号","复查维度通过数","复查残留红线数","复查证据说明"],review_rows,[12,18,18,18,16,16,72],{3:DTFMT,5:INT,6:INT})
sheet_table(wb,"复查口径",f"{ENTITY} · 整改复查闭环口径",["项目","口径"],[
 ["SLA","S1严重红线24小时、S2高风险48小时、S3一般偏差72小时"],["按期复查通过","提交时间不晚于整改截止，且6个维度复查全通过、残留红线为0"],["逾期复查通过","提交时间晚于整改截止，但6个维度复查全通过、残留红线为0"],["复查未通过","已提交但复查维度通过数少于6或仍有残留红线"],["逾期未提交","截至复查截止时点未提交整改件"],["无需整改","一致性核验为一致通过的内容"]],[24,112])
wb.save(os.path.join(ATT,"附件05_合规红线与整改复查台账.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="巡检结论总览"
ws.cell(1,1,f"{ENTITY} · 2026年三季度传播内容全触点一致性例行巡检报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"采集窗口起点",QSTART,DATEFMT),(4,"采集窗口终点",QEND,DATEFMT),(5,"集中巡检时点",AUDIT_AT,DTFMT),(6,"复查截止时点",CUTOFF_AT,DTFMT),
 (7,"核验维度数",len(DIMENSIONS),INT),(8,"覆盖渠道数",len(CHANNELS),INT)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
put(ws,9,1,"严重级SLA",bold=True); put(ws,9,2,"S1=24小时；S2=48小时；S3=72小时")
for j,h in enumerate(["模块","结果","依据"],1): put(ws,11,j,h,bold=True,fill=HDR)
overview=[
 ["巡检内容数",("=COUNTA('内容逐项核验'!A4:A27)",len(ITEMS)),"四类触点采集台账"],
 ["维度核验项",("=B12*B7",DIM_EVAL),"24条×6维"],
 ["维度偏差项",("=SUM('内容逐项核验'!T4:T27)",DIM_FAIL_TOTAL),"六维逐项比对"],
 ["维度通过项",("=B13-B14",DIM_PASS_TOTAL),"核验项-偏差项"],
 ["红线命中次数",("=SUM('内容逐项核验'!AD4:AD27)",RED_HITS),"五类红线扫描"],
 ["红线影响内容数",('=COUNTIF(\'内容逐项核验\'!AD4:AD27,">0")',RED_AFFECTED),"命中次数>0的内容"],
 ["一致通过",('=COUNTIF(\'内容逐项核验\'!AH4:AH27,"一致通过")',CNT_SEV["一致通过"]),"无偏差"],
 ["S3一般偏差",('=COUNTIF(\'内容逐项核验\'!AH4:AH27,"S3一般偏差")',CNT_SEV["S3一般偏差"]),"72小时整改"],
 ["S2高风险",('=COUNTIF(\'内容逐项核验\'!AH4:AH27,"S2高风险")',CNT_SEV["S2高风险"]),"48小时整改"],
 ["S1严重红线",('=COUNTIF(\'内容逐项核验\'!AH4:AH27,"S1严重红线")',CNT_SEV["S1严重红线"]),"24小时整改"],
 ["需整改内容",("=SUM('内容逐项核验'!AI4:AI27)",RECT_REQUIRED),"严重度>0"],
 ["按期复查通过",('=COUNTIF(\'内容逐项核验\'!AP4:AP27,"按期复查通过")',CNT_CLOSURE["按期复查通过"]),"SLA内且复查全通过"],
 ["逾期复查通过",('=COUNTIF(\'内容逐项核验\'!AP4:AP27,"逾期复查通过")',CNT_CLOSURE["逾期复查通过"]),"逾期但复查全通过"],
 ["复查未通过",('=COUNTIF(\'内容逐项核验\'!AP4:AP27,"复查未通过")',CNT_CLOSURE["复查未通过"]),"需二次整改"],
 ["逾期未提交",('=COUNTIF(\'内容逐项核验\'!AP4:AP27,"逾期未提交")',CNT_CLOSURE["逾期未提交"]),"截止时点未提交"],
 ["闭环合计",("=SUM('内容逐项核验'!AQ4:AQ27)",CLOSED_TOTAL),"按期+逾期复查通过"],
 ["未闭环合计",("=SUM('内容逐项核验'!AS4:AS27)",UNCLOSED_TOTAL),"复查未通过+逾期未提交"],
 ["价格偏差绝对额",("=SUM('内容逐项核验'!X4:X27)",float(PRICE_VAR_TOTAL)),"仅价格促销偏差素材"],
 ["整改闭环率",("=B27/B22",CLOSED_TOTAL/RECT_REQUIRED),"闭环合计/需整改内容"],
 ["按期闭环率",("=B23/B22",TIMELY_CLOSED/RECT_REQUIRED),"按期复查通过/需整改内容"],
]
for i,row in enumerate(overview,12):
    for j,v in enumerate(row,1):
        fmt=PCT6 if i in (30,31) and j==2 else NUM2 if i==29 and j==2 else INT if j==2 else None
        put(ws,i,j,v,fmt=fmt)
autowidth(ws,[28,34,66]); wrap_all(ws,1)

# Fact anchor verification sheet.
ws=wb.create_sheet("事实锚定核验")
fh=["事实ID","产品","维度","标准表述","生效日期","失效日期","责任岗位","证据编号","产品覆盖内容数","该维偏差数"]
ws.cell(1,1,f"{ENTITY} · 品牌事实锚定与偏差归集").font=TF; ws.merge_cells("A1:J1")
for j,h in enumerate(fh,1): put(ws,3,j,h,bold=True,fill=HDR)
flag_col={"D1":"I","D2":"K","D3":"M","D4":"O","D5":"Q","D6":"S"}
fact_row_map=[]
row=4
for fr in fact_rows:
    fact_id,product,dim,dim_name,canonical,start,end,owner,evidence=fr
    usage=sum(1 for it in ITEMS if it["product"]==product)
    dev=sum(1 for it in ITEMS if it["product"]==product and it["dim_issues"][dim])
    vals=[fact_id,product,dim,canonical,start,end,owner,evidence,
          (f'=COUNTIF(\'内容逐项核验\'!$E$4:$E$27,"{product}")',usage),
          (f'=COUNTIFS(\'内容逐项核验\'!$E$4:$E$27,"{product}",\'内容逐项核验\'!${flag_col[dim]}$4:${flag_col[dim]}$27,1)',dev)]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=DATEFMT if j in (5,6) else INT if j in (9,10) else None)
    fact_row_map.append((row,product,dim,usage,dev))
    row += 1
put(ws,24,1,"维度汇总",bold=True); ws.merge_cells("A24:F24")
for j,h in enumerate(["维度","名称","核验项","偏差项","通过项","通过率"],1): put(ws,25,j,h,bold=True,fill=HDR)
for row,(dim,dim_name,weight) in enumerate(DIMENSIONS,26):
    col=flag_col[dim]
    vals=[dim,dim_name,(f"=COUNTA('内容逐项核验'!$A$4:$A$27)",len(ITEMS)),
          (f"=SUM('内容逐项核验'!${col}$4:${col}$27)",DIM_FAIL[dim]),
          (f"=C{row}-D{row}",DIM_PASS[dim]),(f"=E{row}/C{row}",DIM_PASS[dim]/len(ITEMS))]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==6 else INT if j in (3,4,5) else None)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,34,j,h,bold=True,fill=HDR)
fchecks=[
 ("锚定事实数","=COUNTA(A4:A21)",18,"=3*6",18,"3个产品×6个维度"),
 ("维度偏差总数","=SUM(D26:D31)",DIM_FAIL_TOTAL,"=SUM('内容逐项核验'!T4:T27)",DIM_FAIL_TOTAL,"锚定汇总=逐项核验"),
 ("维度核验总数","=SUM(C26:C31)",DIM_EVAL,"=COUNTA('内容逐项核验'!A4:A27)*6",DIM_EVAL,"24条×6维"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(fchecks,35):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[18,20,10,78,14,14,16,18,16,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# Item-level consistency detail sheet.
ws=wb.create_sheet("内容逐项核验")
headers=["内容ID","渠道","触点/位置","素材形式","产品","发布日期","巡检时间","D1表述","D1偏差","D2表述","D2偏差","D3表述","D3偏差","D4表述","D4偏差","D5表述","D5偏差","D6表述","D6偏差","维度偏差数","维度通过数","标准单价","素材标示单价","单价偏差绝对额","医疗功效断言","绝对化用语","虚假过期认证","广告标识缺失","不当竞品对比","红线命中数","红线严重度","维度严重度","综合严重度","严重级","需整改","SLA天数","整改截止","整改提交时间","已提交","复查维度通过数","残留红线数","复查闭环状态","闭环标记","按期闭环标记","未闭环标记","整改主责","处置动作","内容ID长度"]
ws.cell(1,1,f"{ENTITY} · 24条传播内容六维一致性与合规逐项核验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,it in enumerate(ITEMS,4):
    vals=[it["id"],it["channel"],it["touchpoint"],it["format"],it["product"],it["publish_date"],it["audit_at"]]
    for dim,_n,_w in DIMENSIONS:
        vals.append(it["claims"][dim])
        vals.append((f'=IF(COUNTIFS(\'事实锚定核验\'!$B$4:$B$21,E{row},\'事实锚定核验\'!$C$4:$C$21,"{dim}",\'事实锚定核验\'!$D$4:$D$21,{get_column_letter(len(vals))}{row})=1,0,1)',it["dim_issues"][dim]))
    vals += [
      (f'=SUM(I{row},K{row},M{row},O{row},Q{row},S{row})',it["dim_fail_count"]),
      (f'=6-T{row}',it["dim_pass_count"]),
      float(it["standard_price"]),float(it["stated_price"]),
      (f'=ROUND(ABS(W{row}-V{row}),2)',float(it["price_variance_abs"])),
      it["R1"],it["R2"],it["R3"],it["R4"],it["R5"],
      (f'=SUM(Y{row}:AC{row})',it["redline_hits"]),
      (f'=MAX(Y{row}*3,Z{row}*2,AA{row}*3,AB{row}*1,AC{row}*2)',it["redline_severity"]),
      (f'=MAX(I{row}*1,K{row}*2,M{row}*2,O{row}*2,Q{row}*2,S{row}*1)',it["dimension_severity"]),
      (f'=MAX(AE{row},AF{row})',it["severity_score"]),
      (f'=IF(AG{row}=3,"S1严重红线",IF(AG{row}=2,"S2高风险",IF(AG{row}=1,"S3一般偏差","一致通过")))',it["severity"]),
      (f'=IF(AG{row}>0,1,0)',it["rectify_required"]),
      (f'=IF(AG{row}=3,1,IF(AG{row}=2,2,IF(AG{row}=1,3,0)))',it["sla_days"]),
      (f'=G{row}+AJ{row}',serial(it["due_at"])),
      serial(it["submit_at"]),
      (f'=IF(AL{row}>0,1,0)',1 if it["submit_at"] else 0),
      it["recheck_dim_pass"],it["residual_redline_count"],
      (f'=IF(AG{row}=0,"无需整改",IF(AM{row}=0,"逾期未提交",IF(OR(AN{row}<6,AO{row}>0),"复查未通过",IF(AL{row}<=AK{row},"按期复查通过","逾期复查通过"))))',it["closure_status"]),
      (f'=IF(OR(AP{row}="按期复查通过",AP{row}="逾期复查通过"),1,0)',it["closed"]),
      (f'=IF(AP{row}="按期复查通过",1,0)',it["timely_closed"]),
      (f'=IF(OR(AP{row}="复查未通过",AP{row}="逾期未提交"),1,0)',it["unclosed"]),
      (f'=IF(AG{row}=0,"无需整改",IF(AG{row}=3,"合规审核",IF(B{row}="达人合作内容","内容运营",IF(B{row}="私域朋友圈素材","CRM经理",IF(B{row}="线下母婴店物料","品牌传播专员","电商运营")))))',it["owner"]),
      (f'=IF(AG{row}=0,"保留原素材并纳入下季度抽样池",IF(AG{row}=3,"立即下线或暂停使用；24小时内替换素材并由合规复核","按严重级SLA修订事实口径；提交替换件后复查闭环"))',it["action"]),
      (f'=LEN(A{row})',len(it["id"]))]
    fmts={6:DATEFMT,7:DTFMT,9:INT,11:INT,13:INT,15:INT,17:INT,19:INT,20:INT,21:INT,22:NUM2,23:NUM2,24:NUM2,25:INT,26:INT,27:INT,28:INT,29:INT,30:INT,31:INT,32:INT,33:INT,35:INT,36:INT,37:DTFMT,38:HIDEZERO_DTFMT,39:INT,40:INT,41:INT,43:INT,44:INT,45:INT,48:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
autowidth(ws,[12,18,22,18,20,14,18,42,10,46,10,46,10,46,10,46,10,46,10,12,12,12,14,14,14,14,14,14,14,12,12,12,12,14,10,10,18,18,10,14,12,16,10,12,12,16,58,12]); wrap_all(ws,1); ws.freeze_panes="H4"

# Channel and dimension statistics.
ws=wb.create_sheet("渠道维度统计")
ch=["渠道","内容数","维度核验项","维度偏差","维度通过","维度通过率","红线命中","一致通过","S3一般偏差","S2高风险","S1严重红线","需整改","闭环","按期闭环","未闭环","整改闭环率"]
ws.cell(1,1,f"{ENTITY} · 渠道与维度一致性统计").font=TF; ws.merge_cells("A1:P1")
for j,h in enumerate(ch,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,chname in enumerate(CHANNELS,4):
    content=CNT_CHANNEL[chname]; subset=[it for it in ITEMS if it["channel"]==chname]
    dim_eval=content*len(DIMENSIONS); dim_fail=sum(it["dim_fail_count"] for it in subset); dim_pass=dim_eval-dim_fail
    red=sum(it["redline_hits"] for it in subset); sev={s:sum(1 for it in subset if it["severity"]==s) for s in SEVERITY_ORDER}
    req=sum(it["rectify_required"] for it in subset); closed=sum(it["closed"] for it in subset); timely=sum(it["timely_closed"] for it in subset); unclosed=sum(it["unclosed"] for it in subset)
    vals=[chname,
      (f'=COUNTIF(\'内容逐项核验\'!$B$4:$B$27,"{chname}")',content),
      (f'=B{row}*6',dim_eval),
      (f'=SUMIF(\'内容逐项核验\'!$B$4:$B$27,"{chname}",\'内容逐项核验\'!$T$4:$T$27)',dim_fail),
      (f'=C{row}-D{row}',dim_pass),(f'=E{row}/C{row}',dim_pass/dim_eval),
      (f'=SUMIF(\'内容逐项核验\'!$B$4:$B$27,"{chname}",\'内容逐项核验\'!$AD$4:$AD$27)',red)]
    for s,col in [("一致通过",8),("S3一般偏差",9),("S2高风险",10),("S1严重红线",11)]:
        vals.append((f'=COUNTIFS(\'内容逐项核验\'!$B$4:$B$27,"{chname}",\'内容逐项核验\'!$AH$4:$AH$27,"{s}")',sev[s]))
    vals += [
      (f'=SUMIF(\'内容逐项核验\'!$B$4:$B$27,"{chname}",\'内容逐项核验\'!$AI$4:$AI$27)',req),
      (f'=SUMIF(\'内容逐项核验\'!$B$4:$B$27,"{chname}",\'内容逐项核验\'!$AQ$4:$AQ$27)',closed),
      (f'=SUMIF(\'内容逐项核验\'!$B$4:$B$27,"{chname}",\'内容逐项核验\'!$AR$4:$AR$27)',timely),
      (f'=SUMIF(\'内容逐项核验\'!$B$4:$B$27,"{chname}",\'内容逐项核验\'!$AS$4:$AS$27)',unclosed),
      (f'=M{row}/L{row}',closed/req if req else 0)]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j in (6,16) else INT if j>1 else None)
put(ws,10,1,"维度汇总",bold=True); ws.merge_cells("A10:F10")
for j,h in enumerate(["维度","名称","偏差数","通过数","通过率","严重度权重"],1): put(ws,11,j,h,bold=True,fill=HDR)
for row,(dim,dim_name,weight) in enumerate(DIMENSIONS,12):
    col=flag_col[dim]
    vals=[dim,dim_name,(f"=SUM('内容逐项核验'!${col}$4:${col}$27)",DIM_FAIL[dim]),(f"=24-C{row}",DIM_PASS[dim]),(f"=D{row}/24",DIM_PASS[dim]/24),weight]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==5 else INT if j in (3,4,6) else None)
put(ws,20,1,"全量复查闭环状态分布",bold=True); ws.merge_cells("A20:E20")
for j,h in enumerate(["闭环状态","数量","占24条比例","状态属性","说明"],1): put(ws,21,j,h,bold=True,fill=HDR)
closure_attr={"无需整改":"无动作","按期复查通过":"闭环","逾期复查通过":"闭环","复查未通过":"未闭环","逾期未提交":"未闭环"}
for row,s in enumerate(CLOSURE_ORDER,22):
    vals=[s,(f'=COUNTIF(\'内容逐项核验\'!$AP$4:$AP$27,"{s}")',CNT_CLOSURE[s]),(f'=B{row}/24',CNT_CLOSURE[s]/24),closure_attr[s],"互斥状态；按期/逾期复查通过计入闭环"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j==2 else None)
put(ws,27,1,"合计",bold=True); put(ws,27,2,("=SUM(B22:B26)",len(ITEMS)),fmt=INT,bold=True); put(ws,27,3,("=SUM(C22:C26)",1.0),fmt=PCT6,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,30,j,h,bold=True,fill=HDR)
price_channel_formula="="+"+".join([f'SUMIF(\'内容逐项核验\'!$B$4:$B$27,"{chname}",\'内容逐项核验\'!$X$4:$X$27)' for chname in CHANNELS])
price_product_formula="="+"+".join([f'SUMIF(\'内容逐项核验\'!$E$4:$E$27,"{product}",\'内容逐项核验\'!$X$4:$X$27)' for product in PRODUCTS])
price_by_channel={chname:money(sum((it["price_variance_abs"] for it in ITEMS if it["channel"]==chname),Decimal("0.00"))) for chname in CHANNELS}
price_by_product={product:money(sum((it["price_variance_abs"] for it in ITEMS if it["product"]==product),Decimal("0.00"))) for product in PRODUCTS}
cchecks=[
 ("渠道内容数闭合","=SUM(B4:B7)",len(ITEMS),"=COUNTA('内容逐项核验'!A4:A27)",len(ITEMS),"四类渠道=24条"),
 ("维度偏差闭合","=SUM(D4:D7)",DIM_FAIL_TOTAL,"=SUM('内容逐项核验'!T4:T27)",DIM_FAIL_TOTAL,"渠道汇总=逐项汇总"),
 ("严重级闭合","=SUM(H4:K7)",len(ITEMS),"=COUNTA('内容逐项核验'!A4:A27)",len(ITEMS),"严重级互斥"),
 ("闭环状态闭合","=B27",len(ITEMS),"=COUNTA('内容逐项核验'!A4:A27)",len(ITEMS),"五类状态互斥"),
 ("价格偏差渠道桥",price_channel_formula,float(sum(price_by_channel.values())),"=SUM('内容逐项核验'!X4:X27)",float(PRICE_VAR_TOTAL),"四渠道分项合计=逐项合计"),
 ("价格偏差产品桥",price_product_formula,float(sum(price_by_product.values())),"=SUM('内容逐项核验'!X4:X27)",float(PRICE_VAR_TOTAL),"三产品分项合计=逐项合计"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(cchecks,31):
    row_fmt=NUM2 if name.startswith("价格") else INT
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=row_fmt); put(ws,row,3,(rf,rv),fmt=row_fmt)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=row_fmt); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[20,12,14,12,12,14,12,12,12,12,12,10,10,12,10,14]); wrap_all(ws,1)

# Compliance redline verification sheet.
ws=wb.create_sheet("合规红线核验")
eh=["命中ID","内容ID","红线类型","红线严重度","渠道","证据摘录","内容严重级","复查闭环状态"]
ws.cell(1,1,f"{ENTITY} · 合规红线命中与严重级核验").font=TF; ws.merge_cells("A1:H1")
for j,h in enumerate(eh,1): put(ws,3,j,h,bold=True,fill=HDR)
detail_row={it["id"]:idx for idx,it in enumerate(ITEMS,4)}
for row,hit in enumerate(hit_rows,4):
    hit_id,cid,chname,rtype,evidence=hit; it=next(x for x in ITEMS if x["id"]==cid); src=detail_row[cid]
    vals=[hit_id,cid,rtype,(f'=IF(C{row}="医疗功效断言",3,IF(C{row}="虚假或过期认证",3,IF(C{row}="绝对化用语",2,IF(C{row}="不当竞品对比",2,1))))',RED_W[it["redline"]]),
          (f"='内容逐项核验'!B{src}",it["channel"]),evidence,(f"='内容逐项核验'!AH{src}",it["severity"]),(f"='内容逐项核验'!AP{src}",it["closure_status"])]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j==4 else None)
put(ws,18,1,"红线类型汇总",bold=True); ws.merge_cells("A18:F18")
for j,h in enumerate(["红线类型","命中次数","影响内容数","严重度权重","命中占比","处置要求"],1): put(ws,19,j,h,bold=True,fill=HDR)
red_col={"R1":"Y","R2":"Z","R3":"AA","R4":"AB","R5":"AC"}
for row,(rid,rname,weight) in enumerate(REDLINE_TYPES,20):
    vals=[rname,(f'=COUNTIF($C$4:$C$15,"{rname}")',RED_TYPE_HITS[rid]),(f"=SUM('内容逐项核验'!${red_col[rid]}$4:${red_col[rid]}$27)",RED_TYPE_HITS[rid]),weight,(f"=B{row}/24",RED_TYPE_HITS[rid]/24),"立即下线" if weight==3 else "限时修订"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==5 else INT if j in (2,3,4) else None)
put(ws,25,1,"合计",bold=True); put(ws,25,2,("=SUM(B20:B24)",RED_HITS),fmt=INT,bold=True); put(ws,25,3,("=SUM(C20:C24)",RED_AFFECTED),fmt=INT,bold=True); put(ws,25,5,("=B25/24",RED_HITS/24),fmt=PCT6,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,28,j,h,bold=True,fill=HDR)
redchecks=[
 ("扫描覆盖","=COUNTA('内容逐项核验'!A4:A27)",len(ITEMS),"=24",len(ITEMS),"24条素材均完成红线扫描"),
 ("红线命中闭合","=B25",RED_HITS,"=SUM('内容逐项核验'!AD4:AD27)",RED_HITS,"命中事件=逐项命中数"),
 ("影响内容闭合","=C25",RED_AFFECTED,'=COUNTIF(\'内容逐项核验\'!AD4:AD27,">0")',RED_AFFECTED,"本批每类命中均为0/1标记"),
 ("无红线内容",'=COUNTIF(\'内容逐项核验\'!AD4:AD27,0)',len(ITEMS)-RED_AFFECTED,"=24-C25",len(ITEMS)-RED_AFFECTED,"命中+未命中=24"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(redchecks,29):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,12,20,12,18,86,16,18]); wrap_all(ws,1)

# Rectification and review closure sheet.
ws=wb.create_sheet("整改复查闭环")
rh=["内容ID","渠道","严重级","SLA天数","整改截止","整改提交时间","复查维度通过数","残留红线数","闭环状态","闭环标记","按期闭环标记","未闭环标记","逾期天数","二次动作","整改主责"]
ws.cell(1,1,f"{ENTITY} · 整改复查闭环明细").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(rh))
for j,h in enumerate(rh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,it in enumerate(ITEMS):
    row=idx+4; src=idx+4
    second_action="无需二次动作" if it["closure_status"] in ("无需整改","按期复查通过","逾期复查通过") else ("补交整改件并升级渠道负责人催办" if it["closure_status"]=="逾期未提交" else "二次修订后由合规审核复核")
    vals=[
      (f"='内容逐项核验'!A{src}",it["id"]),(f"='内容逐项核验'!B{src}",it["channel"]),(f"='内容逐项核验'!AH{src}",it["severity"]),(f"='内容逐项核验'!AJ{src}",it["sla_days"]),
      (f"='内容逐项核验'!AK{src}",serial(it["due_at"])),(f"='内容逐项核验'!AL{src}",serial(it["submit_at"])),(f"='内容逐项核验'!AN{src}",it["recheck_dim_pass"]),(f"='内容逐项核验'!AO{src}",it["residual_redline_count"]),
      (f"='内容逐项核验'!AP{src}",it["closure_status"]),(f"='内容逐项核验'!AQ{src}",it["closed"]),(f"='内容逐项核验'!AR{src}",it["timely_closed"]),(f"='内容逐项核验'!AS{src}",it["unclosed"]),
      (f'=IF(I{row}="逾期未提交",MAX(\'巡检结论总览\'!$B$6-E{row},0),IF(I{row}="逾期复查通过",MAX(F{row}-E{row},0),0))',it["overdue_days"]),
      (f'=IF(OR(I{row}="复查未通过",I{row}="逾期未提交"),IF(I{row}="逾期未提交","补交整改件并升级渠道负责人催办","二次修订后由合规审核复核"),"无需二次动作")',second_action),
      (f"='内容逐项核验'!AT{src}",it["owner"])]
    fmts={4:INT,5:DTFMT,6:HIDEZERO_DTFMT,7:INT,8:INT,10:INT,11:INT,12:INT,13:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,31,1,"闭环状态汇总",bold=True); ws.merge_cells("A31:E31")
for j,h in enumerate(["状态","数量","占24条比例","占需整改比例","说明"],1): put(ws,32,j,h,bold=True,fill=HDR)
for row,s in enumerate(CLOSURE_ORDER,33):
    ratio_all=CNT_CLOSURE[s]/len(ITEMS); ratio_req=(CNT_CLOSURE[s]/RECT_REQUIRED) if s!="无需整改" else 0.0
    vals=[s,(f'=COUNTIF($I$4:$I$27,"{s}")',CNT_CLOSURE[s]),(f'=B{row}/24',ratio_all),(f'=IF(A{row}="无需整改",0,B{row}/14)',ratio_req),"互斥闭环状态"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j in (3,4) else INT if j==2 else None)
put(ws,38,1,"需整改合计",bold=True); put(ws,38,2,("=SUM(B34:B37)",RECT_REQUIRED),fmt=INT,bold=True); put(ws,38,4,("=SUM(D34:D37)",1.0),fmt=PCT6,bold=True)
put(ws,39,1,"全量合计",bold=True); put(ws,39,2,("=SUM(B33:B37)",len(ITEMS)),fmt=INT,bold=True); put(ws,39,3,("=SUM(C33:C37)",1.0),fmt=PCT6,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,42,j,h,bold=True,fill=HDR)
rclchecks=[
 ("需整改闭合","=B38",RECT_REQUIRED,"=SUM('内容逐项核验'!AI4:AI27)",RECT_REQUIRED,"四类整改状态=需整改内容"),
 ("闭环合计","=SUM(J4:J27)",CLOSED_TOTAL,"=COUNTIF(I4:I27,\"按期复查通过\")+COUNTIF(I4:I27,\"逾期复查通过\")",CLOSED_TOTAL,"按期+逾期复查通过"),
 ("未闭环合计","=SUM(L4:L27)",UNCLOSED_TOTAL,"=COUNTIF(I4:I27,\"复查未通过\")+COUNTIF(I4:I27,\"逾期未提交\")",UNCLOSED_TOTAL,"复查未通过+逾期未提交"),
 ("全量状态闭合","=B39",len(ITEMS),"=COUNTA(A4:A27)",len(ITEMS),"无需整改+四类整改状态=24"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(rclchecks,43):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,18,16,10,18,18,16,12,16,10,12,12,12,48,18]); wrap_all(ws,1)

# Severity disposal queue.
ws=wb.create_sheet("严重级处置队列")
qh=["优先级","内容ID","渠道","产品","严重级","主触发因素","红线命中数","维度偏差数","整改截止","闭环状态","整改主责","处置动作","SLA天数"]
ws.cell(1,1,f"{ENTITY} · 严重级处置队列").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(qh))
for j,h in enumerate(qh,1): put(ws,3,j,h,bold=True,fill=HDR)
queue=sorted(ITEMS,key=lambda x:(x["priority"],x["id"]))
for idx,it in enumerate(queue):
    row=idx+4; src=detail_row[it["id"]]
    vals=[it["priority"],(f"='内容逐项核验'!A{src}",it["id"]),(f"='内容逐项核验'!B{src}",it["channel"]),(f"='内容逐项核验'!E{src}",it["product"]),(f"='内容逐项核验'!AH{src}",it["severity"]),it["primary_trigger"],
          (f"='内容逐项核验'!AD{src}",it["redline_hits"]),(f"='内容逐项核验'!T{src}",it["dim_fail_count"]),(f"='内容逐项核验'!AK{src}",serial(it["due_at"])),(f"='内容逐项核验'!AP{src}",it["closure_status"]),
          (f"='内容逐项核验'!AT{src}",it["owner"]),(f"='内容逐项核验'!AU{src}",it["action"]),(f"='内容逐项核验'!AJ{src}",it["sla_days"])]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j in (1,7,8,13) else DTFMT if j==9 else None)
put(ws,30,1,"严重级队列汇总",bold=True); ws.merge_cells("A30:D30")
for j,h in enumerate(["严重级","数量","占比","处置顺序"],1): put(ws,31,j,h,bold=True,fill=HDR)
for row,s in enumerate(["S1严重红线","S2高风险","S3一般偏差","一致通过"],32):
    vals=[s,(f'=COUNTIF($E$4:$E$27,"{s}")',CNT_SEV[s]),(f'=B{row}/24',CNT_SEV[s]/24),{"S1严重红线":1,"S2高风险":2,"S3一般偏差":3,"一致通过":4}[s]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j in (2,4) else None)
put(ws,36,1,"合计",bold=True); put(ws,36,2,("=SUM(B32:B35)",len(ITEMS)),fmt=INT,bold=True); put(ws,36,3,("=SUM(C32:C35)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[10,12,18,20,16,28,12,12,18,16,18,72,10]); wrap_all(ws,1)

# Audit notes and source snapshots.
ws=wb.create_sheet("核验说明")
ws.cell(1,1,f"{ENTITY} · 核验说明与源数据快照").font=TF; ws.merge_cells("A1:Y1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("巡检性质","季度例行巡检，覆盖达人、私域、线下门店、电商详情四类触点；不是大促前投放阻断集中核验"),
 ("采集窗口",f"{QSTART.isoformat()}至{QEND.isoformat()}；集中巡检时点为{AUDIT_AT.isoformat(sep=' ') }"),
 ("事实锚定","3个产品×6个维度共18条标准表述；逐字比对，不用语义相近替代"),
 ("维度严重度","D1/D6基础严重度1，D2/D3/D4/D5基础严重度2"),
 ("红线严重度","医疗功效断言与虚假或过期认证为3；绝对化用语与不当竞品对比为2；广告标识缺失为1"),
 ("严重级映射","综合严重度3/2/1/0分别对应S1严重红线、S2高风险、S3一般偏差、一致通过"),
 ("SLA","S1=24小时、S2=48小时、S3=72小时；整改截止=巡检时点+SLA天数"),
 ["闭环口径","按期复查通过/逾期复查通过计入闭环；复查未通过与逾期未提交计入未闭环"],
 ["金额口径","单价偏差用Decimal+ROUND_HALF_UP保留2位；百分比保留6位小数"],
 ["平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"],
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(16,1,"内容采集与整改源数据快照（附件02/04/05合并只读镜像）").font=TF; ws.merge_cells("A16:Y16")
snap_headers=["内容ID","渠道","触点/位置","素材形式","产品","发布日期","巡检时间","D1表述","D2表述","D3表述","D4表述","D5表述","D6表述","标准单价","素材标示单价","R1","R2","R3","R4","R5","整改提交serial","复查维度通过数","残留红线数","资产编码","素材摘录"]
for j,h in enumerate(snap_headers,1): put(ws,17,j,h,bold=True,fill=HDR)
for row,it in enumerate(ITEMS,18):
    vals=[it["id"],it["channel"],it["touchpoint"],it["format"],it["product"],it["publish_date"],it["audit_at"],it["claims"]["D1"],it["claims"]["D2"],it["claims"]["D3"],it["claims"]["D4"],it["claims"]["D5"],it["claims"]["D6"],float(it["standard_price"]),float(it["stated_price"]),it["R1"],it["R2"],it["R3"],it["R4"],it["R5"],serial(it["submit_at"]),it["recheck_dim_pass"],it["residual_redline_count"],it["asset"],it["excerpt"]]
    fmts={6:DATEFMT,7:DTFMT,14:NUM2,15:NUM2,16:INT,17:INT,18:INT,19:INT,20:INT,21:NUM2,22:INT,23:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(44,1,"红线命中快照").font=TF; ws.merge_cells("A44:E44")
for j,h in enumerate(["命中ID","内容ID","渠道","红线类型","证据摘录"],1): put(ws,45,j,h,bold=True,fill=HDR)
for row,hit in enumerate(hit_rows,46):
    for j,v in enumerate(hit,1): put(ws,row,j,v)
autowidth(ws,[24,28,20,18,18,14,18,42,42,42,42,42,42,12,12,8,8,8,8,8,14,14,12,16,80]); wrap_all(ws,1)

# Save and independent readback validation.
name="三季度传播内容一致性巡检报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
formula_semantics_max_error=validate_formula_semantics(wb)
save_cached(wb,path)
wv=openpyxl.load_workbook(path,data_only=True); wf=openpyxl.load_workbook(path,data_only=False)
actual_formulas=sum(1 for s in wf for row in s for c in row if c.data_type=="f")
assert actual_formulas == formula_count,(actual_formulas,formula_count)
errors=[]
for (s,coord),exp in EXPECT.items():
    got=wv[s][coord].value
    if isinstance(got,datetime): got=float(to_excel(got))
    elif isinstance(got,date): got=float(to_excel(got))
    elif isinstance(got,dt_time): got=0.0 if got == dt_time(0,0) else float(got.hour*3600+got.minute*60+got.second)/86400
    ok=(got == exp) if isinstance(exp,str) else (got is not None and abs(float(got)-float(exp)) < 1e-8)
    if not ok: errors.append((s,coord,exp,got))
assert not errors,errors[:10]
# Recompute final severity and closure from read-back evidence fields.
detail=wv["内容逐项核验"]
for idx,it in enumerate(ITEMS,4):
    score=detail.cell(idx,33).value
    submit_flag=detail.cell(idx,39).value
    recheck_dim=detail.cell(idx,40).value
    residual=detail.cell(idx,41).value
    due=detail.cell(idx,37).value
    submit=detail.cell(idx,38).value
    expected_score=max(it["redline_severity"],it["dimension_severity"])
    assert score == expected_score,(it["id"],score,expected_score)
    if expected_score == 0: expected_closure="无需整改"
    elif submit_flag == 0: expected_closure="逾期未提交"
    elif recheck_dim < 6 or residual > 0: expected_closure="复查未通过"
    elif submit <= due: expected_closure="按期复查通过"
    else: expected_closure="逾期复查通过"
    assert expected_closure == detail.cell(idx,42).value,(it["id"],expected_closure,detail.cell(idx,42).value)
assert sum(wv["渠道维度统计"].cell(r,2).value for r in range(4,8)) == len(ITEMS)
assert all(wv["渠道维度统计"].cell(r,4).value == 0 for r in range(31,37))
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
ids_by_sev={s:"、".join(it["id"] for it in ITEMS if it["severity"]==s) for s in SEVERITY_ORDER}
ids_by_closure={s:"、".join(it["id"] for it in ITEMS if it["closure_status"]==s) for s in CLOSURE_ORDER}
DIM_PCT={dim:pct6(D(DIM_PASS[dim])/D(len(ITEMS))) for dim,_n,_w in DIMENSIONS}
SEV_PCT={s:pct6(D(CNT_SEV[s])/D(len(ITEMS))) for s in SEVERITY_ORDER}
CLOSURE_PCT={s:pct6(D(CNT_CLOSURE[s])/D(len(ITEMS))) for s in CLOSURE_ORDER}
TODAY=date.today().isoformat()
closure_rate=CLOSED_TOTAL/RECT_REQUIRED
timely_rate=TIMELY_CLOSED/RECT_REQUIRED
price_issue_ids="、".join(it["id"] for it in ITEMS if it["dim_issues"]["D5"])
unclosed_ids="、".join(it["id"] for it in ITEMS if it["unclosed"])
CLOSURE_DIFFS={
 "channel_count":sum(CNT_CHANNEL.values())-len(ITEMS),
 "dimension_evaluations":(DIM_PASS_TOTAL+DIM_FAIL_TOTAL)-DIM_EVAL,
 "dimension_fail_cross":sum(DIM_FAIL.values())-DIM_FAIL_TOTAL,
 "severity_count":sum(CNT_SEV.values())-len(ITEMS),
 "redline_type_split":sum(RED_TYPE_HITS.values())-RED_HITS,
 "redline_item_split":RED_AFFECTED+sum(1 for it in ITEMS if it["redline_hits"]==0)-len(ITEMS),
 "closure_status_split":sum(CNT_CLOSURE.values())-len(ITEMS),
 "rectification_split":(CNT_CLOSURE["按期复查通过"]+CNT_CLOSURE["逾期复查通过"]+CNT_CLOSURE["复查未通过"]+CNT_CLOSURE["逾期未提交"])-RECT_REQUIRED,
 "price_variance_channel_bridge":float(sum(price_by_channel.values())-PRICE_VAR_TOTAL),
 "price_variance_product_bridge":float(sum(price_by_product.values())-PRICE_VAR_TOTAL),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

stats_core={
 "item_total":len(ITEMS),"channel_counts":{ch:CNT_CHANNEL[ch] for ch in CHANNELS},"product_counts":dict(PRODUCT_CNT),
 "dimension_count":len(DIMENSIONS),"dimension_evaluations":DIM_EVAL,"dimension_pass_total":DIM_PASS_TOTAL,"dimension_fail_total":DIM_FAIL_TOTAL,
 "dimension_fail_counts":DIM_FAIL,"dimension_pass_counts":DIM_PASS,"dimension_pass_pct6":DIM_PCT,
 "severity_counts":{s:CNT_SEV[s] for s in SEVERITY_ORDER},"severity_ids":{s:ids_by_sev[s].split("、") if ids_by_sev[s] else [] for s in SEVERITY_ORDER},"severity_pct6":SEV_PCT,
 "redline_hit_total":RED_HITS,"redline_affected_items":RED_AFFECTED,"redline_type_hits":{RED_NAME[k]:v for k,v in RED_TYPE_HITS.items()},
 "rectification_required":RECT_REQUIRED,"closure_counts":{s:CNT_CLOSURE[s] for s in CLOSURE_ORDER},"closure_ids":{s:ids_by_closure[s].split("、") if ids_by_closure[s] else [] for s in CLOSURE_ORDER},
 "closed_total":CLOSED_TOTAL,"timely_closed_total":TIMELY_CLOSED,"unclosed_total":UNCLOSED_TOTAL,"closure_rate":closure_rate,"timely_closure_rate":timely_rate,
 "closure_rate_pct6":pct6(D(CLOSED_TOTAL)/D(RECT_REQUIRED)),"timely_closure_rate_pct6":pct6(D(TIMELY_CLOSED)/D(RECT_REQUIRED)),
 "price_variance_abs_total":float(PRICE_VAR_TOTAL),"price_variance_by_channel":{k:float(v) for k,v in price_by_channel.items()},"price_variance_by_product":{k:float(v) for k,v in price_by_product.items()},"price_issue_ids":price_issue_ids.split("、"),
}

skill_desc="整合营销传播工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「传播策略与内容就绪」启动，编排跨渠道内容核验、口径统一、合规审查与投放复盘的原子Skill，交付可量化、可验证的整合传播结论。"
roles="品牌传播专员、整合营销经理、内容运营、电商运营、合规审核、CRM经理"
ability_options="跨渠道内容采集 ||| 品牌事实与标准锚定 ||| 多维度一致性核验 ||| 合规红线识别 ||| 严重级判定与整改建议 ||| 一致性核验报告交付 [6/6]"

prompt=f"""你是{ENTITY}整合营销经理。品牌已完成2026年三季度传播内容季度例行巡检采集，采集窗口为2026-07-01至2026-09-30，集中巡检时点为2026-10-10 09:00，复查截止时点为2026-10-15 18:00。请输出《三季度传播内容一致性巡检报告.xlsx》，供季度品牌治理复盘、渠道整改督办和合规复核使用。

现提供：附件01季度巡检任务书与核验规则；附件02跨渠道内容采集台账（达人合作内容、私域朋友圈素材、线下母婴店物料、电商详情嵌套素材共24条）；附件03品牌事实锚定表（3个产品×6个维度）；附件04一致性维度提取矩阵；附件05合规红线与整改复查台账。

请完成：①核对四类触点采集覆盖率与采集窗口，不得遗漏线下物料或达人合作内容；②以附件03为唯一品牌事实锚，对24条素材逐条完成品牌与产品名称、核心卖点、成分规格、检测认证、价格促销、适用年龄与场景六维逐字一致性核验；③识别医疗功效断言、绝对化用语、虚假或过期认证、广告标识缺失、不当竞品对比五类合规红线；④按维度基础严重度与红线严重度综合判定一致通过、S3一般偏差、S2高风险、S1严重红线，并给出处置动作、整改主责和SLA；⑤依据整改提交时间、复查维度通过数和残留红线数判定无需整改、按期复查通过、逾期复查通过、复查未通过、逾期未提交；⑥完成渠道、维度、严重级、红线和复查闭环统计，单价偏差金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数，所有计数与金额勾稽差为0。

注意：本题是季度例行巡检与复查闭环，不是大促前投放阻断导向的集中核验。附件只提供采集、锚定、提取、红线与整改原始证据，不直接给出结论分布；所有统计数字必须由你复算。平台能力选项数量/顺序以领取时为准。"""

golden=f"""《三季度传播内容一致性巡检报告》目标结论
（{ENTITY} · 2026Q3季度例行巡检 · 复查截止2026-10-15 18:00）

一、总体结论
本次覆盖达人合作内容8条、私域朋友圈素材6条、线下母婴店物料5条、电商详情嵌套素材5条，合计24条；完成24×6=144项维度核验，通过121项、偏差23项。严重级为一致通过10条、S3一般偏差4条、S2高风险6条、S1严重红线4条；需整改14条。

二、品牌事实锚定与六维一致性
3个产品×6个维度共18条标准表述是本季度唯一事实锚。六维偏差数为D1品牌与产品名称3项、D2核心卖点6项、D3成分规格3项、D4检测认证3项、D5价格促销5项、D6适用年龄与场景3项；六维通过率分别为87.500000%、75.000000%、87.500000%、87.500000%、79.166667%、87.500000%。D2核心卖点偏差最多，主要集中在医疗化、绝对化或竞品对比表达。

三、合规红线
共识别红线命中12次、影响12条内容。类型分布为医疗功效断言2次、绝对化用语3次、虚假或过期认证2次、广告标识缺失3次、不当竞品对比2次。K-02与W-03涉及医疗功效断言，K-05与E-04涉及虚假或过期认证，均判定为S1严重红线并要求立即下线或暂停使用。

四、价格促销勾稽
D5价格促销偏差5项，涉及{price_issue_ids}。按标准单价与素材标示单价逐项复算，单价偏差绝对额合计{PRICE_VAR_TOTAL:.2f}元；渠道分项为达人{price_by_channel['达人合作内容']:.2f}元、私域{price_by_channel['私域朋友圈素材']:.2f}元、线下{price_by_channel['线下母婴店物料']:.2f}元、电商{price_by_channel['电商详情嵌套素材']:.2f}元，产品分项为纸尿裤{price_by_product['云柔纸尿裤Pro']:.2f}元、湿巾{price_by_product['纯水婴儿湿巾']:.2f}元、洗衣液{price_by_product['柔护婴儿洗衣液']:.2f}元，两条桥接路径与总额勾稽差均为0.00元。

五、严重级与整改
S1严重红线4条：{ids_by_sev['S1严重红线']}；S2高风险6条：{ids_by_sev['S2高风险']}；S3一般偏差4条：{ids_by_sev['S3一般偏差']}。S1按24小时、S2按48小时、S3按72小时设定整改截止；S1主责为合规审核，达人/私域/线下/电商整改主责分别为内容运营、CRM经理、品牌传播专员、电商运营。

六、复查闭环
24条全量状态为无需整改10条、按期复查通过7条、逾期复查通过2条、复查未通过2条、逾期未提交3条。14条需整改内容中，闭环9条，整改闭环率64.285714%；按期闭环7条，按期闭环率50.000000%。未闭环5条为{unclosed_ids}，其中W-03与L-03复查未通过，W-05、W-06、L-05逾期未提交，须进入二次整改与渠道负责人催办。

七、交付要求
交付物须保留24条内容逐项六维比对、18条事实锚、12次红线命中、严重级判定、SLA、整改截止、提交时间、复查维度通过数、残留红线数与闭环状态；渠道、维度、严重级、闭环状态和价格偏差均须勾稽差为0，百分比保留6位小数。"""

steps=[
 "锁定巡检口径：采集窗口为2026-07-01至2026-09-30，集中巡检时点为2026-10-10 09:00，复查截止时点为2026-10-15 18:00；确认四类触点24条素材全覆盖。若发现窗口外、渠道不明或资产编码缺失记录，不得静默剔除，须单列为采集异常并复核来源。",
 "建立事实锚：读取附件03中3个产品×6个维度共18条标准表述，核验生效期间覆盖采集窗口；标准表述缺失、过期或与附件01口径冲突时，以合规审核确认前的存疑口径处理，不得用语义相近文本替代。",
 "执行六维核验：用附件04提取文本逐字比对品牌与产品名称、核心卖点、成分规格、检测认证、价格促销、适用年龄与场景，形成24×6项通过/偏差矩阵；空提取、OCR歧义或口播转写冲突须回到附件02原始摘录复核。",
 "识别合规红线：按医疗功效断言、绝对化用语、虚假或过期认证、广告标识缺失、不当竞品对比五类逐条归集证据；扫描命中须与提取文本复核，不能把一般事实偏差直接升级为红线，也不能漏掉认证和广告标识类低风险命中。",
 "判定严重级与整改：取维度严重度与红线严重度最大值，映射一致通过/S3/S2/S1，配置主责岗位、处置动作、SLA和整改截止；S1立即下线或暂停使用，S2/S3按渠道主责限时修订。",
 "复核整改闭环：根据提交时间、复查维度通过数和残留红线数判定按期复查通过、逾期复查通过、复查未通过或逾期未提交；未提交不得以口头承诺闭环，复查未通过须列二次动作，最后完成渠道、维度、红线、严重级、闭环和价格勾稽。",
]

rubrics=[
 ["跨渠道采集完整性","24条素材须覆盖达人合作内容8条、私域朋友圈素材6条、线下母婴店物料5条、电商详情嵌套素材5条，且发布日期均落在2026Q3采集窗口","季度巡检的价值在全触点覆盖，漏掉线下物料或达人内容会使结论失真","附件02采集台账、交付物渠道维度统计","渠道分布8/6/5/5，合计24；容差±0","允许调整列顺序，但内容ID、渠道、触点、产品、发布日期必须可追溯","只核验电商详情或达人内容，漏掉私域和线下物料——采集失败"],
 ["品牌事实锚定正确","3个产品×6个维度共18条标准表述必须作为唯一比对锚；不得用语义相近、历史海报或个人经验替代","事实锚决定一致性核验的客观性，尤其是认证、成分规格和适用场景","附件03品牌事实锚定表、交付物事实锚定核验","锚定事实18条；维度核验项144=24×6，容差±0","允许增加证据编号说明，但不得改变标准表述或有效期间","把“意思差不多”判一致，或使用未经确认的认证/卖点作为锚——锚定失败"],
 ["多维一致性核验准确","24×6=144项核验中通过121项、偏差23项；D1~D6偏差数为3/6/3/3/5/3","逐维偏差定位决定后续整改对象，不能只给内容级总分","附件04提取矩阵、交付物内容逐项核验/事实锚定核验","维度通过率D1~D6为87.500000%/75.000000%/87.500000%/87.500000%/79.166667%/87.500000%，容差±0.000001个百分点","允许增加偏差原文对照列，但六维口径和逐字比对不得改变","只标出明显违规、漏算价格或适用范围偏差——多维核验不完整"],
 ["价格促销与金额勾稽正确","D5价格促销偏差5项，涉及K-03、K-07、W-05、L-03、E-02；单价偏差绝对额合计50.00元，渠道分项23.00/4.00/20.00/3.00元与产品分项40.00/6.00/4.00元均须与总额差0.00元","价格促销是消费者可感知事实，错误价格会造成转化与投诉风险","附件03/04价格字段、交付物内容逐项核验/渠道维度统计","金额Decimal+ROUND_HALF_UP保留2位；单价偏差绝对额50.00元，渠道桥和产品桥勾稽差均为0.00元，容差±0.01","允许并列折扣机制差异，但标准单价与素材标示单价桥接必须闭合","只看促销文案不看单价、金额不能闭合或舍入错误——价格核验失败"],
 ["合规红线识别完整准确","红线命中12次、影响12条；医疗功效断言2、绝对化用语3、虚假或过期认证2、广告标识缺失3、不当竞品对比2","红线类型决定严重级和是否立即下线，漏判会造成合规暴露","附件05红线命中记录、交付物合规红线核验","五类分布2/3/2/3/2，总命中12；容差±0","允许增加证据截图编号，但不得把事实偏差与红线混为一类","只识别绝对化用语、漏掉医疗功效或广告标识缺失——红线识别失败"],
 ["严重级判定与优先级正确","一致通过10、S3一般偏差4、S2高风险6、S1严重红线4；综合严重度取维度严重度与红线严重度最大值","严重级决定处置时效和主责，不能把一般事实偏差与严重红线同级处理","附件01严重级规则、交付物内容逐项核验/严重级处置队列","S1=K-02、K-05、W-03、E-04；S2=K-03、K-07、W-02、W-05、L-03、E-02；容差±0","允许使用等价等级名称，但必须保留S1/S2/S3优先级和SLA映射","把广告标识缺失升为高风险，或把虚假认证降为一般偏差——严重级错误"],
 ["整改建议、主责与SLA可执行","14条需整改内容均须给出处置动作、整改主责、SLA和整改截止；S1主责合规审核，渠道主责与触点匹配","例行巡检必须转化为渠道可执行整改，而不是只输出问题清单","附件01SLA规则、交付物严重级处置队列","S1/S2/S3分别为24/48/72小时；需整改14条，容差±0","允许按企业组织微调主责称谓，但不得偏离达人/私域/线下/电商责任边界","只写“尽快修改”、无SLA或无主责——整改建议不可执行"],
 ["复查闭环判定正确","全量状态为无需整改10、按期复查通过7、逾期复查通过2、复查未通过2、逾期未提交3；需整改14条中闭环9条、未闭环5条","季度例行巡检与大促前阻断的关键差异是复查闭环，必须验证整改是否真正落地","附件05整改回报记录、交付物整改复查闭环","整改闭环率64.285714%，按期闭环率50.000000%；容差±0.000001个百分点","允许增加二次整改计划，但五类闭环状态必须互斥且闭合","把提交即视为闭环、不看复查通过数或残留红线——闭环判定失败"],
 ["统计闭合、精度与公式可复算","渠道24、维度144、偏差23、红线12、严重级24、闭环状态24均须闭合；金额勾稽差0.00，百分比6位小数；交付物公式和OOXML缓存一致","审计型巡检报告必须可复算，任一分布不闭合都会削弱治理可信度","交付物各统计表、核验说明","计数勾稽差=0；价格偏差桥接差=0.00；百分比格式0.000000%，容差±0","允许增加更多校验表，但不得改变分母、互斥分类和精度","用手工硬编码结果、公式无缓存、类别重叠或勾稽差非零——统计失败"],
 ["季度治理洞察与下季度改进建议（加分项）","提出至少1条基于实算结果的治理建议，例如优先治理D2核心卖点6项偏差、对达人渠道5次红线命中加强预审，或跟踪未闭环5条进入下季度复盘","加分项考察把例行巡检结果转化为季度品牌治理动作的能力","交付物巡检结论总览、渠道维度统计、整改复查闭环","建议必须引用具体渠道、维度、条数、比例或内容ID，不得为空泛表述","允许其他等价洞察，如按红线类型更新达人脚本审校清单","只复述结论、无数据支撑，或建议跳过复查直接归档——不构成加分"],
]

spec={
 "tid":TID,"s2":"整合营销传播工作流","s3":"核验传播内容一致性","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4,5],
 "qualification":"8年整合营销传播、品牌内容治理与合规审核协同经验，主导过季度全触点传播内容巡检、达人合作内容预审、私域素材治理、线下门店物料抽查和电商详情页嵌套素材复核；熟悉品牌事实锚定、六维一致性核验、合规红线识别、严重级SLA、整改复查闭环和跨渠道统计勾稽；能够把分散素材证据转化为可审计、可复算、可督办的一致性核验报告。",
 "prompt":prompt,
 "attach_list":"附件01_季度巡检任务书与核验规则.xlsx；附件02_跨渠道内容采集台账.xlsx；附件03_品牌事实锚定表.xlsx；附件04_一致性维度提取矩阵.xlsx；附件05_合规红线与整改复查台账.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为季度全触点一致性巡检不是单表文案检查。附件01固化巡检性质、维度权重、红线严重度、SLA与复查口径；附件02提供24条四类触点素材的采集来源和原始摘录；附件03提供3个产品×6个维度的唯一事实锚；附件04提供逐条素材六维提取文本和价格输入；附件05提供红线扫描覆盖、命中证据、整改提交与复查原始记录。缺任一附件，渠道覆盖、事实比对、红线严重级、整改截止或复查闭环均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"三季度传播内容一致性巡检报告.xlsx（deliverables/，8个工作表：巡检结论总览/事实锚定核验/内容逐项核验/渠道维度统计/合规红线核验/整改复查闭环/严重级处置队列/核验说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出季度口径、严重级、红线和闭环核心数字；事实锚定表保留18条标准表述与偏差归集；逐项核验表保留24条×6维比对、价格偏差、红线和严重级；渠道维度统计闭合四类触点与六维表现；红线表核对12次命中；复查闭环表呈现SLA、提交、残留和二次动作；处置队列给出优先级、主责和动作；说明表保存源数据快照。该底稿是季度品牌治理复盘、渠道督办和合规复核的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"整合营销经理"
}
spec_text=json.dumps(spec,ensure_ascii=False)
assert spec_text.count("[6/6]") == 1,spec_text.count("[6/6]")
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="跨渠道内容采集 \\|\\|\\| 品牌事实与标准锚定 \\|\\|\\| 多维度一致性核验 \\|\\|\\| 合规红线识别 \\|\\|\\| 严重级判定与整改建议 \\|\\|\\| 一致性核验报告交付 [6/6]"
channel_text="、".join(f"{ch}{CNT_CHANNEL[ch]}条" for ch in CHANNELS)
task_md=f'''---
title: 核验传播内容一致性 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 核验传播内容一致性 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 整合营销传播工作流 |
| 三级Skill | 核验传播内容一致性 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 2026年三季度传播内容全触点例行巡检。采集窗口为2026-07-01至2026-09-30，集中巡检时点为2026-10-10 09:00，复查截止时点为2026-10-15 18:00。覆盖达人合作内容、私域朋友圈素材、线下母婴店物料、电商详情嵌套素材四类触点。任务链路为跨渠道采集→品牌事实锚定→六维一致性核验→合规红线识别→严重级判定与整改建议→复查闭环→季度治理输出。

## 与同波 T5 区隔

- 本题是**季度例行巡检全触点**，覆盖达人内容、私域素材、线下母婴店物料和电商详情嵌套素材。
- T5 是大促前投放阻断导向的集中核验；本题不是投放前拦截，而是季度复盘、整改督办和复查闭环。
- 本题必须处理线下物料 OCR/版面证据与达人口播转写证据，并用整改提交时间、复查通过数和残留红线判定闭环状态。
- 核心输出包含未闭环清单、二次动作和下季度治理建议，不只是投放前问题清单。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组四契约；`ability_pick=[0,1,2,3,4,5]`。能力串保持原文 `[6/6]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 内容：24条；渠道分布为{channel_text}。
- 维度：24×6={DIM_EVAL}项，通过{DIM_PASS_TOTAL}项、偏差{DIM_FAIL_TOTAL}项；D1~D6偏差数为{DIM_FAIL['D1']}/{DIM_FAIL['D2']}/{DIM_FAIL['D3']}/{DIM_FAIL['D4']}/{DIM_FAIL['D5']}/{DIM_FAIL['D6']}。
- 严重级：一致通过{CNT_SEV['一致通过']}、S3一般偏差{CNT_SEV['S3一般偏差']}、S2高风险{CNT_SEV['S2高风险']}、S1严重红线{CNT_SEV['S1严重红线']}；需整改{RECT_REQUIRED}条。
- 红线：命中{RED_HITS}次、影响{RED_AFFECTED}条；类型分布为医疗功效断言{RED_TYPE_HITS['R1']}、绝对化用语{RED_TYPE_HITS['R2']}、虚假或过期认证{RED_TYPE_HITS['R3']}、广告标识缺失{RED_TYPE_HITS['R4']}、不当竞品对比{RED_TYPE_HITS['R5']}。
- 价格：D5偏差{DIM_FAIL['D5']}项，单价偏差绝对额{PRICE_VAR_TOTAL:.2f}元，勾稽差0.00元。
- 闭环：无需整改{CNT_CLOSURE['无需整改']}、按期复查通过{CNT_CLOSURE['按期复查通过']}、逾期复查通过{CNT_CLOSURE['逾期复查通过']}、复查未通过{CNT_CLOSURE['复查未通过']}、逾期未提交{CNT_CLOSURE['逾期未提交']}；整改闭环率{pct6(D(CLOSED_TOTAL)/D(RECT_REQUIRED))}。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_季度巡检任务书与核验规则.xlsx、附件02_跨渠道内容采集台账.xlsx、附件03_品牌事实锚定表.xlsx、附件04_一致性维度提取矩阵.xlsx、附件05_合规红线与整改复查台账.xlsx
- `deliverables/`（1）：三季度传播内容一致性巡检报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 核验传播内容一致性 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 核验传播内容一致性

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 整合营销传播工作流 |
| 三级Skill | 核验传播内容一致性 |
| 场景 | 2026Q3季度例行巡检：达人合作、私域朋友圈、线下母婴店物料、电商详情嵌套素材全触点一致性与复查闭环 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：跨渠道内容采集、品牌事实与标准锚定、多维度一致性核验、合规红线识别、严重级判定与整改建议、一致性核验报告交付。
- ability_pick=[0,1,2,3,4,5]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 采集窗口：2026-07-01至2026-09-30；集中巡检时点：2026-10-10 09:00；复查截止：2026-10-15 18:00。
- 覆盖：达人合作内容8条、私域朋友圈素材6条、线下母婴店物料5条、电商详情嵌套素材5条，合计24条。
- 事实锚：3个产品×6个维度共18条标准表述；六维为品牌与产品名称、核心卖点、成分规格、检测认证、价格促销、适用年龄与场景。
- 红线：医疗功效断言、绝对化用语、虚假或过期认证、广告标识缺失、不当竞品对比。
- 严重级：一致通过、S3一般偏差、S2高风险、S1严重红线；S1/S2/S3 SLA分别为24/48/72小时。
- 闭环：无需整改、按期复查通过、逾期复查通过、复查未通过、逾期未提交五类互斥。

## 与同波 T5 的实质区隔

T5 是大促前跨渠道内容一致性集中核验，目标是投放前阻断，重点是上线前集中拦截和问题清零。本题是季度例行巡检，目标是全触点治理复盘与复查闭环：除电商与达人内容外，还覆盖私域朋友圈素材和线下母婴店物料；除首轮严重级判定外，还必须用整改提交时间、复查维度通过数、残留红线数判定闭环，并输出二次整改动作。两题同 meta 同 s3，但期间属性、触点范围、处置机制和交付用途实质不同。

## 关键数字（stats.json实算）

- 渠道：达人{CNT_CHANNEL['达人合作内容']}、私域{CNT_CHANNEL['私域朋友圈素材']}、线下{CNT_CHANNEL['线下母婴店物料']}、电商{CNT_CHANNEL['电商详情嵌套素材']}；合计{len(ITEMS)}，闭合差{CLOSURE_DIFFS['channel_count']}。
- 维度：{DIM_EVAL}项=通过{DIM_PASS_TOTAL}+偏差{DIM_FAIL_TOTAL}；D1~D6偏差={DIM_FAIL['D1']}/{DIM_FAIL['D2']}/{DIM_FAIL['D3']}/{DIM_FAIL['D4']}/{DIM_FAIL['D5']}/{DIM_FAIL['D6']}。
- 严重级：一致通过{CNT_SEV['一致通过']}、S3一般偏差{CNT_SEV['S3一般偏差']}、S2高风险{CNT_SEV['S2高风险']}、S1严重红线{CNT_SEV['S1严重红线']}；S1={ids_by_sev['S1严重红线']}。
- 红线：命中{RED_HITS}次、影响{RED_AFFECTED}条；类型分布2/3/2/3/2，拆分闭合差{CLOSURE_DIFFS['redline_type_split']}。
- 价格：D5偏差{DIM_FAIL['D5']}项，涉及{price_issue_ids}；单价偏差绝对额{PRICE_VAR_TOTAL:.2f}元，勾稽差0.00元。
- 闭环：无需整改{CNT_CLOSURE['无需整改']}、按期复查通过{CNT_CLOSURE['按期复查通过']}、逾期复查通过{CNT_CLOSURE['逾期复查通过']}、复查未通过{CNT_CLOSURE['复查未通过']}、逾期未提交{CNT_CLOSURE['逾期未提交']}；整改闭环率{pct6(D(CLOSED_TOTAL)/D(RECT_REQUIRED))}，按期闭环率{pct6(D(TIMELY_CLOSED)/D(RECT_REQUIRED))}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_季度巡检任务书与核验规则.xlsx、附件02_跨渠道内容采集台账.xlsx、附件03_品牌事实锚定表.xlsx、附件04_一致性维度提取矩阵.xlsx、附件05_合规红线与整改复查台账.xlsx
- deliverables/：三季度传播内容一致性巡检报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"quarter_start":QSTART.isoformat(),"quarter_end":QEND.isoformat(),"audit_at":AUDIT_AT.isoformat(sep=' '),"review_cutoff":CUTOFF_AT.isoformat(sep=' '),
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "item_summary":{it["id"]:dict(channel=it["channel"],product=it["product"],dim_fail_count=it["dim_fail_count"],redline_hits=it["redline_hits"],severity=it["severity"],closure_status=it["closure_status"],sla_days=it["sla_days"],due_at=it["due_at"].isoformat(sep=' '),submit_at=it["submit_at"].isoformat(sep=' ') if it["submit_at"] else None,recheck_dim_pass=it["recheck_dim_pass"],residual_redline_count=it["residual_redline_count"],owner=it["owner"]) for it in ITEMS},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","severity":stats["severity_counts"],"dimension_fail_total":DIM_FAIL_TOTAL,"redline_hit_total":RED_HITS,"closed_total":CLOSED_TOTAL,"price_variance_abs_total":stats["price_variance_abs_total"]},ensure_ascii=False))
