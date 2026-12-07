#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037536354537259 关键词排名周度监控（棉朵BloomBaby 搜索与站内流量运营）。"""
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

TID = "7709037536354537259"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
REPORT_DATE = date(2026, 12, 14)          # W0监测周报告基准日（周一）
WEEKS = [                               # 4个监测周：W-3, W-2, W-1, W0（首尾日计入）
    ("W-3", date(2026, 11, 16), date(2026, 11, 22)),
    ("W-2", date(2026, 11, 23), date(2026, 11, 29)),
    ("W-1", date(2026, 11, 30), date(2026, 12, 6)),
    ("W0",  date(2026, 12, 7),  date(2026, 12, 13)),
]
ALGO_START, ALGO_END = WEEKS[3][1], WEEKS[3][2]   # 平台算法更新窗口= W0监测周
GRACE_DAYS = 56                          # 新品词宽限：上线≤56天（8个自然周）
ALGO_TOL = 10                            # 算法豁免：|近周跌幅|≤10名 跌幅分级降一级
# 跌幅分级（近周跌幅=W0排名−W-1排名，名次数值越大越靠后）
DROP_BIG, DROP_MID = 8, 3                # ≥8大幅下跌；3~7下跌；|Δ|≤2平稳；≤−3上升
TREND_LINE = 5                           # 四周累计跌幅≥5下行、≤−5上行
COMP_GAIN = 3                            # 我方跌幅≥3 且 竞品最高升幅≥3 → 竞争性恶化
DEADLINE = {                             # 预警级别→复核截止日（规则矩阵给定）
    "红色预警": date(2026, 12, 15), "橙色预警": date(2026, 12, 17),
    "黄色预警": date(2026, 12, 18), "无预警": date(2026, 12, 21),
}
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"

# 关键词主数据：id, 关键词, 词类别, 目标带, 目标上限, 上线日期
KEYWORDS = [
 ("KW-01","棉朵纸尿裤","品牌词","TOP3",3,"2024-03-15"),
 ("KW-02","棉朵官方旗舰店","品牌词","TOP3",3,"2024-03-15"),
 ("KW-03","棉朵婴儿湿巾","品牌词","TOP3",3,"2024-06-01"),
 ("KW-04","婴儿纸尿裤","核心词","TOP10",10,"2024-03-15"),
 ("KW-05","新生儿纸尿裤","核心词","TOP10",10,"2024-04-02"),
 ("KW-06","拉拉裤","核心词","TOP10",10,"2024-05-10"),
 ("KW-07","婴儿湿巾","核心词","TOP10",10,"2024-06-01"),
 ("KW-08","婴儿洗发沐浴露","核心词","TOP10",10,"2024-07-20"),
 ("KW-09","有机棉连体衣","核心词","TOP10",10,"2024-08-15"),
 ("KW-10","婴儿辅食米粉","核心词","TOP10",10,"2024-09-01"),
 ("KW-11","婴儿纯棉睡袋","核心词","TOP10",10,"2024-10-08"),
 ("KW-12","棉朵云朵裤","新品词","TOP20",20,"2026-10-19"),
 ("KW-13","棉朵有机奶粉","新品词","TOP20",20,"2026-10-12"),
 ("KW-14","防胀气奶瓶","新品词","TOP20",20,"2026-10-26"),
 ("KW-15","婴儿磨牙棒","新品词","TOP20",20,"2026-11-09"),
 ("KW-16","有机棉口水巾","长尾词","TOP20",20,"2025-11-20"),
 ("KW-17","婴儿防摔学步鞋","长尾词","TOP20",20,"2025-12-05"),
 ("KW-18","新生儿包被","长尾词","TOP20",20,"2026-01-10"),
 ("KW-19","婴儿湿巾大包装","长尾词","TOP20",20,"2026-02-15"),
 ("KW-20","婴儿洗衣液温和","长尾词","TOP20",20,"2026-03-01"),
]
# 周度排名矩阵：kw -> (W-3, W-2, W-1, W0) 自然名次（越小越靠前）
RANKS = {
 "KW-01": (2,2,2,2),   "KW-02": (1,1,2,3),   "KW-03": (3,4,5,8),
 "KW-04": (5,6,8,15),  "KW-05": (8,9,7,20),  "KW-06": (9,8,12,19),
 "KW-07": (6,7,8,16),  "KW-08": (11,10,9,8), "KW-09": (7,8,11,14),
 "KW-10": (15,14,13,9),"KW-11": (10,11,12,18),"KW-12": (22,21,18,24),
 "KW-13": (18,19,16,20),"KW-14": (28,26,24,30),"KW-15": (18,16,15,25),
 "KW-16": (15,8,9,20), "KW-17": (21,22,24,33),"KW-18": (24,25,26,35),
 "KW-19": (17,18,20,26),"KW-20": (12,13,15,28),
}
# 竞争对手SERP快照：kw -> [(竞品名称, 类目, W-1排名, W0排名)x3]
COMPS = {
 "KW-01":[("康贝贝母婴","母婴纸尿裤",2,2),("贝比赞旗舰店","母婴纸尿裤",3,3),("琪梦贝母婴","母婴纸尿裤",4,5)],
 "KW-02":[("安诺宝旗舰店","母婴旗舰店",1,1),("梦萌熊母婴","母婴旗舰店",2,2),("小伴侣优选","母婴旗舰店",3,3)],
 "KW-03":[("优奇鹿旗舰店","母婴湿巾",6,1),("宝贝多优选","母婴湿巾",7,6),("青南极旗舰店","母婴湿巾",8,7)],
 "KW-04":[("康贝贝母婴","婴儿纸尿裤",12,8),("贝比赞旗舰店","婴儿纸尿裤",13,12),("琪梦贝母婴","婴儿纸尿裤",14,13)],
 "KW-05":[("贝比赞旗舰店","新生儿纸尿裤",15,14),("琪梦贝母婴","新生儿纸尿裤",16,15),("安诺宝旗舰店","新生儿纸尿裤",17,18)],
 "KW-06":[("梦萌熊母婴","婴儿拉拉裤",13,12),("小伴侣优选","婴儿拉拉裤",14,13),("优奇鹿旗舰店","婴儿拉拉裤",15,16)],
 "KW-07":[("宝贝多优选","婴儿湿巾",12,11),("青南极旗舰店","婴儿湿巾",13,12),("乐蓓优母婴","婴儿湿巾",14,15)],
 "KW-08":[("可心蕾旗舰店","婴儿洗护",10,9),("米乐熊母婴","婴儿洗护",11,10),("康贝贝母婴","婴儿洗护",12,11)],
 "KW-09":[("贝比赞旗舰店","婴儿服饰",12,11),("琪梦贝母婴","婴儿服饰",13,12),("安诺宝旗舰店","婴儿服饰",14,13)],
 "KW-10":[("梦萌熊母婴","婴儿辅食",14,13),("小伴侣优选","婴儿辅食",15,14),("优奇鹿旗舰店","婴儿辅食",16,15)],
 "KW-11":[("宝贝多优选","婴儿寝具",15,11),("青南极旗舰店","婴儿寝具",16,15),("乐蓓优母婴","婴儿寝具",17,16)],
 "KW-12":[("可心蕾旗舰店","婴儿裤装",20,16),("米乐熊母婴","婴儿裤装",21,20),("康贝贝母婴","婴儿裤装",22,21)],
 "KW-13":[("贝比赞旗舰店","婴儿奶粉",17,13),("琪梦贝母婴","婴儿奶粉",18,17),("安诺宝旗舰店","婴儿奶粉",19,18)],
 "KW-14":[("梦萌熊母婴","婴儿奶瓶",23,22),("小伴侣优选","婴儿奶瓶",24,23),("优奇鹿旗舰店","婴儿奶瓶",25,26)],
 "KW-15":[("宝贝多优选","婴儿零食",17,16),("青南极旗舰店","婴儿零食",18,19),("乐蓓优母婴","婴儿零食",19,18)],
 "KW-16":[("可心蕾旗舰店","婴儿口水巾",14,13),("米乐熊母婴","婴儿口水巾",15,16),("康贝贝母婴","婴儿口水巾",16,15)],
 "KW-17":[("贝比赞旗舰店","婴儿学步鞋",25,24),("琪梦贝母婴","婴儿学步鞋",26,25),("安诺宝旗舰店","婴儿学步鞋",27,28)],
 "KW-18":[("梦萌熊母婴","新生儿包被",28,27),("小伴侣优选","新生儿包被",29,28),("优奇鹿旗舰店","新生儿包被",30,31)],
 "KW-19":[("宝贝多优选","婴儿湿巾",19,18),("青南极旗舰店","婴儿湿巾",21,20),("乐蓓优母婴","婴儿湿巾",22,21)],
 "KW-20":[("可心蕾旗舰店","婴儿洗衣液",16,15),("米乐熊母婴","婴儿洗衣液",17,16),("康贝贝母婴","婴儿洗衣液",18,17)],
}
CATEGORIES = ["品牌词","核心词","新品词","长尾词"]
ALERT_ORDER = ["红色预警","橙色预警","黄色预警","无预警"]
ACTION = {
 "红色预警":"立即修复标题/内容/外链并开启日级排名监测，24小时内提交归因与方案",
 "橙色预警":"排查排名下跌归因（竞品异动/内容衰减/收录异常），3个工作日内提交优化建议",
 "黄色预警":"纳入下周复核清单并给出标题与内容微调建议",
 "无预警":"纳入常规周度监测，无需专项动作",
}
OWNER = {
 "红色预警":"SEO运营专员","橙色预警":"站内搜索运营",
 "黄色预警":"流量运营专员","无预警":"站内搜索运营",
}
SLA = {"红色预警":"24小时内","橙色预警":"3个工作日内","黄色预警":"本周内","无预警":"下周例行"}

# ---------- 判定引擎（与交付物公式同口径，供断言与文本生成） ----------
def drop_grade(wow):
    if wow >= DROP_BIG: return "大幅下跌"
    if wow >= DROP_MID: return "下跌"
    if wow <= -3: return "上升"
    return "平稳"
def trend_of(cum):
    if cum >= TREND_LINE: return "下行"
    if cum <= -TREND_LINE: return "上行"
    return "平稳"
def downgrade(d):
    if d == "大幅下跌": return "下跌"
    if d == "下跌": return "平稳"
    return d
def alert_of(band_eff, drop_eff, trend, comp_eff):
    if (band_eff == "失守" and drop_eff == "大幅下跌") or \
       (comp_eff == "是" and drop_eff == "大幅下跌") or \
       (comp_eff == "是" and band_eff == "失守"):
        return "红色预警"
    if (band_eff == "失守" and drop_eff == "下跌") or comp_eff == "是" or \
       (band_eff == "达标" and drop_eff == "大幅下跌"):
        return "橙色预警"
    if band_eff == "失守" or trend == "下行" or \
       (band_eff == "达标" and drop_eff == "下跌"):
        return "黄色预警"
    return "无预警"

KWS = []
for kid, kw, cat, band, ceil, launch in KEYWORDS:
    r3, r2, r1, r0 = RANKS[kid]
    wow, prev, cum = r0 - r1, r1 - r2, r0 - r3
    launch_d = dt(launch)
    grace_days = (REPORT_DATE - launch_d).days
    grace_hit = 1 if (cat == "新品词" and grace_days <= GRACE_DAYS) else 0
    band_status = "达标" if r0 <= ceil else "失守"
    dg = drop_grade(wow)
    algo_hit = 1 if abs(wow) <= ALGO_TOL else 0
    dg_eff = downgrade(dg) if algo_hit else dg
    trend = trend_of(cum)
    comp_gains = [w1 - w0 for _n, _c, w1, w0 in COMPS[kid]]
    comp_max = max(comp_gains)
    comp_raw = "是" if (wow >= COMP_GAIN and comp_max >= COMP_GAIN) else "否"
    brand_hit = 1 if cat == "品牌词" else 0
    comp_eff = "否（品牌豁免）" if brand_hit else comp_raw
    band_eff = "达标" if grace_hit else band_status
    alert = alert_of(band_eff, dg_eff, trend, "是" if comp_eff == "是" else "否")
    exempt_count = brand_hit + grace_hit + algo_hit
    parts = []
    if brand_hit:
        parts.append("品牌词")
    if grace_hit:
        parts.append("新品宽限")
    if algo_hit:
        parts.append("算法波动")
    exempt_note = "、".join(parts) if parts else "无豁免命中"
    # 豁免影响说明（审计口径文字）
    impacts = []
    if brand_hit:
        impacts.append("品牌词豁免竞争性恶化判定" + ("（初判'是'改判'否'）" if comp_raw == "是" else "（本无恶化证据）"))
    if grace_hit:
        impacts.append(f"新品宽限：上线{grace_days}天≤{GRACE_DAYS}天，目标带失守不触发预警")
    if algo_hit:
        if dg in ("大幅下跌", "下跌"):
            impacts.append(f"算法波动：近周跌幅{wow}名≤{ALGO_TOL}名，跌幅分级'{dg}'降为'{dg_eff}'")
        else:
            impacts.append(f"算法波动：命中但跌幅分级'{dg}'不变")
    KWS.append(dict(id=kid, kw=kw, cat=cat, band=band, ceil=ceil, launch=launch_d,
                    grace_days=grace_days, r3=r3, r2=r2, r1=r1, r0=r0,
                    wow=wow, prev=prev, cum=cum, band_status=band_status,
                    drop_grade=dg, trend=trend, comp_max=comp_max,
                    comp_raw=comp_raw, brand_hit=brand_hit, comp_eff=comp_eff,
                    grace_hit=grace_hit, algo_hit=algo_hit, drop_eff=dg_eff,
                    band_eff=band_eff, alert=alert, action=ACTION[alert],
                    owner=OWNER[alert], sla=SLA[alert],
                    deadline=DEADLINE[alert], exempt_count=exempt_count,
                    exempt_note=exempt_note, impacts="；".join(impacts) or "无豁免命中"))

assert len(KWS) == 20 and len(COMPS) == 20 and all(len(v) == 3 for v in COMPS.values())
CNT = Counter(k["alert"] for k in KWS)
assert {s: CNT[s] for s in ALERT_ORDER} == {"红色预警": 4, "橙色预警": 6, "黄色预警": 5, "无预警": 5}
BAND = Counter(k["band_status"] for k in KWS)
assert BAND == Counter({"达标": 6, "失守": 14})
BANDE = Counter(k["band_eff"] for k in KWS)
assert BANDE == Counter({"达标": 9, "失守": 11})
DG = Counter(k["drop_grade"] for k in KWS)
assert DG == Counter({"大幅下跌": 7, "下跌": 9, "平稳": 3, "上升": 1})
DGE = Counter(k["drop_eff"] for k in KWS)
assert DGE == Counter({"大幅下跌": 3, "下跌": 4, "平稳": 12, "上升": 1})
TR = Counter(k["trend"] for k in KWS)
assert TR == Counter({"下行": 13, "上行": 1, "平稳": 6})
COMP_EFF = Counter(k["comp_eff"] for k in KWS)
# 品牌词3个（KW-01/02/03）竞争判定整体豁免→"否（品牌豁免）"；其中KW-03初判"是"被改判
assert COMP_EFF == Counter({"是": 4, "否": 13, "否（品牌豁免）": 3})
E1 = sum(k["brand_hit"] for k in KWS); E2 = sum(k["grace_hit"] for k in KWS); E3 = sum(k["algo_hit"] for k in KWS)
EXEMPT_TOTAL = sum(k["exempt_count"] for k in KWS)
assert (E1, E2, E3, EXEMPT_TOTAL) == (3, 3, 17, 23)
WOWS = [k["wow"] for k in KWS]
assert (min(WOWS), max(WOWS), sum(WOWS)) == (-4, 13, 117)
CAT_CNT = Counter(k["cat"] for k in KWS)
assert CAT_CNT == Counter({"品牌词": 3, "核心词": 8, "新品词": 4, "长尾词": 5})
# 关键判例钉死
CASE = {k["id"]: k["alert"] for k in KWS}
assert CASE["KW-03"] == "黄色预警" and CASE["KW-12"] == "橙色预警" and CASE["KW-13"] == "橙色预警"
assert CASE["KW-14"] == "无预警" and CASE["KW-15"] == "黄色预警" and CASE["KW-16"] == "橙色预警"
assert CASE["KW-05"] == "红色预警" and CASE["KW-20"] == "红色预警"
GRACE_DAYS_MAP = {k["id"]: k["grace_days"] for k in KWS if k["cat"] == "新品词"}
assert GRACE_DAYS_MAP == {"KW-12": 56, "KW-13": 63, "KW-14": 49, "KW-15": 35}
# 近周跌幅分布统计（交付物总览引用，提前实算保证期望值与缓存一致）
WOW_MEAN_F = sum(WOWS) / len(WOWS)
WOW_STDEV = (sum((x - WOW_MEAN_F) ** 2 for x in WOWS) / (len(WOWS) - 1)) ** 0.5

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
sheet_table(wb,"监控任务书",f"{ENTITY} · 关键词排名周度监控任务书",["项目","内容"],[
 ["监控主体",f"{COMPANY}（品牌：{ENTITY}）"],["监测周期","W0周2026-12-07至2026-12-13；连续4周复盘W-3至W0"],
 ["报告基准日","2026-12-14"],["监测对象","20个在监关键词：品牌词3、核心词8、新品词4、长尾词5"],
 ["数据来源","站内搜索排名监测工具周快照+搜索结果页Top3竞品快照"],
 ["算法窗口","W0监测周与平台搜索算法更新窗口重合（2026-12-07至12-13）"],
 ["输出","关键词排名周度监控报告.xlsx（逐词判定+分级预警+豁免核验+竞争恶化证据）"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,104])
sheet_table(wb,"判定规则",f"{ENTITY} · 排名分级判定规则",["维度","口径","阈值/分级"],[
 ["目标带","当前W0排名≤目标上限为达标，超过为失守","TOP3→3、TOP10→10、TOP20→20"],
 ["近周跌幅","W0排名−W-1排名，正值为名次后退","≥8大幅下跌；3~7下跌；|Δ|≤2平稳；≤−3上升"],
 ["上周跌幅","W-1排名−W-2排名","同上分级，用于周环比证据"],
 ["四周趋势","W0排名−W-3排名累计变化","≥5下行；≤−5上行；其余平稳"],
 ["竞争性恶化","我方近周跌幅≥3名且Top3竞品最高升幅≥3名","竞品升幅=W-1排名−W0排名，正值为提升"],
 ["豁免优先","品牌/新品/算法三条豁免先于预警分级执行","详见豁免规则表"]],[18,72,72])
sheet_table(wb,"豁免规则",f"{ENTITY} · 豁免规则执行口径",["规则","适用条件","豁免效果"],[
 ["E1品牌词豁免","词类别=品牌词","竞争性恶化判定强制为'否（品牌豁免）'，不因竞品异动升级预警"],
 ["E2新品宽限","词类别=新品词且报告日−上线日≤56天","目标带失守不触发预警，有效目标带按达标处理；跌幅/趋势/竞争判定照常"],
 ["E3算法波动","W0处于算法更新窗口且|近周跌幅|≤10名","跌幅分级降一级：大幅下跌→下跌、下跌→平稳、其余不变"],
 ["豁免叠加","多条豁免可同时命中，按各自维度独立生效","豁免只改判定输入，不删除原始观测值"],
 ["边界判例","新品上线恰56天计入宽限；|跌幅|=10计入算法豁免","阈值含边界，≤判定"]],[16,56,96])
sheet_table(wb,"预警规则",f"{ENTITY} · 分级预警判定规则",["预警级别","触发条件（按优先级首条命中）","处置要求"],[
 ["红色预警","有效目标带失守且有效跌幅=大幅下跌；或有效竞争判定=是且有效跌幅=大幅下跌；或有效竞争判定=是且有效目标带=失守","24小时内提交归因与修复方案，开启日级监测"],
 ["橙色预警","有效目标带失守且有效跌幅=下跌；或有效竞争判定=是；或有效目标带=达标且有效跌幅=大幅下跌","3个工作日内完成归因排查与优化建议"],
 ["黄色预警","有效目标带=失守；或趋势=下行；或有效目标带=达标且有效跌幅=下跌","本周内纳入复核清单并给出微调建议"],
 ["无预警","以上均不命中","下周例行监测，无需专项动作"]],[16,110,52])
wb.save(os.path.join(ATT,"附件01_监控任务书与判定规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"关键词库",f"{ENTITY} · 在监关键词库与目标带",["关键词ID","关键词","词类别","目标带","目标上限","上线日期","备注"],
 [[k["id"],k["kw"],k["cat"],k["band"],k["ceil"],k["launch"],
   {"品牌词":"品牌自有词，含品牌名","核心词":"品类核心搜索词","新品词":"新品上市推广词","长尾词":"长尾精准搜索词"}[k["cat"]]] for k in KWS],
 [12,22,10,10,10,14,44],{6:"yyyy-mm-dd"},
 ["目标上限=目标带名次上限：当前排名≤上限为达标；上线日期用于新品宽限天数计算。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 关键词库字段口径",["字段","说明"],[
 ["关键词ID","KW-01~KW-20，本监测周期固定编号，不随排名变动"],["词类别","品牌词/核心词/新品词/长尾词，决定豁免规则适用性"],
 ["目标带","TOP3/TOP10/TOP20三档，目标上限分别为3/10/20名"],["上线日期","商品或关键词首次上线运营日期，报告日2026-12-14倒推宽限天数"],
 ["目标上限","数值型阈值，供目标带状态判定直接引用"]],[20,110])
wb.save(os.path.join(ATT,"附件02_关键词库与目标带.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
period_txt=[f"{s}~{e}" for _n,s,e in WEEKS]
sheet_table(wb,"排名矩阵",f"{ENTITY} · 20词×4周排名监测矩阵",
 ["关键词ID","关键词","词类别","W-3周期","W-3排名","W-2周期","W-2排名","W-1周期","W-1排名","W0周期","W0排名"],
 [[k["id"],k["kw"],k["cat"],period_txt[0],k["r3"],period_txt[1],k["r2"],period_txt[2],k["r1"],period_txt[3],k["r0"]] for k in KWS],
 [12,22,10,24,10,24,10,24,10,24,10],{5:INT,7:INT,9:INT,11:INT},
 ["排名为搜索结果页自然名次，越小越靠前；四周窗口首尾日均计入；W0周与平台算法更新窗口重合，波动按豁免规则处理。"])
sheet_table(wb,"监测口径",f"{ENTITY} · 周度排名监测口径",["项目","口径"],[
 ["周窗口","W-3=2026-11-16~11-22；W-2=11-23~11-29；W-1=11-30~12-06；W0=12-07~12-13"],
 ["算法窗口","平台搜索算法更新=2026-12-07~12-13，与W0监测周重合"],
 ["排名口径","自然搜索结果页名次；同一关键词同一周取周内最后一次有效采集值"],
 ["数据质量","20词×4周=80个观测点全部有效，无缺失、无重复采集"]],[20,110])
wb.save(os.path.join(ATT,"附件03_周度排名监测数据.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
comp_rows=[]
for k in KWS:
    for name,cat,w1,w0 in COMPS[k["id"]]:
        comp_rows.append([k["id"],k["kw"],name,cat,w1,w0,"2026-12-13 采集"])
sheet_table(wb,"竞争对手快照",f"{ENTITY} · Top3竞品W-1/W0排名快照",
 ["关键词ID","关键词","竞品名称","竞品类目","W-1排名","W0排名","采集时间"],comp_rows,
 [12,20,18,14,10,10,18],{5:INT,6:INT},
 ["每词取搜索结果页Top3竞品；竞品升幅=W-1排名−W0排名，正值为名次提升；品牌词竞品数据仅作记录，不参与竞争性恶化判定。"])
sheet_table(wb,"快照口径",f"{ENTITY} · 竞争对手快照口径",["项目","口径"],[
 ["竞品范围","每个在监关键词搜索结果页自然排名Top3竞品，剔除本品牌自有链接"],
 ["采集时点","W-1周末（2026-12-06）与W0周末（2026-12-13）各一次快照"],
 ["升幅口径","名次数值下降为提升；升幅≥3名视为显著竞争动作"]],[20,110])
wb.save(os.path.join(ATT,"附件04_搜索结果页竞争对手.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"预警分级矩阵",f"{ENTITY} · 分级预警与处置规则矩阵",
 ["预警级别","触发条件","处置时限","责任岗位","处置动作","复核截止日","升级路径"],[
 ["红色预警","有效目标带失守且有效跌幅=大幅下跌；或有效竞争=是且有效跌幅=大幅下跌；或有效竞争=是且有效目标带=失守","24小时内","SEO运营专员","立即修复标题/内容/外链并开启日级排名监测，提交归因与方案","2026-12-15","未按期收敛升级至搜索负责人周报"],
 ["橙色预警","有效目标带失守且有效跌幅=下跌；或有效竞争=是；或有效目标带=达标且有效跌幅=大幅下跌","3个工作日内","站内搜索运营","排查排名下跌归因（竞品异动/内容衰减/收录异常），提交优化建议","2026-12-17","逾期未收敛升级为红色预警"],
 ["黄色预警","有效目标带=失守；或趋势=下行；或有效目标带=达标且有效跌幅=下跌","本周内","流量运营专员","纳入下周复核清单并给出标题与内容微调建议","2026-12-18","下周复核仍恶化升级为橙色预警"],
 ["无预警","以上均不命中","下周例行","站内搜索运营","纳入常规周度监测，无需专项动作","2026-12-21","—"]],[16,96,12,14,64,14,32])
sheet_table(wb,"豁免与统计口径",f"{ENTITY} · 豁免优先级与统计闭合口径",["项目","口径"],[
 ["豁免优先级","豁免规则先于预警分级执行；品牌豁免改竞争判定、新品宽限改有效目标带、算法豁免改有效跌幅"],
 ["多豁免叠加","同一关键词可同时命中多条豁免，各按维度独立生效，不重复降级"],
 ["预警互斥","红/橙/黄/无四级互斥，按规则表首条命中判定，合计=监测关键词数"],
 ["占比口径","数量占比=该级别关键词数÷20，百分比保留6位小数"],
 ["闭合要求","目标带达标+失守=20；预警四级合计=20；豁免命中数=品牌+新品+算法命中合计"]],[20,110])
wb.save(os.path.join(ATT,"附件05_预警分级与处置规则矩阵.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="监控结论总览"
ws.cell(1,1,f"{ENTITY} · 关键词排名周度监控报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"监测周期","2026-12-07至2026-12-13（W0周）",None),
 (4,"报告基准日",REPORT_DATE,"yyyy-mm-dd"),
 (5,"算法更新窗口","2026-12-07至2026-12-13（与W0监测周重合）",None),
 (6,"新品宽限天数",GRACE_DAYS,INT),
 (7,"算法豁免跌幅上限",ALGO_TOL,INT),
 (8,"目标带口径","TOP3/TOP10/TOP20；当前排名≤目标上限为达标",None),
 (9,"跌幅分级口径","近周跌幅≥8大幅下跌、3~7下跌、|Δ|≤2平稳、≤−3上升",None)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
put(ws,11,1,"预警级别处置时限",bold=True); ws.merge_cells("A11:D11")
for j,h in enumerate(["预警级别","处置时限","责任岗位","复核截止日"],1): put(ws,12,j,h,bold=True,fill=HDR)
SLA_DAYS={"红色预警":"24小时内","橙色预警":"3个工作日内","黄色预警":"本周内","无预警":"下周例行"}
for row,s in enumerate(ALERT_ORDER,13):
    put(ws,row,1,s); put(ws,row,2,SLA_DAYS[s]); put(ws,row,3,OWNER[s]); put(ws,row,4,DEADLINE[s],fmt="yyyy-mm-dd")
put(ws,18,1,"监控结果",bold=True); ws.merge_cells("A18:C18")
for j,h in enumerate(["模块","结果","依据"],1): put(ws,19,j,h,bold=True,fill=HDR)
DET="'逐词判定明细'"; CMP="'竞争性恶化核验'"
overview=[
 ["监测关键词数",(f"=COUNTA({DET}!$A$4:$A$23)",20),"20词×4周=80个观测点"],
 ["目标带达标数",(f'=COUNTIF({DET}!$O$4:$O$23,"达标")',6),"当前排名≤目标上限"],
 ["目标带失守数",(f'=COUNTIF({DET}!$O$4:$O$23,"失守")',14),"当前排名>目标上限"],
 ["红色预警",(f'=COUNTIF({DET}!$Z$4:$Z$23,"红色预警")',4),"规则表首条命中"],
 ["橙色预警",(f'=COUNTIF({DET}!$Z$4:$Z$23,"橙色预警")',6),"规则表首条命中"],
 ["黄色预警",(f'=COUNTIF({DET}!$Z$4:$Z$23,"黄色预警")',5),"规则表首条命中"],
 ["无预警",(f'=COUNTIF({DET}!$Z$4:$Z$23,"无预警")',5),"规则表首条命中"],
 ["预警级别合计",("=SUM(B23:B26)",20),"红+橙+黄+无=20"],
 ["竞争性恶化有效判定",(f'=COUNTIF({DET}!$W$4:$W$23,"是")',4),"我方跌幅≥3且竞品升幅≥3"],
 ["品牌词豁免命中",(f'=COUNTIF({DET}!$T$4:$T$23,"是")',3),"词类别=品牌词"],
 ["新品宽限豁免命中",(f"=SUM({DET}!$U$4:$U$23)",3),"新品词且宽限天数≤56"],
 ["算法波动豁免命中",(f"=SUM({DET}!$V$4:$V$23)",17),"|近周跌幅|≤10名"],
 ["豁免命中总次数",(f"=SUM({DET}!$AD$4:$AD$23)",23),"品牌+新品+算法逐词计数"],
 ["目标带达标率",(f"=IF(B20>0,B21/B20,0)",0.3),"达标数÷关键词数"],
 ["近周跌幅均值",(f"=AVERAGE({DET}!$L$4:$L$23)",WOW_MEAN_F),"W0−W-1名次差均值"],
 ["近周跌幅最大值",(f"=MAX({DET}!$L$4:$L$23)",13),"单周最大后退名次"],
 ["近周跌幅样本标准差",(f"=_xlfn.STDEV.S({DET}!$L$4:$L$23)",WOW_STDEV),"20词WoW跌幅离散度"],
]
_OVERVIEW_FMT={33:PCT6,34:'0.00',35:INT,36:'0.0000'}
for i,row in enumerate(overview,20):
    for j,v in enumerate(row,1):
        fmt = (_OVERVIEW_FMT.get(i) if j == 2 else None) or (INT if j == 2 and i not in _OVERVIEW_FMT else None)
        put(ws,i,j,v,fmt=fmt)
put(ws,37,1,"闭合校验",bold=True); ws.merge_cells("A37:F37")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,38,j,h,bold=True,fill=HDR)
checks=[
 ("预警分布闭合","=B23+B24+B25+B26",20,"=B20",20,"红+橙+黄+无=关键词数"),
 ("目标带闭合","=B21+B22",20,"=B20",20,"达标+失守=关键词数"),
 ("豁免命中闭合","=B29+B30+B31",23,"=B32",23,"三类豁免命中合计=逐词豁免命中数合计"),
 ("竞争判定闭合",f'=COUNTIF({DET}!$W$4:$W$23,"是")+COUNTIF({DET}!$W$4:$W$23,"否")+COUNTIF({DET}!$W$4:$W$23,"否（品牌豁免）")',20,"=B20",20,"有效竞争三态合计=关键词数"),
 ("观测点闭合","=20*4",80,"=80",80,"20词×4周=80个排名观测"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(checks,39):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[24,40,60]); wrap_all(ws,1)

# 逐词判定明细
ws=wb.create_sheet("逐词判定明细")
SNAP="'口径与复核说明'!$A$20:$J$39"; DETRANGE="'逐词判定明细'"
CMP_SUM="'竞争性恶化核验'!$A$66:$B$85"
heads=["关键词ID","关键词","词类别","目标带","目标上限","上线日期","宽限剩余天数","W-3排名","W-2排名","W-1排名","W0排名","近周跌幅(名)","上周跌幅(名)","四周累计跌幅(名)","目标带状态","跌幅分级","趋势分级","竞品最高升幅(名)","竞争性恶化初判","品牌词豁免","新品宽限豁免","算法波动豁免","有效竞争判定","有效跌幅分级","有效目标带","综合预警","处置动作","责任岗位","处置时限","豁免命中数","豁免说明"]
ws.cell(1,1,f"{ENTITY} · 20词逐词判定明细").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(heads))
for j,h in enumerate(heads,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=40
Z_FORMULA=('=IF(OR(AND(Y{r}="失守",X{r}="大幅下跌"),AND(W{r}="是",X{r}="大幅下跌"),AND(W{r}="是",Y{r}="失守")),"红色预警",'
           'IF(OR(AND(Y{r}="失守",X{r}="下跌"),W{r}="是",AND(Y{r}="达标",X{r}="大幅下跌")),"橙色预警",'
           'IF(OR(Y{r}="失守",Q{r}="下行",AND(Y{r}="达标",X{r}="下跌")),"黄色预警","无预警")))')
AE_FORMULA=('=IF(T{r}="是","品牌词","")'
            '&IF(U{r}=1,IF(T{r}="是","、新品宽限","新品宽限"),"")'
            '&IF(V{r}=1,IF(OR(T{r}="是",U{r}=1),"、算法波动","算法波动"),"")'
            '&IF(AD{r}=0,"无豁免命中","")')
for idx,k in enumerate(KWS):
    r=idx+4
    vals=[k["id"],
      (f'=IFERROR(VLOOKUP($A{r},{SNAP},2,FALSE),"")',k["kw"]),
      (f'=IFERROR(VLOOKUP($A{r},{SNAP},3,FALSE),"")',k["cat"]),
      (f'=IFERROR(VLOOKUP($A{r},{SNAP},4,FALSE),"")',k["band"]),
      (f'=IFERROR(VLOOKUP($A{r},{SNAP},5,FALSE),0)',k["ceil"]),
      (f'=IFERROR(VLOOKUP($A{r},{SNAP},6,FALSE),"")',to_excel(k["launch"])),
      (f"='监控结论总览'!$B$4-F{r}",k["grace_days"]),
      (f'=IFERROR(VLOOKUP($A{r},{SNAP},7,FALSE),0)',k["r3"]),
      (f'=IFERROR(VLOOKUP($A{r},{SNAP},8,FALSE),0)',k["r2"]),
      (f'=IFERROR(VLOOKUP($A{r},{SNAP},9,FALSE),0)',k["r1"]),
      (f'=IFERROR(VLOOKUP($A{r},{SNAP},10,FALSE),0)',k["r0"]),
      (f'=K{r}-J{r}',k["wow"]),(f'=J{r}-I{r}',k["prev"]),(f'=K{r}-H{r}',k["cum"]),
      (f'=IF(K{r}<=E{r},"达标","失守")',k["band_status"]),
      (f'=IF(L{r}>=8,"大幅下跌",IF(L{r}>=3,"下跌",IF(L{r}<=-3,"上升","平稳")))',k["drop_grade"]),
      (f'=IF(N{r}>=5,"下行",IF(N{r}<=-5,"上行","平稳"))',k["trend"]),
      (f'=IFERROR(VLOOKUP($A{r},{CMP_SUM},2,FALSE),0)',k["comp_max"]),
      (f'=IF(AND(L{r}>=3,R{r}>=3),"是","否")',k["comp_raw"]),
      (f'=IF(C{r}="品牌词","是","否")',"是" if k["brand_hit"] else "否"),
      (f"=IF(AND(C{r}=\"新品词\",G{r}<='监控结论总览'!$B$6),1,0)",k["grace_hit"]),
      (f"=IF(ABS(L{r})<='监控结论总览'!$B$7,1,0)",k["algo_hit"]),
      (f'=IF(T{r}="是","否（品牌豁免）",S{r})',k["comp_eff"]),
      (f'=IF(V{r}=1,IF(P{r}="大幅下跌","下跌",IF(P{r}="下跌","平稳",P{r})),P{r})',k["drop_eff"]),
      (f'=IF(U{r}=1,"达标",O{r})',k["band_eff"]),
      (Z_FORMULA.format(r=r),k["alert"]),
      (f'=IF(Z{r}="红色预警","{ACTION["红色预警"]}",IF(Z{r}="橙色预警","{ACTION["橙色预警"]}",IF(Z{r}="黄色预警","{ACTION["黄色预警"]}",IF(Z{r}="无预警","{ACTION["无预警"]}",""))))',k["action"]),
      (f'=IF(Z{r}="红色预警","SEO运营专员",IF(Z{r}="橙色预警","站内搜索运营",IF(Z{r}="黄色预警","流量运营专员","站内搜索运营")))',k["owner"]),
      (f'=IF(Z{r}="红色预警","24小时内",IF(Z{r}="橙色预警","3个工作日内",IF(Z{r}="黄色预警","本周内","下周例行")))',k["sla"]),
      (f'=IF(T{r}="是",1,0)+U{r}+V{r}',k["exempt_count"]),
      (AE_FORMULA.format(r=r),k["exempt_note"])]
    fmts={6:"yyyy-mm-dd",7:INT,8:INT,9:INT,10:INT,11:INT,12:INT,13:INT,14:INT,18:INT,30:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,26,1,"判定口径",bold=True); ws.merge_cells("A26:AE26")
put(ws,27,1,"豁免优先","品牌词豁免改竞争判定、新品宽限改有效目标带、算法波动改有效跌幅；三条独立生效不重复降级"); ws.merge_cells("A27:AE27")
put(ws,28,1,"预警优先","红>橙>黄>无，按规则表首条命中；有效目标带/有效跌幅/有效竞争为豁免修正后输入"); ws.merge_cells("A28:AE28")
put(ws,29,1,"复核依据","全部判定可由附件01~05独立复算；W0周与算法更新窗口重合是豁免E3的全局前提"); ws.merge_cells("A29:AE29")
autowidth(ws,[10,20,9,9,9,12,11,9,9,9,9,10,10,12,10,10,9,11,12,10,11,11,12,11,10,10,56,13,10,10,26]); wrap_all(ws,1); ws.freeze_panes="A4"

# 分级预警与处置
ws=wb.create_sheet("分级预警与处置")
qh=["关键词ID","关键词","词类别","预警级别","有效目标带","近周跌幅(名)","趋势分级","有效竞争判定","豁免命中数","豁免说明","处置动作","责任岗位","处置时限","复核截止日"]
ws.cell(1,1,f"{ENTITY} · 分级预警与处置清单").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(qh))
for j,h in enumerate(qh,1): put(ws,3,j,h,bold=True,fill=HDR)
DET_R="'逐词判定明细'!$A$4:$AE$23"
for idx,k in enumerate(KWS):
    r=idx+4
    vals=[k["id"],
      (f'=IFERROR(VLOOKUP($A{r},{DET_R},2,FALSE),"")',k["kw"]),
      (f'=IFERROR(VLOOKUP($A{r},{DET_R},3,FALSE),"")',k["cat"]),
      (f'=IFERROR(VLOOKUP($A{r},{DET_R},26,FALSE),"")',k["alert"]),
      (f'=IFERROR(VLOOKUP($A{r},{DET_R},25,FALSE),"")',k["band_eff"]),
      (f'=IFERROR(VLOOKUP($A{r},{DET_R},12,FALSE),0)',k["wow"]),
      (f'=IFERROR(VLOOKUP($A{r},{DET_R},17,FALSE),"")',k["trend"]),
      (f'=IFERROR(VLOOKUP($A{r},{DET_R},23,FALSE),"")',k["comp_eff"]),
      (f'=IFERROR(VLOOKUP($A{r},{DET_R},30,FALSE),0)',k["exempt_count"]),
      (f'=IFERROR(VLOOKUP($A{r},{DET_R},31,FALSE),"")',k["exempt_note"]),
      (f'=IFERROR(VLOOKUP($A{r},{DET_R},27,FALSE),"")',k["action"]),
      (f'=IFERROR(VLOOKUP($A{r},{DET_R},28,FALSE),"")',k["owner"]),
      (f'=IFERROR(VLOOKUP($A{r},{DET_R},29,FALSE),"")',k["sla"]),
      (f'=IF(D{r}="红色预警",\'监控结论总览\'!$D$13,IF(D{r}="橙色预警",\'监控结论总览\'!$D$14,IF(D{r}="黄色预警",\'监控结论总览\'!$D$15,\'监控结论总览\'!$D$16)))',to_excel(k["deadline"]))]
    fmts={6:INT,9:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j) or ("yyyy-mm-dd" if j==14 else None))
put(ws,27,1,"清单闭合",bold=True); ws.merge_cells("A27:D27")
for row,s in enumerate(ALERT_ORDER,28):
    put(ws,row,1,s); put(ws,row,2,(f'=COUNTIF($D$4:$D$23,A{row})',CNT[s]),fmt=INT); put(ws,row,3,(f'=B{row}/20',CNT[s]/20),fmt=PCT6)
put(ws,32,1,"合计",bold=True); put(ws,32,2,("=SUM(B28:B31)",20),fmt=INT,bold=True); put(ws,32,3,("=SUM(C28:C31)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[10,20,9,10,10,10,9,13,10,24,60,13,10,12]); wrap_all(ws,1)

# 豁免规则核验
ws=wb.create_sheet("豁免规则核验")
eh=["关键词ID","关键词","词类别","E1品牌词豁免","E2新品宽限豁免","E3算法波动豁免","豁免命中数","豁免影响说明"]
ws.cell(1,1,f"{ENTITY} · 豁免规则逐词核验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(eh))
for j,h in enumerate(eh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,k in enumerate(KWS):
    r=idx+4
    vals=[k["id"],
      (f'=IFERROR(VLOOKUP($A{r},{DET_R},2,FALSE),"")',k["kw"]),
      (f'=IFERROR(VLOOKUP($A{r},{DET_R},3,FALSE),"")',k["cat"]),
      (f'=IF(VLOOKUP($A{r},{DET_R},20,FALSE)="是","命中","未命中")',"命中" if k["brand_hit"] else "未命中"),
      (f'=IF(VLOOKUP($A{r},{DET_R},21,FALSE)=1,"命中","未命中")',"命中" if k["grace_hit"] else "未命中"),
      (f'=IF(VLOOKUP($A{r},{DET_R},22,FALSE)=1,"命中","未命中")',"命中" if k["algo_hit"] else "未命中"),
      (f'=IF(D{r}="命中",1,0)+IF(E{r}="命中",1,0)+IF(F{r}="命中",1,0)',k["exempt_count"]),
      k["impacts"]]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=INT if j==7 else None)
put(ws,26,1,"豁免规则汇总",bold=True); ws.merge_cells("A26:D26")
for j,h in enumerate(["豁免规则","命中关键词数","命中明细","占比"],1): put(ws,27,j,h,bold=True,fill=HDR)
rule_ids={
 "E1品牌词豁免":[k["id"] for k in KWS if k["brand_hit"]],
 "E2新品宽限豁免":[k["id"] for k in KWS if k["grace_hit"]],
 "E3算法波动豁免":[k["id"] for k in KWS if k["algo_hit"]],
}
for row,(name,ids) in enumerate(rule_ids.items(),28):
    col={"E1品牌词豁免":"D","E2新品宽限豁免":"E","E3算法波动豁免":"F"}[name]
    put(ws,row,1,name); put(ws,row,2,(f'=COUNTIF(${col}$4:${col}$23,"命中")',len(ids)),fmt=INT)
    put(ws,row,3,"、".join(ids)); put(ws,row,4,(f'=B{row}/20',len(ids)/20),fmt=PCT6)
put(ws,32,1,"合计",bold=True); put(ws,32,2,("=SUM(B28:B30)",E1+E2+E3),fmt=INT,bold=True)
put(ws,32,3,f"命中总次数={EXEMPT_TOTAL}（=逐词豁免命中数合计），一词可命中多条")
put(ws,32,4,(f"=B32/20",EXEMPT_TOTAL/20),fmt=PCT6)
autowidth(ws,[10,20,9,13,14,14,10,80]); wrap_all(ws,1)

# 竞争性恶化核验
ws=wb.create_sheet("竞争性恶化核验")
dh=["关键词ID","关键词","竞品名称","竞品类目","W-1排名","W0排名","竞品名次提升(名)","构成恶化证据"]
ws.cell(1,1,f"{ENTITY} · Top3竞品排名与竞争性恶化证据").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(dh))
for j,h in enumerate(dh,1): put(ws,3,j,h,bold=True,fill=HDR)
er=4
for k in KWS:
    for name,cat,w1,w0 in COMPS[k["id"]]:
        vals=[k["id"],k["kw"],name,cat,w1,w0,(f'=E{er}-F{er}',w1-w0),(f'=IF(G{er}>={COMP_GAIN},"是","否")',"是" if w1-w0>=COMP_GAIN else "否")]
        fmts={5:INT,6:INT,7:INT}
        for j,v in enumerate(vals,1): put(ws,er,j,v,fmt=fmts.get(j))
        er+=1
put(ws,65,1,"按关键词汇总",bold=True); ws.merge_cells("A65:H65")
sh=["关键词ID","竞品最高升幅(名)","我方近周跌幅(名)","竞争性恶化初判","品牌词豁免","有效竞争判定","判定说明"]
for j,h in enumerate(sh,1): put(ws,66,j,h,bold=True,fill=HDR)
for idx,k in enumerate(KWS):
    r=66+idx; base=4+3*idx
    vals=[k["id"],
      (f"=MAX($G${base}:$G${base+2})",k["comp_max"]),
      (f"=IFERROR(VLOOKUP($A{r},'逐词判定明细'!$A$4:$L$23,12,FALSE),0)",k["wow"]),
      (f'=IF(AND(C{r}>={COMP_GAIN},B{r}>={COMP_GAIN}),"是","否")',k["comp_raw"]),
      (f'=IF(VLOOKUP($A{r},\'逐词判定明细\'!$A$4:$C$23,3,FALSE)="品牌词","是","否")',"是" if k["brand_hit"] else "否"),
      (f'=IF(E{r}="是","否（品牌豁免）",D{r})',k["comp_eff"]),
      ("品牌豁免：初判'是'改判'否（品牌豁免）'" if k["brand_hit"] and k["comp_raw"]=="是"
       else "品牌词豁免竞争判定（本无恶化证据）" if k["brand_hit"]
       else "我方跌幅≥3且竞品升幅≥3，判为竞争性恶化" if k["comp_raw"]=="是"
       else "未达恶化门槛")]
    fmts={2:INT,3:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,88,1,"证据闭合",bold=True); ws.merge_cells("A88:F88")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,89,j,h,bold=True,fill=HDR)
vchecks=[
 ("竞品记录数","=COUNTA(A4:A63)",60,"=60",60,"20词×3竞品=60条"),
 ("恶化证据数",'=COUNTIF(H4:H63,"是")',5,"=5",5,"竞品升幅≥3的记录数"),
 ("汇总词数","=COUNTA(A66:A85)",20,"=20",20,"20词全覆盖"),
 ("有效恶化词数",'=COUNTIF(F66:F85,"是")',4,"=4",4,"有效竞争判定=是"),
 ("品牌豁免词数",'=COUNTIF(E66:E85,"是")',3,"=3",3,"品牌词3个"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(vchecks,90):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[10,20,18,14,10,10,14,12,10,20,60,12,10,12,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# 口径与复核说明（含关键词库与排名快照，VLOOKUP锚点）
ws=wb.create_sheet("口径与复核说明")
ws.cell(1,1,f"{ENTITY} · 口径说明与源数据快照").font=TF; ws.merge_cells("A1:J1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("判定优先级","豁免规则先于预警分级；预警按红>橙>黄>无首条命中"),
 ("监测周期",f"W0=2026-12-07~12-13，报告基准日2026-12-14；连续4周W-3~W0"),
 ("目标带","TOP3/TOP10/TOP20，当前排名≤目标上限为达标；阈值3/10/20"),
 ("跌幅分级","近周跌幅=W0−W-1；≥8大幅、3~7下跌、|Δ|≤2平稳、≤−3上升"),
 ("趋势分级","四周累计跌幅=W0−W-3；≥5下行、≤−5上行、其余平稳"),
 ("豁免E1","品牌词：竞争性恶化判定强制为'否（品牌豁免）'"),
 ("豁免E2",f"新品词上线≤{GRACE_DAYS}天：目标带失守不触发预警，有效目标带按达标"),
 ("豁免E3",f"W0算法更新窗口且|近周跌幅|≤{ALGO_TOL}名：跌幅分级降一级"),
 ("竞争恶化","我方近周跌幅≥{COMP_GAIN}名且Top3竞品最高升幅≥{COMP_GAIN}名"),
 ("预警规则","红/橙/黄/无互斥；处置时限与岗位以附件05矩阵为准"),
 ("统计口径","百分比0.000000%；所有计数与分级闭合差为0"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(18,1,"关键词库与排名快照（附件02/03合并只读镜像）").font=TF; ws.merge_cells("A18:J18")
snap_headers=["关键词ID","关键词","词类别","目标带","目标上限","上线日期","W-3排名","W-2排名","W-1排名","W0排名"]
for j,h in enumerate(snap_headers,1): put(ws,19,j,h,bold=True,fill=HDR)
for row,k in enumerate(KWS,20):
    vals=[k["id"],k["kw"],k["cat"],k["band"],k["ceil"],k["launch"],k["r3"],k["r2"],k["r1"],k["r0"]]
    fmts={5:INT,6:"yyyy-mm-dd",7:INT,8:INT,9:INT,10:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(42,1,"竞品快照说明").font=TF; ws.merge_cells("A42:J42")
put(ws,43,1,"竞品明细见「竞争性恶化核验」表：20词×Top3=60条W-1/W0排名；竞品升幅=W-1−W0，正值为提升")
put(ws,44,1,"豁免与分级复核：逐词判定明细保留原始观测与豁免修正后输入，可独立重算")
autowidth(ws,[22,30,16,14,12,14,10,10,10,10]); wrap_all(ws,1)

# Save and independent readback validation.
name="关键词排名周度监控报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
# Recompute final alerts from read-back evidence fields.
detail=wv["逐词判定明细"]
for idx,k in enumerate(KWS,4):
    band_eff=detail.cell(idx,25).value; drop_eff=detail.cell(idx,24).value
    trend=detail.cell(idx,17).value; comp=detail.cell(idx,23).value
    expected=alert_of(band_eff,drop_eff,trend,"是" if comp=="是" else "否")
    assert expected == detail.cell(idx,26).value,(idx,expected,detail.cell(idx,26).value)
assert sum(wv["分级预警与处置"].cell(r,2).value for r in range(28,32)) == 20
assert all(wv["监控结论总览"].cell(r,5).value == "通过" for r in range(39,44))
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
ids_text={s:"、".join(k["id"] for k in KWS if k["alert"]==s) for s in ALERT_ORDER}
CAT_IDS={c:"、".join(k["id"] for k in KWS if k["cat"]==c) for c in CATEGORIES}
ALERT_PCT={s:pct6(D(CNT[s])/D(len(KWS))) for s in ALERT_ORDER}
BAND_PCT={s:pct6(D(BAND[s])/D(len(KWS))) for s in ("达标","失守")}
DG_PCT={s:pct6(D(DG[s])/D(len(KWS))) for s in DG}
TR_PCT={s:pct6(D(TR[s])/D(len(KWS))) for s in TR}
WOW_MEAN=D(sum(WOWS))/D(len(KWS))
TODAY=date.today().isoformat()

stats_core={
 "keyword_total":len(KWS),"week_count":len(WEEKS),"observation_total":len(KWS)*len(WEEKS),
 "category_counts":{c:CAT_CNT[c] for c in CATEGORIES},"category_ids":CAT_IDS,
 "band_status_counts":{s:BAND[s] for s in ("达标","失守")},"band_status_pct6":BAND_PCT,
 "band_eff_counts":{s:BANDE[s] for s in ("达标","失守")},
 "drop_grade_counts":{s:DG[s] for s in ("大幅下跌","下跌","平稳","上升")},"drop_grade_pct6":DG_PCT,
 "drop_eff_counts":{s:DGE[s] for s in ("大幅下跌","下跌","平稳","上升")},
 "trend_counts":{s:TR[s] for s in ("下行","平稳","上行")},"trend_pct6":TR_PCT,
 "alert_counts":{s:CNT[s] for s in ALERT_ORDER},"alert_ids":{s:ids_text[s].split("、") for s in ALERT_ORDER},
 "alert_pct6":ALERT_PCT,"alerted_total":sum(CNT[s] for s in ("红色预警","橙色预警","黄色预警")),
 "comp_raw_yes":sum(1 for k in KWS if k["comp_raw"]=="是"),
 "comp_eff_counts":{s:COMP_EFF[s] for s in COMP_EFF},
 "comp_evidence_rows":sum(1 for k in KWS for g in [x[2]-x[3] for x in COMPS[k["id"]]] if g>=COMP_GAIN),
 "exemption_hits":{"E1_brand":E1,"E2_new_grace":E2,"E3_algo":E3},"exemption_total_hits":EXEMPT_TOTAL,
 "wow_min":min(WOWS),"wow_max":max(WOWS),"wow_sum":sum(WOWS),"wow_mean":float(WOW_MEAN),
 "wow_mean_2dp":float(WOW_MEAN.quantize(Decimal("0.01"),rounding=ROUND_HALF_UP)),
 "wow_stdev_s":float(D(str(WOW_STDEV)).quantize(Decimal("0.000001"),rounding=ROUND_HALF_UP)),
 "new_product_grace_days":GRACE_DAYS_MAP,
 "competitor_rows":sum(len(v) for v in COMPS.values()),
}
CLOSURE_DIFFS={
 "alert_sum":sum(CNT.values())-len(KWS),
 "band_sum":BAND["达标"]+BAND["失守"]-len(KWS),
 "band_eff_sum":BANDE["达标"]+BANDE["失守"]-len(KWS),
 "drop_grade_sum":sum(DG.values())-len(KWS),
 "drop_eff_sum":sum(DGE.values())-len(KWS),
 "trend_sum":sum(TR.values())-len(KWS),
 "comp_eff_sum":sum(COMP_EFF.values())-len(KWS),
 "exemption_total":(E1+E2+E3)-EXEMPT_TOTAL,
 "observation_total":len(KWS)*len(WEEKS)-80,
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc="搜索与站内流量运营工作流是「流量运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖关键词目标设定、排名监测、搜索词分析、否定词与收割词管理、流量结构优化的全链路运营管理。"
roles="SEO运营专员、站内搜索运营、Amazon广告运营、流量运营经理、独立站运营"
ability_options="关键词排名监测 ||| 目标带/跌幅/趋势分级判定 ||| 豁免规则执行（新品/品牌/算法） ||| 竞争性恶化识别 ||| 分级预警与处置建议"

prompt=f"""你是{ENTITY}站内搜索运营专员。品牌为{COMPANY}旗下母婴品牌{ENTITY}。2026-12-14为W0监测周（2026-12-07至12-13）排名监测报告基准日，需对20个在监关键词完成连续4周（W-3至W0）排名监测复盘，输出《关键词排名周度监控报告.xlsx》，供SEO运营经理周度例会与搜索流量专项复盘使用。

现提供：附件01监控任务书与判定规则；附件02关键词库与目标带（20词，含词类别、目标带与上线日期）；附件03周度排名监测数据（20词×4周排名矩阵，W0周与平台算法更新窗口重合）；附件04搜索结果页竞争对手快照（每词Top3竞品W-1/W0排名）；附件05预警分级与处置规则矩阵。

请完成：①按周窗口复算每词近周跌幅（W0排名−W-1排名）、上周跌幅与四周累计跌幅，并按目标带上限判定目标带状态（达标/失守）；②按口径分级：跌幅分级（近周跌幅≥8大幅下跌、3~7下跌、|Δ|≤2平稳、≤−3上升）、趋势分级（四周累计跌幅≥5下行、≤−5上行、其余平稳）；③执行三条豁免规则：品牌词豁免竞争性恶化判定、新品词上线≤56天目标带失守不预警、W0算法更新窗口内|近周跌幅|≤10名时跌幅分级降一级；④竞争性恶化识别：我方近周跌幅≥3名且Top3竞品最高升幅≥3名判为是，品牌词强制为否；⑤按规则表输出红/橙/黄/无预警，给出处置动作、责任岗位、时限与复核截止日；⑥完成计数、占比与勾稽闭合校验。

注意：本题只做排名监测与预警分级，不做关键词扩充、否定词管理或流量结构优化方案。排名为搜索结果页自然名次（越小越靠前）；所有分级阈值、豁免条件与预警规则以附件01/05为准；百分比保留6位小数；所有数字须可由附件01~05独立复算。"""

golden=f"""《关键词排名周度监控报告》目标结论
（{ENTITY} · W0周2026-12-07~12-13 · 报告基准日2026-12-14）

一、总体结论
20个在监关键词完成4周（W-3至W0）排名复盘。目标带达标6词、失守14词；综合预警为红色4词、橙色6词、黄色5词、无预警5词，四级合计20词。竞争性恶化有效判定4词（KW-04、KW-11、KW-12、KW-13）；品牌词3词（KW-01/02/03）竞争判定整体豁免为"否（品牌豁免）"，其中KW-03初判"是"（我方跌3名、优奇鹿旗舰店升5名）被豁免改判。

二、分级判定
跌幅分级（原始）：大幅下跌7词（KW-05/07/15/16/17/18/20）、下跌9词、平稳3词、上升1词（KW-10）。经算法豁免修正后：大幅下跌3词、下跌4词、平稳12词、上升1词。趋势分级：下行13词、平稳6词、上行1词。近周跌幅均值5.85名、最大13名、样本标准差{WOW_STDEV:.4f}名。

三、豁免执行
E1品牌词豁免命中3词（KW-01/02/03）：KW-03竞争性恶化初判"是"（我方跌3名、优奇鹿旗舰店升5名）被改判"否（品牌豁免）"，避免升级红色预警。E2新品宽限命中3词（KW-12上线56天边界、KW-14上线49天、KW-15上线35天）：目标带失守不触发预警，KW-12/15仍因跌幅或竞争判定得橙/黄，KW-14完全无预警；KW-13上线63天超宽限不适用。E3算法波动豁免命中17词（|近周跌幅|≤10名），其中10词跌幅分级实际降级（KW-04/06/07/09/11/12/13/14/15/19）。

四、竞争性恶化识别
有效恶化4词：KW-04（康贝贝母婴升4名）、KW-11（宝贝多优选升4名）、KW-12（可心蕾旗舰店升4名）、KW-13（贝比赞旗舰店升4名）。竞品升幅≥3名的证据记录共5条（含KW-03品牌豁免判例）。

五、预警与处置
红色预警4词：KW-04（竞争恶化+失守）、KW-05（失守+大幅下跌13名）、KW-11（竞争恶化+失守）、KW-20（失守+大幅下跌13名），24小时内处置、复核截止2026-12-15。橙色预警6词：KW-07/17/18（失守+下跌）、KW-12/13（竞争恶化）、KW-16（达标+大幅下跌11名），3个工作日内处置、截止2026-12-17。黄色预警5词：KW-03/06/09/15/19，截止2026-12-18。无预警5词：KW-01/02/08/10/14，截止2026-12-21例行复核。

六、交付要求
交付物须保留20词逐词判定（原始观测、豁免修正前后输入、预警级别）、预警处置清单、豁免规则核验、竞争恶化证据与闭合校验。校验表须闭合20词、80个观测点、预警四级合计20、目标带达标+失守=20、豁免命中总次数23，所有勾稽差为0。"""

steps=[
 "锁定口径：以2026-12-14为报告基准日，W0=2026-12-07~12-13与平台算法更新窗口重合；目标带上限3/10/20、新品宽限56天、算法豁免跌幅上限10名以附件01为准。",
 "复算排名指标：从附件03矩阵取20词×4周排名，计算近周跌幅（W0−W-1）、上周跌幅与四周累计跌幅，判定目标带状态（当前排名≤目标上限为达标）。",
 "分级判定：按跌幅分级（≥8大幅/3~7下跌/|Δ|≤2平稳/≤−3上升）与趋势分级（累计≥5下行/≤−5上行/其余平稳）逐词判定。",
 "执行豁免：品牌词竞争性恶化判定强制为否；新品词上线≤56天目标带失守不预警；W0算法周|近周跌幅|≤10名跌幅分级降一级。",
 "竞争性恶化与预警：从附件04取每词Top3竞品W-1/W0排名算最高升幅，我方跌幅≥3且竞品升幅≥3判恶化；按红/橙/黄/无规则表输出预警级别、处置动作、岗位与时限。",
 "编制报告与闭合：输出逐词判定明细、预警处置清单、豁免核验、竞争恶化证据与勾稽校验；复核20词、80个观测点、预警四级合计与豁免命中闭合差均为0。",
]

rubrics=[
 ["排名监测数据完整性与口径正确","20词×4周=80个观测点全部纳入；周窗口W-3~W0首尾日计入，报告基准日2026-12-14；排名为自然名次越小越靠前","周度监测是报告底座，观测点缺失或窗口口径错误会传导至全部下游判定","附件02/03关键词库与排名矩阵、交付物口径与复核说明/逐词判定明细","80个观测点、20词、4周窗口，容差±0","允许调整快照展示形式，但每词4个周排名必须可回溯到附件03","漏词、把W0当单日采集、或把名次方向理解反——监测口径错误"],
 ["目标带/跌幅/趋势分级判定正确","目标带达标6词/失守14词；跌幅分级大幅7/下跌9/平稳3/上升1；趋势下行13/平稳6/上行1；判据为当前排名≤上限、近周跌幅=W0−W-1、累计=W0−W-3","三维分级是预警判定的直接输入，阈值与方向必须与规则表一致","附件01判定规则、交付物逐词判定明细","达标6/失守14、分级分布如上，容差±0","允许合并展示分级列，但每词三项分级必须齐全可复算","用周均值代替周环比、把名次变小当下跌、或漏掉四周趋势维——分级判定错误"],
 ["豁免规则执行正确","E1品牌词3词豁免竞争判定；E2新品宽限3词（KW-12上线56天边界、KW-14 49天、KW-15 35天）；E3算法豁免17词（|跌幅|≤10名，其中10词实际降级）；KW-13上线63天不适用","豁免规则决定有效输入，边界判例（恰56天、恰10名、恰63天）是本题核心区分点","附件01豁免规则、交付物豁免规则核验/逐词判定明细","E1=3、E2=3、E3=17、命中总次数23，容差±0","允许豁免说明措辞不同，但命中条件与生效维度不得改变","把新品宽限理解为所有新品词永久豁免、或把算法豁免扩大到全部波动——豁免执行错误"],
 ["竞争性恶化识别正确","有效判定4词（KW-04/11/12/13）；我方近周跌幅≥3名且Top3竞品最高升幅≥3名；KW-03竞品升5名但品牌豁免改判否","竞争性恶化把我方下跌归因到竞品动作，是红/橙预警的重要触发路径","附件04竞品快照、交付物竞争性恶化核验","有效恶化4词、竞品升幅≥3证据5条、品牌豁免1词，容差±0","允许列出更多竞品观察位次，但Top3范围与升幅口径不得改变","只看我方跌幅不看竞品、或把品牌词也算入恶化——识别口径错误"],
 ["分级预警判定正确","红4词（KW-04/05/11/20）、橙6词（KW-07/12/13/16/17/18）、黄5词（KW-03/06/09/15/19）、无5词；按规则表首条命中、四级互斥","预警级别决定处置资源投入，必须用豁免修正后的有效输入判定","附件01预警规则、交付物逐词判定明细/分级预警与处置","四级分布4/6/5/5合计20，容差±0","允许调整列顺序，但每词级别、触发条件与判定路径必须可追溯","用原始跌幅代替有效跌幅判预警、或把多级条件混在一起——预警判定错误"],
 ["处置建议与SLA编排合理","红24小时内SEO运营专员、橙3个工作日内站内搜索运营、黄本周内流量运营专员、无下周例行；复核截止日2026-12-15/17/18/21","分级预警必须落到可执行动作、责任人与时限，否则无法进入周度例会","附件05预警分级矩阵、交付物分级预警与处置","四级时限与岗位与矩阵一致，截止日对应关系正确，容差±0","允许细化动作描述，但级别-时限-岗位映射不得改变","只给级别不给动作时限，或所有预警统一处理——处置编排失败"],
 ["豁免判例边界处理正确","KW-12上线恰56天计入宽限仍因竞争恶化得橙；KW-13上线63天不适用宽限；KW-16近周跌幅11名超算法豁免上限仍判大幅；KW-05/20跌幅13名不豁免","边界判例是区分'机械套规则'与'正确执行规则'的关键","交付物豁免规则核验/逐词判定明细","四个判例结论与stats一致，容差±0","允许文字说明边界含≤判定，但数值边界不得移动","把56天判为超期、把10名判为豁免上限之外、或把63天判入宽限——边界错误"],
 ["多源交叉与勾稽闭合","20词、80观测点、预警四级合计20、目标带达标+失守=20、豁免命中总次数23=品牌3+新品3+算法17、竞争判定三态合计20，勾稽差全为0","监控报告必须可复算，闭合校验是审计可信度的底线","交付物监控结论总览/各表闭合校验区","所有闭合差=0，容差±0","允许增加更多校验项，但不得改变分母与互斥分类","只给结论不给校验、或闭合差非零——统计可信度失败"],
 ["报告结构与证据可追溯性","交付物含逐词判定明细（原始观测+豁免修正前后输入+预警）、预警处置清单、豁免核验、竞争恶化证据、口径说明快照六表","审计底稿要求每个结论可回溯到原始观测与规则判据","交付物六个工作表、附件01~05","六表齐全，逐词31列判定字段完整，容差±0","允许调整表顺序与列宽，但证据链（观测→分级→豁免→预警→处置）不得断","只有汇总结论没有逐词证据，或豁免修正前后输入不可见——可追溯性失败"],
 ["周度运营洞察与下周行动建议（加分项）","基于实算结果提出至少1条治理建议，如对KW-05/20真实大幅下跌启动内容与外链修复、对KW-04/11/12/13竞争恶化词加密竞品监测、把算法周小幅波动词纳入下周复核而非立即处置","加分项考察把监控底稿转化为下周运营决策的能力","交付物监控结论总览、分级预警与处置、豁免规则核验","建议须引用具体关键词、名次、级别或豁免判例，不得为空泛表述","允许其他等价洞察，如按预警级别排期或复盘算法窗口噪声","只复述结论、无数据支撑，或建议绕过豁免规则直接处置——不构成加分"],
]

spec={
 "tid":TID,"s2":"搜索与站内流量运营工作流","s3":"监控关键词排名","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"6年以上电商搜索流量与SEO运营经验，主导过关键词排名监测体系建设与周度/月度排名复盘；熟悉目标带管理、周环比跌幅与多周趋势判定、品牌词/新品词/算法波动豁免规则、SERP竞争性恶化归因，以及红/橙/黄分级预警与处置SLA编排；能够基于多周排名快照与竞品SERP数据输出可复算、可追溯的关键词排名周度监控报告。",
 "prompt":prompt,
 "attach_list":"附件01_监控任务书与判定规则.xlsx；附件02_关键词库与目标带.xlsx；附件03_周度排名监测数据.xlsx；附件04_搜索结果页竞争对手.xlsx；附件05_预警分级与处置规则矩阵.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为关键词排名周度监控不是单表排名罗列。附件01固化目标带/跌幅/趋势阈值、三条豁免规则与预警分级规则；附件02提供20词的词类别、目标带、目标上限与上线日期（新品宽限判定输入）；附件03提供20词×4周=80个排名观测点与周窗口定义；附件04提供每词Top3竞品W-1/W0排名（竞争性恶化判定输入）；附件05固化预警级别到处置时限/岗位/动作/升级路径的映射。缺任一附件，分级判定、豁免执行、竞争恶化识别或处置编排均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"关键词排名周度监控报告.xlsx（deliverables/，6个工作表：监控结论总览/逐词判定明细/分级预警与处置/豁免规则核验/竞争性恶化核验/口径与复核说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含6张工作表：总览给出监测周期、阈值参数、预警分布与闭合校验；逐词判定明细保留20词的原始排名观测、跌幅/趋势分级、豁免修正前后输入与预警级别；预警处置清单给出处置动作、岗位、时限与复核截止日；豁免核验逐词核对E1/E2/E3命中；竞争恶化核验保留60条竞品证据与逐词汇总；口径说明保存规则文本与关键词库排名快照。该底稿是周度例会与专项复盘的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"SEO运营专员"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="关键词排名监测 \\|\\|\\| 目标带/跌幅/趋势分级判定 \\|\\|\\| 豁免规则执行（新品/品牌/算法） \\|\\|\\| 竞争性恶化识别 \\|\\|\\| 分级预警与处置建议 [5/5]"
task_md=f'''---
title: 监控关键词排名 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 监控关键词排名 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 搜索与站内流量运营工作流 |
| 三级Skill | 监控关键词排名 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 关键词排名周度监控。W0监测周为2026-12-07至12-13（与平台算法更新窗口重合），报告基准日2026-12-14，对象为20个在监关键词（品牌词3/核心词8/新品词4/长尾词5）的连续4周排名复盘。任务链路为周度排名观测→目标带/跌幅/趋势分级→豁免规则执行（品牌/新品/算法）→竞争性恶化识别→红/橙/黄/无分级预警与处置编排→勾稽闭合。

## 与同波其他题区隔

- 本题只做**排名监测与分级预警**，不做关键词扩充、否定词管理、流量结构优化或标题优化。
- 核心证据是20词×4周=80个排名观测点、每词Top3竞品W-1/W0快照、三条豁免规则与预警分级矩阵。
- 场景锚点为**周度例行监控**（W0周与算法更新窗口重合的特殊周），不是大促专项排名复盘或新品上市单词追踪。
- 同s2组一T1/T2为商品搜索词分析（流量/转化/否定词/收割词），组二T4为广告搜索词报告专项；本题属组三监控关键词排名，meta与场景均不重叠。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组三契约；`ability_pick=[0,1,2,3,4]`，剥 `[5/6]` 后缀写 5 项，builder 合成 `[5/5]`。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 关键词：20词；观测点：4周×20=80；类别：品牌{CAT_CNT["品牌词"]}/核心{CAT_CNT["核心词"]}/新品{CAT_CNT["新品词"]}/长尾{CAT_CNT["长尾词"]}。
- 目标带：达标{BAND["达标"]}、失守{BAND["失守"]}；有效目标带（豁免后）达标{BANDE["达标"]}、失守{BANDE["失守"]}。
- 跌幅分级（原始）：大幅{DG["大幅下跌"]}/下跌{DG["下跌"]}/平稳{DG["平稳"]}/上升{DG["上升"]}；有效跌幅：大幅{DGE["大幅下跌"]}/下跌{DGE["下跌"]}/平稳{DGE["平稳"]}/上升{DGE["上升"]}。
- 趋势：下行{TR["下行"]}、平稳{TR["平稳"]}、上行{TR["上行"]}。
- 预警：红{CNT["红色预警"]}（{ids_text["红色预警"]}）、橙{CNT["橙色预警"]}（{ids_text["橙色预警"]}）、黄{CNT["黄色预警"]}（{ids_text["黄色预警"]}）、无{CNT["无预警"]}（{ids_text["无预警"]}），合计{sum(CNT.values())}。
- 竞争性恶化：初判"是"{stats_core["comp_raw_yes"]}词（含品牌豁免KW-03）、有效判定{COMP_EFF["是"]}词、品牌豁免标记{COMP_EFF["否（品牌豁免）"]}词；竞品升幅≥3证据{stats_core["comp_evidence_rows"]}条。
- 豁免：E1品牌{E1}、E2新品宽限{E2}、E3算法波动{E3}，命中总次数{EXEMPT_TOTAL}；新品宽限天数判例 KW-12=56/KW-13=63/KW-14=49/KW-15=35。
- 近周跌幅：最小{min(WOWS)}、最大{max(WOWS)}、合计{sum(WOWS)}、均值{WOW_MEAN:.2f}、样本标准差{WOW_STDEV:.4f}。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_监控任务书与判定规则.xlsx、附件02_关键词库与目标带.xlsx、附件03_周度排名监测数据.xlsx、附件04_搜索结果页竞争对手.xlsx、附件05_预警分级与处置规则矩阵.xlsx
- `deliverables/`（1）：关键词排名周度监控报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 监控关键词排名 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 监控关键词排名

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 搜索与站内流量运营工作流 |
| 三级Skill | 监控关键词排名 |
| 场景 | 关键词排名周度监控：20词×4周观测、目标带/跌幅/趋势分级、三条豁免规则、竞争性恶化识别、红/橙/黄/无分级预警 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：关键词排名监测、目标带/跌幅/趋势分级判定、豁免规则执行（新品/品牌/算法）、竞争性恶化识别、分级预警与处置建议。
- ability_pick=[0,1,2,3,4]；ability_options 剥 `[5/6]` 后缀写 5 项，builder 合成 `[5/5]`；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 监测周期：W0=2026-12-07~12-13（与平台算法更新窗口重合），报告基准日2026-12-14；连续4周W-3~W0。
- 对象：20词×4周=80观测点；品牌词3/核心词8/新品词4/长尾词5。
- 目标带：TOP3/TOP10/TOP20（上限3/10/20），当前排名≤上限为达标。
- 跌幅分级：近周跌幅≥8大幅、3~7下跌、|Δ|≤2平稳、≤−3上升；趋势：累计≥5下行、≤−5上行。
- 豁免：E1品牌词→竞争判定豁免；E2新品词上线≤56天→目标带失守不预警；E3算法周|跌幅|≤10名→跌幅降一级。
- 竞争恶化：我方近周跌幅≥3名且Top3竞品最高升幅≥3名。
- 预警：红/橙/黄/无互斥，处置时限24小时/3工作日/本周/下周例行。

## 与同波题目的实质区隔

本题是「监控关键词排名」P1题（组三meta），做周度排名监测与分级预警，不做关键词扩充、否定词/收割词管理、流量结构优化或标题优化。与组一T1/T2商品搜索词分析（站内搜索词流量/转化/否定词）、组二T4广告搜索词报告专项（付费搜索词分类/效率/否定层级）场景、数据与产出均不重叠；本题场景锚点为W0周与算法更新窗口重合的周度例行监控。

## 关键数字（stats.json实算）

- 结论：红{CNT["红色预警"]}（{ids_text["红色预警"]}）、橙{CNT["橙色预警"]}（{ids_text["橙色预警"]}）、黄{CNT["黄色预警"]}（{ids_text["黄色预警"]}）、无{CNT["无预警"]}（{ids_text["无预警"]}）；合计{sum(CNT.values())}，闭合差{CLOSURE_DIFFS["alert_sum"]}。
- 判定：目标带达标{BAND["达标"]}/失守{BAND["失守"]}；有效达标{BANDE["达标"]}/失守{BANDE["失守"]}。
- 分级：原始跌幅大幅{DG["大幅下跌"]}/下跌{DG["下跌"]}/平稳{DG["平稳"]}/上升{DG["上升"]}；有效跌幅大幅{DGE["大幅下跌"]}/下跌{DGE["下跌"]}/平稳{DGE["平稳"]}/上升{DGE["上升"]}；趋势下行{TR["下行"]}/平稳{TR["平稳"]}/上行{TR["上行"]}。
- 豁免：E1={E1}、E2={E2}、E3={E3}，命中总次数{EXEMPT_TOTAL}；判例KW-12=56天/KW-13=63天/KW-16跌幅11名。
- 竞争：有效恶化{COMP_EFF["是"]}词；品牌豁免{COMP_EFF["否（品牌豁免）"]}词；竞品证据{stats_core["comp_evidence_rows"]}条。
- 跌幅：最小{min(WOWS)}、最大{max(WOWS)}、均值{WOW_MEAN:.2f}、标准差{WOW_STDEV:.4f}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_监控任务书与判定规则.xlsx、附件02_关键词库与目标带.xlsx、附件03_周度排名监测数据.xlsx、附件04_搜索结果页竞争对手.xlsx、附件05_预警分级与处置规则矩阵.xlsx
- deliverables/：关键词排名周度监控报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"report_date":REPORT_DATE.isoformat(),
 "week_windows":[{"week":n,"start":s.isoformat(),"end":e.isoformat()} for n,s,e in WEEKS],
 "algo_window":{"start":ALGO_START.isoformat(),"end":ALGO_END.isoformat()},
 "grace_days_threshold":GRACE_DAYS,"algo_tolerance":ALGO_TOL,
 "drop_thresholds":{"big":DROP_BIG,"mid":DROP_MID,"trend":TREND_LINE,"comp_gain":COMP_GAIN},
 "keyword_summary":{k["id"]:dict(kw=k["kw"],cat=k["cat"],band=k["band"],ceil=k["ceil"],launch=k["launch"].isoformat(),ranks=[k["r3"],k["r2"],k["r1"],k["r0"]],wow=k["wow"],cum=k["cum"],band_status=k["band_status"],drop_grade=k["drop_grade"],drop_eff=k["drop_eff"],trend=k["trend"],comp_max=k["comp_max"],comp_raw=k["comp_raw"],comp_eff=k["comp_eff"],brand_hit=k["brand_hit"],grace_hit=k["grace_hit"],grace_days=k["grace_days"],algo_hit=k["algo_hit"],band_eff=k["band_eff"],alert=k["alert"],owner=k["owner"],sla=k["sla"],deadline=k["deadline"].isoformat(),exempt_count=k["exempt_count"],exempt_note=k["exempt_note"]) for k in KWS},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"rank_direction":"自然名次，越小越靠前","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","results":stats["alert_counts"],"comp_eff":stats["comp_eff_counts"],"exemptions":stats["exemption_hits"],"wow_mean":stats["wow_mean_2dp"]},ensure_ascii=False))
