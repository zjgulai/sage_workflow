# -*- coding: utf-8 -*-
"""tid=7705056353157861171 — 从附件xlsx复算全部CX指标 -> cx-derived.json
口径实现见 附件06 指标口径定义（本脚本为其参考实现）
"""
import json, math, datetime as dt
import pandas as pd

ATT = "/Users/pray/project/xpert/answers/7705056353157861171/attachments"
OUT = "/Users/pray/project/xpert/answers/7705056353157861171/tmp/cx-derived.json"
Q3S, Q3E = "2025-07-01", "2025-09-30"

# ---------- 基础 ----------
SLA = {"Amazon-US": 12, "Amazon-EU": 12, "独立站Shopify": 8, "TikTok-Shop": 8,
       "MercadoLibre": 24, "天猫国际/京东": 8}
MELI_CH = "MercadoLibre"
RATE = {"USD": 7.10, "EUR": 7.80, "GBP": 9.20, "MXN": 0.41, "CNY": 1.0}

def hours(a, b):
    return (b - a).total_seconds() / 3600.0

def med(x):
    return float(x.median()) if len(x) else None

def mean(x):
    return float(x.mean()) if len(x) else None

def pctl(x, q):
    return float(x.quantile(q)) if len(x) else None

# ============ 附件01 工单 ============
tk = pd.read_excel(f"{ATT}/附件01_客服工单系统导出.xlsx", header=1)
tk = tk.iloc[:, :14]
tk.columns = ["工单号", "渠道", "创建时间", "首次响应时间", "解决时间", "问题分类",
              "商品品类", "优先级", "状态", "是否测试单", "是否垃圾邮件",
              "渠道上报FRT", "渠道上报单位", "备注"]
# 去尾部说明行
tk = tk[pd.to_numeric(tk["工单号"].astype(str).str[2:], errors="coerce").notna()].copy()
tk["工单号"] = tk["工单号"].astype(str).str.strip()

def parse_t(s):
    if s is None or (isinstance(s, float) and math.isnan(s)) or str(s).strip() == "":
        return None
    return dt.datetime.strptime(str(s).strip(), "%Y-%m-%d %H:%M:%S")

rows = []
for _, r in tk.iterrows():
    created = parse_t(r["创建时间"])
    first = parse_t(r["首次响应时间"])
    res = parse_t(r["解决时间"])
    if created is None:
        continue
    # MELI渠道时间戳为墨西哥城时间(UTC-6)，+6h换算UTC
    if r["渠道"] == MELI_CH:
        if first: first += dt.timedelta(hours=6)
        if res: res += dt.timedelta(hours=6)
        created += dt.timedelta(hours=6)
    ts_bad = (first is not None and first < created)
    rows.append({
        "工单号": r["工单号"], "渠道": r["渠道"], "created": created, "first": first,
        "res": res, "问题分类": r["问题分类"], "商品品类": r["商品品类"],
        "状态": r["状态"], "test": r["是否测试单"] == "是", "spam": r["是否垃圾邮件"] == "是",
        "ts_bad": ts_bad,
    })
tkdf = pd.DataFrame(rows)
tk_total_raw = len(tkdf)
valid = tkdf[~tkdf["test"] & ~tkdf["spam"]].copy()
excl_test = int(tkdf["test"].sum()); excl_spam = int(tkdf["spam"].sum())
ts_bad_n = int(valid["ts_bad"].sum())

# FRT：有首响、非时间戳异常的有效工单
frt_df = valid[(valid["first"].notna()) & (~valid["ts_bad"])].copy()
frt_df["frt_h"] = frt_df.apply(lambda r: hours(r["created"], r["first"]), axis=1)
# 解决时长：仅状态=已解决，非时间戳异常
res_df = valid[(valid["状态"] == "已解决") & (valid["res"].notna()) & (~valid["ts_bad"])].copy()
res_df["res_h"] = res_df.apply(lambda r: hours(r["created"], r["res"]), axis=1)

def ticket_metrics(df_frt, df_res, df_valid):
    out = {"n_valid": len(df_valid), "n_frt": len(df_frt), "n_res": len(df_res)}
    out["frt_mean"] = round(mean(df_frt["frt_h"]), 2)
    out["frt_median"] = round(med(df_frt["frt_h"]), 2)
    out["frt_p90"] = round(pctl(df_frt["frt_h"], 0.9), 2)
    if len(df_frt):
        sla_map = df_frt["渠道"].map(SLA)
        out["sla_rate"] = round(float((df_frt["frt_h"] <= sla_map).mean() * 100), 1)
    else:
        out["sla_rate"] = None
    out["res_mean"] = round(mean(df_res["res_h"]), 2)
    out["res_median"] = round(med(df_res["res_h"]), 2)
    out["resolve_rate"] = round(len(df_res) / len(df_valid) * 100, 1) if len(df_valid) else None
    return out

tk_overall = ticket_metrics(frt_df, res_df, valid)

# 分渠道
tk_by_ch = {}
for ch, g in valid.groupby("渠道"):
    gf = g[(g["first"].notna()) & (~g["ts_bad"])]
    gf = gf.assign(frt_h=gf.apply(lambda r: hours(r["created"], r["first"]), axis=1))
    gr = g[(g["状态"] == "已解决") & (g["res"].notna()) & (~g["ts_bad"])]
    gr = gr.assign(res_h=gr.apply(lambda r: hours(r["created"], r["res"]), axis=1))
    m = ticket_metrics(gf, gr, g)
    m["sla_h"] = SLA[ch]
    tk_by_ch[ch] = m

# 分周（按UTC创建日期，W1=07-01~07-07 ... W13=09-23~09-30）
def week_idx(dt_obj):
    d = dt_obj.date() if hasattr(dt_obj, "date") else dt_obj
    base = dt.date(2025, 7, 1)
    if d < base or d > dt.date(2025, 9, 30):
        return None
    w = (d - base).days // 7
    return min(w + 1, 13)

valid["week"] = valid["created"].apply(week_idx)  # created已还原为UTC
frt_week = frt_df.copy(); frt_week["week"] = frt_week["created"].apply(week_idx)
tk_week = []
for w in range(1, 14):
    gw = valid[valid["week"] == w]
    gf = frt_week[frt_week["week"] == w]
    if len(gw) == 0:
        continue
    sla_map = gf["渠道"].map(SLA)
    tk_week.append({"week": f"W{w}", "n_valid": int(len(gw)),
                    "frt_mean": round(mean(gf["frt_h"]), 2) if len(gf) else None,
                    "frt_median": round(med(gf["frt_h"]), 2) if len(gf) else None,
                    "sla_rate": round(float((gf["frt_h"] <= sla_map).mean() * 100), 1) if len(gf) else None})

# 分月
tk_month = {}
for mo in (7, 8, 9):
    gm = valid[valid["created"].dt.month == mo]
    gf = frt_df[frt_df["created"].dt.month == mo]
    gr = res_df[res_df["created"].dt.month == mo]
    tk_month[f"2025-{mo:02d}"] = ticket_metrics(gf, gr, gm)

# 问题分类分布（有效工单）
tk_cat = valid["问题分类"].value_counts().to_dict()

# ============ 附件02 NPS ============
nps = pd.read_excel(f"{ATT}/附件02_NPS调查原始数据.xlsx", sheet_name=None, header=1)
nps_res = {}
for sheet, label, q3_only in [("NPS_2025Q3", "2025Q3", True), ("NPS_2025Q2", "2025Q2", False),
                              ("NPS_2024Q3", "2024Q3", False)]:
    df = nps[sheet].iloc[:, :7].copy()
    df.columns = ["记录ID", "客户ID", "日期", "触达渠道", "国家", "评分", "开放反馈"]
    df = df[pd.to_numeric(df["记录ID"].astype(str).str.extract(r"-(\d+)")[0], errors="coerce").notna()
            | df["记录ID"].astype(str).str.contains(r"-[DX]\d+")].copy()
    # 清洗评分：仅接受0-10整数
    def clean_score(s):
        if isinstance(s, (int,)) or (isinstance(s, float) and not math.isnan(s) and float(s).is_integer()):
            v = int(s)
            return v if 0 <= v <= 10 else None
        return None
    df["score"] = df["评分"].apply(clean_score)
    df = df[df["score"].notna()].copy()
    # 去重：同一客户ID保留首次提交（日期最早；同日记录ID最小）
    df["日期"] = df["日期"].astype(str)
    df = df.sort_values(["客户ID", "日期", "记录ID"])
    df = df.drop_duplicates(subset=["客户ID"], keep="first")
    if q3_only:
        df = df[(df["日期"] >= Q3S) & (df["日期"] <= Q3E)]
    n = len(df)
    p = int((df["score"] >= 9).sum()); d_ = int((df["score"] <= 6).sum()); ps = int(df["score"].isin([7, 8]).sum())
    nps_res[label] = {
        "n": n, "promoters": p, "passives": ps, "detractors": d_,
        "nps": round((p - d_) / n * 100) if n else None,
        "pct_promoter": round(p / n * 100, 1), "pct_detractor": round(d_ / n * 100, 1),
    }
    # 分触达渠道 / 分月（仅Q3）
    if q3_only:
        by_ch = {}
        for ch, g in df.groupby("触达渠道"):
            nn = len(g); pp = int((g["score"] >= 9).sum()); dd = int((g["score"] <= 6).sum())
            by_ch[ch] = {"n": nn, "nps": round((pp - dd) / nn * 100) if nn else None}
        nps_res[label]["by_channel"] = by_ch
        by_m = {}
        for mo, g in df.groupby(df["日期"].str[:7]):
            nn = len(g); pp = int((g["score"] >= 9).sum()); dd = int((g["score"] <= 6).sum())
            by_m[mo] = {"n": nn, "nps": round((pp - dd) / nn * 100) if nn else None}
        nps_res[label]["by_month"] = by_m

# ============ 附件03 CSAT ============
cs = pd.read_excel(f"{ATT}/附件03_CSAT评价记录.xlsx", header=1).iloc[:, :7].copy()
cs.columns = ["评价ID", "来源", "关联单号", "渠道", "国家", "日期", "评分"]
cs = cs[pd.to_numeric(cs["评价ID"].astype(str).str[2:], errors="coerce").notna()].copy()
cs["date"] = pd.to_datetime(cs["日期"], errors="coerce")
cs["score"] = pd.to_numeric(cs["评分"], errors="coerce")
cs = cs[cs["score"].notna() & cs["score"].between(1, 5) & (cs["score"] == cs["score"].round())].copy()
cs = cs[(cs["date"] >= Q3S) & (cs["date"] <= Q3E)].copy()
# 去重：同一来源+关联单号保留最新日期
cs = cs.sort_values(["来源", "关联单号", "date", "评价ID"])
cs_dedup = cs.drop_duplicates(subset=["来源", "关联单号"], keep="last")
csat_res = {}
for src, g in cs_dedup.groupby("来源"):
    csat_res[src] = {"n": len(g), "mean": round(float(g["score"].mean()), 3),
                     "satisfied_pct": round(float((g["score"] >= 4).mean() * 100), 1)}
# CSAT分渠道（工单回访按渠道）
csat_ch = {}
for ch, g in cs_dedup[cs_dedup["来源"] == "工单结案回访"].groupby("渠道"):
    csat_ch[ch] = {"n": len(g), "mean": round(float(g["score"].mean()), 2)}
csat_res["工单回访_by_channel"] = csat_ch

# ============ 附件04 订单履约 ============
od = pd.read_excel(f"{ATT}/附件04_订单履约数据.xlsx", header=1).iloc[:, :15].copy()
od.columns = ["订单号", "下单时间", "渠道", "国家", "品类", "SKU", "件数",
              "承诺时效_值", "承诺时效_单位", "实际时效_值", "实际时效_单位",
              "履约状态", "签收异常类型", "妥投时间", "币种"]
od = od[pd.to_numeric(od["订单号"].astype(str).str[2:], errors="coerce").notna()].copy()
od["下单时间"] = pd.to_datetime(od["下单时间"], errors="coerce")

def to_hours(v, u):
    if pd.isna(v) or u == "":
        return None
    v = float(v)
    return v * 24 if u == "天" else v

od["promised_h"] = [to_hours(v, u) for v, u in zip(od["承诺时效_值"], od["承诺时效_单位"])]
od["actual_h"] = [to_hours(v, u) for v, u in zip(od["实际时效_值"], od["实际时效_单位"])]
delivered = od[od["履约状态"] == "已妥投"].copy()
delivered["ontime"] = delivered["actual_h"] <= delivered["promised_h"]
abnormal = od[od["履约状态"] == "签收异常"]
fulfill = {
    "total_orders": len(od),
    "status_counts": od["履约状态"].value_counts().to_dict(),
    "delivered_n": len(delivered),
    "ontime_n": int(delivered["ontime"].sum()),
    "ontime_rate": round(delivered["ontime"].mean() * 100, 2),
    "abnormal_n": len(abnormal),
    "abnormal_rate": round(len(abnormal) / (len(delivered) + len(abnormal)) * 100, 2),
    "avg_delay_h_overdue": round(float((delivered.loc[~delivered["ontime"], "actual_h"]
                                       - delivered.loc[~delivered["ontime"], "promised_h"]).mean()), 1)
    if (~delivered["ontime"]).any() else 0,
}
# 分渠道
ful_ch = {}
for ch, g in od.groupby("渠道"):
    gd = g[g["履约状态"] == "已妥投"]
    ga = g[g["履约状态"] == "签收异常"]
    ful_ch[ch] = {"orders": len(g), "delivered": len(gd),
                  "ontime_rate": round(float((gd["actual_h"] <= gd["promised_h"]).mean() * 100), 2) if len(gd) else None,
                  "abnormal": len(ga)}
# 分品类
ful_cat = {}
for cat, g in od.groupby("品类"):
    gd = g[g["履约状态"] == "已妥投"]
    ful_cat[cat] = {"orders": len(g), "delivered": len(gd),
                    "ontime_rate": round(float((gd["actual_h"] <= gd["promised_h"]).mean() * 100), 2) if len(gd) else None}
# 分周（按下单日期）与分月
od["week"] = od["下单时间"].apply(lambda x: week_idx(x) if pd.notna(x) else None)
ful_week = []
for w in range(1, 14):
    gw = od[od["week"] == w]
    gd = gw[gw["履约状态"] == "已妥投"]
    if len(gd):
        ful_week.append({"week": f"W{w}", "orders": len(gw), "delivered": len(gd),
                         "ontime_rate": round(float((gd["actual_h"] <= gd["promised_h"]).mean() * 100), 2)})
ful_month = {}
for mo in (7, 8, 9):
    gm = od[od["下单时间"].dt.month == mo]
    gd = gm[gm["履约状态"] == "已妥投"]
    ful_month[f"2025-{mo:02d}"] = {"orders": len(gm), "delivered": len(gd),
                                   "ontime_rate": round(float((gd["actual_h"] <= gd["promised_h"]).mean() * 100), 2)}

# ============ 附件05 退货退款 ============
rt = pd.read_excel(f"{ATT}/附件05_退货退款记录.xlsx", header=1).iloc[:, :14].copy()
rt.columns = ["退货单号", "订单号", "SKU", "品类", "渠道", "国家", "币种", "类型", "原因码",
              "申请日期", "件数", "申请退款金额", "实际退款金额", "状态"]
rt = rt[pd.to_numeric(rt["退货单号"].astype(str).str[2:], errors="coerce").notna()].copy()
rt["adate"] = pd.to_datetime(rt["申请日期"], errors="coerce")
rt_q3 = rt[(rt["adate"] >= Q3S) & (rt["adate"] <= Q3E)].copy()
rt_q3_out = len(rt) - len(rt_q3)
# 退货率：类型=退货退款 且 状态≠已拒绝，按订单号去重
ret_orders = rt_q3[(rt_q3["类型"] == "退货退款") & (rt_q3["状态"] != "已拒绝")]["订单号"].nunique()
exchange_orders = rt_q3[(rt_q3["类型"] == "换货") & (rt_q3["状态"] != "已拒绝")]["订单号"].nunique()
refund_only_orders = rt_q3[(rt_q3["类型"] == "仅退款") & (rt_q3["状态"] != "已拒绝")]["订单号"].nunique()
# 退款金额：状态=已完成，实际退款金额×汇率折CNY
rt_done = rt_q3[rt_q3["状态"] == "已完成"].copy()
rt_done["cny"] = rt_done["实际退款金额"] * rt_done["币种"].map(RATE)
refund_cny = round(float(rt_done["cny"].sum()), 2)
refund_by_ccy = rt_done.groupby("币种")["cny"].sum().round(2).to_dict()
returns_res = {
    "q3_rows": len(rt_q3), "q4_boundary_rows": int(rt_q3_out),
    "return_orders": int(ret_orders), "return_rate": round(ret_orders / fulfill["total_orders"] * 100, 2),
    "exchange_orders": int(exchange_orders), "exchange_rate": round(exchange_orders / fulfill["total_orders"] * 100, 2),
    "refund_only_orders": int(refund_only_orders),
    "refund_cny": refund_cny, "refund_by_ccy": refund_by_ccy,
}
# 分品类退货率
ret_cat = {}
for cat, g in rt_q3[rt_q3["类型"] == "退货退款"].groupby("品类"):
    orders_cat = int((od["品类"] == cat).sum())
    uniq = g[g["状态"] != "已拒绝"]["订单号"].nunique()
    ret_cat[cat] = {"orders": orders_cat, "return_orders": int(uniq),
                    "return_rate": round(uniq / orders_cat * 100, 2) if orders_cat else None}
returns_res["by_category"] = ret_cat
# 分渠道
ret_ch = {}
for ch, g in rt_q3[rt_q3["类型"] == "退货退款"].groupby("渠道"):
    orders_ch = int((od["渠道"] == ch["渠道"] if isinstance(ch, dict) else od["渠道"] == ch).sum()) if False else int((od["渠道"] == ch).sum())
    uniq = g[g["状态"] != "已拒绝"]["订单号"].nunique()
    ret_ch[ch] = {"orders": orders_ch, "return_orders": int(uniq),
                  "return_rate": round(uniq / orders_ch * 100, 2) if orders_ch else None}
returns_res["by_channel"] = ret_ch
# 原因码Top
returns_res["top_reasons"] = rt_q3[rt_q3["类型"] == "退货退款"]["原因码"].value_counts().head(6).to_dict()

# ============ 汇总输出 ============
result = {
    "tickets": {
        "raw_rows": tk_total_raw, "excluded_test": excl_test, "excluded_spam": excl_spam,
        "ts_bad": ts_bad_n, "valid_n": len(valid), **tk_overall,
        "by_channel": tk_by_ch, "by_month": tk_month, "weekly": tk_week,
        "category_dist": tk_cat,
    },
    "nps": nps_res,
    "csat": csat_res,
    "fulfillment": {**fulfill, "by_channel": ful_ch, "by_category": ful_cat,
                    "weekly": ful_week, "by_month": ful_month},
    "returns": returns_res,
}
with open(OUT, "w") as f:
    json.dump(result, f, ensure_ascii=False, indent=1, default=str)

# 打印关键值
print("=== 工单 ===")
print(json.dumps({k: v for k, v in result["tickets"].items() if k not in ("by_channel", "by_month", "weekly", "category_dist")}, ensure_ascii=False))
print("by_channel:", json.dumps(tk_by_ch, ensure_ascii=False))
print("=== NPS ===")
print(json.dumps(nps_res, ensure_ascii=False))
print("=== CSAT ===")
print(json.dumps(csat_res, ensure_ascii=False))
print("=== 履约 ===")
print(json.dumps({k: v for k, v in result["fulfillment"].items() if k not in ("by_channel", "by_category", "weekly", "by_month")}, ensure_ascii=False))
print("ful_by_channel:", json.dumps(ful_ch, ensure_ascii=False))
print("=== 退货 ===")
print(json.dumps({k: v for k, v in result["returns"].items() if k not in ("by_category", "by_channel")}, ensure_ascii=False))
print("ret_by_cat:", json.dumps(ret_cat, ensure_ascii=False))
print("ret_by_ch:", json.dumps(ret_ch, ensure_ascii=False))
print("saved:", OUT)
