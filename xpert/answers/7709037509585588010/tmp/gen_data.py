#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037509585588010 合同异常专项跟踪（违约预警+争议处理+回款催收）。"""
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

TID = "7709037509585588010"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
AS_OF = date(2026, 12, 15)
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"

# ---------- 合同主数据（30份）：id, 客户, 区域, 类型, 签订, 生效, 到期, 金额USD, 自动续约, 账期天数, 状态, 备注 ----------
CONTRACTS = [
 ("HT-001","泰乐母婴连锁（泰国）","东南亚","年度经销协议","2025-11-10","2025-12-01","2026-11-30",480000,"否",60,"已到期未续签","合同期满未启动续约，存在逾期应收与争议"),
 ("HT-002","河内婴童优选（越南）","东南亚","框架采购协议","2025-05-10","2025-06-01","2027-05-31",620000,"是",45,"履约中",""),
 ("HT-003","雅加达母婴仓（印尼）","东南亚","年度经销协议","2026-01-15","2026-02-10","2027-02-10",750000,"是",60,"履约中",""),
 ("HT-004","吉隆坡宝贝屋（马来西亚）","东南亚","年度经销协议","2026-08-01","2026-09-01","2027-08-31",560000,"是",60,"履约中",""),
 ("HT-005","马尼拉婴童港（菲律宾）","东南亚","大促专项协议","2026-06-10","2026-07-05","2027-01-05",380000,"否",45,"履约中",""),
 ("HT-006","新加坡母婴港","东南亚","年度经销协议","2026-04-01","2026-05-01","2027-04-30",420000,"是",45,"履约中",""),
 ("HT-007","柏林婴童家居（德国）","欧洲","年度经销协议","2026-02-01","2026-03-02","2027-03-01",690000,"否",60,"履约中",""),
 ("HT-008","巴黎母婴生活馆（法国）","欧洲","年度经销协议","2025-10-01","2025-11-01","2026-10-31",300000,"否",45,"已到期未续签",""),
 ("HT-009","马德里婴童仓（西班牙）","欧洲","年度经销协议","2026-09-01","2026-10-01","2027-09-30",540000,"否",60,"履约中",""),
 ("HT-010","阿姆斯特丹宝贝屋（荷兰）","欧洲","新品首发协议","2026-08-15","2026-09-10","2027-06-10",260000,"是",30,"履约中",""),
 ("HT-011","伦敦母婴家居（英国）","欧洲","年度经销协议","2025-12-01","2026-01-01","2026-12-28",950000,"否",60,"履约中",""),
 ("HT-012","罗马婴童仓（意大利）","欧洲","年度经销协议","2026-10-01","2026-11-01","2027-10-31",480000,"是",45,"履约中",""),
 ("HT-013","西雅图母婴生活馆（美国）","北美","年度经销协议","2026-01-05","2026-02-01","2027-01-28",720000,"是",60,"履约中",""),
 ("HT-014","多伦多婴童天地（加拿大）","北美","大促专项协议","2026-05-10","2026-06-02","2026-12-01",350000,"否",45,"已到期未续签",""),
 ("HT-015","纽约母婴生活馆（美国）","北美","年度经销协议","2026-01-25","2026-02-21","2027-02-20",580000,"否",60,"履约中",""),
 ("HT-016","洛杉矶婴童天地（美国）","北美","年度经销协议","2026-03-15","2026-04-11","2027-04-10",610000,"是",45,"履约中",""),
 ("HT-017","悉尼婴童天地（澳大利亚）","大洋洲","年度经销协议","2025-12-15","2026-01-11","2027-01-10",290000,"否",45,"履约中",""),
 ("HT-018","墨尔本母婴仓（澳大利亚）","大洋洲","新品首发协议","2026-09-01","2026-10-01","2027-07-01",330000,"是",30,"履约中",""),
 ("HT-019","东京母婴仓（日本）","日韩","年度经销协议","2025-10-20","2025-11-16","2026-11-15",450000,"否",60,"已到期未续签",""),
 ("HT-020","首尔宝贝屋（韩国）","日韩","框架采购协议","2025-11-15","2025-12-11","2027-12-10",520000,"是",45,"履约中",""),
 ("HT-021","迪拜母婴生活馆（阿联酋）","中东","年度经销协议","2026-01-10","2026-02-06","2027-02-05",410000,"否",60,"履约中",""),
 ("HT-022","利雅得婴童优选（沙特）","中东","年度经销协议","2026-02-10","2026-03-13","2027-03-12",470000,"否",60,"履约中",""),
 ("HT-023","香港母婴连锁","港澳台","年度经销协议","2025-12-01","2026-01-01","2026-12-31",360000,"否",45,"履约中",""),
 ("HT-024","台湾婴童优选","港澳台","框架采购协议","2025-08-01","2025-09-01","2026-08-31",280000,"是",45,"已终止","2026-07-20双方协商终止，款项已结清"),
 ("HT-025","澳门母婴生活馆","港澳台","新品首发协议","2026-08-01","2026-08-21","2027-05-20",240000,"是",30,"履约中",""),
 ("HT-026","曼谷婴童百货（泰国）","东南亚","年度经销协议","2026-02-01","2026-03-06","2027-03-05",440000,"否",60,"履约中",""),
 ("HT-027","胡志明婴童天地（越南）","东南亚","年度经销协议","2026-07-01","2026-08-01","2027-07-31",390000,"是",45,"履约中",""),
 ("HT-028","巴厘岛婴童生活馆（印尼）","东南亚","年度经销协议","2026-07-20","2026-08-16","2027-08-15",680000,"否",60,"履约中",""),
 ("HT-029","首尔母婴优选（韩国）","日韩","新品首发协议","2026-12-01","2027-01-05","2027-10-05",310000,"是",30,"待签署","计划签约，尚未生效"),
 ("HT-030","吉隆坡母婴仓（马来西亚）","东南亚","年度经销协议","2025-12-20","2026-01-21","2027-01-20",400000,"否",45,"履约中",""),
]
CUST = {c[0]: c[1] for c in CONTRACTS}

# ---------- 异常信号事件台账（19条）：id, 合同, 类型, 日期, 状态, 严重度, 摘要, 逾期天数, 90天投诉件数, 严重投诉件数, 季度, 承诺销量, 实际销量, 达成率 ----------
# 类型: 交付逾期预警/品质投诉超标预警/销量承诺未达预警/商务条款异常预警；不适用数值字段填0
SIG_TYPES = ["交付逾期预警","品质投诉超标预警","销量承诺未达预警","商务条款异常预警"]
SIGNALS = [
 ("SIG-001","HT-003","交付逾期预警","2026-11-02","进行中","严重","11月首批经销订单延误18天，空运补发成本上升",18,0,0,"—",0,0,0.0),
 ("SIG-002","HT-003","交付逾期预警","2026-11-20","进行中","警告","第二批订单延误9天，客户发出违约金提示",9,0,0,"—",0,0,0.0),
 ("SIG-003","HT-007","交付逾期预警","2026-11-15","进行中","警告","框架订单Q4批次延误22天",22,0,0,"—",0,0,0.0),
 ("SIG-004","HT-013","交付逾期预警","2026-10-28","进行中","严重","美国仓补货批次延误31天，零售缺货投诉上升",31,0,0,"—",0,0,0.0),
 ("SIG-005","HT-023","交付逾期预警","2026-11-25","进行中","提示","12月常规订单延误7天",7,0,0,"—",0,0,0.0),
 ("SIG-006","HT-005","交付逾期预警","2026-09-10","已解除","警告","大促备货延误15天，已空运补齐并赔付违约金",15,0,0,"—",0,0,0.0),
 ("SIG-007","HT-003","品质投诉超标预警","2026-11-30","进行中","严重","滚动90天产品质量投诉9件超阈值5件，婴幼儿皮肤过敏集中反馈",0,9,2,"—",0,0,0.0),
 ("SIG-008","HT-005","品质投诉超标预警","2026-11-10","进行中","警告","大促期退货率上升，滚动90天投诉7件",0,7,1,"—",0,0,0.0),
 ("SIG-009","HT-005","品质投诉超标预警","2026-08-01","已解除","警告","夏季批次投诉6件，已完成整改",0,6,0,"—",0,0,0.0),
 ("SIG-010","HT-013","品质投诉超标预警","2026-11-05","进行中","警告","包装破损投诉8件，超阈值",0,8,1,"—",0,0,0.0),
 ("SIG-011","HT-019","品质投诉超标预警","2026-11-18","进行中","提示","日常投诉6件，高于阈值5件",0,6,0,"—",0,0,0.0),
 ("SIG-012","HT-026","品质投诉超标预警","2026-11-08","进行中","严重","纸尿裤批次异味投诉14件，严重4件，存在平台下架风险",0,14,4,"—",0,0,0.0),
 ("SIG-013","HT-005","销量承诺未达预警","2026-11-30","进行中","警告","Q4销量承诺达成67.50%，缺口3900件",0,0,0,"Q4",12000,8100,8100/12000),
 ("SIG-014","HT-019","销量承诺未达预警","2026-10-31","进行中","警告","Q3销量承诺达成73.75%，缺口2100件",0,0,0,"Q3",8000,5900,5900/8000),
 ("SIG-015","HT-028","销量承诺未达预警","2026-11-15","进行中","严重","Q4东南亚销量承诺达成61.33%，缺口5800件",0,0,0,"Q4",15000,9200,9200/15000),
 ("SIG-016","HT-002","销量承诺未达预警","2026-09-30","已解除","提示","Q3达成88.00%未达90%门槛，Q4已追回",0,0,0,"Q3",20000,17600,17600/20000),
 ("SIG-017","HT-001","商务条款异常预警","2026-11-05","进行中","严重","检出曼谷市场窜货货批，涉及金额约45000美元",0,0,0,"—",0,0,0.0),
 ("SIG-018","HT-009","商务条款异常预警","2026-10-20","进行中","警告","电商渠道低于供货价销售，倒挂金额约28500美元",0,0,0,"—",0,0,0.0),
 ("SIG-019","HT-021","商务条款异常预警","2026-11-22","进行中","警告","未经授权的社交电商渠道销售，涉及约12000美元",0,0,0,"—",0,0,0.0),
]

# ---------- 应收账款台账（31张）：id, 合同, 客户, 开票日, 到期日, 应收USD, 已回款USD ----------
AR_ROWS = [
 ("AR-2026-001","HT-001","2026-09-15","2026-10-31",120000,0),
 ("AR-2026-002","HT-001","2026-11-05","2026-12-05",80000,30000),
 ("AR-2026-003","HT-002","2026-10-10","2026-11-20",95000,0),
 ("AR-2026-004","HT-011","2026-07-31","2026-08-31",260000,0),
 ("AR-2026-005","HT-011","2026-10-31","2026-11-30",140000,40000),
 ("AR-2026-006","HT-017","2026-10-31","2026-11-30",75000,20000),
 ("AR-2026-007","HT-019","2026-09-15","2026-10-15",130000,0),
 ("AR-2026-008","HT-019","2026-10-20","2026-11-30",70000,0),
 ("AR-2026-009","HT-022","2026-10-10","2026-11-10",190000,0),
 ("AR-2026-010","HT-028","2026-09-30","2026-10-31",240000,0),
 ("AR-2026-011","HT-003","2026-12-10","2027-01-15",150000,0),
 ("AR-2026-012","HT-005","2026-12-01","2026-12-20",60000,0),
 ("AR-2026-013","HT-007","2026-12-05","2027-01-31",110000,0),
 ("AR-2026-014","HT-009","2026-12-01","2026-12-31",200000,0),
 ("AR-2026-015","HT-013","2026-12-15","2027-01-25",180000,0),
 ("AR-2026-016","HT-015","2026-12-10","2027-01-31",95000,0),
 ("AR-2026-017","HT-021","2026-11-30","2027-01-31",160000,0),
 ("AR-2026-018","HT-022","2026-11-20","2026-12-20",85000,0),
 ("AR-2026-019","HT-023","2026-12-01","2026-12-28",140000,0),
 ("AR-2026-020","HT-026","2026-11-25","2026-12-31",175000,0),
 ("AR-2026-021","HT-028","2026-11-20","2026-12-15",110000,0),
 ("AR-2026-022","HT-030","2026-11-15","2027-01-15",155000,0),
 ("AR-2026-023","HT-004","2026-11-20","2027-03-31",210000,0),
 ("AR-2026-024","HT-006","2026-11-10","2027-01-20",125000,0),
 ("AR-2026-025","HT-010","2026-11-15","2027-04-15",90000,0),
 ("AR-2026-026","HT-012","2026-11-01","2027-02-10",135000,0),
 ("AR-2026-027","HT-016","2026-11-25","2027-03-01",205000,0),
 ("AR-2026-028","HT-018","2026-11-05","2027-05-31",80000,0),
 ("AR-2026-029","HT-020","2026-11-15","2027-06-30",115000,0),
 ("AR-2026-030","HT-025","2026-11-20","2027-04-30",70000,0),
 ("AR-2026-031","HT-027","2026-11-10","2027-06-30",145000,0),
]

# ---------- 争议登记台账（8笔）：id, 合同, 类型, 金额USD, 发生日期, 阶段, 主责, 备注 ----------
OPEN_STAGES = ["协商中","调解中","仲裁中","诉讼中"]
CLOSED_STAGES = ["已和解","已驳回"]
STAGE_PTS = {"诉讼中":60,"仲裁中":40,"调解中":25,"协商中":15,"已和解":0,"已驳回":0}
DISPUTES = [
 ("DP-001","HT-001","价格调整争议",68000,"2026-11-08","协商中","客户成功经理","对Q4调价幅度存在分歧"),
 ("DP-002","HT-009","质量索赔",42500,"2026-10-20","调解中","海外销售经理","婴幼儿护肤品过敏批次索赔"),
 ("DP-003","HT-011","账期异议",150000,"2026-11-15","仲裁中","合同管理员","客户对账期口径提出仲裁"),
 ("DP-004","HT-013","质量索赔",35000,"2026-11-28","协商中","客户成功经理","包装破损批次索赔"),
 ("DP-005","HT-015","履约违约金争议",120000,"2026-10-05","诉讼中","法务专员","交付延误违约金认定进入诉讼"),
 ("DP-006","HT-021","费用分摊争议",18500,"2026-11-20","协商中","销售运营专员","中东仓储费用分摊分歧"),
 ("DP-007","HT-022","价格调整争议",52000,"2026-11-10","协商中","海外销售经理","沙特市场价格体系调整"),
 ("DP-008","HT-030","账期异议",24000,"2026-09-15","已和解","合同管理员","2026-10-30双方和解，款项已补收"),
]

# ---------- 催收记录（12条）：id, 合同, 日期, 方式, 金额USD, 反馈, 承诺回款日, 下一步 ----------
COLLECTIONS = [
 ("CL-001","HT-001","2026-11-10","邮件提醒",170000,"客户承诺2026-12-05回款",date(2026,12,5),"承诺日已过未兑现，升级电话催收"),
 ("CL-002","HT-001","2026-12-08","电话催收",170000,"部分承诺2026-12-20回款",date(2026,12,20),"跟踪12-20到账，逾期则发律师函"),
 ("CL-003","HT-002","2026-11-25","邮件提醒",95000,"无回应","", "二次电话催收并同步销售负责人"),
 ("CL-004","HT-002","2026-12-10","电话催收",95000,"客户承诺2026-12-25回款",date(2026,12,25),"跟踪12-25到账"),
 ("CL-005","HT-011","2026-10-15","正式催告函",360000,"客户拒付，称账期异议仲裁中","", "仲裁期间冻结追加信用，待裁决"),
 ("CL-006","HT-011","2026-11-20","律师函催收",360000,"无回应","", "升级法务程序评估"),
 ("CL-007","HT-017","2026-12-02","电话催收",55000,"客户承诺2026-12-16回款",date(2026,12,16),"跟踪12-16到账"),
 ("CL-008","HT-019","2026-11-05","催告函",200000,"部分承诺分期回款",date(2026,12,20),"核实分期计划并书面确认"),
 ("CL-009","HT-019","2026-12-01","律师函催收",200000,"无回应","", "合同已到期，启动退出与追偿评估"),
 ("CL-010","HT-022","2026-11-18","电话催收",190000,"客户提出价格异议，转入争议流程",date(2026,12,15),"与DP-007争议谈判并行"),
 ("CL-011","HT-028","2026-11-28","邮件提醒",240000,"客户承诺2026-12-10回款",date(2026,12,10),"承诺日已过未兑现，升级催告"),
 ("CL-012","HT-028","2026-12-12","二次催告函",240000,"无回应","", "限制新增订单，48小时内再跟进"),
]

# ---------- 派生计算 ----------
BUCKETS = ["已到期","0-30天","31-60天","61-90天","91-180天","180天以上","不适用"]
BUCKET_BASE = {"已到期":50,"0-30天":40,"31-60天":30,"61-90天":20,"91-180天":10,"180天以上":0,"不适用":0}
GRADE_ORDER = ["重大风险","高风险","中风险","低风险"]

def bucket_of(days, status):
    if status in ("已终止","待签署"): return "不适用"
    if days < 0: return "已到期"
    if days <= 30: return "0-30天"
    if days <= 60: return "31-60天"
    if days <= 90: return "61-90天"
    if days <= 180: return "91-180天"
    return "180天以上"

CMAP = {}
for (cid,name,region,ctype,sign,start,end,amount,auto,terms,status,remark) in CONTRACTS:
    days = (dt(end) - AS_OF).days
    CMAP[cid] = dict(id=cid,name=name,region=region,ctype=ctype,sign=dt(sign),start=dt(start),
        end=dt(end),amount=D(amount),auto=auto,terms=terms,status=status,remark=remark,
        days=days,bucket=bucket_of(days,status))

# 信号按合同聚合（仅进行中计入）
SIG_AGG = {}
for s in SIGNALS:
    (sid,cid,stype,sdate,status,sev,summary,days_late,c9,s9,quarter,prom,a_ct,rate) = s
    a = SIG_AGG.setdefault(cid,dict(del_n=0,del_days=0,qc_c=0,qc_s=0,sales_n=0,sales_gap=0.0,term_n=0,active_n=0))
    if status != "进行中": continue
    a["active_n"] += 1
    if stype == "交付逾期预警": a["del_n"] += 1; a["del_days"] += days_late
    elif stype == "品质投诉超标预警": a["qc_c"] += c9; a["qc_s"] += s9
    elif stype == "销量承诺未达预警": a["sales_n"] += 1; a["sales_gap"] += (1.0-rate)*100.0
    elif stype == "商务条款异常预警": a["term_n"] += 1

# 应收按合同聚合
AR_AGG = {}
for (aid,cid,inv,due,amt,paid) in AR_ROWS:
    bal = money(D(amt)-D(paid))
    overdue = bal > 0 and dt(due) < AS_OF
    odays = (AS_OF - dt(due)).days if overdue else 0
    a = AR_AGG.setdefault(cid,dict(od_bal=D("0.00"),od_days=0,od_n=0,cur_bal=D("0.00"),tot=D("0.00")))
    a["tot"] += bal
    if overdue:
        a["od_bal"] += bal; a["od_days"] += odays; a["od_n"] += 1
    else:
        a["cur_bal"] += bal

# 争议按合同聚合（仅未决计入）
DSP_AGG = {}
for (did,cid,dtype,amt,raised,stage,owner,note) in DISPUTES:
    open_flag = 1 if stage in OPEN_STAGES else 0
    a = DSP_AGG.setdefault(cid,dict(n=0,pts=0,amt=D("0.00")))
    if open_flag:
        a["n"] += 1; a["pts"] += STAGE_PTS[stage]; a["amt"] += D(amt)

# ---------- 五维评分 ----------
def scores(c):
    cid = c["id"]; sig = SIG_AGG.get(cid,{}); ar = AR_AGG.get(cid,{}); dsp = DSP_AGG.get(cid,{})
    s1 = min(100.0, sig.get("del_n",0)*30 + sig.get("del_days",0)*2)
    s2 = min(100.0, sig.get("qc_c",0)*6 + sig.get("qc_s",0)*12 + sig.get("sales_gap",0.0)*0.5 + sig.get("sales_n",0)*10)
    od_bal = ar.get("od_bal",D("0.00")); od_days = ar.get("od_days",0); od_n = ar.get("od_n",0)
    ratio = float(od_bal / c["amount"]) if c["amount"] else 0.0
    s3 = min(100.0, od_days*0.8 + ratio*80 + od_n*8)
    s4 = min(100.0, dsp.get("n",0)*25 + dsp.get("pts",0) + min(30.0, float(dsp.get("amt",D("0.00")))/float(c["amount"])*100))
    renew_base = 20 if (c["auto"]=="否" and c["status"]=="履约中") else (10 if (c["auto"]=="否" and c["status"]=="已到期未续签") else 0)
    s5 = min(100.0, BUCKET_BASE[c["bucket"]] + renew_base + sig.get("term_n",0)*15)
    return s1,s2,s3,s4,s5

def total_score(ss):
    return ss[0]*0.20 + ss[1]*0.15 + ss[2]*0.30 + ss[3]*0.20 + ss[4]*0.15

def grade_of(ss, t):
    dims70 = sum(1 for x in ss if x >= 70)
    mx = max(ss)
    if t >= 70 or (dims70 >= 2 and t >= 40): return "重大风险"
    if t >= 50 or mx >= 90: return "高风险"
    if t >= 25 or mx >= 70: return "中风险"
    return "低风险"

ROWS = []
for (cid,name,region,ctype,sign,start,end,amount,auto,terms,status,remark) in CONTRACTS:
    c = CMAP[cid]
    ss = scores(c)
    t = total_score(ss)
    abnormal = (SIG_AGG.get(cid,{}).get("active_n",0) > 0) or (DSP_AGG.get(cid,{}).get("n",0) > 0) or (AR_AGG.get(cid,{}).get("od_bal",D("0.00")) > 0)
    c.update(dict(s1=ss[0],s2=ss[1],s3=ss[2],s4=ss[3],s5=ss[4],total=t,grade=grade_of(ss,t),abnormal=abnormal,
                  sig=SIG_AGG.get(cid,dict(del_n=0,del_days=0,qc_c=0,qc_s=0,sales_n=0,sales_gap=0.0,term_n=0,active_n=0)),
                  ar=AR_AGG.get(cid,dict(od_bal=D("0.00"),od_days=0,od_n=0,cur_bal=D("0.00"),tot=D("0.00"))),
                  dsp=DSP_AGG.get(cid,dict(n=0,pts=0,amt=D("0.00")))))
    ROWS.append(c)

assert len(ROWS) == 30
CNT_STATUS = Counter(c["status"] for c in ROWS)
CNT_BUCKET = Counter(c["bucket"] for c in ROWS)
ABN = [c for c in ROWS if c["abnormal"]]
assert len(ABN) == 16, [c["id"] for c in ABN]
assert {c["id"] for c in ABN} == {"HT-001","HT-002","HT-003","HT-005","HT-007","HT-009","HT-011","HT-013","HT-015","HT-017","HT-019","HT-021","HT-022","HT-023","HT-026","HT-028"}
assert CNT_STATUS == {"履约中":24,"已到期未续签":4,"已终止":1,"待签署":1}
assert CNT_BUCKET == {"已到期":4,"0-30天":4,"31-60天":4,"61-90天":4,"91-180天":5,"180天以上":7,"不适用":2}
GRADE_CNT = Counter(c["grade"] for c in ABN)
assert GRADE_CNT == {"重大风险":2,"高风险":5,"中风险":4,"低风险":5}, GRADE_CNT
assert [c["id"] for c in ABN if c["grade"]=="重大风险"] == ["HT-001","HT-011"]
assert [c["id"] for c in ABN if c["grade"]=="高风险"] == ["HT-003","HT-013","HT-015","HT-019","HT-026"]
assert all(c["grade"]=="低风险" for c in ROWS if not c["abnormal"])

SIG_ACTIVE = [s for s in SIGNALS if s[4]=="进行中"]
SIG_RESOLVED = [s for s in SIGNALS if s[4]!="进行中"]
assert (len(SIGNALS),len(SIG_ACTIVE),len(SIG_RESOLVED)) == (19,16,3)
SIG_TYPE_CNT = Counter(s[2] for s in SIG_ACTIVE)
assert SIG_TYPE_CNT == {"交付逾期预警":5,"品质投诉超标预警":5,"销量承诺未达预警":3,"商务条款异常预警":3}
DSP_OPEN = [d for d in DISPUTES if d[5] in OPEN_STAGES]
DSP_CLOSED = [d for d in DISPUTES if d[5] in CLOSED_STAGES]
assert (len(DISPUTES),len(DSP_OPEN),len(DSP_CLOSED)) == (8,7,1)
DSP_OPEN_AMT = sum(D(d[3]) for d in DSP_OPEN)
assert DSP_OPEN_AMT == D("486000")

OD_INVS = []
for (aid,cid,inv,due,amt,paid) in AR_ROWS:
    bal = money(D(amt)-D(paid))
    if bal > 0 and dt(due) < AS_OF: OD_INVS.append((aid,cid,bal,(AS_OF-dt(due)).days))
CUR_INVS = [(aid,cid) for (aid,cid,_i,_d,a,p) in AR_ROWS if not (money(D(a)-D(p))>0 and dt(_d)<AS_OF)]
assert len(OD_INVS) == 10 and len(AR_ROWS)-len(OD_INVS) == 21
OD_TOTAL = sum(x[2] for x in OD_INVS)
assert OD_TOTAL == D("1310000"), OD_TOTAL
AGING = {"1-30天":D("0.00"),"31-60天":D("0.00"),"61-90天":D("0.00"),"90天以上":D("0.00")}
for _aid,_cid,bal,days in OD_INVS:
    b = "1-30天" if days<=30 else "31-60天" if days<=60 else "61-90天" if days<=90 else "90天以上"
    AGING[b] += bal
assert AGING == {"1-30天":D("370000"),"31-60天":D("550000"),"61-90天":D("130000"),"90天以上":D("260000")}
assert sum(AGING.values()) == OD_TOTAL
AR_TOT = sum(money(D(a)-D(p)) for _i,_c,_iv,_d,a,p in AR_ROWS)
assert AR_TOT == D("4105000"), AR_TOT
CUR_TOT = AR_TOT - OD_TOTAL
assert CUR_TOT == D("2795000"), CUR_TOT
OD_CONTRACTS = sorted({x[1] for x in OD_INVS})
assert OD_CONTRACTS == ["HT-001","HT-002","HT-011","HT-017","HT-019","HT-022","HT-028"]
COL_CONTRACTS = sorted({c[1] for c in COLLECTIONS})
assert COL_CONTRACTS == OD_CONTRACTS and len(COLLECTIONS) == 12

CLOSURE_DIFFS = {
 "contract_count": len(ROWS)-30,
 "status_count": sum(CNT_STATUS.values())-30,
 "bucket_count": sum(CNT_BUCKET.values())-30,
 "abnormal_count": len(ABN)+sum(1 for c in ROWS if not c["abnormal"])-30,
 "signal_split": len(SIG_ACTIVE)+len(SIG_RESOLVED)-len(SIGNALS),
 "dispute_split": len(DSP_OPEN)+len(DSP_CLOSED)-len(DISPUTES),
 "invoice_split": len(OD_INVS)+(len(AR_ROWS)-len(OD_INVS))-len(AR_ROWS),
 "aging_sum": float(sum(AGING.values())-OD_TOTAL),
 "ar_bridge": float(OD_TOTAL+CUR_TOT-AR_TOT),
 "grade_sum": sum(GRADE_CNT.values())-len(ABN),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()), CLOSURE_DIFFS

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
         'ISBLANK':lambda value: value is None or value=='','AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'ROUND':xl_round,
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
sheet_table(wb,"跟踪任务书",f"{ENTITY} · 合同异常专项跟踪任务书",["项目","内容"],[
 ["核验主体",f"{COMPANY}（品牌：{ENTITY}）"],["跟踪基准日",AS_OF.isoformat()],
 ["跟踪范围","境外经销/框架采购/大促专项/新品首发合同30份；本任务为异常专项跟踪，不做例行到期巡检"],
 ["异常子集判定","进行中异常信号、未决争议、逾期应收账款三者任一命中即纳入异常跟踪清单"],
 ["三线任务","违约预警复核（信号台账）、争议处理跟踪（争议台账）、回款催收管理（应收与催收台账）"],
 ["输出","合同异常专项跟踪报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,104])
sheet_table(wb,"评分规则",f"{ENTITY} · 五维风险评分规则",["维度","权重","计分口径（上限100分）"],[
 ["维度1 交付与履约风险","20%","进行中交付逾期预警数×30＋累计逾期天数×2"],
 ["维度2 品质与销量风险","15%","进行中品质投诉90天件数×6＋严重投诉件数×12＋销量缺口率合计×0.5＋进行中销量预警数×10"],
 ["维度3 回款敞口风险","30%","逾期天数合计×0.8＋逾期余额÷合同金额×80＋逾期票据数×8"],
 ["维度4 争议升级风险","20%","未决争议数×25＋阶段分值合计＋min(未决金额÷合同金额×100,30)"],
 ["维度5 续约与条款风险","15%","状态分桶基准分＋自动续约调整＋进行中商务条款预警数×15"],
 ["加权总分","100%","维度1×0.20＋维度2×0.15＋维度3×0.30＋维度4×0.20＋维度5×0.15"],
 ["自动续约调整","—","自动续约=否且履约中+10；自动续约=否且已到期未续签+20；其余+0"]],[30,14,96])
sheet_table(wb,"分桶等级与升级",f"{ENTITY} · 分桶、等级与升级SLA",["规则","取值","口径"],[
 ["到期分桶","已到期/0-30天/31-60天/61-90天/91-180天/180天以上/不适用","已终止、待签署合同不适用分桶；其余按基准日-到期日分段"],
 ["分桶基准分","50/40/30/20/10/0/0","已到期50、0-30天40、31-60天30、61-90天20、91-180天10、180天以上0、不适用0"],
 ["重大风险","加权总分≥70，或≥2个维度≥70且总分≥40","3天内升级客户成功经理牵头处置"],
 ["高风险","加权总分≥50，或任一维度≥90","7天内海外销售经理牵头制定挽回方案"],
 ["中风险","加权总分≥25，或任一维度≥70","14天内销售运营专员核实并出具整改计划"],
 ["低风险","其余异常合同","30天内合同管理员纳入例行复核"],
 ["争议阶段分值","诉讼中60/仲裁中40/调解中25/协商中15","已和解、已驳回计0分；仅未决争议计入"],
 ["账龄分桶","1-30天/31-60天/61-90天/90天以上","按基准日-到期日划分，仅统计余额>0的逾期票据"]],[16,52,84])
wb.save(os.path.join(ATT,"附件01_合同异常跟踪任务书与评分规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"合同主数据",f"{ENTITY} · 30份合同主数据台账",["合同ID","客户名称","区域","合同类型","签订日期","生效日期","到期日期","合同金额USD","自动续约","账期天数","合同状态","备注"],
 [[c[0],c[1],c[2],c[3],dt(c[4]),dt(c[5]),dt(c[6]),float(D(c[7])),c[8],int(c[9]),c[10],c[11]] for c in CONTRACTS],
 [12,24,10,16,12,12,12,14,10,10,14,44],{5:"yyyy-mm-dd",6:"yyyy-mm-dd",7:"yyyy-mm-dd",8:NUM2,10:INT},
 ["金额单位为美元；账期天数为合同约定付款账期；自动续约仅为条款标记，不代表已生效。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 合同台账字段口径",["字段","说明"],[
 ["到期日期","合同约定终止日；与基准日差值用于分桶，负值为已到期"],["自动续约","是/否；仅标记合同条款是否约定自动续约"],
 ["合同状态","履约中/已到期未续签/已终止/待签署；待签署与已终止不参与到期分桶"],
 ["合同金额USD","合同期总金额，用于敞口占比与争议金额占比测算"]],[18,110])
wb.save(os.path.join(ATT,"附件02_合同主数据台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"信号事件台账",f"{ENTITY} · 异常信号事件台账（19条）",["信号ID","合同ID","信号类型","信号日期","处置状态","严重度","事件摘要","交付逾期天数","90天投诉件数","严重投诉件数","适用季度","承诺销量","实际销量","达成率"],
 [[s[0],s[1],s[2],dt(s[3]),s[4],s[5],s[6],s[7],s[8],s[9],s[10],s[11],s[12],float(s[13])] for s in SIGNALS],
 [12,12,20,12,10,10,52,14,14,14,10,12,12,10],{4:"yyyy-mm-dd",14:PCT6},
 ["信号类型四类：交付逾期预警/品质投诉超标预警/销量承诺未达预警/商务条款异常预警；处置状态为进行中或已解除；不适用数值字段填0。"])
sheet_table(wb,"信号口径",f"{ENTITY} · 信号类型与判定口径",["项目","口径"],[
 ["交付逾期预警","经销/框架订单交付延误事件；记录单次事件最大延误天数"],
 ["品质投诉超标预警","滚动90天产品质量投诉>5件触发；记录投诉总件数与严重投诉件数"],
 ["销量承诺未达预警","季度销量承诺达成率<90%触发；记录承诺/实际销量与达成率"],
 ["商务条款异常预警","窜货、低价倾销、渠道串货等条款异常事件"],
 ["严重度","严重/警告/提示三级，由预警专员按客户影响与金额综合判定"],
 ["处置状态","进行中计入风险评分；已解除仅作历史留痕不计入"]],[20,110])
wb.save(os.path.join(ATT,"附件03_异常信号台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"应收账款明细",f"{ENTITY} · 应收账款台账（31张）",["应收ID","合同ID","客户名称","开票日期","到期日期","应收金额USD","已回款USD"],
 [[r[0],r[1],CUST[r[1]],dt(r[2]),dt(r[3]),float(D(r[4])),float(D(r[5]))] for r in AR_ROWS],
 [14,12,24,12,12,14,14],{4:"yyyy-mm-dd",5:"yyyy-mm-dd",6:NUM2,7:NUM2},
 ["金额单位为美元；余额=应收金额-已回款；逾期判定以基准日2026-12-15为准，余额>0且到期日早于基准日即逾期。"])
sheet_table(wb,"账龄口径",f"{ENTITY} · 账龄与逾期口径",["项目","口径"],[
 ["逾期天数","基准日-到期日；仅对余额>0且已到期的票据计算"],["账龄分桶","1-30天/31-60天/61-90天/90天以上，按逾期天数划分"],
 ["敞口测算","逾期余额合计、按合同汇总逾期票据数与逾期天数合计，用于维度3评分"]],[18,110])
wb.save(os.path.join(ATT,"附件04_应收账款台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"争议登记",f"{ENTITY} · 合同争议登记台账（8笔）",["争议ID","合同ID","争议类型","争议金额USD","发生日期","处理阶段","主责岗位","备注"],
 [[d[0],d[1],d[2],float(D(d[3])),dt(d[4]),d[5],d[6],d[7]] for d in DISPUTES],
 [12,12,20,14,12,10,16,52],{5:"yyyy-mm-dd",4:NUM2},
 ["处理阶段：协商中/调解中/仲裁中/诉讼中为未决；已和解/已驳回为已结。未决争议计入维度4评分。"])
sheet_table(wb,"催收记录",f"{ENTITY} · 回款催收记录台账（12条）",["催收ID","合同ID","催收日期","催收方式","涉及金额USD","客户反馈","承诺回款日","下一步动作"],
 [[c[0],c[1],dt(c[2]),c[3],float(D(c[4])),c[5],c[6] if isinstance(c[6],date) else (dt(c[6]) if c[6] else ""),c[7]] for c in COLLECTIONS],
 [12,12,12,14,14,44,14,44],{3:"yyyy-mm-dd",7:"yyyy-mm-dd",5:NUM2},
 ["催收方式含邮件提醒/电话催收/催告函/律师函/二次催告函；承诺回款日为空表示客户未作出承诺；涉及金额为该合同逾期应收余额。"])
sheet_table(wb,"阶段分值口径",f"{ENTITY} · 争议阶段分值与催收口径",["项目","口径"],[
 ["阶段分值","诉讼中60/仲裁中40/调解中25/协商中15；已和解、已驳回计0"],
 ["未决争议","协商中/调解中/仲裁中/诉讼中四阶段均计入维度4"],
 ["催收闭环","承诺回款日早于基准日未兑现的，升级催告或律师函并冻结新增信用"]],[18,110])
wb.save(os.path.join(ATT,"附件05_争议与催收台账.xlsx"))

# ---------- deliverable ----------
AR_DERIVED={}
for (aid,cid,inv,due,amt,paid) in AR_ROWS:
    bal=money(D(amt)-D(paid)); od = bal>0 and dt(due)<AS_OF
    odays=(AS_OF-dt(due)).days if od else 0
    bk="未逾期" if not od else ("1-30天" if odays<=30 else "31-60天" if odays<=60 else "61-90天" if odays<=90 else "90天以上")
    AR_DERIVED[aid]=dict(bal=bal,od=od,odays=odays,bucket=bk)
DSP_DERIVED={d[0]:dict(open=d[5] in OPEN_STAGES,pts=(STAGE_PTS[d[5]] if d[5] in OPEN_STAGES else 0),oamt=(D(d[3]) if d[5] in OPEN_STAGES else D("0.00"))) for d in DISPUTES}
COL_DERIVED={}
for c in COLLECTIONS:
    p=c[6]
    COL_DERIVED[c[0]]="无承诺" if not p else ("承诺已过" if isinstance(p,date) and p<AS_OF else "待兑现")
SIG_CONTRACTS=sorted({s[1] for s in SIGNALS})
assert len(SIG_CONTRACTS)==12
GRADE_ORDER_IDX={g:i for i,g in enumerate(GRADE_ORDER)}
GRADE_OWNER={"重大风险":"客户成功经理","高风险":"海外销售经理","中风险":"销售运营专员","低风险":"合同管理员"}
GRADE_SLA={"重大风险":3,"高风险":7,"中风险":14,"低风险":30}
GRADE_ACTION={
 "重大风险":"立即升级：客户成功经理牵头，48小时内冻结新增信用额度，法务同步介入争议与回款联合处置",
 "高风险":"海外销售经理牵头制定客户挽回方案，同步评估争议谈判与催收法律路径，7日内输出整改承诺",
 "中风险":"销售运营专员核实信号与应收明细，14日内出具整改计划并跟踪解除进度",
 "低风险":"合同管理员纳入例行复核清单，30日内复核信号解除与回款到账情况",
}
def basis_text(c):
    parts=[]
    sg,ar,dsp=c["sig"],c["ar"],c["dsp"]
    if sg["del_n"]: parts.append(f"交付逾期{sg['del_n']}起累计{sg['del_days']}天")
    if sg["qc_c"]: parts.append(f"90天投诉{sg['qc_c']}件(严重{sg['qc_s']})")
    if sg["sales_n"]: parts.append(f"销量预警{sg['sales_n']}起")
    if sg["term_n"]: parts.append(f"商务条款异常{sg['term_n']}起")
    if ar["od_bal"]>0: parts.append(f"逾期应收{float(ar['od_bal']):.0f}USD/{ar['od_n']}票")
    if dsp["n"]: parts.append(f"未决争议{dsp['n']}笔/{float(dsp['amt']):.0f}USD")
    return "；".join(parts) if parts else "例行复核"
ESC=sorted(ABN,key=lambda c:(GRADE_ORDER_IDX[c["grade"]],-c["total"],c["id"]))
assert len(ESC)==16 and [c["id"] for c in ESC[:2]]==["HT-011","HT-001"]
CID_ROW={c["id"]:i+4 for i,c in enumerate(ROWS)}

wb=openpyxl.Workbook(); ws=wb.active; ws.title="核验结论总览"
ws.cell(1,1,f"{ENTITY} · 合同异常专项跟踪报告").font=TF; ws.merge_cells("A1:H1")
for row,label,val,fmt in [
 (3,"评分基准日",AS_OF,"yyyy-mm-dd"),(4,"合同总数",("=COUNTA('合同风险评分'!A4:A33)",30),INT),
 (5,"异常跟踪合同数",("=COUNTIF('合同风险评分'!Y4:Y33,1)",16),INT),
 (6,"异常占比",("=B5/B4",16/30),PCT6),
 (7,"信号事件总数",("=COUNTA('异常信号复算'!A4:A22)",19),INT),
 (8,"应收账款余额合计",("=SUM('应收账龄分析'!H4:H34)",4105000.0),NUM2),
 (9,"未决争议金额合计",("=SUM('争议与催收'!K4:K11)",486000.0),NUM2)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,11,j,h,bold=True,fill=HDR)
overview=[
 ["重大风险合同数","=COUNTIFS('合同风险评分'!$U$4:$U$33,\"重大风险\",'合同风险评分'!$Y$4:$Y$33,1)",2,INT],
 ["高风险合同数","=COUNTIFS('合同风险评分'!$U$4:$U$33,\"高风险\",'合同风险评分'!$Y$4:$Y$33,1)",5,INT],
 ["中风险合同数","=COUNTIFS('合同风险评分'!$U$4:$U$33,\"中风险\",'合同风险评分'!$Y$4:$Y$33,1)",4,INT],
 ["低风险合同数（异常子集）","=COUNTIFS('合同风险评分'!$U$4:$U$33,\"低风险\",'合同风险评分'!$Y$4:$Y$33,1)",5,INT],
 ["异常子集合计","=SUM(B12:B15)",16,INT],
 ["进行中信号数","=COUNTIF('异常信号复算'!$O$4:$O$22,1)",16,INT],
 ["已解除信号数","=COUNTA('异常信号复算'!$A$4:$A$22)-B17",3,INT],
 ["逾期应收余额","=SUMIF('应收账龄分析'!$J$4:$J$34,1,'应收账龄分析'!$H$4:$H$34)",1310000.0,NUM2],
 ["未到期应收余额","=SUMIF('应收账龄分析'!$J$4:$J$34,0,'应收账龄分析'!$H$4:$H$34)",2795000.0,NUM2],
 ["逾期票据数","=COUNTIF('应收账龄分析'!$J$4:$J$34,1)",10,INT],
 ["未决争议数","=COUNTIF('争议与催收'!$I$4:$I$11,1)",7,INT],
 ["已结争议数","=COUNTIF('争议与催收'!$I$4:$I$11,0)",1,INT],
 ["催收记录数","=COUNTA('争议与催收'!$A$21:$A$32)",12,INT],
 ["承诺已过催收数","=COUNTIF('争议与催收'!$J$21:$J$32,\"承诺已过\")",2,INT],
 ["待兑现承诺数","=COUNTIF('争议与催收'!$J$21:$J$32,\"待兑现\")",5,INT],
 ["无承诺催收数","=COUNTIF('争议与催收'!$J$21:$J$32,\"无承诺\")",5,INT],
]
for i,(name,f,v,fmt) in enumerate(overview,12):
    put(ws,i,1,name); put(ws,i,2,(f,v),fmt=fmt); put(ws,i,3,"异常专项跟踪口径")
autowidth(ws,[30,18,52]); wrap_all(ws,1)

# Contract risk scoring sheet
ws=wb.create_sheet("合同风险评分")
ch=["合同ID","客户名称","区域","合同类型","签订日期","生效日期","到期日期","合同金额USD","自动续约","账期天数","合同状态","剩余天数","状态分桶","分桶基准分","维度1_交付逾期","维度2_品质销量","维度3_回款敞口","维度4_争议升级","维度5_续约条款","加权总分","风险等级","进行中信号数","未决争议数","逾期应收余额","异常标记","备注"]
ws.cell(1,1,f"{ENTITY} · 30份合同五维风险评分").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ch))
for j,h in enumerate(ch,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
SIGO="'异常信号复算'"; ARS="'应收账龄分析'"; DPS="'争议与催收'"
for idx,c in enumerate(ROWS):
    r=idx+4; sg,ar,dsp=c["sig"],c["ar"],c["dsp"]
    grade_f=(f'=IF(OR(T{r}>=70,AND((IF(O{r}>=70,1,0)+IF(P{r}>=70,1,0)+IF(Q{r}>=70,1,0)+IF(R{r}>=70,1,0)+IF(S{r}>=70,1,0))>=2,T{r}>=40)),"重大风险",'
              f'IF(OR(T{r}>=50,MAX(O{r}:S{r})>=90),"高风险",IF(OR(T{r}>=25,MAX(O{r}:S{r})>=70),"中风险","低风险")))')
    vals=[c["id"],c["name"],c["region"],c["ctype"],c["sign"],c["start"],c["end"],float(c["amount"]),c["auto"],c["terms"],c["status"],
      (f"=G{r}-'核验结论总览'!$B$3",c["days"]),
      (f'=IF(OR(K{r}="已终止",K{r}="待签署"),"不适用",IF(L{r}<0,"已到期",IF(L{r}<=30,"0-30天",IF(L{r}<=60,"31-60天",IF(L{r}<=90,"61-90天",IF(L{r}<=180,"91-180天","180天以上"))))))',c["bucket"]),
      (f"=VLOOKUP(M{r},'核验说明'!$A$18:$B$24,2,FALSE)",BUCKET_BASE[c["bucket"]]),
      (f"=MIN(100,COUNTIFS({SIGO}!$B$4:$B$22,A{r},{SIGO}!$C$4:$C$22,\"交付逾期预警\",{SIGO}!$O$4:$O$22,1)*30+SUMIFS({SIGO}!$H$4:$H$22,{SIGO}!$B$4:$B$22,A{r},{SIGO}!$C$4:$C$22,\"交付逾期预警\",{SIGO}!$O$4:$O$22,1)*2)",c["s1"]),
      (f"=MIN(100,SUMIFS({SIGO}!$I$4:$I$22,{SIGO}!$B$4:$B$22,A{r},{SIGO}!$C$4:$C$22,\"品质投诉超标预警\",{SIGO}!$O$4:$O$22,1)*6+SUMIFS({SIGO}!$J$4:$J$22,{SIGO}!$B$4:$B$22,A{r},{SIGO}!$C$4:$C$22,\"品质投诉超标预警\",{SIGO}!$O$4:$O$22,1)*12+SUMIFS({SIGO}!$P$4:$P$22,{SIGO}!$B$4:$B$22,A{r})*0.5+COUNTIFS({SIGO}!$B$4:$B$22,A{r},{SIGO}!$C$4:$C$22,\"销量承诺未达预警\",{SIGO}!$O$4:$O$22,1)*10)",c["s2"]),
      (f"=MIN(100,SUMIFS({ARS}!$I$4:$I$34,{ARS}!$B$4:$B$34,A{r},{ARS}!$J$4:$J$34,1)*0.8+SUMIFS({ARS}!$H$4:$H$34,{ARS}!$B$4:$B$34,A{r},{ARS}!$J$4:$J$34,1)/H{r}*80+COUNTIFS({ARS}!$B$4:$B$34,A{r},{ARS}!$J$4:$J$34,1)*8)",c["s3"]),
      (f"=MIN(100,COUNTIFS({DPS}!$B$4:$B$11,A{r},{DPS}!$I$4:$I$11,1)*25+SUMIFS({DPS}!$J$4:$J$11,{DPS}!$B$4:$B$11,A{r},{DPS}!$I$4:$I$11,1)+MIN(30,SUMIFS({DPS}!$K$4:$K$11,{DPS}!$B$4:$B$11,A{r},{DPS}!$I$4:$I$11,1)/H{r}*100))",c["s4"]),
      (f"=MIN(100,N{r}+IF(AND(I{r}=\"否\",K{r}=\"履约中\"),20,IF(AND(I{r}=\"否\",K{r}=\"已到期未续签\"),10,0))+COUNTIFS({SIGO}!$B$4:$B$22,A{r},{SIGO}!$C$4:$C$22,\"商务条款异常预警\",{SIGO}!$O$4:$O$22,1)*15)",c["s5"]),
      (f"=O{r}*0.2+P{r}*0.15+Q{r}*0.3+R{r}*0.2+S{r}*0.15",c["total"]),
      (grade_f,c["grade"]),
      (f"=COUNTIFS({SIGO}!$B$4:$B$22,A{r},{SIGO}!$O$4:$O$22,1)",sg["active_n"]),
      (f"=COUNTIFS({DPS}!$B$4:$B$11,A{r},{DPS}!$I$4:$I$11,1)",dsp["n"]),
      (f"=SUMIFS({ARS}!$H$4:$H$34,{ARS}!$B$4:$B$34,A{r},{ARS}!$J$4:$J$34,1)",float(ar["od_bal"])),
      (f"=IF(OR(V{r}>0,W{r}>0,X{r}>0),1,0)",1 if c["abnormal"] else 0),
      c["remark"]]
    fmts={5:"yyyy-mm-dd",6:"yyyy-mm-dd",7:"yyyy-mm-dd",8:NUM2,10:INT,12:INT,14:INT,15:'0.0000',16:'0.0000',17:'0.0000',18:'0.0000',19:'0.0000',20:'0.0000',22:INT,23:INT,24:NUM2,25:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
autowidth(ws,[12,24,10,16,12,12,12,14,10,10,14,10,12,10,13,13,13,13,13,10,10,12,11,14,10,52]); wrap_all(ws,1); ws.freeze_panes="A4"
put(ws,35,1,"闭合校验",bold=True); ws.merge_cells("A35:F35")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,36,j,h,bold=True,fill=HDR)
checks=[
 ("合同总数","=COUNTA(A4:A33)",30,"30份合同全覆盖"),
 ("异常标记数","=COUNTIF(Y4:Y33,1)",16,"进行中信号/未决争议/逾期应收任一命中"),
 ("异常等级合计","=COUNTIFS($U$4:$U$33,\"重大风险\",$Y$4:$Y$33,1)+COUNTIFS($U$4:$U$33,\"高风险\",$Y$4:$Y$33,1)+COUNTIFS($U$4:$U$33,\"中风险\",$Y$4:$Y$33,1)+COUNTIFS($U$4:$U$33,\"低风险\",$Y$4:$Y$33,1)",16,"四级互斥且仅统计异常子集"),
 ("非异常低风险数","=COUNTIFS($U$4:$U$33,\"低风险\",$Y$4:$Y$33,0)",14,"非异常14家全部低风险"),
 ("重大+高风险复核","=COUNTIFS($U$4:$U$33,\"重大风险\")+COUNTIFS($U$4:$U$33,\"高风险\")",7,"重大2+高5=7"),
]
for row,(name,lf,lv,note) in enumerate(checks,37):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(f"={lv}",lv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},4)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.0001,"通过","失败")',"通过")); put(ws,row,6,note)

# Signal recalculation sheet
ws=wb.create_sheet("异常信号复算")
sh=["信号ID","合同ID","信号类型","信号日期","处置状态","严重度","事件摘要","交付逾期天数","90天投诉件数","严重投诉件数","适用季度","承诺销量","实际销量","达成率","进行中标记","销量缺口率"]
ws.cell(1,1,f"{ENTITY} · 异常信号复算与聚合").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(sh))
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
for idx,s in enumerate(SIGNALS):
    (sid,cid,stype,sdate,status,sev,summary,days_late,qc_c,qc_s,quarter,prom,actual,rate)=s
    r=idx+4; active=1 if status=="进行中" else 0
    shortfall=(1.0-rate)*100.0 if (active and stype=="销量承诺未达预警") else 0.0
    vals=[sid,cid,stype,dt(sdate),status,sev,summary,days_late,qc_c,qc_s,quarter,prom,actual,float(rate),
      (f'=IF(E{r}="进行中",1,0)',active),
      (f'=IF(AND(C{r}="销量承诺未达预警",O{r}=1),(1-N{r})*100,0)',shortfall)]
    fmts={4:"yyyy-mm-dd",8:INT,9:INT,10:INT,12:INT,13:INT,14:PCT6,15:INT,16:'0.0000'}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,24,1,"按合同信号聚合（进行中口径）",bold=True); ws.merge_cells("A24:F24")
for j,h in enumerate(["合同ID","交付逾期","品质投诉","销量承诺","商务条款","进行中合计"],1): put(ws,25,j,h,bold=True,fill=HDR)
for idx,cid in enumerate(SIG_CONTRACTS):
    r=idx+26
    vals=[cid,
      (f'=COUNTIFS($B$4:$B$22,A{r},$C$4:$C$22,"交付逾期预警",$O$4:$O$22,1)',sum(1 for s in SIGNALS if s[1]==cid and s[2]=="交付逾期预警" and s[4]=="进行中")),
      (f'=COUNTIFS($B$4:$B$22,A{r},$C$4:$C$22,"品质投诉超标预警",$O$4:$O$22,1)',sum(1 for s in SIGNALS if s[1]==cid and s[2]=="品质投诉超标预警" and s[4]=="进行中")),
      (f'=COUNTIFS($B$4:$B$22,A{r},$C$4:$C$22,"销量承诺未达预警",$O$4:$O$22,1)',sum(1 for s in SIGNALS if s[1]==cid and s[2]=="销量承诺未达预警" and s[4]=="进行中")),
      (f'=COUNTIFS($B$4:$B$22,A{r},$C$4:$C$22,"商务条款异常预警",$O$4:$O$22,1)',sum(1 for s in SIGNALS if s[1]==cid and s[2]=="商务条款异常预警" and s[4]=="进行中"))]
    tot=sum(v[1] if isinstance(v,tuple) else v for v in vals[1:])
    vals.append((f"=B{r}+C{r}+D{r}+E{r}",tot))
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=INT if j>1 else None)
put(ws,40,1,"台账闭合校验",bold=True); ws.merge_cells("A40:F40")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,41,j,h,bold=True,fill=HDR)
vchecks=[
 ("信号总数","=COUNTA(A4:A22)",19,"=19",19,"19条信号全覆盖"),
 ("进行中+已解除","=SUM(O4:O22)+COUNTIF(E4:E22,\"已解除\")",19,"=19",19,"状态闭合"),
 ("进行中信号合计","=SUM(O4:O22)",16,"=16",16,"仅进行中计入评分"),
 ("有信号合同数","=COUNTA(A26:A37)",12,"=12",12,"聚合表覆盖全部信号合同"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(vchecks,42):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,12,18,12,10,10,48,12,12,12,10,12,12,10,10,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# AR aging sheet
ws=wb.create_sheet("应收账龄分析")
ah=["应收ID","合同ID","客户名称","开票日期","到期日期","应收金额USD","已回款USD","余额USD","逾期天数","逾期标记","账龄分桶"]
ws.cell(1,1,f"{ENTITY} · 应收账款账龄与逾期分析").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ah))
for j,h in enumerate(ah,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
for idx,row in enumerate(AR_ROWS):
    (aid,cid,inv,due,amt,paid)=row; r=idx+4; d=AR_DERIVED[aid]
    vals=[aid,cid,CUST[cid],dt(inv),dt(due),float(D(amt)),float(D(paid)),
      (f"=ROUND(F{r}-G{r},2)",float(d["bal"])),
      (f"=IF(AND(H{r}>0,E{r}<'核验结论总览'!$B$3),'核验结论总览'!$B$3-E{r},0)",d["odays"]),
      (f"=IF(I{r}>0,1,0)",1 if d["od"] else 0),
      (f'=IF(J{r}=0,"未逾期",IF(I{r}<=30,"1-30天",IF(I{r}<=60,"31-60天",IF(I{r}<=90,"61-90天","90天以上"))))',d["bucket"])]
    fmts={4:"yyyy-mm-dd",5:"yyyy-mm-dd",6:NUM2,7:NUM2,8:NUM2,9:INT,10:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,36,1,"账龄汇总",bold=True); ws.merge_cells("A36:K36")
aging_rows=[
 ("未到期金额",f'=SUMIF(K4:K34,"未逾期",H4:H34)',2795000.0,NUM2),
 ("1-30天逾期金额",'=SUMIFS(H4:H34,K4:K34,"1-30天")',370000.0,NUM2),
 ("31-60天逾期金额",'=SUMIFS(H4:H34,K4:K34,"31-60天")',550000.0,NUM2),
 ("61-90天逾期金额",'=SUMIFS(H4:H34,K4:K34,"61-90天")',130000.0,NUM2),
 ("90天以上逾期金额",'=SUMIFS(H4:H34,K4:K34,"90天以上")',260000.0,NUM2),
 ("逾期应收余额合计",'=SUMIF(J4:J34,1,H4:H34)',1310000.0,NUM2),
 ("应收余额总计",'=SUM(H4:H34)',4105000.0,NUM2),
 ("票据总数",'=COUNTA(A4:A34)',31,INT),
 ("逾期票据数",'=COUNTIF(J4:J34,1)',10,INT),
]
for i,(name,f,v,fmt) in enumerate(aging_rows,37):
    put(ws,i,1,name,bold=True); put(ws,i,2,(f,v),fmt=fmt)
put(ws,48,1,"闭合校验",bold=True); ws.merge_cells("A48:F48")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,49,j,h,bold=True,fill=HDR)
achecks=[
 ("票据总数","=COUNTA(A4:A34)",31,"=31",31,"31张应收全覆盖"),
 ("余额合计","=SUM(H4:H34)",4105000.0,"=4105000",4105000.0,"应收-已回款逐票闭合"),
 ("逾期+未到期","=SUMIF(J4:J34,1,H4:H34)+SUMIF(J4:J34,0,H4:H34)",4105000.0,"=SUM(H4:H34)",4105000.0,"二分互斥"),
 ("账龄四桶合计","=SUMIFS(H4:H34,K4:K34,\"1-30天\")+SUMIFS(H4:H34,K4:K34,\"31-60天\")+SUMIFS(H4:H34,K4:K34,\"61-90天\")+SUMIFS(H4:H34,K4:K34,\"90天以上\")",1310000.0,"=SUMIF(J4:J34,1,H4:H34)",1310000.0,"四桶=逾期合计"),
 ("逾期票据数","=COUNTIF(J4:J34,1)",10,"=10",10,"余额>0且到期日早于基准日"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(achecks,50):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[14,12,24,12,12,14,14,14,10,10,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# Disputes & collections sheet
ws=wb.create_sheet("争议与催收")
dh=["争议ID","合同ID","争议类型","争议金额USD","发生日期","处理阶段","主责岗位","备注","未决标记","阶段分值","未决金额"]
ws.cell(1,1,f"{ENTITY} · 合同争议与回款催收台账").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(dh))
for j,h in enumerate(dh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
for idx,d in enumerate(DISPUTES):
    r=idx+4; dd=DSP_DERIVED[d[0]]
    vals=[d[0],d[1],d[2],float(D(d[3])),dt(d[4]),d[5],d[6],d[7],
      (f'=IF(OR(F{r}="协商中",F{r}="调解中",F{r}="仲裁中",F{r}="诉讼中"),1,0)',1 if dd["open"] else 0),
      (f'=IF(F{r}="诉讼中",60,IF(F{r}="仲裁中",40,IF(F{r}="调解中",25,IF(F{r}="协商中",15,0))))',dd["pts"]),
      (f"=IF(I{r}=1,D{r},0)",float(dd["oamt"]))]
    fmts={5:"yyyy-mm-dd",4:NUM2,9:INT,10:INT,11:NUM2}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,13,1,"未决争议汇总",bold=True); ws.merge_cells("A13:K13")
dsum=[
 ("未决争议数",'=COUNTIF(I4:I11,1)',7,INT),
 ("未决金额合计",'=SUM(K4:K11)',486000.0,NUM2),
 ("阶段分值合计",'=SUM(J4:J11)',185,INT),
 ("已结争议数",'=COUNTIF(I4:I11,0)',1,INT),
]
for i,(name,f,v,fmt) in enumerate(dsum,14):
    put(ws,i,1,name,bold=True); put(ws,i,2,(f,v),fmt=fmt)
put(ws,19,1,"催收记录",bold=True); ws.merge_cells("A19:K19")
ch2=["催收ID","合同ID","催收日期","催收方式","涉及金额USD","客户反馈","承诺回款日","下一步动作","承诺序列值","承诺状态","承诺偏离天数"]
for j,h in enumerate(ch2,1): put(ws,20,j,h,bold=True,fill=HDR)
ws.row_dimensions[20].height=32
for idx,c in enumerate(COLLECTIONS):
    r=idx+21
    pdate=c[6] if isinstance(c[6],date) else None
    seq=0 if pdate is None else float(to_excel(pdate))
    dev=None if pdate is None else (pdate-AS_OF).days
    vals=[c[0],c[1],dt(c[2]),c[3],float(D(c[4])),c[5],pdate,c[7],
      (f"=IF(ISBLANK(G{r}),0,G{r})",seq),
      (f'=IF(I{r}=0,"无承诺",IF(I{r}<\'核验结论总览\'!$B$3,"承诺已过","待兑现"))',COL_DERIVED[c[0]]),
      (f'=IF(I{r}=0,"—",I{r}-\'核验结论总览\'!$B$3)',dev if dev is not None else "—")]
    fmts={3:"yyyy-mm-dd",5:NUM2,7:"yyyy-mm-dd",9:INT,11:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
ws.column_dimensions["I"].hidden=True
put(ws,34,1,"催收闭环汇总",bold=True); ws.merge_cells("A34:K34")
csum=[
 ("无承诺催收数",'=COUNTIF(J21:J32,"无承诺")',5,INT),
 ("承诺已过催收数",'=COUNTIF(J21:J32,"承诺已过")',2,INT),
 ("待兑现承诺数",'=COUNTIF(J21:J32,"待兑现")',5,INT),
 ("催收记录合计",'=COUNTA(A21:A32)',12,INT),
]
for i,(name,f,v,fmt) in enumerate(csum,35):
    put(ws,i,1,name,bold=True); put(ws,i,2,(f,v),fmt=fmt)
autowidth(ws,[12,12,18,14,12,12,14,56,10,10,14,14,52,44,14,44]); wrap_all(ws,1); ws.freeze_panes="A4"

# Escalation queue sheet
ws=wb.create_sheet("升级行动清单")
qh=["优先级","合同ID","客户名称","风险等级","加权总分","主责岗位","升级动作","SLA天数","处理截止日","关键依据"]
ws.cell(1,1,f"{ENTITY} · 异常合同升级行动清单（16家）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(qh))
for j,h in enumerate(qh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
CID_ROW={c["id"]:i+4 for i,c in enumerate(ROWS)}
for idx,c in enumerate(ESC):
    r=idx+4; src=CID_ROW[c["id"]]; sla=GRADE_SLA[c["grade"]]
    vals=[idx+1,
      (f"='合同风险评分'!A{src}",c["id"]),
      (f"='合同风险评分'!B{src}",c["name"]),
      (f"='合同风险评分'!U{src}",c["grade"]),
      (f"='合同风险评分'!T{src}",c["total"]),
      (f'=IF(D{r}="重大风险","客户成功经理",IF(D{r}="高风险","海外销售经理",IF(D{r}="中风险","销售运营专员","合同管理员")))',GRADE_OWNER[c["grade"]]),
      (f'=IF(D{r}="重大风险","{GRADE_ACTION["重大风险"]}",IF(D{r}="高风险","{GRADE_ACTION["高风险"]}",IF(D{r}="中风险","{GRADE_ACTION["中风险"]}","{GRADE_ACTION["低风险"]}")))',GRADE_ACTION[c["grade"]]),
      (f'=IF(D{r}="重大风险",3,IF(D{r}="高风险",7,IF(D{r}="中风险",14,30)))',sla),
      (f"='核验结论总览'!$B$3+H{r}",to_excel(AS_OF+timedelta(days=sla))),
      basis_text(c)]
    fmts={1:INT,5:'0.0000',8:INT,9:"yyyy-mm-dd"}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,22,1,"队列闭合",bold=True); ws.merge_cells("A22:J22")
for row,(g,cnt) in enumerate([("重大风险",2),("高风险",5),("中风险",4),("低风险",5)],23):
    put(ws,row,1,g); put(ws,row,2,(f'=COUNTIF($D$4:$D$19,A{row})',cnt),fmt=INT); put(ws,row,3,(f'=B{row}/16',cnt/16),fmt=PCT6)
put(ws,28,1,"合计",bold=True); put(ws,28,2,("=SUM(B23:B26)",16),fmt=INT,bold=True); put(ws,28,3,("=SUM(C23:C26)",1.0),fmt=PCT6,bold=True)
put(ws,30,1,"异常子集核对",bold=True); put(ws,30,2,("=COUNTIF('合同风险评分'!$Y$4:$Y$33,1)",16),fmt=INT); put(ws,30,3,("=B30-B28",0),fmt=INT); put(ws,30,4,(f'=IF(ABS(C30)<0.005,"通过","失败")',"通过"))
autowidth(ws,[8,12,24,10,10,14,72,10,14,64]); wrap_all(ws,1); ws.freeze_panes="A4"

# Notes & rule snapshot sheet
ws=wb.create_sheet("核验说明")
ws.cell(1,1,f"{ENTITY} · 核验说明与规则快照").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("评分基准日",f"{AS_OF.isoformat()}；剩余天数=基准日-到期日，负值为已到期"),
 ("异常子集","进行中信号、未决争议、逾期应收任一命中即异常；三线并集去重后共16家"),
 ("五维权重","交付20%/品质销量15%/回款30%/争议20%/续约15%；各维上限100，加权总分=Σ维度×权重"),
 ("等级判定","重大风险：总分≥70或(≥2维≥70且总分≥40)；高风险：总分≥50或任一维≥90；中风险：总分≥25或任一维≥70；其余低风险"),
 ("分桶口径","已终止/待签署不适用；已到期/0-30/31-60/61-90/91-180/180天以上对应基准分50/40/30/20/10/0"),
 ("争议分值","诉讼中60/仲裁中40/调解中25/协商中15；已和解、已驳回计0且不计未决"),
 ("逾期口径","余额=应收-已回款>0且到期日早于基准日；账龄按1-30/31-60/61-90/90天以上分桶"),
 ("升级SLA","重大风险3天/高风险7天/中风险14天/低风险30天；截止日=基准日+SLA"),
 ("统计口径","百分比0.000000%；金额Decimal+ROUND_HALF_UP两位；所有计数与金额勾稽差为0"),
 ("平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
put(ws,16,1,"状态分桶基准分",bold=True); ws.merge_cells("A16:B16")
for j,h in enumerate(["分桶","基准分"],1): put(ws,17,j,h,bold=True,fill=HDR)
for i,(b,base) in enumerate([("已到期",50),("0-30天",40),("31-60天",30),("61-90天",20),("91-180天",10),("180天以上",0),("不适用",0)],18):
    put(ws,i,1,b); put(ws,i,2,base,fmt=INT)
put(ws,26,1,"争议阶段分值",bold=True); ws.merge_cells("A26:B26")
for j,h in enumerate(["阶段","分值"],1): put(ws,27,j,h,bold=True,fill=HDR)
for i,(st,pts) in enumerate([("诉讼中",60),("仲裁中",40),("调解中",25),("协商中",15),("已和解",0),("已驳回",0)],28):
    put(ws,i,1,st); put(ws,i,2,pts,fmt=INT)
autowidth(ws,[22,28,30,30,30,30]); wrap_all(ws,1)

# Save and independent readback validation.
name="合同异常专项跟踪报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
detail=wv["合同风险评分"]
for idx,c in enumerate(ROWS,4):
    assert detail.cell(idx,25).value == (1 if c["abnormal"] else 0),(idx,detail.cell(idx,25).value)
    assert abs(detail.cell(idx,20).value - c["total"]) < 1e-6
    assert detail.cell(idx,21).value == c["grade"],(idx,detail.cell(idx,21).value,c["grade"])
    assert detail.cell(idx,13).value == c["bucket"]
assert all(wv["合同风险评分"].cell(r,5).value == "通过" for r in range(37,42))
assert all(wv["异常信号复算"].cell(r,5).value == "通过" for r in range(42,46))
assert all(wv["应收账龄分析"].cell(r,5).value == "通过" for r in range(50,55))
assert wv["升级行动清单"].cell(30,4).value == "通过"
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

GRADE_IDS={g:[c["id"] for c in ABN if c["grade"]==g] for g in GRADE_ORDER}
GRADE_TOT={g:[round(c["total"],4) for c in ABN if c["grade"]==g] for g in GRADE_ORDER}
TOT_ABN=[c["total"] for c in ABN]
SIG_TYPE_CNT_ALL=Counter(s[2] for s in SIGNALS); SIG_TYPE_CNT_ACT=Counter(s[2] for s in SIG_ACTIVE)
COL_STATUS_CNT=Counter(COL_DERIVED.values())
assert COL_STATUS_CNT=={"无承诺":5,"承诺已过":2,"待兑现":5},COL_STATUS_CNT
DSP_PTS_OPEN=sum(DD["pts"] for DD in DSP_DERIVED.values())
assert DSP_PTS_OPEN==185
assert len(ESC)==16
TODAY=date.today().isoformat()

stats_core={
 "contract_total":len(ROWS),"abnormal_total":len(ABN),
 "status_counts":{k:CNT_STATUS[k] for k in ("履约中","已到期未续签","已终止","待签署")},
 "bucket_counts":{k:CNT_BUCKET.get(k,0) for k in BUCKETS},
 "grade_counts_abnormal":{g:GRADE_CNT.get(g,0) for g in GRADE_ORDER},
 "grade_ids_abnormal":GRADE_IDS,
 "abnormal_total_score_min":round(min(TOT_ABN),4),"abnormal_total_score_max":round(max(TOT_ABN),4),
 "abnormal_total_score_avg":round(sum(TOT_ABN)/len(TOT_ABN),4),
 "signal_total":len(SIGNALS),"signal_active":len(SIG_ACTIVE),"signal_resolved":len(SIG_RESOLVED),
 "signal_type_counts":{t:SIG_TYPE_CNT_ALL.get(t,0) for t in SIG_TYPES},
 "signal_type_active_counts":{t:SIG_TYPE_CNT_ACT.get(t,0) for t in SIG_TYPES},
 "signal_contract_count":len(SIG_CONTRACTS),
 "ar_invoice_total":len(AR_ROWS),"ar_overdue_invoice_count":len(OD_INVS),"ar_overdue_contract_count":len(OD_CONTRACTS),
 "ar_overdue_amount":float(OD_TOTAL),"ar_current_amount":float(CUR_TOT),"ar_balance_total":float(AR_TOT),
 "aging_amounts":{k:float(v) for k,v in AGING.items()},
 "overdue_contracts":OD_CONTRACTS,
 "dispute_total":len(DISPUTES),"dispute_open":len(DSP_OPEN),"dispute_closed":len(DSP_CLOSED),
 "dispute_open_amount":float(DSP_OPEN_AMT),"dispute_open_stage_points":DSP_PTS_OPEN,
 "collection_total":len(COLLECTIONS),"collection_contract_count":len(COL_CONTRACTS),
 "collection_promise_status":{k:COL_STATUS_CNT[k] for k in ("无承诺","承诺已过","待兑现")},
 "escalation_queue_count":len(ESC),
 "queue_order":[c["id"] for c in ESC],
}
CLOSURE_DIFFS.update({"queue_count":len(ESC)-16,"grade_ids_sum":sum(len(v) for v in GRADE_IDS.values())-len(ABN)})
assert all(v==0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc="关键客户销售工作流是「海外销售/客户成功」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖大客户销售方案制定、报价商务条款、交付排期、合同签署与回款跟踪的全链路质量门禁。"
roles="客户成功经理、海外销售经理、大客户销售代表、销售运营专员、合同管理员"
ability_options="跟踪客户合同状态 ||| 合同到期分桶与状态判定 ||| 多维风险评分与等级划分 ||| 金额敞口与应收逾期测算 ||| 续约行动清单与自动续约管理"

prompt=f"""你是{ENTITY}客户成功经理。公司境外经销合同台账共30份，评分基准日2026-12-15。例行到期巡检之外，本次专项任务是合同异常跟踪：对命中异常信号的合同做违约预警复核、争议处理跟踪与回款催收管理，输出《合同异常专项跟踪报告.xlsx》，供客户成功与销售运营周会、法务争议评审和催收排期使用。

现提供：附件01合同异常跟踪任务书与评分规则（五维权重、分桶基准分、等级阈值、争议阶段分值、升级SLA）；附件02合同主数据台账（30份合同）；附件03异常信号台账（19条，四类预警）；附件04应收账款台账（31张）；附件05争议与催收台账（8笔争议+12条催收）。

请完成：①异常子集界定：进行中异常信号、未决争议、逾期应收任一命中即纳入异常跟踪，三线并集去重；②到期分桶与状态判定：按基准日-到期日分已到期/0-30天/31-60天/61-90天/91-180天/180天以上七档，已终止与待签署合同不适用；③五维风险评分：交付逾期（20%）、品质销量（15%）、回款敞口（30%）、争议升级（20%）、续约条款（15%），各维上限100后加权；④等级划分：重大/高/中/低四级规则判定；⑤金额敞口与应收逾期测算：逐票余额、逾期天数、账龄分桶与按合同汇总；⑥争议阶段分值与催收承诺跟踪；⑦输出升级行动清单（主责岗位、升级动作、SLA天数、处理截止日、关键依据），并完成全部计数、金额与占比勾稽。

注意：本题为异常专项跟踪，不替代例行到期巡检；仅进行中信号与未决争议计入评分，已解除信号和已结争议仅留痕。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；30份合同、19条信号、8笔争议、31张应收、12条催收的计数必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《合同异常专项跟踪报告》目标结论
（{ENTITY} · 合同异常专项跟踪 · 基准日2026-12-15）

一、总体结论
30份合同中16家命中异常子集（进行中信号/未决争议/逾期应收任一命中，三线并集去重），占比53.333333%。异常子集风险等级为重大风险{GRADE_CNT["重大风险"]}家、高风险{GRADE_CNT["高风险"]}家、中风险{GRADE_CNT["中风险"]}家、低风险{GRADE_CNT["低风险"]}家；加权总分区间{min(TOT_ABN):.4f}~{max(TOT_ABN):.4f}，均值{sum(TOT_ABN)/len(TOT_ABN):.4f}。

二、合同分桶与状态
合同状态：履约中{CNT_STATUS["履约中"]}、已到期未续签{CNT_STATUS["已到期未续签"]}、已终止{CNT_STATUS["已终止"]}、待签署{CNT_STATUS["待签署"]}。到期分桶：已到期{CNT_BUCKET["已到期"]}、0-30天{CNT_BUCKET["0-30天"]}、31-60天{CNT_BUCKET["31-60天"]}、61-90天{CNT_BUCKET["61-90天"]}、91-180天{CNT_BUCKET["91-180天"]}、180天以上{CNT_BUCKET["180天以上"]}、不适用{CNT_BUCKET["不适用"]}（已终止HT-024、待签署HT-029不参与分桶）。

三、异常信号复核
19条信号中进行中{len(SIG_ACTIVE)}条、已解除{len(SIG_RESOLVED)}条；进行中口径交付逾期{SIG_TYPE_CNT_ACT["交付逾期预警"]}、品质投诉{SIG_TYPE_CNT_ACT["品质投诉超标预警"]}、销量承诺{SIG_TYPE_CNT_ACT["销量承诺未达预警"]}、商务条款{SIG_TYPE_CNT_ACT["商务条款异常预警"]}，覆盖合同{len(SIG_CONTRACTS)}家。已解除信号（HT-005交付逾期、HT-005夏季品质批次、HT-002销量Q3）仅留痕不计分。

四、金额敞口与应收逾期
应收余额合计{float(AR_TOT):,.2f}美元（31张票）；逾期余额{float(OD_TOTAL):,.2f}美元（10张票、7家合同：HT-001/HT-002/HT-011/HT-017/HT-019/HT-022/HT-028），未到期{float(CUR_TOT):,.2f}美元。账龄分桶：1-30天{float(AGING["1-30天"]):,.2f}、31-60天{float(AGING["31-60天"]):,.2f}、61-90天{float(AGING["61-90天"]):,.2f}、90天以上{float(AGING["90天以上"]):,.2f}。逾期大户：HT-011伦敦母婴家居360,000.00（账期异议仲裁中）、HT-028巴厘岛婴童生活馆240,000.00、HT-019东京母婴仓200,000.00（合同已到期未续签）。

五、争议与催收
8笔争议中未决{len(DSP_OPEN)}笔、金额{float(DSP_OPEN_AMT):,.2f}美元，阶段分值合计{DSP_PTS_OPEN}分（诉讼中DP-005计60分、仲裁中DP-003计40分、调解中DP-002计25分、协商中4笔各15分）；已和解1笔DP-008不计分。12条催收覆盖7家逾期合同：无承诺{COL_STATUS_CNT["无承诺"]}条、承诺已过{COL_STATUS_CNT["承诺已过"]}条（HT-001、HT-028承诺未兑现需升级）、待兑现{COL_STATUS_CNT["待兑现"]}条。

六、升级行动
16家异常合同全部进入升级清单：重大风险HT-011（总分55.1579）与HT-001（48.5833）3天SLA立即升级；高风险HT-019/HT-013/HT-003/HT-015/HT-026七日挽回；中风险HT-022/HT-028/HT-005/HT-007十四日整改；低风险HT-017/HT-021/HT-023/HT-009/HT-002三十日例行复核。自动续约=否且已到期未续签的合同在维度5追加续约压力分。

七、交付要求
交付物保留30份合同五维评分与分桶、19条信号复算与按合同聚合、31张应收账龄、8笔争议阶段分值与12条催收承诺状态、16家升级队列（岗位/SLA/截止日/依据）；校验表须闭合全部计数、金额与占比，勾稽差为0。"""

steps=[
 "锁定口径：以2026-12-15为评分基准日；异常子集=进行中信号/未决争议/逾期应收三线并集去重；五维权重、分桶基准分、等级阈值、争议阶段分值、升级SLA以附件01为准。",
 "界定异常子集：逐合同核对信号台账处置状态、争议台账处理阶段、应收台账余额与到期日，三线并集去重得到异常跟踪清单，并与30份合同主数据核对覆盖。",
 "复算到期分桶：按基准日-到期日计算剩余天数并分七档；已终止与待签署合同标记不适用；自动续约=否的履约中/已到期未续签合同在维度5加调整分。",
 "五维评分与等级：按附件01公式逐维计分（各维上限100），加权总分后按重大/高/中/低规则判定；已解除信号与已结争议不计入评分。",
 "金额敞口测算：逐票计算余额与逾期天数，按1-30/31-60/61-90/90天以上分桶，汇总逾期余额、未到期余额与应收总余额并按合同归集。",
 "争议催收跟踪：争议按阶段赋分并汇总未决金额；催收记录按承诺回款日判定无承诺/承诺已过/待兑现；输出升级清单并完成全部勾稽校验。",
]

rubrics=[
 ["异常子集识别完整且口径正确","30份合同逐户核对三条异常线，16家命中异常子集（进行中信号/未决争议/逾期应收任一）；异常合同ID集合与三线并集完全一致","异常跟踪的对象是异常子集而非全部合同；漏判任一信号源或把已解除/已结记录计入都会偏离范围","附件02/03/04/05、交付物合同风险评分/核验结论总览","异常16家、占比53.333333%；非异常14家全部低风险，容差±0家","允许把边界判定写入说明，但三线命中条件不得改变","只按到期天数圈定异常、漏掉争议或逾期应收命中——子集识别失败"],
 ["到期分桶与状态判定正确","剩余天数=到期日-基准日；七档分布为已到期4/0-30天4/31-60天4/61-90天4/91-180天5/180天以上7/不适用2","分桶决定维度5基准分，边界日（恰好30/60/90/180天）与已终止、待签署的排除口径是判分点","附件01分桶规则、交付物合同风险评分","HT-024已终止、HT-029待签署不适用；各档计数如上，容差±0","允许调整分桶展示顺序，但档位边界与不适用规则不得改变","把已终止/待签署计入分桶、按自然月估算剩余天数或边界归属错误——分桶判定失败"],
 ["五维风险评分公式与上限正确","维度1=进行中交付逾期数×30+累计逾期天数×2；维度2=投诉×6+严重×12+销量缺口率×0.5+预警数×10；维度3=逾期天数×0.8+逾期余额/金额×80+票数×8；维度4=未决数×25+阶段分+min(金额占比,30)；维度5=分桶基准+续约调整+条款预警×15；各维上限100，加权0.20/0.15/0.30/0.20/0.15","评分是加权合成而非单维排序；权重、上限与各维公式必须与附件01一致","附件01评分规则、交付物合同风险评分","30份合同×5维=150个维度值全部可复算；容差±0.0001","允许增设辅助列，但五维公式、权重与上限不得改变","漏乘权重、未封顶100、把已解除信号计入或分母用错——评分错误"],
 ["风险等级划分规则正确","重大风险=总分≥70或(≥2维≥70且总分≥40)；高风险=总分≥50或任一维≥90；中风险=总分≥25或任一维≥70；低风险其余","等级是规则判定不是人工指定；HT-015/HT-019/HT-026总分不足50但单维≥90判高风险是关键判例","附件01等级规则、交付物合同风险评分/升级行动清单","异常子集分布重大2/高5/中4/低5；非异常14家全低风险，容差±0家","允许列出判定依据，但四级规则与互斥性不得改变","只按总分分档漏掉单维≥90的升级、或把非异常合同评为中高风险——等级错误"],
 ["应收逾期与账龄测算正确","余额=应收-已回款；逾期=余额>0且到期日早于基准日；31张票中逾期10张=1,310,000.00美元、未到期21张=2,795,000.00、总余额4,105,000.00；账龄1-30天370,000/31-60天550,000/61-90天130,000/90天以上260,000","金额敞口是回款催收与维度3评分的基础；逐票余额、逾期天数与账龄分桶必须闭合","附件04应收台账、交付物应收账龄分析","逾期7家合同ID集合、四档金额如上，勾稽差0，金额容差±0.01","允许增加账龄天数或客户分组分析，但票据口径与分桶边界不得改变","把未到期票据计入逾期、账龄分桶错档或金额无法闭合——敞口测算失败"],
 ["争议阶段分值与未决口径正确","未决=协商中/调解中/仲裁中/诉讼中；分值60/40/25/15；8笔争议中未决7笔=486,000.00美元、阶段分值合计185分；已和解DP-008计0","争议升级风险取决于阶段而非金额大小；诉讼中DP-005（120,000美元）与仲裁中DP-003（150,000美元）须正确赋分","附件05争议台账、交付物争议与催收/合同风险评分","未决7笔、金额486,000.00、分值185，容差±0","允许补充争议责任方分析，但阶段分值与未决口径不得改变","把已结争议计入未决、按金额而非阶段赋分或漏掉多笔同合同争议——争议判定失败"],
 ["催收承诺跟踪与闭环判定正确","12条催收覆盖7家逾期合同；按承诺回款日与基准日比较判定无承诺5条/承诺已过2条/待兑现5条；承诺已过的HT-001、HT-028须升级催告","催收闭环是回款管理的执行抓手；承诺日恰等于基准日（CL-010）属待兑现而非已过","附件05催收台账、交付物争议与催收/核验结论总览","三类计数5/2/5合计12，容差±0","允许增加催收优先级排序，但承诺状态判定口径不得改变","把无承诺记录当已兑现、承诺已过未升级或日期比较方向写反——催收跟踪失败"],
 ["续约行动清单与升级SLA正确","16家异常合同全部进入行动清单；重大风险3天/高风险7天/中风险14天/低风险30天；主责岗位按等级映射（客户成功经理/海外销售经理/销售运营专员/合同管理员）；截止日=基准日+SLA","行动清单把评分结论转化为可执行排期；队列排序按等级优先、同级按总分降序","附件01升级规则、交付物升级行动清单","队列16家、SLA档位3/7/14/30、岗位映射如上，容差±0","允许调整队列内排序细节，但等级-SLA-岗位映射不得改变","漏家、SLA与等级不匹配或截止日计算错误——行动清单失败"],
 ["统计闭合、舍入与精度正确","全部计数闭合：30合同、19信号(16进行中+3解除)、8争议(7未决+1已结)、31应收(10逾期+21未到期)、12催收；金额桥接4105000=1310000+2795000；占比0.000000%、金额Decimal+ROUND_HALF_UP两位","审计底稿必须可复算；勾稽差和精度直接影响可信度","附件01统计口径、交付物各表闭合校验区","所有勾稽差=0；百分比6位小数；金额2位小数，容差±0.01","允许增加更多校验项，但不得改变分母、精度或互斥分类","百分比只留2位、用银行家舍入、类别重叠或勾稽差非零——统计错误"],
 ["异常专项治理洞察与执行建议（加分项）","提出至少1条基于实算结果的治理建议，如HT-011账期异议仲裁期间冻结追加信用、HT-019合同到期未续签且逾期20万需退出评估、HT-026纸尿裤批次异味投诉14件存在平台下架风险、或对承诺已过的HT-001/HT-028立即升级律师函","加分项考察把跟踪底稿转化为专项治理决策的能力","交付物核验结论总览、升级行动清单、争议与催收","建议必须引用具体合同、金额、天数或比例，不得为空泛表述","允许其他等价洞察，如按SLA分层推进或将已解除信号纳入下批预警","只复述结论、无数据支撑，或建议绕过争议仲裁直接追偿——不构成加分"],
]

spec={
 "tid":TID,"s2":"关键客户销售工作流","s3":"跟踪客户合同状态","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年海外销售/客户成功与大客户合同管理经验，主导过境外经销网络的合同全周期管理；熟悉合同到期分桶、违约预警信号分级、多维风险评分、应收账龄与逾期测算、争议阶段管理（协商/调解/仲裁/诉讼）和回款催收升级（邮件/电话/催告函/律师函）；能够把合同、信号、应收、争议、催收五类台账交叉复算为可审计、可执行的异常跟踪报告与升级行动清单。",
 "prompt":prompt,
 "attach_list":"附件01_合同异常跟踪任务书与评分规则.xlsx；附件02_合同主数据台账.xlsx；附件03_异常信号台账.xlsx；附件04_应收账款台账.xlsx；附件05_争议与催收台账.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为异常跟踪不是单表状态检查。附件01固化五维权重、分桶基准分、等级阈值、争议阶段分值、账龄口径和升级SLA；附件02提供30份合同的签订/生效/到期/金额/续约/状态主数据；附件03提供19条四类异常信号及处置状态；附件04提供31张应收票据的开票/到期/金额/回款；附件05提供8笔争议阶段与12条催收承诺记录。缺任一附件，异常子集、分桶、五维评分、账龄或升级清单均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"合同异常专项跟踪报告.xlsx（deliverables/，7个工作表：核验结论总览/合同风险评分/异常信号复算/应收账龄分析/争议与催收/升级行动清单/核验说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含7张工作表：总览给出基准日、合同/信号/应收/争议/催收关键数字；合同风险评分保留30份合同×5维评分、分桶、等级与异常标记；异常信号复算保留19条明细、进行中标记、销量缺口率与按合同聚合；应收账龄分析保留31张票据的余额、逾期天数、账龄分桶与汇总；争议与催收保留8笔争议阶段分值、12条催收承诺状态；升级行动清单给出16家岗位/SLA/截止日/依据；说明表保存规则快照。该底稿是周会评审、法务争议评审和催收排期的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"客户成功经理"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="跟踪客户合同状态 ||| 合同到期分桶与状态判定 ||| 多维风险评分与等级划分 ||| 金额敞口与应收逾期测算 ||| 续约行动清单与自动续约管理 [5/5]"
task_md=f'''---
title: 跟踪客户合同状态（合同异常专项跟踪） 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 跟踪客户合同状态 · 题目卡片（合同异常专项跟踪）

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 关键客户销售工作流 |
| 三级Skill | 跟踪客户合同状态 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 境外经销合同台账30份，评分基准日2026-12-15。任务链路为异常子集三线并集界定→到期分桶与状态判定→五维加权风险评分→四级风险等级→应收账龄与金额敞口→争议阶段分值与催收承诺跟踪→升级行动清单与勾稽闭合。

## 与同波其他题区隔

- 本题是**合同异常专项跟踪**（违约预警+争议处理+回款催收），对象是命中异常信号的16家子集，不是全部30份合同的例行巡检。
- 同 s3 的 T6（7709037455094271787）为合同到期季度跟踪：分桶+风险评分+敞口逾期+续约清单的例行口径；本题额外引入19条异常信号、8笔争议、12条催收记录三条异常线，判定逻辑含争议阶段分值与催收承诺状态。
- 核心证据是五维评分权重、分桶基准分、等级阈值、账龄分桶、争议阶段分值60/40/25/15与升级SLA 3/7/14/30天。
- 场景锚点为专项异常处置，不替代例行到期巡检；已解除信号与已结争议仅留痕不计分。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组三契约；`ability_pick=[0,1,2,3,4]`。能力串保持原文 `[5/5]` 后缀由构建器合成。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 合同：30份；异常子集16家（占比{16/30*100:.6f}%）；非异常14家全部低风险。
- 状态：履约中{CNT_STATUS["履约中"]}、已到期未续签{CNT_STATUS["已到期未续签"]}、已终止{CNT_STATUS["已终止"]}、待签署{CNT_STATUS["待签署"]}。
- 分桶：已到期{CNT_BUCKET["已到期"]}、0-30天{CNT_BUCKET["0-30天"]}、31-60天{CNT_BUCKET["31-60天"]}、61-90天{CNT_BUCKET["61-90天"]}、91-180天{CNT_BUCKET["91-180天"]}、180天以上{CNT_BUCKET["180天以上"]}、不适用{CNT_BUCKET["不适用"]}。
- 等级：重大{GRADE_CNT["重大风险"]}（{ "、".join(GRADE_IDS["重大风险"]) }）、高{GRADE_CNT["高风险"]}、中{GRADE_CNT["中风险"]}、低{GRADE_CNT["低风险"]}。
- 信号：19条=进行中{len(SIG_ACTIVE)}+已解除{len(SIG_RESOLVED)}；进行中类型 交付{SIG_TYPE_CNT_ACT["交付逾期预警"]}/品质{SIG_TYPE_CNT_ACT["品质投诉超标预警"]}/销量{SIG_TYPE_CNT_ACT["销量承诺未达预警"]}/商务{SIG_TYPE_CNT_ACT["商务条款异常预警"]}。
- 应收：31张余额{float(AR_TOT):,.2f}；逾期{len(OD_INVS)}张{float(OD_TOTAL):,.2f}（{len(OD_CONTRACTS)}家）、未到期{float(CUR_TOT):,.2f}；账龄 1-30天{float(AGING["1-30天"]):,.2f}/31-60天{float(AGING["31-60天"]):,.2f}/61-90天{float(AGING["61-90天"]):,.2f}/90天以上{float(AGING["90天以上"]):,.2f}。
- 争议：8笔=未决{len(DSP_OPEN)}（{float(DSP_OPEN_AMT):,.2f}，分值{DSP_PTS_OPEN}）+已结{len(DSP_CLOSED)}。
- 催收：12条覆盖{len(COL_CONTRACTS)}家；无承诺{COL_STATUS_CNT["无承诺"]}/承诺已过{COL_STATUS_CNT["承诺已过"]}/待兑现{COL_STATUS_CNT["待兑现"]}。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_合同异常跟踪任务书与评分规则.xlsx、附件02_合同主数据台账.xlsx、附件03_异常信号台账.xlsx、附件04_应收账款台账.xlsx、附件05_争议与催收台账.xlsx
- `deliverables/`（1）：合同异常专项跟踪报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 跟踪客户合同状态（合同异常专项跟踪） 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 跟踪客户合同状态（合同异常专项跟踪）

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 关键客户销售工作流 |
| 三级Skill | 跟踪客户合同状态 |
| 场景 | 合同异常专项跟踪：违约预警复核+争议处理跟踪+回款催收管理，异常子集16家 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：跟踪客户合同状态、合同到期分桶与状态判定、多维风险评分与等级划分、金额敞口与应收逾期测算、续约行动清单与自动续约管理。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 评分基准日：2026-12-15；对象：30份境外经销/框架/大促/首发合同。
- 异常子集：进行中信号、未决争议、逾期应收三线并集去重=16家；非异常14家全部低风险。
- 五维权重：交付20%/品质销量15%/回款30%/争议20%/续约15%；各维上限100。
- 等级规则：重大=总分≥70或(≥2维≥70且总分≥40)；高=总分≥50或任一维≥90；中=总分≥25或任一维≥70；低=其余。
- 争议阶段分值：诉讼中60/仲裁中40/调解中25/协商中15；已结计0。
- 升级SLA：重大3天/高7天/中14天/低30天；主责岗位按等级映射。
- 金额口径：Decimal+ROUND_HALF_UP两位；百分比0.000000%；全部勾稽差=0。

## 与同波题目的实质区隔

本题是「跟踪客户合同状态」P1组三的**异常专项跟踪**题，与同 s3 的 T6 例行到期跟踪题区隔：T6 覆盖全部合同的季度到期分桶、风险评分、敞口逾期与续约清单；本题对象是命中违约预警、争议、逾期应收三条异常线的16家子集，额外要求争议阶段分值（60/40/25/15）、催收承诺状态（无承诺/承诺已过/待兑现）与升级行动清单（岗位/SLA/截止日）。已解除信号与已结争议仅留痕不计分，例行到期巡检不在本题范围。

## 关键数字（stats.json实算）

- 异常子集：16家/30家，占比53.333333%；等级分布 重大{GRADE_CNT["重大风险"]}/高{GRADE_CNT["高风险"]}/中{GRADE_CNT["中风险"]}/低{GRADE_CNT["低风险"]}。
- 判例：重大={ "、".join(GRADE_IDS["重大风险"]) }（HT-011总分{ [c for c in ESC if c["id"]=="HT-011"][0]["total"]:.4f}、HT-001{ [c for c in ESC if c["id"]=="HT-001"][0]["total"]:.4f}）；HT-015/HT-019/HT-026总分<50但单维≥90判高风险。
- 信号：19条=进行中{len(SIG_ACTIVE)}+已解除{len(SIG_RESOLVED)}；类型（进行中）交付{SIG_TYPE_CNT_ACT["交付逾期预警"]}/品质{SIG_TYPE_CNT_ACT["品质投诉超标预警"]}/销量{SIG_TYPE_CNT_ACT["销量承诺未达预警"]}/商务{SIG_TYPE_CNT_ACT["商务条款异常预警"]}。
- 应收：31张余额{float(AR_TOT):,.2f}=逾期{float(OD_TOTAL):,.2f}+未到期{float(CUR_TOT):,.2f}；逾期10票7家；账龄370,000/550,000/130,000/260,000。
- 争议：未决{len(DSP_OPEN)}笔{float(DSP_OPEN_AMT):,.2f}分值{DSP_PTS_OPEN}；已结{len(DSP_CLOSED)}。
- 催收：12条，承诺状态 无承诺{COL_STATUS_CNT["无承诺"]}/已过{COL_STATUS_CNT["承诺已过"]}/待兑现{COL_STATUS_CNT["待兑现"]}。
- 队列：16家按等级优先、同级总分降序；SLA 3/7/14/30天。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_合同异常跟踪任务书与评分规则.xlsx、附件02_合同主数据台账.xlsx、附件03_异常信号台账.xlsx、附件04_应收账款台账.xlsx、附件05_争议与催收台账.xlsx
- deliverables/：合同异常专项跟踪报告.xlsx（{len(wb.sheetnames)}表）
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

stats=dict(stats_core)
stats.update({
 "tid":TID,"generated_date":TODAY,"as_of":AS_OF.isoformat(),
 "contract_summary":{c["id"]:dict(customer=c["name"],region=c["region"],ctype=c["ctype"],status=c["status"],bucket=c["bucket"],days_to_expiry=c["days"],amount_usd=float(c["amount"]),auto_renew=c["auto"],grade=c["grade"],total_score=round(c["total"],4),abnormal=1 if c["abnormal"] else 0,s1=round(c["s1"],4),s2=round(c["s2"],4),s3=round(c["s3"],4),s4=round(c["s4"],4),s5=round(c["s5"],4)) for c in ROWS},
 "signal_summary":{s[0]:dict(contract=s[1],type=s[2],date=s[3],status=s[4],severity=s[5]) for s in SIGNALS},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":[],
})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)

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
stats["brand_scan_hits"]=brand_hits
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)

print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"formula_semantics_max_error":formula_semantics_max_error,"stats":"tmp/stats.json","abnormal":stats["abnormal_total"],"grade_counts":stats["grade_counts_abnormal"],"ar_overdue_amount":stats["ar_overdue_amount"],"dispute_open_amount":stats["dispute_open_amount"]},ensure_ascii=False))
