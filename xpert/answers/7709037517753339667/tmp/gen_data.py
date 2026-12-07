#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037517753339667 加盟店开业审批核验（棉朵BloomBaby 加盟体系，6家待开加盟店×7项门槛）。"""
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

TID = "7709037517753339667"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
FREEZE = date(2026, 11, 30)          # 本批审批材料提交与门槛核验基准日
OPEN_MIN, OPEN_MAX = date(2026, 12, 15), date(2026, 12, 28)  # 计划开业窗口
LICENSE_MIN_DAYS = 90               # K1: 营业执照剩余天数下限
TRAIN_RATE_MIN = 0.95               # K3: 培训完成率下限
SCORE_MIN = 80                      # K3: 考核成绩下限（百分制）
BE_RATE_MAX = 0.85                  # K2: 月保本营业额/预估月营业额上限
RECOVER_MAX_MONTHS = 36             # K2: 投资回收期上限（月）
TIER_COMMITTEE = 1200000            # 投资总额>=该值 → 公司开业审批委员会
TIER_DIRECTOR = 800000              # 投资总额>=该值 → 大区总监（否则区域经理）
CRITERION_COUNT = 7
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"
def r2(x): return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))

# ---------- 加盟店主数据（附件02） ----------
# id, 加盟商主体, 所在区域, 商圈等级, 日均预估客流, 租赁面积㎡, 月租金,
# 计划开业日, 申请提交日, 执照剩余天数, 特许经营备案, 加盟合同状态, 信用评级,
# 投资总额, 保证金, 加盟费, 月保本营业额, 预估月营业额
STORE_ROWS = [
 ("F-01","华东恒悦母婴连锁有限公司","上海市浦东新区张江镇","S级",2850,120,"42000.00","2026-12-20","2026-11-12",620,"已备案","已生效","优秀","1560000.00","80000.00","100000.00","180000.00","260000.00"),
 ("F-02","苏州悦邻商贸有限公司","江苏省苏州市工业园区","A级",2100,95,"32000.00","2026-12-15","2026-11-10",540,"已备案","已生效","良好","920000.00","60000.00","100000.00","150000.00","210000.00"),
 ("F-03","杭州暖阳婴童用品有限公司","浙江省杭州市西湖区","A级",1980,88,"28000.00","2026-12-18","2026-11-14",480,"已备案","已生效","良好","680000.00","50000.00","100000.00","132000.00","185000.00"),
 ("F-04","南京初夏商贸有限公司","江苏省南京市鼓楼区","B级",1560,78,"22000.00","2026-12-22","2026-11-16",510,"已备案","已生效","良好","1350000.00","70000.00","100000.00","165000.00","245000.00"),
 ("F-05","合肥麦田母婴用品商行","安徽省合肥市蜀山区","B级",1420,72,"20000.00","2026-12-25","2026-11-18",460,"已备案","已生效","良好","1150000.00","60000.00","100000.00","168000.00","195000.00"),
 ("F-06","芜湖山水母婴商贸有限公司","安徽省芜湖市镜湖区","B级",1180,65,"16000.00","2026-12-28","2026-11-20",320,"未备案","待签署","限制","1100000.00","60000.00","100000.00","150000.00","205000.00"),
]

# ---------- 投资构成明细（附件03）：7项分项，合计必须=投资总额 ----------
INV_COMPONENTS = ["加盟费","保证金","装修与装饰","收银设备与IT","首批商品铺货","营销开业费用","运营储备金"]
INV_ROWS = {
 "F-01":["100000.00","80000.00","480000.00","120000.00","380000.00","120000.00","280000.00"],
 "F-02":["100000.00","60000.00","260000.00","80000.00","240000.00","70000.00","110000.00"],
 "F-03":["100000.00","50000.00","190000.00","60000.00","170000.00","50000.00","60000.00"],
 "F-04":["100000.00","70000.00","410000.00","110000.00","330000.00","100000.00","230000.00"],
 "F-05":["100000.00","60000.00","350000.00","95000.00","290000.00","85000.00","170000.00"],
 "F-06":["100000.00","60000.00","330000.00","90000.00","280000.00","80000.00","160000.00"],
}

# ---------- 培训考核记录（附件03）：计划课时, 完成课时, 考核成绩, 考核日期, 考核方式 ----------
TRAIN_ROWS = {
 "F-01":(48,48,91,"2026-11-05","门店理论+实操考核"),
 "F-02":(48,48,86,"2026-11-03","门店理论+实操考核"),
 "F-03":(48,48,82,"2026-11-06","门店理论+实操考核"),
 "F-04":(48,48,88,"2026-11-08","门店理论+实操考核"),
 "F-05":(48,42,76,"2026-11-09","门店理论+实操考核"),
 "F-06":(48,48,85,"2026-11-11","门店理论+实操考核"),
}

# ---------- 统一形象核对（附件04）：6个核对项，F-05两项不达标 ----------
IMAGE_ITEMS = ["VI门头招牌规范","主色调装修标准","收银台标准陈列","开业陈列道具到位","员工工服工牌统一","门店灯箱标识合规"]
IMAGE_FAIL = {"F-05":{"收银台标准陈列","员工工服工牌统一"}}

# ---------- 开业物料清单（附件04）：7类，(应备,已备,核验状态) ----------
MAT_CATS = [
 ("装修装饰物料","套","门头招牌/灯箱/背景墙/地贴/吊旗/开业布置"),
 ("收银与支付设备","台","POS机/扫码收款牌/钱箱/小票打印机"),
 ("开业仪式物料","份","气球/花篮/剪彩道具/媒体邀请函/启动礼"),
 ("首批商品","件","奶粉/纸尿裤/喂养用品/洗护/辅食首批铺货"),
 ("宣传推广物料","份","DM单/海报/会员招募卡/社群物料"),
 ("员工工服工牌","套","店长服/店员服/工牌/胸牌"),
 ("办公后勤物料","件","购物袋/价签/收银纸/清洁用品/办公耗材"),
]
MAT_ROWS = {
 "F-01":[(24,24,"通过"),(8,8,"通过"),(15,15,"通过"),(1200,1200,"通过"),(800,800,"通过"),(10,10,"通过"),(30,30,"通过")],
 "F-02":[(20,20,"通过"),(6,6,"通过"),(12,12,"通过"),(980,1000,"通过"),(650,650,"通过"),(8,8,"通过"),(26,26,"通过")],
 "F-03":[(18,18,"通过"),(6,6,"通过"),(10,10,"通过"),(760,760,"通过"),(560,560,"通过"),(7,7,"通过"),(24,24,"通过")],
 "F-04":[(16,16,"通过"),(5,5,"通过"),(10,10,"通过"),(1100,1100,"通过"),(600,600,"通过"),(7,7,"通过"),(24,24,"通过")],
 "F-05":[(15,13,"缺货"),(5,5,"通过"),(8,8,"通过"),(900,720,"缺货"),(520,520,"待核"),(6,6,"通过"),(22,22,"通过")],
 "F-06":[(14,14,"通过"),(5,5,"通过"),(8,8,"通过"),(860,860,"通过"),(500,500,"通过"),(6,6,"通过"),(22,22,"通过")],
}
MAT_ROW_NOTES = {("F-05",0):"供应商未按时到货，缺口2套",("F-05",3):"首批商品缺口180件，待补货",("F-05",4):"实物已到仓未验收"}

# ---------- 督导签字链（附件04）：5个签署角色，F-05法务合规专员未签 ----------
SIGN_ROLES = ["区域督导","加盟管理专员","门店筹备经理","财务复核专员","法务合规专员"]
SIGN_ROWS = {
 "F-01":[("沈立群","2026-11-20","同意"),("许文静","2026-11-18","同意"),("郑好","2026-11-19","同意"),("费晓芸","2026-11-21","同意"),("闻晓","2026-11-23","同意")],
 "F-02":[("顾明远","2026-11-17","同意"),("唐果","2026-11-15","同意"),("田野","2026-11-16","同意"),("管清","2026-11-18","同意"),("章明","2026-11-20","同意")],
 "F-03":[("陆则铭","2026-11-22","同意"),("米小满","2026-11-19","同意"),("池雨桐","2026-11-20","同意"),("纪宁","2026-11-24","同意"),("律正","2026-11-25","同意")],
 "F-04":[("方晴","2026-11-24","同意"),("祁连","2026-11-21","同意"),("乔安","2026-11-22","同意"),("谈静","2026-11-25","同意"),("明诚","2026-11-26","同意")],
 "F-05":[("韩笑笑","2026-11-26","同意"),("白露","2026-11-24","同意"),("安以柠","2026-11-25","同意"),("费雯","2026-11-27","同意"),("守拙","2026-11-28","未签")],
 "F-06":[("罗建平","2026-11-27","同意"),("辛岩","2026-11-25","同意"),("路遥","2026-11-26","同意"),("纪川","2026-11-28","同意"),("正德","2026-11-29","同意")],
}
SIGN_NOTES = {("F-05","法务合规专员"):"形象与物料未达标，待整改后补签"}

# ---------- 审批材料清单（附件05）：8项，F-05两项缺失 ----------
DOC_ITEMS = ["开业审批申请表","加盟合同正本","特许经营备案回执","投资预算与回收测算表","装修验收报告","开业物料验收单","督导签字链确认函","培训考核合格证明"]
# 每店8项：(状态, 日期或None, 经办人, 备注)
DOC_ROWS = {
 "F-01":[("已提交","2026-11-16","许文静",""),("已提交","2026-11-15","许文静",""),("已提交","2026-11-17","许文静",""),("已提交","2026-11-19","费晓芸",""),("已提交","2026-11-24","郑好",""),("已提交","2026-11-26","郑好",""),("已提交","2026-11-27","许文静",""),("已提交","2026-11-18","米小满","")],
 "F-02":[("已提交","2026-11-14","唐果",""),("已提交","2026-11-12","唐果",""),("已提交","2026-11-15","唐果",""),("已提交","2026-11-17","管清",""),("已提交","2026-11-22","田野",""),("已提交","2026-11-24","田野",""),("已提交","2026-11-25","唐果",""),("已提交","2026-11-16","米小满","")],
 "F-03":[("已提交","2026-11-18","米小满",""),("已提交","2026-11-16","米小满",""),("已提交","2026-11-19","米小满",""),("已提交","2026-11-21","纪宁",""),("已提交","2026-11-25","池雨桐",""),("已提交","2026-11-27","池雨桐",""),("已提交","2026-11-28","米小满",""),("已提交","2026-11-20","白露","")],
 "F-04":[("已提交","2026-11-20","祁连",""),("已提交","2026-11-18","祁连",""),("已提交","2026-11-21","祁连",""),("已提交","2026-11-23","谈静",""),("已提交","2026-11-26","乔安",""),("已提交","2026-11-28","乔安",""),("已提交","2026-11-29","祁连",""),("已提交","2026-11-22","白露","")],
 "F-05":[("缺失",None,"安以柠","待门槛整改后补交"),("已提交","2026-11-20","安以柠",""),("已提交","2026-11-21","安以柠",""),("已提交","2026-11-23","费雯",""),("已提交","2026-11-27","安以柠",""),("已提交","2026-11-28","安以柠",""),("缺失",None,"安以柠","法务未签，确认函待补签后出具"),("已提交","2026-11-24","白露","")],
 "F-06":[("已提交","2026-11-24","辛岩",""),("已提交","2026-11-22","辛岩",""),("已提交","2026-11-25","辛岩","备案受理中，回执已提交"),("已提交","2026-11-26","纪川",""),("已提交","2026-11-28","路遥",""),("已提交","2026-11-29","路遥",""),("已提交","2026-11-29","辛岩",""),("已提交","2026-11-27","白露","")],
}
DOC_NOTES = {("F-06","特许经营备案回执"):"备案办理中，已提交受理回执"}

# ---------- 门槛定义与结果元数据 ----------
K_NAMES = ["K1加盟商资质合规","K2投资回收测算达标","K3培训考核达标","K4统一形象标准达标","K5开业物料齐套","K6督导签字链完整","K7审批材料齐套"]
K_EVIDENCE = ["附件02资质字段","附件03投资与测算","附件03培训考核","附件04形象核对","附件04物料清单","附件04督导签字","附件05审批材料"]
RESULT_ORDER = ["公司开业审批委员会审批","大区总监审批","区域经理审批","暂缓提交补件","退回重做"]
RESULT_META = {
 "公司开业审批委员会审批":dict(owner="加盟管理专员",sla=5,path="加盟管理专员初审→大区运营经理复核→开业审批委员会终审",action="汇总门槛证据与投资测算，提交开业审批委员会终审；同步归档签字链与物料验收底稿",prio=3,kind="审批层级"),
 "大区总监审批":dict(owner="区域运营经理",sla=4,path="加盟管理专员初审→大区总监审批",action="提交大区总监审批；附投资回收测算与门槛核验底稿",prio=4,kind="审批层级"),
 "区域经理审批":dict(owner="门店筹备经理",sla=3,path="区域运营经理初审→区域经理审批",action="提交区域经理审批；区域运营经理复核签字链与物料清单",prio=5,kind="审批层级"),
 "暂缓提交补件":dict(owner="门店筹备经理",sla=10,path="门槛整改→重新提交门槛核验",action="按未通过门槛编制补件清单；整改完成后重新提交门槛核验",prio=2,kind="补件"),
 "退回重做":dict(owner="加盟管理专员",sla=15,path="加盟商重做资质→重新提交",action="退回加盟商重新办理资质材料；备案与合同生效后重新提交",prio=1,kind="退回"),
}

# ---------- 逐店核验计算 ----------
def build_stores():
    stores = {}
    for row in STORE_ROWS:
        (sid,franchisee,region,ring,traffic,area,rent,open_day,submit_day,
         license_days,filing,contract,credit,invest,deposit,franchise_fee,
         breakeven,forecast) = row
        s = dict(id=sid,franchisee=franchisee,region=region,ring=ring,
                 traffic=traffic,area_sqm=area,rent=money(rent),
                 open_day=dt(open_day),submit_day=dt(submit_day),
                 license_days=license_days,filing=filing,contract=contract,credit=credit,
                 invest=money(invest),deposit=money(deposit),franchise_fee=money(franchise_fee),
                 breakeven=money(breakeven),forecast=money(forecast))
        # K1 加盟商资质：4个子项
        s["license_sub"] = [
            ("营业执照剩余天数",license_days,f">={LICENSE_MIN_DAYS}天",license_days>=LICENSE_MIN_DAYS),
            ("特许经营备案状态",filing,"须为已备案",filing=="已备案"),
            ("加盟合同状态",contract,"须为已生效",contract=="已生效"),
            ("信用评级",credit,"须为优秀或良好",credit in ("优秀","良好")),
        ]
        s["license_pass_count"] = sum(1 for _n,_v,_r,ok in s["license_sub"] if ok)
        # K2 投资回收测算
        s["be_rate"] = float(s["breakeven"])/float(s["forecast"])
        s["net_monthly"] = money(s["forecast"]-s["breakeven"])
        s["recover_months"] = r2(float(s["invest"])/max(float(s["net_monthly"]),1.0))
        s["k2_pass"] = s["be_rate"] <= BE_RATE_MAX and s["recover_months"] <= RECOVER_MAX_MONTHS
        # K3 培训考核
        plan,done,score,exam_day,exam_mode = TRAIN_ROWS[sid]
        s.update(train_plan=plan,train_done=done,train_rate=float(done)/float(plan),
                 score=score,exam_day=dt(exam_day),exam_mode=exam_mode)
        s["k3_pass"] = s["train_rate"] >= TRAIN_RATE_MIN and score >= SCORE_MIN
        # K4 统一形象：6项全达标
        fails = IMAGE_FAIL.get(sid,set())
        s["image_rows"] = [(item,"不达标" if item in fails else "达标") for item in IMAGE_ITEMS]
        s["image_fail_count"] = len(fails)
        s["k4_pass"] = s["image_fail_count"] == 0
        # K5 开业物料：7类已备>=应备且核验通过
        s["mat_rows"] = MAT_ROWS[sid]
        s["mat_fail_count"] = sum(1 for req,got,st in s["mat_rows"] if not (got>=req and st=="通过"))
        s["mat_gap_total"] = sum(max(req-got,0) for req,got,st in s["mat_rows"])
        s["k5_pass"] = s["mat_fail_count"] == 0
        # K6 督导签字链：5方均同意且签署日期<=基准日
        s["sign_rows"] = SIGN_ROWS[sid]
        s["sign_fail_count"] = sum(1 for _p,_d,st in s["sign_rows"] if not (st=="同意" and dt(_d)<=FREEZE))
        s["k6_pass"] = s["sign_fail_count"] == 0
        # K7 审批材料：8项全部已提交
        s["doc_rows"] = DOC_ROWS[sid]
        s["doc_fail_count"] = sum(1 for st,_d,_h,_n in s["doc_rows"] if st!="已提交")
        s["k7_pass"] = s["doc_fail_count"] == 0
        # 门槛判定（键名与K_NAMES一致）
        s["criteria"] = {
            "K1加盟商资质合规": s["license_pass_count"]==4,
            "K2投资回收测算达标": s["k2_pass"],
            "K3培训考核达标": s["k3_pass"],
            "K4统一形象标准达标": s["k4_pass"],
            "K5开业物料齐套": s["k5_pass"],
            "K6督导签字链完整": s["k6_pass"],
            "K7审批材料齐套": s["k7_pass"],
        }
        s["criteria_pass_count"] = sum(1 for ok in s["criteria"].values() if ok)
        s["failed_criteria"] = [k for k,ok in s["criteria"].items() if not ok]
        # 最终结论：资质硬伤退回→门槛未齐暂缓→投资分层审批
        if not s["criteria"]["K1加盟商资质合规"]:
            result = "退回重做"
        elif s["criteria_pass_count"] < CRITERION_COUNT:
            result = "暂缓提交补件"
        elif float(s["invest"]) >= TIER_COMMITTEE:
            result = "公司开业审批委员会审批"
        elif float(s["invest"]) >= TIER_DIRECTOR:
            result = "大区总监审批"
        else:
            result = "区域经理审批"
        s["result"] = result
        meta = RESULT_META[result]
        s["owner"], s["sla_days"], s["due_date"] = meta["owner"], meta["sla"], FREEZE+timedelta(days=meta["sla"])
        s["approval_path"], s["action"], s["priority"], s["result_kind"] = meta["path"], meta["action"], meta["prio"], meta["kind"]
        s["tier"] = "不进入审批层级" if result in ("退回重做","暂缓提交补件") else ("开业审批委员会" if float(s["invest"])>=TIER_COMMITTEE else ("大区总监" if float(s["invest"])>=TIER_DIRECTOR else "区域经理"))
        stores[sid] = s
    return stores

STORES = build_stores()
MVALUES = [STORES[r[0]] for r in STORE_ROWS]
assert len(MVALUES) == 6
assert all(sum(money(v) for v in INV_ROWS[m["id"]]) == m["invest"] for m in MVALUES)

CNT = Counter(m["result"] for m in MVALUES)
CRIT_PASS = {k:sum(1 for m in MVALUES if m["criteria"][k]) for k in K_NAMES}
CRIT_FAIL = {k:len(MVALUES)-CRIT_PASS[k] for k in K_NAMES}
TOTAL_CRIT = len(MVALUES)*CRITERION_COUNT
TOTAL_PASS = sum(m["criteria_pass_count"] for m in MVALUES)
TOTAL_FAIL = TOTAL_CRIT-TOTAL_PASS
assert {s:CNT[s] for s in RESULT_ORDER} == {"公司开业审批委员会审批":2,"大区总监审批":1,"区域经理审批":1,"暂缓提交补件":1,"退回重做":1}
assert CRIT_PASS == {k:5 for k in K_NAMES} and TOTAL_PASS == 35 and TOTAL_FAIL == 7
assert TOTAL_CRIT == 42

# ---------- 汇总指标 ----------
INV_COMP_TOTAL = {c:sum(money(INV_ROWS[m["id"]][i]) for m in MVALUES) for i,c in enumerate(INV_COMPONENTS)}
INV_GRAND = sum(INV_COMP_TOTAL.values())
INV_TOTAL = sum((m["invest"] for m in MVALUES), Decimal("0.00"))
assert INV_GRAND == INV_TOTAL == money("6760000.00")
DEPOSIT_TOTAL = sum((m["deposit"] for m in MVALUES), Decimal("0.00"))
FEE_TOTAL = sum((m["franchise_fee"] for m in MVALUES), Decimal("0.00"))
BE_TOTAL = sum((m["breakeven"] for m in MVALUES), Decimal("0.00"))
FORECAST_TOTAL = sum((m["forecast"] for m in MVALUES), Decimal("0.00"))
TRAFFIC_TOTAL = sum(m["traffic"] for m in MVALUES)
RENT_TOTAL = sum((m["rent"] for m in MVALUES), Decimal("0.00"))
AREA_TOTAL = sum(m["area_sqm"] for m in MVALUES)
IMAGE_ROWS_TOTAL = len(MVALUES)*len(IMAGE_ITEMS)
IMAGE_FAIL_TOTAL = sum(m["image_fail_count"] for m in MVALUES)
MAT_ROWS_TOTAL = len(MVALUES)*len(MAT_CATS)
MAT_GAP_TOTAL = sum(m["mat_gap_total"] for m in MVALUES)
SIGN_ROWS_TOTAL = len(MVALUES)*len(SIGN_ROLES)
DOC_ROWS_TOTAL = len(MVALUES)*len(DOC_ITEMS)
DOC_MISSING_TOTAL = sum(m["doc_fail_count"] for m in MVALUES)
LICENSE_SUB_TOTAL = len(MVALUES)*4
LICENSE_SUB_PASS = sum(m["license_pass_count"] for m in MVALUES)
TRAIN_DONE_TOTAL = sum(m["train_done"] for m in MVALUES)
TRAIN_PLAN_TOTAL = sum(m["train_plan"] for m in MVALUES)
assert (IMAGE_ROWS_TOTAL,IMAGE_FAIL_TOTAL,MAT_ROWS_TOTAL,MAT_GAP_TOTAL,SIGN_ROWS_TOTAL,DOC_ROWS_TOTAL,DOC_MISSING_TOTAL) == (36,2,42,182,30,48,2)
assert (LICENSE_SUB_TOTAL,LICENSE_SUB_PASS) == (24,21)
assert (TRAIN_PLAN_TOTAL,TRAIN_DONE_TOTAL) == (288,282)
assert MAT_GAP_TOTAL == 182  # F-05: 装修2+首批商品180
BE_RATES = [m["be_rate"] for m in MVALUES]
RECOVER_LIST = [m["recover_months"] for m in MVALUES]
assert all(m["be_rate"] <= BE_RATE_MAX for m in MVALUES if m["id"] != "F-05")
assert STORES["F-05"]["be_rate"] > BE_RATE_MAX and STORES["F-05"]["recover_months"] > RECOVER_MAX_MONTHS
assert max(RECOVER_LIST) == 42.59 and min(RECOVER_LIST) == 12.83
INV_IDS = {s:"、".join(m["id"] for m in MVALUES if m["result"]==s) for s in RESULT_ORDER}
FAIL_IDS = {k:"、".join(m["id"] for m in MVALUES if not m["criteria"][k]) for k in K_NAMES}
assert INV_IDS["退回重做"]=="F-06" and INV_IDS["暂缓提交补件"]=="F-05"
assert all(FAIL_IDS[k]=="F-05" for k in K_NAMES[1:]) and FAIL_IDS[K_NAMES[0]]=="F-06"
RESULT_PCTS=[CNT[s]/len(MVALUES) for s in RESULT_ORDER]
_pct_mean=sum(RESULT_PCTS)/len(RESULT_PCTS)
RESULT_STDEV=(sum((x-_pct_mean)**2 for x in RESULT_PCTS)/(len(RESULT_PCTS)-1))**0.5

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
sheet_table(wb,"开业审批任务书",f"{ENTITY} · 加盟店开业审批任务书",["项目","内容"],[
 ["核验主体",f"{COMPANY}（品牌：{ENTITY}母婴快消加盟体系）"],["批次","2026年第四季度加盟店开业审批批次"],["批次基准日","2026-11-30"],
 ["计划开业窗口","2026-12-15至2026-12-28"],["对象","6家待开加盟店；每店执行7项门槛核验（42项判定）"],["输出","加盟店开业审批核验报告.xlsx"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
sheet_table(wb,"门槛规则",f"{ENTITY} · 开业审批7项门槛",["门槛","名称","执行口径","阈值/判据"],[
 ["K1","加盟商资质合规","营业执照剩余天数、特许经营备案、加盟合同、信用评级四项子项","执照剩余≥90天；备案=已备案；合同=已生效；信用=优秀或良好；四项全过"],
 ["K2","投资回收测算达标","月保本营业额/预估月营业额与投资回收期双指标","保本率≤85%；回收期=投资总额/MAX(月度净贡献,1)≤36月"],
 ["K3","培训考核达标","培训完成率与门店考核成绩双指标","完成率≥95%；考核成绩≥80分"],
 ["K4","统一形象标准达标","VI门头/主色调/收银台陈列/开业道具/工服工牌/灯箱标识6项核对","6项全部达标"],
 ["K5","开业物料齐套","装修装饰/收银设备/开业仪式/首批商品/宣传物料/工服工牌/办公后勤7类","已备≥应备且核验状态全部通过"],
 ["K6","督导签字链完整","区域督导/加盟管理专员/门店筹备经理/财务复核/法务合规5方","均签署同意且签署日期≤基准日2026-11-30"],
 ["K7","审批材料齐套","开业审批申请表/加盟合同/备案回执/投资测算表/装修验收/物料验收/签字确认函/培训证明8项","全部已提交"],["判定","结论分支","K1不合格退回重做；K1通过但K2~K7任一未过暂缓补件；7项全过按投资分层","投资≥120万委员会/80~120万大区总监/<80万区域经理"]],[10,20,72,72])
sheet_table(wb,"审批层级规则",f"{ENTITY} · 开业审批层级与SLA",["结论","适用前提","审批链","SLA天数","主责岗位","优先级"],[
 ["公司开业审批委员会审批","7项门槛全过且投资总额≥120万元","加盟管理专员初审→大区运营经理复核→开业审批委员会终审",5,"加盟管理专员",3],
 ["大区总监审批","7项门槛全过且80万≤投资总额<120万元","加盟管理专员初审→大区总监审批",4,"区域运营经理",4],
 ["区域经理审批","7项门槛全过且投资总额<80万元","区域运营经理初审→区域经理审批",3,"门店筹备经理",5],
 ["暂缓提交补件","K1通过但K2~K7任一未通过","门槛整改→重新提交门槛核验",10,"门店筹备经理",2],
 ["退回重做","K1加盟商资质不合格（不进入审批层级）","加盟商重做资质→重新提交",15,"加盟管理专员",1]],[22,52,44,10,16,10],None,
 ["SLA自批次基准日2026-11-30起算；审批完成须早于计划开业日；资质硬伤一票退回，不因其他门槛达标而放行。"])
wb.save(os.path.join(ATT,"附件01_开业审批规则与门槛清单.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"加盟店主数据",f"{ENTITY} · 6家加盟店主数据与资质台账",["加盟店ID","加盟商主体","所在区域","商圈等级","日均预估客流","租赁面积㎡","月租金","计划开业日","申请提交日","执照剩余天数","特许经营备案","加盟合同状态","信用评级","投资总额","保证金","加盟费","月保本营业额","预估月营业额"],
 [[r[0],r[1],r[2],r[3],r[4],r[5],float(r[6]),dt(r[7]),dt(r[8]),r[9],r[10],r[11],r[12],float(r[13]),float(r[14]),float(r[15]),float(r[16]),float(r[17])] for r in STORE_ROWS],
 [10,26,20,8,12,10,12,12,12,12,12,12,10,14,12,12,14,14],{5:INT,6:INT,7:NUM2,8:"yyyy-mm-dd",9:"yyyy-mm-dd",10:INT,14:NUM2,15:NUM2,16:NUM2,17:NUM2,18:NUM2},
 ["月租金/投资/保证金/加盟费/保本/预估月营收单位均为人民币元；执照剩余天数按基准日2026-11-30测算。"])
sheet_table(wb,"资质口径",f"{ENTITY} · 资质字段口径",["字段","说明"],[
 ["特许经营备案","品牌方在商务部商业特许经营信息管理系统的备案状态；未备案或备案中均不满足K1"],
 ["加盟合同状态","已生效/待签署/已终止；K1要求已生效"],
 ["信用评级","优秀/良好/一般/限制；K1要求优秀或良好"],
 ["执照剩余天数","营业执照有效期距基准日天数；K1要求≥90天"],
 ["投资总额","加盟店全部开办投入合计，与附件03投资构成7项勾稽"],
 ["月保本营业额","覆盖租金、人工、水电、损耗与加盟管理费后的盈亏平衡月营业额"],
 ["预估月营业额","按商圈等级、日均预估客流与类目转化测算的月营业额"]],[18,100])
wb.save(os.path.join(ATT,"附件02_加盟店主数据与资质台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"投资构成明细",f"{ENTITY} · 6家加盟店投资构成明细（单位：元）",["加盟店ID"]+INV_COMPONENTS+["投资总额"],
 [[m["id"]]+[float(v) for v in INV_ROWS[m["id"]]]+[float(m["invest"])] for m in MVALUES],
 [10]+[14]*7+[14],{j:NUM2 for j in range(2,10)},
 ["投资总额=7项分项合计，勾稽差必须为0.00；分项含加盟费与保证金，不重复计算。"])
sheet_table(wb,"培训考核记录",f"{ENTITY} · 培训考核记录",["加盟店ID","培训计划课时","已完成课时","考核成绩","考核日期","考核方式"],
 [[m["id"],m["train_plan"],m["train_done"],m["score"],m["exam_day"],m["exam_mode"]] for m in MVALUES],
 [10,14,14,12,12,24],{2:INT,3:INT,4:INT,5:"yyyy-mm-dd"},
 ["完成率=已完成课时/计划课时；K3要求完成率≥95%且考核成绩≥80分。"])
wb.save(os.path.join(ATT,"附件03_投资预算与培训考核台账.xlsx"))

IMAGE_ROW_NOTES = {("F-05","收银台标准陈列"):"收银台缺开业价签与会员招募台卡",("F-05","员工工服工牌统一"):"2名店员工服尺码不符、工牌未佩戴"}
wb=openpyxl.Workbook(); wb.remove(wb.active)
img_rows=[]
for m in MVALUES:
    fails=IMAGE_FAIL.get(m["id"],set())
    for i,item in enumerate(IMAGE_ITEMS):
        img_rows.append([m["id"],item,"现场核验" if i%2==0 else "照片核验","不达标" if item in fails else "达标",m["submit_day"]+timedelta(days=3+i),IMAGE_ROW_NOTES.get((m["id"],item),"")])
sheet_table(wb,"形象核对记录",f"{ENTITY} · 统一形象核对记录（6店×6项）",["加盟店ID","核对项","核对方式","核对结论","核对日期","备注"],img_rows,
 [10,18,12,12,12,44],{4:"yyyy-mm-dd"},
 ["6项核对全部达标方可通过K4；核对日期均不晚于批次基准日2026-11-30。"])
mat_rows=[]
for m in MVALUES:
    for i,(cat,unit,detail) in enumerate(MAT_CATS):
        req,got,st = m["mat_rows"][i]
        mat_rows.append([m["id"],cat,detail,unit,req,got,st,m["submit_day"]+timedelta(days=2+i),MAT_ROW_NOTES.get((m["id"],i),"")])
sheet_table(wb,"开业物料清单",f"{ENTITY} · 开业物料清单（6店×7类）",["加盟店ID","物料类别","物料明细","计量单位","应备数量","已备数量","核验状态","核验日期","备注"],mat_rows,
 [10,16,44,8,10,10,10,12,36],{4:INT,5:INT,7:"yyyy-mm-dd"},
 ["K5要求7类物料已备≥应备且核验状态全部为通过；缺口数量=应备-已备（下限0）。"])
sign_rows=[]
for m in MVALUES:
    for i,role in enumerate(SIGN_ROLES):
        person,sday,concl = m["sign_rows"][i]
        sign_rows.append([m["id"],role,person,dt(sday),concl,SIGN_NOTES.get((m["id"],role),"")])
sheet_table(wb,"督导签字链",f"{ENTITY} · 区域督导签字链（6店×5方）",["加盟店ID","签署角色","签署人","签署日期","签署结论","备注"],sign_rows,
 [10,16,12,12,12,40],{3:"yyyy-mm-dd"},
 ["K6要求5方签署结论均为同意且签署日期≤基准日2026-11-30；未签或退回均未通过。"])
wb.save(os.path.join(ATT,"附件04_形象物料与督导签字台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
doc_rows=[]
for m in MVALUES:
    for i,doc in enumerate(DOC_ITEMS):
        st,sday,handler,note = m["doc_rows"][i]
        doc_rows.append([m["id"],doc,st,dt(sday) if sday else None,handler,note or DOC_NOTES.get((m["id"],doc),"")])
sheet_table(wb,"审批材料清单",f"{ENTITY} · 开业审批材料清单（6店×8项）",["加盟店ID","材料名称","提交状态","提交日期","经办人","备注"],doc_rows,
 [10,24,10,12,12,44],{3:"yyyy-mm-dd"},
 ["K7要求8项材料提交状态全部为已提交；齐套性仅核验提交状态，不替代K1资质实质审核。"])
sheet_table(wb,"审批层级判定矩阵",f"{ENTITY} · 开业审批层级判定矩阵",["层级","适用前提","审批链","SLA天数","主责岗位","优先级"],[
 ["公司开业审批委员会审批","7项门槛全过且投资总额≥120万元","加盟管理专员初审→大区运营经理复核→开业审批委员会终审",5,"加盟管理专员",3],
 ["大区总监审批","7项门槛全过且80万≤投资总额<120万元","加盟管理专员初审→大区总监审批",4,"区域运营经理",4],
 ["区域经理审批","7项门槛全过且投资总额<80万元","区域运营经理初审→区域经理审批",3,"门店筹备经理",5],
 ["暂缓提交补件","K1通过但K2~K7任一未通过","门槛整改→重新提交门槛核验",10,"门店筹备经理",2],
 ["退回重做","K1加盟商资质不合格（不进入审批层级）","加盟商重做资质→重新提交",15,"加盟管理专员",1]],[24,52,44,10,16,10],None,
 ["优先级数字越小越先处理；SLA自批次基准日2026-11-30起算，审批完成须早于计划开业日。"])
sheet_table(wb,"统计口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["门槛判定","6店×7门槛=42项","通过数+未通过数=42，分项合计=42"],["结论分布","委员会/总监/区域经理/暂缓/退回互斥","五类合计6"],
 ["资质子项","6店×4子项=24项","子项合计与K1判定一致"],["形象核对","6店×6项=36项","不达标项计入K4"],["物料清单","6店×7类=42类","缺口与核验状态计入K5"],
 ["签字链","6店×5方=30方","签署结论与日期计入K6"],["审批材料","6店×8项=48项","提交状态计入K7"],
 ["投资勾稽","7项分项合计=投资总额","逐店差异=0.00，合计差异=0.00"],["百分比","数量/6或通过数/6","0.000000%格式"],["金额","人民币元","Decimal+ROUND_HALF_UP保留2位"]],[22,52,56])
wb.save(os.path.join(ATT,"附件05_审批材料与层级判定矩阵.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="开业审批结论总览"
ws.cell(1,1,f"{ENTITY} · 加盟店开业审批核验报告").font=TF; ws.merge_cells("A1:H1")
for row,label,val,fmt in [
 (3,"批次基准日",FREEZE,"yyyy-mm-dd"),(4,"资质执照最低剩余天数",LICENSE_MIN_DAYS,INT),
 (5,"培训完成率下限",TRAIN_RATE_MIN,PCT6),(6,"考核成绩下限（分）",SCORE_MIN,INT),
 (7,"保本率上限",BE_RATE_MAX,PCT6),(8,"投资回收期上限（月）",RECOVER_MAX_MONTHS,INT),
 (9,"委员会审批投资阈值（元）",TIER_COMMITTEE,NUM2),(10,"大区总监审批投资下限（元）",TIER_DIRECTOR,NUM2),
 (11,"门槛总数",CRITERION_COUNT,INT),(12,"加盟店数",("=COUNTA('门槛逐项核验'!A4:A9)",6),INT)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
put(ws,14,1,"最终结论分布",bold=True); ws.merge_cells("A14:F14")
for j,h in enumerate(["结论","数量","占比","主责岗位","SLA天数","审批路径"],1): put(ws,15,j,h,bold=True,fill=HDR)
for i,s in enumerate(RESULT_ORDER):
    row=16+i; meta=RESULT_META[s]
    put(ws,row,1,s); put(ws,row,2,(f"=COUNTIF('门槛逐项核验'!$P$4:$P$9,A{row})",CNT[s]),fmt=INT)
    put(ws,row,3,(f"=B{row}/$B$12",CNT[s]/len(MVALUES)),fmt=PCT6)
    put(ws,row,4,meta["owner"]); put(ws,row,5,meta["sla"],fmt=INT); put(ws,row,6,meta["path"])
put(ws,21,1,"合计",bold=True); put(ws,21,2,("=SUM(B16:B20)",6),fmt=INT,bold=True); put(ws,21,3,("=SUM(C16:C20)",1.0),fmt=PCT6,bold=True)
put(ws,23,1,"门槛通过统计",bold=True); ws.merge_cells("A23:F23")
for j,h in enumerate(["门槛","名称","通过数","未通过数","通过率","未通过加盟店"],1): put(ws,24,j,h,bold=True,fill=HDR)
KCOL={"K1":"H","K2":"I","K3":"J","K4":"K","K5":"L","K6":"M","K7":"N"}
KSHORT={"K1":"加盟商资质","K2":"投资回收测算","K3":"培训考核","K4":"统一形象","K5":"开业物料","K6":"督导签字链","K7":"审批材料"}
for i,k in enumerate(K_NAMES):
    row=25+i; code=k[:2]; col=KCOL[code]
    put(ws,row,1,code); put(ws,row,2,KSHORT[code])
    put(ws,row,3,(f'=COUNTIF(\'门槛逐项核验\'!${col}$4:${col}$9,"通过")',CRIT_PASS[k]),fmt=INT)
    put(ws,row,4,(f'=COUNTIF(\'门槛逐项核验\'!${col}$4:${col}$9,"未通过")',CRIT_FAIL[k]),fmt=INT)
    put(ws,row,5,(f"=C{row}/$B$12",CRIT_PASS[k]/len(MVALUES)),fmt=PCT6)
    put(ws,row,6,FAIL_IDS[k])
put(ws,32,1,"合计",bold=True)
put(ws,32,3,("=SUM(C25:C31)",TOTAL_PASS),fmt=INT,bold=True); put(ws,32,4,("=SUM(D25:D31)",TOTAL_FAIL),fmt=INT,bold=True)
put(ws,32,5,("=C32/($B$12*$B$11)",TOTAL_PASS/TOTAL_CRIT),fmt=PCT6,bold=True)
put(ws,34,1,"关键指标合计",bold=True); ws.merge_cells("A34:C34")
for j,h in enumerate(["指标","合计","口径"],1): put(ws,35,j,h,bold=True,fill=HDR)
metrics=[
 ("投资总额合计（元）",("=SUM('投资回收复算'!B4:B9)",float(INV_TOTAL)),NUM2,"7项分项勾稽=投资总额"),
 ("保证金合计（元）",("=SUM('投资回收复算'!D4:D9)",float(DEPOSIT_TOTAL)),NUM2,"加盟保证金"),
 ("加盟费合计（元）",("=SUM('投资回收复算'!C4:C9)",float(FEE_TOTAL)),NUM2,"品牌使用与管理费"),
 ("预估月营业额合计（元）",("=SUM('门槛逐项核验'!G4:G9)",float(FORECAST_TOTAL)),NUM2,"6店测算合计"),
 ("月保本营业额合计（元）",("=SUM('门槛逐项核验'!F4:F9)",float(BE_TOTAL)),NUM2,"6店测算合计"),
 ("门槛判定项",("=$B$12*$B$11",TOTAL_CRIT),INT,"6店×7门槛"),
 ("门槛通过合计",("=SUM(C25:C31)",TOTAL_PASS),INT,"与门槛统计块一致"),
 ("门槛未通过合计",("=SUM(D25:D31)",TOTAL_FAIL),INT,"与门槛统计块一致"),
 ("形象核对项合计",("=COUNTA('形象物料核验'!B4:B39)",IMAGE_ROWS_TOTAL),INT,"6店×6项"),
 ("形象不达标项数",("=COUNTIF('形象物料核验'!F4:F39,\"未通过\")",IMAGE_FAIL_TOTAL),INT,"计入K4"),
 ("物料类别合计",("=COUNTA('形象物料核验'!B43:B84)",MAT_ROWS_TOTAL),INT,"6店×7类"),
 ("物料未通过类数",("=COUNTIF('形象物料核验'!H43:H84,\"未通过\")",sum(m["mat_fail_count"] for m in MVALUES)),INT,"计入K5"),
 ("物料缺口合计",("=SUM('形象物料核验'!G43:G84)",MAT_GAP_TOTAL),INT,"应备-已备下限0"),
 ("签字方合计",("=COUNTA('督导签字材料核验'!B4:B33)",SIGN_ROWS_TOTAL),INT,"6店×5方"),
 ("签字未通过方数",("=COUNTIF('督导签字材料核验'!G4:G33,\"未通过\")",sum(m["sign_fail_count"] for m in MVALUES)),INT,"计入K6"),
 ("材料项合计",("=COUNTA('督导签字材料核验'!B37:B84)",DOC_ROWS_TOTAL),INT,"6店×8项"),
 ("材料缺失项数",("=COUNTIF('督导签字材料核验'!F37:F84,\"未通过\")",DOC_MISSING_TOTAL),INT,"计入K7"),
 ("资质子项合计",("=COUNTA('资质考核复算'!B4:B27)",LICENSE_SUB_TOTAL),INT,"6店×4子项"),
 ("资质未通过子项",("=COUNTIF('资质考核复算'!E4:E27,\"未通过\")",LICENSE_SUB_TOTAL-LICENSE_SUB_PASS),INT,"计入K1"),
 ("培训计划课时合计",("=SUM('资质考核复算'!B31:B36)",TRAIN_PLAN_TOTAL),INT,"6店合计"),
 ("培训完成课时合计",("=SUM('资质考核复算'!C31:C36)",TRAIN_DONE_TOTAL),INT,"6店合计"),
]
for i,(label,(f,cv),fmt,note) in enumerate(metrics,36):
    put(ws,i,1,label,bold=True); put(ws,i,2,(f,cv),fmt=fmt); put(ws,i,3,note)
put(ws,57,1,"结论占比样本标准差",bold=True); put(ws,57,2,("=_xlfn.STDEV.S(C16:C20)",RESULT_STDEV),fmt=PCT6); put(ws,57,3,"五类结论占比离散度")
autowidth(ws,[30,16,60,14,10,56]); wrap_all(ws,1)

# 门槛逐项核验：6店×7门槛主事实表
ws=wb.create_sheet("门槛逐项核验")
gh=["加盟店ID","加盟商主体","所在区域","商圈等级","投资总额（元）","月保本营业额（元）","预估月营业额（元）","K1加盟商资质","K2投资回收测算","K3培训考核","K4统一形象","K5开业物料","K6督导签字链","K7审批材料","通过门槛数","最终结论","批准层级","审批路径","主责岗位","SLA天数","审批截止日","执行动作","未通过门槛数"]
ws.cell(1,1,f"{ENTITY} · 6家加盟店7项门槛逐项核验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(gh))
for j,h in enumerate(gh,1): put(ws,3,j,h,bold=True,fill=HDR)
SNAP="'审批说明'!$A$16:$U$22"
for idx,m in enumerate(MVALUES):
    row=idx+4
    vals=[
      m["id"],
      (f"=IFERROR(VLOOKUP(A{row},{SNAP},2,FALSE),\"\")",m["franchisee"]),
      (f"=IFERROR(VLOOKUP(A{row},{SNAP},3,FALSE),\"\")",m["region"]),
      (f"=IFERROR(VLOOKUP(A{row},{SNAP},4,FALSE),\"\")",m["ring"]),
      (f"=IFERROR(VLOOKUP(A{row},{SNAP},14,FALSE),0)",float(m["invest"])),
      (f"=IFERROR(VLOOKUP(A{row},{SNAP},17,FALSE),0)",float(m["breakeven"])),
      (f"=IFERROR(VLOOKUP(A{row},{SNAP},18,FALSE),0)",float(m["forecast"])),
      (f'=IF(COUNTIFS(\'资质考核复算\'!$A$4:$A$27,A{row},\'资质考核复算\'!$E$4:$E$27,"未通过")=0,"通过","未通过")',"通过" if m["criteria"]["K1加盟商资质合规"] else "未通过"),
      (f"='投资回收复算'!H{row+9}","通过" if m["criteria"]["K2投资回收测算达标"] else "未通过"),
      (f"='资质考核复算'!G{31+idx}","通过" if m["criteria"]["K3培训考核达标"] else "未通过"),
      (f'=IF(COUNTIFS(\'形象物料核验\'!$A$4:$A$39,A{row},\'形象物料核验\'!$F$4:$F$39,"未通过")=0,"通过","未通过")',"通过" if m["criteria"]["K4统一形象标准达标"] else "未通过"),
      (f'=IF(COUNTIFS(\'形象物料核验\'!$A$43:$A$84,A{row},\'形象物料核验\'!$H$43:$H$84,"未通过")=0,"通过","未通过")',"通过" if m["criteria"]["K5开业物料齐套"] else "未通过"),
      (f'=IF(COUNTIFS(\'督导签字材料核验\'!$A$4:$A$33,A{row},\'督导签字材料核验\'!$G$4:$G$33,"未通过")=0,"通过","未通过")',"通过" if m["criteria"]["K6督导签字链完整"] else "未通过"),
      (f'=IF(COUNTIFS(\'督导签字材料核验\'!$A$37:$A$84,A{row},\'督导签字材料核验\'!$F$37:$F$84,"未通过")=0,"通过","未通过")',"通过" if m["criteria"]["K7审批材料齐套"] else "未通过"),
      (f'=COUNTIF(H{row}:N{row},"通过")',m["criteria_pass_count"]),
      (f'=IF(H{row}="未通过","退回重做",IF(O{row}<\'开业审批结论总览\'!$B$11,"暂缓提交补件",IF(E{row}>=\'开业审批结论总览\'!$B$9,"公司开业审批委员会审批",IF(E{row}>=\'开业审批结论总览\'!$B$10,"大区总监审批","区域经理审批"))))',m["result"]),
      (f'=IF(OR(P{row}="退回重做",P{row}="暂缓提交补件"),"不进入审批层级",IF(E{row}>=\'开业审批结论总览\'!$B$9,"开业审批委员会",IF(E{row}>=\'开业审批结论总览\'!$B$10,"大区总监","区域经理")))',m["tier"]),
      (f'=IF(P{row}="公司开业审批委员会审批","加盟管理专员初审→大区运营经理复核→开业审批委员会终审",IF(P{row}="大区总监审批","加盟管理专员初审→大区总监审批",IF(P{row}="区域经理审批","区域运营经理初审→区域经理审批",IF(P{row}="暂缓提交补件","门槛整改→重新提交门槛核验","加盟商重做资质→重新提交"))))',m["approval_path"]),
      (f'=IF(P{row}="公司开业审批委员会审批","加盟管理专员",IF(P{row}="大区总监审批","区域运营经理",IF(P{row}="区域经理审批","门店筹备经理",IF(P{row}="暂缓提交补件","门店筹备经理","加盟管理专员"))))',m["owner"]),
      (f'=IF(P{row}="公司开业审批委员会审批",5,IF(P{row}="大区总监审批",4,IF(P{row}="区域经理审批",3,IF(P{row}="暂缓提交补件",10,15))))',m["sla_days"]),
      (f"='开业审批结论总览'!$B$3+T{row}",to_excel(m["due_date"])),
      (f'=IF(P{row}="公司开业审批委员会审批","{RESULT_META["公司开业审批委员会审批"]["action"]}",IF(P{row}="大区总监审批","{RESULT_META["大区总监审批"]["action"]}",IF(P{row}="区域经理审批","{RESULT_META["区域经理审批"]["action"]}",IF(P{row}="暂缓提交补件","{RESULT_META["暂缓提交补件"]["action"]}","{RESULT_META["退回重做"]["action"]}"))))',m["action"]),
      (f'=COUNTIF(H{row}:N{row},"未通过")',CRITERION_COUNT-m["criteria_pass_count"])]
    fmts={5:NUM2,6:NUM2,7:NUM2,15:INT,20:INT,21:"yyyy-mm-dd",23:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
autowidth(ws,[10,26,18,8,14,14,14,12,14,10,12,12,14,12,10,20,14,44,12,10,12,12,52,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# 投资回收复算：A区=投资构成勾稽，B区=月度回收测算
ws=wb.create_sheet("投资回收复算")
ws.cell(1,1,f"{ENTITY} · 投资构成勾稽与月度回收测算").font=TF; ws.merge_cells("A1:L1")
for j,h in enumerate(["加盟店ID","投资总额（元）","加盟费（元）","保证金（元）","装修与装饰（元）","收银设备与IT（元）","首批商品铺货（元）","营销开业费用（元）","运营储备金（元）","分项合计（元）","合计差异（元）","勾稽结果"],1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,m in enumerate(MVALUES):
    row=idx+4; comp=INV_ROWS[m["id"]]
    vals=[m["id"],float(m["invest"])]+[float(v) for v in comp]
    vals += [(f"=SUM(C{row}:I{row})",float(sum(money(v) for v in comp))),
             (f"=ROUND(J{row}-B{row},2)",0.0),
             (f'=IF(ABS(K{row})<0.005,"通过","失败")',"通过")]
    fmts={2:NUM2,3:NUM2,4:NUM2,5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,11,1,"月度投资回收测算复核",bold=True); ws.merge_cells("A11:H11")
for j,h in enumerate(["加盟店ID","投资总额（元）","月保本营业额（元）","预估月营业额（元）","月度净贡献（元）","保本率","投资回收期（月）","K2门槛判定"],1): put(ws,12,j,h,bold=True,fill=HDR)
for idx,m in enumerate(MVALUES):
    row=idx+13; arow=idx+4
    vals=[m["id"],
          (f"=B{arow}",float(m["invest"])),
          float(m["breakeven"]),float(m["forecast"]),
          (f"=D{row}-C{row}",float(m["net_monthly"])),
          (f"=C{row}/D{row}",m["be_rate"]),
          (f"=ROUND(B{row}/MAX(E{row},1),2)",m["recover_months"]),
          (f"=IF(AND(F{row}<='开业审批结论总览'!$B$7,G{row}<='开业审批结论总览'!$B$8),\"通过\",\"未通过\")","通过" if m["k2_pass"] else "未通过")]
    fmts={2:NUM2,3:NUM2,4:NUM2,5:NUM2,6:PCT6,7:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,21,1,"测算口径",bold=True); ws.merge_cells("A21:H21")
for j,h in enumerate(["项目","口径","闭合要求"],1): put(ws,22,j,h,bold=True,fill=HDR)
for row,(a,b,c) in enumerate([
 ("保本率","月保本营业额/预估月营业额","≤85%（总览B7）"),
 ("月度净贡献","预估月营业额-月保本营业额","分母为0时按1守卫"),
 ("投资回收期","投资总额/MAX(月度净贡献,1)，两位小数","≤36月（总览B8）"),
 ("投资勾稽","7项分项合计=投资总额","逐店差异=0.00、合计差异=0.00")],23):
    put(ws,row,1,a); put(ws,row,2,b); put(ws,row,3,c)
autowidth(ws,[10,14,12,12,14,14,14,14,14,14,12,10,14,14,14,12,12,12,10,34,10,10,44]); wrap_all(ws,1)

# 资质考核复算：A区=K1资质4子项×6店，B区=K3培训考核
ws=wb.create_sheet("资质考核复算")
ws.cell(1,1,f"{ENTITY} · 加盟商资质子项与培训考核复算").font=TF; ws.merge_cells("A1:E1")
for j,h in enumerate(["加盟店ID","资质子项","台账值","判定口径","门槛判定"],1): put(ws,3,j,h,bold=True,fill=HDR)
sub_formulas=[
 (lambda r:f"=IF(C{r}>='开业审批结论总览'!$B$4,\"通过\",\"未通过\")"),
 (lambda r:f'=IF(C{r}="已备案","通过","未通过")'),
 (lambda r:f'=IF(C{r}="已生效","通过","未通过")'),
 (lambda r:f'=IF(OR(C{r}="优秀",C{r}="良好"),"通过","未通过")')]
for idx,m in enumerate(MVALUES):
    for j,(name,val,rule,ok) in enumerate(m["license_sub"]):
        row=idx*4+j+4
        vals=[m["id"],name,val if not isinstance(val,int) else val,rule,(sub_formulas[j](row),"通过" if ok else "未通过")]
        for k,v in enumerate(vals,1): put(ws,row,k,v,fmt=INT if k==3 and isinstance(val,int) else None)
put(ws,29,1,"培训考核达标复核",bold=True); ws.merge_cells("A29:G29")
for j,h in enumerate(["加盟店ID","培训计划课时","已完成课时","完成率","考核成绩","考核日期","K3门槛判定"],1): put(ws,30,j,h,bold=True,fill=HDR)
for idx,m in enumerate(MVALUES):
    row=idx+31
    vals=[m["id"],m["train_plan"],m["train_done"],
          (f"=C{row}/B{row}",m["train_rate"]),m["score"],m["exam_day"],
          (f"=IF(AND(D{row}>='开业审批结论总览'!$B$5,E{row}>='开业审批结论总览'!$B$6),\"通过\",\"未通过\")","通过" if m["k3_pass"] else "未通过")]
    fmts={2:INT,3:INT,4:PCT6,5:INT,6:"yyyy-mm-dd"}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,39,1,"口径",bold=True)
for k,n in enumerate(["K1","执照剩余≥90天、备案已备案、合同已生效、信用优秀或良好，四项全过","K3","完成率=已完成/计划≥95%且成绩≥80分","汇总","资质子项24项=6店×4；培训6店全覆盖"],40):
    put(ws,k,1,n)
autowidth(ws,[10,18,14,20,12,12,14,14,14,14,14,44]); wrap_all(ws,1)

# 形象物料核验：A区=K4形象6项×6店，B区=K5物料7类×6店
ws=wb.create_sheet("形象物料核验")
ws.cell(1,1,f"{ENTITY} · 统一形象核对与开业物料清单核验").font=TF; ws.merge_cells("A1:I1")
for j,h in enumerate(["加盟店ID","核对项","核对方式","台账结论","核对日期","门槛判定"],1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,m in enumerate(MVALUES):
    fails=IMAGE_FAIL.get(m["id"],set())
    for i,item in enumerate(IMAGE_ITEMS):
        row=idx*6+i+4
        concl="不达标" if item in fails else "达标"
        vals=[m["id"],item,"现场核验" if i%2==0 else "照片核验",concl,m["submit_day"]+timedelta(days=3+i),
              (f'=IF(D{row}="达标","通过","未通过")',"通过" if concl=="达标" else "未通过")]
        for j,v in enumerate(vals,1): put(ws,row,j,v,fmt="yyyy-mm-dd" if j==5 else None)
put(ws,41,1,"开业物料清单核验",bold=True); ws.merge_cells("A41:I41")
for j,h in enumerate(["加盟店ID","物料类别","物料明细","计量单位","应备数量","已备数量","缺口数量","门槛判定","核验状态"],1): put(ws,42,j,h,bold=True,fill=HDR)
for idx,m in enumerate(MVALUES):
    for i,(cat,unit,detail) in enumerate(MAT_CATS):
        row=idx*7+i+43; req,got,st=m["mat_rows"][i]
        vals=[m["id"],cat,detail,unit,req,got,
              (f"=MAX(E{row}-F{row},0)",max(req-got,0)),
              (f'=IF(AND(F{row}>=E{row},I{row}="通过"),"通过","未通过")',"通过" if (got>=req and st=="通过") else "未通过"),st]
        fmts={5:INT,6:INT,7:INT}
        for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,86,1,"口径",bold=True)
for k,n in enumerate(["K4","形象6项全部达标","K5","7类已备≥应备且核验状态全部通过","缺口","缺口数量=MAX(应备-已备,0)","合计","形象36项+物料42类=78行"],87):
    put(ws,k,1,n)
autowidth(ws,[10,16,12,12,12,12,10,12,10,44,10,10,10,12,10,34]); wrap_all(ws,1)

# 督导签字材料核验：A区=K6签字5方×6店，B区=K7材料8项×6店
ws=wb.create_sheet("督导签字材料核验")
ws.cell(1,1,f"{ENTITY} · 督导签字链与审批材料齐套核验").font=TF; ws.merge_cells("A1:G1")
for j,h in enumerate(["加盟店ID","签署角色","签署人","签署日期","签署结论","日期合规","门槛判定"],1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,m in enumerate(MVALUES):
    for i,role in enumerate(SIGN_ROLES):
        row=idx*5+i+4; person,sday,concl=m["sign_rows"][i]
        vals=[m["id"],role,person,dt(sday),concl,
              (f"=IF(D{row}<='开业审批结论总览'!$B$3,1,0)",1 if dt(sday)<=FREEZE else 0),
              (f'=IF(AND(E{row}="同意",F{row}=1),"通过","未通过")',"通过" if (concl=="同意" and dt(sday)<=FREEZE) else "未通过")]
        for j,v in enumerate(vals,1): put(ws,row,j,v,fmt="yyyy-mm-dd" if j==4 else INT if j==6 else None)
put(ws,35,1,"审批材料齐套核验",bold=True); ws.merge_cells("A35:F35")
for j,h in enumerate(["加盟店ID","材料名称","提交状态","提交日期","经办人","门槛判定"],1): put(ws,36,j,h,bold=True,fill=HDR)
for idx,m in enumerate(MVALUES):
    for i,doc in enumerate(DOC_ITEMS):
        row=idx*8+i+37; st,sday,handler,note=m["doc_rows"][i]
        vals=[m["id"],doc,st,dt(sday) if sday else None,handler,
              (f'=IF(C{row}="已提交","通过","未通过")',"通过" if st=="已提交" else "未通过")]
        for j,v in enumerate(vals,1): put(ws,row,j,v,fmt="yyyy-mm-dd" if j==4 else None)
put(ws,86,1,"口径",bold=True)
for k,n in enumerate(["K6","5方签署结论均同意且签署日期≤基准日","K7","8项材料提交状态全部已提交","合计","签字30方+材料48项=78行"],87):
    put(ws,k,1,n)
autowidth(ws,[10,16,12,12,12,10,12,16,44,10,10,10,12,12,34]); wrap_all(ws,1)

# 审批统计与执行队列
ws=wb.create_sheet("审批统计与执行队列")
ws.cell(1,1,f"{ENTITY} · 门槛统计、结论分布与执行队列").font=TF; ws.merge_cells("A1:N1")
put(ws,3,1,"门槛通过统计",bold=True); ws.merge_cells("A3:F3")
for j,h in enumerate(["门槛","名称","通过数","未通过数","通过率","未通过加盟店"],1): put(ws,4,j,h,bold=True,fill=HDR)
for i,k in enumerate(K_NAMES):
    row=5+i; code=k[:2]; col=KCOL[code]
    put(ws,row,1,code); put(ws,row,2,KSHORT[code])
    put(ws,row,3,(f'=COUNTIF(\'门槛逐项核验\'!${col}$4:${col}$9,"通过")',CRIT_PASS[k]),fmt=INT)
    put(ws,row,4,(f'=COUNTIF(\'门槛逐项核验\'!${col}$4:${col}$9,"未通过")',CRIT_FAIL[k]),fmt=INT)
    put(ws,row,5,(f"=C{row}/'开业审批结论总览'!$B$12",CRIT_PASS[k]/len(MVALUES)),fmt=PCT6)
    put(ws,row,6,FAIL_IDS[k])
put(ws,12,1,"合计",bold=True)
put(ws,12,3,("=SUM(C5:C11)",TOTAL_PASS),fmt=INT,bold=True); put(ws,12,4,("=SUM(D5:D11)",TOTAL_FAIL),fmt=INT,bold=True)
put(ws,12,5,("=C12/('开业审批结论总览'!$B$12*'开业审批结论总览'!$B$11)",TOTAL_PASS/TOTAL_CRIT),fmt=PCT6,bold=True)
put(ws,14,1,"最终结论分布",bold=True); ws.merge_cells("A14:F14")
for j,h in enumerate(["结论","数量","占比","主责岗位","SLA天数","说明"],1): put(ws,15,j,h,bold=True,fill=HDR)
for i,s in enumerate(RESULT_ORDER):
    row=16+i; meta=RESULT_META[s]
    put(ws,row,1,s); put(ws,row,2,(f"=COUNTIF('门槛逐项核验'!$P$4:$P$9,A{row})",CNT[s]),fmt=INT)
    put(ws,row,3,(f"=B{row}/'开业审批结论总览'!$B$12",CNT[s]/len(MVALUES)),fmt=PCT6)
    put(ws,row,4,meta["owner"]); put(ws,row,5,meta["sla"],fmt=INT); put(ws,row,6,meta["kind"]+"；"+meta["path"])
put(ws,21,1,"合计",bold=True); put(ws,21,2,("=SUM(B16:B20)",6),fmt=INT,bold=True); put(ws,21,3,("=SUM(C16:C20)",1.0),fmt=PCT6,bold=True)
put(ws,23,1,"执行队列",bold=True); ws.merge_cells("A23:N23")
qh=["加盟店ID","加盟商主体","所在区域","最终结论","通过门槛数","未通过门槛数","投资总额（元）","批准层级","SLA天数","审批截止日","主责岗位","执行动作","优先级","审批路径"]
for j,h in enumerate(qh,1): put(ws,24,j,h,bold=True,fill=HDR)
for idx,m in enumerate(MVALUES):
    row=idx+25; src=idx+4
    vals=[
      (f"='门槛逐项核验'!A{src}",m["id"]),(f"='门槛逐项核验'!B{src}",m["franchisee"]),(f"='门槛逐项核验'!C{src}",m["region"]),
      (f"='门槛逐项核验'!P{src}",m["result"]),(f"='门槛逐项核验'!O{src}",m["criteria_pass_count"]),(f"='门槛逐项核验'!W{src}",CRITERION_COUNT-m["criteria_pass_count"]),
      (f"='门槛逐项核验'!E{src}",float(m["invest"])),(f"='门槛逐项核验'!Q{src}",m["tier"]),(f"='门槛逐项核验'!T{src}",m["sla_days"]),
      (f"='门槛逐项核验'!U{src}",to_excel(m["due_date"])),(f"='门槛逐项核验'!S{src}",m["owner"]),(f"='门槛逐项核验'!V{src}",m["action"]),
      (f'=IF(D{row}="退回重做",1,IF(D{row}="暂缓提交补件",2,IF(D{row}="公司开业审批委员会审批",3,IF(D{row}="大区总监审批",4,5))))',m["priority"]),
      (f"='门槛逐项核验'!R{src}",m["approval_path"])]
    fmts={7:NUM2,9:INT,10:"yyyy-mm-dd",13:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,32,1,"队列闭合",bold=True); ws.merge_cells("A32:D32")
for row,s in enumerate(RESULT_ORDER,33):
    put(ws,row,1,s); put(ws,row,2,(f'=COUNTIF($D$25:$D$30,A{row})',CNT[s]),fmt=INT); put(ws,row,3,(f'=B{row}/\'开业审批结论总览\'!$B$12',CNT[s]/len(MVALUES)),fmt=PCT6)
put(ws,38,1,"合计",bold=True); put(ws,38,2,("=SUM(B33:B37)",6),fmt=INT,bold=True); put(ws,38,3,("=SUM(C33:C37)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[10,16,12,10,12,12,16,14,10,12,14,52,10,40,10,10,10,12,12,34]); wrap_all(ws,1)

# 审批说明：规则+加盟店主数据与培训考核快照（VLOOKUP源）
ws=wb.create_sheet("审批说明")
ws.cell(1,1,f"{ENTITY} · 审批说明与源数据快照").font=TF; ws.merge_cells("A1:U1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("判定优先级","K1资质硬伤→退回重做；K1通过但K2~K7任一未过→暂缓提交补件；7项全过→按投资分层"),
 ("资质口径",f"执照剩余≥{LICENSE_MIN_DAYS}天、备案已备案、合同已生效、信用优秀或良好，四项全过为K1"),
 ("投资测算",f"保本率=月保本营业额/预估月营业额≤{BE_RATE_MAX:.0%}；回收期=投资总额/MAX(月度净贡献,1)≤{RECOVER_MAX_MONTHS}月"),
 ("培训考核",f"完成率≥{TRAIN_RATE_MIN:.0%}且考核成绩≥{SCORE_MIN}分"),
 ("形象物料","形象6项全达标；物料7类已备≥应备且核验状态全部通过"),
 ("签字材料","签字5方均同意且签署日期≤基准日；材料8项全部已提交"),
 ("审批层级",f"投资≥{TIER_COMMITTEE}元委员会、{TIER_DIRECTOR}~{TIER_COMMITTEE}元大区总监、<{TIER_DIRECTOR}元区域经理"),
 ("统计口径","百分比0.000000%；金额Decimal+ROUND_HALF_UP两位；所有勾稽差=0"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
 ("判例","F-06资质硬伤（备案未完成/合同待签署/信用限制）即使其余门槛全过仍退回重做；F-05仅K1通过、K2~K7未过暂缓补件"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(15,1,"加盟店主数据与培训考核快照（附件02/03合并只读镜像）").font=TF; ws.merge_cells("A15:U15")
snap_h=["加盟店ID","加盟商主体","所在区域","商圈等级","日均预估客流","租赁面积㎡","月租金","计划开业日","申请提交日","执照剩余天数","特许经营备案","加盟合同状态","信用评级","投资总额","保证金","加盟费","月保本营业额","预估月营业额","培训计划课时","培训完成课时","考核成绩"]
for j,h in enumerate(snap_h,1): put(ws,16,j,h,bold=True,fill=HDR)
for row,m in enumerate(MVALUES,17):
    vals=[m["id"],m["franchisee"],m["region"],m["ring"],m["traffic"],m["area_sqm"],float(m["rent"]),m["open_day"],m["submit_day"],m["license_days"],m["filing"],m["contract"],m["credit"],float(m["invest"]),float(m["deposit"]),float(m["franchise_fee"]),float(m["breakeven"]),float(m["forecast"]),m["train_plan"],m["train_done"],m["score"]]
    fmts={5:INT,6:INT,7:NUM2,8:"yyyy-mm-dd",9:"yyyy-mm-dd",10:INT,14:NUM2,15:NUM2,16:NUM2,17:NUM2,18:NUM2,19:INT,20:INT,21:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
autowidth(ws,[22,28,18,16,16,14,14,14,14,14,14,14,10,14,12,12,14,14,12,12,10]); wrap_all(ws,1)

# ---------- deliverable save + independent readback ----------
name="加盟店开业审批核验报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
# Recompute final decisions from read-back evidence fields (门槛逐项核验: H~N=K1~K7, O=通过数, P=结论, E=投资).
detail=wv["门槛逐项核验"]
for idx,m in enumerate(MVALUES,4):
    k1=detail.cell(idx,8).value; pc=detail.cell(idx,15).value; inv=detail.cell(idx,5).value
    expected="退回重做" if k1=="未通过" else "暂缓提交补件" if pc<CRITERION_COUNT else "公司开业审批委员会审批" if inv>=TIER_COMMITTEE else "大区总监审批" if inv>=TIER_DIRECTOR else "区域经理审批"
    assert expected == detail.cell(idx,16).value,(idx,expected,detail.cell(idx,16).value)
assert sum(wv["开业审批结论总览"].cell(r,2).value for r in range(16,21)) == len(MVALUES)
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
MAT_FAIL_TOTAL=sum(m["mat_fail_count"] for m in MVALUES)
SIGN_FAIL_TOTAL=sum(m["sign_fail_count"] for m in MVALUES)
PASS_COUNT_DIST=Counter(m["criteria_pass_count"] for m in MVALUES)
BE_RATE_MAX_PASS=max(m["be_rate"] for m in MVALUES if m["k2_pass"])
ids_text={s:"、".join(m["id"] for m in MVALUES if m["result"]==s) for s in RESULT_ORDER}
crit_ids={k:("、".join(m["id"] for m in MVALUES if not m["criteria"][k]) or "无") for k in K_NAMES}
RESULT_PCT={s:pct6(D(CNT[s])/D(len(MVALUES))) for s in RESULT_ORDER}
CRIT_PCT={k:pct6(D(CRIT_PASS[k])/D(len(MVALUES))) for k in K_NAMES}
TODAY=date.today().isoformat()

stats_core={
 "store_total":len(MVALUES),"criterion_count":CRITERION_COUNT,"criterion_evaluations":TOTAL_CRIT,
 "criterion_pass_total":TOTAL_PASS,"criterion_fail_total":TOTAL_FAIL,
 "result_counts":{s:CNT[s] for s in RESULT_ORDER},"result_ids":{s:ids_text[s].split("、") for s in RESULT_ORDER},
 "result_pct6":RESULT_PCT,"criteria_pass_counts":CRIT_PASS,"criteria_fail_counts":CRIT_FAIL,
 "criteria_pass_pct6":CRIT_PCT,"criteria_fail_ids":crit_ids,
 "criteria_pass_count_distribution":{str(k):PASS_COUNT_DIST[k] for k in sorted(PASS_COUNT_DIST)},
 "invest_total":float(INV_TOTAL),"deposit_total":float(DEPOSIT_TOTAL),"franchise_fee_total":float(FEE_TOTAL),
 "breakeven_total":float(BE_TOTAL),"forecast_total":float(FORECAST_TOTAL),
 "be_rate_max_pass":BE_RATE_MAX_PASS,"recover_months_min":min(RECOVER_LIST),"recover_months_max":max(RECOVER_LIST),
 "license_sub_total":LICENSE_SUB_TOTAL,"license_sub_pass":LICENSE_SUB_PASS,"license_sub_fail":LICENSE_SUB_TOTAL-LICENSE_SUB_PASS,
 "train_plan_total":TRAIN_PLAN_TOTAL,"train_done_total":TRAIN_DONE_TOTAL,
 "image_rows_total":IMAGE_ROWS_TOTAL,"image_fail_total":IMAGE_FAIL_TOTAL,
 "mat_rows_total":MAT_ROWS_TOTAL,"mat_fail_total":MAT_FAIL_TOTAL,"mat_gap_total":MAT_GAP_TOTAL,
 "sign_rows_total":SIGN_ROWS_TOTAL,"sign_fail_total":SIGN_FAIL_TOTAL,
 "doc_rows_total":DOC_ROWS_TOTAL,"doc_missing_total":DOC_MISSING_TOTAL,
}
CLOSURE_DIFFS={
 "result_count":sum(CNT.values())-len(MVALUES),
 "criterion_count":(TOTAL_PASS+TOTAL_FAIL)-TOTAL_CRIT,
 "criterion_pass_cross":sum(CRIT_PASS.values())-TOTAL_PASS,
 "license_sub_split":LICENSE_SUB_PASS+(LICENSE_SUB_TOTAL-LICENSE_SUB_PASS)-LICENSE_SUB_TOTAL,
 "image_split":IMAGE_ROWS_TOTAL-(IMAGE_ROWS_TOTAL-IMAGE_FAIL_TOTAL)-IMAGE_FAIL_TOTAL,
 "material_bridge":MAT_GAP_TOTAL-sum(m["mat_gap_total"] for m in MVALUES),
 "sign_split":SIGN_FAIL_TOTAL-sum(1 for m in MVALUES for _p,_d,st in m["sign_rows"] if not (st=="同意" and dt(_d)<=FREEZE)),
 "doc_split":DOC_MISSING_TOTAL-sum(1 for m in MVALUES for st,_d,_h,_n in m["doc_rows"] if st!="已提交"),
 "train_split":(TRAIN_PLAN_TOTAL-TRAIN_DONE_TOTAL)-sum(m["train_plan"]-m["train_done"] for m in MVALUES),
 "investment_component":float(INV_GRAND-INV_TOTAL),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc="门店开业筹备工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新店选址评估、投资预算测算、证照办理、里程碑排期、审批材料编制与开业筹备的全链路管理。"
roles="门店开发专员、区域运营经理、门店筹备经理、零售运营专员、加盟管理专员"
ability_options="开业审批规则执行 ||| 投资回收测算计算 ||| 门槛指标逐项核对 ||| 审批材料齐套性检查 ||| 审批建议与层级判定"

prompt=f"""你是{ENTITY}加盟管理部开业审批专员。2026年第四季度加盟店开业审批批次共有6家待开加盟店（F-01至F-06），批次基准日为2026-11-30，计划开业窗口为2026-12-15至2026-12-28。请对6家加盟店逐店执行7项开业审批门槛核验，输出《加盟店开业审批核验报告.xlsx》，供加盟管理专员初审、大区运营经理复核和开业审批委员会/大区总监/区域经理分级审批使用。

现提供：附件01开业审批规则与门槛清单（7项门槛口径、资质判据、审批层级与SLA）；附件02加盟店主数据与资质台账（6店主体、区域、商圈、客流、租金、资质字段）；附件03投资预算与培训考核台账（7项投资构成、月保本/预估月营业额、培训课时与考核成绩）；附件04形象物料与督导签字台账（6项形象核对、7类物料清单、5方签字链）；附件05审批材料与层级判定矩阵（8项材料清单、层级阈值、优先级与统计口径）。

请完成：①K1加盟商资质审核——营业执照剩余天数≥90天、特许经营备案已备案、加盟合同已生效、信用评级优秀或良好，四项子项全过；②K2投资回收测算——保本率=月保本营业额/预估月营业额≤85%、投资回收期=投资总额/MAX(月度净贡献,1)≤36月；③K3培训考核——完成率=已完成课时/计划课时≥95%且考核成绩≥80分；④K4统一形象——VI门头、主色调、收银台陈列、开业道具、工服工牌、灯箱标识6项全部达标；⑤K5开业物料——7类物料已备≥应备且核验状态全部通过，缺口=MAX(应备-已备,0)；⑥K6督导签字链——区域督导/加盟管理专员/门店筹备经理/财务复核/法务合规5方均签署同意且签署日期≤基准日；⑦K7审批材料——8项材料提交状态全部已提交。

判定规则：K1资质硬伤一票退回重做（不进入审批层级）；K1通过但K2~K7任一未过→暂缓提交补件；7项门槛全过→按投资总额分层：≥120万元公司开业审批委员会审批、80万~120万元大区总监审批、<80万元区域经理审批。请输出逐店逐门槛判定、未通过项定位、最终结论、批准层级、审批路径、主责岗位、SLA天数与审批截止日，并完成门槛统计、结论分布、投资构成勾稽、形象/物料/签字/材料行数闭合和执行队列优先级排序。

注意：本题只做开业审批核验与层级判定，不执行证照代办、物料采购、签字补签或开业排期。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；6店×7门槛=42项判定必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《加盟店开业审批核验报告》目标结论
（{ENTITY} · 2026年Q4加盟店开业审批批次 · 基准日2026-11-30 · 计划开业2026-12-15至2026-12-28）

一、总体结论
6家加盟店完成7项门槛共42项判定，通过35项、未通过7项；每项门槛恰有5店通过、1店未通过。最终结论为公司开业审批委员会审批2家（F-01、F-04）、大区总监审批1家（F-02）、区域经理审批1家（F-03）、暂缓提交补件1家（F-05）、退回重做1家（F-06）；五类合计6家，占比33.333333%/16.666667%/16.666667%/16.666667%/16.666667%。

二、门槛逐项核验
K1加盟商资质合规通过5家，仅F-06未通过（特许经营备案未完成、加盟合同待签署、信用评级限制，资质子项24项中21项通过）；K2投资回收测算达标通过5家，仅F-05未通过（月保本营业额168000.00元/预估月营业额195000.00元，保本率86.153846%>85%，回收期42.59月>36月）；K3培训考核达标通过5家，仅F-05未通过（完成率87.500000%<95%、成绩76分<80分）；K4统一形象标准达标通过5家，仅F-05未通过（收银台标准陈列、员工工服工牌统一2项不达标）；K5开业物料齐套通过5家，仅F-05未通过（装修装饰缺口2套、首批商品缺口180件、宣传物料待核，物料缺口合计182）；K6督导签字链完整通过5家，仅F-05未通过（法务合规专员未签）；K7审批材料齐套通过5家，仅F-05未通过（开业审批申请表、督导签字链确认函2项缺失）。

三、审批层级判定
F-01投资1560000.00元、F-04投资1350000.00元均≥120万元，提交公司开业审批委员会终审（SLA 5天）；F-02投资920000.00元属80万~120万元，大区总监审批（SLA 4天）；F-03投资680000.00元<80万元，区域经理审批（SLA 3天）；F-05暂缓提交补件（SLA 10天，门店筹备经理跟进整改）；F-06退回重做（SLA 15天，加盟管理专员对接加盟商重办资质）。审批截止日自基准日2026-11-30起算，均早于计划开业日。

四、勾稽与闭合
6店投资构成7项分项合计=投资总额，逐店差异0.00、合计差异0.00；投资总额合计6760000.00元、保证金合计380000.00元、加盟费合计600000.00元。形象核对36项、物料42类、签字30方、材料48项、资质子项24项全部闭合；42项门槛判定通过35+未通过7=42，五类结论合计6。所有勾稽差为0.00。"""

steps=[
 "锁定口径：以2026-11-30为批次基准日，计划开业窗口2026-12-15至2026-12-28；7项门槛阈值、资质判据、审批层级与SLA以附件01为准。",
 "K1资质审核：逐店核验执照剩余天数、特许经营备案、加盟合同、信用评级4个子项，24项子项判定后汇总K1；资质硬伤一票退回。",
 "K2投资回收复算：7项投资构成分项合计与投资总额勾稽（差异=0.00），再算保本率=月保本/预估月营收、回收期=投资总额/MAX(月度净贡献,1)，双指标判定K2。",
 "K3~K5经营门槛核验：培训完成率与成绩双指标判K3；6项形象核对判K4；7类物料已备≥应备且状态通过判K5，缺口=MAX(应备-已备,0)。",
 "K6~K7签字与材料核验：5方签字结论均同意且签署日期≤基准日判K6；8项材料提交状态全部已提交判K7。",
 "结论分支与层级判定：K1未过→退回重做；K1过但K2~K7任一未过→暂缓补件；全过→按投资总额分委员会/大区总监/区域经理三级，编制执行队列、SLA、截止日与优先级，闭合42项判定与全部勾稽差=0。",
]

rubrics=[
 ["7项开业审批门槛逐项核验完整且口径正确","6店均须完成K1~K7判定，共42项；通过35项、未通过7项；不得跳过任一门槛或用总评替代逐项判定","开业审批是多门禁组合，逐项核验决定退回/暂缓/分级审批走向","附件01门槛清单、交付物门槛逐项核验/门槛统计","K1~K7通过数均为5、未通过数均为1；判定项42，容差±0","允许调整列顺序，但每项门槛、每店结果和证据字段必须可追溯","只给最终审批名单、不列42项逐项判定——门槛核验失败"],
 ["K1加盟商资质审核正确","资质4子项共24项判定通过21项；F-06备案未完成、合同待签署、信用限制3子项未过，K1未通过并一票退回重做","资质是开业前置硬条件，备案/合同/信用任一缺失不得进入审批层级","附件02资质台账、交付物资质考核复算/门槛逐项核验","执照剩余天数≥90天、备案=已备案、合同=已生效、信用=优秀或良好；F-06子项1/4通过，容差±0","允许把备案受理中视为不通过但需注明口径，判据本身不可放宽","把备案受理中当已备案、漏掉信用评级限制或资质硬伤不退回——K1错误"],
 ["K2投资回收测算复算正确","保本率=月保本营业额/预估月营业额≤85%；回收期=投资总额/MAX(月度净贡献,1)≤36月；F-05保本率86.153846%、回收期42.59月双超，K2未通过","投资回收是审批层级前提，双指标须同时满足，分母为0须守卫","附件03投资预算台账、交付物投资回收复算","F-05保本率86.153846%>85%、回收期42.59月>36月；其余5店双指标全过，容差±0.000001/±0.01月","允许用月净利替代净贡献口径但须在说明中写明，阈值不可变","只算回收期不算保本率、漏掉MAX守卫或把F-05判为通过——K2错误"],
 ["K3培训考核达标判定正确","完成率=已完成课时/计划课时≥95%且考核成绩≥80分；F-05完成率87.500000%、成绩76分双不达标，K3未通过","培训是开业前人员准备硬门槛，课时与成绩须双达标","附件03培训考核记录、交付物资质考核复算","F-05完成率42/48=87.500000%、成绩76分；其余5店完成率100%、成绩82~91分，容差±0","允许按子项分别列示但合取判定不可拆分","只看课时不看成绩、把87.5%四舍五入为88%后判过——K3错误"],
 ["K4统一形象与K5开业物料核验正确","K4形象6项全达标：F-05收银台标准陈列、员工工服工牌统一2项不达标；K5物料7类已备≥应备且状态通过：F-05装修缺口2套、首批商品缺口180件、宣传物料待核","形象与物料是开业呈现硬条件，缺口按MAX(应备-已备,0)计量","附件04形象物料台账、交付物形象物料核验","形象36项中2项不达标；物料42类中F-05有3类未过、缺口合计182（装修2+首批商品180）；容差±0","允许把待核状态列为待补证但不得计为通过","漏掉工服工牌不达标、把已备>应备误判为缺口或缺口不封顶为0——K4/K5错误"],
 ["K6督导签字链与K7审批材料齐套判定正确","K6五方签署结论均同意且签署日期≤基准日：F-05法务合规专员未签；K7八项材料提交状态全部已提交：F-05申请表与签字确认函2项缺失","签字链是审批流转凭证，材料齐套是受理前提，日期越界或缺项均未通过","附件04督导签字链、附件05材料清单、交付物督导签字材料核验","签字30方中1方未签；材料48项中2项缺失；签署日期均≤2026-11-30；容差±0","允许注明未签原因（待整改补签）但判定仍为未通过","把未签当同意、漏掉确认函缺失或签署日期晚于基准日仍判过——K6/K7错误"],
 ["审批层级判定与优先级正确","7项全过按投资分层：≥120万委员会、80万~120万大区总监、<80万区域经理；F-01/F-04委员会、F-02大区总监、F-03区域经理；暂缓SLA10天优先级2、退回SLA15天优先级1","层级决定终审链与SLA，阈值边界（120万/80万）必须精确判定","附件01层级规则、交付物审批统计与执行队列","委员会2家、总监1家、区域经理1家；SLA分别为5/4/3/10/15天；优先级退回1<暂缓2<委员会3<总监4<区域5，容差±0","允许调列顺序但层级互斥、阈值与SLA不可变","把92万判委员会、把68万判总监或退回/暂缓进入审批层级——层级错误"],
 ["结论分支优先级正确","判定顺序：K1资质硬伤→退回重做（不进入审批层级）；K1通过但K2~K7任一未过→暂缓提交补件；7项全过→分层审批","资质硬伤一票否决优先于门槛齐套度，避免带病审批","交付物门槛逐项核验/结论总览","F-06仅K1未过仍退回重做；F-05 K1过但K2~K7六项未过暂缓补件；判例2家，容差±0","允许在说明中列示次要未过项但主结论分支不可颠倒","先按门槛数分层再看K1，或把F-06因仅1项未过判为暂缓——分支优先级错误"],
 ["统计闭合、勾稽与精度正确","42项门槛判定通过35+未通过7=42；五类结论2/1/1/1/1合计6；投资7项分项合计=投资总额逐店差异0.00；形象36/物料42/签字30/材料48/资质24行数闭合；金额Decimal+ROUND_HALF_UP两位、百分比6位小数","审计报告必须可复算，勾稽差和精度直接影响审批可信度","附件05统计口径、交付物各复算表与勾稽校验","投资合计6760000.00元、保证金380000.00元、加盟费600000.00元；占比33.333333%/16.666667%×4；勾稽差0.00","允许增加更多校验项，但不得改变分母、精度或互斥分类","百分比只保留2位、用银行家舍入、结论类别重叠或勾稽差非零——统计错误"],
 ["开业审批执行洞察与补件建议（加分项）","提出至少1条基于实算结果的洞察或建议，如F-05六项门槛整改路径排序（先补物料与签字再复核K2测算）、F-06资质重办清单（备案/合同/信用三重要素）、委员会终审前置材料清单","加分项考察把核验底稿转化为可执行开业决策的能力","交付物结论总览、执行队列、审批说明","建议必须引用具体门店、门槛、金额或天数，不得为空泛表述","允许其他等价洞察，如按SLA倒排整改时点或复盘资质前置审核","只复述结论、无数据支撑，或建议绕过门槛直接放行——不构成加分"],
]

spec={
 "tid":TID,"s2":"门店开业筹备工作流","s3":"提交门店开业审批","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年以上母婴零售连锁与加盟体系运营经验，主导过多家门店开业审批与督导签字链管理；熟悉加盟商资质审核（特许经营备案、合同、信用评级）、投资回收测算（保本率/回收期）、统一形象与开业物料核验、区域督导签字链、审批材料齐套性检查和三级审批层级判定；能够把多源台账证据转化为可审计、可复算、可分级审批的开业核验报告。",
 "prompt":prompt,
 "attach_list":"附件01_开业审批规则与门槛清单.xlsx；附件02_加盟店主数据与资质台账.xlsx；附件03_投资预算与培训考核台账.xlsx；附件04_形象物料与督导签字台账.xlsx；附件05_审批材料与层级判定矩阵.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为开业审批核验不是单表状态检查。附件01固化7项门槛阈值、资质判据、审批层级与SLA；附件02提供6店主体、区域、商圈与资质字段；附件03提供7项投资构成、保本/预估月营收与培训考核数据；附件04提供6项形象核对、7类物料清单与5方签字链；附件05提供8项材料清单、层级判定矩阵与统计闭合口径。缺任一附件，资质子项、投资勾稽、形象物料缺口、签字链完整性、材料齐套或层级分支均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"加盟店开业审批核验报告.xlsx（deliverables/，8个工作表：开业审批结论总览/门槛逐项核验/投资回收复算/资质考核复算/形象物料核验/督导签字材料核验/审批统计与执行队列/审批说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出基准日、阈值、结论分布与关键指标；门槛逐项核验保留6店×7门槛的判定、层级、路径、岗位、SLA与截止日；投资回收复算保留7项分项勾稽与双指标测算；资质考核复算保留24项资质子项与6店培训记录；形象物料核验保留36项形象与42类物料缺口；督导签字材料核验保留30方签字与48项材料；统计与执行队列闭合42项判定、五类结论与优先级；说明表保存规则与源数据快照。该底稿是分级审批、补件通知和开业排期的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"加盟管理专员"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)
print("spec.json written, rubrics:",len(rubrics))

ability_text="开业审批规则执行 \\|\\|\\| 投资回收测算计算 \\|\\|\\| 门槛指标逐项核对 \\|\\|\\| 审批材料齐套性检查 \\|\\|\\| 审批建议与层级判定 [5/5]"
task_md=f'''---
title: 提交门店开业审批 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 提交门店开业审批 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 门店开业筹备工作流 |
| 三级Skill | 提交门店开业审批 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby（棉朵（上海）母婴科技有限公司）2026年第四季度加盟店开业审批批次，6家待开加盟店（F-01至F-06），基准日2026-11-30，计划开业窗口2026-12-15至2026-12-28。任务链路为加盟商资质审核→投资回收测算→培训考核→统一形象→开业物料→督导签字链→审批材料齐套7项门槛逐项核验→资质硬伤退回/门槛未齐暂缓/投资分层三级审批→执行队列与勾稽闭合。

## 与同波其他题区隔

- 本题是**加盟店开业审批**场景（加盟商资质审核+统一形象/物料/培训考核+区域督导签字链+开业物料清单+审批层级判定），与同三级Skill下的直营批量开业审批（7709037498101649188，直营门店批量提交）和老店搬迁开业审批（7709037531723239222，存量门店迁址）场景不同：本题对象为加盟商，核心证据为特许经营备案/合同/信用评级、加盟保证金与加盟费、5方督导签字链和8项加盟审批材料。
- 本题只做**开业审批核验与层级判定**，不执行证照代办、物料采购、签字补签或开业排期。
- 判定结论为委员会/大区总监/区域经理三级审批加暂缓补件、退回重做两分支；资质硬伤一票退回，不进入审批层级。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组契约；`ability_pick=[0,1,2,3,4]`。能力串保持原文 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 加盟店：6家；门槛：7项/店；判定项：42项，通过35项、未通过7项（每项门槛恰5过1不过）。
- 最终结论：委员会{CNT["公司开业审批委员会审批"]}、大区总监{CNT["大区总监审批"]}、区域经理{CNT["区域经理审批"]}、暂缓补件{CNT["暂缓提交补件"]}、退回重做{CNT["退回重做"]}，合计{sum(CNT.values())}。
- 判例：委员会=F-01/F-04（投资≥120万）；大区总监=F-02（92万）；区域经理=F-03（68万）；暂缓=F-05（K1过但K2~K7未过）；退回=F-06（K1资质硬伤）。
- 资质子项：24项中21项通过；F-06备案未完成/合同待签署/信用限制3项未过。
- 投资：总额合计{float(INV_TOTAL):.2f}元（7项分项勾稽差0.00）、保证金{float(DEPOSIT_TOTAL):.2f}元、加盟费{float(FEE_TOTAL):.2f}元；F-05保本率{STORES["F-05"]["be_rate"]*100:.6f}%>85%、回收期{STORES["F-05"]["recover_months"]:.2f}月>36月。
- 培训：计划{TRAIN_PLAN_TOTAL}课时、完成{TRAIN_DONE_TOTAL}课时；F-05完成率87.500000%、成绩76分双不达标。
- 形象物料签字材料：形象36项中2项不达标；物料42类中F-05有3类未过、缺口合计{MAT_GAP_TOTAL}；签字30方中1方未签；材料48项中2项缺失。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_开业审批规则与门槛清单.xlsx、附件02_加盟店主数据与资质台账.xlsx、附件03_投资预算与培训考核台账.xlsx、附件04_形象物料与督导签字台账.xlsx、附件05_审批材料与层级判定矩阵.xlsx
- `deliverables/`（1）：加盟店开业审批核验报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 提交门店开业审批 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 提交门店开业审批

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 门店开业筹备工作流 |
| 三级Skill | 提交门店开业审批 |
| 场景 | 加盟店开业审批：6家待开加盟店7项门槛核验、资质硬伤退回、投资分层三级审批 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：开业审批规则执行、投资回收测算计算、门槛指标逐项核对、审批材料齐套性检查、审批建议与层级判定。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 品牌：棉朵BloomBaby（棉朵（上海）母婴科技有限公司）加盟体系；基准日2026-11-30，开业窗口2026-12-15至2026-12-28。
- 对象：6家加盟店F-01~F-06，7项门槛=42项判定。
- K1资质：执照剩余≥90天、备案已备案、合同已生效、信用优秀或良好，4子项全过；资质硬伤一票退回重做。
- K2投资：保本率=月保本/预估月营收≤85%；回收期=投资总额/MAX(月度净贡献,1)≤36月。
- K3培训：完成率≥95%且成绩≥80分；K4形象6项全达标；K5物料7类已备≥应备且状态通过，缺口=MAX(应备-已备,0)。
- K6签字：5方均同意且签署日期≤基准日；K7材料：8项全部已提交。
- 层级：≥120万委员会、80万~120万大区总监、<80万区域经理；K1过但K2~K7任一未过→暂缓补件。

## 与同波题目的实质区隔

本题是 wave_66 中「提交门店开业审批」P1 题的**加盟店审批**分支，与同 s3 的另外两题区隔：7709037498101649188 为直营门店批量开业审批（选址/证照/里程碑链路），7709037531723239222 为老店搬迁开业审批（存量门店迁址）。本题对象为加盟商，核心证据为特许经营备案、加盟合同、信用评级、保证金/加盟费、5方督导签字链与8项加盟审批材料；不做选址评估、搬迁测算或直营批量排期。

## 关键数字（stats.json实算）

- 结论：委员会{CNT["公司开业审批委员会审批"]}、大区总监{CNT["大区总监审批"]}、区域经理{CNT["区域经理审批"]}、暂缓{CNT["暂缓提交补件"]}、退回{CNT["退回重做"]}；合计{sum(CNT.values())}，闭合差{CLOSURE_DIFFS["result_count"]}。
- 判例：委员会=F-01/F-04；大区总监=F-02；区域经理=F-03；暂缓=F-05；退回=F-06。
- 门槛：42项判定通过{TOTAL_PASS}、未通过{TOTAL_FAIL}；每门槛通过{CRIT_PASS["K1加盟商资质合规"]}过1不过。
- 资质子项：{LICENSE_SUB_PASS}/{LICENSE_SUB_TOTAL}通过；F-06三项未过。
- 投资：{float(INV_TOTAL):.2f}元=7项分项合计；保证金{float(DEPOSIT_TOTAL):.2f}元、加盟费{float(FEE_TOTAL):.2f}元。
- K2：F-05保本率{STORES["F-05"]["be_rate"]*100:.6f}%>85%、回收期{STORES["F-05"]["recover_months"]:.2f}月>36月；其余5店双指标全过。
- 培训：计划{TRAIN_PLAN_TOTAL}、完成{TRAIN_DONE_TOTAL}课时；F-05完成率87.500000%、成绩76分。
- 形象物料签字材料：形象不达标{IMAGE_FAIL_TOTAL}项、物料缺口{MAT_GAP_TOTAL}、签字未签{SIGN_FAIL_TOTAL}方、材料缺失{DOC_MISSING_TOTAL}项。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_开业审批规则与门槛清单.xlsx、附件02_加盟店主数据与资质台账.xlsx、附件03_投资预算与培训考核台账.xlsx、附件04_形象物料与督导签字台账.xlsx、附件05_审批材料与层级判定矩阵.xlsx
- deliverables/：加盟店开业审批核验报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"freeze_date":FREEZE.isoformat(),"open_window":[OPEN_MIN.isoformat(),OPEN_MAX.isoformat()],
 "license_min_days":LICENSE_MIN_DAYS,"train_rate_min":TRAIN_RATE_MIN,"score_min":SCORE_MIN,
 "be_rate_max":BE_RATE_MAX,"recover_max_months":RECOVER_MAX_MONTHS,
 "tier_committee":TIER_COMMITTEE,"tier_director":TIER_DIRECTOR,
 "store_summary":{m["id"]:dict(franchisee=m["franchisee"],region=m["region"],invest=float(m["invest"]),deposit=float(m["deposit"]),franchise_fee=float(m["franchise_fee"]),be_rate=m["be_rate"],recover_months=m["recover_months"],train_rate=m["train_rate"],score=m["score"],criteria_pass_count=m["criteria_pass_count"],failed_criteria=m["failed_criteria"],result=m["result"],tier=m["tier"],owner=m["owner"],sla_days=m["sla_days"],due_date=m["due_date"].isoformat(),approval_path=m["approval_path"]) for m in MVALUES},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","results":stats["result_counts"],"criterion_pass_total":TOTAL_PASS,"invest_total":stats["invest_total"],"mat_gap_total":MAT_GAP_TOTAL},ensure_ascii=False))
