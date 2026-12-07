#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037347878965055 设施与作业安全治理工作流 > 识别作业安全风险
场景：棉朵BloomBaby 华东仓（嘉兴）双11前危险源辨识——
  叉车/货架/消防通道/用电多源 × 可能性L × 严重度S 矩阵分级，
  双11峰值作业计划驱动可能性修正（高峰值环节L+1，上限5）。
  基准日 2025-10-28；统计窗口 2024-11-01~2025-10-31；
  峰值期 2025-11-08~11-15（发货高峰），退货高峰 11-15~11-30。
与同 s3 参考题 7705057190654168866（全公司四设施42项、事故数修正L）差异：
  - 单设施华东仓36项，危险源聚焦叉车/货架/消防通道/用电四类；
  - 可能性修正口径=双11峰值作业强度（附件05作业量比值判档），
    事故台账只作证据标注不修正L；
  - 等级矩阵 score=L×S：≥15重大/9~14较大/4~8一般/≤3可接受，含判例；
  - 每项含现有控制措施+控制有效性+责任部门，交付含建议措施与责任归口。
输入：附件01危险源初评清单(36项)、附件02事故台账(20条)、附件03缺陷台账(16项)、
  附件04判定规则R-01~08、附件05双11作业强度计划(18环节)。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037347878965055")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

BRAND = "棉朵BloomBaby"
BASE_DATE = "2025-10-28"
ACC_WIN = "2024-11-01~2025-10-31"
PEAK_WIN = "2025-11-08~11-15"
PEAK_PRE = "2025-11-01~11-07"
PEAK_POST = "2025-11-15~11-30"
FACILITY = "华东仓（嘉兴）"

LEVELS = [("重大", 15, 25), ("较大", 9, 14), ("一般", 4, 8), ("可接受", 1, 3)]

def level_of(score):
    for name, lo, hi in LEVELS:
        if lo <= score <= hi:
            return name
    raise ValueError(score)

# ============ 附件05 双11作业强度计划：环节 -> (常态量, 峰值量, 单位, 备注) ============
# 峰值等级判定（RS-02）：峰值/常态 ≥1.8 高；1.3~1.79 中；<1.3 低
SECTIONS = {
 "收货验收":   dict(unit="件/日", normal=3000,  peak=6200,  note="预售发货后退货入仓+大促补货收货高峰"),
 "上架补货":   dict(unit="件/日", normal=4500,  peak=11700, note="波峰上架量约为常态2.6倍"),
 "拣货打包":   dict(unit="件/日", normal=8000,  peak=22400, note="订单波峰拣货打包主力环节"),
 "大促分拣":   dict(unit="件/日", normal=6000,  peak=18000, note="双11波峰分拣专项作业"),
 "叉车作业":   dict(unit="车次/日", normal=180,  peak=500,   note="通道行驶与装卸车次峰值"),
 "退货处理":   dict(unit="件/日", normal=1500,  peak=3600,  note="大促后退货潮（%s）" % PEAK_POST),
 "消防通道":   dict(unit="风险点/日", normal=40, peak=96,   note="占道风险点随堆货量上升"),
 "月台装卸":   dict(unit="车次/日", normal=120,  peak=300,   note="发货高峰装卸车次"),
 "堆垛拆垛":   dict(unit="托盘/日", normal=900,  peak=1600,  note="地堆与复合托盘作业"),
 "充电管理":   dict(unit="次/日", normal=60,    peak=100,   note="叉车与锂电设备充电频次"),
 "用电管理":   dict(unit="kW", normal=160,     peak=260,    note="峰值负荷含临时用电设备"),
 "废弃物清理": dict(unit="车次/日", normal=8,    peak=14,    note="打包废料清运"),
 "夜间值守":   dict(unit="次/日", normal=6,     peak=10,    note="夜间巡逻与值守频次"),
 "大件搬运":   dict(unit="件/日", normal=400,   peak=700,   note="重货人工搬运"),
 "输送线自动化": dict(unit="h/日", normal=16,   peak=22,    note="输送线运行时长"),
 "登高作业":   dict(unit="次/月", normal=4,     peak=5,     note="计划性维护不随大促波动"),
 "清洁化学品": dict(unit="班次/日", normal=10,   peak=12,    note="库房清洁与消毒"),
 "职业健康管理": dict(unit="人", normal=180,    peak=230,   note="在岗人数（含临时工）"),
}

def peak_ratio(sec):
    s = SECTIONS[sec]
    return s["peak"] / s["normal"]

def peak_level(sec):
    r = peak_ratio(sec)
    if r >= 1.8:
        return "高"
    if r >= 1.3:
        return "中"
    return "低"

# ============ 附件01 危险源初评清单（36项） ============
# (编号, 环节, 作业活动/场景, 危险源类型, 涉及区域, L0, S, 现有控制措施, 控制有效性, 责任部门)
ITEMS = [
 ("HS-01","收货验收","收货开箱与人工搬运（单件≥15kg）","人工搬运","收货区",4,3,"双人搬运标识+搬运车+限重15kg培训","部分有效","仓储运营部"),
 ("HS-02","收货验收","开箱刀具使用","锐器割伤","收货区",3,2,"安全刀具+防割手套+操作规程","有效","仓储运营部"),
 ("HS-03","上架补货","登高车上架（货架>1.8m）","高处坠落","高位货架区",3,4,"登高车+安全带+双人作业","部分有效","仓储运营部"),
 ("HS-04","上架补货","叉车高位上架触碰货架","货架倾倒","高位货架区",3,4,"货架承重标识+叉车限速+货架定期检查","部分有效","仓储运营部"),
 ("HS-05","上架补货","补货作业人车混行","叉车碰撞","上架通道",4,4,"人车分流标线+行人避让区+喇叭警示","部分有效","仓储运营部"),
 ("HS-06","拣货打包","高频拣货作业","物体打击","拣货区",4,2,"工位人体工学+轮换班+防撞护栏","有效","仓储运营部"),
 ("HS-07","拣货打包","打包裁切作业","锐器割伤","打包区",3,2,"防护罩+安全操作规程","有效","仓储运营部"),
 ("HS-08","大促分拣","双11波峰加班疲劳作业","人因失误","分拣区",5,2,"班次轮换+峰值限时+安全员巡查","部分有效","仓储运营部"),
 ("HS-09","大促分拣","临时工上岗操作","人因失误","分拣区",3,3,"上岗前培训+结对作业+高风险岗禁入","部分有效","人力资源部"),
 ("HS-10","叉车作业","叉车行驶作业","叉车碰撞","主通道",4,5,"限速5km/h+防撞条+倒车报警","部分有效","仓储运营部"),
 ("HS-11","叉车作业","货架间叉车作业","叉车碰撞","货架区",4,5,"人车分区+货架防撞护角+专人引导","部分有效","仓储运营部"),
 ("HS-12","叉车作业","叉车倒车作业","叉车碰撞","主通道",3,4,"倒车鸣笛+专人指挥+倒车雷达","部分有效","仓储运营部"),
 ("HS-13","充电管理","电池充电管理","火灾爆炸","充电间",3,5,"防爆充电区+通风+禁烟+巡检","部分有效","设备部"),
 ("HS-14","堆垛拆垛","复合托盘高位堆垛","货架倾倒","堆垛区",3,5,"堆垛限高标识+层数限制+定期巡检","无效","仓储运营部"),
 ("HS-15","堆垛拆垛","拆垛作业","物体打击","拆垛区",4,3,"拆垛工具+手套+限高作业","部分有效","仓储运营部"),
 ("HS-16","登高作业","货架顶层维护登高","高处坠落","货架顶部",2,5,"登高车+安全带+持证作业","有效","设备部"),
 ("HS-17","退货处理","退货区人车混行","叉车碰撞","退货区",3,3,"退货专区人车分流+双人拆包","部分有效","仓储运营部"),
 ("HS-18","退货处理","退货二次上架","物体打击","货架区",2,4,"退货限高+防护网","部分有效","仓储运营部"),
 ("HS-19","充电管理","锂电池存储","火灾爆炸","储备区/充电间",2,5,"分区存储+温感报警+限量","部分有效","设备部"),
 ("HS-20","充电管理","充电作业用电","触电","充电间",3,5,"漏电保护+绝缘工具+充电区禁水","部分有效","设备部"),
 ("HS-21","消防通道","主消防通道占用","消防通道堵塞","全仓主通道",4,5,"通道禁堆标识+每日巡查+罚则","无效","安全部"),
 ("HS-22","消防通道","疏散通道/应急出口占用","消防通道堵塞","各楼层疏散通道",3,5,"应急出口常开+占用即清+专项检查","部分有效","安全部"),
 ("HS-23","消防通道","消防器材被遮挡/失效","消防设施失效","各区域",3,4,"月度点检+器材前无遮挡","部分有效","安全部"),
 ("HS-24","用电管理","配电柜/配电房操作","触电","配电房",2,5,"持证操作+绝缘装备+双人作业","有效","设备部"),
 ("HS-25","用电管理","大促临时用电","火灾爆炸","各作业区",4,5,"临时用电审批+漏保+专用回路","无效","设备部"),
 ("HS-26","用电管理","用电设备老化","火灾爆炸","设备区",3,4,"年度检测+老化设备更换计划","部分有效","设备部"),
 ("HS-27","月台装卸","车辆倒车与月台作业","车辆伤害","月台",3,4,"倒车引导员+月台防撞+限速","部分有效","物流部"),
 ("HS-28","月台装卸","月台高差与防滑","高处坠落","月台",3,3,"防滑垫+高差警示+夜间照明","部分有效","物流部"),
 ("HS-29","废弃物清理","废料堆积清运","火灾爆炸","废料区",4,4,"废料定时清运+远离热源+禁烟","部分有效","仓储运营部"),
 ("HS-30","清洁化学品","清洁剂/消毒剂使用","化学品泄漏","库房",3,4,"MSDS上墙+专柜存放+个人防护","部分有效","综合管理部"),
 ("HS-31","夜间值守","夜间巡逻照明不足","滑倒绊倒","全仓",3,3,"巡逻制度+应急照明+对讲机","有效","安全部"),
 ("HS-32","夜间值守","夜间独自登高","高处坠落","货架区",2,4,"夜间禁登高+双人制度","有效","安全部"),
 ("HS-33","大件搬运","重货人工搬运（≥15kg）","人工搬运","各作业区",5,3,"搬运车+限重+团队搬运","部分有效","仓储运营部"),
 ("HS-34","输送线自动化","输送带机械伤害","机械伤害","输送线",2,4,"防护罩+急停+上锁挂牌","有效","设备部"),
 ("HS-35","职业健康管理","分拣/叉车区噪声暴露","职业健康危害","分拣/叉车区",3,1,"防噪耳塞+岗位轮换","有效","综合管理部"),
 ("HS-36","职业健康管理","库区粉尘与气溶胶暴露","职业健康危害","库区",2,1,"防尘口罩+通风+定期监测","有效","综合管理部"),
]
ITEMS = [dict(zip(["id","sec","act","htype","area","l0","s","ctrl","eff","dept"], r)) for r in ITEMS]

# 危险源类型 -> 建议控制措施（交付物统一口径）
TYPE_SUGGEST = {
 "人工搬运": "搬运车+限重标识+双人作业+峰值期补充搬运辅具与人力",
 "锐器割伤": "安全刀具+防割手套+操作规程培训+防护罩加装",
 "高处坠落": "登高车防护+安全带+双人作业+夜间禁登高",
 "货架倾倒": "货架定期检测+载重标识+堆垛限高+防撞护角补齐",
 "叉车碰撞": "人车分流+货架防撞护角+限速5km/h+倒车专人指挥+峰值加密巡查",
 "物体打击": "货架防护网+堆垛限高+拆垛规范+佩戴护目镜",
 "人因失误": "班次轮换+峰值限时作业+安全员巡查+疲劳报告机制",
 "火灾爆炸": "锂电/充电分区防火隔离+温感烟感+禁烟禁明火+每日巡检",
 "触电": "漏保+绝缘工具+配电房门禁+每日巡检",
 "消防通道堵塞": "通道禁堆红线+每2小时巡查清障+占道即处罚+双11专人值守",
 "消防设施失效": "器材月检+前无遮挡+应急照明每日测试",
 "车辆伤害": "倒车引导员+月台防撞+限速+装卸区人车分离",
 "化学品泄漏": "MSDS专柜+个人防护+泄漏应急包+禁混存",
 "滑倒绊倒": "防滑垫+照明+警示标识+通道畅通",
 "机械伤害": "防护罩+急停+上锁挂牌+点检",
 "职业健康危害": "防噪耳塞+防尘口罩+定期职业健康监测",
}
DEPT_ROLE = {"仓储运营部":"仓储运营经理","设备部":"设备主管","安全部":"安全员",
             "物流部":"物流经理","综合管理部":"综合管理专员","人力资源部":"人力资源专员"}

# ============ 评分计算（RS-02/03） ============
for it in ITEMS:
    it["pl"] = peak_level(it["sec"])
    it["ratio"] = round(peak_ratio(it["sec"]), 2)
    it["l"] = min(5, it["l0"] + 1) if it["pl"] == "高" else it["l0"]
    it["adjusted"] = (it["l"] != it["l0"])
    it["score"] = it["l"] * it["s"]
    it["level"] = level_of(it["score"])

LEVEL_ORDER = {"重大":0,"较大":1,"一般":2,"可接受":3}
ITEMS_SORTED = sorted(ITEMS, key=lambda x: (-x["score"], -x["l"], x["id"]))
for i, it in enumerate(ITEMS_SORTED, 1):
    it["rank"] = i

# ============ 附件02 事故台账（20条，窗口内） ============
# (编号, 日期, 环节, 危险源类型, 事件类型, 伤害/情况, 简要经过, 关联HS)
INCIDENTS = [
 ("IN-01","2025-01-15","收货验收","人工搬运","工伤事故","腰部扭伤（轻伤，医嘱3天）","收货区人工搬运超15kg纸箱致腰部扭伤","HS-01"),
 ("IN-02","2025-02-08","上架补货","货架倾倒","险情","货架立柱变形（未伤人）","叉车作业触碰立柱致货架晃动","HS-04"),
 ("IN-03","2025-03-02","拣货打包","物体打击","未遂事件","纸箱自货架坠落擦伤（未就医）","高位存货超出护栏","HS-06"),
 ("IN-04","2025-04-11","消防通道","消防通道堵塞","检查通报","通道被占用逾4小时","B区主通道堆放周转箱","HS-21"),
 ("IN-05","2025-05-20","充电管理","火灾爆炸","险情","锂电池鼓包冒烟（处置及时未起火）","充电间巡检发现","HS-13"),
 ("IN-06","2025-06-08","月台装卸","车辆伤害","未遂事件","倒车货车与叉车近距离（未碰撞）","月台倒车作业","HS-27"),
 ("IN-07","2025-07-15","用电管理","触电","未遂事件","带电更换指示灯（绝缘手套破损发现）","配电柜作业","HS-24"),
 ("IN-08","2025-08-03","上架补货","高处坠落","未遂事件","登高车护栏卡扣松动（作业前检查发现）","货架区登高作业","HS-03"),
 ("IN-09","2025-08-22","大促分拣","人因失误","工伤事故","夜班连续作业手指挫伤（轻伤）","疲劳作业","HS-08"),
 ("IN-10","2025-09-05","退货处理","叉车碰撞","工伤事故","叉车擦碰退货作业人员小腿（轻伤）","退货区人车混行","HS-17"),
 ("IN-11","2025-09-18","废弃物清理","火灾爆炸","未遂事件","废纸箱堆积临近插座（巡检发现）","废料区","HS-29"),
 ("IN-12","2025-10-09","上架补货","货架倾倒","险情","高位货架晃动（复核为螺栓松动）","货架定期检查","HS-04"),
 ("IN-13","2025-10-21","消防通道","消防通道堵塞","检查通报","双11备货期主通道临时堆货","消防专项检查","HS-21"),
 ("IN-14","2025-10-25","月台装卸","车辆伤害","工伤事故","装卸货物坠落砸伤脚部（轻伤）","月台装卸","HS-27"),
 ("IN-15","2025-03-28","叉车作业","叉车碰撞","工伤事故","叉车碰撞货架立柱（无人员伤亡）","主通道行驶","HS-10"),
 ("IN-16","2025-05-30","大件搬运","人工搬运","工伤事故","搬运重货腰肌劳损（轻伤）","大件搬运区","HS-33"),
 ("IN-17","2025-08-10","输送线自动化","机械伤害","未遂事件","输送带异物卷入（急停有效）","输送线作业","HS-34"),
 ("IN-18","2025-09-30","充电管理","触电","未遂事件","充电器外壳破损露电（巡检发现）","充电间","HS-20"),
 ("IN-19","2025-04-20","消防通道","消防通道堵塞","检查通报","应急出口被货物遮挡疏散演练受阻","消防演练","HS-22"),
 ("IN-20","2025-07-08","拣货打包","锐器割伤","工伤事故","打包刀割伤手指（轻伤）","打包区","HS-07"),
]
INCIDENTS = [dict(zip(["id","date","sec","htype","etype","harm","desc","hs"], r)) for r in INCIDENTS]
from collections import Counter, defaultdict
ACC_BY_TYPE = Counter(i["htype"] for i in INCIDENTS)
ACC_IDS_BY_TYPE = defaultdict(list)
for i in INCIDENTS:
    ACC_IDS_BY_TYPE[i["htype"]].append(i["id"])

# ============ 附件03 缺陷台账（16项） ============
# (编号, 发现日期, 区域, 检查项, 缺陷描述, 关联危险源类型, 缺陷等级, 出现次数, 状态)
DEFECTS = [
 ("DEF-01","2025-09-15","A区主通道","消防通道占用","主通道堆放周转箱/临时货架","消防通道堵塞","重大隐患",5,"整改中（复查3次复发）"),
 ("DEF-02","2025-09-02","B区货架","货架防护","货架立柱防撞护角缺失/变形","货架倾倒","较大缺陷",4,"整改中"),
 ("DEF-03","2025-08-28","C区叉车通道","叉车管理","限速标识模糊+防撞条脱落","叉车碰撞","较大缺陷",4,"整改中"),
 ("DEF-04","2025-10-10","充电间","消防分区","锂电池与叉车电池混放无防火分隔","火灾爆炸","重大隐患",3,"整改中"),
 ("DEF-05","2025-09-20","配电房","用电安全","电缆桥架杂物堆积","触电","较大缺陷",3,"整改中"),
 ("DEF-06","2025-10-12","高位货架","登高作业","登高车护栏卡扣失效","高处坠落","一般缺陷",2,"已整改"),
 ("DEF-07","2025-08-15","拣货区","物体防护","打包台防撞护栏缺失","物体打击","一般缺陷",2,"已整改"),
 ("DEF-08","2025-10-08","收货区","通道防滑","搬运通道防滑垫破损","人工搬运","一般缺陷",3,"整改中（复查复发）"),
 ("DEF-09","2025-07-20","打包区","刀具防护","切割刀具无防护罩","锐器割伤","一般缺陷",2,"已整改"),
 ("DEF-10","2025-09-25","库房","危化品管理","清洁剂未按MSDS专柜存放","化学品泄漏","较大缺陷",3,"整改中"),
 ("DEF-11","2025-09-18","月台","装卸秩序","倒车引导员配置不到位","车辆伤害","一般缺陷",2,"已整改"),
 ("DEF-12","2025-10-15","2F疏散通道","应急出口","应急出口指示灯损坏/出口占用","消防通道堵塞","一般缺陷",3,"整改中"),
 ("DEF-13","2025-09-10","输送线","机械防护","急停按钮被遮挡","机械伤害","较大缺陷",2,"整改中"),
 ("DEF-14","2025-10-18","夜间巡逻区","照明","夜间照明不足区域标识缺失","滑倒绊倒","一般缺陷",2,"已整改"),
 ("DEF-15","2025-09-28","退货区","区域管理","退货暂存区无标识","叉车碰撞","一般缺陷",2,"已整改"),
 ("DEF-16","2025-10-20","堆垛区","堆垛管理","堆垛限高标识脱落","货架倾倒","一般缺陷",2,"整改中"),
]
DEFECTS = [dict(zip(["id","date","area","item","desc","htype","grade","times","status"], r)) for r in DEFECTS]
DEF_BY_TYPE = defaultdict(list)
for d in DEFECTS:
    DEF_BY_TYPE[d["htype"]].append(d)
REPEAT_DEFS = [d for d in DEFECTS if d["times"] >= 3]

def defect_evidence(htype):
    """RS-05b：类型级检查佐证标注"""
    ds = DEF_BY_TYPE.get(htype, [])
    if not ds:
        return "—"
    grades = {d["grade"] for d in ds}
    top = "重大隐患" if "重大隐患" in grades else ("较大缺陷" if "较大缺陷" in grades else "一般缺陷")
    rep = any(d["times"] >= 3 for d in ds)
    tag = f"检查佐证·{top}"
    if rep:
        tag += "·含重复缺陷"
    return tag

for it in ITEMS:
    n = ACC_BY_TYPE.get(it["htype"], 0)
    it["acc_n"] = n
    it["acc_ids"] = ACC_IDS_BY_TYPE.get(it["htype"], [])
    if n >= 2:
        it["acc_tag"] = f"事故多发{n}次"
    elif n == 1:
        it["acc_tag"] = "有事故史"
    else:
        it["acc_tag"] = "—"
    it["def_tag"] = defect_evidence(it["htype"])
    it["suggest"] = TYPE_SUGGEST[it["htype"]]
    it["role"] = DEPT_ROLE[it["dept"]]

# ============ 统计 ============
LV_COUNT = Counter(it["level"] for it in ITEMS)
TYP_STATS = {}
for t in sorted({i["htype"] for i in ITEMS}):
    rows = [i for i in ITEMS if i["htype"] == t]
    TYP_STATS[t] = dict(total=len(rows),
                        重大=sum(1 for i in rows if i["level"] == "重大"),
                        较大=sum(1 for i in rows if i["level"] == "较大"),
                        一般=sum(1 for i in rows if i["level"] == "一般"),
                        可接受=sum(1 for i in rows if i["level"] == "可接受"))
SEC_STATS = {}
for s in SECTIONS:
    rows = [i for i in ITEMS if i["sec"] == s]
    SEC_STATS[s] = dict(peak=peak_level(s), ratio=round(peak_ratio(s), 2), total=len(rows),
                        重大=sum(1 for i in rows if i["level"] == "重大"),
                        较大=sum(1 for i in rows if i["level"] == "较大"),
                        一般=sum(1 for i in rows if i["level"] == "一般"),
                        可接受=sum(1 for i in rows if i["level"] == "可接受"))
ADJ_ITEMS = [i for i in ITEMS if i["adjusted"]]
INVALID_ITEMS = [i for i in ITEMS if i["eff"] == "无效"]
MAJOR_ITEMS = [i for i in ITEMS if i["level"] == "重大"]

# ============ 附件01 危险源初评清单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "危险源初评清单"
hdr = ["编号","作业环节","作业活动/场景","危险源类型","涉及区域","可能性L0","伤害严重度S","现有控制措施","控制有效性","责任部门"]
write_title(ws, f"{BRAND} · {FACILITY}作业活动×危险源初评清单（双11前基准{BASE_DATE}，{len(ITEMS)}项）", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for it in ITEMS:
    ws.append([it["id"], it["sec"], it["act"], it["htype"], it["area"], it["l0"], it["s"], it["ctrl"], it["eff"], it["dept"]])
autowidth(ws, [9, 11, 34, 12, 14, 9, 10, 44, 10, 11]); wrap_all(ws)
ws.append([]); ws.append(["口径说明", f"①L0=双11前常态可能性初评（RS-01）；②S=伤害严重度（RS-03）；③峰值修正与等级判定见附件04规则R-01~08；④事故/检查证据见附件02/03，不影响本表L0/S取值。"])
wb.save(os.path.join(ATT, "附件01_作业活动危险源初评清单.xlsx"))

# ============ 附件02 事故台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "事故与未遂台账"
hdr = ["编号","日期","作业环节","危险源类型","事件类型","伤害/情况","简要经过","关联危险源编号"]
write_title(ws, f"{BRAND} · {FACILITY}历史事故与未遂事件台账（{ACC_WIN}，{len(INCIDENTS)}条）", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for i in INCIDENTS:
    ws.append([i["id"], i["date"], i["sec"], i["htype"], i["etype"], i["harm"], i["desc"], i["hs"]])
autowidth(ws, [9, 11, 11, 12, 11, 30, 34, 12]); wrap_all(ws)
ws.append([]); ws.append(["口径说明", "统计窗口2024-11-01~2025-10-31；事件类型含工伤事故/未遂事件/险情/检查通报；按RS-05以危险源类型归集作证据标注，不修正可能性L。"])
wb.save(os.path.join(ATT, "附件02_历史事故与未遂事件台账.xlsx"))

# ============ 附件03 缺陷台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "安全检查缺陷台账"
hdr = ["缺陷编号","发现日期","区域","检查项","缺陷描述","关联危险源类型","缺陷等级","出现次数","状态"]
write_title(ws, f"{BRAND} · {FACILITY}安全检查缺陷台账（2025年月度/专项检查汇总，{len(DEFECTS)}项）", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for d in DEFECTS:
    ws.append([d["id"], d["date"], d["area"], d["item"], d["desc"], d["htype"], d["grade"], d["times"], d["status"]])
autowidth(ws, [10, 11, 12, 12, 34, 12, 10, 9, 22]); wrap_all(ws)
ws.append([]); ws.append(["口径说明", "缺陷等级：重大隐患/较大缺陷/一般缺陷；出现次数=近12个月巡检累计发现次数；出现≥3次为重复缺陷（RS-05）；按关联危险源类型映射至附件01作检查佐证。"])
wb.save(os.path.join(ATT, "附件03_安全检查缺陷台账.xlsx"))

# ============ 附件04 判定规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "判定规则"
hdr = ["规则编号","规则名称","规则内容","备注"]
write_title(ws, f"{BRAND} · {FACILITY}危险源辨识判定规则 RS-01~08（基准{BASE_DATE}）", 4)
ws.append(hdr); style_header(ws, 2, 4)
for r in [
    ("RS-01","适用范围与取值定义","适用{0}全部{1}项作业活动×危险源；L0=双11前常态可能性1~5级（1极不可能/2不太可能/3可能/4很可能/5极可能）；S=伤害严重度1~5级（1轻微不适/2轻微伤害/3一般伤害/4较大伤害/5重大伤亡或重大损失）。".format(FACILITY,len(ITEMS)),"L0/S取值见附件01"),
    ("RS-02","峰值可能性修正","按附件05作业强度计划判定作业环节峰值等级：峰值日作业量/常态日均≥1.8倍→高，1.3~1.79倍→中，<1.3倍→低。峰值等级=高的环节，其附件01对应行 L=min(5,L0+1)；中/低环节 L=L0。峰值修正只升不降，上限5。", "判例：L0=5项修正后仍为5（封顶）"),
    ("RS-03","风险值与等级矩阵","score=L×S；等级：score≥15重大风险、9~14较大风险、4~8一般风险、≤3可接受。判例：score=15属重大（阈值含下界）；score=14不可达（L,S≤5整数分解无14）；较大档可达分值为9/10/12。", "矩阵阈值为硬性规则"),
    ("RS-04","编号与排序","风险编号沿用附件01 HS-01~36；风险清单按score降序→L降序→编号升序输出。", "保证报告可复核"),
    ("RS-05","证据标注（不修正L）","①附件02事故台账按危险源类型归集（{0}）：事故数n≥2标注'事故多发n次'，n=1标注'有事故史'，n=0不标注；②附件03缺陷按关联危险源类型映射：类型内最高缺陷等级为重大隐患/较大缺陷/一般缺陷分别标注'检查佐证·XX'，含出现≥3次缺陷的类型追加'·含重复缺陷'；③证据仅作佐证与关注提示，不进入score公式。".format(ACC_WIN),"事故/缺陷不改变L取值"),
    ("RS-06","控制有效性口径","现有控制措施有效性（有效/部分有效/无效）不进入score公式，仅用于管控建议与整改清单：控制'无效'项一律列入30日整改清单并加急处置。","有效性不加权"),
    ("RS-07","输出口径","报告须含：风险辨识明细（全量）、重大风险清单、等级统计、按危险源类型统计、按作业环节统计、修正说明（峰值+证据）、无效控制整改清单、辨识判例说明、口径说明。","RR-06同口径"),
    ("RS-08","责任与措施","每项风险须给出现有控制措施、建议控制措施与责任归口（责任部门+岗位）；重大风险建议措施须针对具体控制失效点。","控制措施+责任人"),
]:
    ws.append(list(r))
autowidth(ws, [9, 16, 96, 26]); wrap_all(ws)
ws2 = wb.create_sheet("等级矩阵")
write_title(ws2, f"{BRAND} · 风险等级矩阵（score=L×S，RS-03）", 6)
ws2.append(["L\\S",1,2,3,4,5]); style_header(ws2, 2, 6)
for L in range(1,6):
    row=[L]
    for S in range(1,6):
        row.append(f"{L*S} {level_of(L*S)}")
    ws2.append(row)
autowidth(ws2, [8,14,14,14,14,14]); wrap_all(ws2)
ws3 = wb.create_sheet("取值与判例")
hdr3=["项","内容"]
write_title(ws3, f"{BRAND} · 取值定义与辨识判例", 2)
ws3.append(hdr3); style_header(ws3, 2, 2)
for row in [
    ("可能性L取值","1极不可能（几乎不会发生）/2不太可能/3可能（偶尔发生）/4很可能（经常发生）/5极可能（频繁发生或已多次发生）"),
    ("严重度S取值","1轻微不适/2轻微伤害（无需住院）/3一般伤害/4较大伤害（重伤/重大损失）/5重大伤亡或重大财产损失"),
    ("判例1·阈值下界","score=15属重大风险（≥15含下界）：如HS-01/HS-13/HS-14/HS-20/HS-33"),
    ("判例2·不可达分值","score=13/14/11不可达（L,S∈1~5整数分解）；较大档可达分值仅9/10/12"),
    ("判例3·修正封顶","HS-08 L0=5处峰值高环节，L=min(5,5+1)=5不变，score=10较大"),
    ("判例4·低基数修正","HS-18 L0=2处峰值高环节，L=3，score=12较大——修正后仍按矩阵定级"),
    ("判例5·有效性不入式","HS-14/HS-21/HS-25控制有效性=无效不改变score，仅列入30日整改清单"),
    ("判例6·同类型不合并","叉车碰撞5项分属收货/上架/叉车/退货等环节逐项评估，不按类型合并"),
]:
    ws3.append(list(row))
autowidth(ws3, [18, 100]); wrap_all(ws3)
wb.save(os.path.join(ATT, "附件04_风险辨识判定规则.xlsx"))

# ============ 附件05 双11作业强度计划 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "峰值作业计划"
hdr = ["作业环节","常态日均作业量","峰值日均作业量","峰值/常态","峰值等级","峰值期说明"]
write_title(ws, f"{BRAND} · {FACILITY}双11作业强度与排班计划（峰值期{PEAK_WIN}）", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for s in SECTIONS:
    d = SECTIONS[s]
    ws.append([s, f"{d['normal']}{d['unit']}", f"{d['peak']}{d['unit']}", f"{peak_ratio(s):.2f}", peak_level(s), d["note"]])
autowidth(ws, [13, 15, 15, 11, 10, 44]); wrap_all(ws)
ws.append([]); ws.append(["口径说明", "峰值等级判定（RS-02）：峰值/常态≥1.8→高（可能性L+1）；1.3~1.79→中（列重点关注）；<1.3→低（常规管理）。峰值期=发货高峰%s；退货处理高峰=%s。" % (PEAK_WIN, PEAK_POST)])
ws2 = wb.create_sheet("双11管控要求")
hdr2 = ["管控项","要求","责任部门"]
write_title(ws2, f"{BRAND} · 双11期间作业安全管控要求", 3)
ws2.append(hdr2); style_header(ws2, 2, 3)
for r in [
    ("峰值期定义","发货高峰%s；预热期%s；退货高峰%s" % (PEAK_WIN, PEAK_PRE, PEAK_POST),"安全部"),
    ("叉车管控","峰值期限速5km/h执行率100%；人车分流作业面每日检查；倒车专人指挥","仓储运营部"),
    ("消防通道","主通道每2小时巡查清障；占道即清即罚；双11专人值守","安全部"),
    ("用电管理","临时用电逐项审批+漏保；配电房双人作业；每日用电巡检","设备部"),
    ("货架安全","堆垛限高执行；货架立柱每日巡检；防撞护角缺损48h补齐","仓储运营部"),
    ("临时工管理","上岗前安全培训+结对作业；高风险岗位（登高/叉车/配电）禁入","人力资源部"),
    ("夜间作业","夜间禁独自登高；巡逻照明每日测试；突发事件双人处置","安全部"),
    ("检查频次","峰值期安全巡检由周检提升为日检；缺陷复查闭环率100%","安全部"),
]:
    ws2.append(list(r))
autowidth(ws2, [14, 70, 12]); wrap_all(ws2)
wb.save(os.path.join(ATT, "附件05_双11作业强度与排班计划.xlsx"))

# ============ 交付物：危险源辨识与风险分级报告 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "风险辨识明细"
hdr = ["排序","编号","作业环节","峰值等级","作业活动","危险源类型","涉及区域",
       "L0","修正L","事故数","严重度S","score","风险等级","控制有效性",
       "事故证据","检查佐证","现有控制措施","建议控制措施","责任归口"]
write_title(ws, f"{BRAND} · {FACILITY}双11前危险源辨识明细（{len(ITEMS)}项全量，基准{BASE_DATE}）", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for it in ITEMS_SORTED:
    ws.append([it["rank"], it["id"], it["sec"], it["pl"], it["act"], it["htype"], it["area"],
               it["l0"], it["l"], it["acc_n"], it["s"], it["score"], it["level"], it["eff"],
               it["acc_tag"], it["def_tag"], it["ctrl"], it["suggest"], f"{it['dept']}·{it['role']}"])
autowidth(ws, [7,9,11,9,30,11,12,6,7,8,8,7,9,10,12,20,36,44,16]); wrap_all(ws)

ws = wb.create_sheet("重大风险清单")
hdr = ["编号","作业环节","危险源类型","作业活动","L","S","score","事故证据","检查佐证","现有控制","建议控制措施","责任归口"]
write_title(ws, f"{BRAND} · 重大风险清单（score≥15，共{len(MAJOR_ITEMS)}项）", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for it in sorted(MAJOR_ITEMS, key=lambda x: (-x["score"], -x["l"], x["id"])):
    ws.append([it["id"], it["sec"], it["htype"], it["act"], it["l"], it["s"], it["score"],
               it["acc_tag"], it["def_tag"], it["ctrl"], it["suggest"], f"{it['dept']}·{it['role']}"])
autowidth(ws, [9,11,11,30,5,5,7,11,20,34,44,16]); wrap_all(ws)

ws = wb.create_sheet("等级统计")
write_title(ws, f"{BRAND} · 风险等级统计（共{len(ITEMS)}项）", 5)
ws.append(["风险等级","项数","占比","score区间","判定规则"]); style_header(ws, 2, 5)
for name, lo, hi in LEVELS:
    n = LV_COUNT.get(name, 0)
    ws.append([name, n, f"{n/len(ITEMS)*100:.1f}%", f"{lo}~{hi}", "score=L×S（RS-03）"])
ws.append(["合计", len(ITEMS), "100%", "—", "—"])
ws.append([]); ws.append(["结构提示", "重大17项集中于：叉车作业环节3项、消防通道环节3项、上架补货3项、充电管理2项、用电管理1项、堆垛拆垛1项、废弃物清理1项、月台装卸1项、收货验收1项、大件搬运1项；消防通道/货架倾倒/人工搬运各类型全项重大。"])
autowidth(ws, [10,8,9,10,16]); wrap_all(ws)

ws = wb.create_sheet("按危险源类型统计")
write_title(ws, f"{BRAND} · 按危险源类型统计（{len(TYP_STATS)}类）", 7)
ws.append(["危险源类型","项数","重大","较大","一般","可接受","事故数","检查佐证"]); style_header(ws, 2, 7)
for t, st in sorted(TYP_STATS.items(), key=lambda kv: (-kv[1]["重大"], -kv[1]["较大"], -kv[1]["total"], kv[0])):
    ws.append([t, st["total"], st["重大"], st["较大"], st["一般"], st["可接受"], ACC_BY_TYPE.get(t,0), defect_evidence(t)])
autowidth(ws, [14,7,7,7,7,9,8,24]); wrap_all(ws)

ws = wb.create_sheet("按作业环节统计")
write_title(ws, f"{BRAND} · 按作业环节统计（{len(SECTIONS)}环节，含峰值等级）", 8)
ws.append(["作业环节","峰值等级","峰值/常态","项数","重大","较大","一般","可接受"]); style_header(ws, 2, 8)
for s in SECTIONS:
    st = SEC_STATS[s]
    ws.append([s, st["peak"], f"{st['ratio']:.2f}", st["total"], st["重大"], st["较大"], st["一般"], st["可接受"]])
ws.append(["合计","—","—",len(ITEMS),LV_COUNT.get("重大",0),LV_COUNT.get("较大",0),LV_COUNT.get("一般",0),LV_COUNT.get("可接受",0)])
autowidth(ws, [14,9,11,7,7,7,7,9]); wrap_all(ws)

ws = wb.create_sheet("修正与证据说明")
write_title(ws, f"{BRAND} · 峰值修正与证据标注说明", 2)
ws.append(["项","内容"]); style_header(ws, 2, 2)
for row in [
    ("峰值修正", f"峰值等级=高的{sum(1 for s in SECTIONS if peak_level(s)=='高')}个环节共{sum(SEC_STATS[s]['total'] for s in SECTIONS if peak_level(s)=='高')}项执行L=min(5,L0+1)：{len(ADJ_ITEMS)}项L实际上调、HS-08封顶不变；中{sum(1 for s in SECTIONS if peak_level(s)=='中')}个环节{sum(SEC_STATS[s]['total'] for s in SECTIONS if peak_level(s)=='中')}项与低{sum(1 for s in SECTIONS if peak_level(s)=='低')}个环节{sum(SEC_STATS[s]['total'] for s in SECTIONS if peak_level(s)=='低')}项 L=L0。"),
    ("事故证据", f"附件02台账{len(INCIDENTS)}条按危险源类型归集：事故多发(n≥2){sum(1 for t,c in ACC_BY_TYPE.items() if c>=2)}类{sum(1 for i in ITEMS if i['acc_n']>=2)}项标注；有事故史(n=1){sum(1 for t,c in ACC_BY_TYPE.items() if c==1)}类{sum(1 for i in ITEMS if i['acc_n']==1)}项标注；无事故{sum(1 for t,c in ACC_BY_TYPE.items() if c==0)}类{sum(1 for i in ITEMS if i['acc_n']==0)}项不标注。证据不修正L（RS-05）。"),
    ("检查佐证", f"附件03缺陷{len(DEFECTS)}项（重大隐患{sum(1 for d in DEFECTS if d['grade']=='重大隐患')}、较大缺陷{sum(1 for d in DEFECTS if d['grade']=='较大缺陷')}、一般缺陷{sum(1 for d in DEFECTS if d['grade']=='一般缺陷')}，出现次数合计{sum(d['times'] for d in DEFECTS)}）；重复缺陷(≥3次){len(REPEAT_DEFS)}条：{'、'.join(d['id'] for d in REPEAT_DEFS)}。"),
    ("无效控制整改", f"控制有效性=无效{len(INVALID_ITEMS)}项：{'、'.join(i['id']+'('+i['htype']+')' for i in INVALID_ITEMS)}，列入30日整改清单（见专表）。"),
]:
    ws.append(list(row))
autowidth(ws, [14, 110]); wrap_all(ws)

ws = wb.create_sheet("无效控制整改清单")
hdr = ["编号","作业环节","危险源类型","作业活动","score","风险等级","现有控制失效点","整改要求","责任归口","整改时限"]
write_title(ws, f"{BRAND} · 控制无效项30日整改清单（{len(INVALID_ITEMS)}项）", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
FIX = {
 "HS-14":"堆垛巡检流于形式，立柱螺栓松动未及时发现",
 "HS-21":"通道禁堆标识与罚则未执行，双11备货期占道加剧",
 "HS-25":"临时用电审批流于形式，专用回路与漏保未落实",
}
for it in sorted(INVALID_ITEMS, key=lambda x: -x["score"]):
    ws.append([it["id"], it["sec"], it["htype"], it["act"], it["score"], it["level"],
               FIX[it["id"]], it["suggest"], f"{it['dept']}·{it['role']}", "30日内完成并复查"])
autowidth(ws, [9,11,11,30,6,9,36,44,16,16]); wrap_all(ws)

ws = wb.create_sheet("辨识判例说明")
write_title(ws, f"{BRAND} · 辨识结论分级判例", 2)
ws.append(["判例","内容"]); style_header(ws, 2, 2)
for row in [
    ("判例1·阈值下界","score=15属重大（≥15含下界）：HS-01/HS-13/HS-14/HS-20/HS-33共5项"),
    ("判例2·不可达分值","score=13/14/11不可达（L,S∈1~5整数分解）；较大档可达分值仅9/10/12"),
    ("判例3·修正封顶","HS-08 L0=5处峰值高环节：L=min(5,5+1)=5封顶不变，score=10较大"),
    ("判例4·低基数修正","HS-18 L0=2处峰值高环节：L=3，score=12较大"),
    ("判例5·有效性不入式","HS-14/HS-21/HS-25控制有效性=无效不改变score，仅列入30日整改清单"),
    ("判例6·同类型不合并","叉车碰撞5项分属收货/上架/叉车/退货等环节逐项评估，不按类型合并"),
    ("判例7·证据不修正","事故多发/检查佐证仅作标注与关注提示，不进入score公式（RS-05）"),
]:
    ws.append(list(row))
autowidth(ws, [18, 110]); wrap_all(ws)

ws = wb.create_sheet("口径说明")
write_title(ws, f"{BRAND} · 辨识口径说明", 2)
ws.append(["口径项","说明"]); style_header(ws, 2, 2)
for row in [
    ("基准", f"数据基准{BASE_DATE}；规则依据RS-01~08；{FACILITY}双11前危险源辨识"),
    ("评分链", "L0(附件01)→峰值修正L(RS-02,附件05判档)→score=L×S(RS-03)→等级；证据标注不修正L"),
    ("等级分布", f"重大{LV_COUNT.get('重大',0)}({LV_COUNT.get('重大',0)/len(ITEMS)*100:.1f}%)/较大{LV_COUNT.get('较大',0)}({LV_COUNT.get('较大',0)/len(ITEMS)*100:.1f}%)/一般{LV_COUNT.get('一般',0)}({LV_COUNT.get('一般',0)/len(ITEMS)*100:.1f}%)/可接受{LV_COUNT.get('可接受',0)}({LV_COUNT.get('可接受',0)/len(ITEMS)*100:.1f}%)"),
    ("峰值判定", f"峰值期{PEAK_WIN}；{sum(1 for s in SECTIONS if peak_level(s)=='高')}环节高/{sum(1 for s in SECTIONS if peak_level(s)=='中')}中/{sum(1 for s in SECTIONS if peak_level(s)=='低')}低"),
    ("证据", f"事故台账{len(INCIDENTS)}条+缺陷台账{len(DEFECTS)}项（重复缺陷{len(REPEAT_DEFS)}条）"),
    ("闭环校验", f"明细{len(ITEMS_SORTED)}行=重大{len(MAJOR_ITEMS)}+较大{LV_COUNT.get('较大',0)}+一般{LV_COUNT.get('一般',0)}+可接受{LV_COUNT.get('可接受',0)}；按环节合计{sum(st['total'] for st in SEC_STATS.values())}；按类型合计{sum(st['total'] for st in TYP_STATS.values())}"),
]:
    ws.append(list(row))
autowidth(ws, [14, 110]); wrap_all(ws)
wb.save(os.path.join(DEL, "华东仓双11前危险源辨识与风险分级报告.xlsx"))

# ============ stats.json ============
stats = dict(
    base_date=BASE_DATE, facility=FACILITY, brand=BRAND,
    acc_window=ACC_WIN, peak_window=PEAK_WIN, peak_pre=PEAK_PRE, peak_post=PEAK_POST,
    level_rule="score=L×S; ≥15重大/9~14较大/4~8一般/≤3可接受",
    peak_rule="峰值/常态≥1.8高(L+1)/1.3~1.79中/<1.3低",
    item_total=len(ITEMS),
    level_counts=dict(LV_COUNT),
    adjusted_items=[i["id"] for i in ADJ_ITEMS],
    adjusted_count=len(ADJ_ITEMS),
    high_section_items=sum(SEC_STATS[s]["total"] for s in SECTIONS if peak_level(s)=="高"),
    capped_example="HS-08(L0=5→L=5)",
    major_items=[i["id"] for i in sorted(MAJOR_ITEMS, key=lambda x:(-x["score"],-x["l"],x["id"]))],
    major_count=len(MAJOR_ITEMS),
    top_scores={"25":[i["id"] for i in ITEMS if i["score"]==25],
                "20":[i["id"] for i in ITEMS if i["score"]==20],
                "16":[i["id"] for i in ITEMS if i["score"]==16],
                "15":[i["id"] for i in ITEMS if i["score"]==15]},
    accident_total=len(INCIDENTS),
    accident_by_type=dict(ACC_BY_TYPE),
    acc_multi_types=[t for t,c in ACC_BY_TYPE.items() if c>=2],
    acc_once_types=[t for t,c in ACC_BY_TYPE.items() if c==1],
    acc_none_types=[t for t,c in ACC_BY_TYPE.items() if c==0],
    items_acc_multi=sum(1 for i in ITEMS if i["acc_n"]>=2),
    items_acc_once=sum(1 for i in ITEMS if i["acc_n"]==1),
    items_acc_none=sum(1 for i in ITEMS if i["acc_n"]==0),
    defect_total=len(DEFECTS),
    defect_grades=dict(Counter(d["grade"] for d in DEFECTS)),
    defect_occurrences=sum(d["times"] for d in DEFECTS),
    repeat_defects=[d["id"] for d in REPEAT_DEFS],
    invalid_items=[{"id":i["id"],"htype":i["htype"],"score":i["score"]} for i in INVALID_ITEMS],
    section_stats=SEC_STATS, type_stats=TYP_STATS,
    sections_peak_high=[s for s in SECTIONS if peak_level(s)=="高"],
    sections_peak_mid=[s for s in SECTIONS if peak_level(s)=="中"],
    sections_peak_low=[s for s in SECTIONS if peak_level(s)=="低"],
    closure=dict(items=len(ITEMS_SORTED),
                 sum_levels=sum(LV_COUNT.values()),
                 sum_sections=sum(st["total"] for st in SEC_STATS.values()),
                 sum_types=sum(st["total"] for st in TYP_STATS.values()),
                 ok=len(ITEMS_SORTED)==sum(LV_COUNT.values())==sum(st["total"] for st in SEC_STATS.values())==sum(st["total"] for st in TYP_STATS.values())),
)
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("OK files:", len(os.listdir(ATT)), "att /", len(os.listdir(DEL)), "del")
print("levels:", dict(LV_COUNT), "| major:", len(MAJOR_ITEMS), "| adjusted:", len(ADJ_ITEMS))
print("top:", {k:v for k,v in stats["top_scores"].items()})
print("accidents:", len(INCIDENTS), dict(ACC_BY_TYPE))
print("defects:", len(DEFECTS), dict(Counter(d["grade"] for d in DEFECTS)), "repeat:", len(REPEAT_DEFS))
print("closure:", stats["closure"]["ok"])
