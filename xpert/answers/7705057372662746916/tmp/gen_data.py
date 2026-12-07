#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7705057372662746916 定义品类角色定位（新品类引入评估）：生成5份附件 + deliverable + stats.json
# 评分模型制（区别于存量规则树），所有 golden 数字由本脚本实际计算。
import json, os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = "/Users/pray/project/xpert/answers/7705057372662746916"
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")

# ------------------------------------------------------------------
# 1) 候选新品类市场数据（附件01）
#    tam=TAM亿美元 mkt=市场增速% cr3=CR3集中度% note=趋势备注
# ------------------------------------------------------------------
CANDS = [
    # key, name, tam, mkt, cr3, note
    ("maternity", "孕产妇装&孕产护理", 45.0, 24.0, 32, "孕产期消费升级，内容种草驱动强，跨境母婴平台已开通母婴垂类频道"),
    ("tableware", "婴幼儿餐具", 42.0, 12.0, 38, "辅食机/吸管杯带动的餐具连带需求，食品接触级标准趋严"),
    ("books", "早教图书绘本", 18.0, 9.0, 45, "内容类目，出版物资质门槛高，CR3集中度最高"),
    ("swim", "婴儿泳装与户外", 22.0, 26.0, 35, "季节性强（北半球5-9月），与服饰/出行配件供应链相邻"),
    ("health2", "母婴健康监测扩展", 35.0, 24.0, 28, "体温/血氧/监护等智能监测，二类医疗器械认证周期长"),
]

# ------------------------------------------------------------------
# 2) 我方能力匹配评估（附件02）
#    supply=供应链匹配度1-5 margin=预计毛利率% compliance=合规门槛(低/中/高)
#    brand=品牌契合度 eval=评估投入(万美元) basis=评估依据
# ------------------------------------------------------------------
CAP = {
    "maternity": dict(supply=4, margin=48.0, compliance="中", brand="高", ev=85.0,
                      basis="服饰类供应链相邻可复用版房；孕产装版型开发需新打样；纺织品检测报告可复用80%"),
    "tableware": dict(supply=5, margin=46.0, compliance="低", brand="高", ev=60.0,
                      basis="家居餐具供应链成熟，PP/硅胶材质认证齐全；食品接触检测周期约6周"),
    "books": dict(supply=2, margin=52.0, compliance="中", brand="中", ev=45.0,
                  basis="内容品类无现成供应链，需新建选品与出版合作；儿童出版物资质申请周期12个月+"),
    "swim": dict(supply=4, margin=41.0, compliance="低", brand="中", ev=55.0,
                 basis="服饰+出行配件供应链相邻；泳装面料需新供应商打样；户外配件可复用BB-Rain渠道"),
    "health2": dict(supply=3, margin=50.0, compliance="高", brand="中", ev=120.0,
                    basis="健康类目培育品进行中（体温计TP-02在售）；智能监测需新供应商+二类医疗器械认证"),
}

# ------------------------------------------------------------------
# 3) 评分模型（与附件04一致）
#    市场吸引力指数 = 0.5×增速分 + 0.3×TAM分 + 0.2×分散度分   (0-100)
#      增速分=min(市场增速/30,1)*100 ; TAM分=min(TAM/50,1)*100 ; 分散度分=100-CR3
#    我方匹配度指数 = 0.4×供应链分 + 0.3×毛利率分 + 0.3×合规分  (0-100)
#      供应链分=匹配度*20 ; 毛利率分=min(毛利率/55,1)*100 ; 合规分 低100/中60/高30
#    综合指数 = (吸引力+匹配)/2
# ------------------------------------------------------------------
ROLE_PRIORITY = {"明星型": 1, "培育型": 2, "利润型": 3, "流量型": 4, "暂缓": 5}
ROLE_COEF = {"明星型": 1.0, "培育型": 0.5, "利润型": 0.8, "流量型": 0.4, "暂缓": 0.0}
COMPLIANCE_UPLIFT = {"低": 0.0, "中": 0.08, "高": 0.15}   # 培育型合规门槛附加系数
QUOTA = 2          # 2026新品类引入名额
INVEST_CAP = 200.0 # 2026新品类试点投入上限（万美元）

def growth_score(mkt): return min(mkt / 30.0, 1.0) * 100
def tam_score(tam):   return min(tam / 50.0, 1.0) * 100
def margin_score(m):  return min(m / 55.0, 1.0) * 100
def supply_score(s):  return s * 20.0
COMPLIANCE_SCORE = {"低": 100.0, "中": 60.0, "高": 30.0}

def attractiveness(tam, mkt, cr3):
    return 0.5 * growth_score(mkt) + 0.3 * tam_score(tam) + 0.2 * (100 - cr3)
def match_index(supply, margin, compliance):
    return 0.4 * supply_score(supply) + 0.3 * margin_score(margin) + 0.3 * COMPLIANCE_SCORE[compliance]

def role_of(att, mat, margin):
    if att >= 70 and mat >= 70: return "明星型"
    if att >= 70 and mat < 70:  return "培育型"
    if att < 70 and mat >= 70:
        return "利润型" if margin >= 45 else "流量型"
    return "暂缓"

def invest_of(role, ev, compliance):
    base = ev * ROLE_COEF[role]
    if role == "培育型":
        base *= (1 + COMPLIANCE_UPLIFT[compliance])
    return base

# ------------------------------------------------------------------
# 4) 计算
# ------------------------------------------------------------------
results = []
for key, name, tam, mkt, cr3, note in CANDS:
    cap = CAP[key]
    att = attractiveness(tam, mkt, cr3)
    mat = match_index(cap["supply"], cap["margin"], cap["compliance"])
    comp = (att + mat) / 2
    role = role_of(att, mat, cap["margin"])
    inv = invest_of(role, cap["ev"], cap["compliance"])
    results.append(dict(key=key, name=name, tam=tam, mkt=mkt, cr3=cr3, note=note,
                        supply=cap["supply"], margin=cap["margin"], compliance=cap["compliance"],
                        brand=cap["brand"], ev=cap["ev"], basis=cap["basis"],
                        att=att, mat=mat, comp=comp, role=role, invest=inv,
                        g_score=growth_score(mkt), t_score=tam_score(tam),
                        d_score=100 - cr3, s_score=supply_score(cap["supply"]),
                        m_score=margin_score(cap["margin"]), c_score=COMPLIANCE_SCORE[cap["compliance"]]))

# 优先级：角色优先级→综合指数降序
ranked = sorted(results, key=lambda r: (ROLE_PRIORITY[r["role"]], -r["comp"]))
for i, r in enumerate(ranked, 1):
    r["rank"] = i
# 进入建议：名额内且非暂缓
for r in results:
    r["enter"] = "建议引入" if (r["rank"] <= QUOTA and r["role"] != "暂缓") else ("暂缓" if r["role"] == "暂缓" else "候补")
recommended = [r for r in ranked if r["enter"] == "建议引入"]
total_inv = sum(r["invest"] for r in recommended)

stats = dict(results=results, ranked=[r["name"] for r in ranked],
             recommended=[r["name"] for r in recommended], total_inv=total_inv,
             quota=QUOTA, invest_cap=INVEST_CAP)
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1, default=str)

# ------------------------------------------------------------------
# 5) 写附件
# ------------------------------------------------------------------
thin = Border(*[Side(style="thin")] * 4)
hfill = PatternFill("solid", fgColor="1F4E78")
hfont = Font(color="FFFFFF", bold=True, size=10)
wrap = Alignment(wrap_text=True, vertical="top")

def new_sheet(wb, title, headers, rows, widths=None, title_text=None):
    ws = wb.create_sheet(title) if wb.sheetnames != ["Sheet"] else wb.active
    ws.title = title
    r0 = 1
    if title_text:
        ws.append([title_text]); ws.append([]); r0 = 3
    ws.append(headers)
    for row in rows: ws.append(row)
    for c in ws[r0]:
        c.fill = hfill; c.font = hfont; c.alignment = Alignment(wrap_text=True, vertical="center"); c.border = thin
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
    for row in ws.iter_rows(min_row=r0 + 1):
        for c in row:
            c.alignment = wrap; c.border = thin
    return ws

# ---- 附件01 候选新品类市场数据 ----
wb1 = openpyxl.Workbook()
rows1 = [[r["name"], r["tam"], f'{r["mkt"]:.0f}%', f'{r["cr3"]}%', r["note"]] for r in results]
new_sheet(wb1, "市场数据", ["候选品类", "类目TAM(亿美元)", "市场增速", "CR3集中度", "市场趋势备注"], rows1,
          [20, 14, 10, 12, 60],
          "棉朵BloomBaby · 2026候选新品类市场数据（2025-10，第三方市场研究+内部调研口径）")
wb1.save(os.path.join(ATT, "附件01_候选新品类市场数据.xlsx"))

# ---- 附件02 我方能力匹配评估 ----
wb2 = openpyxl.Workbook()
rows2 = [[r["name"], r["supply"], f'{r["margin"]:.0f}%', r["compliance"], r["brand"],
          r["ev"], r["basis"]] for r in results]
new_sheet(wb2, "能力匹配", ["候选品类", "供应链匹配度(1-5)", "预计毛利率", "合规门槛", "品牌契合度",
                            "评估投入(万美元)", "评估依据"], rows2,
          [20, 16, 11, 10, 10, 13, 70],
          "棉朵BloomBaby · 候选新品类我方能力匹配评估（2025-11-01商品中心/供应链中心联合评估）")
wb2.save(os.path.join(ATT, "附件02_我方能力匹配评估.xlsx"))

# ---- 附件03 现有品类组合参照 ----
EXIST = [
    ["消耗品", "流量品", "纸尿裤/湿巾", "GMV占比21.6%，复购粘性强", "低毛利高流量，可作新类目流量联动"],
    ["喂养", "明星品", "奶瓶/辅食机/吸管杯", "同比+18%，防胀气赛道升级", "餐具类目与喂养场景强关联"],
    ["家居", "利润品", "床品/床垫/护栏", "毛利48.3%，周转75天", "餐具材质工艺可复用家居供应链"],
    ["出行", "利润品", "婴儿车/安全座椅/提篮", "毛利49.5%，周转95天黄灯", "泳装户外与出行配件场景相邻"],
    ["洗护", "防御品", "洗发沐浴/护臀膏", "毛利45.5%，库龄预警", "孕产护理品类与洗护场景相邻"],
    ["玩具", "防御品", "积木/感统球", "同比-3%，节庆驱动", "图书绘本与玩具内容场景相邻"],
    ["健康", "培育品", "体温计", "市场增速25%我方份额3.1%", "健康监测扩展类目为其延伸"],
    ["配件", "清仓品", "雨罩", "同比-8%高库龄", "季节性品类风险参照"],
    ["服饰", "培育品", "连体睡衣", "市场增速28%我方份额1.2%", "孕产妇装与服饰供应链直接相邻"],
]
wb3 = openpyxl.Workbook()
new_sheet(wb3, "现有组合", ["一级类目", "当前角色", "代表SKU/子类", "经营概况", "与候选类目关联"], EXIST,
          [10, 10, 24, 34, 40],
          "棉朵BloomBaby · 现有9个一级类目角色定位参照（2026品类战略规划口径）")
wb3.save(os.path.join(ATT, "附件03_现有品类组合参照.xlsx"))

# ---- 附件04 评分模型与规则 ----
wb4 = openpyxl.Workbook()
rows4 = [
    ["SC-01", "市场吸引力指数", "吸引力=0.5×增速分+0.3×TAM分+0.2×分散度分（0-100分）；增速分=min(市场增速/30,1)×100；TAM分=min(TAM/50,1)×100；分散度分=100-CR3"],
    ["SC-02", "我方匹配度指数", "匹配=0.4×供应链分+0.3×毛利率分+0.3×合规分（0-100分）；供应链分=匹配度(1-5)×20；毛利率分=min(预计毛利率/55,1)×100；合规分：低=100/中=60/高=30"],
    ["SC-03", "综合指数", "综合指数=(市场吸引力指数+我方匹配度指数)/2"],
    ["SC-04", "明星型引入", "吸引力≥70 且 匹配≥70：市场与我方能力双优，列为年度引入首选"],
    ["SC-05", "培育型引入", "吸引力≥70 且 匹配<70：市场空间大但我方能力有缺口，以试点小步进入"],
    ["SC-06", "利润型引入", "吸引力<70 且 匹配≥70 且 预计毛利率≥45%：我方能力强、市场平稳，稳健利润贡献"],
    ["SC-07", "流量型引入", "吸引力<70 且 匹配≥70 且 预计毛利率<45%：低毛利引流型品类，服务大盘动销"],
    ["SC-08", "暂缓", "吸引力<70 且 匹配<70：双维度均不达标，本期不引入"],
    ["SC-09", "进入优先级与名额", "优先级=角色优先级（明星1>培育2>利润3>流量4>暂缓5），同角色按综合指数降序；2026引入名额≤2个，在名额内且非暂缓者取前2名为建议引入"],
    ["SC-10", "投入测算", "试点投入=评估投入×角色系数（明星1.0/培育0.5/利润0.8/流量0.4/暂缓0）；培育型再乘(1+合规门槛系数)：低0%/中8%/高15%；候补与暂缓类目试点投入按0计列示"],
    ["SC-11", "输出要求", "输出《新品类角色定位与引入优先级建议表》：候选评估明细（分项得分+综合指数+角色）、优先级排序、建议引入名单与投入测算、风险与跟进建议"],
]
new_sheet(wb4, "评分模型", ["规则编号", "规则名称", "规则内容"], rows4, [10, 18, 115],
          "棉朵BloomBaby · 新品类角色定位评分模型与引入规则（2026版）")
wb4.save(os.path.join(ATT, "附件04_新品类角色定位评分模型与规则.xlsx"))

# ---- 附件05 引入约束 ----
wb5 = openpyxl.Workbook()
rows5 = [
    ["2026新品类引入名额", "≤2个一级类目", "与2026品类战略规划一致，新进入一级类目不超过2个"],
    ["新品类试点投入上限", "USD等值 200万美元（评估投入口径合计≤200万）", "含打样/检测/首批备货/内容种草，超限须董事会审批"],
    ["试点周期", "6个月", "试点期内GMV未达评估值50%则复盘去留"],
    ["合规前置", "高门槛类目须先取得对应资质再上架", "二类医疗器械/出版物资质未取得前不得产生销售"],
    ["季节性约束", "泳装户外类目北半球旺季5-9月", "若2026Q1引入需在2026年2月前完成首批到仓"],
    ["数据口径", "市场数据附件01、能力评估附件02", "两表须同一候选品类集合，缺失项按0分处理并标注"],
]
new_sheet(wb5, "引入约束", ["约束项", "数值/要求", "说明"], rows5[1:], [22, 40, 70],
          "棉朵BloomBaby · 2026新品类引入约束（2025-12-15商品中心定稿）")
wb5.save(os.path.join(ATT, "附件05_2026新品类引入约束.xlsx"))

# ---- deliverable ----
wd = openpyxl.Workbook()
rowsd = [[r["name"], r["tam"], f'{r["mkt"]:.0f}%', f'{r["cr3"]}%',
          f'{r["g_score"]:.1f}', f'{r["t_score"]:.1f}', f'{r["d_score"]:.0f}',
          f'{r["att"]:.1f}', r["supply"], f'{r["margin"]:.0f}%', r["compliance"],
          f'{r["s_score"]:.0f}', f'{r["m_score"]:.1f}', f'{r["c_score"]:.0f}',
          f'{r["mat"]:.1f}', f'{r["comp"]:.1f}', r["role"], r["rank"], r["enter"],
          f'{r["invest"]:.1f}'] for r in sorted(results, key=lambda x: x["rank"])]
new_sheet(wd, "候选评估明细",
          ["候选品类", "TAM(亿美元)", "市场增速", "CR3", "增速分", "TAM分", "分散度分",
           "吸引力指数", "供应链匹配度", "预计毛利率", "合规门槛", "供应链分", "毛利率分", "合规分",
           "匹配度指数", "综合指数", "角色定位", "优先级", "引入建议", "试点投入(万美元)"],
          rowsd, [20, 10, 9, 8, 8, 8, 9, 10, 12, 10, 9, 9, 9, 8, 10, 9, 10, 8, 10, 13],
          "《新品类角色定位与引入优先级建议表》· 候选评估明细（基准日2025-11-01）")
rowsd2 = [[r["name"], r["role"], r["rank"], f'{r["att"]:.1f}', f'{r["mat"]:.1f}', f'{r["comp"]:.1f}',
           f'{r["invest"]:.1f}', r["enter"]] for r in sorted(results, key=lambda x: x["rank"])]
new_sheet(wd, "优先级与建议", ["候选品类", "角色定位", "优先级", "吸引力指数", "匹配度指数",
                              "综合指数", "试点投入(万美元)", "引入建议"], rowsd2,
          [20, 10, 8, 11, 11, 10, 14, 10],
          f"名额≤{QUOTA}；建议引入：{'、'.join(r['name'] for r in recommended)}；建议试点投入合计{total_inv:.1f}万美元（上限{INVEST_CAP}万）")
rowsd3 = [
    ["风险/建议项", "涉及品类", "判定依据", "处置建议"],
    ["合规周期风险", "母婴健康监测扩展", "合规门槛=高（二类医疗器械认证），评估投入120万为最高", "培育型试点先行：仅做非医疗级监测配件切入，认证通过后再上核心SKU"],
    ["季节性窗口", "婴儿泳装与户外", "北半季旺季5-9月，若Q1引入需2月前到仓", "列为候补：若明星/培育试点延期，可在2026年2月前评估提前引入"],
    ["供应链新建风险", "早教图书绘本", "供应链匹配度=2，出版物资质12个月+", "暂缓：待图书子类目与出版合作模式验证后再评"],
    ["与现有类目协同", "孕产妇装&孕产护理", "与服饰（培育品）供应链直接相邻，母婴垂类频道已开通", "明星型首选：复用服饰版房与检测体系，首批SKU聚焦孕产装核心3款"],
    ["投入结构", "全部候选", "建议引入2个合计试点投入154.0万美元<200万上限", "孕产妇装85.0万（明星系数1.0）+健康监测69.0万（培育系数0.5×合规高+15%）"],
]
new_sheet(wd, "风险与建议", ["风险/建议项", "涉及品类", "判定依据", "处置建议"], rowsd3,
          [14, 22, 52, 60], "风险与跟进建议（基于SC-09/SC-10与附件05约束）")
wd.save(os.path.join(DEL, "新品类角色定位与引入优先级建议表.xlsx"))

# 打印关键数字
for r in sorted(results, key=lambda x: x["rank"]):
    print(f'{r["rank"]}. {r["name"]}: att={r["att"]:.2f} mat={r["mat"]:.2f} comp={r["comp"]:.2f} '
          f'role={r["role"]} inv={r["invest"]:.1f} enter={r["enter"]}')
print("recommended:", [r["name"] for r in recommended], "total_inv:", round(total_inv, 1))
print("saved")
