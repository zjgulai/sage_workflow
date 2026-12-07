#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037531723075382 商品质量标准工作流 > 发布商品质量标准
场景：棉朵BloomBaby 辅食/洗护/玩具三品类企标集（QS-2026Q1）矩阵化发布——
8份旧企标整合为6条新标准（5品类+1公共层QS-PUB），45项指标A/B/C分级，
34行跨品类指标判据矩阵，43条SKU覆盖矩阵与7条覆盖缺口判例，
两档审批+集级版本同步策略（QS-RULE-010）。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys
from collections import Counter, defaultdict

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037531723075382")
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

IN_SCOPE_L1 = {"辅食", "洗护", "玩具"}

# ============================================================
# 1) 附件01 在售SKU清单（43条）：code,name,l1,l2,life,supplier,channel,old_std,status,sales
# ============================================================
SKU = [
 # ---- 辅食（15）----
 ("FD-Rice-1","婴儿米粉1段250g","辅食","米粉","成熟期","齐齐哈尔谷丰SUP-F01","全渠道","QS-FED-2023Q4","在售",5600),
 ("FD-Rice-2","婴儿米粉2段250g","辅食","米粉","成熟期","齐齐哈尔谷丰SUP-F01","Amazon US/Amazon EU","QS-FED-2023Q4","在售",4800),
 ("FD-Rice-Org","有机米粉1段","辅食","米粉","成熟期","齐齐哈尔谷丰SUP-F01","独立站","QS-FED-2023Q4","在售",3200),
 ("FD-Rice-3","婴儿米粉3段","辅食","米粉","成长期","齐齐哈尔谷丰SUP-F01","Amazon US","QS-FED-2023Q4","待上架",0),
 ("FD-Apple","苹果泥100g×5袋","辅食","果泥","成熟期","烟台果源SUP-F02","全渠道","QS-FED-2023Q4","在售",4100),
 ("FD-Mixed","混合果泥120g","辅食","果泥","成熟期","烟台果源SUP-F02","Amazon US/TikTok Shop","QS-FED-2023Q4","在售",3600),
 ("FD-Peach","白桃泥100g","辅食","果泥","成熟期","烟台果源SUP-F02","独立站","QS-FED-2023Q4","在售",2900),
 ("FD-Beef","牛肉泥80g","辅食","肉泥","成熟期","河南肉源SUP-F03","Amazon US/Amazon EU","QS-FED-2023Q4","在售",2400),
 ("FD-Chicken","鸡肉泥80g","辅食","肉泥","成熟期","河南肉源SUP-F03","TikTok Shop","QS-FED-2023Q4","在售",2100),
 ("FD-Probio","益生菌米粉","辅食","益生菌辅食","成熟期","齐齐哈尔谷丰SUP-F01","Amazon US","QS-FED-2023Q4","在售",1900),
 ("FD-Probio2","婴儿益生菌粉","辅食","益生菌辅食","成长期","齐齐哈尔谷丰SUP-F01","独立站","QS-FED-2023Q4","待上架",0),
 ("FD-Puff","溶豆原味","辅食","溶豆","成熟期","厦门烘焙SUP-F04","全渠道","QS-FED-2023Q4","在售",3300),
 ("FD-Puff-V","溶豆蔬菜味","辅食","溶豆","成熟期","厦门烘焙SUP-F04","Amazon US","QS-FED-2023Q4","在售",2700),
 ("FD-Puff-Gift","溶豆礼盒装","辅食","溶豆","季节性","厦门烘焙SUP-F04","独立站","QS-FED-2023Q4","停售",0),
 ("FD-DHA","DHA藻油滴剂","辅食","营养补充","成熟期","珠海海藻SUP-F05","Amazon US","（未挂载）","在售",1500),
 # ---- 洗护（14）----
 ("WP-Shower","婴儿洗发沐浴二合一","洗护","洗发沐浴","成熟期","上海青浦SUP-K07","全渠道","QS-WASH-2023Q4","在售",7200),
 ("WP-Shampoo","婴儿山茶花洗发水","洗护","洗发沐浴","成熟期","上海青浦SUP-K07","Amazon US/Amazon EU","QS-WASH-2023Q4","在售",3800),
 ("WP-Cream","婴儿润肤乳","洗护","护肤","成熟期","上海青浦SUP-K07","全渠道","QS-SKN-2022Q4","在售",3400),
 ("WP-Ointment","婴儿护臀膏","洗护","护肤","成熟期","上海青浦SUP-K07","Amazon US/TikTok Shop","QS-SKN-2022Q4","在售",5100),
 ("WP-Lotion","婴儿身体乳","洗护","护肤","成长期","上海青浦SUP-K07","独立站","QS-SKN-2022Q4","待上架",0),
 ("WP-Wipe","婴儿湿巾80抽","洗护","湿巾","成熟期","绍兴柔巾SUP-W02","全渠道","QS-WIP-2024Q1","在售",9800),
 ("WP-Wipe-Mini","婴儿湿巾便携装","洗护","湿巾","成熟期","绍兴柔巾SUP-W02","TikTok Shop","QS-WIP-2024Q1","在售",6100),
 ("WP-Cotton","棉柔巾大包装","洗护","湿巾","成熟期","绍兴柔巾SUP-W02","Amazon US/Amazon EU","QS-WIP-2024Q1","在售",4400),
 ("WP-Laundry","婴儿洗衣液1L","洗护","洗衣液","成熟期","金华净护SUP-C03","Mercado Libre","QS-LAU-2023Q4","在售",1500),
 ("WP-Laundry2","婴儿洗衣凝珠","洗护","洗衣液","成熟期","金华净护SUP-C03","Amazon US","QS-LAU-2023Q4","在售",2600),
 ("WP-Laundry3","洗衣液补充装500ml","洗护","洗衣液","成长期","金华净护SUP-C03","独立站","QS-LAU-2023Q4","待上架",0),
 ("PB-Bib","婴儿口水巾5条装","洗护","口水巾","成熟期","义乌纺织SUP-G06","独立站","QS-PPB-2019Q4","在售",800),
 ("PB-Bib2","防水围嘴巾","洗护","口水巾","成熟期","义乌纺织SUP-G06","Amazon EU","QS-PPB-2019Q4","在售",650),
 ("WP-Bath-Stopped","婴儿泡泡沐浴露","洗护","洗发沐浴","季节性","上海青浦SUP-K07","独立站","QS-WASH-2023Q4","停售",0),
 # ---- 玩具（10）----
 ("TY-Block","早教积木100pcs","玩具","益智玩具","成熟期","汕头木玩SUP-L08","全渠道","QS-TOY-2023Q4","在售",4300),
 ("TY-Mag","磁力片套装","玩具","益智玩具","成熟期","汕头木玩SUP-L08","Amazon US/TikTok Shop","QS-TOY-2023Q4","在售",3600),
 ("TY-Puzzle","婴儿拼图30片","玩具","益智玩具","成熟期","汕头木玩SUP-L08","Amazon EU","QS-TOY-2023Q4","在售",2900),
 ("TY-Puzzle2","木质拼图60片","玩具","益智玩具","成长期","汕头木玩SUP-L08","独立站","QS-TOY-2023Q4","待上架",0),
 ("TY-Ball","感统球60cm","玩具","感统玩具","成熟期","汕头木玩SUP-L08","Amazon US","QS-TOY-2023Q4","在售",3100),
 ("TY-Bell","手摇铃","玩具","益智玩具","成熟期","汕头木玩SUP-L08","TikTok Shop","QS-TOY-2023Q4","在售",2200),
 ("TY-Xylophone","婴儿木琴","玩具","益智玩具","成熟期","汕头木玩SUP-L08","独立站","QS-TOY-2023Q4","在售",1900),
 ("TY-Reader","早教点读机","玩具","早教机","成长期","深圳智联SUP-M09","Amazon US/Amazon EU","QS-TOY-2023Q4","在售",1700),
 ("TY-Pen","双语点读笔","玩具","早教机","成熟期","深圳智联SUP-M09","独立站","QS-TOY-2023Q4","在售",1400),
 ("TY-Cloth-Stopped","布书套装3本","玩具","益智玩具","季节性","汕头木玩SUP-L08","Amazon US","QS-TOY-2023Q4","停售",0),
 # ---- 体系外/缺口（4）----
 ("SMP-01","试用装果泥70g","赠品服务","试用装","成熟期","烟台果源SUP-F02","TikTok Shop","（无标准）","在售",900),
 ("SMP-02","试用装湿巾5抽","赠品服务","试用装","成熟期","绍兴柔巾SUP-W02","Amazon US","（无标准）","在售",1800),
 ("GFT-01","新生儿见面礼盒","赠品服务","礼盒组合","成熟期","杭州礼品SUP-G01","独立站","（无标准）","在售",450),
 ("MZ-01","孕妇骨盆带","服饰","孕产妇用品","成熟期","义乌背带SUP-P11","独立站","（无标准）","在售",380),
]

# ============================================================
# 2) 新标准体系 QS-2026Q1（6条：5品类+1公共层）
#    metrics 元组: (mk, name, level, method, criterion, sampling, change)
#    mk = 判据矩阵行键；level: A安全关键/B关键质量/C一般
# ============================================================
NEW_STD = [
 dict(code="QS-FED-2026Q1", name="辅食质量标准", action="修订", src=["QS-FED-2023Q4"],
      scope=["米粉","果泥","肉泥","益生菌辅食","溶豆"], eff="2026-01-01", approval="法务会签+总经理批准", legal=True,
      metrics=[
        ("pathogen","致病菌（沙门氏/金黄色葡萄球菌/蜡样芽孢杆菌）","A","GB 4789.4/9/10","不得检出（25g）","AQL1.0","沿用"),
        ("total_plate","菌落总数","A","GB 4789.2","果泥/肉泥≤1000CFU/g；米粉≤20000CFU/g","AQL1.0","判据收紧：果泥类旧≤5000收紧至≤1000，菌落超标投诉驱动"),
        ("heavy_metal","重金属（铅/镉/汞/砷）","A","GB 5009.12/15/17/11","铅≤0.3/镉≤0.1/汞≤0.02/砷≤0.2mg/kg","AQL1.0","新增：重金属镉检出安全投诉驱动，安全关键"),
        ("aflatoxin","黄曲霉毒素B1","A","GB 5009.8","≤0.5μg/kg","AQL1.0","新增：谷物类辅食底线指标"),
        ("nutrition","营养成分真实性","B","配料表+检测比对","能量/蛋白质/维生素与标示值偏差≤20%","AQL2.5","沿用"),
        ("puff_spec","溶豆规格","B","卡尺+硬度计","直径≤12mm且易碎率≥80%","AQL2.5","新增：溶豆噎住投诉驱动"),
        ("foreign_matter","异物","B","目检+过筛","无金属碎屑/毛发/虫体","AQL2.5","沿用"),
        ("sensory","感官","C","感官评定","无霉味/腐败味/异味","AQL4.0","沿用"),
      ]),
 dict(code="QS-WASH-2026Q1", name="婴儿洗护品质量标准", action="合并", src=["QS-WASH-2023Q4","QS-SKN-2022Q4"],
      scope=["洗发沐浴","护肤"], eff="2026-01-01", approval="法务会签+总经理批准", legal=True,
      metrics=[
        ("ph","pH值","A","GB/T 35504","洗发沐浴5.5~7.0/护肤4.5~7.5（原5.0~8.0分级收紧）","全检","判据收紧并按子类分级：过敏/刺激投诉驱动"),
        ("preservative","防腐体系合规","A","配方审核","符合《已使用化妆品原料目录》","全检","沿用（并入QS-SKN条款）"),
        ("allergen","致敏原（26种香精香料）","A","GB/T 32909","按限量表判定","AQL1.0","沿用"),
        ("total_plate","微生物限度","A","GB 15979","不得检出（1g）","AQL1.0","沿用（并QS-SKN更严口径）"),
        ("active_content","有效成分含量","B","滴定法/HPLC","≥标示值90%","AQL1.0","新增：护肤功效宣称核验"),
        ("foam","泡沫度","C","振荡法","标示值±20%","AQL4.0","沿用"),
        ("sensory","感官（颜色/气味/质地）","C","感官与稳定性试验","无异味/分层/结块","AQL4.0","沿用"),
      ]),
 dict(code="QS-WIP-2026Q1", name="婴儿湿巾质量标准", action="修订", src=["QS-WIP-2024Q1"],
      scope=["湿巾"], eff="2026-01-01", approval="法务会签+总经理批准", legal=True,
      metrics=[
        ("ph","pH值","A","GB/T 35504","4.5~7.5（原4.0~8.0收紧）","全检","判据收紧：湿巾泛红/刺痒投诉驱动"),
        ("fluorescence","可迁移荧光物","A","GB/T 42078","不得检出","全检","沿用"),
        ("total_plate","菌落总数","A","GB 15979","≤100CFU/g","AQL1.0","沿用"),
        ("mold","真菌与酵母","A","GB 15979","≤10CFU/g","AQL1.0","沿用"),
        ("allergen","过敏原（香精香料）","A","GB/T 32909","按限量表判定","AQL1.0","沿用"),
        ("moisture","含水率","B","105℃烘干法","≥80%","AQL2.5","沿用"),
        ("wipe_spec","抽数与厚度","B","计数+测厚","与标示一致±5%/厚度≥标称","AQL2.5","新增"),
        ("sensory","感官","C","感官评定","无异味/无色差","AQL4.0","沿用"),
      ]),
 dict(code="QS-LAU-2026Q1", name="婴儿洗衣液质量标准", action="沿用", src=["QS-LAU-2023Q4"],
      scope=["洗衣液"], eff="2026-01-01", approval="质量总监批准", legal=False,
      metrics=[
        ("ph","pH值","A","GB/T 40105","6.5~8.5","全检","沿用"),
        ("active_content","有效成分含量","B","企业标准方法","≥标示值90%","AQL1.0","沿用"),
        ("foam","泡沫度","C","振荡法","标示值±20%","AQL4.0","沿用"),
        ("total_plate","微生物限度","A","GB 15979","不得检出（1g）","AQL1.0","沿用"),
        ("surfactant","残留表面活性剂","B","HPLC","≤0.5g/kg","AQL2.5","沿用"),
        ("claim_check","婴幼儿专用宣称核验","B","标签审核","成分表无矿物油/荧光剂","全检","沿用"),
      ]),
 dict(code="QS-TOY-2026Q1", name="玩具质量标准", action="修订", src=["QS-TOY-2023Q4"],
      scope=["益智玩具","感统玩具","早教机"], eff="2026-01-01", approval="法务会签+总经理批准", legal=True,
      metrics=[
        ("small_parts","小零件测试","A","EN 71-1/CPSIA小零件筒","适用年龄段内零小零件","全检","沿用"),
        ("mech_strength","机械强度与拉力","A","EN 71-1拉力/扭力/跌落","无破损产生小零件","AQL1.0","沿用"),
        ("paint_adhesion","涂层附着力","A","划格法+胶带剥离","脱落面积≤15%","AQL1.0","新增：涂层剥落投诉19件驱动，安全关键"),
        ("rope_length","绳索/绳圈长度","A","EN 71-1/企标细绳测量","细绳≤220mm且无死结","全检","新增：绳索缠绕投诉驱动，安全关键"),
        ("toy_material","材料安全（重金属/邻苯）","A","EN 71-3/CPSIA","符合限量","AQL1.0","沿用"),
        ("sensory","气味","B","感官+GC","无刺激性异味","AQL4.0","沿用"),
        ("elec_safety","电气安全","A","GB 6675.2/IEC 62115","符合要求","全检","沿用并扩展至点读笔/点读机"),
        ("toy_label","标识与使用说明","C","目测","含年龄警示/材质/执行标准","AQL4.0","沿用"),
      ]),
 dict(code="QS-PUB-2026Q1", name="产品标识与包装通用质量标准（公共层）", action="新建", src=[],
      scope=["集内全部SKU（l1∈辅食/洗护/玩具）"], eff="2026-01-01", approval="法务会签+总经理批准", legal=True,
      metrics=[
        ("exec_std","执行标准标注","A","标签审核","每SKU标注对应QS编号与版本","全检","新建：矩阵判据唯一来源"),
        ("net_content","净含量真实性","A","称重法","固体±5%/液体±3%","AQL1.0","新建"),
        ("prod_date","生产日期与保质期","A","标签审核","格式合规/保质期≥标示值","AQL1.0","新建"),
        ("trace_code","追溯码与批号","A","扫码核验","可追溯至生产批次","全检","新建"),
        ("warning","警示语与年龄提示","A","标签审核","含成人监护等必备警示","全检","新建"),
        ("pack_migration","包装材料迁移安全","A","GB 4806.7/EN 71-3","符合限量","AQL1.0","新建"),
        ("unsafe_pack","儿童不安全包装","B","GB 17915/企标","无尖锐边角/吞咽风险","AQL2.5","新建"),
        ("label_info","标签信息完整性","C","标签审核","产地/成分/储存条件齐全","AQL4.0","新建"),
      ]),
]

# 判据矩阵行定义：mk -> (指标域, 矩阵显示名)；顺序即矩阵行序
MK_INFO = [
 ("pathogen","安全","致病菌"),("heavy_metal","安全","重金属"),("aflatoxin","安全","黄曲霉毒素B1"),
 ("small_parts","安全","小零件"),("mech_strength","安全","机械强度与拉力"),("paint_adhesion","安全","涂层附着力"),
 ("rope_length","安全","绳索/绳圈长度"),("toy_material","安全","材料安全（重金属/邻苯）"),("elec_safety","安全","电气安全"),("preservative","安全","防腐体系合规"),
 ("allergen","安全","致敏原/过敏原"),("pack_migration","安全","包装材料迁移安全"),("unsafe_pack","安全","儿童不安全包装"),
 ("fluorescence","安全","可迁移荧光物"),
 ("total_plate","微生物","菌落总数/微生物限度"),("mold","微生物","真菌与酵母"),
 ("ph","理化","pH值"),("active_content","理化","有效成分含量"),("surfactant","理化","残留表面活性剂"),
 ("nutrition","理化","营养成分真实性"),("puff_spec","理化","溶豆规格"),("foreign_matter","理化","异物"),
 ("foam","理化","泡沫度"),("moisture","理化","含水率"),("wipe_spec","理化","抽数与厚度"),
 ("claim_check","宣称核验","婴幼儿专用宣称核验"),
 ("exec_std","标识","执行标准标注"),("net_content","标识","净含量真实性"),("prod_date","标识","生产日期与保质期"),
 ("trace_code","标识","追溯码与批号"),("warning","标识","警示语与年龄提示"),("label_info","标识","标签信息完整性"),
 ("toy_label","标识","玩具标识与使用说明"),("sensory","感官","感官/气味"),
]
MK_SET = {m[0] for m in MK_INFO}

# ============================================================
# 3) 旧标准清单（附件02）：8份（生效中6+已废止2）
# ============================================================
OLD_STD = [
 ("QS-FED-2023Q4","辅食质量标准","v2023.4","2023-12-01","生效中","辅食（米粉/果泥/肉泥/益生菌辅食/溶豆）",8,""),
 ("QS-WASH-2023Q4","婴儿洗护品质量标准","v2023.4","2023-11-15","生效中","洗护（洗发沐浴）",7,"仅覆盖洗发沐浴子类"),
 ("QS-SKN-2022Q4","婴儿护肤品质量标准","v2022.4","2022-10-01","生效中","洗护（护肤）",6,"版本较旧，与QS-WASH指标域重叠"),
 ("QS-WIP-2024Q1","婴儿湿巾质量标准","v2024.1","2024-03-01","生效中","洗护（湿巾）",8,""),
 ("QS-LAU-2023Q4","婴儿洗衣液质量标准","v2023.4","2023-10-15","生效中","洗护（洗衣液）",6,"版本较旧"),
 ("QS-TOY-2023Q4","玩具质量标准","v2023.4","2023-12-01","生效中","玩具（益智/感统/早教机）",8,""),
 ("QS-PPB-2019Q4","婴儿口水巾质量标准","v2019.4","2019-11-01","已废止(2023-06-30)","洗护（口水巾）",4,"口水巾品类在售SKU仍在架，旧标准已废止无有效依据"),
 ("QS-PPR-2020Q3","纸质绘本质量标准","v2020.3","2020-09-01","已废止(2024-12-31)","玩具（绘本）",4,"绘本品类已停售，无在售SKU"),
]

# ============================================================
# 4) 附件04 企标编制与发布规则 QS-RULE-001~010
# ============================================================
RULES = [
 ("QS-RULE-001","标准编号规则","新版本标准编号格式：QS-<品类代码>-2026Q1，版本段按发布季度命名为2026Q1；集版本库名称《QS-2026Q1辅食·洗护·玩具企标集》；废止标准保留原编号并在清单标注废止日期"),
 ("QS-RULE-002","标准必备要素","每份质量标准必须包含八要素：适用范围、规范性引用文件、术语定义、技术要求（指标+判据）、试验方法、检验规则、标志与包装、运输与贮存；缺要素不得发布"),
 ("QS-RULE-003","指标分级","质量指标分三级：A级=安全关键指标（致病菌/重金属/黄曲霉毒素/小零件/机械强度/涂层附着力/绳索长度/迁移安全/电气安全/防腐体系/微生物限度/pH等），须全检或AQL1.0加严抽样；B级=关键质量特性，按GB/T 2828.1一般检验水平II、AQL1.0/2.5；C级=一般质量特性，一般检验水平I、AQL4.0"),
 ("QS-RULE-004","判据来源","安全类指标判据以国标/法规底线为准（GB 10769/GB 2760/GB 15979/GB 4806.7/EN 71/CPSIA/GB 6675.2等）；性能类指标以现行标准为基线，并可依据附件05投诉数据提出修订，修订须在指标明细中注明依据"),
 ("QS-RULE-005","版本与生效","版本按发布季度命名（YYYYQx）；集内全部标准统一版本2026Q1、统一生效日2026-01-01；本批次审批须于2025-12-15前完成；同一标准编号新版本发布时旧版本同步废止"),
 ("QS-RULE-006","审批链","常规标准：品控中心起草→品类负责人评审→质量总监批准→ERP发布；新建类目标准：上述链路后加总经理批准；含A级安全关键指标新增/删除/判据收紧的版本：须法务部会签后方可提交总经理批准"),
 ("QS-RULE-007","适用范围映射","标准按SKU的一级类目+二级类目挂载；QS-PUB公共层标准按一级类目∈{辅食,洗护,玩具}全员挂载，但不计入品类覆盖判定（品类覆盖=至少挂载1条品类标准）；适用范围统计在售与待上架SKU（待上架标注「预备」），停售SKU不计入适用数量；一SKU可挂多条标准（品类标准+QS-PUB）；无任何品类标准的SKU列入《覆盖缺口清单》"),
 ("QS-RULE-008","抽样方案","A级指标全检或AQL1.0加严抽样；B级按GB/T 2828.1一般检验水平II（AQL1.0主要/2.5次要）；C级按一般检验水平I（AQL4.0）；检验批为同供应商同SKU同批次"),
 ("QS-RULE-009","发布前核验","发布包必须同时包含：标准文本、适用SKU清单、审批记录、统一生效日四要素；集级发布另须附《标准矩阵》与《版本同步确认单》；任一要素缺失不得提交发布"),
 ("QS-RULE-010","版本同步策略","集内全部标准的版本号、生效日、ERP挂载切换窗口必须一致：切换窗口为2025-12-20~2025-12-31，新旧版本并行不超过11天；任一标准审批未按期完成则整集顺延，不允许单标准先行发布；跨品类公共指标（净含量/执行标准/追溯码/警示语等）以QS-PUB为唯一判据源，品类标准不得重复定义"),
]

# ============================================================
# 5) 附件05 质量投诉与退货统计（2024-11~2025-10）
#    (month, l1, problem, complaints, returns, safety)
# ============================================================
months = [f"2024-{m:02d}" for m in (11,12)] + [f"2025-{m:02d}" for m in range(1,11)]
COMPLAINT = []

# 辅食-菌落超标/腐败：2025-03~08合计52件（规格书锚点，驱动菌落判据收紧）
FEED_MOLD = {"2024-11":3,"2024-12":3,"2025-01":4,"2025-02":5,"2025-03":7,"2025-04":8,
             "2025-05":9,"2025-06":12,"2025-07":8,"2025-08":8,"2025-09":6,"2025-10":4}
for m in months:
    n = FEED_MOLD[m]
    COMPLAINT.append((m,"辅食","辅食-菌落超标/腐败异味",n,max(0,n//3),1 if n>=8 else 0))
# 辅食-重金属检出（镉/铅）：2025-05~06合计3件安全投诉（驱动重金属指标新增）
FEED_HEAVY = {"2025-05":2,"2025-06":1}
for m in months:
    n = FEED_HEAVY.get(m,0)
    COMPLAINT.append((m,"辅食","辅食-重金属检出（镉/铅）",n,max(0,n//2),n))
# 辅食-溶豆噎住/过硬：合计9件（驱动溶豆规格新增）
FEED_PUFF = {"2025-03":1,"2025-04":2,"2025-05":3,"2025-06":2,"2025-07":1}
for m in months:
    n = FEED_PUFF.get(m,0)
    COMPLAINT.append((m,"辅食","辅食-溶豆噎住/过硬",n,n,n))  # 噎住属安全相关
# 辅食-过敏原（麸质）标识不清：低频
for m in months:
    n = 2 if m in ("2024-11","2024-12","2025-01","2025-02","2025-03","2025-09","2025-10") else 3
    COMPLAINT.append((m,"辅食","辅食-过敏原标识不清",n,1 if n>0 else 0,0))
# 洗护-过敏/刺激：夏季高峰（驱动QS-WASH pH分级收紧）
WASH_ALLERGY = {"2024-11":2,"2024-12":2,"2025-01":2,"2025-02":2,"2025-03":3,"2025-04":4,
                "2025-05":5,"2025-06":6,"2025-07":6,"2025-08":5,"2025-09":4,"2025-10":3}
for m in months:
    n = WASH_ALLERGY[m]
    COMPLAINT.append((m,"洗护","洗护-过敏/刺激",n,max(1,n//2),0))
# 洗护-湿巾泛红/刺痒：2025年中高峰（驱动QS-WIP pH收紧）
WIP_STING = {"2024-11":1,"2024-12":1,"2025-01":1,"2025-02":1,"2025-03":2,"2025-04":3,
             "2025-05":4,"2025-06":4,"2025-07":3,"2025-08":2,"2025-09":1,"2025-10":1}
for m in months:
    n = WIP_STING[m]
    COMPLAINT.append((m,"洗护","洗护-湿巾泛红/刺痒",n,max(1,n//2),0))
# 洗护-洗衣液残留/过敏：平稳低频（佐证QS-LAU沿用）
for m in months:
    COMPLAINT.append((m,"洗护","洗护-洗衣液残留/过敏",2,1,0))
# 洗护-异味/分层：低频
for m in months:
    n = 2 if m in ("2024-11","2024-12","2025-01","2025-02","2025-03","2025-09","2025-10") else 1
    COMPLAINT.append((m,"洗护","洗护-异味/分层",n,1 if n>0 else 0,0))
# 玩具-涂层剥落：2025-03~07合计19件（驱动涂层附着力新增）
TOY_PAINT = {"2025-03":3,"2025-04":4,"2025-05":5,"2025-06":4,"2025-07":3}
for m in months:
    n = TOY_PAINT.get(m,0)
    COMPLAINT.append((m,"玩具","玩具-涂层剥落",n,n,1 if n>0 else 0))
# 玩具-绳索缠绕/脱落：合计7件（驱动绳索长度新增）
TOY_ROPE = {"2025-02":2,"2025-03":3,"2025-04":2}
for m in months:
    n = TOY_ROPE.get(m,0)
    COMPLAINT.append((m,"玩具","玩具-绳索缠绕/脱落",n,n,n))
# 玩具-点读机发热/异响：低频（佐证电气安全扩展至点读笔）
TOY_ELEC = {"2025-05":1,"2025-06":2,"2025-07":1,"2025-08":1}
for m in months:
    n = TOY_ELEC.get(m,0)
    COMPLAINT.append((m,"玩具","玩具-点读机发热/异响",n,n,1 if n>0 else 0))
# 玩具-小零件松脱：平稳低频（佐证小零件沿用）
for m in months:
    COMPLAINT.append((m,"玩具","玩具-小零件松脱",1,1,0))

# ============================================================
# SKU -> 新标准映射
# ============================================================
L2_TO_QS = {
 "米粉":"QS-FED-2026Q1","果泥":"QS-FED-2026Q1","肉泥":"QS-FED-2026Q1",
 "益生菌辅食":"QS-FED-2026Q1","溶豆":"QS-FED-2026Q1",
 "洗发沐浴":"QS-WASH-2026Q1","护肤":"QS-WASH-2026Q1",
 "湿巾":"QS-WIP-2026Q1","洗衣液":"QS-LAU-2026Q1",
 "益智玩具":"QS-TOY-2026Q1","感统玩具":"QS-TOY-2026Q1","早教机":"QS-TOY-2026Q1",
 # 以下二级类目无品类标准：营养补充/口水巾/试用装/礼盒组合/孕产妇用品
}
STD_BY_CODE = {n["code"]: n for n in NEW_STD}

def sku_cat_qs(s):
    """品类标准（不含QS-PUB）"""
    return L2_TO_QS.get(s[3])

def sku_pub(s):
    """QS-PUB公共层挂载：l1∈{辅食,洗护,玩具}"""
    return s[2] in IN_SCOPE_L1

# ---- 统计 ----
total = len(SKU)
on_sale = [s for s in SKU if s[8] == "在售"]
pending = [s for s in SKU if s[8] == "待上架"]
stopped = [s for s in SKU if s[8] == "停售"]
active = on_sale + pending  # 在售+待上架（适用分母口径）

def is_gap(s):
    """在售+待上架且无品类标准"""
    return s[8] in ("在售","待上架") and sku_cat_qs(s) is None

gaps = [s for s in SKU if is_gap(s)]
gap_full = [s for s in gaps if not sku_pub(s)]      # 完全无标准（连QS-PUB也无）
gap_partial = [s for s in gaps if sku_pub(s)]      # 部分覆盖（仅QS-PUB）

per_std_on, per_std_pend = Counter(), Counter()
for s in SKU:
    if s[8] == "停售":
        continue
    q = sku_cat_qs(s)
    if q:
        (per_std_on if s[8]=="在售" else per_std_pend)[q] += 1
    if sku_pub(s):
        (per_std_on if s[8]=="在售" else per_std_pend)["QS-PUB-2026Q1"] += 1

covered = [s for s in active if sku_cat_qs(s) is not None]
in_scope_active = [s for s in active if s[2] in IN_SCOPE_L1]

lvl_cnt, metric_total = Counter(), 0
for ns in NEW_STD:
    for m in ns["metrics"]:
        lvl_cnt[m[2]] += 1
        metric_total += 1
assert metric_total == 45 and lvl_cnt["A"]==27 and lvl_cnt["B"]==11 and lvl_cnt["C"]==7, (metric_total, lvl_cnt)
assert len(MK_INFO) == 34, len(MK_INFO)
mk_used = {m[0] for ns in NEW_STD for m in ns["metrics"]}
assert mk_used == MK_SET, mk_used ^ MK_SET

legal_cnt = sum(1 for n in NEW_STD if n["legal"])
act_cnt = Counter(n["action"] for n in NEW_STD)
old_action = {}
for ns in NEW_STD:
    for o in ns["src"]:
        old_action[o] = ns["action"]
old_action["QS-PPB-2019Q4"] = "废止维持"
old_action["QS-PPR-2020Q3"] = "废止维持"

prob_tot = defaultdict(lambda: [0,0,0])
month_tot = defaultdict(lambda: [0,0,0])
for m,l1,p,c,r,sf in COMPLAINT:
    prob_tot[p][0]+=c; prob_tot[p][1]+=r; prob_tot[p][2]+=sf
    month_tot[m][0]+=c; month_tot[m][1]+=r; month_tot[m][2]+=sf
tot_comp = sum(v[0] for v in prob_tot.values())
tot_ret = sum(v[1] for v in prob_tot.values())
safe_cnt = sum(v[2] for v in prob_tot.values())

# 投诉驱动修订锚点（gen_data 实算，golden 引用同值）
feed_mold_0308 = sum(FEED_MOLD[m] for m in ("2025-03","2025-04","2025-05","2025-06","2025-07","2025-08"))
feed_heavy_tot = sum(FEED_HEAVY.values())
feed_puff_tot = sum(FEED_PUFF.values())
toy_paint_tot = sum(TOY_PAINT.values())
toy_rope_tot = sum(TOY_ROPE.values())

l2_sales = defaultdict(int)
for s in SKU:
    if s[8]=="在售": l2_sales[s[3]] += s[9]
tot_sales = sum(s[9] for s in SKU if s[8]=="在售")

stats = dict(
 total=total, on_sale=len(on_sale), pending=len(pending), stopped=len(stopped),
 active=len(active), in_scope_active=len(in_scope_active),
 gap_n=len(gaps), gap_full=[s[0] for s in gap_full], gap_partial=[s[0] for s in gap_partial],
 gap_skus=[s[0] for s in gaps],
 covered_n=len(covered), covered_in_scope=len([s for s in covered if s[2] in IN_SCOPE_L1]),
 pct_all=pct(len(covered), len(active)), pct_scope=pct(len(covered), len(in_scope_active)),
 per_std_on=dict(per_std_on), per_std_pend=dict(per_std_pend),
 metric_total=metric_total, level_counts=dict(lvl_cnt), mk_rows=len(MK_INFO),
 action_counts=dict(act_cnt), old_action=old_action, legal_n=legal_cnt,
 complaint_rows=len(COMPLAINT), tot_comp=tot_comp, tot_ret=tot_ret, safe_cnt=safe_cnt,
 prob_tot={k:list(v) for k,v in sorted(prob_tot.items())},
 anchors=dict(feed_mold_0308=feed_mold_0308, feed_heavy=feed_heavy_tot,
              feed_puff=feed_puff_tot, toy_paint=toy_paint_tot, toy_rope=toy_rope_tot),
 tot_sales=tot_sales, l2_sales=dict(l2_sales),
)
json.dump(stats, open(os.path.join(TMP,"stats.json"),"w"), ensure_ascii=False, indent=1, default=str)
print(json.dumps({k:v for k,v in stats.items() if k not in ("prob_tot","l2_sales","per_std_on","per_std_pend","old_action","gap_skus","gap_full","gap_partial")}, ensure_ascii=False, indent=1))
print("per_std_on",dict(per_std_on)); print("per_std_pend",dict(per_std_pend))
print("gaps",[s[0] for s in gaps], "partial",[s[0] for s in gap_partial], "full",[s[0] for s in gap_full])
print("anchors",stats["anchors"])

# ============================================================
# 6) 写附件01 在售SKU清单
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "在售SKU清单"
write_title(ws, "棉朵BloomBaby · 在售SKU清单（基准日2025-11-01；本表为质量标准适用范围判定基表，覆盖辅食/洗护/玩具三品类及体系外SKU）", 10)
ws.append(["SKU编码","商品名称","一级类目","二级类目","生命周期","供应商","主销售渠道","现挂质量标准(旧版)","状态","月均销量(件)"])
style_header(ws, 2, 10)
for s in SKU:
    ws.append(list(s))
autowidth(ws, [11,22,9,12,8,18,22,18,8,12])
wrap_all(ws, 3)
wb.save(os.path.join(ATT,"附件01_在售SKU清单.xlsx"))
print("att01 done")

# ============================================================
# 7) 写附件02 现行企标（清单+指标摘录+口径）
# ============================================================
OLD_METRICS = {
 "QS-FED-2023Q4": [("致病菌","A","GB 4789.4/9/10","不得检出（25g）","AQL1.0"),("菌落总数","A","GB 4789.2","果泥/肉泥≤5000CFU/g；米粉≤20000CFU/g","AQL1.0"),("营养成分","B","配料表+检测","与标示值偏差≤20%","AQL2.5"),("异物","B","目检+过筛","无金属碎屑/毛发","AQL2.5"),("感官","C","感官评定","无异味","AQL4.0"),("净含量","C","称重","±5%","AQL4.0"),("配料标识","C","标签审核","按含量降序","AQL4.0"),("保质期","C","标签审核","≥标示值","AQL4.0")],
 "QS-WASH-2023Q4": [("pH值","A","GB/T 35504","5.0~8.0","全检"),("防腐体系","A","配方审核","符合目录","全检"),("微生物限度","A","GB 15979","不得检出（1g）","AQL1.0"),("有效成分","B","滴定法","≥标示值90%","AQL1.0"),("泡沫度","C","振荡法","±20%","AQL4.0"),("感官","C","感官","无异味","AQL4.0"),("净含量","C","称重","±5%","AQL4.0")],
 "QS-SKN-2022Q4": [("pH值","A","GB/T 35504","4.5~8.0","全检"),("防腐体系","A","配方审核","符合目录","全检"),("微生物限度","A","GB 15979","不得检出（1g）","AQL1.0"),("有效成分","B","滴定法","≥标示值85%","AQL1.0"),("感官","C","感官","无异味","AQL4.0"),("净含量","C","称重","±5%","AQL4.0")],
 "QS-WIP-2024Q1": [("pH值","A","GB/T 35504","4.0~8.0","全检"),("可迁移荧光物","A","GB/T 42078","不得检出","全检"),("菌落总数","A","GB 15979","≤100CFU/g","AQL1.0"),("真菌与酵母","A","GB 15979","≤10CFU/g","AQL1.0"),("过敏原","A","GB/T 32909","按限量表","AQL1.0"),("含水率","B","105℃烘干","≥80%","AQL2.5"),("抽数标识","C","计数","与标示一致","AQL4.0"),("感官","C","感官","无异味","AQL4.0")],
 "QS-LAU-2023Q4": [("pH值","A","GB/T 40105","6.0~9.0","全检"),("有效成分","B","企业方法","≥标示值90%","AQL1.0"),("泡沫度","C","振荡法","±20%","AQL4.0"),("微生物限度","A","GB 15979","不得检出","AQL1.0"),("残留表面活性剂","B","HPLC","≤1.0g/kg","AQL2.5"),("净含量","C","称重","±5%","AQL4.0")],
 "QS-TOY-2023Q4": [("小零件测试","A","EN71-1/CPSIA","适用年龄段零小零件","全检"),("机械强度","A","EN71-1","无破损","AQL1.0"),("拉力","A","EN71-1","≥90N","AQL1.0"),("材料安全","A","EN71-3","符合限量","AQL1.0"),("气味","B","感官+GC","无异味","AQL4.0"),("标识","C","目测","含警示","AQL4.0"),("电气安全","A","GB 6675.2","仅电动玩具","全检")],
 "QS-PPB-2019Q4": [("尺寸","C","卷尺","按规格","AQL4.0"),("甲醛","A","GB 31701","≤20mg/kg","AQL1.0"),("色牢度","B","GB/T 3920","干摩≥4级","AQL2.5"),("pH","B","GB/T 2912","4.0~8.5","AQL2.5")],
 "QS-PPR-2020Q3": [("纸张安全","A","GB 4806.8参照","无荧光剂","AQL1.0"),("印刷油墨","B","迁移试验","符合限量","AQL1.0"),("尺寸","C","卷尺","按规格","AQL4.0"),("异味","B","感官","无异味","AQL4.0")],
}
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "标准清单"
write_title(ws, "棉朵BloomBaby · 辅食/洗护/玩具现行企业质量标准清单（2025-10-31快照，共8份）", 8)
ws.append(["标准编号","标准名称","版本","发布日期","状态","适用二级类目","指标数","备注"])
style_header(ws, 2, 8)
for o in OLD_STD:
    ws.append(list(o))
autowidth(ws, [14,24,9,12,16,30,8,40]); wrap_all(ws,3)
ws2 = wb.create_sheet("指标摘录")
ws2.append(["标准编号","指标名称","等级","测试方法","合格判据","抽样方案"]); style_header(ws2,1,6)
for oid, mets in OLD_METRICS.items():
    for m in mets: ws2.append([oid]+list(m))
autowidth(ws2,[14,22,8,30,34,10]); wrap_all(ws2,2)
ws3 = wb.create_sheet("口径说明")
ws3.append(["说明项","内容"]); style_header(ws3,1,2)
for a,b in [
 ("数据基准","现行企标快照取自ERP质量模块2025-10-31导出；\"已废止\"标准不再参与新版本整合，仅登记处置动作与缺口成因"),
 ("指标等级","A级=安全关键；B级=关键质量特性；C级=一般质量特性（分级规则见附件04 QS-RULE-003）"),
 ("指标摘录用途","摘录表为旧版指标的可追溯底稿；新版本指标以发布包《指标明细》为准，变更须注明依据（QS-RULE-004）；标识/包装/追溯类指标按QS-RULE-010以QS-PUB为唯一判据源"),
 ("版本命名","旧版按发布季度命名vYYYY.Qn；新版统一为QS-<品类>-2026Q1（QS-RULE-001/005）"),
]: ws3.append([a,b])
autowidth(ws3,[16,100]); wrap_all(ws3,2)
wb.save(os.path.join(ATT,"附件02_现行企标摘录.xlsx"))
print("att02 done")

# ============================================================
# 8) 写附件03 产品规格书摘要（关键产品）
# ============================================================
SPEC = [
 ("FD-Rice-1","婴儿米粉1段250g","菌落限值（企标基线）","果泥/肉泥类≤1000CFU/g","GB 4789.2","2025-06投诉后收紧口径"),
 ("FD-Rice-1","婴儿米粉1段250g","净含量","250±12.5g","称重","±5%公差"),
 ("FD-Rice-Org","有机米粉1段","认证","有机认证（待年审）","认证文件","宣称核验项"),
 ("FD-Apple","苹果泥100g×5袋","pH值","4.2~4.8","企标方法","果泥类弱酸性"),
 ("FD-Apple","苹果泥100g×5袋","过敏原","含苹果；麸质-free宣称","配料表","宣称核验"),
 ("FD-Beef","牛肉泥80g","重金属（企标内控）","铅≤0.2mg/kg（严于国标0.3）","GB 5009.12","供应商COA复核"),
 ("FD-Beef","牛肉泥80g","菌落总数","≤1000CFU/g","GB 4789.2","肉泥类判据"),
 ("FD-Probio","益生菌米粉","活菌数","≥1×10⁸CFU/g（保质期内）","企标方法","宣称值"),
 ("FD-Puff","溶豆原味","直径","≤12mm","卡尺","噎住投诉驱动新增规格"),
 ("FD-Puff","溶豆原味","易碎率","≥80%","破碎试验","噎住投诉驱动新增规格"),
 ("FD-Puff-V","溶豆蔬菜味","直径","≤12mm","卡尺","同上"),
 ("FD-Puff-Gift","溶豆礼盒装","包装","复合纸盒+内衬","BOM","停售SKU备查"),
 ("FD-DHA","DHA藻油滴剂","剂型","藻油滴剂30ml","规格书","辅食-保健边界判例"),
 ("FD-DHA","DHA藻油滴剂","DHA含量","≥100mg/日（标示）","检测报告","营养补充类不在QS-FED范围"),
 ("WP-Shower","婴儿洗发沐浴二合一","pH值宣称","5.5~7.0","GB/T 35504","子类分级判据"),
 ("WP-Shower","婴儿洗发沐浴二合一","成分","无硅油/氨基酸表活","配方表","宣称无硅油"),
 ("WP-Shampoo","婴儿山茶花洗发水","pH值宣称","5.5~7.0","GB/T 35504","子类分级判据"),
 ("WP-Cream","婴儿润肤乳","pH值宣称","5.0~6.5","GB/T 35504","护肤类分级判据"),
 ("WP-Ointment","婴儿护臀膏","氧化锌","5.0±1.0%","滴定法","药监备案口径"),
 ("WP-Ointment","婴儿护臀膏","pH值","5.5~7.0","GB/T 35504","弱酸性"),
 ("WP-Wipe","婴儿湿巾80抽","pH值","4.5~7.5","GB/T 35504","2025年投诉后收紧"),
 ("WP-Wipe","婴儿湿巾80抽","抽数","80±4抽","计数","与标示一致±5%"),
 ("WP-Wipe","婴儿湿巾80抽","材质","棉柔无纺布","BOM","无酒精无香精版本"),
 ("WP-Wipe-Mini","婴儿湿巾便携装","抽数","10±1抽","计数","便携装"),
 ("WP-Cotton","棉柔巾大包装","厚度","≥0.45mm/片","测厚","新增厚度判据锚点"),
 ("WP-Laundry","婴儿洗衣液1L","pH值","6.5~8.5","GB/T 40105","沿用判据"),
 ("WP-Laundry2","婴儿洗衣凝珠","单颗净含量","20±1g","称重","凝珠规格"),
 ("WP-Laundry3","洗衣液补充装500ml","容量","500±25ml","称重","待上架预备"),
 ("PB-Bib","婴儿口水巾5条装","尺寸","22×22cm（5条）","卷尺","旧标准QS-PPB已废止"),
 ("PB-Bib","婴儿口水巾5条装","材质","纯棉+PE膜","BOM","防水层"),
 ("PB-Bib2","防水围嘴巾","尺寸","25×25cm","卷尺","同上"),
 ("TY-Block","早教积木100pcs","涂层","水性漆（EN71-3迁移合格）","BOM","涂层附着力新增指标锚点"),
 ("TY-Block","早教积木100pcs","小零件","适用3岁+无小零件","EN 71-1","警示标签"),
 ("TY-Mag","磁力片套装","磁力","标称磁通≤50mT（表面）","检测报告","磁场安全宣称"),
 ("TY-Puzzle","婴儿拼图30片","片数","30片/盒","计数","益智玩具"),
 ("TY-Ball","感统球60cm","直径","60±2cm","卷尺","防爆设计TPE"),
 ("TY-Ball","感统球60cm","气嘴强度","拔出力≥15N","企业方法","气嘴脱落复核"),
 ("TY-Bell","手摇铃","绳索","棉绳长≤180mm","卷尺","绳索长度新增指标锚点"),
 ("TY-Xylophone","婴儿木琴","材质","天然木+水性漆","BOM","EN71-3合格"),
 ("TY-Reader","早教点读机","电气安全","GB 6675.2/IEC 62115","检测报告","电气安全扩展锚点"),
 ("TY-Reader","早教点读机","电池","3×AAA（无锂电）","BOM","适用年龄3+"),
 ("TY-Pen","双语点读笔","电气安全","GB 6675.2/IEC 62115","检测报告","电气安全扩展锚点"),
 ("SMP-01","试用装果泥70g","净含量","70±3.5g","称重","赠品服务类无标准"),
 ("GFT-01","新生儿见面礼盒","内含","试用装湿巾+米粉小样","BOM","礼盒组合判例"),
 ("MZ-01","孕妇骨盆带","尺寸","均码可调","规格书","体系外边界判例"),
]
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "产品规格书摘要"
write_title(ws, "棉朵BloomBaby · 关键产品规格书摘要（2025-10-31，摘自PLM规格书库）", 6)
ws.append(["SKU编码","产品名称","规格项目","规格值","依据/方法","备注"])
style_header(ws, 2, 6)
for r in SPEC: ws.append(list(r))
autowidth(ws, [11,20,18,40,16,30]); wrap_all(ws,3)
wb.save(os.path.join(ATT,"附件03_产品规格书摘要.xlsx"))
print("att03 done")

# ============================================================
# 9) 写附件04 企标编制与发布规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "编制与发布规则"
write_title(ws, "棉朵BloomBaby · 辅食/洗护/玩具企标编制与发布规则（QS-RULE，2025-09-30版）", 3)
ws.append(["规则编号","规则名称","规则内容"])
style_header(ws, 2, 3)
for r in RULES: ws.append(list(r))
autowidth(ws, [14,20,120]); wrap_all(ws,3)
wb.save(os.path.join(ATT,"附件04_企标编制与发布规则.xlsx"))
print("att04 done")

# ============================================================
# 10) 写附件05 质量投诉与退货统计
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "投诉退货明细"
write_title(ws, "棉朵BloomBaby · 质量投诉与退货统计（2024-11~2025-10，按月×一级类目×问题类型，覆盖辅食/洗护/玩具）", 7)
ws.append(["月份","一级类目","问题类型","投诉数","退货数","安全相关数","备注"])
style_header(ws, 2, 7)
for r in COMPLAINT: ws.append(list(r))
autowidth(ws, [10,10,26,8,8,10,24]); wrap_all(ws,3)
ws2 = wb.create_sheet("口径说明")
ws2.append(["说明项","内容"]); style_header(ws2,1,2)
for a,b in [
 ("数据来源","客服工单系统+平台退货后台导出，2024-11-01~2025-10-31；投诉=质量类有效工单，退货=退货原因标记质量问题的单量"),
 ("安全相关","工单文本含人身伤害/安全隐患描述且经客服初步核实计入；含噎住、重金属检出、涂层剥落、绳索脱落、设备发热等"),
 ("分母口径","类目级分析以一级类目投诉/退货合计为准；QS-RULE复审判定按月累计安全相关投诉件数"),
 ("噪声声明","个别月份投诉数为0属正常（该类目当月无质量类工单）；数据未按SKU拆分，类目级分析为准"),
 ("用途","QS-RULE-004：性能类指标修订须以本表投诉数据为依据；判据变更说明须注明对应投诉类型与量级"),
]: ws2.append([a,b])
autowidth(ws2,[16,100]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件05_质量投诉与退货统计.xlsx"))
print("att05 done")

# ============================================================
# 11) 写 deliverable《2026-Q1辅食洗护玩具企标集发布包.xlsx》（7 sheet）
# ============================================================
wb = openpyxl.Workbook()
# Sheet1 发布总表
ws = wb.active; ws.title = "发布总表"
write_title(ws, "棉朵BloomBaby · QS-2026Q1辅食·洗护·玩具企标集发布包·发布总表（统一生效日2026-01-01）", 12)
ws.append(["新标准编号","标准名称","版本","整合动作","来源旧标准","覆盖二级类目","挂载口径","在售SKU数","待上架SKU数","生效日","审批路径","法务会签"])
style_header(ws, 2, 12)
for ns in NEW_STD:
    on=per_std_on.get(ns["code"],0); pd=per_std_pend.get(ns["code"],0)
    ws.append([ns["code"],ns["name"],"v2026Q1",ns["action"],"、".join(ns["src"]) if ns["src"] else "—（新建）",
               "、".join(ns["scope"]),("品类标准" if ns["code"]!="QS-PUB-2026Q1" else "公共层（不计品类覆盖）"),
               on,pd,ns["eff"],ns["approval"],"是" if ns["legal"] else "否"])
autowidth(ws,[15,36,9,9,26,34,18,9,10,11,20,9]); wrap_all(ws,3)
# Sheet2 指标判据矩阵（34行×6标准）
ws = wb.create_sheet("指标判据矩阵")
write_title(ws, "棉朵BloomBaby · QS-2026Q1企标集·跨品类指标判据矩阵（判据差异对照；—=该标准无此指标）", 9)
ws.append(["指标域","指标名称"]+[n["code"].replace("QS-","").replace("-2026Q1","") for n in NEW_STD]+["判据差异说明"])
style_header(ws, 2, 9)
# mk -> {std_code: metric}
mk_map = defaultdict(dict)
for ns in NEW_STD:
    for m in ns["metrics"]:
        mk_map[m[0]][ns["code"]] = m
DIFF_NOTE = {
 "ph":"pH判据三档分级：WASH洗发沐浴5.5~7.0/护肤4.5~7.5、WIP 4.5~7.5、LAU 6.5~8.5",
 "total_plate":"微生物判据按品类分级：FED按剂型分档、WIP≤100CFU/g、WASH/LAU不得检出",
 "allergen":"致敏原/过敏原双名同指标：WASH 26种香精香料限量、WIP香精香料限量",
 "active_content":"有效成分判据：WASH≥90%（新增护肤宣称核验）、LAU≥90%沿用",
 "foam":"泡沫度判据一致（±20%），WASH/LAU共用",
 "sensory":"感官指标各品类口径不同：FED无异味/腐败、WASH分层结块、WIP色差、TOY刺激性异味",
}
for mk,dom,name in MK_INFO:
    row=[dom,name]
    for ns in NEW_STD:
        m=mk_map.get(mk,{}).get(ns["code"])
        row.append(f"{m[4]}｜{m[2]}级" if m else "—")
    row.append(DIFF_NOTE.get(mk,""))
    ws.append(row)
autowidth(ws,[10,22,26,26,26,26,26,26,40]); wrap_all(ws,3)
# Sheet3 指标明细
ws = wb.create_sheet("指标明细")
ws.append(["标准编号","指标名称","等级","测试方法","合格判据","抽样方案","相对旧版变更说明"]); style_header(ws,1,7)
for ns in NEW_STD:
    for m in ns["metrics"]:
        ws.append([ns["code"],m[1],m[2],m[3],m[4],m[5],m[6]])
autowidth(ws,[15,30,7,28,44,12,44]); wrap_all(ws,2)
# Sheet4 适用SKU映射
ws = wb.create_sheet("适用SKU映射")
ws.append(["SKU编码","商品名称","一级类目","二级类目","状态","品类标准","公共层QS-PUB","原挂标准(旧版)","变更说明"]); style_header(ws,1,9)
for s in SKU:
    code,name,l1,l2,life,sup,ch,old,st,sales=s
    q=sku_cat_qs(s); pub=sku_pub(s)
    cat = q if q else "—（无品类标准）"
    pstr = "挂载" if pub else "—（l1不在集内）"
    if st=="停售":
        chg="停售不计适用（挂载记录保留备查）"
    elif q is None and pub:
        chg="部分覆盖：仅QS-PUB，列入覆盖缺口"
    elif q is None and not pub:
        chg="无适用标准，列入覆盖缺口"
    elif old in ("（未挂载）","（无标准）"):
        chg="新纳入（原未挂载）"
    else:
        chg="版本更新"
    ws.append([code,name,l1,l2,st,cat,pstr,old,chg])
autowidth(ws,[11,20,9,12,8,18,16,18,26]); wrap_all(ws,2)
# Sheet5 覆盖缺口清单
ws = wb.create_sheet("覆盖缺口清单")
write_title(ws, "棉朵BloomBaby · QS-2026Q1企标集·覆盖缺口清单（在售+待上架口径）", 5)
ws.append(["序号","类型","对象","说明","处置建议"]); style_header(ws,2,5)
ri=0
for s in gap_partial:
    ri+=1
    if s[3]=="口水巾":
        advice="口水巾旧标准QS-PPB-2019Q4已废止(2023-06-30)但品类在售：建议并入QS-WIP湿巾类（材质/尺寸判据相近）或QS-WASH另行立项；过渡期仅QS-PUB公共层挂载"
    else:
        advice="DHA藻油滴剂属辅食-保健食品边界：建议移出辅食企标体系按保健食品另行立项，或评估扩入QS-FED适用范围（需法务会签）"
    ws.append([ri,"部分覆盖（仅QS-PUB）",f"{s[0]} {s[1]}",
               f"一级类目={s[2]}，二级类目={s[3]}，无品类标准，仅公共层QS-PUB挂载",
               advice])
for s in gap_full:
    ri+=1
    if s[2]=="赠品服务":
        advice="试用装/礼盒随母体产品流通但无独立品类标准：建议按QS-RULE-007评估并入对应母标准（试用装果泥→QS-FED、试用装湿巾→QS-WIP、礼盒按内含SKU逐一挂载）或专项立项"
    else:
        advice="孕产妇用品超出0-6岁婴幼儿产品边界：建议移出本企标体系管辖范围，或另行立项《孕产妇用品质量标准》"
    ws.append([ri,"无适用标准（体系外）",f"{s[0]} {s[1]}",
               f"一级类目={s[2]}，二级类目={s[3]}，不在集内l1范围，无任何标准挂载",
               advice])
for s in stopped:
    ri+=1
    ws.append([ri,"停售SKU（不计适用）",f"{s[0]} {s[1]}",
               "状态=停售，按QS-RULE-007不计入适用SKU数量；标准挂载记录保留备查",
               "维持挂载备查，恢复销售前复核标准版本"])
ws.append([ri+1,"口径说明","—","适用SKU=在售+待上架（待上架标注预备）；停售SKU不计；品类覆盖=至少挂载1条品类标准；QS-PUB公共层全员挂载不计入覆盖判定",
           "见QS-RULE-007/010与本包统计汇总"])
autowidth(ws,[6,22,26,64,56]); wrap_all(ws,2)
# Sheet6 审批与发布计划
ws = wb.create_sheet("审批与发布计划")
ws.append(["新标准编号","审批链","法务会签","计划完成审批","统一生效日","ERP切换窗口","版本同步确认(QS-RULE-010)","发布前核验(QS-RULE-009)"]); style_header(ws,1,8)
for ns in NEW_STD:
    if ns["approval"]=="质量总监批准":
        chain="品控中心→品类负责人→质量总监→ERP发布"
    elif ns["legal"]:
        chain="品控中心→品类负责人→质量总监→法务部会签→总经理批准→ERP发布"
    else:
        chain="品控中心→品类负责人→质量总监→总经理批准→ERP发布"
    ws.append([ns["code"],chain,"是" if ns["legal"] else "否","2025-12-15前","2026-01-01",
               "2025-12-20~12-31","版本号/生效日/切换窗口与集内一致；未按期完成则整集顺延",
               "标准文本/适用SKU清单/审批记录/生效日+标准矩阵+版本同步确认单 齐备"])
autowidth(ws,[15,52,9,14,11,16,44,52]); wrap_all(ws,2)
# Sheet7 统计汇总
ws = wb.create_sheet("统计汇总")
ws.append(["统计项","数值","口径/分母","备注"]); style_header(ws,1,4)
sum_rows=[
 ("SKU清单总数",total,"附件01全部记录",f"在售{len(on_sale)}/待上架{len(pending)}/停售{len(stopped)}"),
 ("在售SKU数",len(on_sale),"附件01状态=在售",f"占总数{pct(len(on_sale),total)}"),
 ("待上架SKU数",len(pending),"附件01状态=待上架","按QS-RULE-007预备挂载"),
 ("停售SKU数",len(stopped),"附件01状态=停售","不计入适用数量"),
 ("适用SKU分母（在售+待上架）",len(active),"附件01状态=在售或待上架",f"集内口径（l1∈辅食/洗护/玩具）={len(in_scope_active)}"),
 ("品类标准覆盖SKU数",len(covered),"分母=在售+待上架40",pct(len(covered),len(active))+"；集内口径"+pct(len(covered),len(in_scope_active))),
 ("覆盖缺口SKU数",len(gaps),"在售+待上架中无品类标准",f"部分覆盖(仅QS-PUB){len(gap_partial)}条：{('、'.join(s[0] for s in gap_partial))}；完全无标准{len(gap_full)}条：{('、'.join(s[0] for s in gap_full))}"),
 ("旧标准总数",len(OLD_STD),"附件02清单",f"生效中{sum(1 for o in OLD_STD if o[4]=='生效中')}/已废止{sum(1 for o in OLD_STD if '废止' in o[4])}"),
 ("新发布标准数",len(NEW_STD),"本发布包","5品类标准+1公共层QS-PUB"),
 ("整合动作-修订",act_cnt.get("修订",0),"新标准条数","FED/WIP/TOY"),
 ("整合动作-沿用",act_cnt.get("沿用",0),"新标准条数","LAU（仅版本同步）"),
 ("整合动作-合并",act_cnt.get("合并",0),"新标准条数","WASH+SKN→WASH"),
 ("整合动作-新建",act_cnt.get("新建",0),"新标准条数","PUB（公共层）"),
 ("整合动作-废止维持",sum(1 for v in old_action.values() if '废止' in v),"旧标准条数","PPR/QS-PPB"),
 ("质量指标总数",metric_total,"全部新标准指标行",f"A级{lvl_cnt.get('A',0)}/B级{lvl_cnt.get('B',0)}/C级{lvl_cnt.get('C',0)}"),
 ("指标判据矩阵行数",len(MK_INFO),"跨品类判据差异对照","同名mk跨标准判据并列"),
 ("法务会签标准数",legal_cnt,f"分母=新标准{len(NEW_STD)}",pct(legal_cnt,len(NEW_STD))),
 ("质量总监批准标准数",sum(1 for n in NEW_STD if n["approval"]=="质量总监批准"),f"分母=新标准{len(NEW_STD)}","QS-LAU沿用无指标变更"),
 ("投诉数据总行数",len(COMPLAINT),"附件05明细",f"投诉合计{tot_comp}件/质量退货合计{tot_ret}件/安全相关合计{safe_cnt}件"),
 ("在售SKU月均销量合计",tot_sales,"附件01在售SKU月均销量","类目级退货率分析基数"),
]
for a,b,c,d in sum_rows: ws.append([a,b,c,d])
ws.append([])
ws.append(["二级类目","品类标准","在售SKU数","待上架SKU数","QS-PUB挂载"]); style_header(ws,ws.max_row,5)
cat_rows = sorted({s[3] for s in SKU})
for l2 in cat_rows:
    sub=[s for s in SKU if s[3]==l2]
    q=L2_TO_QS.get(l2,"—（无品类标准）")
    on=sum(1 for s in sub if s[8]=="在售"); pd=sum(1 for s in sub if s[8]=="待上架")
    pb=sum(1 for s in sub if sku_pub(s) and s[8] in ("在售","待上架"))
    ws.append([l2,q,on,pd,pb])
autowidth(ws,[30,12,40,60,14]); wrap_all(ws,2)
wb.save(os.path.join(DEL,"2026-Q1辅食洗护玩具企标集发布包.xlsx"))
print("deliverable done")
