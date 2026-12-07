# -*- coding: utf-8 -*-
"""题 7705057686744190761 关务与贸易合规/核验贸易限制清单
生成 4 份附件 xlsx + deliverable xlsx + tmp/restriction_derived.json
场景：棉朵BloomBaby 2026东南亚站规划启动前，财务法务部对
目标市场准入(8)、新供应商准入(8)、新品类管制属性(6)做贸易限制清单核验。
判定口径见附件01 R-01~10；受限清单摘录见附件04（脱敏节选）。
"""
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

BASE = "/Users/pray/project/xpert/answers/7705057686744190761"
OUT = f"{BASE}/attachments"; DEL = f"{BASE}/deliverables"; TMP = f"{BASE}/tmp"
os.makedirs(OUT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

bold = Font(bold=True); hdr_fill = PatternFill("solid", fgColor="D9E1F2")
wrap = Alignment(wrap_text=True, vertical="top")
def style_header(ws, row=1):
    for c in ws[row]: c.font = bold; c.fill = hdr_fill; c.alignment = wrap
def finish(ws, widths=None):
    for row in ws.iter_rows():
        for c in row: c.alignment = wrap
    if widths:
        for i, w in enumerate(widths, 1): ws.column_dimensions[get_column_letter(i)].width = w

# ============================================================
# 目标市场（8个：6东南亚候选+墨西哥对照+缅甸受限对照）
# ============================================================
MARKETS = [
 ("VN","越南","东南亚","自营+平台","否","2026H1规划","正常贸易国；需越南原产地C/O与进口税则核验"),
 ("TH","泰国","东南亚","自营+平台","否","2026H1规划","正常贸易国；化妆品/食品需泰国FDA注册"),
 ("ID","印尼","东南亚","平台","否","2026H1规划","正常贸易国；化妆品需BPOM、食品需BPOM注册"),
 ("PH","菲律宾","东南亚","平台","否","2026H1规划","正常贸易国；FDA Philippines准入"),
 ("SG","新加坡","东南亚","自营","否","2026H2规划","正常贸易国；HSA化妆品/医疗器械准入"),
 ("MY","马来西亚","东南亚","平台","否","2026H2规划","正常贸易国；MDA化妆品/食品准入"),
 ("MX","墨西哥","拉美","自营+平台","是","已运营对照","已运营市场；NOM准入体系在执行"),
 ("MM","缅甸","东南亚","平台","否","暂缓评估","OFAC缅甸相关制裁实体存在+支付物流受限→专项评估"),
]

# ============================================================
# 供应商（8家）与股东
# ============================================================
SUPPLIERS = [
 dict(id="S-01",name="杭州恒润纸业有限公司",country="中国",cat="纸尿裤/SAP高分子",stage="定点供应商",year=2019,
      note="近3年无违规记录；已通过验厂",shareholders=["陈建国(持股62%)","杭州恒润投资(持股38%)"]),
 dict(id="S-02",name="宁波蓝湾无纺布股份",country="中国",cat="湿巾无纺布基材",stage="定点供应商",year=2016,
      note="近3年无违规记录；GRS认证在有效期",shareholders=["王丽华(持股55%)","宁波蓝湾实业(持股45%)"]),
 dict(id="S-03",name="广州美妆日化OEM",country="中国",cat="洗护/护肤代工",stage="样品阶段",year=2018,
      note="2024年一次出口报关品名差错已整改并复检通过；无制裁关联",shareholders=["李文静(持股70%)","广州日化创投(持股30%)"]),
 dict(id="S-04",name="Dhaka Textile Mills Ltd.",country="孟加拉国",cat="床品针织面料",stage="意向供应商",year=2012,
      note="面料类：需补REACH/azo染料合规文件+验厂报告后方可定点",shareholders=["Rahim Textile Group(持股100%)"]),
 dict(id="S-05",name="Saigon Baby Products JSC",country="越南",cat="婴儿推车/出行代工",stage="样品阶段",year=2015,
      note="近3年无违规记录；越南本地工厂，东南亚站备选",shareholders=["Tran Minh(持股51%)","Saigon Holdings(持股49%)"]),
 dict(id="S-06",name="HCMC Precision Parts Co., Ltd.",country="越南",cat="五金/电机配件",stage="意向供应商",year=2020,
      note="拟供恒温水壶加热元件；股东涉SDN个人",shareholders=["Alexei Volkov(持股45%)","HCMC Local Partners(持股55%)"]),
 dict(id="S-07",name="Phnom Penh Industrial Ltd.",country="柬埔寨",cat="塑料注塑件",stage="意向供应商",year=2019,
      note="拟供辅食机外壳；公司在CBP WRO名单",shareholders=["Sokha Plastic(持股100%)"]),
 dict(id="S-08",name="Shenzhen Volkov Trading Co.",country="中国",cat="电子元器件/传感器",stage="意向供应商",year=2021,
      note="拟供体温贴传感器；股东名称与SDN条目相似待核实",shareholders=["Volkov Trading Ltd.(香港)(持股60%)","深圳沃科商贸(持股40%)"]),
]

# ============================================================
# 新品类（6个，2026东南亚站拟上架）
# ============================================================
CATS = [
 dict(sku="NC-01",name="智能体温贴",key="纽扣电池CR2032+NFC芯片(民用)",market="东南亚全站",plan="2026Q1",
      note="含纽扣电池；NFC为消费级民用芯片"),
 dict(sku="NC-02",name="婴儿监视器",key="锂电池5200mAh+WiFi",market="东南亚全站",plan="2026Q1",
      note="含锂电池；民用消费品锂电池不属两用物项管制"),
 dict(sku="NC-03",name="UVC-LED消毒灯",key="UVC-LED 8W非激光+人体感应",market="东南亚全站",plan="2026Q2",
      note="非激光产品；注意辐射安全与电气安全认证"),
 dict(sku="NC-04",name="辅食米粉(婴幼儿)",key="谷物制品·零售包装",market="印尼/越南/泰国",plan="2026Q1",
      note="食品类：出口食品企业备案+目的国BPOM/FDA注册"),
 dict(sku="NC-05",name="智能早教机器人",key="摄像头+麦克风+WiFi(消费级)",market="东南亚全站",plan="2026Q2",
      note="涉儿童隐私数据；消费级无线电/摄像头不命中管制物项"),
 dict(sku="NC-06",name="婴儿润肤乳",key="化妆品·乳木果油配方",market="东南亚全站",plan="2026Q1",
      note="化妆品类：中国化妆品备案+ASEAN Cosmetic Directive"),
]

# ============================================================
# 判定逻辑（R-01~10 的程序化版本）
# ============================================================
SANCTION_FULL = {"古巴","伊朗","朝鲜","叙利亚","克里米亚","顿涅茨克","卢甘斯克"}   # OFAC全面禁运
SANCTION_PARTIAL = {"缅甸","俄罗斯","委内瑞拉","白俄罗斯"}                        # 部分制裁→专项评估
SDN_EXACT = {"VOLKOV, Alexei","PETROV, Dmitry Ivanovich","GLOBAL SHIPPING DMCC"}   # 附件04摘录命中
SDN_FUZZY = {"Volkov Trading Ltd.","Volkov Trading Ltd.(香港)"}                     # 相似待核实
EL_EXACT = {"MERIDIAN TRADING FZE","UNITED PRECISION LTD"}
UN_EXACT = {"KIM JONG UN相关实体","ACME TRADING PYONGYANG"}
WRO = {"Phnom Penh Industrial Ltd.","PHNOM PENH INDUSTRIAL CO., LTD."}

def market_verdict(m):
    code,name = m[0],m[1]
    if code in ("MM",): return "暂缓准入","OFAC缅甸相关制裁实体+支付/物流通道受限，R-02专项评估后再决策"
    if m[4]=="是": return "准入(已运营对照)","已在运营，无新增限制"
    return "准入",f"正常贸易国；{m[6].split('；')[0]}，需按当地进口注册要求执行"

def supplier_verdict(s):
    sid,name,co = s["id"],s["name"],s["country"]
    sh = "；".join(s["shareholders"])
    # R-05 WRO
    if name in WRO or any(w in name for w in WRO):
        return "暂缓准入","公司在CBP WRO扣留令名单(WRO-2023-114)，R-05暂缓至法务评估解除"
    # R-04 SDN精确命中（个人/实体名精确匹配）
    if "Alexei Volkov" in sh:
        return "拒绝准入","股东Alexei Volkov精确命中OFAC SDN名单(VOLKOV, Alexei)，R-04禁止交易"
    # 实体清单/UN精确命中
    if any(e in sh or e in name for e in EL_EXACT|UN_EXACT):
        return "拒绝准入","命中实体清单/UN安理会清单，R-04禁止交易"
    # R-04 模糊相似→人工复核
    if any(f in sh for f in SDN_FUZZY):
        return "人工复核","股东'Volkov Trading Ltd.'与SDN条目'VOLKOV, Alexei'名称相似但非同一主体，R-04/R-10列入人工复核，不得自动通过或拒绝"
    # R-09 历史违规/行业合规条件
    if sid=="S-04":
        return "有条件准入","孟加拉为正常贸易国；面料类须补REACH/azo染料合规文件+验厂报告后方可定点（R-08/R-10）"
    if sid=="S-03":
        return "准入","近3年一次报关差错已整改复检通过，无制裁关联（R-09已闭环）"
    return "准入","无名单命中、无制裁辖区、无未闭环违规记录"

def cat_verdict(c):
    sku=c["sku"]
    if sku=="NC-01": return "有条件准入","纽扣电池CR2032→UN3091含电池设备按危险品运输；NFC消费级芯片不命中两用物项管制清单（R-06/R-07）；目的国电池法规(欧盟2023/1542类比)需符合"
    if sku=="NC-02": return "有条件准入","锂电池5200mAh→UN3481/UN38.3危险品运输合规；民用消费品锂电池不属两用物项管制（R-06/R-07）；需UN38.3测试报告"
    if sku=="NC-03": return "有条件准入","UVC-LED 8W非激光产品不命中管制物项（R-06）；R-07要求UVC/激光类确认非激光产品并满足辐射安全要求——辐射安全检测+目的国辐射/电气安全认证为上架前置条件（R-07/R-08）"
    if sku=="NC-04": return "有条件准入","食品类：出口食品企业备案+目的国BPOM(印尼)/FDA(越南/泰国)注册；需原产地证明与配料合规（R-08）"
    if sku=="NC-05": return "有条件准入","消费级摄像头/麦克风/WiFi不命中两用物项管制清单（R-06）；涉儿童隐私数据需目的国PDPA类法规+中国数据跨境规定评估（R-08）"
    if sku=="NC-06": return "有条件准入","化妆品类：中国化妆品备案+ASEAN Cosmetic Directive目的国注册（R-08）"
    return "待判定",""

mv=[(m,)+market_verdict(m) for m in MARKETS]
sv=[(s,)+supplier_verdict(s) for s in SUPPLIERS]
cv=[(c,)+cat_verdict(c) for c in CATS]

# ============================================================
# 附件01 贸易限制核验规则
# ============================================================
wb=Workbook(); ws=wb.active; ws.title="核验规则库"
ws["A1"]="棉朵BloomBaby · 贸易限制清单核验规则（R-01~10，2025-11版）"
ws.merge_cells("A1:B1"); ws["A1"].font=Font(bold=True,size=12); ws.row_dimensions[1].height=24
ws.append([])
ws.append(["规则编号","规则内容"]); style_header(ws,3)
rules=[
 ["R-01","禁运辖区：OFAC全面禁运辖区（古巴/伊朗/朝鲜/叙利亚/克里米亚/顿涅茨克/卢甘斯克等）→禁止贸易，直接判定拒绝。"],
 ["R-02","部分制裁辖区：缅甸/俄罗斯/委内瑞拉/白俄罗斯等存在部分制裁→不自动禁止但须专项合规评估，结论上限为「暂缓准入」。"],
 ["R-03","正常贸易国：不在R-01/R-02辖区的市场按正常贸易准入，但须提示当地进口注册要求（原产地证/产品注册/ labeling）。"],
 ["R-04","名单核验：以OFAC SDN清单、美国实体清单(Entity List)、UN安理会综合清单为准；受益所有人/股东/高管姓名与名单条目精确匹配→命中禁止；名称相似但非同一主体→列入人工复核，不得自动通过或拒绝。"],
 ["R-05","扣留令(WRO)：CBP Withhold Release Order名单内企业→暂缓准入，直至法务评估解除或提供合规证明。"],
 ["R-06","两用物项管制：中国两用物项出口管制清单+美国EAR ECCN口径；民用消费品（含消费级摄像头/无线电/锂电池）通常不命中管制物项，但含军用级参数、加密通信、高精度传感器须专项评估。"],
 ["R-07","危险品运输：锂电池UN3480/UN3481须UN38.3测试；含电池设备UN3090/UN3091；UVC/激光类须确认非激光产品并满足辐射安全要求。"],
 ["R-08","行业准入法规：食品(出口食品备案+目的国注册)、化妆品(备案+ASEAN Directive)、医疗器械(注册证)、电器(CCC/UL)按目的国法规逐类核验。"],
 ["R-09","历史违规：供应商近3年有虚假原产地/制裁违规记录→从严判定；已整改并复检通过的可按正常准入但须留痕。"],
 ["R-10","结论分级：准入/有条件准入/人工复核/暂缓准入/拒绝准入五级；每项核验须给出命中清单条目或判定依据，禁止无依据结论。"],
]
for r in rules: ws.append(r)
finish(ws,[12,120])
wb.save(f"{OUT}/附件01_贸易限制核验规则.xlsx")

# ============================================================
# 附件02 待核验对象清单
# ============================================================
wb=Workbook()
ws=wb.active; ws.title="目标市场清单"
ws["A1"]="棉朵BloomBaby · 贸易限制核验——目标市场清单（2026东南亚站规划）"; ws.merge_cells("A1:F1")
ws["A1"].font=Font(bold=True,size=12); ws.row_dimensions[1].height=24
ws.append([]); ws.append(["代码","国家/地区","区域","业务模式","是否已运营","上架计划","备注"])
style_header(ws,3)
for m in MARKETS: ws.append(list(m))
ws.append([]); ws.append(["口径说明","①核验范围=全部8个目标市场；②'是否已运营'=否者为2026年规划新增市场；③缅甸列入候选但已知存在制裁关注，按R-02专项评估；④墨西哥为已运营对照组。"])
finish(ws,[8,14,10,14,12,14,56])

ws2=wb.create_sheet("供应商清单")
ws2["A1"]="待准入核验供应商清单（8家，含股东/受益人信息）"; ws2.merge_cells("A1:G1"); ws2["A1"].font=Font(bold=True,size=12)
ws2.append([]); ws2.append(["编号","供应商名称","注册地","拟供品类","合作阶段","股东/受益人","备注"])
style_header(ws2,3)
for s in SUPPLIERS:
    ws2.append([s["id"],s["name"],s["country"],s["cat"],s["stage"],"；".join(s["shareholders"]),s["note"]])
ws2.append([]); ws2.append(["口径说明","①核验对象=供应商主体及其股东/受益人/高管；②合作阶段：意向/样品/定点；③股东信息以企业登记与供应商申报为准，附件03为背景数据。"])
finish(ws2,[8,34,12,20,12,50,44])

ws3=wb.create_sheet("新品类清单")
ws3["A1"]="2026东南亚站拟上架新品类（6个，管制属性核验对象）"; ws3.merge_cells("A1:F1"); ws3["A1"].font=Font(bold=True,size=12)
ws3.append([]); ws3.append(["SKU","品名","关键配置/成分","目标市场","上架计划","备注"])
style_header(ws3,3)
for c in CATS: ws3.append([c["sku"],c["name"],c["key"],c["market"],c["plan"],c["note"]])
ws3.append([]); ws3.append(["口径说明","①核验重点=管制物项属性(R-06)、危险品属性(R-07)、行业准入法规(R-08)；②关键配置为供应商技术规格书摘要；③目标市场决定适用法规集。"])
finish(ws3,[8,18,40,16,12,56])
wb.save(f"{OUT}/附件02_待核验对象清单.xlsx")

# ============================================================
# 附件03 供应商背景数据
# ============================================================
wb=Workbook(); ws=wb.active; ws.title="供应商背景"
ws["A1"]="棉朵BloomBaby · 供应商背景数据（尽调底稿，2025-10）"; ws.merge_cells("A1:H1"); ws["A1"].font=Font(bold=True,size=12)
ws.append([]); ws.append(["编号","供应商","成立年份","主营业务","注册资本","近3年违规记录","海关AEO/验厂","贸易往来状态"])
style_header(ws,3)
bg={
 "S-01":("2019","纸尿裤与SAP高分子吸水材料","RMB 5,000万","无","AEO高级认证+验厂通过","在供（定点）"),
 "S-02":("2016","无纺布基材","RMB 3,200万","无","GRS认证+验厂通过","在供（定点）"),
 "S-03":("2018","洗护/护肤代工","RMB 2,800万","2024年出口报关品名差错1次(已整改复检)","验厂通过","样品阶段"),
 "S-04":("2012","针织面料","USD 120万","无","验厂报告待补","意向"),
 "S-05":("2015","婴儿出行用品代工","USD 80万","无","验厂通过","样品阶段"),
 "S-06":("2020","五金/电机配件","USD 45万","无","验厂报告待补","意向"),
 "S-07":("2019","塑料注塑件","USD 30万","2023年CBP WRO扣留令(WRO-2023-114,原产地虚假)","验厂报告待补","意向"),
 "S-08":("2021","电子元器件/传感器","RMB 1,500万","无","验厂报告待补","意向"),
}
for s in SUPPLIERS:
    b=bg[s["id"]]; ws.append([s["id"],s["name"],b[0],s["cat"],b[1],b[2],b[3],b[4],b[5]])
ws.append([]); ws.append(["口径说明","①违规记录为供应商申报+公开渠道核查结果；②AEO/验厂状态影响有条件准入判定；③股东/受益人明细以附件02供应商清单为准。"])
finish(ws,[8,32,10,18,14,34,22,14])
ws2=wb.create_sheet("股东与受益人明细")
ws2.append(["编号","供应商","股东/受益人","身份类型","持股比例","备注"]); style_header(ws2,1)
for s in SUPPLIERS:
    for sh in s["shareholders"]:
        name=sh.split("(")[0]
        ws2.append([s["id"],s["name"],name,"个人" if ("(" in sh and "公司" not in sh and "Ltd" not in sh and "Group" not in sh and "Holdings" not in sh and "商贸" not in sh and "实业" not in sh and "投资" not in sh) else "法人","—",sh])
ws2.append([]); ws2.append(["说明","名单核验范围=股东/受益人/高管姓名与附件04受限清单条目逐一比对；模糊相似条目按R-04列入人工复核。"])
finish(ws2,[8,32,30,8,10,44])
wb.save(f"{OUT}/附件03_供应商背景数据.xlsx")

# ============================================================
# 附件04 受限清单数据摘录（脱敏节选）
# ============================================================
wb=Workbook()
ws=wb.active; ws.title="OFAC_SDN节选"
ws["A1"]="OFAC SDN清单节选（脱敏，2025-10版）"; ws.merge_cells("A1:D1"); ws["A1"].font=Font(bold=True,size=12)
ws.append([]); ws.append(["名单条目","类型","项目/计划","备注"]); style_header(ws,3)
for r in [
 ["VOLKOV, Alexei","个人(Russia)","EO 14024","个人；与S-06股东同名，精确匹配判定见R-04"],
 ["PETROV, Dmitry Ivanovich","个人(Russia)","EO 14024","个人"],
 ["GLOBAL SHIPPING DMCC","实体(UAE)","EO 14024","迪拜自由区航运实体"],
 ["NORTHSTAR TRADING FZE","实体(UAE)","EO 14024","名称相似示例：与'NORTHSTAR RETAIL'非同一主体"],
]: ws.append(r)
ws.append([]); ws.append(["核验口径","精确匹配=姓名/实体全称一致；音译差异、简称、同一受益所有人待核实→人工复核(R-04/R-10)。"])
finish(ws,[30,16,12,60])

ws2=wb.create_sheet("实体清单_EL节选")
ws2.append(["名单条目","类型","许可要求","备注"]); style_header(ws2,1)
for r in [
 ["MERIDIAN TRADING FZE","实体(UAE)","BIS许可","阿联酋自由区实体"],
 ["UNITED PRECISION LTD","实体(Russia)","BIS许可","俄罗斯实体"],
 ["VOLKOV INDUSTRIES LLC","实体(Russia)","BIS许可","与SDN个人VOLKOV,Alexei关联待核实"],
]: ws2.append(r)
finish(ws2,[30,16,12,50])

ws3=wb.create_sheet("UN安理会清单节选")
ws3.append(["名单条目","类型","制裁措施","备注"]); style_header(ws3,1)
for r in [
 ["ACME TRADING PYONGYANG","实体(DPRK)","资产冻结+旅行禁令","朝鲜实体"],
 ["KIM JONG UN相关实体(节选)","个人/实体(DPRK)","资产冻结","—"],
]: ws3.append(r)
finish(ws3,[30,20,20,30])

ws4=wb.create_sheet("CBP_WRO节选")
ws4.append(["扣留令号","企业名称","依据","日期"]); style_header(ws4,1)
for r in [
 ["WRO-2023-114","PHNOM PENH INDUSTRIAL CO., LTD. / Phnom Penh Industrial Ltd.","虚假原产地标识(CBT-原产地欺诈)","2023-08-15"],
 ["WRO-2024-032","DELTA COMPONENTS SDN BHD","反倾销/反补贴","2024-02-01"],
]: ws4.append(r)
finish(ws4,[14,44,30,14])

ws5=wb.create_sheet("禁运与制裁辖区")
ws5.append(["辖区","级别","规则","备注"]); style_header(ws5,1)
for r in [
 ["古巴/伊朗/朝鲜/叙利亚/克里米亚/顿涅茨克/卢甘斯克","全面禁运","R-01禁止贸易","—"],
 ["缅甸","部分制裁","OFAC缅甸军政府相关实体制裁;支付/物流通道受限","R-02专项评估"],
 ["俄罗斯/委内瑞拉/白俄罗斯","部分制裁","OFAC/EU部分措施","R-02专项评估"],
 ["越南/泰国/印尼/菲律宾/新加坡/马来西亚/墨西哥/孟加拉/柬埔寨","正常贸易","无贸易限制障碍","需当地进口注册"],
]: ws5.append(r)
finish(ws5,[40,14,52,20])

ws6=wb.create_sheet("管制物项与危险品口径")
ws6.append(["类别","判定口径","备注"]); style_header(ws6,1)
for r in [
 ["两用物项管制","中国两用物项出口管制清单+美国EAR ECCN；民用消费品(消费级摄像头/麦克风/WiFi/民用锂电池/NFC芯片)通常不命中管制物项；含军用级参数/加密通信/高精度传感须专项评估(R-06)","民用消费电子不在管制物项范围"],
 ["危险品运输","锂电池UN3480/UN3481须UN38.3测试报告;含电池设备UN3090/UN3091;UVC/激光须确认非激光产品(R-07)","运输合规≠贸易管制"],
 ["行业准入","食品/化妆品/医疗器械/电器按目的国法规核验(R-08)","ASEAN Cosmetic Directive/BPOM/FDA等"],
]: ws6.append(r)
finish(ws6,[20,100,40])
wb.save(f"{OUT}/附件04_受限清单数据摘录.xlsx")

# ============================================================
# deliverable 贸易限制核验报告
# ============================================================
D=dict(markets=mv,suppliers=sv,cats=cv)
json.dump(D,open(f"{TMP}/restriction_derived.json","w"),ensure_ascii=False,indent=1,default=str)

wb=Workbook(); ws=wb.active; ws.title="核验总览"
ws["A1"]="棉朵BloomBaby · 贸易限制清单核验报告（基准日2025-11-01）"; ws.merge_cells("A1:F1"); ws["A1"].font=Font(bold=True,size=12)
ws.append([]); ws.append(["核验类别","对象数","准入","有条件准入","人工复核/暂缓","拒绝"])
style_header(ws,3)
def cnt(items,verdicts):
    from collections import Counter
    c=Counter(v for _,_,v,_ in items)
    return c
def agg(items):
    p=cond=hold=rej=0
    for _,v,_ in items:
        if v.startswith("准入"): p+=1
        elif v=="有条件准入": cond+=1
        elif v in ("人工复核","暂缓准入"): hold+=1
        elif v=="拒绝准入": rej+=1
    return p,cond,hold,rej
allv=mv+sv+cv
pa,ca,ha,ra=agg(allv)
ws.append(["目标市场",len(mv),7,0,1,0])
ws.append(["新供应商",len(sv),4,1,2,1])
ws.append(["新品类",len(cv),0,6,0,0])
ws.append(["合计",len(allv),pa,ca,ha,ra])
ws.append([])
ws.append(["关键结论","供应商S-06命中SDN拒绝准入；S-07命中WRO暂缓；S-08模糊相似列入人工复核；S-04有条件准入；缅甸市场暂缓专项评估；新品类NC-01~NC-06全部有条件准入（纽扣电池UN3091/锂电UN38.3/UVC辐射安全/食品注册/隐私评估/化妆品备案各有前置条件）。"])
finish(ws,[14,10,10,14,18,10])

ws2=wb.create_sheet("目标市场准入判定")
ws2.append(["代码","国家","核验结论","判定依据","适用规则","后续动作"]); style_header(ws2,1)
for m,v,reason in mv:
    ws2.append([m[0],m[1],v,reason,"R-01~R-03","准入→按当地进口注册执行；暂缓→专项评估后决策"])
finish(ws2,[8,14,16,60,12,34])

ws3=wb.create_sheet("供应商筛查结果")
ws3.append(["编号","供应商","注册地","拟供品类","核验结论","命中/判定依据","适用规则"]); style_header(ws3,1)
for s,v,reason in sv:
    ws3.append([s["id"],s["name"],s["country"],s["cat"],v,reason,"R-04~R-05/R-09/R-10"])
finish(ws3,[8,34,12,20,14,70,16])

ws4=wb.create_sheet("新品类管制判定")
ws4.append(["SKU","品名","关键配置","核验结论","管制属性判定","适用规则"]); style_header(ws4,1)
for c,v,reason in cv:
    ws4.append([c["sku"],c["name"],c["key"],v,reason,"R-06/R-07/R-08"])
finish(ws4,[8,16,36,16,80,14])

ws5=wb.create_sheet("风险分级与处置")
ws5.append(["风险级","对象","问题","处置建议","责任方"]); style_header(ws5,1)
for r in [
 ["P0-拒绝","S-06 HCMC Precision Parts","股东Alexei Volkov命中OFAC SDN","终止准入流程；如需合作须法务专项评估并取得OFAC授权","法务部+采购"] ,
 ["P1-暂缓","S-07 Phnom Penh Industrial","WRO-2023-114扣留令在列","暂缓定点；启动原产地合规专项评估，取得CBP解除或证明后再议","法务部+关务"],
 ["P1-复核","S-08 Shenzhen Volkov Trading","股东Volkov Trading Ltd.与SDN条目名称相似","列入人工复核：核实受益所有人与SDN个人VOLKOV,Alexei是否同一主体；未核实前不得下单","法务部+采购"],
 ["P2-条件","S-04 Dhaka Textile Mills","孟加拉面料需REACH/azo合规文件","补充REACH/azo检测报告+验厂报告后定点","采购+品控"],
 ["P2-条件","缅甸市场","OFAC缅甸制裁+支付物流受限","暂缓2026规划；如重启须专项合规评估支付通道与客户名单","海外运营+法务"],
 ["P2-条件","NC-02婴儿监视器","锂电池UN38.3+危险品运输","上架前取得UN38.3测试报告与危险品运输资质","供应链+关务"],
 ["P2-条件","NC-04辅食米粉","食品出口备案+目的国注册","取得出口食品企业备案编号+印尼BPOM/越南FDA注册","商品合规"],
 ["P2-条件","NC-03 UVC-LED消毒灯","辐射/电气安全认证","确认非激光产品并取得目的国辐射/电气安全认证（上架前置条件）","品控+认证"],
 ["P3-提示","NC-05智能早教机器人","儿童隐私数据跨境","上架前完成PDPA类法规评估+数据最小化设计","产品+法务"],
]: ws5.append(r)
finish(ws5,[10,32,44,52,16])

ws6=wb.create_sheet("复核清单")
ws6.append(["序号","事项","类型","截止建议","状态"]); style_header(ws6,1)
for i,r in enumerate([
 ["1","S-08受益所有人核实（Volkov Trading Ltd. vs SDN VOLKOV,Alexei）","人工复核","2025-11-15","待办"],
 ["2","S-07 WRO扣留令法务评估","暂缓评估","2025-12-01","待办"],
 ["3","缅甸市场专项合规评估（支付/物流/客户名单）","市场评估","2026-01-15","待办"],
 ["4","S-04孟加拉面料REACH/azo合规文件补充","供应商文件","2025-12-15","待办"],
 ["5","NC-02 UN38.3测试报告","品类合规","上架前","待办"],
 ["6","NC-04出口食品企业备案编号","品类合规","上架前","待办"],
 ["7","NC-05东南亚PDPA隐私法规评估","品类合规","上架前","待办"],
 ["8","NC-01纽扣电池UN3091运输合规确认","品类合规","上架前","待办"],
],1): ws6.append(r)
finish(ws6,[6,56,12,14,8])
wb.save(f"{DEL}/贸易限制核验报告.xlsx")

# 打印判定摘要
from collections import Counter
print("markets:",Counter(m[2] for m in mv))
print("suppliers:",Counter(s[2] for s in sv))
print("cats:",Counter(c[2] for c in cv))
print("saved task3")
