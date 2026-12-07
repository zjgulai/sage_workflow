#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056588387110691 · 门店开业筹备工作流/提交门店开业审批
场景：棉朵BloomBaby 2026年Q1国内新店开业项目，区域运营提交审批。
3个候选点位（WH武汉楚河汉街/NJ南京IFC/HZ2杭州天目里），按AP-01~10门槛核对，
出具投资回收测算、材料齐套性检查与审批建议。基准日2025-11-01，须于11-15前提交。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

HDR_FILL = PatternFill('solid', fgColor='1F4E79'); HDR_FONT = Font(color='FFFFFF', bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color='1F4E79'); NOTE_FONT = Font(size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def sheet_title(ws, text, note=''):
    ws.cell(1,1,text).font = TITLE_FONT
    if note: ws.cell(2,1,note).font = NOTE_FONT
    return 4

def put_table(ws, r0, headers, rows, widths=None):
    for j,h in enumerate(headers,1):
        c=ws.cell(r0,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN
        c.alignment=Alignment(wrap_text=True, vertical='center', horizontal='center')
    for i,row in enumerate(rows):
        for j,v in enumerate(row,1):
            c=ws.cell(r0+1+i,j,v); c.border=THIN; c.alignment=WRAP
            if isinstance(v,(int,float)) and not isinstance(v,bool): c.number_format='#,##0.00'
    if widths:
        for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    return r0+1+len(rows)

# ============ 项目常量 ============
NEW_STORE_PROJECT = '棉朵BloomBaby 2026年Q1国内新店开业项目'
NEW_STORE_NAME = '武汉楚河汉街体验店'
NEW_STORE_ADDR = '武汉市江汉区楚河汉街万达广场B1层L122铺'
NEW_STORE_OPEN = '2026-02-01'

# ============ 审批规则常量 ============
RULES = [
 ('AP-01','审批材料清单','新店开业审批包须包含8项材料：MAT-01选址可行性报告、MAT-02投资预算与回收测算表、MAT-03门店编制与人员计划、MAT-04开业里程碑计划、MAT-05证照办理清单与责任人、MAT-06风险评估与退出机制说明、MAT-07现有门店经营基准对照分析、MAT-08审批申请表（签字版）。材料缺失或签字不全的申请不予受理'),
 ('AP-02','投资分级审批权限','按总投资额分级：总投资≤150万元由区域运营总监审批；150万元<总投资≤300万元由总经理审批；总投资>300万元本次区域审批不予受理，须另行报董事会立项'),
 ('AP-03','投资回收期','投资回收期=总投资÷年净现金流≤4.0年。年净现金流=（稳定期月销售额预测×门店综合毛利率−月固定成本）×12；月固定成本=月租金+月人工成本（编制×人均月薪）+月水电物业费（面积×单价）。稳定期指开业后第4个月起的常态经营月'),
 ('AP-04','盈亏平衡安全边际','稳定期月销售额预测≥盈亏平衡月销售额×1.25；盈亏平衡月销售额=月固定成本÷门店综合毛利率。安全边际不足说明预测对成本波动无缓冲，门槛不通过'),
 ('AP-05','坪效下限','预测月坪效=稳定期月销售额预测÷门店面积≥国内体验店平均坪效×0.85（新店爬坡折让15%）。国内体验店平均坪效=上海店与成都店2025-10月坪效均值，基准值见附件04'),
 ('AP-06','编制范围','国内新开体验店月均在岗编制为5~8人（含店长、全职导购、兼职社群运营折算），超出范围须附编制说明并单独审批'),
 ('AP-07','证照可行性','候选点位所在商业体须已完成或可明确完成营业执照（分支机构登记）、食品经营许可证、消防验收/备案办理路径；证照状态为「不可行/不予受理/主体受限」的点位不得进入本次审批比较'),
 ('AP-08','首批库存控制','首批铺货库存金额≤稳定期月销售额预测×2.0（零售口径约60天库存），防止开业备货占用超现金流承受能力'),
 ('AP-09','预测参数合理性','预测转化率≤国内体验店月均转化率均值×1.3；预测客单价≤国内体验店月均客单价均值×1.2；月均进店人数预测须有商圈客流监测报告支撑并在测算表注明数据来源'),
 ('AP-10','提交要求','审批包须于2025-11-15前提交区域运营审批会，逾期顺延至下一审批批次；2026年Q1开业项目目标开业日2026-02-01，须预留证照与装修8周缓冲'),
]
MAT = [
 ('MAT-01','新店选址可行性报告','含商圈客流、竞品分布、租金条款、证照状态评估','附件02'),
 ('MAT-02','投资预算与回收测算表','总投资分项+月固定成本+月销售额预测+回收期，须逐点位列示','附件03'),
 ('MAT-03','门店编制与人员计划','编制人数、岗位结构、人均薪酬、到岗时间表','附件05'),
 ('MAT-04','开业里程碑计划','签约→装修→证照→铺货→软开业→开业全节点，标注责任人与完成时限','附件05'),
 ('MAT-05','证照办理清单与责任人','营业执照/食品经营许可证/消防验收/健康证等证照清单及办理责任人','附件01规则+附件02证照状态'),
 ('MAT-06','风险评估与退出机制说明','含租约最短租期、转让费回收条款、撤店成本测算','附件06'),
 ('MAT-07','现有门店经营基准对照分析','新店预测坪效/转化率/客单价与现有店基准对照','附件04'),
 ('MAT-08','审批申请表（签字版）','申请人、申请部门、申请日期、审批意见栏完整','本次提交包'),
]

# ============ 候选点位（附件02） ============
# code,name,商圈地址,面积,月租金(万),转让费(万),租期(月),证照状态,竞品,月均进店预估,备注
SITES = [
 ('WH','武汉楚河汉街体验店','武汉市江汉区楚河汉街万达广场B1层L122铺',200,3.6,28.0,36,
  '可行：商场已取得消防验收，食品经营许可证选址可办，预计受理后45日内发证',
  '同层有2家连锁母婴店+1家进口品店，差异化定位亲子体验','约7,800人次（商场B1母婴区客流监测2025-09~10均值）','首店进驻该商圈，商场招商部给予新店装修补贴15万元（已口头确认，待合同确认）'),
 ('NJ','南京IFC体验店','南京市建邺区南京IFC商城L3层L330铺',240,6.2,55.0,48,
  '可行：商场证照齐全，食品经营许可证选址可办，预计受理后50日内发证',
  'IFC高端商圈母婴竞争激烈，周边3家高端母婴房+2家玩具集合店','约9,200人次（商场客流监测2025-09~10均值）','商圈客单价高但租金与人力成本显著高于其他候选点'),
 ('HZ2','杭州天目里体验店','杭州市上城区天目里街区B1层B103铺',190,4.0,32.0,24,
  '不可行：街区为开放式业态，消防验收主体责任不清；食品经营许可证因选址性质受限，属地市监窗口明确「该铺位类型不予办理食品经营许可」',
  '天目里为潮流商业街区，母婴业态稀缺但客群年龄偏年轻','约8,000人次（街区客流监测2025-09~10均值）','业态性质与母婴零售证照要求冲突，已与街区招商方确认无替代铺位'),
]

# ============ 投资预算与经营测算参数（附件03） ============
# code: dict(投资分项 万元, 编制, 人均月薪, 水电单价, 毛利率, 进店, 转化率, 客单价)
INV = {
 'WH': dict(zhuanrang=28.0, zhuangxiu=26.0, shebei=14.0, shoupin=46.0,
            kaiban=dict(baozhengjin=7.2, tuiguang=2.8),   # 开办费=7.2+2.8=10.0万
            rent=3.6, staff=5, salary=7800, util_rate=85, gm=0.44,
            traffic=7800, cvr=0.155, aov=285),
 'NJ': dict(zhuanrang=60.0, zhuangxiu=34.0, shebei=18.0, shoupin=62.0,
            kaiban=dict(baozhengjin=12.4, tuiguang=1.6),  # =14.0万
            rent=6.2, staff=7, salary=8200, util_rate=100, gm=0.44,
            traffic=9200, cvr=0.155, aov=275),
 'HZ2': dict(zhuanrang=32.0, zhuangxiu=28.0, shebei=15.0, shoupin=50.0,
             kaiban=dict(baozhengjin=8.0, tuiguang=1.0),  # =9.0万
             rent=4.0, staff=6, salary=8000, util_rate=90, gm=0.45,
             traffic=8000, cvr=0.15, aov=252),
}

def calc_site(code, site, inv):
    area = site[3]
    zhuanrang, zx, sb, sp = inv['zhuanrang'], inv['zhuangxiu'], inv['shebei'], inv['shoupin']
    kb = sum(inv['kaiban'].values())
    total_inv = (zhuanrang + zx + sb + sp + kb) * 10000  # 元
    labor = inv['staff'] * inv['salary']                # 元/月
    util = area * inv['util_rate']                      # 元/月
    fixed = (inv['rent'] * 10000) + labor + util        # 元/月
    sales = inv['traffic'] * inv['cvr'] * inv['aov']    # 元/月
    ping_eff = sales / area
    gross = sales * inv['gm']
    net_m = gross - fixed
    net_y = net_m * 12
    payback = total_inv / net_y if net_y > 0 else float('inf')
    be = fixed / inv['gm']
    be_margin = sales / (be * 1.25)
    return dict(code=code, area=area, total_inv=total_inv, labor=labor, util=util,
                fixed=fixed, sales=sales, ping_eff=ping_eff, gm=inv['gm'],
                gross=gross, net_m=net_m, net_y=net_y, payback=payback,
                be=be, be_req=be*1.25, be_ok=sales >= be*1.25,
                inv_detail=dict(zhuanrang=zhuanrang*10000, zhuangxiu=zx*10000,
                                shebei=sb*10000, shoupin=sp*10000, kaiban=kb*10000),
                kaiban_detail=inv['kaiban'], staff=inv['staff'], salary=inv['salary'])

CALC = {c[0]: calc_site(c[0], c, INV[c[0]]) for c in SITES}

# ============ 现有门店基准（附件04，2025-10） ============
# code,name,region,ccy,area,sales,traffic,orders,aov,staff
BENCH = [
 ('SH','上海体验店（静安大悦城店）','国内','CNY',180,362000,9800,1210,299,6),
 ('CD','成都体验店（太古里店）','国内','CNY',200,318000,8600,1060,300,7),
 ('LA','洛杉矶门店（Santa Monica）','北美','USD',240,41200,7200,980,42.0,8),
 ('SEA','西雅图门店（U-Village）','北美','USD',210,36500,6400,890,41.0,7),
 ('AUS','奥斯汀门店（Domain）','北美','USD',230,33800,5900,830,40.7,7),
]
CN_PE = [b[5]/b[4] for b in BENCH if b[2]=='国内']          # 坪效
CN_CVR = [b[7]/b[6] for b in BENCH if b[2]=='国内']         # 转化率
CN_AOV = [b[8] for b in BENCH if b[2]=='国内']              # 客单价
CN_PE_AVG = sum(CN_PE)/len(CN_PE)
CN_CVR_AVG = sum(CN_CVR)/len(CN_CVR)
CN_AOV_AVG = sum(CN_AOV)/len(CN_AOV)
CN_PE_FLOOR = CN_PE_AVG * 0.85
CVR_CAP = CN_CVR_AVG * 1.3
AOV_CAP = CN_AOV_AVG * 1.2

# ============ 里程碑与编制（附件05） ============
MILE = [
 ('M1','项目立项与审批','2025-11-10','2025-11-15','区域运营','提交审批包（本次）'),
 ('M2','点位签约与设计','2025-11-17','2025-12-05','区域运营+工程','签订租赁合同、确认装修补贴条款'),
 ('M3','装修与机电','2025-12-08','2026-01-10','工程部','硬装软装、消防改造、验收'),
 ('M4','证照办理','2025-12-01','2026-01-20','法务/行政','营业执照分公司登记、食品经营许可证、消防备案'),
 ('M5','人员招聘与培训','2025-12-15','2026-01-25','人力资源','店长到岗1月前，导购到岗2周前'),
 ('M6','首批铺货与系统','2026-01-05','2026-01-28','供应链+IT','首批库存到位、POS/会员系统联调'),
 ('M7','软开业与试运营','2026-01-29','2026-01-31','门店','邀请制软开业，验证流程'),
 ('M8','正式开业','2026-02-01','2026-02-01','门店','目标开业日'),
]
STAFF_PLAN = [
 ('店长','1','负责门店全面经营与证照合规对接','2025-12-20前到岗'),
 ('全职导购','3','负责接待、陈列、销售与会员运营','2026-01-15前到岗'),
 ('兼职社群运营','1','负责社群维护与到店引流（按0.5人折算编制）','2026-01-20前到岗'),
 ('理货/库管','1','负责收货、陈列补货与盘点','2026-01-20前到岗'),
]

# ============ 风险清单与退出机制（附件06） ============
RISKS = [
 ('R1','商圈客流不及预期','武汉汉街11-12月为淡季，监测均值含双11大促拉高成分，稳定期进店或回落10%~15%','开业后按月滚动复核进店与转化，连续2月低于预测80%启动费用压降预案'),
 ('R2','证照办理延期','食品经营许可证受理后45日发证，与开业日仅余约4周缓冲','证照节点M4设置每周督办，若2026-01-10前未受理则启动延期开业预案'),
 ('R3','商场装修补贴未落合同','15万元补贴仅为招商部口头确认','M2签约时必须写入租赁合同补充条款，否则从投资预算中剔除并重测回收期'),
 ('R4','首批库存结构偏差','46万元首批库存按品类模板铺货，若大件占比超40%将挤压现金流','铺货清单经商品中心审批，单一大件SKU库存≤3件'),
 ('R5','同商圈竞品反击','同层2家连锁母婴店可能在开业初期打折竞争','差异化定位亲子体验+会员服务，不打价格战；促销以总部方案为准'),
 ('R6','撤店成本','租约最短36个月，若经营不达预期提前撤店需承担剩余租金','退出机制：前12个月考核连续2月未达盈亏平衡可协商转租，转让费按合同折价条款回收'),
]
EXIT_TERMS = [
 '租约最短租期36个月，续租优先权归我方',
 '转让费28万元：若提前退租，按剩余租期比例折价转让给商场指定商户',
 '装修投入按合同约定：租期满3年且无违约，商场补贴15万元装修费已含在投资预算外（若补贴未落实则总投资相应调增）',
 '撤店评估触发条件：连续6个月月销售额<盈亏平衡月销售额×0.8，启动撤店可行性评估',
]

# ================= 附件01 审批管理办法 =================
wb = Workbook(); ws = wb.active; ws.title = '审批管理办法'
ws.cell(1,1,'棉朵BloomBaby · 门店开发 · 附件01 门店开业审批管理办法（2025-09-01版）').font = TITLE_FONT
ws.cell(2,1,'适用范围：国内新开体验店开业审批；审批规则编号AP-01~AP-10，门槛判定以本表为准').font = NOTE_FONT
rows = [[r[0], r[1], r[2]] for r in RULES]
r = put_table(ws, 4, ['规则编号','规则名称','规则内容'], rows, [10,18,120])
for row in ws.iter_rows(min_row=5, max_row=4+len(rows)):
    for c in row: c.alignment = WRAP
ws.append([]); ws.append(['附：审批材料清单（AP-01）']); ws.cell(ws.max_row,1).font=Font(bold=True)
rows = [[m[0], m[1], m[2], m[3]] for m in MAT]
put_table(ws, ws.max_row+1, ['材料编号','材料名称','材料内容要求','建议数据来源'], rows, [10,22,60,30])
for row in ws.iter_rows(min_row=ws.max_row-len(MAT)+1, max_row=ws.max_row):
    for c in row: c.alignment = WRAP
wb.save(f'{ATT}/附件01_门店开业审批管理办法.xlsx')

# ================= 附件02 候选点位方案对比 =================
wb = Workbook(); ws = wb.active; ws.title = '候选点位对比'
ws.cell(1,1,'棉朵BloomBaby · 门店开发 · 附件02 2026年Q1新店候选点位方案对比').font = TITLE_FONT
ws.cell(2,1,'口径：月均进店为商场/街区客流监测2025-09~10均值（日均×30）；证照状态为法务部2025-10-30实地核查结论；'
              '竞品信息来自区域运营巡店记录。三个点位均为国内体验店业态定位').font = NOTE_FONT
hdr = ['点位编码','点位名称','商圈地址','门店面积(㎡)','月租金(万元)','转让费(万元)','租期(月)',
       '证照状态','竞品情况','月均进店预估(人次)','备注']
rows = [list(s) for s in SITES]
put_table(ws, 4, hdr, rows, [10,16,34,11,12,12,10,52,44,44])
for row in ws.iter_rows(min_row=5, max_row=4+len(rows)):
    for c in row: c.alignment = WRAP
ws.append([])
ws.append(['说明','武汉/南京点位为商场标准铺，消防验收由商场统一完成、店铺装修后做消防备案；杭州天目里为开放式街区业态，'
           '消防验收与食品经营许可均存在主体/选址障碍（详见证照状态列）'])
wb.save(f'{ATT}/附件02_候选点位方案对比.xlsx')

# ================= 附件03 投资预算与经营测算参数 =================
wb = Workbook(); ws = wb.active; ws.title = '投资预算参数'
ws.cell(1,1,'棉朵BloomBaby · 门店开发 · 附件03 新店投资预算与经营测算参数（单位：元，标注万的除外）').font = TITLE_FONT
ws.cell(2,1,'口径：总投资=转让费+装修+设备+首批库存+开办费（保证金+首发推广）；月固定成本=月租金+月人工成本+月水电物业费；'
              '月销售额预测=月均进店人数×预测转化率×预测客单价；稳定期=开业后第4个月起常态月（AP-03）').font = NOTE_FONT
hdr = ['点位','门店面积(㎡)','转让费(元)','装修费(元)','设备费(元)','首批库存(元)','开办费-保证金(元)','开办费-推广(元)',
       '总投资(元)','月租金(元/月)','编制(人)','人均月薪(元)','月人工成本(元)','水电物业单价(元/㎡·月)','月水电物业费(元/月)',
       '月固定成本(元/月)','门店综合毛利率','月均进店人数','预测转化率','预测客单价(元)','稳定期月销售额预测(元)']
rows = []
for s in SITES:
    c = CALC[s[0]]; inv = INV[s[0]]
    rows.append([s[1], c['area'], c['inv_detail']['zhuanrang'], c['inv_detail']['zhuangxiu'],
                 c['inv_detail']['shebei'], c['inv_detail']['shoupin'],
                 c['kaiban_detail']['baozhengjin']*10000, c['kaiban_detail']['tuiguang']*10000,
                 c['total_inv'], s[4]*10000, c['staff'], c['salary'], c['labor'],
                 inv['util_rate'], c['util'], c['fixed'], c['gm'], inv['traffic'], inv['cvr'], inv['aov'], c['sales']])
put_table(ws, 4, hdr, rows, [16,11,12,11,11,12,15,13,13,12,10,12,14,15,15,14,12,12,12,13,16])
for row in ws.iter_rows(min_row=5, max_row=4+len(rows)):
    for c_ in row: c_.alignment = WRAP
wb.save(f'{ATT}/附件03_投资预算与经营测算参数.xlsx')

# ================= 附件04 现有门店经营基准 =================
wb = Workbook(); ws = wb.active; ws.title = '经营基准'
ws.cell(1,1,'棉朵BloomBaby · 门店开发 · 附件04 现有门店经营基准（2025-10月度）').font = TITLE_FONT
ws.cell(2,1,'口径：月销售额=到店零售口径（CNY店为人民币、USD店为美元）；月坪效=月销售额÷门店面积；'
              '月转化率=月成交单数÷月均进店人数；月客单价=月销售额÷月成交单数；国内店基准用于AP-05/AP-09校验').font = NOTE_FONT
hdr = ['门店','区域','币种','面积(㎡)','月销售额','月均进店人数','月成交单数','月均客单价','月均在岗人数','月坪效','月转化率']
rows = []
for b in BENCH:
    pe = b[5]/b[4]; cvr = b[7]/b[6]
    rows.append([b[1], b[2], b[3], b[4], b[5], b[6], b[7], b[8], b[9], round(pe,1), f'{cvr*100:.2f}%'])
rows.append(['国内体验店均值','国内','CNY','—', round(sum(b[5] for b in BENCH if b[2]=='国内')/2,0),
             round(sum(b[6] for b in BENCH if b[2]=='国内')/2,0),
             round(sum(b[7] for b in BENCH if b[2]=='国内')/2,0),
             round(sum(b[8] for b in BENCH if b[2]=='国内')/2,1),
             round(sum(b[9] for b in BENCH if b[2]=='国内')/2,1),
             round(CN_PE_AVG,1), f'{CN_CVR_AVG*100:.2f}%'])
put_table(ws, 4, hdr, rows, [24,8,8,10,13,13,12,13,13,11,11])
for row in ws.iter_rows(min_row=5, max_row=4+len(rows)):
    for c_ in row: c_.alignment = WRAP
ws.append([])
ws.append([f'· 国内体验店平均坪效={CN_PE_AVG:.1f}元/㎡·月（上海{CN_PE[0]:.1f}、成都{CN_PE[1]:.1f}），'
           f'AP-05坪效下限={CN_PE_FLOOR:.1f}元/㎡·月'])
ws.append([f'· 国内体验店平均转化率={CN_CVR_AVG*100:.2f}%，AP-09转化率上限={CVR_CAP*100:.2f}%；'
           f'平均客单价={CN_AOV_AVG:.1f}元，AP-09客单价上限={AOV_CAP:.1f}元'])
for col,w in zip('ABCDEFGHIJK',[24,8,8,10,13,13,12,13,13,11,11]): ws.column_dimensions[col].width=w
wb.save(f'{ATT}/附件04_现有门店经营基准.xlsx')

# ================= 附件05 开业里程碑与编制 =================
wb = Workbook()
ws = wb.active; ws.title = '里程碑计划'
ws.cell(1,1,'棉朵BloomBaby · 门店开发 · 附件05 新店开业里程碑计划（目标开业日2026-02-01）').font = TITLE_FONT
ws.cell(2,1,'口径：节点为计划完成时点；M4证照节点含营业执照分公司登记、食品经营许可证、消防备案三项；'
              '全部节点须为候选点位签约后倒排，若11-15审批未过则整体顺延').font = NOTE_FONT
put_table(ws, 4, ['节点','事项','计划开始','计划完成','责任部门','关键交付物'],
          [[m[0],m[1],m[2],m[3],m[4],m[5]] for m in MILE], [8,26,12,12,14,44])
ws2 = wb.create_sheet('人员编制')
ws2.cell(1,1,'新店人员编制计划（国内体验店标准编制5~8人，AP-06）').font = TITLE_FONT
ws2.cell(2,1,'口径：人均月薪为当地市场价含社保公积金；兼职社群运营按0.5人折算编制').font = NOTE_FONT
put_table(ws2, 4, ['岗位','编制(人)','岗位职责','到岗时限'],
          [[s[0],s[1],s[2],s[3]] for s in STAFF_PLAN], [16,10,52,18])
for row in ws2.iter_rows(min_row=5, max_row=4+len(STAFF_PLAN)):
    for c in row: c.alignment = WRAP
wb.save(f'{ATT}/附件05_开业里程碑计划与编制.xlsx')

# ================= 附件06 风险清单与退出机制 =================
wb = Workbook(); ws = wb.active; ws.title = '风险与退出机制'
ws.cell(1,1,'棉朵BloomBaby · 门店开发 · 附件06 风险清单与退出机制说明').font = TITLE_FONT
ws.cell(2,1,'口径：风险评估覆盖选址、证照、投入、竞争、撤店五类；退出机制条款为租赁合同关键条款摘要').font = NOTE_FONT
ws.append([]); ws.append(['一、风险清单']); ws.cell(ws.max_row,1).font=Font(bold=True)
put_table(ws, ws.max_row+1, ['编号','风险类别','风险描述','应对预案'],
          [[r[0],r[1],r[2],r[3]] for r in RISKS], [8,14,64,52])
ws.append([]); ws.append(['二、退出机制（租赁合同关键条款）']); ws.cell(ws.max_row,1).font=Font(bold=True)
for i,t in enumerate(EXIT_TERMS,1): ws.append([f'E{i}', t])
for col,w in zip('ABCD',[8,14,64,52]): ws.column_dimensions[col].width=w
for row in ws.iter_rows():
    for c in row: c.alignment = WRAP
wb.save(f'{ATT}/附件06_风险清单与退出机制.xlsx')

# ================= deliverable《新店开业审批申请包》 =================
wb = Workbook()

# Sheet1 审批申请总表
ws = wb.active; ws.title = '审批申请总表'
ws.cell(1,1,'棉朵BloomBaby · 门店开发 —— 《2026年Q1新店开业审批申请包》').font = TITLE_FONT
ws.cell(2,1,'申请部门：区域运营中心｜申请人：门店开发组｜申请日期：2025-11-03｜审批批次：2025-11-10区域运营审批会（AP-10）').font = NOTE_FONT
rows = [
 ['项目名称','2026年Q1国内新体验店开业项目'],
 ['拟开业门店',f'{NEW_STORE_NAME}（{NEW_STORE_ADDR}）'],
 ['目标开业日','2026-02-01'],
 ['审批建议','推荐WH武汉楚河汉街体验店，按AP-02属「≤150万元」档，由区域运营总监审批'],
 ['推荐点位总投资',f'{CALC["WH"]["total_inv"]/10000:.0f}万元'],
 ['推荐点位投资回收期',f'{CALC["WH"]["payback"]:.2f}年（≤4.0年，AP-03通过）'],
 ['其余候选点位结论','NJ南京IFC：投资回收期5.38年（>4.0）且未达盈亏平衡安全边际，门槛不通过；HZ2杭州天目里：证照不可行（AP-07），不得进入审批比较'],
 ['材料齐套性','MAT-01~08八项材料齐备（见「材料齐套性检查」表），可提交审批'],
 ['风险摘要','详见「风险评估与审批建议」；附条件：商场装修补贴15万元须于签约时写入合同，否则重测回收期'],
]
r = put_table(ws, 4, ['项目','内容'], rows, [22,110])
for row in ws.iter_rows(min_row=5, max_row=4+len(rows)):
    for c in row: c.alignment = WRAP

# Sheet2 投资回收测算
ws = wb.create_sheet('投资回收测算')
ws.cell(1,1,'三候选点位投资回收测算（稳定期=开业后第4个月起常态月；单位：元）').font = TITLE_FONT
ws.cell(2,1,'公式：月固定成本=月租金+编制×人均月薪+面积×水电单价；月销售额预测=进店×转化率×客单价；'
              '年净现金流=(月销售额×毛利率−月固定成本)×12；回收期=总投资÷年净现金流（AP-03）').font = NOTE_FONT
hdr = ['点位','总投资(元)','月租金(元/月)','编制(人)','人均月薪(元)','月人工成本(元)','月水电物业费(元)','月固定成本(元/月)',
       '门店综合毛利率','月销售额预测(元)','月毛利(元)','月净现金流(元)','年净现金流(元)','投资回收期(年)','AP-03判定']
rows = []
for s in SITES:
    c = CALC[s[0]]
    rows.append([s[1], c['total_inv'], s[4]*10000, c['staff'], c['salary'], c['labor'], c['util'], c['fixed'],
                 c['gm'], round(c['sales'],2), round(c['gross'],2), round(c['net_m'],2), round(c['net_y'],2),
                 round(c['payback'],2), '通过' if c['payback']<=4.0 else '不通过'])
put_table(ws, 4, hdr, rows, [16,13,12,9,11,13,14,14,12,15,13,14,14,12,10])
ws.append([])
ws.append(['· WH回收期=1,240,000÷715,303.20=1.73年；NJ=1,880,000÷349,752.00=5.38年；HZ2=1,340,000÷371,760.00=3.60年'])
ws.append(['· 总投资分项：WH=转让费28万+装修26万+设备14万+首批库存46万+开办费10万=124万；'
           'NJ=60+34+18+62+14=188万；HZ2=32+28+15+50+9=134万（万元）'])
for col,w in zip('ABCDEFGHIJKLMNO',[16,13,12,9,11,13,14,14,12,15,13,14,14,12,10]): ws.column_dimensions[col].width=w
for row in ws.iter_rows():
    for c in row: c.alignment = WRAP

# Sheet3 门槛核对表
ws = wb.create_sheet('门槛核对表')
ws.cell(1,1,'AP-01~AP-10门槛逐项核对（√=通过，×=不通过）').font = TITLE_FONT
ws.cell(2,1,'判定依据：附件01规则原文；计算值见「投资回收测算」表与附件03/04').font = NOTE_FONT
hdr = ['规则编号','规则名称','WH武汉楚河汉街','NJ南京IFC','HZ2杭州天目里','判定说明']
rows = [
 ['AP-01','审批材料清单','√','√','√','八项材料齐备，签字版申请表随包提交'],
 ['AP-02','投资分级审批权限','√','√','√','WH=124万/HZ2=134万属≤150万档（区域总监）；NJ=188万属150~300万档（总经理）'],
 ['AP-03','投资回收期≤4.0年','√ 1.73年','× 5.38年','√ 3.60年','NJ年净现金流34.98万，回收期超标1.38年'],
 ['AP-04','盈亏平衡安全边际≥1.25倍','√','×','√','WH：预测34.46万≥盈亏平衡20.91万×1.25=26.14万；NJ：39.24万<32.59万×1.25=40.74万；HZ2：30.24万≥23.36万×1.25=29.19万'],
 ['AP-05','坪效≥国内均值×0.85','√ 1,722.8','√ 1,634.8','√ 1,591.6','下限=1,800.6×0.85=1,530.5元/㎡·月'],
 ['AP-06','编制5~8人','√ 5人','√ 7人','√ 6人','均在区间内'],
 ['AP-07','证照可行性','√','√','×','HZ2天目里开放式业态：消防验收主体责任不清+市监窗口明确该铺位类型不予办理食品经营许可'],
 ['AP-08','首批库存≤月销售额×2.0','√ 46万','√ 62万','√ 50万','上限：WH 68.9万/NJ 78.5万/HZ2 60.5万'],
 ['AP-09','预测参数合理性','√','√','√','转化率均值上限16.04%、客单价上限359.4元，三点位预测值均在内'],
 ['AP-10','提交要求','√','√','√','2025-11-15前提交本批次，逾期顺延'],
 ['汇总','门槛通过数','10/10','8/10','9/10','NJ不通过AP-03/AP-04；HZ2不通过AP-07'],
]
put_table(ws, 4, hdr, rows, [10,20,16,16,16,60])
for row in ws.iter_rows(min_row=5, max_row=4+len(rows)):
    for c in row: c.alignment = WRAP

# Sheet4 材料齐套性检查
ws = wb.create_sheet('材料齐套性检查')
ws.cell(1,1,'MAT-01~MAT-08审批材料齐套性检查（AP-01）').font = TITLE_FONT
ws.cell(2,1,'口径：√=材料齐备且内容满足规则要求；△=材料存在但需补充签字/确认；×=缺失').font = NOTE_FONT
hdr = ['材料编号','材料名称','内容要求','本次提交状态','备注']
rows = [
 ['MAT-01','新店选址可行性报告','商圈客流+竞品+租金条款+证照状态','√','三点位证照状态均有法务实地核查结论（附件02）'],
 ['MAT-02','投资预算与回收测算表','总投资分项+月固定成本+预测+回收期','√','三点位分项齐全（附件03），回收期已按AP-03计算'],
 ['MAT-03','门店编制与人员计划','编制/岗位/薪酬/到岗时限','√','编制5~8人符合AP-06，岗位与到岗时限见附件05'],
 ['MAT-04','开业里程碑计划','签约→开业全节点','√','M1~M8节点完整，证照节点M4有每周督办安排'],
 ['MAT-05','证照办理清单与责任人','证照清单+办理责任人','√','营业执照/食品经营许可证/消防备案/健康证清单已列，责任人明确'],
 ['MAT-06','风险评估与退出机制说明','风险+租约/转让/撤店条款','√','六项风险与四条退出条款齐备（附件06）'],
 ['MAT-07','现有门店经营基准对照分析','预测vs现有店基准','√','坪效/转化率/客单价对照见附件04与门槛核对表AP-05/AP-09'],
 ['MAT-08','审批申请表（签字版）','申请人/部门/日期/意见栏','△','申请表已填列，待区域运营总监签字后生效'],
]
put_table(ws, 4, hdr, rows, [10,26,44,14,52])
for row in ws.iter_rows(min_row=5, max_row=4+len(rows)):
    for c in row: c.alignment = WRAP
ws.append([])
ws.append(['结论','8项材料中7项齐备、MAT-08待签字；按AP-01「签字不全不予受理」，须在11-15提交前补齐签字'])

# Sheet5 风险评估与审批建议
ws = wb.create_sheet('风险评估与审批建议')
ws.cell(1,1,'风险评估、审批建议与附加条件').font = TITLE_FONT
ws.cell(2,1,'口径：风险编号与附件06一致；审批层级按AP-02投资分级').font = NOTE_FONT
ws.append([]); ws.append(['一、主要风险与应对']); ws.cell(ws.max_row,1).font=Font(bold=True)
rows = [[r[0],r[1],r[3]] for r in RISKS]
put_table(ws, ws.max_row+1, ['编号','风险类别','应对预案'], rows, [8,16,100])
ws.append([]); ws.append(['二、审批建议']); ws.cell(ws.max_row,1).font=Font(bold=True)
for t in [
 '1. 推荐WH武汉楚河汉街体验店：唯一10/10门槛全通过点位；总投资124万元属AP-02「≤150万」档，由区域运营总监审批；投资回收期1.73年，安全边际充足。',
 '2. NJ南京IFC点位：投资回收期5.38年超AP-03上限，且月销售额预测未达盈亏平衡安全边际（AP-04），本批次不建议通过；如后续租金下浮≥15%可重新测算再报。',
 '3. HZ2杭州天目里点位：证照不可行（AP-07），依法不得办理食品经营许可，直接出局，不再比较经济性。',
 '4. 附加条件：①商场装修补贴15万元必须于M2签约时写入租赁合同补充条款，否则总投资相应调增并重测回收期；②MAT-08申请表须于提交前补签；③证照节点M4每周督办，2026-01-10前未受理则启动延期开业预案。',
]:
    ws.append([t])
for col,w in zip('ABC',[8,16,100]): ws.column_dimensions[col].width=w
for row in ws.iter_rows():
    for c in row: c.alignment = WRAP

wb.save(f'{DEL}/2026年Q1新店开业审批申请包.xlsx')

# ================= derived.json =================
derived = dict(
    project=NEW_STORE_PROJECT, open_date=NEW_STORE_OPEN,
    rules=[dict(code=r[0],name=r[1],text=r[2]) for r in RULES],
    mats=[dict(code=m[0],name=m[1],req=m[2],src=m[3]) for m in MAT],
    sites=[dict(code=s[0],name=s[1],addr=s[2],area=s[3],rent_wan=s[4],zhuanrang_wan=s[5],
                lease_m=s[6],license=s[7],compet=s[8],traffic=s[9],note=s[10]) for s in SITES],
    calc={c: dict(total_inv=CALC[c]['total_inv'], fixed=CALC[c]['fixed'],
                  sales=round(CALC[c]['sales'],2), ping_eff=round(CALC[c]['ping_eff'],2),
                  gm=CALC[c]['gm'], gross=round(CALC[c]['gross'],2),
                  net_m=round(CALC[c]['net_m'],2), net_y=round(CALC[c]['net_y'],2),
                  payback=round(CALC[c]['payback'],4),
                  be=round(CALC[c]['be'],2), be_req=round(CALC[c]['be_req'],2),
                  be_ok=CALC[c]['be_ok'], staff=CALC[c]['staff'], labor=CALC[c]['labor'],
                  util=CALC[c]['util'],
                  inv_detail={k:round(v,2) for k,v in CALC[c]['inv_detail'].items()},
                  kaiban=CALC[c]['kaiban_detail']) for c in CALC},
    bench=[dict(code=b[0],name=b[1],region=b[2],ccy=b[3],area=b[4],sales=b[5],traffic=b[6],
                orders=b[7],aov=b[8],staff=b[9],ping_eff=round(b[5]/b[4],2),cvr=round(b[7]/b[6],4)) for b in BENCH],
    cn_pe_avg=round(CN_PE_AVG,4), cn_pe_floor=round(CN_PE_FLOOR,4),
    cn_cvr_avg=round(CN_CVR_AVG,6), cvr_cap=round(CVR_CAP,6),
    cn_aov_avg=round(CN_AOV_AVG,4), aov_cap=round(AOV_CAP,4),
    milestones=[list(m) for m in MILE], staff_plan=[list(s) for s in STAFF_PLAN],
    risks=[list(r) for r in RISKS], exit_terms=EXIT_TERMS,
)
json.dump(derived, open(f'{TMP}/derived.json','w'), ensure_ascii=False, indent=1)

# ================= 校验打印 =================
print('=== 门槛关键值 ===')
print(f'CN_PE_AVG={CN_PE_AVG:.2f} floor={CN_PE_FLOOR:.2f} | CVR cap={CVR_CAP*100:.2f}% AOV cap={AOV_CAP:.1f}')
for s in SITES:
    c = CALC[s[0]]
    print(f"{s[0]} {s[1]}: 投资{c['total_inv']/10000:.0f}万 固定{c['fixed']:,.0f} 销售{c['sales']:,.2f} "
          f"坪效{c['ping_eff']:.1f} 毛利率{c['gm']} 净利/月{c['net_m']:,.2f} 回收期{c['payback']:.2f}年 "
          f"BE={c['be']:,.2f} req={c['be_req']:,.2f} ok={c['be_ok']}")
print('saved derived.json')
