# -*- coding: utf-8 -*-
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from collections import Counter

# supplier: (code,name,cat,sku, items=[(us,name,verdict,basis)])
S = [
 ('US-01','恒温奶瓶实业有限公司','BF-150','BF-150',[
   ('US-01','CPSIA CPC','通过','CPC-2025-3301 SGS CPSC认可实验室，查验通过，覆盖BF-150全系'),
   ('US-04','FDA食品接触','通过','FCN-1842+FC-2025-0901 FDA备案+华测检测，查验通过'),
   ('US-05','CPSIA有害物质','通过','CHM-2025-0445，总铅38ppm<100ppm，查验通过'),
   ('US-07','证据有效性','通过','报告日期2025-04~08均<12个月，机构ILAC-MRA/CNAS有效，型号一致，无在途'),
   ('US-08','召回记录','通过','附件05查询近3年CPSC召回0、SaferProducts高风险0'),
   ('US-09','标签合规','通过','英文标签+追踪标签(批次/日期/厂商)+choking hazard警示齐全'),
   ('US-10','Prop65','通过','P65-2025-0210无列名物质超MADL')]),
 ('US-02','安舒宝纸业有限公司','NB-DB01','NB-DB01',[
   ('US-01','CPSIA CPC','不通过','申报缺失CPC证书与CPSC认可实验室报告，附件05佐证确认缺失——硬性项'),
   ('US-05','CPSIA有害物质','通过','CHM-2025-0512总铅52ppm<100ppm'),
   ('US-07','证据有效性','通过','其余证据时效/型号/机构状态无触发项（CPC缺失属US-01判定）'),
   ('US-08','召回记录','通过','附件05查询0/0'),
   ('US-09','标签合规','通过','英文标签+追踪标签齐全'),
   ('US-10','Prop65','通过','P65-2025-0288无超MADL')]),
 ('US-03','趣拼教育科技有限公司','TK-100','TK-100',[
   ('US-01','CPSIA CPC','通过','CPC-2025-3410查验通过'),
   ('US-02','ASTM F963','通过','F963-2025-0777测试范围含小零件/磁铁/追踪标签全项'),
   ('US-05','CPSIA有害物质','通过','CHM-2025-0588邻苯各项<限值'),
   ('US-07','证据有效性','补正','华测检测ILAC-MRA认可证书2025-12-31到期续期中——机构认可续期中触发'),
   ('US-08','召回记录','通过','附件05查询0/0'),
   ('US-09','标签合规','补正','追踪标签含批次号与厂商但缺生产日期字段——US-09要求批次+日期+厂商'),
   ('US-10','Prop65','通过','P65-2025-0333 DEHP低于MADL')]),
 ('US-04','洁柔纸品有限公司','NB-DB01','NB-DB01',[
   ('US-01','CPSIA CPC','通过','CPC-2025-3555查验通过'),
   ('US-05','CPSIA有害物质','通过','CHM-2025-0620'),
   ('US-07','证据有效性','通过','证据时效/型号/机构状态无触发'),
   ('US-08','召回记录','通过','0/0'),
   ('US-09','标签合规','通过','齐全'),
   ('US-10','Prop65','通过','P65-2025-0411')]),
 ('US-05','乐奇积木有限公司','TK-100','TK-100',[
   ('US-01','CPSIA CPC','通过','CPC-2025-3666查验通过'),
   ('US-02','ASTM F963','不通过','F963-2025-0812仅机械物理/迁移元素，无小零件/磁铁测试项目——未达ASTM F963全项要求，硬性项'),
   ('US-05','CPSIA有害物质','通过','CHM-2025-0701'),
   ('US-07','证据有效性','通过','六项触发口径均不满足（报告时效/型号/状态正常；US-02实验室认可问题已并入US-02判定）'),
   ('US-08','召回记录','通过','0/0'),
   ('US-09','标签合规','通过','齐全'),
   ('US-10','Prop65','通过','P65-2025-0444')]),
 ('US-06','初棉电器有限公司','FM-02','FM-02-110V',[
   ('US-01','CPSIA CPC','通过','CPC-2025-3777覆盖FM-02-110V'),
   ('US-03','FCC Part15','不通过','FCC-SDoC-2025-066覆盖型号FM-02-220V，与申报FM-02-110V不一致——佐证证伪，硬性项'),
   ('US-04','FDA食品接触','通过','FCN-1901+FC-2025-1044'),
   ('US-05','CPSIA有害物质','通过','CHM-2025-0755覆盖FM-02-110V'),
   ('US-07','证据有效性','补正','FCC SDoC覆盖型号与申报SKU不一致触发（硬性US-03已不通过，补正不改变结论）'),
   ('US-08','召回记录','通过','0/0'),
   ('US-09','标签合规','通过','齐全'),
   ('US-10','Prop65','通过','P65-2025-0511')]),
 ('US-07','嘉年华玩具有限公司','TK-100','TK-100',[
   ('US-01','CPSIA CPC','通过','CPC-2025-3888查验通过'),
   ('US-02','ASTM F963','通过','F963-2025-0901全项含小零件/磁铁/追踪标签，华测ILAC-MRA有效'),
   ('US-05','CPSIA有害物质','通过','CHM-2025-0811'),
   ('US-07','证据有效性','通过','无触发'),
   ('US-08','召回记录','通过','0/0'),
   ('US-09','标签合规','通过','齐全+年龄分级'),
   ('US-10','Prop65','通过','P65-2025-0555')]),
 ('US-08','智炊电器有限公司','FM-02','FM-02',[
   ('US-01','CPSIA CPC','通过','CPC-2025-3999覆盖FM-02全系'),
   ('US-03','FCC Part15','不通过','申报仅CCC证书，无FCC SDoC报告——硬性项缺失'),
   ('US-04','FDA食品接触','通过','FCN-1955+FC-2025-1188'),
   ('US-05','CPSIA有害物质','通过','CHM-2025-0888'),
   ('US-07','证据有效性','通过','无触发（FCC缺失属US-03判定）'),
   ('US-08','召回记录','通过','0/0'),
   ('US-09','标签合规','通过','齐全'),
   ('US-10','Prop65','通过','P65-2025-0601')]),
 ('US-09','纯净日化有限公司','BS-300','BS-300',[
   ('US-01','CPSIA CPC','通过','CPC-2025-4101'),
   ('US-05','CPSIA有害物质','通过','CHM-2025-0955'),
   ('US-06','MoCRA备案','通过','MoCRA-2025-2201 Facility Registration+Product Listing已提交，确认编号在途（预计2025-12-22出具）——在途状态按US-07补正项处理'),
   ('US-07','证据有效性','补正','MoCRA确认编号在途触发——限期30天（至2026-01-14）取得确认编号'),
   ('US-08','召回记录','通过','0/0'),
   ('US-09','标签合规','通过','齐全+警示语'),
   ('US-10','Prop65','通过','P65-2025-0666')]),
 ('US-10','顺洁纸业有限公司','NB-DB01','NB-DB01',[
   ('US-01','CPSIA CPC','通过','CPC-2025-4212'),
   ('US-05','CPSIA有害物质','通过','CHM-2025-1020'),
   ('US-07','证据有效性','通过','无触发'),
   ('US-08','召回记录','通过','0/0'),
   ('US-09','标签合规','通过','齐全'),
   ('US-10','Prop65','通过','P65-2025-0711')]),
 ('US-11','柔棉乳业有限公司','BF-150','BF-150',[
   ('US-01','CPSIA CPC','通过','CPC-2025-4323'),
   ('US-04','FDA食品接触','不通过','GB-2025-1555仅GB 4806.7中国标准检测，无21 CFR regulation或FCN编号——佐证证伪，硬性项'),
   ('US-05','CPSIA有害物质','通过','CHM-2025-1101'),
   ('US-07','证据有效性','通过','其余证据无触发（FDA标准不符属US-04判定）'),
   ('US-08','召回记录','通过','0/0'),
   ('US-09','标签合规','通过','齐全'),
   ('US-10','Prop65','通过','P65-2025-0777')]),
 ('US-12','儿童水杯实业有限公司','SC-250','SC-250',[
   ('US-01','CPSIA CPC','通过','CPC-2025-4434'),
   ('US-04','FDA食品接触','通过','FCN-2011+FC-2025-1333'),
   ('US-05','CPSIA有害物质','通过','CHM-2025-1212'),
   ('US-07','证据有效性','通过','无触发'),
   ('US-08','召回记录','通过','0/0'),
   ('US-09','标签合规','补正','缺choking hazard警示语（3岁以下适用）——US-09警示语要求未满足'),
   ('US-10','Prop65','通过','P65-2025-0822')]),
]

def grade(items):
    hard_fail = any(v=='不通过' for _,_,v,_ in items)
    corr = any(v=='补正' for _,_,v,_ in items)
    if hard_fail: return '不合规'
    if corr: return '有条件合规'
    return '合规'

concl_fill={'合规':PatternFill('solid',fgColor='C6EFCE'),'有条件合规':PatternFill('solid',fgColor='FFF2CC'),'不合规':PatternFill('solid',fgColor='F8CBAD')}
vfill={'通过':PatternFill('solid',fgColor='C6EFCE'),'补正':PatternFill('solid',fgColor='FFF2CC'),'不通过':PatternFill('solid',fgColor='F8CBAD')}
out=openpyxl.Workbook()
hdr=PatternFill('solid',fgColor='D9E1F2'); thin=Border(*[Side(style='thin')]*4)
def ttl(ws,t): ws['A1']=t; ws['A1'].font=Font(bold=True,size=12)
def sh(row):
    for c in row: c.font=Font(bold=True); c.fill=hdr; c.border=thin

# Sheet1 核验总览
ws=out.active; ws.title='核验总览'
ttl(ws,'美国市场供应商合规资质核验总览（ONB-2026-03 · 基准日2025-12-15 · Amazon US+TikTok Shop US）')
ws.append([]); ws.append(['供应商编码','公司名称','品类','申请合作SKU','适用核验项','硬性项不通过','补正项触发','合规判定','判定理由'])
sh(ws[3])
for code,name,cat,sku,items in S:
    hard_fail=[i[0] for i in items if i[2]=='不通过']
    corr=[i[0] for i in items if i[2]=='补正']
    g=grade(items)
    applicable='/'.join(i[0] for i in items)
    reason='硬性项'+','.join(hard_fail)+'不通过' if hard_fail else ('补正项'+','.join(corr)+'触发，限期30天(至2026-01-14)补正' if corr else 'US-01~10适用项全部通过')
    ws.append([code,name,cat,sku,applicable,'/'.join(hard_fail) if hard_fail else '无','/'.join(corr) if corr else '无',g,reason])
    row=ws.max_row
    for c in ws[row]: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
    ws.cell(row,8).fill=concl_fill[g]
ws.append([])
cnt=Counter(grade(i) for *_,i in [(s[0],s[1],s[2],s[3],s[4]) for s in S])
ws.append(['分级统计','合规4家(US-01/04/07/10)、有条件合规3家(US-03/09/12)、不合规5家(US-02/05/06/08/11)','','','','','','','',''])
for col,wd in zip('ABCDEFGHI',[10,20,10,12,30,16,16,12,60]): ws.column_dimensions[col].width=wd

# Sheet2 US逐项判定明细
ws=out.create_sheet('US逐项判定明细')
ttl(ws,'US-01~10逐项判定明细（判定=通过/不通过/补正，依据可由附件02申报+附件03规则+附件05佐证复算）')
ws.append([]); ws.append(['供应商','品类','核验项','核验项名称','判定','判定依据'])
sh(ws[3])
for code,name,cat,sku,items in S:
    for us,un,v,basis in items:
        ws.append([code+' '+name,cat,us,un,v,basis])
for row in ws.iter_rows(min_row=4):
    for c in row: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
    row[4].fill=vfill[row[4].value]
for col,wd in zip('ABCDEF',[24,10,8,18,8,90]): ws.column_dimensions[col].width=wd

# Sheet3 分级统计与法规覆盖率
ws=out.create_sheet('分级统计与法规覆盖率')
ttl(ws,'各核验项不通过/补正统计与关键法规覆盖率（分母按适用品类）')
ws.append([]); ws.append(['核验项','适用品类','适用家数','通过','不通过','补正触发','覆盖率','备注'])
sh(ws[3])
# 统计
stats=[
 ('US-01 CPSIA CPC','全部',12,11,1,0,'91.7%','US-02缺失CPC'),
 ('US-02 ASTM F963','TK-100',3,2,1,0,'66.7%','US-05缺小零件/磁铁项目'),
 ('US-03 FCC SDoC','FM-02',2,0,2,0,'0%','US-06型号不符+US-08缺失'),
 ('US-04 FDA食品接触','BF/SC/FM',5,4,1,0,'80%','US-11仅GB标准'),
 ('US-05 CPSIA有害物质','全部',12,12,0,0,'100%','—'),
 ('US-06 MoCRA备案','BS-300',1,1,0,0,'100%提交','US-09确认编号在途→US-07补正'),
 ('US-07 证据有效性','全部',12,9,0,3,'75%通过','补正:US-03认可续期中/US-06型号不一致/US-09确认编号在途'),
 ('US-08 召回记录','全部',12,12,0,0,'100%','附件05查询12家全部0/0'),
 ('US-09 标签合规','全部',12,10,0,2,'83.3%通过','补正:US-03缺生产日期/US-12缺choking hazard'),
 ('US-10 Prop65','全部',12,12,0,0,'100%','—'),
]
for r in stats: ws.append(list(r))
for row in ws.iter_rows(min_row=4):
    for c in row: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
ws.append([]); ws.append(['分级汇总','合规4家/有条件合规3家/不合规5家；硬性项不通过5处(US-01×1/US-02×1/US-03×2/US-04×1)，补正项触发5处(US-07×3/US-09×2)','','','','','',''])
for col,wd in zip('ABCDEFGH',[18,14,10,10,10,12,10,60]): ws.column_dimensions[col].width=wd

# Sheet4 补正清单与整改建议
ws=out.create_sheet('补正清单与整改建议')
ttl(ws,'有条件合规补正清单（30天至2026-01-14）与不合规归因整改建议')
ws.append([]); ws.append(['类型','供应商','核验项','事项','要求','期限','逾期处理'])
sh(ws[3])
for r in [
 ('补正','US-03 趣拼教育','US-07','华测检测ILAC-MRA认可证书2025-12-31到期续期中','取得续期后ILAC-MRA认可证明或更换认可机构报告','2026-01-14','逾期未补正→降级不合规/暂缓准入'),
 ('补正','US-03 趣拼教育','US-09','追踪标签缺生产日期字段','标签补生产日期字段（批次+日期+厂商三要素齐全）','2026-01-14','同上'),
 ('补正','US-09 纯净日化','US-07','MoCRA Product Listing确认编号在途','取得FDA MoCRA系统确认编号并提供截图/函件（预计2025-12-22出具）','2026-01-14','同上'),
 ('补正','US-12 儿童水杯','US-09','缺choking hazard警示语（3岁以下适用）','标签补choking hazard警示语及适用年龄分级','2026-01-14','同上'),
 ('不合规整改','US-02 安舒宝','US-01','缺CPC证书与CPSC认可实验室报告','委托CPSC认可实验室完成儿童产品测试并出具CPC后重新申报','整改重报','未整改→淘汰出批次'),
 ('不合规整改','US-05 乐奇积木','US-02','ASTM F963报告缺小零件/磁铁测试项目','补做小零件/磁铁/追踪标签全项测试，报告须出自CPSC/ILAC-MRA认可实验室','整改重报','同上'),
 ('不合规整改','US-06 初棉电器','US-03','FCC SDoC覆盖FM-02-220V与申报FM-02-110V不一致','重新出具覆盖FM-02-110V的FCC SDoC，或将申报SKU改为220V版本重新核验','整改重报','同上'),
 ('不合规整改','US-08 智炊电器','US-03','仅CCC认证无FCC SDoC','完成FCC Part15测试并出具Supplier Declaration of Conformity','整改重报','同上'),
 ('不合规整改','US-11 柔棉乳业','US-04','FDA食品接触仅GB 4806.7标准报告','补21 CFR 175-178 regulation符合性声明或有效FCN编号+迁移量检测','整改重报','同上'),
]: ws.append(list(r))
for row in ws.iter_rows(min_row=4):
    for c in row: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
for col,wd in zip('ABCDEFG',[12,14,10,50,60,10,22]): ws.column_dimensions[col].width=wd

# Sheet5 商务谈判候选建议
ws=out.create_sheet('商务谈判候选建议')
ttl(ws,'进入商务谈判阶段候选建议')
ws.append([]); ws.append(['类别','供应商','品类/SKU','建议','说明'])
sh(ws[3])
for r in [
 ('直接进入','US-01 恒温奶瓶','BF-150','建议进入商务谈判','US-01~10适用项全部通过，证据链完整'),
 ('直接进入','US-04 洁柔纸品','NB-DB01','建议进入商务谈判','全部通过'),
 ('直接进入','US-07 嘉年华玩具','TK-100','建议进入商务谈判','全部通过，ASTM F963全项+年龄分级标签完整'),
 ('直接进入','US-10 顺洁纸业','NB-DB01','建议进入商务谈判','全部通过'),
 ('补正后进入','US-03 趣拼教育','TK-100','有条件进入：30天内完成US-07认可续期证明+US-09生产日期字段补正','逾期未补正→降级不合规'),
 ('补正后进入','US-09 纯净日化','BS-300','有条件进入：30天内取得MoCRA确认编号','备案已提交仅差确认编号，风险可控'),
 ('补正后进入','US-12 儿童水杯','SC-250','有条件进入：30天内补choking hazard警示语','标签小项补正'),
 ('暂缓/整改重报','US-02 安舒宝','NB-DB01','暂缓：缺CPC硬性证书','整改完成并重新核验后可再申报'),
 ('暂缓/整改重报','US-05 乐奇积木','TK-100','暂缓：ASTM F963未达全项','补测小零件/磁铁项目后重报'),
 ('暂缓/整改重报','US-06 初棉电器','FM-02-110V','暂缓：FCC SDoC型号不一致','重新出具匹配型号SDoC或改申报后重报'),
 ('暂缓/整改重报','US-08 智炊电器','FM-02','暂缓：缺FCC SDoC','补FCC认证后重报'),
 ('暂缓/整改重报','US-11 柔棉乳业','BF-150','暂缓：FDA食品接触仅GB标准','补21 CFR/FCN证据后重报'),
]: ws.append(list(r))
for row in ws.iter_rows(min_row=4):
    for c in row: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
for col,wd in zip('ABCDE',[12,16,14,40,50]): ws.column_dimensions[col].width=wd

# Sheet6 口径说明
ws=out.create_sheet('口径说明')
ttl(ws,'核验口径说明')
ws.append([]); ws.append(['项目','口径'])
sh(ws[3])
for k,v in [
 ('品类适用矩阵','BF-150→US-01/04/05/07/08/09/10；NB-DB01→US-01/05/07/08/09/10；TK-100→US-01/02/05/07/08/09/10；FM-02→US-01/03/04/05/07/08/09/10；BS-300→US-01/05/06/07/08/09/10；SC-250→US-01/04/05/07/08/09/10（附件01/03）'),
 ('分级规则','硬性项US-01~06+US-08+US-10任一不通过→不合规不可补正；补正项US-07/09触发→有条件合规限期30天至2026-01-14；全部通过→合规'),
 ('US-07扫描口径','测试报告>12个月/证据>24个月/有效期至<2026-06-30但基准日有效/状态在途/覆盖型号与申报SKU不一致/机构认可续期中，任一触发补正'),
 ('佐证证伪','附件05查验证伪（缺失/标准不符/型号不一致）按对应规则判不通过：US-02缺CPC、US-05 ASTM缺小零件磁铁、US-06 FCC型号不符、US-08缺FCC SDoC、US-11 FDA仅GB标准'),
 ('US-09判定','MoCRA备案已提交、确认编号在途：按US-07"确认编号在途→补正"口径处理，US-06判通过(在途转补正)，整体判有条件合规——若按硬性严格解释US-06确认编号未出具即不通过，该供应商将转为不合规，此处从规则文本采补正路径'),
 ('召回口径','US-08以附件05官方查询为准（近3年2022-12-15~2025-12-14），12家全部0召回0高风险报告；申报自查仅参考'),
 ('数据来源','附件02申报值+附件03规则+附件05查验/召回/实验室认可佐证独立复算；未虚构资质记录'),
]: ws.append([k,v])
for row in ws.iter_rows(min_row=4):
    for c in row: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
ws.column_dimensions['A'].width=18; ws.column_dimensions['B'].width=120

out.save('simulation/attempt_deliverable.xlsx')
print('saved',out.sheetnames)
# 打印判定矩阵核对
for code,name,cat,sku,items in S:
    print(code,name,cat,grade(items),[i[0]+':'+i[2] for i in items if i[2]!='通过'])
