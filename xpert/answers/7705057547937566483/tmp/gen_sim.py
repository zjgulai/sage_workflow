# -*- coding: utf-8 -*-
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# (CL, name, type, risk, diff, suggestion)
R = [
 ('CL-01','合同标的与规格','一致','—','与ST-01逐字一致：CM-90 12,000张、规格书为准、变更须书面确认','无需处理'),
 ('CL-02','数量与单价','一致','—','总量12,000张、单价$38.00与ST-02 FOB参考价$38一致；贸易术语指向CL-03(CIF)，单价口径影响在CL-03/术语专项说明','无需处理（单价口径随CL-03一并澄清）'),
 ('CL-03','贸易术语','弱化','中','ST-03=FOB宁波港(卖方仅负责装柜至宁波港)；CL-03=CIF洛杉矶港(卖方负责海运及保险至LA)，责任分配与成本口径根本改变','改回FOB宁波港，或若坚持CIF须书面确认$38单价已含国际运费与一切险并拆分报价'),
 ('CL-04','交货期','超标','中','ST-04=签约后45天分3批各4,000张；CL-04=50天一次性交付12,000张，天数超标5天且取消分批','改为45天分3批各4,000张，或书面说明一次性交付理由并约定延误违约金'),
 ('CL-05','验收标准','一致','—','与ST-05一致：GB/T 2828 AQL 2.5抽检、不合格退换索赔','无需处理'),
 ('CL-06','付款方式与比例','超标','高','ST-06=预付30%+生产30%+提单后60天内尾款40%；CL-06=预付50%+生产前再付30%+提单后30天尾款20%。预付超标20pp、账期由60天缩至30天、尾款比例减半——资金安全根本性风险','必改：预付≤30%、生产节点≤30%、提单签发后≥60天内付清尾款≥40%；历史偏离3/3系统性条款'),
 ('CL-07','质保期','一致','—','与ST-07一致：12个月自验收合格起算','无需处理'),
 ('CL-08','违约责任','一致','—','与ST-08一致：逾期日万分之五上限10%、质量不合格赔10%+退换','无需处理'),
 ('CL-09','知识产权','弱化','中','ST-09=履约期内使用期满自动终止；CL-09=履约期内及期后12个月继续有效，授权期延长越出合同期','应改：授权期限定履约期内，期满自动终止；历史偏离3/3系统性条款'),
 ('CL-10','保密义务','一致','—','与ST-10一致：双向5年、含技术/价格/客户','无需处理'),
 ('CL-11','不可抗力','一致','—','与ST-11一致','无需处理'),
 ('CL-12','争议解决','一致','—','CIETAC仲裁杭州；ST-12允许杭州或北京，收窄仲裁地不构成对我方不利','无需处理（与CL-30冲突问题见CL-30）'),
 ('CL-13','适用法律','一致','—','与ST-13一致：中国法','无需处理'),
 ('CL-14','价格条款','弱化','中','ST-14=FOB固定价不含附加费、汇率波动不调整；CL-14=单价$38固定但旺季(2026-11~12)交付批次加价8%，新增价格浮动机制','应改：删除旺季加价8%或设加价上限并约定提前30天书面通知'),
 ('CL-15','包装要求','弱化','低','ST-15=符合Amazon FBA入仓包装与唛头标准；CL-15=按乙方标准出口包装，验收标准放宽','建议改：明确按Amazon FBA入仓包装与唛头标准执行'),
 ('CL-16','运输与保险','加严','低','ST-16=FOB宁波平安险至宁波港；CL-16=CIF洛杉矶一切险。一切险覆盖优于平安险对我方有利，但与CL-03 CIF捆绑、目的港变更，单价口径须一并澄清','随CL-03一并澄清CIF单价含运费/保险拆分；保险条款本身无需调整'),
 ('CL-17','通知与送达','一致','—','与ST-17一致：书面+电子邮件双轨','无需处理'),
 ('CL-18','检验权','一致','—','与ST-18一致：工厂验货+到港抽检','无需处理'),
 ('CL-19','合同变更','弱化','中','ST-19=任何变更须书面补充协议；CL-19=规格/交期/价格可口头协商变更"确认后执行"，口头变更证据链缺失','应改：删除口头变更通道，任何变更须书面补充协议；历史偏离1/3'),
 ('CL-20','反商业贿赂','一致','—','与ST-20一致','无需处理'),
 ('CL-21','产品合规','缺失','中','ST-21=卖方须提供目标市场合规检测报告(CPC/REACH/RSL)并随货同行；CL-21仅"保证符合进口国强制标准"，检测报告义务与随货文件要求缺失——证据链风险','应改：补回检测报告提供义务及随货同行要求，列入单证不符不予付款条款'),
 ('CL-22','分包与外协','一致','—','与ST-22一致：关键工序外包须甲方书面同意','无需处理'),
 ('CL-23','权利义务转让','一致','—','与ST-23一致','无需处理'),
 ('CL-24','完整协议','一致','—','与ST-24一致','无需处理'),
 ('CL-25','合同语言','弱化','中','ST-25=中英双语中文为准；CL-25=英文为准，解释权基准翻转，对我方不利且该供应商历史语言偏离2/3','应改：改回中文为准，或约定中英文本不一致时以中文为准'),
 ('CL-26','生效与期限','一致','—','与ST-26一致','无需处理'),
 ('CL-27','发票与税务单证','缺失','中','ST-27=商业发票+原产地证+报关单齐全、单证不符不予付款；CL-27仅商业发票+报关单，原产地证缺失且付款制衡条款删除——清关与资金保障双重弱化','应改：补回原产地证要求及"单证不符不予付款"条款；历史偏离1/3'),
 ('CL-28','附件效力','一致','—','与ST-28一致','无需处理'),
 ('CL-29','出口管制合规','一致','—','与ST-29一致','无需处理'),
 ('CL-30','争议解决补充','冲突','高','ST-30=争议解决以CL-12 CIETAC仲裁为排他方式；CL-30=协商与仲裁均不能解决时可向卖方住所地(墨西哥)法院起诉——与CL-12仲裁条款直接冲突，争议管辖不确定','必改：删除法院诉讼兜底条款，明确CIETAC仲裁为排他争议解决方式；历史偏离1/3'),
]

out = openpyxl.Workbook()
hdr = PatternFill('solid', fgColor='D9E1F2'); thin = Border(*[Side(style='thin')]*4)
riskfill = {'高':PatternFill('solid',fgColor='F8CBAD'),'中':PatternFill('solid',fgColor='FFF2CC'),'低':PatternFill('solid',fgColor='C6EFCE'),'—':PatternFill()}
typefill = {'一致':PatternFill('solid',fgColor='E2EFDA'),'弱化':PatternFill('solid',fgColor='FFF2CC'),'加严':PatternFill('solid',fgColor='DDEBF7'),'缺失':PatternFill('solid',fgColor='FCE4D6'),'冲突':PatternFill('solid',fgColor='F8CBAD'),'超标':PatternFill('solid',fgColor='F8CBAD')}
def ttl(ws,t): ws['A1']=t; ws['A1'].font=Font(bold=True,size=12)
def sh(row):
    for c in row: c.font=Font(bold=True); c.fill=hdr; c.border=thin

# Sheet1 逐条核验总表
ws = out.active; ws.title='逐条核验总表'
ttl(ws,'CM-90采购合同HT-PUR-2025-023条款核验总表（草案v1.3 · 基准日2025-11-01 · CL-01~30 vs ST-01~30）')
ws.append([]); ws.append(['条款号','条款名称','判定类型','风险等级','与ST标准模板差异要点','整改建议'])
sh(ws[3])
for r in R:
    ws.append(list(r))
for row in ws.iter_rows(min_row=4):
    for c in row: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
    row[2].fill=typefill[row[2].value]; row[3].fill=riskfill.get(row[3].value,PatternFill())
from collections import Counter
tc=Counter(r[2] for r in R); rc=Counter(r[3] for r in R if r[3]!='—')
ws.append([]); ws.append(['统计','判定类型分布：'+ '、'.join(f'{k}{v}' for k,v in tc.items())+'；风险分布(非一致项)：高'+str(rc['高'])+'/中'+str(rc['中'])+'/低'+str(rc['低'])])
for col,wd in zip('ABCDEF',[8,16,10,9,70,55]): ws.column_dimensions[col].width=wd

# Sheet2 风险分级汇总
ws = out.create_sheet('风险分级汇总')
ttl(ws,'偏离条款风险分级汇总与整改建议')
ws.append([]); ws.append(['风险等级','条款','判定类型','差异摘要','整改建议'])
sh(ws[3])
order={'高':0,'中':1,'低':2}
dev=[r for r in R if r[2]!='一致']
for r in sorted(dev,key=lambda x:order[x[3]]):
    ws.append([r[3],r[0]+' '+r[1],r[2],r[4],r[5]])
for row in ws.iter_rows(min_row=4):
    for c in row: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
    row[0].fill=riskfill[row[0].value]
ws.append([]); ws.append(['一致条款18条','CL-01/02/05/07/08/10/11/12/13/17/18/20/22/23/24/26/28/29 与标准模板实质一致，无需整改'])
for col,wd in zip('ABCDE',[9,22,9,75,55]): ws.column_dimensions[col].width=wd

# Sheet3 签署建议
ws = out.create_sheet('签署建议')
ttl(ws,'签署建议（按附件01规则机械执行）')
ws.append([]); ws.append(['项目','内容'])
sh(ws[3])
for k,v in [
 ('核验基数','30条合同条款全量对照ST-01~30；非一致偏离12条：高2/中8/低2'),
 ('规则1','存在≥1条高风险偏离→不予签署，退回供应商修订后重新核验'),
 ('规则2','无高风险且≥3条中风险→有条件签署限期修订后生效'),
 ('规则3','仅低风险≤5条→可签署+修订备忘录'),
 ('规则4','全部一致或加严→可直接签署'),
 ('机械执行过程','检测到高风险偏离2条（CL-06付款超标、CL-30争议管辖冲突）→命中规则1，规则2~4不再适用'),
 ('签署结论','【不予签署】退回供应商修订后重新核验'),
 ('必改清单（高风险）','①CL-06付款比例：预付≤30%、生产节点≤30%、提单签发后≥60天内付清尾款≥40%；②CL-30争议解决：删除法院诉讼兜底，明确CIETAC仲裁排他'),
 ('应改清单（中风险8条）','CL-03贸易术语（改回FOB或CIF单价拆分确认）、CL-04交期（45天分3批）、CL-09知识产权（期满终止）、CL-14价格（删除旺季加价8%）、CL-19合同变更（删除口头变更）、CL-21产品合规（补检测报告随货）、CL-25合同语言（中文为准）、CL-27单证（补原产地证+不予付款条款）'),
 ('建议改清单（低风险2条）','CL-15包装（明确FBA标准）、CL-16运输保险（随CL-03澄清CIF口径）'),
 ('复核安排','供应商修订稿返回后对CL-06/30优先复核，再全量复核30条；历史偏离3/3条款（CL-06/09）须逐字比对'),
]: ws.append([k,v])
for row in ws.iter_rows(min_row=4):
    for c in row: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
ws.column_dimensions['A'].width=18; ws.column_dimensions['B'].width=120

# Sheet4 历史偏离模式
ws = out.create_sheet('历史偏离模式分析')
ttl(ws,'同一供应商SUP-MC01历史合同偏离模式与系统性风险提示')
ws.append([]); ws.append(['历史合同','期间','标的','偏离条款数','偏离明细'])
sh(ws[3])
for r in [
 ('PO-2024-031','2024Q3','CM-90补货8,000张',4,'CL-06付款比例、CL-09知识产权授权期、CL-25语言基准、CL-15包装标准'),
 ('HT-2025-002','2025Q1','CM-90年框首批20,000张',6,'CL-06付款比例、CL-09知识产权授权期、CL-30争议管辖、CL-03贸易术语、CL-04交货期、CL-21合规报告'),
 ('HT-2025-018','2025Q3','CM-90订单12,000张',5,'CL-06付款比例、CL-09知识产权授权期、CL-19口头变更、CL-25语言基准、CL-27原产地证'),
]: ws.append(list(r))
for row in ws.iter_rows(min_row=4,max_row=6):
    for c in row: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
ws.append([]); ws.append(['系统性偏离识别','统计：付款比例偏离3/3份(100%)、知识产权授权期3/3份(100%)为系统性偏离；争议管辖/贸易术语/交货期各1/3；语言基准2/3、包装/合规/变更/原产地证各1/3'])
ws.append(['本次对应','本次草案v1.3再次偏离CL-06(预付50%)、CL-09(授权期+12月)、CL-25(英文为准)、CL-30(法院管辖)、CL-03(CIF)、CL-04(50天一次性)、CL-21(检测报告缺失)、CL-27(原产地证缺失)——与历史偏离条款高度重合，证实该供应商对资金条款与知识产权条款存在惯性偏离倾向'])
ws.append(['风险提示','①CL-06/CL-09连续3份合同偏离，属供应商谈判惯性而非偶发，应作为必改项且不接受口头承诺；②建议在修订稿中对CL-06/09设置"偏离即触发重新核验"条款；③历史偏离率100%的两条款若再偏离应升级供应商风险评级；④CL-30争议管辖为新增偏离模式，需警惕供应商借管辖条款转移争议成本'])
for row in ws.iter_rows(min_row=7):
    for c in row: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
for col,wd in zip('ABCDE',[14,10,20,12,80]): ws.column_dimensions[col].width=wd

# Sheet5 贸易术语金额口径
ws = out.create_sheet('贸易术语金额口径')
ttl(ws,'贸易术语CIF vs FOB对金额口径的影响提示')
ws.append([]); ws.append(['项目','内容'])
sh(ws[3])
for k,v in [
 ('标准口径(ST)','ST-03=FOB宁波港：$38/张为FOB参考价，买方另行承担国际运费与保险；ST-16卖方仅投保平安险至宁波港'),
 ('合同口径(CL)','CL-03=FOB→CIF洛杉矶港：$38/张单价口径未明示是否含国际运费与保险；CL-16卖方投保一切险至LA'),
 ('金额测算(附件04)','FOB口径：货款12,000×$38=$456,000＋国际运费12,000×0.15CBM×$45=$81,000＋货运保险$456,000×110%×0.3%=$1,504.80→到岸成本≈$538,505；其中物流成本合计≈$82,504.80'),
 ('口径影响①','若$38为CIF洛杉矶含运费保险价：合同总额仍$456,000，但内含物流成本约$82,505，纯货值口径≈$373,495——与ST-02"FOB参考价$38"不可直接比较，"单价相同"系口径假象'),
 ('口径影响②','若$38实为FOB价而误用CIF条款：买方将额外承担或重复计入运费保险约$82,505，或卖方报价不含运费导致到岸成本超预算'),
 ('口径影响③','责任时点改变：FOB宁波风险/费用转移在装柜时，CIF洛杉矶转移在LA到港——运输途中灭失/损坏风险承担方与保险索赔路径随之改变'),
 ('核验要求','签署前必须书面确认：①$38单价对应术语与价格构成（是否含国际运费/保险/关税）；②CIF项下运费与保险是否按实报销或含在单价内；③要求供应商提供CIF与FOB双口径报价拆分；④保险一切险的保险金额与索赔通道'),
]: ws.append([k,v])
for row in ws.iter_rows(min_row=4):
    for c in row: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
ws.column_dimensions['A'].width=18; ws.column_dimensions['B'].width=120

# Sheet6 口径说明
ws = out.create_sheet('口径说明')
ttl(ws,'核验口径说明')
ws.append([]); ws.append(['项目','口径'])
sh(ws[3])
for k,v in [
 ('核验方法','CL-01~30与ST-01~30一一对应逐条对照；判定类型=一致/弱化/加严/缺失/冲突/超标；风险分级按附件01高/中/低标准'),
 ('一致判定','条款表述不同但义务对等或对我方更有利计一致/加严；CL-16一切险优于平安险计加严(低)；CL-12仲裁地收窄至杭州不构成不利计一致'),
 ('高风险认定','CL-06预付50%>30%标准（资金安全）；CL-30法院诉讼兜底与CL-12 CIETAC仲裁冲突（争议管辖冲突）——均命中附件01高风险典型情形'),
 ('签署规则','机械执行附件01第四节：存在≥1高风险→不予签署退回修订；本合同命中即停，不再评估规则2~4'),
 ('数据来源','附件02合同条款+附件03标准模板+附件01核验规则+附件04基本信息+附件05历史偏离统计；全部判定可由条款文本独立复核'),
]: ws.append([k,v])
for row in ws.iter_rows(min_row=4):
    for c in row: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
ws.column_dimensions['A'].width=16; ws.column_dimensions['B'].width=110

out.save('simulation/attempt_deliverable.xlsx')
print('saved', out.sheetnames, '| 偏离条款:', len(dev), Counter(r[3] for r in dev))
