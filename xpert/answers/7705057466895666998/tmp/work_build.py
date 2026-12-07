# -*- coding: utf-8 -*-
import json
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font,Alignment,PatternFill,Border,Side
from openpyxl.utils import get_column_letter
calc=json.load(open('tmp/work_calc.json'))
grades=calc['grades'];per=calc['per'];tot=calc['tot'];ch=calc['channel']
wb=Workbook()
thin=Side(style='thin',color='999999');border=Border(left=thin,right=thin,top=thin,bottom=thin)
hf=PatternFill('solid',fgColor='D9E1F2');bf=Font(bold=True);wrap=Alignment(wrap_text=True,vertical='top')
def style(ws,ncol,nrows,start=2):
    for row in ws.iter_rows(min_row=start,max_row=nrows):
        for c in row:c.border=border;c.alignment=wrap
def widths(ws,ws_):
    for i,w in enumerate(ws_,1):ws.column_dimensions[get_column_letter(i)].width=w
# S1 分级判定表
ws=wb.active;ws.title='批次分级判定表(RC-03)'
ws.append(['内部批次号','供应商批次号','生产日期区间','入库日期','入库数量(件)','与缺陷窗口(2025-09-05~09-24)关系','分级','判定依据'])
for c in ws[1]:c.font=bf;c.fill=hf;c.border=border
for rk in sorted(grades):
    g=grades[rk]
    ws.append([rk,g['sup'],f"{g['ps']}~{g['pe']}",'见附件02',g['in_qty'],'相交' if g['grade']=='A级' else ('邻近≤7天' if g['grade']=='B级' else '不相交且>7天'),g['grade'],g['why']])
style(ws,8,len(grades)+1);widths(ws,[16,14,22,10,12,26,8,44])
# S2 A级暴露量
ws2=wb.create_sheet('A级批次暴露量明细')
hdr=['内部批次号','供应商批次','在库-杭州仓','在库-FBA美西','在库-FBA欧洲','在库-墨西哥仓','在库小计','在途','已售-Amazon US','已售-Amazon EU','已售-Shopify US','已售-TikTok Shop US','已售-MercadoLibre MX','已售小计','暴露合计(在库+在途+已售)','入库数量','勾稽']
ws2.append(hdr)
for c in ws2[1]:c.font=bf;c.fill=hf;c.border=border
tw=[0]*6
for rk in sorted(per):
    p=per[rk];wd=p['wh_detail'];sd=p['sold_detail']
    row=[rk,grades[rk]['sup'],wd.get('杭州仓在库',0),wd.get('FBA美西在库',0),wd.get('FBA欧洲在库',0),wd.get('墨西哥仓在库',0),
         p['wh'],p['tr'],sd.get('Amazon US',0),sd.get('Amazon EU',0),sd.get('Shopify US',0),sd.get('TikTok Shop US',0),sd.get('MercadoLibre MX',0),
         p['sold'],p['exp'],p['in'],'一致' if p['exp']==p['in'] else '不一致']
    ws2.append(row)
    for i in range(2,6):tw[i]+=row[i]
ws2.append(['A级合计','—',tw[2],tw[3],tw[4],tw[5],tot['wh'],tot['tr'],ch.get('Amazon US',0),ch.get('Amazon EU',0),ch.get('Shopify US',0),ch.get('TikTok Shop US',0),ch.get('MercadoLibre MX',0),tot['sold'],tot['wh']+tot['tr']+tot['sold'],'—','—'])
style(ws2,16,len(per)+2);widths(ws2,[16,13,11,11,11,12,10,8,12,12,12,14,14,10,16,10,9])
# S3 渠道执行
ws3=wb.create_sheet('渠道召回执行汇总')
ws3.append(['渠道','对应库存位置','召回发起方式','所需材料','时限要求','消费者通知'])
for c in ws3[1]:c.font=bf;c.fill=hf;c.border=border
exec_rows=[
 ['Amazon US（FBA美西）','FBA美西在库510件+已售2355件','Seller Central提交Recall case+Removal Order，按ASIN级下架BS-300全部库存','事件编号AQ-2025-1101-003、检测报告SGS-2025-88412、受影响批次清单','24小时内冻结/下架，72小时内提交case','平台侧自动通知已购消费者并办理退款'],
 ['Amazon EU（FBA欧洲，DE/UK站）','FBA欧洲在库370件+已售1465件','同上，欧洲站点分别提交','同上','24小时内冻结/下架','平台侧自动通知'],
 ['Shopify US（独立站）','已售600件（无自营在库）','自营召回：下架产品页+购物车拦截+已购客户邮件通知+全额退款','事件说明（英/西语模板）、批次清单','48小时内完成下架，72小时内发出邮件通知','邮件+订单页横幅，提供prepaid return label'],
 ['TikTok Shop US','已售480件（无自营在库）','商家后台提交「商品召回」工单，关联事件编号','事件编号、检测报告、批次清单、在库冻结截图','24小时内提交工单','平台侧通知+商家补充站内信'],
 ['Mercado Libre MX','墨西哥仓在库55件+已售405件','卖者中心>售后>官方召回流程（Plataforma de retiro），西语材料','事件编号、检测报告（需西语摘要）、批次清单','72小时内提交','平台侧通知，提供墨西哥本地退货地址'],
]
for r in exec_rows:ws3.append(r)
style(ws3,6,6);widths(ws3,[22,26,40,40,26,32])
# S4 口径说明
ws4=wb.create_sheet('口径与处置说明')
lines=[
 'BS-300受影响批次识别与召回范围报告 · 口径与处置说明',
 '',
 '一、事件与判定口径',
 '事件AQ-2025-1101-003：BS-300二类婴儿洗发沐浴250ml防腐剂MIT/CMIT复配0.012%超内控限值0.0015%（8倍），SGS-2025-88412，一级事件。',
 '缺陷窗口=2025-09-05~09-24（含首尾），以供应商SUP-A01产线P2配比泵计量漂移根因为准（RC-02）。',
 '分级按RC-03：A级=供应商批次生产区间与窗口相交→5个内部批次；B级=不相交但止日距窗口起始≤7天或起始日距窗口结束≤7天→4个；C级=其余→2个。注意：内部批次号日期(RK-入库日)不等于生产日，须以附件02供应商批次生产区间判定——RK-20250905-01/02入库日在窗口起始日但对应P-2509-01生产于09-01~09-03，判B级不判A级。',
 '',
 '二、FBA混储口径处理原则（RC-05）',
 'FBA仓库存混储、平台侧无法按批次隔离；我方ERP按装箱批次归集的FBA在库量为估计值。Amazon侧召回按ASIN级处理，A级批次发往FBA数量（在库+已售+在途）作为该ASIN暴露量下限，实际下架范围以平台Removal Order为准。',
 '本批数据勾稽：每个A级批次 在库+在途+已售(2025-08~10)=入库数量，暴露合计与入库量一致，可复算。',
 '',
 '三、B/C级批次处置建议',
 'B级4批次（RK-20250901-01、RK-20250905-01、RK-20250905-02、RK-20251004-01，现存量910件=在库760+在途150）：按RC-07暂不召回，全部现存量加贴「待检」标识、暂停对外发货，抽检合格放行/不合格升级A级（5个工作日出结果）。',
 'C级2批次（RK-20250822-01、RK-20251015-01，现存量950件=在库650+在途300）：例行监控不召回。',
 '',
 '四、口径说明与限制',
 '①已售=渠道已签收口径；渠道已发货未签收订单无法按批次追溯且量级小，未纳入暴露量（RC-04注明）。',
 '②在途=已发货未签收/未上架；本批A级批次在途=0（在途仅存在于B级RK-20251004-01的150件与C级RK-20251015-01的300件）。',
 '③BS-301虽同MIT/CMIT体系但产于P4线、CM-50/FW-80防腐体系不同，均不在召回范围（附件02口径）。',
 '④时限（RC-06）：确认A级后24h内冻结全部在库/在途；72h内向各渠道提交召回通知；7个自然日内完成首批退货入库并复核。',
]
for i,t in enumerate(lines,1):ws4.cell(row=i,column=1,value=t)
ws4.column_dimensions['A'].width=140
for row in ws4.iter_rows():
    for c in row:c.alignment=wrap
wb.save('simulation/attempt_deliverable.xlsx')
print('saved. A级合计',tot)
