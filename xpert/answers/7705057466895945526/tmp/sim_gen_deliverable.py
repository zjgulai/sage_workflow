#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成 simulation/attempt_deliverable.xlsx（Q4商家增长瓶颈诊断报告）。"""
import sys
sys.path.insert(0, '/Users/pray/project/xpert/answers/7705057466895945526/tmp')
import importlib.util
spec=importlib.util.spec_from_file_location('calc','/Users/pray/project/xpert/answers/7705057466895945526/tmp/sim_blind_calc.py')
# 直接执行模块拿结果（会打印，忽略）
import io, contextlib
mod=importlib.util.module_from_spec(spec)
with contextlib.redirect_stdout(io.StringIO()):
    spec.loader.exec_module(mod)
info,res,main,GRP,meds=mod.info,mod.res,mod.main,mod.GRP,mod.meds
BT_NAME=mod.BT_NAME; MET=mod.MET; M=mod.M

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from collections import Counter,defaultdict

OUT='/Users/pray/project/xpert/answers/7705057466895945526/simulation/attempt_deliverable.xlsx'
thin=Border(*[Side(style='thin')]*4)
hdr_fill=PatternFill('solid',fgColor='D9E1F2')
tot_fill=PatternFill('solid',fgColor='FFF2CC')

def style_header(ws,ncols,row=1):
    for cell in ws[row]:
        cell.font=Font(bold=True); cell.fill=hdr_fill; cell.border=thin
        cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
    ws.freeze_panes=ws.cell(row=row+1,column=1)
def widths(ws,ws_):
    for i,w in enumerate(ws_,1): ws.column_dimensions[get_column_letter(i)].width=w

# 干预建议文案（按主瓶颈）
SUG={
 1:'合规整改优先：完成违规整改与申诉，恢复流量权重；整改达标前暂停双11资源倾斜；积分>=30或新增L2即冻结观察',
 2:'履约时效治理：排查大件/跨仓发货链路，48h内发货率与退货率纳入周考核',
 3:'补齐货盘：按类目SKU下限补齐在售款，缺货SKU优先回补或替代链接',
 4:'流量结构优化：提升自然搜索权重，检查标题/类目/评价基建，控制广告依赖度',
 5:'转化提效：优化主图/详情/价格锚点与买家秀，A/B测试详情页',
 6:'价格力修复：评估组合装/满减/优惠券拉升客单，核对类目价格带',
 7:'复购召回：启用会员券/订阅购/私域召回，针对耗材类推连带购',
 0:'维持现有扶持策略，关注大促期间流量与库存水位',
}
wb=Workbook()

# Sheet1 分层判定
ws=wb.active; ws.title='分层判定'
ws.append(['商家ID','商家名称','主营类目','基准组','入驻日期','距基准日天数','近30天GMV(USD)','新店判定','层级'])
for mid,name,cat,ob,pts,l2,gmv in sorted(M):
    i=info[mid]
    new_reason=[]
    if i['days']<90: new_reason.append(f"入驻{ob}距基准日{i['days']}天<90天")
    if gmv<20000: new_reason.append(f"近30天GMV {gmv:,}<20,000")
    layer_note = '新店（'+'；'.join(new_reason)+'）' if i['layer']=='新店' else ('头部（非新店且GMV≥200,000）' if i['layer']=='头部' else '成长（非新店且20,000≤GMV<200,000）')
    ws.append([mid,name,cat,i['grp'],ob,i['days'],gmv,i['layer']=='新店' and '是' or '否',i['layer']])
    ws.cell(row=ws.max_row,column=9).value=layer_note if False else ws.cell(row=ws.max_row,column=9).value
# 上面写法复杂，重写该列说明：直接在第10列加判定说明
ws.insert_cols(10)
for r in range(2,ws.max_row+1):
    mid=ws.cell(row=r,column=1).value; i=info[mid]
    if i['layer']=='新店':
        rs=[]
        if i['days']<90: rs.append(f"入驻距基准日{i['days']}天<90天")
        if i['gmv']<20000: rs.append(f"GMV {i['gmv']:,}<20,000")
        ws.cell(row=r,column=10).value='新店：'+'；'.join(rs)
    elif i['layer']=='头部': ws.cell(row=r,column=10).value='非新店且GMV≥200,000'
    else: ws.cell(row=r,column=10).value='非新店且20,000≤GMV<200,000'
style_header(ws,10)
widths(ws,[10,20,14,12,12,12,14,9,9,44])
for row in ws.iter_rows(min_row=2):
    for cell in row:
        cell.border=thin; cell.alignment=Alignment(vertical='center',wrap_text=True)

# Sheet2 瓶颈诊断明细
ws=wb.create_sheet('瓶颈诊断明细')
ws.append(['商家ID','商家名称','层级','基准组','违规积分','近90天L2','主瓶颈','全部触发瓶颈','关键判定值','干预建议'])
KEY={
 'M-1001':'积分12<30但近90天L2处罚=1次（2025-08-25 V-03 L2下架）→BT-01',
 'M-1002':'BT-01~07均未命中',
 'M-1003':'BT-01~07均未命中',
 'M-1004':'近90天L2处罚=1次（2025-08-15 V-01 L2）→BT-01（积分20在预警区间但L2已触发）',
 'M-1005':'CVR 2.60%<喂养瓶颈线2.88%→BT-05',
 'M-1006':'履约准时率94.3%<96%且发货51h>48h→BT-02',
 'M-1007':'复购率9.0%<玩具早教瓶颈线11.2%→BT-07；积分25列合规观察',
 'M-1008':'违规积分30≥30→BT-01；复购率10.0%<11.2%→BT-07',
 'M-1009':'AOV 36<孕产服饰瓶颈线40.8→BT-06',
 'M-1010':'履约准时率93.1%<96%且发货55h>48h→BT-02',
 'M-1011':'AOV 17<耗材复购瓶颈线20.4→BT-06；积分22列合规观察',
 'M-1012':'CVR 2.80%<健康监测瓶颈线3.04%→BT-05',
 'M-1013':'在售SKU 3<家居寝具下限4且缺货6天≥5→BT-03；曝光764,037<成长层中位数×0.6=844,543→BT-04',
 'M-1014':'积分40+L2×1→BT-01；退货率10.6%>10%→BT-02；缺货5天→BT-03；复购11.0%<11.2%→BT-07',
 'M-1015':'CVR 2.20%<孕产服饰瓶颈线2.40%→BT-05',
 'M-1016':'BT-01~07均未命中',
 'M-1017':'曝光761,900<成长层中位数×0.6=844,543→BT-04',
 'M-1018':'复购率16.0%<喂养瓶颈线20.8%→BT-07；积分28列合规观察',
 'M-1019':'缺货7天≥5→BT-03',
 'M-1020':'积分35+L2×1→BT-01',
 'M-1021':'曝光761,900<成长层中位数×0.6=844,543→BT-04',
 'M-1022':'在售SKU 4<玩具早教下限5→BT-03',
 'M-1023':'积分45+L2×2→BT-01',
 'M-1024':'曝光334,982<新店层中位数×0.6=367,593→BT-04',
 'M-1025':'复购率15.0%<喂养瓶颈线20.8%→BT-07；积分21列合规观察',
 'M-1026':'积分33≥30→BT-01',
 'M-1027':'AOV 16<耗材复购瓶颈线20.4→BT-06；积分24列合规观察',
 'M-1028':'履约准时率94.7%<96%且发货50h>48h→BT-02',
}
for mid,name,cat,ob,pts,l2,gmv in sorted(M):
    i=info[mid]; mn=main[mid]
    allh='、'.join(res[mid]['all'])
    ws.append([mid,name,i['layer'],i['grp'],pts,l2,BT_NAME.get(mn,'经营健康'),allh,KEY[mid],SUG[mn]])
style_header(ws,10)
widths(ws,[10,20,8,12,9,10,14,30,52,50])
for row in ws.iter_rows(min_row=2):
    for cell in row:
        cell.border=thin; cell.alignment=Alignment(vertical='top',wrap_text=True)

# Sheet3 瓶颈分布统计
ws=wb.create_sheet('瓶颈分布统计')
ws.append(['一、按主瓶颈分布（分母=28家商家）'])
ws.append(['主瓶颈','商家数','占比','商家ID'])
c=Counter(BT_NAME.get(main[m],'经营健康') for m in info)
for k in ['合规处罚瓶颈','履约服务瓶颈','货品供给瓶颈','流量获取瓶颈','转化效率瓶颈','价格力瓶颈','复购留存瓶颈','经营健康']:
    ids='、'.join(sorted(m for m in info if BT_NAME.get(main[m],'经营健康')==k))
    ws.append([k,c[k],f'{c[k]/28*100:.1f}%',ids])
ws.append(['合计',28,'100.0%','—'])
for cell in ws[ws.max_row]: cell.font=Font(bold=True); cell.fill=tot_fill; cell.border=thin
ws.append([])
ws.append(['二、全部触发瓶颈次数（分母=30项触发，一户可触发多条）'])
ws.append(['规则','瓶颈类型','触发商家数','触发ID'])
trig=Counter()
for mid in info:
    for h in res[mid]['hits']: trig[h]+=1
for k in [1,2,3,4,5,6,7]:
    ids='、'.join(sorted(m for m in info if k in res[m]['hits']))
    ws.append([f'BT-0{k}',BT_NAME[k],trig[k],ids])
ws.append([])
ws.append(['三、按层级×主瓶颈交叉分布'])
ws.append(['层级']+[BT_NAME[k] for k in [1,2,3,4,5,6,7]]+['经营健康','合计'])
for layer in ('头部','成长','新店'):
    row=[layer]
    tot=0
    for k in [1,2,3,4,5,6,7]:
        n=sum(1 for m in info if info[m]['layer']==layer and main[m]==k); row.append(n); tot+=n
    nh=sum(1 for m in info if info[m]['layer']==layer and main[m]==0); row.append(nh); tot+=nh; row.append(tot)
    ws.append(row)
ws.append(['合计']+[sum(1 for m in info if main[m]==k) for k in [1,2,3,4,5,6,7]]+[sum(1 for m in info if main[m]==0),28])
ws.append([])
ws.append(['四、按基准组×主瓶颈交叉分布'])
ws.append(['基准组']+[BT_NAME[k] for k in [1,2,3,4,5,6,7]]+['经营健康','合计'])
for g in GRP:
    row=[g]; tot=0
    for k in [1,2,3,4,5,6,7]:
        n=sum(1 for m in info if info[m]['grp']==g and main[m]==k); row.append(n); tot+=n
    nh=sum(1 for m in info if info[m]['grp']==g and main[m]==0); row.append(nh); tot+=nh; row.append(tot)
    ws.append(row)
ws.append(['合计']+[sum(1 for m in info if main[m]==k) for k in [1,2,3,4,5,6,7]]+[sum(1 for m in info if main[m]==0),28])
style_header(ws,1,row=1)
# 手动加粗各节标题行
for r in range(1,ws.max_row+1):
    v=ws.cell(row=r,column=1).value
    if isinstance(v,str) and (v.startswith('一、') or v.startswith('二、') or v.startswith('三、') or v.startswith('四、') or v in ('主瓶颈','规则','层级','基准组')):
        for cell in ws[r]: cell.font=Font(bold=True)
widths(ws,[16,16,12,60])
for row in ws.iter_rows():
    for cell in row:
        cell.border=thin; cell.alignment=Alignment(vertical='top',wrap_text=True)

# Sheet4 合规观察名单
ws=wb.create_sheet('合规观察名单')
ws.append(['商家ID','商家名称','违规积分','近90天L2','主营类目','层级','列入依据','升级条件'])
obs=[m for m in sorted(info) if 20<=info[m]['pts']<=29 and 1 not in res[m]['hits']]
for mid in obs:
    i=info[mid]
    ws.append([mid,i['name'],i['pts'],i['l2'],i['cat'],i['layer'],'违规积分20~29且未触发BT-01（合规预警区间）','积分>=30或新增L2处罚即升级为BT-01合规处罚瓶颈'])
ws.append(['合计',len(obs),'家','','','','',''])
for cell in ws[ws.max_row]: cell.font=Font(bold=True); cell.fill=tot_fill; cell.border=thin
style_header(ws,8)
widths(ws,[10,20,10,11,14,8,40,44])
for row in ws.iter_rows(min_row=2):
    for cell in row:
        cell.border=thin; cell.alignment=Alignment(vertical='top',wrap_text=True)

# Sheet5 分层策略与双11扶持衔接
ws=wb.create_sheet('扶持策略衔接')
ws.append(['维度','内容'])
notes=[
 ['分层结果','头部4家（M-1001/M-1002/M-1003/M-1016）、成长13家、新店11家；分母=28家商家池'],
 ['头部策略','保GMV优先：流量倾斜+大促坑位+专属客户成功；合规问题一票否决——M-1001触发BT-01（L2处罚），当期扶持资格暂停，先完成整改申诉'],
 ['成长策略','扶持主力：按主瓶颈定向赋能——BT-02履约×3（M-1006/M-1010/M-1028）、BT-03供给×3（M-1013/M-1019/M-1022）、BT-04流量×2（M-1017/M-1021）、BT-07复购×2（M-1007/M-1025）、BT-05转化×1（M-1005）、BT-06价格×1（M-1011）、BT-01合规×1（M-1004暂停扶持）'],
 ['新店策略','冷启动扶持：新店流量包+类目对标指导+合规前置审核——BT-01×5（M-1008/M-1014/M-1020/M-1023/M-1026）优先合规整改，BT-05×2、BT-06×2、BT-04×1、BT-07×1按干预任务验收恢复扶持'],
 ['合规观察','5家商家列入合规观察名单（M-1007/M-1011/M-1018/M-1025/M-1027），积分20~29未触发BT-01；纳入月度复查，积分>=30或新增L2即升级'],
 ['政策衔接','双11窗口2025-11-08~11-21；扶持资格以本诊断为准：BT-01商家当期资格暂停，BT-02~07按干预任务验收后恢复；合规门槛按层级（头部积分<20且无L2/成长<25/新店<15），M-1004/M-1007/M-1011/M-1018/M-1025/M-1027/M-1001需先核积分与L2记录'],
 ['健康商家','M-1002/M-1003/M-1016三家BT-01~07均未命中，维持现有扶持策略，关注大促流量与库存水位'],
]
for r in notes: ws.append(r)
style_header(ws,2,row=1)
ws['A1'].font=Font(bold=True)
widths(ws,[14,120])
for row in ws.iter_rows(min_row=2):
    row[0].font=Font(bold=True); row[0].alignment=Alignment(vertical='top')
    row[1].alignment=Alignment(vertical='top',wrap_text=True)

wb.save(OUT)
print('saved',OUT)
