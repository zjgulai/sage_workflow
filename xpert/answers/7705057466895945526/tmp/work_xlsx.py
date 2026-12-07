# -*- coding: utf-8 -*-
import json
from collections import Counter,defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font,Alignment,PatternFill,Border,Side
from openpyxl.utils import get_column_letter
bt=json.load(open('tmp/work_bt.json'))
# reload master/ledger names
from openpyxl import load_workbook
wb=load_workbook('attachments/附件01_商家主数据与分层规则.xlsx'); ws=wb['商家主数据']
master={}
for r in ws.iter_rows(min_row=3,values_only=True):
    if r[0]: master[r[0]]={'name':r[1],'cat':r[2],'date':str(r[3]),'score':r[4],'l2':r[5],'gmv':int(str(r[6]).replace(',',''))}
wb=load_workbook('attachments/附件02_商家经营指标台账.xlsx'); ws=wb['指标台账']
led={}
for r in ws.iter_rows(min_row=3,values_only=True):
    if r[0]: led[r[0]]={'exp':int(str(r[5]).replace(',','')),'cvr':r[9],'aov':r[7],'rep':r[11],'ontime':r[13],'ship':r[14],'ret':r[12],'sku':r[15],'oos':r[16]}
SUG={'BT-01':'合规整改优先：完成违规整改与申诉，恢复流量权重；整改达标前暂停资源倾斜',
'BT-02':'履约时效治理：排查大件/跨仓发货链路，48h内发货率与退货率纳入周考核',
'BT-03':'补齐货盘：按类目SKU下限补齐在售款，缺货SKU优先回补或替代链接',
'BT-04':'流量结构优化：提升自然搜索权重，检查标题/类目/评价基建，控制广告依赖度',
'BT-05':'转化提效：优化主图/详情/价格锚点与买家秀，A/B测试详情页',
'BT-06':'价格力修复：评估组合装/满减/优惠券拉升客单，核对类目价格带',
'BT-07':'复购召回：启用会员券/订阅购/私域召回，针对耗材类推连带购',
'健康':'经营健康：无瓶颈命中，维持现状并纳入常规监测'}
TN={'BT-01':'合规处罚瓶颈','BT-02':'履约服务瓶颈','BT-03':'货品供给瓶颈','BT-04':'流量获取瓶颈','BT-05':'转化效率瓶颈','BT-06':'价格力瓶颈','BT-07':'复购留存瓶颈','健康':'经营健康'}
thin=Border(*[Side(style='thin',color='999999')]*4)
hdr=PatternFill('solid',fgColor='DDEBF7'); hl=PatternFill('solid',fgColor='FCE4EC'); gr=PatternFill('solid',fgColor='E2EFDA')
def styl(ws,widths):
    for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
    for c in ws[1]:
        c.font=Font(bold=True); c.fill=hdr; c.alignment=Alignment(wrap_text=True,vertical='center'); c.border=thin
    for row in ws.iter_rows(min_row=2):
        for c in row: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
wb2=Workbook()
# Sheet1 分层判定
ws=wb2.active; ws.title='商家分层判定LT-01-04'
ws.append(['商家ID','商家名称','主营类目','入驻日期','入驻天数','近30天GMV(USD)','分层结果','基准组','判定依据'])
for mid in sorted(bt):
    m=master[mid]; r=bt[mid]
    if r['days']<90: why=f"入驻{r['days']}天<90天→新店"
    elif m['gmv']<20000: why=f"GMV{m['gmv']:,}<20,000→新店"
    elif m['gmv']>=200000: why='非新店且GMV≥200,000→头部'
    else: why='非新店且20,000≤GMV<200,000→成长'
    ws.append([mid,m['name'],m['cat'],m['date'],r['days'],m['gmv'],r['layer'],r['bench'],why])
styl(ws,[10,20,12,12,9,15,9,10,40])
ws.freeze_panes='A2'
# Sheet2 瓶颈诊断明细
ws2=wb2.create_sheet('瓶颈诊断明细BT-01-07')
ws2.append(['商家ID','商家名称','层级','基准组','违规积分','近90天L2','主瓶颈','全部触发瓶颈','诊断依据','干预建议'])
for mid in sorted(bt):
    m=master[mid]; r=bt[mid]; l=led[mid]
    basis=[]
    if 'BT-01' in r['bt']: basis.append(f"积分{m['score']}{'≥30' if m['score']>=30 else ''}{'；近90天L2='+str(m['l2'])+'次≥1' if m['l2']>=1 else ''}")
    if 'BT-02' in r['bt']: basis.append(f"准时率{l['ontime']}%/发货{l['ship']}h/退货{l['ret']}%触发履约阈值")
    if 'BT-03' in r['bt']: basis.append(f"SKU{l['sku']}或缺货{l['oos']}天触发供给阈值")
    if 'BT-04' in r['bt']: basis.append(f"曝光{l['exp']:,}<层级中位×0.6={r['exp_thr']:,.0f}")
    if 'BT-05' in r['bt']: basis.append(f"CVR{l['cvr']}%<基准线")
    if 'BT-06' in r['bt']: basis.append(f"AOV{l['aov']}<基准线")
    if 'BT-07' in r['bt']: basis.append(f"复购率{l['rep']}%<基准线")
    if not basis: basis.append('BT-01~07均未命中')
    ws2.append([mid,m['name'],r['layer'],r['bench'],m['score'],m['l2'],r['main'],('、'.join(r['bt']) if r['bt'] else '无'),'；'.join(basis),SUG[r['main']]])
    if r['main']!='健康':
        for c in ws2[ws2.max_row]: c.fill=hl if r['main']=='BT-01' else gr
styl(ws2,[10,20,8,10,9,10,10,26,60,44])
ws2.freeze_panes='A2'
# Sheet3 统计汇总
ws3=wb2.create_sheet('统计汇总与策略')
ws3.append(['维度','分组','商家数','占比(分母=28家)'])
lay=Counter(r['layer'] for r in bt.values()); mn=Counter(r['main'] for r in bt.values()); bn=Counter(r['bench'] for r in bt.values())
for k in ['头部','成长','新店']: ws3.append(['分层',k,lay[k],f"{lay[k]/28*100:.1f}%"])
for k in ['BT-01','BT-02','BT-03','BT-04','BT-05','BT-06','BT-07','健康']: ws3.append(['主瓶颈',TN[k],mn[k],f"{mn[k]/28*100:.1f}%"])
for k in sorted(bn): ws3.append(['基准组',k,bn[k],f"{bn[k]/28*100:.1f}%"])
# triggered counts (all, not just main)
trig=Counter()
for r in bt.values():
    for b in r['bt']: trig[b]+=1
ws3.append([])
ws3.append(['触发统计(全部命中,非仅主瓶颈)','','',''])
for k in ['BT-01','BT-02','BT-03','BT-04','BT-05','BT-06','BT-07']:
    ws3.append([TN[k],f"触发{trig[k]}家(其中主瓶颈{mn[k]}家)",'',''])
ws3.append([])
ws3.append(['分层策略与双11扶持衔接','','',''])
for t in ['头部(4家)：保GMV优先-流量倾斜+大促坑位+专属客户成功；合规问题一票否决；BT-01商家(M-1001)当期扶持资格暂停',
 '成长(13家)：扶持主力-按主瓶颈定向赋能；BT-01商家(M-1004)暂停扶持；其余按BT-02~07干预任务验收后恢复',
 '新店(11家)：冷启动扶持-新店流量包(曝光+30%)+类目对标指导+合规前置审核；GMV破20,000转成长',
 '合规观察名单(5家)：M-1007/M-1011/M-1018/M-1025/M-1027(违规积分20~29且未触发BT-01)，纳入周度合规巡检，积分触及30或近90天新增L2即升级处理',
 '双11衔接：扶持资格以本次诊断为准；BT-01商家(M-1001/M-1004/M-1008/M-1014/M-1020/M-1023/M-1026共7家)当期资格暂停，BT-02~07商家按干预任务验收后恢复对应层级权益']:
    ws3.append([t,'','',''])
styl(ws3,[14,44,10,16])
wb2.save('simulation/attempt_deliverable.xlsx')
print('saved')
