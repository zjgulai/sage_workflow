# -*- coding: utf-8 -*-
import pickle, collections
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter
pop=pickle.load(open('tmp/sim_work/pop.pkl','rb'))
BASE='/Users/pray/project/xpert/answers/7705057337400217398'

def person(s):
    s=str(s)
    return s.split('-')[-1] if '-' in s else s

def devs_for(ct,r):
    out=[]
    if ct=='CT-A':
        doc,date,app,amt,sup,rev,lv,st=r
        if rev in (None,''): out.append('①复核人字段为空')
        if rev not in (None,'') and person(rev)==person(app): out.append('②复核人与申请人为同一人（复核人含职务前缀，按姓名比对）')
        if amt is not None and float(amt)>=10000 and lv=='专员': out.append('③金额≥US$10,000且复核级别=专员')
    elif ct=='CT-B':
        doc,date,ordno,amt,app,appr,lv,st=r
        if appr in (None,''): out.append('①审批人字段为空')
        if amt is not None and float(amt)>=500 and lv=='专员': out.append('②退款金额≥US$500且审批级别=专员')
    elif ct=='CT-C':
        doc,date,ordno,oamt,disc,app,appr,lv,st=r
        if appr in (None,''): out.append('①审批人字段为空')
        d=float(disc) if disc is not None else None
        if d is not None and d>=30 and lv!='总监': out.append('②折扣率≥30%且审批级别≠总监')
        if d is not None and d>=10 and lv=='专员': out.append('③折扣率≥10%且审批级别=专员')
    elif ct=='CT-D':
        doc,date,batch,ch,amt,rate,proc,esc,days,st=r
        if rate is not None and float(rate)>=0.5 and esc=='否': out.append('①差异率≥0.5%且未升级财务')
        if days is not None and float(days)>10: out.append('②处理时长>10天')
    elif ct=='CT-E':
        doc,date,fee,amt,bud,lv,st=r
        if bud in (None,''): out.append('①预算占用编号为空')
        if amt is not None and float(amt)>5000 and lv=='专员': out.append('②金额>US$5,000且审批级别=专员（应CFO）')
    return out

TDR={'CT-A':5,'CT-B':5,'CT-C':7,'CT-D':7,'CT-E':10}
NAME2CT={'付款审批单':'CT-A','退款审批单':'CT-B','促销折扣审批单':'CT-C','结算差异处理单':'CT-D','期间费用报销单':'CT-E'}
SHEET_LABEL={'付款审批单':'CT-A供应商付款审批','退款审批单':'CT-B退款审批','促销折扣审批单':'CT-C促销折扣审批','结算差异处理单':'CT-D平台结算差异处理','期间费用报销单':'CT-E期间费用报销审批'}

wb=Workbook(); fill=PatternFill('solid',fgColor='D9E1F2'); bad=PatternFill('solid',fgColor='FCE4EC')
def styl(ws,widths):
    for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
    for c in ws[1]: c.font=Font(bold=True); c.fill=fill; c.alignment=Alignment(wrap_text=True,vertical='center')

# Sheet1 抽样方案
ws=wb.active; ws.title='抽样方案'
ws.append(['棉朵BloomBaby · 控制测试样本与测试结果报告（任务AUD-2025-IC-07；基准日2025-11-01；测试期2025-01-01~10-31）'])
ws.append(['控制编号','控制名称','重要性','TDR','有效总体N','目标样本量n','抽样间隔k','起点p','抽样方式','实际样本数'])
plan=[]
for name,v in pop.items():
    ct=v['ct']; N=v['N']; nt=v['n_target']
    if N<nt: mode,k,p,act='普查（N<n，全查）','—','—',N
    else: mode,k,p,act='系统抽样',v['k'],v['p'],len(v['positions'])
    imp={'CT-A':'重大','CT-B':'重大','CT-C':'重要','CT-D':'重要','CT-E':'一般'}[ct]
    ws.append([ct,SHEET_LABEL[name],imp,f'{TDR[ct]}%',N,nt,k,p,mode,act])
    plan.append((name,ct,N,nt,k,p,act,mode))
ws.append([])
ws.append(['抽样方法说明','SM-R03：有效总体按"业务日期+单据编号"升序排序；k=⌊N/n⌋；p=(任务编号数字和16 mod k)+1；样本位置=p-1+jk（0起），直至<N；实际样本数=⌊(N-p)/k⌋+1。'])
ws.append(['偏差率口径','SM-R05：样本偏差率=样本偏差数/实际样本数；>TDR控制无效须整改重测；0<率≤TDR基本有效列观察项；=0有效。'])
styl(ws,[10,26,8,8,10,10,10,8,16,10])

# Sheet2 样本明细
ws=wb.create_sheet('样本明细')
ws.append(['控制','样本序号','单据编号','业务日期','关键字段','偏差判定','偏差原因'])
all_rows=[]
for name,v in pop.items():
    ct=v['ct']; hdr=v['hdr']; valid=v['valid']
    for pos in v['positions']:
        r=valid[pos]
        key=' | '.join(f'{hdr[j]}={r[j]}' for j in range(len(hdr)) if hdr[j] not in('状态',) and r[j] not in(None,''))
        # shorten: keep doc,date + control key fields
        doc=r[0]; date=r[1]
        if ct=='CT-A': key=f'申请人={r[2]} 金额={r[3]} 复核人={r[5]} 复核级别={r[6]}'
        elif ct=='CT-B': key=f'订单={r[2]} 退款金额={r[3]} 申请人={r[4]} 审批人={r[5]} 审批级别={r[6]}'
        elif ct=='CT-C': key=f'订单={r[2]} 折扣率={r[4]}% 申请人={r[5]} 审批人={r[6]} 审批级别={r[7]}'
        elif ct=='CT-D': key=f'批次={r[2]} 渠道={r[3]} 差异率={r[5]}% 是否升级财务={r[7]} 处理时长={r[8]}天'
        elif ct=='CT-E': key=f'费用类型={r[2]} 金额={r[3]} 预算占用={r[4]} 审批级别={r[5]}'
        ds=devs_for(ct,r)
        ws.append([ct,pos+1,doc,date,key,'偏差' if ds else '无偏差','；'.join(ds) if ds else '—'])
        if ds:
            for c in ws[ws.max_row]: c.fill=bad
        all_rows.append((ct,pos+1,doc,ds))
styl(ws,[8,9,16,12,72,9,56])

# Sheet3 偏差清单
ws=wb.create_sheet('偏差清单')
ws.append(['控制','样本序号','单据编号','业务日期','偏差原因','金额/关键值','判定依据'])
ndev=0
for ct,pos,doc,ds in all_rows:
    for d in ds:
        ndev+=1
        # find row for key value
        r=None
        for name,v in pop.items():
            if v['ct']==ct:
                for p2 in v['positions']:
                    rr=v['valid'][p2]
                    if rr[0]==doc and p2+1==pos: r=rr
        kv=''
        if r:
            if ct=='CT-A': kv=f"金额USD={r[3]} 复核级别={r[6]}"
            elif ct=='CT-B': kv=f"退款金额USD={r[3]} 审批级别={r[6]}"
            elif ct=='CT-C': kv=f"折扣率={r[4]}% 审批级别={r[7]}"
            elif ct=='CT-D': kv=f"差异率={r[5]}% 是否升级财务={r[7]} 处理时长={r[8]}天"
            elif ct=='CT-E': kv=f"金额USD={r[3]} 审批级别={r[5]} 预算占用={r[4]}"
        ws.append([ct,pos,doc,r[1] if r else '',d,kv,'附件02偏差判定标准'])
styl(ws,[8,9,16,12,52,44,18])

# Sheet4 测试结论
ws=wb.create_sheet('测试结论')
ws.append(['控制','N','n','k','p','实际样本数','样本偏差数','样本偏差率','TDR','测试结论','观察项/整改建议'])
concl_rows=[]
for name,v in pop.items():
    ct=v['ct']; valid=v['valid']
    smp=[valid[p] for p in v['positions']]
    nd=sum(1 for r in smp if devs_for(ct,r))
    rate=nd/len(smp)
    if rate> TDR[ct]/100: c='控制无效，须整改后重新测试'
    elif rate>0: c='控制基本有效，列观察项并建议扩样复核'
    else: c='控制有效'
    sugg='—'
    if ct=='CT-E': sugg='普查发现3条偏差（预算未占用2条、金额>5000由专员审批1条），偏差率12.5%超TDR，建议暂停该控制相关报销并整改审批矩阵后重新测试'
    elif nd: sugg=f'偏差{nd}条，建议对偏差记录启动穿行复核并扩样验证'
    ws.append([ct,v['N'],v['n_target'],v['k'] if v['k'] else '—',v['p'] if v['p'] else '—',len(smp),nd,f'{rate:.2%}',f'{TDR[ct]}%',c,sugg])
    concl_rows.append((ct,nd,len(smp),rate))
ws.append([])
ws.append(['口径说明1','CT-A同一人判定：复核人字段含职务前缀（如"品牌总监-林悦""运营总监-陈默"），按去前缀后姓名与申请人比对；若按字段原文严格相等，样本内无此类偏差（样本偏差数0、结论变为"控制有效"），供口径备查。'])
ws.append(['口径说明2','总体界定：各sheet剔除状态∈{已作废,已冲正}后N=237/178/149/477/24；CT-E因N=24<目标n=29执行普查。'])
styl(ws,[8,8,8,8,8,12,10,12,8,30,60])

out=BASE+'/simulation/attempt_deliverable.xlsx'
wb.save(out)
print('saved',out,'defect rows:',ndev)
for ct,nd,ns,rate in concl_rows: print(ct,'dev',nd,'/',ns,f'{rate:.2%}')
