#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵BloomBaby 2026战略方案价值测算任务数据生成器
任务：7705057233416408867 公司战略与年度规划工作流 > 测算战略方案价值
生成：
  attachments/附件01_战略方案清单与投资测算.xlsx
  attachments/附件02_方案依赖与约束.xlsx
  attachments/附件03_估值规则与参数.xlsx
  attachments/附件04_市场与收入假设依据.xlsx
  deliverables/2026战略方案价值测算表.xlsx
  tmp/derived.json
与任务7705057079317548809共享：2025 GMV合计31.10(USD M)、2026目标38.41(USD M,+23.51%)。
"""
import json, itertools
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path('/Users/pray/project/xpert/answers/7705057233416408867')
ATT = ROOT / 'attachments'; DEL = ROOT / 'deliverables'; TMP = ROOT / 'tmp'

# ============ 估值参数（附件03规则V-01~08的唯一实现） ============
DISC = 0.12                      # 折现率
YEARS = [2026,2027,2028,2029,2030]
SCEN = {'乐观':(1.25,0.20),'基准':(1.00,0.60),'悲观':(0.70,0.20)}  # (收入乘数,概率)
INIT_CAP = 4.0                   # 2026战略投入池初始投资合计上限(USD M)

# ============ 4个战略方案 ============
# (代码, 名称, 战略方向, 责任部门, 初始投资M, 年运营成本M, 毛利率, 收入Y1-Y5, 启动时点, 依赖/备注)
OPTS = [
 ('A','东南亚站开拓','新市场拓展','海外运营中心',2.0,1.0,0.45,[1.5,3.5,6.0,8.5,11.0],'2026Q1','依赖TikTok Shop东南亚站点合规与本地履约商'),
 ('B','欧洲站加码','存量市场深耕','海外运营中心',1.5,0.8,0.48,[2.0,3.2,4.5,5.8,7.0],'2026Q1','依赖欧洲仓扩建与Amazon DE/UK listing优化'),
 ('C','品类扩张(童装+孕产)','品类组合拓展','商品中心',1.8,0.9,0.46,[0.8,2.0,3.8,5.5,7.5],'2026Q2','依赖童装/孕产供应商准入与合规认证'),
 ('D','私域会员体系','存量客户价值','品牌营销中心',0.8,0.5,0.55,[1.2,2.0,2.8,3.6,4.5],'2026Q1','依赖Shopify独立站改版与邮件/短信通道'),
]

def dfac(t): return 1/(1+DISC)**t   # t=1..5对应2026..2030年末

def npv(opt, mult=1.0):
    code,name,direction,dept,init,opex,margin,rev,start,note = opt
    cfs = [-init] + [rev[i]*margin*mult - opex for i in range(5)]
    # cfs[0]=t0投资; cfs[1..5]=各年末经营现金流(收入×毛利率×乘数−运营成本)
    return sum(cf/ (1+DISC)**t for t,cf in enumerate(cfs))

def payback(opt):
    """未折现累计现金流首次≥0的时点(年),t0=0"""
    code,name,direction,dept,init,opex,margin,rev,start,note = opt
    cum = -init
    for i,rv in enumerate(rev):
        cf = rv*margin - opex
        if cum + cf >= 0:
            # 在本年内线性插值
            frac = -cum / cf if cf>0 else 1.0
            return i + frac   # 第i+1个年度内,从0计
        cum += cf
    return None

def irr(opt, lo=-0.5, hi=3.0, tol=1e-7):
    """二分法求IRR(年金流t0..t5)"""
    code,name,direction,dept,init,opex,margin,rev,start,note = opt
    cfs = [-init] + [rv*margin - opex for rv in rev]
    def f(r): return sum(cf/(1+r)**t for t,cf in enumerate(cfs))
    flo, fhi = f(lo), f(hi)
    if flo*fhi>0: return None
    for _ in range(200):
        mid=(lo+hi)/2; fm=f(mid)
        if abs(fm)<tol: return mid
        if flo*fm<0: hi=mid; fhi=fm
        else: lo=mid; flo=fm
    return (lo+hi)/2

results={}
for o in OPTS:
    # OPTS元组下标: (code0,name1,方向2,dept3,init4,opex5,margin6,rev7,start8,note9)
    code=o[0]; o_init=o[4]; o_opex=o[5]; o_margin=o[6]; o_rev=o[7]
    gross_profit5 = sum(rv*o_margin for rv in o_rev)
    total_cost5 = o_init + o_opex*5
    results[code]=dict(
        name=o[1],dept=o[3],init=o_init,opex=o_opex,margin=o_margin,rev=o_rev,
        npv_base=round(npv(o),4),
        npv_opt=round(npv(o,1.25),4), npv_pes=round(npv(o,0.70),4),
        npv_exp=round(sum(npv(o,m)*p for s,(m,p) in SCEN.items()),4),
        payback=round(payback(o),2), irr=round(irr(o)*100,2),
        cum_rev5=round(sum(o_rev),2), gp5=round(gross_profit5,4),
        total_cost5=round(total_cost5,2),
        net5=round(gross_profit5-total_cost5,4),
        roi5=round((gross_profit5-total_cost5)/total_cost5*100,1),
    )

# ============ 组合筛选 ============
# 可行性: DC-01 init≤4.0; DC-06 init+Σ2026经营净亏损≤2.8; V-06 组合NPV>0
# DC-05: A+B同选时组合NPV扣减0.3M/年×5年年金现值因子(一次性)
ANNUITY5 = sum(dfac(t) for t in range(1,6))   # 5年期末年金现值因子@12%
def opcf_2026(o): return o[7][0]*o[6]-o[5]    # 2026经营现金流=收入×毛利率−运营成本
def combo_eval(combo):
    codes=[o[0] for o in combo]
    init_sum=sum(o[4] for o in combo)
    neg2026=sum(-opcf_2026(o) for o in combo if opcf_2026(o)<0)
    cash_use = init_sum + neg2026
    npv_sum=sum(npv(o) for o in combo)
    dc05 = 0.0
    if 'A' in codes and 'B' in codes:
        dc05 = 0.3*ANNUITY5
        npv_sum -= dc05
    return dict(codes=codes,init=init_sum,cash_use=cash_use,npv=npv_sum,dc05=dc05,
                ok01=init_sum<=INIT_CAP+1e-9, ok06=cash_use<=2.8+1e-9, okv=npv_sum>0)

combos=[]
for r in range(1,5):
    for combo in itertools.combinations(OPTS,r):
        e=combo_eval(combo); combos.append(e)
feasible=[e for e in combos if e['ok01'] and e['ok06'] and e['okv']]
best=max(feasible,key=lambda e:e['npv'])
print('ANNUITY5=',round(ANNUITY5,6))
for e in sorted(combos,key=lambda x:-x['npv'])[:8]:
    print(e['codes'],'init',e['init'],'cash',round(e['cash_use'],3),'npv',round(e['npv'],4),'ok',e['ok01'],e['ok06'],e['okv'])
print('BEST:',best['codes'],round(best['npv'],4))
for code in 'ABCD':
    r=results[code]
    print(code, r['name'], 'NPV',r['npv_base'],'exp',r['npv_exp'],'PB',r['payback'],'IRR',r['irr'],'ROI5',r['roi5'])

# ============ xlsx 样式 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13); NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    r = 1
    ws.cell(r,1,title).font = TITLE_FONT; r += 1
    if notes:
        for n in notes: ws.cell(r,1,n).font = NOTE_FONT; r += 1
        r += 1
    for j,h in enumerate(headers,1):
        c = ws.cell(r,j,h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    r += 1
    for row in rows_data:
        for j,v in enumerate(row,1):
            c = ws.cell(r,j,v); c.border = THIN; c.alignment = WRAP
            if isinstance(v,float): c.number_format='#,##0.00'
        r += 1
    for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width = w

# ============ 附件01 战略方案清单与投资测算 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '方案清单'
hdr = ['方案代码','方案名称','战略方向','责任部门','初始投资(USD M)','年运营成本(USD M)','毛利率%','预测收入2026','预测收入2027','预测收入2028','预测收入2029','预测收入2030','启动时点','备注']
data=[]
for o in OPTS:
    data.append([o[0],o[1],o[2],o[3],o[4],o[5],o[6]*100]+o[7]+[o[8],o[9]])
style_sheet(ws,hdr,data,[9,18,12,14,14,16,9,12,12,12,12,12,10,40],
 '棉朵BloomBaby · 2026战略方案清单与投资测算（战略规划部2025-11-01版）',
 notes=['口径：①初始投资=2026年Q1一次性投入（USD M），含系统/渠道建设/首批营销；②年运营成本=2026-2030每年持续运营支出（USD M）；③毛利率=方案收入对应的贡献毛利率；④预测收入=方案带来的新增GMV（USD M/年），非公司总GMV；⑤5年预测期2026-2030。'])
ws2 = wb.create_sheet('收入假设摘要')
ws2.append(['方案代码','方案名称','5年累计收入(USD M)','5年累计毛利贡献(USD M)','5年总成本(USD M)','备注'])
for o in OPTS:
    ws2.append([o[0],o[1],round(sum(o[7]),2),round(sum(rv*o[6] for rv in o[7]),2),round(o[4]+o[5]*5,2),''])
for row in ws2.iter_rows(min_row=2):
    for c in row: c.border=THIN; c.alignment=WRAP
for w,col in zip([10,18,18,20,16,30],'ABCDEF'): ws2.column_dimensions[col].width=w
wb.save(ATT/'附件01_战略方案清单与投资测算.xlsx')

# ============ 附件02 方案依赖与约束 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '依赖与约束'
hdr = ['约束编号','约束类型','约束内容','影响方案','约束来源']
cons = [
 ('DC-01','投资上限','2026年度战略投入池初始投资合计≤4.0M USD（不含各部门基线预算）；超出部分顺延至2027','全部方案','董事会2025-10战略会决议'),
 ('DC-02','正NPV门槛','入选方案基准情景NPV须>0，否则不予立项','全部方案','估值规则V-06'),
 ('DC-03','启动时点','方案A/B/D须2026Q1启动以赶上双11与黑五大促窗口；方案C允许2026Q2启动','A/B/D/C','大促日历'),
 ('DC-04','资源依赖','方案A依赖TikTok Shop东南亚站点合规完成（计划2026-02）；方案B依赖欧洲仓扩建（计划2026-03达产）；方案C依赖童装/孕产供应商准入（计划2026-04）','A/B/C','供应链与合规计划'),
 ('DC-05','互斥关系','方案A与方案B共享海外运营中心人力资源，若同时入选需追加0.3M USD/年人力成本（组合层面一次性扣减，不重复计入各方案）','A+B组合','人力资源部评估'),
 ('DC-06','现金流约束','入选方案2026年现金消耗=Σ初始投资+Σ2026年经营净亏损（经营现金流<0部分的绝对值）≤2.8M USD（公司2026自由现金流约2.8M）','全部方案','财务部2026预算'),
]
style_sheet(ws,hdr,[list(c) for c in cons],[10,12,70,12,24],
 '棉朵BloomBaby · 2026战略方案依赖与约束',
 notes=['说明：DC-05为组合约束——方案A与B同时入选时，海外运营中心需追加0.3M USD/年人力成本，价值测算须在组合层面体现。'])
wb.save(ATT/'附件02_方案依赖与约束.xlsx')

# ============ 附件03 估值规则与参数 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '估值规则'
hdr = ['规则编号','规则名称','规则内容','适用范围']
rules = [
 ('V-01','估值期','估值期=2026-2030共5个年度；t0=2026年初（初始投资时点），t1~t5=2026~2030各年末','全部方案'),
 ('V-02','现金流口径','各年经营现金流=预测收入×毛利率−年运营成本；初始投资在t0一次性发生不折现；不考虑残值与税盾','全部方案'),
 ('V-03','折现率','折现率=12%/年（公司加权平均资本成本WACC口径，财务部2025-10版）','全部方案'),
 ('V-04','NPV公式','NPV=Σ(CF_t÷(1+12%)^t)，t=0..5；CF_0=−初始投资，CF_t=第t年经营现金流','全部方案'),
 ('V-05','回收期','投资回收期=未折现累计现金流首次≥0的时点，按年内线性插值计（年）','全部方案'),
 ('V-06','入选门槛','方案基准情景NPV>0方可入选；组合须同时满足DC-01（初始投资≤4.0M）、DC-06（2026现金消耗≤2.8M）、DC-05（A+B组合扣0.3M/年人力现值），在可行组合中取NPV合计最大者','组合筛选'),
 ('V-07','情景分析','收入情景乘数：乐观×1.25(概率20%)、基准×1.00(概率60%)、悲观×0.70(概率20%)；情景仅缩放收入，成本与投资不变；期望NPV=Σ(情景NPV×概率)','稳健性检验'),
 ('V-08','交付要求','输出《2026战略方案价值测算表》xlsx：含估值口径、各方案现金流与NPV、情景分析、组合筛选（含DC-05人力调整）、结论与建议五部分','最终交付物'),
]
for r in rules: ws.append(list(r))
for row in ws.iter_rows(min_row=3):
    for c in row: c.alignment = WRAP
for w,col in zip([10,16,120],'ABC'): ws.column_dimensions[col].width = w
wb.save(ATT/'附件03_估值规则与参数.xlsx')

# ============ 附件04 市场与收入假设依据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '假设依据'
hdr = ['方案代码','方案名称','目标市场','市场规模参照(USD M)','关键假设','假设依据']
assume = [
 ('A','东南亚站开拓','TikTok Shop TH/MY+Shopify东南亚','2026E可及市场约1,200','Y5收入11.0M对应渗透率约0.9%；客单价约16-20USD','2025Q3东南亚母婴电商增速+CAGR 11.5%；我方TikTok US已验证达人模式'),
 ('B','欧洲站加码','Amazon DE/UK+Shopify EU','现有欧洲可及市场约2,300','Y5收入7.0M对应份额提升约0.3pp；依托CM-90/BS-4P等家居优势品类','欧洲站2025Q3放量+23%；Amazon DE/UK listing优化空间明确'),
 ('C','品类扩张(童装+孕产)','全球可及市场新增约800','童装+孕产2026E TAM约800','Y5收入7.5M对应份额约0.9%；新品类爬坡期长','品类战略评估：童装/孕产为白空间；供应链复用度高'),
 ('D','私域会员体系','存量客户池约42万家','Shopify+邮件触达存量GMV约14M','Y5收入4.5M对应存量GMV提升约32%；复购率从18%提至24%','Shopify独立站毛利率最高；会员体系行业基准复购提升15-25%'),
]
for r in assume: ws.append(list(r))
for row in ws.iter_rows(min_row=2):
    for c in row: c.border=THIN; c.alignment=WRAP
for w,col in zip([10,18,30,20,60,50],'ABCDEF'): ws.column_dimensions[col].width=w
wb.save(ATT/'附件04_市场与收入假设依据.xlsx')

# ============ 交付物 ============
best_codes = best['codes']; best_init = best['init']; best_npv = best['npv']
name_of = {o[0]:o[1] for o in OPTS}

wbk = openpyxl.Workbook()
w = wbk.active; w.title='估值口径'
w.append(['棉朵BloomBaby · 2026战略方案价值测算表（基准日2025-11-01）'])
w.append([])
for r in [['项目','内容'],
 ['估值方法','5年期(2026-2030)DCF：t0初始投资，t1~t5经营现金流=收入×毛利率−运营成本，折现率12%'],
 ['情景参数','乐观×1.25(20%)/基准×1.00(60%)/悲观×0.70(20%)，仅缩放收入'],
 ['组合约束','DC-01初始投资≤4.0M、DC-06首年现金消耗≤2.8M、V-06入选NPV>0、DC-05 A+B组合扣0.3M/年人力现值'],
 ['数据来源','附件01方案清单、附件02依赖约束、附件03估值规则、附件04假设依据']]:
    w.append(r)
for row in w.iter_rows(min_row=2):
    for c in row: c.border=THIN; c.alignment=WRAP
for wc,col in zip([24,110],'AB'): w.column_dimensions[col].width=wc

w = wbk.create_sheet('方案现金流与NPV')
hdr=['方案','初始投资','年运营成本','毛利率%','2026CF','2027CF','2028CF','2029CF','2030CF','NPV基准','NPV乐观','NPV悲观','期望NPV','回收期(年)','IRR%']
data=[]
for o in OPTS:
    r=results[o[0]]
    cfs=[round(rv*o[6]-o[5],4) for rv in o[7]]
    data.append([o[0]+' '+o[1],o[4],o[5],o[6]*100]+cfs+[r['npv_base'],r['npv_opt'],r['npv_pes'],r['npv_exp'],r['payback'],r['irr']])
style_sheet(w,hdr,data,[26,11,11,9,10,10,10,10,10,10,10,10,10,11,8],
 '各方案5年现金流与NPV（USD M）',
 notes=['口径：CF=预测收入×毛利率−年运营成本；NPV=-初始投资+ΣCF_t/1.12^t；回收期为未折现口径年内插值；IRR为年金流内部收益率。'])

w = wbk.create_sheet('组合筛选')
hdr=['组合','方案','初始投资合计','2026现金消耗','基准NPV合计(含DC-05)','DC-01≤4.0','DC-06≤2.8','V-06>0','可行','备注']
for e in sorted(combos,key=lambda x:-x['npv']):
    note=''
    if 'A' in e['codes'] and 'B' in e['codes']: note='含DC-05扣减%.4fM(0.3M/年×年金因子%.4f)'%(e['dc05'],ANNUITY5)
    w.append(['+'.join(e['codes']),'、'.join(name_of[c] for c in e['codes']),
              round(e['init'],2),round(e['cash_use'],3),round(e['npv'],4),
              '是' if e['ok01'] else '否','是' if e['ok06'] else '否','是' if e['okv'] else '否',
              '可行' if (e['ok01'] and e['ok06'] and e['okv']) else '不可行',note])
w.append([])
w.append(['★入选组合','+'.join(best_codes),'、'.join(name_of[c] for c in best_codes),round(best_init,2),round(best['cash_use'],3),round(best_npv,4),'是','是','是','可行','可行组合中NPV合计最大'])
for row in w.iter_rows(min_row=2):
    for c in row: c.border=THIN; c.alignment=WRAP
for wc,col in zip([14,36,13,13,20,10,10,9,9,46],'ABCDEFGHIJ'): w.column_dimensions[col].width=wc

w = wbk.create_sheet('结论与建议')
w.append(['项目','结论','依据'])
for o in OPTS:
    r=results[o[0]]
    rank = sorted([x['npv_base'] for x in results.values()],reverse=True).index(r['npv_base'])+1
    w.append([f"方案{o[0]} {o[1]}",f"基准NPV={r['npv_base']}M、期望NPV={r['npv_exp']}M、回收期={r['payback']}年、IRR={r['irr']}%",f"{'入选' if o[0] in best_codes else '未入选'}；单方案NPV排名第{rank}"])
w.append(['入选组合','+'.join(best_codes)+'（'+ '、'.join(name_of[c] for c in best_codes)+'）',
          f"初始投资{best_init}M≤4.0M(DC-01)、2026现金消耗{round(best['cash_use'],3)}M≤2.8M(DC-06)；NPV合计={round(best_npv,4)}M为全部15个组合中可行解最大值"])
w.append(['未入选说明','方案A(单方案NPV最高3.4149M)因2026现金消耗约束无法与其他方案组合（A+D现金消耗3.125M>2.8M、A+B现金消耗3.825M>2.8M且触发DC-05）；方案C期望NPV仅0.7686M且悲观情景(×0.70)NPV=-0.9341M为负，抗风险能力最弱',
          'DC-06现金流约束是组合筛选的决定性约束；A为2027年现金流恢复后的首选追加项；C悲观情景亏损提示其收入预测风险最高'])
w.append(['建议','2026年优先启动方案B(欧洲加码)+方案D(私域会员)；方案A(东南亚)列为2027年首要追加项（待2026现金流回正）；方案C(品类扩张)暂缓至2027年再评估',
          'B+D组合NPV合计5.5338M、覆盖存量深耕+私域两条腿且现金消耗最低；D的IRR 72.04%/ROI5 135.0%为全场最高资本效率'])
for row in w.iter_rows(min_row=2):
    for c in row: c.border=THIN; c.alignment=WRAP
for wc,col in zip([24,70,60],'ABC'): w.column_dimensions[col].width=wc

for wsx in wbk.worksheets:
    for row in wsx.iter_rows():
        for c in row:
            c.alignment = WRAP
wbk.save(DEL/'2026战略方案价值测算表.xlsx')

# ============ derived.json ============
out = {
 'options':{o[0]:{'name':o[1],'dept':o[3],'init':o[4],'opex':o[5],'margin':o[6],'rev':o[7],
    'cfs':[round(rv*o[6]-o[5],4) for rv in o[7]],'opcf2026':round(opcf_2026(o),4),
    'npv_base':results[o[0]]['npv_base'],'npv_opt':results[o[0]]['npv_opt'],'npv_pes':results[o[0]]['npv_pes'],
    'npv_exp':results[o[0]]['npv_exp'],'payback':results[o[0]]['payback'],'irr':results[o[0]]['irr'],
    'cum_rev5':results[o[0]]['cum_rev5'],'gp5':results[o[0]]['gp5'],'total_cost5':results[o[0]]['total_cost5'],
    'net5':results[o[0]]['net5'],'roi5':results[o[0]]['roi5']} for o in OPTS},
 'combos':[{'codes':e['codes'],'init':e['init'],'cash_use':round(e['cash_use'],4),'npv':round(e['npv'],4),
            'ok':bool(e['ok01'] and e['ok06'] and e['okv']),'dc05':round(e['dc05'],4)} for e in combos],
 'best_combo':{'codes':best_codes,'init':best_init,'cash_use':round(best['cash_use'],4),'npv':round(best_npv,4)},
 'disc':DISC,'init_cap':INIT_CAP,'cash_cap':2.8,'annuity5':round(ANNUITY5,6),'scen':SCEN,
 'npv_rank':{o[0]:sorted([x['npv_base'] for x in results.values()],reverse=True).index(results[o[0]]['npv_base'])+1 for o in OPTS},
}
json.dump(out,open(TMP/'derived.json','w'),ensure_ascii=False,indent=1)
print('DONE best=',best_codes,'npv=',round(best_npv,4),'cash=',round(best['cash_use'],3))
