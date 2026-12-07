# -*- coding: utf-8 -*-
import openpyxl, json
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from collections import Counter, OrderedDict

d=json.load(open('tmp_calc.json'))
# 修正M-1018基准组: '辅食/喂养'按喂养组（GRP映射'喂养/辅食喂养→喂养'，辅食喂养属喂养族；'奶粉/辅食→高客单储备'不含喂养）
for o in d:
    if o['id']=='M-1018': o['g']='喂养'

BENCH={'耗材复购':dict(cvr=4.2,aov=24,rep=36.0,ctr='2.8%'),'高客单储备':dict(cvr=3.0,aov=88,rep=16.0,ctr='2.2%'),
       '喂养':dict(cvr=3.6,aov=32,rep=26.0,ctr='2.5%'),'家居寝具':dict(cvr=3.4,aov=52,rep=18.0,ctr='2.6%'),
       '玩具早教':dict(cvr=3.2,aov=30,rep=14.0,ctr='2.4%'),'孕产服饰':dict(cvr=3.0,aov=48,rep=15.0,ctr='2.5%'),
       '健康监测':dict(cvr=3.8,aov=36,rep=12.0,ctr='2.7%'),'综合':dict(cvr=3.3,aov=42,rep=20.0,ctr='2.5%')}

def agg(ms):
    gmv=sum(x['gmv'] for x in ms); od=sum(x['ord'] for x in ms); ex=sum(x['exp'] for x in ms); ck=sum(x['clk'] for x in ms)
    nw=sum(x['new'] for x in ms); rp=sum(x['rep'] for x in ms); rt=sum(x['ret'] for x in ms); ot=sum(x['ont'] for x in ms)
    asp=sum(x['adsp'] for x in ms); ag=sum(x['adgmv'] for x in ms)
    return dict(n=len(ms),gmv=gmv,od=od,ex=ex,ck=ck,nw=nw,rp=rp,rt=rt,ot=ot,asp=asp,ag=ag,
        aov=gmv/od,ctr=ck/ex*100,cvr=od/ck*100,newp=nw/od*100,rep=rp/od*100,ret=rt/od*100,ont=ot/od*100,
        roas=ag/asp if asp>0 else None,adrate=asp/gmv*100,adsh=ag/gmv*100)

out=openpyxl.Workbook()
hdr=PatternFill('solid',fgColor='D9E1F2'); thin=Border(*[Side(style='thin')]*4)
hfill={'达标':PatternFill('solid',fgColor='C6EFCE'),'关注':PatternFill('solid',fgColor='FFF2CC'),'预警':PatternFill('solid',fgColor='F8CBAD')}
def ttl(ws,t): ws['A1']=t; ws['A1'].font=Font(bold=True,size=12)
def sh(row):
    for c in row: c.font=Font(bold=True); c.fill=hdr; c.border=thin

# Sheet1 商家指标总表
ws=out.active; ws.title='商家指标总表'
ttl(ws,'商家经营指标计算总表（2025-10-02~10-31近30天 · 28家 · 按近30天GMV降序S-06）')
ws.append([]); ws.append(['商家ID','商家名称','主营类目','层级','基准组','AOV(USD)','日均GMV(USD)','CTR(%)','CVR(%)','新客占比(%)','复购率(%)','退货率(%)','履约准时率(%)','广告ROAS','广告费率(%)','广告归因占比(%)','健康标记','校验异常'])
sh(ws[3])
for o in sorted(d,key=lambda x:-x['gmv']):
    m=o; roas=m['roas']
    rep_p=m['rep']/m['ord']*100; ret_p=m['ret']/m['ord']*100; ont_p=m['ont']/m['ord']*100
    ws.append([m['id'],m['name'],m['cat'],m['t'],m['g'],
        round(m['aov'],1),round(m['dgmv']),round(m['ctr'],2),round(m['cvr'],2),round(m['newp'],1),
        round(rep_p,1),round(ret_p,1),round(ont_p,1),
        round(roas,2) if roas is not None else '—',round(m['adrate'],1),round(m['adsh'],1),
        m['hm'],('V-02子集异常' if m['v02'] else '')+('V-01口径异常' if m['v01'] else '') or '—'])
    row=ws.max_row
    for c in ws[row]: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
    ws.cell(row,17).fill=hfill[m['hm']]
    if m['v02'] or m['v01']: ws.cell(row,18).fill=PatternFill('solid',fgColor='F8CBAD')
ws.append([]); ws.append(['分母口径','AOV/新客/复购/退货/履约准时率分母=成交订单数；CTR分母=曝光PV；CVR分母=点击PV；广告费率/归因占比分母=近30天GMV；ROAS分母=广告花费','','','','','','','','','','','','','','','','',''])
for col,wd in zip('ABCDEFGHIJKLMNOPQR',[10,16,14,7,10,10,12,9,9,11,10,9,12,9,10,13,9,14]): ws.column_dimensions[col].width=wd

# Sheet2 层级汇总
ws=out.create_sheet('层级汇总')
ttl(ws,'层级汇总（S-01：GMV/订单/曝光/点击求和，比率=汇总分子/汇总分母重算）')
ws.append([]); ws.append(['层级','商家数','GMV(USD)','成交订单','曝光PV','点击PV','日均GMV','AOV','CTR(%)','CVR(%)','新客占比(%)','复购率(%)','退货率(%)','履约准时率(%)','广告ROAS','广告费率(%)','广告归因占比(%)'])
sh(ws[3])
order=['头部','成长','新店','全店']
for t in order:
    ms=[x for x in d if x['t']==t] if t!='全店' else d
    a=agg(ms)
    ws.append([t,a['n'],round(a['gmv']),a['od'],a['ex'],a['ck'],round(a['gmv']/30),round(a['aov'],1),round(a['ctr'],2),round(a['cvr'],2),round(a['newp'],1),round(a['rep'],1),round(a['ret'],1),round(a['ont'],1),round(a['roas'],2) if a['roas'] else '—',round(a['adrate'],1),round(a['adsh'],1)])
for row in ws.iter_rows(min_row=4):
    for c in row: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
ws.append([]); ws.append(['V-04校验','层级GMV合计=头部1,641,000+成长859,000+新店336,900=全店2,836,900；订单=41,911+23,243+12,667=77,821——与成员商家之和一致，无重复计数'])
for col,wd in zip('ABCDEFGHIJKLMNOPQ',[8,8,12,10,13,11,11,9,9,9,11,10,9,12,9,10,13]): ws.column_dimensions[col].width=wd

# Sheet3 基准组汇总
ws=out.create_sheet('基准组汇总')
ttl(ws,'基准组汇总（S-02：按附件01 GRP映射聚合，比率=汇总分子/汇总分母重算）')
ws.append([]); ws.append(['基准组','商家数','覆盖类目','GMV(USD)','成交订单','曝光PV','点击PV','日均GMV','AOV','CTR(%)','CVR(%)','复购率(%)','退货率(%)','广告ROAS','广告费率(%)','基准CVR','基准AOV','基准复购率'])
sh(ws[3])
grpnames=['耗材复购','高客单储备','喂养','家居寝具','玩具早教','孕产服饰','健康监测','综合']
catcov={'耗材复购':'纸尿裤/湿巾/日用品/洗护/家居清洁','高客单储备':'奶粉/辅食','喂养':'奶瓶/辅食工具/吸管杯/水具','家居寝具':'床品/床垫/睡袋/护栏','玩具早教':'益智/感统/早教玩具','孕产服饰':'孕产/服饰/寝具','健康监测':'体温计/监测类','综合':'综合母婴多类目'}
for g in grpnames:
    ms=[x for x in d if x['g']==g]
    a=agg(ms); b=BENCH[g]
    ws.append([g,a['n'],catcov[g],round(a['gmv']),a['od'],a['ex'],a['ck'],round(a['gmv']/30),round(a['aov'],1),round(a['ctr'],2),round(a['cvr'],2),round(a['rep'],1),round(a['ret'],1),round(a['roas'],2) if a['roas'] else '—',round(a['adrate'],1),b['cvr'],b['aov'],b['rep']])
a=agg(d)
ws.append(['全店(校验)',28,'全部',round(a['gmv']),a['od'],a['ex'],a['ck'],round(a['gmv']/30),round(a['aov'],1),round(a['ctr'],2),round(a['cvr'],2),round(a['rep'],1),round(a['ret'],1),round(a['roas'],2) if a['roas'] else '—',round(a['adrate'],1),'—','—','—'])
for row in ws.iter_rows(min_row=4):
    for c in row: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
ws.append([]); ws.append(['V-04校验','8基准组GMV合计=全店2,836,900；各基准组=各层级交叉聚合，无重复计数'])
for col,wd in zip('ABCDEFGHIJKLMNOPQR',[10,8,30,12,10,13,11,11,9,9,9,10,9,9,10,9,10,10]): ws.column_dimensions[col].width=wd

# Sheet4 校验结果
ws=out.create_sheet('校验结果')
ttl(ws,'指标校验结果（V-01~05，异常标注不剔除）')
ws.append([]); ws.append(['校验项','判定条件','结果','异常明细'])
sh(ws[3])
for r in [
 ('V-01 指标合理性','CTR∈[0.5%,15%]、CVR∈[0.5%,30%]、AOV>0','全部28家通过，无口径异常','CTR区间1.30%~5.21%、CVR区间2.20%~4.40%、AOV区间16.0~95.0均在界内'),
 ('V-02 子集一致性','新客+复购订单数≤成交订单数（退货为成交后退回子集不互斥）','2家异常','M-1020康护康：新客745+复购356=1,101>订单1,080；M-1027绿绿园：新客497+复购238=735>订单700——新客/复购订单数合计超过成交订单数，数据口径异常已标注保留'),
 ('V-03 广告ROAS','花费>0时ROAS=归因GMV/花费；花费=0记为—','全部28家广告花费>0','无花费=0情形；ROAS区间2.44~4.50'),
 ('V-04 汇总校验','层级/基准组汇总=成员商家之和','通过','层级GMV 1,641,000+859,000+336,900=2,836,900=全店；基准组8组合计=全店；订单77,821一致'),
 ('V-05 百分比分母','所有比率标明分母','已执行','各表头/口径行均注明分母：CTR=曝光PV、CVR=点击PV、AOV/新客/复购/退货/准时=成交订单数、ROAS=广告花费、广告费率/归因占比=GMV'),
]: ws.append(list(r))
for row in ws.iter_rows(min_row=4):
    for c in row: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
for col,wd in zip('ABCD',[18,50,14,80]): ws.column_dimensions[col].width=wd

# Sheet5 健康标记对照
ws=out.create_sheet('健康标记对照')
ttl(ws,'健康标记对照（S-04：CVR/AOV/复购率对照基准组基准值；达标=三项均≥基准，关注=低于基准但≥基准×系数(CVR/复购0.8、AOV0.85)，预警=低于瓶颈线；取三指标最差档）')
ws.append([]); ws.append(['商家ID','商家名称','基准组','CVR(%)/基准','AOV(USD)/基准','复购率(%)/基准','CVR档','AOV档','复购档','健康标记'])
sh(ws[3])
for o in sorted(d,key=lambda x:-x['gmv']):
    b=BENCH[o['g']]
    ws.append([o['id'],o['name'],o['g'],f"{o['cvr']:.2f}/{b['cvr']}",f"{o['aov']:.1f}/{b['aov']}",f"{o['rep']/o['ord']*100:.1f}/{b['rep']}",o['hl'][0],o['hl'][1],o['hl'][2],o['hm']])
    row=ws.max_row
    for c in ws[row]: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
    ws.cell(row,10).fill=hfill[o['hm']]
ws.append([]); ws.append(['汇总','达标6家/关注11家/预警11家','','','','','','','',''])
for col,wd in zip('ABCDEFGHIJ',[10,16,10,14,14,16,8,8,8,10]): ws.column_dimensions[col].width=wd

# Sheet6 口径说明
ws=out.create_sheet('口径说明')
ttl(ws,'计算口径说明')
ws.append([]); ws.append(['项目','口径'])
sh(ws[3])
for k,v in [
 ('指标公式','F-01~12：AOV=GMV/订单(1位小数)；日均GMV=GMV/30(整数)；CTR=点击/曝光(2位)；CVR=订单/点击(2位)；新客/复购/退货/准时率=对应订单数/成交订单数(1位)；ROAS=归因GMV/花费(2位,花费=0记—)；广告费率=花费/GMV(1位)；归因占比=归因GMV/GMV(1位)；层级按LT-01~04'),
 ('分层规则','LT-01新店=入驻<90天(基准日2025-11-01，阈值2025-08-03)或GMV<20,000；LT-02头部=非新店且GMV≥200,000；LT-03成长=非新店且20,000≤GMV<200,000'),
 ('基准组映射','耗材复购6家/高客单储备2家/喂养3家/家居寝具4家/玩具早教4家/孕产服饰6家/健康监测1家/综合2家；M-1018旺旺辅食类目"辅食/喂养"按喂养组计（GRP映射"喂养/辅食喂养→喂养"，辅食喂养属喂养族；若按"辅食→高客单储备"则归高客单储备，属映射歧义已标注）'),
 ('健康标记','S-04：CVR达标≥基准/关注≥基准×0.8/预警<基准×0.8；AOV系数×0.85；复购率系数×0.8；三指标取最差档；仅作对照标记不作瓶颈判定'),
 ('汇总原则','S-01~03：层级/基准组/全店汇总的GMV、订单、曝光、点击求和，比率类=汇总分子/汇总分母重算不取成员均值；全店=各层级之和=各基准组之和'),
 ('校验','V-01~05：V-02发现M-1020/M-1027新客+复购>成交订单数子集异常（标注保留）；V-01/V-03/V-04/V-05全部通过'),
 ('数据来源','附件02原始计数台账28家×15字段，2025-10-02~10-31窗口合计；基准日2025-11-01'),
]: ws.append([k,v])
for row in ws.iter_rows(min_row=4):
    for c in row: c.border=thin; c.alignment=Alignment(wrap_text=True,vertical='top')
ws.column_dimensions['A'].width=16; ws.column_dimensions['B'].width=120

out.save('simulation/attempt_deliverable.xlsx')
print('saved',out.sheetnames)
