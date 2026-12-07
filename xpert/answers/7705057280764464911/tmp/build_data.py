#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057280764464911 · 即时配送调度监控工作流/预测区域即时订单量
场景：棉朵BloomBaby Mercado Libre MX「envío el mismo día」当日达 + 西语独立站急送
     墨西哥城5区，黑五周（2025-11-24~11-30）订单量预测与运力缺口分析
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, math, os, sys, random, datetime
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from xlsxutil import style_sheet
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

rng = random.Random(20251124)

# ============ 1. 区域参数（墨西哥城5区） ============
# wd: 周一~周日 基准订单量
ZONES = {
 'CUAU': dict(name='库阿乌特莫克区', en='Cuauhtémoc', fc='墨西哥城海外仓( Roma Norte )', families=96,
              wd=[85,88,86,90,104,135,124], mix=(0.68,0.20,0.12), peak_share=0.40, piece_ratio=1.95),
 'BJ':   dict(name='贝尼托华雷斯区', en='Benito Juárez', fc='墨西哥城海外仓( Nápoles )', families=88,
              wd=[78,80,78,82,95,124,114], mix=(0.66,0.22,0.12), peak_share=0.42, piece_ratio=1.90),
 'MH':   dict(name='米格尔伊达尔戈区', en='Miguel Hidalgo', fc='墨西哥城海外仓( Polanco )', families=74,
              wd=[68,70,68,72,84,110,100], mix=(0.70,0.18,0.12), peak_share=0.38, piece_ratio=1.85),
 'AO':   dict(name='阿尔瓦罗奥夫雷贡区', en='Álvaro Obregón', fc='墨西哥城海外仓( Santa Fe )', families=58,
              wd=[58,60,58,62,72,94,86], mix=(0.64,0.24,0.12), peak_share=0.41, piece_ratio=1.88),
 'IZT':  dict(name='伊斯塔帕拉帕区', en='Iztapalapa', fc='墨西哥城海外仓( Iztapalapa )', families=132,
              wd=[95,98,95,100,116,152,138], mix=(0.72,0.16,0.12), peak_share=0.45, piece_ratio=2.10),
}
ZCODE={'CUAU':'库阿乌特莫克区(Cuauhtémoc)','BJ':'贝尼托华雷斯区(Benito Juárez)','MH':'米格尔伊达尔戈区(Miguel Hidalgo)',
       'AO':'阿尔瓦罗奥夫雷贡区(Álvaro Obregón)','IZT':'伊斯塔帕拉帕区(Iztapalapa)'}
CHANNELS=['Mercado Libre当日达','西语独立站急送','TikTok Shop MX同城']
# 在编骑手与机动池（附件02给定）
RIDER_ONBOOK={'CUAU':6,'BJ':5,'MH':5,'AO':4,'IZT':7}
RIDER_POOL=15
RIDER_DAY_CAP=34   # 全日人效 单/骑手·日
RIDER_PEAK_CAP=10  # 晚高峰人效 单/骑手·3h
PEAK_HOURS='18:00-21:00'

# ============ 2. 历史窗口 2025-10-13 ~ 2025-11-23（6周，周一~周日） ============
HIST_START=datetime.date(2025,10,13); HIST_END=datetime.date(2025,11,23)
ANOM={
 ('2025-10-22','IZT'):('系统故障','派单系统故障约3小时，午后订单量腰斩',0.55),
 ('2025-11-05','CUAU'):('恶劣天气','热带低压暴雨橙色预警，下午部分路段停运',0.45),
 ('2025-11-15','BJ'):('运力中断','骑手供给不足+道路管制，晚高峰运力缺口约35%',0.65),
 ('2025-11-21','MH'):('系统维护','ML卖家后台与我方WMS接口维护4小时',0.70),
}
hist=[]
d=HIST_START
while d<=HIST_END:
    widx=d.weekday()
    for z,zp in ZONES.items():
        base=zp['wd'][widx]
        noise=1+rng.uniform(-0.06,0.06)
        orders=max(1,round(base*noise))
        flag=''; note=''
        if (d.isoformat(),z) in ANOM:
            flag,note,f=ANOM[(d.isoformat(),z)]
            orders=max(1,round(orders*f))
        m=zp['mix']; s=round(orders*m[0]); a=round(orders*m[1]); t=orders-s-a
        pieces=max(orders,round(orders*zp['piece_ratio']*(1+rng.uniform(-0.04,0.04)),1))
        hist.append(dict(date=d.isoformat(),zone=z,wd=widx,ml=s,indie=a,tt=t,
                         orders=orders,pieces=pieces,flag=flag,note=note))
    d+=datetime.timedelta(days=1)
assert len(hist)==210

# ============ 3. 预测窗口 2025-11-24 ~ 2025-11-30 ============
FC_START=datetime.date(2025,11,24); FC_END=datetime.date(2025,11,30)
ACT={
 '2025-11-24':(1.00,'常规日'),
 '2025-11-25':(1.00,'常规日'),
 '2025-11-26':(1.00,'常规日'),
 '2025-11-27':(1.35,'黑五预热'),
 '2025-11-28':(2.20,'黑五当日·达人直播大场'),
 '2025-11-29':(1.70,'黑五次日'),
 '2025-11-30':(1.45,'大促尾声'),
}
WX={
 ('2025-11-24','CUAU'):'晴',('2025-11-24','BJ'):'多云',('2025-11-24','MH'):'晴',('2025-11-24','AO'):'晴',('2025-11-24','IZT'):'多云',
 ('2025-11-25','CUAU'):'晴',('2025-11-25','BJ'):'晴',('2025-11-25','MH'):'晴',('2025-11-25','AO'):'晴',('2025-11-25','IZT'):'小雨',
 ('2025-11-26','CUAU'):'多云',('2025-11-26','BJ'):'晴',('2025-11-26','MH'):'多云',('2025-11-26','AO'):'晴',('2025-11-26','IZT'):'晴',
 ('2025-11-27','CUAU'):'晴',('2025-11-27','BJ'):'晴',('2025-11-27','MH'):'晴',('2025-11-27','AO'):'多云',('2025-11-27','IZT'):'晴',
 ('2025-11-28','CUAU'):'晴',('2025-11-28','BJ'):'多云',('2025-11-28','MH'):'晴',('2025-11-28','AO'):'晴',('2025-11-28','IZT'):'多云',
 ('2025-11-29','CUAU'):'小雨',('2025-11-29','BJ'):'晴',('2025-11-29','MH'):'晴',('2025-11-29','AO'):'小雨',('2025-11-29','IZT'):'晴',
 ('2025-11-30','CUAU'):'晴',('2025-11-30','BJ'):'晴',('2025-11-30','MH'):'多云',('2025-11-30','AO'):'晴',('2025-11-30','IZT'):'小雨',
}
WXCOEF={'晴':1.00,'多云':1.03,'小雨':1.08,'大雨':1.15,'雪':1.20,'大风':1.10}

# ============ 4. 基线与预测计算（6周基线，样本下限4） ============
def baseline(zone,fdate):
    wd=fdate.weekday()
    obs=[]
    d=HIST_START
    while d<=HIST_END:
        if d.weekday()==wd:
            rec=[h for h in hist if h['date']==d.isoformat() and h['zone']==zone][0]
            obs.append((d.isoformat(),rec['orders'],rec['flag']!=''))
        d+=datetime.timedelta(days=1)
    valid=[o for o in obs if not o[2]]
    used=valid if len(valid)>=4 else obs
    degraded=len(valid)<4
    vals=[o[1] for o in used]
    n=len(vals); mean=sum(vals)/n
    sigma=math.sqrt(sum((v-mean)**2 for v in vals)/(n-1)) if n>1 else 0.0
    return obs,mean,sigma,degraded,len(valid)

piece_ratio_hist={}
for z in ZONES:
    num=den=0
    for h in hist:
        if h['zone']==z and h['flag']=='':
            num+=h['pieces']; den+=h['orders']
    piece_ratio_hist[z]=num/den

fc=[]
d=FC_START
while d<=FC_END:
    iso=d.isoformat()
    act,actname=ACT[iso]
    for z,zp in ZONES.items():
        obs,mean,sigma,degraded,nvalid=baseline(z,d)
        wx=WX[(iso,z)]; wxc=WXCOEF[wx]; coef=act*wxc
        pred=round(mean*coef)
        lo=max(0,round((mean-sigma)*coef)); hi=round((mean+sigma)*coef)
        pieces=round(pred*piece_ratio_hist[z],1)
        riders_need=math.ceil(pred/RIDER_DAY_CAP*1.10)
        riders_peak=math.ceil(pred*zp['peak_share']/RIDER_PEAK_CAP)
        gap_day=riders_need-RIDER_ONBOOK[z]
        m=zp['mix']; s=round(pred*m[0]); a=round(pred*m[1]); t=pred-s-a
        fc.append(dict(date=iso,zone=z,wdname=None,act=act,actname=actname,wx=wx,wxc=wxc,
                       coef=coef,obs=obs,base=round(mean,2),sigma=round(sigma,2),
                       degraded=degraded,nvalid=nvalid,pred=pred,lo=lo,hi=hi,
                       pr=round(piece_ratio_hist[z],3),pieces=pieces,
                       riders_need=riders_need,riders_peak=riders_peak,
                       onbook=RIDER_ONBOOK[z],gap_day=gap_day,
                       ch=dict(ml=s,indie=a,tt=t)))
    d+=datetime.timedelta(days=1)
CNWD=['周一','周二','周三','周四','周五','周六','周日']
for f in fc:
    f['wdname']=CNWD[datetime.date.fromisoformat(f['date']).weekday()]
assert len(fc)==35

tot_orders=sum(f['pred'] for f in fc); tot_pieces=round(sum(f['pieces'] for f in fc),1)
bf28=[f for f in fc if f['date']=='2025-11-28']
bf28_orders=sum(f['pred'] for f in bf28)
tot_gap_day=sum(f['gap_day'] for f in fc)
max_gap=max(fc,key=lambda x:x['gap_day'])

json.dump(dict(hist=hist,fc=fc,piece_ratio_hist=piece_ratio_hist,
               summary=dict(total_orders=tot_orders,total_pieces=tot_pieces,
                            bf28_orders=bf28_orders,tot_gap_day=tot_gap_day,
                            max_gap=(max_gap['date'],max_gap['zone'],max_gap['gap_day']),
                            fc_dates=[FC_START.isoformat(),FC_END.isoformat()])),
          open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1,default=str)
print('hist',len(hist),'fc',len(fc),'total',tot_orders,'pieces',tot_pieces,'bf28',bf28_orders,'gap_sum',tot_gap_day,'max_gap',max_gap['date'],max_gap['zone'],max_gap['gap_day'])
for f in fc:
    if f['date'] in ('2025-11-27','2025-11-28','2025-11-29','2025-11-30'):
        print(f['date'],f['zone'],'base',f['base'],'coef',f['coef'],'pred',f['pred'],'need',f['riders_need'],'peak',f['riders_peak'],'onbook',f['onbook'],'gap',f['gap_day'])

# ============ 5. 写附件 ============
CNWD=['周一','周二','周三','周四','周五','周六','周日']
def cn_weekday(iso): return CNWD[datetime.date.fromisoformat(iso).weekday()]

# ---------- 附件01 历史即时订单流水 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='历史订单流水'
hdr=['日期','星期','区域','区域名称(西语)','Mercado Libre当日达订单','西语独立站急送订单','TikTok Shop MX同城订单','订单总数','商品件数','数据标记','异常说明']
data=[]
for h in hist:
    data.append([h['date'],cn_weekday(h['date']),h['zone'],ZCODE[h['zone']],h['ml'],h['indie'],h['tt'],h['orders'],h['pieces'],h['flag'] or '正常',h['note']])
style_sheet(ws,hdr,data,[11,9,8,26,16,15,16,10,10,10,40],
 '棉朵BloomBaby · 附件01 墨西哥城当日达历史即时订单流水（2025-10-13~11-23，共%d条区域日记录）'%len(hist),
 notes=['口径说明：①订单总数=Mercado Libre当日达+西语独立站急送+TikTok Shop MX同城三渠道之和；②当日达口径=下单后12小时内送达签收（ML envío el mismo día同口径）；③「数据标记」=正常/系统故障/系统维护/恶劣天气/运力中断，标注日数据仍为真实发生量但不代表正常需求水平；④墨西哥城当日达网络2025-09-15上线，历史窗口为上线后完整6周。'])
wb.save(os.path.join(ATT,'附件01_历史即时订单流水.xlsx'))

# ---------- 附件02 区域与运力参数 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='区域与运力'
hdr=['区域编码','区域名称(西语)','覆盖范围','履约节点','常驻母婴家庭(千户)','ML当日达占比','独立站急送占比','TikTok MX占比','晚高峰占比(18-21时)','在编自有骑手(人)','历史件单比参考','服务承诺']
data=[]
for z,zp in ZONES.items():
    data.append([z,ZCODE[z],{'CUAU':'Cuauhtémoc/Miguel Hidalgo接壤核心区','BJ':'Benito Juárez/Nápoles/Del Valle','MH':'Miguel Hidalgo/Polanco/Lomas','AO':'Álvaro Obregón/Santa Fe/Contadero','IZT':'Iztapalapa全区（人口最稠密）'}[z],
                 zp['fc'],zp['families'],zp['mix'][0],zp['mix'][1],zp['mix'][2],zp['peak_share'],RIDER_ONBOOK[z],piece_ratio_hist[z],'当日达12小时内'])
style_sheet(ws,hdr,data,[10,26,30,24,16,13,13,11,15,14,13,14],
 '棉朵BloomBaby · 附件02 墨西哥城当日达区域与运力参数（2025-11-24）',
 notes=['口径说明：①渠道占比为2025-10~11月该区域当日达订单渠道结构占比，用于预测渠道拆分；②晚高峰占比=该区域历史订单18:00-21:00时段占比加权平均；③在编自有骑手为全职自有骑手数，不含第三方机动池；④第三方机动池共15人（跨区机动，按日调度），供给高峰缺口。'])
ws2=wb.create_sheet('运力池参数')
rows=[['参数','取值','说明'],
      ['全日骑手人效','34单/骑手·日','2025-10~11实测加权平均（墨西哥城路况）'],
      ['晚高峰人效','10单/骑手·3h','18:00-21:00时段实测'],
      ['在编自有骑手合计','27人','CUAU6/BJ5/MH5/AO4/IZT7'],
      ['第三方机动池','15人','跨区机动，黑五周已预留'],
      ['运力缓冲系数','1.10','预测需求骑手数=ceil(预测订单÷34×1.10)'],
      ['服务承诺','当日达12小时内','下单至签收口径，覆盖08:00-22:00']]
style_sheet(ws2,['参数','取值','说明'],rows[1:],[22,22,56],'棉朵BloomBaby · 墨西哥城急送运力参数',notes=None)
wb.save(os.path.join(ATT,'附件02_区域与运力参数.xlsx'))

# ---------- 附件03 活动与天气日历 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='活动日历'
hdr=['日期','星期','活动/促销','活动系数','备注']
data=[]
for iso in sorted(ACT):
    data.append([iso,cn_weekday(iso),ACT[iso][1],ACT[iso][0],'黑五周大促周期2025-11-24~12-01；11-28含美妆母婴达人直播大场'])
style_sheet(ws,hdr,data,[11,9,24,10,46],
 '棉朵BloomBaby · 附件03 Sheet1 预测窗口活动日历（2025-11-24~11-30）',
 notes=['口径说明：活动系数为相对常规日的需求乘数，由墨西哥站运营与履约计划联合给定；常规日=1.00；系数作用于基线订单量，与天气系数独立相乘。'])
ws2=wb.create_sheet('逐日逐区天气')
hdr2=['日期','星期','区域','天气状况','天气系数','数据来源']
data2=[]
for iso in sorted(ACT):
    for z in ZONES:
        data2.append([iso,cn_weekday(iso),z,WX[(iso,z)],WXCOEF[WX[(iso,z)]],'SMN墨西哥城气象预报(11-22发布)',''])
style_sheet(ws2,hdr2,data2,[11,9,8,10,10,30],
 '棉朵BloomBaby · 附件03 Sheet2 预测窗口逐日逐区天气与系数',
 notes=['口径说明：天气系数与北美当日达网络同一套校准口径：晴1.00/多云1.03/小雨1.08/大雨1.15；墨西哥城11月为旱季尾声，小雨日纸尿裤湿巾耗材需求上升已计入系数。'])
wb.save(os.path.join(ATT,'附件03_活动与天气日历.xlsx'))

# ---------- 附件04 预测与运力规则 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='预测与运力规则'
hdr=['规则编号','规则名称','规则内容','适用范围']
rules=[
 ('MX-01','基线口径','预测基准=同一星期几在历史窗口（2025-10-13~11-23，近6周）内的区域日均订单量；计算前剔除该区域「数据标记」≠正常的记录，剩余≥4条时取剩余记录均值，<4条时取全部6条记录均值并标注"样本降级"','区域×预测日'),
 ('MX-02','系数合成','预测订单量=round(基线均值×活动系数×天气系数)；活动系数取附件03 Sheet1，天气系数取附件03 Sheet2；两系数独立相乘不叠加','区域×预测日'),
 ('MX-03','件数与件单比','预测件数=round(预测订单量×区域件单比,1)；区域件单比=该区域历史窗口内剔除异常日后「商品件数合计/订单数合计」，保留3位小数','区域×预测日'),
 ('MX-04','置信区间','σ=同星期几样本标准差（剔除异常日后，n-1口径；样本降级时按全部6条计算）；区间下限=max(0,round((基线均值−σ)×系数积))，上限=round((基线均值+σ)×系数积)','区域×预测日'),
 ('MX-05','运力需求测算','预测需求骑手=ceil(预测订单量÷34×1.10)（人效34单/骑手·日+10%缓冲，全日人·日口径）；晚高峰同时在岗需求=ceil(预测订单量×区域晚高峰占比÷10)（峰值时段人效10单/骑手·3h，并发人数口径，可由全日骑手与时段兼职共同构成，两口径不直接比较）','区域×预测日'),
 ('MX-06','运力缺口判定','区域日缺口=预测需求骑手−在编自有骑手（附件02）；缺口>0需从第三方机动池15人调配或启用临时骑手；缺口≤0为富余；全网日缺口合计与峰值日缺口分别统计；晚高峰并发缺口=各区域晚高峰在岗需求之和−在编骑手合计，仅作排班参考','区域×预测日'),
 ('MX-07','渠道拆分','预测渠道订单=按区域渠道占比（附件02）对预测订单量四舍五入取整，尾差计入占比最高的Mercado Libre当日达渠道，保证三渠道之和=预测订单量','区域×预测日'),
 ('MX-08','交付要求','输出《黑五周墨西哥城当日达订单量预测与运力缺口分析表》xlsx，含四表：①预测明细（7天×5区=35行）；②基线与系数底表；③历史订单底表（210行）；④运力缺口与调配建议+汇总指标；所有预测值须可由附件01~03独立复算','最终交付物'),
]
style_sheet(ws,hdr,[[a,b,c,d] for a,b,c,d in rules],[10,16,95,14],
 '棉朵BloomBaby · 附件04 预测与运力规则（MX-01~MX-08，本次预测唯一判定依据）',
 notes=['说明：以上规则为本次墨西哥城当日达订单量预测的唯一判定依据；未在规则中定义的口径不得自行假设；所有系数与参数以附件02/03为准。'])
wb.save(os.path.join(ATT,'附件04_预测与运力规则.xlsx'))

# ---------- 附件05 急送SKU与服务承诺 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='急送SKU清单'
hdr=['SKU编码','商品名称(西语)','类目','重量(kg)','当日达可履约','备注']
skus=[
 ('NB-DB01','Pañales NB día 40pzs','消耗品',0.9,'是','墨西哥站第一大单量品类'),
 ('NB-DB02','Pañales NB noche 44pzs','消耗品',1.0,'是',''),
 ('NB-Pull','Pañales裤 NB 32pzs','消耗品',1.0,'是',''),
 ('FW-80','Toallitas húmedas 80pzs','消耗品',0.35,'是',''),
 ('BF-150','Biberón anticólicos 150ml','喂养',0.25,'是',''),
 ('BF-250','Biberón anticólicos 250ml','喂养',0.3,'是',''),
 ('SC-250','Vaso antiderrame 250ml','喂养',0.3,'是',''),
 ('MP-60','Cobertor impermeable 60×80','家居',0.5,'是',''),
 ('BS-300','Shampoo+gel 2en1 bebé','洗护',0.4,'是',''),
 ('CM-50','Crema antipañalitis 50ml','洗护',0.15,'是',''),
 ('TK-100','Bloques didácticos 100pzs','玩具',0.8,'是',''),
 ('SW-60','Pelota sensorial 60cm','玩具',0.6,'是',''),
 ('TP-02','Termómetro infrarrojo bebé','健康',0.3,'是',''),
 ('PT-03','Kettle termo 1.5L','喂养',1.1,'是',''),
 ('HT-01','Portabebé ergonómico','出行',0.9,'是',''),
 ('SW-01','Saco de dormir antiescapes','家居',0.5,'是',''),
 ('FM-02','Robot de cocina para bebés','喂养',1.4,'否','含电机，走ML标准配送不走当日达'),
 ('BB-1000','Carriola ligera','出行',9.8,'否','大件走专线物流'),
]
data=[[a,b,c,d,e,f] for a,b,c,d,e,f in skus]
style_sheet(ws,hdr,data,[10,30,9,10,12,44],
 '棉朵BloomBaby · 附件05 墨西哥站当日达SKU与服务承诺（2025-11-24）',
 notes=['口径说明：①当日达可履约=单件≤5kg且无液体/电池管制；②服务承诺=下单后12小时内送达（ML envío el mismo día同口径），覆盖08:00-22:00；③履约节点=墨西哥城海外仓拣货+第三方即时配送聚合调度；④当日达SKU共16个，以纸尿裤/湿巾/喂养耗材为主，客单价带MXN$250-$750。'])
wb.save(os.path.join(ATT,'附件05_急送SKU与服务承诺.xlsx'))

# ---------- 交付物 ----------
wb=openpyxl.Workbook()
ws=wb.active; ws.title='预测明细'
hdr=['日期','星期','区域','区域名称','基线均值(单)','σ','活动系数','天气','天气系数','预测订单量(单)','置信下限','置信上限','预测件数','件单比','预测需求骑手','在编骑手','日缺口','晚高峰在岗需求','ML当日达预测','独立站急送预测','TikTok MX预测','样本判定']
data=[]
for f in fc:
    data.append([f['date'],f['wdname'],f['zone'],ZCODE[f['zone']],f['base'],f['sigma'],f['act'],f['wx'],f['wxc'],
                 f['pred'],f['lo'],f['hi'],f['pieces'],f['pr'],f['riders_need'],f['onbook'],f['gap_day'],
                 f['riders_peak'],f['ch']['ml'],f['ch']['indie'],f['ch']['tt'],
                 '样本降级' if f['degraded'] else '正常'])
style_sheet(ws,hdr,data,[11,9,8,26,12,8,10,8,9,12,10,10,11,9,12,9,9,13,16,13,12,10],
 '棉朵BloomBaby · 黑五周墨西哥城当日达订单量预测与运力缺口分析表 · Sheet1 预测明细（基准2025-11-24）',
 notes=['口径：预测订单=round(基线×活动系数×天气系数)（MX-02）；基线=同星期几近6周剔除异常日均值（MX-01）；区间=基线±1σ×系数积（MX-04）；件数=预测×件单比（MX-03）；需求骑手=ceil(预测÷34×1.10)、日缺口=需求骑手−在编（MX-05/06）；晚高峰在岗=ceil(预测×晚高峰占比÷10)；渠道拆分=MX-07尾差入ML当日达。'])

ws2=wb.create_sheet('基线与系数底表')
hdr2=['日期','区域','同星期几历史记录(日期:订单数)','有效样本数','基线均值','σ','样本降级','活动系数','天气','天气系数','系数积']
data2=[]
for f in fc:
    obs_str='；'.join(f"{o[0][5:]}:{o[1]}{'*' if o[2] else ''}" for o in f['obs'])
    data2.append([f['date'],f['zone'],obs_str,f['nvalid'],f['base'],f['sigma'],
                  '是' if f['degraded'] else '否',f['act'],f['wx'],f['wxc'],f['coef']])
style_sheet(ws2,hdr2,data2,[11,8,72,10,10,8,10,10,8,9,9],
 '棉朵BloomBaby · 基线与系数底表',
 notes=['说明：历史记录中带*号为数据标记≠正常的异常日记录，按MX-01剔除出基线；系数积=活动系数×天气系数。'])

ws3=wb.create_sheet('历史订单底表')
hdr3=['日期','星期','区域','ML当日达订单','独立站急送订单','TikTok MX订单','订单总数','商品件数','数据标记','异常说明']
data3=[]
for h in hist:
    data3.append([h['date'],cn_weekday(h['date']),h['zone'],h['ml'],h['indie'],h['tt'],h['orders'],h['pieces'],h['flag'] or '正常',h['note']])
style_sheet(ws3,hdr3,data3,[11,9,8,13,13,11,10,10,10,40],
 '棉朵BloomBaby · 历史订单底表（2025-10-13~11-23，210行，与附件01一致）',
 notes=['说明：本表为MX-01基线计算的全部输入；数据标记≠正常的行已按规则剔除。'])

ws4=wb.create_sheet('运力缺口与汇总')
# 分区域汇总
rows4=[]
for z in ZONES:
    fz=[f for f in fc if f['zone']==z]
    rows4.append([f'{ZCODE[z]} 7日预测订单合计',sum(f['pred'] for f in fz),'7天预测订单量之和'])
    rows4.append([f'{ZCODE[z]} 7日预测件数合计',round(sum(f['pieces'] for f in fz),1),'7天预测件数之和'])
    rows4.append([f'{ZCODE[z]} 7日需求骑手合计',sum(f['riders_need'] for f in fz),'逐日ceil值之和（非同时在岗）'])
    rows4.append([f'{ZCODE[z]} 在编骑手',RIDER_ONBOOK[z],'附件02'])
    rows4.append([f'{ZCODE[z]} 7日缺口合计',sum(f['gap_day'] for f in fz),'需求骑手−在编，正=缺口负=富余'])
    rows4.append([f'{ZCODE[z]} 晚高峰在岗峰值',max(f['riders_peak'] for f in fz),'7天内晚高峰同时在岗最大需求'])
rows4+= [['合计预测订单量',tot_orders,'35个区域日预测值之和'],
         ['合计预测件数',tot_pieces,'35个区域日预测件数之和'],
         ['黑五当日(11-28)预测订单合计',bf28_orders,'黑五+直播大场日5区合计'],
         ['7天需求骑手合计',sum(f['riders_need'] for f in fc),'逐日需求骑手之和'],
         ['在编骑手合计',sum(RIDER_ONBOOK.values()),'附件02'],
         ['7天缺口合计',tot_gap_day,'需求骑手−在编合计'],
         ['样本降级区域日数',sum(1 for f in fc if f['degraded']),'MX-01剩余样本<4条的组合数'],
         ['历史异常日记录数',sum(1 for h in hist if h['flag']),'附件01数据标记≠正常行数']]
style_sheet(ws4,['指标','数值','口径说明'],rows4,[36,14,44],'棉朵BloomBaby · 黑五周预测与运力缺口汇总指标',notes=None)
wb.save(os.path.join(DEL,'黑五周墨西哥城当日达订单量预测与运力缺口分析表.xlsx'))
print('DELIVERABLE SAVED')
