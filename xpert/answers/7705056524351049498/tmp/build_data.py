#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056524351049498 · 即时配送调度监控工作流/预测区域即时订单量
场景：棉朵BloomBaby 北美「2小时达」急送网络（纽约/洛杉矶/芝加哥/旧金山 4 都市圈）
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

rng = random.Random(20251101)

# ============ 1. 区域参数 ============
# weekday_orders: 周一~周日 7 个基准订单量（件/单口径见 piece_ratio）
ZONES = {
 'NYC': dict(name='纽约都会区', fc='Newark前置仓(JFK/新泽西)', families=386,
             wd=[88,90,89,93,108,142,128], mix=(0.56,0.27,0.17), peak_share=0.44, piece_ratio=2.15),
 'LA':  dict(name='洛杉矶都会区', fc='Fontana前置仓(IE/SGV)', families=342,
             wd=[74,76,75,78,92,122,110], mix=(0.52,0.30,0.18), peak_share=0.40, piece_ratio=2.05),
 'CHI': dict(name='芝加哥都会区', fc='Aurora前置仓(Cook County)', families=214,
             wd=[52,54,53,55,66,88,80], mix=(0.60,0.28,0.12), peak_share=0.46, piece_ratio=2.25),
 'SFO': dict(name='旧金山湾区', fc='San Leandro前置仓(Bay Area)', families=238,
             wd=[58,60,59,61,72,96,86], mix=(0.55,0.29,0.16), peak_share=0.42, piece_ratio=2.10),
}
ZCODE = {'NYC':'纽约都会区','LA':'洛杉矶都会区','CHI':'芝加哥都会区','SFO':'旧金山湾区'}
CHANNELS = ['Shopify独立站','Amazon当日达','TikTok同城急送']

# ============ 2. 历史窗口 2025-10-05 ~ 2025-11-01（4周，周日~周六） ============
HIST_START = datetime.date(2025,10,5); HIST_END = datetime.date(2025,11,1)
# 数据异常标记：(日期, 区域) -> (标记, 说明, 系数)
ANOM = {
 ('2025-10-14','LA'):  ('系统维护',  'Shopify独立站后台升级维护3小时，午间流量受损', 0.62),
 ('2025-10-18','NYC'): ('系统故障',  '派单系统故障2.5小时，午后订单量腰斩', 0.55),
 ('2025-10-25','CHI'): ('恶劣天气',  '冬季暴风雪橙色预警，下午起部分区域停运', 0.40),
 ('2025-10-31','SFO'): ('运力中断',  '强风预警+骑手供给不足，晚高峰运力缺口约30%', 0.70),
}
CNWD=['周一','周二','周三','周四','周五','周六','周日']
def cn_weekday(d): return CNWD[d.weekday()]

hist=[]
d=HIST_START
while d<=HIST_END:
    widx=d.weekday()  # python weekday(): Mon=0..Sun=6，与 ZONES.wd[周一~周日] 对齐
    for z, zp in ZONES.items():
        base = zp['wd'][widx]
        noise = 1 + rng.uniform(-0.06,0.06)
        orders = max(1, round(base*noise))
        flag=''; note=''
        if (d.isoformat(),z) in ANOM:
            flag, note, f = ANOM[(d.isoformat(),z)]
            orders = max(1, round(orders*f))
        # 渠道拆分
        m=zp['mix']; s=round(orders*m[0]); a=round(orders*m[1]); t=orders-s-a
        # 件数：订单×件单比×噪声
        pieces = max(orders, round(orders*zp['piece_ratio']*(1+rng.uniform(-0.04,0.04)),1))
        hist.append(dict(date=d.isoformat(), zone=z, wd=widx,
                         shopify=s, amazon=a, tiktok=t, orders=orders,
                         pieces=pieces, flag=flag, note=note))
    d+=datetime.timedelta(days=1)
assert len(hist)==112

# ============ 3. 预测窗口 2025-11-02 ~ 2025-11-08 ============
FC_START=datetime.date(2025,11,2); FC_END=datetime.date(2025,11,8)
# 活动系数（附件03 Sheet1）
ACT = {
 '2025-11-02':(1.00,'常规日'),
 '2025-11-03':(1.00,'常规日'),
 '2025-11-04':(1.00,'常规日'),
 '2025-11-05':(1.12,'双11预售预热'),
 '2025-11-06':(1.12,'双11预售预热'),
 '2025-11-07':(1.12,'双11预售预热'),
 '2025-11-08':(1.60,'双11开幕日'),
}
# 天气（附件03 Sheet2）：(日期,区域)->(天气,系数)
WX = {
 ('2025-11-02','NYC'):'多云',('2025-11-02','LA'):'晴',('2025-11-02','CHI'):'多云',('2025-11-02','SFO'):'晴',
 ('2025-11-03','NYC'):'晴',('2025-11-03','LA'):'晴',('2025-11-03','CHI'):'晴',('2025-11-03','SFO'):'多云',
 ('2025-11-04','NYC'):'晴',('2025-11-04','LA'):'小雨',('2025-11-04','CHI'):'晴',('2025-11-04','SFO'):'晴',
 ('2025-11-05','NYC'):'小雨',('2025-11-05','LA'):'晴',('2025-11-05','CHI'):'多云',('2025-11-05','SFO'):'小雨',
 ('2025-11-06','NYC'):'小雨',('2025-11-06','LA'):'多云',('2025-11-06','CHI'):'晴',('2025-11-06','SFO'):'多云',
 ('2025-11-07','NYC'):'多云',('2025-11-07','LA'):'晴',('2025-11-07','CHI'):'多云',('2025-11-07','SFO'):'晴',
 ('2025-11-08','NYC'):'小雨',('2025-11-08','LA'):'晴',('2025-11-08','CHI'):'晴',('2025-11-08','SFO'):'小雨',
}
WXCOEF={'晴':1.00,'多云':1.03,'小雨':1.08,'大雨':1.15,'雪':1.20,'大风':1.10}

# ============ 4. 基线与预测计算 ============
def baseline(zone, fdate):
    """同星期几近4周基线：剔除数据异常日；返回 (obs列表[(date,orders,excluded)], mean, sigma, degraded)"""
    wd=fdate.weekday()
    obs=[]
    d=HIST_START
    while d<=HIST_END:
        if d.weekday()==wd:
            rec=[h for h in hist if h['date']==d.isoformat() and h['zone']==zone][0]
            obs.append((d.isoformat(), rec['orders'], rec['flag']!=''))
        d+=datetime.timedelta(days=1)
    valid=[o for o in obs if not o[2]]
    used = valid if len(valid)>=3 else obs
    degraded = len(valid)<3
    vals=[o[1] for o in used]
    n=len(vals); mean=sum(vals)/n
    if n>1:
        var=sum((v-mean)**2 for v in vals)/(n-1); sigma=math.sqrt(var)
    else:
        sigma=0.0
    return obs, mean, sigma, degraded

# 件单比：剔除异常日后的 历史总件数/总订单数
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
        obs,mean,sigma,degraded=baseline(z,d)
        wx=WX[(iso,z)]; wxc=WXCOEF[wx]
        coef=act*wxc
        pred=round(mean*coef)
        lo=max(0,round((mean-sigma)*coef)); hi=round((mean+sigma)*coef)
        # PC-03：件单比参数本身保留3位小数，件数=round(预测×件单比(3位),1)——
        # repair_04 修复：原实现用全精度比值导致8行件数差0.1、合计5864.2≠按规则复算的5864.8
        pieces=round(pred*round(piece_ratio_hist[z],3),1)
        riders_day=math.ceil(pred/40*1.10)
        riders_peak=math.ceil(pred*zp['peak_share']/12)
        # PC-06：各渠道占比四舍五入取整，尾差计入占比最高的Shopify独立站渠道——
        # repair_04 修复：原实现用 Python round(银行家舍入)且尾差入TikTok
        def _rhu(x): return math.floor(x+0.5)
        m=zp['mix']; s=_rhu(pred*m[0]); a=_rhu(pred*m[1]); t=_rhu(pred*m[2])
        tail=pred-(s+a+t); s+=tail  # Shopify占比四区均最高，尾差入s
        fc.append(dict(date=iso, zone=z, wdname=cn_weekday(d), act=act, actname=actname,
                       wx=wx, wxc=wxc, coef=coef, obs=obs, base=round(mean,2), sigma=round(sigma,2),
                       degraded=degraded, pred=pred, lo=lo, hi=hi,
                       pr=round(piece_ratio_hist[z],3), pieces=pieces,
                       riders_day=riders_day, riders_peak=riders_peak,
                       ch=dict(shopify=s,amazon=a,tiktok=t)))
    d+=datetime.timedelta(days=1)
assert len(fc)==28

tot_orders=sum(f['pred'] for f in fc); tot_pieces=round(sum(f['pieces'] for f in fc),1)
tot_riders_day=sum(f['riders_day'] for f in fc); tot_riders_peak_max=max(f['riders_peak'] for f in fc)

json.dump(dict(hist=hist, fc=fc, zones={z:{k:v for k,v in zp.items() if k!='wd'} for z,zp in ZONES.items()},
               piece_ratio_hist=piece_ratio_hist,
               summary=dict(total_orders=tot_orders,total_pieces=tot_pieces,
                            riders_day_sum=tot_riders_day,riders_peak_max=tot_riders_peak_max,
                            fc_dates=[FC_START.isoformat(),FC_END.isoformat()])),
          open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1, default=str)

print('hist rows',len(hist),'fc rows',len(fc))
print('total forecast orders',tot_orders,'pieces',tot_pieces)
for f in fc[:8]:
    print(f['date'],f['zone'],f['base'],f['act'],f['wxc'],f['pred'],f['lo'],f['hi'],f['pieces'],f['riders_day'],f['riders_peak'],f['degraded'])
print('peak max',tot_riders_peak_max)

# ============ 5. 写附件 ============
# ---------- 附件01 历史即时订单流水 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='历史订单流水'
hdr=['日期','星期','区域','区域名称','Shopify独立站订单','Amazon当日达订单','TikTok同城急送订单','订单总数','商品件数','数据标记','异常说明']
data=[]
for h in hist:
    d=datetime.date.fromisoformat(h['date'])
    data.append([h['date'],cn_weekday(d),h['zone'],ZCODE[h['zone']],h['shopify'],h['amazon'],h['tiktok'],h['orders'],h['pieces'],h['flag'] or '正常',h['note']])
style_sheet(ws,hdr,data,[11,9,8,14,14,13,15,10,10,10,40],
 '棉朵BloomBaby · 附件01 北美当日达历史即时订单流水（2025-10-05~11-01，共%d条区域日记录）'%len(hist),
 notes=['口径说明：①订单总数=Shopify独立站+Amazon当日达+TikTok同城急送三渠道之和；②商品件数为该区域当日全部急送订单的件数合计；③「数据标记」=正常/系统故障/系统维护/恶劣天气/运力中断，由履约监控系统按异常事件登记自动标注，标注日数据仍为真实发生量但不代表正常需求水平；④急送网络2025-08-01上线，历史窗口为上线后完整4周。'])
wb.save(os.path.join(ATT,'附件01_历史即时订单流水.xlsx'))

# ---------- 附件02 区域与履约参数 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='区域参数'
hdr=['区域编码','区域名称','覆盖范围','前置仓','常驻母婴家庭(千户)','Shopify占比','Amazon当日达占比','TikTok同城占比','晚高峰占比(18-21时)','历史件单比参考','急送SKU数','服务承诺']
data=[]
for z,zp in ZONES.items():
    data.append([z,zp['name'],{'NYC':'NYC五区+Newark/Jersey City','LA':'LA县+Orange County核心区','CHI':'Cook County+DuPage北部','SFO':'SF Bay Area九县'}[z],
                 zp['fc'],zp['families'],zp['mix'][0],zp['mix'][1],zp['mix'][2],zp['peak_share'],piece_ratio_hist[z],16,'2小时达'])
style_sheet(ws,hdr,data,[10,14,30,20,16,11,14,13,16,13,10,10],
 '棉朵BloomBaby · 附件02 北美当日达区域与履约参数（2025-11-01）',
 notes=['口径说明：①渠道占比为2025-10全月该区域急送订单的渠道结构占比，用于预测结果的渠道拆分；②晚高峰占比=该区域历史订单中18:00-21:00时段订单量占全日比例的加权平均；③历史件单比参考=2025-10-05~11-01剔除异常日后件数/订单数，供交叉核对；④急送SKU=当日达可履约轻小件商品16个SKU（详见附件05）。'])
wb.save(os.path.join(ATT,'附件02_区域与履约参数.xlsx'))

# ---------- 附件03 活动与天气日历 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='活动日历'
hdr=['日期','星期','活动/促销','活动系数','备注']
data=[]
for iso in sorted(ACT):
    d=datetime.date.fromisoformat(iso)
    data.append([iso,cn_weekday(d),ACT[iso][1],ACT[iso][0],'双11大促周期2025-11-08~11-21'])
style_sheet(ws,hdr,data,[11,9,18,10,30],
 '棉朵BloomBaby · 附件03 Sheet1 预测窗口活动日历（2025-11-02~11-08）',
 notes=['口径说明：活动系数为相对常规日的需求乘数，由品牌营销中心与履约计划联合给定；常规日=1.00；系数作用于基线订单量，与天气系数独立相乘。'])
ws2=wb.create_sheet('逐日逐区天气')
hdr2=['日期','星期','区域','天气状况','天气系数','数据来源']
data2=[]
for iso in sorted(ACT):
    d=datetime.date.fromisoformat(iso)
    for z in ZONES:
        data2.append([iso,cn_weekday(d),z,WX[(iso,z)],WXCOEF[WX[(iso,z)]],'NOAA气象预报(11-01发布)',''])
style_sheet(ws2,hdr2,data2,[11,9,8,10,10,26],
 '棉朵BloomBaby · 附件03 Sheet2 预测窗口逐日逐区天气与系数',
 notes=['口径说明：天气系数为履约计划部按历史天气-订单量回归校准的需求乘数：晴1.00/多云1.03/小雨1.08/大雨1.15/雪1.20/大风1.10；小雨与大雨系数差异来自纸尿裤湿巾等耗材的雨天囤货效应，已在2025年Q3回归验证。'])
wb.save(os.path.join(ATT,'附件03_活动与天气日历.xlsx'))

# ---------- 附件04 预测与运力规则 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='预测与运力规则'
hdr=['规则编号','规则名称','规则内容','适用范围']
rules=[
 ('PC-01','基线口径','预测基准=同一星期几在历史窗口（2025-10-05~11-01，近4周）内的区域日均订单量；计算前剔除该区域「数据标记」≠正常的记录，剩余≥3条时取剩余记录均值，<3条时取全部4条记录均值并在结果中标注"样本降级"','区域×预测日'),
 ('PC-02','系数合成','预测订单量=round(基线均值×活动系数×天气系数)；活动系数取附件03 Sheet1，天气系数取附件03 Sheet2；两系数独立相乘不叠加','区域×预测日'),
 ('PC-03','件数与件单比','预测件数=round(预测订单量×区域件单比,1)；区域件单比=该区域历史窗口内剔除异常日后「商品件数合计/订单数合计」，保留3位小数','区域×预测日'),
 ('PC-04','置信区间','σ=同星期几样本标准差（剔除异常日后，n-1口径；样本降级时按全部4条计算）；区间下限=max(0,round((基线均值−σ)×系数积))，上限=round((基线均值+σ)×系数积)','区域×预测日'),
 ('PC-05','运力换算','全日在岗骑手建议=ceil(预测订单量÷40×1.10)（人效40单/骑手·日+10%缓冲）；晚高峰同时在岗=ceil(预测订单量×区域晚高峰占比÷12)（峰值时段人效12单/骑手·3h）','区域×预测日'),
 ('PC-06','渠道拆分','预测渠道订单=按区域渠道占比（附件02）对预测订单量四舍五入取整，尾差计入占比最高的Shopify独立站渠道，保证三渠道之和=预测订单量','区域×预测日'),
 ('PC-07','交付要求','输出《双11前7日区域即时订单量预测与运力建议表》xlsx，含四表：①预测明细（7天×4区=28行）；②基线与系数底表；③历史订单底表（112行）；④汇总指标；所有预测值须可由附件01~03独立复算','最终交付物'),
 ('PC-08','异常日处理','历史「数据标记」≠正常的记录只影响基线计算（PC-01），不影响预测窗口系数；预测窗口内如遇临时异常由调度中心另行发起重测','全流程'),
]
style_sheet(ws,hdr,[[a,b,c,d] for a,b,c,d in rules],[10,14,95,14],
 '棉朵BloomBaby · 附件04 预测与运力规则（PC-01~PC-08，本次预测唯一判定依据）',
 notes=['说明：以上规则为本次区域即时订单量预测的唯一判定依据；未在规则中定义的口径不得自行假设；所有系数与参数以附件02/03为准。'])
wb.save(os.path.join(ATT,'附件04_预测与运力规则.xlsx'))

# ---------- 附件05 急送SKU与服务承诺 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='急送SKU清单'
hdr=['SKU编码','商品名称','类目','重量(kg)','体积(m³)','当日达可履约','履约限制说明']
skus=[
 ('NB-DB01','纸尿裤日用NB','消耗品',0.9,0.004,'是','纸尿裤为当日达第一大单量品类'),
 ('NB-DB02','纸尿裤夜用NB+','消耗品',1.0,0.005,'是',''),
 ('NB-Pull','拉拉裤NB','消耗品',1.0,0.005,'是',''),
 ('FW-80','婴儿湿巾80抽','消耗品',0.35,0.002,'是',''),
 ('BF-150','防胀气奶瓶150ml','喂养',0.25,0.001,'是',''),
 ('BF-250','防胀气奶瓶250ml','喂养',0.3,0.001,'是',''),
 ('SC-250','吸管杯250ml','喂养',0.3,0.001,'是',''),
 ('MP-60','隔尿床笠60×80','家居',0.5,0.003,'是',''),
 ('BS-300','二类婴儿洗发沐浴','洗护',0.4,0.002,'是',''),
 ('CM-50','护臀膏50ml','洗护',0.15,0.001,'是',''),
 ('TK-100','早教积木100pcs','玩具',0.8,0.004,'是',''),
 ('SW-60','婴儿感统球60cm','玩具',0.6,0.006,'是',''),
 ('TP-02','婴儿体温计额温枪','健康',0.3,0.001,'是',''),
 ('PT-03','恒温水壶1.5L','喂养',1.1,0.004,'是',''),
 ('HT-01','婴儿背带','出行',0.9,0.004,'是',''),
 ('SW-01','防惊跳睡袋','家居',0.5,0.004,'是',''),
 ('FM-02','辅食料理机','喂养',1.4,0.008,'否','含电机部件，走标准快递不走急送'),
 ('BB-1000','轻便婴儿车','出行',9.8,0.42,'否','大件走专线物流'),
 ('CM-90','护脊婴儿床垫','家居',7.5,0.35,'否','超急送尺寸/重量限制'),
]
data=[[a,b,c,d,e,f,g] for a,b,c,d,e,f,g in skus]
style_sheet(ws,hdr,data,[10,22,9,10,10,12,34],
 '棉朵BloomBaby · 附件05 当日达急送SKU与服务承诺（2025-11-01）',
 notes=['口径说明：①当日达可履约=单件重量≤5kg且体积≤0.05m³且无液体/电池管制限制；②服务承诺=下单后120分钟内送达签收，覆盖时段08:00-23:00；③履约网络=前置仓拣货+第三方即时配送（Uber Direct/DoorDash Drive/本地专送）聚合调度；④急送SKU共16个，全部为高频复购耗材与小件，客单价带$12-$45。'])
ws2=wb.create_sheet('服务参数')
rows=[['服务承诺时效','120分钟','下单时间起算至签收'],
      ['覆盖时段','08:00-23:00','每日20小时运营'],
      ['全日骑手人效','40单/骑手·日','2025-10实测加权平均'],
      ['晚高峰人效','12单/骑手·3h','18:00-21:00时段实测'],
      ['运力池','前置仓自有骑手+第三方聚合运力','第三方占比约35%'],
      ['客单价带','$12-$45','急送专区实测'],
      ['履约成本','$4.2-6.8/单','含运力+包装+赔付准备金']]
style_sheet(ws2,['参数','取值','说明'],rows,[22,20,50],'棉朵BloomBaby · 急送服务参数',notes=None)
wb.save(os.path.join(ATT,'附件05_急送SKU与服务承诺.xlsx'))

# ---------- 交付物 ----------
wb=openpyxl.Workbook()
ws=wb.active; ws.title='预测明细'
hdr=['日期','星期','区域','区域名称','基线均值(单)','σ','活动系数','天气','天气系数','预测订单量(单)','置信下限','置信上限','预测件数','件单比','全日在岗骑手','晚高峰在岗','Shopify预测','Amazon当日达预测','TikTok同城预测','样本判定']
data=[]
for f in fc:
    data.append([f['date'],f['wdname'],f['zone'],ZCODE[f['zone']],f['base'],f['sigma'],f['act'],f['wx'],f['wxc'],
                 f['pred'],f['lo'],f['hi'],f['pieces'],f['pr'],f['riders_day'],f['riders_peak'],
                 f['ch']['shopify'],f['ch']['amazon'],f['ch']['tiktok'],'样本降级' if f['degraded'] else '正常'])
style_sheet(ws,hdr,data,[11,9,8,14,12,8,10,8,9,12,10,10,11,9,13,13,12,15,14,10],
 '棉朵BloomBaby · 双11前7日区域即时订单量预测与运力建议表 · Sheet1 预测明细（基准2025-11-01）',
 notes=['口径：预测订单量=round(基线均值×活动系数×天气系数)（PC-02）；基线=同星期几近4周剔除异常日均值（PC-01）；置信区间=基线±1σ×系数积（PC-04）；件数=预测订单×区域件单比（PC-03）；骑手=PC-05两口径；渠道拆分=PC-06尾差入Shopify。'])

ws2=wb.create_sheet('基线与系数底表')
hdr2=['日期','区域','同星期几历史记录(日期:订单数)','有效样本数','基线均值','σ','样本降级','活动系数','天气','天气系数','系数积']
data2=[]
for f in fc:
    obs_str='；'.join(f"{o[0][5:]}:{o[1]}{'*' if o[2] else ''}" for o in f['obs'])
    data2.append([f['date'],f['zone'],obs_str,sum(1 for o in f['obs'] if not o[2]),f['base'],f['sigma'],
                  '是' if f['degraded'] else '否',f['act'],f['wx'],f['wxc'],f['coef']])
style_sheet(ws2,hdr2,data2,[11,8,52,10,10,8,10,10,8,9,9],
 '棉朵BloomBaby · 基线与系数底表',
 notes=['说明：历史记录中带*号为数据标记≠正常的异常日记录，按PC-01剔除出基线；系数积=活动系数×天气系数。'])

ws3=wb.create_sheet('历史订单底表')
hdr3=['日期','星期','区域','Shopify独立站订单','Amazon当日达订单','TikTok同城急送订单','订单总数','商品件数','数据标记','异常说明']
data3=[]
for h in hist:
    d=datetime.date.fromisoformat(h['date'])
    data3.append([h['date'],cn_weekday(d),h['zone'],h['shopify'],h['amazon'],h['tiktok'],h['orders'],h['pieces'],h['flag'] or '正常',h['note']])
style_sheet(ws3,hdr3,data3,[11,9,8,14,13,15,10,10,10,40],
 '棉朵BloomBaby · 历史订单底表（2025-10-05~11-01，112行，与附件01一致）',
 notes=['说明：本表为PC-01基线计算的全部输入；数据标记≠正常的行已按规则剔除。'])

ws4=wb.create_sheet('汇总指标')
rows4=[]
for z in ZONES:
    fz=[f for f in fc if f['zone']==z]
    rows4.append([f'{ZCODE[z]} 7日预测订单合计',sum(f['pred'] for f in fz),'7天预测订单量之和'])
    rows4.append([f'{ZCODE[z]} 7日预测件数合计',round(sum(f['pieces'] for f in fz),1),'7天预测件数之和'])
    rows4.append([f'{ZCODE[z]} 全日在岗骑手日合计',sum(f['riders_day'] for f in fz),'逐日建议在岗骑手之和（非同时在岗）'])
    rows4.append([f'{ZCODE[z]} 晚高峰在岗峰值',max(f['riders_peak'] for f in fz),'7天内晚高峰同时在岗最大需求'])
rows4+= [['合计预测订单量',tot_orders,'28个区域日预测值之和'],
         ['合计预测件数',tot_pieces,'28个区域日预测件数之和'],
         ['合计全日在岗骑手日',tot_riders_day,'逐日建议在岗骑手之和'],
         ['全网晚高峰同时在岗峰值',tot_riders_peak_max,'各区域×各日晚高峰在岗需求最大值'],
         ['样本降级区域日数',sum(1 for f in fc if f['degraded']),'PC-01剩余样本<3条的组合数'],
         ['历史异常日记录数',sum(1 for h in hist if h['flag']!=''),'附件01数据标记≠正常行数']]
style_sheet(ws4,['指标','数值','口径说明'],rows4,[34,14,44],'棉朵BloomBaby · 预测与运力汇总指标',notes=None)
wb.save(os.path.join(DEL,'双11前7日区域即时订单量预测与运力建议表.xlsx'))
print('DELIVERABLE SAVED')
