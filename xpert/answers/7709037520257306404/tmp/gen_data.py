#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037520257306404 分析零售业务需求：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby零售运营中心数字化产品组，线下60家门店导购工具「门店罗盘」
# 小程序一期立项需求分析，基准日2026-01-08；诉求窗口90天(2025-10-10~2026-01-07)，
# 30家门店巡店访谈。从门店诉求/经营数据/系统现状/功能候选池按附件05模型(R1~R6/G1~G3)
# 筛选一期4个功能包并输出需求声明。全部 golden 数字由本脚本实际计算，可复算。
# 自包含：主题/经营/替代度/候选池内联；样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

COMPANY = '棉朵BloomBaby'
ASOF = '2026-01-08'          # 评估基准日
WIN = '2025-10-10~2026-01-07'  # 诉求/经营数据窗口（90天）

# ============ 附件01 门店诉求数据：28个主题（90天工单+巡店访谈提及） ============
# (主题编号, 功能域, 诉求主题, 工单量90天, 巡店访谈提及, 涉及门店数, 主要反馈渠道, 典型原文摘要)
TOPICS = [
 ('SQ-01','库存域','查库存须电话问总部，ERP库存次日才更新',186,94,52,'门店工单系统/巡店','"顾客问有没有货，我要打给大仓或等ERP第二天刷新"'),
 ('SQ-02','库存域','顾客到店发现缺货白跑流失',152,78,48,'门店工单系统','"跑了两家店都没货，顾客说以后不来了"'),
 ('SQ-03','库存域','跨店调货靠微信群接龙易漏单',121,63,41,'巡店访谈','"群里@了三遍没人回，调货全靠人情"'),
 ('SQ-04','库存域','到货后无通知机制回头客流失',87,45,35,'门店工单系统','"货到了顾客不知道，再来时已经网购了"'),
 ('SQ-05','交易域','缺货时无法当场下单发货到家',168,84,46,'门店工单系统/巡店','"店里有码就能卖，现在只能让顾客自己去App找"'),
 ('SQ-06','交易域','无移动端代客支付工具',96,50,33,'门店工单系统','"顾客没带卡也绑不了会员价，只能放弃"'),
 ('SQ-07','交易域','大促排队收银流失',78,40,29,'巡店访谈','"双11排队20分钟，至少三成顾客放下东西走了"'),
 ('SQ-08','绩效域','跨店协作业绩归属争议',142,71,44,'绩效申诉工单','"顾客我接待的、在别家成交，业绩算谁的"'),
 ('SQ-09','绩效域','提成手工月报延迟一周',128,65,38,'绩效申诉工单','"上月提成这月7号才看到，算错了也没处说"'),
 ('SQ-10','绩效域','线上下单无导购归属记录',89,44,30,'绩效申诉工单','"我推的券顾客在线上用，业绩记不到我头上"'),
 ('SQ-11','会员域','查不到会员历史购买记录',134,67,40,'门店工单系统','"老客来了问尺码，我看不到她上次买的啥"'),
 ('SQ-12','会员域','会员标签偏好不可见推荐靠猜',92,48,31,'巡店访谈','"总部说有会员画像，门店端根本打不开"'),
 ('SQ-13','会员域','会员生日/积分到期提醒缺失',71,36,27,'门店工单系统','"会员积分过期了来投诉，事前没人提醒"'),
 ('SQ-14','营销域','门店无法发专属券留客',88,45,30,'门店工单系统','"顾客犹豫时我想给张券，只能找店长再报总部"'),
 ('SQ-15','营销域','临期品折扣需总部审批慢',66,34,22,'巡店访谈','"临期纸尿裤申请折扣批三天，批下来早过期了"'),
 ('SQ-16','私域域','加企微靠口头报号流失',74,38,26,'巡店访谈','"报手机号让顾客搜企微，十个里加不成三个"'),
 ('SQ-17','私域域','社群运营素材无统一库',52,27,19,'门店工单系统','"发朋友圈的图都是自己翻相册，没有官方素材"'),
 ('SQ-18','培训域','新导购上岗靠老带新无体系',63,33,24,'巡店访谈','"新人第一周只能跟着看，产品知识全靠问"'),
 ('SQ-19','培训域','产品知识更新靠邮件无人看',44,23,17,'门店工单系统','"新品卖点发在邮箱里，没人记得去查"'),
 ('SQ-20','运营域','陈列照片群里发无归档',58,30,23,'巡店访谈','"陈列照发群里第二天就被聊天刷没了"'),
 ('SQ-21','运营域','巡店问题口头反馈无跟踪',47,25,18,'巡店访谈','"巡店说的问题回头没人跟，下次还是老样子"'),
 ('SQ-22','综合域','工牌考勤打卡机故障',41,21,15,'门店工单系统','"打卡机坏了半个月，考勤要手工登记"'),
 ('SQ-23','综合域','门店Wi-Fi不稳定影响收银',38,19,14,'门店工单系统','"店里网一卡POS就转圈，顾客等不及"'),
 ('SQ-24','综合域','工服尺码申领流程慢',33,17,12,'门店工单系统','"新工服申请了两个月还没到"'),
 ('SQ-25','综合域','排班手工排易冲突',30,16,11,'巡店访谈','"Excel排班俩人对同一天休息，只能临时调"'),
 ('SQ-26','综合域','夜间闭店盘点耗时长',28,15,10,'巡店访谈','"月底盘点到十一点，导购怨声大"'),
 ('SQ-27','综合域','客诉处理无标准话术库',26,14,9,'门店工单系统','"顾客投诉漏尿要赔偿，新人不知道怎么说"'),
 ('SQ-28','综合域','赠品库存登记混乱',22,12,8,'门店工单系统','"赠品台账对不上，月底盘盈盘亏说不清"'),
]
TOPIC = {t[0]: t for t in TOPICS}
def tvol(tid): return TOPIC[tid][3] + TOPIC[tid][4]

# ============ 附件02 门店经营数据（90天，截至2026-01-07） ============
# (门店档, 门店数, 导购数, 90天客流人次, 到店转化率%, 客单价元, 90天缺货报损单, 90天跨店调货求助, 90天业绩争议工单)
STORES = [
 ('旗舰店',12,96,42000,22.0,268,2100,960,84),
 ('标准店',28,168,68000,18.0,196,2900,1320,210),
 ('社区店',20,100,36000,15.0,158,1600,540,130),
]
N_STORE = sum(s[1] for s in STORES)                       # 60
N_GUIDE = sum(s[2] for s in STORES)                       # 364
TOT_TRAFFIC = sum(s[3] for s in STORES)                   # 146000
W_CONV = round(sum(s[3]*s[4] for s in STORES)/TOT_TRAFFIC, 1)          # 18.4
W_PRICE = round(sum(s[3]*s[5] for s in STORES)/TOT_TRAFFIC, 0)         # 207
TOT_STOCKOUT = sum(s[6] for s in STORES)                # 6600
TOT_TRANSFER = sum(s[7] for s in STORES)                # 2820
TOT_DISPUTE = sum(s[8] for s in STORES)                 # 424
assert W_PRICE == 207.0, W_PRICE

# ============ 附件03 系统现状与工具对标 ============
# Sheet1 功能域替代度: (功能域, 现有工具/系统, 覆盖情况, 替代度指数1-5, 说明)
DOMAINS = [
 ('库存域','门店ERP终端（T+1库存快照）+微信群调货','库存可见但非实时，调货无流程工具',4,'有库存数据但高峰滞后一天，缺货场景不可用'),
 ('交易域','门店POS收银系统（仅现货交易）','能收银不能代客下单发货',3,'缺货/调货场景交易链路断点'),
 ('绩效域','总部月度Excel手工报表','有结果无过程，T+7延迟',3,'导购当月看不到实时提成'),
 ('会员域','总部CRM系统（门店无查询权限）','门店侧基本不可见会员数据',2,'会员识别靠导购个人记忆'),
 ('营销域','总部营销中台（券统一发放）','门店无自主发券权限',2,'单店营销动作全部依赖总部'),
 ('私域域','导购个人企微（分散运营）','有触点无组织化管理',3,'加微靠口头报号，素材各店自制'),
 ('培训域','邮件资料包+老带新','无系统化培训考核',2,'新人成长周期不可控'),
 ('运营域','巡店宝SaaS（已商用部署）','陈列巡店场景已覆盖',5,'现有工具直接满足，属存量覆盖'),
]
SUB_IDX = {d[0]: d[3] for d in DOMAINS}
# Sheet2 系统接口就绪度: (接口, 所属系统, 就绪状态, 可用性)
APIS = [
 ('实时库存查询API','OMS','现T+1快照，需实时化改造','中'),
 ('门店代客下单API','OMS','接口就绪，已支撑App端','低'),
 ('聚合支付收单','支付中台','就绪，支持导购收款码','低'),
 ('会员档案只读查询','CRM','只读接口就绪','低'),
 ('门店券发放白名单','营销中台','需申请白名单，周期约2周','中'),
 ('业绩归属数据回流','绩效系统','无API，需ETL每日同步','中'),
 ('企微SCRM开放接口','企微开放平台','接口受限，会话/客户接口审批严格','高'),
]
# Sheet3 同类导购工具对标: (工具, 厂商, 覆盖功能, 收费模式, 参考信号)
TOOLS = [
 ('有赞导购助手','有赞','企微加粉/会员画像/代客下单/业绩归属','按门店账号订阅','覆盖FG-02/04/06相似场景，行业标杆'),
 ('微盟企微助手','微盟','企微SCRM/社群素材库/业绩看板','按坐席订阅','覆盖FG-06/03相似场景'),
 ('驿氪科技SCRM','驿氪','会员识别/权益提醒/导购任务','按门店订阅','覆盖FG-04相似场景'),
 ('巡店宝','零售SaaS','陈列检查/巡店上报/整改跟踪','按门店订阅（已在用）','FG-08场景已由本工具覆盖=存量'),
]

# ============ 附件04 导购功能候选池（8个） ============
# (编码, 功能包名称, 功能域, 开发人日, 年化收益万元, 收益测算口径, 关联诉求主题, 覆盖门店数, 对接复杂度, 存量覆盖, 合规可行, 备注)
CANDS = [
 ('FG-01','实时库存查询与跨店调货','库存域',75,82.0,
  '年缺货流失单=90天6600×4≈26400单×挽回率15%×加权客单207元≈82.0万元',
  ['SQ-01','SQ-02','SQ-03','SQ-04'],52,'中','否','是','OMS库存API需实时化改造；诉求量为全池最大'),
 ('FG-02','代客下单与门店发货','交易域',95,52.8,
  '缺货代客转化8%×26400×207元≈43.7万+大促排队分流挽回≈9.1万=52.8万元',
  ['SQ-05','SQ-06','SQ-07'],46,'中','否','是','OMS下单+聚合支付接口就绪，需与业绩归属联动'),
 ('FG-03','业绩归属与提成看板','绩效域',60,26.8,
  '争议工单年1696单×0.5h×80元/h≈6.8万+提成准确提升导购留存≈20万=26.8万元',
  ['SQ-08','SQ-09','SQ-10'],44,'中','否','是','绩效系统无API需ETL每日同步'),
 ('FG-04','会员画像与标签查询','会员域',45,20.0,
  '会员到店年GMV约4000万×0.5%转化提升=20.0万元',
  ['SQ-11','SQ-12','SQ-13'],40,'低','否','是','CRM只读接口就绪；收益恰达门槛线'),
 ('FG-05','门店专属优惠券','营销域',70,21.0,
  '券触达年核销带动GMV约42万×50%归因≈21.0万元',
  ['SQ-14','SQ-15'],30,'中','否','是','券发放需申请营销中台白名单'),
 ('FG-06','企微社群一键转介','私域域',35,12.6,
  '企微转介新增私域年GMV≈12.6万元',
  ['SQ-16','SQ-17'],26,'高','否','是','企微接口受限审批严，一期不宜硬上'),
 ('FG-07','导购培训与考核','培训域',50,9.5,
  '新导购上岗21天→14天提效≈9.5万元',
  ['SQ-18','SQ-19'],24,'低','否','是','诉求分散，覆盖门店不足半'),
 ('FG-08','陈列巡店上报','运营域',30,7.2,
  '巡店整改闭环提效≈7.2万元',
  ['SQ-20','SQ-21'],23,'低','是','是','巡店宝SaaS已覆盖→存量覆盖'),
]
CAND = {c[0]: c for c in CANDS}

# ============ 附件05 需求评估模型 ============
W = {'S1':0.30,'S2':0.25,'S3':0.25,'S4':0.20}
S1_CAP = 700        # 诉求量封顶
S2_CAP_WAN = 60     # 年化收益封顶（万元）
SCORE_GATE = 50     # 综合分门槛
VAL_GATE = 20.0     # 年化收益门槛（万元）
STORE_GATE = 30     # 覆盖门店门槛（家）
QUOTA = 4           # 一期名额

def s1(vol):   return round(min(vol/S1_CAP,1.0)*100,2)
def s2(val):   return round(min(val/S2_CAP_WAN,1.0)*100,2)
def s3(idx):   return round((6-idx)/5*100,2)
def s4(days):
    if days<=40: return 100.0
    if days<=80: return 80.0
    if days<=120: return 50.0
    return 20.0

EVAL = []
for c in CANDS:
    code,name,dom,days,val,deriv,topics,cover,cplx,ext,feasible,note = c
    vol = sum(tvol(t) for t in topics)
    if ext=='是':
        EVAL.append(dict(code=code,name=name,dom=dom,vol=vol,ext=True,
                         s1=None,s2=None,s3=None,s4=None,score=None,
                         val=val,cover=cover,cplx=cplx,days=days,
                         fails=[],note='存量覆盖（R6），不进入评分'))
        continue
    S1,S2,S3,S4 = s1(vol),s2(val),s3(SUB_IDX[dom]),s4(days)
    score = round(W['S1']*S1+W['S2']*S2+W['S3']*S3+W['S4']*S4,2)
    fails = []
    if score<SCORE_GATE: fails.append(f'综合分{score}<{SCORE_GATE}')
    if val<VAL_GATE:     fails.append(f'年化收益{val}万<{VAL_GATE}万')
    if cover<STORE_GATE: fails.append(f'覆盖门店{cover}家<{STORE_GATE}家')
    if cplx not in ('低','中'): fails.append(f'对接复杂度={cplx}')
    if feasible!='是':   fails.append('合规不可行')
    EVAL.append(dict(code=code,name=name,dom=dom,vol=vol,ext=False,
                     s1=S1,s2=S2,s3=S3,s4=S4,score=score,
                     val=val,cover=cover,cplx=cplx,days=days,
                     fails=fails,note=note))

RANKED = sorted([e for e in EVAL if not e['ext']], key=lambda x:-x['score'])
passed = [e for e in RANKED if not e['fails']]
SELECTED = [e['code'] for e in passed[:QUOTA]]
OUT_QUOTA = [e['code'] for e in passed[QUOTA:]]
TOP4 = [e['code'] for e in RANKED[:4]]
GATEFAIL = [e['code'] for e in EVAL if not e['ext'] and e['fails']]
EXPECT = ['FG-01','FG-02','FG-03','FG-04']
assert SELECTED==TOP4==EXPECT, (SELECTED,TOP4)
assert OUT_QUOTA==['FG-05'] and sorted(GATEFAIL)==['FG-06','FG-07'], (OUT_QUOTA,GATEFAIL)
VOLS = {e['code']:e['vol'] for e in EVAL}
assert VOLS=={'FG-01':826,'FG-02':516,'FG-03':539,'FG-04':448,'FG-05':233,
              'FG-06':191,'FG-07':163,'FG-08':160}, VOLS

# ============ 需求声明（诉求→功能需求翻译，G3每入选包≥3条） ============
REQS = {
 'FG-01':[('RD-01','导购端实时库存查询页（本店/邻近店/大仓三级可查）','SQ-01：186工单+94访谈=280条"查库存靠电话问总部"'),
          ('RD-02','到店缺货预警与替代推荐提示','SQ-02：152+78=230条"顾客白跑流失"'),
          ('RD-03','跨店调货申请工作流（发起/审批/物流跟踪）','SQ-03：121+63=184条"微信群接龙易漏"'),
          ('RD-04','到货主动通知（订阅到货提醒推送给顾客）','SQ-04：87+45=132条"到货无人通知"')],
 'FG-02':[('RD-05','缺货场景代客下单并选择门店/到家发货','SQ-05：168+84=252条"无法当场下单发货"'),
          ('RD-06','导购端聚合支付代客收银（支持会员价）','SQ-06：96+50=146条"无代客支付工具"'),
          ('RD-07','大促移动收银台分流（导购手持开单）','SQ-07：78+40=118条"排队流失"')],
 'FG-03':[('RD-08','跨店协作业绩归属规则引擎（接待/成交分账）','SQ-08：142+71=213条"归属争议"'),
          ('RD-09','提成T+1可视看板（导购自查）','SQ-09：128+65=193条"月报延迟一周"'),
          ('RD-10','线上订单导购归属记录（券/码溯源）','SQ-10：89+44=133条"线上单无归属"')],
 'FG-04':[('RD-11','会员历史购买档案查询（尺码/品类/频次）','SQ-11：134+67=201条"查不到购买记录"'),
          ('RD-12','会员标签偏好展示与推荐话术','SQ-12：92+48=140条"推荐靠猜"'),
          ('RD-13','会员生日/积分到期关怀提醒','SQ-13：71+36=107条"提醒缺失"')],
}
N_REQ = sum(len(v) for v in REQS.values())   # 13

# ============ 附件01 门店诉求数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title='诉求主题汇总'
write_title(ws,f'{COMPANY} · 附件01 门店诉求数据（{len(TOPICS)}个诉求主题，90天{WIN}）',9)
ws.append([])
hdr=['主题编号','功能域','诉求主题','工单量(90天)','巡店访谈提及(90天)','诉求量合计','涉及门店数','主要反馈渠道','典型原文摘要']
ws.append(hdr); style_header(ws,ws.max_row,len(hdr))
for t in TOPICS:
    ws.append([t[0],t[1],t[2],t[3],t[4],t[3]+t[4],t[5],t[6],t[7]])
autowidth(ws,[9,8,32,13,16,11,11,20,52]); wrap_all(ws,ws.max_row-len(TOPICS)+1)
ws.append([]); ws.append(['口径说明：①工单量=门店工单系统90天内归入该主题的工单数；②巡店访谈提及=30家巡店访谈中该主题被提及次数；③诉求量合计=工单+访谈，供附件05模型汇总；④涉及门店数=工单/访谈中出现该主题的门店数（≤60）；⑤同一反馈可能计入多个主题，不去重。'])
ws2 = wb.create_sheet('巡店访谈门店清单')
write_title(ws2,f'{COMPANY} · 30家巡店访谈门店清单（2025-11-02~12-19）',5)
ws2.append([])
hdr2=['门店编号','门店档','城市','在册导购数','访谈日期']
ws2.append(hdr2); style_header(ws2,ws2.max_row,len(hdr2))
CITY = {'旗舰店':['上海','北京','广州','深圳','杭州','成都','南京','武汉','重庆','苏州','西安','长沙'],
        '标准店':['宁波','佛山','青岛','合肥','郑州','福州','无锡','东莞','厦门','昆明','大连','温州','泉州','济南','石家庄','南昌','南宁','贵阳','太原','哈尔滨','长春','兰州','海口','呼和浩特','乌鲁木齐','西宁','银川','拉萨'],
        '社区店':['绍兴','嘉兴','湖州','金华','台州','江门','中山','珠海','惠州','肇庆','芜湖','马鞍山','滁州','阜阳','宜昌','襄阳','洛阳','开封','绵阳','宜宾']}
import datetime as _dt
_d0 = _dt.date(2025,11,2); _si=0; _rows=[]
for s in STORES:
    for i in range(s[1]):
        if _si>=30: break
        n_guide = { '旗舰店':8,'标准店':6,'社区店':5 }[s[0]]
        _rows.append([f'ST-{s[0][:2]}-{i+1:02d}',s[0],CITY[s[0]][i%len(CITY[s[0]])],n_guide,
                      str(_d0+_dt.timedelta(days=_si))])
        _si+=1
for r in _rows: ws2.append(r)
autowidth(ws2,[14,9,10,11,13]); wrap_all(ws2,ws2.max_row-len(_rows)+1)
wb.save(os.path.join(ATT,'附件01_门店诉求数据.xlsx')); print('att01 done, topics',len(TOPICS),'interview stores',len(_rows))

# ============ 附件02 门店经营数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title='分档门店经营'
write_title(ws,f'{COMPANY} · 附件02 门店经营数据（{N_STORE}家门店，90天{WIN}）',9)
ws.append([])
hdr=['门店档','门店数','导购数','90天客流(人次)','到店转化率%','客单价(元)','90天缺货报损单','90天跨店调货求助','90天业绩争议工单']
ws.append(hdr); style_header(ws,ws.max_row,len(hdr))
for s in STORES: ws.append(list(s))
ws.append(['合计/加权',N_STORE,N_GUIDE,TOT_TRAFFIC,W_CONV,W_PRICE,TOT_STOCKOUT,TOT_TRANSFER,TOT_DISPUTE])
autowidth(ws,[10,8,8,15,12,11,15,16,16]); wrap_all(ws,ws.max_row-len(STORES))
ws.append([]); ws.append(['口径说明：①客流/转化/客单=门店POS与门禁计数口径90天；②缺货报损单=到店有购买意向但因缺货未成交的登记单；③加权转化率/客单价=按客流加权；④缺货报损与调货求助是附件04收益测算的输入。'])
ws2 = wb.create_sheet('导购效率现状')
write_title(ws2,'导购效率现状基线（90天，收益测算输入）',4)
ws2.append([])
hdr2=['指标','现状值','口径','对收益测算的作用']
ws2.append(hdr2); style_header(ws2,ws2.max_row,len(hdr2))
EFF = [
 ('缺货挽回率（现状）','约5%','靠导购个人记忆事后电话通知','FG-01/02收益测算的基线：工具化后按15%/8%转化测算'),
 ('加权客单价','207元/单','全门店客流加权','FG-01/02收益测算客单因子'),
 ('年缺货流失单（年化）','26400单','90天6600单×4','FG-01挽回15%、FG-02转化8%的分母'),
 ('业绩争议工单（年化）','1696单','90天424单×4','FG-03争议处理成本6.8万的分母'),
 ('业绩争议处理周期','T+7天','总部绩效组手工核查','FG-03提成看板改善对象'),
 ('提成报表延迟','月度+7天','总部Excel手工汇总','FG-03诉求来源'),
 ('新导购上岗周期','21天','老带新无考核','FG-07收益测算（缩短至14天）'),
 ('企微加粉率','31%','口头报号','FG-06收益测算基线'),
 ('门店券审批周期','3天','店长→总部审批','FG-05收益测算基线'),
]
for r in EFF: ws2.append(r)
autowidth(ws2,[22,14,26,52]); wrap_all(ws2,ws2.max_row-len(EFF)+1)
wb.save(os.path.join(ATT,'附件02_门店经营数据.xlsx')); print('att02 done')

# ============ 附件03 系统现状与工具对标 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title='功能域替代度'
write_title(ws,f'{COMPANY} · 附件03 系统现状与工具对标（功能域替代度，评估日{ASOF}）',5)
ws.append([])
hdr=['功能域','现有工具/系统','覆盖情况','替代度指数(1-5)','说明']
ws.append(hdr); style_header(ws,ws.max_row,len(hdr))
for d in DOMAINS: ws.append(list(d))
autowidth(ws,[9,32,30,14,44]); wrap_all(ws,ws.max_row-len(DOMAINS)+1)
ws.append([]); ws.append(['口径说明：①替代度指数1=完全空白~5=现有工具完全覆盖；②指数按"功能匹配度+实时性+门店可用性"综合评定；③本表与附件04功能域一一对应，是S3覆盖空白输入；④替代度5=存量覆盖。'])
ws2 = wb.create_sheet('系统接口就绪度')
write_title(ws2,'系统接口就绪度清单（对接复杂度判定依据）',4)
ws2.append([])
hdr2=['接口','所属系统','就绪状态','可用性']
ws2.append(hdr2); style_header(ws2,ws2.max_row,len(hdr2))
for a in APIS: ws2.append(list(a))
autowidth(ws2,[22,12,38,10]); wrap_all(ws2,ws2.max_row-len(APIS)+1)
ws3 = wb.create_sheet('同类工具对标')
write_title(ws3,'同类导购工具对标（市场情报）',5)
ws3.append([])
hdr3=['工具','厂商','覆盖功能','收费模式','参考信号']
ws3.append(hdr3); style_header(ws3,ws3.max_row,len(hdr3))
for t in TOOLS: ws3.append(list(t))
autowidth(ws3,[14,10,38,20,40]); wrap_all(ws3,ws3.max_row-len(TOOLS)+1)
wb.save(os.path.join(ATT,'附件03_系统现状与工具对标.xlsx')); print('att03 done')

# ============ 附件04 导购功能候选池 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title='功能候选池'
write_title(ws,f'{COMPANY} · 附件04 导购功能候选池（{len(CANDS)}个，一期立项评审）',12)
ws.append([])
hdr=['候选编码','功能包名称','功能域','预估开发人日','预估年化收益(万元)','收益测算口径','关联诉求主题','覆盖门店数','对接复杂度','存量覆盖','合规可行','备注']
ws.append(hdr); style_header(ws,ws.max_row,len(hdr))
for c in CANDS:
    ws.append([c[0],c[1],c[2],c[3],c[4],c[5],'、'.join(c[6]),c[7],c[8],c[9],c[10],c[11]])
autowidth(ws,[10,22,8,13,15,52,20,11,11,9,9,38]); wrap_all(ws,ws.max_row-len(CANDS)+1)
ws.append([]); ws.append(['口径说明：①关联诉求主题=附件01主题编号，其诉求量计入S1；②覆盖门店数=关联主题涉及门店数最大值（主导门店群）；③预估年化收益测算输入见附件02；④对接复杂度按附件03接口就绪度综合评定；⑤存量覆盖=附件03替代度5的场景，按R6排除。'])
wb.save(os.path.join(ATT,'附件04_导购功能候选池.xlsx')); print('att04 done')

# ============ 附件05 需求评估模型 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title='评估模型'
write_title(ws,f'{COMPANY} · 附件05 需求评估模型与一期门槛（「门店罗盘」一期立项口径）',4)
ws.append([])
hdr=['规则编号','评分项','公式/口径','权重或门槛']
ws.append(hdr); style_header(ws,ws.max_row,len(hdr))
rules = [
 ['R1','诉求强度S1','S1=min(关联诉求量/700,1)×100；诉求量=附件01关联主题工单量+巡店访谈提及合计（90天）','权重30%'],
 ['R2','年化价值S2','S2=min(预估年化收益/60万元,1)×100；收益取附件04（测算输入见附件02）','权重25%'],
 ['R3','覆盖空白S3','S3=(6-功能域替代度指数)/5×100；指数取附件03域级评定','权重25%'],
 ['R4','实施可行S4','S4=开发人日档位：≤40→100；41~80→80；81~120→50；>120→20','权重20%'],
 ['R5','综合需求分','综合分=0.30×S1+0.25×S2+0.25×S3+0.20×S4（保留两位小数）','—'],
 ['R6','存量覆盖排除','功能包场景已被现有工具覆盖（附件04"存量覆盖"=是，对应附件03替代度5）→不进入评分、不占名额','—'],
 ['G1','一期准入门槛','综合分≥50 且 年化收益≥20万元 且 覆盖门店数≥30家 且 对接复杂度∈{低,中} 且 合规可行=是','五项同时满足'],
 ['G2','名额规则','门槛通过者按综合分降序取前4名→「门店罗盘」一期入选功能包','名额=4'],
 ['G3','需求声明要求','每个入选功能包须输出≥3条产品需求声明，每条须引用附件01诉求主题编号与诉求量','每包≥3条'],
]
for r in rules: ws.append(r)
autowidth(ws,[10,18,95,22]); wrap_all(ws,ws.max_row-len(rules)+1)
ws.append([]); ws.append(['口径说明：①S1诉求量封顶700条（防单一大盘域主导）；②S2按年化收益封顶60万元；③覆盖门店门槛30家=全部门店50%；④存量覆盖包不占用一期名额；⑤入选后进入PRD编写与验收标准定义环节。'])
wb.save(os.path.join(ATT,'附件05_需求评估模型.xlsx')); print('att05 done')

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title='功能候选评分明细'
write_title(ws,f'{COMPANY} · 「门店罗盘」一期功能候选评分明细（评估日{ASOF}）',15)
ws.append([])
hdr=['候选编码','功能包名称','功能域','诉求量(90天)','S1诉求强度','S2年化价值','S3覆盖空白','S4实施可行','综合需求分','年化收益(万)','覆盖门店','开发人日','复杂度','门槛判定','判定说明']
ws.append(hdr); style_header(ws,ws.max_row,len(hdr))
rank = {e['code']:i+1 for i,e in enumerate(RANKED)}
for e in EVAL:
    if e['ext']:
        ws.append([e['code'],e['name'],e['dom'],e['vol'],'—','—','—','—','—',
                   e['val'],e['cover'],e['days'],e['cplx'],'排除','存量覆盖（R6），不进入评分'])
    else:
        ok = '通过' if not e['fails'] else '未通过'
        if e['code'] in SELECTED:
            note = f"入选第{SELECTED.index(e['code'])+1}优先级"
        elif e['code'] in OUT_QUOTA:
            note = '门槛通过但综合分未进前4（名额外）'
        else:
            note = '；'.join(e['fails'])
        ws.append([e['code'],e['name'],e['dom'],e['vol'],e['s1'],e['s2'],e['s3'],e['s4'],
                   e['score'],e['val'],e['cover'],e['days'],e['cplx'],ok,note])
autowidth(ws,[10,22,8,13,11,11,11,11,11,12,9,10,9,9,44]); wrap_all(ws,ws.max_row-len(EVAL)+1)
ws.append([]); ws.append([f'口径：综合分=0.30S1+0.25S2+0.25S3+0.20S4；门槛=综合分≥{SCORE_GATE}且收益≥{VAL_GATE}万且覆盖≥{STORE_GATE}家且复杂度∈{{低,中}}且合规可行；存量覆盖不评分。'])

ws2 = wb.create_sheet('需求证据汇总')
write_title(ws2,'需求证据汇总（多源诉求→功能域映射）',3)
ws2.append([])
hdr2=['证据类型','内容','数据来源']
ws2.append(hdr2); style_header(ws2,ws2.max_row,len(hdr2))
top_t = sorted(TOPICS,key=lambda t:-(t[3]+t[4]))[:8]
ev = [
 ['门店诉求TOP8','；'.join(f"{t[0]}{t[2][:10]}({t[3]+t[4]}条)" for t in top_t),'附件01'],
 ['缺货流失规模','90天缺货报损单6600单（年化26400单），跨店调货求助2820次，加权客单207元','附件02'],
 ['业绩争议规模','90天业绩争议工单424单（年化1696单），提成报表延迟月度+7天','附件02'],
 ['替代度格局','完全覆盖(5)：运营域；半覆盖(4)：库存域；覆盖弱(3)：交易/绩效/私域；近空白(2)：会员/营销/培训','附件03'],
 ['接口就绪','就绪：下单/支付/会员只读；需改造：实时库存、券白名单、业绩ETL；受限：企微SCRM','附件03'],
 ['诉求-功能映射','入选4包诉求量：FG-01=826/FG-03=539/FG-02=516/FG-04=448条；落选FG-05=233/FG-06=191/FG-07=163/FG-08=160','附件01+04'],
]
for r in ev: ws2.append(r)
autowidth(ws2,[16,100,14]); wrap_all(ws2,ws2.max_row-len(ev)+1)

ws3 = wb.create_sheet('一期结论与需求声明')
write_title(ws3,f'{COMPANY} · 「门店罗盘」一期立项结论与产品需求声明',7)
ws3.append([])
hdr3=['入选功能包','功能包名称','综合分','排名','需求声明编号','需求声明','诉求证据']
ws3.append(hdr3); style_header(ws3,ws3.max_row,len(hdr3))
for i,code in enumerate(SELECTED):
    e = next(x for x in EVAL if x['code']==code)
    for rd,decl,evd in REQS[code]:
        ws3.append([code,e['name'],e['score'],i+1,rd,decl,evd])
autowidth(ws3,[11,22,9,7,11,40,56]); wrap_all(ws3,ws3.max_row-N_REQ+1)
ws3.append([]); ws3.append(['口径：每包≥3条需求声明（G3），均可回溯至附件01诉求主题；入选=门槛通过且综合分前4。'])

ws4 = wb.create_sheet('落选分析')
write_title(ws4,'落选功能包分析与二期建议',5)
ws4.append([])
hdr4=['候选编码','功能包名称','综合分','落选类型','落选原因与二期建议']
ws4.append(hdr4); style_header(ws4,ws4.max_row,len(hdr4))
LOSE = {
 'FG-05':'门槛通过但综合分54.74第5未进前4（名额外）：覆盖30家恰达线、收益21万；券发放白名单已可预申请，列二期首选候选',
 'FG-06':'综合分48.44<50且收益12.6万<20且覆盖26家<30且企微API受限复杂度=高（四项未过）：转私域专项二期评估',
 'FG-07':'综合分46.94<50且收益9.5万<20且覆盖24家<30（三项未过）：建议并入一期会员模块的导购知识库轻实现或二期独立评估',
 'FG-08':'存量覆盖（R6排除）：巡店宝SaaS已覆盖陈列巡店上报，不重复投入研发；涉及门店仅23家诉求分散',
}
for e in EVAL:
    if e['code'] in SELECTED: continue
    typ = '存量覆盖排除' if e['ext'] else ('名额外落选' if e['code'] in OUT_QUOTA else '门槛未过')
    ws4.append([e['code'],e['name'],e['score'] if not e['ext'] else '—',typ,LOSE[e['code']]])
autowidth(ws4,[10,22,9,14,90]); wrap_all(ws4,ws4.max_row-4+1)

ws5 = wb.create_sheet('口径说明')
write_title(ws5,'口径说明与下游衔接',2)
ws5.append([])
hdr5=['项目','口径']
ws5.append(hdr5); style_header(ws5,ws5.max_row,len(hdr5))
data5 = [
 ['评估范围',f'{len(CANDS)}个功能候选包：4个入选一期（FG-01/02/03/04）+1个存量覆盖排除（FG-08）+1个名额外落选（FG-05）+2个门槛未过（FG-06/07）'],
 ['评分模型','S1诉求强度30%/S2年化价值25%/S3覆盖空白25%/S4实施可行20%；公式见附件05 R1~R5'],
 ['门槛',f'综合分≥{SCORE_GATE}、年化收益≥{VAL_GATE}万、覆盖门店≥{STORE_GATE}家(60家×50%)、对接复杂度∈{{低,中}}、合规可行=是（G1五项同时）'],
 ['名额',f'门槛通过者按综合分降序取前{QUOTA}（G2）；本次入选：FG-01/FG-02/FG-03/FG-04'],
 ['诉求量','附件01主题工单+巡店访谈提及合计（90天）；候选诉求量=关联主题求和（SQ-01+SQ-02+SQ-03+SQ-04等）'],
 ['收益测算','年化收益取附件04，测算输入=附件02缺货报损6600单/客单207元/争议424单等'],
 ['后续衔接','一期4功能包进入PRD编写与产品验收标准定义（零售产品需求与发布工作流下游环节）；FG-05列二期首选'],
]
for r in data5: ws5.append(r)
autowidth(ws5,[14,110]); wrap_all(ws5,ws5.max_row-len(data5)+1)
wb.save(os.path.join(DEL,'门店罗盘一期需求分析报告.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    asof=ASOF, window=WIN, n_topics=len(TOPICS), n_stores=N_STORE, n_guides=N_GUIDE,
    traffic=TOT_TRAFFIC, w_conv=W_CONV, w_price=W_PRICE,
    stockout_90d=TOT_STOCKOUT, transfer_90d=TOT_TRANSFER, dispute_90d=TOT_DISPUTE,
    sub_idx=SUB_IDX, n_cands=len(CANDS),
    eval=[{k:e[k] for k in ['code','name','dom','vol','ext','s1','s2','s3','s4','score',
                            'val','cover','cplx','days','fails']} for e in EVAL],
    ranked=[e['code'] for e in RANKED],
    selected=SELECTED, out_quota=OUT_QUOTA, gatefail=GATEFAIL,
    topic_vols={t[0]:t[3]+t[4] for t in TOPICS},
    cand_topics={c[0]:c[6] for c in CANDS},
    n_req=N_REQ, model=dict(weights=W,s1_cap=S1_CAP,s2_cap=S2_CAP_WAN,
        score_gate=SCORE_GATE,val_gate=VAL_GATE,store_gate=STORE_GATE,quota=QUOTA),
)
json.dump(stats, open(os.path.join(TMP,'stats.json'),'w'), ensure_ascii=False, indent=1, default=str)
print('stats.json written')
for e in EVAL:
    print(f"  {e['code']} {e['name']}: vol={e['vol']} ext={e['ext']} "
          f"S1={e['s1']} S2={e['s2']} S3={e['s3']} S4={e['s4']} score={e['score']} fails={e.get('fails')}")
print('selected:',SELECTED,'out_quota:',OUT_QUOTA)
