#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7705057576291553067 · 消费者与数据合规工作流/核验用户授权状态（营销触达授权）
生成：
  attachments/附件01_Shopify客户主数据导出.xlsx（120客户）
  attachments/附件02_Klaviyo订阅状态导出.xlsx（115 profile）
  attachments/附件03_Twilio_SMS同意记录.xlsx（48条）
  attachments/附件04_营销触达授权规则.xlsx（MK-RULE-001~008）
  attachments/附件05_退订与投诉记录.xlsx（18条）
  deliverables/营销触达授权状态核验报告.xlsx
  tmp/derived.json
基准日：2025-11-01；双11大促11-08启动
"""
import json, hashlib
from pathlib import Path
from datetime import date, timedelta
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from collections import Counter

ROOT = Path('/Users/pray/project/xpert/answers/7705057576291553067')
ATT = ROOT/'attachments'; DEL = ROOT/'deliverables'; TMP = ROOT/'tmp'
for d in (ATT,DEL,TMP): d.mkdir(parents=True, exist_ok=True)
BASE=date(2025,11,1)

# ================= 场景定义（每个Shopify客户分配一个场景码） =================
# 场景码 → (数量, 邮件订阅状态, Shopify邮件标签, Shopify短信标签, Twilio同意, 特殊)
SCEN = [
 ('A01',22,'subscribed','接受邮件','接受短信','valid',None),      # 双渠道授权
 ('A02',24,'subscribed','接受邮件','不接受','none',None),        # 仅邮件
 ('A03', 8,'unsubscribed','接受邮件','接受短信','valid',None),   # 仅SMS（邮件已退订）
 ('B01',14,'unsubscribed','接受邮件','不接受','none',None),      # Klaviyo退订
 ('B02', 8,'subscribed','不接受','不接受','none','conflict'),    # 冲突：Klaviyo订阅但Shopify拒绝
 ('B03', 9,'suppressed','接受邮件','接受短信','withdrawn','suppressed'), # 抑制/投诉
 ('B04',11,None,'接受邮件','不接受',None,'no_profile'),          # 无Klaviyo profile
 ('B05', 5,'subscribed','接受邮件','接受短信','withdrawn','sms_withdrawn'), # SMS已撤回
 ('B06', 4,'subscribed','接受邮件','接受短信','valid','stale'),  # 同意>24月未互动→观察
 ('B07',15,'never','接受邮件','不接受','none',None),             # 从未订阅
]
assert sum(s[1] for s in SCEN)==120
COUNTRIES=['US','US','US','US','US','US','DE','DE','FR','UK','UK','MX','MX','CA','AU']

def d(s): y,m,dd=map(int,s.split('-')); return date(y,m,dd)

# 生成120客户
customers=[]; idx=0
for code,cnt,mk_stat,mk_tag,sms_tag,tstat,special in SCEN:
    for i in range(cnt):
        idx+=1
        cid=f'C{idx:03d}'
        email=f'user{idx:03d}@' + ('gmail.com' if idx%3 else 'outlook.com' if idx%3==1 else 'yahoo.com')
        country=COUNTRIES[idx%len(COUNTRIES)]
        # 注册时间 2024-01~2025-10
        reg=date(2024,1,1)+timedelta(days=(idx*37)%640)
        orders=(idx*7)%12
        last_order=(reg+timedelta(days=30+(idx*11)%300)).isoformat() if orders else ''
        src=['独立站','Amazon US','TikTok Shop','门店','Mercado Libre'][idx%5]
        customers.append(dict(id=cid,email=email,country=country,reg=reg.isoformat(),
            orders=orders,last=last_order,src=src,mk_stat=mk_stat,mk_tag=mk_tag,
            sms_tag=sms_tag,tstat=tstat,special=special,code=code))

# Klaviyo profiles：有mk_stat的客户 + 6个孤儿
klaviyo=[]
for c in customers:
    if c['mk_stat']:
        sub_t = c['reg'] if c['mk_stat']!='never' else ''
        unsub_t = ''
        if c['mk_stat'] in ('unsubscribed','suppressed'):
            unsub_t=(d(c['reg'])+timedelta(days=60+(int(c['id'][1:])*13)%240)).isoformat()
        klaviyo.append(dict(pid='KP'+c['id'][1:],email=c['email'],status=c['mk_stat'],
            sub_t=sub_t,unsub_t=unsub_t,
            lists='Newsletter' if c['mk_stat'] in ('subscribed','unsubscribed') else 'Suppression',
            last_open=(d(c['reg'])+timedelta(days=90+(int(c['id'][1:])*17)%200)).isoformat() if c['mk_stat']=='subscribed' else ''))
# 孤儿profile（Klaviyo有订阅但Shopify无此客户）
for i in range(6):
    klaviyo.append(dict(pid=f'KP9{i+1:02d}',email=f'orphan{i+1}@protonmail.com',status='subscribed',
        sub_t='2025-08-15',unsub_t='',lists='Newsletter',last_open='2025-10-20'))
print('customers:',len(customers),'klaviyo:',len(klaviyo))

# Twilio SMS同意记录：有手机号的客户子集
twilio=[]; ti=0
for c in customers:
    has_sms = c['sms_tag']=='接受短信' or c['tstat'] in ('valid','withdrawn')
    if not has_sms: continue
    ti+=1
    phone_hash='ph_'+hashlib.md5(c['email'].encode()).hexdigest()[:10]
    consent_t=(d(c['reg'])+timedelta(days=14+(ti*7)%120)).isoformat()
    wd_t=''
    if c['tstat']=='withdrawn':
        wd_t=(d(consent_t)+timedelta(days=30+(ti*5)%90)).isoformat()
    elif c['special']=='sms_withdrawn':
        wd_t=(d(consent_t)+timedelta(days=20+(ti*3)%60)).isoformat()
    consent_t = '2023-06-15' if c['special']=='stale' else consent_t
    twilio.append(dict(rid=f'TW-{ti:03d}',ph=phone_hash,cid=c['id'],email=c['email'],
        status='withdrawn' if wd_t else ('valid' if c['tstat'] in ('valid','withdrawn') or c['sms_tag']=='接受短信' else 'none'),
        c_t=consent_t,w_t=wd_t,evid=f'EVID-TW-{ti:03d}',carrier=['Verizon','AT&T','T-Mobile'][ti%3]))
print('twilio:',len(twilio))

# 退订/投诉/抑制事件
supp=[]
si=0
for c in customers:
    if c['special']=='suppressed':
        si+=1
        supp.append(dict(eid=f'EV-{si:03d}',id=c['id'],email=c['email'],ch='邮件',
            typ=['硬退信','投诉','法律请求'][si%3],t=(d(c['reg'])+timedelta(days=100+(si*11)%150)).isoformat(),src='Klaviyo/邮箱系统'))
    if c['special']=='sms_withdrawn':
        si+=1
        supp.append(dict(eid=f'EV-{si:03d}',id=c['id'],email='',ch='短信',
            typ='STOP',t=(d(c['reg'])+timedelta(days=60+(si*7)%120)).isoformat(),src='Twilio'))
# 补充几条独立事件
for i,(ch,typ) in enumerate([('邮件','硬退信'),('邮件','投诉'),('短信','STOP'),('邮件','投诉')]):
    si+=1
    c=customers[(si*13)%120]
    supp.append(dict(eid=f'EV-{si:03d}',id=c['id'],email=c['email'] if ch=='邮件' else '',ch=ch,
        typ=typ,t='2025-10-15',src='Klaviyo/Twilio'))
print('supp events:',len(supp))

# ================= 判定逻辑（与规则一致） =================
KMAP={k['email']:k for k in klaviyo if not k['pid'].startswith('KP9')}
ORPH=[k for k in klaviyo if k['pid'].startswith('KP9')]
KBYID={t['cid']:t for t in twilio}
FULL_SUPP_TYPES={'投诉','法律请求'}
SUPP_SMS_IDS={s['id'] for s in supp if s['ch']=='短信' and s['typ']=='STOP'}

def judge(c):
    """返回 dict(email_v,email_why,sms_v,sms_why,final,risk,note)"""
    email=c['email']
    # ---- 邮件渠道抑制事件 ----
    ev_types=[s['typ'] for s in supp if s['email']==email and s['ch']=='邮件']
    full_supp=any(t in FULL_SUPP_TYPES for t in ev_types)   # 投诉/法律请求→全渠道
    # ---- 邮件判定 ----
    if ev_types:
        email_v='不可触达'; email_why='命中抑制名单（'+'、'.join(sorted(set(ev_types)))+'）'
    else:
        k=KMAP.get(email)
        if k is None:
            email_v,email_why='不可触达','无Klaviyo订阅记录（MK-RULE-006）'
        elif k['status']=='suppressed':
            email_v,email_why='不可触达','Klaviyo状态=suppressed'
        elif k['status']=='unsubscribed' or k['unsub_t']:
            email_v,email_why='不可触达','Klaviyo已退订（'+(k['unsub_t'] or '')[:10]+'）'
        elif k['status']=='never':
            email_v,email_why='不可触达','从未订阅邮件'
        elif c['mk_tag']!='接受邮件':
            email_v,email_why='不可触达','状态冲突：Klaviyo已订阅但Shopify标签=不接受（最严口径MK-RULE-004）'
        else:
            email_v,email_why='可触达','Klaviyo订阅中+Shopify标签接受'
    # ---- 短信判定 ----
    sms_ev=[s for s in supp if s['id']==c['id'] and s['ch']=='短信']
    sms_full=full_supp or any(s['typ'] in FULL_SUPP_TYPES for s in sms_ev)
    sms_stop=c['id'] in SUPP_SMS_IDS or any(s['typ']=='STOP' for s in sms_ev)
    t=KBYID.get(c['id'])
    if sms_full:
        sms_v,sms_why='不可触达','命中全渠道抑制（投诉/法律请求）'
    elif sms_stop:
        sms_v,sms_why='不可触达','命中STOP抑制'
    elif t and t['w_t']:
        sms_v,sms_why='不可触达','SMS同意已撤回（'+t['w_t'][:10]+'）'
    elif t and t['status']=='valid':
        if c['sms_tag']=='接受短信':
            sms_v,sms_why='可触达','Twilio同意有效+Shopify标签接受'
        else:
            sms_v,sms_why='不可触达','状态冲突：Twilio同意有效但Shopify标签=不接受（最严口径MK-RULE-004）'
    else:
        sms_v,sms_why='不可触达','无SMS同意记录'
    # ---- 最终渠道 ----
    if full_supp or sms_full:
        final='无'; sms_v2='不可触达' if sms_v=='可触达' else sms_v
        if sms_v=='可触达': sms_v,sms_why=sms_v2,'命中全渠道抑制（投诉/法律请求）'
        email_v,email_why='不可触达','命中全渠道抑制（投诉/法律请求）'
    else:
        chans=[]
        if email_v=='可触达': chans.append('邮件')
        if sms_v=='可触达': chans.append('短信')
        final='邮件+短信' if len(chans)==2 else ('仅邮件' if chans==['邮件'] else ('仅短信' if chans==['短信'] else '无'))
    # ---- 风险 ----
    if ev_types or sms_ev or (t and t['w_t']):
        risk='高'
    elif '冲突' in email_why or '冲突' in sms_why or c['special']=='stale' or c['code']=='B04':
        risk='中'
    else:
        risk='低'
    note=''
    if c['special']=='stale':
        note='同意时间2023-06-15，距今>24个月且无近期互动记录，列入复核观察名单（MK-RULE-007）'
    return dict(cid=c['id'],email=c['email'],country=c['country'],code=c['code'],
        email_v=email_v,email_why=email_why,sms_v=sms_v,sms_why=sms_why,final=final,risk=risk,note=note)

results=[judge(c) for c in customers]
print('email:',Counter(r['email_v'] for r in results))
print('sms:',Counter(r['sms_v'] for r in results))
print('final:',Counter(r['final'] for r in results))
print('risk:',Counter(r['risk'] for r in results))
conflict=[r for r in results if '冲突' in (r['email_why']+r['sms_why'])]
supphit=[r for r in results if '抑制' in r['email_why'] or 'STOP' in r['sms_why']]
stale=[r for r in results if r['note']]
print('conflict:',len(conflict),'supp:',len(supphit),'stale:',len(stale))

# ================= 写附件 =================
HDR_FILL=PatternFill('solid',fgColor='1F4E78'); HDR_FONT=Font(bold=True,color='FFFFFF',size=10)
TITLE_FONT=Font(bold=True,size=13); NOTE_FONT=Font(italic=True,size=9,color='555555')
THIN=Border(*[Side(style='thin',color='BFBFBF')]*4); WRAP=Alignment(wrap_text=True,vertical='top')
def style_sheet(ws,headers,rows,title,notes=None,widths=None):
    r=1; ws.cell(r,1,title).font=TITLE_FONT; r+=1
    if notes:
        for n in notes: ws.cell(r,1,n).font=NOTE_FONT; r+=1
        r+=1
    for j,h in enumerate(headers,1):
        c=ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    r+=1
    for row in rows:
        for j,v in enumerate(row,1):
            c=ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
        r+=1
    if widths:
        for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    ws.freeze_panes='A4'

# 附件01 Shopify客户
wb=openpyxl.Workbook(); ws=wb.active; ws.title='客户主数据'
hdr=['客户ID','邮箱','国家/地区','注册时间','最近订单日期','累计订单数','客户来源','邮件营销标签','短信营销标签','邮箱验证状态']
rows=[[c['id'],c['email'],c['country'],c['reg'],c['last'] or '—',c['orders'],c['src'],c['mk_tag'],c['sms_tag'],'已验证' if c['orders']>0 else '未验证'] for c in customers]
style_sheet(ws,hdr,rows,'棉朵BloomBaby · 消费者与数据合规工作流 · 附件01 Shopify客户主数据导出（120户，基准日2025-11-01）',
 notes=['口径说明：①本表为独立站（Shopify美国站+欧洲站合并视图）客户全集，核验分母=120；②营销标签为Shopify customer metafield同步值，"接受邮件/短信"表示客户勾选订阅；③注册时间为账号创建时间；④Amazon/TikTok/Mercado Libre等平台买家不在本表（平台侧另有脱敏数据）。'],
 widths=[10,26,10,12,12,10,14,12,12,11])
wb.save(ATT/'附件01_Shopify客户主数据导出.xlsx')

# 附件02 Klaviyo
wb=openpyxl.Workbook(); ws=wb.active; ws.title='订阅状态'
hdr=['Profile ID','邮箱','订阅状态','订阅时间','取消订阅时间','所属List','最近打开时间']
rows=[[k['pid'],k['email'],k['status'],k['sub_t'] or '—',k['unsub_t'] or '—',k['lists'],k['last_open'] or '—'] for k in klaviyo]
style_sheet(ws,hdr,rows,'棉朵BloomBaby · 消费者与数据合规工作流 · 附件02 Klaviyo订阅状态导出（115个profile，基准日2025-11-01）',
 notes=['口径说明：①订阅状态枚举：subscribed/unsubscribed/never/suppressed；②suppressed=硬退信/投诉/法律请求抑制；③本表含6个在Shopify客户主数据中无对应记录的孤儿profile（KP901~906）；④订阅/取消时间为平台记录时间。'],
 widths=[10,26,14,12,14,14,14])
wb.save(ATT/'附件02_Klaviyo订阅状态导出.xlsx')

# 附件03 Twilio
wb=openpyxl.Workbook(); ws=wb.active; ws.title='SMS同意记录'
hdr=['记录ID','手机号（hash）','关联客户ID','同意状态','同意时间','撤回时间','证据ID','运营商']
rows=[[t['rid'],t['ph'],t['cid'],t['status'],t['c_t'],t['w_t'] or '—',t['evid'],t['carrier']] for t in twilio]
style_sheet(ws,hdr,rows,'棉朵BloomBaby · 消费者与数据合规工作流 · 附件03 Twilio SMS同意记录（48条，基准日2025-11-01）',
 notes=['口径说明：①同意状态枚举：valid=同意有效/withdrawn=已撤回/none=无同意；②撤回时间为空表示未撤回；③证据ID对应Twilio opt-in证据（关键词回复/双重确认记录）；④手机号hash脱敏。'],
 widths=[10,18,12,12,12,12,14,10])
wb.save(ATT/'附件03_Twilio_SMS同意记录.xlsx')

# 附件04 规则
RULES=[
 ('MK-RULE-001','判定对象与分母','以附件01 Shopify客户主数据120户为核验全集与统计分母；Klaviyo订阅状态与Twilio SMS同意记录为触达状态证据源；Klaviyo中无Shopify对应记录的profile不计入分母，列入孤儿清理清单'),
 ('MK-RULE-002','邮件可触达判定','同时满足：①Klaviyo订阅状态=subscribed且无取消订阅时间；②Shopify邮件营销标签=接受邮件；③未命中附件05邮件渠道抑制事件（硬退信/投诉/法律请求）；④非Klaviyo suppressed状态。任一不满足判不可触达'),
 ('MK-RULE-003','短信可触达判定','同时满足：①Twilio同意状态=valid且无撤回时间；②Shopify短信营销标签=接受短信；③未命中附件05短信渠道STOP事件。无Twilio记录或无关联客户ID判不可触达'),
 ('MK-RULE-004','冲突最严口径','Shopify营销标签与平台侧实际状态不一致时（如Klaviyo已订阅但Shopify标签=不接受，或Twilio同意有效但标签=不接受），按最不利于触达方口径判不可触达，并标记"状态冲突"'),
 ('MK-RULE-005','抑制优先','命中附件05抑制事件的渠道判不可触达；投诉/法律请求类事件全渠道抑制（邮件+短信均不可触达）；硬退信/STOP仅抑制对应渠道'),
 ('MK-RULE-006','缺失数据口径','Shopify客户无Klaviyo profile→邮件判不可触达（无订阅记录）；Klaviyo profile在Shopify无对应客户→不纳入触达判定，列入孤儿清理清单（建议核实来源后删除或补录）；Twilio记录关联客户ID在Shopify不存在→同样列入清理'),
 ('MK-RULE-007','同意时效复核','Twilio同意时间距基准日>24个月且无近期互动记录的，判定结论不变但标记"需复核"风险等级=中，列入复核观察名单'),
 ('MK-RULE-008','输出口径','每户输出：邮件判定（可触达/不可触达+依据）、短信判定（可触达/不可触达+依据）、最终可触达渠道（邮件+短信/仅邮件/仅短信/无）、风险标记（低/中/高）、异常说明；统计分母=Shopify客户120户，百分比须标分母'),
]
wb=openpyxl.Workbook(); ws=wb.active; ws.title='授权规则'
hdr=['规则编号','规则名称','规则内容']
rows=[[r[0],r[1],r[2]] for r in RULES]
style_sheet(ws,hdr,rows,'棉朵BloomBaby · 消费者与数据合规工作流 · 附件04 营销触达授权规则（MK-RULE-001~008，双11大促前核验）',
 notes=['口径说明：本规则为授权核验唯一依据；双11大促2025-11-08启动，核验基准日2025-11-01。'],widths=[12,20,120])
wb.save(ATT/'附件04_营销触达授权规则.xlsx')

# 附件05
wb=openpyxl.Workbook(); ws=wb.active; ws.title='退订与投诉'
hdr=['事件ID','客户ID','邮箱','渠道','事件类型','事件时间','来源系统','备注']
rows=[[s['eid'],s['id'],s['email'] or '—',s['ch'],s['typ'],s['t'],s['src'],''] for s in supp]
style_sheet(ws,hdr,rows,'棉朵BloomBaby · 消费者与数据合规工作流 · 附件05 退订与投诉/抑制事件记录（18条，基准日2025-11-01）',
 notes=['口径说明：①事件类型：硬退信/投诉/法律请求（邮件渠道）、STOP（短信渠道）；②投诉与法律请求触发全渠道抑制，硬退信/STOP仅抑制对应渠道（MK-RULE-005）；③事件时间为系统记录时间。'],
 widths=[10,10,26,8,12,12,14,10])
wb.save(ATT/'附件05_退订与投诉记录.xlsx')

# ================= 交付物 =================
wb=openpyxl.Workbook()
ws=wb.active; ws.title='核验总表'
hdr=['客户ID','邮箱','国家','邮件判定','邮件判定依据','短信判定','短信判定依据','最终可触达渠道','风险标记','异常说明']
rows=[[r['cid'],r['email'],r['country'],r['email_v'],r['email_why'],r['sms_v'],r['sms_why'],r['final'],r['risk'],r['note'] or '—'] for r in results]
style_sheet(ws,hdr,rows,'棉朵BloomBaby · 营销触达授权状态核验报告 · 核验总表（120户，基准日2025-11-01）',
 notes=['口径说明：①判定依据引规则编号；②最终可触达渠道=邮件+短信/仅邮件/仅短信/无；③风险标记：高=抑制/冲突未决、中=需复核或无记录边界、低=正常授权；④分母=Shopify客户120户。'],
 widths=[10,26,8,10,52,10,44,14,9,40])

ws2=wb.create_sheet('分组统计')
fe=Counter(r['email_v'] for r in results); fs=Counter(r['sms_v'] for r in results); ff=Counter(r['final'] for r in results)
fr=Counter(r['risk'] for r in results)
N=120
rows2=[
 ['核验客户总数',N,'','MK-RULE-001/008'],
 ['邮件可触达',fe['可触达'],f"{fe['可触达']}/{N}={fe['可触达']/N*100:.1f}%",'MK-RULE-002/004/005/006'],
 ['邮件不可触达',fe['不可触达'],f"{fe['不可触达']}/{N}={fe['不可触达']/N*100:.1f}%",'MK-RULE-002~006'],
 ['短信可触达',fs['可触达'],f"{fs['可触达']}/{N}={fs['可触达']/N*100:.1f}%",'MK-RULE-003/005'],
 ['短信不可触达',fs['不可触达'],f"{fs['不可触达']}/{N}={fs['不可触达']/N*100:.1f}%",'MK-RULE-003/005'],
 ['最终-邮件+短信',ff['邮件+短信'],f"{ff['邮件+短信']}/{N}={ff['邮件+短信']/N*100:.1f}%",'MK-RULE-008'],
 ['最终-仅邮件',ff['仅邮件'],f"{ff['仅邮件']}/{N}={ff['仅邮件']/N*100:.1f}%",'MK-RULE-008'],
 ['最终-仅短信',ff['仅短信'],f"{ff['仅短信']}/{N}={ff['仅短信']/N*100:.1f}%",'MK-RULE-008'],
 ['最终-无可触达渠道',ff['无'],f"{ff['无']}/{N}={ff['无']/N*100:.1f}%",'MK-RULE-008'],
 ['风险-高（抑制命中）',fr['高'],f"{fr['高']}/{N}={fr['高']/N*100:.1f}%",'MK-RULE-005'],
 ['风险-中（冲突/需复核/无记录）',fr['中'],f"{fr['中']}/{N}={fr['中']/N*100:.1f}%",'MK-RULE-004/006/007'],
 ['风险-低（正常授权）',fr['低'],f"{fr['低']}/{N}={fr['低']/N*100:.1f}%",'MK-RULE-008'],
 ['状态冲突标记',len(conflict),f"{len(conflict)}/{N}={len(conflict)/N*100:.1f}%",'MK-RULE-004'],
 ['抑制事件命中客户',len(supphit),f"{len(supphit)}/{N}={len(supphit)/N*100:.1f}%",'MK-RULE-005'],
 ['同意时效复核（>24月）',len(stale),f"{len(stale)}/{N}={len(stale)/N*100:.1f}%",'MK-RULE-007'],
 ['Klaviyo孤儿profile（清理）',len(ORPH),'不计入分母','MK-RULE-006'],
]
style_sheet(ws2,['统计项','数值','占比（分母=120）','规则依据'],rows2,
 '棉朵BloomBaby · 营销触达授权状态核验报告 · 分组统计（基准日2025-11-01）',widths=[40,10,44,20])

ws3=wb.create_sheet('异常与清理清单')
rows3=[]
for r in results:
    whys=r['email_why']+r['sms_why']
    if r['code'] in ('B02','B05') or '冲突' in whys or '抑制' in whys or '撤回' in r['sms_why'] or 'STOP' in r['sms_why'] or r['note']:
        tparts=[]
        if '冲突' in whys: tparts.append('状态冲突')
        if '抑制' in whys or '撤回' in r['sms_why'] or 'STOP' in r['sms_why']: tparts.append('抑制/撤回')
        if r['note']: tparts.append('时效复核')
        rows3.append([r['cid'],r['email'],r['code'],'；'.join(tparts) or '时效复核',
            r['email_v']+'/'+r['sms_v'],r['email_why']+'；'+r['sms_why'],'不可触达并标记',r['risk']])
for k in ORPH:
    rows3.append(['—',k['email'],'ORPH','孤儿profile','—','Klaviyo有订阅但Shopify无客户记录','不纳入触达判定，列入清理（核实来源后删除或补录）','中'])
style_sheet(ws3,['客户ID','邮箱','场景','异常类型','判定','依据','处置建议','风险'],rows3,
 '棉朵BloomBaby · 营销触达授权状态核验报告 · 异常与清理清单（基准日2025-11-01）',
 notes=['口径说明：异常类型=状态冲突/抑制撤回/时效复核/孤儿profile；处置建议按MK-RULE-004~007。'],
 widths=[10,26,8,12,16,60,40,8])

ws4=wb.create_sheet('口径说明')
rows4=[
 ['1','判定全集','Shopify客户120户为唯一分母；平台买家不在本次核验范围（MK-RULE-001）'],
 ['2','证据优先级','抑制事件>平台状态（Klaviyo/Twilio）>Shopify标签；冲突按最严口径判不可触达（MK-RULE-002~005）'],
 ['3','缺失口径','无Klaviyo profile→邮件不可触达；Klaviyo孤儿→清理不判定；无Twilio记录→短信不可触达（MK-RULE-006）'],
 ['4','时效口径','Twilio同意>24个月未互动→判定不变但标记需复核（MK-RULE-007）'],
 ['5','百分比分母','全部占比分母=120；孤儿profile单列不计入'],
 ['6','输出字段','每户=邮件判定+依据/短信判定+依据/最终渠道/风险/异常说明（MK-RULE-008）'],
]
style_sheet(ws4,['序号','口径项','说明'],rows4,'棉朵BloomBaby · 营销触达授权状态核验报告 · 口径说明（基准日2025-11-01）',widths=[6,14,110])
wb.save(DEL/'营销触达授权状态核验报告.xlsx')

# ================= derived.json =================
derived=dict(
 n=N,email=dict(fe),sms=dict(fs),final=dict(ff),risk=dict(fr),
 conflict=len(conflict),supp=len(supphit),stale=len(stale),orph=len(ORPH),
 code_cnt=dict(Counter(r['code'] for r in results)),
 email_why=dict(Counter(r['email_why'] for r in results if r['email_v']=='不可触达')),
 final_list=[[r['cid'],r['email'],r['final'],r['risk'],r['note'] or ''] for r in results if r['final']!='无'],
)
json.dump(derived,open(TMP/'derived.json','w'),ensure_ascii=False,indent=1)
print('done')
