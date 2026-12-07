#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7705057698786545444 · 消费者与数据合规工作流/核验用户授权状态（广告受众上传授权）
生成：
  attachments/附件01_广告受众候选清单.xlsx（150条）
  attachments/附件02_用户授权与同意台账.xlsx（150条）
  attachments/附件03_删除请求与特殊标记.xlsx（16条）
  attachments/附件04_广告受众上传规则.xlsx（AD-RULE-001~008）
  attachments/附件05_广告平台受众规格与上传计划.xlsx（2表）
  deliverables/广告受众上传授权核验报告.xlsx
  tmp/derived.json
基准日：2025-11-01；双11大促11-08启动，受众上传计划11-05前完成
"""
import json, hashlib
from pathlib import Path
from datetime import date, timedelta
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from collections import Counter

ROOT = Path('/Users/pray/project/xpert/answers/7705057698786545444')
ATT = ROOT/'attachments'; DEL = ROOT/'deliverables'; TMP = ROOT/'tmp'
for d in (ATT,DEL,TMP): d.mkdir(parents=True, exist_ok=True)
BASE=date(2025,11,1)
CUTOFF36=date(2022,11,1)   # 同意>36个月→不可上传+复核

def sha(s): return hashlib.sha256(s.encode()).hexdigest()
def d(s): y,m,dd=map(int,s.split('-')); return date(y,m,dd)
def iso(x): return x.isoformat()

# ================= 场景定义 =================
# (code, count, consent, version, method, country_pool, hash_mode, special)
TT_OK=['US','GB','DE','FR','IT','ES','NL','CA','AU','JP','KR','SG','MY','TH','VN','PH','ID']
EEA_UK=['DE','FR','IT','ES','NL','GB','UK','AT','BE','SE','DK','FI','PL','PT','IE','CZ','GR','HU','RO','BG','HR','SK','SI','EE','LV','LT','LU','NO']
SCEN=[
 ('S01',61,'同意','v2025.03','注册勾选/隐私政策更新',TT_OK,'valid',None),
 ('B01',12,'已撤回','v2025.03','注册勾选',None,'valid','withdrawn'),
 ('B02', 8,'同意','v2025.03','注册勾选',None,'valid','dsr_delete'),
 ('B03', 6,'同意','v2025.03','注册勾选',None,'valid','minor'),
 ('B04',15,'未记录','—','—',None,'valid','no_consent'),
 ('B05',10,'同意','v2024.01','注册勾选',None,'valid','old_ver'),
 ('B06', 6,'同意','v2025.03','注册勾选',None,'valid','stale'),
 ('B07', 9,'同意','v2025.03','注册勾选',TT_OK,'bad_email',None),
 ('B08', 8,'同意','v2025.03','手机号授权',TT_OK,'no_email',None),
 ('B09', 8,'合法利益','v2025.03','合法利益评估（DPA条款）',['DE','FR','IT','ES','NL','GB'],'valid','li_basis'),
 ('B10', 7,'同意','v2025.03','注册勾选',['MX','BR','AR','CL','CO'],'valid','tt_region'),
]
assert sum(s[1] for s in SCEN)==150
MIX=['US','US','US','US','DE','UK','FR','MX','CA','AU','GB','NL']
SEG=['高价值客户','再营销池','新品种子受众','流失唤醒池','大促蓄水池']
SRC=['Shopify独立站','Amazon US','TikTok Shop','线下门店','Mercado Libre','天猫国际']
BAD_EH=['HASH_PENDING','a1b2c3d4','NULL','ERROR_SYNC','pending_review','a1b2c3d4','HASH_PENDING','NULL','ERROR_SYNC']

records=[]; consents={}; flags={}; idx=0
for code,cnt,cs,ver,meth,pool,hmode,special in SCEN:
    for i in range(cnt):
        idx+=1
        aid=f'AUD-{idx:03d}'
        email=f'user{idx:03d}@' + ('gmail.com' if idx%3 else 'outlook.com' if idx%3==1 else 'yahoo.com')
        phone=f'+86{13800000000+idx*137%90000000:08d}'[:13]
        eh=sha(email.strip().lower()); ph=sha(phone)
        if hmode=='bad_email':
            eh=BAD_EH[i]
            if i in (2,6): eh=email          # 2条明文邮箱=哈希规范违规+PII泄露风险
        elif hmode=='no_email': eh='—'
        country=(pool or MIX)[(idx*7)%len(pool or MIX)]
        last_p=(date(2024,11,1)+timedelta(days=(idx*13)%335)).isoformat()
        records.append(dict(aid=aid,email=email,eh=eh,ph=ph,country=country,
            src=SRC[idx%len(SRC)],seg=SEG[idx%len(SEG)],last_p=last_p,code=code))
        # 同意台账
        if cs=='未记录':
            consents[aid]=dict(aid=aid,cs='未记录',ver='—',cd='—',meth='—',wd='—',exempt='—',note='')
        else:
            if cs=='已撤回':
                cd=(date(2024,3,1)+timedelta(days=(idx*17)%500)).isoformat()
                wd=(d(cd)+timedelta(days=90+(idx*9)%300)).isoformat()
            elif code=='B06':
                cd=(date(2021,6,1)+timedelta(days=(idx*11)%400)).isoformat(); wd='—'
            elif code=='B05':
                cd=(date(2024,5,1)+timedelta(days=(idx*13)%300)).isoformat(); wd='—'
            else:
                cd=(date(2024,6,1)+timedelta(days=(idx*19)%400)).isoformat(); wd='—'
            note='EEA/UK用户，依据GDPR第6(1)(f）条合法利益' if code=='B09' else ''
            if code=='B08': meth='手机号授权（未采集邮箱）'
            consents[aid]=dict(aid=aid,cs=cs,ver=ver,cd=cd,meth=meth,wd=wd,
                exempt='否' if code=='B05' else '—',note=note)
        # 特殊标记
        if special=='dsr_delete':
            flags[aid]=dict(t='删除请求',src='DSR工单系统',dt=(date(2025,9,1)+timedelta(days=i*6)).isoformat(),
                st=['已受理','处理中','已完成'][i%3],note='用户行使删除权，受众数据须移除')
        elif special=='minor':
            flags[aid]=dict(t='未成年标记',src='CRM未成年保护标签',dt=(date(2025,8,15)+timedelta(days=i*5)).isoformat(),
                st='生效中',note='账户主体为未成年人，禁止上传广告平台')
        elif special=='withdrawn' and i<2:
            flags[aid]=dict(t='法务冻结',src='法务部',dt='2025-10-20',st='生效中',note='涉诉保全，冻结一切对外数据传输')

print('records:',len(records),'consents:',len(consents),'flags:',len(flags))

# ================= 判定逻辑 =================
TT_SUPPORTED=set(TT_OK)
PLATS=['Meta','Google','TikTok']

def judge(rec):
    aid=rec['aid']; c=consents[aid]; flag=flags.get(aid)
    plat={p:'不可传' for p in PLATS}; reasons=[]; drops=[]; risk='低'; note=''
    blocked=False
    # 1) 附件03特殊标记（最高优先）
    if flag:
        blocked=True; risk='高'
        reasons.append(f"命中附件03「{flag['t']}」（{flag['st']}）→全平台禁止（AD-RULE-003）")
    # 2) 同意状态
    cs=c['cs']
    if not blocked:
        if cs=='已撤回':
            blocked=True; risk='高'; reasons.append(f"广告个性化同意已撤回（{c['wd']}）→全平台禁止（AD-RULE-002/003）")
        elif cs=='拒绝':
            blocked=True; risk='高'; reasons.append('用户拒绝广告个性化→全平台禁止（AD-RULE-002）')
        elif cs=='未记录':
            blocked=True; risk='中'; reasons.append('无广告个性化同意记录→全平台禁止（AD-RULE-002）')
        elif cs=='同意':
            if c['ver']!='v2025.03' and c['exempt']!='是':
                blocked=True; risk='中'
                reasons.append('同意版本v2024.01未获法务豁免→全平台禁止（AD-RULE-007）')
                note='需法务复核版本豁免'
            elif d(c['cd'])<CUTOFF36:
                blocked=True; risk='中'
                reasons.append(f"同意时间{c['cd']}距基准日>36个月→全平台禁止（AD-RULE-007）")
                note='需复核同意时效'
        # cs=='合法利益' 不阻断，进入平台级判定
    # 3) hash字段有效性
    eh_ok = len(rec['eh'])==64 and all(ch in '0123456789abcdef' for ch in rec['eh'])
    ph_ok = len(rec['ph'])==64 and all(ch in '0123456789abcdef' for ch in rec['ph'])
    if not eh_ok:
        drops.append('email_hash')
        if rec['eh']=='—':
            reasons.append('email_hash未采集（AD-RULE-004/005）')
        else:
            reasons.append('email_hash缺失/非法（AD-RULE-004）' + ('，明文PII违规' if '@' in rec['eh'] else ''))
    if not ph_ok:
        drops.append('phone_hash')
        reasons.append('phone_hash缺失/非法（AD-RULE-004）')
    # 4) 平台级判定
    if not blocked:
        has_any = eh_ok or ph_ok
        if cs=='同意':
            # Meta
            if has_any: plat['Meta']='可传'
            else: reasons.append('无合法hash字段→Meta不可传（AD-RULE-005）')
            # Google 需email hash
            if eh_ok: plat['Google']='可传'
            else: reasons.append('Google需合法email_hash→不可传（AD-RULE-005）')
            # TikTok 需hash+支持国家
            if has_any and rec['country'] in TT_SUPPORTED: plat['TikTok']='可传'
            elif not has_any: reasons.append('无合法hash字段→TikTok不可传（AD-RULE-005）')
            else:
                reasons.append(f"TikTok受众不支持{rec['country']}→不可传（AD-RULE-006）")
                if risk=='低': risk='低'
        elif cs=='合法利益':
            # EEA/UK：Meta需明确同意
            reasons.append('EEA/UK用户以合法利益为依据→Meta需明确同意不可传（AD-RULE-002）')
            if eh_ok: plat['Google']='可传'
            else: reasons.append('Google需合法email_hash→不可传（AD-RULE-005）')
            if (eh_ok or ph_ok) and rec['country'] in TT_SUPPORTED: plat['TikTok']='可传'
            else: reasons.append('TikTok需合法hash+支持国家→不可传（AD-RULE-005/006）')
            risk='中'; note='合法利益依据边界，建议法务确认'
    else:
        for p in PLATS: plat[p]='不可传'
    # 风险兜底：字段缺陷/非结构性部分平台 → 中（国家限制属结构性覆盖问题，不升风险）
    structural_only = all('不支持' in r_ for r_ in reasons) and any(plat[p]=='不可传' for p in PLATS) and not drops and risk=='低'
    if risk=='低' and not structural_only and (drops or any(plat[p]=='不可传' for p in PLATS)):
        risk='中'
    # 组合平台串
    ok=[p for p in PLATS if plat[p]=='可传']
    pset='无可传平台' if not ok else '+'.join(ok)
    # 主依据（简明）
    if blocked:
        main='；'.join(reasons[:2])
    else:
        main='；'.join(reasons) if reasons else '同意有效+hash合法→全平台可传'
    return dict(aid=aid,plat=plat,pset=pset,drops='、'.join(drops) or '—',
        risk=risk,note=note or '—',why=main)

results=[judge(r) for r in records]
print('pset:',Counter(r['pset'] for r in results))
print('plat Meta:',Counter(r['plat']['Meta'] for r in results))
print('plat Google:',Counter(r['plat']['Google'] for r in results))
print('plat TikTok:',Counter(r['plat']['TikTok'] for r in results))
print('risk:',Counter(r['risk'] for r in results))
print('drops:',Counter(r['drops'] for r in results))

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

# 附件01 受众候选清单
wb=openpyxl.Workbook(); ws=wb.active; ws.title='受众候选清单'
hdr=['受众ID','email_sha256','phone_sha256','国家/地区','客户来源渠道','受众分层','最近购买日期','入池批次']
rows=[[r['aid'],r['eh'],r['ph'],r['country'],r['src'],r['seg'],r['last_p'],'POOL-2025Q4'] for r in records]
style_sheet(ws,hdr,rows,'棉朵BloomBaby · 消费者与数据合规工作流 · 附件01 广告受众候选清单（150条，基准日2025-11-01）',
 notes=['口径说明：①本表为拟上传Meta/Google/TikTok广告平台的受众候选全集，核验分母=150；②email_sha256/phone_sha256应为SHA256小写64位hex；③email_sha256出现明文邮箱/短哈希/HASH_PENDING等非标值属数据质量缺陷（AD-RULE-004）；④受众ID与附件02同意台账、附件03特殊标记一一对应。'],
 widths=[10,68,68,10,14,14,12,12])
wb.save(ATT/'附件01_广告受众候选清单.xlsx')

# 附件02 同意台账
wb=openpyxl.Workbook(); ws=wb.active; ws.title='授权与同意台账'
hdr=['受众ID','广告个性化同意','同意版本','同意时间','同意方式','撤回时间','法务豁免','备注']
rows=[[c['aid'],c['cs'],c['ver'],c['cd'],c['meth'],c['wd'] if c['wd']!='—' else '—',c['exempt'],c['note'] or '—'] for c in consents.values()]
style_sheet(ws,hdr,rows,'棉朵BloomBaby · 消费者与数据合规工作流 · 附件02 用户授权与同意台账（150条，基准日2025-11-01）',
 notes=['口径说明：①同意枚举：同意/合法利益/已撤回/未记录；②「合法利益」仅适用EEA/UK用户且仅Google/TikTok可用（AD-RULE-002）；③同意版本有效值=v2025.03，v2024.01须法务豁免否则不可上传（AD-RULE-007）；④同意时间>36个月（早于2022-11-01）不可上传并复核（AD-RULE-007）。'],
 widths=[10,14,12,12,26,12,10,40])
wb.save(ATT/'附件02_用户授权与同意台账.xlsx')

# 附件03 特殊标记
wb=openpyxl.Workbook(); ws=wb.active; ws.title='删除请求与特殊标记'
hdr=['标记ID','受众ID','标记类型','触发来源','标记日期','状态','备注']
rows=[[f'FLG-{i+1:03d}',aid,f['t'],f['src'],f['dt'],f['st'],f['note']] for i,(aid,f) in enumerate(sorted(flags.items(),key=lambda x:x[0]))]
style_sheet(ws,hdr,rows,'棉朵BloomBaby · 消费者与数据合规工作流 · 附件03 删除请求与特殊标记（16条，基准日2025-11-01）',
 notes=['口径说明：①命中任一标记（删除请求/未成年标记/法务冻结）→全平台禁止上传（AD-RULE-003）；②删除请求状态为已受理/处理中/已完成均视为命中；③标记按受众ID关联附件01/02。'],
 widths=[10,10,12,16,12,10,44])
wb.save(ATT/'附件03_删除请求与特殊标记.xlsx')

# 附件04 规则
RULES=[
 ('AD-RULE-001','判定全集与分母','以附件01广告受众候选清单150条为核验全集与统计分母；附件02同意台账、附件03特殊标记、附件05平台规格为证据源；受众ID为跨表关联键'),
 ('AD-RULE-002','基础授权要求','可传前提：①广告个性化同意=同意且版本=v2025.03（或有法务豁免）且同意时间距基准日≤36个月；②EEA/UK用户可用「合法利益」但仅限Google/TikTok（Meta要求明确同意）；③已撤回/拒绝/未记录→全平台禁止'),
 ('AD-RULE-003','特殊标记优先','命中附件03任一标记（删除请求/未成年标记/法务冻结）→全平台禁止上传，优先级高于同意状态'),
 ('AD-RULE-004','哈希规范','email_sha256/phone_sha256须为SHA256小写64位hex；明文、短哈希、HASH_PENDING、NULL等非标值视为非法并从上传字段剔除；两字段均非法→整条记录剔除'),
 ('AD-RULE-005','平台字段要求','Meta=合法email_sha256或phone_sha256任一；Google=合法email_sha256必需（phone-only不可）；TikTok=合法phone_sha256或email_sha256任一'),
 ('AD-RULE-006','国家/地区限制','TikTok受众仅支持附件05支持列表国家；Meta/Google全球可传；不支持国家→TikTok判不可传'),
 ('AD-RULE-007','时效与版本复核','同意版本v2024.01未获法务豁免→全平台禁止并标记复核；同意时间早于2022-11-01（>36个月）→全平台禁止并标记复核'),
 ('AD-RULE-008','输出口径','每条输出：Meta/Google/TikTok三平台判定（可传/不可传）、可上传平台集、剔除字段、风险标记（低/中/高）、判定依据；统计分母=150，百分比须标分母；附件05上传计划须与授权结果做差异核对'),
]
wb=openpyxl.Workbook(); ws=wb.active; ws.title='上传规则'
hdr=['规则编号','规则名称','规则内容']
rows=[[r[0],r[1],r[2]] for r in RULES]
style_sheet(ws,hdr,rows,'棉朵BloomBaby · 消费者与数据合规工作流 · 附件04 广告受众上传规则（AD-RULE-001~008，双11前上传核验）',
 notes=['口径说明：本规则为受众上传授权核验唯一依据；核验基准日2025-11-01，上传计划截止2025-11-05。'],widths=[12,20,120])
wb.save(ATT/'附件04_广告受众上传规则.xlsx')

# 附件05 规格+计划（双sheet）
wb=openpyxl.Workbook()
ws=wb.active; ws.title='平台受众规格'
hdr=['广告平台','产品形态','必需字段','EEA/UK依据要求','国家/地区支持']
rows=[
 ['Meta','Customer Match','email_sha256或phone_sha256任一（SHA256小写64位hex）','须明确广告同意，「合法利益」不适用','全球'],
 ['Google','Customer Match','email_sha256必需；phone_sha256可选增强','「合法利益」可（依赖平台DPA条款）','全球'],
 ['TikTok','Custom Audience','phone_sha256或email_sha256任一','「合法利益」可（依赖平台DPA条款）','支持列表：US/GB/DE/FR/IT/ES/NL/CA/AU/JP/KR/SG/MY/TH/VN/PH/ID；MX/BR/AR/CL/CO等不支持'],
]
style_sheet(ws,hdr,rows,'棉朵BloomBaby · 消费者与数据合规工作流 · 附件05 广告平台受众规格（基准日2025-11-01）',
 notes=['口径说明：①字段要求与国家支持为平台侧硬性规格，叠加AD-RULE-002~007执行；②TikTok支持列表以本表为准，未列出国家一律判不可传。'],
 widths=[10,18,52,40,60])
ws2=wb.create_sheet('上传批次计划')
hdr2=['批次ID','广告平台','计划上传条数','计划上传日期','计划受众分层','备注']
rows2=[
 ['JOB-META-01','Meta Customer Match',95,'2025-11-05','高价值客户+再营销池','双11再营销种子'],
 ['JOB-GOOG-01','Google Customer Match',82,'2025-11-05','高价值客户+新品种子','品牌词防守+再营销'],
 ['JOB-TIKTOK-01','TikTok Custom Audience',92,'2025-11-06','流失唤醒池+大促蓄水池','达人直播引流受众'],
]
style_sheet(ws2,hdr2,rows2,'棉朵BloomBaby · 消费者与数据合规工作流 · 附件05 广告受众上传批次计划（双11前，基准日2025-11-01）',
 notes=['口径说明：①计划条数为市场部申报数，未经授权核验；②实际可传条数以核验报告为准，差异须在核验报告中说明。'],
 widths=[14,22,12,12,30,24])
wb.save(ATT/'附件05_广告平台受众规格与上传计划.xlsx')

# ================= 交付物 =================
wb=openpyxl.Workbook()
ws=wb.active; ws.title='核验总表'
hdr=['受众ID','国家/地区','受众分层','同意状态','同意版本','同意时间','Meta判定','Google判定','TikTok判定','可上传平台集','剔除字段','风险标记','判定依据','异常说明']
cons_by_id={c['aid']:c for c in consents.values()}
rows=[[r['aid'],next(x['country'] for x in records if x['aid']==r['aid']),next(x['seg'] for x in records if x['aid']==r['aid']),
    cons_by_id[r['aid']]['cs'],cons_by_id[r['aid']]['ver'],cons_by_id[r['aid']]['cd'],
    r['plat']['Meta'],r['plat']['Google'],r['plat']['TikTok'],r['pset'],r['drops'],r['risk'],r['why'],r['note']]
    for r in results]
style_sheet(ws,hdr,rows,'棉朵BloomBaby · 消费者与数据合规工作流 · 广告受众上传授权核验报告 · 核验总表（150条，基准日2025-11-01）',
 notes=['口径说明：①判定依据引AD-RULE编号；②可上传平台集=Meta/Google/TikTok可传子集；③剔除字段=email_hash/phone_hash非法字段；④风险：高=禁止类（撤回/删除/未成年/冻结）、中=边界类（无记录/旧版/过期/哈希缺陷/字段不全/合法利益）、低=正常；⑤分母=150。'],
 widths=[10,10,14,10,10,12,8,8,8,26,16,9,70,26])

ws2=wb.create_sheet('分组统计')
N=150
cnt_pset=Counter(r['pset'] for r in results)
cnt_plat={p:Counter(r['plat'][p] for r in results) for p in PLATS}
cnt_risk=Counter(r['risk'] for r in results)
cnt_drop=Counter()
for r in results:
    for f_ in r['drops'].split('、'):
        if f_!='—': cnt_drop[f_]+=1
rows2=[
 ['受众候选总数',N,'','AD-RULE-001'],
 ['全平台可传（Meta+Google+TikTok）',cnt_pset['Meta+Google+TikTok'],f"{cnt_pset['Meta+Google+TikTok']}/{N}={cnt_pset['Meta+Google+TikTok']/N*100:.1f}%",'AD-RULE-002/004/005'],
 ['部分平台可传',sum(v for k,v in cnt_pset.items() if k not in ('Meta+Google+TikTok','无可传平台')),f"{sum(v for k,v in cnt_pset.items() if k not in ('Meta+Google+TikTok','无可传平台'))}/{N}={sum(v for k,v in cnt_pset.items() if k not in ('Meta+Google+TikTok','无可传平台'))/N*100:.1f}%",'AD-RULE-004/005/006'],
 ['全平台不可传',cnt_pset['无可传平台'],f"{cnt_pset['无可传平台']}/{N}={cnt_pset['无可传平台']/N*100:.1f}%",'AD-RULE-002/003/007'],
 ['平台维度-Meta可传',cnt_plat['Meta']['可传'],f"{cnt_plat['Meta']['可传']}/{N}={cnt_plat['Meta']['可传']/N*100:.1f}%",'AD-RULE-005'],
 ['平台维度-Google可传',cnt_plat['Google']['可传'],f"{cnt_plat['Google']['可传']}/{N}={cnt_plat['Google']['可传']/N*100:.1f}%",'AD-RULE-005'],
 ['平台维度-TikTok可传',cnt_plat['TikTok']['可传'],f"{cnt_plat['TikTok']['可传']}/{N}={cnt_plat['TikTok']['可传']/N*100:.1f}%",'AD-RULE-005/006'],
 ['平台维度-Meta不可传',cnt_plat['Meta']['不可传'],f"{cnt_plat['Meta']['不可传']}/{N}={cnt_plat['Meta']['不可传']/N*100:.1f}%",'AD-RULE-002/005'],
 ['平台维度-Google不可传',cnt_plat['Google']['不可传'],f"{cnt_plat['Google']['不可传']}/{N}={cnt_plat['Google']['不可传']/N*100:.1f}%",'AD-RULE-005'],
 ['平台维度-TikTok不可传',cnt_plat['TikTok']['不可传'],f"{cnt_plat['TikTok']['不可传']}/{N}={cnt_plat['TikTok']['不可传']/N*100:.1f}%",'AD-RULE-005/006'],
 ['风险-高（禁止类）',cnt_risk['高'],f"{cnt_risk['高']}/{N}={cnt_risk['高']/N*100:.1f}%",'AD-RULE-002/003'],
 ['风险-中（边界类）',cnt_risk['中'],f"{cnt_risk['中']}/{N}={cnt_risk['中']/N*100:.1f}%",'AD-RULE-004/005/006/007'],
 ['风险-低（正常可传）',cnt_risk['低'],f"{cnt_risk['低']}/{N}={cnt_risk['低']/N*100:.1f}%",'AD-RULE-008'],
 ['email_hash剔除字段',cnt_drop.get('email_hash',0),f"{cnt_drop.get('email_hash',0)}/{N}={cnt_drop.get('email_hash',0)/N*100:.1f}%",'AD-RULE-004'],
 ['phone_hash剔除字段',cnt_drop.get('phone_hash',0),f"{cnt_drop.get('phone_hash',0)}/{N}={cnt_drop.get('phone_hash',0)/N*100:.1f}%",'AD-RULE-004'],
 ['复核标记（旧版/时效）',sum(1 for r in results if '复核' in r['note']),f"{sum(1 for r in results if '复核' in r['note'])}/{N}={sum(1 for r in results if '复核' in r['note'])/N*100:.1f}%",'AD-RULE-007'],
]
style_sheet(ws2,['统计项','数值','占比（分母=150）','规则依据'],rows2,
 '棉朵BloomBaby · 消费者与数据合规工作流 · 广告受众上传授权核验报告 · 分组统计（基准日2025-11-01）',widths=[40,10,44,20])

ws3=wb.create_sheet('上传计划差异')
plan={'Meta':95,'Google':82,'TikTok':92}
auth={p:cnt_plat[p]['可传'] for p in PLATS}
rows3=[['批次ID','广告平台','计划上传条数','授权可传条数','差异（计划-授权）','差异说明'],
 ['JOB-META-01','Meta Customer Match',95,auth['Meta'],95-auth['Meta'],'计划数含未授权/待剔除记录，须按核验结果裁剪'],
 ['JOB-GOOG-01','Google Customer Match',82,auth['Google'],82-auth['Google'],'计划数含email_hash缺失记录，Google需email→裁剪'],
 ['JOB-TIKTOK-01','TikTok Custom Audience',92,auth['TikTok'],92-auth['TikTok'],'计划数含MX/BR等不支持国家及未授权记录→裁剪'],
 ['合计','—',sum(plan.values()),sum(auth.values()),sum(plan.values())-sum(auth.values()),'全部批次须以核验报告可传清单为准重新生成上传文件']]
style_sheet(ws3,rows3[0],rows3[1:],'棉朵BloomBaby · 消费者与数据合规工作流 · 广告受众上传授权核验报告 · 上传计划差异核对（基准日2025-11-01）',
 notes=['口径说明：①计划条数来自附件05上传批次计划；②授权可传条数=核验总表对应平台「可传」计数；③差异=计划-授权，正数表示计划超授权须裁剪。'],
 widths=[14,22,14,16,20,60])

ws4=wb.create_sheet('异常与清理清单')
rows4=[]
for r in results:
    rec=next(x for x in records if x['aid']==r['aid'])
    if r['pset']=='无可传平台':
        typ='禁止上传'
    elif r['pset']!='Meta+Google+TikTok':
        typ='部分平台-字段剔除' if 'email_hash' in r['drops'] or 'phone_hash' in r['drops'] else ('部分平台-国家限制' if 'TikTok受众不支持' in r['why'] else '部分平台-依据边界')
    else:
        continue
    rows4.append([r['aid'],rec['country'],r['pset'],typ,r['risk'],r['why'],r['note']])
style_sheet(ws4,['受众ID','国家/地区','可上传平台集','异常类型','风险标记','判定依据','异常说明'],rows4,
 '棉朵BloomBaby · 消费者与数据合规工作流 · 广告受众上传授权核验报告 · 异常与清理清单（基准日2025-11-01）',
 notes=['口径说明：①禁止上传=全平台不可传（撤回/拒绝/未记录/旧版/过期/特殊标记）；②部分平台=可传平台集不完整，上传文件须按平台分别裁剪；③复核标记对象移交法务/CRM跟进。'],
 widths=[10,10,26,20,9,70,26])

ws5=wb.create_sheet('口径说明')
rows5=[
 ['1','判定全集','附件01受众候选清单150条为唯一分母；同意台账/特殊标记/平台规格为证据源（AD-RULE-001）'],
 ['2','授权优先级','特殊标记>同意状态>平台规格；命中附件03任一标记全平台禁止（AD-RULE-003）'],
 ['3','哈希口径','SHA256小写64位hex为有效；明文/短哈希/HASH_PENDING/NULL剔除字段；双字段皆非法整条剔除（AD-RULE-004）'],
 ['4','平台差异','Meta任一hash；Google必需email_hash；TikTok任一hash+支持国家；EEA/UK合法利益仅Google/TikTok（AD-RULE-005/006）'],
 ['5','时效口径','版本v2024.01未豁免或同意>36个月（<2022-11-01）→禁止+复核（AD-RULE-007）'],
 ['6','百分比分母','全部占比分母=150；平台维度分母同为150（每平台可传/不可传互补）'],
 ['7','计划差异','附件05计划条数未经授权核验，差异=计划-授权可传，须裁剪后方可上传（AD-RULE-008）'],
]
style_sheet(ws5,['序号','口径项','说明'],rows5,'棉朵BloomBaby · 消费者与数据合规工作流 · 广告受众上传授权核验报告 · 口径说明（基准日2025-11-01）',widths=[6,14,110])
wb.save(DEL/'广告受众上传授权核验报告.xlsx')

# ================= derived.json =================
derived=dict(
 n=N, pset=dict(cnt_pset),
 plat={p:{'可传':cnt_plat[p]['可传'],'不可传':cnt_plat[p]['不可传']} for p in PLATS},
 risk=dict(cnt_risk), drop=dict(cnt_drop),
 review=sum(1 for r in results if '复核' in r['note']),
 plan=plan, auth=auth,
 code_cnt=dict(Counter(r['code'] for r in records)),
 why=dict(Counter(r['why'] for r in results)),
 final_list=[[r['aid'],r['pset'],r['risk'],r['note'] if r['note']!='—' else ''] for r in results if r['pset']!='Meta+Google+TikTok'],
)
json.dump(derived, open(TMP/'derived.json','w'), ensure_ascii=False, indent=1)
print('done')
