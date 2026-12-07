#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037520256454436 收集供应商准入材料（P2 meta_hit=false）
# 场景：跨境供应商外文证照翻译公证+境内外证照对照收集。
# 全部关键派生数字由本脚本从逐项明细机械重算并断言，stats.json 留证。
import json
import math
import os
import sys
from collections import Counter, OrderedDict
from datetime import date, timedelta

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

BRAND = '棉朵BloomBaby'
KICKOFF = date(2025, 11, 3)
CUTOFF = date(2025, 12, 17)
COMMITTEE = date(2025, 12, 19)
FIRST_SHIPMENT = date(2026, 1, 30)
BUFFER_DAYS = 30
BUFFER_END = FIRST_SHIPMENT + timedelta(days=BUFFER_DAYS)
SEAL_FEE = 120
VERSION = 'V1.0'

D = date.fromisoformat
SUPPLIERS = OrderedDict([
    ('SUP-JP-001', dict(short='JP', supplier='桜守ベビーフーズ株式会社（SakuraMori Baby Foods）', country='日本', language='日语',
                        role='品牌方+生产工厂', category='婴幼儿辅食（果蔬泥/米粉）', regime='一般贸易进口食品',
                        domestic='GACC进口食品境外生产企业注册+进出口商备案+中文标签审核', path='Apostille海牙认证',
                        rate=95, capacity=12, authority_days=5, courier_days=3, courier_fee=420, agent_fee=500,
                        holidays={D('2025-11-24'), D('2025-12-31'), D('2026-01-01'), D('2026-01-02')})),
    ('SUP-DE-002', dict(short='DE', supplier='RheinKind Care GmbH', country='德国', language='德语',
                        role='品牌方+生产工厂', category='婴儿洗护（润肤霜/洗发沐浴）', regime='一般贸易进口化妆品',
                        domestic='NMPA进口普通化妆品备案+境内责任人备案+中文标签审核', path='Apostille海牙认证',
                        rate=105, capacity=10, authority_days=6, courier_days=3, courier_fee=480, agent_fee=650,
                        holidays={D('2025-12-24'), D('2025-12-25'), D('2025-12-26'), D('2025-12-31'), D('2026-01-01')})),
    ('SUP-VN-003', dict(short='VN', supplier='MekongCotton Baby Textile Co., Ltd.', country='越南', language='越南语',
                        role='OEM生产工厂', category='婴童棉纺品（纱布连体衣/盖毯）', regime='一般贸易进口纺织品',
                        domestic='GB 31701婴幼儿纺织产品合规核验+海关申报+中文标签审核', path='领事认证链（非海牙路径）',
                        rate=90, capacity=8, authority_days=14, courier_days=3, courier_fee=380, agent_fee=800,
                        holidays={D('2026-01-01')})),
])
CN_HOLIDAYS = set()

# 逐项底账字段：ID/供应商/境外文件/签发方/境内映射/要求/状态/页数/需翻译/需认证/签发费/公证费/认证费/收集天数/关键字段数/效期口径/签发日/到期日/保鲜期/备注
ITEM_ROWS = [
('JP-01','SUP-JP-001','登記事項証明書（公司登记事项证明）','日本法务局','供应商主数据KYC与境外主体注册证明','委员会必填','缺失待补',4,1,1,80,380,220,4,5,'提取件签发日起90个自然日内有效','', '',90,'须含法人番号、代表取缔役、总部地址'),
('JP-02','SUP-JP-001','食品営業許可証（食品制造营业许可）','大阪府知事','GACC境外生产企业注册的生产许可支撑件','委员会必填','已收待认证翻译',2,1,1,0,380,220,0,6,'许可有效期至2027-05-31','', '2027-05-31',0,'许可范围须覆盖果蔬泥/米粉'),
('JP-03','SUP-JP-001','境外生产企业注册资料包','供应商质量部','GACC进口食品境外生产企业注册申报','委员会必填','缺失字段不全',5,1,0,0,0,0,5,8,'注册信息变更后30日内更新','', '',0,'工厂地址缩写与许可证不一致'),
('JP-04','SUP-JP-001','自由販売証明書（自由销售证明）','日本行业协会/都道府县','进口食品上市流通证明与准入评审核心件','委员会必填','缺失待签发',2,1,1,300,380,220,7,6,'签发日起12个月内用于评审','', '',0,'须先核验JP-02生产许可'),
('JP-05','SUP-JP-001','ISO 22000食品安全体系证书','国际认证机构','质量体系评估与准入评分输入','委员会必填','已归档可用',0,0,0,0,0,0,0,4,'证书有效期至2027-02-28','', '2027-02-28',0,'英日双语证书，认证范围须覆盖现工厂'),
('JP-06','SUP-JP-001','微生物/重金属/农残产品检测报告','日本第三方实验室','GB食品安全国家标准对照与进口查验风险输入','委员会必填','已收但过期',10,1,0,1200,0,0,8,7,'报告签发日起12个月内接受','2024-08-15','2025-09-30',0,'已过境内接受期，须补最新报告'),
('JP-07','SUP-JP-001','原料规格书与配料表','供应商研发部','中文标签配料、过敏原与配方一致性核验','委员会必填','缺失待补',6,1,0,0,0,0,3,6,'配方版本变更即重签','', '',0,'品牌方名称不得替代实际生产工厂'),
('JP-08','SUP-JP-001','日文原标签与中文标签草案','供应商法规部','进口食品中文标签审核','委员会必填','缺失待补',4,1,0,0,0,0,3,5,'版本受控，无固定到期日','', '',0,'须含净含量、配料、原产国、贮存条件'),
('JP-09','SUP-JP-001','原产地証明書（Certificate of Origin）','日本商工会议所','海关原产地申报与批次溯源','出运联动','出运前未到期',1,1,0,150,0,0,0,6,'按出运批次一证一批','', '',0,'准入阶段收模板与签发方确认件'),
('DE-01','SUP-DE-002','Handelsregisterauszug（商业登记摘录）','德国地方法院商业登记处','供应商主数据KYC与境外主体注册证明','委员会必填','缺失待补',3,1,1,120,460,260,5,5,'提取件签发日起90个自然日内有效','', '',90,'须含HRB号、注册地址、法定代表'),
('DE-02','SUP-DE-002','ISO 22716化妆品GMP证书','国际认证机构','质量体系评估与准入评分输入','委员会必填','已归档可用',0,0,0,0,0,0,0,4,'证书有效期至2027-06-30','', '2027-06-30',0,'英文证书，范围须覆盖婴儿润肤霜'),
('DE-03','SUP-DE-002','CPNP notification evidence（欧盟化妆品通报证明）','欧盟CPNP portal/供应商法规部','境外合法上市证据，供NMPA备案交叉核验','委员会必填','已收待认证翻译',2,1,1,0,460,260,0,6,'配方或责任人变更即更新','', '',0,'须锁定产品名、责任人、通报编号'),
('DE-04','SUP-DE-002','Certificate of Free Sale（自由销售证明）','德国行业协会/主管机关','NMPA进口普通化妆品备案核心证明','委员会必填','缺失待签发',2,1,1,350,460,260,8,6,'德国口径24个月；境内备案按12个月窗口从严','', '',0,'跨法域效期取较短者'),
('DE-05','SUP-DE-002','CPSR/PIF安全评估摘要','供应商安全评估人','NMPA备案安全评估资料交叉核验','委员会必填','已收翻译字段不符',14,1,0,0,0,0,0,9,'配方变更即更新','', '',0,'INCI拼写与DE-06不一致'),
('DE-06','SUP-DE-002','全成分INCI清单','供应商法规部','NMPA备案成分表与禁限用物质筛查','委员会必填','已归档可用',3,1,0,0,0,0,0,7,'配方版本受控','', '',0,'中英双语关键字段已核验'),
('DE-07','SUP-DE-002','微生物/重金属/pH产品检测报告','德国第三方实验室','化妆品安全技术规范对照与备案支撑','委员会必填','已收但境内效力临期',9,1,0,950,0,0,9,8,'德国实验室口径24个月；境内接受按12个月从严','2024-11-30','2025-11-30',0,'境内接受期在评审前到期，须补新报告'),
('DE-08','SUP-DE-002','NMPA备案资料对照表','境内责任人/法规顾问','进口普通化妆品备案资料完整性核验','委员会必填','缺失待补',5,1,0,0,0,0,4,8,'备案版本受控','', '',0,'境外文件编号须逐项回引'),
('DE-09','SUP-DE-002','Certificate of Origin（原产地证）','德国商会IHK','海关原产地申报与批次溯源','出运联动','出运前未到期',1,1,0,180,0,0,0,6,'按出运批次一证一批','', '',0,'非优惠原产地证，仍须收原件'),
('VN-01','SUP-VN-003','Enterprise Registration Certificate（企业注册证）','越南计划投资部商业登记机关','供应商主数据KYC与境外主体注册证明','委员会必填','已收但提取件陈旧',3,1,1,60,300,680,4,5,'企业注册证长期有效；准入提取件90个自然日内有效','2025-07-18','',90,'英译名与银行/合同用名不一致'),
('VN-02','SUP-VN-003','Factory Production Registration（工厂生产登记/许可）','越南地方工贸机关','生产资质核验与验厂准入支撑','委员会必填','缺失待补',2,1,1,80,300,680,6,5,'许可有效期至2028-03-31','', '2028-03-31',0,'生产地址须与验厂地址一致'),
('VN-03','SUP-VN-003','ISO 9001质量管理体系证书','国际认证机构','质量体系评估与准入评分输入','委员会必填','已归档可用',0,0,0,0,0,0,0,4,'证书有效期至2026-10-14','', '2026-10-14',0,'英文证书可核验'),
('VN-04','SUP-VN-003','OEKO-TEX Standard 100证书','OEKO-TEX协会成员机构','婴幼儿纺织品生态安全准入支撑','委员会必填','已收但效期缓冲不足',0,0,0,450,0,0,5,5,'证书有效期至2026-01-31；公司要求覆盖首单后30日','', '2026-01-31',0,'仅覆盖首运日后1天，须提交续证证据'),
('VN-05','SUP-VN-003','GB 31701合规对照与供应商声明','供应商法规部','婴幼儿纺织产品安全技术规范符合性核验','委员会必填','缺失待补',4,1,0,0,0,0,3,9,'产品配方/面料变更即更新','', '',0,'须逐项映射A类婴幼儿要求'),
('VN-06','SUP-VN-003','面料甲醛/色牢度/偶氮检测报告','越南第三方实验室','GB 31701检测项目对照','委员会必填','已归档可用',7,1,0,0,0,0,0,8,'报告签发日起12个月内接受','2025-05-12','2026-04-30',0,'越英双语报告，关键页需翻译'),
('VN-07','SUP-VN-003','纤维成分与成品规格书','供应商技术部','中文吊牌、洗标与海关申报要素核验','委员会必填','已收字段不符',5,1,0,0,0,0,2,8,'版本受控，无固定到期日','', '',0,'纤维成分合计103%，须更正为100%'),
('VN-08','SUP-VN-003','BSCI/社会责任审核报告','第三方审核机构','公司供应商社会责任准入门槛','委员会必填','已收但过期',3,1,0,700,0,0,8,6,'审核报告24个月内接受','2023-08-31','2025-08-31',0,'有效期已过，须提供最新审核或整改证明'),
('VN-09','SUP-VN-003','Certificate of Origin Form E（原产地证Form E）','越南工贸部授权签发机关','中国—东盟优惠关税与海关原产地申报','出运联动','出运前未到期',1,1,0,100,0,0,0,6,'按出运批次一证一批','', '',0,'须先核对原产地规则与HS编码'),
]

COLS = ['id','sid','doc','issuer','mapping','req','status','pages','translate','auth','issue_fee','notary_fee','auth_fee','collect_days','key_fields','validity_rule','issue_date','expiry','freshness_days','note']
ITEMS = [dict(zip(COLS, r)) for r in ITEM_ROWS]
for r in ITEMS:
    s = SUPPLIERS[r['sid']]
    r['supplier'] = s['supplier']; r['country'] = s['country']; r['language'] = s['language']
    r['translation_fee'] = r['pages'] * s['rate'] if r['translate'] else 0
    r['seal_fee'] = SEAL_FEE if r['translate'] else 0
    r['doc_cost'] = r['translation_fee'] + r['seal_fee'] + r['issue_fee'] + r['notary_fee'] + r['auth_fee']
    r['committee'] = r['req'] == '委员会必填'

RECEIVED = {'已收待认证翻译','已归档可用','已收但过期','已收翻译字段不符','已收但境内效力临期','已收但提取件陈旧','已收但效期缓冲不足','已收字段不符'}
for r in ITEMS:
    r['received'] = r['status'] in RECEIVED
    if not r['committee']:
        r['action_type'] = '出运联动'
    elif r['status'] == '已归档可用':
        r['action_type'] = '无新增动作'
    elif r['status'] in {'已收但过期','已收但境内效力临期','已收但提取件陈旧','已收但效期缓冲不足'}:
        r['action_type'] = '有效期风险'
    elif r['status'] in {'已收翻译字段不符','已收字段不符'}:
        r['action_type'] = '字段/翻译修正'
    elif r['status'] == '已收待认证翻译':
        r['action_type'] = '翻译认证'
    else:
        r['action_type'] = '缺失补齐'

def is_bd(d, holidays):
    return d.weekday() < 5 and d not in holidays

def add_bd(start, days, holidays):
    d = start
    for _ in range(days):
        d += timedelta(days=1)
        while not is_bd(d, holidays):
            d += timedelta(days=1)
    return d

def sub_bd(end, days, holidays):
    d = end
    for _ in range(days):
        d -= timedelta(days=1)
        while not is_bd(d, holidays):
            d -= timedelta(days=1)
    return d

def count_bd(start, end, holidays):
    n = 0; d = start
    while d < end:
        d += timedelta(days=1)
        if is_bd(d, holidays):
            n += 1
    return n

# 供应商级周期、费用与倒排。
CALC = OrderedDict()
for sid, s in SUPPLIERS.items():
    rows = [r for r in ITEMS if r['sid'] == sid and r['committee']]
    auth = [r for r in rows if r['auth']]
    nonauth = [r for r in rows if not r['auth']]
    auth_pages = sum(r['pages'] for r in auth)
    nonauth_pages = sum(r['pages'] for r in nonauth)
    maxca = max(r['collect_days'] for r in auth)
    maxcn = max(r['collect_days'] for r in nonauth)
    notary_days = max(2, math.ceil(len(auth) / 2))
    ta = max(1, math.ceil(auth_pages / s['capacity'])) if auth_pages else 0
    tn = max(1, math.ceil(nonauth_pages / s['capacity'])) if nonauth_pages else 0
    qa_days = max(2, math.ceil(sum(r['key_fields'] for r in rows) / 60))
    final_days = 2
    auth_track = maxca + notary_days + s['authority_days'] + s['courier_days'] + ta + qa_days
    nonauth_track = maxcn + tn + qa_days
    cycle = max(auth_track, nonauth_track) + final_days
    hol = s['holidays'] | CN_HOLIDAYS
    sched = OrderedDict()
    d = KICKOFF
    for name, days in [('auth_collect', maxca), ('notary', notary_days), ('authority', s['authority_days']),
                       ('courier', s['courier_days']), ('auth_translate', ta), ('field_qa', qa_days)]:
        d = add_bd(d, days, hol); sched[name] = d
    nonauth_qa_done = add_bd(add_bd(add_bd(KICKOFF, maxcn, hol), tn, hol), qa_days, hol)
    finish = add_bd(max(sched['field_qa'], nonauth_qa_done), final_days, hol)
    latest = sub_bd(CUTOFF, cycle, hol)
    cost = OrderedDict([
        ('证照签发/更新', sum(r['issue_fee'] for r in rows)),
        ('当地公证', sum(r['notary_fee'] for r in rows)),
        ('认证/加签与代理', sum(r['auth_fee'] for r in rows) + s['agent_fee']),
        ('国际寄送', s['courier_fee']),
        ('翻译与盖章', sum(r['translation_fee'] + r['seal_fee'] for r in rows)),
    ])
    CALC[sid] = dict(rows=rows, auth=auth, nonauth=nonauth, auth_pages=auth_pages, nonauth_pages=nonauth_pages,
                     maxca=maxca, maxcn=maxcn, notary_days=notary_days, ta=ta, tn=tn, qa_days=qa_days,
                     final_days=final_days, auth_track=auth_track, nonauth_track=nonauth_track, cycle=cycle,
                     holidays=hol, schedule=sched, nonauth_qa_done=nonauth_qa_done, finish=finish, latest=latest,
                     slack=count_bd(KICKOFF, latest, hol), margin=count_bd(finish, CUTOFF, hol), cost=cost,
                     committee_cost=sum(cost.values()),
                     pre_cost=sum(r['doc_cost'] for r in ITEMS if r['sid'] == sid and not r['committee']))
    assert CALC[sid]['finish'] <= CUTOFF

# 汇总指标。
committee_items = [r for r in ITEMS if r['committee']]
pre_items = [r for r in ITEMS if not r['committee']]
action_items = [r for r in committee_items if r['action_type'] != '无新增动作']
translated = [r for r in ITEMS if r['translate']]
auth_items = [r for r in committee_items if r['auth']]
key_fields_committee = sum(r['key_fields'] for r in committee_items)
key_fields_all = sum(r['key_fields'] for r in ITEMS)
raw_received = sum(1 for r in committee_items if r['received'])
accepted = sum(1 for r in committee_items if r['status'] == '已归档可用')
committee_cost = sum(c['committee_cost'] for c in CALC.values())
pre_cost = sum(c['pre_cost'] for c in CALC.values())
grand_cost = committee_cost + pre_cost
translation_cost = sum(r['translation_fee'] + r['seal_fee'] for r in translated)
pages_total = sum(r['pages'] for r in ITEMS)
pages_committee = sum(r['pages'] for r in committee_items)

# 有效期与跨法域风险。
def expiry_risk(r):
    out = []
    if r['expiry']:
        exp = D(r['expiry']) if isinstance(r['expiry'], str) else r['expiry']
        if exp < CUTOFF:
            out.append('评审前失效')
        elif exp < FIRST_SHIPMENT:
            out.append('首运前失效')
        elif exp < BUFFER_END:
            out.append('首运后30日缓冲不足')
    if r['freshness_days'] and r['issue_date']:
        age = (CUTOFF - D(r['issue_date'])).days
        if age > r['freshness_days']:
            out.append('提取件超90日 freshness')
    return out
for r in ITEMS:
    r['risks'] = expiry_risk(r)
validity_exceptions = [r for r in committee_items if r['risks']]
hard_expiry = [r for r in validity_exceptions if any('失效' in x for x in r['risks'])]

# 一致性缺陷台账（7项；5项阻塞、2项警示）。
DEFECTS = [
('DQ-01','JP-03','工厂地址在许可证使用全角缩写，在注册资料包使用英文缩写','阻塞','按JP-02许可证地址逐字符统一'),
('DQ-02','JP-07','配料表制造者写品牌方，未写实际生产工厂','阻塞','改为生产工厂全称并回引JP-02许可编号'),
('DQ-03','DE-05','安全评估摘要INCI拼写与DE-06清单不一致','阻塞','以INCI标准名统一并保留德语原文'),
('DQ-04','DE-08','备案对照表注册地址缺门牌号','阻塞','按DE-01商业登记摘录补齐'),
('DQ-05','VN-01','企业英译名在银行资料与合同文本不一致','警示','锁定注册证原文为主数据，译名加括号备注'),
('DQ-06','VN-07','纤维成分合计103%，超过100%','阻塞','供应商重签规格书并说明四舍五入口径'),
('DQ-07','VN-04','OEKO-TEX证书范围覆盖面料，未明确成品缝制工序','警示','补供应商声明并在验厂问题清单跟进'),
]

# 机械勾稽断言。以下数字同时写入 stats.json，供 answer/golden 对照。
assert len(ITEMS) == 27 and len(committee_items) == 24 and len(pre_items) == 3
assert raw_received == 14 and accepted == 5 and len(action_items) == 19
assert Counter(r['action_type'] for r in action_items) == Counter({'缺失补齐': 10, '有效期风险': 5, '翻译认证': 2, '字段/翻译修正': 2})
assert len(translated) == 23 and len(auth_items) == 8
assert pages_total == 98 and pages_committee == 95 and key_fields_committee == 150 and key_fields_all == 168
assert translation_cost == 12335 and committee_cost == 25125 and pre_cost == 1080 and grand_cost == 26205
assert CALC['SUP-JP-001']['committee_cost'] == 8275 and CALC['SUP-DE-002']['committee_cost'] == 9540 and CALC['SUP-VN-003']['committee_cost'] == 7310
assert (CALC['SUP-JP-001']['cycle'], CALC['SUP-DE-002']['cycle'], CALC['SUP-VN-003']['cycle']) == (22, 24, 30)
assert CALC['SUP-JP-001']['finish'] == D('2025-12-04') and CALC['SUP-DE-002']['finish'] == D('2025-12-05') and CALC['SUP-VN-003']['finish'] == D('2025-12-15')
assert CALC['SUP-JP-001']['latest'] == D('2025-11-14') and CALC['SUP-DE-002']['latest'] == D('2025-11-13') and CALC['SUP-VN-003']['latest'] == D('2025-11-05')
assert (CALC['SUP-JP-001']['slack'], CALC['SUP-DE-002']['slack'], CALC['SUP-VN-003']['slack']) == (9, 8, 2)
assert len(validity_exceptions) == 5 and len(hard_expiry) == 3
assert len(DEFECTS) == 7 and sum(1 for x in DEFECTS if x[3] == '阻塞') == 5

# 表格工具。
def fill_sheet(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers)); ws.append([]); ws.append(headers)
    style_header(ws, ws.max_row, len(headers))
    for row in rows:
        ws.append(list(row))
    autowidth(ws, widths); wrap_all(ws, 3)

def kv_sheet(ws, title, rows):
    fill_sheet(ws, title, ['项目', '内容'], rows, [22, 120])

def save(wb, folder, name):
    wb.save(os.path.join(folder, name)); print('written:', name)

def money(x):
    return f'¥{x:,.0f}'

def pct(a, b):
    return f'{a}/{b}={a / b * 100:.1f}%'

def iso(d):
    return d.isoformat() if hasattr(d, 'isoformat') else str(d)

# 附件01 供应商与准入范围。
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '供应商主档'
rows = [(sid, s['supplier'], s['country'], s['role'], s['category'], s['regime'], s['domestic'], s['path'], s['language']) for sid, s in SUPPLIERS.items()]
fill_sheet(ws, f'{BRAND} · 跨境供应商主档与法域路径', ['供应商ID','供应商','国家/地区','主体角色','准入品类','进口形态','境内备案/许可映射','认证路径','证照语言'], rows, [14,38,12,18,30,20,48,28,10])
ws = wb.create_sheet('产品与准入边界')
prod_rows = [
('JP-P01','SUP-JP-001','果蔬泥吸吸袋100g×6','HS 2007/2009段','进口食品','准入评审必须先完成GACC注册资料包','首批2026-01-30'),
('JP-P02','SUP-JP-001','婴幼儿米粉350g','HS 1901段','进口食品','中文标签与配料表逐项核验','首批2026-01-30'),
('DE-P01','SUP-DE-002','婴儿润肤霜100ml','HS 3304段','进口普通化妆品','NMPA备案未完成不得签采购订单','首批2026-01-30'),
('DE-P02','SUP-DE-002','婴儿洗发沐浴露250ml','HS 3305段','进口普通化妆品','安全评估与INCI一致性是阻塞项','首批2026-01-30'),
('VN-P01','SUP-VN-003','纱布连体衣0-24月','HS 6111/6209段','婴幼儿纺织品A类','GB 31701合规对照为阻塞项','首批2026-01-30'),
('VN-P02','SUP-VN-003','四层纱布盖毯','HS 6301段','婴幼儿纺织品A类','OEKO-TEX效期须覆盖首运后30日','首批2026-01-30')]
fill_sheet(ws, '产品、HS段与准入边界', ['产品ID','供应商ID','产品','HS编码段','监管类别','准入边界','计划首运'], prod_rows, [12,14,28,18,20,58,16])
ws = wb.create_sheet('时间窗与门禁')
kv_sheet(ws, '统一时间窗与准入门禁', [
('资料收集启动', f'{KICKOFF.isoformat()}（周一）；所有供应商同日启动，不设跳过认证或免核验的紧急通道'),
('准入资料冻结', f'{CUTOFF.isoformat()} EOD；冻结前须完成翻译、公证/认证、字段一致性核验与境内对照表'),
('准入评审会', f'{COMMITTEE.isoformat()}；评审仅接受已归档且可追溯的证照包'),
('计划首运', f'{FIRST_SHIPMENT.isoformat()}；原产地证原件是出运门禁，不作为评审会前补齐替代项'),
('效期缓冲规则', f'关键产品证书须覆盖首运后{BUFFER_DAYS}日，即不早于{BUFFER_END.isoformat()}'),
('差异化口径', '本题按标准跨境证照链做并行排程与法域差异处理；不做常规清单化收集，也不做事后补齐快速通道')])
ws = wb.create_sheet('材料状态快照')
rows = []
for sid in SUPPLIERS:
    rs = [r for r in committee_items if r['sid'] == sid]
    rows.append((sid, len(rs), sum(1 for r in rs if r['received']), sum(1 for r in rs if r['status'] == '已归档可用'),
                 sum(1 for r in rs if r['action_type'] != '无新增动作'), sum(r['key_fields'] for r in rs)))
rows.append(('合计', len(committee_items), raw_received, accepted, len(action_items), key_fields_committee))
fill_sheet(ws, '委员会必填材料状态快照', ['供应商ID','必填件数','已收源文件','可直接归档','仍需动作','关键字段数'], rows, [14,12,12,12,12,12])
ws = wb.create_sheet('字段缺陷登记')
fill_sheet(ws, '字段级完整性与翻译一致性缺陷（7项）', ['缺陷ID','材料ID','缺陷描述','级别','关闭标准'], DEFECTS, [10,12,70,10,64])
save(wb, ATT, '附件01_跨境供应商与准入范围.xlsx')

# 附件02 境内外证照对照矩阵。
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '境内外证照对照矩阵'
rows = [(r['id'], r['sid'], r['country'], r['doc'], r['issuer'], r['mapping'], r['req'], r['status'], r['language'],
         '是' if r['translate'] else '否', '是' if r['auth'] else '否', r['key_fields'], r['validity_rule']) for r in ITEMS]
fill_sheet(ws, '27项境外证照与境内备案/许可对照矩阵', ['材料ID','供应商ID','法域','境外证照/资料','境外签发方','境内备案/许可/核验映射','要求','当前状态','语言','需翻译','需认证','关键字段数','效期口径'], rows,
           [10,14,10,42,28,52,12,18,10,10,10,12,46])
ws = wb.create_sheet('法域映射规则')
map_rows = [
('JP-F','进口食品','境外食品制造许可+自由销售证明','GACC境外生产企业注册、进出口商备案、中文标签审核','生产许可号/工厂地址/产品范围三字段必须一致'),
('DE-C','进口普通化妆品','商业登记+CPNP通报+自由销售证明+安全评估','NMPA进口普通化妆品备案、境内责任人备案、中文标签审核','自由销售证明与CPNP责任人必须指向同一产品版本'),
('VN-T','婴幼儿纺织品','企业注册证+工厂生产登记+OEKO-TEX/检测报告','GB 31701符合性核验、海关申报、中文吊牌审核','无专门进口许可证不等于免收集；A类婴幼儿要求一票否决'),
('ALL','共性','境外注册证/生产许可/体系证书','境内供应商主数据、质量准入、进口备案或许可','境外证照不自动等于境内许可；境内系统编号缺失即不得准入')]
fill_sheet(ws, '品类法域映射规则', ['规则ID','监管类别','境外证据链','境内备案/许可/核验','勾稽规则'], map_rows, [10,20,52,58,58])
ws = wb.create_sheet('一票否决与条件项')
fill_sheet(ws, '一票否决、条件接收与出运联动', ['类型','规则','适用材料','处置'], [
('一票否决','主体不存在、注册号不可核验或许可范围不覆盖产品','全部注册证/生产许可','停止准入，不得转条件通过'),
('一票否决','自由销售证明缺失或产品名/责任人不一致','JP-04、DE-04','评审会不得进入表决'),
('一票否决','GB 31701 A类项目不满足或纤维成分合计≠100%','VN-05、VN-06、VN-07','暂停纺织品准入'),
('条件接收','体系证书为英文且可在线核验','JP-05、DE-02、VN-03、VN-04','可免公证但须留存核验截图'),
('出运联动','原产地证按批次签发，评审阶段只收模板、签发方与倒排责任','JP-09、DE-09、VN-09','不作为评审缺失项，但首运前未收原件不得报关'),
('翻译口径','翻译件只承担解释功能，法律效力仍属原文；译名须建立对照表','全部外文证照','关键字段逐字回译核验')], [12,66,34,52])
ws = wb.create_sheet('跨法域效期差异')
fill_sheet(ws, '境内外证照有效期差异与从严规则', ['对象','境外口径','境内/公司口径','执行规则'], [
('公司注册提取件','多数法域不设到期日','准入评审提取件≤90个自然日','按签发日倒算，超期重取'),
('DE自由销售证明','德国常见24个月','NMPA备案与公司评审按12个月窗口','取较短者'),
('DE检测报告','实验室口径24个月','公司接受窗口12个月','取较短者'),
('VN企业注册证','长期有效','提取件90个自然日','超期重取而非视为永久有效'),
('OEKO-TEX','固定到期日','须覆盖首运日后30日','不足30日须提交续证证据'),
('原产地证','按批次签发','一证一批，不得跨批复用','首运门禁'),
('体系证书','认证机构固定到期日','评审日与首运日均须有效','任一节点失效即条件不通过')], [24,38,42,48])
ws = wb.create_sheet('字段核验字典')
fill_sheet(ws, '字段级一致性核验字典', ['字段','核验规则','常见失败'], [
('legal_name','境外原文名称逐字一致；译名仅作备注','简称、集团名替代工厂名'),
('registration_no','注册号/许可号格式校验并回引签发机关','号码缺位或把税号当注册号'),
('registered_address','原文地址逐字符一致，不得自行补译缩写','门牌号缺失、全半角差异'),
('license_scope','许可范围覆盖准入品类','只覆盖贸易不覆盖生产'),
('issue_date','签发日在接受窗口内','提取件超过90日'),
('expiry_date','按境内外较短效期执行','境外24个月被误当境内24个月'),
('product_name','证照、FSC、CPNP、标签、检测报告一致','市场名与备案名混用'),
('manufacturer','实际生产工厂与品牌方分字段记录','品牌方冒充制造商'),
('batch_lot','报告批次与首运批次有代表性','用旧批次报告覆盖新配方'),
('issuer_signature','签章、签发机关、可核验渠道完整','扫描件缺签章页')], [20,66,58])
save(wb, ATT, '附件02_境内外证照对照矩阵.xlsx')

# 附件03 翻译公证认证流程与报价。
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '流程步骤责任'
fill_sheet(ws, '翻译、公证、Apostille/领事认证标准流程', ['步骤','动作','责任方','输出','门禁'], [
('S1','原件/扫描件收集与来源核验','采购+供应商','源文件包','签发机关、注册号、签章可核验'),
('S2','字段级完整性初审','供应商质量管理','字段核验表','10类关键字段无缺项'),
('S3','当地公证或 certified copy','境外供应商/当地公证人','公证件','仅限JP-01/02/04、DE-01/03/04、VN-01/02共8件'),
('S4','Apostille或领事认证','境外主管机关/使领馆','认证件','日本、德国走Apostille；越南走外交部+中国使领馆链'),
('S5','国际寄送与签收','供应商+国际快递','原件签收记录','单号、签收人、件数一致'),
('S6','资质翻译社翻译','采购+翻译供应商','中文翻译件','按账单页计费，逐件加盖翻译专用章'),
('S7','翻译一致性回译核验','法规合规+双语复核人','一致性核验记录','人名/地址/证号/日期/产品名/范围逐字段核对'),
('S8','境内证照对照表挂接','法规合规','境内外对照矩阵','境内备案/许可编号或待办编号必填'),
('S9','归档与评审冻结','采购运营','准入证照包','冻结日后只接受纠错，不接受替代性缺件说明')], [8,42,24,28,66])
ws = wb.create_sheet('供应商报价参数')
rows = [(sid, s['country'], s['language'], s['rate'], s['capacity'], s['authority_days'], s['courier_days'], s['courier_fee'], s['agent_fee'], s['path']) for sid, s in SUPPLIERS.items()]
fill_sheet(ws, '翻译认证报价与SLA参数（人民币含税）', ['供应商ID','法域','语言','翻译单价/页','翻译产能页/工作日','认证机关SLA工作日','国际寄送工作日','快递包干费','当地代理费','认证路径'], rows,
           [14,10,10,14,18,18,16,14,14,30])
ws = wb.create_sheet('逐件成本明细')
rows = [(r['id'], r['sid'], r['req'], r['pages'], r['translation_fee'], r['seal_fee'], r['issue_fee'], r['notary_fee'], r['auth_fee'], r['doc_cost']) for r in ITEMS]
rows.append(('合计','—','全部',pages_total,sum(r['translation_fee'] for r in ITEMS),sum(r['seal_fee'] for r in ITEMS),sum(r['issue_fee'] for r in ITEMS),sum(r['notary_fee'] for r in ITEMS),sum(r['auth_fee'] for r in ITEMS),sum(r['doc_cost'] for r in ITEMS)))
fill_sheet(ws, '逐件翻译、公证、认证、签发成本', ['材料ID','供应商ID','要求','计费页','翻译费','翻译盖章费','签发/更新费','公证费','认证费','单件外部成本'], rows,
           [10,14,12,10,12,14,14,12,12,16])
ws = wb.create_sheet('周期费用勾稽')
rows = []
for sid, c in CALC.items():
    s = SUPPLIERS[sid]
    rows += [
        (sid,'关键路径','证照收集/签发',c['maxca'],c['cost']['证照签发/更新'],'含FSC/检测报告/注册提取件等签发或更新费'),
        (sid,'关键路径','当地公证批次',c['notary_days'],c['cost']['当地公证'],f'{len(c["auth"])}件，按2件/日且最低2日'),
        (sid,'关键路径',s['path'],s['authority_days'],c['cost']['认证/加签与代理'],'含认证费+当地代理费'),
        (sid,'关键路径','国际寄送',s['courier_days'],c['cost']['国际寄送'],'原件批次寄送'),
        (sid,'关键路径','认证件翻译',c['ta'],round(sum(r['translation_fee']+r['seal_fee'] for r in c['auth'])),f"认证件{c['auth_pages']}页"),
        (sid,'关键路径','字段一致性QA',c['qa_days'],0,'内部人工成本不计外部费用'),
        (sid,'并行轨道','非认证技术资料收集+翻译+QA',c['nonauth_track'],round(sum(r['translation_fee']+r['seal_fee']+r['issue_fee'] for r in c['nonauth'])),f"非认证件{c['nonauth_pages']}页，与认证链并行"),
        (sid,'关键路径','境内对照归档终审',c['final_days'],0,'全部材料到齐后统一终审')]
fill_sheet(ws, '环节天数×费用勾稽（外部费用，人民币）', ['供应商ID','轨道','环节','工作日','外部费用CNY','口径'], rows, [14,12,36,10,16,66])
ws = wb.create_sheet('倒排计划')
rows = []
for sid, c in CALC.items():
    rows.append((sid, c['cycle'], iso(c['latest']), iso(c['finish']), c['slack'], c['margin'], iso(c['schedule']['auth_collect']), iso(c['schedule']['notary']), iso(c['schedule']['authority']), iso(c['schedule']['courier']), iso(c['schedule']['field_qa'])))
rows.append(('口径','工作日不含周末及列明假日','倒排基准='+CUTOFF.isoformat(),'启动='+KICKOFF.isoformat(),'启动距最晚启动余量','完成距冻结余量','认证件收集完','公证完','认证完','签收完','QA完'))
fill_sheet(ws, '总周期倒排与关键节点', ['供应商ID','总周期工作日','最晚启动日','按计划完成日','启动余量工作日','冻结余量工作日','收集完成','公证完成','认证完成','签收完成','QA完成'], rows,
           [14,14,14,14,14,14,14,14,14,14,14])
save(wb, ATT, '附件03_翻译公证认证流程与报价.xlsx')

# 附件04 自由销售证明与原产地证联动。
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '自由销售证明联动'
fill_sheet(ws, '自由销售证明（FSC/CFS）联动规则', ['对象','是否评审阻塞','前置依赖','境内用途','一致性字段','缺失处置'], [
('JP-04 日本辅食FSC','是','JP-02生产许可先通过字段核验','进口食品上市流通证明与准入评审核心件','产品名/制造商/许可编号/签发日期/有效期','未收齐不得提交准入评审'),
('DE-04 德国化妆品FSC','是','DE-01主体证明+DE-03 CPNP通报一致','NMPA进口普通化妆品备案核心证明','产品名/责任人/CPNP编号/签发日期/有效期','未收齐不得提交准入评审'),
('VN纺织品','不适用','越南纺织品无FSC强制要求','以GB 31701检测与供应商声明替代','标准条款/纤维成分/制造商','不得虚构FSC要求，也不得用FSC替代GB核验')], [26,14,46,46,46,42])
ws = wb.create_sheet('原产地证联动')
fill_sheet(ws, '原产地证（COO）出运联动规则', ['材料ID','签发方','性质','评审阶段收集','首运门禁','联动字段'], [
('JP-09','日本商工会议所','非优惠原产地证','模板+签发方确认+倒排责任','原件须随首运单据到齐','发票号/装箱单/HS/产品名/数量/生产商'),
('DE-09','德国商会IHK','非优惠原产地证','模板+签发方确认+倒排责任','原件须随首运单据到齐','发票号/装箱单/HS/产品名/数量/生产商'),
('VN-09','越南工贸部授权机关','中国—东盟优惠原产地证Form E','模板+签发方确认+原产地规则初核','原件须随首运单据到齐且满足原产地规则','HS/原产地标准/发票号/产品名/数量/生产商')], [12,30,28,42,48,58])
ws = wb.create_sheet('出运倒排')
fill_sheet(ws, '首运单据倒排（首运日2026-01-30）', ['节点','日期','规则','责任方'], [
('商业发票与装箱单草案冻结','2026-01-20','冻结产品名、HS、数量、批次，供COO申请','供应链计划'),
('COO申请提交','2026-01-23','首运日前5个工作日；Form E另核原产地规则','供应商/报关行'),
('COO原件到达','2026-01-27','首运日前3个工作日；扫描件预审、原件随单','国际快递/单证'),
('效期复核','2026-01-28','关键证书须覆盖首运后30日，即不早于2026-03-01','法规合规'),
('首运','2026-01-30','任一原产地证原件缺失或效期不足即不得报关出运','供应链/报关行')], [24,16,76,24])
ws = wb.create_sheet('HS与批次联动')
fill_sheet(ws, '产品、HS、证照联动', ['产品ID','供应商ID','HS编码段','FSC需求','COO需求','关键批次约束'], [
('JP-P01/JP-P02','SUP-JP-001','2007/2009/1901段','JP-04阻塞','JP-09一证一批','检测报告批次须代表首运配方与工艺'),
('DE-P01/DE-P02','SUP-DE-002','3304/3305段','DE-04阻塞','DE-09一证一批','备案产品名与FSC/CPNP/标签一致'),
('VN-P01/VN-P02','SUP-VN-003','6111/6209/6301段','不适用','VN-09 Form E一证一批','面料批、成品批、检测报告批号三段勾稽')], [22,16,22,16,26,70])
ws = wb.create_sheet('收单门禁')
kv_sheet(ws, 'FSC/COO收单门禁', [
('评审会门禁','JP-04与DE-04未收齐，不得进入准入表决；VN纺织品不得以无FSC为由退件，也不得用FSC替代GB 31701'),
('出运门禁','COO按批次签发；评审阶段只收模板、签发方确认与责任人，首运前必须收原件'),
('一致性门禁','FSC、COO、发票、装箱单、检测报告、中文标签中的产品名/制造商/HS/批次必须一致'),
('缓冲门禁',f'关键产品证书在{FIRST_SHIPMENT.isoformat()}后仍须有{BUFFER_DAYS}日缓冲；VN-04现有OEKO-TEX仅覆盖至2026-01-31，不满足'),
('禁止事项','禁止用扫描件替代应归档原件；禁止跨批次复用COO；禁止用翻译件纠正原文错误')])
save(wb, ATT, '附件04_自由销售证明与原产地证联动.xlsx')

# 附件05 证照有效期与缺口补齐日历。
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '有效期台账'
rows = []
for r in ITEMS:
    if r['expiry'] or r['freshness_days'] or '签发日起12个月' in r['validity_rule']:
        rows.append((r['id'], r['sid'], r['doc'], r['validity_rule'], r['issue_date'] or '—', r['expiry'] or '—', r['freshness_days'] or '—', '；'.join(r['risks']) or '当前可控'))
fill_sheet(ws, '证照有效期与freshness台账', ['材料ID','供应商ID','证照','效期口径','签发日','到期日','freshness天数','风险判定'], rows, [10,14,42,52,14,14,14,42])
ws = wb.create_sheet('跨法域差异处理')
fill_sheet(ws, '跨法域效期差异处理矩阵', ['材料/法域','差异事实','从严口径','业务动作'], [
('JP-01/DE-01/VN-01注册提取件','境外登记本身可能长期有效，但摘录只反映签发日状态','评审日签发≤90个自然日','统一重取鲜度件；VN-01已超期'),
('JP-04 FSC','日本签发口径与公司接受窗口均为12个月','12个月','签发后立即认证翻译，避免窗口损耗'),
('DE-04 FSC','德国口径24个月，境内备案与公司评审按12个月','12个月','从严执行，不沿用24个月'),
('DE-07检测报告','实验室口径24个月，公司接受窗口12个月','12个月','现件2025-11-30境内失效，须补新报告'),
('VN-04 OEKO-TEX','固定到期日2026-01-31，首运2026-01-30','须覆盖首运后30日，即至2026-03-01','续证证据未归档前不得条件通过'),
('COO','一证一批','不得跨批复用','按首运倒排收原件')], [28,58,36,58])
ws = wb.create_sheet('缺口清单')
rows = [(r['id'], r['sid'], r['doc'], r['action_type'], r['status'], r['collect_days'], r['note']) for r in action_items]
fill_sheet(ws, '19项仍需动作清单', ['材料ID','供应商ID','证照/资料','动作类型','当前状态','预计收集工作日','关闭要求'], rows, [10,14,44,16,20,16,70])
ws = wb.create_sheet('补齐日历')
rows = []
for sid, c in CALC.items():
    rows.append((sid, iso(KICKOFF), iso(c['schedule']['auth_collect']), iso(c['schedule']['notary']), iso(c['schedule']['authority']), iso(c['schedule']['courier']), iso(c['schedule']['auth_translate']), iso(c['schedule']['field_qa']), iso(c['nonauth_qa_done']), iso(c['finish']), iso(CUTOFF)))
fill_sheet(ws, '逐供应商补齐日历（工作日，剔除周末与列明假日）', ['供应商ID','启动','认证件收集完','公证完','认证完','原件签收完','认证件翻译完','认证链QA完','并行技术件QA完','最终归档','冻结'], rows,
           [14,12,16,12,12,14,16,14,18,12,12])
ws = wb.create_sheet('风险分级与升级')
fill_sheet(ws, '效期与进度风险分级', ['风险','对象','级别','触发','升级动作'], [
('领事认证链最长','SUP-VN-003','高','总周期30个工作日，启动余量仅2个工作日','采购负责人每日跟踪；不得压缩核验步骤'),
('OEKO-TEX缓冲不足','VN-04','高','2026-01-31到期，仅覆盖首运后1天','评审前必须补续证受理/缴费/新证计划'),
('检测报告境内失效','JP-06、DE-07','高','境内接受窗口在评审前已失效或将失效','重出报告前不得进入质量评分'),
('BSCI过期','VN-08','高','社会责任审核报告2025-08-31过期','补最新审核或整改证明'),
('注册提取件陈旧','VN-01','中','90日freshness超期','重取并统一英译名'),
('翻译一致性缺陷','DQ-01~DQ-07','中','5项阻塞+2项警示','阻塞项未关闭不得归档')], [24,26,10,56,56])
save(wb, ATT, '附件05_证照有效期与缺口补齐日历.xlsx')

# 交付物。
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '收集执行总览'
kv_sheet(ws, f'{BRAND} · 跨境供应商外文证照收集执行方案（{VERSION}）', [
('范围', '3家境外供应商、27项材料：日本辅食、德国婴儿洗护、越南婴童棉纺品；24项为评审会必填，3项原产地证为出运联动'),
('时间窗', f'{KICKOFF.isoformat()}启动，{CUTOFF.isoformat()}资料冻结，{COMMITTEE.isoformat()}准入评审，{FIRST_SHIPMENT.isoformat()}计划首运'),
('当前完整性', f'委员会必填源文件已收{raw_received}/24={raw_received/24*100:.1f}%，可直接归档仅{accepted}/24={accepted/24*100:.1f}%；仍需动作19项'),
('翻译认证规模', f'23件需翻译、98个计费页、8件需公证认证；委员会范围95页、150个关键字段'),
('费用勾稽', f'评审会阶段外部费用{money(committee_cost)}；出运联动预估{money(pre_cost)}；全周期预算{money(grand_cost)}'),
('关键路径', 'SUP-VN-003领事认证链30个工作日，启动余量仅2个工作日；SUP-JP-001为22个工作日、SUP-DE-002为24个工作日'),
('主要风险', '5项效期/freshness异常、7项字段一致性缺陷（5项阻塞）；VN-04 OEKO-TEX不满足首运后30日缓冲'),
('执行原则', '境外证照不自动等于境内许可；原文错误不得用翻译件遮盖；原产地证一证一批')])
ws = wb.create_sheet('境内外证照对照矩阵')
rows = [(r['id'], r['sid'], r['doc'], r['mapping'], r['req'], r['status'], r['action_type'], '是' if r['translate'] else '否', '是' if r['auth'] else '否', r['validity_rule']) for r in ITEMS]
fill_sheet(ws, '境内外证照对照与收集判定', ['材料ID','供应商ID','境外证照/资料','境内备案/许可/核验映射','要求','状态','动作类型','翻译','认证','效期口径'], rows,
           [10,14,42,54,12,18,16,8,8,52])
ws = wb.create_sheet('翻译一致性核验清单')
rows = [(r['id'], r['sid'], r['language'], r['doc'], r['pages'], r['key_fields'], '人名/地址/证号/日期/产品名/范围逐字段回译', r['note']) for r in translated]
fill_sheet(ws, '23件翻译件逐字段一致性核验清单', ['材料ID','供应商ID','语言','文件','计费页','关键字段数','核验动作','当前关注'], rows, [10,14,10,44,10,12,54,56])
ws = wb.create_sheet('公证认证路径与排期')
rows = []
for sid, c in CALC.items():
    s = SUPPLIERS[sid]
    rows.append((sid, s['path'], len(c['auth']), '、'.join(r['id'] for r in c['auth']), c['notary_days'], s['authority_days'], s['courier_days'], iso(c['schedule']['authority']), iso(c['schedule']['courier'])))
fill_sheet(ws, '8件公证认证材料路径与排期', ['供应商ID','路径','认证件数','材料ID','公证工作日','认证工作日','寄送工作日','认证完成','签收完成'], rows,
           [14,30,10,36,12,12,12,14,14])
ws = wb.create_sheet('周期费用勾稽')
rows = []
for sid, c in CALC.items():
    rows.append((sid, c['cycle'], c['maxca'], c['notary_days'], SUPPLIERS[sid]['authority_days'], SUPPLIERS[sid]['courier_days'], c['ta'], c['qa_days'], c['final_days'], c['committee_cost']))
rows.append(('合计','—','—','—','—','—','—','—','—', committee_cost))
fill_sheet(ws, '关键路径周期与评审会阶段费用勾稽', ['供应商ID','总周期工作日','收集','公证','认证','寄送','认证件翻译','QA','终审','评审阶段外部费用CNY'], rows,
           [14,14,10,10,10,10,14,10,10,22])
ws = wb.create_sheet('总周期倒排')
rows = [(sid, iso(KICKOFF), c['cycle'], iso(c['latest']), c['slack'], iso(c['finish']), c['margin'], iso(CUTOFF)) for sid, c in CALC.items()]
fill_sheet(ws, '以资料冻结日倒排的最晚启动与完成节点', ['供应商ID','实际启动','总周期工作日','最晚启动','启动余量工作日','按计划完成','冻结余量工作日','资料冻结'], rows,
           [14,12,14,14,16,14,16,14])
ws = wb.create_sheet('自由销售与原产地联动')
fill_sheet(ws, 'FSC与COO联动结论', ['对象','评审门禁','出运门禁','结论'], [
('JP-04 日本辅食FSC','评审阻塞项','须覆盖首运并接受窗口','先核JP-02许可后申请；未归档不得表决'),
('DE-04 德国化妆品FSC','评审阻塞项','境内备案按12个月窗口从严','须与CPNP、INCI、安全评估同版本'),
('JP-09/DE-09/VN-09 COO','非评审阻塞项，只收模板和责任人','首运前必须收原件，一证一批','2026-01-23申请、2026-01-27原件到达'),
('VN纺织品FSC','不适用','不得虚构要求','用GB 31701对照、检测报告、供应商声明替代')], [30,44,44,70])
ws = wb.create_sheet('有效期风险处置')
rows = [(r['id'], r['sid'], r['doc'], '；'.join(r['risks']), r['validity_rule'], r['note']) for r in validity_exceptions]
fill_sheet(ws, '5项效期/freshness异常处置', ['材料ID','供应商ID','证照','风险','效期口径','处置'], rows, [10,14,44,34,54,58])
ws = wb.create_sheet('缺失补齐与验收清单')
rows = [(r['id'], r['sid'], r['action_type'], r['status'], r['doc'], r['collect_days'], r['note']) for r in action_items]
fill_sheet(ws, '19项缺失/修正/认证补齐清单', ['材料ID','供应商ID','动作类型','状态','文件','收集工作日','关闭标准'], rows, [10,14,16,20,44,14,66])
ws = wb.create_sheet('评审验收清单')
fill_sheet(ws, '准入评审验收清单', ['#','验收项','通过标准','责任方'], [
(1,'证照矩阵完整','24项委员会必填材料全部归档；3项COO有模板、签发方确认与倒排责任','采购运营'),
(2,'境内映射闭合','每项境外证照均有境内备案/许可/核验映射；不得出现“境外证=境内许可”的误判','法规合规'),
(3,'翻译一致性','23件翻译件完成逐字段回译；DQ-01~DQ-07中5项阻塞全部关闭','法规合规'),
(4,'公证认证链','8件需认证材料完成公证+Apostille/领事认证；原件签收记录完整','采购+供应商'),
(5,'费用勾稽','评审阶段外部费用¥25,125，出运联动预估¥1,080，全周期¥26,205','采购财务'),
(6,'周期勾稽','VN/JP/DE按计划均早于2025-12-17冻结；VN启动余量2个工作日纳入每日跟踪','采购运营'),
(7,'效期风险','JP-06、DE-07、VN-08更新；VN-01重取；VN-04续证证据覆盖首运后30日','供应商质量管理'),
(8,'FSC/COO联动','JP-04/DE-04为评审阻塞；COO原件为2026-01-30首运门禁','法规合规+单证'),
(9,'档案可追溯','文件原文、认证件、翻译件、核验记录、境内对照表五类档案逐件挂接','采购运营')], [6,24,86,22])
save(wb, DEL, '棉朵BloomBaby跨境供应商外文证照收集执行方案.xlsx')

# stats.json。
stats = OrderedDict([
    ('brand', BRAND), ('version', VERSION), ('kickoff', iso(KICKOFF)), ('cutoff', iso(CUTOFF)), ('committee', iso(COMMITTEE)), ('first_shipment', iso(FIRST_SHIPMENT)),
    ('scope', OrderedDict([('suppliers', 3), ('items_total', len(ITEMS)), ('committee_items', len(committee_items)), ('pre_shipment_items', len(pre_items)), ('countries', ['日本','德国','越南'])])),
    ('completeness', OrderedDict([('raw_received_committee', raw_received), ('raw_received_pct', round(raw_received / len(committee_items) * 100, 1)), ('accepted_archive', accepted), ('accepted_pct', round(accepted / len(committee_items) * 100, 1)), ('action_required', len(action_items)), ('action_type_counts', dict(Counter(r['action_type'] for r in action_items)))])),
    ('translation_auth', OrderedDict([('translated_documents', len(translated)), ('auth_documents', len(auth_items)), ('pages_total', pages_total), ('pages_committee', pages_committee), ('key_fields_committee', key_fields_committee), ('key_fields_all', key_fields_all), ('translation_seal_cost', translation_cost), ('apostille_documents', sum(1 for r in auth_items if SUPPLIERS[r['sid']]['path'].startswith('Apostille'))), ('consular_documents', sum(1 for r in auth_items if SUPPLIERS[r['sid']]['path'].startswith('领事')))])),
    ('costs', OrderedDict([('committee_cost', committee_cost), ('pre_shipment_cost', pre_cost), ('grand_cost', grand_cost), ('by_supplier', {sid: {'committee': c['committee_cost'], 'pre_shipment': c['pre_cost']} for sid, c in CALC.items()}), ('stage_costs', {sid: c['cost'] for sid, c in CALC.items()})])),
    ('timeline', OrderedDict([(sid, OrderedDict([('cycle_bd', c['cycle']), ('latest_start', iso(c['latest'])), ('planned_finish', iso(c['finish'])), ('start_slack_bd', c['slack']), ('freeze_margin_bd', c['margin']), ('auth_track_bd', c['auth_track']), ('parallel_nonauth_track_bd', c['nonauth_track']), ('schedule', {k: iso(v) for k, v in c['schedule'].items()}), ('parallel_nonauth_qa_done', iso(c['nonauth_qa_done']))])) for sid, c in CALC.items()])),
    ('validity', OrderedDict([('exception_items', len(validity_exceptions)), ('hard_expiry_items', len(hard_expiry)), ('buffer_days_after_first_shipment', BUFFER_DAYS), ('buffer_end', iso(BUFFER_END)), ('exceptions', [{'id': r['id'], 'risks': r['risks']} for r in validity_exceptions])])),
    ('defects', OrderedDict([('total', len(DEFECTS)), ('blocking', sum(1 for x in DEFECTS if x[3] == '阻塞')), ('warning', sum(1 for x in DEFECTS if x[3] == '警示'))])),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done; committee', committee_cost, 'pre', pre_cost, 'grand', grand_cost)
