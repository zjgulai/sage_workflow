#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037445799841590 创建供应商主数据（P1 meta_hit=true）
# 场景：棉朵BloomBaby新准入婴童纺织品供应商单建。
# 主线：编码规则+银行账户核验+证照档案挂接+六要素建档+字段级校验+统一社会信用代码查重。
# 与T3差异：本题不做集团多法人合并去重或冲突字段仲裁；1个模糊同名只做独立法人复核。
import json
import os
import sys
import re
import hashlib
import difflib
from datetime import date, datetime
from collections import Counter, OrderedDict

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

TID = '7709037445799841590'
BRAND = '棉朵BloomBaby'
BASELINE = date(2025, 12, 4)
APPROVAL_ID = 'APV-TX-2025-118'
SUPPLIER_NAME = '杭州初棉云织科技有限公司'
SUPPLIER_SHORT = '初棉云织'
CATEGORY = '婴童纺织品'
CATEGORY_CODE = 'TX'
CITY = '杭州市'
CITY_CODE = 'HZ'
CREATE_YEAR = '2025'
FIRST_PO_DEADLINE = datetime(2025, 12, 8, 18, 0)

# ============ 编码、信用代码与联行号算法 ============
USCC_CHARS = '0123456789ABCDEFGHJKLMNPQRTUWXY'
USCC_WEIGHTS = [1, 3, 9, 27, 19, 26, 16, 17, 20, 29, 25, 13, 8, 24, 10, 30, 28]

def uscc_check_char(first17):
    total = sum(USCC_CHARS.index(c) * w for c, w in zip(first17, USCC_WEIGHTS))
    return USCC_CHARS[(31 - total % 31) % 31]

def valid_uscc(code):
    if not isinstance(code, str) or len(code) != 18 or any(c not in USCC_CHARS for c in code):
        return False
    return uscc_check_char(code[:17]) == code[-1]

CNAPS_WEIGHTS = [3, 7, 9, 1, 3, 7, 9, 1, 3, 7, 9]

def cnaps_check_digit(first11):
    return str((10 - sum(int(d) * w for d, w in zip(first11, CNAPS_WEIGHTS)) % 10) % 10)

def valid_cnaps(code):
    return bool(re.fullmatch(r'\d{12}', code or '')) and cnaps_check_digit(code[:11]) == code[-1]

def base31(n, width=9):
    out = ''
    while n:
        out = USCC_CHARS[n % 31] + out
        n //= 31
    return out.rjust(width, '0')[-width:]

def make_uscc(admin6, seq):
    first17 = '91' + admin6 + base31(seq, 9)
    return first17 + uscc_check_char(first17)

RAW_USCC = '91330108MA8TXQW12q'
USCC = RAW_USCC.upper()
assert valid_uscc(USCC)

# ============ 六要素字段申报：48字段、43必填、5可选 ============
def F(element, code, label, required, rule, raw, final):
    return dict(element=element, code=code, label=label, required=required,
                rule=rule, raw=raw, final=final)

ADDRESS = '浙江省杭州市滨江区长河街道江虹路768号云织科技园3幢502室'
PRIMARY_BANK_NAME = '中国银行股份有限公司杭州滨江支行'
PRIMARY_CNAPS = '104331000013'
PRIMARY_ACCOUNT_RAW = '3301 0166 8890 1234567'
PRIMARY_ACCOUNT = PRIMARY_ACCOUNT_RAW.replace(' ', '')
BACKUP_ACCOUNT_RAW = '3301 0166 8890 123456'
BACKUP_ACCOUNT = BACKUP_ACCOUNT_RAW.replace(' ', '')
BACKUP_CNAPS = '104331000014'
PAYMENT_TERMS = '30%预付款；70%货到验收合格后30天'

FIELDS = [
 F('A基础信息','supplier_name','供应商全称',True,'与营业执照名称完全一致',SUPPLIER_NAME,SUPPLIER_NAME),
 F('A基础信息','uscc','统一社会信用代码',True,'GB32100-2015；18位；校验位合法',RAW_USCC,USCC),
 F('A基础信息','legal_rep','法定代表人',True,'非空且与营业执照一致','沈砚清','沈砚清'),
 F('A基础信息','registered_capital_cny','注册资本(元)',True,'正整数；人民币元','500万元人民币',5000000),
 F('A基础信息','establishment_date','成立日期',True,'YYYY-MM-DD且不晚于基准日','2021-08-18','2021-08-18'),
 F('A基础信息','registered_province','注册省份',True,'非空','浙江省','浙江省'),
 F('A基础信息','registered_city','注册城市',True,'非空且属于注册省份',CITY,CITY),
 F('A基础信息','registered_address','注册地址',True,'非空且与营业执照一致',ADDRESS,ADDRESS),
 F('A基础信息','business_scope','经营范围',True,'覆盖供应类目','婴幼儿纺织品、床品、隔尿垫生产与销售；货物进出口','婴幼儿纺织品、床品、隔尿垫生产与销售；货物进出口'),
 F('A基础信息','supplier_short_name','供应商简称',False,'≤12字；可空',SUPPLIER_SHORT,SUPPLIER_SHORT),
 F('B联系信息','procurement_contact','采购联系人',True,'非空','林若澄','林若澄'),
 F('B联系信息','contact_mobile','采购联系人手机',True,'11位手机号','138-5716-2866','13857162866'),
 F('B联系信息','contact_email','采购联系人邮箱',True,'RFC简化邮箱格式','sales@chumianyunzhi.cn','sales@chumianyunzhi.cn'),
 F('B联系信息','finance_contact','财务联系人',True,'非空','赵其安','赵其安'),
 F('B联系信息','finance_phone','财务联系电话',True,'7~12位数字','057188662048','057188662048'),
 F('B联系信息','quality_contact','质量联系人',True,'非空','周以沫','周以沫'),
 F('B联系信息','office_phone','总机电话',False,'7~12位数字；可空','',''),
 F('B联系信息','emergency_contact_phone','应急联系人手机',False,'11位手机号；可空','13957183026','13957183026'),
 F('C财务结算','taxpayer_id','纳税人识别号',True,'与统一社会信用代码一致',USCC,USCC),
 F('C财务结算','bank_account_name','银行账户户名',True,'与供应商全称一致',SUPPLIER_NAME,SUPPLIER_NAME),
 F('C财务结算','primary_bank_name','主账户开户行',True,'须在联行号目录中',PRIMARY_BANK_NAME,PRIMARY_BANK_NAME),
 F('C财务结算','primary_cnaps','主账户联行号',True,'12位数字且校验位合法',PRIMARY_CNAPS,PRIMARY_CNAPS),
 F('C财务结算','primary_bank_account','主银行账户',True,'数字；中国银行对公账户19位',PRIMARY_ACCOUNT_RAW,PRIMARY_ACCOUNT),
 F('C财务结算','invoice_title','发票抬头',True,'与供应商全称一致',SUPPLIER_NAME,SUPPLIER_NAME),
 F('C财务结算','invoice_phone','开票电话',True,'7~12位数字','','057188662048'),
 F('C财务结算','invoice_address','开票地址',True,'非空',ADDRESS,ADDRESS),
 F('C财务结算','settlement_currency','结算币种',True,'ISO4217三位币种','CNY','CNY'),
 F('D资质证照','business_license_no','营业执照编号',True,'与统一社会信用代码一致',USCC,USCC),
 F('D资质证照','business_license_expiry','营业执照有效期',True,'日期晚于基准日或长期','2041-08-17','2041-08-17'),
 F('D资质证照','tax_payer_qualification','纳税人类型',True,'一般纳税人/小规模纳税人','一般纳税人','一般纳税人'),
 F('D资质证照','iso9001_cert_no','ISO9001证书号',True,'非空且证书已挂接','CN-QMS-24-0418-HZ','CN-QMS-24-0418-HZ'),
 F('D资质证照','iso9001_expiry','ISO9001有效期',True,'日期晚于基准日','2027-04-17','2027-04-17'),
 F('D资质证照','oeko_tex_cert_no','OEKO-TEX证书号',True,'非空且证书已挂接','SH025 198765','SH025 198765'),
 F('D资质证照','gb31701_report_no','GB31701检测报告号',True,'非空且报告已挂接','GTTC-2025-0619-A','GTTC-2025-0619-A'),
 F('E合作条款','supply_category','供应类目',True,'须为准入批复类目',CATEGORY,CATEGORY),
 F('E合作条款','supply_skus','首批供应SKU',True,'至少1个SKU','BS-4床品套件；MP-60隔尿垫','BS-4床品套件；MP-60隔尿垫'),
 F('E合作条款','incoterm','交货条款',True,'附件01枚举值','EXW杭州工厂','EXW杭州工厂'),
 F('E合作条款','payment_terms','付款条款',True,'非空且符合试单级条款','',PAYMENT_TERMS),
 F('E合作条款','delivery_lead_time_days','标准交期(天)',True,'1~60整数',21,21),
 F('E合作条款','moq','最小起订量(件)',True,'正整数',1000,1000),
 F('E合作条款','warranty_months','质量承诺期(月)',True,'12~36整数',24,24),
 F('E合作条款','annual_capacity_pcs','年产能(件)',False,'正整数；可空',1200000,1200000),
 F('F评级风控','admission_score','准入评审得分',True,'0~100且与评分构成合计一致',82,82),
 F('F评级风控','rating_level','初始评级',True,'由附件01评级规则推导','B（试单级）','B（试单级）'),
 F('F评级风控','trial_quota_cny','试单额度(元)',True,'由评级映射；B=300000',300000,300000),
 F('F评级风控','risk_control_owner','风控责任人',True,'非空','供应链风控-何澜','供应链风控-何澜'),
 F('F评级风控','probation_days','试单观察期(天)',True,'B级固定90天',90,90),
 F('F评级风控','esg_audit_date','ESG最近审核日',False,'YYYY-MM-DD；可空','',''),
]
assert len(FIELDS) == 48

# ============ 准入评分与评级（字段校验前先建立映射基线） ============
SCORE_COMPONENTS = [('资质合规', 28, 30), ('质量能力', 23, 30), ('交付能力', 16, 20), ('财务稳健', 8, 10), ('协同与ESG', 7, 10)]
SCORE_TOTAL = sum(x[1] for x in SCORE_COMPONENTS)
SCORE_MAX = sum(x[2] for x in SCORE_COMPONENTS)
RATING_RULES = [('A（优选级）', 85, 100, 1000000, 60), ('B（试单级）', 75, 84, 300000, 90), ('C（观察级）', 60, 74, 100000, 120), ('D（暂缓准入）', 0, 59, 0, 0)]
def rating_for_score(score):
    for name, lo, hi, quota, probation in RATING_RULES:
        if lo <= score <= hi:
            return name, quota, probation
    raise ValueError(score)
RATING, TRIAL_QUOTA, PROBATION_DAYS = rating_for_score(SCORE_TOTAL)

# ============ 字段校验 ============
def validate_field(f):
    v = f['final']
    if v in ('', None):
        return not f['required']
    c = f['code']
    if c in ('uscc', 'taxpayer_id', 'business_license_no'):
        return valid_uscc(str(v)) and (c == 'uscc' or str(v) == USCC)
    if c == 'contact_mobile' or c == 'emergency_contact_phone':
        return bool(re.fullmatch(r'1\d{10}', str(v)))
    if c == 'contact_email':
        return bool(re.fullmatch(r'[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}', str(v)))
    if c in ('finance_phone', 'invoice_phone', 'office_phone'):
        return bool(re.fullmatch(r'\d{7,12}', str(v)))
    if c == 'admission_score':
        return v == SCORE_TOTAL
    if c == 'trial_quota_cny':
        return v == TRIAL_QUOTA
    if c == 'probation_days':
        return v == PROBATION_DAYS
    if c in ('registered_capital_cny', 'delivery_lead_time_days', 'moq', 'warranty_months', 'annual_capacity_pcs'):
        if not isinstance(v, int):
            return False
        ranges = {'registered_capital_cny': (1, None), 'delivery_lead_time_days': (1, 60), 'moq': (1, None),
                  'warranty_months': (12, 36), 'annual_capacity_pcs': (1, None)}
        lo, hi = ranges[c]
        return v >= lo and (hi is None or v <= hi)
    if c == 'primary_bank_account':
        return str(v).isdigit() and len(str(v)) == 19
    if c == 'primary_cnaps':
        return valid_cnaps(str(v))
    if c in ('establishment_date', 'business_license_expiry', 'iso9001_expiry', 'esg_audit_date'):
        try:
            d = date.fromisoformat(str(v))
        except ValueError:
            return False
        if c == 'establishment_date':
            return d <= BASELINE
        if c in ('business_license_expiry', 'iso9001_expiry'):
            return d > BASELINE
        return True
    if c == 'settlement_currency':
        return v == 'CNY'
    if c == 'rating_level':
        return v == RATING
    return bool(str(v).strip())

for f in FIELDS:
    if f['raw'] in ('', None) and f['required']:
        f['initial_status'] = '缺失待补'
    elif f['raw'] != f['final']:
        f['initial_status'] = '需清洗'
    elif f['final'] in ('', None):
        f['initial_status'] = '可选未填'
    else:
        f['initial_status'] = '初始通过'
    f['final_valid'] = validate_field(f)
    f['final_status'] = '通过' if f['final_valid'] and f['final'] not in ('', None) else ('允许空缺' if f['final_valid'] else '失败')

REQUIRED_FIELDS = [f for f in FIELDS if f['required']]
OPTIONAL_FIELDS = [f for f in FIELDS if not f['required']]
CLEANING = [f for f in FIELDS if f['initial_status'] == '需清洗']
SUPPLEMENTS = [f for f in FIELDS if f['initial_status'] == '缺失待补']
OPTIONAL_EMPTY = [f for f in FIELDS if not f['required'] and f['final'] in ('', None)]
OPTIONAL_FILLED = [f for f in FIELDS if not f['required'] and f['final'] not in ('', None)]
REQ_INITIAL_VALID = [f for f in REQUIRED_FIELDS if f['initial_status'] == '初始通过']
FINAL_POPULATED = [f for f in FIELDS if f['final'] not in ('', None)]
ELEMENT_COUNTS = OrderedDict((k, sum(1 for f in FIELDS if f['element'] == k)) for k in dict.fromkeys(f['element'] for f in FIELDS))

# ============ 银行账户核验 ============
CNAPS_DIRECTORY = {
 '104331000013': {'bank_code':'104','bank':'中国银行','branch':PRIMARY_BANK_NAME,'city_code':'3310','city':'杭州'},
 '104331000024': {'bank_code':'104','bank':'中国银行','branch':'中国银行股份有限公司杭州高新支行','city_code':'3310','city':'杭州'},
 '102331000011': {'bank_code':'102','bank':'中国工商银行','branch':'中国工商银行股份有限公司杭州滨江支行','city_code':'3310','city':'杭州'},
 '308331000011': {'bank_code':'308','bank':'招商银行','branch':'招商银行股份有限公司杭州滨江支行','city_code':'3310','city':'杭州'},
}
BANK_ACCOUNT_RULES = {'104': {'bank':'中国银行','account_len':19}}

BANK_ACCOUNTS = [
 dict(key='主账户', raw=PRIMARY_ACCOUNT_RAW, account=PRIMARY_ACCOUNT, cnaps=PRIMARY_CNAPS, bank=PRIMARY_BANK_NAME, holder=SUPPLIER_NAME, kind='基本存款账户'),
 dict(key='备用户', raw=BACKUP_ACCOUNT_RAW, account=BACKUP_ACCOUNT, cnaps=BACKUP_CNAPS, bank=PRIMARY_BANK_NAME, holder=SUPPLIER_NAME, kind='备用结算账户'),
]

def check_bank(acct):
    bank_code = acct['cnaps'][:3]
    expected_len = BANK_ACCOUNT_RULES[bank_code]['account_len']
    checks = OrderedDict([
        ('B01账号为纯数字', acct['account'].isdigit()),
        (f'B02账号长度={expected_len}位', len(acct['account']) == expected_len),
        ('B03联行号校验位合法', valid_cnaps(acct['cnaps'])),
        ('B04联行号命中开户行目录', acct['cnaps'] in CNAPS_DIRECTORY and CNAPS_DIRECTORY[acct['cnaps']]['branch'] == acct['bank']),
        ('B05账户户名=供应商全称', acct['holder'] == SUPPLIER_NAME),
    ])
    passed = sum(checks.values())
    return checks, passed, len(checks)

for a in BANK_ACCOUNTS:
    a['checks'], a['passed'], a['total_checks'] = check_bank(a)
    a['active'] = a['passed'] == a['total_checks']
    a['length'] = len(a['account'])

# ============ 证照档案 ============
def cert(cid, name, req, issuer, no, issue, expiry, mount, file_name, initial_hash='通过', reupload=''):
    digest = hashlib.sha256((cid + file_name).encode('utf-8')).hexdigest()[:16]
    return dict(id=cid, name=name, required=req, issuer=issuer, no=no, issue=issue, expiry=expiry,
                mount=mount, file=file_name, hash=digest, initial_hash=initial_hash,
                final_hash='通过', reupload=reupload, attached=True)

CERTS = [
 cert('CERT-BL-001','营业执照','必备','杭州市滨江区市场监督管理局',USCC,'2021-08-18','2041-08-17','A基础信息/营业执照','license_business.pdf'),
 cert('CERT-BANK-002','基本存款账户信息','必备','中国银行杭州滨江支行','J3310020251128001','2025-11-28','','C财务结算/银行账户','bank_account_info.pdf'),
 cert('CERT-TAX-003','一般纳税人资格证明','必备','国家税务总局杭州市滨江区税务局','GP-330108-2024-0612','2024-06-12','','C财务结算/开票资料','tax_general_payer.pdf'),
 cert('CERT-QMS-004','ISO9001质量管理体系认证','必备','中环联合认证中心','CN-QMS-24-0418-HZ','2024-04-18','2027-04-17','D资质证照/质量体系','iso9001.pdf'),
 cert('CERT-OET-005','OEKO-TEX Standard 100证书','必备','OEKO-TEX协会','SH025 198765','2025-02-14','2026-02-13','D资质证照/婴童纺织品安全','oeko_tex.pdf'),
 cert('CERT-LAB-006','GB31701婴幼儿纺织品检测报告','必备','广检集团','GTTC-2025-0619-A','2025-06-20','2026-06-19','D资质证照/产品检测报告','gb31701_report.pdf','哈希不一致','2025-12-02 16:40重传'),
 cert('CERT-IP-007','商标使用授权书','推荐','杭州初棉云织科技有限公司','TM-2025-CMYZ-03','2025-03-01','2027-02-28','E合作条款/品牌授权','trademark_license.pdf'),
 cert('CERT-ESG-008','SMETA社会责任审核报告','推荐','SGS通标','SMETA-CN-2025-1188','2025-05-12','2026-05-11','F评级风控/ESG','smeta_report.pdf'),
]

def parse_expiry(v):
    return date.fromisoformat(v) if v else None

for c in CERTS:
    exp = parse_expiry(c['expiry'])
    c['expiry_date'] = exp
    c['days_left'] = (exp - BASELINE).days if exp else None
    if exp is None:
        c['expiry_status'] = '长期有效'
    elif c['days_left'] < 0:
        c['expiry_status'] = '已过期'
    elif c['days_left'] <= 90:
        c['expiry_status'] = '临期预警'
    else:
        c['expiry_status'] = '有效'

CERT_REQUIRED = [c for c in CERTS if c['required'] == '必备']
CERT_OPTIONAL = [c for c in CERTS if c['required'] == '推荐']
CERT_WARNING = [c for c in CERTS if c['expiry_status'] == '临期预警']
CERT_EXPIRED = [c for c in CERTS if c['expiry_status'] == '已过期']
CERT_REUPLOAD = [c for c in CERTS if c['initial_hash'] != '通过']

# ============ 存量主数据台账与查重 ============
CITY_MAP = [('HZ','杭州','330108'),('NB','宁波','330204'),('SH','上海','310115'),('SZ','深圳','440305'),('GZ','广州','440106')]
CAT_MAP = [('TX','婴童纺织品'),('DP','纸尿裤耗材'),('FD','喂养用品'),('PC','洗护用品'),('TY','玩具用品'),('TR','出行装备')]
PREFIXES = ['安澜','柔棉','星禾','童欣','贝澜','初晴','麦苗','沐阳','禾润','澄安','云舒','乐予','嘉禾','明熙','青柠','白杨','沁源','瑞禾','星辰','木棉']
MODIFIERS = ['云驰','清禾','安可','润芽','景行','思贝','明芮','和煦','青禾','木言']

def ledger_year(i):
    return 2023 if i <= 65 else (2024 if i <= 135 else 2025)

def build_ledger():
    rows = []
    for i in range(1, 189):
        city_code, city, admin6 = CITY_MAP[(i - 1) % len(CITY_MAP)]
        cat_code, cat_name = CAT_MAP[(i * 2 + 1) % len(CAT_MAP)]
        pair = (i * 37) % (len(PREFIXES) * len(MODIFIERS))
        prefix = PREFIXES[(pair // len(MODIFIERS)) % len(PREFIXES)]
        modifier = MODIFIERS[pair % len(MODIFIERS)]
        if i == 112:
            city_code, city, admin6 = ('HZ','杭州','330108')
            cat_code, cat_name = ('TX','婴童纺织品')
            name = '杭州初棉云纺科技有限公司'
            legal = '吴青禾'
        else:
            name = f'{city}{prefix}{modifier}{cat_name[:2]}科技有限公司'
            legal = f'负责人{i:03d}'
        y = ledger_year(i)
        uscc = make_uscc(admin6, 900000 + i * 37)
        acct = '3301' + str(i).zfill(15)
        rows.append(dict(serial=i, code=f'BB-SUP-{city_code}-{cat_code}-{y}-{i:04d}', name=name,
                         uscc=uscc, taxpayer=uscc, city_code=city_code, city=city, category_code=cat_code,
                         category=cat_name, year=y, status='在用' if i % 17 else '停用', legal=legal,
                         bank_account=acct))
    return rows

LEDGER = build_ledger()
MAX_SERIAL = max(r['serial'] for r in LEDGER)
NEW_SERIAL = MAX_SERIAL + 1
SUPPLIER_CODE = f'BB-SUP-{CITY_CODE}-{CATEGORY_CODE}-{CREATE_YEAR}-{NEW_SERIAL:04d}'

def ratio_name(n):
    return difflib.SequenceMatcher(None, SUPPLIER_NAME, n).ratio()

EXACT_NAME = [r for r in LEDGER if r['name'] == SUPPLIER_NAME]
EXACT_USCC = [r for r in LEDGER if r['uscc'] == USCC]
EXACT_TAX = [r for r in LEDGER if r['taxpayer'] == USCC]
EXACT_BANK = [r for r in LEDGER if r['bank_account'] == PRIMARY_ACCOUNT]
FUZZY = sorted([(ratio_name(r['name']), r) for r in LEDGER if ratio_name(r['name']) >= 0.80], reverse=True, key=lambda x: x[0])
FUZZY_TOP = FUZZY[0]

# ============ 时序 ============
EVENTS = [
 ('2025-12-01 09:00','准入批复签发',f'{APPROVAL_ID}：条件通过，允许进入主数据建档'),
 ('2025-12-01 14:00','申报资料接收','48个字段、8份证照、2个银行账户进入收件队列'),
 ('2025-12-02 09:30','字段自动校验完成','37个必填字段初始通过；4项需清洗；2项必填缺失'),
 ('2025-12-02 16:40','证照重传完成','GB31701检测报告重传后SHA256前16位一致'),
 ('2025-12-03 11:20','缺失字段补齐','开票电话与付款条款由供应商补录'),
 ('2025-12-03 15:00','查重复核完成','精确重复0项；1个模糊同名供应商复核为独立法人'),
 ('2025-12-04 10:30','主数据审批通过',f'分配编码{SUPPLIER_CODE}'),
 ('2025-12-04 17:00','主数据生效','采购可用；付款仅启用主账户；备用户待更正'),
]
EVENT_DT = [(datetime.strptime(x[0], '%Y-%m-%d %H:%M'), x[1], x[2]) for x in EVENTS]
ELAPSED_HOURS = int((EVENT_DT[-1][0] - EVENT_DT[0][0]).total_seconds() // 3600)
PO_BUFFER_HOURS = int((FIRST_PO_DEADLINE - EVENT_DT[-1][0]).total_seconds() // 3600)

# ============ 关键断言：所有golden数字由脚本重算 ============
assert len(REQUIRED_FIELDS) == 43 and len(OPTIONAL_FIELDS) == 5
assert list(ELEMENT_COUNTS.values()) == [10, 8, 9, 7, 8, 6]
assert len(REQ_INITIAL_VALID) == 37 and len(CLEANING) == 4 and len(SUPPLEMENTS) == 2
assert [f['code'] for f in CLEANING] == ['uscc', 'registered_capital_cny', 'contact_mobile', 'primary_bank_account']
assert [f['code'] for f in SUPPLEMENTS] == ['invoice_phone', 'payment_terms']
assert len(OPTIONAL_FILLED) == 3 and len(OPTIONAL_EMPTY) == 2 and len(FINAL_POPULATED) == 46
assert all(f['final_valid'] for f in FIELDS)
assert round(len(FINAL_POPULATED) / len(FIELDS) * 100, 1) == 95.8
assert SCORE_TOTAL == 82 and SCORE_MAX == 100 and RATING == 'B（试单级）' and TRIAL_QUOTA == 300000 and PROBATION_DAYS == 90
assert PRIMARY_ACCOUNT == '3301016688901234567' and len(PRIMARY_ACCOUNT) == 19
assert BACKUP_ACCOUNT == '330101668890123456' and len(BACKUP_ACCOUNT) == 18
assert valid_cnaps(PRIMARY_CNAPS) and not valid_cnaps(BACKUP_CNAPS)
assert BANK_ACCOUNTS[0]['passed'] == 5 and BANK_ACCOUNTS[0]['active']
assert BANK_ACCOUNTS[1]['passed'] == 2 and not BANK_ACCOUNTS[1]['active']
assert len(CERTS) == 8 and len(CERT_REQUIRED) == 6 and len(CERT_OPTIONAL) == 2
assert all(c['attached'] and c['final_hash'] == '通过' for c in CERTS)
assert len(CERT_WARNING) == 1 and CERT_WARNING[0]['id'] == 'CERT-OET-005' and CERT_WARNING[0]['days_left'] == 71
assert len(CERT_EXPIRED) == 0 and len(CERT_REUPLOAD) == 1
assert MAX_SERIAL == 188 and NEW_SERIAL == 189 and SUPPLIER_CODE == 'BB-SUP-HZ-TX-2025-0189'
assert len(EXACT_NAME) == len(EXACT_USCC) == len(EXACT_TAX) == len(EXACT_BANK) == 0
assert len(FUZZY) == 1 and FUZZY_TOP[1]['name'] == '杭州初棉云纺科技有限公司' and round(FUZZY_TOP[0] * 100, 1) == 91.7
assert all(valid_uscc(r['uscc']) for r in LEDGER)
assert len({r['name'] for r in LEDGER}) == len(LEDGER)
assert ELAPSED_HOURS == 80 and PO_BUFFER_HOURS == 97

# ============ xlsx工具 ============
def val(v):
    if isinstance(v, (date, datetime)):
        return v.isoformat(sep=' ') if isinstance(v, datetime) else v.isoformat()
    return v

def write_table(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for r, row in enumerate(rows, 3):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=val(v))
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'

def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))

# ============ 附件01 编码规则与字段校验矩阵 ============
def build_a1():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '编码规则'
    rows = [
     ('段1','BB','品牌主体固定码', '棉朵BloomBaby供应商主数据专用', 'BB'),
     ('段2','SUP','对象类型固定码', 'SUP=供应商；不得与商品SKU或仓库编码混用', 'SUP'),
     ('段3','HZ','注册地代码', 'HZ杭州/NB宁波/SH上海/SZ深圳/GZ广州；取营业执照注册地', CITY_CODE),
     ('段4','TX','主营供应类目代码', 'TX婴童纺织品/DP纸尿裤耗材/FD喂养用品/PC洗护用品/TY玩具用品/TR出行装备', CATEGORY_CODE),
     ('段5',CREATE_YEAR,'建档年份', '按主数据审批通过年份，不随后续年度变更', CREATE_YEAR),
     ('段6',f'{NEW_SERIAL:04d}','全局流水号', '0001起全局递增；不按年份或类目重置；停用编码不回收', f'{MAX_SERIAL:04d}+1={NEW_SERIAL:04d}'),
     ('整体','BB-SUP-HZ-TX-2025-0189','编码示例/本题结果', '正则：^BB-SUP-(HZ|NB|SH|SZ|GZ)-(TX|DP|FD|PC|TY|TR)-\\d{4}-\\d{4}$', SUPPLIER_CODE),
    ]
    write_table(ws, '附件01-1 供应商编码规则（分段可解码）', ['分段','取值','含义','权威口径','本题解码'], rows, [10,20,22,76,28])
    ws = wb.create_sheet('字段校验矩阵')
    rows = [(f['element'], f['code'], f['label'], '必填' if f['required'] else '可选', f['rule']) for f in FIELDS]
    write_table(ws, '附件01-2 六要素48字段必填矩阵', ['要素','字段代码','字段名称','必填级别','校验规则'], rows, [14,28,24,10,66])
    ws = wb.create_sheet('处理规则')
    rows = [
     ('MD-01','必填字段缺失','不得建档生效；进入补录队列，补录后复验','本题开票电话、付款条款初值缺失，已补录'),
     ('MD-02','自动清洗','仅允许大小写、空格、连字符、金额单位标准化；清洗必须留原值/新值/规则','本题4条清洗'),
     ('MD-03','统一社会信用代码','必须按GB32100-2015长度、字符集、校验位验证；不得只做长度检查','本题信用代码校验位Q合法'),
     ('MD-04','精确查重','供应商全称/统一社会信用代码/纳税人识别号/主银行账户任一精确命中即驳回建档','本题0项精确命中'),
     ('MD-05','模糊查重','名称相似度≥80%进入人工复核；复核为独立法人则只留观察标记，不合并、不仲裁','本题1个模糊同名，独立法人'),
     ('MD-06','银行账户','主账户五项核验全过才可启用付款；备用户失败不影响主数据生效，但不得写入付款主数据','主账户5/5；备用户2/5'),
     ('MD-07','证照挂接','必备证照100%挂接且哈希一致；到期日为过期即一票否决；90天内到期为临期预警','必备6/6；过期0；临期1'),
     ('MD-08','编码分配','全部必填校验、必备证照、查重和审批完成后才分配；分配后不可改、不可复用','本题审批后分配0189'),
    ]
    write_table(ws, '附件01-3 主数据处理规则', ['规则编号','主题','权威口径','本题适用'], rows, [10,20,74,58])
    ws = wb.create_sheet('评级规则')
    rows = [(x[0], f'{x[1]}~{x[2]}分', x[3], x[4], '本题命中' if x[0] == RATING else '') for x in RATING_RULES]
    write_table(ws, '附件01-4 初始评级与试单额度规则', ['评级','得分区间','试单额度(元)','观察期(天)','判定'], rows, [18,16,16,14,14])
    save_wb(wb, os.path.join(ATT, '附件01_编码规则与字段校验矩阵.xlsx'))

# ============ 附件02 准入批复与六要素申报 ============
def build_a2():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '准入批复'
    rows = [
     ('批复编号', APPROVAL_ID), ('供应商', SUPPLIER_NAME), ('统一社会信用代码', USCC),
     ('准入类目', CATEGORY), ('首批SKU', 'BS-4床品套件；MP-60隔尿垫'), ('评审结论', '条件通过：允许进入单供应商主数据建档；试单级管控'),
     ('批复时间', '2025-12-01 09:00'), ('建档基准日', BASELINE), ('首PO下达截止', FIRST_PO_DEADLINE),
     ('边界声明', '本题只做全新供应商单建；不做集团多法人合并、冲突字段仲裁或历史版本迁移'),
    ]
    write_table(ws, '附件02-1 新供应商准入批复', ['项目','内容'], rows, [20,100])
    ws = wb.create_sheet('评分构成')
    rows = [(n, s, m, f'{s/m*100:.1f}%') for n, s, m in SCORE_COMPONENTS] + [('合计', SCORE_TOTAL, SCORE_MAX, f'{SCORE_TOTAL/SCORE_MAX*100:.1f}%')]
    write_table(ws, '附件02-2 准入评审评分构成', ['评分项','得分','满分','得分率'], rows, [24,10,10,12])
    ws = wb.create_sheet('六要素申报')
    rows = []
    for f in FIELDS:
        action = ''
        if f['initial_status'] == '需清洗':
            action = f"原值『{f['raw']}』→新值『{f['final']}』"
        elif f['initial_status'] == '缺失待补':
            action = f"2025-12-03 11:20补录『{f['final']}』"
        rows.append((f['element'], f['code'], f['label'], '必填' if f['required'] else '可选', f['raw'], f['final'], f['initial_status'], f['final_status'], action))
    write_table(ws, '附件02-3 六要素48字段原始申报与清洗补录', ['要素','字段代码','字段名称','必填级别','原始值','清洗/补录后值','初始状态','最终状态','清洗或补录留痕'], rows, [14,28,24,10,34,34,12,12,46])
    ws = wb.create_sheet('建档时序')
    rows = [(dt, ev, note) for dt, ev, note in EVENT_DT]
    write_table(ws, '附件02-4 建档与补齐时序', ['时间','事件','说明'], rows, [20,22,92])
    ws = wb.create_sheet('数据口径')
    rows = [
     ('原始申报噪声','信用代码末位小写、注册资本带中文单位、手机号带连字符、银行账号带空格；均属可自动清洗噪声'),
     ('缺失字段','开票电话、付款条款为必填但初始未填；补录时点见建档时序'),
     ('可选字段','总机电话、ESG最近审核日允许空缺；供应商简称、应急联系人手机、年产能已填'),
     ('评分口径','准入评分五项满分100；评级按附件01得分区间映射，不手工指定'),
    ]
    write_table(ws, '附件02-5 申报数据口径说明', ['主题','口径'], rows, [20,112])
    save_wb(wb, os.path.join(ATT, '附件02_准入批复与六要素申报.xlsx'))

# ============ 附件03 银行账户与联行号核验 ============
def build_a3():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '账户申报'
    rows = [(a['key'], a['kind'], a['holder'], a['bank'], a['cnaps'], a['raw'], a['account'], a['length']) for a in BANK_ACCOUNTS]
    write_table(ws, '附件03-1 银行账户申报与清洗', ['账户','类型','户名','开户行','联行号','原始账号','清洗后账号','账号位数'], rows, [10,18,32,38,16,26,26,10])
    ws = wb.create_sheet('核验规则')
    rows = [
     ('B01','账号为纯数字','去空格后仅允许0~9；不接受字母或全角数字'),
     ('B02','账号位数','中国银行对公账户按19位核验；其他银行须先取银行档案长度'),
     ('B03','联行号校验位','本题平台口径：前11位按权重3/7/9/1循环加权求和，校验位=(10-加权和%10)%10；第12位须相等'),
     ('B04','开户行目录命中','12位联行号必须命中联行号目录，且目录网点名称与申报开户行一致'),
     ('B05','户名一致','账户户名必须与供应商营业执照全称完全一致；简称、分公司名或个体户名不得启用'),
     ('启用规则','付款启用','五项全部通过才可写入付款主数据；任一失败仅保留为待更正申报，不得付款'),
    ]
    write_table(ws, '附件03-2 银行账户与联行号核验规则', ['规则编号','主题','权威口径'], rows, [12,22,100])
    ws = wb.create_sheet('联行号目录')
    rows = []
    for cnaps, d in sorted(CNAPS_DIRECTORY.items()):
        rows.append((cnaps, d['bank_code'], d['bank'], d['city_code'], d['city'], d['branch'], '有效'))
    write_table(ws, '附件03-3 联行号目录摘录', ['联行号','银行代码','银行','城市代码','城市','网点名称','状态'], rows, [16,10,18,10,10,52,10])
    ws = wb.create_sheet('核验结果')
    rows = []
    for a in BANK_ACCOUNTS:
        for name, ok in a['checks'].items():
            rows.append((a['key'], name, '通过' if ok else '失败', f"{a['passed']}/{a['total_checks']}"))
    write_table(ws, '附件03-4 银行账户逐项核验结果', ['账户','核验项','结果','账户累计通过数'], rows, [10,34,10,16])
    ws = wb.create_sheet('核验结论')
    rows = [
     ('主账户', f"{BANK_ACCOUNTS[0]['passed']}/{BANK_ACCOUNTS[0]['total_checks']}", '启用', '五项全部通过；可写入付款主数据'),
     ('备用户', f"{BANK_ACCOUNTS[1]['passed']}/{BANK_ACCOUNTS[1]['total_checks']}", '不启用', '账号18位≠19位；联行号校验位不合法；仅保留待更正'),
    ]
    write_table(ws, '附件03-5 银行账户核验结论', ['账户','通过项','启用结论','说明'], rows, [10,12,12,86])
    save_wb(wb, os.path.join(ATT, '附件03_银行账户与联行号核验.xlsx'))

# ============ 附件04 证照档案挂接清单 ============
def build_a4():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '证照规则'
    rows = [
     ('必备证照', '营业执照、基本存款账户信息、一般纳税人资格证明、ISO9001、OEKO-TEX、GB31701检测报告', '6类；100%挂接后才可生效'),
     ('推荐证照', '商标使用授权书、SMETA社会责任审核报告', '2类；不阻断建档，但纳入评级观察'),
     ('有效期', '到期日<基准日=已过期，一票否决；0~90天=临期预警；>90天=有效；无固定到期日=长期有效', '基准日2025-12-04'),
     ('文件完整性', '扫描件SHA256前16位与档案登记一致；不一致须重传', '本题GB31701报告重传1次'),
     ('挂接要求', '每份证照必须挂到六要素节点；不得只上传不关联字段', '8份均已挂接'),
    ]
    write_table(ws, '附件04-1 证照档案规则', ['主题','权威口径','本题适用'], rows, [18,86,44])
    ws = wb.create_sheet('证照清单')
    rows = []
    for c in CERTS:
        rows.append((c['id'], c['name'], c['required'], c['issuer'], c['no'], c['issue'], c['expiry'] or '长期有效',
                     c['days_left'] if c['days_left'] is not None else '—', c['expiry_status'], c['file'], c['hash'],
                     c['initial_hash'], c['final_hash'], c['reupload'] or '—'))
    write_table(ws, '附件04-2 证照档案挂接清单（基准日2025-12-04）',
                ['档案ID','证照名称','级别','签发机构','证照编号','签发日期','到期日','剩余天数','效期状态','文件名','SHA256前16位','初次哈希','最终哈希','补正记录'],
                rows, [14,30,8,30,26,12,12,10,12,26,18,12,10,28])
    ws = wb.create_sheet('挂接映射')
    rows = [(c['id'], c['name'], c['mount'], c['required'], '已挂接') for c in CERTS]
    write_table(ws, '附件04-3 证照到六要素节点挂接映射', ['档案ID','证照名称','挂接节点','级别','状态'], rows, [14,32,42,8,10])
    ws = wb.create_sheet('补齐时序')
    rows = [
     ('2025-12-01 14:00','初始接收','8份扫描件进入档案队列；7份哈希一致'),
     ('2025-12-02 09:30','自动校验','GB31701检测报告登记哈希与文件哈希不一致'),
     ('2025-12-02 16:40','供应商重传','GTTC-2025-0619-A重新上传；SHA256前16位一致'),
     ('2025-12-04 10:30','建档审批','必备6/6、推荐2/2均完成挂接；无过期证照；OEKO-TEX临期71天'),
    ]
    write_table(ws, '附件04-4 证照补正时序', ['时间','事件','说明'], rows, [20,20,92])
    save_wb(wb, os.path.join(ATT, '附件04_证照档案挂接清单.xlsx'))

# ============ 附件05 供应商查重与编码台账 ============
def build_a5():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '编码占用汇总'
    year_counts = Counter(r['year'] for r in LEDGER)
    cat_counts = Counter(r['category'] for r in LEDGER)
    rows = [('按年份', y, year_counts[y]) for y in sorted(year_counts)] + [('按类目', c, n) for c, n in sorted(cat_counts.items())] + [('合计','全部存量供应商',len(LEDGER)),('流水号','最大已占用',MAX_SERIAL),('本题','新分配',NEW_SERIAL)]
    write_table(ws, '附件05-1 编码占用汇总（全局流水不重置）', ['维度','项目','数量/流水号'], rows, [16,30,16])
    ws = wb.create_sheet('存量台账')
    rows = [(r['serial'], r['code'], r['name'], r['uscc'], r['taxpayer'], r['city'], r['category'], r['year'], r['status'], r['legal'], r['bank_account']) for r in LEDGER]
    write_table(ws, '附件05-2 存量供应商主数据台账（188家）', ['流水号','供应商编码','供应商名称','统一社会信用代码','纳税人识别号','注册城市','主营类目','建档年份','状态','法定代表人','主银行账户'], rows, [10,30,34,24,24,12,16,10,10,14,26])
    ws = wb.create_sheet('查重规则')
    rows = [
     ('RK-01','供应商全称精确查重','完全一致即驳回；本题0命中'),
     ('RK-02','统一社会信用代码精确查重','完全一致即驳回；本题0命中'),
     ('RK-03','纳税人识别号精确查重','完全一致即驳回；本题0命中'),
     ('RK-04','主银行账户精确查重','完全一致即驳回；本题0命中'),
     ('RK-05','名称模糊查重','SequenceMatcher相似度≥80%进入人工复核；复核独立法人只留观察标记，不合并'),
     ('RK-06','边界控制','单建任务不得进行集团多法人合并、字段冲突仲裁或旧版本覆盖'),
    ]
    write_table(ws, '附件05-3 查重规则与边界', ['规则编号','主题','权威口径'], rows, [10,28,96])
    ws = wb.create_sheet('查重结果')
    rows = [
     ('供应商全称精确', SUPPLIER_NAME, len(EXACT_NAME), '通过'),
     ('统一社会信用代码精确', USCC, len(EXACT_USCC), '通过'),
     ('纳税人识别号精确', USCC, len(EXACT_TAX), '通过'),
     ('主银行账户精确', PRIMARY_ACCOUNT, len(EXACT_BANK), '通过'),
     ('名称模糊≥80%', FUZZY_TOP[1]['name'], len(FUZZY), f"复核通过：相似度{FUZZY_TOP[0]*100:.1f}%；信用代码/法代/地址/账户均不同，判定独立法人"),
    ]
    write_table(ws, '附件05-4 新供应商查重结果', ['查重项','比对值/命中对象','命中数','结论'], rows, [28,52,10,80])
    save_wb(wb, os.path.join(ATT, '附件05_供应商查重与编码台账.xlsx'))

# ============ 交付物 ============
def build_deliverable():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '建档结论总表'
    rows = [
     ('建档结论','创建成功',f'{SUPPLIER_NAME}已建为{SUPPLIER_CODE}；采购可用；付款仅启用主账户'),
     ('供应商编码',SUPPLIER_CODE,'BB/SUP/HZ/TX/2025/0189六段可解码；流水号由0188递增'),
     ('字段完整性',f'{len(REQUIRED_FIELDS)}/{len(REQUIRED_FIELDS)}必填通过',f'48字段六要素；已填46/48={len(FINAL_POPULATED)/len(FIELDS)*100:.1f}%；可选空缺2项允许'),
     ('字段修正闭环',f'{len(CLEANING)}清洗+{len(SUPPLEMENTS)}补录','信用代码大小写、注册资本单位、手机号连字符、银行账号空格；开票电话与付款条款补录'),
     ('银行账户',f"主账户{BANK_ACCOUNTS[0]['passed']}/{BANK_ACCOUNTS[0]['total_checks']}启用",f"备用户{BANK_ACCOUNTS[1]['passed']}/{BANK_ACCOUNTS[1]['total_checks']}不启用；账号18位且联行号校验失败"),
     ('证照档案',f'必备{len(CERT_REQUIRED)}/{len(CERT_REQUIRED)}；全部{len(CERTS)}/{len(CERTS)}','过期0；临期1份OEKO-TEX剩余71天；重传1份后哈希通过'),
     ('查重', '精确命中0；模糊命中1', f"相似度{FUZZY_TOP[0]*100:.1f}%的{FUZZY_TOP[1]['name']}复核为独立法人；不合并"),
     ('评级风控',f'{RATING}；{SCORE_TOTAL}/100',f'试单额度{TRIAL_QUOTA:,}元；观察期{PROBATION_DAYS}天；{PAYMENT_TERMS}'),
     ('建档时效',f'{ELAPSED_HOURS}小时',f'2025-12-01 09:00至2025-12-04 17:00；距首PO截止余{PO_BUFFER_HOURS}小时'),
    ]
    write_table(ws, '建档结论总表｜新准入供应商单建', ['主题','结论','说明'], rows, [18,30,98])
    ws = wb.create_sheet('编码解码')
    rows = [
     ('BB','品牌主体','棉朵BloomBaby'), ('SUP','对象类型','供应商主数据'), ('HZ','注册地','杭州市'),
     ('TX','主营类目','婴童纺织品'), ('2025','建档年份','2025年审批建档'), ('0189','全局流水号',f'存量最大{MAX_SERIAL:04d}+1；停用不回收'),
    ]
    write_table(ws, f'供应商编码{SUPPLIER_CODE}分段解码', ['编码段','含义','本题取值说明'], rows, [14,18,86])
    ws = wb.create_sheet('六要素主数据')
    rows = [(f['element'], f['code'], f['label'], '必填' if f['required'] else '可选', f['final'], f['final_status'], f['rule']) for f in FIELDS]
    write_table(ws, '六要素主数据｜最终入库值', ['要素','字段代码','字段名称','必填级别','入库值','校验状态','校验规则'], rows, [14,28,24,10,42,12,64])
    ws = wb.create_sheet('字段校验记录')
    rows = []
    for f in CLEANING:
        rows.append(('自动清洗', f['element'], f['label'], f['raw'], f['final'], f['rule'], '通过后入库'))
    for f in SUPPLEMENTS:
        rows.append(('人工补录', f['element'], f['label'], '空', f['final'], f['rule'], '2025-12-03 11:20补录，通过后入库'))
    rows += [('汇总','必填字段',len(REQUIRED_FIELDS),'初始通过37/需清洗4/缺失2','最终通过43','规则MD-01~03','闭环'),
             ('汇总','全部字段',len(FIELDS),'已填46；可选空缺2','填充率95.8%','可选空缺允许','闭环')]
    write_table(ws, '字段级校验与补正留痕', ['类型','要素/对象','字段','原值/初始状态','新值/最终状态','规则依据','处理结论'], rows, [12,18,24,32,32,54,30])
    ws = wb.create_sheet('银行账户核验')
    rows = []
    for a in BANK_ACCOUNTS:
        rows.append((a['key'], a['kind'], a['bank'], a['cnaps'], a['account'], a['length'],
                     f"{a['passed']}/{a['total_checks']}", '启用' if a['active'] else '不启用',
                     '；'.join(k for k, v in a['checks'].items() if not v) or '五项全部通过'))
    write_table(ws, '银行账户核验｜付款启用结论', ['账户','类型','开户行','联行号','清洗后账号','位数','通过项','付款状态','失败项/说明'], rows, [10,18,38,16,26,8,10,10,76])
    ws = wb.create_sheet('证照档案挂接')
    rows = [(c['id'], c['name'], c['required'], c['no'], c['expiry'] or '长期有效', c['days_left'] if c['days_left'] is not None else '—', c['expiry_status'], c['mount'], c['hash'], c['final_hash']) for c in CERTS]
    write_table(ws, '证照档案挂接｜8份档案终态', ['档案ID','证照名称','级别','证照编号','到期日','剩余天数','效期状态','挂接节点','SHA256前16位','哈希状态'], rows, [14,30,8,28,12,10,12,42,18,10])
    ws = wb.create_sheet('查重与唯一性')
    rows = [
     ('供应商全称精确',SUPPLIER_NAME,'0命中','通过'), ('统一社会信用代码精确',USCC,'0命中','通过'),
     ('纳税人识别号精确',USCC,'0命中','通过'), ('主银行账户精确',PRIMARY_ACCOUNT,'0命中','通过'),
     ('名称模糊≥80%',FUZZY_TOP[1]['name'],f"1命中；相似度{FUZZY_TOP[0]*100:.1f}%",'复核为独立法人；只留观察标记，不合并不仲裁'),
    ]
    write_table(ws, '查重与唯一性｜精确0命中', ['查重项','比对值/命中对象','结果','结论'], rows, [28,52,24,82])
    ws = wb.create_sheet('评级与风控')
    rows = [(n, s, m) for n, s, m in SCORE_COMPONENTS] + [('合计', SCORE_TOTAL, SCORE_MAX)]
    rows += [('初始评级', RATING, '75~84分映射'), ('试单额度', TRIAL_QUOTA, 'B级=300,000元'), ('观察期', PROBATION_DAYS, 'B级=90天'), ('付款条款', PAYMENT_TERMS, '试单级管控')]
    write_table(ws, '评级与风控｜B（试单级）', ['项目','得分/取值','满分/依据'], rows, [24,30,50])
    ws = wb.create_sheet('审批与生效留痕')
    rows = [(dt, ev, note) for dt, ev, note in EVENT_DT]
    write_table(ws, '审批与生效留痕｜80小时闭环', ['时间','事件','说明'], rows, [20,22,92])
    ws = wb.create_sheet('口径说明')
    rows = [
     ('任务边界','全新供应商单建；不做集团多法人合并、冲突字段仲裁、历史版本迁移或供应商池重编码'),
     ('编码口径','全局流水号不按年份/类目重置；停用编码不回收；本题0189来自0188+1'),
     ('账户口径','联行号校验采用附件03明示的平台加权口径；主账户五项全过才启用付款；备用户失败不阻断建档但不得付款'),
     ('证照口径','必备100%挂接；过期一票否决；90天内临期预警；哈希不一致须重传'),
     ('字段口径','43个必填最终100%通过；5个可选中3个已填、2个允许空缺；全部填充率95.8%'),
     ('查重口径','精确查重任一命中即驳回；模糊命中只做独立法人复核，不进入T3式合并去重'),
    ]
    write_table(ws, '口径说明', ['主题','口径声明'], rows, [18,112])
    save_wb(wb, os.path.join(DEL, '供应商主数据建档工作簿.xlsx'))

build_a1(); build_a2(); build_a3(); build_a4(); build_a5(); build_deliverable()

# ============ stats.json ============
stats = {
 'meta': {'tid': TID, 'brand': BRAND, 'baseline_date': BASELINE.isoformat(), 'approval_id': APPROVAL_ID,
          'supplier': SUPPLIER_NAME, 'supplier_code': SUPPLIER_CODE, 'scenario': '新准入婴童纺织品供应商单建',
          'differentiation': '全新供应商单建；不做集团多法人合并去重或冲突字段仲裁'},
 'encoding': {'pattern': 'BB-SUP-{注册地}-{类目}-{建档年份}-{全局流水}', 'existing_max_serial': MAX_SERIAL,
              'new_serial': NEW_SERIAL, 'segments': {'brand': 'BB', 'object': 'SUP', 'city': CITY_CODE, 'category': CATEGORY_CODE, 'year': CREATE_YEAR, 'serial': f'{NEW_SERIAL:04d}'}},
 'fields': {'total': len(FIELDS), 'required': len(REQUIRED_FIELDS), 'optional': len(OPTIONAL_FIELDS),
            'element_counts': dict(ELEMENT_COUNTS), 'initial_required_valid': len(REQ_INITIAL_VALID),
            'cleaning_actions': [{'code': f['code'], 'raw': str(f['raw']), 'final': str(f['final'])} for f in CLEANING],
            'cleaning_count': len(CLEANING), 'supplements': [f['code'] for f in SUPPLEMENTS], 'supplement_count': len(SUPPLEMENTS),
            'required_final_pass': sum(1 for f in REQUIRED_FIELDS if f['final_valid']),
            'optional_filled': len(OPTIONAL_FILLED), 'optional_empty_allowed': len(OPTIONAL_EMPTY),
            'populated': len(FINAL_POPULATED), 'population_pct': round(len(FINAL_POPULATED)/len(FIELDS)*100, 1)},
 'identity': {'uscc': USCC, 'uscc_valid': valid_uscc(USCC), 'exact_name_matches': len(EXACT_NAME),
              'exact_uscc_matches': len(EXACT_USCC), 'exact_tax_matches': len(EXACT_TAX), 'exact_bank_matches': len(EXACT_BANK)},
 'bank': {'submitted_accounts': len(BANK_ACCOUNTS), 'active_accounts': sum(1 for a in BANK_ACCOUNTS if a['active']),
          'inactive_accounts': sum(1 for a in BANK_ACCOUNTS if not a['active']),
          'primary': {'account': PRIMARY_ACCOUNT, 'length': len(PRIMARY_ACCOUNT), 'cnaps': PRIMARY_CNAPS, 'passed': BANK_ACCOUNTS[0]['passed'], 'total_checks': BANK_ACCOUNTS[0]['total_checks']},
          'backup': {'account': BACKUP_ACCOUNT, 'length': len(BACKUP_ACCOUNT), 'cnaps': BACKUP_CNAPS, 'passed': BANK_ACCOUNTS[1]['passed'], 'total_checks': BANK_ACCOUNTS[1]['total_checks'],
                     'failed_checks': [k for k, v in BANK_ACCOUNTS[1]['checks'].items() if not v]}},
 'certificates': {'total': len(CERTS), 'required': len(CERT_REQUIRED), 'optional': len(CERT_OPTIONAL),
                  'required_attached': sum(1 for c in CERT_REQUIRED if c['attached']), 'all_attached': sum(1 for c in CERTS if c['attached']),
                  'required_completeness_pct': round(sum(1 for c in CERT_REQUIRED if c['attached'])/len(CERT_REQUIRED)*100, 1),
                  'expired': len(CERT_EXPIRED), 'warning_within_90d': len(CERT_WARNING),
                  'warning_items': [{'id': c['id'], 'name': c['name'], 'days_left': c['days_left']} for c in CERT_WARNING],
                  'initial_hash_pass': len(CERTS) - len(CERT_REUPLOAD), 'final_hash_pass': sum(1 for c in CERTS if c['final_hash'] == '通过'),
                  'reuploaded_files': len(CERT_REUPLOAD)},
 'dedupe': {'existing_suppliers': len(LEDGER), 'exact_match_total': len(EXACT_NAME)+len(EXACT_USCC)+len(EXACT_TAX)+len(EXACT_BANK),
            'fuzzy_hits': len(FUZZY), 'fuzzy_top_name': FUZZY_TOP[1]['name'], 'fuzzy_similarity_pct': round(FUZZY_TOP[0]*100, 1),
            'manual_result': '独立法人；不合并'},
 'rating': {'components': [{'name': n, 'score': s, 'max': m} for n, s, m in SCORE_COMPONENTS], 'total_score': SCORE_TOTAL,
            'level': RATING, 'trial_quota_cny': TRIAL_QUOTA, 'probation_days': PROBATION_DAYS, 'payment_terms': PAYMENT_TERMS},
 'timeline': {'accepted_at': EVENTS[0][0], 'activated_at': EVENTS[-1][0], 'elapsed_hours': ELAPSED_HOURS,
              'first_po_deadline': FIRST_PO_DEADLINE.isoformat(sep=' '), 'po_buffer_hours': PO_BUFFER_HOURS},
}
with open(os.path.join(HERE, 'stats.json'), 'w', encoding='utf-8') as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
print('write stats.json', os.path.getsize(os.path.join(HERE, 'stats.json')))
print('code:', SUPPLIER_CODE, 'fields:', len(FINAL_POPULATED), '/', len(FIELDS), 'certs:', len(CERTS), 'bank:', BANK_ACCOUNTS[0]['passed'], '/', BANK_ACCOUNTS[0]['total_checks'])
