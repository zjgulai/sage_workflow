#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037446130241321 创建供应商主数据（P1 meta_hit=true）
# 场景：棉朵BloomBaby集团多法人共用供应商主数据合并去重+冲突字段仲裁+版本留痕。
#       与 wave19 T2（新准入供应商单建）刻意差异：本题是存量档案治理合并，
#       核心是同一统一社会信用代码多编码识别、三类冲突仲裁、旧编码停用映射、
#       在途采购订单/应付余额逐笔迁移勾稽。
# 数字全部由本脚本重算并断言：重复组、停用编码、冲突仲裁、迁移行数/金额、版本审计事件。
import json
import os
import sys
from collections import Counter, defaultdict
from datetime import datetime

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
BASE_DATE = '2025-11-28'
SNAPSHOT_ID = 'SNAP-MDG-20251130-2200'
TARGET_VERSION = 'SUPM-v2025.12.01'
EFFECTIVE_AT = '2025-12-01 00:30'
FREEZE_WINDOW = '2025-11-30 22:00~23:30'

ENTITIES = {
    'LE-HZ': '杭州棉朵母婴用品有限公司',
    'LE-SH': '上海棉朵商贸有限公司',
    'LE-CD': '成都棉朵供应链有限公司',
    'LE-SZ': '深圳棉朵电子商务有限公司',
}
MAIN_ENTITY = 'LE-HZ'

# ============ 统一社会信用代码：按 GB32100 字符集与校验位生成，避免把代码当随机字符串 ============
USCC_CHARS = '0123456789ABCDEFGHJKLMNPQRTUWXY'
USCC_WEIGHTS = [1, 3, 9, 27, 19, 26, 16, 17, 20, 29, 25, 13, 8, 24, 10, 30, 28]


def make_uscc(area6, org9):
    base = '91' + area6 + org9
    assert len(base) == 17
    assert all(c in USCC_CHARS for c in base)
    total = sum(USCC_CHARS.index(c) * w for c, w in zip(base, USCC_WEIGHTS))
    check = USCC_CHARS[(31 - total % 31) % 31]
    return base + check


def valid_uscc(code):
    if len(code) != 18 or any(c not in USCC_CHARS for c in code):
        return False
    return make_uscc_from_base(code[:17]) == code


def make_uscc_from_base(base):
    total = sum(USCC_CHARS.index(c) * w for c, w in zip(base, USCC_WEIGHTS))
    return base + USCC_CHARS[(31 - total % 31) % 31]


U = {
    'G01': make_uscc('330106', 'MA1027384'),
    'G02': make_uscc('320505', 'MA2038495'),
    'G03': make_uscc('330206', 'MA3049586'),
    'G04': make_uscc('440103', 'MA4059678'),
    'G05': make_uscc('330782', 'MA5069789'),
    'G06': make_uscc('441900', 'MA6079890'),
    'G07': make_uscc('330502', 'MA7080901'),
    'G08': make_uscc('370202', 'MA8090012'),
    'G09': make_uscc('330702', 'MA9001123'),
    'G10A': make_uscc('510107', 'MA0112233'),
    'G10B': make_uscc('510704', 'MA0223344'),
}
assert all(valid_uscc(v) for v in U.values())

# ============ 附件02：多法人供应商档案快照（32行） ============
MASTER = []


def add_master(code, entity, name, uscc, category, contact, phone, email, reg_addr,
               invoice_title, bank_name, bank_account, account_name, payment_terms,
               status, source_system, created_at, updated_at, version,
               receiving_addr='', grade='A'):
    MASTER.append({
        'supplier_code': code,
        'legal_entity': entity,
        'legal_entity_name': ENTITIES[entity],
        'supplier_name': name,
        'uscc': uscc,
        'category': category,
        'contact_person': contact,
        'contact_phone': phone,
        'contact_email': email,
        'registered_address': reg_addr,
        'invoice_title': invoice_title,
        'tax_no': uscc,
        'bank_name': bank_name,
        'bank_account': bank_account,
        'account_name': account_name,
        'payment_terms': payment_terms,
        'settlement_currency': 'CNY',
        'quality_grade': grade,
        'status': status,
        'source_system': source_system,
        'created_at': created_at,
        'updated_at': updated_at,
        'archive_version': version,
        'receiving_address': receiving_addr or reg_addr,
    })


# G01 杭州柔芯新材料有限公司：HZ+SH 重复
add_master('HZ-SUP-018', 'LE-HZ', '杭州柔芯新材料有限公司', U['G01'], '纸尿裤SAP芯体',
           '王岚', '13857120001', 'wanglan@rouxin.example.cn', '浙江省杭州市滨江区江陵路88号3幢',
           '杭州柔芯新材料有限公司', '中国银行杭州滨江支行', '3301048800012345678',
           '杭州柔芯新材料有限公司', '月结60天', '在供', 'ERP-HZ', '2024-03-18', '2025-11-12', 'SUPM-v2025.09.30')
add_master('SH-SUP-006', 'LE-SH', '杭州柔芯新材料有限公司', U['G01'], '纸尿裤SAP芯体',
           '王岚', '13957120001', 'wanglan@rouxin.example.cn', '浙江省杭州市滨江区江陵路76号1幢',
           '杭州柔芯新材料有限公司', '招商银行上海分行营业部', '3101048800098765432',
           '杭州柔芯新材料有限公司', '月结45天', '在供', 'ERP-SH', '2024-09-02', '2025-11-20', 'SUPM-v2025.09.30', grade='A-')

# G02 苏州安织纺织科技有限公司：HZ+SH+CD 重复
add_master('HZ-SUP-031', 'LE-HZ', '苏州安织纺织科技有限公司', U['G02'], '婴童纺织面料',
           '陈洁', '13913210002', 'sales@anzhi.example.cn', '江苏省苏州市工业园区金鸡湖大道99号',
           '苏州安织纺织科技有限公司', '交通银行苏州工业园区支行', '3205051100011122233',
           '苏州安织纺织科技有限公司', '月结60天', '在供', 'ERP-HZ', '2024-02-11', '2025-10-30', 'SUPM-v2025.09.30')
add_master('SH-SUP-014', 'LE-SH', '苏州安织纺织有限公司', U['G02'], '婴童纺织面料',
           '陈洁', '13913210003', 'service@anzhi.example.cn', '江苏省苏州市工业园区金鸡湖大道99号',
           '苏州安织纺织有限公司', '浦发银行上海分行', '3101152200044455566',
           '苏州安织纺织科技有限公司', '月结45天', '在供', 'ERP-SH', '2024-06-21', '2025-09-12', 'SUPM-v2025.09.30')
add_master('CD-SUP-009', 'LE-CD', '苏州安织纺织科技有限公司', U['G02'], '婴童纺织面料',
           '李丹', '13913210004', 'contact@anzhi.example.cn', '江苏省苏州市工业园区金鸡湖大道99号',
           '苏州安织纺织科技有限公司', '民生银行成都分行', '5101073300077788899',
           '苏州安织纺织科技有限公司', '月结30天', '在供', 'ERP-CD', '2024-11-08', '2025-11-18', 'SUPM-v2025.09.30')

# G03 宁波贝哺塑业有限公司：SH+CD 重复，按在途业务额选 CD
add_master('SH-SUP-021', 'LE-SH', '宁波贝哺塑业有限公司', U['G03'], '奶瓶与学饮杯',
           '周明', '13857450001', 'zhouming@beibu.example.cn', '浙江省宁波市北仑区大港工业城恒山路18号',
           '宁波贝哺塑料有限公司', '光大银行上海分行', '3101153300012340987',
           '宁波贝哺塑业有限公司', '月结45天', '在供', 'ERP-SH', '2024-04-16', '2025-11-21', 'SUPM-v2025.09.30')
add_master('CD-SUP-016', 'LE-CD', '宁波贝哺塑业有限公司', U['G03'], '奶瓶与学饮杯',
           '陈晨', '13857450002', 'chenchen@beibu.example.cn', '浙江省宁波市北仑区大港工业城恒山路18号',
           '宁波贝哺塑业有限公司', '中国银行宁波北仑支行', '3302065500098761234',
           '宁波贝哺塑业有限公司', '月结60天', '在供', 'ERP-CD', '2024-05-09', '2025-09-10', 'SUPM-v2025.09.30')

# G04 广州初乳食品科技有限公司：HZ+CD 重复
add_master('HZ-SUP-045', 'LE-HZ', '广州初乳食品科技有限公司', U['G04'], '婴幼儿辅食',
           '刘媛', '13602010001', 'sales@churu.example.cn', '广东省广州市荔湾区芳村大道东200号',
           '广州初乳食品科技有限公司', '工商银行广州荔湾支行', '4401032200034567890',
           '广州初乳食品科技有限公司', '月结60天', '在供', 'ERP-HZ', '2024-01-23', '2025-08-15', 'SUPM-v2025.09.30')
add_master('CD-SUP-025', 'LE-CD', '广州初乳食品科技有限公司', U['G04'], '婴幼儿辅食',
           '刘媛', '13602010001', 'service@churu.example.cn', '广东省广州市荔湾区芳村大道东180号',
           '广州初乳食品科技有限公司', '工商银行广州荔湾支行', '4401032200034567890',
           '广州初乳食品科技有限公司', '月结30天', '在供', 'ERP-CD', '2024-10-10', '2025-11-19', 'SUPM-v2025.09.30')

# G05 义乌乐童玩具制造有限公司：SH+SZ 重复，按在途业务额选 SH
add_master('SH-SUP-033', 'LE-SH', '义乌乐童玩具制造有限公司', U['G05'], '早教玩具',
           '楼俊', '13757920001', 'loujun@letong.example.cn', '浙江省金华义乌市佛堂镇塔山路66号',
           '义乌乐童玩具制造有限公司', '浙江稠州商业银行义乌佛堂支行', '3307821100012345555',
           '义乌乐童玩具制造有限公司', '月结45天', '在供', 'ERP-SH', '2024-03-05', '2025-09-28', 'SUPM-v2025.09.30')
add_master('SZ-SUP-012', 'LE-SZ', '义乌乐童玩具制造有限公司', U['G05'], '早教玩具',
           '楼俊', '13757920002', 'loujun@letong.example.cn', '浙江省金华义乌市佛堂镇塔山路66号',
           '义乌乐童玩具制造有限公司', '平安银行深圳分行', '4401058800099991111',
           '义乌乐童玩具制造有限公司', '月结30天', '在供', 'ERP-SZ', '2024-08-17', '2025-11-22', 'SUPM-v2025.09.30')

# G06 东莞安途婴童用品有限公司：HZ+SZ 重复
add_master('HZ-SUP-052', 'LE-HZ', '东莞安途婴童用品有限公司', U['G06'], '出行装备配件',
           '何敏', '13712345001', 'hemin@antu.example.cn', '广东省东莞市长安镇振安中路118号',
           '东莞安途婴童用品有限公司', '建设银行东莞长安支行', '4419003300012346666',
           '东莞安途婴童用品有限公司', '月结60天', '在供', 'ERP-HZ', '2024-02-27', '2025-10-09', 'SUPM-v2025.09.30')
add_master('SZ-SUP-019', 'LE-SZ', '东莞安途婴童用品厂', U['G06'], '出行装备配件',
           '何敏', '13712345001', 'service@antu.example.cn', '广东省东莞市长安镇振安中路118号',
           '东莞安途婴童用品有限公司', '建设银行东莞长安支行', '4419003300012346666',
           '东莞安途婴童用品有限公司', '月结30天', '在供', 'ERP-SZ', '2024-12-03', '2025-11-21', 'SUPM-v2025.09.30')

# G07 湖州云棉家纺有限公司：SH+CD+SZ 重复，按在途业务额选 CD
add_master('SH-SUP-041', 'LE-SH', '湖州云棉家纺有限公司', U['G07'], '床品与隔尿垫',
           '沈洁', '13857280001', 'shenjie@yunmian.example.cn', '浙江省湖州市吴兴区织里镇富民路28号',
           '湖州云棉家用纺织品有限公司', '浙商银行上海分行', '3101151100022228888',
           '湖州云棉家纺有限公司', '月结45天', '在供', 'ERP-SH', '2024-05-19', '2025-09-18', 'SUPM-v2025.09.30')
add_master('CD-SUP-030', 'LE-CD', '湖州云棉家纺有限公司', U['G07'], '床品与隔尿垫',
           '沈洁', '13857280002', 'shenjie@yunmian.example.cn', '浙江省湖州市吴兴区织里镇富民路28号',
           '湖州云棉家纺有限公司', '湖州银行织里支行', '3305021100044447777',
           '湖州云棉家纺有限公司', '月结60天', '在供', 'ERP-CD', '2024-07-22', '2025-10-25', 'SUPM-v2025.09.30')
add_master('SZ-SUP-025', 'LE-SZ', '湖州云棉家纺有限公司', U['G07'], '床品与隔尿垫',
           '沈佳', '13857280003', 'shenjia@yunmian.example.cn', '浙江省湖州市吴兴区织里镇富民路28号',
           '湖州云棉家纺有限公司', '中信银行深圳分行', '4403058800011112222',
           '湖州云棉家纺有限公司', '月结30天', '在供', 'ERP-SZ', '2025-01-13', '2025-11-23', 'SUPM-v2025.09.30')

# G08 青岛海贝洗护用品有限公司：HZ+SH 重复
add_master('HZ-SUP-063', 'LE-HZ', '青岛海贝洗护用品有限公司', U['G08'], '婴童洗护',
           '赵宁', '13853210001', 'zhaoning@haibei.example.cn', '山东省青岛市市南区香港中路76号',
           '青岛海贝洗护用品有限公司', '青岛银行市南支行', '3702021100012348888',
           '青岛海贝洗护用品有限公司', '月结60天', '在供', 'ERP-HZ', '2024-04-02', '2025-10-11', 'SUPM-v2025.09.30')
add_master('SH-SUP-047', 'LE-SH', '青岛海贝洗护用品有限公司', U['G08'], '婴童洗护',
           '赵宁', '13853210002', 'zhaoning@haibei.example.cn', '山东省青岛市市南区香港中路68号',
           '青岛海贝洗护用品有限公司', '上海浦东发展银行青岛分行', '3702025500098767777',
           '青岛海贝洗护用品有限公司', '月结45天', '在供', 'ERP-SH', '2024-09-15', '2025-11-22', 'SUPM-v2025.09.30')

# G09 金华启悦纸品有限公司：SH+CD 同码重复，但银行账户人工裁决未闭环，暂缓合并
add_master('SH-SUP-052', 'LE-SH', '金华启悦纸品有限公司', U['G09'], '纸品与包装',
           '郭涛', '13905790001', 'guotao@qiyue.example.cn', '浙江省金华市婺城区临江东路100号',
           '金华启悦纸品有限公司', '中国银行金华婺城支行', '3307021100011110000',
           '金华启悦纸品有限公司', '月结60天', '在供', 'ERP-SH', '2024-06-12', '2025-08-30', 'SUPM-v2025.09.30')
add_master('CD-SUP-037', 'LE-CD', '金华启悦纸品有限公司', U['G09'], '纸品与包装',
           '郭涛', '13905790002', 'guotao@qiyue.example.cn', '浙江省金华市婺城区临江东路88号',
           '金华启悦纸品有限公司', '工商银行成都分行', '5101072200099990000',
           '金华启悦纸品有限公司成都办事处', '月结45天', '在供', 'ERP-CD', '2024-11-30', '2025-11-21', 'SUPM-v2025.09.30')

# G10 拒绝合并保护样例：名称/联系人相似，但统一社会信用代码不同
add_master('CD-SUP-044', 'LE-CD', '成都安诺护理用品有限公司', U['G10A'], '湿巾与护理用品',
           '唐丽', '13808170001', 'tangli@annuo-cd.example.cn', '四川省成都市武侯区武侯大道88号',
           '成都安诺护理用品有限公司', '成都银行武侯支行', '5101071100055556666',
           '成都安诺护理用品有限公司', '月结45天', '在供', 'ERP-CD', '2024-08-08', '2025-11-10', 'SUPM-v2025.09.30')
add_master('SZ-SUP-031', 'LE-SZ', '绵阳安诺护理科技有限公司', U['G10B'], '湿巾与护理用品',
           '唐丽', '13808170001', 'tangli@annuo-my.example.cn', '四川省绵阳市涪城区临园路东段68号',
           '绵阳安诺护理科技有限公司', '绵阳商业银行涪城支行', '5107041100066667777',
           '绵阳安诺护理科技有限公司', '月结45天', '在供', 'ERP-SZ', '2025-02-18', '2025-11-12', 'SUPM-v2025.09.30')

# 10个非候选供应商：使快照达到32行，且法人分布为 HZ11/SH9/CD7/SZ5
UNAFFECTED = [
    ('HZ-SUP-101', 'LE-HZ', '杭州棉柔卫生用品有限公司', '330106', 'MA1110001', '纸尿裤底膜', '许晴'),
    ('HZ-SUP-102', 'LE-HZ', '嘉兴童安织带有限公司', '330402', 'MA1110002', '织带与辅料', '钱峰'),
    ('HZ-SUP-103', 'LE-HZ', '上海启蒙纸品有限公司', '310115', 'MA1110003', '纸品包装', '唐敏'),
    ('HZ-SUP-104', 'LE-HZ', '无锡净护日化有限公司', '320211', 'MA1110004', '洗护原料', '许静'),
    ('HZ-SUP-105', 'LE-HZ', '温州贝乐玩具有限公司', '330304', 'MA1110005', '塑胶玩具', '林立'),
    ('HZ-SUP-106', 'LE-HZ', '佛山婴安五金有限公司', '440605', 'MA1110006', '五金连接件', '梁浩'),
    ('SH-SUP-101', 'LE-SH', '南京云棉服饰有限公司', '320102', 'MA1110007', '婴童服饰', '吴霜'),
    ('SH-SUP-102', 'LE-SH', '天津哺喂科技有限公司', '120116', 'MA1110008', '喂养用品', '孙倩'),
    ('CD-SUP-101', 'LE-CD', '重庆贝康包装有限公司', '500107', 'MA1110009', '包装制品', '周航'),
    ('SZ-SUP-101', 'LE-SZ', '厦门海棉母婴用品有限公司', '350206', 'MA1110010', '母婴耗材', '陈露'),
]
for idx, (code, ent, name, area, org, cat, contact) in enumerate(UNAFFECTED, 1):
    uscc = make_uscc(area, org)
    add_master(code, ent, name, uscc, cat, contact, f'1390000{idx:04d}',
               f'contact{idx}@supplier.example.cn', f'{name.replace("有限公司", "")}产业园区{idx}号',
               name, '供应商开户行', f'62220000{idx:08d}', name, '月结45天', '在供',
               'ERP-' + ent[-2:], '2024-01-15', '2025-10-15', 'SUPM-v2025.09.30')

BY_CODE = {r['supplier_code']: r for r in MASTER}
assert len(MASTER) == 32
assert len(BY_CODE) == 32
assert len({r['uscc'] for r in MASTER}) == 21  # 9个同码重复组各1码 + G10两个独立码 + 10个非候选唯一码
assert all(valid_uscc(r['uscc']) for r in MASTER)
assert Counter(r['legal_entity'] for r in MASTER) == {'LE-HZ': 11, 'LE-SH': 9, 'LE-CD': 7, 'LE-SZ': 5}

# ============ 候选重复组 ============
GROUPS = [
    {'group_id': 'G01', 'records': ['HZ-SUP-018', 'SH-SUP-006'], 'trigger': '统一社会信用代码完全一致'},
    {'group_id': 'G02', 'records': ['HZ-SUP-031', 'SH-SUP-014', 'CD-SUP-009'], 'trigger': '统一社会信用代码完全一致'},
    {'group_id': 'G03', 'records': ['SH-SUP-021', 'CD-SUP-016'], 'trigger': '统一社会信用代码完全一致'},
    {'group_id': 'G04', 'records': ['HZ-SUP-045', 'CD-SUP-025'], 'trigger': '统一社会信用代码完全一致'},
    {'group_id': 'G05', 'records': ['SH-SUP-033', 'SZ-SUP-012'], 'trigger': '统一社会信用代码完全一致'},
    {'group_id': 'G06', 'records': ['HZ-SUP-052', 'SZ-SUP-019'], 'trigger': '统一社会信用代码完全一致'},
    {'group_id': 'G07', 'records': ['SH-SUP-041', 'CD-SUP-030', 'SZ-SUP-025'], 'trigger': '统一社会信用代码完全一致'},
    {'group_id': 'G08', 'records': ['HZ-SUP-063', 'SH-SUP-047'], 'trigger': '统一社会信用代码完全一致'},
    {'group_id': 'G09', 'records': ['SH-SUP-052', 'CD-SUP-037'], 'trigger': '统一社会信用代码完全一致'},
    {'group_id': 'G10', 'records': ['CD-SUP-044', 'SZ-SUP-031'], 'trigger': '名称相似+同联系人，需防误并'},
]
GROUP_BY_CODE = {c: g['group_id'] for g in GROUPS for c in g['records']}
CANDIDATE_CODES = set(GROUP_BY_CODE)
assert len(CANDIDATE_CODES) == 22

# ============ 附件04：采购订单与应付余额 ============
# po_no, entity, supplier_code, date, category, total, received, open, status
PO_SRC = [
    ('PO-260101', 'LE-HZ', 'HZ-SUP-018', '2025-11-08', '纸尿裤SAP芯体', 120000, 30000, 90000, '部分收货'),
    ('PO-260102', 'LE-SH', 'SH-SUP-006', '2025-11-10', '纸尿裤SAP芯体', 80000, 0, 80000, '已审批未收货'),
    ('PO-260103', 'LE-SH', 'SH-SUP-006', '2025-11-14', '纸尿裤SAP芯体', 65000, 15000, 50000, '部分收货'),
    ('PO-260104', 'LE-SH', 'SH-SUP-006', '2025-11-18', '纸尿裤SAP芯体', 75000, 0, 75000, '已审批未收货'),
    ('PO-260105', 'LE-HZ', 'HZ-SUP-031', '2025-11-06', '婴童纺织面料', 100000, 40000, 60000, '部分收货'),
    ('PO-260106', 'LE-SH', 'SH-SUP-014', '2025-11-11', '婴童纺织面料', 70000, 0, 70000, '已审批未收货'),
    ('PO-260107', 'LE-CD', 'CD-SUP-009', '2025-11-15', '婴童纺织面料', 55000, 15000, 40000, '部分收货'),
    ('PO-260108', 'LE-SH', 'SH-SUP-021', '2025-11-09', '奶瓶与学饮杯', 42000, 0, 42000, '已审批未收货'),
    ('PO-260109', 'LE-CD', 'CD-SUP-016', '2025-11-13', '奶瓶与学饮杯', 90000, 20000, 70000, '部分收货'),
    ('PO-260110', 'LE-HZ', 'HZ-SUP-045', '2025-11-07', '婴幼儿辅食', 75000, 15000, 60000, '部分收货'),
    ('PO-260111', 'LE-CD', 'CD-SUP-025', '2025-11-16', '婴幼儿辅食', 38000, 8000, 30000, '部分收货'),
    ('PO-260112', 'LE-SH', 'SH-SUP-033', '2025-11-05', '早教玩具', 88000, 0, 88000, '已审批未收货'),
    ('PO-260113', 'LE-SZ', 'SZ-SUP-012', '2025-11-17', '早教玩具', 52000, 12000, 40000, '部分收货'),
    ('PO-260114', 'LE-HZ', 'HZ-SUP-052', '2025-11-12', '出行装备配件', 64000, 0, 64000, '已审批未收货'),
    ('PO-260115', 'LE-SZ', 'SZ-SUP-019', '2025-11-19', '出行装备配件', 36000, 6000, 30000, '部分收货'),
    ('PO-260116', 'LE-SH', 'SH-SUP-041', '2025-11-10', '床品与隔尿垫', 44000, 4000, 40000, '部分收货'),
    ('PO-260117', 'LE-CD', 'CD-SUP-030', '2025-11-15', '床品与隔尿垫', 82000, 22000, 60000, '部分收货'),
    ('PO-260118', 'LE-SZ', 'SZ-SUP-025', '2025-11-20', '床品与隔尿垫', 33000, 3000, 30000, '部分收货'),
    ('PO-260119', 'LE-HZ', 'HZ-SUP-063', '2025-11-08', '婴童洗护', 58000, 8000, 50000, '部分收货'),
    ('PO-260120', 'LE-SH', 'SH-SUP-047', '2025-11-18', '婴童洗护', 46000, 6000, 40000, '部分收货'),
    ('PO-260121', 'LE-SH', 'SH-SUP-052', '2025-11-13', '纸品与包装', 40000, 10000, 30000, '部分收货'),
    ('PO-260122', 'LE-CD', 'CD-SUP-037', '2025-11-19', '纸品与包装', 28000, 8000, 20000, '部分收货'),
    ('PO-260123', 'LE-CD', 'CD-SUP-044', '2025-11-16', '湿巾与护理用品', 24000, 6000, 18000, '部分收货'),
    ('PO-260124', 'LE-HZ', 'HZ-SUP-101', '2025-11-11', '纸尿裤底膜', 30000, 5000, 25000, '部分收货'),
    ('PO-260125', 'LE-SH', 'SH-SUP-101', '2025-11-18', '婴童服饰', 40000, 8000, 32000, '部分收货'),
    ('PO-260126', 'LE-SH', 'SH-SUP-006', '2025-09-28', '纸尿裤SAP芯体', 20000, 20000, 0, '已关闭'),
    ('PO-260127', 'LE-CD', 'CD-SUP-009', '2025-09-30', '婴童纺织面料', 15000, 15000, 0, '已关闭'),
    ('PO-260128', 'LE-SZ', 'SZ-SUP-012', '2025-10-02', '早教玩具', 12000, 12000, 0, '已关闭'),
]
OPEN_PO_STATUSES = {'已审批未收货', '部分收货'}
PO = [dict(zip(['po_no', 'legal_entity', 'supplier_code', 'order_date', 'category', 'total_amount', 'received_amount', 'open_amount', 'status'], r)) for r in PO_SRC]
assert len(PO) == 28
assert all(r['open_amount'] == r['total_amount'] - r['received_amount'] for r in PO)

# inv_no, entity, supplier_code, invoice_date, invoice_amount, paid_amount, open_balance, due_date, status
AP_SRC = [
    ('INV-260101', 'LE-HZ', 'HZ-SUP-018', '2025-10-31', 50000, 20000, 30000, '2025-12-30', '未结清'),
    ('INV-260102', 'LE-SH', 'SH-SUP-006', '2025-11-02', 30000, 8000, 22000, '2025-12-17', '未结清'),
    ('INV-260103', 'LE-SH', 'SH-SUP-006', '2025-11-12', 25000, 7000, 18000, '2025-12-27', '未结清'),
    ('INV-260104', 'LE-HZ', 'HZ-SUP-031', '2025-10-30', 40000, 20000, 20000, '2025-12-29', '未结清'),
    ('INV-260105', 'LE-SH', 'SH-SUP-014', '2025-11-04', 25000, 10000, 15000, '2025-12-19', '未结清'),
    ('INV-260106', 'LE-CD', 'CD-SUP-009', '2025-11-09', 18000, 8000, 10000, '2025-12-09', '未结清'),
    ('INV-260107', 'LE-SH', 'SH-SUP-021', '2025-11-03', 20000, 8000, 12000, '2025-12-18', '未结清'),
    ('INV-260108', 'LE-CD', 'CD-SUP-016', '2025-11-05', 60000, 15000, 45000, '2026-01-04', '未结清'),
    ('INV-260109', 'LE-HZ', 'HZ-SUP-045', '2025-10-29', 30000, 12000, 18000, '2025-12-28', '未结清'),
    ('INV-260110', 'LE-CD', 'CD-SUP-025', '2025-11-07', 20000, 6000, 14000, '2025-12-07', '未结清'),
    ('INV-260111', 'LE-SH', 'SH-SUP-033', '2025-11-01', 40000, 12000, 28000, '2025-12-16', '未结清'),
    ('INV-260112', 'LE-SZ', 'SZ-SUP-012', '2025-11-08', 25000, 8000, 17000, '2025-12-08', '未结清'),
    ('INV-260113', 'LE-HZ', 'HZ-SUP-052', '2025-11-02', 25000, 10000, 15000, '2026-01-01', '未结清'),
    ('INV-260114', 'LE-SZ', 'SZ-SUP-019', '2025-11-10', 18000, 8000, 10000, '2025-12-10', '未结清'),
    ('INV-260115', 'LE-SH', 'SH-SUP-041', '2025-11-05', 15000, 6000, 9000, '2025-12-20', '未结清'),
    ('INV-260116', 'LE-CD', 'CD-SUP-030', '2025-11-06', 35000, 13000, 22000, '2026-01-05', '未结清'),
    ('INV-260117', 'LE-SZ', 'SZ-SUP-025', '2025-11-12', 12000, 4000, 8000, '2025-12-12', '未结清'),
    ('INV-260118', 'LE-HZ', 'HZ-SUP-063', '2025-10-30', 32000, 12000, 20000, '2025-12-29', '未结清'),
    ('INV-260119', 'LE-SH', 'SH-SUP-047', '2025-11-09', 28000, 12000, 16000, '2025-12-24', '未结清'),
    ('INV-260120', 'LE-SH', 'SH-SUP-052', '2025-11-06', 28000, 8000, 20000, '2026-01-05', '未结清'),
    ('INV-260121', 'LE-CD', 'CD-SUP-037', '2025-11-11', 22000, 7000, 15000, '2025-12-26', '未结清'),
    ('INV-260122', 'LE-CD', 'CD-SUP-044', '2025-11-13', 12000, 5000, 7000, '2025-12-28', '未结清'),
    ('INV-260123', 'LE-HZ', 'HZ-SUP-101', '2025-11-04', 30000, 9000, 21000, '2025-12-19', '未结清'),
    ('INV-260124', 'LE-SH', 'SH-SUP-101', '2025-11-12', 22000, 8000, 14000, '2025-12-27', '未结清'),
    ('INV-260125', 'LE-SH', 'SH-SUP-006', '2025-09-30', 30000, 30000, 0, '2025-11-29', '已结清'),
    ('INV-260126', 'LE-CD', 'CD-SUP-025', '2025-10-05', 11000, 11000, 0, '2025-12-04', '已结清'),
    ('INV-260127', 'LE-SH', 'SH-SUP-047', '2025-10-08', 9000, 9000, 0, '2025-12-07', '已结清'),
]
AP = [dict(zip(['inv_no', 'legal_entity', 'supplier_code', 'invoice_date', 'invoice_amount', 'paid_amount', 'open_balance', 'due_date', 'status'], r)) for r in AP_SRC]
assert len(AP) == 27
assert all(r['open_balance'] == r['invoice_amount'] - r['paid_amount'] for r in AP)

# ============ 存续档选择：先算每个编码的在途业务额 ============
def po_open_rows():
    return [r for r in PO if r['status'] in OPEN_PO_STATUSES and r['open_amount'] > 0]


def ap_open_rows():
    return [r for r in AP if r['status'] == '未结清' and r['open_balance'] > 0]


OPEN_BUSINESS = defaultdict(int)
for r in po_open_rows():
    OPEN_BUSINESS[r['supplier_code']] += r['open_amount']
for r in ap_open_rows():
    OPEN_BUSINESS[r['supplier_code']] += r['open_balance']


def choose_survivor(records):
    hz = [c for c in records if BY_CODE[c]['legal_entity'] == MAIN_ENTITY]
    if hz:
        return hz[0], 'MDG-04A：含集团主责法人杭州主体，杭州档案为存续档'
    ranked = sorted(records, key=lambda c: (-OPEN_BUSINESS[c], BY_CODE[c]['created_at'], c))
    winner = ranked[0]
    return winner, 'MDG-04B：无杭州主体，取在途业务额最高法人档案'


for g in GROUPS:
    same = len({BY_CODE[c]['uscc'] for c in g['records']}) == 1
    g['same_uscc'] = same
    if same:
        sv, reason = choose_survivor(g['records'])
        g['survivor'] = sv
        g['survivor_reason'] = reason
    else:
        g['survivor'] = ''
        g['survivor_reason'] = 'MDG-02：统一社会信用代码不同，不得合并'

EXPECTED_SURVIVOR = {
    'G01': 'HZ-SUP-018', 'G02': 'HZ-SUP-031', 'G03': 'CD-SUP-016', 'G04': 'HZ-SUP-045',
    'G05': 'SH-SUP-033', 'G06': 'HZ-SUP-052', 'G07': 'CD-SUP-030', 'G08': 'HZ-SUP-063',
    'G09': 'SH-SUP-052',
}
assert {g['group_id']: g['survivor'] for g in GROUPS if g['same_uscc']} == EXPECTED_SURVIVOR
assert OPEN_BUSINESS['SH-SUP-021'] == 54000 and OPEN_BUSINESS['CD-SUP-016'] == 115000
assert OPEN_BUSINESS['SH-SUP-033'] == 116000 and OPEN_BUSINESS['SZ-SUP-012'] == 57000
assert OPEN_BUSINESS['SH-SUP-041'] == 49000 and OPEN_BUSINESS['CD-SUP-030'] == 82000 and OPEN_BUSINESS['SZ-SUP-025'] == 38000
assert OPEN_BUSINESS['SH-SUP-052'] == 50000 and OPEN_BUSINESS['CD-SUP-037'] == 35000

# ============ 附件05：字段冲突、证据时间与人工裁决 ============
# candidates: (supplier_code, evidence_time, evidence_note)
CONFLICT_DEFS = [
    ('CF-G01-A', 'G01', 'registered_address', 'A法定登记类', [('HZ-SUP-018', '2025-11-10', '工商佐证一致'), ('SH-SUP-006', '2025-07-15', '旧址未年报更新')]),
    ('CF-G01-B', 'G01', 'contact_phone', 'B运营联系类', [('HZ-SUP-018', '2025-10-18', 'ERP-HZ联系人复核'), ('SH-SUP-006', '2025-11-20', '供应商门户自助更新')]),
    ('CF-G01-C', 'G01', 'bank_account', 'C资金风险类', [('HZ-SUP-018', '2025-11-12', '银行核验有效'), ('SH-SUP-006', '2025-10-30', '银行核验有效')]),
    ('CF-G02-A', 'G02', 'supplier_name', 'A法定登记类', [('HZ-SUP-031', '2025-10-30', '工商佐证一致'), ('SH-SUP-014', '2025-09-12', '旧简称'), ('CD-SUP-009', '2025-11-18', '工商佐证一致')]),
    ('CF-G02-B', 'G02', 'contact_email', 'B运营联系类', [('HZ-SUP-031', '2025-10-01', '采购复核'), ('SH-SUP-014', '2025-09-12', '历史档案'), ('CD-SUP-009', '2025-11-18', '供应商门户自助更新')]),
    ('CF-G02-C', 'G02', 'bank_account', 'C资金风险类', [('HZ-SUP-031', '2025-11-08', '银行核验有效'), ('SH-SUP-014', '2025-10-28', '银行核验有效'), ('CD-SUP-009', '2025-11-15', '银行核验有效')]),
    ('CF-G03-A', 'G03', 'invoice_title', 'A法定登记类', [('SH-SUP-021', '2025-08-18', '旧营业执照标题'), ('CD-SUP-016', '2025-11-05', '工商佐证一致')]),
    ('CF-G03-B', 'G03', 'contact_person', 'B运营联系类', [('SH-SUP-021', '2025-11-21', '供应商门户自助更新'), ('CD-SUP-016', '2025-09-10', '采购复核')]),
    ('CF-G03-C', 'G03', 'bank_account', 'C资金风险类', [('SH-SUP-021', '2025-11-01', '银行核验有效'), ('CD-SUP-016', '2025-11-14', '银行核验有效')]),
    ('CF-G04-A', 'G04', 'registered_address', 'A法定登记类', [('HZ-SUP-045', '2025-11-03', '工商佐证一致'), ('CD-SUP-025', '2025-06-18', '旧址未年报更新')]),
    ('CF-G04-B', 'G04', 'contact_email', 'B运营联系类', [('HZ-SUP-045', '2025-08-15', '历史档案'), ('CD-SUP-025', '2025-11-19', '供应商门户自助更新')]),
    ('CF-G04-C', 'G04', 'payment_terms', 'C资金风险类', [('HZ-SUP-045', '2025-11-04', '集团框架协议'), ('CD-SUP-025', '2025-10-02', '区域临时合同')]),
    ('CF-G05-A', 'G05', 'registered_address', 'A法定登记类', [('SH-SUP-033', '2025-11-02', '工商佐证一致'), ('SZ-SUP-012', '2025-05-20', '旧址未年报更新')]),
    ('CF-G05-B', 'G05', 'contact_phone', 'B运营联系类', [('SH-SUP-033', '2025-09-28', '采购复核'), ('SZ-SUP-012', '2025-11-22', '供应商门户自助更新')]),
    ('CF-G05-C', 'G05', 'bank_account', 'C资金风险类', [('SH-SUP-033', '2025-11-11', '银行核验有效'), ('SZ-SUP-012', '2025-11-03', '银行核验有效')]),
    ('CF-G06-A', 'G06', 'supplier_name', 'A法定登记类', [('HZ-SUP-052', '2025-10-09', '工商佐证一致'), ('SZ-SUP-019', '2025-07-19', '旧厂名')]),
    ('CF-G06-B', 'G06', 'contact_email', 'B运营联系类', [('HZ-SUP-052', '2025-10-09', '采购复核'), ('SZ-SUP-019', '2025-11-21', '供应商门户自助更新')]),
    ('CF-G06-C', 'G06', 'payment_terms', 'C资金风险类', [('HZ-SUP-052', '2025-11-05', '集团框架协议'), ('SZ-SUP-019', '2025-10-12', '区域临时合同')]),
    ('CF-G07-A', 'G07', 'invoice_title', 'A法定登记类', [('SH-SUP-041', '2025-08-11', '旧营业执照标题'), ('CD-SUP-030', '2025-10-25', '工商佐证一致'), ('SZ-SUP-025', '2025-11-23', '工商佐证一致')]),
    ('CF-G07-B', 'G07', 'contact_person', 'B运营联系类', [('SH-SUP-041', '2025-09-18', '历史档案'), ('CD-SUP-030', '2025-10-25', '采购复核'), ('SZ-SUP-025', '2025-11-23', '供应商门户自助更新')]),
    ('CF-G07-C', 'G07', 'bank_account', 'C资金风险类', [('SH-SUP-041', '2025-10-29', '银行核验有效'), ('CD-SUP-030', '2025-11-16', '银行核验有效'), ('SZ-SUP-025', '2025-11-20', '银行核验有效')]),
    ('CF-G08-A', 'G08', 'registered_address', 'A法定登记类', [('HZ-SUP-063', '2025-10-11', '工商佐证一致'), ('SH-SUP-047', '2025-06-16', '旧址未年报更新')]),
    ('CF-G08-B', 'G08', 'contact_phone', 'B运营联系类', [('HZ-SUP-063', '2025-10-11', '采购复核'), ('SH-SUP-047', '2025-11-22', '供应商门户自助更新')]),
    ('CF-G08-C', 'G08', 'bank_account', 'C资金风险类', [('HZ-SUP-063', '2025-11-13', '银行核验有效'), ('SH-SUP-047', '2025-11-06', '银行核验有效')]),
    ('CF-G09-A', 'G09', 'registered_address', 'A法定登记类', [('SH-SUP-052', '2025-11-01', '工商佐证一致'), ('CD-SUP-037', '2025-06-20', '旧址未年报更新')]),
    ('CF-G09-B', 'G09', 'contact_phone', 'B运营联系类', [('SH-SUP-052', '2025-08-30', '采购复核'), ('CD-SUP-037', '2025-11-21', '供应商门户自助更新')]),
    ('CF-G09-C', 'G09', 'bank_account', 'C资金风险类', [('SH-SUP-052', '2025-08-30', '银行核验已过期'), ('CD-SUP-037', '2025-11-21', '账户名与供应商法定名称不一致')]),
]

MANUAL_DECISIONS = {
    'CF-G01-C': ('HZ-SUP-018', '集团采购主协议约定杭州主收款账户，账户名一致且核验最新', '财务共享中心-周谨', '2025-11-27 16:20'),
    'CF-G02-C': ('HZ-SUP-031', '三地账户均有效，按集团框架协议保留杭州主账户', '财务共享中心-周谨', '2025-11-27 16:24'),
    'CF-G03-C': ('CD-SUP-016', '存续档为成都档案且账户名一致，上海账户降为历史只读', '财务共享中心-周谨', '2025-11-27 16:29'),
    'CF-G04-C': ('HZ-SUP-045', '集团框架协议月结60天优先于区域临时合同', '采购运营-林澈', '2025-11-27 16:34'),
    'CF-G05-C': ('SH-SUP-033', '存续档为上海档案且义乌主账户核验有效', '财务共享中心-周谨', '2025-11-27 16:38'),
    'CF-G06-C': ('HZ-SUP-052', '集团框架协议月结60天优先于深圳临时合同', '采购运营-林澈', '2025-11-27 16:42'),
    'CF-G07-C': ('CD-SUP-030', '存续档为成都档案且湖州主账户核验有效', '财务共享中心-周谨', '2025-11-27 16:47'),
    'CF-G08-C': ('HZ-SUP-063', '存续档为杭州档案且青岛主账户核验有效', '财务共享中心-周谨', '2025-11-27 16:51'),
}

CONFLICTS = []
for cid, gid, field, klass, candidates in CONFLICT_DEFS:
    rows = []
    for code, etime, note in candidates:
        rows.append({
            'supplier_code': code,
            'legal_entity': BY_CODE[code]['legal_entity'],
            'value': BY_CODE[code][field],
            'evidence_time': etime,
            'evidence_note': note,
        })
    CONFLICTS.append({
        'conflict_id': cid, 'group_id': gid, 'field': field, 'class': klass,
        'candidates': rows,
    })
assert len(CONFLICTS) == 27
assert Counter(c['class'] for c in CONFLICTS) == {'A法定登记类': 9, 'B运营联系类': 9, 'C资金风险类': 9}


def resolve_conflicts():
    for c in CONFLICTS:
        g = next(x for x in GROUPS if x['group_id'] == c['group_id'])
        if c['class'].startswith('A'):
            sel = next(r for r in c['candidates'] if r['supplier_code'] == g['survivor'])
            c['mechanism'] = 'A类：以存续法人档案为准，并用工商佐证复核'
            c['decision_basis'] = 'MDG-05'
        elif c['class'].startswith('B'):
            sel = max(c['candidates'], key=lambda r: (r['evidence_time'], r['supplier_code']))
            c['mechanism'] = 'B类：证据时间最新值优先'
            c['decision_basis'] = 'MDG-06'
        else:
            decision = MANUAL_DECISIONS.get(c['conflict_id'])
            if decision:
                sel = next(r for r in c['candidates'] if r['supplier_code'] == decision[0])
                c['mechanism'] = 'C类：人工裁决'
                c['decision_basis'] = 'MDG-07+' + decision[2]
                c['manual_reason'] = decision[1]
                c['manual_approver'] = decision[2]
                c['manual_time'] = decision[3]
            else:
                sel = None
                c['mechanism'] = 'C类：人工裁决（未闭环）'
                c['decision_basis'] = 'MDG-07'
                c['manual_reason'] = '上海账户核验过期且成都账户名不一致，资金字段未裁决'
                c['manual_approver'] = ''
                c['manual_time'] = ''
        if sel:
            c['selected_code'] = sel['supplier_code']
            c['selected_value'] = sel['value']
            c['resolution_status'] = '规则已定'
        else:
            c['selected_code'] = ''
            c['selected_value'] = ''
            c['resolution_status'] = '待人工裁决'


resolve_conflicts()
PENDING_GROUPS = {
    g['group_id'] for g in GROUPS if g['same_uscc'] and any(
        c['group_id'] == g['group_id'] and c['class'].startswith('C') and c['resolution_status'] == '待人工裁决'
        for c in CONFLICTS
    )
}
assert PENDING_GROUPS == {'G09'}
for g in GROUPS:
    if not g['same_uscc']:
        g['decision'] = '拒绝合并'
        g['decision_reason'] = '统一社会信用代码不同；名称相似与同联系人不足以合并'
    elif g['group_id'] in PENDING_GROUPS:
        g['decision'] = '暂缓合并'
        g['decision_reason'] = 'C类资金字段未裁决，按MDG-07不得执行合并'
    else:
        g['decision'] = '执行合并'
        g['decision_reason'] = '同一代码多编码且三类冲突均已闭环'

for c in CONFLICTS:
    g = next(x for x in GROUPS if x['group_id'] == c['group_id'])
    if g['decision'] == '执行合并' and c['resolution_status'] == '规则已定':
        c['apply_status'] = '已应用'
    elif c['resolution_status'] == '规则已定':
        c['apply_status'] = '规则已定-因暂缓未应用'
    else:
        c['apply_status'] = '未应用'

MERGE_GROUPS = [g for g in GROUPS if g['decision'] == '执行合并']
PENDING_GROUP_ROWS = [g for g in GROUPS if g['decision'] == '暂缓合并']
REJECT_GROUPS = [g for g in GROUPS if g['decision'] == '拒绝合并']
assert (len(MERGE_GROUPS), len(PENDING_GROUP_ROWS), len(REJECT_GROUPS)) == (8, 1, 1)

MAPPING = {}
for g in MERGE_GROUPS:
    for code in g['records']:
        if code != g['survivor']:
            MAPPING[code] = g['survivor']
SURVIVORS = {g['survivor']: g for g in MERGE_GROUPS}
assert len(MAPPING) == 10
assert sum(len(g['records']) for g in MERGE_GROUPS) == 18

APPLIED_CONFLICTS = [c for c in CONFLICTS if c['apply_status'] == '已应用']
RULE_DETERMINED = [c for c in CONFLICTS if c['resolution_status'] == '规则已定']
PENDING_CONFLICTS = [c for c in CONFLICTS if c['resolution_status'] == '待人工裁决']
assert len(RULE_DETERMINED) == 26 and len(APPLIED_CONFLICTS) == 24 and len(PENDING_CONFLICTS) == 1
assert len(MANUAL_DECISIONS) == 8

# ============ 合并后主数据与迁移动作 ============
FINAL_MASTERS = []
for g in MERGE_GROUPS:
    base = dict(BY_CODE[g['survivor']])
    for c in CONFLICTS:
        if c['group_id'] == g['group_id'] and c['apply_status'] == '已应用':
            base[c['field']] = c['selected_value']
    base['archive_version'] = TARGET_VERSION
    base['status'] = '在供-集团共享'
    base['merged_from'] = '、'.join(c for c in g['records'] if c != g['survivor'])
    base['effective_at'] = EFFECTIVE_AT
    FINAL_MASTERS.append(base)
assert len(FINAL_MASTERS) == 8


def group_of_code(code):
    return GROUP_BY_CODE.get(code, '')


def po_action(row):
    code = row['supplier_code']
    if code in MAPPING:
        if row['status'] in OPEN_PO_STATUSES and row['open_amount'] > 0:
            return '迁移', MAPPING[code], '在途订单逐笔改挂存续编码，法人/金额/收货进度不变'
        return '不迁移-非在途', code, '已关闭单据仅保留历史原编码'
    if code in SURVIVORS:
        return '已在存续档', code, '原编码即存续编码，无需改挂'
    gid = group_of_code(code)
    if gid == 'G09':
        return '不迁移-暂缓组', code, '资金字段未裁决，冻结迁移'
    if gid == 'G10':
        return '不迁移-拒绝组', code, '统一社会信用代码不同，保持独立档案'
    return '不迁移-非候选', code, '非候选供应商不受影响'


def ap_action(row):
    code = row['supplier_code']
    if code in MAPPING:
        if row['status'] == '未结清' and row['open_balance'] > 0:
            return '迁移', MAPPING[code], '未结清应付逐笔改挂存续编码，法人/发票/金额不变'
        return '不迁移-已结清', code, '已结清余额仅保留历史原编码'
    if code in SURVIVORS:
        return '已在存续档', code, '原编码即存续编码，无需改挂'
    gid = group_of_code(code)
    if gid == 'G09':
        return '不迁移-暂缓组', code, '资金字段未裁决，冻结迁移'
    if gid == 'G10':
        return '不迁移-拒绝组', code, '统一社会信用代码不同，保持独立档案'
    return '不迁移-非候选', code, '非候选供应商不受影响'


for r in PO:
    r['migration_action'], r['after_supplier_code'], r['migration_note'] = po_action(r)
for r in AP:
    r['migration_action'], r['after_supplier_code'], r['migration_note'] = ap_action(r)

PO_MIGRATED = [r for r in PO if r['migration_action'] == '迁移']
AP_MIGRATED = [r for r in AP if r['migration_action'] == '迁移']
PO_TARGET_OPEN = [r for r in PO if r['migration_action'] == '已在存续档' and r['open_amount'] > 0]
AP_TARGET_OPEN = [r for r in AP if r['migration_action'] == '已在存续档' and r['open_balance'] > 0]
assert len(PO_MIGRATED) == 12 and sum(r['open_amount'] for r in PO_MIGRATED) == 567000
assert len(AP_MIGRATED) == 11 and sum(r['open_balance'] for r in AP_MIGRATED) == 151000
assert len(PO_TARGET_OPEN) == 8 and sum(r['open_amount'] for r in PO_TARGET_OPEN) == 542000
assert len(AP_TARGET_OPEN) == 8 and sum(r['open_balance'] for r in AP_TARGET_OPEN) == 198000
assert len(po_open_rows()) == 25 and sum(r['open_amount'] for r in po_open_rows()) == 1234000
assert len(ap_open_rows()) == 24 and sum(r['open_balance'] for r in ap_open_rows()) == 426000
assert all(r['after_supplier_code'] in SURVIVORS for r in PO_MIGRATED + AP_MIGRATED)
assert all(r['migration_action'] != '迁移' for r in PO + AP if group_of_code(r['supplier_code']) in {'G09', 'G10'})

# 迁移后按存续编码汇总：金额零净变化
po_after_by_survivor = defaultdict(int)
ap_after_by_survivor = defaultdict(int)
for r in po_open_rows():
    if r['migration_action'] in {'迁移', '已在存续档'}:
        po_after_by_survivor[r['after_supplier_code']] += r['open_amount']
for r in ap_open_rows():
    if r['migration_action'] in {'迁移', '已在存续档'}:
        ap_after_by_survivor[r['after_supplier_code']] += r['open_balance']
assert sum(po_after_by_survivor.values()) == 1109000
assert sum(ap_after_by_survivor.values()) == 349000
assert dict(po_after_by_survivor) == {
    'HZ-SUP-018': 295000, 'HZ-SUP-031': 170000, 'CD-SUP-016': 112000, 'HZ-SUP-045': 90000,
    'SH-SUP-033': 128000, 'HZ-SUP-052': 94000, 'CD-SUP-030': 130000, 'HZ-SUP-063': 90000,
}
assert dict(ap_after_by_survivor) == {
    'HZ-SUP-018': 70000, 'HZ-SUP-031': 45000, 'CD-SUP-016': 57000, 'HZ-SUP-045': 32000,
    'SH-SUP-033': 45000, 'HZ-SUP-052': 25000, 'CD-SUP-030': 39000, 'HZ-SUP-063': 36000,
}

FINAL_ACTIVE_CODES = len(MASTER) - len(MAPPING)
assert FINAL_ACTIVE_CODES == 22
FINAL_ENTITY_COUNTS = Counter(r['legal_entity'] for r in MASTER if r['supplier_code'] not in MAPPING)
assert FINAL_ENTITY_COUNTS == {'LE-HZ': 11, 'LE-SH': 4, 'LE-CD': 5, 'LE-SZ': 2}

AUDIT_EVENTS = (len(MERGE_GROUPS) + len(APPLIED_CONFLICTS) + len(MAPPING) + len(MAPPING)
                + len(PO_MIGRATED) + len(AP_MIGRATED) + len(FINAL_MASTERS))
assert AUDIT_EVENTS == 83

# ============ xlsx 输出助手 ============
def write_table(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for r_i, row in enumerate(rows, 3):
        for c_i, v in enumerate(row, 1):
            ws.cell(row=r_i, column=c_i, value=v)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'


def save_wb(wb, path):
    wb.save(path)
    assert os.path.getsize(path) > 3000, f'{path} too small'


def money(n):
    return int(n)


# ============ 附件01：治理规则 ============
def build_a1():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '治理规则'
    rows = [
        ('MDG-01', '重复识别主键', '统一社会信用代码经去空格、转大写、校验位验证后完全一致，且供应商编码不同，即列入同一重复候选组；本批次9组同码多编码。', '精确匹配优先于名称相似', '候选组判定'),
        ('MDG-02', '防误并红线', '名称相似、联系人相同、电话相同均不得单独触发合并；统一社会信用代码不同的法人主体必须保持独立档案。', 'G10为拒绝合并保护样例', '候选组判定'),
        ('MDG-03', '候选组闭包', '候选组以同一统一社会信用代码为闭包，不因共同联系人向不同代码外延扩张；候选档案22行，其中20行属于同码组、2行属于防误并组。', '一组一码一闭包', '候选组判定'),
        ('MDG-04', '存续档选择', '含集团主责法人杭州棉朵母婴用品有限公司档案的组，杭州档案为存续档；无杭州主体时，取在途采购订单未收货金额+未结清应付余额合计最高的法人档案；再并列则人工裁决。', '杭州优先；否则在途业务额优先', '存续编码'),
        ('MDG-05', 'A类法定登记字段仲裁', '供应商名称、注册地址、发票抬头、纳税人识别号等法定登记类字段，以存续法人档案为准，并须与工商登记佐证一致；仅作档案确认，不按更新时间倒序覆盖。', '法人档案为准', '冲突字段'),
        ('MDG-06', 'B类运营联系字段仲裁', '联系人、联系电话、联系邮箱、收货地址等运营联系类字段，以证据时间最新值优先；证据须来自供应商门户、采购复核或盖章确认。', '新值优先', '冲突字段'),
        ('MDG-07', 'C类资金风险字段仲裁', '银行账号、开户行、账户名、付款条件、信用额度等资金风险类字段必须人工裁决；裁决未闭环时整组暂缓合并，禁止迁移在途单据。', '人工裁决；未闭环即暂缓', '冲突字段/合并门禁'),
        ('MDG-08', '合并映射与旧编码停用', '非存续编码建立一对一merged_into映射，状态置为停用-已合并，保留只读历史、合并时间、存续编码和回滚指针；禁止删除、禁止重新分配。', '10个旧编码停用', '映射与停用'),
        ('MDG-09', '在途单据迁移', '已审批未收货/部分收货且未收货金额>0的采购订单逐笔迁移；未结清且余额>0的应付余额逐笔迁移；法人、单号、金额、收货/付款进度不变；已关闭/已结清/暂缓组/拒绝组/非候选不迁移。迁移前后总额必须零净变化。', '逐笔衔接+总额零净变化', '采购订单/应付'),
        ('MDG-10', '版本留痕与审批', '冻结先生成全量前镜像快照；存续档生成SUPM-v2025.12.01新版本，停用档保留旧版本终止状态；记录before/after、冲突裁决、映射、停用、单据迁移、发布事件和6节点审批；禁止原地覆盖。', '32行快照+8个新版本+83条审计事件', '版本治理'),
    ]
    write_table(ws, '附件01-1 供应商主数据合并治理规则（MDG-01~10）',
                ['规则编号', '规则主题', '权威口径', '阈值/约束', '适用范围'], rows, [10, 18, 90, 34, 20])

    ws = wb.create_sheet('字段仲裁分类')
    rows = [
        ('A法定登记类', 'supplier_name/registered_address/invoice_title/tax_no', '以存续法人档案为准+工商佐证复核', '错用最新运营回填会覆盖法定登记事实'),
        ('B运营联系类', 'contact_person/contact_phone/contact_email/receiving_address', '证据时间最新值优先', '联系方式是运营变量，不改变法律主体'),
        ('C资金风险类', 'bank_account/bank_name/account_name/payment_terms/credit_limit', '人工裁决；未闭环整组暂缓', '资金字段错误会造成付款路径风险'),
    ]
    write_table(ws, '附件01-2 冲突字段三分类', ['分类', '字段范围', '仲裁规则', '控制原因'], rows, [18, 52, 42, 60])

    ws = wb.create_sheet('编码版本口径')
    rows = [
        ('编码存续', '存续编码沿用原供应商编码，不新造编码；非存续编码merged_into存续编码。'),
        ('旧编码停用', '状态=停用-已合并；保留原创建时间、原版本、停用时间、存续编码、回滚指针；不得删除或再发。'),
        ('版本模型', '前镜像快照覆盖32行；8个存续档生成SUPM-v2025.12.01；18行候选输入中有10行进入停用留痕。'),
        ('审批链', '主数据管理员→采购运营→财务共享→法务合规→信息系统→数据治理负责人，6节点全部批准后发布。'),
        ('冻结窗口', FREEZE_WINDOW + '；发布生效时间' + EFFECTIVE_AT + '。'),
    ]
    write_table(ws, '附件01-3 编码、版本与发布口径', ['主题', '口径'], rows, [20, 110])
    save_wb(wb, os.path.join(ATT, '附件01_供应商主数据合并治理规则.xlsx'))


# ============ 附件02：档案快照 ============
def build_a2():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '供应商档案快照'
    headers = ['供应商编码', '法人主体', '法人名称', '供应商名称', '统一社会信用代码', '供应类目',
               '联系人', '联系电话', '联系邮箱', '注册地址', '发票抬头', '纳税人识别号',
               '开户行', '银行账号', '账户名', '付款条件', '结算币种', '质量等级', '状态',
               '来源系统', '创建日期', '最近更新日期', '档案版本', '收货地址', '候选组']
    rows = []
    for r in sorted(MASTER, key=lambda x: x['supplier_code']):
        rows.append((r['supplier_code'], r['legal_entity'], r['legal_entity_name'], r['supplier_name'], r['uscc'], r['category'],
                     r['contact_person'], r['contact_phone'], r['contact_email'], r['registered_address'], r['invoice_title'], r['tax_no'],
                     r['bank_name'], r['bank_account'], r['account_name'], r['payment_terms'], r['settlement_currency'], r['quality_grade'], r['status'],
                     r['source_system'], r['created_at'], r['updated_at'], r['archive_version'], r['receiving_address'], GROUP_BY_CODE.get(r['supplier_code'], '')))
    write_table(ws, '附件02-1 多法人供应商档案快照（基准日2025-11-28，32行）', headers, rows,
                [14, 10, 26, 28, 22, 18, 10, 15, 28, 42, 30, 22, 30, 24, 30, 12, 10, 10, 12, 12, 12, 14, 18, 42, 10])

    ws = wb.create_sheet('法人分布与口径')
    cnt = Counter(r['legal_entity'] for r in MASTER)
    rows = [(ent, ENTITIES[ent], cnt[ent], '快照行数；不是去重后供应商数') for ent in ['LE-HZ', 'LE-SH', 'LE-CD', 'LE-SZ']]
    rows.append(('合计', '四个法人', len(MASTER), '32行档案快照；候选22行+非候选10行'))
    write_table(ws, '附件02-2 法人分布与快照口径', ['法人主体', '法人名称', '档案行数', '说明'], rows, [12, 30, 12, 58])

    ws = wb.create_sheet('统一代码校验')
    rows = []
    for code in sorted({r['uscc'] for r in MASTER}):
        members = sorted(r['supplier_code'] for r in MASTER if r['uscc'] == code)
        rows.append((code, len(members), '、'.join(members), '校验位合法' if valid_uscc(code) else '校验位非法'))
    write_table(ws, '附件02-3 统一社会信用代码归并视图', ['统一社会信用代码', '档案行数', '供应商编码', 'GB32100校验'], rows, [24, 10, 60, 16])
    save_wb(wb, os.path.join(ATT, '附件02_多法人供应商档案快照.xlsx'))


# ============ 附件03：重复识别与佐证 ============
def build_a3():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '候选重复组'
    rows = []
    for g in GROUPS:
        codes = g['records']
        usccs = sorted({BY_CODE[c]['uscc'] for c in codes})
        rows.append((g['group_id'], '、'.join(codes), len(codes), len(usccs), '是' if len(usccs) == 1 else '否',
                     g['trigger'], '、'.join(sorted({BY_CODE[c]['contact_person'] for c in codes})),
                     '待判定', '统一代码归一化后比对；名称/联系人仅作辅助'))
    write_table(ws, '附件03-1 重复候选组识别底表（10组）',
                ['候选组', '供应商编码集合', '档案行数', '不同统一代码数', '统一代码完全一致', '触发原因', '共同/相似联系人', '候选状态', '说明'],
                rows, [10, 48, 10, 14, 14, 34, 24, 12, 46])

    ws = wb.create_sheet('工商登记佐证')
    rows = []
    registry = {
        'G01': ('杭州柔芯新材料有限公司', '浙江省杭州市滨江区江陵路88号3幢'),
        'G02': ('苏州安织纺织科技有限公司', '江苏省苏州市工业园区金鸡湖大道99号'),
        'G03': ('宁波贝哺塑业有限公司', '浙江省宁波市北仑区大港工业城恒山路18号'),
        'G04': ('广州初乳食品科技有限公司', '广东省广州市荔湾区芳村大道东200号'),
        'G05': ('义乌乐童玩具制造有限公司', '浙江省金华义乌市佛堂镇塔山路66号'),
        'G06': ('东莞安途婴童用品有限公司', '广东省东莞市长安镇振安中路118号'),
        'G07': ('湖州云棉家纺有限公司', '浙江省湖州市吴兴区织里镇富民路28号'),
        'G08': ('青岛海贝洗护用品有限公司', '山东省青岛市市南区香港中路76号'),
        'G09': ('金华启悦纸品有限公司', '浙江省金华市婺城区临江东路100号'),
    }
    for gid in [f'G{i:02d}' for i in range(1, 10)]:
        g = next(x for x in GROUPS if x['group_id'] == gid)
        uscc = BY_CODE[g['records'][0]]['uscc']
        rows.append((uscc, registry[gid][0], registry[gid][1], '存续', '2025-11-25 17:00', gid,
                     '登记名称/地址为A类字段复核依据'))
    rows.append((U['G10A'], '成都安诺护理用品有限公司', '四川省成都市武侯区武侯大道88号', '存续', '2025-11-25 17:00', 'G10', '独立法人主体'))
    rows.append((U['G10B'], '绵阳安诺护理科技有限公司', '四川省绵阳市涪城区临园路东段68号', '存续', '2025-11-25 17:00', 'G10', '独立法人主体'))
    write_table(ws, '附件03-2 工商登记佐证', ['统一社会信用代码', '登记名称', '登记地址', '登记状态', '核验时间', '候选组', '用途'], rows,
                [24, 30, 46, 12, 20, 10, 44])

    ws = wb.create_sheet('银行账户佐证')
    rows = []
    for g in GROUPS[:9]:
        for code in g['records']:
            r = BY_CODE[code]
            if g['group_id'] == 'G09' and code == 'SH-SUP-052':
                status, note = '验证过期', '最后银行核验超过90天，需重新核验'
            elif g['group_id'] == 'G09' and code == 'CD-SUP-037':
                status, note = '户名不一致', '账户名为成都办事处，不等于供应商法定名称'
            else:
                status, note = '有效', '账户名与供应商法定名称一致'
            rows.append((g['group_id'], code, r['bank_name'], r['bank_account'], r['account_name'], status, r['updated_at'], note))
    write_table(ws, '附件03-3 银行账户核验佐证', ['候选组', '供应商编码', '开户行', '银行账号', '账户名', '核验状态', '档案更新时间', '说明'], rows,
                [10, 14, 34, 24, 32, 14, 16, 52])

    ws = wb.create_sheet('防误并样例')
    rows = [
        ('G10', 'CD-SUP-044', U['G10A'], '成都安诺护理用品有限公司', '唐丽', '13808170001', '统一代码不同，不得合并'),
        ('G10', 'SZ-SUP-031', U['G10B'], '绵阳安诺护理科技有限公司', '唐丽', '13808170001', '统一代码不同，不得合并'),
    ]
    write_table(ws, '附件03-4 防误并保护样例', ['候选组', '供应商编码', '统一社会信用代码', '供应商名称', '联系人', '联系电话', '保护结论'], rows,
                [10, 14, 24, 32, 12, 16, 42])
    save_wb(wb, os.path.join(ATT, '附件03_重复识别与工商账户佐证.xlsx'))


# ============ 附件04：在途单据 ============
def build_a4():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '采购订单台账'
    rows = [(r['po_no'], r['legal_entity'], ENTITIES[r['legal_entity']], r['supplier_code'], BY_CODE[r['supplier_code']]['supplier_name'],
             r['order_date'], r['category'], money(r['total_amount']), money(r['received_amount']), money(r['open_amount']), r['status'],
             GROUP_BY_CODE.get(r['supplier_code'], '')) for r in PO]
    write_table(ws, '附件04-1 在途采购订单台账（28行，含3行已关闭对照）',
                ['采购订单号', '法人主体', '法人名称', '供应商编码', '供应商名称', '下单日期', '供应类目', '订单金额', '已收货金额', '未收货金额', '订单状态', '候选组'],
                rows, [14, 10, 26, 14, 30, 13, 18, 12, 12, 12, 15, 10])

    ws = wb.create_sheet('应付余额台账')
    rows = [(r['inv_no'], r['legal_entity'], ENTITIES[r['legal_entity']], r['supplier_code'], BY_CODE[r['supplier_code']]['supplier_name'],
             r['invoice_date'], money(r['invoice_amount']), money(r['paid_amount']), money(r['open_balance']), r['due_date'], r['status'],
             GROUP_BY_CODE.get(r['supplier_code'], '')) for r in AP]
    write_table(ws, '附件04-2 应付余额台账（27行，含3行已结清对照）',
                ['发票/应付编号', '法人主体', '法人名称', '供应商编码', '供应商名称', '发票日期', '发票金额', '已付款金额', '未结清余额', '到期日', '状态', '候选组'],
                rows, [14, 10, 26, 14, 30, 13, 12, 12, 12, 13, 12, 10])

    ws = wb.create_sheet('源系统控制数')
    rows = [
        ('采购订单', len(PO), len(po_open_rows()), sum(r['open_amount'] for r in po_open_rows()), '在途=已审批未收货/部分收货且未收货金额>0；金额单位元'),
        ('应付余额', len(AP), len(ap_open_rows()), sum(r['open_balance'] for r in ap_open_rows()), '未结清=状态未结清且余额>0；金额单位元'),
    ]
    write_table(ws, '附件04-3 源系统控制数', ['对象', '台账行数', '在途/未结清行数', '在途/未结清金额合计', '口径说明'], rows,
                [14, 12, 18, 20, 78])
    save_wb(wb, os.path.join(ATT, '附件04_在途采购订单与应付余额.xlsx'))


# ============ 附件05：仲裁与版本审批 ============
def build_a5():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '冲突候选值'
    rows = []
    for c in CONFLICTS:
        for cand in c['candidates']:
            rows.append((c['conflict_id'], c['group_id'], c['field'], c['class'], cand['supplier_code'], cand['legal_entity'],
                         cand['value'], cand['evidence_time'], cand['evidence_note']))
    write_table(ws, '附件05-1 字段冲突候选值（27个冲突×候选值）',
                ['冲突ID', '候选组', '字段', '仲裁分类', '供应商编码', '法人主体', '候选值', '证据时间', '证据说明'],
                rows, [13, 9, 22, 14, 14, 10, 54, 16, 42])

    ws = wb.create_sheet('人工裁决纪要')
    rows = []
    for c in CONFLICTS:
        if not c['class'].startswith('C'):
            continue
        decision = MANUAL_DECISIONS.get(c['conflict_id'])
        if decision:
            code, reason, approver, dtime = decision
            value = BY_CODE[code][c['field']]
            rows.append((c['conflict_id'], c['group_id'], c['field'], '已裁决', code, value, reason, approver, dtime))
        else:
            rows.append((c['conflict_id'], c['group_id'], c['field'], '未裁决', '', '', c['manual_reason'], '', ''))
    write_table(ws, '附件05-2 C类资金风险字段人工裁决纪要',
                ['冲突ID', '候选组', '字段', '裁决状态', '选定编码', '选定值', '裁决理由', '裁决人', '裁决时间'],
                rows, [13, 9, 18, 12, 14, 40, 62, 24, 20])

    ws = wb.create_sheet('版本审批与窗口')
    rows = [
        ('基准日', BASE_DATE, '供应商档案与在途单据源系统快照日期'),
        ('冻结窗口', FREEZE_WINDOW, '冻结期间禁止新增/修改供应商主数据与供应商编码字段'),
        ('前镜像快照', SNAPSHOT_ID, '覆盖32行供应商档案、10组候选、28行采购订单、27行应付余额'),
        ('目标版本', TARGET_VERSION, '仅8个执行合并组的存续档生成新版本；暂缓/拒绝/非候选不生成新版本'),
        ('发布生效', EFFECTIVE_AT, '发布后旧编码只读停用，单据迁移结果可追溯'),
        ('回滚指针', SNAPSHOT_ID + '::rollback', '回滚只恢复编码映射与主数据版本，不回滚已真实收货/付款事实'),
    ]
    write_table(ws, '附件05-3 版本审批与生效窗口', ['项目', '值', '说明'], rows, [18, 34, 90])

    ws = wb.create_sheet('六节点审批链')
    rows = [
        (1, '主数据管理员', '赵岑', '批准', '2025-11-27 17:10', '重复识别、映射与停用清单完整'),
        (2, '采购运营负责人', '林澈', '批准', '2025-11-27 17:25', '存续档与采购业务连续性确认'),
        (3, '财务共享负责人', '周谨', '批准', '2025-11-27 17:40', '银行账户人工裁决与应付迁移确认'),
        (4, '法务合规负责人', '沈一', '批准', '2025-11-27 17:55', '主体同一性与合同承继风险确认'),
        (5, '信息系统负责人', '顾北', '批准', '2025-11-27 18:10', '冻结、迁移脚本、回滚指针确认'),
        (6, '数据治理负责人', '秦岚', '批准', '2025-11-27 18:30', '版本留痕与审计事件口径确认'),
    ]
    write_table(ws, '附件05-4 六节点审批链', ['序号', '审批节点', '审批人', '结论', '审批时间', '审批意见'], rows,
                [8, 22, 10, 10, 20, 70])
    save_wb(wb, os.path.join(ATT, '附件05_冲突字段仲裁与版本审批.xlsx'))


# ============ 交付物 ============
def build_deliverable():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '合并治理总览'
    overview = [
        ('供应商档案快照', len(MASTER), '32行=候选22行+非候选10行；法人分布HZ11/SH9/CD7/SZ5'),
        ('候选重复组', len(GROUPS), '10组；9组统一代码完全一致，1组为防误并样例'),
        ('执行合并组', len(MERGE_GROUPS), 'G01~G08；输入18行档案→8个存续编码'),
        ('暂缓合并组', len(PENDING_GROUP_ROWS), 'G09：C类资金字段未裁决'),
        ('拒绝合并组', len(REJECT_GROUPS), 'G10：统一社会信用代码不同'),
        ('旧编码停用', len(MAPPING), '10个旧编码建立merged_into映射，禁止删除/再发'),
        ('合并后活跃编码', FINAL_ACTIVE_CODES, '32-10=22；法人分布HZ11/SH4/CD5/SZ2'),
        ('字段冲突', len(CONFLICTS), '27个=A类9+B类9+C类9；规则已定26、已应用24、待裁决1'),
        ('采购订单迁移', f'{len(PO_MIGRATED)}行/{sum(r["open_amount"] for r in PO_MIGRATED):,}元', '另有8行已在存续档542,000元；迁移后合并组在途1,109,000元零净变化'),
        ('应付余额迁移', f'{len(AP_MIGRATED)}行/{sum(r["open_balance"] for r in AP_MIGRATED):,}元', '另有8行已在存续档198,000元；迁移后合并组未结清349,000元零净变化'),
        ('版本留痕', f'{len(FINAL_MASTERS)}个新版本/{AUDIT_EVENTS}条审计事件', '32行前镜像快照+10条停用留痕+6节点审批'),
    ]
    write_table(ws, '集团供应商主数据合并治理总览（基准日2025-11-28）', ['指标', '结果', '勾稽说明'], overview, [24, 30, 92])

    ws = wb.create_sheet('重复组判定')
    rows = []
    for g in GROUPS:
        rows.append((g['group_id'], '、'.join(g['records']), len(g['records']), '是' if g['same_uscc'] else '否',
                     g['decision'], g['survivor'] or '—', g['survivor_reason'],
                     '、'.join(c for c in g['records'] if c != g['survivor'] and g['decision'] == '执行合并') or '—',
                     g['decision_reason']))
    write_table(ws, '重复候选组判定与存续档选择', ['候选组', '档案编码集合', '档案行数', '统一代码一致', '判定', '存续编码', '存续依据', '停用编码', '判定说明'],
                rows, [10, 48, 10, 13, 12, 14, 52, 42, 62])

    ws = wb.create_sheet('合并后主数据')
    headers = ['存续编码', '法人主体', '供应商名称', '统一社会信用代码', '供应类目', '联系人', '联系电话', '联系邮箱',
               '注册地址', '发票抬头', '开户行', '银行账号', '账户名', '付款条件', '质量等级', '状态', '目标版本', '合并来源旧编码', '生效时间']
    rows = []
    for r in sorted(FINAL_MASTERS, key=lambda x: x['supplier_code']):
        rows.append((r['supplier_code'], r['legal_entity'], r['supplier_name'], r['uscc'], r['category'], r['contact_person'], r['contact_phone'], r['contact_email'],
                     r['registered_address'], r['invoice_title'], r['bank_name'], r['bank_account'], r['account_name'], r['payment_terms'], r['quality_grade'],
                     r['status'], r['archive_version'], r['merged_from'], r['effective_at']))
    write_table(ws, '合并后存续供应商主数据（8行）', headers, rows,
                [14, 10, 30, 24, 18, 10, 15, 30, 46, 30, 34, 24, 30, 12, 10, 16, 18, 42, 18])

    ws = wb.create_sheet('冲突字段仲裁')
    rows = []
    for c in CONFLICTS:
        rows.append((c['conflict_id'], c['group_id'], c['field'], c['class'], c['mechanism'], c['selected_code'] or '—',
                     c['selected_value'] or '—', c['resolution_status'], c['apply_status'], c['decision_basis'], c.get('manual_reason', '')))
    write_table(ws, '字段冲突仲裁明细（27行）', ['冲突ID', '候选组', '字段', '分类', '仲裁机制', '选定编码', '选定值', '规则状态', '应用状态', '依据', '人工裁决/暂缓原因'],
                rows, [13, 9, 22, 14, 42, 14, 50, 14, 22, 28, 62])

    ws = wb.create_sheet('映射与停用')
    rows = []
    for old, target in sorted(MAPPING.items()):
        r = BY_CODE[old]
        rows.append((old, r['legal_entity'], r['supplier_name'], r['uscc'], target, BY_CODE[target]['legal_entity'],
                     '停用-已合并', EFFECTIVE_AT, r['archive_version'], TARGET_VERSION, SNAPSHOT_ID + '::rollback', '保留只读历史，禁止删除/再发'))
    write_table(ws, '旧编码合并映射与停用留痕（10行）',
                ['旧编码', '原法人', '供应商名称', '统一社会信用代码', 'merged_into存续编码', '存续法人', '新状态', '停用时间', '原版本', '存续档目标版本', '回滚指针', '留痕要求'],
                rows, [14, 10, 30, 24, 18, 10, 14, 18, 18, 18, 30, 48])

    ws = wb.create_sheet('采购订单迁移')
    rows = []
    for r in PO:
        rows.append((r['po_no'], r['legal_entity'], r['supplier_code'], r['after_supplier_code'], money(r['total_amount']), money(r['received_amount']),
                     money(r['open_amount']), r['status'], r['migration_action'], r['migration_note']))
    rows.append(('合计-迁移行', '', '', '', '', '', sum(r['open_amount'] for r in PO_MIGRATED), '', f'{len(PO_MIGRATED)}行', '迁移前后未收货金额零净变化'))
    write_table(ws, '采购订单逐笔迁移勾稽（28行）',
                ['采购订单号', '法人主体', '迁移前编码', '迁移后编码', '订单金额', '已收货金额', '未收货金额', '状态', '迁移动作', '说明'],
                rows, [14, 10, 14, 14, 12, 12, 12, 15, 18, 68])

    ws = wb.create_sheet('应付余额迁移')
    rows = []
    for r in AP:
        rows.append((r['inv_no'], r['legal_entity'], r['supplier_code'], r['after_supplier_code'], money(r['invoice_amount']), money(r['paid_amount']),
                     money(r['open_balance']), r['status'], r['migration_action'], r['migration_note']))
    rows.append(('合计-迁移行', '', '', '', '', '', sum(r['open_balance'] for r in AP_MIGRATED), '', f'{len(AP_MIGRATED)}行', '迁移前后未结清余额零净变化'))
    write_table(ws, '应付余额逐笔迁移勾稽（27行）',
                ['发票/应付编号', '法人主体', '迁移前编码', '迁移后编码', '发票金额', '已付款金额', '未结清余额', '状态', '迁移动作', '说明'],
                rows, [14, 10, 14, 14, 12, 12, 12, 12, 18, 68])

    ws = wb.create_sheet('迁移汇总勾稽')
    rows = []
    for sv in sorted(SURVIVORS):
        rows.append((sv, GROUP_BY_CODE[sv], money(po_after_by_survivor[sv]), money(ap_after_by_survivor[sv]),
                     money(po_after_by_survivor[sv] + ap_after_by_survivor[sv]),
                     '迁移后存续编码在途业务额；与迁移前同一组总额一致'))
    rows.append(('合计', '8组', money(sum(po_after_by_survivor.values())), money(sum(ap_after_by_survivor.values())),
                 money(sum(po_after_by_survivor.values()) + sum(ap_after_by_survivor.values())), '采购1,109,000+应付349,000=1,458,000，零净变化'))
    write_table(ws, '迁移后存续编码在途业务额勾稽', ['存续编码', '候选组', '采购未收货金额', '应付未结清余额', '合计', '勾稽说明'], rows,
                [16, 10, 18, 18, 16, 70])

    ws = wb.create_sheet('版本留痕审批')
    rows = [
        ('前镜像快照', SNAPSHOT_ID, '32行供应商档案全量快照', '已完成'),
        ('目标版本发布', TARGET_VERSION, '8个存续档生成新版本', '已完成'),
        ('旧编码停用留痕', '10行', 'merged_into+停用时间+回滚指针', '已完成'),
        ('审计事件', AUDIT_EVENTS, '8合并决策+24字段仲裁应用+10映射插入+10停用+12采购迁移+11应付迁移+8版本发布', '已完成'),
        ('冻结窗口', FREEZE_WINDOW, '冻结期内禁止供应商主数据写入', '已执行'),
        ('发布生效', EFFECTIVE_AT, '发布后旧编码只读', '已执行'),
    ]
    for seq, node, person, result, at, comment in [
        (1, '主数据管理员', '赵岑', '批准', '2025-11-27 17:10', '重复识别、映射与停用清单完整'),
        (2, '采购运营负责人', '林澈', '批准', '2025-11-27 17:25', '存续档与采购业务连续性确认'),
        (3, '财务共享负责人', '周谨', '批准', '2025-11-27 17:40', '银行账户人工裁决与应付迁移确认'),
        (4, '法务合规负责人', '沈一', '批准', '2025-11-27 17:55', '主体同一性与合同承继风险确认'),
        (5, '信息系统负责人', '顾北', '批准', '2025-11-27 18:10', '冻结、迁移脚本、回滚指针确认'),
        (6, '数据治理负责人', '秦岚', '批准', '2025-11-27 18:30', '版本留痕与审计事件口径确认')]:
        rows.append((f'审批{seq}', f'{node}/{person}', f'{at} {comment}', result))
    write_table(ws, '版本留痕与六节点审批', ['对象/节点', '值', '说明', '状态/结论'], rows, [20, 40, 96, 14])

    ws = wb.create_sheet('例外与复检')
    rows = [
        ('G09暂缓', 'SH-SUP-052/CD-SUP-037', '同一统一社会信用代码但银行账户人工裁决未闭环；2行采购订单50,000元与2行应付35,000元全部冻结不迁移', '补齐银行核验并召开财务裁决后重新入批'),
        ('G10拒绝', 'CD-SUP-044/SZ-SUP-031', '统一社会信用代码不同；名称相似与同联系人不足以合并；1行采购18,000元与1行应付7,000元保持原编码', '保持独立供应商档案'),
        ('已关闭采购订单', 'PO-260126~PO-260128', '3行已关闭订单不迁移，仅保留历史原编码', '无需处理'),
        ('已结清应付', 'INV-260125~INV-260127', '3行已结清应付不迁移，仅保留历史原编码', '无需处理'),
        ('复检门禁', '发布后T+1', '复查22个活跃编码、10个停用编码、23行迁移单据、8个新版本、83条审计事件', '任一项不一致则按快照回滚编码映射'),
    ]
    write_table(ws, '例外、排除项与发布后复检', ['类型', '对象', '事实', '处理/复检要求'], rows, [18, 34, 92, 58])

    ws = wb.create_sheet('口径说明')
    rows = [
        ('重复识别', '统一社会信用代码精确一致是合并必要条件；名称/联系人/电话只是辅助线索。'),
        ('在途采购订单', '状态为已审批未收货或部分收货且未收货金额>0；已关闭不迁移。'),
        ('未结清应付', '状态为未结清且未结清余额>0；已结清不迁移。'),
        ('金额零净变化', '迁移只改供应商编码指针，不改法人、单号、订单金额、已收货/已付款与未结清金额。'),
        ('版本留痕', '存续档生成新版本；旧编码不删除，保留原版本终止状态和回滚指针。'),
        ('暂缓边界', '任一C类资金风险字段未裁决，整组暂缓，主数据与在途单据均不迁移。'),
    ]
    write_table(ws, '口径说明', ['口径', '定义'], rows, [22, 108])

    save_wb(wb, os.path.join(DEL, '集团供应商主数据合并治理工作簿.xlsx'))


# ============ stats.json：关键数字自洽证据 ============
def write_stats():
    stats = {
        'generated_at': datetime.now().isoformat(timespec='seconds'),
        'brand': BRAND,
        'base_date': BASE_DATE,
        'master_rows': len(MASTER),
        'entity_counts': dict(Counter(r['legal_entity'] for r in MASTER)),
        'candidate_groups': len(GROUPS),
        'candidate_records': len(CANDIDATE_CODES),
        'same_uscc_groups': sum(1 for g in GROUPS if g['same_uscc']),
        'merge_groups': len(MERGE_GROUPS),
        'pending_groups': len(PENDING_GROUP_ROWS),
        'rejected_groups': len(REJECT_GROUPS),
        'merge_input_records': sum(len(g['records']) for g in MERGE_GROUPS),
        'survivor_codes': len(FINAL_MASTERS),
        'deactivated_codes': len(MAPPING),
        'final_active_codes': FINAL_ACTIVE_CODES,
        'final_entity_counts': dict(FINAL_ENTITY_COUNTS),
        'conflict_rows': len(CONFLICTS),
        'conflict_class_counts': dict(Counter(c['class'] for c in CONFLICTS)),
        'rule_determined_conflicts': len(RULE_DETERMINED),
        'applied_conflicts': len(APPLIED_CONFLICTS),
        'pending_conflicts': len(PENDING_CONFLICTS),
        'manual_decisions': len(MANUAL_DECISIONS),
        'po_rows': len(PO),
        'po_open_rows': len(po_open_rows()),
        'po_open_amount': sum(r['open_amount'] for r in po_open_rows()),
        'po_migrated_rows': len(PO_MIGRATED),
        'po_migrated_open_amount': sum(r['open_amount'] for r in PO_MIGRATED),
        'po_already_target_rows': len(PO_TARGET_OPEN),
        'po_already_target_amount': sum(r['open_amount'] for r in PO_TARGET_OPEN),
        'po_merge_group_after_amount': sum(po_after_by_survivor.values()),
        'ap_rows': len(AP),
        'ap_open_rows': len(ap_open_rows()),
        'ap_open_balance': sum(r['open_balance'] for r in ap_open_rows()),
        'ap_migrated_rows': len(AP_MIGRATED),
        'ap_migrated_open_balance': sum(r['open_balance'] for r in AP_MIGRATED),
        'ap_already_target_rows': len(AP_TARGET_OPEN),
        'ap_already_target_balance': sum(r['open_balance'] for r in AP_TARGET_OPEN),
        'ap_merge_group_after_balance': sum(ap_after_by_survivor.values()),
        'combined_after_business_amount': sum(po_after_by_survivor.values()) + sum(ap_after_by_survivor.values()),
        'snapshot_rows': len(MASTER),
        'target_versions': len(FINAL_MASTERS),
        'approval_nodes': 6,
        'audit_events': AUDIT_EVENTS,
        'survivor_selection_amounts': {
            'G03': {'SH-SUP-021': OPEN_BUSINESS['SH-SUP-021'], 'CD-SUP-016': OPEN_BUSINESS['CD-SUP-016']},
            'G05': {'SH-SUP-033': OPEN_BUSINESS['SH-SUP-033'], 'SZ-SUP-012': OPEN_BUSINESS['SZ-SUP-012']},
            'G07': {'SH-SUP-041': OPEN_BUSINESS['SH-SUP-041'], 'CD-SUP-030': OPEN_BUSINESS['CD-SUP-030'], 'SZ-SUP-025': OPEN_BUSINESS['SZ-SUP-025']},
            'G09': {'SH-SUP-052': OPEN_BUSINESS['SH-SUP-052'], 'CD-SUP-037': OPEN_BUSINESS['CD-SUP-037']},
        },
        'reconciliation': {
            'po_migrated_plus_target_equals_merge_scope': sum(r['open_amount'] for r in PO_MIGRATED) + sum(r['open_amount'] for r in PO_TARGET_OPEN) == 1109000,
            'ap_migrated_plus_target_equals_merge_scope': sum(r['open_balance'] for r in AP_MIGRATED) + sum(r['open_balance'] for r in AP_TARGET_OPEN) == 349000,
            'master_final_count_formula': len(MASTER) - len(MAPPING) == FINAL_ACTIVE_CODES,
            'audit_event_formula': '8+24+10+10+12+11+8=83',
        },
    }
    path = os.path.join(HERE, 'stats.json')
    json.dump(stats, open(path, 'w'), ensure_ascii=False, indent=1)
    print(path)


def main():
    build_a1()
    build_a2()
    build_a3()
    build_a4()
    build_a5()
    build_deliverable()
    write_stats()
    print('attachments=5 deliverables=1 stats=ok audit_events=83')


if __name__ == '__main__':
    main()
