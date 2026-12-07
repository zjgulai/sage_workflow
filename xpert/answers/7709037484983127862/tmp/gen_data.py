#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037484983127862 核验商品条码唯一性（P1 meta_hit=true）
# 场景：棉朵BloomBaby存量商品库条码重用违规排查。
# 主线：停用条码回收再分配 + 一物多码/一码多物双向核查 + 治理闭环。
import json
import os
import sys
from collections import defaultdict
from datetime import date, timedelta

from openpyxl import Workbook

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import autowidth, style_header, wrap_all, TITLE_FONT  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

AS_OF = date(2026, 11, 30)
AS_OF_S = AS_OF.isoformat()
CATS = ['纸尿裤', '奶粉', '辅食', '洗护', '玩具', '出行装备']
CAT_CODE = {'纸尿裤': 'DIA', '奶粉': 'MLK', '辅食': 'FOD', '洗护': 'WSH', '玩具': 'TOY', '出行装备': 'TRV'}
CHANNEL_PAIR = {
    '纸尿裤': ('天猫旗舰店', '京东自营'),
    '奶粉': ('天猫旗舰店', '跨境业务'),
    '辅食': ('京东自营', '私域小程序'),
    '洗护': ('抖音电商', '私域小程序'),
    '玩具': ('天猫旗舰店', '抖音电商'),
    '出行装备': ('京东自营', '线下门店'),
}


def iso(d: date | None) -> str:
    return d.isoformat() if d else ''


def parse_day(s: str) -> date | None:
    return date.fromisoformat(s) if s else None


def ean13_check_digit(first12: str) -> str:
    digits = [int(x) for x in first12]
    total = sum(d if i % 2 == 0 else 3 * d for i, d in enumerate(digits))
    return str((10 - total % 10) % 10)


def make_ean(seq: int) -> str:
    first12 = f'697{seq:09d}'
    return first12 + ean13_check_digit(first12)


def valid_ean13(code: str) -> bool:
    return len(code) == 13 and code.isdigit() and ean13_check_digit(code[:12]) == code[-1]


def active_as_of(row: dict) -> bool:
    start = parse_day(row['effective_start'])
    end = parse_day(row['effective_end'])
    return bool(start and start <= AS_OF and (end is None or end >= AS_OF))


def full_months_between(start_s: str, end_s: str) -> int | None:
    if not start_s or not end_s:
        return None
    start = parse_day(start_s)
    end = parse_day(end_s)
    assert start and end
    months = (end.year - start.year) * 12 + end.month - start.month
    if end.day < start.day:
        months -= 1
    return months


def write_table(ws, title: str, headers: list[str], rows: list[list], widths: list[float]) -> None:
    ws.cell(row=1, column=1, value=title).font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for col, header in enumerate(headers, 1):
        ws.cell(row=2, column=col, value=header)
    style_header(ws, 2, len(headers))
    for r_idx, row in enumerate(rows, 3):
        for c_idx, value in enumerate(row, 1):
            ws.cell(row=r_idx, column=c_idx, value=value)
    autowidth(ws, widths)
    wrap_all(ws, 3)
    ws.freeze_panes = 'A3'


def save_wb(wb: Workbook, path: str) -> None:
    wb.save(path)


def row_public(row: dict) -> list:
    keys = ['row_no', 'sku_id', 'item_key', 'variant_group_id', 'variant_value', 'product_name', 'category',
            'barcode', 'barcode_type', 'assignment_status', 'sku_status', 'channel_scope', 'effective_start',
            'effective_end', 'source_system', 'owner_dept', 'supplier_code', 'barcode_batch', 'remark']
    return [row.get(k, '') for k in keys]


def make_row(sku_id: str, item_key: str, variant_group_id: str, variant_value: str, product_name: str,
             category: str, barcode: str, start: str, end: str, assignment_status: str, sku_status: str,
             source: str, remark: str, barcode_type: str = 'EAN-13', **tags) -> dict:
    row = dict(row_no=0, sku_id=sku_id, item_key=item_key, variant_group_id=variant_group_id,
               variant_value=variant_value, product_name=product_name, category=category, barcode=barcode,
               barcode_type=barcode_type, assignment_status=assignment_status, sku_status=sku_status,
               channel_scope='全渠道', effective_start=start, effective_end=end, source_system=source,
               owner_dept='商品主数据组', supplier_code='SUP-BB-001', barcode_batch='MDM-2026Q4', remark=remark)
    row.update(tags)
    return row


# ============================================================
# 1. 附件01主表：382条正常记录 + 38条受控异常/对照记录
# ============================================================
normal_rows = []
normal_total = 382
normal_active = 330
for i in range(normal_total):
    cat = CATS[i % len(CATS)]
    code = CAT_CODE[cat]
    active = i < normal_active
    if active:
        start = date(2024 + i % 3, i % 10 + 1, i % 25 + 1)
        end = None
        sku_status = '在售'
        assignment_status = '有效'
    else:
        start = date(2022 + i % 2, i % 12 + 1, i % 25 + 1)
        end = date(2024 + i % 2, i % 12 + 1, min(28, i % 25 + 1))
        sku_status = '停售'
        assignment_status = '停用'
    seq = i + 1
    normal_rows.append(make_row(
        sku_id=f'SKU-N{code}-{seq:04d}', item_key=f'ITM-N{code}-{seq:04d}',
        variant_group_id=f'VG-N{code}-{seq:04d}', variant_value='标准装',
        product_name=f'{cat}基础系列{seq % 40 + 1:02d}号装', category=cat,
        barcode=make_ean(seq), start=iso(start), end=iso(end), assignment_status=assignment_status,
        sku_status=sku_status, source=['ERP', 'PIM', 'OMS'][i % 3], remark='正常存量记录'))


def collision(case: str, idx: str, item: str, vg: str, value: str, name: str, cat: str,
              barcode: str, start: str, source: str = 'ERP') -> dict:
    return make_row(f'SKU-{case}-{idx}', item, vg, value, name, cat, barcode, start, '', '有效', '在售',
                    source, f'{case}有效碰撞', _cm_id=case)


collision_rows = [
    collision('CM-01', 'S', 'ITM-CM01-DIA-S', 'VG-DIA-NIGHT-001', 'S码', '云柔夜用纸尿裤S码', '纸尿裤', make_ean(401), '2026-01-10'),
    collision('CM-01', 'M', 'ITM-CM01-DIA-M', 'VG-DIA-NIGHT-001', 'M码', '云柔夜用纸尿裤M码', '纸尿裤', make_ean(401), '2026-01-10', 'PIM'),
    collision('CM-01', 'L', 'ITM-CM01-DIA-L', 'VG-DIA-NIGHT-001', 'L码', '云柔夜用纸尿裤L码', '纸尿裤', make_ean(401), '2026-01-10', 'PIM'),
    collision('CM-02', 'FREE', 'ITM-CM02-WSH-FREE', 'VG-WSH-SCENT-002', '无香', '婴幼儿柔净洗发沐浴露无香型', '洗护', make_ean(402), '2026-02-15'),
    collision('CM-02', 'CHAM', 'ITM-CM02-WSH-CHAM', 'VG-WSH-SCENT-002', '洋甘菊', '婴幼儿柔净洗发沐浴露洋甘菊型', '洗护', make_ean(402), '2026-02-15', 'PIM'),
    collision('CM-03', 'MILK', 'ITM-CM03-MILK-800', 'VG-MLK-STAGE3-800', '3段800g', '婴幼儿配方奶粉3段800g', '奶粉', make_ean(403), '2026-03-01'),
    collision('CM-03', 'TOY', 'ITM-CM03-TOY-BLOCK', 'VG-TOY-BLOCK-036', '36粒', '感官积木套装36粒', '玩具', make_ean(403), '2026-04-01', 'PIM'),
    collision('CM-04', 'OLD', 'ITM-RU08-OLD-TOY', 'VG-TOY-TEETHER-OLD', '旧款', '牙胶摇铃套装旧款', '玩具', make_ean(404), '2024-03-01'),
    collision('CM-04', 'NEW', 'ITM-RU08-NEW-TOY', 'VG-TOY-TEETHER-V2', '二代', '牙胶摇铃套装二代', '玩具', make_ean(404), '2026-09-01', 'PIM'),
    collision('CM-05', 'PUFF', 'ITM-CM05-FOD-PUFF', 'VG-FOD-PUFF-30', '30g', '婴幼儿米泡芙30g', '辅食', make_ean(405), '2026-05-12'),
    collision('CM-05', 'NOOD', 'ITM-CM05-FOD-NOOD', 'VG-FOD-NOOD-200', '200g', '婴幼儿碎碎面200g', '辅食', make_ean(405), '2026-05-20', 'PIM'),
]


def im_row(case: str, idx: str, item: str, name: str, cat: str, barcode: str, start: str, end: str,
           source: str, remark: str) -> dict:
    return make_row(f'SKU-{case}-{idx}', item, f'VG-{case}', '标准装', name, cat, barcode, start, end,
                    '有效', '在售', source, remark, _im_id=case)


item_multi_rows = [
    im_row('IM-01', 'ERP', 'ITM-IM01-DIA-PANTS-XL', '薄透拉拉裤XL42片', '纸尿裤', make_ean(411), '2025-11-01', '', 'ERP', 'IM-01同品双码无审批'),
    im_row('IM-01', 'PIM', 'ITM-IM01-DIA-PANTS-XL', '薄透拉拉裤XL42片', '纸尿裤', make_ean(412), '2026-01-15', '', 'PIM', 'IM-01同品双码无审批'),
    im_row('IM-02', 'ERP', 'ITM-IM02-MILK-GIFT', '奶粉礼盒2段双罐装', '奶粉', make_ean(413), '2025-08-01', '', 'ERP', 'IM-02同品三码'),
    im_row('IM-02', 'PIM', 'ITM-IM02-MILK-GIFT', '奶粉礼盒2段双罐装', '奶粉', make_ean(414), '2026-02-01', '', 'PIM', 'IM-02同品三码'),
    im_row('IM-02', 'MANUAL', 'ITM-IM02-MILK-GIFT', '奶粉礼盒2段双罐装', '奶粉', make_ean(415), '2026-06-01', '', 'MANUAL', 'IM-02同品三码'),
    im_row('IM-03', 'OLD', 'ITM-IM03-TOY-TRANS', '早教布书套装过渡款', '玩具', make_ean(416), '2025-08-01', '2026-12-05', 'ERP', 'IM-03合规换码20天重叠'),
    im_row('IM-03', 'NEW', 'ITM-IM03-TOY-TRANS', '早教布书套装过渡款', '玩具', make_ean(417), '2026-11-15', '', 'PIM', 'IM-03合规换码20天重叠'),
    im_row('IM-04', 'OLD', 'ITM-IM04-FOD-BOWL', '硅胶辅食碗吸盘款', '辅食', make_ean(418), '2025-06-01', '2027-01-14', 'ERP', 'IM-04换码重叠45天'),
    im_row('IM-04', 'NEW', 'ITM-IM04-FOD-BOWL', '硅胶辅食碗吸盘款', '辅食', make_ean(419), '2026-11-30', '', 'PIM', 'IM-04换码重叠45天'),
]

REUSE_CASES = [
    dict(case_id='RU-01', seq=421, category='玩具', old_item='ITM-RU01-OLD-TOY', new_item='ITM-RU01-NEW-TOY', old_name='木质敲击台旧款', new_name='木质敲击台新款', deactivate='2024-12-15', reuse='2026-10-01', approved=True, residual=0, stale_listing=0, overlap=False),
    dict(case_id='RU-02', seq=422, category='出行装备', old_item='ITM-RU02-OLD-TRV', new_item='ITM-RU02-NEW-TRV', old_name='折叠婴儿推车旧款', new_name='折叠婴儿推车轻量款', deactivate='2025-01-20', reuse='2026-09-15', approved=False, residual=0, stale_listing=0, overlap=False),
    dict(case_id='RU-03', seq=423, category='纸尿裤', old_item='ITM-RU03-OLD-DIA', new_item='ITM-RU03-NEW-DIA', old_name='纸尿裤试用装旧版', new_name='纸尿裤试用装新版', deactivate='2023-10-31', reuse='2026-11-01', approved=False, residual=0, stale_listing=0, overlap=False),
    dict(case_id='RU-04', seq=424, category='辅食', old_item='ITM-RU04-OLD-FOD', new_item='ITM-RU04-NEW-FOD', old_name='婴幼儿果泥旧包装', new_name='婴幼儿果泥新包装', deactivate='2023-05-15', reuse='2026-08-01', approved=True, residual=0, stale_listing=0, overlap=False),
    dict(case_id='RU-05', seq=425, category='洗护', old_item='ITM-RU05-OLD-WSH', new_item='ITM-RU05-NEW-WSH', old_name='婴儿润肤乳旧瓶装', new_name='婴儿润肤乳泵头装', deactivate='2025-08-20', reuse='2026-10-15', approved=True, residual=35, stale_listing=1, overlap=False),
    dict(case_id='RU-06', seq=426, category='玩具', old_item='ITM-RU06-OLD-TOY', new_item='ITM-RU06-NEW-TOY', old_name='布质安抚巾旧款', new_name='布质安抚巾新款', deactivate='2023-09-30', reuse='2026-10-01', approved=True, residual=0, stale_listing=0, overlap=False),
    dict(case_id='RU-07', seq=427, category='出行装备', old_item='ITM-RU07-OLD-TRV', new_item='ITM-RU07-NEW-TRV', old_name='汽车安全座椅旧款', new_name='汽车安全座椅新款', deactivate='2023-11-15', reuse='2026-11-20', approved=True, residual=0, stale_listing=0, overlap=False),
    dict(case_id='RU-08', seq=404, category='玩具', old_item='ITM-RU08-OLD-TOY', new_item='ITM-RU08-NEW-TOY', old_name='牙胶摇铃套装旧款', new_name='牙胶摇铃套装二代', deactivate='', reuse='2026-09-01', approved=False, residual=0, stale_listing=0, overlap=True),
]

reuse_rows = []
for c in REUSE_CASES:
    if c['overlap']:
        continue
    barcode = make_ean(c['seq'])
    prefix = c['case_id'].replace('-', '')
    reuse_rows.append(make_row(f'SKU-{prefix}-OLD', c['old_item'], f'VG-{prefix}-OLD', '旧款', c['old_name'], c['category'], barcode,
                               '2023-01-10', c['deactivate'], '停用', '停售', 'ERP', f"{c['case_id']}复用旧分配", _case_id=c['case_id'], _case_role='old'))
    reuse_rows.append(make_row(f'SKU-{prefix}-NEW', c['new_item'], f'VG-{prefix}-NEW', '新款', c['new_name'], c['category'], barcode,
                               c['reuse'], '', '有效', '在售', 'PIM', f"{c['case_id']}复用新分配", _case_id=c['case_id'], _case_role='new'))

format_rows = [
    make_row('SKU-FE-01', 'ITM-FE01-WSH-REFILL', 'VG-FE01-WSH', '补充装', '婴儿洗衣液补充装', '洗护', '6970000004313', '2026-07-01', '', '有效', '在售', 'ERP', 'FE-01校验位错误', _fe_id='FE-01'),
    make_row('SKU-FE-02', 'ITM-FE02-DIA-TRIAL', 'VG-FE02-DIA', '试用装', '纸尿裤试用装单片', '纸尿裤', '697000000432', '2026-07-05', '', '有效', '在售', 'PIM', 'FE-02长度不足13位', _fe_id='FE-02'),
    make_row('SKU-FE-03', 'ITM-FE03-TRV-CUP', 'VG-FE03-TRV', '标准装', '出行保温吸管杯', '出行装备', '697 0000 0043 36', '2026-08-01', '', '有效', '在售', 'ERP', 'FE-03含空白字符', _fe_id='FE-03'),
    make_row('SKU-FE-04', 'ITM-FE04-FOD-SNACK', 'VG-FE04-FOD', '标准装', '婴幼儿米饼组合装', '辅食', 'BB-INT-8801', '2026-09-01', '', '有效', '在售', 'MANUAL', 'FE-04内部码充当销售条码', barcode_type='INTERNAL', _fe_id='FE-04'),
]

master_rows = normal_rows + collision_rows + item_multi_rows + reuse_rows + format_rows
for idx, row in enumerate(master_rows, 1):
    row['row_no'] = idx

active_rows = [r for r in master_rows if active_as_of(r)]
inactive_rows = [r for r in master_rows if not active_as_of(r)]
assert len(master_rows) == 420
assert len(active_rows) == 361
assert len(inactive_rows) == 59
assert len({r['sku_id'] for r in master_rows}) == 420
assert len({r['item_key'] for r in master_rows}) == 415
assert len({r['barcode'] for r in master_rows}) == 407
assert sum(1 for r in master_rows if valid_ean13(r['barcode'])) == 416

# ============================================================
# 2. 附件02生命周期流水
# ============================================================
lifecycle_rows = []
for r in master_rows:
    lifecycle_rows.append(dict(event_id=f"EV-IN-{r['row_no']:04d}", barcode=r['barcode'], sku_id=r['sku_id'], item_key=r['item_key'],
                               event_type='启用', event_date=r['effective_start'], operator=r['source_system'], ticket_no='',
                               approval_status='不适用', inventory_at_release='', listing_at_release='', note='主数据条码分配启用',
                               version_no='V1.0', before_value='', after_value=r['barcode'],
                               effective_window=f"{r['effective_start']}~{r['effective_end'] or '开放'}"))
for r in inactive_rows:
    case_id = r.get('_case_id', '')
    residual = 35 if case_id == 'RU-05' and r.get('_case_role') == 'old' else 0
    stale = 1 if case_id == 'RU-05' and r.get('_case_role') == 'old' else 0
    lifecycle_rows.append(dict(event_id=f"EV-OUT-{r['row_no']:04d}", barcode=r['barcode'], sku_id=r['sku_id'], item_key=r['item_key'],
                               event_type='停用', event_date=r['effective_end'], operator='ERP数据专员', ticket_no='',
                               approval_status='不适用', inventory_at_release=residual, listing_at_release=stale, note='商品停售后的条码停用释放',
                               version_no='V1.1', before_value=r['barcode'], after_value='', effective_window=f"止于{r['effective_end']}"))
for idx, c in enumerate(REUSE_CASES, 1):
    reuse_day = parse_day(c['reuse'])
    assert reuse_day
    apply_day = reuse_day - timedelta(days=10)
    ticket = f"RC-2026-{idx:03d}"
    lifecycle_rows.append(dict(event_id=f'EV-APP-{idx:03d}', barcode=make_ean(c['seq']), sku_id='', item_key=c['new_item'],
                               event_type='复用申请', event_date=iso(apply_day), operator='商品主数据专员', ticket_no=ticket,
                               approval_status='已通过' if c['approved'] else '未审批', inventory_at_release=c['residual'],
                               listing_at_release=c['stale_listing'], note=f"{c['case_id']}条码回收复用申请",
                               version_no='V2.0-DRAFT', before_value=c['old_item'], after_value=c['new_item'],
                               effective_window=f"{c['reuse']}生效"))
    if c['approved']:
        lifecycle_rows.append(dict(event_id=f'EV-APR-{idx:03d}', barcode=make_ean(c['seq']), sku_id='', item_key=c['new_item'],
                                   event_type='复用审批', event_date=iso(apply_day + timedelta(days=2)), operator='商品合规专员', ticket_no=ticket,
                                   approval_status='已通过', inventory_at_release=c['residual'], listing_at_release=c['stale_listing'],
                                   note=f"{c['case_id']}条码回收复用审批", version_no='V2.0-APPROVED',
                                   before_value=c['old_item'], after_value=c['new_item'], effective_window=f"{c['reuse']}生效"))
transition_approvals = [
    ('EV-TRN-IM03', make_ean(416), make_ean(417), 'SKU-IM-03-NEW', 'ITM-IM03-TOY-TRANS', '2026-11-10', 'TC-2026-IM03', '2026-11-15~2026-12-05', 'IM-03换码审批：允许20天计划重叠'),
    ('EV-TRN-IM04', make_ean(418), make_ean(419), 'SKU-IM-04-NEW', 'ITM-IM04-FOD-BOWL', '2026-11-24', 'TC-2026-IM04', '2026-11-30~2027-01-14', 'IM-04换码审批：实际计划重叠45天'),
]
for event_id, old_barcode, new_barcode, sku_id, item_key, event_date, ticket, window, note in transition_approvals:
    lifecycle_rows.append(dict(event_id=event_id, barcode=new_barcode, sku_id=sku_id, item_key=item_key,
                               event_type='换码审批', event_date=event_date, operator='商品合规专员', ticket_no=ticket,
                               approval_status='已通过', inventory_at_release='', listing_at_release='', note=note,
                               version_no='V2.0-APPROVED', before_value=old_barcode, after_value=new_barcode,
                               effective_window=window))
assert len(lifecycle_rows) == 494
assert sum(1 for x in lifecycle_rows if x['event_type'] == '换码审批') == 2

# ============================================================
# 3. 附件03渠道刊登与库存快照
# ============================================================
snapshot_rows = []
for idx, r in enumerate(active_rows, 1):
    for channel in CHANNEL_PAIR[r['category']]:
        snapshot_rows.append(dict(barcode=r['barcode'], sku_id=r['sku_id'], item_key=r['item_key'], channel=channel,
                                  listing_status='上架', listing_id=f"LS-{r['row_no']:04d}-{channel[:2]}", stock_qty=(idx * 13) % 97,
                                  last_order_date=f"2026-11-{idx % 28 + 1:02d}", snapshot_date=AS_OF_S))
ru05_old = next(r for r in master_rows if r.get('_case_id') == 'RU-05' and r.get('_case_role') == 'old')
snapshot_rows.append(dict(barcode=ru05_old['barcode'], sku_id=ru05_old['sku_id'], item_key=ru05_old['item_key'], channel='天猫旗舰店',
                          listing_status='上架', listing_id='LS-STALE-RU05', stock_qty=35, last_order_date='2026-11-18', snapshot_date=AS_OF_S))
assert len(snapshot_rows) == 723

# ============================================================
# 4. 附件04规则矩阵、附件05商品身份映射
# ============================================================
rules = [
    ('BR-01', 'EAN-13制式与校验位', '销售条码必须为13位数字；前12位从左到右按1/3交替权重求和，校验位=(10-总和%10)%10；空白字符、长度不足和校验位不符均为缺陷。'),
    ('BR-02', '一码一物', '任一有效EAN-13在核查基准日只能映射一个item_key；一个条码映射多个有效item_key即一码多物。'),
    ('BR-03', '一物一码', '任一item_key在核查基准日只能有一个有效销售条码；经审批换码允许计划重叠，但重叠不得超过30天。'),
    ('BR-04', '变体独立条码', '同一variant_group内尺码、颜色、香型、规格变体是不同item_key，必须分别持有独立GTIN。'),
    ('BR-05', '停用冻结期', '普通品类停用条码自停用日起冻结24个月，冻结期内不得重新分配。'),
    ('BR-06', '高风险品类禁止复用', '奶粉、辅食条码因追溯要求禁止回收再分配，即使超过24个月并已审批也不得复用。'),
    ('BR-07', '复用审批链', '条码复用必须在新生效日期前取得商品合规专员审批；无审批或审批晚于生效日均违规。'),
    ('BR-08', '旧映射关闭', '复用前旧item_key映射必须已停用且不存在有效重叠；旧映射未关闭即启用新商品按P0处理。'),
    ('BR-09', '零库存零刊登', '停用释放时必须无有效库存且无未下架渠道刊登；有残留不得进入复用。'),
    ('BR-10', '内部码禁售', 'BB-INT等内部码不得作为销售条码进入渠道刊登或收银。'),
    ('BR-11', '判级矩阵', 'P0=有效一码多物/旧映射未关闭/奶粉辅食复用；P1=违规一物多码/冻结期不足/残留库存刊登复用；P2=超冻结期未审批/格式或内部码缺陷。'),
    ('BR-12', '治理留痕与批量闭环', '批量冻结或换码必须保留批次号、原值快照、版本、审批链、生效时间窗；错误行隔离复核后重放，失败行可回滚。'),
]
severity_rows = [
    ('P0', '立即冻结刊登与补货', '有效一码多物；旧映射未关闭；奶粉/辅食复用', '2026-11-30当日'),
    ('P1', '48小时内完成换码或关闭旧映射', '违规一物多码；冻结期不足；残留库存/刊登复用', '2026-12-02'),
    ('P2', '5个工作日内补齐审批或格式清洗', '超冻结期未审批；校验位/长度/空白字符/内部码缺陷', '2026-12-07'),
]

identity_by_item = {}
for r in master_rows:
    identity_by_item.setdefault(r['item_key'], r)
identity_rows = []
for item_key, r in identity_by_item.items():
    model = 'MDL-' + item_key.replace('ITM-', '')
    package_spec = r['variant_value']
    identity_rows.append(dict(item_key=item_key, canonical_product_name=r['product_name'], category=r['category'],
                              variant_group_id=r['variant_group_id'], variant_value=r['variant_value'], product_model=model,
                              package_spec=package_spec, identity_key='|'.join([r['category'], model, package_spec]),
                              identity_status='有效' if r['sku_status'] == '在售' else '停用', note='商品身份指纹'))
assert len(identity_rows) == 415

# ============================================================
# 5. 程序化核查结果
# ============================================================
by_barcode = defaultdict(list)
for r in active_rows:
    by_barcode[r['barcode']].append(r)
code_groups = {b: rows for b, rows in by_barcode.items() if len({x['item_key'] for x in rows}) > 1}
assert len(code_groups) == 5
code_group_rows = [r for rows in code_groups.values() for r in rows]
assert len(code_group_rows) == 11

by_item = defaultdict(list)
for r in active_rows:
    by_item[r['item_key']].append(r)
item_groups = {item: rows for item, rows in by_item.items() if len({x['barcode'] for x in rows}) > 1}
assert len(item_groups) == 4
item_group_rows = [r for rows in item_groups.values() for r in rows]
assert len(item_group_rows) == 9
item_violation_rows = [r for rows in item_groups.values() for r in rows if rows[0].get('_im_id') != 'IM-03']
assert len(item_violation_rows) == 7
assert len({r['item_key'] for r in item_violation_rows}) == 3

case_by_id = {c['case_id']: c for c in REUSE_CASES}
for c in REUSE_CASES:
    months = full_months_between(c['deactivate'], c['reuse'])
    hits = []
    if months is not None and months < 24:
        hits.append('BR-05冻结期不足24个月')
    if c['category'] in ('奶粉', '辅食'):
        hits.append('BR-06高风险品类禁止复用')
    if not c['approved']:
        hits.append('BR-07缺复用审批')
    if c['overlap']:
        hits.append('BR-08旧映射未关闭')
    if c['residual'] > 0 or c['stale_listing'] > 0:
        hits.append('BR-09残留库存或刊登')
    c['months'] = months
    c['hits'] = hits
    c['compliant'] = not hits
reuse_violations = [c for c in REUSE_CASES if not c['compliant']]
reuse_compliant = [c for c in REUSE_CASES if c['compliant']]
assert len(reuse_violations) == 6
assert len(reuse_compliant) == 2


def case_rows(case: dict) -> list[dict]:
    return [r for r in master_rows if r['item_key'] in (case['old_item'], case['new_item']) and r['barcode'] == make_ean(case['seq'])]


reuse_violation_rows = [r for c in reuse_violations for r in case_rows(c)]
assert len(reuse_violation_rows) == 12
format_defect_rows = [r for r in master_rows if r.get('_fe_id')]
assert len(format_defect_rows) == 4

priority = {}
hits_by_sku = defaultdict(list)
for rows in code_groups.values():
    cm = sorted({r.get('_cm_id', '') for r in rows})[0]
    for r in rows:
        priority[r['sku_id']] = 'P0'
        hits_by_sku[r['sku_id']].append('一码多物' + cm)
for r in item_violation_rows:
    priority.setdefault(r['sku_id'], 'P1')
    hits_by_sku[r['sku_id']].append('一物多码' + r.get('_im_id', ''))
reuse_priority = {'RU-01': 'P1', 'RU-02': 'P1', 'RU-03': 'P2', 'RU-04': 'P0', 'RU-05': 'P1', 'RU-08': 'P0'}
for c in reuse_violations:
    cid = c['case_id']
    for r in case_rows(c):
        priority.setdefault(r['sku_id'], reuse_priority[cid])
        hits_by_sku[r['sku_id']].append('回收复用' + cid)
for r in format_defect_rows:
    priority.setdefault(r['sku_id'], 'P2')
    hits_by_sku[r['sku_id']].append('格式异常' + r.get('_fe_id', ''))

sku_row = {r['sku_id']: r for r in master_rows}
defect_rows = [sku_row[sku] for sku in priority]
defect_item_count = len({r['item_key'] for r in defect_rows})
assert len(defect_rows) == 32
assert defect_item_count == 28
assert sum(1 for r in defect_rows if priority[r['sku_id']] == 'P0') == 13
assert sum(1 for r in defect_rows if priority[r['sku_id']] == 'P1') == 13
assert sum(1 for r in defect_rows if priority[r['sku_id']] == 'P2') == 6
assert all('回收复用RU-08' in hits_by_sku[r['sku_id']] for r in case_rows(case_by_id['RU-08']))

# ============================================================
# 6. 写附件
# ============================================================
wb = Workbook()
ws = wb.active
ws.title = '条码台账'
headers = ['row_no', 'sku_id', 'item_key', 'variant_group_id', 'variant_value', 'product_name', 'category', 'barcode', 'barcode_type',
           'assignment_status', 'sku_status', 'channel_scope', 'effective_start', 'effective_end', 'source_system', 'owner_dept',
           'supplier_code', 'barcode_batch', 'remark']
write_table(ws, '附件01_存量商品条码主数据台账（420行）', headers, [row_public(r) for r in master_rows], [8, 18, 22, 20, 12, 28, 12, 18, 12, 12, 10, 12, 14, 14, 12, 16, 14, 14, 28])
save_wb(wb, os.path.join(ATT, '附件01_存量商品条码主数据台账.xlsx'))

wb = Workbook()
ws = wb.active
ws.title = '生命周期流水'
headers2 = ['event_id', 'barcode', 'sku_id', 'item_key', 'event_type', 'event_date', 'operator', 'ticket_no', 'approval_status', 'inventory_at_release', 'listing_at_release', 'version_no', 'before_value', 'after_value', 'effective_window', 'note']
write_table(ws, '附件02_条码生命周期与回收审批流水（494行）', headers2,
            [[x[k] for k in headers2] for x in lifecycle_rows], [14, 18, 18, 22, 10, 14, 16, 14, 12, 16, 16, 14, 22, 22, 24, 34])
save_wb(wb, os.path.join(ATT, '附件02_条码生命周期与回收审批流水.xlsx'))

wb = Workbook()
ws = wb.active
ws.title = '渠道库存快照'
headers3 = ['barcode', 'sku_id', 'item_key', 'channel', 'listing_status', 'listing_id', 'stock_qty', 'last_order_date', 'snapshot_date']
write_table(ws, '附件03_渠道刊登与库存快照（723行）', headers3,
            [[x[k] for k in headers3] for x in snapshot_rows], [18, 18, 22, 16, 12, 18, 10, 14, 14])
save_wb(wb, os.path.join(ATT, '附件03_渠道刊登与库存快照.xlsx'))

wb = Workbook()
ws = wb.active
ws.title = '治理规则'
write_table(ws, '附件04_存量条码治理规则BR-01~BR-12', ['rule_id', 'rule_name', 'rule_text'], [list(x) for x in rules], [10, 22, 100])
ws2 = wb.create_sheet('判级矩阵')
write_table(ws2, '存量条码违例判级矩阵', ['priority', 'action', 'scope', 'deadline'], [list(x) for x in severity_rows], [10, 34, 68, 18])
save_wb(wb, os.path.join(ATT, '附件04_存量条码治理规则与判级矩阵.xlsx'))

wb = Workbook()
ws = wb.active
ws.title = '商品身份映射'
headers5 = ['item_key', 'canonical_product_name', 'category', 'variant_group_id', 'variant_value', 'product_model', 'package_spec', 'identity_key', 'identity_status', 'note']
write_table(ws, '附件05_商品身份与变体映射表（415个商品键）', headers5,
            [[x[k] for k in headers5] for x in identity_rows], [22, 30, 12, 20, 12, 22, 14, 52, 12, 24])
save_wb(wb, os.path.join(ATT, '附件05_商品身份与变体映射表.xlsx'))

# ============================================================
# 7. 写交付物
# ============================================================
wb = Workbook()
ws = wb.active
ws.title = '核查总览'
overview = [
    ('核查基准日', AS_OF_S, '固定口径'),
    ('分配记录', 420, '附件01行数'),
    ('有效/停用', '361/59', '按effective_start/effective_end复算'),
    ('商品键/条码值', '415/407', 'item_key与barcode去重'),
    ('EAN-13通过/格式缺陷', '416/4', 'BR-01'),
    ('一码多物', '5组/11行', 'BR-02/BR-04/BR-08'),
    ('一物多码', '检测4键9行；违规3键7行', 'IM-03为合规20天换码重叠'),
    ('回收复用', '8例；违规6例；合规2例', 'BR-05~BR-09'),
    ('去重缺陷', '32行/28个商品键', '扣除CM-04/RU-08重复命中'),
    ('优先级', 'P0 13行/P1 13行/P2 6行', 'BR-11最高严重度'),
]
write_table(ws, '存量条码重用违规核查总览', ['metric', 'value', 'note'], [list(x) for x in overview], [24, 28, 72])

ws = wb.create_sheet('一码多物清单')
rows = []
for barcode, group_rows in sorted(code_groups.items(), key=lambda kv: sorted(r.get('_cm_id', '') for r in kv[1])[0]):
    cm = sorted({r.get('_cm_id', '') for r in group_rows})[0]
    cats = '/'.join(sorted({r['category'] for r in group_rows}))
    rows.append([cm, barcode, len({r['item_key'] for r in group_rows}), len(group_rows), ';'.join(r['sku_id'] for r in group_rows),
                 ';'.join(r['item_key'] for r in group_rows), cats, 'BR-02' + ('/BR-04' if cm in ('CM-01', 'CM-02') else '') + ('/BR-08' if cm == 'CM-04' else ''),
                 'P0', '冻结刊登与补货；保留一个映射或为全部相关商品申请新GTIN'])
write_table(ws, '一码多物核查清单（5组/11行）', ['group_id', 'barcode', 'item_count', 'row_count', 'sku_ids', 'item_keys', 'categories', 'rule_hits', 'priority', 'action'], rows, [10, 18, 10, 10, 42, 58, 20, 18, 8, 52])

ws = wb.create_sheet('一物多码清单')
rows = []
for item, group_rows in sorted(item_groups.items(), key=lambda kv: kv[1][0].get('_im_id', '')):
    im = group_rows[0].get('_im_id', '')
    compliant = im == 'IM-03'
    overlap = '20' if im == 'IM-03' else ('45' if im == 'IM-04' else '无审批换码窗口')
    rows.append([im, item, len({r['barcode'] for r in group_rows}), len(group_rows), ';'.join(r['barcode'] for r in group_rows),
                 overlap, '合规对照' if compliant else '违规', 'BR-03', '观察' if compliant else 'P1',
                 '保留审批证据并按计划关闭旧码' if compliant else '48小时内确定唯一主条码并停用冗余码'])
write_table(ws, '一物多码核查清单（检测4键9行；违规3键7行）', ['group_id', 'item_key', 'barcode_count', 'row_count', 'barcodes', 'overlap_days', 'decision', 'rule_hits', 'priority', 'action'], rows, [10, 24, 12, 10, 54, 14, 12, 10, 10, 52])

ws = wb.create_sheet('回收再分配清单')
rows = []
for c in REUSE_CASES:
    rows.append([c['case_id'], make_ean(c['seq']), c['category'], c['old_item'], c['new_item'], c['deactivate'] or '未停用', c['reuse'],
                 c['months'] if c['months'] is not None else '不适用', '是' if c['approved'] else '否', c['residual'], c['stale_listing'],
                 '合规对照' if c['compliant'] else '违规', '；'.join(c['hits']) if c['hits'] else '无',
                 '观察' if c['compliant'] else ('P0' if c['case_id'] in ('RU-04', 'RU-08') else ('P2' if c['case_id'] == 'RU-03' else 'P1'))])
write_table(ws, '停用条码回收再分配核查（8例；违规6例；合规2例）', ['case_id', 'barcode', 'category', 'old_item', 'new_item', 'deactivate_date', 'reuse_date', 'months_between', 'approved', 'residual_inventory', 'stale_listing', 'decision', 'rule_hits', 'priority'], rows, [10, 18, 12, 24, 24, 14, 14, 14, 10, 16, 14, 12, 58, 10])

ws = wb.create_sheet('格式异常清单')
rows = [[r.get('_fe_id'), r['sku_id'], r['item_key'], r['barcode'], r['barcode_type'], r['product_name'], r['remark'], 'BR-01/BR-10', 'P2', '保留原值快照；清洗格式或重新申请GTIN'] for r in format_defect_rows]
write_table(ws, 'EAN-13格式与内部码缺陷（4行）', ['defect_id', 'sku_id', 'item_key', 'barcode', 'barcode_type', 'product_name', 'defect', 'rule_hits', 'priority', 'action'], rows, [10, 18, 22, 20, 12, 28, 24, 14, 8, 52])

ws = wb.create_sheet('治理动作清单')
rows = []
owner_cycle = {'P0': '商品合规专员', 'P1': '商品主数据专员', 'P2': 'ERP数据专员'}
deadline = {'P0': '2026-11-30', 'P1': '2026-12-02', 'P2': '2026-12-07'}
action_text = {
    'P0': '当日冻结刊登与补货；保存证据快照；纠正错误映射或申请新GTIN',
    'P1': '48小时内确定唯一主条码；关闭旧映射或处理残留库存刊登',
    'P2': '5个工作日内补齐审批或完成格式清洗；复核后放行',
}
for r in sorted(defect_rows, key=lambda x: (priority[x['sku_id']], x['sku_id'])):
    p = priority[r['sku_id']]
    hits = sorted(set(hits_by_sku[r['sku_id']]))
    inactive_reuse_evidence = not active_as_of(r) and any(h.startswith('回收复用') for h in hits)
    row_action = '锁定旧映射停用状态；保留前后值证据；禁止再次启用并配合新映射整改' if inactive_reuse_evidence else action_text[p]
    rows.append([r['sku_id'], r['item_key'], r['barcode'], r['category'], '；'.join(hits), p,
                 row_action, owner_cycle[p], deadline[p], f"BC-20261130-{p}", '原值快照已保留；错误行隔离；复核后重放；失败可回滚'])
write_table(ws, '去重治理动作清单（32行/28个商品键）', ['sku_id', 'item_key', 'barcode', 'category', 'hit_summary', 'priority', 'action', 'owner', 'deadline', 'batch_no', 'rollback_control'], rows, [18, 24, 18, 12, 54, 8, 62, 18, 14, 18, 52])

ws = wb.create_sheet('合规对照样本')
rows = [
    ['RU-06', make_ean(426), '停用36个月；已审批；零库存零刊登；旧映射关闭', '合规复用'],
    ['RU-07', make_ean(427), '停用36个月；已审批；零库存零刊登；旧映射关闭', '合规复用'],
    ['IM-03', make_ean(416) + '/' + make_ean(417), '已审批换码；计划重叠20天；不超过30天', '合规一物多码例外'],
]
write_table(ws, '合规对照样本（不得计入违规）', ['control_id', 'barcode_or_pair', 'evidence', 'decision'], rows, [12, 34, 72, 22])

ws = wb.create_sheet('口径与复算')
rows = [
    ['有效记录', '361=330正常有效+11碰撞有效+9一物多码有效+7复用新分配有效+4格式缺陷有效'],
    ['停用记录', '59=52正常停用+7复用旧分配'],
    ['条码值', '407=420-13个重复扣减量；一码多物贡献6个扣减量，非重叠复用贡献7个扣减量'],
    ['缺陷行', '32=11+7+12+4-2；扣除CM-04/RU-08重复命中两行'],
    ['商品键', '28=32-4；扣减IM-01/IM-02/IM-04组内同商品键多行的4个扣减量'],
    ['优先级', 'P0/P1/P2=13/13/6；合计32'],
    ['批量闭环', '批次号+原值快照+错误行隔离+复核重放+失败回滚+生效时间窗'],
]
write_table(ws, '核查口径与复算算式', ['topic', 'formula_or_rule'], rows, [20, 110])
save_wb(wb, os.path.join(DEL, '存量条码重用违规核查与治理清单.xlsx'))

# ============================================================
# 8. stats.json：数字自洽证据
# ============================================================
stats = {
    'tid': '7709037484983127862',
    'as_of': AS_OF_S,
    'master_rows': len(master_rows),
    'active_rows': len(active_rows),
    'inactive_rows': len(inactive_rows),
    'unique_item_keys': len({r['item_key'] for r in master_rows}),
    'unique_barcodes': len({r['barcode'] for r in master_rows}),
    'valid_ean13_rows': sum(1 for r in master_rows if valid_ean13(r['barcode'])),
    'format_defect_rows': len(format_defect_rows),
    'lifecycle_rows': len(lifecycle_rows),
    'snapshot_rows': len(snapshot_rows),
    'identity_rows': len(identity_rows),
    'one_code_multi_item_groups': len(code_groups),
    'one_code_multi_item_rows': len(code_group_rows),
    'one_item_multi_code_detected_items': len(item_groups),
    'one_item_multi_code_detected_rows': len(item_group_rows),
    'one_item_multi_code_violation_items': len({r['item_key'] for r in item_violation_rows}),
    'one_item_multi_code_violation_rows': len(item_violation_rows),
    'reuse_cases': len(REUSE_CASES),
    'reuse_violations': len(reuse_violations),
    'reuse_compliant': len(reuse_compliant),
    'defect_assignment_rows': len(defect_rows),
    'defect_item_keys': defect_item_count,
    'priority_rows': {p: sum(1 for r in defect_rows if priority[r['sku_id']] == p) for p in ('P0', 'P1', 'P2')},
    'key_barcodes': {
        'CM-01': make_ean(401), 'CM-02': make_ean(402), 'CM-03': make_ean(403), 'CM-04/RU-08': make_ean(404), 'CM-05': make_ean(405),
        'RU-01': make_ean(421), 'RU-02': make_ean(422), 'RU-03': make_ean(423), 'RU-04': make_ean(424), 'RU-05': make_ean(425),
        'RU-06': make_ean(426), 'RU-07': make_ean(427),
    },
    'reuse_months': {c['case_id']: c['months'] for c in REUSE_CASES},
    'formulas': {
        'active_rows': '361=330+11+9+7+4',
        'inactive_rows': '59=52+7',
        'unique_barcodes': '407=420-(6+7)',
        'defect_assignment_rows': '32=11+7+12+4-2',
        'defect_item_keys': '28=32-4',
        'priority_rows': '13+13+6=32',
    },
}
with open(os.path.join(HERE, 'stats.json'), 'w', encoding='utf-8') as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
    f.write('\n')

print('generated attachments=5 deliverable=1')
print('master_rows=420 active=361 inactive=59 item_keys=415 barcodes=407 valid_ean=416 format_defects=4')
print('one_code_multi_item=5组/11行 one_item_multi_code=违规3键/7行 reuse=违规6/合规2 defect_rows=32 item_keys=28 priority=13/13/6')
