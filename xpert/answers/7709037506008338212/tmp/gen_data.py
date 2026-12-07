#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037506008338212 检索客户订单信息（P1 meta_hit=true）
# 场景：棉朵BloomBaby双11订单高峰批量检索；SKU关键词消歧+订单状态口径透传+合并/拆单识别。
import hashlib
import json
import os
import random
import re
import sys
from collections import Counter, defaultdict
from datetime import datetime, timedelta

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

TID = '7709037506008338212'
BASELINE_TS = '2025-11-12 10:00'
BASELINE_DT = datetime.strptime(BASELINE_TS, '%Y-%m-%d %H:%M')
WINDOW_START = datetime(2025, 10, 20, 0, 0)
WINDOW_END = datetime(2025, 11, 12, 9, 59)
rng = random.Random(7709037506008338212)

CHANNELS = {
    '天猫旗舰店': {'prefix': 'TM', 'short': '天猫'},
    '京东自营': {'prefix': 'JD', 'short': '京东'},
    '抖音旗舰店': {'prefix': 'DY', 'short': '抖音'},
    '微信小程序': {'prefix': 'WX', 'short': '小程序'},
}
CHANNEL_LIST = list(CHANNELS)
PREFIX_TO_CHANNEL = {v['prefix']: k for k, v in CHANNELS.items()}


def write_table(ws, title, headers, rows, widths=None):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for r, row in enumerate(rows, 3):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    if widths:
        autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = ws.cell(row=3, column=1)


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def pct(num, den):
    return round(num / den * 100, 1) if den else 0.0


def dts(dt):
    return dt.strftime('%Y-%m-%d %H:%M')


def compact_date(dt):
    return dt.strftime('%Y%m%d')


# ============ SKU主数据与关键词词典 ============
SKU_MASTER = [
    {'sku_id': 'BB-DIA-NB', 'category': '纸尿裤', 'sku_name': '棉朵云朵纸尿裤NB码', 'keyword': '云朵裤', 'attr_dim': '尺码', 'attr_value': 'NB', 'price': 89},
    {'sku_id': 'BB-DIA-S', 'category': '纸尿裤', 'sku_name': '棉朵云朵纸尿裤S码', 'keyword': '云朵裤', 'attr_dim': '尺码', 'attr_value': 'S', 'price': 89},
    {'sku_id': 'BB-DIA-M', 'category': '纸尿裤', 'sku_name': '棉朵云朵纸尿裤M码', 'keyword': '云朵裤', 'attr_dim': '尺码', 'attr_value': 'M', 'price': 92},
    {'sku_id': 'BB-DIA-L', 'category': '纸尿裤', 'sku_name': '棉朵云朵纸尿裤L码', 'keyword': '云朵裤', 'attr_dim': '尺码', 'attr_value': 'L', 'price': 95},
    {'sku_id': 'BB-DIA-XL', 'category': '纸尿裤', 'sku_name': '棉朵云朵纸尿裤XL码', 'keyword': '云朵裤', 'attr_dim': '尺码', 'attr_value': 'XL', 'price': 98},
    {'sku_id': 'BB-PLP-M', 'category': '纸尿裤', 'sku_name': '棉朵云朵拉拉裤M码', 'keyword': '云朵拉拉裤', 'attr_dim': '尺码', 'attr_value': 'M', 'price': 99},
    {'sku_id': 'BB-PLP-L', 'category': '纸尿裤', 'sku_name': '棉朵云朵拉拉裤L码', 'keyword': '云朵拉拉裤', 'attr_dim': '尺码', 'attr_value': 'L', 'price': 105},
    {'sku_id': 'BB-PLP-XL', 'category': '纸尿裤', 'sku_name': '棉朵云朵拉拉裤XL码', 'keyword': '云朵拉拉裤', 'attr_dim': '尺码', 'attr_value': 'XL', 'price': 109},
    {'sku_id': 'BB-MILK-1', 'category': '奶粉', 'sku_name': '棉朵星选婴幼儿奶粉1段', 'keyword': '星选奶粉', 'attr_dim': '段数', 'attr_value': '1段', 'price': 268},
    {'sku_id': 'BB-MILK-2', 'category': '奶粉', 'sku_name': '棉朵星选婴幼儿奶粉2段', 'keyword': '星选奶粉', 'attr_dim': '段数', 'attr_value': '2段', 'price': 258},
    {'sku_id': 'BB-MILK-3', 'category': '奶粉', 'sku_name': '棉朵星选婴幼儿奶粉3段', 'keyword': '星选奶粉', 'attr_dim': '段数', 'attr_value': '3段', 'price': 248},
    {'sku_id': 'BB-PUR-AP', 'category': '辅食', 'sku_name': '棉朵果泥苹果味6袋装', 'keyword': '果泥', 'attr_dim': '口味', 'attr_value': '苹果', 'price': 69},
    {'sku_id': 'BB-PUR-BN', 'category': '辅食', 'sku_name': '棉朵果泥香蕉味6袋装', 'keyword': '果泥', 'attr_dim': '口味', 'attr_value': '香蕉', 'price': 69},
    {'sku_id': 'BB-PUR-PM', 'category': '辅食', 'sku_name': '棉朵果泥南瓜味6袋装', 'keyword': '果泥', 'attr_dim': '口味', 'attr_value': '南瓜', 'price': 72},
    {'sku_id': 'BB-WASH-300', 'category': '洗护', 'sku_name': '棉朵洗发沐浴二合一300ml', 'keyword': '二合一', 'attr_dim': '规格', 'attr_value': '300ml', 'price': 59},
    {'sku_id': 'BB-WASH-500', 'category': '洗护', 'sku_name': '棉朵洗发沐浴二合一500ml', 'keyword': '二合一', 'attr_dim': '规格', 'attr_value': '500ml', 'price': 79},
    {'sku_id': 'BB-BLOCK-48', 'category': '玩具', 'sku_name': '棉朵益智积木48粒桶装', 'keyword': '积木', 'attr_dim': '规格', 'attr_value': '48粒', 'price': 129},
    {'sku_id': 'BB-BLOCK-80', 'category': '玩具', 'sku_name': '棉朵益智积木80粒桶装', 'keyword': '积木', 'attr_dim': '规格', 'attr_value': '80粒', 'price': 169},
    {'sku_id': 'BB-STROLL-LITE', 'category': '出行装备', 'sku_name': '棉朵轻量版折叠推车', 'keyword': '推车', 'attr_dim': '型号', 'attr_value': '轻量版', 'price': 699},
    {'sku_id': 'BB-STROLL-TWIN', 'category': '出行装备', 'sku_name': '棉朵双人版折叠推车', 'keyword': '推车', 'attr_dim': '型号', 'attr_value': '双人版', 'price': 1099},
    {'sku_id': 'BB-TEETH-SET', 'category': '玩具', 'sku_name': '棉朵牙胶摇铃礼盒', 'keyword': '牙胶', 'attr_dim': '', 'attr_value': '', 'price': 89},
    {'sku_id': 'BB-BLANKET-01', 'category': '洗护', 'sku_name': '棉朵云感棉柔毯', 'keyword': '棉柔毯', 'attr_dim': '', 'attr_value': '', 'price': 139},
    {'sku_id': 'BB-CREAM-50', 'category': '洗护', 'sku_name': '棉朵护臀膏50g', 'keyword': '护臀膏', 'attr_dim': '', 'attr_value': '', 'price': 49},
    {'sku_id': 'BB-CARSEAT-BABY', 'category': '出行装备', 'sku_name': '棉朵安全座椅0-4岁款', 'keyword': '安全座椅', 'attr_dim': '年龄段', 'attr_value': '0-4岁', 'price': 1299},
    {'sku_id': 'BB-CARSEAT-TOD', 'category': '出行装备', 'sku_name': '棉朵安全座椅9月-12岁款', 'keyword': '安全座椅', 'attr_dim': '年龄段', 'attr_value': '9月-12岁', 'price': 1499},
]
SKU_BY_ID = {s['sku_id']: s for s in SKU_MASTER}

KEYWORD_RULES = {}
for sku in SKU_MASTER:
    kw = sku['keyword']
    rule = KEYWORD_RULES.setdefault(kw, {'keyword': kw, 'skus': [], 'attr_dim': sku['attr_dim'], 'attr_values': []})
    rule['skus'].append(sku['sku_id'])
    if sku['attr_value'] and sku['attr_value'] not in rule['attr_values']:
        rule['attr_values'].append(sku['attr_value'])
for kw, rule in KEYWORD_RULES.items():
    if len(rule['skus']) > 1:
        dim = rule['attr_dim']
        vals = '/'.join(rule['attr_values'])
        rule['followup'] = f'请问您咨询的是{kw}的哪个{dim}（{vals}）？'
        rule['keyword_type'] = '泛称关键词'
    else:
        rule['followup'] = ''
        rule['keyword_type'] = '唯一指向词'

FILLER_SKUS = [s['sku_id'] for s in SKU_MASTER]

# ============ 状态口径 ============
STATUS_MAP = [
    {'code': 'OS100', 'internal': '创建未付款', 'customer': '待付款', 'wording': '订单尚未完成付款，付款后才会进入出库队列。', 'replyable': '是', 'note': '高峰期间超时未付款会自动关闭'},
    {'code': 'OS110', 'internal': '已付款待出库', 'customer': '已付款，排队出库中', 'wording': '订单已付款，仓库正在按支付时间排队出库。', 'replyable': '是', 'note': '不得承诺具体到小时'},
    {'code': 'OS120', 'internal': '合并待发货', 'customer': '合并订单待统一发货', 'wording': '订单已与同批次订单合并，待仓库统一发货。', 'replyable': '是', 'note': '须透传合并母单号'},
    {'code': 'OS130', 'internal': '仓库拣货中', 'customer': '仓库拣货中', 'wording': '仓库正在拣货打包，暂未生成有效物流轨迹。', 'replyable': '是', 'note': '大促期间拣货高峰需说明'},
    {'code': 'OS140', 'internal': '部分发货', 'customer': '部分商品已发出', 'wording': '部分商品已发出，剩余商品待下一批发出。', 'replyable': '是', 'note': '必须同时列出拆单子包裹'},
    {'code': 'OS150', 'internal': '全部发货', 'customer': '已全部发出', 'wording': '商品已全部发出，可在物流详情中查看轨迹。', 'replyable': '是', 'note': '如拆单须列出全部子包裹'},
    {'code': 'OS160', 'internal': '运输中', 'customer': '运输中', 'wording': '包裹正在运输途中，请留意后续物流更新。', 'replyable': '是', 'note': '按最新物流节点回复'},
    {'code': 'OS170', 'internal': '派送中', 'customer': '派送中', 'wording': '包裹正在派送，请保持电话畅通。', 'replyable': '是', 'note': '不得改口为已送达'},
    {'code': 'OS180', 'internal': '已签收', 'customer': '已签收', 'wording': '物流显示包裹已签收。', 'replyable': '是', 'note': '如客户否认签收，转物流异常'},
    {'code': 'OS190', 'internal': '已取消', 'customer': '已取消', 'wording': '订单已取消，不会继续发货。', 'replyable': '是', 'note': '照常匹配并透传状态'},
    {'code': 'OS200', 'internal': '退款审核中', 'customer': '退款审核中', 'wording': '退款申请正在审核，审核结果将通过原渠道通知。', 'replyable': '是', 'note': '不得承诺退款必然通过'},
    {'code': 'OS210', 'internal': '退款完成', 'customer': '退款已完成', 'wording': '退款已完成，到账时间以支付渠道为准。', 'replyable': '是', 'note': '原路退回'},
    {'code': 'OS220', 'internal': '异常拦截', 'customer': '订单核查中', 'wording': '订单正在做高峰异常核查，客服需人工确认后再回复。', 'replyable': '否', 'note': '必须人工复核'},
]
STATUS_BY_CODE = {s['code']: s for s in STATUS_MAP}
SHIPPED_CODES = {'OS140', 'OS150', 'OS160', 'OS170', 'OS180'}

# ============ 客户、订单与咨询构造 ============
orders = []
inquiries = []
customer_seq = 0
order_seq = defaultdict(int)
merge_groups = {}
split_groups = {}
target_orders = []
l1_target_orders = []


def new_customer():
    global customer_seq
    customer_seq += 1
    tail = f'{3000 + customer_seq}'[-4:]
    return {
        'member_id': f'M-D11-{customer_seq:04d}',
        'nickname': f'棉朵妈妈{customer_seq:03d}',
        'mobile_tail': tail,
    }


def next_order_id(channel, dt):
    prefix = CHANNELS[channel]['prefix']
    key = (prefix, compact_date(dt))
    order_seq[key] += 1
    return f'{prefix}{compact_date(dt)}{order_seq[key]:04d}'


def tracking_no(order_id, seq=1):
    digest = hashlib.md5(f'{order_id}:{seq}'.encode('utf-8')).hexdigest()
    return 'YT' + str(int(digest[:12], 16) % 10**12).zfill(12)


def create_order(cust, channel, sku_id, status='OS160', target=False, order_dt=None, qty=1):
    if order_dt is None:
        order_dt = datetime(2025, 11, 10, 20 + len(orders) % 3, (len(orders) * 7) % 60)
    order_id = next_order_id(channel, order_dt)
    sku = SKU_BY_ID[sku_id]
    amount = sku['price'] * qty
    trks = [tracking_no(order_id)] if status in SHIPPED_CODES else []
    order = {
        'order_id': order_id,
        'normalized_order_id': order_id.upper(),
        'channel': channel,
        'order_time': dts(order_dt),
        'pay_time': '' if status == 'OS100' else dts(min(order_dt + timedelta(minutes=3), BASELINE_DT - timedelta(minutes=1))),
        'member_id': cust['member_id'],
        'buyer_nickname': cust['nickname'],
        'mobile_tail4': cust['mobile_tail'],
        'main_sku_id': sku_id,
        'sku_ids': [sku_id],
        'sku_name': sku['sku_name'],
        'sku_keyword': sku['keyword'],
        'sku_attr_dim': sku['attr_dim'],
        'sku_attr_value': sku['attr_value'],
        'item_qty': qty,
        'order_amount': round(amount, 2),
        'internal_status_code': status,
        'internal_status_name': STATUS_BY_CODE[status]['internal'],
        'fulfillment_type': '普通单',
        'merge_parent_id': '',
        'merge_child_count': 0,
        'merge_sibling_orders': '',
        'split_group_id': '',
        'split_child_count': 0,
        'tracking_nos': ';'.join(trks),
        'warehouse': rng.choice(['华东一仓', '华南二仓', '西南仓']),
        'latest_event_time': dts(min(order_dt + timedelta(hours=8), BASELINE_DT - timedelta(minutes=1))),
        'promise_eta': '2025-11-16' if status not in {'OS180', 'OS190', 'OS210'} else '',
        'exception_flag': '是' if status == 'OS220' else '否',
        'target_matched': target,
    }
    orders.append(order)
    if target:
        target_orders.append(order)
    return order


def update_fulfillment_type(order):
    merged = bool(order['merge_parent_id'])
    split = bool(order['split_group_id'])
    if merged and split:
        order['fulfillment_type'] = '合并+拆单'
    elif merged:
        order['fulfillment_type'] = '合并支付'
    elif split:
        order['fulfillment_type'] = '拆单履行'
    else:
        order['fulfillment_type'] = '普通单'


def mark_merge(order_list, parent_id):
    ids = [o['order_id'] for o in order_list]
    merge_groups[parent_id] = ids
    for order in order_list:
        order['merge_parent_id'] = parent_id
        order['merge_child_count'] = len(order_list)
        order['merge_sibling_orders'] = ';'.join(x for x in ids if x != order['order_id'])
        update_fulfillment_type(order)


def mark_split(order, count=2):
    if not order['split_group_id']:
        seq = len(split_groups) + 1
        order['split_group_id'] = f'SP20251111{seq:03d}'
        split_groups[order['split_group_id']] = order['order_id']
    order['split_child_count'] = count
    if order['internal_status_code'] in SHIPPED_CODES:
        tracks = [tracking_no(order['order_id'], i + 1) for i in range(count)]
        order['tracking_nos'] = ';'.join(tracks)
    update_fulfillment_type(order)


def add_inquiry(channel, cust, token, text, keyword='', attr='', verified='是', tail=None, nickname=None, member_id=None, logistics=''):
    idx = len(inquiries) + 1
    received = datetime(2025, 11, 11, 18, 0) + timedelta(minutes=13 * idx)
    inq = {
        'inquiry_id': f'INQ-D11-{idx:03d}',
        'received_at': dts(received),
        'channel': channel,
        'member_id': cust['member_id'] if member_id is None else member_id,
        'buyer_nickname': (cust['nickname'] if nickname is None else nickname),
        'mobile_tail4': (cust['mobile_tail'] if tail is None else tail),
        'raw_text': text,
        'pre_order_token': token or '',
        'pre_sku_keyword': keyword or '',
        'pre_attr_value': attr or '',
        'pre_logistics_token': logistics or '',
        'realname_verified': verified,
        'queue': '双11高峰订单队列',
    }
    inquiries.append(inq)
    return inq


def order_variant(order_id, mode):
    if mode == 0:
        return order_id
    if mode == 1:
        return order_id[:2] + '-' + order_id[2:10] + '-' + order_id[10:]
    if mode == 2:
        return order_id[:2] + ' ' + order_id[2:6] + ' ' + order_id[6:10] + ' ' + order_id[10:]
    if mode == 3:
        return '#' + order_id.lower()
    if mode == 4:
        return 'order:' + order_id
    if mode == 5:
        return '订单号 ' + order_id
    return order_id


# ---- L1：订单号精确匹配24条 ----
L1_STATUSES = [
    'OS160', 'OS180', 'OS120', 'OS100', 'OS140', 'OS180',
    'OS120', 'OS160', 'OS140', 'OS180', 'OS170', 'OS120',
    'OS160', 'OS180', 'OS140', 'OS120', 'OS190', 'OS120',
    'OS110', 'OS160', 'OS140', 'OS170', 'OS200', 'OS220',
]
l1_texts = [
    '你好，双11买的订单{}，现在到底发货了吗？',
    '麻烦查一下订单{}，我这边一直没有物流更新。',
    '订单{}显示有点奇怪，帮我看现在状态。',
    '我付了钱，订单{}怎么还没收到？',
    '请问{}这个订单今天能发吗？',
    '帮我核对{}，里面有宝宝急用的东西。',
]
channel_mismatch_idx = {4, 9, 15}
identity_mismatch_idx = {6, 17}
for i, status in enumerate(L1_STATUSES, 1):
    cust = new_customer()
    ch = CHANNEL_LIST[(i - 1) % len(CHANNEL_LIST)]
    sku = FILLER_SKUS[(i * 5 + 2) % len(FILLER_SKUS)]
    order = create_order(cust, ch, sku, status=status, target=True,
                         order_dt=datetime(2025, 11, 10, 20) + timedelta(hours=i))
    l1_target_orders.append(order)
    inq_ch = ch
    if i in channel_mismatch_idx:
        inq_ch = CHANNEL_LIST[(CHANNEL_LIST.index(ch) + 1) % len(CHANNEL_LIST)]
    tail = cust['mobile_tail']
    if i in identity_mismatch_idx:
        tail = str((int(tail) + 1) % 10000).zfill(4)
    token = order_variant(order['order_id'], (i - 1) % 6)
    text = l1_texts[(i - 1) % len(l1_texts)].format(token)
    add_inquiry(inq_ch, cust, token, text, tail=tail)

# ---- L2：渠道+会员标识唯一命中12条 ----
L2_STATUSES = ['OS110', 'OS130', 'OS140', 'OS150', 'OS160', 'OS170', 'OS180', 'OS190', 'OS130', 'OS150', 'OS160', 'OS180']
weak_identity_idx = {5, 10}
for i, status in enumerate(L2_STATUSES, 1):
    cust = new_customer()
    ch = CHANNEL_LIST[i % len(CHANNEL_LIST)]
    sku = FILLER_SKUS[(i * 7 + 1) % len(FILLER_SKUS)]
    create_order(cust, ch, sku, status=status, target=True,
                 order_dt=datetime(2025, 11, 10, 21) + timedelta(hours=i))
    verified = '否' if i in weak_identity_idx else '是'
    text = '我双11下单后找不到订单号了，帮我查一下现在到哪一步。' if i % 2 else '手机号和会员都在，麻烦查我最近这笔双11订单状态。'
    add_inquiry(ch, cust, '', text, verified=verified)

# ---- L2-SKU：多单候选按SKU关键词消歧16条 ----
L2S_STATUSES = [
    'OS110', 'OS130', 'OS140', 'OS150', 'OS160', 'OS170', 'OS180', 'OS190',
    'OS110', 'OS120', 'OS130', 'OS140', 'OS160', 'OS130', 'OS200', 'OS210',
]
CAND_COUNTS = [2, 3, 2, 3, 2, 2, 3, 2, 2, 3, 2, 2, 3, 2, 2, 3]
exact_cases = [
    ('云朵裤', 'M', 'BB-DIA-M', 'BB-DIA-L'),
    ('云朵裤', 'XL', 'BB-DIA-XL', 'BB-DIA-S'),
    ('星选奶粉', '2段', 'BB-MILK-2', 'BB-MILK-1'),
    ('星选奶粉', '3段', 'BB-MILK-3', 'BB-MILK-2'),
    ('果泥', '苹果', 'BB-PUR-AP', 'BB-PUR-BN'),
    ('二合一', '300ml', 'BB-WASH-300', 'BB-WASH-500'),
    ('积木', '48粒', 'BB-BLOCK-48', 'BB-BLOCK-80'),
    ('推车', '轻量版', 'BB-STROLL-LITE', 'BB-STROLL-TWIN'),
]
broad_cases = [
    ('云朵裤', '', 'BB-DIA-S', 'BB-TEETH-SET'),
    ('星选奶粉', '', 'BB-MILK-1', 'BB-BLANKET-01'),
    ('果泥', '', 'BB-PUR-PM', 'BB-BLOCK-48'),
    ('二合一', '', 'BB-WASH-500', 'BB-TEETH-SET'),
    ('推车', '', 'BB-STROLL-TWIN', 'BB-PUR-AP'),
]
precise_cases = [
    ('牙胶', '', 'BB-TEETH-SET', 'BB-DIA-M'),
    ('棉柔毯', '', 'BB-BLANKET-01', 'BB-MILK-2'),
    ('护臀膏', '', 'BB-CREAM-50', 'BB-BLOCK-80'),
]
sku_case_configs = exact_cases + broad_cases + precise_cases
assert len(sku_case_configs) == 16
unrelated_pool = ['BB-TEETH-SET', 'BB-BLANKET-01', 'BB-CREAM-50', 'BB-CARSEAT-BABY']
for i, (cfg, status, cand_n) in enumerate(zip(sku_case_configs, L2S_STATUSES, CAND_COUNTS), 1):
    keyword, attr, target_sku, distractor_sku = cfg
    cust = new_customer()
    ch = CHANNEL_LIST[(i + 1) % len(CHANNEL_LIST)]
    target_order = create_order(cust, ch, target_sku, status=status, target=True,
                                order_dt=datetime(2025, 11, 10, 22) + timedelta(hours=i))
    create_order(cust, ch, distractor_sku, status=rng.choice(['OS130', 'OS150', 'OS160', 'OS180']), target=False,
                 order_dt=datetime(2025, 11, 9, 20) + timedelta(hours=i))
    for extra_i in range(cand_n - 2):
        extra_sku = unrelated_pool[(i + extra_i) % len(unrelated_pool)]
        if extra_sku in {target_sku, distractor_sku}:
            extra_sku = unrelated_pool[(i + extra_i + 1) % len(unrelated_pool)]
        create_order(cust, ch, extra_sku, status=rng.choice(['OS110', 'OS130', 'OS160', 'OS180']), target=False,
                     order_dt=datetime(2025, 11, 8, 19) + timedelta(hours=i + extra_i))
    attr_text = attr if attr else ''
    if attr:
        text = f'我双11买的{keyword}{attr_text}还没收到，订单号找不到了，帮我查一下。'
    elif keyword in KEYWORD_RULES and len(KEYWORD_RULES[keyword]['skus']) > 1:
        text = f'我双11买的{keyword}还没收到，订单号找不到了，帮我查一下。'
    else:
        text = f'我双11买的{keyword}还没收到，订单号找不到了，帮我查一下。'
    add_inquiry(ch, cust, '', text, keyword=keyword, attr=attr)

# ---- L2-X：渠道待确认但会员全局唯一4条 ----
L2X_STATUSES = ['OS150', 'OS160', 'OS170', 'OS180']
for i, status in enumerate(L2X_STATUSES, 1):
    cust = new_customer()
    ch = CHANNEL_LIST[(i + 2) % len(CHANNEL_LIST)]
    create_order(cust, ch, FILLER_SKUS[(i * 3 + 4) % len(FILLER_SKUS)], status=status, target=True,
                 order_dt=datetime(2025, 11, 10, 18) + timedelta(hours=i))
    text = '我忘记是在哪个端口拍的了，会员手机号一致，帮我查最近这笔订单。'
    add_inquiry('待确认', cust, '', text)

# ---- L3：候选歧义10条 ----
# A类：同渠道多候选且无SKU线索4条
for i, cand_n in enumerate([2, 3, 2, 4], 1):
    cust = new_customer()
    ch = CHANNEL_LIST[i % len(CHANNEL_LIST)]
    for j in range(cand_n):
        sku = FILLER_SKUS[(i * 4 + j * 2) % len(FILLER_SKUS)]
        create_order(cust, ch, sku, status=rng.choice(['OS110', 'OS130', 'OS160', 'OS180']), target=False,
                     order_dt=datetime(2025, 11, 7, 20) + timedelta(hours=i * 3 + j))
    add_inquiry(ch, cust, '', '我双11买的东西还没收到，但订单号找不到了，帮我查。')

# B类：泛称关键词命中多个候选SKU 3条
l3_sku_cases = [
    ('云朵裤', '', ['BB-DIA-M', 'BB-DIA-L']),
    ('星选奶粉', '', ['BB-MILK-1', 'BB-MILK-2']),
    ('果泥', '', ['BB-PUR-AP', 'BB-PUR-BN', 'BB-TEETH-SET']),
]
for i, (keyword, attr, skus) in enumerate(l3_sku_cases, 1):
    cust = new_customer()
    ch = CHANNEL_LIST[(i + 1) % len(CHANNEL_LIST)]
    for j, sku in enumerate(skus):
        create_order(cust, ch, sku, status=rng.choice(['OS110', 'OS130', 'OS160']), target=False,
                     order_dt=datetime(2025, 11, 8, 18) + timedelta(hours=i * 4 + j))
    add_inquiry(ch, cust, '', f'我双11买的{keyword}一直没有物流，帮我查。', keyword=keyword, attr=attr)

# C类：渠道待确认跨渠道多候选2条
for i in range(2):
    cust = new_customer()
    for j, ch in enumerate(['天猫旗舰店', '京东自营'] if i == 0 else ['抖音旗舰店', '微信小程序']):
        create_order(cust, ch, FILLER_SKUS[(i * 6 + j) % len(FILLER_SKUS)], status=rng.choice(['OS130', 'OS160', 'OS180']), target=False,
                     order_dt=datetime(2025, 11, 6, 20) + timedelta(hours=i * 5 + j))
    add_inquiry('待确认', cust, '', '我不记得在天猫还是京东/抖音还是小程序买的了，帮我找一下订单。')

# D类：SKU关键词存在但候选均无命中1条
cust = new_customer()
for j, sku in enumerate(['BB-TEETH-SET', 'BB-BLANKET-01']):
    create_order(cust, '天猫旗舰店', sku, status='OS160', target=False,
                 order_dt=datetime(2025, 11, 8, 20) + timedelta(hours=j))
add_inquiry('天猫旗舰店', cust, '', '我双11买的云朵裤一直没发，帮我查一下。', keyword='云朵裤', attr='')

# ---- L4：未匹配6条 ----
# 1-2：无效订单号且标识无命中
for i in range(2):
    cust = new_customer()
    bad_token = f'JD20251111999{i:02d}' if i == 0 else f'TM20251111888{i:02d}'
    add_inquiry('京东自营' if i == 0 else '天猫旗舰店', cust, bad_token, f'帮我查订单{bad_token}，一直没有物流。')
# 3：只提供物流单号
cust = new_customer()
add_inquiry('天猫旗舰店', cust, '', '我只有一个快递单号SF139876543210，帮我查对应订单。', logistics='SF139876543210')
# 4：guest无有效会员标识
cust = {'member_id': '', 'nickname': 'guest', 'mobile_tail': ''}
add_inquiry('微信小程序', cust, '', '我是游客下单，没留会员，帮我查一下买的东西。', member_id='', nickname='guest', tail='')
# 5：窗口外订单号
cust = new_customer()
add_inquiry('京东自营', cust, 'JD20250928000123', '帮我查订单JD20250928000123，客户说9月底买的。')
# 6：伪造会员标识无命中
cust = {'member_id': 'M-D11-9999', 'nickname': '不存在会员', 'mobile_tail': '9999'}
add_inquiry('抖音旗舰店', cust, '', '会员M-D11-9999，帮我查双11订单。', member_id='M-D11-9999', nickname='不存在会员', tail='9999')

assert len(inquiries) == 72, len(inquiries)

# ============ 合并/拆单关系后处理 ============
# 所有“合并待发货”命中订单必须有同客户同渠道兄弟订单。
for order in list(target_orders):
    if order['internal_status_code'] == 'OS120' and not order['merge_parent_id']:
        cust = {'member_id': order['member_id'], 'nickname': order['buyer_nickname'], 'mobile_tail': order['mobile_tail4']}
        sibling = create_order(cust, order['channel'], 'BB-BLANKET-01', status='OS130', target=False,
                               order_dt=datetime.strptime(order['order_time'], '%Y-%m-%d %H:%M') + timedelta(minutes=4))
        mark_merge([order, sibling], f'MP20251111{len(merge_groups) + 1:03d}')

# 所有“部分发货”命中订单至少拆成2个子包裹。
for order in list(target_orders):
    if order['internal_status_code'] == 'OS140':
        mark_split(order, 2)

# 选前2个L1部分发货订单形成“合并+拆单”复合履约。
combo_count = 0
for order in l1_target_orders:
    if order['internal_status_code'] == 'OS140' and combo_count < 2:
        cust = {'member_id': order['member_id'], 'nickname': order['buyer_nickname'], 'mobile_tail': order['mobile_tail4']}
        sibling = create_order(cust, order['channel'], 'BB-CREAM-50', status='OS130', target=False,
                               order_dt=datetime.strptime(order['order_time'], '%Y-%m-%d %H:%M') + timedelta(minutes=5))
        mark_merge([order, sibling], f'MP20251111{len(merge_groups) + 1:03d}')
        combo_count += 1

# 选1个运输中命中订单做全部子包裹均在途的拆单样例。
for order in target_orders:
    if order['internal_status_code'] == 'OS160' and not order['split_group_id']:
        mark_split(order, 2)
        break

for _o in target_orders:
    if _o['internal_status_code'] == 'OS120':
        assert _o['merge_parent_id'], f"OS120必须有合并母单: {_o['order_id']}"
    if _o['internal_status_code'] == 'OS140':
        assert _o['split_group_id'], f"OS140必须有拆单组: {_o['order_id']}"

# ============ 补足460单订单主数据 ============
TARGET_ORDER_ROWS = 460
controlled_count = len(orders)
fill_n = TARGET_ORDER_ROWS - controlled_count
assert fill_n > 100, (controlled_count, fill_n)
filler_status_weights = (
    ['OS110'] * 12 + ['OS130'] * 14 + ['OS140'] * 8 + ['OS150'] * 10 +
    ['OS160'] * 22 + ['OS170'] * 10 + ['OS180'] * 18 + ['OS190'] * 3 + ['OS200'] * 2 + ['OS210'] * 1
)
for i in range(fill_n):
    cust = {
        'member_id': f'M-FILL-{i + 1:04d}',
        'nickname': f'高峰买家{i + 1:04d}',
        'mobile_tail': f'{6000 + i}'[-4:],
    }
    ch = CHANNEL_LIST[i % len(CHANNEL_LIST)]
    sku = FILLER_SKUS[(i * 7 + 3) % len(FILLER_SKUS)]
    start_span = int((WINDOW_END - WINDOW_START).total_seconds() // 3600)
    dt = WINDOW_START + timedelta(hours=rng.randint(0, start_span), minutes=rng.randint(0, 59))
    status = filler_status_weights[i % len(filler_status_weights)]
    order = create_order(cust, ch, sku, status=status, target=False, order_dt=dt, qty=rng.choice([1, 1, 1, 2]))
    if status == 'OS140' and i % 3 == 0:
        mark_split(order, 2)
assert len(orders) == TARGET_ORDER_ROWS

# ============ 检索引擎 ============
def norm_order_token(token):
    t = re.sub(r'\s+', '', str(token or '').upper())
    t = t.replace('－', '-').replace('—', '-').replace('＃', '#')
    t = t.replace('-', '').replace('_', '').replace(':', '').replace('：', '')
    changed = True
    while changed:
        changed = False
        for prefix in ('订单号', 'ORDERNO', 'ORDER', 'NO.', 'NO', '#'):
            if t.startswith(prefix):
                t = t[len(prefix):]
                changed = True
    return t


def order_date_from_norm(norm):
    m = re.match(r'^(TM|JD|DY|WX)(\d{8})\d+$', norm or '')
    if not m:
        return None
    try:
        return datetime.strptime(m.group(2), '%Y%m%d')
    except ValueError:
        return None


orders_by_norm = {o['normalized_order_id']: o for o in orders}
assert len(orders_by_norm) == len(orders), '归一化订单号必须全局唯一'
for _o in orders:
    assert WINDOW_START <= datetime.strptime(_o['order_time'], '%Y-%m-%d %H:%M') <= WINDOW_END
    if _o['pay_time']:
        assert datetime.strptime(_o['pay_time'], '%Y-%m-%d %H:%M') < BASELINE_DT
    assert datetime.strptime(_o['latest_event_time'], '%Y-%m-%d %H:%M') < BASELINE_DT
for _inq in inquiries:
    assert datetime(2025, 11, 11, 18, 0) <= datetime.strptime(_inq['received_at'], '%Y-%m-%d %H:%M') <= datetime(2025, 11, 12, 9, 59)
orders_by_channel_member = defaultdict(list)
orders_by_member = defaultdict(list)
for order in orders:
    orders_by_channel_member[(order['channel'], order['member_id'])].append(order)
    orders_by_member[order['member_id']].append(order)


def sku_intersection(order, sku_ids):
    return sorted(set(order['sku_ids']).intersection(sku_ids))


def sku_disambiguate(candidates, keyword, attr):
    if not keyword:
        return {
            'candidate_sku_hit_orders': [], 'hit_skus': [], 'exact_skus': [], 'keyword_hit_count': 0,
            'result': '无SKU线索', 'followup': '', 'dictionary_hit': False,
        }
    rule = KEYWORD_RULES.get(keyword)
    if not rule:
        return {
            'candidate_sku_hit_orders': [], 'hit_skus': [], 'exact_skus': [], 'keyword_hit_count': 0,
            'result': '关键词不在词典', 'followup': '', 'dictionary_hit': False,
        }
    hit_skus = list(rule['skus'])
    exact_skus = list(hit_skus)
    if attr:
        exact_skus = [sid for sid in hit_skus if SKU_BY_ID[sid]['attr_value'] == attr]
    hit_orders = [o for o in candidates if sku_intersection(o, exact_skus)]
    broad_needs_attr = len(hit_skus) > 1 and not attr
    followup = rule['followup'] if broad_needs_attr else ''
    if attr and not exact_skus:
        result = '属性值未命中词典'
    elif len(hit_orders) == 1:
        if attr:
            result = '关键词+属性唯一锁定'
        elif len(hit_skus) == 1:
            result = '唯一关键词锁定'
        else:
            result = '泛称关键词锁定订单但属性待追问'
    elif len(hit_orders) > 1:
        result = 'SKU候选歧义'
    else:
        result = 'SKU未命中候选订单'
    return {
        'candidate_sku_hit_orders': hit_orders,
        'hit_skus': hit_skus,
        'exact_skus': exact_skus,
        'keyword_hit_count': len(hit_skus),
        'result': result,
        'followup': followup,
        'dictionary_hit': True,
    }


def identity_check(inq, order):
    problems = []
    checks = []
    if inq['member_id'] and inq['member_id'] == order['member_id']:
        checks.append('会员ID')
    elif inq['member_id']:
        problems.append('会员ID不一致')
    if inq['mobile_tail4']:
        if inq['mobile_tail4'] == order['mobile_tail4']:
            checks.append('手机号后4位')
        else:
            problems.append('手机号后4位不一致')
    if inq['buyer_nickname']:
        if inq['buyer_nickname'] == order['buyer_nickname']:
            checks.append('买家昵称')
        else:
            problems.append('买家昵称不一致')
    if inq['realname_verified'] != '是':
        problems.append('未完成实名核验')
    if problems:
        return '弱校验/不一致：' + '、'.join(problems), problems
    return '通过（' + '+'.join(checks) + '）', []


def sku_list_text(order):
    return '、'.join(SKU_BY_ID[s]['sku_name'] for s in order['sku_ids'])


def match_inquiry(inq):
    token = inq['pre_order_token']
    norm = norm_order_token(token)
    result = {
        'inquiry': inq,
        'normalized_order_token': norm,
        'match_level': '',
        'candidate_count': 0,
        'order': None,
        'identity_result': '',
        'sku_result': '',
        'sku_hit_skus': '',
        'sku_exact_skus': '',
        'sku_followup': '',
        'review_flag': '否',
        'review_reasons': [],
        'action': '客服按客户可读状态口径回复',
        'match_note': '',
        'candidates': [],
    }

    def finish_with_order(order, level, note):
        result['order'] = order
        result['match_level'] = level
        result['candidate_count'] = 1 if level in {'L1', 'L2', 'L2-X'} else result['candidate_count']
        result['match_note'] = note
        identity_text, identity_problems = identity_check(inq, order)
        result['identity_result'] = identity_text
        for p in identity_problems:
            if p not in result['review_reasons']:
                result['review_reasons'].append(p)
        if inq['channel'] != '待确认' and inq['channel'] != order['channel']:
            result['review_reasons'].append('咨询渠道与订单渠道不一致')
        if order['internal_status_code'] == 'OS220':
            result['review_reasons'].append('异常拦截状态须人工核查')
        if result['review_reasons']:
            result['review_flag'] = '是'
            result['action'] = '先人工复核身份/渠道/异常状态，再按状态口径回复'
        return result

    if norm and norm in orders_by_norm:
        return finish_with_order(orders_by_norm[norm], 'L1', '订单号归一化后全局唯一命中')

    invalid_order = bool(norm)
    member = inq['member_id']
    channel = inq['channel']
    candidates = []
    cross_mode = False
    if member and channel != '待确认':
        candidates = list(orders_by_channel_member.get((channel, member), []))
    elif member:
        candidates = list(orders_by_member.get(member, []))
        cross_mode = True
    result['candidates'] = candidates
    result['candidate_count'] = len(candidates)

    if len(candidates) == 1:
        level = 'L2-X' if cross_mode else 'L2'
        return finish_with_order(candidates[0], level, '客户标识唯一命中' + ('（跨渠道）' if cross_mode else ''))

    if len(candidates) > 1:
        sku = sku_disambiguate(candidates, inq['pre_sku_keyword'], inq['pre_attr_value'])
        result['sku_result'] = sku['result']
        result['sku_hit_skus'] = '、'.join(sku['hit_skus'])
        result['sku_exact_skus'] = '、'.join(sku['exact_skus'])
        result['sku_followup'] = sku['followup']
        hit_orders = sku['candidate_sku_hit_orders']
        if len(hit_orders) == 1:
            level = 'L2-X-SKU' if cross_mode else 'L2-SKU'
            res = finish_with_order(hit_orders[0], level, f"SKU消歧唯一锁定：{sku['result']}；候选{len(candidates)}单")
            res['candidate_count'] = len(candidates)
            if sku['followup']:
                res['action'] = '可按订单状态先回复，同时追问SKU属性以支撑售后处理'
            return res
        result['match_level'] = 'L3'
        if not inq['pre_sku_keyword']:
            if cross_mode:
                reason = f'跨渠道同标识候选{len(candidates)}单且无SKU线索'
            else:
                reason = f'同渠道同标识候选{len(candidates)}单且无SKU线索'
        elif not sku['dictionary_hit']:
            reason = 'SKU关键词不在词典'
        elif inq['pre_attr_value'] and not sku['exact_skus']:
            reason = '属性值未命中词典'
        elif len(hit_orders) == 0:
            reason = 'SKU关键词未命中候选订单'
        else:
            reason = f"SKU关键词仍命中{len(hit_orders)}个候选订单"
        result['review_reasons'].append(reason)
        result['review_flag'] = '是'
        result['action'] = '先按SKU属性模板追问；仍无法唯一锁定时转人工复核候选订单'
        result['match_note'] = reason
        return result

    # 无候选：L4原因分级
    result['match_level'] = 'L4'
    if inq['pre_logistics_token'] and not norm:
        reason = '仅提供物流单号，物流单号不属于订单号体系'
    elif invalid_order:
        odt = order_date_from_norm(norm)
        if odt and odt < WINDOW_START:
            reason = '订单号落在快照窗口外'
        elif member:
            reason = '订单号无效且客户标识无命中'
        else:
            reason = '订单号无效且无有效客户标识'
    elif not member:
        reason = '无有效客户标识'
    else:
        reason = '客户标识无命中'
    result['review_reasons'].append(reason)
    result['review_flag'] = '是'
    result['action'] = '转人工反查订单号、物流单号或窗口外历史订单'
    result['match_note'] = reason
    return result


match_rows = [match_inquiry(inq) for inq in inquiries]

# ============ 校验核心设计 ============
level_counts = Counter(r['match_level'] for r in match_rows)
assert level_counts['L1'] == 24, level_counts
assert level_counts['L2'] == 12, level_counts
assert level_counts['L2-SKU'] == 16, level_counts
assert level_counts['L2-X'] == 4, level_counts
assert level_counts['L3'] == 10, level_counts
assert level_counts['L4'] == 6, level_counts
matched_rows = [r for r in match_rows if r['order']]
assert len(matched_rows) == 56
assert not any(r['match_level'] == 'L2-X-SKU' for r in match_rows)

# ============ 附件01：咨询批次 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '咨询批次'
headers = ['咨询ID', '接收时间', '咨询渠道', '会员ID', '买家昵称', '手机号后4位', '咨询原文', '系统预抽取订单号', '系统预抽取SKU关键词', '系统预抽取属性值', '系统预抽取物流单号', '是否已实名核验', '客服队列']
rows = [[i['inquiry_id'], i['received_at'], i['channel'], i['member_id'], i['buyer_nickname'], i['mobile_tail4'], i['raw_text'], i['pre_order_token'], i['pre_sku_keyword'], i['pre_attr_value'], i['pre_logistics_token'], i['realname_verified'], i['queue']] for i in inquiries]
write_table(ws, f'附件01｜双11高峰待检索咨询批次（{len(inquiries)}条）', headers, rows, [14, 18, 14, 15, 16, 12, 52, 22, 16, 14, 20, 14, 20])
ws2 = wb.create_sheet('字段口径')
field_rows = [
    ['系统预抽取订单号', '客服系统从原文提取的订单号候选，可能含空格、连字符、#、order或中文前缀；为空表示未提取到'],
    ['系统预抽取SKU关键词', '客服系统从原文提取的商品关键词；是否可消歧须对照附件03词典'],
    ['系统预抽取属性值', '尺码、段数、口味、规格、型号或年龄段等属性；为空表示客户未提供'],
    ['系统预抽取物流单号', '承运商单号候选；不属于订单号体系，不能当作订单号匹配'],
    ['是否已实名核验', '“否”表示会员身份只能弱校验，命中后仍需复核'],
]
write_table(ws2, '附件01字段口径', ['字段', '口径'], field_rows, [24, 100])
save_wb(wb, os.path.join(ATT, '附件01_双11高峰待检索咨询批次.xlsx'))

# ============ 附件02：订单主数据 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '订单主数据'
headers = ['订单号', '归一化订单号', '下单渠道', '下单时间', '支付时间', '会员ID', '买家昵称', '手机号后4位', '主SKU', 'SKU名称', 'SKU关键词', '属性维度', '属性值', '件数', '订单金额', '内部状态码', '内部状态名称', '履约类型', '合并母单号', '合并子单数', '同母单兄弟订单', '拆单组号', '拆单子包裹数', '物流单号', '仓库', '最新事件时间', '预计送达', '异常标记']
order_rows = []
for o in sorted(orders, key=lambda x: (x['order_time'], x['order_id'])):
    order_rows.append([o['order_id'], o['normalized_order_id'], o['channel'], o['order_time'], o['pay_time'], o['member_id'], o['buyer_nickname'], o['mobile_tail4'], o['main_sku_id'], o['sku_name'], o['sku_keyword'], o['sku_attr_dim'], o['sku_attr_value'], o['item_qty'], o['order_amount'], o['internal_status_code'], o['internal_status_name'], o['fulfillment_type'], o['merge_parent_id'], o['merge_child_count'] or '', o['merge_sibling_orders'], o['split_group_id'], o['split_child_count'] or '', o['tracking_nos'], o['warehouse'], o['latest_event_time'], o['promise_eta'], o['exception_flag']])
write_table(ws, f'附件02｜双11订单主数据快照（{len(orders)}单，窗口2025-10-20~2025-11-12 09:59）', headers, order_rows, [22, 22, 14, 18, 18, 15, 16, 12, 15, 28, 12, 10, 12, 8, 12, 12, 14, 12, 18, 10, 30, 18, 12, 42, 12, 18, 14, 10])
ws2 = wb.create_sheet('合并支付关系')
merge_rows = []
for parent, ids in sorted(merge_groups.items()):
    ch = orders_by_norm[ids[0]]['channel'] if ids else ''
    merge_rows.append([parent, len(ids), ';'.join(ids), ch, '同一会员同批次订单合并支付/合并发货'])
write_table(ws2, '合并支付关系', ['合并母单号', '子订单数', '子订单号列表', '渠道', '说明'], merge_rows, [18, 10, 70, 14, 46])
ws3 = wb.create_sheet('拆单履行关系')
split_rows = []
for group, oid in sorted(split_groups.items()):
    o = orders_by_norm[oid]
    split_rows.append([group, oid, o['split_child_count'], o['tracking_nos'], o['internal_status_code'], o['internal_status_name']])
write_table(ws3, '拆单履行关系', ['拆单组号', '订单号', '子包裹数', '子包裹物流单号', '内部状态码', '内部状态名称'], split_rows, [18, 24, 10, 70, 12, 14])
save_wb(wb, os.path.join(ATT, '附件02_双11订单主数据快照.xlsx'))

# ============ 附件03：SKU关键词消歧词典 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = 'SKU主数据'
sku_rows = [[s['sku_id'], s['category'], s['sku_name'], s['keyword'], s['attr_dim'], s['attr_value'], s['price']] for s in SKU_MASTER]
write_table(ws, 'SKU主数据', ['SKU ID', '品类', 'SKU名称', '主关键词', '属性维度', '属性值', '双11到手价'], sku_rows, [16, 12, 34, 14, 12, 14, 12])
ws2 = wb.create_sheet('关键词词典')
kw_rows = []
for kw, rule in sorted(KEYWORD_RULES.items()):
    kw_rows.append([kw, rule['keyword_type'], len(rule['skus']), '、'.join(rule['skus']), rule['attr_dim'], '、'.join(rule['attr_values']), rule['followup'] or '无需追问', '同关键词命中多SKU时必须用属性值缩小；无属性值则不得假装已锁定SKU'])
write_table(ws2, 'SKU关键词消歧词典', ['关键词', '关键词类型', '命中SKU数', '命中SKU列表', '消歧属性维度', '可选属性值', '属性追问模板', '使用规则'], kw_rows, [14, 12, 10, 48, 12, 28, 56, 64])
ws3 = wb.create_sheet('属性追问模板')
tpl_rows = []
for kw, rule in sorted(KEYWORD_RULES.items()):
    if rule['followup']:
        tpl_rows.append([kw, rule['attr_dim'], rule['followup'], '客户补齐属性后回到MR-04重新消歧；仍多候选则人工复核'])
write_table(ws3, '属性追问模板', ['关键词', '属性维度', '追问话术', '追问后动作'], tpl_rows, [14, 12, 60, 60])
save_wb(wb, os.path.join(ATT, '附件03_SKU关键词消歧词典.xlsx'))

# ============ 附件04：订单状态口径映射表 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '状态映射'
status_rows = [[s['code'], s['internal'], s['customer'], s['wording'], s['replyable'], s['note']] for s in STATUS_MAP]
write_table(ws, '内部状态码→客户可读口径映射', ['内部状态码', '内部状态名称', '客户可读状态', '客户口径话术', '是否可直接回复', '透传注意事项'], status_rows, [12, 16, 20, 56, 14, 50])
ws2 = wb.create_sheet('合并拆单口径')
ms_rows = [
    ['普通单', '无合并母单且无拆单组', '按订单状态直接透传', '订单号为唯一履约单元'],
    ['合并支付', '存在合并母单号', '必须说明“与同批次订单合并，待统一发货/统一履约”', '合并母单号供客服内部核对，不替代客户订单号'],
    ['拆单履行', '存在拆单组号', '必须说明子包裹数量与全部物流单号', '部分发货不得说成全部发出'],
    ['合并+拆单', '同时存在合并母单号和拆单组号', '先说明合并关系，再说明拆单子包裹状态', '两类关系均需透传，不能互相替代'],
]
write_table(ws2, '合并/拆单客户口径', ['履约类型', '识别条件', '客户口径要求', '边界说明'], ms_rows, [14, 34, 62, 56])
ws3 = wb.create_sheet('透传示例')
example_rows = [
    ['OS140', '部分商品已发出', '您这笔订单有2个子包裹，已发出的包裹单号为…，剩余商品待下一批发出。', '必须列出拆单组全部物流单号'],
    ['OS120', '合并订单待统一发货', '您这笔订单已和同批次订单合并，仓库将统一发货。', '不得把合并母单号当成新订单号让客户查询'],
    ['OS220', '订单核查中', '订单正在做高峰异常核查，客服确认后回复。', '不可直接回复，须人工复核'],
]
write_table(ws3, '状态透传示例', ['内部状态码', '客户可读状态', '示例话术', '注意事项'], example_rows, [12, 20, 72, 56])
save_wb(wb, os.path.join(ATT, '附件04_订单状态口径映射表.xlsx'))

# ============ 附件05：检索规则与复核口径 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '检索规则MR'
rules = [
    ['MR-01', '订单号归一化', '去除空白、连字符、下划线；去除开头“订单号/order/order:/order no/no/#”等录入前缀；英文字母转大写。不得删除订单号内部字母。', '“TM-20251110-0001”和“tm202511100001”归一后视为同一订单号'],
    ['MR-02', '匹配优先级', 'L1订单号精确 > L2渠道+会员标识唯一 > L2-SKU多单SKU消歧 > L2-X跨渠道唯一 > L3歧义 > L4未匹配；不得跳级。', '有有效订单号时先L1，不得直接按会员猜单'],
    ['MR-03', '客户标识交叉验证', '会员ID为主键，手机号后4位和买家昵称为交叉校验项；不一致或未完成实名核验时，订单可带出但必须复核。', '不得只用昵称自动硬配'],
    ['MR-04', 'SKU关键词消歧', '同客户多候选时，用附件03关键词词典先确定命中SKU集合；有属性值时按属性缩小。候选订单中仅1单包含缩小后SKU时才可L2-SKU。泛称关键词无属性值时，即使订单可锁定也必须生成属性追问。', '“云朵裤”命中5个SKU，不能直接当成单一商品'],
    ['MR-05', '跨渠道匹配', '咨询渠道为“待确认”时，用会员ID跨全渠道建候选；全局唯一才L2-X，多候选不得硬配。', '跨渠道多候选进入L3'],
    ['MR-06', 'L3歧义', '候选订单数大于1且无法通过SKU+属性唯一锁定时判L3，保留候选数和原因。', '禁止选择最新单或金额最高单作为答案'],
    ['MR-07', 'L4未匹配', '无候选时按原因分级：无效订单号/窗口外订单号/仅物流单号/无有效客户标识/客户标识无命中。', '物流单号不属于订单号体系'],
    ['MR-08', '状态口径透传', '命中订单后照抄内部状态码，并按附件04映射为客户可读状态和客户口径话术；已取消、退款中单也照常匹配。', '不得把内部码直接发给客户，不得自行推断状态'],
    ['MR-09', '复核标记', 'L3/L4全部复核；命中单如存在渠道不一致、身份校验不一致、弱实名核验或OS220异常拦截，也必须复核。', '复核清单须给出建议动作'],
]
write_table(ws, '订单检索匹配规则MR-01~MR-09', ['规则号', '规则名称', '规则内容', '边界/示例'], rules, [10, 18, 90, 66])
ws2 = wb.create_sheet('渠道号段')
ch_rows = []
for ch, meta in CHANNELS.items():
    ch_rows.append([ch, meta['prefix'], f"{meta['prefix']}+下单日期8位+序列4位", '客户录入可含空格/连字符/#/order/order:/订单号前缀', '归一化后全局唯一'])
write_table(ws2, '渠道订单号格式', ['渠道', '订单号前缀', '标准格式', '允许录入变体', '唯一性口径'], ch_rows, [16, 12, 34, 52, 24])
ws3 = wb.create_sheet('复核动作')
review_rows = [
    ['渠道差异', '核实客户实际下单渠道与账号绑定，再按命中订单状态回复', '人工复核'],
    ['身份弱校验/不一致', '要求客户补充手机号后4位或订单号，必要时转工单', '人工复核'],
    ['SKU候选歧义', '先按附件03模板追问属性；仍多候选则人工锁定', '追问+复核'],
    ['仅物流单号', '在物流系统反查关联订单，不得当作订单号', '人工反查'],
    ['窗口外订单号', '转历史订单库或工单组查询', '人工反查'],
    ['异常拦截状态', '转高峰异常核查队列确认后回复', '升级复核'],
]
write_table(ws3, '复核原因与建议动作', ['复核原因', '建议动作', '处理通道'], review_rows, [24, 72, 18])
save_wb(wb, os.path.join(ATT, '附件05_订单检索规则与复核口径.xlsx'))

# ============ 交付物 ============
def customer_status_payload(order):
    if not order:
        return ('', '', '', '')
    s = STATUS_BY_CODE[order['internal_status_code']]
    return (s['internal'], s['customer'], s['wording'], s['replyable'])


wb = openpyxl.Workbook()
ws = wb.active
ws.title = '检索结果明细'
headers = ['咨询ID', '接收时间', '咨询渠道', '会员ID', '归一化订单号', '匹配级别', '候选订单数', '匹配订单号', '订单渠道', '身份校验结果', 'SKU关键词', '属性值', 'SKU消歧结果', '属性追问话术', '履约类型', '合并母单号', '拆单组号', '内部状态码', '内部状态名称', '客户可读状态', '客户口径话术', '物流单号', '预计送达', '复核标记', '复核原因', '建议动作', '匹配说明']
detail_rows = []
for r in match_rows:
    inq = r['inquiry']
    o = r['order']
    internal, cust_status, wording, _replyable = customer_status_payload(o)
    detail_rows.append([
        inq['inquiry_id'], inq['received_at'], inq['channel'], inq['member_id'], r['normalized_order_token'], r['match_level'], r['candidate_count'] or '',
        o['order_id'] if o else '', o['channel'] if o else '', r['identity_result'], inq['pre_sku_keyword'], inq['pre_attr_value'], r['sku_result'], r['sku_followup'],
        o['fulfillment_type'] if o else '', o['merge_parent_id'] if o else '', o['split_group_id'] if o else '',
        o['internal_status_code'] if o else '', internal, cust_status, wording,
        o['tracking_nos'] if o else '', o['promise_eta'] if o else '', r['review_flag'], '；'.join(r['review_reasons']), r['action'], r['match_note'],
    ])
write_table(ws, f'双11订单高峰批量检索核对表｜检索结果明细（{len(detail_rows)}条）', headers, detail_rows, [13, 18, 13, 15, 22, 10, 10, 24, 13, 38, 12, 12, 34, 46, 12, 18, 18, 12, 16, 20, 54, 44, 14, 10, 44, 42, 46])

ws = wb.create_sheet('SKU消歧明细')
sku_detail_rows = []
for r in match_rows:
    inq = r['inquiry']
    if not inq['pre_sku_keyword']:
        continue
    candidates = r['candidates']
    hit_orders = []
    if inq['pre_sku_keyword'] in KEYWORD_RULES:
        sku = sku_disambiguate(candidates, inq['pre_sku_keyword'], inq['pre_attr_value'])
        hit_orders = sku['candidate_sku_hit_orders']
        hit_count = sku['keyword_hit_count']
        hit_skus = '、'.join(sku['hit_skus'])
        exact_skus = '、'.join(sku['exact_skus'])
    else:
        hit_count = 0
        hit_skus = exact_skus = ''
    sku_detail_rows.append([
        inq['inquiry_id'], inq['channel'], inq['member_id'], inq['pre_sku_keyword'], hit_count, hit_skus,
        inq['pre_attr_value'], exact_skus, len(candidates), len(hit_orders),
        r['match_level'], r['order']['order_id'] if r['order'] else '', r['sku_result'] or ('L1命中，无需SKU消歧' if r['match_level'] == 'L1' else ''),
        r['sku_followup'], '；'.join(r['review_reasons']),
    ])
write_table(ws, f'SKU关键词消歧明细（{len(sku_detail_rows)}条含SKU线索咨询）', ['咨询ID', '渠道', '会员ID', '关键词', '词典命中SKU数', '词典命中SKU', '属性值', '属性缩小SKU', '候选订单数', 'SKU命中订单数', '匹配级别', '锁定订单号', '消歧结论', '属性追问话术', '复核原因'], sku_detail_rows, [13, 13, 15, 12, 12, 48, 12, 48, 10, 12, 10, 24, 38, 54, 48])

ws = wb.create_sheet('状态口径透传')
status_counter = Counter(r['order']['internal_status_code'] for r in matched_rows)
status_stat_rows = []
for s in STATUS_MAP:
    n = status_counter.get(s['code'], 0)
    status_stat_rows.append([s['code'], s['internal'], s['customer'], n, pct(n, len(matched_rows)), s['wording'], s['note']])
write_table(ws, f'已匹配{len(matched_rows)}单内部状态码→客户可读口径统计', ['内部状态码', '内部状态名称', '客户可读状态', '已匹配订单数', '占已匹配比例%', '客户口径话术', '透传注意事项'], status_stat_rows, [12, 16, 22, 12, 14, 62, 56])

ws = wb.create_sheet('合并拆单识别')
ms_rows = []
for r in matched_rows:
    o = r['order']
    if o['merge_parent_id'] or o['split_group_id']:
        ms_rows.append([
            r['inquiry']['inquiry_id'], o['order_id'], o['channel'], o['member_id'], o['fulfillment_type'],
            o['merge_parent_id'], o['merge_child_count'] or '', o['split_group_id'], o['split_child_count'] or '',
            o['tracking_nos'], STATUS_BY_CODE[o['internal_status_code']]['customer'],
            '先说明合并关系，再说明子包裹状态' if o['merge_parent_id'] and o['split_group_id'] else ('说明合并母单和统一发货' if o['merge_parent_id'] else '说明子包裹数量和全部物流单号'),
        ])
write_table(ws, '命中订单合并/拆单识别清单', ['咨询ID', '订单号', '渠道', '会员ID', '履约类型', '合并母单号', '合并子单数', '拆单组号', '子包裹数', '物流单号', '客户可读状态', '回复要求'], ms_rows, [13, 24, 13, 15, 12, 18, 10, 18, 10, 62, 22, 58])

ws = wb.create_sheet('人工复核清单')
review_rows = [r for r in match_rows if r['review_flag'] == '是']
review_table_rows = []
for r in review_rows:
    inq = r['inquiry']
    cand_text = '；'.join(o['order_id'] for o in r['candidates'][:6])
    priority = '高' if r['match_level'] in {'L3', 'L4'} or any('异常' in x for x in r['review_reasons']) else '中'
    review_table_rows.append([inq['inquiry_id'], inq['received_at'], inq['channel'], inq['member_id'], r['match_level'], r['candidate_count'] or '', r['order']['order_id'] if r['order'] else '', '；'.join(r['review_reasons']), cand_text, r['action'], priority])
write_table(ws, f'人工复核清单（{len(review_table_rows)}条）', ['咨询ID', '接收时间', '渠道', '会员ID', '匹配级别', '候选订单数', '已命中订单号', '复核原因', '候选订单号摘录', '建议动作', '优先级'], review_table_rows, [13, 18, 13, 15, 10, 10, 24, 58, 72, 58, 10])

ws = wb.create_sheet('匹配统计')
stat_rows = []
for lev in ['L1', 'L2', 'L2-SKU', 'L2-X', 'L3', 'L4']:
    stat_rows.append(['匹配级别', lev, level_counts[lev], pct(level_counts[lev], len(match_rows)), f'占{len(match_rows)}条咨询'])
stat_rows += [
    ['总体', '已匹配', len(matched_rows), pct(len(matched_rows), len(match_rows)), 'L1+L2+L2-SKU+L2-X'],
    ['总体', '未唯一匹配', len(match_rows) - len(matched_rows), pct(len(match_rows) - len(matched_rows), len(match_rows)), 'L3+L4'],
    ['复核', '人工复核', len(review_rows), pct(len(review_rows), len(match_rows)), 'L3/L4+命中单异常复核'],
    ['SKU', '含SKU线索咨询', sum(1 for i in inquiries if i['pre_sku_keyword']), pct(sum(1 for i in inquiries if i['pre_sku_keyword']), len(match_rows)), '系统预抽取SKU关键词非空'],
    ['SKU', 'L2-SKU消歧锁定', level_counts['L2-SKU'], pct(level_counts['L2-SKU'], len(match_rows)), '同标识多候选经SKU唯一锁定'],
    ['SKU', '属性待追问', sum(1 for r in match_rows if r['sku_followup']), pct(sum(1 for r in match_rows if r['sku_followup']), len(match_rows)), '泛称关键词未给属性值'],
    ['履约', '合并支付命中单', sum(1 for r in matched_rows if r['order']['merge_parent_id']), pct(sum(1 for r in matched_rows if r['order']['merge_parent_id']), len(matched_rows)), '含合并+拆单'],
    ['履约', '拆单履行命中单', sum(1 for r in matched_rows if r['order']['split_group_id']), pct(sum(1 for r in matched_rows if r['order']['split_group_id']), len(matched_rows)), '含合并+拆单'],
    ['履约', '合并+拆单命中单', sum(1 for r in matched_rows if r['order']['merge_parent_id'] and r['order']['split_group_id']), pct(sum(1 for r in matched_rows if r['order']['merge_parent_id'] and r['order']['split_group_id']), len(matched_rows)), '复合履约'],
]
write_table(ws, '匹配统计', ['指标分组', '指标', '数量', '占比%', '口径'], stat_rows, [12, 24, 10, 10, 56])

ws = wb.create_sheet('口径说明')
note_rows = [
    ['检索基准', f'咨询{len(inquiries)}条；订单主数据{len(orders)}单；快照时间{BASELINE_TS}；订单窗口2025-10-20 00:00~2025-11-12 09:59'],
    ['归一化', '去空白/连字符/下划线，去开头订单号、order、no、#等录入前缀，字母转大写；不删除订单号内部字母'],
    ['匹配优先级', 'L1>L2>L2-SKU>L2-X>L3>L4；不得跳级或强行选择最新/金额最高订单'],
    ['SKU消歧', '附件03词典决定关键词命中SKU集合；泛称关键词无属性时必须生成属性追问；候选中仅1单命中才可锁定'],
    ['状态透传', '内部状态码照抄附件02，客户可读状态和话术按附件04映射；已取消、退款中订单照常匹配'],
    ['合并拆单', '合并母单号和拆单组号均需透传；部分发货不得说成全部发出；合并母单号不替代客户订单号'],
    ['复核边界', 'L3/L4全部复核；渠道差异、身份弱校验/不一致、OS220异常拦截也复核'],
]
write_table(ws, '口径说明', ['主题', '口径'], note_rows, [18, 110])
save_wb(wb, os.path.join(DEL, '双11订单高峰批量检索核对表.xlsx'))

# ============ stats.json ============
sku_followup_rows = [r for r in match_rows if r['sku_followup']]
merged_matched = [r for r in matched_rows if r['order']['merge_parent_id']]
split_matched = [r for r in matched_rows if r['order']['split_group_id']]
both_matched = [r for r in matched_rows if r['order']['merge_parent_id'] and r['order']['split_group_id']]
merged_or_split_order_ids = {r['order']['order_id'] for r in merged_matched + split_matched}
review_reason_counter = Counter()
for r in review_rows:
    for reason in r['review_reasons']:
        review_reason_counter[reason] += 1
l3_reason_counter = Counter(r['match_note'] for r in match_rows if r['match_level'] == 'L3')
l4_reason_counter = Counter(r['match_note'] for r in match_rows if r['match_level'] == 'L4')
status_customer_counter = Counter(STATUS_BY_CODE[r['order']['internal_status_code']]['customer'] for r in matched_rows)
fulfillment_counter = Counter(r['order']['fulfillment_type'] for r in matched_rows)

stats = {
    'tid': TID,
    'scenario': '棉朵BloomBaby双11订单高峰批量检索：SKU关键词消歧+订单状态口径透传+合并/拆单识别',
    'baseline_ts': BASELINE_TS,
    'data_scope': {
        'inquiries': len(inquiries),
        'orders': len(orders),
        'order_window_start': '2025-10-20 00:00',
        'order_window_end': '2025-11-12 09:59',
        'sku_count': len(SKU_MASTER),
        'keyword_count': len(KEYWORD_RULES),
        'status_code_count': len(STATUS_MAP),
    },
    'match_counts': dict(level_counts),
    'match_percent': {k: pct(v, len(match_rows)) for k, v in level_counts.items()},
    'matched': len(matched_rows),
    'matched_percent': pct(len(matched_rows), len(match_rows)),
    'unmatched_or_ambiguous': len(match_rows) - len(matched_rows),
    'review_count': len(review_rows),
    'review_percent': pct(len(review_rows), len(match_rows)),
    'review_reason_counts': dict(review_reason_counter),
    'sku': {
        'inquiries_with_keyword': sum(1 for i in inquiries if i['pre_sku_keyword']),
        'l2_sku_locked': level_counts['L2-SKU'],
        'exact_attr_cases': len(exact_cases),
        'broad_order_unique_followup_cases': len(broad_cases),
        'precise_unique_keyword_cases': len(precise_cases),
        'followup_required': len(sku_followup_rows),
        'followup_with_locked_order': sum(1 for r in sku_followup_rows if r['order']),
        'followup_unresolved': sum(1 for r in sku_followup_rows if not r['order']),
        'l3_sku_cases': sum(1 for r in match_rows if r['match_level'] == 'L3' and r['inquiry']['pre_sku_keyword']),
        'l3_broad_multi_hit_cases': sum(1 for r in match_rows if r['match_level'] == 'L3' and r['sku_result'] == 'SKU候选歧义'),
    },
    'status_counts_internal': dict(status_counter),
    'status_counts_customer': dict(status_customer_counter),
    'fulfillment_matched': {
        'type_counts': dict(fulfillment_counter),
        'merged_orders': len(merged_matched),
        'split_orders': len(split_matched),
        'merge_and_split_orders': len(both_matched),
        'normal_orders': len(matched_rows) - len(merged_or_split_order_ids),
    },
    'l3_reason_counts': dict(l3_reason_counter),
    'l4_reason_counts': dict(l4_reason_counter),
    'channel_mismatch_reviews': sum(1 for r in review_rows if any('渠道' in x for x in r['review_reasons'])),
    'identity_reviews': sum(1 for r in review_rows if any(x in {'会员ID不一致', '手机号后4位不一致', '买家昵称不一致', '未完成实名核验'} for x in r['review_reasons'])),
    'deliverable_rows': {
        'detail': len(detail_rows),
        'sku_detail': len(sku_detail_rows),
        'review': len(review_table_rows),
        'merge_split': len(ms_rows),
    },
    'attachments': {
        'attachment01_rows': len(inquiries),
        'attachment02_rows': len(orders),
        'attachment03_sku_rows': len(SKU_MASTER),
        'attachment03_keyword_rows': len(KEYWORD_RULES),
        'attachment04_status_rows': len(STATUS_MAP),
        'attachment05_rule_rows': len(rules),
    },
}
with open(os.path.join(HERE, 'stats.json'), 'w', encoding='utf-8') as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
print('write stats.json', os.path.getsize(os.path.join(HERE, 'stats.json')))
print('levels', dict(level_counts), 'matched', len(matched_rows), 'review', len(review_rows))
print('status', dict(status_counter))
print('fulfillment', stats['fulfillment_matched'])
