#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037506008698660 验证店铺页面链路（P2 meta_hit=false）
# 场景：棉朵BloomBaby 移动端×PC端店铺页面链路完整性验证（跳转/表单/支付入口+跨端+异常注入）；关键数字均机械重算。
import json
import os
import re
import sys
from collections import OrderedDict
from datetime import date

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
PLAN_NAME = '店铺页面链路验证全案'
VERIFY_START = date(2026, 5, 25)   # D1 周一
VERIFY_END = date(2026, 6, 4)     # D9 周四（618大促前）


def fill_sheet(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    ws.append([])
    ws.append(headers)
    style_header(ws, ws.max_row, len(headers))
    for row in rows:
        ws.append(list(row))
    autowidth(ws, widths)
    wrap_all(ws, 3)


def kv_sheet(ws, title, rows):
    fill_sheet(ws, title, ['项目', '内容'], rows, [22, 120])


def save(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print('written:', name)
    return path


# ============ 渠道矩阵：移动端3 + PC端3 ============
# cid, 端, 名称, 载体, 终端形态, 流量份额%, 移动端跳转载体, PC端跳转载体, 支付栈
CHANNELS = [
    ('C01', '移动端', '微信小程序-棉朵BloomBaby', '微信小程序', 'iOS/Android微信客户端', 38,
     '小程序页面路径 wx.navigateTo', '-', '微信支付（小程序虚拟支付/JSAPI）'),
    ('C02', '移动端', '活动H5-棉朵官方', 'H5活动页', '移动浏览器Safari/Chrome', 22,
     'H5路由push + location.hash', '-', 'H5支付（微信H5/支付宝移动）'),
    ('C03', '移动端', '棉朵BloomBaby APP', '原生APP', 'iOS/Android原生容器', 18,
     'APP原生路由 + scheme唤起', '-', 'APP支付（微信/支付宝/ApplePay）'),
    ('C04', 'PC端', '官网商城', 'PC官网', '桌面浏览器Chrome/Edge/Safari', 12,
     '-', 'URL路径 + query参数', '微信扫码/H5跳转/支付宝/网银'),
    ('C05', 'PC端', '天猫旗舰店PC', '天猫PC店', '桌面浏览器Chrome', 6,
     '-', '天猫URL + 营销参数（scm/mtag）', '支付宝/花呗/银行卡快捷'),
    ('C06', 'PC端', '京东自营店PC', '京东PC店', '桌面浏览器Chrome', 4,
     '-', '京东URL + 跟踪参数（utm/shshshfpt）', '微信/支付宝/京东支付/银行卡'),
]
CH = {c[0]: c for c in CHANNELS}
M_CHANNELS = [c[0] for c in CHANNELS if c[1] == '移动端']
P_CHANNELS = [c[0] for c in CHANNELS if c[1] == 'PC端']
SIDE_OF = {cid: ('移动端' if cid in M_CHANNELS else 'PC端') for cid in CH}

# ============ 页面地图：12个标准页面 ============
# pid, 名称, 类型, 楼层数, 模块数, 表单, 支付入口, 转化目标, 端适配备注
PAGES = [
    ('P01', '首页', '首页', 8, 14, '搜索框', '无', '品类/活动/搜索引流', '全端；小程序含订阅消息卡片位'),
    ('P02', '品类页', '品类', 3, 9, '筛选/排序', '无', '商品发现→商详', '全端；天猫/京东映射为平台品类模板'),
    ('P03', '商品详情页', '商详', 6, 18, '客服留言/评价入口', '购买按钮（非收银台）', '加购/立即购买', '全端；平台端含平台客服组件'),
    ('P04', '大促活动页', '活动', 5, 11, '领券', '无', '领券→商品转化', '全端；楼层锚点随campaign_id变化'),
    ('P05', '购物车', '交易', 2, 7, '数量修改/失效品处理', '去结算按钮', '结算', '全端；平台端购物车规则略有差异'),
    ('P06', '结算页', '交易', 4, 10, '收货地址/优惠券/订单留言', '提交订单', '支付', '全端；平台端含平台优惠叠加规则'),
    ('P07', '收银台支付页', '支付', 1, 6, '短信验证码/支付密码', '支付发起', '支付成功', '全端；各端支付栈不同需分端验证'),
    ('P08', '支付结果页', '支付', 2, 5, '无', '状态回跳确认', '订单确认/继续购物', '全端；小程序走原生回调'),
    ('P09', '会员中心', '账户', 4, 12, '登录/绑手机/地址管理', '无', '账户运营/复购', '全端；平台端映射为店铺会员/平台会员中心'),
    ('P10', '客服留言页', '服务', 2, 4, '留言表单', '无', '问题解决', '品牌端=留言页；天猫/京东=平台客服入口（映射验证）'),
    ('P11', '搜索结果页', '搜索', 2, 8, '搜索框', '无', '商品发现', '全端'),
    ('P12', '领券中心', '营销', 3, 9, '领券', '无', '领券转化', '全端；平台端=店铺券中心'),
]
PAGE_FLOORS = sum(p[3] for p in PAGES)
PAGE_MODULES = sum(p[4] for p in PAGES)
PAGE_INSTANCES = len(PAGES) * len(CHANNELS)
FLOOR_INSTANCES = PAGE_FLOORS * len(CHANNELS)
MODULE_INSTANCES = PAGE_MODULES * len(CHANNELS)

# ============ 跳转边：28条 ============
# eid, 起点, 终点, 触发元素, 跳转载体, 传参, 断言点
EDGES = [
    ('E01', 'P01', 'P02', '顶部品类导航', '页面路由', 'category_id', '落地P02且category_id透传、面包屑正确'),
    ('E02', 'P01', 'P04', '大促楼层banner', '楼层锚点跳转', 'campaign_id+anchor', '落地P04对应楼层进入视口、campaign_id匹配'),
    ('E03', 'P01', 'P11', '搜索框提交', '表单提交', 'keyword', '落地P11且关键词回显、结果数>0'),
    ('E04', 'P01', 'P12', '领券中心入口楼层', '页面路由', '无', '落地P12且券列表加载'),
    ('E05', 'P02', 'P03', '商品卡片点击', '页面路由', 'sku_id', '落地P03且SKU一致、价格=卡片价'),
    ('E06', 'P02', 'P02', '筛选/排序提交', '同页刷新', 'filter/sort参数', '列表按新条件重排、URL参数同步'),
    ('E07', 'P02', 'P04', '品类活动楼层', '楼层跳转', 'campaign_id', '落地P04'),
    ('E08', 'P03', 'P05', '加入购物车', '接口+路由', 'sku_id/qty', 'P05该SKU数量+1、购物车角标同步'),
    ('E09', 'P03', 'P06', '立即购买', '路由', 'sku_id/qty/buy_now=1', 'P06仅含该SKU待结算'),
    ('E10', 'P03', 'P10', '联系客服', '路由/客服组件', 'sku_id上下文', '客服入口可达且携带SKU上下文（平台端=平台客服入口）'),
    ('E11', 'P04', 'P03', '活动商品楼层', '路由', 'sku_id/coupon_id', '落地P03且SKU一致、券状态=待使用'),
    ('E12', 'P04', 'P02', '活动品类导流', '路由', 'category_id', '落地P02'),
    ('E13', 'P05', 'P06', '去结算', '路由', 'cart_token', 'P06商品/金额=购物车勾选一致'),
    ('E14', 'P05', 'P03', '失效品推荐/再逛逛', '路由', 'sku_id', '落地P03'),
    ('E15', 'P06', 'P07', '提交订单', '接口+路由', 'order_id', 'P07金额=订单应付、支付倒计时启动'),
    ('E16', 'P07', 'P08', '支付完成回跳', '支付回调+路由', 'order_id/pay_no', 'P08状态=支付成功、金额一致'),
    ('E17', 'P07', 'P09', '收银台登录/绑手机', '路由', 'redirect=P07', '登录成功后回到P07且订单保留'),
    ('E18', 'P08', 'P01', '继续购物', '路由', '无', '落地P01'),
    ('E19', 'P08', 'P05', '去购物车', '路由', '无', '落地P05'),
    ('E20', 'P08', 'P09', '查看订单', '路由', 'order_id', '落地P09订单详情、状态=已支付'),
    ('E21', 'P09', 'P02', '会员专区', '路由', '无', '落地P02且会员价标记正确（平台端=店铺会员价）'),
    ('E22', 'P09', 'P10', '联系客服', '路由', '无', '客服入口可达'),
    ('E23', 'P09', 'P11', '站内搜索', '表单', 'keyword', '落地P11'),
    ('E24', 'P10', 'P01', '留言提交完成返回', '路由', '无', '品牌端落地P01；平台端断言客服会话入口保持可唤起'),
    ('E25', 'P12', 'P03', '领券去逛', '路由', 'sku_id/coupon_id', '落地P03且券已绑定账户'),
    ('E26', 'P12', 'P02', '券品类导流', '路由', 'category_id', '落地P02'),
    ('E27', 'P11', 'P03', '搜索结果商品', '路由', 'sku_id', '落地P03'),
    ('E28', 'P06', 'P09', '结算页登录', '路由', 'redirect=P06', '登录后回P06且地址/券选择保留'),
]
EDGE = {e[0]: e for e in EDGES}
PAGE_NAME = {p[0]: p[1] for p in PAGES}


def page_label(s):
    """从 'P07/P09'、'P09（拦截复用P06/P07）' 等写法取首个页面ID的中文名。"""
    m = re.search(r'P\d\d', s)
    return PAGE_NAME[m.group(0)] if m else s

# ============ 表单清单：10个 ============
# fid, 名称, 所在页, 字段数, 校验规则数, 提交目标, 端差异说明
FORMS = [
    ('F01', '登录/注册表单', 'P09（拦截复用P06/P07）', 5, 6, '登录接口', '全端；小程序支持微信一键登录，PC端验证码登录'),
    ('F02', '绑定手机号表单', 'P07/P09', 2, 3, '绑定接口', '全端；移动端短信验证，PC端扫码+短信双通道'),
    ('F03', '收货地址表单', 'P06', 8, 9, '地址保存接口', '全端；省市区级联在各端表现一致'),
    ('F04', '优惠券选择表单', 'P06', 3, 4, '优惠重算接口', '全端；平台端叠加平台券规则'),
    ('F05', '领券表单', 'P12/P04', 1, 3, '领券接口', '全端；移动端一键领取，PC端点击领取'),
    ('F06', '客服留言表单', 'P10/P03', 5, 6, '工单提交接口', '品牌端=留言页表单；平台端=平台客服/评价表单（映射验证）'),
    ('F07', '支付验证表单', 'P07', 2, 4, '支付验证接口', '全端；移动端密码/指纹，PC端短信验证码为主'),
    ('F08', '搜索关键词表单', 'P01/P02/P09/P11', 1, 3, '搜索接口', '全端；PC端支持回车与按钮双提交'),
    ('F09', '购物车数量修改表单', 'P05', 2, 3, '购物车更新接口', '全端；数量边界与库存校验一致'),
    ('F10', '品类筛选排序表单', 'P02', 4, 5, '列表重查接口', '全端；移动端底部弹层，PC端侧边栏'),
]
FORM = {f[0]: f for f in FORMS}
FORM_FIELDS = sum(f[3] for f in FORMS)
FORM_VALS = sum(f[4] for f in FORMS)

# ============ 支付入口：5种 ============
# pid, 方式, 移动端唤起, PC端唤起, 断言要点
PAYS = [
    ('PAY01', '微信支付', '小程序/APP/H5拉起微信支付', '扫码+H5跳转微信支付', '金额=订单应付；回调幂等；结果页状态=支付成功；生成支付凭证'),
    ('PAY02', '支付宝', 'APP/H5拉起支付宝', '扫码+跳转支付宝', '金额一致；回调幂等；结果页状态正确；生成支付凭证'),
    ('PAY03', '余额/储值支付', '余额扣款直付', '余额扣款直付', '余额充足校验；余额不足拦截引导；扣款金额=订单应付'),
    ('PAY04', '银行卡快捷支付', '绑卡快捷支付', '网银/快捷支付', '绑卡校验；短信验证；支付结果同步'),
    ('PAY05', '花呗/分期免息', '花呗/分期唤起', '花呗/分期唤起', '信用评估通过；分期方案展示；支付结果同步'),
]
PAY = {p[0]: p for p in PAYS}

# ============ 跨端用例：12条 ============
# xid, 类型, PC端, 移动端, 场景, 断言点
CROSS = [
    ('XC01', '扫码支付', 'C04', 'C01', '官网收银台二维码→小程序扫码支付→官网结果页轮询回跳', '二维码有效期内生成；移动端确认后PC端P08状态=支付成功'),
    ('XC02', '扫码支付', 'C04', 'C02', '官网收银台二维码→H5扫码支付→官网结果页轮询回跳', '同上，H5支付栈差异单独断言'),
    ('XC03', '扫码支付', 'C04', 'C03', '官网收银台二维码→APP扫码支付→官网结果页轮询回跳', '同上，APP唤起差异单独断言'),
    ('XC04', '扫码支付', 'C05', 'C01', '天猫收银台二维码→小程序扫码支付→天猫结果页回跳', '平台支付栈下跨端回跳一致'),
    ('XC05', '扫码支付', 'C05', 'C02', '天猫收银台二维码→H5扫码支付→天猫结果页回跳', '同上'),
    ('XC06', '扫码支付', 'C05', 'C03', '天猫收银台二维码→APP扫码支付→天猫结果页回跳', '同上'),
    ('XC07', '扫码支付', 'C06', 'C01', '京东收银台二维码→小程序扫码支付→京东结果页回跳', '平台支付栈下跨端回跳一致'),
    ('XC08', '扫码支付', 'C06', 'C02', '京东收银台二维码→H5扫码支付→京东结果页回跳', '同上'),
    ('XC09', '扫码支付', 'C06', 'C03', '京东收银台二维码→APP扫码支付→京东结果页回跳', '同上'),
    ('XC10', '分享落地', 'C04', 'C01', '小程序分享卡片→PC官网打开对应落地页', 'PC端正确渲染落地页、UTM/渠道参数透传、可直接购买或引导下载'),
    ('XC11', '分享落地', 'C04', 'C02', 'H5活动链接→PC官网打开对应落地页', 'PC端响应式渲染、参数透传'),
    ('XC12', '分享落地', 'C04', 'C03', 'APP分享链接→PC官网打开对应落地页', 'PC端响应式渲染、参数透传'),
]
XC = {x[0]: x for x in CROSS}
QR_CASES = [x for x in CROSS if x[1] == '扫码支付']
SHARE_CASES = [x for x in CROSS if x[1] == '分享落地']

# ============ 异常注入规则：20条 ============
# xid, 注入类别, 注入方式/工具, 注入点, 预期降级行为, 断言点, mask(ALL/M/PC), 关联链路
EXCEPTIONS = [
    ('EX01', '断网', '代理工具物理断网', 'P01/P03加载', '骨架屏+失败重试，不白屏不崩溃', '页面有明确失败态与重试入口', 'ALL', 'E01/E05/E18'),
    ('EX02', '弱网', '弱网代理限速3G', '首页/商详接口', 'loading+降级缓存，超时提示', '接口>3s有超时提示且不阻塞渲染', 'ALL', 'E01/E05'),
    ('EX03', '会话过期', '清除/篡改token', 'P05→P06跳转时', '静默续期或重登后回跳P06', '订单/购物车数据不丢、回跳地址正确', 'ALL', 'E13/E28'),
    ('EX04', '会话过期', '支付前使token过期', 'P07收银台', '订单保留+重新验证', '不重复下单、金额不变', 'ALL', 'E15/E16'),
    ('EX05', '支付回调超时', '沙箱延迟回调>30s', 'P07支付回调', '前端轮询+对账入口', '最终状态一致、无重复入账', 'ALL', 'E16/PAY01~05'),
    ('EX06', '支付回调重复', '同一pay_no重复回调', 'P07回调接口', '幂等处理', '状态不翻转、不重复入账', 'ALL', 'E16/PAY01~05'),
    ('EX07', '支付中途取消', '唤起支付后取消', 'P07唤起层', '返回P07待支付可重试', '订单不关闭、可重新发起', 'ALL', 'E15/E16'),
    ('EX08', '支付验证失败', '验证码/密码连续错误', 'F07支付验证表单', '行内提示+锁定策略', '错误次数限制生效、不提交', 'ALL', 'PAY01~05'),
    ('EX09', '余额不足', '构造余额<订单金额', 'PAY03余额支付', '提示+引导组合/换方式', '余额支付被拦截、可切换其他方式', 'ALL', 'PAY03'),
    ('EX10', '表单非法输入', '非法手机号/邮箱/长度', 'F01/F03表单', '行内校验不提交', '错误字段高亮、服务端不落脏数据', 'ALL', 'E17/E28'),
    ('EX11', '表单注入', '输入<script>/SQL片段', 'F06留言表单', '转义存储+前端拦截', '不执行脚本、入库为纯文本', 'ALL', 'E10/E22/E24'),
    ('EX12', '表单重复提交', '双击/并发提交', 'F05领券/F09数量', '防重提示', '仅生效一次、提示“已领取/处理中”', 'ALL', 'E04/E25'),
    ('EX13', '金额篡改', '改价/改sku参数提交', 'P06提交订单', '服务端校验拒绝', '金额=服务端价、异常订单不生成', 'ALL', 'E15'),
    ('EX14', '库存/价格变更', '下单后支付前库存归零/价格变', 'P07收银台', '提示+引导换购/差价确认', '不超卖、不静默改价', 'ALL', 'E15/E16'),
    ('EX15', '优惠券失效', '已用/过期券提交', 'F04优惠券选择', '置灰+提示', '不重复抵扣、金额重算正确', 'ALL', 'E13'),
    ('EX16', '深链失效', '过期campaign_id/错误sku_id', '各入口深链', '404引导页+返回首页/搜索', '不白屏、给出有效出口', 'ALL', 'E02/E05/E25'),
    ('EX17', '跨端中断', '二维码超时未扫', 'PC收银台二维码', '二维码自动刷新+提示', '过期二维码失效、不产生孤儿订单', 'PC', 'XC01~XC09'),
    ('EX18', '浏览器行为', '后退/刷新/F5', 'P06/P07结算流程', '防丢单提示+表单暂存', '不重复提交、不丢已填信息', 'PC', 'E15/E28'),
    ('EX19', '后台切换', '唤起支付后切后台再回前台', 'APP/小程序支付唤起', '状态同步', '支付状态正确同步、不重复扣款', 'M', 'E16/PAY01~03'),
    ('EX20', '会话过期', '小程序后台挂起超时', 'C01小程序会话', '静默续期或引导重登', '购物车/登录态不丢', 'M', 'E08/E13'),
]
EX = {x[0]: x for x in EXCEPTIONS}
MASK_CHANNELS = {'ALL': list(CH), 'M': M_CHANNELS, 'PC': P_CHANNELS}

# ============ 用例展开 ============
def side(cid):
    return '移动端' if cid in M_CHANNELS else 'PC端'


def transport_of(cid):
    return CH[cid][6] if cid in M_CHANNELS else CH[cid][7]


# 冒烟子集定义（黄金交易链路+核心表单+主支付方式+首批异常注入）
SMOKE_EDGES = {'E01', 'E03', 'E05', 'E08', 'E09', 'E13', 'E15', 'E16', 'E25', 'E27'}
SMOKE_FORMS = {'F01', 'F03', 'F05', 'F07'}
SMOKE_PAYS = {'PAY01', 'PAY02', 'PAY03'}
SMOKE_XC = {'XC01'}
SMOKE_EX_RULES = {'EX03', 'EX05', 'EX13'}
GATE_EX_RULES = {'EX05', 'EX06', 'EX08', 'EX13', 'EX14', 'EX15'}  # 安全/支付类异常注入（G5门禁）

JUMP_CASES = []
for eid, frm, to, trig, trans, params, assertion in EDGES:
    for cid in [c[0] for c in CHANNELS]:
        JUMP_CASES.append(OrderedDict([
            ('case_id', ''), ('cat', '跳转'), ('eid', eid), ('frm', frm), ('to', to),
            ('channel', cid), ('side', side(cid)), ('channel_name', CH[cid][2]),
            ('trigger', trig), ('transport', transport_of(cid)), ('params', params),
            ('assertion', assertion),
            ('batch', '冒烟' if eid in SMOKE_EDGES else '全量'),
        ]))
for i, c in enumerate(JUMP_CASES, 1):
    c['case_id'] = f'J-{i:03d}'

FORM_CASES = []
for fid, fname, onpage, nfields, nvals, target, sidediff in FORMS:
    for cid in [c[0] for c in CHANNELS]:
        FORM_CASES.append(OrderedDict([
            ('case_id', ''), ('cat', '表单'), ('fid', fid), ('form', fname), ('onpage', onpage),
            ('channel', cid), ('side', side(cid)), ('channel_name', CH[cid][2]),
            ('fields', nfields), ('validations', nvals), ('target', target),
            ('assertion', f'{nfields}字段/{nvals}条校验规则逐项验证；非法输入行内提示不提交；提交后反馈与落库一致；{sidediff}'),
            ('batch', '冒烟' if fid in SMOKE_FORMS else '全量'),
        ]))
for i, c in enumerate(FORM_CASES, 1):
    c['case_id'] = f'F-{i:03d}'

PAY_CASES = []
for pid, method, m_invoke, p_invoke, assertion in PAYS:
    for cid in [c[0] for c in CHANNELS]:
        invoke = m_invoke if cid in M_CHANNELS else p_invoke
        PAY_CASES.append(OrderedDict([
            ('case_id', ''), ('cat', '支付'), ('pid', pid), ('method', method),
            ('channel', cid), ('side', side(cid)), ('channel_name', CH[cid][2]),
            ('invoke', invoke), ('assertion', assertion),
            ('batch', '冒烟' if pid in SMOKE_PAYS else '全量'),
        ]))
for i, c in enumerate(PAY_CASES, 1):
    c['case_id'] = f'PAY-{i:03d}'

XC_CASES = []
for xid, ctype, pc, mc, scene, assertion in CROSS:
    XC_CASES.append(OrderedDict([
        ('case_id', xid), ('cat', '跨端'), ('ctype', ctype), ('pc_channel', pc),
        ('pc_name', CH[pc][2]), ('m_channel', mc), ('m_name', CH[mc][2]),
        ('scene', scene), ('assertion', assertion),
        ('batch', '冒烟' if xid in SMOKE_XC else '全量'),
    ]))

EX_CASES = []
for xid, cat, how, point, degrade, assertion, mask, links in EXCEPTIONS:
    for cid in MASK_CHANNELS[mask]:
        EX_CASES.append(OrderedDict([
            ('case_id', ''), ('cat', '异常注入'), ('xid', xid), ('inj_cat', cat),
            ('channel', cid), ('side', side(cid)), ('channel_name', CH[cid][2]),
            ('how', how), ('point', point), ('degrade', degrade), ('assertion', assertion),
            ('links', links), ('batch', '冒烟' if xid in SMOKE_EX_RULES else '全量'),
        ]))
for i, c in enumerate(EX_CASES, 1):
    c['case_id'] = f'EX-{i:03d}'

ALL_CASES = JUMP_CASES + FORM_CASES + PAY_CASES + XC_CASES + EX_CASES
TOTAL_CASES = len(ALL_CASES)
SMOKE_CASES = [c for c in ALL_CASES if c['batch'] == '冒烟']
SMOKE_COUNT = len(SMOKE_CASES)

# 分类计数
CAT_COUNT = {
    '跳转': len(JUMP_CASES), '表单': len(FORM_CASES), '支付': len(PAY_CASES),
    '跨端': len(XC_CASES), '异常注入': len(EX_CASES),
}
# 跨端用例不计单边side；功能用例两端各129，异常注入两端各54
SIDE_CASES = {'移动端': sum(1 for c in ALL_CASES if c.get('side') == '移动端'),
              'PC端': sum(1 for c in ALL_CASES if c.get('side') == 'PC端')}
GATE_EX_CASES = [c for c in EX_CASES if c['xid'] in GATE_EX_RULES]

# ============ 执行计划 ============
SCHEDULE = [
    ('D1', '2026-05-25', '用例设计评审+测试环境准备', '用例库定稿、环境联调启动', '测试负责人+用例评审', '设计产出评审通过'),
    ('D2', '2026-05-26', '测试数据准备+冒烟预演', '测试账号/商品/券/订单/支付沙箱数据就绪', '移动端+PC端测试', '冒烟预演通过'),
    ('D3', '2026-05-27', '缺陷分级校准+门禁口径确认', 'P0~P3判定示例与G1~G6门禁口径评审', '测试负责人+缺陷分析', '门禁口径签字'),
    ('D4', '2026-05-28', '冒烟批次执行', f'冒烟用例{SMOKE_COUNT}条执行+缺陷修复启动', '全员', '冒烟通过率≥95%进入全量'),
    ('D5', '2026-05-29', '全量批次-功能用例上半', '跳转/表单/支付用例执行（{}/{}）'.format(len(JUMP_CASES)+len(FORM_CASES)+len(PAY_CASES), TOTAL_CASES), '移动端+PC端测试', '当日用例清零'),
    ('D6', '2026-06-01', '全量批次-功能下半+跨端+异常', '跨端12条+异常注入{}条执行'.format(len(EX_CASES)), '异常注入+全员', '全量执行完成率100%'),
    ('D7', '2026-06-02', '缺陷修复+首轮回归', 'P0/P1修复复测、关联链路回归', '开发+测试', 'P0清零、P1≤3'),
    ('D8', '2026-06-03', '二轮回归+门禁核对', 'G1~G6逐项核对、缺陷台账闭环', '测试负责人', '门禁全部满足'),
    ('D9', '2026-06-04', '验证报告+放行评审', '《验证全案》结论提交、放行决策', '测试负责人+质量委员会', '放行/不放行结论'),
]
# 校验排期日期为工作日
for _, dstr, *_ in SCHEDULE:
    d = date.fromisoformat(dstr)
    assert d.weekday() < 5, f'{dstr} 非工作日'
assert (VERIFY_END - VERIFY_START).days >= 9

STAFF = [
    ('测试负责人', 1, 9, '全程负责：计划/门禁/报告/放行评审'),
    ('移动端测试工程师', 2, 7, 'C01/C02/C03功能+跨端移动侧+移动异常注入'),
    ('PC端测试工程师', 1, 6, 'C04/C05/C06功能+跨端PC侧+PC异常注入'),
    ('异常注入工程师', 1, 5, 'ENV-02弱网/会话/回调/篡改注入与工具维护'),
    ('缺陷分析/用例评审', 1, 4, '缺陷分级、用例评审、门禁核对（兼）'),
]
PERSON_DAYS = sum(n * d for _, n, d, _ in STAFF)
HEADCOUNT = sum(n for _, n, d, _ in STAFF)

# ============ 测试环境 ============
ENVS = [
    ('ENV-01', '预发全端环境', '功能用例主战场', '6渠道预发环境（小程序体验版/H5预发/APP预发包/PC预发站）', '跳转/表单/支付功能用例258条+跨端12条', '稳定运行、数据隔离'),
    ('ENV-02', '异常注入环境', '异常注入主战场', '弱网代理（3G/断网/丢包）+支付沙箱+会话操控+深链工具', '异常注入执行{}条'.format(len(EX_CASES)), '注入工具就绪、沙箱支付可控'),
    ('ENV-03', '生产只读冒烟环境', '上线后只读抽查', '生产环境只读链路（不真实支付）', '上线后冒烟子集', '只读权限、监控告警'),
    ('ENV-04', '真机兼容抽样环境', '真机兼容抽查', 'iOS/Android真机各2台+PC三浏览器', '兼容性抽样用例', '真机到位、系统版本覆盖'),
]

# ============ 判定规则与放行门禁 ============
SEVERITY = [
    ('P0', '阻断', '核心交易链路断裂：无法下单/支付/支付结果确认；资金错账风险；全端不可用', '立即冻结发布', '24小时内修复+复测，未清零不放行'),
    ('P1', '严重', '主要功能异常但有绕行：表单提交失败、跳转错误可手动到达、支付体验严重受损、跨端回跳失败', '限期修复', '48小时内修复复测或48小时内给出绕行方案'),
    ('P2', '一般', '次要功能/展示问题，不影响交易主流程：文案错误、样式错位、非核心跳转异常', '排期修复', '3个工作日内修复或排期下版本'),
    ('P3', '建议', '体验优化建议：交互可更顺畅、信息可更清晰', '记录跟踪', '下版本评估，不阻塞放行'),
]
GATES = [
    ('G1', '用例执行完成率', '计划用例执行率=100%', f'{TOTAL_CASES}/{TOTAL_CASES}条全部执行并留证'),
    ('G2', '总通过率', '通过率≥98%', f'失败用例≤{int(TOTAL_CASES * 0.02)}条（{TOTAL_CASES-int(TOTAL_CASES*0.02)}/{TOTAL_CASES}）'),
    ('G3', 'P0阻断缺陷', 'P0=0', '任何P0缺陷存在即不放行'),
    ('G4', 'P1严重缺陷', 'P1≤3', '每条P1须修复复测或有书面绕行方案'),
    ('G5', '安全/支付类异常注入', '关联用例通过率=100%', f'{len(GATE_EX_RULES)}条规则（EX05/EX06/EX08/EX13/EX14/EX15）展开{len(GATE_EX_CASES)}条用例全部通过'),
    ('G6', '文档闭环', '缺陷台账+复测记录+验证报告齐全', '缺陷全生命周期留痕'),
]
REGRESSION = [
    ('P0/P1修复后', '缺陷关联用例+同链路全部用例回归', '回归通过方可关闭缺陷'),
    ('P2修复后', '缺陷关联用例回归', '回归通过方可关闭缺陷'),
    ('放行前', 'G1~G6门禁复核+失败用例复核', '门禁全部满足才出放行结论'),
]
# 缺陷预算：按历史同类验证经验，有效缺陷率2.0%~3.0%
EXP_LO = round(TOTAL_CASES * 0.02)
EXP_HI = round(TOTAL_CASES * 0.03)

# ============ 机械勾稽断言 ============
assert len(PAGES) == 12 and PAGE_FLOORS == 42 and PAGE_MODULES == 113
assert PAGE_INSTANCES == 72 and FLOOR_INSTANCES == 252 and MODULE_INSTANCES == 678
assert len(EDGES) == 28 and len(JUMP_CASES) == 168
assert len(FORMS) == 10 and FORM_FIELDS == 33 and FORM_VALS == 46 and len(FORM_CASES) == 60
assert len(PAYS) == 5 and len(PAY_CASES) == 30
assert len(CROSS) == 12 and len(QR_CASES) == 9 and len(SHARE_CASES) == 3
assert len(EXCEPTIONS) == 20 and len(EX_CASES) == 108
assert CAT_COUNT == {'跳转': 168, '表单': 60, '支付': 30, '跨端': 12, '异常注入': 108}
assert TOTAL_CASES == 378 and SMOKE_COUNT == 121
assert SIDE_CASES == {'移动端': 183, 'PC端': 183}
# 端侧用例核算：功能用例(跳转+表单+支付)=258条两端各129；异常注入ALL 96条两端各48+M6+PC6
FUNC_CASES = len(JUMP_CASES) + len(FORM_CASES) + len(PAY_CASES)
assert FUNC_CASES == 258
assert sum(1 for c in EX_CASES if c['side'] == '移动端') == 54
assert sum(1 for c in EX_CASES if c['side'] == 'PC端') == 54
assert PERSON_DAYS == 38 and HEADCOUNT == 6
assert EXP_LO == 8 and EXP_HI == 11
assert int(TOTAL_CASES * 0.02) == 7
assert sum(c[5] for c in CHANNELS) == 100
assert len(GATE_EX_CASES) == 36

# ============ 附件01 页面地图与链路清单 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '页面清单'
rows = [(p[0], p[1], p[2], p[3], p[4], p[5], p[6], p[7], p[8]) for p in PAGES]
rows.append(('合计', '12个标准页面', '-', PAGE_FLOORS, PAGE_MODULES, '-', '-', '-',
             f'×6渠道={PAGE_INSTANCES}页面实例/{FLOOR_INSTANCES}楼层实例/{MODULE_INSTANCES}模块实例'))
fill_sheet(ws, f'{BRAND} · 附件01 页面地图-页面清单（12页面×6渠道）',
           ['页面ID', '页面名称', '类型', '楼层数', '模块数', '页面表单', '支付入口', '转化目标', '端适配备注'],
           rows, [10, 16, 10, 9, 9, 20, 18, 18, 52])
ws = wb.create_sheet('跳转边清单')
rows = [(e[0], PAGE_NAME[e[1]], PAGE_NAME[e[2]], e[3], e[4], e[5], e[6]) for e in EDGES]
fill_sheet(ws, '页面间跳转边清单（28条×6渠道=168条跳转用例）',
           ['边ID', '起点页', '终点页', '触发元素', '跳转载体', '传参', '断言点'], rows,
           [8, 12, 12, 18, 16, 18, 60])
ws = wb.create_sheet('表单清单')
rows = [(f[0], f[1], page_label(f[2]), f[3], f[4], f[5], f[6]) for f in FORMS]
rows.append(('合计', '10个表单', '-', FORM_FIELDS, FORM_VALS, '-',
             f'×6渠道={len(FORM_CASES)}条表单用例'))
fill_sheet(ws, '页面表单清单（10个×6渠道=60条表单用例）',
           ['表单ID', '表单名称', '所在页', '字段数', '校验规则数', '提交目标', '端差异说明'], rows,
           [9, 20, 18, 9, 11, 16, 62])
ws = wb.create_sheet('支付入口清单')
rows = [(p[0], p[1], p[2], p[3], p[4]) for p in PAYS]
rows.append(('合计', '5种支付方式', '-', '-',
             f'×6渠道={len(PAY_CASES)}条支付用例；子流程=发起→唤起→确认→回调→结果页'))
fill_sheet(ws, '支付入口清单（5种×6渠道=30条支付用例）',
           ['支付ID', '支付方式', '移动端唤起', 'PC端唤起', '断言要点'], rows,
           [9, 18, 34, 26, 70])
save(wb, ATT, '附件01_页面地图与链路清单.xlsx')

# ============ 附件02 端渠道矩阵与功能用例库 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '渠道矩阵'
rows = [(c[0], c[1], c[2], c[3], c[4], f'{c[5]}%', c[6], c[7], c[8]) for c in CHANNELS]
rows.append(('小计', '移动端', 'C01+C02+C03', '-', '-', '78%', '-', '-', '-'))
rows.append(('小计', 'PC端', 'C04+C05+C06', '-', '-', '22%', '-', '-', '-'))
rows.append(('合计', '-', '6个店铺端', '-', '-', '100%', '-', '-', '-'))
fill_sheet(ws, '店铺端渠道矩阵（移动端3+PC端3）',
           ['渠道ID', '端', '名称', '载体', '终端形态', '流量份额', '移动端跳转载体', 'PC端跳转载体', '支付栈'],
           rows, [9, 9, 24, 10, 22, 10, 34, 26, 40])
ws = wb.create_sheet('跳转用例明细')
rows = [(c['case_id'], c['eid'], PAGE_NAME[c['frm']], PAGE_NAME[c['to']], c['channel'], c['channel_name'],
         c['side'], c['trigger'], c['transport'], c['params'], c['assertion'], c['batch']) for c in JUMP_CASES]
fill_sheet(ws, '跳转链路用例明细（168条=28边×6渠道）',
           ['用例ID', '边ID', '起点页', '终点页', '渠道ID', '渠道名称', '端', '触发元素', '跳转载体', '传参', '断言点', '批次'],
           rows, [10, 8, 10, 10, 9, 22, 8, 18, 26, 16, 56, 8])
ws = wb.create_sheet('表单用例明细')
rows = [(c['case_id'], c['fid'], c['form'], page_label(c['onpage']),
         c['channel'], c['channel_name'], c['side'], c['fields'], c['validations'], c['target'], c['assertion'], c['batch']) for c in FORM_CASES]
fill_sheet(ws, '表单链路用例明细（60条=10表单×6渠道）',
           ['用例ID', '表单ID', '表单名称', '所在页', '渠道ID', '渠道名称', '端', '字段数', '校验数', '提交目标', '断言点', '批次'],
           rows, [10, 9, 20, 18, 9, 22, 8, 9, 9, 16, 70, 8])
ws = wb.create_sheet('支付用例明细')
rows = [(c['case_id'], c['pid'], c['method'], c['channel'], c['channel_name'], c['side'], c['invoke'], c['assertion'], c['batch']) for c in PAY_CASES]
fill_sheet(ws, '支付链路用例明细（30条=5方式×6渠道）',
           ['用例ID', '支付ID', '支付方式', '渠道ID', '渠道名称', '端', '唤起方式', '断言点', '批次'],
           rows, [10, 9, 18, 9, 22, 8, 34, 70, 8])
ws = wb.create_sheet('用例统计汇总')
kv_sheet(ws, '功能用例统计（跳转+表单+支付=258条）', [
    ('跳转用例', f'{len(JUMP_CASES)}条=28跳转边×6渠道'),
    ('表单用例', f'{len(FORM_CASES)}条=10表单×6渠道'),
    ('支付用例', f'{len(PAY_CASES)}条=5支付方式×6渠道'),
    ('功能用例合计', f'{FUNC_CASES}条；移动端{FUNC_CASES//2}条/PC端{FUNC_CASES//2}条'),
    ('冒烟用例（功能部分）', f'跳转{sum(1 for c in JUMP_CASES if c["batch"]=="冒烟")}+表单{sum(1 for c in FORM_CASES if c["batch"]=="冒烟")}+支付{sum(1 for c in PAY_CASES if c["batch"]=="冒烟")}={sum(1 for c in JUMP_CASES+FORM_CASES+PAY_CASES if c["batch"]=="冒烟")}条'),
])
save(wb, ATT, '附件02_端渠道矩阵与功能用例库.xlsx')

# ============ 附件03 跨端与异常注入用例库 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '跨端用例明细'
rows = [(x['case_id'], x['ctype'], CH[x['pc_channel']][2], CH[x['m_channel']][2], x['scene'], x['assertion'], x['batch']) for x in XC_CASES]
fill_sheet(ws, '跨端链路用例明细（12条=扫码支付9+分享落地3）',
           ['用例ID', '类型', 'PC端渠道', '移动端渠道', '场景', '断言点', '批次'], rows,
           [9, 10, 18, 18, 60, 60, 8])
ws = wb.create_sheet('异常注入规则')
rows = [(x[0], x[1], x[2], x[3], x[4], x[5], x[6], x[7]) for x in EXCEPTIONS]
fill_sheet(ws, '异常注入规则库（20条规则）',
           ['规则ID', '注入类别', '注入方式/工具', '注入点', '预期降级行为', '断言点', '端适用', '关联链路'], rows,
           [9, 12, 26, 24, 40, 46, 8, 20])
ws = wb.create_sheet('异常注入执行展开')
rows = [(c['case_id'], c['xid'], c['inj_cat'], c['channel'], c['channel_name'], c['side'], c['how'], c['point'], c['degrade'], c['assertion'], c['batch']) for c in EX_CASES]
fill_sheet(ws, '异常注入执行用例明细（108条=ALL16×6+M2×3+PC2×3）',
           ['用例ID', '规则ID', '注入类别', '渠道ID', '渠道名称', '端', '注入方式', '注入点', '预期降级', '断言点', '批次'],
           rows, [10, 9, 12, 9, 22, 8, 26, 22, 40, 50, 8])
ws = wb.create_sheet('注入环境与工具')
kv_sheet(ws, '异常注入环境与工具配置', [
    ('弱网代理', 'Charles/代理限速：3G档（下行400kbps/延迟200ms）、断网档、丢包5%档'),
    ('支付沙箱', '微信/支付宝/京东支付沙箱账号，回调可控延迟与重复触发'),
    ('会话操控', 'token清除/篡改/过期模拟，小程序后台挂起超时模拟'),
    ('参数篡改', '抓包改价/改sku/改coupon_id/订单号越权访问'),
    ('深链工具', '过期campaign_id、错误sku_id、失效短链生成'),
    ('浏览器工具', 'PC端Chrome DevTools离线/后退/刷新/断点'),
    ('真机支持', 'iOS/Android真机各2台覆盖支付唤起与后台切换'),
    ('数据隔离', '注入环境与预发数据隔离，注入用例不污染正式测试数据'),
])
save(wb, ATT, '附件03_跨端与异常注入用例库.xlsx')

# ============ 附件04 测试环境与执行计划 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '测试环境'
rows = [(e[0], e[1], e[2], e[3], e[4], e[5]) for e in ENVS]
fill_sheet(ws, '测试环境矩阵（4套环境）',
           ['环境ID', '环境名', '用途', '环境构成', '覆盖用例', '就绪条件'], rows,
           [9, 20, 16, 70, 40, 40])
ws = wb.create_sheet('执行批次')
rows = [(s[0], s[1], s[2], s[3], s[4], s[5]) for s in SCHEDULE]
fill_sheet(ws, '执行批次与排期（D1~D9，2026-05-25~06-04）',
           ['批次', '日期', '阶段', '内容', '责任', '阶段门槛'], rows,
           [8, 12, 30, 60, 22, 34])
ws = wb.create_sheet('人力配置')
rows = [(s[0], s[1], s[2], f'{s[1]*s[2]}人日', s[3]) for s in STAFF]
rows.append(('合计', HEADCOUNT, 9, f'{PERSON_DAYS}人日', '-'))
fill_sheet(ws, '人力配置（6人/38人日）',
           ['角色', '人数', '投入天数', '人日', '职责'], rows,
           [22, 8, 10, 10, 70])
ws = wb.create_sheet('测试数据准备')
kv_sheet(ws, '测试数据准备清单', [
    ('测试账号', '6渠道各准备登录态账号≥10个（含会员/非会员/未绑手机/余额充足与不足）'),
    ('测试商品', '覆盖P03商详测试SKU≥20个（含多规格、缺货、预售、平台券适用）'),
    ('测试券', '领券中心/活动页测试券≥8张（含已用/过期/限品类/叠加规则）'),
    ('测试订单', 'P08支付结果页前置需已支付测试订单≥30笔（各支付方式覆盖）'),
    ('支付沙箱', '微信/支付宝/京东/银行卡/花呗沙箱通道全开通'),
    ('购物车种子', '各渠道预置购物车数据（含失效品、限购品、多SKU）'),
    ('弱网档位', '3G/断网/丢包5%三档代理配置就绪'),
    ('验收口径', '用例执行率、通过率、缺陷分级与G1~G6门禁口径经D3评审签字'),
])
save(wb, ATT, '附件04_测试环境与执行计划.xlsx')

# ============ 附件05 判定规则与放行门禁 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '缺陷分级'
fill_sheet(ws, '缺陷严重度分级（P0~P3）',
           ['级别', '名称', '判定标准', '处置要求', '修复SLA'],
           [(s[0], s[1], s[2], s[3], s[4]) for s in SEVERITY],
           [8, 10, 70, 20, 44])
ws = wb.create_sheet('放行门禁')
fill_sheet(ws, '放行门禁G1~G6',
           ['门禁', '项目', '阈值', '核对口径'],
           [(g[0], g[1], g[2], g[3]) for g in GATES],
           [8, 26, 34, 70])
ws = wb.create_sheet('回归规则')
fill_sheet(ws, '缺陷回归规则',
           ['场景', '回归范围', '关闭条件'],
           [(r[0], r[1], r[2]) for r in REGRESSION],
           [18, 60, 50])
ws = wb.create_sheet('缺陷预算与预期')
kv_sheet(ws, '缺陷预算与验证预期', [
    ('用例总数', f'{TOTAL_CASES}条（跳转{CAT_COUNT["跳转"]}+表单{CAT_COUNT["表单"]}+支付{CAT_COUNT["支付"]}+跨端{CAT_COUNT["跨端"]}+异常注入{CAT_COUNT["异常注入"]}）'),
    ('预计有效缺陷', f'{EXP_LO}~{EXP_HI}条（按历史同类验证有效缺陷率2.0%~3.0%×{TOTAL_CASES}条）'),
    ('P0预期', '≤1条（假设值，非门禁；门禁要求P0=0）'),
    ('P1预期', '≤3条（与G4门禁一致）'),
    ('通过率门禁', f'G2：通过率≥98%，即失败用例≤{int(TOTAL_CASES*0.02)}条'),
    ('执行完成率门禁', f'G1：{TOTAL_CASES}/{TOTAL_CASES}条全部执行'),
    ('安全/支付注入门禁', f'G5：EX05/EX06/EX08/EX13/EX14/EX15共{len(GATE_EX_RULES)}条规则展开{len(GATE_EX_CASES)}条用例通过率=100%'),
    ('放行结论', 'G1~G6全部满足→放行；任一不满足→不放行并列整改项'),
])
save(wb, ATT, '附件05_判定规则与放行门禁.xlsx')

# ============ 交付物：验证全案 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '验证总览'
kv_sheet(ws, f'{BRAND} · {PLAN_NAME}（验证窗口{VERIFY_START}~{VERIFY_END}）', [
    ('验证范围', f'6个店铺端（移动端3：小程序/H5/APP；PC端3：官网/天猫/京东）×跳转/表单/支付三类链路+跨端+异常注入'),
    ('页面地图', f'12标准页面、{PAGE_FLOORS}楼层、{PAGE_MODULES}模块；×6渠道={PAGE_INSTANCES}页面实例/{FLOOR_INSTANCES}楼层实例/{MODULE_INSTANCES}模块实例'),
    ('功能用例', f'跳转{len(JUMP_CASES)}+表单{len(FORM_CASES)}+支付{len(PAY_CASES)}={FUNC_CASES}条；跨端{len(XC_CASES)}条；异常注入{len(EX_CASES)}条；合计{TOTAL_CASES}条'),
    ('冒烟用例', f'{SMOKE_COUNT}条（黄金链路+核心表单+主支付方式+首批异常注入），全量{TOTAL_CASES-SMOKE_COUNT}条'),
    ('执行计划', f'D1~D9共9个工作日（{VERIFY_START}~{VERIFY_END}），{HEADCOUNT}人/{PERSON_DAYS}人日'),
    ('放行门禁', f'G1执行率100%+G2通过率≥98%（失败≤{int(TOTAL_CASES*0.02)}）+G3 P0=0+G4 P1≤3+G5安全/支付注入{len(GATE_EX_CASES)}条全过+G6文档闭环'),
    ('预计缺陷', f'{EXP_LO}~{EXP_HI}条有效缺陷（2.0%~3.0%经验区间），P0预期≤1'),
    ('结论', '本文件为验证方案与用例库；执行后按G1~G6门禁出具放行结论'),
])
ws = wb.create_sheet('页面地图与链路清单')
rows = [(p[0], p[1], p[2], p[3], p[4], p[5], p[6], p[7]) for p in PAGES]
rows.append(('合计', '12页面', '-', PAGE_FLOORS, PAGE_MODULES, '-', '-', f'×6渠道={PAGE_INSTANCES}/{FLOOR_INSTANCES}/{MODULE_INSTANCES}实例'))
fill_sheet(ws, '页面地图（12页面×6渠道）',
           ['页面ID', '名称', '类型', '楼层数', '模块数', '表单', '支付入口', '转化目标'], rows,
           [10, 16, 10, 9, 9, 20, 18, 18])
ws = wb.create_sheet('功能用例断言矩阵')
rows = [(c['case_id'], c['eid'], PAGE_NAME[c['frm']], PAGE_NAME[c['to']], c['channel'], c['channel_name'], c['side'], c['assertion'], c['batch']) for c in JUMP_CASES]
fill_sheet(ws, '跳转用例断言矩阵（168条）',
           ['用例ID', '边ID', '起点', '终点', '渠道', '渠道名', '端', '断言点', '批次'], rows,
           [10, 8, 8, 8, 9, 20, 8, 60, 8])
ws = wb.create_sheet('表单与支付验证')
rows = [(c['case_id'], '表单', c['fid'], c['form'], c['channel_name'], c['side'], c['assertion'], c['batch']) for c in FORM_CASES]
rows += [(c['case_id'], '支付', c['pid'], c['method'], c['channel_name'], c['side'], c['assertion'], c['batch']) for c in PAY_CASES]
fill_sheet(ws, '表单与支付用例（60+30=90条）',
           ['用例ID', '类别', '对象ID', '对象', '渠道', '端', '断言点', '批次'], rows,
           [10, 8, 9, 20, 20, 8, 70, 8])
ws = wb.create_sheet('跨端链路验证')
rows = [(x['case_id'], x['ctype'], CH[x['pc_channel']][2], CH[x['m_channel']][2], x['scene'], x['assertion'], x['batch']) for x in XC_CASES]
fill_sheet(ws, '跨端链路用例（12条）',
           ['用例ID', '类型', 'PC端', '移动端', '场景', '断言点', '批次'], rows,
           [9, 10, 18, 18, 56, 56, 8])
ws = wb.create_sheet('异常注入用例库')
rows = [(c['case_id'], c['xid'], c['inj_cat'], c['channel_name'], c['side'], c['how'], c['assertion'], c['batch']) for c in EX_CASES]
fill_sheet(ws, '异常注入执行用例（108条=20规则端适用展开）',
           ['用例ID', '规则ID', '类别', '渠道', '端', '注入方式', '断言点', '批次'], rows,
           [10, 9, 12, 20, 8, 30, 60, 8])
ws = wb.create_sheet('执行计划与资源')
rows = [(s[0], s[1], s[2], s[3], s[4], s[5]) for s in SCHEDULE]
fill_sheet(ws, '执行批次排期（D1~D9）',
           ['批次', '日期', '阶段', '内容', '责任', '阶段门槛'], rows,
           [8, 12, 30, 60, 22, 34])
ws2 = wb.create_sheet('人力与环境')
rows = [(s[0], s[1], s[2], f'{s[1]*s[2]}人日', s[3]) for s in STAFF]
rows.append(('合计', HEADCOUNT, 9, f'{PERSON_DAYS}人日', '-'))
fill_sheet(ws2, '人力配置', ['角色', '人数', '投入天数', '人日', '职责'], rows, [22, 8, 10, 10, 70])
rows = [(e[0], e[1], e[2], e[3], e[4], e[5]) for e in ENVS]
fill_sheet(ws2, '测试环境', ['环境ID', '环境名', '用途', '环境构成', '覆盖用例', '就绪条件'], rows,
           [9, 20, 16, 70, 40, 40])
ws = wb.create_sheet('判定规则与放行门禁')
rows = [(g[0], g[1], g[2], g[3]) for g in GATES]
fill_sheet(ws, '放行门禁G1~G6', ['门禁', '项目', '阈值', '核对口径'], rows, [8, 26, 34, 70])
rows = [(s[0], s[1], s[2], s[3], s[4]) for s in SEVERITY]
fill_sheet(ws, '缺陷分级P0~P3', ['级别', '名称', '判定标准', '处置要求', '修复SLA'], rows, [8, 10, 70, 20, 44])
ws = wb.create_sheet('结论与放行建议')
kv_sheet(ws, '验证结论与放行建议', [
    ('验证结论', '本全案为执行前验证方案：页面地图12页×6渠道、用例378条（功能258+跨端12+异常108）、冒烟121条、9个工作日/38人日执行计划、G1~G6放行门禁。'),
    ('放行建议', '执行完成后按G1~G6逐项核对：全部满足→建议放行618大促版本；任一不满足→列整改项并复核，不建议带缺陷放行。'),
    ('风险提示', 'P0阻断与G5安全/支付注入为硬门禁；P1≤3且需修复复测或绕行；预计有效缺陷8~11条为预算假设，实际以执行结果为准。'),
    ('复盘机制', '验证结束后输出缺陷分布（按链路类别/渠道/端）、漏网风险与用例库改进项，沉淀至下次大促验证基线。'),
])
save(wb, DEL, '棉朵BloomBaby店铺页面链路验证全案.xlsx')

# ============ stats.json ============
stats = OrderedDict([
    ('plan', PLAN_NAME), ('brand', BRAND), ('window', f'{VERIFY_START}~{VERIFY_END}'),
    ('channels', OrderedDict([
        ('total', len(CHANNELS)), ('mobile', len(M_CHANNELS)), ('pc', len(P_CHANNELS)),
        ('traffic_share_pct', {c[0]: c[5] for c in CHANNELS}),
    ])),
    ('pages', OrderedDict([
        ('count', len(PAGES)), ('floors', PAGE_FLOORS), ('modules', PAGE_MODULES),
        ('page_instances', PAGE_INSTANCES), ('floor_instances', FLOOR_INSTANCES),
        ('module_instances', MODULE_INSTANCES),
    ])),
    ('jump_links', OrderedDict([
        ('edges', len(EDGES)), ('cases', len(JUMP_CASES)),
        ('per_channel', {c[0]: len(EDGES) for c in CHANNELS}),
    ])),
    ('forms', OrderedDict([
        ('count', len(FORMS)), ('fields_total', FORM_FIELDS), ('validations_total', FORM_VALS),
        ('cases', len(FORM_CASES)),
    ])),
    ('payments', OrderedDict([('methods', len(PAYS)), ('cases', len(PAY_CASES))])),
    ('cross_end', OrderedDict([
        ('total', len(XC_CASES)), ('qr_pay', len(QR_CASES)), ('share_landing', len(SHARE_CASES)),
        ('qr_matrix', '3PC×3移动'),
    ])),
    ('exception_injection', OrderedDict([
        ('rules', len(EXCEPTIONS)), ('cases', len(EX_CASES)),
        ('by_mask', {'ALL': sum(1 for c in EX_CASES if EX[c['xid']][6] == 'ALL'),
                     'M': sum(1 for c in EX_CASES if EX[c['xid']][6] == 'M'),
                     'PC': sum(1 for c in EX_CASES if EX[c['xid']][6] == 'PC')}),
        ('gate_rules', sorted(GATE_EX_RULES)), ('gate_cases', len(GATE_EX_CASES)),
    ])),
    ('cases', OrderedDict([
        ('total', TOTAL_CASES), ('by_cat', CAT_COUNT),
        ('func_cases', FUNC_CASES), ('smoke', SMOKE_COUNT), ('full', TOTAL_CASES - SMOKE_COUNT),
        ('side_split', {'移动端功能': FUNC_CASES // 2, 'PC端功能': FUNC_CASES // 2,
                         '移动端异常': 54, 'PC端异常': 54, '跨端': 12}),
        ('identity', f'{len(JUMP_CASES)}+{len(FORM_CASES)}+{len(PAY_CASES)}+{len(XC_CASES)}+{len(EX_CASES)}={TOTAL_CASES}'),
    ])),
    ('schedule', OrderedDict([
        ('days', 9), ('start', str(VERIFY_START)), ('end', str(VERIFY_END)),
        ('batches', [s[0] for s in SCHEDULE]),
    ])),
    ('staffing', OrderedDict([
        ('headcount', HEADCOUNT), ('person_days', PERSON_DAYS),
        ('roles', [(s[0], s[1], s[2]) for s in STAFF]),
    ])),
    ('gates', OrderedDict([
        ('pass_rate_min_pct', 98), ('max_fail_cases', int(TOTAL_CASES * 0.02)),
        ('p0_gate', 0), ('p1_gate_max', 3), ('exec_rate', '100%'),
        ('gate_ex_cases', len(GATE_EX_CASES)),
    ])),
    ('defect_budget', OrderedDict([
        ('expected_lo', EXP_LO), ('expected_hi', EXP_HI),
        ('basis', '有效缺陷率2.0%~3.0%×378条'), ('p0_expected_max', 1),
    ])),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done; total_cases', TOTAL_CASES, 'smoke', SMOKE_COUNT,
      'func', FUNC_CASES, 'person_days', PERSON_DAYS)
