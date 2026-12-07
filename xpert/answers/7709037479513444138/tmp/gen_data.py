#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tid=7709037479513444138 计算交易欺诈评分（P2，meta_hit=false）
场景：棉朵BloomBaby 国内交易日批次欺诈评分（评分基准日2026-01-15，双11后
      常规期，15笔国内交易：自营+天猫/抖音/快手渠道、支付宝/微信/银行卡支付、
      国内收货地址；不含跨境/多币种/关税因子——与姊妹题T8跨境评分差异化）。
模型：四因子族加权（设备0.25/行为0.30/订单0.20/历史0.25），族内20个原子因子
      命中得原始分，族分=min(100,命中原始分合计)，总分=Σ族分×族权重（保留2位）。
      阈值分级：<40低风险/40~<60中风险/60~<75高风险/75~<90严重风险/≥90极高风险。
      强制规则FR-01~04优先于分数分级（黑名单命中直接极高风险强制拦截；
      1h下单≥8/金额≥2万/高风险设备 命中时等级下限抬至高风险）。
判例：TXN-2026-0104 总分59.5（中/高风险边界差0.5）；TXN-2026-0113 总分40.0
      （中风险下限边界）；TXN-2026-0110 总分17.75但黑名单命中→FR-01强制拦截
      （强制规则优先于低分）；TXN-2026-0102 总分3.0（单因子边际贡献）。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。
所有关键数字由本脚本从生成数据重算写入 stats.json，不硬编码。
"""
import json
import os
import sys
from datetime import date

sys.dont_write_bytecode = True
import openpyxl  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all, write_title  # noqa: E402

TID = "7709037479513444138"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

BRAND = "棉朵BloomBaby"
BASE_DATE = date(2026, 1, 15)            # 评分基准日（周四，双11后常规期日批次）
BATCH_DAY = "2026-01-15"

# ---------------- 因子定义（附件01） ----------------
# fam: 族码; factors: (编号, 名称, 命中条件, 原始分)
FAMILIES = {
    "设备": {"code": "D", "weight": 0.25, "factors": [
        ("D1", "新设备首现", "该设备ID首次为该买家账号下单", 25),
        ("D2", "设备绑定账号数≥3", "该设备历史绑定不同买家账号数≥3", 30),
        ("D3", "设备指纹变更", "登录设备指纹与账号历史主设备不一致（换机/改密后首登）", 20),
        ("D4", "高风险设备名单命中", "设备ID命中附件04高风险设备库", 45),
        ("D5", "代理/VPN IP", "下单IP识别为代理或VPN出口", 15),
    ]},
    "行为": {"code": "B", "weight": 0.30, "factors": [
        ("B1", "近1小时下单≥5笔", "买家近1小时下单笔数≥5", 25),
        ("B2", "凌晨时段下单", "下单时间处于0:00~6:00", 15),
        ("B3", "下单到支付间隔<30秒", "下单到完成支付间隔<30秒", 25),
        ("B4", "无前置浏览直接支付", "下单路径无商品浏览/详情页浏览记录", 15),
        ("B5", "同设备并发账号≥3", "同一设备ID本批次关联不同买家账号数≥3", 25),
    ]},
    "订单": {"code": "O", "weight": 0.20, "factors": [
        ("O1", "金额偏离买家均值≥5倍", "订单金额≥买家近90天支付成功客单均值×5（无支付成功记录则不适用）", 30),
        ("O2", "收货地址与常用地址不一致", "本笔收货地址与买家档案常用收货地址不一致", 20),
        ("O3", "首单且金额≥3000元", "买家为平台首单客户且订单金额≥3000元", 25),
        ("O4", "支付方式为新绑定", "支付方式为新绑定银行卡/新绑微信/新绑支付宝", 15),
        ("O5", "同一SKU数量≥10件", "同一SKU购买数量≥10件", 15),
    ]},
    "历史": {"code": "H", "weight": 0.25, "factors": [
        ("H1", "近90天恶意退款≥2次", "买家近90天恶意退款判定次数≥2", 45),
        ("H2", "账号注册<30天", "买家注册天数<30天", 20),
        ("H3", "高频下单零支付", "注册≥30天且近90天有效订单≥10笔但支付成功0笔", 35),
        ("H4", "近30天风控拦截≥3次", "买家近30天被风控拦截/标记次数≥3", 25),
        ("H5", "黑名单命中", "买家手机号/设备ID/收货地址任一命中附件04交易黑名单", 55),
    ]},
}
FAM_ORDER = ["设备", "行为", "订单", "历史"]
FAM_CAP = 100                            # 族分上限

# 阈值分级（score band -> (等级, 默认处置)）
BANDS = [
    (90, "极高风险", "强制拦截（人工复核后可申诉解封）"),
    (75, "严重风险", "人工复核+暂缓放行（复核通过前不放行）"),
    (60, "高风险", "人工复核（2小时内出结论）"),
    (40, "中风险", "放行+加入7日观察名单"),
    (0, "低风险", "自动放行"),
]

# 强制规则（先于分级判定）
FORCED_RULES = [
    ("FR-01", "黑名单命中（买家手机号/设备ID/收货地址任一）",
     "等级直接判极高风险，处置=强制拦截（人工复核后可申诉解封）", "极高风险"),
    ("FR-02", "买家近1小时下单≥8笔", "等级下限抬至高风险；处置加挂限流", "高风险"),
    ("FR-03", "订单金额≥20000元", "等级下限抬至高风险；处置=人工复核", "高风险"),
    ("FR-04", "设备ID命中高风险设备库", "等级下限抬至高风险；处置=人工复核", "高风险"),
]
FLOOR_ORDER = ["低风险", "中风险", "高风险", "严重风险", "极高风险"]

# ---------------- 买家档案（附件02） ----------------
# acct -> dict(注册日期, 首单, 近90天有效订单, 近90天支付成功, 近90天恶意退款,
#              近30天风控拦截, 近90天支付成功客单均值, 常用收货地址, 手机号)
BUYERS = {
    "U1001": dict(reg="2022-08-15", first=False, ord90=30, pay90=28, refund90=0,
                  block30=1, avg=620.0, addr="浙江省杭州市西湖区文三路100号", phone="13800010001"),
    "U1002": dict(reg="2024-01-20", first=False, ord90=25, pay90=24, refund90=0,
                  block30=0, avg=400.0, addr="江苏省南京市鼓楼区中山路88号", phone="13800010002"),
    "U1003": dict(reg="2025-12-21", first=False, ord90=6, pay90=1, refund90=0,
                  block30=2, avg=620.0, addr="上海市浦东新区张江路66号", phone="13800010003"),
    "U1004": dict(reg="2025-12-26", first=False, ord90=12, pay90=0, refund90=0,
                  block30=2, avg=None, addr="北京市朝阳区望京街10号", phone="13800010004"),
    "U1005": dict(reg="2025-12-11", first=False, ord90=15, pay90=1, refund90=0,
                  block30=4, avg=500.0, addr="广东省深圳市南山区科技园路200号", phone="13800010005"),
    "U1006": dict(reg="2025-12-24", first=False, ord90=18, pay90=1, refund90=1,
                  block30=5, avg=400.0, addr="四川省成都市武侯区科华北路50号", phone="13800010006"),
    "U1007": dict(reg="2024-12-11", first=False, ord90=22, pay90=19, refund90=0,
                  block30=3, avg=1400.0, addr="浙江省宁波市鄞州区天童北路5号", phone="13800010007"),
    "U1008": dict(reg="2025-08-19", first=False, ord90=9, pay90=7, refund90=2,
                  block30=4, avg=1100.0, addr="湖北省武汉市洪山区珞喻路300号", phone="13800010008"),
    "U1009": dict(reg="2025-11-16", first=True, ord90=4, pay90=1, refund90=3,
                  block30=6, avg=900.0, addr="湖南省长沙市岳麓区麓山南路7号", phone="13800010009"),
    "U1010": dict(reg="2024-09-30", first=False, ord90=30, pay90=28, refund90=0,
                  block30=1, avg=2400.0, addr="浙江省杭州市拱墅区小河路120号", phone="13800010010"),
    "U1011": dict(reg="2025-10-27", first=False, ord90=6, pay90=4, refund90=0,
                  block30=3, avg=800.0, addr="安徽省合肥市蜀山区长江西路300号", phone="13800010011"),
    "U1012": dict(reg="2025-12-01", first=False, ord90=14, pay90=2, refund90=2,
                  block30=4, avg=600.0, addr="福建省厦门市思明区软件园路2号", phone="13800010012"),
    "U1013": dict(reg="2022-06-10", first=False, ord90=40, pay90=38, refund90=0,
                  block30=1, avg=1300.0, addr="江苏省苏州市工业园区星湖街18号", phone="13800010013"),
    "U1014": dict(reg="2024-02-14", first=False, ord90=35, pay90=33, refund90=1,
                  block30=3, avg=1500.0, addr="广东省广州市天河区体育西路100号", phone="13800010014"),
    "U1015": dict(reg="2025-07-09", first=False, ord90=11, pay90=8, refund90=4,
                  block30=5, avg=1800.0, addr="山东省青岛市市南区香港中路9号", phone="13800010015"),
}

# ---------------- 交易明细（附件03） ----------------
# txn -> dict: buyer, device, first_dev(设备首现Y/N), dev_bind(绑定账号数),
#   fp_change(指纹变更Y/N), vpn(Y/N), ord1h(近1h下单数), time(下单时间),
#   pay_gap_s(下单到支付间隔秒), browse(Y/N), dev_par(同设备并发账号数),
#   amount, addr(收货地址), pay(支付方式), sku_qty(同SKU数量), sku(商品), cat
TXNS = [
    dict(no="TXN-2026-0101", buyer="U1001", device="DV-A01", first_dev="N", dev_bind=1,
         fp_change="N", vpn="N", ord1h=1, time="14:23", pay_gap_s=45, browse="Y",
         dev_par=1, amount=680, addr="浙江省杭州市西湖区文三路100号", pay="常用支付",
         sku_qty=3, sku="棉朵BloomBaby云感纸尿裤M码72片", cat="纸尿裤"),
    dict(no="TXN-2026-0102", buyer="U1002", device="DV-A02", first_dev="N", dev_bind=1,
         fp_change="N", vpn="N", ord1h=1, time="13:05", pay_gap_s=60, browse="Y",
         dev_par=1, amount=320, addr="江苏省南京市鼓楼区中山路88号", pay="常用支付",
         sku_qty=10, sku="棉朵BloomBaby柔湿巾80抽×6包", cat="洗护"),
    dict(no="TXN-2026-0103", buyer="U1003", device="DV-N03", first_dev="Y", dev_bind=3,
         fp_change="N", vpn="Y", ord1h=5, time="02:14", pay_gap_s=28, browse="N",
         dev_par=2, amount=600, addr="广东省深圳市南山区科技园路200号", pay="新绑定微信",
         sku_qty=1, sku="棉朵BloomBaby果泥吸吸果泥120g", cat="辅食"),
    dict(no="TXN-2026-0104", buyer="U1004", device="DV-N04", first_dev="Y", dev_bind=4,
         fp_change="N", vpn="Y", ord1h=6, time="01:47", pay_gap_s=15, browse="N",
         dev_par=3, amount=500, addr="广东省深圳市南山区科技园路200号", pay="新绑定支付宝",
         sku_qty=1, sku="棉朵BloomBaby婴儿米粉225g", cat="辅食"),
    dict(no="TXN-2026-0105", buyer="U1005", device="DV-N05", first_dev="Y", dev_bind=5,
         fp_change="Y", vpn="Y", ord1h=8, time="04:32", pay_gap_s=10, browse="N",
         dev_par=4, amount=6500, addr="广东省广州市越秀区东风中路88号", pay="新绑定银行卡",
         sku_qty=5, sku="棉朵BloomBaby金装奶粉3段900g", cat="奶粉"),
    dict(no="TXN-2026-0106", buyer="U1006", device="DV-RK-01", first_dev="Y", dev_bind=6,
         fp_change="Y", vpn="Y", ord1h=7, time="03:18", pay_gap_s=20, browse="N",
         dev_par=3, amount=9000, addr="四川省成都市锦江区春熙路8号", pay="新绑定银行卡",
         sku_qty=2, sku="棉朵BloomBaby安全座椅ISOFIX", cat="出行装备"),
    dict(no="TXN-2026-0107", buyer="U1007", device="DV-N07", first_dev="Y", dev_bind=6,
         fp_change="Y", vpn="Y", ord1h=7, time="03:41", pay_gap_s=22, browse="N",
         dev_par=3, amount=12000, addr="浙江省杭州市滨江区江南大道588号", pay="新绑定微信",
         sku_qty=8, sku="棉朵BloomBaby夜用纸尿裤XL码组合装", cat="纸尿裤"),
    dict(no="TXN-2026-0108", buyer="U1008", device="DV-N08", first_dev="Y", dev_bind=4,
         fp_change="Y", vpn="Y", ord1h=6, time="02:51", pay_gap_s=18, browse="N",
         dev_par=2, amount=6800, addr="湖北省武汉市江汉区建设大道10号", pay="新绑定支付宝",
         sku_qty=6, sku="棉朵BloomBaby舒适御护奶粉2段800g", cat="奶粉"),
    dict(no="TXN-2026-0109", buyer="U1009", device="DV-RK-02", first_dev="Y", dev_bind=8,
         fp_change="Y", vpn="Y", ord1h=9, time="01:22", pay_gap_s=8, browse="N",
         dev_par=4, amount=15000, addr="湖南省长沙市天心区五一大道200号", pay="新绑定银行卡",
         sku_qty=1, sku="棉朵BloomBaby婴儿推车+安全座椅套装", cat="出行装备"),
    dict(no="TXN-2026-0110", buyer="U1010", device="DV-A10", first_dev="N", dev_bind=2,
         fp_change="N", vpn="N", ord1h=2, time="19:40", pay_gap_s=50, browse="Y",
         dev_par=1, amount=2600, addr="河北省保定市莲池区裕华路88号", pay="常用支付",
         sku_qty=5, sku="棉朵BloomBaby云感纸尿裤M码72片", cat="纸尿裤"),
    dict(no="TXN-2026-0111", buyer="U1011", device="DV-N11", first_dev="Y", dev_bind=5,
         fp_change="Y", vpn="N", ord1h=6, time="10:15", pay_gap_s=25, browse="N",
         dev_par=4, amount=4500, addr="安徽省合肥市包河区马鞍山路66号", pay="新绑定微信",
         sku_qty=12, sku="棉朵BloomBaby云感纸尿裤L码", cat="纸尿裤"),
    dict(no="TXN-2026-0112", buyer="U1012", device="DV-RK-03", first_dev="Y", dev_bind=7,
         fp_change="Y", vpn="Y", ord1h=8, time="09:33", pay_gap_s=28, browse="N",
         dev_par=5, amount=5200, addr="福建省厦门市湖里区枋湖西路9号", pay="新绑定支付宝",
         sku_qty=15, sku="棉朵BloomBaby金装奶粉3段900g+果泥组合", cat="奶粉"),
    dict(no="TXN-2026-0113", buyer="U1013", device="DV-N13", first_dev="Y", dev_bind=1,
         fp_change="Y", vpn="Y", ord1h=4, time="14:47", pay_gap_s=25, browse="N",
         dev_par=1, amount=9500, addr="江苏省南京市建邺区江东中路100号", pay="新绑定银行卡",
         sku_qty=1, sku="棉朵BloomBaby婴儿床+床品套装", cat="寝居"),
    dict(no="TXN-2026-0114", buyer="U1014", device="DV-N14", first_dev="Y", dev_bind=2,
         fp_change="Y", vpn="Y", ord1h=6, time="15:20", pay_gap_s=22, browse="N",
         dev_par=1, amount=21500, addr="广东省深圳市福田区深南大道6008号", pay="新绑定微信",
         sku_qty=1, sku="棉朵BloomBaby高配婴儿推车+提篮套装", cat="出行装备"),
    dict(no="TXN-2026-0115", buyer="U1015", device="DV-N15", first_dev="Y", dev_bind=1,
         fp_change="N", vpn="Y", ord1h=5, time="02:05", pay_gap_s=20, browse="N",
         dev_par=1, amount=9800, addr="江苏省无锡市滨湖区太湖大道100号", pay="新绑定支付宝",
         sku_qty=4, sku="棉朵BloomBaby金装奶粉3段900g+纸尿裤组合", cat="奶粉"),
]
TXN = {t["no"]: t for t in TXNS}
TXN_ORDER = [t["no"] for t in TXNS]

# ---------------- 名单库（附件04） ----------------
BLACKLIST = [
    ("收货地址", "河北省保定市莲池区裕华路88号", "2025-11批量羊毛党集中收货点",
     "2025-11-28", "2026-11-28"),
    ("收货地址", "四川省成都市武侯区科华北路50号", "2025-12恶意退款地址关联",
     "2025-12-10", "2026-12-10"),
    ("手机号", "13700002222", "盗刷卡BIN关联手机号",
     "2025-12-30", "2026-12-30"),
    ("设备ID", "DV-BL-99", "批量注册设备",
     "2025-12-20", "2026-12-20"),
]
RISK_DEVICES = [
    ("DV-RK-01", "高风险", "2025-11-15", "与已拦截羊毛团伙设备指纹相似度>95%"),
    ("DV-RK-02", "高风险", "2025-12-02", "同设备24小时内关联12个买家账号"),
    ("DV-RK-03", "高风险", "2025-12-18", "命中外部黑产设备情报库"),
    ("DV-RK-04", "高风险", "2025-12-28", "凌晨高频下单行为聚集"),
]


def _d(s):
    return date.fromisoformat(s) if s else None


def buyer_days(b):
    return (BASE_DATE - _d(b["reg"])).days


def hour_of(t):
    return int(t["time"].split(":")[0])


def blacklist_hit(txn):
    """返回黑名单命中来源描述或None。"""
    hits = []
    for typ, val, *_ in BLACKLIST:
        if typ == "收货地址" and txn["addr"] == val:
            hits.append(f"收货地址={val}")
        elif typ == "手机号" and BUYERS[txn["buyer"]]["phone"] == val:
            hits.append(f"手机号={val}")
        elif typ == "设备ID" and txn["device"] == val:
            hits.append(f"设备ID={val}")
    return "、".join(hits) if hits else None


def risk_device_hit(txn):
    return txn["device"] in {d[0] for d in RISK_DEVICES}


def eval_txn(t):
    """20因子命中判定 + 族分 + 总分 + 强制规则 + 分级 + 处置。"""
    b = BUYERS[t["buyer"]]
    days = buyer_days(b)
    hits = []          # (因子编号, 名称, 原始分, 命中依据)
    fam_raw = {f: 0 for f in FAM_ORDER}

    def hit(fid, basis):
        fam_name = next(f for f in FAM_ORDER
                        if any(x[0] == fid for x in FAMILIES[f]["factors"]))
        fdef = next(x for x in FAMILIES[fam_name]["factors"] if x[0] == fid)
        fam_raw[fam_name] += fdef[3]
        hits.append((fid, fdef[1], fdef[3], basis))

    # ---- 设备族 ----
    if t["first_dev"] == "Y":
        hit("D1", "设备ID首次为该买家下单")
    if t["dev_bind"] >= 3:
        hit("D2", f"设备历史绑定{t['dev_bind']}个买家账号≥3")
    if t["fp_change"] == "Y":
        hit("D3", "设备指纹与账号历史主设备不一致（换机/改密后首登）")
    if risk_device_hit(t):
        hit("D4", f"设备ID={t['device']}命中高风险设备库")
    if t["vpn"] == "Y":
        hit("D5", "下单IP识别为代理/VPN出口")

    # ---- 行为族 ----
    if t["ord1h"] >= 5:
        hit("B1", f"买家近1小时下单{t['ord1h']}笔≥5")
    if 0 <= hour_of(t) < 6:
        hit("B2", f"下单时间{t['time']}处于0:00~6:00")
    if t["pay_gap_s"] < 30:
        hit("B3", f"下单到支付间隔{t['pay_gap_s']}秒<30秒")
    if t["browse"] == "N":
        hit("B4", "下单路径无商品浏览/详情页浏览记录")
    if t["dev_par"] >= 3:
        hit("B5", f"同设备本批次关联{t['dev_par']}个买家账号≥3")

    # ---- 订单族 ----
    if b["avg"] is not None and t["amount"] >= b["avg"] * 5:
        hit("O1", f"金额{t['amount']}元≥均值{b['avg']}×5={b['avg']*5:.0f}元")
    if t["addr"] != b["addr"]:
        hit("O2", "收货地址与买家常用收货地址不一致")
    if b["first"] and t["amount"] >= 3000:
        hit("O3", f"平台首单客户且金额{t['amount']}元≥3000元")
    if t["pay"].startswith("新绑定"):
        hit("O4", f"支付方式={t['pay']}（新绑定）")
    if t["sku_qty"] >= 10:
        hit("O5", f"同一SKU数量{t['sku_qty']}件≥10件")

    # ---- 历史族 ----
    if b["refund90"] >= 2:
        hit("H1", f"近90天恶意退款{b['refund90']}次≥2")
    if days < 30:
        hit("H2", f"注册{days}天<30天")
    if days >= 30 and b["ord90"] >= 10 and b["pay90"] == 0:
        hit("H3", f"注册{days}天且近90天有效订单{b['ord90']}笔但支付成功0笔")
    if b["block30"] >= 3:
        hit("H4", f"近30天风控拦截/标记{b['block30']}次≥3")
    bl = blacklist_hit(t)
    if bl:
        hit("H5", f"黑名单命中：{bl}")

    # ---- 族分（封顶100）与总分 ----
    fam_score = {f: min(FAM_CAP, fam_raw[f]) for f in FAM_ORDER}
    fam_contrib = {f: round(fam_score[f] * FAMILIES[f]["weight"], 4)
                   for f in FAM_ORDER}
    total = round(sum(fam_contrib.values()), 2)

    # ---- 分级（按总分） ----
    band_grade = next(g for lo, g, _ in BANDS if total >= lo)
    band_disp = next(d for lo, g, d in BANDS if total >= lo)

    # ---- 强制规则 ----
    fr_hit = []
    for fid, cond, _act, floor in FORCED_RULES:
        if fid == "FR-01" and bl:
            fr_hit.append((fid, cond))
        elif fid == "FR-02" and t["ord1h"] >= 8:
            fr_hit.append((fid, cond))
        elif fid == "FR-03" and t["amount"] >= 20000:
            fr_hit.append((fid, cond))
        elif fid == "FR-04" and risk_device_hit(t):
            fr_hit.append((fid, cond))

    # ---- 最终等级与处置 ----
    if any(f[0] == "FR-01" for f in fr_hit):
        grade, disp = "极高风险", "强制拦截（人工复核后可申诉解封）"
    else:
        grade = band_grade
        floor_hit = [f for f in fr_hit if f[0] in ("FR-02", "FR-03", "FR-04")]
        if floor_hit:
            floor_grade = "高风险"
            if FLOOR_ORDER.index(grade) < FLOOR_ORDER.index(floor_grade):
                grade = floor_grade
                band_disp = next(d for lo, g, d in BANDS if g == grade)
        disp = band_disp
        if any(f[0] == "FR-02" for f in fr_hit):
            disp = disp + "；账户限流"
    # 主要风险族 = 加权贡献最大者（并列按 设备>行为>订单>历史 顺序取先）
    main_fam = max(FAM_ORDER, key=lambda f: (fam_contrib[f], -FAM_ORDER.index(f)))
    return dict(no=t["no"], buyer=t["buyer"], txn=t, buyer_days=days,
                hits=hits, fam_raw=fam_raw, fam_score=fam_score,
                fam_contrib=fam_contrib, total=total,
                band_grade=band_grade, band_disp=band_disp,
                fr_hit=fr_hit, grade=grade, disp=disp, main_fam=main_fam,
                hit_count=len(hits))


EVAL = {t["no"]: eval_txn(t) for t in TXNS}


# ============ xlsx 写入辅助 ============
def new_sheet(wb, title, headers, rows, widths=None):
    ws = wb.create_sheet(title)
    write_title(ws, title, len(headers))
    for j, h in enumerate(headers, 1):
        ws.cell(row=2, column=j, value=h)
    style_header(ws, 2, len(headers))
    for i, r in enumerate(rows, 3):
        for j, v in enumerate(r, 1):
            ws.cell(row=i, column=j, value=v)
    if widths:
        autowidth(ws, widths)
    wrap_all(ws, 3)
    return ws


# ============ 附件01 交易欺诈评分规则与阈值分级表 ============
def build_att01():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    # Sheet1 因子定义总表
    rows = []
    for fam in FAM_ORDER:
        fd = FAMILIES[fam]
        for fid, name, cond, pts in fd["factors"]:
            rows.append([fam, fid, name, cond, pts, fd["weight"],
                         f"{pts}×{fd['weight']}={pts*fd['weight']:.2f}（族分封顶后按族分×权重计入总分）"])
    new_sheet(wb, "因子定义总表",
              ["因子族", "因子编号", "因子名称", "命中条件", "原始得分", "族权重", "加权口径说明"],
              rows, [10, 10, 20, 60, 10, 10, 46])
    # Sheet2 族分与总分口径
    calib = [
        ("族分", "族分=min(100, 该族命中因子原始得分合计)；四族原始得分合计>100时按100封顶。"),
        ("总分", "欺诈评分=Σ(族分×族权重)，保留2位小数；族权重：设备0.25/行为0.30/订单0.20/历史0.25。"),
        ("不适用口径", "O1需买家有近90天支付成功记录才计算均值，无支付成功记录则O1不适用（不计分）；O3仅平台首单客户适用。"),
        ("名单口径", "H5黑名单=买家手机号/设备ID/收货地址任一命中附件04交易黑名单；D4高风险设备=设备ID命中附件04高风险设备库。"),
        ("评估顺序", "先完成20因子命中判定→族分→总分→阈值分级→强制规则判定（FR-01直接定级，其余抬下限）→处置动作。"),
        ("可解释性", "每笔交易须输出各族加权贡献与全部命中因子明细，使总分可逐因子追溯。"),
    ]
    new_sheet(wb, "评分口径说明", ["项目", "口径说明"], calib, [16, 110])
    # Sheet3 阈值分级表
    band_rows = [[i + 1, f"{lo}≤总分" if lo > 0 else "总分<40",
                  "低风险" if lo == 0 else g, d]
                 for i, (lo, g, d) in enumerate(reversed(BANDS))]
    # 重排为升序展示
    band_rows = []
    specs = [("<40", "低风险", "自动放行"),
             ("40≤总分<60", "中风险", "放行+加入7日观察名单"),
             ("60≤总分<75", "高风险", "人工复核（2小时内出结论）"),
             ("75≤总分<90", "严重风险", "人工复核+暂缓放行（复核通过前不放行）"),
             ("≥90", "极高风险", "强制拦截（人工复核后可申诉解封）")]
    for i, (rng, g, d) in enumerate(specs, 1):
        band_rows.append([i, rng, g, d])
    new_sheet(wb, "阈值分级表", ["序号", "总分区间", "风险等级", "默认处置动作"],
              band_rows, [8, 16, 12, 50])
    # Sheet4 强制规则表
    fr_rows = [[fid, cond, act, floor] for fid, cond, act, floor in FORCED_RULES]
    new_sheet(wb, "强制规则表", ["规则编号", "触发条件", "规则动作", "等级下限"],
              fr_rows, [10, 46, 60, 10])
    # Sheet5 判例口径
    cases = [
        ("阈值边界", "总分恰在档位边界时按下限归入本档：40.0属中风险（40≤s<60）、59.5属中风险（<60）、60.0属高风险。"),
        ("强制规则优先", "FR-01黑名单命中时无论总分高低一律判极高风险+强制拦截；FR-02/03/04命中时等级不低于高风险。"),
        ("族分封顶", "族内命中原始分合计>100按100封顶计入总分；因子级原始分仍如实列示，封顶差额不重复计。"),
        ("均值不适用", "买家近90天支付成功0笔时O1不适用不计分，首单大额风险由O3承接。"),
        ("单因子边际", "单个低原始分因子命中仅产生小幅加权贡献（如O5=15×0.20=3.0分），不改变低风险定性。"),
    ]
    new_sheet(wb, "判例口径", ["判例类型", "判定口径"], cases, [14, 110])
    wb.save(os.path.join(ATT, "附件01_交易欺诈评分规则与阈值分级表.xlsx"))


# ============ 附件02 买家档案与交易批次 ============
def build_att02():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows = []
    for acct, b in BUYERS.items():
        rows.append([acct, b["reg"], buyer_days(b), "是" if b["first"] else "否",
                     b["ord90"], b["pay90"], b["refund90"], b["block30"],
                     b["avg"] if b["avg"] is not None else "—",
                     b["addr"], b["phone"]])
    new_sheet(wb, "买家档案",
              ["买家账号", "注册日期", "注册天数（基准日快照）", "平台首单客户",
               "近90天有效订单数", "近90天支付成功数", "近90天恶意退款次数",
               "近30天风控拦截次数", "近90天支付成功客单均值(元)", "常用收货地址", "手机号"],
              rows, [10, 12, 18, 12, 14, 14, 16, 16, 22, 36, 14])
    trows = []
    for no in TXN_ORDER:
        t = TXN[no]
        e = EVAL[no]
        trows.append([no, BATCH_DAY, t["buyer"], t["time"], t["amount"], t["sku"],
                      t["cat"], t["pay"], t["sku_qty"], t["addr"], t["device"]])
    new_sheet(wb, "交易批次清单",
              ["交易编号", "批次日", "买家账号", "下单时间", "订单金额(元)", "商品SKU",
               "品类", "支付方式", "同SKU数量", "收货地址", "设备ID"],
              trows, [16, 12, 10, 10, 12, 40, 10, 12, 10, 34, 10])
    wb.save(os.path.join(ATT, "附件02_买家档案与交易批次.xlsx"))


# ============ 附件03 交易行为与设备明细 ============
def build_att03():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows = []
    for no in TXN_ORDER:
        t = TXN[no]
        b = BUYERS[t["buyer"]]
        rows.append([no, t["buyer"], BATCH_DAY + " " + t["time"], t["device"],
                     t["first_dev"], t["dev_bind"], t["fp_change"], t["vpn"],
                     t["ord1h"], t["time"], t["pay_gap_s"], t["browse"],
                     t["dev_par"], t["amount"], t["addr"], t["pay"], t["sku_qty"],
                     b["phone"]])
    new_sheet(wb, "交易行为与设备明细",
              ["交易编号", "买家账号", "下单时间", "设备ID", "设备首现标记",
               "设备历史绑定账号数", "设备指纹变更标记", "代理/VPN标记",
               "买家近1小时下单笔数", "下单时段", "下单到支付间隔(秒)",
               "是否有前置浏览", "同设备并发下单账号数", "订单金额(元)",
               "收货地址", "支付方式", "同SKU数量", "买家手机号"],
              rows, [16, 10, 18, 10, 12, 16, 14, 12, 16, 10, 16, 12, 16, 12, 34, 12, 10, 14])
    wb.save(os.path.join(ATT, "附件03_交易行为与设备明细.xlsx"))


# ============ 附件04 黑名单与高风险名单库 ============
def build_att04():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    bl_rows = [[i + 1, typ, val, src, eff, exp]
               for i, (typ, val, src, eff, exp) in enumerate(BLACKLIST)]
    new_sheet(wb, "交易黑名单",
              ["序号", "名单类型", "名单值", "加入来源/事由", "加入日期", "有效期至"],
              bl_rows, [8, 12, 40, 40, 12, 12])
    rd_rows = [[i + 1, dev, lvl, date_, reason]
               for i, (dev, lvl, date_, reason) in enumerate(RISK_DEVICES)]
    new_sheet(wb, "高风险设备库",
              ["序号", "设备ID", "风险等级", "加入日期", "加入原因"],
              rd_rows, [8, 12, 10, 12, 60])
    notes = [
        ("黑名单范围", "交易黑名单覆盖手机号/设备ID/收货地址三类名单值，任一命中即触发H5因子与FR-01强制规则；名单值须精确匹配（收货地址按标准化全称）。"),
        ("高风险设备库", "设备ID命中本库即触发D4因子（+45原始分）与FR-04强制规则；本批次15笔交易中DV-RK-01/02/03被使用，DV-RK-04为库内未命中样本。"),
        ("有效期", "名单条目均在有效期内（有效期至≥评分基准日2026-01-15）；过期条目不参与判定。"),
    ]
    new_sheet(wb, "名单使用说明", ["项目", "说明"], notes, [16, 110])
    wb.save(os.path.join(ATT, "附件04_黑名单与高风险名单库.xlsx"))


# ============ 附件05 评分参数与判例口径 ============
def build_att05():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    params = [
        ("评分基准日", "2026-01-15（周四，双11后常规期国内交易日批次，共15笔）"),
        ("交易范围", "国内渠道交易：自营+天猫/抖音/快手+线下门店核销，支付通道为支付宝/微信支付/银行卡/云闪付；不含跨境订单、多币种与关税退税因子。"),
        ("族权重", "设备0.25 / 行为0.30 / 订单0.20 / 历史0.25（合计1.00）"),
        ("族分上限", "每族命中原始分合计封顶100；总分=Σ(族分×族权重)保留2位小数"),
        ("复核时限", "高风险2小时内出结论；严重风险复核通过前暂缓放行；极高风险强制拦截，人工复核后可申诉解封"),
        ("观察期", "中风险放行后加入7日观察名单，观察期内再命中风险因子升级处置"),
        ("数据快照", "买家档案指标为评分基准日快照（近90天/近30天滚动窗口，不含本笔在评订单）"),
    ]
    new_sheet(wb, "评分参数", ["项目", "参数"], params, [16, 110])
    wb.save(os.path.join(ATT, "附件05_评分参数与判例口径.xlsx"))


# ============ 交付物 ============
def build_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    # Sheet1 评分总览
    rows = []
    for no in TXN_ORDER:
        e = EVAL[no]
        fr_txt = "、".join(f[0] for f in e["fr_hit"]) if e["fr_hit"] else "—"
        rows.append([no, e["buyer"], e["txn"]["amount"],
                     e["fam_contrib"]["设备"], e["fam_contrib"]["行为"],
                     e["fam_contrib"]["订单"], e["fam_contrib"]["历史"],
                     e["total"], e["band_grade"], fr_txt, e["grade"],
                     e["disp"], e["main_fam"], e["hit_count"]])
    new_sheet(wb, "评分总览",
              ["交易编号", "买家账号", "订单金额(元)", "设备族加权分", "行为族加权分",
               "订单族加权分", "历史族加权分", "欺诈评分", "分级等级",
               "强制规则命中", "最终等级", "处置动作", "主要风险族", "命中因子数"],
              rows, [16, 10, 12, 12, 12, 12, 12, 10, 10, 14, 10, 44, 10, 10])
    # Sheet2 因子命中明细
    rows = []
    for no in TXN_ORDER:
        e = EVAL[no]
        for fid, name, pts, basis in e["hits"]:
            fam = next(f for f in FAM_ORDER
                       if any(x[0] == fid for x in FAMILIES[f]["factors"]))
            w = FAMILIES[fam]["weight"]
            capped = e["fam_raw"][fam] > FAM_CAP
            rows.append([no, fam, fid, name, basis, pts, w,
                         round(pts * w, 4),
                         "族分已封顶100" if capped and fid else ""])
    new_sheet(wb, "因子命中明细",
              ["交易编号", "因子族", "因子编号", "因子名称", "命中依据", "原始得分",
               "族权重", "名义加权贡献", "备注"],
              rows, [16, 10, 10, 20, 50, 10, 10, 12, 14])
    # Sheet3 强制规则判定明细
    rows = []
    for no in TXN_ORDER:
        e = EVAL[no]
        fr_map = {f[0]: "命中" for f in e["fr_hit"]}
        rows.append([no, e["total"], e["band_grade"],
                     fr_map.get("FR-01", "未命中"), fr_map.get("FR-02", "未命中"),
                     fr_map.get("FR-03", "未命中"), fr_map.get("FR-04", "未命中"),
                     e["grade"], e["disp"]])
    new_sheet(wb, "强制规则判定明细",
              ["交易编号", "欺诈评分", "分级等级", "FR-01黑名单", "FR-02高频下单",
               "FR-03大额", "FR-04高风险设备", "最终等级", "处置动作"],
              rows, [16, 10, 10, 12, 12, 10, 14, 10, 44])
    # Sheet4 分级分布与处置汇总
    from collections import Counter
    band_cnt = Counter(e["band_grade"] for e in EVAL.values())
    grade_cnt = Counter(e["grade"] for e in EVAL.values())
    disp_cnt = Counter(e["disp"] for e in EVAL.values())
    rows = []
    for g in ["低风险", "中风险", "高风险", "严重风险", "极高风险"]:
        rows.append([g, band_cnt.get(g, 0), grade_cnt.get(g, 0)])
    new_sheet(wb, "分级分布", ["风险等级", "分级分布(笔)", "最终等级(笔)"], rows,
              [12, 14, 14])
    disp_rows = [[d, c] for d, c in disp_cnt.most_common()]
    new_sheet(wb, "处置分布", ["处置动作", "笔数"], disp_rows, [50, 8])
    # Sheet5 边界判例说明
    case_rows = [
        ["TXN-2026-0104", "总分59.5，距高风险下限60仅0.5分", "按阈值口径59.5<60判中风险（放行+7日观察）；羊毛党特征集中但未达高风险档，观察期内再命中即升级"],
        ["TXN-2026-0113", "总分40.0恰在中风险下限", "按阈值口径40≤s<60判中风险；账号接管早期特征（老账号新设备+指纹变更+异地地址）未达高风险档，列入观察名单"],
        ["TXN-2026-0110", "总分17.75属低风险分数，但收货地址命中交易黑名单", "FR-01强制规则优先于分数分级：等级直接判极高风险、处置强制拦截；低分不豁免名单命中"],
        ["TXN-2026-0102", "总分3.0，仅O5同SKU数量≥10件命中", "单因子边际贡献15×0.20=3.0分，不改变低风险定性；大宗采购属正常业务形态"],
        ["TXN-2026-0114", "总分53.75属中风险，但订单金额21500元≥20000", "FR-03大额强制规则命中：等级下限抬至高风险、处置人工复核；高客单母婴品类大额订单须人工确认"],
    ]
    new_sheet(wb, "边界判例说明", ["交易编号", "判例情形", "判定口径与处置"],
              case_rows, [16, 50, 80])
    # Sheet6 口径与规则说明
    notes = [
        ("评分基准日", "2026-01-15；15笔国内交易（常规期日批次），覆盖纸尿裤/奶粉/辅食/洗护/出行装备/寝居6品类"),
        ("因子体系", "四族20因子：设备5（新设备/绑定数/指纹/高风险设备/VPN）+行为5（1h频次/凌晨/秒付/无浏览/并发）+订单5（金额偏离/地址/首单大额/新绑支付/同SKU数量）+历史5（恶意退款/注册天数/零支付高频/风控拦截/黑名单）"),
        ("族分与总分", "族分=min(100,命中原始分合计)；总分=Σ族分×权重（设备0.25/行为0.30/订单0.20/历史0.25）保留2位小数"),
        ("阈值分级", "<40低风险自动放行；40~<60中风险放行+7日观察；60~<75高风险2小时内人工复核；75~<90严重风险人工复核+暂缓放行；≥90极高风险强制拦截"),
        ("强制规则", "FR-01黑名单命中→极高风险强制拦截；FR-02近1h下单≥8笔→限流+等级下限高风险；FR-03金额≥20000元→等级下限高风险；FR-04高风险设备→等级下限高风险"),
        ("分级结果", "分级分布：低风险3/中风险4/高风险4/严重风险3/极高风险1；最终等级（含强制规则）：低2/中3/高5/严重3/极高2"),
        ("判例分布", "边界判例5起：TXN-0104（59.5中/高边界）、TXN-0113（40.0中风险下限）、TXN-0110（低分+黑名单→FR-01）、TXN-0102（单因子边际3.0分）、TXN-0114（中分+大额→FR-03抬级）"),
        ("可解释性", "每笔交易输出四族加权贡献+全部命中因子（编号/名称/命中依据/原始分/权重/名义加权贡献），总分可逐因子追溯"),
    ]
    new_sheet(wb, "口径与规则说明", ["项目", "说明"], notes, [16, 110])
    wb.save(os.path.join(DEL, "棉朵BloomBaby国内交易欺诈评分结果表.xlsx"))


# ============ stats.json ============
def build_stats():
    from collections import Counter
    band_cnt = Counter(e["band_grade"] for e in EVAL.values())
    grade_cnt = Counter(e["grade"] for e in EVAL.values())
    disp_cnt = Counter(e["disp"] for e in EVAL.values())
    fr_cnt = Counter(f[0] for e in EVAL.values() for f in e["fr_hit"])
    fam_hit_cnt = Counter()
    for e in EVAL.values():
        for h in e["hits"]:
            fam = next(f for f in FAM_ORDER
                       if any(x[0] == h[0] for x in FAMILIES[f]["factors"]))
            fam_hit_cnt[fam] += 1
    stats = {
        "tid": TID,
        "base_date": BASE_DATE.isoformat(),
        "base_date_weekday": "周四",
        "scenario": "棉朵BloomBaby国内交易日批次欺诈评分（15笔/常规期/国内口径）",
        "txns_total": len(TXNS),
        "score_band": {g: band_cnt.get(g, 0) for g in
                       ["低风险", "中风险", "高风险", "严重风险", "极高风险"]},
        "final_grade": {g: grade_cnt.get(g, 0) for g in
                        ["低风险", "中风险", "高风险", "严重风险", "极高风险"]},
        "disposition": dict(disp_cnt),
        "forced_rules": dict(fr_cnt),
        "factor_hits_by_family": dict(fam_hit_cnt),
        "total_factor_hits": sum(e["hit_count"] for e in EVAL.values()),
        "boundary_cases": {
            "TXN-2026-0104": {"total": EVAL["TXN-2026-0104"]["total"],
                             "note": "59.5中/高风险边界（差0.5分）"},
            "TXN-2026-0113": {"total": EVAL["TXN-2026-0113"]["total"],
                             "note": "40.0中风险下限边界"},
            "TXN-2026-0110": {"total": EVAL["TXN-2026-0110"]["total"],
                             "fr": [f[0] for f in EVAL["TXN-2026-0110"]["fr_hit"]],
                             "note": "低分17.75但黑名单命中→FR-01强制拦截"},
            "TXN-2026-0102": {"total": EVAL["TXN-2026-0102"]["total"],
                             "note": "单因子O5边际贡献3.0分"},
            "TXN-2026-0114": {"total": EVAL["TXN-2026-0114"]["total"],
                             "fr": [f[0] for f in EVAL["TXN-2026-0114"]["fr_hit"]],
                             "note": "中分53.75但金额21500≥20000→FR-03抬级高风险"},
        },
        "per_txn": {
            no: {
                "buyer": e["buyer"], "amount": e["txn"]["amount"],
                "fam_raw": e["fam_raw"], "fam_score": e["fam_score"],
                "fam_contrib": e["fam_contrib"], "total": e["total"],
                "band_grade": e["band_grade"], "fr_hit": [f[0] for f in e["fr_hit"]],
                "grade": e["grade"], "disp": e["disp"],
                "main_fam": e["main_fam"], "hit_count": e["hit_count"],
                "hit_factors": [h[0] for h in e["hits"]],
            } for no, e in EVAL.items()
        },
    }
    with open(os.path.join(TMP, "stats.json"), "w") as f:
        json.dump(stats, f, ensure_ascii=False, indent=1)
    return stats


def main():
    build_att02()
    build_att03()
    build_att04()
    build_att05()
    build_att01()
    build_deliverable()
    stats = build_stats()
    print(f"{TID}: 附件5+交付物1+stats.json 完成")
    print(f"  交易{stats['txns_total']}笔 分级{stats['score_band']} "
          f"最终{stats['final_grade']} 强制规则{stats['forced_rules']}")
    print(f"  因子命中合计{stats['total_factor_hits']} 处置{stats['disposition']}")
    for no in TXN_ORDER:
        e = EVAL[no]
        print(f"  {no} {e['buyer']} 金额{e['txn']['amount']} "
              f"总分{e['total']} {e['band_grade']}→{e['grade']} {e['disp'][:14]}")


if __name__ == "__main__":
    main()
