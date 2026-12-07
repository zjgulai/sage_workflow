#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037494033207076 直播场控运营工作流 > 记录直播异常事件（P1，meta_hit=true）
场景：棉朵BloomBaby 2026-06-18 618母婴囤货巅峰夜，抖音/天猫/快手三平台并播。
主线：候选异常信号筛选 + 同源归并 + 严重度分级 + 分级上报 + 证据留痕 + 结构化台账闭环。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。所有关键数字均由明细重算。
"""
import hashlib
import json
import os
import sys
from collections import Counter
from datetime import datetime

import openpyxl

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all  # noqa: E402

TID = "7709037494033207076"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

DATE = "2026-06-18"
PLATFORMS = {"DY": "抖音", "TM": "天猫", "KS": "快手", "CROSS": "跨平台"}


def parse_dt(s):
    return datetime.strptime(s, "%Y-%m-%d %H:%M")


def dur_min(start, end):
    return int((parse_dt(end) - parse_dt(start)).total_seconds() // 60)


def money(x):
    return round(x + 1e-9, 2)


def pct(x):
    return round(x * 100, 1)


def hprefix(eid):
    return hashlib.sha256(("BloomBaby-618-" + eid).encode("utf-8")).hexdigest()[:16]


def write_sheet(ws, title, headers, rows, widths, notes=None):
    r = 1
    ws.cell(r, 1, title).font = openpyxl.styles.Font(bold=True, size=12)
    r += 1
    if notes:
        for note in notes:
            ws.cell(r, 1, note).font = openpyxl.styles.Font(italic=True, size=9, color="555555")
            r += 1
        r += 1
    hr = r
    for j, h in enumerate(headers, 1):
        ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    r += 1
    for row in rows:
        for j, v in enumerate(row, 1):
            ws.cell(r, j, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate


def save_wb(wb, path):
    wb.save(path)
    print(os.path.basename(path), os.path.getsize(path))


SESSIONS = [
    ["DY", "抖音", "棉朵官方旗舰店直播间", "19:00", "23:30", "纸尿裤/奶粉/洗护", 1380000, 32000, "主推流+付费投放"],
    ["TM", "天猫", "棉朵BloomBaby旗舰店直播间", "19:00", "23:30", "奶粉/辅食/会员券", 1120000, 22000, "店铺直播+会员权益"],
    ["KS", "快手", "棉朵母婴严选直播间", "19:30", "23:00", "纸尿裤/洗护/清仓", 620000, 15000, "老铁信任场+优惠券"],
]
PRODUCT_SLOTS = [
    ["DY-P1", "抖音", "19:00-19:55", "洗护/辅食暖场", "SKU-WASH-01/SKU-FOOD-01", "场控A", "低客单暖场，评论关键词监控"],
    ["DY-P2", "抖音", "19:55-21:20", "纸尿裤主推", "SKU-DIA-M/SKU-DIA-L", "场控A", "20:07推流中断发生于本段"],
    ["DY-P3", "抖音", "21:20-23:30", "奶粉+出行装备", "SKU-MILK-2/SKU-TRV-01", "场控B", "高客单转化采用结构基线"],
    ["TM-P1", "天猫", "19:00-20:30", "辅食/洗护", "SKU-FOOD-01/SKU-WASH-01", "场控C", "会员券承接"],
    ["TM-P2", "天猫", "20:30-22:00", "奶粉主推", "SKU-MILK-2/SKU-MILK-3", "场控C", "20:31错价发生于本段"],
    ["TM-P3", "天猫", "22:00-23:30", "纸尿裤囤货+清仓", "SKU-DIA-M/SKU-CLEAR-01", "场控D", "22:10支付退化发生于本段"],
    ["KS-P1", "快手", "19:30-20:50", "洗护/纸尿裤", "SKU-WASH-01/SKU-DIA-M", "场控E", "19:45音频杂音发生于本段"],
    ["KS-P2", "快手", "20:50-23:00", "纸尿裤/会员券", "SKU-DIA-M/COUPON-VIP", "场控E", "21:05库存同步和22:25券失败发生于本段"],
]
METRIC_RULES = [
    ["推流码率", "低于500kbps或归零且持续≥5分钟", "推流日志", "硬性异常，进入S1判定"],
    ["在线人数跌幅", "5分钟跌幅>35%且持续≥2个监控周期", "流量看板", "须先排除数据观测异常"],
    ["价格一致性", "前台券后价≠审批价", "价格巡检", "立即冻结改价并计算毛利敞口"],
    ["库存一致性", "前台可售库存-仓库可售库存>0或超卖≥50单", "库存接口/订单快照", "进入商品交易异常"],
    ["质量安全聚类", "同批次不适反馈跨平台去重≥10例", "评论/客服/质量追溯", "消费者安全红线"],
    ["支付成功率", "整体<90%且持续≥10分钟", "支付看板", "交易支付红线"],
    ["数据观测延迟", "延迟>180秒且持续≥10分钟", "埋点心跳", "记录为观测异常，不推定业务受损"],
    ["留痕门禁", "S1/S2至少1项系统日志+1项业务凭证；缺口不得闭环", "证据索引", "闭环状态受证据状态控制"],
]

SIG_FIELDS = ["id", "start", "end", "platform", "source", "symptom", "object_type", "object_id", "object_name", "metric", "observed", "baseline", "unit", "persistence", "category_hint", "cause_key", "description", "evidence"]
SIG_ROWS = [
    ("R001", "2026-06-18 20:07", "2026-06-18 20:18", "DY", "推流日志", "推流码率归零", "推流链路", "PUSH-DY-01", "抖音主推流", "推流码率", 0, 2500, "kbps", 11, "直播技术", "CAUSE-DY-STREAM-2007", "OBS主备推流码率同时归零，观众端黑屏", "E001"),
    ("R002", "2026-06-18 20:08", "2026-06-18 20:18", "DY", "流量看板", "在线人数断崖", "直播间", "ROOM-DY", "抖音直播间", "5分钟在线跌幅", -75.4, -35.0, "%", 10, "直播技术", "CAUSE-DY-STREAM-2007", "在线人数由24,800降至6,100", "E002"),
    ("R003", "2026-06-18 20:09", "2026-06-18 20:18", "DY", "评论监测", "黑屏评论聚集", "评论关键词", "KW-BLACK", "黑屏/看不到", "关键词评论数", 83, 10, "条/5分钟", 9, "直播技术", "CAUSE-DY-STREAM-2007", "观众集中反馈黑屏和无声", "E003"),
    ("R004", "2026-06-18 20:31", "2026-06-18 20:46", "TM", "价格巡检", "奶粉券后价错误", "商品链接", "SKU-MILK-2", "婴幼儿奶粉2段", "前台券后价", 218, 268, "元", 15, "商品交易", "CAUSE-TM-PRICE-MILK2-2031", "审批价268元被错误配置为218元", "E004"),
    ("R005", "2026-06-18 20:33", "2026-06-18 20:45", "TM", "订单快照", "奶粉订单异常放大", "商品链接", "SKU-MILK-2", "婴幼儿奶粉2段", "5分钟订单", 96, 30, "单", 12, "商品交易", "CAUSE-TM-PRICE-MILK2-2031", "错价窗口订单达到基线3.2倍", "E005"),
    ("R006", "2026-06-18 20:36", "2026-06-18 20:46", "TM", "毛利预警", "单位毛利损失", "商品链接", "SKU-MILK-2", "婴幼儿奶粉2段", "单件毛利损失", 50, 0, "元/单", 10, "商品交易", "CAUSE-TM-PRICE-MILK2-2031", "错价差额50元/单且订单持续放大", "E006"),
    ("R007", "2026-06-18 20:38", "2026-06-18 20:45", "TM", "客服工单", "价格咨询激增", "客服会话", "CS-PRICE", "价格咨询", "价格咨询数", 17, 5, "件/5分钟", 7, "商品交易", "CAUSE-TM-PRICE-MILK2-2031", "用户集中询问奶粉错价和价保", "E007"),
    ("R008", "2026-06-18 21:05", "2026-06-18 21:38", "KS", "库存接口", "前后台库存不一致", "商品库存", "SKU-DIA-M", "纸尿裤M码", "库存差", 420, 0, "件", 33, "商品交易", "CAUSE-KS-STOCK-DIAM-2105", "前台显示420件但仓库可用库存为0", "E008"),
    ("R009", "2026-06-18 21:08", "2026-06-18 21:38", "KS", "订单快照", "纸尿裤超卖", "商品库存", "SKU-DIA-M", "纸尿裤M码", "超卖订单", 184, 50, "单", 30, "商品交易", "CAUSE-KS-STOCK-DIAM-2105", "库存同步延迟导致超卖184单", "E009"),
    ("R010", "2026-06-18 21:20", "2026-06-18 21:38", "KS", "客服工单", "取消风险工单", "客服会话", "CS-CANCEL", "超卖取消", "取消风险工单", 23, 8, "件/15分钟", 18, "商品交易", "CAUSE-KS-STOCK-DIAM-2105", "用户收到缺货风险提示后集中咨询", "E010"),
    ("R011", "2026-06-18 19:32", "2026-06-18 19:53", "DY", "流量看板", "付费流量归零", "投放计划", "AD-DY-0618", "抖音618投放计划", "付费UV", 0, 2100, "UV/5分钟", 21, "流量投放", "CAUSE-DY-PAIDBUDGET-1932", "付费流量连续21分钟为0", "E011"),
    ("R012", "2026-06-18 19:35", "2026-06-18 19:53", "DY", "流量看板", "在线达成红色预警", "直播间", "ROOM-DY", "抖音直播间", "在线达成率", 68, 90, "%", 18, "流量投放", "CAUSE-DY-PAIDBUDGET-1932", "在线达成率低于75%红色阈值", "E012"),
    ("R013", "2026-06-18 19:40", "2026-06-18 19:53", "DY", "广告平台", "预算撞线暂停", "投放计划", "AD-DY-0618", "抖音618投放计划", "计划暂停标志", 1, 0, "标志", 13, "流量投放", "CAUSE-DY-PAIDBUDGET-1932", "广告计划因预算上限被系统暂停", "E013"),
    ("R014", "2026-06-18 21:12", "2026-06-18 21:35", "DY", "评论监测", "红疹过敏关键词聚集", "商品反馈", "SKU-WASH-01", "婴儿洗护润肤乳", "不适关键词", 9, 5, "条/5分钟", 23, "质量安全", "CAUSE-QUAL-WP20260611", "抖音评论出现红疹/过敏集中反馈", "E014"),
    ("R015", "2026-06-18 21:18", "2026-06-18 21:50", "TM", "客服工单", "同批次不适工单", "商品反馈", "SKU-WASH-01", "婴儿洗护润肤乳", "不适工单", 7, 5, "件/15分钟", 32, "质量安全", "CAUSE-QUAL-WP20260611", "天猫工单涉及同一批次WP-20260611", "E015"),
    ("R016", "2026-06-18 21:25", "2026-06-18 21:55", "KS", "客服工单", "快手不适反馈", "商品反馈", "SKU-WASH-01", "婴儿洗护润肤乳", "不适反馈", 6, 5, "件/15分钟", 30, "质量安全", "CAUSE-QUAL-WP20260611", "快手同批次不适反馈达到聚类阈值", "E016"),
    ("R017", "2026-06-18 21:45", "2026-06-18 22:05", "CROSS", "质量追溯", "同批次去重聚类确认", "商品批次", "WP-20260611", "洗护批次WP-20260611", "去重反馈", 18, 10, "例", 20, "质量安全", "CAUSE-QUAL-WP20260611", "三平台去重后18例涉及同一批次", "E017"),
    ("R018", "2026-06-18 20:54", "2026-06-18 20:55", "DY", "合规引擎", "医疗功效违禁词", "主播话术", "SCRIPT-DY-WASH", "洗护话术", "违禁词次数", 1, 0, "次", 1, "内容合规", "CAUSE-DY-COMPLIANCE-CLAIM-2054", "系统识别“治疗湿疹”医疗功效宣称", "E018"),
    ("R019", "2026-06-18 20:54", "2026-06-18 20:56", "DY", "人工复核", "违规话术复核确认", "主播话术", "SCRIPT-DY-WASH", "洗护话术", "违规话术次数", 2, 0, "次", 2, "内容合规", "CAUSE-DY-COMPLIANCE-CLAIM-2054", "90秒内出现2次，主播即时纠正", "E019"),
    ("R020", "2026-06-18 22:10", "2026-06-18 22:22", "TM", "支付看板", "支付成功率下降", "支付链路", "PAY-TM", "天猫支付链路", "支付成功率", 81.3, 97.5, "%", 12, "交易支付", "CAUSE-TM-PAYGW-2210", "支付成功率最低降至81.3%", "E020"),
    ("R021", "2026-06-18 22:11", "2026-06-18 22:20", "TM", "订单快照", "待支付订单堆积", "支付链路", "PAY-TM", "天猫支付链路", "待支付订单", 312, 65, "单", 9, "交易支付", "CAUSE-TM-PAYGW-2210", "待支付订单快速堆积", "E021"),
    ("R022", "2026-06-18 22:12", "2026-06-18 22:21", "TM", "支付网关日志", "网关超时率升高", "支付链路", "PAY-TM", "天猫支付链路", "网关超时率", 14.6, 2.0, "%", 9, "交易支付", "CAUSE-TM-PAYGW-2210", "上游网关超时率超过阈值", "E022"),
    ("R023", "2026-06-18 22:15", "2026-06-18 22:22", "TM", "平台通知", "支付通道退化确认", "支付链路", "PAY-TM", "天猫支付链路", "平台确认标志", 1, 0, "标志", 7, "交易支付", "CAUSE-TM-PAYGW-2210", "平台确认上游支付通道退化", "E023"),
    ("R024", "2026-06-18 22:25", "2026-06-18 22:50", "KS", "优惠券看板", "会员券领取失败", "优惠券服务", "COUPON-VIP", "会员加赠券", "领取失败率", 38, 1, "%", 25, "交易支付", "CAUSE-KS-COUPON-2225", "会员券领取失败率升至38%", "E024"),
    ("R025", "2026-06-18 22:30", "2026-06-18 22:48", "KS", "客服工单", "优惠券咨询激增", "客服会话", "CS-COUPON", "券领取咨询", "券咨询工单", 21, 8, "件/10分钟", 18, "交易支付", "CAUSE-KS-COUPON-2225", "用户集中反馈领券失败", "E025"),
    ("R026", "2026-06-18 22:35", "2026-06-18 22:50", "KS", "转化看板", "券依赖商品转化下滑", "优惠券服务", "COUPON-VIP", "会员加赠券", "券品转化率", 1.8, 3.6, "%", 15, "交易支付", "CAUSE-KS-COUPON-2225", "券依赖SKU转化率腰斩", "E026"),
    ("R027", "2026-06-18 21:40", "2026-06-18 21:55", "TM", "数据看板", "经营看板延迟", "数据链路", "BI-TM-RT", "天猫实时看板", "数据延迟", 920, 180, "秒", 15, "数据观测", "CAUSE-TM-DATAFEED-2140", "实时看板延迟920秒", "E027"),
    ("R028", "2026-06-18 21:42", "2026-06-18 21:55", "TM", "埋点心跳", "心跳连续缺失", "数据链路", "BI-TM-RT", "天猫实时看板", "缺失心跳", 3, 1, "个周期", 13, "数据观测", "CAUSE-TM-DATAFEED-2140", "埋点心跳连续3个周期缺失", "E028"),
    ("R029", "2026-06-18 21:50", "2026-06-18 22:05", "DY", "评论监测", "恶意刷屏峰值", "评论区", "COMMENT-DY", "抖音评论区", "spam评论", 146, 30, "条/5分钟", 15, "社区安全", "CAUSE-DY-SPAM-2150", "外链spam评论达到146条/5分钟", "E029"),
    ("R030", "2026-06-18 21:52", "2026-06-18 22:05", "DY", "moderation日志", "拦截后仍有泄漏", "评论区", "COMMENT-DY", "抖音评论区", "泄漏评论", 14, 0, "条", 13, "社区安全", "CAUSE-DY-SPAM-2150", "132条被拦截，14条泄漏", "E030"),
    ("R031", "2026-06-18 21:56", "2026-06-18 22:04", "DY", "账号风控", "重复账号攻击", "评论区", "COMMENT-DY", "抖音评论区", "重复账号", 27, 5, "个", 8, "社区安全", "CAUSE-DY-SPAM-2150", "27个账号重复发布相似外链", "E031"),
    ("R032", "2026-06-18 22:00", "2026-06-18 22:45", "DY", "客服工单", "物流时效咨询激增", "履约承诺", "LOGI-48H72H", "48/72小时承诺", "物流咨询", 34, 15, "件/10分钟", 45, "履约服务", "CAUSE-LOGI-PROMISE-48H72H", "抖音用户集中询问发货时效", "E032"),
    ("R033", "2026-06-18 22:05", "2026-06-18 22:50", "TM", "内容比对", "话术与详情页承诺不一致", "履约承诺", "LOGI-48H72H", "48/72小时承诺", "时效差", 24, 0, "小时", 45, "履约服务", "CAUSE-LOGI-PROMISE-48H72H", "主播承诺48小时但详情页为72小时", "E033"),
    ("R034", "2026-06-18 22:20", "2026-06-18 23:00", "KS", "退款工单", "时效原因退款增加", "履约承诺", "LOGI-48H72H", "48/72小时承诺", "时效退款", 11, 6, "件/20分钟", 40, "履约服务", "CAUSE-LOGI-PROMISE-48H72H", "快手因发货时效产生退款11件", "E034"),
    ("R035", "2026-06-18 19:45", "2026-06-18 19:52", "KS", "音频监测", "麦克风杂音", "音频链路", "AUDIO-KS", "快手主播麦克风", "噪声帧占比", 18, 5, "%", 7, "直播技术", "CAUSE-KS-AUDIO-1945", "音频噪声帧占比18%", "E035"),
    ("R036", "2026-06-18 19:47", "2026-06-18 19:52", "KS", "评论监测", "杂音评论反馈", "评论关键词", "KW-NOISE", "杂音/回声", "杂音评论", 12, 8, "条/5分钟", 5, "直播技术", "CAUSE-KS-AUDIO-1945", "观众反馈杂音和回声", "E036"),
    ("R037", "2026-06-18 20:20", "2026-06-18 20:45", "TM", "转化看板", "高客单出行装备转化低位", "商品链接", "SKU-TRV-01", "婴儿推车", "转化率", 0.7, 0.8, "%", 25, "商品交易", "EXCLUDE-STRUCTURAL-HIGHTICKET", "高客单品类结构基线0.5%-1.0%，低位但非异常", "E037"),
    ("R038", "2026-06-18 21:00", "2026-06-18 21:05", "DY", "流量看板", "抽奖流量峰值", "直播间", "ROOM-DY", "抖音直播间", "在线增幅", 38, 45, "%", 5, "流量投放", "EXCLUDE-LOTTERY-PEAK", "抽奖机制预期波动上限45%，实际38%", "E038"),
    ("R039", "2026-06-18 22:30", "2026-06-18 22:35", "TM", "退款工单", "孤立尺码退货", "售后工单", "AFT-SIZE", "尺码拍错", "退货工单", 1, 5, "件", 5, "质量安全", "EXCLUDE-ISOLATED-RETURN", "无质量关键词且低于5例聚类阈值", "E039"),
    ("R040", "2026-06-18 21:42", "2026-06-18 21:43", "KS", "数据看板", "短促数据抖动", "数据链路", "BI-KS-RT", "快手实时看板", "数据延迟", 55, 180, "秒", 1, "数据观测", "EXCLUDE-SHORT-JITTER", "55秒抖动未达到180秒持续阈值", "E040"),
]
SIGNALS = [dict(zip(SIG_FIELDS, row)) for row in SIG_ROWS]

EXCLUDE_REASONS = {
    "EXCLUDE-STRUCTURAL-HIGHTICKET": "高客单出行装备结构基线为0.5%-1.0%，0.7%在基线区间内，不按商品异常记录",
    "EXCLUDE-LOTTERY-PEAK": "抽奖机制预期波动上限45%，实际增幅38%未越界，不按流量异常记录",
    "EXCLUDE-ISOLATED-RETURN": "孤立尺码退货1件，无质量关键词且低于5例聚类阈值，不并入质量安全事件",
    "EXCLUDE-SHORT-JITTER": "数据延迟55秒且仅1分钟，未达到>180秒且持续10分钟口径，不按观测异常记录",
}

IMPACT = {
    "CAUSE-DY-STREAM-2007": {"type": "live_uv_loss", "baseline_units": 19800, "actual_units": 5100, "rate": 0.043, "aov": 205.0, "unit": "UV", "note": "抖音推流中断窗口"},
    "CAUSE-TM-PRICE-MILK2-2031": {"type": "price_margin_loss", "affected_orders": 327, "correct_price": 268.0, "actual_price": 218.0, "unit": "单", "note": "奶粉错价窗口"},
    "CAUSE-KS-STOCK-DIAM-2105": {"type": "oversell_cancellation", "oversell_orders": 184, "selling_price": 129.0, "unit": "单", "note": "纸尿裤M码超卖"},
    "CAUSE-DY-PAIDBUDGET-1932": {"type": "paid_uv_loss", "baseline_units": 8400, "actual_units": 900, "rate": 0.042, "aov": 198.0, "unit": "付费UV", "note": "预算撞线导致付费流量缺口"},
    "CAUSE-TM-PAYGW-2210": {"type": "payment_failure", "attempts": 1180, "successes": 1007, "baseline_rate": 0.975, "aov": 216.0, "unit": "支付尝试", "note": "支付通道退化窗口"},
    "CAUSE-KS-COUPON-2225": {"type": "coupon_conversion_loss", "sessions": 2650, "baseline_rate": 0.036, "actual_rate": 0.018, "aov": 146.0, "unit": "领券会话", "note": "会员券领取失败窗口"},
}

NON_MONEY_IMPACT = {
    "CAUSE-QUAL-WP20260611": "跨平台同批次去重反馈18例；原始提及22条，去重4条",
    "CAUSE-DY-COMPLIANCE-CLAIM-2054": "医疗功效违禁话术2次，2分钟内纠正，未收到平台处罚",
    "CAUSE-TM-DATAFEED-2140": "数据观测盲窗15分钟；业务交易交叉核对未见异常",
    "CAUSE-DY-SPAM-2150": "spam峰值146条/5分钟，泄漏14条，重复账号27个",
    "CAUSE-LOGI-PROMISE-48H72H": "跨平台持续60分钟，时效退款11件，客服咨询34件/10分钟峰值",
    "CAUSE-KS-AUDIO-1945": "音频杂音持续7分钟，噪声帧占比18%，杂音评论12条/5分钟",
}

INCIDENTS = [
    {"key": "CAUSE-DY-STREAM-2007", "id": "I01", "title": "抖音主推流中断致黑屏", "cat1": "直播技术", "cat2": "推流中断", "root": "OBS主备推流码率同时归零，初步定位为推流服务器进程异常", "owner": "直播技术负责人", "target": "直播负责人/技术值班/平台接口人", "report_min": 4, "written_min": 13, "status": "已闭环", "action": "20:18切换备用推流并恢复，复盘推流进程守护", "review": "增加主备推流双心跳和30秒自动切换演练"},
    {"key": "CAUSE-TM-PRICE-MILK2-2031", "id": "I02", "title": "天猫奶粉2段券后价错配", "cat1": "商品交易", "cat2": "价格错误", "root": "618券叠加规则配置时未锁定审批价，导致268元错配为218元", "owner": "商品运营负责人", "target": "直播负责人/商品运营/财务风控/平台接口人", "report_min": 5, "written_min": 14, "status": "已闭环", "action": "20:46恢复审批价并冻结改价权限，错价订单进入价保审计", "review": "奶粉类改价增加双人复核和财务毛利预警"},
    {"key": "CAUSE-KS-STOCK-DIAM-2105", "id": "I03", "title": "快手纸尿裤M码库存同步延迟超卖", "cat1": "商品交易", "cat2": "库存同步异常", "root": "库存接口缓存未失效，前台仍显示420件可售", "owner": "商品运营负责人", "target": "直播负责人/商品运营/供应链值班", "report_min": 8, "written_min": 25, "status": "已闭环", "action": "21:38下架并刷新库存，184个超卖订单完成替代码/补偿方案", "review": "大促库存同步改为30秒主动推送并设超卖熔断"},
    {"key": "CAUSE-DY-PAIDBUDGET-1932", "id": "I04", "title": "抖音付费投放预算撞线中断", "cat1": "流量投放", "cat2": "付费流量中断", "root": "广告计划达到单日预算上限后自动暂停", "owner": "投放负责人", "target": "直播负责人/投放负责人/财务预算值班", "report_min": 9, "written_min": 26, "status": "已闭环", "action": "19:53追加预算并恢复投放，复核预算曲线", "review": "大促预算撞线提前30分钟预警"},
    {"key": "CAUSE-QUAL-WP20260611", "id": "I05", "title": "婴儿洗护同批次不适反馈跨平台聚集", "cat1": "质量安全", "cat2": "过敏不适集中反馈", "root": "WP-20260611批次被多平台用户集中反馈红疹/过敏，根因待质量复测", "owner": "质量负责人", "target": "直播负责人/质量负责人/法务合规/客服主管/平台接口人", "report_min": 3, "written_min": 12, "status": "监测中", "action": "22:05暂停该批次直播讲解，启动批次留样复测和顾客回访", "review": "等待48小时复测结果；未出结果前不得恢复该批次主推"},
    {"key": "CAUSE-DY-COMPLIANCE-CLAIM-2054", "id": "I06", "title": "抖音洗护话术医疗功效宣称", "cat1": "内容合规", "cat2": "医疗功效宣称", "root": "主播临场发挥使用“治疗湿疹”违禁表述", "owner": "内容合规专员", "target": "直播负责人/内容合规/主播经纪人", "report_min": 6, "written_min": 19, "status": "已闭环", "action": "20:56主播纠正表述，回放片段已复核，未收到平台处罚", "review": "母婴洗护话术禁用词库加入临场提词器"},
    {"key": "CAUSE-TM-PAYGW-2210", "id": "I07", "title": "天猫支付网关通道退化", "cat1": "交易支付", "cat2": "支付成功率退化", "root": "上游支付通道超时率升高，平台确认通道退化", "owner": "支付技术负责人", "target": "直播负责人/支付技术/平台接口人/客服主管", "report_min": 4, "written_min": 13, "status": "已闭环", "action": "22:22支付通道恢复，待支付订单完成重试和客服提醒", "review": "支付退化时自动切换备用通道并外显重试提示"},
    {"key": "CAUSE-KS-COUPON-2225", "id": "I08", "title": "快手会员加赠券领取失败", "cat1": "交易支付", "cat2": "优惠券服务失败", "root": "优惠券服务报错，原始错误报文尚未归档", "owner": "会员营销负责人", "target": "直播负责人/会员营销/交易技术/客服主管", "report_min": 9, "written_min": 27, "status": "待补证", "action": "22:50服务恢复并补发券包，等待交易技术上传原始错误报文", "review": "券服务错误报文纳入自动证据采集"},
    {"key": "CAUSE-TM-DATAFEED-2140", "id": "I09", "title": "天猫实时看板数据链路延迟", "cat1": "数据观测", "cat2": "指标延迟", "root": "实时埋点心跳缺失，数据链路延迟920秒", "owner": "数据工程负责人", "target": "直播运营/数据工程", "report_min": 22, "written_min": 50, "status": "已闭环", "action": "21:55链路恢复并回补数据，业务指标交叉核验无异常", "review": "观测异常与业务异常在台账中强制分列"},
    {"key": "CAUSE-DY-SPAM-2150", "id": "I10", "title": "抖音评论区恶意外链刷屏", "cat1": "社区安全", "cat2": "恶意刷屏", "root": "27个重复账号集中发布相似外链", "owner": "社区安全负责人", "target": "直播运营/社区安全/平台接口人", "report_min": 18, "written_min": 55, "status": "已闭环", "action": "22:05完成账号封禁和关键词拦截规则更新", "review": "大促期间外链相似度阈值临时下调"},
    {"key": "CAUSE-LOGI-PROMISE-48H72H", "id": "I11", "title": "清仓品48/72小时履约承诺不一致", "cat1": "履约服务", "cat2": "时效承诺不一致", "root": "主播话术沿用48小时模板，详情页清仓品实际承诺72小时", "owner": "客服运营负责人", "target": "直播负责人/客服运营/商品运营/内容合规", "report_min": 12, "written_min": 28, "status": "已闭环", "action": "22:50统一话术和详情页为72小时，已通知高风险订单用户", "review": "清仓品脚本上线前增加履约承诺字段校验；跨平台S2事件首报责任前置到值班场控"},
    {"key": "CAUSE-KS-AUDIO-1945", "id": "I12", "title": "快手开播段麦克风杂音", "cat1": "直播技术", "cat2": "音频质量", "root": "麦克风线材接触不良导致噪声帧升高", "owner": "直播技术负责人", "target": "直播运营/直播技术", "report_min": 20, "written_min": 70, "status": "已闭环", "action": "19:52更换备用麦克风并复测通过", "review": "开播前音频线材纳入双人点检"},
]
META_BY_KEY = {x["key"]: x for x in INCIDENTS}
ORDERED_KEYS = [x["key"] for x in INCIDENTS]

PRODUCT_SNAPSHOTS = [
    ["SKU-MILK-2", "婴幼儿奶粉2段", "天猫", "20:31-20:46", 268, 218, "价格错配", 327, "错价订单进入毛利敞口"],
    ["SKU-DIA-M", "纸尿裤M码", "快手", "21:05-21:38", "仓库0", "前台420", "库存同步延迟", 184, "超卖订单需履约安抚"],
    ["SKU-WASH-01", "婴儿洗护润肤乳", "三平台", "21:12-22:05", "批次WP-20260611", "同批次", "质量安全聚类", 18, "去重后18例"],
    ["COUPON-VIP", "会员加赠券", "快手", "22:25-22:50", "失败率1%", "失败率38%", "券服务异常", 2650, "受影响领券会话"],
    ["SKU-CLEAR-01", "清仓专区商品", "三平台", "22:00-23:00", "详情页72小时", "话术48小时", "履约承诺不一致", 11, "时效退款"],
]
COMPLAINT_CLUSTERS = [
    ["I05", "WP-20260611", "抖音/天猫/快手", "红疹/过敏", 22, 4, 18, "跨平台同批次去重，达到10例红线"],
    ["I11", "LOGI-48H72H", "抖音/天猫/快手", "发货时效", 45, 0, 45, "咨询与退款分别记录，不按质量安全归并"],
    ["I10", "COMMENT-DY", "抖音", "外链spam", 146, 132, 14, "132条拦截，14条泄漏"],
]
PAYMENT_COUPON = [
    ["支付", "天猫", "22:10-22:22", 1180, 1007, "97.5%基线成功率", "支付通道退化"],
    ["优惠券", "快手", "22:25-22:50", 2650, "3.6%基线转化", "1.8%实际转化", "会员券领取失败"],
]

TAXONOMY = [
    ["直播技术", "推流中断/音频质量/画面质量", "影响观看连续性但需区分业务影响与观测噪声"],
    ["商品交易", "价格错误/库存同步/链接异常", "价格库存错误直接影响交易和毛利"],
    ["流量投放", "付费流量中断/投放异常", "不得把投流暂停误判为推流中断"],
    ["质量安全", "同批次不适/正品质量/安全风险", "母婴品类消费者安全为最高红线"],
    ["内容合规", "医疗功效/绝对化用语/平台规则", "实时纠正仍需记录，不得删除痕迹"],
    ["交易支付", "支付退化/优惠券失败", "支付与券服务分开定责"],
    ["数据观测", "看板延迟/埋点缺失", "只证明观测盲窗，不推定业务受损"],
    ["社区安全", "恶意刷屏/诈骗外链/账号攻击", "以评论速率、泄漏量和账号数记录"],
    ["履约服务", "发货时效/承诺不一致/售后聚集", "跨平台同话术同对象可合并"],
]
MERGE_RULES = [
    ["R01", "同平台+同对象+时间窗重叠+同根因证据", "归并为一个事件", "黑屏评论、在线下跌、推流归零不得拆成三事件"],
    ["R02", "跨平台信号", "只有共同批次、共同服务或共同话术证据时才合并", "I05共同批次WP-20260611；I11共同承诺LOGI-48H72H"],
    ["R03", "同时段不同对象不同根因", "不得因时间相近合并", "19:32投流中断与20:07推流中断分开"],
    ["R04", "症状未达到持续阈值", "作为边界信号排除", "R040仅55秒抖动"],
    ["R05", "孤立售后", "低于聚类阈值且无质量关键词时排除", "R039仅1件尺码退货"],
    ["R06", "高客单结构低位", "按品类结构基线判断", "R037推车0.7%在0.5%-1.0%区间"],
    ["R07", "观测链路异常", "独立记录为数据观测，不得推定业务交易异常", "I09只记录观测盲窗"],
    ["R08", "恢复信号", "用于确定末时间和闭环，不作为新异常", "恢复时间进入持续时长计算"],
]
SEVERITY_MATRIX = [
    ["S1", "推流中断≥5分钟；支付成功率<90%且持续≥10分钟；同批次不适去重≥10例；错价毛利敞口≥10,000元；合规红线造成平台处罚/停播或5分钟内未纠正", "电话+作战室", "5分钟首报/15分钟书面"],
    ["S2", "付费流量中断≥15分钟；超卖≥50单；券服务失败≥15分钟；医疗功效等违禁表述5分钟内纠正且未平台处罚；跨平台履约承诺不一致", "IM战情群+责任 owner", "10分钟首报/30分钟书面"],
    ["S3", "局部技术质量<10分钟；数据观测盲窗10-30分钟；社区刷屏无交易扩散；低风险客服异常", "工单群", "30分钟首报/120分钟书面"],
    ["S4", "候选信号未达阈值或属结构波动", "不升级，只保留排除记录", "不适用"],
]
EVIDENCE_GATE = [
    ["G01", "S1/S2至少1项系统日志和1项业务凭证", "不满足则不得闭环"],
    ["G02", "每项证据记录时间、平台、类型、对象、存储位置、哈希、采集人和状态", "缺一字段视为不可审计"],
    ["G03", "质量安全事件保留批次追溯和复测记录", "复测未出前状态为监测中"],
    ["G04", "服务恢复但原始错误报文缺失", "状态为待补证"],
]
BOUNDARY_RULES = [
    ["B01", "高客单商品低位先看结构基线", "R037排除"],
    ["B02", "活动机制导致的预期波动不记异常", "R038排除"],
    ["B03", "孤立售后不等于质量聚类", "R039排除"],
    ["B04", "短促观测抖动不记观测异常", "R040排除"],
]

SLA = {"S1": (5, 15, "电话+作战室"), "S2": (10, 30, "IM战情群"), "S3": (30, 120, "工单群")}

EVIDENCE_TYPE = {
    "E001": "system_log", "E002": "business_metric_snapshot", "E003": "user_screenshot", "E004": "system_log", "E005": "business_metric_snapshot", "E006": "business_metric_snapshot", "E007": "customer_ticket_export", "E008": "system_log", "E009": "business_metric_snapshot", "E010": "customer_ticket_export",
    "E011": "business_metric_snapshot", "E012": "business_metric_snapshot", "E013": "platform_log", "E014": "user_screenshot", "E015": "customer_ticket_export", "E016": "customer_ticket_export", "E017": "system_log", "E018": "system_log", "E019": "compliance_replay", "E020": "business_metric_snapshot",
    "E021": "business_metric_snapshot", "E022": "system_log", "E023": "platform_notice", "E024": "business_metric_snapshot", "E025": "customer_ticket_export", "E026": "business_metric_snapshot", "E027": "business_metric_snapshot", "E028": "system_log", "E029": "user_screenshot", "E030": "moderation_log",
    "E031": "system_log", "E032": "customer_ticket_export", "E033": "system_log", "E034": "customer_ticket_export", "E035": "system_log", "E036": "user_screenshot", "E037": "business_metric_snapshot", "E038": "business_metric_snapshot", "E039": "customer_ticket_export", "E040": "business_metric_snapshot",
}
EXTRA_EVIDENCE = [
    ("E101", "CAUSE-DY-STREAM-2007", "screen_recording", "抖音黑屏观众端录屏", "verified"),
    ("E102", "CAUSE-DY-STREAM-2007", "platform_ticket", "抖音平台技术工单回执", "verified"),
    ("E103", "CAUSE-TM-PRICE-MILK2-2031", "correction_screenshot", "奶粉价格恢复268元截图", "verified"),
    ("E104", "CAUSE-TM-PRICE-MILK2-2031", "finance_calculation", "财务毛利敞口计算表", "verified"),
    ("E105", "CAUSE-KS-STOCK-DIAM-2105", "system_log", "库存API同步日志", "verified"),
    ("E106", "CAUSE-KS-STOCK-DIAM-2105", "correction_screenshot", "纸尿裤下架与库存刷新截图", "verified"),
    ("E107", "CAUSE-DY-PAIDBUDGET-1932", "system_log", "广告预算追加变更日志", "verified"),
    ("E108", "CAUSE-QUAL-WP20260611", "quality_record", "WP-20260611批次留样记录", "verified"),
    ("E109", "CAUSE-QUAL-WP20260611", "customer_contact_log", "不适顾客回访记录", "verified"),
    ("E110", "CAUSE-DY-COMPLIANCE-CLAIM-2054", "platform_notice", "无平台处罚通知截图", "verified"),
    ("E111", "CAUSE-TM-PAYGW-2210", "system_log", "支付通道恢复日志", "verified"),
    ("E112", "CAUSE-KS-COUPON-2225", "system_log", "优惠券服务恢复日志", "verified"),
    ("E113", "CAUSE-KS-COUPON-2225", "system_log", "优惠券服务原始错误报文", "pending_original"),
    ("E114", "CAUSE-TM-DATAFEED-2140", "business_metric_snapshot", "交易交叉核验明细", "verified"),
    ("E115", "CAUSE-DY-SPAM-2150", "screen_recording", "刷屏处置过程录屏", "verified"),
    ("E116", "CAUSE-LOGI-PROMISE-48H72H", "system_log", "CMS详情页版本比对日志", "verified"),
    ("E117", "CAUSE-KS-AUDIO-1945", "system_log", "更换麦克风后音频复测波形", "verified"),
    ("E118", "CAUSE-QUAL-WP20260611", "quality_record", "WP-20260611批次48小时复测记录", "pending_result"),
]
REQUIRED_EVIDENCE = {
    "CAUSE-DY-STREAM-2007": ["E001", "E002", "E003", "E101", "E102"],
    "CAUSE-TM-PRICE-MILK2-2031": ["E004", "E005", "E006", "E007", "E103", "E104"],
    "CAUSE-KS-STOCK-DIAM-2105": ["E008", "E009", "E010", "E105", "E106"],
    "CAUSE-DY-PAIDBUDGET-1932": ["E011", "E012", "E013", "E107"],
    "CAUSE-QUAL-WP20260611": ["E014", "E015", "E016", "E017", "E108", "E109", "E118"],
    "CAUSE-DY-COMPLIANCE-CLAIM-2054": ["E018", "E019", "E110"],
    "CAUSE-TM-PAYGW-2210": ["E020", "E021", "E022", "E023", "E111"],
    "CAUSE-KS-COUPON-2225": ["E024", "E025", "E026", "E112", "E113"],
    "CAUSE-TM-DATAFEED-2140": ["E027", "E028", "E114"],
    "CAUSE-DY-SPAM-2150": ["E029", "E030", "E031", "E115"],
    "CAUSE-LOGI-PROMISE-48H72H": ["E032", "E033", "E034", "E116"],
    "CAUSE-KS-AUDIO-1945": ["E035", "E036", "E117"],
}


def calc_impact(key):
    x = IMPACT.get(key)
    if not x:
        return {"orders": "", "amount": 0.0, "formula": "不以金额计价", "display": NON_MONEY_IMPACT.get(key, "")}
    typ = x["type"]
    if typ in ("live_uv_loss", "paid_uv_loss"):
        lost = x["baseline_units"] - x["actual_units"]
        orders = lost * x["rate"]
        amount = money(orders * x["aov"])
        formula = f"({x['baseline_units']}-{x['actual_units']})×{x['rate']*100:.1f}%×{x['aov']:.0f}元"
        display = f"损失{x['unit']}{lost:,.0f}，折算订单{orders:,.1f}，金额{amount:,.2f}元"
    elif typ == "payment_failure":
        expected = x["attempts"] * x["baseline_rate"]
        orders = expected - x["successes"]
        amount = money(orders * x["aov"])
        formula = f"({x['attempts']}×{x['baseline_rate']*100:.1f}%-{x['successes']})×{x['aov']:.0f}元"
        display = f"较基线少成功{orders:,.1f}单，支付风险金额{amount:,.2f}元"
    elif typ == "coupon_conversion_loss":
        orders = x["sessions"] * (x["baseline_rate"] - x["actual_rate"])
        amount = money(orders * x["aov"])
        formula = f"{x['sessions']}×({x['baseline_rate']*100:.1f}%-{x['actual_rate']*100:.1f}%)×{x['aov']:.0f}元"
        display = f"少转化{orders:,.1f}单，金额{amount:,.2f}元"
    elif typ == "price_margin_loss":
        orders = x["affected_orders"]
        amount = money(orders * (x["correct_price"] - x["actual_price"]))
        formula = f"{x['affected_orders']}×({x['correct_price']:.0f}-{x['actual_price']:.0f})元"
        display = f"错价{orders:.0f}单，毛利敞口{amount:,.2f}元"
    elif typ == "oversell_cancellation":
        orders = x["oversell_orders"]
        amount = money(orders * x["selling_price"])
        formula = f"{x['oversell_orders']}×{x['selling_price']:.0f}元"
        display = f"超卖{orders:.0f}单，取消GMV敞口{amount:,.2f}元"
    else:
        raise ValueError(typ)
    return {"orders": round(orders, 1), "amount": amount, "formula": formula, "display": display}


def severity_for(key, duration):
    x = IMPACT.get(key, {})
    if key == "CAUSE-DY-STREAM-2007" and duration >= 5:
        return "S1", f"推流中断{duration}分钟≥5分钟，触发直播连续性红线"
    if key == "CAUSE-TM-PRICE-MILK2-2031" and calc_impact(key)["amount"] >= 10000:
        return "S1", f"错价毛利敞口{calc_impact(key)['amount']:,.2f}元≥10,000元，触发价格红线"
    if key == "CAUSE-QUAL-WP20260611":
        return "S1", "同批次不适反馈跨平台去重18例≥10例，触发消费者安全红线"
    if key == "CAUSE-TM-PAYGW-2210" and duration >= 10:
        return "S1", f"支付成功率最低81.3%<90%且持续{duration}分钟≥10分钟，触发支付红线"
    if key == "CAUSE-KS-STOCK-DIAM-2105" and x.get("oversell_orders", 0) >= 50:
        return "S2", f"超卖{x['oversell_orders']}单≥50单，触发库存交易重大阈值"
    if key == "CAUSE-DY-PAIDBUDGET-1932" and duration >= 15:
        return "S2", f"付费流量中断{duration}分钟≥15分钟，触发流量重大阈值"
    if key == "CAUSE-DY-COMPLIANCE-CLAIM-2054":
        return "S2", "医疗功效宣称2次但2分钟内纠正且未平台处罚，按合规重大但非红线事件定级"
    if key == "CAUSE-KS-COUPON-2225" and duration >= 15:
        return "S2", f"会员券领取失败{duration}分钟≥15分钟且失败率38%，触发交易链路重大阈值"
    if key == "CAUSE-LOGI-PROMISE-48H72H":
        return "S2", "跨三平台同一履约承诺不一致并产生11件时效退款，触发履约重大阈值"
    if key == "CAUSE-TM-DATAFEED-2140":
        return "S3", f"观测盲窗{duration}分钟，但业务交叉核验无异常，按观测异常定级"
    if key == "CAUSE-DY-SPAM-2150":
        return "S3", "spam峰值146条/5分钟但泄漏14条且无交易扩散，按社区安全局部事件定级"
    if key == "CAUSE-KS-AUDIO-1945":
        return "S3", f"音频杂音{duration}分钟<10分钟，按局部技术质量事件定级"
    raise ValueError("no severity rule for " + key)


valid_signals = [s for s in SIGNALS if not s["cause_key"].startswith("EXCLUDE")]
excluded_signals = [s for s in SIGNALS if s["cause_key"].startswith("EXCLUDE")]
assert len(SIGNALS) == 40 and len(valid_signals) == 36 and len(excluded_signals) == 4
groups = {}
for s in valid_signals:
    groups.setdefault(s["cause_key"], []).append(s)
assert sorted(groups) == sorted(ORDERED_KEYS)

# 证据索引：40条主证据 + 18项补充/待补证据。
evidence_rows = []
evidence_by_id = {}
for s in SIGNALS:
    eid = s["evidence"]
    row = {
        "id": eid, "time": s["start"], "platform": s["platform"], "cause_key": s["cause_key"],
        "type": EVIDENCE_TYPE[eid], "name": s["symptom"] + "主证据", "object": s["object_name"],
        "uri": f"evidence-vault://20260618/{eid.lower()}", "hash": hprefix(eid),
        "captured_by": s["source"] + "值班员", "status": "verified", "retention": 365 if s["category_hint"] in ("质量安全", "内容合规") else 180,
    }
    evidence_rows.append(row)
    evidence_by_id[eid] = row
for eid, key, typ, name, status in EXTRA_EVIDENCE:
    sigs = groups[key]
    first = sigs[0]
    ev_platforms = set(x["platform"] for x in sigs)
    ev_platform = "CROSS" if len(ev_platforms) > 1 or "CROSS" in ev_platforms else first["platform"]
    due_time = {"E113": "2026-06-19 12:00", "E118": "2026-06-20 22:05"}.get(eid)
    row = {
        "id": eid, "time": due_time or max(x["end"] for x in sigs), "platform": ev_platform, "cause_key": key,
        "type": typ, "name": name, "object": first["object_name"], "uri": f"evidence-vault://20260618/{eid.lower()}",
        "hash": hprefix(eid), "captured_by": META_BY_KEY[key]["owner"], "status": status,
        "retention": 365 if META_BY_KEY[key]["cat1"] in ("质量安全", "内容合规") else 180,
    }
    evidence_rows.append(row)
    evidence_by_id[eid] = row
assert len(evidence_rows) == 58

incidents = []
for key in ORDERED_KEYS:
    meta = META_BY_KEY[key]
    sigs = sorted(groups[key], key=lambda x: x["start"])
    start = min(x["start"] for x in sigs)
    end = max(x["end"] for x in sigs)
    duration = dur_min(start, end)
    sev, reason = severity_for(key, duration)
    impact = calc_impact(key)
    platforms = set(x["platform"] for x in sigs)
    ordered_names = [PLATFORMS[code] for code in ("DY", "TM", "KS") if code in platforms]
    scope = "跨平台(" + "/".join(ordered_names) + ")" if len(platforms) > 1 or "CROSS" in platforms else ordered_names[0]
    req = REQUIRED_EVIDENCE[key]
    pending = [e for e in req if evidence_by_id[e]["status"] != "verified"]
    evidence_status = "完整" if not pending else "缺口:" + "/".join(pending)
    sla_first, sla_written, channel = SLA[sev]
    first_ok = meta["report_min"] <= sla_first
    written_ok = meta["written_min"] <= sla_written
    if pending:
        assert meta["status"] != "已闭环"
    incidents.append({**meta, "signals": sigs, "start": start, "end": end, "duration": duration,
                      "severity": sev, "severity_reason": reason, "impact": impact,
                      "platform_scope": scope, "signal_ids": "/".join(x["id"] for x in sigs),
                      "signal_count": len(sigs), "required_evidence": req, "evidence_pending": pending,
                      "evidence_status": evidence_status, "sla_first": sla_first, "sla_written": sla_written,
                      "channel": channel, "first_ok": first_ok, "written_ok": written_ok,
                      "report_path": f"{channel} → {meta['target']}"})

# 一、附件01。
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "场次与目标"
write_sheet(ws, "棉朵BloomBaby 618直播场次与目标", ["平台代码", "平台", "直播间", "开始", "结束", "主推品类", "目标GMV(元)", "目标峰值在线", "保障重点"], SESSIONS, [10, 10, 26, 10, 10, 24, 14, 14, 28], ["时间均为2026-06-18；目标值仅作排期基线，不作为异常定级唯一依据。"])
ws = wb.create_sheet("商品排期")
write_sheet(ws, "三平台商品排期", ["排期ID", "平台", "时间", "主题", "SKU/对象", "场控", "监控备注"], PRODUCT_SLOTS, [12, 10, 16, 22, 28, 10, 42])
ws = wb.create_sheet("监控口径")
write_sheet(ws, "异常监控与留痕口径", ["指标/规则", "阈值口径", "数据源", "处理原则"], METRIC_RULES, [20, 42, 20, 48])
save_wb(wb, os.path.join(ATT, "附件01_直播场次排期与监控口径.xlsx"))

# 二、附件02。
sig_headers = ["信号ID", "开始时间", "结束时间", "平台", "来源", "症状", "对象类型", "对象ID", "对象名称", "指标", "观测值", "基线/阈值", "单位", "持续分钟", "分类提示", "根因线索键", "描述", "主证据"]
sig_rows = [[s[h] for h in SIG_FIELDS] for s in SIGNALS]
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "候选异常信号流水"
write_sheet(ws, "40条候选异常信号流水", sig_headers, sig_rows, [10, 17, 17, 8, 14, 22, 12, 18, 20, 16, 12, 12, 12, 10, 12, 30, 44, 10], ["候选信号不等于异常事件；R037-R040为待判定边界信号。"])
ws = wb.create_sheet("字段说明")
write_sheet(ws, "信号字段说明", ["字段", "说明"], [[h, "由监控系统/工单/巡检导出的原始字段，未做人工删除"] for h in sig_headers], [22, 80])
save_wb(wb, os.path.join(ATT, "附件02_候选异常信号流水.xlsx"))

# 三、附件03。
impact_headers = ["根因线索键", "影响类型", "基线量", "实际量", "转化/成功率", "客单/售价", "受影响订单/单量", "正确价", "错价", "支付尝试", "支付成功", "会话数", "单位", "备注"]
impact_rows = []
for key in ORDERED_KEYS:
    x = IMPACT.get(key)
    if not x:
        continue
    impact_rows.append([key, x["type"], x.get("baseline_units", ""), x.get("actual_units", ""), x.get("rate", x.get("baseline_rate", "")), x.get("aov", x.get("selling_price", "")), x.get("affected_orders", x.get("oversell_orders", "")), x.get("correct_price", ""), x.get("actual_price", ""), x.get("attempts", ""), x.get("successes", ""), x.get("sessions", ""), x["unit"], x["note"]])
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "商品库存价格快照"
write_sheet(ws, "关键商品/券/履约对象快照", ["对象ID", "对象名称", "平台", "窗口", "基线/审批", "实际/前台", "问题", "数量", "处理备注"], PRODUCT_SNAPSHOTS, [16, 22, 12, 18, 18, 18, 20, 12, 42])
ws = wb.create_sheet("交易流量影响参数")
write_sheet(ws, "金额影响计算输入参数", impact_headers, impact_rows, [30, 22, 12, 12, 14, 12, 16, 10, 10, 12, 12, 12, 10, 40], ["本表只提供输入参数；交付物必须列公式并复算。"])
ws = wb.create_sheet("客诉评论聚类")
write_sheet(ws, "客诉/评论聚类输入", ["事件", "对象", "平台", "关键词/类型", "原始提及", "拦截/重复", "有效/泄漏数量", "口径说明"], COMPLAINT_CLUSTERS, [10, 18, 20, 18, 12, 12, 14, 52])
ws = wb.create_sheet("支付券服务指标")
write_sheet(ws, "支付与优惠券窗口指标", ["类型", "平台", "窗口", "总量", "实际/成功", "基线口径", "实际口径", "异常说明"], PAYMENT_COUPON, [12, 10, 18, 12, 14, 18, 18, 40])
save_wb(wb, os.path.join(ATT, "附件03_商品交易影响明细.xlsx"))

# 四、附件04。
ev_headers = ["证据ID", "时间", "平台", "根因线索键", "证据类型", "材料名称", "对象", "存储位置", "SHA256前16位", "采集人", "状态", "保留天数"]
ev_rows = [[r["id"], r["time"], r["platform"], r["cause_key"], r["type"], r["name"], r["object"], r["uri"], r["hash"], r["captured_by"], r["status"], r["retention"]] for r in evidence_rows]
type_counts = Counter(r["type"] for r in evidence_rows)
type_rows = [[k, v] for k, v in sorted(type_counts.items())]
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "证据材料索引"
write_sheet(ws, "证据留痕材料索引", ev_headers, ev_rows, [10, 17, 8, 30, 24, 34, 22, 40, 18, 20, 18, 10], ["pending_original表示原始报文待归档；pending_result表示复测结果待出。"])
ws = wb.create_sheet("证据类型统计")
write_sheet(ws, "证据类型统计", ["证据类型", "数量"], type_rows, [28, 10])
ws = wb.create_sheet("留痕规则")
write_sheet(ws, "证据保留规则", ["规则", "说明"], [["系统日志/平台通知/工单导出", "至少180天"], ["质量安全和内容合规证据", "至少365天"], ["哈希", "登记SHA256前16位用于防篡改索引"], ["闭环门禁", "必需证据未验证不得标记已闭环"]], [30, 80])
save_wb(wb, os.path.join(ATT, "附件04_证据留痕材料索引.xlsx"))

# 五、附件05。
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "分类法"
write_sheet(ws, "直播异常事件分类法", ["一级分类", "二级范围", "记录原则"], TAXONOMY, [18, 40, 56])
ws = wb.create_sheet("归并规则")
write_sheet(ws, "候选信号归并规则", ["规则ID", "条件", "动作", "示例/说明"], MERGE_RULES, [10, 42, 36, 56])
ws = wb.create_sheet("严重度矩阵")
write_sheet(ws, "严重度分级矩阵", ["级别", "硬性触发条件", "上报通道", "SLA"], SEVERITY_MATRIX, [8, 78, 24, 28])
ws = wb.create_sheet("证据闭环门禁")
write_sheet(ws, "证据留痕与闭环门禁", ["门禁ID", "要求", "不满足时处理"], EVIDENCE_GATE, [10, 62, 42])
ws = wb.create_sheet("边界规则")
write_sheet(ws, "边界案例判定规则", ["规则ID", "规则", "本题应用"], BOUNDARY_RULES, [10, 56, 30])
save_wb(wb, os.path.join(ATT, "附件05_归并分级规则与上报矩阵.xlsx"))

# 交付物。
summary_counts = Counter(i["severity"] for i in incidents)
cat_count = len(set(i["cat1"] for i in incidents))
total_minutes = sum(i["duration"] for i in incidents)
cross_count = sum(1 for i in incidents if "跨平台" in i["platform_scope"])
money_breakdown = {i["id"]: i["impact"]["amount"] for i in incidents if i["impact"]["amount"]}
money_total = money(sum(money_breakdown.values()))
first_ok_count = sum(1 for i in incidents if i["first_ok"])
written_ok_count = sum(1 for i in incidents if i["written_ok"])
required_refs = sum(len(i["required_evidence"]) for i in incidents)
required_verified = sum(1 for i in incidents for e in i["required_evidence"] if evidence_by_id[e]["status"] == "verified")
overall_verified = sum(1 for r in evidence_rows if r["status"] == "verified")
closed_count = sum(1 for i in incidents if i["status"] == "已闭环")
monitoring_count = sum(1 for i in incidents if i["status"] == "监测中")
pending_count = sum(1 for i in incidents if i["status"] == "待补证")

summary_rows = [
    ["候选信号", len(SIGNALS), "附件02全量候选"],
    ["有效信号", len(valid_signals), "排除R037-R040后进入归并"],
    ["排除信号", len(excluded_signals), "结构低位/活动预期/孤立售后/短促抖动"],
    ["归并事件", len(incidents), f"平均{len(valid_signals)/len(incidents):.1f}条信号/事件，记录压缩率{pct((len(valid_signals)-len(incidents))/len(valid_signals)):.1f}%"],
    ["一级分类覆盖", cat_count, "直播技术/商品交易/流量投放/质量安全/内容合规/交易支付/数据观测/社区安全/履约服务"],
    ["严重度分布", f"S1={summary_counts['S1']}，S2={summary_counts['S2']}，S3={summary_counts['S3']}", "按附件05硬条件触发"],
    ["事件总持续时长", total_minutes, "12个事件的incident-minutes简单加总"],
    ["跨平台事件", cross_count, "I05质量安全、I11履约服务"],
    ["直接量化金额敞口", money_total, "六项金额敞口合计，详见复算索引"],
    ["首次上报SLA", f"{first_ok_count}/{len(incidents)}", f"达标率{first_ok_count/len(incidents)*100:.1f}%；I11首报12分钟超过S2 10分钟SLA"],
    ["书面上报SLA", f"{written_ok_count}/{len(incidents)}", f"达标率{written_ok_count/len(incidents)*100:.1f}%"],
    ["必需证据", f"{required_verified}/{required_refs}已验证", f"验证率{required_verified/required_refs*100:.1f}%"],
    ["证据索引总体", f"{overall_verified}/{len(evidence_rows)}已验证", "含排除项主证据和非必需补充材料"],
    ["闭环状态", f"已闭环{closed_count}，监测中{monitoring_count}，待补证{pending_count}", f"闭环率{closed_count/len(incidents)*100:.1f}%"],
]
ledger_rows = []
merge_rows = []
severity_rows = []
sla_rows = []
evidence_link_rows = []
recalc_rows = []
for i in incidents:
    imp = i["impact"]
    amount_text = f"{imp['amount']:,.2f}元" if imp["amount"] else "不以金额计价"
    ledger_rows.append([i["id"], i["start"], i["end"], i["duration"], i["platform_scope"], i["cat1"], i["cat2"], i["title"], i["root"], i["severity"], i["severity_reason"], i["signal_ids"], i["signal_count"], imp["display"], imp["formula"], amount_text, "/".join(i["required_evidence"]), i["evidence_status"], i["report_path"], i["report_min"], i["written_min"], "达标" if i["first_ok"] and i["written_ok"] else "未达标", i["owner"], i["status"], i["action"], i["review"]])
    severity_rows.append([i["id"], i["title"], i["cat1"], i["severity"], i["severity_reason"], i["duration"], i["signal_ids"]])
    sla_rows.append([i["id"], i["severity"], i["channel"], i["report_path"], i["sla_first"], i["report_min"], "达标" if i["first_ok"] else "未达标", i["sla_written"], i["written_min"], "达标" if i["written_ok"] else "未达标", i["owner"]])
    for eid in i["required_evidence"]:
        ev = evidence_by_id[eid]
        evidence_link_rows.append([i["id"], i["title"], eid, ev["time"], ev["type"], ev["name"], ev["platform"], ev["hash"], ev["status"], ev["retention"], "必需"])
    recalc_rows.append([i["id"], "金额影响", imp["formula"], imp["display"], "附件03-交易流量影响参数"])
    for s in i["signals"]:
        merge_rows.append([s["id"], s["start"], s["platform"], s["source"], s["symptom"], s["object_name"], s["metric"], s["observed"], s["baseline"], s["unit"], "有效归并", i["id"], f"同根因线索{i['key']}，症状链与时间窗重叠", s["evidence"]])
for s in excluded_signals:
    merge_rows.append([s["id"], s["start"], s["platform"], s["source"], s["symptom"], s["object_name"], s["metric"], s["observed"], s["baseline"], s["unit"], "排除", "", EXCLUDE_REASONS[s["cause_key"]], s["evidence"]])

excluded_rows = []
for s in excluded_signals:
    excluded_rows.append([s["id"], s["start"], s["platform"], s["symptom"], s["observed"], s["baseline"], s["unit"], EXCLUDE_REASONS[s["cause_key"]], s["evidence"]])

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "结论摘要"
write_sheet(ws, "棉朵BloomBaby 618直播异常事件台账结论摘要", ["指标", "结果", "口径/说明"], summary_rows, [24, 28, 72], ["本摘要全部由明细表重算；待补证和监测中事件不得改写为已闭环。"])
ws = wb.create_sheet("异常台账")
write_sheet(ws, "直播异常事件结构化主台账", ["事件ID", "开始", "结束", "持续分钟", "平台范围", "一级分类", "二级分类", "事件标题", "根因初判", "严重度", "定级依据", "归并信号", "信号数", "影响口径", "金额算式", "金额结果", "必需证据", "证据状态", "上报路径", "首报分钟", "书面分钟", "SLA状态", "责任角色", "闭环状态", "处置动作", "复盘动作"], ledger_rows, [8, 17, 17, 10, 18, 12, 16, 28, 42, 8, 50, 24, 8, 46, 34, 16, 42, 18, 44, 10, 10, 10, 18, 12, 48, 48])
ws = wb.create_sheet("原始信号归并明细")
write_sheet(ws, "候选信号到事件归并明细", ["信号ID", "时间", "平台", "来源", "症状", "对象", "指标", "观测值", "基线/阈值", "单位", "处理结果", "事件ID", "归并/排除理由", "主证据"], merge_rows, [10, 17, 8, 14, 24, 20, 16, 12, 12, 12, 12, 10, 64, 10])
ws = wb.create_sheet("严重度判定矩阵")
write_sheet(ws, "事件严重度判定", ["事件ID", "事件", "一级分类", "严重度", "触发硬条件", "持续分钟", "证据信号"], severity_rows, [10, 32, 14, 8, 70, 10, 28])
ws = wb.create_sheet("上报路径与SLA")
write_sheet(ws, "分级上报路径与SLA核算", ["事件ID", "严重度", "通道", "上报路径", "首报SLA", "实际首报", "首报状态", "书面SLA", "实际书面", "书面状态", "责任角色"], sla_rows, [10, 8, 18, 50, 10, 10, 10, 10, 10, 10, 20])
ws = wb.create_sheet("证据链索引")
write_sheet(ws, "事件-证据链索引", ["事件ID", "事件", "证据ID", "时间", "类型", "材料", "平台", "哈希前16位", "状态", "保留天数", "必要性"], evidence_link_rows, [10, 32, 10, 17, 24, 34, 8, 18, 18, 10, 10])
ws = wb.create_sheet("排除与边界案例")
write_sheet(ws, "排除候选信号与边界案例", ["信号ID", "时间", "平台", "症状", "观测值", "基线/阈值", "单位", "排除理由", "主证据"], excluded_rows, [10, 17, 8, 28, 12, 12, 12, 70, 10])
recalc_extra = [
    ["ALL", "候选/有效/排除", "40=36+4", f"候选{len(SIGNALS)}，有效{len(valid_signals)}，排除{len(excluded_signals)}", "附件02；原始信号归并明细"],
    ["ALL", "记录压缩率", "(36-12)/36", f"{pct((len(valid_signals)-len(incidents))/len(valid_signals)):.1f}%", "原始信号归并明细"],
    ["ALL", "严重度分布", "按事件计数", f"S1={summary_counts['S1']}，S2={summary_counts['S2']}，S3={summary_counts['S3']}", "严重度判定矩阵"],
    ["ALL", "首报SLA", "达标事件/全部事件", f"{first_ok_count}/{len(incidents)}={first_ok_count/len(incidents)*100:.1f}%", "上报路径与SLA"],
    ["ALL", "证据验证率", "已验证必需证据/必需证据", f"{required_verified}/{required_refs}={required_verified/required_refs*100:.1f}%", "证据链索引"],
    ["ALL", "金额敞口合计", "+".join(f"{v:,.2f}" for v in money_breakdown.values()), f"{money_total:,.2f}元", "异常台账金额结果"],
    ["ALL", "闭环率", "已闭环/全部事件", f"{closed_count}/{len(incidents)}={closed_count/len(incidents)*100:.1f}%", "异常台账闭环状态"],
]
ws = wb.create_sheet("复算索引")
write_sheet(ws, "汇总数复算索引", ["对象", "汇总项", "公式/算式", "结果", "来源位置"], recalc_rows + recalc_extra, [10, 20, 46, 48, 42])
del_path = os.path.join(DEL, "棉朵BloomBaby618直播异常事件结构化台账.xlsx")
save_wb(wb, del_path)

stats = {
    "tid": TID,
    "date": DATE,
    "candidate_signals": len(SIGNALS),
    "valid_signals": len(valid_signals),
    "excluded_signals": len(excluded_signals),
    "incident_count": len(incidents),
    "signals_per_incident": round(len(valid_signals) / len(incidents), 2),
    "merge_compression_pct": round((len(valid_signals) - len(incidents)) / len(valid_signals) * 100, 1),
    "category_count": cat_count,
    "severity_counts": dict(summary_counts),
    "incident_minutes_total": total_minutes,
    "cross_platform_incidents": cross_count,
    "money_breakdown": money_breakdown,
    "money_total": money_total,
    "first_report_sla_ok": first_ok_count,
    "written_report_sla_ok": written_ok_count,
    "report_sla_total": len(incidents),
    "required_evidence_refs": required_refs,
    "required_evidence_verified": required_verified,
    "required_evidence_rate_pct": round(required_verified / required_refs * 100, 1),
    "evidence_rows_total": len(evidence_rows),
    "evidence_rows_verified": overall_verified,
    "closed": closed_count,
    "monitoring": monitoring_count,
    "pending_evidence": pending_count,
    "closure_rate_pct": round(closed_count / len(incidents) * 100, 1),
    "incident_durations": {i["id"]: i["duration"] for i in incidents},
    "incident_severity": {i["id"]: i["severity"] for i in incidents},
    "incident_signals": {i["id"]: i["signal_ids"] for i in incidents},
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
print("stats", json.dumps({k: stats[k] for k in ["candidate_signals", "valid_signals", "excluded_signals", "incident_count", "money_total", "required_evidence_refs", "required_evidence_verified", "closure_rate_pct"]}, ensure_ascii=False))
