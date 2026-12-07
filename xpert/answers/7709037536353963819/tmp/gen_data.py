#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037536353963819 拉美新市场西语客服知识库冷启动首发。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037536353963819"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
FREEZE = date(2026, 1, 20)
PUBLISH_TARGET = date(2026, 2, 2)
FULL_TARGET = date(2026, 2, 16)
QUALITY_MIN = Decimal("88.0")
MINOR_MAX = 2
CRITICAL_MAX = 0
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def q1(x): return D(x).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"

# 条目主数据：id, 类目, 西语标题, 中文主题, 市场范围, 受众, 母版版本,
# 事实源状态, 合规状态, 品牌术语错误数, 渠道元数据缺失数
ENTRY_ROWS = [
 ("E-001","配送与履约","Tiempos de entrega en México y Chile","配送时效咨询","MX+CL","客户+客服",24,"已引用","通过",0,0),
 ("E-002","配送与履约","Rastreo de paquetes y estado logístico","物流轨迹查询","MX+CL","客户+客服",24,"已引用","通过",0,0),
 ("E-003","配送与履约","Cambio de dirección antes del despacho","发货前地址修改","MX+CL","客户+客服",23,"已引用","通过",0,0),
 ("E-004","配送与履约","Costo de envío y umbral de envío gratis","运费与免邮门槛","MX+CL","客户+客服",24,"已引用","通过",0,0),
 ("E-005","配送与履约","Recargo por zonas remotas","偏远地区附加费","MX+CL","客户+客服",24,"待补引用","通过",0,0),
 ("E-006","配送与履约","Paquete dañado durante el transporte","运输破损处理","MX+CL","客户+客服",23,"已引用","通过",0,0),
 ("E-007","配送与履约","Rechazo de entrega y paquete no entregado","拒收与未送达","MX+CL","客户+客服",24,"已引用","通过",0,0),
 ("E-008","退换与退款","Ventana de devolución para productos de bebé","母婴商品退货窗口","MX+CL","客户+客服",24,"已引用","通过",0,0),
 ("E-009","退换与退款","Tiempo de acreditación del reembolso","退款到账时间","MX+CL","客户+客服",24,"已引用","通过",0,0),
 ("E-010","退换与退款","Responsabilidad del costo de devolución","退换货运费承担","MX+CL","客户+客服",23,"已引用","通过",0,0),
 ("E-011","退换与退款","Cambio de talla de pañales BloomBaby","纸尿裤尺码换货","MX+CL","客户+客服",24,"已引用","通过",2,0),
 ("E-012","退换与退款","Devolución por defecto de calidad","质量问题退货","MX+CL","客户+客服",24,"已引用","通过",0,0),
 ("E-013","商品与安全","Declaraciones sobre piel sensible del bebé","婴儿敏感肌功效表述","MX+CL","客户+客服",24,"已引用","阻断",0,0),
 ("E-014","退换与退款","Reembolso al método de pago original","原路退款规则","MX+CL","客户+客服",24,"已引用","通过",0,2),
 ("E-015","支付与票据","Métodos de pago disponibles","可用支付方式","MX+CL","客户+客服",24,"已引用","通过",0,0),
 ("E-016","支付与票据","Pagos a meses sin intereses","免息分期规则","MX+CL","客户+客服",23,"已引用","通过",0,0),
 ("E-017","支付与票据","Factura electrónica en México","墨西哥电子发票","MX","客户+客服",24,"已引用","通过",0,0),
 ("E-018","支付与票据","Boleta y factura electrónica en Chile","智利票据开具","CL","客户+客服",24,"已引用","通过",0,0),
 ("E-019","支付与票据","Reintento después de un pago fallido","支付失败重试","MX+CL","客户+客服",23,"已引用","通过",0,0),
 ("E-020","支付与票据","Cupones aplicados en reembolsos parciales","部分退款优惠券抵扣","MX+CL","客户+客服",24,"待补引用","通过",1,0),
 ("E-021","账户与隐私","Inicio de sesión y verificación de teléfono","登录与手机验证","MX+CL","客户+客服",24,"已引用","通过",0,0),
 ("E-022","账户与隐私","Datos personales de menores y consentimiento","未成年人个人信息授权","MX+CL","客户+客服",24,"已引用","通过",0,0),
 ("E-023","账户与隐私","Fusión de cuentas duplicadas","重复账户合并","MX+CL","客户+客服",23,"已引用","通过",0,0),
 ("E-024","账户与隐私","Solicitud de eliminación de datos","个人数据删除请求","MX+CL","客户+客服",24,"已引用","通过",0,0),
 ("E-025","会员与权益","Consulta de puntos de membresía","会员积分查询","MX+CL","客户+客服",24,"已引用","通过",0,0),
 ("E-026","会员与权益","Aviso de cambios en beneficios de miembros","会员权益变更通知","MX+CL","客户+客服",24,"已引用","通过",0,1),
 ("E-027","商品与安全","Edad recomendada para productos de alimentación","喂养用品适用年龄","MX+CL","客户+客服",24,"已引用","通过",0,0),
 ("E-028","商品与安全","Lote del producto y trazabilidad","产品批号与溯源","MX+CL","客户+客服",24,"已引用","通过",0,0),
 ("E-029","商品与安全","Limpieza y desinfección de chupetes","安抚奶嘴清洁消毒","MX+CL","客户+客服",24,"已引用","通过",0,0),
 ("E-030","商品与安全","Lavado de textiles para bebé","婴儿纺织品洗涤","MX+CL","客户+客服",23,"已引用","通过",0,0),
 ("E-031","商品与安全","Contacto ante alerta de seguridad del producto","产品安全预警联系","MX+CL","客户+客服",24,"已引用","通过",3,0),
 ("E-032","售后与升级","Cobertura de garantía de productos","商品保修范围","MX+CL","客户+客服",24,"已引用","通过",0,0),
 ("E-033","售后与升级","Escalamiento de casos de posventa","售后工单升级","MX+CL","客户+客服",24,"已引用","通过",0,0),
 ("E-034","售后与升级","Revisión manual de pedidos de alto riesgo","高风险订单人工复核","MX+CL","内部客服",24,"待补引用","通过",0,0),
 ("E-035","服务与渠道","Horario de atención al cliente","客服服务时间","MX+CL","客户+客服",24,"已引用","通过",0,0),
 ("E-036","服务与渠道","Canales de contacto e idiomas disponibles","联系渠道与语言支持","MX+CL","客户+客服",24,"已引用","通过",0,0),
]
GATES = [
 ("G1","事实源完整","事实源状态=已引用"),
 ("G2","西语质量门槛","生效语言行质量分≥88.0、严重术语错误=0、轻微错误≤2且复审完成"),
 ("G3","本地合规适配","墨西哥/智利合规核验状态=通过"),
 ("G4","品牌与产品事实","品牌术语错误数=0"),
 ("G5","多语言版本对齐","生效语言目标版本=母版版本且翻译完成"),
 ("G6","渠道元数据完整","渠道元数据缺失数=0"),
]
DECISION_ORDER = ["首发准入","修复后准入","西语复审阻断","版本对齐阻断","合规暂缓"]
ACTION = {
 "首发准入":"纳入LATAM-ES-2026.01首发别名；按W0-W3灰度编排推进",
 "修复后准入":"补齐事实源、品牌术语或渠道元数据；复核通过后追加进入首发批次",
 "西语复审阻断":"退回西语双语复审；完成术语修复和再评分后才可编排",
 "版本对齐阻断":"冻结发布别名；先回刷目标语言版本并重新生成依赖快照",
 "合规暂缓":"移交本地合规负责人；功效表述和监管口径解除阻断前不得发布",
}
OWNER = {
 "首发准入":"客服知识运营",
 "修复后准入":"知识库管理员",
 "西语复审阻断":"西语审核负责人",
 "版本对齐阻断":"多语言版本管理员",
 "合规暂缓":"拉美合规专员",
}
SLA_HOURS = {"首发准入":0,"修复后准入":96,"西语复审阻断":72,"版本对齐阻断":48,"合规暂缓":24}
CHANNEL_ORDER = ["MX_APP","MX_WEB","MX_WA","CL_APP","CL_WEB","CL_WA","AGENT_CONSOLE"]
CHANNEL_NAME = {
 "MX_APP":"墨西哥App帮助中心","MX_WEB":"墨西哥Web帮助中心","MX_WA":"墨西哥WhatsApp客服",
 "CL_APP":"智利App帮助中心","CL_WEB":"智利Web帮助中心","CL_WA":"智利WhatsApp客服",
 "AGENT_CONSOLE":"拉美客服工作台",
}
CHANNEL_MARKET = {"MX_APP":"墨西哥","MX_WEB":"墨西哥","MX_WA":"墨西哥","CL_APP":"智利","CL_WEB":"智利","CL_WA":"智利","AGENT_CONSOLE":"墨西哥+智利"}
CHANNEL_TYPE = {"AGENT_CONSOLE":"内部渠道","MX_APP":"客户自助","MX_WEB":"客户自助","MX_WA":"人工会话","CL_APP":"客户自助","CL_WEB":"客户自助","CL_WA":"人工会话"}
WAVE_ROWS = [
 ("W0",date(2026,1,26),Decimal("0.00"),"内部客服工作台零外部流量","检索命中率","越高越好",Decimal("0.980000"),Decimal("0.992000"),24,"知识库管理员"),
 ("W1",date(2026,2,2),Decimal("0.100000"),"墨西哥App/Web金丝雀10%","错误答案升级率","越低越好",Decimal("0.002000"),Decimal("0.001200"),48,"客服运营经理"),
 ("W2",date(2026,2,9),Decimal("0.300000"),"墨西哥+智利全部客户渠道30%","搜索成功率","越高越好",Decimal("0.965000"),Decimal("0.968000"),72,"客服运营经理"),
 ("W3",date(2026,2,16),Decimal("1.000000"),"两国全渠道100%首发","回滚演练覆盖率","越高越好",Decimal("1.000000"),Decimal("0.875000"),168,"发布经理"),
]
ROLLBACK_ROWS = [
 ("RB-01","MX_APP","错误答案升级率>0.20%且持续30分钟","关闭墨西哥App帮助中心新知识别名",15,"演练通过","墨西哥渠道值班"),
 ("RB-02","MX_WEB","搜索成功率<96.50%且持续30分钟","回退墨西哥Web内容分发快照",20,"演练通过","墨西哥渠道值班"),
 ("RB-03","MX_WA","人工会话误答升级率>0.20%","切换WhatsApp机器人到旧兜底话术",15,"演练通过","会话运营值班"),
 ("RB-04","CL_APP","错误答案升级率>0.20%且持续30分钟","关闭智利App帮助中心新知识别名",15,"演练通过","智利渠道值班"),
 ("RB-05","CL_WEB","搜索成功率<96.50%且持续30分钟","回退智利Web内容分发快照",20,"演练通过","智利渠道值班"),
 ("RB-06","CL_WA","人工会话误答升级率>0.20%","切换WhatsApp机器人到人工队列",15,"演练通过","会话运营值班"),
 ("RB-07","AGENT_CONSOLE","客服工作台引用错误版本","冻结工作台知识推荐并恢复上一别名",10,"演练通过","知识库管理员"),
 ("RB-08","FULL_ALIAS","两国跨渠道同一事实错误","撤回LATAM-ES-2026.01全量别名并重建索引",30,"待补演练","发布经理"),
]

# ---------- deterministic source data derivation ----------
def locale_scores(idx, locale, entry_id):
    base = 90 + ((idx * 7 + (3 if locale == "es-CL" else 0)) % 8)
    reviewer = Decimal(str(base))
    terminology = Decimal(str(89 + ((idx * 5 + (4 if locale == "es-CL" else 1)) % 9)))
    fluency = Decimal(str(90 + ((idx * 3 + (2 if locale == "es-CL" else 0)) % 8)))
    critical, minor = 0, idx % 3
    translation_status, reviewer_status = "已完成", "已批准"
    target_delta = 0
    if entry_id == "E-007" and locale == "es-MX":
        reviewer, terminology, fluency = Decimal("84.0"), Decimal("86.0"), Decimal("87.0")
        critical, minor = 1, 1
        reviewer_status = "复审中"
    if entry_id == "E-018" and locale == "es-CL":
        reviewer, terminology, fluency = Decimal("83.0"), Decimal("85.0"), Decimal("88.0")
        critical, minor = 1, 2
        reviewer_status = "复审中"
    if entry_id == "E-029":
        minor = 4
    if entry_id == "E-022" and locale == "es-MX":
        target_delta = 1
    return translation_status, reviewer_status, target_delta, reviewer, terminology, fluency, critical, minor

def weighted_score(reviewer, terminology, fluency):
    # Excel uses binary floating arithmetic before ROUND; mirror that evaluation order exactly.
    raw = 0.45 * float(reviewer) + 0.35 * float(terminology) + 0.20 * float(fluency)
    return Decimal(str(raw)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)

def cost_inputs(idx, category):
    translation = money(Decimal("420.00") + Decimal((idx % 6) * 17) + Decimal((idx % 3) * 4) + (Decimal("0.50") if idx % 2 == 0 else Decimal("0.00")))
    review = money(Decimal("160.00") + Decimal((idx % 4) * 12) + (Decimal("0.25") if idx % 3 == 0 else Decimal("0.00")))
    if category in ("支付与票据","账户与隐私","商品与安全"):
        regulatory = money(Decimal("180.00") + Decimal((idx % 3) * 20))
    elif category in ("配送与履约","退换与退款"):
        regulatory = money(Decimal("80.00") + Decimal((idx % 2) * 20))
    else:
        regulatory = money(Decimal("40.00"))
    return translation, review, regulatory

ENTRIES = []
for idx, row in enumerate(ENTRY_ROWS, 1):
    (eid, category, title_es, topic_zh, scope, audience, master_version, source_status,
     regulatory_status, brand_errors, channel_missing) = row
    tr, rv, rg = cost_inputs(idx, category)
    e = dict(id=eid, idx=idx, category=category, title_es=title_es, topic_zh=topic_zh, scope=scope,
             audience=audience, master_version=master_version, source_status=source_status,
             regulatory_status=regulatory_status, brand_errors=brand_errors, channel_missing=channel_missing,
             translation_cost=tr, review_cost=rv, regulatory_cost=rg, total_cost=money(tr+rv+rg))
    ENTRIES.append(e)
EBY = {e["id"]: e for e in ENTRIES}

VERSIONS = []
for e in ENTRIES:
    for locale in ("es-MX", "es-CL"):
        translation_status, reviewer_status, target_delta, reviewer, terminology, fluency, critical, minor = locale_scores(e["idx"], locale, e["id"])
        target_version = e["master_version"] - target_delta
        relevant = (e["scope"] == "MX+CL") or (e["scope"] == "MX" and locale == "es-MX") or (e["scope"] == "CL" and locale == "es-CL")
        score = weighted_score(reviewer, terminology, fluency)
        quality_threshold = score >= QUALITY_MIN and critical <= CRITICAL_MAX and minor <= MINOR_MAX
        review_complete = translation_status == "已完成" and reviewer_status == "已批准"
        row_pass = quality_threshold and review_complete
        aligned = target_version == e["master_version"]
        if not relevant:
            reason = "非生效市场"
        elif row_pass:
            reason = "通过"
        elif not review_complete:
            reason = "复审未完成"
        elif critical > CRITICAL_MAX:
            reason = "严重术语错误"
        elif minor > MINOR_MAX:
            reason = "轻微错误超限"
        else:
            reason = "质量分低于门槛"
        VERSIONS.append(dict(entry=e["id"], locale=locale, market="墨西哥" if locale == "es-MX" else "智利",
                             scope=e["scope"], relevant=relevant, master_version=e["master_version"], target_version=target_version,
                             version_gap=e["master_version"]-target_version, aligned=aligned,
                             translation_status=translation_status, reviewer_status=reviewer_status,
                             reviewer_score=reviewer, terminology_score=terminology, fluency_score=fluency,
                             weighted_score=score, critical_errors=critical, minor_errors=minor,
                             quality_threshold=quality_threshold, review_complete=review_complete, row_pass=row_pass,
                             failure_reason=reason, publish_alias="LATAM-ES-2026.01",
                             batch="MX首批" if locale == "es-MX" else "CL首批"))

for e in ENTRIES:
    rows = [v for v in VERSIONS if v["entry"] == e["id"]]
    rel = [v for v in rows if v["relevant"]]
    e["relevant_locale_count"] = len(rel)
    e["aligned_locale_count"] = sum(1 for v in rel if v["aligned"])
    e["translation_done_count"] = sum(1 for v in rel if v["translation_status"] == "已完成")
    e["approved_locale_count"] = sum(1 for v in rel if v["reviewer_status"] == "已批准")
    e["quality_fail_locale_count"] = sum(1 for v in rel if not v["row_pass"])
    e["worst_quality_score"] = min(v["weighted_score"] for v in rel)
    e["critical_errors_total"] = sum(v["critical_errors"] for v in rel)
    e["minor_errors_max"] = max(v["minor_errors"] for v in rel)
    crit = {
        "G1": e["source_status"] == "已引用",
        "G2": e["quality_fail_locale_count"] == 0,
        "G3": e["regulatory_status"] == "通过",
        "G4": e["brand_errors"] == 0,
        "G5": e["aligned_locale_count"] == e["relevant_locale_count"] and e["translation_done_count"] == e["relevant_locale_count"],
        "G6": e["channel_missing"] == 0,
    }
    e["criteria"] = crit
    e["pass_count"] = sum(1 for x in crit.values() if x)
    e["failed_gates"] = [k for k, ok in crit.items() if not ok]
    if not crit["G3"]:
        result = "合规暂缓"
    elif not crit["G5"]:
        result = "版本对齐阻断"
    elif not crit["G2"]:
        result = "西语复审阻断"
    elif e["pass_count"] < 6:
        result = "修复后准入"
    else:
        result = "首发准入"
    e["result"] = result
    e["action"] = ACTION[result]
    e["owner"] = OWNER[result]
    e["sla_hours"] = SLA_HOURS[result]
    e["due_date"] = PUBLISH_TARGET if result == "首发准入" else FREEZE + timedelta(days=e["sla_hours"] // 24)
    e["wave_plan"] = "W0-W3" if result == "首发准入" else "暂不进入灰度"

def target_channels(e):
    if e["audience"] == "内部客服":
        return ["AGENT_CONSOLE"]
    chans = []
    if e["scope"] in ("MX", "MX+CL"):
        chans += ["MX_APP", "MX_WEB", "MX_WA"]
    if e["scope"] in ("CL", "MX+CL"):
        chans += ["CL_APP", "CL_WEB", "CL_WA"]
    chans.append("AGENT_CONSOLE")
    return chans

CHANNELS = []
for e in ENTRIES:
    for ch in target_channels(e):
        wave = "W0" if ch == "AGENT_CONSOLE" else "W1" if ch in ("MX_APP","MX_WEB") else "W2"
        CHANNELS.append(dict(entry=e["id"], scope=e["scope"], audience=e["audience"], channel=ch,
                             channel_name=CHANNEL_NAME[ch], market=CHANNEL_MARKET[ch], channel_type=CHANNEL_TYPE[ch],
                             metadata_missing=e["channel_missing"], decision=e["result"],
                             activation="进入灰度" if e["result"] == "首发准入" else "阻断待修",
                             first_wave=wave if e["result"] == "首发准入" else "暂不入列",
                             active=1 if e["result"] == "首发准入" else 0))
for c in CHANNELS:
    c["withheld"] = 1 - c["active"]

MVALUES = ENTRIES
CNT = Counter(e["result"] for e in MVALUES)
CRIT_PASS = {k: sum(1 for e in MVALUES if e["criteria"][k]) for k, _n, _d in GATES}
CRIT_FAIL = {k: len(MVALUES) - CRIT_PASS[k] for k, _n, _d in GATES}
TOTAL_CRIT = len(MVALUES) * len(GATES)
TOTAL_PASS = sum(e["pass_count"] for e in MVALUES)
TOTAL_FAIL = TOTAL_CRIT - TOTAL_PASS
PASS_DIST = Counter(e["pass_count"] for e in MVALUES)
assert len(MVALUES) == 36 and len(VERSIONS) == 72 and len(CHANNELS) == 240
assert CNT == Counter({"首发准入":24,"修复后准入":7,"西语复审阻断":3,"版本对齐阻断":1,"合规暂缓":1})
assert CRIT_PASS == {"G1":33,"G2":33,"G3":35,"G4":33,"G5":35,"G6":34}
assert (TOTAL_CRIT, TOTAL_PASS, TOTAL_FAIL) == (216, 203, 13)
assert PASS_DIST == Counter({6:24,5:11,4:1})

RELEVANT_ROWS = sum(1 for v in VERSIONS if v["relevant"])
IRRELEVANT_ROWS = len(VERSIONS) - RELEVANT_ROWS
ALIGNED_RELEVANT = sum(1 for v in VERSIONS if v["relevant"] and v["aligned"])
TRANSLATION_DONE_RELEVANT = sum(1 for v in VERSIONS if v["relevant"] and v["translation_status"] == "已完成")
APPROVED_RELEVANT = sum(1 for v in VERSIONS if v["relevant"] and v["reviewer_status"] == "已批准")
QUALITY_PASS_RELEVANT = sum(1 for v in VERSIONS if v["relevant"] and v["row_pass"])
QUALITY_FAIL_RELEVANT = RELEVANT_ROWS - QUALITY_PASS_RELEVANT
assert (RELEVANT_ROWS, IRRELEVANT_ROWS, ALIGNED_RELEVANT, TRANSLATION_DONE_RELEVANT, APPROVED_RELEVANT, QUALITY_PASS_RELEVANT) == (70,2,69,70,68,66)
SCORES = [float(v["weighted_score"]) for v in VERSIONS]
SCORE_MEAN = sum(SCORES) / len(SCORES)
SCORE_STDEV = (sum((x - SCORE_MEAN) ** 2 for x in SCORES) / (len(SCORES)-1)) ** 0.5

CHANNEL_TOTAL = len(CHANNELS)
CHANNEL_ACTIVE = sum(c["active"] for c in CHANNELS)
CHANNEL_WITHHELD = sum(c["withheld"] for c in CHANNELS)
WAVE_ASSIGN = {w: sum(1 for c in CHANNELS if c["activation"] == "进入灰度" and c["first_wave"] == w) for w in ("W0","W1","W2")}
assert (CHANNEL_TOTAL, CHANNEL_ACTIVE, CHANNEL_WITHHELD) == (240,165,75)
assert WAVE_ASSIGN == {"W0":24,"W1":48,"W2":93}
assert sum(WAVE_ASSIGN.values()) == CHANNEL_ACTIVE
CHANNEL_BY_MARKET = Counter(c["market"] for c in CHANNELS)
ACTIVE_BY_CHANNEL = Counter(c["channel"] for c in CHANNELS if c["active"])

COST_TR = sum((e["translation_cost"] for e in MVALUES), Decimal("0.00"))
COST_RV = sum((e["review_cost"] for e in MVALUES), Decimal("0.00"))
COST_RG = sum((e["regulatory_cost"] for e in MVALUES), Decimal("0.00"))
COST_TOTAL = money(COST_TR + COST_RV + COST_RG)
assert COST_TOTAL == sum((e["total_cost"] for e in MVALUES), Decimal("0.00"))
RB_READY = sum(1 for r in ROLLBACK_ROWS if r[5] == "演练通过" and r[4] <= 30 and r[6])
RB_PENDING = len(ROLLBACK_ROWS) - RB_READY
RB_MAX_RTO = max(r[4] for r in ROLLBACK_ROWS)
assert (RB_READY, RB_PENDING, RB_MAX_RTO) == (7,1,30)

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT = '0.00', '0.000000%', '#,##0'

def put(ws,row,col,val,fmt=None,bold=False,fill=None):
    c = ws.cell(row,col)
    if isinstance(val,tuple) and isinstance(val[0],str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title,f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt: c.number_format = fmt
    if bold: c.font = HF if fill else Font(bold=True)
    if fill: c.fill = fill
    c.alignment = Alignment(wrap_text=True,vertical="center",horizontal="right" if fmt else "left")
    return c

def sheet_table(wb,name,title,headers,rows,widths=None,fmts=None,notes=None):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1,1,title).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
    ws.row_dimensions[3].height = 32
    for i,row in enumerate(rows,4):
        for j,v in enumerate(row,1): put(ws,i,j,v,fmt=(fmts or {}).get(j))
    if widths: autowidth(ws,widths)
    if notes:
        for k,n in enumerate(notes,5+len(rows)):
            ws.cell(k,1,n).font = NF
            ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=len(headers))
    wrap_all(ws,1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb,path):
    wb.save(path)
    if not CACHE: return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("",ns)
    with zipfile.ZipFile(path) as z:
        files = {n:z.read(n) for n in z.namelist()}
    wr = ET.fromstring(files["xl/workbook.xml"])
    rel = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets = {}
    for e in rel:
        raw = e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]] = raw if raw.startswith("xl/") else "xl/"+raw
    sm = {e.attrib["name"]:targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (s,coord),v in CACHE.items(): byfile.setdefault(sm[s],{})[coord] = v
    for fn,vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals: continue
            v = vals[c.attrib["r"]]
            if isinstance(v,str): c.attrib["t"] = "str"
            else: c.attrib.pop("t",None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None: ve = ET.SubElement(c,f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v,str) else repr(float(v))
        files[fn] = ET.tostring(root,encoding="utf-8",xml_declaration=True)
    with zipfile.ZipFile(path,"w",zipfile.ZIP_DEFLATED) as z:
        for n,v in files.items(): z.writestr(n,v)
    CACHE.clear()

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self,rows): self.rows=rows; self.flat=[v for row in rows for v in row]
def flatten(value):
    if isinstance(value,XRange): return list(value.flat)
    if isinstance(value,(list,tuple)):
        out=[]
        for item in value: out.extend(flatten(item))
        return out
    return [value]
def xl_round(value,ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum,rounding=ROUND_HALF_UP))
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if value == criteria)
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if value == criteria),0)
def xsumifs(*args):
    sumrng=flatten(args[0]); ranges=[flatten(x) for x in args[1::2]]; criteria=args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(values[i] == criterion for values,criterion in zip(ranges,criteria))),0)
def xvlookup(key,table,col_index,exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index)-1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def excel_text(value):
    if value is None: return ""
    if isinstance(value,bool): return "TRUE" if value else "FALSE"
    if isinstance(value,(int,float)) and float(value).is_integer(): return str(int(value))
    return str(value)
def split_concat(expr):
    parts=[]; depth=0; in_string=False; start=0; i=0
    while i < len(expr):
        ch=expr[i]
        if ch == '"':
            if in_string and i+1 < len(expr) and expr[i+1] == '"': i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(': depth += 1
            elif ch == ')': depth -= 1
            elif ch == '&' and depth == 0: parts.append(expr[start:i]); start=i+1
        i += 1
    parts.append(expr[start:])
    return parts
def eval_excel_formula(formula,wb,cache,stack=(),current_sheet=None):
    expr=formula[1:].strip(); parts=split_concat(expr)
    if len(parts)>1: return ''.join(excel_text(eval_excel_expr(part,wb,cache,stack,current_sheet)) for part in parts)
    return eval_excel_expr(expr,wb,cache,stack,current_sheet)
def eval_excel_expr(expr,wb,cache,stack=(),current_sheet=None):
    literals=[]
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr=re.sub(r'"(?:[^"]|"")*"',hold,expr)
    expr=expr.replace('_xlfn.STDEV.S','STDEV_S')
    pattern=r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet=match.group(1); first=(match.group(2) or match.group(4)).replace('$',''); last=match.group(3) or match.group(5)
        if last: return f'CELL({sheet!r},{first!r},{last.replace("$","")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr=re.sub(pattern,ref,expr)
    expr=expr.replace('<>','!=')
    expr=re.sub(r'(?<![<>!])=(?!=)','==',expr)
    expr=re.sub(r'\bFALSE\b','False',expr); expr=re.sub(r'\bTRUE\b','True',expr)
    for i,literal in enumerate(literals): expr=expr.replace(f'__L{i}__',literal)
    def cell_value(sheet,address):
        sheet=sheet or current_sheet or wb.active.title; key=(sheet,address)
        if key in cache: return cache[key]
        raw=wb[sheet][address].value
        if isinstance(raw,str) and raw.startswith('='):
            if key in stack: raise ValueError('circular formula '+repr(key))
            value=eval_excel_formula(raw,wb,cache,stack+(key,),sheet); cache[key]=value; return value
        if isinstance(raw,(date,datetime)): return float(to_excel(raw))
        return raw
    def cell(sheet,address,end=None):
        sheet=sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet,c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet,address)
    def stdev_s(*args):
        values=[float(v) for v in flatten(args)]; mean=sum(values)/len(values)
        return (sum((v-mean)**2 for v in values)/(len(values)-1))**0.5
    env={'CELL':cell,'IF':lambda condition,yes,no: yes if condition else no,'IFERROR':lambda value,fallback:value,
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'ROUND':xl_round,
         'SUM':lambda *args: sum((float(v) for v in flatten(args)),0.0),'COUNTIF':xcountif,'COUNTIFS':xcountifs,
         'SUMIF':xsumif,'SUMIFS':xsumifs,'COUNTA':lambda *args: sum(1 for v in flatten(args) if v not in (None,'')),
         'AVERAGE':lambda *args: sum(float(v) for v in flatten(args))/len(flatten(args)),
         'MIN':lambda *args: min(flatten(args)),'MAX':lambda *args: max(flatten(args)),'STDEV_S':stdev_s,
         'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda value: len(excel_text(value))}
    return eval(expr,{'__builtins__':{}},env)
def validate_formula_semantics(wb):
    formulas=[(ws.title,c.coordinate,c.value) for ws in wb for row in ws for c in row if c.data_type=='f']
    expected_keys={(s,coord) for (s,coord) in EXPECT}; actual_keys={(s,coord) for s,coord,_ in formulas}
    assert actual_keys == expected_keys,(sorted(actual_keys-expected_keys)[:5],sorted(expected_keys-actual_keys)[:5])
    cache={}; errors=[]; max_error=0.0
    for sheet,coord,formula in formulas:
        got=eval_excel_formula(formula,wb,cache,current_sheet=sheet); expected=EXPECT[(sheet,coord)]
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error

# ---------- attachments ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"首发任务书",f"{ENTITY} · 拉美西语知识库冷启动首发任务书",["项目","内容"],[
 ["发布主体",f"{COMPANY}（平台品牌：{ENTITY}）"],["市场","墨西哥、智利；拉美新市场首次发布"],["知识库基线","零基线冷启动；首发覆盖完整初始目录而非月度增量"],
 ["内容冻结日",FREEZE],["首发目标日",PUBLISH_TARGET],["全量目标日",FULL_TARGET],["发布别名","LATAM-ES-2026.01"],
 ["语言链路","zh-CN母版→en-US枢轴审校→es-MX/es-CL目标语言"],["输出","拉美西语知识库冷启动首发报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112],{4:"yyyy-mm-dd",5:"yyyy-mm-dd",6:"yyyy-mm-dd"})
sheet_table(wb,"六门槛规则",f"{ENTITY} · 首发准入口径六门槛",["门槛","名称","执行口径"],[list(x) for x in GATES],[12,24,104])
sheet_table(wb,"优先级与动作",f"{ENTITY} · 发布判定优先级与动作",["优先级","规则","动作"],[
 [1,"合规阻断优先：G3未通过的条目不得进入任何渠道",ACTION["合规暂缓"]],
 [2,"版本对齐次之：目标语言版本必须等于母版版本",ACTION["版本对齐阻断"]],
 [3,"西语复审优先于普通修复：语言质量未达标不得灰度",ACTION["西语复审阻断"]],
 [4,"G1/G4/G6任一未通过且高优先级门槛已通过",ACTION["修复后准入"]],
 [5,"六门槛全部通过",ACTION["首发准入"]],
 [6,"SLA小时：合规24/版本48/西语72/修复96/首发0","冻结日后按小时计时"]],[12,82,88])
sheet_table(wb,"统计口径",f"{ENTITY} · 冷启动首发统计口径",["项目","口径","闭合要求"],[
 ["条目判定","36个条目×6个门槛","通过数+未通过数=216"],["结论分布","首发/修复/西语/版本/合规五类互斥","五类合计=36"],
 ["版本编排","es-MX与es-CL各一行；单市场条目仅一个生效语言","生效+非生效=72"],["渠道范围","按市场范围和受众推导目标渠道","进入灰度+阻断待修=目标赋值"],
 ["成本","翻译+审核+合规适配","分项合计=总成本，勾稽差=0.00"],["百分比","数量/36、语言行/70或渠道赋值/240","0.000000%"]],[22,70,66])
wb.save(os.path.join(ATT,"附件01_首发任务书与准入门规.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"条目主清单",f"{ENTITY} · 拉美西语首发条目主清单",["条目ID","类目","西语标题","中文主题","市场范围","受众","母版版本","事实源状态","合规核验状态","品牌术语错误数","渠道元数据缺失数","翻译成本","审核成本","合规适配成本"],
 [[e["id"],e["category"],e["title_es"],e["topic_zh"],e["scope"],e["audience"],e["master_version"],e["source_status"],e["regulatory_status"],e["brand_errors"],e["channel_missing"],float(e["translation_cost"]),float(e["review_cost"]),float(e["regulatory_cost"])] for e in MVALUES],
 [12,16,48,26,12,14,12,14,16,16,18,14,14,16],{7:INT,10:INT,11:INT,12:NUM2,13:NUM2,14:NUM2},
 ["金额单位为人民币元；成本为供应商与内部审核记账输入，不代表结论汇总。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 条目主清单字段口径",["字段","说明"],[
 ["市场范围","MX=仅墨西哥；CL=仅智利；MX+CL=两国生效"],["受众","客户+客服或内部客服；决定渠道推导"],["母版版本","zh-CN母版在冻结日的版本号"],
 ["事实源状态","已引用表示政策、商品或流程证据链齐备"],["合规核验状态","阻断表示墨西哥或智利监管口径不得发布"],["品牌术语错误数","西语译名、品牌名、产品系列名错误计数"],["渠道元数据缺失数","渠道、市场、受众、风险标签缺失字段数"]],[24,104])
wb.save(os.path.join(ATT,"附件02_西语条目主清单.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"多语言版本台账",f"{ENTITY} · zh-CN母版至西语目标版本台账",["条目ID","目标语言","市场","母版版本","目标版本","翻译状态","复审状态","发布别名","编排批次"],
 [[v["entry"],v["locale"],v["market"],v["master_version"],v["target_version"],v["translation_status"],v["reviewer_status"],v["publish_alias"],v["batch"]] for v in VERSIONS],
 [12,12,12,12,12,14,14,22,14],{4:INT,5:INT},
 ["每一行是一个目标语言版本；单市场条目的非生效语言仅保留编排镜像，不进入准入判定。"])
sheet_table(wb,"西语评分明细",f"{ENTITY} · 西语语言质量评分明细",["条目ID","目标语言","复审评分","术语评分","流畅度评分","严重术语错误","轻微错误"],
 [[v["entry"],v["locale"],float(v["reviewer_score"]),float(v["terminology_score"]),float(v["fluency_score"]),v["critical_errors"],v["minor_errors"]] for v in VERSIONS],
 [12,12,14,14,14,16,12],{3:NUM2,4:NUM2,5:NUM2,6:INT,7:INT},
 ["质量分加权口径：复审45%+术语35%+流畅度20%，四舍五入保留1位；门槛值见附件01。"])
sheet_table(wb,"链路规则",f"{ENTITY} · 多语言版本编排链路",["链路节点","规则","证据"],[
 ["zh-CN母版","冻结日后不得静默改写；任何改写产生新版本号","知识库版本表"],["en-US枢轴","只用于审校，不直接对客户生效","语言审校记录"],
 ["es-MX","墨西哥市场目标语言；必须使用墨西哥西语术语","复审人签收"],["es-CL","智利市场目标语言；票据与消费者权益措辞本地化","复审人签收"],
 ["发布别名","LATAM-ES-2026.01只能指向版本对齐的目标语言快照","发布编排记录"]],[20,86,40])
wb.save(os.path.join(ATT,"附件03_多语言版本与西语评分台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"渠道定义",f"{ENTITY} · 拉美渠道生效范围定义",["渠道代码","渠道名称","市场","渠道类型","首发角色"],
 [[ch,CHANNEL_NAME[ch],CHANNEL_MARKET[ch],CHANNEL_TYPE[ch],"内部零流量" if ch=="AGENT_CONSOLE" else "客户触达"] for ch in CHANNEL_ORDER],
 [16,28,16,16,22])
sheet_table(wb,"目标渠道矩阵",f"{ENTITY} · 条目级目标渠道推导矩阵",["条目ID","市场范围","受众","渠道代码","渠道名称","市场","渠道类型"],
 [[c["entry"],c["scope"],c["audience"],c["channel"],c["channel_name"],c["market"],c["channel_type"]] for c in CHANNELS],
 [12,12,14,16,28,14,16],None,
 ["本矩阵只表达规则推导出的目标范围，不表达是否已经进入灰度。"])
sheet_table(wb,"扩张规则",f"{ENTITY} · 渠道生效范围扩张规则",["规则","口径","例外"],[
 ["两国客户条目","墨西哥三个客户渠道+智利三个客户渠道+拉美客服工作台","内部客服条目除外"],["单市场条目","仅本市场客户渠道+拉美客服工作台","E-017为MX，E-018为CL"],
 ["内部客服条目","只进入拉美客服工作台","不得对客户自助或会话渠道开放"],["元数据缺失","目标范围仍保留，激活前必须补齐","缺失字段见条目主清单"]],[22,82,48])
wb.save(os.path.join(ATT,"附件04_渠道生效范围矩阵.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"灰度波次",f"{ENTITY} · 拉美首发灰度波次",["波次","开始日","流量比例","范围","护栏指标","方向","阈值","预演观测","观察小时","回滚负责人"],
 [[w,d,float(tp),scope,metric,direction,float(th),float(obs),hours,owner] for w,d,tp,scope,metric,direction,th,obs,hours,owner in WAVE_ROWS],
 [10,14,14,42,24,12,14,14,12,18],{2:"yyyy-mm-dd",3:PCT6,7:PCT6,8:PCT6,9:INT},
 ["预演观测来自冻结日后的发布演练，不代表真实客户流量结果。"])
sheet_table(wb,"回滚预案",f"{ENTITY} · 首发回滚单元预案",["回滚单元","范围","触发条件","回滚动作","RTO分钟","演练状态","负责人"],
 [list(r) for r in ROLLBACK_ROWS],[12,18,54,58,12,14,18],{5:INT},
 ["RTO为恢复时间目标；全量别名撤回单元必须在进入100%流量前完成演练。"])
sheet_table(wb,"变更日志要求",f"{ENTITY} · 首发变更日志字段",["字段","必填口径","用途"],[
 ["版本别名","LATAM-ES-2026.01","统一追溯"],["条目ID","逐条记录准入、阻断或修复状态","审计"],["渠道代码","记录首次暴露波次","回滚定位"],["语言版本","记录zh-CN母版与目标语言版本","对齐核验"],["审批人","知识、合规、渠道、发布四类签收","责任闭环"]],[20,66,38])
wb.save(os.path.join(ATT,"附件05_灰度发布与回滚预案.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="发布决策总览"
ws.cell(1,1,f"{ENTITY} · 拉美西语知识库冷启动首发报告").font=TF; ws.merge_cells("A1:F1")
base_rows=[
 (3,"内容冻结日",FREEZE,"yyyy-mm-dd"),(4,"首发目标日",PUBLISH_TARGET,"yyyy-mm-dd"),(5,"全量目标日",FULL_TARGET,"yyyy-mm-dd"),
 (6,"目标市场","墨西哥+智利",None),(7,"西语质量分门槛",float(QUALITY_MIN),NUM2),(8,"轻微错误上限",MINOR_MAX,INT),(9,"严重错误上限",CRITICAL_MAX,INT),
 (10,"发布别名","LATAM-ES-2026.01",None)]
for row,label,val,fmt in base_rows:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,12,j,h,bold=True,fill=HDR)
overview=[
 ["核验条目数",("=COUNTA('条目准入明细'!A4:A39)",36),"冻结日初始目录全量"],
 ["门槛判定项",("=B13*6",216),"36条目×6门槛"],
 ["门槛通过数",("=SUM('条目准入明细'!Z4:Z39)",203),"逐门槛判定合计"],
 ["首发准入",('=COUNTIF(\'条目准入明细\'!AA4:AA39,"首发准入")',24),"进入W0-W3灰度"],
 ["修复后准入",('=COUNTIF(\'条目准入明细\'!AA4:AA39,"修复后准入")',7),"补齐后可追加"],
 ["西语复审阻断",('=COUNTIF(\'条目准入明细\'!AA4:AA39,"西语复审阻断")',3),"语言质量阻断"],
 ["版本对齐阻断",('=COUNTIF(\'条目准入明细\'!AA4:AA39,"版本对齐阻断")',1),"目标版本落后母版"],
 ["合规暂缓",('=COUNTIF(\'条目准入明细\'!AA4:AA39,"合规暂缓")',1),"本地监管阻断"],
 ["目标渠道赋值",("=COUNTA('渠道生效矩阵'!A4:A243)",240),"条目×渠道推导行"],
 ["灰度激活赋值",("=SUM('渠道生效矩阵'!M4:M243)",165),"首发准入条目渠道"],
 ["阻断待修赋值",("=SUM('渠道生效矩阵'!N4:N243)",75),"未准入条目渠道"],
 ["生效语言行",('=COUNTIF(\'多语言版本编排\'!D4:D75,"是")',70),"单市场条目只计一个语言"],
 ["版本对齐语言行",('=SUMIFS(\'多语言版本编排\'!H4:H75,\'多语言版本编排\'!D4:D75,"是")',69),"目标版本=母版版本"],
 ["西语质量通过行",('=COUNTIFS(\'西语质量门槛\'!D4:D75,"是",\'西语质量门槛\'!M4:M75,1)',66),"生效语言且复审闭合"],
 ["回滚单元就绪",("=SUM('回滚预案核验'!I4:I11)",7),"8个单元中7个就绪"],
 ["本地化总成本",("='成本统计与勾稽'!E40",float(COST_TOTAL)),"翻译+审核+合规适配"],
 ["W3演练覆盖率",("=B27/8",0.875),"回滚演练通过单元/全部单元"],
 ["发布建议",('=IF(B27=8,"全量放行","W0-W2灰度放行，W3待全量回滚演练补齐")',"W0-W2灰度放行，W3待全量回滚演练补齐"),"灰度护栏与回滚联动"],
]
for i,row in enumerate(overview,13):
    for j,v in enumerate(row,1):
        fmt=PCT6 if i==29 and j==2 else NUM2 if i==28 and j==2 else INT if j==2 and i not in (28,29) else None
        put(ws,i,j,v,fmt=fmt)
autowidth(ws,[28,38,64]); wrap_all(ws,1)

# Entry admission detail
ws=wb.create_sheet("条目准入明细")
headers=["条目ID","类目","西语标题","市场范围","受众","母版版本","事实源状态","合规状态","品牌术语错误","渠道元数据缺失","目标渠道数","生效语言数","已对齐语言数","翻译完成语言数","审核通过语言数","西语失败语言数","最低质量分","严重术语错误","最大轻微错误","G1事实源","G2西语质量","G3本地合规","G4品牌术语","G5版本对齐","G6渠道元数据","通过门槛数","首发结论","执行动作","主责岗位","SLA小时","计划首发波次","翻译成本","审核成本","合规适配成本","成本合计","标题字符数","判例标记","处置截止日"]
ws.cell(1,1,f"{ENTITY} · 36个西语条目六门槛逐项准入").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,e in enumerate(MVALUES):
    row=idx+4; qmx=4+idx*2; qcl=qmx+1
    if e["scope"] == "MX":
        qscore_formula = f"='西语质量门槛'!H{qmx}"
    elif e["scope"] == "CL":
        qscore_formula = f"='西语质量门槛'!H{qcl}"
    else:
        qscore_formula = f"=MIN('西语质量门槛'!H{qmx},'西语质量门槛'!H{qcl})"
    vals=[e["id"],e["category"],e["title_es"],e["scope"],e["audience"],e["master_version"],e["source_status"],e["regulatory_status"],e["brand_errors"],e["channel_missing"],
      (f"=COUNTIF('渠道生效矩阵'!$A$4:$A$243,A{row})",len(target_channels(e))),
      (f'=IF(D{row}="MX+CL",2,1)',e["relevant_locale_count"]),
      (f'=SUMIFS(\'多语言版本编排\'!$H$4:$H$75,\'多语言版本编排\'!$A$4:$A$75,A{row},\'多语言版本编排\'!$D$4:$D$75,"是")',e["aligned_locale_count"]),
      (f'=COUNTIFS(\'多语言版本编排\'!$A$4:$A$75,A{row},\'多语言版本编排\'!$D$4:$D$75,"是",\'多语言版本编排\'!$I$4:$I$75,"已完成")',e["translation_done_count"]),
      (f'=COUNTIFS(\'多语言版本编排\'!$A$4:$A$75,A{row},\'多语言版本编排\'!$D$4:$D$75,"是",\'多语言版本编排\'!$J$4:$J$75,"已批准")',e["approved_locale_count"]),
      (f'=COUNTIFS(\'西语质量门槛\'!$A$4:$A$75,A{row},\'西语质量门槛\'!$D$4:$D$75,"是",\'西语质量门槛\'!$M$4:$M$75,0)',e["quality_fail_locale_count"]),
      (qscore_formula,float(e["worst_quality_score"])),
      (f'=SUMIFS(\'西语质量门槛\'!$I$4:$I$75,\'西语质量门槛\'!$A$4:$A$75,A{row},\'西语质量门槛\'!$D$4:$D$75,"是")',e["critical_errors_total"]),
      (f"=MAX('西语质量门槛'!J{qmx},'西语质量门槛'!J{qcl})",e["minor_errors_max"]),
      (f'=IF(G{row}="已引用","通过","未通过")',"通过" if e["criteria"]["G1"] else "未通过"),
      (f'=IF(P{row}=0,"通过","未通过")',"通过" if e["criteria"]["G2"] else "未通过"),
      (f'=IF(H{row}="通过","通过","未通过")',"通过" if e["criteria"]["G3"] else "未通过"),
      (f'=IF(I{row}=0,"通过","未通过")',"通过" if e["criteria"]["G4"] else "未通过"),
      (f'=IF(AND(M{row}=L{row},N{row}=L{row}),"通过","未通过")',"通过" if e["criteria"]["G5"] else "未通过"),
      (f'=IF(J{row}=0,"通过","未通过")',"通过" if e["criteria"]["G6"] else "未通过"),
      (f'=COUNTIF(T{row}:Y{row},"通过")',e["pass_count"]),
      (f'=IF(V{row}="未通过","合规暂缓",IF(X{row}="未通过","版本对齐阻断",IF(U{row}="未通过","西语复审阻断",IF(Z{row}<6,"修复后准入","首发准入"))))',e["result"]),
      (f'=IF(AA{row}="首发准入","{ACTION["首发准入"]}",IF(AA{row}="修复后准入","{ACTION["修复后准入"]}",IF(AA{row}="西语复审阻断","{ACTION["西语复审阻断"]}",IF(AA{row}="版本对齐阻断","{ACTION["版本对齐阻断"]}","{ACTION["合规暂缓"]}"))))',e["action"]),
      (f'=IF(AA{row}="首发准入","{OWNER["首发准入"]}",IF(AA{row}="修复后准入","{OWNER["修复后准入"]}",IF(AA{row}="西语复审阻断","{OWNER["西语复审阻断"]}",IF(AA{row}="版本对齐阻断","{OWNER["版本对齐阻断"]}","{OWNER["合规暂缓"]}"))))',e["owner"]),
      (f'=IF(AA{row}="合规暂缓",24,IF(AA{row}="版本对齐阻断",48,IF(AA{row}="西语复审阻断",72,IF(AA{row}="修复后准入",96,0))))',e["sla_hours"]),
      (f'=IF(AA{row}="首发准入","W0-W3","暂不进入灰度")',e["wave_plan"]),
      float(e["translation_cost"]),float(e["review_cost"]),float(e["regulatory_cost"]),
      (f"=ROUND(SUM(AF{row}:AH{row}),2)",float(e["total_cost"])),
      (f"=LEN(C{row})",len(e["title_es"])),
      (f'=IF(AA{row}="合规暂缓","合规判例",IF(AA{row}="版本对齐阻断","版本判例",IF(AA{row}="西语复审阻断","西语判例",IF(AA{row}="修复后准入","修复判例","常规判例"))))',{"合规暂缓":"合规判例","版本对齐阻断":"版本判例","西语复审阻断":"西语判例","修复后准入":"修复判例","首发准入":"常规判例"}[e["result"]]),
      (f"=IF(AD{row}=0,'发布决策总览'!$B$4,'发布决策总览'!$B$3+AD{row}/24)",to_excel(e["due_date"]))]
    fmts={6:INT,9:INT,10:INT,11:INT,12:INT,13:INT,14:INT,15:INT,16:INT,17:NUM2,18:INT,19:INT,26:INT,30:INT,32:NUM2,33:NUM2,34:NUM2,35:NUM2,36:INT,38:"yyyy-mm-dd"}
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=fmts.get(j))
autowidth(ws,[12,16,48,12,14,12,14,12,14,16,12,12,14,16,16,16,14,14,14,12,12,12,12,12,14,12,16,72,18,12,14,14,14,16,14,12,14,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# Gate and decision statistics
ws=wb.create_sheet("门槛统计与结论")
sh=["门槛","名称","通过数","未通过数","通过率","未通过条目","证据来源","修复要求"]
ws.cell(1,1,f"{ENTITY} · 六门槛统计与首发结论分布").font=TF; ws.merge_cells("A1:H1")
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
crit_col={"G1":"T","G2":"U","G3":"V","G4":"W","G5":"X","G6":"Y"}
gate_fail_ids={k:"、".join(e["id"] for e in MVALUES if not e["criteria"][k]) or "无" for k,_n,_d in GATES}
gate_source={"G1":"附件02事实源状态","G2":"附件03西语评分与复审","G3":"附件02合规核验状态","G4":"附件02品牌术语错误数","G5":"附件03母版/目标版本","G6":"附件02渠道元数据缺失数"}
gate_fix={"G1":"补齐政策、商品或流程事实引用","G2":"退回西语双语复审并复测错误数","G3":"等待墨西哥/智利合规解除阻断","G4":"修正品牌名、系列名和产品事实","G5":"回刷目标语言版本并重建依赖快照","G6":"补齐渠道、市场、受众和风险标签"}
for row,(gid,name,desc) in enumerate(GATES,4):
    col=crit_col[gid]
    vals=[gid,name,(f'=COUNTIF(\'条目准入明细\'!${col}$4:${col}$39,"通过")',CRIT_PASS[gid]),(f'=36-C{row}',CRIT_FAIL[gid]),(f'=C{row}/36',CRIT_PASS[gid]/36),gate_fail_ids[gid],gate_source[gid],gate_fix[gid]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==5 else INT if j in (3,4) else None)
put(ws,10,1,"合计",bold=True); put(ws,10,2,"六门槛判定项",bold=True)
put(ws,10,3,("=SUM(C4:C9)",TOTAL_PASS),fmt=INT,bold=True); put(ws,10,4,("=SUM(D4:D9)",TOTAL_FAIL),fmt=INT,bold=True); put(ws,10,5,("=C10/216",TOTAL_PASS/TOTAL_CRIT),fmt=PCT6,bold=True)
put(ws,12,1,"门槛闭合校验",bold=True); ws.merge_cells("A12:F12")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,13,j,h,bold=True,fill=HDR)
gate_checks=[
 ("判定项总数","=C10+D10",216,"=COUNTA('条目准入明细'!A4:A39)*6",216,"36条目×6门槛"),
 ("通过数合计","=C10",TOTAL_PASS,"=SUM('条目准入明细'!Z4:Z39)",TOTAL_PASS,"门槛统计=逐项通过数合计"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(gate_checks,14):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
put(ws,17,1,"首发结论分布",bold=True); ws.merge_cells("A17:H17")
for j,h in enumerate(["首发结论","数量","占比","条目ID","主责岗位","SLA小时","结论属性","说明"],1): put(ws,18,j,h,bold=True,fill=HDR)
result_ids_local={s:"、".join(e["id"] for e in MVALUES if e["result"]==s) for s in DECISION_ORDER}
result_kind={"首发准入":"可灰度","修复后准入":"补正","西语复审阻断":"语言阻断","版本对齐阻断":"版本阻断","合规暂缓":"合规阻断"}
for row,s in enumerate(DECISION_ORDER,19):
    vals=[s,(f'=COUNTIF(\'条目准入明细\'!$AA$4:$AA$39,A{row})',CNT[s]),(f'=B{row}/36',CNT[s]/36),result_ids_local[s],OWNER[s],SLA_HOURS[s],result_kind[s],"互斥分类；优先级见口径快照"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j in (2,6) else None)
put(ws,24,1,"合计",bold=True); put(ws,24,2,("=SUM(B19:B23)",36),fmt=INT,bold=True); put(ws,24,3,("=SUM(C19:C23)",1.0),fmt=PCT6,bold=True)
put(ws,27,1,"通过门槛数分布",bold=True); ws.merge_cells("A27:D27")
for j,h in enumerate(["分布","条目数","占比","说明"],1): put(ws,28,j,h,bold=True,fill=HDR)
for row,(pc,label) in enumerate([(6,"6项通过"),(5,"5项通过"),(4,"4项通过")],29):
    put(ws,row,1,label); put(ws,row,2,(f'=COUNTIF(\'条目准入明细\'!$Z$4:$Z$39,{pc})',PASS_DIST[pc]),fmt=INT); put(ws,row,3,(f'=B{row}/36',PASS_DIST[pc]/36),fmt=PCT6); put(ws,row,4,"逐条门槛计数")
put(ws,32,1,"合计",bold=True); put(ws,32,2,("=SUM(B29:B31)",36),fmt=INT,bold=True); put(ws,32,3,("=SUM(C29:C31)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[16,24,12,12,14,52,34,66]); wrap_all(ws,1)

# Spanish quality gate sheet
ws=wb.create_sheet("西语质量门槛")
qh=["条目ID","目标语言","市场范围","生效语言","复审评分","术语评分","流畅度评分","加权质量分","严重术语错误","轻微错误","质量门槛通过","复审完成","语言行通过","失败原因"]
ws.cell(1,1,f"{ENTITY} · 西语审核门槛逐语言复算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(qh))
for j,h in enumerate(qh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,v in enumerate(VERSIONS):
    row=idx+4
    vals=[v["entry"],v["locale"],v["scope"],
      (f'=IF(OR(C{row}="MX+CL",AND(C{row}="MX",B{row}="es-MX"),AND(C{row}="CL",B{row}="es-CL")),"是","否")',"是" if v["relevant"] else "否"),
      float(v["reviewer_score"]),float(v["terminology_score"]),float(v["fluency_score"]),
      (f"=ROUND(0.45*E{row}+0.35*F{row}+0.20*G{row},1)",float(v["weighted_score"])),
      v["critical_errors"],v["minor_errors"],
      (f"=IF(AND(H{row}>='发布决策总览'!$B$7,I{row}<='发布决策总览'!$B$9,J{row}<='发布决策总览'!$B$8),1,0)",1 if v["quality_threshold"] else 0),
      (f"=IF(AND('多语言版本编排'!I{row}=\"已完成\",'多语言版本编排'!J{row}=\"已批准\"),1,0)",1 if v["review_complete"] else 0),
      (f"=IF(AND(K{row}=1,L{row}=1),1,0)",1 if v["row_pass"] else 0),
      (f"=IF(D{row}=\"否\",\"非生效市场\",IF(M{row}=1,\"通过\",IF(L{row}=0,\"复审未完成\",IF(I{row}>'发布决策总览'!$B$9,\"严重术语错误\",IF(J{row}>'发布决策总览'!$B$8,\"轻微错误超限\",\"质量分低于门槛\")))))",v["failure_reason"])]
    fmts={5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:INT,10:INT,11:INT,12:INT,13:INT}
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=fmts.get(j))
put(ws,78,1,"语言行闭合校验",bold=True); ws.merge_cells("A78:F78")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,79,j,h,bold=True,fill=HDR)
quality_checks=[
 ("语言行总数","=COUNTA(A4:A75)",72,'=COUNTIF(D4:D75,"是")+COUNTIF(D4:D75,"否")',72,"生效+非生效=72"),
 ("生效语言行","=COUNTIF(D4:D75,\"是\")",70,'=COUNTA(A4:A75)-COUNTIF(D4:D75,"否")',70,"两个单市场条目各有一个非生效语言"),
 ("质量通过行","=COUNTIFS(D4:D75,\"是\",M4:M75,1)",66,'=COUNTIF(D4:D75,"是")-COUNTIFS(D4:D75,"是",M4:M75,0)',66,"生效语言中4行未闭合"),
 ("复审通过行","=COUNTIFS(D4:D75,\"是\",L4:L75,1)",68,'=COUNTIF(D4:D75,"是")-COUNTIFS(D4:D75,"是",L4:L75,0)',68,"复审状态独立于错误计数"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(quality_checks,80):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
put(ws,85,1,"加权质量分样本标准差",bold=True); put(ws,85,2,("=_xlfn.STDEV.S(H4:H75)",SCORE_STDEV),fmt=NUM2)
put(ws,86,1,"生效语言通过率",bold=True); put(ws,86,2,(f"=COUNTIFS(D4:D75,\"是\",M4:M75,1)/COUNTIF(D4:D75,\"是\")",QUALITY_PASS_RELEVANT/RELEVANT_ROWS),fmt=PCT6)
autowidth(ws,[12,12,12,12,14,14,14,14,16,12,16,12,12,22]); wrap_all(ws,1); ws.freeze_panes="A4"

# Multilingual orchestration sheet
ws=wb.create_sheet("多语言版本编排")
vh=["条目ID","目标语言","市场范围","生效语言","母版版本","目标版本","版本差","已对齐","翻译状态","复审状态","依赖状态","发布别名","编排批次","编排结论"]
ws.cell(1,1,f"{ENTITY} · zh-CN母版到es-MX/es-CL版本编排").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(vh))
for j,h in enumerate(vh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,v in enumerate(VERSIONS):
    row=idx+4
    dep_ok = v["aligned"] and v["translation_status"] == "已完成"
    if not v["relevant"]: decision="非生效市场"
    elif not v["aligned"]: decision="版本回退阻断"
    elif v["translation_status"] != "已完成": decision="翻译未完成"
    else: decision="可编排"
    vals=[v["entry"],v["locale"],v["scope"],
      (f'=IF(OR(C{row}="MX+CL",AND(C{row}="MX",B{row}="es-MX"),AND(C{row}="CL",B{row}="es-CL")),"是","否")',"是" if v["relevant"] else "否"),
      v["master_version"],v["target_version"],(f"=E{row}-F{row}",v["version_gap"]),(f"=IF(G{row}=0,1,0)",1 if v["aligned"] else 0),
      v["translation_status"],v["reviewer_status"],
      (f'=IF(AND(H{row}=1,I{row}="已完成"),"依赖闭合","待对齐")',"依赖闭合" if dep_ok else "待对齐"),
      v["publish_alias"],v["batch"],
      (f'=IF(D{row}="否","非生效市场",IF(H{row}=0,"版本回退阻断",IF(I{row}<>"已完成","翻译未完成","可编排")))',decision)]
    fmts={5:INT,6:INT,7:INT,8:INT}
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=fmts.get(j))
put(ws,78,1,"版本编排闭合校验",bold=True); ws.merge_cells("A78:F78")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,79,j,h,bold=True,fill=HDR)
version_checks=[
 ("语言行总数","=COUNTA(A4:A75)",72,'=COUNTIF(D4:D75,"是")+COUNTIF(D4:D75,"否")',72,"每个条目两个目标语言"),
 ("生效语言行","=COUNTIF(D4:D75,\"是\")",70,"=70",70,"36×2扣除2个非生效语言"),
 ("已对齐生效行","=SUMIFS(H4:H75,D4:D75,\"是\")",69,'=COUNTIF(D4:D75,"是")-COUNTIFS(D4:D75,"是",H4:H75,0)',69,"E-022/es-MX版本落后"),
 ("翻译完成生效行","=COUNTIFS(D4:D75,\"是\",I4:I75,\"已完成\")",70,'=COUNTIF(D4:D75,"是")',70,"翻译完成率100%"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(version_checks,80):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
put(ws,85,1,"生效语言版本对齐率",bold=True); put(ws,85,2,(f"=SUMIFS(H4:H75,D4:D75,\"是\")/COUNTIF(D4:D75,\"是\")",ALIGNED_RELEVANT/RELEVANT_ROWS),fmt=PCT6)
autowidth(ws,[12,12,12,12,12,12,10,10,14,14,14,22,14,18]); wrap_all(ws,1); ws.freeze_panes="A4"

# Channel activation matrix
ws=wb.create_sheet("渠道生效矩阵")
chh=["条目ID","市场范围","受众","渠道代码","渠道名称","市场","渠道类型","元数据缺失数","条目结论","激活状态","首次暴露波次","目标标记","激活标记","阻断标记","范围说明"]
ws.cell(1,1,f"{ENTITY} · 条目×渠道目标范围与激活矩阵").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(chh))
for j,h in enumerate(chh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,c in enumerate(CHANNELS):
    row=idx+4
    vals=[c["entry"],c["scope"],c["audience"],c["channel"],c["channel_name"],c["market"],c["channel_type"],
      (f"=IFERROR(VLOOKUP(A{row},'条目准入明细'!$A$4:$AA$39,10,FALSE),0)",c["metadata_missing"]),
      (f"=IFERROR(VLOOKUP(A{row},'条目准入明细'!$A$4:$AA$39,27,FALSE),\"\")",c["decision"]),
      (f'=IF(I{row}="首发准入","进入灰度","阻断待修")',c["activation"]),
      (f'=IF(J{row}<>"进入灰度","暂不入列",IF(D{row}="AGENT_CONSOLE","W0",IF(OR(D{row}="MX_APP",D{row}="MX_WEB"),"W1","W2")))',c["first_wave"]),
      1,
      (f'=IF(J{row}="进入灰度",1,0)',c["active"]),
      (f"=1-M{row}",c["withheld"]),
      (f'=IF(J{row}="进入灰度","首发灰度范围","待修复或阻断")',"首发灰度范围" if c["active"] else "待修复或阻断")]
    fmts={8:INT,12:INT,13:INT,14:INT}
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=fmts.get(j))
put(ws,247,1,"渠道赋值闭合校验",bold=True); ws.merge_cells("A247:F247")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,248,j,h,bold=True,fill=HDR)
channel_checks=[
 ("目标赋值总数","=COUNTA(A4:A243)",240,"=SUM(M4:M243)+SUM(N4:N243)",240,"进入灰度+阻断待修=目标赋值"),
 ("灰度激活赋值","=SUM(M4:M243)",165,'=COUNTIF(J4:J243,"进入灰度")',165,"首发准入条目的目标渠道"),
 ("阻断待修赋值","=SUM(N4:N243)",75,'=COUNTIF(J4:J243,"阻断待修")',75,"非首发准入条目的目标渠道"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(channel_checks,249):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
put(ws,253,1,"分渠道统计",bold=True); ws.merge_cells("A253:E253")
for j,h in enumerate(["渠道代码","目标赋值","激活赋值","阻断赋值","激活率"],1): put(ws,254,j,h,bold=True,fill=HDR)
TARGET_BY_CHANNEL=Counter(c["channel"] for c in CHANNELS)
for row,ch in enumerate(CHANNEL_ORDER,255):
    vals=[ch,(f'=COUNTIF($D$4:$D$243,A{row})',TARGET_BY_CHANNEL[ch]),(f'=COUNTIFS($D$4:$D$243,A{row},$J$4:$J$243,"进入灰度")',ACTIVE_BY_CHANNEL[ch]),(f'=B{row}-C{row}',TARGET_BY_CHANNEL[ch]-ACTIVE_BY_CHANNEL[ch]),(f'=C{row}/B{row}',ACTIVE_BY_CHANNEL[ch]/TARGET_BY_CHANNEL[ch])]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==5 else INT if j in (2,3,4) else None)
put(ws,263,1,"合计",bold=True); put(ws,263,2,("=SUM(B255:B261)",240),fmt=INT,bold=True); put(ws,263,3,("=SUM(C255:C261)",165),fmt=INT,bold=True); put(ws,263,4,("=SUM(D255:D261)",75),fmt=INT,bold=True); put(ws,263,5,("=C263/B263",165/240),fmt=PCT6,bold=True)
autowidth(ws,[12,12,14,16,28,14,16,14,16,14,14,10,10,10,22]); wrap_all(ws,1); ws.freeze_panes="A4"

# Gray release orchestration
ws=wb.create_sheet("灰度发布编排")
gh=["波次","开始日","流量比例","范围","准入条目数","新增渠道赋值","累计覆盖赋值","护栏指标","方向","阈值","预演观测","护栏结果","观察小时","回滚负责人","发布决策"]
ws.cell(1,1,f"{ENTITY} · W0-W3灰度发布编排与护栏").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(gh))
for j,h in enumerate(gh,1): put(ws,3,j,h,bold=True,fill=HDR)
def wave_count_expr(w):
    return f'COUNTIFS(\'渠道生效矩阵\'!$J$4:$J$243,"进入灰度",\'渠道生效矩阵\'!$K$4:$K$243,"{w}")'
for idx,(wave,start,traffic,scope,metric,direction,threshold,observed,hold,owner) in enumerate(WAVE_ROWS):
    row=idx+4
    cumulative_expected=sum(WAVE_ASSIGN[w] for w in ("W0","W1","W2") if w <= wave) if wave != "W3" else CHANNEL_ACTIVE
    # Lexicographic W0/W1/W2 order matches wave order; W3 adds no new first-exposure channel.
    if wave == "W0": cumexpr=wave_count_expr("W0")
    elif wave == "W1": cumexpr=wave_count_expr("W0")+"+"+wave_count_expr("W1")
    else: cumexpr=wave_count_expr("W0")+"+"+wave_count_expr("W1")+"+"+wave_count_expr("W2")
    guard_ok = (observed >= threshold) if direction == "越高越好" else (observed <= threshold)
    vals=[wave,start,float(traffic),scope,
      (f'=COUNTIF(\'条目准入明细\'!$AA$4:$AA$39,"首发准入")',CNT["首发准入"]),
      (f"={wave_count_expr(wave)}",WAVE_ASSIGN.get(wave,0)),
      (f"={cumexpr}",cumulative_expected),
      metric,direction,float(threshold),float(observed),
      (f'=IF(I{row}="越高越好",IF(K{row}>=J{row},1,0),IF(K{row}<=J{row},1,0))',1 if guard_ok else 0),
      hold,owner,
      (f'=IF(L{row}=1,"按门槛进入下一波","暂停扩量")',"按门槛进入下一波" if guard_ok else "暂停扩量")]
    fmts={2:"yyyy-mm-dd",3:PCT6,5:INT,6:INT,7:INT,10:PCT6,11:PCT6,12:INT,13:INT}
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=fmts.get(j))
put(ws,10,1,"灰度闭合校验",bold=True); ws.merge_cells("A10:F10")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,11,j,h,bold=True,fill=HDR)
gray_checks=[
 ("首次暴露赋值","=SUM(F4:F7)",165,"='渠道生效矩阵'!B250",165,"W0+W1+W2=渠道激活赋值"),
 ("W2后累计覆盖","=G6",165,"='渠道生效矩阵'!B250",165,"W3只扩流量不新增渠道"),
 ("准入条目","=COUNTIF('条目准入明细'!AA4:AA39,\"首发准入\")",24,"=24",24,"首发准入条目逐波不变"),
 ("暂停扩量波次","=COUNTIF(O4:O7,\"暂停扩量\")",1,"=1",1,"W3回滚演练未全覆盖"),
 ("W3观测=回滚覆盖","=K7",0.875,"='回滚预案核验'!B18",0.875,"W3护栏观测=回滚演练覆盖率"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(gray_checks,12):
    ratio_row = row == 16
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=PCT6 if ratio_row else INT); put(ws,row,3,(rf,rv),fmt=PCT6 if ratio_row else INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2 if ratio_row else INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[10,14,14,42,14,16,16,24,12,14,14,12,12,18,20]); wrap_all(ws,1); ws.freeze_panes="A4"

# Rollback readiness sheet
ws=wb.create_sheet("回滚预案核验")
rh=["回滚单元","范围","触发条件","回滚动作","RTO分钟","演练状态","负责人","证据完整","就绪标记","核验结论"]
ws.cell(1,1,f"{ENTITY} · 首发回滚预案逐单元核验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(rh))
for j,h in enumerate(rh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,r in enumerate(ROLLBACK_ROWS):
    row=idx+4
    unit,scope,trigger,action,rto,drill,owner=r
    evidence = drill == "演练通过" and bool(owner) and bool(trigger) and bool(action)
    ready = evidence and 0 < rto <= 30
    vals=[unit,scope,trigger,action,rto,drill,owner,
      (f'=IF(AND(F{row}="演练通过",G{row}<>"",C{row}<>"",D{row}<>""),1,0)',1 if evidence else 0),
      (f'=IF(AND(H{row}=1,E{row}<=30,E{row}>0),1,0)',1 if ready else 0),
      (f'=IF(I{row}=1,"就绪","补齐演练")',"就绪" if ready else "补齐演练")]
    fmts={5:INT,8:INT,9:INT}
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=fmts.get(j))
put(ws,14,1,"回滚就绪汇总",bold=True); ws.merge_cells("A14:D14")
summary_rb=[
 (15,"就绪单元",("=SUM(I4:I11)",RB_READY),INT),
 (16,"待补单元",("=8-B15",RB_PENDING),INT),
 (17,"最大RTO分钟",("=MAX(E4:E11)",RB_MAX_RTO),INT),
 (18,"演练覆盖率",("=B15/8",RB_READY/len(ROLLBACK_ROWS)),PCT6),
]
for row,label,val,fmt in summary_rb:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
put(ws,20,1,"核验结论",bold=True)
put(ws,20,2,(f'=IF(B15=8,"全部回滚单元就绪","RB-08全量别名撤回演练未完成，W3不得进入100%流量")',"RB-08全量别名撤回演练未完成，W3不得进入100%流量"))
autowidth(ws,[12,18,56,60,12,14,18,12,12,24]); wrap_all(ws,1); ws.freeze_panes="A4"

# Change log traceability
ws=wb.create_sheet("变更日志追溯")
lh=["日志ID","条目ID","发布别名","母版版本","目标语言版本","首发结论","通过门槛数","计划波次","变更类型","责任人","变更时间","证据链","回滚映射"]
ws.cell(1,1,f"{ENTITY} · LATAM-ES-2026.01首发变更日志").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(lh))
for j,h in enumerate(lh,1): put(ws,3,j,h,bold=True,fill=HDR)
change_type={"首发准入":"首发新增","修复后准入":"阻断待补","西语复审阻断":"语言退回","版本对齐阻断":"版本冻结","合规暂缓":"合规阻断"}
evidence_map={"首发准入":"六门槛通过+渠道矩阵+灰度护栏","修复后准入":"缺口字段+补正责任人+SLA","西语复审阻断":"语言行评分+错误数+复审状态","版本对齐阻断":"母版/目标版本差+依赖快照","合规暂缓":"合规状态+监管口径证据"}
for idx,e in enumerate(MVALUES):
    row=idx+4; src=idx+4
    vrows=[v for v in VERSIONS if v["entry"]==e["id"] and v["relevant"]]
    ver_text="/".join(f"{v['locale']}:v{v['target_version']}" for v in vrows)
    vals=[f"CL-{idx+1:03d}",
      (f"='条目准入明细'!A{src}",e["id"]),"LATAM-ES-2026.01",e["master_version"],ver_text,
      (f"='条目准入明细'!AA{src}",e["result"]),
      (f"='条目准入明细'!Z{src}",e["pass_count"]),
      (f"='条目准入明细'!AE{src}",e["wave_plan"]),
      (f'=IF(F{row}="首发准入","首发新增",IF(F{row}="修复后准入","阻断待补",IF(F{row}="西语复审阻断","语言退回",IF(F{row}="版本对齐阻断","版本冻结","合规阻断"))))',change_type[e["result"]]),
      (f"='条目准入明细'!AC{src}",e["owner"]),FREEZE,
      (f'=IF(F{row}="首发准入","{evidence_map["首发准入"]}",IF(F{row}="修复后准入","{evidence_map["修复后准入"]}",IF(F{row}="西语复审阻断","{evidence_map["西语复审阻断"]}",IF(F{row}="版本对齐阻断","{evidence_map["版本对齐阻断"]}","{evidence_map["合规暂缓"]}"))))',evidence_map[e["result"]]),
      (f'=IF(F{row}="首发准入","RB-01~RB-08按激活渠道","暂不进激活渠道；RB-08挂起")',"RB-01~RB-08按激活渠道" if e["result"]=="首发准入" else "暂不进激活渠道；RB-08挂起")]
    fmts={4:INT,7:INT,11:"yyyy-mm-dd"}
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=fmts.get(j))
put(ws,42,1,"变更日志闭合校验",bold=True); ws.merge_cells("A42:F42")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,43,j,h,bold=True,fill=HDR)
log_checks=[
 ("日志行数","=COUNTA(B4:B39)",36,"=COUNTA('条目准入明细'!A4:A39)",36,"每个条目一条首发变更日志"),
 ("首发新增",'=COUNTIF(I4:I39,"首发新增")',CNT["首发准入"],'=COUNTIF(\'条目准入明细\'!AA4:AA39,"首发准入")',CNT["首发准入"],"日志类型=首发结论"),
 ("阻断与退回","=36-COUNTIF(I4:I39,\"首发新增\")",36-CNT["首发准入"],'=36-COUNTIF(\'条目准入明细\'!AA4:AA39,"首发准入")',36-CNT["首发准入"],"非准入条目均有阻断日志"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(log_checks,44):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,12,22,12,30,16,12,16,14,18,14,44,34]); wrap_all(ws,1); ws.freeze_panes="A4"

# Cost statistics and reconciliation
ws=wb.create_sheet("成本统计与勾稽")
fh=["条目ID","翻译成本","审核成本","合规适配成本","成本合计","明细表成本合计","差异","类目","市场范围","首发结论"]
ws.cell(1,1,f"{ENTITY} · 冷启动本地化成本统计与勾稽").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(fh))
for j,h in enumerate(fh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,e in enumerate(MVALUES):
    row=idx+4; src=idx+4
    vals=[e["id"],
      (f"='条目准入明细'!AF{src}",float(e["translation_cost"])),
      (f"='条目准入明细'!AG{src}",float(e["review_cost"])),
      (f"='条目准入明细'!AH{src}",float(e["regulatory_cost"])),
      (f"=ROUND(SUM(B{row}:D{row}),2)",float(e["total_cost"])),
      (f"='条目准入明细'!AI{src}",float(e["total_cost"])),
      (f"=ROUND(E{row}-F{row},2)",0.0),
      e["category"],e["scope"],(f"='条目准入明细'!AA{src}",e["result"])]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=NUM2 if j in (2,3,4,5,6,7) else None)
put(ws,40,1,"合计",bold=True)
for col,val in [(2,float(COST_TR)),(3,float(COST_RV)),(4,float(COST_RG)),(5,float(COST_TOTAL)),(6,float(COST_TOTAL)),(7,0.0)]:
    L=get_column_letter(col); put(ws,40,col,(f"=SUM({L}4:{L}39)",val),fmt=NUM2,bold=True)
put(ws,43,1,"成本中心汇总",bold=True); ws.merge_cells("A43:E43")
for j,h in enumerate(["成本中心","金额","占比","明细合计","勾稽差"],1): put(ws,44,j,h,bold=True,fill=HDR)
cost_rows=[
 ("翻译成本","=B40",float(COST_TR),"AF"),("审核成本","=C40",float(COST_RV),"AG"),("合规适配成本","=D40",float(COST_RG),"AH")]
for row,(name,formula,val,source_col) in enumerate(cost_rows,45):
    put(ws,row,1,name); put(ws,row,2,(formula,val),fmt=NUM2); put(ws,row,3,(f"=B{row}/$B$48",val/float(COST_TOTAL)),fmt=PCT6)
    put(ws,row,4,(f"=SUM('条目准入明细'!${source_col}$4:${source_col}$39)",val),fmt=NUM2); put(ws,row,5,(f"=ROUND(B{row}-D{row},2)",0.0),fmt=NUM2)
put(ws,48,1,"总成本",bold=True); put(ws,48,2,("=SUM(B45:B47)",float(COST_TOTAL)),fmt=NUM2,bold=True); put(ws,48,3,("=SUM(C45:C47)",1.0),fmt=PCT6,bold=True); put(ws,48,4,("=SUM('条目准入明细'!$AI$4:$AI$39)",float(COST_TOTAL)),fmt=NUM2,bold=True); put(ws,48,5,("=ROUND(B48-D48,2)",0.0),fmt=NUM2,bold=True)
put(ws,51,1,"成本勾稽校验",bold=True); ws.merge_cells("A51:F51")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,52,j,h,bold=True,fill=HDR)
fin_checks=[
 ("分项合计","=B40+C40+D40",float(COST_TOTAL),"=E40",float(COST_TOTAL),"翻译+审核+合规=成本合计"),
 ("逐条合计","=E40",float(COST_TOTAL),"=F40",float(COST_TOTAL),"本表重算=条目明细"),
 ("成本占比","=SUM(C45:C47)",1.0,"=1",1.0,"三项成本占比合计100%"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(fin_checks,53):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0.0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,14,14,16,14,16,12,16,12,16]); wrap_all(ws,1); ws.freeze_panes="A4"

# Audit notes and source snapshots
ws=wb.create_sheet("口径与快照")
ws.cell(1,1,f"{ENTITY} · 首发口径说明与源数据快照").font=TF; ws.merge_cells("A1:N1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("冷启动边界","拉美知识库零基线首发；核验对象是完整初始目录，不是成熟市场月度增量"),
 ("优先级","合规暂缓→版本对齐阻断→西语复审阻断→修复后准入→首发准入"),
 ("西语门槛","生效语言行质量分≥88.0、严重术语错误=0、轻微错误≤2，且翻译与复审均完成"),
 ("版本对齐","目标语言版本必须等于zh-CN母版版本；en-US枢轴只作审校证据"),
 ("渠道扩张","市场范围与受众推导目标渠道；元数据缺失不抹除目标范围，但阻断激活"),
 ("灰度","W0内部零流量、W1墨西哥10%、W2两国30%、W3两国100%；W3必须满足回滚演练覆盖"),
 ("回滚","任一渠道可独立回滚；全量别名撤回必须单独演练"),
 ("统计","百分比格式0.000000%；计数与金额勾稽差为0"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(15,1,"条目主数据快照（附件02只读镜像）").font=TF; ws.merge_cells("A15:N15")
snap_headers=["条目ID","类目","西语标题","中文主题","市场范围","受众","母版版本","事实源状态","合规状态","品牌错误","渠道缺失","翻译成本","审核成本","合规成本"]
for j,h in enumerate(snap_headers,1): put(ws,16,j,h,bold=True,fill=HDR)
for row,e in enumerate(MVALUES,17):
    vals=[e["id"],e["category"],e["title_es"],e["topic_zh"],e["scope"],e["audience"],e["master_version"],e["source_status"],e["regulatory_status"],e["brand_errors"],e["channel_missing"],float(e["translation_cost"]),float(e["review_cost"]),float(e["regulatory_cost"])]
    fmts={7:INT,10:INT,11:INT,12:NUM2,13:NUM2,14:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(55,1,"多语言版本快照（附件03只读镜像）").font=TF; ws.merge_cells("A55:I55")
for j,h in enumerate(["条目ID","目标语言","母版版本","目标版本","翻译状态","复审状态","复审评分","严重错误","轻微错误"],1): put(ws,56,j,h,bold=True,fill=HDR)
for row,v in enumerate(VERSIONS,57):
    vals=[v["entry"],v["locale"],v["master_version"],v["target_version"],v["translation_status"],v["reviewer_status"],float(v["reviewer_score"]),v["critical_errors"],v["minor_errors"]]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=NUM2 if j==7 else INT if j in (3,4,8,9) else None)
ws.cell(131,1,"灰度与回滚快照（附件05只读镜像）").font=TF; ws.merge_cells("A131:G131")
for j,h in enumerate(["波次/单元","开始日/范围","流量/触发","护栏/动作","阈值/RTO","观测/演练","负责人"],1): put(ws,132,j,h,bold=True,fill=HDR)
for row,(wave,start,traffic,scope,metric,direction,threshold,observed,hold,owner) in enumerate(WAVE_ROWS,133):
    vals=[wave,start,float(traffic),scope,float(threshold),float(observed),owner]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt="yyyy-mm-dd" if j==2 else PCT6 if j in (3,5,6) else None)
for row,r in enumerate(ROLLBACK_ROWS,138):
    vals=[r[0],r[1],r[2],r[3],r[4],r[5],r[6]]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=INT if j==5 else None)
autowidth(ws,[22,28,48,30,14,14,14,16,14,12,12,14,14,14]); wrap_all(ws,1)

# Save and independent readback validation.
name="拉美西语知识库冷启动首发报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
formula_semantics_max_error=validate_formula_semantics(wb)
save_cached(wb,path)
wv=openpyxl.load_workbook(path,data_only=True); wf=openpyxl.load_workbook(path,data_only=False)
actual_formulas=sum(1 for s in wf for row in s for c in row if c.data_type=="f")
assert actual_formulas == formula_count,(actual_formulas,formula_count)
errors=[]
for (s,coord),exp in EXPECT.items():
    got=wv[s][coord].value
    if isinstance(got,datetime): got=float(to_excel(got.date()))
    elif isinstance(got,date): got=float(to_excel(got))
    ok=(got == exp) if isinstance(exp,str) else (got is not None and abs(float(got)-float(exp)) < 1e-8)
    if not ok: errors.append((s,coord,exp,got))
assert not errors,errors[:10]
# Recompute final decisions from read-back evidence fields.
detail=wv["条目准入明细"]
for idx,e in enumerate(MVALUES,4):
    g3=detail.cell(idx,22).value
    g5=detail.cell(idx,24).value
    g2=detail.cell(idx,21).value
    pc=detail.cell(idx,26).value
    expected="合规暂缓" if g3=="未通过" else "版本对齐阻断" if g5=="未通过" else "西语复审阻断" if g2=="未通过" else "修复后准入" if pc<6 else "首发准入"
    assert expected == detail.cell(idx,27).value,(idx,expected,detail.cell(idx,27).value)
assert sum(wv["条目准入明细"].cell(r,26).value for r in range(4,40)) == TOTAL_PASS
assert all(wv["成本统计与勾稽"].cell(r,4).value == 0 for r in range(53,56))
# XML cache presence.
ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"; cached=0
with zipfile.ZipFile(path) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root=ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None,(fn,c.attrib)
                    cached += 1
assert cached == formula_count,(cached,formula_count)

# ---------- stats, spec, docs and forbidden-brand scan ----------
ids_text={s:"、".join(e["id"] for e in MVALUES if e["result"]==s) for s in DECISION_ORDER}
crit_ids={k:"、".join(e["id"] for e in MVALUES if not e["criteria"][k]) or "无" for k,_n,_d in GATES}
RESULT_PCT={s:pct6(D(CNT[s])/D(len(MVALUES))) for s in DECISION_ORDER}
CRIT_PCT={k:pct6(D(CRIT_PASS[k])/D(len(MVALUES))) for k,_n,_d in GATES}
TODAY=date.today().isoformat()
NONPASS_CASES={e["id"]:{"result":e["result"],"failed_gates":e["failed_gates"]} for e in MVALUES if e["result"]!="首发准入"}

stats_core={
 "entry_total":len(MVALUES),"gate_count":len(GATES),"gate_evaluations":TOTAL_CRIT,
 "gate_pass_total":TOTAL_PASS,"gate_fail_total":TOTAL_FAIL,
 "result_counts":{s:CNT[s] for s in DECISION_ORDER},"result_ids":{s:ids_text[s].split("、") if ids_text[s] else [] for s in DECISION_ORDER},
 "result_pct6":RESULT_PCT,"gates_pass_counts":CRIT_PASS,"gates_fail_counts":CRIT_FAIL,"gates_pass_pct6":CRIT_PCT,"gates_fail_ids":crit_ids,
 "pass_count_distribution":{str(k):PASS_DIST[k] for k in sorted(PASS_DIST,reverse=True)},
 "locale_rows_total":len(VERSIONS),"locale_rows_relevant":RELEVANT_ROWS,"locale_rows_irrelevant":IRRELEVANT_ROWS,
 "locale_aligned_relevant":ALIGNED_RELEVANT,"locale_translation_done_relevant":TRANSLATION_DONE_RELEVANT,
 "locale_review_approved_relevant":APPROVED_RELEVANT,"locale_quality_pass_relevant":QUALITY_PASS_RELEVANT,"locale_quality_fail_relevant":QUALITY_FAIL_RELEVANT,
 "locale_alignment_pct6":pct6(D(ALIGNED_RELEVANT)/D(RELEVANT_ROWS)),"locale_quality_pass_pct6":pct6(D(QUALITY_PASS_RELEVANT)/D(RELEVANT_ROWS)),
 "quality_score_min":min(SCORES),"quality_score_max":max(SCORES),"quality_score_mean":SCORE_MEAN,"quality_score_stdev":SCORE_STDEV,
 "channel_assignments_total":CHANNEL_TOTAL,"channel_assignments_active":CHANNEL_ACTIVE,"channel_assignments_withheld":CHANNEL_WITHHELD,
 "channel_activation_pct6":pct6(D(CHANNEL_ACTIVE)/D(CHANNEL_TOTAL)),"target_by_channel":dict(TARGET_BY_CHANNEL),"active_by_channel":dict(ACTIVE_BY_CHANNEL),
 "wave_first_exposure_assignments":WAVE_ASSIGN,"wave_cumulative_assignments":{"W0":WAVE_ASSIGN["W0"],"W1":WAVE_ASSIGN["W0"]+WAVE_ASSIGN["W1"],"W2":CHANNEL_ACTIVE,"W3":CHANNEL_ACTIVE},
 "rollback_units_total":len(ROLLBACK_ROWS),"rollback_ready":RB_READY,"rollback_pending":RB_PENDING,"rollback_ready_pct6":pct6(D(RB_READY)/D(len(ROLLBACK_ROWS))),"rollback_max_rto_minutes":RB_MAX_RTO,
 "translation_cost_total":float(COST_TR),"review_cost_total":float(COST_RV),"regulatory_cost_total":float(COST_RG),"localization_cost_total":float(COST_TOTAL),
 "nonpass_cases":NONPASS_CASES,
}
CLOSURE_DIFFS={
 "result_count":sum(CNT.values())-len(MVALUES),
 "gate_count":(TOTAL_PASS+TOTAL_FAIL)-TOTAL_CRIT,
 "gate_pass_cross":sum(CRIT_PASS.values())-TOTAL_PASS,
 "locale_row_split":RELEVANT_ROWS+IRRELEVANT_ROWS-len(VERSIONS),
 "locale_quality_split":QUALITY_PASS_RELEVANT+QUALITY_FAIL_RELEVANT-RELEVANT_ROWS,
 "channel_activation_split":CHANNEL_ACTIVE+CHANNEL_WITHHELD-CHANNEL_TOTAL,
 "wave_assignment_closure":sum(WAVE_ASSIGN.values())-CHANNEL_ACTIVE,
 "rollback_split":RB_READY+RB_PENDING-len(ROLLBACK_ROWS),
 "cost_components":float(COST_TR+COST_RV+COST_RG-COST_TOTAL),
 "pass_count_distribution":sum(PASS_DIST.values())-len(MVALUES),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc="客服知识与话术工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“商品、政策或高频问题变化”启动，编排原子Skill并交付“形成准确、可用、可追溯的客服知识”。"
roles="客服知识运营、知识库管理员、客服运营经理、客服知识主管、客服培训师"
ability_options="客服知识版本发布 ||| 准入与质量门槛判定 ||| 灰度发布编排 ||| 变更日志与回滚预案 ||| 渠道生效范围管理 ||| 西语审核门槛执行 [6/6]"

prompt=f"""你是{ENTITY}客服知识运营。棉朵BloomBaby进入墨西哥、智利两个拉美新市场，西语客服知识库为零基线冷启动。2026-01-20为内容冻结日，需对完整初始目录执行首发准入核验，输出《拉美西语知识库冷启动首发报告.xlsx》，供首发审批、渠道扩量、西语复审、版本对齐和回滚演练使用。

现提供：附件01首发任务书与准入门规；附件02西语条目主清单（36个条目，含市场范围、受众、母版版本、事实源、合规、品牌术语、渠道元数据和成本输入）；附件03多语言版本与西语评分台账（zh-CN母版、es-MX/es-CL目标版本、翻译/复审状态、评分与错误数）；附件04渠道生效范围矩阵；附件05灰度发布与回滚预案。

请完成：①按六门槛逐条核验：G1事实源完整、G2西语质量门槛、G3本地合规适配、G4品牌与产品事实、G5多语言版本对齐、G6渠道元数据完整；②西语质量分按复审45%+术语35%+流畅度20%计算，门槛为88.0分，严重术语错误必须为0、轻微错误不得超过2个，翻译和复审均完成才算语言行闭合；③核验zh-CN母版到es-MX/es-CL的版本差，单市场条目只判定生效语言，en-US枢轴只作审校证据；④按市场范围和受众推导墨西哥App/Web/WhatsApp、智利App/Web/WhatsApp及拉美客服工作台的生效范围，区分目标范围与实际激活；⑤编排W0内部零流量、W1墨西哥10%、W2两国30%、W3两国100%的灰度链路，逐波核对护栏指标；⑥逐单元核验回滚触发、动作、RTO、演练状态和负责人，输出变更日志字段、阻断判例、修复路径和发布建议，并完成条目、门槛、语言、渠道、成本和回滚闭合校验。

注意：本题是拉美新市场冷启动首发，不是成熟市场月度例行灰度，也不是大促期间紧急热修；核验对象是完整初始目录。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；36个条目×6门槛=216项判定必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《拉美西语知识库冷启动首发报告》目标结论
（{ENTITY} · 墨西哥/智利零基线首发 · 内容冻结日2026-01-20）

一、总体发布结论
36个西语知识条目完成6门槛共216项核验，通过203项、未通过13项。最终结论为首发准入24条、修复后准入7条、西语复审阻断3条、版本对齐阻断1条、合规暂缓1条；五类合计36条，占比为66.666667%/19.444444%/8.333333%/2.777778%/2.777778%。发布建议为W0-W2灰度放行，W3待全量别名回滚演练补齐后再进入100%流量。

二、六门槛核验
G1事实源通过33条，未通过为{crit_ids["G1"]}；G2西语质量通过33条，未通过为{crit_ids["G2"]}；G3本地合规通过35条，仅{crit_ids["G3"]}阻断；G4品牌术语通过33条，未通过为{crit_ids["G4"]}；G5版本对齐通过35条，仅{crit_ids["G5"]}阻断；G6渠道元数据通过34条，未通过为{crit_ids["G6"]}。六门槛通过率为91.666667%/91.666667%/97.222222%/91.666667%/97.222222%/94.444444%。

三、西语审核门槛
es-MX/es-CL共72个目标语言行，其中70行为生效语言、2行为单市场条目的非生效镜像。生效语言中66行通过质量与复审闭合、4行未通过；通过率为94.285714%。E-007/es-MX存在严重术语错误且复审未完成，E-018/es-CL存在严重术语错误且复审未完成，E-029两个生效语言均为轻微错误4个、超过上限2个。质量分门槛88.0分，语言行加权质量分样本标准差为{SCORE_STDEV:.2f}分。

四、多语言版本编排
70个生效语言行中69行目标版本与zh-CN母版一致，版本对齐率为98.571429%；翻译完成70行、复审批准68行。E-022/es-MX目标版本为23而母版版本为24，形成版本回退阻断；该条不得进入发布别名LATAM-ES-2026.01。en-US枢轴只作为审校证据，不作为客户生效语言。

五、渠道生效范围扩张
按市场范围和受众推导目标渠道赋值240行，其中首发准入条目的激活赋值165行、阻断或待修赋值75行，激活率为68.750000%。W0内部客服工作台24行，W1墨西哥App/Web新增48行，W2其余客户渠道新增93行，首次暴露赋值闭合为165行。两国客户条目按六个客户渠道加客服工作台扩张，E-017仅墨西哥、E-018仅智利，E-034为内部客服条目。

六、灰度与回滚
W0检索命中率预演99.200000%≥98.000000%，W1错误答案升级率0.120000%≤0.200000%，W2搜索成功率96.800000%≥96.500000%，三波可按门槛推进。W3回滚演练覆盖率预演87.500000%，未达到100.000000%，暂停扩量。8个回滚单元中7个就绪、1个待补；RB-08全量别名撤回演练未完成，最大RTO为30分钟。

七、成本与勾稽
冷启动本地化总成本为27814.00元，其中翻译16803.00元、审核6411.00元、合规适配4600.00元；分项合计=总成本，逐条重算=明细表，勾稽差均为0.00。所有百分比保留6位小数，金额按Decimal+ROUND_HALF_UP保留2位。"""

steps=[
 "锁定冷启动口径：确认墨西哥/智利零基线首发、内容冻结日、发布别名、六门槛优先级和平台能力选项数量/顺序以领取时为准。",
 "逐条执行六门槛：读取36个条目主数据，判定事实源、合规、品牌术语和渠道元数据，保留每条未通过门槛的证据字段。",
 "复算西语质量：按复审45%+术语35%+流畅度20%计算72个语言行质量分，只在生效语言上判定88.0分、严重错误0、轻微错误≤2和复审完成。",
 "核验多语言编排：逐行比较zh-CN母版版本与es-MX/es-CL目标版本，处理单市场生效语言差异，定位版本回退阻断。",
 "推导渠道并编排灰度：按市场范围和受众生成目标渠道，区分目标范围与激活范围，复核W0/W1/W2/W3流量、护栏和新增渠道赋值闭合。",
 "核验回滚与发布建议：逐单元检查触发、动作、RTO、演练和负责人，输出变更日志、阻断判例、修复路径，并闭合条目、门槛、语言、渠道、成本和回滚统计。",
]

rubrics=[
 ["六门槛逐项准入完整且口径正确",f"36个条目均须完成G1~G6判定，共216项；通过{TOTAL_PASS}项、未通过{TOTAL_FAIL}项；不得用平均分或总分替代逐项门槛","首发准入是多门禁组合，逐项判定决定修复路径、灰度范围和阻断优先级","附件01六门槛规则、交付物条目准入明细/门槛统计与结论",f"G1~G6通过数为{CRIT_PASS['G1']}/{CRIT_PASS['G2']}/{CRIT_PASS['G3']}/{CRIT_PASS['G4']}/{CRIT_PASS['G5']}/{CRIT_PASS['G6']}，合计{TOTAL_PASS}；判定项216，容差±0","允许调整列顺序，但每条目、每门槛和证据字段必须可追溯","只给首发名单、不列六门槛或把门槛合并打分——准入核验失败"],
 ["冷启动首发边界与姊妹题区隔正确","必须识别本题是墨西哥/智利零基线、完整初始目录首发；不得写成成熟市场月度例行灰度或大促紧急热修","场景边界决定版本基线、渠道扩张和发布风险口径；例行灰度是增量成熟市场，热修是冻结期例外","TASK.md场景说明、附件01首发任务书、docs档案区隔说明","答案须出现零基线、拉美新市场、完整初始目录三个要素；不得出现月度例行或大促热修作为主线","允许使用灰度波次，但必须说明这是对首发全量目录的流量编排，不是增量条目发布","把本题写成常规月度发布、只处理少量增量条目或按紧急热修审批——场景理解失败"],
 ["西语审核门槛执行正确",f"72个语言行中70行为生效语言；生效语言66行通过、4行未通过；质量分=复审45%+术语35%+流畅度20%，门槛88.0、严重错误0、轻微错误≤2、复审完成","西语质量是冷启动首发的核心风险，单市场非生效镜像不得误计入条目门槛","附件03西语评分明细、交付物西语质量门槛",f"生效行{RELEVANT_ROWS}、通过{QUALITY_PASS_RELEVANT}、通过率94.285714%；E-007/E-018/E-029判例齐全，容差±0","允许另设语言行矩阵，但必须保留es-MX/es-CL、评分构成、错误数和复审状态","直接把72行全部计入、忽略复审状态或只引用机器翻译分——西语门槛错误"],
 ["多语言版本对齐判定正确",f"生效语言70行中69行版本对齐、对齐率98.571429%；E-022/es-MX目标版本23落后母版24，构成版本对齐阻断","首发别名必须指向同一事实版本；目标语言滞后会让西语客服引用旧政策","附件03多语言版本台账、交付物多语言版本编排",f"生效行70、对齐69、翻译完成70、复审批准68；E-022为唯一版本阻断，容差±0","允许用版本差或对齐标记表达，但必须识别单市场条目只考核生效语言","把en-US枢轴当客户生效版本、忽略目标版本23/24差异或把E-022放入首发——版本编排失败"],
 ["渠道生效范围扩张正确",f"目标渠道赋值240行，激活165行、阻断75行；墨西哥三渠道各34个目标行，智利三渠道各34个目标行，客服工作台36个目标行","新市场首发必须同时管理自助、会话与客服工作台范围；目标范围不等于可激活范围","附件04渠道矩阵、交付物渠道生效矩阵",f"激活率68.750000%；W0/W1/W2首次暴露赋值为{WAVE_ASSIGN['W0']}/{WAVE_ASSIGN['W1']}/{WAVE_ASSIGN['W2']}，合计165，容差±0","允许按渠道或市场另列透视表，但E-017仅MX、E-018仅CL、E-034内部客服不得弄错","把目标范围全部当作已生效、漏掉内部工作台或混淆墨西哥/智利渠道——渠道扩张错误"],
 ["灰度发布编排与护栏判定正确","W0内部零流量、W1墨西哥10%、W2两国30%、W3两国100%；W0/W1/W2护栏通过，W3因演练覆盖不足暂停扩量","灰度不是形式排期，必须用可观测护栏控制扩量；首发全量目录仍需分波暴露","附件05灰度波次、交付物灰度发布编排","W0观测99.200000%≥98.000000%；W1观测0.120000%≤0.200000%；W2观测96.800000%≥96.500000%；W3为87.500000%<100.000000%","允许调整展示顺序，但流量比例、方向、阈值和观测值不得改动","只写逐步上线、不列护栏或把W3直接放行——灰度编排失败"],
 ["变更日志与回滚预案核验正确",f"8个回滚单元中{RB_READY}个就绪、{RB_PENDING}个待补；RB-08全量别名撤回演练未完成，最大RTO为{RB_MAX_RTO}分钟","回滚预案必须到单元、触发、动作、RTO、演练和负责人层级，尤其全量别名影响两国渠道","附件05回滚预案、交付物回滚预案核验/变更日志追溯",f"就绪7/8，覆盖率87.500000%；RB-08为唯一待补单元，容差±0","允许增加通知矩阵，但不得用渠道级演练替代全量别名演练","只写可回滚、不列触发阈值/RTO/演练状态，或遗漏RB-08——回滚核验失败"],
 ["发布决策优先级与修复路径正确",f"最终结论为首发{CNT['首发准入']}、修复{CNT['修复后准入']}、西语{CNT['西语复审阻断']}、版本{CNT['版本对齐阻断']}、合规{CNT['合规暂缓']}；优先级为合规→版本→西语→修复→首发","同一条目可能有多类缺口，优先级决定主阻断和后续动作，不能平均或并列冲突结论","附件01优先级与动作、交付物条目准入明细",f"非准入判例：{ids_text['修复后准入']}；{ids_text['西语复审阻断']}；{ids_text['版本对齐阻断']}；{ids_text['合规暂缓']}，容差±0","允许列次要缺口，但最终结论必须互斥且动作、负责人、SLA一致","把E-013合规阻断放入灰度、把E-022只当普通修复或不给修复负责人——决策失败"],
 ["统计闭合、舍入与成本勾稽正确",f"五类结论合计36；六门槛{TOTAL_PASS}+{TOTAL_FAIL}=216；语言行70+2=72；渠道165+75=240；成本27814.00元且分项勾稽差0.00","可审计发布报告必须计数闭合、金额可复算、精度统一","附件01统计口径、交付物成本统计与勾稽/各闭合校验表",f"翻译16803.00+审核6411.00+合规4600.00=27814.00；百分比6位小数，勾稽差0.00","允许增加校验项，但不得改变分母、互斥分类、金额精度或百分比精度","百分比只保留2位、类别重叠、成本分项不等于总额或勾稽差非零——统计错误"],
 ["拉美冷启动治理洞察与执行建议（加分项）","提出至少1条基于实算结果的治理建议，例如优先补做RB-08全量别名撤回演练、集中处理3条西语复审阻断、把7条修复后准入纳入96小时补正队列，或对E-022建立母版改动自动回刷机制","加分项考察把首发底稿转化为新市场知识治理和发布排期决策的能力","交付物发布决策总览、灰度发布编排、回滚预案核验","建议必须引用具体条目、行数、金额、比例或波次，不得为空泛表述","允许其他等价洞察，如按渠道激活率68.750000%拆解释放风险或复盘E-013合规阻断","只复述结论、无数据支撑，或建议绕过合规/回滚门槛直接全量发布——不构成加分"],
]

spec={
 "tid":TID,"s2":"客服知识与话术工作流","s3":"发布客服知识版本","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4,5],
 "qualification":"8年客服知识运营、知识库治理与多语言发布经验，主导过拉美新市场西语知识库冷启动、零基线首发目录准入、多语言版本编排、渠道生效范围扩张、灰度护栏设计和回滚预案演练；熟悉es-MX/es-CL本地化差异、zh-CN母版版本对齐、墨西哥/智利合规红线、知识别名发布与变更日志追溯；能够把条目级证据台账转化为可审计、可复算、可执行的知识版本首发报告。",
 "prompt":prompt,
 "attach_list":"附件01_首发任务书与准入门规.xlsx；附件02_西语条目主清单.xlsx；附件03_多语言版本与西语评分台账.xlsx；附件04_渠道生效范围矩阵.xlsx；附件05_灰度发布与回滚预案.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为拉美冷启动首发不是单表状态检查。附件01固化六门槛、判定优先级、西语质量阈值和统计闭合口径；附件02提供36个首发条目的市场范围、受众、母版版本、事实源、合规、品牌术语、渠道元数据和成本输入；附件03提供72个es-MX/es-CL语言行的目标版本、翻译/复审状态、评分和错误数；附件04提供渠道定义、条目级目标范围推导和扩张规则；附件05提供W0-W3灰度波次、护栏、回滚单元和变更日志字段。缺任一附件，西语门槛、版本对齐、渠道扩张、灰度回滚或成本勾稽均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"拉美西语知识库冷启动首发报告.xlsx（deliverables/，11个工作表：发布决策总览/条目准入明细/门槛统计与结论/西语质量门槛/多语言版本编排/渠道生效矩阵/灰度发布编排/回滚预案核验/变更日志追溯/成本统计与勾稽/口径与快照，真实公式含OOXML缓存）",
 "long_attach2":"交付物含11张工作表：总览给出冻结日、门槛、发布建议和核心数字；条目明细保留36条×6门槛、结论、动作、岗位和SLA；门槛统计表闭合六门槛、五类结论和通过数分布；西语质量表复算72个语言行的加权分、错误和复审闭合；版本表核验母版与目标版本对齐；渠道表区分240行目标范围、165行激活和75行阻断；灰度表联动W0-W3流量、护栏和渠道赋值；回滚表核验8个单元；变更日志表逐条追溯发布别名、版本、责任人、证据链和回滚映射；成本表桥接翻译、审核、合规适配与总成本；快照表保存源数据和口径。该底稿是首发审批、复审退回、渠道扩量和回滚演练的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"客服知识运营"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="客服知识版本发布 \\|\\|\\| 准入与质量门槛判定 \\|\\|\\| 灰度发布编排 \\|\\|\\| 变更日志与回滚预案 \\|\\|\\| 渠道生效范围管理 \\|\\|\\| 西语审核门槛执行 [6/6]"
task_md=f'''---
title: 发布客服知识版本 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 发布客服知识版本 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 客服知识与话术工作流 |
| 三级Skill | 发布客服知识版本 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby进入墨西哥、智利两个拉美新市场。西语客服知识库零基线冷启动，内容冻结日为2026-01-20。任务链路为首发六门槛→西语审核门槛→多语言版本对齐→渠道生效范围扩张→W0-W3灰度编排→变更日志与回滚预案。

## 与同波其他题区隔

- 本题是**拉美新市场冷启动首发**：零基线、西语本地化、完整初始目录。
- T1是成熟市场月度例行灰度：常规量级、增量条目、既有渠道。
- T2是大促紧急热修：冻结期例外、错误政策快速止损。
- 本题可以做灰度流量编排，但灰度对象是首发全量目录，不是月度增量。
- 核心判例为西语复审阻断、版本对齐阻断、合规暂缓、渠道元数据修复和全量别名回滚演练缺口。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一A契约；`ability_pick=[0,1,2,3,4,5]`。能力串保持原文 `[6/6]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 条目：36条；门槛：6项/条；判定项：216项，通过{TOTAL_PASS}项、未通过{TOTAL_FAIL}项。
- 最终结论：首发准入{CNT["首发准入"]}、修复后准入{CNT["修复后准入"]}、西语复审阻断{CNT["西语复审阻断"]}、版本对齐阻断{CNT["版本对齐阻断"]}、合规暂缓{CNT["合规暂缓"]}，合计{sum(CNT.values())}。
- 六门槛通过数：G1 {CRIT_PASS["G1"]}、G2 {CRIT_PASS["G2"]}、G3 {CRIT_PASS["G3"]}、G4 {CRIT_PASS["G4"]}、G5 {CRIT_PASS["G5"]}、G6 {CRIT_PASS["G6"]}。
- 语言行：72行；生效{RELEVANT_ROWS}行、非生效{IRRELEVANT_ROWS}行；版本对齐{ALIGNED_RELEVANT}行；西语质量通过{QUALITY_PASS_RELEVANT}行。
- 渠道：目标赋值{CHANNEL_TOTAL}行；激活{CHANNEL_ACTIVE}行、阻断{CHANNEL_WITHHELD}行；W0/W1/W2首次暴露{WAVE_ASSIGN["W0"]}/{WAVE_ASSIGN["W1"]}/{WAVE_ASSIGN["W2"]}。
- 回滚：{len(ROLLBACK_ROWS)}个单元；就绪{RB_READY}、待补{RB_PENDING}；最大RTO {RB_MAX_RTO}分钟。
- 成本：翻译{COST_TR:.2f}元、审核{COST_RV:.2f}元、合规{COST_RG:.2f}元，总成本{COST_TOTAL:.2f}元，勾稽差0.00。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_首发任务书与准入门规.xlsx、附件02_西语条目主清单.xlsx、附件03_多语言版本与西语评分台账.xlsx、附件04_渠道生效范围矩阵.xlsx、附件05_灰度发布与回滚预案.xlsx
- `deliverables/`（1）：拉美西语知识库冷启动首发报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 发布客服知识版本 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 发布客服知识版本

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 客服知识与话术工作流 |
| 三级Skill | 发布客服知识版本 |
| 场景 | 拉美新市场知识库首次发布：墨西哥/智利、西语冷启动、完整初始目录、渠道扩张、灰度与回滚 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：客服知识版本发布、准入与质量门槛判定、灰度发布编排、变更日志与回滚预案、渠道生效范围管理、西语审核门槛执行。
- ability_pick=[0,1,2,3,4,5]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 内容冻结日：2026-01-20；首发目标日：2026-02-02；全量目标日：2026-02-16。
- 对象：36个西语条目、72个目标语言行、36×6=216项门槛判定。
- 判定优先级：合规暂缓→版本对齐阻断→西语复审阻断→修复后准入→首发准入。
- 西语门槛：加权质量分≥88.0、严重术语错误=0、轻微错误≤2、翻译和复审完成。
- 版本链路：zh-CN母版→en-US枢轴审校→es-MX/es-CL目标语言；en-US不直接生效。
- 渠道链路：墨西哥App/Web/WhatsApp、智利App/Web/WhatsApp、拉美客服工作台。
- 灰度链路：W0内部零流量、W1墨西哥10%、W2两国30%、W3两国100%。

## 与同 s3 姊妹题的实质区隔

- T1=成熟市场月度例行灰度：既有市场、常规量级、增量条目、既有渠道基线。
- T2=大促紧急热修：冻结期例外、错误政策止损、热修审批和回溯。
- 本题T3=拉美新市场冷启动首发：零基线、西语本地化、完整初始目录、首次渠道扩张和首发别名建立。
- 本题不把灰度等同于常规例行发布；灰度是对首发全量目录的风险控制。
- 核心判例为E-013合规暂缓、E-022版本对齐阻断、E-007/E-018/E-029西语复审阻断、RB-08全量别名演练缺口。

## 关键数字（stats.json实算）

- 结论：首发{CNT["首发准入"]}、修复{CNT["修复后准入"]}、西语{CNT["西语复审阻断"]}、版本{CNT["版本对齐阻断"]}、合规{CNT["合规暂缓"]}；合计{sum(CNT.values())}，闭合差{CLOSURE_DIFFS["result_count"]}。
- 判例：首发={ids_text["首发准入"]}；修复={ids_text["修复后准入"]}；西语={ids_text["西语复审阻断"]}；版本={ids_text["版本对齐阻断"]}；合规={ids_text["合规暂缓"]}。
- 门槛：通过{TOTAL_PASS}、未通过{TOTAL_FAIL}，合计{TOTAL_CRIT}；通过数分布为6项{PASS_DIST[6]}条、5项{PASS_DIST[5]}条、4项{PASS_DIST[4]}条。
- 语言：72行=生效{RELEVANT_ROWS}+非生效{IRRELEVANT_ROWS}；版本对齐{ALIGNED_RELEVANT}行、翻译完成{TRANSLATION_DONE_RELEVANT}行、复审批准{APPROVED_RELEVANT}行、质量通过{QUALITY_PASS_RELEVANT}行。
- 渠道：目标{CHANNEL_TOTAL}行=激活{CHANNEL_ACTIVE}+阻断{CHANNEL_WITHHELD}；W0/W1/W2首次暴露{WAVE_ASSIGN["W0"]}/{WAVE_ASSIGN["W1"]}/{WAVE_ASSIGN["W2"]}。
- 回滚：就绪{RB_READY}/{len(ROLLBACK_ROWS)}；覆盖率{RB_READY/len(ROLLBACK_ROWS)*100:.6f}%；最大RTO {RB_MAX_RTO}分钟。
- 成本：翻译{COST_TR:.2f}元、审核{COST_RV:.2f}元、合规{COST_RG:.2f}元，总成本{COST_TOTAL:.2f}元，勾稽差{CLOSURE_DIFFS["cost_components"]:.2f}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_首发任务书与准入门规.xlsx、附件02_西语条目主清单.xlsx、附件03_多语言版本与西语评分台账.xlsx、附件04_渠道生效范围矩阵.xlsx、附件05_灰度发布与回滚预案.xlsx
- deliverables/：拉美西语知识库冷启动首发报告.xlsx（{len(wb.sheetnames)}表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir=os.path.join(ROOT,"docs","tasks"); os.makedirs(doc_dir,exist_ok=True)
doc_path=os.path.join(doc_dir,f"{TID}.md")
open(doc_path,"w",encoding="utf-8").write(doc_md)

BANNED=['朵'+'芽','Do'+'oya','do'+'oya','乐'+'购'+'优'+'品']
def scan_forbidden():
    hits=[]; paths=[]
    for base,dirs,files in os.walk(PKG):
        dirs[:]=[d for d in dirs if d!='__pycache__']
        for fn in files: paths.append(os.path.join(base,fn))
    if os.path.exists(doc_path): paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith('.xlsx'):
            with zipfile.ZipFile(p) as z:
                text='\n'.join(z.read(n).decode('utf-8','ignore') for n in z.namelist() if n.endswith('.xml'))
        else:
            text=open(p,encoding='utf-8',errors='ignore').read()
        for word in BANNED:
            if word in text: hits.append((os.path.relpath(p,PKG),word))
    return hits
brand_hits=scan_forbidden()
assert not brand_hits,brand_hits

stats=dict(stats_core)
stats.update({
 "tid":TID,"generated_date":TODAY,"freeze_date":FREEZE.isoformat(),"publish_target":PUBLISH_TARGET.isoformat(),"full_target":FULL_TARGET.isoformat(),
 "quality_min":float(QUALITY_MIN),"minor_error_max":MINOR_MAX,"critical_error_max":CRITICAL_MAX,
 "entry_summary":{e["id"]:dict(category=e["category"],scope=e["scope"],audience=e["audience"],master_version=e["master_version"],criteria_pass_count=e["pass_count"],failed_gates=e["failed_gates"],result=e["result"],owner=e["owner"],sla_hours=e["sla_hours"],due_date=e["due_date"].isoformat(),total_cost=float(e["total_cost"])) for e in MVALUES},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","results":stats["result_counts"],"gate_pass_total":TOTAL_PASS,"locale_quality_pass_relevant":QUALITY_PASS_RELEVANT,"channel_active":CHANNEL_ACTIVE,"rollback_ready":RB_READY,"localization_cost_total":stats["localization_cost_total"]},ensure_ascii=False))
