#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037538661895979 商家入驻与开店工作流 > 创建商家账户
场景：棉朵BloomBaby 跨境多站点账户矩阵（Amazon全球开店）。
  双主体开户矩阵：国内主体 棉朵（杭州）母婴用品有限公司（BB-CN）承载
  美国/英国/德国/法国站；香港主体 BloomBaby (Hong Kong) Limited（BB-HK）
  承载日本/新加坡/澳洲/阿联酋站。基准日 2025-12-01（双12/圣诞季备战）。
与参考题 7705056625967255331（单主体17家批量开户，店铺重名+三前置暂缓）及
  姊妹题 T1（品牌旗舰店主账号开通，命名3次冲突+对公打款验证）差异：
  - 双主体×8站点矩阵（站点映射MX-05），非单主体批量；
  - 拦截体系为账户级重复（存量重复/站点占用/批内重复三类），非店铺重名驳回；
  - 编号公式 BB-<主体>-<站点>-<流水>，密码取申请编号数字；
  - 子账号按旗舰站点（US/UK/JP=4）/标准站点（DE/FR/SG/AU/AE=3）配置；
  - 激活时限96小时（含法人视频核验），批量上限15。
输入：附件01申请清单（14）、附件02规则MX-01~08、附件03主体资质与站点准入矩阵、
  附件04存量账户与历史申请名录、附件05角色权限与编号模板。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys, datetime as dt

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037538661895979")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

BASE_DATE = dt.date(2025, 12, 1)                 # 创建基准日（双12/圣诞季备战）
ACTIVATE_HOURS = 96                              # MX-08 激活时限96小时（含法人视频核验）
ACTIVATE_DEADLINE = "2025-12-05 23:59"
BATCH_LIMIT = 15                                 # MX-08 单批上限
BRAND = "棉朵BloomBaby"

# ============ 主体（entities） ============
ENTITIES = {
 "BB-CN": "棉朵（杭州）母婴用品有限公司",
 "BB-HK": "BloomBaby (Hong Kong) Limited（棉朵香港）",
}

# ============ 站点准入矩阵（MX-05 映射 + MX-04 站点类型 + 保证金标准） ============
# site_code -> (站点名, 站点类型, 映射主体, 保证金USD, 站点资质要求)
SITES = {
 "US": ("美国站",   "旗舰站点", "BB-CN", 1000, "销售税注册+产品责任险"),
 "UK": ("英国站",   "旗舰站点", "BB-CN",  800, "VAT注册"),
 "DE": ("德国站",   "标准站点", "BB-CN",  800, "VAT注册+EPR包装法"),
 "FR": ("法国站",   "标准站点", "BB-CN",  800, "VAT注册+EPR包装法"),
 "JP": ("日本站",   "旗舰站点", "BB-HK", 1000, "进口商备案(IOR)"),
 "SG": ("新加坡站", "标准站点", "BB-HK",  600, "GST注册"),
 "AU": ("澳洲站",   "标准站点", "BB-HK",  800, "GST注册"),
 "AE": ("阿联酋站", "标准站点", "BB-HK", 1200, "中东进口商备案"),
}
FLAGSHIP = {s for s, v in SITES.items() if v[1] == "旗舰站点"}   # MX-04 旗舰=US/UK/JP

# ============ 附件04 存量账户与历史申请 ============
EXISTING = [
 dict(acct="BB-CN-US-000", ent="BB-CN", site="US", store="BloomBaby旗舰店",
      opened="2024-03-15", status="运营中",
      note="存量账户沿用旧编号规则，不与本批次新编号段冲突"),
 dict(acct="BB-HK-JP-000", ent="BB-HK", site="JP", store="BloomBaby Japan Store",
      opened="2024-11-02", status="运营中",
      note="存量账户沿用旧编号规则，不与本批次新编号段冲突"),
]
HISTORY_REJECTED = [
 dict(rid="RJ-20240819", ent="BB-CN", site="JP", date="2024-08-19",
      reason="站点映射不符：日本站映射主体为BB-HK，CN主体申请被拒",
      followup="改用BB-HK主体申请，2024-11-02开通BB-HK-JP-000"),
]

# ============ 附件01 多站点账户申请清单（14个，入驻审批已通过） ============
# 字段: aid/ent/site/approved(审批通过日期)/dep_req/dep_paid(保证金USD)/qual(站点资质)/store(拟用店铺名)/owner
APPS = [
 dict(aid="AP-2601", ent="BB-CN", site="US", approved="2025-11-20", dep_req=1000, dep_paid=1000,
      qual="通过", store="BloomBaby母婴旗舰店", owner="陈曦"),
 dict(aid="AP-2602", ent="BB-CN", site="UK", approved="2025-11-26", dep_req=800, dep_paid=800,
      qual="通过", store="BloomBaby英国旗舰店", owner="陈曦"),
 dict(aid="AP-2603", ent="BB-CN", site="DE", approved="2025-11-24", dep_req=800, dep_paid=800,
      qual="通过", store="BloomBaby德国旗舰店", owner="林悦"),
 dict(aid="AP-2604", ent="BB-CN", site="FR", approved="2025-11-22", dep_req=800, dep_paid=800,
      qual="通过", store="BloomBaby旗舰店", owner="林悦"),
 dict(aid="AP-2605", ent="BB-CN", site="JP", approved="2025-11-21", dep_req=1000, dep_paid=1000,
      qual="通过", store="棉朵日本母婴店", owner="赵启"),
 dict(aid="AP-2606", ent="BB-CN", site="SG", approved="2025-11-21", dep_req=600, dep_paid=600,
      qual="通过", store="棉朵狮城母婴店", owner="赵启"),
 dict(aid="AP-2607", ent="BB-HK", site="US", approved="2025-11-23", dep_req=1000, dep_paid=1000,
      qual="通过", store="BloomBaby US Store", owner="何静"),
 dict(aid="AP-2608", ent="BB-HK", site="UK", approved="2025-11-25", dep_req=800, dep_paid=800,
      qual="通过", store="BloomBaby UK Store", owner="何静"),
 dict(aid="AP-2609", ent="BB-HK", site="JP", approved="2025-11-25", dep_req=1000, dep_paid=1000,
      qual="通过", store="BloomBaby JP旗舰店", owner="孙萌"),
 dict(aid="AP-2610", ent="BB-HK", site="SG", approved="2025-11-28", dep_req=600, dep_paid=600,
      qual="通过", store="BloomBaby SG Store", owner="孙萌"),
 dict(aid="AP-2611", ent="BB-HK", site="AU", approved="2025-11-27", dep_req=800, dep_paid=500,
      qual="通过", store="BloomBaby澳洲旗舰店", owner="周航"),
 dict(aid="AP-2612", ent="BB-HK", site="AE", approved="2025-11-29", dep_req=1200, dep_paid=1200,
      qual="待复核", store="BloomBaby中东站", owner="周航"),
 dict(aid="AP-2613", ent="BB-CN", site="UK", approved="2025-11-30", dep_req=800, dep_paid=800,
      qual="通过", store="棉朵英伦母婴馆", owner="陈曦"),
 dict(aid="AP-2614", ent="BB-HK", site="SG", approved="2025-11-30", dep_req=600, dep_paid=600,
      qual="通过", store="BloomBaby新加坡店", owner="孙萌"),
]
APP_BY_ID = {a["aid"]: a for a in APPS}
EXISTING_KEY = {(e["ent"], e["site"]): e for e in EXISTING}          # 同主体同站点存量
EXISTING_SITE = {e["site"]: e for e in EXISTING}                     # 站点任一主体存量
EXISTING_STORE_NAMES = {e["store"] for e in EXISTING}                # MX-03 全球查重

def classify(apps):
    """MX-05映射 → MX-07重复拦截 → MX-06三前置；返回 created/deferred/blocked"""
    mapped, blocked = [], []
    for a in apps:
        want = SITES[a["site"]][2]
        if a["ent"] != want:
            occ = EXISTING_SITE.get(a["site"])
            dual = ("；同站点已被%s存量账户%s占用（关联账户风险，双原因）"
                    % (ENTITIES[occ["ent"]], occ["acct"])) if occ else ""
            blocked.append(dict(a=a, kind="站点映射不符",
                reason="站点映射不符：%s映射主体为%s（MX-05）%s" % (SITES[a["site"]][0], want, dual),
                fix="改用%s主体重新提交申请" % want))
            continue
        key = (a["ent"], a["site"])
        if key in EXISTING_KEY:
            e = EXISTING_KEY[key]
            blocked.append(dict(a=a, kind="存量重复",
                reason="同主体同站点已有存量账户%s（开通%s，运营中）" % (e["acct"], e["opened"]),
                fix="同一主体同一站点仅允许一个账户，撤单或沿用存量账户运营"))
            continue
        mapped.append(a)
    # 批内重复：映射符合且非存量重复中，按审批日期先受理优先
    first = {}
    for a in sorted(mapped, key=lambda x: (x["approved"], x["aid"])):
        key = (a["ent"], a["site"])
        if key in first:
            prev = first[key]
            blocked.append(dict(a=a, kind="批内重复",
                reason="同主体同站点本批次重复申请：%s（审批%s）先受理" % (prev["aid"], prev["approved"]),
                fix="以后受理申请自动拦截，撤单处理"))
        else:
            first[key] = a
    alive = list(first.values())
    created, deferred = [], []
    for a in sorted(alive, key=lambda x: (x["approved"], x["aid"])):   # MX-01 审批日期升序
        if a["dep_paid"] < a["dep_req"]:
            deferred.append(dict(a=a, kind="保证金未足额",
                reason="保证金应缴$%d实缴$%d，缺口$%d未足额（MX-06）" % (a["dep_req"], a["dep_paid"], a["dep_req"] - a["dep_paid"]),
                fix="补足$%d后并入下一批次" % (a["dep_req"] - a["dep_paid"])))
            continue
        if a["qual"] != "通过":
            deferred.append(dict(a=a, kind="站点资质待复核",
                reason="站点资质（%s）核验=%s（MX-06）" % (SITES[a["site"]][4], a["qual"]),
                fix="资质复核通过后并入下一批次"))
            continue
        created.append(a)
    return created, deferred, blocked

def rename(store, site, used):
    """MX-03 店铺名全球唯一：撞名加'-站点名站'，仍撞加-2序号"""
    if store not in used:
        return store, ""
    s1 = "%s-%s站" % (store, SITES[site][0].replace("站", ""))
    if s1 not in used:
        return s1, "拟用名与存量店铺同名，加站点后缀"
    i = 2
    while "%s-%d" % (s1, i) in used:
        i += 1
    return "%s-%d" % (s1, i), "加站点后缀仍重名，追加序号"

created, deferred, blocked = classify(APPS)
# MX-01/02 编号与凭据
used_stores = set(EXISTING_STORE_NAMES)
for i, a in enumerate(created, 1):
    ent, site, aid = a["ent"], a["site"], a["aid"]
    a["acct"] = "%s-%s-%03d" % (ent, site, i)          # BB-<主体>-<站点>-<流水>
    a["shop"] = "BB-SHOP-%s-%03d" % (site, i)           # BB-SHOP-<站点>-<同流水>
    a["admin"] = "admin_" + a["acct"].lower().replace("-", "")
    a["passwd"] = "Bloom@%s!" % aid.split("-")[1]        # Bloom@<申请编号数字>!
    a["subs"] = 4 if site in FLAGSHIP else 3             # MX-04
    a["final_store"], a["rename_note"] = rename(a["store"], site, used_stores)
    used_stores.add(a["final_store"])

SUBS_TOTAL = sum(a["subs"] for a in created)
BLOCK_BY_KIND = {}
for b in blocked:
    BLOCK_BY_KIND[b["kind"]] = BLOCK_BY_KIND.get(b["kind"], 0) + 1
# 矩阵覆盖：存量2 + 新建站点
COVERED = {e["site"]: ("存量", e["acct"]) for e in EXISTING}
for a in created:
    COVERED[a["site"]] = ("新建", a["acct"])
DEFER_SITES = {d["a"]["site"] for d in deferred}
RENAMED = [a for a in created if a.get("rename_note")]

# ============ 附件01 多站点账户申请清单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "多站点账户申请清单"
hdr = ["申请编号", "主体编码", "申请主体", "申请站点", "站点类型", "审批通过日期",
       "保证金应缴(USD)", "保证金实缴(USD)", "站点资质核验", "拟用店铺名", "申请人", "批次"]
write_title(ws, "%s · 多站点账户申请清单（11月批次，入驻审批已通过，基准日%s）" % (BRAND, BASE_DATE), len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for a in APPS:
    s = SITES[a["site"]]
    ws.append([a["aid"], a["ent"], ENTITIES[a["ent"]], s[0], s[1], a["approved"],
               a["dep_req"], a["dep_paid"], a["qual"], a["store"], a["owner"], "2025-11批次"])
autowidth(ws, [10, 9, 34, 9, 9, 12, 14, 14, 11, 22, 8, 11]); wrap_all(ws)
ws.append([]); ws.append(["口径说明", "①14个申请均已通过入驻审批，进入账户创建判定；②保证金按站点标准（附件03）应缴；"
 "③站点资质核验=创建闸核验（资料齐全以附件03主体核验为准）；④站点类型：旗舰站点US/UK/JP、标准站点DE/FR/SG/AU/AE。"])
wb.save(os.path.join(ATT, "附件01_多站点账户申请清单.xlsx"))

# ============ 附件02 账户创建规则 MX-01~08 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "账户创建规则"
hdr = ["规则编号", "规则名称", "规则内容", "备注"]
write_title(ws, "%s · 跨境多站点账户创建规则 MX-01~08" % BRAND, 4)
ws.append(hdr); style_header(ws, 2, 4)
rules = [
 ("MX-01", "账户与店铺编号分配",
  "账户编号=BB-<主体编码>-<站点码>-<3位流水>，店铺编号=BB-SHOP-<站点码>-<同流水>；流水按审批通过日期升序连续编号，可创建申请才占号，暂缓与拦截不占号。",
  "主体编码BB-CN/BB-HK；站点码US/UK/DE/FR/JP/SG/AU/AE"),
 ("MX-02", "管理员账号与临时密码生成",
  "管理员账号=admin_＋账户编号小写去连字符；临时密码=Bloom@＋申请编号数字＋!；首次登录强制改密，48小时未登录临时密码失效。",
  "示例：BB-CN-FR-001→admin_bbcnfr001；AP-2604→Bloom@2604!"),
 ("MX-03", "店铺命名唯一性校验",
  "店铺名全球唯一（跨站点查重，防品牌混淆）；与存量名录同名加\"-站点名站\"后缀，仍重名追加-2序号。",
  "查重基准=附件04存量名录+本批次已启用店铺名"),
 ("MX-04", "默认子账号配置",
  "旗舰站点（US/UK/JP）默认子账号4个：运营专员/客服专员/财务专员/仓储物流专员；标准站点（DE/FR/SG/AU/AE）3个：运营专员/客服专员/财务专员；店长角色由系统预置为店铺管理员。",
  "按站点类型固定配置，不按申请子账号数"),
 ("MX-05", "站点-主体映射",
  "美国/英国/德国/法国站映射主体=BB-CN（棉朵杭州）；日本/新加坡/澳洲/阿联酋站映射主体=BB-HK（棉朵香港）；映射不符申请一律拦截，指引改用映射主体重新提交。",
  "映射口径见附件03站点准入矩阵"),
 ("MX-06", "创建前置条件判定",
  "三前置同时满足方可创建：①主体资料齐全（附件03核验全通过）②保证金足额到账（实缴≥站点标准应缴）③站点资质核验=通过；任一不满足暂缓创建，不占编号，补齐后并入下一批次。",
  "保证金缺口=应缴-实缴；资质待复核视同未通过"),
 ("MX-07", "重复开户拦截",
  "三类重复一律拦截：①同主体同站点已有存量账户→存量重复；②同站点任一主体已有账户→站点占用（防关联账户封号，可与映射不符并存为双原因）；③本批次同主体同站点重复申请→批内重复，以审批通过日期先受理为准。",
  "拦截申请不占编号，拦截记录须注明类型与正确路径"),
 ("MX-08", "激活时限与批量约束",
  "账户创建后96小时内完成激活（含法人视频核验），激活截止=基准日+96小时；逾期未激活冻结转人工复核；单批次申请量≤15个。",
  "本批基准日2025-12-01，截止2025-12-05 23:59"),
]
for r in rules:
    ws.append(list(r))
autowidth(ws, [9, 20, 78, 40]); wrap_all(ws)
wb.save(os.path.join(ATT, "附件02_账户创建规则.xlsx"))

# ============ 附件03 主体资质与站点准入矩阵 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "主体资料核验"
hdr = ["主体编码", "申请主体", "材料项", "核验状态", "核验日期", "核验人"]
write_title(ws, "%s · 双主体入驻资料核验（创建前置①\"资料齐全\"判定依据）" % BRAND, 6)
ws.append(hdr); style_header(ws, 2, 6)
cn_docs = ["营业执照", "法人实名认证", "对公银行账户", "商标注册证(R标)", "质检报告",
           "税务登记证", "进出口权备案", "品牌授权链路"]
hk_docs = ["商业登记证(BR)", "周年申报表(NAR1)", "公司注册证书(CI)", "董事身份证明",
           "香港银行账户", "商标注册证(R标)", "审计报告", "品牌授权链路"]
for i, d in enumerate(cn_docs):
    ws.append(["BB-CN", ENTITIES["BB-CN"], d, "通过", "2025-11-%02d" % (10 + i), "资质组"])
for i, d in enumerate(hk_docs):
    ws.append(["BB-HK", ENTITIES["BB-HK"], d, "通过", "2025-11-%02d" % (12 + i), "资质组"])
autowidth(ws, [9, 36, 20, 9, 12, 8]); wrap_all(ws)
ws.append([]); ws.append(["口径说明", "双主体各8项材料全部核验通过=\"资料齐全\"；主体级核验与站点级资质核验（附件01站点资质列）分开判定。"])
ws2 = wb.create_sheet("站点准入矩阵")
hdr2 = ["站点码", "站点", "站点类型", "映射主体编码", "映射主体", "保证金标准(USD)", "站点资质要求"]
write_title(ws2, "%s · 站点-主体准入矩阵（MX-05映射口径+保证金标准）" % BRAND, 7)
ws2.append(hdr2); style_header(ws2, 2, 7)
for code, (name, tier, ent, dep, req) in SITES.items():
    ws2.append([code, name, tier, ent, ENTITIES[ent], dep, req])
autowidth(ws2, [8, 10, 10, 13, 36, 15, 26]); wrap_all(ws2)
ws2.append([]); ws2.append(["口径说明", "①映射主体=该站点唯一允许开户主体（MX-05）；②保证金标准=MX-06足额判定基准；③站点类型决定MX-04默认子账号数（旗舰4/标准3）。"])
wb.save(os.path.join(ATT, "附件03_主体资质与站点准入矩阵.xlsx"))

# ============ 附件04 存量账户与历史申请名录 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "存量账户名录"
hdr = ["账户编号", "主体编码", "开户主体", "站点", "店铺名", "开通日期", "状态", "备注"]
write_title(ws, "%s · 存量账户名录（MX-07重复拦截/MX-03命名查重基准）" % BRAND, 8)
ws.append(hdr); style_header(ws, 2, 8)
for e in EXISTING:
    ws.append([e["acct"], e["ent"], ENTITIES[e["ent"]], SITES[e["site"]][0], e["store"],
               e["opened"], e["status"], e["note"]])
autowidth(ws, [15, 9, 36, 9, 20, 12, 8, 44]); wrap_all(ws)
ws2 = wb.create_sheet("历史申请记录")
hdr2 = ["记录编号", "主体编码", "站点", "申请日期", "处理结果", "后续处理"]
write_title(ws2, "%s · 历史申请记录（站点映射执行佐证）" % BRAND, 6)
ws2.append(hdr2); style_header(ws2, 2, 6)
for r in HISTORY_REJECTED:
    ws2.append([r["rid"], r["ent"], SITES[r["site"]][0], r["date"], r["reason"], r["followup"]])
autowidth(ws2, [13, 9, 9, 12, 50, 42]); wrap_all(ws2)
wb.save(os.path.join(ATT, "附件04_存量账户与历史申请名录.xlsx"))

# ============ 附件05 角色权限与编号模板 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "角色权限矩阵"
hdr = ["站点类型", "适用站点", "默认子账号数", "角色", "角色说明"]
write_title(ws, "%s · 默认子账号角色权限矩阵（MX-04）" % BRAND, 5)
ws.append(hdr); style_header(ws, 2, 5)
roles_flag = [("运营专员", "商品上架/活动/价格"), ("客服专员", "买家消息/售后"),
              ("财务专员", "结算/发票/报表"), ("仓储物流专员", "库存/物流/退货")]
roles_std = roles_flag[:3]
for name, desc in roles_flag:
    ws.append(["旗舰站点", "US/UK/JP", 4, name, desc])
for name, desc in roles_std:
    ws.append(["标准站点", "DE/FR/SG/AU/AE", 3, name, desc])
autowidth(ws, [10, 16, 13, 14, 26]); wrap_all(ws)
ws.append([]); ws.append(["口径说明", "店长角色由系统预置为店铺管理员，不计入默认子账号数。"])
ws2 = wb.create_sheet("编号与凭据模板")
hdr2 = ["字段", "格式/公式", "示例"]
write_title(ws2, "%s · 编号与凭据生成模板（MX-01/02/08）" % BRAND, 3)
ws2.append(hdr2); style_header(ws2, 2, 3)
for row in [
    ("账户编号", "BB-<主体编码>-<站点码>-<3位流水>，流水按审批通过日期升序连续编号", "BB-CN-FR-001"),
    ("店铺编号", "BB-SHOP-<站点码>-<同流水>", "BB-SHOP-FR-001"),
    ("管理员账号", "admin_＋账户编号小写去连字符", "admin_bbcnfr001"),
    ("临时密码", "Bloom@＋申请编号数字＋!；首登强制改密，48小时未登录失效", "Bloom@2604!"),
    ("激活时限", "创建后96小时（含法人视频核验），逾期冻结转人工", "2025-12-05 23:59"),
    ("批量上限", "单批次申请量≤15个", "本批14个"),
]:
    ws2.append(list(row))
autowidth(ws2, [12, 62, 18]); wrap_all(ws2)
wb.save(os.path.join(ATT, "附件05_角色权限与编号模板.xlsx"))

# ============ 交付物：多站点账户创建批次单 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "账户创建清单"
hdr = ["申请编号", "主体编码", "站点", "账户编号", "店铺编号", "管理员账号", "临时密码",
       "默认子账号数", "最终店铺名", "审批通过日期", "激活截止"]
write_title(ws, "%s · 多站点账户创建批次单 · 账户创建清单（%d个，MX-01~04）" % (BRAND, len(created)), len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for a in created:
    ws.append([a["aid"], a["ent"], SITES[a["site"]][0], a["acct"], a["shop"], a["admin"],
               a["passwd"], a["subs"], a["final_store"], a["approved"], ACTIVATE_DEADLINE])
autowidth(ws, [10, 9, 9, 14, 15, 16, 12, 12, 22, 13, 17]); wrap_all(ws)
ws.append([]); ws.append(["口径说明", "①编号按审批通过日期升序连续（暂缓/拦截不占号）；②管理员账号/临时密码按MX-02公式可复算；③激活截止=创建日+96小时。"])

ws = wb.create_sheet("暂缓创建清单")
hdr = ["申请编号", "主体编码", "站点", "暂缓类型", "暂缓原因", "解锁条件", "编号占用"]
write_title(ws, "%s · 暂缓创建清单（%d个，MX-06）" % (BRAND, len(deferred)), 7)
ws.append(hdr); style_header(ws, 2, 7)
for d in deferred:
    a = d["a"]
    ws.append([a["aid"], a["ent"], SITES[a["site"]][0], d["kind"], d["reason"], d["fix"], "不占号"])
autowidth(ws, [10, 9, 9, 14, 50, 30, 9]); wrap_all(ws)

ws = wb.create_sheet("拦截清单")
hdr = ["申请编号", "主体编码", "站点", "拦截类型", "拦截原因", "正确路径", "编号占用"]
write_title(ws, "%s · 拦截清单（%d个：映射%d/存量重复%d/批内重复%d，MX-05/07）"
            % (BRAND, len(blocked), BLOCK_BY_KIND.get("站点映射不符", 0),
               BLOCK_BY_KIND.get("存量重复", 0), BLOCK_BY_KIND.get("批内重复", 0)), 7)
ws.append(hdr); style_header(ws, 2, 7)
for b in blocked:
    a = b["a"]
    ws.append([a["aid"], a["ent"], SITES[a["site"]][0], b["kind"], b["reason"], b["fix"], "不占号"])
autowidth(ws, [10, 9, 9, 12, 62, 38, 9]); wrap_all(ws)

ws = wb.create_sheet("站点矩阵覆盖")
hdr = ["站点码", "站点", "映射主体", "站点类型", "矩阵状态", "账户编号", "说明"]
write_title(ws, "%s · 站点矩阵覆盖（目标%d站点，覆盖%d/%d）" % (BRAND, len(SITES), len(COVERED), len(SITES)), 7)
ws.append(hdr); style_header(ws, 2, 7)
for code, (name, tier, ent, dep, req) in SITES.items():
    if code in COVERED:
        st, acct = COVERED[code]
        note = "存量账户运营中" if st == "存量" else "本批次新建"
        ws.append([code, name, ent, tier, st, acct, note])
    else:
        ws.append([code, name, ent, tier, "缺口-暂缓", "—",
                   "申请%s暂缓：%s" % (next(d["a"]["aid"] for d in deferred if d["a"]["site"] == code),
                                   next(d["reason"] for d in deferred if d["a"]["site"] == code))])
autowidth(ws, [8, 10, 9, 10, 11, 15, 56]); wrap_all(ws)

ws = wb.create_sheet("口径说明")
write_title(ws, "%s · 批次口径说明" % BRAND, 2)
ws.append(["口径项", "说明"]); style_header(ws, 2, 2)
for row in [
    ("基准日", "2025-12-01（双12/圣诞季备战），数据来自附件01~05，规则依据MX-01~08"),
    ("闭环", "申请14 = 创建%d + 暂缓%d + 拦截%d" % (len(created), len(deferred), len(blocked))),
    ("拦截拆分", "站点映射不符%d + 存量重复%d + 批内重复%d（AP-2605/AP-2607为映射不符+站点占用双原因）"
     % (BLOCK_BY_KIND.get("站点映射不符", 0), BLOCK_BY_KIND.get("存量重复", 0), BLOCK_BY_KIND.get("批内重复", 0))),
    ("编号", "账户BB-<主体>-<站点>-001~%03d连续无缺号；店铺BB-SHOP同流水；暂缓/拦截不占号" % len(created)),
    ("凭据", "管理员账号admin_+编号小写去连字符×%d；临时密码Bloom@+申请编号数字+!×%d" % (len(created), len(created))),
    ("子账号", "默认子账号合计%d=旗舰站点4×1（UK）+标准站点3×3（DE/FR/SG）" % SUBS_TOTAL),
    ("店铺命名", "重命名%d家：%s" % (len(RENAMED), "；".join("%s %s→%s" % (a["aid"], a["store"], a["final_store"]) for a in RENAMED) or "无")),
    ("矩阵覆盖", "目标8站点，覆盖%d/8（存量US/JP+新建%s）；缺口%s随暂缓解锁补齐"
     % (len(COVERED), "/".join(sorted(a["site"] for a in created)), "/".join(sorted(DEFER_SITES)))),
    ("激活", "截止%s（创建后96小时，含法人视频核验），逾期冻结转人工" % ACTIVATE_DEADLINE),
    ("批量", "本批%d个申请≤%d上限，一次性处理" % (len(APPS), BATCH_LIMIT)),
]:
    ws.append(list(row))
autowidth(ws, [12, 90]); wrap_all(ws)
wb.save(os.path.join(DEL, "多站点账户创建批次单.xlsx"))

# ============ stats.json ============
stats = dict(
    base_date=str(BASE_DATE), brand=BRAND, platform="Amazon全球开店",
    scenario="跨境多站点账户矩阵：国内主体+香港主体双套账户+站点映射+重复开户拦截",
    applications_total=len(APPS),
    entities=ENTITIES,
    sites={c: dict(name=v[0], tier=v[1], entity=v[2], deposit=v[3], qual_req=v[4]) for c, v in SITES.items()},
    existing_accounts=EXISTING,
    created=[dict(aid=a["aid"], ent=a["ent"], site=a["site"], approved=a["approved"],
                  acct=a["acct"], shop=a["shop"], admin=a["admin"], passwd=a["passwd"],
                  subs=a["subs"], store=a["store"], final_store=a["final_store"],
                  renamed=bool(a.get("rename_note"))) for a in created],
    deferred=[dict(aid=d["a"]["aid"], ent=d["a"]["ent"], site=d["a"]["site"],
                   kind=d["kind"], reason=d["reason"], fix=d["fix"]) for d in deferred],
    blocked=[dict(aid=b["a"]["aid"], ent=b["a"]["ent"], site=b["a"]["site"],
                  kind=b["kind"], reason=b["reason"], fix=b["fix"]) for b in blocked],
    block_by_kind=BLOCK_BY_KIND,
    subs_total=SUBS_TOTAL,
    renamed_n=len(RENAMED),
    matrix=dict(target=len(SITES), covered=len(COVERED),
                covered_sites=sorted(COVERED), gap_sites=sorted(DEFER_SITES)),
    activate_deadline=ACTIVATE_DEADLINE, activate_hours=ACTIVATE_HOURS,
    batch_limit=BATCH_LIMIT, batch_ok=len(APPS) <= BATCH_LIMIT,
    closure=dict(created=len(created), deferred=len(deferred), blocked=len(blocked),
                 total=len(APPS),
                 ok=len(created) + len(deferred) + len(blocked) == len(APPS)),
)
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("OK files:", len(os.listdir(ATT)), "att /", len(os.listdir(DEL)), "del")
print("closure:", stats["closure"])
print("subs_total:", SUBS_TOTAL, "| renamed:", len(RENAMED), "| covered:", len(COVERED), "/8")
for a in created:
    print("  ", a["aid"], a["approved"], "->", a["acct"], a["admin"], a["passwd"], "subs", a["subs"], "|", a["final_store"])
