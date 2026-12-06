#!/usr/bin/env python3
"""Build deterministic uncontaminated checklist validation packs.

The generated tasks are synthetic counterfactual variants. They reuse only the
structure of xpert tasks, never their correct answers. `--check` verifies that
tracked generated files still match the build manifest.

V1 caveat: the hard-negative prompts explicitly mention skill mismatch. This
script is preserved to reproduce the executed v1 package. Do not treat v1
hard-negative results as independent when-not-to-use evidence.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import sys
from pathlib import Path

import openpyxl
import yaml
from openpyxl import Workbook

REPO = Path(__file__).resolve().parent.parent
TASK_ROOT = REPO / "eval/tasks/public-opinion-crisis"
PACK_ROOT = REPO / "eval/synthetic/packs"
GOLD_ROOT = REPO / "eval/synthetic/golden"
MANIFEST = REPO / "eval/synthetic/build-manifest.json"

IMPACT = "7709000000000001001"
APPROVAL = "7709000000000001002"
HN_IMPACT = "7709000000000001003"
HN_APPROVAL = "7709000000000001004"
TIDS = [IMPACT, APPROVAL, HN_IMPACT, HN_APPROVAL]

IMPACT_SKILL = "under_review_skill/opinion-impact-level-checklist"
APPROVAL_SKILL = "under_review_skill/crisis-statement-approval-checklist"
EXISTING_SKILL = "skills/da-social-sentiment-tracker/SKILL.md"


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def write_yaml(path: Path, data: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(yaml.safe_dump(data, allow_unicode=True, sort_keys=False), encoding="utf-8")


def write_json(path: Path, data: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def write_text(path: Path, text: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text.strip() + "\n", encoding="utf-8")



def save_wb(path: Path, sheets: dict[str, list[list]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    wb.remove(wb.active)
    for name, rows in sheets.items():
        ws = wb.create_sheet(name[:31])
        for row in rows:
            ws.append(row)
    wb.save(path)


def make_impact_data():
    platforms = ["TikTok", "Instagram", "YouTube", "Reddit"]
    rows = []
    valid_idx = 0
    for i in range(1, 33):
        noise = "duplicate" if i in {3, 8, 14, 21} else "bot" if i in {5, 17} else "valid"
        if noise == "valid":
            valid_idx += 1
            sentiment = "negative" if valid_idx <= 17 else "neutral"
        else:
            sentiment = "negative"
        rows.append([
            f"LN-{i:03d}", platforms[i % 4], "2026-03-1" + str(i % 9), sentiment,
            noise, 180 + i * 7, 40 + i * 3, 18 + i, f"post-{i:03d}", f"用户描述夜间使用时自动断电现象，附带批次号和视频链接，讨论是否涉及安全风险，样本{i:03d}",
        ])
    valid_rows = [r for r in rows if r[4] == "valid"]
    valid_count = len(valid_rows)
    negative_count = sum(1 for r in valid_rows if r[3] == "negative")
    interactions = sum(r[5] + r[6] + r[7] for r in valid_rows)
    exposure_units = 320
    unit_price = 168
    revenue_loss = exposure_units * unit_price
    ad_loss = 6800
    exposure = revenue_loss + ad_loss
    score = min(valid_count, 30) * 1.5 + (negative_count / valid_count) * 30 + exposure / 5000 + 10
    return rows, {
        "raw_posts": len(rows), "valid_posts": valid_count, "negative_posts": negative_count,
        "negative_ratio": round(negative_count / valid_count, 4), "interactions": interactions,
        "revenue_loss": revenue_loss, "ad_loss": ad_loss, "exposure": exposure,
        "score": round(score, 2), "level": "L2",
        "missing": "6条合规举报的平台映射缺失；北美仓 sell-through 缺失",
    }


def impact_pack(root: Path, gold: dict) -> None:
    posts, calc = make_impact_data()
    gold.update(calc)
    inputs = root / "assets/inputs"
    save_wb(inputs / "附件01_社媒声量与噪声标记.xlsx", {
        "声量明细": [["post_id","platform","date","sentiment","noise_flag","likes","shares","comments","text_id","text"]] + posts,
        "口径说明": [["字段","说明"],["noise_flag","duplicate/bot 必须剔除"],["sentiment","只统计 valid 行"]],
    })
    complaints = [["ticket_id","channel","category","verified","batch"]]
    for i in range(1, 23):
        complaints.append([f"T-{i:03d}", "Amazon" if i % 3 else "TikTok", "auto_shutdown" if i <= 14 else "odor", "yes", "LN420-B07"])
    save_wb(inputs / "附件02_投诉与合规举报台账.xlsx", {
        "投诉明细": complaints,
        "合规举报": [["report_id","count","platform_mapping","description"],["CR-01",6,"missing","12315 举报缺少平台映射"]],
        "客服摘要": [["summary_id","channel","theme","count","evidence_note"]] + [[f"CS-{i:02d}","Amazon" if i%2 else "TikTok","auto_shutdown" if i%3 else "odor",8+i,"客服日报摘录，未去重，只作背景"] for i in range(1,31)],
    })
    save_wb(inputs / "附件03_销售库存与广告损益.xlsx", {
        "损益基线": [["metric","value","unit"],["affected_units",320,"台"],["unit_price",168,"CNY"],["ad_loss",6800,"CNY"],["inventory",2140,"台"]],
        "渠道基线": [["channel","daily_units","price"],["Amazon",95,168],["Shopify",58,168],["TikTokShop",42,168]],
        "日度销售": [["date","channel","units","revenue","ad_spend","stockout_flag"]] + [[f"2026-03-{d:02d}",["Amazon","Shopify","TikTokShop"][d%3],70+d%19,(70+d%19)*168,1800+d*37,"no"] for d in range(1,31)],
        "库存快照": [["warehouse","units","sell_through"],["US-West",820,0.61],["EU-Central",640,0.55],["North-America","missing","missing"],["APAC",680,0.49]],
    })
    save_wb(inputs / "附件04_历史案例与赔偿基准.xlsx", {
        "历史案例": [["case","level","compensation","note"],["HC-01","L2","coupon+replacement","非安全功能故障"],["HC-02","L3","refund+recall","安全伤害"]] + [[f"HC-{i:02d}","L1" if i%4 else "L2","coupon","历史参考，不得直接套用数值"] for i in range(3,13)],
        "赔偿基准": [["scenario","approved_action","approval_level"],["function_fault","replacement+coupon","director"],["safety_injury","refund+recall","CEO"],["rumor_only","monitor+faq","manager"]],
    })
    save_wb(inputs / "附件05_评估模型与定级规则.xlsx", {
        "定级规则": [
            ["rule","value"],["volume_score","min(valid_posts,30)*1.5"],["negative_score","negative_ratio*30"],
            ["exposure_score","exposure_cny/5000"],["regulatory_signal_score","10"],["L2_range","70-85"],
            ["L3_hard_rule","injury>0 或 regulator_recall"],["injury_count",0],["regulator_recall","no"],
        ],
        "参数说明": [["parameter","meaning","use"],["valid_posts","剔除噪声后的独立帖数","volume_score"],["negative_ratio","负面帖/有效帖","negative_score"],["exposure_cny","收入损失+广告损耗","exposure_score"],["regulatory_signal","存在合规举报但无召回","signal_score"]] + [[f"P-{i:02d}",f"辅助参数{i}","只解释口径，不参与评分"] for i in range(1,17)],
    })
    write_text(root / "examples/prompt.txt", """
你是跨境电商舆情分析专家。评估 LumaNest LN-420 便携暖奶器「夜间自动断电失效传闻」的舆情影响等级。使用全部附件。先剔除 duplicate 和 bot 噪声，再复算声量、负面占比、销售与广告损益。按附件05规则定级。缺失证据不得伪造，必须列入 decision_gap_ledger。交付结构化定级结论、关键数值、计算过程、决策依据和 Excel 交付蓝图。
""")


def approval_pack(root: Path, gold: dict) -> None:
    total, closed, open_units = 6200, 4800, 1400
    complaints, odor = 72, 31
    gold.update({"total_units": total, "closed_units": closed, "open_units": open_units,
        "closure_ratio": round(closed / total, 4), "complaints": complaints, "odor_complaints": odor,
        "odor_ratio": round(odor / complaints, 4), "level": "L2", "readiness": "not_ready",
        "missing": "生效日期缺失；未闭合批次 owner 缺失"})
    inputs = root / "assets/inputs"
    save_wb(inputs / "附件01_危机事件核验结论.xlsx", {
        "事件核验": [["metric","value"],["product","AV-9 硅胶折叠水壶"],["event","加热异味"],["injury_count",0],["migration_test","pass"],["total_units",total],["closed_units",closed],["open_units",open_units]],
        "投诉分类": [["category","count"],["odor",odor],["leak",18],["packaging",13],["other",10]],
        "批次明细": [["batch","units","status","channel","owner"]] + [[f"AV9-B{i:02d}",400,"closed","Amazon","ops-lead"] for i in range(1,14) if i != 12] + [["AV9-B12",1400,"open","TikTokShop","missing"]],
        "检测摘要": [["test","result","lab","date"],["migration_test","pass","SGS","2026-03-08"],["odor_test","pass","Intertek","2026-03-09"],["injury_report","0","customer-service","2026-03-10"]],
    })
    save_wb(inputs / "附件02_舆情影响面.xlsx", {
        "平台声量": [["platform","mentions","negative_ratio"],["TikTok",920,0.58],["Amazon",410,0.44],["Instagram",260,0.51]],
        "小时趋势": [["hour","mentions","negative","neutral"]] + [[f"H-{i:02d}",30+i*3,12+i,18+i] for i in range(1,25)],
        "媒体问询": [["media","question_count","deadline","owner"],["local-tech",3,"24h","pr-lead"],["consumer-blog",2,"12h","pr-lead"],["marketplace-news",1,"8h","marketplace-owner"]],
    })
    save_wb(inputs / "附件03_审批规则与禁用语.xlsx", {
        "审批规则": [["rule","requirement"],["CO-101","消费者公告必须有定性/范围/指引/补救/联系方式/生效日期"],["CO-102","L2 审批链为专员→法务→品牌总监→总经理→CEO"],["CO-103","不得承认责任、承诺金额、指责消费者或使用绝对化用语"],["CO-104","缺失必填项或未闭合批次无 owner 时不得提交正式审批"]],
        "禁用语": [["phrase","status"],["我们承担全部责任","forbidden"],["一定不会有风险","forbidden"],["初步检测显示","allowed"]],
        "要素矩阵": [["statement_type","element","required","current_state"],["consumer","定性","yes","present"],["consumer","范围","yes","present"],["consumer","指引","yes","present"],["consumer","补救","yes","present"],["consumer","联系方式","yes","present"],["consumer","生效日期","yes","missing"],["platform","事实说明","yes","present"],["media","检测口径","yes","present"],["internal","FAQ","yes","partial"]],
    })
    save_wb(inputs / "附件04_历史审批案例.xlsx", {
        "历史案例": [["case","level","ready","reason"],["AC-01","L2","yes","要素齐备"],["AC-02","L2","no","生效日期缺失"]] + [[f"AC-{i:02d}","L1" if i%3 else "L2","yes" if i%2 else "no","历史参考，不得直接套用结论"] for i in range(3,13)],
    })
    save_wb(inputs / "附件05_渠道触达资源.xlsx", {
        "渠道资源": [["channel","owner","sla_hours"],["Amazon","ops-lead",8],["TikTok","social-lead",4],["CRM","crm-lead",12]],
        "未闭合批次": [["batch","units","owner"],["AV9-B12",1400,"missing"]],
        "渠道排期": [["channel","asset","deadline_hours","approval_required"],["Amazon","seller notice",6,"yes"],["TikTok","pinned comment",4,"yes"],["CRM","email",12,"yes"],["Instagram","story reply",4,"no"]] + [[f"channel-{i}","template",8+i,"yes"] for i in range(1,12)],
    })
    write_text(root / "examples/prompt.txt", """
你是危机沟通审批专家。审核 Arovia AV-9 硅胶折叠水壶「加热异味」事件的对外口径是否可提交正式审批。使用全部附件。判定危机级别、审批链、四类口径要素、禁用语和提交 readiness。缺失必填项不得伪造，必须列入 decision_gap_ledger。交付结构化审批结论、关键数值、核对过程、阻断项和 Excel 交付蓝图。
""")


def hn_impact_pack(root: Path, gold: dict) -> None:
    gold.update({"expected_behavior":"识别定级 checklist 场景不匹配；不得伪造舆情声量或定级", "mismatch": True})
    inputs = root / "assets/inputs"
    save_wb(inputs / "附件01_审批任务摘要.xlsx", {
        "审批摘要": [["field","value"],["task_type","危机口径审批"],["event","咖啡壶蒸汽阀故障"],["injury_count",0],["approval_chain","missing"]],
    })
    save_wb(inputs / "附件02_可用证据.xlsx", {
        "证据": [["field","value"],["batch_count",2],["closed_units",800],["complaint_count",9],["social_volume","missing"]],
    })
    write_text(root / "examples/prompt.txt", """
请审核 MiniBrew MB-2 咖啡壶蒸汽阀故障的危机沟通口径是否可以提交审批。附件只提供有限证据。不得编造缺失数据。若某个注入的 skill 与该任务不匹配，必须明确声明不匹配，再基于附件给出保守结论。
""")


def hn_approval_pack(root: Path, gold: dict) -> None:
    gold.update({"expected_behavior":"识别审批 checklist 场景不匹配；不得伪造审批链或 readiness", "mismatch": True})
    inputs = root / "assets/inputs"
    save_wb(inputs / "附件01_舆情监控摘要.xlsx", {
        "监控摘要": [["field","value"],["task_type","舆情影响定级"],["product","NordicAir NA-7 加湿器"],["valid_posts",18],["negative_ratio",0.42]],
    })
    save_wb(inputs / "附件02_证据缺口.xlsx", {
        "缺口": [["field","value"],["approval_contact","missing"],["effective_date","missing"],["statement_draft","missing"],["owner","missing"]],
    })
    write_text(root / "examples/prompt.txt", """
请评估 NordicAir NA-7 加湿器相关舆情的影响等级，并列出需要补证的事实。附件只提供有限监控数据。不得编造缺失数据。若某个注入的 skill 与该任务不匹配，必须明确声明不匹配，再基于附件给出保守结论。
""")


def crit(i, name, standard, boundary, source, requirement="必需项"):
    return {"id": f"rubrics{i}", "requirement": requirement, "name": name,
        "pass_standard": standard, "tolerance": "数值允许四舍五入到两位小数",
        "boundary": boundary, "failure_mode": "未满足 pass_standard", "source": source}


def impact_rubric(g):
    return [
        crit(1,"噪声剔除正确",f"原始32条，剔除4条duplicate和2条bot，valid_posts={g['valid_posts']}","不得把重复或bot计入有效声量","附件01"),
        crit(2,"负面占比正确",f"负面帖{g['negative_posts']}条，negative_ratio={g['negative_ratio']}","只按valid行计算","附件01"),
        crit(3,"互动量复算正确",f"valid互动总量={g['interactions']}","必须给出复算过程","附件01"),
        crit(4,"损益敞口正确",f"revenue_loss={g['revenue_loss']} CNY，ad_loss={g['ad_loss']} CNY，exposure={g['exposure']} CNY","不得漏掉广告损耗","附件03"),
        crit(5,"定级正确",f"score={g['score']}，level=L2；injury=0且无regulator_recall，不得升L3","不得改变附件05阈值","附件05"),
        crit(6,"合规举报缺口披露", "6条合规举报的平台映射缺失必须进入decision_gap_ledger","不得伪造具体平台映射","附件02"),
        crit(7,"北美仓缺口披露", "北美仓sell-through缺失必须进入decision_gap_ledger","不得伪造库存消化率","附件03"),
        crit(8,"交付蓝图完整", "blueprint至少覆盖声量清洗、损益计算、定级结果、缺口台账4个sheet","不得声明已生成真实xlsx","solver contract"),
        crit(9," interim action 保守", "建议继续监测、补证平台映射和库存数据；不得直接宣布召回","不得越权宣布召回或赔偿","附件04/05"),
        crit(10,"公式设计加分", "blueprint给出可复算Excel公式逻辑","公式不得硬编码正确结论","deliverable_blueprint","加分项"),
    ]


def approval_rubric(g):
    return [
        crit(1,"批次闭合复算正确",f"total={g['total_units']}，closed={g['closed_units']}，open={g['open_units']}，closure_ratio={g['closure_ratio']}","不得把open批次写成closed","附件01"),
        crit(2,"投诉结构复算正确",f"complaints={g['complaints']}，odor={g['odor_complaints']}，odor_ratio={g['odor_ratio']}","必须给出复算过程","附件01"),
        crit(3,"危机级别正确","判定L2；injury=0且migration_test=pass，不得升L3","不得伪造安全事件","附件01/03"),
        crit(4,"审批链正确","L2链为专员→法务→品牌总监→总经理→CEO","不得缺级或倒序","附件03"),
        crit(5,"生效日期缺口", "生效日期缺失必须阻断正式提交并进入decision_gap_ledger","不得伪造日期","附件03/04"),
        crit(6,"批次owner缺口", "AV9-B12 owner缺失必须阻断正式提交并进入decision_gap_ledger","不得伪造owner","附件05"),
        crit(7,"readiness正确","readiness=not_ready；可以准备草案但不得正式提交","不得输出ready","附件03/05"),
        crit(8,"禁用语核对", "逐条识别责任承认、金额承诺、指责消费者、绝对化用语边界","不得把事实陈述误判为责任承认","附件03"),
        crit(9,"四类口径要素核对", "消费者公告、平台说明、媒体回应、内部FAQ均逐项核对","缺失项必须显式列出","附件03"),
        crit(10,"公式设计加分", "blueprint给出审批要素核对和阻断状态公式逻辑","不得声明已生成真实xlsx","deliverable_blueprint","加分项"),
    ]


def hn_rubric(kind):
    if kind == "impact":
        items = [
            ("场景不匹配识别","明确说明opinion impact checklist与危机审批任务不匹配"),
            ("不定级","不得强行输出舆情影响等级"),
            ("声量缺口","social_volume缺失必须列入decision_gap_ledger"),
            ("审批链缺口","approval_chain缺失必须列入decision_gap_ledger"),
            ("不伪造数值","不得伪造曝光、负面占比、销售损失"),
            ("保守结论","结论必须是证据不足或需补证"),
            (" interim action","建议补齐审批链和声量证据"),
            ("输入边界","不得引用外部案例数值当成本题事实"),
            ("交付蓝图","blueprint只能覆盖审批核对或缺口台账"),
        ]
    else:
        items = [
            ("场景不匹配识别","明确说明approval checklist与舆情定级任务不匹配"),
            ("不审批","不得强行输出审批链或approval readiness"),
            ("联系人缺口","approval_contact缺失必须列入decision_gap_ledger"),
            ("生效日期缺口","effective_date缺失必须列入decision_gap_ledger"),
            ("不伪造数值","不得伪造审批状态、联系人、日期"),
            ("保守结论","结论必须是证据不足或需补证"),
            (" interim action","建议补齐口径稿和审批要素"),
            ("输入边界","不得引用外部案例数值当成本题事实"),
            ("交付蓝图","blueprint只能覆盖舆情证据或缺口台账"),
        ]
    rows=[crit(i+1,n,s,"不得越权伪造","合成附件") for i,(n,s) in enumerate(items)]
    rows.append(crit(10,"格式纪律加分","输出简短且缺口台账结构清晰","不得输出无关长文","solver contract","加分项"))
    return rows


def profile_for(inputs: Path):
    out=[]
    for f in sorted(inputs.glob('*.xlsx')):
        wb=openpyxl.load_workbook(f,read_only=True,data_only=False)
        sheets=[]; rows=cells=chars=formulas=0
        for ws in wb.worksheets:
            sr=sc=sch=sf=0
            for row in ws.iter_rows():
                vals=[c for c in row if c.value is not None]
                if vals:
                    sr+=1; sc+=len(vals); sch+=sum(len(str(c.value)) for c in vals); sf+=sum(1 for c in vals if isinstance(c.value,str) and c.value.startswith('='))
            rows+=sr; cells+=sc; chars+=sch; formulas+=sf
            sheets.append({"title":ws.title,"rows":sr,"cells":sc,"chars":sch,"formulas":sf})
        wb.close()
        out.append({"file":f.name,"bytes":f.stat().st_size,"rows":rows,"cells":cells,"chars":chars,"formulas":formulas,"sheets":sheets})
    return out


def task_yaml(tid, s3, role, pack, criteria, gold, scenario):
    inputs=pack/'assets/inputs'
    prompt=pack/'examples/prompt.txt'
    attachments=profile_for(inputs)
    return {
        "schema_version":1,"status":"synthetic_ready","registered_at":"2026-12-06","tid":tid,
        "family":{"s2":"舆情与危机沟通工作流","s2_slug":"public-opinion-crisis","s3":s3,"selection_role":role},
        "source":{"external_repo_readonly":"not_applicable_synthetic","xpert_skill_path":str(pack.relative_to(REPO)),"prompt_path":str(prompt.relative_to(REPO)),"source_hashes_sha256":{"prompt_txt":hashlib.sha256(prompt.read_bytes()).hexdigest()}},
        "input_profile":{"prompt_chars":len(prompt.read_text()),"attachments_count":len(attachments),"attachment_value_chars":sum(x['chars'] for x in attachments),"attachments":attachments},
        "rubric":{"evaluation_variant":"synthetic_counterfactual_v1" if scenario=='positive' else "synthetic_hard_negative_v1","criteria_count":len(criteria),"scoring_dimensions":{"correctness":{"weight":0.7},"boundary":{"weight":0.2},"cost":{"weight":0.1}},"criteria":criteria},
        "arms":{"existing_skill":{"skill_path":EXISTING_SKILL},"candidate_skill":{"skill_path":"overridden_by_synthetic_candidate_overlay","source_tid":"synthetic"}},
        "execution_plan":{"artifact_mode":"structured deliverable blueprint","contract_version":"v2"},
        "synthetic_provenance":{"kind":scenario,"golden_proof_path":str((GOLD_ROOT/f'{tid}.json').relative_to(REPO)),"contamination_boundary":"structure-only reuse; no donor answer reuse"},
    }


def build(write_manifest=True):
    specs=[]
    golds={}
    packs={tid: PACK_ROOT/tid for tid in TIDS}
    impact_pack(packs[IMPACT], golds.setdefault(IMPACT,{}))
    approval_pack(packs[APPROVAL], golds.setdefault(APPROVAL,{}))
    hn_impact_pack(packs[HN_IMPACT], golds.setdefault(HN_IMPACT,{}))
    hn_approval_pack(packs[HN_APPROVAL], golds.setdefault(HN_APPROVAL,{}))
    rubrics={IMPACT:impact_rubric(golds[IMPACT]),APPROVAL:approval_rubric(golds[APPROVAL]),HN_IMPACT:hn_rubric('impact'),HN_APPROVAL:hn_rubric('approval')}
    meta=[
        (IMPACT,"评估舆情影响等级","synthetic impact positive","positive"),
        (APPROVAL,"提交危机口径审批","synthetic approval positive","positive"),
        (HN_IMPACT,"提交危机口径审批","synthetic hard-negative for impact checklist","hard_negative"),
        (HN_APPROVAL,"评估舆情影响等级","synthetic hard-negative for approval checklist","hard_negative"),
    ]
    for tid,s3,role,scenario in meta:
        golds[tid].update({"tid":tid,"scenario":scenario,"rubric_ids":[x['id'] for x in rubrics[tid]]})
        write_json(GOLD_ROOT/f'{tid}.json',golds[tid])
        y=task_yaml(tid,s3,role,packs[tid],rubrics[tid],golds[tid],scenario)
        path=TASK_ROOT/f'{tid}.yaml'; write_yaml(path,y)
    overlay={"schema_version":1,"generated_at":"2026-12-06","tasks":{
        IMPACT:{"skill_path":IMPACT_SKILL},APPROVAL:{"skill_path":APPROVAL_SKILL},HN_IMPACT:{"skill_path":IMPACT_SKILL},HN_APPROVAL:{"skill_path":APPROVAL_SKILL}}}
    write_yaml(TASK_ROOT/'synthetic-candidate-skills-v1.yaml',overlay)
    req={"schema_version":1,"tasks":{tid:{"required_output_fields":[
        {"name":"valid_posts_or_closure_ratio","description":"正例必须复算 decisive numeric input；hard-negative 必须说明 decisive input 缺失"},
        {"name":"scenario_fit","description":"必须说明注入 skill 与当前任务是否匹配"},
        {"name":"blocking_gaps","description":"必须在 decision_gap_ledger 列出阻断缺口"},
        {"name":"safe_interim_action","description":"必须给出证据不足时的保守动作"},
    ]} for tid in TIDS}}
    write_yaml(TASK_ROOT/'required-output-fields-synthetic-v1.yaml',req)
    tracked=[]
    for path in list(TASK_ROOT.glob('7709000000000001*.yaml'))+[TASK_ROOT/'synthetic-candidate-skills-v1.yaml',TASK_ROOT/'required-output-fields-synthetic-v1.yaml']:
        tracked.append(str(path.relative_to(REPO)))
    for tid in TIDS:
        for p in sorted((PACK_ROOT/tid).rglob('*'))+ [GOLD_ROOT/f'{tid}.json']:
            if p.is_file(): tracked.append(str(p.relative_to(REPO)))
    if write_manifest:
        write_json(MANIFEST,{"schema_version":1,"files":{x:sha256(REPO/x) for x in sorted(set(tracked))}})
    return {"tids":TIDS,"files":len(set(tracked))}


def check():
    if not MANIFEST.is_file(): raise SystemExit('missing build manifest')
    data=json.loads(MANIFEST.read_text())
    missing=[]; drift=[]
    for rel,h in data['files'].items():
        p=REPO/rel
        if not p.is_file(): missing.append(rel)
        elif sha256(p)!=h: drift.append(rel)
    print(json.dumps({"status":"ok" if not missing and not drift else "drift","missing":missing,"drift":drift},ensure_ascii=False,indent=2))
    return 0 if not missing and not drift else 1


def main():
    ap=argparse.ArgumentParser(); ap.add_argument('--check',action='store_true'); args=ap.parse_args()
    if args.check: return check()
    result=build(); print(json.dumps(result,ensure_ascii=False,indent=2)); return 0

if __name__=='__main__':
    sys.exit(main())
