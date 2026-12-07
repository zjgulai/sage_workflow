#!/usr/bin/env python3
"""Build the deterministic eight-family xpert exam-pack registry.

Selection favors compact, self-contained benchmark tasks: small xlsx payloads,
short prompts, complete rubrics, and diverse s3 coverage. The output is a
generated artifact; edit this compiler or the explicit mapping, never the JSON.
"""

from __future__ import annotations

import argparse
import json
import sys
from collections import defaultdict
from pathlib import Path
from typing import Any

REPO_ROOT = Path(__file__).resolve().parents[1]
OUT_PATH = REPO_ROOT / "eval" / "tasks" / "xpert_exam_packs.json"

SCENARIOS: dict[str, dict[str, str]] = {
    "a-market": {"letter": "A", "title": "市场与选品"},
    "b-product": {"letter": "B", "title": "产品与上架"},
    "c-content-brand": {"letter": "C", "title": "内容与品牌"},
    "d-traffic": {"letter": "D", "title": "流量与获客"},
    "e-sales": {"letter": "E", "title": "销售与转化"},
    "f-fulfillment": {"letter": "F", "title": "履约与售后"},
    "g-insight": {"letter": "G", "title": "数据与决策"},
    "h-enable": {"letter": "H", "title": "组织与工具"},
}

_SCENARIO_ITEMS: dict[str, list[str]] = {
    "a-market": [
        "供应商准入工作流", "供应商寻源工作流", "供应商绩效与退出工作流", "采购订单管理工作流", "采购谈判与合同工作流",
        "目标市场进入工作流", "品类战略规划工作流", "商品组合规划工作流", "需求预测工作流", "渠道战略与拓展工作流", "平台招商工作流",
    ],
    "b-product": [
        "商品上架发布工作流", "商品下架与召回协同工作流", "商品与内容治理工作流", "商品主数据维护工作流", "商品内容与合规审核工作流",
        "商品可售率管理工作流", "商品安全事件与召回工作流", "商品本地化上市工作流", "商品生命周期管理工作流", "商品质量标准工作流", "零售产品需求与发布工作流",
    ],
    "c-content-brand": [
        "内容选题与排期工作流", "商业内容审编发布工作流", "品牌定位与传播规划工作流", "媒体关系工作流", "舆情与危机沟通工作流",
        "达人筛选与合作工作流", "直播策划与排品工作流", "直播场控运营工作流", "整合营销传播工作流",
    ],
    "d-traffic": [
        "搜索与站内流量运营工作流", "推荐搜索算法运营工作流", "效果广告投放工作流", "拉新与激活工作流", "平台活动运营工作流",
        "本地补贴与活动工作流", "促销与折扣管理工作流", "本地供给运营工作流",
    ],
    "e-sales": [
        "店铺经营计划工作流", "店铺页面运营工作流", "门店促销执行工作流", "转化率优化工作流", "关键客户销售工作流",
        "销售与运营计划工作流", "销售订单与回款工作流", "经销商经营工作流", "商家入驻与开店工作流", "商家分层经营工作流",
        "商家清退工作流", "商家风险治理工作流", "客户咨询处理工作流", "客户投诉处理工作流", "平台商家结算工作流", "零售定价管理工作流",
    ],
    "f-fulfillment": [
        "国际履约工作流", "履约网络规划工作流", "订单履约监控工作流", "即时配送调度监控工作流", "承运商管理工作流",
        "库存健康与清理工作流", "库存分配与调拨工作流", "智能补货工作流", "退换货与退款工作流", "退货逆向履约工作流",
        "关务与贸易合规工作流", "零售税务管理工作流",
    ],
    "g-insight": [
        "业务实验与因果评估工作流", "单位经济性分析工作流", "指标体系与经营看板工作流", "客户体验洞察工作流", "客户分层与画像工作流",
        "客户流失预警与召回工作流", "客户生命周期运营工作流", "客服知识与话术工作流", "年度预算与滚动预测工作流", "经营损益分析工作流",
        "经营目标与绩效复盘工作流", "零售数据治理工作流", "支付对账与差错工作流", "交易反欺诈工作流", "交易异常处理工作流",
        "跨境价格与汇率工作流", "会员体系与权益工作流",
    ],
    "h-enable": [
        "公司战略与年度规划工作流", "内部控制与审计工作流", "组织与零售人力规划工作流", "门店开业筹备工作流", "门店排班与工时工作流",
        "门店日常经营工作流", "技术服务与事件响应工作流", "消费者与数据合规工作流", "商业合同与争议工作流", "设施与作业安全治理工作流",
        "资本项目与投资者沟通工作流", "零售损耗与防损工作流",
    ],
}

S2_TO_SCENARIO = {s2: key for key, items in _SCENARIO_ITEMS.items() for s2 in items}

# Semantically adjacent but different decision domains. These are deliberately
# fixed rather than similarity-derived so hard-negative provenance is auditable.
HARD_NEGATIVE_SOURCE = {
    "a-market": "b-product",
    "b-product": "a-market",
    "c-content-brand": "d-traffic",
    "d-traffic": "c-content-brand",
    "e-sales": "f-fulfillment",
    "f-fulfillment": "e-sales",
    "g-insight": "h-enable",
    "h-enable": "g-insight",
}


def _profile(task: dict[str, Any]) -> dict[str, Any]:
    tid = str(task["tid"])
    skill_dir = REPO_ROOT / "xpert-skills" / tid
    answer_dir = REPO_ROOT / "xpert" / "answers" / tid
    inputs = sorted((skill_dir / "assets" / "inputs").glob("*.xlsx"))
    prompt_path = skill_dir / "examples" / "prompt.txt"
    rubric_path = answer_dir / "tmp" / "rubrics_fill.json"
    input_bytes = sum(p.stat().st_size for p in inputs)
    prompt_chars = len(prompt_path.read_text(encoding="utf-8")) if prompt_path.is_file() else 10**9
    rubric_count = len(json.loads(rubric_path.read_text(encoding="utf-8"))) if rubric_path.is_file() else 0
    complete = (
        (skill_dir / "SKILL.md").is_file()
        and prompt_path.is_file()
        and (skill_dir / "references" / "rubric.md").is_file()
        and rubric_path.is_file()
        and bool(inputs)
        and rubric_count == 10
    )
    # Lower is cheaper and less error-prone. Prompt length dominates because it
    # is repeated into every solver and judge prompt; file bytes correlate with
    # serialization cost and oversized attachment risk.
    compactness_score = round(input_bytes / 1000 + prompt_chars / 20 + len(inputs) * 10, 3)
    return {
        "tid": tid,
        "s2": task.get("s2"),
        "s3": task.get("s3"),
        "wave": task.get("wave"),
        "status": task.get("status"),
        "experts": task.get("experts") or [],
        "xpert_skill_path": f"xpert-skills/{tid}",
        "answer_path": f"xpert/answers/{tid}",
        "input_bytes": input_bytes,
        "attachment_count": len(inputs),
        "prompt_chars": prompt_chars,
        "rubric_count": rubric_count,
        "compactness_score": compactness_score,
        "complete": complete,
    }


def _selection_reason(row: dict[str, Any]) -> str:
    return (
        f"compactness_score={row['compactness_score']}；输入 {row['attachment_count']} 个/"
        f"{row['input_bytes']} bytes；rubric={row['rubric_count']}；s3={row['s3']}"
    )


def build_registry() -> dict[str, Any]:
    wave = json.loads((REPO_ROOT / "xpert" / "batches" / "wave_plan.json").read_text(encoding="utf-8"))
    tasks = wave["tasks"]
    unknown = sorted({t.get("s2") for t in tasks if t.get("s2") not in S2_TO_SCENARIO})
    if unknown:
        raise ValueError(f"unmapped xpert s2 workflows: {unknown}")
    by_family: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for task in tasks:
        row = _profile(task)
        if row["status"] == "ready" and row["complete"]:
            by_family[S2_TO_SCENARIO[row["s2"]]].append(row)

    families: dict[str, Any] = {}
    for key, meta in SCENARIOS.items():
        rows = sorted(by_family[key], key=lambda r: (r["compactness_score"], r["tid"]))
        selected: list[dict[str, Any]] = []
        used_s3: set[str] = set()
        used_s2: set[str] = set()
        for row in rows:
            if row["s3"] in used_s3 or row["s2"] in used_s2:
                continue
            selected.append({**row, "selection_reason": _selection_reason(row)})
            used_s3.add(row["s3"])
            used_s2.add(row["s2"])
            if len(selected) == 3:
                break
        if len(selected) < 3:
            for row in rows:
                if any(x["tid"] == row["tid"] for x in selected):
                    continue
                selected.append({**row, "selection_reason": _selection_reason(row)})
                if len(selected) == 3:
                    break
        if len(selected) < 3:
            raise ValueError(f"{key} has only {len(selected)} complete benchmark candidates")

        negative_key = HARD_NEGATIVE_SOURCE[key]
        negative_rows = sorted(by_family[negative_key], key=lambda r: (r["compactness_score"], r["tid"]))
        positive_s2 = {row["s2"] for row in selected}
        hard_negative = next((r for r in negative_rows if r["s2"] not in positive_s2), negative_rows[0])
        families[key] = {
            "scenario_key": key,
            "letter": meta["letter"],
            "title": meta["title"],
            "selection_policy": "top-3 compact complete ready tasks; prefer distinct s2 and s3; deterministic tid tie-break",
            "benchmarks": selected,
            "hard_negative": {
                **hard_negative,
                "source_scenario_key": negative_key,
                "purpose": "cross-scenario hard-negative boundary exam",
                "selection_reason": _selection_reason(hard_negative),
            },
        }

    return {
        "schema_version": "xpert-exam-packs-v1",
        "generated_by": "scripts/build_xpert_exam_packs.py",
        "source_wave_plan": "xpert/batches/wave_plan.json",
        "task_count": len(tasks),
        "family_count": len(families),
        "selection_contract": {
            "benchmarks_per_family": 3,
            "hard_negative_per_family": 1,
            "hard_negative_rule": "selected from a fixed adjacent scenario, never the target scenario",
            "compactness_rule": "lower input bytes, prompt chars and attachment count are preferred",
        },
        "s2_scenario_map": {s2: S2_TO_SCENARIO[s2] for s2 in sorted(S2_TO_SCENARIO)},
        "families": families,
    }


def canonical(data: dict[str, Any]) -> str:
    return json.dumps(data, ensure_ascii=False, indent=2, sort_keys=True) + "\n"


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--check", action="store_true", help="verify committed artifact is deterministic and current")
    args = parser.parse_args()
    rendered = canonical(build_registry())
    if args.check:
        current = OUT_PATH.read_text(encoding="utf-8") if OUT_PATH.is_file() else ""
        if current != rendered:
            print(f"xpert_exam_packs_stale path={OUT_PATH}", file=sys.stderr)
            return 1
        print("xpert_exam_packs_ok families=8 deterministic=true")
        return 0
    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    OUT_PATH.write_text(rendered, encoding="utf-8")
    print(f"xpert_exam_packs_written path={OUT_PATH} families=8")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
