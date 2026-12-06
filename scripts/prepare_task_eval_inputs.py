#!/usr/bin/env python3
"""Prepare isolated workspaces for xpert task-level three-arm evaluation.

The script serializes xlsx inputs into text and copies only the files allowed
for each arm. Solver agents receive one arm directory, which prevents accidental
access to target golden answers and keeps the three arms reproducible.

Usage:
  python3 scripts/prepare_task_eval_inputs.py --cohort eval/tasks/public-opinion-crisis
  python3 scripts/prepare_task_eval_inputs.py --cohort eval/tasks/public-opinion-crisis --tid 7709037414816649002
"""

from __future__ import annotations

import argparse
import hashlib
import json
import sys
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import yaml

try:
    import openpyxl
except ImportError:  # pragma: no cover - environment guard
    openpyxl = None

REPO_ROOT = Path(__file__).resolve().parent.parent
ARMS = ("no_skill", "existing_skill", "candidate_skill")

SOLVER_CONTRACT = """# Solver Contract · structured_json_v0

只允许读取当前目录中的文件。禁止访问其他本地路径。禁止使用网络。禁止查找或引用目标题目的 golden、rubric、answer.json、deliverables 或外部 xpert 仓。

按 `01_TASK_PROMPT.md` 完成任务。输入证据全部在 `02_ATTACHMENTS.md`。如果当前目录存在 `03_*.md`，那些文件是本臂允许使用的 skill 上下文；如果不存在，则不得假设任何 skill 内容。

不要生成二进制 xlsx。用结构化交付蓝图表达工作簿设计。最终回复必须是严格 JSON，不要 Markdown 代码块，不要 JSON 外文字。

JSON schema:

```json
{
  "schema_version": "structured_json_v0",
  "final_conclusion": "用 3-6 句话给出最终定级/审批/监控结论",
  "key_metrics": [
    {
      "name": "指标名",
      "value": "数值或枚举值",
      "unit": "单位或口径",
      "calculation": "关键计算式",
      "source": "附件与 sheet/row 证据"
    }
  ],
  "calculation_trace": ["按执行顺序列出去噪、汇总、分档、硬规则校正的关键步骤"],
  "key_decisions": [
    {
      "decision": "关键业务决策",
      "rationale": "为什么这样判",
      "evidence": "对应输入证据"
    }
  ],
  "boundary_notes": ["数据缺口、不得做的事、不能确认的事、不得越权声明"],
  "deliverable_blueprint": [
    {
      "sheet": "目标工作表名",
      "purpose": "用途",
      "key_fields": ["关键字段"],
      "formula_logic": ["应由 Excel 公式表达的计算逻辑"]
    }
  ]
}
```

要求：

- 所有数值必须能从 `02_ATTACHMENTS.md` 复算。
- 所有金额保持题目指定币种口径。
- 先执行噪声剔除和口径校验，再做评分或决策。
- 不得伪造附件中不存在的事实。
- 不得把示例 skill 的案例数值当成当前题目的事实。
- 数据不足时在 `boundary_notes` 明确说明，不得补假数据。
- `key_metrics` 必须覆盖最终结论依赖的全部决定性数值。
"""


V2_DECISION_GAP_SCHEMA = """  ],
  \"decision_gap_ledger\": [
    {
      \"missing_fact\": \"缺失但影响决策的事实\",
      \"decision_impact\": \"该缺口影响哪个判断\",
      \"blocking\": true,
      \"required_source\": \"需要哪份附件或字段补证\",
      \"safe_interim_action\": \"证据不足时允许采取的保守动作\",
      \"prohibited_inference\": \"不得据此推断或伪造的内容\"
    }
  ],
  \"calculation_trace\":"""


V1_LENGTH_CONTRACT = """

## v1 长度与集中度约束

- 最终 JSON 总长度不得超过 16000 个中文字符。
- `key_metrics` 最多 22 项；只保留最终结论依赖的决定性数值。
- `calculation_trace` 最多 12 步。
- `key_decisions` 最多 10 项。
- `boundary_notes` 最多 8 条。
- 每个字符串默认不超过 240 字；只有关键计算式可以例外。
- 优先保证「必报字段」完整，再补充解释性细节。
"""

V2_LENGTH_CONTRACT = V1_LENGTH_CONTRACT.replace("## v1 长度与集中度约束", "## v2 长度与集中度约束").replace(
    "- `boundary_notes` 最多 8 条。",
    "- `boundary_notes` 最多 8 条。\n- `decision_gap_ledger` 最多 12 条；没有缺口时返回空数组。",
)


def render_solver_contract(contract_version: str, required_fields: list[dict[str, str]] | None = None) -> str:
    text = SOLVER_CONTRACT
    if contract_version == "v0":
        return text
    if contract_version not in {"v1", "v2"}:
        raise ValueError(f"unsupported contract version: {contract_version}")
    text = text.replace("structured_json_v0", f"structured_json_{contract_version}")
    if contract_version == "v2":
        text = text.replace('  ],\n  "calculation_trace":', V2_DECISION_GAP_SCHEMA, 1)
    text += V1_LENGTH_CONTRACT if contract_version == "v1" else V2_LENGTH_CONTRACT
    if required_fields:
        lines = ["", "## 必报字段（只规定字段，不提供正确值）", ""]
        for item in required_fields:
            lines.append(f"- `{item['name']}`：{item['description']}")
        lines.append("")
        lines.append("以上字段必须在 `key_metrics`、`key_decisions` 或 `deliverable_blueprint` 中显式出现；缺信息时写入 `boundary_notes`，不得省略字段名。")
        text += "\n".join(lines)
    return text


def load_required_fields(cohort_root: Path, overlay: str | None) -> dict[str, list[dict[str, str]]]:
    path = REPO_ROOT / overlay if overlay else cohort_root / "required-output-fields-v1.yaml"
    if not path.is_file():
        return {}
    data = yaml.safe_load(read_text(path)) or {}
    tasks = data.get("tasks") or {}
    return {str(tid): list((value or {}).get("required_output_fields") or []) for tid, value in tasks.items()}


def sha256_text(text: str) -> str:
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def sha256_file(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def read_text(path: Path) -> str:
    return path.read_text(encoding="utf-8", errors="replace")


def write_text(path: Path, text: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text, encoding="utf-8")


def cell_text(value: Any) -> str:
    if value is None:
        return ""
    if hasattr(value, "isoformat"):
        return str(value.isoformat())
    return str(value).replace("\n", "\\n").replace("|", "\\|")


def serialize_xlsx(path: Path) -> str:
    if openpyxl is None:
        raise RuntimeError("openpyxl is required: python3 -m pip install openpyxl")
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=False)
    parts = [f"# Workbook: {path.name}", ""]
    for worksheet in workbook.worksheets:
        rows: list[list[str]] = []
        max_cols = 0
        for row in worksheet.iter_rows():
            values = [cell_text(cell.value) for cell in row]
            while values and values[-1] == "":
                values.pop()
            if values:
                rows.append(values)
                max_cols = max(max_cols, len(values))
        parts.append(f"## Sheet: {worksheet.title} (rows={len(rows)}, max_cols={max_cols})")
        if not rows:
            parts.append("<empty>")
        for index, values in enumerate(rows, start=1):
            padded = values + [""] * (max_cols - len(values))
            parts.append(f"R{index} | " + " | ".join(padded))
        parts.append("")
    workbook.close()
    return "\n".join(parts)


def copy_as(text_source: Path, target: Path) -> dict[str, Any]:
    text = read_text(text_source)
    write_text(target, text)
    return {
        "source": str(text_source),
        "file": target.name,
        "chars": len(text),
        "sha256": sha256_text(text),
    }


def load_task(path: Path) -> dict[str, Any]:
    data = yaml.safe_load(read_text(path))
    if not isinstance(data, dict):
        raise ValueError(f"invalid task yaml: {path}")
    return data


def load_candidate_overlay(cohort_root: Path, overlay: str | None) -> dict[str, str]:
    if not overlay:
        return {}
    path = REPO_ROOT / overlay
    data = yaml.safe_load(read_text(path)) or {}
    return {str(tid): str((value or {}).get("skill_path")) for tid, value in (data.get("tasks") or {}).items() if (value or {}).get("skill_path")}


def prepare_tid(task_path: Path, batch_root: Path, contract_version: str = "v0", required_fields: list[dict[str, str]] | None = None, candidate_override: str | None = None) -> dict[str, Any]:
    task = load_task(task_path)
    tid = str(task["tid"])
    pack_root = REPO_ROOT / str(task["source"]["xpert_skill_path"])
    inputs_root = pack_root / "assets" / "inputs"
    if not inputs_root.is_dir():
        raise FileNotFoundError(f"missing inputs dir: {inputs_root}")

    expected_names = [item["file"] for item in task["input_profile"]["attachments"]]
    input_files = sorted(inputs_root.glob("*.xlsx"))
    actual_names = [path.name for path in input_files]
    if actual_names != expected_names:
        raise ValueError(f"{tid}: input files mismatch: expected {expected_names}, got {actual_names}")

    tid_root = batch_root / tid
    manifest: dict[str, Any] = {
        "tid": tid,
        "task_yaml": str(task_path),
        "pack_root": str(pack_root),
        "arms": {},
    }

    prompt_text = read_text(pack_root / "examples" / "prompt.txt")
    attachment_parts = []
    attachment_manifest = []
    for input_file in input_files:
        serialized = serialize_xlsx(input_file)
        attachment_parts.append(serialized)
        attachment_manifest.append(
            {
                "file": input_file.name,
                "source": str(input_file),
                "source_sha256": sha256_file(input_file),
                "serialized_chars": len(serialized),
                "serialized_sha256": sha256_text(serialized),
            }
        )
    attachments_text = "\n\n".join(attachment_parts)
    contract_text = render_solver_contract(contract_version, required_fields)

    for arm in ARMS:
        arm_root = tid_root / arm
        arm_root.mkdir(parents=True, exist_ok=True)
        files = []
        for filename, text in (
            ("00_SOLVER_CONTRACT.md", contract_text),
            ("01_TASK_PROMPT.md", prompt_text),
            ("02_ATTACHMENTS.md", attachments_text),
        ):
            write_text(arm_root / filename, text)
            files.append({"file": filename, "chars": len(text), "sha256": sha256_text(text)})

        if arm == "existing_skill":
            skill_rel = task["arms"]["existing_skill"]["skill_path"]
            files.append(copy_as(REPO_ROOT / skill_rel, arm_root / "03_EXISTING_SKILL.md"))
        elif arm == "candidate_skill":
            if candidate_override:
                candidate_root = REPO_ROOT / candidate_override
                files.append(copy_as(candidate_root / "SKILL.md", arm_root / "03_CANDIDATE_SKILL.md"))
                manifest.setdefault("candidate_override", {})[arm] = candidate_override
            else:
                candidate_root = REPO_ROOT / str(task["arms"]["candidate_skill"]["skill_path"])
                for source_rel, target_name in (
                    ("SKILL.md", "03_CANDIDATE_SKILL.md"),
                    ("references/task.md", "04_CANDIDATE_TASK.md"),
                    ("references/rubric.md", "05_CANDIDATE_RUBRIC.md"),
                    ("references/golden.md", "06_CANDIDATE_GOLDEN.md"),
                ):
                    files.append(copy_as(candidate_root / source_rel, arm_root / target_name))
                if str(task["arms"]["candidate_skill"]["source_tid"]) == tid:
                    raise ValueError(f"{tid}: candidate source leaked target tid")

        manifest["arms"][arm] = {
            "path": str(arm_root),
            "files": files,
            "file_count": len(files),
            "total_chars": sum(item["chars"] for item in files),
        }

    manifest["attachments"] = attachment_manifest
    manifest["contract_version"] = contract_version
    manifest["required_output_fields_count"] = len(required_fields or [])
    manifest_path = tid_root / "manifest.json"
    write_text(manifest_path, json.dumps(manifest, ensure_ascii=False, indent=2) + "\n")
    return manifest


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--cohort", default="eval/tasks/public-opinion-crisis")
    parser.add_argument("--output-root", default="tmp/task-eval")
    parser.add_argument("--batch-id", default=None)
    parser.add_argument("--tid", action="append", help="prepare only selected tid; repeatable")
    parser.add_argument("--contract-version", default="v0", choices=["v0", "v1", "v2"])
    parser.add_argument("--required-fields-overlay", default=None)
    parser.add_argument("--candidate-skills-overlay", default=None)
    args = parser.parse_args()

    cohort_root = REPO_ROOT / args.cohort
    if not cohort_root.is_dir():
        raise FileNotFoundError(f"cohort not found: {cohort_root}")
    batch_id = args.batch_id or datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    batch_root = REPO_ROOT / args.output_root / batch_id

    task_paths = sorted(cohort_root.glob("770*.yaml"))
    if args.tid:
        wanted = set(args.tid)
        task_paths = [path for path in task_paths if path.stem in wanted]
    if not task_paths:
        raise FileNotFoundError("no task yaml matched")

    required_by_tid = load_required_fields(cohort_root, args.required_fields_overlay) if args.contract_version in {"v1", "v2"} else {}
    candidate_by_tid = load_candidate_overlay(cohort_root, args.candidate_skills_overlay)
    manifests = [
        prepare_tid(path, batch_root, args.contract_version, required_by_tid.get(path.stem, []), candidate_by_tid.get(path.stem))
        for path in task_paths
    ]
    summary = {
        "batch_id": batch_id,
        "cohort": str(cohort_root),
        "output_root": str(batch_root),
        "tids": [item["tid"] for item in manifests],
        "arms": list(ARMS),
        "contract_version": args.contract_version,
        "created_at": datetime.now(timezone.utc).isoformat(),
    }
    write_text(batch_root / "batch-manifest.json", json.dumps(summary, ensure_ascii=False, indent=2) + "\n")
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"prepare_task_eval_inputs: error: {exc}", file=sys.stderr)
        raise SystemExit(1)
