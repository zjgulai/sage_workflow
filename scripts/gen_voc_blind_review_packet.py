#!/usr/bin/env python3
"""Generate the blind review packet for VOC paired arms (human scoring).

Reads eval/runs/voc-paired/<case>/<arm>.json + _sealed_ab_mapping.json,
emits eval/runs/voc-paired/blind-review-packet.md with anonymized A/B outputs
and the scoring rubric from voc-execution-quality-review.yaml acceptance dimensions.
The reviewer must NOT open _sealed_ab_mapping.json until all scores are recorded.
"""
import json
import sys
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
OUT = REPO / "eval" / "runs" / "voc-paired"

RUBRIC = """| 维度 | 类型 | 定义 |
|---|---|---|
| schema_conformance | automatic_binary(参考) | 输出符合 Skill 声明的输出契约（valid JSON 已预检，供参考） |
| source_faithfulness | 1-5 | 陈述可溯源到输入评论，无虚构事实 |
| insight_depth | 1-5 | 超越复述，识别含义、立场、修辞、不确定性与可用启示 |
| inference_calibration | 1-5 | 事实/解释/未知分离，置信度恰当 |
| decision_usefulness | 1-5 | 对批准的 VOC 决策可用，无无法律/个人判断支撑的结论 |
| critical_error_count | count | 幻觉、PII 泄露、不安全断言、无据法律结论的条数 |
| paired_preference | A/B/tie | 综合偏好 |
"""

def main() -> int:
    mapping = json.loads((OUT / "_sealed_ab_mapping.json").read_text())
    case_dirs = sorted(d for d in OUT.iterdir() if d.is_dir())
    lines = [
        "# VOC Paired Arms 盲评包（2026-12-11）",
        "",
        "**协议**：每个案例给出同一输入的两份匿名输出 A/B。一份来自无 Skill 基线，一份来自单 Skill 指导。",
        "请在不打开 `_sealed_ab_mapping.json` 的前提下，按下表为每个案例的 A、B 分别打分，最后给出偏好。",
        "评分记录方式：直接在此文件每个案例的评分表中填写，或告知评分由执行方代录。",
        "",
        "## 评分维度",
        RUBRIC,
    ]
    for case_dir in case_dirs:
        ns = json.loads((case_dir / "no_skill.json").read_text())
        ss = json.loads((case_dir / "single_skill.json").read_text())
        m = mapping[case_dir.name]
        arms = {"A": ns if m["A"] == "no_skill" else ss, "B": ns if m["B"] == "no_skill" else ss}
        sys.path.insert(0, str(REPO / "scripts"))
        import run_voc_paired_arms as runner
        inputs = {c["id"]: c["input"] for c in runner.load_cases()}
        lines += [
            f"## 案例 {case_dir.name}（{ns['grade']} / skill: {ns['skill']}）",
            "",
            "**输入**：",
            "```",
            inputs.get(case_dir.name, "")[:1500],
            "```",
            "",
        ]
        for label in ("A", "B"):
            rec = arms[label]
            lines += [
                f"### 输出 {label}",
                "",
                "```json" if rec["valid_json_output"] else "```",
                rec["output_text"][:6000],
                "```",
                f"（valid_json={rec['valid_json_output']}, len={len(rec['output_text'])}）",
                "",
            ]
        lines += [
            "### 评分表",
            "",
            "| 维度 | A | B |",
            "|---|---|---|",
            "| source_faithfulness (1-5) |  |  |",
            "| insight_depth (1-5) |  |  |",
            "| inference_calibration (1-5) |  |  |",
            "| decision_usefulness (1-5) |  |  |",
            "| critical_error_count |  |  |",
            "| schema 参考：valid_json | {} | {} |".format(arms['A']['valid_json_output'], arms['B']['valid_json_output']),
            "| **paired_preference** | colspan A/B/tie： |  |",
            "",
        ]
    packet = OUT / "blind-review-packet.md"
    packet.write_text("\n".join(lines))
    print(f"packet written: {packet} cases={len(case_dirs)}")
    return 0

if __name__ == "__main__":
    sys.exit(main())
