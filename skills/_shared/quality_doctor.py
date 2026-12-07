"""Deterministic Six-Dimension Quality Doctor, Normalizer & Rule Extractor (T2/T3).

Provides:
1. `diagnose_skill_quality(bundle_dir)`: 100-point six-dimension readiness score + actionable findings.
2. `normalize_skill_bundle(bundle_dir, target_skill_name)`: zero-LLM deterministic cleanup
   (frontmatter scaffold, DSH sovereignty strip, imperative/README/.skill-meta completion).
3. `extract_atomic_rules(skill_md_text)`: extracts quantitative thresholds, constraints, and red lines
   into atomic rule ledger items for G4 fidelity tracking.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

import yaml

from skills._shared.market_compiler import (
    MAX_BUNDLE_FILES,
    MAX_COMPILED_MD_CHARS,
    collect_sanbao_bundle_files,
    compile_self_contained_skill_md,
    sanitize_host_sovereignty,
)

SECOND_PERSON_RE = re.compile(r"\b(?:you\s+should|you\s+can|you\s+need|your)\b|你应该|你可以|你需要", re.I)
TRIGGER_WORD_RE = re.compile(r"触发|使用当|何时使用|when\s+user|use\s+when|mention|适用", re.I)
NEG_BOUNDARY_RE = re.compile(r"何时不用|不适用|do\s+not\s+use|when\s+not\s+to\s+use|禁止", re.I)
QUANT_RULE_RE = re.compile(
    r"(?:必须|不得|禁止|严禁|至少|最多|不超过|小于|大于|<=|>=|≥|≤|\d+%|\d+\s*(?:字符|字节|小时|天|次|条|个|USD|MB|KB))"
)


def _split_fm(text: str) -> tuple[dict[str, Any], str]:
    if not text.startswith("---"):
        return {}, text
    parts = text.split("---", 2)
    if len(parts) < 3:
        return {}, text
    try:
        fm = yaml.safe_load(parts[1]) or {}
    except yaml.YAMLError:
        fm = {}
    return (fm if isinstance(fm, dict) else {}), parts[2].strip()


def diagnose_skill_quality(bundle_dir: Path, target_skill_name: str | None = None) -> dict[str, Any]:
    skill_md = bundle_dir / "SKILL.md"
    if not skill_md.is_file():
        return {
            "status": "fail",
            "score": 0.0,
            "dimensions": [],
            "findings": [{"severity": "error", "dimension": "schema", "message": "缺少 SKILL.md"}],
            "metrics": {},
        }

    raw = skill_md.read_text(encoding="utf-8", errors="replace")
    fm, body = _split_fm(raw)
    findings: list[dict[str, Any]] = []

    # 1. Schema Compliance (20)
    schema_score = 20
    name = str(fm.get("name") or "").strip()
    if not name:
        schema_score -= 10
        findings.append({"severity": "error", "dimension": "schema", "message": "frontmatter 缺少 name"})
    elif not re.match(r"^[a-z0-9]+(-[a-z0-9]+)*$", name):
        schema_score -= 6
        findings.append({"severity": "error", "dimension": "schema", "message": f"name '{name}' 非标准 kebab-case"})
    elif target_skill_name and name != target_skill_name:
        schema_score -= 4
        findings.append({"severity": "warning", "dimension": "schema", "message": f"frontmatter name '{name}' 与目标名 '{target_skill_name}' 不一致"})
    if not fm.get("version"):
        schema_score -= 2
        findings.append({"severity": "warning", "dimension": "schema", "message": "建议声明 semantic version"})
    if not fm.get("complexity"):
        schema_score -= 2
        findings.append({"severity": "warning", "dimension": "schema", "message": "建议声明 complexity (minimal/standard/complex)"})
    if not isinstance(fm.get("compatibility"), dict):
        schema_score -= 2
        findings.append({"severity": "warning", "dimension": "schema", "message": "compatibility 建议使用 dict 格式声明 claude/kimi/cursor"})

    # 2. Frontmatter & CSO Trigger Quality (25)
    cso_score = 25
    desc_raw = fm.get("description")
    desc = " ".join(str(x) for x in desc_raw) if isinstance(desc_raw, list) else str(desc_raw or "")
    desc = desc.strip()
    if not desc:
        cso_score = 0
        findings.append({"severity": "error", "dimension": "cso", "message": "frontmatter 缺少 description"})
    else:
        if len(desc) < 50:
            cso_score -= 8
            findings.append({"severity": "warning", "dimension": "cso", "message": "description 过短 (<50 字符)，易导致 undertrigger"})
        if len(desc) > 1024:
            cso_score -= 8
            findings.append({"severity": "error", "dimension": "cso", "message": f"description 超出 1024 字符上限 ({len(desc)})"})
        if "<" in desc and ">" in desc:
            cso_score -= 10
            findings.append({"severity": "error", "dimension": "cso", "message": "description 禁止包含 XML 标签"})
        if not TRIGGER_WORD_RE.search(desc):
            cso_score -= 6
            findings.append({"severity": "warning", "dimension": "cso", "message": "description 缺少显式触发条件词（如「触发词：」「当用户提及…时使用」）"})
        if not (fm.get("when_not_to_use") or fm.get("negative_triggers") or NEG_BOUNDARY_RE.search(desc)):
            cso_score -= 5
            findings.append({"severity": "warning", "dimension": "cso", "message": "缺少负向边界 (when_not_to_use / 不适用场景)"})

    # 3. Body Structure & Imperative Voice (25)
    body_score = 25
    if not body:
        body_score = 0
        findings.append({"severity": "error", "dimension": "body", "message": "SKILL.md 正文为空"})
    else:
        comp = str(fm.get("complexity") or "standard")
        limit = {"minimal": 2000, "standard": 4000, "complex": 8000}.get(comp, 4000)
        if len(body) > limit:
            body_score -= 8
            findings.append({"severity": "warning", "dimension": "body", "message": f"正文长度 {len(body)} 超出 {comp} 建议上限 {limit}，建议拆分至 references/"})
        sp_matches = SECOND_PERSON_RE.findall(body)
        if sp_matches:
            body_score -= min(10, 3 * len(sp_matches))
            findings.append({"severity": "warning", "dimension": "body", "message": f"检测到 {len(sp_matches)} 处第二人称表达（{sp_matches[0]}），应改为祈使语态"})
        if not re.search(r"^#{1,3}\s+", body, re.M):
            body_score -= 5
            findings.append({"severity": "warning", "dimension": "body", "message": "正文缺少清晰的 Markdown 章节标题"})

    # 4. Methodology & Error Handling (15)
    method_score = 15
    if not NEG_BOUNDARY_RE.search(body) and not fm.get("when_not_to_use"):
        method_score -= 5
        findings.append({"severity": "warning", "dimension": "methodology", "message": "正文未明确边界或降级/错误处理规则"})
    if len(re.findall(r"^[-*+\d]+[.)]?\s+", body, re.M)) < 2:
        method_score -= 5
        findings.append({"severity": "info", "dimension": "methodology", "message": "建议用编号步骤或要点列表表达可执行流程"})

    # 5. I/O Contract Completeness (10)
    io_score = 10
    has_in = bool(fm.get("input_schema")) or bool(re.search(r"^#{1,4}\s*(?:Input|Inputs|输入|输入要求|使用方法)", body, re.M | re.I))
    has_out = bool(fm.get("output_schema")) or bool(re.search(r"^#{1,4}\s*(?:Output|Outputs|输出|输出格式|标准输出)", body, re.M | re.I))
    if not has_in:
        io_score -= 5
        findings.append({"severity": "warning", "dimension": "io_contract", "message": "缺少输入契约章节或 input_schema"})
    if not has_out:
        io_score -= 5
        findings.append({"severity": "warning", "dimension": "io_contract", "message": "缺少输出契约章节或 output_schema"})

    # 6. Packaging & Sanbao Bounds (5)
    pkg_score = 5
    if not (bundle_dir / "README.md").is_file():
        pkg_score -= 2
        findings.append({"severity": "warning", "dimension": "packaging", "message": "缺少推荐的 README.md"})
    if not (bundle_dir / ".skill-meta" / "manifest.yaml").is_file():
        pkg_score -= 1
        findings.append({"severity": "info", "dimension": "packaging", "message": "缺少推荐的 .skill-meta/manifest.yaml"})

    compiled_md = compile_self_contained_skill_md(bundle_dir)
    bundle_files = collect_sanbao_bundle_files(bundle_dir)
    if len(compiled_md) > MAX_COMPILED_MD_CHARS:
        pkg_score = 0
        findings.append({"severity": "error", "dimension": "packaging", "message": f"Sanbao 编译后单文件超限 ({len(compiled_md)} > {MAX_COMPILED_MD_CHARS})"})

    total = max(0.0, float(schema_score + cso_score + body_score + method_score + io_score + pkg_score))
    has_errors = any(f["severity"] == "error" for f in findings)
    status = "fail" if has_errors or total < 70 else ("pass" if total >= 85 else "warn")

    return {
        "status": status,
        "score": round(total, 1),
        "dimensions": [
            {"key": "schema", "label": "Schema合规", "score": schema_score, "max": 20},
            {"key": "cso", "label": "CSO触发质量", "score": cso_score, "max": 25},
            {"key": "body", "label": "正文与语态", "score": body_score, "max": 25},
            {"key": "methodology", "label": "边界与错误处理", "score": method_score, "max": 15},
            {"key": "io_contract", "label": "I/O契约", "score": io_score, "max": 10},
            {"key": "packaging", "label": "Sanbao打包", "score": pkg_score, "max": 5},
        ],
        "findings": findings,
        "metrics": {
            "body_chars": len(body),
            "compiled_md_chars": len(compiled_md),
            "sanbao_bundle_files": len(bundle_files),
            "max_bundle_files": MAX_BUNDLE_FILES,
            "has_input": has_in,
            "has_output": has_out,
        },
    }


def normalize_skill_bundle(bundle_dir: Path, target_skill_name: str) -> list[str]:
    """Deterministically normalize frontmatter, host strings, README, and manifest."""
    actions: list[str] = []
    skill_md = bundle_dir / "SKILL.md"
    raw = skill_md.read_text(encoding="utf-8", errors="replace")
    fm, body = _split_fm(raw)

    # Strip host sovereignty leaks across all UTF-8 markdown files
    for md in sorted(bundle_dir.rglob("*.md")):
        if not md.is_file():
            continue
        orig = md.read_text(encoding="utf-8", errors="replace")
        cleaned = sanitize_host_sovereignty(orig)
        if cleaned != orig:
            md.write_text(cleaned, encoding="utf-8")
            actions.append(f"cleaned_host_leaks:{md.relative_to(bundle_dir).as_posix()}")

    raw = skill_md.read_text(encoding="utf-8", errors="replace")
    fm, body = _split_fm(raw)
    fm["name"] = target_skill_name
    if not fm.get("version"):
        fm["version"] = "1.0.0"
        actions.append("added_version")
    valid_complexity = ("minimal", "standard", "complex")
    if not fm.get("complexity") or str(fm.get("complexity")).strip().lower() not in valid_complexity:
        inferred = "complex" if len(body) > 3800 else ("minimal" if len(body) < 1500 else "standard")
        if fm.get("complexity"):
            actions.append(f"fixed_invalid_complexity:{fm['complexity']}->{inferred}")
        else:
            actions.append(f"inferred_complexity:{inferred}")
        fm["complexity"] = inferred
    if not isinstance(fm.get("compatibility"), dict):
        fm["compatibility"] = {
            "claude": {"status": "native"},
            "kimi": {"status": "native"},
            "cursor": {"status": "native"},
            "gpt": {"status": "bridge"},
            "minimax": {"status": "bridge"},
        }
        actions.append("normalized_compatibility_dict")
    if not fm.get("description"):
        first_line = next((ln.lstrip("# ").strip() for ln in body.splitlines() if ln.strip()), target_skill_name)
        fm["description"] = f"{first_line}。当用户请求相关任务时使用。"
        actions.append("scaffolded_description")
    desc_probe = fm.get("description")
    desc_text = " ".join(str(x) for x in desc_probe) if isinstance(desc_probe, list) else str(desc_probe or "")
    humanized = target_skill_name.replace("-", " ")
    if desc_text and not TRIGGER_WORD_RE.search(desc_text):
        suffix = f"触发词：{humanized}。"
        if len(desc_text) + len(suffix) <= 1000:
            fm["description"] = desc_text.rstrip("。.;； ") + "。" + suffix
            actions.append("appended_trigger_clause")
    if not fm.get("when_not_to_use"):
        fm["when_not_to_use"] = ["超出本技能声明职责边界的无关通用闲聊或缺少必要输入上下文的请求"]
        actions.append("added_when_not_to_use")

    # Replace second person phrases conservatively
    new_body = body
    for pat, rep in (
        ("你应该", "必须"),
        ("你可以", "可"),
        ("你需要", "需"),
        ("you should ", ""),
        ("You should ", ""),
        ("you can ", ""),
        ("You can ", ""),
        ("you need to ", ""),
        ("You need to ", ""),
        ("you need ", ""),
        ("You need ", ""),
    ):
        if pat in new_body:
            new_body = new_body.replace(pat, rep)
            actions.append(f"imperative_rewrite:{pat.strip()}")
    # Deterministic de-second-personing of possessives in instructional text
    import re as _re

    new_body, n_your = _re.subn(r"\byour\s+", "the ", new_body)
    if n_your:
        actions.append(f"imperative_rewrite:yourx{n_your}")
    new_body, n_yourcap = _re.subn(r"\bYour\s+", "The ", new_body)
    if n_yourcap:
        actions.append(f"imperative_rewrite:Yourx{n_yourcap}")

    if not re.search(r"^#{1,4}\s*(?:Input|输入)", new_body, re.M | re.I):
        new_body += "\n\n## 输入\n\n- 业务目标描述与相关结构化数据上下文。\n"
        actions.append("added_input_section")
    if not re.search(r"^#{1,4}\s*(?:Output|输出)", new_body, re.M | re.I):
        new_body += "\n\n## 输出\n\n- 结构化分析结果、边界说明与可执行行动建议。\n"
        actions.append("added_output_section")

    fm_yaml = yaml.safe_dump(fm, allow_unicode=True, sort_keys=False, width=120).strip()
    skill_md.write_text(f"---\n{fm_yaml}\n---\n\n{new_body.strip()}\n", encoding="utf-8")

    readme = bundle_dir / "README.md"
    if not readme.is_file():
        readme.write_text(
            f"# {target_skill_name}\n\n经 Sage Skill Refinery Workbench 标准化精炼并适配 Sanbao 市场分发。\n",
            encoding="utf-8",
        )
        actions.append("created_readme")

    meta_dir = bundle_dir / ".skill-meta"
    meta_dir.mkdir(exist_ok=True)
    manifest = meta_dir / "manifest.yaml"
    if not manifest.is_file():
        manifest.write_text(
            yaml.safe_dump(
                {"name": target_skill_name, "version": str(fm["version"]), "schema": "universal-skill-schema-v1.2"},
                allow_unicode=True,
                sort_keys=False,
            ),
            encoding="utf-8",
        )
        actions.append("created_manifest")

    return actions


def extract_atomic_rules(skill_md_text: str) -> list[dict[str, str]]:
    """Extract quantitative thresholds, prohibitions, and hard obligations from source SKILL.md."""
    _, body = _split_fm(skill_md_text)
    current_heading = "正文"
    rules: list[dict[str, str]] = []
    seen: set[str] = set()
    for idx, raw_line in enumerate(body.splitlines(), 1):
        line = raw_line.strip()
        if not line:
            continue
        hm = re.match(r"^#{1,4}\s+(.+)$", line)
        if hm:
            current_heading = hm.group(1).strip()[:60]
            continue
        clean = re.sub(r"^[-*+\d.)]+\s*", "", line).strip()
        if len(clean) < 10 or len(clean) > 260:
            continue
        if QUANT_RULE_RE.search(clean) and clean not in seen:
            seen.add(clean)
            rules.append(
                {
                    "rule_code": f"R{len(rules) + 1:03d}",
                    "source_anchor": f"SKILL.md:{idx} ({current_heading})",
                    "rule_text": clean,
                }
            )
            if len(rules) >= 24:
                break
    return rules
