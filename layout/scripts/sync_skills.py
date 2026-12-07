#!/usr/bin/env python3
"""
Skills 结构化表格自动同步脚本（v2 - PyYAML 解析版）

功能：
1. 扫描 skills/ 目录下的所有 skill
2. 用 PyYAML 解析 SKILL.md 的 frontmatter（避免脆弱正则）
3. 对比现有 CSV，保留人工填写字段
4. 自动填充基础字段
5. 标记需要人工补充的字段

主要修复（相比 v1）：
- compatibility 用 yaml.safe_load 解析，不再用 'claude' in frontmatter.lower()
  的字符串包含判断（会把 description 误算入兼容性）
- core_function 取首段时跳过代码块、引用、表格等格式噪声
- description 取 frontmatter 完整值，不再做行截断
- 严格 YAML 解析失败时给出清晰错误

用法：
    python3 sync_skills.py [--repo-root /path/to/repo]
"""

import argparse
import csv
import json
import re
import sys
from dataclasses import dataclass, asdict
from pathlib import Path
from typing import Dict, List, Optional

try:
    import yaml  # type: ignore
except ImportError:
    sys.stderr.write(
        "❌ PyYAML is required. Install with: pip install pyyaml --break-system-packages\n"
    )
    sys.exit(1)


@dataclass
class SkillInfo:
    """Skill 信息结构"""
    business_domain: str = "[TODO]"
    tech_type: str = "[TODO]"
    name: str = ""
    description: str = ""
    core_function: str = ""
    input: str = ""
    output: str = ""
    use_cases: str = ""
    related_skills: str = ""
    ecommerce_scenarios: str = "[TODO]"
    complexity: str = ""
    dependencies: str = ""
    compatibility: str = ""
    quick_tip: str = "[TODO]"


# ---------------------------------------------------------------------------
# Frontmatter 解析
# ---------------------------------------------------------------------------

FRONTMATTER_RE = re.compile(r"^---\s*\n(.*?)\n---\s*\n", re.DOTALL)


def split_frontmatter(content: str) -> tuple[Dict, str]:
    """切分 frontmatter 与 body。frontmatter 用 yaml.safe_load 解析。"""
    m = FRONTMATTER_RE.match(content)
    if not m:
        return {}, content
    raw = m.group(1)
    try:
        data = yaml.safe_load(raw) or {}
    except yaml.YAMLError as e:
        sys.stderr.write(f"  ⚠️  YAML parse failed: {e}\n")
        data = {}
    body = content[m.end():]
    return data, body


def normalize_compatibility(compat: object) -> str:
    """把 frontmatter 的 compatibility 结构化数据转成 'Claude/Kimi/Cursor(桥接)' 形式。

    支持两种官方格式：
      compatibility:
        claude: { status: "native" }
        gpt:    { status: "bridge" }
    或扁平字符串：
      compatibility:
        claude: "native"
    """
    if not isinstance(compat, dict):
        return ""
    parts: List[str] = []
    canonical = {
        "claude": "Claude",
        "kimi": "Kimi",
        "cursor": "Cursor",
        "gpt": "GPT",
        "minimax": "MiniMax",
    }
    for key, label in canonical.items():
        if key not in compat:
            continue
        entry = compat[key]
        if isinstance(entry, str):
            status = entry
        elif isinstance(entry, dict):
            status = str(entry.get("status", "")).lower()
        else:
            continue
        if status == "native":
            parts.append(label)
        elif status == "bridge":
            parts.append(f"{label}(桥接)")
        elif status == "unsupported":
            continue
    # 去重保持顺序
    seen = []
    for p in parts:
        if p not in seen:
            seen.append(p)
    return "/".join(seen)


def normalize_description(desc: object) -> str:
    """description 可能是字符串或 list；统一展平为单行字符串。"""
    if isinstance(desc, str):
        text = desc
    elif isinstance(desc, list):
        text = " ".join(str(x) for x in desc)
    else:
        text = str(desc) if desc is not None else ""
    text = text.replace("\r", " ").replace("\n", " ")
    return re.sub(r"\s+", " ", text).strip()


# ---------------------------------------------------------------------------
# Body 解析
# ---------------------------------------------------------------------------

NOISE_PREFIXES = ("#", ">", "|", "```", "---", "- ", "* ", "+ ", "<!--")


def extract_core_function(body: str) -> str:
    """提取核心功能描述：取第一段非格式化文本，跳过代码块/引用/表格/列表/HTML 注释。"""
    in_code = False
    for raw_line in body.split("\n"):
        line = raw_line.strip()
        if not line:
            continue
        if line.startswith("```"):
            in_code = not in_code
            continue
        if in_code:
            continue
        if any(line.startswith(p) for p in NOISE_PREFIXES):
            continue
        return line[:200]
    return ""


def extract_section(body: str, *names: str) -> str:
    """提取章节内容（不含标题），保留同章节下的更深子标题（如 ## 输出格式 下的 ### 1. ...）。"""
    lines = body.splitlines()
    for target in names:
        target_low = target.lower()
        start_idx: Optional[int] = None
        start_level = 0
        for idx, raw in enumerate(lines):
            m = re.match(r"^(#{1,6})\s+(.+?)\s*$", raw)
            if not m:
                continue
            level = len(m.group(1))
            heading = re.sub(r"\s*/.*$", "", m.group(2)).strip()
            heading_clean = re.sub(r"[：:]\s*$", "", heading).strip()
            if heading_clean.lower() == target_low:
                start_idx = idx + 1
                start_level = level
                break
        if start_idx is None:
            continue
        collected: List[str] = []
        in_fence = False
        for raw in lines[start_idx:]:
            stripped = raw.strip()
            if stripped.startswith("```"):
                in_fence = not in_fence
            if not in_fence:
                hm = re.match(r"^(#{1,6})\s+", raw)
                if hm and len(hm.group(1)) <= start_level:
                    break
            collected.append(raw)
        section = "\n".join(collected).strip()
        if section:
            return section
    return ""


def extract_bullets(section: str, limit: int = 4) -> List[str]:
    """从章节中提取 bullet 列表、编号子标题或关键条目。"""
    if not section:
        return []
    bullets = [
        re.sub(r"\*\*|`", "", b).strip()[:80]
        for b in re.findall(r"^[-*+]\s+(.+)$", section, re.MULTILINE)
        if b.strip()
    ]
    if bullets:
        return bullets[:limit]
    subheadings = [
        re.sub(r"^(?:\d+[\.\、]\s*|方案\s*[A-Z0-9]+\s*[｜|:-]\s*)", "", h).strip()[:80]
        for h in re.findall(r"^#{2,6}\s+(.+)$", section, re.MULTILINE)
        if h.strip()
    ]
    if subheadings:
        return subheadings[:limit]
    numbered = [
        re.sub(r"\*\*|`", "", n).strip()[:80]
        for n in re.findall(r"^\d+\.\s+(.+)$", section, re.MULTILINE)
        if n.strip()
    ]
    return numbered[:limit]


def _schema_summary(schema: object) -> str:
    if not isinstance(schema, dict):
        return ""
    props = schema.get("properties")
    req = set(schema.get("required") or []) if isinstance(schema.get("required"), list) else set()
    if not isinstance(props, dict) or not props:
        return ""
    items: List[str] = []
    for k, v in list(props.items())[:5]:
        t = v.get("type", "any") if isinstance(v, dict) else "any"
        mark = "*" if k in req else ""
        items.append(f"{k}{mark} ({t})")
    return "JSON Schema: " + " | ".join(items)


def _prose_fallback(section: str, max_len: int = 150) -> str:
    if not section:
        return ""
    in_code = False
    parts: List[str] = []
    for raw in section.splitlines():
        s = raw.strip()
        if s.startswith("```"):
            in_code = not in_code
            continue
        if in_code or not s or s.startswith(("---", "|", "<!--")):
            continue
        s = re.sub(r"^>+\s*", "", s)
        s = re.sub(r"\*\*|`", "", s).strip()
        if s:
            parts.append(s)
        if len(" ".join(parts)) >= max_len:
            break
    return " ".join(parts)[:max_len]


def extract_use_cases(body: str) -> str:
    section = extract_section(
        body, "When to Use", "何时使用", "When to use", "Use Cases", "适用场景", "触发场景"
    )
    bullets = extract_bullets(section, limit=3)
    if bullets:
        return " | ".join(bullets)
    return _prose_fallback(section, 150)


def extract_input(body: str, frontmatter: Optional[Dict] = None) -> str:
    typed = _schema_summary((frontmatter or {}).get("input_schema"))
    if typed:
        return typed
    section = extract_section(
        body,
        "Input",
        "Inputs",
        "输入",
        "输入要求",
        "输入数据",
        "输入参数",
        "所需输入",
        "输入规范",
        "使用方法",
        "使用方式",
        "基本用法",
    )
    bullets = extract_bullets(section, limit=4)
    if bullets:
        return " | ".join(bullets)
    prose = _prose_fallback(section, 150)
    if prose:
        return prose
    wf_section = extract_section(body, "标准工作流", "核心工作流", "工作流程", "执行步骤", "执行规则")
    wf_bullets = extract_bullets(wf_section, limit=2)
    if wf_bullets:
        return f"业务目标与上下文（起始步骤：{wf_bullets[0]}）"
    return "用户业务目标描述与相关结构化上下文数据"


def extract_output(body: str, frontmatter: Optional[Dict] = None) -> str:
    typed = _schema_summary((frontmatter or {}).get("output_schema"))
    if typed:
        return typed
    section = extract_section(
        body,
        "Output",
        "Outputs",
        "输出",
        "输出格式",
        "标准输出格式",
        "推荐输出结构",
        "输出结构",
        "输出产物",
        "交付物",
        "报告结构",
    )
    bullets = extract_bullets(section, limit=4)
    if bullets:
        return " | ".join(bullets)
    prose = _prose_fallback(section, 150)
    if prose:
        return prose
    # 扫描顶层编号章节（如 A. 全球销售趋势 | B. 价格段分布 ...）
    lettered = [
        h.strip()[:60]
        for h in re.findall(r"^##\s+([A-Z1-9][\.\、]\s*.+)$", body, re.MULTILINE)
    ]
    if lettered:
        return " | ".join(lettered[:4])
    return "结构化分析报告与可执行决策建议"


def extract_dependencies(body: str) -> str:
    """提取依赖项。"""
    deps: List[str] = []
    deps += re.findall(r"pip install\s+([\w\-]+)", body)
    deps += re.findall(r"python -m\s+([\w\-]+)", body)
    if re.search(r"\bLLM\b", body) or re.search(r"\bAPI\b", body):
        deps.append("LLM API")
    # 去重
    seen: List[str] = []
    for d in deps:
        if d not in seen:
            seen.append(d)
    return ", ".join(seen) if seen else "Python 3.8+"


def extract_related_skills(body: str) -> str:
    """提取相关 skill 引用。"""
    refs = re.findall(r"\b((?:lute|cbec|kee|ecom|mkt|scm|seo|so|bm|da|gtm|pp|voc|file)-[\w\-]+)", body)
    seen: List[str] = []
    for r in refs:
        if r not in seen:
            seen.append(r)
    return ", ".join(seen[:8])


# ---------------------------------------------------------------------------
# 解析单个 Skill
# ---------------------------------------------------------------------------

def parse_skill_md(skill_path: Path) -> Optional[SkillInfo]:
    skill_file = skill_path / "SKILL.md"
    if not skill_file.exists():
        return None

    content = skill_file.read_text(encoding="utf-8")
    frontmatter, body = split_frontmatter(content)

    info = SkillInfo()
    info.name = str(frontmatter.get("name", skill_path.name))
    info.description = normalize_description(frontmatter.get("description", ""))
    info.complexity = str(frontmatter.get("complexity", "")).strip()
    info.compatibility = normalize_compatibility(frontmatter.get("compatibility"))

    info.core_function = extract_core_function(body)
    info.input = extract_input(body, frontmatter)
    info.output = extract_output(body, frontmatter)
    info.use_cases = extract_use_cases(body)
    info.dependencies = extract_dependencies(body)
    info.related_skills = extract_related_skills(body)

    return info


# ---------------------------------------------------------------------------
# CSV I/O
# ---------------------------------------------------------------------------

FIELDNAMES = [
    "business_domain", "tech_type", "name", "description", "core_function",
    "input", "output", "use_cases", "related_skills", "ecommerce_scenarios",
    "complexity", "dependencies", "compatibility", "quick_tip",
]

PRESERVED_MANUAL_FIELDS = ("business_domain", "tech_type", "ecommerce_scenarios", "quick_tip")

RENAMED_SKILL_ALIASES = {
    "cbec-product-data-analyzer": ["cbec-jungle-scout-analyzer"],
}

MANUAL_FIELD_OVERRIDES = {
    "cbec-intelligence-radar": {
        "business_domain": "跨境电商",
        "tech_type": "MarketReport",
        "ecommerce_scenarios": "行业情报:追踪跨境电商 Claude Skills 动态; 岗位研究:按销售/供应链/数据岗位生成简报; 社区运营:每日/每周情报播报",
        "quick_tip": "指定日报/周报和岗位范围，自动生成跨境电商 Claude Skills 情报简报",
    },
    "cbec-product-data-analyzer": {
        "business_domain": "跨境电商",
        "tech_type": "DataAnalysis",
        "ecommerce_scenarios": "市场分析:基于多源商品数据深度分析; 进入决策:Go/No-Go裁决支持; 情景模拟:不同进入策略对比",
        "quick_tip": "传入 Jungle Scout / Helium 10 / Sorftime / CSV 数据自动生成决策备忘录和情景模拟",
    },
    "com-knowledge-extractor": {
        "business_domain": "知识工程",
        "tech_type": "Analyzer",
        "ecommerce_scenarios": "知识沉淀:深度书籍分析与模型萃取; 学习系统:把书中方法转成行动清单; 内容创作:生成读书分享与框架输出",
        "quick_tip": "输入书籍章节或读书笔记，自动输出论点地图、思维模型和行动转化表",
    },
    "data-web-scrapy-designer": {
        "business_domain": "开发工具",
        "tech_type": "TechnicalDoc",
        "ecommerce_scenarios": "数据采集:评论页/商品页字段审计与方案设计; 监控建设:为后续看板定义指标字典; 自动化开发:生成网页采集 PRD 与字段规范",
        "quick_tip": "提供 1-3 个网页样本或链接，自动输出字段设计、指标字典和采集 PRD",
    },
    "lute-llm-tech-research": {
        "business_domain": "开发工具",
        "tech_type": "TrendAnalysis",
        "ecommerce_scenarios": "研发效率:跟踪 Cursor/Claude Code 最新工作流; Tooling研究:汇总 MCP/Agents/Rules 变化; 团队启发:生成日报周报与实操建议",
        "quick_tip": "指定时间窗口和主题范围，自动输出带来源证据的 LLM 工具研究简报",
    },
    "lute-skills-doctor": {
        "business_domain": "Skill管理",
        "tech_type": "SkillManagement",
        "ecommerce_scenarios": "Skill管理:批量扫描并修复目录结构; 资产治理:统一 Universal Skill Schema 目录; 发布前检查:迁移后修复路径与缺失文件",
        "quick_tip": "传入单个 Skill 或 skills 目录路径，先 dry-run 再批量修复结构问题",
    },
    "da-ecommerce-ml-modeling-advisor": {
        "business_domain": "跨境电商",
        "tech_type": "DataAnalytics",
        "ecommerce_scenarios": "数据洞察:预测与分群建模方案; 营销运营:优惠券响应与LTV建模; VOC策略:评论主题聚类与下游预测接入",
        "quick_tip": "描述预测或分群业务问题和可用数据，自动输出标签、特征、模型、验证、解释、监控和动作映射方案",
    },
    "company-research": {
        "business_domain": "跨境电商",
        "tech_type": "MarketResearch",
        "ecommerce_scenarios": "公司尽调:融资估值团队治理风险研究; BD准备:source-backed公司画像; 竞品深挖:公司级风险和动态核实",
        "quick_tip": "输入公司名、使用场景和L1-L4深度，自动输出带source tier、confidence和Notes的公司研究报告",
    },
    "cross-border-product-selection": {
        "business_domain": "跨境电商",
        "tech_type": "ProductResearch",
        "ecommerce_scenarios": "数据采集:ASIN/detail page生成SKU级JSON/CSV; 选品验证:variant价格图片和字段完整性校验; 数据治理:拒绝listing-only和mock填充",
        "quick_tip": "输入ASIN列表、类目页或授权详情页，自动提取并校验SKU级选品数据",
    },
}


def load_existing_csv(csv_path: Path) -> Dict[str, dict]:
    if not csv_path.exists():
        return {}
    with open(csv_path, "r", encoding="utf-8") as f:
        return {row["name"]: row for row in csv.DictReader(f)}


def build_existing_lookup(existing: Dict[str, dict]) -> Dict[str, dict]:
    """Map current skill names and known historical aliases to their existing CSV rows."""
    lookup = dict(existing)
    for current_name, aliases in RENAMED_SKILL_ALIASES.items():
        if current_name in lookup:
            continue
        for alias in aliases:
            if alias in existing:
                lookup[current_name] = existing[alias]
                break
    return lookup


def apply_existing_manual_fields(info: SkillInfo, old: dict) -> None:
    for field in PRESERVED_MANUAL_FIELDS:
        old_val = old.get(field, "")
        if old_val and old_val != "[TODO]":
            setattr(info, field, old_val)


def apply_manual_overrides(info: SkillInfo) -> None:
    for field, value in MANUAL_FIELD_OVERRIDES.get(info.name, {}).items():
        setattr(info, field, value)


def load_taxonomy_derivations(repo_root: Path) -> dict:
    """Load org_taxonomy sanbao assignments for deterministic governance-field derivation."""
    tax_path = repo_root / "src" / "backend" / "app" / "data" / "org_taxonomy.json"
    if not tax_path.is_file():
        return {}
    try:
        data = json.loads(tax_path.read_text(encoding="utf-8"))
    except (json.JSONDecodeError, OSError):
        return {}
    scenario_titles = {s.get("key"): s.get("title", "") for s in data.get("scenarios", [])}
    sub_titles = {}
    for s in data.get("scenarios", []):
        for sub in s.get("subs", []):
            sub_titles[sub.get("key")] = sub.get("title", "")
    return {
        "assignments": data.get("sanbao_assignments") or {},
        "scenario_titles": scenario_titles,
        "sub_titles": sub_titles,
    }


_TECH_TYPE_HINTS = (
    ("生成", "Generator"), ("创作", "Generator"), ("撰写", "Generator"),
    ("分析", "Analyzer"), ("审计", "Analyzer"), ("评估", "Analyzer"),
    ("监控", "Monitor"), ("追踪", "Monitor"),
    ("采集", "Collector"), ("抓取", "Collector"), ("爬", "Collector"),
    ("编排", "Orchestrator"), ("自动化", "Orchestrator"),
)


def apply_taxonomy_derived_fields(info: SkillInfo, derivations: dict) -> None:
    """Fill remaining [TODO] governance fields from taxonomy assignments (batch-promoted skills)."""
    if not derivations:
        return
    assignments = derivations.get("assignments", {})
    assignment = assignments.get(info.name) or {}
    if info.ecommerce_scenarios == "[TODO]":
        sc_title = derivations.get("scenario_titles", {}).get(assignment.get("scenario"), "")
        sub_title = derivations.get("sub_titles", {}).get(assignment.get("sub"), "")
        if sc_title:
            info.ecommerce_scenarios = f"{sc_title}:{sub_title}" if sub_title else sc_title
        else:
            info.ecommerce_scenarios = "通用方法:跨场景适用的通用能力"
    if info.business_domain == "[TODO]":
        info.business_domain = "跨境电商"
    if info.tech_type == "[TODO]":
        haystack = f"{info.description} {info.core_function}"
        info.tech_type = next(
            (tt for needle, tt in _TECH_TYPE_HINTS if needle in haystack),
            "Analyzer",
        )
    if info.quick_tip == "[TODO]":
        first = re.split(r"[。\.!\?\n]", info.description or "", maxsplit=1)[0].strip()
        info.quick_tip = (first[:60] or f"使用 {info.name} 完成对应任务")
    if not info.core_function.strip():
        first = re.split(r"[。\.!\?\n]", info.description or "", maxsplit=1)[0].strip()
        info.core_function = first[:120]
    if not info.input.strip():
        info.input = "用户的任务描述与相关业务资料"
    if not info.output.strip():
        info.output = "结构化分析结果与可执行建议"



def count_todo_fields(skills: List[SkillInfo]) -> Dict[str, int]:
    return {
        field: sum(1 for skill in skills if getattr(skill, field) == "[TODO]")
        for field in PRESERVED_MANUAL_FIELDS
    }


def clean_for_csv(value: str) -> str:
    if not value:
        return ""
    value = value.replace("\n", " ").replace("\r", " ")
    value = value.replace(",", "；")  # 内部逗号转中文分号，保留可读性
    return " ".join(value.split())


def save_csv(csv_path: Path, skills: List[SkillInfo]) -> None:
    with open(csv_path, "w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=FIELDNAMES,
            quoting=csv.QUOTE_MINIMAL,
            lineterminator="\n",
        )
        writer.writeheader()
        for s in skills:
            writer.writerow({k: clean_for_csv(v) for k, v in asdict(s).items()})


# ---------------------------------------------------------------------------
# 主流程
# ---------------------------------------------------------------------------

def main() -> int:
    parser = argparse.ArgumentParser(description="Sync SKILL.md frontmatter -> CSV.")
    parser.add_argument(
        "--repo-root",
        type=Path,
        default=Path(__file__).resolve().parents[2],
        help="Repository root (default: inferred from script path)",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Don't write CSV, just print summary.",
    )
    args = parser.parse_args()

    repo_root = args.repo_root.resolve()
    skills_dir = repo_root / "skills"
    csv_path = repo_root / "layout" / "skills_structure.csv"

    if not skills_dir.exists():
        sys.stderr.write(f"❌ skills/ not found under {repo_root}\n")
        return 2

    print(f"🔍 Scanning {skills_dir}")
    skill_dirs = sorted(
        d for d in skills_dir.iterdir()
        if d.is_dir() and not d.name.startswith(".")
    )
    print(f"Found {len(skill_dirs)} skill directories")

    existing = load_existing_csv(csv_path)
    existing_lookup = build_existing_lookup(existing)
    skills: List[SkillInfo] = []
    new_count = 0
    updated_count = 0
    skipped: List[str] = []

    taxonomy_derivations = load_taxonomy_derivations(repo_root)
    for skill_dir in skill_dirs:
        info = parse_skill_md(skill_dir)
        if not info:
            skipped.append(skill_dir.name)
            continue

        old = existing_lookup.get(info.name)
        if old:
            apply_existing_manual_fields(info, old)
            updated_count += 1
        else:
            new_count += 1

        apply_manual_overrides(info)
        apply_taxonomy_derived_fields(info, taxonomy_derivations)

        skills.append(info)
        print(f"  ✅ {info.name}  [{info.complexity or '?'}]  compat={info.compatibility or '∅'}")

    from sync_runtime_registry import canonical_relationship_name
    active_skill_names = {info.name for info in skills}
    for info in skills:
        parts = [
            item.strip()
            for item in re.split(r"[,，;；]", info.related_skills or "")
            if item.strip()
        ]
        canonical_parts: List[str] = []
        for part in parts:
            canonical = canonical_relationship_name(part)
            if (
                canonical in active_skill_names
                and canonical != info.name
                and canonical not in canonical_parts
            ):
                canonical_parts.append(canonical)
        info.related_skills = "；".join(canonical_parts)

    if skipped:
        print("\n⚠️  Skipped (no SKILL.md):")
        for name in skipped:
            print(f"  - {name}")

    todo_counts = count_todo_fields(skills)
    print(f"\n📊 Summary: total={len(skills)}, new={new_count}, updated={updated_count}")
    print(f"  TODOs: business_domain={todo_counts['business_domain']}, "
          f"tech_type={todo_counts['tech_type']}, "
          f"ecommerce_scenarios={todo_counts['ecommerce_scenarios']}, "
          f"quick_tip={todo_counts['quick_tip']}")

    if args.dry_run:
        print("\n💡 Dry-run mode: CSV not written.")
        return 0

    save_csv(csv_path, skills)
    print(f"\n💾 Saved to: {csv_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
