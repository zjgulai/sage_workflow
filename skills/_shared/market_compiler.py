"""Deterministic Sanbao Market compiler and bundle builder.

Compiles production skills in `skills/` into:
1. `market_catalog.json` — backing Sanbao's `generic-skill-catalog-v1` HTTPS feed
   and the Sage Store Workflow `/market` UI.
2. Self-contained `SKILL.md` payloads (`<= 60,000` UTF-16 code units, UTF-8) for
   Sanbao two-phase remote preview/confirm installation (`ADR-0532` / `ADR-0533`).
3. Clean UTF-8 multi-file bundles (`<= 16` files, `<= 262,144` total chars) matching
   Sanbao `scanSkillBundleDir` and `installSkillFiles` (`ADR-0517`).
"""

from __future__ import annotations

import csv
import hashlib
import io
import json
import re
import zipfile
from pathlib import Path
from typing import Any

import yaml

from skills._shared.seller_sanitizer import (  # noqa: E402  # pyright: ignore[reportMissingImports]
    sanitize_catalog_item,
    sanitize_seller_text,
)

SKILL_ID_RE = re.compile(r"^[a-z0-9][a-z0-9-]{0,62}$")
SKILL_INSTALL_PATH_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9._/-]{0,127}$")

MAX_COMPILED_MD_CHARS = 60_000
MAX_BUNDLE_FILES = 16
MAX_BUNDLE_FILE_CHARS = 65_536
MAX_BUNDLE_TOTAL_CHARS = 262_144

LUTE_TO_SANBAO_BRIDGE: dict[str, str] = {
    "bm-brand-voice-extractor": "brand-voice-glossary",
    "bm-marketing-content-suite": "marketing-content-suite",
    "bm-viral-video-analyzer": "viral-video-analyzer",
    "cbec-ai-product-designer": "ai-product-designer",
    "cbec-amazon-listing-expert": "amazon-listing-expert",
    "cbec-bestseller-pattern-analyzer": "bestseller-pattern-decoder",
    "cbec-category-sourcing-report": "cross-border-category-feasibility",
    "cbec-customer-voice-analyzer": "customer-voice-analyzer",
    "cbec-etsy-seo-optimizer": "etsy-seo-optimizer",
    "cbec-intelligence-radar": "cross-border-intel-radar",
    "cbec-logo-designer": "brand-logo-designer",
    "cbec-market-insight-selector": "market-insight-product-selection",
    "cbec-market-viability-auditor": "market-viability-auditor",
    "cbec-product-attribute-analyzer": "product-attribute-analyzer",
    "cbec-product-data-analyzer": "product-data-deep-analysis",
    "cbec-scenario-product-scout": "scenario-driven-product-scout",
    "cbec-tech-pack-generator": "tech-pack-generator",
    "cbec-trend-timing-analyzer": "trend-stage-timing-analyzer",
    "com-knowledge-extractor": "knowledge-extraction-expert",
    "cross-border-product-selection": "cross-border-selection",
    "da-amazon-sorftime-research": "amazon-sorftime-research",
    "da-ecommerce-ml-modeling-advisor": "ecommerce-ml-modeling-advisor",
    "da-social-sentiment-tracker": "brand-mention-tracking",
    "da-voc-sentiment-analyzer": "voc-sentiment-analyzer",
    "data-web-scrapy-designer": "web-scraping-plan-designer",
    "ecom-csv-processor": "ecommerce-csv-processing",
    "ecom-daily-report": "ecommerce-daily-report",
    "ecom-main-hub": "ecommerce-analytics-controller",
    "ecom-monthly-review": "ecommerce-monthly-review",
    "ecom-platform-price-monitor": "platform-price-monitor",
    "ecom-promo-analysis": "performance-tracking",
    "ecom-quarterly-strategy": "ecommerce-quarterly-strategy",
    "gtm-gtm-strategy-planner": "gtm-strategy-planner",
    "gtm-icp-profiler": "icp-profiler",
    "gtm-outreach-automation": "outreach-automation",
    "kee-anchor-based-text-splitter": "anchor-text-splitter",
    "kee-knowledge-similarity-analyzer": "knowledge-similarity-analyzer",
    "kee-mece-knowledge-extractor": "mece-knowledge-extractor",
    "kee-semantic-bucketer": "semantic-bucketer",
    "kee-semantic-density-analyzer": "semantic-density-analyzer",
    "kee-semantic-document-chunker": "semantic-doc-chunker",
    "kee-taxonomy-normalizer": "terminology-standardizer",
    "lute-llm-tech-research": "llm-tech-research",
    "lute-skills-creator": "skill-creator",
    "lute-skills-doctor": "skill-structure-doctor",
    "lute-skills-eval": "skill-evaluator",
    "lute-skills-manage": "skill-family-manager",
    "lute-skills-opt": "skill-optimizer",
    "mkt-ad-creative": "ad-creative",
    "mkt-cold-email": "cold-email",
    "mkt-competitor-alternatives": "competitor-alternatives",
    "mkt-copywriting": "copywriting",
    "mkt-cro-optimization": "optimize-ecommerce-page-conversion",
    "mkt-email-sequence": "email-automation-flow-builder",
    "mkt-launch-strategy": "launch-strategy",
    "mkt-main-hub": "ecommerce-marketing",
    "mkt-paid-ads": "paid-advertising",
    "mkt-social-content": "social-content",
    "pp-competitor-intelligence": "competitor-profiling",
    "pp-jtbd-analyzer": "jtbd-analyzer",
    "pp-product-research-matrix": "product-research-matrix",
    "scm-inventory-forecaster": "inventory-demand-forecaster",
    "scm-logistics-optimizer": "international-shipping-customs",
    "scm-logistics-tracker": "logistics-tracker",
    "scm-main-hub": "supply-chain-controller",
    "scm-supplier-evaluator": "supplier-evaluator",
    "seo-competitor-analyzer": "seo-competitor-analysis",
    "seo-content-optimizer": "ecommerce-seo-optimizer",
    "seo-geo-optimizer": "geo-optimizer",
    "seo-main-hub": "seo-controller",
    "seo-multilingual": "multilingual-seo",
    "seo-technical-audit": "seo-page-audit",
    "so-amazon-competitor-monitor": "amazon-competitor-monitor",
    "so-amazon-listing-optimizer": "amz-product-optimizer",
    "so-amazon-ppc-analyzer": "amazon-ppc-campaign-manager",
    "so-ecommerce-price-monitor": "ecommerce-price-monitor",
    "so-multi-platform-listing-generator": "multi-platform-listing-generator",
    "voc-single-post-intelligence-mining": "single-post-intel-mining",
}

ALL_LUTE_PREFIXES = (
    "lute-skills-",
    "cbec-",
    "ecom-",
    "mkt-",
    "scm-",
    "seo-",
    "kee-",
    "gtm-",
    "voc-",
    "com-",
    "da-",
    "bm-",
    "so-",
    "pp-",
    "lute-",
)

FORBIDDEN_HOST_PATTERNS: tuple[tuple[str, re.Pattern[str]], ...] = (
    ("deepseek-harness-brand", re.compile(r"DeepSeek\s+Harness", re.IGNORECASE)),
    ("dsh-env-note", re.compile(r"环境说明（DSH）")),
    ("dsh-home-path", re.compile(r"~/\.dsh/")),
    ("dsh-plugin-cmd", re.compile(r"\bdsh\s+plugin\s+add\b")),
    ("dsh-chinese-patch", re.compile(r"dsh-chinese-skill-patch")),
)

EXCLUDED_BUNDLE_TOP_DIRS = {"tests", "eval-reports", ".skill-meta", "__pycache__", ".doctor-backup"}
EXCLUDED_BUNDLE_FILENAMES = {"README.md", "LICENSE", ".gitkeep", ".DS_Store"}


def bridge_lute_to_sanbao(skill_name: str, sanbao_names: set[str] | None = None) -> str | None:
    if sanbao_names is not None and skill_name in sanbao_names:
        return skill_name
    mapped = LUTE_TO_SANBAO_BRIDGE.get(skill_name)
    if mapped and (sanbao_names is None or mapped in sanbao_names):
        return mapped
    for prefix in ALL_LUTE_PREFIXES:
        if skill_name.startswith(prefix):
            stripped = skill_name[len(prefix) :]
            if sanbao_names is None or stripped in sanbao_names:
                return stripped
    return skill_name if sanbao_names is None else None


def sanitize_host_sovereignty(text: str) -> str:
    cleaned = text.replace("环境说明（DSH）", "运行环境说明")
    cleaned = re.sub(r"DeepSeek\s+Harness", "Sage Runtime", cleaned, flags=re.IGNORECASE)
    cleaned = cleaned.replace("~/.dsh/skills", "<SAGE_SKILLS_ROOT>")
    cleaned = cleaned.replace("~/.dsh/", "<SAGE_DATA_ROOT>/")
    cleaned = re.sub(r"^.*dsh-chinese-skill-patch.*\n?", "", cleaned, flags=re.MULTILINE)
    cleaned = re.sub(r"\bdsh\s+plugin\s+add\b", "sage extension install", cleaned)
    return cleaned


def check_sovereignty_leaks(text: str) -> list[str]:
    return [code for code, pat in FORBIDDEN_HOST_PATTERNS if pat.search(text)]


def _split_frontmatter(raw_md: str) -> tuple[dict[str, Any], str]:
    m = re.match(r"^---\s*\n(.*?)\n---\s*\n?", raw_md, re.DOTALL)
    if not m:
        return {}, raw_md
    try:
        fm = yaml.safe_load(m.group(1)) or {}
    except yaml.YAMLError:
        fm = {}
    return (fm if isinstance(fm, dict) else {}), raw_md[m.end() :]


def _extract_display_name(skill_name: str, fm: dict[str, Any], body: str) -> str:
    for key in ("displayName", "title"):
        val = fm.get(key)
        if isinstance(val, str) and val.strip():
            return val.strip()[:120]
    for line in body.splitlines():
        m = re.match(r"^#\s+(.+?)\s*$", line.strip())
        if m:
            heading = re.sub(r"`|\*\*", "", m.group(1)).strip()
            if heading:
                return heading[:120]
    return skill_name


def compile_self_contained_skill_md(skill_dir: Path) -> str:
    skill_md_path = skill_dir / "SKILL.md"
    raw = skill_md_path.read_text(encoding="utf-8")
    fm, body = _split_frontmatter(raw)

    skill_id = skill_dir.name
    display_name = _extract_display_name(skill_id, fm, body)
    version = str(fm.get("version") or "1.0.0").strip()
    raw_desc = fm.get("description")
    desc_str = (
        " ".join(str(x) for x in raw_desc)
        if isinstance(raw_desc, list)
        else str(raw_desc or display_name)
    )
    desc_clean = sanitize_host_sovereignty(re.sub(r"\s+", " ", desc_str).strip())[:1000]

    header_obj: dict[str, Any] = {
        "name": skill_id,
        "displayName": display_name,
        "version": version,
        "description": desc_clean,
    }
    if fm.get("complexity"):
        header_obj["complexity"] = str(fm["complexity"])
    if isinstance(fm.get("when_not_to_use"), list) and fm["when_not_to_use"]:
        header_obj["when_not_to_use"] = [str(x)[:200] for x in fm["when_not_to_use"][:8]]

    fm_yaml = yaml.safe_dump(header_obj, allow_unicode=True, sort_keys=False, width=120).strip()
    clean_body = sanitize_host_sovereignty(body.strip())
    assembled = f"---\n{fm_yaml}\n---\n\n{clean_body}\n"

    refs_dir = skill_dir / "references"
    if refs_dir.is_dir() and len(assembled) < MAX_COMPILED_MD_CHARS - 2000:
        ref_files = sorted(p for p in refs_dir.glob("*.md") if p.is_file())
        appendix_blocks: list[str] = []
        budget = MAX_COMPILED_MD_CHARS - len(assembled) - 200
        for rf in ref_files[:6]:
            if budget <= 600:
                break
            try:
                ref_txt = sanitize_host_sovereignty(rf.read_text(encoding="utf-8").strip())
            except OSError:
                continue
            if not ref_txt:
                continue
            per_file_cap = min(4500, budget - 120)
            snippet = ref_txt[:per_file_cap]
            if len(ref_txt) > per_file_cap:
                snippet += "\n\n> [参考摘要已按单文件安装体积上限裁剪]"
            block = f"### 附：`references/{rf.name}`\n\n{snippet}"
            appendix_blocks.append(block)
            budget -= len(block) + 4
        if appendix_blocks:
            assembled += "\n---\n\n## 内联参考资料（Sanbao 单文件分发附表）\n\n" + "\n\n".join(appendix_blocks) + "\n"

    if len(assembled) > MAX_COMPILED_MD_CHARS:
        assembled = assembled[: MAX_COMPILED_MD_CHARS - 80].rstrip() + "\n\n> [已按 60K 字符上限截断]\n"
    return sanitize_seller_text(assembled)


def collect_sanbao_bundle_files(skill_dir: Path) -> list[tuple[str, str]]:
    compiled_md = compile_self_contained_skill_md(skill_dir)
    selected: list[tuple[str, str]] = [("SKILL.md", compiled_md)]
    total_chars = len(compiled_md)

    candidates: list[tuple[int, str, Path]] = []
    for f in sorted(skill_dir.rglob("*")):
        if not f.is_file():
            continue
        rel_parts = f.relative_to(skill_dir).parts
        if not rel_parts or rel_parts[0] in EXCLUDED_BUNDLE_TOP_DIRS:
            continue
        if any(p.startswith(".") or p == "__pycache__" for p in rel_parts):
            continue
        if f.name in EXCLUDED_BUNDLE_FILENAMES or f.name == "SKILL.md":
            continue
        if f.name.startswith("test_") or f.name.endswith("_test.py"):
            continue
        rel = f.relative_to(skill_dir).as_posix()
        if not SKILL_INSTALL_PATH_RE.match(rel) or ".." in rel_parts:
            continue
        top = rel_parts[0]
        prio = 1 if top == "references" else 2 if top == "scripts" else 3 if top == "examples" else 4
        candidates.append((prio, rel, f))

    candidates.sort(key=lambda item: (item[0], item[1]))
    for _prio, rel, path in candidates:
        if len(selected) >= MAX_BUNDLE_FILES:
            break
        try:
            raw_bytes = path.read_bytes()
            text = raw_bytes.decode("utf-8")
        except (OSError, UnicodeDecodeError):
            continue
        text = sanitize_host_sovereignty(text)
        if not (1 <= len(text) <= MAX_BUNDLE_FILE_CHARS):
            continue
        if total_chars + len(text) > MAX_BUNDLE_TOTAL_CHARS:
            continue
        selected.append((rel, text))
        total_chars += len(text)

    return selected


def build_sanbao_bundle_zip(skill_dir: Path) -> bytes:
    files = collect_sanbao_bundle_files(skill_dir)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for rel, content in files:
            info = zipfile.ZipInfo(rel, date_time=(2026, 1, 1, 0, 0, 0))
            info.external_attr = 0o644 << 16
            zf.writestr(info, content.encode("utf-8"))
    return buf.getvalue()


def _latest_routing_skill_scores(repo_root: Path) -> dict[str, float]:
    runs_dir = repo_root / "eval" / "runs"
    if not runs_dir.is_dir():
        return {}
    best_mtime = -1.0
    best_cases: list[dict[str, Any]] = []
    for p in runs_dir.glob("*.json"):
        try:
            d = json.loads(p.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            continue
        lex = d.get("lexical")
        if isinstance(lex, dict) and isinstance(lex.get("cases"), list) and lex.get("n_cases"):
            mt = p.stat().st_mtime
            if mt > best_mtime:
                best_mtime = mt
                best_cases = lex["cases"]
    totals: dict[str, list[int]] = {}
    for c in best_cases:
        exp = str(c.get("expected") or "")
        if not exp:
            continue
        slot = totals.setdefault(exp, [0, 0])
        slot[0] += int(bool(c.get("hit1")))
        slot[1] += 1
    return {k: round(v[0] / v[1], 3) for k, v in totals.items() if v[1] > 0}


# Sanbao Market V2+ connector hint patterns: surface declarative MCP/tool
# dependencies so the client can pre-flight install requirements.
_CONNECTOR_HINTS: tuple[tuple[str, str], ...] = (
    ("ali1688", "ali1688-mcp"),
    ("1688", "ali1688-mcp"),
    ("amazon-sp-api", "amazon-sp-api-mcp"),
    ("sp-api", "amazon-sp-api-mcp"),
    ("keepa", "keepa-mcp"),
    ("feishu", "feishu-mcp"),
    ("lark", "feishu-mcp"),
    ("superset", "superset-mcp"),
    ("playwright", "playwright-mcp"),
    ("firecrawl", "firecrawl-mcp"),
)


def detect_required_connectors(fm: dict, body: str) -> list[str]:
    """Deterministically extract external connector dependencies.

    Explicit frontmatter `required_connectors` wins; otherwise scan the body
    for well-known integration markers. Returns sorted unique connector ids.
    """
    explicit = fm.get("required_connectors")
    if isinstance(explicit, list) and explicit:
        return sorted({str(c).strip() for c in explicit if str(c).strip()})
    lowered = body.lower()
    found = {
        conn
        for needle, conn in _CONNECTOR_HINTS
        if needle in lowered
    }
    return sorted(found)


def derive_eval_badge(typed_contract: bool, policy_classified: bool, routing_hit1: float | None) -> dict:
    """Compose the Sanbao V2+ eval badge from deterministic evidence layers."""
    layers: list[str] = []
    if typed_contract and policy_classified:
        layers.append("L1-contract")
    if isinstance(routing_hit1, (int, float)) and routing_hit1 >= 0.9:
        layers.append("routing-verified")
    return {
        "level": len(layers),
        "layers": layers,
        "routing_hit1": routing_hit1,
    }


def build_market_catalog(repo_root: Path) -> tuple[dict[str, Any], list[str]]:
    errors: list[str] = []
    skills_root = repo_root / "skills"
    csv_path = repo_root / "layout" / "skills_structure.csv"
    reg_path = repo_root / "layout" / "skill_runtime_registry.yaml"
    tax_path = repo_root / "src" / "backend" / "app" / "data" / "org_taxonomy.json"

    csv_rows: dict[str, dict[str, str]] = {}
    if csv_path.is_file():
        with csv_path.open(encoding="utf-8", newline="") as f:
            csv_rows = {r["name"]: r for r in csv.DictReader(f) if r.get("name")}

    reg_skills: dict[str, Any] = {}
    if reg_path.is_file():
        loaded = yaml.safe_load(reg_path.read_text(encoding="utf-8")) or {}
        if isinstance(loaded, dict) and isinstance(loaded.get("skills"), dict):
            reg_skills = loaded["skills"]

    tax_lute: dict[str, dict[str, Any]] = {}
    experts_by_id: dict[str, dict[str, Any]] = {}
    scenarios_by_key: dict[str, str] = {}
    if tax_path.is_file():
        tax = json.loads(tax_path.read_text(encoding="utf-8"))
        for s in tax.get("lute_skills", []):
            tax_lute[s["name"]] = s
        for e in tax.get("experts", []):
            experts_by_id[e["id"]] = e
        for sc in tax.get("scenarios", []):
            scenarios_by_key[sc["key"]] = f"{sc.get('letter', '')} {sc.get('title', '')}".strip()

    routing_scores = _latest_routing_skill_scores(repo_root)

    items: list[dict[str, Any]] = []
    source_hashes: list[str] = []

    for skill_dir in sorted(skills_root.iterdir()):
        if not skill_dir.is_dir() or skill_dir.name.startswith(("_", ".")):
            continue
        skill_md = skill_dir / "SKILL.md"
        if not skill_md.is_file():
            continue

        skill_id = skill_dir.name
        if not SKILL_ID_RE.match(skill_id) or skill_id.endswith("-"):
            errors.append(f"invalid_sanbao_skill_id:{skill_id}")

        raw_bytes = skill_md.read_bytes()
        raw_sha = hashlib.sha256(raw_bytes).hexdigest()
        source_hashes.append(f"{skill_id}:{raw_sha}")

        fm, body = _split_frontmatter(raw_bytes.decode("utf-8"))
        compiled_md = compile_self_contained_skill_md(skill_dir)
        leaks = check_sovereignty_leaks(compiled_md)
        if leaks:
            errors.append(f"sovereignty_leak:{skill_id}:{','.join(leaks)}")
        if len(compiled_md) > MAX_COMPILED_MD_CHARS:
            errors.append(f"compiled_md_too_large:{skill_id}:{len(compiled_md)}")

        bundle_files = collect_sanbao_bundle_files(skill_dir)
        bundle_total_chars = sum(len(content) for _, content in bundle_files)
        if not (1 <= len(bundle_files) <= MAX_BUNDLE_FILES):
            errors.append(f"bundle_file_count_invalid:{skill_id}:{len(bundle_files)}")
        if bundle_total_chars > MAX_BUNDLE_TOTAL_CHARS:
            errors.append(f"bundle_total_chars_exceeded:{skill_id}:{bundle_total_chars}")
        for rel, content in bundle_files:
            if not SKILL_INSTALL_PATH_RE.match(rel):
                errors.append(f"bundle_invalid_path:{skill_id}:{rel}")
            if len(content) > MAX_BUNDLE_FILE_CHARS:
                errors.append(f"bundle_file_too_large:{skill_id}:{rel}:{len(content)}")
            file_leaks = check_sovereignty_leaks(content)
            if file_leaks:
                errors.append(f"bundle_sovereignty_leak:{skill_id}:{rel}:{','.join(file_leaks)}")

        row = csv_rows.get(skill_id, {})
        reg = reg_skills.get(skill_id, {}) if isinstance(reg_skills.get(skill_id), dict) else {}
        runtime = reg.get("runtime", {}) if isinstance(reg.get("runtime"), dict) else {}
        contract = reg.get("contract", {}) if isinstance(reg.get("contract"), dict) else {}
        t_info = tax_lute.get(skill_id, {})


        display_name = _extract_display_name(skill_id, fm, body)
        is_workflow = fm.get("skill_type") == "workflow-orchestration"
        business_domain = row.get("business_domain") or "跨境电商"
        scenario_key = t_info.get("scenario")
        category_label = scenarios_by_key.get(scenario_key, "") if scenario_key else business_domain
        if not category_label:
            category_label = business_domain
        if is_workflow:
            category_label = "工作流编排"

        summary = (
            row.get("quick_tip")
            or row.get("core_function")
            or str(fm.get("description") or "").splitlines()[0]
        ).strip()[:260]
        summary = sanitize_host_sovereignty(summary)

        expert_ids: list[str] = list(t_info.get("experts") or [])
        expert_badges = [
            {
                "id": eid,
                "alias": (experts_by_id.get(eid, {}).get("display_alias") or experts_by_id.get(eid, {}).get("alias") or eid),
                "title": experts_by_id.get(eid, {}).get("title") or "",
            }
            for eid in expert_ids
        ]

        declaration_sources = runtime.get("declaration_sources") if isinstance(runtime.get("declaration_sources"), dict) else {}
        required_policy_fields = ("allowed_tools", "risk_level", "side_effects", "approval_required", "network_access")
        policy_classified = isinstance(declaration_sources, dict) and all(
            declaration_sources.get(field) not in (None, "default_fail_closed")
            for field in required_policy_fields
        )
        typed_contract = contract.get("status") == "typed"
        trust = "official" if (policy_classified and typed_contract) else "verified"
        compiled_sha = hashlib.sha256(compiled_md.encode("utf-8")).hexdigest()

        item = {
                "id": skill_id,
                "slug": skill_id,
                "name": skill_id,
                "sanbao_alias": bridge_lute_to_sanbao(skill_id),
                "displayName": display_name,
                "title": display_name,
                "summary": summary,
                "description": sanitize_host_sovereignty(row.get("description") or summary)[:500],
                "category": category_label,
                "business_domain": business_domain,
                "scenario_key": scenario_key,
                "sub_scenario": t_info.get("sub"),
                "tech_type": row.get("tech_type") or "Analyzer",
                "complexity": row.get("complexity") or str(fm.get("complexity") or "standard"),
                "author": "Sage 官方精选",
                "version": str(fm.get("version") or "1.0.0"),
                "trust": trust,
                "peerStatus": "ok",
                "installable": True,
                "input_summary": row.get("input") or "",
                "output_summary": row.get("output") or "",
                "experts": expert_badges,
                "recommended_experts": list(expert_ids),
                "routing_hit1": routing_scores.get(skill_id),
                "has_executable_script": bool(runtime.get("executable")),
                "entrypoint": runtime.get("entrypoint"),
                "policy_classified": policy_classified,
                "typed_contract": typed_contract,
                "risk_level": runtime.get("risk_level") or "unclassified",
                "source_skill_sha256": raw_sha,
                "compiled_md_chars": len(compiled_md),
                "compiled_md_sha256": compiled_sha,
                "bundle_file_count": len(bundle_files),
                "bundle_total_chars": bundle_total_chars,
                "bundle_files": [rel for rel, _ in bundle_files],
                "required_connectors": detect_required_connectors(fm, body),
                "eval_badge": derive_eval_badge(typed_contract, policy_classified, routing_scores.get(skill_id)),
                "min_sanbao_version": "0.2.6",
                "declared_supply_state": "document_only" if is_workflow else ("candidate" if (bool(runtime.get("executable")) and typed_contract) else "preparing"),
                "runtime_gate_state": "not_runnable" if is_workflow else "not_verified",
                "store_registry_state": "not_registered",
                "changelog": [
                    {
                        "version": str(fm.get("version") or "1.0.0"),
                        "notes": "经 Sage 精炼工作台六门禁管道编译上架",
                    }
                ],
                # Sanbao Market V2+ forward-compatible fields (ADR-0026 Track A / Spec #38 W2).
                # 对端归一化只取已知字段，多余键忽略，不破坏 generic-skill-catalog-v1 契约。
                "kind": "workflow" if is_workflow else "skill",
                "presetUrl": (
                    "/api/market/v1/presets.json" if is_workflow else None
                ),
                "expertBundleUrl": None,  # Track B（对端窗口后 PR），暂保留为空
            }
        items.append(sanitize_catalog_item(item))

    catalog_digest = hashlib.sha256("\n".join(source_hashes).encode("utf-8")).hexdigest()
    categories = sorted(
        {item["category"] for item in items if item.get("category")}
        | ({"工作流编排"} if any(item.get("kind") == "workflow" for item in items) else set())
    )

    catalog = {
        "$schema": "sanbao-market-catalog.v2",
        "adapter": "generic-skill-catalog-v1",
        "generator": "scripts/compile_sanbao_market.py",
        "catalog_sha256": catalog_digest,
        "total": len(items),
        "categories": categories,
        "bounds": {
            "max_compiled_md_chars": MAX_COMPILED_MD_CHARS,
            "max_bundle_files": MAX_BUNDLE_FILES,
            "max_bundle_file_chars": MAX_BUNDLE_FILE_CHARS,
            "max_bundle_total_chars": MAX_BUNDLE_TOTAL_CHARS,
        },
        "skills": items,
    }
    return catalog, errors
