"""Batch Refinery Engine & Ambiguity Ranker (S1 / ADR-0005).

Deterministic, zero-LLM batch supply machinery:

1. `resolve_alignment_entry` — resolve the best on-disk source directory for a
   `sanbao-alignment.json` entry via canonical -> backup -> candidates chain with
   deep wrapper descent (BFS for the directory actually containing SKILL.md).
2. `sanitize_private_context` — mandatory desensitization for Tier A / governed
   sources (machine paths, private IPs, phones, internal hosts) before intake.
3. `score_ambiguous_candidate` / `rank_ambiguous_entry` — composite ranking for
   the 82 multi-version `ambiguous` entries (doctor 50% + rule density 20% +
   structure 15% + host-leak-free 15%).
4. `auto_verdict_rules` — deterministic MIGRATED/REWRITTEN disposition for the
   atomic rule ledger after normalization.
5. `generate_routing_cases` — positive queries mined from evals.json / trigger
   phrases + hard negatives borrowed from nearest twin bench cases.

Pure stdlib + yaml + skills._shared imports. NEVER imports `app.*` so it stays
usable from standalone scripts and gates (see ADR-0004 import constraint).
"""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

import yaml

# ---------------------------------------------------------------------------
# 1. Source resolution
# ---------------------------------------------------------------------------

SKIP_RESOLVE_DIRS = {".git", "__pycache__", "node_modules", "evals"}
MAX_SCAN_DEPTH = 4


def find_skill_root(base: Path) -> Path | None:
    """BFS descend (<=4 levels) to the directory that actually holds SKILL.md.

    Prefers a directory whose name matches the skill slug, then the shallowest
    SKILL.md container. Falls back to the directory with the largest markdown
    payload when no SKILL.md exists anywhere (convertible content).
    """
    if base.is_file():
        return base.parent if base.name == "SKILL.md" else None
    if not base.is_dir():
        return None

    best_named: Path | None = None
    best_any: Path | None = None
    best_md_dir: Path | None = None
    best_md_size = 0
    slug = base.name.lower()

    queue: list[tuple[Path, int]] = [(base, 0)]
    seen: set[Path] = set()
    while queue:
        cur, depth = queue.pop(0)
        if cur in seen or depth > MAX_SCAN_DEPTH:
            continue
        seen.add(cur)
        try:
            children = list(cur.iterdir())
        except OSError:
            continue
        files = [f for f in children if f.is_file()]
        if any(f.name == "SKILL.md" for f in files):
            if cur.name.lower() == slug or cur.name.lower().endswith(slug):
                if best_named is None:
                    best_named = cur
            elif best_any is None:
                best_any = cur
        md_size = sum(f.stat().st_size for f in files if f.suffix == ".md")
        if md_size > best_md_size:
            best_md_size = md_size
            best_md_dir = cur
        if depth < MAX_SCAN_DEPTH:
            for d in children:
                if d.is_dir() and d.name not in SKIP_RESOLVE_DIRS and not d.name.startswith("."):
                    queue.append((d, depth + 1))

    if (base / "SKILL.md").is_file():
        return base
    return best_named or best_any or best_md_dir


def accio_stub_oss_url(source_dir: Path) -> str | None:
    """Return the official zip URL when the directory is an Accio 'Not downloaded' stub."""
    meta = source_dir / "metadata.json"
    readme = source_dir / "README.md"
    if not meta.is_file():
        return None
    try:
        data = json.loads(meta.read_text(encoding="utf-8", errors="replace"))
    except (json.JSONDecodeError, OSError):
        return None
    oss = str(data.get("oss") or "")
    if not oss.startswith("https://"):
        return None
    if readme.is_file():
        head = readme.read_text(encoding="utf-8", errors="replace")[:200]
        if "Not downloaded" in head:
            return oss
        # Small metadata-only shells are also treated as stubs
    md_bytes = sum(f.stat().st_size for f in source_dir.glob("*.md") if f.is_file())
    if md_bytes < 1500:
        return oss
    return None


def resolve_alignment_entry(entry: dict[str, Any]) -> dict[str, Any]:
    """Resolve the best on-disk source for one sanbao-alignment entry.

    Chain: canonical absolute path -> canonical backup -> candidates (in order).
    Each candidate is deep-scanned for the real skill root.
    """
    attempts: list[dict[str, Any]] = []

    def _try(path_str: str | None, origin: str) -> dict[str, Any] | None:
        if not path_str:
            return None
        p = Path(path_str)
        if not p.is_absolute():
            p = Path(__file__).resolve().parents[2] / p
        if not p.exists():
            attempts.append({"origin": origin, "path": path_str, "exists": False})
            return None
        root = find_skill_root(p)
        if root is None:
            attempts.append({"origin": origin, "path": path_str, "exists": True, "usable": False})
            return None
        return {"origin": origin, "path": str(p), "root": root}

    canon = entry.get("canonical") or {}
    canon_path = canon.get("path")
    hit = None
    if canon_path and Path(canon_path).is_absolute():
        hit = _try(canon_path, "canonical")
    if hit is None:
        hit = _try(canon.get("backup"), "backup")
    if hit is None:
        for idx, cand in enumerate(entry.get("candidates") or []):
            hit = _try(cand.get("path"), f"candidate[{idx}]:{cand.get('root', '?')}")
            if hit is not None:
                break

    if hit is None:
        return {"resolved": False, "attempts": attempts}

    root = hit["root"]
    oss = accio_stub_oss_url(root) if root.is_dir() else None
    skill_md = root / "SKILL.md"
    md_files = [f for f in root.rglob("*.md") if f.is_file() and "__pycache__" not in f.parts] if root.is_dir() else []
    total_md = sum(f.stat().st_size for f in md_files)
    return {
        "resolved": True,
        "origin": hit["origin"],
        "source_path": hit["path"],
        "root": str(root),
        "has_skill_md": skill_md.is_file(),
        "md_file_count": len(md_files),
        "total_md_bytes": total_md,
        "is_stub": oss is not None or total_md < 1500,
        "accio_oss_url": oss,
        "attempts": attempts,
    }


# ---------------------------------------------------------------------------
# 2. Deterministic private-context desensitization
# ---------------------------------------------------------------------------

MACHINE_PATH_RE = re.compile(r"/Users/[A-Za-z0-9._-]+/|C:\\Users\\[A-Za-z0-9._-]+\\")
PRIVATE_IPV4_RE = re.compile(
    r"\b(?:10\.\d{1,3}\.\d{1,3}\.\d{1,3}|192\.168\.\d{1,3}\.\d{1,3}|172\.(?:1[6-9]|2\d|3[01])\.\d{1,3}\.\d{1,3})\b"
)
PUBLIC_IPV4_RE = re.compile(r"\b(?!\d{4}\.\d{2}\.\d{2})(\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3})\b")
PHONE_RE = re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)")
SSH_ALIAS_RE = re.compile(r"\bssh\s+(?:[a-z0-9]+@)?(workflow|prod|production|tencent|aliyun|qcloud)\b", re.I)
INTERNAL_HOST_RE = re.compile(r"\b(?:workflow\.sagegogo\.com|voc\.lute-tlz-dddd\.top|mkt\.lute-tlz-dddd\.top)\b", re.I)


def sanitize_private_context(text: str) -> tuple[str, list[str]]:
    """Parameterize machine/private identifiers. Returns (cleaned_text, actions)."""
    actions: list[str] = []
    out = text

    def _sub(pattern: re.Pattern[str], repl: str, label: str) -> None:
        nonlocal out
        new, n = pattern.subn(repl, out)
        if n:
            out = new
            actions.append(f"{label}x{n}")

    _sub(MACHINE_PATH_RE, "~/", "machine_path")
    _sub(PRIVATE_IPV4_RE, "<internal-host>", "private_ipv4")
    _sub(PHONE_RE, "[联系方式已脱敏]", "phone")
    _sub(INTERNAL_HOST_RE, "<internal-service-host>", "internal_host")
    _sub(SSH_ALIAS_RE, "ssh <deploy-host>", "ssh_alias")
    return out, actions


def sanitize_bundle_files(bundle_dir: Path) -> list[str]:
    """Apply `sanitize_private_context` to every UTF-8 text file in a bundle."""
    actions: list[str] = []
    for p in sorted(bundle_dir.rglob("*")):
        if not p.is_file() or "__pycache__" in p.parts:
            continue
        try:
            text = p.read_text(encoding="utf-8")
        except (UnicodeDecodeError, OSError):
            continue
        cleaned, acts = sanitize_private_context(text)
        if acts:
            p.write_text(cleaned, encoding="utf-8")
            rel = p.relative_to(bundle_dir).as_posix()
            actions.append(f"{rel}: {','.join(acts)}")
    return actions


# ---------------------------------------------------------------------------
# 3. Ambiguity composite ranking
# ---------------------------------------------------------------------------

STRUCTURE_BONUS_FILES = ("SKILL.md", "README.md")
STRUCTURE_BONUS_DIRS = ("references", "scripts", "examples")


def score_ambiguous_candidate(candidate_dir: Path, target_name: str) -> dict[str, Any]:
    """Composite 0-100 score: doctor 50% + rule density 20% + structure 15% + leak-free 15%."""
    from skills._shared.quality_doctor import diagnose_skill_quality, extract_atomic_rules
    from skills._shared.security_spector import scan_skill_security

    doctor = diagnose_skill_quality(candidate_dir, target_skill_name=target_name)
    security = scan_skill_security(candidate_dir, target_skill_name=target_name)

    skill_md = candidate_dir / "SKILL.md"
    rule_count = 0
    body_chars = 0
    if skill_md.is_file():
        txt = skill_md.read_text(encoding="utf-8", errors="replace")
        rule_count = len(extract_atomic_rules(txt))
        body_chars = len(txt)

    doctor_component = (doctor["score"] / 100.0) * 50.0
    rule_component = min(rule_count / 8.0, 1.0) * 20.0

    struct_points = 0.0
    for f in STRUCTURE_BONUS_FILES:
        if (candidate_dir / f).is_file():
            struct_points += 2.5
    for d in STRUCTURE_BONUS_DIRS:
        if (candidate_dir / d).is_dir() and any((candidate_dir / d).iterdir()):
            struct_points += 3.0
    if body_chars > 1200:
        struct_points += 1.0
    struct_component = min(struct_points / 14.0, 1.0) * 15.0

    p01 = security["counts"].get("P0", 0) + security["counts"].get("P1", 0)
    leak_component = max(0.0, 1.0 - p01 * 0.5 - security["counts"].get("P2", 0) * 0.1) * 15.0

    composite = round(doctor_component + rule_component + struct_component + leak_component, 2)
    return {
        "composite": composite,
        "doctor_score": doctor["score"],
        "security_score": security["score"],
        "security_counts": security["counts"],
        "rule_count": rule_count,
        "body_chars": body_chars,
        "breakdown": {
            "doctor": round(doctor_component, 2),
            "rules": round(rule_component, 2),
            "structure": round(struct_component, 2),
            "leak_free": round(leak_component, 2),
        },
    }


def rank_ambiguous_entry(entry: dict[str, Any]) -> dict[str, Any]:
    """Score every candidate of one ambiguous alignment entry and pick a winner."""
    name_candidates: list[dict[str, Any]] = []
    for idx, cand in enumerate(entry.get("candidates") or []):
        path_str = cand.get("path") or ""
        p = Path(path_str)
        row: dict[str, Any] = {
            "index": idx,
            "path": path_str,
            "root_kind": cand.get("root", "?"),
            "exists": p.exists(),
        }
        if p.exists():
            skill_root = find_skill_root(p)
            if skill_root is not None:
                row["skill_root"] = str(skill_root)
                row.update(score_ambiguous_candidate(skill_root, ""))
            else:
                row["composite"] = 0.0
                row["error"] = "no_skill_content"
        name_candidates.append(row)

    ranked = sorted(name_candidates, key=lambda r: (-r.get("composite", 0.0), r["index"]))
    winner = ranked[0] if ranked and ranked[0].get("composite", 0.0) > 0 else None
    runner_up = ranked[1] if len(ranked) > 1 else None
    margin = round((winner["composite"] - runner_up.get("composite", 0.0)), 2) if winner and runner_up else None
    return {
        "candidates": ranked,
        "winner_index": winner["index"] if winner else None,
        "winner_path": winner.get("skill_root") if winner else None,
        "confidence": "high" if (margin or 0) >= 10 else ("medium" if (margin or 0) >= 4 else "low"),
        "margin": margin,
    }


# ---------------------------------------------------------------------------
# 4. Atomic rule auto-verdict
# ---------------------------------------------------------------------------

def _rule_key_tokens(rule_text: str) -> list[str]:
    """Significant tokens of a rule: quantitative anchors + long CJK/latin fragments."""
    nums = re.findall(r"\d+(?:\.\d+)?(?:%|\s*(?:字符|字节|小时|天|次|条|个|USD|MB|KB))?", rule_text)
    words = [w for w in re.findall(r"[a-zA-Z]{4,}|[一-鿿]{4,}", rule_text)][:4]
    return nums + words


def auto_verdict_rules(rules: list[dict[str, str]], normalized_skill_md: str) -> list[dict[str, str]]:
    """Deterministically classify extracted source rules after normalization.

    - MIGRATED: the rule's key tokens survive verbatim in the normalized text.
    - REWRITTEN: quantitative anchors survive but wording changed (normalization
      rewrite), or the rule text overlaps partially (>=60% key tokens present).
    - UNRESOLVED otherwise (never auto-DROP; human must consciously drop).
    """
    verdicts: list[dict[str, str]] = []
    norm = normalized_skill_md.lower()
    for rule in rules:
        text = rule.get("rule_text", "")
        tokens = _rule_key_tokens(text)
        if text.lower() in norm:
            verdicts.append({**rule, "disposition": "MIGRATED", "reason": "规则原文在精炼稿中完整保留"})
            continue
        if tokens:
            hit = sum(1 for t in tokens if t.lower() in norm)
            ratio = hit / len(tokens)
            if ratio >= 0.6:
                lines = [line.strip() for line in normalized_skill_md.splitlines() if line.strip()]
                best_line = max(
                    lines,
                    key=lambda line: sum(1 for t in tokens if t.lower() in line.lower()),
                    default="",
                )
                verdicts.append(
                    {
                        **rule,
                        "disposition": "REWRITTEN",
                        "reason": f"定量锚点保留 {hit}/{len(tokens)}，表述经规范化改写",
                        "evidence": best_line,
                    }
                )
                continue
        verdicts.append({**rule, "disposition": "UNRESOLVED", "reason": ""})
    return verdicts


# ---------------------------------------------------------------------------
# 5. Routing case generation
# ---------------------------------------------------------------------------

TRIGGER_CLAUSE_RE = re.compile(r"触发词[：:]\s*([^\n。；;]+)")
QUOTED_RE = re.compile(r"[「『\"]([^「」『』\"]{4,40})[」』\"]")


def mine_evals_prompts(source_dir: Path, limit: int = 6) -> list[str]:
    """Mine real user-like prompts from a bundle's evals/evals.json when present."""
    prompts: list[str] = []
    for evals_file in sorted(source_dir.rglob("evals.json")):
        if len(prompts) >= limit:
            break
        try:
            data = json.loads(evals_file.read_text(encoding="utf-8", errors="replace"))
        except (json.JSONDecodeError, OSError):
            continue
        for item in data.get("evals", []) if isinstance(data, dict) else []:
            prompt = str(item.get("prompt") or "").strip()
            if 20 <= len(prompt) <= 600 and prompt not in prompts:
                prompts.append(prompt)
            if len(prompts) >= limit:
                break
    return prompts


ACCOMPLISHMENT_RE = re.compile(r"完成了|提升了|实现了|了\s*\d|%\s*$|^\d|已|我们完成| migrated| achieved", re.I)
SCENARIO_HEADING_RE = re.compile(r"^#{1,4}\s*(?:使用场景|适用场景|应用场景|典型场景|Use Cases?|When to Use|Scenarios?)\s*$", re.I | re.M)


def _is_quality_trigger(p: str) -> bool:
    """Reject accomplishment fragments / numbers-only noise; keep scenario noun phrases."""
    if not (4 <= len(p) <= 42):
        return False
    if ACCOMPLISHMENT_RE.search(p):
        return False
    if re.fullmatch(r"[\d\s%.,x-]+", p):
        return False
    # must contain at least one CJK char or one latin word of >=4 chars
    if not (re.search(r"[一-鿿]", p) or re.search(r"[a-zA-Z]{4,}", p)):
        return False
    if re.match(r"^(?:t|s|ll|re|ve|d|m)\s", p, re.I):
        return False
    if re.search(r"create a .*skill|suggested skills?$", p, re.I):
        return False
    generic_en = {"component", "components", "workflow", "workflows", "process", "processes", "system", "systems", "approach", "method", "methods", "guide", "guidelines"}
    if p.lower().strip() in generic_en:
        return False
    return True


def extract_trigger_phrases(frontmatter: dict[str, Any], body: str) -> list[str]:
    """Harvest scenario-shaped trigger phrases from descriptions, quotes, and use-case sections."""
    phrases: list[str] = []

    def _add(p: str) -> None:
        p = p.strip().strip("。，,、;；:： ")
        if _is_quality_trigger(p) and p not in phrases:
            phrases.append(p)

    desc_raw = frontmatter.get("description")
    desc = " ".join(str(x) for x in desc_raw) if isinstance(desc_raw, list) else str(desc_raw or "")
    for m in TRIGGER_CLAUSE_RE.finditer(desc + "\n" + body[:1500]):
        for piece in re.split(r"[,，、;；]|\s{2,}| or | and ", m.group(1)):
            _add(piece)
    # use-case / scenario section bullets are the highest-quality source
    hm = SCENARIO_HEADING_RE.search(body)
    if hm:
        tail = body[hm.end(): hm.end() + 1200]
        for line in tail.splitlines():
            ls = line.strip()
            if ls.startswith("#"):
                break
            bm = re.match(r"^[-*+]\s+(.+)$", ls)
            if bm:
                frag = re.split(r"[。；;—–(（]", bm.group(1))[0]
                _add(frag)
    for text in (desc, body[:1200]):
        for m in QUOTED_RE.finditer(text):
            _add(m.group(1))
    for key in ("triggers", "business_scenarios"):
        for val in frontmatter.get(key) or [] if isinstance(frontmatter.get(key), list) else []:
            _add(str(val))
    return phrases[:12]


def synthesize_positive_queries(skill_name: str, frontmatter: dict[str, Any], body: str, source_dir: Path | None = None) -> list[str]:
    """Build >=3 positive routing queries: mined evals first, then templated triggers."""
    queries: list[str] = []

    def _add(q: str) -> None:
        q = q.strip()
        if 12 <= len(q) <= 400 and q not in queries:
            queries.append(q)

    if source_dir is not None:
        for p in mine_evals_prompts(source_dir):
            _add(p)

    phrases = extract_trigger_phrases(frontmatter, body)
    zh_templates = ("帮我处理一下{p}", "我们需要做{p}，怎么入手", "{p} 这件事帮我看看", "最近要做{p}，给个方案")
    en_templates = ("help me with {p}", "I need to work on {p}", "how should I approach {p}")
    zh_q: list[str] = []
    en_q: list[str] = []
    for ph in phrases:
        if re.search(r"[一-鿿]", ph):
            for tp in zh_templates:
                zh_q.append(tp.format(p=ph))
        elif re.search(r"[a-zA-Z]{4,}", ph):
            for tp in en_templates:
                en_q.append(tp.format(p=ph))
    # interleave for diversity, prefer the language that dominates the skill text
    cjk_ratio = len(re.findall(r"[一-鿿]", body[:2000])) / max(len(body[:2000]), 1)
    primary, secondary = (zh_q, en_q) if cjk_ratio > 0.08 else (en_q, zh_q)
    for pair in zip(primary, secondary):
        _add(pair[0])
        _add(pair[1])
    for q in primary + secondary:
        _add(q)

    humanized = skill_name.replace("-", " ")
    if len(queries) < 3:
        _add(f"帮我看看 {humanized} 相关的工作怎么处理")
    if len(queries) < 3:
        desc_raw = frontmatter.get("description")
        desc = " ".join(str(x) for x in desc_raw) if isinstance(desc_raw, list) else str(desc_raw or "")
        first = re.split(r"[。.\n]", desc)[0].strip()
        if first:
            _add(first[:120])
    return queries[:6]


def synthesize_hard_negatives(
    twin_names: list[str],
    bench_cases: list[dict[str, Any]],
    twin_trigger_fallback: dict[str, list[str]],
) -> list[dict[str, str]]:
    """Borrow real positive bench queries of nearest twins as hard negatives."""
    negatives: list[dict[str, str]] = []
    used: set[str] = set()
    for twin in twin_names:
        for case in bench_cases:
            if case.get("expected") == twin and case["query"] not in used:
                negatives.append({"query": case["query"], "avoid_skill": twin})
                used.add(case["query"])
                break
        if len(negatives) >= 2:
            break
    for twin in twin_names:
        if len(negatives) >= 2:
            break
        for ph in twin_trigger_fallback.get(twin, [])[:2]:
            q = f"帮我处理一下{ph}"
            if q not in used:
                negatives.append({"query": q, "avoid_skill": twin})
                used.add(q)
                break
    return negatives[:3]


# ---------------------------------------------------------------------------
# 6. Bundle file collection for intake
# ---------------------------------------------------------------------------

INTAKE_SKIP_DIRS = {".git", "__pycache__", "node_modules", ".skill-meta-cache"}
INTAKE_SKIP_NAMES = {".DS_Store", "writeback-receipt.json"}
INTAKE_MAX_FILES = 32
INTAKE_MAX_FILE_BYTES = 300_000
INTAKE_PRIORITY = ("SKILL.md", "README.md")


def collect_intake_files(source_root: Path) -> dict[str, bytes]:
    """Collect UTF-8 bundle files relative to the resolved skill root.

    Priority ordering keeps SKILL.md/README first, then scripts/references/examples;
    non-UTF-8 binaries and evals artifacts are skipped (they never ship to Sanbao).
    """
    files: dict[str, bytes] = {}

    def _sort_key(p: Path) -> tuple[int, str]:
        rel = p.relative_to(source_root).as_posix()
        if rel in INTAKE_PRIORITY:
            return (0, rel)
        head = rel.split("/", 1)[0]
        rank = {"scripts": 1, "references": 2, "examples": 3, "assets": 4}.get(head, 5)
        return (rank, rel)

    candidates = [p for p in source_root.rglob("*") if p.is_file()]
    for p in sorted(candidates, key=_sort_key):
        if len(files) >= INTAKE_MAX_FILES:
            break
        rel_parts = p.relative_to(source_root).parts
        if any(part in INTAKE_SKIP_DIRS or part.startswith(".") and part != ".skill-meta" for part in rel_parts):
            continue
        if p.name in INTAKE_SKIP_NAMES:
            continue
        if p.stat().st_size > INTAKE_MAX_FILE_BYTES:
            continue
        try:
            content = p.read_bytes()
            content.decode("utf-8")
        except (UnicodeDecodeError, OSError):
            continue
        rel = p.relative_to(source_root).as_posix()
        files[rel] = content
    return files


def load_frontmatter_from_text(text: str) -> dict[str, Any]:
    if not text.startswith("---"):
        return {}
    end = text.find("\n---", 3)
    if end == -1:
        return {}
    try:
        data = yaml.safe_load(text[3:end])
        return data if isinstance(data, dict) else {}
    except yaml.YAMLError:
        return {}
