#!/usr/bin/env python3
"""Routing bench: measure whether skill descriptions route queries to the right skill.

Two tiers (ADR-0003 M3-L1):
  lexical  — deterministic offline scorer over frontmatter routing fields. CI-safe.
  llm      — optional LLM judge picking from the name+description catalog.
             Requires OPENAI_API_KEY (+ optional OPENAI_BASE_URL / OPENAI_MODEL).

Usage:
  python3 scripts/route_bench.py --tier lexical
  python3 scripts/route_bench.py --tier llm --limit 50
  python3 scripts/route_bench.py --tier both --out eval/runs/manual.json
  python3 scripts/route_bench.py --tier lexical --diff        # vs latest run
  python3 scripts/route_bench.py --tier lexical --gate        # exit 1 on regression
"""

from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys
import time
import urllib.request
from collections import defaultdict
from datetime import datetime, timezone
from pathlib import Path

import yaml

REPO = Path(__file__).resolve().parent.parent
SKILLS_DIR = REPO / "skills"
BENCH_PATH = REPO / "eval" / "routing-bench.json"
RUNS_DIR = REPO / "eval" / "runs"

ROUTING_FIELDS = [
    "name",
    "description",
    "ecommerce_domain",
    "business_scenarios",
    "triggers",
    "when_not_to_use",
    "title",
]
FIELD_WEIGHTS = {
    "name": 3.0,
    "description": 2.0,
    "ecommerce_domain": 1.5,
    "business_scenarios": 1.5,
    "triggers": 1.0,
    "title": 1.0,
}
NEG_FIELD_WEIGHTS = {
    "when_not_to_use": 1.0,
}
# Sentences carrying these markers are boundary/repel text: they must NOT
# attract queries. They feed the negative term set instead.
REPULSIVE_MARKERS = ("不适用", "Do not use", "Do NOT use", "do not use", "边界", "→")
NEG_PENALTY = 0.9
# Directories under skills/ that are not skills.
SKIP_DIRS = {"_shared"}

_WORD_RE = re.compile(r"[a-zA-Z][a-zA-Z0-9_-]*|[0-9]+")
_CJK_RE = re.compile(r"[一-鿿]")


def parse_frontmatter(skill_md: Path) -> dict:
    try:
        text = skill_md.read_text(encoding="utf-8", errors="replace")
    except OSError:
        return {}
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


def load_catalog() -> dict[str, dict]:
    """name -> {fields..., doc_text}"""
    catalog = {}
    for d in sorted(SKILLS_DIR.iterdir()):
        if not d.is_dir() or d.name in SKIP_DIRS or d.name.startswith("."):
            continue
        fm = parse_frontmatter(d / "SKILL.md")
        if not fm:
            continue
        name = str(fm.get("name") or d.name)
        catalog[name] = {k: fm.get(k) for k in ROUTING_FIELDS if fm.get(k)}
    return catalog


def _flatten(value) -> list[str]:
    if value is None:
        return []
    if isinstance(value, str):
        return [value]
    if isinstance(value, list):
        out = []
        for v in value:
            out.extend(_flatten(v))
        return out
    if isinstance(value, dict):
        out = []
        for v in value.values():
            out.extend(_flatten(v))
        return out
    return [str(value)]


def tokenize(text: str) -> list[str]:
    """Latin/number tokens + CJK char bigrams/trigrams."""
    tokens: list[str] = []
    for m in _WORD_RE.finditer(text.lower()):
        tokens.append(m.group(0))
    cjk = "".join(_CJK_RE.findall(text))
    for i in range(len(cjk) - 1):
        tokens.append(cjk[i : i + 2])
    for i in range(len(cjk) - 2):
        tokens.append(cjk[i : i + 3])
    return tokens


def _split_repel_sentences(text: str) -> tuple[str, str]:
    """Split text into (attract, repel) by sentence-level boundary markers."""
    attract_parts, repel_parts = [], []
    for sent in re.split(r"(?<=[。；;\n])|\n", text):
        if any(m in sent for m in REPULSIVE_MARKERS):
            repel_parts.append(sent)
        else:
            attract_parts.append(sent)
    return "".join(attract_parts), "".join(repel_parts)


class LexicalScorer:
    """IDF-weighted token overlap; boundary text repels instead of attracting."""

    def __init__(self, catalog: dict[str, dict]):
        self.catalog = catalog
        # Per-skill: weighted term counts, doc length, negative (repel) terms
        self.skill_terms: dict[str, dict[str, float]] = {}
        self.neg_terms: dict[str, dict[str, float]] = {}
        self.doc_len: dict[str, float] = {}
        df: dict[str, int] = defaultdict(int)
        for name, fields in catalog.items():
            term_w: dict[str, float] = defaultdict(float)
            neg_w: dict[str, float] = defaultdict(float)
            length = 0.0
            for field, weight in FIELD_WEIGHTS.items():
                for chunk in _flatten(fields.get(field)):
                    attract, repel = _split_repel_sentences(str(chunk))
                    for tok in tokenize(attract):
                        term_w[tok] += weight
                        length += weight
                    for tok in tokenize(repel):
                        neg_w[tok] += weight
            for field, weight in NEG_FIELD_WEIGHTS.items():
                for chunk in _flatten(fields.get(field)):
                    for tok in tokenize(str(chunk)):
                        neg_w[tok] += weight
            # Attract precedence: a token the skill legitimately claims in its
            # attract fields must not also repel it (e.g. "listing" inside a
            # "不适用：…listing…" sentence).
            for tok in list(neg_w):
                if tok in term_w:
                    del neg_w[tok]
            self.skill_terms[name] = dict(term_w)
            self.neg_terms[name] = dict(neg_w)
            self.doc_len[name] = max(length, 1.0)
            for tok in term_w:
                df[tok] += 1
        n = max(len(catalog), 1)
        self.idf = {t: __import__("math").log(1 + (n - d + 0.5) / (d + 0.5)) for t, d in df.items()}
        self.avgdl = sum(self.doc_len.values()) / n

    def _bm25_partial(self, q_terms: list[str], term_w: dict[str, float], dl: float) -> float:
        k1, b = 1.5, 0.75
        denom = k1 * (1 - b + b * dl / self.avgdl)
        s = 0.0
        for qt in set(q_terms):
            tf = term_w.get(qt, 0.0)
            if tf <= 0:
                continue
            s += self.idf.get(qt, 0.0) * (tf * (k1 + 1)) / (tf + denom)
        return s

    def rank(self, query: str, top_k: int = 10) -> list[tuple[str, float]]:
        q_terms = tokenize(query)
        if not q_terms:
            return []
        scores: dict[str, float] = {}
        for name, term_w in self.skill_terms.items():
            pos = self._bm25_partial(q_terms, term_w, self.doc_len[name])
            neg = self._bm25_partial(q_terms, self.neg_terms.get(name, {}), self.doc_len[name])
            s = pos - NEG_PENALTY * neg
            if s > 0:
                scores[name] = s
        ranked = sorted(scores.items(), key=lambda kv: (-kv[1], kv[0]))
        return ranked[:top_k]


def load_bench() -> dict:
    data = json.loads(BENCH_PATH.read_text(encoding="utf-8"))
    return data


def bench_cases(bench: dict, only_skills: set[str] | None = None) -> list[dict]:
    cases = []
    for c in bench.get("cases", []):
        if only_skills and c["expected"] not in only_skills:
            continue
        cases.append(c)
    return cases


def changed_skills() -> set[str]:
    """Skill names whose SKILL.md changed vs HEAD (working tree + staged)."""
    out = subprocess.run(
        ["git", "status", "--porcelain", "skills/"],
        cwd=REPO,
        capture_output=True,
        text=True,
    ).stdout
    names = set()
    for line in out.splitlines():
        path = line[3:].strip().strip('"')
        parts = Path(path).parts
        if len(parts) >= 3 and parts[0] == "skills" and parts[2] == "SKILL.md":
            names.add(parts[1])
    # Map dir name -> frontmatter name if different
    catalog = load_catalog()
    by_dir = {}
    for name, fields in catalog.items():
        # find dir for this skill name
        for d in SKILLS_DIR.iterdir():
            if d.is_dir() and (d / "SKILL.md").exists():
                fm = parse_frontmatter(d / "SKILL.md")
                if str(fm.get("name") or d.name) == name:
                    by_dir[d.name] = name
    return {by_dir.get(n, n) for n in names}


def run_lexical(cases: list[dict], catalog: dict) -> dict:
    scorer = LexicalScorer(catalog)
    results = []
    hits1 = hits3 = hits5 = 0
    mrr = 0.0
    avoid_violations = 0
    for c in cases:
        ranked = scorer.rank(c["query"], top_k=10)
        names = [n for n, _ in ranked]
        expected = c["expected"]
        rank = names.index(expected) + 1 if expected in names else None
        hit1 = rank == 1
        hit3 = rank is not None and rank <= 3
        hit5 = rank is not None and rank <= 5
        hits1 += hit1
        hits3 += hit3
        hits5 += hit5
        mrr += 1.0 / rank if rank else 0.0
        avoid = c.get("avoid")
        avoid_hit = avoid in names[:3] if avoid else False
        avoid_violations += bool(avoid_hit)
        results.append(
            {
                "query": c["query"],
                "expected": expected,
                "avoid": avoid,
                "rank": rank,
                "top3": names[:3],
                "scores_top1": ranked[0] if ranked else None,
                "hit1": hit1,
                "avoid_leak": bool(avoid_hit),
            }
        )
    n = max(len(cases), 1)
    return {
        "tier": "lexical",
        "n_cases": len(cases),
        "hit@1": round(hits1 / n, 4),
        "hit@3": round(hits3 / n, 4),
        "hit@5": round(hits5 / n, 4),
        "mrr": round(mrr / n, 4),
        "avoid_leak_rate": round(avoid_violations / n, 4),
        "cases": results,
    }


def run_llm(cases: list[dict], catalog: dict, limit: int | None = None, batch: int = 15) -> dict:
    api_key = os.environ.get("OPENAI_API_KEY", "")
    if not api_key:
        return {"tier": "llm", "skipped": "OPENAI_API_KEY not set"}
    base_url = os.environ.get("OPENAI_BASE_URL", "https://api.openai.com/v1").rstrip("/")
    model = os.environ.get("OPENAI_MODEL", "gpt-4o-mini")

    catalog_lines = []
    for name, fields in catalog.items():
        desc = " ".join(_flatten(fields.get("description")))[:160]
        catalog_lines.append(f"- {name}: {desc}")
    catalog_text = "\n".join(sorted(catalog_lines))

    subset = cases[:limit] if limit else cases
    results = []
    hits1 = 0
    for i in range(0, len(subset), batch):
        chunk = subset[i : i + batch]
        queries = "\n".join(f'{j+1}. {c["query"]}' for j, c in enumerate(chunk))
        prompt = (
            "你是技能路由器。从下列技能目录为每个用户查询选出最匹配的 skill 名（只输出 skill 名，不要解释）。\n\n"
            f"技能目录：\n{catalog_text}\n\n用户查询：\n{queries}\n\n"
            f"输出 JSON 数组，长度 {len(chunk)}，元素为 skill 名，按查询顺序。"
        )
        try:
            req = urllib.request.Request(
                f"{base_url}/chat/completions",
                data=json.dumps(
                    {
                        "model": model,
                        "messages": [{"role": "user", "content": prompt}],
                        "temperature": 0,
                        "response_format": {"type": "json_object"},
                    }
                ).encode(),
                headers={
                    "Content-Type": "application/json",
                    "Authorization": f"Bearer {api_key}",
                },
            )
            with urllib.request.urlopen(req, timeout=120) as resp:
                body = json.loads(resp.read())
            content = body["choices"][0]["message"]["content"]
            parsed = json.loads(content)
            picks = parsed if isinstance(parsed, list) else parsed.get("skills") or parsed.get("routes") or []
        except Exception as e:  # noqa: BLE001
            for c in chunk:
                results.append({"query": c["query"], "expected": c["expected"], "picked": None, "error": str(e)[:120]})
            continue
        for j, c in enumerate(chunk):
            picked = picks[j] if j < len(picks) else None
            hit = picked == c["expected"]
            hits1 += hit
            results.append(
                {"query": c["query"], "expected": c["expected"], "picked": picked, "hit1": hit}
            )
        time.sleep(0.3)
    n = max(len(results), 1)
    return {
        "tier": "llm",
        "model": model,
        "n_cases": len(results),
        "hit@1": round(hits1 / n, 4),
        "cases": results,
    }


def diff_runs(prev: dict, cur: dict) -> dict:
    """Compare per-case hit1 between two run dicts (lexical tier)."""
    prev_map = {c["query"]: c.get("hit1") for c in prev.get("cases", [])}
    fixed, regressed, still_miss = [], [], []
    for c in cur.get("cases", []):
        q = c["query"]
        was = prev_map.get(q)
        now = c.get("hit1")
        if was is None:
            continue
        if was and not now:
            regressed.append({"query": q, "expected": c["expected"]})
        elif not was and now:
            fixed.append({"query": q, "expected": c["expected"]})
        elif not now:
            still_miss.append({"query": q, "expected": c["expected"]})
    return {"fixed": fixed, "regressed": regressed, "still_missing": still_miss}


def latest_run_path(tier: str) -> Path | None:
    runs = sorted(RUNS_DIR.glob("*.json"), key=lambda p: p.stat().st_mtime, reverse=True)
    for p in runs:
        try:
            d = json.loads(p.read_text())
        except Exception:
            continue
        # run files nest tier results: {"lexical": {...}, "llm": {...}}
        if isinstance(d.get(tier), dict) and d[tier].get("n_cases"):
            return p
    return None


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--tier", choices=["lexical", "llm", "both"], default="lexical")
    ap.add_argument("--limit", type=int, default=None, help="limit cases (llm tier smoke test)")
    ap.add_argument("--changed", action="store_true", help="only cases for skills changed in working tree")
    ap.add_argument("--out", default=None, help="output path (default eval/runs/<ts>-<tier>.json)")
    ap.add_argument("--diff", action="store_true", help="diff vs latest same-tier run")
    ap.add_argument("--gate", action="store_true", help="exit 1 if any REGRESS vs latest run")
    ap.add_argument("--threshold", type=float, default=None, help="gate: min hit@1 (default: baseline hit@1)")
    args = ap.parse_args()

    if not BENCH_PATH.exists():
        print(f"bench file missing: {BENCH_PATH} — run scripts/build_routing_bench.py first", file=sys.stderr)
        return 2
    bench = load_bench()
    catalog = load_catalog()
    only = changed_skills() if args.changed else None
    cases = bench_cases(bench, only)
    if not cases:
        print("no cases matched", file=sys.stderr)
        return 2

    run = {"ts": datetime.now(timezone.utc).isoformat(timespec="seconds"), "skills_in_catalog": len(catalog)}
    if args.tier in ("lexical", "both"):
        run["lexical"] = run_lexical(cases, catalog)
    if args.tier in ("llm", "both"):
        run["llm"] = run_llm(cases, catalog, limit=args.limit)

    if args.diff or args.gate:
        prev_path = latest_run_path("lexical")
        if prev_path and prev_path.name != (args.out or ""):
            prev = json.loads(prev_path.read_text())
            prev_lex = prev.get("lexical", prev)
            cur_lex = run.get("lexical", run)
            run["diff_vs"] = str(prev_path.relative_to(REPO))
            run["diff"] = diff_runs(prev_lex, cur_lex)
            n_reg = len(run["diff"]["regressed"])
            n_fix = len(run["diff"]["fixed"])
            print(f"diff vs {prev_path.name}: FIXED={n_fix} REGRESS={n_reg} still_missing={len(run['diff']['still_missing'])}")
            for r in run["diff"]["regressed"][:10]:
                print(f"  REGRESS {r['expected']}: {r['query'][:60]}")
            if args.gate:
                thr = args.threshold
                if thr is None:
                    thr = prev_lex.get("hit@1", 0.0)
                cur_h1 = cur_lex.get("hit@1", 0.0)
                if cur_h1 < thr or n_reg > 0:
                    print(f"GATE FAIL: hit@1 {cur_h1} < {thr} or {n_reg} regressions", file=sys.stderr)
                    _write_run(run, args.out)
                    return 1
                print(f"GATE PASS: hit@1 {cur_h1} >= {thr}, 0 regressions")

    _write_run(run, args.out)
    lex = run.get("lexical", {})
    if lex:
        print(
            f"lexical: n={lex['n_cases']} hit@1={lex['hit@1']:.1%} hit@3={lex['hit@3']:.1%} "
            f"hit@5={lex['hit@5']:.1%} mrr={lex['mrr']:.3f} avoid_leak={lex['avoid_leak_rate']:.1%}"
        )
    llm = run.get("llm", {})
    if llm and not llm.get("skipped"):
        print(f"llm({llm.get('model')}): n={llm['n_cases']} hit@1={llm['hit@1']:.1%}")
    elif llm.get("skipped"):
        print(f"llm: skipped ({llm['skipped']})")
    return 0


def _write_run(run: dict, out: str | None) -> None:
    RUNS_DIR.mkdir(parents=True, exist_ok=True)
    if out:
        path = Path(out)
        if not path.is_absolute():
            path = REPO / path
    else:
        tiers = "-".join(t for t in ("lexical", "llm") if t in run or (t == "llm" and "llm" in run))
        ts = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
        path = RUNS_DIR / f"{ts}-{tiers or 'run'}.json"
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(run, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"run written: {path.relative_to(REPO) if path.is_relative_to(REPO) else path}")


if __name__ == "__main__":
    sys.exit(main())
