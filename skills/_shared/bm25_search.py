"""Shared BM25 + CJK 2/3-gram + Negative-Boundary Lexical Scorer.

Single source of truth for skill query ranking across:
- `scripts/route_bench.py` (offline routing benchmark & CI gate)
- `SkillIndexService` (`/api/skills?search=...` & Cmd+K GlobalSearch)
- `/api/market` (`GET /api/market/skills` & `/api/market/v1/skills.json`)
- `/api/chat/route-intent` (natural-language intent to skill/workflow routing)
"""

from __future__ import annotations

import math
import re
from collections import defaultdict
from pathlib import Path
from typing import Any

import yaml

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
REPULSIVE_MARKERS = ("不适用", "Do not use", "Do NOT use", "do not use", "边界", "→")
NEG_PENALTY = 0.9
SKIP_DIRS = {"_shared"}

_WORD_RE = re.compile(r"[a-zA-Z][a-zA-Z0-9_-]*|[0-9]+")
_CJK_RE = re.compile(r"[一-鿿]")


def parse_frontmatter(skill_md: Path) -> dict[str, Any]:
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


def load_catalog(skills_dir: Path) -> dict[str, dict[str, Any]]:
    catalog: dict[str, dict[str, Any]] = {}
    if not skills_dir.is_dir():
        return catalog
    for d in sorted(skills_dir.iterdir()):
        if not d.is_dir() or d.name in SKIP_DIRS or d.name.startswith("."):
            continue
        md = d / "SKILL.md"
        fm = parse_frontmatter(md)
        if not fm:
            continue
        name = str(fm.get("name") or d.name)
        catalog[name] = {k: fm.get(k) for k in ROUTING_FIELDS if fm.get(k)}
    return catalog


def _flatten(value: Any) -> list[str]:
    if value is None:
        return []
    if isinstance(value, str):
        return [value]
    if isinstance(value, list):
        out: list[str] = []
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
    """Tokenize latin words + CJK 2/3-grams.

    Hyphenated/underscored latin tokens emit BOTH the full form and their split
    parts so that kebab-case skill names (`battlecard-library`) also match the
    natural-language pieces (`battlecard`, `library`) appearing in user queries.
    """
    tokens: list[str] = []
    for m in _WORD_RE.finditer(text.lower()):
        tok = m.group(0)
        tokens.append(tok)
        if len(tok) > 4 and ("-" in tok or "_" in tok):
            for part in re.split(r"[-_]+", tok):
                if len(part) >= 3 and not part.isdigit():
                    tokens.append(part)
    cjk = "".join(_CJK_RE.findall(text))
    for i in range(len(cjk) - 1):
        tokens.append(cjk[i : i + 2])
    for i in range(len(cjk) - 2):
        tokens.append(cjk[i : i + 3])
    return tokens


def _split_repel_sentences(text: str) -> tuple[str, str]:
    attract_parts: list[str] = []
    repel_parts: list[str] = []
    for sent in re.split(r"(?<=[。；;\n])|\n", text):
        if any(m in sent for m in REPULSIVE_MARKERS):
            repel_parts.append(sent)
        else:
            attract_parts.append(sent)
    return "".join(attract_parts), "".join(repel_parts)


class LexicalScorer:
    """IDF-weighted BM25 scorer where boundary sentences repel instead of attracting."""

    def __init__(self, catalog: dict[str, dict[str, Any]]):
        self.catalog = catalog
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
            for tok in list(neg_w):
                if tok in term_w:
                    del neg_w[tok]
            self.skill_terms[name] = dict(term_w)
            self.neg_terms[name] = dict(neg_w)
            self.doc_len[name] = max(length, 1.0)
            for tok in term_w:
                df[tok] += 1
        n = max(len(catalog), 1)
        self.idf = {t: math.log(1 + (n - d + 0.5) / (d + 0.5)) for t, d in df.items()}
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
