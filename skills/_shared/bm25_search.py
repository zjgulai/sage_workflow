"""Shared BM25 + CJK 2/3-gram + Negative-Boundary Lexical Scorer.

Single source of truth for skill query ranking across:
- `scripts/route_bench.py` (offline routing benchmark & CI gate)
- `SkillIndexService` (`/api/skills?search=...` & Cmd+K GlobalSearch)
- `/api/market` (`GET /api/market/skills` & `/api/market/v1/skills.json`)
- `/api/chat/route-intent` (natural-language intent to skill/workflow routing)
"""

from __future__ import annotations

import json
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


class ExpertRoutingContext:
    """Expert/scenario scope index used for optional Expert-Scoped BM25 reranking.

    The context is metadata-only. It never removes generic lexical candidates by
    itself; `LexicalScorer.rank(..., expert_id=...)` applies it as a bounded
    reranking prior over the highest-recall lexical window.
    """

    DIRECT_BONUS = 12.0
    SUBSCENARIO_BONUS = 6.0
    SCENARIO_BONUS = 3.0
    RERANK_WINDOW = 10
    MIN_LEXICAL_RATIO = 0.8
    EXPLICIT_NAME_BONUS = 8.0

    def __init__(self, taxonomy: dict[str, Any]):
        self.skill_experts: dict[str, set[str]] = defaultdict(set)
        self.skill_scenarios: dict[str, str] = {}
        self.skill_subscenarios: dict[str, str] = {}
        self.expert_skills: dict[str, set[str]] = defaultdict(set)
        self.expert_scenarios: dict[str, set[str]] = defaultdict(set)
        self.expert_subscenarios: dict[str, set[str]] = defaultdict(set)
        self.scenario_experts: dict[str, set[str]] = defaultdict(set)
        self.subscenario_experts: dict[str, set[str]] = defaultdict(set)

        for row in taxonomy.get("lute_skills", []) or []:
            name = str(row.get("name") or "")
            if not name:
                continue
            scenario = str(row.get("scenario") or "")
            sub = str(row.get("sub") or "")
            experts = {str(e).upper() for e in (row.get("experts") or []) if e}
            if scenario:
                self.skill_scenarios[name] = scenario
            if sub:
                self.skill_subscenarios[name] = sub
            self.skill_experts[name].update(experts)
            for expert in experts:
                self.expert_skills[expert].add(name)
                if scenario:
                    self.expert_scenarios[expert].add(scenario)
                    self.scenario_experts[scenario].add(expert)
                if sub:
                    self.expert_subscenarios[expert].add(sub)
                    self.subscenario_experts[sub].add(expert)

        for _sanbao_name, row in (taxonomy.get("sanbao_assignments") or {}).items():
            scenario = str(row.get("scenario") or "")
            sub = str(row.get("sub") or "")
            for expert in {str(e).upper() for e in (row.get("roles") or []) if e}:
                if scenario:
                    self.expert_scenarios[expert].add(scenario)
                    self.scenario_experts[scenario].add(expert)
                if sub:
                    self.expert_subscenarios[expert].add(sub)
                    self.subscenario_experts[sub].add(expert)

    @classmethod
    def from_file(cls, path: Path) -> "ExpertRoutingContext":
        return cls(json.loads(path.read_text(encoding="utf-8")))

    def prior(self, skill_name: str, expert_id: str | None) -> float:
        if not expert_id:
            return 0.0
        expert = expert_id.upper()
        if expert in self.skill_experts.get(skill_name, set()):
            return self.DIRECT_BONUS
        sub = self.skill_subscenarios.get(skill_name)
        if sub and sub in self.expert_subscenarios.get(expert, set()):
            return self.SUBSCENARIO_BONUS
        scenario = self.skill_scenarios.get(skill_name)
        if scenario and scenario in self.expert_scenarios.get(expert, set()):
            return self.SCENARIO_BONUS
        return 0.0

    def in_expert_scope(self, skill_name: str, expert_id: str | None) -> bool:
        """Return whether a skill is visible in an expert-scoped retrieval context.

        Direct ownership, subscenario scope, and scenario scope are visible.
        Completely unscoped generic methods remain visible to every expert.
        """
        if not expert_id:
            return True
        expert = expert_id.upper()
        if expert in self.skill_experts.get(skill_name, set()):
            return True
        sub = self.skill_subscenarios.get(skill_name)
        scenario = self.skill_scenarios.get(skill_name)
        if sub and sub in self.expert_subscenarios.get(expert, set()):
            return True
        if scenario and scenario in self.expert_scenarios.get(expert, set()):
            return True
        return not self.skill_experts.get(skill_name) and not sub and not scenario

    def context_for_skill(self, skill_name: str) -> tuple[str | None, str]:
        """Return the deterministic benchmark routing context for a skill.

        Direct ownership wins. Generic methods without direct owners inherit the
        first deterministic expert in their subscenario, then scenario. This
        measures routing inside the correct business context; it does not claim
        that the expert-selection problem is already solved.
        """
        direct = sorted(self.skill_experts.get(skill_name, set()))
        if direct:
            return direct[0], "direct"
        sub = self.skill_subscenarios.get(skill_name)
        if sub:
            inherited = sorted(self.subscenario_experts.get(sub, set()))
            if inherited:
                return inherited[0], "subscenario_inherited"
        scenario = self.skill_scenarios.get(skill_name)
        if scenario:
            inherited = sorted(self.scenario_experts.get(scenario, set()))
            if inherited:
                return inherited[0], "scenario_inherited"
        return None, "none"


class LexicalScorer:
    """IDF-weighted BM25 scorer where boundary sentences repel instead of attracting."""

    def __init__(
        self,
        catalog: dict[str, dict[str, Any]],
        expert_context: ExpertRoutingContext | None = None,
    ):
        self.catalog = catalog
        self.expert_context = expert_context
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

    def rank(
        self,
        query: str,
        top_k: int = 10,
        expert_id: str | None = None,
        expert_mode: str = "prior",
    ) -> list[tuple[str, float]]:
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
        context = self.expert_context
        if expert_id and context and expert_mode == "filter":
            scores = {
                name: score
                for name, score in scores.items()
                if context.in_expert_scope(name, expert_id)
            }
        ranked = sorted(scores.items(), key=lambda kv: (-kv[1], kv[0]))
        if not expert_id or not context or not ranked:
            return ranked[:top_k]

        window_size = min(len(ranked), max(top_k, context.RERANK_WINDOW))
        window = ranked[:window_size]
        rest = ranked[window_size:]
        top_name, top_score = window[0]
        top_adjusted_ceiling = top_score + context.prior(top_name, expert_id)
        lexical_floor = top_score * context.MIN_LEXICAL_RATIO
        normalized_query = re.sub(r"[^a-z0-9]+", " ", query.lower()).strip()

        adjusted: list[tuple[str, float]] = []
        for name, score in window:
            adjusted_score = score + context.prior(name, expert_id)
            explicit_name = re.sub(r"[^a-z0-9]+", " ", name.lower()).strip()
            if len(explicit_name) >= 5 and explicit_name in normalized_query:
                adjusted_score += context.EXPLICIT_NAME_BONUS
            if score < lexical_floor:
                adjusted_score = min(adjusted_score, top_adjusted_ceiling - 0.001)
            adjusted.append((name, adjusted_score))
        adjusted.sort(key=lambda kv: (-kv[1], kv[0]))
        return (adjusted + rest)[:top_k]
