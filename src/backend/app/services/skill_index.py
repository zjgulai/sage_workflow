from __future__ import annotations

import csv
import sys
from functools import cached_property

import yaml

from app.core.config import Settings
from app.schemas.models import (
    ComplexityStat,
    DomainInfo,
    DomainSkill,
    DomainStat,
    HomeStats,
    SkillSummary,
)


DOMAIN_COLORS = {
    "跨境电商": "#059669",
    "知识工程": "#1E40AF",
    "Skill管理": "#7C3AED",
    "开发工具": "#64748B",
    "文档处理": "#D97706",
    "数据分析": "#0891B2",
    "数据洞察": "#B68A35",
}

ORCHESTRATOR_TYPES = {"Orchestrator"}


def _split_list(value: str) -> list[str]:
    if not value:
        return []
    normalized = value.replace("；", ";").replace("|", ";")
    return [item.strip() for item in normalized.split(";") if item.strip()]


class SkillIndexService:
    def __init__(self, settings: Settings) -> None:
        self._settings = settings

    # ── Raw data loading ──────────────────────────────────────────────────

    @cached_property
    def skills(self) -> list[SkillSummary]:
        if not self._settings.skills_structure_path.exists():
            raise FileNotFoundError(
                f"Missing skills structure CSV: {self._settings.skills_structure_path}"
            )

        with self._settings.skills_structure_path.open(
            newline="", encoding="utf-8"
        ) as csv_file:
            reader = csv.DictReader(csv_file)
            return [
                self._row_to_skill(row)
                for row in reader
                if row.get("name", "").strip()
            ]

    @cached_property
    def _master_index(self) -> dict:
        if not self._settings.master_index_path.exists():
            return {}
        with self._settings.master_index_path.open(encoding="utf-8") as f:
            return yaml.safe_load(f) or {}

    # ── Skill lookup ──────────────────────────────────────────────────────

    def list_skills(
        self,
        search: str | None = None,
        domain: str | None = None,
        tech_type: str | None = None,
        complexity: str | None = None,
        page: int = 1,
        page_size: int = 100,  # default: return all 81 skills
        sort: str = "name",
        order: str = "asc",
        expert_id: str | None = None,
    ) -> list[SkillSummary]:
        skills = self._filtered_skills(
            search=search,
            domain=domain,
            tech_type=tech_type,
            complexity=complexity,
            sort=sort,
            order=order,
            expert_id=expert_id,
        )

        start = (page - 1) * page_size
        return skills[start : start + page_size]

    def count_skills(
        self,
        search: str | None = None,
        domain: str | None = None,
        tech_type: str | None = None,
        complexity: str | None = None,
        expert_id: str | None = None,
    ) -> int:
        return len(
            self._filtered_skills(
                search=search,
                domain=domain,
                tech_type=tech_type,
                complexity=complexity,
                expert_id=expert_id,
            )
        )

    @cached_property
    def _bm25_scorer(self):
        repo_root = self._settings.repository_root
        if str(repo_root) not in sys.path:
            sys.path.insert(0, str(repo_root))
        from skills._shared.bm25_search import ExpertRoutingContext, LexicalScorer, load_catalog

        taxonomy_path = repo_root / "src" / "backend" / "app" / "data" / "org_taxonomy.json"
        expert_context = ExpertRoutingContext.from_file(taxonomy_path) if taxonomy_path.is_file() else None
        return LexicalScorer(load_catalog(repo_root / "skills"), expert_context=expert_context)

    def _filtered_skills(
        self,
        search: str | None = None,
        domain: str | None = None,
        tech_type: str | None = None,
        complexity: str | None = None,
        sort: str = "name",
        order: str = "asc",
        expert_id: str | None = None,
    ) -> list[SkillSummary]:
        skills = list(self.skills)
        bm25_scores: dict[str, float] = {}

        if search and search.strip():
            raw_q = search.strip()
            q = raw_q.casefold()
            bm25_scores = dict(
                self._bm25_scorer.rank(
                    raw_q,
                    top_k=len(skills) + 10,
                    expert_id=expert_id,
                    expert_mode="filter" if expert_id else "prior",
                )
            )
            skills = [
                s
                for s in skills
                if s.name in bm25_scores
                or q
                in " ".join(
                    [s.name, s.description, s.core_function, s.quick_tip, s.tech_type]
                ).casefold()
            ]

        if domain:
            nd = domain.casefold()
            skills = [s for s in skills if s.business_domain.casefold() == nd]

        if tech_type:
            nt = tech_type.casefold()
            skills = [s for s in skills if s.tech_type.casefold() == nt]

        if complexity:
            nc = complexity.casefold()
            skills = [s for s in skills if s.complexity.casefold() == nc]

        expert_context = getattr(self._bm25_scorer, "expert_context", None)
        if expert_id and expert_context:
            skills = [s for s in skills if expert_context.in_expert_scope(s.name, expert_id)]

        reverse = order.casefold() == "desc"
        if search and search.strip() and sort == "name" and not reverse and bm25_scores:
            skills.sort(key=lambda s: (-bm25_scores.get(s.name, 0.0), s.name))
        elif sort == "name":
            skills.sort(key=lambda s: s.name, reverse=reverse)
        elif sort == "complexity":
            skills.sort(key=lambda s: s.complexity, reverse=reverse)
        elif sort == "tech_type":
            skills.sort(key=lambda s: s.tech_type, reverse=reverse)
        elif sort == "business_domain":
            skills.sort(key=lambda s: s.business_domain, reverse=reverse)

        return skills

    def get_skill(self, name: str) -> SkillSummary | None:
        normalized = name.casefold()
        return next(
            (s for s in self.skills if s.name.casefold() == normalized), None
        )

    # ── Domain aggregation ────────────────────────────────────────────────

    def get_domains(self) -> list[DomainInfo]:
        domains: dict[str, list[SkillSummary]] = {}
        for skill in self.skills:
            domains.setdefault(skill.business_domain, []).append(skill)

        result = []
        for name, skills in sorted(domains.items()):
            hub = next(
                (s.name for s in skills if s.tech_type in ORCHESTRATOR_TYPES),
                None,
            )
            result.append(
                DomainInfo(
                    name=name,
                    count=len(skills),
                    skills=[
                        DomainSkill(
                            name=s.name,
                            tech_type=s.tech_type,
                            complexity=s.complexity,
                        )
                        for s in skills
                    ],
                    hub=hub,
                    color=DOMAIN_COLORS.get(name, "#64748B"),
                )
            )
        return result

    def get_stats(self) -> HomeStats:
        total_skills = len(self.skills)
        hubs = [s for s in self.skills if s.tech_type in ORCHESTRATOR_TYPES]
        total_hubs = len(hubs)

        # Domain counts
        domain_counts: dict[str, int] = {}
        for s in self.skills:
            domain_counts[s.business_domain] = (
                domain_counts.get(s.business_domain, 0) + 1
            )
        by_domain = sorted(
            [DomainStat(name=n, count=c) for n, c in domain_counts.items()],
            key=lambda d: d.count,
            reverse=True,
        )

        # Complexity counts
        complexity_counts: dict[str, int] = {}
        for s in self.skills:
            complexity_counts[s.complexity] = (
                complexity_counts.get(s.complexity, 0) + 1
            )
        by_complexity = [
            ComplexityStat(level=lvl, count=cnt)
            for lvl, cnt in sorted(complexity_counts.items())
        ]

        return HomeStats(
            total_skills=total_skills,
            total_hubs=total_hubs,
            total_routes=self._count_routes(),
            total_workflows=self._count_workflows(),
            by_domain=by_domain,
            by_complexity=by_complexity,
        )

    def get_hubs(self) -> list[SkillSummary]:
        return [s for s in self.skills if s.tech_type in ORCHESTRATOR_TYPES]

    # ── Helpers ───────────────────────────────────────────────────────────

    def _count_routes(self) -> int:
        if not self._settings.routing_rules_path.exists():
            return 0
        raw = yaml.safe_load(
            self._settings.routing_rules_path.read_text(encoding="utf-8")
        )
        total = 0
        for group_key in ("cbec_routing", "ecommerce_routing", "ke_routing"):
            total += len(raw.get(group_key, []))
        return total

    @staticmethod
    def _count_workflows() -> int:
        from app.services.routing import WORKFLOWS
        return len(WORKFLOWS)

    @staticmethod
    def _row_to_skill(row: dict[str, str]) -> SkillSummary:
        return SkillSummary(
            name=row.get("name", "").strip(),
            business_domain=row.get("business_domain", "").strip(),
            tech_type=row.get("tech_type", "").strip(),
            description=row.get("description", "").strip(),
            core_function=row.get("core_function", "").strip(),
            input=row.get("input", "").strip(),
            output=row.get("output", "").strip(),
            use_cases=row.get("use_cases", "").strip(),
            related_skills=_split_list(row.get("related_skills", "")),
            ecommerce_scenarios=row.get("ecommerce_scenarios", "").strip(),
            complexity=row.get("complexity", "").strip(),
            dependencies=row.get("dependencies", "").strip(),
            compatibility=row.get("compatibility", "").strip(),
            quick_tip=row.get("quick_tip", "").strip(),
        )
