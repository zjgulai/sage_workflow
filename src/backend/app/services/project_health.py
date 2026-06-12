from __future__ import annotations

import re

import yaml

from app.core.config import Settings
from app.schemas.skill import HealthResponse
from app.services.routing_rules import RoutingRulesService
from app.services.skill_index import SkillIndexService


class ProjectHealthService:
    def __init__(
        self,
        settings: Settings,
        skill_index: SkillIndexService,
        routing_rules: RoutingRulesService,
    ) -> None:
        self._settings = settings
        self._skill_index = skill_index
        self._routing_rules = routing_rules

    def get_health(self) -> HealthResponse:
        return HealthResponse(
            status="ok",
            repository_root=str(self._settings.repository_root),
            skills_structure_path=str(self._settings.skills_structure_path),
            skills_count=len(self._skill_index.skills),
            routing_rules_count=self._routing_rules.list_rules().total,
            graph_code_entries=self._graph_code_entries(),
            skill_doctor_error_count=self._skill_doctor_error_count(),
        )

    def _graph_code_entries(self) -> int:
        if not self._settings.skills_master_index_path.exists():
            return 0

        raw = yaml.safe_load(
            self._settings.skills_master_index_path.read_text(encoding="utf-8")
        ) or {}
        stats = raw.get("stats", {})
        if "graph_code_entries" in stats:
            return int(stats["graph_code_entries"])

        return sum(
            len(raw.get(section, {}))
            for section in (
                "cbec_skills",
                "ecommerce_skills",
                "knowledge_engineering_skills",
            )
        )

    def _skill_doctor_error_count(self) -> int:
        if not self._settings.skill_doctor_report_path.exists():
            return 0

        report = self._settings.skill_doctor_report_path.read_text(encoding="utf-8")
        match = re.search(r"❌\s*(\d+)\s*error", report)
        if match is None:
            return 0
        return int(match.group(1))
