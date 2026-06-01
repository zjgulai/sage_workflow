from __future__ import annotations

import csv
from functools import cached_property

from app.core.config import Settings
from app.schemas.skill import SkillSummary


def _split_list(value: str) -> list[str]:
    if not value:
        return []

    normalized = value.replace("；", ";").replace("|", ";")
    return [item.strip() for item in normalized.split(";") if item.strip()]


class SkillIndexService:
    def __init__(self, settings: Settings) -> None:
        self._settings = settings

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

    def list_skills(
        self,
        q: str | None = None,
        tech_type: str | None = None,
        complexity: str | None = None,
    ) -> list[SkillSummary]:
        skills = self.skills

        if q:
            query = q.casefold()
            skills = [
                skill
                for skill in skills
                if query
                in " ".join(
                    [
                        skill.name,
                        skill.description,
                        skill.core_function,
                        skill.quick_tip,
                        skill.tech_type,
                    ]
                ).casefold()
            ]

        if tech_type:
            normalized_type = tech_type.casefold()
            skills = [
                skill
                for skill in skills
                if skill.tech_type.casefold() == normalized_type
            ]

        if complexity:
            normalized_complexity = complexity.casefold()
            skills = [
                skill
                for skill in skills
                if skill.complexity.casefold() == normalized_complexity
            ]

        return skills

    def get_skill(self, name: str) -> SkillSummary | None:
        normalized_name = name.casefold()
        return next(
            (skill for skill in self.skills if skill.name.casefold() == normalized_name),
            None,
        )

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
            related_skills=_split_list(row.get("related_skills", "")),
            ecommerce_scenarios=_split_list(row.get("ecommerce_scenarios", "")),
            complexity=row.get("complexity", "").strip(),
            quick_tip=row.get("quick_tip", "").strip(),
        )
