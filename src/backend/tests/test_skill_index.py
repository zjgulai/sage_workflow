from __future__ import annotations

from app.core.config import get_settings
from app.services.skill_index import SkillIndexService


def test_skill_index_loads_repository_catalog() -> None:
    service = SkillIndexService(get_settings())

    skills = service.list_skills()

    assert len(skills) > 20
    assert service.get_skill("bm-brand-voice-extractor") is not None


def test_skill_index_filters_by_search_query() -> None:
    service = SkillIndexService(get_settings())

    skills = service.list_skills(q="brand voice")

    assert any(skill.name == "bm-brand-voice-extractor" for skill in skills)
