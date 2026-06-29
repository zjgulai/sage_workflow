from __future__ import annotations

from app.core.config import get_settings
from app.services.skill_index import SkillIndexService


def test_skill_index_loads_repository_catalog() -> None:
    service = SkillIndexService(get_settings())
    skills = service.list_skills()
    assert len(skills) > 20


def test_skill_index_get_skill_by_name() -> None:
    service = SkillIndexService(get_settings())
    skill = service.get_skill("bm-brand-voice-extractor")
    assert skill is not None
    assert skill.name == "bm-brand-voice-extractor"


def test_skill_index_filters_by_search_query() -> None:
    service = SkillIndexService(get_settings())
    skills = service.list_skills(search="brand voice")
    assert any(s.name == "bm-brand-voice-extractor" for s in skills)


def test_skill_index_filter_by_domain() -> None:
    service = SkillIndexService(get_settings())
    skills = service.list_skills(domain="跨境电商")
    assert all(s.business_domain == "跨境电商" for s in skills)


def test_skill_index_filter_by_complexity() -> None:
    service = SkillIndexService(get_settings())
    skills = service.list_skills(complexity="complex")
    assert all(s.complexity == "complex" for s in skills)


def test_skill_index_pagination() -> None:
    service = SkillIndexService(get_settings())
    page1 = service.list_skills(page=1, page_size=5)
    assert len(page1) <= 5
    page2 = service.list_skills(page=2, page_size=5)
    if page1 and page2:
        assert page1[0].name != page2[0].name


def test_skill_index_sort() -> None:
    service = SkillIndexService(get_settings())
    asc_skills = service.list_skills(sort="name", order="asc")
    desc_skills = service.list_skills(sort="name", order="desc")
    if asc_skills and desc_skills:
        assert asc_skills[0].name != desc_skills[0].name


def test_skill_index_stats() -> None:
    service = SkillIndexService(get_settings())
    stats = service.get_stats()
    assert stats.total_skills > 20
    assert stats.total_hubs >= 1
    assert stats.total_workflows == 4
    assert len(stats.by_domain) >= 1
    assert len(stats.by_complexity) >= 1


def test_skill_index_domains() -> None:
    service = SkillIndexService(get_settings())
    domains = service.get_domains()
    assert len(domains) >= 1
    for d in domains:
        assert d.name
        assert d.color
        assert d.count > 0
        assert len(d.skills) > 0


def test_skill_index_hubs() -> None:
    service = SkillIndexService(get_settings())
    hubs = service.get_hubs()
    assert len(hubs) >= 1
    for h in hubs:
        assert h.tech_type in ("Orchestrator",)
