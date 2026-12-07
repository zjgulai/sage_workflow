#!/usr/bin/env python3
"""Regression tests for Expert-Scoped BM25 routing primitives."""

from __future__ import annotations

import sys
import unittest
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[3]
sys.path.insert(0, str(PROJECT_ROOT))

from skills._shared.bm25_search import ExpertRoutingContext, LexicalScorer  # noqa: E402


def synthetic_context() -> ExpertRoutingContext:
    return ExpertRoutingContext(
        {
            "lute_skills": [
                {"name": "alpha-specialist", "scenario": "a-market", "sub": "a1-market-trend", "experts": ["AGT-001"]},
                {"name": "beta-specialist", "scenario": "z-other", "sub": "z1-other", "experts": ["AGT-002"]},
                {"name": "generic-method", "scenario": None, "sub": None, "experts": []},
            ],
            "sanbao_assignments": {},
        }
    )


def synthetic_catalog() -> dict[str, dict[str, str]]:
    return {
        "alpha-specialist": {"name": "alpha-specialist", "description": "routing workflow specialist"},
        "beta-specialist": {"name": "beta-specialist", "description": "routing workflow specialist specialist specialist"},
        "generic-method": {"name": "generic-method", "description": "routing workflow method"},
    }


class ExpertScopedBm25Test(unittest.TestCase):
    def test_global_ranking_is_unchanged_without_expert_context(self) -> None:
        catalog = synthetic_catalog()
        scoped_scorer = LexicalScorer(catalog, expert_context=synthetic_context())
        raw_scorer = LexicalScorer(catalog)
        self.assertEqual(scoped_scorer.rank("routing workflow", top_k=3), raw_scorer.rank("routing workflow", top_k=3))

    def test_filter_mode_removes_out_of_scope_specialist_but_keeps_generic(self) -> None:
        scorer = LexicalScorer(synthetic_catalog(), expert_context=synthetic_context())
        ranked = scorer.rank("routing workflow", top_k=3, expert_id="AGT-001", expert_mode="filter")
        names = [name for name, _score in ranked]
        self.assertEqual(names[0], "alpha-specialist")
        self.assertIn("generic-method", names)
        self.assertNotIn("beta-specialist", names)

    def test_prior_mode_weights_without_hard_filtering(self) -> None:
        scorer = LexicalScorer(synthetic_catalog(), expert_context=synthetic_context())
        ranked = scorer.rank("routing workflow", top_k=3, expert_id="AGT-001", expert_mode="prior")
        names = [name for name, _score in ranked]
        self.assertEqual(names[0], "alpha-specialist")
        self.assertIn("beta-specialist", names)

    def test_context_for_skill_falls_back_through_subscenario_and_scenario(self) -> None:
        ctx = ExpertRoutingContext(
            {
                "lute_skills": [
                    {"name": "owned", "scenario": "a-market", "sub": "a1", "experts": ["AGT-009"]},
                    {"name": "same-sub-generic", "scenario": "a-market", "sub": "a1", "experts": []},
                    {"name": "same-scenario-generic", "scenario": "a-market", "sub": "a2", "experts": []},
                ],
                "sanbao_assignments": {},
            }
        )
        self.assertEqual(ctx.context_for_skill("owned"), ("AGT-009", "direct"))
        self.assertEqual(ctx.context_for_skill("same-sub-generic"), ("AGT-009", "subscenario_inherited"))
        self.assertEqual(ctx.context_for_skill("same-scenario-generic"), ("AGT-009", "scenario_inherited"))


if __name__ == "__main__":
    unittest.main()
