#!/usr/bin/env python3
"""Dependency-light regression tests for Runtime Registry and graph sync."""

from __future__ import annotations

import copy
import sys
import tempfile
import unittest
from pathlib import Path
from typing import Any


PROJECT_ROOT = Path(__file__).resolve().parents[3]
SCRIPTS_DIR = PROJECT_ROOT / "layout" / "scripts"
sys.path.insert(0, str(SCRIPTS_DIR))

import sync_graph_runtime_maps as graph_sync  # noqa: E402
import sync_runtime_registry as registry_sync  # noqa: E402
import evaluate_skill_discovery as discovery_eval  # noqa: E402
import evaluate_skill_graph_scales as scale_eval  # noqa: E402
import evaluate_voc_execution_quality as execution_eval  # noqa: E402
import validate_voc_execution_review as execution_review  # noqa: E402
import validate_graph_consistency as graph_validator  # noqa: E402


def expected_acquisition_route_decision() -> dict[str, Any]:
    return {
        "status": "completed",
        "artifact": "layout/benchmarks/voc-cbec-acquisition-route-decision-20260822.yaml",
        "artifact_sha256": "af375f541a68a7a097b78932a6c6a3ac5f50f3b64fd9c5713651a67616543d50",
        "evidence_grade": "L1-official-policy-readonly",
        "checked_on": "2026-08-22",
        "decision": "approved_strategy_only_no_external_authorization",
        "willow_backup_recommendation": "adopt_metadata_only",
        "willow_backup_approval_status": "approved_metadata_only",
        "acquisition_strategy_recommendation": "platform_specific_multi_route",
        "acquisition_strategy_approval_status": "approved_strategy_only",
        "route_ids": [
            "youtube_official_data_api",
            "reddit_commercial_data_api",
            "ecommerce_written_permission_or_verified_license",
        ],
        "single_route_covers_all_channels": False,
        "current_agent_executable_route_count": 0,
        "external_permission_request_submitted": False,
        "automated_collection_authorized": False,
        "sample_body_collection_authorized": False,
        "ready_for_sampling": False,
        "blockers": [
            "no_external_permission_request_has_been_submitted",
            "no_platform_permission_contract_or_analytics_amendment_is_verified",
            "no_platform_credentials_or_retention_deletion_controls_are_verified",
            "filtered_ten_record_quota_per_cell_remains_unverified",
            "sampling_protocol_is_not_approved",
        ],
    }


def expected_authorization_packet_preparation() -> dict[str, Any]:
    return {
        "status": "completed",
        "artifact": "layout/benchmarks/voc-cbec-authorization-packet-preparation-20260822.yaml",
        "artifact_sha256": "7ccf091f592fa23a0730bd63ccc040d60cab64a9a4dd8f4e0d74436ca8771957",
        "evidence_grade": "L2-local-prepare-only",
        "checked_on": "2026-08-22",
        "decision": "youtube_applicant_country_or_region_confirmed_local_only_no_submission",
        "preparation_scope": "local_prepare_only_no_submission",
        "packets": [
            {
                "packet_id": "youtube-official-data-api",
                "route_id": "youtube_official_data_api",
                "channel": "video_and_social_comments",
                "artifact": "docs/architecture/voc-cbec-authorization-packets/youtube-official-data-api-packet.md",
                "artifact_sha256": "7bf5478f5d984db24c9161dd4d9259cfe211c8394dc11a3debfdc361ed1d05c0",
                "packet_review_status": "approved_content_only_by_requesting_user",
                "content_approved_by": "requesting-user",
                "content_approved_on": "2026-08-22",
                "content_approval_scope": "content_only_no_submission",
                "applicant_entity_type": "organization",
                "applicant_entity_type_confirmed_by": "requesting-user",
                "applicant_entity_type_confirmed_on": "2026-08-22",
                "applicant_identity_name_recorded": False,
                "applicant_country_or_region": "美国",
                "applicant_country_or_region_confirmed_by": "requesting-user",
                "applicant_country_or_region_confirmed_on": "2026-08-22",
                "applicant_country_or_region_recorded": True,
                "submission_status": "not_submitted",
            },
            {
                "packet_id": "reddit-commercial-data-api",
                "route_id": "reddit_commercial_data_api",
                "channel": "community_comparison_discussions",
                "artifact": "docs/architecture/voc-cbec-authorization-packets/reddit-commercial-data-api-packet.md",
                "artifact_sha256": "aab1748d39c4fd24b72fd38ae750ea34a7713d88055a3e5cdce11013b5542bb1",
                "packet_review_status": "approved_content_only_by_requesting_user",
                "content_approved_by": "requesting-user",
                "content_approved_on": "2026-08-22",
                "content_approval_scope": "content_only_no_submission",
                "submission_status": "not_submitted",
            },
            {
                "packet_id": "ecommerce-rights-license",
                "route_id": "ecommerce_written_permission_or_verified_license",
                "channel": "ecommerce_reviews_and_qa",
                "artifact": "docs/architecture/voc-cbec-authorization-packets/ecommerce-rights-license-packet.md",
                "artifact_sha256": "f056d9e155d56a311d2fe4a8413e3090401a3b30cadf344493640ba869862742",
                "packet_review_status": "approved_content_only_by_requesting_user",
                "content_approved_by": "requesting-user",
                "content_approved_on": "2026-08-22",
                "content_approval_scope": "content_only_no_submission",
                "submission_status": "not_submitted",
            },
        ],
        "packet_count": 3,
        "packet_review_status": "approved_content_only_by_requesting_user",
        "packet_content_approved": True,
        "packet_content_approved_by": "requesting-user",
        "packet_content_approved_on": "2026-08-22",
        "packet_content_approval_scope": "content_only_no_submission",
        "youtube_applicant_entity_type": "organization",
        "youtube_applicant_entity_type_confirmed_by": "requesting-user",
        "youtube_applicant_entity_type_confirmed_on": "2026-08-22",
        "youtube_applicant_identity_name_recorded": False,
        "youtube_applicant_country_or_region": "美国",
        "youtube_applicant_country_or_region_confirmed_by": "requesting-user",
        "youtube_applicant_country_or_region_confirmed_on": "2026-08-22",
        "youtube_applicant_country_or_region_recorded": True,
        "external_submission_authorized": False,
        "current_agent_executable_route_count": 0,
        "ready_for_external_submission": False,
        "ready_for_sampling": False,
        "blockers": [
            "formal_business_legal_and_procurement_approvals_are_missing",
            "organization_identity_and_approvers_are_missing",
            "official_submission_endpoints_have_not_been_reverified",
            "no_external_submission_is_authorized",
            "no_platform_permission_contract_or_amendment_is_verified",
            "no_platform_credentials_or_retention_deletion_controls_are_verified",
            "sampling_protocol_is_not_approved",
        ],
    }


class RuntimeRegistryCompilerTests(unittest.TestCase):
    def build_fixture_entry(self, frontmatter: str) -> dict[str, Any]:
        with tempfile.TemporaryDirectory() as temp_dir:
            repo_root = Path(temp_dir)
            skill_dir = repo_root / "skills" / "fixture-skill"
            skill_dir.mkdir(parents=True)
            (skill_dir / "SKILL.md").write_text(
                f"---\n{frontmatter.strip()}\n---\n\n# Fixture\n",
                encoding="utf-8",
            )
            catalog_row = {
                "business_domain": "测试域",
                "tech_type": "Test",
                "complexity": "minimal",
                "input": "自然语言输入摘要",
                "output": "自然语言输出摘要",
                "related_skills": "",
                "use_cases": "",
                "ecommerce_scenarios": "",
            }
            return registry_sync.build_skill_entry(
                repo_root,
                skill_dir,
                catalog_row,
                {"fixture-skill"},
            )

    def test_missing_runtime_declarations_stay_fail_closed(self) -> None:
        entry = self.build_fixture_entry(
            """
name: fixture-skill
version: 1.0.0
description: Fixture without execution permissions.
"""
        )
        runtime = entry["runtime"]
        self.assertEqual(runtime["allowed_tools"], [])
        self.assertEqual(runtime["risk_level"], "unclassified")
        self.assertEqual(runtime["side_effects"], ["unknown"])
        self.assertEqual(runtime["network_access"], "unknown")
        self.assertIsNone(runtime["approval_required"])
        self.assertEqual(
            set(runtime["declaration_sources"].values()),
            {"default_fail_closed"},
        )
        self.assertEqual(entry["contract"]["status"], "summary_only")

    def test_explicit_runtime_and_typed_contract_are_preserved(self) -> None:
        entry = self.build_fixture_entry(
            """
name: fixture-skill
version: 1.0.0
description: Fixture with explicit runtime declarations.
triggers:
  keywords: [fixture]
  contexts: [unit test]
input_schema:
  type: object
output_schema:
  type: object
runtime:
  allowed_tools: [fixture.read]
  risk_level: low
  side_effects: [none]
  approval_required: false
  network_access: denied
"""
        )
        runtime = entry["runtime"]
        self.assertEqual(runtime["allowed_tools"], ["fixture.read"])
        self.assertEqual(runtime["risk_level"], "low")
        self.assertEqual(runtime["side_effects"], ["none"])
        self.assertFalse(runtime["approval_required"])
        self.assertEqual(runtime["network_access"], "denied")
        self.assertEqual(
            runtime["declaration_sources"],
            {
                "allowed_tools": "runtime.allowed_tools",
                "risk_level": "runtime.risk_level",
                "side_effects": "runtime.side_effects",
                "approval_required": "runtime.approval_required",
                "network_access": "runtime.network_access",
            },
        )
        self.assertEqual(entry["contract"]["status"], "typed")
        self.assertEqual(entry["discovery"]["triggers"]["keywords"], ["fixture"])

    def test_invalid_runtime_policy_is_rejected(self) -> None:
        with self.assertRaises(registry_sync.RegistryError):
            self.build_fixture_entry(
                """
name: fixture-skill
version: 1.0.0
description: Fixture with an invalid permission policy.
runtime:
  risk_level: maybe-safe
  network_access: sometimes
"""
            )

    def test_explicit_empty_tool_allowlist_overrides_legacy_field(self) -> None:
        entry = self.build_fixture_entry(
            """
name: fixture-skill
version: 1.0.0
description: Fixture with an explicit deny-all runtime policy.
allowed_tools: [legacy.write]
runtime:
  allowed_tools: []
"""
        )
        self.assertEqual(entry["runtime"]["allowed_tools"], [])
        self.assertEqual(
            entry["runtime"]["declaration_sources"]["allowed_tools"],
            "runtime.allowed_tools",
        )

    def test_partial_typed_contract_is_rejected(self) -> None:
        with self.assertRaises(registry_sync.RegistryError):
            self.build_fixture_entry(
                """
name: fixture-skill
version: 1.0.0
description: Fixture with only half of a typed contract.
input_schema:
  type: object
"""
            )

    def test_malformed_typed_contract_is_rejected(self) -> None:
        with self.assertRaises(registry_sync.RegistryError):
            self.build_fixture_entry(
                """
name: fixture-skill
version: 1.0.0
description: Fixture with malformed typed contracts.
input_schema: bogus
output_schema: bogus
"""
            )

    def test_repository_registry_matches_canonical_inventory(self) -> None:
        registry = registry_sync.build_registry(PROJECT_ROOT)
        catalog = registry_sync.load_catalog(PROJECT_ROOT / "layout" / "skills_structure.csv")
        self.assertEqual(set(registry["skills"]), set(catalog))
        self.assertEqual(registry["stats"]["total_skills"], len(catalog))
        for name, entry in registry["skills"].items():
            skill_path = PROJECT_ROOT / entry["provenance"]["skill_file"]
            self.assertEqual(skill_path, PROJECT_ROOT / "skills" / name / "SKILL.md")
            self.assertEqual(
                entry["provenance"]["skill_sha256"],
                registry_sync.sha256_file(skill_path),
            )

    def test_voc_pilot_contracts_and_policies_are_explicit(self) -> None:
        registry = registry_sync.build_registry(PROJECT_ROOT)
        expected_policies = {
            "cbec-customer-voice-analyzer": {
                "allowed_tools": [],
                "risk_level": "low",
                "side_effects": ["none"],
                "approval_required": False,
                "network_access": "denied",
            },
            "da-voc-sentiment-analyzer": {
                "allowed_tools": [],
                "risk_level": "low",
                "side_effects": ["none"],
                "approval_required": False,
                "network_access": "denied",
            },
            "voc-single-post-intelligence-mining": {
                "allowed_tools": [
                    "filesystem.read",
                    "filesystem.write",
                    "llm.openai-compatible",
                ],
                "risk_level": "medium",
                "side_effects": [
                    "external_provider_request",
                    "local_file_write",
                ],
                "approval_required": True,
                "network_access": "restricted",
            },
            "da-social-sentiment-tracker": {
                "allowed_tools": [
                    "filesystem.read",
                    "filesystem.write",
                    "http.reddit-api",
                    "http.twitter-api",
                ],
                "risk_level": "medium",
                "side_effects": [
                    "external_network_request",
                    "local_file_write",
                ],
                "approval_required": True,
                "network_access": "restricted",
            },
        }

        for name, expected_policy in expected_policies.items():
            with self.subTest(skill=name):
                entry = registry["skills"][name]
                contract = entry["contract"]
                self.assertEqual(contract["status"], "typed")
                self.assertIsInstance(contract["input_schema"], dict)
                self.assertIsInstance(contract["output_schema"], dict)
                self.assertTrue(contract["input_schema"])
                self.assertTrue(contract["output_schema"])

                runtime = entry["runtime"]
                for field, expected_value in expected_policy.items():
                    self.assertEqual(runtime[field], expected_value)
                    self.assertEqual(
                        runtime["declaration_sources"][field],
                        f"runtime.{field}",
                    )

    def test_historical_relationship_aliases_are_canonical(self) -> None:
        self.assertEqual(
            registry_sync.canonical_relationship_name("marketingskills"),
            "mkt-main-hub",
        )
        self.assertEqual(
            registry_sync.canonical_relationship_name("file-history"),
            "file-history-manager",
        )


class RuntimeGraphSyncTests(unittest.TestCase):
    def test_repository_graph_sync_is_idempotent_and_complete(self) -> None:
        layout_dir = PROJECT_ROOT / "layout"
        graph_dir = layout_dir / "graph-testing"
        catalog = graph_sync.load_catalog(layout_dir / "skills_structure.csv")
        master_codes = graph_sync.load_master_codes(layout_dir / "skills_master_index.yaml")
        original_nodes = graph_sync.load_csv(graph_dir / "graph-node-map.csv")
        nodes, _stats = graph_sync.normalize_nodes(original_nodes, catalog, master_codes)
        resolver = graph_sync.build_code_resolver(original_nodes, nodes)
        raw_edges = graph_sync.load_csv(graph_dir / "graph-edge-map.csv")
        edges, _renamed = graph_sync.normalize_edges(raw_edges, set(catalog), resolver)
        self.assertEqual(
            graph_sync.ensure_edge_memberships(nodes, edges, catalog, master_codes),
            0,
        )
        graph_sync.validate_node_provenance(nodes, edges, PROJECT_ROOT)
        routes, _route_renamed = graph_sync.normalize_routes(
            graph_sync.load_csv(graph_dir / "graph-route-map.csv"),
            set(catalog),
        )

        self.assertEqual({row["skill"] for row in nodes}, set(catalog))
        memberships = {(row["graph"], row["skill"]) for row in nodes}
        self.assertEqual(len(memberships), len(nodes))
        for edge in edges:
            self.assertIn((edge["graph"], edge["from_resolved"]), memberships)
            self.assertIn((edge["graph"], edge["to_resolved"]), memberships)

        self.assertEqual(
            graph_sync.render_csv(nodes, graph_sync.NODE_FIELDS),
            (graph_dir / "graph-node-map.csv").read_text(encoding="utf-8"),
        )
        self.assertEqual(
            graph_sync.render_csv(edges, graph_sync.EDGE_FIELDS),
            (graph_dir / "graph-edge-map-normalized.csv").read_text(encoding="utf-8"),
        )
        self.assertEqual(
            graph_sync.render_csv(routes, graph_sync.ROUTE_FIELDS),
            (graph_dir / "graph-route-map.csv").read_text(encoding="utf-8"),
        )

    def test_historical_codes_resolve_within_graph_scope(self) -> None:
        resolver = graph_sync.build_code_resolver([], [])
        self.assertEqual(
            resolver[("CBEC_SKILLS", "JSA")],
            "cbec-product-data-analyzer",
        )
        self.assertEqual(
            resolver[("ECOMMERCE_OPERATION", "SIF")],
            "scm-inventory-forecaster",
        )

    def test_conflicting_graph_code_mapping_is_rejected(self) -> None:
        rows = [
            {"graph": "EXAMPLE", "code": "X", "skill": "alpha-skill"},
            {"graph": "EXAMPLE", "code": "X", "skill": "beta-skill"},
        ]
        with self.assertRaises(graph_sync.GraphSyncError):
            graph_sync.build_code_resolver(rows, [])

    def test_uncurated_skill_is_quarantined_as_unassigned(self) -> None:
        catalog = {
            "orphan-skill": {
                "name": "orphan-skill",
                "tech_type": "Test",
                "business_domain": "测试",
                "complexity": "minimal",
            }
        }
        nodes, stats = graph_sync.normalize_nodes([], catalog, {})
        self.assertEqual(stats["added"], 1)
        self.assertEqual(nodes[0]["graph"], "CATALOG_UNASSIGNED")

    def test_unknown_inactive_node_is_rejected(self) -> None:
        stale_rows = [
            {
                "graph": "EXAMPLE",
                "code": "OLD",
                "skill": "removed-skill",
                "source_file": "skills/EXAMPLE_GRAPH.md",
            }
        ]
        with self.assertRaises(graph_sync.GraphSyncError):
            graph_sync.normalize_nodes(stale_rows, {}, {})

    def test_unknown_node_source_is_rejected(self) -> None:
        catalog = {
            "fixture-skill": {
                "name": "fixture-skill",
                "tech_type": "Test",
                "business_domain": "测试",
                "complexity": "minimal",
            }
        }
        rows = [
            {
                "graph": "EXAMPLE",
                "code": "FIX",
                "skill": "fixture-skill",
                "source_file": "skills/typo-or-invented-source.md",
            }
        ]
        with self.assertRaises(graph_sync.GraphSyncError):
            graph_sync.normalize_nodes(rows, catalog, {})


class GraphDocumentValidatorTests(unittest.TestCase):
    def test_unknown_long_code_and_stale_skill_name_are_reported_by_header(self) -> None:
        content = """
| 代号 | Skill 名称 | 说明 |
|---|---|---|
| FAKECODE | removed-skill | cost-effective |
"""
        _codes, _names, unknown_codes, unknown_names = (
            graph_validator.extract_graph_references(
                content,
                {"KNOWN"},
                {"active-skill"},
            )
        )
        self.assertEqual(unknown_codes, {"FAKECODE"})
        self.assertEqual(unknown_names, {"removed-skill"})

    def test_hyphenated_note_is_not_treated_as_skill_reference(self) -> None:
        content = """
| 代号 | Skill 名称 | 说明 |
|---|---|---|
| KNOWN | active-skill | cost-effective |
"""
        _codes, names, unknown_codes, unknown_names = (
            graph_validator.extract_graph_references(
                content,
                {"KNOWN"},
                {"active-skill"},
            )
        )
        self.assertEqual(names, {"active-skill"})
        self.assertFalse(unknown_codes)
        self.assertFalse(unknown_names)

    def test_graph_document_requires_complete_expected_membership(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            graph_file = Path(temp_dir) / "EXAMPLE_GRAPH.md"
            graph_file.write_text(
                """
| 代号 | Skill 名称 |
|---|---|
| ONE | first-skill |
""",
                encoding="utf-8",
            )
            self.assertFalse(
                graph_validator.validate_graph_references(
                    graph_file,
                    {"ONE", "TWO"},
                    {"first-skill", "second-skill"},
                    {"first-skill", "second-skill"},
                )
            )


class SkillDiscoveryBenchmarkTests(unittest.TestCase):
    def setUp(self) -> None:
        self.registry = {
            "voc-analyzer": {
                "description": "分析 VOC 评论情感与客户痛点",
                "classification": {"domain": "数据洞察", "tech_type": "Analyzer"},
                "discovery": {
                    "triggers": {
                        "keywords": ["VOC", "评论分析"],
                        "phrases": [],
                        "contexts": ["客户之声"],
                    },
                    "use_cases": "评论情感分析",
                    "business_scenarios": "VOC 洞察",
                    "negative_triggers": ["库存 VOC"],
                },
            },
            "inventory-forecaster": {
                "description": "预测库存和补货需求",
                "classification": {"domain": "供应链", "tech_type": "Forecast"},
                "discovery": {
                    "triggers": {"keywords": ["库存"], "phrases": [], "contexts": []},
                    "use_cases": "补货预测",
                    "business_scenarios": "供应链",
                },
            },
        }

    def test_ranker_prefers_explicit_trigger_match(self) -> None:
        ranked = discovery_eval.rank_skills("请分析 VOC 评论情感", self.registry)
        self.assertEqual(ranked[0][0], "voc-analyzer")

    def test_user_confirmed_pilot_scope_is_candidate_only(self) -> None:
        pilot = discovery_eval.validate_pilot_scope(
            {
                "pilot": {
                    "workflow": "voc-comment-analysis",
                    "selection_status": "user_confirmed",
                    "selected_on": "2026-08-21",
                    "runtime_stage": "candidate",
                    "primary_skills": ["voc-analyzer", "inventory-forecaster"],
                }
            },
            self.registry,
        )
        self.assertEqual(pilot["workflow"], "voc-comment-analysis")
        self.assertEqual(pilot["runtime_stage"], "candidate")

    def test_pilot_scope_rejects_unknown_skill(self) -> None:
        with self.assertRaisesRegex(
            discovery_eval.BenchmarkError, "unknown Skills"
        ):
            discovery_eval.validate_pilot_scope(
                {
                    "pilot": {
                        "workflow": "voc-comment-analysis",
                        "selection_status": "user_confirmed",
                        "selected_on": "2026-08-21",
                        "runtime_stage": "candidate",
                        "primary_skills": ["missing-skill"],
                    }
                },
                self.registry,
            )

    def test_negative_trigger_excludes_candidate(self) -> None:
        ranked = discovery_eval.rank_skills("库存 VOC", self.registry)
        self.assertNotIn("voc-analyzer", [name for name, _score in ranked])

    def test_general_content_only_requires_clarification(self) -> None:
        policy = discovery_eval.validate_context_policy(
            {
                "version": "1.0.0",
                "intent_markers": ["分析", "analyze"],
                "contexts": {
                    "general": {
                        "runtime_stage": "catalog",
                        "content_only_action": "clarify",
                        "clarification_question": "What should I do?",
                    },
                    "voc-comment-analysis": {
                        "runtime_stage": "candidate",
                        "content_only_action": "route_default",
                        "default_skill": "voc-analyzer",
                        "primary_skills": ["voc-analyzer"],
                        "skill_signals": {"voc-analyzer": ["this comment"]},
                    },
                },
            },
            set(self.registry),
        )
        decision = discovery_eval.resolve_context_decision(
            "A bare opinion without an action request.", "general", policy
        )
        self.assertEqual(decision["action"], "clarify")
        self.assertIsNone(decision["preferred_skill"])

    def test_selected_voc_context_routes_content_only_to_default(self) -> None:
        policy = discovery_eval.validate_context_policy(
            discovery_eval.load_yaml(
                PROJECT_ROOT / "layout" / "discovery_contexts.yaml"
            ),
            set(
                discovery_eval.load_yaml(
                    PROJECT_ROOT / "layout" / "skill_runtime_registry.yaml"
                )["skills"]
            ),
        )
        decision = discovery_eval.resolve_context_decision(
            "A bare opinion without an action request.",
            "voc-comment-analysis",
            policy,
        )
        self.assertEqual(decision["action"], "route")
        self.assertEqual(
            decision["preferred_skill"], "voc-single-post-intelligence-mining"
        )
        self.assertEqual(decision["reason"], "selected_context_default")

    def test_metrics_report_expected_and_forbidden_hits(self) -> None:
        cases = [
            {
                "id": "voc-001",
                "query": "请分析 VOC 评论情感",
                "scale": "single_skill",
                "expected_skills": ["voc-analyzer"],
                "forbidden_skills": ["inventory-forecaster"],
                "source": "unit-fixture",
                "source_type": "synthetic",
                "interaction_context": "general",
                "redaction_status": "not_needed",
                "label_status": "draft",
            }
        ]
        validated, top_k = discovery_eval.validate_benchmark(
            {"status": "draft", "cases": cases, "default_top_k": 1}, self.registry
        )
        result = discovery_eval.evaluate_cases(validated, self.registry, top_k)
        self.assertEqual(result["aggregate"]["recall_at_k"], 1.0)
        self.assertEqual(result["aggregate"]["precision_at_k"], 1.0)
        self.assertEqual(result["aggregate"]["forbidden_any_hit_at_k"], 0.0)
        self.assertEqual(result["aggregate"]["forbidden_recall_at_k"], 0.0)

    def test_agent_workflow_reports_route_candidate_coverage_by_scale(self) -> None:
        cases = [
            {
                "id": "workflow-001",
                "query": "先分析 VOC 评论，再预测库存",
                "scale": "agent_workflow",
                "expected_skills": ["voc-analyzer", "inventory-forecaster"],
                "forbidden_skills": [],
                "expected_route": ["voc-analyzer", "inventory-forecaster"],
                "source": "unit-fixture",
                "source_type": "synthetic",
                "interaction_context": "general",
                "redaction_status": "not_needed",
                "label_status": "draft",
            }
        ]
        validated, _default_top_k = discovery_eval.validate_benchmark(
            {"status": "draft", "cases": cases, "default_top_k": 2}, self.registry
        )
        result = discovery_eval.evaluate_cases(validated, self.registry, 2)
        self.assertEqual(
            result["by_scale"]["agent_workflow"]["aggregate"][
                "route_skill_recall_at_k"
            ],
            1.0,
        )
        self.assertFalse(result["route_order_evaluated"])

    def test_scale_contract_rejects_single_target_multi_skill_case(self) -> None:
        invalid = {
            "status": "draft",
            "cases": [
                {
                    "id": "invalid-001",
                    "query": "分析 VOC",
                    "scale": "multi_skill",
                    "expected_skills": ["voc-analyzer"],
                    "forbidden_skills": [],
                    "source": "unit-fixture",
                    "source_type": "synthetic",
                    "interaction_context": "general",
                    "redaction_status": "not_needed",
                    "label_status": "draft",
                }
            ],
            "default_top_k": 5,
        }
        with self.assertRaises(discovery_eval.BenchmarkError):
            discovery_eval.validate_benchmark(invalid, self.registry)

    def test_active_benchmark_rejects_fixture_as_real_evidence(self) -> None:
        fixture_case = {
            "id": "fixture-001",
            "query": "分析 VOC",
            "scale": "single_skill",
            "expected_skills": ["voc-analyzer"],
            "forbidden_skills": [],
            "source": "unit-fixture",
            "source_type": "synthetic",
            "interaction_context": "general",
            "redaction_status": "not_needed",
            "label_status": "draft",
        }
        with self.assertRaisesRegex(
            discovery_eval.BenchmarkError,
            "active benchmark may contain only reviewed",
        ):
            discovery_eval.validate_benchmark(
                {"status": "active", "cases": [fixture_case], "default_top_k": 1},
                self.registry,
            )

    def test_active_benchmark_accepts_reviewed_deidentified_real_case(self) -> None:
        real_case = {
            "id": "real-001",
            "query": "分析 VOC 评论情感",
            "scale": "single_skill",
            "expected_skills": ["voc-analyzer"],
            "forbidden_skills": ["inventory-forecaster"],
            "source": "user-provided batch 2026-08-21",
            "source_type": "user_provided_deidentified",
            "interaction_context": "general",
            "redaction_status": "reviewed",
            "label_status": "reviewed",
            "reviewed_by": "voc-owner",
            "reviewed_on": "2026-08-21",
        }
        validated, _top_k = discovery_eval.validate_benchmark(
            {"status": "active", "cases": [real_case], "default_top_k": 1},
            self.registry,
        )
        summary = discovery_eval.summarize_case_evidence(validated)
        self.assertEqual(summary["reviewed_real_cases"], 1)
        self.assertEqual(summary["fixture_cases"], 0)

    def test_repository_fixture_digest_mismatch_is_rejected(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "fixture.md"
            source.write_text("fixture", encoding="utf-8")
            fixture_case = {
                "id": "fixture-001",
                "query": "分析 VOC",
                "scale": "single_skill",
                "expected_skills": ["voc-analyzer"],
                "forbidden_skills": [],
                "source": "fixture.md",
                "source_type": "repository_fixture",
                "interaction_context": "general",
                "source_sha256": "0" * 64,
                "redaction_status": "not_needed",
                "label_status": "draft",
            }
            with self.assertRaisesRegex(
                discovery_eval.BenchmarkError,
                "source_sha256 does not match",
            ):
                discovery_eval.validate_benchmark(
                    {"status": "draft", "cases": [fixture_case], "default_top_k": 1},
                    self.registry,
                    root,
                )

    def test_repository_voc_fixture_boundaries_are_diagnostic_only(self) -> None:
        registry = discovery_eval.load_yaml(
            PROJECT_ROOT / "layout" / "skill_runtime_registry.yaml"
        )
        registry_skills = registry["skills"]
        context_policy = discovery_eval.validate_context_policy(
            discovery_eval.load_yaml(
                PROJECT_ROOT / "layout" / "discovery_contexts.yaml"
            ),
            set(registry_skills),
        )
        benchmark = discovery_eval.load_yaml(
            PROJECT_ROOT
            / "layout"
            / "benchmarks"
            / "voc-comment-analysis-fixtures.yaml"
        )
        cases, top_k = discovery_eval.validate_benchmark(
            benchmark,
            registry_skills,
            PROJECT_ROOT,
        )
        evidence = discovery_eval.summarize_case_evidence(cases)
        result = discovery_eval.evaluate_cases(cases, registry_skills, top_k)
        contextual = discovery_eval.evaluate_cases(
            cases,
            registry_skills,
            top_k,
            context_policy,
        )
        self.assertEqual(evidence["reviewed_real_cases"], 0)
        self.assertEqual(evidence["fixture_cases"], 5)
        self.assertEqual(result["aggregate"]["recall_at_k"], 1.0)
        self.assertEqual(result["aggregate"]["forbidden_any_hit_at_k"], 0.0)
        self.assertEqual(contextual["aggregate"]["recall_at_k"], 1.0)
        self.assertEqual(
            contextual["aggregate"]["forbidden_any_hit_at_k"],
            0.0,
        )

    def test_repository_active_benchmark_has_one_reviewed_real_case(self) -> None:
        registry = discovery_eval.load_yaml(
            PROJECT_ROOT / "layout" / "skill_runtime_registry.yaml"
        )
        benchmark = discovery_eval.load_yaml(
            PROJECT_ROOT / "layout" / "benchmarks" / "skill-discovery-benchmark.yaml"
        )
        context_policy = discovery_eval.validate_context_policy(
            discovery_eval.load_yaml(
                PROJECT_ROOT / "layout" / "discovery_contexts.yaml"
            ),
            set(registry["skills"]),
        )
        cases, _top_k = discovery_eval.validate_benchmark(
            benchmark,
            registry["skills"],
            PROJECT_ROOT,
            context_policy,
        )
        evidence = discovery_eval.summarize_case_evidence(cases)
        contextual = discovery_eval.evaluate_cases(
            cases,
            registry["skills"],
            5,
            context_policy,
        )
        raw_lexical = discovery_eval.evaluate_cases(
            cases,
            registry["skills"],
            5,
            context_policy,
            apply_context_policy=False,
        )
        self.assertEqual(benchmark["status"], "active")
        self.assertEqual(evidence["reviewed_real_cases"], 1)
        self.assertEqual(raw_lexical["aggregate"]["recall_at_k"], 0.0)
        self.assertEqual(contextual["aggregate"]["recall_at_k"], 1.0)
        self.assertEqual(contextual["aggregate"]["forbidden_any_hit_at_k"], 0.0)
        self.assertEqual(
            contextual["cases"][0]["top_k"],
            ["voc-single-post-intelligence-mining"],
        )
        self.assertEqual(cases[0]["expected_skills"], ["voc-single-post-intelligence-mining"])
        self.assertEqual(
            set(cases[0]["forbidden_skills"]),
            {
                "cbec-customer-voice-analyzer",
                "da-voc-sentiment-analyzer",
                "da-social-sentiment-tracker",
            },
        )


class SkillGraphScaleAssessmentTests(unittest.TestCase):
    def test_repository_assessment_keeps_incomplete_scales_fail_closed(self) -> None:
        assessment = scale_eval.build_assessment(PROJECT_ROOT)
        scales = assessment["scales"]
        self.assertEqual(set(scales), {f"S{index}" for index in range(7)})
        self.assertEqual(scales["S0"]["status"], "meets_local_gate")
        self.assertEqual(scales["S1"]["status"], "partial")
        self.assertEqual(scales["S1"]["facts"]["case_count"], 1)
        self.assertEqual(scales["S1"]["facts"]["reviewed_real_case_count"], 1)
        self.assertEqual(
            set(scales["S2"]["facts"]["contract_test_skills"]),
            {
                "cbec-customer-voice-analyzer",
                "da-social-sentiment-tracker",
                "da-voc-sentiment-analyzer",
                "voc-single-post-intelligence-mining",
            },
        )
        self.assertNotIn(
            "missing_contract_tests",
            {blocker["code"] for blocker in scales["S2"]["blockers"]},
        )
        self.assertEqual(
            set(scales["S2"]["facts"]["field_validated_skills"]),
            {
                "cbec-customer-voice-analyzer",
                "da-social-sentiment-tracker",
                "da-voc-sentiment-analyzer",
                "voc-single-post-intelligence-mining",
            },
        )
        self.assertEqual(
            set(scales["S2"]["facts"]["valid_execution_report_skills"]),
            {
                "cbec-customer-voice-analyzer",
                "da-social-sentiment-tracker",
                "da-voc-sentiment-analyzer",
                "voc-single-post-intelligence-mining",
            },
        )
        s2_blockers = {blocker["code"] for blocker in scales["S2"]["blockers"]}
        self.assertNotIn("missing_eval_reports", s2_blockers)
        self.assertNotIn("invalid_eval_reports", s2_blockers)
        self.assertNotIn("no_execution_quality_benchmark", s2_blockers)
        self.assertNotIn("no_reviewed_execution_quality_benchmark", s2_blockers)
        self.assertEqual(
            scales["S2"]["facts"]["execution_review_gate"][
                "reviewed_real_input_cases"
            ],
            1,
        )
        self.assertEqual(
            scales["S2"]["facts"]["execution_review_gate"]["covered_skills"],
            ["voc-single-post-intelligence-mining"],
        )
        self.assertEqual(
            scales["S2"]["facts"]["execution_review_gate"][
                "planned_case_intakes"
            ],
            [
                {
                    "skill": "cbec-customer-voice-analyzer",
                    "status": "awaiting_reviewed_real_input",
                    "direction": "cross_platform_competitor_purchase_journey",
                    "evidence_grade": "LO-S-synthetic",
                    "source_scope_status": "approved",
                    "source_scope": {
                        "access_mode": "public_readonly",
                        "channels": [
                            "ecommerce_reviews_and_qa",
                            "community_comparison_discussions",
                            "video_and_social_comments",
                        ],
                        "content_policy": {
                            "deidentified_text_only": True,
                            "collect_account_identifiers": False,
                            "collect_pii": False,
                            "authenticated_or_private_content_allowed": False,
                        },
                        "required_provenance_fields": [
                            "source_url",
                            "collected_on",
                            "brand",
                            "model",
                        ],
                    },
                    "sampling_quota_status": "approved",
                    "sampling_quota": {
                        "record_unit": "deidentified_text_record",
                        "brands": ["Momcozy", "Elvie", "Willow", "Medela"],
                        "channels": [
                            "ecommerce_reviews_and_qa",
                            "community_comparison_discussions",
                            "video_and_social_comments",
                        ],
                        "records_per_brand_channel": 10,
                        "cell_count": 12,
                        "target_record_count": 120,
                        "max_record_count": 120,
                        "use_scope": "s2_qualitative_execution_evaluation_only",
                        "statistical_representativeness": False,
                        "prohibited_inferences": [
                            "market_share",
                            "issue_prevalence",
                        ],
                    },
                    "focal_brand": "Momcozy",
                    "product_category": "breast_pumps",
                    "comparison_scope_status": "approved",
                    "comparison_brands": ["Elvie", "Willow", "Medela"],
                    "matching_policy_status": "approved",
                    "representative_models_per_brand": {"min": 1, "max": 2},
                    "product_form_scope_status": "approved",
                    "product_form": {
                        "code": "single-hub-tubing-connected-double-hands-free-electric-pump",
                        "display_name_zh": "单主机/Hub + 软管连接 + 双侧内衣内集奶杯的免手扶电动吸奶器",
                        "required_attributes": {
                            "single_motor_or_hub": True,
                            "tubing_connected": True,
                            "collection_cup_count": 2,
                            "in_bra_collection_cups": True,
                            "hands_free": True,
                            "electric": True,
                        },
                        "allowed_variation_dimensions": [
                            "motor_or_hub_placement"
                        ],
                    },
                    "price_band_scope_status": "approved",
                    "price_band": {
                        "currency": "USD",
                        "min": 190.0,
                        "max": 280.0,
                        "market": "US",
                        "kit_scope": "base_double_pump_kit",
                        "basis": "brand_list_price_or_msrp",
                        "tax_basis": "pre_tax",
                        "excluded_price_types": [
                            "temporary_promotions",
                            "insurance_pricing",
                            "bundles",
                        ],
                    },
                    "model_scope_status": "approved",
                    "models_by_brand": {
                        "Momcozy": ["V2 Pro"],
                        "Elvie": ["Elvie Stride"],
                        "Willow": ["Willow Sync"],
                        "Medela": ["Pump In Style Hands-free"],
                    },
                    "platform_source_allowlist_status": "approved",
                    "platform_source_allowlist_ready": False,
                    "platform_source_allowlist": {
                        "status": "approved",
                        "inventory": "layout/benchmarks/voc-cbec-platform-source-availability-20260822.yaml",
                        "inventory_sha256": "86b8cb8d7db50a166ec5ccc1a8b8b10f25567b8b8fb1995b54730d244fb8b552",
                        "evidence_grade": "L1-public-metadata-readonly",
                        "checked_on": "2026-08-22",
                        "availability_status": "partial",
                        "decision": "partial_no_go",
                        "source_count": 24,
                        "cell_count": 12,
                        "roles_per_cell": ["primary", "backup"],
                        "use_counts": {
                            "public_readonly_candidate": 22,
                            "manual_only_candidate": 2,
                            "reference_only": 0,
                        },
                        "sample_quota_status": "unverified",
                        "public_readonly_candidates": [
                            "Momcozy product reviews and Q&A",
                            "Elvie product reviews and Q&A",
                            "Target product reviews and Q&A",
                            "Best Buy product reviews",
                            "Pumping Essentials Willow Sync product metadata and review-signal surface",
                            "Reddit public search and discussion pages",
                            "YouTube public video comment surfaces without age or login gates",
                        ],
                        "manual_only_candidates": [
                            "Walmart product review pages that show a Robot or human challenge"
                        ],
                        "reference_only_sources": [],
                        "willow_backup_adoption": {
                            "status": "approved",
                            "decision": "allowed_with_label",
                            "approved_by": "requesting-user",
                            "approved_on": "2026-08-22",
                            "source_id": "ecommerce-willow-sync-backup",
                            "platform": "Pumping Essentials",
                            "source_url": "https://pumpingessentials.com/willow-sync-wearable-breast-pump",
                            "access_scope": "metadata_only",
                            "automated_collection_authorized": False,
                            "sample_body_collection_authorized": False,
                            "ready_for_sampling": False,
                        },
                        "blockers": [
                            "pumping_essentials_collection_rights_missing",
                            "walmart_challenge_prohibits_automation",
                            "filtered_sample_quota_unverified",
                            "platform_policy_boundary_verified_no_authorized_route",
                        ],
                        "automated_collection_authorized": False,
                        "sample_body_collection_authorized": False,
                        "ready_for_sampling": False,
                    },
                    "platform_policy_boundary_status": "completed",
                    "platform_policy_boundary_ready": False,
                    "platform_policy_boundary": {
                        "status": "completed",
                        "artifact": "layout/benchmarks/voc-cbec-platform-policy-boundaries-20260822.yaml",
                        "artifact_sha256": "c3a1f5f3778b1bc6c589ea6b7f6a286903375a6bd458ee76cb2a57ee33cf81e6",
                        "evidence_grade": "L1-official-policy-readonly",
                        "checked_on": "2026-08-22",
                        "decision": "verified_no_go",
                        "platform_profile_count": 9,
                        "agent_executable_profile_count": 0,
                        "conditional_api_candidate_profile_count": 3,
                        "body_sampling_ready_profile_count": 0,
                        "robots_status": "partial",
                        "willow_backup_status": "approved_metadata_only_no_collection_rights",
                        "willow_backup_candidate": {
                            "platform": "Pumping Essentials",
                            "url": "https://pumpingessentials.com/willow-sync-wearable-breast-pump",
                            "review_signal_count": 68,
                            "raw_pool_status": "likely_sufficient_for_ten_candidates",
                            "filtered_quota_status": "unverified",
                            "adoption_status": "approved_metadata_only",
                        },
                        "blockers": [
                            "all_web_automation_prohibited_or_not_authorized",
                            "no_platform_comment_body_route_authorized",
                            "reddit_commercial_api_permission_missing",
                            "youtube_api_credentials_compliance_and_analytics_amendment_missing",
                            "best_buy_api_competitor_use_not_authorized",
                            "pumping_essentials_collection_rights_missing",
                            "filtered_sample_quota_unverified",
                            "sampling_protocol_not_approved",
                        ],
                        "automated_collection_authorized": False,
                        "sample_body_collection_authorized": False,
                        "ready_for_sampling": False,
                    },
                    "acquisition_route_decision_status": "completed",
                    "acquisition_route_decision_ready": True,
                    "acquisition_route_decision": expected_acquisition_route_decision(),
                    "authorization_packet_preparation_status": "completed",
                    "authorization_packet_preparation_ready": True,
                    "authorization_packet_preparation": expected_authorization_packet_preparation(),
                }
            ],
        )
        self.assertFalse(
            scales["S2"]["facts"]["execution_review_gate"]["ready_for_execution"]
        )
        self.assertFalse(
            scales["S2"]["facts"]["execution_review_gate"]["ready_for_gate"]
        )
        self.assertFalse(
            scales["S2"]["facts"]["execution_review_gate"][
                "platform_source_allowlists_ready"
            ]
        )
        self.assertFalse(
            scales["S2"]["facts"]["execution_review_gate"][
                "platform_policy_boundaries_ready"
            ]
        )
        self.assertTrue(
            scales["S2"]["facts"]["execution_review_gate"][
                "acquisition_route_decisions_ready"
            ]
        )
        self.assertTrue(
            scales["S2"]["facts"]["execution_review_gate"][
                "authorization_packet_preparations_ready"
            ]
        )
        self.assertTrue(
            scales["S2"]["facts"]["execution_review_gate"][
                "authorization_packet_content_approvals_ready"
            ]
        )
        self.assertTrue(
            scales["S2"]["facts"]["execution_review_gate"][
                "youtube_applicant_entity_type_confirmations_ready"
            ]
        )
        self.assertTrue(
            scales["S2"]["facts"]["execution_review_gate"][
                "youtube_applicant_country_or_region_confirmations_ready"
            ]
        )
        self.assertEqual(
            scales["S2"]["facts"]["execution_review_gate"]["controls"][
                "sampling_plan"
            ],
            "approved",
        )
        for code in (
            "sample_plan_incomplete",
            "acceptance_criteria_unapproved",
            "prompt_contract_unapproved",
            "provider_authorization_missing",
            "platform_source_availability_incomplete",
            "platform_policy_boundary_no_go",
            "pilot_skill_coverage_incomplete",
            "paired_execution_missing",
            "human_review_pending",
            "gate_decision_pending",
        ):
            self.assertIn(code, s2_blockers)
        self.assertIn(
            "Confirm the YouTube applicant organization's legal name",
            scales["S2"]["next_gate"],
        )
        self.assertEqual(scales["S4"]["facts"]["pilot_route_row_count"], 0)
        self.assertEqual(scales["S5"]["status"], "partial")
        self.assertIn(
            "src/backend/app/services/contextual_routing.py",
            scales["S5"]["facts"]["runtime_registry_consumers"],
        )
        self.assertIn(
            "src/backend/app/services/skill_runner.py",
            scales["S5"]["facts"]["runtime_registry_execution_enforcers"],
        )
        self.assertNotIn(
            "registry_not_enforced_at_runtime",
            {blocker["code"] for blocker in scales["S5"]["blockers"]},
        )
        self.assertEqual(scales["S6"]["status"], "not_evaluated")
        for result in scales.values():
            self.assertIn(result["status"], scale_eval.STATUS_VALUES)
            self.assertIn(result["evidence_grade"], scale_eval.EVIDENCE_GRADES)

    def test_source_digest_mismatch_is_detected(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            source = root / "source.txt"
            source.write_text("first", encoding="utf-8")
            expected = scale_eval.sha256_file(source)
            self.assertEqual(
                scale_eval.source_digest_mismatches(
                    root,
                    {"source.txt": expected},
                ),
                [],
            )
            source.write_text("second", encoding="utf-8")
            self.assertEqual(
                scale_eval.source_digest_mismatches(
                    root,
                    {"source.txt": expected},
                )[0]["path"],
                "source.txt",
            )

    def test_eval_report_threshold_contradiction_is_detected(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            report = Path(temp_dir) / "eval.yaml"
            report.write_text(
                """
eval_info:
  skill_name: fixture-skill
scores:
  overall: 88
  threshold_check:
    target: 85
    passed: false
""",
                encoding="utf-8",
            )
            self.assertIn(
                "threshold_result_contradiction",
                scale_eval.eval_report_issues(report, "fixture-skill"),
            )


class VocExecutionQualityTests(unittest.TestCase):
    def test_repository_fixture_comparison_is_deterministic_and_no_network(self) -> None:
        result = execution_eval.evaluate_repository(PROJECT_ROOT)
        self.assertEqual(result["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertEqual(result["case_count"], 4)
        self.assertEqual(result["network_calls"], 0)
        self.assertEqual(result["provider_calls"], 0)
        self.assertEqual(result["no_skill"]["task_success_rate"], 0.0)
        self.assertEqual(result["single_skill"]["task_success_rate"], 1.0)
        self.assertEqual(result["single_skill"]["schema_valid_rate"], 1.0)
        self.assertEqual(
            set(result["field_validated_skills"]),
            {
                "cbec-customer-voice-analyzer",
                "da-social-sentiment-tracker",
                "da-voc-sentiment-analyzer",
                "voc-single-post-intelligence-mining",
            },
        )

    def test_repository_execution_reports_match_generator(self) -> None:
        mismatches = execution_eval.report_mismatches(PROJECT_ROOT)
        self.assertEqual(mismatches, [])


class VocExecutionReviewGateTests(unittest.TestCase):
    def sync_authorization_packet_receipt(
        self,
        manifest: dict[str, Any],
        temp_dir: str,
    ) -> None:
        required_input = manifest["planned_case_intakes"][0]["required_input"]
        route_record = required_input["acquisition_route_decision"]
        packet_record = required_input["authorization_packet_preparation"]
        packet_preparation = copy.deepcopy(
            execution_review.load_yaml(PROJECT_ROOT / packet_record["artifact"])
        )
        packet_preparation["evidence_input"]["acquisition_route_decision"].update(
            {
                "artifact": route_record["artifact"],
                "artifact_sha256": route_record["artifact_sha256"],
                "evidence_grade": route_record["evidence_grade"],
                "checked_on": route_record["checked_on"],
                "decision": route_record["decision"],
            }
        )
        packet_path = Path(temp_dir) / "authorization-packets.yaml"
        packet_path.write_text(
            execution_review.yaml.safe_dump(
                packet_preparation, allow_unicode=True, sort_keys=False
            ),
            encoding="utf-8",
        )
        packet_record["artifact"] = str(packet_path.relative_to(PROJECT_ROOT))
        packet_record["artifact_sha256"] = execution_review.sha256_file(
            packet_path
        )

    def evaluate_with_platform_inventory_mutation(
        self, mutate: Any, manifest_mutate: Any | None = None
    ) -> dict[str, Any]:
        manifest = execution_review.load_yaml(
            PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
        )
        manifest = copy.deepcopy(manifest)
        inventory_record = manifest["planned_case_intakes"][0]["required_input"][
            "platform_source_allowlist"
        ]
        source_path = PROJECT_ROOT / inventory_record["inventory"]
        inventory = copy.deepcopy(execution_review.load_yaml(source_path))
        mutate(inventory)
        if manifest_mutate is not None:
            manifest_mutate(manifest, inventory_record)
        benchmark_dir = PROJECT_ROOT / "layout" / "benchmarks"
        with tempfile.TemporaryDirectory(
            prefix="voc-source-inventory-", dir=benchmark_dir
        ) as temp_dir:
            candidate_path = Path(temp_dir) / "inventory.yaml"
            candidate_path.write_text(
                execution_review.yaml.safe_dump(
                    inventory, allow_unicode=True, sort_keys=False
                ),
                encoding="utf-8",
            )
            inventory_record["inventory"] = str(
                candidate_path.relative_to(PROJECT_ROOT)
            )
            inventory_record["inventory_sha256"] = execution_review.sha256_file(
                candidate_path
            )
            policy_record = manifest["planned_case_intakes"][0]["required_input"][
                "platform_policy_boundary_review"
            ]
            policy = copy.deepcopy(
                execution_review.load_yaml(PROJECT_ROOT / policy_record["artifact"])
            )
            policy["subject"]["source_inventory"] = inventory_record["inventory"]
            policy["subject"]["source_inventory_sha256"] = inventory_record[
                "inventory_sha256"
            ]
            policy_path = Path(temp_dir) / "policy-boundary.yaml"
            policy_path.write_text(
                execution_review.yaml.safe_dump(
                    policy, allow_unicode=True, sort_keys=False
                ),
                encoding="utf-8",
            )
            policy_record["artifact"] = str(policy_path.relative_to(PROJECT_ROOT))
            policy_record["artifact_sha256"] = execution_review.sha256_file(
                policy_path
            )
            route_record = manifest["planned_case_intakes"][0]["required_input"][
                "acquisition_route_decision"
            ]
            route_decision = copy.deepcopy(
                execution_review.load_yaml(PROJECT_ROOT / route_record["artifact"])
            )
            route_decision["evidence_inputs"]["source_inventory"].update(
                {
                    "artifact": inventory_record["inventory"],
                    "artifact_sha256": inventory_record["inventory_sha256"],
                }
            )
            route_decision["evidence_inputs"]["platform_policy_boundary"].update(
                {
                    "artifact": policy_record["artifact"],
                    "artifact_sha256": policy_record["artifact_sha256"],
                }
            )
            route_path = Path(temp_dir) / "acquisition-route.yaml"
            route_path.write_text(
                execution_review.yaml.safe_dump(
                    route_decision, allow_unicode=True, sort_keys=False
                ),
                encoding="utf-8",
            )
            route_record["artifact"] = str(route_path.relative_to(PROJECT_ROOT))
            route_record["artifact_sha256"] = execution_review.sha256_file(
                route_path
            )
            self.sync_authorization_packet_receipt(manifest, temp_dir)
            return execution_review.evaluate_review_readiness(
                PROJECT_ROOT, manifest
            )

    def evaluate_with_platform_policy_mutation(self, mutate: Any) -> dict[str, Any]:
        manifest = copy.deepcopy(
            execution_review.load_yaml(
                PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
            )
        )
        policy_record = manifest["planned_case_intakes"][0]["required_input"][
            "platform_policy_boundary_review"
        ]
        policy = copy.deepcopy(
            execution_review.load_yaml(PROJECT_ROOT / policy_record["artifact"])
        )
        mutate(policy)
        benchmark_dir = PROJECT_ROOT / "layout" / "benchmarks"
        with tempfile.TemporaryDirectory(
            prefix="voc-platform-policy-", dir=benchmark_dir
        ) as temp_dir:
            candidate_path = Path(temp_dir) / "policy-boundary.yaml"
            candidate_path.write_text(
                execution_review.yaml.safe_dump(
                    policy, allow_unicode=True, sort_keys=False
                ),
                encoding="utf-8",
            )
            policy_record["artifact"] = str(
                candidate_path.relative_to(PROJECT_ROOT)
            )
            policy_record["artifact_sha256"] = execution_review.sha256_file(
                candidate_path
            )
            route_record = manifest["planned_case_intakes"][0]["required_input"][
                "acquisition_route_decision"
            ]
            route_decision = copy.deepcopy(
                execution_review.load_yaml(PROJECT_ROOT / route_record["artifact"])
            )
            route_decision["evidence_inputs"]["platform_policy_boundary"].update(
                {
                    "artifact": policy_record["artifact"],
                    "artifact_sha256": policy_record["artifact_sha256"],
                }
            )
            route_path = Path(temp_dir) / "acquisition-route.yaml"
            route_path.write_text(
                execution_review.yaml.safe_dump(
                    route_decision, allow_unicode=True, sort_keys=False
                ),
                encoding="utf-8",
            )
            route_record["artifact"] = str(route_path.relative_to(PROJECT_ROOT))
            route_record["artifact_sha256"] = execution_review.sha256_file(
                route_path
            )
            self.sync_authorization_packet_receipt(manifest, temp_dir)
            return execution_review.evaluate_review_readiness(
                PROJECT_ROOT, manifest
            )

    def evaluate_with_acquisition_route_mutation(
        self, mutate: Any
    ) -> dict[str, Any]:
        manifest = copy.deepcopy(
            execution_review.load_yaml(
                PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
            )
        )
        route_record = manifest["planned_case_intakes"][0]["required_input"][
            "acquisition_route_decision"
        ]
        route_decision = copy.deepcopy(
            execution_review.load_yaml(PROJECT_ROOT / route_record["artifact"])
        )
        mutate(route_decision)
        benchmark_dir = PROJECT_ROOT / "layout" / "benchmarks"
        with tempfile.TemporaryDirectory(
            prefix="voc-acquisition-route-", dir=benchmark_dir
        ) as temp_dir:
            candidate_path = Path(temp_dir) / "acquisition-route.yaml"
            candidate_path.write_text(
                execution_review.yaml.safe_dump(
                    route_decision, allow_unicode=True, sort_keys=False
                ),
                encoding="utf-8",
            )
            route_record["artifact"] = str(
                candidate_path.relative_to(PROJECT_ROOT)
            )
            route_record["artifact_sha256"] = execution_review.sha256_file(
                candidate_path
            )
            self.sync_authorization_packet_receipt(manifest, temp_dir)
            return execution_review.evaluate_review_readiness(
                PROJECT_ROOT, manifest
            )

    def evaluate_with_authorization_packet_mutation(
        self, mutate: Any
    ) -> dict[str, Any]:
        manifest = copy.deepcopy(
            execution_review.load_yaml(
                PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
            )
        )
        packet_record = manifest["planned_case_intakes"][0]["required_input"][
            "authorization_packet_preparation"
        ]
        packet_preparation = copy.deepcopy(
            execution_review.load_yaml(PROJECT_ROOT / packet_record["artifact"])
        )
        mutate(packet_preparation)
        benchmark_dir = PROJECT_ROOT / "layout" / "benchmarks"
        with tempfile.TemporaryDirectory(
            prefix="voc-authorization-packets-", dir=benchmark_dir
        ) as temp_dir:
            candidate_path = Path(temp_dir) / "authorization-packets.yaml"
            candidate_path.write_text(
                execution_review.yaml.safe_dump(
                    packet_preparation, allow_unicode=True, sort_keys=False
                ),
                encoding="utf-8",
            )
            packet_record["artifact"] = str(
                candidate_path.relative_to(PROJECT_ROOT)
            )
            packet_record["artifact_sha256"] = execution_review.sha256_file(
                candidate_path
            )
            return execution_review.evaluate_review_readiness(
                PROJECT_ROOT, manifest
            )

    def test_repository_real_input_intake_remains_fail_closed(self) -> None:
        result = execution_review.evaluate_review_readiness(PROJECT_ROOT)
        self.assertEqual(result["evidence_grade"], "L1-user-provided-or-readonly")
        self.assertEqual(result["reviewed_real_input_cases"], 1)
        self.assertEqual(
            result["planned_case_intakes"],
            [
                {
                    "skill": "cbec-customer-voice-analyzer",
                    "status": "awaiting_reviewed_real_input",
                    "direction": "cross_platform_competitor_purchase_journey",
                    "evidence_grade": "LO-S-synthetic",
                    "source_scope_status": "approved",
                    "source_scope": {
                        "access_mode": "public_readonly",
                        "channels": [
                            "ecommerce_reviews_and_qa",
                            "community_comparison_discussions",
                            "video_and_social_comments",
                        ],
                        "content_policy": {
                            "deidentified_text_only": True,
                            "collect_account_identifiers": False,
                            "collect_pii": False,
                            "authenticated_or_private_content_allowed": False,
                        },
                        "required_provenance_fields": [
                            "source_url",
                            "collected_on",
                            "brand",
                            "model",
                        ],
                    },
                    "sampling_quota_status": "approved",
                    "sampling_quota": {
                        "record_unit": "deidentified_text_record",
                        "brands": ["Momcozy", "Elvie", "Willow", "Medela"],
                        "channels": [
                            "ecommerce_reviews_and_qa",
                            "community_comparison_discussions",
                            "video_and_social_comments",
                        ],
                        "records_per_brand_channel": 10,
                        "cell_count": 12,
                        "target_record_count": 120,
                        "max_record_count": 120,
                        "use_scope": "s2_qualitative_execution_evaluation_only",
                        "statistical_representativeness": False,
                        "prohibited_inferences": [
                            "market_share",
                            "issue_prevalence",
                        ],
                    },
                    "focal_brand": "Momcozy",
                    "product_category": "breast_pumps",
                    "comparison_scope_status": "approved",
                    "comparison_brands": ["Elvie", "Willow", "Medela"],
                    "matching_policy_status": "approved",
                    "representative_models_per_brand": {"min": 1, "max": 2},
                    "product_form_scope_status": "approved",
                    "product_form": {
                        "code": "single-hub-tubing-connected-double-hands-free-electric-pump",
                        "display_name_zh": "单主机/Hub + 软管连接 + 双侧内衣内集奶杯的免手扶电动吸奶器",
                        "required_attributes": {
                            "single_motor_or_hub": True,
                            "tubing_connected": True,
                            "collection_cup_count": 2,
                            "in_bra_collection_cups": True,
                            "hands_free": True,
                            "electric": True,
                        },
                        "allowed_variation_dimensions": [
                            "motor_or_hub_placement"
                        ],
                    },
                    "price_band_scope_status": "approved",
                    "price_band": {
                        "currency": "USD",
                        "min": 190.0,
                        "max": 280.0,
                        "market": "US",
                        "kit_scope": "base_double_pump_kit",
                        "basis": "brand_list_price_or_msrp",
                        "tax_basis": "pre_tax",
                        "excluded_price_types": [
                            "temporary_promotions",
                            "insurance_pricing",
                            "bundles",
                        ],
                    },
                    "model_scope_status": "approved",
                    "models_by_brand": {
                        "Momcozy": ["V2 Pro"],
                        "Elvie": ["Elvie Stride"],
                        "Willow": ["Willow Sync"],
                        "Medela": ["Pump In Style Hands-free"],
                    },
                    "platform_source_allowlist_status": "approved",
                    "platform_source_allowlist_ready": False,
                    "platform_source_allowlist": {
                        "status": "approved",
                        "inventory": "layout/benchmarks/voc-cbec-platform-source-availability-20260822.yaml",
                        "inventory_sha256": "86b8cb8d7db50a166ec5ccc1a8b8b10f25567b8b8fb1995b54730d244fb8b552",
                        "evidence_grade": "L1-public-metadata-readonly",
                        "checked_on": "2026-08-22",
                        "availability_status": "partial",
                        "decision": "partial_no_go",
                        "source_count": 24,
                        "cell_count": 12,
                        "roles_per_cell": ["primary", "backup"],
                        "use_counts": {
                            "public_readonly_candidate": 22,
                            "manual_only_candidate": 2,
                            "reference_only": 0,
                        },
                        "sample_quota_status": "unverified",
                        "public_readonly_candidates": [
                            "Momcozy product reviews and Q&A",
                            "Elvie product reviews and Q&A",
                            "Target product reviews and Q&A",
                            "Best Buy product reviews",
                            "Pumping Essentials Willow Sync product metadata and review-signal surface",
                            "Reddit public search and discussion pages",
                            "YouTube public video comment surfaces without age or login gates",
                        ],
                        "manual_only_candidates": [
                            "Walmart product review pages that show a Robot or human challenge"
                        ],
                        "reference_only_sources": [],
                        "willow_backup_adoption": {
                            "status": "approved",
                            "decision": "allowed_with_label",
                            "approved_by": "requesting-user",
                            "approved_on": "2026-08-22",
                            "source_id": "ecommerce-willow-sync-backup",
                            "platform": "Pumping Essentials",
                            "source_url": "https://pumpingessentials.com/willow-sync-wearable-breast-pump",
                            "access_scope": "metadata_only",
                            "automated_collection_authorized": False,
                            "sample_body_collection_authorized": False,
                            "ready_for_sampling": False,
                        },
                        "blockers": [
                            "pumping_essentials_collection_rights_missing",
                            "walmart_challenge_prohibits_automation",
                            "filtered_sample_quota_unverified",
                            "platform_policy_boundary_verified_no_authorized_route",
                        ],
                        "automated_collection_authorized": False,
                        "sample_body_collection_authorized": False,
                        "ready_for_sampling": False,
                    },
                    "platform_policy_boundary_status": "completed",
                    "platform_policy_boundary_ready": False,
                    "platform_policy_boundary": {
                        "status": "completed",
                        "artifact": "layout/benchmarks/voc-cbec-platform-policy-boundaries-20260822.yaml",
                        "artifact_sha256": "c3a1f5f3778b1bc6c589ea6b7f6a286903375a6bd458ee76cb2a57ee33cf81e6",
                        "evidence_grade": "L1-official-policy-readonly",
                        "checked_on": "2026-08-22",
                        "decision": "verified_no_go",
                        "platform_profile_count": 9,
                        "agent_executable_profile_count": 0,
                        "conditional_api_candidate_profile_count": 3,
                        "body_sampling_ready_profile_count": 0,
                        "robots_status": "partial",
                        "willow_backup_status": "approved_metadata_only_no_collection_rights",
                        "willow_backup_candidate": {
                            "platform": "Pumping Essentials",
                            "url": "https://pumpingessentials.com/willow-sync-wearable-breast-pump",
                            "review_signal_count": 68,
                            "raw_pool_status": "likely_sufficient_for_ten_candidates",
                            "filtered_quota_status": "unverified",
                            "adoption_status": "approved_metadata_only",
                        },
                        "blockers": [
                            "all_web_automation_prohibited_or_not_authorized",
                            "no_platform_comment_body_route_authorized",
                            "reddit_commercial_api_permission_missing",
                            "youtube_api_credentials_compliance_and_analytics_amendment_missing",
                            "best_buy_api_competitor_use_not_authorized",
                            "pumping_essentials_collection_rights_missing",
                            "filtered_sample_quota_unverified",
                            "sampling_protocol_not_approved",
                        ],
                        "automated_collection_authorized": False,
                        "sample_body_collection_authorized": False,
                        "ready_for_sampling": False,
                    },
                    "acquisition_route_decision_status": "completed",
                    "acquisition_route_decision_ready": True,
                    "acquisition_route_decision": expected_acquisition_route_decision(),
                    "authorization_packet_preparation_status": "completed",
                    "authorization_packet_preparation_ready": True,
                    "authorization_packet_preparation": expected_authorization_packet_preparation(),
                }
            ],
        )
        self.assertIn("cbec-customer-voice-analyzer", result["uncovered_skills"])
        self.assertFalse(result["platform_source_allowlists_ready"])
        self.assertFalse(result["platform_policy_boundaries_ready"])
        self.assertTrue(result["acquisition_route_decisions_ready"])
        self.assertTrue(result["authorization_packet_preparations_ready"])
        self.assertTrue(result["authorization_packet_content_approvals_ready"])
        self.assertTrue(result["youtube_applicant_entity_type_confirmations_ready"])
        self.assertTrue(
            result["youtube_applicant_country_or_region_confirmations_ready"]
        )
        self.assertFalse(result["ready_for_execution"])
        self.assertFalse(result["ready_for_gate"])
        self.assertEqual(
            {item["code"] for item in result["blockers"]},
            {
                "sample_plan_incomplete",
                "acceptance_criteria_unapproved",
                "prompt_contract_unapproved",
                "provider_authorization_missing",
                "platform_source_availability_incomplete",
                "platform_policy_boundary_no_go",
                "pilot_skill_coverage_incomplete",
                "paired_execution_missing",
                "human_review_pending",
                "gate_decision_pending",
            },
        )

    def test_review_source_digest_mismatch_is_rejected(self) -> None:
        manifest = execution_review.load_yaml(
            PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
        )
        manifest = copy.deepcopy(manifest)
        manifest["cases"][0]["source"]["benchmark_sha256"] = "0" * 64
        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "source benchmark digest mismatch",
        ):
            execution_review.evaluate_review_readiness(PROJECT_ROOT, manifest)

    def test_platform_source_inventory_digest_mismatch_is_rejected(self) -> None:
        manifest = execution_review.load_yaml(
            PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
        )
        manifest = copy.deepcopy(manifest)
        manifest["planned_case_intakes"][0]["required_input"][
            "platform_source_allowlist"
        ]["inventory_sha256"] = "0" * 64
        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "inventory_sha256 is stale",
        ):
            execution_review.evaluate_review_readiness(PROJECT_ROOT, manifest)

    def test_platform_source_inventory_requires_primary_and_backup_per_cell(self) -> None:
        def remove_backup(inventory: dict[str, Any]) -> None:
            inventory["sources"].pop()

        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "one primary and one backup per approved cell",
        ):
            self.evaluate_with_platform_inventory_mutation(remove_backup)

    def test_platform_source_inventory_rejects_raw_comment_fields(self) -> None:
        def add_raw_body(inventory: dict[str, Any]) -> None:
            inventory["sources"][0]["body"] = "must not be persisted"

        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "contains prohibited persisted field: body",
        ):
            self.evaluate_with_platform_inventory_mutation(add_raw_body)

    def test_platform_source_inventory_preserves_manual_challenge_boundary(self) -> None:
        def promote_challenged_source(inventory: dict[str, Any]) -> None:
            challenged = next(
                source
                for source in inventory["sources"]
                if source["access_class"] == "manual_browser_only"
            )
            challenged["proposed_use"] = "public_readonly_candidate"

        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "not eligible for a public-readonly candidate",
        ):
            self.evaluate_with_platform_inventory_mutation(
                promote_challenged_source
            )

    def test_platform_allowlist_cannot_authorize_collection(self) -> None:
        manifest = execution_review.load_yaml(
            PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
        )
        manifest = copy.deepcopy(manifest)
        manifest["planned_case_intakes"][0]["required_input"][
            "platform_source_allowlist"
        ]["sample_body_collection_authorized"] = True
        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "sample_body_collection_authorized must remain false",
        ):
            execution_review.evaluate_review_readiness(PROJECT_ROOT, manifest)

    def test_platform_policy_digest_mismatch_is_rejected(self) -> None:
        manifest = copy.deepcopy(
            execution_review.load_yaml(
                PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
            )
        )
        manifest["planned_case_intakes"][0]["required_input"][
            "platform_policy_boundary_review"
        ]["artifact_sha256"] = "0" * 64
        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "artifact_sha256 is stale",
        ):
            execution_review.evaluate_review_readiness(PROJECT_ROOT, manifest)

    def test_acquisition_route_digest_mismatch_is_rejected(self) -> None:
        manifest = copy.deepcopy(
            execution_review.load_yaml(
                PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
            )
        )
        manifest["planned_case_intakes"][0]["required_input"][
            "acquisition_route_decision"
        ]["artifact_sha256"] = "0" * 64
        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "artifact_sha256 is stale",
        ):
            execution_review.evaluate_review_readiness(PROJECT_ROOT, manifest)

    def test_authorization_packet_preparation_digest_mismatch_is_rejected(self) -> None:
        manifest = copy.deepcopy(
            execution_review.load_yaml(
                PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
            )
        )
        manifest["planned_case_intakes"][0]["required_input"][
            "authorization_packet_preparation"
        ]["artifact_sha256"] = "0" * 64
        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "artifact_sha256 is stale",
        ):
            execution_review.evaluate_review_readiness(PROJECT_ROOT, manifest)

    def test_requester_content_approval_cannot_authorize_external_submission(self) -> None:
        def authorize_submission(packet_preparation: dict[str, Any]) -> None:
            packet_preparation["authorization"][
                "external_submission_authorized"
            ] = True

        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "authorization must preserve country-or-region-only local approval",
        ):
            self.evaluate_with_authorization_packet_mutation(authorize_submission)

    def test_requester_content_approval_cannot_claim_formal_business_approval(self) -> None:
        def claim_formal_approval(packet_preparation: dict[str, Any]) -> None:
            packet_preparation["authorization"][
                "formal_business_approval_recorded"
            ] = True

        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "authorization must preserve country-or-region-only local approval",
        ):
            self.evaluate_with_authorization_packet_mutation(claim_formal_approval)

    def test_applicant_country_gate_cannot_record_identity_name(self) -> None:
        def record_identity_name(packet_preparation: dict[str, Any]) -> None:
            packet_preparation["local_prerequisite_capture"][
                "identity_name_recorded"
            ] = True

        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "local_prerequisite_capture must contain only the confirmed YouTube applicant country or region",
        ):
            self.evaluate_with_authorization_packet_mutation(record_identity_name)

    def test_applicant_country_gate_cannot_change_confirmed_value(self) -> None:
        def change_country(packet_preparation: dict[str, Any]) -> None:
            packet_preparation["local_prerequisite_capture"]["value"] = "Canada"

        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "local_prerequisite_capture must contain only the confirmed YouTube applicant country or region",
        ):
            self.evaluate_with_authorization_packet_mutation(change_country)

    def test_authorization_packet_markdown_digest_mismatch_is_rejected(self) -> None:
        def make_packet_digest_stale(packet_preparation: dict[str, Any]) -> None:
            packet_preparation["packets"][0]["artifact_sha256"] = "0" * 64

        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "artifact_sha256 is stale",
        ):
            self.evaluate_with_authorization_packet_mutation(
                make_packet_digest_stale
            )

    def test_strategy_approval_cannot_authorize_external_submission(self) -> None:
        def authorize_external_submission(route: dict[str, Any]) -> None:
            route["route_strategy"]["external_submission_authorized"] = True

        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "route strategy approval scope or no-external-action boundary is invalid",
        ):
            self.evaluate_with_acquisition_route_mutation(authorize_external_submission)

    def test_acquisition_route_cannot_enable_collection(self) -> None:
        def enable_route(route: dict[str, Any]) -> None:
            route["routes"][0]["current_agent_execution"] = "allowed"

        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "cannot claim permission, execution, or sampling readiness",
        ):
            self.evaluate_with_acquisition_route_mutation(enable_route)

    def test_acquisition_route_rejects_persisted_comment_body(self) -> None:
        def add_comment_body(route: dict[str, Any]) -> None:
            route["routes"][0]["comment_body"] = "must not be persisted"

        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "contains prohibited persisted field: comment_body",
        ):
            self.evaluate_with_acquisition_route_mutation(add_comment_body)

    def test_platform_policy_cannot_promote_agent_web_execution(self) -> None:
        def authorize_web_collection(policy: dict[str, Any]) -> None:
            policy["platform_profiles"][0]["access_matrix"][
                "current_agent_execution"
            ] = "allowed"

        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "cannot be Agent-executable",
        ):
            self.evaluate_with_platform_policy_mutation(authorize_web_collection)

    def test_willow_backup_metadata_adoption_cannot_authorize_collection(self) -> None:
        def expand_metadata_approval(policy: dict[str, Any]) -> None:
            policy["willow_backup_search"]["selected_candidate"][
                "sample_body_collection_authorized"
            ] = True

        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "Willow backup metadata-only adoption was over-promoted",
        ):
            self.evaluate_with_platform_policy_mutation(expand_metadata_approval)

    def test_platform_policy_rejects_persisted_comment_body(self) -> None:
        def add_comment_body(policy: dict[str, Any]) -> None:
            policy["willow_backup_search"]["selected_candidate"][
                "comment_body"
            ] = "must not be persisted"

        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "contains prohibited persisted field: comment_body",
        ):
            self.evaluate_with_platform_policy_mutation(add_comment_body)

    def test_approved_partial_allowlist_remains_not_ready_for_sampling(self) -> None:
        def approve_partial_inventory(inventory: dict[str, Any]) -> None:
            inventory["status"] = "approved"
            inventory["proposed_allowlist"]["status"] = "approved"
            inventory["proposed_allowlist"]["approved_by"] = "requesting-user"
            inventory["proposed_allowlist"]["approved_on"] = "2026-08-22"

        def approve_manifest(
            manifest: dict[str, Any], inventory_record: dict[str, Any]
        ) -> None:
            inventory_record["status"] = "approved"
            inventory_record["approved_by"] = "requesting-user"
            inventory_record["approved_on"] = "2026-08-22"

        result = self.evaluate_with_platform_inventory_mutation(
            approve_partial_inventory, approve_manifest
        )
        self.assertFalse(result["platform_source_allowlists_ready"])
        blocker_codes = {item["code"] for item in result["blockers"]}
        self.assertIn("platform_source_availability_incomplete", blocker_codes)
        self.assertNotIn("platform_source_allowlist_unapproved", blocker_codes)

    def test_planned_intake_cannot_claim_real_evidence(self) -> None:
        manifest = execution_review.load_yaml(
            PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
        )
        manifest = copy.deepcopy(manifest)
        manifest["planned_case_intakes"][0]["evidence_grade"] = (
            "L1-user-provided-or-readonly"
        )
        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "evidence_grade must remain LO-S-synthetic",
        ):
            execution_review.evaluate_review_readiness(PROJECT_ROOT, manifest)

    def test_approved_source_scope_rejects_unknown_channel(self) -> None:
        manifest = execution_review.load_yaml(
            PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
        )
        manifest = copy.deepcopy(manifest)
        manifest["planned_case_intakes"][0]["required_input"]["source_scope"][
            "channels"
        ].append("authenticated_private_group")
        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "approved public source allowlist",
        ):
            execution_review.evaluate_review_readiness(PROJECT_ROOT, manifest)

    def test_approved_source_scope_preserves_privacy_controls(self) -> None:
        manifest = execution_review.load_yaml(
            PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
        )
        manifest = copy.deepcopy(manifest)
        manifest["planned_case_intakes"][0]["required_input"]["source_scope"][
            "content_policy"
        ]["collect_pii"] = True
        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "approved privacy controls",
        ):
            execution_review.evaluate_review_readiness(PROJECT_ROOT, manifest)

    def test_approved_source_scope_requires_traceability_fields(self) -> None:
        manifest = execution_review.load_yaml(
            PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
        )
        manifest = copy.deepcopy(manifest)
        manifest["planned_case_intakes"][0]["required_input"]["source_scope"][
            "required_provenance_fields"
        ].remove("source_url")
        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "URL/date/brand/model traceability",
        ):
            execution_review.evaluate_review_readiness(PROJECT_ROOT, manifest)

    def test_sampling_quota_must_cover_every_approved_brand(self) -> None:
        manifest = execution_review.load_yaml(
            PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
        )
        manifest = copy.deepcopy(manifest)
        manifest["planned_case_intakes"][0]["required_input"]["sampling_quota"][
            "brands"
        ][0] = "Unapproved brand"
        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "must cover every approved brand",
        ):
            execution_review.evaluate_review_readiness(PROJECT_ROOT, manifest)

    def test_sampling_quota_must_use_approved_source_channels(self) -> None:
        manifest = execution_review.load_yaml(
            PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
        )
        manifest = copy.deepcopy(manifest)
        manifest["planned_case_intakes"][0]["required_input"]["sampling_quota"][
            "channels"
        ][2] = "unapproved_channel"
        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "must match the approved source channels",
        ):
            execution_review.evaluate_review_readiness(PROJECT_ROOT, manifest)

    def test_sampling_quota_preserves_approved_balance_and_cap(self) -> None:
        manifest = execution_review.load_yaml(
            PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
        )
        manifest = copy.deepcopy(manifest)
        manifest["planned_case_intakes"][0]["required_input"]["sampling_quota"][
            "records_per_brand_channel"
        ] = 9
        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "4x3x10=120 balance and cap",
        ):
            execution_review.evaluate_review_readiness(PROJECT_ROOT, manifest)

    def test_sampling_quota_rejects_statistical_claims(self) -> None:
        cases = (
            (
                "statistical_representativeness",
                True,
                "qualitative and non-representative",
            ),
            (
                "prohibited_inferences",
                ["market_share"],
                "must block market-share and issue-prevalence claims",
            ),
        )
        for field, value, expected_error in cases:
            with self.subTest(field=field):
                manifest = execution_review.load_yaml(
                    PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
                )
                manifest = copy.deepcopy(manifest)
                manifest["planned_case_intakes"][0]["required_input"][
                    "sampling_quota"
                ][field] = value
                with self.assertRaisesRegex(
                    execution_review.ReviewValidationError,
                    expected_error,
                ):
                    execution_review.evaluate_review_readiness(
                        PROJECT_ROOT, manifest
                    )

    def test_pending_comparison_scope_cannot_list_unapproved_brands(self) -> None:
        manifest = execution_review.load_yaml(
            PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
        )
        manifest = copy.deepcopy(manifest)
        manifest["planned_case_intakes"][0]["subject"]["comparison_scope"][
            "status"
        ] = "pending"
        manifest["planned_case_intakes"][0]["subject"]["comparison_scope"][
            "brands"
        ] = ["Unapproved competitor"]
        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "cannot list brands before approval",
        ):
            execution_review.evaluate_review_readiness(PROJECT_ROOT, manifest)

    def test_pending_model_scope_cannot_list_unapproved_models(self) -> None:
        manifest = execution_review.load_yaml(
            PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
        )
        manifest = copy.deepcopy(manifest)
        manifest["planned_case_intakes"][0]["subject"]["model_scope"][
            "status"
        ] = "pending"
        manifest["planned_case_intakes"][0]["subject"]["model_scope"][
            "models_by_brand"
        ] = {"Momcozy": ["Unapproved model"]}
        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "cannot list models before approval",
        ):
            execution_review.evaluate_review_readiness(PROJECT_ROOT, manifest)

    def test_approved_model_scope_must_cover_every_approved_brand(self) -> None:
        manifest = execution_review.load_yaml(
            PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
        )
        manifest = copy.deepcopy(manifest)
        del manifest["planned_case_intakes"][0]["subject"]["model_scope"][
            "models_by_brand"
        ]["Medela"]
        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "must cover every approved brand",
        ):
            execution_review.evaluate_review_readiness(PROJECT_ROOT, manifest)

    def test_approved_model_scope_enforces_per_brand_limit(self) -> None:
        manifest = execution_review.load_yaml(
            PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
        )
        manifest = copy.deepcopy(manifest)
        manifest["planned_case_intakes"][0]["subject"]["model_scope"][
            "models_by_brand"
        ]["Momcozy"] = ["V2 Pro", "Model B", "Model C"]
        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "models_by_brand.Momcozy is invalid",
        ):
            execution_review.evaluate_review_readiness(PROJECT_ROOT, manifest)

    def test_pending_price_band_cannot_contain_unapproved_values(self) -> None:
        manifest = execution_review.load_yaml(
            PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
        )
        manifest = copy.deepcopy(manifest)
        manifest["planned_case_intakes"][0]["subject"]["price_band_scope"][
            "status"
        ] = "pending"
        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "cannot contain values before approval",
        ):
            execution_review.evaluate_review_readiness(PROJECT_ROOT, manifest)

    def test_approved_price_band_must_preserve_exclusion_policy(self) -> None:
        manifest = execution_review.load_yaml(
            PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
        )
        manifest = copy.deepcopy(manifest)
        manifest["planned_case_intakes"][0]["subject"]["price_band_scope"][
            "excluded_price_types"
        ] = ["temporary_promotions", "insurance_pricing"]
        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "excluded_price_types is invalid",
        ):
            execution_review.evaluate_review_readiness(PROJECT_ROOT, manifest)

    def test_approved_product_form_must_preserve_required_attributes(self) -> None:
        manifest = execution_review.load_yaml(
            PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
        )
        manifest = copy.deepcopy(manifest)
        manifest["planned_case_intakes"][0]["subject"]["product_form_scope"][
            "required_attributes"
        ]["tubing_connected"] = False
        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "must preserve the approved product-form attributes",
        ):
            execution_review.evaluate_review_readiness(PROJECT_ROOT, manifest)

    def test_model_scope_requires_approved_price_band(self) -> None:
        manifest = execution_review.load_yaml(
            PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
        )
        manifest = copy.deepcopy(manifest)
        manifest["planned_case_intakes"][0]["subject"]["price_band_scope"] = {
            "status": "pending",
            "currency": None,
            "min": None,
            "max": None,
            "market": None,
            "kit_scope": None,
            "basis": None,
            "tax_basis": None,
            "excluded_price_types": [],
        }
        manifest["planned_case_intakes"][0]["subject"]["model_scope"][
            "status"
        ] = "approved"
        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "requires an approved price band",
        ):
            execution_review.evaluate_review_readiness(PROJECT_ROOT, manifest)

    def test_completed_arm_requires_current_artifact(self) -> None:
        manifest = execution_review.load_yaml(
            PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
        )
        manifest = copy.deepcopy(manifest)
        manifest["cases"][0]["execution"]["arms"]["no_skill"]["status"] = (
            "completed"
        )
        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "output_artifact is required",
        ):
            execution_review.evaluate_review_readiness(PROJECT_ROOT, manifest)

    def test_approved_acceptance_criteria_require_owner_and_rules(self) -> None:
        manifest = execution_review.load_yaml(
            PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
        )
        manifest = copy.deepcopy(manifest)
        manifest["acceptance_criteria"]["status"] = "approved"
        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "acceptance_criteria.approved_by is required",
        ):
            execution_review.evaluate_review_readiness(PROJECT_ROOT, manifest)

    def test_complete_status_cannot_precede_evidence(self) -> None:
        manifest = execution_review.load_yaml(
            PROJECT_ROOT / execution_review.REVIEW_BENCHMARK_RELATIVE_PATH
        )
        manifest = copy.deepcopy(manifest)
        manifest["status"] = "complete"
        with self.assertRaisesRegex(
            execution_review.ReviewValidationError,
            "does not match derived status awaiting_authorization",
        ):
            execution_review.evaluate_review_readiness(PROJECT_ROOT, manifest)


if __name__ == "__main__":
    unittest.main()
