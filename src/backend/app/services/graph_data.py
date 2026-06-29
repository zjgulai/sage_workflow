from __future__ import annotations

import csv
from functools import cached_property

import yaml

from app.core.config import Settings
from app.schemas.models import GraphData, GraphNode, GraphEdge


class GraphDataService:
    def __init__(self, settings: Settings) -> None:
        self._settings = settings

    # ── Master index: map graph codes → skill names ──────────────────────

    @cached_property
    def _master_index(self) -> dict:
        if not self._settings.master_index_path.exists():
            return {}
        with self._settings.master_index_path.open(encoding="utf-8") as f:
            return yaml.safe_load(f) or {}

    @cached_property
    def _code_to_name(self) -> dict[str, str]:
        """Map graph codes (e.g. SAL, DAS) to skill names."""
        mapping: dict[str, str] = {}
        index = self._master_index
        for section_key in ("cbec_skills", "ecommerce_skills", "knowledge_engineering_skills"):
            section = index.get(section_key, {})
            for code_key, entry in section.items():
                code = entry.get("code", "")
                name = entry.get("name", "")
                if code and name:
                    mapping[code] = name
        return mapping

    @cached_property
    def _node_rows(self) -> list[dict]:
        """Parse graph-node-map.csv."""
        if not self._settings.graph_node_map_path.exists():
            return []
        with self._settings.graph_node_map_path.open(
            newline="", encoding="utf-8"
        ) as f:
            return list(csv.DictReader(f))

    @cached_property
    def _edge_rows(self) -> list[dict]:
        """Parse graph-edge-map-normalized.csv."""
        if not self._settings.graph_edge_map_path.exists():
            return []
        with self._settings.graph_edge_map_path.open(
            newline="", encoding="utf-8"
        ) as f:
            return list(csv.DictReader(f))

    # ── Main API ──────────────────────────────────────────────────────────

    def load_graph_data(self, domain: str | None = None) -> dict:
        """Return {nodes: [...], edges: [...]} structure."""
        return {
            "nodes": self._get_nodes(domain),
            "edges": self._get_edges(domain),
        }

    def _get_nodes(self, domain: str | None = None) -> list[dict]:
        """Build graph nodes, optionally filtered by graph name (which maps to domain)."""
        nodes: list[dict] = []
        degree: dict[str, dict] = {}  # name -> in/out counts

        # First pass: collect degrees from edges
        for row in self._edge_rows:
            source = row.get("from_skill", row.get("from", "")).strip()
            target = row.get("to_skill", row.get("to", "")).strip()
            if source not in degree:
                degree[source] = {"in": 0, "out": 0}
            if target not in degree:
                degree[target] = {"in": 0, "out": 0}
            degree[target]["in"] += 1
            degree[source]["out"] += 1

        # Second pass: build node objects from the node map
        seen = set()
        graph_filter = domain.casefold() if domain else None

        for row in self._node_rows:
            graph_name = row.get("graph", "").strip()
            code = row.get("code", "").strip()
            skill_name = row.get("skill", "").strip()
            role = row.get("role", "").strip()
            domain_label = row.get("domain", "").strip()
            complexity = row.get("complexity", "").strip()

            if not skill_name or skill_name in seen:
                continue

            if graph_filter and graph_filter not in graph_name.casefold():
                continue

            seen.add(skill_name)
            deg = degree.get(skill_name, {"in": 0, "out": 0})

            # Map the graph column to a domain name
            node_domain = self._graph_to_domain(graph_name)

            nodes.append({
                "id": skill_name,
                "name": skill_name,
                "domain": node_domain,
                "tech_type": domain_label,
                "complexity": complexity,
                "in_degree": deg["in"],
                "out_degree": deg["out"],
                "role": role,
            })

        return nodes

    def _get_edges(self, domain: str | None = None) -> list[dict]:
        """Build graph edges, optionally filtered by graph name."""
        edges: list[dict] = []
        graph_filter = domain.casefold() if domain else None

        for row in self._edge_rows:
            graph_name = row.get("graph", "").strip()
            source = row.get("from_skill", "").strip()
            target = row.get("to_skill", "").strip()
            dep_type = row.get("dep_type", "").strip()

            if not source or not target:
                continue

            if graph_filter and graph_filter not in graph_name.casefold():
                continue

            # Resolve via code-to-name mapping if the values are codes
            source_resolved = self._code_to_name.get(source, source)
            target_resolved = self._code_to_name.get(target, target)

            # Also try resolved columns if present
            from_resolved = row.get("from_resolved", "").strip()
            to_resolved = row.get("to_resolved", "").strip()
            if from_resolved:
                source_resolved = from_resolved
            if to_resolved:
                target_resolved = to_resolved

            # Determine rule_id from dep_type/note
            rule_id = row.get("rule_id", "")
            if not rule_id:
                rule_id = f"EDGE_{source}_{target}"

            edges.append({
                "source": source_resolved,
                "target": target_resolved,
                "dep_type": dep_type,
                "rule_id": rule_id,
            })

        return edges

    @staticmethod
    def _graph_to_domain(graph_name: str) -> str:
        """Map graph column to human-readable domain name."""
        mapping = {
            "CBEC_CROSS_BORDER": "跨境电商",
            "CBEC_SKILLS": "跨境电商",
            "ECOMMERCE_OPERATION": "开发工具",
            "KNOWLEDGE_ENGINEERING": "知识工程",
        }
        return mapping.get(graph_name, graph_name)
