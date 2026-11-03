from __future__ import annotations

import os
from functools import lru_cache
from pathlib import Path

from pydantic import BaseModel


def _default_repository_root() -> Path:
    return Path(__file__).resolve().parents[4]


class Settings(BaseModel):
    repository_root: Path = Path(
        os.environ.get("LUTE_SKILLS_ROOT", str(_default_repository_root()))
    )

    @property
    def skills_structure_path(self) -> Path:
        return self.repository_root / "layout" / "skills_structure.csv"

    @property
    def routing_rules_path(self) -> Path:
        return self.repository_root / "layout" / "routing_rules.yaml"

    @property
    def master_index_path(self) -> Path:
        return self.repository_root / "layout" / "skills_master_index.yaml"

    @property
    def graph_node_map_path(self) -> Path:
        return self.repository_root / "layout" / "graph-testing" / "graph-node-map.csv"

    @property
    def graph_edge_map_path(self) -> Path:
        return self.repository_root / "layout" / "graph-testing" / "graph-edge-map-normalized.csv"

    @property
    def skill_runtime_registry_path(self) -> Path:
        return self.repository_root / "layout" / "skill_runtime_registry.yaml"

    @property
    def discovery_contexts_path(self) -> Path:
        return self.repository_root / "layout" / "discovery_contexts.yaml"

    @property
    def database_url(self) -> str:
        return os.environ.get("DATABASE_URL", f"sqlite:///{self.repository_root}/data/lute_starlink.db")

    @property
    def is_postgres(self) -> bool:
        return self.database_url.startswith("postgresql")


@lru_cache(maxsize=1)
def get_settings() -> Settings:
    return Settings()
