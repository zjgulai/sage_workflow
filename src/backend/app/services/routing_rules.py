from __future__ import annotations

from typing import Any

import yaml

from app.core.config import Settings
from app.schemas.skill import ConflictCode, RouteRule, RoutingRulesResponse


ROUTE_GROUP_KEYS = ("cbec_routing", "ecommerce_routing", "ke_routing")
FileSignature = tuple[int, int]


class RoutingRulesService:
    def __init__(self, settings: Settings) -> None:
        self._settings = settings
        self._rules_cache: RoutingRulesResponse | None = None
        self._rules_cache_signature: FileSignature | None = None

    @property
    def rules_response(self) -> RoutingRulesResponse:
        signature = self._routing_rules_file_signature()
        if self._rules_cache is None or self._rules_cache_signature != signature:
            self._rules_cache = self._load_rules_response()
            self._rules_cache_signature = signature

        return self._rules_cache

    def _routing_rules_file_signature(self) -> FileSignature:
        try:
            stat_result = self._settings.routing_rules_path.stat()
        except FileNotFoundError as exc:
            raise FileNotFoundError(
                f"Missing routing rules YAML: {self._settings.routing_rules_path}"
            ) from exc

        return stat_result.st_mtime_ns, stat_result.st_size

    def _load_rules_response(self) -> RoutingRulesResponse:
        raw = yaml.safe_load(
            self._settings.routing_rules_path.read_text(encoding="utf-8")
        ) or {}
        rules = [
            self._row_to_rule(route_group, item)
            for route_group in ROUTE_GROUP_KEYS
            for item in raw.get(route_group, [])
        ]

        return RoutingRulesResponse(
            version=str(raw.get("version", "")),
            updated=str(raw.get("updated", "")),
            total=len(rules),
            conflict_codes=[
                ConflictCode(
                    code=str(item.get("code", "")),
                    description=str(item.get("description", "")),
                    arbitration=str(item.get("arbitration", "")),
                )
                for item in raw.get("conflict_codes", [])
            ],
            rules=rules,
        )

    def list_rules(self, route_group: str | None = None) -> RoutingRulesResponse:
        if route_group is None:
            return self.rules_response

        normalized_group = route_group.strip()
        rules = [
            rule for rule in self.rules_response.rules if rule.route_group == normalized_group
        ]
        return RoutingRulesResponse(
            version=self.rules_response.version,
            updated=self.rules_response.updated,
            total=len(rules),
            conflict_codes=self.rules_response.conflict_codes,
            rules=rules,
        )

    @staticmethod
    def _row_to_rule(route_group: str, item: dict[str, Any]) -> RouteRule:
        return RouteRule(
            rule_id=str(item.get("rule_id", "")),
            route_group=route_group,
            from_code=str(item.get("from", "")),
            to_code=str(item.get("to", "")),
            condition=str(item.get("condition", "")),
            threshold=float(item.get("threshold", 0.0)),
            priority=int(item.get("priority", 0)),
            fallback=str(item.get("fallback", "")),
            conflict_codes=[str(code) for code in item.get("conflict_codes", [])],
            description=str(item.get("description", "")),
        )
