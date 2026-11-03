from __future__ import annotations

import re
from dataclasses import dataclass
from functools import cached_property
from typing import Any, Literal

import yaml

from app.core.config import Settings


ContextAction = Literal["route", "clarify", "continue"]
DEFAULT_CONTEXT = "general"
ALLOWED_STAGES = {"catalog", "candidate", "activated"}


class ContextPolicyError(ValueError):
    """Raised when discovery context policy is missing or internally invalid."""


@dataclass(frozen=True)
class ContextDecision:
    action: ContextAction
    interaction_context: str
    runtime_stage: str
    selected_skill: str | None = None
    candidate_scope: tuple[str, ...] = ()
    matched_signals: tuple[str, ...] = ()
    reason: str = ""
    clarification_question: str | None = None


def _load_yaml(path: Any) -> dict[str, Any]:
    try:
        value = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    except (OSError, yaml.YAMLError) as exc:
        raise ContextPolicyError(f"Cannot load discovery policy: {path}") from exc
    if not isinstance(value, dict):
        raise ContextPolicyError("Discovery policy top level must be an object")
    return value


def _string_list(value: Any, location: str) -> list[str]:
    if (
        not isinstance(value, list)
        or not value
        or any(not isinstance(item, str) or not item.strip() for item in value)
    ):
        raise ContextPolicyError(f"{location} must be a non-empty string list")
    values = [item.strip() for item in value]
    if len(set(values)) != len(values):
        raise ContextPolicyError(f"{location} contains duplicates")
    return values


def _normalize(value: str) -> str:
    return " ".join(value.casefold().split())


def _marker_matches(normalized_text: str, marker: str) -> bool:
    normalized_marker = _normalize(marker)
    if re.fullmatch(r"[a-z0-9 ]+", normalized_marker):
        return bool(
            re.search(rf"\b{re.escape(normalized_marker)}\b", normalized_text)
        )
    return normalized_marker in normalized_text


class ContextualRoutingService:
    """Apply explicit interaction context before generic Agent routing."""

    def __init__(self, settings: Settings) -> None:
        self._settings = settings

    @cached_property
    def policy(self) -> dict[str, Any]:
        policy = _load_yaml(self._settings.discovery_contexts_path)
        registry = _load_yaml(self._settings.skill_runtime_registry_path)
        registry_skills = registry.get("skills")
        if not isinstance(registry_skills, dict):
            raise ContextPolicyError("Runtime Registry skills must be an object")

        markers = _string_list(policy.get("intent_markers"), "intent_markers")
        contexts_value = policy.get("contexts")
        if not isinstance(contexts_value, dict) or DEFAULT_CONTEXT not in contexts_value:
            raise ContextPolicyError("Discovery policy must define general context")

        contexts: dict[str, dict[str, Any]] = {}
        for context_name, raw_context in contexts_value.items():
            location = f"contexts.{context_name}"
            if not isinstance(context_name, str) or not isinstance(raw_context, dict):
                raise ContextPolicyError(f"{location} must be an object")
            runtime_stage = raw_context.get("runtime_stage")
            if runtime_stage not in ALLOWED_STAGES:
                raise ContextPolicyError(f"{location}.runtime_stage is invalid")
            action = raw_context.get("content_only_action")
            if action == "clarify":
                question = raw_context.get("clarification_question")
                if not isinstance(question, str) or not question.strip():
                    raise ContextPolicyError(
                        f"{location}.clarification_question is required"
                    )
                contexts[context_name] = {
                    "runtime_stage": runtime_stage,
                    "content_only_action": action,
                    "clarification_question": question.strip(),
                }
                continue
            if action != "route_default":
                raise ContextPolicyError(f"{location}.content_only_action is invalid")

            primary_skills = _string_list(
                raw_context.get("primary_skills"), f"{location}.primary_skills"
            )
            unknown = set(primary_skills) - set(registry_skills)
            if unknown:
                raise ContextPolicyError(
                    f"{location}.primary_skills contains unknown Skills: {sorted(unknown)}"
                )
            default_skill = raw_context.get("default_skill")
            if not isinstance(default_skill, str) or default_skill not in primary_skills:
                raise ContextPolicyError(
                    f"{location}.default_skill must be one of primary_skills"
                )
            raw_signals = raw_context.get("skill_signals")
            if not isinstance(raw_signals, dict) or set(raw_signals) != set(
                primary_skills
            ):
                raise ContextPolicyError(
                    f"{location}.skill_signals must cover exactly primary_skills"
                )
            contexts[context_name] = {
                "runtime_stage": runtime_stage,
                "content_only_action": action,
                "default_skill": default_skill,
                "primary_skills": primary_skills,
                "skill_signals": {
                    skill: _string_list(
                        raw_signals[skill], f"{location}.skill_signals.{skill}"
                    )
                    for skill in primary_skills
                },
            }

        if contexts[DEFAULT_CONTEXT]["content_only_action"] != "clarify":
            raise ContextPolicyError("general context must fail closed with clarify")
        return {"intent_markers": markers, "contexts": contexts}

    @property
    def context_names(self) -> tuple[str, ...]:
        return tuple(self.policy["contexts"])

    def _has_explicit_intent(self, query: str) -> bool:
        normalized = _normalize(query)
        return normalized.endswith(("?", "？")) or any(
            _marker_matches(normalized, marker)
            for marker in self.policy["intent_markers"]
        )

    @staticmethod
    def _matches(query: str, signals: list[str]) -> list[str]:
        normalized = _normalize(query)
        return [signal for signal in signals if _normalize(signal) in normalized]

    def decide(self, query: str, interaction_context: str) -> ContextDecision:
        contexts: dict[str, dict[str, Any]] = self.policy["contexts"]
        if interaction_context not in contexts:
            raise ContextPolicyError(f"Unknown interaction context: {interaction_context}")
        context = contexts[interaction_context]
        explicit_intent = self._has_explicit_intent(query)

        candidate_contexts: list[tuple[str, dict[str, Any]]] = []
        if interaction_context != DEFAULT_CONTEXT:
            candidate_contexts.append((interaction_context, context))
        elif explicit_intent:
            candidate_contexts.extend(
                (name, value)
                for name, value in contexts.items()
                if name != DEFAULT_CONTEXT
                and value.get("content_only_action") == "route_default"
            )

        scored: list[tuple[int, str, str, tuple[str, ...], tuple[str, ...]]] = []
        for context_name, candidate_context in candidate_contexts:
            scope = tuple(candidate_context.get("primary_skills", []))
            for skill in scope:
                matches = tuple(
                    self._matches(
                        query, candidate_context.get("skill_signals", {}).get(skill, [])
                    )
                )
                if matches:
                    scored.append((len(matches), context_name, skill, matches, scope))

        if scored:
            highest_score = max(item[0] for item in scored)
            highest = [item for item in scored if item[0] == highest_score]
            if len(highest) > 1:
                return ContextDecision(
                    action="clarify",
                    interaction_context=interaction_context,
                    runtime_stage=str(context["runtime_stage"]),
                    matched_signals=tuple(
                        sorted({signal for item in highest for signal in item[3]})
                    ),
                    reason="ambiguous_context_signals",
                    clarification_question=str(
                        contexts[DEFAULT_CONTEXT]["clarification_question"]
                    ),
                )
            _score, source_context, skill, matches, scope = highest[0]
            return ContextDecision(
                action="route",
                interaction_context=interaction_context,
                runtime_stage=str(contexts[source_context]["runtime_stage"]),
                selected_skill=skill,
                candidate_scope=scope,
                matched_signals=matches,
                reason="explicit_context_signal",
            )

        if interaction_context != DEFAULT_CONTEXT:
            return ContextDecision(
                action="route",
                interaction_context=interaction_context,
                runtime_stage=str(context["runtime_stage"]),
                selected_skill=str(context["default_skill"]),
                candidate_scope=tuple(context["primary_skills"]),
                reason="selected_context_default",
            )
        if not explicit_intent:
            return ContextDecision(
                action="clarify",
                interaction_context=interaction_context,
                runtime_stage=str(context["runtime_stage"]),
                reason="content_only_requires_intent",
                clarification_question=str(context["clarification_question"]),
            )
        return ContextDecision(
            action="continue",
            interaction_context=interaction_context,
            runtime_stage=str(context["runtime_stage"]),
            reason="explicit_intent_without_context_signal",
        )
