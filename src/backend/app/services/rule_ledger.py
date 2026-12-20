"""Atomic rule migration ledger validator (WP-11).

A rule ledger row carries five semantic fields:
  rule_id    -> SkillRuleLedger.rule_code
  source     -> SkillRuleLedger.source_anchor
  rule       -> SkillRuleLedger.rule_text
  destination-> SkillRuleLedger.destination_anchor
  status     -> SkillRuleLedger.disposition
  evidence   -> SkillRuleLedger.evidence (rewritten/retained rule text)

Hard rules:
- UNRESOLVED rows fail (must be consciously resolved before admission).
- DROPPED rows without a non-empty reason fail.
- REWRITTEN rows must carry evidence and must not weaken constraint strength:
  every constraint marker in the original rule text (mandatory words / numeric
  thresholds / comparison operators) must survive in the evidence text.
"""

from __future__ import annotations

import re
from typing import Any, Iterable

ALLOWED_DISPOSITIONS = ("UNRESOLVED", "MIGRATED", "REWRITTEN", "DROPPED")

_CONSTRAINT_MARKER_RE = re.compile(
    r"(?:必须|严禁|禁止|不得|至少|至多|不少于|不超过|不低于|不高于|>=|<=|>=|≥|≤|>|<|\d+(?:\.\d+)?%?)"
)


def constraint_markers(text: str) -> list[str]:
    """Extract comparable constraint markers (normalized lowercase, sorted with multiplicity)."""
    return sorted(m.lower() for m in _CONSTRAINT_MARKER_RE.findall(text or ""))


def weaken_markers(original: str, evidence: str) -> list[str]:
    """Return markers present in original but missing (beyond multiplicity) in evidence."""
    remaining = list(constraint_markers(evidence))
    missing: list[str] = []
    for marker in constraint_markers(original):
        if marker in remaining:
            remaining.remove(marker)
        else:
            missing.append(marker)
    return missing


def validate_rule_ledger_row(row: Any) -> list[str]:
    """Validate one SkillRuleLedger-like row; returns human-readable error strings."""
    errors: list[str] = []
    code = getattr(row, "rule_code", "?")
    disposition = str(getattr(row, "disposition", "") or "")
    rule_text = str(getattr(row, "rule_text", "") or "")
    reason = str(getattr(row, "reason", "") or "")
    evidence = str(getattr(row, "evidence", "") or "")

    if disposition not in ALLOWED_DISPOSITIONS:
        errors.append(f"{code}: invalid disposition {disposition!r}")
        return errors
    if disposition == "UNRESOLVED":
        errors.append(f"{code}: UNRESOLVED rule not reconciled")
    elif disposition == "DROPPED":
        if not reason.strip():
            errors.append(f"{code}: DROPPED requires non-empty reason")
    elif disposition == "REWRITTEN":
        if not evidence.strip():
            errors.append(f"{code}: REWRITTEN requires non-empty evidence text")
        else:
            missing = weaken_markers(rule_text, evidence)
            if missing:
                errors.append(f"{code}: REWRITTEN weakens constraints, lost markers={missing[:6]}")
    return errors


def validate_rule_ledger_rows(rows: Iterable[Any]) -> list[str]:
    errors: list[str] = []
    for row in rows:
        errors.extend(validate_rule_ledger_row(row))
    return errors
