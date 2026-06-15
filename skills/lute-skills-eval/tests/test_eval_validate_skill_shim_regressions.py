#!/usr/bin/env python3
"""Regression tests for the lute-skills-eval validator shim."""

from __future__ import annotations

import importlib.util
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path


REPO_ROOT = Path(__file__).resolve().parents[3]
SHIM_PATH = REPO_ROOT / "skills/lute-skills-eval/scripts/validate-skill.py"
SKILL_PATH = REPO_ROOT / "skills/lute-skills-eval"


def load_shim_module():
    spec = importlib.util.spec_from_file_location("lute_skills_eval_validate_shim", SHIM_PATH)
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(module)
    return module


class LuteSkillsEvalValidateShimRegressionTests(unittest.TestCase):
    def run_shim(self, skill_path: Path) -> subprocess.CompletedProcess[str]:
        return subprocess.run(
            [sys.executable, str(SHIM_PATH), str(skill_path), "--json"],
            check=False,
            capture_output=True,
            text=True,
        )

    def test_find_repo_root_from_shim_path(self):
        shim = load_shim_module()

        self.assertEqual(shim.find_repo_root(SHIM_PATH), REPO_ROOT)

    def test_valid_skill_is_delegated_to_canonical_validator(self):
        result = self.run_shim(SKILL_PATH)

        self.assertEqual(result.returncode, 0, result.stderr)
        payload = json.loads(result.stdout)
        self.assertTrue(payload["valid"])
        self.assertEqual(payload["errors"], [])

    def test_invalid_skill_preserves_canonical_failure_semantics(self):
        with tempfile.TemporaryDirectory() as tmp:
            skill_dir = Path(tmp) / "bad_skill"
            skill_dir.mkdir()
            (skill_dir / "SKILL.md").write_text(
                """---
name: Bad Skill
description: too short
---

# Bad Skill

Body.
""",
                encoding="utf-8",
            )

            result = self.run_shim(skill_dir)

        self.assertNotEqual(result.returncode, 0)
        payload = json.loads(result.stdout)
        self.assertFalse(payload["valid"])
        self.assertTrue(
            any(error["location"] == "name" for error in payload["errors"]),
            payload["errors"],
        )


if __name__ == "__main__":
    unittest.main()
