"""Parameterized S6/S5 full-coverage contract tests for every executable skill."""

import sys
from pathlib import Path

import pytest

REPO_ROOT = Path(__file__).resolve().parents[3]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from skills._shared.s5_contract_harness import assert_executable_skill_contract, executable_skill_names


@pytest.mark.parametrize("skill_name", executable_skill_names())
def test_executable_skill_s5_contract(skill_name: str) -> None:
    assert_executable_skill_contract(skill_name)
