#!/usr/bin/env python3
"""
Shim: validate-skill.py

本文件不再独立实现验证逻辑。
唯一权威源：skills/lute-skills-creator/scripts/validate-skill.py

此 shim 会动态加载权威实现并转发命令行参数，
避免脚本副本之间出现规则分歧。
"""

import sys
import runpy
from pathlib import Path

REPO_ROOT_MARKERS = ("CLAUDE.md", "docs", "skills")


def find_repo_root(start: Path) -> Path:
    for parent in [start, *start.parents]:
        if all((parent / m).exists() for m in REPO_ROOT_MARKERS):
            return parent
    raise RuntimeError(
        "Cannot locate repo root; expected to find CLAUDE.md + docs/ + skills/ ancestors."
    )


def main() -> None:
    here = Path(__file__).resolve()
    repo_root = find_repo_root(here)
    canonical = (
        repo_root
        / "skills"
        / "lute-skills-creator"
        / "scripts"
        / "validate-skill.py"
    )
    if not canonical.exists():
        sys.stderr.write(
            f"❌ Canonical validator not found: {canonical}\n"
            "Please restore skills/lute-skills-creator/scripts/validate-skill.py\n"
        )
        sys.exit(2)

    # Forward argv unchanged; run the canonical script as __main__.
    runpy.run_path(str(canonical), run_name="__main__")


if __name__ == "__main__":
    main()
