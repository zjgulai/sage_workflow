#!/usr/bin/env python3
"""Sanbao 对端契约快照校验（T9 / ADR-0026 第 7 步）。

比对 `sources/sanbao/contract/*.sha256` 与 `sources/sanbao/dsh-overseas-skills/manifest/`
的实时摘要：对端清单一旦漂移，`LUTE_TO_SANBAO_BRIDGE` 别名会无提示失配，所以摘要必须
经人工裁决后重打快照，不能让编译器自行跟随。

命中数只报告不判定——`skills.json` 是 131 条官方精选目录，本来就小于 78 条别名集，
硬断言会把正常的快照更新变成门禁噪音。
"""
from __future__ import annotations

import hashlib
import json
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from skills._shared.market_compiler import LUTE_TO_SANBAO_BRIDGE  # noqa: E402

MANIFEST_DIR = REPO_ROOT / "sources" / "sanbao" / "dsh-overseas-skills" / "manifest"
CONTRACT_DIR = REPO_ROOT / "sources" / "sanbao" / "contract"

# 快照名沿用对端历史称呼 skill-map，实际固定对象是 manifest/skills.json
SNAPSHOTS: dict[str, str] = {
    "skill-map.sha256": "skills.json",
    "role-assignments.sha256": "role-assignments.json",
}


def skill_names(manifest: dict[str, object]) -> set[str]:
    skills = manifest.get("skills")
    if isinstance(skills, dict):
        return set(skills)
    if isinstance(skills, list):
        return {str(item["name"]) for item in skills if isinstance(item, dict) and item.get("name")}
    return set()


def main() -> int:
    errors: list[str] = []
    names: dict[str, set[str]] = {}

    for snap, manifest in sorted(SNAPSHOTS.items()):
        snap_path = CONTRACT_DIR / snap
        manifest_path = MANIFEST_DIR / manifest
        if not snap_path.is_file():
            errors.append(f"missing snapshot: {snap_path.relative_to(REPO_ROOT)}")
            continue
        if not manifest_path.is_file():
            errors.append(f"missing manifest: {manifest_path.relative_to(REPO_ROOT)}")
            continue
        tokens = snap_path.read_text(encoding="utf-8").split()
        if not tokens:
            errors.append(f"empty snapshot: {snap_path.relative_to(REPO_ROOT)}")
            continue
        live = hashlib.sha256(manifest_path.read_bytes()).hexdigest()
        if tokens[0] != live:
            errors.append(f"drift {manifest}\n  snapshot {tokens[0]}\n  live     {live}")
            continue
        print(f"ok {snap} -> {manifest} sha256={live[:12]}")
        names[manifest] = skill_names(json.loads(manifest_path.read_text(encoding="utf-8")))

    bridge = set(LUTE_TO_SANBAO_BRIDGE.values())
    for manifest in sorted(SNAPSHOTS.values()):
        if manifest not in names:
            continue
        print(f"bridge-hits {manifest}: {len(bridge & names[manifest])}/{len(bridge)}")

    if errors:
        for err in errors:
            print(f"ERROR: {err}", file=sys.stderr)
        print("fix: 人工确认对端 commit 后重写 sources/sanbao/contract/*.sha256", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
