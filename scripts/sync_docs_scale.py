#!/usr/bin/env python3
"""Single-source numeric scale gate for README / CLAUDE / capability backlog (WP-03).

Reads authoritative counts from registry YAML, graph CSVs, catalog JSON and
skill directories; checks every documented numeric claim against them.
`--check` is fail-closed and mounted in gate.py; `--write` is not provided —
numbers in prose are edited by hand after consulting `--json` output.

shortcut: token-level check only; prose that states a count without a number
(e.g. "全部入口") is out of scope.
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
DOCS = (
    "README.md",
    "CLAUDE.md",
    "docs/reviews/capability-map-and-backlog-20261214.md",
)


def _yaml_stats(text: str) -> dict[str, int]:
    """Pull the flat stats block without requiring PyYAML."""
    out: dict[str, int] = {}
    in_stats = False
    for line in text.splitlines():
        if line == "stats:":
            in_stats = True
            continue
        if in_stats:
            if not line.startswith("  ") or line.startswith("    "):
                if line.strip() and not line.startswith("skills:"):
                    in_stats = False
                continue
            m = re.match(r"  ([a-z_]+): (\d+)\s*$", line)
            if m:
                out[m.group(1)] = int(m.group(2))
    return out


def collect_truth() -> dict[str, int]:
    truth: dict[str, int] = {}
    reg = _yaml_stats((REPO_ROOT / "layout/skill_runtime_registry.yaml").read_text(encoding="utf-8"))
    for key in ("total_skills", "with_typed_contracts", "with_runtime_entrypoints", "with_eval_reports", "with_automated_tests"):
        if key not in reg:
            raise SystemExit(f"registry stats missing {key}")
    truth["skills"] = reg["total_skills"]
    truth["typed"] = reg["with_typed_contracts"]
    truth["entrypoints"] = reg["with_runtime_entrypoints"]
    truth["eval_reports"] = reg["with_eval_reports"]
    truth["automated_tests"] = reg["with_automated_tests"]

    with (REPO_ROOT / "layout/graph-testing/graph-node-map.csv").open(encoding="utf-8") as fh:
        nodes = list(csv.DictReader(fh))
    truth["node_rows"] = len(nodes)
    truth["quarantined"] = sum(
        1 for r in nodes if r.get("graph") == "CATALOG_UNASSIGNED"
    )
    with (REPO_ROOT / "layout/graph-testing/graph-edge-map.csv").open(encoding="utf-8") as fh:
        edges = list(csv.DictReader(fh))
    truth["edges"] = len(edges)
    with (REPO_ROOT / "layout/graph-testing/graph-route-map.csv").open(encoding="utf-8") as fh:
        routes = list(csv.DictReader(fh))
    truth["route_rows"] = len(routes)
    truth["named_routes"] = len({r.get("name") or r.get("route") for r in routes if r.get("name") or r.get("route")})

    catalog = json.loads((REPO_ROOT / "src/backend/app/data/market_catalog.json").read_text(encoding="utf-8"))
    truth["catalog_skills"] = len(catalog.get("skills", []))
    truth["catalog_workflow"] = sum(1 for s in catalog.get("skills", []) if s.get("kind") == "workflow")
    return truth


# 文档中的数字断言：(正则捕获组, truth key, 说明)
PATTERNS: tuple[tuple[str, str, str], ...] = (
    # 历史对照行描述的是旧状态（"原值 → 现值"），按当前真值校验会误报，显式跳过
    (r"§1\.3 node \d+ 行 / 隔离 \d+", "skills", "skip:历史对照行"),
    (r"\d+→\d+ node rows", "skills", "skip:历史变更记录"),
    (r"\d+→\d+ quarantined", "skills", "skip:历史变更记录"),
    (r"(\d+)/(?:259|251) (?:installable|合规)", "skills", "catalog 编译口径"),
    (r"(?:^|\D)(\d{3}) total(?:\s|/)", "catalog_skills", "catalog 总条数"),
    (r"(\d{3}) 个 active Skills", "skills", "active skills"),
    (r"(\d{3}) total_skills", "skills", "registry total"),
    (r"(?:total_skills: )(\d+)", "skills", "registry total inline"),
    (r"(\d+) canonical `core\.py`/`run\.py`", "entrypoints", "canonical entrypoints"),
    (r"(\d+) typed (?:contract|I/O)", "typed", "typed contracts"),
    (r"(\d+)/(\d{3}) (?:with_)?typed", "typed", "typed contracts fraction"),
    (r"(\d{3}) node rows", "node_rows", "node rows"),
    (r"(?:^|\D)(\d{3}) quarantined", "quarantined", "quarantined nodes"),
    (r"隔离 (\d{3})", "quarantined", "隔离节点"),
    (r"(\d+) normalized edges", "edges", "edges"),
    (r"(\d+) route rows", "route_rows", "route rows"),
    (r"(\d{3}) skills 完整索引", "skills", "skills index"),
    (r"(\d{3}) 个 catalog skill", "skills", "catalog skills prose"),
    (r"with_eval_reports`?[=: ]+(\d+)", "eval_reports", "eval reports"),
)


def check_docs(truth: dict[str, int]) -> list[str]:
    errors: list[str] = []
    for rel in DOCS:
        path = REPO_ROOT / rel
        text = path.read_text(encoding="utf-8")
        for line_no, line in enumerate(text.splitlines(), 1):
            skipped = any(
                re.search(pat, line)
                for pat, _, label in PATTERNS
                if label.startswith("skip:")
            )
            if skipped:
                continue
            for pat, key, label in PATTERNS:
                if label.startswith("skip:"):
                    continue
                for m in re.finditer(pat, line):
                    if label.startswith("skip:"):
                        continue
                    value = int(m.group(1))
                    if value != truth[key]:
                        errors.append(
                            f"{rel}:{line_no} {label}: 文档写 {value}, 源数据 {truth[key]} | {line.strip()[:120]}"
                        )
    return errors


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--check", action="store_true", help="fail-closed check (default)")
    parser.add_argument("--json", action="store_true", help="print authoritative counts and exit")
    args = parser.parse_args()

    truth = collect_truth()
    if args.json:
        print(json.dumps(truth, indent=2, ensure_ascii=False))
        return 0
    errors = check_docs(truth)
    if errors:
        print(f"SCALE MISMATCH: {len(errors)} claim(s) differ from authoritative sources:", file=sys.stderr)
        for e in errors:
            print(e, file=sys.stderr)
        return 1
    print(f"SCALE OK: {len(DOCS)} docs agree with registry/graph/catalog sources")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
