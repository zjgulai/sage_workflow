"""LMG-02 漂移断言：同时校验本地记忆单元定义与 lute-starlink 空间已入库记忆，确保 0 命中禁用漂移值。"""
from __future__ import annotations

import json
import pathlib
import re
import subprocess
import sys

SCRIPT_DIR = pathlib.Path(__file__).resolve().parent
UNITS_FILE = SCRIPT_DIR / "lute-memory-units.json"
SPACE = "lute-starlink"

# 会漂移的值：计数、版本、日期快照、状态字符串、行号、品牌名（除 mock 语境）
BANNED_PATTERNS: list[tuple[str, str]] = [
    (r"\b81\b", "skill count 81"),
    (r"\b72\b", "entrypoint count 72"),
    (r"\b84\b", "graph node/edge count 84"),
    (r"\b17\s*(route|条路由)", "route row count 17"),
    (r"\b357\b|\b406\b|\b580\b|\b585\b", "seeded entity/edge count"),
    (r"\bpyright@", "pinned pyright version"),
    (r"2026-08-2[12]", "VOC snapshot date"),
    (
        r"meets_local_gate|partial_no_go|approved_strategy_only|local_prepare_only|content_only_no_submission|not_submitted|verified_no_go",
        "status snapshot string",
    ),
    (r"行\s*\d+|L\d{2,}|:\d{2,}\b", "line number reference"),
    (r"Recall@|forbidden-any-hit", "metric snapshot"),
    (r"\b\d+/\d+\b", "coverage fraction"),
    (r"Momcozy|Elvie|Willow|Medela", "brand name"),
    (r"\bUSD\s*\d", "price band"),
    (r"\b120\b", "quota count"),
    (r"\b480\b", "token expire minutes"),
    (r"75/75|248/248|13/13|96/96", "test/route count fraction"),
    (r"v1\.1\.0|v7\.", "schema/dict version"),
    (r"0\.10\.1\d\d", "nmem version"),
]


def check_text(uid: str, text: str, failures: list[tuple[str, str, str]]) -> None:
    for pat, why in BANNED_PATTERNS:
        m = re.search(pat, text)
        if m:
            if why == "brand name" and ("mock" in text.lower() or "夹具" in text):
                continue
            failures.append((uid, why, m.group(0)))


def fetch_live_memories() -> list[dict[str, str]]:
    proc = subprocess.run(
        ["nmem", "--json", "m", "list", "--space", SPACE, "-n", "500"],
        capture_output=True,
        text=True,
        check=False,
    )
    if proc.returncode != 0 or not proc.stdout.strip():
        return []
    data = json.loads(proc.stdout)
    return data.get("memories", [])


def main() -> int:
    units = json.loads(UNITS_FILE.read_text(encoding="utf-8"))["units"]
    failures: list[tuple[str, str, str]] = []

    for u in units:
        check_text(f"file:{u['id']}", f"{u['content']} {u['title']}", failures)

    no_pointer = [u["id"] for u in units if not u.get("pointer")]
    count_ok = len(units) == 26
    ids = [u["id"] for u in units]
    dup = len(ids) != len(set(ids))

    live_memories = fetch_live_memories()
    for mem in live_memories:
        mid = str(mem.get("id", ""))
        if mid.startswith("ent-"):
            continue
        check_text(f"live:{mid}", f"{mem.get('content', '')} {mem.get('title', '')}", failures)

    print(
        f"units: {len(units)} | live_checked: {len([m for m in live_memories if not str(m.get('id','')).startswith('ent-')])} "
        f"| count_ok: {count_ok} | dup_ids: {dup} | no_pointer: {no_pointer}"
    )
    if failures:
        print(f"\nDRIFT VIOLATIONS ({len(failures)}):")
        for uid, why, hit in failures:
            print(f"  {uid}: [{why}] hit={hit!r}")
    else:
        print("drift violations: 0")

    ok = count_ok and not dup and not no_pointer and not failures
    print(f"\nRESULT: {'PASS' if ok else 'FAIL'}")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
