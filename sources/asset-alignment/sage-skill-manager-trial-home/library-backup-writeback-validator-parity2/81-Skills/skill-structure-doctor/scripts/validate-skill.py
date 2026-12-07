#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# 本文件为 vendored 依赖（2026-09-29 批十二·技能2）：自 skill-optimizer 的 scripts/validate-skill.py 逐字节复制，
# 使本技能脱离外部技能目录也能做结构校验。
"""validate-skill.py - Skill优化器 结构/规范自检脚本（自包含，无外部依赖）

按 Universal Skill Schema 检查 SKILL.md 的结构与规范合规性。
用法:
    python3 scripts/validate-skill.py <skill_dir>
退出码: 0=通过  1=存在 error  2=用法错误
"""
import json
import re
import sys
from pathlib import Path

REQ_FILES = {"SKILL.md"}
REC_FILES = {"README.md"}


def _read(p: Path) -> str:
    try:
        return p.read_text(encoding="utf-8")
    except Exception as e:
        sys.stderr.write(f"[error] 无法读取 {p}: {e}\n")
        sys.exit(1)


def _check_frontmatter(text: str, errors: list, warnings: list):
    m = re.match(r"\A---\s*\n(.*?)\n---\s*\n", text, re.S)
    if not m:
        errors.append("SKILL.md 缺少 YAML frontmatter（--- ... ---）")
        return
    fm = m.group(1)
    name_m = re.search(r"^name:\s*(.+)$", fm, re.M)
    if not name_m:
        errors.append("frontmatter 缺少 name 字段")
    else:
        name = name_m.group(1).strip().strip('"\'')
        # 与 DSH 的硬规则对齐：只认小写 kebab-case ASCII（非 kebab 名会被 DSH 忽略）
        if not re.fullmatch(r"[a-z0-9]+(?:-[a-z0-9]+)*", name):
            errors.append(f"name 不是 kebab-case（DSH 会忽略该技能）: {name}")
    desc_m = re.search(r"^description:\s*(.+)$", fm, re.M)
    if not desc_m:
        errors.append("frontmatter 缺少 description 字段")
    ver_m = re.search(r'^version:\s*"?([\d.]+)"?\s*$', fm, re.M)
    if not ver_m:
        warnings.append("frontmatter 缺少 version 字段")
    if not re.search(r'^complexity:\s*"?(minimal|standard|complex)"?\s*$', fm, re.M):
        warnings.append("frontmatter 缺少/非法 complexity（minimal|standard|complex）")
    if not re.search(r"^license:\s*\S+\s*$", fm, re.M):
        warnings.append("frontmatter 缺少 license 字段")
    if "<" in fm or ">" in fm:
        warnings.append("frontmatter 含尖括号 < > 字符")


def _location(message: str) -> str:
    """把消息归到位置（structure / frontmatter / body），供 --json 消费者（如 skill-doctor）使用。"""
    if message.startswith("缺少必需文件") or message.startswith("缺少推荐文件") or message.startswith("目录") or message.startswith("脚本") or message.startswith(".gitkeep"):
        return "structure"
    if message.startswith("frontmatter") or message.startswith("name") or message.startswith("description") or message.startswith("version"):
        return "frontmatter"
    return "body"


def main() -> int:
    argv = [a for a in sys.argv[1:] if not a.startswith("--")]
    as_json = "--json" in sys.argv[1:]
    if len(argv) != 1:
        sys.stderr.write("用法: python3 scripts/validate-skill.py <skill_dir> [--json]\n")
        return 2
    root = Path(argv[0])
    if not root.is_dir():
        sys.stderr.write(f"[error] 目录不存在: {root}\n")
        return 2

    errors: list = []
    warnings: list = []

    for f in REQ_FILES:
        if not (root / f).exists():
            errors.append(f"缺少必需文件: {f}")
    for f in REC_FILES:
        if not (root / f).exists():
            warnings.append(f"缺少推荐文件: {f}")

    skill_md = root / "SKILL.md"
    if skill_md.exists():
        text = _read(skill_md)
        _check_frontmatter(text, errors, warnings)
        # 目录契约（skill-doctor 依赖这几条做 D003/D004/D007 映射）：
        # 没有它们，doctor 的"目录体检"就只剩 README 一条。
        fm = text.split("---", 2)[1] if text.count("---") >= 2 else ""
        import re as _re
        complexity_m = _re.search(r"^complexity:\s*\"?([^\"\n]+)\"?\s*$", fm, _re.M)
        if (root / ".skill-meta").is_dir() is False:
            warnings.append("缺少推荐文件: .skill-meta/manifest.yaml（推荐为 MCP 准备）")
        if complexity_m and complexity_m.group(1).strip() == "complex" and not (root / "references").is_dir():
            warnings.append("Missing recommended directory for complex skill: references")
        for child in sorted(root.iterdir()):
            if not child.is_dir() or child.name.startswith("."):
                continue
            if not any(child.iterdir()):
                warnings.append(f"Empty directory: {child.name}/. Consider adding .gitkeep if intentional.")
        body = text.split("---", 2)[-1] if text.count("---") >= 2 else text
        for pat in ("你应该", "你可以", "你需要"):
            if pat in body:
                warnings.append(f"正文含第二人称「{pat}」，建议改祈使语态")

    if as_json:
        # 机读面：skill-doctor 等消费者按 errors/warnings（含 location/message）解析
        print(json.dumps({
            "errors": [{"location": _location(e), "message": e} for e in errors],
            "warnings": [{"location": _location(w), "message": w} for w in warnings],
            "error_count": len(errors),
            "warning_count": len(warnings),
        }, ensure_ascii=False))
    else:
        if errors:
            print("[ERROR]")
            for e in errors:
                print(f"  - {e}")
        if warnings:
            print("[WARNING]")
            for w in warnings:
                print(f"  - {w}")
        if not errors and not warnings:
            print("[OK] 结构检查通过")
        print(f"\n{len(errors)} error(s), {len(warnings)} warning(s)")
    return 1 if errors else 0


if __name__ == "__main__":
    sys.exit(main())
