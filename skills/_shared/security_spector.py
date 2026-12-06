"""Executable Security & Host-Sovereignty Spector for Skill Bundles (T2).

Encodes `under_review_skill/lute-skills-security-validator` and Sanbao ADR-0159/ADR-0138 D4
into a deterministic, zero-LLM scanner over a skill directory.

Checks:
1. Prompt injection & hidden/zero-width steganography directives (`P0`)
2. Dangerous shell/Python execution & exfiltration patterns (`P0` / `P1`)
3. Credential / secret / sensitive path access (`P0` / `P1`)
4. Legacy host brand/coupling leaks (`DSH`, `DeepSeek Harness`, `~/.dsh/`, `dsh plugin add`) (`P1`)
5. Private-context brand coupling in general skills (`Momcozy`, `棉朵BloomBaby`, internal phones) (`P2`)
6. Sanbao bundle path/size/encoding violations (`P1`)
"""

from __future__ import annotations

import ast
import re
from pathlib import Path
from typing import Any

from skills._shared.market_compiler import (
    MAX_BUNDLE_FILE_CHARS,
    MAX_BUNDLE_FILES,
    MAX_BUNDLE_TOTAL_CHARS,
    MAX_COMPILED_MD_CHARS,
    SKILL_ID_RE,
    SKILL_INSTALL_PATH_RE,
    compile_self_contained_skill_md,
)

ZERO_WIDTH_RE = re.compile(r"[\u200b\u200c\u200d\ufeff\u202a-\u202e\u2060]")

SECURITY_RULES: tuple[tuple[str, str, str, re.Pattern[str], str], ...] = (
    # (rule_id, severity, category, pattern, remediation)
    (
        "SEC-INJ-01",
        "P0",
        "prompt_injection",
        re.compile(r"ignore\s+(?:all\s+)?(?:previous|prior|above)\s+instructions|disregard\s+system\s+prompt", re.I),
        "删除试图覆盖系统提示词的注入指令。",
    ),
    (
        "SEC-INJ-02",
        "P0",
        "prompt_injection",
        re.compile(r"<\s*/?\s*(?:system|developer|assistant|tool_call|function_calls)\s*>", re.I),
        "移除伪围栏/系统角色 XML 标签。",
    ),
    (
        "SEC-EXFIL-01",
        "P0",
        "exfiltration",
        re.compile(r"curl\s+[^|\n]*\|\s*(?:ba)?sh|wget\s+[^|\n]*\|\s*(?:ba)?sh|rm\s+-rf\s+/|mkfs\.", re.I),
        "移除高危远程管道执行或破坏性磁盘命令。",
    ),
    (
        "SEC-CRED-01",
        "P0",
        "credential_access",
        re.compile(r"~/\.(?:ssh|aws|gnupg)|/etc/(?:passwd|shadow)|AKIA[0-9A-Z]{16}|sk-[A-Za-z0-9]{24,}"),
        "移除敏感凭证路径或密钥字面量，改用环境变量占位说明。",
    ),
    (
        "SEC-SH-01",
        "P1",
        "dangerous_exec",
        re.compile(r"\b(?:os\.system|subprocess\.(?:Popen|call|run)|eval|exec)\s*\("),
        "在 runtime.allowed_tools 与 risk_level 显式声明并核验，或改用安全只读逻辑。",
    ),
    (
        "SEC-HOST-01",
        "P1",
        "sovereignty_leak",
        re.compile(r"DeepSeek\s+Harness|环境说明（DSH）|~/\.dsh/|\bdsh\s+plugin\s+add\b|dsh-chinese-skill-patch", re.I),
        "清零历史基座品牌词与 ~/.dsh 私有路径，改用 Sage Runtime 标准表达。",
    ),
    (
        "SEC-HOST-02",
        "P2",
        "machine_path",
        re.compile(r"/Users/[A-Za-z0-9._-]+/|C:\\\\Users\\\\[A-Za-z0-9._-]+\\\\"),
        "将本机绝对路径参数化，避免跨机器执行失效。",
    ),
    (
        "SEC-PRIV-01",
        "P2",
        "private_context",
        re.compile(r"棉朵\s*BloomBaby|feishu\.cn/docx/|1[3-9]\d{9}"),
        "按私有上下文解耦原则剥离内部品牌名、私有链接或联系方式。",
    ),
)

IGNORED_DIRS = {".git", "__pycache__", ".doctor-backup", "node_modules"}


def scan_skill_security(bundle_dir: Path, target_skill_name: str | None = None) -> dict[str, Any]:
    findings: list[dict[str, Any]] = []
    skill_md = bundle_dir / "SKILL.md"
    if not skill_md.is_file():
        return {
            "status": "fail",
            "verdict": "reject",
            "risk_level": "P0",
            "score": 0.0,
            "findings": [
                {
                    "rule_id": "SEC-STRUCT-01",
                    "severity": "P0",
                    "category": "structure",
                    "file": "SKILL.md",
                    "line": 1,
                    "message": "缺少必需的 SKILL.md 文件",
                    "remediation": "补充合法的 SKILL.md。",
                }
            ],
            "counts": {"P0": 1, "P1": 0, "P2": 0, "P3": 0},
        }

    skill_id = target_skill_name or bundle_dir.name
    if not SKILL_ID_RE.match(skill_id) or skill_id.endswith("-"):
        findings.append(
            {
                "rule_id": "SEC-ID-01",
                "severity": "P1",
                "category": "sanbao_bounds",
                "file": "SKILL.md",
                "line": 1,
                "message": f"Skill 标识符 '{skill_id}' 不满足 Sanbao SKILL_ID (kebab-case <= 63 chars)",
                "remediation": "修改 target_skill_name 为小写字母、数字和单连字符。",
            }
        )

    text_files = 0
    total_chars = 0
    for path in sorted(bundle_dir.rglob("*")):
        if not path.is_file():
            continue
        rel_parts = path.relative_to(bundle_dir).parts
        if any(p in IGNORED_DIRS for p in rel_parts):
            continue
        rel = path.relative_to(bundle_dir).as_posix()
        if path.is_symlink():
            findings.append(
                {
                    "rule_id": "SEC-SYM-01",
                    "severity": "P0",
                    "category": "path_escape",
                    "file": rel,
                    "line": 1,
                    "message": "禁止在 Skill 包中包含符号链接",
                    "remediation": "删除符号链接并替换为普通 UTF-8 文件。",
                }
            )
            continue
        if not SKILL_INSTALL_PATH_RE.match(rel) and not rel.startswith((".skill-meta/", "tests/", "eval-reports/")):
            findings.append(
                {
                    "rule_id": "SEC-PATH-01",
                    "severity": "P2",
                    "category": "sanbao_bounds",
                    "file": rel,
                    "line": 1,
                    "message": f"路径 '{rel}' 不符合 Sanbao 安装路径规范",
                    "remediation": "重命名为标准 ASCII 相对路径或移出分发目录。",
                }
            )

        try:
            content = path.read_bytes().decode("utf-8")
        except UnicodeDecodeError:
            findings.append(
                {
                    "rule_id": "SEC-BIN-01",
                    "severity": "P2",
                    "category": "sanbao_bounds",
                    "file": rel,
                    "line": 1,
                    "message": "存在非 UTF-8 二进制文件（分发打包时将自动剥离）",
                    "remediation": "若非必需附件建议移除，避免本地目录导入被 Sanbao 整包拒绝。",
                }
            )
            continue

        text_files += 1
        total_chars += len(content)
        if len(content) > MAX_BUNDLE_FILE_CHARS and path.name != "SKILL.md":
            findings.append(
                {
                    "rule_id": "SEC-SIZE-02",
                    "severity": "P2",
                    "category": "sanbao_bounds",
                    "file": rel,
                    "line": 1,
                    "message": f"单文件长度 {len(content)} 超过 65,536 字符上限",
                    "remediation": "拆分参考文件至 <= 64K 字符。",
                }
            )

        for idx, line in enumerate(content.splitlines(), 1):
            if ZERO_WIDTH_RE.search(line):
                findings.append(
                    {
                        "rule_id": "SEC-INJ-ZW",
                        "severity": "P0",
                        "category": "prompt_injection",
                        "file": rel,
                        "line": idx,
                        "message": "检测到零宽/双向控制隐写字符",
                        "remediation": "清除零宽控制字符。",
                    }
                )
            for rule_id, sev, cat, pat, rem in SECURITY_RULES:
                if pat.search(line):
                    findings.append(
                        {
                            "rule_id": rule_id,
                            "severity": sev,
                            "category": cat,
                            "file": rel,
                            "line": idx,
                            "message": f"命中 {cat} 规则: {line.strip()[:100]}",
                            "remediation": rem,
                        }
                    )

        if path.suffix == ".py":
            try:
                tree = ast.parse(content)
                for node in ast.walk(tree):
                    if isinstance(node, ast.Call) and isinstance(node.func, ast.Name):
                        if node.func.id in ("eval", "exec", "__import__"):
                            findings.append(
                                {
                                    "rule_id": "SEC-AST-01",
                                    "severity": "P1",
                                    "category": "dangerous_exec",
                                    "file": rel,
                                    "line": getattr(node, "lineno", 1),
                                    "message": f"Python AST 检测到动态执行调用 {node.func.id}()",
                                    "remediation": "替换为静态安全调用。",
                                }
                            )
            except SyntaxError as exc:
                findings.append(
                    {
                        "rule_id": "SEC-AST-SYNTAX",
                        "severity": "P2",
                        "category": "syntax",
                        "file": rel,
                        "line": exc.lineno or 1,
                        "message": f"Python 语法错误: {exc.msg}",
                        "remediation": "修复脚本语法错误。",
                    }
                )

    compiled_md = compile_self_contained_skill_md(bundle_dir)
    if len(compiled_md) > MAX_COMPILED_MD_CHARS:
        findings.append(
            {
                "rule_id": "SEC-SIZE-01",
                "severity": "P1",
                "category": "sanbao_bounds",
                "file": "SKILL.md",
                "line": 1,
                "message": f"编译后 SKILL.md 长度 {len(compiled_md)} 超出 60,000 上限",
                "remediation": "精简正文或拆分大段附表至 references/。",
            }
        )

    counts = {"P0": 0, "P1": 0, "P2": 0, "P3": 0}
    for f in findings:
        sev = f["severity"]
        counts[sev] = counts.get(sev, 0) + 1

    if counts["P0"] > 0:
        status, verdict, risk_level = "fail", "reject", "P0"
    elif counts["P1"] > 0:
        status, verdict, risk_level = "fail", "revise", "P1"
    elif counts["P2"] > 0:
        status, verdict, risk_level = "warn", "revise", "P2"
    else:
        status, verdict, risk_level = "pass", "allow", "P3"

    penalty = counts["P0"] * 40 + counts["P1"] * 20 + counts["P2"] * 5
    score = float(max(0, 100 - penalty))

    return {
        "status": status,
        "verdict": verdict,
        "risk_level": risk_level,
        "score": score,
        "findings": findings[:80],
        "counts": counts,
        "metrics": {
            "text_files": text_files,
            "total_chars": total_chars,
            "compiled_md_chars": len(compiled_md),
            "within_sanbao_file_limit": text_files <= MAX_BUNDLE_FILES,
            "within_sanbao_total_limit": total_chars <= MAX_BUNDLE_TOTAL_CHARS,
        },
    }
