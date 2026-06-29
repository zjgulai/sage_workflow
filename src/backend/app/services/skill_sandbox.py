"""
SkillSandbox — Pre-execution security audit for Skill scripts.

Scans a Skill's scripts/ directory for dangerous patterns before allowing execution.
Does NOT prevent execution (true sandboxing needs subprocess isolation), but flags
dangerous code and blocks it based on severity.
"""

import re
from pathlib import Path
from dataclasses import dataclass, field

DANGEROUS_PATTERNS = [
    # CRITICAL — block execution entirely
    (re.compile(r'\bos\.system\s*\('), "critical", "os.system() call"),
    (re.compile(r'\bsubprocess\.(?:call|run|Popen)\s*\('), "critical", "subprocess execution"),
    (re.compile(r'\beval\s*\('), "critical", "eval() call"),
    (re.compile(r'\bexec\s*\('), "critical", "exec() call"),
    (re.compile(r'__import__\s*\(\s*[\'"]os[\'"]'), "critical", "dynamic import of os"),

    # HIGH — log warning, allow execution with flag
    (re.compile(r'\bopen\s*\(.*[\'"]w[\'"]'), "high", "file write"),
    (re.compile(r'\bos\.remove\s*\(|\bos\.unlink\s*\('), "high", "file deletion"),
    (re.compile(r'\brequests\.(?:get|post|put|delete)\s*\('), "high", "HTTP request"),
    (re.compile(r'\burllib\.'), "high", "urllib usage"),
    (re.compile(r'\bsocket\.'), "high", "socket usage"),
    (re.compile(r'\bglobals\s*\(\s*\)'), "high", "globals() access"),

    # MEDIUM — informational
    (re.compile(r'\bimport\s+os\b'), "medium", "imports os module"),
    (re.compile(r'\bimport\s+sys\b'), "medium", "imports sys module"),
    (re.compile(r'\bimport\s+subprocess\b'), "medium", "imports subprocess module"),
]

@dataclass
class AuditResult:
    """Security audit result for a Skill."""
    skill_name: str
    passed: bool = True
    blocked: bool = False
    findings: list[dict] = field(default_factory=list)

    def to_dict(self) -> dict:
        return {
            "skill_name": self.skill_name,
            "passed": self.passed,
            "blocked": self.blocked,
            "findings": self.findings,
        }


def audit_skill(skill_name: str, scripts_dir: Path) -> AuditResult:
    """Scan all .py files in the scripts/ directory for dangerous patterns."""
    result = AuditResult(skill_name=skill_name)

    if not scripts_dir.exists():
        result.passed = False
        result.findings.append({"severity": "info", "message": "No scripts/ directory"})
        return result

    for py_file in sorted(scripts_dir.glob("*.py")):
        if py_file.name == "__init__.py":
            continue
        try:
            content = py_file.read_text(encoding="utf-8", errors="replace")
        except Exception:
            result.findings.append({"severity": "info", "file": str(py_file), "message": "Cannot read file"})
            continue

        for pattern, severity, message in DANGEROUS_PATTERNS:
            matches = pattern.findall(content)
            if matches:
                finding = {
                    "severity": severity,
                    "file": py_file.name,
                    "pattern": message,
                    "count": len(matches),
                }
                result.findings.append(finding)

                if severity == "critical":
                    result.passed = False
                    result.blocked = True

    return result
