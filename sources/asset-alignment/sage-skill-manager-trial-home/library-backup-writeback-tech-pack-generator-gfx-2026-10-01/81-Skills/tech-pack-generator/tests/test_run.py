"""tech-pack-generator 的 CLI 与包卫生测试。

运行（技能根目录）：
    python3 -B -m unittest discover -s tests
"""

from __future__ import annotations

import json
import os
import re
import subprocess
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
RUN_PY = ROOT / "scripts" / "run.py"
SKILL_MD = ROOT / "SKILL.md"
MANIFEST = ROOT / ".skill-meta" / "manifest.yaml"
FIXTURE = ROOT / "tests" / "fixtures" / "baby-bowl-spec.json"


def run_cli(*args: str) -> subprocess.CompletedProcess:
    env = dict(os.environ)
    env["PYTHONDONTWRITEBYTECODE"] = "1"
    return subprocess.run(
        [sys.executable, "-B", str(RUN_PY), *args],
        capture_output=True, text=True, env=env, cwd=ROOT, timeout=60,
    )


class TechPackGeneratorRunTests(unittest.TestCase):
    def test_cli_runs_directly_and_reports(self):
        """直跑可用（双兼容导入回归）：文本报告含 DFM / 合规 / BOM 三段。"""
        result = run_cli("--spec", str(FIXTURE), "--material-type", "silicone", "--category", "feeding")
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn("DFM Review (6 checks)", result.stdout)
        self.assertIn("Compliance Checklist (16 items)", result.stdout)
        self.assertIn("Bill of Materials", result.stdout)

    def test_cli_json_fields(self):
        result = run_cli("--spec", str(FIXTURE), "--material-type", "silicone",
                         "--category", "feeding", "--format", "json")
        self.assertEqual(result.returncode, 0, result.stderr)
        d = json.loads(result.stdout)
        for key in ("product", "dfm_findings", "compliance_checklist", "bom",
                    "qa_template", "manufacturing_risk_summary", "config_used"):
            self.assertIn(key, d)
        self.assertEqual(d["product"]["name"], "母婴硅胶辅食碗")
        self.assertEqual(len(d["dfm_findings"]), 6)
        self.assertEqual(len(d["bom"]["bom"]), 2)

    def test_dfm_carries_real_spec_values(self):
        """已给值的字段不得报 not specified（DFM 规则表与分支口径回归）。"""
        result = run_cli("--spec", str(FIXTURE), "--material-type", "silicone",
                         "--category", "feeding", "--format", "json")
        d = json.loads(result.stdout)
        by_issue = {f["issue"]: f for f in d["dfm_findings"]}
        self.assertEqual(by_issue["de-molding_sticking"]["spec_value"], "1.0°")
        self.assertIn("corner 3mm", by_issue["tear_resistance"]["spec_value"])

    def test_cli_missing_spec_reports_error(self):
        result = run_cli("--spec", "/nonexistent/spec.json")
        self.assertEqual(result.returncode, 1)
        self.assertNotIn("Traceback", result.stderr)

    def test_identity_and_manifest(self):
        front = SKILL_MD.read_text(encoding="utf-8").split("---", 2)[1]
        name = re.search(r"^name:\s*(.+)$", front, re.M).group(1).strip()
        self.assertEqual(name, "tech-pack-generator")
        self.assertIn('title: "工艺包生成器"', front)
        self.assertIn('version: "2.2.0"', front)
        manifest = MANIFEST.read_text(encoding="utf-8")
        self.assertIn("name: tech-pack-generator", manifest)
        self.assertIn("display_name: 工艺包生成器", manifest)

    def test_package_hygiene(self):
        pattern = re.compile("/Us" + "ers/|/ho" + "me/")
        offenders = []
        for path in sorted(ROOT.rglob("*")):
            if "__pycache__" in path.parts:
                offenders.append(str(path.relative_to(ROOT)))
                continue
            if path.is_file() and path.suffix in {".md", ".py", ".yaml", ".yml", ".json", ".txt", ".csv"}:
                if pattern.search(path.read_text(encoding="utf-8", errors="ignore")):
                    offenders.append(str(path.relative_to(ROOT)))
        self.assertEqual(offenders, [], f"包卫生问题: {offenders}")


if __name__ == "__main__":
    unittest.main()
