#!/usr/bin/env python3
"""run.py CLI 自测：夹具 → 报告，数字钉死（改坏即红）。

运行：在包根目录执行 `python3 -B -m unittest discover -s tests`
"""

from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SCRIPT = ROOT / "scripts" / "run.py"
FIXTURE = ROOT / "tests" / "fixtures" / "site-metrics-sample.json"


class RunCliTest(unittest.TestCase):
    def _run(self, *args: str) -> subprocess.CompletedProcess:
        return subprocess.run([sys.executable, str(SCRIPT), *args], capture_output=True, text=True)

    def test_cli_produces_expected_report(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "audit.json"
            proc = self._run("--site-data", str(FIXTURE), "--format", "json", "--output", str(out))
            self.assertEqual(proc.returncode, 0, proc.stderr)
            report = json.loads(out.read_text(encoding="utf-8"))
            summary = report["summary"]
            self.assertEqual(summary["overall_health_pct"], 63)
            self.assertEqual(
                (summary["speed_score"], summary["mobile_score"], summary["crawl_score"], summary["index_score"]),
                (61, 40, 80, 80))
            self.assertEqual(summary["priority_fixes_count"], 11)
            counts = {issue["type"]: issue["count"] for issue in report["index_issues"]}
            self.assertEqual(counts.get("in_sitemap_not_indexed"), 6)
            self.assertEqual(counts.get("indexed_not_in_sitemap"), 6)
            self.assertIn("Sitemap", " ".join(report["robots_analysis"]["issues"]))

    def test_cli_writes_text_format(self) -> None:
        proc = self._run("--site-data", str(FIXTURE), "--format", "text")
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertIn("Technical SEO Audit Report", proc.stdout)
        self.assertIn("Overall Health: 63/100", proc.stdout)

    def test_cli_requires_site_data(self) -> None:
        proc = self._run()
        self.assertEqual(proc.returncode, 2)
        self.assertIn("--site-data", proc.stderr)

    def test_cli_missing_file_fails_with_message(self) -> None:
        proc = self._run("--site-data", "/nonexistent/site.json")
        self.assertEqual(proc.returncode, 1)
        self.assertIn("无法读取 --site-data", proc.stderr)


if __name__ == "__main__":
    unittest.main()
