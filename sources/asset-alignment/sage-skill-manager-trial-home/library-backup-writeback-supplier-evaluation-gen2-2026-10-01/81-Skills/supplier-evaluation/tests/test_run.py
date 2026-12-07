#!/usr/bin/env python3
"""
供应商评估 - CLI 与工厂/评估器测试（标准库 unittest）

运行（技能根目录）：
    python3 -B -m unittest discover -s tests

注：`tests/test_base_source_fallback.py` 覆盖数据源降级诊断；本文件覆盖
CLI 评分/排名/清单、evaluator/工厂链路（此前 factory→evaluator 断裂）与身份契约。
"""
import importlib.util
import json
import os
import re
import subprocess
import sys
import tempfile
import types
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
RUN_PY = ROOT / "scripts" / "run.py"
DATA_SOURCES_DIR = ROOT / "references" / "data_sources"
PACKAGE_NAME = "supplier_data_sources_under_test"


def load_data_source_module(module_name: str):
    """把 data_sources 目录装进合成包（支持包内相对导入），返回子模块。"""
    if PACKAGE_NAME not in sys.modules:
        package = types.ModuleType(PACKAGE_NAME)
        package.__path__ = [str(DATA_SOURCES_DIR)]  # type: ignore[attr-defined]
        sys.modules[PACKAGE_NAME] = package

    full_name = f"{PACKAGE_NAME}.{module_name}"
    if full_name in sys.modules:
        return sys.modules[full_name]
    spec = importlib.util.spec_from_file_location(
        full_name, DATA_SOURCES_DIR / f"{module_name}.py")
    module = importlib.util.module_from_spec(spec)
    sys.modules[full_name] = module
    assert spec.loader is not None
    spec.loader.exec_module(module)
    return module


def run_cli(*args: str) -> subprocess.CompletedProcess:
    return subprocess.run(
        [sys.executable, "-B", str(RUN_PY), *args],
        capture_output=True, text=True, cwd=ROOT, timeout=60,
        stdin=subprocess.DEVNULL,
    )


class TestCli(unittest.TestCase):
    def test_single_supplier_score(self):
        result = run_cli("--supplier", '{"name":"ACME","quality_capability":85}')
        self.assertEqual(result.returncode, 0, result.stderr)
        payload = json.loads(result.stdout)
        self.assertEqual(payload.get("name"), "ACME")
        self.assertIn("composite_score", payload)

    def test_rank_suppliers(self):
        result = run_cli("--suppliers", '[{"name":"S1","quality_capability":80},{"name":"S2","quality_capability":92}]')
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertLessEqual(result.stdout.find("S2"), result.stdout.find("S1"))

    def test_audit_checklist(self):
        result = run_cli("--audit-checklist", "--supplier-type", "factory", "--risk-level", "high")
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertGreater(len(json.loads(result.stdout)), 0)

    def test_bad_json_clean_error(self):
        result = run_cli("--supplier", "{ not json")
        self.assertEqual(result.returncode, 1)
        self.assertNotIn("Traceback", result.stderr)


class TestEvaluatorWiring(unittest.TestCase):
    """factory.create_supplier_evaluator() 此前因缺 evaluator 模块而 ImportError。"""

    def test_evaluator_class_exists_and_works(self):
        evaluator_mod = load_data_source_module("evaluator")
        factory = load_data_source_module("factory")
        # factory 默认缓存写在 CWD 下的 .cache/：测试期间切到临时目录，避免运行期产物落进技能包
        old_cwd = Path.cwd()
        with tempfile.TemporaryDirectory() as tmp:
            os.chdir(tmp)
            try:
                evaluator = factory.create_supplier_evaluator()
            finally:
                os.chdir(old_cwd)
        self.assertIsInstance(evaluator, evaluator_mod.SupplierEvaluator)
        scored = evaluator.evaluate({"name": "ACME", "quality_capability": 85})
        self.assertIn("composite_score", scored)
        checklist = evaluator.checklist("factory", "high")
        self.assertTrue(checklist)

    def test_fetch_falls_back_to_mock(self):
        factory = load_data_source_module("factory")
        evaluator = factory.create_supplier_evaluator(use_cache=False)
        fetched = evaluator.fetch("演示供应商")
        self.assertEqual(fetched["source"], "mock_enterprise")
        self.assertIsNotNone(fetched["data"])


class TestIdentityContract(unittest.TestCase):
    def test_identity(self):
        skill = (ROOT / "SKILL.md").read_text(encoding="utf-8")
        front = skill.split("---", 2)[1]
        name = re.search(r"^name:\s*(\S+)\s*$", front, re.M).group(1)
        version = re.search(r'^version:\s*"?([^"\n]+?)"?\s*$', front, re.M).group(1)
        self.assertEqual(name, "supplier-evaluation")
        manifest = (ROOT / ".skill-meta" / "manifest.yaml").read_text(encoding="utf-8")
        self.assertIn("name: supplier-evaluation", manifest)
        self.assertIn(f'version: "{version}"', manifest)
        self.assertIn(f"**v{version}**", skill)

    def test_no_old_ecosystem_ids(self):
        for rel in ("SKILL.md", "README.md"):
            text = (ROOT / rel).read_text(encoding="utf-8")
            self.assertNotIn("scm-inventory-forecaster", text)
            self.assertNotIn("scm-logistics-optimizer", text)


if __name__ == "__main__":
    unittest.main()
