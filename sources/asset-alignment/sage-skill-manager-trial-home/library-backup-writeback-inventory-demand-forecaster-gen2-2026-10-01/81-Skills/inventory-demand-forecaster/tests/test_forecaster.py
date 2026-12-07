#!/usr/bin/env python3
"""run.py CLI 自测：纯标准库直跑（无 pandas）+ 预测/安全库存/大促倍数读数钉死。

运行：在包根目录执行 `python3 -B -m unittest discover -s tests`
"""

from __future__ import annotations

import importlib.util
import json
import subprocess
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SCRIPT = ROOT / "scripts" / "run.py"
SAMPLE = ROOT / "examples" / "sample-data.csv"


def load_core():
    spec = importlib.util.spec_from_file_location("idf_core", ROOT / "scripts" / "core.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


CORE = load_core()


class ForecasterTest(unittest.TestCase):
    def _run(self, *args: str) -> subprocess.CompletedProcess:
        # 子进程必须带 -B：否则 Python 会写 __pycache__ 进包
        return subprocess.run([sys.executable, "-B", str(SCRIPT), *args], capture_output=True, text=True)

    def test_runs_without_pandas_and_pins_readings(self) -> None:
        """CLI 不再硬依赖 pandas：没有 pandas 也要跑出完整补货计划。"""
        proc = self._run("--input", str(SAMPLE), "--product-id", "SKU-001",
                         "--lead-time", "7", "--periods", "30")
        self.assertEqual(proc.returncode, 0, proc.stderr)
        report = json.loads(proc.stdout)
        self.assertEqual(report["summary"], {
            "avg_forecast": 481.5, "forecast_total": 14445.0, "safety_stock": 162.06,
            "reorder_point": 3532.56, "economic_order_quantity": 1325.7, "days_cover": 0.0,
        })
        self.assertEqual(report["forecast"]["forecast_values"][:2], [481.5, 481.5])
        self.assertIn(report["recommendation"], ("需立即补货", "需补货"))

    def test_safety_only_and_service_level(self) -> None:
        proc = self._run("--input", str(SAMPLE), "--product-id", "SKU-001",
                         "--lead-time", "14", "--service-level", "0.99", "--safety-only")
        self.assertEqual(proc.returncode, 0, proc.stderr)
        payload = json.loads(proc.stdout)
        self.assertEqual(payload["safety_stock"], 324.07)
        self.assertEqual(payload["z_score"], 2.326)          # 99% 服务水平

    def test_promo_multiplier_scales_the_plan(self) -> None:
        """大促倍数（文档里的用法）必须真的被支持并整体放大预测。"""
        base = self._run("--input", str(SAMPLE), "--product-id", "SKU-001", "--lead-time", "7", "--periods", "30")
        promo = self._run("--input", str(SAMPLE), "--product-id", "SKU-001", "--lead-time", "7",
                          "--periods", "30", "--promo-multiplier", "3.5")
        self.assertEqual(promo.returncode, 0, promo.stderr)
        base_report, promo_report = json.loads(base.stdout), json.loads(promo.stdout)
        self.assertEqual(promo_report["forecast"]["promo_multiplier"], 3.5)
        self.assertAlmostEqual(promo_report["summary"]["avg_forecast"],
                               round(base_report["summary"]["avg_forecast"] * 3.5, 2), places=2)
        self.assertIn("大促倍数", promo_report["forecast"]["note"])

    def test_dual_shape_input_and_errors(self) -> None:
        rows = CORE.read_sales_rows(str(SAMPLE))
        self.assertEqual(len(rows), 30)
        self.assertEqual(CORE.quantity_history(rows), CORE.quantity_history(rows)[:30])
        # 行列表形态可直接进管线（等同 CLI 的兜底路径）
        plan = CORE.generate_replenishment_plan(rows, "SKU-001", 7)
        self.assertEqual(plan["summary"]["avg_forecast"], 481.5)
        with self.assertRaises(ValueError):
            CORE.quantity_history([])
        with self.assertRaises(ValueError):
            CORE.generate_replenishment_plan(rows, "SKU-001", 7, config={"promo_multiplier": 0})

        missing = self._run("--input", "/nonexistent/sales.csv", "--product-id", "SKU-001", "--lead-time", "7")
        self.assertEqual(missing.returncode, 1)
        bad_cols = self._run("--input", str(ROOT / "LICENSE"), "--product-id", "SKU-001", "--lead-time", "7")
        self.assertEqual(bad_cols.returncode, 1)


if __name__ == "__main__":
    unittest.main()
