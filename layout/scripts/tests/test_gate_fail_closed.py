#!/usr/bin/env python3
"""WP-02/WP-04 regression: gate steps mount unconditionally; soul pin check fails closed.

shortcut: 负例走内存 fixture，不做真实脚本改名（改名会并发干扰其它 gate 运行）。
"""

from __future__ import annotations

import json
import sys
import tempfile
import unittest
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[3]
sys.path.insert(0, str(PROJECT_ROOT / "scripts"))

import gate as gate_mod  # noqa: E402  # pyright: ignore[reportMissingImports]
import check_soul_contracts_pin as pin_check  # noqa: E402  # pyright: ignore[reportMissingImports]
import repin_soul_contracts as pin_repin  # noqa: E402  # pyright: ignore[reportMissingImports]

UNCONDITIONAL = [
    "workflow-orchestration-check",
    "workflow-single-source-check",
    "sanbao-contract-snapshot-check",
    "sanbao-market-compiler-check",
    "s5-contract-coverage-check",
    "xpert-exam-packs-check",
    "soul-contracts-pin-check",
    "seller-sanitization-rules-check",
    "soul-capability-reference-check",
    "capability-supply-map-check",
    "docs-scale-consistency",
    "admission-ledger-check",
    "store-workflow-pack-check",
    "s5-contract-tests",
    "shared-tests",
    "store-workflow-pack-tests",
]


class TestGateFailClosed(unittest.TestCase):
    def test_all_governance_steps_mounted_unconditionally(self) -> None:
        steps = gate_mod.build_steps("python3", "python3", Path("/tmp"))
        names = [n for n, *_ in steps]
        for expected in UNCONDITIONAL:
            self.assertIn(expected, names, f"{expected} must always be mounted (fail-closed)")

    def test_missing_script_fails_not_skips(self) -> None:
        ok, _, _ = gate_mod._run_step(["python3", "scripts/definitely_absent_gate_step.py"])
        self.assertFalse(ok)

    def test_s5_tests_discovered(self) -> None:
        found = gate_mod.discover_s5_contract_tests(PROJECT_ROOT)
        self.assertGreaterEqual(len(found), 72, "72 canonical skills must each carry test_s5_contract.py")

    def test_zero_s5_tests_mounts_failing_step(self) -> None:
        steps = gate_mod.build_steps("python3", "python3", Path("/tmp"), s5_tests=[])
        step = next(s for s in steps if s[0] == "s5-contract-tests")
        ok, _, _ = gate_mod._run_step(step[1], cwd=step[2], env_extra=step[3])
        self.assertFalse(ok, "0 discovered S5 tests must FAIL, never silently pass")


class TestSoulContractsPin(unittest.TestCase):
    def _make_soul(
        self,
        root: Path,
        *,
        pin_format: str = "sage-contracts-pin-v1",
        contract_epoch: str | None = None,
        compatibility_matrix_ref: str | None = None,
    ) -> Path:
        cdir = root / "docs" / "contracts"
        (cdir / "bindings").mkdir(parents=True)
        (cdir / "README.md").write_text("not locked\n")
        (cdir / "a.schema.json").write_text('{"v":1}\n')
        (cdir / "bindings" / "b.v1.json").write_text('{"v":2}\n')
        contracts = [
            {"file": "docs/contracts/a.schema.json", "kind": "schema", "sha256": pin_repin.sha256_file(cdir / "a.schema.json")},
            {"file": "docs/contracts/bindings/b.v1.json", "kind": "binding", "sha256": pin_repin.sha256_file(cdir / "bindings" / "b.v1.json")},
        ]
        pin_doc: dict[str, object] = {"pin_format": pin_format, "generated_at": "x", "contracts": contracts}
        if contract_epoch is not None:
            pin_doc["contract_epoch"] = contract_epoch
        if compatibility_matrix_ref is not None:
            pin_doc["compatibility_matrix_ref"] = compatibility_matrix_ref
        (cdir / "contracts-pin.json").write_text(json.dumps(pin_doc) + "\n")
        return root

    def test_repin_then_check_green(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            soul = self._make_soul(Path(td) / "soul")
            out = Path(td) / "contracts-pin.json"
            self.assertEqual(pin_repin.repin(soul, out), [])
            rc, msgs = pin_check.check(out)
            self.assertEqual(rc, 0, msgs)
            self.assertTrue(any("2 pinned" in m for m in msgs))

    def test_repin_v1_1_preserves_epoch_and_relative_path(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            soul = self._make_soul(
                Path(td) / "soul",
                pin_format="sage-contracts-pin-v1.1",
                contract_epoch="1.6",
                compatibility_matrix_ref="docs/contracts/registries/sage-compatibility-matrix-v1.json",
            )
            out = Path(td) / "contracts-pin.json"
            self.assertEqual(pin_repin.repin(soul, out), [])
            raw = out.read_text(encoding="utf-8")
            self.assertNotIn("/" + "Users" + "/", raw)
            pin_doc = json.loads(raw)
            self.assertEqual(pin_doc["pin_format"], "sage-contracts-pin-v1.1")
            self.assertEqual(pin_doc["contract_epoch"], "1.6")
            self.assertEqual(
                pin_doc["compatibility_matrix_ref"],
                "docs/contracts/registries/sage-compatibility-matrix-v1.json",
            )
            self.assertEqual(pin_doc["soul_repo"], "Sage-Native-soul")
            self.assertEqual(pin_doc["soul_repo_path"], "soul")
            rc, msgs = pin_check.check(out)
            self.assertEqual(rc, 0, msgs)
            self.assertTrue(any("2 pinned" in m for m in msgs))

    def test_sha_tamper_fails(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            soul = self._make_soul(Path(td) / "soul")
            out = Path(td) / "contracts-pin.json"
            pin_repin.repin(soul, out)
            (soul / "docs" / "contracts" / "a.schema.json").write_text('{"v":999}\n')
            rc, msgs = pin_check.check(out)
            self.assertEqual(rc, 1)
            self.assertTrue(any("a.schema.json" in m and "drift" in m for m in msgs), msgs)

    def test_new_unlocked_file_fails(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            soul = self._make_soul(Path(td) / "soul")
            out = Path(td) / "contracts-pin.json"
            pin_repin.repin(soul, out)
            (soul / "docs" / "contracts" / "new.schema.json").write_text('{"v":3}\n')
            rc, msgs = pin_check.check(out)
            self.assertEqual(rc, 1)
            self.assertTrue(any("unpinned" in m for m in msgs), msgs)

    def test_absent_soul_tree_skips_explicitly(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            soul = self._make_soul(Path(td) / "soul")
            out = Path(td) / "contracts-pin.json"
            pin_repin.repin(soul, out)
            rc, msgs = pin_check.check(out, soul_root_override=str(Path(td) / "nowhere"))
            self.assertEqual(rc, 0)
            self.assertTrue(any(m.startswith("SKIP") for m in msgs), msgs)

    def test_repin_detects_drift_before_writing(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            soul = self._make_soul(Path(td) / "soul")
            (soul / "docs" / "contracts" / "a.schema.json").write_text('{"v":999}\n')
            out = Path(td) / "contracts-pin.json"
            errors = pin_repin.repin(soul, out)
            self.assertTrue(any("sha drift" in e for e in errors), errors)
            self.assertFalse(out.exists(), "drifted soul tree must not be pinned")


if __name__ == "__main__":
    unittest.main()
