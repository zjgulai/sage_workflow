"""skill-evaluator 的 CLI、身份与包卫生测试。

运行（技能根目录）：
    python3 -B -m unittest discover -s tests
"""

from __future__ import annotations

import os
import re
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
RUN_PY = ROOT / "scripts" / "run.py"
VALIDATE_PY = ROOT / "scripts" / "validate-skill.py"
SKILL_MD = ROOT / "SKILL.md"
MANIFEST = ROOT / ".skill-meta" / "manifest.yaml"


def run_script(script: Path, *args: str) -> subprocess.CompletedProcess:
    env = dict(os.environ)
    env["PYTHONDONTWRITEBYTECODE"] = "1"
    return subprocess.run([sys.executable, "-B", str(script), *args],
                          capture_output=True, text=True, env=env, timeout=60)


def make_valid_skill(root: Path) -> Path:
    skill = root / "demo-skill"
    skill.mkdir(parents=True)
    (skill / "SKILL.md").write_text(
        "---\n"
        "name: demo-skill\n"
        "description: 用于测试的示例技能。\n"
        "version: \"1.0.0\"\n"
        "license: MIT\n"
        "last_updated: \"2026-09-30\"\n"
        "complexity: \"standard\"\n"
        "---\n\n"
        "# 演示\n\n这是用于测试的正文。\n",
        encoding="utf-8")
    (skill / "README.md").write_text("# 演示\n", encoding="utf-8")
    return skill


class SkillEvaluatorTests(unittest.TestCase):
    def test_identity_is_unified(self):
        # 目录名在候选期带 -gen1 后缀（写回时由 rename 执行器对齐成 skill-evaluator），
        # 这里只断言 SKILL 与 manifest 两侧一致。
        front = SKILL_MD.read_text(encoding="utf-8").split("---", 2)[1]
        name = re.search(r"^name:\s*(.+)$", front, re.M).group(1).strip()
        self.assertEqual(name, "skill-evaluator")
        self.assertIn('title: "Skill评估师"', front)
        self.assertIn('version: "2.2.0"', front)
        manifest = MANIFEST.read_text(encoding="utf-8")
        self.assertIn("name: skill-evaluator", manifest)
        self.assertIn("display_name: Skill评估师", manifest)
        self.assertIn('version: "2.2.0"', manifest)

    def test_scripts_are_disclosed_in_skill(self):
        body = SKILL_MD.read_text(encoding="utf-8")
        for needle in ("scripts/validate-skill.py", "scripts/run.py"):
            self.assertIn(needle, body, f"SKILL.md 未披露 {needle}")

    def test_run_py_behaviors(self):
        # 候选目录名带 -gen1 后缀，run.py 的 name==目录名 检查会（正确地）报错；
        # 因此对真身的正例改在临时目录里以规范目录名建一份最小包来跑。
        with tempfile.TemporaryDirectory() as tmp:
            ok = run_script(RUN_PY, str(make_valid_skill(Path(tmp))))
            self.assertEqual(ok.returncode, 0, ok.stdout + ok.stderr)
            self.assertIn("静态验证通过", ok.stdout)
        missing = run_script(RUN_PY, "/nonexistent/skill")
        self.assertEqual(missing.returncode, 2)
        self.assertNotIn("Traceback", missing.stdout + missing.stderr)
        with tempfile.TemporaryDirectory() as tmp:
            bad = Path(tmp) / "bad-skill"
            bad.mkdir()
            (bad / "SKILL.md").write_text("---\nname: bad-skill\n---\n\n# x\n", encoding="utf-8")
            failed = run_script(RUN_PY, str(bad))
            self.assertEqual(failed.returncode, 1)
            self.assertIn("未通过", failed.stdout)

    def test_validate_skill_py_behaviors(self):
        ok = run_script(VALIDATE_PY, str(ROOT))
        self.assertEqual(ok.returncode, 0, ok.stdout + ok.stderr)
        usage = run_script(VALIDATE_PY)
        self.assertEqual(usage.returncode, 2)
        with tempfile.TemporaryDirectory() as tmp:
            skill = make_valid_skill(Path(tmp))
            clean = run_script(VALIDATE_PY, str(skill))
            self.assertEqual(clean.returncode, 0, clean.stdout + clean.stderr)

    def test_package_hygiene(self):
        offenders = []
        for path in sorted(ROOT.rglob("*")):
            rel = str(path.relative_to(ROOT))
            if "__pycache__" in path.parts:
                offenders.append(rel)
                continue
            if path.is_dir() and rel not in ("tests",) and not any(path.iterdir()):
                offenders.append(f"空目录: {rel}")
        # 本文件自身列出了这些串作为搜索模式——跳过自己，避免负控自命中。
        self_path = Path(__file__).resolve()
        for needle in (".doctor-backup", "lute-skills-eval", "lute-skills-opt"):
            for path in sorted(ROOT.rglob("*")):
                if not path.is_file() or path.resolve() == self_path:
                    continue
                if path.suffix in {".md", ".py", ".yaml", ".yml", ".json"}:
                    if needle in path.read_text(encoding="utf-8", errors="ignore"):
                        offenders.append(f"{path.relative_to(ROOT)} 含旧标识 {needle}")
        self.assertEqual(offenders, [], f"包卫生问题: {offenders}")


if __name__ == "__main__":
    unittest.main()
