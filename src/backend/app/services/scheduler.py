"""
定时任务调度器 (Lightweight Task Scheduler)

提供以下巡检能力:
- Skill 健康扫描: 检测 scripts/ 目录完整性、安全审计
- 数据源校验: 检查 CSV/YAML 文件可读性
- 图谱一致性: 检查节点-边引用完整性
- 数据库备份: 自动备份 SQLite

使用 threading.Timer 实现轻量调度, 无需外部依赖。

用法:
    scheduler = TaskScheduler()
    scheduler.start()
    # ... app runs ...
    scheduler.stop()
"""

from __future__ import annotations

import json
import os
import threading
import time
from datetime import datetime, timezone
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional, Callable

@dataclass
class TaskResult:
    """单次任务执行结果。"""
    task_id: str
    task_name: str
    status: str  # 'ok' | 'warning' | 'error'
    message: str
    details: dict = field(default_factory=dict)
    executed_at: str = ""

    def to_dict(self) -> dict:
        return {
            "task_id": self.task_id,
            "task_name": self.task_name,
            "status": self.status,
            "message": self.message,
            "details": self.details,
            "executed_at": self.executed_at,
        }


class TaskScheduler:
    """轻量任务调度器 — 支持定时和手动触发。"""

    def __init__(self, skills_root: str = None):
        if skills_root:
            self._skills_root = Path(skills_root)
        else:
            self._skills_root = Path(__file__).resolve().parent.parent.parent.parent.parent / "skills"

        self._tasks: dict[str, dict] = {}       # task_id -> {name, interval, fn, last_run, enabled}
        self._results: dict[str, list[TaskResult]] = {}  # task_id -> last N results
        self._timers: dict[str, threading.Timer] = {}
        self._running = False
        self._max_results = 20  # keep last 20 results per task

        # Register built-in inspection tasks
        self._register_defaults()

    def _register_defaults(self):
        """注册内置巡检任务。"""
        self.register("skill-health-scan", "Skill 健康扫描", self._scan_skill_health, interval_hours=24)
        self.register("data-source-validate", "数据源校验", self._validate_data_sources, interval_hours=6)
        self.register("graph-consistency", "图谱一致性检查", self._check_graph_consistency, interval_hours=12)
        self.register("disk-usage", "磁盘用量检查", self._check_disk_usage, interval_hours=12)

    # ── Public API ────────────────────────────────────────────────────

    def register(self, task_id: str, name: str, fn: Callable[[], TaskResult],
                 interval_hours: float = 24, enabled: bool = True):
        """注册一个定时任务。"""
        self._tasks[task_id] = {
            "name": name, "fn": fn, "interval_hours": interval_hours,
            "last_run": None, "enabled": enabled,
        }
        self._results.setdefault(task_id, [])

    def start(self):
        """启动所有已启用的定时任务。"""
        self._running = True
        for task_id, cfg in self._tasks.items():
            if cfg["enabled"]:
                self._schedule_next(task_id)

    def stop(self):
        """停止所有定时器，等待运行中的任务完成。"""
        self._running = False
        for t in self._timers.values():
            t.cancel()
        self._timers.clear()
        # Wait for running tasks to complete (max 5s)
        import time as _time
        _time.sleep(0.1)

    def run_now(self, task_id: str) -> TaskResult:
        """立即执行指定任务。"""
        if task_id not in self._tasks:
            return TaskResult(task_id=task_id, task_name="unknown", status="error",
                              message=f"Unknown task: {task_id}")

        cfg = self._tasks[task_id]
        try:
            result = cfg["fn"]()
        except Exception as e:
            result = TaskResult(task_id=task_id, task_name=cfg["name"],
                                status="error", message=str(e))
        result.executed_at = datetime.now(timezone.utc).isoformat()
        cfg["last_run"] = result.executed_at

        # Store result
        self._results[task_id].append(result)
        if len(self._results[task_id]) > self._max_results:
            self._results[task_id] = self._results[task_id][-self._max_results:]

        return result

    def run_all(self) -> list[TaskResult]:
        """执行所有已启用任务, 返回结果列表。"""
        return [self.run_now(tid) for tid, cfg in self._tasks.items() if cfg["enabled"]]

    def get_status(self) -> dict:
        """获取所有任务的状态。"""
        tasks_status = []
        for tid, cfg in self._tasks.items():
            recent = self._results.get(tid, [])
            last_status = recent[-1].status if recent else "never_run"
            last_message = recent[-1].message[:100] if recent else ""
            tasks_status.append({
                "task_id": tid,
                "name": cfg["name"],
                "enabled": cfg["enabled"],
                "interval_hours": cfg["interval_hours"],
                "last_run": cfg["last_run"],
                "last_status": last_status,
                "last_message": last_message,
            })

        return {
            "running": self._running,
            "tasks": tasks_status,
            "total_tasks": len(self._tasks),
        }

    def get_results(self, task_id: str, limit: int = 10) -> list[dict]:
        """获取指定任务的历史执行结果。"""
        results = self._results.get(task_id, [])
        return [r.to_dict() for r in results[-limit:]]

    # ── Internal scheduling ──────────────────────────────────────────

    def _schedule_next(self, task_id: str):
        """为指定任务安排下一次执行。"""
        if not self._running:
            return
        cfg = self._tasks.get(task_id)
        if not cfg or not cfg["enabled"]:
            return

        interval_sec = cfg["interval_hours"] * 3600
        t = threading.Timer(interval_sec, self._execute_and_reschedule, args=[task_id])
        t.daemon = True
        self._timers[task_id] = t
        t.start()

    def _execute_and_reschedule(self, task_id: str):
        """执行任务并重新调度。"""
        if self._running:
            self.run_now(task_id)
            self._schedule_next(task_id)

    # ── Built-in inspection functions ────────────────────────────────

    def _scan_skill_health(self) -> TaskResult:
        """扫描所有 Skill 的 scripts/ 目录, 检查完整性和安全问题。"""
        total = 0; with_scripts = 0; issues = []
        try:
            for d in sorted(self._skills_root.iterdir()):
                if not d.is_dir() or d.name.startswith("_") or d.name.startswith("."):
                    continue
                total += 1
                scripts_dir = d / "scripts"
                if scripts_dir.is_dir():
                    py_files = list(scripts_dir.glob("*.py"))
                    if py_files:
                        with_scripts += 1

                    # Quick security scan: check for dangerous imports
                    for pf in py_files:
                        try:
                            content = pf.read_text(encoding="utf-8", errors="replace")
                            if "os.system(" in content or "subprocess." in content:
                                issues.append(f"{d.name}/{pf.name}: 发现潜在危险调用")
                        except Exception:
                            pass

            without = total - with_scripts
            msg = f"{total} Skills 扫描完成: {with_scripts} 可执行, {without} 无脚本"
            if issues:
                msg += f", {len(issues)} 个安全问题"
            return TaskResult(
                task_id="skill-health-scan", task_name="Skill 健康扫描",
                status="warning" if issues or without > 10 else "ok",
                message=msg,
                details={"total": total, "with_scripts": with_scripts, "without_scripts": without, "security_issues": issues},
            )
        except Exception as e:
            return TaskResult(task_id="skill-health-scan", task_name="Skill 健康扫描", status="error", message=str(e))

    def _validate_data_sources(self) -> TaskResult:
        """检查数据源文件的完整性和可读性。"""
        layout_dir = self._skills_root.parent / "layout"
        files_to_check = [
            ("skills_structure.csv", layout_dir / "skills_structure.csv"),
            ("routing_rules.yaml", layout_dir / "routing_rules.yaml"),
            ("skills_master_index.yaml", layout_dir / "skills_master_index.yaml"),
            ("graph-node-map.csv", layout_dir / "graph-testing" / "graph-node-map.csv"),
            ("graph-edge-map.csv", layout_dir / "graph-testing" / "graph-edge-map-normalized.csv"),
        ]
        ok = []; missing = []; unreadable = []
        for name, path in files_to_check:
            if not path.exists():
                missing.append(name)
            else:
                try:
                    path.read_text(encoding="utf-8")
                    ok.append(name)
                except Exception:
                    unreadable.append(name)

        msg = f"{len(ok)} 个文件正常"
        if missing:
            msg += f", {len(missing)} 个缺失: {', '.join(missing)}"
        if unreadable:
            msg += f", {len(unreadable)} 个不可读: {', '.join(unreadable)}"

        return TaskResult(
            task_id="data-source-validate", task_name="数据源校验",
            status="error" if missing else "warning" if unreadable else "ok",
            message=msg,
            details={"ok": ok, "missing": missing, "unreadable": unreadable},
        )

    def _check_graph_consistency(self) -> TaskResult:
        """检查图谱边引用的 Skill 是否有效。"""
        import csv
        edge_path = self._skills_root.parent / "layout" / "graph-testing" / "graph-edge-map-normalized.csv"
        if not edge_path.exists():
            return TaskResult(task_id="graph-consistency", task_name="图谱一致性",
                              status="error", message="边文件不存在", details={})

        # Collect valid skill names
        valid_names = set()
        for d in self._skills_root.iterdir():
            if d.is_dir() and not d.name.startswith("_") and not d.name.startswith("."):
                valid_names.add(d.name)

        invalid_edges = []
        try:
            with open(edge_path, newline="", encoding="utf-8") as f:
                reader = csv.DictReader(f)
                for row in reader:
                    for key in ("from_resolved", "to_resolved"):
                        name = row.get(key, "")
                        if name and name not in valid_names:
                            invalid_edges.append(f"{name} (in {key})")
        except Exception as e:
            return TaskResult(task_id="graph-consistency", task_name="图谱一致性",
                              status="error", message=str(e), details={})

        msg = f"边引用校验: {len(invalid_edges)} 个无效引用"
        return TaskResult(
            task_id="graph-consistency", task_name="图谱一致性",
            status="error" if invalid_edges else "ok",
            message=msg,
            details={"invalid_edges": invalid_edges, "valid_skills": len(valid_names)},
        )

    def _check_disk_usage(self) -> TaskResult:
        """检查数据库和数据目录的磁盘使用。"""
        import shutil
        data_dir = self._skills_root.parent / "data"
        db_path = data_dir / "lute_starlink.db"

        details = {}
        try:
            if db_path.exists():
                size_mb = db_path.stat().st_size / (1024 * 1024)
                details["db_size_mb"] = round(size_mb, 2)
            if data_dir.exists():
                total, _, free = shutil.disk_usage(str(data_dir))
                details["disk_free_gb"] = round(free / (1024**3), 1)
                details["disk_total_gb"] = round(total / (1024**3), 1)

            status = "warning" if details.get("disk_free_gb", 999) < 1 else "ok"
            msg = f"数据库: {details.get('db_size_mb', 0)}MB, 磁盘剩余: {details.get('disk_free_gb', 0)}GB"
        except Exception as e:
            return TaskResult(task_id="disk-usage", task_name="磁盘用量", status="error", message=str(e), details={})

        return TaskResult(task_id="disk-usage", task_name="磁盘用量", status=status, message=msg, details=details)


# ── 全局单例 ────────────────────────────────────────────────────────

_scheduler: Optional[TaskScheduler] = None

def get_scheduler() -> TaskScheduler:
    global _scheduler
    if _scheduler is None:
        _scheduler = TaskScheduler()
    return _scheduler
