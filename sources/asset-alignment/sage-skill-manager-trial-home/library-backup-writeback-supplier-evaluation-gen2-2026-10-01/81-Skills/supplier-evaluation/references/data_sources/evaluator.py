"""
供应商评估器（工厂的落地实现）。

`factory.create_supplier_evaluator()` 需要一个 `SupplierEvaluator` 类：本模块补上它，
把数据源取数与评分/清单逻辑接到 `scripts/core.py`（文件路径加载，避免包边界耦合）。

设计：
- 取数：按 sources 字典顺序尝试可用数据源（DataSourceUnavailableError 时 fallback）；
- 评分：委托 core.score_supplier / core.generate_audit_checklist；
- 不访问网络：数据源是否出境由其自身配置决定（1618/registry 无凭据会自行报错）。
"""
from __future__ import annotations

import importlib.util
from pathlib import Path
from typing import Any, Optional

from .base_source import BaseSupplierDataSource

_CORE_PATH = Path(__file__).resolve().parents[2] / "scripts" / "core.py"


def _load_core():
    spec = importlib.util.spec_from_file_location("supplier_eval_core", _CORE_PATH)
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(module)
    return module


class SupplierEvaluator:
    """供应商评估器：负责取数（可选缓存）+ 评分 + 验厂清单。"""

    def __init__(self, sources: dict[str, BaseSupplierDataSource],
                 cache: Optional[Any] = None):
        self.sources = sources or {}
        self.cache = cache
        self._core = _load_core()

    def fetch(self, supplier_name: str) -> dict[str, Any]:
        """按顺序尝试各数据源取数；全部不可用时抛出最后一个错误。"""
        if self.cache is not None:
            cached = self.cache.get(supplier_name)
            if cached is not None:
                return {"source": "cache", "data": cached}

        last_error: Optional[Exception] = None
        for name, source in self.sources.items():
            try:
                data = source.fetch_supplier_info(supplier_name)
                if data is None:
                    continue
                if self.cache is not None:
                    self.cache.set(supplier_name, data)
                return {"source": name, "data": data}
            except Exception as exc:  # DataSourceUnavailableError 等
                last_error = exc
                continue
        if last_error is not None:
            raise last_error
        raise RuntimeError("未配置任何数据源：请传入 mock_enterprise 或配置 API 凭据")

    def evaluate(self, profile: dict[str, Any],
                 weights: dict[str, float] | None = None) -> dict[str, Any]:
        """对供应商画像做多维度评分（0~100 分 + 分级）。"""
        return self._core.score_supplier(profile, weights)

    def checklist(self, supplier_type: str, risk_level: str) -> list[str]:
        """生成验厂检查清单。"""
        return self._core.generate_audit_checklist(supplier_type, risk_level)
