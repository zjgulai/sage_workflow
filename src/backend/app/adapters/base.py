from __future__ import annotations

from abc import ABC, abstractmethod
from dataclasses import dataclass, field
from typing import Optional


@dataclass
class AdapterResult:
    """Unified result type for all external API adapter calls."""

    success: bool
    data: dict = field(default_factory=dict)
    error: str = ""
    source: str = "mock"  # "mock" | "live"

    def to_dict(self) -> dict:
        return {
            "success": self.success,
            "data": self.data,
            "error": self.error,
            "source": self.source,
        }


class BaseAdapter(ABC):
    """Base class for all external API adapters.

    Subclasses implement concrete adapters for services like Amazon, Reddit,
    YouTube, etc.  By default adapters operate in *mock* mode so that
    development and test environments have zero external dependencies.  Pass a
    real *api_key* and set *use_mock=False* for production.
    """

    def __init__(self, api_key: str | None = None, use_mock: bool = True):
        self.api_key = api_key
        # Prefer mock unless the caller explicitly asks for live AND provides a key.
        self.use_mock = use_mock or not api_key

    # ------------------------------------------------------------------
    # Abstract methods -- every adapter must implement these.
    # ------------------------------------------------------------------

    @abstractmethod
    def search(self, query: str, **kwargs) -> AdapterResult:
        """Search the external service."""
        ...

    @abstractmethod
    def get_details(self, item_id: str, **kwargs) -> AdapterResult:
        """Get detailed information about an item."""
        ...
