"""Backend wrapper re-exporting the shared Sanbao Market compiler."""

from __future__ import annotations

import sys
from pathlib import Path

from app.core.config import get_settings

_REPO_ROOT = get_settings().repository_root
if str(_REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(_REPO_ROOT))

from skills._shared.market_compiler import (  # noqa: E402,F401
    ALL_LUTE_PREFIXES,
    LUTE_TO_SANBAO_BRIDGE,
    MAX_BUNDLE_FILE_CHARS,
    MAX_BUNDLE_FILES,
    MAX_BUNDLE_TOTAL_CHARS,
    MAX_COMPILED_MD_CHARS,
    SKILL_ID_RE,
    SKILL_INSTALL_PATH_RE,
    bridge_lute_to_sanbao,
    build_market_catalog,
    build_sanbao_bundle_zip,
    check_sovereignty_leaks,
    collect_sanbao_bundle_files,
    compile_self_contained_skill_md,
    sanitize_host_sovereignty,
)
from skills._shared.seller_sanitizer import (  # noqa: E402,F401  # pyright: ignore[reportMissingImports]
    sanitize_catalog_item,
    sanitize_seller_text,
    scan_seller_text,
)
