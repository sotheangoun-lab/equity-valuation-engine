"""Settings loading (config/settings.yaml + .env overrides)."""
from __future__ import annotations

import os
from pathlib import Path
from typing import Any

import yaml

PROJECT_ROOT = Path(__file__).resolve().parents[2]
CONFIG_DIR = PROJECT_ROOT / "config"


def _load_dotenv() -> None:
    try:
        from dotenv import load_dotenv
    except ImportError:  # optional dependency
        return
    load_dotenv(PROJECT_ROOT / ".env")


def load_yaml(path: Path) -> dict[str, Any]:
    with open(path, "r", encoding="utf-8") as fh:
        return yaml.safe_load(fh) or {}


def load_settings(path: Path | None = None, root: Path | None = None) -> dict[str, Any]:
    """Load settings.yaml, apply environment overrides and resolve paths against the project root."""
    _load_dotenv()
    root = Path(root) if root else PROJECT_ROOT
    settings = load_yaml(Path(path) if path else root / "config" / "settings.yaml")

    if os.getenv("SEC_USER_AGENT"):
        settings["sec"]["user_agent"] = os.environ["SEC_USER_AGENT"]
    settings.setdefault("macro", {})["fred_api_key"] = os.getenv("FRED_API_KEY") or None

    settings["_root"] = root
    settings["_paths"] = {
        "cache_dir": root / settings["sec"]["cache_dir"],
        "db": root / settings["database"]["path"],
        "output_dir": root / settings["export"]["output_dir"],
        "line_items": root / "config" / "line_items.yaml",
        "overrides_dir": root / "config" / "overrides",
    }
    return settings
