"""Persistent local configuration manager for NextGenAI Excel Contact Extractor."""

from __future__ import annotations

import json
import logging
import os
from dataclasses import asdict, dataclass
from pathlib import Path

logger = logging.getLogger(__name__)


def get_app_data_dir() -> Path:
    """Return the local user data directory for application config and logs."""
    local_app_data = os.environ.get("LOCALAPPDATA")
    base = Path(local_app_data) if local_app_data else Path.home()
    app_dir = base / "NextGenAI" / "ExcelContactExtractor"
    app_dir.mkdir(parents=True, exist_ok=True)
    return app_dir


def get_default_output_folder() -> str:
    """Return a sensible default folder on Windows without creating unexpected folders."""
    docs = Path.home() / "Documents"
    if docs.exists():
        return str(docs)
    desktop = Path.home() / "Desktop"
    if desktop.exists():
        return str(desktop)
    return str(Path.home())


@dataclass
class AppConfig:
    """Serializable user preferences."""

    last_output_folder: str = ""
    last_input_folder: str = ""
    theme: str = "dark"
    remove_duplicate_companies: bool = True
    auto_save_after_processing: bool = True

    def __post_init__(self) -> None:
        if not self.last_output_folder or not Path(self.last_output_folder).exists():
            self.last_output_folder = get_default_output_folder()
        if not self.last_input_folder or not Path(self.last_input_folder).exists():
            self.last_input_folder = get_default_output_folder()
        if self.theme not in ("dark", "light"):
            self.theme = "dark"


class ConfigManager:
    """Loads and saves AppConfig to a local JSON file."""

    def __init__(self, config_path: Path | None = None) -> None:
        self.config_path = config_path or (get_app_data_dir() / "config.json")

    def load(self) -> AppConfig:
        if not self.config_path.exists():
            cfg = AppConfig()
            self.save(cfg)
            return cfg
        try:
            data = json.loads(self.config_path.read_text(encoding="utf-8"))
            return AppConfig(
                last_output_folder=data.get("last_output_folder", ""),
                last_input_folder=data.get("last_input_folder", ""),
                theme=data.get("theme", "dark"),
                remove_duplicate_companies=bool(data.get("remove_duplicate_companies", True)),
                auto_save_after_processing=bool(data.get("auto_save_after_processing", True)),
            )
        except Exception as exc:
            logger.warning("Failed to read config (%s); resetting defaults.", exc)
            return AppConfig()

    def save(self, config: AppConfig) -> None:
        try:
            self.config_path.parent.mkdir(parents=True, exist_ok=True)
            self.config_path.write_text(
                json.dumps(asdict(config), indent=2),
                encoding="utf-8",
            )
        except Exception as exc:
            logger.error("Failed to save config: %s", exc)
