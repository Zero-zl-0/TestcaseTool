"""运行时路径、日志与用户设置的轻量辅助。"""

from __future__ import annotations

import ctypes
import json
import logging
import os
import sys
import tempfile
from logging.handlers import RotatingFileHandler
from pathlib import Path
from typing import Any

_SETTINGS_DEFAULT: dict[str, Any] = {
    "headers": [],
    "open_after_export": True,
    "last_input_dir": "",
    "last_output_dir": "",
    "last_export_path": "",
}


def app_data_dir() -> Path:
    """可写的用户配置目录。"""

    base = os.environ.get("APPDATA") or os.environ.get("LOCALAPPDATA")
    if base:
        path = Path(base) / "XMindTestCaseConverter"
    else:
        path = Path(tempfile.gettempdir()) / "XMindTestCaseConverter"
    try:
        path.mkdir(parents=True, exist_ok=True)
    except OSError:
        path = Path(tempfile.gettempdir()) / "XMindTestCaseConverter"
        path.mkdir(parents=True, exist_ok=True)
    return path


SETTINGS_PATH = app_data_dir() / "settings.json"
LOG_PATH = app_data_dir() / "app.log"


def setup_logging() -> logging.Logger:
    logger = logging.getLogger("xmind2case")
    if logger.handlers:
        return logger
    logger.setLevel(logging.INFO)
    try:
        handler = RotatingFileHandler(
            LOG_PATH,
            maxBytes=1024 * 1024,
            backupCount=2,
            encoding="utf-8",
        )
        handler.setFormatter(
            logging.Formatter("%(asctime)s [%(levelname)s] %(message)s")
        )
        logger.addHandler(handler)
    except OSError:
        logger.addHandler(logging.NullHandler())
    return logger


def load_settings() -> dict[str, Any]:
    settings = dict(_SETTINGS_DEFAULT)
    try:
        raw = json.loads(SETTINGS_PATH.read_text(encoding="utf-8"))
        if isinstance(raw, dict):
            if isinstance(raw.get("headers"), list):
                settings["headers"] = [
                    str(item) for item in raw["headers"] if isinstance(item, str)
                ]
            settings["open_after_export"] = bool(
                raw.get("open_after_export", settings["open_after_export"])
            )
            for key in ("last_input_dir", "last_output_dir", "last_export_path"):
                if isinstance(raw.get(key), str):
                    settings[key] = raw[key]
    except (OSError, ValueError, TypeError):
        pass
    return settings


def save_settings(settings: dict[str, Any]) -> None:
    try:
        temp = SETTINGS_PATH.with_suffix(".json.tmp")
        temp.write_text(
            json.dumps(settings, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        os.replace(temp, SETTINGS_PATH)
    except OSError:
        # 设置保存失败不应影响正常使用
        pass


def enable_windows_dpi_awareness() -> None:
    if os.name != "nt":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def resource_path(relative: str) -> Path:
    """兼容源码运行与 PyInstaller 单文件运行。"""

    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent.parent))
    return base / relative


def open_local_path(path: Path) -> None:
    if os.name == "nt":
        os.startfile(str(path))  # type: ignore[attr-defined]
        return
    import subprocess

    command = ["open", str(path)] if sys.platform == "darwin" else ["xdg-open", str(path)]
    subprocess.Popen(command)
