"""Stable application paths for LOA Monitoring Tool."""

from __future__ import annotations

import os
import shutil
import sys

APP_ID = "LOAMonitoringTool"


def install_dir() -> str:
    """Directory containing the executable (or source tree in development)."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def user_data_dir() -> str:
    """Writable, version-independent storage for settings and authentication."""
    if not getattr(sys, "frozen", False):
        return install_dir()
    if sys.platform == "darwin":
        # A Mac .app is read-only and replaced on update; keep data per user.
        return os.path.join(os.path.expanduser("~"), "Library", "Application Support", APP_ID)
    local = os.environ.get("LOCALAPPDATA")
    if not local:
        local = os.path.join(os.path.expanduser("~"), "AppData", "Local")
    return os.path.join(local, APP_ID)


def ensure_user_data() -> str:
    path = user_data_dir()
    os.makedirs(path, exist_ok=True)
    if getattr(sys, "frozen", False):
        _migrate_legacy_data(path)
    return path


def data_file(name: str) -> str:
    return os.path.join(ensure_user_data(), name)


def _migrate_legacy_data(destination: str) -> None:
    """Copy data from old portable builds once; never overwrite newer user data."""
    sources = [install_dir()]
    bundled = getattr(sys, "_MEIPASS", "")
    if bundled and os.path.normcase(bundled) != os.path.normcase(sources[0]):
        sources.append(bundled)
    for name in ("app_settings.json", "dataverse_config.json", ".dv_token_cache.bin", "entry_logs_cache.json"):
        new_path = os.path.join(destination, name)
        if os.path.exists(new_path):
            continue
        for source in sources:
            if os.path.normcase(source) == os.path.normcase(destination):
                continue
            candidates = [name]
            copied = False
            for candidate in candidates:
                old_path = os.path.join(source, candidate)
                if os.path.isfile(old_path):
                    try:
                        shutil.copy2(old_path, new_path)
                    except OSError:
                        pass
                    copied = True
                    break
            if copied:
                break

