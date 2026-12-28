"""Locating bundled assets, frozen or not.

Under PyInstaller the package is unpacked to a temporary/bundle directory and a module's
__file__ no longer points at a real folder on disk, so paths derived from it silently fail.
sys._MEIPASS is the bundle root for both --onedir and --onefile builds.
"""

from __future__ import annotations

import os
import sys

_PACKAGE_RELATIVE = os.path.join("sijia_merge", "ui", "assets")


def asset_dir() -> str:
    bundle = getattr(sys, "_MEIPASS", None)
    if bundle:
        return os.path.join(bundle, _PACKAGE_RELATIVE)
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")


def asset_path(name: str) -> str:
    return os.path.join(asset_dir(), name)


def asset_url(name: str) -> str:
    """QSS url() needs forward slashes on every platform, Windows included."""
    return asset_path(name).replace(os.sep, "/")
