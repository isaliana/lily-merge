"""The Sj mark, loaded from the shipped asset.

`tools/prepare_assets.py` turns assets/logo.png into these files: white knocked out to
transparency and trimmed, plus a square white-tiled icon that stays legible on a dark
Windows taskbar.
"""

from __future__ import annotations

from PySide6.QtCore import QRectF, Qt
from PySide6.QtGui import (
    QBrush,
    QColor,
    QIcon,
    QLinearGradient,
    QPainter,
    QPixmap,
)
from PySide6.QtWidgets import QFrame, QWidget

from .resources import asset_path

LOGO_PATH = asset_path("logo.png")
ICON_PATH = asset_path("icon.png")
HEADER_ART = asset_path("header.jpg")

_cache: dict[tuple[str, int], QPixmap] = {}


def _scaled(path: str, height: int) -> QPixmap:
    key = (path, height)
    if key not in _cache:
        source = QPixmap(path)
        if source.isNull():
            source = QPixmap(height, height)
            source.fill(Qt.transparent)
        _cache[key] = source.scaledToHeight(height, Qt.SmoothTransformation)
    return _cache[key]


def logo_pixmap(height: int = 34) -> QPixmap:
    return _scaled(LOGO_PATH, height)


def app_icon() -> QIcon:
    icon = QIcon()
    source = QPixmap(ICON_PATH)
    if source.isNull():
        return icon
    for size in (16, 24, 32, 48, 64, 128, 256):
        icon.addPixmap(source.scaled(size, size, Qt.KeepAspectRatio, Qt.SmoothTransformation))
    return icon


class LogoMark(QWidget):
    """The mark on its own, for the header."""

    def __init__(self, height: int = 34, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._pixmap = logo_pixmap(height)
        self.setFixedSize(self._pixmap.width(), self._pixmap.height())

    def paintEvent(self, event) -> None:  # noqa: N802
        painter = QPainter(self)
        painter.setRenderHint(QPainter.SmoothPixmapTransform, True)
        painter.drawPixmap(0, 0, self._pixmap)
        painter.end()


class HeaderBanner(QFrame):
    """Header background: the watercolour artwork, cover-cropped.

    The artwork is 1199x740 with the ink confined to a band at rows 307-439 (17.8% of the
    height, centred at 0.505). A header is far wider than it is tall, so scaling to the
    header WIDTH is the only fit that avoids distortion — which leaves roughly a tenth of
    the image height visible. FOCAL_Y aims that slice just above the ink centroid, so the
    header reads white at the top and fades into the mountain tops at the bottom instead of
    sitting in a solid blue stripe.

    A white scrim over the left third keeps the wordmark legible against the painting.
    """

    FOCAL_Y = 0.450
    SCRIM_END = 0.52
    FADE_START = 0.58

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("header")
        self._source = QPixmap(HEADER_ART)

    def paintEvent(self, event) -> None:  # noqa: N802
        painter = QPainter(self)
        painter.setRenderHint(QPainter.SmoothPixmapTransform, True)
        width, height = self.width(), self.height()

        if not self._source.isNull():
            scale = max(width / self._source.width(), height / self._source.height())
            scaled_w = self._source.width() * scale
            scaled_h = self._source.height() * scale
            x = (width - scaled_w) / 2
            y = -(scaled_h * self.FOCAL_Y - height / 2)
            y = min(0.0, max(height - scaled_h, y))     # never expose an edge
            painter.drawPixmap(QRectF(x, y, scaled_w, scaled_h), self._source,
                               QRectF(self._source.rect()))

        scrim = QLinearGradient(0, 0, width, 0)
        scrim.setColorAt(0.0, QColor(255, 255, 255, 235))
        scrim.setColorAt(self.SCRIM_END, QColor(255, 255, 255, 0))
        painter.fillRect(self.rect(), QBrush(scrim))

        # The crop necessarily slices the mountains; fade the last third into the page
        # tint so the artwork dissolves instead of ending on a hard edge.
        fade = QLinearGradient(0, height * self.FADE_START, 0, height)
        fade.setColorAt(0.0, QColor(0xED, 0xE8, 0xFB, 0))
        fade.setColorAt(1.0, QColor(0xED, 0xE8, 0xFB, 255))
        painter.fillRect(self.rect(), QBrush(fade))
        painter.end()
