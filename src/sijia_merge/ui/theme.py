"""Brand palette and stylesheet.

All styling lives here. Never set a bare-declaration stylesheet on a container widget —
Qt applies those declarations to every child, which once repainted the primary button
white-on-white. Give the container an objectName and scope the rule below instead.
"""

from __future__ import annotations

from .resources import asset_url

PALETTE = {
    "ink": "#1F2233",
    "ink_soft": "#8A8FA3",
    "ink_faint": "#B4B8C8",
    "brand": "#6C5CE7",
    "brand_dark": "#5B4BD6",
    "brand_tint": "#EDE9FE",
    "brand_wash": "#F3F0FD",
    "surface": "#FFFFFF",
    "canvas": "#F7F5FD",
    "canvas_top": "#EDE8FB",
    "border": "#E7E3F3",
    "border_strong": "#D5CFEA",
    "success": "#12805C",
    "success_bg": "#E9F8F1",
    "warning": "#9A6510",
    "warning_bg": "#FDF4E3",
    "error": "#C0392B",
    "error_bg": "#FCEDEB",
    "excel": "#21A366",
    "disabled": "#B4B8C8",
}

FONT_STACK = ('"Microsoft YaHei UI", "Microsoft YaHei", "PingFang SC", '
              '"Hiragino Sans GB", "Segoe UI", sans-serif')


def stylesheet() -> str:
    p = PALETTE
    tick = asset_url("check.png")
    return f"""
    QWidget {{
        font-family: {FONT_STACK};
        font-size: 13px;
        color: {p['ink']};
    }}
    QMainWindow {{ background: {p['canvas']}; }}
    #canvas {{
        background: qlineargradient(x1:0, y1:0, x2:0.35, y2:1,
                    stop:0 {p['canvas_top']}, stop:0.55 {p['canvas']}, stop:1 {p['canvas']});
    }}
    #page {{ background: transparent; }}

    /* ---- header ---- */
    /* #header paints its own artwork in HeaderBanner.paintEvent — no background here. */
    #brandCompany {{ color: {p['ink_soft']}; font-size: 11px; }}
    #brandTitle {{ color: {p['ink']}; font-size: 19px; font-weight: 600; }}

    /* pill segmented control */
    #pillTrack {{
        background: {p['brand_wash']};
        border: 1px solid {p['border']};
        border-radius: 9px;
    }}
    #pillButton {{
        background: transparent;
        border: none;
        border-radius: 7px;
        padding: 5px 16px;
        color: {p['ink_soft']};
        font-size: 12px;
    }}
    #pillButton:checked {{
        background: {p['surface']};
        color: {p['brand']};
        font-weight: 600;
    }}
    #pillButton:hover:!checked {{ color: {p['ink']}; }}

    /* ---- cards ---- */
    #card {{
        background: {p['surface']};
        border: 1px solid {p['border']};
        border-radius: 12px;
    }}
    #stepBadge {{
        background: {p['brand_tint']};
        color: {p['brand']};
        border-radius: 11px;
        font-size: 11px;
        font-weight: 700;
    }}
    #stepTitle {{ font-size: 13px; font-weight: 600; color: {p['ink']}; }}
    #hint {{ color: {p['ink_soft']}; font-size: 12px; }}
    #fieldLabel {{ color: {p['ink_soft']}; font-size: 12px; }}

    /* ---- drop card ---- */
    #dropCard {{
        background: {p['surface']};
        border: 1px solid {p['border']};
        border-radius: 12px;
    }}
    #dropCard[state="empty"] {{ border: 1px dashed {p['border_strong']}; }}
    #dropCard[state="hover"] {{ border: 2px dashed {p['brand']}; background: {p['brand_wash']}; }}
    #dropCard[state="error"] {{ border: 1px solid {p['error']}; background: {p['error_bg']}; }}
    #dropPrompt {{ color: {p['ink_soft']}; font-size: 13px; }}
    #dropName {{ font-size: 13px; font-weight: 600; color: {p['ink']}; }}
    #dropDetail {{ color: {p['ink_soft']}; font-size: 12px; }}
    #dropError {{ color: {p['error']}; font-size: 12px; }}

    /* ---- banner ---- */
    #banner {{ border-radius: 10px; }}
    #banner[tone="error"] {{ background: {p['error_bg']}; border: 1px solid #F0C4BE; }}
    #banner[tone="warning"] {{ background: {p['warning_bg']}; border: 1px solid #EFD9AE; }}
    #banner[tone="success"] {{ background: {p['success_bg']}; border: 1px solid #BEE6D5; }}
    #bannerText[tone="error"] {{ color: {p['error']}; }}
    #bannerText[tone="warning"] {{ color: {p['warning']}; }}
    #bannerText[tone="success"] {{ color: {p['success']}; }}

    /* ---- inputs ---- */
    QLineEdit {{
        background: {p['surface']};
        border: 1px solid {p['border']};
        border-radius: 8px;
        padding: 7px 10px;
        selection-background-color: {p['brand']};
    }}
    QLineEdit:focus {{ border: 1px solid {p['brand']}; }}
    QLineEdit:read-only {{ background: {p['brand_wash']}; color: {p['ink_soft']}; }}
    QLineEdit#pathEdit {{ font-size: 12px; }}

    QComboBox {{
        background: {p['surface']};
        border: 1px solid {p['border']};
        border-radius: 8px;
        padding: 5px 10px;
        min-width: 130px;
    }}
    QComboBox:focus, QComboBox:hover {{ border: 1px solid {p['brand']}; }}
    QComboBox::drop-down {{ border: none; width: 22px; }}

    QRadioButton {{ spacing: 8px; color: {p['ink']}; }}
    /* A thick border cannot make a circle at this size — it renders square. Use a
       radial gradient for the inner dot instead. */
    QRadioButton::indicator {{
        width: 16px; height: 16px;
        border: 1px solid {p['border_strong']};
        border-radius: 9px;
        background: {p['surface']};
    }}
    QRadioButton::indicator:hover {{ border: 1px solid {p['brand']}; }}
    QRadioButton::indicator:checked {{
        border: 1px solid {p['brand']};
        background: qradialgradient(cx:0.5, cy:0.5, radius:0.5, fx:0.5, fy:0.5,
                    stop:0 {p['brand']}, stop:0.5 {p['brand']},
                    stop:0.55 {p['surface']}, stop:1 {p['surface']});
    }}

    /* Checkbox indicators must be drawn explicitly: once any stylesheet is applied,
       Qt stops painting the native indicator and an unchecked box becomes invisible. */
    QCheckBox::indicator {{
        width: 16px; height: 16px;
        border: 1px solid {p['border_strong']};
        border-radius: 5px;
        background: {p['surface']};
    }}
    QCheckBox::indicator:hover {{ border: 1px solid {p['brand']}; }}
    QCheckBox::indicator:checked {{
        background: {p['brand']};
        border: 1px solid {p['brand']};
        image: url({tick});
    }}
    QCheckBox::indicator:disabled {{ background: {p['canvas']}; border: 1px solid {p['border']}; }}

    /* ---- buttons ---- */
    QPushButton {{
        background: {p['surface']};
        border: 1px solid {p['border_strong']};
        border-radius: 8px;
        padding: 7px 14px;
        color: {p['ink']};
    }}
    QPushButton:hover {{ background: {p['brand_wash']}; border-color: {p['brand']}; color: {p['brand']}; }}
    QPushButton:disabled {{ color: {p['disabled']}; border-color: {p['border']}; background: {p['canvas']}; }}

    QPushButton#primary {{
        background: {p['brand']};
        color: #FFFFFF;
        border: 1px solid {p['brand']};
        padding: 10px 30px;
        font-size: 13px;
        font-weight: 600;
    }}
    QPushButton#primary:hover {{ background: {p['brand_dark']}; border-color: {p['brand_dark']}; color: #FFFFFF; }}
    QPushButton#primary:disabled {{
        background: {p['brand_tint']}; border-color: {p['brand_tint']}; color: #FFFFFF;
    }}

    /* ---- tables ---- */
    QTableWidget {{
        background: {p['surface']};
        border: 1px solid {p['border']};
        border-radius: 10px;
        gridline-color: {p['border']};
        selection-background-color: transparent;
    }}
    QHeaderView::section {{
        background: {p['brand_wash']};
        color: {p['ink_soft']};
        border: none;
        border-bottom: 1px solid {p['border']};
        padding: 8px 6px;
        font-weight: 600;
        font-size: 12px;
    }}
    QTableWidget::item {{ padding: 5px 6px; border-bottom: 1px solid {p['border']}; }}

    QProgressBar {{
        background: {p['brand_tint']};
        border: none; border-radius: 5px;
        height: 8px; text-align: center; color: transparent;
    }}
    QProgressBar::chunk {{ background: {p['brand']}; border-radius: 5px; }}

    /* ---- footer ---- */
    #footer {{
        background: {p['surface']};
        border-top: 1px solid {p['border']};
    }}

    QScrollArea {{ border: none; background: transparent; }}
    QScrollBar:vertical {{ background: transparent; width: 10px; margin: 0; }}
    QScrollBar::handle:vertical {{ background: {p['border_strong']}; border-radius: 5px; min-height: 30px; }}
    QScrollBar::handle:vertical:hover {{ background: {p['brand']}; }}
    QScrollBar::add-line, QScrollBar::sub-line {{ height: 0; }}
    QScrollBar::add-page, QScrollBar::sub-page {{ background: transparent; }}
    """
