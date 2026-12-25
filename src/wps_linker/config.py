"""应用级常量与界面选项配置。"""

from __future__ import annotations

APP_TITLE = "WPS 超链接书签"
APP_VERSION = "0.1.0"

# (内部值, 界面显示文本)；顺序即下拉框顺序，第一项为默认。
MODE_CHOICES: tuple[tuple[str, str], ...] = (
    ("auto", "自动（推荐）"),
    ("formula", "HYPERLINK 公式"),
    ("text", "仅地址文本"),
)

# WPS 表格（ET）不同版本注册的 COM ProgID，按优先级依次尝试。
WPS_PROGIDS: tuple[str, ...] = (
    "Ket.Application",
    "ET.Application",
    "Excel.Application",
)

SUPPORTED_READ_SUFFIXES: tuple[str, ...] = (".xlsx", ".xlsm", ".xltx", ".xltm", ".xls")
