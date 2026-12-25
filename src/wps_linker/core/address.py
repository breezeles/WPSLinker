"""书签地址与 HYPERLINK 公式生成（纯函数、无 IO，方便单元测试）。

WPS 表格中跨工作簿定位到具体分表的地址形如::

    B表.xlsx#'sheet2'!A1

而 Microsoft Excel 的写法是::

    [B表.xlsx]sheet2!A1

本模块负责把结构化的 LinkSpec 渲染为上述两种地址，并生成可直接写入单元格的
HYPERLINK 公式。
"""

from __future__ import annotations

import os
import re

from .models import LinkSpec

# Excel 单元格地址：最多 3 列字母 + 1~7 位行号（覆盖 XFD1048576）
_CELL_RE = re.compile(r"^[A-Za-z]{1,3}[1-9][0-9]{0,6}$")
# 无需加引号的工作表名：字母/下划线/中文开头，后续允许字母数字下划线点
_SIMPLE_SHEET_RE = re.compile(r"^[A-Za-z_\u4e00-\u9fff][A-Za-z0-9_.\u4e00-\u9fff]*$")
# 定义名称里不允许出现的字符（这些字符会破坏超链接地址的解析）
_NAME_FORBIDDEN = frozenset("#!'[]")


def normalize_cell(value: str) -> str:
    """校验并规范化单元格地址。

    Args:
        value: 用户输入的地址，允许小写、带 ``$``、带空格，如 ``$b$12``。

    Returns:
        大写、去掉了 ``$`` 的标准地址，如 ``B12``。

    Raises:
        ValueError: 地址为空或格式非法。
    """

    cleaned = value.strip().replace("$", "").replace(" ", "")
    if not cleaned:
        raise ValueError("单元格地址不能为空，例如：A1")
    if not _CELL_RE.match(cleaned):
        raise ValueError(f"无效的单元格地址：{value!r}，请填写类似 A1 的地址")
    return cleaned.upper()


def quote_sheet_name(name: str, *, always: bool = True) -> str:
    """按需给工作表名加单引号并转义内部的单引号。

    Args:
        name: 工作表名称。
        always: 为 True 时始终加引号（WPS 习惯写法）；为 False 时仅名称含特殊字符才加。

    Returns:
        可直接拼进地址的工作表引用片段。

    Raises:
        ValueError: 工作表名称为空。
    """

    if not name or not name.strip():
        raise ValueError("工作表名称不能为空")
    needs_quote = always or not _SIMPLE_SHEET_RE.match(name) or bool(_CELL_RE.match(name))
    if not needs_quote:
        return name
    return "'" + name.replace("'", "''") + "'"


def book_token(spec: LinkSpec) -> str:
    """计算工作簿在地址里的写法（文件名或完整路径，可选去掉扩展名）。

    Raises:
        ValueError: 目标工作簿为空。
    """

    token = spec.book_path if (spec.options.absolute_path and spec.book_path) else spec.book_name
    token = token.strip()
    if not token:
        raise ValueError("目标工作簿不能为空")
    if not spec.options.include_extension:
        # 用 os.path.splitext 而不是 rpartition，避免把目录里的点误当扩展名
        token = os.path.splitext(token)[0]
    return token


def build_address(spec: LinkSpec) -> str:
    """根据规格生成书签地址。

    Args:
        spec: 目标工作簿、工作表、单元格/定义名称及格式选项。

    Returns:
        可直接粘贴到 WPS 超链接“地址”栏（或用作 Hyperlinks.Add 的 Address）的字符串。

    Raises:
        ValueError: 规格不完整或包含非法字符。
    """

    token = book_token(spec)

    if spec.target_kind == "cell":
        cell = normalize_cell(spec.target)
        if not spec.sheet.strip():
            raise ValueError("目标工作表不能为空")
        if spec.options.flavor == "wps":
            sheet_ref = quote_sheet_name(spec.sheet, always=spec.options.always_quote_sheet)
            return f"{token}#{sheet_ref}!{cell}"
        sheet_ref = quote_sheet_name(spec.sheet, always=False)
        return f"[{token}]{sheet_ref}!{cell}"

    name = spec.target.strip()
    if not name:
        raise ValueError("定义名称不能为空")
    if any(ch in _NAME_FORBIDDEN for ch in name):
        raise ValueError(f"定义名称包含非法字符：{name!r}")
    return f"[{token}]{name}" if spec.options.flavor == "excel" else f"{token}#{name}"


def build_split_parts(spec: LinkSpec) -> tuple[str, str]:
    """返回 ``Hyperlinks.Add`` 需要的 ``(Address, SubAddress)`` 拆分写法。

    Address 是目标工作簿（文件名或完整路径），SubAddress 是 ``'sheet2'!A1``
    或定义名称。这种写法与 Excel 对象模型一致，WPS 会据此写入标准的外部超链接
    关系（location 属性），兼容性最好。

    Args:
        spec: 书签规格。

    Returns:
        ``(book_address, sub_address)``。

    Raises:
        ValueError: 规格不完整或非法。
    """

    token = book_token(spec)
    if spec.target_kind == "cell":
        cell = normalize_cell(spec.target)
        if not spec.sheet.strip():
            raise ValueError("目标工作表不能为空")
        always = spec.options.always_quote_sheet and spec.options.flavor == "wps"
        sheet_ref = quote_sheet_name(spec.sheet, always=always)
        return token, f"{sheet_ref}!{cell}"

    name = spec.target.strip()
    if not name:
        raise ValueError("定义名称不能为空")
    if any(ch in _NAME_FORBIDDEN for ch in name):
        raise ValueError(f"定义名称包含非法字符：{name!r}")
    return token, name


def default_display_text(spec: LinkSpec) -> str:
    """返回链接的显示文本：优先用用户输入，留空则用 ``工作表!单元格``。

    Raises:
        ValueError: 单元格地址非法。
    """

    if spec.display_text.strip():
        return spec.display_text.strip()
    if spec.target_kind == "cell":
        return f"{spec.sheet}!{normalize_cell(spec.target)}"
    return spec.target.strip()


def escape_formula_string(text: str) -> str:
    """转义 HYPERLINK 公式字符串字面量中的双引号（Excel 规则：双写）。"""

    return text.replace('"', '""')


def build_hyperlink_formula(address: str, display_text: str) -> str:
    """生成可写入单元格的 HYPERLINK 公式。"""

    return f'=HYPERLINK("{escape_formula_string(address)}","{escape_formula_string(display_text)}")'
