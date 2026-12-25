"""离线读取工作簿元信息（不改动文件）。

用于“目标工作簿未在 WPS 中打开”的场景：只解析工作表名、定义名称与已用区域，
写入仍由 WPS COM 或剪贴板完成，避免与正在编辑的 WPS 产生文件锁冲突。
"""

from __future__ import annotations

import os
from pathlib import Path

from .models import BookMeta, SheetInfo

_OOXML_SUFFIXES = frozenset({".xlsx", ".xlsm", ".xltx", ".xltm"})


class WorkbookReadError(RuntimeError):
    """无法读取工作簿元信息时抛出。"""


def read_workbook_meta(path: str | os.PathLike[str]) -> BookMeta:
    """读取工作簿的工作表列表、定义名称与已用区域。

    Args:
        path: 工作簿文件路径（支持 xlsx/xlsm/xltx/xltm，xls 需安装 xlrd）。

    Returns:
        BookMeta：工作表信息、工作簿级定义名称、各表已用区域。

    Raises:
        WorkbookReadError: 文件不存在、格式不支持、加密或已损坏。
    """

    file_path = Path(path)
    if not file_path.is_file():
        raise WorkbookReadError(f"文件不存在：{file_path}")

    suffix = file_path.suffix.lower()
    if suffix == ".xls":
        return _read_xls(file_path)
    if suffix == ".et":
        raise WorkbookReadError(
            "暂不支持直接读取 .et 文件。请先在 WPS 中打开它（即可从“已打开的工作簿”选择），"
            "或另存为 .xlsx 后再使用。"
        )
    if suffix in _OOXML_SUFFIXES or suffix == "":
        return _read_ooxml(file_path)
    # 未知后缀先按 OOXML 尝试，失败后给出统一提示
    return _read_ooxml(file_path)


def _read_ooxml(path: Path) -> BookMeta:
    """用 openpyxl 只读模式解析 OOXML 工作簿。"""

    try:
        from openpyxl import load_workbook
    except ImportError as exc:  # pragma: no cover - 依赖缺失时的防御
        raise WorkbookReadError("读取工作簿需要安装 openpyxl：pip install openpyxl") from exc

    try:
        # read_only=True 避免把大工作簿整本载入内存；data_only 也不需要公式结果
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception as exc:  # openpyxl 对损坏/加密文件会抛出多种异常
        raise WorkbookReadError(
            f"无法读取工作簿：{path.name}（{type(exc).__name__}: {exc}）"
        ) from exc

    try:
        sheets: list[SheetInfo] = []
        dimensions: dict[str, str] = {}
        for name in wb.sheetnames:
            ws = wb[name]
            try:
                visible = ws.sheet_state == "visible"
            except Exception:
                visible = True
            sheets.append(SheetInfo(name=name, visible=visible))
            try:
                dimensions[name] = ws.calculate_dimension()
            except Exception:
                pass

        defined_names: list[str] = []
        try:
            # openpyxl 3.1: wb.defined_names 是 DefinedNameDict
            for raw_name, defined in wb.defined_names.items():
                if raw_name.startswith("_xlnm."):
                    continue  # 过滤 _xlnm.Print_Area 等内置名称
                if getattr(defined, "localSheetId", None) is not None:
                    continue  # 仅保留工作簿级名称，避免跨表引用歧义
                defined_names.append(raw_name)
        except Exception:
            # 定义名称解析失败不影响主流程（仍可选择工作表）
            defined_names = []

        return BookMeta(sheets=sheets, defined_names=defined_names, dimensions=dimensions)
    finally:
        try:
            wb.close()
        except Exception:
            pass


def _read_xls(path: Path) -> BookMeta:
    """用 xlrd 读取旧版 .xls（仅工作表名，定义名称不支持）。"""

    try:
        import xlrd
    except ImportError as exc:
        raise WorkbookReadError("读取 .xls 需要安装 xlrd：pip install xlrd") from exc

    try:
        book = xlrd.open_workbook(str(path), on_demand=True)
        try:
            names = list(book.sheet_names())
        finally:
            book.release_resources()
    except Exception as exc:
        raise WorkbookReadError(
            f"无法读取工作簿：{path.name}（{type(exc).__name__}: {exc}）"
        ) from exc

    return BookMeta(sheets=[SheetInfo(name=n, visible=True) for n in names])
