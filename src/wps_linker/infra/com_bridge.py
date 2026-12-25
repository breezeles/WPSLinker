"""WPS 表格 COM 桥接层（仅 Windows 可用，其他平台自动降级为未连接）。

设计要点：
- 只依赖 PyWin32 的后期绑定（Dispatch/GetActiveObject），不生成任何中间文件；
- 按 ``config.WPS_PROGIDS`` 顺序尝试连接正在运行的 WPS 表格；
- 所有 COM 调用都应在 Tk 主线程中发起（COM 自动化对象是 STA 模型，跨线程调用
  容易出现“被调用方拒绝连接”之类的错误），因此本模块不做任何异步/线程逻辑；
- 写入时遵循“超链接对象 → HYPERLINK 公式”的自动回退，兼容不同版本 WPS 对
  Hyperlinks.Add 参数支持的差异。
"""

from __future__ import annotations

import sys
from typing import Any

from ..config import WPS_PROGIDS
from ..core.address import build_hyperlink_formula
from ..core.models import (
    BookMeta,
    BookRef,
    InsertMode,
    InsertResult,
    PreparedLink,
    SheetInfo,
)

# 按选区文本批量匹配时的上限，防止误选整列导致界面长时间无响应
MAX_MATCH_CELLS = 2000


class BridgeError(RuntimeError):
    """WPS COM 操作失败时抛出，message 可直接展示给用户。"""


class WpsBridge:
    """对 WPS 表格 COM 对象的一层薄封装。"""

    def __init__(self) -> None:
        self._app: Any | None = None
        self._progid: str | None = None
        self._app_name: str = ""
        self._co_initialized = False

    # ------------------------------------------------------------------ 连接状态
    @property
    def connected(self) -> bool:
        """当前是否已连接到 WPS 表格进程。"""

        return self._app is not None

    @property
    def progid(self) -> str:
        """成功连接时使用的 COM ProgID（如 ``Ket.Application``）。"""

        return self._progid or ""

    @property
    def app_name(self) -> str:
        """宿主应用名称（如“WPS 表格”或“Microsoft Excel”）。"""

        return self._app_name

    def connect(self) -> bool:
        """连接到正在运行的 WPS 表格；失败时返回 False（不抛异常）。

        Returns:
            True 表示已连接，可继续调用其他方法；False 表示当前环境无法连接
            （非 Windows、未安装 PyWin32、WPS 未运行等）。
        """

        if sys.platform != "win32":
            return False
        if self._app is not None and self._alive():
            return True
        self._app = None
        self._progid = None
        self._app_name = ""

        try:
            import pythoncom  # type: ignore[import-not-found]
            import win32com.client  # type: ignore[import-not-found]
        except ImportError:
            return False

        if not self._co_initialized:
            try:
                # 主线程初始化 COM；重复调用只会增加引用计数，不会报错
                pythoncom.CoInitialize()
                self._co_initialized = True
            except Exception:
                pass

        for progid in WPS_PROGIDS:
            app = self._attach(progid, win32com.client)
            if app is None:
                continue
            self._app = app
            self._progid = progid
            try:
                self._app_name = str(app.Name)
            except Exception:
                self._app_name = progid.split(".")[0]
            return True
        return False

    def close(self) -> None:
        """释放 COM 引用（不会关闭 WPS 进程本身）。"""

        self._app = None
        self._progid = None
        self._app_name = ""

    @staticmethod
    def _attach(progid: str, win32com_client: Any) -> Any | None:
        """先尝试挂接已运行实例，再尝试 Dispatch（必要时让 WPS 现身）。"""

        try:
            app = win32com_client.GetActiveObject(progid)
            if app is not None:
                return app
        except Exception:
            pass
        try:
            app = win32com_client.Dispatch(progid)
            # Dispatch 可能会拉起一个新的 WPS 进程，确保它有可见窗口，
            # 否则用户会以为程序卡住；同时验证对象确实可用。
            _ = app.Workbooks.Count
            try:
                if int(app.Workbooks.Count) == 0:
                    app.Visible = True
            except Exception:
                pass
            return app
        except Exception:
            return None

    def _alive(self) -> bool:
        """探测现有 COM 连接是否仍然有效。"""

        if self._app is None:
            return False
        try:
            _ = self._app.Workbooks.Count
            return True
        except Exception:
            return False

    def _app_or_raise(self) -> Any:
        """获取可用的 COM Application 对象，失效时自动重连一次。"""

        if self._app is None or not self._alive():
            self._app = None
            if not self.connect():
                raise BridgeError("未连接到 WPS 表格，请先打开 WPS 表格并重试")
        return self._app

    # ------------------------------------------------------------------ 读取信息
    def list_books(self) -> list[BookRef]:
        """列出 WPS 中当前打开的所有工作簿。

        Raises:
            BridgeError: COM 调用失败。
        """

        app = self._app_or_raise()
        result: list[BookRef] = []
        try:
            books = app.Workbooks
            count = int(books.Count)
            active_full = ""
            try:
                active_full = str(app.ActiveWorkbook.FullName or "")
            except Exception:
                active_full = ""
            for i in range(1, count + 1):
                wb = books.Item(i)
                name = str(wb.Name)
                full = str(wb.FullName or name)
                result.append(
                    BookRef(
                        kind="open",
                        name=name,
                        full_path=full,
                        active=bool(active_full) and full.lower() == active_full.lower(),
                    )
                )
        except BridgeError:
            raise
        except Exception as exc:
            raise BridgeError(f"读取已打开的工作簿失败：{exc}") from exc
        return result

    def book_meta(self, book: BookRef) -> BookMeta:
        """读取已打开工作簿的工作表列表与工作簿级定义名称。

        Raises:
            BridgeError: 工作簿已关闭或 COM 调用失败。
        """

        wb = self._find_workbook(book)
        sheets: list[SheetInfo] = []
        try:
            worksheets = wb.Worksheets
            count = int(worksheets.Count)
        except Exception as exc:
            raise BridgeError(f"读取工作表列表失败：{exc}") from exc

        for i in range(1, count + 1):
            try:
                ws = worksheets.Item(i)
                name = str(ws.Name)
                visible = True
                try:
                    # Excel 中 xlSheetVisible = -1，隐藏/深度隐藏为 0/2
                    visible = ws.Visible not in (0, 2, False)
                except Exception:
                    pass
                sheets.append(SheetInfo(name=name, visible=visible))
            except Exception:
                continue

        defined_names: list[str] = []
        try:
            names = wb.Names
            for i in range(1, int(names.Count) + 1):
                raw = str(names.Item(i).Name)
                # 工作表级名称会带 "Sheet!名称" 前缀，这里只保留工作簿级名称
                if "!" in raw or raw.startswith("_xlnm."):
                    continue
                defined_names.append(raw)
        except Exception:
            defined_names = []

        return BookMeta(sheets=sheets, defined_names=defined_names)

    def active_cell_address(self) -> str | None:
        """返回 WPS 当前活动单元格地址（如 ``A1``）；失败时返回 None。"""

        try:
            app = self._app_or_raise()
            cell = app.ActiveCell
            if cell is None:
                return None
            addr = str(cell.Address)
        except Exception:
            return None
        if ":" in addr:  # 合并单元格/联合选区偶尔返回范围地址，取左上角
            addr = addr.split(":", 1)[0]
        return addr.replace("$", "")

    def _find_workbook(self, book: BookRef) -> Any:
        """按完整路径（优先）或文件名在已打开工作簿中定位 Workbook 对象。"""

        app = self._app_or_raise()
        try:
            books = app.Workbooks
            count = int(books.Count)
        except Exception as exc:
            raise BridgeError(f"读取工作簿列表失败：{exc}") from exc

        target_path = (book.full_path or "").strip().lower()
        target_name = book.name.strip().lower()
        fallback = None
        for i in range(1, count + 1):
            wb = books.Item(i)
            try:
                full = str(wb.FullName or "").strip().lower()
                name = str(wb.Name or "").strip().lower()
            except Exception:
                continue
            if target_path and full == target_path:
                return wb
            if fallback is None and name == target_name:
                fallback = wb
        if fallback is not None:
            return fallback
        raise BridgeError(f"未找到已打开的工作簿：{book.name}（可能已被关闭，请刷新连接）")

    # ------------------------------------------------------------------ 写入链接
    def insert_link(self, link: PreparedLink, mode: InsertMode = "auto") -> InsertResult:
        """把一条书签写入 WPS 当前活动单元格。

        Args:
            link: 已准备好的地址/公式/显示文本。
            mode: ``auto`` 先写超链接对象、失败回退公式；``formula`` 只写公式；
                ``text`` 只把地址作为纯文本写入。

        Returns:
            实际生效的写入方式与内容。

        Raises:
            BridgeError: 没有活动单元格或写入失败。
        """

        app = self._app_or_raise()
        try:
            cell = app.ActiveCell
        except Exception as exc:
            raise BridgeError(f"获取 WPS 当前单元格失败：{exc}") from exc
        if cell is None:
            raise BridgeError("没有可写入的当前单元格，请先在 WPS 中选中一个单元格")

        try:
            method = self._write_cell(cell, link, mode)
        except BridgeError:
            raise
        except Exception as exc:
            raise BridgeError(f"写入单元格失败：{exc}") from exc
        return InsertResult(method=method, address=link.address, formula=link.formula)

    def write_catalog(
        self,
        links: list[PreparedLink],
        mode: InsertMode = "auto",
    ) -> tuple[int, str]:
        """从当前选区左上角开始，向下逐行写入目录链接。

        Args:
            links: 每个元素对应一行，显示文本通常为工作表名。
            mode: 写入方式，同 :meth:`insert_link`。

        Returns:
            ``(写入行数, 起始单元格地址)``。

        Raises:
            BridgeError: 无法定位起始单元格或写入失败。
        """

        app = self._app_or_raise()
        if not links:
            raise BridgeError("没有可生成的工作表")

        start = None
        try:
            selection = app.Selection
            try:
                start = selection.Cells(1, 1)
            except Exception:
                start = selection
        except Exception:
            start = None
        if start is None:
            try:
                start = app.ActiveCell
            except Exception:
                start = None
        if start is None:
            raise BridgeError("无法定位起始单元格，请先在 WPS 中选中一个单元格")

        try:
            start_addr = str(start.Address).split(":", 1)[0].replace("$", "")
        except Exception:
            start_addr = "?"

        for idx, link in enumerate(links):
            try:
                cell = start.Offset(idx, 0)
                cell.Value = link.display_text
                self._write_cell(cell, link, mode)
            except BridgeError:
                raise
            except Exception as exc:
                raise BridgeError(f"第 {idx + 1} 行写入失败：{exc}") from exc
        return len(links), start_addr

    def link_matching_cells(
        self,
        links: dict[str, PreparedLink],
        mode: InsertMode = "auto",
    ) -> tuple[int, int]:
        """把选区中文本等于某个工作表名的单元格变成超链接（保留原文显示）。

        Args:
            links: ``{工作表名小写: PreparedLink}`` 映射。
            mode: 写入方式。

        Returns:
            ``(匹配并写入的单元格数, 选区单元格总数)``。

        Raises:
            BridgeError: 选区读取失败、选区过大或写入失败。
        """

        app = self._app_or_raise()
        try:
            selection = app.Selection
            areas = selection.Areas
            area_count = int(areas.Count)
        except Exception as exc:
            raise BridgeError(f"读取当前选区失败：{exc}") from exc

        matched = 0
        total = 0
        for area_idx in range(1, area_count + 1):
            try:
                cells = areas.Item(area_idx).Cells
                count = int(cells.Count)
            except Exception:
                continue
            if total + count > MAX_MATCH_CELLS:
                raise BridgeError(f"所选区域超过 {MAX_MATCH_CELLS} 个单元格，请缩小选区后再试")
            for cell_idx in range(1, count + 1):
                try:
                    cell = cells.Item(cell_idx)
                    raw = cell.Value
                except Exception:
                    total += 1
                    continue
                total += 1
                if raw is None or isinstance(raw, bool):
                    continue
                key = str(raw).strip().lower()
                if not key:
                    continue
                base = links.get(key)
                if base is None:
                    continue

                display = str(raw).strip()
                # 匹配模式保留单元格原有文本作为显示文本，只替换链接目标
                link = PreparedLink(
                    address=base.address,
                    formula=build_hyperlink_formula(base.address, display),
                    display_text=display,
                    spec=base.spec,
                    book_address=base.book_address,
                    sub_address=base.sub_address,
                )
                try:
                    self._write_cell(cell, link, mode)
                except BridgeError as exc:
                    raise BridgeError(f"写入单元格失败：{exc}") from exc
                matched += 1
        return matched, total

    def _write_cell(self, cell: Any, link: PreparedLink, mode: InsertMode) -> str:
        """把书签写入指定单元格，返回实际使用的方式。"""

        if mode == "text":
            cell.Value = link.address
            return "text"
        if mode == "formula":
            self._write_formula(cell, link.formula)
            return "formula"
        # auto：三级回退，兼容不同版本 WPS 对 Hyperlinks.Add 参数支持的差异
        # 1) Address + SubAddress 拆分写法（标准对象模型，最稳妥）
        # 2) 完整地址直接放进 Address（等价于在 WPS 超链接“地址”栏输入 B表#'sheet2'!A1）
        # 3) 写入 HYPERLINK 公式
        errors: list[str] = []
        for split in (True, False):
            try:
                self._write_hyperlink(cell, link, split=split)
                return "hyperlink"
            except Exception as exc:
                errors.append(f"{'拆分地址' if split else '完整地址'}：{exc}")
        try:
            self._write_formula(cell, link.formula)
            return "formula"
        except Exception as formula_exc:
            errors.append(f"HYPERLINK 公式：{formula_exc}")
            raise BridgeError("超链接写入失败（" + "；".join(errors) + "）") from formula_exc

    @staticmethod
    def _write_hyperlink(cell: Any, link: PreparedLink, *, split: bool) -> None:
        """通过 Hyperlinks.Add 创建超链接对象，并清除单元格上的旧链接。

        Args:
            cell: 目标单元格 COM 对象。
            link: 准备好的书签。
            split: True 时用 (Address, SubAddress) 拆分写法；False 时把完整地址放进 Address。
        """

        try:
            hyperlink = cell.Hyperlink
            if hyperlink is not None:
                hyperlink.Delete()
        except Exception:
            pass  # 本来就没有超链接时会抛错，忽略即可

        address = link.book_address if split else link.address
        sub_address = link.sub_address if split else ""
        try:
            # 5 个位置参数：Anchor, Address, SubAddress, ScreenTip, TextToDisplay
            cell.Hyperlinks.Add(cell, address, sub_address, "", link.display_text)
        except Exception:
            # 少数 WPS 版本不支持空字符串占位参数，退一步只传关键参数
            cell.Hyperlinks.Add(Anchor=cell, Address=address, TextToDisplay=link.display_text)

    @staticmethod
    def _write_formula(cell: Any, formula: str) -> None:
        """直接写入 HYPERLINK 公式。"""

        cell.Formula = formula
