"""链接服务：编排“读取元信息 → 生成书签 → 写入 WPS/剪贴板”的业务流程。

UI 只与本模块交互，不直接调用 COM 或 openpyxl；这样后续要把 WPS 换成 Excel、
或增加 WPS 加载项等其他写入通道时，只需替换 Bridge 实现。
"""

from __future__ import annotations

from collections.abc import Sequence

from ..core.address import (
    build_address,
    build_hyperlink_formula,
    build_split_parts,
    default_display_text,
)
from ..core.models import (
    BookMeta,
    BookRef,
    InsertMode,
    InsertResult,
    LinkOptions,
    LinkSpec,
    PreparedLink,
)
from ..core.workbook_reader import read_workbook_meta
from ..infra.com_bridge import WpsBridge


class ServiceError(RuntimeError):
    """业务层统一异常基类。"""


class NotConnectedError(ServiceError):
    """需要连接 WPS 但当前处于离线模式时抛出。"""


class LinkService:
    """书签生成与写入服务。"""

    def __init__(self, bridge: WpsBridge | None = None) -> None:
        self._bridge = bridge

    # ------------------------------------------------------------------ 连接
    @property
    def connected(self) -> bool:
        """是否已连接 WPS。"""

        return bool(self._bridge and self._bridge.connected)

    @property
    def progid(self) -> str:
        """当前连接使用的 ProgID。"""

        return self._bridge.progid if self.connected and self._bridge else ""

    @property
    def app_name(self) -> str:
        """当前宿主应用名。"""

        return self._bridge.app_name if self.connected and self._bridge else ""

    def connect(self) -> bool:
        """尝试连接 WPS，返回是否成功。"""

        if self._bridge is None:
            return False
        return self._bridge.connect()

    def close(self) -> None:
        """释放桥接资源。"""

        if self._bridge is not None:
            self._bridge.close()

    # ------------------------------------------------------------------ 读取
    def list_open_books(self) -> list[BookRef]:
        """列出 WPS 中已打开的工作簿；离线时返回空列表。"""

        if not self.connected:
            return []
        assert self._bridge is not None
        return self._bridge.list_books()

    def load_meta(self, book: BookRef) -> BookMeta:
        """读取工作簿的工作表列表与定义名称。

        Args:
            book: 目标工作簿引用（已打开走 COM，磁盘文件走 openpyxl/xlrd）。

        Returns:
            BookMeta。

        Raises:
            NotConnectedError: 读取已打开工作簿但未连接 WPS。
            BridgeError: COM 读取失败。
            WorkbookReadError: 离线文件无法读取。
        """

        if book.kind == "open":
            if not self.connected:
                raise NotConnectedError("未连接到 WPS 表格，无法读取已打开的工作簿")
            assert self._bridge is not None
            return self._bridge.book_meta(book)
        return read_workbook_meta(book.full_path)

    def active_cell_address(self) -> str | None:
        """返回 WPS 当前活动单元格地址；离线时返回 None。"""

        if not self.connected:
            return None
        assert self._bridge is not None
        return self._bridge.active_cell_address()

    # ------------------------------------------------------------------ 生成
    def prepare(self, spec: LinkSpec) -> PreparedLink:
        """把规格渲染成地址、公式与显示文本。

        Raises:
            ValueError: 规格不完整或非法。
        """

        address = build_address(spec)
        book_address, sub_address = build_split_parts(spec)
        display = default_display_text(spec)
        formula = build_hyperlink_formula(address, display)
        return PreparedLink(
            address=address,
            formula=formula,
            display_text=display,
            spec=spec,
            book_address=book_address,
            sub_address=sub_address,
        )

    def prepare_catalog(
        self,
        book: BookRef,
        sheet_names: Sequence[str],
        cell_ref: str,
        options: LinkOptions,
    ) -> list[PreparedLink]:
        """为若干工作表生成目录链接（显示文本 = 工作表名，目标 = cell_ref）。

        Raises:
            ValueError: 工作表名为空或单元格地址非法。
        """

        links: list[PreparedLink] = []
        for sheet in sheet_names:
            spec = LinkSpec(
                book_name=book.name,
                book_path=book.full_path,
                sheet=sheet,
                target=cell_ref,
                target_kind="cell",
                display_text=sheet,
                options=options,
            )
            links.append(self.prepare(spec))
        return links

    # ------------------------------------------------------------------ 写入
    def insert(self, link: PreparedLink, mode: InsertMode = "auto") -> InsertResult:
        """把单条书签写入 WPS 当前单元格。"""

        if not self.connected:
            raise NotConnectedError("未连接到 WPS 表格")
        assert self._bridge is not None
        return self._bridge.insert_link(link, mode)

    def write_catalog(
        self, links: Sequence[PreparedLink], mode: InsertMode = "auto"
    ) -> tuple[int, str]:
        """在当前选区左上角起向下写入目录链接。"""

        if not self.connected:
            raise NotConnectedError("未连接到 WPS 表格")
        assert self._bridge is not None
        return self._bridge.write_catalog(list(links), mode)

    def link_matching_cells(
        self, links: Sequence[PreparedLink], mode: InsertMode = "auto"
    ) -> tuple[int, int]:
        """把选区中文本等于工作表名的单元格转成超链接。"""

        if not self.connected:
            raise NotConnectedError("未连接到 WPS 表格")
        assert self._bridge is not None
        mapping: dict[str, PreparedLink] = {}
        for link in links:
            mapping[link.spec.sheet.strip().lower()] = link
        return self._bridge.link_matching_cells(mapping, mode)
