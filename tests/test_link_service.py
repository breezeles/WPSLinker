"""LinkService 业务编排测试（使用内存中的假 Bridge，不依赖 Windows/WPS）。"""

from __future__ import annotations

import pytest

from wps_linker.core.models import (
    BookMeta,
    BookRef,
    InsertResult,
    LinkOptions,
    LinkSpec,
    PreparedLink,
    SheetInfo,
)
from wps_linker.services.link_service import LinkService, NotConnectedError


class FakeBridge:
    """只实现 LinkService 用到的方法，用于在任意平台验证编排逻辑。"""

    def __init__(self) -> None:
        self.connected = True
        self.progid = "Ket.Application"
        self.app_name = "WPS 表格"
        self.inserted: list[tuple[PreparedLink, str]] = []
        self.catalog: tuple[list[PreparedLink], str] | None = None
        self.matching: tuple[dict[str, PreparedLink], str] | None = None

    def connect(self) -> bool:
        return True

    def close(self) -> None:
        self.connected = False

    def list_books(self) -> list[BookRef]:
        return [BookRef(kind="open", name="B表.xlsx", full_path=r"D:\B表.xlsx", active=True)]

    def book_meta(self, book: BookRef) -> BookMeta:
        return BookMeta(
            sheets=[SheetInfo("汇总"), SheetInfo("sheet2")],
            defined_names=["税率表"],
        )

    def active_cell_address(self) -> str | None:
        return "B2"

    def insert_link(self, link: PreparedLink, mode: str) -> InsertResult:
        self.inserted.append((link, mode))
        return InsertResult(method="hyperlink", address=link.address, formula=link.formula)

    def write_catalog(self, links: list[PreparedLink], mode: str) -> tuple[int, str]:
        self.catalog = (links, mode)
        return len(links), "A1"

    def link_matching_cells(self, links: dict[str, PreparedLink], mode: str) -> tuple[int, int]:
        self.matching = (links, mode)
        return 1, 3


def _open_book() -> BookRef:
    return BookRef(kind="open", name="B表.xlsx", full_path=r"D:\B表.xlsx", active=True)


def test_connected_service_reads_open_books() -> None:
    service = LinkService(FakeBridge())  # type: ignore[arg-type]
    assert service.connected
    assert service.progid == "Ket.Application"
    assert [b.name for b in service.list_open_books()] == ["B表.xlsx"]
    assert service.active_cell_address() == "B2"


def test_prepare_and_insert() -> None:
    bridge = FakeBridge()
    service = LinkService(bridge)  # type: ignore[arg-type]
    spec = LinkSpec(
        book_name="B表.xlsx",
        book_path=r"D:\B表.xlsx",
        sheet="sheet2",
        target="a1",
        options=LinkOptions(include_extension=False),
    )
    link = service.prepare(spec)
    assert link.address == "B表#'sheet2'!A1"
    assert link.book_address == "B表"
    assert link.sub_address == "'sheet2'!A1"
    assert link.display_text == "sheet2!A1"
    assert link.formula == '=HYPERLINK("B表#\'sheet2\'!A1","sheet2!A1")'

    result = service.insert(link, "auto")
    assert result.method == "hyperlink"
    assert bridge.inserted == [(link, "auto")]


def test_prepare_catalog_and_match_mapping() -> None:
    bridge = FakeBridge()
    service = LinkService(bridge)  # type: ignore[arg-type]
    links = service.prepare_catalog(
        _open_book(),
        ["汇总", "sheet2"],
        "$b$3",
        LinkOptions(include_extension=False),
    )
    assert [link.display_text for link in links] == ["汇总", "sheet2"]
    assert links[0].address == "B表#'汇总'!B3"

    matched, total = service.link_matching_cells(links, "formula")
    assert (matched, total) == (1, 3)
    assert bridge.matching is not None
    mapping, mode = bridge.matching
    assert set(mapping) == {"汇总", "sheet2"}
    assert mode == "formula"


def test_offline_service_raises_not_connected() -> None:
    service = LinkService(None)
    assert not service.connected
    assert service.list_open_books() == []
    assert service.active_cell_address() is None
    link = service.prepare(LinkSpec(book_name="B表.xlsx", sheet="sheet2"))
    with pytest.raises(NotConnectedError):
        service.insert(link)
