"""地址与公式生成（纯函数）单元测试。"""

from __future__ import annotations

import pytest

from wps_linker.core.address import (
    build_address,
    build_hyperlink_formula,
    build_split_parts,
    default_display_text,
    normalize_cell,
    quote_sheet_name,
)
from wps_linker.core.models import LinkOptions, LinkSpec


def make_spec(**overrides) -> LinkSpec:
    data = {
        "book_name": "B表.xlsx",
        "book_path": r"D:\账目\B表.xlsx",
        "sheet": "sheet2",
        "target": "a1",
    }
    data.update(overrides)
    return LinkSpec(**data)


def test_wps_address_default_matches_user_example() -> None:
    # 用户给出的 WPS 写法：B表#'sheet2'!A1
    spec = make_spec(options=LinkOptions(include_extension=False))
    assert build_address(spec) == "B表#'sheet2'!A1"


def test_wps_address_keeps_extension_by_default() -> None:
    assert build_address(make_spec()) == "B表.xlsx#'sheet2'!A1"


def test_wps_address_with_absolute_path() -> None:
    spec = make_spec(options=LinkOptions(absolute_path=True))
    assert build_address(spec) == r"D:\账目\B表.xlsx#'sheet2'!A1"


def test_cell_address_is_normalized() -> None:
    spec = make_spec(target=" $b$12 ")
    assert build_address(spec) == "B表.xlsx#'sheet2'!B12"


def test_sheet_name_with_apostrophe_is_escaped() -> None:
    spec = make_spec(sheet="Bob's 表")
    assert build_address(spec) == "B表.xlsx#'Bob''s 表'!A1"


def test_quote_sheet_name_conditional() -> None:
    assert quote_sheet_name("Sheet2", always=False) == "Sheet2"
    assert quote_sheet_name("Sales Data", always=False) == "'Sales Data'"
    # 看起来像单元格引用的表名必须加引号
    assert quote_sheet_name("A1", always=False) == "'A1'"
    assert quote_sheet_name("sheet2", always=True) == "'sheet2'"


def test_excel_flavor() -> None:
    spec = make_spec(sheet="Sales Data", options=LinkOptions(flavor="excel"))
    assert build_address(spec) == "[B表.xlsx]'Sales Data'!A1"


def test_defined_name_wps_and_excel() -> None:
    spec = make_spec(target_kind="name", target="税率表")
    assert build_address(spec) == "B表.xlsx#税率表"

    excel_spec = make_spec(target_kind="name", target="税率表", options=LinkOptions(flavor="excel"))
    assert build_address(excel_spec) == "[B表.xlsx]税率表"


@pytest.mark.parametrize("bad_cell", ["", "A0", "AAAA1", "1A", "A1:B2", "A10485760"])
def test_invalid_cell_raises(bad_cell: str) -> None:
    with pytest.raises(ValueError):
        normalize_cell(bad_cell)


def test_missing_sheet_or_book_raises() -> None:
    with pytest.raises(ValueError):
        build_address(make_spec(sheet=""))
    with pytest.raises(ValueError):
        build_address(make_spec(book_name="", book_path=""))


def test_defined_name_with_forbidden_chars_raises() -> None:
    with pytest.raises(ValueError):
        build_address(make_spec(target_kind="name", target="非法#名称"))


def test_split_parts_for_hyperlinks_add() -> None:
    # Hyperlinks.Add(Anchor, Address, SubAddress)：工作簿与分表定位拆开传入
    assert build_split_parts(make_spec()) == ("B表.xlsx", "'sheet2'!A1")
    excel_spec = make_spec(sheet="Sales Data", options=LinkOptions(flavor="excel"))
    assert build_split_parts(excel_spec) == ("B表.xlsx", "'Sales Data'!A1")
    name_spec = make_spec(target_kind="name", target="税率表")
    assert build_split_parts(name_spec) == ("B表.xlsx", "税率表")


def test_default_display_text() -> None:
    assert default_display_text(make_spec()) == "sheet2!A1"
    assert default_display_text(make_spec(display_text="  跳转到明细  ")) == "跳转到明细"
    assert (
        default_display_text(make_spec(target_kind="name", target="税率表", display_text=""))
        == "税率表"
    )


def test_hyperlink_formula_escapes_double_quotes() -> None:
    formula = build_hyperlink_formula("B表.xlsx#'sheet2'!A1", 'say "hi"')
    assert formula == '=HYPERLINK("B表.xlsx#\'sheet2\'!A1","say ""hi""")'


def test_hyperlink_formula_full_pipeline() -> None:
    spec = make_spec(options=LinkOptions(include_extension=False), display_text="明细表")
    address = build_address(spec)
    formula = build_hyperlink_formula(address, default_display_text(spec))
    assert formula == '=HYPERLINK("B表#\'sheet2\'!A1","明细表")'
