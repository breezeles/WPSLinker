"""离线工作簿读取测试（使用临时生成的 xlsx 文件）。"""

from __future__ import annotations

from pathlib import Path

import pytest
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName

from wps_linker.core.workbook_reader import WorkbookReadError, read_workbook_meta


def _make_workbook(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "汇总"
    ws["A1"] = "目录"

    detail = wb.create_sheet("Sales Data")
    detail["B2"] = 1
    detail["C3"] = 2

    hidden = wb.create_sheet("隐藏表")
    hidden.sheet_state = "hidden"

    wb.defined_names.add(DefinedName("税率表", attr_text="汇总!$A$1"))
    wb.defined_names.add(DefinedName("_xlnm.Print_Area", attr_text="汇总!$A$1:$D$10"))
    wb.save(path)


def test_read_xlsx_meta(tmp_path: Path) -> None:
    path = tmp_path / "B表.xlsx"
    _make_workbook(path)

    meta = read_workbook_meta(path)

    assert [s.name for s in meta.sheets] == ["汇总", "Sales Data", "隐藏表"]
    assert [s.visible for s in meta.sheets] == [True, True, False]
    # 内置名称（_xlnm.*）应被过滤，只保留用户定义名称
    assert meta.defined_names == ["税率表"]
    assert "Sales Data" in meta.dimensions


def test_missing_file_raises(tmp_path: Path) -> None:
    with pytest.raises(WorkbookReadError, match="不存在"):
        read_workbook_meta(tmp_path / "nope.xlsx")


def test_corrupted_xlsx_raises(tmp_path: Path) -> None:
    path = tmp_path / "bad.xlsx"
    path.write_text("not a workbook", encoding="utf-8")
    with pytest.raises(WorkbookReadError, match="无法读取工作簿"):
        read_workbook_meta(path)


def test_et_file_gives_actionable_error(tmp_path: Path) -> None:
    path = tmp_path / "old.et"
    path.write_bytes(b"fake")
    with pytest.raises(WorkbookReadError, match="另存为 .xlsx"):
        read_workbook_meta(path)
