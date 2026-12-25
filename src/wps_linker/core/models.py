"""领域模型：工作簿、工作表、链接规格与执行结果。

这些模型都是不可变的（frozen dataclass），方便在 UI、服务和纯函数之间传递，
也方便在测试中做相等性断言。
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Literal

BookKind = Literal["open", "file"]
TargetKind = Literal["cell", "name"]
LinkFlavor = Literal["wps", "excel"]
InsertMode = Literal["auto", "formula", "text"]


@dataclass(frozen=True)
class BookRef:
    """一个可被链接指向的工作簿。

    Attributes:
        kind: ``open`` 表示已在 WPS 中打开（通过 COM 读取）；``file`` 表示磁盘文件（离线读取）。
        name: 工作簿文件名，如 ``B表.xlsx``。
        full_path: 绝对路径；未保存的新工作簿可能为空字符串。
        active: 是否为 WPS 当前活动工作簿（仅用于界面标记）。
    """

    kind: BookKind
    name: str
    full_path: str = ""
    active: bool = False


@dataclass(frozen=True)
class SheetInfo:
    """工作表（分表）的元信息。"""

    name: str
    visible: bool = True


@dataclass(frozen=True)
class BookMeta:
    """离线/在线读取到的工作簿元信息。"""

    sheets: list[SheetInfo] = field(default_factory=list)
    defined_names: list[str] = field(default_factory=list)
    dimensions: dict[str, str] = field(default_factory=dict)


@dataclass(frozen=True)
class LinkOptions:
    """生成书签地址时的格式选项。

    Attributes:
        flavor: ``wps`` 生成 ``B表#'sheet2'!A1``；``excel`` 生成 ``[B表.xlsx]sheet2!A1``。
        include_extension: 地址中的工作簿名是否保留扩展名。
        absolute_path: 是否使用完整路径代替文件名。
        always_quote_sheet: WPS 格式下是否强制给工作表名加单引号（与 WPS 自身写法保持一致）。
    """

    flavor: LinkFlavor = "wps"
    include_extension: bool = True
    absolute_path: bool = False
    always_quote_sheet: bool = True


@dataclass(frozen=True)
class LinkSpec:
    """一条待生成的书签规格（用户意图的结构化表达）。"""

    book_name: str
    book_path: str = ""
    sheet: str = ""
    target: str = "A1"
    target_kind: TargetKind = "cell"
    display_text: str = ""
    options: LinkOptions = field(default_factory=LinkOptions)


@dataclass(frozen=True)
class PreparedLink:
    """已经计算好的书签：地址、公式与最终显示文本。"""

    address: str
    formula: str
    display_text: str
    spec: LinkSpec
    book_address: str  # Hyperlinks.Add 的 Address 参数（工作簿文件名/路径）
    sub_address: str  # Hyperlinks.Add 的 SubAddress 参数（'sheet2'!A1 或定义名称）


@dataclass(frozen=True)
class InsertResult:
    """写入 WPS 单元格后的结果。"""

    method: str
    address: str
    formula: str
