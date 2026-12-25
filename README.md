# WPS 超链接书签（wps-linker）

WPS 表格和 WPS 文字（Word）在插入跨文件超链接时，没有 Microsoft Office 那样顺手的“书签”选择界面：
表格只能手写 `B表#'sheet2'!A1`，文字则要先在目标文档里建书签（或者手写 Excel 分表地址）、再手动填写地址与书签名。本工具把这件事变成可视化选择：

- **WPS 表格**：选目标工作簿 → 选分表 → 一键写入当前单元格；链接固定定位到目标表的 A1，显示文本沿用当前单元格原有内容。
  目标也可以选 **Word 文档**（不读分表/书签，直接链接到文档本身）；选中**图片**时可直接给图片加超链接。
- **WPS 文字（Word）**：选目标文档或 **Excel 工作簿** → 选书签 / 工作表（可选）→ 在光标/选区处插入超链接；显示文本沿用选中文字，未选中文字时显示 `文档名/书签名`（表格目标为 `工作簿/工作表`）。没有书签、或选择“仅链接到文档/工作簿”时直接链接到文件本身；选 Excel 分表时固定定位到该表 A1。

```
表格书签地址   B表.xlsx#'sheet2'!A1
HYPERLINK      =HYPERLINK("B表.xlsx#'sheet2'!A1","跳转到明细")
表格→Word 文档  D:\资料\B表.docx（不读分表/书签，直接链接文档本身）
文字书签链接   D:\资料\B表.docx#小结（Word 内部以 Address + SubAddress 保存）
文字→Excel 分表  D:\资料\B表.xlsx#'汇总'!A1（Address=工作簿完整路径，SubAddress='工作簿'!A1）
```

本仓库提供两种形态：

| 形态 | 说明 |
| --- | --- |
| **WPS 加载项**（推荐） | 直接嵌入 WPS 功能区，**同时支持 WPS 表格与 WPS 文字**；任务窗格内选择目标后一键插入，**不需要 Python 和 COM**；在 Windows 上双击 `addin\install.bat` 即可 |
| Python 独立工具（原方案） | 独立窗口 + COM 连接 WPS，需要 Python 环境；除单条插入外还带批量目录/匹配选区等能力，适合没有权限装加载项或需要打包 exe 的场景 |

## 一、WPS 加载项（嵌入 WPS 功能区，支持表格与文字）

安装后在 WPS 表格和 WPS 文字的功能区都会新增 **【超链接书签】** 选项卡，点击 **【书签面板】** 在右侧打开任务窗格。
表格版界面如下：

![任务窗格](docs/taskpane.png)

### 安装

1. 把 `addin` 目录（连同本仓库）放到 Windows 上的任意位置；
2. 双击 `addin\install.bat` —— 脚本会把加载项分别复制到
   `%APPDATA%\kingsoft\wps\jsaddons\WPSLinker_1.4.2`（表格）与 `WPSLinkerWord_1.4.2`（文字），
   并在同目录 `publish.xml` 中注册 `WPSLinker`（`type="et"`）和 `WPSLinkerWord`（`type="wps"`）两条
   （只新增/更新本加载项的条目，**不影响已有的其它加载项**，不需要管理员权限）；
3. **完全退出并重新启动 WPS**（重新打开任意表格或文档）；
4. 功能区会出现 **【超链接书签】** 选项卡，点击 **【书签面板】**。

再次点击【书签面板】会在显示/隐藏之间切换；窗格宽度默认 380px，可拖动调整。

> 升级：直接用新版覆盖 `addin` 后再运行一次 `install.bat`，脚本会删除旧的 `WPSLinker_*` / `WPSLinkerWord_*`
> 目录并更新 `publish.xml` 中的两条条目。
>
> 卸载：双击 `addin\uninstall.bat`，然后重启 WPS（会同时移除表格与文字两个加载项）。

### 使用

1. 在 WPS 里打开目标工作簿（如 `B表.xlsx`）和要插入链接的表格（如 `A表.xlsx`）；
2. 在 `A表` 选中要放链接的单元格（单元格里已有的文字会原样保留为链接的显示文本；空单元格默认显示为
   `工作簿名/工作表名`，例如 `B表/sheet1`）。任务窗格顶部会显示当前单元格地址与“原内容”；
3. 打开【书签面板】，“文件”下拉选择 `B表.xlsx`（列出 WPS 中**已打开**的工作簿/Word 文档；也可以点“浏览…”
   选择本地 `.xlsx / .xlsm / .xls` 或 `.docx / .doc` 文件）；
4. “工作表”选择 `sheet2`（隐藏表会标注“（隐藏）”，并显示已用区域）；
5. 点击 **插入到当前单元格**（写入方式同样为自动三级回退，见下文）。

链接**固定定位到目标工作表的 A1**；窗格内不显示书签地址与公式，写入成功后下方“反馈”会给出实际地址
与显示文本。任务窗格每 400ms 轻量轮询当前选中对象（若单次读取耗时偏大，会自动放缓到最多 1.5s，避免拖慢
WPS 本身）；单选单元格时直接复用 `Selection` 读取地址与内容，不再重复访问 `ActiveCell`，因此在表格里点选其它
单元格后“当前单元格”和“原内容”会更快自动更新。

**目标选 Word 文档**：下拉里带 `[Word]` 前缀的条目（已打开的 Word 文档，或通过“浏览…”选择的本地 `.docx / .doc`
文件）不读取分表/书签，工作表下拉会禁用并提示“（链接到 Word 文档本身）”，点击插入后直接写入文档完整路径
（如 `D:\资料\说明.docx`），空单元格的显示文本取文档名（如 `说明.docx`）。

**给图片加超链接**：在表格里点击选中图片后，窗格顶部会从“当前单元格”切换为“当前对象”，显示
`图片「图片名」`，按钮变为 **插入到当前图片**；此时点击插入会把超链接直接写到图片上，不会改动之前选中的
单元格。图片没有显示文本，因此不写 TextToDisplay；链接目标同样支持 Excel 分表和 Word 文档。

> **链接路径**：写入的超链接地址优先使用**完整路径**（例如 `D:\资料\B表.xlsx#'sheet2'!A1`）。WPS 点击只写
> 文件名的链接时会按当前工作簿所在目录查找，跨目录会提示“无法打开指定的文件”；改成完整路径后，目标文件与
> 当前表格不在同一文件夹也能跳转。点“浏览…”会调用 WPS 原生文件对话框取得完整路径，并通过
> `wps.FileSystem` 读取工作簿内容；若个别版本缺少该接口，则回退到网页文件选择框，此时只能按文件名相对定位，
> 写入后“反馈”会提示“未取得完整路径”。

> **样式处理**：插入超链接后会**保留超链接的蓝色字体与下划线**，同时按写入前的快照还原原有**字号、
> 字体名、加粗/斜体、水平/垂直对齐、自动换行、缩进、数字格式、填充色**，以及**上/下/左/右边框**的线型、
> 粗细和颜色，避免 WPS 在添加或清除超链接时把原有排版和边框清掉。斜向边框（对角线）不参与还原，
> 因为 WPS 对斜向边框索引读取会返回非空值，还原反而会在单元格里画出多余的 X 形斜线。
>
> 空单元格的读取会依次尝试 `Value2`、`Value`、`Text`；WPS 某些版本把 `Value` 暴露成方法，读取时会先调用
> 并只接受标量结果，不会把 `function Value() { [native code] }` 当作单元格内容。空单元格插入时还会先把
> 默认显示文本（`工作簿/工作表`）填进单元格再创建超链接；若 WPS 的 `Hyperlinks.Add` 仍丢掉文字，会用
> `Hyperlink.TextToDisplay` 或 `Value2` 兜底写回，确保链接一定带有可见文本。

### WPS 文字（Word）版

文字版任务窗格界面如下（功能区入口与表格版相同）：

![文字版任务窗格](docs/word-taskpane.png)

使用步骤：

1. 在 WPS 文字中打开要插入链接的文档（如 `A表.docx`），把光标放到目标位置，或选中要变成链接的文字；
2. 在目标文档（如 `B表.docx`）中按需做好书签：选中文字后点 **插入 → 书签**，输入书签名并添加；没有书签也可以；
   目标是 Excel 工作簿时无需建书签，直接准备好工作簿即可；
3. 打开【书签面板】，“文档”下拉选择 `B表.docx` 或 `[表格] B表.xlsx`（列出 WPS 中**已打开**的文档与工作簿，
   也可以点“浏览…”选择本地 `.docx / .docm / .doc / .wps / .xlsx / .xlsm / .xls / .et` 文件）；
4. “书签”选择 `小结`（或“（仅链接到文档，不定位书签）”）；选择的是工作簿时，标签变为“工作表”，选择
   `汇总` 等分表（或“（仅链接到工作簿，不定位工作表）”），点击 **插入到当前位置**。

行为说明：

- **书签可选**：书签下拉末尾始终有“（仅链接到文档，不定位书签）”选项；目标文档没有书签、书签读取失败，或选择
  本地旧格式 `.doc / .wps` 时，自动使用该选项，直接写入文档路径，不读取/校验书签。
- **显示文本**：选中文字时沿用选中文字；仅在光标处（未选中文字）时，定位书签默认显示 `文档名/书签名`（如 `B表/小结`），
  链接 Excel 分表默认显示 `B表/汇总`，仅链接文档或工作簿时默认显示 `B表.docx` / `B表.xlsx`，并把这行文字作为链接文本插入。
- **链接地址**：跨文档书签链接写入目标文档的完整路径 + 书签名（Word 内部保存为 `Address` 与 `SubAddress`）；
  目标就是当前文档时优先写文档内书签链接（`Address` 留空，只带书签名），失败再回退完整路径；仅链接文档本身时
  一律写入完整路径（不写空的内部链接）。链接 Excel 分表时写入 `Address=工作簿完整路径`、
  `SubAddress='工作表'!A1`（工作簿名与工作表名按 WPS 写法加单引号并转义单引号）；若某个 WPS 版本不接受拆分的
  `SubAddress` 而写入报错，会自动回退为 `Address=路径#'工作表'!A1`、`SubAddress` 留空。点“浏览…”会调用 WPS 原生
  文件对话框取得完整路径，再通过 `FileSystem` + `pako` 解压读取本地 docx 的书签 / xlsx 的工作表；若回退到网页
  文件框拿不到路径，“反馈”会提示“未取得完整路径”。
- **格式**：Word 会把链接文字套用超链接样式（通常为蓝色下划线），这是 Word 自身行为；选中文字原有内容不会被替换。
  若某个 WPS 版本不支持在光标处直接由 `Hyperlinks.Add` 生成文字，会自动改为先插入显示文本、再选中它创建超链接。
- **书签与工作表来源**：已打开文档通过 `Document.Bookmarks` 枚举；本地文档通过解析 `word/document.xml` 中的
  `w:bookmarkStart` 获取；两侧都会忽略 `_GoBack`、`_Toc` 等下划线开头的隐藏书签。已打开的 Excel 工作簿通过
  `wps.EtApplication()` 读取 `Worksheets`；本地 `.xlsx / .xlsm` 通过解析 `xl/workbook.xml` 的 `<sheet name="…">`
  读取工作表名称（不加载 SheetJS，兼容 Win7）。若当前 WPS 文字版本不支持 `wps.EtApplication` 或拿不到已打开
  的工作簿，下拉里不会出现 `[表格]` 项，直接点“浏览…”选择本地 xlsx 即可。
- **格式限制**：本地“浏览…”会解析 `.docx / .docm / .dotx / .dotm` 的书签；`.doc / .wps` 旧格式无法读取书签，
  会自动作为“仅链接到文档本身”的目标加入列表，可直接插入文档链接。`.xls / .et` 旧格式工作簿无法解析工作表，
  会自动作为“仅链接到工作簿”的目标；选 `.xlsx / .xlsm` 且解析失败时同样退回仅链接工作簿。

### 加载项结构与调试

```
addin/
├── ribbon.xml                 # 自定义功能区：选项卡「超链接书签」+ 按钮「书签面板」
├── index.html / main.js       # WPS 自动加载的入口页，引入 util.js 与 ribbon.js
├── js/
│   ├── util.js                # GetUrlPath()、WPS_Enum 等公共工具
│   ├── ribbon.js              # OnAddinLoad / OnAction：按宿主（表格/文字）创建并切换对应任务窗格
│   ├── linker-core.js         # 表格纯函数：地址/公式/校验/xlsx 元信息解析（浏览器与 Node 通用）
│   ├── wps-adapter.js         # 表格 JSAPI 适配层（读写工作簿、三级回退写入、演示后端）
│   ├── taskpane.js            # 表格任务窗格交互逻辑
│   ├── word-core.js           # 文字纯函数：书签地址生成、docx 书签解析（ZIP + pako 解压）
│   ├── word-adapter.js        # 文字 JSAPI 适配层（读取文档/书签/选区、插入超链接、演示后端）
│   └── word-taskpane.js       # 文字任务窗格交互逻辑
├── ui/taskpane.html           # 表格任务窗格页面
├── ui/word-taskpane.html      # 文字任务窗格页面
├── css/taskpane.css           # 两个任务窗格共用样式
├── images/bookmark.svg        # 功能区按钮图标
├── libs/xlsx.full.min.js      # SheetJS 0.18.5（Apache-2.0，ES5 语法，兼容 Win7 旧内嵌浏览器），读取本地 xlsx 元信息
├── libs/pako.min.js           # pako 1.0.11（MIT，ES5 语法），解压本地 docx 中的 document.xml
├── install.bat / install.ps1  # 安装（复制到表格/文字两个目录 + 合并 publish.xml）
└── uninstall.bat / uninstall.ps1
```

- **浏览器预览**：直接用 Chrome/Edge 打开 `addin\ui\taskpane.html`。检测不到 WPS 接口时会自动进入
  **演示模式**（黄条提示），选择工作簿/分表与插入都能点，写入只做模拟。
- **排查问题**：如果功能区没有出现“超链接书签”，先确认 `publish.xml` 中是否有 `name="WPSLinker"` 的
  条目、`jsaddons\WPSLinker_1.4.2\index.html` 是否存在，然后完全退出 WPS（任务管理器确认没有 `et.exe`）
  再启动。WPS 个人版/专业版或企业策略可能限制 JS 加载项，此时可改用下面的 Python 独立工具。
- **离线特性**：加载项页面通过本地 `file://` 加载，不联网；安装只是复制文件 + 写一行 `publish.xml`。

## 二、Python 独立工具（原方案）

独立窗口界面（WPS 地址格式）：

![界面预览](docs/screenshot.png)

### 功能

- **选择目标工作簿**：自动列出 WPS 中已打开的工作簿（标记“当前”），也可以用“浏览文件…”离线读取本地
  `.xlsx / .xlsm / .xltx / .xltm / .xls`（`.xls` 需要 `xlrd`）。
- **选择书签位置**：工作表（隐藏表会标注“隐藏”，并显示已用区域）、单元格（如 `A1`、`$b$3` 自动规范化）
  或工作簿级定义名称。
- **实时预览与复制**：同时给出「书签地址」和「HYPERLINK 公式」，各自可一键复制到剪贴板。
- **写入 WPS**：
  - 写入方式：`自动（推荐）` / `HYPERLINK 公式` / `仅地址文本`；
  - “自动”按三级回退写入：拆分 `Address + SubAddress` → 完整地址放进 `Address`（等价于在 WPS
    “超链接 → 地址”栏输入 `B表#'sheet2'!A1`）→ 写入 `HYPERLINK(...)` 公式，尽量覆盖不同版本 WPS
    的差异；
  - 插入前会清除单元格原有超链接，避免叠加。
- **格式选项**：WPS 地址（`B表.xlsx#'sheet2'!A1`）/ Excel 地址（`[B表.xlsx]sheet2!A1`）、
  是否含扩展名、是否使用完整路径。
- **批量能力**（连接 WPS 时）：
  - `批量生成目录…`：勾选目标工作簿的多个分表，从当前选区左上角向下逐行写入目录，显示文本为工作表名；
  - `匹配选区文本`：选中一片区域，其中文本与目标工作簿工作表名一致的单元格会自动变成指向该表的超链接，
    原文本保留为显示文本。
- **离线模式**：没有连接 WPS 时界面照常可用——浏览本地工作簿、预览并复制地址/公式；批量目录会复制
  多行 `HYPERLINK` 公式，在 WPS 选中起始单元格后直接 `Ctrl+V` 即可粘贴成公式列。

### 环境要求

- **Windows 10/11**：通过 COM 控制 WPS 需要 Windows；其他系统只能使用离线模式（浏览文件 + 复制）。
- **Python 3.10+**（建议 Python 与 WPS 位数一致，如 64 位 WPS 配 64 位 Python）。
- **WPS 表格**：会依次尝试 ProgID `Ket.Application`、`ET.Application`、`Excel.Application`。

### 安装与运行

```bat
cd wps-linker
python -m pip install -r requirements.txt
python run.py
```

也可以双击 `start.bat`（自动安装依赖并用 `pythonw` 启动，不留控制台窗口）。

安装为包后也可以用命令行启动：

```bat
python -m pip install -e .
wps-linker
:: 或
python -m wps_linker
```

### 使用步骤

1. 在 WPS 中打开目标工作簿（如 `B表.xlsx`），以及你要插入链接的工作簿（如 `A表.xlsx`）。
2. 在 `A表` 中选中要放超链接的单元格，然后切回本工具（切回时“当前单元格”会自动刷新）。
3. “工作簿”下拉选择 `B表.xlsx`（也可以用“浏览文件…”选磁盘上的文件）。
4. “工作表”选择 `sheet2`，“定位到”填 `A1`（或切换到“定义名称”选择名称）。
5. 在“显示文本”填写想显示的文字（留空则显示为 `sheet2!A1`），确认下方预览。
6. 点击 **插入到当前单元格**，A 表该单元格即成为可点击的书签链接。

批量生成目录：

1. 先选好目标工作簿，再在 WPS 中选中 A 表里目录的起始单元格；
2. 点击“批量生成目录…”，勾选要生成的分表、确认每个分表的定位单元格（默认 `A1`）；
3. 点击确定（会再次确认覆盖写入），目录从起始单元格向下生成。

## 写入方式与回退逻辑

| 写入方式 | 行为 |
| --- | --- |
| 自动（推荐） | 先尝试 `Hyperlinks.Add(Anchor, Address, SubAddress)` 拆分写法；失败则把完整地址放进 `Address`；再失败则写 `HYPERLINK` 公式 |
| HYPERLINK 公式 | 只在单元格写入 `=HYPERLINK("地址","显示文本")` |
| 仅地址文本 | 把地址作为纯文本写入单元格（仅用于调试或二次加工） |

拆分写法对应 `Address = "B表.xlsx"`、`SubAddress = "'sheet2'!A1"`，会生成标准的 xlsx 外部超链接
关系；完整地址写法与手动在 WPS 超链接对话框“地址”栏输入 `B表#'sheet2'!A1` 等价。

## 打包为 EXE

在 Windows 上双击 `build.bat`，或手动执行：

```bat
python -m pip install pyinstaller -r requirements.txt
pyinstaller --noconfirm --clean --onefile --windowed ^
  --name WPSLinker ^
  --paths src ^
  --hidden-import win32com.client ^
  --hidden-import pythoncom ^
  --hidden-import pywintypes ^
  --collect-submodules openpyxl ^
  run.py
```

产物为 `dist\WPSLinker.exe`。未签名程序首次运行可能被 SmartScreen 拦截，选择“更多信息 → 仍要运行”
即可。

## 常见问题

**加载项相关**

- **功能区没有出现“超链接书签”**：确认已运行过 `addin\install.bat`，`%APPDATA%\kingsoft\wps\jsaddons\publish.xml`
  中有 `name="WPSLinker"` 条目且 `WPSLinker_1.4.2\index.html` 存在；然后完全退出 WPS（任务管理器确认 `et.exe`
  已结束）再重新打开。仍不行时，用 Chrome/Edge 打开 `addin\ui\taskpane.html`，能看到“演示模式”就说明
  加载项文件本身完好，问题在 WPS 是否允许加载离线 JS 加载项（部分政企版本/策略会禁用）。
- **点击“书签面板”没有反应或窗格空白**：先再点一次（按钮是显示/隐藏切换）；仍空白时看是否加载项目录被
  移动过——`publish.xml` 里 `url` 指向 `%APPDATA%\kingsoft\wps\jsaddons` 下的文件夹名，不要手动改目录名；
  也可以删除 `publish.xml` 中本加载项条目后重跑 `install.bat`。
- **任务窗格与 WPS 断连**：个别版本启动时 `Application` 注入较慢，任务窗格会重试约 2 秒，超时后进入演示
  模式；此时点“刷新”或在 WPS 中切换一下表格再打开窗格。
- **Windows 7 上安装报错或任务窗格样式错乱**：Win7 自带 PowerShell 2.0，`install.ps1` / `uninstall.ps1` 已改用兼容写法
  （不再依赖 `-Directory` 等新参数）；批处理不再执行 `chcp 65001`（Win7 的 PowerShell 2.0 在 UTF-8 控制台代码页下
  `Write-Host` 会报 Win32 内部错误 0x1F）；任务窗格样式也已去掉 CSS 变量并用内联色值，避免旧内嵌浏览器不支持；
  本地文件解析库换成 ES5 版 SheetJS 0.18.5。若仍异常，请确认 WPS 版本支持 `jsaddons` 离线加载项，并注意
  关闭并重启 WPS 后再试。
- **个人版能用吗**：WPS 个人版一般支持 `jsaddons` 离线加载项；若你的版本禁用了 JS 加载项，请用 Python
  独立工具（功能完全一致）。
- **安装会覆盖我已有的加载项吗**：不会。`install.ps1` 只在 `publish.xml` 中删除 `name="WPSLinker"` /
  `name="WPSLinkerWord"` 或 `url` 以 `WPSLinker_` / `WPSLinkerWord_` 开头的旧条目，再追加两条新条目；
  若原 `publish.xml` 损坏会先备份为 `publish.xml.bak`。
- **WPS 文字里没有出现【超链接书签】**：确认 `publish.xml` 里有 `type="wps"` 的 `WPSLinkerWord`
  条目且 `jsaddons\WPSLinkerWord_1.4.2\index.html` 存在，然后完全退出 WPS（任务管理器确认没有 `wps.exe`）再打开；
  文档没有书签不影响使用，可直接“仅链接到文档”，需要定位时再通过 **插入 → 书签** 添加（书签名不能超过 40 个字符、不能带空格）。

**链接与写入相关**

- **显示“未连接 WPS（离线模式）”**（Python 工具）：确认 WPS 已启动（最好已打开工作簿），再点“刷新连接”；确认已安装
  `pywin32`；若 WPS 为 32 位而 Python 为 64 位，建议改用同位数 Python；如果 WPS 以管理员身份运行，
  本工具也需要以管理员身份启动（否则 COM 会因权限级别不同而拒绝连接）。企业策略禁用 COM 时无法连接，
  可使用离线模式 + 剪贴板。
- **点击链接提示“无法打开指定的文件”**：加载项现在会写入完整路径；若仍出现，先确认目标文件没有被移动/改名。
  通过“浏览…”选择的文件如果提示“未取得完整路径”（旧 WPS 缺少 `FileSystem` 接口），可改为在 WPS 中打开目标
  工作簿后从下拉列表选择（会自动带出完整路径）。Python 独立工具则勾选“完整路径”后重新生成。
- **`.et` 文件无法浏览**：暂不支持直接解析 `.et` 二进制格式，请在 WPS 中打开后从“已打开的工作簿”选择，
  或另存为 `.xlsx`。
- **Word 链接点了没跳到书签 / 提示找不到文档**：确认目标文档里存在该书签（可在 WPS 中按 `Ctrl+G` 定位书签），
  且目标文档没有被移动或改名；Word 版同样写入完整路径。若本地文件来自网页文件选择框且“反馈”提示“未取得完整
  路径”，请改为在 WPS 中打开目标文档后从下拉列表选择。
- **Word 书签下拉为空**：文档里没有书签（或只有 `_GoBack` 这类隐藏书签）。此时下拉会自动选中“（仅链接到文档，
  不定位书签）”，点击插入即可直接链接文档本身；需要定位到具体位置时，再在目标文档中选中文字 → **插入 → 书签** 添加。
- **Excel 里想跳到 Word 文档**：在表格任务窗格的“文件”下拉里选 `[Word] xxx.docx`（已打开的 Word 文档或
  “浏览…”选择的本地文档），不读分表/书签，直接链接到文档本身。
- **点图片后窗格还显示旧单元格**：1.4.0 起会识别选中的图片，顶部切换为“当前对象：图片「xxx」”，按钮变为
  “插入到当前图片”；插入只写图片超链接，不会改动旧单元格。若选中图片后仍显示单元格，请确认图片是**单击选中**
  （出现图片边框控制点）而不是进入单元格编辑状态，然后把“反馈”或截图发我。
- **隐藏工作表**：下拉中会显示“（隐藏）”，可以生成链接，但跳转后表格内容不可见，属于 WPS 自身行为。
- **目录批量写入会不会撤销不了**：目录写入会覆盖起始单元格下方的已有内容（确认框会提示），建议操作前
  先保存或备份；目录生成后不要依赖撤销（COM 写入不一定进入 WPS 撤销栈）。
- **WPS 的个人版/专业版差异**：不同版本对 `Hyperlinks.Add` 参数支持略有差异，因此默认用三级回退；
  如果自动方式最终写入的是公式，日志会提示“已自动回退公式”。也可以直接切到“HYPERLINK 公式”或复制
  地址手动粘到 WPS 超链接对话框。

## 项目结构

```
wps-linker/
├── addin/                          # WPS 加载项（嵌入功能区，详见上文「加载项结构」）
├── run.py                          # Python 版源码启动入口
├── start.bat / build.bat           # Windows 启动与 PyInstaller 打包脚本
├── pyproject.toml / requirements.txt
├── src/wps_linker/
│   ├── config.py                   # 常量、ProgID 顺序、写入方式选项
│   ├── core/                       # 纯领域逻辑（无 IO / 无界面）
│   │   ├── models.py               # BookRef / SheetInfo / LinkSpec / PreparedLink …
│   │   ├── address.py              # 地址、拆分地址、HYPERLINK 公式生成
│   │   └── workbook_reader.py      # openpyxl/xlrd 离线读取工作表与定义名称
│   ├── infra/com_bridge.py         # WPS/Excel COM 桥接（三级写入回退）
│   ├── services/link_service.py    # 业务编排：读取 → 生成 → 写入
│   └── ui/main_window.py           # Tkinter 主窗口 + 批量目录对话框
├── tests/                          # Python 单元测试（28 个）
├── tests-addin/                    # 加载项 Node 单元测试（126 个）
│   ├── core.test.js
│   ├── adapter.test.js
│   ├── word.test.js
│   ├── ribbon.test.js
│   └── fixtures/
│       ├── B表.xlsx
│       └── B表.docx
└── docs/                           # 界面截图（taskpane.png / word-taskpane.png）
```

分层原因：地址格式、Excel 规则、校验都是纯函数，方便单测；COM 调用全部限制在
`infra/com_bridge.py`，加载项侧对应的是 `addin/js/wps-adapter.js`——两套壳共用同一套地址规则和三级回退，
以后接入 Excel 也只需要替换这一层。

## 测试与代码质量

```bash
# Python 独立工具
pytest            # 28 passed（如遇到 pytest 插件加载异常：PYTEST_DISABLE_PLUGIN_AUTOLOAD=1 pytest）
ruff check src tests

# WPS 加载项
node --test tests-addin/*.test.js    # 126 passed（Node 18+，无需安装依赖）
```

- Python 测试覆盖：WPS/Excel 两种地址格式、引号与单引号转义、单元格/定义名称校验、公式转义、xlsx 元信息读取、
  损坏文件与 `.et` 的错误提示、服务层编排（使用内存假 Bridge，无需 Windows）。
- 加载项测试覆盖：表格核心纯函数（地址/公式/校验/`targetKind="file"` 文档地址/SheetJS 解析）、伪造 `Application`
  下的 `listBooks / listWordDocs / loadMeta / activeCellInfo（单元格与图片 Selection / ShapeRange）/ insert（三级回退、
  显示文本取单元格原内容、空单元格预填与丢字兜底、Value 为方法时的读取、保留链接蓝色下划线并还原字号/对齐/边框/填充、
  Word 文档目标与图片锚点超链接）`；文字核心纯函数（书签校验、完整路径/同文档链接、仅链接文档、Excel 分表链接、docx 书签解析、xlsx 工作表解析）与假
  Word 应用下的 `listDocs / loadBookmarks / selectionInfo / insert（选区文字、默认显示文本、同文档内部链接、
  仅链接文档、多项回退、光标处先插文字再转链接）`；功能区回调 `toggleTaskPane` 的表格/文字宿主分流、创建/显隐切换/ID
  失效重建，以及 `ribbon.xml` 回调与 `ribbon.js` 函数的一致性。
- 界面另用 Playwright + Chromium 验证过：两个任务窗格的演示模式与伪造 WPS 环境、320px/380px 窄面板无横向
  滚动、本地文件读取（表格用 SheetJS，文字用 FileDialog + FileSystem + pako 解析 docx 书签）；这一步依赖
  浏览器环境，未放进 `tests-addin`。

## 其他实现路线对比

| 路线 | 优点 | 代价 |
| --- | --- | --- |
| WPS JS 加载项（已内置 `addin/`） | 体验最原生：功能区按钮 + 任务窗格；不依赖 Python/COM | 需要部署加载项，受 WPS 版本/策略影响 |
| Python 独立工具（已内置 `src/`） | 不需要安装加载项；WPS 打开即可用；可打包成单个 exe | 依赖 COM 与 Python；需要保持 WPS 运行 |
| VBA / JS 宏 | 单文件随工作簿走 | WPS 个人版默认没有 VBA 环境；需要用户启用宏 |

两种已实现形态共用同一套地址生成与三级回退规则；VBA 宏未实现，如果工作簿必须“自带功能”再考虑这一路线。
