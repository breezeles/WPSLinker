/*!
 * WPS 超链接书签 - WPS 表格 JSAPI 适配层
 *
 * 把“列出工作簿 / 读取分表 / 写入超链接 / 批量目录 / 选区匹配”封装成统一后端，
 * 任务窗格只调用这里的方法，不直接散落 WPS API 细节。
 *
 * 说明：
 * - WPS 加载项 JSAPI 为同步调用（与 VBA 对象模型一致），因此本文件全部使用同步写法；
 * - 写入超链接采用三级回退：拆分 Address+SubAddress → 完整地址 → HYPERLINK 公式；
 * - 提供 createDemoBackend()，在没有 WPS 环境（如浏览器直接打开预览）时用于展示界面。
 */
(function (root) {
  "use strict";

  // 浏览器里由 linker-core.js 先挂到 window.LinkerCore；Node 测试环境走 require
  var Core =
    (root && root.LinkerCore) ||
    (typeof require === "function" ? require("./linker-core.js") : null);

  /** 取得当前 WPS 表格的 Application 对象（兼容 window.Application 与 wps.EtApplication）。 */
  function getEtApp() {
    try {
      if (typeof window !== "undefined" && window.Application) {
        return window.Application;
      }
    } catch (e) {
      // 忽略访问异常，继续尝试 wps 入口
    }
    try {
      if (typeof wps !== "undefined" && wps && typeof wps.EtApplication === "function") {
        var app = wps.EtApplication();
        if (app) {
          return app;
        }
      }
    } catch (e2) {
      // 忽略
    }
    return null;
  }

  function hasWps() {
    return !!getEtApp();
  }

  function errorText(err) {
    if (!err) {
      return "未知错误";
    }
    if (err.message) {
      return String(err.message);
    }
    return String(err);
  }

  /** 安全读取对象属性（部分 WPS 版本访问某些属性会抛异常）。 */
  function safeGet(obj, prop, fallback) {
    try {
      var value = obj[prop];
      return value === undefined || value === null ? fallback : value;
    } catch (e) {
      return fallback;
    }
  }

  // Address 的访问方式在同一个 WPS 进程里不会变（有的版本是方法，有的是属性）。
  // 记住探测结果，轮询当前单元格时少一次跨进程属性读取。
  var addressAccess = null;

  /**
   * 读取 Range 的原始地址字符串（保留 $ 与区域冒号）。
   * @param {Object} range WPS Range
   * @returns {string|null} 原始地址；不是 Range 或读取失败返回 null
   */
  function rawRangeAddress(range) {
    if (!range) {
      return null;
    }
    if (addressAccess === "method") {
      try {
        var called = range.Address();
        if (called !== undefined && called !== null) {
          return called;
        }
      } catch (eCached) {
        addressAccess = null;
      }
    } else if (addressAccess === "prop") {
      try {
        var got = range.Address;
        if (got !== undefined && got !== null && typeof got !== "function") {
          return got;
        }
      } catch (eCached2) {
        addressAccess = null;
      }
    }

    var readable = false;
    try {
      var value = range.Address;
      readable = true;
      if (typeof value === "function") {
        var result = value.call(range);
        addressAccess = "method";
        return result === undefined || result === null ? null : result;
      }
      if (value !== undefined && value !== null) {
        addressAccess = "prop";
        return value;
      }
    } catch (e1) {
      readable = false;
    }
    // 属性可以正常读取但为空，说明该对象本来就没有 Address（例如 Shape），直接返回，避免抛异常拖慢轮询
    if (readable) {
      return null;
    }
    try {
      var fallback = range.Address();
      addressAccess = "method";
      return fallback === undefined || fallback === null ? null : fallback;
    } catch (e2) {
      return null;
    }
  }

  /**
   * 读取 Range 的地址。
   * WPS JSAPI 中 Address() 是方法，这里兼容“方法/属性”两种形态。
   * @param {Object} range WPS Range 对象
   * @param {boolean} keepRange 是否保留区域（如 A1:B2）；false 时只取左上角单元格
   * @returns {string} 去掉 $ 的地址，失败返回空字符串
   */
  function rangeAddress(range, keepRange) {
    if (!range) {
      return "";
    }
    var raw = rawRangeAddress(range);
    if (raw === null || raw === undefined) {
      return "";
    }
    var text = String(raw).replace(/\$/g, "");
    if (!keepRange && text.indexOf(":") >= 0) {
      text = text.split(":")[0];
    }
    return text;
  }

  function getActiveCell(app) {
    try {
      var cell = app.ActiveCell;
      if (cell) {
        return cell;
      }
    } catch (e) {
      // 没有活动单元格时继续用选区兜底
    }
    try {
      var selection = app.Selection;
      if (selection && selection.Cells) {
        return selection.Cells.Item(1, 1);
      }
    } catch (e2) {
      // 忽略
    }
    return null;
  }

  function getActiveSheet(app) {
    try {
      var sheet = app.ActiveSheet;
      if (sheet) {
        return sheet;
      }
    } catch (e) {
      // 继续尝试 ActiveWorkbook.ActiveSheet
    }
    try {
      var wb = app.ActiveWorkbook;
      if (wb) {
        return wb.ActiveSheet;
      }
    } catch (e2) {
      // 忽略
    }
    return null;
  }

  function findWorkbook(app, book) {
    var books = app.Workbooks;
    var count = Number(books.Count);
    var targetFull = String(book.fullPath || "").toLowerCase();
    var targetName = String(book.name || "").toLowerCase();
    var fallback = null;
    for (var i = 1; i <= count; i++) {
      var wb = books.Item(i);
      var name = String(safeGet(wb, "Name", ""));
      var full = String(safeGet(wb, "FullName", ""));
      if (targetFull && full.toLowerCase() === targetFull) {
        return wb;
      }
      if (!fallback && name.toLowerCase() === targetName) {
        fallback = wb;
      }
    }
    return fallback;
  }

  /** 取当前环境中的 wps.FileSystem（用于读取本地工作簿内容）。 */
  function getWpsFileSystem() {
    try {
      if (typeof wps !== "undefined" && wps && wps.FileSystem) {
        return wps.FileSystem;
      }
    } catch (e) {
      // 忽略访问异常
    }
    try {
      if (typeof window !== "undefined" && window.FileSystem) {
        return window.FileSystem;
      }
    } catch (e2) {
      // 忽略
    }
    return null;
  }

  /** 取路径中的文件名（兼容 \ 与 / 分隔符）。 */
  function baseName(path) {
    var text = String(path || "");
    var slash = Math.max(text.lastIndexOf("\\"), text.lastIndexOf("/"));
    return slash >= 0 ? text.slice(slash + 1) : text;
  }

  /**
   * 取完整路径所在目录，保留末尾分隔符（供 FileDialog.InitialFileName 使用）。
   * 例：D:\program\A表.xlsx → D:\program\；D:\A表.xlsx → D:\
   * @param {string} fullPath 完整文件路径
   * @returns {string} 目录路径；无法解析时返回空字符串
   */
  function dirOfPath(fullPath) {
    var text = String(fullPath || "");
    var slash = Math.max(text.lastIndexOf("\\"), text.lastIndexOf("/"));
    if (slash <= 0) {
      return "";
    }
    // 末尾带分隔符：D:\A.xlsx 的 "D:" 会被对话框当成盘符相对路径，必须保留 "\"
    return text.slice(0, slash) + text.charAt(slash);
  }

  /**
   * 取当前正在编辑的工作簿所在目录。
   * 点击“浏览…”时以该目录作为对话框起始位置，避免从系统默认目录或上次目录找起。
   * @param {Object} app WPS Application
   * @returns {string} 目录路径（如 D:\program\）；拿不到时返回空字符串
   */
  function currentBookDir(app) {
    var wb = safeGet(app, "ActiveWorkbook", null);
    if (!wb) {
      return "";
    }
    var dir = dirOfPath(readText(wb, "FullName"));
    if (dir) {
      return dir;
    }
    // 兜底：部分版本只暴露 Path 目录属性
    var path = readText(wb, "Path");
    if (!path) {
      return "";
    }
    return /[\\/]$/.test(path) ? path : path + "\\";
  }

  /** 尝试取得 WPS 文字的 Application（用于列出已打开的 Word 文档，拿不到时返回 null）。 */
  function getWordApp() {
    try {
      if (typeof wps !== "undefined" && wps) {
        if (typeof wps.WpsApplication === "function") {
          var app = wps.WpsApplication();
          if (app) {
            return app;
          }
        }
        if (wps.WriterApplication && typeof wps.WriterApplication === "function") {
          return wps.WriterApplication();
        }
      }
    } catch (e) {
      // 当前宿主不一定能访问 WPS 文字，忽略
    }
    return null;
  }

  /** 读取对象属性并转成字符串（兼容属性为方法的情况）。 */
  function readText(obj, prop) {
    var value = readScalar(obj, prop);
    return value === undefined ? "" : String(value);
  }

  /**
   * 列出 WPS 文字中当前打开的文档。
   * 表格加载项里该能力不一定可用，拿不到时返回空数组，不影响 Excel 工作簿列表。
   * @returns {Array<{key: string, kind: string, name: string, fullPath: string, active: boolean}>}
   */
  function listOpenWordDocs() {
    var result = [];
    var wordApp = getWordApp();
    if (!wordApp) {
      return result;
    }
    try {
      var docs = safeGet(wordApp, "Documents", null);
      if (!docs) {
        return result;
      }
      var count = Number(readScalar(docs, "Count"));
      if (!isFinite(count) || count <= 0) {
        return result;
      }
      for (var i = 1; i <= count; i++) {
        var doc = null;
        try {
          doc = docs.Item(i);
        } catch (eItem) {
          doc = null;
        }
        if (!doc) {
          continue;
        }
        var name = readText(doc, "Name");
        var full = readText(doc, "FullName");
        if (!name && !full) {
          continue;
        }
        result.push({
          key: "wordopen:" + String(full || name).toLowerCase(),
          kind: "word",
          name: name || baseName(full),
          fullPath: full,
          active: false
        });
      }
    } catch (e) {
      return [];
    }
    return result;
  }

  /**
   * 把 FileSystem 返回的二进制字符串 / ArrayBuffer / 类型化数组统一转成 Uint8Array。
   * @param {*} raw 原始数据
   * @returns {Uint8Array|null}
   */
  function toBytes(raw) {
    if (raw === undefined || raw === null) {
      return null;
    }
    if (typeof raw === "string") {
      var arr = new Uint8Array(raw.length);
      for (var i = 0; i < raw.length; i++) {
        arr[i] = raw.charCodeAt(i) & 0xff;
      }
      return arr;
    }
    if (typeof ArrayBuffer !== "undefined" && raw instanceof ArrayBuffer) {
      return new Uint8Array(raw);
    }
    if (typeof ArrayBuffer !== "undefined" && ArrayBuffer.isView && ArrayBuffer.isView(raw)) {
      return new Uint8Array(raw.buffer, raw.byteOffset, raw.byteLength);
    }
    if (typeof raw.length === "number") {
      var out = new Uint8Array(raw.length);
      for (var j = 0; j < raw.length; j++) {
        out[j] = raw[j] & 0xff;
      }
      return out;
    }
    return null;
  }

  /**
   * 用 WPS 原生文件对话框选择工作簿，取得完整路径。
   * 浏览器 File 对象拿不到真实路径，只有原生对话框的 SelectedItems 才有。
   * @param {Object} app WPS Application
   * @returns {{supported: boolean, path: string}}
   */
  function chooseWorkbookPath(app) {
    if (!app) {
      return { supported: false, path: "" };
    }
    // msoFileDialogFilePicker = 3；部分版本只支持“打开”对话框（1）
    var dialog = null;
    try {
      dialog = app.FileDialog(3);
    } catch (e) {
      dialog = null;
    }
    if (!dialog) {
      try {
        dialog = app.FileDialog(1);
      } catch (e2) {
        dialog = null;
      }
    }
    if (dialog) {
      try {
        dialog.Title = "选择目标文件";
      } catch (e3) {
        // 忽略
      }
      try {
        dialog.AllowMultiSelect = false;
      } catch (e4) {
        // 忽略
      }
      try {
        dialog.FilterIndex = 1;
      } catch (e5) {
        // 忽略
      }
      try {
        dialog.Filters.Clear();
        dialog.Filters.Add("Excel 工作簿或 Word 文档", "*.xlsx;*.xlsm;*.xls;*.docx;*.docm;*.doc;*.dotx;*.dotm");
        dialog.Filters.Add("所有文件", "*.*");
      } catch (e6) {
        // 过滤器设置失败不影响选择文件
      }
      // 从当前工作簿所在目录开始，而不是 WPS 上次记住的目录
      var initialDir = currentBookDir(app);
      if (initialDir) {
        try {
          dialog.InitialFileName = initialDir;
        } catch (eInit) {
          // 个别版本不支持该属性，沿用系统默认目录即可
        }
      }
      try {
        dialog.Show();
      } catch (e7) {
        // 取消或显示失败时继续读取 SelectedItems
      }
      try {
        var items = dialog.SelectedItems;
        if (items && Number(items.Count) > 0) {
          var path = String(items.Item(1) || "");
          if (path) {
            return { supported: true, path: path };
          }
        }
      } catch (e8) {
        // 忽略
      }
      return { supported: true, path: "" };
    }
    try {
      if (typeof app.GetOpenFilename === "function") {
        var picked = app.GetOpenFilename(
          "Excel 工作簿或 Word 文档 (*.xlsx;*.xlsm;*.xls;*.docx;*.docm;*.doc), *.xlsx;*.xlsm;*.xls;*.docx;*.docm;*.doc",
          1,
          "选择目标文件",
          false
        );
        return { supported: true, path: picked && picked !== false ? String(picked) : "" };
      }
    } catch (e9) {
      // 忽略
    }
    return { supported: false, path: "" };
  }

  /**
   * 当链接里没有目标工作簿路径、但该工作簿其实在 WPS 中打开时，补上它的完整路径。
   * 原因：WPS 点击相对文件名的超链接时按当前工作簿所在目录查找，跨目录会提示“无法打开指定的文件”。
   * @param {Object} app WPS Application
   * @param {Object} link PreparedLink
   * @returns {Object}
   */
  function resolveOpenBookPath(app, link) {
    try {
      if (!link || !link.spec || link.spec.bookPath) {
        return link;
      }
      var name = String(link.spec.bookName || "").toLowerCase();
      if (!name) {
        return link;
      }
      var books = app.Workbooks;
      var count = Number(books.Count);
      for (var i = 1; i <= count; i++) {
        var wb = books.Item(i);
        if (String(safeGet(wb, "Name", "")).toLowerCase() === name) {
          var full = String(safeGet(wb, "FullName", ""));
          if (full) {
            var spec = link.spec;
            var nextSpec = {};
            for (var key in spec) {
              if (Object.prototype.hasOwnProperty.call(spec, key)) {
                nextSpec[key] = spec[key];
              }
            }
            nextSpec.bookPath = full;
            return Core.rebuildDisplay(Core.prepareLink(nextSpec), link.displayText);
          }
        }
      }

      var wordDocs = listOpenWordDocs();
      for (var j = 0; j < wordDocs.length; j++) {
        var wordDoc = wordDocs[j];
        if (String(wordDoc.name || "").toLowerCase() !== name) {
          continue;
        }
        if (wordDoc.fullPath) {
          var wordSpec = link.spec;
          var rebuilt = {};
          for (var wordKey in wordSpec) {
            if (Object.prototype.hasOwnProperty.call(wordSpec, wordKey)) {
              rebuilt[wordKey] = wordSpec[wordKey];
            }
          }
          rebuilt.bookPath = wordDoc.fullPath;
          return Core.rebuildDisplay(Core.prepareLink(rebuilt), link.displayText);
        }
      }
    } catch (e) {
      // 路径解析失败时保持原链接
    }
    return link;
  }

  function clearHyperlink(cell) {
    try {
      var hyperlink = cell.Hyperlink;
      if (hyperlink && typeof hyperlink.Delete === "function") {
        hyperlink.Delete();
      }
    } catch (e) {
      // 单元格本来没有超链接时会抛错，忽略
    }
  }

  function addHyperlink(sheet, cell, address, subAddress, displayText) {
    clearHyperlink(cell);
    // 统一写空字符串而不是 null：部分 WPS 版本会把 null 参数转成字符串 "null"
    // 5 个位置参数：Anchor, Address, SubAddress, ScreenTip, TextToDisplay
    sheet.Hyperlinks.Add(cell, address, subAddress || "", "", displayText);
  }

  /**
   * 安全读取标量属性，兼容 WPS 某些版本把属性暴露成方法（例如 Range.Value 是名为 Value 的函数）。
   * 遇到函数会先调用；若仍拿不到字符串/数字/布尔/日期，返回 undefined，
   * 绝不能把函数源码（"function Value() { [native code] }"）当成单元格内容。
   * @param {Object} obj 目标对象
   * @param {string} prop 属性名
   * @returns {*} 标量值或 undefined
   */
  function readScalar(obj, prop) {
    if (!obj) {
      return undefined;
    }
    var value;
    try {
      value = obj[prop];
      if (typeof value === "function") {
        value = value.call(obj);
      }
    } catch (e) {
      return undefined;
    }
    if (value === undefined || value === null || typeof value === "function") {
      return undefined;
    }
    if (typeof value === "object" && !(value instanceof Date)) {
      return undefined;
    }
    return value;
  }

  /**
   * 读取单元格原有内容。依次尝试 Value2 → Value → Text；
   * 空单元格（或读取到函数）返回空字符串，由调用方使用默认显示文本。
   * @param {Object} cell WPS Range
   * @returns {string} 单元格文本，读取失败或空单元格返回空字符串
   */
  function cellText(cell) {
    if (!cell) {
      return "";
    }
    var props = ["Value2", "Value", "Text"];
    for (var i = 0; i < props.length; i++) {
      var value = readScalar(cell, props[i]);
      if (value !== undefined) {
        // 读到了就以此为准（空字符串代表空单元格），不再回退读取其它属性
        return String(value);
      }
    }
    return "";
  }

  /**
   * 判断一个对象是否像 Range（有 Address 或 Cells），用于区分选中的是单元格还是图片/图形。
   * @param {Object} obj WPS Selection 对象
   * @returns {boolean}
   */
  function isRangeLike(obj) {
    if (!obj) {
      return false;
    }
    try {
      if (obj.Address !== undefined) {
        return true;
      }
      if (obj.Cells !== undefined && obj.Cells !== null) {
        return true;
      }
    } catch (e) {
      // 访问属性抛错时按非 Range 处理
    }
    return false;
  }

  /**
   * 从 Selection 对象里取 Shape（已确认不是 Range，或由调用方跳过 Range 检查）。
   * 选中图形时 Selection 可能是 Shape 或 ShapeRange。
   * @param {Object} selection WPS Selection
   * @param {boolean} skipRangeCheck 为 true 时不再重复检查 Range
   * @returns {Object|null} Shape 对象；不是图形时返回 null
   */
  function shapeFromSelection(selection, skipRangeCheck) {
    if (!selection) {
      return null;
    }
    if (!skipRangeCheck && isRangeLike(selection)) {
      return null;
    }
    try {
      var shapeRange = safeGet(selection, "ShapeRange", null);
      if (shapeRange) {
        var srCount = Number(readScalar(shapeRange, "Count"));
        if (srCount > 0 && typeof shapeRange.Item === "function") {
          return shapeRange.Item(1);
        }
      }
    } catch (e1) {
      // 继续按 Shape 判断
    }
    try {
      if (typeof selection.Item === "function") {
        var count = Number(readScalar(selection, "Count"));
        if (count > 0) {
          return selection.Item(1);
        }
      }
    } catch (e2) {
      // 单个 Shape 没有 Item
    }
    // 单个 Shape：有 Type（msoPicture=13）或 Hyperlink/Top 等属性
    var typeValue = readScalar(selection, "Type");
    if (typeValue !== undefined && isFinite(Number(typeValue))) {
      return selection;
    }
    try {
      if (selection.Hyperlink !== undefined || selection.Top !== undefined) {
        return selection;
      }
    } catch (e3) {
      // 不是 Shape
    }
    return null;
  }

  /**
   * 取当前选中的图片/图形（Shape）。
   * 选中图片时 WPS 的 ActiveCell 仍指向上一个单元格，必须优先检查 Selection，
   * 否则面板会继续显示旧单元格（如 A1），点击插入也会错误写到单元格里。
   * @param {Object} app WPS Application
   * @returns {Object|null} Shape 对象；未选中图片/图形时返回 null
   */
  function getSelectedShape(app) {
    return shapeFromSelection(safeGet(app, "Selection", null), false);
  }

  /** 取 Shape 名称（如 Picture 1）。 */
  function shapeName(shape) {
    var name = readText(shape, "Name");
    return name || "";
  }

  /**
   * 生成图片/图形的说明文字（用于面板显示与反馈）。
   * msoPicture = 13，msoLinkedPicture = 11。
   * @param {Object} shape WPS Shape
   * @returns {string} 如 图片「Picture 1」或 图形「矩形 1」
   */
  function shapeLabel(shape) {
    var typeValue = Number(readScalar(shape, "Type"));
    var kind = typeValue === 13 || typeValue === 11 ? "图片" : "图形";
    var name = shapeName(shape);
    return kind + (name ? "「" + name + "」" : "");
  }

  /** 清除 Shape 上已有的超链接（没有时忽略异常）。 */
  function clearShapeHyperlink(shape) {
    try {
      var hyperlink = shape.Hyperlink;
      if (hyperlink && typeof hyperlink.Delete === "function") {
        hyperlink.Delete();
      }
    } catch (e) {
      // 本来没有超链接时可能抛错
    }
  }

  /**
   * 把书签写入图片/图形（Shape）。
   * 依次尝试：工作表 Hyperlinks.Add（Anchor 传 Shape）→ Shape.Hyperlink.Address/SubAddress → 直接赋值完整地址。
   * 图片没有显示文本，因此不传 TextToDisplay。
   * @param {Object} sheet WPS 工作表
   * @param {Object} shape WPS Shape
   * @param {Object} link PreparedLink
   * @returns {string} 实际生效方式，固定返回 "hyperlink"
   * @throws {Error} 所有写法都失败
   */
  function writeToShape(sheet, shape, link) {
    var subAddress = link.subAddress || "";
    var errors = [];

    // 1) Shape.Hyperlink 对象（已有超链接或 WPS 直接暴露该对象时）
    try {
      var hyperlink = shape.Hyperlink;
      if (hyperlink) {
        hyperlink.Address = link.bookAddress;
        if (subAddress) {
          hyperlink.SubAddress = subAddress;
        } else {
          try {
            hyperlink.SubAddress = "";
          } catch (eSub) {
            // 忽略清空失败
          }
        }
        return "hyperlink";
      }
    } catch (e1) {
      errors.push("形状 Hyperlink 属性：" + errorText(e1));
    }

    // 2) 工作表 Hyperlinks.Add：Excel/WPS 的 Anchor 支持 Range 或 Shape
    try {
      if (sheet && sheet.Hyperlinks && typeof sheet.Hyperlinks.Add === "function") {
        clearShapeHyperlink(shape);
        sheet.Hyperlinks.Add(shape, link.bookAddress, subAddress, "", "");
        return "hyperlink";
      }
    } catch (e2) {
      errors.push("形状超链接对象：" + errorText(e2));
    }

    // 3) 直接赋值完整地址
    try {
      shape.Hyperlink = link.address;
      return "hyperlink";
    } catch (e3) {
      errors.push("形状 Hyperlink 赋值：" + errorText(e3));
    }

    // 4) 单段完整地址 Add（不带 SubAddress）
    try {
      clearShapeHyperlink(shape);
      sheet.Hyperlinks.Add(shape, link.address, "", "", "");
      return "hyperlink";
    } catch (e4) {
      errors.push("形状完整地址：" + errorText(e4));
    }

    throw new Error("图片超链接写入失败（" + errors.join("；") + "）");
  }

  // 插入超链接后需要还原的字体属性：故意不包含 Color 与 Underline，
  // 以便保留 WPS 给超链接套用的蓝色字体和下划线，只恢复字号、字体名与加粗/斜体等原排版。
  var FONT_KEEP_PROPS = ["Name", "Size", "Bold", "Italic", "Strikethrough"];
  // 同样需要还原的单元格排版属性
  var CELL_KEEP_PROPS = [
    "HorizontalAlignment",
    "VerticalAlignment",
    "WrapText",
    "IndentLevel",
    "ShrinkToFit",
    "NumberFormat",
    "Orientation",
    "AddIndent"
  ];
  // 只还原上下左右四条边（XlBordersIndex：左 7、上 8、下 9、右 10）。
  // 不碰斜向边框（5/6）：WPS 对这俩索引读取常返回非 -4142 的默认值，还原时会在单元格里画出多余的 X 形斜线。
  var BORDER_INDEXES = [7, 8, 9, 10];

  /**
   * 取单个边框对象，兼容 Borders.Item(index) 与可调用集合两种形态。
   * @param {Object} cell WPS Range
   * @param {number} index XlBordersIndex
   * @returns {Object|null} Border 对象
   */
  function getBorder(cell, index) {
    try {
      var borders = cell.Borders;
      if (!borders) {
        return null;
      }
      if (typeof borders.Item === "function") {
        return borders.Item(index);
      }
      if (typeof borders === "function") {
        return borders(index);
      }
      return borders[index] || null;
    } catch (e) {
      return null;
    }
  }

  /**
   * 写入前记录单元格原有格式。
   * 原因：Hyperlinks.Add 和清除旧超链接都会改动单元格样式（字号、对齐、边框、填充都会被重置），
   * 写完必须按快照还原；字体颜色与下划线除外，留给超链接自己的蓝色下划线样式。
   * @param {Object} cell WPS Range
   * @returns {Object} 格式快照，读取失败的属性不会出现在快照里
   */
  function snapshotFormat(cell) {
    var snap = { font: {}, props: {}, fill: {}, borders: [] };
    if (!cell) {
      return snap;
    }
    var font = null;
    try {
      font = cell.Font;
    } catch (e) {
      font = null;
    }
    if (font) {
      FONT_KEEP_PROPS.forEach(function (prop) {
        var value = readScalar(font, prop);
        if (value !== undefined) {
          snap.font[prop] = value;
        }
      });
    }
    CELL_KEEP_PROPS.forEach(function (prop) {
      var value = readScalar(cell, prop);
      if (value !== undefined) {
        snap.props[prop] = value;
      }
    });
    try {
      var interior = cell.Interior;
      if (interior) {
        var pattern = readScalar(interior, "Pattern");
        var color = readScalar(interior, "Color");
        if (pattern !== undefined) {
          snap.fill.pattern = pattern;
        }
        if (color !== undefined) {
          snap.fill.color = color;
        }
      }
    } catch (e2) {
      // 没有 Interior 时忽略
    }
    BORDER_INDEXES.forEach(function (index) {
      var border = getBorder(cell, index);
      if (!border) {
        return;
      }
      var entry = {
        index: index,
        lineStyle: readScalar(border, "LineStyle"),
        weight: readScalar(border, "Weight"),
        color: readScalar(border, "Color")
      };
      if (entry.lineStyle !== undefined) {
        snap.borders.push(entry);
      }
    });
    return snap;
  }

  /**
   * 写入后按快照还原单元格格式；逐个属性 try/catch，个别属性不支持时不影响其它属性与写入结果。
   * @param {Object} cell WPS Range
   * @param {Object} snap snapshotFormat() 的返回值
   */
  function restoreFormat(cell, snap) {
    if (!cell || !snap) {
      return;
    }
    try {
      var font = cell.Font;
      if (font) {
        Object.keys(snap.font).forEach(function (prop) {
          try {
            font[prop] = snap.font[prop];
          } catch (e) {
            // 个别版本属性只读，跳过
          }
        });
      }
    } catch (e1) {
      // 忽略字体恢复异常
    }
    Object.keys(snap.props).forEach(function (prop) {
      try {
        cell[prop] = snap.props[prop];
      } catch (e2) {
        // 个别版本属性不可写，跳过
      }
    });
    try {
      var interior = cell.Interior;
      if (interior) {
        if (snap.fill.pattern !== undefined) {
          try {
            interior.Pattern = snap.fill.pattern;
          } catch (e3) {
            // 忽略
          }
        }
        // Pattern 为 xlNone(-4142) 时不写颜色，避免把原本无填充的单元格重新填色
        if (snap.fill.color !== undefined && snap.fill.pattern !== -4142) {
          try {
            interior.Color = snap.fill.color;
          } catch (e4) {
            // 忽略
          }
        }
      }
    } catch (e5) {
      // 忽略填充恢复异常
    }
    snap.borders.forEach(function (entry) {
      var border = getBorder(cell, entry.index);
      if (!border) {
        return;
      }
      try {
        if (entry.lineStyle !== undefined) {
          border.LineStyle = entry.lineStyle;
        }
      } catch (e6) {
        // 忽略
      }
      try {
        if (entry.weight !== undefined) {
          border.Weight = entry.weight;
        }
      } catch (e7) {
        // 忽略
      }
      try {
        if (entry.color !== undefined) {
          border.Color = entry.color;
        }
      } catch (e8) {
        // 忽略
      }
    });
  }

  /**
   * 显示文本规则：单元格原有内容非空时，用它作为链接的显示文本；
   * 空单元格才使用调用方给出的默认显示文本。
   * @param {Object} link PreparedLink
   * @param {Object} cell WPS Range
   * @returns {Object} 新的 PreparedLink（不修改入参）
   */
  function resolveLinkForCell(link, cell) {
    var text = cellText(cell).trim();
    if (text) {
      return Core.rebuildDisplay(link, text);
    }
    return link;
  }

  /**
   * 确保超链接单元格有显示文本。
   * 原因：WPS 的 Hyperlinks.Add 在空单元格（锚点）上偶尔不会把 TextToDisplay 写进单元格，
   * 导致链接存在但看不到文字；这里先用 Hyperlink.TextToDisplay 补，仍为空时直接写 Value2 兜底。
   * @param {Object} cell WPS Range
   * @param {string} displayText 期望的显示文本
   */
  function ensureHyperlinkText(cell, displayText) {
    if (!cell || !displayText) {
      return;
    }
    if (cellText(cell).trim() !== "") {
      return;
    }
    try {
      var hyperlink = cell.Hyperlink;
      if (hyperlink) {
        hyperlink.TextToDisplay = displayText;
        if (cellText(cell).trim() !== "") {
          return;
        }
      }
    } catch (e) {
      // 个别版本 Hyperlink 不可写，继续用 Value2 兜底
    }
    try {
      cell.Value2 = displayText;
    } catch (e2) {
      // 忽略
    }
  }

  /**
   * 把一条书签写入单元格，返回实际生效的方式：hyperlink / formula / text。
   * 写入前后对格式做快照/还原：保留超链接的蓝色字体与下划线，同时恢复原有字号、对齐与边框。
   * 空单元格会先填入默认显示文本再创建超链接，避免 WPS 对空锚点丢掉显示文本。
   * @throws {Error} 三种方式全部失败时抛出包含各项原因的异常
   */
  function writeToCell(sheet, cell, link, mode) {
    link = resolveLinkForCell(link, cell);
    var format = snapshotFormat(cell);
    var originalText = cellText(cell);
    var prefilled = false;
    try {
      if (mode === "text") {
        cell.Value2 = link.address;
        return "text";
      }
      if (mode === "formula") {
        cell.Formula = link.formula;
        return "formula";
      }

      // 空单元格先写入默认显示文本：部分 WPS 版本对空锚点不会应用 Hyperlinks.Add 的 TextToDisplay 参数
      if (originalText.trim() === "" && link.displayText) {
        try {
          cell.Value2 = link.displayText;
          prefilled = true;
        } catch (e0) {
          prefilled = false;
        }
      }

      var errors = [];
      try {
        addHyperlink(sheet, cell, link.bookAddress, link.subAddress, link.displayText);
        ensureHyperlinkText(cell, link.displayText);
        return "hyperlink";
      } catch (e1) {
        errors.push("拆分地址：" + errorText(e1));
      }
      try {
        // 完整地址写法等价于在 WPS 超链接“地址”栏输入 B表#'sheet2'!A1
        addHyperlink(sheet, cell, link.address, null, link.displayText);
        ensureHyperlinkText(cell, link.displayText);
        return "hyperlink";
      } catch (e2) {
        errors.push("完整地址：" + errorText(e2));
      }
      try {
        // 公式自带显示文本，先清掉预填内容，避免公式写入失败时残留文字
        if (prefilled) {
          try {
            cell.Value2 = originalText;
          } catch (e3a) {
            // 忽略
          }
          prefilled = false;
        }
        cell.Formula = link.formula;
        return "formula";
      } catch (e3) {
        errors.push("HYPERLINK 公式：" + errorText(e3));
      }
      // 三种方式都失败时把预填的显示文本还原为空单元格
      if (prefilled) {
        try {
          cell.Value2 = originalText;
        } catch (e4) {
          // 忽略
        }
      }
      throw new Error("超链接写入失败（" + errors.join("；") + "）");
    } finally {
      // 无论成功、回退还是失败，都还原边框、字号与对齐等原有格式
      restoreFormat(cell, format);
    }
  }

  /**
   * 连接真实 WPS 表格的后端实现。
   */
  function createWpsBackend() {
    return {
      kind: "wps",
      isDemo: false,
      label: "WPS 表格",

      /** 列出 WPS 中当前打开的所有工作簿。 */
      listBooks: function () {
        var app = getEtApp();
        if (!app) {
          throw new Error("未检测到 WPS 表格环境");
        }
        var activeFull = "";
        var activeName = "";
        try {
          var awb = app.ActiveWorkbook;
          if (awb) {
            activeFull = String(safeGet(awb, "FullName", ""));
            activeName = String(safeGet(awb, "Name", ""));
          }
        } catch (e) {
          activeFull = "";
        }

        var result = [];
        var books = app.Workbooks;
        var count = Number(books.Count);
        for (var i = 1; i <= count; i++) {
          var wb = books.Item(i);
          var name = String(safeGet(wb, "Name", ""));
          var full = String(safeGet(wb, "FullName", ""));
          var active = false;
          if (activeFull && full) {
            active = activeFull.toLowerCase() === full.toLowerCase();
          } else if (activeName) {
            active = activeName.toLowerCase() === name.toLowerCase();
          }
          result.push({
            key: "open:" + (full || name).toLowerCase(),
            kind: "open",
            name: name,
            fullPath: full,
            active: active
          });
        }
        return result;
      },

      /** 列出 WPS 文字中当前打开的文档（Word 文档直接链接到文档本身，不读取书签）。 */
      listWordDocs: function () {
        return listOpenWordDocs();
      },

      /** 读取指定工作簿的工作表列表与工作簿级定义名称。 */
      loadMeta: function (book) {
        var app = getEtApp();
        if (!app) {
          throw new Error("未检测到 WPS 表格环境");
        }
        var wb = findWorkbook(app, book);
        if (!wb) {
          throw new Error("未找到已打开的工作簿：" + book.name + "（可能已关闭，请刷新）");
        }

        var sheets = [];
        var wsColl = wb.Worksheets;
        var count = Number(wsColl.Count);
        for (var i = 1; i <= count; i++) {
          var ws = wsColl.Item(i);
          var name = String(safeGet(ws, "Name", ""));
          var visible = true;
          try {
            var v = ws.Visible;
            visible = !(v === false || Number(v) === 0 || Number(v) === 2);
          } catch (e1) {
            visible = true;
          }
          var dimension = "";
          try {
            var used = ws.UsedRange;
            if (used) {
              dimension = rangeAddress(used, true);
            }
          } catch (e2) {
            dimension = "";
          }
          sheets.push({ name: name, visible: visible, dimension: dimension });
        }

        var definedNames = [];
        try {
          var names = wb.Names;
          var nameCount = Number(names.Count);
          for (var j = 1; j <= nameCount; j++) {
            var nm = String(safeGet(names.Item(j), "Name", ""));
            // 工作表级名称带 "Sheet!名称" 前缀，仅保留工作簿级名称
            if (!nm || nm.indexOf("!") >= 0 || nm.indexOf("_xlnm.") === 0) {
              continue;
            }
            definedNames.push(nm);
          }
        } catch (e3) {
          definedNames = [];
        }

        return { sheets: sheets, definedNames: definedNames, dimensions: {} };
      },

      /** 当前活动单元格地址（如 B2），没有时返回 null。 */
      activeCellAddress: function () {
        var app = getEtApp();
        if (!app) {
          return null;
        }
        var addr = rangeAddress(getActiveCell(app));
        return addr || null;
      },

      /**
       * 当前选中对象的地址与原有内容。
       * 选中图片/图形时返回 kind="shape"，避免界面继续显示上一次选中的单元格。
       * 性能说明：每次轮询只读取一次 Selection 的地址；单选单元格时直接复用
       * Selection 读取内容，不再额外访问 ActiveCell 和重复读 Address。
       */
      activeCellInfo: function () {
        var app = getEtApp();
        if (!app) {
          return { kind: "cell", address: "", text: "" };
        }
        var selection = safeGet(app, "Selection", null);
        var rawAddr = selection ? rawRangeAddress(selection) : null;
        var selectionIsRange = rawAddr !== null;
        if (selection && !selectionIsRange) {
          try {
            selectionIsRange = selection.Cells !== undefined && selection.Cells !== null;
          } catch (eCells) {
            selectionIsRange = false;
          }
        }
        if (selection && !selectionIsRange) {
          var shape = shapeFromSelection(selection, true);
          if (shape) {
            return { kind: "shape", address: shapeLabel(shape), text: "", shapeName: shapeName(shape) };
          }
        }
        // 单格选区：selection 本身就是单元格，省去 ActiveCell 访问
        if (selectionIsRange && rawAddr !== null) {
          var plain = String(rawAddr).replace(/\$/g, "");
          // 只有单一地址才是单格（区域含 :、多选区域含 , 或空格）
          if (plain.indexOf(":") < 0 && plain.indexOf(",") < 0 && plain.indexOf(" ") < 0) {
            return { kind: "cell", address: plain, text: cellText(selection) };
          }
          var rangeCell = getActiveCell(app);
          return {
            kind: "cell",
            address: (rangeCell && rangeAddress(rangeCell)) || plain.split(/[:, ]/)[0],
            text: cellText(rangeCell || selection)
          };
        }
        var cell = getActiveCell(app);
        return { kind: "cell", address: rangeAddress(cell) || "", text: cellText(cell) };
      },

      /**
       * 选择本地工作簿（使用 WPS 原生文件对话框，能拿到完整路径）。
       * @returns {{supported: boolean, path: string, name: string}}
       */
      pickLocalFile: function () {
        var app = getEtApp();
        if (!app) {
          throw new Error("未检测到 WPS 表格环境");
        }
        var chosen = chooseWorkbookPath(app);
        if (!chosen.supported) {
          return { supported: false, path: "", name: "" };
        }
        return {
          supported: true,
          path: chosen.path,
          name: chosen.path ? baseName(chosen.path) : ""
        };
      },

      /**
       * 读取本地文件为 Uint8Array（供 SheetJS 解析工作表元信息）。
       * @param {string} path 完整文件路径
       * @returns {Uint8Array}
       */
      readLocalFile: function (path) {
        var fs = getWpsFileSystem();
        if (!fs) {
          throw new Error("当前 WPS 版本不支持直接读取本地文件，请先在 WPS 中打开目标工作簿后从列表选择");
        }
        var raw = null;
        var lastErr = null;
        var methods = ["readAsBinaryString", "ReadFileAsArrayBuffer", "readFileAsArrayBuffer"];
        for (var i = 0; i < methods.length; i++) {
          var fn = fs[methods[i]];
          if (typeof fn === "function") {
            try {
              raw = fn.call(fs, path);
              if (raw !== undefined && raw !== null) {
                break;
              }
            } catch (e) {
              lastErr = e;
            }
          }
        }
        if (raw === undefined || raw === null) {
          throw new Error("读取本地文件失败：" + (lastErr ? errorText(lastErr) : "没有可用的读取接口"));
        }
        var bytes = toBytes(raw);
        if (!bytes || !bytes.length) {
          throw new Error("读取本地文件失败：文件内容为空");
        }
        return bytes;
      },

      /** 写入单条书签到当前单元格。 */
      insert: function (link, mode) {
        var app = getEtApp();
        if (!app) {
          throw new Error("未检测到 WPS 表格环境");
        }
        var sheet = getActiveSheet(app);
        if (!sheet) {
          throw new Error("当前没有活动工作表，请先打开一个表格");
        }
        // 选中图片/图形时，ActiveCell 仍停留在之前的单元格，必须优先按图片处理
        var shape = getSelectedShape(app);
        if (shape) {
          var shapeLink = resolveOpenBookPath(app, link);
          var shapeMethod = writeToShape(sheet, shape, shapeLink);
          return {
            method: shapeMethod,
            address: shapeLink.address,
            formula: "",
            displayText: "",
            cellAddress: shapeLabel(shape),
            targetKind: "shape",
            targetName: shapeName(shape)
          };
        }
        var cell = getActiveCell(app);
        if (!cell) {
          throw new Error("没有可写入的当前单元格，请先在 WPS 中选中一个单元格");
        }
        var cellAddress = rangeAddress(cell);
        var finalLink = resolveOpenBookPath(app, resolveLinkForCell(link, cell));
        var method = writeToCell(sheet, cell, finalLink, mode || "auto");
        return {
          method: method,
          address: finalLink.address,
          formula: finalLink.formula,
          displayText: finalLink.displayText,
          cellAddress: cellAddress,
          targetKind: "cell"
        };
      },
    };
  }

  /**
   * 演示后端：没有 WPS 环境时（例如用浏览器直接打开 ui/taskpane.html 预览界面）
   * 返回固定示例数据，写入操作只做模拟，不会改动任何文件。
   */
  function createDemoBackend() {
    var books = [
      {
        key: "open:b表.xlsx",
        kind: "open",
        name: "B表.xlsx",
        fullPath: "D:\\演示\\B表.xlsx",
        active: true
      }
    ];
    var metas = {
      "open:b表.xlsx": {
        sheets: [
          { name: "汇总", visible: true, dimension: "A1:D12" },
          { name: "sheet2", visible: true, dimension: "A1:B8" },
          { name: "Sales Data", visible: true, dimension: "A1:F20" },
          { name: "隐藏辅助", visible: false, dimension: "A1:A5" }
        ],
        definedNames: ["税率表"],
        dimensions: {}
      }
    };
    var activeCell = "B2";
    var activeText = "查看明细";

    return {
      kind: "demo",
      isDemo: true,
      label: "演示模式",
      listBooks: function () {
        return books.map(function (book) {
          return {
            key: book.key,
            kind: book.kind,
            name: book.name,
            fullPath: book.fullPath,
            active: book.active
          };
        });
      },
      listWordDocs: function () {
        return [
          {
            key: "wordopen:demo-b表.docx",
            kind: "word",
            name: "B表.docx",
            fullPath: "D:\\演示\\B表.docx",
            active: false
          }
        ];
      },
      loadMeta: function (book) {
        if (!metas[book.key]) {
          throw new Error("演示数据中不存在该工作簿：" + book.name);
        }
        return metas[book.key];
      },
      activeCellAddress: function () {
        return activeCell;
      },
      activeCellInfo: function () {
        return { kind: "cell", address: activeCell, text: activeText };
      },
      insert: function (link, mode) {
        var method = mode === "formula" ? "formula" : mode === "text" ? "text" : "hyperlink";
        var display = String(activeText).trim() || link.displayText;
        var finalLink = Core.rebuildDisplay(link, display);
        return {
          method: method,
          address: finalLink.address,
          formula: finalLink.formula,
          displayText: display,
          cellAddress: activeCell,
          demo: true
        };
      }
    };
  }

  var api = {
    getEtApp: getEtApp,
    hasWps: hasWps,
    createWpsBackend: createWpsBackend,
    createDemoBackend: createDemoBackend
  };

  if (typeof module === "object" && module.exports) {
    module.exports = api;
  }
  if (root) {
    root.WpsLinkerAdapter = api;
  }
})(typeof window !== "undefined" ? window : globalThis);
