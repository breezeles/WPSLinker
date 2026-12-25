/*!
 * WPS 超链接书签 - 核心纯函数
 *
 * 负责：单元格/定义名称校验、WPS 与 Excel 两种书签地址生成、拆分地址生成、
 * HYPERLINK 公式生成、目录链接批量生成、xlsx 元信息解析。
 *
 * 不依赖 DOM 与 WPS API，可同时在浏览器（window.LinkerCore）和 Node
 * （module.exports）中运行，方便单元测试。
 */
(function (root, factory) {
  var api = factory();
  if (typeof module === "object" && module.exports) {
    module.exports = api;
  }
  if (root) {
    root.LinkerCore = api;
  }
})(typeof window !== "undefined" ? window : globalThis, function () {
  "use strict";

  // Excel 单元格地址：最多 3 列字母 + 1~7 位行号（覆盖 XFD1048576）
  var CELL_RE = /^[A-Za-z]{1,3}[1-9][0-9]{0,6}$/;
  // 无需加引号的工作表名：字母/下划线/中文开头，后续允许字母数字下划线点
  var SIMPLE_SHEET_RE = /^[A-Za-z_\u4e00-\u9fff][A-Za-z0-9_.\u4e00-\u9fff]*$/;
  // 定义名称里不允许出现的字符（会破坏超链接地址解析）
  var NAME_FORBIDDEN_RE = /[#!'\[\]]/;

  /**
   * 校验并规范化单元格地址（允许小写、$、空格）。
   * @param {string} value 用户输入
   * @returns {string} 大写且去掉 $ 的地址，如 A1、B12
   * @throws {Error} 地址为空或非法
   */
  function normalizeCell(value) {
    var raw = value === undefined || value === null ? "" : String(value);
    var cleaned = raw.replace(/\$/g, "").replace(/\s+/g, "");
    if (!cleaned) {
      throw new Error("单元格地址不能为空，例如：A1");
    }
    if (!CELL_RE.test(cleaned)) {
      throw new Error("无效的单元格地址：" + raw + "，请填写类似 A1 的地址");
    }
    return cleaned.toUpperCase();
  }

  /**
   * 按需给工作表名加单引号，并转义内部单引号。
   * @param {string} name 工作表名
   * @param {boolean} always 是否始终加引号（WPS 习惯写法）
   * @returns {string}
   */
  function quoteSheetName(name, always) {
    var text = name === undefined || name === null ? "" : String(name);
    if (!text.trim()) {
      throw new Error("工作表名称不能为空");
    }
    var needsQuote = !!always || !SIMPLE_SHEET_RE.test(text) || CELL_RE.test(text);
    if (!needsQuote) {
      return text;
    }
    return "'" + text.replace(/'/g, "''") + "'";
  }

  /**
   * 去掉路径最后一个点之后的扩展名（兼容 / 与 \ 分隔符）。
   * @param {string} token 文件名或完整路径
   * @returns {string}
   */
  function stripExtension(token) {
    var text = String(token || "");
    var slash = Math.max(text.lastIndexOf("/"), text.lastIndexOf("\\"));
    var base = text.slice(slash + 1);
    var dot = base.lastIndexOf(".");
    if (dot <= 0) {
      return text;
    }
    return text.slice(0, slash + 1 + dot);
  }

  /**
   * 计算工作簿在地址里的写法：文件名或完整路径，可选去掉扩展名。
   * @param {Object} spec LinkSpec
   * @returns {string}
   */
  function bookToken(spec) {
    var opts = spec.options || {};
    var token = opts.absolutePath && spec.bookPath ? spec.bookPath : spec.bookName;
    token = token === undefined || token === null ? "" : String(token).trim();
    if (!token) {
      throw new Error("目标工作簿不能为空");
    }
    if (opts.includeExtension === false) {
      token = stripExtension(token);
    }
    return token;
  }

  /**
   * 生成书签地址。
   * WPS 格式：B表.xlsx#'sheet2'!A1 或 B表.xlsx#定义名称
   * Excel 格式：[B表.xlsx]sheet2!A1 或 [B表.xlsx]定义名称
   * @param {Object} spec LinkSpec
   * @returns {string}
   */
  function buildAddress(spec) {
    var opts = spec.options || {};
    var flavor = opts.flavor === "excel" ? "excel" : "wps";
    var token = bookToken(spec);

    // 目标就是文档本身（如 Word 文档）：地址只写文件路径，不带 # 分表/书签
    if (spec.targetKind === "file") {
      return token;
    }

    if ((spec.targetKind || "cell") === "cell") {
      var cell = normalizeCell(spec.target);
      var sheet = spec.sheet === undefined || spec.sheet === null ? "" : String(spec.sheet);
      if (!sheet.trim()) {
        throw new Error("目标工作表不能为空");
      }
      if (flavor === "wps") {
        var always = opts.alwaysQuoteSheet !== false;
        return token + "#" + quoteSheetName(sheet, always) + "!" + cell;
      }
      return "[" + token + "]" + quoteSheetName(sheet, false) + "!" + cell;
    }

    var name = String(spec.target || "").trim();
    if (!name) {
      throw new Error("定义名称不能为空");
    }
    if (NAME_FORBIDDEN_RE.test(name)) {
      throw new Error("定义名称包含非法字符：" + name);
    }
    return flavor === "excel" ? "[" + token + "]" + name : token + "#" + name;
  }

  /**
   * 返回 Hyperlinks.Add 需要的 (Address, SubAddress) 拆分写法。
   * @param {Object} spec LinkSpec
   * @returns {{bookAddress: string, subAddress: string}}
   */
  function buildSplitParts(spec) {
    var opts = spec.options || {};
    var flavor = opts.flavor === "excel" ? "excel" : "wps";
    var token = bookToken(spec);

    // 文档本身：Address 写文件路径，SubAddress 留空
    if (spec.targetKind === "file") {
      return { bookAddress: token, subAddress: "" };
    }

    if ((spec.targetKind || "cell") === "cell") {
      var cell = normalizeCell(spec.target);
      var sheet = spec.sheet === undefined || spec.sheet === null ? "" : String(spec.sheet);
      if (!sheet.trim()) {
        throw new Error("目标工作表不能为空");
      }
      var always = flavor === "wps" && opts.alwaysQuoteSheet !== false;
      return {
        bookAddress: token,
        subAddress: quoteSheetName(sheet, always) + "!" + cell
      };
    }

    var name = String(spec.target || "").trim();
    if (!name) {
      throw new Error("定义名称不能为空");
    }
    if (NAME_FORBIDDEN_RE.test(name)) {
      throw new Error("定义名称包含非法字符：" + name);
    }
    return { bookAddress: token, subAddress: name };
  }

  /**
   * 链接显示文本：优先用户输入，留空则显示 工作表!单元格 或定义名称。
   * @param {Object} spec LinkSpec
   * @returns {string}
   */
  function defaultDisplayText(spec) {
    var custom = String(spec.displayText || "").trim();
    if (custom) {
      return custom;
    }
    if (spec.targetKind === "file") {
      return String(spec.bookName || "").trim();
    }
    if ((spec.targetKind || "cell") === "cell") {
      return String(spec.sheet || "") + "!" + normalizeCell(spec.target);
    }
    return String(spec.target || "").trim();
  }

  /** 转义 HYPERLINK 公式字符串中的双引号（双写）。 */
  function escapeFormulaString(text) {
    return String(text || "").replace(/"/g, '""');
  }

  /**
   * 生成可写入单元格的 HYPERLINK 公式。
   * @param {string} address 书签地址
   * @param {string} displayText 显示文本
   * @returns {string}
   */
  function buildHyperlinkFormula(address, displayText) {
    return (
      '=HYPERLINK("' +
      escapeFormulaString(address) +
      '","' +
      escapeFormulaString(displayText) +
      '")'
    );
  }

  /**
   * 根据 LinkSpec 生成完整的 PreparedLink。
   * @param {Object} spec
   * @returns {{address: string, formula: string, displayText: string, bookAddress: string, subAddress: string, spec: Object}}
   */
  function prepareLink(spec) {
    var address = buildAddress(spec);
    var parts = buildSplitParts(spec);
    var displayText = defaultDisplayText(spec);
    return {
      address: address,
      formula: buildHyperlinkFormula(address, displayText),
      displayText: displayText,
      bookAddress: parts.bookAddress,
      subAddress: parts.subAddress,
      spec: spec
    };
  }

  /**
   * 为多个工作表生成目录链接（显示文本 = 工作表名，目标 = cellRef）。
   * @param {{name: string, fullPath?: string}} book
   * @param {string[]} sheetNames
   * @param {string} cellRef
   * @param {Object} options
   * @returns {Array}
   */
  function prepareCatalog(book, sheetNames, cellRef, options) {
    var links = [];
    for (var i = 0; i < sheetNames.length; i++) {
      var sheet = sheetNames[i];
      links.push(
        prepareLink({
          bookName: book.name,
          bookPath: book.fullPath || "",
          sheet: sheet,
          target: cellRef,
          targetKind: "cell",
          displayText: sheet,
          options: options || {}
        })
      );
    }
    return links;
  }

  /**
   * 只替换显示文本并重算公式（按选区文本匹配时使用）。
   * @param {Object} link 原始 PreparedLink
   * @param {string} displayText 新的显示文本
   * @returns {Object}
   */
  function rebuildDisplay(link, displayText) {
    return {
      address: link.address,
      formula: buildHyperlinkFormula(link.address, displayText),
      displayText: displayText,
      bookAddress: link.bookAddress,
      subAddress: link.subAddress,
      spec: link.spec
    };
  }

  function lettersToNumber(letters) {
    var result = 0;
    var upper = String(letters).toUpperCase();
    for (var i = 0; i < upper.length; i++) {
      result = result * 26 + (upper.charCodeAt(i) - 64);
    }
    return result;
  }

  /**
   * 解析单个单元格地址为行列号（行、列均从 1 开始）。
   * @param {string} value
   * @returns {{row: number, col: number, address: string}}
   */
  function parseCellAddress(value) {
    var cleaned = normalizeCell(value);
    var match = /^([A-Z]{1,3})([0-9]{1,7})$/.exec(cleaned);
    if (!match) {
      throw new Error("无效的单元格地址：" + value);
    }
    return {
      row: parseInt(match[2], 10),
      col: lettersToNumber(match[1]),
      address: cleaned
    };
  }

  /**
   * 解析区域地址（如 A1:B3 或 A1），返回起止行列号。
   * @param {string} text
   * @returns {{startRow: number, startCol: number, endRow: number, endCol: number}}
   */
  function parseRangeAddress(text) {
    var raw = String(text || "")
      .replace(/\$/g, "")
      .replace(/\s+/g, "");
    var parts = raw.split(":");
    if (parts.length > 2 || !parts[0]) {
      throw new Error("无法识别选区地址：" + text);
    }
    var start = parseCellAddress(parts[0]);
    var end = parts.length === 2 && parts[1] ? parseCellAddress(parts[1]) : start;
    return {
      startRow: start.row,
      startCol: start.col,
      endRow: end.row,
      endCol: end.col
    };
  }

  /**
   * 用 SheetJS 解析本地 xlsx/xlsm/xls 的元信息（工作表名、隐藏状态、定义名称）。
   * 只读取必要元数据（sheetRows: 1），避免把整本大表读进内存。
   * @param {Object} XLSXLib SheetJS 库对象
   * @param {Uint8Array|ArrayBuffer} data 文件内容
   * @returns {{sheets: Array<{name: string, visible: boolean, dimension: string}>, definedNames: string[], dimensions: Object}}
   */
  function parseXlsxMeta(XLSXLib, data) {
    if (!XLSXLib || typeof XLSXLib.read !== "function") {
      throw new Error("缺少 xlsx 解析库（libs/xlsx.full.min.js）");
    }
    var bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
    var wb = XLSXLib.read(bytes, {
      type: "array",
      sheetRows: 1,
      cellDates: false,
      cellNF: false,
      cellHTML: false,
      cellStyles: false
    });

    var names = wb.SheetNames || [];
    var sheetMeta = (wb.Workbook && wb.Workbook.Sheets) || [];
    var sheets = [];
    for (var i = 0; i < names.length; i++) {
      var info = sheetMeta[i] || {};
      sheets.push({
        name: names[i],
        visible: !info.Hidden,
        dimension: ""
      });
    }

    var definedNames = [];
    var rawNames = (wb.Workbook && wb.Workbook.Names) || [];
    for (var j = 0; j < rawNames.length; j++) {
      var item = rawNames[j];
      if (!item || !item.Name) {
        continue;
      }
      // 过滤工作表级名称（带 Sheet 序号）与内置名称
      if (item.Sheet !== undefined && item.Sheet !== null && item.Sheet !== false) {
        continue;
      }
      if (item.Name.indexOf("_xlnm.") === 0 || NAME_FORBIDDEN_RE.test(item.Name)) {
        continue;
      }
      definedNames.push(item.Name);
    }

    return { sheets: sheets, definedNames: definedNames, dimensions: {} };
  }

  return {
    normalizeCell: normalizeCell,
    quoteSheetName: quoteSheetName,
    stripExtension: stripExtension,
    buildAddress: buildAddress,
    buildSplitParts: buildSplitParts,
    defaultDisplayText: defaultDisplayText,
    buildHyperlinkFormula: buildHyperlinkFormula,
    prepareLink: prepareLink,
    prepareCatalog: prepareCatalog,
    rebuildDisplay: rebuildDisplay,
    parseCellAddress: parseCellAddress,
    parseRangeAddress: parseRangeAddress,
    parseXlsxMeta: parseXlsxMeta
  };
});
