/*!
 * WPS 超链接书签 - WPS 文字（Word）JSAPI 适配层
 *
 * 把“列出已打开文档/工作簿 / 读取书签与工作表 / 读取当前选区 / 插入超链接 / 浏览本地文件”封装成后端，
 * 任务窗格只调用这里的方法，不直接散落 WPS API 细节。
 *
 * 说明：
 * - WPS 加载项 JSAPI 为同步调用（与 VBA 对象模型一致），因此本文件全部使用同步写法；
 * - Word 跨文档定位依靠书签：Hyperlinks.Add(Anchor, Address, SubAddress, ScreenTip, TextToDisplay)；
 * - 提供 createDemoBackend()，在没有 WPS 环境（浏览器预览）时用于展示界面。
 */
(function (root) {
  "use strict";

  var Core =
    (root && root.WordLinkerCore) ||
    (typeof require === "function" ? require("./word-core.js") : null);

  /** 取得当前 WPS 文字（Writer）的 Application 对象。 */
  function getWordApp() {
    try {
      if (typeof window !== "undefined" && window.Application) {
        return window.Application;
      }
    } catch (e) {
      // 忽略访问异常，继续尝试 wps 入口
    }
    try {
      if (typeof wps !== "undefined" && wps) {
        if (typeof wps.WpsApplication === "function") {
          var app = wps.WpsApplication();
          if (app) {
            return app;
          }
        }
        if (wps.Application) {
          return typeof wps.Application === "function" ? wps.Application() : wps.Application;
        }
      }
    } catch (e2) {
      // 忽略
    }
    try {
      if (typeof window !== "undefined" && window.parent && window.parent.Application) {
        return window.parent.Application;
      }
    } catch (e3) {
      // 忽略
    }
    return null;
  }

  function hasWord() {
    return !!getWordApp();
  }

  /**
   * 取得同进程内 WPS 表格的 Application 对象（用于列出已打开的 Excel 工作簿）。
   * 文字宿主里只能通过 wps.EtApplication 访问表格对象；取不到时返回 null，
   * 调用方仍可通过“浏览…”选择本地工作簿。
   */
  function getEtApp() {
    var holder = null;
    try {
      if (typeof wps !== "undefined" && wps) {
        holder = wps;
      }
    } catch (e) {
      holder = null;
    }
    if (!holder) {
      try {
        if (typeof window !== "undefined" && window.wps) {
          holder = window.wps;
        }
      } catch (e2) {
        holder = null;
      }
    }
    if (!holder) {
      return null;
    }
    try {
      var fn = holder.EtApplication;
      var app = null;
      if (typeof fn === "function") {
        app = fn.call(holder);
      } else if (fn && typeof fn === "object") {
        app = fn;
      }
      if (!app) {
        return null;
      }
      // 只接受带 Workbooks 的对象，避免个别版本返回空壳或文字对象
      return app.Workbooks ? app : null;
    } catch (e3) {
      return null;
    }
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

  /**
   * 安全读取标量属性，兼容 WPS 某些版本把属性暴露成方法（如 Range.Text()）。
   * 只接受字符串/数字/布尔/日期，避免把函数源码当成文本。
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

  /** 读取字符串属性（兼容属性被暴露成方法的情况）。 */
  function readTextProp(obj, prop) {
    var value = readScalar(obj, prop);
    return value === undefined ? "" : String(value);
  }

  /** 读取集合 Count（兼容 Count 为方法的情况）。 */
  function readCount(coll) {
    var value = readScalar(coll, "Count");
    var num = Number(value);
    return isNaN(num) ? 0 : num;
  }

  /** 取当前选区对象；部分版本只提供全局 Selection 而不是 Application.Selection。 */
  function getSelection(app) {
    var selection = safeGet(app, "Selection", null);
    if (selection) {
      return selection;
    }
    try {
      if (typeof window !== "undefined" && window.Selection) {
        return window.Selection;
      }
    } catch (e) {
      // 忽略
    }
    try {
      if (typeof Selection !== "undefined" && Selection) {
        return Selection;
      }
    } catch (e2) {
      // 忽略
    }
    return null;
  }

  function getCollectionItem(coll, index) {
    if (!coll) {
      return null;
    }
    try {
      if (typeof coll.Item === "function") {
        return coll.Item(index);
      }
    } catch (e) {
      // 继续用下标兜底
    }
    try {
      return coll[index] || null;
    } catch (e2) {
      return null;
    }
  }

  /** 取路径中的文件名（兼容 \ 与 / 分隔符）。 */
  function baseName(path) {
    var text = String(path || "");
    var slash = Math.max(text.lastIndexOf("\\"), text.lastIndexOf("/"));
    return slash >= 0 ? text.slice(slash + 1) : text;
  }

  /**
   * 取完整路径所在目录，保留末尾分隔符（供 FileDialog.InitialFileName 使用）。
   * 例：D:\program\A表.docx → D:\program\；D:\A表.docx → D:\
   * @param {string} fullPath 完整文件路径
   * @returns {string} 目录路径；无法解析时返回空字符串
   */
  function dirOfPath(fullPath) {
    var text = String(fullPath || "");
    var slash = Math.max(text.lastIndexOf("\\"), text.lastIndexOf("/"));
    if (slash <= 0) {
      return "";
    }
    // 末尾带分隔符：D:\A.docx 的 "D:" 会被对话框当成盘符相对路径，必须保留 "\"
    return text.slice(0, slash) + text.charAt(slash);
  }

  /**
   * 取当前正在编辑的文档所在目录。
   * 点击“浏览…”时以该目录作为对话框起始位置，避免从系统默认目录或上次目录找起。
   * @param {Object} app WPS Application
   * @returns {string} 目录路径（如 D:\program\）；拿不到时返回空字符串
   */
  function currentDocDir(app) {
    var doc = safeGet(app, "ActiveDocument", null);
    if (!doc) {
      return "";
    }
    var dir = dirOfPath(readTextProp(doc, "FullName"));
    if (dir) {
      return dir;
    }
    // 兜底：部分版本只暴露 Path 目录属性
    var path = readTextProp(doc, "Path");
    if (!path) {
      return "";
    }
    return /[\\/]$/.test(path) ? path : path + "\\";
  }

  /** 清理选区文本：去掉段落标记与控制符，折叠换行为空格。 */
  function cleanSelectionText(raw) {
    return String(raw === undefined || raw === null ? "" : raw)
      .replace(/\u0007/g, "")
      .replace(/[\r\n]+/g, " ")
      .replace(/^[\s\u3000]+|[\s\u3000]+$/g, "");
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

  function getWpsFileSystem() {
    try {
      if (typeof wps !== "undefined" && wps && wps.FileSystem) {
        return wps.FileSystem;
      }
    } catch (e) {
      // 忽略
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

  /**
   * 用 WPS 原生文件对话框选择文档，取得完整路径。
   * 浏览器 File 对象拿不到真实路径，只有原生对话框的 SelectedItems 才有。
   * @param {Object} app WPS Application
   * @returns {{supported: boolean, path: string}}
   */
  function chooseDocumentPath(app) {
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
        dialog.Title = "选择目标文档或工作簿";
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
        dialog.Filters.Add(
          "Word 文档或 Excel 工作簿",
          "*.docx;*.docm;*.dotx;*.dotm;*.doc;*.wps;*.xlsx;*.xlsm;*.xls;*.et"
        );
        dialog.Filters.Add("所有文件", "*.*");
      } catch (e6) {
        // 过滤器设置失败不影响选择文件
      }
      // 从当前文档所在目录开始，而不是 WPS 上次记住的目录
      var initialDir = currentDocDir(app);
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
          "Word 文档或 Excel 工作簿 (*.docx;*.xlsx;*.doc;*.xls), *.docx;*.docm;*.dotx;*.dotm;*.doc;*.wps;*.xlsx;*.xlsm;*.xls;*.et",
          1,
          "选择目标文档或工作簿",
          false
        );
        return { supported: true, path: picked && picked !== false ? String(picked) : "" };
      }
    } catch (e9) {
      // 忽略
    }
    return { supported: false, path: "" };
  }

  /** 列出 WPS 文字中当前打开的所有文档。 */
  function listDocuments(app) {
    var docs = safeGet(app, "Documents", null);
    var count = readCount(docs);
    var active = safeGet(app, "ActiveDocument", null);
    var activeFull = active ? readTextProp(active, "FullName") : "";
    var activeName = active ? readTextProp(active, "Name") : "";

    var result = [];
    for (var i = 1; i <= count; i++) {
      var doc = getCollectionItem(docs, i);
      if (!doc) {
        continue;
      }
      var name = readTextProp(doc, "Name");
      var full = readTextProp(doc, "FullName");
      var isActive = false;
      if (activeFull && full) {
        isActive = activeFull.toLowerCase() === full.toLowerCase();
      } else if (activeName) {
        isActive = activeName.toLowerCase() === name.toLowerCase();
      }
      result.push({
        key: "open:" + (full || name).toLowerCase(),
        kind: "open",
        name: name,
        fullPath: full,
        active: isActive
      });
    }
    return result;
  }

  function findDocument(app, docInfo) {
    var docs = safeGet(app, "Documents", null);
    var count = readCount(docs);
    var targetFull = String(docInfo.fullPath || "").toLowerCase();
    var targetName = String(docInfo.name || "").toLowerCase();
    var fallback = null;
    for (var i = 1; i <= count; i++) {
      var doc = getCollectionItem(docs, i);
      if (!doc) {
        continue;
      }
      var name = readTextProp(doc, "Name");
      var full = readTextProp(doc, "FullName");
      if (targetFull && full.toLowerCase() === targetFull) {
        return doc;
      }
      if (!fallback && name.toLowerCase() === targetName) {
        fallback = doc;
      }
    }
    return fallback;
  }

  /** 枚举文档中的用户书签（忽略 _GoBack、_Toc 等隐藏书签）。 */
  function listBookmarks(doc) {
    var bookmarks = safeGet(doc, "Bookmarks", null);
    var count = readCount(bookmarks);
    var names = [];
    var seen = {};
    for (var i = 1; i <= count; i++) {
      var bookmark = getCollectionItem(bookmarks, i);
      if (!bookmark) {
        continue;
      }
      var name = readTextProp(bookmark, "Name").replace(/^\s+|\s+$/g, "");
      if (!name || name.charAt(0) === "_" || seen[name]) {
        continue;
      }
      seen[name] = true;
      names.push(name);
    }
    return names;
  }

  /** 列出 WPS 表格中当前打开的所有工作簿（取不到表格对象时返回空列表）。 */
  function listWorkbooks() {
    var app = getEtApp();
    if (!app) {
      return [];
    }
    var books = safeGet(app, "Workbooks", null);
    var count = readCount(books);
    var active = safeGet(app, "ActiveWorkbook", null);
    var activeFull = active ? readTextProp(active, "FullName") : "";
    var activeName = active ? readTextProp(active, "Name") : "";
    var result = [];
    for (var i = 1; i <= count; i++) {
      var wb = getCollectionItem(books, i);
      if (!wb) {
        continue;
      }
      var name = readTextProp(wb, "Name");
      var full = readTextProp(wb, "FullName");
      var isActive = false;
      if (activeFull && full) {
        isActive = activeFull.toLowerCase() === full.toLowerCase();
      } else if (activeName) {
        isActive = activeName.toLowerCase() === name.toLowerCase();
      }
      result.push({
        key: "bookopen:" + (full || name).toLowerCase(),
        kind: "book",
        name: name,
        fullPath: full,
        active: isActive
      });
    }
    return result;
  }

  /** 在已打开的表格工作簿中按路径/名称查找目标工作簿。 */
  function findWorkbook(app, bookInfo) {
    var books = safeGet(app, "Workbooks", null);
    var count = readCount(books);
    var targetFull = String(bookInfo.fullPath || "").toLowerCase();
    var targetName = String(bookInfo.name || "").toLowerCase();
    var fallback = null;
    for (var i = 1; i <= count; i++) {
      var wb = getCollectionItem(books, i);
      if (!wb) {
        continue;
      }
      var name = readTextProp(wb, "Name");
      var full = readTextProp(wb, "FullName");
      if (targetFull && full.toLowerCase() === targetFull) {
        return wb;
      }
      if (!fallback && name.toLowerCase() === targetName) {
        fallback = wb;
      }
    }
    return fallback;
  }

  /** 读取已打开工作簿的工作表名称（按工作簿顺序）。 */
  function listWorkbookSheets(bookInfo) {
    var app = getEtApp();
    if (!app) {
      throw new Error("未检测到 WPS 表格环境");
    }
    var wb = findWorkbook(app, bookInfo);
    if (!wb) {
      throw new Error("未找到已打开的工作簿：" + bookInfo.name + "（可能已关闭，请刷新）");
    }
    var sheets = [];
    var coll = safeGet(wb, "Worksheets", null);
    var count = readCount(coll);
    for (var i = 1; i <= count; i++) {
      var ws = getCollectionItem(coll, i);
      if (!ws) {
        continue;
      }
      var name = readTextProp(ws, "Name").replace(/^\s+|\s+$/g, "");
      if (name) {
        sheets.push(name);
      }
    }
    return sheets;
  }

  /** 取当前选区 Range（兼容 Selection.Range 为属性或方法的版本）。 */
  function getSelectionRange(selection) {
    if (!selection) {
      return null;
    }
    try {
      var range = selection.Range;
      if (typeof range === "function") {
        range = range.call(selection);
      }
      if (range) {
        return range;
      }
    } catch (e) {
      // 回退到 Selection 本身
    }
    return selection;
  }

  /** 读取当前选区文字（光标未选中文字时返回空字符串）。 */
  function readSelectionText(app) {
    var selection = getSelection(app);
    if (!selection) {
      return "";
    }
    var range = getSelectionRange(selection);
    var raw = readScalar(range, "Text");
    if (raw === undefined) {
      raw = readScalar(selection, "Text");
    }
    return cleanSelectionText(raw);
  }

  /**
   * 调用 Hyperlinks.Add 的多种写法，任一成功即返回 true。
   * @param {Object} doc 当前文档
   * @param {Object} selection 当前选区
   * @param {Object} anchor 链接锚点（Range）
   * @param {string} address 目标文档地址（同文档为空字符串）
   * @param {string} subAddress 书签名
   * @param {string} display 显示文本
   * @param {string[]} errors 收集失败原因
   * @returns {boolean}
   */
  function tryAddHyperlink(doc, selection, anchor, address, subAddress, display, errors) {
    var tries = [];
    if (doc && doc.Hyperlinks && typeof doc.Hyperlinks.Add === "function") {
      tries.push(function () {
        doc.Hyperlinks.Add(anchor, address, subAddress, "", display);
      });
      tries.push(function () {
        doc.Hyperlinks.Add(anchor, address, subAddress, null, display);
      });
    }
    if (selection && selection.Hyperlinks && typeof selection.Hyperlinks.Add === "function") {
      tries.push(function () {
        selection.Hyperlinks.Add(anchor, address, subAddress, "", display);
      });
    }
    var labels = ["文档超链接", "文档超链接（无提示）", "选区超链接"];
    for (var i = 0; i < tries.length; i++) {
      try {
        tries[i]();
        return true;
      } catch (e) {
        errors.push(labels[i] + "：" + errorText(e));
      }
    }
    return false;
  }

  /**
   * 把书签超链接插入当前光标/选区。
   * @param {Object} link PreparedWordLink
   * @returns {{method: string, address: string, subAddress: string, linkText: string, displayText: string, position: string}}
   * @throws {Error} 所有写法都失败时抛出
   */
  function insertLink(app, link) {
    var doc = safeGet(app, "ActiveDocument", null);
    if (!doc) {
      throw new Error("当前没有活动文档，请先打开一个文档");
    }
    var selection = getSelection(app);
    if (!selection) {
      throw new Error("没有可写入的位置，请先在文档中点击或选中文字");
    }
    var anchor = getSelectionRange(selection);
    if (!anchor) {
      throw new Error("无法获取当前光标/选区，请先在文档中点击要插入链接的位置");
    }

    var selectedText = readSelectionText(app);
    var display = selectedText || link.displayText;
    var info = Core.rebuildWordDisplay(link, display);

    // 目标就是当前文档时优先写文档内链接（Address 留空），失败再退回完整路径；
    // 直接链接到文档本身（没有书签）时不能留空地址，否则会变成本文档内部空链接
    var activeFull = readTextProp(doc, "FullName").toLowerCase();
    var spec = link.spec || {};
    var targetFull = String(spec.docPath || "").toLowerCase();
    var noBookmark = !info.subAddress;
    var sameDoc = !noBookmark && !!(activeFull && targetFull && activeFull === targetFull);
    var attempts = [];
    if (sameDoc) {
      attempts.push({ address: "", subAddress: info.subAddress });
    }
    attempts.push({ address: info.address, subAddress: info.subAddress });
    // 部分 WPS 版本对 Excel 分表只认完整地址里的 # 片段，写入报错时再回退
    if (spec.targetKind === "sheet" && info.subAddress) {
      attempts.push({ address: info.address + "#" + info.subAddress, subAddress: "" });
    }

    var errors = [];

    function applyAttempts(anchorToUse) {
      for (var i = 0; i < attempts.length; i++) {
        if (
          tryAddHyperlink(
            doc,
            selection,
            anchorToUse,
            attempts[i].address,
            attempts[i].subAddress,
            display,
            errors
          )
        ) {
          info.address = attempts[i].address;
          info.subAddress = attempts[i].subAddress;
          return true;
        }
      }
      return false;
    }

    var added = applyAttempts(anchor);

    // 光标处（未选中文字）若 Hyperlinks.Add 不支持直接生成文字，先插入文字再转成超链接
    if (!added && !selectedText) {
      var start = readScalar(anchor, "Start");
      var inserted = false;
      try {
        anchor.InsertAfter(display);
        inserted = true;
        var textRange = anchor;
        if (start !== undefined && typeof doc.Range === "function") {
          textRange = doc.Range(Number(start), Number(start) + display.length);
        }
        for (var j = 0; j < attempts.length; j++) {
          if (
            tryAddHyperlink(
              doc,
              selection,
              textRange,
              attempts[j].address,
              attempts[j].subAddress,
              display,
              errors
            )
          ) {
            added = true;
            info.address = attempts[j].address;
            info.subAddress = attempts[j].subAddress;
            break;
          }
        }
        if (!added && inserted) {
          try {
            textRange.Delete();
          } catch (e3) {
            // 忽略回滚失败
          }
        }
      } catch (e2) {
        errors.push("光标处插入文字：" + errorText(e2));
        if (inserted) {
          try {
            anchor.Delete();
          } catch (e4) {
            // 忽略回滚失败
          }
        }
      }
    }

    if (!added) {
      throw new Error("超链接插入失败（" + errors.join("；") + "）");
    }

    var linkText = info.address
      ? info.subAddress
        ? info.address + "#" + info.subAddress
        : info.address
      : info.subAddress
        ? "#" + info.subAddress
        : "";
    return {
      method: "hyperlink",
      address: info.address,
      subAddress: info.subAddress,
      linkText: linkText,
      displayText: display,
      position: selectedText ? "选区" : "光标处"
    };
  }

  /** 连接真实 WPS 文字的后端实现。 */
  function createWpsBackend() {
    return {
      kind: "wps",
      isDemo: false,
      label: "WPS 文字",

      /** 列出 WPS 中当前打开的所有文档。 */
      listDocs: function () {
        var app = getWordApp();
        if (!app) {
          throw new Error("未检测到 WPS 文字环境");
        }
        return listDocuments(app);
      },

      /** 列出 WPS 表格中当前打开的工作簿（取不到表格对象时返回空列表）。 */
      listBooks: function () {
        return listWorkbooks();
      },

      /** 读取已打开工作簿的工作表名称。 */
      loadSheets: function (bookInfo) {
        return listWorkbookSheets(bookInfo);
      },

      /** 读取指定文档的书签列表。 */
      loadBookmarks: function (docInfo) {
        var app = getWordApp();
        if (!app) {
          throw new Error("未检测到 WPS 文字环境");
        }
        var doc = findDocument(app, docInfo);
        if (!doc) {
          throw new Error("未找到已打开的文档：" + docInfo.name + "（可能已关闭，请刷新）");
        }
        return listBookmarks(doc);
      },

      /** 当前选区文字与是否处于光标位置。 */
      selectionInfo: function () {
        var app = getWordApp();
        if (!app) {
          return { text: "", collapsed: true };
        }
        var text = readSelectionText(app);
        return { text: text, collapsed: !text };
      },

      /**
       * 选择本地文档（使用 WPS 原生文件对话框，能拿到完整路径）。
       * @returns {{supported: boolean, path: string, name: string}}
       */
      pickLocalFile: function () {
        var app = getWordApp();
        if (!app) {
          throw new Error("未检测到 WPS 文字环境");
        }
        var chosen = chooseDocumentPath(app);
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
       * 读取本地文件为 Uint8Array（供 docx 书签解析）。
       * @param {string} path 完整文件路径
       * @returns {Uint8Array}
       */
      readLocalFile: function (path) {
        var fs = getWpsFileSystem();
        if (!fs) {
          throw new Error("当前 WPS 版本不支持直接读取本地文件，请先在 WPS 中打开目标文档后从列表选择");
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

      /** 写入单条书签链接到当前光标/选区。 */
      insert: function (link) {
        var app = getWordApp();
        if (!app) {
          throw new Error("未检测到 WPS 文字环境");
        }
        return insertLink(app, link);
      }
    };
  }

  /** 演示后端：没有 WPS 环境时用于展示界面与模拟写入。 */
  function createDemoBackend() {
    var docs = [
      {
        key: "open:b表.docx",
        kind: "open",
        name: "B表.docx",
        fullPath: "D:\\演示\\B表.docx",
        active: true
      }
    ];
    var bookmarksMap = {
      "open:b表.docx": ["封面", "小结", "Chapter_1"]
    };
    var books = [
      {
        key: "bookopen:b表.xlsx",
        kind: "book",
        name: "B表.xlsx",
        fullPath: "D:\\演示\\B表.xlsx",
        active: false
      }
    ];
    var sheetsMap = {
      "bookopen:b表.xlsx": ["汇总", "sheet2"]
    };
    var selection = { text: "查看明细", collapsed: false };

    return {
      kind: "demo",
      isDemo: true,
      label: "演示模式",
      listDocs: function () {
        return docs.map(function (doc) {
          return {
            key: doc.key,
            kind: doc.kind,
            name: doc.name,
            fullPath: doc.fullPath,
            active: doc.active
          };
        });
      },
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
      loadSheets: function (bookInfo) {
        if (!sheetsMap[bookInfo.key]) {
          throw new Error("演示数据中不存在该工作簿：" + bookInfo.name);
        }
        return sheetsMap[bookInfo.key].slice();
      },
      loadBookmarks: function (docInfo) {
        if (!bookmarksMap[docInfo.key]) {
          throw new Error("演示数据中不存在该文档：" + docInfo.name);
        }
        return bookmarksMap[docInfo.key].slice();
      },
      selectionInfo: function () {
        return { text: selection.text, collapsed: !selection.text };
      },
      insert: function (link) {
        var display = selection.text || link.displayText;
        var linkText = link.address
          ? link.subAddress
            ? link.address + "#" + link.subAddress
            : link.address
          : link.subAddress
            ? "#" + link.subAddress
            : "";
        return {
          method: "hyperlink",
          address: link.address,
          subAddress: link.subAddress,
          linkText: linkText,
          displayText: display,
          position: selection.text ? "选区" : "光标处",
          demo: true
        };
      }
    };
  }

  var api = {
    getWordApp: getWordApp,
    hasWord: hasWord,
    createWpsBackend: createWpsBackend,
    createDemoBackend: createDemoBackend
  };

  if (typeof module === "object" && module.exports) {
    module.exports = api;
  }
  if (root) {
    root.WordLinkerAdapter = api;
  }
})(typeof window !== "undefined" ? window : globalThis);
