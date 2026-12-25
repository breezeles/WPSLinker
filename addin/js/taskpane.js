/*!
 * WPS 超链接书签 - 任务窗格交互逻辑
 *
 * 流程：检测 WPS 环境 → 加载已打开工作簿 → 选择分表 → 读取当前单元格原内容 →
 * 写入当前单元格。
 * 链接固定定位到目标工作表的 A1；显示文本优先取当前单元格原有内容。
 * 未检测到 WPS 接口时自动进入演示模式（只模拟写入，方便浏览器预览界面）。
 */
(function () {
  "use strict";

  var Core = window.LinkerCore;
  var Adapter = window.WpsLinkerAdapter;

  if (!Core || !Adapter) {
    return;
  }

  // 目标位置固定为 A1，地址用 WPS 写法（含扩展名）。
  // 优先写入完整路径：WPS 点击相对文件名的链接时按当前工作簿目录查找，跨目录会提示“无法打开指定的文件”。
  var FIXED_TARGET = "A1";
  var FIXED_OPTIONS = {
    flavor: "wps",
    includeExtension: true,
    absolutePath: true,
    alwaysQuoteSheet: true
  };

  var state = {
    backend: null,
    books: [],
    fileBooks: {},
    currentBookKey: "",
    meta: null,
    activeCell: { kind: "cell", address: "", text: "" },
    busy: false,
    pollTimer: null,
    pollDelay: 0
  };

  var METHOD_NAMES = {
    hyperlink: "超链接对象",
    formula: "HYPERLINK 公式",
    text: "地址文本"
  };

  function $(id) {
    return document.getElementById(id);
  }

  function errorText(err) {
    if (!err) {
      return "未知错误";
    }
    return err.message ? String(err.message) : String(err);
  }

  function showFeedback(text, type) {
    var el = $("feedback");
    el.textContent = text || "";
    el.className = "feedback" + (type ? " " + type : "");
  }

  // ------------------------------------------------------------------ 数据访问
  function currentBook() {
    for (var i = 0; i < state.books.length; i++) {
      if (state.books[i].key === state.currentBookKey) {
        return state.books[i];
      }
    }
    return null;
  }

  function currentSheet() {
    if (!state.meta || !state.meta.sheets) {
      return null;
    }
    var index = $("sheetSelect").selectedIndex;
    if (index < 0) {
      return null;
    }
    return state.meta.sheets[index] || null;
  }

  function makeBookLabel(book, seen) {
    var label = book.name;
    if (book.kind === "word") {
      label = "[Word] " + book.name;
    } else if (book.kind === "file") {
      label = "[文件] " + book.name;
    }
    if (book.active) {
      label += "（当前）";
    }
    if (seen[label]) {
      label += " · " + (book.kind === "file" ? "本地" : book.fullPath || "");
    }
    seen[label] = true;
    return label;
  }

  function addEmptyOption(select, text) {
    select.innerHTML = "";
    var option = document.createElement("option");
    option.value = "";
    option.textContent = text;
    select.appendChild(option);
    select.value = "";
  }

  // ------------------------------------------------------------------ 工作簿与工作表
  function refreshBooks(preferKey) {
    var openBooks = [];
    try {
      openBooks = state.backend ? state.backend.listBooks() || [] : [];
    } catch (e) {
      showFeedback("读取已打开的工作簿失败：" + errorText(e), "error");
    }

    var books = openBooks.slice();
    // 已打开的 Word 文档也放进“目标书签”列表：Word 没有分表/书签，直接链接到文档本身
    try {
      if (state.backend && typeof state.backend.listWordDocs === "function") {
        var wordDocs = state.backend.listWordDocs() || [];
        var known = {};
        books.forEach(function (book) {
          known[book.key] = true;
        });
        wordDocs.forEach(function (doc) {
          if (!known[doc.key]) {
            books.push(doc);
          }
        });
      }
    } catch (eWord) {
      // 表格环境拿不到 WPS 文字对象时忽略，仍可用“浏览…”选择 Word 文档
    }
    Object.keys(state.fileBooks).forEach(function (key) {
      books.push(state.fileBooks[key]);
    });
    state.books = books;

    var select = $("bookSelect");
    select.innerHTML = "";
    if (!books.length) {
      addEmptyOption(select, "（未检测到已打开的工作簿）");
      state.currentBookKey = "";
      loadCurrentBook();
      return;
    }

    var seen = {};
    books.forEach(function (book) {
      var option = document.createElement("option");
      option.value = book.key;
      option.textContent = makeBookLabel(book, seen);
      select.appendChild(option);
    });

    var targetKey = preferKey || state.currentBookKey;
    var exists = books.filter(function (b) {
      return b.key === targetKey;
    }).length > 0;
    if (!exists) {
      var active = books.filter(function (b) {
        return b.active;
      })[0];
      targetKey = active ? active.key : books[0].key;
    }
    state.currentBookKey = targetKey;
    select.value = targetKey;
    loadCurrentBook();
  }

  function loadCurrentBook() {
    var book = currentBook();
    var sheetSelect = $("sheetSelect");

    state.meta = null;
    $("sheetMeta").textContent = "";
    sheetSelect.disabled = false;

    if (!book) {
      addEmptyOption(sheetSelect, "（无目标工作簿）");
      updateInsertButton();
      return;
    }

    if (book.kind === "word") {
      // Word 文档没有工作表/书签，直接链接到文档本身
      state.meta = { sheets: [], definedNames: [] };
      sheetSelect.innerHTML = "";
      var wordOption = document.createElement("option");
      wordOption.value = "";
      wordOption.textContent = "（链接到 Word 文档本身）";
      sheetSelect.appendChild(wordOption);
      sheetSelect.disabled = true;
      updateInsertButton();
      return;
    }

    var meta;
    try {
      meta = book.kind === "file" ? book.meta : state.backend.loadMeta(book);
    } catch (e) {
      showFeedback("读取工作表失败：" + errorText(e), "error");
      addEmptyOption(sheetSelect, "（读取失败，请刷新）");
      updateInsertButton();
      return;
    }

    if (!meta || !meta.sheets || !meta.sheets.length) {
      state.meta = meta || { sheets: [], definedNames: [] };
      addEmptyOption(sheetSelect, "（该工作簿没有工作表）");
      updateInsertButton();
      return;
    }

    state.meta = meta;
    sheetSelect.innerHTML = "";
    meta.sheets.forEach(function (sheet) {
      var option = document.createElement("option");
      option.value = sheet.name;
      option.textContent = sheet.name + (sheet.visible ? "" : "（隐藏）");
      sheetSelect.appendChild(option);
    });
    sheetSelect.selectedIndex = 0;

    updateSheetMeta();
    updateInsertButton();
  }

  function updateSheetMeta() {
    var sheet = currentSheet();
    var text = "";
    if (sheet && sheet.dimension) {
      var dim = String(sheet.dimension);
      if (dim !== "A1" && dim !== "A1:A1") {
        text = "已用区域 " + dim;
      }
    }
    $("sheetMeta").textContent = text;
    $("sheetMeta").title = text;
  }

  // ------------------------------------------------------------------ 构建书签
  function buildSpec() {
    var book = currentBook();
    if (!book) {
      throw new Error("请先选择目标工作簿或 Word 文档（可点『浏览…』选择本地文件）");
    }
    // 目标为 Word 文档：不读取分表/书签，直接链接到文档本身
    if (book.kind === "word") {
      var docContent = state.activeCell.text.trim();
      return {
        bookName: book.name,
        bookPath: book.fullPath || "",
        targetKind: "file",
        displayText: docContent || book.name,
        options: FIXED_OPTIONS
      };
    }
    var sheet = currentSheet();
    if (!sheet) {
      throw new Error("请选择目标工作表");
    }
    // 优先用当前单元格的原内容作为显示文本；空单元格时默认显示 “工作簿名/工作表名”，如 B表/sheet1
    var content = state.activeCell.text.trim();
    var displayText = content || Core.stripExtension(book.name) + "/" + sheet.name;
    return {
      bookName: book.name,
      bookPath: book.fullPath || "",
      sheet: sheet.name,
      target: FIXED_TARGET,
      targetKind: "cell",
      displayText: displayText,
      options: FIXED_OPTIONS
    };
  }

  function updateInsertButton() {
    var ready = true;
    try {
      Core.prepareLink(buildSpec());
    } catch (e) {
      ready = false;
    }
    $("btnInsert").disabled = state.busy || !ready;
  }

  // ------------------------------------------------------------------ 当前单元格
  /**
   * 读取当前单元格/图片信息并更新 state。
   * @returns {boolean} 与上次相比是否有变化（无变化时调用方可以跳过多余的 DOM 更新）
   */
  function readActiveCell() {
    var info = { kind: "cell", address: "", text: "" };
    try {
      if (state.backend) {
        if (typeof state.backend.activeCellInfo === "function") {
          info = state.backend.activeCellInfo() || info;
        } else {
          info = { kind: "cell", address: state.backend.activeCellAddress() || "", text: "" };
        }
      }
    } catch (e) {
      info = { kind: "cell", address: "", text: "" };
    }
    var next = {
      kind: info.kind === "shape" ? "shape" : "cell",
      address: info.address || "",
      text: info.text === undefined || info.text === null ? "" : String(info.text)
    };
    var prev = state.activeCell;
    var changed = !prev || prev.kind !== next.kind || prev.address !== next.address || prev.text !== next.text;
    state.activeCell = next;
    return changed;
  }

  function refreshCurrentCell(force) {
    var changed = readActiveCell();
    if (!changed && !force) {
      return state.activeCell.address;
    }
    var isShape = state.activeCell.kind === "shape";

    var labelEl = $("cellBarLabel");
    if (labelEl) {
      var labelText = isShape ? "当前对象" : "当前单元格";
      if (labelEl.textContent !== labelText) {
        labelEl.textContent = labelText;
      }
    }

    var cellEl = $("currentCell");
    var cellTextValue = state.activeCell.address || (isShape ? "图片" : "—");
    if (cellEl.textContent !== cellTextValue) {
      cellEl.textContent = cellTextValue;
    }

    var textEl = $("currentCellText");
    var content = state.activeCell.text.trim();
    var shown = isShape ? "（图片对象，无文字）" : content || "（空）";
    if (textEl.textContent !== shown) {
      textEl.textContent = shown;
    }
    textEl.title = isShape ? "" : state.activeCell.text || "";

    var insertBtn = $("btnInsert");
    if (insertBtn) {
      var btnLabel = isShape ? "插入到当前图片" : "插入到当前单元格";
      if (insertBtn.textContent !== btnLabel) {
        insertBtn.textContent = btnLabel;
      }
    }

    updateInsertButton();
    return state.activeCell.address;
  }

  // ------------------------------------------------------------------ 写入
  function setActionButtonsDisabled(disabled) {
    $("btnInsert").disabled = disabled;
    $("btnRefresh").disabled = disabled;
    $("btnBrowse").disabled = disabled;
  }

  function withBusy(task) {
    if (state.busy) {
      return;
    }
    state.busy = true;
    setActionButtonsDisabled(true);
    showFeedback("处理中，请稍候…", "info");
    // 延迟执行，让界面先渲染“处理中”再进入同步的 WPS JSAPI 调用
    setTimeout(function () {
      try {
        task();
      } catch (e) {
        showFeedback("操作失败：" + errorText(e), "error");
      } finally {
        state.busy = false;
        setActionButtonsDisabled(false);
        refreshCurrentCell(true);
      }
    }, 40);
  }

  function handleInsert() {
    readActiveCell();
    var link;
    try {
      link = Core.prepareLink(buildSpec());
    } catch (e) {
      showFeedback(errorText(e), "error");
      return;
    }
    var mode = $("modeSelect").value;
    withBusy(function () {
      var result = state.backend.insert(link, mode);
      var method = METHOD_NAMES[result.method] || result.method;
      var display = result.displayText || link.displayText;
      var message;
      if (result.targetKind === "shape") {
        message =
          "已写入 " +
          (result.cellAddress || "图片") +
          "（图片超链接）：" +
          result.address;
      } else {
        message =
          "已写入 " +
          (result.cellAddress || "当前单元格") +
          "（" +
          method +
          "）：" +
          result.address +
          "，显示文本：" +
          display;
      }
      if (mode === "auto" && result.method === "formula" && result.targetKind !== "shape") {
        message += "（超链接对象不可用，已自动回退公式）";
      }
      if (result.demo) {
        message += "（演示模式，未真正写入）";
      }
      var writtenAddress = String(result.address || link.address || "");
      var hasFullPath = /^[A-Za-z]:[\\/]/.test(writtenAddress) || writtenAddress.indexOf("\\\\") === 0;
      if (!result.demo && !hasFullPath) {
        message += "（未取得完整路径，链接按当前工作簿目录相对定位，跨目录可能打不开）";
      }
      showFeedback(message, "success");
    });
  }

  // ------------------------------------------------------------------ 本地文件
  /** 从 <input type=file> 的 value 或 File.path 里取真实路径；浏览器只给 fakepath 时返回空串。 */
  function normalizeLocalPath(raw) {
    var text = String(raw || "").trim();
    if (!text) {
      return "";
    }
    if (text.toLowerCase().indexOf("fakepath") >= 0) {
      return "";
    }
    if (/^[A-Za-z]:[\\/]/.test(text) || text.indexOf("\\\\") === 0 || text.charAt(0) === "/") {
      return text;
    }
    return "";
  }

  function isWordFileName(name) {
    return /\.(docx|docm|doc|dotx|dotm|wps)$/i.test(String(name || ""));
  }

  /** 登记为 Word 文档目标：不解析书签/分表，插入时直接链接到文档本身。 */
  function registerWordFile(name, fullPath) {
    var key = "word:" + String(fullPath || name).toLowerCase();
    state.fileBooks[key] = {
      key: key,
      kind: "word",
      name: name,
      fullPath: fullPath || "",
      active: false
    };
    refreshBooks(key);
    var note = fullPath ? "（直接链接到文档本身）" : "（未取得完整路径，将按文件名链接）";
    showFeedback("已添加 Word 文档：" + name + note, "success");
  }

  function registerFileBook(name, fullPath, meta) {
    var key = "file:" + String(fullPath || name).toLowerCase();
    var book = {
      key: key,
      kind: "file",
      name: name,
      fullPath: fullPath || "",
      active: false,
      meta: meta
    };
    state.fileBooks[book.key] = book;
    refreshBooks(key);
    showFeedback("已读取本地工作簿：" + name + "（" + meta.sheets.length + " 个工作表）", "success");
  }

  /** 使用 WPS 原生对话框选中的文件：已有完整路径，直接通过 FileSystem 读取并解析。 */
  function loadPickedFile(picked) {
    if (isWordFileName(picked.name)) {
      registerWordFile(picked.name, picked.path);
      return;
    }
    if (!window.XLSX) {
      showFeedback("缺少本地解析库 libs/xlsx.full.min.js，请重新安装加载项", "error");
      return;
    }
    if (!/\.(xlsx|xlsm|xls)$/i.test(picked.name)) {
      showFeedback("仅支持 Excel 工作簿（.xlsx / .xlsm / .xls）或 Word 文档（.docx / .doc）；.et 请先在 WPS 中打开后再从工作簿列表选择", "error");
      return;
    }
    showFeedback("正在读取 " + picked.name + " …", "info");
    try {
      var bytes = state.backend.readLocalFile(picked.path);
      var meta = Core.parseXlsxMeta(window.XLSX, bytes);
      registerFileBook(picked.name, picked.path, meta);
    } catch (err) {
      showFeedback("无法读取 " + picked.name + "：" + errorText(err) + "。", "error");
    }
  }

  function handleFile(file, rawPath) {
    // 老内核下 fileInput.value 可能是完整路径；Chromium 只给 C:\fakepath\...
    var fullPath = normalizeLocalPath(rawPath) || normalizeLocalPath(file.path) || "";
    if (isWordFileName(file.name)) {
      registerWordFile(file.name, fullPath);
      return;
    }
    if (!window.XLSX) {
      showFeedback("缺少本地解析库 libs/xlsx.full.min.js，请重新安装加载项", "error");
      return;
    }
    if (!/\.(xlsx|xlsm|xls)$/i.test(file.name)) {
      showFeedback("仅支持 Excel 工作簿（.xlsx / .xlsm / .xls）或 Word 文档（.docx / .doc）；.et 请先在 WPS 中打开后再从工作簿列表选择", "error");
      return;
    }
    showFeedback("正在读取 " + file.name + " …", "info");
    var reader = new FileReader();
    reader.onload = function (event) {
      try {
        var meta = Core.parseXlsxMeta(window.XLSX, new Uint8Array(event.target.result));
        registerFileBook(file.name, fullPath, meta);
      } catch (err) {
        showFeedback(
          "无法读取 " +
            file.name +
            "：" +
            errorText(err) +
            "。请在 WPS 中打开该文件，或确认文件未加密/损坏。",
          "error"
        );
      }
    };
    reader.onerror = function () {
      showFeedback("读取文件失败：" + file.name, "error");
    };
    reader.readAsArrayBuffer(file);
  }

  // ------------------------------------------------------------------ 事件与启动
  function handleRefresh() {
    if (!state.backend) {
      return;
    }
    refreshBooks(state.currentBookKey);
    refreshCurrentCell(true);
    showFeedback("已刷新工作簿/文档列表与当前对象", "info");
  }

  function bindEvents() {
    $("btnRefresh").addEventListener("click", handleRefresh);

    $("bookSelect").addEventListener("change", function () {
      state.currentBookKey = this.value;
      loadCurrentBook();
    });
    $("sheetSelect").addEventListener("change", function () {
      updateSheetMeta();
      updateInsertButton();
    });

    $("btnBrowse").addEventListener("click", function () {
      if (state.backend && typeof state.backend.pickLocalFile === "function") {
        var picked = null;
        try {
          picked = state.backend.pickLocalFile();
        } catch (e) {
          showFeedback("打开文件选择框失败：" + errorText(e), "error");
          return;
        }
        if (picked && picked.path) {
          loadPickedFile(picked);
          return;
        }
        if (picked && picked.supported) {
          showFeedback("已取消选择", "info");
          return;
        }
      }
      $("fileInput").click();
    });
    $("fileInput").addEventListener("change", function () {
      var file = this.files && this.files[0];
      var rawPath = this.value;
      this.value = "";
      if (file) {
        handleFile(file, rawPath);
      }
    });

    $("btnInsert").addEventListener("click", handleInsert);

    window.addEventListener("focus", function () {
      refreshCurrentCell();
    });
    document.addEventListener("visibilitychange", function () {
      if (!document.hidden && state.backend) {
        state.pollDelay = POLL_MIN_DELAY;
        refreshCurrentCell();
      }
    });
  }

  // 轮询间隔：正常 400ms 快速响应；如果单次读取耗时偏大（老机器/远程桌面），
  // 自动放缓到最多 1.5s，避免频繁跨进程调用拖慢 WPS 本身。
  var POLL_MIN_DELAY = 400;
  var POLL_SLOW_THRESHOLD = 120;
  var POLL_MAX_DELAY = 1500;

  function schedulePoll(delay) {
    if (state.pollTimer) {
      clearTimeout(state.pollTimer);
    }
    state.pollTimer = setTimeout(function () {
      if (document.hidden) {
        schedulePoll(700);
        return;
      }
      if (state.busy) {
        schedulePoll(POLL_MIN_DELAY);
        return;
      }
      var started = Date.now();
      refreshCurrentCell();
      var cost = Date.now() - started;
      var next = state.pollDelay || POLL_MIN_DELAY;
      if (cost > POLL_SLOW_THRESHOLD) {
        next = Math.min(POLL_MAX_DELAY, next + 300);
      } else {
        next = Math.max(POLL_MIN_DELAY, next - 100);
      }
      state.pollDelay = next;
      schedulePoll(next);
    }, delay);
  }

  function start() {
    refreshBooks(state.currentBookKey);
    refreshCurrentCell(true);
    schedulePoll(POLL_MIN_DELAY);
  }

  function detectBackend(attempt) {
    if (Adapter.getEtApp()) {
      state.backend = Adapter.createWpsBackend();
      $("connBadge").textContent = "已连接 WPS";
      $("connBadge").className = "badge ok";
      start();
      return;
    }
    if (attempt < 12) {
      // 个别 WPS 版本在页面加载完成后才注入 Application，稍等再探测
      $("connBadge").textContent = "正在连接…";
      setTimeout(function () {
        detectBackend(attempt + 1);
      }, 150);
      return;
    }
    state.backend = Adapter.createDemoBackend();
    $("envBanner").classList.remove("hidden");
    $("connBadge").textContent = "演示模式";
    $("connBadge").className = "badge demo";
    start();
  }

  function init() {
    bindEvents();
    updateInsertButton();
    detectBackend(0);
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", init);
  } else {
    init();
  }
})();
