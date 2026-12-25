/*!
 * WPS 超链接书签 - WPS 文字（Word）任务窗格交互逻辑
 *
 * 流程：检测 WPS 文字环境 → 加载已打开文档/工作簿 → 选择书签/工作表 → 读取当前选区文字 →
 * 在光标/选区处插入超链接。
 * 显示文本优先取选中的文字；未选中文字时默认显示 “文档名/书签名”（如 B表/书签1），
 * 链接 Excel 分表时显示 “工作簿/工作表” 并固定定位到该表 A1。
 * 未检测到 WPS 接口时自动进入演示模式（只模拟写入，方便浏览器预览界面）。
 */
(function () {
  "use strict";

  var Core = window.WordLinkerCore;
  var Adapter = window.WordLinkerAdapter;

  if (!Core || !Adapter) {
    return;
  }

  var state = {
    backend: null,
    docs: [],
    fileDocs: {},
    currentDocKey: "",
    bookmarks: [],
    sheets: [],
    selection: { text: "", collapsed: true },
    busy: false,
    pollTimer: null,
    pollDelay: 0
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
  function currentDoc() {
    for (var i = 0; i < state.docs.length; i++) {
      if (state.docs[i].key === state.currentDocKey) {
        return state.docs[i];
      }
    }
    return null;
  }

  function currentBookmark() {
    var select = $("bookmarkSelect");
    if (select.selectedIndex < 0 || !select.value) {
      return "";
    }
    return select.value;
  }

  function isBookDoc(doc) {
    return !!doc && (doc.kind === "book" || doc.kind === "filebook");
  }

  function makeDocLabel(doc, seen) {
    var label = doc.name;
    if (doc.kind === "book" || doc.kind === "filebook") {
      label = "[表格] " + doc.name;
    } else if (doc.kind === "file") {
      label = "[文件] " + doc.name;
    }
    if (doc.active) {
      label += "（当前）";
    }
    if (seen[label]) {
      label +=
        " · " +
        (doc.kind === "file" || doc.kind === "filebook" ? "本地" : doc.fullPath || "");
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

  // ------------------------------------------------------------------ 文档与书签
  function refreshDocs(preferKey) {
    var openDocs = [];
    try {
      openDocs = state.backend ? state.backend.listDocs() || [] : [];
    } catch (e) {
      showFeedback("读取已打开的文档失败：" + errorText(e), "error");
    }

    var docs = openDocs.slice();
    // 已打开的 Excel 工作簿也放进目标列表：文字里可直接链接到指定分表 A1
    try {
      if (state.backend && typeof state.backend.listBooks === "function") {
        var openBooks = state.backend.listBooks() || [];
        var knownKeys = {};
        docs.forEach(function (doc) {
          knownKeys[doc.key] = true;
        });
        openBooks.forEach(function (book) {
          if (!knownKeys[book.key]) {
            docs.push(book);
          }
        });
      }
    } catch (eBook) {
      // 文字宿主拿不到 WPS 表格对象时忽略，仍可用“浏览…”选择本地工作簿
    }
    Object.keys(state.fileDocs).forEach(function (key) {
      docs.push(state.fileDocs[key]);
    });
    state.docs = docs;

    var select = $("docSelect");
    select.innerHTML = "";
    if (!docs.length) {
      addEmptyOption(select, "（未检测到已打开的文档）");
      state.currentDocKey = "";
      loadCurrentDoc();
      return;
    }

    var seen = {};
    docs.forEach(function (doc) {
      var option = document.createElement("option");
      option.value = doc.key;
      option.textContent = makeDocLabel(doc, seen);
      select.appendChild(option);
    });

    var targetKey = preferKey || state.currentDocKey;
    var exists =
      docs.filter(function (d) {
        return d.key === targetKey;
      }).length > 0;
    if (!exists) {
      var active = docs.filter(function (d) {
        return d.active;
      })[0];
      targetKey = active ? active.key : docs[0].key;
    }
    state.currentDocKey = targetKey;
    select.value = targetKey;
    loadCurrentDoc();
  }

  function loadCurrentDoc() {
    var doc = currentDoc();
    var bookmarkSelect = $("bookmarkSelect");
    var labelEl = $("bookmarkLabel");
    state.bookmarks = [];
    state.sheets = [];
    $("bookmarkMeta").textContent = "";

    if (!doc) {
      if (labelEl) {
        labelEl.textContent = "书签";
      }
      addEmptyOption(bookmarkSelect, "（无目标文档）");
      updateInsertButton();
      return;
    }

    if (isBookDoc(doc)) {
      // Excel 工作簿：第二级改为选择工作表，固定链接到该表 A1
      if (labelEl) {
        labelEl.textContent = "工作表";
      }
      var sheets = [];
      if (doc.kind === "filebook") {
        sheets = doc.sheets || [];
      } else {
        try {
          if (state.backend && typeof state.backend.loadSheets === "function") {
            sheets = state.backend.loadSheets(doc) || [];
          }
        } catch (e) {
          sheets = [];
          showFeedback("读取工作表失败：" + errorText(e) + "；仍可直接链接到工作簿本身", "info");
        }
      }
      state.sheets = sheets;
      bookmarkSelect.innerHTML = "";
      sheets.forEach(function (name) {
        var option = document.createElement("option");
        option.value = name;
        option.textContent = name;
        bookmarkSelect.appendChild(option);
      });
      var workbookOnly = document.createElement("option");
      workbookOnly.value = "";
      workbookOnly.textContent = "（仅链接到工作簿，不定位工作表）";
      bookmarkSelect.appendChild(workbookOnly);
      if (sheets.length) {
        bookmarkSelect.selectedIndex = 0;
        $("bookmarkMeta").textContent = "共 " + sheets.length + " 个工作表";
      } else {
        bookmarkSelect.value = "";
        $("bookmarkMeta").textContent = "无工作表";
      }
      updateInsertButton();
      return;
    }

    if (labelEl) {
      labelEl.textContent = "书签";
    }

    // 书签只作为可选项：读取失败或文档没有书签时，仍可直接链接到文档本身
    var bookmarks = [];
    try {
      bookmarks = doc.kind === "file" ? doc.bookmarks || [] : state.backend.loadBookmarks(doc) || [];
    } catch (e) {
      bookmarks = [];
      showFeedback("读取书签失败：" + errorText(e) + "；仍可直接链接到文档本身", "info");
    }

    state.bookmarks = bookmarks;
    bookmarkSelect.innerHTML = "";
    bookmarks.forEach(function (name) {
      var option = document.createElement("option");
      option.value = name;
      option.textContent = name;
      bookmarkSelect.appendChild(option);
    });
    // 始终保留“仅链接到文档”选项：Word 文档可以没有书签，直接链接文档本身即可
    var docOnly = document.createElement("option");
    docOnly.value = "";
    docOnly.textContent = "（仅链接到文档，不定位书签）";
    bookmarkSelect.appendChild(docOnly);

    if (bookmarks.length) {
      bookmarkSelect.selectedIndex = 0;
      $("bookmarkMeta").textContent = "共 " + bookmarks.length + " 个";
    } else {
      bookmarkSelect.value = "";
      $("bookmarkMeta").textContent = "无书签";
    }
    updateInsertButton();
  }

  // ------------------------------------------------------------------ 构建书签
  function buildSpec() {
    var doc = currentDoc();
    if (!doc) {
      throw new Error("请先选择目标文档或工作簿（可点『浏览…』选择本地 Word 文档 / Excel 工作簿）");
    }
    var bookmark = currentBookmark();
    // 优先用选中文字作为显示文本；未选中时默认 “文档名/书签名”，如 B表/书签1
    var content = state.selection.text.trim();

    // 目标为 Excel 工作簿：选分表时链接到该表 A1；选“仅链接到工作簿”时只写文件路径
    if (isBookDoc(doc)) {
      if (!bookmark) {
        return {
          docName: doc.name,
          docPath: doc.fullPath || "",
          targetKind: "file",
          target: "",
          displayText: content || doc.name,
          options: { absolutePath: true }
        };
      }
      return {
        docName: doc.name,
        docPath: doc.fullPath || "",
        targetKind: "sheet",
        sheet: bookmark,
        target: "A1",
        displayText: content || Core.stripExtension(doc.name) + "/" + bookmark,
        options: { absolutePath: true }
      };
    }

    // 没有书签或选择了“仅链接到文档”：直接链接到文档本身，不读取/校验书签
    if (!bookmark) {
      return {
        docName: doc.name,
        docPath: doc.fullPath || "",
        targetKind: "file",
        target: "",
        displayText: content || doc.name,
        options: { absolutePath: true }
      };
    }

    var displayText = content || Core.stripExtension(doc.name) + "/" + bookmark;
    return {
      docName: doc.name,
      docPath: doc.fullPath || "",
      target: bookmark,
      targetKind: "bookmark",
      displayText: displayText,
      options: { absolutePath: true }
    };
  }

  function updateInsertButton() {
    var ready = true;
    try {
      Core.prepareWordLink(buildSpec());
    } catch (e) {
      ready = false;
    }
    $("btnInsert").disabled = state.busy || !ready;
  }

  // ------------------------------------------------------------------ 当前选区
  /**
   * 读取当前选区文字并更新 state。
   * @returns {boolean} 与上次相比是否有变化
   */
  function readSelection() {
    var info = { text: "", collapsed: true };
    try {
      if (state.backend && typeof state.backend.selectionInfo === "function") {
        var got = state.backend.selectionInfo();
        if (got) {
          info = {
            text: got.text === undefined || got.text === null ? "" : String(got.text),
            collapsed: !!got.collapsed
          };
        }
      }
    } catch (e) {
      info = { text: "", collapsed: true };
    }
    var prev = state.selection;
    var changed = !prev || prev.text !== info.text || prev.collapsed !== info.collapsed;
    state.selection = info;
    return changed;
  }

  function refreshSelection(force) {
    var changed = readSelection();
    if (!changed && !force) {
      return state.selection.text;
    }
    var stateEl = $("selectionState");
    var content = state.selection.text.trim();
    var stateText = content ? "已选中 " + content.length + " 个字符" : "光标位置";
    if (stateEl.textContent !== stateText) {
      stateEl.textContent = stateText;
    }

    var textEl = $("selectionText");
    var shown = content || "（未选中文字）";
    if (textEl.textContent !== shown) {
      textEl.textContent = shown;
    }
    textEl.title = state.selection.text || "";

    updateInsertButton();
    return state.selection.text;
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
        refreshSelection(true);
      }
    }, 40);
  }

  function handleInsert() {
    readSelection();
    var link;
    try {
      link = Core.prepareWordLink(buildSpec());
    } catch (e) {
      showFeedback(errorText(e), "error");
      return;
    }
    withBusy(function () {
      var result = state.backend.insert(link);
      var display = result.displayText || link.displayText;
      var linkText = result.linkText || result.address || "";
      var message =
        "已插入到" +
        (result.position || "当前位置") +
        "（超链接）：" +
        linkText +
        "，显示文本：" +
        display;
      if (result.demo) {
        message += "（演示模式，未真正写入）";
      }
      var hasFullPath =
        /^[A-Za-z]:[\\/]/.test(linkText) ||
        linkText.indexOf("\\\\") === 0 ||
        linkText.charAt(0) === "#";
      if (!result.demo && !hasFullPath) {
        message += "（未取得完整路径，链接按当前文档目录相对定位，跨目录可能打不开）";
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

  function isLegacyWordFile(name) {
    return /\.(doc|wps)$/i.test(String(name || ""));
  }

  function isWordFile(name) {
    return /\.(docx|docm|dotx|dotm|doc|wps)$/i.test(String(name || ""));
  }

  function isExcelFile(name) {
    return /\.(xlsx|xlsm|xlsb|xls|et|ett)$/i.test(String(name || ""));
  }

  function isLegacyExcelFile(name) {
    return /\.(xls|xlsb|et|ett)$/i.test(String(name || ""));
  }

  /** 解析本地 xlsx 的工作表名称；旧格式或解析失败时返回空数组（仍可链接到工作簿本身）。 */
  function readBookSheets(name, bytes) {
    if (isLegacyExcelFile(name) || !window.pako) {
      return [];
    }
    try {
      return Core.parseXlsxSheets(window.pako, bytes) || [];
    } catch (e) {
      return [];
    }
  }

  function registerFileBook(name, fullPath, sheets) {
    var key = "filebook:" + String(fullPath || name).toLowerCase();
    var list = sheets || [];
    var book = {
      key: key,
      kind: "filebook",
      name: name,
      fullPath: fullPath || "",
      active: false,
      sheets: list
    };
    state.fileDocs[book.key] = book;
    refreshDocs(key);
    var note;
    if (list.length) {
      note = "（" + list.length + " 个工作表）";
    } else if (!fullPath) {
      note = "（未取得完整路径，将按文件名链接）";
    } else if (isLegacyExcelFile(name)) {
      note = "（旧格式无法读取工作表，将直接链接到工作簿本身）";
    } else {
      note = "（直接链接到工作簿本身）";
    }
    showFeedback("已添加本地工作簿：" + name + note, "success");
  }

  function registerFileDoc(name, fullPath, bookmarks) {
    var key = "file:" + String(fullPath || name).toLowerCase();
    var list = bookmarks || [];
    var doc = {
      key: key,
      kind: "file",
      name: name,
      fullPath: fullPath || "",
      active: false,
      bookmarks: list
    };
    state.fileDocs[doc.key] = doc;
    refreshDocs(key);
    var note = list.length
      ? "（" + list.length + " 个书签）"
      : fullPath
        ? "（直接链接到文档本身）"
        : "（未取得完整路径，将按文件名链接）";
    showFeedback("已添加本地文档：" + name + note, "success");
  }

  /** 使用 WPS 原生对话框选中的文件：已有完整路径，直接通过 FileSystem 读取并解析书签。 */
  function loadPickedFile(picked) {
    if (isExcelFile(picked.name)) {
      if (isLegacyExcelFile(picked.name) || !window.pako) {
        registerFileBook(picked.name, picked.path, []);
        return;
      }
      showFeedback("正在读取 " + picked.name + " …", "info");
      try {
        var bookBytes = state.backend.readLocalFile(picked.path);
        registerFileBook(picked.name, picked.path, readBookSheets(picked.name, bookBytes));
      } catch (err) {
        registerFileBook(picked.name, picked.path, []);
      }
      return;
    }
    if (!isWordFile(picked.name)) {
      showFeedback(
        "仅支持 Word 文档（.docx / .doc）或 Excel 工作簿（.xlsx / .xls）；其它格式请先在 WPS 中打开后再从列表选择",
        "error"
      );
      return;
    }
    // .doc / .wps 无法解析书签，直接作为“链接到文档本身”的目标
    if (isLegacyWordFile(picked.name)) {
      registerFileDoc(picked.name, picked.path, []);
      return;
    }
    if (!Core || !window.pako) {
      showFeedback("缺少文档解析库 libs/pako.min.js，请重新安装加载项", "error");
      return;
    }
    showFeedback("正在读取 " + picked.name + " …", "info");
    try {
      var bytes = state.backend.readLocalFile(picked.path);
      var bookmarks = Core.parseDocxBookmarks(window.pako, bytes);
      registerFileDoc(picked.name, picked.path, bookmarks);
    } catch (err) {
      // 解析失败（加密/损坏等）也允许直接链接到文档本身
      registerFileDoc(picked.name, picked.path, []);
    }
  }

  function handleFile(file, rawPath) {
    // 老内核下 fileInput.value 可能是完整路径；Chromium 只给 C:\fakepath\...
    var fullPath = normalizeLocalPath(rawPath) || normalizeLocalPath(file.path) || "";
    if (isExcelFile(file.name)) {
      if (isLegacyExcelFile(file.name) || !window.pako) {
        registerFileBook(file.name, fullPath, []);
        return;
      }
      showFeedback("正在读取 " + file.name + " …", "info");
      var bookReader = new FileReader();
      bookReader.onload = function (event) {
        var bookSheets = readBookSheets(file.name, new Uint8Array(event.target.result));
        registerFileBook(file.name, fullPath, bookSheets);
      };
      bookReader.onerror = function () {
        showFeedback("读取文件失败：" + file.name, "error");
      };
      bookReader.readAsArrayBuffer(file);
      return;
    }
    if (!isWordFile(file.name)) {
      showFeedback(
        "仅支持 Word 文档（.docx / .doc）或 Excel 工作簿（.xlsx / .xls）；其它格式请先在 WPS 中打开后再从列表选择",
        "error"
      );
      return;
    }
    if (isLegacyWordFile(file.name)) {
      registerFileDoc(file.name, fullPath, []);
      return;
    }
    if (!Core || !window.pako) {
      showFeedback("缺少文档解析库 libs/pako.min.js，请重新安装加载项", "error");
      return;
    }
    showFeedback("正在读取 " + file.name + " …", "info");
    var reader = new FileReader();
    reader.onload = function (event) {
      try {
        var bookmarks = Core.parseDocxBookmarks(window.pako, new Uint8Array(event.target.result));
        registerFileDoc(file.name, fullPath, bookmarks);
      } catch (err) {
        // 解析书签失败不影响使用：登记为空书签，直接链接到文档本身
        registerFileDoc(file.name, fullPath, []);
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
    refreshDocs(state.currentDocKey);
    refreshSelection(true);
    showFeedback("已刷新目标列表与当前选区", "info");
  }

  function bindEvents() {
    $("btnRefresh").addEventListener("click", handleRefresh);

    $("docSelect").addEventListener("change", function () {
      state.currentDocKey = this.value;
      loadCurrentDoc();
    });
    $("bookmarkSelect").addEventListener("change", function () {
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
      refreshSelection();
    });
    document.addEventListener("visibilitychange", function () {
      if (!document.hidden && state.backend) {
        state.pollDelay = POLL_MIN_DELAY;
        refreshSelection();
      }
    });
  }

  // 轮询间隔：正常 400ms 快速响应；如果单次读取耗时偏大，自动放缓到最多 1.5s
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
      refreshSelection();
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
    refreshDocs(state.currentDocKey);
    refreshSelection(true);
    schedulePoll(POLL_MIN_DELAY);
  }

  function detectBackend(attempt) {
    if (Adapter.getWordApp()) {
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
