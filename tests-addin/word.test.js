"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");

const Pako = require("../addin/libs/pako.min.js");
const Core = require("../addin/js/word-core.js");
const Adapter = require("../addin/js/word-adapter.js");

const FIXTURE_DOCX = path.join(__dirname, "fixtures", "B表.docx");

// ------------------------------------------------------------------ 测试辅助
function makeRange(text) {
  const range = {
    Text: text || "",
    Start: 10,
    End: 10 + (text || "").length,
    inserted: "",
    deleted: false,
    InsertAfter(value) {
      this.inserted += String(value);
      this.Text += String(value);
      this.End = this.Start + this.Text.length;
    },
    Delete() {
      this.deleted = true;
      this.Text = "";
    }
  };
  return range;
}

function makeActiveDoc(options) {
  return makeDoc(Object.assign({ name: "A表.docx", fullPath: "D:\\资料\\A表.docx" }, options || {}));
}

function makeDoc(options) {
  const opts = options || {};
  const names = opts.bookmarks || [];
  const addCalls = [];
  const doc = {
    Name: opts.name || "B表.docx",
    FullName: opts.fullPath === undefined ? "D:\\资料\\B表.docx" : opts.fullPath,
    addCalls,
    Bookmarks: {
      Count: names.length,
      Item(i) {
        return { Name: names[i - 1] };
      }
    },
    Hyperlinks: {
      Add(anchor, address, subAddress, screenTip, text) {
        addCalls.push({ anchor, address, subAddress, screenTip, text });
        if (typeof opts.onAdd === "function") {
          opts.onAdd(anchor, address, subAddress, screenTip, text, addCalls.length);
        }
      }
    }
  };
  return doc;
}

function makeWordApp(options) {
  const opts = options || {};
  const docs = opts.docs || [];
  const selectionRange = opts.range || makeRange(opts.selectionText || "");
  const selection = opts.selection || {
    Range: selectionRange,
    Text: selectionRange.Text,
    Hyperlinks: opts.selectionHyperlinks
  };
  const app = {
    Name: opts.appName || "WPS Writer",
    Documents: {
      Count: docs.length,
      Item(i) {
        return docs[i - 1];
      }
    },
    ActiveDocument: opts.activeDocument === undefined ? docs[0] || null : opts.activeDocument,
    Selection: selection,
    ranges: [],
    Range(start, end) {
      const range = makeRange(selectionRange.Text.slice(start - selectionRange.Start, end - selectionRange.Start));
      range.Start = start;
      range.End = end;
      app.ranges.push(range);
      return range;
    }
  };
  return app;
}

function withWordApp(app, fn) {
  const prev = globalThis.window;
  const prevWps = globalThis.wps;
  globalThis.window = { Application: app };
  delete globalThis.wps;
  try {
    return fn();
  } finally {
    if (prev === undefined) {
      delete globalThis.window;
    } else {
      globalThis.window = prev;
    }
    if (prevWps === undefined) {
      delete globalThis.wps;
    } else {
      globalThis.wps = prevWps;
    }
  }
}

/** 伪造 WPS FileDialog：可记录 InitialFileName，并模拟选中/取消。 */
function makeFileDialog(selectedPath) {
  return {
    Filters: { Clear() {}, Add() {} },
    Show() {
      return selectedPath ? -1 : 0;
    },
    SelectedItems: selectedPath
      ? {
          Count: 1,
          Item() {
            return selectedPath;
          }
        }
      : { Count: 0, Item() {} }
  };
}

function wordLink(overrides) {
  return Core.prepareWordLink(
    Object.assign(
      {
        docName: "B表.docx",
        docPath: "D:\\资料\\B表.docx",
        target: "小结",
        displayText: "",
        options: { absolutePath: true }
      },
      overrides || {}
    )
  );
}

// ------------------------------------------------------------------ 核心纯函数
test("prepareWordLink 生成完整路径 + 书签，默认显示 文档名/书签名", () => {
  const link = wordLink();
  assert.equal(link.address, "D:\\资料\\B表.docx");
  assert.equal(link.subAddress, "小结");
  assert.equal(link.linkText, "D:\\资料\\B表.docx#小结");
  assert.equal(link.displayText, "B表/小结");
});

test("prepareWordLink 无完整路径时退回文件名，并保留自定义显示文本", () => {
  const link = wordLink({ docPath: "", displayText: "查看明细" });
  assert.equal(link.address, "B表.docx");
  assert.equal(link.linkText, "B表.docx#小结");
  assert.equal(link.displayText, "查看明细");
});

test("prepareWordLink 同文档链接地址为空，链接文本为 #书签名", () => {
  const link = wordLink({ options: { absolutePath: true, internal: true } });
  assert.equal(link.address, "");
  assert.equal(link.linkText, "#小结");
});

test("normalizeBookmark 去空白并拒绝空值与非法字符", () => {
  assert.equal(Core.normalizeBookmark("  小结  "), "小结");
  assert.throws(() => Core.normalizeBookmark("   "), /书签不能为空/);
  assert.throws(() => Core.normalizeBookmark("a#b"), /非法字符/);
});

test("stripExtension 处理 Windows 路径与中文文件名", () => {
  assert.equal(Core.stripExtension("D:\\资料\\B表.docx"), "D:\\资料\\B表");
  assert.equal(Core.stripExtension("B表.docx"), "B表");
  assert.equal(Core.stripExtension("无扩展名"), "无扩展名");
});

test("parseDocxBookmarks 从 docx 读取用户书签并跳过隐藏书签", () => {
  const bytes = fs.readFileSync(FIXTURE_DOCX);
  assert.deepEqual(Core.parseDocxBookmarks(Pako, bytes), ["封面", "小结", "Chapter_1"]);
});

test("parseDocxBookmarks 接受 ArrayBuffer 输入", () => {
  const bytes = fs.readFileSync(FIXTURE_DOCX);
  const buffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
  assert.deepEqual(Core.parseDocxBookmarks(Pako, buffer), ["封面", "小结", "Chapter_1"]);
});

test("parseDocxBookmarks 对非 zip 文件给出明确错误", () => {
  assert.throws(
    () => Core.parseDocxBookmarks(Pako, new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8])),
    /不是有效的 docx 文件/
  );
});

// ------------------------------------------------------------------ 适配层
test("listDocs 列出已打开文档并标记当前文档", () => {
  const docA = makeDoc({ name: "A表.docx", fullPath: "D:\\资料\\A表.docx" });
  const docB = makeDoc({ name: "B表.docx", fullPath: "D:\\资料\\B表.docx" });
  const app = makeWordApp({ docs: [docA, docB], activeDocument: docA });
  const result = withWordApp(app, () => Adapter.createWpsBackend().listDocs());
  assert.equal(result.length, 2);
  assert.equal(result[0].active, true);
  assert.equal(result[1].active, false);
  assert.equal(result[1].fullPath, "D:\\资料\\B表.docx");
  assert.equal(result[1].key, "open:d:\\资料\\b表.docx");
});

test("loadBookmarks 读取书签并跳过 _GoBack 与重复项", () => {
  const doc = makeDoc({ bookmarks: ["封面", "_GoBack", "小结", "封面", "Chapter_1"] });
  const app = makeWordApp({ docs: [doc] });
  const result = withWordApp(app, () => Adapter.createWpsBackend().loadBookmarks({ name: "B表.docx", fullPath: "D:\\资料\\B表.docx" }));
  assert.deepEqual(result, ["封面", "小结", "Chapter_1"]);
});

test("loadBookmarks 找不到文档时抛出可读错误", () => {
  const app = makeWordApp({ docs: [makeDoc()] });
  assert.throws(
    () => withWordApp(app, () => Adapter.createWpsBackend().loadBookmarks({ name: "不存在.docx", fullPath: "D:\\不存在.docx" })),
    /未找到已打开的文档/
  );
});

test("selectionInfo 清理段落标记并判断光标位置", () => {
  const doc = makeDoc();
  const app1 = makeWordApp({ docs: [doc], selectionText: "查看明细\r" });
  const info1 = withWordApp(app1, () => Adapter.createWpsBackend().selectionInfo());
  assert.deepEqual(info1, { text: "查看明细", collapsed: false });

  const app2 = makeWordApp({ docs: [doc], selectionText: "" });
  const info2 = withWordApp(app2, () => Adapter.createWpsBackend().selectionInfo());
  assert.deepEqual(info2, { text: "", collapsed: true });
});

test("insert 在选中文字处插入指向目标书签的超链接", () => {
  const doc = makeActiveDoc();
  const app = makeWordApp({ docs: [doc], selectionText: "查看明细" });
  const result = withWordApp(app, () => Adapter.createWpsBackend().insert(wordLink()));
  assert.equal(result.method, "hyperlink");
  assert.equal(result.address, "D:\\资料\\B表.docx");
  assert.equal(result.subAddress, "小结");
  assert.equal(result.linkText, "D:\\资料\\B表.docx#小结");
  assert.equal(result.displayText, "查看明细");
  assert.equal(result.position, "选区");
  assert.equal(doc.addCalls.length, 1);
  const call = doc.addCalls[0];
  assert.equal(call.address, "D:\\资料\\B表.docx");
  assert.equal(call.subAddress, "小结");
  assert.equal(call.screenTip, "");
  assert.equal(call.text, "查看明细");
});

test("insert 未选中文字时使用默认显示文本 文档名/书签名", () => {
  const doc = makeActiveDoc();
  const app = makeWordApp({ docs: [doc], selectionText: "" });
  const result = withWordApp(app, () => Adapter.createWpsBackend().insert(wordLink()));
  assert.equal(result.displayText, "B表/小结");
  assert.equal(result.position, "光标处");
  assert.equal(doc.addCalls[0].text, "B表/小结");
});

test("insert 目标为当前文档时优先写文档内链接（Address 为空）", () => {
  const doc = makeDoc({ name: "A表.docx", fullPath: "D:\\资料\\A表.docx" });
  const app = makeWordApp({ docs: [doc], selectionText: "看这里" });
  const result = withWordApp(app, () =>
    Adapter.createWpsBackend().insert(
      wordLink({ docName: "A表.docx", docPath: "D:\\资料\\A表.docx", target: "小结", displayText: "看这里" })
    )
  );
  assert.equal(result.address, "");
  assert.equal(result.linkText, "#小结");
  assert.equal(doc.addCalls[0].address, "");
  assert.equal(doc.addCalls[0].subAddress, "小结");
});

test("insert 文档内链接失败时回退到完整路径", () => {
  const doc = makeDoc({
    name: "A表.docx",
    fullPath: "D:\\资料\\A表.docx",
    onAdd(anchor, address) {
      if (address === "") {
        throw new Error("空地址不支持");
      }
    }
  });
  const app = makeWordApp({ docs: [doc], selectionText: "看这里" });
  const result = withWordApp(app, () =>
    Adapter.createWpsBackend().insert(
      wordLink({ docName: "A表.docx", docPath: "D:\\资料\\A表.docx", target: "小结", displayText: "看这里" })
    )
  );
  assert.equal(result.address, "D:\\资料\\A表.docx");
  assert.equal(result.linkText, "D:\\资料\\A表.docx#小结");
  const last = doc.addCalls[doc.addCalls.length - 1];
  assert.equal(last.address, "D:\\资料\\A表.docx");
  assert.equal(last.subAddress, "小结");
});

test("insert 在文档 Hyperlinks.Add 失败时回退到选区 Hyperlinks.Add", () => {
  const doc = makeActiveDoc({
    onAdd() {
      throw new Error("文档不支持");
    }
  });
  const calls = [];
  const selHyperlinks = {
    Add(anchor, address, subAddress, screenTip, text) {
      calls.push({ address, subAddress, text });
    }
  };
  const app = makeWordApp({ docs: [doc], selectionText: "查看明细", selectionHyperlinks: selHyperlinks });
  const result = withWordApp(app, () => Adapter.createWpsBackend().insert(wordLink()));
  assert.equal(result.method, "hyperlink");
  assert.equal(calls.length, 1);
  assert.equal(calls[0].address, "D:\\资料\\B表.docx");
  assert.equal(calls[0].subAddress, "小结");
});

test("insert 在光标处 Hyperlinks.Add 不支持时先插入文字再转链接", () => {
  const doc = makeActiveDoc({
    onAdd(anchor, address, subAddress, screenTip, text) {
      // 第一次用光标 Range 调用失败，等文字插入后再调用成功
      if (anchor.inserted === "") {
        throw new Error("光标处不能直接生成超链接");
      }
    }
  });
  const app = makeWordApp({ docs: [doc], selectionText: "" });
  const result = withWordApp(app, () => Adapter.createWpsBackend().insert(wordLink()));
  assert.equal(result.method, "hyperlink");
  assert.equal(result.displayText, "B表/小结");
  const last = doc.addCalls[doc.addCalls.length - 1];
  assert.equal(last.anchor.inserted, "B表/小结");
  assert.equal(last.text, "B表/小结");
});

test("insert 所有写法都失败时抛出汇总错误", () => {
  const doc = makeActiveDoc({
    onAdd() {
      throw new Error("接口不可用");
    }
  });
  const app = makeWordApp({ docs: [doc], selectionText: "查看明细" });
  assert.throws(
    () => withWordApp(app, () => Adapter.createWpsBackend().insert(wordLink())),
    /超链接插入失败/
  );
});

test("pickLocalFile 通过 FileDialog 返回完整路径与文件名", () => {
  const app = makeWordApp({ docs: [] });
  app.FileDialog = () => ({
    Filters: { Clear() {}, Add() {} },
    Show() {
      return -1;
    },
    SelectedItems: {
      Count: 1,
      Item() {
        return "D:\\资料\\操作手册.docx";
      }
    }
  });
  const picked = withWordApp(app, () => Adapter.createWpsBackend().pickLocalFile());
  assert.deepEqual(picked, {
    supported: true,
    path: "D:\\资料\\操作手册.docx",
    name: "操作手册.docx"
  });
});

test("pickLocalFile 的文件对话框从当前文档所在目录开始", () => {
  const doc = makeActiveDoc({ fullPath: "D:\\program\\A表.docx" });
  const app = makeWordApp({ docs: [doc] });
  const dialog = makeFileDialog();
  app.FileDialog = () => dialog;
  withWordApp(app, () => Adapter.createWpsBackend().pickLocalFile());
  assert.equal(dialog.InitialFileName, "D:\\program\\");
});

test("pickLocalFile 在当前文档位于盘符根目录时保留根路径分隔符", () => {
  const doc = makeActiveDoc({ fullPath: "D:\\A表.docx" });
  const app = makeWordApp({ docs: [doc] });
  const dialog = makeFileDialog();
  app.FileDialog = () => dialog;
  withWordApp(app, () => Adapter.createWpsBackend().pickLocalFile());
  assert.equal(dialog.InitialFileName, "D:\\");
});

test("pickLocalFile 只有 Path 属性时也能取到当前目录", () => {
  const doc = { Name: "A表.docx", FullName: "", Path: "D:\\program" };
  const app = makeWordApp({ docs: [doc] });
  const dialog = makeFileDialog();
  app.FileDialog = () => dialog;
  withWordApp(app, () => Adapter.createWpsBackend().pickLocalFile());
  assert.equal(dialog.InitialFileName, "D:\\program\\");
});

test("pickLocalFile 拿不到当前文档路径时不设置初始目录", () => {
  const doc = { Name: "文档1", FullName: "" };
  const app = makeWordApp({ docs: [doc] });
  const dialog = makeFileDialog();
  app.FileDialog = () => dialog;
  withWordApp(app, () => Adapter.createWpsBackend().pickLocalFile());
  assert.equal(dialog.InitialFileName, undefined);
});

test("pickLocalFile 在 FileDialog 不可用时回退 GetOpenFilename", () => {
  const app = makeWordApp({ docs: [] });
  app.GetOpenFilename = () => "D:\\资料\\B表.docx";
  const picked = withWordApp(app, () => Adapter.createWpsBackend().pickLocalFile());
  assert.equal(picked.supported, true);
  assert.equal(picked.path, "D:\\资料\\B表.docx");
});

test("readLocalFile 将 FileSystem 二进制字符串转为字节数组", () => {
  const prevWps = globalThis.wps;
  globalThis.wps = {
    FileSystem: {
      readAsBinaryString(p) {
        assert.equal(p, "D:\\资料\\B表.docx");
        return String.fromCharCode(0x50, 0x4b, 0x03, 0x04);
      }
    }
  };
  try {
    const bytes = Adapter.createWpsBackend().readLocalFile("D:\\资料\\B表.docx");
    assert.deepEqual(Array.from(bytes), [0x50, 0x4b, 0x03, 0x04]);
  } finally {
    if (prevWps === undefined) {
      delete globalThis.wps;
    } else {
      globalThis.wps = prevWps;
    }
  }
});

test("readLocalFile 无 FileSystem 接口时抛出可读错误", () => {
  const prevWps = globalThis.wps;
  delete globalThis.wps;
  try {
    assert.throws(
      () => Adapter.createWpsBackend().readLocalFile("D:\\a.docx"),
      /不支持直接读取本地文件/
    );
  } finally {
    if (prevWps !== undefined) {
      globalThis.wps = prevWps;
    }
  }
});

test("演示后端返回示例文档与书签，insert 标记 demo", () => {
  const backend = Adapter.createDemoBackend();
  const docs = backend.listDocs();
  assert.equal(docs.length, 1);
  assert.equal(docs[0].name, "B表.docx");
  assert.deepEqual(backend.loadBookmarks(docs[0]), ["封面", "小结", "Chapter_1"]);
  const result = backend.insert(wordLink());
  assert.equal(result.method, "hyperlink");
  assert.equal(result.demo, true);
  assert.equal(result.displayText, "查看明细");
});

test("适配层兼容 Count/Name 为方法且 Selection 只挂在全局的情况", () => {
  const doc = {
    Name() {
      return "B表.docx";
    },
    FullName() {
      return "D:\\资料\\B表.docx";
    },
    Bookmarks: {
      Count() {
        return 1;
      },
      Item() {
        return {
          Name() {
            return "小结";
          }
        };
      }
    },
    Hyperlinks: { Add() {} }
  };
  const app = {
    Documents: {
      Count() {
        return 1;
      },
      Item() {
        return doc;
      }
    },
    ActiveDocument: doc
  };
  const prevWin = globalThis.window;
  const prevWps = globalThis.wps;
  globalThis.window = {
    Application: app,
    Selection: { Range: { Text: "选中文字", Start: 1 }, Text: "选中文字" }
  };
  delete globalThis.wps;
  try {
    const backend = Adapter.createWpsBackend();
    assert.equal(backend.listDocs()[0].name, "B表.docx");
    assert.equal(backend.listDocs()[0].fullPath, "D:\\资料\\B表.docx");
    assert.deepEqual(backend.loadBookmarks({ name: "B表.docx", fullPath: "D:\\资料\\B表.docx" }), ["小结"]);
    assert.equal(backend.selectionInfo().text, "选中文字");
    const result = backend.insert(wordLink());
    assert.equal(result.displayText, "选中文字");
    assert.equal(result.position, "选区");
  } finally {
    if (prevWin === undefined) {
      delete globalThis.window;
    } else {
      globalThis.window = prevWin;
    }
    if (prevWps === undefined) {
      delete globalThis.wps;
    } else {
      globalThis.wps = prevWps;
    }
  }
});

test("prepareWordLink 支持仅链接到文档本身（无书签）", () => {
  const link = wordLink({ targetKind: "file", target: "" });
  assert.equal(link.address, "D:\\资料\\B表.docx");
  assert.equal(link.subAddress, "");
  assert.equal(link.linkText, "D:\\资料\\B表.docx");
  assert.equal(link.displayText, "B表.docx");
});

test("prepareWordLink 仅链接文档时保留自定义显示文本", () => {
  const link = wordLink({ targetKind: "file", target: "", displayText: "打开报告" });
  assert.equal(link.displayText, "打开报告");
  assert.equal(link.linkText, "D:\\资料\\B表.docx");
});

test("insert 仅链接文档时 Address 为完整路径、SubAddress 为空", () => {
  const doc = makeActiveDoc();
  const app = makeWordApp({ docs: [doc], selectionText: "看文档" });
  const link = wordLink({ targetKind: "file", target: "" });
  const result = withWordApp(app, () => Adapter.createWpsBackend().insert(link));
  assert.equal(result.address, "D:\\资料\\B表.docx");
  assert.equal(result.subAddress, "");
  assert.equal(result.linkText, "D:\\资料\\B表.docx");
  assert.equal(result.displayText, "看文档");
  assert.equal(doc.addCalls.length, 1);
  assert.equal(doc.addCalls[0].address, "D:\\资料\\B表.docx");
  assert.equal(doc.addCalls[0].subAddress, "");
});

test("insert 仅链接当前文档本身时不写成空的内部链接", () => {
  const doc = makeDoc({ name: "B表.docx", fullPath: "D:\\资料\\B表.docx" });
  const app = makeWordApp({ docs: [doc], selectionText: "" });
  const link = wordLink({ targetKind: "file", target: "" });
  const result = withWordApp(app, () => Adapter.createWpsBackend().insert(link));
  assert.equal(result.address, "D:\\资料\\B表.docx");
  assert.equal(result.subAddress, "");
  assert.equal(doc.addCalls[0].address, "D:\\资料\\B表.docx");
  assert.notEqual(doc.addCalls[0].address, "");
});

// ------------------------------------------------------------------ 文字链接 Excel 工作簿/工作表
const FIXTURE_XLSX = path.join(__dirname, "fixtures", "B表.xlsx");

test("prepareWordLink 链接 Excel 分表时 SubAddress 为 '工作表'!A1", () => {
  const link = Core.prepareWordLink({
    docName: "B表.xlsx",
    docPath: "D:\\资料\\B表.xlsx",
    targetKind: "sheet",
    sheet: "汇总",
    displayText: "",
    options: { absolutePath: true }
  });
  assert.equal(link.address, "D:\\资料\\B表.xlsx");
  assert.equal(link.subAddress, "'汇总'!A1");
  assert.equal(link.linkText, "D:\\资料\\B表.xlsx#'汇总'!A1");
  assert.equal(link.displayText, "B表/汇总");
});

test("prepareWordLink 工作表名含空格或单引号时正确转义", () => {
  const spaced = Core.prepareWordLink({
    docName: "B表.xlsx",
    docPath: "D:\\资料\\B表.xlsx",
    targetKind: "sheet",
    sheet: "Sales Data"
  });
  assert.equal(spaced.subAddress, "'Sales Data'!A1");
  assert.equal(spaced.displayText, "B表/Sales Data");

  const quoted = Core.prepareWordLink({
    docName: "B表.xlsx",
    docPath: "D:\\资料\\B表.xlsx",
    targetKind: "sheet",
    sheet: "O'Brien"
  });
  assert.equal(quoted.subAddress, "'O''Brien'!A1");
});

test("prepareWordLink 链接分表时保留自定义显示文本并拒绝空工作表", () => {
  const link = Core.prepareWordLink({
    docName: "B表.xlsx",
    docPath: "D:\\资料\\B表.xlsx",
    targetKind: "sheet",
    sheet: "sheet2",
    displayText: "看汇总",
    options: { absolutePath: true }
  });
  assert.equal(link.displayText, "看汇总");
  assert.equal(link.linkText, "D:\\资料\\B表.xlsx#'sheet2'!A1");
  assert.throws(
    () =>
      Core.prepareWordLink({
        docName: "B表.xlsx",
        docPath: "D:\\资料\\B表.xlsx",
        targetKind: "sheet",
        sheet: "  ",
        options: { absolutePath: true }
      }),
    /目标工作表不能为空/
  );
});

test("parseXlsxSheets 从 xlsx 读取工作表名称（含空格与中文）", () => {
  const bytes = fs.readFileSync(FIXTURE_XLSX);
  assert.deepEqual(Core.parseXlsxSheets(Pako, bytes), ["汇总", "sheet2", "Sales Data", "隐藏辅助"]);
});

test("parseXlsxSheets 对非 zip 文件给出明确错误", () => {
  assert.throws(
    () => Core.parseXlsxSheets(Pako, new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8])),
    /不是有效的 docx 文件|不是有效/
  );
});

test("insert 链接 Excel 分表时写入完整路径与 '工作表'!A1", () => {
  const doc = makeActiveDoc();
  const app = makeWordApp({ docs: [doc], selectionText: "看明细" });
  const link = Core.prepareWordLink({
    docName: "B表.xlsx",
    docPath: "D:\\资料\\B表.xlsx",
    targetKind: "sheet",
    sheet: "汇总",
    options: { absolutePath: true }
  });
  const result = withWordApp(app, () => Adapter.createWpsBackend().insert(link));
  assert.equal(result.address, "D:\\资料\\B表.xlsx");
  assert.equal(result.subAddress, "'汇总'!A1");
  assert.equal(result.linkText, "D:\\资料\\B表.xlsx#'汇总'!A1");
  assert.equal(result.displayText, "看明细");
  assert.equal(doc.addCalls.length, 1);
  assert.equal(doc.addCalls[0].address, "D:\\资料\\B表.xlsx");
  assert.equal(doc.addCalls[0].subAddress, "'汇总'!A1");
});

test("insert 链接 Excel 分表写入失败时回退为地址内含 # 片段", () => {
  const doc = makeDoc({
    name: "A表.docx",
    fullPath: "D:\\资料\\A表.docx",
    onAdd(anchor, address, subAddress) {
      if (subAddress) {
        throw new Error("不支持单独的 SubAddress");
      }
    }
  });
  const app = makeWordApp({ docs: [doc], selectionText: "看明细" });
  const link = Core.prepareWordLink({
    docName: "B表.xlsx",
    docPath: "D:\\资料\\B表.xlsx",
    targetKind: "sheet",
    sheet: "Sheet 1",
    options: { absolutePath: true }
  });
  const result = withWordApp(app, () => Adapter.createWpsBackend().insert(link));
  assert.equal(result.address, "D:\\资料\\B表.xlsx#'Sheet 1'!A1");
  assert.equal(result.subAddress, "");
  assert.equal(result.linkText, "D:\\资料\\B表.xlsx#'Sheet 1'!A1");
  assert.equal(doc.addCalls[doc.addCalls.length - 1].address, "D:\\资料\\B表.xlsx#'Sheet 1'!A1");
  assert.equal(doc.addCalls[doc.addCalls.length - 1].subAddress, "");
});

test("listBooks 与 loadSheets 从 wps.EtApplication 读取已打开工作簿", () => {
  const prevWin = globalThis.window;
  const prevWps = globalThis.wps;
  const etApp = {
    ActiveWorkbook: { Name: "B表.xlsx", FullName: "D:\\资料\\B表.xlsx" },
    Workbooks: {
      Count: 2,
      Item(i) {
        return i === 1
          ? { Name: "A表.xlsx", FullName: "D:\\资料\\A表.xlsx" }
          : {
              Name: "B表.xlsx",
              FullName: "D:\\资料\\B表.xlsx",
              Worksheets: {
                Count: 3,
                Item(j) {
                  return { Name: ["汇总", "Sheet 1", "隐藏辅助"][j - 1] };
                }
              }
            };
      }
    }
  };
  globalThis.window = { Application: { Name: "WPS Writer" } };
  globalThis.wps = { EtApplication: () => etApp };
  try {
    const backend = Adapter.createWpsBackend();
    const books = backend.listBooks();
    assert.equal(books.length, 2);
    assert.equal(books[1].kind, "book");
    assert.equal(books[1].name, "B表.xlsx");
    assert.equal(books[1].active, true);
    assert.equal(books[1].key, "bookopen:d:\\资料\\b表.xlsx");
    assert.deepEqual(backend.loadSheets(books[1]), ["汇总", "Sheet 1", "隐藏辅助"]);
    assert.throws(() => backend.loadSheets({ name: "不存在.xlsx", fullPath: "" }), /未找到已打开的工作簿/);
  } finally {
    if (prevWin === undefined) {
      delete globalThis.window;
    } else {
      globalThis.window = prevWin;
    }
    if (prevWps === undefined) {
      delete globalThis.wps;
    } else {
      globalThis.wps = prevWps;
    }
  }
});

test("listBooks 在拿不到表格对象时返回空列表而不是报错", () => {
  const prevWin = globalThis.window;
  const prevWps = globalThis.wps;
  globalThis.window = { Application: {} };
  globalThis.wps = {
    EtApplication() {
      throw new Error("不支持跨组件调用");
    }
  };
  try {
    assert.deepEqual(Adapter.createWpsBackend().listBooks(), []);
  } finally {
    if (prevWin === undefined) {
      delete globalThis.window;
    } else {
      globalThis.window = prevWin;
    }
    if (prevWps === undefined) {
      delete globalThis.wps;
    } else {
      globalThis.wps = prevWps;
    }
  }
});

test("演示后端提供示例工作簿与工作表", () => {
  const demo = Adapter.createDemoBackend();
  const books = demo.listBooks();
  assert.equal(books.length, 1);
  assert.equal(books[0].kind, "book");
  assert.equal(books[0].name, "B表.xlsx");
  assert.deepEqual(demo.loadSheets(books[0]), ["汇总", "sheet2"]);
});
