// WPS 适配层测试：用伪造的 Application 对象模拟 WPS 表格 JSAPI
"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");

const Core = require("../addin/js/linker-core.js");
const Adapter = require("../addin/js/wps-adapter.js");

function colLetters(col) {
  let n = col;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function makeCell(addr, value) {
  const cell = {
    Value2: value === undefined ? "" : value,
    Formula: undefined,
    deleted: 0,
    Hyperlink: {
      Delete() {
        cell.deleted += 1;
      }
    },
    Address: function () {
      const m = /^([A-Z]+)(\d+)$/.exec(addr);
      return "$" + m[1] + "$" + m[2];
    }
  };
  return cell;
}

function makeSheet(name, opts) {
  const options = opts || {};
  const grid = new Map();
  function getCell(row, col) {
    const addr = colLetters(col) + row;
    if (!grid.has(addr)) {
      grid.set(addr, makeCell(addr));
    }
    return grid.get(addr);
  }
  const sheet = {
    Name: name,
    Visible: options.visible === undefined ? true : options.visible,
    UsedRange: options.usedRange === null ? null : { Address: () => "$A$1:$D$12" },
    addCalls: [],
    failAdd: options.failAdd || null,
    grid: grid,
    Hyperlinks: {
      Add(anchor, address, subAddress, screenTip, text) {
        sheet.addCalls.push({ anchor, address, subAddress, screenTip, text });
        if (sheet.failAdd) {
          sheet.failAdd(anchor, address, subAddress);
        }
      }
    },
    Cells: { Item: getCell }
  };
  return sheet;
}

function makeWorkbook(name, fullName, sheets, names) {
  const wb = {
    Name: name,
    FullName: fullName,
    Worksheets: {
      Count: sheets.length,
      Item(i) {
        return sheets[i - 1];
      }
    },
    Names: {
      Count: (names || []).length,
      Item(i) {
        return { Name: (names || [])[i - 1] };
      }
    }
  };
  return wb;
}

function makeApp(opts) {
  const options = opts || {};
  return {
    Workbooks: {
      Count: options.books.length,
      Item(i) {
        return options.books[i - 1];
      }
    },
    ActiveWorkbook: options.activeBook || options.books[0],
    ActiveSheet: options.sheet === undefined ? null : options.sheet,
    ActiveCell: options.cell === undefined ? null : options.cell,
    Selection: options.selection === undefined ? null : options.selection
  };
}

function withApp(app, fn) {
  const prevWindow = globalThis.window;
  globalThis.window = { Application: app };
  try {
    return fn();
  } finally {
    if (prevWindow === undefined) {
      delete globalThis.window;
    } else {
      globalThis.window = prevWindow;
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

function linkFor(overrides) {
  return Core.prepareLink(
    Object.assign(
      {
        bookName: "B表.xlsx",
        bookPath: "D:\\资料\\B表.xlsx",
        sheet: "sheet2",
        target: "A1",
        targetKind: "cell",
        displayText: "",
        options: { flavor: "wps", includeExtension: true, absolutePath: false, alwaysQuoteSheet: true }
      },
      overrides || {}
    )
  );
}

test("getEtApp 优先 window.Application，其次 wps.EtApplication", () => {
  const fakeApp = { marker: 1 };
  assert.equal(withApp(fakeApp, () => Adapter.getEtApp()), fakeApp);
  assert.equal(withApp(fakeApp, () => Adapter.hasWps()), true);

  const prevWindow = globalThis.window;
  const prevWps = globalThis.wps;
  delete globalThis.window;
  globalThis.wps = { EtApplication: () => fakeApp };
  try {
    assert.equal(Adapter.getEtApp(), fakeApp);
    assert.equal(Adapter.hasWps(), true);
    delete globalThis.wps;
    assert.equal(Adapter.getEtApp(), null);
    assert.equal(Adapter.hasWps(), false);
  } finally {
    globalThis.wps = prevWps;
    if (prevWindow !== undefined) {
      globalThis.window = prevWindow;
    }
  }
});

test("createWpsBackend 在无环境时报错", () => {
  const backend = Adapter.createWpsBackend();
  assert.equal(backend.kind, "wps");
  assert.equal(backend.isDemo, false);
  delete globalThis.window;
  assert.throws(() => backend.listBooks(), /未检测到 WPS 表格环境/);
  assert.equal(backend.activeCellAddress(), null);
});

test("listBooks 列出所有打开的工作簿并标记活动工作簿", () => {
  const wb1 = makeWorkbook("A表.xlsx", "D:\\资料\\A表.xlsx", [makeSheet("Sheet1")]);
  const wb2 = makeWorkbook("B表.xlsx", "D:\\资料\\B表.xlsx", [makeSheet("Sheet1")]);
  const app = makeApp({ books: [wb1, wb2], activeBook: wb2 });
  const books = withApp(app, () => Adapter.createWpsBackend().listBooks());
  assert.equal(books.length, 2);
  assert.deepEqual(books[0], {
    key: "open:d:\\资料\\a表.xlsx",
    kind: "open",
    name: "A表.xlsx",
    fullPath: "D:\\资料\\A表.xlsx",
    active: false
  });
  assert.equal(books[1].active, true);
  assert.equal(books[1].key, "open:d:\\资料\\b表.xlsx");
});

test("loadMeta 返回分表可见性、已用区域与工作簿级定义名称", () => {
  const sheets = [
    makeSheet("汇总"),
    makeSheet("隐藏辅助", { visible: false }),
    makeSheet("深度隐藏", { visible: 0 }),
    makeSheet("非常隐藏", { visible: 2 }),
    makeSheet("无区域", { usedRange: null })
  ];
  const wb = makeWorkbook("B表.xlsx", "D:\\资料\\B表.xlsx", sheets, [
    "税率表",
    "Sheet1!局部名",
    "_xlnm.Print_Area",
    "",
    "单价表"
  ]);
  const app = makeApp({ books: [wb] });
  const meta = withApp(app, () => Adapter.createWpsBackend().loadMeta({ name: "B表.xlsx", fullPath: "D:\\资料\\B表.xlsx" }));
  assert.deepEqual(
    meta.sheets.map((s) => [s.name, s.visible, s.dimension]),
    [
      ["汇总", true, "A1:D12"],
      ["隐藏辅助", false, "A1:D12"],
      ["深度隐藏", false, "A1:D12"],
      ["非常隐藏", false, "A1:D12"],
      ["无区域", true, ""]
    ]
  );
  assert.deepEqual(meta.definedNames, ["税率表", "单价表"]);
});

test("loadMeta 按完整路径大小写不敏感匹配，找不到时报错", () => {
  const wb = makeWorkbook("B表.xlsx", "D:\\资料\\B表.xlsx", [makeSheet("sheet2")]);
  const app = makeApp({ books: [wb] });
  const backend = Adapter.createWpsBackend();
  withApp(app, () => {
    const meta = backend.loadMeta({ name: "别名", fullPath: "d:\\资料\\b表.xlsx" });
    assert.equal(meta.sheets[0].name, "sheet2");
    assert.throws(() => backend.loadMeta({ name: "C表.xlsx", fullPath: "" }), /未找到已打开的工作簿/);
  });
});

test("ActiveCell 为空时从选区左上角兜底", () => {
  const sheet = makeSheet("Sheet1");
  const c3 = makeCell("C3", "x");
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\A表.xlsx", [sheet])],
    sheet,
    cell: c3
  });
  withApp(app, () => {
    assert.equal(Adapter.createWpsBackend().activeCellAddress(), "C3");
  });
  app.ActiveCell = null;
  app.Selection = { Cells: { Item: () => makeCell("D5") } };
  withApp(app, () => {
    assert.equal(Adapter.createWpsBackend().activeCellAddress(), "D5");
  });
  app.Selection = null;
  withApp(app, () => {
    assert.equal(Adapter.createWpsBackend().activeCellAddress(), null);
  });
});

test("activeCellInfo 同时返回当前单元格地址与原有内容", () => {
  const sheet = makeSheet("Sheet1");
  const cell = makeCell("B2", "跳转到明细");
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\A表.xlsx", [sheet])],
    sheet,
    cell
  });
  withApp(app, () => {
    const info = Adapter.createWpsBackend().activeCellInfo();
    assert.deepEqual(info, { kind: "cell", address: "B2", text: "跳转到明细" });
  });
  app.ActiveCell = null;
  app.Selection = null;
  withApp(app, () => {
    assert.deepEqual(Adapter.createWpsBackend().activeCellInfo(), { kind: "cell", address: "", text: "" });
  });
});

test("activeCellInfo 单格选区直接复用 Selection，不再访问 ActiveCell", () => {
  const sheet = makeSheet("Sheet1");
  const selection = makeCell("D7", "单格内容");
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\A表.xlsx", [sheet])],
    sheet,
    cell: null,
    selection
  });
  let activeReads = 0;
  Object.defineProperty(app, "ActiveCell", {
    get() {
      activeReads += 1;
      return null;
    }
  });
  const info = withApp(app, () => Adapter.createWpsBackend().activeCellInfo());
  assert.deepEqual(info, { kind: "cell", address: "D7", text: "单格内容" });
  assert.equal(activeReads, 0);
});

test("activeCellInfo 多格选区仍以 ActiveCell 地址与内容为准", () => {
  const sheet = makeSheet("Sheet1");
  const cell = makeCell("B2", "选区内活动单元格");
  const selection = {
    Address() {
      return "$A$1:$C$3";
    },
    Value2: [["a", "b"]]
  };
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\A表.xlsx", [sheet])],
    sheet,
    cell,
    selection
  });
  const info = withApp(app, () => Adapter.createWpsBackend().activeCellInfo());
  assert.deepEqual(info, { kind: "cell", address: "B2", text: "选区内活动单元格" });
});

test("insert 用当前单元格原有内容作为显示文本，覆盖默认显示文本", () => {
  const sheet = makeSheet("Sheet1");
  const cell = makeCell("B2", " 跳转到明细 ");
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\A表.xlsx", [sheet])],
    sheet,
    cell
  });
  const result = withApp(app, () => Adapter.createWpsBackend().insert(linkFor(), "auto"));
  assert.equal(result.method, "hyperlink");
  assert.equal(result.displayText, "跳转到明细");
  assert.equal(result.formula, '=HYPERLINK("B表.xlsx#\'sheet2\'!A1","跳转到明细")');
  assert.equal(sheet.addCalls[0].text, "跳转到明细");
});

test("insert 公式模式下也保留单元格原内容作为显示文本", () => {
  const sheet = makeSheet("Sheet1");
  const cell = makeCell("B2", "明细表");
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\A表.xlsx", [sheet])],
    sheet,
    cell
  });
  const result = withApp(app, () => Adapter.createWpsBackend().insert(linkFor(), "formula"));
  assert.equal(result.method, "formula");
  assert.equal(result.displayText, "明细表");
  assert.equal(cell.Formula, '=HYPERLINK("B表.xlsx#\'sheet2\'!A1","明细表")');
});

test("insert 单元格只有空白时退回默认显示文本", () => {
  const sheet = makeSheet("Sheet1");
  const cell = makeCell("B2", "   ");
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\A表.xlsx", [sheet])],
    sheet,
    cell
  });
  const result = withApp(app, () => Adapter.createWpsBackend().insert(linkFor(), "auto"));
  assert.equal(result.displayText, "sheet2!A1");
  assert.equal(sheet.addCalls[0].text, "sheet2!A1");
});

test("insert 默认拆分地址写入超链接，并先清除旧超链接", () => {
  const sheet = makeSheet("Sheet1");
  const cell = makeCell("B2");
  sheet.Cells.Item = () => cell;
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\A表.xlsx", [sheet])],
    sheet,
    cell
  });
  const result = withApp(app, () => Adapter.createWpsBackend().insert(linkFor(), "auto"));
  assert.equal(result.method, "hyperlink");
  assert.equal(result.address, "B表.xlsx#'sheet2'!A1");
  assert.equal(result.formula, "=HYPERLINK(\"B表.xlsx#'sheet2'!A1\",\"sheet2!A1\")");
  assert.equal(result.cellAddress, "B2");
  assert.equal(cell.deleted, 1);
  assert.equal(sheet.addCalls.length, 1);
  assert.equal(sheet.addCalls[0].anchor, cell);
  assert.equal(sheet.addCalls[0].address, "B表.xlsx");
  assert.equal(sheet.addCalls[0].subAddress, "'sheet2'!A1");
  assert.equal(sheet.addCalls[0].text, "sheet2!A1");
});

test("insert 拆分地址失败时回退到完整地址", () => {
  const sheet = makeSheet("Sheet1", {
    failAdd(anchor, address, subAddress) {
      if (subAddress) {
        throw new Error("SubAddress 不支持");
      }
    }
  });
  const cell = makeCell("B2");
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\A表.xlsx", [sheet])],
    sheet,
    cell
  });
  const result = withApp(app, () => Adapter.createWpsBackend().insert(linkFor(), "auto"));
  assert.equal(result.method, "hyperlink");
  assert.equal(sheet.addCalls.length, 2);
  assert.equal(sheet.addCalls[0].subAddress, "'sheet2'!A1");
  assert.equal(sheet.addCalls[1].address, "B表.xlsx#'sheet2'!A1");
  assert.equal(sheet.addCalls[1].subAddress, "");
});

test("insert 超链接全部失败时回退 HYPERLINK 公式", () => {
  const sheet = makeSheet("Sheet1", {
    failAdd() {
      throw new Error("禁止添加超链接");
    }
  });
  const cell = makeCell("B2");
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\A表.xlsx", [sheet])],
    sheet,
    cell
  });
  const result = withApp(app, () => Adapter.createWpsBackend().insert(linkFor(), "auto"));
  assert.equal(result.method, "formula");
  assert.equal(sheet.addCalls.length, 2);
  assert.equal(cell.Formula, "=HYPERLINK(\"B表.xlsx#'sheet2'!A1\",\"sheet2!A1\")");
  assert.equal(cell.Value2, "");
});

test("insert 指定 formula / text 模式时直接写入", () => {
  const sheet = makeSheet("Sheet1");
  const cell = makeCell("B2");
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\A表.xlsx", [sheet])],
    sheet,
    cell
  });
  const backend = Adapter.createWpsBackend();
  withApp(app, () => {
    const r1 = backend.insert(linkFor(), "formula");
    assert.equal(r1.method, "formula");
    assert.equal(cell.Formula, "=HYPERLINK(\"B表.xlsx#'sheet2'!A1\",\"sheet2!A1\")");

    const r2 = backend.insert(linkFor(), "text");
    assert.equal(r2.method, "text");
    assert.equal(cell.Value2, "B表.xlsx#'sheet2'!A1");
    assert.equal(sheet.addCalls.length, 0);
  });
});

test("insert 三种方式全部失败时抛出详细错误", () => {
  const sheet = makeSheet("Sheet1", {
    failAdd() {
      throw new Error("拒绝");
    }
  });
  const cell = makeCell("B2");
  Object.defineProperty(cell, "Formula", {
    set() {
      throw new Error("公式也拒绝");
    },
    get() {
      return undefined;
    }
  });
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\A表.xlsx", [sheet])],
    sheet,
    cell
  });
  withApp(app, () => {
    assert.throws(() => Adapter.createWpsBackend().insert(linkFor(), "auto"), /超链接写入失败.*拆分地址.*完整地址.*HYPERLINK 公式/);
  });
});

test("insert 缺少活动工作表或单元格时报错", () => {
  const sheet = makeSheet("Sheet1");
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\A表.xlsx", [sheet])],
    sheet: null,
    cell: null
  });
  const backend = Adapter.createWpsBackend();
  withApp(app, () => {
    assert.throws(() => backend.insert(linkFor(), "auto"), /当前没有活动工作表/);
  });
  app.ActiveSheet = sheet;
  app.ActiveCell = null;
  app.Selection = null;
  withApp(app, () => {
    assert.throws(() => backend.insert(linkFor(), "auto"), /没有可写入的当前单元格/);
  });
});

test("rangeAddress 兼容 Address 为字符串属性的实现", () => {
  const sheet = makeSheet("Sheet1");
  const cell = {
    Address: "$C$4",
    Value2: "",
    Hyperlink: { Delete() {} },
    Formula: undefined
  };
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\A表.xlsx", [sheet])],
    sheet,
    cell
  });
  withApp(app, () => {
    const backend = Adapter.createWpsBackend();
    assert.equal(backend.activeCellAddress(), "C4");
    const result = backend.insert(linkFor(), "text");
    assert.equal(result.cellAddress, "C4");
  });
});

test("演示后端返回固定的示例工作簿与分表", () => {
  const demo = Adapter.createDemoBackend();
  assert.equal(demo.kind, "demo");
  assert.equal(demo.isDemo, true);
  const books = demo.listBooks();
  assert.equal(books.length, 1);
  assert.equal(books[0].name, "B表.xlsx");
  const meta = demo.loadMeta(books[0]);
  assert.equal(meta.sheets.length, 4);
  assert.equal(meta.sheets.find((s) => s.name === "隐藏辅助").visible, false);
  assert.deepEqual(meta.definedNames, ["税率表"]);
  assert.equal(demo.activeCellAddress(), "B2");
  assert.deepEqual(demo.activeCellInfo(), { kind: "cell", address: "B2", text: "查看明细" });
  assert.throws(() => demo.loadMeta({ key: "nope", name: "x" }), /演示数据中不存在/);

  const link = linkFor();
  assert.equal(demo.insert(link, "auto").method, "hyperlink");
  assert.equal(demo.insert(link, "auto").displayText, "查看明细");
  assert.equal(demo.insert(link, "formula").method, "formula");
  assert.equal(demo.insert(link, "text").method, "text");
});

test("演示后端 listBooks 返回副本，外部修改不影响内部状态", () => {
  const demo = Adapter.createDemoBackend();
  const books = demo.listBooks();
  books[0].name = "被改了";
  assert.equal(demo.listBooks()[0].name, "B表.xlsx");
});

// ---- 空单元格读取与格式保留（1.2.3） ----

test("单元格为空且 Value 是原生方法时，不把函数源码当成内容", () => {
  const sheet = makeSheet("Sheet1");
  const cell = makeCell("B2");
  cell.Value2 = undefined;
  cell.Value = function Value() {
    return "";
  };
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\A表.xlsx", [sheet])],
    sheet,
    cell
  });
  const backend = Adapter.createWpsBackend();
  assert.deepEqual(withApp(app, () => backend.activeCellInfo()), { kind: "cell", address: "B2", text: "" });
  const result = withApp(app, () => backend.insert(linkFor(), "auto"));
  assert.equal(result.displayText, "sheet2!A1");
  assert.equal(sheet.addCalls[0].text, "sheet2!A1");
});

test("Value 是方法但可返回内容时，正常读取其返回值", () => {
  const sheet = makeSheet("Sheet1");
  const cell = makeCell("B2");
  cell.Value2 = undefined;
  cell.Value = function Value() {
    return "方法返回的文字";
  };
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\A表.xlsx", [sheet])],
    sheet,
    cell
  });
  const info = withApp(app, () => Adapter.createWpsBackend().activeCellInfo());
  assert.equal(info.text, "方法返回的文字");
});

test("Value2 为空字符串时不会再去读取 Value 方法", () => {
  const sheet = makeSheet("Sheet1");
  const cell = makeCell("B2", "");
  let called = false;
  cell.Value = function Value() {
    called = true;
    return "不该被读到";
  };
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\A表.xlsx", [sheet])],
    sheet,
    cell
  });
  const info = withApp(app, () => Adapter.createWpsBackend().activeCellInfo());
  assert.equal(info.text, "");
  assert.equal(called, false);
});

function makeBorders() {
  const map = {
    5: { LineStyle: 1, Weight: 2, Color: 0 },
    6: { LineStyle: 1, Weight: 2, Color: 0 },
    7: { LineStyle: 1, Weight: 2, Color: 255 },
    8: { LineStyle: 1, Weight: 1, Color: 255 },
    9: { LineStyle: 1, Weight: 1, Color: 255 },
    10: { LineStyle: 1, Weight: 2, Color: 255 }
  };
  return {
    map,
    Item(index) {
      return map[index];
    }
  };
}

function styledCell(addr, value) {
  const cell = makeCell(addr, value);
  cell.Font = {
    Name: "微软雅黑",
    Size: 14,
    Bold: true,
    Italic: false,
    Underline: 0,
    Color: 0,
    Strikethrough: false
  };
  cell.HorizontalAlignment = -4131; // 左对齐
  cell.VerticalAlignment = -4108; // 居中
  cell.WrapText = true;
  cell.NumberFormat = "General";
  cell.Interior = { Pattern: 1, Color: 65535 };
  cell.Borders = makeBorders();
  return cell;
}

function styleManglingAdd(sheet) {
  // 模拟 WPS 的 Hyperlinks.Add：套用超链接样式并清掉边框
  const original = sheet.Hyperlinks.Add;
  sheet.Hyperlinks.Add = function (anchor, address, subAddress, screenTip, text) {
    original.call(this, anchor, address, subAddress, screenTip, text);
    anchor.Font.Name = "宋体";
    anchor.Font.Size = 11;
    anchor.Font.Bold = false;
    anchor.Font.Underline = 2;
    anchor.Font.Color = 16711680;
    anchor.HorizontalAlignment = -4108;
    anchor.VerticalAlignment = -4160;
    anchor.WrapText = false;
    anchor.NumberFormat = "0.00";
    anchor.Interior.Pattern = 1;
    anchor.Interior.Color = 16777215;
    Object.keys(anchor.Borders.map).forEach((key) => {
      anchor.Borders.map[key].LineStyle = -4142;
      anchor.Borders.map[key].Weight = 0;
      anchor.Borders.map[key].Color = 0;
    });
  };
}

test("insert 保留超链接蓝色下划线，同时还原字号、字体名与对齐方式", () => {
  const sheet = makeSheet("Sheet1");
  styleManglingAdd(sheet);
  const cell = styledCell("B2", "跳转到明细");
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\A表.xlsx", [sheet])],
    sheet,
    cell
  });
  const result = withApp(app, () => Adapter.createWpsBackend().insert(linkFor(), "auto"));
  assert.equal(result.method, "hyperlink");
  assert.equal(result.displayText, "跳转到明细");
  assert.deepEqual(cell.Font, {
    Name: "微软雅黑",
    Size: 14,
    Bold: true,
    Italic: false,
    Underline: 2, // 保留超链接下划线
    Color: 16711680, // 保留超链接蓝色
    Strikethrough: false
  });
  assert.equal(cell.HorizontalAlignment, -4131);
  assert.equal(cell.VerticalAlignment, -4108);
  assert.equal(cell.WrapText, true);
  assert.equal(cell.NumberFormat, "General");
  assert.equal(cell.Interior.Pattern, 1);
  assert.equal(cell.Interior.Color, 65535);
});

test("insert 写入后还原原有边框（线型、粗细、颜色）", () => {
  const sheet = makeSheet("Sheet1");
  styleManglingAdd(sheet);
  const cell = styledCell("B2", "跳转到明细");
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\A表.xlsx", [sheet])],
    sheet,
    cell
  });
  withApp(app, () => Adapter.createWpsBackend().insert(linkFor(), "auto"));
  const borders = {};
  for (const key of Object.keys(cell.Borders.map)) {
    borders[key] = { ...cell.Borders.map[key] };
  }
  assert.deepEqual(borders, {
    // 斜向边框不参与还原：保持写入后（被清除）的状态，避免画出多余的 X 形斜线
    5: { LineStyle: -4142, Weight: 0, Color: 0 },
    6: { LineStyle: -4142, Weight: 0, Color: 0 },
    7: { LineStyle: 1, Weight: 2, Color: 255 },
    8: { LineStyle: 1, Weight: 1, Color: 255 },
    9: { LineStyle: 1, Weight: 1, Color: 255 },
    10: { LineStyle: 1, Weight: 2, Color: 255 }
  });
});

test("insert 回退完整地址或公式、以及全部失败时，同样保留链接样式并还原字号与边框", () => {
  const sheet = makeSheet("Sheet1");
  styleManglingAdd(sheet);
  sheet.failAdd = (anchor, address, subAddress) => {
    if (subAddress) {
      throw new Error("SubAddress 不可用");
    }
  };
  const cell = styledCell("B2", "跳转到明细");
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\A表.xlsx", [sheet])],
    sheet,
    cell
  });
  const backend = Adapter.createWpsBackend();
  const result = withApp(app, () => backend.insert(linkFor(), "auto"));
  assert.equal(result.method, "hyperlink");
  assert.equal(cell.Font.Size, 14);
  assert.equal(cell.Font.Name, "微软雅黑");
  assert.equal(cell.Font.Color, 16711680);
  assert.equal(cell.Font.Underline, 2);
  assert.equal(cell.HorizontalAlignment, -4131);
  assert.equal(cell.Borders.map[7].LineStyle, 1);
  assert.equal(cell.Borders.map[7].Weight, 2);
  assert.equal(cell.Borders.map[7].Color, 255);

  // 超链接接口完全不可用，回退公式
  sheet.failAdd = () => {
    throw new Error("超链接接口不可用");
  };
  const cell2 = styledCell("B3", "明细");
  app.ActiveCell = cell2;
  const result2 = withApp(app, () => backend.insert(linkFor(), "auto"));
  assert.equal(result2.method, "formula");
  assert.equal(cell2.Font.Size, 14);
  assert.equal(cell2.Font.Name, "微软雅黑");
  assert.equal(cell2.HorizontalAlignment, -4131);
  assert.equal(cell2.Borders.map[8].LineStyle, 1);
});

test("insert 三种方式全部失败时仍还原格式与边框", () => {
  const sheet = makeSheet("Sheet1");
  styleManglingAdd(sheet);
  sheet.failAdd = () => {
    throw new Error("超链接接口不可用");
  };
  const cell = styledCell("B2", "跳转到明细");
  let formulaFail = false;
  Object.defineProperty(cell, "Formula", {
    get() {
      return undefined;
    },
    set() {
      if (formulaFail) {
        throw new Error("公式写入失败");
      }
    },
    configurable: true
  });
  formulaFail = true;
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\A表.xlsx", [sheet])],
    sheet,
    cell
  });
  assert.throws(() => withApp(app, () => Adapter.createWpsBackend().insert(linkFor(), "auto")), /超链接写入失败/);
  assert.equal(cell.Font.Size, 14);
  assert.equal(cell.Font.Name, "微软雅黑");
  assert.equal(cell.HorizontalAlignment, -4131);
  assert.equal(cell.Borders.map[9].LineStyle, 1);
});


test("WPS 误报斜向边框 LineStyle 时也不会把斜线还原出来", () => {
  const sheet = makeSheet("Sheet1");
  styleManglingAdd(sheet);
  const cell = styledCell("B2", "跳转到明细");
  // 模拟 WPS：没有斜向边框却返回 LineStyle=1（这正是出现 X 形斜线的原因）
  cell.Borders.map[5].LineStyle = 1;
  cell.Borders.map[6].LineStyle = 1;
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\A表.xlsx", [sheet])],
    sheet,
    cell
  });
  withApp(app, () => Adapter.createWpsBackend().insert(linkFor(), "auto"));
  assert.equal(cell.Borders.map[5].LineStyle, -4142);
  assert.equal(cell.Borders.map[6].LineStyle, -4142);
  assert.equal(cell.Borders.map[7].LineStyle, 1);
});

// ---- 空单元格显示文本兜底（1.2.5） ----

test("空单元格插入前预填默认显示文本，确保超链接有文字", () => {
  const sheet = makeSheet("Sheet1");
  const cell = makeCell("B2");
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\A表.xlsx", [sheet])],
    sheet,
    cell
  });
  const result = withApp(app, () =>
    Adapter.createWpsBackend().insert(linkFor({ displayText: "B表/sheet2" }), "auto")
  );
  assert.equal(result.method, "hyperlink");
  assert.equal(result.displayText, "B表/sheet2");
  assert.equal(sheet.addCalls[0].text, "B表/sheet2");
  assert.equal(cell.Value2, "B表/sheet2");
});

test("Hyperlinks.Add 后文本为空时，用兜底逻辑写回显示文本", () => {
  const sheet = makeSheet("Sheet1");
  const original = sheet.Hyperlinks.Add;
  sheet.Hyperlinks.Add = function (anchor, address, subAddress, screenTip, text) {
    original.call(this, anchor, address, subAddress, screenTip, text);
    // 模拟 WPS：添加超链接后把单元格文字清空
    anchor.Value2 = "";
  };
  const cell = makeCell("B2");
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\A表.xlsx", [sheet])],
    sheet,
    cell
  });
  const result = withApp(app, () =>
    Adapter.createWpsBackend().insert(linkFor({ displayText: "B表/sheet2" }), "auto")
  );
  assert.equal(result.method, "hyperlink");
  assert.equal(cell.Value2, "B表/sheet2");
});

test("空单元格三种方式全部失败时，预填的显示文本会被还原为空", () => {
  const sheet = makeSheet("Sheet1");
  sheet.failAdd = () => {
    throw new Error("超链接接口不可用");
  };
  const cell = makeCell("B2");
  let formulaFail = false;
  Object.defineProperty(cell, "Formula", {
    get() {
      return undefined;
    },
    set() {
      if (formulaFail) {
        throw new Error("公式写入失败");
      }
    },
    configurable: true
  });
  formulaFail = true;
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\A表.xlsx", [sheet])],
    sheet,
    cell
  });
  assert.throws(
    () => withApp(app, () => Adapter.createWpsBackend().insert(linkFor({ displayText: "B表/sheet2" }), "auto")),
    /超链接写入失败/
  );
  assert.equal(cell.Value2, "");
});

function absLinkWithNoPath(overrides) {
  return Core.prepareLink(
    Object.assign(
      {
        bookName: "B表.xlsx",
        bookPath: "",
        sheet: "sheet2",
        target: "A1",
        targetKind: "cell",
        displayText: "",
        options: { flavor: "wps", includeExtension: true, absolutePath: true, alwaysQuoteSheet: true }
      },
      overrides || {}
    )
  );
}

function withWpsFs(fs, fn) {
  const prev = globalThis.wps;
  globalThis.wps = fs ? { FileSystem: fs } : undefined;
  if (fs === null) {
    delete globalThis.wps;
  }
  try {
    return fn();
  } finally {
    if (prev === undefined) {
      delete globalThis.wps;
    } else {
      globalThis.wps = prev;
    }
  }
}

test("insert 在链接缺少路径但目标工作簿已打开时，自动补全完整路径", () => {
  const sheet = makeSheet("Sheet1");
  const cell = makeCell("B2");
  const target = makeWorkbook("B表.xlsx", "D:\\资料\\B表.xlsx", [sheet]);
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\资料\\A表.xlsx", [sheet]), target],
    sheet,
    cell
  });
  const result = withApp(app, () => Adapter.createWpsBackend().insert(absLinkWithNoPath(), "auto"));
  assert.equal(result.method, "hyperlink");
  assert.equal(result.address, "D:\\资料\\B表.xlsx#'sheet2'!A1");
  assert.equal(sheet.addCalls[0].address, "D:\\资料\\B表.xlsx");
  assert.equal(sheet.addCalls[0].subAddress, "'sheet2'!A1");
});

test("insert 路径补全后显示文本仍取当前单元格原内容", () => {
  const sheet = makeSheet("Sheet1");
  const cell = makeCell("B2", "看明细");
  const target = makeWorkbook("B表.xlsx", "D:\\资料\\B表.xlsx", [sheet]);
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\资料\\A表.xlsx", [sheet]), target],
    sheet,
    cell
  });
  const result = withApp(app, () => Adapter.createWpsBackend().insert(absLinkWithNoPath(), "auto"));
  assert.equal(result.displayText, "看明细");
  assert.equal(sheet.addCalls[0].text, "看明细");
  assert.equal(cell.Formula, undefined);
});

test("insert 目标工作簿找不到时不强改地址，仍按传入链接写入", () => {
  const sheet = makeSheet("Sheet1");
  const cell = makeCell("B2");
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\资料\\A表.xlsx", [sheet])],
    sheet,
    cell
  });
  const result = withApp(app, () => Adapter.createWpsBackend().insert(absLinkWithNoPath(), "auto"));
  assert.equal(result.address, "B表.xlsx#'sheet2'!A1");
});

test("pickLocalFile 通过 FileDialog 返回完整路径与文件名", () => {
  const app = makeApp({ books: [] });
  app.FileDialog = () => ({
    Filters: { Clear() {}, Add() {} },
    Show() {
      return -1;
    },
    SelectedItems: {
      Count: 1,
      Item() {
        return "D:\\资料\\阿玛尼绒布袋尺寸.xls";
      }
    }
  });
  const picked = withApp(app, () => Adapter.createWpsBackend().pickLocalFile());
  assert.deepEqual(picked, {
    supported: true,
    path: "D:\\资料\\阿玛尼绒布袋尺寸.xls",
    name: "阿玛尼绒布袋尺寸.xls"
  });
});

test("pickLocalFile 的文件对话框从当前工作簿所在目录开始", () => {
  const book = makeWorkbook("A表.xlsx", "D:\\program\\A表.xlsx", []);
  const app = makeApp({ books: [book] });
  const dialog = makeFileDialog();
  app.FileDialog = () => dialog;
  withApp(app, () => Adapter.createWpsBackend().pickLocalFile());
  assert.equal(dialog.InitialFileName, "D:\\program\\");
});

test("pickLocalFile 在当前工作簿位于盘符根目录时保留根路径分隔符", () => {
  const book = makeWorkbook("A表.xlsx", "D:\\A表.xlsx", []);
  const app = makeApp({ books: [book] });
  const dialog = makeFileDialog();
  app.FileDialog = () => dialog;
  withApp(app, () => Adapter.createWpsBackend().pickLocalFile());
  assert.equal(dialog.InitialFileName, "D:\\");
});

test("pickLocalFile 只有 Path 属性时也能取到当前目录", () => {
  const app = makeApp({ books: [], activeBook: { Name: "A表.xlsx", FullName: "", Path: "D:\\program" } });
  const dialog = makeFileDialog();
  app.FileDialog = () => dialog;
  withApp(app, () => Adapter.createWpsBackend().pickLocalFile());
  assert.equal(dialog.InitialFileName, "D:\\program\\");
});

test("pickLocalFile 拿不到当前工作簿路径时不设置初始目录", () => {
  const app = makeApp({ books: [] });
  const dialog = makeFileDialog();
  app.FileDialog = () => dialog;
  withApp(app, () => Adapter.createWpsBackend().pickLocalFile());
  assert.equal(dialog.InitialFileName, undefined);
});

test("pickLocalFile 取消选择时返回空路径且标记接口可用", () => {
  const app = makeApp({ books: [] });
  app.FileDialog = () => ({
    Filters: { Clear() {}, Add() {} },
    Show() {
      return 0;
    },
    SelectedItems: { Count: 0, Item() {} }
  });
  const picked = withApp(app, () => Adapter.createWpsBackend().pickLocalFile());
  assert.deepEqual(picked, { supported: true, path: "", name: "" });
});

test("pickLocalFile 在 FileDialog 不可用时回退 GetOpenFilename", () => {
  const app = makeApp({ books: [] });
  app.GetOpenFilename = () => "D:\\资料\\B表.xlsx";
  const picked = withApp(app, () => Adapter.createWpsBackend().pickLocalFile());
  assert.equal(picked.supported, true);
  assert.equal(picked.path, "D:\\资料\\B表.xlsx");
  assert.equal(picked.name, "B表.xlsx");
});

test("readLocalFile 将 FileSystem 二进制字符串转为字节数组", () => {
  const fs = {
    readAsBinaryString(path) {
      assert.equal(path, "D:\\资料\\B表.xlsx");
      return String.fromCharCode(0x50, 0x4b, 0x03, 0x04);
    }
  };
  const bytes = withWpsFs(fs, () => Adapter.createWpsBackend().readLocalFile("D:\\资料\\B表.xlsx"));
  assert.deepEqual(Array.from(bytes), [0x50, 0x4b, 0x03, 0x04]);
});

test("readLocalFile 兼容返回 Uint8Array 的 ReadFileAsArrayBuffer 接口", () => {
  const fs = {
    ReadFileAsArrayBuffer() {
      return new Uint8Array([1, 2, 3]);
    }
  };
  const bytes = withWpsFs(fs, () => Adapter.createWpsBackend().readLocalFile("D:\\a.xls"));
  assert.deepEqual(Array.from(bytes), [1, 2, 3]);
});

test("readLocalFile 无 FileSystem 接口时抛出可读错误", () => {
  assert.throws(
    () => withWpsFs(null, () => Adapter.createWpsBackend().readLocalFile("D:\\a.xlsx")),
    /不支持直接读取本地文件/
  );
});

test("readLocalFile 文件内容为空时报错", () => {
  const fs = { readAsBinaryString: () => "" };
  assert.throws(
    () => withWpsFs(fs, () => Adapter.createWpsBackend().readLocalFile("D:\\a.xlsx")),
    /文件内容为空/
  );
});

test("prepareLink targetKind=file 写入单元格时 SubAddress 留空", () => {
  const sheet = makeSheet("Sheet1");
  const cell = makeCell("B2", "看文档");
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\资料\\A表.xlsx", [sheet])],
    sheet,
    cell
  });
  const link = Core.prepareLink({
    bookName: "B表.docx",
    bookPath: "D:\\资料\\B表.docx",
    targetKind: "file",
    displayText: "B表.docx",
    options: { flavor: "wps", includeExtension: true, absolutePath: true, alwaysQuoteSheet: true }
  });
  const result = withApp(app, () => Adapter.createWpsBackend().insert(link, "auto"));
  assert.equal(result.targetKind, "cell");
  assert.equal(result.address, "D:\\资料\\B表.docx");
  assert.equal(result.displayText, "看文档");
  assert.equal(sheet.addCalls.length, 1);
  assert.equal(sheet.addCalls[0].address, "D:\\资料\\B表.docx");
  assert.equal(sheet.addCalls[0].subAddress, "");
  assert.equal(sheet.addCalls[0].text, "看文档");
});

test("activeCellInfo 选中图片时返回 shape，而不是旧单元格", () => {
  const sheet = makeSheet("Sheet1");
  const cell = makeCell("B2", "跳转到明细");
  const shape = { Name: "Picture 1", Type: 13, Hyperlink: null };
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\资料\\A表.xlsx", [sheet])],
    sheet,
    cell,
    selection: shape
  });
  const info = withApp(app, () => Adapter.createWpsBackend().activeCellInfo());
  assert.equal(info.kind, "shape");
  assert.equal(info.address, "图片「Picture 1」");
  assert.equal(info.text, "");
  assert.equal(info.shapeName, "Picture 1");
});

test("activeCellInfo 兼容 Selection 为 ShapeRange 的情况", () => {
  const sheet = makeSheet("Sheet1");
  const shape = { Name: "Picture 2", Type: 13, Hyperlink: null };
  const shapeRange = { Count: 1, Item() { return shape; } };
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\资料\\A表.xlsx", [sheet])],
    sheet,
    cell: makeCell("A1", ""),
    selection: shapeRange
  });
  const info = withApp(app, () => Adapter.createWpsBackend().activeCellInfo());
  assert.equal(info.kind, "shape");
  assert.equal(info.address, "图片「Picture 2」");
});

test("insert 选中图片时把超链接写到图片，不动旧单元格", () => {
  const sheet = makeSheet("Sheet1");
  const cell = makeCell("A1", "");
  const shape = { Name: "Picture 1", Type: 13, Hyperlink: null };
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\资料\\A表.xlsx", [sheet])],
    sheet,
    cell,
    selection: shape
  });
  const result = withApp(app, () => Adapter.createWpsBackend().insert(linkFor(), "auto"));
  assert.equal(result.targetKind, "shape");
  assert.equal(result.targetName, "Picture 1");
  assert.equal(result.cellAddress, "图片「Picture 1」");
  assert.equal(result.address, "B表.xlsx#'sheet2'!A1");
  assert.equal(sheet.addCalls.length, 1);
  assert.equal(sheet.addCalls[0].anchor, shape);
  assert.equal(sheet.addCalls[0].address, "B表.xlsx");
  assert.equal(sheet.addCalls[0].subAddress, "'sheet2'!A1");
  assert.equal(sheet.addCalls[0].text, "");
  assert.equal(cell.Value2, "");
  assert.equal(cell.Formula, undefined);
});

test("insert 图片已有 Hyperlink 对象时直接改 Address/SubAddress", () => {
  const sheet = makeSheet("Sheet1");
  const shape = {
    Name: "Picture 9",
    Type: 13,
    Hyperlink: { Address: "", SubAddress: "" }
  };
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\资料\\A表.xlsx", [sheet])],
    sheet,
    cell: makeCell("A1", ""),
    selection: shape
  });
  const result = withApp(app, () => Adapter.createWpsBackend().insert(linkFor(), "auto"));
  assert.equal(result.method, "hyperlink");
  assert.equal(shape.Hyperlink.Address, "B表.xlsx");
  assert.equal(shape.Hyperlink.SubAddress, "'sheet2'!A1");
  assert.equal(sheet.addCalls.length, 0);
});

test("insert 图片目标是 Word 文档时写入完整路径且无 SubAddress", () => {
  const sheet = makeSheet("Sheet1");
  const shape = { Name: "Picture 1", Type: 13, Hyperlink: null };
  const app = makeApp({
    books: [makeWorkbook("A表.xlsx", "D:\\资料\\A表.xlsx", [sheet])],
    sheet,
    cell: makeCell("A1", ""),
    selection: shape
  });
  const link = Core.prepareLink({
    bookName: "B表.docx",
    bookPath: "D:\\资料\\B表.docx",
    targetKind: "file",
    displayText: "B表.docx",
    options: { flavor: "wps", includeExtension: true, absolutePath: true, alwaysQuoteSheet: true }
  });
  const result = withApp(app, () => Adapter.createWpsBackend().insert(link, "auto"));
  assert.equal(result.targetKind, "shape");
  assert.equal(result.address, "D:\\资料\\B表.docx");
  assert.equal(sheet.addCalls[0].anchor, shape);
  assert.equal(sheet.addCalls[0].address, "D:\\资料\\B表.docx");
  assert.equal(sheet.addCalls[0].subAddress, "");
});

test("listWordDocs 从 wps.WpsApplication 读取已打开的 Word 文档", () => {
  const doc = { Name: "报告.docx", FullName: "D:\\资料\\报告.docx" };
  const prevWindow = globalThis.window;
  const prevWps = globalThis.wps;
  globalThis.window = {
    Application: makeApp({ books: [] }),
  };
  globalThis.wps = {
    WpsApplication() {
      return { Documents: { Count: 1, Item: () => doc } };
    }
  };
  try {
    const docs = Adapter.createWpsBackend().listWordDocs();
    assert.deepEqual(docs, [
      {
        key: "wordopen:d:\\资料\\报告.docx",
        kind: "word",
        name: "报告.docx",
        fullPath: "D:\\资料\\报告.docx",
        active: false
      }
    ]);
  } finally {
    if (prevWindow === undefined) {
      delete globalThis.window;
    } else {
      globalThis.window = prevWindow;
    }
    if (prevWps === undefined) {
      delete globalThis.wps;
    } else {
      globalThis.wps = prevWps;
    }
  }
});
