// 核心纯函数测试（Node 内置测试运行器）：node --test tests-addin
"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");

const Core = require("../addin/js/linker-core.js");
const XLSX = require("../addin/libs/xlsx.full.min.js");

const WPS_OPTIONS = { flavor: "wps", includeExtension: true, absolutePath: false, alwaysQuoteSheet: true };

function spec(overrides) {
  return Object.assign(
    {
      bookName: "B表.xlsx",
      bookPath: "D:\\资料\\B表.xlsx",
      sheet: "sheet2",
      target: "A1",
      targetKind: "cell",
      displayText: "",
      options: WPS_OPTIONS
    },
    overrides || {}
  );
}

test("normalizeCell 规范化大小写、$ 与空格", () => {
  assert.equal(Core.normalizeCell(" b2 "), "B2");
  assert.equal(Core.normalizeCell("$A$1"), "A1");
  assert.equal(Core.normalizeCell("aa10"), "AA10");
  assert.equal(Core.normalizeCell("XFD1048576"), "XFD1048576");
});

test("normalizeCell 拒绝空值与非法地址", () => {
  for (const bad of ["", "   ", "A0", "1A", "A", "AAAA1", "A10000000", "A1:B2", "A1!"]) {
    assert.throws(() => Core.normalizeCell(bad), /单元格|无效/, `应拒绝：${bad}`);
  }
  assert.throws(() => Core.normalizeCell(undefined), /不能为空/);
});

test("quoteSheetName 按需加引号并转义单引号", () => {
  assert.equal(Core.quoteSheetName("sheet2", false), "sheet2");
  assert.equal(Core.quoteSheetName("汇总", false), "汇总");
  assert.equal(Core.quoteSheetName("sheet2", true), "'sheet2'");
  assert.equal(Core.quoteSheetName("Sales Data", false), "'Sales Data'");
  assert.equal(Core.quoteSheetName("It's", false), "'It''s'");
  assert.equal(Core.quoteSheetName("A1", false), "'A1'");
  assert.throws(() => Core.quoteSheetName("  ", false), /不能为空/);
});

test("stripExtension 处理文件名与完整路径", () => {
  assert.equal(Core.stripExtension("B表.xlsx"), "B表");
  assert.equal(Core.stripExtension("D:\\资料\\B表.xlsx"), "D:\\资料\\B表");
  assert.equal(Core.stripExtension("/tmp/demo/B表.xlsx"), "/tmp/demo/B表");
  assert.equal(Core.stripExtension("无扩展名"), "无扩展名");
  assert.equal(Core.stripExtension(".hidden"), ".hidden");
});

test("buildAddress 生成 WPS / Excel 两种书签地址", () => {
  assert.equal(Core.buildAddress(spec()), "B表.xlsx#'sheet2'!A1");
  assert.equal(
    Core.buildAddress(spec({ options: { ...WPS_OPTIONS, alwaysQuoteSheet: false } })),
    "B表.xlsx#sheet2!A1"
  );
  assert.equal(
    Core.buildAddress(spec({ options: { ...WPS_OPTIONS, includeExtension: false } })),
    "B表#'sheet2'!A1"
  );
  assert.equal(
    Core.buildAddress(spec({ options: { ...WPS_OPTIONS, absolutePath: true } })),
    "D:\\资料\\B表.xlsx#'sheet2'!A1"
  );
  assert.equal(
    Core.buildAddress(spec({ options: { ...WPS_OPTIONS, flavor: "excel" }, sheet: "Sales Data" })),
    "[B表.xlsx]'Sales Data'!A1"
  );
});

test("buildAddress 支持定义名称并拒绝非法字符", () => {
  const def = spec({ targetKind: "name", target: "税率表" });
  assert.equal(Core.buildAddress(def), "B表.xlsx#税率表");
  assert.equal(
    Core.buildAddress(spec({ targetKind: "name", target: "Rate_2024", options: { ...WPS_OPTIONS, flavor: "excel" } })),
    "[B表.xlsx]Rate_2024"
  );
  assert.throws(() => Core.buildAddress(spec({ targetKind: "name", target: "a!b" })), /非法字符/);
  assert.throws(() => Core.buildAddress(spec({ targetKind: "name", target: "" })), /不能为空/);
});

test("buildAddress 缺少工作簿或工作表时报错", () => {
  assert.throws(() => Core.buildAddress(spec({ bookName: "  " })), /目标工作簿不能为空/);
  assert.throws(() => Core.buildAddress(spec({ sheet: "" })), /目标工作表不能为空/);
});

test("buildSplitParts 返回 Hyperlinks.Add 的拆分地址", () => {
  assert.deepEqual(Core.buildSplitParts(spec()), {
    bookAddress: "B表.xlsx",
    subAddress: "'sheet2'!A1"
  });
  assert.deepEqual(
    Core.buildSplitParts(spec({ options: { ...WPS_OPTIONS, flavor: "excel" }, sheet: "Sales Data" })),
    { bookAddress: "B表.xlsx", subAddress: "'Sales Data'!A1" }
  );
  assert.deepEqual(Core.buildSplitParts(spec({ targetKind: "name", target: "税率表" })), {
    bookAddress: "B表.xlsx",
    subAddress: "税率表"
  });
});

test("defaultDisplayText 优先自定义文本，否则生成 分表!单元格", () => {
  assert.equal(Core.defaultDisplayText(spec()), "sheet2!A1");
  assert.equal(Core.defaultDisplayText(spec({ displayText: "  去 sheet2 " })), "去 sheet2");
  assert.equal(Core.defaultDisplayText(spec({ targetKind: "name", target: "税率表" })), "税率表");
});

test("buildHyperlinkFormula 转义双引号", () => {
  assert.equal(
    Core.buildHyperlinkFormula("B表.xlsx#'sheet2'!A1", "sheet2!A1"),
    '=HYPERLINK("B表.xlsx#\'sheet2\'!A1","sheet2!A1")'
  );
  assert.equal(
    Core.buildHyperlinkFormula('B.xlsx#s!A1', '他说"好"'),
    '=HYPERLINK("B.xlsx#s!A1","他说""好""")'
  );
});

test("prepareLink 返回完整 PreparedLink", () => {
  const link = Core.prepareLink(spec());
  assert.equal(link.address, "B表.xlsx#'sheet2'!A1");
  assert.equal(link.bookAddress, "B表.xlsx");
  assert.equal(link.subAddress, "'sheet2'!A1");
  assert.equal(link.displayText, "sheet2!A1");
  assert.equal(link.formula, '=HYPERLINK("B表.xlsx#\'sheet2\'!A1","sheet2!A1")');
  assert.equal(link.spec.sheet, "sheet2");
});

test("prepareCatalog 为每个工作表生成一条链接", () => {
  const links = Core.prepareCatalog(
    { name: "B表.xlsx", fullPath: "D:\\资料\\B表.xlsx" },
    ["汇总", "Sales Data"],
    "b3",
    WPS_OPTIONS
  );
  assert.equal(links.length, 2);
  assert.equal(links[0].displayText, "汇总");
  assert.equal(links[0].address, "B表.xlsx#'汇总'!B3");
  assert.equal(links[1].displayText, "Sales Data");
  assert.equal(links[1].subAddress, "'Sales Data'!B3");
});

test("rebuildDisplay 只替换显示文本", () => {
  const base = Core.prepareLink(spec());
  const next = Core.rebuildDisplay(base, "点我");
  assert.equal(next.displayText, "点我");
  assert.equal(next.address, base.address);
  assert.equal(next.subAddress, base.subAddress);
  assert.equal(next.formula, '=HYPERLINK("B表.xlsx#\'sheet2\'!A1","点我")');
});

test("parseCellAddress / parseRangeAddress 行列换算", () => {
  assert.deepEqual(Core.parseCellAddress("B3"), { row: 3, col: 2, address: "B3" });
  assert.deepEqual(Core.parseCellAddress("AA1"), { row: 1, col: 27, address: "AA1" });
  assert.equal(Core.parseCellAddress("XFD1").col, 16384);
  assert.deepEqual(Core.parseRangeAddress("$A$1:$C$5"), {
    startRow: 1,
    startCol: 1,
    endRow: 5,
    endCol: 3
  });
  assert.deepEqual(Core.parseRangeAddress("B2"), { startRow: 2, startCol: 2, endRow: 2, endCol: 2 });
  assert.throws(() => Core.parseRangeAddress("A1:B2:C3"), /无法识别选区/);
  assert.throws(() => Core.parseRangeAddress("A1:B2,B3"), /无效的单元格地址/);
});

test("parseXlsxMeta 解析示例工作簿的隐藏表与定义名称", () => {
  // 优先使用仓库内固定样本，找不到时用 /tmp/demo 下的样本跳过
  const candidates = [
    path.join(__dirname, "fixtures", "B表.xlsx"),
    "/tmp/demo/B表.xlsx"
  ];
  const file = candidates.find((p) => fs.existsSync(p));
  if (!file) {
    test.skip("缺少 xlsx 样本文件");
    return;
  }
  const meta = Core.parseXlsxMeta(XLSX, new Uint8Array(fs.readFileSync(file)));
  const names = meta.sheets.map((s) => s.name);
  assert.ok(names.includes("sheet2"), `应包含 sheet2，实际：${names}`);
  assert.equal(meta.sheets.find((s) => s.name === "隐藏辅助").visible, false);
  assert.equal(meta.sheets.find((s) => s.name === "sheet2").visible, true);
  assert.ok(meta.definedNames.includes("税率表"), `应包含定义名称 税率表，实际：${meta.definedNames}`);
});

test("parseXlsxMeta 过滤工作表级名称与内置名称", () => {
  const fake = {
    read: () => ({
      SheetNames: ["A", "B"],
      Workbook: {
        Sheets: [{ Hidden: 0 }, { Hidden: 2 }],
        Names: [
          { Name: "税率表" },
          { Name: "_xlnm.Print_Area", Sheet: 0 },
          { Name: "局部名", Sheet: 0 },
          { Name: "坏#名" },
          { Name: "" }
        ]
      }
    })
  };
  const meta = Core.parseXlsxMeta(fake, new Uint8Array([1, 2, 3]));
  assert.deepEqual(meta.sheets, [
    { name: "A", visible: true, dimension: "" },
    { name: "B", visible: false, dimension: "" }
  ]);
  assert.deepEqual(meta.definedNames, ["税率表"]);
});

test("parseXlsxMeta 缺少库时给出明确错误", () => {
  assert.throws(() => Core.parseXlsxMeta(null, new Uint8Array()), /缺少 xlsx 解析库/);
});

test("targetKind=file 生成文档本身地址（无 # 子地址）", () => {
  const link = Core.prepareLink({
    bookName: "B表.docx",
    bookPath: "D:\\资料\\B表.docx",
    targetKind: "file",
    displayText: "",
    options: { flavor: "wps", includeExtension: true, absolutePath: true, alwaysQuoteSheet: true }
  });
  assert.equal(link.address, "D:\\资料\\B表.docx");
  assert.equal(link.bookAddress, "D:\\资料\\B表.docx");
  assert.equal(link.subAddress, "");
  assert.equal(link.displayText, "B表.docx");
  assert.equal(link.formula, '=HYPERLINK("D:\\资料\\B表.docx","B表.docx")');
});

test("targetKind=file 无完整路径时退回文件名", () => {
  const link = Core.prepareLink({
    bookName: "B表.docx",
    bookPath: "",
    targetKind: "file",
    displayText: "打开文档",
    options: { flavor: "wps", includeExtension: true, absolutePath: true, alwaysQuoteSheet: true }
  });
  assert.equal(link.address, "B表.docx");
  assert.equal(link.subAddress, "");
  assert.equal(link.displayText, "打开文档");
});
