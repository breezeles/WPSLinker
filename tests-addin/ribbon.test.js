// 功能区回调测试：在 vm 沙箱中加载 util.js + ribbon.js，模拟 WPS 调用
"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const ADDON_DIR = path.join(__dirname, "..", "addin");
const utilCode = fs.readFileSync(path.join(ADDON_DIR, "js", "util.js"), "utf8");
const ribbonCode = fs.readFileSync(path.join(ADDON_DIR, "js", "ribbon.js"), "utf8");

function loadRibbon(env) {
  const alerts = [];
  const storageData = new Map();
  const panes = new Map();
  let nextId = 1;
  const created = [];

  const storage = {
    getItem(key) {
      return storageData.has(key) ? storageData.get(key) : "";
    },
    setItem(key, value) {
      storageData.set(key, String(value));
    }
  };

  const app = env && env.app;
  if (app) {
    app.PluginStorage = app.PluginStorage || storage;
    if (!app.CreateTaskPane) {
      app.CreateTaskPane = (url) => {
        const id = "pane-" + nextId++;
        const pane = { ID: id, Visible: false, Width: 0, url };
        panes.set(id, pane);
        created.push({ url, pane });
        return pane;
      };
    }
    if (!app.GetTaskPane) {
      app.GetTaskPane = (id) => panes.get(id) || null;
    }
  }

  const sandbox = {
    window: env && env.noApp ? {} : { Application: app },
    wps: env && env.wps,
    alert: (msg) => alerts.push(String(msg)),
    document: {
      location:
        (env && env.location) ||
        "file:///C:/Users/test/AppData/Roaming/kingsoft/wps/jsaddons/WPSLinker_1.0.0/index.html"
    },
    console
  };
  sandbox.globalThis = sandbox;
  vm.createContext(sandbox);
  vm.runInContext(utilCode, sandbox, { filename: "util.js" });
  vm.runInContext(ribbonCode, sandbox, { filename: "ribbon.js" });

  return { sandbox, alerts, storage, panes, created, storageData };
}

test("GetUrlPath 从页面地址推导加载项目录", () => {
  const { sandbox } = loadRibbon({ app: {} });
  assert.equal(
    sandbox.GetUrlPath(),
    "file:///C:/Users/test/AppData/Roaming/kingsoft/wps/jsaddons/WPSLinker_1.0.0"
  );
});

test("OnAddinLoad 记录 ribbonUI 与枚举并返回 true", () => {
  const app = {};
  const { sandbox } = loadRibbon({ app });
  const ribbonUI = { InvalidateControl() {} };
  assert.equal(sandbox.OnAddinLoad(ribbonUI), true);
  assert.equal(app.ribbonUI, ribbonUI);
  assert.equal(typeof app.Enum, "object");
  assert.equal(app.Enum.msoCTPDockPositionLeft, 0);
});

test("OnAddinLoad 在无 Application 时不抛异常", () => {
  const { sandbox } = loadRibbon({ noApp: true });
  assert.equal(sandbox.OnAddinLoad({}), true);
});

test("toggleTaskPane 首次创建任务窗格，之后在显示/隐藏间切换", () => {
  const app = {};
  const { sandbox, created, storageData, alerts } = loadRibbon({ app });

  assert.equal(sandbox.toggleTaskPane(), true);
  assert.equal(created.length, 1);
  assert.equal(
    created[0].url,
    "file:///C:/Users/test/AppData/Roaming/kingsoft/wps/jsaddons/WPSLinker_1.0.0/ui/taskpane.html"
  );
  const pane = created[0].pane;
  assert.equal(pane.Visible, true);
  assert.equal(pane.Width, 380);
  assert.equal(storageData.get("wpslinker_taskpane_id"), "pane-1");

  assert.equal(sandbox.toggleTaskPane(), true);
  assert.equal(pane.Visible, false);
  assert.equal(created.length, 1);

  assert.equal(sandbox.toggleTaskPane(), true);
  assert.equal(pane.Visible, true);
  assert.equal(created.length, 1);
  assert.deepEqual(alerts, []);
});

test("toggleTaskPane 在任务窗格 ID 失效时重新创建", () => {
  const app = {};
  const { sandbox, created, storageData, storage } = loadRibbon({ app });
  sandbox.toggleTaskPane();
  const firstId = storageData.get("wpslinker_taskpane_id");

  // 模拟 WPS 重启：旧窗格不存在
  app.GetTaskPane = () => null;
  assert.equal(sandbox.toggleTaskPane(), true);
  assert.equal(created.length, 2);
  const secondId = storageData.get("wpslinker_taskpane_id");
  assert.notEqual(secondId, firstId);
  assert.equal(storage.getItem("wpslinker_taskpane_id"), secondId);
});

test("toggleTaskPane 在 GetTaskPane 抛异常时也能恢复", () => {
  const app = {};
  const { sandbox, created } = loadRibbon({ app });
  sandbox.toggleTaskPane();
  app.GetTaskPane = () => {
    throw new Error("无效 ID");
  };
  assert.equal(sandbox.toggleTaskPane(), true);
  assert.equal(created.length, 2);
});

test("toggleTaskPane 在无法设置宽度时仍能显示窗格", () => {
  const app = {};
  const { sandbox, created } = loadRibbon({ app });
  const origCreate = app.CreateTaskPane;
  app.CreateTaskPane = (url) => {
    const pane = origCreate(url);
    Object.defineProperty(pane, "Width", {
      set() {
        throw new Error("不支持设置宽度");
      }
    });
    return pane;
  };
  assert.equal(sandbox.toggleTaskPane(), true);
  assert.equal(created[0].pane.Visible, true);
});

test("toggleTaskPane 缺少 WPS 环境时提示并返回 false", () => {
  const { sandbox, alerts } = loadRibbon({ noApp: true });
  assert.equal(sandbox.toggleTaskPane(), false);
  assert.equal(alerts.length, 1);
  assert.match(alerts[0], /未检测到 WPS 表格环境/);
});

test("CreateTaskPane 返回空值时提示失败", () => {
  const app = { CreateTaskPane: () => null };
  const { sandbox, alerts } = loadRibbon({ app });
  assert.equal(sandbox.toggleTaskPane(), false);
  assert.match(alerts[0], /创建书签面板失败/);
});

test("OnAction 路由按钮点击，其它控件忽略", () => {
  const app = {};
  const { sandbox, created } = loadRibbon({ app });
  assert.equal(sandbox.OnAction({ Id: "btnBookmarkPane" }), true);
  assert.equal(created.length, 1);
  assert.equal(sandbox.OnAction({ Id: "otherButton" }), true);
  assert.equal(created.length, 1);
  assert.equal(sandbox.OnAction(null), true);
});

test("OnAction 捕获 toggle 异常并提示", () => {
  const app = {
    CreateTaskPane: () => {
      throw new Error("窗体服务不可用");
    }
  };
  const { sandbox, alerts } = loadRibbon({ app });
  assert.equal(sandbox.OnAction({ Id: "btnBookmarkPane" }), true);
  assert.match(alerts[0], /打开书签面板失败/);
});

test("GetImage / OnGetEnabled / OnGetVisible 返回期望值", () => {
  const { sandbox } = loadRibbon({ app: {} });
  assert.equal(sandbox.GetImage({ Id: "btnBookmarkPane" }), "images/bookmark.svg");
  assert.equal(sandbox.OnGetEnabled({ Id: "btnBookmarkPane" }), true);
  assert.equal(sandbox.OnGetVisible({ Id: "btnBookmarkPane" }), true);
});

test("ribbon.xml 声明的回调在 ribbon.js 中全部存在且按钮 id 被 OnAction 处理", () => {
  const xml = fs.readFileSync(path.join(ADDON_DIR, "ribbon.xml"), "utf8");
  const { sandbox } = loadRibbon({ app: {} });
  const callbacks = new Set();
  for (const m of xml.matchAll(/(?:onLoad|onAction|getEnabled|getVisible|getImage)="([^"]+)"/g)) {
    callbacks.add(m[1]);
  }
  assert.deepEqual([...callbacks].sort(), ["GetImage", "OnAction", "OnAddinLoad", "OnGetEnabled", "OnGetVisible"]);
  for (const name of callbacks) {
    assert.equal(typeof sandbox[name], "function", `缺少回调：${name}`);
  }
  for (const m of xml.matchAll(/<button[^>]*\bid="([^"]+)"/g)) {
    assert.match(ribbonCode, new RegExp('case "' + m[1] + '"'), `OnAction 未处理按钮：${m[1]}`);
  }
  assert.match(xml, /images\/bookmark\.svg|getImage="GetImage"/);
  assert.ok(fs.existsSync(path.join(ADDON_DIR, "images", "bookmark.svg")));
});


const WORD_LOCATION =
  "file:///C:/Users/test/AppData/Roaming/kingsoft/wps/jsaddons/WPSLinkerWord_1.3.0/index.html";

test("isWordHost 根据安装目录识别 WPS 文字宿主", () => {
  const word = loadRibbon({ app: {}, location: WORD_LOCATION });
  assert.equal(word.sandbox.isWordHost(), true);
  const et = loadRibbon({ app: {} });
  assert.equal(et.sandbox.isWordHost(), false);
});

test("文字宿主打开 word-taskpane.html 并使用独立窗格 ID", () => {
  const app = {};
  const { sandbox, created, storageData } = loadRibbon({ app, location: WORD_LOCATION });
  assert.equal(sandbox.toggleTaskPane(), true);
  assert.equal(created.length, 1);
  assert.equal(
    created[0].url,
    "file:///C:/Users/test/AppData/Roaming/kingsoft/wps/jsaddons/WPSLinkerWord_1.3.0/ui/word-taskpane.html"
  );
  assert.equal(storageData.get("wpslinker_word_taskpane_id"), "pane-1");
  assert.equal(storageData.has("wpslinker_taskpane_id"), false);
});

test("文字宿主缺少环境时提示未检测到 WPS 文字环境", () => {
  const { sandbox, alerts } = loadRibbon({ noApp: true, location: WORD_LOCATION });
  assert.equal(sandbox.toggleTaskPane(), false);
  assert.match(alerts[0], /未检测到 WPS 文字环境/);
});

test("文字宿主没有 window.Application 时回退 wps.WpsApplication", () => {
  const app = {};
  const { sandbox, created } = loadRibbon({
    app,
    noApp: true,
    location: WORD_LOCATION,
    wps: { WpsApplication: () => app }
  });
  assert.equal(sandbox.toggleTaskPane(), true);
  assert.equal(created.length, 1);
  assert.match(created[0].url, /ui\/word-taskpane\.html$/);
});

test("文字宿主缺少 GetTaskPane 时仍能在显示/隐藏间切换", () => {
  const app = {};
  const { sandbox, created } = loadRibbon({ app, location: WORD_LOCATION });
  delete app.GetTaskPane;
  assert.equal(sandbox.toggleTaskPane(), true);
  assert.equal(created.length, 1);
  const pane = created[0].pane;
  assert.equal(pane.Visible, true);
  assert.equal(sandbox.toggleTaskPane(), true);
  assert.equal(pane.Visible, false);
  assert.equal(sandbox.toggleTaskPane(), true);
  assert.equal(pane.Visible, true);
  assert.equal(created.length, 1);
});

test("安装脚本同时注册表格(et)与文字(wps)两个加载项", () => {
  const ps = fs.readFileSync(path.join(ADDON_DIR, "install.ps1"), "utf8");
  assert.match(ps, /Add-JsPluginEntry \$doc \$root \$addonName "et" \$folder/);
  assert.match(ps, /Add-JsPluginEntry \$doc \$root \$wordAddonName "wps" \$wordFolder/);
  assert.match(ps, /WPSLinkerWord/);
  assert.ok(fs.existsSync(path.join(ADDON_DIR, "ui", "taskpane.html")));
  assert.ok(fs.existsSync(path.join(ADDON_DIR, "ui", "word-taskpane.html")));
});
