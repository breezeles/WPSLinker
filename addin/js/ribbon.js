// 自定义功能区回调：在 WPS 表格 / WPS 文字中新增“超链接书签”选项卡与“书签面板”按钮

// 没有 GetTaskPane 接口的宿主（部分 WPS 文字版本）用内存缓存实现显示/隐藏切换
var taskPaneCache = {};

/**
 * 判断当前加载项运行在 WPS 文字还是 WPS 表格中。
 * 安装脚本会把同一套文件复制到 WPSLinker_<版本>（表格）与 WPSLinkerWord_<版本>（文字），
 * 优先按目录名判断，拿不到目录名时再探测 WPS 接口。
 * @returns {boolean} true 表示 WPS 文字（Writer）
 */
function isWordHost() {
  try {
    var url = GetUrlPath();
    if (/WPSLinkerWord/i.test(url)) {
      return true;
    }
    if (/WPSLinker_\d/i.test(url)) {
      return false;
    }
  } catch (e) {
    // 忽略
  }
  try {
    if (typeof window !== "undefined" && window.Application) {
      var name = String(window.Application.Name || "");
      if (/writer|word|文字/i.test(name)) {
        return true;
      }
    }
  } catch (e2) {
    // 忽略
  }
  try {
    if (typeof wps !== "undefined" && wps && typeof wps.WpsApplication === "function") {
      var wordApp = wps.WpsApplication();
      if (wordApp) {
        var hasDoc = false;
        try {
          hasDoc = !!wordApp.ActiveDocument;
        } catch (e3) {
          hasDoc = false;
        }
        if (hasDoc) {
          return true;
        }
      }
    }
  } catch (e4) {
    // 忽略
  }
  return false;
}

/**
 * 加载项初始化回调（ribbon.xml 中 onLoad="OnAddinLoad"）。
 * @param {Object} ribbonUI WPS 传入的功能区对象
 * @returns {boolean}
 */
function OnAddinLoad(ribbonUI) {
  var app = getTaskPaneApp();
  if (!app) {
    return true;
  }
  try {
    if (typeof app.ribbonUI !== "object") {
      app.ribbonUI = ribbonUI;
    }
    if (typeof app.Enum !== "object") {
      app.Enum = WPS_Enum;
    }
  } catch (e) {
    // 初始化失败不阻塞功能区加载
  }
  return true;
}

/** 取得当前宿主（表格 / 文字）的 Application 对象（兼容不同 WPS 版本）。 */
function getTaskPaneApp() {
  try {
    if (window.Application) {
      return window.Application;
    }
  } catch (e) {
    // 继续尝试 wps 入口
  }
  try {
    if (typeof wps !== "undefined" && wps) {
      if (isWordHost()) {
        if (typeof wps.WpsApplication === "function") {
          var wordApp = wps.WpsApplication();
          if (wordApp) {
            return wordApp;
          }
        }
      } else {
        if (typeof wps.EtApplication === "function") {
          var etApp = wps.EtApplication();
          if (etApp) {
            return etApp;
          }
        }
        if (typeof wps.WpsApplication === "function") {
          var fallbackWord = wps.WpsApplication();
          if (fallbackWord) {
            return fallbackWord;
          }
        }
      }
      if (wps.Application) {
        return typeof wps.Application === "function" ? wps.Application() : wps.Application;
      }
    }
  } catch (e2) {
    return null;
  }
  return null;
}

function getPluginStorage(app) {
  try {
    if (app && app.PluginStorage) {
      return app.PluginStorage;
    }
  } catch (e) {
    // 继续尝试 wps.PluginStorage
  }
  try {
    if (typeof wps !== "undefined" && wps && wps.PluginStorage) {
      return wps.PluginStorage;
    }
  } catch (e2) {
    // 忽略
  }
  return null;
}

/**
 * 打开或隐藏书签任务窗格。
 * 首次点击创建任务窗格并记住 ID；再次点击在显示/隐藏之间切换。
 * @returns {boolean}
 */
function toggleTaskPane() {
  var word = isWordHost();
  var paneKey = word ? "wpslinker_word_taskpane_id" : "wpslinker_taskpane_id";
  var pagePath = word ? "/ui/word-taskpane.html" : "/ui/taskpane.html";
  var app = getTaskPaneApp();
  if (!app) {
    alert("未检测到 WPS " + (word ? "文字" : "表格") + "环境，请确认加载项已在 WPS 中启用。");
    return false;
  }

  var storage = getPluginStorage(app);
  var paneId = null;
  if (storage) {
    try {
      paneId = storage.getItem(paneKey);
    } catch (e) {
      paneId = null;
    }
  }

  if (paneId && paneId !== "0") {
    var existing = null;
    if (typeof app.GetTaskPane === "function") {
      try {
        existing = app.GetTaskPane(paneId);
      } catch (e2) {
        existing = null;
      }
    } else if (taskPaneCache[paneKey] && taskPaneCache[paneKey].ID === paneId) {
      existing = taskPaneCache[paneKey];
    }
    if (existing) {
      try {
        existing.Visible = !existing.Visible;
        return true;
      } catch (e3) {
        // 继续走“重新创建”的流程
      }
    }
    // 旧 ID 已失效（例如 WPS 重启后），清空后重新创建
    if (storage) {
      try {
        storage.setItem(paneKey, "");
      } catch (e4) {
        // 忽略
      }
    }
  }

  var pane = app.CreateTaskPane(GetUrlPath() + pagePath);
  if (!pane) {
    alert("创建书签面板失败，请重启 WPS 后重试。");
    return false;
  }
  taskPaneCache[paneKey] = pane;
  if (storage) {
    try {
      storage.setItem(paneKey, pane.ID);
    } catch (e5) {
      // 忽略
    }
  }
  try {
    pane.Width = 380;
  } catch (e6) {
    // 个别版本不允许设置宽度，使用默认宽度即可
  }
  try {
    pane.Visible = true;
  } catch (e7) {
    // 忽略
  }
  return true;
}

/**
 * 功能区按钮点击回调（ribbon.xml 中 onAction="OnAction"）。
 * @param {Object} control 被点击的控件，control.Id 为 ribbon.xml 中的 id
 * @returns {boolean}
 */
function OnAction(control) {
  var id = control && control.Id;
  switch (id) {
    case "btnBookmarkPane":
      try {
        toggleTaskPane();
      } catch (err) {
        alert("打开书签面板失败：" + err);
      }
      break;
    default:
      break;
  }
  return true;
}

/** 功能区按钮图标（ribbon.xml 中 getImage="GetImage"）。 */
function GetImage(control) {
  return "images/bookmark.svg";
}

/** 按钮是否可用。 */
function OnGetEnabled(control) {
  return true;
}

/** 按钮是否可见。 */
function OnGetVisible(control) {
  return true;
}
