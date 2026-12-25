// 加载项公共工具函数

// 老版本 WPS 没有内置 wps.Enum，这里提供任务窗格停靠位置枚举兜底
var WPS_Enum = {
  msoCTPDockPositionLeft: 0,
  msoCTPDockPositionRight: 2
};

/**
 * 取得当前加载项所在目录的 URL（不含末尾斜杠），用于拼出任务窗格页面路径。
 * 例如：file:///C:/Users/xxx/AppData/Roaming/kingsoft/wps/jsaddons/WPSLinker_1.4.2
 */
function GetUrlPath() {
  var url = document.location.toString();
  if (url.indexOf("/") !== -1) {
    url = decodeURI(url);
    url = url.substring(0, url.lastIndexOf("/"));
  }
  return url;
}

/**
 * 通过 WPS 提供的接口执行一段脚本（示例工具，当前功能未使用）。
 * @param {string} param 需要执行的脚本/命令
 */
function shellExecuteByOAAssist(param) {
  if (typeof wps !== "undefined" && wps && wps.OAAssist) {
    wps.OAAssist.ShellExecute(param);
  }
}
