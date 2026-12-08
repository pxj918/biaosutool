/**
 * 标书工具箱 - 调度层
 * ribbon.xml 的 onAction / onLoad / getImage 统一在此分发。
 * ES5 语法；无会员限制，所有按钮始终可用。
 */

/** ribbon.xml 回调入口（全局函数）：任何异常都给出可见提示，不静默失败 */
function OnAction(control) {
  try { Ribbon.OnAction(control); }
  catch (e) {
    try { Utils.alert('按钮执行失败：' + (e.message || e)); }
    catch (e2) { alert('按钮执行失败：' + (e.message || e)); }
  }
}
function OnAddinLoad(ribbonUI) {
  if (ribbonUI) { try { Ribbon.ribbonUI = ribbonUI; } catch (e) {} }
  return true;
}
function GetImage(control) {
  var id = '';
  try { id = control.Id; } catch (e) {}
  if (!id) { try { id = control.id; } catch (e2) {} }
  return 'icons/' + id + '.png';
}

var Ribbon = {
  tp: null,

  /**
   * 任务窗格默认宽度（px）。
   * 收费版固定 700 且锁死 MinWidth，显得很宽、拖不小；这里默认 440，
   * 并把最小宽度下限放开（见 showTaskPane），用户可拖动窗格左边缘自由调节。
   * 需要更大默认值时，可在控制台设置 window.BIAOSU_PANE_WIDTH = 数字。
   */
  defaultPaneWidth: function () {
    var w = 440;
    try {
      if (typeof window !== 'undefined' && window && parseInt(window.BIAOSU_PANE_WIDTH, 10) > 0) {
        w = parseInt(window.BIAOSU_PANE_WIDTH, 10);
      }
    } catch (e) {}
    if (w < 280) w = 280;
    if (w > 1200) w = 1200;
    return w;
  },

  /** 按钮 -> 面板页面映射 */
  PAGES: {
    btnImage: 'ui/image.html',
    btnTable: 'ui/table.html',
    btnChart: 'ui/chart.html',
    btnNumber: 'ui/number.html',
    btnClean: 'ui/clean.html',
    btnInsert: 'ui/insert.html',
    btnExport: 'ui/export.html',
    btnConvenient: 'ui/convenient.html',
    btnWtz: 'ui/wtz.html',
    btnMarkdown: 'ui/markdown.html',
    btnCompress: 'ui/compress.html',
    btnUpdate: 'ui/update.html'
  },

  OnAction: function (control) {
    var id = '';
    try { id = control.Id; } catch (e) {}
    if (!id) { try { id = control.id; } catch (e2) {} }

    if (Ribbon.PAGES[id]) {
      Ribbon.showTaskPane(Ribbon.PAGES[id], Ribbon.defaultPaneWidth());
      return;
    }
    if (id === 'btnManual') {
      Ribbon.showManual();
      return;
    }
    Utils.alert('未定义的操作：' + id);
  },

  /** 拼接页面 URL（统一用 /，避免重复分隔符） */
  pageUrl: function (path, page) {
    var p = String(path).replace(/\\/g, '/');
    if (p.charAt(p.length - 1) !== '/') { p += '/'; }
    return p + String(page).replace(/\\/g, '/');
  },

  /** 打开（或切换）右侧任务窗格：多形式重试 + 失败可见，杜绝白屏无提示 */
  showTaskPane: function (page, width) {
    var url = '', lastErr = '';
    try {
      var path = Utils.getAddinPath();
      if (!path) {
        Utils.alert('无法定位加载项目录。请检查 publish.xml 是否指向 BiaoShuToolbox_1.0.0，并重启 WPS。');
        return;
      }
      url = Ribbon.pageUrl(path, page);
      // 有的 WPS 版本只认纯路径，有的只认 file:///；两种都试
      var tries = [url];
      if (url.indexOf('file:///') !== 0) { tries.push('file:///' + url.replace(/^\/+/, '')); }
      var pane = null, used = url;
      for (var t = 0; t < tries.length; t++) {
        try {
          pane = wps.CreateTaskPane(tries[t]);
          if (pane) { used = tries[t]; break; }
        } catch (et) { lastErr = et && et.message ? et.message : String(et); }
      }
      if (!pane) { throw new Error(lastErr || 'CreateTaskPane 返回空对象'); }
      Ribbon.closeTaskPane();          // 新窗格创建成功后再关旧的，失败时不影响现有窗格
      pane.Visible = true;
      Ribbon.tp = pane;
      Ribbon.lastUrl = used;
      if (width) {
        // 关键：MinWidth 只设一个很小的下限（不再等于 width），否则窗格被锁死、无法拖动调节。
        // WPS 原生支持拖动任务窗格左边缘调整宽度，下限放开后即可自由缩放。
        var minW = 280;
        var applyWidth = function () {
          try { pane.MinWidth = minW; } catch (e) {}
          try { pane.Width = width; } catch (e) {}
        };
        applyWidth();
        setTimeout(applyWidth, 200);
        setTimeout(applyWidth, 600);
      }
    } catch (e) {
      Utils.alert('创建侧边栏失败：' + (e.message || e) +
        '\n页面：' + url + '\n可尝试关闭 WPS 后重新打开；若仍失败请检查 publish.xml。');
    }
  },

  closeTaskPane: function () {
    try {
      if (Ribbon.tp) { Ribbon.tp.Visible = false; Ribbon.tp = null; }
    } catch (e) {}
  },

  showManual: function () {
    var path = Utils.getAddinPath();
    try {
      wps.ShowDialog(Ribbon.pageUrl(path, 'ui/manual.html'), '使用说明', 560, 420, true);
    } catch (e) {
      Utils.alert('使用说明：请先打开一个文档，再点击功能区「标书工具箱」中的各功能按钮。');
    }
  }
};
