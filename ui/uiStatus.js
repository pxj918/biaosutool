/**
 * UIStatus —— 页面内轻量状态条（ES5，自包含，无依赖）
 * 评分索引表面板专用：逻辑脚本通过 UIStatus.busy/done/warn/error/reset
 * 把一行反馈写进 #uiStatus，空内容时由 CSS(:empty) 自动隐藏。
 */
var UIStatus = (function () {
  function box() { return document.getElementById('uiStatus'); }

  function put(cls, msg, icon) {
    var b = box();
    if (!b) { return; }
    var text = (msg === null || msg === undefined) ? '' : String(msg);
    b.innerHTML = '<div class="ui-status-text ' + cls + '">' + (icon || '') + text + '</div>';
  }

  return {
    busy: function (m) { put('busy', m || '处理中…', ''); },
    done: function (m) { put('done', m, '✔ '); },
    warn: function (m) { put('warn', m, '！'); },
    error: function (m) { put('error', m, '✕ '); },
    reset: function () { var b = box(); if (b) { b.innerHTML = ''; } }
  };
})();
