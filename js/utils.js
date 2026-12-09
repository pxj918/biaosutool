/**
 * 标书工具箱 - 公共工具类 Utils
 * 环境约束：ES5 语法（var/function，无 class/let/const/箭头函数）
 * 文档操作：wps.WpsApplication() 对象模型（与 VBA 一致）
 */
var Utils = {
  APP_NAME: '标书工具箱',
  CM_TO_POINTS: 28.3464567,

  getApplication: function () { return wps.WpsApplication(); },
  getDoc: function () {
    try { return Utils.getApplication().ActiveDocument; } catch (e) { return null; }
  },
  getSelection: function () {
    try { return Utils.getApplication().Selection; } catch (e) { return null; }
  },
  hasDoc: function () {
    var d = Utils.getDoc();
    return d !== null && d !== undefined;
  },

  /** 集合按序号取项：兼容 Item(i) 是方法或属性两种 WPS 版本（与标书宏一致） */
  item: function (collection, i) {
    if (!collection) { return null; }
    try { return collection.Item(i); } catch (e) {
      try { return collection(i); } catch (e2) { return null; }
    }
  },

  alert: function (msg, title) {
    try { wps.Api.Alert(String(msg), title || Utils.APP_NAME); }
    catch (e) { try { alert(msg); } catch (e2) {} }
  },
  inputBox: function (prompt, title, def) {
    try {
      var r = wps.Api.InputBox(String(prompt), title || Utils.APP_NAME, def || '');
      if (r === null || r === undefined || r === '') return null;
      return String(r);
    } catch (e) { return null; }
  },
  confirm: function (msg, title) {
    try { return wps.Api.MsgBox(String(msg), 4, title || Utils.APP_NAME) === 6; }
    catch (e) { return false; }
  },

  cmToPoints: function (cm) { return cm * Utils.CM_TO_POINTS; },

  /** 十六进制颜色转 WPS 颜色值（BGR 顺序），如 #FF0000 -> 255 */
  hexToWpsColor: function (hex) {
    hex = String(hex || '').replace(/^#/, '');
    if (!/^[0-9a-fA-F]{6}$/.test(hex)) return 0;
    var r = parseInt(hex.substring(0, 2), 16);
    var g = parseInt(hex.substring(2, 4), 16);
    var b = parseInt(hex.substring(4, 6), 16);
    return r + (g << 8) + (b << 16);
  },

  isBlankParagraph: function (para) {
    try {
      var t = para.Range.Text.replace(/[\r\a\u3000\s]/g, '');
      return t === '';
    } catch (e) { return false; }
  },
  isInTable: function (range) {
    try { return !!range.Information(12); } catch (e) { return false; }
  },
  hasSelection: function () {
    try {
      var s = Utils.getSelection();
      return s && s.Range && s.Range.Text && s.Range.Text.replace(/[\r\a]/g, '') !== '';
    } catch (e) { return false; }
  },

  /**
   * 统一的查找替换。
   * scoped=true 时 Wrap=0（wdFindStop，查找到 Range 末尾即停，严格限定选区）；
   * 默认 false 时 Wrap=1（wdFindContinue，全文循环），保持既有全文行为不变。
   */
  findReplace: function (range, findText, replText, wildcard, scoped) {
    try {
      var wrap = scoped ? 0 : 1;
      var f = range.Find;
      f.ClearFormatting();
      f.Replacement.ClearFormatting();
      f.Forward = true;
      f.Wrap = wrap;
      f.MatchWildcards = wildcard ? true : false;
      return f.Execute(findText, false, false, wildcard ? true : false,
        false, false, true, wrap, false, replText, 2) ? 1 : 0;
    } catch (e) { return 0; }
  },

  /** 取得加载项目录（带结尾斜杠）；多重清洗，避免路径错误导致任务窗格白屏 */
  getAddinPath: function () {
    var p = '';
    try {
      if (window.TOOLBOX_CONFIG && window.TOOLBOX_CONFIG.ADDON_BASE) {
        p = String(window.TOOLBOX_CONFIG.ADDON_BASE);
      }
    } catch (e) {}
    // 用 location.href 兜底：加载项页面的 URL 即加载项目录
    if (!p) {
      try {
        var href = String(window.location.href || '').split('?')[0].split('#')[0];
        var slash = href.lastIndexOf('/');
        if (slash > 7) p = href.substring(0, slash + 1);
      } catch (e2) {}
    }
    if (!p) return '';
    p = String(p).replace(/\\/g, '/');
    if (/^file:\/\/\//i.test(p)) {
      try { p = decodeURIComponent(p.substring(8)); } catch (e3) { p = p.substring(8); }
    }
    // 若兜底落在 ui/ 子目录或某个文件上，退回加载项根目录
    if (/\/ui\/$/i.test(p)) { p = p.replace(/\/ui\/$/i, '/'); }
    if (/\.(html?|js|xml)$/i.test(p)) {
      var q = p.lastIndexOf('/');
      p = q > 0 ? p.substring(0, q + 1) : '';
    }
    if (!p) return '';
    if (p.charAt(p.length - 1) !== '/') p += '/';
    return p;
  },

  /** 安全执行包装：返回数字=处理数量；false=用户取消；字符串=提示 */
  run: function (fn, actionName, done) {
    try {
      if (!Utils.hasDoc()) { Utils.alert('请先打开一个 WPS 文字文档。'); return; }
      var n = fn();
      if (n === false) return;
      var msg = (actionName || '操作') + '完成';
      if (typeof n === 'number') {
        msg += (n > 0 ? '，共处理 ' + n + ' 处。' : '，未找到符合条件的内容。');
      }
      if (done) { done(msg); } else { Utils.alert(msg); }
    } catch (e) {
      Utils.alert((actionName || '操作') + '失败：' + (e.message || e));
    }
  },

  /** 供面板调用：把结果写回面板状态区 */
  status: function (msg) {
    try {
      var el = document.getElementById('status');
      if (el) { el.innerHTML = msg; el.style.display = 'block'; }
    } catch (e) {}
  }
};
