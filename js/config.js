/**
 * 标书工具箱 - 运行配置
 * 本地加载项：所有路径相对于加载项目录，不依赖任何服务器、无会员系统。
 * 注意：WPS 内嵌浏览器版本不一，document.currentScript / location.origin 不一定存在，
 *       这里用「扫描 script 标签 + location.href」多重兜底，绝不因取不到路径而白屏。
 */
(function () {
  'use strict';
  var src = '';
  try {
    var ss = document.getElementsByTagName('script');
    for (var i = ss.length - 1; i >= 0; i--) {
      var s = String(ss[i].src || '');
      if (/js[\/\\]config\.js(?:\?.*)?$/i.test(s)) { src = s; break; }
    }
  } catch (e) {}
  if (!src) {
    try { src = String(document.currentScript ? document.currentScript.src : ''); } catch (e1) {}
  }
  var base = '';
  if (src) {
    base = src.replace(/js[\/\\]config\.js(?:\?.*)?$/i, '');
  }
  if (!base || base === src) {
    try {
      var href = String(window.location.href || '').split('?')[0].split('#')[0];
      var slash = href.lastIndexOf('/');
      if (slash > 7) { base = href.substring(0, slash + 1); }
    } catch (e2) {}
  }
  if (base.charAt(base.length - 1) !== '/') { base += '/'; }
  window.TOOLBOX_CONFIG = { ADDON_BASE: base };
})();
