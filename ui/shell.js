/**
 * 标书工具箱 - 标书宏式骨架公共脚本 v1.0
 * 依赖 common.js（提供 UI.status/progress/busy/freeze/batch/once）。
 * 纯 ES5，兼容 WPS 内嵌浏览器。
 *
 * 提供：
 *  - Shell.init()            页面加载后调用：绑定卡片折叠、分段切换、色板、步进器
 *  - Shell.segVal(id)        读取分段控件当前选中值
 *  - Shell.setSeg(id,value)  程序设置分段选中值
 *  - Shell.checks(prefix,n)  读取一组 checkbox 选中项的序号
 *  - Shell.summary(html)     更新底部配置摘要
 *  - Shell.busyUntil(fn)     单次执行并自动恢复按钮态
 */
var Shell = {
  /** 页面初始化：自动绑定所有卡片/分段/色板/步进器 */
  init: function () {
    Shell.bindCards();
    Shell.bindSegs();
    Shell.bindColors();
    Shell.bindSteppers();
  },

  /** 卡片折叠：点击 card-hd 切换 .open；带 data-open="0" 的默认收起 */
  bindCards: function () {
    var cards = document.querySelectorAll('.card');
    for (var i = 0; i < cards.length; i++) {
      (function (c) {
        var defOpen = c.getAttribute('data-open') !== '0';
        c.className = c.className.replace(/\s*\bopen\b\s*/g, '') + (defOpen ? ' open' : '');
        var hd = c.querySelector('.card-hd');
        if (hd) hd.onclick = function () {
          c.className = c.className.indexOf('open') >= 0
            ? c.className.replace(/\s*\bopen\b/, '')
            : c.className + ' open';
        };
      })(cards[i]);
    }
  },

  /** 分段切换：点击 .seg-btn 切换 active，并派发 onchange（若有） */
  bindSegs: function () {
    var segs = document.querySelectorAll('.seg');
    for (var i = 0; i < segs.length; i++) {
      (function (sg) {
        var bs = sg.querySelectorAll('.seg-btn');
        for (var j = 0; j < bs.length; j++) {
          (function (b) {
            b.onclick = function () {
              for (var k = 0; k < bs.length; k++) bs[k].className = 'seg-btn';
              b.className = 'seg-btn active';
              if (typeof sg.onchange === 'function') sg.onchange();
              if (typeof b.getAttribute('data-act') === 'string' && b.getAttribute('data-act')) {
                try { eval(b.getAttribute('data-act')); } catch (e) {}
              }
            };
          })(bs[j]);
        }
      })(segs[i]);
    }
  },

  /** 读取分段选中值 */
  segVal: function (id) {
    var sg = document.getElementById(id);
    if (!sg) return '';
    var b = sg.querySelector('.seg-btn.active');
    return b ? (b.getAttribute('data-v') || '') : '';
  },

  /** 程序设置分段选中值 */
  setSeg: function (id, value) {
    var sg = document.getElementById(id);
    if (!sg) return;
    var bs = sg.querySelectorAll('.seg-btn');
    for (var i = 0; i < bs.length; i++) {
      if ((bs[i].getAttribute('data-v') || '') === String(value)) bs[i].className = 'seg-btn active';
      else bs[i].className = 'seg-btn';
    }
    if (typeof sg.onchange === 'function') sg.onchange();
  },

  /** 读取一组 checkbox：prefix-1 ... prefix-n 中被勾选的序号数组 */
  checks: function (prefix, n) {
    var out = [];
    for (var i = 1; i <= n; i++) {
      var el = document.getElementById(prefix + '-' + i);
      if (el && el.checked) out.push(String(i));
    }
    return out;
  },

  /** 更新底部摘要 */
  summary: function (html) {
    var el = document.getElementById('summary');
    if (el) el.innerHTML = html;
  },

  /** 便捷：把摘要中的「已启用 N 项」按卡片 tag 统计后显示 */
  refreshSummary: function (text) {
    var el = document.getElementById('summary');
    if (!el) return;
    var n = 0, tags = document.querySelectorAll('.card-tag.on');
    n = tags.length;
    el.innerHTML = (text || '当前配置') + (n ? ' · <b>已启用 ' + n + ' 项</b>' : ' · 未启用任何处理项');
  },

  /** 单次执行：禁用底部按钮，完成后恢复（配合 UI.once/batch 内部 busy 使用） */
  busyUntil: function (btn, fn) {
    if (!btn || btn.disabled) return;
    btn.disabled = true;
    var done = function () { if (btn) btn.disabled = false; };
    try { fn(done); } catch (e) { done(); throw e; }
  },

  /** 绑定色板（复用 common.js 的 chipsHTML 生成的 .ck） */
  bindColors: function () {
    if (typeof UI !== 'undefined' && UI.bindColors) UI.bindColors();
  },
  bindSteppers: function () {
    if (typeof UI !== 'undefined' && UI.bindSteppers) UI.bindSteppers();
  }
};

document.addEventListener('DOMContentLoaded', function () {
  Shell.init();
});
