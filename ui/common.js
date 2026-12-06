/**
 * 标书工具箱 - 面板公共脚本
 * 提供 Tab 切换、状态/进度反馈、分片异步执行器，以及"选择式"控件：
 * 字体/字号下拉、取色器+色板、步进器。
 * 全部 ES5 语法，兼容 WPS 内嵌浏览器。
 */

/* 常见字体（标书/公文常用） */
var FONT_LIST = [
  '宋体','黑体','仿宋','楷体','仿宋_GB2312','楷体_GB2312','新宋体',
  '微软雅黑','等线','等线 Light','华文中宋','华文仿宋','华文楷体','华文黑体',
  '方正书宋_GBK','方正小标宋简体','Arial','Times New Roman','Calibri'
];
/* 中文字号 → 磅值 */
var SIZE_LIST = [
  ['初号','42'],['小初','36'],['一号','26'],['小一','24'],['二号','22'],['小二','18'],
  ['三号','16'],['小三','15'],['四号','14'],['小四','12'],['五号','10.5'],['小五','9'],
  ['六号','7.5'],['小六','6.5'],['七号','5.5'],['八号','5']
];
/* 常用色板（label + hex） */
var COLOR_CHIPS = [
  ['黑','#000000'],['白','#FFFFFF'],['灰','#808080'],['银','#C0C0C0'],
  ['红','#FF0000'],['深红','#C00000'],['橙','#FF6600'],['黄','#FFFF00'],
  ['绿','#008000'],['亮绿','#00B050'],['青','#00B0F0'],['蓝','#0070C0'],
  ['深蓝','#1F4E9C'],['紫','#7030A0'],['浅蓝底','#D9E2F3'],['浅黄底','#FFF2CC']
];

var UI = {
  _app: null,

  app: function () {
    if (!UI._app) {
      try { UI._app = wps.WpsApplication(); } catch (e) {}
    }
    return UI._app;
  },

  /** 状态栏 */
  status: function (msg, type) {
    try {
      var el = document.getElementById('status');
      if (!el) return;
      el.innerHTML = msg;
      el.className = type || 'ok';
      el.style.display = 'block';
    } catch (e) {}
  },
  clearStatus: function () {
    try {
      var el = document.getElementById('status');
      if (el) { el.style.display = 'none'; el.innerHTML = ''; }
    } catch (e) {}
  },

  /** 进度条 cur/total */
  progress: function (cur, total) {
    try {
      var bar = document.getElementById('bar');
      var fill = document.getElementById('barFill');
      if (!bar || !fill) return;
      bar.style.display = 'block';
      fill.style.width = (total > 0 ? Math.round(cur / total * 100) : 0) + '%';
    } catch (e) {}
  },
  hideProgress: function () {
    try { var bar = document.getElementById('bar'); if (bar) bar.style.display = 'none'; } catch (e) {}
  },

  /** 按钮禁用态 */
  busy: function (on) {
    try {
      var btns = document.querySelectorAll('.btn,.execute');
      for (var i = 0; i < btns.length; i++) btns[i].disabled = !!on;
    } catch (e) {}
  },

  /** 屏幕刷新开关（性能关键） */
  freeze: function (on) {
    try { var a = UI.app(); if (a) a.ScreenUpdating = !on; } catch (e) {}
    try { var a2 = UI.app(); if (a2 && a2.Options) a2.Options.CheckSpellingAsYouType = !on; } catch (e) {}
  },

  /** 分片异步执行器：每片 30 个让出 UI 线程，进度实时更新 */
  batch: function (items, handler, name, done) {
    var total = items.length;
    if (!total) {
      UI.status((name || '操作') + '：未找到符合条件的内容。', 'ok');
      UI.hideProgress();
      if (done) done(0, 0);
      return;
    }
    var i = 0, n = 0, SIZE = 20;   // 批更小、让出更频繁，大文档也能看到进度
    UI.busy(true); UI.freeze(true);
    UI.status((name || '处理中') + ' 0/' + total + '，请勿滚动或编辑文档…', 'busy');
    UI.progress(0, total);
    function step() {
      var end = i + SIZE; if (end > total) end = total;
      for (; i < end; i++) {
        try { if (handler(items[i], i) !== false) n++; } catch (e) {}
      }
      UI.progress(i, total);
      UI.status((name || '处理中') + ' ' + i + '/' + total + '…', 'busy');
      if (i < total) setTimeout(step, 10);
      else {
        UI.freeze(false); UI.busy(false);
        setTimeout(function () {
          UI.hideProgress();
          UI.status((name || '操作') + '完成，共处理 ' + n + ' 处。', 'ok');
        }, 200);
        if (done) done(n, total);
      }
    }
    setTimeout(step, 30);
  },

  /** 单次操作，带反馈。不关闭屏幕更新，避免大文档时界面看起来像死机 */
  once: function (fn, name) {
    UI.busy(true);
    UI.status((name || '操作') + '中，请勿滚动或编辑文档…', 'busy');
    setTimeout(function () {
      var r;
      try { r = fn(); }
      catch (e) {
        UI.busy(false);
        UI.status((name || '操作') + '失败：' + (e.message || e), 'err');
        return;
      }
      UI.busy(false);
      if (r === false) { UI.clearStatus(); return; }
      var msg = (name || '操作') + '完成';
      msg += (typeof r === 'number') ? ('，共处理 ' + r + ' 处。') : '。';
      UI.status(msg, 'ok');
    }, 30);
  },

  /** 取选区文字 */
  selectedText: function () {
    try {
      var s = wps.WpsApplication().Selection;
      return s && s.Range ? String(s.Range.Text || '') : '';
    } catch (e) { return ''; }
  },

  /** Tab 切换 */
  tabs: function () {
    var ts = document.querySelectorAll('.tab');
    for (var i = 0; i < ts.length; i++) {
      (function (t) {
        t.onclick = function () {
          var all = document.querySelectorAll('.tab');
          for (var j = 0; j < all.length; j++) all[j].className = 'tab';
          var pages = document.querySelectorAll('.page');
          for (var k = 0; k < pages.length; k++) pages[k].className = 'page';
          t.className = 'tab on';
          var target = document.getElementById('page-' + t.getAttribute('data-tab'));
          if (target) target.className = 'page on';
          UI.clearStatus();
        };
      })(ts[i]);
    }
  },

  /* ---------- 选择式控件 ---------- */

  /** 填充字体下拉：data-fill="fonts" 的 select，保留已有 option 并追加字体 */
  fillFonts: function () {
    var sels = document.querySelectorAll('select[data-fill="fonts"]');
    for (var i = 0; i < sels.length; i++) {
      var sel = sels[i], cur = sel.value;
      for (var f = 0; f < FONT_LIST.length; f++) {
        var op = document.createElement('option');
        op.value = FONT_LIST[f]; op.textContent = FONT_LIST[f];
        sel.appendChild(op);
      }
      if (cur) sel.value = cur;
    }
  },

  /** 填充字号下拉：data-fill="sizes" 的 select */
  fillSizes: function () {
    var sels = document.querySelectorAll('select[data-fill="sizes"]');
    for (var i = 0; i < sels.length; i++) {
      var sel = sels[i], cur = sel.value;
      for (var s = 0; s < SIZE_LIST.length; s++) {
        var op = document.createElement('option');
        op.value = SIZE_LIST[s][1]; op.textContent = SIZE_LIST[s][0] + ' (' + SIZE_LIST[s][1] + ')';
        sel.appendChild(op);
      }
      if (cur) sel.value = cur;
    }
  },

  /** 同步一个 color input 的色块与 hex 显示 */
  syncColor: function (id) {
    try {
      var inp = document.getElementById(id);
      if (!inp) return;
      var v = inp.value || '#000000';
      var box = inp.parentNode;
      var iEl = box.querySelector('.swatch-btn i');
      if (iEl) iEl.style.background = v;
      var hex = box.querySelector('.hex');
      if (hex) hex.textContent = v.toUpperCase();
    } catch (e) {}
  },

  /** 绑定取色器：.swatch-btn 点开原生 color input；色板 .ck 点击直接取值 */
  bindColors: function () {
    var ins = document.querySelectorAll('input[type="color"]');
    for (var i = 0; i < ins.length; i++) {
      (function (inp) {
        inp.addEventListener('change', function () { UI.syncColor(inp.id); });
        UI.syncColor(inp.id);
      })(ins[i]);
    }
    var btns = document.querySelectorAll('.swatch-btn');
    for (var b = 0; b < btns.length; b++) {
      (function (btn) {
        btn.onclick = function () {
          var id = btn.getAttribute('data-for');
          var inp = document.getElementById(id);
          if (inp && inp.click) inp.click();
        };
      })(btns[b]);
    }
    var cks = document.querySelectorAll('.swatches .ck');
    for (var c = 0; c < cks.length; c++) {
      (function (ck) {
        ck.onclick = function () {
          var id = ck.getAttribute('data-for');
          var inp = document.getElementById(id);
          if (inp) { inp.value = ck.getAttribute('data-hex'); UI.syncColor(id); }
        };
      })(cks[c]);
    }
  },

  /** 生成常用色板 HTML（供面板内联写入；data-for 用 | 替换为实际 id） */
  chipsHTML: function (forId) {
    var h = '';
    for (var i = 0; i < COLOR_CHIPS.length; i++) {
      h += '<button type="button" class="ck" data-for="' + forId + '" data-hex="' + COLOR_CHIPS[i][1] +
           '" style="background:' + COLOR_CHIPS[i][1] + '" title="' + COLOR_CHIPS[i][0] + '"></button>';
    }
    return h;
  },

  /** 绑定步进器 +/- 按钮 */
  bindSteppers: function () {
    var bs = document.querySelectorAll('.stepper button');
    for (var i = 0; i < bs.length; i++) {
      (function (btn) {
        btn.onclick = function () {
          var id = btn.getAttribute('data-for');
          var inp = document.getElementById(id);
          if (!inp) return;
          var d = parseInt(btn.getAttribute('data-step'), 10) || 0;
          var min = inp.min !== '' ? parseInt(inp.min, 10) : 1;
          var max = inp.max !== '' ? parseInt(inp.max, 10) : 9999;
          var v = parseInt(inp.value, 10);
          if (isNaN(v)) v = min;
          v += d; if (v < min) v = min; if (v > max) v = max;
          inp.value = v;
        };
      })(bs[i]);
    }
  }
};

document.addEventListener('DOMContentLoaded', function () {
  UI.tabs();
  UI.fillFonts();
  UI.fillSizes();
  UI.bindColors();
  UI.bindSteppers();
});
