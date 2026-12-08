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

/* ============================================================
 * CKit：公共取色（对齐收费版 ColorKit.chips / bindPicker / openPicker）
 * ★ 为什么不用 <input type=color>：WPS 内嵌浏览器里原生色板弹在左上角、
 *   没有确定按钮，还带吸管（WPS 拿不到屏幕捕获权限）。故色块走事件委托、
 *   取色走纯 DOM 浮层；原生 color input 只作为值域保留。
 * ============================================================ */
var CKit = (function () {
  var STYLE_ID = 'ckitStyle';
  var GREY = ['#000000', '#3F3F3F', '#7F7F7F', '#BFBFBF', '#DFDFDF', '#EFEFEF', '#FFFFFF'];
  var HUES = [null, '#4472C4', '#5B9BD5', '#4BACC6', '#70AD47',
              '#FFC000', '#ED7D31', '#C00000', '#D9537E', '#8064A2'];
  var SHADES = [-0.62, -0.38, -0.16, 0, 0.45, 0.72, 0.86];
  function mix(hex, ratio) {
    var h = String(hex).replace('#', ''), out = '#';
    for (var i = 0; i < 3; i++) {
      var v = parseInt(h.substr(i * 2, 2), 16);
      if (isNaN(v)) { return hex; }
      v = ratio < 0 ? Math.round(v * (1 + ratio)) : Math.round(v + (255 - v) * ratio);
      out += (v < 16 ? '0' : '') + v.toString(16);
    }
    return out.toUpperCase();
  }
  var PALETTE = (function () {
    var rows = [];
    for (var r = 0; r < SHADES.length; r++) {
      var row = [];
      for (var c = 0; c < HUES.length; c++) row.push(c === 0 ? GREY[r] : mix(HUES[c], SHADES[r]));
      rows.push(row);
    }
    return rows;
  })();
  var QUICK = COLOR_CHIPS.map(function (x) { return x[1]; });

  function ensureStyle() {
    if (document.getElementById(STYLE_ID)) return;
    var css = '.ckit-pop{position:fixed;z-index:10000;width:250px;background:#fff;border:1px solid #c9d2de;border-radius:7px;box-shadow:0 6px 20px rgba(31,78,156,.18);padding:10px;display:none;font-family:inherit}'
      + '.ckit-pop.open{display:block}'
      + '.ckit-pop .t{font-size:12px;color:#4a5a70;margin-bottom:7px}'
      + '.ckit-pop .grid{display:grid;grid-template-columns:repeat(10,1fr);gap:3px}'
      + '.ckit-pop .grid button{width:100%;height:17px;border:1px solid #d5dce6;border-radius:2px;padding:0;cursor:pointer}'
      + '.ckit-pop .grid button.on{outline:2px solid #1f4e9c;outline-offset:1px}'
      + '.ckit-pop .in{display:flex;align-items:center;gap:6px;margin-top:9px}'
      + '.ckit-pop .in input[type=text]{flex:1 1 auto;min-width:0;border:1px solid #c9d2de;border-radius:4px;padding:3px 6px;font-size:12px;font-family:inherit}'
      + '.ckit-pop .ft{display:flex;justify-content:flex-end;gap:6px;margin-top:9px}'
      + '.ckit-pop .ft button{border:1px solid #c9d2de;background:#f7f9fc;border-radius:4px;padding:3px 10px;font-size:12px;color:#5a6b82;cursor:pointer;font-family:inherit}'
      + '.ckit-pop .ft button.pri{background:#1f4e9c;border-color:#1f4e9c;color:#fff}'
      + '.ck.sel{border:2px solid #1f4e9c!important;box-shadow:0 0 0 1px #fff inset,0 0 0 2px #1f4e9c}';
    var st = document.createElement('style');
    st.id = STYLE_ID;
    try { st.appendChild(document.createTextNode(css)); } catch (e) { st.textContent = css; }
    (document.head || document.body).appendChild(st);
  }

  function normalize(v) {
    var s = String(v === null || v === undefined ? '' : v);
    var m = /#\s*([0-9a-fA-F]{6})(?![0-9a-fA-F])/.exec(s);
    if (m) { return '#' + m[1].toUpperCase(); }
    m = /#\s*([0-9a-fA-F]{3})(?![0-9a-fA-F])/.exec(s);
    if (m) { return ('#' + m[1].charAt(0) + m[1].charAt(0) + m[1].charAt(1) + m[1].charAt(1) + m[1].charAt(2) + m[1].charAt(2)).toUpperCase(); }
    m = /^\s*([0-9a-fA-F]{6})\s*$/.exec(s);
    if (m) { return '#' + m[1].toUpperCase(); }
    return null;
  }

  var ctx = null;
  function closePicker() {
    var p = document.getElementById('ckitPop');
    if (p) p.className = 'ckit-pop';
    ctx = null;
  }
  function place(pop, anchor) {
    var r = (anchor && anchor.getBoundingClientRect) ? anchor.getBoundingClientRect() : { left: 0, top: 0, bottom: 0 };
    var w = 250, h = 250, left = r.left || 0, top = (r.bottom || 0) + 4;
    var iw = window.innerWidth || 1024, ih = window.innerHeight || 768;
    if (left + w > iw - 6) left = iw - w - 6;
    if (top + h > ih - 6) top = Math.max(6, (r.top || 0) - h - 4);
    pop.style.left = Math.max(6, left) + 'px';
    pop.style.top = Math.max(6, top) + 'px';
  }
  function ensureDocEvents() {
    if (CKit._docBound) return;
    CKit._docBound = true;
    document.addEventListener('click', function (e) {
      if (!ctx) return;
      e = e || window.event;
      var t = e.target || e.srcElement;
      var p = document.getElementById('ckitPop');
      if (p && p.contains && p.contains(t)) return;
      if (ctx.anchor && ctx.anchor.contains && ctx.anchor.contains(t)) return;
      closePicker();
    });
    document.addEventListener('keydown', function (e) { if (ctx && e && e.keyCode === 27) closePicker(); });
  }
  function openPicker(opt) {
    ensureStyle(); ensureDocEvents(); closePicker();
    ctx = opt || {};
    var pop = document.getElementById('ckitPop');
    if (!pop) {
      pop = document.createElement('div'); pop.id = 'ckitPop'; pop.className = 'ckit-pop';
      document.body.appendChild(pop);
      pop.onclick = function (e) { if (e && e.stopPropagation) e.stopPropagation(); };
    }
    var cur = normalize(ctx.value) || '#000000';
    var html = '<div class="t">' + (ctx.title || '选择颜色') + '</div><div class="grid">';
    for (var i = 0; i < PALETTE.length; i++) html += '<button type="button" data-c="' + PALETTE[i] + '" style="background:' + PALETTE[i] + '" title="' + PALETTE[i] + '"></button>';
    html += '</div><div class="in"><input type="text" id="ckitHex" value="' + cur + '" maxlength="7"></div>';
    html += '<div class="ft"><button type="button" id="ckitCancel">取消</button><button type="button" class="pri" id="ckitOk">确定</button></div>';
    pop.innerHTML = html;
    place(pop, ctx.anchor);
    pop.className = 'ckit-pop open';
    function mark(hex) {
      var n = normalize(hex); if (!n) return;
      var bs = pop.getElementsByTagName('button');
      for (var j = 0; j < bs.length; j++) {
        var c = String(bs[j].getAttribute('data-c') || '').toUpperCase();
        if (c) bs[j].className = (c === n.toUpperCase() ? 'on' : '');
      }
      var hx = document.getElementById('ckitHex'); if (hx) hx.value = n;
    }
    // 浮层色块：容器事件委托（WPS 老内核逐个子节点绑定不可靠）
    var grid = null, divs = pop.getElementsByTagName('div');
    for (var d = 0; d < divs.length; d++) if (divs[d].className === 'grid') { grid = divs[d]; break; }
    if (grid) grid.onclick = function (e) {
      e = e || window.event;
      var t = e.target || e.srcElement;
      var c = t && t.getAttribute ? t.getAttribute('data-c') : null;
      if (!c) return;
      mark(c);
      if (e.stopPropagation) e.stopPropagation();
    };
    var okBtn = document.getElementById('ckitOk');
    if (okBtn) okBtn.onclick = function () {
      var hx = document.getElementById('ckitHex');
      var n = normalize(hx ? hx.value : null);
      if (n && ctx && typeof ctx.onPick === 'function') ctx.onPick(n);
      closePicker();
    };
    var cc = document.getElementById('ckitCancel'); if (cc) cc.onclick = closePicker;
    var hxIn = document.getElementById('ckitHex'); if (hxIn) hxIn.onchange = function () { mark(this.value); };
    mark(cur);
  }
  function chips(el, opt) {
    if (!el) return null;
    ensureStyle();
    opt = opt || {};
    var list = opt.colors || QUICK, html = '';
    for (var i = 0; i < list.length; i++)
      html += '<button type="button" class="ck" data-c="' + list[i] + '" title="' + list[i] + '" style="background:' + list[i] + '"></button>';
    el.innerHTML = html;
    function set(hex) {
      var n = hex ? normalize(hex) : null;
      var bs = el.getElementsByTagName('button');
      for (var j = 0; j < bs.length; j++) {
        var c = String(bs[j].getAttribute('data-c') || '').toUpperCase();
        bs[j].className = 'ck' + (n && c === n.toUpperCase() ? ' sel' : '');
      }
    }
    // 事件委托：容器一次绑定，点谁读 data-c（兼容 srcElement）
    el.onclick = function (e) {
      e = e || window.event;
      var t = e.target || e.srcElement;
      var c = t && t.getAttribute ? t.getAttribute('data-c') : null;
      if (!c) return;
      set(c);
      if (typeof opt.onPick === 'function') opt.onPick(c);
      if (e.stopPropagation) e.stopPropagation();
    };
    set(opt.value || null);
    return { set: set };
  }
  function bindPicker(el, opt) {
    if (!el) return;
    ensureStyle();
    opt = opt || {};
    el.onclick = function (e) {
      if (e && e.stopPropagation) e.stopPropagation();
      openPicker({
        anchor: el,
        value: typeof opt.get === 'function' ? opt.get() : opt.value,
        title: opt.title,
        onPick: function (hex) { if (typeof opt.set === 'function') opt.set(hex); }
      });
    };
  }
  return { normalize: normalize, PALETTE: PALETTE, QUICK: QUICK, openPicker: openPicker, chips: chips, bindPicker: bindPicker };
})();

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
    /* 对齐收费版 ColorKit：色块走事件委托 + data-c + .sel 高亮；取色走纯 DOM 浮层。
       不再依赖原生 <input type=color> 的 click()/change（WPS 内嵌浏览器弹不出/不触发）。 */
    var ins = document.querySelectorAll('input[type="color"]');
    for (var i = 0; i < ins.length; i++) {
      (function (inp) {
        var wrap = inp.parentNode; if (!wrap) return;
        var box = wrap.querySelector ? wrap.querySelector('.swatches') : null;
        var sw = wrap.querySelector ? wrap.querySelector('.swatch-btn') : null;
        if (!box && !sw) return; // 非色板结构（如 table 的 bdColor）跳过，避免误改
        var getVal = function () { return inp.value || '#000000'; };
        var setVal = function (hex) { inp.value = hex; UI.syncColor(inp.id); };
        if (box) CKit.chips(box, { value: getVal(), onPick: setVal });
        if (sw) CKit.bindPicker(sw, { get: getVal, set: setVal, title: '选择颜色' });
        UI.syncColor(inp.id);
      })(ins[i]);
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
