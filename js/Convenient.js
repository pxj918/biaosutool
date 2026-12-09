/**
 * 标书工具箱 - 便捷功能模块（v2.2 扩充）
 * 面板 ui/convenient.html 调用；全部 ES5 语法。
 */
var Convenient = {

  getRange: function (scope) {
    return (scope === 'sel') ? Utils.getSelection().Range : Utils.getDoc().Content;
  },

  /* ---------------- 金额转大写 ---------------- */
  numToChineseUpper: function (n) {
    var digit = ['零', '壹', '贰', '叁', '肆', '伍', '陆', '柒', '捌', '玖'];
    var unit = ['', '拾', '佰', '仟', '万', '拾', '佰', '仟', '亿'];
    if (n === 0) return '零元整';
    var neg = n < 0; n = Math.abs(n);
    var fen = Math.round(n * 100);
    var yuanInt = Math.floor(fen / 100);
    var jiao = Math.floor((fen % 100) / 10);
    var fen2 = fen % 10;
    var s = '';
    var digits = String(yuanInt).split('');
    var len = digits.length;
    for (var i = 0; i < len; i++) {
      var d = parseInt(digits[i], 10);
      var pos = len - 1 - i;
      if (d === 0) { if (s && s.charAt(s.length - 1) !== '零') s += '零'; }
      else s += digit[d] + unit[pos];
    }
    s = s.replace(/零+$/, '').replace(/零+/g, '零').replace(/零(万|亿)/g, '$1');
    s = (s || '零') + '元';
    if (jiao === 0 && fen2 === 0) s += '整';
    else {
      if (jiao > 0) s += digit[jiao] + '角';
      else if (fen2 > 0) s += '零';
      if (fen2 > 0) s += digit[fen2] + '分';
    }
    return (neg ? '负' : '') + s;
  },

  /** 读取选区中的小写金额并转大写 */
  readMoney: function () {
    try {
      var s = Utils.getSelection();
      var txt = String(s.Range.Text || '');
      var m = txt.match(/[0-9]+(?:\.[0-9]{1,2})?/);
      var num = m ? parseFloat(m[0]) : NaN;
      if (isNaN(num)) return { ok: false, msg: '选区中未找到数字金额。' };
      var upper = Convenient.numToChineseUpper(num);
      return { ok: true, num: num, upper: upper };
    } catch (e) { return { ok: false, msg: '读取选区失败：' + (e.message || e) }; }
  },

  money: function (opts) {
    var m = String(opts.money || '').replace(/[,，¥￥\s]/g, '');
    var num = parseFloat(m);
    if (isNaN(num)) { Utils.alert('请输入有效金额。'); return false; }
    var upper = Convenient.numToChineseUpper(num);
    if (opts.insert) {
      try { Utils.getSelection().Text = upper; return 1; }
      catch (e) { Utils.alert('插入失败：' + upper); return 0; }
    }
    Utils.alert('大写金额：\n' + upper, '金额转大写');
    return 0;
  },

  /* ---------------- 标题与大纲 ----------------
   * 大文档防冻结：不再「先同步收集全部段落、再批量改」，
   * 改为一批 100 段、批间让出 UI 的流式处理，WPS 全程可响应、可重绘。
   */
  _paraBatchAsync: function (ps, onItem, name, onDone) {
    var total = 0, idx = 1, n = 0;
    try { total = Number(ps.Count) || 0; } catch (e) { total = 0; }
    if (!total) {
      UI.status(name + '：未找到可处理的段落。', 'ok');
      if (onDone) { try { onDone(0, 0); } catch (eD) {} }
      return;
    }
    UI.busy(true);
    UI.status(name + ' 0/' + total + '…', 'busy');
    UI.progress(0, total);
    function step() {
      var end = Math.min(total, idx + 99);
      for (; idx <= end; idx++) {
        try { if (onItem(ps.Item(idx), idx) !== false) { n++; } } catch (e2) {}
      }
      UI.progress(Math.min(idx - 1, total), total);
      UI.status(name + ' ' + Math.min(idx - 1, total) + '/' + total + '…', 'busy');
      if (idx <= total) { setTimeout(step, 10); }
      else {
        UI.busy(false);
        setTimeout(function () {
          UI.hideProgress();
          UI.status(name + '完成，共处理 ' + n + ' 处。', 'ok');
          if (onDone) { try { onDone(n, total); } catch (eD) {} }
        }, 200);
      }
    }
    setTimeout(step, 20);
  },

  /**
   * 标题级别判定（对标收费版 headingLevelOf）：
   *   ① 大纲级别 1~9；② 样式名 标题N / Heading N（用 _styleName 正确取对象名）；③ 裸「标题」=1级。
   * 注意：WPS 里 p.Style 常是对象，直接 String(p.Style) 会得到 "[object Object]" 而漏判，
   * 必须走 _styleName(p) 取 NameLocal/Name。
   */
  _headingStyleLevel: function (p) {
    var lv = 0;
    try { lv = Number(p.OutlineLevel) || 0; } catch (e) {}
    if (lv >= 1 && lv <= 9) return lv;
    var sn = Convenient._styleName(p);
    var m = /^(?:\u6807\u9898|heading)\s*([1-9])$/i.exec(sn);
    if (m) return parseInt(m[1], 10);
    if (/^(?:\u6807\u9898|heading)\s*$/i.test(sn)) return 1;
    return 0;
  },

  /** 设置标题样式：对象/字符串两种 Style 写法兜底（与参考代码一致，WPS 内核兼容） */
  _setStyle: function (p, name) {
    try { p.Style = name; return true; } catch (e1) {}
    try { p.Range.Style = name; return true; } catch (e2) {}
    return false;
  },

  headingOutline: function (opts, onDone) {
    opts = opts || {};
    var ps = Convenient.getRange(opts.scope).Paragraphs;
    Convenient._paraBatchAsync(ps, function (p) {
      try {
        // 互转只对齐「样式名 ↔ 大纲级别」，不改外观；换样式前先拍快照，改完写回
        var look = Convenient._snapParaLook(p);
        var sn = Convenient._styleName(p);
        var m = sn.match(/\u6807\u9898\s*(\d)|heading\s*(\d)/i);
        if (m) {
          try { p.OutlineLevel = parseInt(m[1] || m[2], 10); Convenient._restoreParaLook(p, look); return 1; } catch (e) {}
        }
        var ol = 0;
        try { ol = parseInt(String(p.OutlineLevel).replace(/\D/g, ''), 10); } catch (e2) {}
        if (ol >= 1 && ol <= 9) {
          if (Convenient._setStyle(p, '\u6807\u9898 ' + ol)) { Convenient._restoreParaLook(p, look); return 1; }
        }
      } catch (e) {}
      return false;
    }, '标题大纲互转', onDone);
    return 1;
  },

  /**
   * 标题升级 / 降级（对标收费版口径）：
   * 判级用「样式名 或 大纲级别」（_headingStyleLevel），改级时【样式和大纲级别一起改】——
   * 旧实现只改样式、漏改大纲级别，导致导航窗格/目录里看到的级别没变，这是"升降级有误"的根因。
   * 外观（字体字号加粗行距）保持不变。
   */
  headingLevel: function (opts, onDone) {
    var delta = opts.dir === 'up' ? -1 : 1;
    var ps = Convenient.getRange(opts.scope).Paragraphs;
    Convenient._paraBatchAsync(ps, function (p) {
      try {
        var lv = Convenient._headingStyleLevel(p);
        if (!lv) { return false; }
        var nl = lv + delta;
        if (nl < 1 || nl > 9) { return false; }  // 标题1 不升级、标题9 不降级
        var look = Convenient._snapParaLook(p);
        // ① 改样式名
        var ok = Convenient._setStyle(p, '\u6807\u9898 ' + nl);
        // ② 同步改大纲级别（关键：与样式保持一致）
        try { p.OutlineLevel = nl; } catch (eO) {}
        if (ok) { Convenient._restoreParaLook(p, look); return 1; }
      } catch (e) { return false; }
    }, opts.dir === 'up' ? '标题升级' : '标题降级', onDone);
    return 1;
  },

  toBody: function (opts, onDone) {
    var ps = Convenient.getRange(opts.scope).Paragraphs;
    Convenient._paraBatchAsync(ps, function (p) {
      try {
        // 用统一口径判标题：样式名（标题N/Heading N，含对象 Style）或大纲级别 1~9
        if (!Convenient._headingStyleLevel(p)) { return false; }
        // 排除自动目录条目，避免把目录转成正文后目录失效
        if (Convenient._isTocStyle(Convenient._styleName(p))) { return false; }
        // 复用 _demoteToBody：正文/Normal 双兜底 + 大纲级别归正文(10)
        if (Convenient._demoteToBody(p)) return 1;
      } catch (e2) { return false; }
    }, '设为正文', onDone);
    return 1;
  },

  /* ---------------- 目录处理 ---------------- */

  /**
   * 段落是否带「标题级别」（会被目录 / 导航窗格收录）。
   * 对齐收费版 xh_headingNumbering.js 的 headingLevelOf：
   *   ① OutlineLevel 1~9；② 样式名 标题N / Heading N；③ 裸「标题」= 1 级。
   */
  _headingLevel: function (p) {
    var lv = 0;
    try { lv = Number(p.OutlineLevel) || 0; } catch (e) {}
    if (lv >= 1 && lv <= 9) return lv;
    var sn = Convenient._styleName(p);
    var m = /^(?:\u6807\u9898|heading)\s*([1-9])$/i.exec(sn);
    if (m) return parseInt(m[1], 10);
    if (/^(?:\u6807\u9898|heading)\s*$/i.test(sn)) return 1;
    return 0;
  },

  /** 样式名：WPS 不同内核 .Style 可能是对象或字符串 */
  _styleName: function (p) {
    try {
      var s = p.Style;
      if (typeof s === 'string') return s;
      if (s) return String(s.NameLocal || s.Name || '');
    } catch (e) {}
    return '';
  },

  /** 目录条目样式（目录 1 / TOC 1）：大纲级别也是 1~9，必须排除 */
  _isTocStyle: function (sn) {
    return /^(?:\u76ee\u5f55|toc)\s*\d*$/i.test(String(sn == null ? '' : sn));
  },

  /**
   * 段落外观快照：字体四名 / 字号 / 加粗斜体下划线 / 颜色 / 字距，
   * 外加段落格式（行距、对齐、缩进，复用 _snapTocPara）。
   * 用于「换样式但保留原外观」——标题样式里带的字体字号，换正文样式后会被冲掉，
   * 所以先拍快照，改完样式再写回。
   */
  _snapParaLook: function (p) {
    var s = {};
    var fonts = [];
    try { if (p.Font) fonts.push(p.Font); } catch (e) {}
    try { if (p.Range && p.Range.Font) fonts.push(p.Range.Font); } catch (e2) {}
    var f = fonts.length ? fonts[fonts.length - 1] : null;  // 优先 Range.Font
    if (f) {
      try { s.fontName = f.Name; } catch (e) {}
      try { s.fontFE = f.NameFarEast; } catch (e) {}
      try { s.fontAscii = f.NameAscii; } catch (e) {}
      try { s.fontOther = f.NameOther; } catch (e) {}
      try { s.size = f.Size; } catch (e) {}
      try { s.bold = f.Bold; } catch (e) {}
      try { s.italic = f.Italic; } catch (e) {}
      try { s.underline = f.Underline; } catch (e) {}
      try { s.color = f.Color; } catch (e) {}
      try { s.spacing = f.Spacing; } catch (e) {}
      try { s.scale = f.Scale; } catch (e) {}
    }
    var ps = null;
    try { ps = Convenient._snapTocPara(p); } catch (e3) {}
    if (ps) { for (var k in ps) { if (ps.hasOwnProperty(k)) s[k] = ps[k]; } }
    return s;
  },

  /** 把外观快照写回段落：字体相关属性同时写 p.Font 与 p.Range.Font，段落格式走 _restoreTocPara */
  _restoreParaLook: function (p, s) {
    if (!s || !p) return;
    var fonts = [];
    try { if (p.Font) fonts.push(p.Font); } catch (e) {}
    try { if (p.Range && p.Range.Font) fonts.push(p.Range.Font); } catch (e2) {}
    var map = {
      fontName: 'Name', fontFE: 'NameFarEast', fontAscii: 'NameAscii', fontOther: 'NameOther',
      size: 'Size', bold: 'Bold', italic: 'Italic', underline: 'Underline',
      color: 'Color', spacing: 'Spacing', scale: 'Scale'
    };
    for (var key in map) {
      if (!map.hasOwnProperty(key)) continue;
      var v = s[key];
      if (v === undefined || v === null) continue;
      for (var i = 0; i < fonts.length; i++) {
        try { fonts[i][map[key]] = v; } catch (e3) {}
      }
    }
    try { Convenient._restoreTocPara(p, s); } catch (e4) {}
  },

  /** 把段落降级为正文：清除标题样式 + 大纲级别，但保留原字体字号等外观 */
  _demoteToBody: function (p) {
    var look = Convenient._snapParaLook(p);   // 换样式前先拍下当前外观
    var done = false;
    try { p.Style = '\u6b63\u6587'; done = true; } catch (e) {}
    if (!done) { try { p.Style = 'Normal'; done = true; } catch (e2) {} }
    try { p.OutlineLevel = 10; } catch (e3) {} // wdOutlineLevelBodyText
    if (done) { Convenient._restoreParaLook(p, look); }  // 改完样式恢复外观
    return done;
  },

  /**
   * 清除目录上的图片。
   * ★ 收费版语义：目录里出现图片，根因是「正文里带标题样式的图片段落」被目录收录。
   *   正确处理 = 把这些段落降级为正文（不删图片本身），刷新目录后图片项自然消失。
   *   旧实现去 TOC 域里删 InlineShapes —— 目录域里通常没有图片对象，永远处理 0 处。
   */
  clearTocImages: function () {
    var d = Utils.getDoc();
    if (!d) { Utils.alert('\u672a\u6253\u5f00\u6587\u6863\u3002'); return 0; }
    var n = 0, skipped = 0;

    /* ① 主路径：正文中带标题级别且含图片的段落 → 降级为正文 */
    try {
      var ps = d.Content.Paragraphs;
      for (var i = ps.Count; i >= 1; i--) {
        var p = null;
        try { p = ps.Item(i); } catch (e0) { continue; }
        if (!p) continue;
        var sn = Convenient._styleName(p);
        if (!Convenient._headingLevel(p) || Convenient._isTocStyle(sn)) continue;
        var pics = 0;
        try { pics = Number(p.Range.InlineShapes.Count) || 0; } catch (e1) {}
        if (!pics) { try { pics = Number(p.Range.ShapeRange.Count) || 0; } catch (e2) {} }
        if (!pics) {
          try {
            var shs = d.Shapes;
            var st = Number(p.Range.Start), en = Number(p.Range.End);
            for (var q = 1; q <= shs.Count; q++) {
              try {
                var a = Number(shs.Item(q).Anchor.Start);
                if (a >= st && a <= en) { pics++; break; }
              } catch (e3) {}
            }
          } catch (e4) {}
        }
        if (!pics) continue;
        if (Convenient._demoteToBody(p)) n++; else skipped++;
      }
    } catch (e5) {}

    /* ② 补充路径：目录域里若真有图片对象，照旧删除 */
    try {
      var flds = d.TablesOfContents;
      for (var t = 1; t <= flds.Count; t++) {
        var ins = flds.Item(t).Range.InlineShapes;
        for (var j = ins.Count; j >= 1; j--) {
          try { ins.Item(j).Delete(); n++; } catch (e6) {}
        }
      }
    } catch (e7) {}

    if (n === 0 && skipped === 0) {
      Utils.alert('\u672a\u53d1\u73b0\u5e26\u6807\u9898\u6837\u5f0f\u7684\u56fe\u7247\u6bb5\u843d\u3002\u82e5\u76ee\u5f55\u4ecd\u663e\u793a\u56fe\u7247\uff0c\u8bf7\u5148\u5237\u65b0\u76ee\u5f55\uff08F9\uff09\u3002');
    }
    return n;
  },

  /**
   * 清除目录导航空白。
   * ★ 收费版语义：导航窗格 / 目录里出现空白项，根因是「正文里带标题样式但文字为空」的段落。
   *   正确处理 = 把这些段落降级为正文（保留段落本身，不删内容），刷新后空白项自然消失。
   *   旧实现把空标题段落整个删除 —— 会连带删掉用户可能需要的空行，且没覆盖「降级」这一正解。
   */
  clearTocBlank: function () {
    var d = Utils.getDoc();
    if (!d) { Utils.alert('\u672a\u6253\u5f00\u6587\u6863\u3002'); return 0; }
    var n = 0, skipped = 0;

    /** 文字看起来是「空」：段落标记 / 空格 / 制表符 / 全角空格 / 点线前导符 / 图片占位符 */
    function blankish(txt) {
      return String(txt == null ? '' : txt)
        .replace(/[\s\u3000\u00a0\u2007\u202f\u200b-\u200f\ufeff.。\u00b7\u2026_\-—\ufffc]/g, '') === '';
    }

    /* ① 主路径：正文中带标题级别但文字为空的段落 → 降级为正文 */
    try {
      var ps = d.Content.Paragraphs;
      for (var i = ps.Count; i >= 1; i--) {
        var p = null;
        try { p = ps.Item(i); } catch (e0) { continue; }
        if (!p) continue;
        var sn = Convenient._styleName(p);
        if (!Convenient._headingLevel(p) || Convenient._isTocStyle(sn)) continue;
        var txt = '';
        try { txt = String(p.Range.Text || ''); } catch (e1) {}
        if (!blankish(txt)) continue;
        if (Convenient._demoteToBody(p)) n++; else skipped++;
      }
    } catch (e2) {}

    /* ② 补充路径：目录域内残留的空白段落降级（不删，避免破坏域结构） */
    try {
      var flds = d.TablesOfContents;
      for (var t = 1; t <= flds.Count; t++) {
        var tps = flds.Item(t).Range.Paragraphs;
        for (var j = tps.Count; j >= 1; j--) {
          try {
            var tp = tps.Item(j);
            var tt = '';
            try { tt = String(tp.Range.Text || ''); } catch (e3) {}
            if (blankish(tt) && Convenient._demoteToBody(tp)) n++;
          } catch (e4) {}
        }
      }
    } catch (e5) {}

    if (n === 0 && skipped === 0) {
      Utils.alert('\u672a\u53d1\u73b0\u5e26\u6807\u9898\u6837\u5f0f\u7684\u7a7a\u767d\u6bb5\u843d\u3002\u82e5\u5bfc\u822a\u7a97\u683c\u4ecd\u6709\u7a7a\u767d\u9879\uff0c\u8bf7\u5148\u5237\u65b0\u76ee\u5f55\uff08F9\uff09\u3002');
    }
    return n;
  },

  /* ---------------- 插入目录（层级可选：一/二/三/四/全部） ----------------
   * 插入前先查询当前文档「目录 1..9」样式的字体与字号（即标书模板的目录样式），
   * 再用 TOC 域生成目录；样式未定义时按标书常用口径（宋体 12pt）补设。
   */
  _tocStyleNames: function () {
    return ['目录 1', '目录 2', '目录 3', '目录 4', '目录 5', '目录 6', '目录 7', '目录 8', '目录 9'];
  },

  /** 查询当前文档各级目录样式的字体与字号，返回 [{level,name,font,size,ok}] */
  queryTocStyle: function () {
    var doc = null;
    try { doc = Utils.getDoc(); } catch (e0) {}
    var out = [], names = Convenient._tocStyleNames();
    for (var i = 0; i < names.length; i++) {
      var it = { level: i + 1, name: names[i], font: '', size: 0, ok: false };
      var st = null;
      try { st = doc.Styles.Item(names[i]); } catch (e1) {}
      if (!st) { try { st = doc.Styles(names[i]); } catch (e2) {} }
      if (!st && doc.Styles && doc.Styles.Item) {
        try { st = doc.Styles.Item(i + 1); } catch (e3) {}
      }
      if (st) {
        try { it.font = String(st.Font.NameFarEast || st.Font.Name || ''); } catch (e4) {}
        if (!it.font) { try { it.font = String(st.Font.Name || ''); } catch (e5) {} }
        try { it.size = Number(st.Font.Size) || 0; } catch (e6) {}
        it.ok = !!(it.font || it.size);
      }
      out.push(it);
    }
    return out;
  },

  /** 把目录样式信息格式化成面板可显示的多行文本 */
  tocStyleText: function () {
    var list = Convenient.queryTocStyle(), lines = [];
    for (var i = 0; i < list.length; i++) {
      var it = list[i];
      if (!it.ok) continue;
      lines.push('目录 ' + it.level + '：' + (it.font || '默认字体') + ' ' + (it.size ? it.size + 'pt' : '默认字号'));
    }
    return lines.length ? lines.join('\n') : '当前文档未定义目录样式（将使用标书常用：宋体 12pt）。';
  },

  /**
   * 在光标处插入目录。
   * opts.level: 1|2|3|4|'all'，表示显示到该级（全部 = 1~9 级）。
   * 返回 1 成功 / 0 失败。
   */
  insertToc: function (opts) {
    opts = opts || {};
    var lv = String(opts.level === undefined || opts.level === null ? '4' : opts.level);
    var lower = (lv === 'all' || lv === '9') ? 9 : (parseInt(lv, 10) || 4);
    if (lower < 1 || lower > 9) lower = 4;
    var upper = 1;

    var doc = null;
    try { doc = Utils.getDoc(); } catch (eD) {}
    if (!doc) { Utils.alert('未打开文档。'); return 0; }

    // ① 先查询标书目录样式（字体 / 字号）
    var styles = Convenient.queryTocStyle();
    var hasStyle = false;
    for (var s = 0; s < styles.length; s++) {
      if (styles[s].ok && styles[s].level <= lower) { hasStyle = true; break; }
    }

    // ② 定位插入点：优先当前光标，退到文档末尾
    var rng = null;
    try { rng = Utils.getSelection().Range; } catch (eR) {}
    if (!rng) { try { rng = doc.Content; } catch (eC) {} }
    if (!rng) { Utils.alert('无法定位插入位置。'); return 0; }
    try { rng.Collapse(0); } catch (eCol) {}

    // ②-b 在目录上方插入「目录」标题：三号(16pt)宋体、居中
    var withTitle = (opts.withTitle !== false);
    if (withTitle) {
      var pos = 0;
      try { pos = Number(rng.Start) || 0; } catch (eP) {}
      try { rng.InsertAfter('目录\r'); } catch (eIA) {
        try { rng.Text = '目录\r'; } catch (eIT) {}
      }
      try {
        var titleRng = doc.Range(pos, pos + 2);   // "目录"两字（不含段落标记）
        try { titleRng.Font.Name = '宋体'; } catch (eN1) {}
        try { titleRng.Font.NameFarEast = '宋体'; } catch (eN2) {}
        try { titleRng.Font.NameAscii = '宋体'; } catch (eN3) {}
        try { titleRng.Font.NameOther = '宋体'; } catch (eN4) {}
        try { titleRng.Font.Size = 16; } catch (eS) {}        // 三号 = 16pt
        try { titleRng.ParagraphFormat.Alignment = 1; } catch (eA) {}  // wdAlignParagraphCenter
      } catch (eTF) {}
      // 把插入点移到标题段落之后（"目录"2 字符 + 段落标记 1 字符 = 3）
      try { rng.SetRange(pos + 3, pos + 3); } catch (eSR) {
        try { rng = doc.Range(pos + 3, pos + 3); } catch (eSR2) {}
      }
    }

    // ③ 生成目录：TablesOfContents.Add 首选，TOC 域代码兜底
    var toc = null, ok = false;
    try {
      toc = doc.TablesOfContents.Add(rng, true, upper, lower, false, '', true, true, '', true, false, true);
      if (toc) ok = true;
    } catch (e1) {}
    if (!ok) {
      var code = 'TOC \\o "1-' + lower + '" \\h \\z \\u';
      try { toc = rng.Fields.Add(rng, -1, code, true); if (toc) ok = true; } catch (e2) {}
      if (!ok) { try { toc = doc.Fields.Add(rng, -1, code, true); if (toc) ok = true; } catch (e3) {} }
    }
    if (!ok) {
      Utils.alert('插入目录失败：当前文档不支持自动目录。\n请确认文档已用「标题 1-4」或大纲级别标记标题。');
      return 0;
    }

    // ④ 更新目录；样式未定义时按标书口径补设字体字号
    try { toc.Update(); } catch (eU) {}
    if (!hasStyle) {
      try {
        var tr = null;
        try { tr = toc.Range; } catch (eTR) {}
        if (tr) {
          try { tr.Font.Name = '宋体'; } catch (eF1) {}
          try { tr.Font.NameFarEast = '宋体'; } catch (eF2) {}
          try { tr.Font.NameAscii = '宋体'; } catch (eF3) {}
          try { tr.Font.NameOther = '宋体'; } catch (eF4) {}
          try { tr.Font.Size = 12; } catch (eF5) {}
        }
      } catch (eF) {}
    }

    // ⑤ 目录段落统一设为 1.5 倍行距（wdLineSpace1pt5 = 1）
    try {
      var dr = null;
      try { dr = toc.Range; } catch (eDR) {}
      if (dr) {
        var dps = null;
        try { dps = dr.Paragraphs; } catch (eDPS) {}
        if (dps) {
          for (var dp = 1; dp <= dps.Count; dp++) {
            try {
              var par = dps.Item(dp);
              try { par.Format.LineSpacingRule = 1; } catch (eLS1) {}
              try { par.LineSpacingRule = 1; } catch (eLS2) {}
            } catch (ePE) {}
          }
        }
      }
    } catch (eLS) {}

    // ⑥ 把 1.5 倍行距写入「目录 1..9」样式定义，刷新重建段落时样式自带该格式
    try { Convenient._styleTocLineSpacing(doc); } catch (eSY) {}

    // ⑦ 目录后插入分页符（wdPageBreak=7），让正文从新的一页开始
    if (opts.pageBreak !== false) {
      try {
        var endPos = 0;
        try { endPos = Number(toc.Range.End) || 0; } catch (eTE) {}
        if (endPos > 0) {
          var br = null;
          try { br = doc.Range(endPos, endPos); } catch (eBR) {}
          var inserted = false;
          if (br) {
            // 通道1：Range.InsertBreak（InsertProcess.js 已验证可用）
            try { br.InsertBreak(7); inserted = true; } catch (eB1) {}
            // 通道2：选中该位置后用 Selection.InsertBreak（PdfProcess.js 已验证）
            if (!inserted) {
              try {
                br.Select();
                var selPB = Utils.getSelection();
                try { selPB.InsertBreak(7); inserted = true; } catch (eB2) {}
                if (!inserted) { try { selPB.Range.InsertBreak(7); inserted = true; } catch (eB3) {} }
              } catch (eSel) {}
            }
            // 通道3：直接写分页符字符
            if (!inserted) { try { br.InsertAfter('\f'); inserted = true; } catch (eB4) {} }
          }
        }
      } catch (ePB) {}
    }
    return 1;
  },

  /** 把 1.5 倍行距写入各级「目录 N」样式定义（持久，刷新后自动继承） */
  _styleTocLineSpacing: function (doc) {
    if (!doc) return;
    var names = Convenient._tocStyleNames();
    for (var i = 0; i < names.length; i++) {
      var st = null;
      try { st = doc.Styles.Item(names[i]); } catch (e1) {}
      if (!st) { try { st = doc.Styles(names[i]); } catch (e2) {} }
      if (!st) continue;
      try { if (st.ParagraphFormat) st.ParagraphFormat.LineSpacingRule = 1; } catch (e3) {}
      try { st.LineSpacingRule = 1; } catch (e4) {}
    }
  },

  /** 读取目录段落的格式快照（刷新后原样恢复，避免更新域冲掉格式） */
  _snapTocPara: function (par) {
    var s = {};
    try { s.lineRule = par.Format.LineSpacingRule; } catch (e) {}
    if (s.lineRule === undefined || s.lineRule === null) { try { s.lineRule = par.LineSpacingRule; } catch (e) {} }
    try { s.lineSpacing = par.Format.LineSpacing; } catch (e) {}
    if (s.lineSpacing === undefined || s.lineSpacing === null) { try { s.lineSpacing = par.LineSpacing; } catch (e) {} }
    try { s.align = par.Format.Alignment; } catch (e) {}
    if (s.align === undefined || s.align === null) { try { s.align = par.Alignment; } catch (e) {} }
    try { s.left = par.Format.LeftIndent; } catch (e) {}
    if (s.left === undefined || s.left === null) { try { s.left = par.LeftIndent; } catch (e) {} }
    try { s.first = par.Format.FirstLineIndent; } catch (e) {}
    if (s.first === undefined || s.first === null) { try { s.first = par.FirstLineIndent; } catch (e) {} }
    try { s.fontName = par.Font.Name; } catch (e) {}
    try { s.fontFE = par.Font.NameFarEast; } catch (e) {}
    try { s.fontAscii = par.Font.NameAscii; } catch (e) {}
    try { s.fontOther = par.Font.NameOther; } catch (e) {}
    try { s.size = par.Font.Size; } catch (e) {}
    return s;
  },

  /** 把格式快照写回段落（WPS 段落对象 Format/直连两种口径都试） */
  _restoreTocPara: function (par, s) {
    if (!s || !par) return;
    var f = null;
    try { f = par.Format; } catch (e) {}
    function setFmt(key, val) {
      if (val === undefined || val === null) return;
      try { if (f) { f[key] = val; return; } } catch (e1) {}
      try { par[key] = val; } catch (e2) {}
    }
    setFmt('LineSpacingRule', s.lineRule);
    setFmt('LineSpacing', s.lineSpacing);
    setFmt('Alignment', s.align);
    setFmt('LeftIndent', s.left);
    setFmt('FirstLineIndent', s.first);
    try { if (s.fontName !== undefined) par.Font.Name = s.fontName; } catch (e) {}
    try { if (s.fontFE !== undefined) par.Font.NameFarEast = s.fontFE; } catch (e) {}
    try { if (s.fontAscii !== undefined) par.Font.NameAscii = s.fontAscii; } catch (e) {}
    try { if (s.fontOther !== undefined) par.Font.NameOther = s.fontOther; } catch (e) {}
    try { if (s.size !== undefined) par.Font.Size = s.size; } catch (e) {}
  },

  /** 刷新目录：更新当前文档所有目录域，并在更新后恢复刷新前的段落格式 */
  refreshToc: function () {
    var doc = null;
    try { doc = Utils.getDoc(); } catch (eD) {}
    if (!doc) { Utils.alert('未打开文档。'); return 0; }
    var n = 0;
    try {
      var tocs = doc.TablesOfContents;
      var count = 0;
      try { count = tocs.Count; } catch (eC) {}

      // ① 刷新前：为每个目录拍下段落格式快照
      var snaps = [];
      for (var k = 1; k <= count; k++) {
        var tk = null, arr = [];
        try { tk = tocs.Item(k); } catch (eTK) {}
        if (tk) {
          try {
            var pk = tk.Range.Paragraphs;
            for (var q = 1; q <= pk.Count; q++) {
              var pq = null;
              try { pq = pk.Item(q); } catch (ePQ) {}
              arr.push(Convenient._snapTocPara(pq));
            }
          } catch (ePK) {}
        }
        snaps.push(arr);
      }

      // ② 更新所有目录域
      for (var i = 1; i <= count; i++) {
        try { tocs.Item(i).Update(); n++; } catch (eU1) {}
      }

      // ③ 刷新后：把格式快照写回（按段落序号，段落数变化只恢复重叠部分）
      for (var m = 1; m <= count; m++) {
        var tm = null, pm = null;
        try { tm = tocs.Item(m); } catch (eTM) {}
        if (!tm) continue;
        try { pm = tm.Range.Paragraphs; } catch (ePM) {}
        if (!pm) continue;
        var snapArr = snaps[m - 1] || [];
        for (var r = 1; r <= pm.Count && r <= snapArr.length; r++) {
          var pr = null;
          try { pr = pm.Item(r); } catch (ePR) {}
          if (pr) Convenient._restoreTocPara(pr, snapArr[r - 1]);
        }
      }
    } catch (eT) {}
    // 兜底：用 Fields 更新 TOC 域
    if (n === 0) {
      try {
        var flds = doc.Fields;
        for (var j = 1; j <= flds.Count; j++) {
          var f = null;
          try { f = flds.Item(j); } catch (eFI) { continue; }
          var code = '';
          try { code = String(f.Code && f.Code.Text || ''); } catch (eFC) {}
          if (/TOC/i.test(code)) { try { f.Update(); n++; } catch (eFU) {} }
        }
      } catch (eF) {}
    }
    return n;
  },

  /** 统计文档中的目录数量（自动目录对象优先，独立 TOC 域兜底） */
  countToc: function () {
    var doc = null;
    try { doc = Utils.getDoc(); } catch (eD) {}
    if (!doc) return 0;
    var n = 0;
    try { n = Number(doc.TablesOfContents.Count) || 0; } catch (eC) {}
    if (n === 0) {
      try {
        var flds = doc.Fields;
        for (var i = 1; i <= flds.Count; i++) {
          var f = null;
          try { f = flds.Item(i); } catch (eI) { continue; }
          var code = '';
          try { code = String(f.Code && f.Code.Text || ''); } catch (eFC) {}
          if (/TOC/i.test(code)) n++;
        }
      } catch (eF) {}
    }
    return n;
  },

  /** 判断段落是否为「本功能插入的目录标题」：文字恰为「目录」+ 居中 + 宋体 16pt(三号) */
  _isTocTitle: function (par) {
    if (!par) return false;
    var txt = '';
    try { txt = String(par.Range.Text || ''); } catch (eRT) {}
    // 只剔除段落/控制符，保留普通空格与全角空格，避免误删用户手写的「目 录」
    if (txt.replace(/[\r\n\a\f\v]/g, '') !== '目录') return false;
    var center = false;
    try { center = (par.Format.Alignment === 1 || par.Alignment === 1); } catch (eA) {}
    if (!center) return false;
    var size = 0;
    try { size = Number(par.Range.Font.Size) || 0; } catch (eS) {}
    if (size && Math.abs(size - 16) > 1) return false;
    return true;
  },

  /** 判断段落是否只含分页符（目录页尾部那个分页符） */
  _isOnlyPageBreak: function (par) {
    var nt = '';
    try { nt = String(par.Range.Text || ''); } catch (e) { return false; }
    return /[\f\v]/.test(nt) && /^[\f\v\r]*$/.test(nt);
  },

  /** 删除目录并把目录所在页一并删掉：从「目录」标题段起到尾部分页符段整块删除，正文自动顶上来 */
  removeToc: function () {
    var doc = null;
    try { doc = Utils.getDoc(); } catch (eD) {}
    if (!doc) { Utils.alert('未打开文档。'); return 0; }
    var n = 0;

    // ① 主路径：定位「目录」标题 → 目录内容 → 尾部分页符，整块 Range.Delete（连页一起删）
    try {
      var paragraphs = doc.Paragraphs;
      var pc = 0;
      try { pc = paragraphs.Count; } catch (ePC) {}
      var blocks = [];
      var p = 1;
      while (p <= pc) {
        var par = null;
        try { par = paragraphs.Item(p); } catch (ePI) { p++; continue; }
        if (!Convenient._isTocTitle(par)) { p++; continue; }

        var s = 0, e = 0;
        try { s = Number(par.Range.Start) || 0; } catch (eS2) {}
        try { e = Number(par.Range.End) || 0; } catch (eE) {}
        var endP = -1;
        var q = p + 1;
        while (q <= pc) {
          var np = null;
          try { np = paragraphs.Item(q); } catch (eNP) { q++; continue; }
          var ne = 0;
          try { ne = Number(np.Range.End) || 0; } catch (eNE) {}
          if (ne > e) e = ne;
          if (Convenient._isOnlyPageBreak(np)) { endP = q; break; }
          q++;
        }
        if (endP > 0) {
          blocks.push({ s: s, e: e });
          p = endP + 1;   // 跳过整个目录页块，继续找下一个目录
        } else {
          p++;            // 找不到尾部分页符，不当作目录页块
        }
      }
      // 从后往前删除，避免前面的删除影响后面的坐标
      blocks.sort(function (a, b) { return b.s - a.s; });
      for (var k = 0; k < blocks.length; k++) {
        try { doc.Range(blocks[k].s, blocks[k].e).Delete(); n++; } catch (eDel) {}
      }
    } catch (eMain) {}

    // ② 兜底：整块删除失败时（如无标题/无分页符），仍逐个删目录对象与标题
    if (n === 0) {
      try {
        var tocs = doc.TablesOfContents;
        var count = 0;
        try { count = tocs.Count; } catch (eC) {}
        for (var i = count; i >= 1; i--) {
          try { tocs.Item(i).Delete(); n++; } catch (eDl) {}
        }
      } catch (eT) {}
      try {
        var flds = doc.Fields;
        var fc = 0;
        try { fc = flds.Count; } catch (eFC) {}
        for (var j = fc; j >= 1; j--) {
          var f = null;
          try { f = flds.Item(j); } catch (eFI) { continue; }
          var code = '';
          try { code = String(f.Code && f.Code.Text || ''); } catch (eCode) {}
          if (/TOC/i.test(code)) { try { f.Delete(); n++; } catch (eDel2) {} }
        }
      } catch (eF) {}
      try {
        var ps = doc.Paragraphs;
        var pcount = 0;
        try { pcount = ps.Count; } catch (ePC2) {}
        var leftovers = [];
        for (var r = 1; r <= pcount; r++) {
          var pr = null;
          try { pr = ps.Item(r); } catch (ePR) { continue; }
          if (Convenient._isTocTitle(pr)) leftovers.push(pr);
        }
        for (var z = leftovers.length - 1; z >= 0; z--) {
          try { leftovers[z].Range.Delete(); } catch (ePD) {}
        }
      } catch (eTitle) {}
    }

    return n;
  },

  removeHeaderFooter: function () {
    var d = Utils.getDoc();
    var n = 0;
    try {
      var secs = d.Sections;
      for (var i = 1; i <= secs.Count; i++) {
        var sec = secs.Item(i);
        try { var hs = sec.Headers; for (var k = 1; k <= hs.Count; k++) { hs.Item(k).Range.Text = ''; n++; } } catch (e) {}
        try { var fs = sec.Footers; for (var k = 1; k <= fs.Count; k++) { fs.Item(k).Range.Text = ''; n++; } } catch (e) {}
      }
    } catch (e) {}
    return n;
  },

  /* ---------------- 插入页码（对标标书宏「页码」按钮）----------------
   * 在页眉/页脚插入自动页码域（PAGE=33 / NUMPAGES=26），页码随分页自动更新。
   * WPS JSA 兼容要点：
   *   - 域通道多兜底：Range.Fields.Add → Document.Fields.Add → 空域+完整域代码；
   *   - 逐节处理，LinkToPrevious 的节跳过（继承前一节，避免重复插入）；
   *   - 用 Range.Collapse(0) 定位到末尾后逐段追加，保证「第 X 页 共 Y 页」顺序正确；
   *   - 全文 ES5，不依赖 Promise / querySelector 等旧内核不稳定 API。
   */
  /* 小恐龙公文用 wdFieldEmpty(-1) + 完整域代码建页码，不用类型常量 */
  _fieldCode: function (type) {
    return (type === 26) ? 'NUMPAGES \\* Arabic' : 'PAGE \\* Arabic';
  },

  /* 页码字体：参照小恐龙公文 app.config「页码」设置 = 宋体 14.25pt（四号字）。
   * 插入前设到 Selection，插入后再设到页脚 Range（域结果才真正继承字号）。 */
  _pageFont: function (rngOrSel) {
    if (!rngOrSel) return;
    try { rngOrSel.Font.Name = '宋体'; } catch (e1) {}
    try { rngOrSel.Font.NameFarEast = '宋体'; } catch (e2) {}
    try { rngOrSel.Font.NameAscii = '宋体'; } catch (e3) {}
    try { rngOrSel.Font.NameOther = '宋体'; } catch (e4) {}
    try { rngOrSel.Font.Size = 14.25; } catch (e5) {}
  },

  _pageField: function (doc, rng, type) {
    var f = null;
    // ① Range.Fields.Add(类型)
    try { f = rng.Fields.Add(rng, type, '', true); } catch (e1) {}
    // ② Document.Fields.Add(类型)
    if (!f) { try { f = doc.Fields.Add(rng, type, '', true); } catch (e2) {} }
    // ③ 空域 + 完整域代码（本地 JSA 对类型参数支持不一，代码通道最稳）
    if (!f) {
      var code = (type === 26) ? ' NUMPAGES ' : ' PAGE ';
      try { f = rng.Fields.Add(rng, -1, code, true); } catch (e3) {}
      if (!f) { try { f = doc.Fields.Add(rng, -1, code, true); } catch (e4) {} }
    }
    if (f) { try { f.Update(); } catch (e5) {} }
    return !!f;
  },

  _appendFoot: function (foot, kind, payload, doc) {
    var r = null;
    try { r = foot.Range; } catch (e0) { return false; }
    try { r.Collapse(0); } catch (e1) {}   // wdCollapseEnd = 0
    if (kind === 'text') {
      try { r.InsertAfter(payload); return true; } catch (e2) {}
      try { r.Text = payload; return true; } catch (e3) {}
      return false;
    }
    return Convenient._pageField(doc, r, payload);
  },

  _setAlign: function (foot, align) {
    var r = null;
    try { r = foot.Range; } catch (e0) { return false; }
    try { r.ParagraphFormat.Alignment = align; return true; } catch (e1) {}
    try { r.Paragraphs.Item(1).Alignment = align; return true; } catch (e2) {}
    return false;
  },

  /**
   * 插入页码 —— 按「小恐龙公文排版助手」的页码链路实现。
   * 关键：直接对 Footer.Range 调 Fields.Add 在 WPS 里会返回对象却不显示，
   * 必须先切到页脚编辑视图，再用 Selection.TypeText + Selection.Fields.Add
   * （wdFieldEmpty=-1 + "PAGE \\* Arabic"）插入，最后切回主文档。
   * opts: { position:'footer'|'header', align:0左/1中/2右,
   *         format:'plain'|'cn'|'cnTotal'|'dash'|'slashTotal',
   *         noFirst:bool, clear:bool }
   * 返回处理的节数。
   */
  insertPageNumber: function (opts) {
    opts = opts || {};
    var position = (opts.position === 'header') ? 'header' : 'footer';
    var align = (opts.align === 0 || opts.align === 1 || opts.align === 2) ? opts.align : 1;
    var format = opts.format || 'plain';
    var clear = (opts.clear !== false);
    var noFirst = !!opts.noFirst;
    var doc = null;
    try { doc = Utils.getDoc(); } catch (e) {}
    if (!doc) { Utils.alert('未打开文档。'); return 0; }

    // 各格式的「文本 / 域」序列；域统一用 wdFieldEmpty + 完整域代码（小恐龙路线）
    var seq;
    if (format === 'cn') seq = [['text', '第 '], ['field', 33], ['text', ' 页']];
    else if (format === 'cnTotal') seq = [['text', '第 '], ['field', 33], ['text', ' 页 共 '], ['field', 26], ['text', ' 页']];
    else if (format === 'dash') seq = [['text', '— '], ['field', 33], ['text', ' —']];
    else if (format === 'slashTotal') seq = [['field', 33], ['text', ' / '], ['field', 26]];
    else seq = [['field', 33]];   // plain

    var app = null;
    try { app = (doc.Application || (typeof wps !== 'undefined' ? wps.Application : null)); } catch (eA) {}
    var sel = null;
    try { sel = (app && app.Selection) || (typeof wps !== 'undefined' ? wps.Selection : null); } catch (eS) {}
    var view = null;
    try { view = (app && app.ActiveWindow && app.ActiveWindow.ActivePane && app.ActiveWindow.ActivePane.View); } catch (eV) {}

    var done = 0, failed = 0;
    var secs = doc.Sections;
    var i, sec, coll, hf, linked;

    try {
      // ---- 1. 逐节准备：清内容、设对齐、首页不同 ----
      for (i = 1; i <= secs.Count; i++) {
        sec = secs.Item(i);
        coll = (position === 'header') ? sec.Headers : sec.Footers;
        hf = null;
        try { hf = coll.Item(1); } catch (eH) { failed++; continue; }
        linked = false;
        try { linked = !!hf.LinkToPrevious; } catch (eL) {}
        if (i > 1 && linked) continue;   // 链接到前一节会自动继承
        if (noFirst) {
          try { sec.PageSetup.DifferentFirstPageHeaderFooter = true; } catch (eD) {}
          try { coll.Item(2).Range.Text = ''; } catch (eF) {}
        }
        if (clear) { try { hf.Range.Text = ''; } catch (eC) {} }
        try { Convenient._setAlign(hf, align); } catch (eAl) {}
        try { Convenient._pageFont(hf.Range); } catch (eFo) {}
      }

      // ---- 2. 切到当前页页脚/页眉视图，用 Selection 插入（小恐龙核心）----
      var seekOk = false;
      try {
        if (view && view.Type === 0) { try { view.Type = 3; } catch (eT) {} }  // 普通视图→页面视图
        if (view) { view.SeekView = (position === 'header') ? 9 : 10; seekOk = true; } // 9=当前页页眉 10=当前页页脚
      } catch (eSeek) {}

      if (sel && seekOk) {
        var okAll = true;
        try { sel.ParagraphFormat.Alignment = align; } catch (eSA) {}
        try { Convenient._pageFont(sel); } catch (eSF) {}   // 插入前设字体（文本与域都继承）
        for (var k = 0; k < seq.length; k++) {
          if (seq[k][0] === 'text') {
            try { sel.TypeText(seq[k][1]); } catch (eTxt) { okAll = false; }
          } else {
            var f = null, code = Convenient._fieldCode(seq[k][1]);
            // 小恐龙写法：wdFieldEmpty(-1) + 完整域代码 "PAGE \* Arabic"
            try { f = sel.Fields.Add(sel.Range, -1, code); } catch (eF1) {}
            if (!f) { try { f = sel.Fields.Add(sel.Range, -1, ' ' + code + ' '); } catch (eF2) {} }
            if (!f) { try { f = sel.Fields.Add(sel.Range, seq[k][1], '', true); } catch (eF3) {} }
            if (!f) okAll = false;
          }
        }
        try { sel.ParagraphFormat.Alignment = align; } catch (eSA2) {}
        try { Convenient._pageFont(sel); } catch (eSF2) {}
        if (okAll) done = secs.Count > 0 ? 1 : 0; else failed++;
      }

      // ---- 3. 兜底：Selection 通道不可用时，用节级 PageNumbers.Add（仅限纯页码）----
      if (done === 0 && format === 'plain') {
        for (i = 1; i <= secs.Count; i++) {
          sec = secs.Item(i);
          coll = (position === 'header') ? sec.Headers : sec.Footers;
          try { coll.Item(1).PageNumbers.Add(align, !noFirst); done++; }
          catch (ePN) {
            try { coll.Item(1).PageNumbers.Add(align); done++; } catch (ePN2) { failed++; }
          }
          // 小恐龙在 mypageNum.Select() 后设字体：兜底通道也要设字号
          try { Convenient._pageFont(coll.Item(1).Range); } catch (ePNF) {}
        }
      }

      // ---- 4. 恢复主文档视图 ----
      try { if (view && seekOk) view.SeekView = 0; } catch (eBack) {}

    } catch (e) {
      try { if (view) view.SeekView = 0; } catch (eBack2) {}
      Utils.alert('插入页码失败：' + (e.message || e));
      return 0;
    }

    if (done === 0) {
      Utils.alert('插入页码失败：当前文档不支持页脚编辑。\n请确认文档可编辑、未处于保护模式。', '插入页码');
    }
    return done;
  },

  /* ---------------- 以色换色 ---------------- */
  colorReplace: function (opts) {
    var oldC = Utils.hexToWpsColor(opts.oldColor);
    var newC = Utils.hexToWpsColor(opts.newColor);
    var rng = (opts.mode === '3' || opts.mode === '4') ? Utils.getSelection().Range : Utils.getDoc().Content;
    var isText = (opts.mode === '1' || opts.mode === '3');
    var coll = null, total = 0;
    try { coll = isText ? rng.Words : rng.Tables; total = Number(coll.Count) || 0; } catch (e) { total = 0; }
    if (!coll || !total) { UI.status('未找到可处理的对象。', 'ok'); return 0; }
    /* 全文 Words 动辄几十万，逐项 COM 会把 WPS 拖死 → 超上限先拦住并提示缩小范围 */
    var LIMIT = isText ? 20000 : 2000;
    if (total > LIMIT) {
      Utils.alert('处理范围过大（共 ' + total + ' 个' + (isText ? '词' : '表格') +
        '），全文逐项处理会非常慢。\n建议先选中需要处理的范围，并把「范围」切到「选中内容」后再执行。');
      return 0;
    }
    var idx = 1, n = 0, name = isText ? '文字换色' : '底纹换色';
    UI.busy(true);
    UI.status(name + ' 0/' + total + '…', 'busy');
    UI.progress(0, total);
    function step() {
      var end = Math.min(total, idx + 49);
      for (; idx <= end; idx++) {
        try {
          var it = coll.Item(idx);
          if (isText) {
            if (it.Font.Color === oldC) { it.Font.Color = newC; n++; }
          } else if (it.Range.Shading.BackgroundPatternColor === oldC) {
            it.Range.Shading.BackgroundPatternColor = newC; n++;
          }
        } catch (e2) {}
      }
      UI.progress(Math.min(idx - 1, total), total);
      UI.status(name + ' ' + Math.min(idx - 1, total) + '/' + total + '…', 'busy');
      if (idx <= total) { setTimeout(step, 10); }
      else {
        UI.busy(false);
        setTimeout(function () {
          UI.hideProgress();
          UI.status(name + '完成，共处理 ' + n + ' 处。', 'ok');
        }, 200);
      }
    }
    setTimeout(step, 20);
    return total;
  },

  /** 取选区颜色（返回 #RRGGBB） */
  pickColor: function () {
    try {
      var f = Utils.getSelection().Range.Font;
      var c = f.Color;
      if (c === undefined || c === null) return '';
      // WPS 颜色为 BGR：低位R，中位G，高位B
      var r = c & 0xFF, g = (c >> 8) & 0xFF, b = (c >> 16) & 0xFF;
      function h(x) { var s = x.toString(16); return s.length < 2 ? '0' + s : s; }
      return '#' + h(r) + h(g) + h(b);
    } catch (e) { return ''; }
  },

  /* ---------------- 横向页 ---------------- */
  insertLandscape: function (opts) {
    var count = parseInt(opts.count, 10) || 1;
    if (count < 1) count = 1;
    if (count > 50) count = 50;
    var sel = Utils.getSelection();
    if (!sel) return false;

    /*
     * 一个「节」只能有一种页面方向，所以 N 个横向空白页必须是 N 个独立的节。
     * 关键点：新插入的节会「继承前一节的方向」，因此最后一个横向节里装的正是
     * 光标后面的原有内容 —— 若不处理，后续内容会被一路带成横向。
     * 做法：
     *   1) 记住插入点所在节的原始方向/宽高；
     *   2) 循环 count 次插「下一页分节符」并把新节设横向（得到 count 个横向页）；
     *   3) 若光标后还有原有内容，再插一个分节符，把该节恢复为原始方向，
     *      这样后续内容不再被带横（这个恢复节不产生额外空白页，因为它承接原内容）。
     */
    function snapshot(ps) {
      try {
        return {
          orientation: Number(ps.Orientation) || 0,
          w: Number(ps.PageWidth) || 0,
          h: Number(ps.PageHeight) || 0
        };
      } catch (e) { return { orientation: 0, w: 0, h: 0 }; }
    }
    function setLandscape() {
      sel.InsertBreak(2); // wdSectionBreakNextPage=2：分节符（下一页）
      try { sel.Collapse(0); } catch (e0) {} // wdCollapseEnd=0
      var secs = sel.Range.Sections;
      var ps = secs.Item(secs.Count).PageSetup; // 最后一个节 = 新节
      ps.Orientation = 1; // wdOrientLandscape
      // WPS 下 Orientation 有时不联动宽高：仅在仍是竖版时交换，避免横版被换回竖版
      var w = Number(ps.PageWidth), h = Number(ps.PageHeight);
      if (w > 0 && h > 0 && w < h) { ps.PageWidth = h; ps.PageHeight = w; }
    }
    function restore(orig) {
      sel.InsertBreak(2);
      try { sel.Collapse(0); } catch (e0) {}
      var secs = sel.Range.Sections;
      var ps = secs.Item(secs.Count).PageSetup;
      ps.Orientation = orig.orientation; // wdOrientPortrait=0
      var w = Number(ps.PageWidth), h = Number(ps.PageHeight);
      if (orig.orientation === 0 && w > 0 && h > 0 && w > h) {
        ps.PageWidth = h; ps.PageHeight = w;
      } else if (orig.orientation === 1 && w > 0 && h > 0 && w < h) {
        ps.PageWidth = h; ps.PageHeight = w;
      }
    }

    var orig = { orientation: 0, w: 0, h: 0 };
    var atEnd = false;
    try {
      var sec0 = sel.Range.Sections.Item(1);
      orig = snapshot(sec0.PageSetup);
      var doc = Utils.getDoc();
      if (doc && doc.Content) {
        atEnd = (Number(sel.Range.End) >= Number(doc.Content.End) - 2);
      }
    } catch (e) {}

    var n = 0;
    for (var i = 0; i < count; i++) {
      try { setLandscape(); n++; } catch (e) {}
    }
    // 光标后仍有原有内容时，恢复其方向，避免后续页被带成横向
    if (!atEnd && n > 0) {
      try { restore(orig); } catch (e) {}
    }
    return n;
  },

  /** 把选中内容转为横向（前后各插分节符，仅中间节横向，后文保持原方向） */
  selectionToLandscape: function () {
    var sel = Utils.getSelection();
    if (!sel || String(sel.Range.Text || '').replace(/[\r\a\s]/g,'') === '') {
      Utils.alert('请先选中要转为横向的内容。'); return false;
    }
    function setDir(ps, dir) {
      ps.Orientation = dir;
      var w = Number(ps.PageWidth), h = Number(ps.PageHeight);
      if (dir === 1 && w > 0 && h > 0 && w < h) { ps.PageWidth = h; ps.PageHeight = w; }
      else if (dir === 0 && w > 0 && h > 0 && w > h) { ps.PageWidth = h; ps.PageHeight = w; }
    }
    try {
      var s = Number(sel.Range.Start), e = Number(sel.Range.End);
      var doc = Utils.getDoc();
      // 选区末尾是否已在文档末尾：是则后面没有内容需要隔离
      var atEnd = false;
      try {
        if (doc && doc.Content) atEnd = (e >= Number(doc.Content.End) - 2);
      } catch (eA) {}

      /*
       * 关键：分节符的方向存在「该节结束处的分节符」里，新节默认继承前一节方向。
       * 必须从后往前插，先隔离后文：
       *   1) 在选区末尾插分节符 → 后文成为独立节，继承原方向（竖），不受中间节影响；
       *   2) 在选区开头插分节符 → 选中内容成为独立节，继承原方向；
       *   3) 只把「选中内容节」设为横向。
       * 旧实现只在开头插了一个分节符并设横向，选区+后文同属一个横向节，
       * 于是后面所有页都被带成横向。
       */
      if (!atEnd) {
        sel.SetRange(e, e);
        sel.InsertBreak(2); // wdSectionBreakNextPage=2
      }
      sel.SetRange(s, s);
      sel.InsertBreak(2);
      try { sel.Collapse(0); } catch (e0) {}

      var secs = sel.Range.Sections;
      var ps = secs.Item(secs.Count).PageSetup; // 选中内容所在的新节
      setDir(ps, 1);
      return 1;
    } catch (e) {
      Utils.alert('转为横向失败：' + (e.message || e)); return 0;
    }
  },

  /* ---------------- AI 格式转换 ---------------- */
  /** 引导：从剪贴板保留格式粘贴（WPS 原生 Ctrl+Shift+V） */
  aiPasteGuide: function () {
    Utils.alert(
      'AI 格式转换（保留原格式粘贴）：\n\n' +
      '1. 在豆包 / DeepSeek / Kimi 等 AI 中生成内容\n' +
      '2. 全选复制（Ctrl+C）\n' +
      '3. 在 WPS 文档中定位光标\n' +
      '4. 按 Ctrl+Shift+V 选择性粘贴 →「保留源格式」\n\n' +
      '若需转为标书常用样式，可用「格式清理 → 格式统一」\n' +
      '配合「序号处理 / 标题处理」快速规范。',
      'AI 格式转换');
    return 0;
  },

  /* ---------------- 签字盖章汇总 ----------------
   * 判定规则 v2（逐行对齐收费版 qzghz.js）：
   *   · 以「段落」为单位，一段最多一条，落款块里的名称/签字/盖章/日期不拆成多条
   *   · 锚点是「动作词」，长度只量「标签段」（段首到首个冒号与动作词中更靠前者）
   *   · 先用结构判（有动作词 + 标签段短），再用标点、目录点线、条款句式挡正文
   *   · 页码按命中位置取：优先 Information(1)（显示页码），退回 Information(3)（物理）
   *   · 位置一律来自段落 Range.Start/End，不做「全文字符偏移 → Range」换算
   */
  _SIG_MAX_FULL: 60,
  _SIG_MAX_HEAD: 26,
  _SIG_MAX_ITEMS: 400,
  _SIG_CHUNK: 200,
  _SIG_WORDS: [
    '签字盖章', '盖章签字', '电子签章', '电子签字', '电子签名', '电子印章', '电子公章',
    '加盖电子章', '盖电子章', '加盖单位公章', '盖单位公章', '加盖公章',
    '合同专用章', '财务专用章', '盖单位章', '盖法人章', '盖公章',
    '电子章', '单位公章', '企业公章', '单位章', '企业章',
    '骑缝章', '合同章', '财务章', '法人章', '名章', '私章',
    '签字', '签名', '签署', '盖章', '签章', '公章', '印章', '印鉴', '手印', '指印'
  ],
  _SIG_KIND: {
    '签字盖章': 'both', '盖章签字': 'both', '电子签章': 'both', '签章': 'both',
    '手印': 'sign', '指印': 'sign', '姓名': 'sign'
  },
  _SIG_RE_NAME: /(法定代表人|法人代表|授权代表|投标人代表|供应商代表|委托代理人|项目负责人|技术负责人|负责人|经办人|联系人|投标人|供应商|联合体)[^，。；：:、]{0,6}姓名/,
  _SIG_RE_BAD: /(应当|不得|按照|依据|否则|须|之日起|后生效|要求)/,
  _SIG_LABEL: { sign: '签字', seal: '盖章', both: '签章' },
  _SIG_ACT: null,

  _sigInit: function () {
    if (Convenient._SIG_ACT) { return Convenient._SIG_ACT; }
    var W = Convenient._SIG_WORDS.slice(0);
    W.sort(function (a, b) { return b.length - a.length; }); // 长的优先，「盖电子章」不被「公章」截断
    Convenient._SIG_ACT = new RegExp('(' + W.join('|') + ')');
    return Convenient._SIG_ACT;
  },
  /** 实质字数：只数汉字 / 字母 / 数字 */
  _sigCore: function (s) {
    return String(s == null ? '' : s).replace(/[^\u4e00-\u9fa5A-Za-z0-9]/g, '').length;
  },
  /** 疑似：短行且没有任何填写痕迹（无冒号 / 下划线 / 括弧），多半是标题或说明文字 */
  _sigLowHint: function (t, coreT) {
    return !/[：:＿_（）()【】]/.test(t) && coreT <= 6;
  },
  _sigKindOf: function (w) {
    var K = Convenient._SIG_KIND;
    if (K[w]) { return K[w]; }
    var q = w.indexOf('签') >= 0, z = w.indexOf('章') >= 0;
    if (q && z) { return 'both'; }
    if (z || w.indexOf('盖') >= 0 || w.indexOf('印') >= 0) { return 'seal'; }
    return 'sign';
  },
  /** 判定一个段落是不是签字盖章位；命中返回 {i,len,w,k,low} */
  _sigHit: function (txt) {
    var t = String(txt == null ? '' : txt).replace(/[\x01\x07\x0c\r\v\t\n]/g, ' ');
    var m = Convenient._sigInit().exec(t), idx = -1, len = 0, kw = '';
    if (m) { idx = m.index; len = m[0].length; kw = m[0]; }
    else {
      var n = Convenient._SIG_RE_NAME.exec(t);
      if (!n) { return null; }
      idx = n.index + n[0].length - 2; len = 2; kw = '姓名';
    }
    var coreT = Convenient._sigCore(t);
    if (coreT > Convenient._SIG_MAX_FULL) { return null; }        // 整行护栏
    var cut = idx, c = t.search(/[：:]/);
    if (c >= 0 && c < cut) { cut = c; }
    if (Convenient._sigCore(t.substring(0, cut)) > Convenient._SIG_MAX_HEAD) { return null; }
    if (/[。，；;]/.test(t)) { return null; }                       // 完整句子 → 正文条款
    if (/(…{2,}|\.{4,})/.test(t)) { return null; }                 // 目录点线
    if (/[^（(]并加盖/.test(t)) { return null; }                   // 「并加盖」在括号外是条款
    if (Convenient._SIG_RE_BAD.test(t)) { return null; }            // 条款句式
    var k = Convenient._sigKindOf(kw);
    if (k !== 'both' && /^[^。，；;）)】]{0,4}章/.test(t.substring(idx + len, idx + len + 6))) { k = 'both'; }
    return { i: idx, len: len, w: kw, k: k, low: Convenient._sigLowHint(t, coreT) };
  },
  /** 摘要：命中前后各取一段 */
  _sigContext: function (txt, i, len) {
    var s = Math.max(0, i - 12), e = Math.min(txt.length, i + len + 26);
    var str = txt.substring(s, e).replace(/[\x01\x07\x0c\r\v\t　]/g, ' ').replace(/\s+/g, ' ');
    str = str.replace(/^\s+|\s+$/g, '');
    return (s > 0 ? '…' : '') + str + (e < txt.length ? '…' : '');
  },
  /** 取 s 处 len 个字符的文本、页码、是否在表格内 */
  _sigProbe: function (doc, s, len) {
    var r = null, txt = '';
    try { r = doc.Range(s, s + len); txt = String(r.Text || ''); } catch (e) { r = null; }
    var p = 0, phy = false, tbl = false;
    if (r) {
      try { p = Number(r.Information(1)) || 0; } catch (e1) { p = 0; }
      if (!p) { phy = true; try { p = Number(r.Information(3)) || 0; } catch (e2) { p = 0; } }
      try { tbl = !!r.Information(12); } catch (e3) { tbl = false; }
    }
    return { txt: txt, p: p, phy: phy, tbl: tbl };
  },
  /** 段落集合：兼容 doc.Paragraphs / doc.Content.Paragraphs */
  _sigParas: function (doc) {
    try { if (doc && doc.Paragraphs && Number(doc.Paragraphs.Count) > 0) { return doc.Paragraphs; } } catch (e) {}
    try { return doc.Content.Paragraphs; } catch (e2) {}
    return null;
  },
  /** 处理一段：一段最多产出一条。
   *  acc.defer=true 时只做判定，不调用任何 WPS 接口（页码由 fillPagesAsync 延后补算），
   *  这是大文档不卡死的关键：判定阶段零 COM 调用。
   */
  _sigCollect: function (doc, txt, ps, pe, acc) {
    var h = Convenient._sigHit(txt);
    if (!h) { return; }
    if (acc.out.length >= Convenient._SIG_MAX_ITEMS) { acc.truncated++; return; }
    var s = ps + h.i, e = Math.min(pe, s + h.len);
    var ctx = Convenient._sigContext(txt, h.i, h.len);
    if (acc.defer) {
      acc.out.push({
        t: h.k, s: s, e: e, p: 0, phy: false, tbl: false,
        low: h.low, c: ctx, _w: h.w, _ps: ps, _pe: pe
      });
      return;
    }
    var pr = Convenient._sigProbe(doc, s, Math.max(1, e - s));
    if (pr.txt !== h.w) {  // 读回来不是命中词 → 放大到整段，宁可选中整段也不指错地方
      s = ps; e = Math.max(ps + 1, pe - 1);
      pr = Convenient._sigProbe(doc, ps, Math.min(24, Math.max(1, pe - ps)));
    }
    acc.out.push({
      t: h.k, s: s, e: e, p: pr.p, phy: pr.phy, tbl: pr.tbl,
      low: h.low, c: ctx
    });
  },

  /** 把 doc.Content.Text 切成段落，与 WPS Paragraphs.Item(i).Range.Text 等价：
   *  以 \r 为段结束；若 \r 后紧跟 \a（表格单元格/行结束标记），该 \a 归入本段，
   *  这样每段的 s/e 偏移与 WPS 的 Range.Start/End 完全对齐。
   *  返回 [{txt,s,e}]，纯字符串运算，不需要任何 COM 调用。
   */
  _sigSplitText: function (full) {
    var out = [], start = 0, i = 0, L = full.length;
    while (i < L) {
      var cr = full.indexOf('\r', i);          // 跳跃查找，避免逐字符扫描大文档
      if (cr < 0) { break; }
      var end = cr + 1;
      if (end < L && full.charAt(end) === '\x07') { end++; }
      out.push({ txt: full.substring(start, end), s: start, e: end });
      start = end; i = end;
    }
    if (start < L) { out.push({ txt: full.substring(start), s: start, e: L }); }
    return out;
  },

  /** 同步扫描（兼容旧调用），返回收费版结构 {t,s,e,p,phy,tbl,low,c} */
  scanSignatures: function () {
    var out = [], doc = null, ps = null, total = 0, i = 1;
    var acc = { out: out, truncated: 0, defer: false };
    try { doc = Utils.getDoc(); } catch (e) {}
    if (!doc) { return out; }
    ps = Convenient._sigParas(doc);
    if (!ps) { return out; }
    try { total = Number(ps.Count) || 0; } catch (e2) { return out; }
    for (; i <= total; i++) {
      try {
        var p = ps.Item(i), r = p.Range;
        var txt = String(r.Text || ''), st = Number(r.Start), en = Number(r.End);
        if (!txt || st < 0) { continue; }
        Convenient._sigCollect(doc, txt, st, en, acc);
      } catch (e3) {}
    }
    return out;
  },

  /** 精确模式：逐段落（与收费版 qzghz.js 完全同路径），但批更小、主动让出 UI。
   *  只在需要核对结果数时使用；默认走极速模式。
   */
  _scanExact: function (acc, onProgress, finish, shouldStop) {
    var doc = null, ps = null, total = 0, idx = 1;
    try { doc = Utils.getDoc(); } catch (e) {}
    try { ps = Convenient._sigParas(doc); total = ps ? (Number(ps.Count) || 0) : 0; } catch (e2) { total = 0; }
    if (!total) { finish(); return; }
    function step() {
      try { if (shouldStop && shouldStop()) { finish(); return; } } catch (e3) {}
      var end = Math.min(total, idx + 99);
      for (; idx <= end; idx++) {
        try {
          var p = ps.Item(idx), r = p.Range;
          var txt = String(r.Text || ''), st = Number(r.Start), en = Number(r.End);
          if (!txt || st < 0) { continue; }
          Convenient._sigCollect(doc, txt, st, en, acc);
        } catch (e4) {}
      }
      try { if (onProgress) { onProgress(Math.min(idx - 1, total), total); } } catch (e5) {}
      if (idx <= total) { setTimeout(step, 15); }
      else { finish(); }
    }
    setTimeout(step, 20);
  },

  /** 极速模式：一次性读全文（仅 1 次 COM 调用），之后全部是纯 JS 判定。
   *  判定函数 _sigHit 与收费版 v2 逐字一致，命中结果不变；页码延后到 fillPagesAsync。
   */
  _scanFast: function (acc, onProgress, finish, shouldStop) {
    var doc = null;
    try { doc = Utils.getDoc(); } catch (e) {}
    setTimeout(function () {
      try { if (shouldStop && shouldStop()) { finish(); return; } } catch (e0) {}
      var full = '';
      try { full = String(doc && doc.Content ? (doc.Content.Text || '') : ''); } catch (e1) { full = ''; }
      if (!full) { // 取不到全文（受保护文档/异常）→ 自动回退精确模式
        Convenient._scanExact(acc, onProgress, finish, shouldStop);
        return;
      }
      var paras = Convenient._sigSplitText(full), i = 0;
      try { if (onProgress) { onProgress(0, paras.length); } } catch (e2) {}
      function step() {
        try { if (shouldStop && shouldStop()) { finish(); return; } } catch (e3) {}
        var end = Math.min(paras.length, i + 1500);
        for (; i < end; i++) {
          Convenient._sigCollect(doc, paras[i].txt, paras[i].s, paras[i].e, acc);
        }
        try { if (onProgress) { onProgress(i, paras.length); } } catch (e4) {}
        if (i < paras.length) { setTimeout(step, 10); }
        else { finish(); }
      }
      setTimeout(step, 10);
    }, 20);
  },

  /** 分批异步扫描：onProgress(cur,total) 刷新进度；shouldStop() 为真则中止。
   *  opts.mode: 'fast'（默认，推荐）/ 'exact'（逐段核对用）。
   *  返回清单里 p 暂为 0，由 fillPagesAsync 分批补页码（可跳过）。
   */
  scanSignaturesAsync: function (onProgress, done, shouldStop, opts) {
    opts = opts || {};
    var found = [], acc = { out: found, truncated: 0, defer: true };
    var finish = function () { if (done) { done(found); } };
    if (opts.mode === 'exact') { Convenient._scanExact(acc, onProgress, finish, shouldStop); }
    else { Convenient._scanFast(acc, onProgress, finish, shouldStop); }
  },

  /** 页码补算：每批 2 条，逐条调用 Information(1)（大文档上重分页很慢），
   *  每批之间主动让出 UI，可随时停止/跳过。判定阶段已完成，跳过页码不影响清单内容。
   */
  fillPagesAsync: function (list, onProgress, done, shouldStop) {
    var doc = null, i = 0;
    try { doc = Utils.getDoc(); } catch (e) {}
    function finish(stopped) { if (done) { done(list, !!stopped); } }
    if (!doc || !list || !list.length) { finish(false); return; }
    function step() {
      try { if (shouldStop && shouldStop()) { finish(true); return; } } catch (e0) {}
      var end = Math.min(list.length, i + 2);
      for (; i < end; i++) {
        var it = list[i];
        try {
          var pr = Convenient._sigProbe(doc, it.s, Math.max(1, it.e - it.s));
          if (it._w && pr.txt !== it._w) {   // 偏移校验失败 → 退回整段（与精确模式一致）
            it.s = it._ps; it.e = Math.max(it._ps + 1, it._pe - 1);
            pr = Convenient._sigProbe(doc, it._ps, Math.min(24, Math.max(1, it._pe - it._ps)));
          }
          it.p = pr.p; it.phy = pr.phy; it.tbl = pr.tbl;
          try { delete it._w; delete it._ps; delete it._pe; } catch (e2) {}
        } catch (e3) {}
      }
      try { if (onProgress) { onProgress(i, list.length); } } catch (e4) {}
      if (i < list.length) { setTimeout(step, 15); }
      else { finish(false); }
    }
    setTimeout(step, 20);
  },

  /** 定位到清单中的某一处：选中命中范围并滚动过去，失败则按页码跳转 */
  gotoSignature: function (item) {
    if (!item) { return false; }
    var app = null, doc = null;
    try { app = Utils.getApplication(); } catch (e) {}
    try { doc = Utils.getDoc(); } catch (e2) {}
    if (!doc && app) { try { doc = app.ActiveDocument; } catch (e3) {} }
    if (!doc) { return false; }
    try {
      var s = Number(item.s), e4 = Number(item.e);
      if (isNaN(s) || isNaN(e4)) { throw new Error('bad range'); }
      var r = doc.Range(s, e4);
      r.Select();
      try { app.ActiveWindow.ScrollIntoView(r, true); } catch (e5) {}
      return true;
    } catch (e6) {}
    try { app.Selection.GoTo(1, 1, Number(item.p) || 1); return true; } catch (e7) {}
    return false;
  },

  /** 复制清单：按「第N处（类型）——第M页」，优先 execCommand，失败再试 WPS 剪贴板 */
  copySignatureList: function (list) {
    if (!list || !list.length) { return false; }
    var pages = {}, pn = 0, i, p;
    for (i = 0; i < list.length; i++) { p = list[i].p; if (!pages[p]) { pages[p] = 1; pn++; } }
    var lines = [];
    for (i = 0; i < list.length; i++) {
      lines.push('第' + (i + 1) + '处（' + (Convenient._SIG_LABEL[list[i].t] || '签字') +
        '）——第' + (list[i].p || '?') + '页');
    }
    var txt = '签字盖章汇总（共 ' + list.length + ' 处，涉及 ' + pn + ' 页）\n' + lines.join('\n');
    try {
      var ta = document.createElement('textarea');
      ta.value = txt; ta.setAttribute('readonly', '');
      ta.style.cssText = 'position:fixed;left:-9999px;top:0;opacity:0;';
      document.body.appendChild(ta); ta.focus(); ta.select();
      var ok = false;
      try { ok = document.execCommand('copy'); } catch (e1) { ok = false; }
      document.body.removeChild(ta);
      if (ok) { return true; }
    } catch (e2) {}
    try {
      var cb = Utils.getApplication().Clipboard;
      if (cb && cb.SetText) { cb.SetText(txt); return true; }
    } catch (e3) {}
    return false;
  },

  /** 生成签字盖章汇总文本（兼容旧入口） */
  signatureSummary: function () {
    var list = Convenient.scanSignatures();
    if (!list.length) { Utils.alert('未扫描到签字盖章相关位置。'); return 0; }
    var txt = '签字盖章位置汇总（共 ' + list.length + ' 处）\n================================\n';
    for (var i = 0; i < list.length; i++) {
      txt += (i + 1) + '. 第 ' + (list[i].p || '?') + ' 页 [' +
        (Convenient._SIG_LABEL[list[i].t] || '签字') + ']：' + list[i].c + '\n';
    }
    try {
      var clipboard = Utils.getApplication().Clipboard;
      if (clipboard && clipboard.SetText) { clipboard.SetText(txt); }
    } catch (e) {}
    Utils.alert(txt, '签字盖章汇总');
    return list.length;
  },

  /** 英文标点转中文 */
  punctuation: function () { return CleanProcess.punctuation(); }
};
