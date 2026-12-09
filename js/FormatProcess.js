/**
 * 标书工具箱 - 排版工具模块
 * 移植自小恐龙公文排版助手「版面 → 排版」下拉库（glyFormat）的 10 个功能。
 * 全部 ES5 语法，WPS JSA 兼容；每个功能支持「选区 / 全文」两种作用范围。
 */
var FormatProcess = {

  /** 是否存在有效选区：优先用 Start/End 判定，兼容只选中一张图片（Characters.Count=1）的情形 */
  hasSelection: function () {
    try {
      var sel = Utils.getSelection();
      var rng = sel.Range;
      var s = 0, e = 0;
      try { s = Number(rng.Start) || 0; e = Number(rng.End) || 0; } catch (eP) {}
      if (e > s) return true;
      var cnt = 0;
      try { cnt = Number(rng.Characters.Count) || 0; } catch (e) {}
      return cnt > 0;
    } catch (e) { return false; }
  },

  /**
   * 查找替换通道：先参数式 Execute，失败再属性式 Execute。
   * scoped=true 用 wdFindStop(0) 限定选区；false 用 wdFindContinue(1) 覆盖全文。
   */
  _replace: function (range, find, repl, wildcard, scoped) {
    if (!range) return 0;
    var wrap = scoped ? 0 : 1;
    var wc = wildcard ? true : false;
    var ok = false;
    // 通道1：参数式 Execute（与 Utils.findReplace / TableProcess._replace 一致）
    try {
      var f = range.Find;
      try { f.ClearFormatting(); } catch (e1) {}
      try { f.Replacement.ClearFormatting(); } catch (e2) {}
      ok = !!f.Execute(find, false, false, wc, false, false, true, wrap, false, repl, 2);
    } catch (eA) { ok = false; }
    // 通道2：属性式 + Execute（个别 WPS 版本参数式不稳定）
    if (!ok) {
      try {
        var f2 = range.Find;
        try { f2.ClearFormatting(); } catch (e3) {}
        try { f2.Replacement.ClearFormatting(); } catch (e4) {}
        f2.Text = find;
        f2.Replacement.Text = repl;
        f2.MatchWildcards = wc;
        f2.Forward = true;
        f2.Wrap = wrap;
        ok = !!f2.Execute(find, false, false, wc, false, false, true, wrap, false, repl, 2);
      } catch (eB) { ok = false; }
    }
    return ok ? 1 : 0;
  },

  /** 断行重排：删除非句末标点后的多余段落标记，把断行接回去 */
  fullLine: function (range, scoped) {
    return this._replace(range, '([!。：！？])^13@', '\\1', true, scoped);
  },

  /** 换行符转回车：软回车(^l) 转段落标记(^p) */
  r2n: function (range, scoped) {
    return this._replace(range, '^l', '^p', false, scoped);
  },

  /** 删除所有空白：^w（连续空白）+ 全角空格 */
  delSpace: function (range, scoped) {
    var n = 0;
    n += this._replace(range, '^w', '', false, scoped);
    n += this._replace(range, '\u3000', '', false, scoped);
    return n;
  },

  /** 删除空格（半角空格，选定范围） */
  delSelectSpace: function (range, scoped) {
    return this._replace(range, ' ', '', false, scoped);
  },

  /** 删除所有空行：遍历段落，删除文字为空且不含图形的空段 */
  delEmptyLine: function (range) {
    var n = 0;
    var paras = null;
    try { paras = range.Paragraphs; } catch (e) {}
    if (!paras) return 0;
    var cnt = 0;
    try { cnt = Number(paras.Count) || 0; } catch (eC) {}
    for (var i = cnt; i >= 1; i--) {   // 从后往前，避免删后索引变化
      var p = null;
      try { p = Utils.item(paras, i); } catch (eI) {}
      if (!p) continue;
      var t = '';
      try { t = String(p.Range.Text || ''); } catch (eT) {}
      if (t.replace(/[\s\u3000\r\a\f\v]/g, '') !== '') continue;
      var hasShape = false;
      try { hasShape = (Number(p.Range.ShapeRange.Count) || 0) > 0; } catch (eS) {}
      if (hasShape) continue;
      try { p.Range.Delete(); n++; } catch (eD) {}
    }
    return n;
  },

  /** 判断图片位置是否落在处理范围内：选区模式只删完全落在选区内的图片，绝不误删选区外内容 */
  _shapeInRange: function (shape, range, scoped) {
    if (!scoped) return true;
    try {
      var rs = Number(range.Start) || 0;
      var re = Number(range.End) || 0;
      var ss = Number(shape.Range.Start) || 0;
      var se = Number(shape.Range.End) || 0;
      // 无法确定位置时保守跳过，宁可不删也不误删
      if (!rs && !re) return false;
      return ss >= rs && se <= re;
    } catch (e) { return false; }
  },

  /** 删除图片图表：直接遍历内联图形并按位置过滤（选区模式只删选区内的），^g 查找仅作补充 */
  delGraphic: function (range, scoped) {
    var n = 0;
    try {
      var shapes = Utils.getDoc().InlineShapes;
      var cnt = 0;
      try { cnt = Number(shapes.Count) || 0; } catch (eC) {}
      for (var i = cnt; i >= 1; i--) {
        var sh = null;
        try { sh = Utils.item(shapes, i); } catch (eI) { continue; }
        if (!sh) continue;
        if (!this._shapeInRange(sh, range, scoped)) continue;
        try { sh.Delete(); n++; } catch (eD) {}
      }
    } catch (e) {}
    // ^g 查找替换仅作全文模式的补充：选区模式绝不用它，避免 WPS 下越过选区删掉全文图片
    if (!n && !scoped) {
      try { n = this._replace(range, '^g', '', false, scoped); } catch (eG) {}
    }
    return n;
  },

  /** 删除超链接：保留文字、去掉链接（Fields.Unlink），兜底 Hyperlinks.Delete */
  removeUrl: function (range) {
    var n = 0;
    try {
      var flds = range.Fields;
      flds.Unlink();
      n = 1;
    } catch (e1) {
      try {
        var hs = range.Hyperlinks;
        var cnt = 0;
        try { cnt = Number(hs.Count) || 0; } catch (eC) {}
        for (var i = cnt; i >= 1; i--) {
          try { Utils.item(hs, i).Delete(); n++; } catch (eD) {}
        }
      } catch (e2) {}
    }
    return n;
  },

  /** 中英文之间添加半角空格 */
  addSpace: function (range, scoped) {
    var n = 0;
    n += this._replace(range, '([A-Za-z])([\u3400-\u9fa5])', '\\1 \\2', true, scoped);
    n += this._replace(range, '([\u3400-\u9fa5])([A-Za-z])', '\\1 \\2', true, scoped);
    return n;
  },

  /** 标点符号（英转中）：数字点号除外，WPS 下跳过引号（与小恐龙一致） */
  e2c: function (range, scoped) {
    var n = 0;
    n += this._replace(range, '([!0-9])\\.([!0-9])', '\\1\u3002\\2', true, scoped);
    var map = [
      [',', '\uff0c'], [';', '\uff1b'], [':', '\uff1a'], ['?', '\uff1f'], ['!', '\uff01'],
      ['-', '\u2014'], ['~', '\uff5e'], ['(', '\uff08'], [')', '\uff09'], ['[', '\uff3b'], [']', '\uff3d']
    ];
    for (var i = 0; i < map.length; i++) {
      n += this._replace(range, map[i][0], map[i][1], false, scoped);
    }
    return n;
  },

  /** 标点符号（中转英） */
  c2e: function (range, scoped) {
    var map = [
      ['\u3002', '.'], ['\uff0c', ','], ['\uff1b', ';'], ['\uff1a', ':'], ['\uff1f', '?'], ['\uff01', '!'],
      ['\u2014', '-'], ['\uff5e', '~'], ['\uff08', '('], ['\uff09', ')'], ['\uff3b', '['], ['\uff3d', ']'],
      ['\u201c', '"'], ['\u201d', '"'], ['\u2018', "'"], ['\u2019', "'"]
    ];
    var n = 0;
    for (var i = 0; i < map.length; i++) {
      n += this._replace(range, map[i][0], map[i][1], false, scoped);
    }
    return n;
  },

  /** 统一入口：scope='selection' 只处理选区，否则处理全文 */
  run: function (key, scope) {
    var scoped = (scope === 'selection');
    var range = null;
    if (scoped) {
      try { range = Utils.getSelection().Range; } catch (eS) {}
    } else {
      var doc = Utils.getDoc();
      if (!doc) { Utils.alert('未打开文档。'); return 0; }
      try { range = doc.Content; } catch (eD) {}
    }
    if (!range) { Utils.alert('无法定位处理范围。'); return 0; }
    switch (key) {
      case 'fullLine': return this.fullLine(range, scoped);
      case 'r2n': return this.r2n(range, scoped);
      case 'delSpace': return this.delSpace(range, scoped);
      case 'delSelectSpace': return this.delSelectSpace(range, scoped);
      case 'delEmptyLine': return this.delEmptyLine(range, scoped);
      case 'delGraphic': return this.delGraphic(range, scoped);
      case 'removeUrl': return this.removeUrl(range, scoped);
      case 'addSpace': return this.addSpace(range, scoped);
      case 'e2c': return this.e2c(range, scoped);
      case 'c2e': return this.c2e(range, scoped);
      default: return 0;
    }
  }
};
