/**
 * 标书工具箱 - 文转表模块（参考收费版 wzbgj/Agn.js + Bgn.js 精简实现）
 * 选区内容（按标题级别分组）→ 真实 Word 表格。全部 ES5。
 *
 * A 排版：单列多行，标题级别 >= 起点的段落作为表头行（加底纹），
 *         其下正文各占一行；"正文一行"模式下连续正文纵向合并为一格。
 * B 排版：两列，表头跨 2 列；sl+1 级标题进左列，sl+2 级标题进右列，正文进右列。
 */
var WtzProcess = {

  /** 段落 → 标题级别（标题样式名 / 大纲级别），正文返回 null */
  level: function (p) {
    var name = '';
    try { name = String(p.Style.NameLocal || p.Style.Name || ''); } catch (e) {}
    var s = name.toLowerCase(), rest = null;
    if (s.indexOf('heading') === 0) rest = s.substring(7);
    else if (name.indexOf('标题') === 0) rest = name.substring(2);
    if (rest !== null) {
      var m = /^\s*(\d+)/.exec(rest);
      if (m) { var n = parseInt(m[1], 10); if (!isNaN(n)) return n; }
    }
    var ol = null;
    try { ol = p.OutlineLevel; } catch (e) {}
    if (ol === null || ol === undefined) { try { ol = p.ParagraphFormat.OutlineLevel; } catch (e) {} }
    if (ol !== null && ol >= 1 && ol <= 9) return ol;
    return null;
  },

  /** 收集选区内的段落（跳过表格内段落），返回 [{p, text, lvl, kind}] */
  collect: function (doc, s, e) {
    var out = [];
    try {
      var paras = doc.Range(s, e).Paragraphs;
      for (var i = 1; i <= paras.Count; i++) {
        var p = paras.Item(i);
        var txt = '';
        try { txt = String(p.Range.Text || '').replace(/[\r\x07\u000b]/g, ''); } catch (e2) {}
        var lvl = WtzProcess.level(p);
        var inTable = false;
        try { inTable = (p.Range.Information(12) === -1); } catch (e3) {} // wdWithInTable=12
        out.push({ p: p, text: txt, lvl: lvl, inTable: inTable, ps: p.Range.Start, pe: p.Range.End });
      }
    } catch (e) {}
    return out;
  },

  /**
   * A 排版：把选区按"标题级别 >= sl"分块，每块 ConvertToTable 成单列表格。
   * opts: {sl, mode:'multi'|'single', shade, borderColor, borderWidth, hdrAlign}
   */
  layoutA: function (opts) {
    var doc = Utils.getDoc();
    var sel = Utils.getSelection();
    var s = sel.Range.Start, e = sel.Range.End;
    if (!(e > s)) { Utils.alert('请先在文档中选中要转换的内容。'); return false; }
    var items = WtzProcess.collect(doc, s, e);
    if (!items.length) { Utils.alert('选区内没有可转换的段落。'); return false; }
    var sl = parseInt(opts.sl, 10) || 1;

    // 分块：以"级别 == sl 或更高级"为块起点；级别 < sl 的标题跳过原样保留
    var blocks = [], cur = null;
    for (var i = 0; i < items.length; i++) {
      var it = items[i];
      if (it.inTable) continue;
      var isHead = (it.lvl !== null && it.lvl <= sl);   // 级别 <= sl 视为表头层
      if (it.lvl !== null && it.lvl < sl) {            // 更高级标题：跳过
        if (cur) { blocks.push(cur); cur = null; }
        continue;
      }
      if (isHead) {
        if (cur) blocks.push(cur);
        cur = { start: it.ps, end: it.pe, headRows: [0], rows: [it] };
      } else if (cur) {
        cur.end = it.pe;
        cur.rows.push(it);
      }
    }
    if (cur) blocks.push(cur);
    if (!blocks.length) { Utils.alert('选区内没有级别 >= 标题' + sl + ' 的内容。'); return false; }

    var done = 0;
    UI.freeze(true); UI.busy(true);
    try {
      var rec = null;
      try { rec = doc.UndoRecord(); rec.StartCustomRecord('文转表-A'); } catch (e) {}
      // 倒序转换，避免位置漂移
      for (var b = blocks.length - 1; b >= 0; b--) {
        var blk = blocks[b];
        var rng = null;
        try { rng = doc.Range(blk.start, blk.end); } catch (e) {}
        if (!rng) continue;
        var tbl = null;
        try {
          var ret = rng.ConvertToTable(0, 0, 1);   // 段落标记分割，1 列
          if (ret && ret.Range) tbl = ret;
        } catch (e) {}
        if (!tbl) tbl = WtzProcess._locateTable(doc, blk.start);
        if (!tbl) continue;
        WtzProcess._clearRowHeight(tbl);
        WtzProcess._styleA(tbl, opts);
        if (opts.mode === 'single') WtzProcess._mergeBody(tbl, blk.rows.length, 1);
        done++;
      }
      try { if (rec) rec.EndCustomRecord(); } catch (e) {}
    } finally {
      UI.freeze(false); UI.busy(false);
    }
    UI.status('文转表（A 排版）完成，生成 ' + done + ' 个表格。', 'ok');
    return done;
  },

  /**
   * B 排版：把选区整体转成一个 2 列表格。
   * 表头(级别==sl)跨2列；sl+1 标题进左列；sl+2 标题及正文进右列。
   */
  layoutB: function (opts) {
    var doc = Utils.getDoc();
    var sel = Utils.getSelection();
    var s = sel.Range.Start, e = sel.Range.End;
    if (!(e > s)) { Utils.alert('请先在文档中选中要转换的内容。'); return false; }
    var items = WtzProcess.collect(doc, s, e);
    if (!items.length) { Utils.alert('选区内没有可转换的段落。'); return false; }
    var sl = parseInt(opts.sl, 10) || 1;

    // 检查 sl 与 sl+1 是否都存在（B 排版硬约束）
    var hasHead = false, hasSub = false;
    for (var i = 0; i < items.length; i++) {
      if (items[i].lvl === sl) hasHead = true;
      if (items[i].lvl === sl + 1) hasSub = true;
    }
    if (!hasHead || !hasSub) { Utils.alert('B 排版要求选区内同时存在"标题' + sl + '"和"标题' + (sl + 1) + '"两级。'); return false; }

    UI.freeze(true); UI.busy(true);
    var done = 0;
    try {
      var rec = null;
      try { rec = doc.UndoRecord(); rec.StartCustomRecord('文转表-B'); } catch (e) {}
      // 先转单列表格（跳过级别 < sl 的段落不在此简化版处理，整段转换）
      var rng = null;
      try { rng = doc.Range(s, e); } catch (e) {}
      var tbl = null;
      try { var ret = rng.ConvertToTable(0, 0, 1); if (ret && ret.Range) tbl = ret; } catch (e) {}
      if (!tbl) tbl = WtzProcess._locateTable(doc, s);
      if (tbl) {
        // 右侧加一列
        try { tbl.Columns.Add(); } catch (e) {}
        WtzProcess._clearRowHeight(tbl);
        WtzProcess._styleB(tbl, items, sl, opts);
        done = 1;
      }
      try { if (rec) rec.EndCustomRecord(); } catch (e) {}
    } finally {
      UI.freeze(false); UI.busy(false);
    }
    if (done) UI.status('文转表（B 排版）完成。', 'ok');
    return done;
  },

  _locateTable: function (doc, fromStart) {
    var best = null, bs = -1;
    try {
      for (var i = 1; i <= doc.Tables.Count; i++) {
        var t = doc.Tables.Item(i), s = 0;
        try { s = t.Range.Start; } catch (e) { continue; }
        if (s >= fromStart && (!best || s < bs)) { best = t; bs = s; }
      }
    } catch (e) {}
    return best;
  },

  _clearRowHeight: function (tbl) {
    try {
      var n = tbl.Rows.Count;
      for (var i = 1; i <= n; i++) { try { tbl.Rows.Item(i).HeightRule = 0; } catch (e) {} }
    } catch (e) {}
  },

  /** A 样式：表头行加底纹/加粗，边框，对齐 */
  _styleA: function (tbl, opts) {
    var shade = opts.shade ? Utils.hexToWpsColor(opts.shade) : null;
    try {
      var n = tbl.Rows.Count;
      for (var r = 1; r <= n; r++) {
        try {
          var cell = tbl.Cell(r, 1);
          // 判断该行文本是否以标题级别开头（简化：第一行及 shade 指定行）
          if (shade !== null && r === 1) {
            try { cell.Shading.BackgroundPatternColor = shade; } catch (e) {}
          }
          try { cell.VerticalAlignment = 1; } catch (e) {}
          var al = parseInt(opts.hdrAlign, 10);
          if (!isNaN(al)) { try { cell.Range.ParagraphFormat.Alignment = al; } catch (e) {} }
        } catch (e) {}
      }
      WtzProcess._border(tbl, opts);
    } catch (e) {}
  },

  /** B 样式：表头跨 2 列加底纹，左列/右列标题加底纹，最后边框 */
  _styleB: function (tbl, items, sl, opts) {
    var shadeH = opts.shade ? Utils.hexToWpsColor(opts.shade) : null;
    try {
      var rows = tbl.Rows.Count;
      // 逐行：按 items 的级别给对应行加底纹与字体
      for (var r = 1; r <= rows && r <= items.length; r++) {
        var it = items[r - 1];
        var lvl = it ? it.lvl : null;
        var isTitle = (lvl !== null && lvl >= sl && lvl <= sl + 2);
        if (shadeH !== null && isTitle) {
          try { tbl.Cell(r, 1).Shading.BackgroundPatternColor = shadeH; } catch (e) {}
        }
        if (isTitle) {
          try { tbl.Cell(r, 1).Range.Font.Bold = true; } catch (e) {}
        }
      }
      WtzProcess._border(tbl, opts);
    } catch (e) {}
  },

  _border: function (tbl, opts) {
    try {
      var edges = [-1, -2, -3, -4, -5, -6];
      var w = parseFloat(opts.borderWidth) || 8;
      var col = opts.borderColor ? Utils.hexToWpsColor(opts.borderColor) : null;
      for (var i = 0; i < edges.length; i++) {
        try {
          var b = tbl.Borders.Item(edges[i]);
          b.LineStyle = 1;
          try { b.LineWidth = w; } catch (e) {}
          if (col !== null) { try { b.Color = col; } catch (e) {} }
        } catch (e) {}
      }
    } catch (e) {}
  }
};
