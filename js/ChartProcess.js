/**
 * 标书工具箱 - 图表处理模块
 * 面板 ui/chart.html 调用；全部 ES5 语法。
 * 功能：插入多行多列表格、图片铺满单元格、图片统一尺寸、表格合一。
 */
var ChartProcess = {

  /** 插入多行多列表格（在光标所在单元格内） */
  insertGrid: function (opts) {
    var rows = parseInt(opts.rows, 10) || 2;
    var cols = parseInt(opts.cols, 10) || 2;
    if (rows < 1 || cols < 1 || rows > 50 || cols > 30) {
      Utils.alert('行数需在 1-50、列数需在 1-30 之间。'); return false;
    }
    var sel = Utils.getSelection();
    if (!sel) { Utils.alert('请先打开文档。'); return false; }
    try {
      var tbl = sel.Range.Tables.Add(sel.Range, rows, cols);
      if (opts.shade) {
        var color = Utils.hexToWpsColor(opts.shadeColor) || 15132390;
        try { tbl.Range.Shading.BackgroundPatternColor = color; } catch (e) {}
      }
      try { tbl.Borders.Enable = true; } catch (e) {}
      return 1;
    } catch (e) {
      Utils.alert('插入表格失败：' + (e.message || e) + '\n请将光标定位在表格单元格内或正文段落中。');
      return 0;
    }
  },

  /** 图片铺满单元格。scope: sel(选中单元格)/all(全文表格) */
  fillCells: function (opts) {
    var d = Utils.getDoc();
    var tables = [];
    if (opts.scope === 'sel') {
      try {
        var sel = Utils.getSelection();
        if (sel.Cells && sel.Cells.Count > 0) {
          var arr = [];
          for (var i = 1; i <= sel.Cells.Count; i++) {
            try { arr.push(sel.Cells.Item(i)); } catch (e) {}
          }
          UI.batch(arr, function (cell) { return ChartProcess.fillCell(cell, opts); }, '铺满单元格');
          return arr.length;
        }
      } catch (e) {}
      Utils.alert('请先选中要处理的单元格。');
      return 0;
    }
    try {
      var ts = d.Tables;
      var list = [];
      for (var i = 1; i <= ts.Count; i++) { try { list.push(ts.Item(i)); } catch (e) {} }
      var cells = [];
      for (var j = 0; j < list.length; j++) {
        try {
          var cs = list[j].Range.Cells;
          for (var k = 1; k <= cs.Count; k++) { try { cells.push(cs.Item(k)); } catch (e) {} }
        } catch (e) {}
      }
      UI.batch(cells, function (cell) { return ChartProcess.fillCell(cell, opts); }, '铺满单元格');
      return cells.length;
    } catch (e) {
      Utils.alert('处理失败：' + (e.message || e)); return 0;
    }
  },

  /** 单个单元格：把其中的图片铺满单元格（设为单元格宽度） */
  fillCell: function (cell, opts) {
    try {
      var ins = cell.Range.InlineShapes;
      if (!ins || ins.Count === 0) return false;
      var w = 0;
      try { w = cell.Width - 8; } catch (e) { w = 0; }
      if (!w || w <= 0) return false;
      var n = 0;
      for (var i = 1; i <= ins.Count; i++) {
        try {
          var img = ins.Item(i);
          var ratio = 1;
          try { ratio = img.Height / img.Width; } catch (e) {}
          img.LockAspectRatio = false;
          img.Width = w;
          img.Height = w * ratio;
          n++;
        } catch (e) {}
      }
      return n ? 1 : false;
    } catch (e) { return false; }
  },

  /** 图片统一尺寸：以选中区域第一张图片为基准 */
  unifySize: function (opts) {
    var rng;
    try { rng = Utils.getSelection().Range; } catch (e) { rng = Utils.getDoc().Content; }
    var imgs = [];
    try {
      var ins = rng.InlineShapes;
      for (var i = 1; i <= ins.Count; i++) { try { imgs.push(ins.Item(i)); } catch (e) {} }
    } catch (e) {}
    if (imgs.length < 2) { Utils.alert('请先选中包含两张以上图片的区域，且第一张为基准尺寸。'); return 0; }
    var bw = 0, bh = 0;
    try { bw = imgs[0].Width; bh = imgs[0].Height; } catch (e) {}
    if (!bw || !bh) { Utils.alert('无法读取基准图片尺寸。'); return 0; }
    UI.batch(imgs.slice(1), function (img) {
      try {
        img.LockAspectRatio = false;
        img.Width = bw;
        img.Height = bh;
        return 1;
      } catch (e) { return false; }
    }, '图片统一尺寸');
    return imgs.length - 1;
  },

  /** 表格合一：把选中的「表中表」并入外层表格（收费版同款算法） */
  mergeTables: function () {
    var task = {
      stage: function (m) { try { UI.status(m, 'busy'); } catch (e) {} },
      total: function (n) { try { UI.progress(0, n || 1); } catch (e) {} },
      progress: function (a, b, label) {
        try { UI.progress(a, b); UI.status(label || ('正在写入第 ' + a + ' / ' + b + ' 行…'), 'busy'); } catch (e) {}
      },
      done: function (m) { try { UI.hideProgress(); UI.status(m, 'ok'); } catch (e) {} },
      warn: function (m) { try { UI.hideProgress(); UI.status(m, 'warn'); } catch (e) {} },
      error: function (m) { try { UI.hideProgress(); UI.status(m, 'err'); } catch (e) {} }
    };
    var res;
    try { res = BHY.run(task); }
    catch (e) { try { UI.status('表格合一失败：' + (e.message || e), 'err'); } catch (e2) {} return 0; }
    return (res && res.ok) ? 1 : 0;
  }
};

/* ==========================================================================
 * 表格合一 —— 逐行复刻收费版「标书宏」算法（ES5，独立作用域，不污染全局）
 * --------------------------------------------------------------------------
 * 只处理【用户选中的那一张"表中表"】，四步：读快照 → 删原表 → 外层格拆成
 * 行×列 → 按原格式写回。外面的大表格、其他表格、其他表中表一律不动。
 *
 * ★ WPS 实测铁律（别改回去）
 *   1) 不能用剪贴板：Range.Copy + PasteAndFormat 会把 WPS 卡死退出。
 *   2) 单用 FormattedText 搬不动图片：图片的 Range.Text 就是 "/"（码值 47）。
 *   3) 抓 cell.Range.Cells 猜内层表结构不可靠，改为按选区找表：
 *      外层 = 包住选区最大的表，表中表 = 装在外层里包住选区最小的表。
 *   4) doc.Tables 的下标会随删表变化 → 按字符位置定位，别缓存下标。
 *   5) 合并格上 Cell.Split 静默无效 → 拆后按 Rows.Count 校验，没拆开就按文字还原。
 *   6) 写入一律"先写目标 → 按内容一字不差校验 → 不匹配换下一条路"。
 * ========================================================================== */
var BHY = (function () {
var bhyapp = null;
function bhyApp() {
  if (!bhyapp) { try { bhyapp = Utils.getApplication(); } catch (e) { bhyapp = null; } }
  return bhyapp;
}

function bhyDoc() { return Utils.getDoc(); }
function bhyErr(e) {
  if (!e) { return '未知错误'; }
  var m = '';
  try { m = e.message || e.description || ''; } catch (er) { m = ''; }
  if (!m) { m = String(e); }
  m = String(m).replace(/\s+/g, ' ');
  if (m.length > 90) { m = m.slice(0, 90) + '…'; }
  return m;
}

/* ================= 基础 ================= */
function bhyBodyLen(txt) {                        // 剥掉末尾段落符与单元格结束符 \a
  var s = String(txt == null ? '' : txt);
  var ln = s.length;
  while (ln > 0 && /[\u0007\r\n\v\f]/.test(s.charAt(ln - 1))) { ln--; }
  return ln;
}
function bhyNorm(t) { return String(t == null ? '' : t).replace(/[\r\n\v\f\u0007]/g, ''); }
function bhyCellText(cell) { try { return String(cell.Range.Text == null ? '' : cell.Range.Text); } catch (e) { return ''; } }
function bhyRowIndex(cell) { try { var r = cell.RowIndex; return (typeof r === 'number' && r > 0) ? r : -1; } catch (e) { return -1; } }
function bhyColIndex(cell) { try { var c = cell.ColumnIndex; return (typeof c === 'number' && c > 0) ? c : -1; } catch (e) { return -1; } }
function bhyInline(t) { return String(t == null ? '' : t).replace(/[\r\n]+/g, '\v').replace(/[\u0007]/g, ''); }
function bhyPos(o) { try { return { s: o.Range.Start, e: o.Range.End }; } catch (err) { return null; } }

function bhyScanCells(rng) {                      // 按顺序取范围内全部格子
  var out = [];
  if (!rng) { return out; }
  var cs = null;
  try { cs = rng.Cells; } catch (e) { return out; }
  var n = 0;
  try { n = cs.Count; } catch (e) { n = 0; }
  for (var i = 1; i <= n; i++) {
    var c = null;
    try { c = cs.Item(i); } catch (e) { continue; }
    if (c) { out.push(c); }
  }
  return out;
}

/* ================= 按位置找表 ================= */

/* doc.Tables 全量快照：[{ t, s, e }] */
function bhyTables(doc) {
  var out = [], n = 0;
  try { n = doc.Tables.Count; } catch (e) { n = 0; }
  for (var i = 1; i <= n; i++) {
    var t = null;
    try { t = doc.Tables.Item(i); } catch (e1) { continue; }
    var p = bhyPos(t);
    if (p && p.e > p.s) { out.push({ t: t, s: p.s, e: p.e }); }
  }
  out.sort(function (a, b) { return a.s - b.s; });
  return out;
}

/* 包住 rg 的【最外层】表（范围最大的那张 = 顶层表） */
function bhyOutermostIn(list, rg) {
  var best = null;
  for (var i = 0; i < list.length; i++) {
    if (list[i].s <= rg.s && list[i].e >= rg.e) {
      if (!best || (list[i].e - list[i].s) > (best.e - best.s)) { best = list[i]; }
    }
  }
  return best;
}
function bhyOutermost(doc, rg) { return bhyOutermostIn(bhyTables(doc), rg); }

/* 严格装在 outer 里、包住 rg 的【最内层】表（范围最小的那张 = 表中表） */
function bhyInnermostIn(list, outer, rg) {
  var best = null;
  for (var i = 0; i < list.length; i++) {
    if (!(list[i].s > outer.s && list[i].e <= outer.e)) { continue; }
    if (!(list[i].s <= rg.s && list[i].e >= rg.e)) { continue; }
    if (!best || (list[i].e - list[i].s) < (best.e - best.s)) { best = list[i]; }
  }
  return best;
}

/* 选区里的表格对象（Selection.Tables / Selection.Range.Tables），可能拿到的是外层表，
 * 只作为 bhyInnermost 的补充来源，拿不到就返回 null */
function bhySelTables() {
  var out = [];
  var sel = null;
  try { sel = bhyApp().Selection; } catch (e) { return out; }
  try {
    var a = sel.Tables;
    var n = a ? a.Count : 0;
    for (var i = 1; i <= n; i++) { var t = null; try { t = a.Item(i); } catch (e1) { continue; } if (t) { out.push(t); } }
  } catch (e2) {}
  try {
    var b = sel.Range.Tables;
    var m = b ? b.Count : 0;
    for (var j = 1; j <= m; j++) { var u = null; try { u = b.Item(j); } catch (e3) { continue; } if (u) { out.push(u); } }
  } catch (e4) {}
  return out;
}

/* 表中表：doc.Tables 里没有列出嵌套表时，退回"选区里的表"再筛一遍
 * list 可传入已取好的 doc.Tables 快照，省一次全量扫描 */
function bhyInnerTable(doc, outer, rg, list) {
  var got = bhyInnermostIn(list || bhyTables(doc), outer, rg);
  if (got) { return got; }
  var cands = bhySelTables();
  var best = null;
  for (var i = 0; i < cands.length; i++) {
    var p = bhyPos(cands[i]);
    if (!p || !(p.e > p.s)) { continue; }
    if (!(p.s > outer.s && p.e <= outer.e)) { continue; }          // 必须严装在外部表里
    if (!(p.s <= rg.s && p.e >= rg.e)) { continue; }
    if (!best || (p.e - p.s) < (best.e - best.s)) { best = { t: cands[i], s: p.s, e: p.e }; }
  }
  return best;
}

/* ================= 内容抓取 / 写入 ================= */
function bhyClearCell(doc, cell) {                // 保留单元格结束符，至少留一个空段落
  try {
    var r = cell.Range;
    r.End = r.End - 1;
    if (r.End > r.Start) { r.Delete(); }
  } catch (e) {}
}

/* 抓一段内容：xml = 字符串快照（删源后仍可用，含图片 base64）；fmt 是活 Range，删源即失效 */
function bhyGrab(doc, s, e) {
  var o = { fmt: null, text: '', len: 0, pics: 0, xml: null };
  if (!(e > s)) { return o; }
  var r = null;
  try { r = doc.Range(s, e); } catch (err) { r = null; }
  if (!r) { return o; }
  try { o.fmt = r.FormattedText; } catch (err2) { o.fmt = null; }
  try { o.text = String(r.Text == null ? '' : r.Text); } catch (err3) { o.text = ''; }
  try { o.pics = (r.InlineShapes && r.InlineShapes.Count) || 0; } catch (err4) { o.pics = 0; }
  try { o.xml = r.WordOpenXML || null; } catch (err5) { o.xml = null; }
  if (!o.xml) {                                    // 退一步：只有 XML 里确实带了图片数据才敢用
    try {
      var x2 = r.XML;
      if (x2 && /binData|base64/i.test(String(x2))) { o.xml = String(x2); }
    } catch (err6) {}
  }
  o.len = bhyBodyLen(o.text);
  return o;
}

/* 削掉范围两端的段落符：段落符由新格自己的段落提供，带着会多出空行 */
function bhyTrimMarks(doc, s, e, side) {
  if (!(e > s)) { return { s: s, e: e }; }
  var t = '';
  try { t = String(doc.Range(s, e).Text == null ? '' : doc.Range(s, e).Text); } catch (err) { return { s: s, e: e }; }
  var isMark = function (ch) { return /[\r\n\v\f\u0007]/.test(ch); };
  var a = 0, b = t.length;
  if (side !== 'end') { while (a < b && isMark(t.charAt(a))) { a++; } }
  if (side !== 'start') { while (b > a && isMark(t.charAt(b - 1))) { b--; } }
  return { s: s + a, e: s + b };
}

/* 格子样式快照（纯文本兜底时回填用） */
function bhyCellStyle(cell) {
  var st = { bold: null, italic: null, size: null, name: '', align: null, vAlign: null, fill: null };
  try { var b = cell.Range.Font.Bold; if (typeof b === 'number' && b > -2 && b < 2) { st.bold = b; } } catch (e) {}
  try { var it = cell.Range.Font.Italic; if (typeof it === 'number' && it > -2 && it < 2) { st.italic = it; } } catch (e) {}
  try { var sz = cell.Range.Font.Size; if (typeof sz === 'number' && sz > 0) { st.size = sz; } } catch (e) {}
  try { st.name = String(cell.Range.Font.Name == null ? '' : cell.Range.Font.Name); } catch (e) {}
  try { st.align = cell.Range.ParagraphFormat.Alignment; } catch (e) {}
  try { st.vAlign = cell.VerticalAlignment; } catch (e) {}
  try {
    var f = cell.Shading.BackgroundPatternColor;
    if (typeof f === 'number' && f !== -16777216) { st.fill = f; }      // -16777216 = 无填充
  } catch (e) {}
  return st;
}
function bhyApplyStyle(cell, st) {
  if (!st) { return; }
  try { if (st.bold !== null) { cell.Range.Font.Bold = st.bold; } } catch (e) {}
  try { if (st.italic !== null) { cell.Range.Font.Italic = st.italic; } } catch (e) {}
  try { if (st.size !== null) { cell.Range.Font.Size = st.size; } } catch (e) {}
  try { if (st.name) { cell.Range.Font.Name = st.name; } } catch (e) {}
  try { if (st.align !== null) { cell.Range.ParagraphFormat.Alignment = st.align; } } catch (e) {}
  try { if (st.vAlign !== null) { cell.VerticalAlignment = st.vAlign; } } catch (e) {}
  try { if (st.fill !== null) { cell.Shading.BackgroundPatternColor = st.fill; } } catch (e) {}
}

/* 抓一个格子：正文 + 格式 + pics(图片数，带图的格子禁止退化成写文字) + xml 快照
 * 空格子直接返回，省掉每格 5~6 次 COM 调用 */
function bhyGrabCell(doc, cell) {
  var o = { fmt: null, text: '', style: null, empty: true, pics: 0, xml: null };
  var st = -1, en = -1;
  try { st = cell.Range.Start; en = cell.Range.End; } catch (e) { return o; }
  var raw = bhyCellText(cell);
  try { o.pics = cell.Range.InlineShapes.Count || 0; } catch (ep) { o.pics = 0; }
  if (bhyNorm(raw) === '' && o.pics === 0) { return o; }           // 空格子：到此为止

  o.style = bhyCellStyle(cell);
  if (!(en > st)) { en = st + bhyBodyLen(raw); }
  var r = bhyTrimMarks(doc, st, en, 'end');
  var g = bhyGrab(doc, r.s, r.e);
  o.fmt = g.fmt;
  o.text = g.text;
  o.xml = g.xml;
  if (g.pics > 0) { o.pics = g.pics; }
  o.empty = (bhyNorm(g.text) === '');
  return o;
}

/* 搬一格内容：① InsertXML(Flat OPC，等价保留格式粘贴，含图片) ② FormattedText ③ 纯文本
 * 带图的格子 ①②失败后不再写文字，避免写出占位符 "/" */
function bhyWriteCell(doc, cell, piece) {
  if (!cell || !piece) { return false; }
  var want = bhyNorm(piece.text);
  var hasPic = (piece.pics || 0) > 0;
  bhyClearCell(doc, cell);
  if (want === '' && !hasPic) { return true; }

  var d = null;
  try { d = cell.Range; d.End = d.End - 1; } catch (e0) { d = null; }

  /* ① Flat OPC */
  if (d && piece.xml) {
    try {
      d.InsertXML(piece.xml);
      if (hasPic) { return true; }
      if (bhyNorm(bhyCellText(cell)) === want) { return true; }
    } catch (e1) {}
    bhyClearCell(doc, cell);
    try { d = cell.Range; d.End = d.End - 1; } catch (e1b) { d = null; }
  }

  /* ② FormattedText */
  if (d && piece.fmt) {
    try {
      d.FormattedText = piece.fmt;
      if (hasPic) { return true; }                    // 带图：写完就算完成，不再动它
      if (bhyNorm(bhyCellText(cell)) === want) { return true; }
    } catch (e2) {}
    if (hasPic) { return false; }
    bhyClearCell(doc, cell);
  }

  /* ③ 纯文本（带图的格子绝不走这一步，否则会写出占位字符 "/"） */
  if (hasPic) { return false; }
  if (want === '') { return true; }
  try {
    var d2 = cell.Range;
    d2.End = d2.End - 1;
    d2.Text = bhyInline(piece.text);
    if (bhyNorm(bhyCellText(cell)) === want) { bhyApplyStyle(cell, piece.style); return true; }
  } catch (e3) {}
  bhyClearCell(doc, cell);
  return false;
}

/* 目标格里现在有几张嵌入图片（用来核对图片有没有搬过来） */
function bhyPicCount(cell) {
  if (!cell) { return 0; }
  try { return cell.Range.InlineShapes.Count || 0; } catch (e) { return 0; }
}

/* 兜底还原：拆解没进行时把已抓到的内容按文字写回原格，绝不丢内容 */
function bhyRestoreAsText(doc, tbl, baseRow, baseCol, before, grid, after) {
  var cell = null;
  try { cell = tbl.Cell(baseRow, baseCol); } catch (e) {}
  if (!cell) { return false; }
  var lines = [];
  if (bhyNorm(before.text) !== '') { lines.push(before.text); }
  for (var i = 0; i < grid.length; i++) {
    var cells = [], j;
    for (j = 0; j < grid[i].length; j++) { cells.push(grid[i][j] ? grid[i][j].text : ''); }
    lines.push(cells.join('\t'));
  }
  if (bhyNorm(after.text) !== '') { lines.push(after.text); }
  var txt = '';
  for (i = 0; i < lines.length; i++) {
    var s = bhyInline(lines[i]).replace(/[\r\n]+$/g, '');
    if (i > 0) { txt += '\v'; }
    txt += s;
  }
  bhyClearCell(doc, cell);
  try {
    var d = cell.Range;
    d.End = d.End - 1;
    d.Text = txt;
    return bhyNorm(bhyCellText(cell)) === bhyNorm(txt);
  } catch (e) { return false; }
}

/* ================= 目标定位 ================= */

/* 选区（Start/End 已排序）；读不到返回 null */
function bhySelectionRange() {
  var sel = null;
  try { sel = bhyApp().Selection; } catch (e) { return null; }
  var s = -1, e = -1;
  try { s = sel.Range.Start; e = sel.Range.End; } catch (err) { return null; }
  if (s < 0 || e < 0) { return null; }
  if (e < s) { var t0 = s; s = e; e = t0; }
  return { s: s, e: e };
}

/* 选区 → 目标 { ok, msg, outer, inner, s, e, nr, nc, baseRow, baseCol } */
function bhyFindTarget(doc) {
  var rg = bhySelectionRange();
  if (!rg) { return { ok: false, msg: '错误：读不到选区，请选中文档里表格中的表格再试。' }; }

  /* doc.Tables 只扫一遍，外层表 / 表中表都从这份快照里挑（大文档里表多，扫两遍明显慢） */
  var list = bhyTables(doc);
  var outer = bhyOutermostIn(list, rg);
  if (!outer) {
    return { ok: false, msg: '请把光标放进表格中的表格（表中表）里，或选中那张表本身后再执行。' };
  }

  var inner = bhyInnerTable(doc, outer, rg, list);
  if (!inner) {
    return { ok: false, msg: '这个位置里没有"表格中的表格"。请选中要处理的那张表中表本身再执行。' };
  }

  var nr = 0, nc = 0;
  try { nr = inner.t.Rows.Count; } catch (e) { nr = 0; }
  try { nc = inner.t.Columns.Count; } catch (e2) { nc = 0; }
  if (nr < 1 || nc < 1) { return { ok: false, msg: '读不到这张表的行列数，已停止（未改动文档）。' }; }

  /* 找包住表中表的外层格：走 Cell(行,列)（不会混进内层格子）
     先按最右列定行、再在行内找列，大表格下只需 rows+cols 次调用 */
  var cell = null, foundRow = 0, foundCol = 0;
  var oRows = 0, oCols = 0;
  try { oRows = outer.t.Rows.Count; } catch (e3) { oRows = 0; }
  try { oCols = outer.t.Columns.Count; } catch (e4) { oCols = 0; }
  var bestLen = -1;
  var innerLen = inner.e - inner.s;

  if (oRows > 0 && oCols > 0) {
    var hitRow = 0;
    for (var r0 = 1; r0 <= oRows; r0++) {
      var rp = null;
      try { rp = bhyPos(outer.t.Cell(r0, oCols)); } catch (e5) { rp = null; }
      if (rp && rp.e >= inner.s) { hitRow = r0; break; }
    }
    if (hitRow > 0) {
      for (var c0 = 1; c0 <= oCols; c0++) {
        var x0 = null;
        try { x0 = outer.t.Cell(hitRow, c0); } catch (e6) { x0 = null; }
        if (!x0) { continue; }
        var xp0 = bhyPos(x0);
        if (!xp0 || !(xp0.e > xp0.s)) { continue; }
        if (!(xp0.s <= inner.s && xp0.e >= inner.e)) { continue; }
        var ln0 = xp0.e - xp0.s;
        if (bestLen < 0 || ln0 < bestLen) { cell = x0; bestLen = ln0; foundRow = hitRow; foundCol = c0; }
      }
    }
  }

  if (!cell) {                                      // 兜底：整表扫一遍（结构不规则时才会走到）
    for (var r1 = 1; r1 <= oRows && oCols > 0; r1++) {
      for (var c1 = 1; c1 <= oCols; c1++) {
        var x = null;
        try { x = outer.t.Cell(r1, c1); } catch (e7) { x = null; }
        if (!x) { continue; }
        var xp = bhyPos(x);
        if (!xp || !(xp.e > xp.s)) { continue; }
        if (!(xp.s <= inner.s && xp.e >= inner.e)) { continue; }
        var ln = xp.e - xp.s;
        if (bestLen < 0 || ln < bestLen) { cell = x; bestLen = ln; foundRow = r1; foundCol = c1; }
        if (bestLen === innerLen) { break; }
      }
      if (cell && bestLen === innerLen) { break; }
    }
  }

  if (!cell) {                                      // 最后兜底：按 Range.Cells 扫（行列数读不到时）
    var cells = bhyScanCells(outer.t.Range);
    for (var i = 0; i < cells.length; i++) {
      var cp = bhyPos(cells[i]);
      if (!cp || !(cp.e > cp.s)) { continue; }
      if (!(cp.s <= inner.s && cp.e >= inner.e)) { continue; }
      var ln2 = cp.e - cp.s;
      if (bestLen < 0 || ln2 < bestLen) { cell = cells[i]; bestLen = ln2; }
    }
  }
  if (!cell) { return { ok: false, msg: '定位不到这张表所在的外层单元格，已停止（未改动文档）。' }; }

  var baseRow = bhyRowIndex(cell);
  var baseCol = bhyColIndex(cell);
  if (baseRow <= 0) { baseRow = foundRow; }
  if (baseCol <= 0) { baseCol = foundCol; }
  if (baseRow <= 0) { return { ok: false, msg: '定位不到这张表所在的行，已停止（未改动文档）。' }; }
  if (baseCol <= 0) { baseCol = 1; }

  return { ok: true, msg: '', outer: outer.t, inner: inner.t, s: inner.s, e: inner.e,
           nr: nr, nc: nc, baseRow: baseRow, baseCol: baseCol };
}

/* 读表内容 → grid[行][列]：首选 Table.Cell(r,c)，取不到再扫 Range.Cells
 * 合并格会被多个行列位取到，按 Range.Start 去重（只留第一处），避免内容重复 */
function bhyReadGrid(doc, tbl, nr, nc) {
  var grid = [], r, c, got = 0;
  var seen = {};
  for (r = 0; r < nr; r++) {
    var row = [];
    for (c = 0; c < nc; c++) {
      var cc = null;
      try { cc = tbl.Cell(r + 1, c + 1); } catch (e) { cc = null; }
      var cs0 = -1;
      if (cc) { try { cs0 = cc.Range.Start; } catch (e0) { cs0 = -1; } }
      if (cc && !(cs0 > 0 && seen[cs0])) {
        if (cs0 > 0) { seen[cs0] = 1; }
        row.push(bhyGrabCell(doc, cc));
        got++;
      } else {
        row.push({ fmt: null, text: '', style: null, empty: true, pics: 0, xml: null });
      }
    }
    grid.push(row);
  }
  if (got === 0) {                                  // Cell(r,c) 全取不到：按文档顺序铺
    var list = bhyScanCells(tbl.Range);
    for (r = 0; r < nr; r++) {
      for (c = 0; c < nc; c++) {
        var k = r * nc + c;
        grid[r][c] = (k < list.length) ? bhyGrabCell(doc, list[k]) : { fmt: null, text: '', style: null, empty: true };
      }
    }
  }
  return grid;
}

/* ================= 拆解这一张表中表 ================= */
function bhyExplode(doc, tg, task) {
  var out = { ok: false, msg: '', warn: '', rows: 0, cols: 0 };
  var nr = tg.nr, nc = tg.nc;
  var baseRow = tg.baseRow, baseCol = tg.baseCol;
  out.rows = nr;
  out.cols = nc;

  /* ① 行列数已知；把每一格的内容与格式抓成快照（xml 是字符串，删表也不受影响） */
  if (task) { task.stage('正在读取表中表的内容…'); }
  var grid = bhyReadGrid(doc, tg.inner, nr, nc);

  var outer = tg.outer;
  var cell = null;
  try { cell = outer.Cell(baseRow, baseCol); } catch (e) { cell = null; }
  if (!cell) { out.msg = '定位不到表中表所在的外层单元格。'; return out; }

  /* 单元格里这张表前后的文字（一起搬，格内其他内容不受影响） */
  var cs = -1, ce = -1;
  try { cs = cell.Range.Start; ce = cell.Range.End; } catch (e2) { out.msg = '读不到单元格位置。'; return out; }
  var anchor = cs;                                   // 后面按这个位置重新找外层表
  if (!(ce > cs)) { ce = cs + bhyBodyLen(bhyCellText(cell)); }
  var rb = bhyTrimMarks(doc, cs, tg.s, 'end');
  var ra = bhyTrimMarks(doc, tg.e, ce, 'both');
  var before = bhyGrab(doc, rb.s, rb.e);
  var after = bhyGrab(doc, ra.s, ra.e);
  var cellStyle = bhyCellStyle(cell);
  before.style = cellStyle;
  after.style = cellStyle;
  var hasBefore = bhyNorm(before.text) !== '';
  var hasAfter = bhyNorm(after.text) !== '';

  /* 有图片却拿不到 Flat OPC 快照 → 图片注定搬不过去，宁可不动文档（不能留个 "/"） */
  var picWant = 0, xmlCells = 0, picCells = 0, i0, j0;
  for (i0 = 0; i0 < nr; i0++) {
    for (j0 = 0; j0 < nc; j0++) {
      var g0 = grid[i0] && grid[i0][j0] ? grid[i0][j0] : null;
      if (!g0) { continue; }
      if ((g0.pics || 0) > 0) { picCells++; picWant += g0.pics; }
      if (g0.xml) { xmlCells++; }
    }
  }
  if (picCells > 0 && xmlCells === 0) {
    out.msg = '这张表里有 ' + picWant + ' 张图片，当前 WPS 不支持在不使用剪贴板的情况下搬运图片' +
      '（剪贴板会让 WPS 卡死），已停止，文档未改动。';
    return out;
  }

  /* ② 删掉原来那张表中表（内容已经在 grid 里，删了也不会丢） */
  if (task) { task.stage('正在删除原来的表中表…'); }
  var delOK = false;
  try { tg.inner.Delete(); delOK = true; } catch (e3) { delOK = false; }
  if (!delOK) {
    try { doc.Range(tg.s, tg.e).Delete(); delOK = true; } catch (e4) { delOK = false; }
  }
  if (!delOK) { out.msg = '原来的表中表没能删掉，已停止（文档未改动）。'; return out; }

  /* 外层表按位置定位（下标会变）；缓存对象减少全表扫描，失效或取不到格子才重找 */
  var outerCache = null;
  function bhyDropOuter() { outerCache = null; }
  function outerNow() {
    if (outerCache) {
      try {
        var n = outerCache.Rows.Count;
        if (typeof n === 'number' && n > 0) { return outerCache; }
      } catch (ec) { outerCache = null; }
    }
    var o = bhyOutermost(doc, { s: anchor, e: anchor });
    outerCache = o ? o.t : null;
    return outerCache;
  }

  /* ③ 把这个格子拆成 同 行×列 的区域 */
  var t1 = outerNow();
  if (!t1) { out.msg = '删除后找不到外层表格。'; return out; }
  var c2 = null;
  try { c2 = t1.Cell(baseRow, baseCol); } catch (e5) { c2 = null; }
  if (!c2) { out.msg = '删除后定位不到单元格。'; return out; }
  bhyClearCell(doc, c2);

  var totalRows = (hasBefore ? 1 : 0) + nr + (hasAfter ? 1 : 0);
  var rowsBefore = 0;
  try { rowsBefore = t1.Rows.Count; } catch (e6) { rowsBefore = 0; }
  if (totalRows > 1) {
    var c3 = null;
    try { c3 = t1.Cell(baseRow, baseCol); } catch (e7) { c3 = null; }
    if (!c3) { out.msg = '拆分前定位不到单元格。'; return out; }
    var threw = false;
    try { c3.Split(totalRows, 1); } catch (e8) { threw = true; }
    var rowsAfter = rowsBefore;
    var t2 = outerNow();
    if (t2) { try { rowsAfter = t2.Rows.Count; } catch (e9) { rowsAfter = rowsBefore; } }
    if (threw || rowsAfter < rowsBefore + totalRows - 1) {
      var t3 = outerNow();
      if (t3) { bhyRestoreAsText(doc, t3, baseRow, baseCol, before, grid, after); }
      out.msg = '第 ' + baseRow + ' 行的单元格没能拆开（可能是合并单元格），内容已按文字还原。';
      return out;
    }
  }

  /* 每行横向拆成 nc 列 */
  var firstRow = baseRow + (hasBefore ? 1 : 0);
  var colFail = 0;
  if (nc > 1) {
    if (task) { task.stage('正在拆分成 ' + nr + ' 行 × ' + nc + ' 列…'); }
    for (var i = 0; i < nr; i++) {
      var tb = outerNow();
      if (!tb) { colFail++; continue; }
      var tc = null;
      try { tc = tb.Cell(firstRow + i, baseCol); } catch (e10) { tc = null; }
      if (!tc) { colFail++; continue; }
      var okSplit = true;
      try { tc.Split(1, nc); } catch (e11) { okSplit = false; }
      if (okSplit) {
        var t4 = outerNow();
        var chk = null;
        if (t4) { try { chk = t4.Cell(firstRow + i, baseCol + nc - 1); } catch (e12) { chk = null; } }
        if (!chk) { okSplit = false; }
      }
      if (!okSplit) { colFail++; }
    }
  }

  var writeFail = 0;
  function cellOf(rr, cc) {
    for (var attempt = 0; attempt < 2; attempt++) {
      var tb2 = outerNow();
      if (!tb2) { return null; }
      var x = null;
      try { x = tb2.Cell(rr, cc); } catch (e) { x = null; }
      if (!x) { bhyDropOuter(); continue; }          // 取不到就说明缓存可能失效，重找一次
      var rIdx = bhyRowIndex(x), cIdx = bhyColIndex(x);
      if (rIdx > 0 && rIdx !== rr) { return null; }  // 取到的是合并/错位的格，不能写
      if (cIdx > 0 && cIdx < baseCol) { return null; }
      return x;
    }
    return null;
  }
  function fillRow(rr, pieces) {
    if (!pieces || !pieces.length) { return true; }
    if (pieces.length === 1) {
      var c1 = cellOf(rr, baseCol);
      if (!c1 || !bhyWriteCell(doc, c1, pieces[0])) { writeFail++; return false; }
      return true;
    }
    var got = [], j;
    for (j = 0; j < pieces.length; j++) { got.push(cellOf(rr, baseCol + j)); }
    var allOk = true;
    for (j = 0; j < got.length; j++) { if (!got[j]) { allOk = false; } }
    if (!allOk) {                                    // 列没拆开：整行并进一格，内容不丢
      var texts = [];
      for (j = 0; j < pieces.length; j++) { texts.push(pieces[j] ? pieces[j].text : ''); }
      var joined = { fmt: null, text: texts.join('\t'), style: pieces[0] ? pieces[0].style : null };
      var c0 = cellOf(rr, baseCol);
      if (!c0 || !bhyWriteCell(doc, c0, joined)) { writeFail++; return false; }
      return true;
    }
    for (j = 0; j < pieces.length; j++) {
      if (!bhyWriteCell(doc, got[j], pieces[j])) { writeFail++; }
    }
    return true;
  }

  /* ④ 按原格式逐格写回：InsertXML(Flat OPC) → FormattedText → 纯文本 */
  if (hasBefore) { fillRow(baseRow, [before]); }
  if (task) { task.total(nr); }
  for (var k = 0; k < nr; k++) {
    fillRow(firstRow + k, grid[k]);
    if (task) { task.progress(k + 1, nr, '第 ' + (k + 1) + ' / ' + nr + ' 行'); }
  }
  if (hasAfter) { fillRow(firstRow + nr, [after]); }

  /* 图片核对：只有一张都没搬过来才报警（部分差异多来自合并/拆列失败的计数偏差） */
  var picsWant = 0, picsGot = 0;
  for (var pr = 0; pr < nr; pr++) {
    for (var pc = 0; pc < nc; pc++) {
      var gp = grid[pr] && grid[pr][pc] ? grid[pr][pc].pics || 0 : 0;
      if (gp <= 0) { continue; }
      picsWant += gp;
      picsGot += bhyPicCount(cellOf(firstRow + pr, baseCol + pc));
    }
  }

  var problems = [];
  if (colFail) { problems.push('有 ' + colFail + ' 行没能拆成 ' + nc + ' 列，内容已并进一格'); }
  if (writeFail) { problems.push('有 ' + writeFail + ' 格内容未按原格式写入，可能退回纯文本'); }
  if (picsWant > 0 && picsGot === 0) {
    problems.push('原有 ' + picsWant + ' 张图片没能搬过来，请核对');
  }
  if (problems.length) { out.warn = problems.join('；'); }
  out.ok = true;
  return out;
}

/* ================= 入口 ================= */
/* 入口：前置校验不弹窗，结果通过 task 回报给面板状态条 */
function bhyRun(task) {
  var doc = bhyDoc();
  if (!doc) { task.error('错误：请先打开一个文档！'); return { ok: false, msg: '请先打开一个文档！', warn: '', rows: 0, cols: 0 }; }

  var tg = bhyFindTarget(doc);
  if (!tg.ok) { task.error(tg.msg); return { ok: false, msg: tg.msg, warn: '', rows: 0, cols: 0 }; }

  var app = bhyApp(), rec = null;
  var res = { ok: false, msg: '', warn: '', rows: 0, cols: 0 };
  try {
    try { rec = app.UndoRecord; rec.StartCustomRecord('表格合一'); } catch (e2) { rec = null; }
    res = bhyExplode(doc, tg, task);
    if (!res.ok) { task.warn(res.msg || '未能拆解这张表中表，文档未改动。'); }
    else if (res.warn) { task.warn(res.warn); }
    else { task.done('已把这张 ' + res.rows + ' 行 × ' + res.cols + ' 列的表中表并入外层表格。'); }
  } catch (err) {
    res = { ok: false, msg: '处理失败：' + bhyErr(err), warn: '', rows: 0, cols: 0 };
    task.error(res.msg);
  } finally {
    try { if (rec) { rec.EndCustomRecord(); } } catch (e3) {}
  }
  return res;
}

return { run: bhyRun };
})();
