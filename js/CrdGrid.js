/**
 * 标书工具箱 - 插入多行多列空白（crd = 插入空白行列）
 * ------------------------------------------------------------
 * 逐行移植收费版「标书宏」tubiaochuli_crdcrg_crdcrg.js 的核心算法。
 *
 * 与旧实现的本质区别：
 *   旧：sel.Range.Tables.Add(...) —— 在光标处插入一张【独立的小表】（表中表），
 *       边框、列宽、底纹都是新表自己的，和外层表格对不上（截图反馈的"表格不一样"）。
 *   新（收费版）：把光标所在的那个单元格用 Cell.Split 拆成 行数×行数 个格子，
 *       【和原表格融为一体】，原格后半段文字搬到最下格，穿行底纹刷在插入的行上。
 *
 * ★ WPS 实测铁律（2026-09-10，来自收费版，别改回去）
 *   1) Table.Rows.Item(i) 返回 null（Row 过不了 JS 桥）→ 取格子只用 Table.Cell(行,列)，
 *      删行用 cell.Range.Rows.Delete()；Rows.Count / Columns.Count 正常。
 *   2) Cell.Range.End 不含单元格标记 \a → 别写死 End-2，按 Range.Text 剥尾部算长度。
 *   3) 结构一变（Split/Merge/Add/Delete）旧的 Table/Cell 引用即失效 → crdLiveTable() 现场重取。
 *   4) 写入会静默出错：FormattedText 赋值会把内容插两遍且不报错 → 必须按内容一字不差校验，
 *      不匹配就擦掉换下一条路；永远"先写目标、成功后再删原处"。
 *   5) 合并格判定：下一行同列取不到 Cell → 本格纵向跨行（这种格 Split 静默无效）。
 *
 * ES5，独立作用域，不污染全局。
 */
var CRD = (function () {

  function crdApp() { return Utils.getApplication(); }
  function crdDoc() { return Utils.getDoc(); }
  function crdErr(e) {
    if (!e) { return '未知错误'; }
    var m = '';
    try { m = e.message || e.description || ''; } catch (er) { m = ''; }
    if (!m) { m = String(e); }
    m = String(m).replace(/\s+/g, ' ');
    if (m.length > 90) { m = m.slice(0, 90) + '…'; }
    return m;
  }
  function report(kind, msg) {
    var t = kind === 'error' ? 'err' : (kind === 'warn' ? 'warn' : 'ok');
    try { UI.status(msg, t); } catch (e) {}
  }

  /* ================= 文本工具 ================= */
  function crdBodyLen(txt) {
    var s = String(txt == null ? '' : txt);
    var ln = s.length;
    while (ln > 0 && /[\u0007\r\n\v\f]/.test(s.charAt(ln - 1))) { ln--; }
    return ln;
  }
  function crdNorm(t) { return String(t == null ? '' : t).replace(/[\r\n\v\f\u0007]/g, ''); }
  function crdCellText(cell) { try { return String(cell.Range.Text == null ? '' : cell.Range.Text); } catch (e) { return ''; } }
  function crdCellEmpty(cell) { return crdBodyLen(crdCellText(cell)) === 0; }
  function crdRowIndexOf(cell) { try { var r = cell.RowIndex; return (typeof r === 'number' && r > 0) ? r : -1; } catch (e) { return -1; } }
  function crdColIndexOf(cell) { try { var c = cell.ColumnIndex; return (typeof c === 'number' && c > 0) ? c : -1; } catch (e) { return -1; } }

  /* ================= 表格 / 格子定位 ================= */
  function crdGetCell(tbl, r, c) {
    if (!tbl) { return null; }
    try { var cc = tbl.Cell(r, c); if (cc) { return cc; } } catch (e) {}
    return null;
  }
  function crdScanTableCells(tbl) {
    var out = [];
    if (!tbl) { return out; }
    var cells = null;
    try { cells = tbl.Range.Cells; } catch (e) { return out; }
    var n = 0;
    try { n = cells.Count; } catch (e) { n = 0; }
    for (var i = 1; i <= n; i++) {
      var c = null;
      try { c = cells.Item(i); } catch (e) { continue; }
      if (c) { out.push(c); }
    }
    return out;
  }
  function crdCellAt(tbl, rowIdx, colIdx, hintStart) {
    var c1 = crdGetCell(tbl, rowIdx, colIdx);
    if (c1) { return c1; }
    var all = crdScanTableCells(tbl), i;
    for (i = 0; i < all.length; i++) {
      if (crdRowIndexOf(all[i]) === rowIdx && crdColIndexOf(all[i]) === colIdx) { return all[i]; }
    }
    var best = null, bestD = -1;
    for (i = 0; i < all.length; i++) {
      if (crdRowIndexOf(all[i]) !== rowIdx) { continue; }
      var s = -1;
      try { s = all[i].Range.Start; } catch (e) { s = -1; }
      if (s < 0) { continue; }
      var d = Math.abs(s - hintStart);
      if (bestD < 0 || d < bestD) { bestD = d; best = all[i]; }
    }
    return best;
  }
  function crdLiveTable(doc, sel, tblIdx) {
    var t = null;
    try { t = sel.Range.Tables.Item(1); if (t) { return t; } } catch (e) {}
    try { t = sel.Tables.Item(1); if (t) { return t; } } catch (e) {}
    if (tblIdx > 0) { try { t = doc.Tables.Item(tblIdx); if (t) { return t; } } catch (e) {} }
    var n = 0;
    try { n = doc.Tables.Count; } catch (e) { n = 0; }
    if (n === 1) { try { return doc.Tables.Item(1); } catch (e) {} }
    return null;
  }
  function crdTableIndex(doc, tbl) {
    var n = 0;
    try { n = doc.Tables.Count; } catch (e) { n = 0; }
    var start = -1;
    try { start = tbl.Range.Start; } catch (e) { start = -1; }
    if (start >= 0) {
      for (var i = 1; i <= n; i++) {
        var s = -1;
        try { s = doc.Tables.Item(i).Range.Start; } catch (e) { continue; }
        if (s === start) { return i; }
      }
    }
    if (n === 1) { return 1; }
    return -1;
  }
  function crdTopLeftCell(sel) {
    var cells = null;
    try { cells = sel.Range.Cells; } catch (e) { return null; }
    var n = 0;
    try { n = cells.Count; } catch (e) { n = 0; }
    if (n <= 0) { return null; }
    var best = null, bestR = 0, bestC = 0;
    for (var i = 1; i <= n; i++) {
      var c = null;
      try { c = cells.Item(i); } catch (e) { continue; }
      var r = crdRowIndexOf(c), col = crdColIndexOf(c);
      if (r <= 0) { continue; }
      if (!best || r < bestR || (r === bestR && col < bestC)) { best = c; bestR = r; bestC = col; }
    }
    return best;
  }
  function crdIsInTable(sel) {
    try { if (sel.Information(12)) { return true; } } catch (e) {} // wdWithInTable = 12
    return !!crdTopLeftCell(sel);
  }
  function crdIsMergedCell(tbl, cell) {
    var r = crdRowIndexOf(cell), c = crdColIndexOf(cell);
    if (r <= 0 || c <= 0) { return false; }
    var total = 0;
    try { total = tbl.Rows.Count; } catch (e) { return false; }
    if (r >= total) { return false; }
    var below = crdGetCell(tbl, r + 1, c);
    if (!below) { return true; }
    try { if (below.Range.Start === cell.Range.Start) { return true; } } catch (e) {}
    return false;
  }

  function crdParseInt(v, min, max) {
    var s = String(v == null ? '' : v).replace(/^\s+|\s+$/g, '');
    if (s === '') { return 1; }
    var n = parseInt(s, 10);
    if (isNaN(n) || n < min || n > max) { return -1; }
    return n;
  }
  /* hex → WPS 颜色值（BGR），复用项目换算（与收费版 nHexToColor 一致），非法返回 -1 */
  function crdHexToColor(hex) {
    var v = Utils.hexToWpsColor(hex);
    return v ? v : -1;
  }
  /* 底纹 + 居中（只作用在传进来的格子上） */
  function crdStyleCell(cell, fill) {
    var ok = true;
    try { cell.VerticalAlignment = 1; } catch (e) { ok = false; }                  // 垂直居中
    try { cell.Range.ParagraphFormat.Alignment = 1; } catch (e) { ok = false; }     // 水平居中
    var shd = null;
    try { shd = cell.Shading; } catch (e) { shd = null; }
    if (shd) {
      try {
        if (fill === -16777216) {
          shd.BackgroundPatternColor = -16777216;
          try { shd.BackgroundPatternColorIndex = 0; } catch (e) {}
        } else {
          shd.BackgroundPatternColor = fill;   // 上色时绝不设 Index（设了会覆盖颜色）
        }
      } catch (e) { ok = false; }
    }
    return ok;
  }
  function crdCleanCell(doc, cell) {
    var s = -1;
    try { s = cell.Range.Start; } catch (e) { return; }
    var ln = crdBodyLen(crdCellText(cell));
    if (s >= 0 && ln > 0) { try { doc.Range(s, s + ln).Delete(); } catch (e) {} }
  }
  var crdLastWriteLog = [];
  /* ★ 只往空格子写：逐条试，每条按内容一字不差比对。
     去掉收费版的 Paste 两条策略 —— 实测剪贴板会把 WPS 卡死，用 FormattedText/Text 已够。 */
  function crdFillCell(doc, cell, fmt, text) {
    if (!cell) { crdLastWriteLog.push('无目标格'); return false; }
    if (!crdCellEmpty(cell)) { crdLastWriteLog.push('目标格非空，已拒绝覆盖'); return false; }
    var want = crdNorm(text);
    function attempt(name, fn) {
      try {
        crdCleanCell(doc, cell);
        fn();
        var got = crdNorm(crdCellText(cell));
        if (got === want) { crdLastWriteLog.push(name + '=成功'); return true; }
        crdLastWriteLog.push(name + '=内容不符(' + JSON.stringify(got.slice(0, 24)) + ')');
      } catch (e) { crdLastWriteLog.push(name + '=✗' + crdErr(e)); }
      try { crdCleanCell(doc, cell); } catch (e2) {}
      return false;
    }
    var s = -1;
    try { s = cell.Range.Start; } catch (e) { s = -1; }
    var dst = null;
    if (s >= 0) { try { dst = doc.Range(s, s); } catch (e) { dst = null; } }

    if (fmt && dst && attempt('零点Range.FormattedText', function () { dst.FormattedText = fmt; })) { return true; }
    if (fmt && attempt('cell.Range.FormattedText', function () { cell.Range.FormattedText = fmt; })) { return true; }
    if (fmt && attempt('cell.Range.InsertBefore(带格式)', function () { cell.Range.InsertBefore(fmt); })) { return true; }
    if (dst && attempt('零点Range.Text', function () { dst.Text = text; })) { return true; }
    if (dst && attempt('零点Range.InsertAfter(文本)', function () { dst.InsertAfter(text); })) { return true; }
    if (attempt('cell.Range.InsertBefore(文本)', function () { cell.Range.InsertBefore(text); })) { return true; }
    if (attempt('cell.Range.Text', function () { cell.Range.Text = text; })) { return true; }
    crdCleanCell(doc, cell);
    crdLastWriteLog.push('全部策略都不匹配内容');
    return false;
  }
  /* 把空白格横向拆成 spCols 列 */
  function crdSplitCols(doc, sel, tblIdx, rowIdx, cell, spCols, fail) {
    fail.deleted = false;
    if (!cell || !crdCellEmpty(cell)) { fail.msg = '目标格不是空白格，已跳过（避免误拆）'; return false; }
    try { cell.Split(1, spCols); return true; } catch (e) { fail.msg = 'Split(1,' + spCols + ') → ' + crdErr(e); }

    var colIdx = crdColIndexOf(cell);
    if (colIdx <= 0) { colIdx = 1; }
    var rowsBefore = 0;
    try { rowsBefore = crdLiveTable(doc, sel, tblIdx).Rows.Count; } catch (e0) { rowsBefore = 0; }
    try {
      cell.Split(2, spCols);
      var t2 = crdLiveTable(doc, sel, tblIdx);
      var rowsAfter = 0;
      try { rowsAfter = t2.Rows.Count; } catch (e1) { rowsAfter = 0; }
      if (rowsBefore > 0 && rowsAfter !== rowsBefore + 1) {
        fail.msg += '；退回方案行数不符（' + rowsBefore + '→' + rowsAfter + '），未删行';
        return false;
      }
      var c2 = crdGetCell(t2, rowIdx + 1, colIdx);
      if (!c2) { fail.msg += '；退回方案的行没能定位，未删行'; return false; }
      if (crdRowIndexOf(c2) !== rowIdx + 1) { fail.msg += '；退回方案行号不符，未删行'; return false; }
      c2.Range.Rows.Delete();
      fail.deleted = true;
      return true;
    } catch (e3) { fail.msg += '；Split(2,' + spCols + ') → ' + crdErr(e3); return false; }
  }

  /* ================= 主路：在单元格内平铺（融为一体） ================= */
  function crdSplitInCell(doc, sel, cell, spRows, spCols, shdColor, useShd) {
    var out = { splitNoop: false, firstErr: '', splitFail: 0, moveFail: 0, styleFail: 0 };
    var tbl0 = null;
    try { tbl0 = cell.Range.Tables.Item(1); } catch (e) { tbl0 = null; }
    if (!tbl0) { throw new Error('无法定位单元格所在的表格'); }
    var tblIdx = crdTableIndex(doc, tbl0);
    var baseRow = crdRowIndexOf(cell), baseCol = crdColIndexOf(cell);
    if (baseRow <= 0) { throw new Error('无法定位光标所在单元格的行号'); }
    if (baseCol <= 0) { baseCol = 1; }

    var rowsBefore = 0;
    try { rowsBefore = tbl0.Rows.Count; } catch (e) { rowsBefore = 0; }

    var cStart = 0;
    try { cStart = cell.Range.Start; } catch (e) { cStart = 0; }
    var contentEnd = cStart + crdBodyLen(crdCellText(cell));
    var curPos = cStart;
    try { curPos = sel.Range.Start; } catch (e) { curPos = cStart; }
    if (curPos < cStart) { curPos = cStart; }
    if (curPos > contentEnd) { curPos = contentEnd; }

    var needBefore = curPos > cStart;
    var needAfter = curPos < contentEnd;
    var tailFmt = null, tailText = '';

    // 只"读"后半段，先不删 —— 等成功写进下面那格再删，写不进去就一个字都不动
    if (needAfter) {
      var tail = null;
      try { tail = doc.Range(curPos, contentEnd); } catch (e) { tail = null; }
      if (!tail) { throw new Error('无法读取光标之后的文字'); }
      try { tailText = tail.Text || ''; } catch (e) { tailText = ''; }
      try { tailFmt = tail.FormattedText; } catch (e) { tailFmt = null; }
    }

    var totalRows = (needBefore ? 1 : 0) + spRows + (needAfter ? 1 : 0);
    var blockStart = baseRow + (needBefore ? 1 : 0);
    var afterRow = blockStart + spRows;
    if (totalRows <= 1 && spCols <= 1) { out.noInsert = true; return out; }
    if (totalRows > 1) {
      try { cell.Split(totalRows, 1); }
      catch (e) { throw new Error('在单元格内纵向拆分失败：' + crdErr(e)); }
    }

    // 校验纵向拆分真的生效了（合并格上 WPS 会静默无效）
    var rowsAfter = 0;
    try { rowsAfter = crdLiveTable(doc, sel, tblIdx).Rows.Count; } catch (e) { rowsAfter = rowsBefore; }
    if (totalRows > 1 && rowsAfter < rowsBefore + (totalRows - 1)) {
      out.splitNoop = true;
      return out;
    }

    // ① 先把后半段写进"后半格"
    var tailMoved = false;
    if (needAfter) {
      crdLastWriteLog = [];
      var t2 = crdLiveTable(doc, sel, tblIdx);
      var afterCell = crdCellAt(t2, afterRow, baseCol, curPos + crdBodyLen(tailText));
      if (!afterCell) {
        out.moveFail++;
        if (!out.firstErr) { out.firstErr = '第 ' + afterRow + ' 行找不到后半格'; }
      } else if (!crdFillCell(doc, afterCell, tailFmt, tailText)) {
        out.moveFail++;
        if (!out.firstErr) { out.firstErr = '后半格写入失败（' + crdLastWriteLog.join(' / ') + '）'; }
      } else { tailMoved = true; }
    }

    // ② 写成功了，才把原处那段删掉（相对位置算，避免偏差）
    if (tailMoved) {
      var bc = crdCellAt(crdLiveTable(doc, sel, tblIdx), baseRow, baseCol, cStart);
      var bs = -1, bl = 0;
      if (bc) {
        try { bs = bc.Range.Start; } catch (e) { bs = -1; }
        bl = crdBodyLen(crdCellText(bc));
      }
      var delOK = false;
      if (bs >= 0 && bl > (curPos - cStart)) {
        try { doc.Range(bs + (curPos - cStart), bs + bl).Delete(); delOK = true; } catch (e) { delOK = false; }
      }
      if (!delOK) {
        out.moveFail++;
        if (!out.firstErr) { out.firstErr = '已复制到下方，但上面那份没删掉，请手动删'; }
      }
    }

    // ③ 逐行处理：先横向拆列，紧接着给这一行上底纹（此时行号最可靠）
    //   穿行底纹 = 插入的第 2、4、6… 行上色，第 1 行留白。
    for (var i2 = 0; i2 < spRows; i2++) {
      var rowNow = blockStart + i2;
      var t1 = crdLiveTable(doc, sel, tblIdx);
      var tc = crdCellAt(t1, rowNow, baseCol, curPos);
      if (!tc) {
        out.splitFail++;
        if (!out.firstErr) { out.firstErr = '第 ' + rowNow + ' 行找不到空白格'; }
        continue;
      }
      if (spCols > 1) {
        var fi = { msg: '', deleted: false };
        if (!crdSplitCols(doc, sel, tblIdx, rowNow, tc, spCols, fi)) {
          out.splitFail++;
          if (!out.firstErr) { out.firstErr = '第 ' + rowNow + ' 行：' + fi.msg; }
        }
      }
      crdShadeRow(doc, sel, tblIdx, rowNow, baseCol, spCols, spRows, i2, useShd, shdColor, out);
    }

    return out;
  }

  /* 给插入的第 k 行（0 起）上底纹 + 居中：第 2、4、6… 行上色，其余行清空底纹
   * 只动空白格；纵向合并的相邻原有格、有文字的格一律不动 */
  function crdShadeRow(doc, sel, tblIdx, row, baseCol, spCols, spRows, k, useShd, shdColor, out) {
    var t = crdLiveTable(doc, sel, tblIdx);
    if (!t) { return; }
    var fill = -16777216;                                   // wdColorAutomatic = 清空底纹
    if (useShd && spRows >= 2 && (k % 2 === 1)) { fill = shdColor; }
    for (var dc = 0; dc < spCols; dc++) {
      var cc = crdGetCell(t, row, baseCol + dc);
      if (!cc) { continue; }
      if (crdRowIndexOf(cc) !== row) { continue; }            // 纵向合并的相邻原有格 → 绝不动
      if (!crdCellEmpty(cc)) { continue; }                    // 有文字的格 → 绝不动
      if (!crdStyleCell(cc, fill)) { out.styleFail++; }
    }
  }

  /* ================= 入口 ================= */
  function insert(opts) {
    opts = opts || {};
    var doc = crdDoc();
    if (!doc) { report('error', '错误：请先打开一个文档！'); return false; }

    var spRows = crdParseInt(opts.rows, 1, 30);
    if (spRows < 0) { report('warn', '插入行数需为 1~30 的整数。'); return false; }
    var spCols = crdParseInt(opts.cols, 1, 12);
    if (spCols < 0) { report('warn', '插入列数需为 1~12 的整数。'); return false; }

    var useShd = !!opts.shade;
    var shdColor = -16777216;   // wdColorAutomatic
    if (useShd && spRows >= 2) {
      var ch = crdHexToColor(opts.shadeColor);
      if (ch < 0) { report('warn', '底纹颜色格式无效，请使用 #RRGGBB（如 #5B9BD5）。'); return false; }
      shdColor = ch;
    }

    var sel = null;
    try { sel = crdApp().Selection; } catch (e) { sel = null; }
    if (!sel) { report('error', '错误：读不到光标，请把光标放到要插入的表格单元格内再试。'); return false; }

    var rec = null;
    try { rec = crdApp().UndoRecord; rec.StartCustomRecord('插入多行多列空白'); } catch (e) { rec = null; }
    function endRec() { if (rec) { try { rec.EndCustomRecord(); } catch (e) {} } }

    var pos = -1;
    try { pos = sel.Range.Start; } catch (e) { pos = -1; }
    if (pos < 0) { endRec(); report('error', '错误：读不到光标位置，请把光标放到要插入的地方再试。'); return false; }

    var inCell = null;
    try { inCell = crdIsInTable(sel) ? crdTopLeftCell(sel) : null; } catch (e) { inCell = null; }
    var outer = null;
    if (inCell) { try { outer = inCell.Range.Tables.Item(1); } catch (e) { outer = null; } }
    if (!outer && inCell) { try { if (doc.Tables.Count === 1) { outer = doc.Tables.Item(1); } } catch (e) {} }

    var res = null;
    try {
      if (inCell) {
        var merged = false;
        try { merged = crdIsMergedCell(outer, inCell); } catch (e) { merged = false; }
        if (merged) {
          endRec();
          report('error', '光标所在合并单元格中，暂不支持在它内部插入空白行列。');
          return false;
        }
        res = crdSplitInCell(doc, sel, inCell, spRows, spCols, shdColor, useShd);
        if (res.noInsert) {
          endRec();
          report('warn', '当前单元格本身即可作为空白格，插入 1 行 × 1 列无需拆分，文档未改动。');
          return false;
        }
        if (res.splitNoop) {
          endRec();
          report('error', '这个单元格没能拆开（多半也是合并单元格），没有插入任何内容，文档未被改动。');
          return false;
        }
      } else {
        endRec();
        report('error', '光标不在表格单元格内，暂不支持插入空白行列。');
        return false;
      }
    } catch (err) {
      endRec();
      report('error', '插入失败：' + crdErr(err));
      return false;
    }
    endRec();

    var tip = '已在光标处插入 ' + spRows + ' 行 × ' + spCols + ' 列空白';
    var problems = [];
    if (res) {
      if (res.splitFail) { problems.push('有 ' + res.splitFail + ' 行未能横向拆分成 ' + spCols + ' 列' + (res.firstErr ? '（' + res.firstErr + '）' : '')); }
      if (res.moveFail) { problems.push('后半段文字没能移回下方格' + (res.firstErr ? '（' + res.firstErr + '）' : '') + '，原文已完整保留在上方，可撤销重试'); }
      if (res.styleFail) { problems.push('有 ' + res.styleFail + ' 个格子的底纹/对齐未能设上'); }
    }
    if (useShd && spRows < 2) { problems.push('底纹需「插入行数 ≥ 2」才生效，本次未添加'); }

    if (problems.length) { report('warn', tip + '；' + problems.join('；') + '。'); }
    else { report('done', tip); }
    return true;
  }

  return { insert: insert };
})();
