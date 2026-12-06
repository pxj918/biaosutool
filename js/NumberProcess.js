/**
 * 标书工具箱 - 序号处理模块
 * 面板 ui/number.html 调用；全部 ES5 语法。
 *
 * 清除序号算法参照收费版标书宏 ui/xuhaochuli/clearNumbers.js 的实测经验：
 *  - 自动编号（ListFormat）不在 Range.Text 里，正则匹配不到 → 必须先 RemoveNumbers，
 *    回读 ListString 验证，不掉就 ConvertNumbersToText() 转普通文字再删；
 *  - 文本序号用「整篇文本一次读 + JS 定位 + 倒序 Range.Delete()」，不整段替换（丢格式且不生效）；
 *  - 序号正则区分正文/标题两套，带护栏防误删（如 3个方面、1.5倍、12月 不当序号）。
 */
var NumberProcess = {

  /**
   * 取处理范围。选中内容必须做「快照」：Selection.Range 会跟着光标跑，
   * 分片期间用户一点文档就偏了；无有效选区时返回 null，绝不静默按全文处理。
   */
  getRange: function (scope) {
    var doc = Utils.getDoc();
    if (!doc) return null;
    if (scope !== 'sel') { try { return doc.Content; } catch (e) { return null; } }
    var sel = Utils.getSelection();
    if (!sel) return null;
    try {
      var r = sel.Range;
      var t = String(r.Text || '');
      if (!t || t.replace(/[\r\a\u3000\s]/g, '') === '') return null;  // 只有光标 → 视为未选中
      return doc.Range(r.Start, r.End);                                 // 固定范围快照
    } catch (e) { return null; }
  },

  /** 阿拉伯数字 → 中文数字（1-9999，对齐收费版 toChineseNumber） */
  toChineseNum: function (n) {
    n = parseInt(n, 10);
    if (isNaN(n) || n < 1 || n > 9999) return String(n);
    var d = ['零', '一', '二', '三', '四', '五', '六', '七', '八', '九'];
    var u = ['', '十', '百', '千'];
    var s = String(n), out = '', needZero = false;
    for (var i = 0; i < s.length; i++) {
      var v = parseInt(s.charAt(i), 10);
      if (v === 0) { needZero = true; }
      else {
        if (needZero) { out += '零'; needZero = false; }
        out += d[v] + u[s.length - 1 - i];
      }
    }
    if (out.indexOf('一十') === 0) out = out.substring(1); // 十 / 十五，而非 一十
    return out;
  },
  toLetter: function (n) {
    var s = '';
    while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(97 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  },
  /** 段落编号样式：1 / 一、 / a. / ① / A. */
  paraMark: function (style, n) {
    if (style === '2') return NumberProcess.toChineseNum(n) + '、';
    if (style === '3') return NumberProcess.toLetter(n) + '.';
    if (style === '4') return (n >= 1 && n <= 20) ? String.fromCharCode(0x2460 + n - 1) : (n + '.');
    if (style === '5') {
      var s = '';
      while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
      return s + '.';
    }
    return n + '.';
  },

  /* ==================== 序号正则（参照收费版，含护栏） ==================== */
  _initPatterns: function () {
    if (NumberProcess.NUM_PATTERN) return;
    var SEP = '[\\]）)、.． \t\u00a0\u3000]';                 // 编号与正文之间的分隔符（不含 \r）
    var GUARD = '(?!\\d|[.．]\\d)';                            // 编号必须吃干净
    var NUM = '第[\\d一二三四五六七八九十百千万零]+[章节条点]'; // 第1章/第一章
    var MULTI = '\\d+(?:[.．]\\d+)+';                          // 1.1 / 1.1.1
    var DIGIT = '\\d{1,3}';
    var ALNUM = '[0-9a-zA-Z]+';
    var CN = '[一二三四五六七八九十百千万零]+';
    var CIRCLE = '[①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳⑴⑵⑶⑷⑸⑹⑺⑻⑼⑽⑾⑿⒀⒁⒂⒃⒄⒅⒆⒇㈠㈡㈢㈣㈤㈥㈦㈧㈨㈩]';
    var CJK = '(?=[\\u4e00-\\u9fa5])';
    var UNIT = '(?![年月日号季度])';                            // 排除 12月/3季度
    var MEASURE = '(?![倍万亿兆个吨米角元千百%‰])';             // 排除 1.5倍/1.5%
    var ATOM = '(?:\\d{1,3}-\\d{1,3}|\\d{1,3}(?:[.．]\\d{1,3})*|' + CN + '|' + CIRCLE +
      '|[([（]\\d{1,3}(?:\\)|\\]|）))';
    var CHAIN = ATOM + '(?:' + SEP + '+' + ATOM + ')+';
    var END = '(?!' + SEP + '*(?:[0-9]|[一二三四五六七八九十百千万零]))';
    var CHAIN_TAIL = '(?:' + SEP + '+|' + MEASURE + UNIT + CJK + '|' + MEASURE + '(?![0-9A-Za-z\\u4e00-\\u9fa5]))' + END;
    var MULTI_TAIL = '(?:' + SEP + '+|' + MEASURE + CJK + ')';
    var DIGIT_TAIL = '(?:' + SEP + '+|' + UNIT + CJK + ')';

    NumberProcess.NUM_PATTERN = new RegExp(
      '^' + NUM + SEP + '?' +
      '|^[([（]?' + CHAIN + CHAIN_TAIL +
      '|^[([（]?' + MULTI + GUARD + MULTI_TAIL +
      '|^[([（]?' + DIGIT + GUARD + SEP + '+' +
      '|^[([（]?' + ALNUM + GUARD + SEP + '+' +
      '|^[([（]?' + CN + SEP + '+' +
      '|^\\d+-\\d+' + GUARD + SEP + '+' +
      '|^' + DIGIT + '-' + DIGIT + GUARD + UNIT + MULTI_TAIL +
      '|^' + CIRCLE + SEP + '?' +
      '|^（\\d+）[、. \t\u00a0\u3000]'
    );
    NumberProcess.HEADING_NUM_PATTERN = new RegExp(
      '^' + NUM + SEP + '?' +
      '|^[([（]?' + CHAIN + CHAIN_TAIL +
      '|^[([（]?' + MULTI + GUARD + MULTI_TAIL +
      '|^[([（]?' + DIGIT + GUARD + UNIT + DIGIT_TAIL +
      '|^[([（]?' + ALNUM + GUARD + SEP + '+' +
      '|^[([（]?' + CN + SEP + '+' +
      '|^\\d+-\\d+' + GUARD + SEP + '+' +
      '|^' + DIGIT + '-' + DIGIT + GUARD + UNIT + MULTI_TAIL +
      '|^' + CIRCLE + SEP + '?' +
      '|^（\\d+）[、. \t\u00a0\u3000]'
    );
  },

  /** 段落开头序号的字符数；不是序号返回 0 */
  numberPrefixLen: function (text, loose) {
    NumberProcess._initPatterns();
    var t = String(text == null ? '' : text);
    if (!t) return 0;
    var m = (loose ? NumberProcess.HEADING_NUM_PATTERN : NumberProcess.NUM_PATTERN).exec(t);
    return (m && m[0].length > 0) ? m[0].length : 0;
  },

  /* ==================== 自动编号处理（关键修复） ==================== */
  _listStringOf: function (p) {
    try { return String(p.Range.ListFormat.ListString); } catch (e) { return ''; }
  },

  /** 把一段的自动编号变成无。返回 1=已删除 2=已转文字 0=本来没有 -1=失败 */
  _dropParaNumbering: function (p) {
    if (!NumberProcess._listStringOf(p)) return 0;
    try { p.Range.ListFormat.RemoveNumbers(); } catch (e1) {}
    if (!NumberProcess._listStringOf(p)) return 1;
    try { p.Range.ListFormat.ConvertNumbersToText(); } catch (e2) { return -1; }
    return NumberProcess._listStringOf(p) ? -1 : 2;
  },

  /**
   * 是否标题/大纲段落（对齐收费版 numbering.js 的 isHeadingPara）。
   * 注意：p.Style 在 WPS 里是 Style 对象，String(p.Style) 得到 "[object Object]"，
   * 直接用 String 判断永远匹配不到"标题" —— 这正是"清除标题序号永远找不到标题"的根因。
   */
  _isHeadingPara: function (p) {
    try {
      var st = p.Style;
      var name = '';
      if (st && typeof st === 'object') { try { name = String(st.NameLocal || ''); } catch (e1) {} }
      else { name = String(st || ''); }
      if (name.indexOf('标题') === 0 || name.indexOf('Heading') === 0) return true;
    } catch (e) {}
    try {
      var lv = parseInt(p.OutlineLevel, 10);
      if (!isNaN(lv) && lv >= 1 && lv <= 9) return true;   // 1-9 级大纲，10=正文
    } catch (e2) {}
    return false;
  },

  /**
   * 把范围内的列表自动编号取消（含样式级标题编号）。
   * wantHeading: true=只处理标题段 / false=只处理正文段 / null=全部
   * 返回 {removed, converted, failed}
   */
  dropAutoNumbering: function (range, wantHeading) {
    var res = { removed: 0, converted: 0, failed: 0 };
    var list = null, cnt = 0;
    try { list = range.ListParagraphs; cnt = list.Count; } catch (e0) { list = null; cnt = 0; }

    // ListParagraphs 不可用 → 整范围 RemoveNumbers 试一次，再逐段兜底
    if (!list || cnt <= 0) {
      var lt = -1;
      try { lt = range.ListFormat.ListType; } catch (e1) { lt = -1; }
      if (lt === 0 || lt === 5 || lt === 6) return res;   // 没编号/纯项目符号(●◆)不动
      try { range.ListFormat.RemoveNumbers(); } catch (e2) {}
      var ps = null, n = 0;
      try { ps = range.Paragraphs; n = ps.Count; } catch (e6) { return res; }
      for (var j = n; j >= 1; j--) {
        var q = null;
        try { q = ps.Item(j); } catch (e7) { continue; }
        if (!q || !NumberProcess._listStringOf(q)) continue;
        if (wantHeading !== null && NumberProcess._isHeadingPara(q) !== wantHeading) continue;
        var r2 = NumberProcess._dropParaNumbering(q);
        if (r2 === 1) res.removed++;
        else if (r2 === 2) res.converted++;
        else if (r2 === -1) res.failed++;
      }
      return res;
    }

    for (var i = cnt; i >= 1; i--) {   // 倒序：转文字不影响前面的编号
      var p = null;
      try { p = list.Item(i); } catch (e3) { continue; }
      if (!p || !NumberProcess._listStringOf(p)) continue;
      if (wantHeading !== null && NumberProcess._isHeadingPara(p) !== wantHeading) continue;
      var r = NumberProcess._dropParaNumbering(p);
      if (r === 1) res.removed++;
      else if (r === 2) res.converted++;
      else if (r === -1) res.failed++;
    }
    return res;
  },

  /** 取范围内的编号域（SEQ/LISTNUM/AUTONUM），删整个域并清残留分隔符（对齐收费版） */
  dropAutoFields: function (doc, range, wantHeading) {
    var res = { removed: 0, failed: 0 };
    if (!doc || !range) return res;
    var re = /^\s*(SEQ|LISTNUM|AUTONUM|AUTONUMLGL|AUTONUMOUT)\b/i;
    var resultRe = /^\s*[（(【\[]?[0-9０-９一二三四五六七八九十百零]{1,4}([.．\-－][0-9０-９一二三四五六七八九十百零]{1,4})*[）)】\]]?\s*$/;
    var seps = ' \t\u00a0\u3000、.．·，,:：)）]】';
    var fs = null, cnt = 0;
    try { fs = range.Fields; cnt = fs.Count; } catch (e) { return res; }
    for (var i = cnt; i >= 1; i--) {   // 倒序：删靠后的不动靠前的 Code.Start
      var f = null, code = '', rt = '', s = -1;
      try { f = fs.Item(i); } catch (e4) { res.failed++; continue; }
      try { code = String(f.Code.Text); } catch (e5) { continue; }
      if (!re.test(code)) continue;   // 目录/页码/交叉引用一律不碰
      try { rt = String(f.Result.Text).replace(/[\r\x07\x13\x14\x15]/g, ''); } catch (e6) { rt = ''; }
      if (rt && !resultRe.test(rt)) continue;   // 结果不像编号（如题注）→ 跳过
      try { s = f.Code.Start; } catch (e7) { res.failed++; continue; }
      // 只处理段落开头的域，保住「图 {SEQ 图} 系统架构」这类题注
      var para = null;
      try { para = doc.Range(s, s).Paragraphs.Item(1); } catch (e8) { continue; }
      if (!para) continue;
      var ps0 = -1;
      try { ps0 = para.Range.Start; } catch (e9) { continue; }
      if (s - ps0 > 4) continue;
      if (wantHeading !== null && NumberProcess._isHeadingPara(para) !== wantHeading) continue;
      var done = false;
      try { f.Delete(); done = true; } catch (e10) {}
      if (!done) { try { f.Unlink(); done = true; } catch (e11) {} }
      if (!done) { res.failed++; continue; }
      res.removed++;
      // 清残留分隔符（域只占"1"，后面的 . 、 是普通文字）
      if (ps0 >= 0) {
        try {
          var de = doc.Content.End;
          var lim = de > ps0 ? Math.min(ps0 + 4, de) : ps0 + 4;
          var t = String(doc.Range(ps0, lim).Text);
          var n = 0;
          while (n < 2 && n < t.length && seps.indexOf(t.charAt(n)) >= 0) n++;
          if (n > 0) doc.Range(ps0, ps0 + n).Delete();
        } catch (e12) {}
      }
    }
    return res;
  },

  /** 收集表格 Range 的起止位置，用于跳过表格内段落 */
  _collectTableRanges: function (doc) {
    var out = [];
    try {
      var ts = doc.Tables;
      for (var i = 1; i <= ts.Count; i++) {
        try { var r = ts.Item(i).Range; out.push([r.Start, r.End]); } catch (e) {}
      }
    } catch (e0) {}
    return out;
  },
  _inTableRanges: function (list, pos) {
    for (var i = 0; i < list.length; i++) {
      if (pos >= list[i][0] && pos < list[i][1]) return true;
    }
    return false;
  },

  /* ==================== 批量添加编号（收费版流程） ==================== */

  /** 段落所在单元格起始位置（表格内分组键）；不在表格内返回 null */
  _cellKey: function (para) {
    try {
      if (!para.Range.Information(12)) return null; // wdWithInTable=12
      return para.Range.Cells.Item(1).Range.Start;
    } catch (e) { return null; }
  },

  /** 在单元格集合中找包含位置 pos 的单元格 */
  _findCellByPos: function (cells, pos) {
    try {
      var n = cells.Count;
      for (var i = 1; i <= n; i++) {
        try {
          var c = cells.Item(i), r = c.Range;
          if (pos >= r.Start && pos <= r.End) return c;
        } catch (e) {}
      }
    } catch (e0) {}
    return null;
  },

  /**
   * 构建"选中单元格"矩形集合。
   * Selection.Range 是线性范围，选中一列时会线性覆盖相邻列，不能直接用；
   * 这里按选区起止单元格推断视觉矩形。非表格/插入点/无法识别返回 null。
   */
  _buildSelectedKeys: function (sel, range) {
    try { if (sel.Type === 1) return null; } catch (e) { return null; } // wdSelectionIP=1
    var inTable = false;
    try { inTable = range.Information(12); } catch (e2) {}
    if (!inTable) return null;
    var keys = {}, count = 0, r1 = -1, r2 = -1, c1 = -1, c2 = -1;
    try {
      var cells = range.Cells;
      var sCell = NumberProcess._findCellByPos(cells, range.Start);
      var eCell = NumberProcess._findCellByPos(cells, range.End);
      if (sCell && eCell) {
        r1 = Math.min(sCell.RowIndex, eCell.RowIndex);
        r2 = Math.max(sCell.RowIndex, eCell.RowIndex);
        c1 = Math.min(sCell.ColumnIndex, eCell.ColumnIndex);
        c2 = Math.max(sCell.ColumnIndex, eCell.ColumnIndex);
        for (var rr = r1; rr <= r2; rr++) {
          for (var cc = c1; cc <= c2; cc++) { keys[rr + ':' + cc] = true; count++; }
        }
      }
    } catch (e3) {}
    if (count === 0) {
      try {
        var sc = sel.Cells, n = sc.Count;
        for (var j = 1; j <= n; j++) {
          try {
            var cell = sc.Item(j);
            keys[cell.RowIndex + ':' + cell.ColumnIndex] = true; count++;
          } catch (e4) {}
        }
      } catch (e5) {}
      r1 = -1;
    }
    return count > 0 ? keys : null;
  },

  /**
   * 收费版「批量添加段落编号」流程：
   * 选中范围快照 → 只读扫描 → 倒序分片插入。
   * 规则：正文连续编号；表格按单元格分组、每格从 startNum 重新计；
   *       标题不编号，遇到标题后下一个编号段落重置为 startNum。
   * opts: {prefix, suffix, start, chinese}
   */
  addParaSmart: function (opts) {
    var doc = Utils.getDoc();
    var sel = Utils.getSelection();
    if (!doc || !sel) { Utils.alert('请先打开文档并选中要编号的内容。'); return 0; }
    var range = null;
    try { range = sel.Range; } catch (e) { range = null; }
    if (!range || !String(range.Text || '').replace(/[\r\a\u3000\s]/g, '')) {
      Utils.alert('请先在文档里选中要编号的段落或表格单元格。'); return 0;
    }
    var snap = doc.Range(range.Start, range.End); // 固定快照，避免分片期间光标跑偏
    var selected = NumberProcess._buildSelectedKeys(sel, snap);
    var start = parseInt(opts.start, 10);
    if (isNaN(start) || start < 1) { Utils.alert('起始编号需为不小于 1 的数字。'); return 0; }
    var prefix = opts.prefix || '', suffix = opts.suffix || '';
    var chinese = !!opts.chinese;
    var ps = snap.Paragraphs, jobs = [], seq = start, cellCounts = {}, resetPending = false;

    for (var i = 1; i <= ps.Count; i++) {
      var p = null;
      try { p = ps.Item(i); } catch (e2) { continue; }
      if (!p) continue;
      var txt = '';
      try { txt = String(p.Range.Text || ''); } catch (e3) { txt = ''; }
      if (!txt.replace(/[\r\x07]/g, '').replace(/\s/g, '')) continue; // 空段落跳过
      if (NumberProcess._isHeadingPara(p)) { resetPending = true; continue; }
      if (resetPending) { seq = start; cellCounts = {}; resetPending = false; }

      var inTable = false;
      try { inTable = p.Range.Information(12); } catch (e4) {}
      var num;
      if (inTable) {
        if (selected) {
          var row = -1, col = -1;
          try {
            var cell = p.Range.Cells.Item(1);
            row = cell.RowIndex; col = cell.ColumnIndex;
          } catch (e5) {}
          if (row < 1 || col < 1 || !selected[row + ':' + col]) continue;
        }
        var key = NumberProcess._cellKey(p);
        if (key === null) { try { key = p.Range.Start; } catch (e6) { key = 'p' + i; } }
        if (typeof cellCounts[key] === 'undefined') cellCounts[key] = start;
        num = cellCounts[key];
        cellCounts[key] = num + 1;
      } else {
        num = seq++;
      }
      var label = chinese ? NumberProcess.toChineseNum(num) : String(num);
      try { jobs.push({ pos: p.Range.Start, text: prefix + label + suffix }); } catch (e7) {}
    }
    if (!jobs.length) { Utils.alert('所选范围内没有可编号的段落（空段落与标题会自动跳过）。'); return 0; }

    // 倒序插入：先插后面的，前面的位置不受影响
    jobs.reverse();
    UI.batch(jobs, function (job) {
      try { doc.Range(job.pos, job.pos).InsertBefore(job.text); return 1; }
      catch (e) { return false; }
    }, '批量添加段落编号');
    return jobs.length;
  },

  /** 旧接口保留，兼容其他调用 */
  addPara: function (opts) {
    var rng = NumberProcess.getRange(opts.scope);
    if (!rng) { Utils.alert('请先在文档里选中要处理的内容，或把范围改为「全文」。'); return 0; }
    var ps = rng.Paragraphs;
    var idx = parseInt(opts.start, 10) || 1;
    var arr = [];
    for (var i = 1; i <= ps.Count; i++) {
      try {
        var p = ps.Item(i);
        if (opts.skipTable && Utils.isInTable(p.Range)) continue;
        if (String(p.Range.Text || '').replace(/[\r\a\s]/g, '') === '') continue;
        arr.push(p);
      } catch (e) {}
    }
    if (!arr.length) { Utils.alert('未找到符合条件的段落。请先选中内容。'); return 0; }
    var prefix = opts.prefix || '', suffix = opts.suffix || '';
    UI.batch(arr, function (p) {
      try {
        var mark = NumberProcess.paraMark(opts.style, idx);
        var text = (prefix ? prefix : '') + mark + (suffix ? suffix : '') + ' ';
        p.Range.InsertBefore(text);
        idx++;
        return 1;
      } catch (e) { return false; }
    }, '段落编号');
    return arr.length;
  },

  addHeading: function (opts) {
    var rng = NumberProcess.getRange(opts.scope);
    if (!rng) { Utils.alert('请先在文档里选中要处理的内容，或把范围改为「全文」。'); return 0; }
    var ps = rng.Paragraphs;
    var arr = [];
    for (var i = 1; i <= ps.Count; i++) {
      try {
        var p = ps.Item(i);
        var lvl = -1;
        try { lvl = parseInt(String(p.OutlineLevel).replace(/\D/g, ''), 10); } catch (e) {}
        if (lvl < 1 || lvl > 9) {
          var st = String(p.Style || '');
          var m = st.match(/标题\s*(\d)/);
          if (m) lvl = parseInt(m[1], 10); else continue;
        }
        arr.push({ p: p, lvl: lvl });
      } catch (e) {}
    }
    if (!arr.length) { Utils.alert('未找到标题段落。请确认文档有标题样式或大纲级别。'); return 0; }
    var counters = [0,0,0,0,0,0,0,0,0];
    var prefix = opts.prefix || '', suffix = opts.suffix || '';
    UI.batch(arr, function (item) {
      try {
        var lvl = item.lvl;
        counters[lvl - 1]++;
        for (var k = lvl; k < 9; k++) counters[k] = 0;
        var numStr = '';
        for (var k = 0; k < lvl; k++) numStr += (k ? '.' : '') + counters[k];
        var text = prefix + numStr + suffix + ' ';
        item.p.Range.InsertBefore(text);
        return 1;
      } catch (e) { return false; }
    }, '标题编号');
    return arr.length;
  },

  /* ==================== 清除正文序号（核心修复） ==================== */
  clearBody: function (opts) {
    var doc = Utils.getDoc();
    var rng = NumberProcess.getRange(opts.scope);
    if (!rng) { Utils.alert('请先在文档里选中要处理的内容，或把范围改为「全文」。'); return 0; }
    var base = 0, endPos = 0, txt = '';
    try { base = rng.Start; endPos = rng.End; txt = rng.Text; } catch (e) {}
    if (typeof txt !== 'string' || txt.length !== (endPos - base)) {
      // 偏移不可信 → 退回逐段处理
      return NumberProcess._clearBodyLegacy(rng, opts);
    }

    // ① 先取消自动编号（正文段），转文字的交给后面正则删
    NumberProcess.dropAutoNumbering(rng, false);
    NumberProcess.dropAutoFields(doc, rng, false);
    // 删域/去编号会改变文档长度 → 必须重建 Range，否则后面的偏移全错
    try { rng = doc.Range(rng.Start, Math.min(rng.End, doc.Content.End)); } catch (e1) {}

    // ② 重新读文本（上一步可能已改变文档）
    try { base = rng.Start; endPos = rng.End; txt = rng.Text; } catch (e2) {}
    if (typeof txt !== 'string' || txt.length !== (endPos - base)) {
      return NumberProcess._clearBodyLegacy(rng, opts);
    }

    var tables = opts.skipTable ? NumberProcess._collectTableRanges(doc) : null;
    var jobs = [];
    var n = txt.length, i = 0;
    // 选区从段中开始：第一段是半截，跳过
    try {
      if (rng.Paragraphs.Item(1).Range.Start !== base) {
        var k0 = txt.indexOf('\r');
        i = (k0 < 0) ? n : k0 + 1;
        while (i < n && txt.charAt(i) === '\x07') i++;
      }
    } catch (e3) {}

    while (i < n) {
      var j = txt.indexOf('\r', i);
      if (j < 0) j = n;
      var abs = base + i;
      var isHead = false;
      try { isHead = NumberProcess._isHeadingPara(doc.Range(abs, abs + 1).Paragraphs.Item(1)); } catch (e4) {}
      if (!isHead && !NumberProcess._inTableRanges(tables, abs)) {
        var len = NumberProcess.numberPrefixLen(txt.substring(i, j), false);  // 正文严格版
        if (len > 0) jobs.push({ s: abs, len: len, t: txt.substring(i, i + len) });
      }
      i = j + 1;
      while (i < n && txt.charAt(i) === '\x07') i++;
    }

    // ③ 倒序删：删靠后的不影响靠前位置；删前回读核对，绝不闭眼删
    var done = 0, failed = 0;
    for (var idx = jobs.length - 1; idx >= 0; idx--) {
      var jb = jobs[idx];
      try {
        var r = doc.Range(jb.s, jb.s + jb.len);
        if (r.Text === jb.t) { r.Delete(); done++; }
        else failed++;
      } catch (e5) { failed++; }
    }
    if (!jobs.length) {
      UI.status('未找到带序号的正文段落（自动编号与文本序号均未发现）。', 'ok');
    } else {
      UI.status('清除正文序号完成：共 ' + jobs.length + ' 处，成功 ' + done + ' 处' + (failed ? '，失败 ' + failed + ' 处' : '') + '。', 'ok');
    }
    return done;
  },

  /** 逐段兜底（偏移不可信时） */
  _clearBodyLegacy: function (rng, opts) {
    NumberProcess.dropAutoNumbering(rng, false);
    var ps = rng.Paragraphs, arr = [];
    for (var i = 1; i <= ps.Count; i++) {
      try {
        var p = ps.Item(i);
        if (opts.skipTable && Utils.isInTable(p.Range)) continue;
        if (NumberProcess._isHeadingPara(p)) continue;
        arr.push(p);
      } catch (e) {}
    }
    var done = 0;
    UI.batch(arr, function (p) {
      try {
        var txt = String(p.Range.Text || '').replace(/[\r\a]/g, '');
        var len = NumberProcess.numberPrefixLen(txt, false);
        if (len > 0) {
          var s = p.Range.Start;
          var r = Utils.getDoc().Range(s, s + len);
          if (r.Text === txt.substring(0, len)) { r.Delete(); return 1; }
        }
        return false;
      } catch (e) { return false; }
    }, '清除正文序号');
    return arr.length;
  },

  /* ==================== 清除标题序号（核心修复） ==================== */
  clearHeading: function (opts) {
    var doc = Utils.getDoc();
    var rng = NumberProcess.getRange(opts.scope);
    if (!rng) { Utils.alert('请先在文档里选中要处理的内容，或把范围改为「全文」。'); return 0; }

    // ① 先取消标题上的自动编号（样式级编号在这里），再删编号域
    NumberProcess.dropAutoNumbering(rng, true);
    NumberProcess.dropAutoFields(doc, rng, true);
    try { rng = doc.Range(rng.Start, Math.min(rng.End, doc.Content.End)); } catch (e0) {}

    // ② 逐段扫描标题，删除段首文本序号（宽松正则）
    var ps = rng.Paragraphs, arr = [];
    for (var i = 1; i <= ps.Count; i++) {
      try {
        var p = ps.Item(i);
        if (!NumberProcess._isHeadingPara(p)) continue;
        arr.push(p);
      } catch (e) {}
    }
    if (!arr.length) { UI.status('未找到标题段落。', 'ok'); return 0; }

    var done = 0;
    UI.batch(arr, function (p) {
      try {
        var txt = String(p.Range.Text || '').replace(/[\r\a]/g, '');
        var len = NumberProcess.numberPrefixLen(txt, true);  // 标题宽松版
        if (len > 0) {
          var s = p.Range.Start;
          var r = doc.Range(s, s + len);
          if (r.Text === txt.substring(0, len)) { r.Delete(); return 1; }
        }
        return false;
      } catch (e) { return false; }
    }, '清除标题序号');
    return done;
  },

  /* ==================== 自动序号转手动 ==================== */
  autoToManual: function (opts) {
    var doc = Utils.getDoc();
    var rng = NumberProcess.getRange(opts.scope);
    if (!rng) { Utils.alert('请先在文档里选中要处理的内容，或把范围改为「全文」。'); return false; }
    var n = 0;
    try {
      // ConvertNumbersToText 把自动编号固化成普通文字（最可靠的一次调用）
      rng.ListFormat.ConvertNumbersToText();
      // 统计处理了多少段（用于反馈）
      try { n = rng.ListParagraphs.Count; } catch (e) { n = 0; }
    } catch (e) {
      Utils.alert('转换失败：' + (e.message || e) + '\n（所选范围可能没有自动编号）');
      return false;
    }
    return n || 1;
  },

  /** 诊断：列出前 40 段的类型与识别到的序号前缀，供排查用 */
  diagnose: function (opts) {
    var scope = opts && opts.scope ? opts.scope : 'all';
    var rng = NumberProcess.getRange(scope);
    if (!rng) { Utils.alert('请先在文档里选中内容，或把范围设为「全文」。'); return; }
    var ps = rng.Paragraphs, lines = [], head = 0, body = 0, num = 0, auto = 0;
    var lim = Math.min(ps.Count, 40);
    for (var i = 1; i <= lim; i++) {
      try {
        var p = ps.Item(i);
        var txt = String(p.Range.Text || '').replace(/[\r\a\x07]/g, '');
        var h = NumberProcess._isHeadingPara(p);
        if (h) head++; else body++;
        var len = NumberProcess.numberPrefixLen(txt, h);
        if (len > 0) num++;
        var ls = NumberProcess._listStringOf(p);
        if (ls) auto++;
        lines.push((i < 10 ? ' ' : '') + i + ' ' + (h ? '标题' : '正文') +
          (ls ? ' [自动:' + ls + ']' : '') + (len ? ' [文本:' + txt.substring(0, len) + ']' : '') +
          '  ' + txt.substring(0, 30));
      } catch (e) { lines.push(i + ' <读取失败>'); }
    }
    var msg = '诊断：共 ' + ps.Count + ' 段，扫描前 ' + lim + ' 段；标题 ' + head +
      ' 段，正文 ' + body + ' 段；自动编号 ' + auto + ' 段，文本序号 ' + num + ' 段。\n\n' + lines.join('\n');
    Utils.alert(msg, '序号处理诊断');
  },

  tableAdd: function (opts) {
    /* 起始数字：面板传入；非法或留空一律回落到 1 */
    var start = 1;
    try {
      if (opts && opts.start !== undefined && opts.start !== null && opts.start !== '') {
        var n0 = parseInt(opts.start, 10);
        if (!isNaN(n0) && isFinite(n0)) { start = (n0 < 0) ? 1 : n0; }
      }
    } catch (eS) {}
    var sel = Utils.getSelection();
    if (!sel) { Utils.alert('请先打开文档并选中表格单元格。'); return false; }
    try {
      var t = parseInt(sel.Type, 10);
      if (t === 1 || t === 0) {
        Utils.alert('请先用鼠标选中需要添加序号的单元格；仅把光标点在格内会覆盖该格内容，已拦截。');
        return false;
      }
    } catch (e0) {}
    var inTable = false;
    try { inTable = !!sel.Range.Information(12); } catch (e1) {}
    if (!inTable) { Utils.alert('请先选中表格中的单元格。'); return false; }
    try {
      var cells = sel.Cells, arr = [];
      for (var i = 1; i <= cells.Count; i++) { try { arr.push(cells.Item(i)); } catch (e) {} }
      if (!arr.length) { Utils.alert('未识别到选中的单元格，请点击单元格边框选中后再执行。'); return false; }
      UI.batch(arr, function (cell, i) {
        try {
          cell.Range.Text = String(start + i);
          var pf = cell.Range.ParagraphFormat;
          try { pf.FirstLineIndent = 0; } catch (e2) {}
          try { pf.LeftIndent = 0; } catch (e3) {}
          try { pf.RightIndent = 0; } catch (e4) {}
          try { pf.SpaceBefore = 0; } catch (e5) {}
          try { pf.SpaceAfter = 0; } catch (e6) {}
          try { pf.Alignment = 1; } catch (e7) {}
          try { cell.VerticalAlignment = 1; } catch (e8) {}
          return 1;
        } catch (e9) { return false; }
      }, '表格加序号');
      return arr.length;
    } catch (e) { Utils.alert('请选中表格单元格后再运行。'); return false; }
  }
};
