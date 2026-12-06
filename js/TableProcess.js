/**
 * 标书工具箱 - 表格批量处理模块（v4.0，配置式统一执行）
 * 面板 ui/table.html 调用；全部 ES5 语法。
 *
 * v4.0 改动：新增 runPlan(opts, done) —— 一次收集表格、一次分片、按收费版顺序
 *   依次应用所有已启用项（清底纹→边框→表格属性→首行高度→底纹→单元格对齐→
 *   字体字号→内容清理），与标书宏「配置全部 → 底部一次开始执行」流程一致。
 *   旧接口 font/cellAlign/borders/shading/properties/firstRowHeight/
 *   contentClean/applyStyle 全部保留，内部改为复用同一批单表函数。
 *
 * 关键算法（对照收费版 ui/biaogepiliangchuli/）：
 *  1) 嵌套表格：递归收集 + 范围缓存 + 范围包含判定
 *  2) 底纹：逐格 Cell.Shading（单元格底纹），六区域叠加；清除用 -16777216
 *  3) 字体字号：逐格 Name/NameFarEast/NameAscii + 行距（多倍 ×12 换算）
 *  4) 边框：逐条边 Item(-1..-6)，线型/线宽合法配对
 *  5) 行高/跨页：Rows 不可用时降级到逐格 Cell.Row
 *  6) 单元格边距：Table.TopPadding 等（行级 Padding 在 WPS 是空操作）
 *  7) 套用样式/清理：走 eachOwnCell，对合并单元格安全
 */
var TableProcess = {

  /* ==================== 范围收集 ==================== */

  /** 递归收集文档中所有表格（顶层 + 嵌套），按 Range.Start 去重 */
  _collectAll: function (doc) {
    var result = [], seen = {};
    function from(tbl) {
      var key = 0;
      try { key = tbl.Range.Start; if (seen[key]) return; seen[key] = true; } catch (e) { return; }
      result.push(tbl);
      try {
        var n = tbl.Tables.Count;
        for (var i = 1; i <= n; i++) { var sub = tbl.Tables.Item(i); if (sub) from(sub); }
      } catch (e2) {}
    }
    try {
      var total = doc.Tables.Count;
      for (var t = 1; t <= total; t++) { var tb = doc.Tables.Item(t); if (tb) from(tb); }
    } catch (e3) {}
    return result;
  },

  /**
   * 收集要处理的表格。
   * opts.scope: 'all' 全文 / 'sel' 选区
   * opts.nestedOnly: true 只嵌套 / false 只顶层
   */
  collect: function (opts) {
    var doc = Utils.getDoc();
    if (!doc) return [];
    var all = TableProcess._collectAll(doc);
    var n = all.length;
    var ss = 0, se = 0;
    if (opts.scope === 'sel') {
      var sel = null;
      try { sel = Utils.getSelection(); } catch (e) {}
      var st = 0;
      try { st = sel.Type; } catch (e2) { st = 0; }
      if (!sel || st === 0 || st === 1) return [];
      try { ss = sel.Range.Start; se = sel.Range.End; } catch (e3) { return []; }
    }
    // 一次遍历缓存范围，避免 O(n²) 跨 COM 读属性
    var spans = [], k;
    for (k = 0; k < n; k++) {
      var s = 0, e = 0, ok = true;
      try { s = all[k].Range.Start; e = all[k].Range.End; } catch (e4) { ok = false; }
      spans.push({ s: s, e: e, ok: ok });
    }
    var out = [];
    for (var a = 0; a < n; a++) {
      if (!spans[a].ok) continue;
      if (opts.scope === 'sel' && !(spans[a].s <= se && spans[a].e >= ss)) continue;
      var nested = false;
      for (var b = 0; b < n; b++) {
        if (a === b || !spans[b].ok) continue;
        if (spans[b].s === spans[a].s && spans[b].e === spans[a].e) continue;
        if (spans[b].s <= spans[a].s && spans[b].e >= spans[a].e) { nested = true; break; }
      }
      if (!!opts.nestedOnly === nested) out.push(all[a]);
    }
    return out;
  },

  /** 线性遍历本层单元格（跳过内嵌表格的格子），对合并单元格安全 */
  eachOwnCell: function (tbl, fn) {
    var done = 0;
    try {
      var cells = tbl.Range.Cells;
      var n = 0;
      try { n = cells.Count; } catch (e) { return 0; }
      if (!n || !fn) return 0;
      var base = 1;
      try { base = cells.Item(1).NestingLevel; } catch (e2) { base = 1; }
      for (var i = n; i >= 1; i--) {
        var c = null;
        try { c = cells.Item(i); } catch (e3) { continue; }
        if (!c) continue;
        var lvl = base;
        try { lvl = c.NestingLevel; } catch (e4) { lvl = base; }
        if (lvl !== base) continue;
        try { fn(c); done++; } catch (e5) {}
      }
    } catch (e6) {}
    return done;
  },

  /** 安全颜色转换：'#RRGGBB' → WPS BGR 整数；已是数字则原样 */
  color: function (v) {
    if (v === null || v === undefined || v === '') return null;
    if (typeof v === 'number') return v;
    return Utils.hexToWpsColor(String(v).replace(/^#/, ''));
  },

  /* ==================== 单表应用函数（runPlan 与旧接口共用） ==================== */

  /** 字体：regions = {row1, col1, other}，每项 {font,size,color,bold,italic,lsRule,lsVal}|null */
  _fontToTable: function (t, regions) {
    try {
      var rows = 0, cols = 0;
      try { rows = t.Rows.Count; cols = t.Columns.Count; } catch (e) { return false; }
      var i, c;
      if (regions.other) {
        for (i = 2; i <= rows; i++) for (c = 2; c <= cols; c++) {
          try { TableProcess._setCellFont(t.Cell(i, c), regions.other); } catch (e2) {}
        }
      }
      if (regions.col1) {
        for (i = 1; i <= rows; i++) {
          try { TableProcess._setCellFont(t.Cell(i, 1), regions.col1); } catch (e3) {}
        }
      }
      if (regions.row1) {   // 最后写，交叉格按首行
        for (c = 1; c <= cols; c++) {
          try { TableProcess._setCellFont(t.Cell(1, c), regions.row1); } catch (e4) {}
        }
      }
      return true;
    } catch (e5) { return false; }
  },

  /** 对齐：regions = {row1, col1, other}，每项 {h,v}|null */
  _alignToTable: function (t, regions) {
    try {
      var rows = 0, cols = 0;
      try { rows = t.Rows.Count; cols = t.Columns.Count; } catch (e) { return false; }
      var i, c;
      if (regions.other) {
        for (i = 2; i <= rows; i++) for (c = 2; c <= cols; c++) {
          try { TableProcess._setCellAlign(t.Cell(i, c), regions.other); } catch (e2) {}
        }
      }
      if (regions.col1) {
        for (i = 1; i <= rows; i++) {
          try { TableProcess._setCellAlign(t.Cell(i, 1), regions.col1); } catch (e3) {}
        }
      }
      if (regions.row1) {
        for (c = 1; c <= cols; c++) {
          try { TableProcess._setCellAlign(t.Cell(1, c), regions.row1); } catch (e4) {}
        }
      }
      return true;
    } catch (e5) { return false; }
  },

  /** 边框：opt = {style,width,color,edges} */
  _borderToTable: function (t, opt) {
    try {
      var edges = opt.edges && opt.edges.length ? opt.edges : [-1, -2, -3, -4, -5, -6];
      var style = (opt.style === '' || opt.style === undefined) ? null : parseInt(opt.style, 10);
      var width = (opt.width === '' || opt.width === undefined) ? null : parseFloat(opt.width);
      var col = TableProcess.color(opt.color);
      var bs = t.Borders;
      for (var i = 0; i < edges.length; i++) {
        try {
          var b = bs.Item(edges[i]);
          if (style === 0) { try { b.LineStyle = 0; } catch (e) {} continue; }
          if (style === null) {
            if (width !== null) { try { b.LineWidth = width; } catch (e2) {} }
            if (col !== null) { try { b.Color = col; } catch (e3) {} }
            continue;
          }
          var applied = false;
          var widths = width !== null ? [width, 4, 6, 8, 12, 2, 18, 24, 48] : [null];
          for (var k = 0; k < widths.length; k++) {
            try {
              b.LineStyle = 1;
              if (widths[k] !== null) b.LineWidth = widths[k];
              b.LineStyle = style;
              applied = true;
              break;
            } catch (e4) {}
          }
          if (!applied) { try { b.LineStyle = 1; } catch (e5) {} }
          if (col !== null) { try { b.Color = col; } catch (e6) {} }
        } catch (e7) {}
      }
      return true;
    } catch (e8) { return false; }
  },

  /** 判断第 r 行 c 列（1起）是否命中区域 */
  _cellHit: function (key, r, c, rows, cols, bandStart) {
    if (key === 'firstRow') return r === 1;
    if (key === 'firstCol') return c === 1;
    if (key === 'bandRow') { var st = bandStart || 2; return r >= st && (r - st) % 2 === 0; }
    if (key === 'bandCol') return c >= 2 && (c % 2 === 0);
    if (key === 'lastRow') return r === rows;
    if (key === 'lastCol') return c === cols;
    return false;
  },

  /** 底纹：opt = {clear, firstRow,firstCol,bandRow,bandCol,lastRow,lastCol,bandRowStart} */
  _shadeToTable: function (t, opt) {
    var order = ['bandCol', 'bandRow', 'lastCol', 'lastRow', 'firstCol', 'firstRow'];
    /* 面板传大写 key（FirstRow…），旧接口传小写（firstRow…）——两种都认 */
    function pick(name) {
      if (opt[name] !== undefined && opt[name] !== null && opt[name] !== '') return opt[name];
      var cap = name.charAt(0).toUpperCase() + name.slice(1);
      if (opt[cap] !== undefined && opt[cap] !== null && opt[cap] !== '') return opt[cap];
      return '';
    }
    var colors = {}, any = false;
    for (var i = 0; i < order.length; i++) {
      var v = pick(order[i]);
      colors[order[i]] = (v ? TableProcess.color(v) : null);
      if (colors[order[i]] !== null) any = true;
    }
    var doClear = !!(opt.clear || opt.Clear);
    if (!doClear && !any) return false;
    try {
      var rows = 0, cols = 0;
      try { rows = t.Rows.Count; cols = t.Columns.Count; } catch (e) { return false; }
      var r, c, k;
      if (doClear) {
        for (r = 1; r <= rows; r++) for (c = 1; c <= cols; c++) {
          try { t.Cell(r, c).Shading.BackgroundPatternColor = -16777216; } catch (e2) {}
        }
      }
      if (any) {
        var bandStart = parseInt(pick('bandRowStart'), 10) || 2;
        for (r = 1; r <= rows; r++) {
          for (c = 1; c <= cols; c++) {
            var color = null;
            for (k = 0; k < order.length; k++) {
              var key = order[k];
              if (colors[key] === null) continue;
              if (TableProcess._cellHit(key, r, c, rows, cols, bandStart)) color = colors[key];
            }
            if (color !== null) { try { t.Cell(r, c).Shading.BackgroundPatternColor = color; } catch (e3) {} }
          }
        }
      }
      return true;
    } catch (e4) { return false; }
  },

  /** 表格属性：p = {align,widthMode,widthPt,cellMargin,autoFit,cancelHeight,allowBreak,textWrapNone} */
  _propsToTable: function (t, p) {
    var ok = false;
    try {
      // 1 表格对齐
      if (p.align !== null && p.align !== undefined) {
        var al = parseInt(p.align, 10); if (isNaN(al)) al = 1;
        try { t.Rows.Alignment = al; } catch (e) { try { t.Range.ParagraphFormat.Alignment = al; } catch (e2) {} }
        ok = true;
      }
      // 2 宽度
      if (p.widthMode) {
        var mode = p.widthMode;
        if (mode === 'window') {
          try { t.PreferredWidthType = 2; t.PreferredWidth = 100; } catch (e3) {}
          try { t.AutoFitBehavior(2); } catch (e4) {}
        } else if (mode === 'outer') {
          var pt = parseFloat(p.widthPt);
          if (!isNaN(pt) && pt > 0) {
            try { t.PreferredWidthType = 3; t.PreferredWidth = pt; } catch (e5) {}
            try { t.Width = pt; } catch (e6) {}
            try { t.AllowAutoFit = false; } catch (e7) {}
          }
        } else {
          try { t.AutoFitBehavior(1); } catch (e8) {}
        }
        ok = true;
      }
      // 3 单元格边距（表格级 TopPadding 等）
      if (p.cellMargin) {
        var mp = ['top', 'bottom', 'left', 'right'];
        for (var m = 0; m < mp.length; m++) {
          var val = p.cellMargin[mp[m]];
          if (val !== '' && val !== null && val !== undefined && !isNaN(parseFloat(val))) {
            try { t[mp[m].charAt(0).toUpperCase() + mp[m].slice(1) + 'Padding'] = parseFloat(val); } catch (e9) {}
          }
        }
        ok = true;
      }
      // 4 取消自动重调（必须排在宽度之后：AutoFitBehavior 会重新打开）
      if (p.autoFit === 'off') { try { t.AllowAutoFit = false; } catch (e10) {} ok = true; }
      // 5/6 取消固定行高 + 允许跨页
      if (p.cancelHeight || p.allowBreak) {
        TableProcess._rowProps(t, !!p.cancelHeight, !!p.allowBreak);
        ok = true;
      }
      // 7 文字环绕设为无
      if (p.textWrapNone) { try { t.Rows.WrapAroundText = 0; } catch (e11) {} ok = true; }
    } catch (e12) {}
    return ok;
  },

  /** 首行高度 / 首行上下边距：opt = {mode:'height'|'pad', value:磅} */
  _firstRowToTable: function (t, opt) {
    var h = parseFloat(opt.value);
    var isPad = (opt.mode === 'pad');
    if (isNaN(h) || h < 0) return false;   // 0 合法
    var cells = TableProcess._firstRowCells(t);
    var wrote = 0;
    for (var i = 0; i < cells.length; i++) {
      try {
        if (isPad) { cells[i].TopPadding = h; cells[i].BottomPadding = h; }
        else { cells[i].Row.HeightRule = 1; cells[i].Row.Height = h; }
        wrote++;
      } catch (e) {}
    }
    if (wrote === 0) return false;
    // 回读校验（对齐收费版）：twip 存储会四舍五入到 0.05 磅整数倍，容差取 0.05
    if (isPad) {
      var readable = 0, matched = 0;
      for (var j = 0; j < cells.length; j++) {
        try {
          var v = cells[j].TopPadding;
          if (typeof v === 'number') { readable++; if (Math.abs(v - h) <= 0.05) matched++; }
        } catch (e2) {}
      }
      if (readable > 0 && matched === 0) return false;
    }
    return true;
  },

  /** 内容清理：keys = ['1'删空白行,'2'删空格,'3'清除首行缩进] */
  _cleanToTable: function (t, keys) {
    try {
      if (keys.indexOf('1') >= 0) TableProcess._deleteBlankRows(t);
      if (keys.indexOf('2') >= 0) {
        TableProcess._replace(t.Range, ' ', '');
        TableProcess._replace(t.Range, '\u3000', '');
      }
      if (keys.indexOf('3') >= 0) {
        var pf = null; try { pf = t.Range.ParagraphFormat; } catch (e) {}
        if (pf) {
          try { pf.SpaceBefore = 0; } catch (e2) {}
          try { pf.LineUnitBefore = 0; } catch (e3) {}
          try { pf.SpaceAfter = 0; } catch (e4) {}
          try { pf.LineUnitAfter = 0; } catch (e5) {}
          try { pf.CharacterUnitFirstLineIndent = 0; } catch (e6) {}
          try { pf.FirstLineIndent = 0; } catch (e7) {}
          try { pf.CharacterUnitLeftIndent = 0; } catch (e8) {}
          try { pf.LeftIndent = 0; } catch (e9) {}
          try { pf.CharacterUnitRightIndent = 0; } catch (e10) {}
          try { pf.RightIndent = 0; } catch (e11) {}
        }
      }
      return keys.length > 0;
    } catch (e12) { return false; }
  },

  /** 整体套用样式 */
  _styleToTable: function (t, styleName) {
    var sty = null;
    try { sty = Utils.getDoc().Styles.Item(styleName); } catch (e) {}
    var n = 0;
    TableProcess.eachOwnCell(t, function (cell) {
      try {
        var r = cell.Range;
        try { r.Style = sty || styleName; } catch (e2) {
          var paras = r.Paragraphs, pn = paras.Count;
          for (var p = 1; p <= pn; p++) { try { paras.Item(p).Style = sty || styleName; } catch (e3) {} }
        }
        n++;
      } catch (e4) {}
    });
    return n > 0;
  },

  /* ==================== 配置式统一执行（标书宏流程） ==================== */

  /**
   * 一次收集表格、一次分片，按收费版顺序应用所有已启用项。
   * opts 见 ui/table.html 的 collectPlan()；done(cur,total) 为可选回调。
   */
  runPlan: function (opts, done) {
    var doc = Utils.getDoc();
    if (!doc) { Utils.alert('请先打开一个文档。'); if (done) done(0, 0); return 0; }
    var tables = TableProcess.collect(opts);
    if (!tables.length) {
      Utils.alert(opts.scope === 'sel'
        ? '选区内没有找到符合条件的表格（或没有选中内容）。'
        : '文档中没有找到符合条件的表格。');
      if (done) done(0, 0);
      return 0;
    }
    var isStyleMode = (opts.mode === 'style');
    UI.batch(tables, function (t) {
      var ok = false;
      if (isStyleMode) {
        ok = TableProcess._styleToTable(t, opts.style);
      } else {
        var p = opts.props || {};
        // 顺序与收费版 doWork() 一致
        if (opts.borders) { if (TableProcess._borderToTable(t, opts.borders)) ok = true; }
        if (TableProcess._propsToTable(t, p)) ok = true;
        if (opts.firstRow) { if (TableProcess._firstRowToTable(t, opts.firstRow)) ok = true; }
        if (opts.shading) { if (TableProcess._shadeToTable(t, opts.shading)) ok = true; }
        if (opts.cellAlign) { if (TableProcess._alignToTable(t, opts.cellAlign)) ok = true; }
        if (opts.cellFont) { if (TableProcess._fontToTable(t, opts.cellFont)) ok = true; }
        if (opts.clean && opts.clean.length) { if (TableProcess._cleanToTable(t, opts.clean)) ok = true; }
      }
      return ok ? 1 : false;
    }, '表格批量处理', done);
    return tables.length;
  },

  /* ==================== 旧接口（保留兼容） ==================== */

  _setCellFont: function (cell, cfg) {
    var rng = null;
    try { rng = cell.Range; } catch (e) { return; }
    if (!rng) return;
    if (cfg.font) {
      try { rng.Font.Name = cfg.font; } catch (e2) {}
      try { rng.Font.NameFarEast = cfg.font; } catch (e3) {}
      try { rng.Font.NameAscii = cfg.font; } catch (e4) {}
    }
    if (cfg.size !== null && cfg.size !== undefined) { try { rng.Font.Size = cfg.size; } catch (e5) {} }
    var col = cfg.color;
    if (col !== null && col !== undefined) { try { rng.Font.Color = TableProcess.color(col); } catch (e6) {} }
    if (cfg.bold !== null && cfg.bold !== undefined) { try { rng.Font.Bold = (cfg.bold === true || cfg.bold === 1); } catch (e7) {} }
    if (cfg.italic !== null && cfg.italic !== undefined) { try { rng.Font.Italic = (cfg.italic === true || cfg.italic === 1); } catch (e8) {} }
    if (cfg.lsRule !== null && cfg.lsRule !== undefined) {
      try { rng.ParagraphFormat.LineSpacingRule = parseInt(cfg.lsRule, 10); } catch (e9) {}
      if (cfg.lsVal !== null && cfg.lsVal !== undefined) {
        var rule = parseInt(cfg.lsRule, 10);
        var pts = (rule === 5) ? parseFloat(cfg.lsVal) * 12 : parseFloat(cfg.lsVal);
        if (!isNaN(pts) && pts > 0) { try { rng.ParagraphFormat.LineSpacing = pts; } catch (e10) {} }
      }
    }
  },

  _setCellAlign: function (cell, cfg) {
    if (cfg.h !== null && cfg.h !== undefined) { try { cell.Range.ParagraphFormat.Alignment = parseInt(cfg.h, 10); } catch (e) {} }
    if (cfg.v !== null && cfg.v !== undefined) { try { cell.VerticalAlignment = parseInt(cfg.v, 10); } catch (e2) {} }
  },

  font: function (opts) {
    var tables = TableProcess.collect(opts);
    if (!tables.length) { Utils.alert('未找到符合条件的表格。'); return 0; }
    var regions = opts.regions;
    if (!regions) {
      var cfg = {
        font: opts.font || null,
        size: opts.size ? parseFloat(opts.size) : null,
        color: opts.color ? TableProcess.color(opts.color) : null,
        bold: opts.bold ? true : null,
        italic: opts.italic ? true : null,
        lsRule: null, lsVal: null
      };
      regions = { other: cfg, row1: null, col1: null };
    }
    UI.batch(tables, function (t) { return TableProcess._fontToTable(t, regions) ? 1 : false; }, '字体字号');
    return tables.length;
  },

  cellAlign: function (opts) {
    var tables = TableProcess.collect(opts);
    if (!tables.length) { Utils.alert('未找到符合条件的表格。'); return 0; }
    var regions = opts.regions;
    if (!regions) {
      var h = parseInt(opts.h, 10), v = parseInt(opts.v, 10);
      if (isNaN(h)) h = null;
      if (isNaN(v)) v = null;
      regions = { other: { h: h, v: v }, row1: null, col1: null };
    }
    UI.batch(tables, function (t) { return TableProcess._alignToTable(t, regions) ? 1 : false; }, '单元格对齐');
    return tables.length;
  },

  borders: function (opts) {
    var tables = TableProcess.collect(opts);
    if (!tables.length) { Utils.alert('未找到符合条件的表格。'); return 0; }
    UI.batch(tables, function (t) { return TableProcess._borderToTable(t, opts) ? 1 : false; }, '边框线条');
    return tables.length;
  },

  shading: function (opts) {
    var tables = TableProcess.collect(opts);
    if (!tables.length) { Utils.alert('未找到符合条件的表格。'); return 0; }
    UI.batch(tables, function (t) { return TableProcess._shadeToTable(t, opts) ? 1 : false; }, '底纹颜色');
    return tables.length;
  },

  /** 旧接口：opts.keys 字符串数组 1..7 */
  properties: function (opts) {
    var tables = TableProcess.collect(opts);
    if (!tables.length) { Utils.alert('未找到符合条件的表格。'); return 0; }
    var keys = opts.keys || [];
    if (!keys.length) { Utils.alert('请至少勾选一项表格属性。'); return 0; }
    var p = {
      align: null, widthMode: null, widthPt: opts.widthPt, cellMargin: null,
      autoFit: null, cancelHeight: false, allowBreak: false, textWrapNone: false
    };
    if (keys.indexOf('1') >= 0) p.align = parseInt(opts.align, 10);
    if (keys.indexOf('2') >= 0) p.widthMode = opts.widthMode || 'window';
    if (keys.indexOf('3') >= 0) {
      p.cellMargin = {
        top: opts.pad_top, bottom: opts.pad_bottom, left: opts.pad_left, right: opts.pad_right
      };
    }
    if (keys.indexOf('4') >= 0) p.autoFit = (opts.autofit === 'on') ? null : 'off';
    if (keys.indexOf('5') >= 0) p.cancelHeight = true;
    if (keys.indexOf('6') >= 0) p.allowBreak = true;
    if (keys.indexOf('7') >= 0) p.textWrapNone = true;
    UI.batch(tables, function (t) { return TableProcess._propsToTable(t, p) ? 1 : false; }, '表格属性');
    return tables.length;
  },

  _rowProps: function (tbl, cancelHeight, allowBreak) {
    var ok = 0;
    try {
      var rows = tbl.Rows, n = rows.Count;
      for (var i = 1; i <= n; i++) {
        try {
          var row = rows.Item(i);
          if (cancelHeight) row.HeightRule = 0;
          if (allowBreak) row.AllowBreakAcrossPages = true;
          ok++;
        } catch (e) {}
      }
    } catch (e2) {}
    if (ok > 0) return;
    // 降级：Rows 集合不可用 → 逐格取 Cell.Row，按 RowIndex 去重
    try {
      var cells = tbl.Range.Cells, m = cells.Count, last = -1;
      for (var j = 1; j <= m; j++) {
        var c = null; try { c = cells.Item(j); } catch (e3) { continue; }
        var ri = 0; try { ri = c.RowIndex; } catch (e4) { ri = 0; }
        if (!ri || ri === last) continue;
        last = ri;
        var r = null; try { r = c.Row; } catch (e5) { r = null; }
        if (!r) continue;
        try { if (cancelHeight) r.HeightRule = 0; if (allowBreak) r.AllowBreakAcrossPages = true; } catch (e6) {}
      }
    } catch (e7) {}
  },

  firstRowHeight: function (opts) {
    var tables = TableProcess.collect(opts);
    if (!tables.length) { Utils.alert('未找到符合条件的表格。'); return 0; }
    var h = parseFloat(opts.height);
    if (isNaN(h) || h <= 0) { Utils.alert('请输入有效数值（磅）。'); return false; }
    var fo = { mode: opts.mode, value: h };
    UI.batch(tables, function (t) { return TableProcess._firstRowToTable(t, fo) ? 1 : false; }, '首行高度');
    return tables.length;
  },

  _firstRowCells: function (tbl) {
    var out = [], seen = {};
    try {
      var cells = tbl.Range.Cells, n = cells.Count;
      for (var i = 1; i <= n; i++) {
        try {
          var c = cells.Item(i);
          var ri = c.RowIndex;
          if (ri !== 1) continue;
          var key = c.Range.Start;
          if (seen[key]) continue;
          seen[key] = true;
          out.push(c);
        } catch (e) {}
      }
    } catch (e2) {}
    if (out.length) return out;
    try {
      var cols = tbl.Columns.Count;
      for (var c2 = 1; c2 <= cols; c2++) {
        try {
          var cc = tbl.Cell(1, c2);
          var k2 = cc.Range.Start;
          if (!seen[k2]) { seen[k2] = true; out.push(cc); }
        } catch (e3) {}
      }
    } catch (e4) {}
    return out;
  },

  contentClean: function (opts) {
    var tables = TableProcess.collect(opts);
    if (!tables.length) { Utils.alert('未找到符合条件的表格。'); return 0; }
    var keys = opts.keys || [];
    if (!keys.length) { Utils.alert('请至少勾选一项。'); return 0; }
    UI.batch(tables, function (t) { return TableProcess._cleanToTable(t, keys) ? 1 : false; }, '内容清理');
    return tables.length;
  },

  _replace: function (rng, find, repl) {
    try {
      var f = rng.Find;
      f.ClearFormatting();
      try { f.Replacement.ClearFormatting(); } catch (e) {}
      f.MatchCase = false; f.MatchWholeWord = false; f.MatchWildcards = false;
      f.Forward = true; f.Wrap = 0;
      f.Text = find; f.Replacement.Text = repl;
      return !!f.Execute(find, false, false, false, false, false, true, 0, false, repl, 2);
    } catch (e2) { return false; }
  },

  _isBlankParagraph: function (para) {
    try {
      var t = String(para.Range.Text || '');
      return t.replace(/[\s\u3000\u00A0\r\x07\x0b\x0c]/g, '') === '';
    } catch (e) { return false; }
  },

  _deleteBlankRows: function (tbl) {
    var all = '';
    try { all = String(tbl.Range.Text || ''); } catch (e) { return; }
    if (!all) return;
    var suspicious = (all.indexOf('\r\r') >= 0) || (all.indexOf('\x0b\x0b') >= 0) ||
      (all.indexOf('\r\x0b\r') >= 0) || /(^|\x07)\r/.test(all);
    if (!suspicious) return;
    for (var r = 0; r < 6; r++) {
      var hit = false;
      if (TableProcess._replace(tbl.Range, '^l^l', '^p')) hit = true;
      if (TableProcess._replace(tbl.Range, '^p^l', '^p')) hit = true;
      if (TableProcess._replace(tbl.Range, '^l^p', '^p')) hit = true;
      if (TableProcess._replace(tbl.Range, '^p^p', '^p')) hit = true;
      if (!hit) break;
    }
    TableProcess.eachOwnCell(tbl, function (cell) {
      try {
        var paras = cell.Range.Paragraphs, left = paras.Count;
        for (var i = left; i >= 1; i--) {
          if (left <= 1) break;
          try {
            var para = paras.Item(i);
            if (para && TableProcess._isBlankParagraph(para)) {
              try { paras.Item(i).Range.Delete(); } catch (e) {}
              try { if (paras.Count < left) { left--; continue; } } catch (e2) {}
              if (i >= 2) {
                try {
                  var lc = paras.Item(i - 1).Range.Characters.Last;
                  var ct = String(lc.Text || '');
                  if (ct.charAt(0) === '\r') { lc.Delete(); left--; }
                } catch (e3) {}
              }
            }
          } catch (e4) {}
        }
      } catch (e5) {}
    });
  },

  applyStyle: function (opts) {
    if (!opts.style) { Utils.alert('请选择表格样式名称。'); return false; }
    var tables = TableProcess.collect(opts);
    if (!tables.length) { Utils.alert('未找到符合条件的表格。'); return 0; }
    UI.batch(tables, function (t) { return TableProcess._styleToTable(t, opts.style) ? 1 : false; }, '套用样式');
    return tables.length;
  }
};
