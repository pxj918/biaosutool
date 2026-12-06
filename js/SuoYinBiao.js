/* ============================================================
 * 评分索引表 - 页面逻辑（ES5，自包含）
 * ============================================================
 * 文件分工：
 *   suoyinbiao.html   —— 只放结构与样式（UI）
 *   本文件            —— 全部页面逻辑，由 html 末尾 <script src> 引入
 *   SuoYinBiao.js     —— 便捷功能里的入口，只负责跳转到上面这个 html
 *
 * 三步：
 *   ① 读取选中  —— 只接受「表格里同一列的多行」，1:1 渲染成卡片列表，
 *      每张卡右侧两个按钮「开始」「结束」；
 *   ② 标起止    —— 点按钮即在文档光标处插书签 索引表<表格序号>_<行号>_1 / _2，
 *      插完立刻读回页码显示在卡片上（给用户即时校验）；
 *   ③ 写回      —— 重新选中同一张表的同一列多行，逐格写入
 *      「预 + PAGEREF(开始) + 后 + 连接 + 预 + PAGEREF(结束) + 后」
 *      这五段默认「第 / 页 / 至 / 第 / 页」，可在面板的「页码样式」卡里改，
 *      跨页显示「第10页至第15页」，起止同页只显示「第10页」。
 *      改的只是域两边的文字，页码值仍由文档分页算出，不受影响。
 *
 * 环境约束与踩坑记录（改动前请先读）：
 *  - ES5 语法（var / function，无 class、let、const、箭头函数）；
 *  - Selection.Range 是**线性**范围：选一列时会连带覆盖相邻列单元格，
 *    因此必须按 RowIndex / ColumnIndex 过滤，绝不能按 Cells 顺序写
 *    （与 ui/xuhaochuli/numbering.js 同一套判定）；
 *  - Word/WPS 书签名只允许「字母 / 数字 / 下划线 / 汉字」，短横线非法，
 *    故命名固定用下划线：索引表2_5_1（第 2 张表第 5 行的开始页）。
 *    必须带表格序号：行号是表内行号，两张表都有第 5 行，而全文档不允许同名书签，
 *    不带表格序号会导致跨表串号（读取串页码、标记互相删除）；
 *  - 单元格 Range.End 处是 \x07 单元格结束标记，写入范围必须是
 *    [Start, End-1]，碰了 \x07 会把表格拆散；
 *  - 写入采用「从右往左」插入：每段都插在同一个位置 a 上，
 *    先插的内容被后插的顶到右边，这样位置 a 全程不变，无需重算偏移；
 *  - 书签不存在时 PAGEREF 域会显示「错误！未定义书签。」，
 *    因此写入前**实时**校验书签存在性，跳过缺失行；
 *    若被跳过的格子里残留着失效的域，一并清掉，不留错误提示；
 *  - 面板状态不落盘：书签本身就是唯一真源，每次「读取」时
 *    扫描文档里 索引表* 书签反推行绑定，关掉重开、明天再干都不会乱。
 * ============================================================ */
(function () {
  var PAGE_REF = 37;          // wdFieldPageRef
  var FIELD_EMPTY = -1;       // wdFieldEmpty（用完整域代码兜底）
  var PREFIX = '索引表';

  /*
   * 页码文本的五段：预[1] + 域 + 后[1] + 连接 + 预[2] + 域 + 后[2]
   *   默认「第 / 页 / 至 / 第 / 页」
   *   → 跨页「第10页至第15页」，起止同页「第10页」。
   * 面板上那排白框改的就是这五段；改的只是 PAGEREF 域两边的文字，
   * 页码值本身仍由文档分页算出，不受影响。
   */
  var FMT = { pre: '第', suf: '页', mid: '至', pre2: '第', suf2: '页' };
  var fullSame = false;       // 同页是否也写成「第10页至第10页」；默认按老行为只写一次
  var S_FIELD = { k: 's' };   // writeCell 里代表「开始页 PAGEREF 域」的占位
  var E_FIELD = { k: 'e' };   // 同上，结束页

  /*
   * 「选区读不到位置」的统一说法。
   * 底下会走到这一步的原因有五种（选不出起止格 / 读不到行列号 / 读不到行范围 /
   * 定位不到表格 / 选区内没有可用格），但对用户来说要做的事完全一样：
   * 重新选一次。所以合并成一句，既不啰嗦，也不拿具体技术原因去误导用户。
   */
  var MSG_SEL = '读不到选区位置，请重新选一次';
  /*
   * 书签名：索引表<表格序号>_<行号>_<1开始|2结束>，例如 索引表2_5_1。
   * 为什么必须带「表格序号」：行号是**表内**行号，同一文档两张表都有第 2 行，
   * 而 Word/WPS 全文档不允许同名书签 —— 只按行号命名会出两个问题：
   *   ① 读取第二张表时扫到第一张表的同名书签，把它的页码显示到第二张表上；
   *   ② 在第二张表标记时「先删同名再建」，会把第一张表的书签直接删掉。
   */
  var BM_RE = /^索引表(\d+)_(\d+)_([12])$/;
  // 清空用宽松匹配：新旧两种命名都能扫到（早期的 索引表1_1 也要能清干净）
  var CLEAR_RE = /^索引表[\d_]+$/;
  var ERR_RE = /错误|Error|未定义书签|Bookmark not defined|未找到引用源/i;

  /* 面板状态 */
  var S = {
    rows: [],      // 只放「本列有独立单元格、能填页码」的行：[{ r, text, s, e, field, err }]
    list: [],      // 渲染顺序（含合并行的分组标题条）：[{ row: <rows 里那一项> } | { sect: '文字' }]
    tableIdx: 0    // 当前表格在 doc.Tables 里的序号（1 起），书签命名与跨表校验都靠它
  };

  function $(id) { return document.getElementById(id); }

  /* ---------------- 文本 ---------------- */

  function esc(s) {
    return String(s === null || s === undefined ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  /**
   * 单元格文本清洗：去掉单元格结束标记 \x07、域代码、多余空白。
   * 域结构：\x13 代码 \x14 结果 \x15 —— 先剥「\x13…\x14」（只留结果），
   * 再剥没有结果的「\x13…\x15」，最后清残留标记。
   * 段落标记统一转成空格，保证内容完整读出不丢字。
   */
  function cleanCellText(t) {
    var s = String(t === null || t === undefined ? '' : t);
    s = s.replace(/\u0013[\s\S]*?\u0014/g, '');
    s = s.replace(/\u0013[\s\S]*?\u0015/g, '');
    s = s.replace(/[\u0014\u0015\u0007]/g, '');
    s = s.replace(/[\r\n\u000b\u000c]+/g, ' ');
    return s.replace(/\s+/g, ' ').trim();
  }

  /** 集合计数（兼容 .Count 是属性或方法两种情况，取不到返回 0） */
  function countNum(collection) {
    if (!collection) { return 0; }
    var n = null;
    try { n = collection.Count; } catch (e) { n = null; }
    if (typeof n === 'function') { try { n = n.call(collection); } catch (e2) { n = 0; } }
    n = Number(n);
    return (isNaN(n) || n < 0) ? 0 : n;
  }

  /* ---------------- 选区 / 表格定位 ---------------- */

  /** 在单元格集合里按字符位置找单元格（range.End 恰好落在末格内，故用 <= 右界） */
  function findCellByPos(cells, pos) {
    var n = countNum(cells);
    for (var i = 1; i <= n; i++) {
      var c = null;
      try { c = cells.Item(i); } catch (e) { continue; }
      if (!c) { continue; }
      var s = 0, e = 0;
      try { s = c.Range.Start; e = c.Range.End; } catch (e2) { continue; }
      if (pos >= s && pos <= e) { return c; }
    }
    return null;
  }

  /** 按字符位置找所在表格 */
  function ownerTable(doc, pos) {
    var n = countNum(doc.Tables);
    for (var i = 1; i <= n; i++) {
      var t = Utils.item(doc.Tables, i);
      if (!t) { continue; }
      var s = 0, e = 0;
      try { s = t.Range.Start; e = t.Range.End; } catch (e2) { continue; }
      if (pos >= s && pos < e) { return { tbl: t, idx: i }; }
    }
    return null;
  }

  /**
   * 按 RowIndex / ColumnIndex 判断这个格子是不是「就是第 r 行第 c 列那一格」。
   * merged=true 表示该坐标落在合并区里、但不是它的左上角 ——
   * 横向合并（整行分节行）和纵向合并（跨行）都会命中这种情况。
   * 读不到 RowIndex / ColumnIndex 的版本不做判断，一律当普通格子用。
   */
  function cellMergeState(cell, r, c) {
    var cr = 0, cc = 0, ok = true;
    try { cr = Number(cell.RowIndex) || 0; cc = Number(cell.ColumnIndex) || 0; } catch (e) { ok = false; }
    if (ok && cr >= 1 && cc >= 1 && (cr !== r || cc !== c)) { return { cell: cell, merged: true }; }
    return { cell: cell, merged: false };
  }

  /**
   * 取第 r 行第 c 列的单元格（多通道兜底 + 合并检测）。
   * 刻意不用 Cell(c, r) 这种参数对调的通道 —— 无法校验时会取错格子。
   * 返回 null 表示这个坐标**根本取不到格子**（合并区内的非左上角坐标，
   * 部分 WPS 版本就是返回 null），调用方应改用 rowCellCovering 反查。
   */
  function cellAt(tbl, r, c) {
    var cell = null;
    try { cell = tbl.Cell(r, c); } catch (e) { cell = null; }
    if (!cell) { try { cell = tbl.Rows.Item(r).Cells.Item(c); } catch (e2) { cell = null; } }
    if (!cell) { return null; }
    return cellMergeState(cell, r, c);
  }

  /**
   * 取「视觉上占着第 r 行第 c 列」的那个单元格。
   * 专门用于 tbl.Cell(r, c) 取不到的情况：合并区内的**非左上角坐标**，
   * 有些 WPS 版本直接返回 null（例如整行合并的分节行，按第 4 列去取就是 null），
   * 结果分节标题的文字丢了、只剩一句通用兜底提示。
   * 办法：拿这一行的全部格子，按各自 ColumnIndex 推出它覆盖的列区间，找出盖住 c 的那一个。
   * 顺带也兜住「普通格却取不到」的版本差异 —— 那种情况下它会被判回普通行、可以正常填。
   */
  function rowCellCovering(tbl, r, c) {
    var cells = null;
    try { cells = tbl.Rows.Item(r).Cells; } catch (e) { return null; }
    var n = countNum(cells);
    if (!n) { return null; }

    var cols = 1;
    try { cols = countNum(tbl.Columns) || 1; } catch (e2) {}

    var arr = [];
    for (var i = 1; i <= n; i++) {
      var cl = null;
      try { cl = Utils.item(cells, i); } catch (e3) { cl = null; }
      if (!cl) { continue; }
      var cc = 0;
      try { cc = Number(cl.ColumnIndex) || 0; } catch (e4) { cc = 0; }
      arr.push({ cell: cl, col: cc });
    }
    for (var k = 0; k < arr.length; k++) {
      var start = arr[k].col;
      if (start < 1) { continue; }
      // 本格覆盖到「下一个格子的起始列 - 1」；末格一直盖到表宽
      var end = (k + 1 < arr.length && arr[k + 1].col > start) ? (arr[k + 1].col - 1) : cols;
      if (c >= start && c <= end) { return arr[k].cell; }
    }
    return null;
  }

  /**
   * 取第 r 行第 c 列「真正能用」的单元格，取不到时按行内格子的列覆盖范围反查。
   * 读取和写入**必须走同一个函数**：否则在「Cell(r, c) 会返回 null」的版本上，
   * 读取靠反查收到了行、写入却没反查，两边算出的可填行数不一致，
   * 写入会被判成「选中的行数与列表不一致」而直接失败。
   * 返回 { cell, merged }；null 表示这个坐标在本列确实没有独立格子。
   */
  function resolveCell(tbl, r, c) {
    var at = cellAt(tbl, r, c);
    if (at) { return at; }
    var cov = rowCellCovering(tbl, r, c);
    return cov ? cellMergeState(cov, r, c) : null;
  }

  /** 两个单元格是不是同一个（按起始字符位置判断，用于识别横向合并） */
  function sameCell(a, b) {
    if (!a || !b) { return false; }
    var sa = -1, sb = -1;
    try { sa = a.Range.Start; } catch (e) { return false; }
    try { sb = b.Range.Start; } catch (e2) { return false; }
    return sa === sb;
  }

  /**
   * 单元格是否横向跨了多列（「（一）价格分」这类整行合并的分节行就是这样）。
   * 办法：从它的起始列往右试，若右边某一列取回来的还是同一个单元格，说明跨到了那一列。
   * 为什么必须判这个：合并单元格的 ColumnIndex 指向合并区左上角（通常是第 1 列），
   * 拿它当「用户选的是第几列」会误判成「跨了 N 列」，把整个选区拒掉。
   */
  function cellSpansColumns(tbl, cell, row, cols) {
    var s = 0;
    try { s = Number(cell.ColumnIndex) || 0; } catch (e) { return false; }
    if (s < 1) { return false; }
    for (var c = s + 1; c <= cols; c++) {
      var at = cellAt(tbl, row, c);
      if (at && at.cell && sameCell(at.cell, cell)) { return true; }
    }
    return false;
  }

  /**
   * 解析当前选区，返回 { c1, r1, r2, tbl, tableIdx } 或 { err: 提示 }。
   * 硬约束：必须是「表格里同一列的多行」。选中整表 / 跨列 / 不在表格内一律拒绝。
   */
  function analyzeSelection(doc) {
    // Utils.getSelection() 内部没包 try（它直接取 wps.WpsApplication().Selection），
    // 这里自己兜住，免得异常冒到外层变成一句难懂的「读取出错：xxx」。
    var sel = null;
    try { sel = Utils.getSelection(); } catch (e0) {}
    if (!sel) { return { err: '请选中插入页码列' }; }

    var rng = null;
    try { rng = sel.Range; } catch (e) {}
    if (!rng) { return { err: '请选中插入页码列' }; }

    var t = -1;
    try { t = sel.Type; } catch (e) {}
    if (t === 0 || t === 1) {  // wdSelectionNone / wdSelectionIP
      return { err: '请选中插入页码列' };
    }

    var inT = false;
    try { inT = !!rng.Information(12); } catch (e) {}   // wdWithInTable
    if (!inT) { return { err: '请选中插入页码列' }; }

    var sCell = null, eCell = null;
    try {
      var cells = rng.Cells;
      sCell = findCellByPos(cells, rng.Start);
      eCell = findCellByPos(cells, rng.End);
    } catch (e) {}
    if (!sCell || !eCell) {
      return { err: MSG_SEL };
    }

    // 行范围：首尾单元格所在行（即使是合并单元格，RowIndex 也是它所在的行）
    var r1, r2;
    try {
      r1 = Math.min(Number(sCell.RowIndex) || 0, Number(eCell.RowIndex) || 0);
      r2 = Math.max(Number(sCell.RowIndex) || 0, Number(eCell.RowIndex) || 0);
    } catch (e) {
      return { err: MSG_SEL };
    }
    if (r1 < 1 || r2 < r1) { return { err: MSG_SEL }; }

    var own = ownerTable(doc, rng.Start);
    if (!own) { return { err: MSG_SEL }; }

    var cols = 1;
    try { cols = countNum(own.tbl.Columns) || 1; } catch (e) {}

    /*
     * 定列：优先用起点单元格，起点落在「整行合并的分节行」上时改用终点单元格。
     * 不能直接拿合并单元格定列 —— 它的 ColumnIndex 指向合并区左上角（通常第 1 列），
     * 会误判成「跨了 N 列」而把整个选区拒掉，带分节行的表就完全用不了。
     * 首尾各自「不是合并行」时，两者必须同列，否则才是真的跨列选择。
     */
    var sCol = 0, eCol = 0;
    if (!cellSpansColumns(own.tbl, sCell, r1, cols)) {
      try { sCol = Number(sCell.ColumnIndex) || 0; } catch (e2) {}
    }
    if (!cellSpansColumns(own.tbl, eCell, r2, cols)) {
      try { eCol = Number(eCell.ColumnIndex) || 0; } catch (e3) {}
    }

    var c1 = sCol || eCol;
    if (!c1) {
      return { err: '选区首尾都在合并行上，请从数据行开始选' };
    }
    if (sCol >= 1 && eCol >= 1 && sCol !== eCol) {
      return { err: '只能选中同一列' };
    }

    return { c1: c1, r1: r1, r2: r2, tbl: own.tbl, tableIdx: own.idx };
  }

  /**
   * 检查格子里有没有「我们写的页码域」，以及域是否失效。
   * 失效判定以单元格可见文字为准（域结果会原样留在文字里，
   * 例如「第错误！未定义书签。页至第错误！未定义书签。页」）。
   */
  function inspectCell(cell) {
    var r = { field: 0, err: false };
    if (!cell) { return r; }
    try { r.field = countNum(cell.Range.Fields); } catch (e) { r.field = 0; }
    var t = '';
    try { t = cleanCellText(cell.Range.Text); } catch (e2) {}
    if (ERR_RE.test(t)) { r.err = true; }
    return r;
  }

  /* ---------------- 书签 ---------------- */

  /** 书签名：带表格序号，多张表才能各用各的（详见 BM_RE 处的说明） */
  function bmName(tableIdx, rowR, kind) {
    return PREFIX + tableIdx + '_' + rowR + '_' + (kind === 's' ? '1' : '2');
  }

  /** 列出文档中全部书签名（Item/Name 都不可用时返回 null） */
  function listBookmarkNames(doc) {
    var n = countNum(doc.Bookmarks);
    if (!n) { return null; }
    var out = [];
    for (var i = 1; i <= n; i++) {
      var b = Utils.item(doc.Bookmarks, i);
      if (!b) { continue; }
      try { out.push(String(b.Name)); } catch (e) {
        try { out.push(String(b.name)); } catch (e2) {}
      }
    }
    return out;
  }

  function bmExists(doc, name) {
    try { return !!doc.Bookmarks.Exists(name); } catch (e) {}
    try { if (doc.Bookmarks.Item(name)) { return true; } } catch (e2) {}
    // 兜底：Exists 与 Item 都不可用（个别 WPS 版本）时，扫一遍书签名
    var names = listBookmarkNames(doc);
    if (names) {
      for (var i = 0; i < names.length; i++) { if (names[i] === name) { return true; } }
    }
    return false;
  }

  function bmDelete(doc, name) {
    try { doc.Bookmarks.Item(name).Delete(); return true; } catch (e) {}
    try { doc.Bookmarks(name).Delete(); return true; } catch (e2) {}
    /* 兼容兜底：本地 JSA 环境里 Item(name) 有时取到对象但 Delete 静默失败，
       按数字下标遍历找到同名书签再删一次（收费版在线内核不需要，本地必须补）。 */
    try {
      var n = countNum(doc.Bookmarks);
      for (var i = 1; i <= n; i++) {
        var b = Utils.item(doc.Bookmarks, i);
        if (!b) { continue; }
        var nm = '';
        try { nm = String(b.Name); } catch (e3) { try { nm = String(b.name); } catch (e4) {} }
        if (nm !== name) { continue; }
        try { b.Delete(); } catch (e5) {}
        // 复查：名字没了才算删掉
        if (!bmExists(doc, name)) { return true; }
      }
    } catch (e6) {}
    return !bmExists(doc, name);
  }

  /**
   * 取「用户眼睛看到的页码」。
   *   Information(1) = wdActiveEndAdjustedPageNumber —— **显示页码**，
   *     受该节「起始页码 / 重新编号 / 页码格式」影响，和页脚里那个 PAGE 域显示的数字一致。
   *     标书基本都是封面目录不编号、正文从 1 开始，只有它才对得上。
   *   Information(3) = wdActiveEndPageNumber —— **物理页序**，从文档头数下来、永远单调递增。
   *     （ui/wzbgj/ylq.js 用的是 3，因为它要算「跨了多少页」，那个场景必须单调；
   *       这里正好相反，要的是「用户看到的页码」，所以优先 1、取不到再退回 3。）
   * 注意：这里只影响面板上的预览数字。真正写进单元格的是 PAGEREF 域，
   * 由 WPS 自己算，永远与该节页码格式一致，不受本函数影响。
   */
  function pageOf(doc, name) {
    var p = -1;
    var bm = null;
    try { bm = doc.Bookmarks.Item(name); } catch (e) {}
    if (!bm) {
      // 兜底：Item(name) 取不到时按数字下标找同名书签（本地 JSA 兼容）
      try {
        var n = countNum(doc.Bookmarks);
        for (var k = 1; k <= n; k++) {
          var b = Utils.item(doc.Bookmarks, k);
          if (!b) { continue; }
          var nm = '';
          try { nm = String(b.Name); } catch (e8) { try { nm = String(b.name); } catch (e9) {} }
          if (nm === name) { bm = b; break; }
        }
      } catch (e10) {}
    }
    try { p = bm ? Number(bm.Range.Start) : -1; } catch (e2) { p = -1; }
    if (p < 0) { return 0; }
    var r = null;
    try { r = doc.Range(p, p); } catch (e2) { return 0; }
    var shown = 0;
    try { shown = Number(r.Information(1)) || 0; } catch (e3) { shown = 0; }
    if (shown > 0) { return shown; }
    try { return Number(r.Information(3)) || 0; } catch (e4) { return 0; }
  }

  /*
   * 【为什么这里不再探测页眉页脚 / 页码格式】
   * 早先版本在读取时会摸一遍各节页眉页脚，用来在汇总条提示「文档未设页码 /
   * 页码格式不统一」。但实测发现：对从未使用过的页眉/页脚（如未开奇偶页
   * 时的偶数页页脚），WPS 会在访问 HeaderFooter::get_Range 时懒创建该对象，
   * 并记成一条撤销项「Create HeaderFooter in HeaderFooter::get_Range」，
   * 污染撤销栈（Ctrl+Z 第一次像没反应）。而这两句提示纯属锦上添花——
   * 写进单元格的是 PAGEREF 域，由 WPS 按文档自身页码格式计算，永远正确。
   * 权衡后整体移除，面板上显示的预览页码取自 Information(1)（显示页码），
   * 已与页脚 PAGE 域同源，绝大多数情况直接对得上。
   */

  /**
   * 扫描文档里属于「第 tableIdx 张表」的 索引表* 书签 → { 行号: { s: 页码, e: 页码 } }。
   * 双重把关，缺一不可：
   *   ① 书签名里带的表格序号必须等于 tableIdx；
   *   ② 书签锚点必须真的落在第 tableIdx 张表内。
   * 第 ② 步兜的是「在表格前后插入/删除了表格，表格序号整体漂移」——
   * 否则旧的「第 2 张表」页码会被显示到现在的第 2 张表（其实是另一张表）上。
   */
  function scanBookmarks(doc, tableIdx) {
    var out = {};
    var n = countNum(doc.Bookmarks);
    for (var i = 1; i <= n; i++) {
      var b = Utils.item(doc.Bookmarks, i);
      if (!b) { continue; }
      var nm = '';
      try { nm = String(b.Name); } catch (e) { try { nm = String(b.name); } catch (e2) { continue; } }
      var m = BM_RE.exec(nm);
      if (!m || parseInt(m[1], 10) !== tableIdx) { continue; }

      var pos = -1;
      try { pos = Number(b.Range.Start); } catch (e3) { continue; }
      var own = ownerTable(doc, pos);
      if (!own || own.idx !== tableIdx) {
        own = ownerTable(doc, pos - 1);   // 锚点正好压在表尾标记上时往前一格再试
        if (!own || own.idx !== tableIdx) { continue; }
      }

      var r = parseInt(m[2], 10);
      if (!out[r]) { out[r] = { s: 0, e: 0 }; }
      out[r][m[3] === '1' ? 's' : 'e'] = pageOf(doc, nm);
    }
    return out;
  }

  /** 把书签页码灌回面板行状态（只认当前这张表的书签） */
  function applyBookmarks(doc) {
    var map = scanBookmarks(doc, S.tableIdx);
    for (var i = 0; i < S.rows.length; i++) {
      var row = S.rows[i];
      var hit = map[row.r];
      row.s = hit ? (hit.s || 0) : 0;
      row.e = hit ? (hit.e || 0) : 0;
    }
  }

  /* ---------------- 渲染 ---------------- */

  /** 空态：骨架行（形状与真实行完全一致，让用户先看清结构）+ 一句引导 */
  function renderEmpty() {
    var h = '';
    for (var i = 0; i < 3; i++) {
      var w1 = (i === 1) ? 46 : 70;
      var w2 = (i === 1) ? 30 : 42;
      h += '<div class="row">' +
             '<div class="rc c-nm">' +
               '<div class="sk" style="width:' + w1 + '%"></div>' +
               '<div class="sk" style="width:' + w2 + '%"></div>' +
             '</div>' +
             '<div class="rc c-op"><div class="skb"></div><div class="skb"></div></div>' +
           '</div>';
    }
    h += '<div class="empty">还没有读取内容<br>' +
         '在文档里选中索引表的一列多行<br>' +
         '点上方「重新读取选中」</div>';
    $('pvWrap').innerHTML = h;
  }

  /* ---------------- 页码文本：面板预览与写入文档共用同一套拼接 ---------------- */

  /**
   * 页码文本的分段 —— 全流程唯一定义处，预览与写入都从这里取。
   * 数组元素只有两种：字符串（要写的文字）、S_FIELD / E_FIELD（页码域占位）。
   *
   * 起止同页只留前半段；后缀优先取前段，前段为空则退回后段 ——
   * 否则「第*–*页」这种把「页」写在后段后面的样式，同页会漏成「第18」。
   * 这条规则以前在 fmtText 和 writeCell 里各写一遍，改一处忘另一处就会
   * 出现"面板显示对、写进文档少字"的偏差，所以收到这里统一。
   */
  function fmtParts(samePage) {
    var f = FMT;
    if (samePage && !fullSame) {
      return [f.pre, S_FIELD, (f.suf || f.suf2)];
    }
    return [f.pre, S_FIELD, f.suf, f.mid, f.pre2, E_FIELD, f.suf2];
  }

  /** 面板预览用：把域占位换成真实页码 */
  function fmtText(s, e) {
    var parts = fmtParts(s === e), out = '';
    for (var i = 0; i < parts.length; i++) {
      var p = parts[i];
      if (p === S_FIELD) { out += s; }
      else if (p === E_FIELD) { out += e; }
      else { out += p; }
    }
    return out;
  }

  /** 页码区间文本：没有 s/e（未标记）时返回空 */
  function rngText(row) {
    if (!row.s || !row.e) { return ''; }
    return fmtText(row.s, row.e);
  }

  /** 行状态文本 + 颜色档位 */
  function statusOf(row) {
    if (row.err) { return { t: '页码已失效，需重新标记', c: 'bad' }; }
    if (!row.s && !row.e) { return { t: '未标记', c: 'mut' }; }
    if (row.s && !row.e) { return { t: '缺结束页', c: 'mut' }; }
    if (!row.s && row.e) { return { t: '缺开始页', c: 'mut' }; }
    return { t: (row.field ? '已写入 ' : '已标记 ') + rngText(row), c: 'ok' };
  }

  function render() {
    if (!S.list.length) { renderEmpty(); renderSum(); return; }

    var h = '';
    for (var i = 0; i < S.list.length; i++) {
      var it = S.list[i];
      // 合并行 → 不可操作的分组标题条
      if (it.sect !== undefined) {
        h += '<div class="sect">' + esc(it.sect) + '</div>';
        continue;
      }
      var row = it.row;
      var st = statusOf(row);
      h += '<div class="row">';
      h +=   '<div class="rc c-nm">';
      h +=     '<div class="tx">' + (row.text ? esc(row.text) : '<span class="mut">（本列为空）</span>') + '</div>';
      h +=     '<div class="st ' + st.c + '">' + esc(st.t) + '</div>';
      h +=   '</div>';
      h +=   '<div class="rc c-op">';
      h +=     '<button type="button" class="mk' + (row.s ? ' on' : '') +
               '" data-act="s" data-r="' + row.r + '">开始</button>';
      h +=     '<button type="button" class="mk' + (row.e ? ' on' : '') +
               '" data-act="e" data-r="' + row.r + '">结束</button>';
      h +=   '</div>';
      h += '</div>';
    }
    $('pvWrap').innerHTML = h;
    renderSum();
  }

  /** 底部进度汇总（与写入按钮同处一区） */
  function renderSum() {
    var sum = $('sum');
    var btn = $('btnWrite');
    if (!S.rows.length) {
      sum.textContent = '还没有读取内容';
      btn.disabled = true;
      return;
    }
    btn.disabled = false;
    var marked = 0, bad = 0;
    for (var i = 0; i < S.rows.length; i++) {
      if (S.rows[i].s && S.rows[i].e) { marked++; }
      if (S.rows[i].err) { bad++; }
    }
    var s = '已读取 ' + S.rows.length + ' 行 · 已标记 <b>' + marked + '</b> / ' + S.rows.length;
    if (bad) { s += ' · <span class="bad">' + bad + ' 行页码失效</span>'; }
    sum.innerHTML = s;
  }

  /* ---------------- ① 读取选中 ---------------- */

  /**
   * silent=true 用于「打开面板时自动读一次」。
   * 这时用户很可能压根还没选内容 —— 这是正常状态，空态那几行引导已经说明了该怎么做，
   * 再弹一条「请选中插入页码列」纯属打扰。所以自动读取一律静默失败，
   * 只有用户主动点「重新读取选中」时才把失败原因报出来。
   */
  function readSelection(silent) {
    /* 读取失败必须清空旧列表并重绘：否则面板仍显示上一次的结果，
       「写入选中单元格」对着的是陈旧状态 */
    function resetState() { S.rows = []; S.list = []; S.tableIdx = 0; render(); }
    var doc = Utils.getDoc();
    if (!doc) {
      if (!silent) { reportStatus('error', '请先打开一个文档'); }
      resetState();
      return false;
    }

    var info = analyzeSelection(doc);
    if (info.err) {
      if (!silent) { reportStatus('warn', info.err); }
      resetState();
      return false;
    }

    /*
     * 逐行分流：
     *   · 本列有独立格子的行 → 进 rows（可标记、可写入），并生成卡片；
     *   · 合并行（「（一）价格分」这类整行合并的分节行、以及被纵向合并覆盖的行）
     *     在本列没有独立格子，页码写不进去（硬写会盖掉分节标题）→ 只进 list，
     *     渲染成一条不可操作的分组标题条，让列表结构和文档一一对应。
     *
     * r = 该格子在表格中的绝对行号，只用于书签命名（索引表<表格序号>_<行号>_<1|2>），
     *     必须保持稳定 —— 否则用户改选范围时，旧书签会绑到别的行上。
     *     面板不显示行号：绝对行号含表头，会与用户表里的「序号」列差 1 行，显示反而误导。
     * 写入时用同一套过滤规则取目标格子，两侧的「可填行数」口径自然一致。
     */
    var rows = [], list = [];
    for (var r = info.r1; r <= info.r2; r++) {
      var at = resolveCell(info.tbl, r, info.c1);

      if (!at || at.merged) {
        // 合并行：本列没有独立格子，页码写不进去（硬写会覆盖掉分节标题）。
        // 分组标题条**原样显示该合并格的文字**，不要用一句通用话糊弄。
        var sectTx = '';
        if (at && at.cell) { try { sectTx = cleanCellText(at.cell.Range.Text); } catch (e) {} }
        var vert = false;   // 纯纵向合并（被上方格子盖住）才用兜底文案
        if (at && at.cell) { try { vert = (Number(at.cell.RowIndex) || r) < r; } catch (e2) {} }
        list.push({ sect: sectTx || (vert ? '（本行与上方单元格合并）' : '（本行为合并单元格）') });
        continue;
      }

      var row = { r: r, text: '', s: 0, e: 0, field: 0, err: false };
      try { row.text = cleanCellText(at.cell.Range.Text); } catch (e3) {}
      var ins = inspectCell(at.cell);
      row.field = ins.field;
      row.err = ins.err;
      rows.push(row);
      list.push({ row: row });
    }
    if (!rows.length) {
      if (!silent) { reportStatus('warn', '选中的都是合并行，没有可填的'); }
      resetState();
      return false;
    }

    S.rows = rows;
    S.list = list;
    S.tableIdx = info.tableIdx;

    applyBookmarks(doc);
    render();
    UIStatus.reset();
    return true;
  }

  /* ---------------- ② 标起止：插入 / 更新书签 ---------------- */

  function findRow(r) {
    for (var i = 0; i < S.rows.length; i++) { if (S.rows[i].r === r) { return S.rows[i]; } }
    return null;
  }

  function doMark(rowR, kind) {
    var doc = Utils.getDoc();
    if (!doc) { reportStatus('error', '请先打开一个文档'); return; }

    var sel = null;
    try { sel = Utils.getSelection(); } catch (e0) {}
    var rng = null;
    if (sel) { try { rng = sel.Range; } catch (e) {} }
    if (!rng) { reportStatus('error', '插入书签失败，请把光标放到正文里再试'); return; }

    var name = bmName(S.tableIdx, rowR, kind);
    var pos = rng.Start;

    // 同名书签先删后建 = 覆盖到新位置（引用了它的页码域会自动跟随）。
    // 书签名带表格序号 + 行号，所以只会覆盖「同一张表同一行同一端」的书签，
    // 重复点绝不会多出一个书签，也绝不会误删别的表 / 别的行的标记。
    var replaced = bmExists(doc, name);
    if (replaced) { bmDelete(doc, name); }

    /* 加书签：多通道 + 加后验证。本地 JSA 里 Add(name, range) 常按"签名不符"失败，
       而 Selection.Bookmarks.Add(name) 用当前选区最稳；每条通道加完都回读确认，
       避免"调用没报错但书签没建"导致后续写入判定无书签。 */
    var ok = false;
    try {
      doc.Bookmarks.Add(name, doc.Range(pos, pos));
      ok = bmExists(doc, name);
    } catch (e) {}
    if (!ok) {
      try {
        sel.SetRange(pos, pos);
        sel.Bookmarks.Add(name);
        ok = bmExists(doc, name);
      } catch (e2) {}
    }
    if (!ok) { try { doc.Bookmarks.Add(name, pos); ok = bmExists(doc, name); } catch (e3) {} }
    if (!ok) { try { doc.Bookmarks.Add(name); ok = bmExists(doc, name); } catch (e4) {} }
    if (!ok) { try { sel.Bookmarks.Add(name); ok = bmExists(doc, name); } catch (e5) {} }
    if (!ok) {
      reportStatus('error', '插入书签失败，请把光标放到正文里再试');
      return;
    }

    var pg = pageOf(doc, name);
    var row = findRow(rowR);
    if (row) { if (kind === 's') { row.s = pg; } else { row.e = pg; } }
    render();

    // 标记过程的反馈交给卡片本身（未标记 / 已标记 + 页码），底部状态栏保持干净；
    // 只有「页码没读出来」这种异常才提示，否则每次点开始 / 结束都刷一条没有必要。
    if (!pg) {
      reportStatus('warn', '页码读不出来，请点「重新读取选中」重试');
    } else {
      UIStatus.reset();
    }
  }

  /* ---------------- ③ 写回：把页码域写进选中单元格 ---------------- */

  function insertTextAt(doc, pos, text) {
    if (!text) { return true; }
    /* 本地 JSA 对「零长 Range 赋 Text」常静默失败：InsertBefore 是本项目多处
       （NumberProcess/HeadingNumber）已验证可靠的插入方式，提到第一位。 */
    try { doc.Range(pos, pos).InsertBefore(text); return true; } catch (e) {}
    try { doc.Range(pos, pos).Text = text; return true; } catch (e2) {}
    try { doc.Range(pos, pos).InsertAfter(text); return true; } catch (e3) {}
    try {
      var s = Utils.getSelection();
      s.SetRange(pos, pos);
      s.TypeText(text);
      return true;
    } catch (e4) {}
    return false;
  }

  /** 域代码里有没有 \h（插入为超链接）开关；读不到代码时不妄下判断 */
  function fieldHasH(f) {
    var code = '';
    try { code = String(f.Code.Text || ''); } catch (e) { return true; }
    return code.indexOf('\\h') >= 0;
  }

  /**
   * 插入「页码引用」域，且必须带 \h 开关。
   * 为什么要 \h：PAGEREF 书签名 只显示页码、不是超链接，Ctrl+点击跳不过去；
   * PAGEREF 书签名 \h 才是「显示页码 + 超链接」——手动插交叉引用时勾了
   * 「插入为超链接」就是它。用类型参数建域时不会自动带上，必须自己补。
   *
   * 三条通道依次试，哪条成了用哪条：
   *   ① Selection.InsertCrossReference(书签, 页码, 名, 插入为超链接) —— 与手动操作同源，
   *      天然带 \h；用创建前后 doc.Fields 数量变化来确认真的建成了（防止静默失败留个空格子）；
   *   ② Fields.Add(类型=页码引用) → 再把 \h 补进域代码；
   *   ③ Fields.Add(类型=空域, 完整域代码) —— 代码里已含 \h。
   */
  function insertFieldAt(doc, pos, bm) {
    /* 域通道优先：本地 JSA 里 doc.Fields.Count 常读成 0/不变，收费版用
       「Count 变化」判断交叉引用是否成功会误判失败→再插一次→一个格子两个域
       显示错乱。改为先用 Fields.Add 建域（返回值可直接判定），失败才退回交叉引用。 */
    var f = null;
    try { f = doc.Fields.Add(doc.Range(pos, pos), PAGE_REF, bm, true); } catch (e2) {}
    if (!f) {
      try { f = doc.Fields.Add(doc.Range(pos, pos), FIELD_EMPTY, ' PAGEREF ' + bm + ' \\h ', true); } catch (e3) {}
    }
    if (f) {
      if (!fieldHasH(f)) {
        var code0 = '';
        try { code0 = String(f.Code.Text || ''); } catch (e4) { code0 = ''; }
        if (code0) {
          try {
            f.Code.Text = ' PAGEREF ' + bm + ' \\h ';
            var code1 = '';
            try { code1 = String(f.Code.Text || ''); } catch (e5) { code1 = ''; }
            if (code1.indexOf('PAGEREF') < 0) { f.Code.Text = code0; }
          } catch (e6) {}
        }
      }
      try { f.Update(); } catch (e7) {}
      return true;
    }

    // 交叉引用兜底（天然带 \h）；用 Fields.Count 变化确认，读不到就认调用本身
    try {
      var sel = Utils.getSelection();
      sel.SetRange(pos, pos);
      sel.InsertCrossReference(2, 7, bm, true);   // wdRefTypeBookmark / wdPageNumber / 插入为超链接
      return true;
    } catch (e) {}
    return false;
  }

  /** 清掉格内已有的域与内容，保留单元格格式 */
  function clearCell(cell) {
    try {
      var flds = cell.Range.Fields;
      for (var k = countNum(flds); k >= 1; k--) {
        try { Utils.item(flds, k).Delete(); } catch (e) {}
      }
    } catch (e) {}
    try { cell.Range.Text = ''; return true; } catch (e2) { return false; }
  }

  /**
   * 往单元格里写「预 + [开始页] + 后 + 连接 + 预 + [结束页] + 后」。
   * 分段直接取 fmtParts()，与面板预览同源，不会出现"显示的和写的不一样"。
   * 反向插入：每段都插在同一个位置 a，先插的被后插的顶到右边，
   * 位置 a 全程不变，无需重算偏移。
   * 空字符串直接跳过 —— 用户把某一段清空，就等于不要这段字。
   */
  function writeCell(doc, cell, nameS, nameE, samePage) {
    if (!clearCell(cell)) { return false; }
    var a = 0;
    try { a = cell.Range.Start; } catch (e) { return false; }

    var parts = fmtParts(samePage);
    for (var i = parts.length - 1; i >= 0; i--) {
      var p = parts[i];
      if (p === S_FIELD) {
        if (!insertFieldAt(doc, a, nameS)) { return false; }
      } else if (p === E_FIELD) {
        if (!insertFieldAt(doc, a, nameE)) { return false; }
      } else if (p) {
        if (!insertTextAt(doc, a, p)) { return false; }
      }
    }
    return true;
  }

  function writeBack() {
    var doc = Utils.getDoc();
    if (!doc) { reportStatus('error', '请先打开一个文档'); return; }
    if (!S.rows.length) { reportStatus('warn', '请先读取选中内容', '未执行'); return; }

    var info = analyzeSelection(doc);
    if (info.err) { reportStatus('warn', info.err); return; }
    if (info.tableIdx !== S.tableIdx) {
      reportStatus('warn', '选中的不是同一张表格，请重新选');
      return;
    }
    // 目标单元格：用与读取时**完全相同**的过滤规则（同一个 resolveCell），
    // 这样「可填行数」两边口径一致，含分节行的表也能正常校验。
    var targets = [];
    for (var r = info.r1; r <= info.r2; r++) {
      var at = resolveCell(info.tbl, r, info.c1);
      if (!at || at.merged) { continue; }
      targets.push({ r: r, cell: at.cell });
    }
    if (targets.length !== S.rows.length) {
      reportStatus('warn', '选中的行数与列表不一致（' + targets.length + ' / ' + S.rows.length + '）');
      return;
    }

    var written = 0, cleaned = 0;
    var noBm = 0, noPage = 0, failWrite = 0;
    var orderSame = true;
    for (var i = 0; i < S.rows.length; i++) {
      var src = S.rows[i], tgt = targets[i];
      if (tgt.r !== src.r) { orderSame = false; }

      var nameS = bmName(S.tableIdx, src.r, 's'), nameE = bmName(S.tableIdx, src.r, 'e');
      // 实时校验书签，避免写进去变成「错误！未定义书签。」
      if (!bmExists(doc, nameS) || !bmExists(doc, nameE)) {
        // 上一次写的域可能已失效，顺手清掉，不留错误提示
        var ins = inspectCell(tgt.cell);
        if (ins.err) { if (clearCell(tgt.cell)) { cleaned++; } }
        noBm++;
        continue;
      }

      var pgS = pageOf(doc, nameS), pgE = pageOf(doc, nameE);
      if (!pgS || !pgE) { noPage++; continue; }

      if (writeCell(doc, tgt.cell, nameS, nameE, pgS === pgE)) { written++; }
      else { failWrite++; }
    }

    // 写入后按目标格的真实状态回填：有域=已写入，域失效=显示红色提示
    for (var q = 0; q < S.rows.length; q++) {
      var ins2 = inspectCell(targets[q].cell);
      S.rows[q].field = ins2.field;
      S.rows[q].err = ins2.err;
    }
    render();

    // 跳过的行按「原因 + 条数」汇总，不报表格内部行号 ——
    // 面板上本来就不显示行号，报出来用户对不上，只会更糊涂。
    // 具体是哪几行，看卡片上的状态（「未标记」「缺结束页」）就能找到。
    var why = [];
    if (noBm) { why.push(noBm + ' 行未标好书签'); }
    if (noPage) { why.push(noPage + ' 行页码读不到'); }
    if (failWrite) { why.push(failWrite + ' 行写入失败'); }

    var msg = '已写入 ' + written + ' 行';
    if (why.length) { msg += '，跳过 ' + why.join('、'); }
    if (cleaned) { msg += '，并清理了 ' + cleaned + ' 处失效页码'; }
    if (!orderSame && written) { msg += '。注意：行位置与上次不同，已按顺序逐行对应'; }
    if (written && !why.length) { reportStatus('done', msg); }
    else if (written) { reportStatus('warn', msg); }
    else { reportStatus('error', msg + '。请先给每行标好开始和结束'); }
  }

  /* ---------------- 清空已关联页码 ----------------
   * 刻意不用 Utils.confirm（wps.Api.MsgBox 在部分 WPS 环境不弹窗或返回非 6，
   * 会导致「点了没反应」），改成页面内的居中模态弹窗：点「清空已关联页码」先统计，
   * 有书签才弹窗，点「确认清空」才真删，取消 / 点遮罩 / Esc 都能退出。
   * 删除前先列清单，删除后再复查一次，把真实结果（删了几个、还剩几个）报给用户。
   * ---------------- */

  var pendingClear = null;   // 待确认删除的书签名数组

  /** 收集本文档中由本功能创建的书签名（含早期旧命名，方便一次清干净） */
  function collectOurBookmarks(doc) {
    var hit = [];
    var names = listBookmarkNames(doc);
    if (names && names.length) {
      for (var i = 0; i < names.length; i++) { if (CLEAR_RE.test(names[i])) { hit.push(names[i]); } }
      return hit;
    }
    // 兜底：书签集合枚举不可用时，用面板已知的表格序号 + 行号逐个探测
    for (var k = 0; k < S.rows.length; k++) {
      var r = S.rows[k].r;
      var n1 = bmName(S.tableIdx, r, 's'), n2 = bmName(S.tableIdx, r, 'e');
      if (bmExists(doc, n1)) { hit.push(n1); }
      if (bmExists(doc, n2)) { hit.push(n2); }
    }
    return hit;
  }

  function showConfirm(html) {
    $('cfmTx').innerHTML = html;
    $('cfmMask').style.display = 'flex';
    // 焦点落在「取消」上：误按回车不会直接清空
    try { $('btnCancelClear').focus(); } catch (e) {}
  }

  function hideConfirm() {
    $('cfmMask').style.display = 'none';
    pendingClear = null;
  }

  /** 第一步：统计后进入确认态 */
  function requestClear() {
    hideConfirm();
    var doc = Utils.getDoc();
    if (!doc) { reportStatus('error', '请先打开一个文档'); return; }

    var hit = collectOurBookmarks(doc);
    if (!hit.length) { reportStatus('warn', '没有可清空的页码'); return; }
    pendingClear = hit;
    // 弹窗里把「删多少个、删完会怎样」一次讲清，用户不用猜。
    showConfirm('将删除本文档中 ' + hit.length + ' 个由本功能创建的书签，' +
                '已写入的页码会变成「错误！未定义书签」。');
  }

  /** 第二步：确认删除，删除后复查并如实反馈 */
  function doClear() {
    var doc = Utils.getDoc();
    if (!doc) { reportStatus('error', '请先打开一个文档'); hideConfirm(); return; }

    var hit = pendingClear || [];
    hideConfirm();
    if (!hit.length) { reportStatus('warn', '没有可清空的页码'); return; }

    /* 校验都过了，真正开始删书签：开弹窗（档案 bjgn.index）
       档案是给「写入单元格」配的（ok = 索引已写入），清空必须整套换掉，
       否则清空成功会报「索引已写入」—— 与实际做的动作相反。 */
    UITask.start('bjgn.index', {
      running: '正在清空已关联页码…',
      stage: '正在删除书签…',
      ok: '已清空已关联页码',
      warn: '清空完成（有提示）',
      fail: '清空失败'
    });

    var del = 0;
    for (var j = 0; j < hit.length; j++) { if (bmDelete(doc, hit[j])) { del++; } }
    for (var k = 0; k < S.rows.length; k++) { S.rows[k].s = 0; S.rows[k].e = 0; }
    render();

    var left = collectOurBookmarks(doc).length;
    if (left) {
      reportStatus('warn', '已删 ' + del + ' 个，还有 ' + left + ' 个没删掉，请手动清理');
    } else if (del === 0) {
      reportStatus('error', '一个都没删掉，请手动清理');
    } else {
      reportStatus('done', '已清空已关联页码');
    }
  }

  /* ---------------- 撤销 ----------------
   * 撤销项的粒度是「一次用户操作」，每次点开始 / 结束都是一次独立操作，
   * 而 UndoRecord 只有 StartCustomRecord / EndCustomRecord 一对方法，
   * 只能把「一段代码执行期间」的操作合成一条，**无法跨多次点击合并**。
   * （唯一能跨点击合并的办法是让自定义记录一直开着不关，但那样用户在这期间
   *   自己打字、改文档也会被卷进同一条撤销，Ctrl+Z 会连手打的字一起撤掉，故不采用。）
   * 所以这里只做能做到的事：给每次点击的撤销项起个看得懂的名字，
   * 让撤销列表不至于显示成一堆底层操作。
   * 若本机 WPS 的 UndoRecord 不可用，StartCustomRecord 会抛异常被吞掉，
   * 操作照常可撤销，只是退回「无名字的独立撤销项」，不会报错、不会影响功能。
   * ---------------- */

  /** 把一次操作包进「命名撤销记录」 */
  function undoWrap(name, fn) {
    var rec = null;
    try {
      rec = Utils.getApplication().UndoRecord;
      rec.StartCustomRecord(name);
    } catch (e) { rec = null; }
    try {
      fn();
    } finally {
      if (rec) { try { rec.EndCustomRecord(); } catch (e2) {} }
    }
  }

  /** 该行在卡片列表中的顺序（1 起），只用于撤销项命名 */
  function ordinalOf(r) {
    for (var i = 0; i < S.rows.length; i++) { if (S.rows[i].r === r) { return i + 1; } }
    return 0;
  }

  
/* 统一上报：弹窗（任务已开时）+ 页面内状态区（始终）。
   kind = done | warn | error；没开任务时 UITask 那边是空操作。 */
function reportStatus(kind, msg, title) {
  var plain = String(msg == null ? '' : msg);
  /* 弹窗走 textContent（换行交给 CSS），状态区走 innerHTML（要转义） */
  try { UITask[kind](plain, title); } catch (e1) {}
  try {
    UIStatus[kind](plain.replace(/&/g, '&amp;').replace(/</g, '&lt;')
                        .replace(/>/g, '&gt;').replace(/\n/g, '<br>'));
  } catch (e2) {}
}

/* ---------------- 页码样式卡 ---------------- */

  var SLOT_MAP = { sPre: 'pre', sSuf: 'suf', sMid: 'mid', sPre2: 'pre2', sSuf2: 'suf2' };
  var SLOT_IDS = ['sPre', 'sSuf', 'sMid', 'sPre2', 'sSuf2'];
  var fmtOpen = false;        // 是否展开；默认收起，只占一行，纵向空间留给条目列表

  /* 四套现成写法。模板标签用固定页码 12/15 生成，不随当前样式变，
     所以「第12页至第15页」这类标签永远显示成品，用户点的是结果、不是语法。 */
  var TPLS = [
    { pre: '第', suf: '页', mid: '至',     pre2: '第', suf2: '页' },
    { pre: 'P',  suf: '',  mid: '-',      pre2: 'P',  suf2: ''  },
    { pre: '第', suf: '',  mid: '\u2013', pre2: '',   suf2: '页' },
    { pre: '',   suf: '',  mid: '-',      pre2: '',   suf2: ''  }
  ];

  function sameFmt(t) {
    return t.pre === FMT.pre && t.suf === FMT.suf && t.mid === FMT.mid &&
           t.pre2 === FMT.pre2 && t.suf2 === FMT.suf2;
  }

  function tplLabel(t) {
    return t.pre + '12' + t.suf + t.mid + t.pre2 + '15' + t.suf2;
  }

  /** 把 FMT 回填到白框，并刷新「同页 → …」与收起时的样式摘要。
   *  白框宽度由 CSS 的 7 等分决定（不按字数伸缩），这里只管填值。 */
  function syncFmt() {
    for (var i = 0; i < SLOT_IDS.length; i++) {
      $(SLOT_IDS[i]).value = FMT[SLOT_MAP[SLOT_IDS[i]]];
    }
    syncFmtPreview();
  }

  function syncFmtPreview() {
    $('fmSame').textContent = fmtText(12, 12);
    $('fmtSum').textContent = fmtText(12, 15);
  }

  /** 展开 / 收起。收起后只留一行标题，列表拿回纵向空间。
   *  卡头右侧的「展开 / 收起」文字跟着切换，让用户知道这里可以点。 */
  function setFmtOpen(open) {
    fmtOpen = !!open;
    $('fmtHd').className = 'pf-hd' + (fmtOpen ? ' open' : '');
    $('fmtBody').className = 'pf-body' + (fmtOpen ? '' : ' off');
    $('pfTg').textContent = fmtOpen ? '收起' : '展开';
  }

  function renderTpl() {
    var h = '';
    for (var i = 0; i < TPLS.length; i++) {
      h += '<button type="button" class="pf-tpl' + (sameFmt(TPLS[i]) ? ' on' : '') +
           '" data-fmt="' + i + '">' + esc(tplLabel(TPLS[i])) + '</button>';
    }
    $('tplRow').innerHTML = h;
  }

  /** 样式变了：刷新示例、模板高亮，以及列表里的「已写入 …」 */
  function afterFmtChange() {
    syncFmtPreview();
    renderTpl();
    render();
  }

  function bindFmt() {
    for (var i = 0; i < SLOT_IDS.length; i++) {
      (function (el) {
        el.oninput = function () {
          FMT[SLOT_MAP[el.id]] = el.value;
          afterFmtChange();
        };
        // 失焦抹掉首尾空白，免得「 第」这种看不见的差异写进文档
        el.onblur = function () {
          var v = el.value.replace(/^\s+|\s+$/g, '');
          if (v !== el.value) {
            el.value = v;
            FMT[SLOT_MAP[el.id]] = v;
            afterFmtChange();
          }
        };
      })($(SLOT_IDS[i]));
    }

    $('ckFull').onchange = function () {
      fullSame = !!this.checked;
      $('tglFull').className = 'pf-tgl' + (fullSame ? ' on' : '');
      afterFmtChange();
    };

    $('tplRow').onclick = function (e) {
      var t = e && e.target ? e.target : (window.event && window.event.srcElement);
      if (!t || !t.getAttribute) { return; }
      var i = t.getAttribute('data-fmt');
      if (i === null || i === '') { return; }
      var p = TPLS[parseInt(i, 10)];
      if (!p) { return; }
      FMT.pre = p.pre; FMT.suf = p.suf; FMT.mid = p.mid;
      FMT.pre2 = p.pre2; FMT.suf2 = p.suf2;
      syncFmt();
      afterFmtChange();
      // 套用后不收卡片：挑模板往往只是打个底，后面还要开「同页写全」或改某个白框。
      // 折叠只由卡头控制，不做任何自动收起。
    };

    // 卡头整行可点：右侧「展开 / 收起」和箭头只是提示，点哪儿都一样
    $('fmtHd').onclick = function () {
      setFmtOpen(!fmtOpen);
    };

    // 折叠只由卡头控制：套样式、改白框、开开关、点列表都不会自己收。
    // 用户改到一半卡片突然合上，比一直占着空间更烦人。

    syncFmt();
    renderTpl();
    setFmtOpen(false);
  }

/* ---------------- 事件绑定 ---------------- */

  function bind() {
    $('btnRead').onclick = function () {
      hideConfirm();
      UIStatus.busy('正在读取...');
      setTimeout(function () {
        try { readSelection(); }
        catch (e) { reportStatus('error', '读取出错：' + (e && e.message ? e.message : e)); }
      }, 30);
    };

    $('btnWrite').onclick = function () {
      UITask.start('bjgn.index');   // 真正开始写回文档：开弹窗
      UIStatus.busy('正在写入...');
      setTimeout(function () {
        undoWrap('评分索引表 · 写入页码', function () {
          try { writeBack(); }
          catch (e2) { reportStatus('error', '写入出错：' + (e2 && e2.message ? e2.message : e2)); }
        });
      }, 30);
    };

    $('btnClearBm').onclick = function () { requestClear(); };
    $('btnDoClear').onclick = function () {
      undoWrap('评分索引表 · 清空已关联页码', function () { doClear(); });
    };
    $('btnCancelClear').onclick = function () { hideConfirm(); UIStatus.reset(); };
    $('btnBack').onclick = function () { window.location.href = 'convenient.html'; };

    /* 弹窗的退出路径：点遮罩空白处 / 按 Esc —— 都只关弹窗，不触发任何文档操作 */
    $('cfmMask').onclick = function (e) {
      var t = e && e.target ? e.target : (window.event && window.event.srcElement);
      if (t === this) { hideConfirm(); UIStatus.reset(); }
    };
    document.onkeydown = function (e2) {
      e2 = e2 || window.event;
      if (!e2) { return; }
      var esc = e2.key === 'Escape' || e2.keyCode === 27 || e2.which === 27;
      if (esc && $('cfmMask').style.display !== 'none') { hideConfirm(); UIStatus.reset(); }
    };

    // 行内按钮：事件委托
    $('pvWrap').onclick = function (e) {
      var t = e && e.target ? e.target : (window.event && window.event.srcElement);
      if (!t || !t.getAttribute) { return; }
      var act = t.getAttribute('data-act');
      if (!act) { return; }
      var r = parseInt(t.getAttribute('data-r'), 10);
      if (!r) { return; }
      hideConfirm();
      var n = ordinalOf(r);
      undoWrap('评分索引表 · 第' + (n || 1) + '条 ' + (act === 's' ? '开始' : '结束'), function () {
        try { doMark(r, act); }
        catch (e2) { reportStatus('error', '标记出错：' + (e2 && e2.message ? e2.message : e2)); }
      });
    };
  }

  function init() {
    bind();
    bindFmt();
    render();
    // 打开面板自动读一次当前选中（WPS 任务窗格不抢文档焦点，选区仍在）。
    // 传 true：没选中内容时静默失败，不弹提示——空态本身就在引导用户。
    try { readSelection(true); } catch (e) {}
  }

  if (window.attachEvent) { window.attachEvent('onload', init); }
  else { window.addEventListener('load', init); }
})();
