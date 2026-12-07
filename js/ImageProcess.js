/**
 * 标书工具箱 - 图片处理模块（v3.0 配置式批量执行）
 * 面板 ui/image.html 调用；全部 ES5 语法。
 *
 * 与收费版操作流程对齐：先在面板配置所有项目（尺寸/颜色/对齐/边框/旋转/样式），
 * 再点一次「开始执行」统一处理；支持整篇 / 指定页 / 选中区域。
 */
var ImageProcess = {

  /* ---------------- 基础工具 ---------------- */

  cmToPoints: function (cm) {
    var n = parseFloat(cm);
    if (isNaN(n)) return 0;
    return n * 28.3464567;
  },

  /** #RRGGBB → WPS BGR 整数 */
  hex2bgr: function (hex) {
    var s = String(hex || '#000000').replace(/[^0-9a-fA-F]/g, '');
    if (s.length !== 6) return 0;
    var r = parseInt(s.substring(0, 2), 16);
    var g = parseInt(s.substring(2, 4), 16);
    var b = parseInt(s.substring(4, 6), 16);
    return b * 65536 + g * 256 + r;
  },

  /** 取图片所在节的页面设置（单位：磅） */
  picPageSetup: function (doc, obj) {
    try { if (obj.Range && obj.Range.Sections && obj.Range.Sections.Count > 0) return obj.Range.Sections.Item(1).PageSetup; } catch (e) {}
    try { if (obj.Anchor && obj.Anchor.Sections && obj.Anchor.Sections.Count > 0) return obj.Anchor.Sections.Item(1).PageSetup; } catch (e) {}
    try { if (doc && doc.PageSetup) return doc.PageSetup; } catch (e) {}
    return null;
  },

  /** 是否在表格内 */
  isInTable: function (range) {
    try { return !!range.Information(12); } catch (e) { return false; }
  },

  /** 指定页范围 */
  pageRange: function (from, to) {
    var d = Utils.getDoc();
    var f = parseInt(from, 10) || 1;
    var t = parseInt(to, 10) || f;
    if (t < f) { var tmp = f; f = t; t = tmp; }
    try {
      var total = 0;
      try { total = parseInt(d.ComputeStatistics(2), 10) || 0; } catch (e0) {}
      if (total > 0 && t > total) t = total;
      var rng = d.GoTo(1, 1, f);          // wdGoToPage=1, wdGoToAbsolute=1
      try {
        var endRng = (t >= total && total > 0) ? d.Content : d.GoTo(1, 1, t + 1);
        rng.End = (t >= total && total > 0) ? endRng.End : endRng.Start;
      } catch (e1) { rng.End = d.Content.End; }
      return rng;
    } catch (e) {
      Utils.alert('无法定位指定页，请确认页码有效。');
      return d.Content;
    }
  },

  /** 解析处理范围；返回 {ok:false,msg:...} 或 {ok:true,range:...} */
  resolveRange: function (opts) {
    var d = Utils.getDoc();
    if (!d) return { ok: false, msg: '请先打开一个文档。' };
    var rng = null;
    if (opts.scope === 'sel') {
      try {
        var sel = Utils.getSelection();
        if (!sel || sel.Type === 1) return { ok: false, msg: '请先在文档中选择要处理的区域。' };
        rng = sel.Range;
      } catch (e) { return { ok: false, msg: '请先在文档中选择要处理的区域。' }; }
    } else if (opts.scope === 'page') {
      var f = parseInt(opts.from, 10);
      var t = parseInt(opts.to, 10);
      var total = 0;
      try { total = parseInt(d.ComputeStatistics(2), 10) || 0; } catch (e2) {}
      if (isNaN(f) || isNaN(t) || f < 1 || t < f) return { ok: false, msg: '页码范围无效。' };
      if (total > 0 && t > total) return { ok: false, msg: '结束页超过文档总页数（' + total + ' 页）。' };
      rng = ImageProcess.pageRange(f, t);
    } else {
      rng = d.Content;
    }
    return { ok: true, range: rng };
  },

  /** 从范围中收集嵌入型图片（含刚转换出来的） */
  collectInline: function (range, skipTable) {
    var list = [];
    try {
      var ins = range.InlineShapes;
      for (var i = 1; i <= ins.Count; i++) {
        var o = null;
        try { o = ins.Item(i); } catch (e) { continue; }
        var ty = -1;
        try { ty = parseInt(o.Type, 10); } catch (e2) {}
        // 3=嵌入图片，4=链接图片；取不到类型时也保留，避免漏掉 WPS 自定义类型
        if (ty !== -1 && ty !== 3 && ty !== 4) continue;
        if (skipTable && ImageProcess.isInTable(o.Range)) continue;
        list.push({ kind: 'inline', obj: o });
      }
    } catch (e3) {}
    return list;
  },

  /** 只读扫描浮动图片名（必须在写文档之前做） */
  scanFloating: function (doc, range, skipTable) {
    var names = [];
    try {
      var shapes = doc.Shapes;
      for (var i = 1; i <= shapes.Count; i++) {
        var sh = null;
        try { sh = shapes.Item(i); } catch (e) { continue; }
        var ty = -1;
        try { ty = parseInt(sh.Type, 10); } catch (e2) {}
        if (ty !== 13 && ty !== 15) continue;         // msoPicture / msoLinkedPicture
        try { if (parseInt(sh.WrapFormat.Type, 10) === 7) continue; } catch (e3) {} // 已是嵌入型
        var anchor = null;
        try { anchor = sh.Anchor; } catch (e4) {}
        if (!anchor) continue;
        try {
          if (anchor.Start < range.Start || anchor.Start > range.End) continue;
        } catch (e5) { continue; }
        if (skipTable && ImageProcess.isInTable(anchor)) continue;
        try { names.push(sh.Name); } catch (e6) {}
      }
    } catch (e7) {}
    return names;
  },

  /** 按名字转换浮动图片为嵌入型 */
  convertFloating: function (doc, names) {
    var converted = 0, failed = 0;
    for (var i = 0; i < names.length; i++) {
      try {
        var sh = doc.Shapes.Item(names[i]);
        if (sh) { sh.ConvertToInlineShape(); converted++; }
        else failed++;
      } catch (e) { failed++; }
    }
    return { found: names.length, converted: converted, failed: failed };
  },

  /* ---------------- 样式替换（逐行对照收费版 tupianchuli_common.js） ---------------- */

  /**
   * 按样式名从文档样式集合里取「样式对象」。
   * ★ 不能把字符串直接赋给 .Style：本地 JSA 下会静默忽略，
   *   表现就是界面报"已处理"，但图片所在段落样式根本没变。
   *   收费版同样先取对象再赋值（getPicStyleByName）。
   */
  getStyleByName: function (doc, name) {
    if (!name) return null;
    try {
      var n = doc.Styles.Count;
      for (var i = 1; i <= n; i++) {
        var s = null;
        try { s = doc.Styles.Item(i); } catch (e) { continue; }
        try {
          if (String(s.NameLocal) === name || String(s.Name) === name) return s;
        } catch (e2) {}
      }
    } catch (e3) {}
    try { return doc.Styles.Item(name); } catch (e4) { return null; }
  },

  /**
   * 统一取样式名：WPS 不同内核读回 .Style 有时给样式对象、有时给字符串，
   * 两种都要认，否则写后校验会把"已经成功"误判成失败。
   */
  styleNameOf: function (s) {
    if (!s) return '';
    if (typeof s === 'string') return s;
    try { return String(s.NameLocal || s.Name || ''); } catch (e) { return ''; }
  },

  /** 取指定字符位置上的单个字符（越界 / 取不到返回空串） */
  charAt: function (doc, pos) {
    if (pos < 0) return '';
    try { return String(doc.Range(pos, pos + 1).Text || ''); } catch (e) { return ''; }
  },

  /** 不可见字符判定：控制符、各类空格、图片占位符 U+FFFC 都不算文字 */
  charIsInvisible: function (c) {
    if (!c) return true;
    var n = c.charCodeAt(0);
    if (n < 32) return true;
    if (n === 127 || n === 160 || n === 173) return true;
    if (n === 32 || n === 0x3000) return true;
    if (n >= 0x2000 && n <= 0x200F) return true;
    if (n >= 0x200B && n <= 0x200D) return true;
    if (n === 0xFEFF || n === 0x2060) return true;
    if (n === 0xFFFC) return true;
    if (n >= 0xD800 && n <= 0xDFFF) return true;
    return false;
  },

  /** 在指定字符位置插入段落标记；before=true 插到该位置之前 */
  insertParaMarkAt: function (doc, pos, before) {
    try {
      var r = doc.Range(pos, pos);
      if (before) r.InsertBefore('\r'); else r.InsertAfter('\r');
      return true;
    } catch (e) {}
    try {
      var r2 = doc.Range(pos, pos);
      if (before) r2.InsertParagraphBefore(); else r2.InsertParagraphAfter();
      return true;
    } catch (e2) {}
    return false;
  },

  /**
   * 把范围内每张图片所在段落套用指定样式（收费版 applyPicStyle）。
   *
   * 分两趟，顺序不能合并：
   *   ① 倒序插 ^p，把图片从同段文字里拆出来（相邻的多张图不拆，保留排版）；
   *   ② 逐张重新 Item() 取对象套样式（三通道兜底）。
   * ② 必须重新取对象：插 ^p 与前面的旋转都会让旧引用失效。
   *
   * 返回 { total, styled, split, flags }：flags 与范围内图片顺序一一对应，
   * 1 = 该张图套样式成功，供调用方与其它操作的成功标记取并集。
   */
  applyPicStyle: function (doc, range, sty, skipTable) {
    var res = { total: 0, styled: 0, split: 0, flags: [] };
    var n = 0;
    try { n = range.InlineShapes.Count; } catch (e) { return res; }

    // 位置快照：判断左右紧邻的是不是另一张图（位置法，与占位字符表示无关）
    var starts = {}, ends = {};
    for (var q = 1; q <= n; q++) {
      try {
        var sq = range.InlineShapes.Item(q);
        var tq = sq.Type;
        if (tq !== 3 && tq !== 4) continue;
        var qs = sq.Range.Start, qe = sq.Range.End;
        if (qe <= qs) qe = qs + 1;
        starts[qs] = 1;
        ends[qe] = 1;
      } catch (e2) {}
    }

    // 第一趟：倒序插 ^p（倒序保证插入不破坏尚未处理的图片位置）
    var ids = [];
    for (var i = n; i >= 1; i--) {
      var pic = null;
      try { pic = range.InlineShapes.Item(i); } catch (e3) { continue; }
      if (!pic) continue;
      var type = 0;
      try { type = parseInt(pic.Type, 10); } catch (e4) { continue; }
      if (type !== 3 && type !== 4) continue;
      var pr = null;
      try { pr = pic.Range; } catch (e5) { continue; }
      if (skipTable && ImageProcess.isInTable(pr)) continue;
      var s = 0, en = 0;
      try { s = pr.Start; en = pr.End; } catch (e6) { continue; }
      if (en <= s) en = s + 1;
      ids.push(i);

      var leftPic = !!ends[s], rightPic = !!starts[en];
      // 右边紧挨文字 → 在文字前插 ^p
      if (!rightPic && !ImageProcess.charIsInvisible(ImageProcess.charAt(doc, en)) &&
          ImageProcess.insertParaMarkAt(doc, en, false)) res.split++;
      // 左边紧挨文字 → 在文字后插 ^p
      if (!leftPic && !ImageProcess.charIsInvisible(ImageProcess.charAt(doc, s - 1)) &&
          ImageProcess.insertParaMarkAt(doc, s, true)) res.split++;
    }
    res.total = ids.length;
    ids.reverse();

    // 目标样式名，用于写后校验（本地 JSA 下赋值可能不抛错却没生效）
    var targetName = ImageProcess.styleNameOf(sty);
    res.target = targetName;
    res.readback = [];   // 每张图套完样式后实际读回的样式名（诊断用）

    // 第二趟：重新取对象，三条通道依次兜底（某些 WPS 内核对其中一条静默忽略）
    for (var k = 0; k < ids.length; k++) {
      try {
        var rp = range.InlineShapes.Item(ids[k]).Range;
        var para1 = null;
        try { para1 = rp.Paragraphs.Item(1); } catch (eP) {}
        var ok = false;
        // ★ 通道顺序：字符串名优先（本地 JSA 下最稳），样式对象兜底
        //   收费版用样式对象，但那是在线内核；本地 JSA 对字符串名支持更好。
        if (!ok) { try { para1.Style = targetName; ok = true; } catch (e7) {} }
        if (!ok) { try { para1.Style = sty; ok = true; } catch (e8) {} }
        if (!ok) { try { rp.Paragraphs.Item(1).Range.Style = sty; ok = true; } catch (e9) {} }
        if (!ok) { try { rp.Style = sty; ok = true; } catch (e10) {} }

        // 写后校验：读回段落样式名（兼容"对象"和"字符串"两种返回）
        var reached = false, seen = '';
        if (para1) {
          try { seen = ImageProcess.styleNameOf(para1.Style); } catch (eR) {}
          reached = (targetName && seen === targetName);
        }
        res.readback.push(seen || '(读不到)');
        // 读回不符 → 换剩下通道再试，每试一次都重新读回
        if (!reached) {
          try { para1.Style = sty; } catch (e11) {}
          try { seen = ImageProcess.styleNameOf(para1.Style); } catch (eR2) {}
          if (!seen || seen !== targetName) { try { rp.Style = targetName; } catch (e12) {} }
          try { seen = ImageProcess.styleNameOf(para1.Style); } catch (eR3) {}
          res.readback[res.readback.length - 1] = seen || '(读不到)';
          reached = (targetName && seen === targetName);
        }
        // ★ 只有写后校验确认，才算真正套上；否则如实标记失败
        if (ok && reached) { res.styled++; res.flags[k] = 1; }
      } catch (e13) {
        res.readback.push('(异常)');
      }
    }
    return res;
  },

  /* ---------------- 单张图片的操作 ---------------- */

  applyOne: function (item, p, doc) {
    var o = item.obj;
    var did = false;

    // 1. 尺寸
    if (p.sizeMode === 'page') {
      try {
        o.LockAspectRatio = -1;
        var ps = ImageProcess.picPageSetup(doc, o);
        var w = 0;
        if (ps) { try { w = ps.PageWidth - ps.LeftMargin - ps.RightMargin; } catch (e) {} }
        if (w > 0) { o.Width = w; did = true; }
      } catch (e1) {}
    } else if (p.sizeMode === 'wh') {
      try {
        o.LockAspectRatio = p.lockRatio ? -1 : 0;
        o.Width = p.widthPt;
        if (!p.lockRatio && p.heightPt > 0) { o.Height = p.heightPt; }
        did = true;
      } catch (e2) {}
    }

    // 2. 颜色：灰度=2 / 还原彩色=1
    if (p.colorMode === 'gray' || p.colorMode === 'color') {
      var cv = (p.colorMode === 'gray') ? 2 : 1;
      try {
        if (o.PictureFormat) {
          try { o.PictureFormat.ColorType = cv; } catch (e3) { o.PictureFormat.ColorFormat = cv; }
          did = true;
        } else if (o.ColorFormat !== undefined) { o.ColorFormat = cv; did = true; }
      } catch (e4) {}
    }

    // 3. 对齐（图片所在段落）
    if (p.alignMode !== 'none') {
      var al = parseInt(p.alignMode, 10);
      try {
        o.Range.Paragraphs.Item(1).Alignment = al;
        did = true;
      } catch (e5) {
        try { o.Range.ParagraphFormat.Alignment = al; did = true; } catch (e6) {}
      }
    }

    // 4. 边框
    if (p.borderMode === 'add') {
      var ok = false;
      try {
        var ln = o.Line;
        ln.Visible = -1;
        if (p.borderWeight > 0) { try { ln.Weight = p.borderWeight; } catch (e7) {} }
        if (p.borderStyle > 0) { try { ln.DashStyle = p.borderStyle; } catch (e8) {} }
        ln.ForeColor.RGB = ImageProcess.hex2bgr(p.borderColor);
        ok = true;
      } catch (e9) {}
      if (!ok) {
        try {
          o.Borders.Enable = true;
          try { o.Borders.OutsideLineStyle = 1; } catch (e10) {}
          try { o.Borders.OutsideColor = ImageProcess.hex2bgr(p.borderColor); } catch (e11) {}
          ok = true;
        } catch (e12) {}
      }
      if (ok) did = true;
    } else if (p.borderMode === 'remove') {
      var ok2 = false;
      try { o.Line.Visible = 0; ok2 = true; } catch (e13) {}
      if (!ok2) { try { o.Borders.Enable = false; ok2 = true; } catch (e14) {} }
      if (ok2) did = true;
    }

    // 5. 旋转：InlineShape 无 Rotation，必须转 Shape 再转回
    if (p.rotMode !== 'none') {
      var delta = (p.rotMode === 'left') ? -90 : 90;
      try {
        var sh = o.ConvertToShape();
        try {
          var cur = parseFloat(sh.Rotation) || 0;
          var target = ((cur + delta) % 360 + 360) % 360;
          sh.Rotation = target;
          var inl = sh.ConvertToInlineShape();
          // 回读校验：转回嵌入后角度读不到，再临时转浮动读一次，必要时补设
          try {
            var sh2 = inl.ConvertToShape();
            var now = parseFloat(sh2.Rotation) || 0;
            if (Math.abs(now - target) > 0.5) { sh2.Rotation = target; }
            sh2.ConvertToInlineShape();
          } catch (e15) {}
          did = true;
        } catch (e16) {
          try { if (sh) sh.ConvertToInlineShape(); } catch (e17) {}
        }
      } catch (e18) {}
    }

    // 样式替换已改为 runPlan 中独立的一趟（见 applyPicStyle）：
    // 这里不再按字符串名赋值 —— 本地 JSA 下会静默失败却仍报成功。

    return did;
  },

  /* ---------------- 配置式统一入口 ---------------- */

  /**
   * 一次执行所有配置。opts 见 ui/image.html 的 readPlan()。
   * 处理完成后通过 done(成功数, 总数) 回调反馈。
   */
  runPlan: function (opts, done) {
    var doc = Utils.getDoc();
    if (!doc) { UI.status('请先打开一个文档。', 'err'); if (done) done(0, 0); return 0; }

    var rr = ImageProcess.resolveRange(opts);
    if (!rr.ok) { UI.status(rr.msg, 'err'); if (done) done(0, 0); return 0; }
    var range = rr.range;

    // 参数校验：必须在写文档之前全部完成
    var p = {
      sizeMode: opts.sizeMode || 'none',
      widthPt: 0, heightPt: 0, lockRatio: !!opts.lockRatio,
      colorMode: opts.colorMode || 'none',
      alignMode: opts.alignMode || 'none',
      borderMode: opts.borderMode || 'none',
      borderColor: opts.borderColor || '#000000',
      borderWeight: parseFloat(opts.borderWeight) || 0,
      borderStyle: parseInt(opts.borderStyle, 10) || 0,
      rotMode: opts.rotMode || 'none',
      style: String(opts.style || '')
    };
    if (p.sizeMode === 'wh') {
      p.widthPt = ImageProcess.cmToPoints(opts.width);
      if (!(p.widthPt > 0)) { UI.status('请填写有效的图片宽度。', 'err'); if (done) done(0, 0); return 0; }
      if (!p.lockRatio) {
        p.heightPt = ImageProcess.cmToPoints(opts.height);
        if (!(p.heightPt > 0)) { UI.status('未锁定比例时请填写有效的图片高度。', 'err'); if (done) done(0, 0); return 0; }
      }
    }
    // ★ 样式必须按名字从文档里取到「样式对象」再赋值。
    //   直接把 "正文" 这个字符串赋给 .Style，本地 JSA 下会静默忽略：
    //   这就是"提示处理完成、图片段落却没变正文"的根因（收费版 getPicStyleByName 同款做法）。
    var styObj = null;
    if (p.style) {
      styObj = ImageProcess.getStyleByName(doc, p.style);
      if (!styObj) {
        UI.status('错误：所选样式不存在（' + p.style + '），请点「刷新样式」后重新选择。', 'err');
        if (done) done(0, 0);
        return 0;
      }
    }
    var hasLook = (p.sizeMode !== 'none' || p.colorMode !== 'none' || p.alignMode !== 'none' ||
                   p.borderMode !== 'none' || p.rotMode !== 'none' || !!opts.floatToInline);
    if (!hasLook && !styObj) {
      UI.status('请至少开启一项操作（尺寸 / 颜色 / 对齐 / 边框 / 旋转 / 样式替换），或勾选「浮动图转嵌入型」。', 'err');
      if (done) done(0, 0);
      return 0;
    }

    // 只读预扫描：浮动图 + 现有嵌入图
    // ★ 开启样式替换时自动把浮动图转为嵌入型：
    //   浮动图所在的"段落样式"用户看不见（图上带控制点、不随段落排版），
    //   用户点「样式替换=正文」的期望是让这类图变成正文排版的嵌入图。
    //   收费版需手动勾「转为嵌入型」，这里按用户期望在样式替换时自动带上。
    var convertForStyle = !!styObj && !opts.floatToInline;
    var names = (opts.floatToInline || convertForStyle)
                ? ImageProcess.scanFloating(doc, range, opts.skipTable) : [];
    var pics = ImageProcess.collectInline(range, opts.skipTable);
    if (!names.length && !pics.length) {
      UI.status(opts.skipTable ? '所选范围内没有找到可处理的图片（已勾选「跳过表格内的图片」）。' : '所选范围内没有找到可处理的图片。', 'err');
      if (done) done(0, 0);
      return 0;
    }

    var conv = { found: 0, converted: 0, failed: 0 };
    if (names.length) {
      conv = ImageProcess.convertFloating(doc, names);
      if (conv.converted > 0) pics = ImageProcess.collectInline(range, opts.skipTable);
    }
    if (!pics.length && !conv.converted) {
      UI.status('所选范围内没有可处理的嵌入型图片。', 'err');
      if (done) done(0, 0);
      return 0;
    }

    // 成功标记：外观趟按图片下标记，样式趟的 flags 与它取并集（同一张图只算一次）
    var worked = [];
    var styleRes = null;

    function report() {
      var count = 0;
      for (var w = 0; w < pics.length; w++) { if (worked[w]) count++; }
      // 若两批标记没能对齐，至少按样式趟实际套上的张数报，避免漏报
      if (styleRes && styleRes.styled > count) count = styleRes.styled;

      var msg;
      if (count > 0) {
        msg = '处理完成，共处理 ' + count + ' 张图片。';
      } else if (styObj && styleRes && styleRes.total > 0) {
        msg = '所选范围内找到 ' + styleRes.total + ' 张图片，但段落样式都没能套用成功。';
        UI.status(msg, 'err');
        if (done) done(0, pics.length);
        return;
      } else if (conv.converted > 0) {
        UI.status('已把 ' + conv.converted + ' 张浮动图片转为嵌入型。', 'ok');
        if (done) done(0, pics.length);
        return;
      } else {
        UI.status('所选范围内找到 ' + pics.length + ' 张图片，但没能成功应用任何操作。', 'err');
        if (done) done(0, pics.length);
        return;
      }

      // ★ 诊断尾注：把真实读数显示出来，避免"提示成功但看着没变"的困惑
      var diag = [];
      diag.push('找到嵌入图 ' + pics.length + ' 张');
      if (opts.skipTable) diag.push('已跳过表格内图片');
      if (names.length && convertForStyle) {
        diag.push('样式替换已自动把 ' + names.length + ' 张浮动图转为嵌入型');
      } else if (names.length && !opts.floatToInline) {
        diag.push('另有 ' + names.length + ' 张浮动图未处理（勾选「浮动图转嵌入型」才会参与）');
      } else if (conv.failed > 0) {
        diag.push(conv.failed + ' 张浮动图转换失败');
      }
      if (styleRes && styleRes.target) {
        var rb = styleRes.readback || [];
        var same = 0;
        for (var d = 0; d < rb.length; d++) { if (rb[d] === styleRes.target) same++; }
        diag.push('样式「' + styleRes.target + '」读回 ' + rb.join('/') +
                  '（' + same + '/' + rb.length + ' 段确认）');
        if (same === rb.length && rb.length > 0) {
          diag.push('若看不出变化，多半是这些图片段落原本就是「' + styleRes.target + '」');
        }
      }
      UI.status(msg + '（' + diag.join('；') + '）', 'ok');
      if (done) done(count, pics.length);
    }

    // 样式替换单独跑一轮：必须放在外观趟之后，并从 range 重新取图片对象
    // （旋转会把图片转浮动再转回，插 ^p 也会让旧引用失效）。
    function runStyleRound() {
      if (styObj) {
        try {
          styleRes = ImageProcess.applyPicStyle(doc, range, styObj, opts.skipTable) ||
                     { total: 0, styled: 0, split: 0, flags: [] };
          if (styleRes.flags) {
            for (var z = 0; z < pics.length && z < styleRes.flags.length; z++) {
              if (styleRes.flags[z]) worked[z] = 1;
            }
          }
        } catch (eSty) {}
      }
      setTimeout(report, 260);
    }

    if (!hasLook) {
      // 只开了样式替换：不跑无意义的外观趟，直接执行样式趟
      UI.once(function () { runStyleRound(); return 1; }, '图片段落样式替换');
    } else {
      UI.batch(pics, function (it, i) {
        var ok = ImageProcess.applyOne(it, p, doc);
        if (ok) worked[i] = 1;
        return ok ? 1 : false;
      }, '图片批量处理', runStyleRound);
    }
    return pics.length;
  },

  /* ---------------- 兼容旧面板的接口 ---------------- */

  /** 旧接口：收集图片。opts: scope(all/page/sel), from,to, skipTable, floatToInline */
  collect: function (opts) {
    var d = Utils.getDoc();
    if (!d) return [];
    var rr = ImageProcess.resolveRange(opts);
    var range = rr.ok ? rr.range : d.Content;
    var list = ImageProcess.collectInline(range, opts.skipTable);
    if (opts.scope === 'all') {
      // 兼容旧行为：整篇时也收集浮动图片
      try {
        var all = d.Shapes;
        for (var i = 1; i <= all.Count; i++) {
          var o = null;
          try { o = all.Item(i); } catch (e) { continue; }
          var ty = -1;
          try { ty = parseInt(o.Type, 10); } catch (e2) {}
          if (ty !== 13 && ty !== 15) continue;
          if (opts.skipTable) { try { if (ImageProcess.isInTable(o.Anchor)) continue; } catch (e3) {} }
          list.push({ kind: 'shape', obj: o });
        }
      } catch (e4) {}
    }
    return list;
  },

  apply: function (op, opts) {
    var plan = {
      scope: opts.scope, from: opts.from, to: opts.to,
      skipTable: opts.skipTable, floatToInline: opts.floatToInline,
      sizeMode: 'none', colorMode: 'none', alignMode: 'none',
      borderMode: 'none', rotMode: 'none', style: ''
    };
    if (op === 'pageWidth') plan.sizeMode = 'page';
    else if (op === 'gray' || op === 'color') plan.colorMode = op;
    else if (op === 'left' || op === 'center' || op === 'right') {
      plan.alignMode = (op === 'left') ? '0' : (op === 'center') ? '1' : '2';
    } else if (op === 'addBorder' || op === 'removeBorder') {
      plan.borderMode = (op === 'addBorder') ? 'add' : 'remove';
    } else if (op === 'rotateLeft' || op === 'rotateRight') {
      plan.rotMode = (op === 'rotateLeft') ? 'left' : 'right';
    }
    return ImageProcess.runPlan(plan);
  },

  opName: function (op) {
    var m = {
      pageWidth: '设为页宽', gray: '转灰度', color: '还原彩色',
      left: '左对齐', center: '居中', right: '右对齐',
      addBorder: '加边框', removeBorder: '去边框',
      rotateLeft: '左转90°', rotateRight: '右转90°'
    };
    return m[op] || '图片处理';
  },

  setSize: function (opts) {
    var plan = {
      scope: opts.scope, from: opts.from, to: opts.to,
      skipTable: opts.skipTable, floatToInline: opts.floatToInline,
      sizeMode: 'wh', width: opts.width, height: opts.height,
      lockRatio: opts.lockRatio, colorMode: 'none', alignMode: 'none',
      borderMode: 'none', rotMode: 'none', style: ''
    };
    return ImageProcess.runPlan(plan);
  },

  applyStyle: function (opts) {
    var plan = {
      scope: opts.scope, from: opts.from, to: opts.to,
      skipTable: opts.skipTable, floatToInline: opts.floatToInline,
      sizeMode: 'none', colorMode: 'none', alignMode: 'none',
      borderMode: 'none', rotMode: 'none', style: String(opts.style || '')
    };
    return ImageProcess.runPlan(plan);
  },

  compressGuide: function () {
    Utils.alert('请使用「图片压缩」面板：它会重新编码 docx 内的图片，真正减小文件体积。', '图片压缩');
    return 0;
  }
};
