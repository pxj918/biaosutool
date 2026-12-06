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

    // 6. 样式替换（放最后：前面的旋转会改变对象引用）
    if (p.style) {
      try { o.Range.Paragraphs.Item(1).Style = p.style; did = true; }
      catch (e19) { try { o.Range.Style = p.style; did = true; } catch (e20) {} }
    }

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
    var hasOp = (p.sizeMode !== 'none' || p.colorMode !== 'none' || p.alignMode !== 'none' ||
                 p.borderMode !== 'none' || p.rotMode !== 'none' || !!p.style || !!opts.floatToInline);
    if (!hasOp) {
      UI.status('请至少开启一项操作（尺寸 / 颜色 / 对齐 / 边框 / 旋转 / 样式替换），或勾选「浮动图转嵌入型」。', 'err');
      if (done) done(0, 0);
      return 0;
    }

    // 只读预扫描：浮动图 + 现有嵌入图
    var names = opts.floatToInline ? ImageProcess.scanFloating(doc, range, opts.skipTable) : [];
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

    UI.batch(pics, function (it) {
      return ImageProcess.applyOne(it, p, doc) ? 1 : false;
    }, '图片批量处理', function (n, total) {
      setTimeout(function () {
        var msg = '处理完成，共处理 ' + n + ' 张图片。';
        if (conv.failed > 0) msg += ' 注意：' + conv.failed + ' 张浮动图片转换失败。';
        UI.status(msg, 'ok');
        if (done) done(n, total);
      }, 260);
    });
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
