/**
 * 标书工具箱 - 批量导出模块
 * 面板 ui/export.html 调用；全部 ES5 语法。
 * 功能：导出选中页为新文档、按标题级别拆分文档、导出 PDF。
 */
var ExportProcess = {

  /**
   * 默认输出目录 = 桌面。
   * 对齐收费版 DCgetDesktopPath()：WPS Env.GetDesktopPath → 环境变量 USERPROFILE →
   * 源文档目录 → 临时目录；最终统一为 Windows 反斜杠风格并去掉末尾斜杠。
   * 任一步拿不到就继续兜底，完全失败返回 ''（面板保留 placeholder，不填错路径）。
   */
  defaultDir: function () {
    var p = '';
    // 1) WPS 2024+ 的 Env.GetDesktopPath（全局 wps 优先）
    try {
      if (typeof wps !== 'undefined' && wps.Env && wps.Env.GetDesktopPath) {
        p = String(wps.Env.GetDesktopPath() || '');
      }
    } catch (e) {}
    if (!p) {
      try {
        var app = Utils.getApplication();
        if (app && app.Env && app.Env.GetDesktopPath) p = String(app.Env.GetDesktopPath() || '');
      } catch (e2) {}
    }
    // 2) 环境变量 USERPROFILE + Desktop
    if (!p) {
      try {
        var sh = new ActiveXObject('WScript.Shell');
        var up = String(sh.ExpandEnvironmentStrings('%USERPROFILE%') || '');
        if (up && up.indexOf('%') < 0) p = up + '\\Desktop';
      } catch (e3) {}
    }
    // 3) 源文档目录兜底
    if (!p) {
      try { p = String(Utils.getDoc().Path || ''); } catch (e4) {}
    }
    // 4) 临时目录兜底
    if (!p) {
      try { p = String(wps.Env.GetTempPath() || ''); } catch (e5) {}
    }
    // 去末尾斜杠（保留盘符根 C:\ 的情况），再统一反斜杠
    p = String(p || '');
    while (p.length > 3 && (p.charAt(p.length - 1) === '\\' || p.charAt(p.length - 1) === '/')) {
      p = p.substring(0, p.length - 1);
    }
    return p.replace(/\//g, '\\');
  },

  /** 某个字符位置在第几页（用长度为 1 的范围，避免零长范围落在页首报上一页） */
  _pageOfPos: function (doc, pos, docEnd) {
    var end = Number(docEnd);
    if (!isFinite(end) || end <= 0) {
      try { end = Number(doc.Range().End); } catch (e) { end = 0; }
    }
    var a = Number(pos);
    if (!isFinite(a)) return 0;
    var b = a + 1;
    if (end > 0 && b > end) b = end;
    if (b <= a) b = a + 1;
    try {
      var n = Number(doc.Range(a, b).Information(3)); // wdActiveEndPageNumber=3
      if (isFinite(n) && n > 0) return n;
    } catch (e2) {}
    try {
      var n2 = Number(doc.Range(a, a).Information(3));
      if (isFinite(n2) && n2 > 0) return n2;
    } catch (e3) {}
    return 0;
  },

  /** 只读当前文档名（不碰选区），供 PDF 面板显示状态行 */
  readDocInfo: function () {
    var r = { ok: false, err: '', name: '' };
    var app = Utils.getApplication();
    if (!app) { r.err = '无法连接 WPS（请重启 WPS 后再试一次）'; return r; }
    var doc = Utils.getDoc();
    if (!doc) { r.err = '当前没有打开的文档'; return r; }
    try { r.name = String(doc.Name || ''); r.ok = true; } catch (e) { r.err = '读取文档名失败'; }
    return r;
  },

  /** 读取当前选区信息，返回结构化结果（对齐收费版 plrdc 的 readSelection） */
  readSelection: function () {
    var r = { ok: false, err: '', has: false, start: 0, end: 0, chars: 0,
              startPage: 0, endPage: 0, pages: 0, total: 0, docEnd: 0, name: '' };
    var app = Utils.getApplication();
    if (!app) { r.err = '无法连接 WPS（请重启 WPS 后再试一次）'; return r; }
    var doc = Utils.getDoc();
    if (!doc) { r.err = '当前没有打开的文档'; return r; }
    try { r.name = String(doc.Name || ''); } catch (e0) {}
    var sel = Utils.getSelection();
    if (!sel) { r.err = '无法读取文档选区'; return r; }

    var type = 1;
    try { type = Number(sel.Type); } catch (e2) {}
    var s = 0, e = 0;
    try { s = Number(sel.Start); e = Number(sel.End); } catch (e3) {}
    if (!isFinite(s)) s = 0;
    if (!isFinite(e)) e = 0;
    r.start = s; r.end = e;
    r.chars = (e > s) ? (e - s) : 0;
    r.has = (r.chars > 0) && (type !== 0);   // wdSelectionNone=0
    r.ok = true;
    if (!r.has) return r;

    try { r.docEnd = Number(doc.Range().End) || 0; } catch (e4) {}
    try { r.total = Number(doc.Range().Information(4)) || 0; } catch (e5) {} // wdNumberOfPagesInDocument=4
    r.startPage = ExportProcess._pageOfPos(doc, s, r.docEnd);
    r.endPage = ExportProcess._pageOfPos(doc, e - 1, r.docEnd);
    if (r.startPage > 0 && r.endPage > 0) {
      if (r.endPage < r.startPage) r.endPage = r.startPage;
      r.pages = r.endPage - r.startPage + 1;
    }
    return r;
  },

  /** 读取后文档里的选区是否仍与缓存一致（导出前一致性校验） */
  selUnchanged: function (info) {
    if (!info || !info.has) return false;
    var sel = Utils.getSelection();
    if (!sel) return false;
    var s = 0, e = 0;
    try { s = Number(sel.Start); e = Number(sel.End); } catch (e1) { return false; }
    if (!isFinite(s) || !isFinite(e)) return false;
    return s === info.start && e === info.end;
  },

  /** 自动文件名：优先页码（第3页 / 第3-8页），否则「选中内容」 */
  autoName: function (info) {
    if (info && info.pages > 0 && info.startPage > 0) {
      if (info.pages === 1) return '第' + info.startPage + '页';
      return '第' + info.startPage + '-' + info.endPage + '页';
    }
    return '选中内容';
  },

  /** 去段落/单元格标记，仅保留真实字符（用于内容比对） */
  _normText: function (t) {
    return String(t === null || t === undefined ? '' : t).replace(/[\r\n\v\f\u0007\u0001\u0008]/g, '');
  },

  /** 清空目标文档正文 */
  _clearDoc: function (doc) {
    var end = 0;
    try { end = Number(doc.Content.End) || 0; } catch (e) {}
    if (end <= 1) return true;
    try { doc.Content.Delete(); } catch (e2) {}
    try { end = Number(doc.Content.End) || 0; } catch (e3) {}
    if (end <= 1) return true;
    try { doc.Content.Text = ''; } catch (e4) {}
    try { end = Number(doc.Content.End) || 0; } catch (e5) {}
    return end <= 1;
  },

  /** 保存文档（多参数阶梯，兼容不同 WPS 版本），返回是否成功 */
  _saveDocAs: function (doc, path) {
    var tries = [
      function () { if (doc.SaveAs2) { doc.SaveAs2(path, 12); return true; } return false; }, // wdFormatXMLDocument
      function () { if (doc.SaveAs) { doc.SaveAs(path, 12); return true; } return false; },
      function () { if (doc.SaveAs2) { doc.SaveAs2(path, 16); return true; } return false; },
      function () { if (doc.SaveAs2) { doc.SaveAs2(path); return true; } return false; },
      function () { if (doc.SaveAs) { doc.SaveAs(path); return true; } return false; }
    ];
    for (var i = 0; i < tries.length; i++) {
      try { if (tries[i]()) return true; } catch (e) {}
    }
    return false;
  },

  /** 判断目标文档内容是否与源选区一致（字数全等或放宽对象占位符，且不能翻倍） */
  _contentOK: function (dstDoc, want) {
    var got = '';
    try { got = String(dstDoc.Content.Text || ''); } catch (e) {}
    var g = ExportProcess._normText(got), w = ExportProcess._normText(want);
    if (w.length > 0) {
      if (g.length === w.length) return true;
      // 图片/域等对象占位符表示可能不同，放宽一级：纯字符部分全等
      var gp = g.replace(/[\u0001\u0008]/g, ''), wp = w.replace(/[\u0001\u0008]/g, '');
      if (gp.length === wp.length && gp === wp) return true;
      return false;
    }
    // 纯表格/图片：目标必须非空且长度不异常
    var end = 0;
    try { end = Number(dstDoc.Content.End) || 0; } catch (e2) {}
    return end > 1;
  },

  /** 把源 Range 内容写入新文档并另存（多路径，逐条校验，失败自动换下一条） */
  _saveRangeAsDoc: function (app, srcDoc, rng, path) {
    var errs = [];
    var want = '';
    try { want = String(rng.Text || ''); } catch (e0) {}
    var s = 0, epos = 0;
    try { s = Number(rng.Start); epos = Number(rng.End); } catch (e1) {}

    // 路径 A：FormattedText 赋值（保格式，不依赖剪贴板）
    try {
      var fmt = null;
      try { fmt = rng.FormattedText; } catch (ef) {}
      if (fmt) {
        var d1 = null;
        // 优先用源文档做模板，样式/页眉页脚/分节跟着源文档走
        var srcPath = '';
        try { srcPath = String(srcDoc.FullName || ''); } catch (ep) {}
        if (srcPath && /\.(docx|doc|wps|dotx|dot|wpt)$/i.test(srcPath)) {
          try { d1 = app.Documents.Add(srcPath); } catch (eAdd) {}
        }
        if (!d1) { try { d1 = app.Documents.Add(); } catch (eAdd2) {} }
        if (d1) {
          ExportProcess._clearDoc(d1);
          try { d1.Content.FormattedText = fmt; } catch (ef2) { errs.push('FormattedText:' + (ef2.message || ef2)); }
          if (ExportProcess._contentOK(d1, want)) {
            if (ExportProcess._saveDocAs(d1, path)) {
              try { d1.Saved = true; } catch (eS) {}
              try { d1.Close(0); } catch (eC) {}
              return { ok: true, via: 'FormattedText' };
            }
            errs.push('FormattedText:保存失败');
          } else { errs.push('FormattedText:内容不符'); }
          try { d1.Saved = true; } catch (eS2) {}
          try { d1.Close(0); } catch (eC2) {}
        }
      }
    } catch (eA) { errs.push('FormattedText:' + (eA.message || eA)); }

    // 路径 B：副本裁剪 —— Documents.Add(源文档) 后删掉选区外内容，另存
    try {
      var srcPath2 = '';
      try { srcPath2 = String(srcDoc.FullName || ''); } catch (ep2) {}
      var saved = true;
      try { if (srcDoc.Saved === false) saved = false; } catch (eS3) {}
      if (srcPath2 && /\.(docx|doc|wps|dotx|dot|wpt)$/i.test(srcPath2) && saved) {
        var c = null;
        try { c = app.Documents.Add(srcPath2); } catch (eAdd3) {}
        if (c) {
          var srcEnd = 0, ce = 0;
          try { srcEnd = Number(srcDoc.Content.End) || 0; } catch (eSE) {}
          try { ce = Number(c.Content.End) || 0; } catch (eCE) {}
          if (ce > 1 && (srcEnd <= 10 || (ce >= srcEnd - 3 && ce <= srcEnd + 3))) {
            // 先删尾部（从 e 到文档末尾）
            if (epos < ce) {
              var before = ce;
              try { c.Range(epos, ce).Delete(); } catch (eD1) {}
              try { ce = Number(c.Content.End) || 0; } catch (eCE2) {}
              if (ce === before) errs.push('副本裁剪:尾部删除失败(可能在表格内)');
            }
            // 再删头部
            if (s > 0 && ce > s) {
              var before2 = ce;
              try { c.Range(0, s).Delete(); } catch (eD2) {}
              try { ce = Number(c.Content.End) || 0; } catch (eCE3) {}
              if (ce === before2) errs.push('副本裁剪:头部删除失败(可能在表格内)');
            }
            if (ce > 1 && ExportProcess._contentOK(c, want)) {
              if (ExportProcess._saveDocAs(c, path)) {
                try { c.Saved = true; } catch (eS4) {}
                try { c.Close(0); } catch (eC4) {}
                return { ok: true, via: '副本裁剪' };
              }
              errs.push('副本裁剪:保存失败');
            } else { errs.push('副本裁剪:内容不符'); }
          } else { errs.push('副本裁剪:副本与源文档不一致'); }
          try { c.Saved = true; } catch (eS5) {}
          try { c.Close(0); } catch (eC5) {}
        }
      }
    } catch (eB) { errs.push('副本裁剪:' + (eB.message || eB)); }

    // 路径 C：剪贴板兜底（Copy + Paste，部分版本可用）
    try {
      var d3 = null;
      try { d3 = app.Documents.Add(); } catch (eAdd4) {}
      if (d3) {
        ExportProcess._clearDoc(d3);
        var copied = false;
        try { rng.Copy(); copied = true; } catch (eCp) {}
        if (copied) {
          try { d3.Range(0, 0).PasteAndFormat(16); } catch (eP1) {
            try { d3.Range.Paste(); } catch (eP2) {}
          }
        }
        if (ExportProcess._contentOK(d3, want)) {
          if (ExportProcess._saveDocAs(d3, path)) {
            try { d3.Saved = true; } catch (eS6) {}
            try { d3.Close(0); } catch (eC6) {}
            return { ok: true, via: '剪贴板' };
          }
          errs.push('剪贴板:保存失败');
        } else { errs.push('剪贴板:内容不符'); }
        try { d3.Saved = true; } catch (eS7) {}
        try { d3.Close(0); } catch (eC7) {}
      }
    } catch (eC) { errs.push('剪贴板:' + (eC.message || eC)); }

    return { ok: false, err: errs.join('；') };
  },

  /** 导出选中内容为新文档。info 为 readSelection() 的缓存结果，绝不在此重新读取选区 */
  exportSelection: function (opts, info) {
    if (!info || !info.ok) { Utils.alert('请先点「读取当前选区」，读取要导出的内容。'); return false; }
    if (info.err) { Utils.alert(info.err); return false; }
    if (!info.has) { Utils.alert('文档里没有选中内容 —— 先选中内容，再点「读取当前选区」。'); return false; }
    if (!ExportProcess.selUnchanged(info)) {
      Utils.alert('文档里的选区已经变化，请重新点「读取当前选区」后再导出。'); return false;
    }
    var dir = String(opts.dir || '').trim();
    var name = String(opts.name || '').trim() || ExportProcess.autoName(info);
    if (!dir) { Utils.alert('请填写输出文件夹路径。'); return false; }
    var app = Utils.getApplication();
    var doc = Utils.getDoc();
    var s = Number(info.start), e = Number(info.end);
    if (!app || !doc || !(e > s)) { Utils.alert('没有可导出的内容。'); return false; }
    var oldScreen = true;
    try { oldScreen = !!app.ScreenUpdating; } catch (es0) {}
    try { app.ScreenUpdating = false; } catch (es1) {}
    try {
      // 关键：用缓存的 Start/End 重建 Range，不依赖面板焦点下的 Selection
      var rng = doc.Range(s, e);
      var n0 = 0;
      try { n0 = Number(rng.End) - Number(rng.Start); } catch (en) {}
      if (!(n0 > 0)) { Utils.alert('导出范围无效，请重新读取选区。'); return false; }
      var path = dir.replace(/[\\/]+$/, '') + '\\' + name + '.docx';
      var res = ExportProcess._saveRangeAsDoc(app, doc, rng, path);
      if (!res.ok) {
        Utils.alert('导出失败：内容写入新文档未通过校验。\n' + (res.err || '') + '\n建议先按 Ctrl+S 保存源文档后重试。');
        return 0;
      }
      if (opts.openAfter) {
        try { app.Documents.Open(path); } catch (eo) {}
      }
      return 1;
    } catch (e2) {
      Utils.alert('导出失败：' + (e2.message || e2) + '\n请确认输出文件夹存在。'); return 0;
    } finally {
      try { app.ScreenUpdating = oldScreen; } catch (es3) {}
    }
  },

  /** 读段落大纲级别（1-6），只看大纲级别，不看样式名。读不到返回 0 */
  _outlineLevel: function (p) {
    var lvl = 0;
    try { lvl = parseInt(String(p.OutlineLevel).replace(/\D/g, ''), 10); } catch (e) {}
    if (!isFinite(lvl) || lvl < 1 || lvl > 6) return 0;
    return lvl;
  },

  /** 标题文字清洗（去段落标记/编号前缀） */
  _cleanHeading: function (t) {
    return String(t === null || t === undefined ? '' : t)
      .replace(/[\r\n\v\f\u0007]/g, '').replace(/^\s+|\s+$/g, '');
  },

  /** 扫描所有大纲级别标题，返回 {err,total,counts:{1..6},heads:{1..6:[{t,s}]}} */
  _scanHeadings: function () {
    var r = { err: '', total: 0, counts: {}, heads: {} };
    var d = Utils.getDoc();
    if (!d) { r.err = '当前没有打开的文档'; return r; }
    var lv;
    for (lv = 1; lv <= 6; lv++) { r.counts[lv] = 0; r.heads[lv] = []; }
    var ps = null;
    try { ps = d.Content.Paragraphs; } catch (e) { r.err = '无法读取文档段落'; return r; }
    var cnt = 0;
    try { cnt = Number(ps.Count) || 0; } catch (e2) {}
    for (var i = 1; i <= cnt; i++) {
      try {
        var p = ps.Item(i);
        var lvl2 = ExportProcess._outlineLevel(p);
        if (!lvl2) continue;
        var pr = p.Range;
        var pos = 0, txt = '';
        try { pos = Number(pr.Start) || 0; txt = ExportProcess._cleanHeading(pr.Text); } catch (e3) {}
        r.counts[lvl2]++;
        r.total++;
        r.heads[lvl2].push({ t: txt, s: pos });
      } catch (e4) {}
    }
    return r;
  },

  /** 识别标题级别（返回结构化结果，供面板显示各级数量） */
  detectLevels: function () {
    return ExportProcess._scanHeadings();
  },

  /** 诊断：把文档标题结构导出为可读文本，供面板「诊断」按钮显示 */
  diagnoseHeadings: function () {
    var lines = [];
    var d = Utils.getDoc();
    if (!d) return '当前没有打开的文档。';
    var name = '', paras = 0;
    try { name = String(d.Name || ''); } catch (e) {}
    try { paras = Number(d.Content.Paragraphs.Count) || 0; } catch (e2) {}
    var r = ExportProcess._scanHeadings();
    lines.push('文档：' + name);
    lines.push('段落总数：' + paras);
    if (r.err) { lines.push('错误：' + r.err); return lines.join('\n'); }
    lines.push('带大纲级别(1-6)的标题：' + r.total + ' 个');
    for (var k = 1; k <= 6; k++) {
      if (r.counts[k] > 0) {
        lines.push('  级别 ' + k + '：' + r.counts[k] + ' 个 → ' + (r.heads[k][0] ? r.heads[k][0].t : ''));
      }
    }
    if (!r.total) {
      lines.push('');
      lines.push('⚠ 这份文档没有设置大纲级别，所以按标题拆分拆不出文件。');
      lines.push('解决办法（在 WPS 里）：选中要做标题的段落 → 开始 → 样式 → 选「标题 1/2/3」，');
      lines.push('或 右键段落 → 段落 → 大纲级别 → 选 1 级。设置后点「识别」再拆。');
    }
    return lines.join('\n');
  },

  /** 按标题级别拆分文档 */
  splitByHeading: function (opts) {
    var level = parseInt(opts.level, 10) || 1;
    var dir = String(opts.dir || '').trim();
    if (!dir) { Utils.alert('请填写输出文件夹路径（建议用单独文件夹）。'); return false; }
    var d = Utils.getDoc();
    // 与面板「识别」同一口径：只看大纲级别（1-6），不看样式名
    var scan = ExportProcess._scanHeadings();
    if (scan.err) { Utils.alert(scan.err); return false; }
    var starts = scan.heads[level] || [];
    if (!starts.length) { Utils.alert('未找到大纲级别 ' + level + ' 的标题，请先点「识别」确认级别。'); return 0; }
    var app = Utils.getApplication();
    var docEnd = 0;
    try { docEnd = Number(d.Content.End) || 0; } catch (eDE) {}
    var n = 0, fail = 0, lastErr = '';
    var oldScreen = true;
    try { oldScreen = !!app.ScreenUpdating; } catch (es0) {}
    try { app.ScreenUpdating = false; } catch (es1) {}
    try {
      for (var i = 0; i < starts.length; i++) {
        try {
          var title = ExportProcess._cleanHeading(starts[i].t).replace(/[\\/:*?"<>|]/g, '_').substring(0, 40) || ('标题' + (i+1));
          var endPos = (i + 1 < starts.length) ? starts[i+1].s : docEnd;
          var rng = d.Range(starts[i].s, endPos);
          // 文件名 01_标题.docx / 02_…（超 99 个自动补位）
          var idx = String(i + 1);
          while (idx.length < 2) idx = '0' + idx;
          var path = dir.replace(/[\\/]+$/,'') + '\\' + idx + '_' + title + '.docx';
          // 与「导出选中页」同一套多路径落盘 + 内容校验，避免拆出空白文档
          var res = ExportProcess._saveRangeAsDoc(app, d, rng, path);
          if (res.ok) { n++; }
          else { fail++; lastErr = res.err || ''; }
          UI.status('正在拆分 ' + (i+1) + '/' + starts.length + '…', 'busy');
        } catch (e) { fail++; lastErr = (e.message || e); }
      }
    } finally {
      try { app.ScreenUpdating = oldScreen; } catch (es2) {}
    }
    if (fail > 0) {
      Utils.alert('拆分完成：成功 ' + n + ' 个，失败 ' + fail + ' 个。\n失败原因：' + lastErr + '\n建议先按 Ctrl+S 保存源文档后重试。');
    }
    return n;
  },

  /** 导出 PDF。scope: all(整篇)/sel(选区) */
  exportPdf: function (opts) {
    var d = Utils.getDoc();
    var dir = String(opts.dir || '').trim();
    var name = String(opts.name || '').trim() || d.Name.replace(/\.[^.]+$/, '');
    if (!dir) { Utils.alert('请填写输出文件夹路径。'); return false; }
    var path = dir.replace(/[\\/]+$/, '') + '\\' + name + '.pdf';
    try {
      var bm = opts.bookmarks ? 1 : 0;   // 1=按标题样式输出为书签
      if (opts.scope === 'sel') {
        // 优先用读取时缓存的 Start/End 重建 Range（点击面板后焦点在窗格，Selection 会丢）
        var rng = null;
        if (opts.info && opts.info.has && opts.info.end > opts.info.start) {
          rng = d.Range(opts.info.start, opts.info.end);
          if (opts.info.chars > 0 && !ExportProcess._contentOK(rng, opts.info.chars)) {
            try { rng = d.Range(opts.info.start, opts.info.end); } catch (er) { rng = null; }
          }
        }
        if (!rng) rng = Utils.getSelection().Range;
        ExportProcess._exportRange(rng, path, bm);
      } else {
        ExportProcess._exportDoc(d, path, bm);
      }
      if (opts.openAfter) {
        try { Utils.getApplication().Documents.Open(path); } catch (e) {}
      }
      return 1;
    } catch (e) {
      Utils.alert('导出 PDF 失败：' + (e.message || e) + '\n请确认路径有效且 WPS 支持 PDF 导出。'); return 0;
    }
  },

  /** 三级参数降级导出整篇（兼容不同 WPS 版本） */
  _exportDoc: function (doc, path, bm) {
    var steps = [
      function () { doc.ExportAsFixedFormat(path, 17, false, 0, 0, 0, 0, 0, true, true, bm, true, true, false); },
      function () { doc.ExportAsFixedFormat(path, 17, false, 0, 0, 0, 0, 0, true, true, bm); },
      function () { doc.ExportAsFixedFormat(path, 17); }
    ];
    for (var i = 0; i < steps.length; i++) {
      try { steps[i](); return true; } catch (e) {}
    }
    throw new Error('所有导出方式均失败');
  },

  /** 选区/range 导出（降级） */
  _exportRange: function (rng, path, bm) {
    var steps = [
      function () { rng.ExportAsFixedFormat(path, 17, false, 0, 0, 0, 0, 0, true, true, bm); },
      function () { rng.ExportAsFixedFormat(path, 17); }
    ];
    for (var i = 0; i < steps.length; i++) {
      try { steps[i](); return true; } catch (e) {}
    }
    throw new Error('选区导出失败');
  },

  /** 按标题级别把每一章导出为单独 PDF（复用标题扫描） */
  exportPdfByHeading: function (opts) {
    var level = parseInt(opts.level, 10) || 1;
    var dir = String(opts.dir || '').trim();
    if (!dir) { Utils.alert('请填写输出文件夹路径。'); return false; }
    var d = Utils.getDoc();
    var ps = d.Content.Paragraphs;
    var heads = [];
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
        if (lvl === level) heads.push({ title: String(p.Range.Text || '').replace(/[\r\a]/g, '').trim(), pos: p.Range.Start });
      } catch (e) {}
    }
    if (!heads.length) { Utils.alert('未找到标题' + level + '，请换一个级别。'); return 0; }
    var bm = opts.bookmarks ? 1 : 0;
    var n = 0;
    var total = heads.length;
    UI.freeze(true); UI.busy(true);
    try {
      for (var k = 0; k < total; k++) {
        try {
          var title = heads[k].title.replace(/[\\/:*?"<>|]/g, '_').substring(0, 40) || ('章节' + (k + 1));
          var endPos = (k + 1 < total) ? heads[k + 1].pos : d.Content.End;
          if (!(endPos > heads[k].pos)) continue;
          var rng = d.Range(heads[k].pos, endPos);
          var path = dir.replace(/[\\/]+$/, '') + '\\' + (k + 1) + '_' + title + '.pdf';
          ExportProcess._exportRange(rng, path, bm);
          n++;
          UI.status('正在导出第 ' + (k + 1) + '/' + total + ' 章…', 'busy');
        } catch (e) {}
      }
    } finally { UI.freeze(false); UI.busy(false); }
    return n;
  }
};
