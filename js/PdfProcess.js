/**
 * 标书工具箱 - PDF 转图片插入模块
 * 面板 ui/insert.html 的 PDF 页调用；全部 ES5 语法。
 *
 * 原理（与收费版同源、全部开源组件）：
 *   1) 面板 <input type="file"> 选 PDF → FileReader 读成 ArrayBuffer
 *   2) PDF.js（js/lib/pdfjs/）逐页渲染到 <canvas>
 *   3) canvas.toDataURL 得到 PNG/JPEG base64
 *   4) wps.FileSystem.writeAsBinaryString 把 base64 写成临时图片文件
 *   5) Selection.InlineShapes.AddPicture 插入文档
 *   6) 删除临时文件、释放 canvas
 *
 * 依赖脚本（必须在 insert.html 中按此顺序引入）：
 *   js/lib/pdfjs/pdf.min.js
 *   js/lib/pdfjs/pdf.worker.min.js   （静态引入，file:// 下 worker 才能主线程模式工作）
 *   js/lib/pdfjs/cmaps-data.js
 *   js/lib/pdfjs/cmap-factory.js
 *   js/PdfProcess.js
 */
var PdfProcess = {

  _session: null,   // 当前会话，用于中止

  /** 取临时目录（WPS 标准 Env.GetTempPath） */
  tempDir: function () {
    var d = '';
    try { d = String(wps.Env.GetTempPath() || ''); } catch (e) {}
    return d.replace(/[\\\/]$/, '');
  },

  /** 判断 PDF.js 是否已就绪 */
  ready: function () {
    return (typeof pdfjsLib !== 'undefined' && pdfjsLib && pdfjsLib.getDocument);
  },

  /** DPI → PDF.js scale（PDF 默认 72 DPI） */
  dpiToScale: function (dpi) {
    var d = parseFloat(dpi) || 200;
    if (d < 72) d = 72;
    if (d > 400) d = 400;
    return d / 72;
  },

  /* ============ 标题相关（对照收费版 piliangcharu / plcrpdf） ============ */

  /** 阿拉伯数字 → 中文数字（一 二 三 … 十 十一 … 二十） */
  toCnNum: function (n) {
    n = parseInt(n, 10);
    if (!isFinite(n) || n < 1) return String(n);
    var d = ['零', '一', '二', '三', '四', '五', '六', '七', '八', '九'];
    if (n < 10) return d[n];
    if (n < 20) return '十' + (n % 10 ? d[n % 10] : '');
    if (n < 100) return d[Math.floor(n / 10)] + '十' + (n % 10 ? d[n % 10] : '');
    if (n < 1000) {
      var h = Math.floor(n / 100), r = n % 100;
      var s = d[h] + '百';
      if (r === 0) return s;
      if (r < 10) return s + '零' + d[r];
      return s + PdfProcess.toCnNum(r);
    }
    return String(n);
  },

  /** 阿拉伯数字 → 圈号数字（① ② ③ … ⑳），超过 20 回落 (21) */
  toCircleNum: function (n) {
    n = parseInt(n, 10);
    if (!isFinite(n) || n < 1) return String(n);
    if (n <= 20) return String.fromCharCode(0x2460 + n - 1);
    return '(' + n + ')';
  },

  /** 构造标题文本：序号（可选）+ 去掉扩展名的文件名 */
  buildPdfTitle: function (seq, fileName, opts) {
    var name = String(fileName || '').replace(/\.pdf\s*$/i, '').replace(/\s+$/, '');
    if (!opts || !opts.noChecked) return name;
    var num;
    if (opts.noType === 'cn') num = PdfProcess.toCnNum(seq);
    else if (opts.noType === 'circle') num = PdfProcess.toCircleNum(seq);
    else num = String(seq);
    return String(opts.noPrefix || '') + num + String(opts.noSuffix || '') + name;
  },

  /** 按名字取样式对象（NameLocal / Name 双匹配，与图片模块一致） */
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
    // 兜底：Styles.Item(name) 通道；仍要核对名字，避免返回不匹配的样式对象
    try {
      var byName = doc.Styles.Item(name);
      if (byName && (String(byName.NameLocal) === name || String(byName.Name) === name)) return byName;
    } catch (e4) {}
    return null;
  },

  /** 给当前选区所在段落套样式：样式对象优先，字符串名兜底 */
  applyTitleStyle: function (sel, doc, name) {
    if (!name) return false;
    var sty = PdfProcess.getStyleByName(doc, name);
    var ok = false;
    if (sty) {
      try { sel.Paragraphs.Item(1).Style = sty; ok = true; } catch (e) {}
      if (!ok) { try { sel.Style = sty; ok = true; } catch (e2) {} }
    }
    if (!ok) { try { sel.Paragraphs.Item(1).Style = name; ok = true; } catch (e3) {} }
    return ok;
  },

  /**
   * 在光标处写一个 PDF 标题：分页 → 标题文本 → 段落样式 → 独立成段。
   * 返回 true 表示写入成功（序号计数器据此自增）。
   */
  writePdfTitle: function (sel, doc, title, opts) {
    try {
      try { sel.InsertBreak(7); } catch (e) {}   // wdPageBreak = 7：每个 PDF 从新的一页开始
      sel.TypeText(title);
      if (opts && opts.styleChecked && opts.styleName) {
        try { PdfProcess.applyTitleStyle(sel, doc, opts.styleName); } catch (e2) {}
      }
      try { sel.TypeParagraph(); } catch (e3) {}
      return true;
    } catch (e4) {
      return false;
    }
  },

  /**
   * 把单个 File 对象的某一页渲染成图片数据 URL。
   * 返回 Promise，resolve({url, ext, width, height})。
   */
  renderPage: function (pdfDoc, pageNum, scale, fmt, quality) {
    return pdfDoc.getPage(pageNum).then(function (page) {
      var viewport = page.getViewport({ scale: scale });
      var w = Math.ceil(viewport.width);
      var h = Math.ceil(viewport.height);
      if (!(w > 0) || !(h > 0)) throw new Error('页面尺寸异常');

      var canvas = document.createElement('canvas');
      canvas.width = w; canvas.height = h;
      var ctx = null;
      try { ctx = canvas.getContext('2d', { alpha: false }); } catch (e) {}
      if (!ctx) { try { ctx = canvas.getContext('2d'); } catch (e2) {} }
      if (!ctx) throw new Error('画布不可用（可能内存不足）');

      // 白色背景（PDF 透明区域），JPEG 无 alpha 必须补白
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, w, h);

      var task = page.render({ canvasContext: ctx, viewport: viewport, intent: 'print' });
      return task.promise.then(function () {
        var url = '';
        if (fmt === 'jpeg') { try { url = canvas.toDataURL('image/jpeg', quality || 0.85); } catch (e) {} }
        if (!url) { try { url = canvas.toDataURL('image/png'); } catch (e) {} }
        canvas.width = 0; canvas.height = 0;  // 归还后备存储
        return { url: url, ext: (fmt === 'jpeg' && url.indexOf('data:image/jpeg') === 0) ? 'jpg' : 'png',
                 width: w, height: h };
      }, function (err) {
        canvas.width = 0; canvas.height = 0;
        throw err;
      });
    });
  },

  /** base64 dataURL → 临时图片文件，返回完整路径 */
  writeTempImage: function (dataUrl, ext, index) {
    var b64 = String(dataUrl || '').split(',')[1] || '';
    var binary = '';
    try { binary = atob(b64); } catch (e) { return ''; }
    var name = 'tbx_pdf_' + Date.now() + '_' + index + '.' + ext;
    var path = PdfProcess.tempDir() + '\\' + name;
    try {
      var ret = wps.FileSystem.writeAsBinaryString(path, binary);
      // 部分版本返回 null/undefined 表示成功，返回其它值视为失败
      if (ret === false) return '';
      return path;
    } catch (e) { return ''; }
  },

  /** 删除临时文件（静默） */
  removeTemp: function (path) {
    try { wps.FileSystem.Remove(path); } catch (e) {}
  },

  /**
   * 主入口：把选中的 PDF 文件逐页转图片并插入文档。
   * files: File[]（来自 input[type=file]）
   * opts: { dpi, format, quality, asTitle, pageSize, onProgress(msg,cur,total), onDone(success,fail,msg) }
   */
  convertAndInsert: function (files, opts) {
    if (!PdfProcess.ready()) {
      Utils.alert('PDF 引擎未加载，请重启 WPS 后重试。');
      if (opts.onDone) opts.onDone(0, files.length, 'PDF 引擎未加载');
      return;
    }
    if (!Utils.hasDoc()) {
      Utils.alert('请先打开一个 WPS 文字文档。');
      if (opts.onDone) opts.onDone(0, files.length, '未打开文档');
      return;
    }
    var app = Utils.getApplication();
    var doc = Utils.getDoc();
    var sel = Utils.getSelection();
    var session = { aborted: false, tempFiles: [], pdfDocs: [] };
    PdfProcess._session = session;

    var dpi = opts.dpi || 200;
    var scale = PdfProcess.dpiToScale(dpi);
    var fmt = opts.format === 'jpeg' ? 'jpeg' : 'png';
    var quality = opts.quality || 0.85;
    var fileList = [];
    for (var i = 0; i < files.length; i++) fileList.push(files[i]);

    var totalPages = 0, donePages = 0, success = 0, fail = 0, pdfCount = 0;
    function progress(msg) { if (opts.onProgress) opts.onProgress(msg, donePages, totalPages); }
    function finish() {
      // 清理所有临时文件
      for (var t = 0; t < session.tempFiles.length; t++) PdfProcess.removeTemp(session.tempFiles[t]);
      session.tempFiles = [];
      for (var d = 0; d < session.pdfDocs.length; d++) {
        try { session.pdfDocs[d].destroy(); } catch (e) {}
      }
      session.pdfDocs = [];
      var msg = '转换完成：成功 ' + success + ' 页';
      if (fail) msg += '，失败 ' + fail + ' 页';
      if (opts.onDone) opts.onDone(success, fail, msg);
    }

    // 版心宽度（用于把插入的图片设为页宽）
    var availW = 0;
    try { var ps = sel.Sections.Item(1).PageSetup; availW = ps.PageWidth - ps.LeftMargin - ps.RightMargin; } catch (e) {}
    if (!(availW > 0)) { try { var ps2 = doc.PageSetup; availW = ps2.PageWidth - ps2.LeftMargin - ps2.RightMargin; } catch (e2) {} }

    function insertOne(path, fileName) {
      try {
        try { sel.Collapse(1); } catch (e) {}  // 折叠到锚点
        var img = sel.InlineShapes.AddPicture(path, false, true);  // 嵌入保存
        if (opts.toWidth !== false && availW > 0) {
          try { img.LockAspectRatio = -1; img.Width = availW; } catch (e) {}
        }
        // 图片所在段落复位，避免正文样式首行缩进/固定行距挤压图片
        try {
          var pf = img.Range.ParagraphFormat;
          pf.FirstLineIndent = 0; pf.LeftIndent = 0; pf.RightIndent = 0;
          pf.SpaceBefore = 0; pf.SpaceAfter = 0; pf.LineSpacingRule = 0;
        } catch (e) {}
        // 折叠选区到图片之后，便于下一张续插
        try { var endPos = img.Range.End; sel.SetRange(endPos, endPos); } catch (e) {}
        try { sel.TypeParagraph(); } catch (e) {}
        success++;
      } catch (e) { fail++; }
    }

    // 逐个文件处理（异步串行）
    function processFile(idx) {
      if (idx >= fileList.length) { finish(); return; }
      if (session.aborted) { finish(); return; }
      var file = fileList[idx];
      progress('正在读取：' + file.name);
      var reader = new FileReader();
      reader.onload = function () {
        var buf = reader.result;
        var docOpts = { data: buf };
        // 注入 CMap，解决未嵌入中文字体的 PDF 文字丢失
        try { if (typeof PDFRenderOptions === 'function') docOpts = PDFRenderOptions(buf); } catch (e) {}
        var p;
        try { p = pdfjsLib.getDocument(docOpts).promise; }
        catch (e) { fail++; processFile(idx + 1); return; }
        p.then(function (pdfDoc) {
          if (session.aborted) { try { pdfDoc.destroy(); } catch (e) {} finish(); return; }
          session.pdfDocs.push(pdfDoc);
          totalPages += pdfDoc.numPages;

          // 文件名作为标题（对照收费版：解析成功后才写；分页→序号→样式→独立成段；序号只数标题、成功才自增）
          if (opts.asTitle) {
            var title = PdfProcess.buildPdfTitle(pdfCount + 1, file.name, opts);
            if (PdfProcess.writePdfTitle(sel, doc, title, opts)) pdfCount++;
          }

          function processPage(pn) {
            if (pn > pdfDoc.numPages) { processFile(idx + 1); return; }
            if (session.aborted) { finish(); return; }
            progress('正在转换：' + file.name + ' 第 ' + pn + '/' + pdfDoc.numPages + ' 页');
            PdfProcess.renderPage(pdfDoc, pn, scale, fmt, quality).then(function (out) {
              var path = PdfProcess.writeTempImage(out.url, out.ext, donePages);
              if (path) {
                session.tempFiles.push(path);
                insertOne(path, file.name);
                PdfProcess.removeTemp(path);
                // 从待清理列表移除已删的
                var k = session.tempFiles.indexOf(path);
                if (k >= 0) session.tempFiles.splice(k, 1);
              } else {
                fail++;
              }
              donePages++;
              progress('已完成 ' + donePages + '/' + totalPages + ' 页');
              setTimeout(function () { processPage(pn + 1); }, 0);
            }).catch(function (err) {
              fail++; donePages++;
              setTimeout(function () { processPage(pn + 1); }, 0);
            });
          }
          processPage(1);
        }).catch(function (err) {
          fail++;
          progress('解析失败：' + file.name);
          setTimeout(function () { processFile(idx + 1); }, 0);
        });
      };
      reader.onerror = function () { fail++; processFile(idx + 1); };
      reader.readAsArrayBuffer(file);
    }

    progress('准备转换 ' + fileList.length + ' 个 PDF…');
    setTimeout(function () { processFile(0); }, 30);
  },

  /** 中止当前转换 */
  abort: function () {
    if (PdfProcess._session) PdfProcess._session.aborted = true;
  }
};
