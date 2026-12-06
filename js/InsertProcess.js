/**
 * 标书工具箱 - 批量插入模块
 * 面板 ui/insert.html 调用；全部 ES5 语法。
 * 功能：批量插入 Word 文件、文件夹图片、图片多列多行、PDF 引导。
 * 依赖 WPS JSAPI 的文件选择对话框；若版本不支持，给出手动选择路径的方式。
 */
var InsertProcess = {

  /** 选择文件（WPS JSA 的 OpenFileDialog，部分版本可用） */
  pickFiles: function (multi, filter) {
    try {
      var app = Utils.getApplication();
      var dlg = app.FileDialog ? app.FileDialog(3) : null; // msoFileDialogFilePicker=3
      if (!dlg) return null;
      dlg.AllowMultiSelect = !!multi;
      try { dlg.Filters.Clear(); dlg.Filters.Add('可选文件', filter || '*.*'); } catch (e) {}
      if (dlg.Show() !== -1) return null;
      var arr = [];
      for (var i = 1; i <= dlg.SelectedItems.Count; i++) arr.push(dlg.SelectedItems.Item(i));
      return arr;
    } catch (e) { return null; }
  },

  /** 批量插入 Word 文件（合并） */
  mergeWord: function (opts) {
    var files = opts.files || [];
    if (!files.length) {
      files = InsertProcess.pickFiles(true, '*.doc;*.docx');
    }
    if (!files || !files.length) {
      Utils.alert('未选择文件。请在输入框中每行填写一个 Word 文件的完整路径，或点击"选择文件"按钮。');
      return false;
    }
    var sel = Utils.getSelection();
    if (!sel) { Utils.alert('请先打开文档。'); return false; }
    var pageBreak = !!opts.pageBreak;
    UI.freeze(true);
    var n = 0, k = 0;
    for (var i = 0; i < files.length; i++) {
      var f = String(files[i]).trim();
      if (!f) continue;
      try {
        // InsertFile: Range, FileName, ConfirmConversions, Link, Attachment
        sel.Range.InsertFile(f, false, false, false);
        n++;
        if (pageBreak && i < files.length - 1) {
          try { sel.Range.InsertBreak(7); } catch (e) { try { sel.Range.InsertParagraphAfter(); } catch (e2) {} }
        } else {
          try { sel.Range.InsertParagraphAfter(); } catch (e3) {}
        }
        try { sel.Collapse(0); } catch (e) {} // wdCollapseEnd=0
      } catch (e) { k++; }
    }
    UI.freeze(false);
    if (k) Utils.alert('有 ' + k + ' 个文件插入失败，请检查路径是否正确。');
    return n;
  },

  /** 插入文件夹图片（按顺序） */
  folderImages: function (opts) {
    var files = opts.files || [];
    if (!files.length) files = InsertProcess.pickFiles(true, '*.jpg;*.jpeg;*.png;*.bmp;*.gif;*.tif;*.tiff');
    if (!files || !files.length) { Utils.alert('未选择图片文件。'); return false; }
    var sel = Utils.getSelection();
    if (!sel) { Utils.alert('请先打开文档。'); return false; }
    var toWidth = opts.toWidth !== false;
    var pageW = 0;
    try { var ps = Utils.getDoc().PageSetup; pageW = ps.PageWidth - ps.LeftMargin - ps.RightMargin; } catch (e) {}
    var arr = [];
    for (var i = 0; i < files.length; i++) { if (String(files[i]).trim()) arr.push(String(files[i]).trim()); }
    UI.batch(arr, function (f, i) {
      try {
        var r = sel.Range;
        var img = r.InlineShapes.AddPicture(f);
        if (toWidth && pageW > 0) {
          var ratio = 1;
          try { ratio = img.Height / img.Width; } catch (e) {}
          img.LockAspectRatio = false;
          img.Width = pageW;
          img.Height = pageW * ratio;
        }
        try { r.InsertParagraphAfter(); } catch (e) {}
        try { sel.Collapse(0); } catch (e) {}
        return 1;
      } catch (e) { return false; }
    }, '插入文件夹图片');
    return arr.length;
  },

  /** 图片多列多行（插入表格并逐格放图） */
  imageGrid: function (opts) {
    var files = opts.files || [];
    if (!files.length) files = InsertProcess.pickFiles(true, '*.jpg;*.jpeg;*.png;*.bmp;*.gif');
    if (!files || !files.length) { Utils.alert('未选择图片文件。'); return false; }
    var cols = parseInt(opts.cols, 10) || 2;
    if (cols < 1 || cols > 10) { Utils.alert('列数需在 1-10 之间。'); return false; }
    var rows = Math.ceil(files.length / cols);
    var sel = Utils.getSelection();
    if (!sel) { Utils.alert('请先打开文档。'); return false; }
    try {
      var tbl = sel.Range.Tables.Add(sel.Range, rows, cols);
      var cellW = 0;
      try { cellW = tbl.Columns.Item(1).Width - 8; } catch (e) {}
      var n = 0;
      for (var i = 0; i < files.length; i++) {
        try {
          var cell = tbl.Cell(Math.floor(i / cols) + 1, (i % cols) + 1);
          var r = cell.Range;
          r.Text = '';
          var img = r.InlineShapes.AddPicture(String(files[i]).trim());
          if (cellW > 0) {
            var ratio = 1;
            try { ratio = img.Height / img.Width; } catch (e) {}
            img.LockAspectRatio = false;
            img.Width = cellW;
            img.Height = cellW * ratio;
          }
          if (opts.withName) {
            var name = String(files[i]).split(/[\\/]/).pop();
            try { r.InsertAfter('\n' + name); } catch (e) {}
          }
          n++;
        } catch (e) {}
      }
      return n;
    } catch (e) { Utils.alert('插入图片阵列失败：' + (e.message || e)); return 0; }
  },

  /** PDF 引导 */
  pdfGuide: function () {
    Utils.alert(
      '批量插入 PDF 说明：\n\n' +
      'WPS 的 JSA 引擎无法直接解析 PDF 并逐页转图片。可用以下免费方案：\n\n' +
      '方案 A（推荐）：先用 WPS PDF 或浏览器把 PDF 另存为图片，\n' +
      '  再用本工具「文件夹图片」功能批量插入。\n\n' +
      '方案 B：使用 LibreOffice / 在线免费 PDF 转图片工具，\n' +
      '  导出为 PNG/JPG 后批量插入。\n\n' +
      '批量插入 Word 文件、图片阵列等功能本工具可直接完成。',
      'PDF 插入引导');
    return 0;
  }
};
