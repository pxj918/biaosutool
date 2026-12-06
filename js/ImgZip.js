/**
 * ============================================================
 * 图片压缩（原地替换版，供「图片批量处理」面板的"图片压缩"卡片调用）
 * ============================================================
 * 为什么必须走 docx 包：
 *   WPS 加载项的 COM API **拿不到图片字节**（InlineShape 没有任何导出图片数据的接口），
 *   也没有内置的"压缩图片"方法。网上流传的 JS 宏只是改 InlineShape.Width/Height，
 *   改的是**显示尺寸**，完全不减小文件体积，是常见误区。
 *   docx 本质是 zip，只有从包里的 word/media/* 拿到原图才能真正压小。
 *
 * 完整流水线（不产生任何额外文档，直接改当前文档）：
 *   ① 确保文档已保存到磁盘（doc.Saved 为 false 时先 doc.Save()）
 *   ② FileSystem.readAsBinaryString(doc.FullName)  读磁盘上的原文档
 *   ③ JSZip.loadAsync + Docx.readDocx              解包，拿到 media:{路径: Uint8Array}
 *   ④ 解析 document.xml 得出"图片在文档中的出现顺序"与各自显示尺寸
 *   ⑤ Canvas 逐张重编码（一次解码 → 三档各编码一次）
 *   ⑥ 把压缩后的图片写成临时图片文件
 *   ⑦ Range.Delete() + Range.InlineShapes.AddPicture() 逐张原地替换
 *   ⑧ 删除全部临时文件
 *
 * ★★★ 踩过的坑（务必保留这些判断）：
 *   1) wps.FileSystem.readAsBinaryString 在**读取失败时返回 false**（不是 null），
 *      不显式判断 false 会把失败当成功，后续拿着布尔值当数据用。
 *   2) doc.SaveCopyAs() 在本环境**不会真正生成副本文件**，导致后续读取全部失败
 *      （表现为 readAsBinaryString 返回 false、ReadFile 抛 "Wrong path!"）。
 *      所以不依赖它，直接读 doc.FullName。
 *   3) 替换必须**从后往前**做，且用 InlineShapes 的索引（而非缓存的 COM 对象），
 *      否则前面的替换会让后面的索引错位。
 *   4) InlineShapes 里除了图片还有 OLE/图表等对象，必须按 Type 过滤出图片，
 *      并与 document.xml 解析出的图片顺序做**数量校验**，对不上就中止，绝不硬替换。
 *   5) **.doc 完全不支持**：老版 .doc 是 OLE2 复合文档（头 D0CF11E0），不是 zip，
 *      没有 word/media 可解，从原理上就拿不到原图。必须在读文件前按扩展名拦下并给出
 *      可操作提示；同时按**真实文件头**再验一道（防改名文件）。见 HINT_DOC / HINT_NOT_ZIP。
 *   6) **画布/组合/文本框里的图必须跳过**（真实案例 1.docx：81 张正文图 + 画布内 4 张
 *      → 误报"81 vs 85"中止）：画布(wordprocessingCanvas)、组合(wordprocessingGroup)
 *      在 COM 里是**整体对象**（类型不是 3/4），里面的子图不在 Document.InlineShapes
 *      里，COM 拿不到它们的位置；文本框(txbx)/mc:Fallback 内的图同理。所以 XML 解析
 *      时只认 graphicData uri = picture 的纯图片 inline，容器内的一律跳过并计数，
 *      在结果里明示用户"有 N 张容器内图片未参与压缩"，而不是含糊地让用户去"另存为"。
 *
 * 依赖：JSZip、Docx（../../js/docxUtils.js）
 * 环境：ES5，WPS 加载项侧边栏（Chromium 内核，支持 Canvas / Blob / Promise）
 * ============================================================
 */
var ImgZip = (function () {

  /** 1 英寸 = 914400 EMU */
  var EMU_PER_INCH = 914400;

  /** docx 内图片的总字节数上限，超过就提示（避免内存吃紧） */
  var BIG_WARN = 150 * 1024 * 1024;

  /**
   * 三档压缩强度。
   * dpi     —— 按图片在文档中的**显示尺寸**换算需要的像素（显示 5cm 宽的图，150dpi 下只需 295px）
   * maxEdge —— 长边硬上限，兜住那些"显示很小但原始像素巨大"的图
   * quality —— JPEG 质量（PNG 无损，忽略此项，只靠降像素）
   */
  var LEVELS = {
    light: { key: 'light', name: '轻度', dpi: 220, quality: 85, maxEdge: 2200, desc: '长边不超过 2200px · 质量 85 · 保留打印质量' },
    std:   { key: 'std',   name: '标准', dpi: 150, quality: 75, maxEdge: 1600, desc: '长边不超过 1600px · 质量 75 · 适合屏幕阅读与投屏' },
    max:   { key: 'max',   name: '极限', dpi: 96,  quality: 60, maxEdge: 1100, desc: '长边不超过 1100px · 质量 60 · 适合上传与邮件发送' }
  };

  var LEVEL_KEYS = ['light', 'std', 'max'];

  /** 可重编码的图片扩展名 → 输出 MIME（其余一律跳过） */
  var ENCODABLE = {
    '.png': 'image/png',
    '.jpg': 'image/jpeg',
    '.jpeg': 'image/jpeg',
    '.webp': 'image/webp'
  };

  /* ============================================================
   * 文件系统通道
   * ============================================================ */

  function getFSList() {
    var out = [];
    try {
      if (typeof wps !== 'undefined' && wps.FileSystem) { out.push({ o: wps.FileSystem, tag: 'wps.FileSystem' }); }
    } catch (e) {}
    try {
      if (typeof Application !== 'undefined' && Application.FileSystem) { out.push({ o: Application.FileSystem, tag: 'Application.FileSystem' }); }
    } catch (e) {}
    return out;
  }

  /** 读取结果是否无效（false/null/undefined/空串 都算失败） */
  function bad(v) {
    return v === false || v === null || v === undefined || v === '' || v === 0;
  }

  /** Uint8Array → 二进制字符串（每字符 1 字节；分块避免 apply 调用栈溢出） */
  function bytesToBinaryString(bytes) {
    var bin = '';
    var chunk = 0x8000;
    for (var i = 0; i < bytes.length; i += chunk) {
      bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return bin;
  }

  /**
   * 读二进制。返回 { ok, data, kind:'binstr', via, err }
   */
  function readBinary(path) {
    var cands = getFSList();
    if (cands.length === 0) {
      return { ok: false, err: '当前 WPS 未暴露 FileSystem 对象，无法读取文档', via: '' };
    }
    var tried = [];
    for (var i = 0; i < cands.length; i++) {
      var o = cands[i].o;
      var tag = cands[i].tag;
      if (o && typeof o.readAsBinaryString === 'function') {
        var s = null;
        try { s = o.readAsBinaryString(path); } catch (e1) { s = null; tried.push(tag + '.readAsBinaryString: ' + errMsg(e1)); }
        if (!bad(s)) {
          return { ok: true, data: String(s), kind: 'binstr', via: tag + '.readAsBinaryString', err: '' };
        }
        if (tried.length === 0) { tried.push(tag + '.readAsBinaryString 返回失败值（文件不存在或不可读）'); }
      } else {
        tried.push(tag + ' 无 readAsBinaryString');
      }
      if (o && typeof o.ReadFile === 'function') {
        var d = null;
        try { d = o.ReadFile(path); } catch (e2) { d = null; tried.push(tag + '.ReadFile: ' + errMsg(e2)); }
        if (!bad(d)) {
          var kind = (typeof d === 'string') ? 'binstr' : 'buffer';
          return { ok: true, data: d, kind: kind, via: tag + '.ReadFile', err: '' };
        }
      }
    }
    return { ok: false, err: tried.join('；'), via: '' };
  }

  /** 写二进制。bytes 为 Uint8Array。返回 { ok, via, err } */
  function writeBinary(path, bytes) {
    var cands = getFSList();
    if (cands.length === 0) { return { ok: false, err: '当前 WPS 未暴露 FileSystem 对象', via: '' }; }
    var tried = [];
    for (var i = 0; i < cands.length; i++) {
      var o = cands[i].o;
      var tag = cands[i].tag;
      if (o && typeof o.writeAsBinaryString === 'function') {
        try {
          o.writeAsBinaryString(path, bytesToBinaryString(bytes));
          return { ok: true, via: tag + '.writeAsBinaryString', err: '' };
        } catch (e1) { tried.push(tag + '.writeAsBinaryString: ' + errMsg(e1)); }
      } else { tried.push(tag + ' 无 writeAsBinaryString'); }
      if (o && typeof o.WriteFile === 'function') {
        try { o.WriteFile(path, bytes.buffer); return { ok: true, via: tag + '.WriteFile(ArrayBuffer)', err: '' }; }
        catch (e2) { tried.push(tag + '.WriteFile(buf): ' + errMsg(e2)); }
        try { o.WriteFile(path, bytesToBinaryString(bytes)); return { ok: true, via: tag + '.WriteFile(string)', err: '' }; }
        catch (e3) { tried.push(tag + '.WriteFile(str): ' + errMsg(e3)); }
      }
    }
    return { ok: false, err: tried.join('；'), via: '' };
  }

  function removeFile(path) {
    var cands = getFSList();
    for (var i = 0; i < cands.length; i++) {
      var o = cands[i].o;
      if (o && typeof o.Remove === 'function') {
        try { o.Remove(path, false); return true; } catch (e) {}
        try { o.Remove(path); return true; } catch (e2) {}
      }
    }
    return false;
  }

  /* ---------------- 文档格式判定 ----------------
   * .docx 的本质是 zip（头为 PK\x03\x04），而老版 .doc 是 OLE2 复合文档
   * （头为 D0CF11E0），图片和文字揉在同一个二进制流里，没有"单独取出原图"这回事。
   * 整个压缩流程建立在"解包 zip 拿 word/media 原图"上，所以对 .doc 从原理上就不成立。
   * 必须在解包前挡住它 —— 否则会抛出一句跟文档格式毫不相干的 JSZip 英文报错。 */

  /** 老版 .doc 的提示（可操作） */
  var HINT_DOC = '当前文档是老版 .doc 格式，图片压缩只能处理 .docx。' +
    '请点「文件 → 另存为」，文件类型选「Word 文档 (*.docx)」，保存后用新文档再执行。';
  /** 扩展名对但内容不是 zip 时的提示（改名文件 / 损坏文件） */
  var HINT_NOT_ZIP = '这个文件的内容不是 .docx 格式（可能被改过扩展名，或文件已损坏）。' +
    '请点「文件 → 另存为」保存一份 .docx（Word 文档）后再执行。';

  /** 比对数据头的前几个字节；kind 为 'binstr'（二进制字符串）或 'buffer'（ArrayBuffer） */
  function headMatch(data, kind, sig) {
    if (!data) { return false; }
    if (kind === 'binstr') {
      if (data.length < sig.length) { return false; }
      for (var i = 0; i < sig.length; i++) {
        if (data.charCodeAt(i) !== sig[i]) { return false; }
      }
      return true;
    }
    var n = Math.min(sig.length, data.byteLength || 0);
    if (n < sig.length) { return false; }
    var b = new Uint8Array(data, 0, n);
    for (var j = 0; j < sig.length; j++) {
      if (b[j] !== sig[j]) { return false; }
    }
    return true;
  }

  /** 是不是 zip（.docx 的底层容器，头 PK\x03\x04） */
  function isZipHead(data, kind) { return headMatch(data, kind, [0x50, 0x4B, 0x03, 0x04]); }

  /** 是不是 OLE2 复合文档（老版 .doc 的容器，头 D0CF11E0） */
  function isOleHead(data, kind) { return headMatch(data, kind, [0xD0, 0xCF, 0x11, 0xE0]); }

  function errMsg(e) { return (e && e.message) ? e.message : String(e); }  /* ============================================================
   * 图片重编码
   * ============================================================ */

  function blobToBytes(blob) {
    if (!blob) { return Promise.resolve(null); }
    if (blob.arrayBuffer) {
      return blob.arrayBuffer().then(function (buf) { return new Uint8Array(buf); });
    }
    return new Promise(function (resolve) {
      try {
        var fr = new FileReader();
        fr.onload = function () { resolve(new Uint8Array(fr.result)); };
        fr.onerror = function () { resolve(null); };
        fr.readAsArrayBuffer(blob);
      } catch (e) { resolve(null); }
    });
  }

  function base64ToBytes(b64) {
    try {
      var bin = atob(b64);
      var out = new Uint8Array(bin.length);
      for (var i = 0; i < bin.length; i++) { out[i] = bin.charCodeAt(i) & 0xff; }
      return out;
    } catch (e) { return null; }
  }

  function canvasToBytes(canvas, mime, quality) {
    return new Promise(function (resolve) {
      if (canvas.toBlob) {
        try {
          canvas.toBlob(function (blob) {
            if (!blob) { resolve(null); return; }
            blobToBytes(blob).then(resolve, function () { resolve(null); });
          }, mime, quality);
          return;
        } catch (e) {}
      }
      try {
        var url = canvas.toDataURL(mime, quality);
        var i = url.indexOf(',');
        if (i < 0) { resolve(null); return; }
        resolve(base64ToBytes(url.substring(i + 1)));
      } catch (e2) { resolve(null); }
    });
  }

  /** 解码图片（失败返回 null —— EMF/WMF 等矢量图会走到这里，被自动跳过） */
  function decodeImage(bytes, mime) {
    return new Promise(function (resolve) {
      var url = null;
      try {
        var blob = new Blob([bytes], { type: mime });
        url = URL.createObjectURL(blob);
      } catch (e) { resolve(null); return; }
      var img = new Image();
      img.onload = function () { try { URL.revokeObjectURL(url); } catch (e) {} resolve(img); };
      img.onerror = function () { try { URL.revokeObjectURL(url); } catch (e) {} resolve(null); };
      img.src = url;
    });
  }

  /** 计算某张图在某一档下的目标像素（按显示尺寸换算，再叠长边上限） */
  function targetSize(w0, h0, disp, level) {
    var scale = 1;
    if (disp && disp.cx > 0 && disp.cy > 0) {
      var wIn = disp.cx / EMU_PER_INCH;
      var hIn = disp.cy / EMU_PER_INCH;
      scale = Math.min(scale, (wIn * level.dpi) / w0, (hIn * level.dpi) / h0);
    }
    var longEdge = Math.max(w0, h0);
    if (longEdge * scale > level.maxEdge) { scale = Math.min(scale, level.maxEdge / longEdge); }
    if (scale > 1) { scale = 1; }
    return { w: Math.max(1, Math.round(w0 * scale)), h: Math.max(1, Math.round(h0 * scale)), scale: scale };
  }

  /**
   * 一张图 → 三档压缩结果。
   * 只解码一次，三档各画一次 canvas 编码一次（比"每档解一次"快得多）。
   * 返回 Promise<{ orig:{w,h}, light:bytes|null, std:..., max:... }>
   */
  function compressAllLevels(bytes, mime, disp) {
    return decodeImage(bytes, mime).then(function (img) {
      if (!img) { return null; }
      var w0 = img.naturalWidth || img.width || 0;
      var h0 = img.naturalHeight || img.height || 0;
      if (!w0 || !h0) { return null; }
      var out = { orig: { w: w0, h: h0 } };

      function one(key) {
        var level = LEVELS[key];
        var t = targetSize(w0, h0, disp, level);
        var canvas = document.createElement('canvas');
        canvas.width = t.w;
        canvas.height = t.h;
        var ctx = null;
        try { ctx = canvas.getContext('2d'); } catch (e) {}
        if (!ctx) { out[key] = null; return Promise.resolve(); }
        if (ctx.imageSmoothingEnabled !== undefined) { ctx.imageSmoothingEnabled = true; }
        if (ctx.imageSmoothingQuality) { ctx.imageSmoothingQuality = 'high'; }
        try { ctx.drawImage(img, 0, 0, t.w, t.h); } catch (e2) { out[key] = null; return Promise.resolve(); }
        var outMime = (mime === 'image/png') ? 'image/png' : 'image/jpeg';
        var q = (outMime === 'image/png') ? undefined : (level.quality / 100);
        return canvasToBytes(canvas, outMime, q).then(function (b) {
          // 压了反而更大（调色板 PNG 转 32 位 RGBA 常见）→ 该档放弃，沿用原图
          out[key] = (b && b.length && b.length < bytes.length * 0.98) ? b : null;
        }, function () { out[key] = null; });
      }

      return one('light').then(function () { return one('std'); })
        .then(function () { return one('max'); })
        .then(function () { return out; });
    });
  }

  /* ============================================================
   * 从 document.xml 取"图片出现顺序"与显示尺寸
   * ============================================================ */

  /** DrawingML 图片命名空间的 graphicData uri —— 只有它是"一张独立嵌入图"；
   *  画布(.../wordprocessingCanvas)、组合(.../wordprocessingGroup)、图表、SmartArt
   *  的 uri 都不是它，里面的图 COM 看不见，必须跳过（见文件头"坑 6"） */
  var PIC_GD_URI = 'http://schemas.openxmlformats.org/drawingml/2006/picture';

  /** 元素是否处于指定 localName 的某个祖先之下（沿 parentNode 向上走） */
  function hasAncestor(el, names) {
    var p = el.parentNode;
    while (p && p.nodeType === 1) {
      if (names.indexOf(Docx.localName(p)) >= 0) { return true; }
      p = p.parentNode;
    }
    return false;
  }

  function getEmbedId(el) {
    var v = Docx.attr(el, 'r:embed');
    if (v) { return v; }
    v = Docx.attr(el, 'embed');
    if (v) { return v; }
    var attrs = el.attributes;
    if (attrs) {
      for (var i = 0; i < attrs.length; i++) {
        var n = attrs[i].nodeName || '';
        if (/:embed$/.test(n)) { return attrs[i].nodeValue; }
      }
    }
    return null;
  }

  /** 数一个元素里指向 word/media 的 blip 引用数（用于统计"容器内跳过了几张"） */
  function countMediaBlips(el, rels) {
    var n = 0;
    var blips = Docx.find(el, 'blip');
    for (var i = 0; i < blips.length; i++) {
      var rid = getEmbedId(blips[i]);
      var p = rid ? rels[rid] : null;
      if (p && p.indexOf('word/media/') === 0) { n++; }
    }
    return n;
  }

  /**
   * 按文档顺序列出所有**可独立压缩**的嵌入型图片。
   * ★ 只认 graphicData uri = picture 的纯图片 wp:inline：
   *   - 画布 / 组合 / 图表 / SmartArt 等容器里的图：COM 的 InlineShapes 看不见
   *     （画布是整体对象），数进去必然与 COM 口径对不上；
   *   - 文本框(txbx)/mc:Fallback 里嵌的纯图片：COM 同样看不见，一并跳过；
   *   - 取 blip 只走 pic:pic → blipFill 路径，防 extLst/效果数据里再藏第二个引用。
   * 返回 { order: [{ mediaPath, cx, cy }], containerBlips: 容器内被跳过的图片数 }
   * order 的顺序 = 文档中可压缩嵌入型图片的顺序 = doc.InlineShapes 中 Type 3 对象的顺序
   */
  function collectInlineOrder(docDoc, rels) {
    var out = [];
    var containerBlips = 0;
    if (!docDoc || !docDoc.documentElement || !rels) {
      return { order: out, containerBlips: containerBlips };
    }
    var inlines = Docx.find(docDoc.documentElement, 'inline');
    for (var i = 0; i < inlines.length; i++) {
      var c = inlines[i];
      var gd = Docx.findFirst(c, 'graphicData');
      var uri = gd ? (Docx.attr(gd, 'uri') || '') : '';
      // 画布/组合/图表等容器：跳过，但把里面的图数出来供结果提示
      if (uri !== PIC_GD_URI) {
        containerBlips += countMediaBlips(c, rels);
        continue;
      }
      // 纯图片但嵌在文本框/AlternateContent 兜底里：COM 看不见，同样跳过
      if (hasAncestor(c, ['txbx', 'Fallback'])) {
        containerBlips += countMediaBlips(c, rels);
        continue;
      }
      var cx = 0, cy = 0;
      var ext = Docx.findFirst(c, 'extent');
      if (ext) {
        cx = parseInt(Docx.attr(ext, 'cx'), 10) || 0;
        cy = parseInt(Docx.attr(ext, 'cy'), 10) || 0;
      }
      // 只取 pic:pic → blipFill 路径上的主 blip
      var pics = Docx.find(c, 'pic');
      for (var j = 0; j < pics.length; j++) {
        var blip = Docx.findFirst(pics[j], 'blip');
        if (!blip) { continue; }
        var rid = getEmbedId(blip);
        if (!rid) { continue; }
        var p = rels[rid];
        if (!p || p.indexOf('word/media/') !== 0) { continue; }
        out.push({ mediaPath: p, cx: cx, cy: cy });
      }
    }
    return { order: out, containerBlips: containerBlips };
  }

  /** 文档中可压缩的嵌入型图片在 InlineShapes 里的索引（1 基）。
   *  ★ 只认 Type 3（嵌入图片）：Type 4 是链接图，字节不在包内压不了，
   *    而 XML 侧解析不出它的引用——留着必然造成两边数量对不上的反向错位 */
  function collectPicIndexes(doc) {
    var idxs = [];
    var n = 0;
    try { n = doc.InlineShapes.Count; } catch (e) { return idxs; }
    for (var i = 1; i <= n; i++) {
      try {
        var s = doc.InlineShapes.Item(i);
        var t = s.Type;
        // wdInlineShapePicture=3（Type 4 链接图不参与：字节不在 docx 包内）
        if (t === 3) { idxs.push(i); }
      } catch (e2) {}
    }
    return idxs;
  }

  /* ============================================================
   * 主流程
   * ============================================================ */

  /**
   * 统计汇总 —— 全流程唯一的数字口径。
   * ★ 曾经的坑（真实案例 5.12 MB / 81 张）：
   *   totals 在逐张分析时累加，而"小图 / 格式不支持 / 解码失败"这些提前 return
   *   的分支都没把原始体积计入 totals[档位]。于是分母是全部 81 张（5.12 MB），
   *   分子只有真正参与压缩的 3 张（942.3 KB），界面算出 ↓82% 的假降幅；
   *   用户点下去却是"这一档没有图片被压得比原来更小"，而且从统计上完全看不出
   *   "这档其实压不动"。现在改为收尾处按 items 反算：没压的一律按原大小计入，
   *   同时给出每档的"可替换张数"，让界面能提前说清能不能压。
   *
   * 返回：
   *   totals    { orig, light, std, max }  各档压缩后的**整体**体积（含未参与压缩的图）
   *   levels    { light:{jobs,bytes,saved,pct,inBytes,inPct}, ... }
   *             jobs=这一档能真正替换的张数；inBytes=参与压缩那部分图在本档的体积
   *   skipBytes { small, vector, unsupported, decodeFail, unchanged, bigger } 各原因的字节数
   *   base      { count, bytes, inScope, inBytes } inScope=真正尝试压缩的张数
   */
  function summarize(items) {
    var totals = { orig: 0 };
    var levels = {};
    var skipBytes = {};
    var base = { count: items.length, bytes: 0, inScope: 0, inBytes: 0 };
    var i, q, k, it, n, b;

    for (q = 0; q < LEVEL_KEYS.length; q++) { totals[LEVEL_KEYS[q]] = 0; }

    for (i = 0; i < items.length; i++) {
      it = items[i];
      n = it.origSize || 0;
      totals.orig += n;
      if (it.why) { skipBytes[it.why] = (skipBytes[it.why] || 0) + n; }
      // 未参与压缩（小图/格式不支持/解不开/空文件）不进 inScope；"压不动"算参与过
      if (!it.why || it.why === 'bigger') { base.inScope++; base.inBytes += n; }
      for (q = 0; q < LEVEL_KEYS.length; q++) {
        b = it.out ? it.out[LEVEL_KEYS[q]] : null;
        totals[LEVEL_KEYS[q]] += b ? b.length : n;   // ★ 没压小的按原大小计入，口径强制一致
      }
    }
    base.bytes = totals.orig;

    for (q = 0; q < LEVEL_KEYS.length; q++) {
      k = LEVEL_KEYS[q];
      var jobs = 0;
      var inBytes = 0;
      for (i = 0; i < items.length; i++) {
        it = items[i];
        b = it.out ? it.out[k] : null;
        if (b) { jobs++; }
        if (it.why && it.why !== 'bigger') { continue; }   // 未参与压缩的不算进"参与体积"
        inBytes += b ? b.length : (it.origSize || 0);
      }
      levels[k] = {
        key: k,
        jobs: jobs,
        bytes: totals[k],
        saved: totals.orig - totals[k],
        pct: totals.orig > 0 ? Math.round((totals.orig - totals[k]) / totals.orig * 100) : 0,
        inBytes: inBytes,
        inPct: base.inBytes > 0 ? Math.round((base.inBytes - inBytes) / base.inBytes * 100) : 0
      };
    }

    return { totals: totals, levels: levels, skipBytes: skipBytes, base: base };
  }

  function fmtSize(n) {
    if (!n && n !== 0) { return '-'; }
    if (n < 1024) { return n + ' B'; }
    if (n < 1024 * 1024) { return (n / 1024).toFixed(1) + ' KB'; }
    return (n / 1024 / 1024).toFixed(2) + ' MB';
  }

  function dirOf(path) {
    var s = String(path || '');
    var i = Math.max(s.lastIndexOf(String.fromCharCode(92)), s.lastIndexOf('/'));
    return i > 0 ? s.substring(0, i) : '';
  }

  function extOf(path) {
    var i = String(path || '').lastIndexOf('.');
    return i >= 0 ? String(path).substring(i).toLowerCase() : '';
  }

  /**
   * 扫描并压缩（三档一次性算完，结果缓存）。
   * opt: { skipSmallKB, shouldStop }
   * 返回 Promise<plan>：
   *   { ok, error, docPath, srcSize, imageTotal, items:[{mediaPath,ext,origSize,out:{light,std,max}}],
   *     skipped:{...}, totals:{orig,light,std,max}, viaRead, elapsed }
   *   被 shouldStop 中止时返回 { ok:false, cancelled:true, error:'' }。
   *
   * items 的顺序 = document.xml 中嵌入型图片的顺序 = doc.InlineShapes 中图片对象的顺序
   */
  function scan(app, onProgress) {
    var report = function (t) { if (typeof onProgress === 'function') { try { onProgress(t); } catch (e) {} } };
    /* 只统计"参与压缩范围内的图片"。
       画布/组合/文本框内的图 COM 根本碰不到，单独放 outOfScope ——
       混进 skipped 会让"跳过 N 张"大于总张数（真实案例：81 张却显示跳过 82 张）。 */
    var skipped = { vector: 0, small: 0, bigger: 0, unsupported: 0, decodeFail: 0, unchanged: 0 };
    var outOfScope = { container: 0 };
    var opt = arguments.length > 2 ? arguments[2] : {};
    var skipSmall = (opt && opt.skipSmallKB > 0) ? (opt.skipSmallKB * 1024) : 0;
    /* 可选中止：由调用方传入（弹窗的 ✕ 已被点过时返回 true）。
     * 逐张分析之间会自动让出线程（图片解码是宏任务），所以这里能及时收手。 */
    var shouldStop = (opt && typeof opt.shouldStop === 'function') ? opt.shouldStop : null;

    return new Promise(function (resolve) {
      var doc = null;
      try { doc = app.ActiveDocument; } catch (e) {}
      if (!doc) { resolve({ ok: false, error: '请先打开一个文档！' }); return; }

      var docPath = '';
      try { docPath = String(doc.FullName || ''); } catch (e2) {}
      var docExt = extOf(docPath);
      if (!docPath || docExt === '') {
        resolve({ ok: false, error: '当前文档还没有保存到磁盘，请先保存为 .docx 后再压缩。' });
        return;
      }
      // 老版 .doc：直接给可操作提示，别让它走到解包那一步报出无关的 zip 错误
      if (docExt === '.doc') {
        resolve({ ok: false, error: HINT_DOC });
        return;
      }

      // ① 确保磁盘上的文件是最新内容
      var saved = true;
      try { saved = !!doc.Saved; } catch (e3) {}
      var autoSaved = false;
      if (!saved) {
        try { doc.Save(); autoSaved = true; } catch (e4) {
          resolve({ ok: false, error: '文档有未保存的修改且自动保存失败，请先按 Ctrl+S 保存后再试。' });
          return;
        }
      }

      // ② 读磁盘上的原文档（不依赖 SaveCopyAs —— 本环境它不生成文件）
      report('正在读取文档数据...');
      var rd = readBinary(docPath);
      if (!rd.ok) {
        resolve({
          ok: false,
          error: '无法读取文档数据。' + rd.err +
            '（文件：' + docPath + '）'
        });
        return;
      }
      var srcSize = (rd.kind === 'binstr') ? rd.data.length : (rd.data.byteLength || 0);

      // ③ 解包前先验真实文件头
      //    扩展名不可信（用户可能把 .doc 直接改名成 .docx），必须看内容；
      //    不是 zip 就给出格式提示，而不是把 JSZip 那句英文报错丢给用户。
      if (!isZipHead(rd.data, rd.kind)) {
        resolve({ ok: false, error: isOleHead(rd.data, rd.kind) ? HINT_DOC : HINT_NOT_ZIP });
        return;
      }

      // ④ 解包
      report('正在解包文档...');
      var zp;
      try { zp = JSZip.loadAsync(rd.data); } catch (e5) {
        resolve({ ok: false, error: '文档包解析失败：' + errMsg(e5) });
        return;
      }

      var t0 = new Date().getTime();
      zp.then(function (zip) {
        return Docx.readDocx(zip).then(function (info) {
          var parsed = collectInlineOrder(info.docDoc, info.rels);
          var order = parsed.order;
          // 容器（画布/组合/文本框）内被跳过的图片数：COM 本来就碰不到它们，
          // 这里记下来在结果里明示，避免用户疑惑"文档里有 85 张为什么只处理 81 张"
          outOfScope.container = parsed.containerBlips;
          var picIdx = collectPicIndexes(doc);

          if (order.length === 0 || picIdx.length === 0) {
            resolve({
              ok: false,
              error: '文档里没有找到可压缩的嵌入型图片。' +
                (parsed.containerBlips > 0
                  ? '（另有 ' + parsed.containerBlips + ' 张图片位于画布、组合或文本框内，无法单独压缩）'
                  : '')
            });
            return null;
          }
          // ★ 数量校验：解析出的图片顺序必须与文档中的图片对象一一对应，否则绝不硬替换。
          //   走到这里说明两边都只数了"正文里的独立嵌入图"，正常应相等；
          //   再不等就是遇到了加载项暂不支持的其它结构，如实告知，不再误导用户去"另存为"。
          if (order.length !== picIdx.length) {
            resolve({
              ok: false,
              error: '图片数量对不上（文档中 ' + picIdx.length + ' 张，包内引用 ' + order.length + ' 处），' +
                '为避免替换错位已中止。这不是文档格式问题，通常是文档里存在本工具暂不支持的图片结构；' +
                '如反复出现，可尝试把文档另存为一份新的 .docx 后再统计。'
            });
            return null;
          }

          var items = [];
          var i = 0;

          function step() {
            if (i >= order.length) { return Promise.resolve(); }
            // 用户点了弹窗的「停止」：立刻收手，返回 cancelled，让调用方别再往下走
            if (shouldStop) {
              var stopNow = false;
              try { stopNow = !!shouldStop(); } catch (eStop) { stopNow = false; }
              if (stopNow) { resolve({ ok: false, cancelled: true, error: '' }); return Promise.resolve(); }
            }
            var k = i;
            i++;
            report('正在分析 ' + i + ' / ' + order.length + ' 张图片...');
            var o = order[k];
            var bytes = info.media[o.mediaPath];
            var ext = extOf(o.mediaPath);
            var mime = ENCODABLE[ext];
            var item = { mediaPath: o.mediaPath, ext: ext, origSize: 0, out: { light: null, std: null, max: null } };

            if (!bytes || !bytes.length) { item.why = 'unchanged'; skipped.unchanged++; items.push(item); return Promise.resolve().then(step); }
            item.origSize = bytes.length;

            if (!mime) {
              if (/^\.(emf|wmf|svg)$/i.test(ext)) { item.why = 'vector'; skipped.vector++; }
              else { item.why = 'unsupported'; skipped.unsupported++; }
              items.push(item); return Promise.resolve().then(step);
            }
            if (skipSmall > 0 && bytes.length < skipSmall) {
              item.why = 'small'; skipped.small++; items.push(item); return Promise.resolve().then(step);
            }
            return compressAllLevels(bytes, mime, o).then(function (r) {
              if (!r) { item.why = 'decodeFail'; skipped.decodeFail++; items.push(item); return; }
              var any = false;
              for (var q = 0; q < LEVEL_KEYS.length; q++) {
                var key = LEVEL_KEYS[q];
                if (r[key]) { item.out[key] = r[key]; any = true; }
              }
              // 三档都没压小的，标记出来（供"这一档压不动"的结论句统计字节数）
              if (!any) { item.why = 'bigger'; skipped.bigger++; }
              items.push(item);
            }).then(step, step);
          }

          return step().then(function () {
            var sum = summarize(items);
            resolve({
              ok: true, error: '',
              docPath: docPath,
              srcSize: srcSize,
              autoSaved: autoSaved,
              items: items,
              skipped: skipped,
              outOfScope: outOfScope,
              totals: sum.totals,
              levels: sum.levels,
              skipBytes: sum.skipBytes,
              base: sum.base,
              picCount: picIdx.length,
              viaRead: rd.via,
              elapsed: Math.round((new Date().getTime() - t0) / 1000)
            });
            return null;
          });
        });
      }).catch(function (err) {
        resolve({ ok: false, error: '分析过程出错：' + errMsg(err) });
      });
    });
  }

  /* ---------------- 图片效果与替代文本 ----------------
   * 原地替换是"整张图换掉"：裁剪、亮度/对比度、灰度等图片效果，以及替代文本和
   * 纵横比锁定状态都存在**旧对象**上，新插入的图不会继承。
   * 必须在 Delete 之前记下来，插入之后逐项还原，否则用户手动做过的裁剪会被无声抹掉。 */

  function num(v) { return (typeof v === 'number' && isFinite(v)) ? v : null; }
  function str(v) { return (typeof v === 'string' && v !== '') ? v : null; }

  /** 记录图片效果 / 替代文本 / 纵横比锁定状态（任何一项读不到都不影响其它项） */
  function readPicEffects(shp) {
    var fx = {};
    try {
      var pf = shp.PictureFormat;
      fx.cropL = pf.CropLeft;
      fx.cropR = pf.CropRight;
      fx.cropT = pf.CropTop;
      fx.cropB = pf.CropBottom;
      fx.bright = pf.Brightness;
      fx.contrast = pf.Contrast;
      fx.colorType = pf.ColorType;
    } catch (e) {}
    try { fx.alt = shp.AlternativeText; } catch (e2) {}
    try { fx.title = shp.Title; } catch (e3) {}
    try { fx.lockAR = shp.LockAspectRatio; } catch (e4) {}
    return fx;
  }

  /** 把记下来的效果还原到新图片上（逐项 try，某项 API 不支持不影响其它项） */
  function restorePicEffects(shp, fx) {
    if (!shp || !fx) { return; }
    var v;
    try {
      var pf = shp.PictureFormat;
      v = num(fx.cropL); if (v !== null) { pf.CropLeft = v; }
      v = num(fx.cropR); if (v !== null) { pf.CropRight = v; }
      v = num(fx.cropT); if (v !== null) { pf.CropTop = v; }
      v = num(fx.cropB); if (v !== null) { pf.CropBottom = v; }
      v = num(fx.bright); if (v !== null) { pf.Brightness = v; }
      v = num(fx.contrast); if (v !== null) { pf.Contrast = v; }
      // 颜色效果放最后：灰度/黑白/冲蚀会覆盖整张图，必须最后设
      // msoPictureAutomatic=1 是默认值，不设也等价
      v = num(fx.colorType); if (v !== null && v !== 1) { pf.ColorType = v; }
    } catch (e) {}
    try { v = str(fx.alt); if (v !== null) { shp.AlternativeText = v; } } catch (e2) {}
    try { v = str(fx.title); if (v !== null) { shp.Title = v; } } catch (e3) {}
  }

  /**
   * 用 plan 中某一档的结果，原地替换文档中的图片。
   * onProgress(text)
   * 返回 Promise<{ ok, error, replaced, failed, expected, tmpWritten, viaWrite, level }>
   */
  function apply(app, plan, levelKey, onProgress) {
    var report = function (t) { if (typeof onProgress === 'function') { try { onProgress(t); } catch (e) {} } };
    return new Promise(function (resolve) {
      if (!plan || !plan.ok) { resolve({ ok: false, error: (plan && plan.error) || '没有可执行的压缩计划' }); return; }
      if (LEVEL_KEYS.indexOf(levelKey) < 0) { resolve({ ok: false, error: '未指定压缩强度' }); return; }

      var doc = null;
      try { doc = app.ActiveDocument; } catch (e) {}
      if (!doc) { resolve({ ok: false, error: '请先打开一个文档！' }); return; }

      // 挑出这一档真正需要替换的图片
      var jobs = [];
      for (var i = 0; i < plan.items.length; i++) {
        var it = plan.items[i];
        if (it.out && it.out[levelKey]) { jobs.push({ index: i, bytes: it.out[levelKey], ext: it.ext }); }
      }
      if (jobs.length === 0) {
        /* ★ 零收益不再拼一段"跳过统计"当错误文案。
           旧文案既答非所问（用户问"这档为什么不动"，它答"全文档各类跳过了多少张"），
           又把容器内图片重复计进"已跳过"（出现过"跳过 82 张 > 共 81 张"）。
           现在只回结构化结果，由面板层按 code 拼一句可读的提示。 */
        resolve({
          ok: false,
          code: 'no-gain',
          level: levelKey,
          levelName: LEVELS[levelKey].name,
          picCount: plan.items.length,
          base: plan.base || null,
          levels: plan.levels || null,
          skipped: plan.skipped || null,
          outOfScope: plan.outOfScope || null
        });
        return;
      }

      // 重新取一次图片对象索引（scan 之后用户可能改过文档，数量不符就中止）
      var picIdx = collectPicIndexes(doc);
      if (picIdx.length !== plan.items.length) {
        resolve({ ok: false, error: '文档内容已变化（图片数量从 ' + plan.items.length + ' 变为 ' + picIdx.length + '），请重新统计后再执行。' });
        return;
      }

      var dir = dirOf(plan.docPath);
      if (!dir) { resolve({ ok: false, error: '无法确定文档所在目录。' }); return; }
      var stamp = new Date().getTime().toString(36);

      // ⑥ 写临时图片文件
      report('正在写出临时图片...');
      var tmpFiles = [];
      var viaWrite = '';
      for (var j = 0; j < jobs.length; j++) {
        var job = jobs[j];
        /* 扩展名按实际字节内容判定（重编码产物只有 PNG/JPEG 两种）：
           旧逻辑给 webp 保留 .webp 后缀，但内容是 JPEG 字节，
           WPS 按扩展名识别滤镜会插入失败并触发整批回滚 */
        var ext = '.jpg';
        if (job.bytes && job.bytes.length > 3 && job.bytes[0] === 0x89 && job.bytes[1] === 0x50) { ext = '.png'; }
        var p = dir + String.fromCharCode(92) + '_bzhimg_' + stamp + '_' + j + ext;
        var wr = writeBinary(p, job.bytes);
        if (!wr.ok) {
          for (var c = 0; c < tmpFiles.length; c++) { removeFile(tmpFiles[c]); }
          resolve({ ok: false, error: '写出临时图片失败。' + wr.err });
          return;
        }
        viaWrite = wr.via;
        tmpFiles.push(p);
        job.tmp = p;
      }

      // ⑦ 逐张替换 —— 从后往前，避免索引错位
      var rec = null;
      try { rec = app.UndoRecord; rec.StartCustomRecord('图片压缩（' + LEVELS[levelKey].name + '）'); } catch (e2) {}
      var replaced = 0;
      var lost = 0;   // 旧图已删除、新图没插回去 —— 必须整批回滚，不能留缺图的半成品
      try {
        for (var k = jobs.length - 1; k >= 0; k--) {
          var idx = picIdx[jobs[k].index];
          try {
            var shp = doc.InlineShapes.Item(idx);
            if (!shp) { continue; }

            // ★ 替换 = 整张图换掉，旧对象上的东西不会跟过来，必须逐项搬：
            //   · 显示尺寸（AddPicture 按图片自身 DPI 决定插入尺寸，不还原就版式错乱）
            //   · 裁剪 / 亮度对比度 / 灰度等图片效果
            //   · 替代文本、纵横比锁定状态
            var oldW = 0, oldH = 0;
            try { oldW = shp.Width; oldH = shp.Height; } catch (eW) {}
            var fx = readPicEffects(shp);

            var rng = shp.Range;
            var pos = rng.Start;
            rng.Delete();

            var added = null;
            try { added = doc.Range(pos, pos).InlineShapes.AddPicture(jobs[k].tmp, false, true); }
            catch (eAdd) { added = null; }
            if (!added) { lost++; continue; }   // 删掉了没补回来 → 交给下面的整批回滚

            try {
              if (oldW > 0 && oldH > 0) {
                added.LockAspectRatio = 0;   // msoFalse，先解锁再同时设宽高
                added.Width = oldW;
                added.Height = oldH;
              }
            } catch (eS) {}
            restorePicEffects(added, fx);
            try {
              var lv = num(fx.lockAR);
              if (lv !== null) { added.LockAspectRatio = lv; }   // 还原用户原本的锁定状态
            } catch (eL) {}

            replaced++;
            report('正在替换 ' + (jobs.length - k) + ' / ' + jobs.length + ' 张图片...');
          } catch (e3) {}
        }
      } finally {
        if (rec) { try { rec.EndCustomRecord(); } catch (e4) {} }
      }

      // ⑦b ★ 有图被删掉却没插回来 → 整批撤销。
      //     宁可"全部不动"，也不能留下缺图的半成品文档。
      if (lost > 0) {
        var undone = false;
        try { doc.Undo(); undone = true; } catch (eU) {}
        for (var md = 0; md < tmpFiles.length; md++) { removeFile(tmpFiles[md]); }
        resolve({
          ok: false,
          error: '有 ' + lost + ' 张图片在替换时插入失败。' +
            (undone
              ? '已自动撤销本次全部替换，文档保持原样，可换一个档位重试。'
              : '自动撤销也失败了，请立刻按 Ctrl+Z 手动撤销。')
        });
        return;
      }

      // ⑧ 清理临时文件
      for (var m = 0; m < tmpFiles.length; m++) { removeFile(tmpFiles[m]); }

      resolve({
        ok: replaced > 0,
        error: replaced > 0 ? '' : '替换图片失败（可能不支持 InlineShapes.AddPicture）。已保留原图未改动。',
        replaced: replaced,
        expected: jobs.length,
        failed: jobs.length - replaced,
        tmpWritten: tmpFiles.length,
        viaWrite: viaWrite,
        level: LEVELS[levelKey].name
      });
    });
  }

  /**
   * 把 skipped 拼成一句话（保留导出，供需要日志/调试的调用方使用）。
   * ★ 不再包含"画布/组合等容器内 N 张"：那些图根本不在 items 里，
   *   混进来会造成"跳过张数 > 总张数"的自相矛盾。容器内图片请读 plan.outOfScope。
   */
  function buildSkipReason(s) {
    if (!s) { return ''; }
    var parts = [];
    if (s.small) { parts.push('小于阈值的 ' + s.small + ' 张'); }
    if (s.bigger) { parts.push('压了反而更大的 ' + s.bigger + ' 张'); }
    if (s.vector) { parts.push('矢量图 ' + s.vector + ' 张'); }
    if (s.unsupported) { parts.push('不支持的格式 ' + s.unsupported + ' 张'); }
    if (s.decodeFail) { parts.push('无法解码的 ' + s.decodeFail + ' 张'); }
    if (s.unchanged) { parts.push('空文件 ' + s.unchanged + ' 张'); }
    return parts.length ? ('跳过：' + parts.join('、') + '。') : '';
  }

  return {
    LEVELS: LEVELS,
    LEVEL_KEYS: LEVEL_KEYS,
    scan: scan,
    apply: apply,
    fmtSize: fmtSize,
    buildSkipReason: buildSkipReason,
    _internal: {
      readBinary: readBinary,
      writeBinary: writeBinary,
      removeFile: removeFile,
      bytesToBinaryString: bytesToBinaryString,
      collectInlineOrder: collectInlineOrder,
      collectPicIndexes: collectPicIndexes,
      targetSize: targetSize,
      compressAllLevels: compressAllLevels,
      summarize: summarize,
      getFSList: getFSList,
      bad: bad,
      readPicEffects: readPicEffects,
      restorePicEffects: restorePicEffects
    }
  };
})();
