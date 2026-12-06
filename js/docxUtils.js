/**
 * ============================================================
 * 文转表工具 - docx 工具层（Docx）
 * 等价于 Python 版「文转表工具.py」的 zipfile + lxml 基础能力：
 *   - zip 读取 / 重打包（基于 JSZip）
 *   - XML 解析 / 序列化（基于 DOMParser / XMLSerializer）
 *   - 命名空间辅助（q / localName / children / find / attr）
 *   - 媒体字节 → data URI（供预览引擎渲染图片）
 * ============================================================
 * 环境约束：
 *  - ES5 语法（var / function，与标书宏现有代码一致）
 *  - 依赖全局 JSZip（js/lib/jszip.min.js）
 *  - DOMParser 需支持 application/xml（WPS 加载项 webview 为 Chromium 内核，支持）
 * ============================================================
 */

var Docx = {
  /** WordprocessingML 主命名空间 */
  W_NS: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  /** DrawingML 文字环绕命名空间 */
  WP_NS: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  /** DrawingML 主命名空间 */
  A_NS: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  /** Office 关系命名空间 */
  R_NS: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',

  /** 1 px = 9525 EMU */
  EMU_PER_PX: 9525,

  /** 媒体扩展名 → MIME */
  MEDIA_MIME: {
    '.png': 'image/png',
    '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg',
    '.gif': 'image/gif',
    '.bmp': 'image/bmp',
    '.tif': 'image/tiff', '.tiff': 'image/tiff',
    '.webp': 'image/webp',
    '.emf': 'image/emf', '.wmf': 'image/wmf'
  },

  /* ---------------- 命名空间 / 标签 ---------------- */

  /** w 命名空间标签（等价 Python 的 q(tag)） */
  q: function (tag) {
    return '{' + Docx.W_NS + '}' + tag;
  },

  /** 元素 localName（兼容无 localName 属性的旧引擎：从 nodeName 截取冒号后） */
  localName: function (el) {
    if (!el) { return ''; }
    if (el.localName) { return el.localName; }
    var n = el.nodeName || '';
    var i = n.indexOf(':');
    return i >= 0 ? n.substring(i + 1) : n;
  },

  /* ---------------- XML 解析 / 序列化 ---------------- */

  /** 解析 XML 字符串为 Document */
  parseXml: function (str) {
    var p = new DOMParser();
    var doc = p.parseFromString(str, 'application/xml');
    // 解析失败时返回的根元素是 parsererror（Chromium 行为）
    var err = doc.getElementsByTagName('parsererror');
    if (err && err.length > 0) { throw new Error('XML 解析失败'); }
    return doc;
  },

  /** 序列化 XML Document 为字符串（带标准声明） */
  serializeXml: function (doc) {
    var s = new XMLSerializer().serializeToString(doc);
    // 若原字符串已带声明会重复，这里统一补齐；Word 接受不带声明的 XML，
    // 补声明仅为与原文件保持一致。
    if (s.indexOf('<?xml') !== 0) {
      s = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + s;
    }
    return s;
  },

  /* ---------------- 元素查找 ---------------- */

  /** 取元素直接子元素数组（仅元素节点；可选按 localName 过滤） */
  children: function (el, local) {
    var out = [];
    if (!el) { return out; }
    var kids = null;
    try { kids = el.children; } catch (e) { kids = null; }
    if (!kids) {
      kids = [];
      var cns = el.childNodes;
      if (cns) {
        for (var i = 0; i < cns.length; i++) {
          if (cns[i].nodeType === 1) { kids.push(cns[i]); }
        }
      }
    }
    for (var j = 0; j < kids.length; j++) {
      if (!local || Docx.localName(kids[j]) === local) { out.push(kids[j]); }
    }
    return out;
  },

  /** 取第一个匹配的直接子元素（无匹配返回 null） */
  child: function (el, local) {
    var arr = Docx.children(el, local);
    return arr.length > 0 ? arr[0] : null;
  },

  /** 递归查找所有 localName 匹配的后代元素（不含自身），按文档顺序 */
  find: function (el, local) {
    var out = [];
    if (!el) { return out; }
    var stack = [el];
    while (stack.length > 0) {
      var n = stack.pop();
      var kids = Docx.children(n);
      // 逆序压栈保证文档顺序
      for (var i = kids.length - 1; i >= 0; i--) {
        var c = kids[i];
        if (Docx.localName(c) === local) { out.push(c); }
        stack.push(c);
      }
    }
    return out;
  },

  /** 递归查找第一个匹配后代（不含自身），无匹配返回 null */
  findFirst: function (el, local) {
    if (!el) { return null; }
    var kids = Docx.children(el);
    for (var i = 0; i < kids.length; i++) {
      if (Docx.localName(kids[i]) === local) { return kids[i]; }
      var r = Docx.findFirst(kids[i], local);
      if (r) { return r; }
    }
    return null;
  },

  /** 取属性值：优先精确名（如 w:val），再按 nodeName 全等匹配兜底 */
  attr: function (el, name) {
    if (!el) { return null; }
    var v = el.getAttribute(name);
    if (v !== null && v !== undefined) { return v; }
    var attrs = el.attributes;
    if (attrs) {
      for (var i = 0; i < attrs.length; i++) {
        if (attrs[i].nodeName === name) { return attrs[i].nodeValue; }
      }
    }
    return null;
  },

  /* ---------------- 字节 / base64 ---------------- */

  /** Uint8Array → base64（逐块避免调用栈溢出） */
  bytesToBase64: function (bytes) {
    var bin = '';
    var chunk = 0x8000;
    for (var i = 0; i < bytes.length; i += chunk) {
      bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return btoa(bin);
  },

  /** Uint8Array → data URI */
  bytesToDataUri: function (bytes, mime) {
    return 'data:' + (mime || 'image/png') + ';base64,' + Docx.bytesToBase64(bytes);
  },

  /** 取文件扩展名对应的 MIME（未知返回 image/png） */
  mimeOf: function (fname) {
    var i = fname.lastIndexOf('.');
    var ext = i >= 0 ? fname.substring(i).toLowerCase() : '';
    return Docx.MEDIA_MIME[ext] || 'image/png';
  },

  /* ---------------- zip 读取（异步） ---------------- */

  /**
   * 从 JSZip 实例读取 docx 分析所需的所有内容。
   * 返回：
   *   stylesDoc   : styles.xml 的 XML Document
   *   docDoc      : document.xml 的 XML Document
   *   numberingXml: numbering.xml 原始字符串（不存在为 null）
   *   rels        : { rId: targetPath }
   *   media       : { 'word/media/xx.png': Uint8Array }
   *   names       : zip 内全部文件路径的集合（{path: true}）
   */
  readDocx: function (zip) {
    var names = {};
    zip.forEach(function (p, f) {
      if (!f.dir) { names[p] = true; }
    });

    function readStr(p) {
      var f = zip.file(p);
      if (!f) { return Promise.resolve(null); }
      return f.async('string');
    }

    return Promise.all([
      readStr('word/styles.xml'),
      readStr('word/document.xml'),
      readStr('word/numbering.xml'),
      readStr('word/_rels/document.xml.rels')
    ]).then(function (res) {
      var stylesStr = res[0];
      var docStr = res[1];
      var numberingStr = res[2];
      var relsStr = res[3];
      if (!stylesStr || !docStr) { throw new Error('docx 缺少 word/styles.xml 或 word/document.xml'); }

      // 关系：rId → 归一化目标路径
      var rels = {};
      if (relsStr) {
        var relDoc = Docx.parseXml(relsStr);
        var relRoot = relDoc.documentElement;
        var relKids = Docx.children(relRoot);
        for (var i = 0; i < relKids.length; i++) {
          var rid = Docx.attr(relKids[i], 'Id');
          var tgt = Docx.attr(relKids[i], 'Target');
          if (rid && tgt) {
            rels[rid] = tgt.charAt(0) === '/' ? tgt.substring(1) : 'word/' + tgt.replace(/^\.\//, '');
          }
        }
      }

      // 媒体：只读 rels 引用且位于 word/media/ 下的文件（避免读无关大文件）
      var mediaNames = {};
      for (var rid2 in rels) {
        var t = rels[rid2];
        if (t.indexOf('word/media/') === 0) { mediaNames[t] = true; }
      }
      var mediaKeys = [];
      for (var mk in mediaNames) { mediaKeys.push(mk); }
      if (mediaKeys.length === 0) {
        // 兜底：rels 缺失时扫描全部 media
        zip.forEach(function (p) {
          if (p.indexOf('word/media/') === 0) { mediaKeys.push(p); }
        });
      }
      var readJobs = mediaKeys.map(function (p) {
        var f = zip.file(p);
        if (!f) { return Promise.resolve(null); }
        return f.async('uint8array').then(function (b) { return { path: p, bytes: b }; });
      });
      return Promise.all(readJobs).then(function (mediaArr) {
        var media = {};
        for (var j = 0; j < mediaArr.length; j++) {
          if (mediaArr[j]) { media[mediaArr[j].path] = mediaArr[j].bytes; }
        }
        return {
          stylesDoc: Docx.parseXml(stylesStr),
          docDoc: Docx.parseXml(docStr),
          numberingXml: numberingStr,
          rels: rels,
          media: media,
          names: names
        };
      });
    });
  },

  /**
   * 重打包：覆盖指定文件后生成新的 docx 字节。
   * changed: { 'word/document.xml': 字符串, ... }
   * 返回 Promise<Uint8Array>
   */
  writeDocx: function (zip, changed) {
    for (var name in changed) {
      if (Object.prototype.hasOwnProperty.call(changed, name)) {
        zip.file(name, changed[name]);
      }
    }
    return zip.generateAsync({
      type: 'uint8array',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    });
  }
};
