/* ============================================================
 * PDF.js CMap 注入工厂
 * ------------------------------------------------------------
 * 作用：把 cmaps-data.js 里内联的 CMap 数据喂给 pdf.js，
 *       让「未嵌入 Adobe 标准 CJK 字体（Type0 + UniGB-UCS2-H 等）」的
 *       PDF 能正常解析出文字，而不是被 pdf.js 的 ErrorFont 静默丢弃。
 *
 * 为什么不用官方 cMapUrl：
 *   本加载项是 file:// 页面，pdf.js 内置的 DOMCMapReaderFactory 会用
 *   XHR 去取 *.bcmap；在 file:// 下大概率被 CEF 拦掉（与 worker 同源问题）。
 *   自定义工厂直接把内存里的 Uint8Array 交回去，全过程零网络、零文件请求。
 *
 * 兼容性：pdf.js 2.16.x（本加载项为 pdfjs-dist 2.16.105）
 *   - getDocument 支持 CMapReaderFactory 参数
 *   - worker 通过 FetchBuiltInCMap 消息向主线程要数据，
 *     所以工厂运行在主线程，读 window.PDF_CMAPS 不会有跨线程问题
 *
 * 设计原则（不改变现有功能）：
 *   1) 任何异常都不抛出到调用方，最坏情况返回 { data: buf }，与改造前等价
 *   2) 未内置的 CMap 只 reject 该次请求，pdf.js 自己走原有兜底逻辑
 *   3) 不依赖本文件的加载顺序：调用方用 typeof 判断后再用
 *   4) 解码结果按名缓存，随页面生命周期存在，单次最多几百 KB
 * ============================================================ */
(function (root) {
  'use strict';

  /* 与 pdf.min.js 对齐的版本号；仅用于控制台提示，不参与逻辑 */
  var PDFJS_EXPECTED = '2.16.105';

  var CACHE = {};        // name -> Uint8Array
  var WARNED = {};       // name -> true（缺表只提示一次，避免刷屏）
  var STAT = { hit: 0, miss: 0, bytes: 0 };

  /* base64 → Uint8Array。优先 atob（CEF/浏览器），退化到手工解码保证可用 */
  function b64ToBytes(b64) {
    var bin, i, n, out;
    if (typeof root.atob === 'function') {
      bin = root.atob(b64);
      n = bin.length;
      out = new Uint8Array(n);
      for (i = 0; i < n; i++) { out[i] = bin.charCodeAt(i); }
      return out;
    }
    var TABLE = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
    var clean = String(b64).replace(/[^A-Za-z0-9+/]/g, '');
    n = (clean.length * 3) >> 2;
    out = new Uint8Array(n);
    var p = 0, buf = 0, bits = 0;
    for (i = 0; i < clean.length; i++) {
      buf = (buf << 6) | TABLE.indexOf(clean.charAt(i));
      bits += 6;
      if (bits >= 8) {
        bits -= 8;
        out[p++] = (buf >> bits) & 0xff;
      }
    }
    return p === n ? out : out.subarray(0, p);
  }

  function table() {
    var t = root.PDF_CMAPS;
    return (t && typeof t === 'object') ? t : null;
  }

  /* 取某个 CMap 的原始字节；没有则返回 null */
  function getCMapBytes(name) {
    if (!name) { return null; }
    if (CACHE[name]) { STAT.hit++; return CACHE[name]; }

    var t = table();
    if (!t) { return null; }
    var b64 = t[name];
    if (!b64) { return null; }

    var bytes;
    try {
      bytes = b64ToBytes(b64);
    } catch (e) {
      return null;
    }
    CACHE[name] = bytes;
    STAT.hit++;
    STAT.bytes += bytes.length;
    return bytes;
  }

  /* ---------------- 自定义 CMapReaderFactory ---------------- */
  /* pdf.js 2.16 调用约定：factory.fetch({ name }) → Promise<{cMapData, compressionType}>
     compressionType: 1 = BINARY（*.bcmap 是已打包的二进制表，pdf.js 会自己展开） */
  function PDFCMapReaderFactory() {}

  PDFCMapReaderFactory.prototype.fetch = function (data) {
    var name = (data && typeof data === 'object') ? data.name : data;
    var bytes = getCMapBytes(name);

    if (!bytes) {
      STAT.miss++;
      if (name && !WARNED[name]) {
        WARNED[name] = true;
        /* 只提示、不抛：pdf.js 会按原有逻辑用 ErrorFont 兜底，
           此时该字体的文字仍然画不出来（与改造前一致），但流程不会中断 */
        try {
          console.warn('[PDF CMap] 未内置编码表: ' + name +
            '（该字体的文字可能仍不显示；升级 pdf.js 后用 tools/gen-cmaps.js 重新生成）');
        } catch (e) {}
      }
      return Promise.reject(new Error('CMap not bundled: ' + name));
    }

    return Promise.resolve({
      cMapData: bytes,
      compressionType: 1
    });
  };

  /* ---------------- 参数装配（唯一对外入口） ---------------- */
  /* 返回可直接传给 pdfjsLib.getDocument 的参数对象。
     只额外加一个 CMapReaderFactory，其余全部沿用 pdf.js 自身的默认值：
       · 不设 useSystemFonts —— 浏览器里 pdf.js 默认就是
         !isNodeJS && !disableFontFace = true，写与不写等价，少一个假设；
       · 不设 cMapUrl / cMapPacked —— 已提供工厂，内置 DOM 工厂不会被使用；
       · 不设 standardFontDataUrl —— 本功能不需要（只涉及 CJK 预定义编码）。
     任何异常都退回 { data: buf } —— 与改造前的调用逐字节等价。 */
  function PDFRenderOptions(buf) {
    try {
      if (!table()) { return { data: buf }; }        // 数据文件没加载上
      return {
        data: buf,
        CMapReaderFactory: PDFCMapReaderFactory
      };
    } catch (e) {
      return { data: buf };
    }
  }

  /* 自检：仅供人工排查，不参与渲染 */
  function PDFCMapStatus() {
    return {
      expectedPdfjs: PDFJS_EXPECTED,
      actualPdfjs: (root.pdfjsLib && root.pdfjsLib.version) || 'unknown',
      bundled: table() ? Object.keys(root.PDF_CMAPS).length : 0,
      decodedCaches: Object.keys(CACHE).length,
      hit: STAT.hit,
      miss: STAT.miss,
      decodedBytes: STAT.bytes
    };
  }

  root.PDFCMapReaderFactory = PDFCMapReaderFactory;
  root.PDFRenderOptions = PDFRenderOptions;
  root.PDFCMapStatus = PDFCMapStatus;

  /* Node 侧验证脚本用（浏览器里 module 未定义，此段自动跳过） */
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = {
      PDFCMapReaderFactory: PDFCMapReaderFactory,
      PDFRenderOptions: PDFRenderOptions,
      PDFCMapStatus: PDFCMapStatus
    };
  }
})(typeof window !== 'undefined' ? window : globalThis);
