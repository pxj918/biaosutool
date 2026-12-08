/**
 * ============================================================
 * 版本更新器（内置版，v8.7 起）
 * ============================================================
 * 完全在 WPS 加载项 JS 内完成更新，不启动任何外部程序：
 *   XHR 下载 GitHub zipball → JSZip 解压 → wps.FileSystem 字节级写回安装目录
 *
 * ★ 为什么要内置：
 *   v8.6 用 wps.OAAssist.ShellExecute 启动随附的 bat，实测在该客户机上
 *   调用不抛异常但进程根本不启动（status.json / 临时目录 / 备份目录全无），
 *   面板只能靠看门狗兜底，一键更新实际不可用。而 wps.FileSystem 的
 *   writeAsBinaryString / CopyFile / Mkdir 已被本项目图片压缩、批量插入
 *   等功能真实使用过，是这台机器上验证过可用的通道。
 *
 * ★ 二进制下载兼容性（重要）：
 *   WPS 内嵌内核较旧，不能假定 XHR 的 responseType='arraybuffer' 可用。
 *   双策略：A) arraybuffer；B) overrideMimeType('text/plain; charset=x-user-defined')
 *   + responseText，按 charCodeAt & 0xFF 还原字节（老内核读二进制的标准做法，
 *   收费版源码中同样用 bin.charCodeAt(i) & 0xff 这种模式）。
 *   两种都校验 zip 文件头 PK\x03\x04，防止被内核当 UTF-8 解码后静默损坏。
 *
 * ★ 其它坑（沿用收费版实测结论）：
 *   1) 宿主对象的方法可能 typeof 不是 'function'，取到就 .apply 尝试，
 *      不要先 typeof 判断再调用。
 *   2) 目录方法名各版本不一：Exists/ExistsSync/exists...、
 *      Mkdir/MkDir/mkdir/mkdirSync/CreateFolder/CreateDirectory... 逐个尝试，
 *      且必须逐级补建（新版本可能引入新的子目录）。
 *   3) readAsBinaryString 读失败返回 false（不是 null），要显式判断。
 *   4) 只覆盖、不删除：安装目录里多出来的旧文件一律保留，避免误删。
 *
 * 依赖：JSZip（../js/lib/jszip.min.js）、Promise（WPS 内核已支持）
 * 环境：ES5，WPS 加载项侧边栏
 * ============================================================
 */
var Updater = (function () {

  var REPO   = 'pxj918/biaosutool';
  var BRANCH = 'main';

  /* ★ 首选通道（v8.8）：仓库内的 base64 分片 + contents API 文本通道。
     实证：面板读「仓库版本号」用的就是 contents + atob，在真实 WPS 里可用；
     而 zipball 的二进制流 / 302 重定向在该内核下三个地址全部失败。
     分片由 update/build-payload.js 生成，每片 base64 是 4 的倍数可独立解码。 */
  var CONTENTS_API = 'https://api.github.com/repos/' + REPO + '/contents/update/payload/';

  /* 兜底通道：zipball 二进制整包（raw.githubusercontent 实测超时，不用） */
  var ZIP_URLS = [
    'https://api.github.com/repos/' + REPO + '/zipball/' + BRANCH,
    'https://ghproxy.net/https://api.github.com/repos/' + REPO + '/zipball/' + BRANCH,
    'https://codeload.github.com/' + REPO + '/legacy.zip/' + BRANCH
  ];

  var MIN_ZIP = 1000;    // 只用于排除空响应/错误页；真正的判据是 zip 文件头 PK

  function errMsg(e) { return (e && e.message) ? e.message : String(e); }

  /* ---------------- 宿主对象方法探测（收费版铁律） ---------------- */

  /** 依次尝试 names 里的方法名，取到就 apply；返回 {ok,name,value} */
  function tryCall(o, names, args) {
    for (var i = 0; i < names.length; i++) {
      var f;
      try { f = o[names[i]]; } catch (e) { continue; }
      if (f === null || f === undefined) continue;
      try { return { ok: true, name: names[i], value: f.apply(o, args) }; }
      catch (e2) { /* 换下一个方法名 */ }
    }
    return { ok: false };
  }

  function getFS() {
    var cands = [];
    try { if (typeof wps !== 'undefined' && wps.FileSystem) cands.push(wps.FileSystem); } catch (e) {}
    try { if (typeof Application !== 'undefined' && Application.FileSystem) cands.push(Application.FileSystem); } catch (e2) {}
    for (var i = 0; i < cands.length; i++) {
      // 至少要有一个「可写」方法，取到属性即可（不做 typeof 判断）
      var w = null;
      try { w = cands[i].writeAsBinaryString || cands[i].WriteFile; } catch (e3) { w = null; }
      if (w !== null && w !== undefined) return cands[i];
    }
    return cands[0] || null;
  }

  /** 能力探测：无副作用，只检查接口是否存在 */
  function probe() {
    var fs = getFS();
    if (!fs) return { ok: false, reason: '当前 WPS 未暴露 FileSystem 接口' };
    var w = null;
    try { w = fs.writeAsBinaryString || fs.WriteFile; } catch (e) { w = null; }
    if (w === null || w === undefined) return { ok: false, reason: 'FileSystem 缺少写入方法' };
    return { ok: true, reason: '' };
  }

  /* ---------------- 字节 <-> 二进制字符串 ---------------- */

  /** 二进制字符串 → Uint8Array（每字符的低 8 位即原字节） */
  function binToU8(bin) {
    var u = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i) & 0xFF;
    return u;
  }

  /** Uint8Array → 二进制字符串（分块 join，避免大数组 join 吃内存） */
  function u8ToBin(u8) {
    var parts = [], CH = 0x8000;
    for (var s = 0; s < u8.length; s += CH) {
      var end = Math.min(s + CH, u8.length);
      var a = new Array(end - s);
      for (var i = s; i < end; i++) a[i - s] = String.fromCharCode(u8[i] & 0xFF);
      parts.push(a.join(''));
    }
    return parts.join('');
  }

  /** x-user-defined 的 responseText → 二进制字符串 */
  function textToBin(txt) {
    var parts = [], CH = 0x8000;
    for (var s = 0; s < txt.length; s += CH) {
      var end = Math.min(s + CH, txt.length);
      var a = new Array(end - s);
      for (var i = s; i < end; i++) a[i - s] = String.fromCharCode(txt.charCodeAt(i) & 0xFF);
      parts.push(a.join(''));
    }
    return parts.join('');
  }

  function isZipHeadBin(bin) {
    return bin.length > MIN_ZIP && bin.charCodeAt(0) === 0x50 && bin.charCodeAt(1) === 0x4B;
  }
  function isZipHeadU8(u8) {
    return u8.length > MIN_ZIP && u8[0] === 0x50 && u8[1] === 0x4B;
  }
  function isZipHeadText(txt) {
    return txt.length > MIN_ZIP && (txt.charCodeAt(0) & 0xFF) === 0x50 && (txt.charCodeAt(1) & 0xFF) === 0x4B;
  }

  function fmtMB(n) { return (n / 1048576).toFixed(2); }

  /* ---------------- 下载 ---------------- */

  /**
   * 策略 A：responseType='arraybuffer'（Chromium 内核首选）
   * cb(u8|null, err)
   */
  function downloadArrayBuffer(url, onBytes, cb) {
    var xhr, settled = false;
    function done(v, e) { if (settled) return; settled = true; cb(v, e); }
    try { xhr = new XMLHttpRequest(); } catch (e) { done(null, 'XHR 不可用'); return; }
    try {
      xhr.open('GET', url, true);
      xhr.responseType = 'arraybuffer';
    } catch (e2) { done(null, 'arraybuffer 通道不支持'); return; }
    xhr.timeout = 120000;
    xhr.onprogress = function (ev) { if (ev && ev.lengthComputable) onBytes(ev.loaded, ev.total); };
    xhr.onreadystatechange = function () {
      if (xhr.readyState !== 4) return;
      if (xhr.status !== 200 && xhr.status !== 0) { done(null, 'HTTP ' + xhr.status); return; }
      var r = null;
      try { r = xhr.response; } catch (e3) { r = null; }
      if (!r) { done(null, '响应不是二进制'); return; }
      var u8 = null;
      try {
        if (r.byteLength !== undefined) u8 = (r instanceof Uint8Array) ? new Uint8Array(r) : new Uint8Array(r);
        else if (r.length !== undefined) u8 = new Uint8Array(r);
      } catch (e4) { u8 = null; }
      if (!u8 || !isZipHeadU8(u8)) { done(null, '二进制响应无效'); return; }
      done(u8, '');
    };
    xhr.onerror = function () { done(null, '网络错误'); };
    xhr.ontimeout = function () { done(null, '下载超时'); };
    try { xhr.send(); } catch (e5) { done(null, errMsg(e5)); }
  }

  /**
   * 策略 B：纯文本通道 + x-user-defined（旧内核兜底）
   * cb(binString|null, err)
   */
  function downloadUserDefined(url, onBytes, cb) {
    var xhr, settled = false;
    function done(v, e) { if (settled) return; settled = true; cb(v, e); }
    try { xhr = new XMLHttpRequest(); } catch (e) { done(null, 'XHR 不可用'); return; }
    try { xhr.open('GET', url, true); } catch (e2) { done(null, errMsg(e2)); return; }
    try { xhr.overrideMimeType('text/plain; charset=x-user-defined'); }
    catch (e3) { done(null, '文本二进制通道不支持'); return; }
    xhr.timeout = 120000;
    xhr.onprogress = function (ev) { if (ev && ev.lengthComputable) onBytes(ev.loaded, ev.total); };
    xhr.onreadystatechange = function () {
      if (xhr.readyState !== 4) return;
      if (xhr.status !== 200 && xhr.status !== 0) { done(null, 'HTTP ' + xhr.status); return; }
      var txt = '';
      try { txt = xhr.responseText || ''; } catch (e4) { txt = ''; }
      if (!isZipHeadText(txt)) { done(null, '文本响应不是有效 zip'); return; }
      done(textToBin(txt), '');
    };
    xhr.onerror = function () { done(null, '网络错误'); };
    xhr.ontimeout = function () { done(null, '下载超时'); };
    try { xhr.send(); } catch (e5) { done(null, errMsg(e5)); }
  }

  /** 单个地址：A 失败自动切 B。cb(binString|null, err) */
  function downloadOne(url, onBytes, cb) {
    downloadArrayBuffer(url, onBytes, function (u8, errA) {
      if (u8) { cb(u8ToBin(u8), ''); return; }
      downloadUserDefined(url, onBytes, function (bin, errB) {
        if (bin) { cb(bin, ''); return; }
        cb(null, errA + ' / ' + errB);
      });
    });
  }

  /* ---------------- 首选：contents API 文本通道（已验证可用） ---------------- */

  /**
   * 用 contents API 读仓库里的一份 ASCII 文本文件（base64 分片 / meta.json）。
   * 与面板 checkRepoVersion() 完全同一条 XHR 通道，只是路径不同。
   * cb(text|null, err)：text 为解码后的原始文本（非二进制）。
   */
  function fetchTextFile(file, cb) {
    var xhr, settled = false;
    function done(v, e) { if (settled) return; settled = true; cb(v, e); }
    try { xhr = new XMLHttpRequest(); } catch (e) { done(null, 'XHR 不可用'); return; }
    try { xhr.open('GET', CONTENTS_API + file + '?t=' + (new Date().getTime()), true); }
    catch (e2) { done(null, errMsg(e2)); return; }
    xhr.timeout = 60000;
    xhr.onreadystatechange = function () {
      if (xhr.readyState !== 4) return;
      if (xhr.status !== 200 && xhr.status !== 0) { done(null, 'HTTP ' + xhr.status); return; }
      try {
        var j = JSON.parse(xhr.responseText);
        var raw = (j.content || '').replace(/\s/g, '');
        if (!raw) { done(null, '分片内容为空'); return; }
        // atob 后是「原始文本」；分片是纯 ASCII，按字节还原即可
        var txt = atob(raw);
        done(txt, '');
      } catch (e3) { done(null, '解析失败: ' + errMsg(e3)); }
    };
    xhr.onerror = function () { done(null, '网络错误'); };
    xhr.ontimeout = function () { done(null, '请求超时'); };
    try { xhr.send(); } catch (e4) { done(null, errMsg(e4)); }
  }

  /**
   * 走 contents 文本通道下载整个更新包。
   * 步骤：meta.json（版本/片数）→ 逐片 p0..pN.txt → 拼成 zip 二进制字符串。
   * cb(binString|null, err)
   */
  function downloadViaContents(onProgress, cb) {
    fetchTextFile('latest.json', function (metaTxt, err0) {
      if (!metaTxt) { cb(null, '读取更新清单失败: ' + err0); return; }
      var meta = null;
      try { meta = JSON.parse(metaTxt); } catch (e1) { cb(null, '更新清单格式错误: ' + errMsg(e1)); return; }
      var ver = meta.version || '';
      var parts = parseInt(meta.parts, 10);
      if (!ver || !(parts > 0) || parts > 200) {
        cb(null, '更新清单无效（版本=' + ver + '，分片=' + parts + '）');
        return;
      }
      onProgress(6, '更新包 v' + ver + ' 共 ' + parts + ' 片，开始下载…');

      var chunks = [];
      var total = 0;
      function next(i) {
        if (i >= parts) {
          var bin = chunks.join('');
          if (!isZipHeadBin(bin)) { cb(null, '分片拼接后不是有效 zip（' + bin.length + ' 字节）'); return; }
          cb(bin, '');
          return;
        }
        fetchTextFile(ver + '/p' + i + '.txt', function (txt, errN) {
          if (txt === null) { cb(null, '分片 ' + (i + 1) + '/' + parts + ' 失败: ' + errN); return; }
          // txt 是「zip 二进制的 base64 文本片」（纯 ASCII），需再解一层得到原始字节
          var binChunk = '';
          try { binChunk = atob(txt); }
          catch (e2) { cb(null, '分片 ' + (i + 1) + ' 解码失败: ' + errMsg(e2)); return; }
          chunks.push(binChunk);
          total += binChunk.length;
          var p = 6 + Math.floor((i + 1) * 48 / parts);
          onProgress(p, '正在下载更新包 ' + (i + 1) + '/' + parts + ' 片… ' + fmtMB(total));
          next(i + 1);
        });
      }
      next(0);
    });
  }

  /* ---------------- FileSystem 读写 ---------------- */

  function fsWrite(fs, path, bin) {
    var r = tryCall(fs, ['writeAsBinaryString', 'WriteFile'], [path, bin]);
    return r.ok;
  }

  function fsRead(fs, path) {
    var r = tryCall(fs, ['readAsBinaryString', 'ReadFile'], [path]);
    if (!r.ok) return null;
    var v = r.value;
    // ★ readAsBinaryString 失败返回 false，不是 null
    if (v === false || v === null || v === undefined || v === '' || v === 0) return null;
    return String(v);
  }

  function fsExists(fs, path) {
    var r = tryCall(fs, ['Exists', 'ExistsSync', 'exists', 'existsSync'], [path]);
    return !!(r.ok && r.value);
  }

  /** 逐级补建目录（新版本可能引入新子目录）。不检查返回值，交给写入步骤验证 */
  function ensureDir(fs, dir) {
    if (!dir) return;
    var parts = String(dir).split('\\');
    var cur = parts[0];
    for (var i = 1; i < parts.length; i++) {
      cur += '\\' + parts[i];
      if (fsExists(fs, cur)) continue;
      tryCall(fs, ['Mkdir', 'MkDir', 'mkdir', 'mkdirSync',
                   'CreateFolder', 'createFolder',
                   'CreateDirectory', 'createDirectory'], [cur]);
    }
  }

  /* ---------------- 跳过规则 ---------------- */

  /** zipball 顶层目录名已去掉后的相对路径 */
  function isSkip(rel) {
    var r = String(rel).replace(/\\/g, '/');
    if (/^\.git\//.test(r)) return true;
    if (/^dist\//.test(r)) return true;
    if (/^\.workbuddy\//.test(r)) return true;
    if (/^update\/status\.json$/i.test(r)) return true;      // 运行态状态文件
    if (/^update\/.*\.tmp$/i.test(r)) return true;
    if (r === 'README.md' || r === 'publish.xml.example') return true;
    if (/(^|\/)(\.DS_Store|Thumbs\.db|desktop\.ini)$/i.test(r)) return true;
    return false;
  }

  function stamp() {
    var d = new Date(), p = function (n) { return (n < 10 ? '0' : '') + n; };
    return '' + d.getFullYear() + p(d.getMonth() + 1) + p(d.getDate()) + '_' +
           p(d.getHours()) + p(d.getMinutes()) + p(d.getSeconds());
  }

  /* ---------------- 主流程 ---------------- */

  /**
   * 执行更新
   * opts = {
   *   baseDir:      'C:\\...\\BiaoShuToolbox_1.0.0\\'  (末尾带反斜杠)
   *   onProgress:   function(percent, message)
   *   onDone:       function(ok, message, detail)
   * }
   * detail = { count, backup, targetVersion }
   */
  function run(opts) {
    var baseDir = opts.baseDir || '';
    var onProgress = opts.onProgress || function () {};
    var onDone = opts.onDone || function () {};
    var fs = getFS();

    if (!baseDir) { onDone(false, '无法定位安装目录，请使用外部更新脚本'); return; }
    if (!fs) { onDone(false, '当前 WPS 未暴露文件系统接口，无法内置更新，请使用外部更新脚本'); return; }

    var JSZipLib = null;
    try { JSZipLib = (typeof window !== 'undefined' && window.JSZip) ? window.JSZip : (typeof JSZip !== 'undefined' ? JSZip : null); }
    catch (e0) { JSZipLib = null; }
    if (!JSZipLib) { onDone(false, '解压组件未加载，请使用外部更新脚本'); return; }

    // 下载通道：先试已验证的 contents 文本通道，失败再逐个试 zipball 二进制通道
    var errors = [];
    tryContents();

    function tryContents() {
      onProgress(3, '正在通过文本通道下载更新包…');
      downloadViaContents(function (p, m) { onProgress(p, m); }, function (bin, err) {
        if (bin) {
          onProgress(56, '更新包下载完成，正在解压…');
          applyZip(bin);
          return;
        }
        errors.push('文本通道: ' + err);
        onProgress(3, '文本通道失败，正在尝试备用通道…');
        downloadNext(0);
      });
    }

    function downloadNext(i) {
      if (i >= ZIP_URLS.length) {
        onDone(false, '全部下载通道均失败 [' + errors.join('; ') + ']，请检查网络或使用外部更新脚本',
          { errors: errors });
        return;
      }
      onProgress(3, '正在下载更新包（备用通道 ' + (i + 1) + '/' + ZIP_URLS.length + '）…');
      var anyByte = false;
      downloadOne(ZIP_URLS[i], function (loaded, total) {
        anyByte = true;
        if (total > 0) {
          var p = 5 + Math.floor(loaded * 50 / total);
          onProgress(Math.min(55, p), '正在下载更新包… ' + fmtMB(loaded) + ' / ' + fmtMB(total) + ' MB');
        } else {
          onProgress(20, '正在下载更新包… ' + fmtMB(loaded) + ' MB');
        }
      }, function (bin, err) {
        if (!bin) { errors.push('二进制通道' + (i + 1) + ': ' + err); downloadNext(i + 1); return; }
        if (!anyByte) onProgress(55, '更新包下载完成');
        onProgress(56, '更新包下载完成，正在解压…');
        applyZip(bin);
      });
    }

    function applyZip(bin) {
      var u8 = binToU8(bin);
      var loaded = null;
      try { loaded = JSZipLib.loadAsync(u8); } catch (e1) { loaded = null; }
      if (!loaded || typeof loaded.then !== 'function') {
        onDone(false, '解压组件初始化失败：' + errMsg(e1));
        return;
      }
      loaded.then(function (zip) {
        var entries = [], names = [];
        try { names = Object.keys(zip.files); } catch (e2) { names = []; }
        if (!names.length && zip.forEach) {
          zip.forEach(function (p) { names.push(p); });
        }
        for (var i = 0; i < names.length; i++) {
          var zf = null;
          try { zf = zip.files[names[i]]; } catch (e3) { zf = null; }
          if (!zf || zf.dir) continue;
          var rel = String(names[i]).replace(/\\/g, '/');
          // 去掉 zipball 顶层目录 pxj918-biaosutool-<sha>/
          var slash = rel.indexOf('/');
          if (slash < 0) continue;
          rel = rel.substring(slash + 1);
          if (!rel || isSkip(rel)) continue;
          entries.push({ rel: rel, zf: zf });
        }
        if (!entries.length) { onDone(false, '更新包内没有有效文件，安装目录未改动'); return; }

        onProgress(60, '解压完成，共 ' + entries.length + ' 个文件，正在备份当前版本…');
        var backup = doBackup(fs, baseDir, entries);
        onProgress(70, '正在写入新版本文件…');
        writeNext(fs, baseDir, entries, 0, backup);
      }, function (e4) {
        onDone(false, '解压失败：' + errMsg(e4) + '，安装目录未改动');
      });
    }

    /** 尽力备份：只复制本地已存在、即将被覆盖的文件；失败不阻断更新 */
    function doBackup(fs, baseDir, entries) {
      try {
        var hasCopy = false;
        try { hasCopy = !!(fs.CopyFile || fs.copyFile); } catch (e0) { hasCopy = false; }
        if (!hasCopy) return '';
        var bdir = baseDir.replace(/\\$/, '') + '_backup_' + stamp();
        var n = 0;
        for (var i = 0; i < entries.length; i++) {
          var rp = entries[i].rel.replace(/\//g, '\\');
          var src = baseDir + rp;
          if (!fsExists(fs, src)) continue;
          var dst = bdir + '\\' + rp;
          ensureDir(fs, dst.substring(0, dst.lastIndexOf('\\')));
          var r = tryCall(fs, ['CopyFile', 'copyFile'], [src, dst, true]);
          if (r.ok) n++;
        }
        return n > 0 ? bdir : '';
      } catch (e) { return ''; }
    }

    /** 串行逐文件写入（不依赖 Promise.all，旧内核更稳；失败即停避免半套） */
    function writeNext(fs, baseDir, entries, idx, backup) {
      if (idx >= entries.length) {
        var tv = readTargetVersion(fs, baseDir);
        onProgress(100, '写入完成');
        onDone(true, '更新完成，请完全退出并重新打开 WPS 生效', {
          count: entries.length, backup: backup, targetVersion: tv
        });
        return;
      }
      var e = entries[idx];
      var dst = baseDir + e.rel.replace(/\//g, '\\');
      var got = null;
      try { got = e.zf.async('uint8array'); } catch (e1) { got = null; }
      if (!got || typeof got.then !== 'function') {
        onDone(false, '无法读取更新文件 ' + e.rel + '，安装目录可能已部分更新');
        return;
      }
      got.then(function (u8f) {
        ensureDir(fs, dst.substring(0, dst.lastIndexOf('\\')));
        if (!fsWrite(fs, dst, u8ToBin(u8f))) {
          onDone(false, '写入失败：' + dst + '（可能文件被占用或以只读打开），安装目录可能已部分更新');
          return;
        }
        var p = 70 + Math.floor((idx + 1) * 29 / entries.length);
        onProgress(Math.min(99, p), '正在写入 ' + (idx + 1) + '/' + entries.length + '  ' + e.rel);
        writeNext(fs, baseDir, entries, idx + 1, backup);
      }, function (e2) {
        onDone(false, '读取更新文件失败：' + e.rel + '（' + errMsg(e2) + '），安装目录可能已部分更新');
      });
    }

    /** 从刚写入的 version.json 二进制串里提取版本号（只取 ASCII 字段，避开编码问题） */
    function readTargetVersion(fs, baseDir) {
      try {
        var s = fsRead(fs, baseDir + 'update\\version.json');
        if (!s) return '';
        var m = s.match(/"version"\s*:\s*"([^"]+)"/);
        return m ? m[1] : '';
      } catch (e) { return ''; }
    }
  }

  return {
    probe: probe,
    run: run,
    ZIP_URLS: ZIP_URLS,
    isSkip: isSkip,
    binToU8: binToU8,
    u8ToBin: u8ToBin,
    textToBin: textToBin
  };
})();
