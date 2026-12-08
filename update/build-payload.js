/**
 * ============================================================
 * 生成 GitHub 仓库内的 base64 分片更新包
 * ============================================================
 * 用法：node update/build-payload.js
 *
 * 背景：WPS 内嵌旧内核下载 zipball（二进制 / 302 重定向）会失败，
 *       但 GitHub contents API 的「文本 + base64」通道实测可用
 *       （面板读仓库版本号用的就是它）。所以把整个更新包打包成 zip，
 *       再转成 base64 文本切成小片存进仓库，更新器逐片用 contents API
 *       读取后拼接、解压、写入。
 *
 * 输出：
 *   update/payload/latest.json      —— {version, size, parts, chunk}
 *   update/payload/<version>/p0.txt —— base64 分片（纯 ASCII）
 *   update/payload/<version>/p1.txt ...
 *
 * 每次发版：先升 update/version.json 的版本号 → 跑本脚本 → 把 update/payload
 * 一起提交推送。旧版本分片目录保留（兼容老版本更新）。
 * ============================================================
 */
'use strict';

var fs = require('fs');
var path = require('path');
var JSZip = require('../js/lib/jszip.min.js');

var ROOT = path.resolve(__dirname, '..');
var PAYLOAD_DIR = path.join(__dirname, 'payload');
var CHUNK = 600000; // 每片 base64 字符数；contents API 对 >1MB 文件不返回 content，留足余量

function readJSON(p) {
  return JSON.parse(fs.readFileSync(p, 'utf8').replace(/^\uFEFF/, ''));
}

/** 递归收集待打包文件；返回 [{rel, abs}]，rel 用 / 分隔 */
function collect(dir, base, out) {
  base = base || dir;
  out = out || [];
  var items = fs.readdirSync(dir);
  for (var i = 0; i < items.length; i++) {
    var name = items[i];
    var abs = path.join(dir, name);
    var rel = path.relative(base, abs).split(path.sep).join('/');
    var st = fs.statSync(abs);
    if (st.isDirectory()) {
      // 排除：dist / payload / 版本控制 / 临时
      if (name === 'dist' || name === 'payload' || name === '.git' ||
          name === '.workbuddy' || name === 'node_modules') continue;
      collect(abs, base, out);
    } else {
      if (/^_.*\.png$/i.test(name)) continue;
      if (/\.tmp$/i.test(name)) continue;
      if (name === 'Thumbs.db' || name === 'desktop.ini') continue;
      if (rel.indexOf('update/payload/') === 0) continue;
      out.push({ rel: rel, abs: abs });
    }
  }
  return out;
}

function main() {
  var version = readJSON(path.join(__dirname, 'version.json')).version;
  if (!version) throw new Error('version.json 缺少 version');

  var files = collect(ROOT);
  console.log('打包文件数: ' + files.length);

  var zip = new JSZip();
  // ★ 加顶层容器目录：Updater.applyZip 会剥掉第一段（原为 zipball 的
  //   pxj918-biaosutool-<sha>/ 设计）。payload 包也必须带一层，否则
  //   icons/btn.png 会被误写成根目录下的 btn.png，子目录结构全丢。
  var TOP = 'biaosu-payload/';
  for (var i = 0; i < files.length; i++) {
    zip.file(TOP + files[i].rel, fs.readFileSync(files[i].abs));
  }

  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE', compressionOptions: { level: 6 } })
    .then(function (buf) {
      var b64 = buf.toString('base64');
      var parts = Math.ceil(b64.length / CHUNK);

      var verDir = path.join(PAYLOAD_DIR, version);
      if (!fs.existsSync(verDir)) fs.mkdirSync(verDir, { recursive: true });

      for (var p = 0; p < parts; p++) {
        var piece = b64.substring(p * CHUNK, (p + 1) * CHUNK);
        fs.writeFileSync(path.join(verDir, 'p' + p + '.txt'), piece, 'ascii');
      }

      var meta = {
        version: version,
        size: buf.length,
        parts: parts,
        chunk: CHUNK,
        files: files.length
      };
      fs.writeFileSync(path.join(PAYLOAD_DIR, 'latest.json'),
        JSON.stringify(meta, null, 2) + '\n', 'utf8');

      console.log('版本: ' + version);
      console.log('zip 大小: ' + (buf.length / 1024).toFixed(0) + ' KB');
      console.log('base64 长度: ' + b64.length);
      console.log('分片数: ' + parts + ' (每片 <= ' + CHUNK + ')');
      console.log('输出目录: ' + verDir);
      console.log('完成。请把 update/payload 提交并推送到 GitHub。');
    });
}

main().catch(function (e) {
  console.error('生成失败:', e && e.stack || e);
  process.exit(1);
});
