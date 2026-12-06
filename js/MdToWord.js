/**
 * ============================================================
 * MdToWord —— Markdown 转 Word「干净版式」插入引擎（ES5，自包含）
 * ============================================================
 * 用途：把从网页 / AI 对话里复制的 Markdown 源码插入到文档光标处
 *       （有选区则替换选区）。
 *
 * 保留：各级标题（套「标题 1-9」样式并同步大纲级别）、加粗、表格
 *       （转真实 Word 表格：表头加粗、加框线、跟随窗口宽度）
 * 保留：填空横线 —— 连续的半角下划线（_ 到 ________）与全角下划线＿＿，一律视作
 *       待填写横线，按 1:1 换成等长空格并施加真下划线（等价 Ctrl+U）。等价于 Word
 *       里「查找 _ → 替换为空格 + 下划线」，不做任何上下文猜测。
 *       代价：__加粗__ / _斜体_ 这类下划线强调不再识别（优先按横线处理），
 *       加粗请用 **加粗**。
 * 段落：Markdown 的一个源码行 = Word 的一个段落（中文表单靠「行」区分填写项），
 *       空行略去。
 * 清除：段落 / 列表 / 引用 / 代码块一律套「正文」样式并清掉继承来的
 *       直接格式；斜体、删除线、行内代码底纹、超链接只留文字。
 *       无序列表用 · 、有序列表用手写阿拉伯数字，嵌套以全角空格缩进
 *       （不使用 Word 自动编号）；引用缩进、分隔线、Markdown 空行略去。
 * 保留（属内容信息）：任务列表 ☑ / ☐、图片 ［图片：说明］
 *
 * 对外接口：MdToWord.insert(md) → { ok, msg, stats }
 *
 * 实现要点（WPS 对象模型与 VBA 一致）：
 *   1) 两遍写入：第一遍只写纯文本并记录每个加粗片段的字符位置，第二遍
 *      用 Range 精确施加格式。这样插入点原有的直接格式不会污染插入内容。
 *   2) 字符位置用「文档总长度变化量」推进（插入前后取 Content.End 求差），
 *      不依赖插入点对象，中英文混排、代理对都不会算错。
 *   3) 表格用「制表符分隔文本 + Range.ConvertToTable」原生转换，放在
 *      最后并倒序处理。
 *   4) 插入点不在空段落时，自动在前后各补段落标记，避免与原文粘连。
 *   5) 全程包在 UndoRecord 内，Ctrl+Z 可整体撤销。
 *   6) 填空横线与加粗同路：第一遍只写空格并记录区间，第二遍用
 *      Font.Underline 施加真下划线——因此不会被「正文」样式或
 *      ClearFormatting 冲掉（顺序上清格式在前、施加下划线在后）。
 * ============================================================
 */
var MdToWord = (function () {

  /* ================= 常量 ================= */

  var WD = {
    LINE_SINGLE: 1,           // wdLineStyleSingle（表格框线）
    UNDERLINE_SINGLE: 1,      // wdUnderlineSingle（填空横线的真下划线，等价 Ctrl+U）
    BODY_TEXT: 10,            // wdOutlineLevelBodyText（正文字符大纲级别）
    STYLE_BODY: '\u6B63\u6587',   // 「正文」
    STYLE_HEADING: '\u6807\u9898 ', // 「标题 」
    LIST_MAX_LEVEL: 5
  };

  /* 行内定界符：顺序敏感（长的必须在前，*** 先于 ** 先于 *）。
     列表里每一条都不可省——它们负责把定界符剥掉只留文字；
     只有 bold 会被落到 Word，删除线仅剥离符号。
     说明：下划线类定界符一个都不留——单个及以上的下划线在 parseInline 里
     更早被当成填空横线截走了（见「填空横线」一节）。 */
  var DELIMS = [
    { d: '***', bold: true },
    { d: '**', bold: true },
    { d: '~~' },
    { d: '*' }
  ];

  var HTML_ENTITIES = {
    amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ',
    ldquo: '\u201C', rdquo: '\u201D', lsquo: '\u2018', rsquo: '\u2019',
    hellip: '\u2026', mdash: '\u2014', ndash: '\u2013', times: '\u00D7',
    divide: '\u00F7', copy: '\u00A9', reg: '\u00AE', trade: '\u2122',
    laquo: '\u00AB', raquo: '\u00BB', deg: '\u00B0', middot: '\u00B7'
  };

  var CJK_RE = /[\u2E80-\u9FFF\uF900-\uFAFF\uFE30-\uFE4F\uFF00-\uFFEF\u3000-\u303F]/;
  /* 汉字之间的 &nbsp;（网页排版常拿它凑间隔）直接吃掉，避免中文里凭空多出空格 */
  var CJK_CHAR = '[\\u2E80-\\u9FFF\\uF900-\\uFAFF\\uFE30-\\uFE4F\\uFF00-\\uFFEF\\u3000-\\u303F]';
  var NBSP_TMP = '\u0002';

  /** 把 &nbsp; 还原成空格，但汉字之间的那种删除（跑两轮处理连续多个） */
  function squashNbsp(s) {
    var out = String(s).replace(/\u00A0/g, NBSP_TMP);
    for (var i = 0; i < 2; i++) {
      out = out.replace(new RegExp(CJK_CHAR + NBSP_TMP + CJK_CHAR, 'g'),
        function (m) { return m.charAt(0) + m.charAt(m.length - 1); });
    }
    return out.replace(new RegExp(NBSP_TMP, 'g'), ' ');
  }

  /* ---------- 填空横线（连续下划线）---------- */

  /** n 个半角空格（填空横线的文字底层，与下划线字符 1:1 对换） */
  function spacesOf(n) {
    return n > 0 ? new Array(n + 1).join(' ') : '';
  }

  /* ================= 行内解析 ================= */

  /** 解码 HTML 实体（&amp; &#39; &#x4e2d; 等） */
  function decodeEntities(s) {
    return String(s || '').replace(/&(#\d+|#x[0-9a-fA-F]+|[A-Za-z][A-Za-z0-9]{1,31});/g,
      function (m, e) {
        var c = String(e);
        if (c.charAt(0) === '#') {
          var code = (c.charAt(1) === 'x' || c.charAt(1) === 'X')
            ? parseInt(c.substring(2), 16)
            : parseInt(c.substring(1), 10);
          if (!isNaN(code) && code > 0 && code <= 0xFFFF) {
            try { return String.fromCharCode(code); } catch (er) { return m; }
          }
          return m;
        }
        var v = HTML_ENTITIES[c.toLowerCase()];
        return (v === undefined) ? m : v;
      });
  }

  /** 给一组 run 打上加粗标记（只有加粗会落到 Word） */
  function applyFlags(runs, f) {
    if (!f.bold) { return runs; }
    for (var i = 0; i < runs.length; i++) { runs[i].bold = true; }
    return runs;
  }

  /**
   * 解析一行内的 Markdown，得到 run 数组：{ text, bold, underline }
   * （斜体、删除线、行内代码、链接只剥离符号保留文字，不在 run 上留标记）
   */
  function parseInline(s) {
    s = String(s === undefined || s === null ? '' : s);
    var runs = [];
    var buf = '';
    var i = 0;
    var n = s.length;

    function flush() {
      if (buf) { runs.push({ text: buf }); buf = ''; }
    }

    while (i < n) {
      var ch = s.charAt(i);

      /* 反斜杠转义 */
      if (ch === '\\' && i + 1 < n && '\\`*_{}[]()#+-.!~>|'.indexOf(s.charAt(i + 1)) >= 0) {
        buf += s.charAt(i + 1);
        i += 2;
        continue;
      }

      /* 行内代码 `code`（内部不再解析） */
      if (ch === '`') {
        var cm = /^(`+)([\s\S]*?)\1/.exec(s.substring(i));
        if (cm) {
          flush();
          runs.push({ text: cm[2] });
          i += cm[0].length;
          continue;
        }
      }

      /* 图片 ![alt](url) → ［图片：说明］文字占位 */
      if (ch === '!' && s.charAt(i + 1) === '[') {
        var im = /^!\[([^\]]*)\]\(\s*([^\s)]*)[^)]*\)/.exec(s.substring(i));
        if (im) {
          flush();
          var alt = decodeEntities(im[1]);
          runs.push({ text: alt ? '\uFF3B\u56FE\u7247\uFF1A' + alt + '\uFF3D' : '\uFF3B\u56FE\u7247\uFF3D' });
          i += im[0].length;
          continue;
        }
      }

      /* 链接 [文字](url) → 只留文字 */
      if (ch === '[') {
        var lm = /^\[([^\]]*)\]\(\s*([^\s)]*)[^)]*\)/.exec(s.substring(i));
        if (lm) {
          flush();
          var label = decodeEntities(lm[1]);
          runs.push({ text: label || lm[2] });
          i += lm[0].length;
          continue;
        }
      }

      /* 自动链接 / 行内 HTML */
      if (ch === '<') {
        var am = /^<((?:https?|ftp|mailto):[^>\s]+)>/.exec(s.substring(i));
        if (am) {
          flush();
          runs.push({ text: am[1] });
          i += am[0].length;
          continue;
        }
        var tm = /^<\/?[A-Za-z][^>]*>/.exec(s.substring(i));
        if (tm) { i += tm[0].length; continue; }  // 丢弃 HTML 标签
      }

      /* HTML 实体 */
      if (ch === '&') {
        var em = /^&(#\d+|#x[0-9a-fA-F]+|[A-Za-z][A-Za-z0-9]{1,31});/.exec(s.substring(i));
        if (em) {
          buf += decodeEntities(em[0]);
          i += em[0].length;
          continue;
        }
      }

      /* 填空横线：任何一个半角下划线（含单个 _）都按「查找 _ → 替换为空格 +
         下划线」处理，1:1 换成等长空格。必须在强调定界符之前判断，否则
         "日期：年__月__日" 会被 __ 配成加粗、下划线整串消失。 */
      if (ch === '_') {
        var ur = /^_+/.exec(s.substring(i));
        var runLen = ur ? ur[0].length : 1;
        flush();
        runs.push({ text: spacesOf(runLen), underline: true });
        i += runLen;
        continue;
      }

      /* 全角下划线 ＿（中文输入法直接敲出来的）：同样按填空横线处理，
         用等宽的全角空格替换，保持与原串同样的长度。 */
      if (ch === '\uFF3F') {
        var fr = /^\uFF3F+/.exec(s.substring(i));
        var fwLen = fr ? fr[0].length : 1;
        flush();
        runs.push({ text: new Array(fwLen + 1).join('\u3000'), underline: true });
        i += fwLen;
        continue;
      }

      /* 强调定界符 */
      var matched = false;
      for (var k = 0; k < DELIMS.length; k++) {
        var dd = DELIMS[k].d;
        if (s.substr(i, dd.length) !== dd) { continue; }
        var after = s.charAt(i + dd.length);
        if (after === '' || /\s/.test(after)) { continue; }   // 起始定界符后不能是空白
        var end = s.indexOf(dd, i + dd.length);
        if (end < 0) { continue; }
        var inner = s.substring(i + dd.length, end);
        if (!inner || /\s$/.test(inner)) { continue; }        // 结束定界符前不能是空白
        if (dd.length === 1) {
          if (s.charAt(end + 1) === dd) { continue; }         // ** 不要被单个 * 抢先匹配
        }
        flush();
        runs = runs.concat(applyFlags(parseInline(inner), DELIMS[k]));
        i = end + dd.length;
        matched = true;
        break;
      }
      if (matched) { continue; }

      buf += ch;
      i++;
    }
    flush();
    return runs;
  }

  /* ================= 块级解析 ================= */

  function isBlankLine(l) { return /^\s*$/.test(l); }

  /** 表格分隔行 |---|:--:|---| */
  function isTableSep(l) {
    if (l.indexOf('-') < 0) { return false; }
    return /^\s{0,3}\|?\s*:?-{1,}:?\s*(\|\s*:?-{1,}:?\s*)*\|?\s*$/.test(l);
  }

  /** 拆分表格行，兼容转义竖线 \| */
  function splitRow(l) {
    var s = String(l).replace(/^\s+|\s+$/g, '');
    s = s.replace(/^\|/, '').replace(/\|$/, '');
    s = s.replace(/\\\|/g, '\u0001');
    var parts = s.split('|');
    for (var i = 0; i < parts.length; i++) {
      parts[i] = parts[i].replace(/\u0001/g, '|').replace(/^\s+|\s+$/g, '');
    }
    if (parts.length === 1 && parts[0] === '') { parts = []; }
    return parts;
  }

  /** 对齐标记：:-: 居中 / -: 右对齐 / 其他左对齐 */
  function alignOf(cell) {
    var c = String(cell || '');
    var left = c.charAt(0) === ':';
    var right = c.charAt(c.length - 1) === ':';
    if (left && right) { return 1; }
    if (right) { return 2; }
    return 0;
  }

  /** 合并段落内的多行：中英文之间不硬塞空格 */
  function joinPara(arr) {
    var out = '';
    for (var i = 0; i < arr.length; i++) {
      var seg = String(arr[i] === undefined || arr[i] === null ? '' : arr[i]);
      if (!seg) { continue; }
      if (out) {
        var prev = out.charAt(out.length - 1);
        var cur = seg.charAt(0);
        if (!CJK_RE.test(prev) && !CJK_RE.test(cur)) { out += ' '; }
      }
      out += seg;
    }
    return out;
  }

  /** 是否是「另一个块的开头」——用于截断段落收集 */
  function isBlockStart(l, lines, idx) {
    if (/^\s{0,3}(#{1,6})\s+/.test(l)) { return true; }
    if (/^\s*(```|~~~)/.test(l)) { return true; }
    if (/^\s{0,3}>/.test(l)) { return true; }
    if (/^\s{0,3}([-*_])(\s*\1){2,}\s*$/.test(l)) { return true; }
    if (/^\s*([-*+]|\d{1,9}[.)])\s+/.test(l)) { return true; }
    // 表格：行首是 | ，或本行的下一行是 |---|---| 分隔行
    if (l.indexOf('|') >= 0) {
      if (/^\s{0,3}\|/.test(l)) { return true; }
      if (lines && idx !== undefined && idx + 1 < lines.length && isTableSep(lines[idx + 1])) { return true; }
    }
    return false;
  }

  /** 解析 Markdown 源码 → 块数组 */
  function parseBlocks(src) {
    var text = squashNbsp(String(src === undefined || src === null ? '' : src)
      /* 网页 / 微信 / 知乎复制常带的隐形污染：零宽字符、BOM、软连字符、行内换行符，
         它们是「多余格式」的一种，肉眼看不见但会让标题样式、加粗边界错位 */
      .replace(/[\u200B-\u200D\uFEFF\u2060\u00AD]/g, '')
      .replace(/\u2028|\u2029/g, '\n'))
      .replace(/\r\n?/g, '\n')
      .replace(/\t/g, '    ');
    var lines = text.split('\n');
    var blocks = [];
    var i = 0;

    /* 开头的 YAML front matter（--- … ---）整块丢弃 */
    if (lines.length && /^\s*---\s*$/.test(lines[0])) {
      for (var fm2 = 1; fm2 < lines.length; fm2++) {
        if (/^\s*---\s*$/.test(lines[fm2])) {
          if (fm2 > 1 && /^\s*[A-Za-z_][\w-]*\s*:/.test(lines[1])) {
            lines = lines.slice(fm2 + 1);
          }
          break;
        }
      }
    }

    /* 整体被一个 ```markdown … ``` 围栏包裹（AI 回答常见）→ 剥掉外层围栏，
       否则整篇会被当成一个代码块。剥离条件（三重保险，宁可少剥不可错剥）：
         ① 外层围栏语言为空 / markdown / md（```js 之类绝不剥）；
         ② 末行必须是同类的结束围栏（否则只是「文档以代码块开头」）；
         ③ 围栏内部出现了 Markdown 块级特征（标题/列表/引用/表格），
            据此区分「markdown 被围栏包住」与「用户故意用围栏包一段代码」。 */
    var t0 = 0, t1 = lines.length - 1;
    while (t0 <= t1 && isBlankLine(lines[t0])) { t0++; }
    while (t1 >= t0 && isBlankLine(lines[t1])) { t1--; }
    if (t1 - t0 >= 2) {
      var openM = /^\s*(`{3,}|~{3,})\s*([A-Za-z0-9_+-]*)\s*$/.exec(lines[t0]);
      var closeM = /^\s*(`{3,}|~{3,})\s*$/.exec(lines[t1]);
      if (openM && closeM && openM[1].charAt(0) === closeM[1].charAt(0)) {
        var fLang = String(openM[2] || '').toLowerCase();
        if (fLang === '' || fLang === 'markdown' || fLang === 'md') {
          var looksMd = false;
          for (var fi = t0 + 1; fi < t1 && !looksMd; fi++) {
            var fl = lines[fi];
            if (/^\s{0,3}#{1,6}\s+\S/.test(fl)) { looksMd = true; }
            else if (/^\s{0,3}>/.test(fl)) { looksMd = true; }
            else if (/^\s*([-*+]|\d{1,9}[.)])\s+\S/.test(fl)) { looksMd = true; }
            else if (fl.indexOf('|') >= 0 && fi + 1 < t1 && isTableSep(lines[fi + 1])) { looksMd = true; }
          }
          if (looksMd) { lines = lines.slice(t0 + 1, t1); }
        }
      }
    }

    while (i < lines.length) {
      var line = lines[i];

      if (isBlankLine(line)) { i++; continue; }

      /* --- 围栏代码块 --- */
      var fenceM = /^\s*(`{3,}|~{3,})\s*([^\s`]*)/.exec(line);
      if (fenceM) {
        var fence = fenceM[1];
        var fenceCh = fence.charAt(0);
        i++;
        var codeLines = [];
        var closeRe = new RegExp('^\\s*' + (fenceCh === '`' ? '`' : '~') + '{3,}\\s*$');
        while (i < lines.length && !closeRe.test(lines[i])) {
          codeLines.push(lines[i]);
          i++;
        }
        if (i < lines.length) { i++; }  // 跳过结束围栏
        blocks.push({ type: 'code', lines: codeLines });
        continue;
      }

      /* --- 分隔线（不承载内容，直接跳过） --- */
      if (/^\s{0,3}([-*_])(\s*\1){2,}\s*$/.test(line)) {
        i++;
        continue;
      }

      /* --- ATX 标题 --- */
      var atxM = /^\s{0,3}(#{1,6})\s+(.*?)\s*#*\s*$/.exec(line);
      if (atxM) {
        blocks.push({ type: 'heading', level: atxM[1].length, text: atxM[2] });
        i++;
        continue;
      }

      /* --- Setext 标题 --- */
      if (i + 1 < lines.length && !isBlankLine(lines[i + 1]) && !isBlockStart(line, lines, i)) {
        if (/^\s{0,3}={2,}\s*$/.test(lines[i + 1])) {
          blocks.push({ type: 'heading', level: 1, text: line.replace(/^\s+|\s+$/g, '') });
          i += 2;
          continue;
        }
        if (/^\s{0,3}-{2,}\s*$/.test(lines[i + 1])) {
          blocks.push({ type: 'heading', level: 2, text: line.replace(/^\s+|\s+$/g, '') });
          i += 2;
          continue;
        }
      }

      /* --- 引用（连续 > 行，内部递归解析；引用格式本身不再保留，
             递归结果直接按普通块展开） --- */
      if (/^\s{0,3}>/.test(line)) {
        var quoteRaw = [];
        while (i < lines.length && /^\s{0,3}>/.test(lines[i])) {
          quoteRaw.push(lines[i].replace(/^\s{0,3}>\s?/, ''));
          i++;
        }
        var subBlocks = parseBlocks(quoteRaw.join('\n'));
        for (var qb = 0; qb < subBlocks.length; qb++) { blocks.push(subBlocks[qb]); }
        continue;
      }

      /* --- 表格 --- */
      if (line.indexOf('|') >= 0 && i + 1 < lines.length && isTableSep(lines[i + 1])) {
        var header = splitRow(line);
        var aligns = [];
        var sepCells = splitRow(lines[i + 1]);
        for (var sa = 0; sa < sepCells.length; sa++) { aligns.push(alignOf(sepCells[sa])); }
        i += 2;
        var rows = [];
        while (i < lines.length && !isBlankLine(lines[i]) && lines[i].indexOf('|') >= 0) {
          if (isTableSep(lines[i])) { i++; continue; }
          rows.push(splitRow(lines[i]));
          i++;
        }
        if (header.length) {
          blocks.push({ type: 'table', header: header, align: aligns, rows: rows });
          continue;
        }
      }

      /* --- 列表（含嵌套与任务列表） --- */
      var listM = /^(\s*)([-*+]|\d{1,9}[.)])\s+(.*)$/.exec(line);
      if (listM) {
        var ordered = /^\d/.test(listM[2]);
        var startNo = ordered ? parseInt(listM[2], 10) : 1;
        if (isNaN(startNo) || startNo < 1) { startNo = 1; }
        var items = [];
        while (i < lines.length) {
          var cur = lines[i];
          if (isBlankLine(cur)) {
            // 空行后：同类列表且缩进未回退 → 视为同一列表（松散列表）；
            // 缩进回退（如子项结束回到顶级）→ 列表结束，另起新列表。
            if (i + 1 < lines.length && items.length) {
              var nextM = /^(\s*)([-*+]|\d{1,9}[.)])\s+/.exec(lines[i + 1]);
              if (nextM && (/^\d/.test(nextM[2]) === ordered)) {
                var nextLvl = nextM[1].length >= 2
                  ? Math.min(Math.floor(nextM[1].length / 2), WD.LIST_MAX_LEVEL) : 0;
                if (nextLvl >= items[items.length - 1].level) { i++; continue; }
              }
            }
            break;
          }
          var itemM = /^(\s*)([-*+]|\d{1,9}[.)])\s+(.*)$/.exec(cur);
          if (!itemM) {
            // 缩进续行 → 并入上一项
            if (items.length && /^\s+\S/.test(cur)) {
              items[items.length - 1].text = joinPara([items[items.length - 1].text, cur.replace(/^\s+|\s+$/g, '')]);
              i++;
              continue;
            }
            break;
          }
          if (/^\d/.test(itemM[2]) !== ordered) { break; }
          var ind = itemM[1].length;
          var lvl = ind >= 2 ? Math.min(Math.floor(ind / 2), WD.LIST_MAX_LEVEL) : 0;
          var itemText = itemM[3];
          var task = null;
          var taskM = /^\[([ xX])\]\s*(.*)$/.exec(itemText);
          if (taskM) {
            task = (taskM[1].toLowerCase() === 'x') ? 'x' : ' ';
            itemText = taskM[2];
          }
          items.push({ level: lvl, text: itemText, task: task });
          i++;
        }
        if (items.length) {
          blocks.push({ type: 'list', ordered: ordered, start: startNo, items: items });
          continue;
        }
      }

      /* --- 普通段落：一个源码行 = 一个 Word 段落 ---
         中文表单是靠「行」区分填写项的：
             承诺单位（盖章）：________
             法定代表人或授权代表（签字）：________
             日期：年__月__日
             联系电话：____
         Markdown 会把这几行算作同一个软换行段落，一旦按段落合并，所有填写项
         就全挤到同一行里了。这里逐行出段，让结果和源码长相一致。 */
      blocks.push({ type: 'para', text: line.replace(/^\s+|\s+$/g, '') });
      i++;
      while (i < lines.length && !isBlankLine(lines[i]) && !isBlockStart(lines[i], lines, i)) {
        var nx = lines[i];
        // Setext 下划线属于上一个段落 → 停止收集
        if (/^\s{0,3}(={2,}|-{2,})\s*$/.test(nx)) { break; }
        blocks.push({ type: 'para', text: nx.replace(/^\s+|\s+$/g, '') });
        i++;
      }
      continue;
    }

    return blocks;
  }

  /* ================= 文档写入 ================= */

  function hasWpsApp() {
    try { return (typeof wps !== 'undefined') && !!wps.WpsApplication; } catch (e) { return false; }
  }

  /**
   * 把 Markdown 插入到文档光标处。src：Markdown 文本
   * 返回 { ok, msg, stats }
   */
  function insert(src) {
    var stats = { heading: 0, table: 0, bold: 0, underline: 0 };

    if (!hasWpsApp()) { return { ok: false, msg: '请在 WPS 中打开本面板使用', stats: stats }; }
    var doc = Utils.getDoc();
    if (!doc) { return { ok: false, msg: '请先打开一个 Word 文档', stats: stats }; }

    var blocks = parseBlocks(src);
    if (!blocks.length) { return { ok: false, msg: '请先粘贴 Markdown 内容', stats: stats }; }

    var app = Utils.getApplication();
    var sel = null;
    try { sel = app.Selection; } catch (e) { sel = null; }
    if (!sel) { return { ok: false, msg: '无法获取光标位置', stats: stats }; }

    var p0 = 0, p1 = 0;
    try {
      var r0 = sel.Range;
      p0 = r0.Start;
      p1 = r0.End;
    } catch (e) { return { ok: false, msg: '无法读取光标位置', stats: stats }; }

    var inTableAtCursor = false;
    try { inTableAtCursor = !!sel.Range.Information(12); } catch (e) {}

    /* ---- 小工具：文档末尾字符位置（用于推进入点） ---- */
    function docEnd() {
      try { return doc.Content.End; } catch (e) { return -1; }
    }

    var rec = null;
    try {
      rec = app.UndoRecord;
      rec.StartCustomRecord('Ai格式转换（Markdown 转 Word）');
    } catch (e) { rec = null; }

    var ok = false;
    var errMsg = '';
    var endPos = p0;
    var tableOffsets = [];   // 表格转换引起的长度变化 {pos, delta}

    try {
      /* ---------- 0) 有选区则先替换 ---------- */
      if (p1 > p0) {
        try { doc.Range(p0, p1).Delete(); } catch (e) {}
      }

      /* ---------- 1) 第一遍：写纯文本，记录字符位置 ---------- */
      var pos = p0;

      function ins(t) {
        t = String(t === undefined || t === null ? '' : t);
        if (!t) { return; }
        var before = docEnd();
        var rr = doc.Range(pos, pos);
        var wrote = false;
        try { rr.InsertAfter(t); wrote = true; } catch (e) {}
        if (!wrote) {
          try { rr.Text = t; wrote = true; } catch (e2) {}
        }
        if (!wrote) { throw new Error('写入文档失败（文档可能处于保护 / 只读状态）'); }
        var after = docEnd();
        var d = (before >= 0 && after >= 0) ? (after - before) : t.length;
        if (d <= 0) { d = t.length; }
        pos = pos + d;
      }

      /** 写入一行行内内容，返回需要施加的直接格式片段（加粗 / 下划线） */
      function writeInline(text) {
        var runs = parseInline(text);
        var out = [];
        for (var i = 0; i < runs.length; i++) {
          var s0 = pos;
          ins(runs[i].text);
          if (pos > s0 && (runs[i].bold || runs[i].underline)) {
            out.push({
              start: s0, end: pos,
              bold: !!runs[i].bold,
              underline: !!runs[i].underline
            });
          }
        }
        return out;
      }

      /* 光标所在段落的文本扫描（不依赖 Paragraphs 集合的版本差异）：
         · textToParaEnd(pos)  —— 光标之后、本段段落标记之前的内容
         · scanParaText(pos)   —— 光标所在整段的文本（段前 + 段后，不含 ¶）
         只扫描必要长度，避免长文档全文读取。 */
      var SCAN_MAX = 2000;

      function textToParaEnd(atPos) {
        var lim = Math.min(docEnd(), atPos + SCAN_MAX);
        if (lim <= atPos) { return ''; }
        var t = '';
        try { t = String(doc.Range(atPos, lim).Text || ''); } catch (e) { t = ''; }
        var idx = t.indexOf('\r');
        if (idx >= 0) { t = t.substring(0, idx); }
        return t.replace(/[\v\f]/g, '');
      }

      function scanParaText(atPos) {
        var ahead = textToParaEnd(atPos);
        var lo = Math.max(0, atPos - SCAN_MAX);
        var back = '';
        if (atPos > lo) {
          try { back = String(doc.Range(lo, atPos).Text || ''); } catch (e) { back = ''; }
        }
        var bi = back.lastIndexOf('\r');
        if (bi >= 0) { back = back.substring(bi + 1); }
        return back.replace(/[\v\f]/g, '') + ahead;
      }

      /* 插入点是否位于空段落：是则直接写，否则先补一个段落标记断开前面的内容 */
      var needBreak = !/^\s*$/.test(scanParaText(p0));

      /* 是否需要收尾段落标记：仅当光标之后本段还残留内容时才加，避免与残留
         文字黏成同一段；若后面只剩原段落标记 / 别的段落，则无需再加。
         （必须在补前置段落标记之前、且在选区删除之后判断） */
      var needTail = !/^\s*$/.test(textToParaEnd(p0));

      if (needBreak) { ins('\r'); }

      var segs = [];
      for (var bi = 0; bi < blocks.length; bi++) {
        var b = blocks[bi];
        if (bi > 0) { ins('\r'); }
        var g = {
          block: b,
          start: pos,
          end: pos,
          runs: [],
          items: null,
          cellRuns: [],
          headStart: -1,
          headEnd: -1
        };

        if (b.type === 'heading' || b.type === 'para') {
          g.runs = writeInline(b.text);
          g.end = pos;

        } else if (b.type === 'code') {
          for (var ci = 0; ci < b.lines.length; ci++) {
            if (ci > 0) { ins('\r'); }
            ins(b.lines[ci]);
          }
          g.end = pos;

        } else if (b.type === 'list') {
          g.items = [];
          /* 手写编号：有序列表按原文序号输出阿拉伯数字，无序列表统一用 ·；
             嵌套层级用全角空格缩进（不使用 Word 自动编号，故无需列表样式）。 */
          var counters = {};
          var markers = [];
          for (var mk = 0; mk < b.items.length; mk++) {
            var lv = b.items[mk].level;
            var isTask = (b.items[mk].task !== null && b.items[mk].task !== undefined);
            if (isTask) {
              markers.push(null);           // 任务项只出 ☑ / ☐，不再叠加序号或 ·
            } else if (b.ordered) {
              if (counters[lv] === undefined) { counters[lv] = (lv === 0 ? b.start : 1); }
              markers.push(counters[lv] + '.');
              counters[lv]++;
              for (var ck in counters) {
                if (parseInt(ck, 10) > lv) { delete counters[ck]; }
              }
            } else {
              markers.push('\u00B7');       // ·
            }
          }
          for (var li = 0; li < b.items.length; li++) {
            if (li > 0) { ins('\r'); }
            var is0 = pos;
            var task = b.items[li].task;
            var ind = '';
            for (var lvn = 0; lvn < b.items[li].level; lvn++) { ind += '\u3000'; }  // 全角空格缩进
            ins(ind);
            if (task !== null && task !== undefined) {
              ins(task === 'x' ? '\u2611 ' : '\u2610 ');
            } else if (markers[li]) {
              ins(markers[li] + ' ');
            }
            g.items.push({ start: is0, end: pos, runs: writeInline(b.items[li].text) });
          }
          g.end = pos;

        } else if (b.type === 'table') {
          var allRows = [b.header];
          for (var rr2 = 0; rr2 < b.rows.length; rr2++) { allRows.push(b.rows[rr2]); }
          var maxCols = 0;
          for (var mc = 0; mc < allRows.length; mc++) {
            if (allRows[mc].length > maxCols) { maxCols = allRows[mc].length; }
          }
          for (var ri = 0; ri < allRows.length; ri++) {
            if (ri > 0) { ins('\r'); }
            var rs0 = pos;
            var cells = allRows[ri].slice(0);
            while (cells.length < maxCols) { cells.push(''); }
            /* 单元格内同样按行内解析：去掉 ** 之类符号，只把加粗记下来 */
            var rowRuns = [];
            for (var cc = 0; cc < cells.length; cc++) {
              if (cc > 0) { ins('\t'); }
              var cellRuns = writeInline(cells[cc]);
              for (var ck2 = 0; ck2 < cellRuns.length; ck2++) { rowRuns.push(cellRuns[ck2]); }
            }
            if (ri === 0) { g.headStart = rs0; g.headEnd = pos; }
            g.cellRuns.push(rowRuns);
          }
          ins('\r');  // 表格末尾补段落标记，供 ConvertToTable 正确收官
          g.end = pos;
          g.rowCount = allRows.length;
          g.cols = maxCols;
        }

        segs.push(g);
      }

      endPos = pos;
      if (needTail) {
        ins('\r');   // 收尾：把插入内容与光标后残留的原文分开
        endPos = pos;
      }

      /* ---------- 2) 第二遍：段落与行内格式（先备好小工具，再逐块施加） ---------- */

      /** 给记录的片段施加直接格式：加粗 / 下划线（writeInline 只记这两项） */
      function applyRuns(list) {
        if (!list) { return; }
        for (var i = 0; i < list.length; i++) {
          var it = list[i];
          if (it.end <= it.start) { continue; }
          var rr = null;
          try { rr = doc.Range(it.start, it.end); } catch (e) { rr = null; }
          if (!rr) { continue; }
          if (it.bold) {
            try { rr.Font.Bold = -1; } catch (e) {}
            stats.bold++;
          }
          if (it.underline) {
            /* Font.Underline = wdUnderlineSingle，1 不行再退 -1（True）；
               这一步必须在「正文」样式 / ClearFormatting 之后，否则会被清掉 */
            var ulOk = false;
            try { rr.Font.Underline = WD.UNDERLINE_SINGLE; ulOk = true; } catch (e2) {}
            if (!ulOk) { try { rr.Font.Underline = -1; ulOk = true; } catch (e3) {} }
            if (ulOk) { stats.underline++; }
          }
        }
      }

      /** 取位置所在的段落对象 */
      function paraAt(s, e) {
        var r = null;
        try { r = doc.Range(s, e > s ? e : s + 1); } catch (e1) {
          try { r = doc.Range(s, s); } catch (e2) { return null; }
        }
        try { return r.Paragraphs.Item(1); } catch (e3) { return null; }
      }

      /** 遍历范围内的所有段落 */
      function eachPara(s, e, fn) {
        var r = null;
        try { r = doc.Range(s, e > s ? e : s + 1); } catch (e1) { return; }
        var n = 0;
        try { n = r.Paragraphs.Count; } catch (e2) { return; }
        for (var i = 1; i <= n; i++) {
          var p = null;
          try { p = r.Paragraphs.Item(i); } catch (e3) { continue; }
          if (p) { fn(p); }
        }
      }

      /** 把一段设为「正文」样式：先清除继承来的直接格式（光标所在段落的缩进、字体、
          加粗、底纹等都会跟着进来），再套「正文」样式。
          注意：只清「直接格式」，不再硬性把缩进/对齐归零——这样段落最终呈现的就是
          文档里「正文」样式本身的定义（例如中文公文常见的首行缩进 2 字符），
          既不会被光标处的格式污染，也不会破坏文档既有的排版规范。 */
      function setBodyParagraph(p) {
        if (!p) { return; }
        try { p.Range.ClearFormatting(); } catch (e) {}
        var styled = false;
        try { p.Style = WD.STYLE_BODY; styled = true; } catch (e) {}            // 正文
        if (!styled) { try { p.Style = 'Normal'; styled = true; } catch (e2) {} }
        if (!styled) { try { p.Style = -1; } catch (e3) {} }                    // wdStyleNormal
        try { p.OutlineLevel = WD.BODY_TEXT; } catch (e) {}                     // 正文字符大纲级别
      }

      /** 标题段落：套「标题 N」样式（进目录 / 导航窗格可用）并同步大纲级别。
          同样只清直接格式、保留样式自身的定义，保证「光标停在哪都不影响插入结果」。 */
      function setHeadingParagraph(hp, level) {
        if (!hp) { return; }
        try { hp.Range.ClearFormatting(); } catch (e) {}
        var applied = false;
        try { hp.Style = WD.STYLE_HEADING + level; applied = true; } catch (e) {}
        if (!applied) { try { hp.Style = -(level + 1); applied = true; } catch (e2) {} }
        try { hp.OutlineLevel = level; } catch (e) {}
      }

      /* ---------- 2) 第二遍：逐块施加段落样式与加粗 ---------- */
      for (var si = 0; si < segs.length; si++) {
        var sg = segs[si];
        var sb = sg.block;

        if (sb.type === 'heading') {
          setHeadingParagraph(paraAt(sg.start, sg.end), sb.level);
          applyRuns(sg.runs);
          stats.heading++;

        } else if (sb.type === 'table') {
          /* 整表先按正文清理，再补表头加粗与单元格内加粗；
             实际建表在第三遍用 ConvertToTable 完成 */
          eachPara(sg.start, sg.end, setBodyParagraph);
          var shp = paraAt(sg.headStart, sg.headEnd);
          if (shp) { try { shp.Range.Font.Bold = -1; } catch (e) {} }
          for (var cri = 0; cri < sg.cellRuns.length; cri++) { applyRuns(sg.cellRuns[cri]); }
          if (!inTableAtCursor) { stats.table++; }

        } else if (sb.type === 'list') {
          /* 编号已在第一遍写成手写文字，这里只需清成正文 + 补加粗 */
          for (var sli = 0; sli < sg.items.length; sli++) {
            setBodyParagraph(paraAt(sg.items[sli].start, sg.items[sli].end));
            applyRuns(sg.items[sli].runs);
          }

        } else {
          /* 普通段落 / 代码块：一律降级为正文 */
          eachPara(sg.start, sg.end, setBodyParagraph);
          applyRuns(sg.runs);
        }
      }

      /* ---------- 3) 第三遍：表格转换（倒序，避免相互影响位置） ---------- */
      if (!inTableAtCursor) {
        for (var ti = segs.length - 1; ti >= 0; ti--) {
          var tg = segs[ti];
          if (tg.block.type !== 'table') { continue; }
          var tRows = tg.rowCount || 0;
          if (tRows < 1 || tg.end <= tg.start) { continue; }
          var beforeLen = docEnd();
          var tr = null;
          var conv = false;
          try { tr = doc.Range(tg.start, tg.end); } catch (e) { tr = null; }
          if (tr) {
            try { tr.ConvertToTable('\t', tRows, tg.cols || 2); conv = true; } catch (e) {}
            if (!conv) { try { tr.ConvertToTable('\t'); conv = true; } catch (e2) {} }
          }
          if (conv) {
            var afterLen = docEnd();
            var delta = (beforeLen >= 0 && afterLen >= 0) ? (afterLen - beforeLen) : 0;
            tableOffsets.push({ pos: tg.start, delta: delta });
            try {
              var tbl = tr.Tables.Item(1);
              try { tbl.Borders.InsideLineStyle = WD.LINE_SINGLE; } catch (e) {}
              try { tbl.Borders.OutsideLineStyle = WD.LINE_SINGLE; } catch (e) {}
              try { tbl.Rows.Item(1).HeadingFormat = true; } catch (e) {}
              try { tbl.AutoFitBehavior(2); } catch (e) {}   // wdAutoFitWindow
              /* 按 Markdown 的对齐标记设置列对齐（居中 / 右对齐；左对齐是默认值，不用设） */
              if (tg.block.align) {
                for (var ac = 0; ac < tg.block.align.length; ac++) {
                  try {
                    var al = tg.block.align[ac];
                    if (al === 1 || al === 2) {
                      tbl.Columns.Item(ac + 1).Select();
                      app.Selection.ParagraphFormat.Alignment = al;
                    }
                  } catch (e) {}
                }
                try { sel.SetRange(tg.start, tg.start); } catch (e) {}
              }
            } catch (e3) {}
          } else {
            stats.table = Math.max(0, stats.table - 1);
          }
        }
      }

      /* ---------- 4) 表格转换会改变文档长度，光标落点按变化量补偿 ---------- */
      function adjust(p) {
        var d = 0;
        for (var i = 0; i < tableOffsets.length; i++) {
          if (tableOffsets[i].pos < p) { d += tableOffsets[i].delta; }
        }
        return p + d;
      }

      /* ---------- 5) 光标定位到插入内容末尾 ---------- */
      var finalPos = adjust(endPos);
      try { sel.SetRange(finalPos, finalPos); } catch (e) {}

      ok = true;

    } catch (e) {
      ok = false;
      errMsg = (e && e.message) ? e.message : String(e);
    } finally {
      if (rec) { try { rec.EndCustomRecord(); } catch (e) {} }
    }

    if (!ok) {
      return { ok: false, msg: '转换出错：' + errMsg, stats: stats };
    }

    /* 面板只用一行小字展示结果，故只报「保留了样式的项」，越短越好 */
    var parts = [];
    if (stats.heading) { parts.push('标题 ' + stats.heading); }
    if (stats.table) { parts.push('表格 ' + stats.table); }
    if (stats.bold) { parts.push('加粗 ' + stats.bold); }
    if (stats.underline) { parts.push('下划线 ' + stats.underline); }
    var msg = parts.length ? '已插入 ' + parts.join(' · ') : '已按正文插入';
    if (inTableAtCursor) { msg += '（表格按制表符文本保留）'; }

    return { ok: true, msg: msg, stats: stats };
  }

  /* ================= 对外接口 ================= */
  return { insert: insert };

})();
