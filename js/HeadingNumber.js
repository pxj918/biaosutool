/**
 * 标书工具箱 - 批量添加标题编号（完整版）
 * 参照收费版标书宏 ui/xuhaochuli/headingNumbering.js + headingNumber.js 的算法，
 * 全部 ES5 语法，依赖 Utils.getDoc()/getSelection() 与 common.js 的 UI.batch。
 *
 * 相比旧的 NumberProcess.addHeading 补齐：
 *  - 4 种编号样式：中文(一) / 阿拉伯(1) / 圈号(①) / 字母(A)，中文支持到 9999
 *  - 8 套常用预设（一、/（一）/1.、第一章/1.1… 等），每级可独立设样式/前后缀/起始值
 *  - "关联上级标题"开关（1.1 联动）与独立计数（一、）自由切换
 *  - 扫描时排除目录条目与 TOC 域，避免给目录重新编号
 *  - 写入时识别并覆盖旧编号（不会变成"一、一、标题"），倒序写入 + 段首快照校验
 */
var HeadingNumber = {

  SEP: '.',
  SNAP: 8,

  /* 编号样式：选项文字即样例 */
  STYLES: [
    { v: 'chinese', t: '一' },
    { v: 'arabic',  t: '1' },
    { v: 'circle',  t: '①' },
    { v: 'alpha',   t: 'A' }
  ],

  /* 8 套预设：只定义 1-3 级，4 级起一律"上级+本级"(1.1.1.1)
     link=true 接上级编号；false 本级独立计数 */
  PRESETS: {
    s1: { l1:['chinese', '', '、'],   l2:['chinese', '（', '）'], l3:['arabic', '', '.'],    link:false },
    s2: { l1:['chinese', '', '、'],   l2:['arabic',  '', '.'],    l3:['arabic', '（', '）'],  link:false },
    s3: { l1:['arabic',  '', '.'],    l2:['arabic',  '', ''],     l3:['arabic', '', ''],      link:true  },
    s4: { l1:['chinese', '第', '章'], l2:['arabic',  '', ''],     l3:['arabic', '', ''],      link:true  },
    s5: { l1:['chinese', '第', '章'], l2:['chinese', '', '、'],   l3:['arabic', '', '.'],     link:false },
    s6: { l1:['chinese', '第', '章'], l2:['chinese', '第', '节'], l3:['chinese', '第', '条'], link:false },
    s7: { l1:['arabic',  '第', '章'], l2:['arabic',  '', ''],     l3:['arabic', '', ''],      link:true  },
    s8: { l1:['chinese', '第', '篇'], l2:['chinese', '第', '章'], l3:['chinese', '第', '节'], link:false }
  },

  DEFAULT_LV: {
    1: { style:'chinese', pre:'',   suf:'、', link:false },
    2: { style:'chinese', pre:'（', suf:'）', link:false },
    3: { style:'arabic',  pre:'',   suf:'.',  link:false }
  },

  state: { scope: 'all', levels: {} },
  items: [], counts: {}, levels: [],

  /* ==================== 数字格式 ==================== */
  toChineseNumber: function (n) {
    if (n < 1 || n > 9999) return String(n);
    var d = ['零','一','二','三','四','五','六','七','八','九'];
    var u = ['','十','百','千'];
    var s = String(n), len = s.length, out = '', zero = false;
    for (var i = 0; i < len; i++) {
      var v = parseInt(s.charAt(i), 10);
      if (v === 0) { zero = true; }
      else {
        if (zero) { out += '零'; zero = false; }
        out += d[v] + u[len - 1 - i];
      }
    }
    if (out.indexOf('一十') === 0) out = out.substring(1);   // 十/十五，不是一十
    return out;
  },
  toCircle: function (n) {
    if (n >= 1 && n <= 20) return String.fromCharCode(0x2460 + n - 1);
    return String(n);
  },
  toAlpha: function (n) {
    var out = '';
    while (n > 0) {
      var r = (n - 1) % 26;
      out = String.fromCharCode(65 + r) + out;
      n = Math.floor((n - 1) / 26);
    }
    return out;
  },
  numOf: function (style, n) {
    if (style === 'chinese') return HeadingNumber.toChineseNumber(n);
    if (style === 'circle')  return HeadingNumber.toCircle(n);
    if (style === 'alpha')   return HeadingNumber.toAlpha(n);
    return String(n);
  },

  /* ==================== 旧编号识别（标题版） ==================== */
  _initPrefixRe: function () {
    if (HeadingNumber.HEAD_RE) return;
    HeadingNumber.HEAD_RE = new RegExp(
      '^(?:' +
        '第[\\d一二三四五六七八九十百千万零]{1,3}[章节条点篇部]' +
        '|[(（][\\d一二三四五六七八九十百千万零]{1,3}[)）]' +
        '|[①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳]' +
        '|[0-9]{1,3}(?:[.．][0-9]{1,3})+[.．、）)]?' +
        '|[0-9]{1,3}[.．、）)]' +
        '|[一二三四五六七八九十百千]{1,3}[、.．）)]' +
        '|[A-Za-z][.．、)）]' +
      ')[\\s\\u00a0\\u3000]*'
    );
  },
  headingPrefixLen: function (text) {
    HeadingNumber._initPrefixRe();
    var t = String(text == null ? '' : text);
    if (!t) return 0;
    var lead = 0;
    var m0 = /^[ \t\u00a0\u3000]*/.exec(t);
    if (m0) lead = m0[0].length;
    if (lead >= t.length) return 0;
    var m = HeadingNumber.HEAD_RE.exec(t.substr(lead));
    return (m && m[0].length > 0) ? (lead + m[0].length) : 0;
  },

  /* ==================== 标题级别 / 目录排除 ==================== */
  headingLevelOf: function (para) {
    var lv = 0;
    try { lv = para.OutlineLevel; } catch (e) {}
    if (lv >= 1 && lv <= 9) return lv;
    var name = '';
    try { name = String(para.Style.NameLocal); } catch (e2) { return 0; }
    var m = /^(?:标题|heading)\s*([1-9])$/i.exec(name);
    if (m) return parseInt(m[1], 10);
    if (/^(?:标题|heading)\s*$/i.test(name)) return 1;
    return 0;
  },
  isTocStyle: function (name) {
    return /^(?:目录|toc)\s*\d*$/i.test(String(name == null ? '' : name));
  },
  collectTocRanges: function (doc) {
    var out = [];
    try {
      var tocs = doc.TablesOfContents;
      for (var i = 1; i <= tocs.Count; i++) {
        try {
          var r = tocs.Item(i).Range;
          if (r.End > r.Start) out.push([r.Start, r.End]);
        } catch (e) {}
      }
    } catch (e0) {}
    return out;
  },
  inRanges: function (list, pos) {
    for (var i = 0; i < list.length; i++) if (pos >= list[i][0] && pos <= list[i][1]) return true;
    return false;
  },

  /* ==================== 只读扫描 ==================== */
  scan: function (scope) {
    var doc = Utils.getDoc();
    if (!doc) return { items: [], counts: {}, levels: [] };
    var paras = null;
    try { paras = doc.Paragraphs; } catch (e) { return { items: [], counts: {}, levels: [] }; }
    var total = 0;
    try { total = paras.Count; } catch (e2) {}
    var selRange = null;
    if (scope === 'sel') {
      try {
        var sr = Utils.getSelection().Range;
        if (sr && sr.Text && String(sr.Text).replace(/[\r\a\s]/g, '') !== '') {
          selRange = { start: sr.Start, end: sr.End };
        }
      } catch (e3) {}
    }
    var items = [], counts = {}, levels = [];
    var tocRanges = HeadingNumber.collectTocRanges(doc);
    for (var i = 1; i <= total; i++) {
      var p = null;
      try { p = paras.Item(i); } catch (e4) { continue; }
      if (!p) continue;
      var lv = HeadingNumber.headingLevelOf(p);
      if (!lv) continue;
      var r = null;
      try { r = p.Range; } catch (e5) { continue; }
      var start = -1;
      try { start = r.Start; } catch (e6) { continue; }
      var txt = '';
      try { txt = String(r.Text); } catch (e7) { txt = ''; }
      txt = txt.replace(/[\r\x07]+$/, '');
      if (!txt.replace(/[\x01-\x08\x0b\x0c\x20\u00a0\u3000]/g, '')) continue;
      var styleName = '';
      try { styleName = String(p.Style.NameLocal); } catch (e8) {}
      if (HeadingNumber.isTocStyle(styleName) || HeadingNumber.inRanges(tocRanges, start)) continue;
      var oldLen = HeadingNumber.headingPrefixLen(txt);
      var leadM = /^[ \t\u00a0\u3000]*/.exec(txt);
      var lead = leadM ? leadM[0].length : 0;
      // 整段只有编号没有正文 → 跳过，避免变成"（一）（一）"
      if (!txt.substr(oldLen).replace(/[\x01-\x08\x0b\x0c\x20\u00a0\u3000]/g, '')) continue;
      var auto = false;
      try { auto = !!String(r.ListFormat.ListString || ''); } catch (e9) {}
      var inSel = !selRange || (start >= selRange.start && start < selRange.end);
      items.push({
        start: start, lv: lv, oldLen: oldLen, lead: lead, auto: auto, inSel: inSel,
        txt: txt.substr(oldLen).replace(/^[ \t\u00a0\u3000]+/, ''),
        head: txt.substr(0, HeadingNumber.SNAP),
        headLen: Math.min(HeadingNumber.SNAP, txt.length)
      });
      if (inSel) counts[lv] = (counts[lv] || 0) + 1;
    }
    for (var k = 1; k <= 9; k++) if (counts[k]) levels.push(k);
    HeadingNumber.items = items;
    HeadingNumber.counts = counts;
    HeadingNumber.levels = levels;
    return { items: items, counts: counts, levels: levels };
  },

  /* ==================== 每级配置==================== */
  ensureLevel: function (lv) {
    if (HeadingNumber.state.levels[lv]) return;
    var d = HeadingNumber.DEFAULT_LV[lv] || { style:'arabic', pre:'', suf:'', link:true };
    HeadingNumber.state.levels[lv] = { on:true, style:d.style, pre:d.pre, suf:d.suf, link:d.link, start:1 };
  },
  applyPreset: function (key) {
    var p = HeadingNumber.PRESETS[key];
    if (!p) return;
    function set(lv, a, link) {
      HeadingNumber.ensureLevel(lv);
      var c = HeadingNumber.state.levels[lv];
      c.style = a[0]; c.pre = a[1]; c.suf = a[2]; c.link = link;
    }
    set(1, p.l1, false); set(2, p.l2, p.link); set(3, p.l3, p.link);
  },
  preview: function (lv) {
    HeadingNumber.ensureLevel(lv);
    var c = HeadingNumber.state.levels[lv];
    var nums = (c.link && lv > 1) ? [1, 1] : [1];
    if (lv > 2 && c.link) nums = [1, 1, 1];
    var parts = [];
    for (var i = 0; i < nums.length; i++) parts.push(HeadingNumber.numOf(c.style, nums[i]));
    return c.pre + parts.join(HeadingNumber.SEP) + c.suf;
  },

  /* ==================== 计算每段编号标签 ==================== */
  computeRows: function () {
    var counters = {}, numsOf = {}, rows = [];
    for (var i = 1; i <= 9; i++) {
      counters[i] = HeadingNumber.state.levels[i] ? HeadingNumber.state.levels[i].start : 1;
    }
    var items = HeadingNumber.items;
    for (var k = 0; k < items.length; k++) {
      var it = items[k], lv = it.lv;
      HeadingNumber.ensureLevel(lv);
      var cfg = HeadingNumber.state.levels[lv];
      // 出现更高级标题 → 下级计数归零
      for (var d = lv + 1; d <= 9; d++) {
        counters[d] = HeadingNumber.state.levels[d] ? HeadingNumber.state.levels[d].start : 1;
        numsOf[d] = undefined;
      }
      var nums;
      if (cfg.link && lv > 1) {
        var pn = numsOf[lv - 1];
        if (!pn) pn = [HeadingNumber.state.levels[lv - 1] ? HeadingNumber.state.levels[lv - 1].start : 1];
        nums = pn.concat([counters[lv]]);
      } else {
        nums = [counters[lv]];
      }
      var parts = [];
      for (var q = 0; q < nums.length; q++) parts.push(HeadingNumber.numOf(cfg.style, nums[q]));
      var body = parts.join(HeadingNumber.SEP);
      rows.push({ it: it, lv: lv, on: !!cfg.on, label: cfg.on ? (cfg.pre + body + cfg.suf) : '' });
      numsOf[lv] = nums;
      counters[lv]++;
    }
    return rows;
  },

  /* ==================== 倒序覆盖写入 ==================== */
  apply: function (rows, done) {
    var doc = Utils.getDoc();
    if (!doc) { if (done) done(0, 0, 0); return; }
    var jobs = [];
    for (var i = 0; i < rows.length; i++) {
      if (rows[i].on && rows[i].label && rows[i].it.inSel) jobs.push(rows[i]);
    }
    if (!jobs.length) { if (done) done(0, 0, 0); return; }
    var rev = jobs.slice().reverse();
    var stale = 0, fail = 0;
    UI.freeze(true);
    UI.batch(rev, function (row) {
      var j = row.it;
      // 扫描后文档可能被改过 → 回读段首快照，对不上就跳过
      try {
        var now = String(doc.Range(j.start, j.start + j.headLen).Text);
        if (j.headLen > 0 && now !== j.head) { stale++; return 1; }
      } catch (e0) {}
      try {
        if (j.auto) {
          try { doc.Range(j.start, j.start + 1).ListFormat.RemoveNumbers(); } catch (e1) {}
        }
        var cut = j.oldLen > 0 ? j.oldLen : (j.lead || 0);
        if (cut > 0) doc.Range(j.start, j.start + cut).Text = row.label;
        else doc.Range(j.start, j.start).InsertBefore(row.label);
        return 1;
      } catch (e2) { fail++; return false; }
    }, '插入标题编号', function (ok) {
      UI.freeze(false);
      if (done) done(ok, fail, stale);
    });
  }
};
