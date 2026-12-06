/**
 * 标书工具箱 - 中小企业声明函模块
 * 依据《中小企业划型标准规定》（工信部联企业〔2011〕300号）自动判定企业类型，
 * 按标准模板生成声明函条目并插入文档光标处（填充内容带下划线）。全部 ES5。
 */
var Declaration = {

  /* 划型标准：u=中小微上限(或) m=中型门槛(且) s=小型门槛(且)，单位 人/万元 */
  INDUSTRIES: [
    { n: '农、林、牧、渔业', u: { rev: 20000 }, m: { rev: 500 }, s: { rev: 50 } },
    { n: '工业', u: { emp: 1000, rev: 40000 }, m: { emp: 300, rev: 2000 }, s: { emp: 20, rev: 300 } },
    { n: '建筑业', u: { rev: 80000, ast: 80000 }, m: { rev: 6000, ast: 5000 }, s: { rev: 300, ast: 300 } },
    { n: '批发业', u: { emp: 200, rev: 40000 }, m: { emp: 20, rev: 5000 }, s: { emp: 5, rev: 1000 } },
    { n: '零售业', u: { emp: 300, rev: 20000 }, m: { emp: 50, rev: 500 }, s: { emp: 10, rev: 100 } },
    { n: '交通运输业', u: { emp: 1000, rev: 30000 }, m: { emp: 300, rev: 3000 }, s: { emp: 20, rev: 200 } },
    { n: '仓储业', u: { emp: 200, rev: 30000 }, m: { emp: 100, rev: 1000 }, s: { emp: 20, rev: 100 } },
    { n: '邮政业', u: { emp: 1000, rev: 30000 }, m: { emp: 300, rev: 2000 }, s: { emp: 20, rev: 100 } },
    { n: '住宿业', u: { emp: 300, rev: 10000 }, m: { emp: 100, rev: 2000 }, s: { emp: 10, rev: 100 } },
    { n: '餐饮业', u: { emp: 300, rev: 10000 }, m: { emp: 100, rev: 2000 }, s: { emp: 10, rev: 100 } },
    { n: '信息传输业', u: { emp: 2000, rev: 100000 }, m: { emp: 100, rev: 1000 }, s: { emp: 10, rev: 100 } },
    { n: '软件和信息技术服务业', u: { emp: 300, rev: 10000 }, m: { emp: 100, rev: 1000 }, s: { emp: 10, rev: 50 } },
    { n: '房地产开发经营', u: { rev: 200000, ast: 10000 }, m: { rev: 1000, ast: 5000 }, s: { rev: 100, ast: 2000 } },
    { n: '物业管理', u: { emp: 1000, rev: 5000 }, m: { emp: 300, rev: 1000 }, s: { emp: 100, rev: 500 } },
    { n: '租赁和商务服务业', u: { emp: 300, ast: 120000 }, m: { emp: 100, ast: 8000 }, s: { emp: 10, ast: 100 } },
    { n: '其他未列明行业', u: { emp: 300 }, m: { emp: 100 }, s: { emp: 10 } }
  ],

  _num: function (s) {
    var v = parseFloat(String(s === undefined || s === null ? '' : s).replace(/[,，\s]/g, ''));
    return isNaN(v) ? null : v;
  },

  /** 判定企业类型：返回 {level, over} level∈中型/小型/微型/非中小微 */
  classify: function (indIdx, item) {
    var ind = Declaration.INDUSTRIES[indIdx];
    if (!ind) return { level: '', over: false };
    var keys = ['emp', 'rev', 'ast'];
    var vals = { emp: Declaration._num(item.emp), rev: Declaration._num(item.rev), ast: Declaration._num(item.ast) };
    // 中小微上限：任一指标超过上限 → 非中小企业
    for (var k = 0; k < keys.length; k++) {
      var key = keys[k];
      if (ind.u[key] !== undefined && vals[key] !== null && vals[key] > ind.u[key]) {
        return { level: '非中小企业', over: true };
      }
    }
    // 中型：所有规定的门槛指标都 >= 中型门槛
    function allGE(tbl) {
      var checked = 0;
      for (var k2 = 0; k2 < keys.length; k2++) {
        var kk = keys[k2];
        if (tbl[kk] === undefined) continue;         // 该行业不用此指标
        if (vals[kk] === null) return false;          // 缺值无法判定
        if (vals[kk] < tbl[kk]) return false;
        checked++;
      }
      return checked > 0;
    }
    if (allGE(ind.m)) return { level: '中型企业', over: false };
    if (allGE(ind.s)) return { level: '小型企业', over: false };
    return { level: '微型企业', over: false };
  },

  /** 生成条目片段数组：每行 = [{t,u}]，u=是否下划线 */
  buildLines: function (items, mode) {
    var cfg = (mode === 'service')
      ? { corpLabel: '承建（承接）企业', indSuffix: '' }
      : { corpLabel: '制造商', indSuffix: '行业' };
    var lines = [];
    for (var i = 0; i < items.length; i++) {
      var it = items[i];
      var ind = Declaration.INDUSTRIES[it.ind] || null;
      var level = ind ? Declaration.classify(it.ind, it).level : '';
      var v = function (k) { var t = String(it[k] === undefined ? '' : it[k]).trim(); return t === '' ? '____' : t; };
      var plain = function (t) { return { t: t, u: false }; };
      var fill = function (t) { return { t: '  ' + t + '  ', u: true }; };
      lines.push([
        plain((i + 1) + '.'),
        fill(String(it.name || '').trim()),
        plain('，属于'),
        fill(ind ? ind.n : ''),
        plain(cfg.indSuffix + '；' + cfg.corpLabel + '为'),
        fill(String(it.corp || '').trim()),
        plain('，从业人员'),
        fill(v('emp')),
        plain('人，营业收入为'),
        fill(v('rev')),
        plain('万元，资产总额为'),
        fill(v('ast')),
        plain('万元，属于'),
        fill(level),
        plain('；')
      ]);
    }
    return lines;
  },

  /** 预览纯文本 */
  previewText: function (items, mode) {
    var lines = Declaration.buildLines(items, mode);
    var out = [];
    for (var i = 0; i < lines.length; i++) {
      var s = '';
      for (var j = 0; j < lines[i].length; j++) s += lines[i][j].t;
      out.push(s);
    }
    return out.join('\n');
  },

  /** 插入文档：逐片段打字，填充内容加下划线，包在 UndoRecord 内 */
  insert: function (items, mode) {
    if (!items || !items.length) { Utils.alert('请先填写至少一个标的/货物。'); return 0; }
    var app = Utils.getApplication();
    var doc = Utils.getDoc();
    if (!doc) { Utils.alert('请先打开一个文档。'); return 0; }
    try { app.Activate(); } catch (e) {}
    try { doc.Activate(); } catch (e2) {}
    var sel = Utils.getSelection();
    if (!sel) { Utils.alert('无法获取光标位置。'); return 0; }
    var lines = Declaration.buildLines(items, mode);
    var rec = null;
    try { rec = app.UndoRecord(); rec.StartCustomRecord('中小企业声明函'); } catch (e3) {}
    var ok = 0;
    try {
      for (var i = 0; i < lines.length; i++) {
        var segs = lines[i];
        for (var j = 0; j < segs.length; j++) {
          try { sel.Font.Underline = segs[j].u ? 1 : 0; } catch (e4) {}
          try { sel.TypeText(segs[j].t); } catch (e5) {}
        }
        if (i < lines.length - 1) { try { sel.TypeParagraph(); } catch (e6) {} }
        ok++;
      }
      try { sel.Font.Underline = 0; } catch (e7) {}
    } finally {
      try { if (rec) rec.EndCustomRecord(); } catch (e8) {}
    }
    return ok;
  }
};
