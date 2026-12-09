/**
 * 标书工具箱 - 删除多余样式（对标标书宏「删除多余样式」）
 * ============================================================
 * 从其他标书复制内容过来后，文档里会积累大量没用到的样式。本模块提供两版：
 *   隐藏版：把未使用的样式设为隐藏（不写进文档内容），保存后再打开样式仍在；
 *   删除版：把未使用的样式从样式表里彻底删除（不可撤销，先提示备份）。
 *
 * 重要：WPS / Word 的「内置样式（Built-in）」无法删除，只能隐藏。
 * 因此统计与处理都区分：
 *   - 自定义未使用样式 → 真正 Delete；
 *   - 内置未使用样式 → 仅隐藏（Visible=false），并明确提示用户。
 * 删除后会重新统计并返回「删除后」的真实数字，避免出现「删完刷新数字没变」。
 *
 * 判定口径与标书宏一致（见 xh_clearNumbers.js 的 collectHeadingStyleNames）：
 *   doc.Styles / ss.Item(i) / st.NameLocal / st.Type / st.InUse
 * 在此之上加两道保险：
 *   ① 全文段落实际用到的样式名（含表格内）也算在用 —— 防止 InUse 在 WPS 下失灵误删；
 *   ② 正文 / 标题 / 目录 / 页眉页脚等核心样式永远保留。
 *
 * 环境：ES5（var / function，无 class / let / const / 箭头函数 / 模板串）。
 */
var StyleProcess = {

  /** 核心样式：无论如何都保留，绝不隐藏、绝不删除 */
  CORE: [
    /^(正文|Normal|正文文本|Body Text|默认段落字体|Default Paragraph Font)$/i,
    /^(标题|Heading)\s*[1-9]$/i,
    /^(目录|TOC)\s*[1-9]$/i,
    /^(目录标题|TOC Heading|目录标题1)$/i,
    /^(页眉|页脚|Header|Footer)$/i,
    /^(表格正常|Table Normal|列表段落|List Paragraph)$/i,
    /^(批注文字|Annotation Text|脚注文字|Footnote Text|尾注文字|Endnote Text)$/i
  ],

  /** 读样式名：兼容 NameLocal 是属性或方法、值为字符串或对象 */
  _name: function (st) {
    var n = '';
    try {
      if (typeof st === 'string') return st;
    } catch (e0) {}
    try {
      var v = st.NameLocal;
      if (typeof v === 'function') v = v.call(st);
      if (v) n = String(v);
    } catch (e1) {}
    if (!n) {
      try {
        var v2 = st.Name;
        if (typeof v2 === 'function') v2 = v2.call(st);
        if (v2) n = String(v2);
      } catch (e2) {}
    }
    return n || '';
  },

  /** 是否核心样式 */
  _isCore: function (name) {
    for (var i = 0; i < StyleProcess.CORE.length; i++) {
      if (StyleProcess.CORE[i].test(name)) return true;
    }
    return false;
  },

  /** 读样式的 InUse：读不到就当在用（保守，宁可不删） */
  _inUse: function (st) {
    try { return !!st.InUse; } catch (e) { return true; }
  },

  /** 读样式是否内置：内置样式无法删除，只能隐藏；读不到按自定义处理（有验证兜底） */
  _builtIn: function (st) {
    try {
      var v = st.BuiltIn;
      if (typeof v === 'function') v = v.call(st);
      return !!v;
    } catch (e) { return false; }
  },

  /**
   * 读样式是否显示：WPS 不同版本可能用 Visible(布尔) / Visibility(-1,0) / Hidden。
   * 三种都试，读到任何一种能解释的值就用它；都读不到才保守当成「显示」。
   */
  _visible: function (st) {
    var v;
    try {
      v = st.Visible;
      if (typeof v === 'boolean') return v;
      if (typeof v === 'number') return v !== 0;
    } catch (e0) {}
    try {
      v = st.Visibility;
      if (typeof v === 'boolean') return v;
      if (typeof v === 'number') return v !== 0;
    } catch (e1) {}
    try {
      v = st.Hidden;
      if (typeof v === 'boolean') return !v;
      if (typeof v === 'number') return v === 0;
    } catch (e2) {}
    return true;
  },

  /**
   * 设置样式显示/隐藏：多通道逐一尝试，每次写完立刻读回验证。
   * ★ 关键：WPS 加载项下「赋值不报错但不生效」和 Delete 是同一类坑，
   *   绝不能把「没抛异常」当成成功，必须读回确认真的变了才算数。
   */
  _setVisible: function (st, show) {
    var num = show ? -1 : 0;
    var tries = [
      function () { st.Visible = show; },
      function () { st.Visible = num; },
      function () { st.Visibility = num; },
      function () { st.Visibility = show; },
      function () { st.Hidden = !show; }
    ];
    for (var i = 0; i < tries.length; i++) {
      try {
        tries[i]();
        if (StyleProcess._visible(st) === show) return true;
      } catch (e) {}
    }
    return false;
  },

  /** 诊断：把样式对象的相关属性实际取值拼成一行，供 WPS 环境排查用 */
  _probe: function (st) {
    var names = ['Visible', 'Visibility', 'Hidden', 'BuiltIn', 'InUse', 'NameLocal'];
    var out = [];
    for (var i = 0; i < names.length; i++) {
      var k = names[i];
      try {
        var v = st[k];
        var t = typeof v;
        out.push(k + '=' + t + ':' + (t === 'object' ? '[obj]' : String(v)));
      } catch (e) { out.push(k + '=ERR'); }
    }
    return out.join(' ');
  },

  /**
   * 扫描全文实际用到的样式名：段落样式 + 表格内段落。
   * 用 InUse 扫一遍样式表作补充（某些 WPS 版本段落 Style 读不全）。
   */
  _usedNames: function (doc) {
    var used = {};
    var ps = null, cnt = 0;
    try { ps = doc.Content.Paragraphs; cnt = ps.Count; } catch (e0) {}
    for (var i = 1; i <= cnt; i++) {
      var p = null;
      try { p = Utils.item(ps, i); } catch (e1) { continue; }
      if (!p) continue;
      try {
        var n = StyleProcess._name(p.Style);
        if (n) used[n] = 1;
      } catch (e2) {}
    }
    return used;
  },

  /**
   * 当前样式「名字 → 样式对象」映射：用于验证删除是否真的生效。
   * 关键：WPS JSA 下 Style.Delete() 经常「不抛异常但也不删除」，所以绝不能
   * 用「Delete 没报错」当成功，必须用删除后重新扫描的样式表为准。
   * 按数字索引反向扫一遍即可，避免 Styles.Item(名字) 在 WPS 下取不到对象。
   */
  _styleNames: function (doc) {
    var m = {};
    try {
      var ss = doc.Styles;
      var cnt = Number(ss.Count) || 0;
      for (var i = cnt; i >= 1; i--) {
        try {
          var st = Utils.item(ss, i);
          var n = StyleProcess._name(st);
          if (n) m[n] = st;
        } catch (e) {}
      }
    } catch (e) {}
    return m;
  },

  /**
   * 尝试删除单个样式对象：只负责调用 Delete，并如实回报「有没有抛异常」。
   * ★ 关键教训（用户实测截图：尝试 833 / 成功 0）：
   *   WPS JSA 下 Style.Delete() 会「静默失败」——调用不抛异常，但样式根本没删掉。
   *   所以这里绝不能声称「没报错 = 删成功」。是否真的删掉，一律由
   *   deleteUnused 在删除后重新扫描样式表、按名字是否还在来判定。
   * 关键点（对标 WPS 官方社区实测代码 forum.wps.cn/topic/89794）：
   *   ① 传「从 Styles.Item(数字索引) 取出的样式对象」，WPS 下 Item(名字) 可能取不到；
   *   ② 直接 st.Delete()，不加 typeof === 'function' 守卫——COM 方法 typeof
   *      未必是 'function'，守卫会让删除全部跳过。
   * 返回 { threw, err, name }
   */
  _removeStyle: function (st) {
    if (!st) return { threw: true, err: '样式对象为空', name: '' };
    var name = StyleProcess._name(st);
    var errMsg = '';
    try {
      st.Delete(); // 直接调用，不判断 typeof；成功与否由后续重扫判定
    } catch (eD) {
      try { errMsg = String((eD && (eD.message || eD.description)) || eD); } catch (eM) { errMsg = 'Delete 抛异常'; }
    }
    return { threw: !!errMsg, err: errMsg, name: name };
  },

  /**
   * 统计当前文档样式。
   * 返回 {total, unused, deletable, hidden, items, unusedItems, deletableItems, err}
   *   total     —— 样式总数
   *   unused    —— 未使用样式数（含内置）
   *   deletable —— 其中可彻底删除的自定义样式数
   *   hidden    —— 未使用且已隐藏的样式数
   * items 每项 {name, st, core, builtIn, inUse, used, visible, spare, deletable}
   */
  stats: function () {
    var doc = null;
    try { doc = Utils.getDoc(); } catch (eD) {}
    if (!doc) return { total: 0, unused: 0, deletable: 0, hidden: 0, items: [], unusedItems: [], deletableItems: [], err: '未打开文档' };
    var ss = null, cnt = 0;
    try { ss = doc.Styles; cnt = ss.Count; } catch (eS) {
      return { total: 0, unused: 0, deletable: 0, hidden: 0, items: [], unusedItems: [], deletableItems: [], err: '读取样式表失败' };
    }
    var used = StyleProcess._usedNames(doc);
    var items = [], unusedItems = [], deletableItems = [], hidden = 0, pending = 0;
    for (var i = 1; i <= cnt; i++) {
      var st = null;
      try { st = Utils.item(ss, i); } catch (eI) { continue; }
      if (!st) continue;
      var name = StyleProcess._name(st);
      if (!name) continue;
      var core = StyleProcess._isCore(name);
      var inUse = StyleProcess._inUse(st);
      var inDoc = !!used[name];
      var builtIn = StyleProcess._builtIn(st);
      var visible = StyleProcess._visible(st);
      // 核心 / 在用 / 全文出现的样式 → 保留；其余视为多余
      var spare = !core && !inUse && !inDoc;
      var rec = {
        name: name, st: st, core: core, builtIn: builtIn, inUse: inUse, used: inDoc,
        visible: visible, spare: spare, deletable: spare && !builtIn
      };
      items.push(rec);
      if (spare) {
        unusedItems.push(rec);
        if (visible) pending++; else hidden++;
        if (rec.deletable) deletableItems.push(rec);
      }
    }
    return {
      total: items.length, unused: unusedItems.length, deletable: deletableItems.length,
      hidden: hidden, pending: pending, items: items, unusedItems: unusedItems,
      deletableItems: deletableItems, err: ''
    };
  },

  /** 供面板显示的统计文字 */
  statsText: function () {
    var s = StyleProcess.stats();
    if (s.err) return s.err + '，请先打开文档。';
    var t = '当前文档共 ' + s.total + ' 个样式，未使用 ' + s.unused + ' 个';
    if (s.hidden > 0) t += '（其中已隐藏 ' + s.hidden + ' 个）';
    t += '。';
    // pending = 未使用且仍显示的样式：处理后应降为 0，是判断清理完成的关键数字
    t += ' 仍需处理 ' + s.pending + ' 个。';
    if (s.pending === 0 && s.unused > 0) {
      t += '多余样式已全部清理（WPS 不允许彻底删除的已隐藏，样式面板不再显示）。';
    } else if (s.unused > 0) {
      t += '点下方删除按钮清理；删不掉的会自动隐藏。';
    }
    return t;
  },

  /**
   * 隐藏版：把多余样式设为隐藏（样式仍在文档里，保存后重新打开还存在）。
   * 返回删除/隐藏后重新统计的 {total, unused, deletable, hidden, fail, err}
   */
  hideUnused: function () {
    var s = StyleProcess.stats();
    if (s.err) return { total: 0, unused: 0, deletable: 0, hidden: 0, fail: 0, err: s.err };
    var hidden = 0, fail = 0;
    for (var i = 0; i < s.unusedItems.length; i++) {
      var st = s.unusedItems[i].st;
      // 已经是隐藏状态就不重复计数
      if (!StyleProcess._visible(st)) { hidden++; continue; }
      if (StyleProcess._setVisible(st, false)) hidden++; else fail++;
    }
    var after = StyleProcess.stats();
    return {
      total: after.total, unused: after.unused, deletable: after.deletable,
      hidden: hidden, fail: fail, err: ''
    };
  },

  /**
   * 删除版：把所有「非核心的未使用样式」尽量从样式表彻底删除（不可撤销）。
   *
   * ★ 为什么重写（用户实测截图：尝试 833 / 成功 0 / 剩余 1005）：
   *   WPS 加载项环境下 Style.Delete() 经常「静默失败」——调用不抛异常，
   *   但样式根本没删掉；且 BuiltIn 属性在 WPS 下常读不到，导致大量内置样式
   *   被误判为「可删自定义样式」。旧版把「Delete 没报错」当成成功，
   *   于是出现「成功删除 0 个却仍显示尝试 833」的假象。
   *
   * 新版三原则：
   *   ① 一律按数字索引反向遍历、现取对象现删（不用 Item(名字)）；
   *   ② 删除后重新扫描样式表，用「名字是否还在」作为删除成功的唯一依据；
   *   ③ 凡是删不掉的（内置 / 受保护 / 静默失败），一律改为隐藏，
   *      让样式从样式面板消失，用户能看到真实效果，统计也如实反映。
   *
   * 返回 {total, unused, deletable, tried, deleted, hidden, hideFailed, fail, errors, err}
   *   tried      尝试调用 Delete 的个数
   *   deleted    重新扫描确认「真删掉」的个数（可信）
   *   hidden     删不掉但成功隐藏的个数
   *   hideFailed 既删不掉也藏不了的个数
   */
  deleteUnused: function () {
    var doc = null;
    try { doc = Utils.getDoc(); } catch (eD) {}
    var s = StyleProcess.stats();
    if (s.err) return { total: 0, unused: 0, deletable: 0, tried: 0, deleted: 0, hidden: 0, hideFailed: 0, fail: 0, errors: [], err: s.err };

    var ss = null;
    try { ss = doc.Styles; } catch (eS) {}
    if (!ss) return { total: 0, unused: 0, deletable: 0, tried: 0, deleted: 0, hidden: 0, hideFailed: 0, fail: 0, errors: [], err: '无法取得样式表' };

    // 待处理 = 所有「非核心的未使用样式」。不再区分内置/自定义：
    // 能否删除以删除后的真实扫描为准，BuiltIn 在 WPS 下不可靠。
    var targetNames = {};
    for (var q = 0; q < s.unusedItems.length; q++) {
      var it = s.unusedItems[q];
      if (it.core || !it.name) continue;
      targetNames[it.name] = 1;
    }

    var cnt = 0;
    try { cnt = Number(ss.Count) || 0; } catch (eC) {}
    var tried = 0, errors = [];

    // ① 按数字索引从后往前尝试删除。每轮现取对象，删掉一个前面索引会左移，
    //    从后往前可避免错位；即便 Delete 静默失败也不影响后续遍历。
    for (var i = cnt; i >= 1; i--) {
      var st = null;
      try { st = Utils.item(ss, i); } catch (eI) { continue; }
      if (!st) continue;
      var name = StyleProcess._name(st);
      if (!name || !targetNames[name]) continue;
      tried++;
      var r = StyleProcess._removeStyle(st);
      if (r.threw && errors.length < 8) errors.push(r.err);
    }

    // ② 删除后重新扫描：以「名字是否还在样式表里」为删除成功的唯一依据
    var afterMap = StyleProcess._styleNames(doc);
    var deleted = 0, hidden = 0, hideFailed = 0, diag = '';
    for (var t = 0; t < s.unusedItems.length; t++) {
      var item = s.unusedItems[t];
      if (item.core || !item.name) continue;
      if (!afterMap[item.name]) { deleted++; continue; }   // 真的不在了 → 删除成功
      // 还在 → 删不掉（内置/受保护/静默失败）→ 退回隐藏，让用户看到效果
      var st2 = afterMap[item.name];
      if (!StyleProcess._visible(st2)) { hidden++; continue; }  // 本就隐藏
      if (StyleProcess._setVisible(st2, false)) hidden++;
      else {
        hideFailed++;
        if (!diag) diag = StyleProcess._probe(st2);  // 采集一个失败样本供排查
      }
    }

    // ③ 重新统计：删除+隐藏后的真实数字
    var after = StyleProcess.stats();
    return {
      total: after.total, unused: after.unused, deletable: after.deletable,
      tried: tried, deleted: deleted, hidden: hidden, hideFailed: hideFailed,
      fail: hideFailed, errors: errors, diag: diag, err: ''
    };
  },

  /** 恢复显示所有样式（隐藏版的反向操作） */
  showAll: function () {
    var doc = null;
    try { doc = Utils.getDoc(); } catch (eD) {}
    if (!doc) return 0;
    var ss = null, cnt = 0;
    try { ss = doc.Styles; cnt = ss.Count; } catch (eS) { return 0; }
    var n = 0;
    for (var i = 1; i <= cnt; i++) {
      var st = null;
      try { st = Utils.item(ss, i); } catch (eI) { continue; }
      if (!st || StyleProcess._visible(st)) continue;
      if (StyleProcess._setVisible(st, true)) n++;
    }
    // 恢复显示后同步刷新统计文字
    try {
      var el = document.getElementById('style-stat-info');
      if (el) el.textContent = StyleProcess.statsText();
    } catch (eUI) {}
    return n;
  }
};
