/**
 * 标书工具箱 - 格式与内容清理模块（v2.2）
 * 面板 ui/clean.html 调用；全部 ES5 语法。
 */
var CleanProcess = {

  getRange: function (scope) {
    return (scope === 'sel') ? Utils.getSelection().Range : Utils.getDoc().Content;
  },

  unify: function (scope) {
    var rng = CleanProcess.getRange(scope);
    try { rng.Font.Reset(); return 1; } catch (e) { return 0; }
  },

  /** 删除空白内容。keys: 1空格/2空段/3段首空格/4空白页 */
  blank: function (opts) {
    var keys = opts.keys || [];
    var rng = CleanProcess.getRange(opts.scope);
    var scoped = (opts.scope === 'sel');   // 选区模式严格限定在选中范围内，禁止越过选区改全文
    var n = 0;
    if (keys.indexOf('1') >= 0) {
      Utils.findReplace(rng, '  ', ' ', false, scoped);
      Utils.findReplace(rng, ' ', '', false, scoped);
      Utils.findReplace(rng, '\u3000', '', false, scoped);
      n++;
    }
    if (keys.indexOf('2') >= 0) {
      var ps = rng.Paragraphs;
      var arr = [];
      for (var i = 1; i <= ps.Count; i++) {
        try { if (Utils.isBlankParagraph(ps.Item(i))) arr.push(ps.Item(i)); } catch (e) {}
      }
      UI.batch(arr, function (p) { try { p.Range.Delete(); return 1; } catch (e) { return false; } }, '清除空段');
      n += arr.length;
    }
    if (keys.indexOf('3') >= 0) { Utils.findReplace(rng, '^ ', '', false, scoped); n++; }
    if (keys.indexOf('4') >= 0) { Utils.findReplace(rng, '^m^p^m', '^m', false, scoped); n++; }
    return n;
  },

  /** 删除分隔符。keys: 1分页/2分栏/3换行/4分节符 */
  breaks: function (opts) {
    var keys = opts.keys || [];
    var rng = CleanProcess.getRange(opts.scope);
    var scoped = (opts.scope === 'sel');
    var map = {1:'^m', 2:'^n', 3:'^l', 4:'^b'};
    var n = 0;
    for (var i = 0; i < keys.length; i++) {
      if (map[keys[i]]) { Utils.findReplace(rng, map[keys[i]], '', false, scoped); n++; }
    }
    return n;
  },

  /** 删除文字格式。keys: 1加粗/2斜体/3下划线/4删除线/5上下标/6颜色/7超链接/8批注/9文字效果 */
  fontFormat: function (opts) {
    var keys = opts.keys || [];
    var rng = CleanProcess.getRange(opts.scope);
    var f = rng.Font;
    var n = 0;
    try { if (keys.indexOf('1') >= 0) { f.Bold = 0; n++; } } catch (e) {}
    try { if (keys.indexOf('2') >= 0) { f.Italic = 0; n++; } } catch (e) {}
    try { if (keys.indexOf('3') >= 0) { f.Underline = 0; n++; } } catch (e) {}
    try { if (keys.indexOf('4') >= 0) { f.StrikeThrough = false; n++; } } catch (e) {}
    try { if (keys.indexOf('5') >= 0) { f.Superscript = false; f.Subscript = false; n++; } } catch (e) {}
    try { if (keys.indexOf('6') >= 0) { f.Color = 0; n++; } } catch (e) {}
    try { if (keys.indexOf('9') >= 0) { f.TextShadow = false; n++; } } catch (e) {}
    if (keys.indexOf('7') >= 0) {
      try {
        var hs = Utils.getDoc().Hyperlinks;
        for (var i = hs.Count; i >= 1; i--) { try { hs.Item(i).Delete(); } catch (e) {} }
        n++;
      } catch (e) {}
    }
    if (keys.indexOf('8') >= 0) {
      try {
        var cs = Utils.getDoc().Comments;
        for (var i = cs.Count; i >= 1; i--) { try { cs.Item(i).Delete(); } catch (e) {} }
        n++;
      } catch (e) {}
    }
    return n;
  },

  /** 删除对象。keys: 1形状/2图片/3附件/4SmartArt */
  objects: function (opts) {
    var keys = opts.keys || [];
    var d = Utils.getDoc();
    var n = 0;
    if (keys.indexOf('1') >= 0 || keys.indexOf('4') >= 0) {
      var shapes = d.Shapes;
      for (var i = shapes.Count; i >= 1; i--) {
        try {
          var sh = shapes.Item(i);
          var isSmart = false;
          try { isSmart = !!(sh.SmartArt); } catch (e) {}
          if (keys.indexOf('4') >= 0 && !isSmart) continue;
          sh.Delete(); n++;
        } catch (e) {}
      }
    }
    if (keys.indexOf('2') >= 0) {
      var ins = d.InlineShapes;
      for (var i = ins.Count; i >= 1; i--) { try { ins.Item(i).Delete(); n++; } catch (e) {} }
    }
    if (keys.indexOf('3') >= 0) {
      try {
        var atts = d.AttachedTemplate; // JSA 对附件支持有限
      } catch (e) {}
    }
    return n;
  },

  /** 删除多余样式（隐藏版：将未使用样式设为隐藏） */
  removeUnusedStyles: function () {
    var d = Utils.getDoc();
    var n = 0;
    try {
      var styles = d.Styles;
      for (var i = styles.Count; i >= 1; i--) {
        try {
          var st = styles.Item(i);
          // BuiltIn 样式不处理，仅尝试隐藏自定义未使用样式
          if (st.BuiltIn) continue;
          if (st.Usage === 0) { try { st.Visibility = false; n++; } catch (e) {} }
        } catch (e) {}
      }
    } catch (e) {}
    if (n === 0) {
      Utils.alert('当前 WPS 版本未开放样式遍历/隐藏接口，或文档无多余自定义样式。\n可改用 WPS 菜单「开始 → 样式窗格 → 管理样式 → 删除未使用样式」。');
    }
    return n;
  },

  punctuation: function () {
    var map = [
      [',', '，'], ['.', '。'], [';', '；'], [':', '：'],
      ['?', '？'], ['!', '！'], ['(', '（'], [')', '）'],
      ['[', '【'], [']', '】']
    ];
    var rng = Utils.getDoc().Content;
    var n = 0;
    for (var i = 0; i < map.length; i++) {
      if (Utils.findReplace(rng, map[i][0], map[i][1], false)) n++;
    }
    return n;
  }
};
