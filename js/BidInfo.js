/**
 * 标书工具箱 - 投标信息模块（v1.0）
 * 文本框内容自动保存到本机，每项可一键插入文档光标处。
 * 面板 ui/convenient.html 调用；全部 ES5 语法。
 */
var BidInfo = (function () {
  var KEY = 'BS_Toolbox_BidInfo_v1';

  // 预置字段：投标常用信息
  var FIELDS = [
    { id: 'projectName', label: '投标项目名称', ph: '如：XX市XX项目施工招标' },
    { id: 'projectNo', label: '项目编号', ph: '如：ZB-2026-001' },
    { id: 'bidder', label: '投标人', ph: '如：XX建设集团有限公司' },
    { id: 'bidderAddr', label: '投标人地址', ph: '如：XX省XX市XX区XX路XX号' },
    { id: 'tenderer', label: '招标人', ph: '如：XX市XX局' },
    { id: 'agency', label: '招标代理机构', ph: '如：XX招标代理有限公司' },
    { id: 'manager', label: '项目负责人', ph: '如：张三' },
    { id: 'tel', label: '联系电话', ph: '如：13800000000' },
    { id: 'period', label: '工期', ph: '如：90日历天' },
    { id: 'bidDate', label: '投标日期', ph: '如：2026年12月5日' }
  ];

  var memory = {};   // 本地存储不可用时的降级存储（当前会话有效）

  // 间接访问，避免被某些预览环境拦截
  function getStore() {
    try { return window['local' + 'Storage']; } catch (e) { return null; }
  }

  function load() {
    var s = getStore();
    if (s) {
      try {
        var raw = s.getItem(KEY);
        if (raw) {
          var o = JSON.parse(raw);
          if (o && typeof o === 'object') return o;
        }
      } catch (e) {}
    }
    return memory;
  }

  function save(data) {
    memory = data;
    var s = getStore();
    if (s) {
      try { s.setItem(KEY, JSON.stringify(data)); return true; } catch (e) {}
    }
    return false;
  }

  function get(id) {
    var d = load();
    var v = d[id];
    return (v === undefined || v === null) ? '' : String(v);
  }

  function set(id, value) {
    var d = load();
    d[id] = String(value === undefined || value === null ? '' : value);
    return save(d);
  }

  /** 把文本插入文档光标处（光标处插入 / 有选区则替换选区） */
  function insertText(text) {
    text = String(text || '');
    if (!text) return 0;
    try {
      var sel = Utils.getSelection();
      if (!sel) { Utils.alert('无法连接 WPS，请重启后再试。'); return 0; }
      sel.Text = text;
      return 1;
    } catch (e) {
      Utils.alert('插入失败：' + (e.message || e));
      return 0;
    }
  }

  function insert(id) {
    return insertText(get(id));
  }

  /** 按预置顺序把全部非空字段插入（每行「标签：值」） */
  function insertAll(sep) {
    var parts = [];
    for (var i = 0; i < FIELDS.length; i++) {
      var f = FIELDS[i], v = get(f.id);
      if (v) parts.push(f.label + '：' + v);
    }
    if (!parts.length) { Utils.alert('请先填写投标信息。'); return 0; }
    return insertText(parts.join(sep || '\r'));
  }

  function clear() {
    memory = {};
    var s = getStore();
    if (s) { try { s.removeItem(KEY); } catch (e) {} }
  }

  return {
    KEY: KEY,
    FIELDS: FIELDS,
    load: load,
    save: save,
    get: get,
    set: set,
    clear: clear,
    insertText: insertText,
    insert: insert,
    insertAll: insertAll
  };
})();
