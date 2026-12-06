/**
 * 标书工具箱 - 面板错误可见条
 * 纯 ES5、零依赖：任何脚本异常都在页面底部显示红条，避免「白屏但不知道哪里错」。
 * 所有面板在 <head> 中引入本文件即可。
 */
(function () {
  function show(msg) {
    var el = document.getElementById('errBar');
    if (!el) {
      el = document.createElement('div');
      el.id = 'errBar';
      el.style.cssText = 'position:fixed;left:0;right:0;bottom:0;z-index:9999;' +
        'background:#fdecea;color:#b03030;border-top:1px solid #f0b9b5;' +
        'padding:7px 10px;font:12px/1.5 "Microsoft YaHei",sans-serif;word-break:break-all';
      if (document.body) { document.body.appendChild(el); }
      else {
        document.addEventListener('DOMContentLoaded', function () {
          try { document.body.appendChild(el); } catch (e) {}
        });
      }
    }
    el.style.display = 'block';
    el.innerHTML = '加载项脚本出错：' + String(msg) + '（可截图反馈；关闭 WPS 重开可重新加载）';
  }
  window.onerror = function (m, u, l) {
    try { show(String(m) + ' · 第 ' + l + ' 行'); } catch (e) {}
    return true;
  };
})();
