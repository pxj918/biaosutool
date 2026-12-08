/* 标书工具箱 - 当前版本（供 ui/update.html 以 script 标签读取，兼容 file:// 与 WPS 旧内核） */
window.BIAOSU_VERSION = {
  version: '8.8.4',
  date: '2026-12-08',
  repo: 'https://github.com/pxj918/biaosutool',
  notes: [
    '修复外部更新器：改用 HttpWebRequest 分块下载，彻底解决事件绑定与 0 字节下载问题',
    '进度条按已下载字节实时刷新，超时由真实 Timeout 属性控制'
  ]
};
