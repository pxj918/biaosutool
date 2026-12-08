/* 标书工具箱 - 当前版本（供 ui/update.html 以 script 标签读取，兼容 file:// 与 WPS 旧内核） */
window.BIAOSU_VERSION = {
  version: '8.8.3',
  date: '2026-12-08',
  repo: 'https://github.com/pxj918/biaosutool',
  notes: [
    '修复外部更新程序：移除 WebClient 不存在的 Timeout 属性赋值，改看门狗控制超时',
    '修正误导性的「网络无法访问 GitHub」错误提示，改为显示真实错误原因'
  ]
};
