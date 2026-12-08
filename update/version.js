/* 标书工具箱 - 当前版本（供 ui/update.html 以 script 标签读取，兼容 file:// 与 WPS 旧内核） */
window.BIAOSU_VERSION = {
  version: '8.8',
  date: '2026-12-08',
  repo: 'https://github.com/pxj918/biaosutool',
  notes: [
    '修复下载失败：改用 GitHub 文本通道，不再依赖二进制整包下载',
    '更新包预分片存入仓库，逐片读取更稳定',
    '失败时显示各下载通道的具体原因'
  ]
};
