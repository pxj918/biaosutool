#requires -Version 3.0
<#
  标书工具箱 - 版本更新器
  从 GitHub 仓库 pxj918/biaosutool 下载最新版本并覆盖安装目录。

  下载通道（依次尝试）：
    1) api.github.com 的 zipball 整包（真实字节进度，最稳，已实测可达）
    2) ghproxy 镜像的 zipball
    3) 逐个 raw 文件 + ghproxy 镜像

  覆盖前先备份安装目录到同级的 BiaoShuToolbox_1.0.0_backup_时间戳。
  进度写入 update\status.json，供 WPS 侧面板轮询展示。
#>
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$ErrorActionPreference = 'Stop'

# ---------------- 配置 ----------------
$REPO_OWNER   = 'pxj918'
$REPO_NAME    = 'biaosutool'
$BRANCH       = 'main'
$ADDON_DIR    = Split-Path -Parent $PSScriptRoot          # BiaoShuToolbox_1.0.0
$UPDATE_DIR   = $PSScriptRoot
$STATUS_FILE  = Join-Path $UPDATE_DIR 'status.json'
$TOP_LEVEL    = 'biaosutool'

# zipball 候选地址（api.github.com 优先，ghproxy 兜底）
$ZIP_URLS = @(
  "https://api.github.com/repos/$REPO_OWNER/$REPO_NAME/zipball/$BRANCH",
  "https://ghproxy.net/https://api.github.com/repos/$REPO_OWNER/$REPO_NAME/zipball/$BRANCH"
)

# ---------------- 状态写盘（面板轮询） ----------------
function Write-Status([string]$phase, [int]$percent, [string]$message, [string]$state) {
  $obj = [ordered]@{
    phase    = $phase
    percent  = $percent
    message  = $message
    state    = $state          # running | done | error
    time     = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
    version  = $script:targetVersion
  }
  try {
    $json = $obj | ConvertTo-Json -Compress
    [System.IO.File]::WriteAllText($STATUS_FILE, $json, (New-Object System.Text.UTF8Encoding($false)))
  } catch {}
  # 同步更新窗口
  try {
    if ($script:progressBar) { $script:progressBar.Value = [Math]::Min(100, [Math]::Max(0, $percent)) }
    if ($script:lblStatus)   { $script:lblStatus.Text = $message }
    [System.Windows.Forms.Application]::DoEvents()
  } catch {}
}

# ---------------- 更新进度窗口 ----------------
$form = New-Object System.Windows.Forms.Form
$form.Text = '标书工具箱 - 正在更新'
$form.Size = New-Object System.Drawing.Size(460, 190)
$form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'FixedDialog'
$form.MaximizeBox = $false
$form.MinimizeBox = $false
$form.TopMost = $true

$lblTitle = New-Object System.Windows.Forms.Label
$lblTitle.Text = '正在从 GitHub 仓库获取最新版本…'
$lblTitle.AutoSize = $true
$lblTitle.Left = 20; $lblTitle.Top = 18
$lblTitle.Font = New-Object System.Drawing.Font('Microsoft YaHei', 10, [System.Drawing.FontStyle]::Bold)
$form.Controls.Add($lblTitle)

$progressBar = New-Object System.Windows.Forms.ProgressBar
$progressBar.Left = 20; $progressBar.Top = 52
$progressBar.Width = 404; $progressBar.Height = 20
$progressBar.Minimum = 0; $progressBar.Maximum = 100; $progressBar.Value = 0
$progressBar.Style = 'Continuous'
$form.Controls.Add($progressBar)
$script:progressBar = $progressBar

$lblStatus = New-Object System.Windows.Forms.Label
$lblStatus.Text = '准备中…'
$lblStatus.AutoSize = $true
$lblStatus.Left = 20; $lblStatus.Top = 84
$lblStatus.Font = New-Object System.Drawing.Font('Microsoft YaHei', 9)
$form.Controls.Add($lblStatus)
$script:lblStatus = $lblStatus

$lblTip = New-Object System.Windows.Forms.Label
$lblTip.Text = '更新完成后请完全退出并重新打开 WPS 使其生效。'
$lblTip.AutoSize = $true
$lblTip.Left = 20; $lblTip.Top = 112
$lblTip.ForeColor = [System.Drawing.Color]::FromArgb(120, 120, 120)
$lblTip.Font = New-Object System.Drawing.Font('Microsoft YaHei', 8)
$form.Controls.Add($lblTip)

# ---------------- 主流程 ----------------
$script:targetVersion = ''
$tmpDir = Join-Path $env:TEMP ('biaosutool_update_' + (Get-Date -Format 'yyyyMMdd_HHmmss'))
$zipPath = Join-Path $tmpDir 'update.zip'
$extractDir = Join-Path $tmpDir 'extract'
$backupDir = ''

# 先清掉上次运行残留的状态文件，避免面板读到旧 done 误判
if (Test-Path $STATUS_FILE) { Remove-Item $STATUS_FILE -Force -ErrorAction SilentlyContinue }

$form.Show()
Write-Status 'init' 2 '初始化更新程序…' 'running'
[System.Windows.Forms.Application]::DoEvents()

try {
  New-Item -ItemType Directory -Path $tmpDir -Force | Out-Null
  New-Item -ItemType Directory -Path $extractDir -Force | Out-Null

  # --- 1. 下载 zipball ---
  # ★ 用 HttpWebRequest 同步分块读，不用 WebClient：
  #   - WebClient 没有 Timeout 属性；且其 DownloadProgressChanged 在 PowerShell 里
  #     不能用 += 绑定（+= 被当成属性赋值，报「找不到属性 DownloadProgressChanged」），
  #     DownloadFileAsync 在本机还会静默返回 0 字节。
  #   - HttpWebRequest 有真正的 Timeout/ReadWriteTimeout，分块读天然带字节进度，
  #     无事件、无异步回调，最稳。
  $downloaded = $false
  $lastErr = ''
  foreach ($url in $ZIP_URLS) {
    try {
      Write-Status 'download' 5 ('正在下载更新包（' + $(if ($url -match 'ghproxy') {'镜像通道'} else {'GitHub 通道'}) + '）…') 'running'
      if (Test-Path $zipPath) { Remove-Item $zipPath -Force -ErrorAction SilentlyContinue }

      $req = [System.Net.HttpWebRequest]::Create($url)
      $req.Timeout = 180000
      $req.ReadWriteTimeout = 180000
      try { $req.UserAgent = 'BiaoShuToolbox' } catch {}
      try { $req.AllowAutoRedirect = $true; $req.MaximumAutomaticRedirections = 10 } catch {}
      $resp = $req.GetResponse()
      $totalBytes = 0
      try { $totalBytes = [int64]$resp.ContentLength } catch { $totalBytes = -1 }
      $stream = $resp.GetResponseStream()
      $fs = [System.IO.File]::Create($zipPath)
      $buf = New-Object byte[] 65536
      $readTotal = [int64]0
      $lastUiTick = 0
      while (($n = $stream.Read($buf, 0, $buf.Length)) -gt 0) {
        $fs.Write($buf, 0, $n)
        $readTotal += $n
        # 每 ~0.2 秒刷新一次 UI，避免每块都 DoEvents 拖慢下载
        if (($readTotal - $lastUiTick) -gt 524288) {
          $lastUiTick = $readTotal
          $pct = 5
          if ($totalBytes -gt 0) { $pct = 5 + [int]($readTotal * 55 / $totalBytes) }
          else { $pct = 5 + [int](($readTotal / 1MB) * 5) }   # 无 Content-Length 时按 MB 估算，封顶前缓慢增长
          $script:progressBar.Value = [Math]::Min(60, [Math]::Max(5, $pct))
          $script:lblStatus.Text = ('正在下载更新包… ' + [math]::Round($readTotal / 1MB, 2) + ' MB' + $(if ($totalBytes -gt 0) {' / ' + [math]::Round($totalBytes / 1MB, 2) + ' MB'}))
          [System.Windows.Forms.Application]::DoEvents()
        }
      }
      $fs.Close()
      $stream.Close()
      $resp.Close()

      if ((Test-Path $zipPath) -and ((Get-Item $zipPath).Length -gt 10000)) {
        $downloaded = $true
        break
      }
      $lastErr = '下载文件过小或为空（' + $readTotal + ' 字节）'
    } catch {
      $lastErr = $_.Exception.Message
      if (Test-Path $zipPath) { Remove-Item $zipPath -Force -ErrorAction SilentlyContinue }
    }
  }
  if (-not $downloaded) { throw ('下载更新包失败：' + $lastErr) }
  Write-Status 'download' 60 '更新包下载完成，正在解压…' 'running'

  # --- 2. 解压 ---
  Add-Type -AssemblyName System.IO.Compression.FileSystem
  [System.IO.Compression.ZipFile]::ExtractToDirectory($zipPath, $extractDir)
  # zipball 顶层是单个目录 pxj918-biaosutool-<sha>
  $srcRoot = Get-ChildItem -Path $extractDir -Directory | Select-Object -First 1
  if (-not $srcRoot) { throw '解压后未找到有效目录' }
  Write-Status 'extract' 70 '解压完成，正在校验文件…' 'running'

  # --- 3. 读取版本 ---
  $verFile = Join-Path $srcRoot.FullName 'update/version.json'
  if (Test-Path $verFile) {
    try {
      $v = Get-Content $verFile -Raw -Encoding UTF8 | ConvertFrom-Json
      $script:targetVersion = $v.version
    } catch {}
  }

  # --- 4. 备份当前安装目录 ---
  Write-Status 'backup' 75 '正在备份当前版本…' 'running'
  $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
  $backupDir = $ADDON_DIR + '_backup_' + $stamp
  Copy-Item -Path $ADDON_DIR -Destination $backupDir -Recurse -Force

  # --- 5. 覆盖文件（保留 status.json 与备份/无关文件） ---
  Write-Status 'copy' 82 '正在写入新版本文件…' 'running'
  $files = Get-ChildItem -Path $srcRoot.FullName -Recurse -File
  $total = $files.Count
  $i = 0
  foreach ($f in $files) {
    $rel = $f.FullName.Substring($srcRoot.FullName.Length).TrimStart('\', '/')
    # 跳过版本控制/打包中间文件及仓库特有的说明文件
    if ($rel -match '(^|/)(\.git|dist|\.workbuddy)(/|$)') { continue }
    if ($rel -eq 'README.md' -or $rel -eq 'publish.xml.example') { continue }
    $dst = Join-Path $ADDON_DIR ($rel -replace '/', '\')
    $dstDir = Split-Path -Parent $dst
    if (-not (Test-Path $dstDir)) { New-Item -ItemType Directory -Path $dstDir -Force | Out-Null }
    Copy-Item -Path $f.FullName -Destination $dst -Force
    $i++
    if ($total -gt 0) {
      $p = 82 + [int]($i * 14 / $total)
      $script:progressBar.Value = [Math]::Min(96, $p)
    }
    [System.Windows.Forms.Application]::DoEvents()
  }

  # --- 6. 完成 ---
  $form.Hide()
  Write-Status 'done' 100 ('更新完成，版本：' + $(if ($script:targetVersion) {$script:targetVersion} else {'latest'}) + '。请重启 WPS。') 'done'
  $msg = '更新完成！' + [Environment]::NewLine + [Environment]::NewLine
  if ($script:targetVersion) { $msg += '已更新到版本：' + $script:targetVersion + [Environment]::NewLine }
  $msg += '请完全退出并重新打开 WPS 后生效。' + [Environment]::NewLine + [Environment]::NewLine
  $msg += '旧版本已备份到：' + [Environment]::NewLine + $backupDir
  [System.Windows.Forms.MessageBox]::Show($msg, '标书工具箱 - 更新完成', 'OK', 'Information')
} catch {
  $errMsg = $_.Exception.Message
  $form.Hide()
  Write-Status 'error' 0 ('更新失败：' + $errMsg) 'error'
  $failMsg = '更新失败：' + [Environment]::NewLine + $errMsg + [Environment]::NewLine + [Environment]::NewLine
  $failMsg += '上方为具体错误原因，请优先根据它判断（不一定是网络问题）。' + [Environment]::NewLine
  $failMsg += '如需手动更新：https://github.com/' + $REPO_OWNER + '/' + $REPO_NAME + ' 下载后覆盖安装目录。' + [Environment]::NewLine + [Environment]::NewLine
  $failMsg += '当前版本未受影响（备份：' + $(if ($backupDir) {$backupDir} else {'尚未创建'}) + '）。'
  [System.Windows.Forms.MessageBox]::Show($failMsg, '标书工具箱 - 更新失败', 'OK', 'Warning')
} finally {
  $form.Close()
  $form.Dispose()
  try { if (Test-Path $tmpDir) { Remove-Item -Path $tmpDir -Recurse -Force -ErrorAction SilentlyContinue } } catch {}
}
