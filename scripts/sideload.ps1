<#
  将 MythFigai 注册到 Office（Word / PowerPoint）的「受信任的加载项目录」（共享文件夹模式），
  使插件能在 Word 和 PowerPoint 打开的任意文档/演示文稿中通过「插入 → 我的加载项 → 共享文件夹」加载。

  用法：
    powershell -ExecutionPolicy Bypass -File scripts\sideload.ps1            # 注册（Word + PowerPoint 通用）
    powershell -ExecutionPolicy Bypass -File scripts\sideload.ps1 -Uninstall # 取消注册并移除共享
#>
param(
  [switch]$Uninstall,
  [string]$ShareName = 'MythFigaiAddin'
)

$ErrorActionPreference = 'Stop'

$root         = Split-Path -Parent $PSScriptRoot
$manifestSrc  = Join-Path $root 'manifest.xml'
$catalog      = Join-Path $root 'addin-catalog'
$manifestDst  = Join-Path $catalog 'manifest.xml'
$catalogGuid  = '{2f1c9b7e-6d4a-4c58-9f3b-1a2d5e7c8b90}'
$catalogKey   = "HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\$catalogGuid"
$devKey       = 'HKCU:\SOFTWARE\Microsoft\Office\16.0\Wef\Developer'
$addinId      = '8f2c1d64-5b7e-4a39-9c1f-2e6b7d8a4f10'
$uncCatalog   = "\\$env:COMPUTERNAME\$ShareName"
$currentUser  = [Security.Principal.WindowsIdentity]::GetCurrent().Name

function Test-IsAdmin {
  $id = [Security.Principal.WindowsIdentity]::GetCurrent()
  $p  = New-Object Security.Principal.WindowsPrincipal($id)
  return $p.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Invoke-ElevatedScript([string]$ScriptBlockText) {
  $bytes = [Text.Encoding]::Unicode.GetBytes($ScriptBlockText)
  $b64   = [Convert]::ToBase64String($bytes)
  if (Test-IsAdmin) {
    & powershell.exe -NoProfile -ExecutionPolicy Bypass -EncodedCommand $b64
    if ($LASTEXITCODE -ne 0) { throw "管理员命令执行失败，退出码：$LASTEXITCODE" }
    return
  }
  Write-Host '需要一次性管理员权限来配置本机只读共享文件夹，请在弹出的 UAC 窗口中点击「是」...' -ForegroundColor Yellow
  $proc = Start-Process -FilePath 'powershell.exe' `
    -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-EncodedCommand', $b64) `
    -Verb RunAs -Wait -PassThru
  if ($proc.ExitCode -ne 0) {
    throw "管理员操作未成功（退出码：$($proc.ExitCode)）。"
  }
}

if ($Uninstall) {
  Write-Host '正在取消注册 MythFigai 插件...' -ForegroundColor Cyan

  if (Test-Path $catalogKey) {
    Remove-Item $catalogKey -Recurse -Force
    Write-Host "  [OK] 已移除受信任目录注册表项：$catalogGuid"
  }
  if (Test-Path $devKey) {
    Remove-ItemProperty -Path $devKey -Name $addinId -ErrorAction SilentlyContinue
    Remove-ItemProperty -Path $devKey -Name 'RuntimeLogging' -ErrorAction SilentlyContinue
  }

  $sharesToRemove = @()
  foreach ($sn in @($ShareName, 'MythTypeAddin') | Select-Object -Unique) {
    if (Get-SmbShare -Name $sn -ErrorAction SilentlyContinue) { $sharesToRemove += $sn }
  }
  if ($sharesToRemove.Count -gt 0) {
    $cmds = ($sharesToRemove | ForEach-Object { "Remove-SmbShare -Name '$($_.Replace("'", "''"))' -Force -ErrorAction SilentlyContinue" }) -join '; '
    Invoke-ElevatedScript $cmds
    Write-Host "  [OK] 已移除本机网络共享：$($sharesToRemove -join ', ')"
  }

  Write-Host ''
  Write-Host '已取消注册。请完全退出 Word / PowerPoint 后重新打开使其生效。' -ForegroundColor Green
  exit 0
}

Write-Host '============================================'
Write-Host '  MythFigai 插件注册（Word + PowerPoint）'
Write-Host '============================================'
Write-Host ''

# 1. 同步 manifest.xml 到 addin-catalog
if (-not (Test-Path $manifestSrc)) {
  throw "找不到清单文件：$manifestSrc"
}
New-Item -ItemType Directory -Path $catalog -Force | Out-Null
Copy-Item -Path $manifestSrc -Destination $manifestDst -Force
Write-Host "[1/5] 已同步清单文件到：$manifestDst"

# 2. 创建或复用本机只读 SMB 共享（Word 要求 TrustedCatalogs 必须是 \\计算机名\共享名）
$needShare = $true
$existingShare = Get-SmbShare -Name $ShareName -ErrorAction SilentlyContinue
if ($existingShare -and ($existingShare.Path.TrimEnd('\') -ieq $catalog.TrimEnd('\'))) {
  if (Test-Path (Join-Path $uncCatalog 'manifest.xml')) {
    $needShare = $false
    Write-Host "[2/5] 复用了已有的本机共享：$uncCatalog"
  }
}

if ($needShare) {
  Write-Host "[2/5] 正在创建本机只读共享：$uncCatalog -> $catalog"
  $safeShare = $ShareName.Replace("'", "''")
  $safePath  = $catalog.Replace("'", "''")
  $safeUser  = $currentUser.Replace("'", "''")
  $scriptText = @"
`$ErrorActionPreference = 'Stop'
if (Get-SmbShare -Name '$safeShare' -ErrorAction SilentlyContinue) {
  Remove-SmbShare -Name '$safeShare' -Force
}
if ('$safeShare' -ne 'MythTypeAddin' -and (Get-SmbShare -Name 'MythTypeAddin' -ErrorAction SilentlyContinue)) {
  Remove-SmbShare -Name 'MythTypeAddin' -Force -ErrorAction SilentlyContinue
}
New-SmbShare -Name '$safeShare' -Path '$safePath' -ReadAccess '$safeUser' -Description 'MythFigai Office Add-in Catalog' | Out-Null
"@
  Invoke-ElevatedScript $scriptText
}

# 3. 校验当前用户是否能通过 UNC 路径读取 manifest.xml
$uncManifest = Join-Path $uncCatalog 'manifest.xml'
if (-not (Test-Path $uncManifest)) {
  throw "无法通过共享路径访问清单文件：$uncManifest。请检查 Windows「文件和打印机共享」或共享权限。"
}
Write-Host "[3/5] 共享路径校验通过：$uncManifest"

# 4. 写入当前用户的 Word 受信任加载项目录注册表（Flags=1 表示在「共享文件夹」菜单中显示）
New-Item -Path $catalogKey -Force | Out-Null
New-ItemProperty -Path $catalogKey -Name 'Id'    -Value $catalogGuid -PropertyType String -Force | Out-Null
New-ItemProperty -Path $catalogKey -Name 'Url'   -Value $uncCatalog  -PropertyType String -Force | Out-Null
New-ItemProperty -Path $catalogKey -Name 'Flags' -Value 1            -PropertyType DWord  -Force | Out-Null

# 清理旧 Developer 侧载项及旧脚本误写的 RuntimeLogging 值，避免冲突
if (Test-Path $devKey) {
  Remove-ItemProperty -Path $devKey -Name $addinId -ErrorAction SilentlyContinue
  Remove-ItemProperty -Path $devKey -Name 'RuntimeLogging' -ErrorAction SilentlyContinue
}

# 如果 Word / PowerPoint 当前均未运行，顺便清理该插件的旧版 WEF 清单缓存，确保新版清单（如新增 PPT 支持）立即生效
$officeProcs = Get-Process WINWORD, POWERPNT -ErrorAction SilentlyContinue
if (-not $officeProcs) {
  $wefRoot = Join-Path $env:LOCALAPPDATA 'Microsoft\Office\16.0\Wef'
  if (Test-Path $wefRoot) {
    Get-ChildItem $wefRoot -Recurse -Filter "*$addinId*" -ErrorAction SilentlyContinue |
      Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
  }
}
Write-Host "[4/5] 已写入 Office 受信任目录注册表：$uncCatalog"

# 5. 检查本地 HTTPS 开发证书与服务状态
Write-Host '[5/5] 检查 HTTPS 证书与本地服务状态...'
$certPath = Join-Path $env:USERPROFILE '.office-addin-dev-certs\localhost.crt'
$keyPath  = Join-Path $env:USERPROFILE '.office-addin-dev-certs\localhost.key'
if ((Test-Path $certPath) -and (Test-Path $keyPath)) {
  $cert = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2($certPath)
  $daysLeft = [int][Math]::Floor(($cert.NotAfter - (Get-Date)).TotalDays)
  if ($daysLeft -lt 0) {
    Write-Host "  [警告] 本地开发证书已于 $($cert.NotAfter.ToString('yyyy-MM-dd')) 过期！Word 将拒绝加载插件。" -ForegroundColor Red
    Write-Host '         请运行：npx office-addin-dev-certs install' -ForegroundColor Yellow
  } elseif ($daysLeft -le 7) {
    Write-Host "  [提示] 本地开发证书将于 $($cert.NotAfter.ToString('yyyy-MM-dd')) 过期（剩余 $daysLeft 天），到期前请重新运行 npx office-addin-dev-certs install。" -ForegroundColor Yellow
  } else {
    Write-Host "  [OK] HTTPS 开发证书有效（到期时间：$($cert.NotAfter.ToString('yyyy-MM-dd'))，剩余 $daysLeft 天）" -ForegroundColor Green
  }
} else {
  Write-Host '  [警告] 未找到 Office 开发证书，Word 会拒绝加载本地插件。' -ForegroundColor Red
  Write-Host '         请先运行：npx office-addin-dev-certs install' -ForegroundColor Yellow
}

try {
  $resp = Invoke-WebRequest -Uri 'https://localhost:8765/api/health' -UseBasicParsing -TimeoutSec 3
  if ($resp.StatusCode -eq 200) {
    Write-Host '  [OK] 本地服务正在运行：https://localhost:8765' -ForegroundColor Green
  }
} catch {
  Write-Host '  [提示] 本地服务尚未启动。打开 Word 使用插件前，请先双击运行 start.bat 并保持窗口开启。' -ForegroundColor Yellow
}

Write-Host ''
Write-Host '============================================' -ForegroundColor Green
Write-Host '  注册成功！接下来请按这 3 步启用：' -ForegroundColor Green
Write-Host '============================================' -ForegroundColor Green
Write-Host '  1. 双击运行 start.bat（保持黑框窗口开着，不要关闭）'
Write-Host '  2. 完全退出所有 Word / PowerPoint 窗口后，重新打开 Word 或 PowerPoint'
Write-Host '  3. 点击顶部菜单：插入 → 加载项（或「我的加载项」）→ 共享文件夹 → 选「MythFigai 公式」→ 添加'
Write-Host '     添加后功能区会出现「公式」选项卡，点击「插入公式」即可打开任务窗格。'
Write-Host ''
