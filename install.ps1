<#
.SYNOPSIS
    一键安装或卸载 Antigravity 办公文档全能预览插件 (office-viewer)

.EXAMPLE
    安装 / 更新：powershell -ExecutionPolicy Bypass -File .\install.ps1
    彻底卸载：  powershell -ExecutionPolicy Bypass -File .\install.ps1 -Uninstall
#>
param(
    [switch]$Uninstall
)

$ErrorActionPreference = "Stop"
$targetDir = Join-Path $env:USERPROFILE ".gemini\config\plugins\office-viewer"

if ($Uninstall) {
    if (Test-Path -LiteralPath $targetDir) {
        Remove-Item -LiteralPath $targetDir -Recurse -Force
        Write-Host "已卸载并清理插件目录：$targetDir" -ForegroundColor Green
        Write-Host "如客户端正在运行，在 Plugins 页面刷新或重启客户端即可生效。"
    } else {
        Write-Host "未检测到已安装的 office-viewer 插件。" -ForegroundColor Yellow
    }
    exit 0
}

if (-not (Get-Command node -ErrorAction SilentlyContinue) -or -not (Get-Command npm -ErrorAction SilentlyContinue)) {
    Write-Host "错误：未检测到 Node.js / npm，请先安装 Node.js (建议 >= 18)。" -ForegroundColor Red
    exit 1
}

Write-Host "正在部署 office-viewer 插件到：$targetDir" -ForegroundColor Cyan
New-Item -ItemType Directory -Path $targetDir -Force | Out-Null

$copyItems = @(
    "assets",
    "bin",
    "rules",
    "scripts",
    "sidecars",
    "mcp_config.json",
    "package.json",
    "package-lock.json",
    "plugin.json",
    "README.md",
    "LICENSE"
)

foreach ($item in $copyItems) {
    $srcPath = Join-Path $PSScriptRoot $item
    if (Test-Path -LiteralPath $srcPath) {
        $dstPath = Join-Path $targetDir $item
        if ((Get-Item -LiteralPath $srcPath).PSIsContainer) {
            if (Test-Path -LiteralPath $dstPath) {
                Remove-Item -LiteralPath $dstPath -Recurse -Force
            }
            Copy-Item -LiteralPath $srcPath -Destination $dstPath -Recurse -Force
        } else {
            Copy-Item -LiteralPath $srcPath -Destination $dstPath -Force
        }
    }
}

Push-Location $targetDir
try {
    Write-Host "正在安装离线渲染依赖并打包前端组件..." -ForegroundColor Cyan
    npm install --no-audit --no-fund
    if ($LASTEXITCODE -ne 0) { throw "npm install 执行失败" }
    node scripts/build-vendor.mjs
    if ($LASTEXITCODE -ne 0) { throw "build-vendor 执行失败" }
} finally {
    Pop-Location
}

Write-Host ""
Write-Host "安装完成！" -ForegroundColor Green
Write-Host "1. 打开 Antigravity 左侧 Plugins 页面确认「办公文档全能预览器 (office-viewer)」处于开启状态（若正在运行可关开一次刷新）；"
Write-Host "2. 之后让 AI 预览或新建任意 Word / PDF / Excel / PPT，即可点击胶囊按钮在右侧边栏打开预览。"
