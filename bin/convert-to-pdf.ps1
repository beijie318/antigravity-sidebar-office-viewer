param(
    [Parameter(Mandatory = $true)]
    [string]$InputPath,

    [Parameter(Mandatory = $true)]
    [string]$OutputPath
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

if (-not (Test-Path -LiteralPath $InputPath)) {
    Write-Error "源文件不存在: $InputPath"
    exit 1
}

$resolvedInput = (Resolve-Path -LiteralPath $InputPath).Path
$ext = [System.IO.Path]::GetExtension($resolvedInput).ToLowerInvariant()
$outDir = [System.IO.Path]::GetDirectoryName($OutputPath)
if (-not (Test-Path -LiteralPath $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}

# 复制临时副本以避免与用户正在打开编辑的 Office 文件产生文件锁冲突
$tempSrc = Join-Path $outDir ("_tmp_src_" + [Guid]::NewGuid().ToString("N") + $ext)
Copy-Item -LiteralPath $resolvedInput -Destination $tempSrc -Force

# 若是无 BOM 的合法 UTF-8 .csv 文件，在临时副本头部补上 UTF-8 BOM，防止中文 Windows Excel 按 GBK 打开导致导出 PDF 乱码
if ($ext -eq ".csv") {
    try {
        $rawBytes = [System.IO.File]::ReadAllBytes($tempSrc)
        $hasUtf8Bom = ($rawBytes.Length -ge 3 -and $rawBytes[0] -eq 0xEF -and $rawBytes[1] -eq 0xBB -and $rawBytes[2] -eq 0xBF)
        $hasUtf16Bom = ($rawBytes.Length -ge 2 -and (($rawBytes[0] -eq 0xFF -and $rawBytes[1] -eq 0xFE) -or ($rawBytes[0] -eq 0xFE -and $rawBytes[1] -eq 0xFF)))
        if (-not $hasUtf8Bom -and -not $hasUtf16Bom -and $rawBytes.Length -gt 0) {
            $utf8Strict = New-Object System.Text.UTF8Encoding($false, $true)
            [void]$utf8Strict.GetString($rawBytes)
            $withBom = New-Object byte[] ($rawBytes.Length + 3)
            $withBom[0] = 0xEF; $withBom[1] = 0xBB; $withBom[2] = 0xBF
            [System.Buffer]::BlockCopy($rawBytes, 0, $withBom, 3, $rawBytes.Length)
            [System.IO.File]::WriteAllBytes($tempSrc, $withBom)
        }
    } catch {
        # 严格 UTF-8 校验未通过，说明原本就是 GBK/ANSI 编码，保持原字节由 Excel 默认按系统代码页读取
    }
}

function Release-Com($obj) {
    if ($null -ne $obj) {
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($obj) } catch {}
    }
}

function Create-ComWithFallback([string[]]$progIds) {
    foreach ($id in $progIds) {
        try {
            return New-Object -ComObject $id
        } catch {}
    }
    throw ("未找到可用的 Office / WPS 组件: " + ($progIds -join ", "))
}

try {
    if ($ext -in @(".docx", ".doc", ".rtf")) {
        $word = $null
        $doc = $null
        try {
            $word = Create-ComWithFallback @("Word.Application", "KWPS.Application")
            try { $word.Visible = $false } catch {}
            try { $word.DisplayAlerts = 0 } catch {}
            $doc = $word.Documents.Open($tempSrc, $false, $true, $false)
            # 17 = wdExportFormatPDF
            $doc.ExportAsFixedFormat($OutputPath, 17)
        } finally {
            if ($null -ne $doc) { try { $doc.Close($false) } catch {} }
            if ($null -ne $word) { try { $word.Quit() } catch {} }
            Release-Com $doc
            Release-Com $word
        }
    }
    elseif ($ext -in @(".pptx", ".ppt")) {
        $ppt = $null
        $pres = $null
        try {
            $ppt = Create-ComWithFallback @("PowerPoint.Application", "Kwpp.Application")
            # ReadOnly = -1 (msoTrue), Untitled = 0, WithWindow = 0 (msoFalse, 后台无窗运行)
            $pres = $ppt.Presentations.Open($tempSrc, -1, 0, 0)
            # 32 = ppSaveAsPDF
            $pres.SaveAs($OutputPath, 32)
        } finally {
            if ($null -ne $pres) { try { $pres.Close() } catch {} }
            if ($null -ne $ppt) { try { $ppt.Quit() } catch {} }
            Release-Com $pres
            Release-Com $ppt
        }
    }
    elseif ($ext -in @(".xlsx", ".xls", ".csv")) {
        $excel = $null
        $wb = $null
        try {
            $excel = Create-ComWithFallback @("Excel.Application", "Ket.Application")
            try { $excel.Visible = $false } catch {}
            try { $excel.DisplayAlerts = $false } catch {}
            $wb = $excel.Workbooks.Open($tempSrc, 0, $true)
            foreach ($sheet in $wb.Worksheets) {
                try {
                    $sheet.PageSetup.Zoom = $false
                    $sheet.PageSetup.FitToPagesWide = 1
                    $sheet.PageSetup.FitToPagesTall = $false
                } catch {}
                Release-Com $sheet
            }
            # 0 = xlTypePDF
            $wb.ExportAsFixedFormat(0, $OutputPath)
        } finally {
            if ($null -ne $wb) { try { $wb.Close($false) } catch {} }
            if ($null -ne $excel) { try { $excel.Quit() } catch {} }
            Release-Com $wb
            Release-Com $excel
        }
    }
    else {
        throw "不支持转换为 PDF 的文件格式: $ext"
    }

    if (-not (Test-Path -LiteralPath $OutputPath)) {
        throw "转换执行完成，但未生成输出 PDF 文件"
    }
    Write-Output "OK:$OutputPath"
}
finally {
    if (Test-Path -LiteralPath $tempSrc) {
        try { Remove-Item -LiteralPath $tempSrc -Force -ErrorAction SilentlyContinue } catch {}
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
