param(
    [Parameter(Mandatory = $false)][string]$Target = "",
    [Parameter(Mandatory = $false)][switch]$Watch,
    [Parameter(Mandatory = $false)][string]$Source = "",
    [Parameter(Mandatory = $false)][string]$Out = ""
)

$ErrorActionPreference = "Continue"
$Desktop = [Environment]::GetFolderPath("Desktop")
$LogPath = Join-Path (Join-Path $env:LOCALAPPDATA "AutoFixTables") "log.txt"
$WordExt = "(?i)\.(doc|docx|docm|rtf|wps)$"
$TempExt = "(?i)\.(crdownload|part|tmp|opdownload|download)$"

function Say($m) {
    $line = "[{0}] {1}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $m
    $line | Out-File -LiteralPath $LogPath -Append -Encoding utf8
    Write-Host $line
}

function Trim-Log {
    try {
        if ((Test-Path -LiteralPath $LogPath) -and ((Get-Item -LiteralPath $LogPath).Length -gt 256KB)) {
            Remove-Item -LiteralPath $LogPath -Force -ErrorAction SilentlyContinue
        }
    } catch {}
}

function Test-Locked([string]$p) {
    # 能否以独占方式打开：能=没被占用（下载已结束、没被 WPS 打开）
    try {
        $fs = [System.IO.File]::Open($p, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
        $fs.Close()
        $fs.Dispose()
        return $false
    } catch {
        return $true
    }
}

function Get-DownloadDir {
    $p = $null
    try {
        $p = (Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Shell Folders' -ErrorAction Stop)."{374DE290-123F-4565-9164-39C4925E467B}"
    } catch {}
    if ([string]::IsNullOrWhiteSpace($p) -or -not (Test-Path -LiteralPath $p)) {
        $p = Join-Path $env:USERPROFILE "Downloads"
    }
    return $p
}

function Compress-BlankParagraphs($doc) {
    # 把每个单元格里"连续 3 个以上空段落"压成 2 个，去掉被空回车撑出的整页空白
    # 返回清理掉的空段落个数
    $total = 0
    if ($doc.Tables.Count -eq 0) { return 0 }

    foreach ($t in $doc.Tables) {
        $seen = @{}
        $cells = @($t.Range.Cells)
        foreach ($c in $cells) {
            $start = -1
            try { $start = $c.Range.Start } catch { continue }
            if ($seen.ContainsKey([string]$start)) { continue }   # 合并单元格会重复返回，去重
            $seen[[string]$start] = $true

            $paras = $c.Range.Paragraphs
            $n = 0
            try { $n = $paras.Count } catch { continue }
            if ($n -lt 4) { continue }                             # 段落太少，不可能有 3 个连续空段

            # 先标记每段是否为空
            $blank = New-Object 'System.Boolean[]' $n
            for ($i = 1; $i -le $n; $i++) {
                $txt = ""
                try { $txt = $paras.Item($i).Range.Text } catch { $txt = "" }
                $txt = $txt.Replace([string][char]13, "").Replace([string][char]7, "").Replace([string][char]11, "").Trim()
                $blank[$i - 1] = ($txt.Length -eq 0)
            }

            # 从后往前找连续空段块，保留最后 2 个，删掉中间多余的
            $i = $n
            while ($i -ge 1) {
                if (-not $blank[$i - 1]) { $i--; continue }
                $j = $i
                while ($j -ge 1 -and $blank[$j - 1]) { $j-- }
                $len = $i - $j                                          # $j+1 .. $i 是连续空段块
                if ($len -ge 3) {
                    # 空段块顶到单元格末尾时只留 1 个：末尾零星空段最容易把表格尾巴挤成空白页
                    $keep = 2
                    if ($i -eq $n) { $keep = 1 }
                    for ($k = $i - $keep; $k -ge ($j + 1); $k--) {
                        try {
                            $paras.Item($k).Range.Delete() | Out-Null
                            $total++
                        } catch {}
                    }
                }
                $i = $j
            }
        }
    }
    return $total
}

function Repair-OneDocument([string]$path) {
    # 返回 0=成功(含无表格跳过) 1=失败 2=正被 WPS 占用，跳过不动
    $rc = 0
    $app = $null
    $doc = $null
    $name = [System.IO.Path]::GetFileName($path)
    $t0 = Get-Date

    # 关键防护：文件正被 WPS 打开时，Documents.Open 会一直挂起，必须提前拦掉
    if (Test-Locked $path) {
        Say ("  ~ {0}: 正被 WPS 打开着，跳过不动它" -f $name)
        return 2
    }

    try {
        $bak = $path + ".bak"
        if (-not (Test-Path -LiteralPath $bak)) {
            Copy-Item -LiteralPath $path -Destination $bak -Force -ErrorAction Stop
        }

        $app = New-Object -ComObject KWps.Application
        try { $app.Visible = $false } catch {}
        try { $app.DisplayAlerts = 0 } catch {}

        $doc = $app.Documents.Open($path, $false, $false)
        Start-Sleep -Milliseconds 700

        $avail = $doc.PageSetup.PageWidth - $doc.PageSetup.LeftMargin - $doc.PageSetup.RightMargin
        $tcount = $doc.Tables.Count

        if ($tcount -eq 0) {
            Say ("  - {0}: 无表格，跳过" -f $name)
            return 0
        }

        $fixed = 0
        $already = 0
        for ($ti = 1; $ti -le $tcount; $ti++) {
            $t = $doc.Tables.Item($ti)

            $w = 0.0
            for ($ci = 1; $ci -le $t.Columns.Count; $ci++) { $w += $t.Columns.Item($ci).Width }

            # 宽度判定：列宽若是"自动"（WPS 回读为 9999999），交给 WPS 按内容算，视为合规不碰
            # 只有能读出真实列宽时，才判断是否明显偏离页宽（允许因图片/内容挤占略超 15pt）
            $widthBad = $false
            if (($w -lt 10000) -and (($w -lt ($avail - 2)) -or ($w -gt ($avail + 15)))) { $widthBad = $true }
            $isOk = (-not $widthBad) -and
                    ($t.Rows.HeightRule -eq 0) -and
                    ($t.Rows.AllowBreakAcrossPages -ne 0) -and
                    ($t.Cell(1,1).VerticalAlignment -eq 0) -and
                    ($t.AllowAutoFit)

            if ($isOk) { $already++; continue }

            # 只动表格自身属性，绝不重新分配列宽（重新分配会把图片挤出格子被裁掉）
            # 1) 打开内容自适应，让图片/长文字所在的列自己撑开
            $t.AllowAutoFit = $true
            # 2) 总宽钉在页面可用宽度（不用百分比，WPS 的百分比会算成 102.6%）
            try { $t.PreferredWidthType = 3 } catch {}
            $t.PreferredWidth = [math]::Round($avail, 1)

            # 3) 行高改自动，不留固定空白
            $t.Rows.HeightRule = 0
            $t.Rows.Height = 0

            # 4) 允许跨页断行
            $t.Rows.AllowBreakAcrossPages = $true

            # 5) 单元格内容顶端对齐
            $t.Range.Cells.VerticalAlignment = 0

            $fixed++
        }

        # 清掉被大量空回车撑出的整页空白：每个单元格最多留 2 个连续空段
        $blankRemoved = 0
        try { $blankRemoved = Compress-BlankParagraphs $doc } catch {}

        $doc.Save()
        Say ("  - {0}: 共 {1} 个表格，修复 {2} 个，原本就合规 {3} 个" -f $name, $tcount, $fixed, $already)
        if ($blankRemoved -gt 0) { Say ("  - {0}: 顺手清理了 {1} 个多余空行" -f $name, $blankRemoved) }
    } catch {
        Say ("  ! {0}: 失败 {1}" -f $name, $_.Exception.Message.Split([Environment]::NewLine)[0])
        $rc = 1
    } finally {
        try { if ($doc) { $doc.Close(0) } } catch {}
        try { if ($app) { $app.Quit() } } catch {}
        try { if ($app) { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null } } catch {}
        # 擦掉本次自动化拉起的 WPS 后台渲染进程：只动本次新建的，不碰你正在用的窗口
        try {
            Start-Sleep -Milliseconds 800
            Get-CimInstance Win32_Process -Filter "Name='wps.exe'" -ErrorAction SilentlyContinue |
              Where-Object { $_.CreationDate -gt $t0 -and $_.CommandLine -match "CefRenderEntryPoint|addons/pool" } |
              ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
        } catch {}
    }
    return $rc
}

# ============================================================
# 输出模式（给窗口程序用）：复制一份到产出路径 → 修好副本 → 原文件送回收站
# ============================================================
if (-not [string]::IsNullOrWhiteSpace($Source)) {
    $srcPath = $Source.Trim('"').Trim()
    if (-not (Test-Path -LiteralPath $srcPath -PathType Leaf)) { Say ("找不到源文件: " + $srcPath); exit 1 }

    if ([string]::IsNullOrWhiteSpace($Out)) {
        $dir0 = Split-Path -Parent $srcPath
        $base0 = [System.IO.Path]::GetFileNameWithoutExtension($srcPath)
        $ext0 = [System.IO.Path]::GetExtension($srcPath)
        $outPath = Join-Path $dir0 ($base0 + "_已修" + $ext0)
    } else {
        $outPath = $Out.Trim('"').Trim()
    }
    if ($outPath -eq $srcPath) { Say "产出路径不能和源文件相同"; exit 1 }

    Say ("========== 输出模式 -- " + (Get-Date -Format "yyyy-MM-dd HH:mm:ss") + " ==========")
    Say ("源文件: " + $srcPath)
    Say ("产出文件: " + $outPath)

    try {
        Copy-Item -LiteralPath $srcPath -Destination $outPath -Force -ErrorAction Stop
    } catch {
        Say ("! 复制失败: " + $_.Exception.Message.Split([Environment]::NewLine)[0])
        exit 3
    }

    $rc = Repair-OneDocument $outPath

    # 产出副本旁边的 .bak 一律清掉，不留垃圾
    $obak = $outPath + ".bak"
    if (Test-Path -LiteralPath $obak) { Remove-Item -LiteralPath $obak -Force -ErrorAction SilentlyContinue }

    if ($rc -eq 0) {
        # 原文件送回收站（不是永久删，能还原）
        $delOk = $false
        try {
            Add-Type -AssemblyName Microsoft.VisualBasic -ErrorAction SilentlyContinue
            [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile($srcPath, 'OnlyErrorDialogs', 'SendToRecycleBin')
            $delOk = $true
        } catch {
            try { Remove-Item -LiteralPath $srcPath -Force -ErrorAction Stop; $delOk = $true } catch {}
        }
        Say ("原文件已送回收站: " + $(if ($delOk) { "是" } else { "否（请手动删除）" }))
        Say "OK: 处理完成"
        exit 0
    } elseif ($rc -eq 2) {
        Say "SKIP: 原文件正被 WPS 打开，请先关掉文档再试"
        exit 4
    } else {
        Say "FAIL: 处理失败，原文件保留未动"
        exit 2
    }
}

# ============================================================
# 监控模式：盯着下载文件夹，文件下载完 → 自动修复 → 替换原文件
# ============================================================
if ($Watch) {
    $dir = if ([string]::IsNullOrWhiteSpace($Target)) { Get-DownloadDir } else { $Target.Trim('"').Trim() }
    if (-not (Test-Path -LiteralPath $dir)) { Say ("监控目录��存在: " + $dir); exit 1 }

    $mtx = New-Object System.Threading.Mutex($false, "Local\DoubaoTableMonitor")
    if (-not $mtx.WaitOne(0)) { exit 0 }   # 已有实例在跑，不重复启动

    $bakDir = Join-Path $dir "_原始备份"
    $seen = @{}
    $handled = @{}
    $fails = @{}

    Say "========== 自动监控已启动 =========="
    Say ("监控目录: " + $dir)
    Say "规则: doc/docx/docm/rtf/wps 下载完成后自动修复表格，原文件备份到 _原始备份"

    # 启动基线：目录里已有的历史文档一律不再动，只处理启动之后新下载进来的
    $baseList = @(Get-ChildItem -LiteralPath $dir -File -ErrorAction SilentlyContinue |
                  Where-Object { $_.Extension -match $WordExt -and $_.BaseName -notlike "~*" })
    foreach ($bf in $baseList) { $handled[$bf.FullName] = $true }
    if ($baseList.Count -gt 0) { Say ("已跳过目录中现有的 " + $baseList.Count + " 个历史文档，只盯新下载") }

    while ($true) {
        try {
            Trim-Log
            $all = @(Get-ChildItem -LiteralPath $dir -File -ErrorAction SilentlyContinue)
            $docs = $all | Where-Object { $_.Extension -match $WordExt -and $_.BaseName -notlike "~*" }

            foreach ($f in $docs) {
                if ($handled.ContainsKey($f.FullName)) { continue }
                if ($f.Length -lt 1024) { continue }              # 太小，可能还没开始写
                if ($all | Where-Object { $_.Name -match $TempExt -and $_.BaseName -like ($f.BaseName + "*") }) { continue }
                if (Test-Locked $f.FullName) { continue }          # 正在下载 / 正被 WPS 打开

                $sig = "{0}|{1}" -f $f.Length, $f.LastWriteTimeUtc.Ticks
                if ($seen[$f.FullName] -ne $sig) { $seen[$f.FullName] = $sig; continue }  # 第一次采样，等下一轮确认稳定

                Say ("检测到下载完成: " + $f.Name)
                $rc = Repair-OneDocument $f.FullName
                if ($rc -eq 0) {
                    $bak = $f.FullName + ".bak"
                    if (Test-Path -LiteralPath $bak) {
                        # 内容没变（本来合规、没动过）就不留无意义备份
                        $same = $false
                        try {
                            $same = ((Get-FileHash -LiteralPath $bak -Algorithm MD5).Hash -eq (Get-FileHash -LiteralPath $f.FullName -Algorithm MD5).Hash)
                        } catch {}
                        if ($same) {
                            Remove-Item -LiteralPath $bak -Force -ErrorAction SilentlyContinue
                        } else {
                            if (-not (Test-Path -LiteralPath $bakDir)) { New-Item -ItemType Directory -Path $bakDir -Force | Out-Null }
                            Move-Item -LiteralPath $bak -Destination (Join-Path $bakDir ($f.Name + ".bak")) -Force -ErrorAction SilentlyContinue
                        }
                    }
                    $handled[$f.FullName] = $true
                    $seen.Remove($f.FullName) | Out-Null
                } elseif ($rc -eq 2) {
                    # 被 WPS 打开着，等它关掉再处理，不算失败
                    $seen.Remove($f.FullName) | Out-Null
                } else {
                    $fails[$f.FullName] = 1 + $fails[$f.FullName]
                    if ($fails[$f.FullName] -ge 3) {
                        Say ("  连续失败 3 次，放弃: " + $f.Name)
                        $handled[$f.FullName] = $true
                    } else {
                        $seen.Remove($f.FullName) | Out-Null
                    }
                }
            }
        } catch { }
        Start-Sleep -Seconds 3
    }
    exit 0
}

# ============================================================
# 单次模式：处理指定文件/文件夹（不指定则处理下载文件夹）
# ============================================================
Trim-Log
Say ("========== 手动修复 -- " + (Get-Date -Format "yyyy-MM-dd HH:mm:ss") + " ==========")

if ([string]::IsNullOrWhiteSpace($Target)) { $Target = Get-DownloadDir }
$Target = $Target.Trim('"').Trim()

$files = @()
if (Test-Path -LiteralPath $Target -PathType Container) {
    Say ("处理文件夹: " + $Target)
    $files = Get-ChildItem -LiteralPath $Target -File -ErrorAction SilentlyContinue |
             Where-Object { $_.Extension -match $WordExt -and $_.BaseName -notlike "~*" }
} elseif (Test-Path -LiteralPath $Target -PathType Leaf) {
    Say ("处理单个文件: " + $Target)
    $files = @(Get-Item -LiteralPath $Target)
} else {
    Say ("找不到目标: " + $Target)
    exit 1
}

if ($files.Count -eq 0) {
    Say "没有找到可处理的 Word 文档（.doc/docx/docm/rtf/wps）"
    exit 0
}
Say ("共 " + $files.Count + " 个文档待处理")

$okCount = 0
$failCount = 0
$skipCount = 0
foreach ($f in $files) {
    $rc = Repair-OneDocument $f.FullName
    if ($rc -eq 0) { $okCount++ } elseif ($rc -eq 2) { $skipCount++ } else { $failCount++ }
}

Say ("完成：成功 {0} 个，被占用跳过 {1} 个，失败 {2} 个" -f $okCount, $skipCount, $failCount)
Say "原文件已备份为 原名.bak，确认无误后可自行删除"
Write-Host ""
Write-Host "Done. Log: Desktop\fix_table_log.txt"
