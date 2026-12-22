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

function Normalize-InputParagraphs($doc) {
    # 两端对齐(3)或分散对齐(4)会在回车后把上一行拉满整行。
    # 仅把表格内的纯文字输入段落改为左对齐；不改字体、字号、加粗、缩进、行距和图片对齐。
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
            for ($i = 1; $i -le $n; $i++) {
                try {
                    $p = $paras.Item($i)
                    $alignment = $p.Alignment
                    if (($alignment -ne 3) -and ($alignment -ne 4)) { continue }

                    # 图片所在段落保留原来的居中/对齐方式，避免插图位置发生变化。
                    $hasObject = $false
                    try { $hasObject = ($p.Range.InlineShapes.Count -gt 0) } catch {}
                    if (-not $hasObject) {
                        try { $hasObject = ($p.Range.ShapeRange.Count -gt 0) } catch {}
                    }
                    if ($hasObject) { continue }

                    $p.Alignment = 0
                    $total++
                } catch {}
            }
        }
    }
    return $total
}

function Test-RangeHasObjects($range) {
    # 图片、文本框锚点、域和公式所在的段落不能按空段删除。
    try { if ($range.InlineShapes.Count -gt 0) { return $true } } catch {}
    try { if ($range.ShapeRange.Count -gt 0) { return $true } } catch {}
    try { if ($range.Fields.Count -gt 0) { return $true } } catch {}
    try { if ($range.OMaths.Count -gt 0) { return $true } } catch {}
    return $false
}

function Test-BlankParagraph($p) {
    try {
        $text = $p.Range.Text
        $visible = $text -replace "[`r`n`t `f\x07]", ""
        if (-not [string]::IsNullOrWhiteSpace($visible)) { return $false }
        return (-not (Test-RangeHasObjects $p.Range))
    } catch {
        return $false
    }
}

function Remove-TrailingBlankParagraphs($doc) {
    # 单元格最后必须保留一个段落标记，因此只清理末尾倒数第二个及更早的空段。
    # 倒序删除可避免 COM 段落下标在删除后发生变化。
    $removed = 0
    foreach ($t in $doc.Tables) {
        $seen = @{}
        foreach ($c in @($t.Range.Cells)) {
            $key = ""
            try { $key = [string]$c.Range.Start } catch { continue }
            if ($seen.ContainsKey($key)) { continue }
            $seen[$key] = $true

            for ($i = $c.Range.Paragraphs.Count - 1; $i -ge 1; $i--) {
                try {
                    $p = $c.Range.Paragraphs.Item($i)
                    if (-not (Test-BlankParagraph $p)) { break }
                    $p.Range.Delete() | Out-Null
                    $removed++
                } catch {
                    break
                }
            }
        }
    }
    return $removed
}

function Remove-TextBoxPageBreaks($doc) {
    # 只处理带文本框锚点的段落，不碰正文中有意保留的分页符。
    $removed = 0
    for ($si = 1; $si -le $doc.Shapes.Count; $si++) {
        try {
            $s = $doc.Shapes.Item($si)
            if ($s.Type -ne 17) { continue }
            $p = $s.Anchor.Paragraphs.Item(1)
            $chars = $p.Range.Characters
            for ($ci = $chars.Count; $ci -ge 1; $ci--) {
                $ch = $chars.Item($ci)
                if ($ch.Text -match "`f") {
                    $ch.Delete() | Out-Null
                    $removed++
                }
            }
        } catch {}
    }
    return $removed
}

function Convert-ResultTextBoxesToTable($doc) {
    # 实验结果后的浮动文本框会造成整段无法随表格分页。
    # 仅处理紧跟“调试过程及实验结果”表格的文本框，其他文本框保持原样。
    $converted = 0
    for ($si = $doc.Shapes.Count; $si -ge 1; $si--) {
        try {
            $s = $doc.Shapes.Item($si)
            if ($s.Type -ne 17 -or $s.Width -lt 40) { continue }
            $anchor = $s.Anchor.Duplicate
            $targetCell = $null
            foreach ($t in $doc.Tables) {
                if ($t.Range.End -le $anchor.Start -and ($anchor.Start - $t.Range.End) -le 20) {
                    $label = $t.Rows.Item($t.Rows.Count).Cells.Item(1).Range.Text
                    if ($label -match "调试过程" -and $label -match "实验结果") {
                        $targetCell = $t.Rows.Item($t.Rows.Count).Cells.Item($t.Rows.Item($t.Rows.Count).Cells.Count)
                    }
                }
            }
            if ($targetCell -eq $null) { continue }

            $content = $s.TextFrame.TextRange
            $content.Copy() | Out-Null
            $insert = $targetCell.Range.Duplicate
            $insert.Start = $targetCell.Range.End - 1
            $insert.End = $insert.Start
            $anchorParagraph = $anchor.Paragraphs.Item(1)
            $s.Delete() | Out-Null
            $insert.Paste() | Out-Null

            # 保留表格之间的独立空段，防止两个表格自动合并；压缩到1磅不占页面。
            $anchorParagraph.Range.Font.Size = 1
            $anchorParagraph.Format.SpaceBefore = 0
            $anchorParagraph.Format.SpaceAfter = 0
            $anchorParagraph.Format.LineSpacingRule = 4
            $anchorParagraph.Format.LineSpacing = 1
            $converted++
        } catch {}
    }
    return $converted
}

function Optimize-BodySpacing($doc) {
    # 只统一多段内容单元格的段落节奏，不改字体、字号、缩进和模板标签。
    $changed = 0
    foreach ($t in $doc.Tables) {
        $seen = @{}
        foreach ($c in @($t.Range.Cells)) {
            $key = ""
            try { $key = [string]$c.Range.Start } catch { continue }
            if ($seen.ContainsKey($key)) { continue }
            $seen[$key] = $true
            if ($c.Range.Paragraphs.Count -lt 2) { continue }

            $inCode = $false
            for ($i = 1; $i -le $c.Range.Paragraphs.Count; $i++) {
                try {
                    $p = $c.Range.Paragraphs.Item($i)
                    $plain = ($p.Range.Text -replace "[`r`n`t`f\x07]", "").Trim()
                    if ($plain -eq "代码文本") { $inCode = $true; continue }
                    if ($inCode) { continue }
                    $f = $p.Format
                    $f.SpaceBefore = 0
                    $f.SpaceAfter = 3
                    $f.LineSpacingRule = 5
                    $f.LineSpacing = 13.8
                    $changed++
                } catch {}
            }
        }
    }
    return $changed
}

function Optimize-CodeBlocks($doc) {
    # “代码文本”之后按代码排版：等宽西文字体、单倍行距、0段前段后。
    $changed = 0
    foreach ($t in $doc.Tables) {
        $seen = @{}
        foreach ($c in @($t.Range.Cells)) {
            $key = ""
            try { $key = [string]$c.Range.Start } catch { continue }
            if ($seen.ContainsKey($key)) { continue }
            $seen[$key] = $true

            $inCode = $false
            for ($i = 1; $i -le $c.Range.Paragraphs.Count; $i++) {
                try {
                    $p = $c.Range.Paragraphs.Item($i)
                    $plain = ($p.Range.Text -replace "[`r`n`t`f\x07]", "").Trim()
                    if ($plain -eq "代码文本") {
                        $inCode = $true
                        $p.Format.SpaceBefore = 6
                        $p.Format.SpaceAfter = 3
                        $p.Range.Font.Bold = 1
                        continue
                    }
                    if (-not $inCode) { continue }
                    $p.Alignment = 0
                    $p.Format.SpaceBefore = 0
                    $p.Format.SpaceAfter = 0
                    $p.Format.LineSpacingRule = 0
                    $p.Format.FirstLineIndent = 0
                    $p.Range.Font.NameAscii = "Consolas"
                    $p.Range.Font.NameOther = "Consolas"
                    $p.Range.Font.NameFarEast = "宋体"
                    $p.Range.Font.Size = 9.5
                    $changed++
                } catch {}
            }
        }
    }
    return $changed
}

function Remove-ForcedBreaksInTables($doc) {
    # 表格单元格里的“段前分页”和手工分页符，是页尾大片空白最主要的来源：
    # 它会把后面的整段内容整体推到下一页，前一页留下半页甚至整页空白。
    # 表格行本身已允许跨页，单元格内不需要任何强制分页。
    #
    # 例外：行首第一个单元格第一段上的分页不能删。
    # 它是模板用来让“总结”这类大块内容整行从新页开始的；
    # 删掉后该行会被拆到两页，竖排标签列在极矮的碎片里排不下，
    # 会被渲染成横排且从右往左读（“总结”变成“结 总”）。
    $removed = 0
    foreach ($t in $doc.Tables) {
        $seen = @{}
        foreach ($c in @($t.Range.Cells)) {
            $key = ""
            try { $key = [string]$c.Range.Start } catch { continue }
            if ($seen.ContainsKey($key)) { continue }
            $seen[$key] = $true

            # 保护行首单元格第一段上的分页
            $protectFirst = $false
            try {
                $row = $c.Row
                if ($c.ColumnIndex -eq 1 -and $c.Range.Paragraphs.Count -gt 0) { $protectFirst = $true }
            } catch {}

            for ($i = 1; $i -le $c.Range.Paragraphs.Count; $i++) {
                try {
                    $p = $c.Range.Paragraphs.Item($i)
                    try {
                        if ($p.Format.PageBreakBefore -ne 0) {
                            if (-not ($protectFirst -and $i -eq 1)) {
                                $p.Format.PageBreakBefore = 0
                                $removed++
                            }
                        }
                    } catch {}

                    # 手工插入的分页符（^m）逐字符删除；只删分页符，不动其它字符。
                    $chars = $p.Range.Characters
                    for ($ci = $chars.Count; $ci -ge 1; $ci--) {
                        try {
                            $ch = $chars.Item($ci)
                            if ($ch.Text -match "`f") {
                                $ch.Delete() | Out-Null
                                $removed++
                            }
                        } catch {}
                    }
                } catch {}
            }
        }
    }
    return $removed
}

function Fix-SplitLabelRows($doc) {
    # 行首标签列是竖排文字时，如果这一行在页面底部只占极矮的一条就被拆到下一页，
    # 竖排标签在碎片里排不下，会被渲染成横排且从右往左读（“总结”变成“结 总”）。
    # 这类行改为整行从新页开始，避免竖排标签被压坏。
    $changed = 0
    try { $doc.Repaginate() } catch {}
    $usable = $doc.PageSetup.PageHeight - $doc.PageSetup.TopMargin - $doc.PageSetup.BottomMargin
    if ($usable -le 0) { return 0 }

    foreach ($t in $doc.Tables) {
        for ($ri = 1; $ri -le $t.Rows.Count; $ri++) {
            try {
                $row = $t.Rows.Item($ri)
                $labelCell = $row.Cells.Item(1)
                # 横排标签列不会被压坏，不需要处理
                if ($labelCell.Range.Orientation -eq 0) { continue }

                $firstPara = $labelCell.Range.Paragraphs.Item(1)
                if ($firstPara.Format.PageBreakBefore -ne 0) { continue }

                # 竖排标签需要的高度按字数估算：字数×约15磅，再留一点余量；
                # 剩余空间不够放标签就整行推到新页。阈值按标签长度取，避免误推造成大片空白。
                $labelText = ($labelCell.Range.Text -replace "[`r`n`t `f\x07]", "")
                $need = [math]::Max(120, (($labelText.Length) * 15) + 40)

                $top = $firstPara.Range.Information(6)
                $remain = $doc.PageSetup.PageHeight - $doc.PageSetup.BottomMargin - $top
                if ($remain -lt $need) {
                    $firstPara.Format.PageBreakBefore = -1
                    $changed++
                    try { $doc.Repaginate() } catch {}
                }
            } catch {}
        }
    }
    return $changed
}

function Remove-EmptyShapes($doc) {
    # 残留的空文本框会在页面上占位并干扰分页；内容为空且不含图片的直接删除。
    $removed = 0
    for ($si = $doc.Shapes.Count; $si -ge 1; $si--) {
        try {
            $s = $doc.Shapes.Item($si)
            $text = $null
            try { $text = $s.TextFrame.TextRange.Text } catch { continue }   # 没有文本框的图形（如图片）一律不动
            if ($null -eq $text) { continue }
            $visible = $text -replace "[`r`n`t `f\x07]", ""
            if (-not [string]::IsNullOrWhiteSpace($visible)) { continue }

            $hasPic = $false
            try { $hasPic = ($s.TextFrame.TextRange.InlineShapes.Count -gt 0) } catch {}
            if ($hasPic) { continue }

            $s.Delete() | Out-Null
            $removed++
        } catch {}
    }
    return $removed
}
function Optimize-KeepWithNext($doc) {
    # 只用“与下段同页”把标题和它的正文/截图绑在一起。
    # 不再插入段前分页：表格内强制分页会把整段内容推到下一页，直接造成半页空白。
    $changed = 0
    foreach ($t in $doc.Tables) {
        $seen = @{}
        foreach ($c in @($t.Range.Cells)) {
            $key = ""
            try { $key = [string]$c.Range.Start } catch { continue }
            if ($seen.ContainsKey($key)) { continue }
            $seen[$key] = $true

            $isSummary = $false
            try {
                $row = $c.RowIndex
                $label = $t.Rows.Item($row).Cells.Item(1).Range.Text -replace "[`r`n`t `f\x07]", ""
                $isSummary = ($label -eq "总结" -and $c.ColumnIndex -gt 1)
            } catch {}
            $summaryHeader = $isSummary

            for ($i = 1; $i -le $c.Range.Paragraphs.Count; $i++) {
                try {
                    $p = $c.Range.Paragraphs.Item($i)
                    $plain = ($p.Range.Text -replace "[`r`n`t`f\x07]", "").Trim()
                    $keep = $summaryHeader
                    if ($plain -match "^(场景\s*[0-9一二三四五六七八九十]|环境挂载|代码文本)") { $keep = $true }
                    if ($keep) {
                        $p.Format.KeepWithNext = -1
                        $changed++
                    }
                    if ($summaryHeader -and $plain -eq "代码文本") { $summaryHeader = $false }
                } catch {}
            }
        }
    }

    return $changed
}

function Optimize-PicturesInRange($range, [double]$fallbackWidth) {
    $changed = 0
    for ($i = 1; $i -le $range.InlineShapes.Count; $i++) {
        try {
            $pic = $range.InlineShapes.Item($i)
            $maxWidth = $fallbackWidth
            try {
                if ($pic.Range.Cells.Count -gt 0) {
                    $cellWidth = $pic.Range.Cells.Item(1).Width - 12
                    if ($cellWidth -ge 80 -and $cellWidth -lt 10000) {
                        $maxWidth = [math]::Min($maxWidth, $cellWidth)
                    }
                }
            } catch {}
            if ($maxWidth -lt 80) { $maxWidth = $fallbackWidth }
            if ($pic.Width -gt $maxWidth) {
                $ratio = $maxWidth / $pic.Width
                $pic.LockAspectRatio = -1
                $pic.Width = $maxWidth
                $pic.Height = $pic.Height * $ratio
                $changed++
            }
            $p = $pic.Range.Paragraphs.Item(1)
            $plain = ($p.Range.Text -replace "[`r`n`t`f\x07]", "").Trim()
            if ([string]::IsNullOrWhiteSpace($plain)) { $p.Alignment = 1 }
        } catch {}
    }
    return $changed
}

function Optimize-TextBoxesAndPictures($doc, [double]$avail) {
    $changed = 0
    $pageHeight = $doc.PageSetup.PageHeight - $doc.PageSetup.TopMargin - $doc.PageSetup.BottomMargin
    $changed += Optimize-PicturesInRange ($doc.Content) ($avail - 32)

    for ($si = 1; $si -le $doc.Shapes.Count; $si++) {
        try {
            $s = $doc.Shapes.Item($si)
            if ($s.Type -ne 17 -or $s.Width -lt 40) { continue }
            try { $s.WrapFormat.Type = 4 } catch {}
            if ($s.Width -gt $avail) { $s.Width = $avail }
            try { $s.TextFrame.WordWrap = -1 } catch {}
            try { $s.TextFrame.AutoSize = 1 } catch {}
            $changed += Optimize-PicturesInRange ($s.TextFrame.TextRange) ($s.Width - 14)
            for ($pi = 1; $pi -le $s.TextFrame.TextRange.Paragraphs.Count; $pi++) {
                try {
                    $p = $s.TextFrame.TextRange.Paragraphs.Item($pi)
                    $p.Format.SpaceBefore = 0
                    $p.Format.SpaceAfter = 3
                    $p.Format.LineSpacingRule = 5
                    $p.Format.LineSpacing = 13.8
                } catch {}
            }
            # 自动高度失效时，避免文本框固定撑满整页；高度上限仍保留完整页面可用区。
            if ($s.Height -gt $pageHeight) {
                $s.TextFrame.AutoSize = 1
            }
            $changed++
        } catch {}
    }
    return $changed
}

function Balance-TextBoxPagination($doc) {
    # 文本框仅差少量空间就能接到前页时，前后截图同步小幅等比缩小。
    # 最大缩小25%，避免为了凑页把截图压到看不清。
    $changed = 0
    try { $doc.Repaginate() } catch {}
    for ($si = 1; $si -le $doc.Shapes.Count; $si++) {
        try {
            $s = $doc.Shapes.Item($si)
            if ($s.Type -ne 17 -or $s.Width -lt 40) { continue }
            if ($s.Anchor.Start -lt 2) { continue }
            $prev = $doc.Range(0, $s.Anchor.Start - 1)
            $shapePage = $s.Anchor.Information(3)
            $prevPage = $prev.Information(3)
            if ($shapePage -ne ($prevPage + 1)) { continue }

            $remaining = $doc.PageSetup.PageHeight - $doc.PageSetup.BottomMargin - $prev.Information(6) - 16
            $deficit = $s.Height - $remaining
            if ($deficit -le 0 -or $remaining -lt 220) { continue }

            $pics = @()
            for ($pi = 1; $pi -le $s.TextFrame.TextRange.InlineShapes.Count; $pi++) {
                $pics += $s.TextFrame.TextRange.InlineShapes.Item($pi)
            }
            for ($pi = $doc.InlineShapes.Count; $pi -ge 1; $pi--) {
                $candidate = $doc.InlineShapes.Item($pi)
                if ($candidate.Range.End -le $s.Anchor.Start -and $candidate.Range.Information(3) -eq $prevPage) {
                    $pics += $candidate
                    break
                }
            }
            $totalHeight = 0.0
            foreach ($pic in $pics) { $totalHeight += $pic.Height }
            if ($totalHeight -le 0) { continue }

            $ratio = 1 - (($deficit + 4) / $totalHeight)
            if ($ratio -lt 0.75 -or $ratio -ge 1) { continue }
            foreach ($pic in $pics) {
                $oldWidth = $pic.Width
                $oldHeight = $pic.Height
                $pic.LockAspectRatio = -1
                $pic.Width = $oldWidth * $ratio
                $pic.Height = $oldHeight * $ratio
            }
            try { $s.TextFrame.AutoSize = 1 } catch {}
            $changed++
            try { $doc.Repaginate() } catch {}
        } catch {}
    }
    return $changed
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
        # 每次处理前都重新备份当前状态：旧的 .bak 先挪成 .bak.1，避免二次处理时备份被覆盖。
        $bak = $path + ".bak"
        if (Test-Path -LiteralPath $bak) {
            try { Move-Item -LiteralPath $bak -Destination ($path + ".bak.1") -Force -ErrorAction SilentlyContinue } catch {}
        }
        Copy-Item -LiteralPath $path -Destination $bak -Force -ErrorAction Stop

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

            # 只有能读出真实列宽时才判断总宽；自动列宽的回读值 9999999 不参与判断。
            $widthBad = $false
            if (($w -lt 10000) -and (($w -lt ($avail - 2)) -or ($w -gt ($avail + 15)))) { $widthBad = $true }

            # 保留模板原有列宽，禁止 WPS 随文字或图片重新挤压各列。
            $tableChanged = $false
            if ($t.AllowAutoFit) {
                $t.AllowAutoFit = $false
                $tableChanged = $true
            }

            # 只有表格总宽明显异常时才调整总宽，不重新分配每一列的宽度。
            if ($widthBad) {
                try { $t.PreferredWidthType = 3 } catch {}
                $t.PreferredWidth = [math]::Round($avail, 1)
                $tableChanged = $true
            }

            # 必须逐行处理：整表统一写入可能保留个别行的固定/最小行高或禁止跨页设置。
            for ($ri = 1; $ri -le $t.Rows.Count; $ri++) {
                $r = $t.Rows.Item($ri)
                try {
                    if (($r.HeightRule -ne 0) -or ($r.Height -ne 0)) {
                        $r.HeightRule = 0
                        $r.Height = 0
                        $tableChanged = $true
                    }
                } catch {}
                try {
                    if ($r.AllowBreakAcrossPages -eq 0) {
                        $r.AllowBreakAcrossPages = -1
                        $tableChanged = $true
                    }
                } catch {}
            }

            # 单元格内容顶端对齐；不碰段落字体、缩进和行距。
            try { $t.Range.Cells.VerticalAlignment = 0 } catch {}

            if ($tableChanged) { $fixed++ } else { $already++ }
        }

        # 先清理异常空白，再统一段落、代码、图片和文本框布局。
        $alignFixed = 0
        try { $alignFixed = Normalize-InputParagraphs $doc } catch {}
        $blankRemoved = 0
        $breakRemoved = 0
        $forcedRemoved = 0
        $emptyShapeRemoved = 0
        $convertedTextBoxes = 0
        $spacingFixed = 0
        $codeFixed = 0
        $keepFixed = 0
        $layoutFixed = 0
        $balanceFixed = 0
        try { $blankRemoved = Remove-TrailingBlankParagraphs $doc } catch {}
        try { $breakRemoved = Remove-TextBoxPageBreaks $doc } catch {}
        try { $convertedTextBoxes = Convert-ResultTextBoxesToTable $doc } catch {}
        try { $forcedRemoved = Remove-ForcedBreaksInTables $doc } catch {}
        try { $emptyShapeRemoved = Remove-EmptyShapes $doc } catch {}
        try { $spacingFixed = Optimize-BodySpacing $doc } catch {}
        try { $codeFixed = Optimize-CodeBlocks $doc } catch {}
        try { $keepFixed = Optimize-KeepWithNext $doc } catch {}
        try { $layoutFixed = Optimize-TextBoxesAndPictures $doc $avail } catch {}
        try { $balanceFixed = Balance-TextBoxPagination $doc } catch {}
        $splitFixed = 0
        try { $splitFixed = Fix-SplitLabelRows $doc } catch {}

        $doc.Save()
        Say ("  - {0}: 共 {1} 个表格，修复 {2} 个，原本就合规 {3} 个" -f $name, $tcount, $fixed, $already)
        if ($alignFixed -gt 0) { Say ("  - {0}: 修正了 {1} 个正文输入段落的对齐方式" -f $name, $alignFixed) }
        if ($blankRemoved -gt 0) { Say ("  - {0}: 清理了 {1} 个单元格末尾多余空段" -f $name, $blankRemoved) }
        if ($breakRemoved -gt 0) { Say ("  - {0}: 移除了 {1} 个文本框前多余分页符" -f $name, $breakRemoved) }
        if ($forcedRemoved -gt 0) { Say ("  - {0}: 清除了 {1} 处表格内强制分页，消除页尾大片空白" -f $name, $forcedRemoved) }
        if ($emptyShapeRemoved -gt 0) { Say ("  - {0}: 删除了 {1} 个残留空文本框" -f $name, $emptyShapeRemoved) }
        if ($convertedTextBoxes -gt 0) { Say ("  - {0}: 将 {1} 个实验结果文本框移回表格，避免浮动分页留白" -f $name, $convertedTextBoxes) }
        if ($spacingFixed -gt 0) { Say ("  - {0}: 优化了 {1} 个正文段落的间距" -f $name, $spacingFixed) }
        if ($codeFixed -gt 0) { Say ("  - {0}: 压缩并规范了 {1} 个代码段落" -f $name, $codeFixed) }
        if ($keepFixed -gt 0) { Say ("  - {0}: 处理了 {1} 处标题与后续内容的同页衔接" -f $name, $keepFixed) }
        if ($layoutFixed -gt 0) { Say ("  - {0}: 优化了 {1} 处图片或文本框布局" -f $name, $layoutFixed) }
        if ($balanceFixed -gt 0) { Say ("  - {0}: 微调了 {1} 处图文分页衔接，减少页尾留白" -f $name, $balanceFixed) }
        if ($splitFixed -gt 0) { Say ("  - {0}: 让 {1} 个竖排标签行整行从新页开始，避免标签被压成倒序" -f $name, $splitFixed) }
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

    # 产出副本旁边的 .bak / .bak.1 一律清掉，不留垃圾
    foreach ($ext in @(".bak", ".bak.1")) {
        $obak = $outPath + $ext
        if (Test-Path -LiteralPath $obak) { Remove-Item -LiteralPath $obak -Force -ErrorAction SilentlyContinue }
    }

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
    if (-not (Test-Path -LiteralPath $dir)) { Say ("监控目录不存在: " + $dir); exit 1 }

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
Say "原文件已备份为 原名.bak（再次处理时旧备份会变为 原名.bak.1），确认无误后可自行删除"
Write-Host ""
Write-Host ("Done. 日志: " + $LogPath)
