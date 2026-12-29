<#
.SYNOPSIS
    從星鴻社宅網站專案（HTML/JS）自動萃取業務知識，產出乾淨的 Markdown 檔案至 notebooklm_docs/。
.DESCRIPTION
    本腳本僅使用 Windows 內建 PowerShell 5.1 與 .NET，無須安裝 Python 或 Node.js。
    每次更新網站內容後，執行此腳本（或雙擊「更新NotebookLM知識庫.bat」）即可同步更新所有 .md 檔。
#>

$ErrorActionPreference = 'Stop'

$RootDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$OutDir  = Join-Path $RootDir 'notebooklm_docs'
$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)

if (-not (Test-Path $OutDir)) {
    New-Object System.IO.DirectoryInfo($OutDir) | Out-Null
    New-Item -ItemType Directory -Path $OutDir -Force | Out-Null
}

function Read-Utf8File([string]$RelativePath) {
    $full = Join-Path $RootDir $RelativePath
    if (-not (Test-Path $full)) {
        throw "找不到檔案：$full"
    }
    return [System.IO.File]::ReadAllText($full, [System.Text.Encoding]::UTF8)
}

function Write-Utf8File([string]$FileName, [string]$Text) {
    $full = Join-Path $OutDir $FileName
    $clean = ($Text -replace "`r`n", "`n").Trim() + "`n"
    [System.IO.File]::WriteAllText($full, $clean, $Utf8NoBom)
    Write-Host "已產出：notebooklm_docs\$FileName" -ForegroundColor Green
}

function Decode-Html([string]$s) {
    if ([string]::IsNullOrEmpty($s)) { return '' }
    return [System.Net.WebUtility]::HtmlDecode($s)
}

function Clean-InlineHtml([string]$html) {
    if ([string]::IsNullOrEmpty($html)) { return '' }
    $s = $html
    $s = [regex]::Replace($s, '<!--[\s\S]*?-->', '')
    $s = [regex]::Replace($s, '<script[\s\S]*?</script>', '', 'IgnoreCase')
    $s = [regex]::Replace($s, '<style[\s\S]*?</style>', '', 'IgnoreCase')
    $s = [regex]::Replace($s, '<svg[\s\S]*?</svg>', '', 'IgnoreCase')
    $s = [regex]::Replace($s, '<button[^>]*class="[^"]*(?:btn-copy|copy-btn)[^"]*"[^>]*>[\s\S]*?</button>', '', 'IgnoreCase')
    $s = [regex]::Replace($s, '<div[^>]*class="image-placeholder"[^>]*>[\s\S]*?</div>', '', 'IgnoreCase')
    $s = [regex]::Replace($s, '<i[^>]*>[\s\S]*?</i>', '', 'IgnoreCase')
    $s = [regex]::Replace($s, '<img[^>]*>', '', 'IgnoreCase')

    # 外部連結轉 Markdown，內部錨點或圖片連結僅留文字
    $s = [regex]::Replace($s, '<a\b[^>]*href="([^"]*)"[^>]*>([\s\S]*?)</a>', {
        param($m)
        $href = $m.Groups[1].Value.Trim()
        $label = [regex]::Replace($m.Groups[2].Value, '<[^>]+>', '').Trim()
        $label = Decode-Html $label
        if ($href -match '^https?://') {
            if ($label) { return "[$label]($href)" }
            return $href
        }
        return $label
    }, 'IgnoreCase')

    $s = [regex]::Replace($s, '<br\s*/?>', "`n", 'IgnoreCase')
    $s = [regex]::Replace($s, '<code[^>]*>([\s\S]*?)</code>', {
        param($m)
        $inner = Decode-Html ([regex]::Replace($m.Groups[1].Value, '<[^>]+>', '').Trim())
        return ('`' + $inner + '`')
    }, 'IgnoreCase')
    $s = [regex]::Replace($s, '<(?:strong|b)[^>]*>([\s\S]*?)</(?:strong|b)>', {
        param($m)
        $inner = [regex]::Replace($m.Groups[1].Value, '<[^>]+>', '').Trim()
        if (-not $inner) { return '' }
        return "**$inner**"
    }, 'IgnoreCase')
    $s = [regex]::Replace($s, '<em[^>]*>([\s\S]*?)</em>', {
        param($m)
        $inner = [regex]::Replace($m.Groups[1].Value, '<[^>]+>', '').Trim()
        if (-not $inner) { return '' }
        return "*$inner*"
    }, 'IgnoreCase')

    $s = [regex]::Replace($s, '<span[^>]*class="badge-[^"]*"[^>]*>([\s\S]*?)</span>', {
        param($m)
        $inner = ([regex]::Replace($m.Groups[1].Value, '<[^>]+>', '')).Trim()
        if (-not $inner) { return '' }
        return "【$inner】"
    }, 'IgnoreCase')

    $s = [regex]::Replace($s, '<[^>]+>', '')
    $s = Decode-Html $s
    $s = $s -replace "`r`n", "`n"
    # 每行清理多餘縮排空白，保留換行結構
    $lines = $s -split "`n" | ForEach-Object { ($_ -replace '[ \t]{2,}', ' ').Trim() }
    return (($lines -join "`n") -replace "`n{3,}", "`n`n").Trim()
}

function Convert-ListHtmlToMd([string]$ulHtml, [int]$indentLevel = 0) {
    $out = New-Object System.Collections.Generic.List[string]
    $pos = 0
    $len = $ulHtml.Length
    $liPattern = [regex]'<li([^>]*)>'
    while ($pos -lt $len) {
        $m = $liPattern.Match($ulHtml, $pos)
        if (-not $m.Success) { break }
        $attrs = $m.Groups[1].Value
        $startInner = $m.Index + $m.Length
        # 尋找對應閉合 </li>（支援巢狀 <ul><li>）
        $depth = 1
        $scan = $startInner
        $endInner = $len
        $tagRegex = [regex]'<(/?)(li)\b[^>]*>'
        while ($depth -gt 0 -and $scan -lt $len) {
            $tm = $tagRegex.Match($ulHtml, $scan)
            if (-not $tm.Success) { break }
            if ($tm.Groups[1].Value -eq '/') {
                $depth--
                if ($depth -eq 0) { $endInner = $tm.Index }
            } else {
                $depth++
            }
            $scan = $tm.Index + $tm.Length
        }
        $liInner = $ulHtml.Substring($startInner, $endInner - $startInner)
        $pos = $scan

        $onlyTag = ''
        if ($attrs -match 'data-only="lease"') { $onlyTag = '（僅招租件）' }
        elseif ($attrs -match 'data-only="direct"') { $onlyTag = '（僅直媒件）' }

        # 拆出巢狀 <ul ...>...</ul> 與 <div class="alert-box..."> / <div class="copy-block">
        $subLists = New-Object System.Collections.Generic.List[string]
        $work = $liInner
        $ulOpenRx = [regex]'<ul\b[^>]*>'
        while ($true) {
            $um = $ulOpenRx.Match($work)
            if (-not $um.Success) { break }
            $uDepth = 1
            $uScan = $um.Index + $um.Length
            $uEnd = $work.Length
            $uTagRx = [regex]'<(/?)ul\b[^>]*>'
            while ($uDepth -gt 0 -and $uScan -lt $work.Length) {
                $utm = $uTagRx.Match($work, $uScan)
                if (-not $utm.Success) { break }
                if ($utm.Groups[1].Value -eq '/') {
                    $uDepth--
                    if ($uDepth -eq 0) { $uEnd = $utm.Index + $utm.Length }
                } else {
                    $uDepth++
                }
                $uScan = $utm.Index + $utm.Length
            }
            $subUl = $work.Substring($um.Index, $uEnd - $um.Index)
            $subLists.Add((Convert-ListHtmlToMd $subUl ($indentLevel + 1)))
            $work = $work.Remove($um.Index, $uEnd - $um.Index)
        }

        $copyBlocks = New-Object System.Collections.Generic.List[string]
        $work = [regex]::Replace($work, '<div[^>]*class="copy-block"[^>]*>([\s\S]*?)</div>', {
            param($cm)
            $rawCopy = $cm.Groups[1].Value
            $rawCopy = [regex]::Replace($rawCopy, '<button[^>]*>[\s\S]*?</button>', '', 'IgnoreCase')
            $rawCopy = [regex]::Replace($rawCopy, '<br\s*/?>', "`n", 'IgnoreCase')
            $rawCopy = [regex]::Replace($rawCopy, '<[^>]+>', '')
            $rawCopy = (Decode-Html $rawCopy).Trim()
            $copyBlocks.Add($rawCopy)
            return ''
        }, 'IgnoreCase')

        $alertBlocks = New-Object System.Collections.Generic.List[string]
        $work = [regex]::Replace($work, '<div[^>]*class="alert-box[^"]*"[^>]*>([\s\S]*?)</div>', {
            param($am)
            $alertBlocks.Add((Clean-InlineHtml $am.Groups[1].Value))
            return ''
        }, 'IgnoreCase')

        $mainText = Clean-InlineHtml $work
        $indent = '  ' * $indentLevel
        if ($mainText) {
            $firstLine, $restLines = $mainText -split "`n", 2
            $out.Add("$indent- $firstLine$onlyTag")
            if ($restLines) {
                foreach ($rl in ($restLines -split "`n")) {
                    if ($rl.Trim()) { $out.Add("$indent  $($rl.Trim())") }
                }
            }
        }
        foreach ($ab in $alertBlocks) {
            if ($ab) {
                $out.Add("$indent  > 提醒：")
                foreach ($al in ($ab -split "`n")) {
                    $out.Add("$indent  > $al")
                }
            }
        }
        foreach ($sl in $subLists) {
            if ($sl) { $out.Add($sl) }
        }
        foreach ($cb in $copyBlocks) {
            if ($cb) {
                $out.Add("$indent  ``````text")
                foreach ($cl in ($cb -split "`n")) {
                    $out.Add("$indent  $cl")
                }
                $out.Add("$indent  ``````")
            }
        }
    }
    return ($out -join "`n")
}

function Find-MatchingDiv([string]$html, [int]$divStartIndex) {
    $tagRx = [regex]'<(/?)div\b[^>]*>'
    $depth = 0
    $scan = $divStartIndex
    while ($scan -lt $html.Length) {
        $m = $tagRx.Match($html, $scan)
        if (-not $m.Success) { break }
        if ($m.Groups[1].Value -eq '/') {
            $depth--
            if ($depth -eq 0) {
                return $html.Substring($divStartIndex, ($m.Index + $m.Length) - $divStartIndex)
            }
        } else {
            $depth++
        }
        $scan = $m.Index + $m.Length
    }
    return ''
}

function Get-TextById([string]$html, [string]$id) {
    $m = [regex]::Match($html, "<(?:div|pre|span)\b[^>]*\bid=""$id""[^>]*>", 'IgnoreCase')
    if (-not $m.Success) { return '' }
    $tag = if ($m.Value -match '^<pre') { 'pre' } elseif ($m.Value -match '^<span') { 'span' } else { 'div' }
    if ($tag -eq 'div') {
        $block = Find-MatchingDiv $html $m.Index
        $inner = $block.Substring($m.Length, $block.Length - $m.Length - 6)
    } else {
        $endM = [regex]::Match($html.Substring($m.Index + $m.Length), "</$tag>", 'IgnoreCase')
        if (-not $endM.Success) { return '' }
        $inner = $html.Substring($m.Index + $m.Length, $endM.Index)
    }
    $inner = [regex]::Replace($inner, '<button[^>]*>[\s\S]*?</button>', '', 'IgnoreCase')
    $inner = [regex]::Replace($inner, '<br\s*/?>', "`n", 'IgnoreCase')
    $inner = [regex]::Replace($inner, '<[^>]+>', '')
    return (Decode-Html $inner).Trim()
}

# ═══════════════════════════════════════════════════════
# 1. 匯出 01_新人業績地圖與案件流程.md（來源：quest.html）
# ═══════════════════════════════════════════════════════
function Export-QuestDoc {
    $html = Read-Utf8File 'quest.html'
    $sb = New-Object System.Text.StringBuilder

    [void]$sb.AppendLine('# 星鴻新人業績地圖與案件流程（32 天實戰路線）')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('> 資料來源：`quest.html`｜適用對象：星鴻包租代管業務同仁')
    [void]$sb.AppendLine('> 核心標語：結訓後 **32 天**，從零到第一張合約完成｜唯一信條：「誠信」')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('## 案件類型說明')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('- **招租件**：還沒有房客，需走完整 STEP 01～10（含刊登招租廣告與帶看篩選租客）。')
    [void]$sb.AppendLine('- **直媒件**：屋主已有房客，免帶看，略過 STEP 04（刊登招租廣告）與 STEP 05（帶看並篩選租客），STEP 03 確認條件後直接跳至 STEP 06 並走「直媒前置」檢核。')
    [void]$sb.AppendLine('')

    # 解析 STEP 1..10
    $stepRx = [regex]'<div class="step-card[^"]*" id="step(\d+)"([^>]*)>'
    $stepMatches = $stepRx.Matches($html)
    foreach ($sm in $stepMatches) {
        $num = $sm.Groups[1].Value
        $stepAttrs = $sm.Groups[2].Value
        $onlyNote = ''
        if ($stepAttrs -match 'data-only="lease"') { $onlyNote = '（僅招租件）' }
        elseif ($stepAttrs -match 'data-only="direct"') { $onlyNote = '（僅直媒件）' }

        $cardHtml = Find-MatchingDiv $html $sm.Index
        $day = if ($cardHtml -match '<div class="step-day">([\s\S]*?)</div>') { Clean-InlineHtml $Matches[1] } else { "STEP $num" }
        $title = if ($cardHtml -match '<div class="step-title">([\s\S]*?)</div>') { Clean-InlineHtml $Matches[1] } else { '' }
        $concept = if ($cardHtml -match '<div class="concept-box">([\s\S]*?)</div>') { Clean-InlineHtml $Matches[1] } else { '' }

        [void]$sb.AppendLine("## $day — $title$onlyNote")
        [void]$sb.AppendLine('')
        if ($concept) {
            [void]$sb.AppendLine("**關卡重點：** $concept")
            [void]$sb.AppendLine('')
        }

        # 直媒前置區塊
        $subMatch = [regex]::Match($cardHtml, '<div class="sub-block"[^>]*>')
        if ($subMatch.Success) {
            $subBlock = Find-MatchingDiv $cardHtml $subMatch.Index
            [void]$sb.AppendLine('### 直媒前置：先確認原房客（僅直媒件）')
            [void]$sb.AppendLine('')
            $subUl = [regex]::Match($subBlock, '<ul class="checklist"[^>]*>([\s\S]*?)</ul>')
            if ($subUl.Success) {
                [void]$sb.AppendLine((Convert-ListHtmlToMd $subUl.Value 0))
                [void]$sb.AppendLine('')
            }
            $subAlerts = [regex]::Matches($subBlock, '<div class="alert-box[^"]*"[^>]*>([\s\S]*?)</div>')
            foreach ($sa in $subAlerts) {
                foreach ($line in ((Clean-InlineHtml $sa.Groups[1].Value) -split "`n")) {
                    [void]$sb.AppendLine("> $line")
                }
                [void]$sb.AppendLine('')
            }
            $cardWithoutSub = $cardHtml.Remove($subMatch.Index, $subBlock.Length)
        } else {
            $cardWithoutSub = $cardHtml
        }

        # 主執行檢核清單
        $mainUl = [regex]::Match($cardWithoutSub, '<ul class="checklist"[^>]*>([\s\S]*?)</ul>')
        if ($mainUl.Success) {
            [void]$sb.AppendLine('### 執行檢核清單')
            [void]$sb.AppendLine('')
            [void]$sb.AppendLine((Convert-ListHtmlToMd $mainUl.Value 0))
            [void]$sb.AppendLine('')
        }

        # Alert boxes
        $alerts = [regex]::Matches($cardWithoutSub, '<div class="alert-box[^"]*"[^>]*>([\s\S]*?)</div>')
        foreach ($al in $alerts) {
            $txt = Clean-InlineHtml $al.Groups[1].Value
            if ($txt) {
                foreach ($line in ($txt -split "`n")) {
                    [void]$sb.AppendLine("> $line")
                }
                [void]$sb.AppendLine('')
            }
        }

        # 任務資源連結（只保留有文字標題或外部連結）
        $resLinks = [regex]::Matches($cardWithoutSub, '<a[^>]*class="res-btn[^"]*"[^>]*href="([^"]*)"[^>]*>[\s\S]*?<span class="rt">([\s\S]*?)</span>[\s\S]*?</a>')
        if ($resLinks.Count -gt 0) {
            [void]$sb.AppendLine('### 任務資源與參考連結')
            [void]$sb.AppendLine('')
            foreach ($rl in $resLinks) {
                $href = $rl.Groups[1].Value.Trim()
                $rt = Clean-InlineHtml $rl.Groups[2].Value
                if ($href -match '^https?://') {
                    [void]$sb.AppendLine("- $rt ：$href")
                } else {
                    [void]$sb.AppendLine("- $rt（站內對應頁面：``$href``）")
                }
            }
            [void]$sb.AppendLine('')
        }

        # 完成條件
        if ($cardWithoutSub -match '<div class="goal-box">([\s\S]*?)</div>') {
            $goal = Clean-InlineHtml $Matches[1]
            [void]$sb.AppendLine("**$goal**")
            [void]$sb.AppendLine('')
        }
    }

    # 本案收件清單規則（從 JS DOC_GROUPS & DOC_RULES 擷取）
    [void]$sb.AppendLine('## 本案收件清單條件總表（依案件條件動態收件項目）')
    [void]$sb.AppendLine('')
    $groupsLine = if ($html -match "const DOC_GROUPS\s*=\s*\[([^\]]+)\]") { $Matches[1] } else { '' }
    $groupNames = @()
    if ($groupsLine) {
        $groupNames = [regex]::Matches($groupsLine, "'([^']+)'") | ForEach-Object { $_.Groups[1].Value }
    }
    $condMap = @{
        "c.tax === 'ok'"       = '有當年度房屋稅單時'
        "c.tax === 'lost'"     = '找不到房屋稅單時'
        "c.tax === 'exempt'"   = '免稅、沒有繳納證明時'
        "c.tax === 'newhouse'" = '新屋或當年度過戶時'
        "c.tax === 'biz'"      = '稅單為營業用或非住非營時'
        "c.co"                 = '房子有多位所有權人（共有）時'
        "c.agent"              = '由代理人出面時'
        "m === 'lease'"        = '僅招租件'
        "m === 'direct'"       = '僅直媒件'
        "c.cotenant"           = '共同承租（多位承租人）時'
        "c.split"              = '配偶或未成年子女不同戶籍時'
        "c.foreign"            = '有外籍配偶時'
        "c.payee"              = '租補使用非本人帳戶時'
        "c.preg"               = '弱勢身分：懷孕第二胎時'
        "c.disab"              = '弱勢身分：身心障礙時'
        "c.low"                = '弱勢身分：低收／中低收入戶時'
        "c.single"             = '弱勢身分：特殊境遇家庭時'
        "c.elder"              = '弱勢身分：滿 65 歲時'
        "c.aborig"             = '弱勢身分：原住民時'
        "c.plan === 'bao'"     = '方案為「包租」時'
        "c.plan === 'bao' && c.six === 'full'" = '包租且具完整六個月轉帳證明時'
        "c.plan === 'bao' && c.six === 'part'" = '包租且缺部分月份或信任租 C 含以下時'
        "c.plan === 'bao' && c.six === 'none'" = '包租且完全無法提供六個月轉帳證明時'
        "c.plan === 'dai' && c.oneyear"        = '代管一年期時'
    }

    if ($html -match 'const DOC_RULES\s*=\s*\[([\s\S]*?)\];') {
        $rulesBlock = $Matches[1]
        $ruleRx = [regex]"\{\s*id:\s*'[^']+',\s*g:\s*(\d+),\s*t:\s*'((?:\\'|[^'])*)'(?:,\s*w:\s*(?:\([^)]*\)|c)\s*=>\s*([^}]+))?\s*\}"
        $ruleMatches = $ruleRx.Matches($rulesBlock)
        for ($gi = 0; $gi -lt $groupNames.Count; $gi++) {
            [void]$sb.AppendLine("### $($groupNames[$gi])")
            [void]$sb.AppendLine('')
            foreach ($rm in $ruleMatches) {
                if ([int]$rm.Groups[1].Value -ne $gi) { continue }
                $text = $rm.Groups[2].Value
                $condExpr = $rm.Groups[3].Value.Trim()
                $condLabel = if (-not $condExpr) { '必備文件' } elseif ($condMap.ContainsKey($condExpr)) { $condMap[$condExpr] } else { $condExpr }
                [void]$sb.AppendLine("- **[$condLabel]** $text")
            }
            [void]$sb.AppendLine('')
        }
    }

    # 常用工具（外部系統連結與提醒）
    if ($html -match '<section class="tools" id="tools">([\s\S]*?)</section>') {
        $toolsHtml = $Matches[1]
        [void]$sb.AppendLine('## 常用外部作業系統與查詢入口')
        [void]$sb.AppendLine('')
        $toolLinks = [regex]::Matches($toolsHtml, '<a class="tool ext"[^>]*href="([^"]+)"[^>]*>([\s\S]*?)</a>')
        foreach ($tl in $toolLinks) {
            $url = $tl.Groups[1].Value.Trim()
            $inner = $tl.Groups[2].Value
            $tt = if ($inner -match '<span class="tt">([\s\S]*?)</span>') { Clean-InlineHtml $Matches[1] } else { '' }
            $ts = if ($inner -match '<span class="ts">([\s\S]*?)</span>') { Clean-InlineHtml $Matches[1] } else { '' }
            $note = if ($ts) { "（$ts）" } else { '' }
            [void]$sb.AppendLine("- **$tt**$note：$url")
        }
        [void]$sb.AppendLine('')
    }

    Write-Utf8File '01_新人業績地圖與案件流程.md' $sb.ToString()
}

# ═══════════════════════════════════════════════════════
# 2. 匯出 02_業務開發話術與行銷表單資源.md（來源：download.html + quest.html 話術）
# ═══════════════════════════════════════════════════════
function Export-SalesResourcesDoc {
    $dlHtml = Read-Utf8File 'download.html'
    $qHtml  = Read-Utf8File 'quest.html'
    $sb = New-Object System.Text.StringBuilder

    [void]$sb.AppendLine('# 業務開發話術、信任租問卷與行銷表單資源')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('> 資料來源：`download.html`、`quest.html`｜適用對象：星鴻包租代管－彰一處 內部同仁')
    [void]$sb.AppendLine('')

    if ($dlHtml -match '<div class="welcome-box">([\s\S]*?)</div>') {
        [void]$sb.AppendLine('> ' + (Clean-InlineHtml $Matches[1] -replace "`n", "`n> "))
        [void]$sb.AppendLine('')
    }

    [void]$sb.AppendLine('## 一、電話開發話術模板')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('```text')
    [void]$sb.AppendLine((Get-TextById $dlHtml 'sc-phone'))
    [void]$sb.AppendLine('```')
    [void]$sb.AppendLine('')

    [void]$sb.AppendLine('## 二、加 LINE 後續追蹤話術（三段式）')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('### 第一段｜加 LINE 後立即發送')
    [void]$sb.AppendLine('```text')
    [void]$sb.AppendLine((Get-TextById $dlHtml 'sc-l1'))
    [void]$sb.AppendLine('```')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('### 第二段｜建立價值（房東福利）')
    [void]$sb.AppendLine('```text')
    [void]$sb.AppendLine((Get-TextById $dlHtml 'sc-l2'))
    [void]$sb.AppendLine('```')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('### 第三段｜引導互動')
    [void]$sb.AppendLine('```text')
    [void]$sb.AppendLine((Get-TextById $dlHtml 'sc-l3'))
    [void]$sb.AppendLine('```')
    [void]$sb.AppendLine('')

    [void]$sb.AppendLine('## 三、房東疑慮查證與官方得標名單')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('### 防呆查證話術')
    [void]$sb.AppendLine('```text')
    [void]$sb.AppendLine((Get-TextById $dlHtml 'sc-verify'))
    [void]$sb.AppendLine('```')
    [void]$sb.AppendLine('')
    $hurcVerify = [regex]::Match($dlHtml, '<a href="(https://www\.hurc\.org\.tw[^"]+)"[^>]*>([\s\S]*?)</a>')
    if ($hurcVerify.Success) {
        [void]$sb.AppendLine("- 國家住宅及都市更新中心【第五期】彰化縣得標名單官方網址：$($hurcVerify.Groups[1].Value)")
        [void]$sb.AppendLine('')
    }

    [void]$sb.AppendLine('## 四、信任租對話話術稿與租客預問表單')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('### 向房東說明「信任租」對話話術稿')
    [void]$sb.AppendLine('```text')
    [void]$sb.AppendLine((Get-TextById $qHtml 'trustScriptText'))
    [void]$sb.AppendLine('```')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('### 租客資訊預問表單')
    [void]$sb.AppendLine('```text')
    [void]$sb.AppendLine((Get-TextById $qHtml 'tenantTemplateText'))
    [void]$sb.AppendLine('```')
    [void]$sb.AppendLine('')

    # 行銷 DM 專區
    if ($dlHtml -match '<div id="dm-tab"[^>]*>([\s\S]*?)<!-- 選單三 -->') {
        $dmHtml = $Matches[1]
        [void]$sb.AppendLine('## 五、行銷 DM 下載專區')
        [void]$sb.AppendLine('')
        $dmCards = [regex]::Matches($dmHtml, '<div class="res-card">([\s\S]*?)</div>\s*(?=(?:<!--|<div class="res-card">|</div>))')
        # 使用穩定正則擷取每張 res-card 內的標題、說明與連結
        $cardRx = [regex]'<div class="res-title">([\s\S]*?)</div>\s*<div class="res-desc"[^>]*>([\s\S]*?)</div>\s*<a href="([^"]+)"'
        foreach ($cm in $cardRx.Matches($dmHtml)) {
            $t = Clean-InlineHtml $cm.Groups[1].Value
            $d = Clean-InlineHtml $cm.Groups[2].Value
            $u = $cm.Groups[3].Value.Trim()
            [void]$sb.AppendLine("- **$t**：$d")
            [void]$sb.AppendLine("  - 下載連結：$u")
        }
        [void]$sb.AppendLine('')
    }

    # 合約與委託書範本
    if ($dlHtml -match '<div id="doc-tab"[^>]*>([\s\S]*?)</div>\s*</div>\s*</div>') {
        $docHtml = $Matches[1]
        [void]$sb.AppendLine('## 六、合約與委託書範本下載專區')
        [void]$sb.AppendLine('')
        $cardRx = [regex]'<div class="res-title">([\s\S]*?)</div>\s*<div class="res-desc"[^>]*>([\s\S]*?)</div>\s*<a href="([^"]+)"'
        foreach ($cm in $cardRx.Matches($docHtml)) {
            $t = Clean-InlineHtml $cm.Groups[1].Value
            $d = Clean-InlineHtml $cm.Groups[2].Value
            $u = $cm.Groups[3].Value.Trim()
            [void]$sb.AppendLine("- **$t**：$d")
            [void]$sb.AppendLine("  - 下載連結：$u")
        }
        [void]$sb.AppendLine('')
    }

    Write-Utf8File '02_業務開發話術與行銷表單資源.md' $sb.ToString()
}

# ═══════════════════════════════════════════════════════
# 3. 匯出 03_收件審查規範與房東客資料範本.md（來源：index.html）
# ═══════════════════════════════════════════════════════
function Export-IntakeRulesDoc {
    $html = Read-Utf8File 'index.html'
    $sb = New-Object System.Text.StringBuilder

    [void]$sb.AppendLine('# 收件流程、審查規範與房東客資料範本')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('> 資料來源：`index.html`｜星鴻包租代管－彰一處 內部進件防呆指南')
    [void]$sb.AppendLine('')

    $cardRx = [regex]'<div class="card">\s*<div class="card-header[^>]*>[\s\S]*?<span>([\s\S]*?)</span>[\s\S]*?<div class="card-body">([\s\S]*?)</div>\s*</div>\s*</div>'
    # 改用 Find-MatchingDiv 精確擷取每張 .card，避免嵌套 div 截斷
    $cardOpenRx = [regex]'<div class="card">'
    foreach ($cm in $cardOpenRx.Matches($html)) {
        $cardHtml = Find-MatchingDiv $html $cm.Index
        $title = if ($cardHtml -match '<div class="icon-group">[\s\S]*?<span>([\s\S]*?)</span>') { Clean-InlineHtml $Matches[1] } else { '收件規範' }
        $bodyOpen = [regex]::Match($cardHtml, '<div class="card-body">')
        if (-not $bodyOpen.Success) { continue }
        $bodyDiv = Find-MatchingDiv $cardHtml $bodyOpen.Index
        # 取得首層 <ul ...>...</ul>
        $ulOpen = [regex]::Match($bodyDiv, '<ul\b[^>]*>')
        if (-not $ulOpen.Success) { continue }
        $ulHtml = $bodyDiv.Substring($ulOpen.Index, $bodyDiv.Length - $ulOpen.Index - 6)

        [void]$sb.AppendLine("## $title")
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine((Convert-ListHtmlToMd $ulHtml 0))
        [void]$sb.AppendLine('')
    }

    Write-Utf8File '03_收件審查規範與房東客資料範本.md' $sb.ToString()
}

# ═══════════════════════════════════════════════════════
# 4. 匯出 04_社宅收件拍照規範與熱水器滅火器指南.md（來源：photo.html）
# ═══════════════════════════════════════════════════════
function Export-PhotoGuideDoc {
    $html = Read-Utf8File 'photo.html'
    $sb = New-Object System.Text.StringBuilder

    [void]$sb.AppendLine('# 社宅收件拍照規範與指南（六大拍照要點）')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('> 資料來源：`photo.html`｜星鴻包租代管 六大拍照要點審核規範')
    [void]$sb.AppendLine('')

    $photoCardRx = [regex]'<div class="photo-card[^"]*"[^>]*id="card(\d+)"[^>]*>'
    foreach ($pm in $photoCardRx.Matches($html)) {
        $cardNum = $pm.Groups[1].Value
        $cardHtml = Find-MatchingDiv $html $pm.Index
        $cat = if ($cardHtml -match '<div class="card-cat">([\s\S]*?)</div>') { Clean-InlineHtml $Matches[1] } else { '' }
        $title = if ($cardHtml -match '<div class="card-title">([\s\S]*?)</div>') { Clean-InlineHtml $Matches[1] } else { "項目 $cardNum" }

        [void]$sb.AppendLine("## $title（$cat）")
        [void]$sb.AppendLine('')

        $ulMatch = [regex]::Match($cardHtml, '<ul class="rule-list">([\s\S]*?)</ul>')
        if ($ulMatch.Success) {
            [void]$sb.AppendLine((Convert-ListHtmlToMd $ulMatch.Value 0))
            [void]$sb.AppendLine('')
        }

        $alerts = [regex]::Matches($cardHtml, '<div class="alert-box[^"]*">([\s\S]*?)</div>')
        foreach ($al in $alerts) {
            $txt = Clean-InlineHtml $al.Groups[1].Value
            if ($txt) {
                foreach ($line in ($txt -split "`n")) {
                    [void]$sb.AppendLine("> $line")
                }
                [void]$sb.AppendLine('')
            }
        }

        # ITEM 4：滅火器 4 大拍法範例說明
        if ($cardNum -eq '4') {
            [void]$sb.AppendLine('### 滅火器拍照範例（4 大必拍角度）')
            [void]$sb.AppendLine('')
            $exRx = [regex]'<div style="font-size:11px;font-weight:900;[^"]*">([\s\S]*?)</div>\s*<div style="font-size:10px;[^"]*">([\s\S]*?)</div>([\s\S]*?)</div>\s*</div>'
            foreach ($em in $exRx.Matches($cardHtml)) {
                $exTitle = Clean-InlineHtml $em.Groups[1].Value
                $exDesc = Clean-InlineHtml $em.Groups[2].Value
                $exExtra = Clean-InlineHtml $em.Groups[3].Value
                $line = "- **$exTitle**：$exDesc"
                if ($exExtra) { $line += "（$exExtra）" }
                [void]$sb.AppendLine($line)
            }
            if ($cardHtml -match '📅 製造日期 ＋ 地址（5 張範本）[\s\S]*?<div style="font-size:10px;[^"]*margin-left:auto;">([\s\S]*?)</div>') {
                $note4 = Clean-InlineHtml $Matches[1]
                [void]$sb.AppendLine("- **📅 製造日期 ＋ 地址（5 張範本）**：$note4")
            }
            [void]$sb.AppendLine('')
        }

        # ITEM 5：從 shopeeData 解析熱水器三大類型 11 種情境拍法
        if ($cardNum -eq '5' -and $html -match 'const shopeeData\s*=\s*\{([\s\S]*?)\n\s*\};') {
            $sData = $Matches[1]
            [void]$sb.AppendLine('### 熱水器拍照標準圖卡（三大類型 · 11 種情境拍法）')
            [void]$sb.AppendLine('')
            [void]$sb.AppendLine('- 類型一：**☀️ 1. 室外（5 種拍法）**')
            [void]$sb.AppendLine('- 類型二：**🏠 2. 室內／強排（3 種拍法）**')
            [void]$sb.AppendLine('- 類型三：**⚡ 3. 電熱水器（3 種拍法：一般立式／天花板／太陽能）**')
            [void]$sb.AppendLine('')

            $entryRx = [regex]"(\d+)\s*:\s*\{\s*title:\s*'([^']+)',\s*img:\s*'[^']+',\s*points:\s*\[([\s\S]*?)\]\s*\}"
            foreach ($em in $entryRx.Matches($sData)) {
                $sTitle = $em.Groups[2].Value.Trim()
                $ptsBlock = $em.Groups[3].Value
                [void]$sb.AppendLine("#### $sTitle")
                [void]$sb.AppendLine('')
                foreach ($pm2 in [regex]::Matches($ptsBlock, "'((?:\\'|[^'])*)'")) {
                    [void]$sb.AppendLine("- $($pm2.Groups[1].Value)")
                }
                [void]$sb.AppendLine('')
            }
        }
    }

    Write-Utf8File '04_社宅收件拍照規範與熱水器滅火器指南.md' $sb.ToString()
}

# ═══════════════════════════════════════════════════════
# 5. 匯出 05_五期社宅共住親屬規定與招租配案系統規範.md（來源：relation.html + listings.html）
# ═══════════════════════════════════════════════════════
function Export-RelationAndListingsDoc {
    $relHtml = Read-Utf8File 'relation.html'
    $lstHtml = Read-Utf8File 'listings.html'
    $sb = New-Object System.Text.StringBuilder

    [void]$sb.AppendLine('# 五期社宅共住親屬規定與招租配案系統規範')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('> 資料來源：`relation.html`、`listings.html`')
    [void]$sb.AppendLine('')

    # ── Part A：五期社宅共住親屬規範 ──
    [void]$sb.AppendLine('## 一、五期社宅共住親屬資格規範（§30 條規）')
    [void]$sb.AppendLine('')
    if ($relHtml -match '<div class="rule-banner">([\s\S]*?)</div>') {
        foreach ($line in ((Clean-InlineHtml $Matches[1]) -split "`n")) {
            [void]$sb.AppendLine("> $line")
        }
        [void]$sb.AppendLine('')
    }

    [void]$sb.AppendLine('### 官方共住親屬對照表')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('| 親等 | 類別 | 包含親屬關係稱謂 | 五期社宅共住資格 |')
    [void]$sb.AppendLine('| --- | --- | --- | --- |')
    if ($relHtml -match '<table class="rel-table">[\s\S]*?<tbody>([\s\S]*?)</tbody>') {
        $tbody = $Matches[1]
        $curDegree = ''
        foreach ($tr in [regex]::Matches($tbody, '<tr>([\s\S]*?)</tr>')) {
            $cells = [regex]::Matches($tr.Groups[1].Value, '<td([^>]*)>([\s\S]*?)</td>')
            $vals = @()
            foreach ($c in $cells) {
                $vals += @{ attrs = $c.Groups[1].Value; text = (Clean-InlineHtml $c.Groups[2].Value) }
            }
            if ($vals.Count -eq 4) {
                $curDegree = $vals[0].text
                [void]$sb.AppendLine("| $($vals[0].text) | $($vals[1].text) | $($vals[2].text) | $($vals[3].text) |")
            } elseif ($vals.Count -eq 3 -and $vals[0].attrs -match 'colspan="2"') {
                [void]$sb.AppendLine("| $($vals[0].text) | — | $($vals[1].text) | $($vals[2].text) |")
            } elseif ($vals.Count -eq 3) {
                [void]$sb.AppendLine("| $curDegree | $($vals[0].text) | $($vals[1].text) | $($vals[2].text) |")
            }
        }
    }
    [void]$sb.AppendLine('')

    # 從 relationData JS 解析 17 種詳細稱謂判別
    if ($relHtml -match 'const relationData\s*=\s*\{([\s\S]*?)\n\s*\};') {
        $rData = $Matches[1]
        [void]$sb.AppendLine('### 常見親屬稱謂詳細試算一覽（17 類）')
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine('| 親屬稱謂 | 親等類別 | 判定結果 | 法規說明 |')
        [void]$sb.AppendLine('| --- | --- | --- | --- |')
        $itemRx = [regex]"\w+:\s*\{\s*allowed:\s*(true|false),\s*name:\s*'([^']+)',\s*degree:\s*'([^']+)',\s*desc:\s*'([^']+)'\s*\}"
        foreach ($im in $itemRx.Matches($rData)) {
            $status = if ($im.Groups[1].Value -eq 'true') { '⭕ 允許共同承租' } else { '❌ 不得共住承租' }
            [void]$sb.AppendLine("| $($im.Groups[2].Value) | $($im.Groups[3].Value) | $status | $($im.Groups[4].Value) |")
        }
        [void]$sb.AppendLine('')
    }

    # ── Part B：招租案件上架與配案系統規範（從 listings.html 提取） ──
    [void]$sb.AppendLine('## 二、招租案件上架與配案系統規範')
    [void]$sb.AppendLine('')

    $staleDays = if ($lstHtml -match 'const STALE_DAYS\s*=\s*(\d+)') { $Matches[1] } else { '7' }
    $maxPhotos = if ($lstHtml -match 'const MAX_PHOTOS_PER_LISTING\s*=\s*(\d+)') { $Matches[1] } else { '12' }
    $depositMonths = if ($lstHtml -match 'const DEPOSIT_MONTHS\s*=\s*(\d+)') { $Matches[1] } else { '2' }
    $defMgr = if ($lstHtml -match "const DEFAULT_MGR_LICENSE\s*=\s*'([^']+)'") { $Matches[1] } else { '' }
    $defAgent = if ($lstHtml -match "const DEFAULT_AGENT_LICENSE\s*=\s*'([^']+)'") { $Matches[1] } else { '' }

    $roomTypes = if ($lstHtml -match "const ROOM_TYPES\s*=\s*\[([^\]]+)\]") {
        ([regex]::Matches($Matches[1], "'([^']+)'") | ForEach-Object { $_.Groups[1].Value }) -join '、'
    } else { '' }
    $parkingOpts = if ($lstHtml -match "const PARKING_OPTIONS\s*=\s*\[([^\]]+)\]") {
        ([regex]::Matches($Matches[1], "'([^']+)'") | ForEach-Object { $_.Groups[1].Value }) -join '、'
    } else { '' }
    $equipOpts = if ($lstHtml -match "const EQUIP_OPTIONS\s*=\s*\[([^\]]+)\]") {
        ([regex]::Matches($Matches[1], "'([^']+)'") | ForEach-Object { $_.Groups[1].Value }) -join '、'
    } else { '' }

    [void]$sb.AppendLine('### 上架欄位與條件規範')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('- **宅別分類**：`社宅`、`一般宅`、`可一般可社宅`')
    [void]$sb.AppendLine("- **房型選項**：$roomTypes")
    [void]$sb.AppendLine('- **格局與規格欄位**：房／廳／衛／陽台、坪數、樓層、是否有電梯、水費計算（台水自行繳納或自填）、電費計算（台電自行繳納或自填）、最短租期、管理費')
    [void]$sb.AppendLine("- **押金標準**：固定為 **$depositMonths 個月租金**")
    [void]$sb.AppendLine("- **條件欄位**：是否可寵（可寵／不可寵／可議）、車位可複選（$parkingOpts，有車位時可填車位租金）、是否可神明（可神明／不可神明／可議）、是否可開火（可開火／僅限電器／不可開火）")
    [void]$sb.AppendLine("- **預設設備選項（可複選與自訂新增）**：$equipOpts")
    [void]$sb.AppendLine("- **照片限制**：每筆物件最多上傳 **$maxPhotos 張** 照片（系統自動縮圖壓縮為寬度上限 1280px WebP/JPEG）；全團隊共用 1 GB 雲端空間，編輯刪照或刪除案件時會同步清除雲端圖檔釋放空間。")
    [void]$sb.AppendLine('')

    [void]$sb.AppendLine('### 定期確認、權限與租客隱私規則')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine("- **滿 $staleDays 天出租狀態確認**：上架或上次確認後滿 **$staleDays 天** 未更新者會標記「滿${staleDays}天待確認」，業務登入時會跳出確認視窗（可一鍵確認仍在出租、暫停招租或已出租刪除）。")
    [void]$sb.AppendLine('- **暫停招租**：暫停後僅負責業務本人與開發者看得到，租客與其他業務無法瀏覽。')
    [void]$sb.AppendLine('- **三種登入與使用權限**：')
    [void]$sb.AppendLine('  - **業務帳號（專屬密碼）**：可瀏覽全部招租中物件、上架新案件、編輯／暫停／刪除自己名下物件，並可綁定個人證照字號。')
    [void]$sb.AppendLine('  - **共用瀏覽模式（共用密碼）**：僅供業務瀏覽全部招租案件。')
    [void]$sb.AppendLine('  - **開發者權限**：可管理業務帳號、檢視每筆物件首次上架日期與上架天數統計，並可編輯／刪除任何案件。')
    [void]$sb.AppendLine('  - **租客看屋入口**：僅需輸入**業務全名**（無須地區、無須密碼），系統會自動遮罩物件門牌號碼（僅顯示至路段或巷，隱藏弄、號、樓層），並將聯繫窗口顯示為該負責業務。')
    [void]$sb.AppendLine('')

    [void]$sb.AppendLine('### 公司法定資訊與預設證號（自動帶入招租文案頁尾）')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('- **公司名稱與租賃業登記字號**：`星鴻股份有限公司（112）彰縣租賃字第028號`')
    [void]$sb.AppendLine('- **不動產經紀人**：`（105）中市經紀字第01733號`')
    if ($defMgr) { [void]$sb.AppendLine("- **預設租賃住宅管理人證號**（業務未自訂時套用）：``$defMgr``") }
    if ($defAgent) { [void]$sb.AppendLine("- **預設不動產營業員證號**（業務未自訂時套用）：``$defAgent``") }
    [void]$sb.AppendLine('- **社宅案件額外法定標註**：')
    [void]$sb.AppendLine('  - `👑本案件為社會住宅包租代管計畫，免仲介服務費👑`')
    [void]$sb.AppendLine('  - `社會住宅 / 13都租屋補助 /代租代管 / 物業管理`')
    [void]$sb.AppendLine('')

    Write-Utf8File '05_五期社宅共住親屬規定與招租配案系統規範.md' $sb.ToString()
}

Write-Host '開始萃取星鴻社宅網站知識庫至 notebooklm_docs/ ...' -ForegroundColor Cyan
Export-QuestDoc
Export-SalesResourcesDoc
Export-IntakeRulesDoc
Export-PhotoGuideDoc
Export-RelationAndListingsDoc
Write-Host '全部 Markdown 知識庫匯出完成！' -ForegroundColor Cyan
