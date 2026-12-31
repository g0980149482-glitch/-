<#
.SYNOPSIS
    從星鴻社宅網站專案（HTML/JS）自動萃取業務知識，依「五大業務實戰階段」產出 5 份乾淨的 Markdown 檔案至 notebooklm_docs/。
.DESCRIPTION
    產出檔案：
      01_業務開發話術.md
      02_業務帶看使用.md
      03_房客資格審查.md
      04_房東物件資料.md
      05_媒合簽呈.md
    本腳本僅使用 Windows 內建 PowerShell 5.1 與 .NET，無須安裝 Python 或 Node.js。
    每次更新網站內容後，執行此腳本（或雙擊「更新NotebookLM知識庫.bat」）即可同步重新產出。
#>

$ErrorActionPreference = 'Stop'

$RootDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$OutDir  = Join-Path $RootDir 'notebooklm_docs'
$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)

if (-not (Test-Path $OutDir)) {
    New-Item -ItemType Directory -Path $OutDir -Force | Out-Null
} else {
    # 清除舊版 .md 避免殘留過時檔名
    Get-ChildItem -Path $OutDir -Filter '*.md' -File | Remove-Item -Force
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

function Extract-IndexCard([string]$indexHtml, [string]$headerKeyword) {
    $cardOpenRx = [regex]'<div class="card">'
    foreach ($cm in $cardOpenRx.Matches($indexHtml)) {
        $cardHtml = Find-MatchingDiv $indexHtml $cm.Index
        $title = if ($cardHtml -match '<div class="icon-group">[\s\S]*?<span>([\s\S]*?)</span>') { Clean-InlineHtml $Matches[1] } else { '' }
        if ($title -notlike "*$headerKeyword*") { continue }
        $bodyOpen = [regex]::Match($cardHtml, '<div class="card-body">')
        if (-not $bodyOpen.Success) { continue }
        $bodyDiv = Find-MatchingDiv $cardHtml $bodyOpen.Index
        $ulOpen = [regex]::Match($bodyDiv, '<ul\b[^>]*>')
        if (-not $ulOpen.Success) { continue }
        $ulHtml = $bodyDiv.Substring($ulOpen.Index, $bodyDiv.Length - $ulOpen.Index - 6)
        return @{ title = $title; md = (Convert-ListHtmlToMd $ulHtml 0) }
    }
    return $null
}

function Extract-QuestSteps([string]$questHtml, [int[]]$stepNumbers) {
    $out = New-Object System.Text.StringBuilder
    foreach ($n in $stepNumbers) {
        $sm = [regex]::Match($questHtml, "<div class=""step-card[^""]*"" id=""step$n""([^>]*)>")
        if (-not $sm.Success) { continue }
        $stepAttrs = $sm.Groups[1].Value
        $onlyNote = ''
        if ($stepAttrs -match 'data-only="lease"') { $onlyNote = '（僅招租件）' }
        elseif ($stepAttrs -match 'data-only="direct"') { $onlyNote = '（僅直媒件）' }

        $cardHtml = Find-MatchingDiv $questHtml $sm.Index
        $day = if ($cardHtml -match '<div class="step-day">([\s\S]*?)</div>') { Clean-InlineHtml $Matches[1] } else { "STEP $n" }
        $title = if ($cardHtml -match '<div class="step-title">([\s\S]*?)</div>') { Clean-InlineHtml $Matches[1] } else { '' }
        $concept = if ($cardHtml -match '<div class="concept-box">([\s\S]*?)</div>') { Clean-InlineHtml $Matches[1] } else { '' }

        [void]$out.AppendLine("### $day — $title$onlyNote")
        [void]$out.AppendLine('')
        if ($concept) {
            [void]$out.AppendLine("**重點：** $concept")
            [void]$out.AppendLine('')
        }

        $subMatch = [regex]::Match($cardHtml, '<div class="sub-block"[^>]*>')
        if ($subMatch.Success) {
            $subBlock = Find-MatchingDiv $cardHtml $subMatch.Index
            [void]$out.AppendLine('#### 直媒前置：先確認原房客（僅直媒件）')
            [void]$out.AppendLine('')
            $subUl = [regex]::Match($subBlock, '<ul class="checklist"[^>]*>([\s\S]*?)</ul>')
            if ($subUl.Success) {
                [void]$out.AppendLine((Convert-ListHtmlToMd $subUl.Value 0))
                [void]$out.AppendLine('')
            }
            foreach ($sa in [regex]::Matches($subBlock, '<div class="alert-box[^"]*"[^>]*>([\s\S]*?)</div>')) {
                foreach ($line in ((Clean-InlineHtml $sa.Groups[1].Value) -split "`n")) {
                    [void]$out.AppendLine("> $line")
                }
                [void]$out.AppendLine('')
            }
            $cardWithoutSub = $cardHtml.Remove($subMatch.Index, $subBlock.Length)
        } else {
            $cardWithoutSub = $cardHtml
        }

        $mainUl = [regex]::Match($cardWithoutSub, '<ul class="checklist"[^>]*>([\s\S]*?)</ul>')
        if ($mainUl.Success) {
            [void]$out.AppendLine((Convert-ListHtmlToMd $mainUl.Value 0))
            [void]$out.AppendLine('')
        }
        foreach ($al in [regex]::Matches($cardWithoutSub, '<div class="alert-box[^"]*"[^>]*>([\s\S]*?)</div>')) {
            $txt = Clean-InlineHtml $al.Groups[1].Value
            if ($txt) {
                foreach ($line in ($txt -split "`n")) {
                    [void]$out.AppendLine("> $line")
                }
                [void]$out.AppendLine('')
            }
        }
        if ($cardWithoutSub -match '<div class="goal-box">([\s\S]*?)</div>') {
            [void]$out.AppendLine('**' + (Clean-InlineHtml $Matches[1]) + '**')
            [void]$out.AppendLine('')
        }
    }
    return $out.ToString().Trim()
}

# ═══════════════════════════════════════════════════════
# 01_業務開發話術.md
# ═══════════════════════════════════════════════════════
function Export-01-DevScripts {
    $dlHtml = Read-Utf8File 'download.html'
    $qHtml  = Read-Utf8File 'quest.html'
    $sb = New-Object System.Text.StringBuilder

    [void]$sb.AppendLine('# 01｜業務開發話術與查證資源')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('> 資料來源：`download.html`、`quest.html`｜適用階段：開發房東、電話拜訪、加 LINE 追蹤與建立信任')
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

    [void]$sb.AppendLine('## 三、房東疑慮防呆查證話術與官方得標名單')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('```text')
    [void]$sb.AppendLine((Get-TextById $dlHtml 'sc-verify'))
    [void]$sb.AppendLine('```')
    [void]$sb.AppendLine('')
    $hurcVerify = [regex]::Match($dlHtml, '<a href="(https://www\.hurc\.org\.tw[^"]+)"')
    if ($hurcVerify.Success) {
        [void]$sb.AppendLine("- **國家住宅及都市更新中心【第五期】彰化縣得標名單官方網址**：$($hurcVerify.Groups[1].Value)")
        [void]$sb.AppendLine('')
    }

    # 其他開發用行銷 DM（不含信任租 DM，信任租 DM 收錄於 02_業務帶看使用.md）
    if ($dlHtml -match '<div id="dm-tab"[^>]*>([\s\S]*?)<!-- 選單三 -->') {
        $dmHtml = $Matches[1]
        [void]$sb.AppendLine('## 四、開發用行銷 DM 下載（電子／保險／中位數 DM）')
        [void]$sb.AppendLine('')
        $cardRx = [regex]'<div class="res-title">([\s\S]*?)</div>\s*<div class="res-desc"[^>]*>([\s\S]*?)</div>\s*<a href="([^"]+)"'
        foreach ($cm in $cardRx.Matches($dmHtml)) {
            $t = Clean-InlineHtml $cm.Groups[1].Value
            if ($t -like '*信任租*') { continue }
            $d = Clean-InlineHtml $cm.Groups[2].Value
            $u = $cm.Groups[3].Value.Trim()
            [void]$sb.AppendLine("- **$t**：$d")
            [void]$sb.AppendLine("  - 下載連結：$u")
        }
        [void]$sb.AppendLine('')
    }

    [void]$sb.AppendLine('## 五、新人開發前置流程（STEP 01～03）')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine((Extract-QuestSteps $qHtml @(1, 2, 3)))
    [void]$sb.AppendLine('')

    Write-Utf8File '01_業務開發話術.md' $sb.ToString()
}

# ═══════════════════════════════════════════════════════
# 02_業務帶看使用.md
# ═══════════════════════════════════════════════════════
function Export-02-Viewing {
    $dlHtml  = Read-Utf8File 'download.html'
    $qHtml   = Read-Utf8File 'quest.html'
    $idxHtml = Read-Utf8File 'index.html'
    $lstHtml = Read-Utf8File 'listings.html'
    $sb = New-Object System.Text.StringBuilder

    [void]$sb.AppendLine('# 02｜業務帶看使用（信任租話術、預問表單與帶看配案）')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('> 資料來源：`quest.html`、`download.html`、`index.html`、`listings.html`｜適用階段：刊登招租、預約帶看、向房客／房東說明信任租')
    [void]$sb.AppendLine('')

    [void]$sb.AppendLine('## 一、向房東說明「信任租」對話話術稿')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('```text')
    [void]$sb.AppendLine((Get-TextById $qHtml 'trustScriptText'))
    [void]$sb.AppendLine('```')
    [void]$sb.AppendLine('')

    [void]$sb.AppendLine('## 二、向房客說明「信任租」口頭話術與帶看留意事項')
    [void]$sb.AppendLine('')
    $interCard = Extract-IndexCard $idxHtml '間媒'
    if ($interCard) {
        [void]$sb.AppendLine($interCard.md)
        [void]$sb.AppendLine('')
    }

    [void]$sb.AppendLine('## 三、租客資訊預問表單（11 項）')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('```text')
    [void]$sb.AppendLine((Get-TextById $qHtml 'tenantTemplateText'))
    [void]$sb.AppendLine('```')
    [void]$sb.AppendLine('')

    # 業務資源內行銷 DM 的信任租 DM + 雲端資料夾
    [void]$sb.AppendLine('## 四、業務資源內行銷 DM：信任租 DM 與專區連結')
    [void]$sb.AppendLine('')
    if ($dlHtml -match '<div id="dm-tab"[^>]*>([\s\S]*?)<!-- 選單三 -->') {
        $dmHtml = $Matches[1]
        $cardRx = [regex]'<div class="res-title">([\s\S]*?)</div>\s*<div class="res-desc"[^>]*>([\s\S]*?)</div>\s*<a href="([^"]+)"'
        foreach ($cm in $cardRx.Matches($dmHtml)) {
            $t = Clean-InlineHtml $cm.Groups[1].Value
            if ($t -notlike '*信任租*') { continue }
            $d = Clean-InlineHtml $cm.Groups[2].Value
            $u = $cm.Groups[3].Value.Trim()
            [void]$sb.AppendLine("- **$t**：$d")
            [void]$sb.AppendLine("  - 下載連結：$u")
        }
    }
    foreach ($rb in [regex]::Matches($qHtml, '<a href="(https://drive\.google\.com[^"]+)"[^>]*class="res-btn[^"]*"[^>]*>[\s\S]*?<span class="rt">([\s\S]*?)</span>')) {
        $u = $rb.Groups[1].Value.Trim()
        $t = Clean-InlineHtml $rb.Groups[2].Value
        [void]$sb.AppendLine("- **$t**：$u")
    }
    [void]$sb.AppendLine('')

    [void]$sb.AppendLine('## 五、招租與帶看流程檢核（STEP 04～05）')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine((Extract-QuestSteps $qHtml @(4, 5)))
    [void]$sb.AppendLine('')

    # 招租案件配案系統摘要（從 listings.html 提取）
    $staleDays = if ($lstHtml -match 'const STALE_DAYS\s*=\s*(\d+)') { $Matches[1] } else { '7' }
    $maxPhotos = if ($lstHtml -match 'const MAX_PHOTOS_PER_LISTING\s*=\s*(\d+)') { $Matches[1] } else { '12' }
    $depositMonths = if ($lstHtml -match 'const DEPOSIT_MONTHS\s*=\s*(\d+)') { $Matches[1] } else { '2' }
    $roomTypes = if ($lstHtml -match "const ROOM_TYPES\s*=\s*\[([^\]]+)\]") {
        ([regex]::Matches($Matches[1], "'([^']+)'") | ForEach-Object { $_.Groups[1].Value }) -join '、'
    } else { '' }
    $parkingOpts = if ($lstHtml -match "const PARKING_OPTIONS\s*=\s*\[([^\]]+)\]") {
        ([regex]::Matches($Matches[1], "'([^']+)'") | ForEach-Object { $_.Groups[1].Value }) -join '、'
    } else { '' }
    $equipOpts = if ($lstHtml -match "const EQUIP_OPTIONS\s*=\s*\[([^\]]+)\]") {
        ([regex]::Matches($Matches[1], "'([^']+)'") | ForEach-Object { $_.Groups[1].Value }) -join '、'
    } else { '' }
    $defMgr = if ($lstHtml -match "const DEFAULT_MGR_LICENSE\s*=\s*'([^']+)'") { $Matches[1] } else { '' }
    $defAgent = if ($lstHtml -match "const DEFAULT_AGENT_LICENSE\s*=\s*'([^']+)'") { $Matches[1] } else { '' }

    [void]$sb.AppendLine('## 六、站內招租案件系統與配案規範')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('- **宅別分類**：`社宅`、`一般宅`、`可一般可社宅`')
    [void]$sb.AppendLine("- **房型選項**：$roomTypes")
    [void]$sb.AppendLine("- **押金預設**：固定 **$depositMonths 個月租金**")
    [void]$sb.AppendLine("- **條件篩選項目**：可寵（可寵／不可寵／可議）、車位可複選（$parkingOpts，有車位可填車位租金）、神明（可神明／不可神明／可議）、開火（可開火／僅限電器／不可開火）")
    [void]$sb.AppendLine("- **設備選項**：$equipOpts")
    [void]$sb.AppendLine("- **照片與時效規則**：每物件最多上傳 **$maxPhotos 張**照片（自動壓縮、刪案同步釋放雲端 1 GB 空間）；上架滿 **$staleDays 天**未確認會提醒業務確認是否仍在出租。")
    [void]$sb.AppendLine('- **租客看屋入口**：租客僅需輸入**業務全名**即可瀏覽，系統會自動遮罩門牌（僅顯示至路段或巷，隱藏弄、號、樓層）。')
    [void]$sb.AppendLine("- **公司預設法定標註**：`星鴻股份有限公司（112）彰縣租賃字第028號`、不動產經紀人 `（105）中市經紀字第01733號`、預設管理人 ``$defMgr``、預設營業員 ``$defAgent``；社宅案件另標註免仲介服務費與 13 都租屋補助。")
    [void]$sb.AppendLine('')

    Write-Utf8File '02_業務帶看使用.md' $sb.ToString()
}

# ═══════════════════════════════════════════════════════
# 03_房客資格審查.md
# ═══════════════════════════════════════════════════════
function Export-03-TenantQualification {
    $idxHtml = Read-Utf8File 'index.html'
    $relHtml = Read-Utf8File 'relation.html'
    $qHtml   = Read-Utf8File 'quest.html'
    $sb = New-Object System.Text.StringBuilder

    [void]$sb.AppendLine('# 03｜房客資格審查、應備資料與共住親屬規定')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('> 資料來源：`index.html`、`relation.html`、`quest.html`｜適用階段：房客資料收集、一般戶與弱勢戶審查、共住親等試算')
    [void]$sb.AppendLine('')

    $tenantCard = Extract-IndexCard $idxHtml '【房客】通用資料'
    if ($tenantCard) {
        [void]$sb.AppendLine("## 一、$($tenantCard.title)")
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine($tenantCard.md)
        [void]$sb.AppendLine('')
    }

    $weakCard = Extract-IndexCard $idxHtml '弱勢戶'
    if ($weakCard) {
        [void]$sb.AppendLine("## 二、$($weakCard.title)")
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine($weakCard.md)
        [void]$sb.AppendLine('')
    }

    [void]$sb.AppendLine('## 三、五期社宅共住親屬資格規範（§30 條規）')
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

    # 300 億試算與申請常用入口
    [void]$sb.AppendLine('## 四、社宅房客資格與 300 億租金補貼資格標準表')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('### 1. 社宅房客資格')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('- 來源資料夾（DM 雲端資料夾）：https://drive.google.com/drive/folders/1ju75_ov-i90jdV3HG3_X93fgDBzw6NwN')
    [void]$sb.AppendLine('- 社宅房客資格判別圖（直接預覽／下載）：https://g0980149482-glitch.github.io/-/img/sh_tenant_eligibility.jpg')
    [void]$sb.AppendLine('- Google 雲端備用下載：https://drive.google.com/uc?export=download&id=1pTusgeo5Q_KFeeZ-OzukBEvCD1Z_8KzO')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('| 戶籍地 | 每人每月平均所得 | 自購住宅貸款利息補貼者動產限額 | 不動產限額 |')
    [void]$sb.AppendLine('| --- | --- | --- | --- |')
    [void]$sb.AppendLine('| 臺北市 | 72,604 元 | 750 萬元 | 992 萬元 |')
    [void]$sb.AppendLine('| 新北市 | 62,125 元 | 471 萬元 | 708 萬元 |')
    [void]$sb.AppendLine('| 桃園市 | 60,151 元 | 471 萬元 | 705 萬元 |')
    [void]$sb.AppendLine('| 臺中市 | 57,509 元 | 471 萬元 | 579 萬元 |')
    [void]$sb.AppendLine('| 臺南市 | 54,303 元 | 331 萬元 | 578 萬元 |')
    [void]$sb.AppendLine('| 高雄市 | 59,395 元 | 331 萬元 | 596 萬元 |')
    [void]$sb.AppendLine('| 新竹市 | 54,302 元 | 471 萬元 | 578 萬元 |')
    [void]$sb.AppendLine('| 新竹縣 | 54,303 元 | 471 萬元 | 578 萬元 |')
    [void]$sb.AppendLine('| 金門縣、連江縣 | 53,106 元 | 331 萬元 | 461 萬元 |')
    [void]$sb.AppendLine('| 其餘縣市 | 54,303 元 | 331 萬元 | 578 萬元 |')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('### 2. 300億租金補貼資格')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('- 來源資料夾（DM 雲端資料夾）：https://drive.google.com/drive/folders/1ju75_ov-i90jdV3HG3_X93fgDBzw6NwN')
    [void]$sb.AppendLine('- 300億資格判別圖（直接預覽／下載）：https://g0980149482-glitch.github.io/-/img/subsidy_300b_eligibility.jpg')
    [void]$sb.AppendLine('- Google 雲端備用下載：https://drive.google.com/uc?export=download&id=143wfDZEXAhLVGV1VoFr22VNf9Y21orHX')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('| 租賃住宅所在地之直轄市、縣（市） | 家庭成員之平均每人每月所得應低於以下金額(註2) | 家庭成員之平均每人每月所得應低於以下金額(註3) |')
    [void]$sb.AppendLine('| --- | --- | --- |')
    [void]$sb.AppendLine('| 臺北市 | 6萬1,137元 | 7萬1,327元 |')
    [void]$sb.AppendLine('| 新北市 | 5萬700元 | 5萬9,150元 |')
    [void]$sb.AppendLine('| 桃園市 | 5萬304元 | 5萬8,688元 |')
    [void]$sb.AppendLine('| 臺中市 | 4萬8,231元 | 5萬6,270元 |')
    [void]$sb.AppendLine('| 臺南市 | 4萬6,545元 | 5萬4,303元 |')
    [void]$sb.AppendLine('| 高雄市 | 4萬8,120元 | 5萬6,140元 |')
    [void]$sb.AppendLine('| 金門縣、連江縣 | 4萬3,023元 | 5萬194元 |')
    [void]$sb.AppendLine('| 其餘縣（市） | 4萬6,545元 | 5萬4,303元 |')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('> 註1：所得指財稅機關提供之家庭成員最近一年度綜合所得稅各類所得之給付總額合計（含分離課稅所得）。')
    [void]$sb.AppendLine('> 註2：每人每月平均所得金額係以中央及直轄市社政主管機關於計畫年度公布之最低生活費三倍計算得之。')
    [void]$sb.AppendLine('> 註3：新婚家庭、育有未成年子女（含胎兒）家庭，每人每月平均所得應低於之金額係以辦理計畫年度公告受理時，中央及直轄市社政主管機關最近一次公布之最低生活費三點五倍計算。')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('### 3. 試算與申請常用入口')
    [void]$sb.AppendLine('')
    if ($qHtml -match '<section class="tools" id="tools">([\s\S]*?)</section>') {
        $toolsHtml = $Matches[1]
        foreach ($tl in [regex]::Matches($toolsHtml, '<a class="tool ext"[^>]*href="([^"]+)"[^>]*>([\s\S]*?)</a>')) {
            $url = $tl.Groups[1].Value.Trim()
            $inner = $tl.Groups[2].Value
            $tt = if ($inner -match '<span class="tt">([\s\S]*?)</span>') { Clean-InlineHtml $Matches[1] } else { '' }
            if ($tt -match '300 億|法源網') {
                [void]$sb.AppendLine("- **$tt**：$url")
            }
        }
    }
    [void]$sb.AppendLine('')

    [void]$sb.AppendLine('## 五、信任租螢幕簽名板（承租同意書）圖片下載')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('- **檔案名稱**：`信任租螢幕簽名板.jpg`（承租同意書空白簽名圖）')
    [void]$sb.AppendLine('- **站內直接開啟／下載圖片**：https://g0980149482-glitch.github.io/-/img/trust_rent_signboard.jpg')
    [void]$sb.AppendLine('- **Google 雲端直接下載**：https://drive.google.com/uc?export=download&id=1XAJts3wZFuv3Sujff0wjAu3I-yH7JjtU')
    [void]$sb.AppendLine('- **Google 雲端預覽連結**：https://drive.google.com/file/d/1XAJts3wZFuv3Sujff0wjAu3I-yH7JjtU/view')
    [void]$sb.AppendLine('- **業務資源下載頁（含手機長按存圖與一鍵下載按鈕）**：https://g0980149482-glitch.github.io/-/download.html')
    [void]$sb.AppendLine('')

    Write-Utf8File '03_房客資格審查.md' $sb.ToString()
}

# ═══════════════════════════════════════════════════════
# 04_房東物件資料.md
# ═══════════════════════════════════════════════════════
function Export-04-LandlordAndProperty {
    $idxHtml   = Read-Utf8File 'index.html'
    $photoHtml = Read-Utf8File 'photo.html'
    $dlHtml    = Read-Utf8File 'download.html'
    $qHtml     = Read-Utf8File 'quest.html'
    $sb = New-Object System.Text.StringBuilder

    [void]$sb.AppendLine('# 04｜房東應備資料、物件六大拍照規範與熱水器滅火器指南')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('> 資料來源：`index.html`、`photo.html`、`download.html`、`quest.html`｜適用階段：向房東收件、代辦稅單謄本、拍攝符合審核標準之物件照片')
    [void]$sb.AppendLine('')

    $landlordCard = Extract-IndexCard $idxHtml '【房東】所需資料'
    if ($landlordCard) {
        [void]$sb.AppendLine("## 一、$($landlordCard.title)")
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine($landlordCard.md)
        [void]$sb.AppendLine('')
    }

    [void]$sb.AppendLine('## 二、社宅收件拍照規範與指南（六大拍照要點）')
    [void]$sb.AppendLine('')

    $photoCardRx = [regex]'<div class="photo-card[^"]*"[^>]*id="card(\d+)"[^>]*>'
    foreach ($pm in $photoCardRx.Matches($photoHtml)) {
        $cardNum = $pm.Groups[1].Value
        $cardHtml = Find-MatchingDiv $photoHtml $pm.Index
        $cat = if ($cardHtml -match '<div class="card-cat">([\s\S]*?)</div>') { Clean-InlineHtml $Matches[1] } else { '' }
        $title = if ($cardHtml -match '<div class="card-title">([\s\S]*?)</div>') { Clean-InlineHtml $Matches[1] } else { "項目 $cardNum" }

        [void]$sb.AppendLine("### $title（$cat）")
        [void]$sb.AppendLine('')

        $ulMatch = [regex]::Match($cardHtml, '<ul class="rule-list">([\s\S]*?)</ul>')
        if ($ulMatch.Success) {
            [void]$sb.AppendLine((Convert-ListHtmlToMd $ulMatch.Value 0))
            [void]$sb.AppendLine('')
        }

        foreach ($al in [regex]::Matches($cardHtml, '<div class="alert-box[^"]*">([\s\S]*?)</div>')) {
            $txt = Clean-InlineHtml $al.Groups[1].Value
            if ($txt) {
                foreach ($line in ($txt -split "`n")) {
                    [void]$sb.AppendLine("> $line")
                }
                [void]$sb.AppendLine('')
            }
        }

        if ($cardNum -eq '4') {
            [void]$sb.AppendLine('#### 滅火器拍照範例（4 大必拍角度）')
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

        if ($cardNum -eq '5' -and $photoHtml -match 'const shopeeData\s*=\s*\{([\s\S]*?)\n\s*\};') {
            $sData = $Matches[1]
            [void]$sb.AppendLine('#### 熱水器拍照標準圖卡（三大類型 · 11 種情境拍法）')
            [void]$sb.AppendLine('')
            [void]$sb.AppendLine('- 類型一：**☀️ 1. 室外（5 種拍法）**')
            [void]$sb.AppendLine('- 類型二：**🏠 2. 室內／強排（3 種拍法）**')
            [void]$sb.AppendLine('- 類型三：**⚡ 3. 電熱水器（3 種拍法：一般立式／天花板／太陽能）**')
            [void]$sb.AppendLine('')

            $entryRx = [regex]"(\d+)\s*:\s*\{\s*title:\s*'([^']+)',\s*img:\s*'[^']+',\s*points:\s*\[([\s\S]*?)\]\s*\}"
            foreach ($em in $entryRx.Matches($sData)) {
                $sTitle = $em.Groups[2].Value.Trim()
                $ptsBlock = $em.Groups[3].Value
                [void]$sb.AppendLine("##### $sTitle")
                [void]$sb.AppendLine('')
                foreach ($pm2 in [regex]::Matches($ptsBlock, "'((?:\\'|[^'])*)'")) {
                    [void]$sb.AppendLine("- $($pm2.Groups[1].Value)")
                }
                [void]$sb.AppendLine('')
            }
        }
    }

    # 合約與委託書下載、房東查詢外部系統
    if ($dlHtml -match '<div id="doc-tab"[^>]*>([\s\S]*?)</div>\s*</div>\s*</div>') {
        $docHtml = $Matches[1]
        [void]$sb.AppendLine('## 三、合約與各式委託書／授權書範本連結')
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

    if ($qHtml -match '<section class="tools" id="tools">([\s\S]*?)</section>') {
        $toolsHtml = $Matches[1]
        [void]$sb.AppendLine('## 四、房東物件作業常用外部查詢系統')
        [void]$sb.AppendLine('')
        foreach ($tl in [regex]::Matches($toolsHtml, '<a class="tool ext"[^>]*href="([^"]+)"[^>]*>([\s\S]*?)</a>')) {
            $url = $tl.Groups[1].Value.Trim()
            $inner = $tl.Groups[2].Value
            $tt = if ($inner -match '<span class="tt">([\s\S]*?)</span>') { Clean-InlineHtml $Matches[1] } else { '' }
            $ts = if ($inner -match '<span class="ts">([\s\S]*?)</span>') { Clean-InlineHtml $Matches[1] } else { '' }
            if ($tt -notmatch '300 億|法源網') {
                $note = if ($ts) { "（$ts）" } else { '' }
                [void]$sb.AppendLine("- **$tt**$note：$url")
            }
        }
        [void]$sb.AppendLine('')
    }

    Write-Utf8File '04_房東物件資料.md' $sb.ToString()
}

# ═══════════════════════════════════════════════════════
# 05_媒合簽呈.md
# ═══════════════════════════════════════════════════════
function Export-05-MatchAndPetitions {
    $idxHtml = Read-Utf8File 'index.html'
    $qHtml   = Read-Utf8File 'quest.html'
    $sb = New-Object System.Text.StringBuilder

    [void]$sb.AppendLine('# 05｜媒合簽呈規範、範本與收件進審流程')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('> 資料來源：`index.html`、`quest.html`｜適用階段：包租六個月繳租證明審查、緊急聯絡人、包租／代管簽呈、系統預審、公證簽約與紙本複審')
    [void]$sb.AppendLine('')

    $baoCard = Extract-IndexCard $idxHtml '包租案件必須收集資料'
    if ($baoCard) {
        [void]$sb.AppendLine("## 一、$($baoCard.title)")
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine($baoCard.md)
        [void]$sb.AppendLine('')
    }

    $daiCard = Extract-IndexCard $idxHtml '代管案件注意事項'
    if ($daiCard) {
        [void]$sb.AppendLine("## 二、$($daiCard.title)")
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine($daiCard.md)
        [void]$sb.AppendLine('')
    }

    $notaryCard = Extract-IndexCard $idxHtml '公證注意事項'
    if ($notaryCard) {
        [void]$sb.AppendLine("## 三、$($notaryCard.title)")
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine($notaryCard.md)
        [void]$sb.AppendLine('')
    }

    [void]$sb.AppendLine('## 四、收齊資料、系統預審、簽約公證與繳回複審流程（STEP 06～10）')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine((Extract-QuestSteps $qHtml @(6, 7, 8, 9, 10)))
    [void]$sb.AppendLine('')

    # 動態收件清單條件總表（特別是簽呈與附件）
    $groupsLine = if ($qHtml -match "const DOC_GROUPS\s*=\s*\[([^\]]+)\]") { $Matches[1] } else { '' }
    $groupNames = if ($groupsLine) { [regex]::Matches($groupsLine, "'([^']+)'") | ForEach-Object { $_.Groups[1].Value } } else { @() }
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

    if ($qHtml -match 'const DOC_RULES\s*=\s*\[([\s\S]*?)\];') {
        $rulesBlock = $Matches[1]
        $ruleRx = [regex]"\{\s*id:\s*'[^']+',\s*g:\s*(\d+),\s*t:\s*'((?:\\'|[^'])*)'(?:,\s*w:\s*(?:\([^)]*\)|c)\s*=>\s*([^}]+))?\s*\}"
        $ruleMatches = $ruleRx.Matches($rulesBlock)
        [void]$sb.AppendLine('## 五、本案送審應備文件檢核條件總表')
        [void]$sb.AppendLine('')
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

    Write-Utf8File '05_媒合簽呈.md' $sb.ToString()
}

# ═══════════════════════════════════════════════════════
# 06_行銷DM.md
# ═══════════════════════════════════════════════════════
function Export-06-MarketingDM {
    $dlHtml = Read-Utf8File 'download.html'
    $sb = New-Object System.Text.StringBuilder

    [void]$sb.AppendLine('# 06｜行銷 DM 與信任租簽名素材專區')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('> 資料來源：`download.html`｜適用階段：開發房東、介紹信任租、說明保險補助與市場租金行情')
    [void]$sb.AppendLine('')

    [void]$sb.AppendLine('## 一、行銷 DM 雲端資料夾')
    [void]$sb.AppendLine('')
    if ($dlHtml -match '<div id="dm-tab"[^>]*>([\s\S]*?)<!-- 選單三 -->') {
        $dmHtml = $Matches[1]
        $cardRx = [regex]'<div class="res-title">([\s\S]*?)</div>\s*<div class="res-desc"[^>]*>([\s\S]*?)</div>\s*<a href="([^"]+)"'
        foreach ($cm in $cardRx.Matches($dmHtml)) {
            $t = Clean-InlineHtml $cm.Groups[1].Value
            $d = Clean-InlineHtml $cm.Groups[2].Value
            $u = $cm.Groups[3].Value.Trim()
            [void]$sb.AppendLine("- **$t**：$d")
            [void]$sb.AppendLine("  - 下載連結：$u")
        }
    }
    [void]$sb.AppendLine('')

    [void]$sb.AppendLine('## 行銷DM-1（房東合法節稅・安心收租更簡單）')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('![行銷DM-1](https://g0980149482-glitch.github.io/-/img/marketing_dm_1.jpg)')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('- **DM 雲端資料夾**：https://drive.google.com/drive/folders/1ju75_ov-i90jdV3HG3_X93fgDBzw6NwN')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('## 行銷DM-2（委託包租代管・合法節稅省很大）')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('![行銷DM-2](https://g0980149482-glitch.github.io/-/img/marketing_dm_2.jpg)')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('- **DM 雲端資料夾**：https://drive.google.com/drive/folders/1ju75_ov-i90jdV3HG3_X93fgDBzw6NwN')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('## 公益及社宅比較表格（公益出租人 VS 社宅房東）')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('修繕費補助：社宅房東 `8,000～10,000元/年`。')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('![公益及社宅比較表格](https://g0980149482-glitch.github.io/-/img/public_vs_sh_table.png)')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('- **DM 雲端資料夾**：https://drive.google.com/drive/folders/1ju75_ov-i90jdV3HG3_X93fgDBzw6NwN')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('## 包租與代管差異表格（第五期社宅包租代管差異比較）')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('![包租與代管差異表格](https://g0980149482-glitch.github.io/-/img/bao_vs_dai_table.jpg)')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('- **DM 雲端資料夾**：https://drive.google.com/drive/folders/1ju75_ov-i90jdV3HG3_X93fgDBzw6NwN')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('## 社宅房客資格判別圖')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('![社宅房客資格判別](https://g0980149482-glitch.github.io/-/img/sh_tenant_eligibility.jpg)')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('- **DM 雲端資料夾**：https://drive.google.com/drive/folders/1ju75_ov-i90jdV3HG3_X93fgDBzw6NwN')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('## 300億資格判別圖')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('![300億資格判別](https://g0980149482-glitch.github.io/-/img/subsidy_300b_eligibility.jpg)')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('- **DM 雲端資料夾**：https://drive.google.com/drive/folders/1ju75_ov-i90jdV3HG3_X93fgDBzw6NwN')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('## 信任租螢幕簽名板')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('![信任租螢幕簽名板](https://g0980149482-glitch.github.io/-/img/trust_rent_signboard.jpg)')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('- **信任租 DM 與專區資料夾**：https://drive.google.com/drive/folders/12J9nTJSLzGrYfIy8xmICSox01qhnPTnI')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('## 三、雲端資料夾與備用連結')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('- **電子 DM／社宅房客資格／300 億租金補貼資格資料夾**：https://drive.google.com/drive/folders/1ju75_ov-i90jdV3HG3_X93fgDBzw6NwN')
    [void]$sb.AppendLine('- **信任租 DM 與專區資料夾**：https://drive.google.com/drive/folders/12J9nTJSLzGrYfIy8xmICSox01qhnPTnI')
    [void]$sb.AppendLine('- **信任租螢幕簽名板.jpg（Google 雲端直接下載）**：https://drive.google.com/uc?export=download&id=1XAJts3wZFuv3Sujff0wjAu3I-yH7JjtU')
    [void]$sb.AppendLine('')

    [void]$sb.AppendLine('## 四、下載提示')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('- 進入 Google 雲端資料夾後，選取圖片並點選右上角選單（三個點）即可下載。')
    [void]$sb.AppendLine('- 業務資源頁面（含手機長按存圖與一鍵下載按鈕）：https://g0980149482-glitch.github.io/-/download.html')
    [void]$sb.AppendLine('')

    Write-Utf8File '06_行銷DM.md' $sb.ToString()
}

Write-Host '開始依六大主題重新產出 NotebookLM 知識庫至 notebooklm_docs/ ...' -ForegroundColor Cyan
Export-01-DevScripts
Export-02-Viewing
Export-03-TenantQualification
Export-04-LandlordAndProperty
Export-05-MatchAndPetitions
Export-06-MarketingDM
Write-Host '全部 6 份 Markdown 知識庫匯出完成！' -ForegroundColor Cyan
