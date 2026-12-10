#Requires -Version 5.1
<#
.SYNOPSIS
    校验还原脚本的格式，以及"改过的每一项是否都有对应的还原动作"。

.DESCRIPTION
    格式检查：
      1. 文件编码必须是 UTF-16 LE + BOM
         （regedit 只认这个；UTF-8 的中文注释会导致导入"看起来成功但什么都没改"）
      2. 头部必须是 Windows Registry Editor Version 5.00
      3. 不允许游离行（regedit 遇到会整体报错并拒绝导入）
      4. 引用的注册表路径是否在 Software 子树
      5. 不能把禁用名单里的 CLSID 当成子键删（静默无效的写法）

    覆盖检查分两种，取决于脚本里有没有 apply.ps1 生成的 WBPLAN 清单：
      - 有 WBPLAN（新脚本）：逐条核对 block / delete / disable 是否都有还原动作。
        这是**准确**的，因为它比对的是"当时改了什么"，不是"现在注册表长什么样"。
      - 无 WBPLAN（手工或旧脚本）：退回拿实时禁用名单比对，**只是启发式** ——
        名单在生成之后被别的东西改过，就会误报或漏报。输出里会标明。

.PARAMETER RestoreFile
    还原脚本路径。

.PARAMETER Quiet
    只输出结论和 FAIL 行。

.EXAMPLE
    .\verify.ps1 -RestoreFile "C:\...\还原右键菜单.reg"
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$RestoreFile,
    [switch]$Quiet
)

$ErrorActionPreference = 'Stop'

$out = New-Object System.Text.StringBuilder
function Say { param([string]$s) [void]$out.AppendLine($s) }

$problems = New-Object System.Collections.ArrayList
$warns = New-Object System.Collections.ArrayList

if (-not (Test-Path -LiteralPath $RestoreFile)) {
    Write-Output "错误：文件不存在 $RestoreFile"
    exit 1
}

Say ('文件: ' + $RestoreFile)
Say ''

# ------------------------------------------------------------ 1. 编码

$bytes = [System.IO.File]::ReadAllBytes($RestoreFile)
$isUtf16 = ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE)
if ($isUtf16) {
    Say '[OK]   编码 UTF-16 LE + BOM（regedit 原生格式）'
} else {
    $hex = ''
    if ($bytes.Length -ge 3) { $hex = (($bytes[0..2] | ForEach-Object { $_.ToString('X2') }) -join ' ') }
    Say ('[FAIL] 编码不是 UTF-16 LE + BOM（前几字节: ' + $hex + '）')
    Say '       用 UTF-8 保存的 .reg 含中文时，regedit 会静默失败。'
    Say '       修正: [System.IO.File]::WriteAllText($p, $c, [System.Text.Encoding]::Unicode)'
    [void]$problems.Add('编码')
}

$lines = [System.IO.File]::ReadAllLines($RestoreFile)

# ------------------------------------------------------------ 2. 头部

$head = ''
if ($lines.Count -gt 0) { $head = $lines[0].Trim() }
if ($head -eq 'Windows Registry Editor Version 5.00') {
    Say '[OK]   头部声明正确'
} else {
    Say ('[FAIL] 头部声明错误: "' + $head + '"')
    [void]$problems.Add('头部')
}

# ------------------------------------------------------------ 3. 语法 / 游离行

$sections = 0
$values = 0
$deletions = 0
$bad = New-Object System.Collections.ArrayList
$inContinued = $false

for ($i = 1; $i -lt $lines.Count; $i++) {
    $raw = $lines[$i]
    $l = $raw.Trim()

    if ($inContinued) {
        if ($l.EndsWith('\')) { continue }
        $inContinued = $false
        continue
    }

    if ($l -eq '') { continue }
    if ($l.StartsWith(';')) { continue }

    if ($l -match '^\[-HKEY_[A-Z_]+\\') { $deletions++; continue }
    if ($l -match '^\[HKEY_[A-Z_]+\\') { $sections++; continue }
    if ($l -match '^@=') {
        $values++
        if ($l.EndsWith('\')) { $inContinued = $true }
        continue
    }
    if ($l -match '^"[^"]+"=') {
        $values++
        if ($l.EndsWith('\')) { $inContinued = $true }
        continue
    }

    [void]$bad.Add("行 $($i + 1): $l")
}

if ($bad.Count -eq 0) {
    Say ('[OK]   语法结构正常 —— 写入段 ' + $sections + ' 个 / 删除段 ' + $deletions + ' 个 / 值 ' + $values + ' 条')
} else {
    Say ('[FAIL] 发现 ' + $bad.Count + ' 行游离内容，regedit 会拒绝导入整个文件:')
    foreach ($b in $bad) { Say ('       ' + $b) }
    [void]$problems.Add('游离行')
}

# ------------------------------------------------------------ 4. 路径合法性

$paths = @()
foreach ($l in $lines) {
    if ($l.Trim() -match '^\[-?(HKEY_[A-Z_]+\\[^\]]+)\]$') { $paths += $matches[1] }
}
$weird = @($paths | Where-Object { $_ -notmatch '^HKEY_(CURRENT_USER|LOCAL_MACHINE|CLASSES_ROOT|USERS|CURRENT_CONFIG)\\Software' })
if ($weird.Count -eq 0) {
    Say ('[OK]   ' + $paths.Count + ' 个路径均指向 Software 子树')
} else {
    Say '[WARN] 以下路径不在 Software 子树，确认是否有意为之:'
    foreach ($w in $weird) { Say ('       ' + $w) }
    [void]$warns.Add('路径范围')
}

# ------------------------------------------------------------ 5. 段落索引与禁用名单写法

$sectionNames = @()          # 出现过的 [HKEY...] 全名（小写，便于比对）
$sectionVals = @{}           # 段名(小写) -> 该段内的值行
$deletedSections = @()       # 用 [-HKEY...] 整键删除的段（小写）
$blockedInReg = @()
$blockedWholeKeyDeleted = $false
$blockedWrongStyle = @()
$wplan = @()
$curSection = ''

foreach ($l in $lines) {
    $t = $l.Trim()

    # apply.ps1 自动生成的操作清单，可能带 vals=N keys=M
    if ($t -match '^;\s*WBPLAN\s+(\w+)\s+(.+?)(?:\s+vals=(\d+)\s+keys=(\d+))?\s*$') {
        $w = [pscustomobject]@{
            Action = $matches[1].ToLower()
            Target = $matches[2].Trim()
            Vals   = $null
            Keys   = $null
        }
        if ($matches[3] -ne '') { $w.Vals = [int]$matches[3]; $w.Keys = [int]$matches[4] }
        $wplan += $w
        continue
    }

    if ($t -match '^\[-?(HKEY_[A-Z_]+\\[^\]]+)\]$') {
        $curSection = $matches[1]
        $key = $curSection.ToLower()
        $sectionNames += $key
        if (-not $sectionVals.ContainsKey($key)) { $sectionVals[$key] = @() }
        if ($t.StartsWith('[-')) { $deletedSections += $key }

        if ($curSection -eq 'HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Shell Extensions\Blocked') {
            if ($t.StartsWith('[-')) { $blockedWholeKeyDeleted = $true }
        }
        # 误写法：把 CLSID 当子键删。Blocked 下 CLSID 是"值名"，不是子键，
        # 这一行删的是不存在的子键，实际什么都没发生。
        if ($t -match '^\[-HKEY_CURRENT_USER\\Software\\Microsoft\\Windows\\CurrentVersion\\Shell Extensions\\Blocked\\\{[^}]+\}\]$') {
            $blockedWrongStyle += $t
        }
        continue
    }

    # 注释行不是值。以前少了这一句，段落后面那些 `; ====` 分隔线
    # 会被 `^("?[^"=]+"?)='` 当成"值"（`; ` 后面正好是个 =），值数虚高。
    if ($t.StartsWith(';')) { continue }
    if ($curSection -eq 'HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Shell Extensions\Blocked') {
        if ($t -match '^"(\{[^"]+\})"=-\s*$') { $blockedInReg += $matches[1] }
    }
    if ($curSection) {
        if ($t -match '^("?[^"=]+"?)=') { $sectionVals[$curSection.ToLower()] += $t }
    }
}

if ($blockedWrongStyle.Count -gt 0) {
    Say ('[FAIL] 发现 ' + $blockedWrongStyle.Count + ' 行把 CLSID 当子键删（无效写法）:')
    Say '       Blocked 下每个 CLSID 是"值名"，不是子键。'
    Say '       [-HKEY...\Blocked\{GUID}]  删的是不存在的子键，等于什么都没做。'
    Say '       正确写法:  [HKEY...\Blocked]  换行  "{GUID}"=-'
    [void]$problems.Add('禁用名单写法错误')
}

# ------------------------------------------------------------ 6. 覆盖检查

Say ''

if ($wplan.Count -gt 0) {
    # --- 准确模式：按 WBPLAN 清单逐条核对 ---
    Say ('=== 改动覆盖（按脚本内 WBPLAN 清单核对，共 ' + $wplan.Count + ' 项）===')
    $miss = New-Object System.Collections.ArrayList
    foreach ($w in $wplan) {
        $okItem = $true
        $detail = ''

        if ($w.Action -eq 'block') {
            $g = $w.Target
            $inValueDel = ($blockedInReg -contains $g)
            if (-not ($inValueDel -or $blockedWholeKeyDeleted)) { $okItem = $false }
        } elseif ($w.Action -eq 'delete' -or $w.Action -eq 'disable') {
            $full = ('HKEY_CURRENT_USER\' + $w.Target).ToLower()
            if ($sectionNames -notcontains $full) {
                $okItem = $false
            } elseif ($w.Action -eq 'disable') {
                # 两种合法还原：去掉 LegacyDisable 值，或整键删除（键是 apply 新建的）
                $found = ($deletedSections -contains $full)
                if (-not $found) {
                    foreach ($v in @($sectionVals[$full])) {
                        if ($v -match '^"LegacyDisable"=-') { $found = $true }
                    }
                }
                if (-not $found) { $okItem = $false }
            } else {
                $n = @($sectionVals[$full]).Count
                # 只数**直接**子段：WBPLAN 的 keys= 记的是 GetSubKeyNames()（一层），
                # 数所有后代段的话，遇到"子键下面还有子键"就会大于 keys=，变成假警报。
                $subN = 0
                $pfx = $full + '\'
                foreach ($sn in $sectionNames) {
                    if (-not $sn.StartsWith($pfx)) { continue }
                    $rest = $sn.Substring($pfx.Length)
                    if ($rest.IndexOf('\') -lt 0) { $subN++ }
                }
                if ($null -ne $w.Vals) {
                    # 先看子键：丢了一个子键段，它的值会掉进父段，值数也会跟着不对 ——
                    # 先报子键，诊断才指得准（动词的命根子是 command 子键）。
                    if ($null -ne $w.Keys -and $subN -ne $w.Keys) {
                        $okItem = $false
                        $detail = ('还原段里有 ' + $subN + ' 个子键段，改动时原有 ' + $w.Keys + ' 个 —— 还原不完整（动词缺 command 就是个空壳）')
                    } elseif ($n -ne $w.Vals) {
                        $okItem = $false
                        $detail = ('还原段里有 ' + $n + ' 条值，改动时这条键原有 ' + $w.Vals + ' 条 —— 还原不完整')
                    }
                } elseif ($n -eq 0) {
                    [void]$warns.Add('delete 段为空且无从核对原值数: ' + $w.Target)
                }
            }
        } else {
            $okItem = $false
        }

        if ($okItem) {
            Say ('  [OK]   ' + $w.Action + '  ' + $w.Target)
        } else {
            if (-not $detail) { $detail = '还原脚本里找不到对应动作' }
            Say ('  [FAIL] ' + $w.Action + '  ' + $w.Target + '   —— ' + $detail)
            [void]$miss.Add($w.Action + ' ' + $w.Target)
        }
    }
    if ($miss.Count -gt 0) {
        Say ('[FAIL] ' + $miss.Count + ' 项改动了但还原脚本覆盖不到，导入后会留残渣')
        [void]$problems.Add('改动未覆盖')
    } else {
        Say '[OK]   每一项改动都有对应还原动作'
    }
} else {
    # --- 启发式模式：没有 WBPLAN，只能拿实时名单猜 ---
    Say '=== 禁用名单覆盖（启发式）==='
    Say '  [WARN] 本脚本没有 WBPLAN 清单，无法核对"改过什么"。'
    Say '         下面只能拿**当前**禁用名单去比，名单若在生成后被改过会误报/漏报。'
    [void]$warns.Add('覆盖检查为启发式')

    $blockedLive = @()
    $bk = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey(
        'Software\Microsoft\Windows\CurrentVersion\Shell Extensions\Blocked')
    if ($bk) { $blockedLive = $bk.GetValueNames(); $bk.Close() }

    if ($blockedLive.Count -eq 0) {
        Say '  [OK]   当前禁用名单为空，无需覆盖'
    } elseif ($blockedWholeKeyDeleted) {
        Say ('  [OK]   当前禁用名单 ' + $blockedLive.Count + ' 项，还原脚本用"整键删除 Blocked"清除')
        Say '         （注意：名单里若混有本次操作之前就存在的屏蔽项，会一并清掉）'
    } elseif ($blockedInReg.Count -eq 0) {
        Say ('  [FAIL] 当前禁用名单有 ' + $blockedLive.Count + ' 项，但脚本里没有任何取消屏蔽的条目')
        [void]$problems.Add('禁用名单未覆盖')
    } else {
        $missing = @($blockedLive | Where-Object { $blockedInReg -notcontains $_ })
        if ($missing.Count -eq 0) {
            Say ('  [OK]   当前名单 ' + $blockedLive.Count + ' 项，脚本覆盖 ' + $blockedInReg.Count + ' 项')
        } else {
            Say ('  [FAIL] 脚本漏掉 ' + $missing.Count + ' 项当前生效的屏蔽:')
            foreach ($m in $missing) { Say ('         ' + $m) }
            [void]$problems.Add('禁用名单遗漏')
        }
    }
}

# ------------------------------------------------------------ 结论

Say ''
foreach ($w in $warns) { Say ('[WARN] ' + $w) }
if ($problems.Count -eq 0) {
    Say '结论: 全部通过，可以导入'
} else {
    Say ('结论: 有 ' + $problems.Count + ' 处问题（' + ($problems -join '、') + '），导入前需修正')
}

$text = $out.ToString()
if ($Quiet) {
    $short = @($text -split "`n" | Where-Object { $_ -match '^\s*(结论|\[FAIL\]|\[WARN\])' })
    Write-Output ($short -join "`n")
} else {
    Write-Output $text
}

if ($problems.Count -gt 0) { exit 1 }
