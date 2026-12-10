#Requires -Version 5.1
<#
.SYNOPSIS
    按计划文件移除右键菜单项，并自动生成可一键回滚的还原脚本。

.DESCRIPTION
    读取 plan.json，对每一项：
      1. 先快照原状态（键的完整子树 / 原默认值 / 已有禁用项）
      2. 应用改动（真删 / 禁用名单 / LegacyDisable）
      3. 逐项回读校验，失败的项如实列出，不静默
    最后生成 UTF-16 LE + BOM 的 .reg 还原脚本。

    只写 HKCU，不需要管理员权限。

.PARAMETER Plan
    计划文件路径（JSON）。

.PARAMETER DryRun
    只打印将要做什么，不实际修改注册表和写文件。

.EXAMPLE
    .\apply.ps1 -Plan plan.json

.EXAMPLE
    .\apply.ps1 -Plan plan.json -DryRun
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$Plan,
    [switch]$DryRun
)

$ErrorActionPreference = 'Stop'

$HKCU = [Microsoft.Win32.Registry]::CurrentUser
$BlockedPath = 'Software\Microsoft\Windows\CurrentVersion\Shell Extensions\Blocked'
$GuidRegex = '^\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\}$'

# ---------------------------------------------------------------- 工具

# 右键菜单挂载点的形状约束 + 黑名单。以前这里是 .+，Software\Classes\CLSID\{...}\shell\x
# 这种根本不在右键菜单上的位置也能过，"精确落在"名不副实。
# 允许两类：已知的标准挂载点；以及单段的类名（.zip、lnkfile、360zip.ZIP 这类
# 扩展名/ProgID —— ProgID 不一定带点，lnkfile 就是）。
# 这不是严格白名单：单段类名那条等于放行任何单段名，靠下面的 CLSID/WOW6432Node 黑名单挡。
$MountPattern = '^(?:\*|AllFilesystemObjects|Directory(?:\\Background)?|Folder|DesktopBackground|Drive|LibraryFolder(?:\\background)?|\.[^\\]+|SystemFileAssociations\\[^\\]+|[A-Za-z0-9][^\\]*)$'

function Test-SafeMenuPath {
    <#
        范围护栏：只允许动"右键菜单项"本身这一层，且动作必须和路径类型对得上。

        delete  : Software\Classes\<mount>\shell\<verb>
                  Software\Classes\<mount>\shellex\ContextMenuHandlers\<name>
        disable : 只允许 shell\<verb>。给 shellex 处理器写 LegacyDisable 不会生效
                  （铁律 1），回读却"成功" —— 是一条全绿的空操作链，必须拒。

        其它一律拒绝：计划文件写错一行就会整树删掉别的键。
    #>
    param([string]$Path, [string]$Action)

    if (-not $Path) { return @{ Ok = $false; Reason = '路径为空' } }
    if ($Path -match '\.\.') { return @{ Ok = $false; Reason = '路径含 ..' } }
    if ($Path -match '^\\' -or $Path -match '\\$') { return @{ Ok = $false; Reason = '路径首尾有反斜杠' } }
    if ($Path -notmatch '^Software\\Classes\\') {
        return @{ Ok = $false; Reason = '不在 Software\Classes 下，超出右键菜单范围' }
    }
    if ($Path -match '\\(CLSID|WOW6432Node|Interface|TypeLib|AppID)\\') {
        return @{ Ok = $false; Reason = '落在 CLSID / 组件注册位置，不是右键菜单项' }
    }

    $mount = $null
    if ($Path -match '^Software\\Classes\\(?<m>.+)\\shell\\[^\\]+$') {
        # 静态动词：delete（HKCU 独有时真删）与 disable（写 LegacyDisable）都合法
        $mount = $matches['m']
    } elseif ($Path -match '^Software\\Classes\\(?<m>.+)\\shellex\\ContextMenuHandlers\\[^\\]+$') {
        $mount = $matches['m']
        if ($Action -ne 'delete') {
            return @{ Ok = $false; Reason = ('LegacyDisable 不能写在 shellex 处理器上 —— 不生效；处理器只能真删或进屏蔽名单（动作=' + $Action + '）') }
        }
    } else {
        return @{ Ok = $false; Reason = '不是 shell\<verb> 或 shellex\ContextMenuHandlers\<name> 的精确路径' }
    }

    if ($mount -like 'ext:*') {
        return @{ Ok = $false; Reason = '挂载段带 ext: 前缀 —— 那是扫描器给人看的标签，不是注册表段名；真实路径是 Software\Classes\.zip\...' }
    }
    if ($mount -notmatch $MountPattern) {
        return @{ Ok = $false; Reason = ('挂载段 "' + $mount + '" 不在右键菜单挂载点的形状约束里') }
    }
    return @{ Ok = $true; Reason = $null }
}

function ConvertTo-HexString {
    param([byte[]]$Bytes)
    if (-not $Bytes -or $Bytes.Length -eq 0) { return '' }
    return (($Bytes | ForEach-Object { $_.ToString('X2') }) -join ',')
}

function Format-RegValue {
    param([string]$Name, $Value, [Microsoft.Win32.RegistryValueKind]$Kind)

    if ($Name -eq '') { $head = '@' } else { $head = '"' + ($Name -replace '\\','\\' -replace '"','\"') + '"' }

    switch ($Kind) {
        'String' {
            $v = [string]$Value
            $v = $v -replace '\\','\\' -replace '"','\"'
            return $head + '="' + $v + '"'
        }
        'DWord' {
            return $head + '=dword:' + ('{0:x8}' -f [uint32]$Value)
        }
        'QWord' {
            # hex(b) 期望小端序原样字节。BitConverter 在 Windows 上本身就是小端，
            # 之前"再倒序一次"会让还原出来的 QWord 值完全错误。
            $b = [System.BitConverter]::GetBytes([uint64]$Value)
            if (-not [System.BitConverter]::IsLittleEndian) { [array]::Reverse($b) }
            return $head + '=hex(b):' + (ConvertTo-HexString $b)
        }
        'ExpandString' {
            $b = [System.Text.Encoding]::Unicode.GetBytes([string]$Value + [char]0)
            return $head + '=hex(2):' + (ConvertTo-HexString $b)
        }
        'MultiString' {
            $arr = @()
            if ($Value -is [array]) { $arr = $Value } else { $arr = @([string]$Value) }
            $s = ($arr -join [char]0) + [char]0 + [char]0
            $b = [System.Text.Encoding]::Unicode.GetBytes($s)
            return $head + '=hex(7):' + (ConvertTo-HexString $b)
        }
        'Binary' {
            return $head + '=hex:' + (ConvertTo-HexString ([byte[]]$Value))
        }
        default {
            $b = [System.Text.Encoding]::Unicode.GetBytes([string]$Value + [char]0)
            return $head + '=hex(2):' + (ConvertTo-HexString $b)
        }
    }
}

function Export-KeyToReg {
    <# 递归把一棵键导出为 .reg 文本（不含 [path] 之前的空行处理）。 #>
    param($Root, [string]$Path, [string]$RegRoot, [System.Text.StringBuilder]$Sb)

    $k = $Root.OpenSubKey($Path)
    if (-not $k) { return }

    [void]$Sb.AppendLine('[' + $RegRoot + '\' + $Path + ']')

    foreach ($n in $k.GetValueNames()) {
        $kind = $k.GetValueKind($n)
        $val = $k.GetValue($n, $null, [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames)
        [void]$Sb.AppendLine((Format-RegValue -Name $n -Value $val -Kind $kind))
    }
    if ($k.GetValueNames().Count -eq 0 -and $k.GetSubKeyNames().Count -eq 0) {
        [void]$Sb.AppendLine('; (空键)')
    }
    [void]$Sb.AppendLine('')

    foreach ($sub in $k.GetSubKeyNames()) {
        Export-KeyToReg -Root $Root -Path ($Path + '\' + $sub) -RegRoot $RegRoot -Sb $Sb
    }
    $k.Close()
}

# ---------------------------------------------------------------- 读取计划

if (-not (Test-Path -LiteralPath $Plan)) { throw "计划文件不存在: $Plan" }
$json = [System.IO.File]::ReadAllText($Plan, [System.Text.Encoding]::UTF8)
$p = $json | ConvertFrom-Json

$outDir = $p.outputDir
if (-not $outDir) {
    $outDir = Join-Path ([Environment]::GetFolderPath('Desktop')) ('右键菜单备份_' + (Get-Date -Format 'yyyyMMdd_HHmmss'))
}
if (-not $DryRun) {
    if (-not (Test-Path -LiteralPath $outDir)) { [void](New-Item -ItemType Directory -Path $outDir -Force) }
}

$report = New-Object System.Collections.ArrayList
function Add-Result {
    # 三态：OK（做了）/ SKIP（本来就没事可做，重跑会大量出现）/ FAIL（该做没做成）
    # 只有 OK 和 FAIL 是"这次执行的结果"，SKIP 单独计数，免得重跑时满屏红。
    param([string]$Action, [string]$Target, [string]$Note, [bool]$Ok, [switch]$Skip)
    $st = 'FAIL'
    if ($Ok) { $st = 'OK' }
    if ($Skip) { $st = 'SKIP' }
    [void]$report.Add([pscustomobject]@{ Action=$Action; Target=$Target; Note=$Note; Ok=$Ok; Status=$st })
}

# 还原脚本内容收集
$restoreSections = New-Object System.Collections.ArrayList
# 实际改动过的项（写进还原脚本末尾的 WBPLAN 清单，供 verify.ps1 核对）
$applied = New-Object System.Collections.ArrayList

# ---------------------------------------------------------------- 1. 禁用名单

$toBlock = @()
if ($p.block) { $toBlock = @($p.block) }

$blockedKey = $HKCU.OpenSubKey($BlockedPath)
$existingBlocked = @()
if ($blockedKey) { $existingBlocked = $blockedKey.GetValueNames(); $blockedKey.Close() }

foreach ($b in $toBlock) {
    $clsid = [string]$b.clsid
    $label = [string]$b.label
    if (-not $clsid) { continue }

    # 非法 GUID 写进名单没有任何作用，只会污染名单
    if ($clsid -notmatch $GuidRegex) {
        Add-Result 'block' $clsid "$label  [拒绝] 不是合法 GUID，写进名单也不会生效" $false
        continue
    }

    if ($existingBlocked -contains $clsid) {
        Add-Result 'block' $clsid "$label  (已在名单中，无需再做)" $true -Skip
        continue
    }

    $ok = $false
    if ($DryRun) {
        Add-Result 'block' $clsid "$label  [DryRun]" $true
    } else {
        try {
            $bk = $HKCU.CreateSubKey($BlockedPath)
            $bk.SetValue($clsid, '', [Microsoft.Win32.RegistryValueKind]::String)
            $bk.Close()
            $chk = $HKCU.OpenSubKey($BlockedPath)
            $ok = ($chk.GetValueNames() -contains $clsid)
            $chk.Close()
            if ($ok) {
                Add-Result 'block' $clsid "$label" $true
            } else {
                Add-Result 'block' $clsid "$label  写入后回读不到，未生效" $false
            }
        } catch {
            Add-Result 'block' $clsid "$label  失败: $($_.Exception.Message)" $false
        }
    }

    # 只有确实写成功了才生成对应的还原条目
    if ($ok) {
        [void]$restoreSections.Add(@"
; 取消屏蔽 $label ($clsid)
[HKEY_CURRENT_USER\$BlockedPath]
"$clsid"=-

"@)
        [void]$applied.Add([pscustomobject]@{ Action = 'block'; Target = $clsid })
    }
}

# ---------------------------------------------------------------- 2. 真删（仅限 HKCU 且只注册在用户级）

$toDelete = @()
if ($p.delete) { $toDelete = @($p.delete) }

foreach ($d in $toDelete) {
    $path = [string]$d.path
    $note = [string]$d.note
    if (-not $path) { continue }

    # 范围护栏：只允许删右键菜单项本身，且动作必须与路径类型匹配
    $guard = Test-SafeMenuPath -Path $path -Action 'delete'
    if (-not $guard.Ok) {
        Add-Result 'delete' $path "$note  [拒绝] $($guard.Reason)" $false
        continue
    }

    # 安全检查：HKLM 若也有同名键，真删无效，必须换手段
    $lpath = $path -replace '^Software\\','SOFTWARE\'
    $lmk = [Microsoft.Win32.Registry]::LocalMachine.OpenSubKey($lpath)
    if ($lmk) {
        $lmk.Close()
        if ($path -match '\\shellex\\') {
            $hint = '改用 block（写禁用名单）'
        } else {
            $hint = '改用 disable（写 LegacyDisable）'
        }
        Add-Result 'delete' $path "$note  [拒绝] HKLM 同路径也存在，真删无效，请$hint" $false
        continue
    }

    $k = $HKCU.OpenSubKey($path)
    if (-not $k) {
        # 刚扫完就执行，这条键不该不在。两种可能：已经处理过（重跑），或者路径拼错。
        # 记成"跳过"而不是"成功"——成功会变成全绿但什么都没做；也不是"失败"，
        # 否则重跑一遍已经完成的计划会满屏报错，比真出错还吓人。
        Add-Result 'delete' $path "$note  (HKCU 下已不存在：多半是这条早处理过；若不是重跑，请核对路径)" $true -Skip
        continue
    }
    # 删之前记下这条键里有多少值/子键。还原段是否"看起来是空的"就靠它核对 ——
    # 空键本身合法，但值丢光的还原段长得一模一样，光看段是发现不了的。
    $valN = $k.GetValueNames().Count
    $subN = $k.GetSubKeyNames().Count
    $k.Close()

    if ($DryRun) {
        Add-Result 'delete' $path "$note  [DryRun]" $true
    } else {
        # 先完整导出（必须删之前做），但只有删除真的成功了才收进还原脚本
        $dump = New-Object System.Text.StringBuilder
        Export-KeyToReg -Root $HKCU -Path $path -RegRoot 'HKEY_CURRENT_USER' -Sb $dump

        try {
            $HKCU.DeleteSubKeyTree($path, $false)
            $gone = -not (Test-Path -LiteralPath ('HKCU:\' + $path))
            Add-Result 'delete' $path "$note" $gone
            if ($gone) {
                [void]$restoreSections.Add("; 恢复 $note`n" + $dump.ToString())
                [void]$applied.Add([pscustomobject]@{ Action = 'delete'; Target = $path; Vals = $valN; Keys = $subN })
            }
        } catch {
            Add-Result 'delete' $path "$note  失败: $($_.Exception.Message)" $false
        }
    }
}

# ---------------------------------------------------------------- 3. LegacyDisable（静态动词）

$toDisable = @()
if ($p.disable) { $toDisable = @($p.disable) }

foreach ($v in $toDisable) {
    $path = [string]$v.path
    $note = [string]$v.note
    if (-not $path) { continue }

    $guard = Test-SafeMenuPath -Path $path -Action 'disable'
    if (-not $guard.Ok) {
        Add-Result 'disable' $path "$note  [拒绝] $($guard.Reason)" $false
        continue
    }

    $hadIt = $false
    $keyExisted = $false
    $k = $HKCU.OpenSubKey($path)
    if ($k) { $keyExisted = $true; $hadIt = ($null -ne $k.GetValue('LegacyDisable')); $k.Close() }

    $ok = $false
    if ($DryRun) {
        if ($hadIt) {
            Add-Result 'disable' $path "$note  (LegacyDisable 本来就有，无需再做) [DryRun]" $true -Skip
        } else {
            Add-Result 'disable' $path "$note  [DryRun]" $true
        }
    } else {
        try {
            $k = $HKCU.CreateSubKey($path)
            $k.SetValue('LegacyDisable', '', [Microsoft.Win32.RegistryValueKind]::String)
            $k.Close()
            $chk = $HKCU.OpenSubKey($path)
            $ok = ($null -ne $chk.GetValue('LegacyDisable'))
            $chk.Close()
            if ($ok) {
                # 本来就写着 LegacyDisable 的，和"已在屏蔽名单里"是同一种情况：无事可做
                if ($hadIt) {
                    Add-Result 'disable' $path "$note  (LegacyDisable 本来就有，无需再做)" $true -Skip
                } else {
                    Add-Result 'disable' $path "$note" $true
                }
            } else {
                Add-Result 'disable' $path "$note  写入后回读不到，未生效" $false
            }
        } catch {
            Add-Result 'disable' $path "$note  失败: $($_.Exception.Message)" $false
        }
    }

    # 只有写成功、且原本没有这个值，才需要还原条目
    if ($ok -and -not $hadIt) {
        if ($keyExisted) {
            $sec = "; 恢复 $note`n" + '[HKEY_CURRENT_USER\' + $path + ']' + "`n" + '"LegacyDisable"=-' + "`n`n"
        } else {
            # 这个键是本次为写 LegacyDisable 新建的，还原要把整键删掉，
            # 否则 HKCU 里会留下一个空壳键（下次扫描还会被算进来）
            $sec = "; 恢复 $note（本次新建的键，整键删除）`n" + '[-HKEY_CURRENT_USER\' + $path + ']' + "`n`n"
        }
        [void]$restoreSections.Add($sec)
        [void]$applied.Add([pscustomobject]@{ Action = 'disable'; Target = $path; Vals = 1; Keys = 0 })
    }
}

# ---------------------------------------------------------------- 4. 写还原脚本

$restorePath = $null
if (-not $DryRun -and $restoreSections.Count -gt 0) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('Windows Registry Editor Version 5.00')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('; ==========================================================')
    [void]$sb.AppendLine('; 右键菜单还原脚本')
    [void]$sb.AppendLine('; 生成时间: ' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'))
    [void]$sb.AppendLine(';')
    [void]$sb.AppendLine('; 用法:')
    [void]$sb.AppendLine(';   1. 双击本文件，出现 UAC / 确认提示时选"是"')
    [void]$sb.AppendLine(';   2. 确认没有正在进行的复制/移动任务 —— 重启资源管理器会中断它们')
    [void]$sb.AppendLine(';   3. 重启资源管理器，菜单才会刷新：')
    [void]$sb.AppendLine(';      任务管理器 -> Windows 资源管理器 -> 右键"重新启动"')
    [void]$sb.AppendLine(';   4. 或在 PowerShell 里执行: Stop-Process -Name explorer -Force')
    [void]$sb.AppendLine(';')
    [void]$sb.AppendLine('; 本文件只动 HKEY_CURRENT_USER，不需要管理员权限。')
    [void]$sb.AppendLine('; 编码为 UTF-16 LE + BOM，请勿另存为 UTF-8。')
    [void]$sb.AppendLine('; ==========================================================')
    [void]$sb.AppendLine('')

    foreach ($sec in $restoreSections) {
        [void]$sb.AppendLine($sec)
    }

    # 机器可读的操作清单：verify.ps1 据此核对"改过的每一项是否都有还原段"，
    # 不用再去猜、也不用比对会变化的实时名单。
    [void]$sb.AppendLine('; ==========================================================')
    [void]$sb.AppendLine('; 本次实际改动的清单（自动生成，verify.ps1 用来核对，请勿删除）')
    [void]$sb.AppendLine('; ==========================================================')
    foreach ($a in $applied) {
        $line = '; WBPLAN ' + $a.Action + ' ' + $a.Target
        # 带上"这条键原本有几个值/几个子键"，verify 据此判断还原段是不是空壳。
        # 空键本身合法，但值丢光的还原段长得一模一样，只数行是分辨不出来的。
        if ($a.PSObject.Properties['Vals']) { $line = $line + ' vals=' + $a.Vals + ' keys=' + $a.Keys }
        [void]$sb.AppendLine($line)
    }
    [void]$sb.AppendLine('')

    $restorePath = Join-Path $outDir '还原右键菜单.reg'
    # 段落字符串里带 `n，和 AppendLine 的 `r`n 混在一起会得到混合换行。
    # regedit 对裸 LF 的容忍度不保证，统一成 CRLF。
    $regText = $sb.ToString() -replace "`r?`n", "`r`n"
    [System.IO.File]::WriteAllText($restorePath, $regText, [System.Text.Encoding]::Unicode)
}

# ---------------------------------------------------------------- 5. 报告

$fail = @($report | Where-Object { $_.Status -eq 'FAIL' })
$skipN = @($report | Where-Object { $_.Status -eq 'SKIP' }).Count
$okCount = @($report | Where-Object { $_.Status -eq 'OK' }).Count

$out = New-Object System.Text.StringBuilder
[void]$out.AppendLine('')
[void]$out.AppendLine('================ 执行结果 ================')
foreach ($r in $report) {
    $mark = $r.Status
    while ($mark.Length -lt 4) { $mark += ' ' }
    [void]$out.AppendLine(("[{0}] {1,-8} {2}" -f $mark, $r.Action, $r.Target))
    if ($r.Note) { [void]$out.AppendLine('        ' + $r.Note) }
}
[void]$out.AppendLine('')
$sum = '================ 成功 ' + $okCount + ' 项 / 跳过 ' + $skipN + ' 项 / 失败 ' + $fail.Count + ' 项 ================'
[void]$out.AppendLine($sum)
if ($skipN -gt 0) {
    [void]$out.AppendLine('（"跳过" = 这项本来就没东西可动：已在屏蔽名单里、已经写过 LegacyDisable、或键已经被删过。重跑计划会大量出现，属正常。）')
}

if ($restorePath) {
    [void]$out.AppendLine('还原脚本: ' + $restorePath)
}

if ($DryRun) {
    [void]$out.AppendLine('（DryRun 模式，未修改任何注册表）')
} else {
    [void]$out.AppendLine('')
    [void]$out.AppendLine('下一步：重启资源管理器使改动生效')
    [void]$out.AppendLine('  Stop-Process -Name explorer -Force')
    [void]$out.AppendLine('')
    [void]$out.AppendLine('重启前确认没有正在进行的复制/移动 —— explorer 托管的复制任务会被中断。')
    [void]$out.AppendLine('务必右键实际看一眼再向用户汇报；没重启的话右键不会变。')
    [void]$out.AppendLine('')
    [void]$out.AppendLine('提醒：这里只处理注册表项。Win11 新菜单里由应用包声明、')
    [void]$out.AppendLine('      或第三方工具注入的条目不在范围内，别向用户承诺"全清干净了"。')
}

Write-Output $out.ToString()
