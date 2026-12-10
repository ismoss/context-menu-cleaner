#Requires -Version 5.1
<#
.SYNOPSIS
    扫描 Windows 右键菜单的注册项（分别读 HKLM 与 HKCU，不做合并）。

.DESCRIPTION
    覆盖范围（能扫到）：
      - 扩展处理器 shellex\ContextMenuHandlers —— 9 类对象
      - 静态动词 shell\<verb> —— 7 类对象
      - 按文件扩展名注册的处理器，三条路都扫：
          HKCR\.ext\shellex\ContextMenuHandlers            （直接挂在扩展名下）
          HKCR\.ext 默认值 → ProgID → HKCR\<ProgID>\shellex（360压缩等走这条，
                                                            只枚举 .ext 会整片漏掉）
          HKCR\SystemFileAssociations\<类型>\shellex        （图片/音频/文件夹等按类别注册）

    每个条目都带两个"位置"字段，别混用：
      Mount    给人看的标签（'*'、'Directory'、'ext:.zip'、'sfa:image'、'progid:360zip.ZIP'）
      RegMount 真实注册表段名（'.zip'、'SystemFileAssociations\image'、'360zip.ZIP'）
    拼路径必须用 RegMount。拿 Mount 拼会得到 Software\Classes\ext:.zip\... 这种不存在的键，
    apply 查不到会报"不存在，跳过"并记 OK，形成一条全绿的假成功链。

    不在覆盖范围（输出里会明确列出，不要假装扫到了）：
      - Win11 新菜单里由应用包（MSIX / 稀疏包）清单声明的条目 —— 注册表里根本没有
      - 只注册在 HKLM\Software\Classes\WOW6432Node 下的项（普通权限读不到全貌）
      - 「发送到」菜单 —— 是 %APPDATA%\Microsoft\Windows\SendTo 下的快捷方式文件
      - 第三方工具运行时注入的项

.PARAMETER Format
    Brief 默认交付用：直接出「菜单项 → 用途 → 建议删/留」的分类表格
    Text  按注册表结构逐项列出（排查用）
    Json  原始结构化数据，供进一步筛选。**不能**直接喂给 apply.ps1
    Plan  生成 apply.ps1 能直接读的计划骨架（只预填"客观无用"的候选，需人工核对）

.PARAMETER OutFile
    写入文件，同时仍在控制台输出。Brief 模式下会在旁边再写一个同名 .json，
    内容为「编号 → 注册表操作」的映射。

.PARAMETER OnlyProblems
    只看有问题的项。不含 BLOCKED（已在禁用名单）/ DISABLED（已写 LegacyDisable）
    这类"已处理完"的项，避免反复出现。

.PARAMETER SkipExtensionScan
    跳过按扩展名的扫描（HKCR\.ext\shellex），机器上装了极多文件类型时可用来提速。

.PARAMETER SkipPackageScan
    跳过应用包（MSIX）清单扫描。该步骤要读每个包的 AppxManifest.xml，机器上包多时较慢。

.EXAMPLE
    .\scan.ps1 -OnlyProblems

.EXAMPLE
    .\scan.ps1 -Format Plan -OutFile plan.json
#>
[CmdletBinding()]
param(
    [ValidateSet('Brief','Text','Json','Plan')]
    [string]$Format = 'Brief',
    [string]$OutFile,
    [switch]$OnlyProblems,
    [switch]$SkipExtensionScan,
    [switch]$SkipPackageScan,
    # 文本输出里展开"按扩展名注册"的处理器。不加时只给一行计数 ——
    # 同一款软件常在十几个扩展名上各注册一份，全列会淹掉真正要看的内容。
    [switch]$IncludeExtensions
)

$ErrorActionPreference = 'Stop'

# ---------------------------------------------------------------- 常量

# 扩展处理器的挂载点（9 类）
$HandlerMounts = @(
    '*'
    'AllFilesystemObjects'
    'Directory'
    'Directory\Background'
    'Folder'
    'DesktopBackground'
    'Drive'
    'LibraryFolder'
    'LibraryFolder\background'
)

# 静态动词的挂载点（7 类）
$VerbMounts = @(
    '*'
    'AllFilesystemObjects'
    'Directory'
    'Directory\Background'
    'Folder'
    'DesktopBackground'
    'Drive'
)

$Hives = @(
    @{ Name = 'HKCU'; Root = [Microsoft.Win32.Registry]::CurrentUser }
    @{ Name = 'HKLM'; Root = [Microsoft.Win32.Registry]::LocalMachine }
)

$GuidRegex = '^\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\}$'

# Windows 自带动词的键名。判重时保留这一条，删后加的那一条。
$SystemVerbNames = @(
    'cmd','open','openas','print','printto','edit','play','preview','sendto','runas',
    'find','pin','properties','delete','rename','copyaspath','pintohome','rotate',
    'setdesktopbackground','new','share','giveaccess','cast to device','restore previous versions'
)

# ---------------------------------------------------------------- 工具函数

function Resolve-CommandPath {
    <#
        从 command 默认值解析出可执行文件路径。

        未加引号且路径含空格时（C:\Program Files\...），不能按第一个空格截断 ——
        那会把 C:\Program 当成路径，活项被误判成死链。做法是逐段拼接，
        取第一个真实存在的文件。

        返回 @{ Path; Exists; Confident }
        Confident=$false 表示解析不可靠（裸程序名且 PATH 里也找不到等），
        调用方此时**不应**判定死链，只标 EXE-UNRESOLVED 供人工看。
    #>
    param([string]$Command)

    $result = [pscustomobject]@{ Path = $null; Exists = $false; Confident = $false }
    if (-not $Command) { return $result }

    $c = $Command.Trim()
    if (-not $c) { return $result }

    # 情况一：引号包裹，引号内即路径
    if ($c.StartsWith('"')) {
        $end = $c.IndexOf('"', 1)
        if ($end -gt 0) {
            $p = $c.Substring(1, $end - 1)
            $p = [Environment]::ExpandEnvironmentVariables($p)
            # 展开后仍有 %...% 说明是不认识的变量。以前这里把它删掉再判存在性，
            # 结果活项被自信地判成 EXE-MISSING。现在改成"判不了"。
            if ($p -match '%[^%]+%') {
                $result.Path = $p
                $result.Confident = $false
                return $result
            }
            $result.Path = $p
            $result.Exists = [System.IO.File]::Exists($p)
            $result.Confident = $true
            return $result
        }
    }

    # 情况二：未加引号，逐段拼接找真实存在的文件（覆盖到全部段，实测深层路径最多十几段）
    $tokens = @($c -split '\s+' | Where-Object { $_ -ne '' })
    if ($tokens.Count -eq 0) { return $result }

    $limit = [Math]::Min($tokens.Count, 16)
    for ($n = 1; $n -le $limit; $n++) {
        $cand = ($tokens[0..($n - 1)] -join ' ')
        $cand = [Environment]::ExpandEnvironmentVariables($cand)
        if ([System.IO.File]::Exists($cand)) {
            $result.Path = $cand
            $result.Exists = $true
            $result.Confident = $true
            return $result
        }
    }

    # 都没命中：取首段作为猜测路径
    $first = [Environment]::ExpandEnvironmentVariables($tokens[0])
    $result.Path = $first

    if ($first -match '%[^%]+%') {
        # 不认识的变量，展开不了 → 判不了存在性
        $result.Confident = $false
    } elseif ($first -match '^[A-Za-z]:\\' -or $first -match '^\\\\') {
        # 绝对路径却不存在 —— 可信判定
        $result.Exists = $false
        $result.Confident = $true
    } else {
        # 裸文件名（rundll32.exe 之类）→ 去 PATH 里找
        $found = $false
        try {
            foreach ($dir in ($env:Path -split ';')) {
                if ($found -or -not $dir) { continue }
                if ([System.IO.File]::Exists((Join-Path $dir $first))) { $found = $true }
            }
        } catch { }
        if ($found) { $result.Exists = $true; $result.Confident = $true }
        else { $result.Confident = $false }   # 判不了，别乱标死链
    }
    return $result
}

function Test-FileThere {
    param([string]$Path)
    if (-not $Path) { return $false }
    if ($Path.StartsWith('@')) { return $true }   # MUI 资源，无法判定
    try { return [System.IO.File]::Exists($Path) } catch { return $false }
}

function Resolve-Clsid {
    <# 返回 @{ Name; Dll; DllExists; Found; Where } #>
    param([string]$Clsid)

    $cands = @(
        @{ Hive = 'HKLM';   Root = [Microsoft.Win32.Registry]::LocalMachine; Path = "SOFTWARE\Classes\CLSID\$Clsid" }
        @{ Hive = 'HKLM32'; Root = [Microsoft.Win32.Registry]::LocalMachine; Path = "SOFTWARE\Classes\WOW6432Node\CLSID\$Clsid" }
        @{ Hive = 'HKCU';   Root = [Microsoft.Win32.Registry]::CurrentUser;  Path = "SOFTWARE\Classes\CLSID\$Clsid" }
    )

    foreach ($c in $cands) {
        $k = $c.Root.OpenSubKey($c.Path)
        if (-not $k) { continue }
        $name = [string]$k.GetValue('')
        $k.Close()

        $dll = $null
        $ip = $c.Root.OpenSubKey($c.Path + '\InprocServer32')
        if ($ip) {
            $dll = [string]$ip.GetValue('')
            if (-not $dll) { $dll = [string]$ip.GetValue('CodeBase') }
            $ip.Close()
        }
        if (-not $dll) {
            $ls = $c.Root.OpenSubKey($c.Path + '\LocalServer32')
            if ($ls) { $dll = [string]$ls.GetValue(''); $ls.Close() }
        }
        if ($dll) { $dll = [Environment]::ExpandEnvironmentVariables($dll) }

        return [pscustomobject]@{
            Name      = $name
            Dll       = $dll
            DllExists = (Test-FileThere $dll)
            Found     = $true
            Where     = $c.Hive
        }
    }

    return [pscustomobject]@{ Name=$null; Dll=$null; DllExists=$false; Found=$false; Where=$null }
}

function Get-BlockedList {
    $k = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey(
        'Software\Microsoft\Windows\CurrentVersion\Shell Extensions\Blocked')
    if (-not $k) { return @() }
    $names = $k.GetValueNames()
    $k.Close()
    return $names
}

function Get-KeyValueMap {
    param($Key)
    $map = @{}
    foreach ($n in $Key.GetValueNames()) {
        $map[$n] = [string]$Key.GetValue($n)
    }
    return $map
}

function Get-PackagedMenuApps {
    <#
        Win11 新菜单里由应用包声明的条目，只能从包清单看。
        AppxManifest.xml 命中 windows.fileExplorerContextMenus 即为候选。
        装在 WindowsApps 下的系统应用常因 ACL 读不到，这种情况计入 Unreadable，不假装扫到。
    #>
    $found = New-Object System.Collections.ArrayList
    $unreadable = 0
    $total = 0

    try { $pkgs = @(Get-AppxPackage -ErrorAction Stop) } catch { $pkgs = @() }

    foreach ($pk in $pkgs) {
        $total++
        $loc = $pk.InstallLocation
        if (-not $loc) { continue }
        $mf = Join-Path $loc 'AppxManifest.xml'
        if (-not (Test-Path -LiteralPath $mf)) { $unreadable++; continue }
        $hit = $false
        try {
            $hit = [bool](Select-String -LiteralPath $mf -Pattern 'windows.fileExplorerContextMenus' -SimpleMatch -Quiet -ErrorAction Stop)
        } catch {
            $unreadable++
            continue
        }
        if ($hit) {
            [void]$found.Add([pscustomobject]@{
                Name    = $pk.Name
                Package = $pk.PackageFullName
                Version = $pk.Version
            })
        }
    }

    return [pscustomobject]@{
        Total      = $total
        Unreadable = $unreadable
        Apps       = @($found)
    }
}

# ---------------------------------------------------------------- 采集

$blocked = Get-BlockedList

$present  = @{}
$handlers = New-Object System.Collections.ArrayList
$verbs    = New-Object System.Collections.ArrayList

function Collect-Handlers {
    param($Hive, [string]$Mount, [string]$RegMount, $RegKey)
    if (-not $RegMount) { $RegMount = $Mount }
    foreach ($sub in $RegKey.GetSubKeyNames()) {
        $sk = $RegKey.OpenSubKey($sub)
        if (-not $sk) { continue }
        $clsid = [string]$sk.GetValue('')
        $ownerHint = $null
        $sk.Close()

        # 少数 Windows 内置项：键名本身就是 CLSID，默认值写的是显示名或不写值
        # （如 {90AA3A4E-...} = "Taskband Pin"、{474C98EE-...} 无默认值）。此时以键名为 CLSID。
        if ($sub -match $GuidRegex) {
            if (-not $clsid) {
                $clsid = $sub
            } elseif ($clsid -notmatch $GuidRegex) {
                $ownerHint = $clsid
                $clsid = $sub
            }
        }

        $key = $RegMount + '|' + $sub.Trim()
        if (-not $present.ContainsKey($key)) { $present[$key] = @() }
        $present[$key] += $Hive.Name

        $flags = @()
        if ($sub.Trim() -ne $sub) { $flags += 'NAME-PADDED' }

        $res = [pscustomobject]@{ Name=$null; Dll=$null; DllExists=$false; Found=$false; Where=$null }
        if ($clsid) {
            if ($clsid -notmatch $GuidRegex) {
                $flags += 'ILLEGAL-GUID'
            } else {
                $res = Resolve-Clsid $clsid
                if (-not $res.Found) { $flags += 'CLSID-NOT-REGISTERED' }
                elseif ($res.Dll -and -not $res.DllExists) { $flags += 'DLL-MISSING' }
            }
        } else {
            $flags += 'EMPTY-CLSID'
        }
        if ($clsid -and ($blocked -contains $clsid)) { $flags += 'BLOCKED' }

        $owner = $res.Name
        if (-not $owner) { $owner = $ownerHint }

        [void]$handlers.Add([pscustomobject]@{
            Kind      = 'handler'
            Hive      = $Hive.Name
            Mount     = $Mount
            RegMount  = $RegMount
            Key       = $sub
            Clsid     = $clsid
            Owner     = $owner
            Impl      = $res.Dll
            ImplThere = $res.DllExists
            ClsidIn   = $res.Where
            Flags     = ($flags -join ',')
        })
    }
}

function Collect-Verbs {
    param($Hive, [string]$Mount, [string]$RegMount, $RegKey)
    if (-not $RegMount) { $RegMount = $Mount }
    foreach ($sub in $RegKey.GetSubKeyNames()) {
        $sk = $RegKey.OpenSubKey($sub)
        if (-not $sk) { continue }
        $vals = Get-KeyValueMap $sk
        $subKeys = $sk.GetSubKeyNames()
        $defVal = [string]$sk.GetValue('')
        $sk.Close()

        $key = $Mount + '|SHELL|' + $sub
        if (-not $present.ContainsKey($key)) { $present[$key] = @() }
        $present[$key] += $Hive.Name

        $flags = @()
        $text = [string]$vals['MUIVerb']
        if ($text) {
            if ($text.StartsWith('@')) { $flags += 'MUI-TEXT' }
        } else {
            $text = $defVal
        }
        if (-not $text -and $subKeys -notcontains 'command') { $text = '(子菜单)' }

        if ($vals.ContainsKey('LegacyDisable')) { $flags += 'DISABLED' }
        if ($vals.ContainsKey('Extended')) { $flags += 'SHIFT-ONLY' }
        if ($vals.ContainsKey('ProgrammaticAccessOnly')) { $flags += 'PROGRAMMATIC' }

        $impl = $null
        $implThere = $true
        $ech = $vals['ExplorerCommandHandler']
        if ($ech) {
            $r = Resolve-Clsid $ech
            $impl = $r.Dll
            $implThere = $r.DllExists
            if ($r.Dll -and -not $r.DllExists) { $flags += 'DLL-MISSING' }
            if (-not $r.Found) { $flags += 'CLSID-NOT-REGISTERED' }
        }

        $cmdRaw = $null
        $ck = $null
        try { $ck = $Hive.Root.OpenSubKey('Software\Classes\' + $Mount + '\shell\' + $sub + '\command') } catch { }
        if ($ck) {
            $cmdRaw = [string]$ck.GetValue('')
            $ck.Close()
            if ($cmdRaw -and -not $ech) {
                $rc = Resolve-CommandPath $cmdRaw
                $impl = $rc.Path
                $implThere = $rc.Exists
                if ($rc.Confident -and -not $rc.Exists) { $flags += 'EXE-MISSING' }
                elseif (-not $rc.Confident) { $flags += 'EXE-UNRESOLVED' }
            }
        }

        [void]$verbs.Add([pscustomobject]@{
            Kind      = 'verb'
            Hive      = $Hive.Name
            Mount     = $Mount
            RegMount  = $RegMount
            Key       = $sub
            Text      = $text
            Clsid     = $ech
            Owner     = $null
            Command   = $cmdRaw
            Impl      = $impl
            ImplThere = $implThere
            ClsidIn   = $null
            Flags     = ($flags -join ',')
        })
    }
}

foreach ($hive in $Hives) {
    foreach ($mount in $HandlerMounts) {
        $k = $hive.Root.OpenSubKey('Software\Classes\' + $mount + '\shellex\ContextMenuHandlers')
        if (-not $k) { continue }
        Collect-Handlers -Hive $hive -Mount $mount -RegKey $k
        $k.Close()
    }

    foreach ($mount in $VerbMounts) {
        $k = $hive.Root.OpenSubKey('Software\Classes\' + $mount + '\shell')
        if (-not $k) { continue }
        Collect-Verbs -Hive $hive -Mount $mount -RegKey $k
        $k.Close()
    }
}

# --- 按扩展名注册的处理器（360压缩等走这条路，不扫就会漏）---
# 三条路都要扫，只扫第一条会整片漏掉 360压缩这类"主注册在 ProgID 下"的软件。
$extScan = [pscustomobject]@{ Exts = 0; ProgIds = 0; Sfa = 0 }
if (-not $SkipExtensionScan) {
    $CR = [Microsoft.Win32.Registry]::ClassesRoot
    $extNames = @()
    try {
        $extNames = @($CR.GetSubKeyNames() | Where-Object { $_ -like '.*' } | Select-Object -Unique)
    } catch { $extNames = @() }

    # 扩展名 → 默认 ProgID / OpenWithProgids，用来定位挂在 ProgID 下的注册
    $progidToExt = @{}
    foreach ($ext in $extNames) {
        try {
            $k = $CR.OpenSubKey($ext)
            if (-not $k) { continue }
            $pv = [string]$k.GetValue('')
            $k.Close()
            if ($pv -and -not $pv.StartsWith('.')) {
                if (-not $progidToExt.ContainsKey($pv)) { $progidToExt[$pv] = $ext }
            }
            $ow = $CR.OpenSubKey($ext + '\OpenWithProgids')
            if ($ow) {
                foreach ($n in $ow.GetValueNames()) {
                    if ($n -and -not $n.StartsWith('.') -and -not $progidToExt.ContainsKey($n)) {
                        $progidToExt[$n] = $ext
                    }
                }
                $ow.Close()
            }
        } catch { }
    }

    # 1) 直接挂在 HKCR\.ext 下
    foreach ($ext in $extNames) {
        foreach ($hive in $Hives) {
            $k = $hive.Root.OpenSubKey('Software\Classes\' + $ext + '\shellex\ContextMenuHandlers')
            if (-not $k) { continue }
            Collect-Handlers -Hive $hive -Mount ('ext:' + $ext) -RegMount $ext -RegKey $k
            $k.Close()
            $extScan.Exts++
        }
    }

    # 2) 挂在 ProgID 下，由扩展名引用（360压缩的主注册就在这里）
    foreach ($pv in @($progidToExt.Keys)) {
        $label = 'ext:' + $progidToExt[$pv]
        foreach ($hive in $Hives) {
            $k = $hive.Root.OpenSubKey('Software\Classes\' + $pv + '\shellex\ContextMenuHandlers')
            if (-not $k) { continue }
            Collect-Handlers -Hive $hive -Mount $label -RegMount $pv -RegKey $k
            $k.Close()
            $extScan.ProgIds++
        }
    }

    # 3) 按文件类别注册（SystemFileAssociations\image / audio / Directory / .txt …）
    $sfaNames = @()
    try {
        $sfa = $CR.OpenSubKey('SystemFileAssociations')
        if ($sfa) { $sfaNames = @($sfa.GetSubKeyNames() | Select-Object -Unique); $sfa.Close() }
    } catch { }
    foreach ($sfaKey in $sfaNames) {
        foreach ($hive in $Hives) {
            $k = $hive.Root.OpenSubKey('Software\Classes\SystemFileAssociations\' + $sfaKey + '\shellex\ContextMenuHandlers')
            if (-not $k) { continue }
            Collect-Handlers -Hive $hive -Mount ('sfa:' + $sfaKey) -RegMount ('SystemFileAssociations\' + $sfaKey) -RegKey $k
            $k.Close()
            $extScan.Sfa++
        }
    }
}

# ---------------------------------------------------------------- 交叉分析

# 1) 判定"是否只注册在用户级"——只看 HKLM 有没有同名键。
#    不能数 $present 的元素个数：同一侧可能有两条同名键（一条正常、一条是遮蔽残渣），
#    数出来是 2，就会误判成"两侧都有"。
foreach ($h in $handlers) {
    $key = $h.RegMount + '|' + $h.Key.Trim()
    if ($h.Hive -ne 'HKCU') { continue }
    if ($present[$key] -contains 'HKLM') {
        if ($h.Flags) { $h.Flags = $h.Flags + ',BOTH-HIVES' } else { $h.Flags = 'BOTH-HIVES' }
    } else {
        if ($h.Flags) { $h.Flags = $h.Flags + ',HKCU-ONLY' } else { $h.Flags = 'HKCU-ONLY' }
    }
}
foreach ($v in $verbs) {
    $key = $v.RegMount + '|SHELL|' + $v.Key
    if ($v.Hive -ne 'HKCU') { continue }
    if ($present[$key] -contains 'HKLM') {
        if ($v.Flags) { $v.Flags = $v.Flags + ',BOTH-HIVES' } else { $v.Flags = 'BOTH-HIVES' }
    } else {
        if ($v.Flags) { $v.Flags = $v.Flags + ',HKCU-ONLY' } else { $v.Flags = 'HKCU-ONLY' }
    }
}

# 2) 同一位置、同一命令、但键名不同的项 → 可见的重复
#
#    判据是"键名"，不是 hive：
#      - 键名相同、两侧各注册一份 = 影子注册。HKCR 合并后只显示一条，不算重复。
#        （上一版按 hive 分组还不够 —— 真正决定是否合并显示的是键名。）
#      - 键名不同、命令相同 = 菜单里实打实出现两条一模一样的，这才是重复。
#
#    另外：一组里只标"多出来的那些"，保留的那一条标 DUP-KEEP。
#    两条都标"多出来的"，用户回"这组全删"就会把这个功能彻底删光。
$repByKey = @{}
foreach ($v in $verbs) {
    if (-not $v.Command) { continue }
    if ($v.Clsid) { continue }
    $sig = $v.RegMount + '|' + $v.Key.ToLower()
    if (-not $repByKey.ContainsKey($sig)) { $repByKey[$sig] = @() }
    $repByKey[$sig] += $v
}

# 每个「位置+键名」取一条代表，HKCU 优先（用户侧那份是实际生效的）
$dupReps = @()
foreach ($k in @($repByKey.Keys)) {
    $grp = @($repByKey[$k])
    $pick = $grp[0]
    foreach ($m in $grp) { if ($m.Hive -eq 'HKCU') { $pick = $m } }
    $dupReps += $pick
}

$dupGroups = $dupReps | Group-Object {
    $_.RegMount + '|' + (($_.Command -replace '\s+', ' ').Trim().ToLowerInvariant())
}

foreach ($g in $dupGroups) {
    if ($g.Count -lt 2) { continue }

    $members = @($g.Group | Sort-Object Key)
    # 保留哪一条：优先系统自带的键名，其次按键名排序的第一条
    $keeper = $members[0]
    foreach ($m in $members) {
        if ($SystemVerbNames -contains $m.Key.ToLower()) { $keeper = $m; break }
    }
    $keepRef = $keeper.Hive + '\' + $keeper.RegMount + '\' + $keeper.Key

    $keepSig = $keeper.RegMount + '|' + $keeper.Key.ToLower()
    foreach ($x in @($repByKey[$keepSig])) {
        if ($x.Flags) { $x.Flags = $x.Flags + ',DUP-KEEP' } else { $x.Flags = 'DUP-KEEP' }
    }

    foreach ($m in $members) {
        if ($m.Key.ToLower() -eq $keeper.Key.ToLower()) { continue }
        $sig = $m.RegMount + '|' + $m.Key.ToLower()
        foreach ($x in @($repByKey[$sig])) {
            $flag = 'DUP-OF:' + $keepRef
            if ($x.Flags) { $x.Flags = $x.Flags + ',' + $flag } else { $x.Flags = $flag }
        }
    }
}

# 3) 同一实现文件被多处注册（仅供了解，不是问题项，不进 -OnlyProblems）
$implGroups = $handlers | Where-Object {
    $_.Impl -and ($_.Impl -notmatch '^[A-Za-z]:\\Windows\\')
} | Group-Object { $_.Impl.ToLower() }
foreach ($g in $implGroups) {
    if ($g.Count -gt 1) {
        foreach ($m in $g.Group) {
            if ($m.Flags) { $m.Flags = $m.Flags + ',SHARED-IMPLx' + $g.Count }
            else { $m.Flags = 'SHARED-IMPLx' + $g.Count }
        }
    }
}

# ---------------------------------------------------------------- 环境信息

$os = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
$prodName = $os.ProductName
if ([int]$os.CurrentBuild -ge 22000) { $prodName = 'Windows 11' }   # ProductName 在 Win11 上仍写 Windows 10
$classic = Test-Path 'HKCU:\Software\Classes\CLSID\{86ca1aa0-34aa-4e8b-a509-50c905bae2a2}'
$isAdmin = $false
try {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    $pr = New-Object Security.Principal.WindowsPrincipal($id)
    $isAdmin = $pr.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
} catch { }

$pkgInfo = [pscustomobject]@{ Total = 0; Unreadable = 0; Apps = @() }
if (-not $SkipPackageScan) {
    $pkgInfo = Get-PackagedMenuApps
}

$envInfo = [pscustomobject]@{
    OS            = "$prodName build $($os.CurrentBuild).$($os.UBR)"
    ClassicMenu   = $classic
    IsAdmin       = $isAdmin
    BlockedCount  = $blocked.Count
    Blocked       = $blocked
    PackagedTotal = $pkgInfo.Total
    PackagedUnread = $pkgInfo.Unreadable
    PackagedApps  = $pkgInfo.Apps
}

# ---------------------------------------------------------------- 输出

$ProblemTags = @('ILLEGAL-GUID','DLL-MISSING','EXE-MISSING','CLSID-NOT-REGISTERED',
                 'NAME-PADDED','EMPTY-CLSID','DUP-OF')

function Test-Problem {
    param([string]$Flags)
    if (-not $Flags) { return $false }
    foreach ($t in $ProblemTags) {
        if ($Flags -match [regex]::Escape($t)) { return $true }
    }
    return $false
}

# ---- Brief 模式：交付用的分类表 ----

if ($Format -eq 'Brief') {

    # -------- 知识库 --------
    $Catalog = @()
    $catFile = Join-Path (Split-Path $PSScriptRoot -Parent) 'references\item-catalog.json'
    if (-not (Test-Path -LiteralPath $catFile)) { $catFile = Join-Path $PSScriptRoot 'item-catalog.json' }
    if (Test-Path -LiteralPath $catFile) {
        try {
            $Catalog = @([System.IO.File]::ReadAllText($catFile, [System.Text.Encoding]::UTF8) | ConvertFrom-Json)
        } catch { $Catalog = @() }
    }

    # -------- 位置标签 --------
    $MountLabel = @{
        '*'                         = '文件'
        'AllFilesystemObjects'      = '文件与文件夹'
        'Directory'                 = '文件夹'
        'Directory\Background'      = '文件夹空白处'
        'Folder'                    = '文件夹图标'
        'DesktopBackground'         = '桌面'
        'Drive'                     = '磁盘'
        'LibraryFolder'             = '库'
        'LibraryFolder\background'  = '库空白处'
    }
    $SfaLabel = @{
        'Directory' = '文件夹'
        'Folder'    = '文件夹图标'
        'Drive'     = '磁盘'
        'image'     = '图片类文件'
        'audio'     = '音频类文件'
        'video'     = '视频类文件'
        'documents' = '文档类文件'
        'text'      = '文本类文件'
    }

    function Get-PositionLabel {
        param([string]$M)
        if ($MountLabel.ContainsKey($M)) { return $MountLabel[$M] }
        if ($M -like 'ext:*') {
            $e = $M.Substring(4)
            if (-not $e) { return '按文件类型' }
            return ($e + ' 文件')
        }
        if ($M -like 'sfa:*') {
            $s = $M.Substring(4)
            if ($SfaLabel.ContainsKey($s)) { return $SfaLabel[$s] }
            return ('按类别 ' + $s)
        }
        return $M
    }

    # 菜单文字里可能带 | 或换行，不转义会把 Markdown 表格撑破、编号错位
    function Format-Cell {
        param([string]$S)
        if (-not $S) { return '' }
        $t = $S -replace '[\r\n\t]+', ' '
        $t = $t -replace '\|', '\|'
        return $t.Trim()
    }

    # -------- 机器状态探测（知识库的 verify 靠它落地，不许凭想象断言） --------
    $appIndex = @()
    foreach ($root in @('HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*',
                        'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*',
                        'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*')) {
        try {
            foreach ($e in @(Get-ItemProperty -Path $root -ErrorAction SilentlyContinue)) {
                if ($e.DisplayName) { $appIndex += [string]$e.DisplayName }
            }
        } catch { }
    }
    $appDirs = @($env:ProgramFiles, ${env:ProgramFiles(x86)}, $env:LOCALAPPDATA) | Where-Object { $_ }

    function Test-AppPresent {
        param([string]$Name)
        if (-not $Name) { return $false }
        foreach ($d in $appIndex) { if ($d -like ('*' + $Name + '*')) { return $true } }
        foreach ($r in $appDirs) {
            try { if (Test-Path -LiteralPath (Join-Path $r $Name)) { return $true } } catch { }
        }
        return $false
    }

    $edition = ''
    try { $edition = [string](Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion').EditionID } catch { }
    $isHome = [bool]($edition -match '^(Core|Home)')

    # -------- 知识库匹配：逐字段比，绝不拼成一坨再拿正则扫 --------
    # 拼字符串匹配是上一版的坑：路径里出现 115、Thunderbird 撞 thunder、
    # Notepad++ 撞 notepad，全靠运气。
    # 优先级：显式 clsid → 显式 key → 逐字段正则（key → owner → 实现文件名 →
    # 菜单文字 → 命令行 → CLSID 片段）。
    # 前两级只有目录条目**真的写了** clsid / key 属性才生效；目前 76 条里一条都没有，
    # 留着是给"某个 CLSID 实测确认过"的条目用的口子，别在文档里说成默认路径。
    # CLSID 放在正则的最后一档：`d6791a63`、`474c98ee` 这类片段本来就是照着 CLSID 写的，
    # 而它们在 ExplorerCommandHandler 值里，不在键名里 —— 不查 clsid 字段就永远匹配不上。
    function Find-Catalog {
        param($FieldMap)
        foreach ($c in $Catalog) {
            if ($c.clsid -and $FieldMap.clsid -and ($c.clsid -eq $FieldMap.clsid)) { return $c }
        }
        foreach ($c in $Catalog) {
            if ($c.key -and $FieldMap.key -and ($c.key.ToLower() -eq $FieldMap.key.ToLower())) { return $c }
        }
        # 循环变量不能叫 $f：PowerShell 变量名不区分大小写，会把参数覆盖掉
        # （上一版就在这栽过 —— 报错是"字符串不包含 OpenSubKey 方法"，很难一眼看出）
        foreach ($fld in @('key', 'owner', 'impl', 'text', 'command', 'clsid')) {
            $val = [string]$FieldMap[$fld]
            if (-not $val) { continue }
            foreach ($c in $Catalog) {
                if (-not $c.sig) { continue }
                $allow = @('key', 'owner', 'impl', 'text', 'command', 'clsid')
                if ($c.fields) { $allow = @($c.fields) }
                if ($allow -notcontains $fld) { continue }
                if ($val -match $c.sig) { return $c }
            }
        }
        return $null
    }

    function Resolve-CatalogAdvice {
        param($Entry, [bool]$DeadFile)
        $advice = [string]$Entry.advice
        $why = [string]$Entry.why
        $v = $Entry.verify
        if (-not $v) { return [pscustomobject]@{ Advice = $advice; Why = $why; Verified = $false } }

        $pass = $false
        switch ([string]$v.when) {
            'app-present' { $pass = (Test-AppPresent $v.app) }
            'app-absent'  { $pass = -not (Test-AppPresent $v.app) }
            'app-any-present' {
                # 同类工具装了任意一个就算"有替代"，别只认一家
                foreach ($nm in @($v.apps)) { if (Test-AppPresent $nm) { $pass = $true } }
            }
            'os-home'     { $pass = $isHome }
            'os-not-home' { $pass = -not $isHome }
            'path-dead'   { $pass = $DeadFile }
            'path-alive'  { $pass = -not $DeadFile }
            default       { $pass = $false }
        }
        if ($pass) {
            if ($v.why) { $why = [string]$v.why }
        } else {
            if ($v.elseAdvice) { $advice = [string]$v.elseAdvice }
            if ($v.elseWhy) { $why = [string]$v.elseWhy }
        }
        return [pscustomobject]@{ Advice = $advice; Why = $why; Verified = $true }
    }

    # -------- CLSID 落在哪些 hive：决定能不能真删 --------
    # 只按"这一处是不是 HKCU-ONLY"判会漏：某软件在 HKCU\.zip 和 HKLM\360zip.ZIP
    # 各注册一份，删掉 HKCU 那条菜单照样在。同一 CLSID 只要 HKLM 有一份，
    # 就只能走禁用名单（它按 CLSID 全局生效）。
    $clsidHives = @{}
    foreach ($h in $handlers) {
        if (-not $h.Clsid) { continue }
        if (-not $clsidHives.ContainsKey($h.Clsid)) { $clsidHives[$h.Clsid] = @() }
        if ($clsidHives[$h.Clsid] -notcontains $h.Hive) { $clsidHives[$h.Clsid] += $h.Hive }
    }

    function Get-MemberActions {
        param($Item)
        $d = @(); $b = @(); $s = @()
        if ($Item.Kind -eq 'handler') {
            $p = 'Software\Classes\' + $Item.RegMount + '\shellex\ContextMenuHandlers\' + $Item.Key
            # HKLM 同名键存在时，删 HKCU 这份要么无效（HKLM 那份照样加载），
            # 要么反而让 HKLM 那条复活（HKCU 的空 CLSID 本来在遮蔽它）。
            # 两种情况都不该给"删"，交给"无法处理"那一节说明。
            $lmPath = 'SOFTWARE\Classes\' + $Item.RegMount + '\shellex\ContextMenuHandlers\' + $Item.Key
            $lm = [Microsoft.Win32.Registry]::LocalMachine.OpenSubKey($lmPath)
            $lmExists = [bool]$lm
            if ($lm) { $lm.Close() }

            # CLSID 压根没注册 → 这个扩展本来就不加载。写进屏蔽名单是"收得下但没效果"
            # 的空操作，还会污染名单。这种只做残渣清理（HKCU 真删），不给 block。
            $notRegistered = [bool]($Item.Flags -match 'CLSID-NOT-REGISTERED')

            if ($Item.Clsid -match $GuidRegex -and -not $notRegistered) {
                $hv = @()
                if ($clsidHives.ContainsKey($Item.Clsid)) { $hv = $clsidHives[$Item.Clsid] }
                if ($hv -contains 'HKLM') { $b = @($Item.Clsid) }
                elseif (-not $lmExists -and $Item.Hive -eq 'HKCU') { $d = @($p) }
            } elseif (-not $lmExists -and $Item.Hive -eq 'HKCU') {
                $d = @($p)
            }
        } else {
            # 静态动词：在 HKCU 同名键下写 LegacyDisable，HKLM 注册的也管用
            $s = @('Software\Classes\' + $Item.RegMount + '\shell\' + $Item.Key)
        }
        return @{ delete = $d; block = $b; disable = $s }
    }

    # 已屏蔽 / 已禁用 / 程序控制 = 不会显示，且已经处理过，直接略过
    $gonePattern  = 'BLOCKED|DISABLED|PROGRAMMATIC'
    # 注册了但不会显示：残渣。DLL-MISSING 也算 —— 菜单文字由 DLL 自己提供，
    # DLL 没了它跟非法 GUID 一样不会出现，算进"可见"是在骗用户。
    $ghostPattern = 'ILLEGAL-GUID|CLSID-NOT-REGISTERED|EMPTY-CLSID|DLL-MISSING'

    $rows = @{}
    $order = New-Object System.Collections.ArrayList
    $all = @(@($handlers) + @($verbs))
    $scanned = $all.Count

    foreach ($item in $all) {
        if ($item.Flags -match $gonePattern) { continue }

        $isGhost = [bool]($item.Flags -match $ghostPattern)
        $keyName = $item.Key.Trim()

        # ---- 显示名 ----
        if ($item.Kind -eq 'handler') {
            if ($item.Owner) { $dispName = $item.Owner.Trim() } else { $dispName = $keyName }
        } else {
            $t = [string]$item.Text
            if (-not $t -or $t.StartsWith('@') -or $t -eq '(子菜单)') { $dispName = $keyName } else { $dispName = $t }
        }

        # ---- 知识库 ----
        $implBase = ''
        if ($item.Impl) {
            try { $implBase = [System.IO.Path]::GetFileName([string]$item.Impl) } catch { $implBase = [string]$item.Impl }
        }
        $fields = @{
            key     = $keyName
            owner   = [string]$item.Owner
            impl    = $implBase
            text    = [string]$item.Text
            command = [string]$item.Command
            clsid   = [string]$item.Clsid
            name    = $dispName
        }
        $cat = Find-Catalog $fields

        $deadFile  = [bool]($item.Flags -match 'DLL-MISSING|EXE-MISSING')
        $isShift   = [bool]($item.Flags -match 'SHIFT-ONLY')
        $isDupDel  = [bool]($item.Flags -match 'DUP-OF:')
        $isDupKeep = [bool]($item.Flags -match 'DUP-KEEP')

        # ---- 分组与依据 ----
        if ($isGhost) {
            $group   = 'residue'
            $advice  = '删'
            $why     = '注册项已失效，菜单里不显示；删了看不出变化，只是清干净'
            $purpose = '（不显示）'
            if ($cat) { $dispName = [string]$cat.name }
        } elseif ($deadFile) {
            $group   = 'del'
            $advice  = '删'
            $why     = '指向的程序已不存在，点了没反应'
            $purpose = '（失效）'
            if ($cat) { $dispName = [string]$cat.name }
        } elseif ($isDupDel) {
            $group   = 'del'
            $advice  = '删'
            $why     = '同一位置已有一条命令完全相同的项，这条是多余的'
            $purpose = '（重复项）'
            if ($cat) { $dispName = [string]$cat.name }
            if ($dispName -notmatch '重复') { $dispName = $dispName + '（重复）' }
        } elseif ($cat) {
            $cr = Resolve-CatalogAdvice -Entry $cat -DeadFile $deadFile
            $advice  = $cr.Advice
            $why     = $cr.Why
            $dispName = [string]$cat.name
            $purpose = [string]$cat.purpose
            if ($cat.exceptionMounts -and $item.Mount -match $cat.exceptionMounts) {
                $advice = [string]$cat.exceptionAdvice
                $why = $why + '（此位置用不到）'
            }
            if ($advice -eq '删') { $group = 'del' }
            elseif ($advice -eq '留') { $group = 'keep' }
            else { $group = 'ask' }
        } else {
            $group   = 'ask'
            $advice  = '看'
            $why     = '知识库没收录，不知道它做什么；看一眼菜单再决定'
            $purpose = '—'
        }

        # 保留的那一条不能被"重复"逻辑带走：两条都删等于把这个功能删光
        if ($isDupKeep) {
            $group  = 'keep'
            $advice = '留'
            $why    = $why + '；另一条命令与它相同的将被删掉，保留这条'
        }

        # ---- 合并键 ----
        if ($item.Kind -eq 'handler') {
            if ($item.Clsid -match $GuidRegex) { $base = 'C|' + $item.Clsid }
            else { $base = 'H|' + $item.RegMount + '|' + $keyName }
        } else {
            $base = 'V|' + $item.RegMount + '|' + $keyName
        }
        if ($isGhost) { $scope = 'res' } else { $scope = 'vis' }
        if ($isDupDel -or $isDupKeep) {
            # 重复项不能按知识库名字合并 —— 合并后"一个是多余的"这条信息就消失了
            $idSig = $scope + '|' + $base
        } elseif ($cat) {
            if ($cat.exceptionMounts) { $idSig = $scope + '|CATX|' + $cat.name + '|' + $advice }
            else { $idSig = $scope + '|CAT|' + $cat.name }
        } else {
            $idSig = $scope + '|' + $base
        }

        $lbl = Get-PositionLabel $item.Mount

        if ($rows.ContainsKey($idSig)) {
            $r0 = $rows[$idSig]
            if ($r0.Positions -notcontains $lbl) { $r0.Positions += $lbl }
            if ($isShift) { $r0.Shift = $true }
            $r0.Members += @($item)
            continue
        }

        $row = [pscustomobject]@{
            Name      = $dispName
            Purpose   = $purpose
            Advice    = $advice
            Why       = $why
            Group     = $group
            Positions = @($lbl)
            Shift     = $isShift
            Dead      = $deadFile
            Members   = @($item)
        }
        $rows[$idSig] = $row
        [void]$order.Add($row)
    }

    # ---- 每行求并集：这一行能执行哪些动作 ----
    foreach ($row in $order) {
        $D = @(); $B = @(); $S = @()
        foreach ($m in $row.Members) {
            $a = Get-MemberActions $m
            $D = @(@($D) + @($a.delete)  | Where-Object { $_ } | Select-Object -Unique)
            $B = @(@($B) + @($a.block)   | Where-Object { $_ } | Select-Object -Unique)
            $S = @(@($S) + @($a.disable) | Where-Object { $_ } | Select-Object -Unique)
        }
        $row | Add-Member -NotePropertyName Delete     -NotePropertyValue @($D) -Force
        $row | Add-Member -NotePropertyName Block      -NotePropertyValue @($B) -Force
        $row | Add-Member -NotePropertyName Disable    -NotePropertyValue @($S) -Force
        $ok = (($D.Count + $B.Count + $S.Count) -gt 0)
        $row | Add-Member -NotePropertyName Actionable -NotePropertyValue $ok -Force
    }

    # ---- 屏蔽是"整类"生效，说清楚 ----
    # 同一 CLSID 只要有一行结论是"留"、另一行是"删"，删那行实际只能按 CLSID 全局屏蔽，
    # 会把"留"那行的位置一起去掉。这种行不能给"删"，降级成"需要你决定"并写明后果。
    $clsidGroups = @{}
    foreach ($row in $order) {
        foreach ($c in @($row.Block)) {
            if (-not $c) { continue }
            if (-not $clsidGroups.ContainsKey($c)) { $clsidGroups[$c] = @() }
            if ($clsidGroups[$c] -notcontains $row.Group) { $clsidGroups[$c] += $row.Group }
        }
    }
    foreach ($row in $order) {
        if ($row.Group -ne 'del') { continue }
        if (@($row.Block).Count -eq 0) { continue }
        $conflict = $false
        foreach ($c in @($row.Block)) {
            if (@($clsidGroups[$c]) -contains 'keep') { $conflict = $true }
        }
        if ($conflict) {
            $row.Group  = 'ask'
            $row.Advice = '看'
            $row.Why    = $row.Why + '；注意：它注册在系统级，只能按 CLSID 整类屏蔽，会把同一软件在文件右键里的那条一起去掉'
        }
    }

    $del     = @($order | Where-Object { $_.Group -eq 'del'     -and $_.Actionable })
    $ask     = @($order | Where-Object { $_.Group -eq 'ask'     -and $_.Actionable })
    $keep    = @($order | Where-Object { $_.Group -eq 'keep'    -and $_.Actionable })
    $resid   = @($order | Where-Object { $_.Group -eq 'residue' -and $_.Actionable })
    $stuck   = @($order | Where-Object { -not $_.Actionable })
    $visible = $del.Count + $ask.Count + $keep.Count

    # ---- 已经处理掉的统计 ----
    $blockedSet = @{}
    $disabledSet = @{}
    foreach ($item in $all) {
        if ($item.Flags -match 'BLOCKED') { $blockedSet[[string]$item.Clsid] = $true }
        if ($item.Flags -match 'DISABLED') { $disabledSet[$item.Hive + '|' + $item.RegMount + '|' + $item.Key.Trim()] = $true }
    }
    $shiftN = @(@($del) + @($ask) + @($keep) | Where-Object { $_.Shift }).Count

    function Format-Positions {
        param($Row)
        $p = @($Row.Positions)
        if ($p.Count -gt 4) { $s = (($p[0..3]) -join '、') + (' 等 ' + $p.Count + ' 处') }
        else { $s = ($p -join '、') }
        if ($Row.Shift) { $s = $s + '（需 Shift）' }
        return $s
    }

    $md = New-Object System.Text.StringBuilder
    function M { param([string]$s) [void]$md.AppendLine($s) }

    M '# 右键菜单体检报告'
    M ''
    if ($envInfo.ClassicMenu) { $cls = '是' } else { $cls = '否（Win11 新样式）' }
    if ($envInfo.IsAdmin) { $adm = '管理员' } else { $adm = '普通用户' }
    M ('系统：' + $envInfo.OS + '　经典菜单：' + $cls + '　权限：' + $adm)
    M ''
    M ('扫描到 ' + $scanned + ' 个注册处，合并成 ' + ($order.Count) + ' 行。**其中当前可见 ' + $visible + ' 项** —— 建议删除 ' + $del.Count + ' 项，需要你决定 ' + $ask.Count + ' 项，建议保留 ' + $keep.Count + ' 项。')
    M ('另有：已不显示 ' + $resid.Count + ' 项（失效残渣，删了菜单也不变）、已屏蔽 ' + $blockedSet.Count + ' 项、已禁用 ' + $disabledSet.Count + ' 项、仅按 Shift 显示 ' + $shiftN + ' 项。')
    if ($stuck.Count -gt 0) {
        M ('还有 ' + $stuck.Count + ' 项**用注册表手段处理不了**（HKLM 有同名键，或 CLSID 不可用），已单列在最后，不参与勾选。')
    }
    M ''
    M '> 表里出现的位置，是**已扫描范围内**的全量：库、按文件类型/类别注册的**处理器**都在内，'
    M '> 没有被"常用位置名单"过滤掉的。没扫到的东西见最后一节「未覆盖范围」，别把这句当成"文件类型项全齐了"。'
    M ''

    $n = 0
    $seq = New-Object System.Collections.ArrayList
    $sections = @(
        @{ Title = '一、建议删除';            Items = $del;   Note = '**仍需你回编号确认。** 标「失效」的是客观死链（删了看不出变化），其余是按「只在对应软件里用得上」做的判断。' }
        @{ Title = '二、需要你决定';          Items = $ask;   Note = '功能正常，用不用得上只有你知道。' }
        @{ Title = '三、建议保留';            Items = $keep;  Note = '系统核心功能，或者你正在用的工具。' }
        @{ Title = '四、不显示的残渣';        Items = $resid; Note = '这些项本来就不出现在菜单里，删掉纯属清干净，对右键没有可见影响。' }
    )

    foreach ($sec in $sections) {
        $items = @($sec.Items)
        if ($sec.Title -like '四*' -and $items.Count -eq 0) { continue }
        M ('## ' + $sec.Title + '（' + $items.Count + ' 项）')
        M ''
        if ($items.Count -eq 0) {
            M '（无）'
            M ''
            continue
        }
        M '| # | 菜单项 | 出现位置 | 用途 | 依据 |'
        M '|---|---|---|---|---|'
        $sorted = @($items | Sort-Object @{ Expression = { if ($_.Dead) { 0 } else { 1 } } }, Name)
        foreach ($it in $sorted) {
            $n++
            M ('| ' + $n + ' | ' + (Format-Cell $it.Name) + ' | ' + (Format-Cell (Format-Positions $it)) + ' | ' + (Format-Cell $it.Purpose) + ' | ' + (Format-Cell $it.Why) + ' |')
            [void]$seq.Add([pscustomobject]@{
                n        = $n
                name     = $it.Name
                advice   = $it.Advice
                positions = @($it.Positions)
                delete   = @($it.Delete)
                block    = @($it.Block)
                disable  = @($it.Disable)
            })
        }
        M ''
        M ('*' + $sec.Note + '*')
        M ''
    }

    if ($stuck.Count -gt 0) {
        M ('## 无法用注册表手段处理（' + $stuck.Count + ' 项）')
        M ''
        M '三种情况，都落在这一节：'
        M ''
        M '- **HKLM 有同名键**：删 HKCU 那份没用（HKLM 照样加载），还可能让 HKLM 那条复活'
        M '- **CLSID 非法或压根没注册**：屏蔽名单收得下，但本来就不加载，写进去没有任何效果'
        M '- 两者叠加'
        M ''
        M '都要管理员权限直接删 HKLM 键，或卸载对应软件。**不要勾这些，勾了也不会生效。**'
        M ''
        M '| 菜单项 | 出现位置 |'
        M '|---|---|'
        foreach ($it in $stuck) {
            M ('| ' + (Format-Cell $it.Name) + ' | ' + (Format-Cell (Format-Positions $it)) + ' |')
        }
        M ''
    }

    if (-not $envInfo.ClassicMenu) {
        M '## 警告：你用的是 Win11 新菜单'
        M ''
        M 'Win11 新菜单里有一部分条目由应用包（MSIX）声明，**不在注册表里**，本表既看不到也删不掉。'
        M '上面清完只影响经典菜单那部分，新菜单可能毫无变化。'
        M ''
    }

    M '## 本工具管不到的：Win11 新菜单应用包'
    M ''
    if ($SkipPackageScan) {
        M '本次用 `-SkipPackageScan` 跳过了应用包扫描 —— **新菜单里由应用包提供的条目没有检查**，不等于没有。'
    } elseif ($envInfo.PackagedTotal -eq 0) {
        M '应用包枚举失败（Get-AppxPackage 不可用或报错）—— **新菜单里由应用包提供的条目未知**，不代表不存在。'
    } elseif (@($envInfo.PackagedApps).Count -eq 0) {
        M ('已检查当前用户的 ' + $envInfo.PackagedTotal + ' 个应用包，未发现声明右键菜单的（清单不可读 ' + $envInfo.PackagedUnread + ' 个）。')
        M ''
        M '注意：只覆盖**当前用户**已安装的包。系统级（provisioned）和其他用户的包不在其中。'
    } else {
        M ('已检查当前用户的 ' + $envInfo.PackagedTotal + ' 个应用包（清单不可读 ' + $envInfo.PackagedUnread + ' 个），以下声明了右键菜单：')
        M ''
        M '| 应用包 | 版本 |'
        M '|---|---|'
        foreach ($a in $envInfo.PackagedApps) { M ('| ' + (Format-Cell $a.Name) + ' | ' + (Format-Cell ([string]$a.Version)) + ' |') }
        M ''
        M '移除方式只有：卸载该应用 / 用应用自身设置关闭右键集成 / 第三方工具。注册表手段无效。'
        M ''
        M '注意：只覆盖**当前用户**已安装的包。系统级（provisioned）和其他用户的包不在其中。'
    }
    M ''

    M '## 未覆盖范围（这些不在本表里）'
    M ''
    M '- **按文件类型注册的静态动词**（`HKCR\.ext\shell`、`ProgID\shell`、`SystemFileAssociations\<类别>\shell`）。'
    M '  这类只扫了 `shellex\ContextMenuHandlers`（处理器），动词没扫 —— 所以"某个扩展名上多出来一条命令"，本表看不到'
    M '- 只注册在 `HKLM\Software\Classes\WOW6432Node` 下的项'
    M '- 「发送到」菜单（`%APPDATA%\Microsoft\Windows\SendTo` 下的快捷方式）'
    M '- 第三方工具运行时动态注入的项'
    M '- Win11 新菜单的应用包条目（见上一节）'
    M ''

    M '## 怎么用这份表'
    M ''
    M '回编号就行（例：`1 4 7`）。也可以说「第一组全删」或「三四组全要」—— 但**每一组都要你明确回一次编号**，我不会自作主张替你勾。'
    M '确认后我会一次性执行、生成还原脚本，并重启资源管理器让菜单立刻生效。'
    M '还原脚本包含每一项的原值，随时可以双击回滚。'
    M ''

    $text = $md.ToString()
    if ($OutFile) {
        [System.IO.File]::WriteAllText($OutFile, $text, (New-Object System.Text.UTF8Encoding($true)))

        # 编号 → 注册表操作的映射。用户回「1 4 7」后直接按编号取动作拼计划，
        # 不用人眼对表、也不用重新扫描（重扫可能因为状态变化导致编号错位）。
        $side = [pscustomobject]@{
            generated = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
            os        = $envInfo.OS
            items     = @($seq)
        }
        $sidePath = [System.IO.Path]::ChangeExtension($OutFile, '.json')
        [System.IO.File]::WriteAllText($sidePath, ($side | ConvertTo-Json -Depth 6), (New-Object System.Text.UTF8Encoding($false)))
        Write-Host "已写入: $OutFile" -ForegroundColor DarkGray
        Write-Host "编号映射: $sidePath" -ForegroundColor DarkGray
    }
    Write-Output $text
    return
}

# ---- Plan 模式：生成 apply.ps1 能直接读的计划骨架 ----

if ($Format -eq 'Plan') {
    $blk = New-Object System.Collections.ArrayList
    $del = New-Object System.Collections.ArrayList
    $dis = New-Object System.Collections.ArrayList
    $skip = New-Object System.Collections.ArrayList
    $seenClsid = @{}
    $deadPattern = 'ILLEGAL-GUID|DLL-MISSING|EXE-MISSING|CLSID-NOT-REGISTERED'

    # 同一 CLSID 只要 HKLM 也注册了，HKCU 里那份真删掉菜单还在，必须走屏蔽
    $planClsidHives = @{}
    foreach ($h in $handlers) {
        if (-not $h.Clsid) { continue }
        if (-not $planClsidHives.ContainsKey($h.Clsid)) { $planClsidHives[$h.Clsid] = @() }
        if ($planClsidHives[$h.Clsid] -notcontains $h.Hive) { $planClsidHives[$h.Clsid] += $h.Hive }
    }

    foreach ($h in $handlers) {
        if (-not ($h.Flags -match $deadPattern)) { continue }
        if ($h.Flags -match 'BLOCKED') { continue }

        $label = $h.Key.Trim()
        if ($h.Owner) { $label = $h.Owner + ' / ' + $label }

        $validGuid = [bool]($h.Clsid -match $GuidRegex)
        $hives = @()
        if ($h.Clsid -and $planClsidHives.ContainsKey($h.Clsid)) { $hives = $planClsidHives[$h.Clsid] }

        # CLSID 压根没注册 → 这个扩展本来就不加载。写进屏蔽名单是"收得下但没效果"，
        # 和 Brief 的口径保持一致：不给 block，只做 HKCU 侧残渣清理。
        if ($h.Flags -match 'CLSID-NOT-REGISTERED') {
            if ($h.Flags -match 'HKCU-ONLY') {
                [void]$del.Add([pscustomobject]@{
                    path = 'Software\Classes\' + $h.RegMount + '\shellex\ContextMenuHandlers\' + $h.Key
                    note = $label + '  [残渣：CLSID 未注册，删了菜单无变化]'
                })
            } else {
                [void]$skip.Add([pscustomobject]@{
                    target = $label
                    reason = 'CLSID 未注册且 HKLM 也有同名键 —— 屏蔽是空操作、删 HKCU 也没用，需管理员权限'
                })
            }
            continue
        }

        # 系统级也有一份 → 只能按 CLSID 全局屏蔽（同一 CLSID 去重）
        if ($validGuid -and ($hives -contains 'HKLM')) {
            if ($seenClsid.ContainsKey($h.Clsid)) { continue }
            $seenClsid[$h.Clsid] = $true
            [void]$blk.Add([pscustomobject]@{ clsid = $h.Clsid; label = $label })
            continue
        }

        # 只注册在用户级 → 可以真删，最干净。注意路径用 RegMount，不是 Mount
        if ($h.Hive -eq 'HKCU') {
            [void]$del.Add([pscustomobject]@{
                path = 'Software\Classes\' + $h.RegMount + '\shellex\ContextMenuHandlers\' + $h.Key
                note = $label + '  [' + $h.Flags + ']'
            })
            continue
        }

        [void]$skip.Add([pscustomobject]@{
            target = $label
            reason = '只注册在系统级，且 CLSID 非法 —— 屏蔽名单要求合法 GUID，HKCU 也没得删，需管理员权限'
        })
    }

    foreach ($v in $verbs) {
        if (-not ($v.Flags -match $deadPattern)) { continue }
        if ($v.Flags -match 'DISABLED') {
            [void]$skip.Add([pscustomobject]@{ target = $v.Text; reason = '已写 LegacyDisable，无需重复处理' })
            continue
        }
        [void]$dis.Add([pscustomobject]@{
            path = 'Software\Classes\' + $v.RegMount + '\shell\' + $v.Key
            note = $v.Text + '  [' + $v.Flags + ']'
        })
    }

    $plan = [pscustomobject]@{
        outputDir = $null
        _note     = '只预填了「客观无用」的候选（非法 GUID / 死链 / CLSID 未注册）。执行前请逐条核对：删掉不想动的，主观取舍项需自行补充。'
        block     = @($blk)
        delete    = @($del)
        disable   = @($dis)
        _skipped  = @($skip | Group-Object target, reason | ForEach-Object { $_.Group[0] })
    }
    $text = $plan | ConvertTo-Json -Depth 6
    if ($OutFile) {
        [System.IO.File]::WriteAllText($OutFile, $text, (New-Object System.Text.UTF8Encoding($true)))
        Write-Host "已写入: $OutFile" -ForegroundColor DarkGray
    }
    Write-Output $text
    return
}

if ($Format -eq 'Json') {
    $obj = [pscustomobject]@{
        Environment = $envInfo
        Handlers    = @($handlers)
        Verbs       = @($verbs)
    }
    $text = $obj | ConvertTo-Json -Depth 6
    if ($OutFile) {
        [System.IO.File]::WriteAllText($OutFile, $text, (New-Object System.Text.UTF8Encoding($true)))
        Write-Host "已写入: $OutFile" -ForegroundColor DarkGray
    }
    Write-Output $text
    return
}

$sb = New-Object System.Text.StringBuilder
function Add-Line { param([string]$s) [void]$sb.AppendLine($s) }

Add-Line "=== 环境 ==="
Add-Line ("OS            : " + $envInfo.OS)

if ($envInfo.ClassicMenu) { $menuDesc = '是（已强制回归 Win10 经典样式）' } else { $menuDesc = '否（Win11 新版样式）' }
Add-Line ("经典右键菜单  : " + $menuDesc)

if ($envInfo.IsAdmin) { $adminDesc = '有（可改 HKLM，能真删系统级项）' } else { $adminDesc = '无（只能改 HKCU，删不了的走禁用名单）' }
Add-Line ("管理员权限    : " + $adminDesc)

Add-Line ("已禁用扩展    : " + $envInfo.BlockedCount + " 项")
foreach ($b in $envInfo.Blocked) { Add-Line ("                 " + $b) }
Add-Line ""

if (-not $envInfo.ClassicMenu) {
    Add-Line "!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!"
    Add-Line "!! 警告：当前使用 Win11 新右键菜单"
    Add-Line "!!"
    Add-Line "!! 下面的扫描结果只覆盖传统注册表挂载点。Win11 新菜单里由应用包"
    Add-Line "!! （MSIX / 稀疏包）清单声明的条目**不写在注册表里**，本工具既扫不到、"
    Add-Line "!! 也删不掉。你清完旧菜单后，新菜单可能纹丝不动。"
    Add-Line "!!"
    Add-Line "!! 处置方式见 SKILL.md「Win11 新菜单是另一个体系」，不要向用户承诺"
    Add-Line "!! 「全部清干净了」。"
    Add-Line "!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!"
    Add-Line ""
}

function Add-HandlerRows {
    param($Items)
    foreach ($h in $Items) {
        $shownKey = $h.Key
        if ($h.Flags -match 'NAME-PADDED') { $shownKey = '"' + $h.Key.Trim() + '"' }
        $shownMount = $h.Mount
        if ($h.RegMount -and $h.RegMount -ne $h.Mount) { $shownMount = $h.Mount + ' <' + $h.RegMount + '>' }
        Add-Line ("{0,-5} {1,-22} {2,-34} {3,-38} {4}" -f $h.Hive, $shownMount, $shownKey, $h.Clsid, $h.Flags)
        if ($h.Impl) {
            if ($h.ImplThere) { $ex = '[存在]' } else { $ex = '[缺失]' }
            if ($h.Owner) { $own = '  <' + $h.Owner + '>' } else { $own = '' }
            Add-Line ("      -> {0}{1}  {2}" -f $h.Impl, $own, $ex)
        } elseif ($h.Owner) {
            Add-Line ("      -> <{0}>" -f $h.Owner)
        }
    }
}

Add-Line "=== 扩展处理器（shellex\ContextMenuHandlers） ==="
Add-Line ("{0,-5} {1,-22} {2,-34} {3,-38} {4}" -f 'HIVE','MOUNT','KEY','CLSID','FLAGS')
Add-Line ('-' * 128)
$sortedH = $handlers | Where-Object { $_.Mount -notlike 'ext:*' } | Sort-Object Hive, Mount, Key
if ($OnlyProblems) { $sortedH = $sortedH | Where-Object { Test-Problem $_.Flags } }

if (@($sortedH).Count -eq 0) { Add-Line '  （无）' }
Add-HandlerRows -Items @($sortedH)
Add-Line ""

# 按扩展名注册的处理器：同一款软件常在十几个扩展名上各注册一份，默认折叠
$extH = $handlers | Where-Object { $_.Mount -like 'ext:*' }
if ($OnlyProblems) { $extH = $extH | Where-Object { Test-Problem $_.Flags } }
$extH = @($extH)

if ($IncludeExtensions) {
    Add-Line "=== 按扩展名 / 文件类型注册的处理器 ==="
    Add-Line ("扫描：\.ext " + $extScan.Exts + " 处 / ProgID " + $extScan.ProgIds + " 处 / SystemFileAssociations " + $extScan.Sfa + " 处")
    Add-Line "MOUNT 列里 <> 内是该条目的真实注册表段名（拼路径要用它，不是外面的标签）"
    Add-Line ("{0,-5} {1,-22} {2,-34} {3,-38} {4}" -f 'HIVE','MOUNT','KEY','CLSID','FLAGS')
    Add-Line ('-' * 128)
    if ($extH.Count -eq 0) { Add-Line '  （无）' }
    Add-HandlerRows -Items $extH
} elseif ($extH.Count -gt 0) {
    $extNames2 = @($extH | ForEach-Object { $_.Key.Trim() } | Select-Object -Unique)
    Add-Line ("另有 " + $extH.Count + " 项按扩展名注册的处理器（" + ($extNames2 -join ', ') + "）")
    Add-Line "   加 -IncludeExtensions 展开；这类项多由同一款软件批量注册，通常已在上面报过"
}
Add-Line ""

Add-Line "=== 静态动词（shell\<verb>） ==="
Add-Line ("{0,-5} {1,-22} {2,-30} {3,-30} {4}" -f 'HIVE','MOUNT','VERB','TEXT','FLAGS')
Add-Line ('-' * 128)
$sortedV = $verbs | Sort-Object Hive, Mount, Key
if ($OnlyProblems) { $sortedV = $sortedV | Where-Object { Test-Problem $_.Flags } }

if (@($sortedV).Count -eq 0) { Add-Line '  （无）' }
foreach ($v in $sortedV) {
    Add-Line ("{0,-5} {1,-22} {2,-30} {3,-30} {4}" -f $v.Hive, $v.Mount, $v.Key, $v.Text, $v.Flags)
    if ($v.Impl) {
        if ($v.ImplThere) { $ex = '[存在]' } else { $ex = '[缺失]' }
        Add-Line ("      -> {0}  {1}" -f $v.Impl, $ex)
    }
}
Add-Line ""

Add-Line "=== Win11 新菜单来源（应用包清单） ==="
if ($envInfo.PackagedTotal -eq 0) {
    Add-Line '  无法枚举应用包（Get-AppxPackage 不可用或失败）'
} else {
    Add-Line ("  已检查应用包 " + $envInfo.PackagedTotal + " 个，清单不可读 " + $envInfo.PackagedUnread + " 个（多见于 WindowsApps 下的系统应用，需管理员）")
    if (@($envInfo.PackagedApps).Count -eq 0) {
        Add-Line '  未发现声明右键菜单的应用包'
    } else {
        Add-Line '  以下应用包声明了右键菜单（windows.fileExplorerContextMenus），只能从新菜单里看到：'
        foreach ($a in $envInfo.PackagedApps) {
            Add-Line ("    - " + $a.Name + "  " + $a.Version)
        }
        Add-Line '  移除方式：卸载该应用 / 用应用自身的设置关闭 / 第三方工具，注册表手段无效。'
    }
}
Add-Line ""

Add-Line "=== 未覆盖范围（这些不在扫描结果里） ==="
Add-Line '  - Win11 新菜单的应用包条目（见上一节）'
Add-Line '  - 「发送到」菜单（%APPDATA%\Microsoft\Windows\SendTo 下的快捷方式文件）'
Add-Line '  - 第三方工具运行时动态注入的项'
Add-Line ""

Add-Line "=== 汇总 ==="
Add-Line ("处理器 " + $handlers.Count + " 项 / 动词 " + $verbs.Count + " 项")
$deadH = @($handlers | Where-Object { $_.Flags -match 'DLL-MISSING|ILLEGAL-GUID|CLSID-NOT-REGISTERED' })
$deadV = @($verbs   | Where-Object { $_.Flags -match 'EXE-MISSING|CLSID-NOT-REGISTERED' })
Add-Line ("死链/无效: " + ($deadH.Count + $deadV.Count) + " 项（这类清理后用户看不到变化）")
$unresolved = @($verbs | Where-Object { $_.Flags -match 'EXE-UNRESOLVED' })
if ($unresolved.Count -gt 0) {
    Add-Line ("路径无法判定: " + $unresolved.Count + " 项（标 EXE-UNRESOLVED，**不要**当死链清理）")
}
$dups = @($verbs | Where-Object { $_.Flags -match 'DUP-OF' })
if ($dups.Count -gt 0) {
    Add-Line ("同位置重复: " + $dups.Count + " 项（同一个 mount 内命令完全相同）")
}
$deletable = @($handlers | Where-Object { $_.Flags -match 'HKCU-ONLY' })
Add-Line ("只注册在用户级: " + $deletable.Count + " 项（真删前还要确认该 CLSID 在 HKLM 没出现，否则只能屏蔽）")

$text = $sb.ToString()

if ($OutFile) {
    [System.IO.File]::WriteAllText($OutFile, $text, (New-Object System.Text.UTF8Encoding($true)))
    Write-Host "已写入: $OutFile" -ForegroundColor DarkGray
}
Write-Output $text
