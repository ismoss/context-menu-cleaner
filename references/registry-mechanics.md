# 右键菜单注册机制详解

## 一、挂载点清单

资源管理器按"你右键的是什么对象"决定去哪些注册表路径下找菜单项。同一个软件通常注册在多个路径，所以移除时要逐个位置处理。

### 扩展处理器（COM 扩展，`shellex\ContextMenuHandlers`）

每类对象都有一个处理器列表，子键名随意，默认值是 CLSID：

| 右键对象 | 路径 | scan 是否覆盖 |
|---|---|---|
| 任意文件 | `HKCR\*\shellex\ContextMenuHandlers` | ✅ |
| 任意文件系统对象（文件+文件夹+磁盘） | `HKCR\AllFilesystemObjects\shellex\ContextMenuHandlers` | ✅ |
| 文件夹 | `HKCR\Directory\shellex\ContextMenuHandlers` | ✅ |
| 桌面/文件夹空白处 | `HKCR\Directory\Background\shellex\ContextMenuHandlers` | ✅ |
| 文件夹（含虚拟文件夹、此电脑） | `HKCR\Folder\shellex\ContextMenuHandlers` | ✅ |
| 桌面空白处（仅桌面） | `HKCR\DesktopBackground\shellex\ContextMenuHandlers` | ✅ |
| 磁盘 | `HKCR\Drive\shellex\ContextMenuHandlers` | ✅ |
| 库 | `HKCR\LibraryFolder\shellex\ContextMenuHandlers` 及 `LibraryFolder\background\shellex\ContextMenuHandlers` | ✅ |
| 按文件扩展名 | `HKCR\.<ext>\shellex\ContextMenuHandlers`，如 `HKCR\.zip\...` | ✅ 默认折叠显示，加 `-IncludeExtensions` 展开 |
| 按 ProgID | `HKCR\<ProgID>\shellex\ContextMenuHandlers`，由 `.ext` 的默认值或 `OpenWithProgids` 引用 | ✅ |
| 按文件类别 | `HKCR\SystemFileAssociations\<类别>\shellex\ContextMenuHandlers`（`image`、`audio`、`video`、`Directory`…） | ✅ |

按扩展名的这一类**必须扫，而且要扫三条路**。360压缩 就把主注册挂在 ProgID `360zip.ZIP` 下、再由 `.zip` 的默认值引用——**只枚举以 `.` 开头的键会整片漏掉**，等于拿它当招牌例子却看不见它。同理出现在夸克网盘（`QuarkCloudDrive.ContextMenuExt` 注册在十几个扩展名上）这类软件上。

### 「标签」和「真实段名」必须分开存

扫描结果里两个位置字段的含义不同，拼路径时**只能用真实段名**：

| 字段 | 用途 | 例子 |
|---|---|---|
| `Mount` | 给人看的标签、位置归类 | `ext:.zip`、`sfa:image`、`progid:360zip.ZIP`、`Directory` |
| `RegMount` | 真实注册表段名 | `.zip`、`SystemFileAssociations\image`、`360zip.ZIP`、`Directory` |

拿 `Mount` 去拼路径会得到 `Software\Classes\ext:.zip\shellex\...` —— 注册表里**没有 `ext:` 这一层**。后果是一条完整的假成功链：护栏放行 → 查 HKCU 不存在 → 报"跳过"并记 OK → 不生成还原段 → WBPLAN 里没有这项 → verify 也不报警。用户勾了号、看到全绿、重启 explorer，菜单纹丝不动。

所以 `apply.ps1` 现在会直接拒绝带 `ext:` 前缀的挂载段；`delete` 目标在 HKCU 下不存在记 **`SKIP`（跳过）** —— 不记成功（那会变成"全绿空操作"），也不记失败（重跑已完成的计划不该满屏红）。

`Directory` 与 `Folder` 的区别：`Folder` 覆盖包含虚拟文件夹（此电脑、回收站、控制面板）在内的所有文件夹，`Directory` 只覆盖真实磁盘目录。两者都注册时，真实文件夹上会**加载两次**——但 explorer 通常会去重，未必显示两条。

### 静态动词（`shell\键名`）

不依赖 COM，直接在注册表里定义文字和命令：

| 位置 | 路径 |
|---|---|
| 文件 | `HKCR\*\shell\<verb>` |
| 文件系统对象 | `HKCR\AllFilesystemObjects\shell\<verb>` |
| 文件夹 | `HKCR\Directory\shell\<verb>` |
| 空白处 | `HKCR\Directory\Background\shell\<verb>` |
| 桌面空白处 | `HKCR\DesktopBackground\Shell\<verb>` |
| 虚拟文件夹 | `HKCR\Folder\shell\<verb>` |
| 磁盘 | `HKCR\Drive\shell\<verb>` |

结构通常为：

```
...\shell\git_gui\
    (默认) = "Open Git GUI here"      ← 或者 MUIVerb = "@路径,-ID"（多语言资源）
    Icon = "path,0"
    ...\command\
        (默认) = "\"C:\Program Files\Git\cmd\git-gui.exe\" --git-dir=\"%v\""
```

`%1` 表示文件路径，`%V` 表示当前目录路径，`%L` 表示长文件名。

### 不在注册表里的那部分

| 来源 | 在哪 | 能不能用本工具处理 |
|---|---|---|
| WIN11 新菜单应用包条目 | `AppxManifest.xml` 的 `windows.fileExplorerContextMenus` | ❌ 不能 |
| 「发送到」菜单 | `%APPDATA%\Microsoft\Windows\SendTo` 下的快捷方式 | ❌ 不能（删快捷方式即可，但不属本工具） |
| 第三方运行时注入 | 无稳定痕迹 | ❌ 不能 |

## 二、Win11 新菜单（重要边界）

Win11 的右键菜单有两套体系。用 `{86ca1aa0-34aa-4e8b-a509-50c905bae2a2}` 可以强制回到经典样式；没强制时走新样式。

新样式里有一部分条目来自**应用包（MSIX / 稀疏包）**，由包清单声明：

```xml
<uap3:Extension Category="windows.fileExplorerContextMenus">
  <uap3:FileExplorerContextMenus>
    <uap:VerbSet DefaultVerb="...">
      <uap:Verb Id="..." Clsid="{...}" />
```

这类条目：

- **注册表里查不到**，`HKCR\*\shellex` 下什么都没有
- 也**不受禁用名单影响**
- 强制经典菜单后它们**不显示**（因为经典菜单只读注册表），所以经典模式下这个问题被掩盖了

检测方法（scan 已实现）：枚举 `Get-AppxPackage`，读每个包的 `AppxManifest.xml` 找 `windows.fileExplorerContextMenus`。装在 `C:\Program Files\WindowsApps` 下的系统应用常因 ACL 读不到清单，此时脚本计入"清单不可读"，不假装扫到。

处置只有三条路：卸载包 / 用应用自身设置关闭右键集成 / 第三方工具。**不要用注册表手段尝试**，浪费时间且无效。

## 三、三种移除机制的作用域

### A. 真删（DeleteSubKeyTree）

**仅当该 CLSID 只存在于 HKCU 时可用。**

判定粒度是 **CLSID**，不是"这一处键在不在 HKCU"。某软件在 `HKCU\.zip` 和 `HKLM\360zip.ZIP` 各注册一份，删掉 HKCU 那条，菜单照样在——因为 HKLM 那份还在加载。所以要看这个 CLSID 在 HKLM 出现在**任何**位置没有。

判定方法：分别打开两侧同名路径读默认值。

```powershell
$R = [Microsoft.Win32.Registry]::CurrentUser
$L = [Microsoft.Win32.Registry]::LocalMachine
$p = 'Software\Classes\*\shellex\ContextMenuHandlers\360Zip'
foreach ($h in @(@('HKCU',$R), @('HKLM',$L))) {
    $k = $h[1].OpenSubKey($p)
    if ($k) { "$($h[0]) = '" + [string]$k.GetValue('') + "'"; $k.Close() }
    else    { "$($h[0]) = (键不存在)" }
}
```

两侧都没有 → 这个路径本来就没注册，不用管。
只有 HKCU 有 → 可删。
HKLM 也有 → **删 HKCU 那份没用**，HKLM 的照样加载；改用禁用名单。

注意：判定时**别数"扫到几条"**。同一侧可能出现两条同名键（一条正常、一条是遮蔽残渣），数出来是 2 会误判成"两侧都有"。只看 HKLM 侧有没有。

优点：彻底，软件重装前不会复活。缺点：软件若在 HKLM 有份则无效。

### B. 官方禁用名单（Blocked）

```
HKCU\Software\Microsoft\Windows\CurrentVersion\Shell Extensions\Blocked
```

- 值名 = **CLSID**（写别的标识也认，但习惯直接用 CLSID，便于日后辨认）
- 值类型 = `REG_SZ`，**值数据留空**
- 作用：按 CLSID **全局屏蔽**，无论该扩展注册在 HKLM 还是 HKCU、注册在多少个位置，一律不加载

这是唯一对 HKLM 注册的扩展有效的普通用户手段。缺点是全局生效，无法"只在桌面去掉、文件上保留"。

写入：

```powershell
$bk = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey(
    'Software\Microsoft\Windows\CurrentVersion\Shell Extensions\Blocked')
$bk.SetValue('{9179176E-B763-3200-8500-BB1B90B3D5DE}', '', [Microsoft.Win32.RegistryValueKind]::String)
$bk.Close()
```

同一路径下还有一个 `Approved` 列表（Windows 的"允许列表"机制），默认不启用；不要去动它。

### C. LegacyDisable

在 HKCU 的同名 verb 键下写一个空字符串值 `LegacyDisable`，explorer 就不再显示该静态动词。对 HKLM 注册的静态动词同样有效（HKCU 的同名键会与 HKLM 合并，值叠加）。

```powershell
$k = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey('Software\Classes\Directory\shell\git_gui')
$k.SetValue('LegacyDisable', '', [Microsoft.Win32.RegistryValueKind]::String)
$k.Close()
```

对 `shell\` 静态动词可靠。对 `shellex\` 扩展处理器不可靠（原因同铁律 1）。

## 四、按位置精确屏蔽（不推荐）

需求：Bandizip 要从桌面空白处和磁盘右键去掉，但文件和文件夹上保留。

理论上可在 HKCU 建同名键、写空 CLSID，只对这一个 mount 生效：

```powershell
$p = 'Software\Classes\Directory\Background\shellex\ContextMenuHandlers\AABdzCtx'
$k = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($p)
$k.SetValue('', '', [Microsoft.Win32.RegistryValueKind]::String)
$k.Close()
```

**实测结果不稳定，不能承诺。** 它只在"该 mount 下 HKCR 合并视图里本来有键、而 HKCU 没有"这种特定组合下偶尔有效；只要该扩展 HKLM 有、HKCU 无，就完全没有按位置区分的办法。

> 结论：需要精确到位置时，先问用户能否接受整体移除，或改用该软件自身的设置项（很多压缩/网盘软件有"只在文件右键显示"的选项）。**不要把这个写法当作标准手段写进流程表。**

## 五、常见软件家族的注册位置

排查时优先按这张表定位，比从零扫描快：

| 软件 | 典型键名 | 位置 |
|---|---|---|
| 360压缩 | `360Zip`，以及 `360zip.ZIP`/`.RAR`/`.7Z` 等按扩展名 | `*\shellex`、`Directory\shellex`、各 `HKCR\.ext\shellex` |
| WPS | `Open With kwpsshellext`、`Open With qingshellext`、`QingNseContextMenu`、`kdesktopshellext`；另可能有 `wpsappext1/2/3` 应用包 | 三处 shellex 全覆盖；WPS 常写在 **HKCU**；新菜单那部分在 MSIX 包里 |
| Bandizip | `AABdzCtx`；另有 `BandizipShellext2` 应用包 | `*\shellex`、`Directory\shellex`、`Directory\Background\shellex`、`Drive\shellex` |
| 百度网盘 | `YunShellExt`（旧，可能非法 GUID）、`YunShellExplorerCommand`（新，IExplorerCommand）；另有 `BaiduNetdisk.DesktopSyncClient` 应用包 | `*\shell`、`Directory\shell` |
| 夸克网盘 | `QuarkCloudDrive.ContextMenuExt`、`Quark.ContextMenuExt`、`QuarkCloudDriveAI.ContextMenu` | `*\shellex`、`Directory\shellex`，以及大量 `HKCR\.ext\shellex` |
| 123云盘 | `123pan` 静态动词 | `*\shell`、`Directory\shell` |
| OneDrive | `FileSyncEx`（值随版本变，如 `{CB3D0F55-...}`） | `*\shellex`、`Directory\shellex`、`Directory\Background\shellex`；部分版本只注册在 HKCU |
| 火绒 | `ASShlExt` / 应用商店 CLSID `{75B003B6-...}`；另有 `HRContextMenu`、`PCAppStoreExt` 应用包 | `Directory\Background\shellex` |
| NVIDIA | `NvCplDesktopContext`（旧控制面板）、`NvAppShellExt`（NVIDIA App） | `Directory\Background\shellex` |
| Git | `git_gui`、`git_shell` 静态动词 | `Directory\shell`、`Directory\Background\shell` |
| WSL | `WSL` 静态动词 | `Directory\shell`、`Directory\Background\shell`、`Drive\shell` |
| 小米互传 | `MiDropExtMenu`、`MiDropFileTransfer` | `*\shell`、`Directory\shell` |
| 微信输入法 | `WeTypeFileTransfer` | `*\shell`、`Directory\shell` |
| Sunshine | `ShareFolder`（IExplorerCommand 或静态） | `Directory\shell`、`Directory\Background\shell` |
| ZCode / VS Code 类编辑器 | `ZCode.OpenInZCode`、`VSCode.OpenInCode` 等 | `Directory\shell`、`Drive\shell` |
| QQ | `QQExtension` 应用包 | 只在新菜单 |

**注意**：这批软件的注册位置随版本变化，上表是常见位置，不是保证。仍要扫描确认。

## 六、死链判定（最容易误伤的地方）

三类死链，都必须靠实际文件系统验证。**误判的代价是删掉用户还在用的菜单项**，所以判定要保守。

### 1. DLL 不存在

```powershell
$dll = (Get-ItemProperty "HKLM:\SOFTWARE\Classes\CLSID\$clsid\InprocServer32").'(default)'
Test-Path -LiteralPath ([Environment]::ExpandEnvironmentVariables($dll))
```

注意 `InprocServer32` 可能只有 `CodeBase` 值而没有默认值；也要展开 `%SystemRoot%` 之类的环境变量。还有 `LocalServer32`（out-of-process 扩展）。

### 2. 静态动词的 exe 不存在

从 `command` 默认值里取出可执行文件路径。**这里有两个必须处理的坑：**

**坑一：未加引号且路径含空格。**
`C:\Program Files\Git\cmd\git-gui.exe --git-dir=...` 按第一个空格截断会得到 `C:\Program`，于是活项被判成死链。正确做法是逐段拼回去，取第一个真实存在的文件：

```powershell
$tokens = $c -split '\s+'
for ($n = 1; $n -le [Math]::Min($tokens.Count, 16); $n++) {
    $cand = ($tokens[0..($n-1)] -join ' ')
    $cand = [Environment]::ExpandEnvironmentVariables($cand)
    if ([System.IO.File]::Exists($cand)) { return $cand }
}
```

段数别卡死取太小：深层路径（`C:\Users\xxx\AppData\Local\Programs\Some App\bin\launcher.exe`）很容易超过 8 段。

**坑一之二：不认识的 `%变量%`。**
展开后还剩 `%FOO%` 说明变量是第三方写的、这个进程解析不了。**不能把它删掉再判存在性**——那样活项会被自信地判成 `EXE-MISSING`。正确做法是直接标 `EXE-UNRESOLVED`。

**坑二：裸程序名。**
`rundll32.exe`、`cmd.exe` 这类不带路径的，文件不在当前目录而是在 PATH 里。得遍历 `$env:Path` 找。找不到也**不能**直接判死链——有些命令是 shell 内置或由 COM 解析的。

所以判定要分三档：

| 情况 | 结论 |
|---|---|
| 绝对路径（`X:\...` 或 `\\...`）且不存在 | `EXE-MISSING`，可信 |
| 裸名字但在 PATH 里找到 | 正常 |
| 其余（判不了） | `EXE-UNRESOLVED`，**不是死链，不要清理** |

### 3. 非法 GUID

合法形式为 `{8-4-4-4-12}` 位十六进制。常见残渣形态：

- `{58B6AAE3-C0BC-49E8-BEB1-751726BBD0D2-}` —— 末尾多一个 `-`
- `{3dad6c5d-2167-4cae-9914-f99e1c12cfa}` —— 末段 11 位，缺一位

正则：`^\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\}$`

非法 GUID 在 `HKCR\CLSID` 下必然查不到 → 扩展加载失败 → 菜单里根本不会出现。这类项**清理了用户看不到变化**，汇报时要说明，避免用户以为没生效。

### 4. 系统级也没有该 CLSID

```powershell
foreach ($h in @('HKLM:\SOFTWARE\Classes\CLSID',
                 'HKLM:\SOFTWARE\Classes\WOW6432Node\CLSID',
                 'HKCU:\SOFTWARE\Classes\CLSID')) {
    Test-Path -LiteralPath "$h\$clsid"
}
```

三处皆无 = 注册项指向了一个不存在的组件。

### 5. 重复项（DUP）

判据：**同一个挂载点内**，两项的 `command` 字符串经规范化（去多余空白、转小写）后完全相同，且**键名不同**。

两个前提都不能少：

- **限定同一个 mount**。同一个程序注册在 `Directory\shell`（文件夹）和 `Directory\Background\shell`（空白处）是正常设计，两处各自显示一条。跨 mount 比较会把一大堆正常项标成重复。
- **键名必须不同**。键名相同、只是 HKLM 与 HKCU 各注册一份，那是影子注册——`HKCR` 合并后只显示一条，压根不是重复。按 hive 分组也不行，真正决定是否合并显示的是**键名**。

真正的重复长这样：`Directory\Background\shell\cmd`（系统自带，命令 `cmd.exe /s /k pushd "%V"`）和某个软件自己加的 `OpenCMDHere`（命令一模一样）——同一份菜单里同一个功能摆了两遍。

一组里**只标"多出来的那些"**，保留的那条标 `DUP-KEEP`。两条都标"多出来的"，用户回"这组全删"就会把这个功能彻底删光。

## 七、还原脚本（.reg）写法要点

### 编码

**必须 UTF-16 LE + BOM**（文件头 `FF FE`）。regedit 对 UTF-8 的处理不可靠，含中文注释时极易"看起来导入成功但实际什么都没改"。

```powershell
[System.IO.File]::WriteAllText($path, $content, [System.Text.Encoding]::Unicode)
```

### 各种值类型的写法

| 类型 | 写法 |
|---|---|
| `REG_SZ` | `"名"="值"`，`\` 与 `"` 转义成 `\\` `\"` |
| `REG_DWORD` | `=dword:00000010` |
| `REG_QWORD` | `=hex(b):88,77,66,55,44,33,22,11` —— **小端序原样字节**，不要倒序 |
| `REG_EXPAND_SZ` | `=hex(2):` + UTF-16LE 字节（含结尾 `00,00`） |
| `REG_MULTI_SZ` | `=hex(7):` + 各串以 `00,00` 分隔，双 `00,00` 结束 |
| `REG_BINARY` | `=hex:` + 字节 |

QWORD 这条踩过：`BitConverter.GetBytes()` 在 Windows 上已经是小端序，再手动倒序一次，还原出来的值就完全错了。这类值在右键键里不多见，但一旦有，导入即错值。

### 结构

```reg
Windows Registry Editor Version 5.00

; 注释用分号

; 删除整个键（含子键）
[-HKEY_CURRENT_USER\Software\Classes\*\shellex\ContextMenuHandlers\360Zip]

; 重建键并写值
[HKEY_CURRENT_USER\Software\Classes\*\shellex\ContextMenuHandlers\360Zip]
@="{9179176E-B763-3200-8500-BB1B90B3D5DE}"

; 删除单个值
[HKEY_CURRENT_USER\Software\Classes\Directory\shell\git_gui]
"LegacyDisable"=-

; 取消屏蔽（Blocked 里的 CLSID 是值名）
[HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Shell Extensions\Blocked]
"{9179176E-...}"=-
```

### 常见错误

- **把 Blocked 名单里的 CLSID 当成子键删。** 这是最隐蔽的一个：Blocked 下每个 CLSID 是**值名（value name）**，不是子键。

  ```reg
  ; 正确 —— 逐值删除
  [HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Shell Extensions\Blocked]
  "{9179176E-B763-3200-8500-BB1B90B3D5DE}"=-

  ; 也可以 —— 整键删除（会连该键下其他屏蔽项一起清掉）
  [-HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Shell Extensions\Blocked]

  ; 错误 —— 删的是一个不存在的子键，regedit 照常报"成功"，实际什么都没删
  [-HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Shell Extensions\Blocked\{9179176E-B763-3200-8500-BB1B90B3D5DE}]
  ```

  后果：用户导入还原脚本、重启资源管理器，发现菜单项**还是没回来**，而脚本本身看语法没问题。`verify.ps1` 会专门检测这种写法并判 FAIL。

- **同一路径既 `[-HKEY...]` 删除又 `[HKEY...]` 重建。** 在**独立的两段**里是合法的（先删后建）；写在同一段里语义不唯一。一段只做一件事。
- **忘了"重启资源管理器"这一步** —— 用户双击导入后右键没变，会认为还原失败。**用法说明必须写在文件顶部注释里。**
- **改动失败了还写还原段。** 还原脚本应当只包含**确实生效**的改动。失败项写进去，会让人以为处理过。

### 生成还原脚本的自检清单

导入前逐条确认：

1. 前两字节是 `FF FE`（UTF-16 LE + BOM）
2. 第一行是 `Windows Registry Editor Version 5.00`
3. 没有游离行（每行只能是注释 / 空行 / `[键]` / `"名"=值` / `@=值` / 以 `\` 结尾的续行）
4. Blocked 名单项的删除写法是值删除，不是子键删除
5. 重建的键写全了原始的值和子键（含 `command`、`Icon` 这类容易被漏掉的）
6. 改动前就存在的屏蔽项没有被误清
7. 值类型都对（尤其 QWORD 的字节序、EXPAND_SZ 的未展开原值）
8. 换行统一是 CRLF。段落字符串里如果混进裸 `\n`，会得到混合换行的 .reg，regedit 对裸 LF 的容忍度不保证

有 `WBPLAN` 清单的脚本，`verify.ps1` 会自动核对 1–4、8 和"改动是否都有还原动作"；5–7 仍需人看。

`WBPLAN` 行形如 `; WBPLAN delete <path> vals=3 keys=1`，`vals`/`keys` 是这条键**改动前**原有几个值、几个**直接子键**（`GetSubKeyNames()` 那一层）。`verify.ps1` 两边都核：先数还原段里的直接子段数对不对（丢了 `command` 子键的动词还原出来是个空壳），再数值行数对不对。

口径要说清：`keys` 只算一层，`verify` 也只数剩下的路径里不含 `\` 的段。数所有后代段的话，遇到"子键下面还有子键"就会大于 `keys`，变成假警报。

## 八、环境限制（会影响方案选择）

| 限制 | 表现 | 替代方案 |
|---|---|---|
| `reg.exe export` 被拦截 | 无法整分支备份 | 用 Registry API 递归 dump 成 .reg 文本 |
| `New-Object -ComObject Shell.Application` 被拦截 | 枚举不出实际菜单项（Verbs()） | 只能靠注册表事实 + 请用户目视确认，汇报时标注"未机器验证" |
| 无管理员权限 | `HKLM\SOFTWARE\Classes` 不可写 | 用 HKCU 覆盖 + Blocked 名单，全部改动可逆 |
| PowerShell 5.1 | 不支持内联 `if(){}else{}` 表达式、三元、`??`；`SetValue(name,val,$null)` 三参重载不存在 | 用 `[Microsoft.Win32.RegistryValueKind]` 显式传类型 |
| `New-Item -Path` 遇键名 `*` | `*` 被当通配符 | 一律走 .NET `Registry` API |
| 遍历 `HKCR` 出现重名子键 | Registry provider 会把 HKLM/HKCU 同名键各列一次 | 不要据此判断"注册了两份"，分别读两侧确认 |
| 变量名大小写 | PowerShell 变量**不区分大小写**，函数参数 `$Key` 与局部 `$key` 是同一个变量，会被覆盖 | 参数和局部变量别用只差大小写的名字 |
| 函数调用不带括号 | `F 'a' + $b` 会被当成分隔的参数列表，多余参数静默进 `$args`，只写进第一段、不报错 | 拼字符串一律加括号：`F ('a' + $b)` |
| `WindowsApps` 下的包清单 | 非管理员常读不到 `AppxManifest.xml` | 计入"清单不可读"，别假装扫到了 |
