---
name: context-menu-cleaner
description: 一条命令列出 Windows 10/11 右键菜单的全部可见项，按「建议删除 / 需要你决定 / 建议保留 / 不显示的残渣」分成四组表格交给用户勾选，并生成带编号映射的还原脚本。触发：用户说「整理右键菜单」「右键菜单太乱/太长」「把某软件的右键菜单去掉」「右键里某个还在」「右键菜单瘦身」，或抱怨右键出现重复功能。不触发：与右键菜单无关的注册表调整、单纯安装或卸载软件、清理磁盘。
agent_created: true
---

# 右键菜单整理

目标是**一次运行就产出可勾选的表**，用户回一串编号，落地完成。不要用"我先扫一下看看"开场，也不要让用户自己判断哪项是垃圾——那是这个 skill 的活。

默认入口只有一条命令：

```bash
powershell -ExecutionPolicy Bypass -File scripts/scan.ps1 -OutFile "$env:TEMP\report.md"
```

它同时产出两个文件：`report.md`（给人看的分类表）和 `report.json`（编号 → 注册表操作的映射，给机器用）。

耗时取决于机器的文件类型和装机量，通常 **3–15 秒**：要枚举全部 `.ext`、每个扩展名指向的 ProgID、`SystemFileAssociations` 下的每个类别，还要逐个读应用包的 `AppxManifest.xml`。机器上装了几百个文件类型时会偏上限。要提速可以加 `-SkipExtensionScan` 或 `-SkipPackageScan`，但报告里会写明这两块没查。

## 一、report.md 里有什么

按用户看的顺序分四组，编号连续：

| 分组 | 含义 | 该怎么处置 |
|---|---|---|
| 一、建议删除 | 程序已卸载的死链、同一位置的重复项、失效注册、企业功能残留、只在软件内部用的第三方入口 | **要回编号确认**（客观死链和主观取舍混在一起，不能替你决定） |
| 二、需要你决定 | 功能正常，但用不用得上取决于个人习惯；以及知识库没收录、来源不明的 | **要回编号确认** |
| 三、建议保留 | 系统核心功能、正在用的工具 | 别动 |
| 四、不显示的残渣 | 注册了但根本不会出现的项（非法 GUID、CLSID 未注册、DLL 已不在） | **要回编号确认**；删了菜单没有可见变化 |

**四组全部要用户回编号。** 表尾的收尾话术可以提"第一组全删"，但那是用户明确说出口之后才执行，不是执行者的默认动作。这条口径以前自相矛盾过（表头写"可以直接执行"，流程又要求回编号），结果执行者照字面绕过勾选去砍主观项——比不分组更糟。

每行给出：菜单项中文名 / 出现在哪几处（文件、文件夹、桌面、磁盘、`.zip 文件`、`图片类文件`…）/ 用途一句话 / **依据**（为什么建议删）。`（需 Shift）`表示该条目只在按住 Shift 时出现。

表尾还会列：已不显示多少项、已屏蔽多少项、已禁用多少项，以及 **Win11 新菜单应用包**——那部分不在注册表里，本工具管不到。

还有一节「无法用注册表手段处理」，三种情况：HKLM 有同名键（删 HKCU 那份没用，还可能让 HKLM 那条复活）、CLSID 非法或压根没注册（屏蔽名单收得下、但本来就不加载，写进去等于空操作）、两者叠加。这些**不编号、不参与勾选**，勾了也不会生效。

CLSID 未注册但只注册在 HKCU 的项不进这一节 —— 它能整键真删，归第四组「不显示的残渣」。

## 二、把表交给用户

原样贴表格，再补一句结论。**不要重排、不要删列**，编号必须和 `report.json` 一致，否则后面按编号执行会错位。

推荐收尾话术：

> 现在可见 55 项，我建议删 18 项。回编号就行（如 `1 4 7`）；要整组动也说一声「第一组全删」，我照样会先列一遍清单再动手。

**不要**问"要不要我帮你清理右键菜单"。直接给结论和编号。

## 三、按编号落地

用户回编号后，从 `report.json` 取对应条目，把三类动作拼成计划：

```json
{
  "outputDir": "C:\\Users\\<name>\\Desktop\\右键菜单备份_<日期>",
  "block":   [ { "clsid": "<取自 items[].block>", "label": "<name>" } ],
  "delete":  [ { "path": "<取自 items[].delete>",  "note": "<name>" } ],
  "disable": [ { "path": "<取自 items[].disable>", "note": "<name>" } ]
}
```

然后：

```bash
powershell -ExecutionPolicy Bypass -File scripts/apply.ps1 -Plan plan.json
powershell -ExecutionPolicy Bypass -File scripts/verify.ps1 -RestoreFile "…\还原右键菜单.reg"
Stop-Process -Name explorer -Force
```

**不要重新扫描来凑计划。** 重扫期间软件可能装/卸，编号会错位，用户勾的和实际执行的就对不上了。以 `report.json` 为准。

`apply.ps1` 的护栏（会被拒绝并回报，不是静默跳过）：

- `delete` / `disable` 路径必须精确落在 `Software\Classes\<挂载点>\shell\<verb>` 或 `...\shellex\ContextMenuHandlers\<name>`
- **动作与路径类型绑定**：`disable` 只接受静态动词路径。给 shellex 处理器写 `LegacyDisable` 不生效，回读却"成功"，属于铁律 1 的地盘，直接拒
- 挂载段必须落在**形状约束**里：已知的 9 个标准挂载点、`.ext`、`SystemFileAssociations\<类别>`，或者任意单段类名（`.lnk`、`lnkfile`、`360zip.ZIP` 这类扩展名/ProgID——ProgID 不一定带点）。另外挡掉 `CLSID\{...}`、`WOW6432Node`、`Interface`、`TypeLib` 这些组件注册位置
- 挂载段带 `ext:` 前缀直接拒 —— 那是扫描器给人看的标签，不是注册表段名
- `delete` 前查 HKLM 有无同名键，有就拒并提示改用 block
- **重复已处理过的动作记「跳过」**：`delete` 目标在 HKCU 已不存在、`block` 的 CLSID 已在名单、`disable` 的键已写着 `LegacyDisable` —— 都记 `SKIP`。记成功是"全绿空操作"，记失败会让重跑满屏红。汇总分「成功 / 跳过 / 失败」三档
- `block` 的 CLSID 必须是合法 GUID
- 写入失败或回读不一致的项**不会**生成还原段
- 脚本末尾写 `; WBPLAN <动作> <目标> vals=N keys=M` 清单，`vals`/`keys` 是这条键改动前原有几个值/几个子键

`verify.ps1` 按 WBPLAN 逐条核对：`delete` 会同时比对还原段里的**值条数**和**子键段数**。被删的静态动词命根子是它的 `command` 子键——只剩主段的值，还原出来就是个没有命令的空壳，这种残缺现在会被抓成 FAIL。

## 四、四条铁律

违反任何一条，结果都是"注册表看起来改了，菜单没变"。

**1. 不要用「把 CLSID 值写成空」来遮蔽扩展处理器。**
默认值改成空字符串后，注册表读回来确实是空的，但 explorer 照样加载 HKLM 里那个处理器。**读到的值不等于实际行为。** 已实测推翻，不要重试。下面的机制表里也**没有**这一招。

**2. 禁用名单里每个 CLSID 是「值名」，不是子键。**
还原时写 `[-HKEY...\Blocked\{CLSID}]` 删的是不存在的子键，regedit 照常报成功、实际什么都没删。正确写法：`[HKEY...\Blocked]` 换行 `"{CLSID}"=-`，或整键删除 `[-HKEY...\Blocked]`。这类错误**没有任何报错**，只能靠 `verify.ps1` 或实际导入验证抓。

**3. 判定"能不能真删"必须分别读 HKLM 和 HKCU。**
`HKCR` 是合并视图，看不出注册在哪一侧。只有确认某键**只存在于 HKCU** 才能 `DeleteSubKeyTree`。判定粒度是 **CLSID**，不是"这一处键是不是 HKCU"：某软件在 `HKCU\.zip` 和 `HKLM\360zip.ZIP` 各注册一份，删掉 HKCU 那条菜单照样在。同一 CLSID 只要 HKLM 有一份，就只能走禁用名单（它按 CLSID 全局生效）。判定时也别数"扫到几条"：同一侧可能有两条同名键，数出来会误判。

**4. 改完必须重启 explorer 进程。**
菜单扩展列表在 explorer 启动时一次性读入内存，之后不再重读。不重启 = 白改。

> 重启前确认没有正在进行的复制/移动。**资源管理器托管的复制挂在 explorer 进程上**，强杀有中断风险。别跟用户说"复制不受影响"。

## 五、机制表（为什么要这么选）

| 情况 | 手段 | 说明 |
|---|---|---|
| shellex 扩展，该 CLSID 只注册在 HKCU | 真删 | 唯一彻底、不留残渣。路径用真实段名，不是扫描标签 |
| shellex 扩展，该 CLSID 在 HKLM 也有 | 禁用名单 | `HKCU\Software\Microsoft\Windows\CurrentVersion\Shell Extensions\Blocked`，**值名 = CLSID，REG_SZ，数据留空**，按 CLSID 全局屏蔽 |
| 静态动词（`shell\键名`） | LegacyDisable | HKCU 同名键下写空字符串值 `LegacyDisable`，对 HKLM 注册的动词同样有效。键原本不存在时要新建，还原时整键删除 |

**没有第四种手段。** 特别是"只在某一个位置去掉、其他位置保留"——需要在该 mount 下建 HKCU 同名键写空 CLSID，**实测不稳定，不能承诺**。

所以当同一软件在"文件"位置该留、在"桌面"位置该删时，要看它注册在哪：

- 只注册在 HKCU → 可以按位置真删，`scan` 给的就是精确到那个 mount 的删除路径，不需要降级
- 注册在系统级（CLSID 在 HKLM 也有）→ 只能按 CLSID 整类屏蔽，`scan` 会把那条降级成「需要你决定」，并写明"会把文件右键里那条一起去掉"。这时问用户能不能接受整体移除，或改用该软件自身的设置项

## 六、扫描范围（说清楚，别假装扫全了）

**扫到的：**
- 9 类扩展处理器挂载点（`shellex\ContextMenuHandlers`）+ 7 类静态动词（`shell\<verb>`）
- 按文件类型注册的处理器，三条路都扫：`HKCR\.ext\shellex`、`HKCR\.ext` 默认值指向的 **ProgID**（360压缩这类主注册在 ProgID 下，只枚举 `.ext` 会整片漏掉）、`HKCR\SystemFileAssociations\<类别>`

**没扫的（报告里会写明）：**
- **按文件类型注册的静态动词**：`HKCR\.ext\shell`、`ProgID\shell`、`SystemFileAssociations\<类别>\shell`。按文件类型这一路只扫了 `shellex\ContextMenuHandlers`（处理器），动词没扫 —— 所以"某个扩展名上多出来一条命令"，报告里看不到
- **Win11 新菜单的应用包条目**：`AppxManifest.xml` 的 `windows.fileExplorerContextMenus` 声明，注册表里根本没有。检测只覆盖**当前用户**已安装的包，系统级（provisioned）和其他用户的包不在内；枚举失败时报告会明说"未知"，不会静默略过
- `HKLM\Software\Classes\WOW6432Node` 下只注册在那里的项
- 「发送到」菜单（`%APPDATA%\Microsoft\Windows\SendTo` 下的快捷方式文件）
- 第三方工具运行时动态注入的项

## 七、Win11 新菜单是另一个体系

处置只有三条路：卸载包 / 用应用自身设置关闭 / 第三方工具。**别用注册表手段尝试**，也别写"全部清干净了"。

## 八、结果没变怎么办

按这个顺序查，别瞎试：

1. 重启过 explorer 吗？没重启就一定没变。
2. 用户是在**新菜单**里看的吗？那就去找应用包，不是注册表的事。
3. 只在部分位置还在？说明该 CLSID 在 HKLM 也注册了，真删无效，改用 block。
4. 软件自己写回来了？WPS、360、网盘客户端启动/更新时会重建自己的注册项，要提前告知用户这个可能性。
5. 全都不对，就导入还原脚本回滚，再重新诊断。别在错误状态上叠改动。

## 九、交付话术

用户在意的不是改了多少键，是**右键现在什么样**。四块内容：

1. **机制**——真删还是屏蔽，为什么
2. **改了什么**——按"菜单文字 → 出现在哪些位置"，不要只报注册表路径
3. **回滚**——`.reg` 绝对路径 + "双击导入后重启资源管理器"
4. **没覆盖的**——应用包条目、第三方注入、无法机器验证的部分，要单独点明

不要写"全部搞定""应该没问题了"。能验证的验证，验证不了的标注为未验证。

## 其他

- 挂载点全表、各机制作用域、常见软件家族注册位置、死链判定、.reg 写法细则：见 [references/registry-mechanics.md](references/registry-mechanics.md)
- 用途/建议知识库：`references/item-catalog.json`。未收录的项会显示"知识库没收录，不知道它做什么"并进「需要你决定」——遇到这类，先看 `scan.ps1 -Format Text` 的原始信息再判断，判断完补进知识库。
- **维护知识库的两条硬规矩**（上一版把一台机器的私货写成普世结论，就是坏在这）：
  1. 匹配是**逐字段**的：显式 `clsid` → 显式 `key` → 按 key → owner → 实现文件名 → 菜单文字 → 命令行 → **CLSID 片段** 做正则。前两级只有条目真写了 `clsid`/`key` 属性才生效（目前一条都没写，是留给实测确认过的 CLSID 的口子）。CLSID 片段放最后一档，是因为 `d6791a63`、`474c98ee` 这类 sig 本来就照着 CLSID 写的，而它在 `ExplorerCommandHandler` 值里、不在键名里。
     绝不拼成一坨字符串再扫。`sig` 写窄一点：`^notepad$` 而不是 `notepad`（否则 Notepad++ 中招），`xunlei|thundernet` 而不是 `thunder`（否则 Thunderbird 中招）。拿不准就加 `"fields": ["key","owner","impl"]` 限定只在哪些字段上匹配。
  2. `why` 里凡是断言**这台机器的状态**（"已装 Bandizip"、"程序已不在"、"家庭版未启用"），必须带 `verify` 让扫描实测，否则就是在编：`{"when":"app-any-present","apps":["Bandizip","7-Zip","WinRAR"],"elseAdvice":"看","elseWhy":"…"}`。`when` 支持 `app-present`（配 `app`）/ `app-any-present`（配 `apps`）/ `app-absent` / `os-home` / `os-not-home` / `path-dead` / `path-alive`。纯策略性表述（"只在客户端里用"）不需要 verify。
     **`elseWhy` 也得是真的**：说"没检测到其他解压工具"就得真的查过 Bandizip / 7-Zip / WinRAR，不能只查一家然后这么写。
- 用户说"把某个功能加回来"时，翻还原脚本里对应的段，别重新构造。
