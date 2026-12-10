# context-menu-cleaner

清理 Windows 10/11 右键菜单的 AI Agent Skill：一条命令扫出当前可见的全部右键菜单项，按「建议删除 / 需要你决定 / 建议保留 / 不显示的残渣」分四组列成带编号的表，用户回编号，工具执行并生成可双击回滚的还原脚本。

为 [Muse](https://muse.ai) / 通用 Agent Skills 格式设计，也可以单独使用其中的 PowerShell 脚本。

## 它解决什么问题

右键菜单的注册项散落在注册表的多个挂载点上，手工清理有三个经典翻车点：

- **删错层级**：路径拼错一层，要么删不掉，要么误伤别的键
- **全绿空操作**：删了一个「注册表标签」而不是真实段名、或给处理器写了根本不生效的禁用值——脚本报成功，菜单纹丝不动
- **删了不显示 ≠ 删对了**：HKLM 也注册了同一 CLSID 时，删 HKCU 那份毫无作用，甚至让被遮蔽的 HKLM 那条复活

这个 skill 把这些坑都写成了铁律和护栏，核心原则是：**每一步都要可验证，报成功必须真的生效。**

## 使用方式

### 作为 Agent Skill

把整个目录放进你的 skills 目录，Agent 会在用户说「整理右键菜单」「右键菜单太乱」「把某软件的右键菜单去掉」时自动触发，并按 `SKILL.md` 的流程走：扫描 → 出表 → 用户回编号 → 执行 → 还原脚本 → 重启 Explorer。

### 单独使用脚本

```powershell
# 1. 扫描并生成报告（report.md 给人看，report.json 是编号→操作的映射）
powershell -ExecutionPolicy Bypass -File scripts/scan.ps1 -OutFile "$env:TEMP\report.md"

# 2. 按 report.json 拼出计划后执行（计划格式见 apply.ps1 头部注释）
powershell -ExecutionPolicy Bypass -File scripts/apply.ps1 -PlanFile plan.json

# 3. 核对还原脚本是否完整
powershell -ExecutionPolicy Bypass -File scripts/verify.ps1
```

环境要求：Windows 10/11、Windows PowerShell 5.1。普通用户权限即可（只动 HKCU）。

## 工作原理

**扫描（scan.ps1）** 覆盖三类注册位置：

- 9 类扩展处理器挂载点（`shellex\ContextMenuHandlers`）+ 7 类静态动词挂载点（`shell\<verb>`）
- 按文件类型注册的处理器，三条路都扫：`HKCR\.ext`、扩展名指向的 **ProgID**（如 360 压缩的主注册在 `360zip.ZIP` 下）、`SystemFileAssociations\<类别>`
- Win11 应用包清单（`AppxManifest.xml` 的 `windows.fileExplorerContextMenus`）——只检测并列出，本工具管不到那部分

扫描结果里的位置同时保存「显示标签」和「真实注册表段名」两份，拼路径只用后者。

**判定** 靠三件事：死链检测（DLL/EXE 实际存在性，分可信判定和「判不了」两档）、同位置重复检测（键名不同、命令相同才算重复；双 hive 影子注册不算）、内置知识库（`references/item-catalog.json`，逐字段匹配；凡是断言本机状态的依据，如「已装 Bandizip」，都由扫描实测后才成立）。

**执行（apply.ps1）** 只有三种手段，没有第四种：

| 情况 | 手段 |
|---|---|
| shellex 扩展，该 CLSID 只注册在 HKCU | 真删注册键 |
| shellex 扩展，HKLM 也有该 CLSID | 写入官方禁用名单（Blocked，按 CLSID 全局屏蔽） |
| 静态动词 | 在 HKCU 同名键写 `LegacyDisable` |

护栏：路径必须落在菜单挂载点的形状约束内、动作必须与路径类型绑定（给 shellex 写 LegacyDisable 直接拒绝）、delete 前查 HKLM 同名键。执行结果分三态报告：成功 / 跳过（已处理过）/ 失败。

**还原与核对**：apply 只为真正生效的改动生成还原段，并写入 `WBPLAN` 清单（记录每条键改动前的值数与直接子键数）；verify.ps1 按清单逐条比对还原段的值数与子键段数——被删动词缺了 `command` 子键这类残缺会被抓成 FAIL。还原脚本是 UTF-16 LE + BOM 的标准 .reg，双击即可导入回滚。

## 四条铁律

1. **Blocked 里的 CLSID 是值名，不是子键**——写成删子键的形式，regedit 报成功但什么都没删
2. **判「能不能真删」看 CLSID 的全局注册情况**，不能只看这一处键在不在 HKCU
3. **HKCR 是合并视图**，判定必须分别读 HKLM 和 HKCU
4. **改完必须重启 Explorer**，不重启菜单不变

细节见 [references/registry-mechanics.md](references/registry-mechanics.md)。

## 已知边界（报告里会如实写明）

- **Win11 新菜单的应用包条目**不在注册表里，只能卸载应用 / 用应用自身设置关闭 / 第三方工具
- **按文件类型注册的静态动词**（`ProgID\shell` 等）未扫，只扫了处理器
- 只注册在 `WOW6432Node` 下的项、「发送到」菜单、运行时动态注入的项未覆盖
- 应用包检测只覆盖当前用户已安装的包
- 「只在某一个位置去掉、其他位置保留」对系统级注册的扩展做不到（空 CLSID 遮蔽实测不稳定，不承诺）

## 目录结构

```
SKILL.md                        Agent 执行流程与口径
scripts/scan.ps1                扫描与报告生成
scripts/apply.ps1               执行计划 + 生成还原脚本
scripts/verify.ps1              核对还原脚本完整性
references/registry-mechanics.md  注册表机制、挂载点全表、.reg 写法细则
references/item-catalog.json    常见菜单项的用途/建议知识库
```

## 维护知识库的两条规矩

1. 匹配逐字段、sig 写窄：`^notepad$` 而不是 `notepad`（否则 Notepad++ 中招）；拿不准就用 `fields` 限定匹配字段
2. `why` 里凡是断言本机状态的，必须带 `verify` 让扫描实测，否则就是在编
