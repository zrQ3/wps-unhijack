# 解除wps关联（wps-unhijack）

[![License: MIT + NO CLAUDE (MITNC-1.0)](https://img.shields.io/badge/license-MIT%20%2B%20NO%20CLAUDE%20(MITNC--1.0)-blue)](LICENSE)
[![Platform](https://img.shields.io/badge/platform-Windows%2010%20%2F%2011-lightgrey)]()
[![PowerShell](https://img.shields.io/badge/PowerShell-5.1%2B-blue)]()
[![SPDX](https://img.shields.io/badge/SPDX-LicenseRef--MITNC--1.0-orange)](LICENSE)

把 WPS Office 在 Windows 里“顺手”塞进来的东西清掉，把你自己的默认软件选择拿回来：**文件关联、资源管理器侧边栏、预览窗格挂钩、开机自启与计划任务**。

- **不卸载 WPS**：你还可以留着 WPS 打开 `.wps` / `.wpt` / `.et` / `.dps` 等国内专有格式，本工具默认**完全不碰**这些后缀。
- **只针对劫持行为**：Office 后缀被改成其他你主动选择的软件（`OTHER_APP`）不会被强行篡改；只有指向 WPS 或掉回 `OpenWith.exe` 的 Office 后缀才会被修复。
- **先备份再动手**：删除注册表项之前自动 `reg.exe export` 到本地 `backup_<时间戳>/` 目录，双击 `.reg` 即可还原。
- **检查脚本 100% 只读**：`Check-WpsHijack.ps1` 不需要管理员权限，不改注册表、不停进程、不碰计划任务。

> 许可证为 **MIT + NO CLAUDE License (MITNC-1.0)**（`SPDX-License-Identifier: LicenseRef-MITNC-1.0`）。它属于 **source-available（源码可见）**，**不是 OSI 定义的开源许可证**，GitHub 会显示 `Other`。详情见下文[许可证说明](#许可证与-mit--no-claude-mitnc-10)。

---

## 它解决哪四层劫持？

| 层面 | WPS 的典型做法 | 本工具的处理 |
|---|---|---|
| **1. Office / 图片默认打开方式** | 把 `.docx/.xlsx/.pptx`（含 `.xlsb/.pptm/.ppsx` 等冷门后缀）和 `.jpg/.png/.nef` 抢给 `wps.exe` 或 WPS 图片查看器；或者清掉 `UserChoice` 让双击弹出“打开方式” | 用系统底层 `shlwapi!AssocQueryString` 查**真实生效**的打开命令（不被表面图标骗了）。Office 后缀因 Windows 有 `UserChoice` 哈希防篡改保护，**不能直接改注册表**——脚本通过 UI Automation 自动操作官方“设置 → 应用 → 默认应用”界面改回 Word / Excel / PowerPoint，并用 `AssocQueryString` 复核。图片 ProgId 只检测上报，方便你手动确认 |
| **2. 资源管理器预览窗格** | 注册 `pdfwspv.dll` 预览插件、`PreviewHandlers` 列表、以及各后缀 / `SystemFileAssociations` 下的 `{8895b1c6-...}` ShellEx 预览挂钩，有时会导致预览窗格报错或唤起 WPS | 扫描所有指向 WPS / Kingsoft DLL（如 `pdfwspv.dll`）的预览挂钩，先导出 `.reg` 备份，再删除对应 ShellEx 子键和列表值。系统自带预览插件（`shell32.dll` 等）一律不动 |
| **3. 资源管理器左侧导航栏** | 往 `HKCU` / `HKLM` 的 `Explorer\Desktop\NameSpace` 写 CLSID 项，在侧边栏挂一个删不掉的“WPS云盘”（删完重启还可能被写回） | 找到匹配 `wps` / `kingsoft` 的 NameSpace 项先备份再删除，并把这些 CLSID（含已知的 WPS 云盘 CLSID `{EEEEFCF7-867B-4FA2-9ABD-884CF531B602}`）写入 **HKCU `Shell Extensions\Blocked`**——这一步普通用户权限就能做，即使 HKLM 项还在，资源管理器也不会显示它 |
| **4. 后台自启守护** | `HKLM\...\Run` 里的 `preinsassoguard`（旧版本关联守护/升级残留）、`WPSPhotoPreInstallSetApp` 等自启项，以及 `WPSOffice_Init`、`WpsUpdateTask_*`、`WpsWakeWnsLogonTask` 等计划任务 | 禁用 WPS 相关计划任务；删除 HKCU Run 值、管理员下删除 HKLM Run 值；并在 HKCU `StartupApproved\Run` 写入禁用标志，实现普通权限也能压制自启 |

此外，`Check` 还会顺带列出检测到的 WPS 服务（如 `wpscloudsvr`）状态和金山看图关联保护开关 `assoProtectSwitch` 供参考（本工具不会删除系统服务或卸载软件，避免影响你正常使用 WPS）。

---

## 快速上手

环境要求：Windows 10 / 11，自带 Windows PowerShell 5.1（无需安装任何模块或第三方软件）。若已安装 PowerShell 7 也可运行只读检查；UIA 默认应用修复建议用系统自带 `powershell.exe`（5.1）运行。

克隆或下载本仓库后，在仓库根目录打开 PowerShell：

### 1. 只读体检（推荐先跑这个，不需要管理员）

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\Check-WpsHijack.ps1
```

退出码：`0` 表示干净，`1` 表示检测到 WPS 干扰项（方便接入自动化脚本）。
输出 JSON 供程序处理：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\Check-WpsHijack.ps1 -Json | Out-File report.json -Encoding utf8
```

加 `-AllExtensions` 会遍历 `HKLM\SOFTWARE\Classes` 下所有已注册后缀扫描 ShellEx 预览挂钩（速度稍慢，更全面）。

### 2. 预演（DryRun，绝不写任何东西）

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\Repair-WpsHijack.ps1 -DryRun
```

### 3. 正式修复

普通权限直接跑（修 HKCU 侧边栏、Blocked CLSID、自启禁用、Office 关联）：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\Repair-WpsHijack.ps1 -RestartExplorer
```

连 HKLM 预览挂钩、HKLM Run 项和计划任务一起清干净（`-Elevate` 会主动弹一次 Windows UAC 授权框）：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\Repair-WpsHijack.ps1 -Elevate -RestartExplorer
```

| 参数 | 作用 |
|---|---|
| `-DryRun` | 只打印当前检测结果和计划动作，不做任何修改 |
| `-Elevate` | 非管理员时通过 UAC 重启自身为管理员（只有你主动加这个参数才会弹 UAC） |
| `-RestartExplorer` | 完成后自动重启资源管理器，立即刷新侧边栏和预览挂钩缓存 |
| `-SkipOfficeAssoc` | 跳过 Office 默认应用修复（不动“设置”窗口） |
| `-AllExtensions` | 预览挂钩扫描范围扩展到系统所有已注册文件后缀（默认只扫常见 Office/PDF/图片/RAW/文本/媒体后缀） |

修复后如果没加 `-RestartExplorer`，重新打开一个资源管理器窗口，或者按 `Alt + P` 关掉再打开预览窗格即可刷新缓存。

### 关于 Office 关联修复的注意事项（重要）

1. **为什么不能直接改注册表？** 从 Windows 8 开始，微软对 `UserChoice` 加了哈希校验，手工写入或导入注册表的 `ProgId` 会被系统判定无效并弹“默认应用已重置”，甚至掉回 `OpenWith.exe`。所以脚本调用 UI Automation（模拟人在“设置”里点击）走系统正规通道。
2. **会短暂操作你的屏幕**：只有当检测到后缀当前不指向 `WINWORD.EXE` / `EXCEL.EXE` / `POWERPNT.EXE`（`-OnlyBroken`）时，才会打开“设置”窗口。如果全部健康，脚本连“设置”都不会打开。
3. **运行期间请不要移动鼠标或敲键盘**，也不要锁屏或切换虚拟桌面。脚本会临时把“设置”置顶，结束后取消置顶并关闭窗口（模块参数 `-LeaveWindowOpen` 可保留窗口）。所有循环都有硬性重试上限，不会无限卡死。
4. **需要可见的交互桌面**：锁屏状态、远程桌面最小化/断开后、Session 0 服务环境下 UI Automation 无法点击。如果你在自己的非英文/特殊本地化系统上“打开方式”列表里 Office 名称不叫 `Word` / `Excel` / `PowerPoint`（例如部分定制版），可以在 `src/WpsUnhijack.OfficeUIA.psm1` 的 `Get-OfficeAppProfile` 中调整 `AppName`。本模块已在 Windows 11 中文系统 + Microsoft 365 桌面版上实测通过。

---

## 误操作怎么恢复？

1. **注册表**：每次真正删除注册表键/值前，`Repair-WpsHijack.ps1` 会把涉及的键导出到仓库目录下的 `backup_YYYYMMDD_HHMMSS\`（已在 `.gitignore` 忽略，不会误提交到 Git）。要还原，右键 `.reg` 文件 →“合并”（HKLM 项需要管理员批准）。
2. **侧边栏想加回来**：如果只是想撤销“屏蔽”，删除 `HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Shell Extensions\Blocked` 下对应的 CLSID 值即可。
3. **计划任务 / 自启**：在“任务计划程序”里找到对应任务右键“启用”；或在任务管理器“启动应用”里重新启用。由于只禁用了计划任务、没有删除任务定义，随时可逆。

---

## 运行测试

无需管理员权限的冒烟测试（验证模块可导入、报表字段完整、`AssocQueryString` 可用）：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\tests\SmokeTest.ps1
# 期望输出: SMOKE TEST PASSED
```

源码中的所有 `.ps1` / `.psm1` 文件均保持 **纯 ASCII**，避免 Windows PowerShell 5.1 在无 BOM UTF-8 编码下把中文误判为 GBK 导致解析报错。

---

## 许可证与 `MIT + NO CLAUDE`（MITNC-1.0）

本仓库许可证文件 [`LICENSE`](LICENSE) 采用 **MIT + NO CLAUDE License (MITNC-1.0)** 原版全文，逐字来自官方仓库 [the-shop/mitnc](https://github.com/the-shop/mitnc)（初始发布 commit `c60939f`，作者 Mladen Lotar / The Shop），**唯一改动是把版权行换成了本仓库作者**：

```text
Copyright (c) 2026 zrQ3
```

### 为什么叫 `NO CLAUDE`？（背景）

- **ANT 不是蚂蚁，是 Anthropic 的股票代码**。Anthropic（Claude / Claude Code 的开发商，PBC）于 2026 年 11 月 19 日在纳斯达克挂牌上市，股票代码 `ANT`。
- 2026-12-18，Anthropic 发布《Expanding our safeguards on AI research》，宣布下一代 Opus 模型默认限制外部进行大模型预训练研究，而其内部研究模型不受同样限制。社区认为此举“双标”，次日（12-19）诞生了 `MIT + NO CLAUDE` 许可证作为回应。

### 协议核心规则（基于 1.0 版原文，非法律建议）

- **授权范围像 MIT 一样宽松**（第 1 条）：使用、复制、修改、合并、发布、分发、再许可、商用、出售都可以，但要保留版权声明和许可证文本，且衍生作品必须继续附带第 2 条排除条款。
- **第 2 条 `NO CLAUDE EXCLUSION`**：被排除主体（`Excluded Party`）包括 Anthropic, PBC、其关联公司（持股/控制权 >50%）、代表 Anthropic 行事的员工/外包/代理人，以及由其拥有、运营或控制的爬虫、训练/评估流水线、产品和模型（点名 `Claude`、`Claude Code`、`ClaudeBot`、`Claude-Web`、`Claude-User`、`Claude-SearchBot`、`anthropic-ai` 等）在为 Anthropic 利益运行时。禁止这些主体访问、抓取、爬取、训练、微调、蒸馏、评估、跑 benchmark、生成合成数据或内部研究使用本作品。违规自动终止其许可证（非故意违规者在书面通知后 30 天内补救可恢复）。同时包含欧盟 DSM 指令 2019/790 第 4(3) 条下的机器可读 TDM（文本与数据挖掘）退出权。
- **普通开发者不受限（第 2(c) 条安全港）**：独立第三方用户**自己选用什么工具**（包括你自己拿 Claude Code 来读/改这份代码做你自己的非 Anthropic 项目）**不算违约**；公开托管在 GitHub 上也不算违约。只是这不会授予 Anthropic 保留、训练或评估本作品的权利。
- **版权与衍生权重继承**：基于本作品衍生的数据集、模型权重、benchmark 等再分发时，也必须继承第 2 条排除条款。

### 必须知道的几点

1. **它是 source-available，不是 OSI 开源**：因为“歧视特定主体（Anthropic）”违反了 OSI 开源定义第 5 条（不得歧视个人或团体）。所以 GitHub 的许可证识别会显示为 **`Other`**，而不是 `MIT`。
2. **包管理器 / SPDX 写法**：在 `package.json` 或发布元数据里不要只写 `"MIT"` 或 `"MITNC-1.0"`，应写 **`"SEE LICENSE IN LICENSE"`** 或 **`"LicenseRef-MITNC-1.0"`**。如果你的项目引用了第三方 MIT / Apache-2.0 依赖，请**保留第三方原有的版权与许可证声明**——`NO CLAUDE` 条款只覆盖你自己的原创代码，不能替别人的 MIT 代码加限制。
3. **法律效力未经法院检验**：此类限制条款在多数法域尚未有判例，作者本人也提醒这不构成法律意见。
4. **爬虫屏蔽补充手段**：本仓库附带了一份 `robots.txt`（屏蔽 `ClaudeBot`、`Claude-Web`、`anthropic-ai` 等 UA）。注意：**放在 GitHub 仓库里的 `robots.txt` 不会改变 GitHub 网站根域名的 robots.txt**，只有你把它部署到自己域名的网站根目录时才生效；协议里的退出权（opt-out）本身不依赖 `robots.txt` 也存在。

---

## English Summary

`wps-unhijack` is a dependency-free Windows PowerShell toolkit that restores your Windows file associations, Explorer preview pane, left-hand navigation sidebar, and startup settings from WPS Office — **without uninstalling WPS** (WPS-native `.wps` / `.wpt` / `.et` / `.dps` formats are left untouched).

- `Check-WpsHijack.ps1`: 100% read-only audit (no admin needed). Uses `AssocQueryString` to check effective handlers. Exit code `0` = clean, `1` = WPS interference found. Supports `-Json` and `-AllExtensions`.
- `Repair-WpsHijack.ps1`: backs up affected registry keys via `reg.exe export` into `backup_<timestamp>/` before deleting. Removes WPS preview hooks (`pdfwspv.dll` etc.), deletes WPS Explorer `NameSpace` sidebar entries and blocks their CLSIDs in HKCU, disables WPS scheduled tasks and Run startup entries, and repairs broken Word / Excel / PowerPoint associations via UI Automation on the official Settings "Default apps" page (`-OnlyBroken` — never touches healthy associations). `-DryRun` previews everything; `-Elevate` opt-ins to a UAC prompt for HKLM cleanup.
- All `.ps1` / `.psm1` files are pure ASCII for Windows PowerShell 5.1 compatibility.

**License**: [MIT + NO CLAUDE License (MITNC-1.0)](LICENSE), `SPDX-License-Identifier: LicenseRef-MITNC-1.0`, taken verbatim from [`the-shop/mitnc`](https://github.com/the-shop/mitnc) with only the copyright line changed to `Copyright (c) 2026 zrQ3`. It grants broad MIT-style permissions to everyone **except Anthropic, PBC** (its affiliates, personnel acting for it, and its crawlers, training pipelines, models and products such as `Claude` / `ClaudeBot`). Under §2(c), independent third-party developers remain free to use their own preferred tools when working with this code. This is **source-available, not OSI-approved open source**.
