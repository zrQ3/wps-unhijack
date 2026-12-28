# 解除wps关联（wps-unhijack）

[![License: MIT + NO CLAUDE](https://img.shields.io/badge/license-MIT%20%2B%20NO%20CLAUDE-blue)](LICENSE)

WPS 最烦人的地方不是弹广告，是它老觉得你的电脑该由它做主。

你可能只是想留个 WPS 看看国内文件（`.wps`、`.et` 之类的），结果没过多久：
双击 `.docx` 变成了 WPS 打开；资源管理器左边冒出一个“WPS云盘”删都删不掉；预览窗格塞进了 WPS 的插件；任务管理器和计划任务里还躺着一堆 `WpsUpdate`、`preinsassoguard` 开机自启守护。纯傻逼

这个仓库就是把这些“顺手塞进来的东西”清掉。**不用卸载 WPS**，国内格式照样留给它打开，但 Office 文件和系统预览归还给 Office 和 Windows 自己。

许可证：**MIT + NO CLAUDE（MITNC-1.0）** —— 对普通人是宽松授权，只针对 Anthropic（纳斯达克股票代码：ANT）

**复制这一行到 PowerShell 回车，直接体检有没有被 WPS 占坑（只读不改系统，自动用 git 拉最新代码，跑完留在当前窗口）：**

```powershell
powershell -ExecutionPolicy Bypass -NoProfile -Command "& ([scriptblock]::Create((irm https://raw.githubusercontent.com/zrQ3/wps-unhijack/main/bootstrap.ps1))) -Action Check"
```

想直接清理的话往下看 [使用](#使用)（有现成的清理命令，也有双击 `.bat` 和单文件 `.exe`）。

---

## 关于更改

- **Office 默认打开方式**：`.docx/.xlsb/.pptx` 等 26 个 Word / Excel / PowerPoint 相关后缀，只要检查发现指向了 WPS、或者掉回了“打开方式”（`OpenWith.exe`），就用系统 UI Automation 自动点开“设置 → 应用 → 默认应用”改回 Office，改完再用 `AssocQueryString` 查一遍确认真生效了。
  - 你自己故意把某个后缀改成别的软件（比如记事本看 `.csv`），状态会标成 `OTHER_APP`，脚本**不会**手贱帮你改回去。
  - 图片（`.jpg/.png/.nef` 等）只检查并列出当前是谁在打开，不硬改。
- **预览窗格挂钩**：找出所有指向金山/WPS DLL（比如 `pdfwspv.dll`）的预览处理器注册项和 ShellEx 挂钩，删掉。Windows 自带的 `shell32.dll` 那些一概不动。
- **侧边栏“WPS云盘”**：删掉注册表 `NameSpace` 下的对应项，并且把它的 CLSID（包括已知的 `{EEEEFCF7-867B-4FA2-9ABD-884CF531B602}`）写进当前用户的 `Shell Extensions\Blocked` 屏蔽名单。写 Blocked 名单不需要管理员权限，所以就算 HKLM 里的项没删掉，资源管理器也不会再把它显示出来，也防它写回来。
- **开机自启和守护**：禁用 WPS 的计划任务（`WPSOffice_Init`、`WpsUpdateTask_*` 这类），删 Run 启动项；同时在 `StartupApproved\Run` 里打禁用标记——这条也是普通权限就能写，用来压制 HKLM 里的自启项。

**明确不改的：**
- `.wps` / `.wpt` / `.et` / `.dps` 国内格式，继续留给 WPS。
- 不卸载 WPS、不删它的安装目录、不删系统服务（像 `wpscloudsvr` 这种只列出来给你看状态，清后台自启已经够它消停了）。

**Windows 8 / 8.1 用户看这里：**
- 系统自带的 PowerShell 3.0 / 4.0 就能跑（不用升级 PowerShell），下面方式 1 粘贴到 PowerShell 的命令在 Win8/8.1 上同样能用。所有 `.ps1` / `.psm1` 都已去掉 PS 5 才有的语法（比如 `[IntPtr]::new()`），计划任务有 `Get-ScheduledTask` + `Schedule.Service` COM + `schtasks.exe` 三重兜底。
- **能自动清的**：只读体检、清预览窗格挂钩、删侧边栏 WPS 云盘并写屏蔽名单、禁用 Run 自启和 WPS 计划任务——这几块注册表和任务机制 Win8 跟 Win10 是一样的。
- **不自动乱点的**：Office 默认打开方式。Win8/8.1 的“电脑设置”跟 Win10/11 完全不是一套界面，手头又没真机测试自动点击，所以脚本检测到是 Win8/8.1（Build < 10240）时会自动跳过 UIA 点按钮，只列出坏掉的后缀并给你手动恢复指引。手动恢复也就两分钟：
  1. 在 PowerShell 里运行 `control /name Microsoft.DefaultPrograms` 打开系统自带的“默认程序”；
  2. 点“设置默认程序” → 选 `Word` / `Excel` / `PowerPoint` → 点“将此程序设为默认值”；或者右键文档 → 打开方式 → 选择默认程序，选 Office 并去掉 WPS 的默认勾选。
- 实话实说：Win8 兼容是按 PS 3.0 语法和机制改的、模块加载和 COM 兜底都在本机单独验证过，但**没在真实 Win8 系统上完整跑过一遍**，遇到情况欢迎来开 Issue。

---

## 使用

Windows 10 / 11 用系统自带的 `powershell.exe`（5.1）；Windows 8 / 8.1 用自带的 PowerShell 3.0/4.0 跑（Office 关联部分见上面的 Win8 说明）。不用装任何模块或第三方库。

### 方式 1：直接在 PowerShell 里粘贴一行（最省事，不用下载 zip 也不用点鼠标）

只要电脑上有 `git`（Windows 装了 Git for Windows 就行），复制对应那行到 **PowerShell 窗口里按回车**：

**① 先体检一下（只读，不改任何东西，不用管理员）：**
```powershell
powershell -ExecutionPolicy Bypass -NoProfile -Command "& ([scriptblock]::Create((irm https://raw.githubusercontent.com/zrQ3/wps-unhijack/main/bootstrap.ps1))) -Action Check"
```

**② 直接清理（当前用户权限 + 修坏掉的 Office 关联）：**
```powershell
powershell -ExecutionPolicy Bypass -NoProfile -Command "& ([scriptblock]::Create((irm https://raw.githubusercontent.com/zrQ3/wps-unhijack/main/bootstrap.ps1))) -Action Repair"
```

**③ 提权清理（连 HKLM 预览挂钩和计划任务一起清，会弹 UAC）：**
```powershell
powershell -ExecutionPolicy Bypass -NoProfile -Command "& ([scriptblock]::Create((irm https://raw.githubusercontent.com/zrQ3/wps-unhijack/main/bootstrap.ps1))) -Action RepairAdmin"
```

它做了什么（放心粘贴）：
- 通过 `git clone` 把最新代码拉到 `%LOCALAPPDATA%\wps-unhijack`；以后每次再粘贴运行都会先 `git fetch` 更新到最新 `main`，永远跑的是最新代码（这个目录由脚本自己管理更新，别往里面塞自己的文件或改动，更新时会被重置成远端 `main`）。
- 结果**直接打印在你当前这个 PowerShell 窗口里**，不会弹一堆窗口，跑完自动回到你的命令行提示符（不会把你的 PowerShell 窗口关掉）。只有选 ③ UAC 提权那一步会按 Windows 规矩新开一个管理员窗口，结果留在那个窗口给你看。
- 外层那圈 `powershell -ExecutionPolicy Bypass` 只是为了临时绕过单进程执行策略限制，**不会修改你系统的全局执行策略**。没有 `git` 时它也会自动退化成下载 GitHub zip 解压运行。
- 如果懒得记参数，把行尾的 `-Action Check` 直接删掉再回车，会出来一个数字菜单让你选 1~4。

### 方式 2：下载双击就行（不用敲命令）

去 [Releases](https://github.com/zrQ3/wps-unhijack/releases) 下载最新版 zip 解压（或者下 `WpsUnhijack.exe` 单文件版）：

- **想先看有没有中招**：双击 `Check-WpsHijack.bat`（只读体检，跑完停在那给你看结果，按任意键关窗口）。
- **想直接清理当前用户能修的**：双击 `Repair-WpsHijack.bat`。
- **想连 HKLM 预览挂钩和计划任务一起清干净**：双击 `Repair-WpsHijack-Admin.bat`（会弹一次 Windows UAC 授权框，授权后新开的窗口会留在屏幕上给你看结果，看完手动关就行）。
- **单文件 `WpsUnhijack.exe`**：下载下来双击，出中文菜单选 1/2/3/4 就行。它内嵌了所有 PowerShell 脚本，运行时解压到临时目录调用系统 PowerShell。
  - 提一嘴：这是没花钱买代码签名证书的 `.exe`，Windows SmartScreen 可能会提示“未知发布者”。介意的话**直接用 zip 里的 `.bat`**——纯文本右键就能看源码，零拦截。想自己编 `.exe` 也可以拿仓库里的 `build-launcher.ps1` 一键编出来（系统自带 `csc.exe`）。
  - 它也能在命令行里直接跑：`.\WpsUnhijack.exe --check`（只读体检）、`.\WpsUnhijack.exe --dry-run`（预演清理），退出码跟 PowerShell 版一致。

### 方式 3：用 PowerShell 命令跑

在仓库根目录打开 PowerShell：

#### 1. 先看看有没有中招（纯只读，不用管理员）

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\Check-WpsHijack.ps1
```

它不改注册表、不停进程、不弹窗，跑完就退。输出全绿就是干净的；发现问题会返回退出码 `1`（方便你自己写脚本调用）。

想导出 JSON 或者扫得更细：

```powershell
# 输出 JSON
powershell -NoProfile -ExecutionPolicy Bypass -File .\Check-WpsHijack.ps1 -Json

# 遍历系统里所有注册过的后缀查预览挂钩（慢一点，但更全）
powershell -NoProfile -ExecutionPolicy Bypass -File .\Check-WpsHijack.ps1 -AllExtensions
```

#### 2. 清理

只想预览一下它会干啥、绝不改东西，加 `-DryRun`：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\Repair-WpsHijack.ps1 -DryRun
```

直接清（当前用户能清的都清掉，还会修 Office 关联）：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\Repair-WpsHijack.ps1 -RestartExplorer
```

`-RestartExplorer` 会自动重启一下资源管理器，让侧边栏和预览窗格马上刷新。不想重启 Explorer 就不加，手动按 `Alt+P` 开关一下预览窗格也行。

如果清完报告里还提示 HKLM 预览挂钩或计划任务没权限删，加 `-Elevate` 再来一遍（只有你主动加这个参数才会弹 Windows 的 UAC 授权框）：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\Repair-WpsHijack.ps1 -Elevate -RestartExplorer
```

其他几个开关：
- `-SkipOfficeAssoc`：别动默认应用，只清预览、侧边栏和自启。
- `-AllExtensions`：预览挂钩扫全部已注册后缀。

### Windows 10 / 11 修 Office 关联时，手请勿碰鼠标键盘

Windows 8 起微软给默认应用加了 `UserChoice` 哈希保护，直接改注册表会被系统当成篡改并弹“默认应用已重置”，所以在 Windows 10 / 11 上脚本会模拟人去“设置”里点按钮（UI Automation）。

几点实在的提醒：
- 只修**坏了的**后缀（当前不指向 `WINWORD.EXE` / `EXCEL.EXE` / `POWERPNT.EXE` 的）。如果全都正常，它连“设置”窗口都不会打开。实测本机全绿时直接跑 `Repair` 也就两秒。
- 真弹出“设置”去改的时候，别动鼠标、别切窗口、别锁屏，等它自己跑完把窗口关掉。代码里所有循环都写死了最大重试次数，不会卡死在那无限点。
- 必须在亮着屏幕的正常桌面里跑。锁屏状态或者断开的远程桌面会话里，模拟点击不生效。
- 在 Windows 11 中文版 + Office 365 桌面版上实测通过。“打开方式”列表里认的是 `Word` / `Excel` / `PowerPoint` 这几个名字，万一你的系统把名字本地化成别的，去 `src/WpsUnhijack.OfficeUIA.psm1` 里 `Get-OfficeAppProfile` 改一下 `AppName` 就行。

---

## 关于还原

能，而且大部分本来就不删东西：

1. **注册表**：只要脚本真要删某个注册表键/值，动手前一定先用 `reg.exe export` 导出到 `backup_年月日_时分秒\` 文件夹里。后悔了右键里面的 `.reg` 文件选“合并”就导回去了（HKLM 的项合并时需要管理员确认）。这个目录已经写进 `.gitignore`，不会误传 GitHub。
2. **侧边栏屏蔽名单**：如果想把某个被屏蔽的云盘图标加回来，去 `HKCU\Software\Microsoft\Windows\CurrentVersion\Shell Extensions\Blocked` 删掉对应的 CLSID 值就行。
3. **计划任务**：只是 `Disable`（禁用），没有删除任务本身。想恢复去“任务计划程序”右键启用即可。

想验证代码能不能跑，可以跑一下冒烟测试（只读，不用管理员）：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\tests\SmokeTest.ps1
```

仓库里所有 `.ps1` 和 `.psm1` 文件都是纯 ASCII。原因很朴素：PowerShell 5.1 读没有 BOM 的 UTF-8 中文注释会按 GBK 解码然后语法报错，踩过坑的都知道，干脆一行中文都不写进代码文件里（注释和输出全用英文）。

---

## English TL;DR

A small, zero-dependency PowerShell tool to stop WPS Office from taking over your Windows defaults — without uninstalling WPS.

- Run `Check-WpsHijack.ps1` for a 100% read-only audit (no admin needed).
- Run `Repair-WpsHijack.ps1` to remove WPS preview-handler hooks (`pdfwspv.dll` etc.), remove and block the "WPS Cloud" Explorer sidebar entry, disable WPS scheduled tasks and Run startup entries, and repair hijacked Word/Excel/PowerPoint associations through Windows Settings UI Automation (only broken ones are touched; `UserChoice` hashes make direct registry edits pointless). Registry keys are exported to `.reg` backups before anything is deleted. WPS-only formats (`.wps`, `.et`, etc.) are left alone.
- Prefer double-clicking or one-liners? Grab the `.bat` wrappers from the release zip or the standalone `WpsUnhijack.exe` menu launcher in [Releases](https://github.com/zrQ3/wps-unhijack/releases), or paste the PowerShell one-liner above. Windows 8/8.1 (built-in PowerShell 3.0+) is supported for cleanup; Office UIA auto-repair is Windows 10/11 only.

License: **MIT + NO CLAUDE License (MITNC-1.0)** (`LicenseRef-MITNC-1.0`), verbatim from [`the-shop/mitnc`](https://github.com/the-shop/mitnc) with only the copyright line changed. Broad MIT-style permissions for everyone except Anthropic (its affiliates, personnel, crawlers, and training/eval pipelines). Independent developers using their own tools are not restricted (§2(c)). It is source-available, not OSI-approved open source, which is why GitHub lists the license as `Other`.
