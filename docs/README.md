# OfficeGO 使用说明

Office Click-to-Run 安装器。离线优先、在线兜底、KMS 可选。

- 不使用 Microsoft ODT 的 `setup.exe`
- 直接调用 Office 自带的 `OfficeClickToRun.exe`
- 除验证码窗口外全程静默
- 所有可写内容都在 `%ProgramData%` 或 `%TEMP%`，可以放在只读 ISO 中运行

---

## 1. 文件清单

```text
<任意目录>\
├── OfficeGO.exe     主程序（单文件）
├── officego.ini      可选配置（首次运行会弹配置窗口生成）
├── README.md         本说明
└── Office\                 可选：离线包
    └── Data\
```

首次运行没有 `officego.ini` 时会弹出配置窗口，保存后生成 `officego.ini`；也可以手写或通过 `--ini` 指定。

---

## 2. 快速开始

```cmd
OfficeGO.exe --dry-run     先看决策，不下载、不安装
OfficeGO.exe               正式安装
```

---

## 3. 命令行开关

| 开关 | 说明 |
|---|---|
| `--ini <路径>` | 指定 INI |
| `--log [路径]` | 启用日志；不写路径则用默认位置 |
| `--log-level <级别>` | `Debug` / `Info` / `Warn` / `Error` |
| `--dry-run` | 只解析配置并打印决策 |
| `--config` | 强制打开配置窗口（`--setup` 同义） |
| `--no-config-ui` | 不弹出配置窗口，缺失/错误时直接用默认值 |
| `--uninstall` | 正常卸载已安装的 Click-to-Run Office |
| `--uninstall-clean` | 卸载并彻底清理残留（参考 OfficeScrubber：shell 集成、ClickToRun 注册表、ARP、服务、计划任务、Office 目录、Installer 元数据/TypeLib、SPP/OSPP 许可证与产品密钥、HKCU 设置、快捷方式并刷新桌面） |
| `--uninstall-all` | C# 实现的 AIO 全量清理：清理所有版本的 Office（C2R、MSI、UWP）和许可证/残留 |
| `--offline-only` | 只允许离线安装 |
| `--online-only` | 强制在线下载并安装 |
| `--download` | 先下载到缓存，再从缓存安装 |
| `--download-only` | 仅下载，不安装 |
| `--help` | 显示帮助 |

命令行与 INI 冲突时，**命令行优先**。

### 配置窗口

以下情况会自动弹出图形配置窗口（`--dry-run` 除外）：

- 没有找到 INI 文件
- `--ini` 指定的文件不存在（会继续查找其他位置）
- INI 中有非法值，被回退为默认值
- 显式传入 `--config`

窗口里可以设置平台、架构、产品、通道、语言、版本、组件、Visio/Project、下载模式、激活（KMS 主机 / 产品密钥）。

窗口最上方有两个快捷按钮：

- **看不懂，我只想用三件套**：选 Office 2024 家庭版，只装 Word / Excel / PowerPoint；确认框提醒 Office 不是免费软件，确认后按「先下载完整包再安装」执行，不保存 INI；Windows 7 回退为 Office 2016 家庭与学生版
- **我有密钥，去激活页输入**：切到「激活」页定位到产品密钥输入框；粘贴密钥后点击「自动匹配适合的产品」，离线识别成功后自动切换产品、通道并切回「安装」页显示结果。Office 2013+ 的密钥（零售、MAK、GVLK、OEM）都可完全离线解析。Windows 密钥会提示不是 Office 密钥。密钥默认只用于本次安装，不写入 INI（可选加密保存）

- 组件用复选框选择，勾选=安装、取消勾选=排除；至少保留一个
- 组件列表随产品变化：单应用产品（如 Word 2024）只显示自身且不可取消；Visio / Project 不显示组件区；不属于当前产品的组件会被自动过滤
- 「创建桌面快捷方式」默认勾选，安装完成后补齐 Word/Excel/PowerPoint/Outlook/Access/Publisher/OneNote/Visio/Project 的快捷方式

- 产品选择分五层：**Windows 平台 → 架构 → 产品类别（套件 / 单个产品）→ 产品类型或年份 → 具体产品**
- 单个产品模式下，组件区勾选的应用会分别拼成独立 SKU（如 `Word2024Retail|Excel2024Retail`），默认全部勾选；Retail / VL 两种版本都可选
  - Windows 平台：`Windows 10 / 11` 或 `Windows 7`，默认按 `RtlGetVersion` 识别本机（没有 manifest 时 `Environment.OSVersion` 会把 Win10 报成 6.2）
  - 架构：x64 / x86 / arm64 / x86 + x64，默认跟随本机，可手动改；Windows 7 下不提供 arm64
  - 产品类型：Microsoft 365 / Office 2024 / 2021 / 2019 / 2016 / Mondo；通道跟随具体产品：零售/M365 → Current，`Volume` 批量版 → 对应年份的 PerpetualVL 通道
  - 具体产品：只列当前类型，内置 116 个 SKU（含 4 个年份 × 2 个单产品入口），显示「中文名称 (ID)」，输入关键字实时过滤；末尾「自定义产品 ID…」可手填任意 SKU
- Windows 7 只提供 Microsoft 365 / Office 2016 / Mondo，通道只有 Current（微软只给 Current 通道发布 Win7 构建），版本固定为 `16.0.12527.22286`
- Visio / Project 的附带安装项按当前产品年份自动匹配；Microsoft 365 与 Mondo 不显示
- 语言用「显示语言」下拉 + 「附加语言（仅文本工具）」复选框选择；当前显示语言在附加列表里固定勾选且不能取消（本身已安装校对工具），其余语言自由选择
- 版本框默认留空并显示「自动获取最新版本」，打开窗口时后台查询最新构建，框边显示「正在获取 / 已获取 / 离线使用快照」，不弹窗；可手填版本号，手填优先
- 保存时按「手填 > 在线最新 > 内置快照」写入 `Version=`；断网时直接写快照，不再提示。Windows 7 固定 `16.0.12527.22286`

- 「开始安装」：只对本次运行生效，不写 INI
- 「卸载」选项卡：显示当前检测到的 Click-to-Run Office，提供「卸载当前安装的 Office」和「强力卸载并清理残留」；勾选「清理所有版本的 Office（含旧版 MSI / UWP）」后操作改走 AIO 全量清理流程。清理会删除 Office 快捷方式并通知资源管理器刷新桌面
- 「关于」选项卡：版本、作者、B站主页、官网与版权声明
- 「导出 ODT 配置」：生成微软 Office Deployment Tool 的 configuration.xml；不受 ODT 支持的配置项（激活/下载参数、附加语言仅校对、双架构等）会先弹窗列出，确认后再导出
- 「生成自动安装配置文件」：只写 INI，不执行安装，并弹出分发教程
  - 把 OfficeGO.exe 与生成的 INI 放同一目录，双击 exe 即按配置自动安装
  - 离线分发时再把下载目录里的 Office 文件夹一起放进同一目录
- 保存位置优先级：原 INI → exe 目录 → 当前目录 → `%ProgramData%\OfficeGO`
- 只读 ISO 场景会自动落到可写位置；如果全都不可写，则只能「开始安装」

---

## 4. INI

### 查找顺序

1. `--ini` 指定的路径
2. exe 所在目录
3. 当前工作目录
4. `%ProgramData%\OfficeGO\officego.ini`
5. 都没有 → 内置默认

### 完整示例

```ini
[office]
Product=O365ProPlusRetail
; 单产品模式才需要：Product=__Single2024Retail / __Single2024Volume
SingleApps=Word,Excel,PowerPoint
Platform=Win10Or11
Channel=Current
Arch=x64
Languages=zh-CN
Version=
ExcludedApps=Groove,Lync,OneDrive,Teams
InstallVisio=False
VisioEdition=Pro
InstallProject=False
ProjectEdition=Pro

[source]
ScanPath=
ScanDrives=True
Prefer=Auto
OfflineOnly=False
DownloadMode=Auto
DownloadThenInstall=False
DownloadOnly=False
CachePath=
KeepSource=True

[install]
ForceAppShutdown=True
UpdatesEnabled=False
ShowOfficeUI=True
CreateDesktopShortcuts=True

[activate]
KmsEnabled=True
KmsHost=
KmsPort=1688
; 批量版密钥（MAK/GVLK）；订阅/零售版不适用
ProductKey=
; 勾选后密钥加密写入 INI（默认不写）
SaveProductKey=False
FailOnActivationError=False

[ui]
Progress=True
```

配置是**宽松**的：缺项自动用默认值，非法值回退到安全默认值，并在 `--dry-run` 的「配置警告」和日志里列出。
INI 文件本身可以不存在，这时全部使用内置默认（M365 企业版 / Current / x64 / zh-CN）。

**大小写**：段名、键名、布尔值、枚举值都不区分大小写（`[OFFICE]`、`PRODUCT`、`TRUE`、`DOWNLOADONLY` 均可）；产品 ID、语言、排除组件会自动规范成标准写法。

### 常用产品

| 产品 | Product |
|---|---|
| Microsoft 365 企业版 | `O365ProPlusRetail` |
| Microsoft 365 家庭版 | `O365HomePremRetail` |
| Microsoft 365 商业版 | `O365BusinessRetail` |
| Office LTSC 2024 专业增强版 | `ProPlus2024Volume` |
| Office LTSC 2021 专业增强版 | `ProPlus2021Volume` |
| Office LTSC 2019 专业增强版 | `ProPlus2019Volume` |

### 通道

`Current` / `MonthlyEnterprise` / `SemiAnnual` / `SemiAnnualPreview` / `Beta` /
`PerpetualVL2024` / `PerpetualVL2021` / `PerpetualVL2019`

别名：`Monthly` = `Current`。

### Visio / Project

```ini
[office]
InstallVisio=True
VisioEdition=Pro      ; Pro / Std
InstallProject=True
ProjectEdition=Std    ; Pro / Std
```

程序会根据主产品自动推导 SKU：

| 主产品 | Visio | Project |
|---|---|---|
| `ProPlus2024Volume` | `VisioPro2024Volume` / `VisioStd2024Volume` | `ProjectPro2024Volume` / `ProjectStd2024Volume` |
| `ProPlus2021Volume` | `VisioPro2021Volume` / `VisioStd2021Volume` | `ProjectPro2021Volume` / `ProjectStd2021Volume` |
| `ProPlus2019Volume` | `VisioPro2019Volume` / `VisioStd2019Volume` | `ProjectPro2019Volume` / `ProjectStd2019Volume` |
| 零售 / M365 | `VisioProRetail` / `VisioStdRetail` | `ProjectProRetail` / `ProjectStdRetail` |

安装参数里会用 `|` 把多个产品拼起来：

```text
productstoadd="ProPlus2024Volume.16_zh-CN_x-none|VisioPro2024Volume.16_zh-CN_x-none|ProjectStd2024Volume.16_zh-CN_x-none"
```

---

## 5. 离线包

### 预下载

配置窗口的「固定版本」一行右侧有「预下载离线包」按钮：确认版本和语言后点击，会把完整包下载到下载目录（默认当前目录；显示进度、可取消）。完成后版本号固定为该构建号，整个文件夹可直接拷到其他电脑离线安装。之后更换产品不会改动通道和版本；只有切换系统到 Windows 7 才需要重新预下载。

### 目录结构

```text
<任意目录>\
├── OfficeGO.exe
├── officego.ini
└── Office\
    └── Data\
        ├── v64_16.0.20527.20112.cab
        └── 16.0.20527.20112\
            ├── i640.cab
            ├── s640.cab
            ├── i642052.cab        <- 语言 LCID，zh-CN=2052
            ├── s642052.cab
            ├── stream.x64.x-none.dat
            └── stream.x64.zh-cn.dat
```

### 搜索位置

- exe 目录、当前目录
- 上述目录的下一级子目录（如 `C2R_Current\Office\Data`）
- INI 的 `ScanPath`
- `ScanDrives=True` 时扫描所有已挂载盘符（ISO / U 盘）

### 完整性要求

以下文件必须全部存在且非空，缺一个就跳过：

```text
Office\Data\v64_<版本>.cab
Office\Data\<版本>\i640.cab
Office\Data\<版本>\s640.cab
Office\Data\<版本>\i64<LCID>.cab
Office\Data\<版本>\s64<LCID>.cab
Office\Data\<版本>\stream.x64.x-none.dat
Office\Data\<版本>\stream.x64.<语言>.dat
```

x86 把 `64` 换成 `32`、`x64` 换成 `x86`。

---

## 6. 执行逻辑

```text
1. 解析命令行与 INI
2. 非管理员 -> runas 重启自身（UAC），保留工作目录
3. 扫描离线包
4. 决定版本（见下表）
5. 决定来源：
   - Streaming（边下载边安装）-> 忽略离线包，只下载 C2R 引导，由 OfficeClickToRun 从 CDN 流式安装
   - Auto / DownloadThenInstall 且有匹配的完整离线包 -> 离线安装（只有 `Prefer=Online` 会忽略它）
   - 无离线包 + Auto -> 只下载 C2R 引导，启动 OfficeClickToRun 由 CDN 完成安装
   - 无离线包 + DownloadThenInstall -> 下载完整包（显示进度）后安装
   - DownloadOnly（旧模式）-> 下载完整包后退出
   - 需要重新下载时，删掉包里的 `Office` 目录即可
6. 解压 i*.cab 到 %CommonProgramFiles%\Microsoft Shared\ClickToRun
7. 隐藏运行 OfficeClickToRun.exe：
   - 离线/完整包：mediatype.16=<Local/DVD/UNC> baseurl.16="<源目录>"
   - 在线流式：mediatype.16=CDN sourcetype.16=CDN，baseurl.16 与 cdnbaseurl.16 都指向 CDN
   共同参数：deliverymechanism=<通道GUID> platform=x64 culture=zh-CN
   version.16=<版本> productstoadd="<产品>.16_<语言>_x-none"
   displaylevel=True acceptalleulas.16=True（ShowOfficeUI=False 时改为 False）
8. 校验 %ProgramFiles%\Microsoft Office\root\Office16
9. 可选：检测到 LTSC 时用 OSPP 做 KMS 激活
10. 写日志（仅 --log 时）并退出
```

补充：

- 源类型按可写性自动判定：可写目录 `Local`、只读 ISO/光盘 `DVD`、网络路径 `UNC`（与 YAOCTRI 一致）
- 64 位 Windows 上，ClickToRun 引导组件始终提取 64 位版（`i640.cab`），即使安装的是 32 位 Office
- `baseurl.16` 会去掉尾部反斜杠，避免 `"E:\"` 把引号转义掉

### 下载界面与位置

- 下载时显示进度窗（当前文件、已下载/总量、百分比、速度）
- 大文件（≥64 MB）默认用 8 个连接分段下载，CDN 支持 Range；小文件走单线程
- 分段失败会自动清理分片并回退单线程，不会留下半成品
- 只有在**下载**时显示进度窗口；开始安装后窗口关闭，全程隐藏
- 下载目录优先级：`CachePath` → 当前目录（可写时）→ `%ProgramData%\OfficeGO\Source`
- 下到当前目录时，目录结构就是标准离线包，可直接打包进 ISO
- 在线流式安装只下载 `i640.cab` / `i64<LCID>.cab`（约 34 MB），其余由 C2R 自己从 CDN 拉取

### 版本决策

> 配置窗口的版本框留空表示自动获取最新版本；保存时会写入实际构建号（断网用快照），也可以手填固定版本。

| 条件 | 版本来源 |
|---|---|
| INI 写了 `Version` | 该版本 |
| 未写 + 有离线包 | 离线包最高版本 |
| 未写 + 无离线包 + `Auto` | 在线最新 |
| 未写 + 无离线包 + `DownloadThenInstall` / `DownloadOnly` | 在线最新 |
| `Prefer=Offline` | 只用离线包，缺包退出（码 5） |
| `Prefer=Online` | 忽略离线包，在线最新 |

### 下载模式

| 模式 | 离线包存在时 | 无离线包时 | 是否安装 |
|---|---|---|---|
| `Auto`（自动） | 直接使用 | 边下载边安装（流式） | 是 |
| `DownloadThenInstall`（先下载后安装） | 直接使用 | 下载完整包后安装 | 是 |
| `Streaming`（边下载边安装） | 忽略，走 CDN 流式 | 边下载边安装（流式） | 是 |
| `DownloadOnly`（兼容旧用法） | 直接使用（不再下载） | 下载完整包后退出 | 否 |

下载目录：`CachePath` → 当前目录（可写时）→ `%ProgramData%\OfficeGO\Source`，支持断点续传；这个目录本身可以当离线包复用。

---

## 7. 激活（可选）

安装后按产品类型处理：

- **批量版 / LTSC**：KMS（填主机）或 MAK（只填密钥）
- **零售版**：可填自备零售密钥，OSPP 安装后联网激活；账户绑定的密钥仍需登录 Microsoft 账户
- **Microsoft 365 订阅版**：不使用产品密钥，只能登录 Microsoft 账户

判定：`HKLM\SOFTWARE\Microsoft\Office\ClickToRun\Configuration` 的 `ProductReleaseIds`
匹配 `ProPlus/Standard/Mondo/ProjectPro/ProjectStd/VisioPro/VisioStd`（可带 SPLA、年份）+ `Volume`。

零售版执行顺序：

```text
OSPP.VBS /dstatus          已授权则跳过
OSPP.VBS /inpkey:<密钥>    安装零售密钥
OSPP.VBS /act             联网激活
OSPP.VBS /dstatus          复核
```

批量版执行顺序：

```text
OSPP.VBS /dstatus          已授权则跳过
OSPP.VBS /inpkey:<密钥>     仅当填写了批量版密钥
OSPP.VBS /sethst:<主机>     仅当填写了 KMS 主机
OSPP.VBS /setacctskmsport:<端口>   仅当端口不是 1688
OSPP.VBS /act
OSPP.VBS /dstatus          复核
```

- 只填密钥、不填主机 → 按 **MAK** 联网激活
- 只填主机 → 使用系统已安装的 GVLK 走 KMS
- 两者都填 → 安装密钥后走 KMS

密钥安全：日志只显示末 5 位；密钥默认**不写入 INI**，只保存在内存中用于本次安装；勾选「保存到 INI（加密）」后以 `enc1:` AES 密文写入（仅防明文，不是强加密）。输入框会自动大写、过滤非法字符并补上短横线，同时校验位数和校验位。

前提：KMS 主机必须是你有权使用的服务器；MAK 密钥必须是你合法持有的授权。

---

## 8. 日志与退出码

### 日志

默认关闭。`--log` 打开：

```text
%ProgramData%\OfficeGO\logs\install-yyyyMMdd-HHmmss.log
```

`--log 相对路径` 也会落到上述目录，不会写 exe 目录或 ISO。

### 退出码

| 码 | 含义 |
|---|---|
| 0 | 成功 |
| 1 | 未处理异常 |
| 2 | 配置错误 |
| 4 | 版本解析失败 |
| 5 | 下载失败 / 缺少离线包 |
| 6 | 安装或激活失败 |
| 7 | 未获得管理员权限 |

---

## 9. 附录：所有接受的值

### 9.1 Product（完整列表）

以下为常用且已知的 C2R Product ID，下拉框显示「中文名称 (ID)」，也支持直接输入任意 Product ID。

#### Microsoft 365

| 名称 | Product ID |
|---|---|
| Microsoft 365 企业版 | `O365ProPlusRetail` |
| Microsoft 365 企业版（不含 Teams） | `O365ProPlusEEANoTeamsRetail` |
| Microsoft 365 商业版 | `O365BusinessRetail` |
| Microsoft 365 商业版（不含 Teams） | `O365BusinessEEANoTeamsRetail` |
| Microsoft 365 小型企业高级版 | `O365SmallBusPremRetail` |
| Microsoft 365 家庭版 | `O365HomePremRetail` |
| Microsoft 365 教育版 | `O365EduCloudRetail` |

#### Office 2024

| 名称 | Product ID |
|---|---|
| Office 专业增强版 2024 | `ProPlus2024Retail` |
| Office 专业版 2024 | `Professional2024Retail` |
| Office 家庭版 2024 | `Home2024Retail` |
| Office 小型企业版 2024 | `HomeBusiness2024Retail` |
| Word 2024 | `Word2024Retail` |
| Excel 2024 | `Excel2024Retail` |
| PowerPoint 2024 | `PowerPoint2024Retail` |
| Outlook 2024 | `Outlook2024Retail` |
| Access 2024 | `Access2024Retail` |
| OneNote（免费版） | `OneNoteFreeRetail` |
| Project Professional 2024 | `ProjectPro2024Retail` |
| Project Standard 2024 | `ProjectStd2024Retail` |
| Visio Professional 2024 | `VisioPro2024Retail` |
| Visio Standard 2024 | `VisioStd2024Retail` |
| Office LTSC 专业增强版 2024（批量） | `ProPlus2024Volume` |
| Office LTSC 标准版 2024（批量） | `Standard2024Volume` |
| Word 2024（批量） | `Word2024Volume` |
| Excel 2024（批量） | `Excel2024Volume` |
| PowerPoint 2024（批量） | `PowerPoint2024Volume` |
| Outlook 2024（批量） | `Outlook2024Volume` |
| Access 2024（批量） | `Access2024Volume` |
| OneNote 2024（批量） | `OneNote2024Volume` |
| Project Professional 2024（批量） | `ProjectPro2024Volume` |
| Project Standard 2024（批量） | `ProjectStd2024Volume` |
| Visio Professional 2024（批量） | `VisioPro2024Volume` |
| Visio Standard 2024（批量） | `VisioStd2024Volume` |
| Skype for Business 2024（批量） | `SkypeforBusiness2024Volume` |

#### Office 2021

| 名称 | Product ID |
|---|---|
| Office 专业增强版 2021 | `ProPlus2021Retail` |
| Office 专业版 2021 | `Professional2021Retail` |
| Office 个人版 2021 | `Personal2021Retail` |
| Office 家庭与学生版 2021 | `HomeStudent2021Retail` |
| Office 小型企业版 2021 | `HomeBusiness2021Retail` |
| Word 2021 | `Word2021Retail` |
| Excel 2021 | `Excel2021Retail` |
| PowerPoint 2021 | `PowerPoint2021Retail` |
| Outlook 2021 | `Outlook2021Retail` |
| Access 2021 | `Access2021Retail` |
| Publisher 2021 | `Publisher2021Retail` |
| Project Professional 2021 | `ProjectPro2021Retail` |
| Project Standard 2021 | `ProjectStd2021Retail` |
| Visio Professional 2021 | `VisioPro2021Retail` |
| Visio Standard 2021 | `VisioStd2021Retail` |
| Office LTSC 专业增强版 2021（批量） | `ProPlus2021Volume` |
| Office LTSC 标准版 2021（批量） | `Standard2021Volume` |
| Office LTSC 专业增强版 2021（SPLA） | `ProPlusSPLA2021Volume` |
| Office LTSC 标准版 2021（SPLA） | `StandardSPLA2021Volume` |
| Word 2021（批量） | `Word2021Volume` |
| Excel 2021（批量） | `Excel2021Volume` |
| PowerPoint 2021（批量） | `PowerPoint2021Volume` |
| Outlook 2021（批量） | `Outlook2021Volume` |
| Access 2021（批量） | `Access2021Volume` |
| Publisher 2021（批量） | `Publisher2021Volume` |
| OneNote 2021（批量） | `OneNote2021Volume` |
| Project Professional 2021（批量） | `ProjectPro2021Volume` |
| Project Standard 2021（批量） | `ProjectStd2021Volume` |
| Visio Professional 2021（批量） | `VisioPro2021Volume` |
| Visio Standard 2021（批量） | `VisioStd2021Volume` |
| Skype for Business 2021（批量） | `SkypeforBusiness2021Volume` |

#### Office 2019

| 名称 | Product ID |
|---|---|
| Office 专业增强版 2019 | `ProPlus2019Retail` |
| Office 标准版 2019 | `Standard2019Retail` |
| Word 2019 | `Word2019Retail` |
| Excel 2019 | `Excel2019Retail` |
| PowerPoint 2019 | `PowerPoint2019Retail` |
| Outlook 2019 | `Outlook2019Retail` |
| Access 2019 | `Access2019Retail` |
| Publisher 2019 | `Publisher2019Retail` |
| Project Professional 2019 | `ProjectPro2019Retail` |
| Project Standard 2019 | `ProjectStd2019Retail` |
| Visio Professional 2019 | `VisioPro2019Retail` |
| Visio Standard 2019 | `VisioStd2019Retail` |
| Office 专业增强版 2019（批量） | `ProPlus2019Volume` |
| Office 标准版 2019（批量） | `Standard2019Volume` |
| Word 2019（批量） | `Word2019Volume` |
| Excel 2019（批量） | `Excel2019Volume` |
| PowerPoint 2019（批量） | `PowerPoint2019Volume` |
| Outlook 2019（批量） | `Outlook2019Volume` |
| Access 2019（批量） | `Access2019Volume` |
| Publisher 2019（批量） | `Publisher2019Volume` |
| Project Professional 2019（批量） | `ProjectPro2019Volume` |
| Project Standard 2019（批量） | `ProjectStd2019Volume` |
| Visio Professional 2019（批量） | `VisioPro2019Volume` |
| Visio Standard 2019（批量） | `VisioStd2019Volume` |
| Skype for Business 2019（批量） | `SkypeForBusiness2019Volume` |

#### Office 2016

| 名称 | Product ID |
|---|---|
| Office 专业增强版 2016（批量） | `ProPlusVolume` |
| Office 标准版 2016（批量） | `StandardVolume` |
| Office Mondo 2016（批量） | `MondoVolume` |
| Word 2016（批量） | `WordVolume` |
| Excel 2016（批量） | `ExcelVolume` |
| PowerPoint 2016（批量） | `PowerPointVolume` |
| Outlook 2016（批量） | `OutlookVolume` |
| Access 2016（批量） | `AccessVolume` |
| Publisher 2016（批量） | `PublisherVolume` |
| OneNote 2016（批量） | `OneNoteVolume` |
| Project Professional 2016（批量） | `ProjectProVolume` |
| Project Standard 2016（批量） | `ProjectStdVolume` |
| Visio Professional 2016（批量） | `VisioProVolume` |
| Visio Standard 2016（批量） | `VisioStdVolume` |
| Office 专业增强版 2016（零售） | `ProPlusRetail` |
| Office 专业版 2016（零售） | `ProfessionalRetail` |
| Office 家庭与学生版 2016（零售） | `HomeStudentRetail` |
| Office 家庭与企业版 2016（零售） | `HomeBusinessRetail` |

### 9.2 Channel

| 规范名 | 别名 | 说明 |
|---|---|---|
| `Current` | `Monthly`、`CurrentChannel` | 当前通道（推荐） |
| `MonthlyEnterprise` | — | 企业月度 |
| `SemiAnnual` | — | 半年企业版 |
| `SemiAnnualPreview` | — | 半年预览 |
| `MonthlyPreview` | — | 月度预览 |
| `Beta` | `InsiderFast` | Beta 通道 |
| `DevMain` | `DogfoodDevMain` | 开发主线 |
| `MicrosoftElite` | — | Elite |
| `PerpetualVL2024` | `Perpetual2024` | LTSC 2024 批量 |
| `MicrosoftLTSC2024` | — | LTSC 2024 预览 |
| `PerpetualVL2021` | `Perpetual2021` | LTSC 2021 批量 |
| `MicrosoftLTSC2021` | — | LTSC 2021 预览 |
| `PerpetualVL2019` | `Perpetual2019` | LTSC 2019 批量 |
| `MicrosoftLTSC2019` | `MicrosoftLTSC` | LTSC 2019 预览 |

也接受通道 GUID 原文。

### 9.3 Platform 与 Arch

`Platform`：`Win10Or11`（默认）或 `Win7`。只影响配置窗口的产品筛选与版本策略：

- `Win7`：可用类型限 Microsoft 365 / Office 2016 / Mondo，通道限 Current，保存时版本默认固定为 `16.0.12527.22286`
- 缺省时按当前系统识别

`Arch`：`x64`、`x86`、`arm64`、`x86 + x64`（`amd64` 归一化为 `x64`）。INI 未写 `Arch` 时按本机架构识别。

- `arm64`：实际安装 x64 版，由系统模拟运行
- `x86 + x64`：下载两套源文件（适合做通用 ISO），安装时使用本机原生架构（64 位系统装 x64，32 位系统装 x86）

### 9.4 Languages（语言 / LCID）

| 语言 | LCID | 语言 | LCID | 语言 | LCID |
|---|---|---|---|---|---|
| ar-SA | 1025 | bg-BG | 1026 | cs-CZ | 1029 |
| da-DK | 1030 | de-DE | 1031 | el-GR | 1032 |
| en-US | 1033 | en-GB | 2057 | es-ES | 3082 |
| es-MX | 2058 | et-EE | 1061 | fi-FI | 1035 |
| fr-FR | 1036 | fr-CA | 3084 | he-IL | 1037 |
| hi-IN | 1081 | hr-HR | 1050 | hu-HU | 1038 |
| id-ID | 1057 | it-IT | 1040 | ja-JP | 1041 |
| kk-KZ | 1087 | ko-KR | 1042 | lt-LT | 1063 |
| lv-LV | 1062 | MS-MY | 1086 | nb-NO | 1044 |
| nl-NL | 1043 | pl-PL | 1045 | pt-BR | 1046 |
| pt-PT | 2070 | ro-RO | 1048 | ru-RU | 1049 |
| sk-SK | 1051 | sl-SI | 1060 | sr-Latn-RS | 9242 |
| sv-SE | 1053 | th-TH | 1054 | tr-TR | 1055 |
| uk-UA | 1058 | vi-VN | 1066 | zh-CN | 2052 |
| zh-TW | 1028 | | | | |

多个语言用逗号分隔。**第一个是显示语言**（界面、快捷方式、右键菜单），其余语言只安装文本/校对工具，不改变界面语言。

### 9.5 布尔值

`True` / `False`、`1` / `0`、`Yes` / `No`、`On` / `Off`、`Y` / `N`（不区分大小写）。

### 9.6 其他枚举

| 键 | 接受值 |
|---|---|
| `Prefer` | `Auto` / `Offline` / `Online` |
| `DownloadMode` | `Auto` / `DownloadThenInstall`（`Download`、`Download-Then-Install`） / `Streaming`（`Stream`） / `DownloadOnly`（`Download-Only`，兼容旧用法） |
| `DownloadThenInstall` / `DownloadOnly` / `OnlyDownload` | 布尔值，等价于对应的 DownloadMode |
| `VisioEdition` | `Pro` / `Professional` / `Std` / `Standard` |
| `ProjectEdition` | 同上 |
| `Platform` | `Win10Or11` / `Win7` |
| `Version` | 空（自动获取并写入），或 `16.0.xxxxx.yyyyy`（手动固定） |
| `KmsPort` | 1–65535（越界回退 1688） |
| `Progress`（ui） | 布尔值；默认 True，下载时显示进度窗 |
| `--log-level` | `Debug` / `Info` / `Warn`（`Warning`） / `Error` |

### 9.7 ExcludedApps

`Access`、`Excel`、`Lync`、`OneDrive`、`OneNote`、`Outlook`、`PowerPoint`、`Publisher`、`Teams`、`Word`、`Groove`。

多个用逗号分隔。`Groove` 是旧的 OneDrive for Business，通常保持排除。

程序会按所选产品自动过滤：不属于该产品的组件会被丢弃；单应用产品不能排除自身；Visio / Project 等独立产品会清空排除列表。

2024 版开始没有 `Publisher` 和 `Groove`；`Teams` 仅随 Microsoft 365 和 LTSC 2021 提供。

## 10. 常见问题

**INI 不生效**

- 确认文件名是 `officego.ini`
- 用 `--dry-run` 看第一行打印的 INI 路径
- 命令行开关会覆盖 INI

**离线包不被识别**

- 对照第 5 节的完整性清单，注意 LCID 是十进制（zh-CN = 2052）
- 用 `--dry-run` 查看扫描结果

**KMS 激活失败**

- 确认 1688 端口可达、主机名可解析
- 确认已安装匹配的 GVLK/MAK；可在 INI 填 `ProductKey`
- 看日志里的 OSPP 输出片段

**SmartScreen 提示未知发布者**

- exe 未签名，属正常现象；可自行签名或加白名单

**安装完成后仍未激活**

- M365 需要手动登录账号
- LTSC 需要有效的 KMS/MAK 环境

---

## 许可证

本项目采用 [GNU General Public License v3.0](../LICENSE)（GPL-3.0）。

---

## 作者

ASYS科技

- B 站主页：https://space.bilibili.com/1052798387
- © 2026 ASYS科技
