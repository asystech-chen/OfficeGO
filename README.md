# OfficeGO

Office Click-to-Run 安装器（离线优先 / 在线兜底，单 exe）。

- 不使用 Microsoft ODT 的 `setup.exe`
- 直接调用 Office 自带的 `OfficeClickToRun.exe` 完成安装
- 下载时显示进度条和速度；大文件 8 线程分段下载，安装时隐藏
- 在线安装只下载 C2R 引导，其余由 OfficeClickToRun 从 CDN 完成
- 可在当前目录生成离线包（目录可写时优先下到当前目录）；配置窗口提供「预下载离线包」按钮，下载完整个文件夹可直接拷走
- INI 缺失或有问题时自动弹出配置窗口；可直接开始安装（仅本次生效），或生成自动安装配置文件（exe + ini，离线再带 Office 文件夹）
- 支持导出微软 ODT 配置（configuration.xml）；不受 ODT 支持的配置项会在导出前逐条提示
- 配置窗口「卸载」选项卡：正常卸载当前安装的 Office，或强力卸载并清理残留（注册表、缓存、许可证等）；可勾选「清理所有版本的 Office」执行 AIO 全量清理（C# 实现，不依赖 VBS）
- 配置窗口按「Windows 平台 → 架构 → 产品类别 → 产品类型/年份 → 具体产品」筛选，平台与架构默认跟随本机
- 保存配置时会把版本号固定写入 INI，避免官方发布新版本后重新下载资源
- 可选：一并安装 Visio / Project（自动匹配年份与批量/零售 SKU）
- 可选：安装后执行激活——批量版用 KMS 主机或 MAK/GVLK 密钥，零售版可用自备零售密钥
- 粘贴产品密钥即可离线识别产品（零售 / MAK / GVLK / OEM），自动选择对应版本；Windows 密钥会提示不是 Office 密钥
- **不包含任何激活/授权绕过逻辑**：M365 订阅仍需登录账号；KMS 必须是你有权使用的服务器
## 构建

```bash
./build.sh
```

产物：`build/OfficeGO.exe`（约 339 KB）。

运行环境：Windows 10 1903+ / Windows 11 自带 .NET Framework 4.8；**Windows 7 SP1 需要预先安装 .NET Framework 4.8**，并且系统要支持 TLS 1.2（否则无法从微软 CDN 下载）。

## 使用

```text
OfficeGO.exe                 普通安装（离线优先，自动决策）
OfficeGO.exe --dry-run       只解析配置并打印决策，不下载、不安装
OfficeGO.exe --log           启用日志
OfficeGO.exe --log D:\a.log  指定日志文件
OfficeGO.exe --offline-only  只允许离线安装
OfficeGO.exe --online-only   强制在线下载
OfficeGO.exe --download      先下载到缓存，再从缓存安装
OfficeGO.exe --download-only 仅下载，不安装
OfficeGO.exe --config        打开配置窗口
OfficeGO.exe --no-config-ui  不弹出配置窗口
OfficeGO.exe --ini X:\a.ini  指定 INI
OfficeGO.exe --uninstall     卸载已安装的 Click-to-Run Office
OfficeGO.exe --uninstall-clean 卸载并彻底清理 Office 残留
OfficeGO.exe --uninstall-all 清理所有版本的 Office（C2R + MSI + UWP + 许可证残留）
```

退出码：`0` 成功 / `1` 未处理的异常 / `2` 配置错误 / `4` 版本解析失败 / `5` 下载失败 / `6` 安装失败 / `7` 未获得管理员权限 / `8` 卸载失败。

## 配置窗口

窗口最上方有两个快捷按钮：

- **看不懂，我只想用三件套**：自动选择 Office 2024 家庭版，只安装 Word、Excel、PowerPoint；确认框会提醒 Office 不是免费软件，确认后按「先下载完整安装包再安装」执行，且不保存 INI。Windows 7 下回退为 Office 2016 家庭与学生版
- **我有密钥，去激活页输入**：自动切到「激活」页并定位到产品密钥输入框；粘贴密钥后点击「自动匹配适合的产品」，离线识别成功后自动切换产品与通道，并切回「安装」页显示结果。Windows 密钥会提示不是 Office 密钥，不做任何修改

按五层依次选择：

1. **Windows 平台**：`Windows 10 / 11` 或 `Windows 7`，默认识别当前系统，可手动改
2. **架构**：x64 / x86 / arm64 / x86+x64，默认跟随本机架构，可手动改（Windows 7 下不提供 arm64）
3. **产品类别**：`套件` 或 `单个产品`
4. **产品类型 / 年份**：套件为 Microsoft 365 / Office 2024 / 2021 / 2019 / 2016 / Mondo；单个产品为 2024 / 2021 / 2019 / 2016
5. **具体产品**：套件列出套件和独立 SKU，单个产品列出 `Retail` / `VL`；支持输入过滤

单个产品模式下，组件区勾选的应用会分别拼成独立 SKU（如 `Word2024Retail|Excel2024Retail`），默认全部勾选；取消勾选即不安装。

联动规则：

- 更新通道随**具体产品**自动切换：零售版 / Microsoft 365 → Current；批量版（SKU 以 `Volume` 结尾）→ 对应年份的 PerpetualVL 通道。切换后仍可手动改
- Windows 7 只提供 Microsoft 365、Office 2016、Mondo 三类，通道只有 Current（微软只为 Current 通道发布 Windows 7 构建）
- 选择 Windows 7 时版本自动固定为 `16.0.12527.22286`（微软 2023-01-10 发布的最后一个 Windows 7 版本）
- Visio / Project 的附带安装项跟随当前产品的年份；Microsoft 365 与 Mondo 不显示（本身已包含或没有对应独立 SKU）
- 附加语言列表会勾选并锁定当前显示语言（显示语言本身已安装对应校对工具），其余语言自由勾选

**版本固定**：版本框默认留空，显示「自动获取最新版本」。打开窗口时后台查询一次最新构建，框边会显示「正在获取 / 已获取 xxx / 离线，将使用快照 xxx」，不会弹窗打断。也可以直接手填版本号，手填优先。保存时：手填值 > 在线最新 > 内置快照；断网时直接用快照写入 `Version=`，不再额外提示。Windows 7 固定使用 `16.0.12527.22286`。

## INI 查找顺序

1. `--ini <路径>`
2. exe 所在目录
3. 当前工作目录
4. `%ProgramData%\OfficeGO\officego.ini`
5. 都没有 → 内置默认（Microsoft 365 企业版 / Current / x64 / zh-CN）

日志固定走 `%ProgramData%\OfficeGO\logs`；下载目录默认当前目录（可写时），否则 `%ProgramData%\OfficeGO\Source`。只有用户主动保存配置时，才会按「原 INI → exe 目录 → 当前目录 → ProgramData」选第一个可写位置写入 INI。

## 下载模式

命令行与 INI 都支持，**命令行优先**：

| 命令行 | INI | 行为 |
|---|---|---|
| （默认） | `DownloadMode=Auto` | 自动：有完整离线包时直接安装，否则在线流式安装 |
| `--download` | `DownloadMode=DownloadThenInstall` | 先下载后安装：有完整离线包时直接安装；否则先下载完整包再安装 |
| （配置窗口） | `DownloadMode=Streaming` | 边下载边安装：始终只下 C2R 引导，由 OfficeClickToRun 从 CDN 流式安装（失败回退完整下载） |
| `--download-only` | `DownloadMode=DownloadOnly` | 兼容旧用法：只下载，不安装 |

也兼容 `DownloadThenInstall=True` / `DownloadOnly=True` 两个布尔开关。

## 完整 INI 示例

```ini
[office]
Product=O365ProPlusRetail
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
ProductKey=
FailOnActivationError=False

[ui]
Progress=True
```

每个键的取值范围见 `docs/README.md` 第 9 章。

配置是**宽松**的：缺项自动用默认值；非法值会回退到安全默认值，并在 `--dry-run` 的「配置警告」和日志里列出，不再直接报错退出。

## 目录约定

完整使用说明见 `docs/README.md`（构建时自动复制到产物目录）。

可写位置：

- 下载目录：`CachePath` → 当前目录（可写时）→ `%ProgramData%\OfficeGO\Source`
- 日志：`%ProgramData%\OfficeGO\logs\`（仅 `--log` 时创建）
- 临时解压：`%TEMP%\OfficeGO\`

离线包目录结构（放在 exe 同级或任意扫描路径即可）：

```text
任意目录\
├── OfficeGO.exe
├── officego.ini        （可选，首次运行会弹配置窗口生成）
└── Office\
    └── Data\
        ├── v64_16.0.20527.20112.cab
        └── 16.0.20527.20112\
            ├── i640.cab
            ├── s640.cab
            ├── i642052.cab
            ├── s642052.cab
            ├── stream.x64.x-none.dat
            └── stream.x64.zh-cn.dat
```

`*_Configurator` / `YAOCTRI` 生成的离线源同样适用。

## 安装流程

1. 解析命令行与 INI
2. 非管理员 → 以 `runas` 重新启动自身
4. 扫描离线包（exe 目录、当前目录、INI 路径、可选盘符）
5. 决策：
   - `Auto`：有匹配版本的完整离线包 → 离线安装；无 → 只下 C2R 引导，由 OfficeClickToRun 从 CDN 完成安装
   - `DownloadThenInstall`：下载完整包（显示进度）后安装
   - `DownloadOnly`：下载完整包（显示进度）后退出
6. 下载时显示进度窗；进入安装阶段后关闭
7. 解压 `i*.cab` 到 `%CommonProgramFiles%\Microsoft Shared\ClickToRun`
8. 以隐藏进程运行 `OfficeClickToRun.exe`（`displaylevel=False`）
9. 校验 `%ProgramFiles%\Microsoft Office\root\Office16`
10. 可选：安装后执行激活（批量版 KMS/MAK，零售版可安装零售密钥）
11. 按退出码结束

## 激活（可选）

`[activate]` 段在安装后按产品类型处理：

- **批量版 / LTSC**：KMS（填主机）或 MAK（只填密钥）
- **零售版**：可填自备零售密钥，按 OSPP 安装并联网激活；账户绑定的密钥仍需在 Office 里登录 Microsoft 账户
- **Microsoft 365 订阅版**：不使用产品密钥，只能登录 Microsoft 账户

```ini
[activate]
KmsEnabled=True
KmsHost=kms.example.com   ; 可留空（留空则按 MAK 激活）
KmsPort=1688
ProductKey=               ; 可选：批量版 MAK/GVLK 密钥
SaveProductKey=False      ; 勾选后密钥加密写入 INI（默认不写）
FailOnActivationError=False
```

判定依据：`HKLM\SOFTWARE\Microsoft\Office\ClickToRun\Configuration` 的 `ProductReleaseIds`，
匹配 `ProPlus/Standard/Mondo/ProjectPro/ProjectStd/VisioPro/VisioStd`（可带 SPLA、年份）+ `Volume`。

激活使用系统自带的 `OSPP.VBS`：`/inpkey`（可选）→ `/sethst`（可选）→ `/setacctskmsport` → `/act` → `/dstatus` 复核。

- 只填密钥、不填主机 → 按 MAK 联网激活
- 只填主机 → 使用系统已安装的 GVLK 走 KMS

**安全**：日志只显示密钥末 5 位；密钥默认不写入 INI，只保存在内存中用于本次安装；勾选「保存到 INI（加密）」后以 `enc1:` AES 密文写入（仅防明文，不是强加密）。输入密钥时会自动大写、过滤非法字符、补短横线，并校验位数与校验位。

**前提**：KMS 主机必须是您单位/你自己有权使用的 KMS 服务器，MAK 密钥必须是你合法持有的授权。
本工具不内置 KMS 模拟器、GVLK 自动填充或任何绕过逻辑。

## 已知限制

- `OfficeClickToRun.exe` 的参数属于未公开接口，Office 大版本升级后可能需要调整
- 未处理“已安装 Office 的修复/升级”场景，建议在干净系统上安装
- 未签名 exe，SmartScreen 可能提示未知发布者
- 仅支持 x64 / x86；ARM64 未实现
- KMS 激活依赖 OSPP 与网络可达性；失败只记日志（除非 `FailOnActivationError=True`）
- 本仓库的 Windows 运行链只能在 Windows 实机验证；Linux 侧只验证编译与逻辑单测

---

## 许可证

本项目采用 [GNU General Public License v3.0](LICENSE)（GPL-3.0）。

---

## 作者

ASYS科技

- B 站主页：https://space.bilibili.com/1052798387
- © 2026 ASYS科技
