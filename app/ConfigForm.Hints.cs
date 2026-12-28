using System;
using System.Drawing;
using System.Windows.Forms;

namespace OfficeInstaller
{
    public sealed partial class ConfigForm
    {
        /// <summary>悬停提示（Windows 原生 ToolTip），各控件的作用说明。</summary>
        private void SetupHints(Button start, Button saveOnly, Button odtButton, Button cancel, Button threeApps, Button keyButton)
        {
            if (_hintTip == null)
            {
                return;
            }

            SetHint(threeApps, "自动选择 Office 2024 家庭版，只安装 Word、Excel、PowerPoint，" +
                               "并按「先下载后安装」执行；不会保存配置文件。");
            SetHint(keyButton, "切换到「激活」页并定位到产品密钥输入框。" +
                               "粘贴密钥后点击「自动匹配适合的产品」即可自动选择对应版本。");

            SetHint(_platform, "选择目标 Windows 平台；会影响可选产品类型、通道和版本。");
            SetHint(_arch, "选择安装架构；默认跟随本机。");
            SetHint(_kind, "套件：安装整套 Office；单个产品：按组件分别拼成独立 SKU。");
            SetHint(_type, "按年份/产品系列筛选具体产品。");
            SetHint(_product, "选择具体产品，支持直接输入名称或 ID 筛选。");
            SetHint(_channel, "更新通道；零售/Microsoft 365 用 Current，Volume 批量版用对应年份的 PerpetualVL。");
            SetHint(_language, "Office 界面显示语言。");
            SetHint(_extraLanguages, "额外安装的语言包（只含文本校对工具）；显示语言固定包含且不可取消。");
            SetHint(_version, "留空＝自动获取最新版本；也可以手动填写固定版本号。");
            SetHint(_versionStatus, "当前版本来源：正在获取 / 已获取 / 离线快照 / 手动指定。");
            SetHint(_predownload, "提前把完整离线安装包下载到下载目录，之后可拷贝给别人离线安装。");
            SetHint(_components, "勾选要安装的组件。全部取消时，可只安装下面勾选的 Visio / Project。");
            SetHint(_visio, "额外安装 Visio，年份跟随当前产品；Microsoft 365 / Mondo 不显示。");
            SetHint(_project, "额外安装 Project，年份跟随当前产品；Microsoft 365 / Mondo 不显示。");
            SetHint(_downloadMode, "自动：有离线包直接用，否则边下载边安装；先下载后安装：完整下载后再安装；边下载边安装：只下载 C2R 引导，由 Office 从 CDN 流式安装。");
            SetHint(_showOfficeUi, "安装时显示 Office 自带的安装进度窗口。");
            SetHint(_desktopShortcuts, "安装完成后为已安装的 Office 应用创建桌面快捷方式。");

            SetHint(_kmsEnabled, "总开关：开启后，安装完成会尝试用下面的 KMS 主机或产品密钥自动激活。");
            SetHint(_kmsHost, "KMS 服务器地址（仅 Volume 批量版可用）。只填密钥不填主机时按 MAK 联网激活。");
            SetHint(_kmsPort, "KMS 服务器端口，默认 1688。");
            SetHint(_keyInput, "粘贴 25 位 Office 产品密钥，会自动补短横线。" +
                              "可输入多个产品的密钥，同一产品只能保留一个。");
            SetHint(_autoMatchButton, "只看下方密钥列表中的所有密钥自动配置产品：支持 Office 套件 + Visio/Project，也支持单个产品多应用（如 Word+Excel+PowerPoint）密钥。匹配完成后切回「安装」页显示结果。");
            SetHint(_addKeyButton, "把输入框里的密钥加入下方列表。同一产品已有密钥时会提示先移除旧密钥。");
            SetHint(_saveProductKey, "勾选后把密钥加密写入配置文件；不勾选则只在本次安装使用。");
            SetHint(_keyList, "已添加的产品密钥。绿色＝已识别产品，橙色＝未识别；选中后点「移除选中」或按 Delete 删除。");
            SetHint(_removeKeyButton, "移除表格中选中的密钥。");

            SetHint(start, "按当前配置立即开始安装，不保存配置文件。");
            SetHint(saveOnly, "生成自动安装配置文件（officego.ini）并弹出分发教程。");
            SetHint(odtButton, "按当前配置生成微软 Office Deployment Tool 的 configuration.xml；配合官方 ODT 的 setup.exe /configure 使用。");
            SetHint(_uninstallInfo, "当前检测到的 Click-to-Run Office 产品和版本。");
            SetHint(_uninstallNormalButton, "通过 OfficeClickToRun 卸载当前安装的 Office，保留设置和激活残留。");
            SetHint(_uninstallCleanButton, "卸载后清理 ClickToRun 注册表、ARP、服务、计划任务、Office 目录和激活许可证残留。");
            SetHint(_uninstallAllCheck, "勾选后上面的卸载按钮走 AIO 全量清理流程（C# 实现，不依赖 VBS）：清理所有版本的 Office（C2R、MSI 2000/XP/2003/2007/2010/2013/2016、UWP Store 版）以及许可证和相关残留。");
            SetHint(cancel, "关闭配置窗口，不安装也不保存。");
        }

        private void SetHint(Control control, string text)
        {
            if (_hintTip != null && control != null)
            {
                _hintTip.SetToolTip(control, text);
            }
        }

        private void ShowActivationHintBalloon()
        {
            ShowBalloonHint(_keyInput, "填写产品密钥",
                "在输入框粘贴 25 位产品密钥并点击「添加密钥」加入列表，然后点击最下方「自动匹配适合的产品」即可自动选择版本。");
        }

        /// <summary>Windows 原生气球提示（类似 XP 大写锁定提示），用于主动引导。</summary>
        private void ShowBalloonHint(Control anchor, string title, string text)
        {
            if (_balloonTip == null || anchor == null ||
                !IsHandleCreated || !anchor.IsHandleCreated || !anchor.Visible)
            {
                return;
            }
            try
            {
                _balloonTip.ToolTipTitle = title;
                _balloonTip.Show(text, anchor,
                    new Point(anchor.Width / 2, anchor.Height / 2), 7000);
            }
            catch
            {
                // ToolTip may fail if the anchor is not visible yet.
            }
        }
    }
}
