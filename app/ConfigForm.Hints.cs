using System;
using System.Drawing;
using System.Windows.Forms;

namespace OfficeInstaller
{
    public sealed partial class ConfigForm
    {
        /// <summary>只保留少量必要的悬停提示（Windows 原生 ToolTip）。</summary>
        private void SetupHints()
        {
            SetHint(_downloadMode, "自动：离线包优先，缺包时流式安装；先下载后安装：完整下载后再安装；边下载边安装：只下引导由 Office 从 CDN 流式安装。");
            SetHint(_components, "勾选要安装的组件；全部取消时可只安装下面的 Visio / Project。");
            SetHint(_keyInput, "粘贴 25 位产品密钥；同一产品只能保留一个密钥。");
            SetHint(_autoMatchButton, "根据下方已添加密钥列表自动选择安装产品。");
            SetHint(_saveProductKey, "勾选后把密钥加密写入配置文件；不勾选只在本次安装使用。");
            SetHint(_uninstallCleanButton, "卸载并清理残留；可勾选下方选项清理所有版本的 Office。");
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
