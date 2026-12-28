using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using OfficeInstaller.Core;

namespace OfficeInstaller
{
    public sealed partial class ConfigForm
    {
        private void BeginKeyGuide()
        {
            _kmsEnabled.Checked = true;
            _tabs.SelectedTab = _activationTab;
            _keyStatus.ForeColor = Color.DimGray;
            _keyStatus.Text = "在这里输入或粘贴产品密钥，然后点击「自动匹配适合的产品」。";
            _keyInput.Focus();
            _keyInput.SelectAll();
            _activationHintShown = true;
            if (IsHandleCreated)
            {
                BeginInvoke(new Action(delegate
                {
                    _keyInput.Focus();
                    _keyInput.SelectAll();
                    ShowActivationHintBalloon();
                }));
            }
        }

        private bool ApplyProductMatch(KeyLookupResult match)
        {
            if (match == null)
            {
                return false;
            }

            string type = ProductCatalog.TypeOf(match.ProductId);
            if (type == null)
            {
                MessageBox.Show(this, "无法确定该密钥对应的产品类型。", "OfficeGO",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }
            if (!PlatformCatalog.SupportsType(SelectedPlatform(), type))
            {
                MessageBox.Show(this,
                    "该密钥对应 " + match.ProductName + "，当前选择的 Windows 平台不支持该产品。",
                    "OfficeGO", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            string legacyYear;
            bool legacyVolume;
            string legacyApp;
            bool single = ProductCatalog.TryParseLegacySingle(
                match.ProductId, out legacyYear, out legacyVolume, out legacyApp);
            string productId = single
                ? ProductCatalog.SingleId(legacyYear, legacyVolume)
                : match.ProductId;

            _filtering = true;
            try
            {
                SelectChoice(_kind, single ? "Single" : "Suite", "Suite");
                FillTypeItems(type);
                _type.SelectedItem = type;
                RebuildProductItems(productId);
                SelectChoice(_channel, match.Channel, "Current");
                RebuildComponents(_source.ExcludedApps);
                if (single)
                {
                    ForceComponents(new[] { legacyApp });
                }
                UpdateAddonRows();

                _versionEdited = false;
                _versionFromIni = false;
                UpdateVersionDefault(true);
            }
            finally
            {
                _filtering = false;
            }
            return true;
        }

        private KeyEntry PickListKeyForMatch()
        {
            if (_keyList.SelectedItems.Count > 0)
            {
                KeyEntry selected = _keyList.SelectedItems[0].Tag as KeyEntry;
                if (selected != null)
                {
                    return selected;
                }
            }
            KeyEntry first = null;
            foreach (ListViewItem item in _keyList.Items)
            {
                KeyEntry entry = item.Tag as KeyEntry;
                if (entry == null)
                {
                    continue;
                }
                if (first == null)
                {
                    first = entry;
                }
                if (string.Equals(entry.Slot, "Office 套件", StringComparison.OrdinalIgnoreCase))
                {
                    return entry;
                }
            }
            return first;
        }

        private sealed class KeyMatchInfo
        {
            public string Key;
            public KeyLookupResult Match;
            public string Slot;
            public bool IsSingle;
            public string Year;
            public bool Volume;
            public string App;
            public string Edition;
        }

        private static KeyMatchInfo BuildKeyInfo(string key, KeyLookupResult match)
        {
            KeyMatchInfo info = new KeyMatchInfo();
            info.Key = key;
            info.Match = match;
            info.Slot = ProductCatalog.KeySlot(match.ProductId);
            string year;
            bool volume;
            string app;
            if (ProductCatalog.TryParseLegacySingle(match.ProductId, out year, out volume, out app))
            {
                info.IsSingle = true;
                info.Year = year;
                info.Volume = volume;
                info.App = app;
                return info;
            }
            string id = match.ProductId ?? string.Empty;
            string prefix = null;
            if (info.Slot == "Visio")
            {
                prefix = "visio";
            }
            else if (info.Slot == "Project")
            {
                prefix = "project";
            }
            if (prefix != null)
            {
                string rest = id.Substring(prefix.Length);
                info.Edition = rest.StartsWith("Pro", StringComparison.OrdinalIgnoreCase) ? "Pro" : "Std";
                rest = rest.Length >= 3 ? rest.Substring(3) : string.Empty;
                info.Volume = rest.EndsWith("Volume", StringComparison.OrdinalIgnoreCase);
                if (info.Volume)
                {
                    rest = rest.Substring(0, rest.Length - 6);
                }
                info.Year = string.IsNullOrEmpty(rest) ? "2016" : rest;
            }
            return info;
        }

        private bool ValidateAddonKeys(KeyMatchInfo visio, KeyMatchInfo project,
            string baseYear, bool baseVolume, string baseLabel)
        {
            if (visio == null && project == null)
            {
                return true;
            }
            if (string.IsNullOrEmpty(baseYear))
            {
                MessageBox.Show(this,
                    "当前产品（Microsoft 365 / Mondo）不支持附带安装 Visio 或 Project，无法匹配附加项密钥。",
                    "自动匹配", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }
            foreach (KeyMatchInfo addon in new[] { visio, project })
            {
                if (addon == null)
                {
                    continue;
                }
                string label = addon.Slot ?? "附加项";
                if (!string.Equals(addon.Year, baseYear, StringComparison.OrdinalIgnoreCase))
                {
                    MessageBox.Show(this,
                        label + " 密钥是 " + addon.Year + " 年版，与" + baseLabel + "（" + baseYear +
                        " 年版）不一致，无法自动匹配，请手动调整产品或密钥。",
                        "自动匹配", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return false;
                }
                if (addon.Volume != baseVolume)
                {
                    MessageBox.Show(this,
                        label + " 密钥是" + (addon.Volume ? "批量（Volume）" : "零售（Retail）") +
                        "版，与" + baseLabel + "不一致，无法自动匹配，请手动调整产品或密钥。",
                        "自动匹配", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return false;
                }
            }
            return true;
        }

        private void ApplyAddonChecks(KeyMatchInfo visio, KeyMatchInfo project)
        {
            if (visio != null && _visioAvailable)
            {
                SelectChoice(_visioEdition, visio.Edition ?? "Pro", "Pro");
                _visio.Checked = true;
            }
            if (project != null && _projectAvailable)
            {
                SelectChoice(_projectEdition, project.Edition ?? "Pro", "Pro");
                _project.Checked = true;
            }
        }

        private bool ApplySingleApps(IEnumerable<KeyMatchInfo> singles)
        {
            List<KeyMatchInfo> list = new List<KeyMatchInfo>(singles);
            string year = null;
            bool volume = false;
            List<string> apps = new List<string>();
            foreach (KeyMatchInfo info in list)
            {
                if (year == null)
                {
                    year = info.Year;
                    volume = info.Volume;
                }
                else if (!string.Equals(year, info.Year, StringComparison.OrdinalIgnoreCase) ||
                         volume != info.Volume)
                {
                    MessageBox.Show(this,
                        "单个产品密钥必须属于同一年份、同一种授权类型（零售或批量），" +
                        "但列表里混有不同年份/类型。\r\n请先移除不匹配的密钥后再自动匹配。",
                        "自动匹配", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return false;
                }
                if (!string.IsNullOrEmpty(info.App) && !apps.Contains(info.App))
                {
                    apps.Add(info.App);
                }
            }
            if (apps.Count == 0)
            {
                return false;
            }
            string type = ProductCatalog.TypeForYear(year);
            if (!PlatformCatalog.SupportsType(SelectedPlatform(), type))
            {
                MessageBox.Show(this,
                    "当前选择的 Windows 平台不支持 " + year + " 年的单个产品。",
                    "自动匹配", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }
            if (!ApplyProductMatch(list[0].Match))
            {
                return false;
            }
            ForceComponents(apps.ToArray());
            UpdateAddonRows();
            return true;
        }

        /// <summary>
        /// 自动匹配：综合输入框和密钥列表中的所有密钥，自动配置安装产品。
        /// 支持套件 + Visio/Project 多密钥、以及单个产品多应用密钥。
        /// </summary>
        private void AutoMatchKeyFromInput()
        {
            List<string> keys = new List<string>();
            foreach (ListViewItem item in _keyList.Items)
            {
                KeyEntry entry = item.Tag as KeyEntry;
                if (entry != null)
                {
                    keys.Add(entry.Key);
                }
            }

            string inputCanonical = null;
            KeyLookupResult inputMatch = null;
            bool inputUsed = false;
            if (!string.IsNullOrWhiteSpace(_keyInput.Text))
            {
                string digits;
                string error = ProductKeyFormat.Validate(_keyInput.Text, out inputCanonical, out digits);
                if (error == null)
                {
                    inputMatch = QuickSetup.MatchKey(inputCanonical);
                    if (inputMatch.Status == KeyLookupStatus.InvalidFormat)
                    {
                        error = inputMatch.Message;
                    }
                    else if (inputMatch.Status == KeyLookupStatus.WindowsKey)
                    {
                        error = inputMatch.Message;
                    }
                    else if (inputMatch.Status == KeyLookupStatus.Unknown)
                    {
                        error = inputMatch.Message ?? "无法识别该密钥对应的版本。";
                    }
                }
                if (error != null)
                {
                    MessageBox.Show(this, error, "产品密钥", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    _keyInput.Focus();
                    return;
                }
                inputUsed = true;

                if (inputMatch.AccountBound)
                {
                    if (!ApplyProductMatch(inputMatch))
                    {
                        return;
                    }
                    _kmsEnabled.Checked = true;
                    _keyInput.Text = string.Empty;
                    UpdateKeyStatus();
                    MessageBox.Show(this,
                        "该密钥为绑定型（兑换）密钥，无需加入密钥列表；安装后请在 Office 中登录 Microsoft 账户激活。",
                        "产品密钥", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    _tabs.SelectedTab = _installTab;
                    return;
                }

                bool already = false;
                foreach (ListViewItem item in _keyList.Items)
                {
                    KeyEntry existing = item.Tag as KeyEntry;
                    if (existing != null &&
                        string.Equals(existing.Key, inputCanonical, StringComparison.OrdinalIgnoreCase))
                    {
                        _keyList.SelectedItems.Clear();
                        item.Selected = true;
                        item.EnsureVisible();
                        already = true;
                        break;
                    }
                }
                if (!already)
                {
                    string inputSlot = ProductCatalog.KeySlot(inputMatch.ProductId);
                    ListViewItem conflictItem = null;
                    KeyEntry conflictEntry = null;
                    foreach (ListViewItem item in _keyList.Items)
                    {
                        KeyEntry existing = item.Tag as KeyEntry;
                        if (existing != null && inputSlot != null &&
                            string.Equals(existing.Slot, inputSlot, StringComparison.OrdinalIgnoreCase))
                        {
                            conflictItem = item;
                            conflictEntry = existing;
                            break;
                        }
                    }
                    if (conflictEntry != null)
                    {
                        _keyList.SelectedItems.Clear();
                        conflictItem.Selected = true;
                        conflictItem.EnsureVisible();
                        DialogResult replace = MessageBox.Show(this,
                            "列表中已有同一个产品的密钥：\r\n" +
                            conflictEntry.Product + "\r\n" + conflictEntry.Key + "\r\n\r\n" +
                            "是否用输入框里的新密钥替换它？\r\n" +
                            "选「是」：用新密钥替换旧密钥并继续自动匹配。\r\n" +
                            "选「否」：保留旧密钥，取消本次自动匹配。",
                            "密钥冲突", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                        if (replace != DialogResult.Yes)
                        {
                            _keyInput.Focus();
                            return;
                        }
                        conflictEntry.Key = inputCanonical;
                        conflictEntry.Product = ProductLabel(inputMatch);
                        conflictEntry.Recognized = true;
                        conflictItem.Text = inputCanonical;
                        conflictItem.SubItems[1].Text = conflictEntry.Product;
                        conflictItem.ToolTipText = conflictEntry.Product;
                        _keyList.Invalidate();
                        keys.Clear();
                        foreach (ListViewItem item in _keyList.Items)
                        {
                            KeyEntry entry = item.Tag as KeyEntry;
                            if (entry != null)
                            {
                                keys.Add(entry.Key);
                            }
                        }
                    }
                    else
                    {
                        keys.Add(inputCanonical);
                    }
                }
            }

            if (keys.Count == 0)
            {
                MessageBox.Show(this, "请先在输入框粘贴产品密钥，或先在下方添加一个密钥。", "产品密钥",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _keyInput.Focus();
                return;
            }

            KeyMatchInfo suite = null;
            KeyMatchInfo visio = null;
            KeyMatchInfo project = null;
            List<KeyMatchInfo> singles = new List<KeyMatchInfo>();
            foreach (string key in keys)
            {
                KeyLookupResult match = QuickSetup.MatchKey(key);
                if (match.Status != KeyLookupStatus.Recognized || match.AccountBound)
                {
                    continue;
                }
                KeyMatchInfo info = BuildKeyInfo(key, match);
                if (info.Slot == "Visio")
                {
                    visio = info;
                }
                else if (info.Slot == "Project")
                {
                    project = info;
                }
                else if (info.IsSingle)
                {
                    singles.Add(info);
                }
                else
                {
                    suite = info;
                }
            }

            if (suite == null && visio == null && project == null && singles.Count == 0)
            {
                MessageBox.Show(this, "列表里没有可识别的产品密钥，无法自动匹配。", "自动匹配",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (suite != null)
            {
                string baseYear = ProductCatalog.AddonYear(suite.Match.ProductId);
                bool baseVolume = (suite.Match.ProductId ?? string.Empty)
                    .EndsWith("Volume", StringComparison.OrdinalIgnoreCase);
                if (!ValidateAddonKeys(visio, project, baseYear, baseVolume, "Office 套件"))
                {
                    return;
                }
                if (!ApplyProductMatch(suite.Match))
                {
                    return;
                }
                ApplyAddonChecks(visio, project);
            }
            else if (singles.Count > 0)
            {
                string baseYear = singles[0].Year;
                bool baseVolume = singles[0].Volume;
                if (!ValidateAddonKeys(visio, project, baseYear, baseVolume, "单个产品"))
                {
                    return;
                }
                if (!ApplySingleApps(singles))
                {
                    return;
                }
                ApplyAddonChecks(visio, project);
            }
            else if (visio != null)
            {
                if (!ValidateAddonKeys(null, project, visio.Year, visio.Volume, "Visio"))
                {
                    return;
                }
                if (!ApplyProductMatch(visio.Match))
                {
                    return;
                }
                ApplyAddonChecks(null, project);
            }
            else
            {
                if (!ApplyProductMatch(project.Match))
                {
                    return;
                }
            }

            _kmsEnabled.Checked = true;
            if (inputUsed)
            {
                if (AddKeyEntry(inputCanonical, false))
                {
                    _keyInput.Text = string.Empty;
                    UpdateKeyStatus();
                }
            }

            _tabs.SelectedTab = _installTab;
            BeginInvoke(new Action(delegate
            {
                ShowBalloonHint(_product, "已匹配产品",
                    "已根据密钥自动选择产品，确认无误后点击「开始安装」。");
            }));
        }

        private static string ProductLabel(KeyLookupResult match)
        {
            return match.Status == KeyLookupStatus.Recognized
                ? match.ProductName + "（" + (match.KeyType ?? "已识别") + "）"
                : "未识别产品（格式正确，但不在产品表中）";
        }

        private TextBox NewKeyBox(string value, string cue)
        {
            TextBox box = NewText(value);
            box.Width = 240;
            box.Font = Font;
            box.MaxLength = ProductKeyFormat.FormattedLength;
            box.Margin = new Padding(8, 3, 0, 3);
            box.HandleCreated += delegate
            {
                SendMessage(box.Handle, EmSetCueBanner, new IntPtr(1), cue);
            };
            box.TextChanged += delegate { ReformatKeyBox(box); };
            return box;
        }

        /// <summary>Uppercases, filters and inserts dashes while the user types.</summary>
        private void ReformatKeyBox(TextBox box)
        {
            if (_formattingKey || box == null)
            {
                return;
            }
            _formattingKey = true;
            try
            {
                int caret = box.SelectionStart;
                int newCaret;
                bool hadInvalid;
                bool hadOverflow;
                string formatted = ProductKeyFormat.Format(
                    box.Text, caret, out newCaret, out hadInvalid, out hadOverflow);
                if (formatted != box.Text)
                {
                    box.Text = formatted;
                    box.SelectionStart = Math.Min(newCaret, formatted.Length);
                }
                if (box == _keyInput)
                {
                    UpdateKeyStatus();
                }
            }
            finally
            {
                _formattingKey = false;
            }
        }

        private void UpdateKeyStatus()
        {
            if (_keyStatus == null)
            {
                return;
            }
            if (_redeemLink != null)
            {
                _redeemLink.Visible = false;
            }
            if (string.IsNullOrWhiteSpace(_keyInput.Text))
            {
                _keyStatus.ForeColor = Color.Gray;
                _keyStatus.Text = "MAK/GVLK 或零售密钥；Microsoft 365 订阅请登录账户。可添加多个密钥；默认不写入 INI，勾选后加密保存。";
                return;
            }

            KeyLookupResult match = QuickSetup.MatchKey(_keyInput.Text);
            if (match.Status == KeyLookupStatus.Recognized)
            {
                _keyStatus.ForeColor = Color.ForestGreen;
                _keyStatus.Text = match.AccountBound
                    ? "识别为：" + match.ProductName + "（绑定型密钥）。仍可继续安装；请到 setup.office.com 兑换并绑定账户，安装后登录激活。"
                    : "识别为：" + match.ProductName + "（" + match.KeyType + "）";
                if (_redeemLink != null)
                {
                    _redeemLink.Visible = match.AccountBound;
                }
            }
            else if (match.Status == KeyLookupStatus.WindowsKey)
            {
                _keyStatus.ForeColor = Color.DarkOrange;
                _keyStatus.Text = match.Message;
            }
            else
            {
                _keyStatus.ForeColor = Color.Firebrick;
                _keyStatus.Text = match.Message ?? "密钥格式不正确。";
            }
        }

        private sealed class KeyEntry
        {
            public string Key;
            public string Slot;
            public string Product;
            public bool Recognized;

            public override string ToString()
            {
                return Key;
            }
        }

        private void UpdateKeyControlsEnabled()
        {
            bool enabled = _kmsEnabled == null || _kmsEnabled.Checked;
            if (_keyInput != null) _keyInput.Enabled = enabled;
            if (_addKeyButton != null) _addKeyButton.Enabled = enabled;
            if (_keyList != null) _keyList.Enabled = enabled;
            if (_autoMatchButton != null) _autoMatchButton.Enabled = enabled;
            if (_removeKeyButton != null) _removeKeyButton.Enabled = enabled;
            if (_kmsHost != null) _kmsHost.Enabled = enabled;
            if (_kmsPort != null) _kmsPort.Enabled = enabled;
        }

        private void DrawKeyCell(DrawListViewSubItemEventArgs e)
        {
            KeyEntry entry = e.Item.Tag as KeyEntry;
            Color color = SystemColors.ControlText;
            if (e.ColumnIndex == 1 && entry != null)
            {
                color = entry.Recognized ? Color.FromArgb(0, 110, 60) : Color.DarkOrange;
            }
            if (e.Item.Selected)
            {
                using (SolidBrush background = new SolidBrush(SystemColors.Highlight))
                {
                    e.Graphics.FillRectangle(background, e.Bounds);
                }
                color = SystemColors.HighlightText;
            }
            else
            {
                e.DrawBackground();
            }
            TextRenderer.DrawText(
                e.Graphics, e.SubItem.Text, _keyList.Font, e.Bounds, color,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter |
                TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis);
        }

        private void LoadProductKeys()
        {
            foreach (string key in _source.ProductKeys)
            {
                AddKeyEntry(key, false);
            }
        }

        private bool AddKeyFromInput()
        {
            if (string.IsNullOrWhiteSpace(_keyInput.Text))
            {
                return false;
            }
            if (!AddKeyEntry(_keyInput.Text, true))
            {
                _keyInput.Focus();
                return false;
            }
            _keyInput.Text = string.Empty;
            UpdateKeyStatus();
            return true;
        }

        /// <summary>
        /// Adds a key to the labeled list. Recognized keys carry a product slot;
        /// two keys for the same slot are rejected in interactive mode.
        /// </summary>
        private bool AddKeyEntry(string text, bool interactive)
        {
            string canonical;
            string digits;
            string error = ProductKeyFormat.Validate(text, out canonical, out digits);
            if (error == null)
            {
                KeyLookupResult match = QuickSetup.MatchKey(canonical);
                if (match.Status == KeyLookupStatus.WindowsKey)
                {
                    error = match.Message;
                }
                else if (match.Status == KeyLookupStatus.InvalidFormat && match.Message != null)
                {
                    error = match.Message;
                }
                else if (match.AccountBound)
                {
                    error = "该密钥为绑定型（兑换）密钥，无需填写；安装后在 Office 登录 Microsoft 账户激活。";
                }
                else
                {
                    bool recognized = match.Status == KeyLookupStatus.Recognized;
                    string slot = recognized ? ProductCatalog.KeySlot(match.ProductId) : null;
                    string product = ProductLabel(match);
                    foreach (ListViewItem item in _keyList.Items)
                    {
                        KeyEntry existing = item.Tag as KeyEntry;
                        if (existing == null)
                        {
                            continue;
                        }
                        if (string.Equals(existing.Key, canonical, StringComparison.OrdinalIgnoreCase))
                        {
                            // Already present: select it and treat as success
                            // instead of adding another copy or showing an error.
                            _keyList.SelectedItems.Clear();
                            item.Selected = true;
                            item.EnsureVisible();
                            _keyList.Focus();
                            return true;
                        }
                        if (slot != null &&
                            string.Equals(existing.Slot, slot, StringComparison.OrdinalIgnoreCase))
                        {
                            error = "这个密钥和已添加的密钥标记为同一个产品（" + product +
                                    "），同一个产品只能保留一个密钥。\r\n请移除其中一个后再添加。";
                            break;
                        }
                    }
                    if (error == null)
                    {
                        KeyEntry entry = new KeyEntry
                        {
                            Key = canonical,
                            Slot = slot,
                            Product = product,
                            Recognized = recognized
                        };
                        ListViewItem item = new ListViewItem(entry.Key);
                        item.Tag = entry;
                        item.SubItems.Add(entry.Product);
                        item.ToolTipText = entry.Product;
                        _keyList.Items.Add(item);
                        return true;
                    }
                }
            }
            if (interactive)
            {
                MessageBox.Show(this, error, "产品密钥", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            return false;
        }

        private void RemoveSelectedKey()
        {
            if (_keyList.SelectedItems.Count > 0)
            {
                _keyList.Items.Remove(_keyList.SelectedItems[0]);
            }
        }

        /// <summary>Pulls a pending key from the input box, blocking malformed input.</summary>
        private bool ValidateProductKey()
        {
            if (!string.IsNullOrWhiteSpace(_keyInput.Text))
            {
                return AddKeyFromInput();
            }
            return true;
        }

        /// <summary>Checks exactly the given components and unchecks the rest.</summary>
        private void ForceComponents(string[] apps)
        {
            HashSet<string> install = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string app in apps)
            {
                install.Add(app);
            }
            for (int i = 0; i < _components.Items.Count; i++)
            {
                _components.SetItemChecked(i, install.Contains(_components.Items[i].ToString()));
            }
        }

        private bool ValidateComponents()
        {
            if (_components.Items.Count == 0)
            {
                return true;
            }
            if (AnyRealComponentChecked())
            {
                return true;
            }
            if ((_visioAvailable && _visio.Checked) || (_projectAvailable && _project.Checked))
            {
                return true;
            }
            string message = "至少选择一个组件。";
            foreach (object item in _components.Items)
            {
                if (IsOnlyAddonsOption(item))
                {
                    message = "至少选择一个组件，或勾选「只安装 Visio / Project」并在下方选择 Visio / Project。";
                    break;
                }
            }
            MessageBox.Show(this, message, "OfficeGO",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return false;
        }
    }
}
