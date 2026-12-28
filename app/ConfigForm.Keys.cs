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

        /// <summary>
        /// 自动匹配：优先用输入框里的密钥；输入框为空时，用列表中选中的密钥
        /// （未选中则优先 Office 套件密钥，便于套件+Visio+Project 多密钥场景）。
        /// </summary>
        private void AutoMatchKeyFromInput()
        {
            string text = _keyInput.Text;
            bool fromList = false;
            string sourceKey;
            if (!string.IsNullOrWhiteSpace(text))
            {
                sourceKey = text;
            }
            else
            {
                KeyEntry picked = PickListKeyForMatch();
                if (picked == null)
                {
                    MessageBox.Show(this, "请先在输入框粘贴产品密钥，或先在下方添加一个密钥。", "产品密钥",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    _keyInput.Focus();
                    return;
                }
                sourceKey = picked.Key;
                fromList = true;
            }

            string canonical;
            string digits;
            string error = ProductKeyFormat.Validate(sourceKey, out canonical, out digits);
            if (error != null)
            {
                MessageBox.Show(this, error, "产品密钥", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _keyInput.Focus();
                return;
            }

            KeyLookupResult match = QuickSetup.MatchKey(canonical);
            if (match.Status == KeyLookupStatus.InvalidFormat)
            {
                error = match.Message;
            }
            else if (match.Status == KeyLookupStatus.WindowsKey)
            {
                error = match.Message;
            }
            else if (match.Status == KeyLookupStatus.Unknown)
            {
                error = match.Message ?? "无法识别该密钥对应的版本。";
            }
            if (error != null)
            {
                MessageBox.Show(this, error, "产品密钥", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _keyInput.Focus();
                return;
            }

            bool recognized = match.Status == KeyLookupStatus.Recognized;
            string slot = recognized ? ProductCatalog.KeySlot(match.ProductId) : null;
            ListViewItem existingItem = null;
            KeyEntry existingEntry = null;
            foreach (ListViewItem item in _keyList.Items)
            {
                KeyEntry entry = item.Tag as KeyEntry;
                if (entry != null &&
                    string.Equals(entry.Key, canonical, StringComparison.OrdinalIgnoreCase))
                {
                    existingItem = item;
                    existingEntry = entry;
                    break;
                }
            }

            if (!fromList && existingEntry == null && slot != null)
            {
                foreach (ListViewItem item in _keyList.Items)
                {
                    KeyEntry existing = item.Tag as KeyEntry;
                    if (existing == null ||
                        !string.Equals(existing.Slot, slot, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }
                    _keyList.SelectedItems.Clear();
                    item.Selected = true;
                    item.EnsureVisible();
                    MessageBox.Show(this,
                        "已经存在同一个产品的密钥：\r\n" + existing.Product +
                        "\r\n\r\n同一个产品只能保留一个密钥，请先移除列表里的旧密钥再添加。",
                        "产品密钥", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    _keyInput.Focus();
                    return;
                }
            }

            if (!ApplyProductMatch(match))
            {
                return;
            }
            _kmsEnabled.Checked = true;

            if (existingItem != null)
            {
                _keyList.SelectedItems.Clear();
                existingItem.Selected = true;
                existingItem.EnsureVisible();
                if (!fromList)
                {
                    _keyInput.Text = string.Empty;
                    UpdateKeyStatus();
                }
            }
            else if (match.AccountBound)
            {
                _keyInput.Text = string.Empty;
                UpdateKeyStatus();
                MessageBox.Show(this,
                    "该密钥为绑定型（兑换）密钥，无需加入密钥列表；安装后请在 Office 中登录 Microsoft 账户激活。",
                    "产品密钥", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                if (!AddKeyEntry(canonical, true))
                {
                    return;
                }
                _keyInput.Text = string.Empty;
                UpdateKeyStatus();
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
