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
        private void PromptForKey()
        {
            using (KeyForm form = new KeyForm())
            {
                if (form.ShowDialog(this) != DialogResult.OK)
                {
                    return;
                }
                ApplyKeyMatch(form.Match, form.ProductKey);
            }
        }

        private void ApplyKeyMatch(KeyLookupResult match, string key)
        {
            if (match == null)
            {
                return;
            }

            string type = ProductCatalog.TypeOf(match.ProductId);
            if (type == null)
            {
                MessageBox.Show(this, "无法确定该密钥对应的产品类型。", "OfficeGO",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (!PlatformCatalog.SupportsType(SelectedPlatform(), type))
            {
                MessageBox.Show(this,
                    "该密钥对应 " + match.ProductName + "，当前选择的 Windows 平台不支持该产品。",
                    "OfficeGO", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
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

            _kmsEnabled.Checked = true;
            _productKey.Text = key;
        }

        private TextBox NewKeyBox(string value, string cue)
        {
            TextBox box = NewText(value);
            box.Width = 240;
            box.Font = new Font("Consolas", 10.5F, FontStyle.Regular);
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
                if (box == _productKey)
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
            if (string.IsNullOrWhiteSpace(_productKey.Text))
            {
                _keyStatus.ForeColor = Color.Gray;
                _keyStatus.Text = "MAK/GVLK 或零售密钥；Microsoft 365 订阅请登录账户。默认不写入 INI，勾选后加密保存。";
                return;
            }

            KeyLookupResult match = QuickSetup.MatchKey(_productKey.Text);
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

        /// <summary>Blocks the OK path when any visible key box is malformed.</summary>
        private bool ValidateProductKey()
        {
            return ValidateKeyBox(_productKey, "产品密钥", true) &&
                   ValidateKeyBox(_visioKey, "Visio 密钥", _visioAvailable) &&
                   ValidateKeyBox(_projectKey, "Project 密钥", _projectAvailable);
        }

        private bool ValidateKeyBox(TextBox box, string label, bool available)
        {
            if (box == null || !available)
            {
                return true;
            }
            string text = box.Text;
            if (string.IsNullOrWhiteSpace(text))
            {
                return true;
            }
            string canonical;
            string digits;
            string error = ProductKeyFormat.Validate(text, out canonical, out digits);
            if (error == null)
            {
                KeyLookupResult match = QuickSetup.MatchKey(text);
                if (match.Status == KeyLookupStatus.WindowsKey)
                {
                    error = match.Message;
                }
                else if (match.Status == KeyLookupStatus.InvalidFormat && match.Message != null)
                {
                    error = match.Message;
                }
            }
            if (error == null)
            {
                return true;
            }
            MessageBox.Show(this, error, label, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            box.Focus();
            return false;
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
