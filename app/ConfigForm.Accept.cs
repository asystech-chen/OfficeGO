using System;
using System.Collections;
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
        private void AcceptSaveOnly()
        {
            if (!ValidateComponents() || !ValidateProductKey())
            {
                return;
            }

            InstallConfig config = BuildConfig();
            RunPinVersion(config);
            if (!ConfirmPackageUsage(config))
            {
                return;
            }
            if (config.Warnings.Count > 0 && !ConfirmWarnings(config, true))
            {
                return;
            }

            Result = config;
            SaveOnly = true;
            SaveRequested = false;
            DialogResult = DialogResult.OK;
            Close();
        }

        private void Accept(bool save)
        {
            if (!ValidateComponents() || !ValidateProductKey())
            {
                return;
            }

            InstallConfig config = BuildConfig();
            RunPinVersion(config);
            if (!ConfirmPackageUsage(config))
            {
                return;
            }
            if (config.Warnings.Count > 0 && !ConfirmWarnings(config, false))
            {
                return;
            }

            Result = config;
            SaveRequested = save && SavePath != null;
            SaveOnly = false;
            DialogResult = DialogResult.OK;
            Close();
        }

        private bool ConfirmWarnings(InstallConfig config, bool saveOnly)
        {
            string message = string.Join("\r\n", config.Warnings.ToArray());
            DialogResult answer = MessageBox.Show(
                this,
                "配置仍有以下问题：\r\n\r\n" + message +
                "\r\n\r\n" + (saveOnly ? "仍要保存吗？" : "是否继续？"),
                "配置警告",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning);
            return answer == DialogResult.Yes;
        }

        private InstallConfig BuildConfig()
        {
            InstallConfig config = _source.Clone();

            config.Platform = SelectedPlatform();
            config.Product = CurrentProductId();
            config.Channel = ChoiceValue(_channel, "Current");
            config.Arch = ChoiceValue(_arch, "x64");
            config.ArchSpecified = true;
            config.Version = _version.Text.Trim();

            List<string> languages = new List<string>();
            LanguageEntry primary = _language.SelectedItem as LanguageEntry;
            if (primary != null)
            {
                languages.Add(primary.Code);
            }
            foreach (object item in _extraLanguages.CheckedItems)
            {
                LanguageEntry extra = item as LanguageEntry;
                if (extra != null &&
                    (primary == null || !string.Equals(extra.Code, primary.Code, StringComparison.OrdinalIgnoreCase)))
                {
                    languages.Add(extra.Code);
                }
            }
            config.Languages = languages;

            config.ExcludedApps = new List<string>();
            config.SingleApps = new List<string>();
            if (ProductCatalog.IsSingle(config.Product))
            {
                foreach (object item in _components.CheckedItems)
                {
                    if (!IsOnlyAddonsOption(item))
                    {
                        config.SingleApps.Add(item.ToString());
                    }
                }
            }
            else
            {
                foreach (object item in _components.Items)
                {
                    if (IsOnlyAddonsOption(item))
                    {
                        continue;
                    }
                    if (!_components.CheckedItems.Contains(item))
                    {
                        config.ExcludedApps.Add(item.ToString());
                    }
                }
            }

            config.InstallVisio = _visioAvailable && _visio.Checked;
            config.VisioEdition = ChoiceValue(_visioEdition, "Pro");
            config.InstallProject = _projectAvailable && _project.Checked;
            config.ProjectEdition = ChoiceValue(_projectEdition, "Pro");

            config.KmsEnabled = _kmsEnabled.Checked;
            config.KmsHost = _kmsHost.Text.Trim();
            config.KmsPort = (int)_kmsPort.Value;
            config.ActivationProductKey = _productKey.Text.Trim();
            config.VisioProductKey = config.InstallVisio ? _visioKey.Text.Trim() : string.Empty;
            config.ProjectProductKey = config.InstallProject ? _projectKey.Text.Trim() : string.Empty;
            config.SaveProductKey = _saveProductKey.Checked;
            if (QuickSetup.MatchKey(config.ActivationProductKey).AccountBound)
            {
                config.ActivationProductKey = string.Empty;
            }
            if (QuickSetup.MatchKey(config.VisioProductKey).AccountBound)
            {
                config.VisioProductKey = string.Empty;
            }
            if (QuickSetup.MatchKey(config.ProjectProductKey).AccountBound)
            {
                config.ProjectProductKey = string.Empty;
            }

            // 上面的套件组件一个都没勾时，若勾了 Visio / Project，就把它们作为
            // 独立产品安装（不附带主套件）。把其中一个提升为主产品，其余仍按
            // 附带项处理。
            bool noComponents = HasRealComponentItem() && !AnyRealComponentChecked();
            if (noComponents)
            {
                config.PromoteAddonsToStandalone();
            }

            config.DownloadMode = ChoiceValue(_downloadMode, "Auto");
            config.ShowOfficeUI = _showOfficeUi.Checked;
            config.CreateDesktopShortcuts = _desktopShortcuts.Checked;

            config.Normalize();
            return config;
        }

        private static void OpenSetupPage()
        {
            try
            {
                Process.Start(new ProcessStartInfo("https://setup.office.com") { UseShellExecute = true });
            }
            catch
            {
                MessageBox.Show("无法打开浏览器，请手动访问 https://setup.office.com",
                    "OfficeGO", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private static void AddRow(TableLayoutPanel table, ref int row, string label, Control control)
        {
            Label text = new Label();
            text.Text = label;
            text.AutoSize = true;
            text.Margin = new Padding(0, 8, 8, 0);
            table.Controls.Add(text, 0, row);

            control.Margin = new Padding(0, 4, 0, 4);
            table.Controls.Add(control, 1, row);
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.RowCount = row + 1;
            row++;
        }

        private static ComboBox NewCombo(bool editable)
        {
            ComboBox box = new ComboBox();
            box.DropDownStyle = editable ? ComboBoxStyle.DropDown : ComboBoxStyle.DropDownList;
            box.MinimumSize = new Size(300, 0);
            box.Width = 360;
            return box;
        }

        private static TextBox NewText(string value)
        {
            TextBox box = new TextBox();
            box.Text = value ?? string.Empty;
            box.MinimumSize = new Size(360, 0);
            box.Width = 520;
            return box;
        }

        private static void SelectChoice(ComboBox box, string value, string fallback)
        {
            foreach (object item in box.Items)
            {
                Choice choice = item as Choice;
                if (choice != null &&
                    string.Equals(choice.Value, value, StringComparison.OrdinalIgnoreCase))
                {
                    box.SelectedItem = choice;
                    return;
                }
            }

            foreach (object item in box.Items)
            {
                Choice choice = item as Choice;
                if (choice != null &&
                    string.Equals(choice.Value, fallback, StringComparison.OrdinalIgnoreCase))
                {
                    box.SelectedItem = choice;
                    return;
                }
            }

            if (box.Items.Count > 0)
            {
                box.SelectedIndex = 0;
            }
        }

        private static string ChoiceValue(ComboBox box, string fallback)
        {
            Choice choice = box.SelectedItem as Choice;
            return choice != null ? choice.Value : fallback;
        }

        /// <summary>ProductVersion can contain the git commit after '+'.</summary>
        private static string DisplayVersion()
        {
            string version = Application.ProductVersion ?? string.Empty;
            int plus = version.IndexOf('+');
            return plus >= 0 ? version.Substring(0, plus) : version;
        }

        private static void OpenUrl(string url)
        {
            try
            {
                ProcessStartInfo info = new ProcessStartInfo(url);
                info.UseShellExecute = true;
                Process.Start(info);
            }
            catch
            {
                // Ignore shell failures.
            }
        }

        private static string ChooseSavePath(string iniPath)
        {
            if (!string.IsNullOrEmpty(iniPath))
            {
                try
                {
                    string dir = Path.GetDirectoryName(iniPath);
                    if (!string.IsNullOrEmpty(dir) && Paths.IsWritableDirectory(dir))
                    {
                        return iniPath;
                    }
                }
                catch
                {
                    // Fall through.
                }
            }

            try
            {
                Directory.CreateDirectory(Paths.ProgramDataRoot);
            }
            catch
            {
                // The probe below decides.
            }

            string[] directories = new[] { Paths.ExeDirectory, Paths.CurrentDirectory, Paths.ProgramDataRoot };
            foreach (string dir in directories)
            {
                if (!string.IsNullOrEmpty(dir) && Paths.IsWritableDirectory(dir))
                {
                    return Path.Combine(dir, "officego.ini");
                }
            }
            return null;
        }

        /// <summary>Buttons grow with their text so no label is ever clipped.</summary>
        private static void MakeAutoSizeButton(Button button)
        {
            button.AutoSize = true;
            button.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            button.Padding = new Padding(14, 3, 14, 3);
            button.Margin = new Padding(6, 0, 0, 0);
        }

        /// <summary>
        /// Widest list column for the current font/DPI. ColumnWidth is a raw
        /// pixel value and is not touched by WinForms auto-scaling, so measure
        /// the text instead of hard-coding a width.
        /// </summary>
        private static int MeasureColumnWidth(Control owner, IEnumerable items, int minimum)
        {
            int width = minimum;
            foreach (object item in items)
            {
                string text = item == null ? null : item.ToString();
                if (string.IsNullOrEmpty(text))
                {
                    continue;
                }
                int measured = TextRenderer.MeasureText(text, owner.Font).Width +
                               owner.Font.Height * 2 + 8;
                if (measured > width)
                {
                    width = measured;
                }
            }
            return width;
        }
    }
}
