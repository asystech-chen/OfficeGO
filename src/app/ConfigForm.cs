using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using OfficeInstaller.Core;

namespace OfficeInstaller
{
    /// <summary>Configuration window shown when the INI is missing or invalid.</summary>
    public sealed class ConfigForm : Form
    {
        private sealed class Choice
        {
            public readonly string Text;
            public readonly string Value;

            public Choice(string text, string value)
            {
                Text = text;
                Value = value;
            }

            public override string ToString()
            {
                return Text;
            }
        }

        private const string CustomType = "自定义产品 ID…";

        private readonly InstallConfig _source;

        private readonly ComboBox _platform;
        private readonly ComboBox _channel;
        private readonly ComboBox _arch;
        private readonly ComboBox _type;
        private readonly ComboBox _product;
        private readonly ComboBox _language;
        private readonly CheckedListBox _extraLanguages;
        private readonly TextBox _version;
        private readonly CheckBox _autoVersion;
        private readonly CheckedListBox _components;
        private TableLayoutPanel _table;
        private int _componentsRow = -1;
        private int _visioRow = -1;
        private int _projectRow = -1;
        private readonly CheckBox _visio;
        private readonly ComboBox _visioEdition;
        private readonly CheckBox _project;
        private readonly ComboBox _projectEdition;
        private readonly ComboBox _downloadMode;
        private readonly CheckBox _showOfficeUi;
        private readonly CheckBox _desktopShortcuts;
        private readonly CheckBox _kmsEnabled;
        private readonly TextBox _kmsHost;
        private readonly NumericUpDown _kmsPort;
        private readonly TextBox _productKey;
        private readonly CheckBox _showKey;
        private readonly CheckBox _saveKey;
        private readonly Button _saveButton;

        private static readonly string[] AllComponents =
        {
            "Word", "Excel", "PowerPoint", "Outlook", "Access", "Publisher",
            "OneNote", "OneDrive", "Teams", "Lync", "Groove"
        };

        private bool _filtering;
        private bool _settingVersion;
        private bool _updatingLanguages;
        private string _lastPrimaryLanguage;
        private List<ProductEntry> _typeProducts = new List<ProductEntry>();
        private string _versionAutoValue = string.Empty;
        private string _versionStash = string.Empty;
        private bool _versionEdited;
        private bool _versionFromIni;
        private bool _visioAvailable;
        private bool _projectAvailable;

        public InstallConfig Result { get; private set; }
        public bool SaveRequested { get; private set; }
        public bool SaveOnly { get; private set; }
        public string SavePath { get; private set; }

        public ConfigForm(InstallConfig source, string iniPath)
        {
            AutoScaleDimensions = new SizeF(96F, 96F);
            AutoScaleMode = AutoScaleMode.Dpi;
            _source = source.Clone();
            SavePath = ChooseSavePath(iniPath);

            Text = "Office 安装器 v" + Application.ProductVersion + " - 配置";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterScreen;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = true;
            ClientSize = new Size(760, 760);
            AutoScroll = false;
            Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular);

            TableLayoutPanel table = new TableLayoutPanel();
            _table = table;
            // Undocked + AutoSize inside a scrolling panel: rows that appear
            // later (Visio/Project) grow the panel instead of being clipped.
            table.Dock = DockStyle.None;
            table.Location = new Point(0, 0);
            table.AutoSize = true;
            table.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            table.ColumnCount = 2;
            table.Padding = new Padding(14, 12, 14, 8);
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 180));
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

            int row = 0;

            if (source.Warnings.Count > 0)
            {
                Label warning = new Label();
                warning.Text = "原配置存在问题，已回退为安全值：\r\n" +
                               string.Join("\r\n", source.Warnings.ToArray());
                warning.ForeColor = Color.Firebrick;
                warning.AutoSize = true;
                warning.MaximumSize = new Size(700, 0);
                table.Controls.Add(warning, 0, row);
                table.SetColumnSpan(warning, 2);
                table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                table.RowCount = row + 1;
                row++;
            }

            // 1. Target Windows generation. This decides which product types
            //    and which builds are available.
            _platform = NewCombo(false);
            _platform.Items.AddRange(new object[]
            {
                new Choice("Windows 10 / 11", PlatformCatalog.PlatformWin10Or11),
                new Choice("Windows 7", PlatformCatalog.PlatformWin7)
            });
            SelectChoice(_platform, source.Platform, PlatformCatalog.DetectedPlatformName());
            AddRow(table, ref row, "Windows 平台", _platform);

            // 2. Architecture stays an explicit choice; default follows the
            //    current machine unless the INI fixed it.
            _arch = NewCombo(false);
            FillArchItems(source.Arch);
            AddRow(table, ref row, "架构", _arch);

            // 3. Product type (Microsoft 365 / Office years / Mondo).
            _type = NewCombo(false);
            AddRow(table, ref row, "产品类型", _type);

            // 4. Concrete product, filtered by the selected type.
            _product = NewCombo(true);
            _product.Width = 520;
            _product.MaxDropDownItems = 20;
            _product.DropDownHeight = 360;
            _product.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
            _product.AutoCompleteSource = AutoCompleteSource.ListItems;
            _product.TextUpdate += delegate
            {
                if (!_filtering)
                {
                    FilterProducts(_product.Text);
                }
            };
            _product.DropDown += delegate
            {
                if (string.IsNullOrWhiteSpace(_product.Text))
                {
                    ResetProducts();
                }
            };
            AddRow(table, ref row, "产品", _product);

            _channel = NewCombo(false);
            FillChannelItems(source.ChannelCanonical);
            AddRow(table, ref row, "更新通道", _channel);

            _language = NewCombo(false);
            _language.Width = 360;
            _language.Items.AddRange(LanguageCatalog.All.ToArray());
            LanguageEntry primaryLanguage = LanguageCatalog.Find(source.Languages[0]);
            if (primaryLanguage == null)
            {
                primaryLanguage = new LanguageEntry(source.Languages[0], source.Languages[0]);
                _language.Items.Add(primaryLanguage);
            }
            _language.SelectedItem = primaryLanguage;
            AddRow(table, ref row, "显示语言", _language);

            _extraLanguages = new CheckedListBox();
            _extraLanguages.CheckOnClick = true;
            _extraLanguages.MultiColumn = true;
            _extraLanguages.ColumnWidth = 220;
            _extraLanguages.IntegralHeight = false;
            _extraLanguages.Width = 520;
            _extraLanguages.Height = 100;
            foreach (LanguageEntry entry in LanguageCatalog.All)
            {
                bool selected = false;
                for (int i = 1; i < source.Languages.Count; i++)
                {
                    if (string.Equals(source.Languages[i], entry.Code, StringComparison.OrdinalIgnoreCase))
                    {
                        selected = true;
                        break;
                    }
                }
                _extraLanguages.Items.Add(entry, selected);
            }
            _extraLanguages.ItemCheck += delegate(object sender, ItemCheckEventArgs e)
            {
                if (_updatingLanguages)
                {
                    return;
                }
                LanguageEntry primary = _language.SelectedItem as LanguageEntry;
                LanguageEntry item = _extraLanguages.Items[e.Index] as LanguageEntry;
                if (primary != null && item != null &&
                    string.Equals(primary.Code, item.Code, StringComparison.OrdinalIgnoreCase) &&
                    e.NewValue != CheckState.Checked)
                {
                    // The display language always installs its proofing tools and
                    // cannot be removed from the additional list.
                    e.NewValue = CheckState.Checked;
                }
            };
            _language.SelectedIndexChanged += delegate { SyncExtraLanguageLock(); };
            SyncExtraLanguageLock();
            LanguageEntry initialPrimary = _language.SelectedItem as LanguageEntry;
            _lastPrimaryLanguage = initialPrimary == null ? null : initialPrimary.Code;
            AddRow(table, ref row, "附加语言（仅文本工具；显示语言固定包含）", _extraLanguages);

            _version = NewText(source.Version);
            _version.Width = 220;
            _versionFromIni = !string.IsNullOrWhiteSpace(source.Version);

            _autoVersion = new CheckBox();
            _autoVersion.Text = "自动使用最新版本（不固定）";
            _autoVersion.AutoSize = true;
            _autoVersion.CheckedChanged += delegate
            {
                _settingVersion = true;
                try
                {
                    if (_autoVersion.Checked)
                    {
                        _versionStash = _version.Text;
                        _version.Text = string.Empty;
                        _version.Enabled = false;
                    }
                    else
                    {
                        _version.Enabled = true;
                        _version.Text = _versionStash;
                    }
                }
                finally
                {
                    _settingVersion = false;
                }

                if (!_autoVersion.Checked && string.IsNullOrWhiteSpace(_version.Text))
                {
                    UpdateVersionDefault(true);
                }
            };

            FlowLayoutPanel versionPanel = new FlowLayoutPanel();
            versionPanel.AutoSize = true;
            versionPanel.Controls.Add(_version);
            versionPanel.Controls.Add(_autoVersion);
            AddRow(table, ref row, "固定版本", versionPanel);

            _components = new CheckedListBox();
            _components.CheckOnClick = true;
            _components.MultiColumn = true;
            _components.ColumnWidth = 130;
            _components.IntegralHeight = false;
            _components.Width = 520;
            _components.Height = 100;
            _componentsRow = row;
            AddRow(table, ref row, "组件（勾选=安装）", _components);

            _visio = new CheckBox();
            _visio.Text = "同时安装 Visio";
            _visio.Checked = source.InstallVisio;
            _visio.AutoSize = true;

            _visioEdition = NewCombo(false);
            _visioEdition.Items.AddRange(new object[]
            {
                new Choice("专业版 (Pro)", "Pro"),
                new Choice("标准版 (Std)", "Std")
            });
            _visioEdition.Width = 150;
            _visioEdition.Enabled = source.InstallVisio;
            SelectChoice(_visioEdition, source.VisioEdition, "Pro");

            FlowLayoutPanel visioPanel = new FlowLayoutPanel();
            visioPanel.AutoSize = true;
            visioPanel.Controls.Add(_visio);
            visioPanel.Controls.Add(_visioEdition);
            _visio.CheckedChanged += delegate { _visioEdition.Enabled = _visio.Checked; };
            _visioRow = row;
            AddRow(table, ref row, "Visio", visioPanel);

            _project = new CheckBox();
            _project.Text = "同时安装 Project";
            _project.Checked = source.InstallProject;
            _project.AutoSize = true;

            _projectEdition = NewCombo(false);
            _projectEdition.Items.AddRange(new object[]
            {
                new Choice("专业版 (Pro)", "Pro"),
                new Choice("标准版 (Std)", "Std")
            });
            _projectEdition.Width = 150;
            _projectEdition.Enabled = source.InstallProject;
            SelectChoice(_projectEdition, source.ProjectEdition, "Pro");

            FlowLayoutPanel projectPanel = new FlowLayoutPanel();
            projectPanel.AutoSize = true;
            projectPanel.Controls.Add(_project);
            projectPanel.Controls.Add(_projectEdition);
            _project.CheckedChanged += delegate { _projectEdition.Enabled = _project.Checked; };
            _projectRow = row;
            AddRow(table, ref row, "Project", projectPanel);

            _downloadMode = NewCombo(false);
            _downloadMode.Items.AddRange(new object[]
            {
                new Choice("自动（离线优先）", "Auto"),
                new Choice("先下载后安装（完整包）", "DownloadThenInstall"),
                new Choice("仅下载，不安装", "DownloadOnly")
            });
            SelectChoice(_downloadMode, source.DownloadMode, "Auto");
            AddRow(table, ref row, "下载模式", _downloadMode);

            _showOfficeUi = new CheckBox();
            _showOfficeUi.Text = "显示 Office 自带的安装进度";
            _showOfficeUi.Checked = source.ShowOfficeUI;
            _showOfficeUi.AutoSize = true;
            AddRow(table, ref row, "安装界面", _showOfficeUi);

            _desktopShortcuts = new CheckBox();
            _desktopShortcuts.Text = "安装完成后创建桌面快捷方式";
            _desktopShortcuts.Checked = source.CreateDesktopShortcuts;
            _desktopShortcuts.AutoSize = true;
            AddRow(table, ref row, "快捷方式", _desktopShortcuts);

            _kmsEnabled = new CheckBox();
            _kmsEnabled.Text = "安装后尝试激活";
            _kmsEnabled.Checked = source.KmsEnabled;
            _kmsEnabled.AutoSize = true;

            _kmsHost = NewText(source.KmsHost);
            _kmsHost.Width = 240;
            _kmsHost.Enabled = source.KmsEnabled;

            _kmsPort = new NumericUpDown();
            _kmsPort.Minimum = 1;
            _kmsPort.Maximum = 65535;
            _kmsPort.Value = source.KmsPort;
            _kmsPort.Width = 80;
            _kmsPort.Enabled = source.KmsEnabled;

            FlowLayoutPanel kmsPanel = new FlowLayoutPanel();
            kmsPanel.AutoSize = true;
            kmsPanel.Controls.Add(_kmsEnabled);
            Label hostLabel = new Label();
            hostLabel.Text = "KMS 主机（仅批量版）";
            hostLabel.AutoSize = true;
            hostLabel.Margin = new Padding(10, 6, 4, 0);
            kmsPanel.Controls.Add(hostLabel);
            kmsPanel.Controls.Add(_kmsHost);
            Label portLabel = new Label();
            portLabel.Text = "端口";
            portLabel.AutoSize = true;
            portLabel.Margin = new Padding(8, 6, 4, 0);
            kmsPanel.Controls.Add(portLabel);
            kmsPanel.Controls.Add(_kmsPort);
            _kmsEnabled.CheckedChanged += delegate
            {
                _kmsHost.Enabled = _kmsEnabled.Checked;
                _kmsPort.Enabled = _kmsEnabled.Checked;
            };
            AddRow(table, ref row, "激活", kmsPanel);

            _productKey = NewText(source.ActivationProductKey);
            _productKey.Width = 320;
            _productKey.PasswordChar = '●';
            _productKey.Enabled = source.KmsEnabled;

            _showKey = new CheckBox();
            _showKey.Text = "显示";
            _showKey.AutoSize = true;
            _showKey.CheckedChanged += delegate
            {
                _productKey.PasswordChar = _showKey.Checked ? '\0' : '●';
            };

            FlowLayoutPanel keyPanel = new FlowLayoutPanel();
            keyPanel.AutoSize = true;
            keyPanel.Controls.Add(_productKey);
            keyPanel.Controls.Add(_showKey);
            AddRow(table, ref row, "产品密钥（可选）", keyPanel);

            _saveKey = new CheckBox();
            _saveKey.Text = "保存到 INI（明文）";
            _saveKey.AutoSize = true;
            _saveKey.Checked = source.SaveProductKey;
            _saveKey.Enabled = source.KmsEnabled;

            FlowLayoutPanel keyOptions = new FlowLayoutPanel();
            keyOptions.AutoSize = true;
            keyOptions.Controls.Add(_saveKey);
            Label keyHint = new Label();
            keyHint.Text = "MAK/GVLK 或零售密钥；Microsoft 365 订阅请登录账户";
            keyHint.AutoSize = true;
            keyHint.ForeColor = Color.Gray;
            keyHint.Margin = new Padding(12, 6, 0, 0);
            keyOptions.Controls.Add(keyHint);
            AddRow(table, ref row, "密钥选项", keyOptions);

            Panel scroll = new Panel();
            scroll.Dock = DockStyle.Fill;
            scroll.AutoScroll = true;
            scroll.Controls.Add(table);
            Controls.Add(scroll);

            FlowLayoutPanel buttons = new FlowLayoutPanel();
            buttons.Dock = DockStyle.Bottom;
            buttons.FlowDirection = FlowDirection.RightToLeft;
            buttons.Height = 48;
            buttons.Padding = new Padding(10, 8, 10, 8);

            Button cancel = new Button();
            cancel.Text = "取消";
            cancel.Width = 90;
            cancel.Height = 28;
            cancel.Click += delegate { DialogResult = DialogResult.Cancel; Close(); };

            Button once = new Button();
            once.Text = "开始但不保存";
            once.Width = 120;
            once.Height = 28;
            once.Click += delegate { Accept(false); };

            Button saveOnly = new Button();
            saveOnly.Text = "仅保存";
            saveOnly.Width = 90;
            saveOnly.Height = 28;
            saveOnly.Enabled = SavePath != null;
            saveOnly.Click += delegate { AcceptSaveOnly(); };

            _saveButton = new Button();
            _saveButton.Text = "保存并开始";
            _saveButton.Width = 110;
            _saveButton.Height = 28;
            _saveButton.Enabled = SavePath != null;
            _saveButton.Click += delegate { Accept(true); };

            buttons.Controls.Add(cancel);
            buttons.Controls.Add(saveOnly);
            buttons.Controls.Add(once);
            buttons.Controls.Add(_saveButton);

            LinkLabel author = new LinkLabel();
            author.Text = "© 2026 ASYS科技  |  B站主页";
            author.AutoSize = true;
            author.Margin = new Padding(12, 10, 0, 0);
            author.LinkClicked += delegate { OpenUrl("https://space.bilibili.com/1052798387"); };
            buttons.Controls.Add(author);

            Controls.Add(buttons);

            InitializeProductSelection();
            WireSelectionEvents();

            _version.TextChanged += delegate
            {
                if (!_filtering && !_settingVersion)
                {
                    _versionEdited = true;
                }
            };

            if (SavePath == null)
            {
                _saveButton.Text = "无法保存";
                once.Text = "开始安装";
            }

            try
            {
                this.Icon = System.Drawing.Icon.ExtractAssociatedIcon(Application.ExecutablePath);
            }
            catch
            {
                // Keep the default icon.
            }

            AcceptButton = _saveButton.Enabled ? _saveButton : once;
            CancelButton = cancel;
        }

        private void FillChannelItems(string preferred)
        {
            // Only the Current channel publishes a Windows 7 build; the
            // perpetual channels would resolve to an incompatible build.
            _channel.Items.Clear();
            _channel.Items.Add(new Choice("当前通道（推荐）", "Current"));
            if (SelectedPlatform() != PlatformCatalog.PlatformWin7)
            {
                _channel.Items.Add(new Choice("企业月度通道", "MonthlyEnterprise"));
                _channel.Items.Add(new Choice("半年企业版通道", "SemiAnnual"));
                _channel.Items.Add(new Choice("半年预览通道", "SemiAnnualPreview"));
                _channel.Items.Add(new Choice("月度预览通道", "MonthlyPreview"));
                _channel.Items.Add(new Choice("Beta 预览通道", "Beta"));
                _channel.Items.Add(new Choice("LTSC 2024 批量通道", "PerpetualVL2024"));
                _channel.Items.Add(new Choice("LTSC 2021 批量通道", "PerpetualVL2021"));
                _channel.Items.Add(new Choice("LTSC 2019 批量通道", "PerpetualVL2019"));
            }
            SelectChoice(_channel, preferred, "Current");
        }

        private void RebuildChannelItems()
        {
            _filtering = true;
            try
            {
                FillChannelItems(ChoiceValue(_channel, "Current"));
            }
            finally
            {
                _filtering = false;
            }
        }

        /// <summary>
        /// Keeps the display language checked in the additional-language list.
        /// Other languages stay fully user-controlled.
        /// </summary>
        private void SyncExtraLanguageLock()
        {
            LanguageEntry primary = _language.SelectedItem as LanguageEntry;
            if (primary == null)
            {
                return;
            }

            _updatingLanguages = true;
            try
            {
                for (int i = 0; i < _extraLanguages.Items.Count; i++)
                {
                    LanguageEntry entry = _extraLanguages.Items[i] as LanguageEntry;
                    if (entry == null)
                    {
                        continue;
                    }
                    if (string.Equals(entry.Code, primary.Code, StringComparison.OrdinalIgnoreCase))
                    {
                        _extraLanguages.SetItemChecked(i, true);
                    }
                    else if (_lastPrimaryLanguage != null &&
                             string.Equals(entry.Code, _lastPrimaryLanguage, StringComparison.OrdinalIgnoreCase))
                    {
                        // The previous display language becomes an ordinary extra.
                        _extraLanguages.SetItemChecked(i, false);
                    }
                }
            }
            finally
            {
                _updatingLanguages = false;
            }

            _lastPrimaryLanguage = primary.Code;
        }

        private void FillArchItems(string preferred)
        {
            string current = preferred;
            if (string.IsNullOrWhiteSpace(current))
            {
                current = PlatformCatalog.DetectArch();
            }

            _arch.Items.Clear();
            _arch.Items.Add(new Choice("x64（64 位）", "x64"));
            _arch.Items.Add(new Choice("x86（32 位）", "x86"));
            if (SelectedPlatform() != PlatformCatalog.PlatformWin7)
            {
                _arch.Items.Add(new Choice("arm64（模拟运行 x64）", "arm64"));
            }
            _arch.Items.Add(new Choice("x86 + x64（通用包）", "both"));
            SelectChoice(_arch, current, PlatformCatalog.DetectArch());
        }

        private void FillTypeItems(string preferred)
        {
            string[] types = PlatformCatalog.AvailableTypes(SelectedPlatform());
            string target = preferred;

            if (string.IsNullOrEmpty(target) || string.Equals(target, CustomType, StringComparison.Ordinal))
            {
                target = CustomType;
            }
            else if (!Contains(types, target))
            {
                // The product exists, but this platform does not support its type.
                target = CustomType;
            }

            _type.Items.Clear();
            foreach (string type in types)
            {
                _type.Items.Add(type);
            }
            _type.Items.Add(CustomType);
            _type.SelectedItem = target;
        }

        private void RebuildArchItems()
        {
            _filtering = true;
            try
            {
                string current = ChoiceValue(_arch, PlatformCatalog.DetectArch());
                FillArchItems(current);
            }
            finally
            {
                _filtering = false;
            }
        }

        private void RebuildTypeItems()
        {
            _filtering = true;
            try
            {
                string current = SelectedType();
                string preferred = current;
                if (string.Equals(current, CustomType, StringComparison.Ordinal))
                {
                    preferred = CustomType;
                }
                else if (!PlatformCatalog.SupportsType(SelectedPlatform(), current))
                {
                    preferred = ProductCatalog.TypeOf(CurrentProductId());
                }
                FillTypeItems(preferred);
            }
            finally
            {
                _filtering = false;
            }
        }

        private void InitializeProductSelection()
        {
            _filtering = true;
            try
            {
                SelectChoice(_platform, _source.Platform, PlatformCatalog.DetectedPlatformName());
                FillArchItems(_source.Arch);
                FillTypeItems(ProductCatalog.TypeOf(_source.Product) ?? CustomType);
                RebuildProductItems(_source.Product);
            }
            finally
            {
                _filtering = false;
            }

            // Correct channels that came from the old type-based logic, but keep
            // deliberate choices such as Beta/SemiAnnual for Microsoft 365.
            string aligned = AlignChannel(ChoiceValue(_channel, "Current"), CurrentProductId());
            SelectChoice(_channel, aligned, "Current");

            RebuildComponents(_source.ExcludedApps);
            UpdateAddonRows();
            UpdateVersionDefault(false);
        }

        private static string AlignChannel(string current, string productId)
        {
            string recommended = ProductCatalog.RecommendedChannel(productId);
            bool currentPerpetual = !string.IsNullOrEmpty(current) &&
                current.StartsWith("PerpetualVL", StringComparison.OrdinalIgnoreCase);
            bool recommendedPerpetual = recommended.StartsWith("PerpetualVL", StringComparison.OrdinalIgnoreCase);
            if (currentPerpetual || recommendedPerpetual)
            {
                return recommended;
            }
            return current;
        }

        private void WireSelectionEvents()
        {
            _platform.SelectedIndexChanged += delegate
            {
                if (_filtering)
                {
                    return;
                }
                RebuildArchItems();
                RebuildChannelItems();
                RebuildTypeItems();
                RebuildProductItems(CurrentProductId());
                ApplyRecommendedChannel();
                RebuildComponents(_source.ExcludedApps);
                UpdateAddonRows();
                // Switching platform is an explicit intent change: even a version
                // loaded from the INI is replaced with a build for that platform.
                UpdateVersionDefault(true);
            };

            _type.SelectedIndexChanged += delegate
            {
                if (_filtering)
                {
                    return;
                }
                RebuildProductItems(string.Empty);
                ApplyRecommendedChannel();
                RebuildComponents(_source.ExcludedApps);
                UpdateAddonRows();
                // Changing the type also changes the channel, so a version
                // pinned for the old channel no longer applies.
                UpdateVersionDefault(true);
            };

            _product.SelectedIndexChanged += delegate
            {
                if (_filtering)
                {
                    return;
                }
                ApplyRecommendedChannel();
                RebuildComponents(_source.ExcludedApps);
                UpdateAddonRows();
                UpdateVersionDefault(true);
            };

            _product.Validated += delegate
            {
                if (!_filtering)
                {
                    RebuildComponents(_source.ExcludedApps);
                    UpdateAddonRows();
                }
            };

            _channel.SelectedIndexChanged += delegate
            {
                if (!_filtering)
                {
                    UpdateVersionDefault(true);
                }
            };

            _arch.SelectedIndexChanged += delegate
            {
                if (!_filtering)
                {
                    UpdateVersionDefault();
                }
            };
        }

        private string SelectedPlatform()
        {
            return PlatformCatalog.NormalizePlatform(ChoiceValue(_platform, PlatformCatalog.DetectedPlatformName()));
        }

        private string SelectedType()
        {
            string type = _type.SelectedItem as string;
            return string.IsNullOrEmpty(type) ? CustomType : type;
        }

        private string CurrentProductId()
        {
            ProductEntry entry = _product.SelectedItem as ProductEntry;
            if (entry != null)
            {
                return entry.Id;
            }
            return ProductCatalog.ParseId(_product.Text);
        }

        private void RebuildProductItems(string preferredId)
        {
            string type = SelectedType();
            if (string.Equals(type, CustomType, StringComparison.Ordinal))
            {
                _typeProducts = new List<ProductEntry>();
                ResetProducts();
                _product.Text = preferredId ?? string.Empty;
                return;
            }

            _typeProducts = ProductCatalog.ByType(type);
            ResetProducts();

            ProductEntry match = FindIn(_typeProducts, preferredId);
            if (match != null)
            {
                _product.SelectedItem = match;
            }
            else if (_typeProducts.Count > 0)
            {
                _product.SelectedItem = _typeProducts[0];
            }
        }

        private static ProductEntry FindIn(List<ProductEntry> entries, string id)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                return null;
            }
            foreach (ProductEntry entry in entries)
            {
                if (string.Equals(entry.Id, id.Trim(), StringComparison.OrdinalIgnoreCase))
                {
                    return entry;
                }
            }
            return null;
        }

        private static bool Contains(string[] values, string value)
        {
            foreach (string item in values)
            {
                if (string.Equals(item, value, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
            return false;
        }

        /// <summary>
        /// Retail and Microsoft 365 SKUs are delivered on Current; only volume
        /// (LTSC) SKUs use the matching perpetual channel.
        /// </summary>
        private void ApplyRecommendedChannel()
        {
            string productId = CurrentProductId();
            if (string.IsNullOrWhiteSpace(productId))
            {
                return;
            }
            SelectChoice(_channel, ProductCatalog.RecommendedChannel(productId),
                ChoiceValue(_channel, "Current"));
        }

        private void UpdateAddonRows()
        {
            string type = SelectedType();
            string productId = CurrentProductId();

            bool microsoft365 = string.Equals(type, ProductCatalog.TypeMicrosoft365, StringComparison.OrdinalIgnoreCase);
            bool mondo = string.Equals(type, ProductCatalog.TypeMondo, StringComparison.OrdinalIgnoreCase);
            bool available = !microsoft365 && !mondo;

            bool visio = available && !StartsWith(productId, "visio");
            bool project = available && !StartsWith(productId, "project");

            _visioAvailable = visio;
            _projectAvailable = project;
            SetRowVisible(_visioRow, visio);
            SetRowVisible(_projectRow, project);

            if (!visio)
            {
                _visio.Checked = false;
            }
            if (!project)
            {
                _project.Checked = false;
            }

            string year = ProductCatalog.AddonYear(productId) ?? "2016";
            _visio.Text = "同时安装 Visio " + year;
            _project.Text = "同时安装 Project " + year;

            ScheduleFitWindow();
        }

        private void ScheduleFitWindow()
        {
            if (!IsHandleCreated)
            {
                FitWindow();
                return;
            }
            BeginInvoke(new Action(FitWindow));
        }

        /// <summary>Grows the dialog to fit its rows, capped by the screen.</summary>
        private void FitWindow()
        {
            if (_table == null || _table.IsDisposed)
            {
                return;
            }

            int width = ClientSize.Width;
            int content = _table.GetPreferredSize(new Size(width, 0)).Height;
            int desired = content + 52;
            int max;
            try
            {
                max = Screen.FromControl(this).WorkingArea.Height - 60;
            }
            catch
            {
                max = 900;
            }
            int height = Math.Max(320, Math.Min(desired, max));

            if (ClientSize.Height != height)
            {
                ClientSize = new Size(width, height);
            }
        }

        private static bool StartsWith(string value, string prefix)
        {
            return !string.IsNullOrEmpty(value) &&
                   value.StartsWith(prefix, StringComparison.OrdinalIgnoreCase);
        }

        private void UpdateVersionDefault(bool ignoreIni = false)
        {
            if (_autoVersion.Checked)
            {
                return;
            }
            if (_versionEdited || (_versionFromIni && !ignoreIni))
            {
                return;
            }

            string value = DefaultVersion();
            _versionAutoValue = value;
            _versionFromIni = false;
            _settingVersion = true;
            try
            {
                _version.Text = value;
            }
            finally
            {
                _settingVersion = false;
            }
        }

        private string DefaultVersion()
        {
            if (SelectedPlatform() == PlatformCatalog.PlatformWin7)
            {
                return PlatformCatalog.Win7FrozenBuild;
            }

            string canonical;
            string ffn;
            C2RConstants.ResolveChannel(ChoiceValue(_channel, "Current"), out canonical, out ffn);
            return PlatformCatalog.KnownLatestBuild(ffn);
        }

        /// <summary>
        /// Pins the build that the saved INI should use. Without this the
        /// installer resolves the newest online build later and may download
        /// the source package again.
        /// </summary>
        private void RunPinVersion(InstallConfig config)
        {
            Cursor previous = Cursor;
            Cursor = Cursors.WaitCursor;
            try
            {
                PinVersion(config);
            }
            finally
            {
                Cursor = previous;
            }
        }

        private void PinVersion(InstallConfig config)
        {
            if (_autoVersion.Checked)
            {
                config.Version = string.Empty;
                return;
            }

            string explicitVersion = (_versionEdited || _versionFromIni)
                ? _version.Text.Trim()
                : string.Empty;

            string warning;
            config.Version = VersionPinning.Resolve(
                config.Platform,
                config.ChannelFfn,
                false,
                explicitVersion,
                delegate(string ffn)
                {
                    return C2RVersion.GetLatestBuild(ffn, Logger.Disabled(), 15);
                },
                out warning);

            if (!string.IsNullOrEmpty(warning))
            {
                config.Warnings.Add(warning);
            }
        }

        private void RebuildComponents(List<string> excluded)
        {
            ProductEntry entry = CurrentProduct();
            // Custom / unknown product IDs keep the full component list.
            string[] apps = entry == null ? AllComponents : entry.Apps;

            if (apps == null || apps.Length == 0)
            {
                _components.Items.Clear();
                SetComponentRowVisible(false);
                return;
            }

            SetComponentRowVisible(true);

            HashSet<string> known = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (object item in _components.Items)
            {
                known.Add(item.ToString());
            }
            HashSet<string> checkedNow = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (object item in _components.CheckedItems)
            {
                checkedNow.Add(item.ToString());
            }

            _components.BeginUpdate();
            try
            {
                _components.Items.Clear();
                foreach (string app in apps)
                {
                    bool isChecked;
                    if (known.Contains(app))
                    {
                        // Keep what the user already chose for shared components.
                        isChecked = checkedNow.Contains(app);
                    }
                    else
                    {
                        isChecked = !ContainsApp(excluded, app);
                    }
                    _components.Items.Add(app, isChecked);
                }
            }
            finally
            {
                _components.EndUpdate();
            }

            bool locked = entry != null && entry.LockApps;
            if (locked)
            {
                // A standalone product must always install its own app.
                for (int i = 0; i < _components.Items.Count; i++)
                {
                    _components.SetItemChecked(i, true);
                }
            }
            _components.Enabled = !locked;
        }

        private ProductEntry CurrentProduct()
        {
            ProductEntry entry = _product.SelectedItem as ProductEntry;
            if (entry != null)
            {
                return entry;
            }
            return ProductCatalog.Find(ProductCatalog.ParseId(_product.Text));
        }

        private static bool ContainsApp(List<string> apps, string app)
        {
            if (apps == null)
            {
                return false;
            }
            foreach (string value in apps)
            {
                if (string.Equals(value, app, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
            return false;
        }

        private void SetComponentRowVisible(bool visible)
        {
            SetRowVisible(_componentsRow, visible);
        }

        private void SetRowVisible(int row, bool visible)
        {
            if (row < 0 || _table == null)
            {
                return;
            }
            foreach (Control control in _table.Controls)
            {
                if (_table.GetRow(control) == row)
                {
                    control.Visible = visible;
                }
            }
        }

        private void FilterProducts(string text)
        {
            if (string.Equals(SelectedType(), CustomType, StringComparison.Ordinal))
            {
                return;
            }

            _filtering = true;
            try
            {
                _product.BeginUpdate();
                _product.Items.Clear();
                foreach (ProductEntry entry in _typeProducts)
                {
                    if (text.Length == 0 ||
                        entry.Id.IndexOf(text, StringComparison.OrdinalIgnoreCase) >= 0 ||
                        entry.Name.IndexOf(text, StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        _product.Items.Add(entry);
                    }
                }
                _product.EndUpdate();
                _product.Text = text;
                _product.SelectionStart = text.Length;
                if (!_product.DroppedDown && _product.Focused)
                {
                    _product.DroppedDown = true;
                }
            }
            finally
            {
                _filtering = false;
            }
        }

        private void ResetProducts()
        {
            _filtering = true;
            try
            {
                _product.BeginUpdate();
                _product.Items.Clear();
                foreach (ProductEntry entry in _typeProducts)
                {
                    _product.Items.Add(entry);
                }
                _product.EndUpdate();
            }
            finally
            {
                _filtering = false;
            }
        }

        private bool ValidateComponents()
        {
            if (_components.Items.Count == 0)
            {
                return true;
            }
            if (_components.CheckedItems.Count > 0)
            {
                return true;
            }
            MessageBox.Show(this, "至少选择一个组件。", "Office 安装器",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return false;
        }

        private void AcceptSaveOnly()
        {
            if (!ValidateComponents())
            {
                return;
            }

            InstallConfig config = BuildConfig();
            RunPinVersion(config);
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
            if (!ValidateComponents())
            {
                return;
            }

            InstallConfig config = BuildConfig();
            RunPinVersion(config);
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
            config.Version = _autoVersion.Checked ? string.Empty : _version.Text.Trim();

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
            foreach (object item in _components.Items)
            {
                if (!_components.CheckedItems.Contains(item))
                {
                    config.ExcludedApps.Add(item.ToString());
                }
            }

            config.InstallVisio = _visioAvailable && _visio.Checked;
            config.VisioEdition = ChoiceValue(_visioEdition, "Pro");
            config.InstallProject = _projectAvailable && _project.Checked;
            config.ProjectEdition = ChoiceValue(_projectEdition, "Pro");
            config.DownloadMode = ChoiceValue(_downloadMode, "Auto");
            config.ShowOfficeUI = _showOfficeUi.Checked;
            config.CreateDesktopShortcuts = _desktopShortcuts.Checked;
            config.KmsEnabled = _kmsEnabled.Checked;
            config.KmsHost = _kmsHost.Text.Trim();
            config.KmsPort = (int)_kmsPort.Value;
            config.ActivationProductKey = _productKey.Text.Trim();
            config.SaveProductKey = _kmsEnabled.Checked && _saveKey.Checked;

            config.Normalize();
            return config;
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
            box.Width = 360;
            return box;
        }

        private static TextBox NewText(string value)
        {
            TextBox box = new TextBox();
            box.Text = value ?? string.Empty;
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
                    return Path.Combine(dir, "office-installer.ini");
                }
            }
            return null;
        }
    }
}
