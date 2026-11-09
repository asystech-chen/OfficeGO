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
    /// <summary>Configuration window shown when the INI is missing or invalid.</summary>
    public sealed class ConfigForm : Form
    {
        private const int EmSetCueBanner = 0x1501;

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, string lParam);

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
        private readonly ComboBox _kind;
        private readonly ComboBox _type;
        private readonly ComboBox _product;
        private readonly ComboBox _language;
        private readonly CheckedListBox _extraLanguages;
        private readonly TextBox _version;
        private readonly Label _versionStatus;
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
        private readonly Label _keyStatus;
        private readonly LinkLabel _redeemLink;
        private readonly Button _saveButton;
        private readonly Button _predownload;
        private readonly Panel _quickBar;

        private static readonly string[] AllComponents =
        {
            "Word", "Excel", "PowerPoint", "Outlook", "Access", "Publisher",
            "OneNote", "OneDrive", "Teams", "Lync", "Groove"
        };

        private bool _filtering;
        private bool _formattingKey;
        private bool _settingVersion;
        private bool _updatingLanguages;
        private string _lastPrimaryLanguage;
        private List<ProductEntry> _typeProducts = new List<ProductEntry>();
        private string _latestVersion;
        private string _latestVersionChannel;
        private bool _versionEdited;
        private bool _versionFromIni;
        private string _packageVersion;
        private string _packagePlatform;
        private string _packageArch;
        private string _packageChannelFfn;
        private string _packageLanguages;
        private string _packageRoot;
        private bool _packageDetected;
        private int _packageScanSeq;
        private LinkLabel _downloadLatest;
        private CheckBox _saveProductKey;
        private bool _visioAvailable;
        private bool _projectAvailable;
        private readonly Logger _log;
        private readonly ToolTip _packageTip;

        public InstallConfig Result { get; private set; }
        public bool SaveRequested { get; private set; }
        public bool SaveOnly { get; private set; }
        public string SavePath { get; private set; }

        public ConfigForm(InstallConfig source, string iniPath)
            : this(source, iniPath, Logger.Disabled())
        {
        }

        public ConfigForm(InstallConfig source, string iniPath, Logger log)
        {
            _log = log ?? Logger.Disabled();
            AutoScaleDimensions = new SizeF(96F, 96F);
            AutoScaleMode = AutoScaleMode.Dpi;
            _source = source.Clone();
            SavePath = ChooseSavePath(iniPath);

            Text = "OfficeGO v" + DisplayVersion() + " - 配置";
            FormBorderStyle = FormBorderStyle.Sizable;
            StartPosition = FormStartPosition.CenterScreen;
            MaximizeBox = true;
            MinimizeBox = true;
            ShowInTaskbar = true;
            MinimumSize = new Size(680, 400);
            ClientSize = new Size(760, 600);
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

            // 3. Suite or single-product mode.
            _kind = NewCombo(false);
            _kind.Items.Add(new Choice("套件", "Suite"));
            _kind.Items.Add(new Choice("单个产品", "Single"));
            AddRow(table, ref row, "产品类别", _kind);

            // 4. Product type / year (Microsoft 365 / Office years / Mondo).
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
            _version.HandleCreated += delegate
            {
                SendMessage(_version.Handle, EmSetCueBanner, new IntPtr(1), "自动获取最新版本");
            };
            _versionFromIni = !string.IsNullOrWhiteSpace(source.Version);

            _versionStatus = new Label();
            _versionStatus.AutoSize = true;
            _versionStatus.ForeColor = Color.Gray;
            _versionStatus.Margin = new Padding(8, 6, 0, 0);
            _packageTip = new ToolTip();
            if (_versionFromIni)
            {
                _versionStatus.Text = "手动指定";
                _versionStatus.ForeColor = Color.DimGray;
            }

            _predownload = new Button();
            _predownload.Text = "预下载离线包";
            _predownload.AutoSize = true;
            _predownload.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            _predownload.Padding = new Padding(8, 2, 8, 2);
            _predownload.Margin = new Padding(10, 2, 0, 0);
            _predownload.Click += delegate { PredownloadPackage(); };

            _downloadLatest = new LinkLabel();
            _downloadLatest.Text = "下载最新版";
            _downloadLatest.AutoSize = true;
            _downloadLatest.Margin = new Padding(10, 6, 0, 0);
            _downloadLatest.Visible = false;
            _downloadLatest.LinkClicked += delegate { DownloadLatestPackage(); };

            FlowLayoutPanel versionPanel = new FlowLayoutPanel();
            versionPanel.AutoSize = true;
            versionPanel.WrapContents = true;
            versionPanel.Controls.Add(_version);
            versionPanel.Controls.Add(_versionStatus);
            versionPanel.Controls.Add(_predownload);
            versionPanel.Controls.Add(_downloadLatest);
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
                _productKey.Enabled = _kmsEnabled.Checked;
            };
            AddRow(table, ref row, "激活", kmsPanel);

            _productKey = NewText(source.ActivationProductKey);
            _productKey.Width = 380;
            _productKey.Font = new Font("Consolas", 10.5F, FontStyle.Regular);
            _productKey.MaxLength = ProductKeyFormat.FormattedLength;
            _productKey.Enabled = source.KmsEnabled;
            _productKey.TextChanged += delegate { ReformatProductKey(); };

            FlowLayoutPanel keyPanel = new FlowLayoutPanel();
            keyPanel.AutoSize = true;
            keyPanel.Controls.Add(_productKey);

            _saveProductKey = new CheckBox();
            _saveProductKey.Text = "保存到 INI（加密）";
            _saveProductKey.AutoSize = true;
            _saveProductKey.Checked = source.SaveProductKey;
            _saveProductKey.Margin = new Padding(10, 4, 0, 0);
            keyPanel.Controls.Add(_saveProductKey);

            AddRow(table, ref row, "产品密钥（可选）", keyPanel);

            _keyStatus = new Label();
            _keyStatus.AutoSize = true;
            _keyStatus.MaximumSize = new Size(350, 0);
            _keyStatus.ForeColor = Color.Gray;
            _keyStatus.Text = "MAK/GVLK 或零售密钥；Microsoft 365 订阅请登录账户。默认不写入 INI，勾选后加密保存。";

            _redeemLink = new LinkLabel();
            _redeemLink.Text = "去 setup.office.com 兑换 →";
            _redeemLink.AutoSize = true;
            _redeemLink.Visible = false;
            _redeemLink.Margin = new Padding(8, 0, 0, 0);
            _redeemLink.LinkClicked += delegate { OpenSetupPage(); };

            FlowLayoutPanel keyStatusPanel = new FlowLayoutPanel();
            keyStatusPanel.AutoSize = true;
            keyStatusPanel.WrapContents = false;
            keyStatusPanel.Controls.Add(_keyStatus);
            keyStatusPanel.Controls.Add(_redeemLink);
            AddRow(table, ref row, "密钥状态", keyStatusPanel);
            ReformatProductKey();
            UpdateKeyStatus();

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

            // Quick actions live at the very top of the window, above the
            // scrollable settings area.
            Panel quickBar = new Panel();
            _quickBar = quickBar;
            quickBar.Dock = DockStyle.Top;
            quickBar.Height = 76;
            quickBar.Padding = new Padding(14, 10, 14, 8);

            TableLayoutPanel quickLayout = new TableLayoutPanel();
            quickLayout.Dock = DockStyle.Fill;
            quickLayout.ColumnCount = 2;
            quickLayout.RowCount = 1;
            quickLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            quickLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            quickLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            Button threeApps = new Button();
            threeApps.Text = "看不懂，我只想用三件套";
            threeApps.Dock = DockStyle.Fill;
            threeApps.Margin = new Padding(0, 0, 6, 0);
            threeApps.Font = new Font("Microsoft YaHei UI", 10.5F, FontStyle.Bold);
            threeApps.Click += delegate { ApplyThreeAppPreset(); };

            Button keyButton = new Button();
            keyButton.Text = "我有密钥，帮我选择适合的版本";
            keyButton.Dock = DockStyle.Fill;
            keyButton.Margin = new Padding(6, 0, 0, 0);
            keyButton.Font = new Font("Microsoft YaHei UI", 10.5F, FontStyle.Bold);
            keyButton.Click += delegate { PromptForKey(); };

            quickLayout.Controls.Add(threeApps, 0, 0);
            quickLayout.Controls.Add(keyButton, 1, 0);
            quickBar.Controls.Add(quickLayout);
            Controls.Add(quickBar);

            InitializeProductSelection();
            WireSelectionEvents();

            _version.TextChanged += delegate
            {
                if (!_filtering && !_settingVersion)
                {
                    _versionEdited = true;
                    _versionStatus.Text = "手动指定";
                    _versionStatus.ForeColor = Color.DimGray;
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

            Shown += delegate { FitWindow(); StartVersionLookup(); StartPackageScan(); };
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
            string kind = SelectedKind();
            List<string> types = new List<string>();
            if (kind == "Single")
            {
                foreach (string year in ProductCatalog.SingleYears)
                {
                    string type = ProductCatalog.TypeForYear(year);
                    if (PlatformCatalog.SupportsType(SelectedPlatform(), type))
                    {
                        types.Add(type);
                    }
                }
            }
            else
            {
                types.AddRange(PlatformCatalog.AvailableTypes(SelectedPlatform()));
            }

            string target = preferred;
            if (kind == "Single")
            {
                if (string.IsNullOrEmpty(target) || !Contains(types.ToArray(), target))
                {
                    target = types.Count > 0 ? types[0] : null;
                }
            }
            else
            {
                if (string.IsNullOrEmpty(target) || string.Equals(target, CustomType, StringComparison.Ordinal))
                {
                    target = CustomType;
                }
                else if (!Contains(types.ToArray(), target))
                {
                    // The product exists, but this platform does not support its type.
                    target = CustomType;
                }
            }

            _type.Items.Clear();
            foreach (string type in types)
            {
                _type.Items.Add(type);
            }
            if (kind != "Single")
            {
                _type.Items.Add(CustomType);
            }
            if (!string.IsNullOrEmpty(target))
            {
                _type.SelectedItem = target;
            }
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
                if (SelectedKind() == "Single")
                {
                    bool valid = false;
                    foreach (string year in ProductCatalog.SingleYears)
                    {
                        string type = ProductCatalog.TypeForYear(year);
                        if (PlatformCatalog.SupportsType(SelectedPlatform(), type) &&
                            string.Equals(type, current, StringComparison.OrdinalIgnoreCase))
                        {
                            valid = true;
                            break;
                        }
                    }
                    if (!valid)
                    {
                        preferred = string.Empty;
                    }
                }
                else if (string.Equals(current, CustomType, StringComparison.Ordinal))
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
                SelectChoice(_kind, ProductCatalog.IsSingle(_source.Product) ? "Single" : "Suite", "Suite");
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
            if (ProductCatalog.IsSingle(_source.Product) && _source.SingleApps.Count > 0)
            {
                ForceComponents(_source.SingleApps.ToArray());
            }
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
                // A downloaded package pins channel and version. Only moving to
                // Windows 7 invalidates it (different frozen build and channel).
                bool keepPackage = !string.IsNullOrEmpty(_packageVersion) &&
                                   SelectedPlatform() != PlatformCatalog.PlatformWin7;
                if (!keepPackage)
                {
                    ApplyRecommendedChannel();
                }
                RebuildComponents(_source.ExcludedApps);
                UpdateAddonRows();
                if (!keepPackage)
                {
                    UpdateVersionDefault(true);
                }
                UpdatePackageState();
                StartPackageScan();
            };

            _type.SelectedIndexChanged += delegate
            {
                if (_filtering)
                {
                    return;
                }
                RebuildProductItems(string.Empty);
                if (string.IsNullOrEmpty(_packageVersion))
                {
                    ApplyRecommendedChannel();
                }
                RebuildComponents(_source.ExcludedApps);
                UpdateAddonRows();
                if (string.IsNullOrEmpty(_packageVersion))
                {
                    // Changing the type also changes the channel, so a version
                    // pinned for the old channel no longer applies.
                    UpdateVersionDefault(true);
                }
                else
                {
                    UpdatePackageState();
                }
            };

            _product.SelectedIndexChanged += delegate
            {
                if (_filtering)
                {
                    return;
                }
                if (string.IsNullOrEmpty(_packageVersion))
                {
                    ApplyRecommendedChannel();
                }
                RebuildComponents(_source.ExcludedApps);
                UpdateAddonRows();
                if (string.IsNullOrEmpty(_packageVersion))
                {
                    UpdateVersionDefault(true);
                }
                else
                {
                    UpdatePackageState();
                }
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

            _kind.SelectedIndexChanged += delegate
            {
                if (_filtering)
                {
                    return;
                }
                RebuildChannelItems();
                RebuildTypeItems();
                RebuildProductItems(string.Empty);
                if (string.IsNullOrEmpty(_packageVersion))
                {
                    ApplyRecommendedChannel();
                }
                RebuildComponents(_source.ExcludedApps);
                UpdateAddonRows();
                if (string.IsNullOrEmpty(_packageVersion))
                {
                    UpdateVersionDefault(true);
                }
                else
                {
                    UpdatePackageState();
                }
            };

            // The downloaded package is tied to arch, channel and languages.
            // Any change makes the existing package incomplete for the new
            // selection, so keep the status line honest.
            _arch.SelectedIndexChanged += delegate { if (!_filtering) UpdatePackageState(); };
            _arch.SelectedIndexChanged += delegate { if (!_filtering) StartPackageScan(); };
            _channel.SelectedIndexChanged += delegate { if (!_filtering) UpdatePackageState(); };
            _language.SelectedIndexChanged += delegate { if (!_filtering) UpdatePackageState(); };
            _language.SelectedIndexChanged += delegate { if (!_filtering) StartPackageScan(); };
            _extraLanguages.ItemCheck += delegate
            {
                try
                {
                    BeginInvoke(new Action(UpdatePackageState));
                    BeginInvoke(new Action(StartPackageScan));
                }
                catch (InvalidOperationException)
                {
                    // Form is closing.
                }
            };
        }

        private string SelectedKind()
        {
            return ChoiceValue(_kind, "Suite");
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
            string kind = SelectedKind();
            if (kind == "Suite" && string.Equals(type, CustomType, StringComparison.Ordinal))
            {
                _typeProducts = new List<ProductEntry>();
                ResetProducts();
                _product.Text = preferredId ?? string.Empty;
                return;
            }

            List<ProductEntry> matching = new List<ProductEntry>();
            foreach (ProductEntry entry in ProductCatalog.ByType(type))
            {
                if (kind == "Single")
                {
                    if (entry.IsSingle)
                    {
                        matching.Add(entry);
                    }
                }
                else if (!entry.IsSingle && !entry.IsIndividualSku)
                {
                    matching.Add(entry);
                }
            }
            _typeProducts = matching;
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
            if (_table == null || _table.IsDisposed ||
                WindowState == FormWindowState.Maximized)
            {
                return;
            }

            int width = ClientSize.Width;
            int content = _table.GetPreferredSize(new Size(width, 0)).Height;
            int desired = content + 52 + (_quickBar == null ? 0 : _quickBar.Height);
            int max;
            try
            {
                max = Screen.FromControl(this).WorkingArea.Height - 40;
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
            if (_versionEdited || (_versionFromIni && !ignoreIni))
            {
                return;
            }

            _versionFromIni = false;
            _latestVersion = null;
            _latestVersionChannel = null;
            _settingVersion = true;
            try
            {
                _version.Text = string.Empty;
            }
            finally
            {
                _settingVersion = false;
            }
            _versionStatus.Text = string.Empty;
            _versionStatus.ForeColor = Color.Gray;
            if (IsHandleCreated)
            {
                StartVersionLookup();
            }
        }

        private string CurrentChannelFfn()
        {
            string canonical;
            string ffn;
            C2RConstants.ResolveChannel(ChoiceValue(_channel, "Current"), out canonical, out ffn);
            return ffn;
        }

        private string SnapshotVersionFor(string ffn)
        {
            if (SelectedPlatform() == PlatformCatalog.PlatformWin7)
            {
                return PlatformCatalog.Win7FrozenBuild;
            }
            return PlatformCatalog.KnownLatestBuild(ffn);
        }

        /// <summary>
        /// Background lookup; the window must stay responsive and must not
        /// show a modal warning when the machine is offline.
        /// </summary>
        private void StartVersionLookup()
        {
            if (_versionEdited || _versionFromIni)
            {
                return;
            }
            if (SelectedPlatform() == PlatformCatalog.PlatformWin7)
            {
                _versionStatus.Text = "Windows 7 固定使用 " + PlatformCatalog.Win7FrozenBuild;
                _versionStatus.ForeColor = Color.Gray;
                return;
            }

            string ffn = CurrentChannelFfn();
            _versionStatus.Text = "正在获取最新版本…";
            _versionStatus.ForeColor = Color.Gray;

            Task.Run(delegate
            {
                string latest = null;
                try
                {
                    latest = C2RVersion.GetLatestBuild(ffn, _log, 10);
                }
                catch
                {
                    // Offline or blocked: snapshot is used below.
                }

                try
                {
                    if (IsDisposed || !IsHandleCreated)
                    {
                        return;
                    }
                    BeginInvoke(new Action(delegate
                    {
                        if (_versionEdited || !string.Equals(CurrentChannelFfn(), ffn, StringComparison.OrdinalIgnoreCase))
                        {
                            return;
                        }
                        if (!string.IsNullOrEmpty(_packageVersion))
                        {
                            if (VersionPinning.IsBuild(latest))
                            {
                                _latestVersion = latest;
                                _latestVersionChannel = ffn;
                            }
                            UpdatePackageState();
                            return;
                        }
                        if (VersionPinning.IsBuild(latest))
                        {
                            _latestVersion = latest;
                            _latestVersionChannel = ffn;
                            _versionStatus.Text = "已获取 " + latest;
                            _versionStatus.ForeColor = Color.ForestGreen;
                        }
                        else
                        {
                            _latestVersion = null;
                            _latestVersionChannel = ffn;
                            _versionStatus.Text = "离线，将使用快照 " + SnapshotVersionFor(ffn);
                            _versionStatus.ForeColor = Color.Gray;
                        }
                    }));
                }
                catch
                {
                    // Form may be closing.
                }
            });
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
            string explicitVersion = (_versionEdited || _versionFromIni)
                ? _version.Text.Trim()
                : string.Empty;
            if (VersionPinning.IsBuild(explicitVersion))
            {
                config.Version = explicitVersion;
                return;
            }
            if (!string.IsNullOrEmpty(_packageVersion) &&
                string.Equals(SelectedPlatform(), _packagePlatform, StringComparison.OrdinalIgnoreCase) &&
                string.Equals(CurrentChannelFfn(), _packageChannelFfn, StringComparison.OrdinalIgnoreCase))
            {
                config.Version = _packageVersion;
                return;
            }
            if (SelectedPlatform() == PlatformCatalog.PlatformWin7)
            {
                config.Version = PlatformCatalog.Win7FrozenBuild;
                return;
            }

            if (VersionPinning.IsBuild(_latestVersion) &&
                string.Equals(_latestVersionChannel, config.ChannelFfn, StringComparison.OrdinalIgnoreCase))
            {
                config.Version = _latestVersion;
                return;
            }

            // No live result yet: use the bundled snapshot silently. Offline
            // must not produce a modal warning or block saving.
            string warning;
            config.Version = VersionPinning.Resolve(
                config.Platform,
                config.ChannelFfn,
                false,
                string.Empty,
                null,
                out warning);
        }

        private void RebuildComponents(List<string> excluded)
        {
            ProductEntry entry = CurrentProduct();
            if (entry != null && entry.IsSingle)
            {
                string[] singleApps = entry.Apps;
                if (singleApps == null || singleApps.Length == 0)
                {
                    _components.Items.Clear();
                    SetComponentRowVisible(false);
                    return;
                }

                SetComponentRowVisible(true);
                HashSet<string> knownSingle = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (object item in _components.Items)
                {
                    knownSingle.Add(item.ToString());
                }
                HashSet<string> checkedSingle = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (object item in _components.CheckedItems)
                {
                    checkedSingle.Add(item.ToString());
                }

                _components.BeginUpdate();
                try
                {
                    _components.Items.Clear();
                    foreach (string app in singleApps)
                    {
                        bool isChecked = knownSingle.Contains(app) ? checkedSingle.Contains(app) : true;
                        _components.Items.Add(app, isChecked);
                    }
                }
                finally
                {
                    _components.EndUpdate();
                }
                _components.Enabled = true;
                return;
            }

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

        /// <summary>
        /// Applies the "three core apps" preset and asks before installing.
        /// </summary>
        private void ApplyThreeAppPreset()
        {
            QuickPreset preset = QuickSetup.ThreeAppSuite(SelectedPlatform());
            ProductEntry entry = ProductCatalog.Find(preset.Product);
            string productName = entry != null ? entry.Name : preset.Product;

            _filtering = true;
            try
            {
                SelectChoice(_kind, "Suite", "Suite");
                FillTypeItems(preset.Type);
                _type.SelectedItem = preset.Type;
                RebuildProductItems(preset.Product);
                SelectChoice(_channel, preset.Channel, "Current");
                RebuildComponents(preset.ExcludedApps);
                ForceComponents(QuickSetup.ThreeApps);
                _visio.Checked = false;
                _project.Checked = false;
                SelectChoice(_downloadMode, "DownloadThenInstall", "Auto");
                UpdateAddonRows();

                _versionEdited = false;
                _versionFromIni = false;
                UpdateVersionDefault(true);
            }
            finally
            {
                _filtering = false;
            }

            DialogResult answer = MessageBox.Show(
                this,
                "将安装：" + productName + "\r\n" +
                "组件：Word、Excel、PowerPoint\r\n" +
                "安装方式：先下载完整安装包，再安装\r\n\r\n" +
                "提醒：Office 不是免费软件，安装完成后仍需有效的产品密钥或登录 Microsoft 账户才能激活。\r\n\r\n" +
                "现在开始安装吗？",
                "确认安装",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);

            if (answer == DialogResult.Yes)
            {
                // The quick preset must not write officego.ini.
                Accept(false);
            }
        }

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

        /// <summary>Uppercases, filters and inserts dashes while the user types.</summary>
        private void ReformatProductKey()
        {
            if (_formattingKey)
            {
                return;
            }
            _formattingKey = true;
            try
            {
                int caret = _productKey.SelectionStart;
                int newCaret;
                bool hadInvalid;
                bool hadOverflow;
                string formatted = ProductKeyFormat.Format(
                    _productKey.Text, caret, out newCaret, out hadInvalid, out hadOverflow);
                if (formatted != _productKey.Text)
                {
                    _productKey.Text = formatted;
                    _productKey.SelectionStart = Math.Min(newCaret, formatted.Length);
                }
                UpdateKeyStatus();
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

        /// <summary>Blocks the OK path when the key box is malformed.</summary>
        private bool ValidateProductKey()
        {
            string text = _productKey == null ? string.Empty : _productKey.Text;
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
            MessageBox.Show(this, error, "产品密钥", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            _productKey.Focus();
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
            if (_components.CheckedItems.Count > 0)
            {
                return true;
            }
            MessageBox.Show(this, "至少选择一个组件。", "OfficeGO",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return false;
        }

        private string CurrentArch()
        {
            return ChoiceValue(_arch, "x64");
        }

        private List<string> CurrentLanguages()
        {
            List<string> codes = new List<string>();
            LanguageEntry primary = _language.SelectedItem as LanguageEntry;
            if (primary != null)
            {
                codes.Add(primary.Code);
            }
            foreach (object item in _extraLanguages.CheckedItems)
            {
                LanguageEntry extra = item as LanguageEntry;
                if (extra != null && !ContainsIgnoreCase(codes, extra.Code))
                {
                    codes.Add(extra.Code);
                }
            }
            codes.Sort(StringComparer.OrdinalIgnoreCase);
            return codes;
        }

        private string CurrentLanguagesToken()
        {
            return string.Join(",", CurrentLanguages().ToArray());
        }

        /// <summary>
        /// Looks for a complete package in the executable/current directory and
        /// surfaces it in the version row. Runs in the background because the
        /// scan touches the file system.
        /// </summary>
        private void StartPackageScan()
        {
            List<string> languages = CurrentLanguages();
            if (languages.Count == 0)
            {
                return;
            }

            int seq = ++_packageScanSeq;
            InstallConfig snapshot = _source.Clone();
            snapshot.ScanDrives = false;
            snapshot.SourcePath = string.Empty;
            snapshot.ScanPaths = new List<string>();
            snapshot.Arch = CurrentArch();
            snapshot.Languages = languages;

            Task.Run(delegate
            {
                List<C2RSource> found = null;
                try
                {
                    found = SourceScanner.Scan(snapshot, Logger.Disabled());
                }
                catch
                {
                    // Scanning is best effort; a failure only hides the hint.
                }

                try
                {
                    if (IsDisposed || !IsHandleCreated)
                    {
                        return;
                    }
                    BeginInvoke(new Action(delegate
                    {
                        if (seq != _packageScanSeq || IsDisposed)
                        {
                            return;
                        }
                        ApplyPackageScan(found);
                    }));
                }
                catch (InvalidOperationException)
                {
                    // Form is closing.
                }
            });
        }

        private void ApplyPackageScan(List<C2RSource> found)
        {
            if (found == null || found.Count == 0)
            {
                if (_packageDetected)
                {
                    _packageDetected = false;
                    _packageVersion = null;
                    _packagePlatform = null;
                    _packageArch = null;
                    _packageChannelFfn = null;
                    _packageLanguages = null;
                    _packageRoot = null;
                    if (_packageTip != null)
                    {
                        _packageTip.SetToolTip(_versionStatus, string.Empty);
                    }
                }
                UpdatePackageState();
                StartVersionLookup();
                return;
            }

            C2RSource best = null;
            foreach (C2RSource candidate in found)
            {
                if (best == null || SourceScanner.CompareVersions(candidate.Version, best.Version) > 0)
                {
                    best = candidate;
                }
            }

            _packageDetected = true;
            _packageVersion = best.Version;
            _packageRoot = best.RootPath;
            _packageArch = best.Arch;
            _packageLanguages = string.Join(",", best.Languages.ToArray());
            _packagePlatform = SelectedPlatform();
            _packageChannelFfn = CurrentChannelFfn();
            if (_packageTip != null)
            {
                _packageTip.SetToolTip(_versionStatus, best.RootPath);
            }

            // Fill the box only when the user has not pinned/typed a version.
            if (string.IsNullOrWhiteSpace(_version.Text) && !_versionFromIni && !_versionEdited)
            {
                _settingVersion = true;
                try
                {
                    _version.Text = best.Version;
                }
                finally
                {
                    _settingVersion = false;
                }
            }

            UpdatePackageState();
        }

        private void DownloadLatestPackage()
        {
            if (string.IsNullOrEmpty(_latestVersion))
            {
                return;
            }
            _settingVersion = true;
            try
            {
                _version.Text = _latestVersion;
            }
            finally
            {
                _settingVersion = false;
            }
            _versionEdited = false;
            PredownloadPackage();
        }

        private static bool ContainsIgnoreCase(List<string> list, string value)
        {
            foreach (string item in list)
            {
                if (string.Equals(item, value, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
            return false;
        }

        /// <summary>
        /// Downloads the full Click-to-Run package for the current selection
        /// so the current directory can be copied to another machine.
        /// </summary>
        private void PredownloadPackage()
        {
            InstallConfig config = BuildConfig();
            RunPinVersion(config);
            if (!VersionPinning.IsBuild(config.Version))
            {
                MessageBox.Show(this, "无法确定版本号，请先在版本框手动填写版本。", "预下载离线包",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string root = config.ResolveDownloadRoot();
            string languages = string.Join("、", config.Languages.ToArray());
            DialogResult answer = MessageBox.Show(this,
                "将下载完整离线包：\r\n\r\n版本：" + config.Version +
                "\r\n语言：" + languages +
                "\r\n下载到：" + root +
                "\r\n\r\n现在开始下载吗？",
                "预下载离线包", MessageBoxButtons.YesNo, MessageBoxIcon.Information);
            if (answer != DialogResult.Yes)
            {
                return;
            }

            try
            {
                C2RSource source = RunPackageDownload(config, config.Version);
                List<string> missing = new List<string>();
                if (!SourceScanner.IsComplete(source, missing))
                {
                    MessageBox.Show(this,
                        "下载完成但离线包不完整：\r\n" + string.Join("\r\n", missing.ToArray()),
                        "预下载离线包", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                _packageVersion = config.Version;
                _packagePlatform = config.Platform;
                _packageArch = config.Arch;
                _packageChannelFfn = config.ChannelFfn;
                _packageLanguages = CurrentLanguagesToken();
                _packageRoot = root;
                _packageDetected = false;

                _settingVersion = true;
                try
                {
                    _version.Text = config.Version;
                    _versionFromIni = true;
                }
                finally
                {
                    _settingVersion = false;
                }
                UpdatePackageState();

                DialogResult open = MessageBox.Show(this,
                    "离线包已下载完成。\r\n\r\n目录：" + root +
                    "\r\n\r\n整个文件夹可直接拷贝到其他电脑离线安装。是否打开文件夹？",
                    "预下载完成", MessageBoxButtons.YesNo, MessageBoxIcon.Information);
                if (open == DialogResult.Yes)
                {
                    OpenFolder(root);
                }
            }
            catch (OperationCanceledException)
            {
                _versionStatus.Text = "下载已取消";
                _versionStatus.ForeColor = Color.Gray;
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "下载失败：" + ex.Message, "预下载离线包",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private C2RSource RunPackageDownload(InstallConfig config, string version)
        {
            CancellationTokenSource cts = new CancellationTokenSource();
            ProgressForm form = new ProgressForm(version, cts);
            try
            {
                C2RSource result = null;
                Exception error = null;
                Task task = null;

                form.Shown += delegate
                {
                    task = Task.Run(delegate
                    {
                        try
                        {
                            result = C2RDownloader.Ensure(
                                config, version, _log, form.Report, cts.Token);
                        }
                        catch (Exception ex)
                        {
                            error = ex;
                        }
                        finally
                        {
                            form.MarkCompleted();
                            try
                            {
                                if (form.IsHandleCreated && !form.IsDisposed)
                                {
                                    form.BeginInvoke(new Action(form.Close));
                                }
                            }
                            catch
                            {
                                // Form already gone.
                            }
                        }
                    });
                };

                form.ShowDialog(this);
                if (form.Cancelled)
                {
                    throw new OperationCanceledException();
                }
                if (task != null)
                {
                    try { task.Wait(); } catch { }
                }
                _log.Info("预下载任务结束");
                if (error != null)
                {
                    ExceptionDispatchInfo.Capture(error).Throw();
                }
                return result;
            }
            finally
            {
                if (!form.Cancelled)
                {
                    cts.Dispose();
                }
                form.Dispose();
            }
        }

        private bool ArchMatches(string packageArch)
        {
            string current = CurrentArch();
            if (string.Equals(current, "both", StringComparison.OrdinalIgnoreCase))
            {
                return string.Equals(packageArch, "x64", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(packageArch, "x86", StringComparison.OrdinalIgnoreCase);
            }
            return string.Equals(current, packageArch, StringComparison.OrdinalIgnoreCase);
        }

        private bool PackageSelectionMatches()
        {
            if (!ArchMatches(_packageArch) ||
                !string.Equals(CurrentLanguagesToken(), _packageLanguages, StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            // A package found on disk does not carry the platform/channel it
            // was downloaded from; only compare what the files can prove.
            if (_packageDetected)
            {
                return true;
            }

            return string.Equals(SelectedPlatform(), _packagePlatform, StringComparison.OrdinalIgnoreCase)
                && string.Equals(CurrentChannelFfn(), _packageChannelFfn, StringComparison.OrdinalIgnoreCase);
        }

        private void UpdatePackageState()
        {
            if (IsDisposed)
            {
                return;
            }

            if (string.IsNullOrEmpty(_packageVersion))
            {
                if (_downloadLatest != null)
                {
                    _downloadLatest.Visible = false;
                }
                if (_versionFromIni || _versionEdited)
                {
                    _versionStatus.Text = "手动指定";
                    _versionStatus.ForeColor = Color.DimGray;
                }
                else if (string.IsNullOrWhiteSpace(_version.Text))
                {
                    _versionStatus.Text = string.Empty;
                    _versionStatus.ForeColor = Color.Gray;
                }
                return;
            }

            if (_downloadLatest != null)
            {
                bool canUpdate = !_versionEdited
                    && !string.IsNullOrEmpty(_latestVersion)
                    && SourceScanner.CompareVersions(_latestVersion, _packageVersion) > 0
                    && PackageSelectionMatches();
                _downloadLatest.Visible = canUpdate;
                if (canUpdate)
                {
                    _downloadLatest.Text = "下载最新版 " + _latestVersion;
                }
            }

            string prefix = _packageDetected ? "已检测到离线包 " : "已下载 ";

            if (!PackageSelectionMatches())
            {
                _versionStatus.Text = prefix + _packageVersion + "（选择已变更，需重新预下载）";
                _versionStatus.ForeColor = Color.DarkOrange;
                return;
            }

            string typed = _version.Text == null ? string.Empty : _version.Text.Trim();
            if (!string.IsNullOrEmpty(typed) &&
                !string.Equals(typed, _packageVersion, StringComparison.OrdinalIgnoreCase))
            {
                _versionStatus.Text = "离线包 " + _packageVersion + "（与当前版本不一致）";
                _versionStatus.ForeColor = Color.DarkOrange;
                return;
            }

            if (!string.IsNullOrEmpty(_latestVersion))
            {
                int compare = SourceScanner.CompareVersions(_latestVersion, _packageVersion);
                if (compare > 0)
                {
                    _versionStatus.Text = prefix + _packageVersion + "，最新 " + _latestVersion;
                    _versionStatus.ForeColor = Color.DarkOrange;
                }
                else
                {
                    _versionStatus.Text = prefix + _packageVersion + "（最新）";
                    _versionStatus.ForeColor = Color.ForestGreen;
                }
                return;
            }

            _versionStatus.Text = prefix + _packageVersion;
            _versionStatus.ForeColor = Color.ForestGreen;
        }

        private static void OpenFolder(string path)
        {
            try
            {
                ProcessStartInfo info = new ProcessStartInfo("explorer.exe", "\"" + path + "\"");
                info.UseShellExecute = true;
                Process.Start(info);
            }
            catch
            {
                // Opening Explorer is best-effort.
            }
        }

        /// <summary>
        /// Warns when the saved configuration no longer matches the package in
        /// the current directory, or would only download without installing.
        /// </summary>
        private bool ConfirmPackageUsage(InstallConfig config)
        {
            if (string.IsNullOrEmpty(_packageVersion) || string.IsNullOrEmpty(_packageRoot))
            {
                return true;
            }

            bool matches = string.Equals(config.Version, _packageVersion, StringComparison.OrdinalIgnoreCase)
                && PackageSelectionMatches();

            if (!matches)
            {
                DialogResult answer = MessageBox.Show(this,
                    "当前选择与已下载的离线包不一致。\r\n\r\n已下载：" + _packageVersion + "，" +
                    _packageArch + "，" + _packageLanguages + "\r\n" +
                    "当前选择：" + config.Version + "，" + config.Arch + "，" +
                    CurrentLanguagesToken() + "\r\n\r\n继续保存后，本次下载的离线包将无法使用。是否继续？",
                    "离线包不一致", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                if (answer != DialogResult.Yes)
                {
                    return false;
                }
            }

            if (string.Equals(config.DownloadMode, "DownloadOnly", StringComparison.OrdinalIgnoreCase))
            {
                DialogResult answer = MessageBox.Show(this,
                    "当前下载模式是「仅下载，不安装」。\r\n\r\n" +
                    "拷到其他电脑后只会下载、不会安装。是否改为「自动（离线优先）」？",
                    "下载模式", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (answer == DialogResult.Yes)
                {
                    SelectChoice(_downloadMode, "Auto", "Auto");
                    config.DownloadMode = "Auto";
                }
            }

            return true;
        }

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
                    config.SingleApps.Add(item.ToString());
                }
            }
            else
            {
                foreach (object item in _components.Items)
                {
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
            config.DownloadMode = ChoiceValue(_downloadMode, "Auto");
            config.ShowOfficeUI = _showOfficeUi.Checked;
            config.CreateDesktopShortcuts = _desktopShortcuts.Checked;
            config.KmsEnabled = _kmsEnabled.Checked;
            config.KmsHost = _kmsHost.Text.Trim();
            config.KmsPort = (int)_kmsPort.Value;
            config.ActivationProductKey = _productKey.Text.Trim();
            config.SaveProductKey = _saveProductKey.Checked;
            if (QuickSetup.MatchKey(config.ActivationProductKey).AccountBound)
            {
                config.ActivationProductKey = string.Empty;
            }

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
    }
}
