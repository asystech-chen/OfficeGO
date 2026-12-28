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
    public sealed partial class ConfigForm : Form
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
        private const string OnlyAddonsOption = "只安装 Visio / Project";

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
        private Panel _scroll;
        private TableLayoutPanel _activationTable;
        private Panel _activationScroll;
        private TableLayoutPanel _uninstallTable;
        private Panel _uninstallScroll;
        private Label _uninstallInfo;
        private Button _uninstallNormalButton;
        private Button _uninstallCleanButton;
        private CheckBox _uninstallAllCheck;
        private Panel _aboutCard;
        private Panel _aboutDivider;
        private PictureBox _aboutIcon;
        private Label _aboutName;
        private Label _aboutVersion;
        private Label _aboutTagline;
        private Label _aboutDesc;
        private LinkLabel _aboutBili;
        private LinkLabel _aboutSite;
        private Label _aboutCopyright;
        private TabControl _tabs;
        private TabPage _installTab;
        private TabPage _activationTab;
        private TabPage _aboutTab;
        private FlowLayoutPanel _buttons;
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
        private readonly TextBox _keyInput;
        private readonly ListView _keyList;
        private readonly Button _addKeyButton;
        private readonly Button _autoMatchButton;
        private readonly Button _removeKeyButton;
        private readonly Label _keyStatus;
        private readonly LinkLabel _redeemLink;
        private readonly Button _predownload;
        private TableLayoutPanel _quickBar;
        private bool _userSized;
        private float _dpiScale = 1f;
        private int _compactWidthInstall;
        private int _compactWidthActivation;
        private int _compactWidthUninstall;
        private readonly Dictionary<Control, Padding> _designMargins = new Dictionary<Control, Padding>();
        private readonly Dictionary<Control, Padding> _designPaddings = new Dictionary<Control, Padding>();
        private const int DesignMinWidth = 680;
        private const int DesignMinHeight = 400;

        private static readonly string[] AllComponents =
        {
            "Word", "Excel", "PowerPoint", "Outlook", "Access", "Publisher",
            "OneNote", "OneDrive", "Teams", "Lync", "Groove"
        };

        private bool _filtering;
        private bool _updatingComponents;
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
        private readonly ToolTip _hintTip;
        private readonly ToolTip _balloonTip;

        public InstallConfig Result { get; private set; }
        public bool SaveOnly { get; private set; }
        public string SavePath { get; private set; }

        public ConfigForm(InstallConfig source, string iniPath)
            : this(source, iniPath, Logger.Disabled())
        {
        }

        public ConfigForm(InstallConfig source, string iniPath, Logger log)
        {
            _log = log ?? Logger.Disabled();
            // All DPI scaling is applied explicitly in ApplyDpiSizes (see
            // Selection.cs); letting WinForms auto-scale as well would scale
            // sizes and paddings twice on high-DPI Windows.
            AutoScaleMode = AutoScaleMode.None;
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

            _hintTip = new ToolTip();
            _hintTip.AutoPopDelay = 15000;
            _hintTip.InitialDelay = 300;
            _hintTip.ReshowDelay = 150;
            _hintTip.ShowAlways = true;

            _balloonTip = new ToolTip();
            _balloonTip.IsBalloon = true;
            _balloonTip.ToolTipIcon = ToolTipIcon.Info;
            _balloonTip.ToolTipTitle = "操作提示";
            _balloonTip.AutoPopDelay = 7000;
            _balloonTip.InitialDelay = 0;
            _balloonTip.ReshowDelay = 0;
            _balloonTip.ShowAlways = true;
            _balloonTip.UseFading = true;
            _balloonTip.UseAnimation = true;

            // Undocked + AutoSize inside a scrolling panel: rows that appear
            // later (Visio/Project) grow the panel instead of being clipped.
            TableLayoutPanel table = NewConfigTable();
            _table = table;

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
            // Start the status/button row below the textbox. Without this the
            // status label wrapped against the textbox and was partly hidden.
            versionPanel.SetFlowBreak(_version, true);
            AddRow(table, ref row, "固定版本", versionPanel);

            _components = new CheckedListBox();
            _components.CheckOnClick = true;
            _components.MultiColumn = true;
            _components.ColumnWidth = 130;
            _components.IntegralHeight = false;
            _components.Width = 520;
            _components.Height = 100;
            _components.ItemCheck += ComponentsItemCheck;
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
                new Choice("自动", "Auto"),
                new Choice("先下载后安装", "DownloadThenInstall"),
                new Choice("边下载边安装", "Streaming")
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

            // 激活相关设置单独放在第二个选项卡。
            TableLayoutPanel activationTable = NewConfigTable();
            _activationTable = activationTable;
            int activationRow = 0;

            _kmsEnabled = new CheckBox();
            _kmsEnabled.Text = "安装后尝试激活";
            _kmsEnabled.Checked = source.KmsEnabled;
            _kmsEnabled.AutoSize = true;
            AddRow(activationTable, ref activationRow, "激活", _kmsEnabled);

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
            kmsPanel.Controls.Add(_kmsHost);
            Label portLabel = new Label();
            portLabel.Text = "端口";
            portLabel.AutoSize = true;
            portLabel.Margin = new Padding(8, 6, 4, 0);
            kmsPanel.Controls.Add(portLabel);
            kmsPanel.Controls.Add(_kmsPort);
            _kmsEnabled.CheckedChanged += delegate { UpdateKeyControlsEnabled(); };
            AddRow(activationTable, ref activationRow, "KMS 主机（仅 Volume 批量版可用）", kmsPanel);

            _keyInput = NewKeyBox(string.Empty, "输入产品密钥");
            _keyInput.Width = 300;
            _keyInput.Margin = new Padding(0, 3, 0, 3);
            _keyInput.Enabled = source.KmsEnabled;
            _keyInput.KeyDown += delegate(object sender, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    AddKeyFromInput();
                }
            };

            _autoMatchButton = new Button();
            _autoMatchButton.Text = "自动匹配适合的产品";
            MakeAutoSizeButton(_autoMatchButton);
            _autoMatchButton.Click += delegate { AutoMatchKeyFromInput(); };

            _addKeyButton = new Button();
            _addKeyButton.Text = "添加密钥";
            MakeAutoSizeButton(_addKeyButton);
            _addKeyButton.Click += delegate { AddKeyFromInput(); };

            FlowLayoutPanel keyPanel = new FlowLayoutPanel();
            keyPanel.AutoSize = true;
            keyPanel.Controls.Add(_keyInput);
            keyPanel.Controls.Add(_addKeyButton);

            _saveProductKey = new CheckBox();
            _saveProductKey.Text = "保存到 INI（加密）";
            _saveProductKey.AutoSize = true;
            _saveProductKey.Checked = source.SaveProductKey;
            _saveProductKey.Margin = new Padding(10, 4, 0, 0);
            keyPanel.Controls.Add(_saveProductKey);

            AddRow(activationTable, ref activationRow, "产品密钥（可选）", keyPanel);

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
            keyStatusPanel.WrapContents = true;
            keyStatusPanel.Controls.Add(_keyStatus);
            keyStatusPanel.Controls.Add(_redeemLink);
            AddRow(activationTable, ref activationRow, "密钥状态", keyStatusPanel);

            _keyList = new ListView();
            _keyList.View = View.Details;
            _keyList.FullRowSelect = true;
            _keyList.GridLines = true;
            _keyList.HideSelection = false;
            _keyList.MultiSelect = false;
            _keyList.HeaderStyle = ColumnHeaderStyle.Nonclickable;
            _keyList.ShowItemToolTips = true;
            _keyList.Width = 480;
            _keyList.Height = 100;
            _keyList.Margin = new Padding(0, 3, 0, 3);
            _keyList.Columns.Add("密钥", 240);
            _keyList.Columns.Add("识别产品", 230);
            _keyList.OwnerDraw = true;
            _keyList.DrawColumnHeader += delegate(object sender, DrawListViewColumnHeaderEventArgs e)
            {
                e.DrawDefault = true;
            };
            _keyList.DrawSubItem += delegate(object sender, DrawListViewSubItemEventArgs e)
            {
                DrawKeyCell(e);
            };
            _keyList.DrawItem += delegate(object sender, DrawListViewItemEventArgs e)
            {
                if (_keyList.View != View.Details)
                {
                    e.DrawDefault = true;
                }
            };
            _keyList.KeyDown += delegate(object sender, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.Delete)
                {
                    RemoveSelectedKey();
                }
            };

            _removeKeyButton = new Button();
            _removeKeyButton.Text = "移除选中";
            MakeAutoSizeButton(_removeKeyButton);
            _removeKeyButton.Click += delegate { RemoveSelectedKey(); };

            FlowLayoutPanel keyListPanel = new FlowLayoutPanel();
            keyListPanel.AutoSize = true;
            keyListPanel.Controls.Add(_keyList);
            keyListPanel.Controls.Add(_removeKeyButton);
            AddRow(activationTable, ref activationRow, "已添加密钥", keyListPanel);
            AddRow(activationTable, ref activationRow, "自动匹配", _autoMatchButton);

            LoadProductKeys();
            UpdateKeyControlsEnabled();
            ReformatKeyBox(_keyInput);
            UpdateKeyStatus();

            TableLayoutPanel uninstallTable = NewConfigTable();
            _uninstallTable = uninstallTable;
            int uninstallRow = 0;

            _uninstallInfo = new Label();
            _uninstallInfo.AutoSize = true;
            _uninstallInfo.ForeColor = Color.DimGray;
            _uninstallInfo.MaximumSize = new Size(480, 0);
            _uninstallInfo.Text = OfficeUninstaller.DescribeInstalled();
            AddRow(uninstallTable, ref uninstallRow, "已安装的 Office", _uninstallInfo);

            _uninstallNormalButton = new Button();
            _uninstallNormalButton.Text = "卸载当前安装的 Office";
            MakeAutoSizeButton(_uninstallNormalButton);
            _uninstallNormalButton.Click += delegate { RunUninstallFromTab(false); };
            AddRow(uninstallTable, ref uninstallRow, "正常卸载", _uninstallNormalButton);

            _uninstallCleanButton = new Button();
            _uninstallCleanButton.Text = "强力卸载并清理残留";
            MakeAutoSizeButton(_uninstallCleanButton);
            _uninstallCleanButton.Margin = new Padding(0);
            _uninstallCleanButton.Click += delegate { RunUninstallFromTab(true); };

            _uninstallAllCheck = new CheckBox();
            _uninstallAllCheck.Text = "清理所有版本的 Office（含旧版 MSI / UWP）";
            _uninstallAllCheck.AutoSize = true;
            _uninstallAllCheck.Margin = new Padding(0, 6, 0, 0);

            FlowLayoutPanel cleanPanel = new FlowLayoutPanel();
            cleanPanel.AutoSize = true;
            cleanPanel.FlowDirection = FlowDirection.TopDown;
            cleanPanel.WrapContents = false;
            cleanPanel.Controls.Add(_uninstallCleanButton);
            cleanPanel.Controls.Add(_uninstallAllCheck);
            AddRow(uninstallTable, ref uninstallRow, "彻底清理", cleanPanel);

            Panel scroll = NewScrollPanel(table);
            _scroll = scroll;
            Panel activationScroll = NewScrollPanel(activationTable);
            _activationScroll = activationScroll;
            Panel uninstallScroll = NewScrollPanel(uninstallTable);
            _uninstallScroll = uninstallScroll;

            TabPage installTab = new TabPage("安装");
            _installTab = installTab;
            installTab.UseVisualStyleBackColor = true;
            installTab.Controls.Add(scroll);
            TabPage activationTab = new TabPage("激活");
            _activationTab = activationTab;
            activationTab.UseVisualStyleBackColor = true;
            activationTab.Controls.Add(activationScroll);
            TabPage uninstallTab = new TabPage("卸载");
            uninstallTab.UseVisualStyleBackColor = true;
            uninstallTab.Controls.Add(uninstallScroll);

            // 关于页：白底卡片——左侧图标 + 产品名/标语/版本，分隔线，简介，链接与版权。
            Panel aboutCard = new Panel();
            aboutCard.BackColor = Color.White;
            aboutCard.BorderStyle = BorderStyle.FixedSingle;
            _aboutCard = aboutCard;

            PictureBox aboutIcon = new PictureBox();
            aboutIcon.Size = new Size(64, 64);
            aboutIcon.SizeMode = PictureBoxSizeMode.Zoom;
            aboutIcon.BackColor = Color.Transparent;
            try
            {
                using (Stream iconStream = typeof(ConfigForm).Assembly.GetManifestResourceStream("OfficeGO.officego-icon.png"))
                {
                    if (iconStream != null)
                    {
                        using (Image iconImage = Image.FromStream(iconStream))
                        {
                            aboutIcon.Image = new Bitmap(iconImage);
                        }
                    }
                }
                if (aboutIcon.Image == null)
                {
                    Icon appIcon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
                    if (appIcon != null)
                    {
                        aboutIcon.Image = appIcon.ToBitmap();
                    }
                }
            }
            catch
            {
                // 取不到图标时留空
            }
            _aboutIcon = aboutIcon;

            Label aboutName = new Label();
            aboutName.Text = "OfficeGO";
            aboutName.Font = new Font("Microsoft YaHei UI", 20F, FontStyle.Bold);
            aboutName.AutoSize = true;
            aboutName.BackColor = Color.Transparent;
            _aboutName = aboutName;

            Label aboutTagline = new Label();
            aboutTagline.Text = "极轻量的 Office 部署与清理工具";
            aboutTagline.Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Regular);
            aboutTagline.ForeColor = Color.FromArgb(90, 90, 90);
            aboutTagline.AutoSize = true;
            aboutTagline.BackColor = Color.Transparent;
            _aboutTagline = aboutTagline;

            Version appVersion = typeof(ConfigForm).Assembly.GetName().Version;
            Label aboutVersion = new Label();
            aboutVersion.Text = "版本 " + (appVersion == null
                ? "0.8.3"
                : appVersion.Major + "." + appVersion.Minor + "." + appVersion.Build);
            aboutVersion.ForeColor = Color.FromArgb(120, 120, 120);
            aboutVersion.AutoSize = true;
            aboutVersion.BackColor = Color.Transparent;
            _aboutVersion = aboutVersion;

            Panel aboutDivider = new Panel();
            aboutDivider.BackColor = Color.FromArgb(228, 228, 228);
            aboutDivider.Height = 1;
            _aboutDivider = aboutDivider;

            Label aboutDesc = new Label();
            aboutDesc.Text = "OfficeGO 是一款极轻量的 Office 部署和清理工具，可以进行高度自定义的 Office 下载、安装、激活工作，" +
                             "从微软官方 CDN 下载官方原版 Office 安装包并调用自带的安装器进行安装。同时也支持彻底卸载 Office。";
            aboutDesc.AutoSize = true;
            aboutDesc.ForeColor = Color.FromArgb(60, 60, 60);
            aboutDesc.BackColor = Color.Transparent;
            _aboutDesc = aboutDesc;

            LinkLabel aboutBili = new LinkLabel();
            aboutBili.Text = "B站主页";
            aboutBili.AutoSize = true;
            aboutBili.BackColor = Color.Transparent;
            aboutBili.LinkClicked += delegate { OpenUrl("https://space.bilibili.com/1052798387"); };
            _aboutBili = aboutBili;

            LinkLabel aboutSite = new LinkLabel();
            aboutSite.Text = "官网";
            aboutSite.AutoSize = true;
            aboutSite.BackColor = Color.Transparent;
            aboutSite.LinkClicked += delegate { OpenUrl("https://asystech.cn/pc/officego.html"); };
            _aboutSite = aboutSite;

            Label aboutCopyright = new Label();
            aboutCopyright.Text = "© 2026 ASYS科技";
            aboutCopyright.ForeColor = Color.FromArgb(140, 140, 140);
            aboutCopyright.AutoSize = true;
            aboutCopyright.BackColor = Color.Transparent;
            _aboutCopyright = aboutCopyright;

            aboutCard.Controls.Add(aboutIcon);
            aboutCard.Controls.Add(aboutName);
            aboutCard.Controls.Add(aboutTagline);
            aboutCard.Controls.Add(aboutVersion);
            aboutCard.Controls.Add(aboutDivider);
            aboutCard.Controls.Add(aboutDesc);
            aboutCard.Controls.Add(aboutBili);
            aboutCard.Controls.Add(aboutSite);
            aboutCard.Controls.Add(aboutCopyright);

            TabPage aboutTab = new TabPage("关于");
            _aboutTab = aboutTab;
            aboutTab.UseVisualStyleBackColor = true;
            aboutTab.AutoScroll = true;
            aboutTab.Controls.Add(aboutCard);
            aboutTab.Resize += delegate { LayoutAboutTab(); };

            TabControl tabs = new TabControl();
            _tabs = tabs;
            tabs.Dock = DockStyle.Fill;
            tabs.TabPages.Add(installTab);
            tabs.TabPages.Add(activationTab);
            tabs.TabPages.Add(uninstallTab);
            tabs.TabPages.Add(aboutTab);
            tabs.SelectedIndexChanged += delegate { LayoutAboutTab(); };
            Controls.Add(tabs);

            FlowLayoutPanel buttons = new FlowLayoutPanel();
            _buttons = buttons;
            buttons.Dock = DockStyle.Bottom;
            buttons.Height = 48;
            buttons.FlowDirection = FlowDirection.RightToLeft;
            buttons.WrapContents = true;
            buttons.Padding = new Padding(10, 8, 10, 8);

            Button cancel = new Button();
            cancel.Text = "取消";
            MakeAutoSizeButton(cancel);
            cancel.Click += delegate { DialogResult = DialogResult.Cancel; Close(); };

            Button start = new Button();
            start.Text = "开始安装";
            MakeAutoSizeButton(start);
            start.Click += delegate { Accept(); };

            Button saveOnly = new Button();
            saveOnly.Text = "生成自动安装配置文件";
            MakeAutoSizeButton(saveOnly);
            saveOnly.Enabled = SavePath != null;
            saveOnly.Click += delegate { AcceptSaveOnly(); };

            Button odtButton = new Button();
            odtButton.Text = "导出 ODT 配置";
            MakeAutoSizeButton(odtButton);
            odtButton.Click += delegate { ExportOdtConfig(); };

            buttons.Controls.Add(cancel);
            buttons.Controls.Add(saveOnly);
            buttons.Controls.Add(odtButton);
            buttons.Controls.Add(start);

            Controls.Add(buttons);

            // Quick actions live at the very top of the window, above the
            // scrollable settings area.
            TableLayoutPanel quickBar = new TableLayoutPanel();
            _quickBar = quickBar;
            quickBar.Dock = DockStyle.Top;
            quickBar.AutoSize = true;
            quickBar.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            quickBar.ColumnCount = 2;
            quickBar.RowCount = 1;
            quickBar.Padding = new Padding(14, 10, 14, 8);
            quickBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            quickBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            quickBar.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            Button threeApps = new Button();
            threeApps.Text = "看不懂，我只想用三件套";
            threeApps.AutoSize = true;
            threeApps.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            threeApps.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            threeApps.TextAlign = ContentAlignment.MiddleCenter;
            threeApps.Margin = new Padding(0, 0, 6, 0);
            threeApps.Font = new Font("Microsoft YaHei UI", 10.5F, FontStyle.Bold);
            threeApps.Click += delegate { ApplyThreeAppPreset(); };

            Button keyButton = new Button();
            keyButton.Text = "我有密钥，去激活页输入";
            keyButton.AutoSize = true;
            keyButton.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            keyButton.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            keyButton.TextAlign = ContentAlignment.MiddleCenter;
            keyButton.Margin = new Padding(6, 0, 0, 0);
            keyButton.Font = new Font("Microsoft YaHei UI", 10.5F, FontStyle.Bold);
            keyButton.Click += delegate { BeginKeyGuide(); };

            quickBar.Controls.Add(threeApps, 0, 0);
            quickBar.Controls.Add(keyButton, 1, 0);
            Controls.Add(quickBar);

            SetupHints();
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
                saveOnly.Text = "无法保存配置文件";
            }

            try
            {
                this.Icon = System.Drawing.Icon.ExtractAssociatedIcon(Application.ExecutablePath);
            }
            catch
            {
                // Keep the default icon.
            }

            AcceptButton = start;
            CancelButton = cancel;

            // Sizing before the window is shown avoids the initial visible
            // resize (and any intermediate overlapping layout).
            Load += delegate
            {
                ApplyDpiSizes();
                PerformLayout();
                FitWindow();
            };
            Shown += delegate
            {
                StartVersionLookup();
                StartPackageScan();
            };
            ResizeEnd += delegate
            {
                _userSized = true;
                LayoutTable();
                if (_scroll != null)
                {
                    _scroll.HorizontalScroll.Value = 0;
                }
                if (_activationScroll != null)
                {
                    _activationScroll.HorizontalScroll.Value = 0;
                }
                if (_uninstallScroll != null)
                {
                    _uninstallScroll.HorizontalScroll.Value = 0;
                }
            };
            DpiChanged += delegate
            {
                _userSized = false;
                ApplyDpiSizes();
                ScheduleFitWindow();
            };
        }

        /// <summary>Positions the About card and its contents for the current tab size.</summary>
        private void LayoutAboutTab()
        {
            if (_aboutTab == null || _aboutTab.IsDisposed || _aboutCard == null)
            {
                return;
            }
            int width = _aboutTab.ClientSize.Width;
            if (width <= 0)
            {
                return;
            }
            float scale = _dpiScale <= 0 ? 1f : _dpiScale;
            int S(int value)
            {
                return (int)Math.Round(value * scale);
            }

            int outer = S(18);
            int cardWidth = Math.Min(S(560), Math.Max(S(320), width - outer * 2));
            int inner = cardWidth - S(40);

            // 头部：左侧图标，右侧名称 / 标语 / 版本
            if (_aboutIcon != null)
            {
                _aboutIcon.Size = new Size(S(64), S(64));
                _aboutIcon.Location = new Point(S(20), S(20));
            }
            int textX = S(20) + S(64) + S(16);
            if (_aboutName != null)
            {
                _aboutName.Location = new Point(textX, S(20));
            }
            if (_aboutTagline != null)
            {
                _aboutTagline.Location = new Point(textX + 2, S(58));
            }
            if (_aboutVersion != null)
            {
                _aboutVersion.Location = new Point(
                    Math.Max(S(20), cardWidth - S(20) - _aboutVersion.Width), S(24));
            }

            int lineY = S(100);
            if (_aboutDivider != null)
            {
                _aboutDivider.Location = new Point(S(20), lineY);
                _aboutDivider.Size = new Size(inner, 1);
            }

            int y = lineY + S(16);
            if (_aboutDesc != null)
            {
                _aboutDesc.MaximumSize = new Size(inner, 0);
                _aboutDesc.Location = new Point(S(20), y);
                y += _aboutDesc.Height + S(14);
            }
            if (_aboutBili != null && _aboutSite != null)
            {
                _aboutBili.Location = new Point(S(20), y);
                _aboutSite.Location = new Point(S(20) + _aboutBili.Width + S(18), y);
                y += Math.Max(_aboutBili.Height, _aboutSite.Height);
            }
            if (_aboutCopyright != null)
            {
                y += S(10);
                _aboutCopyright.Location = new Point(
                    Math.Max(S(20), cardWidth - S(20) - _aboutCopyright.Width), y);
                y += _aboutCopyright.Height;
            }

            int cardHeight = y + S(18);
            _aboutCard.Location = new Point(Math.Max(0, (width - cardWidth) / 2), S(14));
            _aboutCard.Size = new Size(cardWidth, cardHeight);
            _aboutTab.AutoScrollMinSize = new Size(0, S(14) + cardHeight + S(16));
        }

        private static TableLayoutPanel NewConfigTable()
        {
            TableLayoutPanel table = new TableLayoutPanel();
            table.Dock = DockStyle.None;
            table.Location = new Point(0, 0);
            table.AutoSize = false;
            table.ColumnCount = 2;
            table.Padding = new Padding(14, 12, 14, 8);
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 180));
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            return table;
        }

        private Panel NewScrollPanel(TableLayoutPanel table)
        {
            Panel scroll = new Panel();
            scroll.Dock = DockStyle.Fill;
            scroll.AutoScroll = true;
            scroll.Controls.Add(table);
            scroll.Resize += delegate { LayoutTable(); };
            return scroll;
        }
    }
}
