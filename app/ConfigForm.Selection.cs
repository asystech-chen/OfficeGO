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
            string productId = CurrentProductId();

            bool available = AddonsSupportedByType();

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
            _visio.Text = "安装 Visio " + year;
            _project.Text = "安装 Project " + year;

            ScheduleFitWindow();
        }

        private void ScheduleFitWindow()
        {
            if (!IsHandleCreated)
            {
                // The first fit happens in Load, before the window is shown.
                return;
            }
            BeginInvoke(new Action(FitWindow));
        }

        /// <summary>
        /// Single source of DPI scaling for this form (AutoScaleMode = None).
        /// Widths/heights, table columns, margins, paddings and minimum size
        /// are all scaled once from their 96-DPI design values.
        /// </summary>
        private void ApplyDpiSizes()
        {
            float scale = DpiHelper.GetSystemDpi() / 96f;
            if (DeviceDpi > 0 && DeviceDpi / 96f > scale)
            {
                scale = DeviceDpi / 96f;
            }
            if (scale < 1f)
            {
                scale = 1f;
            }

            _dpiScale = scale;
            int Scale(int value)
            {
                return (int)Math.Round(value * scale);
            }

            ScaleControlMetrics(this, scale);
            MinimumSize = new Size(Scale(DesignMinWidth), Scale(DesignMinHeight));

            foreach (TableLayoutPanel grid in new[] { _table, _activationTable, _uninstallTable, _aboutTable })
            {
                if (grid != null)
                {
                    grid.ColumnStyles[0].Width = Scale(180);
                }
            }

            // Keep controls at their designed widths (scaled); stretching every
            // field to the window width left large empty areas.
            _product.Width = Scale(480);
            _language.Width = Scale(360);
            _extraLanguages.Width = Scale(480);
            _components.Width = Scale(480);
            _platform.Width = Scale(360);
            _arch.Width = Scale(360);
            _kind.Width = Scale(360);
            _type.Width = Scale(360);
            _channel.Width = Scale(360);
            _downloadMode.Width = Scale(360);
            _version.Width = Scale(220);
            _visioEdition.Width = Scale(150);
            _projectEdition.Width = Scale(150);
            _kmsHost.Width = Scale(240);
            _kmsPort.Width = Scale(80);
            _keyInput.Width = Scale(300);
            _keyList.Width = Scale(480);
            _keyList.Height = Scale(100);
            int keyColumn = MeasureColumnWidth(
                _keyList, new[] { "FXYTK-NJJ8C-GB6DW-3DYQT-6F7TH" }, Scale(200));
            if (keyColumn > Scale(260))
            {
                keyColumn = Scale(260);
            }
            _keyList.Columns[0].Width = keyColumn;
            _keyList.Columns[1].Width = Math.Max(Scale(140), Scale(480) - keyColumn - Scale(6));
            _keyStatus.MaximumSize = new Size(Scale(350), 0);
            if (_uninstallInfo != null)
            {
                _uninstallInfo.MaximumSize = new Size(Scale(480), 0);
            }

            foreach (TableLayoutPanel grid in new[] { _table, _activationTable, _uninstallTable, _aboutTable })
            {
                if (grid == null)
                {
                    continue;
                }
                // Mixed rows (KMS host/port, version + status + button) would
                // otherwise define a much wider column than the other controls.
                foreach (Control child in grid.Controls)
                {
                    if (grid.GetColumn(child) == 1 && child is FlowLayoutPanel)
                    {
                        child.MaximumSize = new Size(Scale(480), 0);
                    }
                }

                // Only the language label is long; let it wrap inside the fixed
                // 180px label column instead of widening the whole column.
                foreach (Control child in grid.Controls)
                {
                    if (grid.GetColumn(child) == 0 && child is Label)
                    {
                        child.MaximumSize = new Size(Scale(168), 0);
                    }
                }
            }

            // Whole rows only: a partial last row looks like clipped text.
            _extraLanguages.Height = Math.Max(Scale(90),
                _extraLanguages.ItemHeight * 6 + Scale(2));
            _components.Height = Math.Max(Scale(80),
                _components.ItemHeight * 4 + Scale(2));

            _extraLanguages.ColumnWidth = MeasureColumnWidth(
                _extraLanguages, LanguageCatalog.All, Scale(200));
            _components.ColumnWidth = Math.Max(
                MeasureColumnWidth(_components, AllComponents, Scale(120)),
                MeasureColumnWidth(_components, new[] { OnlyAddonsOption }, Scale(120)));

            // Design (compact) width: label column + widest control (480)
            // + table padding, all already scaled above. Avoids measuring
            // controls after the grid has stretched them to the window.
            _compactWidthInstall = (int)_table.ColumnStyles[0].Width + Scale(480) + _table.Padding.Horizontal;
            _compactWidthActivation = _activationTable == null ? 0
                : (int)_activationTable.ColumnStyles[0].Width + Scale(480) + _activationTable.Padding.Horizontal;
            _compactWidthUninstall = _uninstallTable == null ? 0
                : (int)_uninstallTable.ColumnStyles[0].Width + Scale(480) + _uninstallTable.Padding.Horizontal;
            _compactWidthAbout = _aboutTable == null ? 0
                : (int)_aboutTable.ColumnStyles[0].Width + Scale(480) + _aboutTable.Padding.Horizontal;
        }

        private void ScaleControlMetrics(Control parent, float scale)
        {
            foreach (Control child in parent.Controls)
            {
                Padding margin;
                if (!_designMargins.TryGetValue(child, out margin))
                {
                    margin = child.Margin;
                    _designMargins[child] = margin;
                }
                Padding padding;
                if (!_designPaddings.TryGetValue(child, out padding))
                {
                    padding = child.Padding;
                    _designPaddings[child] = padding;
                }
                child.Margin = ScalePadding(margin, scale);
                child.Padding = ScalePadding(padding, scale);
                ScaleControlMetrics(child, scale);
            }
        }

        private static Padding ScalePadding(Padding value, float scale)
        {
            return new Padding(
                (int)Math.Round(value.Left * scale),
                (int)Math.Round(value.Top * scale),
                (int)Math.Round(value.Right * scale),
                (int)Math.Round(value.Bottom * scale));
        }

        /// <summary>
        /// Compact width from the fixed control widths. List controls report
        /// their total multi-column preferred width, which must not widen the
        /// dialog, so width (not PreferredSize) is used for them.
        /// </summary>
        private int CompactTableWidth()
        {
            int width = CompactTableWidth(_table);
            int activation = CompactTableWidth(_activationTable);
            int uninstall = CompactTableWidth(_uninstallTable);
            if (activation > width) width = activation;
            if (uninstall > width) width = uninstall;
            return width;
        }

        private static int CompactTableWidth(TableLayoutPanel table)
        {
            if (table == null)
            {
                return 0;
            }

            int left = (int)table.ColumnStyles[0].Width;
            int right = 0;
            foreach (Control child in table.Controls)
            {
                if (table.GetColumn(child) != 1)
                {
                    continue;
                }
                int width = child.Width;
                if (child is FlowLayoutPanel && child.AutoSize)
                {
                    width = child.PreferredSize.Width;
                    if (child.MaximumSize.Width > 0 && width > child.MaximumSize.Width)
                    {
                        width = child.MaximumSize.Width;
                    }
                }
                if (width > right)
                {
                    right = width;
                }
            }
            return left + right + table.Padding.Horizontal;
        }

        /// <summary>
        /// Bottom bar height from its preferred (possibly wrapped) size. A
        /// docked AutoSize FlowLayoutPanel clips the last pixel row on some
        /// WinForms/Wine combinations, so size it explicitly.
        /// </summary>
        private void LayoutButtons(int width)
        {
            if (_buttons == null || _buttons.IsDisposed || width <= 0)
            {
                return;
            }
            int minimum = (int)Math.Round(48 * _dpiScale);
            int height = _buttons.GetPreferredSize(new Size(width, 0)).Height;
            _buttons.Height = Math.Max(minimum, height);
        }

        /// <summary>Fits the settings table to the scrollable area.</summary>
        private void LayoutTable()
        {
            LayoutOneTable(_table, _scroll);
            LayoutOneTable(_activationTable, _activationScroll);
            LayoutOneTable(_uninstallTable, _uninstallScroll);
            LayoutOneTable(_aboutTable, _aboutScroll);
        }

        private void LayoutOneTable(TableLayoutPanel table, Panel scroll)
        {
            if (table == null || table.IsDisposed ||
                scroll == null || scroll.IsDisposed)
            {
                return;
            }

            int available = scroll.ClientSize.Width;
            if (available <= 0)
            {
                return;
            }

            int minimum = CompactWidthFor(table);
            if (minimum <= 0)
            {
                minimum = CompactTableWidth(table);
            }

            int height = table.GetPreferredSize(new Size(minimum, 0)).Height;
            int width = Math.Max(minimum, available);
            if (height > scroll.ClientSize.Height && width > minimum)
            {
                // Leave room for the vertical scrollbar so it does not
                // trigger an unnecessary horizontal one.
                width = Math.Max(minimum,
                    available - SystemInformation.VerticalScrollBarWidth - 2);
            }
            if (table.Width != width)
            {
                table.Width = width;
            }

            height = table.GetPreferredSize(new Size(width, 0)).Height;
            if (table.Height != height)
            {
                table.Height = height;
            }

            // The design (compact) width is the horizontal extent; a narrow
            // window scrolls instead of squeezing the label column.
            scroll.AutoScrollMinSize = new Size(minimum, 0);
        }

        private int CompactWidthFor(TableLayoutPanel table)
        {
            if (table == _activationTable)
            {
                return _compactWidthActivation;
            }
            if (table == _uninstallTable)
            {
                return _compactWidthUninstall;
            }
            if (table == _aboutTable)
            {
                return _compactWidthAbout;
            }
            return _compactWidthInstall;
        }

        /// <summary>
        /// Grows the dialog to fit its rows and controls, capped by 90% of the
        /// current monitor's working area. Width is only grown automatically
        /// unless the user has resized the window themselves.
        /// </summary>
        private void FitWindow()
        {
            if (_table == null || _table.IsDisposed ||
                WindowState == FormWindowState.Maximized)
            {
                return;
            }

            LayoutTable();

            Rectangle work;
            try
            {
                work = Screen.FromControl(this).WorkingArea;
            }
            catch
            {
                work = new Rectangle(0, 0, 1024, 768);
            }

            int chromeWidth = Math.Max(0, Width - ClientSize.Width);
            int chromeHeight = Math.Max(0, Height - ClientSize.Height);
            int scrollbar = SystemInformation.VerticalScrollBarWidth + 2;

            int tabMargin = (int)Math.Round(8 * _dpiScale);
            int installCompact = _compactWidthInstall > 0
                ? _compactWidthInstall : CompactTableWidth(_table);
            int activationCompact = _activationTable == null ? 0
                : (_compactWidthActivation > 0
                    ? _compactWidthActivation : CompactTableWidth(_activationTable));
            int uninstallCompact = _uninstallTable == null ? 0
                : (_compactWidthUninstall > 0
                    ? _compactWidthUninstall : CompactTableWidth(_uninstallTable));
            int aboutCompact = _aboutTable == null ? 0
                : (_compactWidthAbout > 0
                    ? _compactWidthAbout : CompactTableWidth(_aboutTable));
            int compactWidth = Math.Max(Math.Max(installCompact, Math.Max(activationCompact, uninstallCompact)), aboutCompact);
            int preferredWidth = compactWidth + scrollbar + tabMargin;
            int maxWidth = Math.Max(480, (int)(work.Width * 0.9) - chromeWidth);
            int width = _userSized ? ClientSize.Width : preferredWidth;
            width = Math.Max(MinimumSize.Width, Math.Min(width, maxWidth));

            int installHeight = _table.GetPreferredSize(new Size(installCompact, 0)).Height;
            int activationHeight = _activationTable == null ? 0
                : _activationTable.GetPreferredSize(new Size(activationCompact, 0)).Height;
            int uninstallHeight = _uninstallTable == null ? 0
                : _uninstallTable.GetPreferredSize(new Size(uninstallCompact, 0)).Height;
            int aboutHeight = _aboutTable == null ? 0
                : _aboutTable.GetPreferredSize(new Size(aboutCompact, 0)).Height;

            LayoutButtons(width);
            int content = Math.Max(Math.Max(installHeight, Math.Max(activationHeight, uninstallHeight)), aboutHeight);
            int tabChrome = _tabs == null
                ? 0
                : _tabs.ItemSize.Height + (int)Math.Round(10 * _dpiScale);
            int quick = _quickBar == null ? 0 : _quickBar.PreferredSize.Height;
            int buttons = _buttons == null ? 0 : _buttons.Height;
            int maxHeight = Math.Max(320, (int)(work.Height * 0.9) - chromeHeight);
            int height = Math.Max(320, Math.Min(content + quick + buttons + tabChrome, maxHeight));

            if (ClientSize.Width != width || ClientSize.Height != height)
            {
                ClientSize = new Size(width, height);
            }
            LayoutTable();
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
    }
}
