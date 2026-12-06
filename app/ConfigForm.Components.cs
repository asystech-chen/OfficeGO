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
        private void RebuildComponents(List<string> excluded)
        {
            ProductEntry entry = CurrentProduct();
            _components.ColumnWidth = MeasureColumnWidth(_components, AllComponents, 120);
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
    }
}
