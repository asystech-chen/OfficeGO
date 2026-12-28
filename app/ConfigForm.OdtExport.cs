using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Windows.Forms;
using OfficeInstaller.Core;

namespace OfficeInstaller
{
    public sealed partial class ConfigForm
    {
        private void ExportOdtConfig()
        {
            if (!ValidateComponents())
            {
                return;
            }

            InstallConfig config = BuildConfig();
            RunPinVersion(config);

            List<string> unsupported;
            string xml = OdtConfig.Build(config, out unsupported);
            if (unsupported.Count > 0)
            {
                string list = "- " + string.Join("\r\n- ", unsupported.ToArray());
                DialogResult answer = MessageBox.Show(this,
                    "以下配置项不受 ODT 配置支持或已做降级处理：\r\n\r\n" + list +
                    "\r\n\r\n是否仍然继续导出 ODT 配置？",
                    "导出 ODT 配置", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                if (answer != DialogResult.Yes)
                {
                    return;
                }
            }

            using (SaveFileDialog dialog = new SaveFileDialog())
            {
                dialog.Title = "导出 ODT 配置";
                dialog.Filter = "ODT 配置文件 (*.xml)|*.xml";
                dialog.FileName = "configuration.xml";
                try
                {
                    string dir = !string.IsNullOrEmpty(SavePath)
                        ? Path.GetDirectoryName(SavePath)
                        : Paths.ExeDirectory;
                    if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir))
                    {
                        dialog.InitialDirectory = dir;
                    }
                }
                catch
                {
                    // Ignore initial directory failures.
                }
                if (dialog.ShowDialog(this) != DialogResult.OK)
                {
                    return;
                }

                try
                {
                    File.WriteAllText(dialog.FileName, xml, new UTF8Encoding(false));
                    MessageBox.Show(this,
                        "ODT 配置已导出：\r\n" + dialog.FileName + "\r\n\r\n" +
                        "使用方法：\r\n" +
                        "1. 从微软下载 Office Deployment Tool（setup.exe）。\r\n" +
                        "2. 把 configuration.xml 和 setup.exe 放在同一目录。\r\n" +
                        "3. 运行：setup.exe /configure configuration.xml\r\n\r\n" +
                        "注意：ODT 配置只包含安装设置，不包含 OfficeGO 的产品密钥、KMS 主机与下载参数。",
                        "导出 ODT 配置", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "导出 ODT 配置失败：\r\n" + ex.Message,
                        "导出 ODT 配置", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }
    }
}
