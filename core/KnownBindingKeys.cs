using System.Collections.Generic;

namespace OfficeInstaller.Core
{
    /// <summary>
    /// Keys that Microsoft issues for redemption/binding rather than for
    /// OSPP installation. Their group id is not part of the public Office
    /// pkeyconfig, so they are listed explicitly once confirmed.
    /// </summary>
    public sealed class BindingKeyInfo
    {
        public string ProductId;
        public string ProductName;
        public string Note;
    }

    public static class KnownBindingKeys
    {
        private static readonly Dictionary<int, BindingKeyInfo> Map =
            new Dictionary<int, BindingKeyInfo>
            {
                {
                    5132,
                    new BindingKeyInfo
                    {
                        ProductId = "HomeBusiness2024Retail",
                        ProductName = "Office 小型企业版 2024",
                        Note = "这是 Office 2024 家庭与商业版（Home & Business）的绑定密钥。" +
                               "请到 setup.office.com 兑换并绑定 Microsoft 账户。" +
                               "仍可继续安装所选产品，安装后登录该账户即可激活；本工具不会把密钥写入 OSPP。"
                    }
                }
            };

        public static bool TryGet(int group, out BindingKeyInfo info)
        {
            return Map.TryGetValue(group, out info);
        }
    }
}
