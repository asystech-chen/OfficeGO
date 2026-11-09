using System;
using System.Security.Cryptography;
using System.Text;

namespace OfficeInstaller.Core
{
    /// <summary>
    /// Obfuscates secrets stored in the INI file. A fixed key is embedded in
    /// the binary, so this only prevents the value from being readable at a
    /// glance; it is not a substitute for real secret protection.
    /// </summary>
    public static class SecretProtector
    {
        public const string Prefix = "enc1:";

        private static readonly byte[] KeyBytes = DeriveKey();

        public static bool IsProtected(string value)
        {
            return !string.IsNullOrEmpty(value) &&
                   value.StartsWith(Prefix, StringComparison.Ordinal);
        }

        public static string Protect(string plain)
        {
            if (string.IsNullOrEmpty(plain))
            {
                return string.Empty;
            }

            using (Aes aes = Aes.Create())
            {
                aes.Key = KeyBytes;
                aes.Mode = CipherMode.CBC;
                aes.Padding = PaddingMode.PKCS7;
                aes.GenerateIV();
                byte[] iv = aes.IV;

                using (ICryptoTransform encryptor = aes.CreateEncryptor())
                {
                    byte[] data = Encoding.UTF8.GetBytes(plain);
                    byte[] cipher = encryptor.TransformFinalBlock(data, 0, data.Length);
                    byte[] payload = new byte[iv.Length + cipher.Length];
                    Buffer.BlockCopy(iv, 0, payload, 0, iv.Length);
                    Buffer.BlockCopy(cipher, 0, payload, iv.Length, cipher.Length);
                    return Prefix + Convert.ToBase64String(payload);
                }
            }
        }

        /// <summary>
        /// Returns false only when the value looks encrypted but cannot be
        /// decoded; legacy plaintext values are passed through unchanged.
        /// </summary>
        public static bool TryUnprotect(string stored, out string plain)
        {
            plain = stored;
            if (string.IsNullOrEmpty(stored))
            {
                return true;
            }
            if (!IsProtected(stored))
            {
                return true;
            }

            try
            {
                byte[] payload = Convert.FromBase64String(stored.Substring(Prefix.Length));
                if (payload.Length <= 16)
                {
                    plain = string.Empty;
                    return false;
                }

                byte[] iv = new byte[16];
                Buffer.BlockCopy(payload, 0, iv, 0, 16);
                byte[] cipher = new byte[payload.Length - 16];
                Buffer.BlockCopy(payload, 16, cipher, 0, cipher.Length);

                using (Aes aes = Aes.Create())
                {
                    aes.Key = KeyBytes;
                    aes.Mode = CipherMode.CBC;
                    aes.Padding = PaddingMode.PKCS7;
                    aes.IV = iv;
                    using (ICryptoTransform decryptor = aes.CreateDecryptor())
                    {
                        byte[] data = decryptor.TransformFinalBlock(cipher, 0, cipher.Length);
                        plain = Encoding.UTF8.GetString(data);
                    }
                }
                return true;
            }
            catch
            {
                plain = string.Empty;
                return false;
            }
        }

        private static byte[] DeriveKey()
        {
            using (SHA256 sha = SHA256.Create())
            {
                return sha.ComputeHash(Encoding.UTF8.GetBytes(
                    "OfficeGO/2026/inifile/activation-key"));
            }
        }
    }
}
