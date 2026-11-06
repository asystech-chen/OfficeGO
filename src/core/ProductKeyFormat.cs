using System;
using System.Text;

namespace OfficeInstaller.Core
{
    /// <summary>
    /// Formatting rules shared by every place that accepts a product key.
    /// Office keys are 25 characters from the base-24 alphabet plus the
    /// single `N` marker; typing and pasting is normalised to
    /// <c>XXXXX-XXXXX-XXXXX-XXXXX-XXXXX</c>.
    /// </summary>
    public static class ProductKeyFormat
    {
        public const int KeyLength = 25;

        /// <summary>Base-24 alphabet used by Microsoft product keys (no A/E/I/L/O/S/U/Z).</summary>
        public const string Alphabet = "BCDFGHJKMPQRTVWXY2346789";

        /// <summary>Length of the canonical dashed form: 25 letters plus 4 dashes.</summary>
        public const int FormattedLength = KeyLength + 4;

        public static bool IsKeyChar(char value)
        {
            char upper = char.ToUpperInvariant(value);
            return upper == 'N' || Alphabet.IndexOf(upper) >= 0;
        }

        /// <summary>
        /// Rewrites arbitrary clipboard text into the canonical form. Invalid
        /// characters and anything past 25 key characters are dropped; the
        /// caller decides whether that is an error.
        /// </summary>
        public static string Format(string text, out int caret, out bool hadInvalid, out bool hadOverflow)
        {
            return Format(text, text == null ? 0 : text.Length, out caret, out hadInvalid, out hadOverflow);
        }

        /// <summary>Formatting variant that keeps the caret in place while typing.</summary>
        public static string Format(string text, int caretPosition, out int newCaret,
            out bool hadInvalid, out bool hadOverflow)
        {
            hadInvalid = false;
            hadOverflow = false;
            newCaret = 0;
            if (string.IsNullOrEmpty(text))
            {
                return string.Empty;
            }

            if (caretPosition < 0) caretPosition = 0;
            if (caretPosition > text.Length) caretPosition = text.Length;

            StringBuilder digits = new StringBuilder(KeyLength);
            int caretDigits = 0;
            for (int i = 0; i < text.Length; i++)
            {
                char raw = text[i];
                char c = char.ToUpperInvariant(raw);
                bool separator = c == '-' || char.IsWhiteSpace(c);
                bool valid = !separator && IsKeyChar(c);

                if (i < caretPosition && (separator || valid))
                {
                    caretDigits++;
                }

                if (separator)
                {
                    continue;
                }
                if (!valid)
                {
                    hadInvalid = true;
                    continue;
                }
                if (digits.Length >= KeyLength)
                {
                    hadOverflow = true;
                    continue;
                }
                digits.Append(c);
            }

            if (caretDigits > digits.Length)
            {
                caretDigits = digits.Length;
            }

            StringBuilder result = new StringBuilder(FormattedLength);
            int seenDigits = 0;
            for (int i = 0; i < digits.Length; i++)
            {
                if (i > 0 && i % 5 == 0)
                {
                    if (seenDigits == caretDigits)
                    {
                        newCaret = result.Length;
                    }
                    result.Append('-');
                }
                if (seenDigits == caretDigits)
                {
                    newCaret = result.Length;
                }
                result.Append(digits[i]);
                seenDigits++;
            }
            if (seenDigits == caretDigits)
            {
                newCaret = result.Length;
            }
            return result.ToString();
        }

        /// <summary>Canonical dashed form of the 25 key characters.</summary>
        public static string FormatDigits(string digits)
        {
            if (string.IsNullOrEmpty(digits))
            {
                return string.Empty;
            }
            StringBuilder result = new StringBuilder(FormattedLength);
            for (int i = 0; i < digits.Length; i++)
            {
                if (i > 0 && i % 5 == 0)
                {
                    result.Append('-');
                }
                result.Append(digits[i]);
            }
            return result.ToString();
        }

        /// <summary>Uppercase, strip separators, keep only key characters.</summary>
        public static string DigitsOf(string text)
        {
            int caret;
            bool hadInvalid;
            bool hadOverflow;
            string formatted = Format(text, out caret, out hadInvalid, out hadOverflow);
            return formatted.Replace("-", string.Empty);
        }

        /// <summary>
        /// Validates a key typed by the user. Returns a user-facing message
        /// describing the first problem, or <c>null</c> when the key is
        /// syntactically usable (the checksum is checked separately).
        /// </summary>
        public static string Validate(string text, out string canonical, out string digits)
        {
            canonical = string.Empty;
            digits = string.Empty;
            if (string.IsNullOrWhiteSpace(text))
            {
                return "请输入 25 位产品密钥。";
            }

            int caret;
            bool hadInvalid;
            bool hadOverflow;
            string formatted = Format(text, out caret, out hadInvalid, out hadOverflow);
            digits = formatted.Replace("-", string.Empty);
            canonical = formatted;

            if (hadInvalid)
            {
                return "密钥包含无效字符。密钥只会使用字母 B C D F G H J K M P Q R T V W X Y 和数字 2~9（外加一个 N）。";
            }
            if (hadOverflow)
            {
                return "密钥超过 25 位，请检查是否粘贴了多余内容。";
            }
            if (digits.Length != KeyLength)
            {
                return "密钥应为 25 位（5 组、每组 5 位），当前为 " + digits.Length + " 位。";
            }

            int firstN = digits.IndexOf('N');
            if (firstN < 0)
            {
                return "不是有效的 Office 密钥（缺少 N 标记）。";
            }
            if (digits.IndexOf('N', firstN + 1) >= 0)
            {
                return "密钥中出现了多个 N，请检查是否粘贴错误。";
            }
            return null;
        }
    }
}
