using System.Globalization;
using System.Text;

namespace CsvTool.Core
{
    /// <summary>
    /// Makes untrusted text safe for terminal output. Every unsafe character is
    /// replaced by exactly one U+FFFD so column widths stay the same.
    /// Mirrors isUnsafeRune in pvc (textutil.go).
    /// </summary>
    public static class TextSanitizer
    {
        private const char Replacement = '�';

        public static string Sanitize(string? text)
        {
            if (string.IsNullOrEmpty(text)) return text ?? "";

            StringBuilder? sb = null;
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                bool unsafeChar;
                int extra = 0; // additional UTF-16 units consumed by this character

                if (char.IsHighSurrogate(c) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]))
                {
                    var rune = new Rune(c, text[i + 1]);
                    unsafeChar = IsUnsafe(rune);
                    extra = 1;
                }
                else if (char.IsSurrogate(c))
                {
                    unsafeChar = true; // lone surrogate: invalid text
                }
                else
                {
                    unsafeChar = IsUnsafe(new Rune(c));
                }

                if (unsafeChar && sb == null)
                {
                    sb = new StringBuilder(text.Length);
                    sb.Append(text, 0, i);
                }

                if (sb != null)
                {
                    if (unsafeChar) sb.Append(Replacement);
                    else sb.Append(text, i, 1 + extra);
                }
                i += extra;
            }
            return sb == null ? text : sb.ToString();
        }

        private static bool IsUnsafe(Rune r)
        {
            int v = r.Value;
            // C0, DEL, C1 (including ESC)
            if (v <= 0x1F || (v >= 0x7F && v <= 0x9F)) return true;
            // line and paragraph separator
            if (v == 0x2028 || v == 0x2029) return true;
            // bidi controls
            if (v == 0x061C || v == 0x200E || v == 0x200F) return true;
            if ((v >= 0x202A && v <= 0x202E) || (v >= 0x2066 && v <= 0x2069)) return true;
            // other format characters (zero-width, BOM, ...), like pvc
            return Rune.GetUnicodeCategory(r) == UnicodeCategory.Format;
        }
    }
}
