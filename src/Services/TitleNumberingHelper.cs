using System;
using System.Text;
using System.Text.RegularExpressions;

namespace 公文排版.Services
{
    public static class TitleNumberingHelper
    {
        private static readonly string[] Digits = { "零", "一", "二", "三", "四", "五", "六", "七", "八", "九" };

        private static readonly Regex PrefixRegex = new Regex(
            @"^[\s\u3000]*(?:[一二三四五六七八九十百]+[、.．]|[（(][一二三四五六七八九十百]+[）)][、.．]?|\d+[.．、]|[（(]\d+[）)][、.．]?)[\s\u3000]*",
            RegexOptions.Compiled);

        private static readonly Regex Level1Regex = new Regex(@"^[\s\u3000]*[一二三四五六七八九十百]+[、.．]", RegexOptions.Compiled);
        private static readonly Regex Level2Regex = new Regex(@"^[\s\u3000]*[（(][一二三四五六七八九十百]+[）)]", RegexOptions.Compiled);
        private static readonly Regex Level3Regex = new Regex(@"^[\s\u3000]*\d+[.．、]", RegexOptions.Compiled);
        private static readonly Regex Level4Regex = new Regex(@"^[\s\u3000]*[（(]\d+[）)]", RegexOptions.Compiled);

        public static string ToChineseNumber(int value)
        {
            if (value <= 0) return "一";
            if (value < 10) return Digits[value];
            if (value < 20) return value == 10 ? "十" : "十" + Digits[value % 10];
            if (value < 100)
            {
                int tens = value / 10;
                int ones = value % 10;
                return Digits[tens] + "十" + (ones == 0 ? string.Empty : Digits[ones]);
            }
            if (value < 1000)
            {
                int hundreds = value / 100;
                int remainder = value % 100;
                StringBuilder sb = new StringBuilder();
                sb.Append(Digits[hundreds]).Append("百");
                if (remainder == 0) return sb.ToString();
                if (remainder < 10)
                {
                    sb.Append("零").Append(Digits[remainder]);
                }
                else if (remainder < 20)
                {
                    sb.Append("一十");
                    if (remainder % 10 != 0) sb.Append(Digits[remainder % 10]);
                }
                else
                {
                    sb.Append(ToChineseNumber(remainder));
                }
                return sb.ToString();
            }
            return value.ToString();
        }

        /// <summary>
        /// 按 GB/T 9704—2012 条款 7.3.3 生成标准结构层次序数前缀。
        /// 注意三级标题点号严格为半角 U+002E ('.')。
        /// </summary>
        public static string FormatPrefix(int level, int index)
        {
            if (index <= 0) index = 1;
            switch (level)
            {
                case 1:
                    return ToChineseNumber(index) + "、";
                case 2:
                    return "（" + ToChineseNumber(index) + "）";
                case 3:
                    return index.ToString() + ".";
                case 4:
                    return "（" + index.ToString() + "）";
                default:
                    return string.Empty;
            }
        }

        public static int GetExistingPrefixLength(string text)
        {
            if (string.IsNullOrEmpty(text)) return 0;
            Match m = PrefixRegex.Match(text);
            return m.Success ? m.Length : 0;
        }

        public static int DetectHeadingLevel(string text)
        {
            if (string.IsNullOrEmpty(text)) return 0;
            if (Level1Regex.IsMatch(text)) return 1;
            if (Level2Regex.IsMatch(text)) return 2;
            if (Level3Regex.IsMatch(text)) return 3;
            if (Level4Regex.IsMatch(text)) return 4;
            return 0;
        }

        /// <summary>
        /// 识别段内标题长度（含首个中文句号 '。'）。若不构成“段内标题 + 正文”，返回 -1。
        /// </summary>
        public static int FindInlineHeadingLength(string textWithoutTrailingCr, int maxHeadingChars = 60)
        {
            if (string.IsNullOrEmpty(textWithoutTrailingCr)) return -1;
            int periodIndex = textWithoutTrailingCr.IndexOf('。');
            if (periodIndex <= 0) return -1;
            if (periodIndex + 1 > maxHeadingChars) return -1;
            if (periodIndex + 1 >= textWithoutTrailingCr.Length) return -1;

            string after = textWithoutTrailingCr.Substring(periodIndex + 1).Trim();
            return after.Length > 0 ? periodIndex + 1 : -1;
        }
    }
}
