using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace 公文排版.Services
{
    /// <summary>公文段落要素类型。</summary>
    public enum DocElementType
    {
        Empty,
        MainTitle,
        SubTitle,
        Addressee,
        Heading1,
        Heading2,
        Heading3,
        Heading4,
        Body,
        AttachmentNote,
        ClosingOrg,
        ClosingDate
    }

    /// <summary>解析后的单个段落要素。</summary>
    public class ParsedParagraph
    {
        public int Index { get; set; }
        public string RawText { get; set; }
        public string CleanText { get; set; }
        public DocElementType ElementType { get; set; }
        /// <summary>0 表示非标题；1~4 表示一至四级标题。</summary>
        public int HeadingLevel { get; set; }
        /// <summary>段内标题时为首个中文句号（含）之前的字符长度；否则为 -1。</summary>
        public int InlineHeadingLength { get; set; }
    }

    /// <summary>文档要素识别统计摘要。</summary>
    public class DocumentParseSummary
    {
        public int MainTitleCount { get; set; }
        public int SubTitleCount { get; set; }
        public int AddresseeCount { get; set; }
        public int Heading1Count { get; set; }
        public int Heading2Count { get; set; }
        public int Heading3Count { get; set; }
        public int Heading4Count { get; set; }
        public int InlineHeadingCount { get; set; }
        public int BodyCount { get; set; }
        public int AttachmentNoteCount { get; set; }
        public int ClosingOrgCount { get; set; }
        public int ClosingDateCount { get; set; }
        public int EmptyLineCount { get; set; }
        public int SoftBreakCount { get; set; }
        public int EnglishPunctuationCount { get; set; }

        public int TotalHeadingCount
        {
            get { return Heading1Count + Heading2Count + Heading3Count + Heading4Count; }
        }

        public int ClosingCount
        {
            get { return ClosingOrgCount + ClosingDateCount; }
        }
    }

    /// <summary>
    /// Task B1 纯逻辑公文要素识别引擎：与 Word COM 完全解耦，便于离线准确率验证。
    /// </summary>
    public static class DocumentParser
    {
        private static readonly Regex DocKeywordRegex = new Regex(
            @"(通知|请示|报告|函|意见|决定|方案|批复|通报|纪要|公告|通告|管理办法|规定|办法|细则|决议|命令|公报)$",
            RegexOptions.Compiled);

        private static readonly Regex WrappedLineRegex = new Regex(
            @"^[（(].+[）)]$", RegexOptions.Compiled);

        private static readonly Regex AttachmentStartRegex = new Regex(
            @"^附件\s*[0-9０-９一二三四五六七八九十]*\s*[：:]", RegexOptions.Compiled);

        private static readonly Regex AttachmentItemRegex = new Regex(
            @"^(?:\d+\s*[.．、]|[（(]\d+[）)]|[（(][一二三四五六七八九十]+[）)])", RegexOptions.Compiled);

        private static readonly Regex DateRegex = new Regex(
            @"^(?:\d{4}年\d{1,2}月\d{1,2}日|[一二三四五六七八九〇零]{4}年[一二三四五六七八九十]{1,2}月[一二三四五六七八九十]{1,3}日)$",
            RegexOptions.Compiled);

        private static readonly Regex EnglishPunctuationRegex = new Regex(
            @"[,;?!:()]|(?<!\d)\.(?!\d)", RegexOptions.Compiled);

        /// <summary>解析段落文本列表（保留原始 0-based 索引）。</summary>
        public static List<ParsedParagraph> ParseLines(IList<string> lines)
        {
            List<ParsedParagraph> result = new List<ParsedParagraph>();
            if (lines == null) return result;

            int count = lines.Count;
            for (int i = 0; i < count; i++)
            {
                string raw = lines[i] ?? string.Empty;
                ParsedParagraph item = new ParsedParagraph();
                item.Index = i;
                item.RawText = raw;
                item.CleanText = NormalizeLine(raw);
                item.ElementType = item.CleanText.Length == 0 ? DocElementType.Empty : DocElementType.Body;
                item.HeadingLevel = 0;
                item.InlineHeadingLength = -1;
                result.Add(item);
            }

            if (count == 0) return result;

            // ---------- 1. 主标题 / 副标题 / 主送机关 ----------
            int pos = FindNextNonEmpty(result, 0);
            if (pos >= 0 && IsMainTitleCandidate(result[pos].CleanText))
            {
                result[pos].ElementType = DocElementType.MainTitle;
                int frontEnd = pos;

                // 折行主标题：最多 2 行
                if (!EndsWithDocKeyword(result[pos].CleanText))
                {
                    int next = FindNextNonEmpty(result, pos + 1);
                    if (next >= 0 && IsTitleContinuation(result[next].CleanText))
                    {
                        result[next].ElementType = DocElementType.MainTitle;
                        frontEnd = next;
                    }
                }

                // 副标题：紧随标题之后，以 —— / -- 开头或整行被括号包裹
                int sub = FindNextNonEmpty(result, frontEnd + 1);
                if (sub >= 0 && IsSubTitleLine(result[sub].CleanText))
                {
                    result[sub].ElementType = DocElementType.SubTitle;
                    frontEnd = sub;

                    int sub2 = FindNextNonEmpty(result, frontEnd + 1);
                    if (sub2 >= 0 && IsSubTitleLine(result[sub2].CleanText))
                    {
                        result[sub2].ElementType = DocElementType.SubTitle;
                        frontEnd = sub2;
                    }
                }

                // 主送机关：标题（及副标题）之后、正文/标题之前，以冒号结尾的非序号短段
                int addressee = FindNextNonEmpty(result, frontEnd + 1);
                while (addressee >= 0 && IsAddresseeLine(result[addressee].CleanText))
                {
                    result[addressee].ElementType = DocElementType.Addressee;
                    frontEnd = addressee;
                    addressee = FindNextNonEmpty(result, frontEnd + 1);
                }
            }

            // ---------- 2. 附件说明 / 标题 1~4 / 正文 ----------
            bool inAttachmentList = false;
            for (int i = 0; i < count; i++)
            {
                ParsedParagraph item = result[i];
                if (item.ElementType != DocElementType.Body) continue;

                string text = item.CleanText;

                if (IsAttachmentStart(text))
                {
                    item.ElementType = DocElementType.AttachmentNote;
                    inAttachmentList = true;
                    continue;
                }

                if (inAttachmentList)
                {
                    if (IsAttachmentItem(text))
                    {
                        item.ElementType = DocElementType.AttachmentNote;
                        continue;
                    }
                    // 非编号非空段落：附件列表结束
                    inAttachmentList = false;
                }

                int level = TitleNumberingHelper.DetectHeadingLevel(text);
                if (level >= 1 && level <= 4)
                {
                    item.ElementType = HeadingTypeOf(level);
                    item.HeadingLevel = level;
                    int inlineLen = TitleNumberingHelper.FindInlineHeadingLength(text);
                    item.InlineHeadingLength = inlineLen > 0 ? inlineLen : -1;
                }
                else
                {
                    item.ElementType = DocElementType.Body;
                    item.HeadingLevel = 0;
                    item.InlineHeadingLength = -1;
                }
            }

            // ---------- 3. 成文日期 ----------
            for (int i = 0; i < count; i++)
            {
                ParsedParagraph item = result[i];
                if (item.ElementType != DocElementType.Body) continue;
                if (IsDateText(item.CleanText))
                {
                    item.ElementType = DocElementType.ClosingDate;
                }
            }

            // ---------- 4. 落款机关（紧邻成文日期上方连续 1~3 个非空短段） ----------
            for (int i = 0; i < count; i++)
            {
                if (result[i].ElementType != DocElementType.ClosingDate) continue;
                int marked = 0;
                int j = i - 1;
                while (j >= 0 && marked < 3)
                {
                    ParsedParagraph prev = result[j];
                    if (prev.ElementType == DocElementType.Empty)
                    {
                        j--;
                        continue;
                    }
                    if (prev.ElementType != DocElementType.Body) break;
                    if (!IsClosingOrgCandidate(prev.CleanText)) break;
                    prev.ElementType = DocElementType.ClosingOrg;
                    marked++;
                    j--;
                }
            }

            return result;
        }

        /// <summary>汇总识别统计。</summary>
        public static DocumentParseSummary Summarize(IList<ParsedParagraph> items)
        {
            DocumentParseSummary summary = new DocumentParseSummary();
            if (items == null) return summary;

            for (int i = 0; i < items.Count; i++)
            {
                ParsedParagraph item = items[i];
                if (item == null) continue;

                summary.SoftBreakCount += CountSoftBreaks(item.RawText);

                if (item.InlineHeadingLength > 0) summary.InlineHeadingCount++;

                switch (item.ElementType)
                {
                    case DocElementType.Empty:
                        summary.EmptyLineCount++;
                        break;
                    case DocElementType.MainTitle:
                        summary.MainTitleCount++;
                        break;
                    case DocElementType.SubTitle:
                        summary.SubTitleCount++;
                        break;
                    case DocElementType.Addressee:
                        summary.AddresseeCount++;
                        break;
                    case DocElementType.Heading1:
                        summary.Heading1Count++;
                        break;
                    case DocElementType.Heading2:
                        summary.Heading2Count++;
                        break;
                    case DocElementType.Heading3:
                        summary.Heading3Count++;
                        break;
                    case DocElementType.Heading4:
                        summary.Heading4Count++;
                        break;
                    case DocElementType.Body:
                        summary.BodyCount++;
                        break;
                    case DocElementType.AttachmentNote:
                        summary.AttachmentNoteCount++;
                        break;
                    case DocElementType.ClosingOrg:
                        summary.ClosingOrgCount++;
                        break;
                    case DocElementType.ClosingDate:
                        summary.ClosingDateCount++;
                        break;
                }

                if (item.ElementType != DocElementType.Empty)
                {
                    summary.EnglishPunctuationCount += CountEnglishPunctuation(item.CleanText, item.ElementType);
                }
            }

            return summary;
        }

        #region 内部规则

        private static string NormalizeLine(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return string.Empty;
            string text = raw.Replace("\v", string.Empty).Replace("\u000b", string.Empty).Replace("\u000c", string.Empty);
            return text.Trim(' ', '\u3000', '\t', '\r', '\n', '\u00a0', '\a');
        }

        private static int FindNextNonEmpty(IList<ParsedParagraph> items, int start)
        {
            for (int i = start; i < items.Count; i++)
            {
                if (items[i].ElementType != DocElementType.Empty && items[i].CleanText.Length > 0)
                {
                    return i;
                }
            }
            return -1;
        }

        private static bool EndsWithDocKeyword(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            return DocKeywordRegex.IsMatch(text);
        }

        private static bool IsMainTitleCandidate(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            if (text.Length > 120) return false;
            if (TitleNumberingHelper.DetectHeadingLevel(text) > 0) return false;
            if (IsAttachmentStart(text)) return false;
            if (IsDateText(text)) return false;
            if (IsSubTitleLine(text)) return false;
            if (EndsWithHardStopPunctuation(text)) return false;
            return true;
        }

        private static bool IsTitleContinuation(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            if (text.Length > 40) return false;
            if (TitleNumberingHelper.DetectHeadingLevel(text) > 0) return false;
            if (IsSubTitleLine(text)) return false;
            if (IsAttachmentStart(text)) return false;
            if (IsDateText(text)) return false;
            if (text.IndexOf('：') >= 0 || text.IndexOf(':') >= 0) return false;
            if (EndsWithHardStopPunctuation(text)) return false;
            if (EndsWithDocKeyword(text)) return true;
            return text.Length >= 4 && text.Length <= 25;
        }

        private static bool EndsWithHardStopPunctuation(string text)
        {
            if (string.IsNullOrEmpty(text)) return true;
            char last = text[text.Length - 1];
            return last == '。' || last == '；' || last == '，' || last == '、' || last == '：' || last == ':' ||
                   last == ';' || last == ',' || last == '.' || last == '!' || last == '?' ||
                   last == '！' || last == '？';
        }

        private static bool IsSubTitleLine(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            if (text.Length > 50) return false;
            if (text.StartsWith("——") || text.StartsWith("--") || text.StartsWith("－－")) return true;
            if (WrappedLineRegex.IsMatch(text)) return true;
            return false;
        }

        private static bool IsAddresseeLine(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            if (text.Length > 80) return false;
            if (!(text.EndsWith("：") || text.EndsWith(":"))) return false;
            if (IsAttachmentStart(text)) return false;
            if (TitleNumberingHelper.DetectHeadingLevel(text) > 0) return false;
            if (text.IndexOf('。') >= 0 || text.IndexOf('；') >= 0 || text.IndexOf('！') >= 0 || text.IndexOf('？') >= 0) return false;
            if (text.IndexOf("如下") >= 0) return false;
            if (text.StartsWith("现将") || text.StartsWith("现就") || text.StartsWith("根据") || text.StartsWith("依据") ||
                text.StartsWith("按照") || text.StartsWith("为了") || text.StartsWith("特此") || text.StartsWith("请") ||
                text.StartsWith("抄送") || text.StartsWith("印发") || text.StartsWith("主题词")) return false;

            int colonCount = 0;
            for (int i = 0; i < text.Length; i++)
            {
                if (text[i] == '：' || text[i] == ':') colonCount++;
            }
            return colonCount == 1;
        }

        private static bool IsAttachmentStart(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            return AttachmentStartRegex.IsMatch(text);
        }

        private static bool IsAttachmentItem(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            return AttachmentItemRegex.IsMatch(text);
        }

        private static bool IsDateText(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            return DateRegex.IsMatch(text);
        }

        private static bool IsClosingOrgCandidate(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            if (text.Length > 30) return false;
            if (TitleNumberingHelper.DetectHeadingLevel(text) > 0) return false;
            if (IsDateText(text)) return false;
            if (IsAttachmentStart(text) || text.IndexOf("附件") >= 0) return false;
            if (text.StartsWith("（") || text.StartsWith("(") || text.StartsWith("——") || text.StartsWith("--")) return false;
            if (text.EndsWith("：") || text.EndsWith(":")) return false;

            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if (c == '。' || c == '，' || c == ',' || c == '；' || c == ';' || c == '！' || c == '!' ||
                    c == '？' || c == '?' || c == '：' || c == ':' || c == '、' ||
                    c == '（' || c == '(' || c == '）' || c == ')')
                {
                    return false;
                }
            }
            return true;
        }

        private static DocElementType HeadingTypeOf(int level)
        {
            switch (level)
            {
                case 1: return DocElementType.Heading1;
                case 2: return DocElementType.Heading2;
                case 3: return DocElementType.Heading3;
                case 4: return DocElementType.Heading4;
                default: return DocElementType.Body;
            }
        }

        private static int CountSoftBreaks(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return 0;
            int count = 0;
            for (int i = 0; i < raw.Length; i++)
            {
                if (raw[i] == '\v' || raw[i] == '\u000b') count++;
            }
            return count;
        }

        private static int CountEnglishPunctuation(string text, DocElementType type)
        {
            if (string.IsNullOrEmpty(text)) return 0;
            string scan = text;
            if (type == DocElementType.Heading1 || type == DocElementType.Heading2 ||
                type == DocElementType.Heading3 || type == DocElementType.Heading4)
            {
                int prefixLen = TitleNumberingHelper.GetExistingPrefixLength(text);
                if (prefixLen > 0 && prefixLen < text.Length)
                {
                    scan = text.Substring(prefixLen);
                }
            }
            return EnglishPunctuationRegex.Matches(scan).Count;
        }

        #endregion
    }
}
