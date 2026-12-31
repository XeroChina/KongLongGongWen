using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Text;
using System.Windows.Forms;
using MSWord = Microsoft.Office.Interop.Word;
using 公文排版.Models;

namespace 公文排版.Services
{
    /// <summary>一键智能排版可选项（默认全部开启）。</summary>
    public class AutoFormatOptions
    {
        public bool ApplyPageSetup { get; set; }
        public bool RemoveEmptyLines { get; set; }
        public bool NormalizeLineBreaks { get; set; }
        public bool ConvertEnglishPunctuation { get; set; }
        public bool UnifyLatinFont { get; set; }
        public bool ApplyElementStyles { get; set; }

        public AutoFormatOptions()
        {
            ApplyPageSetup = true;
            RemoveEmptyLines = true;
            NormalizeLineBreaks = true;
            ConvertEnglishPunctuation = true;
            UnifyLatinFont = true;
            ApplyElementStyles = true;
        }
    }

    /// <summary>
    /// Task B1 一键全文智能排版执行引擎：预览识别摘要 → 清理 → 页面设置 → 要素样式 → 西文字体统一。
    /// 全部修改包裹在单次 WordTransaction.Run 中，确保一步 Ctrl+Z 完整撤销。
    /// </summary>
    public static class AutoFormatService
    {
        private const string DefaultLatinFont = "Times New Roman";

        /// <summary>解析当前文档、弹出预览窗体，用户确认后执行一键排版。</summary>
        public static void PreviewAndFormat(MSWord.Application app, FormatPreset preset, Action<MSWord.Range, FontSpec, FormatPreset> applyFontSpecAction)
        {
            if (app == null) return;
            if (app.Documents.Count == 0) return;

            if (preset == null) preset = FormatPreset.CreateAgencyPracticeDefault();
            preset.EnsureDefaults();

            MSWord.Document doc = app.ActiveDocument;
            List<MSWord.Paragraph> paragraphs = new List<MSWord.Paragraph>();
            List<string> lines = new List<string>();
            CollectNonTableParagraphs(doc, paragraphs, lines);

            List<ParsedParagraph> parsed = DocumentParser.ParseLines(lines);
            DocumentParseSummary summary = DocumentParser.Summarize(parsed);

            AutoFormatOptions options = new AutoFormatOptions();
            using (frmAutoFormatPreview dialog = new frmAutoFormatPreview(preset.DisplayName, summary, options))
            {
                if (dialog.ShowDialog() != DialogResult.OK) return;
                options = dialog.Options ?? options;
            }

            Execute(app, preset, options, applyFontSpecAction);
        }

        /// <summary>执行一键智能排版（全部步骤在单次 WordTransaction.Run 中完成）。</summary>
        public static void Execute(MSWord.Application app, FormatPreset preset, AutoFormatOptions options, Action<MSWord.Range, FontSpec, FormatPreset> applyFontSpecAction)
        {
            if (app == null) return;
            if (app.Documents.Count == 0) return;

            if (preset == null) preset = FormatPreset.CreateAgencyPracticeDefault();
            preset.EnsureDefaults();
            if (options == null) options = new AutoFormatOptions();

            WordTransaction.Run(app, "一键智能排版", delegate
            {
                MSWord.Document doc = app.ActiveDocument;

                // ---------- 步骤 A：清理 ----------
                if (options.NormalizeLineBreaks)
                {
                    NormalizeSoftLineBreaks(doc);
                    TrimParagraphSpaces(doc);
                }
                if (options.RemoveEmptyLines)
                {
                    RemoveEmptyParagraphs(doc);
                }
                if (options.ConvertEnglishPunctuation)
                {
                    ConvertPunctuationInDocument(doc);
                }

                // ---------- 步骤 B：页面设置 ----------
                if (options.ApplyPageSetup)
                {
                    ApplyPageSetup(app, doc, preset);
                }

                // ---------- 步骤 C：重新解析并套用要素样式 ----------
                List<MSWord.Paragraph> paragraphs = new List<MSWord.Paragraph>();
                List<string> lines = new List<string>();
                CollectNonTableParagraphs(doc, paragraphs, lines);
                List<ParsedParagraph> parsed = DocumentParser.ParseLines(lines);

                int mainTitleCount = 0;
                int subTitleCount = 0;
                int addresseeCount = 0;
                int headingCount = 0;
                int inlineHeadingCount = 0;
                int bodyCount = 0;
                int attachmentCount = 0;
                int closingCount = 0;

                if (options.ApplyElementStyles)
                {
                    int limit = parsed.Count < paragraphs.Count ? parsed.Count : paragraphs.Count;
                    for (int i = 0; i < limit; i++)
                    {
                        ParsedParagraph item = parsed[i];
                        if (item.ElementType == DocElementType.Empty) continue;
                        try
                        {
                            ApplyElementStyle(paragraphs[i], item, preset, applyFontSpecAction);
                            switch (item.ElementType)
                            {
                                case DocElementType.MainTitle:
                                    mainTitleCount++;
                                    break;
                                case DocElementType.SubTitle:
                                    subTitleCount++;
                                    break;
                                case DocElementType.Addressee:
                                    addresseeCount++;
                                    break;
                                case DocElementType.Heading1:
                                case DocElementType.Heading2:
                                case DocElementType.Heading3:
                                case DocElementType.Heading4:
                                    headingCount++;
                                    if (item.InlineHeadingLength > 0) inlineHeadingCount++;
                                    break;
                                case DocElementType.Body:
                                    bodyCount++;
                                    break;
                                case DocElementType.AttachmentNote:
                                    attachmentCount++;
                                    break;
                                case DocElementType.ClosingOrg:
                                case DocElementType.ClosingDate:
                                    closingCount++;
                                    break;
                            }
                        }
                        catch (Exception ex)
                        {
                            Debug.WriteLine("AutoFormatService.ApplyElementStyle: " + ex.Message);
                        }
                    }
                }

                // ---------- 步骤 D：西文字体统一 ----------
                if (options.UnifyLatinFont)
                {
                    UnifyLatinFonts(paragraphs, preset);
                }

                if (options.ApplyElementStyles)
                {
                    app.StatusBar = "一键智能排版完成：主标题 " + mainTitleCount + "、副标题 " + subTitleCount +
                        "、主送 " + addresseeCount + "、标题 " + headingCount + "（段内 " + inlineHeadingCount +
                        "）、正文 " + bodyCount + "、附件 " + attachmentCount + "、落款 " + closingCount;
                }
                else
                {
                    app.StatusBar = "一键智能排版完成（未启用要素样式）";
                }
            });
        }

        #region 步骤 A：清理

        private static void NormalizeSoftLineBreaks(MSWord.Document doc)
        {
            List<MSWord.Paragraph> paragraphs = new List<MSWord.Paragraph>();
            List<string> lines = new List<string>();
            CollectNonTableParagraphs(doc, paragraphs, lines);

            for (int i = paragraphs.Count - 1; i >= 0; i--)
            {
                try
                {
                    string text = GetParagraphText(paragraphs[i]);
                    if (text.IndexOf('\v') < 0 && text.IndexOf('\u000b') < 0) continue;
                    ReplaceInRange(paragraphs[i].Range, "^l", "^p");
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("AutoFormatService.NormalizeSoftLineBreaks: " + ex.Message);
                }
            }
        }

        private static void TrimParagraphSpaces(MSWord.Document doc)
        {
            List<MSWord.Paragraph> paragraphs = new List<MSWord.Paragraph>();
            List<string> lines = new List<string>();
            CollectNonTableParagraphs(doc, paragraphs, lines);

            for (int i = 0; i < paragraphs.Count; i++)
            {
                try
                {
                    MSWord.Paragraph p = paragraphs[i];
                    if (HasProtectedObjects(p)) continue;
                    MSWord.Range content = GetContentRange(p);
                    if (content.End <= content.Start) continue;
                    string text = content.Text ?? string.Empty;
                    if (text.Length == 0) continue;
                    string trimmed = text.Trim(' ', '\u3000', '\t', '\u00a0');
                    if (trimmed != text)
                    {
                        content.Text = trimmed;
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("AutoFormatService.TrimParagraphSpaces: " + ex.Message);
                }
            }
        }

        private static void RemoveEmptyParagraphs(MSWord.Document doc)
        {
            int total = 0;
            try
            {
                total = doc.Paragraphs.Count;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("AutoFormatService.RemoveEmptyParagraphs count: " + ex.Message);
                return;
            }

            for (int i = total; i >= 1; i--)
            {
                try
                {
                    if (doc.Paragraphs.Count <= 1) break;
                    MSWord.Paragraph p = doc.Paragraphs[i];
                    if (p == null) continue;
                    if (IsInTable(p)) continue;

                    string text = GetParagraphText(p);
                    string check = text.Trim(' ', '\u3000', '\t', '\u00a0', '\r', '\n', '\v', '\u000b');
                    if (check.Length > 0) continue;
                    if (HasProtectedObjects(p)) continue;

                    string raw = p.Range.Text ?? string.Empty;
                    if (raw.IndexOf('\f') >= 0 || raw.IndexOf('\u000c') >= 0) continue;
                    if (p.Range.End >= doc.Content.End) continue;

                    p.Range.Delete();
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("AutoFormatService.RemoveEmptyParagraphs: " + ex.Message);
                }
            }
        }

        private static void ConvertPunctuationInDocument(MSWord.Document doc)
        {
            List<MSWord.Paragraph> paragraphs = new List<MSWord.Paragraph>();
            List<string> lines = new List<string>();
            CollectNonTableParagraphs(doc, paragraphs, lines);

            for (int i = 0; i < paragraphs.Count; i++)
            {
                try
                {
                    MSWord.Paragraph p = paragraphs[i];
                    if (HasProtectedObjects(p)) continue;
                    MSWord.Range content = GetContentRange(p);
                    if (content.End <= content.Start) continue;
                    string text = content.Text ?? string.Empty;
                    if (text.Length == 0) continue;
                    string converted = ConvertPunctuation(text);
                    if (converted != text)
                    {
                        content.Text = converted;
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("AutoFormatService.ConvertPunctuationInDocument: " + ex.Message);
                }
            }
        }

        private static string ConvertPunctuation(string text)
        {
            if (string.IsNullOrEmpty(text)) return text;
            StringBuilder sb = new StringBuilder(text.Length);
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                char mapped;
                switch (c)
                {
                    case ',': mapped = '，'; break;
                    case ';': mapped = '；'; break;
                    case '?': mapped = '？'; break;
                    case '!': mapped = '！'; break;
                    case ':': mapped = '：'; break;
                    case '(': mapped = '（'; break;
                    case ')': mapped = '）'; break;
                    default: mapped = c; break;
                }
                if (mapped == c || IsProtectedPunctuation(text, i))
                {
                    sb.Append(c);
                }
                else
                {
                    sb.Append(mapped);
                }
            }
            return sb.ToString();
        }

        private static bool IsProtectedPunctuation(string text, int index)
        {
            char c = text[index];

            // 时间（10:30）与千分位（1,000）中的数字间标点保持半角
            if ((c == ':' || c == ',') && index > 0 && index + 1 < text.Length &&
                char.IsDigit(text[index - 1]) && char.IsDigit(text[index + 1]))
            {
                return true;
            }

            // 盘符路径（C:\ 或 C:/）
            if (c == ':' && index > 0 && char.IsLetter(text[index - 1]) && index + 1 < text.Length &&
                (text[index + 1] == '\\' || text[index + 1] == '/'))
            {
                return true;
            }

            int start = index;
            while (start > 0 && IsAsciiTokenChar(text[start - 1])) start--;
            int end = index;
            while (end + 1 < text.Length && IsAsciiTokenChar(text[end + 1])) end++;
            string token = text.Substring(start, end - start + 1);

            if (token.IndexOf("://", StringComparison.Ordinal) >= 0) return true;
            if (token.IndexOf('@') >= 0) return true;
            if (token.StartsWith("www.", StringComparison.OrdinalIgnoreCase)) return true;
            if (token.IndexOf('/') >= 0 && HasAsciiLetterOrDigit(token)) return true;
            if (c == ':' && index + 1 < text.Length && text[index + 1] == '/') return true;

            return false;
        }

        private static bool IsAsciiTokenChar(char c)
        {
            if (c >= 'A' && c <= 'Z') return true;
            if (c >= 'a' && c <= 'z') return true;
            if (c >= '0' && c <= '9') return true;
            return c == '@' || c == '.' || c == '_' || c == '-' || c == '/' || c == ':' ||
                   c == '?' || c == '#' || c == '&' || c == '=' || c == '%' || c == '+' || c == '~';
        }

        private static bool HasAsciiLetterOrDigit(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if ((c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9')) return true;
            }
            return false;
        }

        #endregion

        #region 步骤 B：页面设置

        private static void ApplyPageSetup(MSWord.Application app, MSWord.Document doc, FormatPreset preset)
        {
            float top = app.MillimetersToPoints(preset.TopMarginMm);
            float bottom = app.MillimetersToPoints(preset.BottomMarginMm);
            float left = app.MillimetersToPoints(preset.LeftMarginMm);
            float right = app.MillimetersToPoints(preset.RightMarginMm);
            float footer = preset.FooterDistanceMm > 0f ? app.MillimetersToPoints(preset.FooterDistanceMm) : 0f;

            int sectionCount = 0;
            try
            {
                sectionCount = doc.Sections.Count;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("AutoFormatService.ApplyPageSetup sections count: " + ex.Message);
            }

            for (int i = 1; i <= sectionCount; i++)
            {
                try
                {
                    MSWord.Section section = doc.Sections[i];
                    MSWord.PageSetup ps = section.PageSetup;
                    ps.TopMargin = top;
                    ps.BottomMargin = bottom;
                    ps.LeftMargin = left;
                    ps.RightMargin = right;
                    if (footer > 0f) ps.FooterDistance = footer;

                    if (ps.Orientation == MSWord.WdOrientation.wdOrientPortrait)
                    {
                        ps.PageWidth = app.CentimetersToPoints(21f);
                        ps.PageHeight = app.CentimetersToPoints(29.7f);
                        if (preset.UseGridLayout)
                        {
                            ps.LayoutMode = MSWord.WdLayoutMode.wdLayoutModeGrid;
                            ps.CharsLine = preset.CharsPerLine;
                            ps.LinesPage = preset.LinesPerPage;
                        }
                    }
                    else
                    {
                        ps.PageWidth = app.CentimetersToPoints(29.7f);
                        ps.PageHeight = app.CentimetersToPoints(21f);
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("AutoFormatService.ApplyPageSetup section: " + ex.Message);
                }
            }
        }

        #endregion

        #region 步骤 C：要素样式

        private static void ApplyElementStyle(MSWord.Paragraph p, ParsedParagraph item, FormatPreset preset, Action<MSWord.Range, FontSpec, FormatPreset> applyFontSpecAction)
        {
            MSWord.Range content = GetContentRange(p);
            MSWord.ParagraphFormat pf = p.Format;
            ResetIndents(pf);
            pf.SpaceBefore = 0f;
            pf.SpaceAfter = 0f;
            pf.SpaceBeforeAuto = 0;
            pf.SpaceAfterAuto = 0;

            switch (item.ElementType)
            {
                case DocElementType.MainTitle:
                    pf.Alignment = MSWord.WdParagraphAlignment.wdAlignParagraphCenter;
                    pf.OutlineLevel = MSWord.WdOutlineLevel.wdOutlineLevelBodyText;
                    pf.KeepWithNext = -1;
                    ApplyFixedLineSpacing(pf, preset);
                    ApplyFont(content, preset.DocTitle, preset, applyFontSpecAction);
                    break;

                case DocElementType.SubTitle:
                    pf.Alignment = MSWord.WdParagraphAlignment.wdAlignParagraphCenter;
                    pf.OutlineLevel = MSWord.WdOutlineLevel.wdOutlineLevelBodyText;
                    pf.KeepWithNext = -1;
                    ApplyFixedLineSpacing(pf, preset);
                    FontSpec subSpec = preset.SubTitle != null ? preset.SubTitle : new FontSpec("楷体", 16f, false, false);
                    ApplyFont(content, subSpec, preset, applyFontSpecAction);
                    break;

                case DocElementType.Addressee:
                    pf.Alignment = MSWord.WdParagraphAlignment.wdAlignParagraphLeft;
                    pf.OutlineLevel = MSWord.WdOutlineLevel.wdOutlineLevelBodyText;
                    pf.KeepWithNext = 0;
                    ApplyFixedLineSpacing(pf, preset);
                    ApplyFont(content, preset.BodyText, preset, applyFontSpecAction);
                    break;

                case DocElementType.Heading1:
                case DocElementType.Heading2:
                case DocElementType.Heading3:
                case DocElementType.Heading4:
                    ApplyHeadingStyle(content, pf, item, preset, applyFontSpecAction);
                    break;

                case DocElementType.Body:
                    pf.Alignment = preset.JustifyBodyText ? MSWord.WdParagraphAlignment.wdAlignParagraphJustify : MSWord.WdParagraphAlignment.wdAlignParagraphLeft;
                    pf.CharacterUnitFirstLineIndent = preset.FirstLineIndentChars > 0f ? preset.FirstLineIndentChars : 2f;
                    pf.OutlineLevel = MSWord.WdOutlineLevel.wdOutlineLevelBodyText;
                    pf.KeepWithNext = 0;
                    ApplyFixedLineSpacing(pf, preset);
                    ApplyFont(content, preset.BodyText, preset, applyFontSpecAction);
                    break;

                case DocElementType.AttachmentNote:
                    pf.Alignment = MSWord.WdParagraphAlignment.wdAlignParagraphLeft;
                    pf.CharacterUnitLeftIndent = 2f;
                    pf.CharacterUnitFirstLineIndent = 0f;
                    pf.OutlineLevel = MSWord.WdOutlineLevel.wdOutlineLevelBodyText;
                    pf.KeepWithNext = 0;
                    ApplyFixedLineSpacing(pf, preset);
                    ApplyFont(content, preset.BodyText, preset, applyFontSpecAction);
                    break;

                case DocElementType.ClosingOrg:
                case DocElementType.ClosingDate:
                    pf.Alignment = MSWord.WdParagraphAlignment.wdAlignParagraphRight;
                    pf.CharacterUnitRightIndent = 4f;
                    pf.OutlineLevel = MSWord.WdOutlineLevel.wdOutlineLevelBodyText;
                    pf.KeepWithNext = item.ElementType == DocElementType.ClosingOrg ? -1 : 0;
                    ApplyFixedLineSpacing(pf, preset);
                    ApplyFont(content, preset.BodyText, preset, applyFontSpecAction);
                    break;
            }
        }

        private static void ApplyHeadingStyle(MSWord.Range content, MSWord.ParagraphFormat pf, ParsedParagraph item, FormatPreset preset, Action<MSWord.Range, FontSpec, FormatPreset> applyFontSpecAction)
        {
            int level = item.HeadingLevel;
            if (level < 1 || level > 4)
            {
                if (item.ElementType == DocElementType.Heading1) level = 1;
                else if (item.ElementType == DocElementType.Heading2) level = 2;
                else if (item.ElementType == DocElementType.Heading3) level = 3;
                else level = 4;
            }

            FontSpec spec = GetHeadingSpec(preset, level);
            pf.OutlineLevel = GetOutlineLevel(level);
            pf.Alignment = preset.JustifyBodyText ? MSWord.WdParagraphAlignment.wdAlignParagraphJustify : MSWord.WdParagraphAlignment.wdAlignParagraphLeft;
            pf.CharacterUnitFirstLineIndent = preset.TitleIndentChars > 0f ? preset.TitleIndentChars : 2f;
            pf.KeepWithNext = -1;
            ApplyFixedLineSpacing(pf, preset);

            if (item.InlineHeadingLength > 0)
            {
                // 段内标题：句号后正文严格套用正文样式
                ApplyFont(content, preset.BodyText, preset, applyFontSpecAction);
                int headLen = ResolveInlineHeadingLength(content, item.InlineHeadingLength);
                if (headLen > 0 && content.End > content.Start)
                {
                    int endPos = content.Start + headLen;
                    if (endPos > content.End) endPos = content.End;
                    MSWord.Range headRange = content.Duplicate;
                    headRange.SetRange(content.Start, endPos);
                    ApplyFont(headRange, spec, preset, applyFontSpecAction);
                }
            }
            else
            {
                ApplyFont(content, spec, preset, applyFontSpecAction);
            }
        }

        private static int ResolveInlineHeadingLength(MSWord.Range content, int fallbackLength)
        {
            try
            {
                string text = content.Text ?? string.Empty;
                int periodIndex = text.IndexOf('。');
                if (periodIndex > 0 && periodIndex + 1 < text.Length)
                {
                    return periodIndex + 1;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("AutoFormatService.ResolveInlineHeadingLength: " + ex.Message);
            }
            return fallbackLength;
        }

        private static FontSpec GetHeadingSpec(FormatPreset preset, int level)
        {
            switch (level)
            {
                case 1: return preset.Heading1;
                case 2: return preset.Heading2;
                case 3: return preset.Heading3;
                case 4: return preset.Heading4;
                default: return preset.BodyText;
            }
        }

        private static MSWord.WdOutlineLevel GetOutlineLevel(int level)
        {
            switch (level)
            {
                case 1: return MSWord.WdOutlineLevel.wdOutlineLevel1;
                case 2: return MSWord.WdOutlineLevel.wdOutlineLevel2;
                case 3: return MSWord.WdOutlineLevel.wdOutlineLevel3;
                case 4: return MSWord.WdOutlineLevel.wdOutlineLevel4;
                default: return MSWord.WdOutlineLevel.wdOutlineLevelBodyText;
            }
        }

        private static void ResetIndents(MSWord.ParagraphFormat pf)
        {
            pf.LeftIndent = 0f;
            pf.CharacterUnitLeftIndent = 0f;
            pf.RightIndent = 0f;
            pf.CharacterUnitRightIndent = 0f;
            pf.FirstLineIndent = 0f;
            pf.CharacterUnitFirstLineIndent = 0f;
        }

        private static void ApplyFixedLineSpacing(MSWord.ParagraphFormat pf, FormatPreset preset)
        {
            if (preset.UseFixedLineSpacing && preset.LineSpacingPt > 0f)
            {
                pf.LineSpacingRule = MSWord.WdLineSpacing.wdLineSpaceExactly;
                pf.LineSpacing = preset.LineSpacingPt;
            }
        }

        private static void ApplyFont(MSWord.Range range, FontSpec spec, FormatPreset preset, Action<MSWord.Range, FontSpec, FormatPreset> applyFontSpecAction)
        {
            if (range == null || spec == null) return;
            if (applyFontSpecAction != null)
            {
                applyFontSpecAction(range, spec, preset);
                return;
            }

            string latin = ResolveLatinFont(preset);
            range.Font.NameFarEast = spec.Name;
            range.Font.NameAscii = latin;
            range.Font.NameOther = latin;
            range.Font.Size = spec.SizePt > 0f ? spec.SizePt : 16f;
            range.Font.Bold = spec.Bold ? 1 : 0;
            range.Font.Italic = spec.Italic ? 1 : 0;
        }

        #endregion

        #region 步骤 D：西文字体统一

        private static void UnifyLatinFonts(List<MSWord.Paragraph> paragraphs, FormatPreset preset)
        {
            string latin = ResolveLatinFont(preset);
            if (string.IsNullOrWhiteSpace(latin)) return;

            for (int i = 0; i < paragraphs.Count; i++)
            {
                try
                {
                    MSWord.Range content = GetContentRange(paragraphs[i]);
                    if (content.End <= content.Start) continue;
                    content.Font.NameAscii = latin;
                    content.Font.NameOther = latin;
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("AutoFormatService.UnifyLatinFonts: " + ex.Message);
                }
            }
        }

        private static string ResolveLatinFont(FormatPreset preset)
        {
            if (preset != null && !string.IsNullOrWhiteSpace(preset.LatinFontName))
            {
                return preset.LatinFontName;
            }
            return DefaultLatinFont;
        }

        #endregion

        #region 通用辅助

        private static void CollectNonTableParagraphs(MSWord.Document doc, List<MSWord.Paragraph> paragraphs, List<string> lines)
        {
            paragraphs.Clear();
            lines.Clear();
            if (doc == null) return;

            try
            {
                foreach (MSWord.Paragraph p in doc.Paragraphs)
                {
                    if (p == null) continue;
                    if (IsInTable(p)) continue;
                    paragraphs.Add(p);
                    lines.Add(GetParagraphText(p));
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("AutoFormatService.CollectNonTableParagraphs: " + ex.Message);
            }
        }

        private static bool IsInTable(MSWord.Paragraph p)
        {
            try
            {
                return Convert.ToInt32(p.Range.Information[MSWord.WdInformation.wdWithInTable]) != 0;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("AutoFormatService.IsInTable: " + ex.Message);
                return false;
            }
        }

        private static string GetParagraphText(MSWord.Paragraph p)
        {
            if (p == null) return string.Empty;
            try
            {
                string text = p.Range.Text ?? string.Empty;
                return text.TrimEnd('\r', '\a', '\n');
            }
            catch (Exception ex)
            {
                Debug.WriteLine("AutoFormatService.GetParagraphText: " + ex.Message);
                return string.Empty;
            }
        }

        private static MSWord.Range GetContentRange(MSWord.Paragraph p)
        {
            MSWord.Range range = p.Range.Duplicate;
            if (range.End > range.Start)
            {
                range.MoveEnd(MSWord.WdUnits.wdCharacter, -1);
            }
            return range;
        }

        private static bool HasProtectedObjects(MSWord.Paragraph p)
        {
            if (p == null) return true;
            try
            {
                if (p.Range.InlineShapes.Count > 0) return true;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("AutoFormatService.HasProtectedObjects inline: " + ex.Message);
                return true;
            }
            try
            {
                if (p.Range.ShapeRange.Count > 0) return true;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("AutoFormatService.HasProtectedObjects shapes: " + ex.Message);
                return true;
            }
            try
            {
                if (p.Range.Fields.Count > 0) return true;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("AutoFormatService.HasProtectedObjects fields: " + ex.Message);
                return true;
            }
            return false;
        }

        private static void ReplaceInRange(MSWord.Range range, string findText, string replaceText)
        {
            if (range == null) return;
            range.Find.ClearFormatting();
            range.Find.Replacement.ClearFormatting();
            range.Find.Execute(findText, false, false, false, false, false, true,
                MSWord.WdFindWrap.wdFindStop, false, replaceText, MSWord.WdReplace.wdReplaceAll);
            range.Find.ClearFormatting();
            range.Find.Replacement.ClearFormatting();
        }

        #endregion
    }
}
